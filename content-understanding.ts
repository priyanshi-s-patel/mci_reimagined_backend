import { logApiCall } from "./api-logger";

const AZURE_STORAGE_ACCOUNT = process.env.AZURE_STORAGE_ACCOUNT || "mci2026hackathonstorage";
const STORAGE_ACCOUNT_URL = `https://${AZURE_STORAGE_ACCOUNT}.blob.core.windows.net`;

export interface ExtractionJob {
  id: string;
  status: "notStarted" | "running" | "succeeded" | "failed";
  result?: unknown;
  error?: string;
}

export interface ExtractionDebugInfo {
  request: {
    url: string;
    method: string;
    headers: Record<string, string>;
    body: object;
  };
  response: {
    status: number;
    statusText: string;
    headers: Record<string, string>;
    body: string;
  } | null;
  error?: string;
}

export async function startExtraction(combinedPdfBlobPath: string, analyzerType: string = "CRE_TEST_IA"): Promise<{ jobId: string; operationLocation: string; debugInfo: ExtractionDebugInfo }> {
  const FOUNDRY_DOMAIN = process.env.FOUNDRY_DOMAIN;
  const FOUNDRY_API_KEY = process.env.FOUNDRY_API_KEY;
  
  if (!FOUNDRY_DOMAIN || !FOUNDRY_API_KEY) {
    throw new Error("FOUNDRY_DOMAIN and FOUNDRY_API_KEY environment variables are required");
  }

  const pdfUrl = `${STORAGE_ACCOUNT_URL}/leases/${combinedPdfBlobPath}`;
  
  // Ensure domain doesn't have protocol prefix and use proper formatting
  const cleanDomain = FOUNDRY_DOMAIN.replace(/^https?:\/\//, '').replace(/\/$/, '');
  const endpoint = `https://${cleanDomain}/contentunderstanding/analyzers/${analyzerType}:analyze?api-version=2025-11-01`;
  
  const requestBody = {
    inputs: [
      {
        url: pdfUrl
      }
    ]
  };

  const requestHeaders = {
    "Content-Type": "application/json",
    "Ocp-Apim-Subscription-Key": FOUNDRY_API_KEY ? `${FOUNDRY_API_KEY.substring(0, 8)}...` : "NOT SET"
  };
  
  const debugInfo: ExtractionDebugInfo = {
    request: {
      url: endpoint,
      method: "POST",
      headers: requestHeaders,
      body: requestBody,
    },
    response: null,
  };
  
  console.log("=== EXTRACTION REQUEST DETAILS ===");
  console.log("URL:", endpoint);
  console.log("Method: POST");
  console.log("Headers:", JSON.stringify(requestHeaders, null, 2));
  console.log("Body:", JSON.stringify(requestBody, null, 2));
  console.log("FOUNDRY_DOMAIN raw value:", FOUNDRY_DOMAIN);
  console.log("=================================");
  
  const startTime = Date.now();
  
  try {
    const response = await fetch(endpoint, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        "Ocp-Apim-Subscription-Key": FOUNDRY_API_KEY,
      },
      body: JSON.stringify(requestBody),
    });

    const responseBody = await response.text();
    const responseHeaders = Object.fromEntries(response.headers.entries());
    
    debugInfo.response = {
      status: response.status,
      statusText: response.statusText,
      headers: responseHeaders,
      body: responseBody,
    };

    console.log("=== EXTRACTION RESPONSE ===");
    console.log("Status:", response.status, response.statusText);
    console.log("Headers:", JSON.stringify(responseHeaders, null, 2));
    console.log("Body:", responseBody);
    console.log("===========================");
    
    const durationMs = Date.now() - startTime;
    
    await logApiCall({
      type: response.ok || response.status === 202 ? 'azure_api' : 'azure_api_error',
      endpoint: endpoint,
      method: "POST",
      requestPayload: requestBody,
      responsePayload: { status: response.status, statusText: response.statusText, body: responseBody.substring(0, 5000) },
      statusCode: response.status,
      durationMs,
      errorMessage: response.ok || response.status === 202 ? undefined : responseBody,
    });

    // 202 Accepted is the expected response for async operations
    if (response.status === 202) {
      const operationLocation = response.headers.get("operation-location");
      if (!operationLocation) {
        debugInfo.error = "No operation-location header in 202 response";
        throw new Error("No operation-location header in 202 response");
      }

      const jobId = operationLocation.split("/").pop()?.split("?")[0] || Date.now().toString();
      
      console.log("Extraction started (202), job ID:", jobId);
      console.log("Operation location:", operationLocation);
      
      return { jobId, operationLocation, debugInfo };
    }

    if (!response.ok) {
      debugInfo.error = `Failed to start extraction: ${response.status} - ${responseBody}`;
      const error = new Error(`Failed to start extraction: ${response.status} - ${responseBody}`);
      (error as any).debugInfo = debugInfo;
      throw error;
    }

    const operationLocation = response.headers.get("operation-location");
    if (!operationLocation) {
      debugInfo.error = "No operation-location header in response";
      throw new Error("No operation-location header in response");
    }

    const jobId = operationLocation.split("/").pop()?.split("?")[0] || Date.now().toString();
    
    console.log("Extraction started, job ID:", jobId);
    console.log("Operation location:", operationLocation);
    
    return { jobId, operationLocation, debugInfo };
  } catch (error) {
    console.error("Fetch error details:", error);
    if (error instanceof Error) {
      console.error("Error message:", error.message);
      console.error("Error stack:", error.stack);
      if ('cause' in error) {
        console.error("Error cause:", error.cause);
      }
    }
    debugInfo.error = error instanceof Error ? error.message : "Unknown error";
    (error as any).debugInfo = debugInfo;
    throw error;
  }
}

export async function pollExtractionStatus(operationLocation: string, retries: number = 3): Promise<ExtractionJob> {
  const FOUNDRY_API_KEY = process.env.FOUNDRY_API_KEY;
  
  if (!FOUNDRY_API_KEY) {
    throw new Error("FOUNDRY_API_KEY environment variable is required");
  }

  console.log("Polling extraction status at:", operationLocation);

  let lastError: Error | null = null;
  
  for (let attempt = 0; attempt < retries; attempt++) {
    try {
      const response = await fetch(operationLocation, {
        method: "GET",
        headers: {
          "Ocp-Apim-Subscription-Key": FOUNDRY_API_KEY,
        },
      });

      if (!response.ok) {
        const errorText = await response.text();
        console.error("Poll status failed:", response.status, errorText);
        throw new Error(`Failed to poll extraction status: ${response.status} - ${errorText}`);
      }

      const data = await response.json();
      
      console.log("Extraction status:", data.status);
      
      return {
        id: operationLocation.split("/").pop()?.split("?")[0] || "",
        status: data.status,
        result: data.result,
        error: data.error?.message,
      };
    } catch (error) {
      console.error(`Poll error (attempt ${attempt + 1}/${retries}):`, error);
      lastError = error instanceof Error ? error : new Error(String(error));
      
      if (attempt < retries - 1) {
        const delay = Math.pow(2, attempt) * 1000;
        console.log(`Retrying in ${delay}ms...`);
        await new Promise(resolve => setTimeout(resolve, delay));
      }
    }
  }
  
  throw lastError || new Error("Failed to poll extraction status after retries");
}

export async function waitForExtractionComplete(
  operationLocation: string, 
  maxAttempts: number = 300,
  pollIntervalMs: number = 10000
): Promise<ExtractionJob> {
  for (let attempt = 0; attempt < maxAttempts; attempt++) {
    const status = await pollExtractionStatus(operationLocation);
    
    if (status.status.toLowerCase() === "succeeded") {
      return status;
    }
    
    if (status.status.toLowerCase() === "failed") {
      throw new Error(status.error || "Extraction failed");
    }
    
    await new Promise(resolve => setTimeout(resolve, pollIntervalMs));
  }
  
  throw new Error("Extraction timed out");
}

export interface Analyzer {
  id: string;
  name: string;
  description?: string;
  isPrebuilt: boolean;
}

const ALLOWED_PREBUILT_ANALYZERS = [
  "prebuilt-contract",
  "prebuilt-tax.us.w2",
  "prebuilt-tax.us.w4",
  "prebuilt-tax.us",
  "prebuilt-idDocument",
  "prebuilt-invoice",
  "prebuilt-receipt",
  "prebuilt-utilityBill",
];

export async function listAnalyzers(): Promise<Analyzer[]> {
  const FOUNDRY_DOMAIN = process.env.FOUNDRY_DOMAIN;
  const FOUNDRY_API_KEY = process.env.FOUNDRY_API_KEY;
  
  if (!FOUNDRY_DOMAIN || !FOUNDRY_API_KEY) {
    throw new Error("FOUNDRY_DOMAIN and FOUNDRY_API_KEY environment variables are required");
  }

  const cleanDomain = FOUNDRY_DOMAIN.replace(/^https?:\/\//, '').replace(/\/$/, '');
  const endpoint = `https://${cleanDomain}/contentunderstanding/analyzers?api-version=2025-11-01`;
  
  console.log("Fetching analyzers from:", endpoint);
  
  const response = await fetch(endpoint, {
    method: "GET",
    headers: {
      "Ocp-Apim-Subscription-Key": FOUNDRY_API_KEY,
    },
  });

  if (!response.ok) {
    const errorText = await response.text();
    throw new Error(`Failed to fetch analyzers: ${response.status} - ${errorText}`);
  }

  const data = await response.json();
  
  const analyzers: Analyzer[] = [];
  
  if (data.value && Array.isArray(data.value)) {
    for (const analyzer of data.value) {
      const analyzerId = analyzer.analyzerId || analyzer.id || "";
      const isPrebuilt = analyzerId.startsWith("prebuilt-");
      
      if (isPrebuilt) {
        if (ALLOWED_PREBUILT_ANALYZERS.includes(analyzerId)) {
          analyzers.push({
            id: analyzerId,
            name: analyzer.displayName || analyzer.name || analyzerId,
            description: analyzer.description,
            isPrebuilt: true,
          });
        }
      } else {
        analyzers.push({
          id: analyzerId,
          name: analyzer.displayName || analyzer.name || analyzerId,
          description: analyzer.description,
          isPrebuilt: false,
        });
      }
    }
  }
  
  console.log(`Found ${analyzers.length} analyzers (filtered from ${data.value?.length || 0} total)`);
  
  return analyzers;
}

export interface AnalyzerSubField {
  name: string;
  label: string;
  description: string | null;
  type: string;
  order: number;
}

export interface AnalyzerFieldDefinition {
  categoryName: string;
  categoryLabel: string;
  categoryDescription: string | null;
  categoryIsArray: boolean;
  categoryOrder: number;
  fieldName: string;
  fieldLabel: string;
  fieldDescription: string | null;
  fieldType: string;
  fieldMethod: string;
  fieldEnumValues: string[] | null;
  fieldOrder: number;
  subFields?: AnalyzerSubField[];
}

export async function getAnalyzerFieldSchema(analyzerId: string): Promise<AnalyzerFieldDefinition[]> {
  const FOUNDRY_DOMAIN = process.env.FOUNDRY_DOMAIN;
  const FOUNDRY_API_KEY = process.env.FOUNDRY_API_KEY;
  
  if (!FOUNDRY_DOMAIN || !FOUNDRY_API_KEY) {
    console.log("FOUNDRY_DOMAIN or FOUNDRY_API_KEY not set, skipping schema fetch");
    return [];
  }

  const cleanDomain = FOUNDRY_DOMAIN.replace(/^https?:\/\//, '').replace(/\/$/, '');
  const endpoint = `https://${cleanDomain}/contentunderstanding/analyzers/${analyzerId}?api-version=2025-11-01`;
  
  console.log(`Fetching analyzer schema for: ${analyzerId}`);
  
  try {
    const response = await fetch(endpoint, {
      method: "GET",
      headers: {
        "Ocp-Apim-Subscription-Key": FOUNDRY_API_KEY,
      },
    });

    if (!response.ok) {
      const errorText = await response.text();
      console.error(`Failed to fetch analyzer schema: ${response.status} - ${errorText}`);
      return [];
    }

    const data = await response.json();
    const definitions: AnalyzerFieldDefinition[] = [];
    
    const formatLabel = (name: string): string => {
      return name
        .replace(/([A-Z])/g, " $1")
        .replace(/_/g, " ")
        .replace(/^\s+/, "")
        .split(" ")
        .map(word => word.charAt(0).toUpperCase() + word.slice(1).toLowerCase())
        .join(" ");
    };
    
    const fieldSchema = data.definition?.fieldSchema || data.fieldSchema;
    if (!fieldSchema?.fields) {
      console.log(`No field schema found for analyzer ${analyzerId}`);
      return [];
    }
    
    let categoryOrder = 0;
    for (const [categoryName, categoryDef] of Object.entries(fieldSchema.fields as Record<string, any>)) {
      const isArray = categoryDef.type === "array";
      const categoryLabel = formatLabel(categoryName);
      const categoryDescription = categoryDef.description || null;
      
      const fieldsContainer = isArray ? categoryDef.items?.properties : categoryDef.properties;
      
      if (fieldsContainer) {
        let fieldOrder = 0;
        for (const [fieldName, fieldDef] of Object.entries(fieldsContainer as Record<string, any>)) {
          const fieldLabel = formatLabel(fieldName);
          const fieldType = fieldDef.type || "string";
          const fieldMethod = fieldDef.method || "extract";
          const fieldDescription = fieldDef.description || null;
          const fieldEnumValues = fieldDef.enum || null;
          
          // Parse sub-fields for object type fields
          let subFields: AnalyzerSubField[] | undefined;
          if (fieldType === "object" && fieldDef.properties) {
            subFields = [];
            let subFieldOrder = 0;
            console.log(`[Schema] Field "${fieldName}" is object type with ${Object.keys(fieldDef.properties).length} properties`);
            for (const [subFieldName, subFieldDef] of Object.entries(fieldDef.properties as Record<string, any>)) {
              subFields.push({
                name: subFieldName,
                label: formatLabel(subFieldName),
                description: (subFieldDef as any).description || null,
                type: (subFieldDef as any).type || "string",
                order: subFieldOrder,
              });
              subFieldOrder++;
            }
            console.log(`[Schema] Parsed ${subFields.length} sub-fields for ${fieldName}: ${subFields.map(sf => sf.name).join(', ')}`);
          } else if (fieldType === "object") {
            console.log(`[Schema] Field "${fieldName}" is object type but has no properties defined`);
          }
          
          definitions.push({
            categoryName,
            categoryLabel,
            categoryDescription,
            categoryIsArray: isArray,
            categoryOrder,
            fieldName,
            fieldLabel,
            fieldDescription,
            fieldType,
            fieldMethod,
            fieldEnumValues,
            fieldOrder,
            subFields,
          });
          fieldOrder++;
        }
      }
      categoryOrder++;
    }
    
    console.log(`Fetched ${definitions.length} field definitions for analyzer ${analyzerId}`);
    return definitions;
  } catch (error) {
    console.error(`Error fetching analyzer schema for ${analyzerId}:`, error);
    return [];
  }
}
