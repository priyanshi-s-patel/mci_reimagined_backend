import { BlobServiceClient, ContainerClient, BlobSASPermissions } from "@azure/storage-blob";

const CONTAINER_NAME = "leases";

export interface PdfFileInfo {
  path: string;
  lastModified: string | null;
}

export interface DocumentSet {
  id: string;
  name: string;
  folderPath: string;
  combinedPdfPath: string | null;
  allPdfPaths: string[];
  allPdfFiles: PdfFileInfo[];
  jsonPath: string | null;
}

export interface ExtractedFieldFromJson {
  name: string;
  type: string;
  value: string | null;
  confidence: number | null;
  boundingRegions: Array<{
    pageNumber: number;
    polygon: number[];
  }>;
  spans?: Array<{
    offset: number;
    length: number;
  }>;
  content?: string;
  arrayIndex?: number | null;
}

export interface ExtractedCategoryFromJson {
  name: string;
  isArray: boolean;
  fields: ExtractedFieldFromJson[];
}

export interface ExtractedDataFromJson {
  description?: string;
  categories: ExtractedCategoryFromJson[];
  rawData?: unknown;
  pageCount?: number;
}

let containerClient: ContainerClient | null = null;

function getContainerClient(): ContainerClient {
  if (containerClient) {
    return containerClient;
  }

  const connectionString = process.env.AZURE_STORAGE_CONNECTION_STRING;
  if (!connectionString) {
    throw new Error("AZURE_STORAGE_CONNECTION_STRING environment variable is not set");
  }

  const blobServiceClient = BlobServiceClient.fromConnectionString(connectionString);
  containerClient = blobServiceClient.getContainerClient(CONTAINER_NAME);
  return containerClient;
}

function isValidUUID(str: string): boolean {
  const uuidRegex = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
  return uuidRegex.test(str);
}

export async function listDocumentSets(): Promise<DocumentSet[]> {
  const client = getContainerClient();
  const currentEnvPrefix = getEnvironmentPrefix();
  
  const documentSets: Map<string, {
    folderPath: string;
    name: string;
    pdfPaths: string[];
    pdfFiles: PdfFileInfo[];
    jsonPath: string | null;
  }> = new Map();

  for await (const blob of client.listBlobsFlat()) {
    const pathParts = blob.name.split("/");
    
    // Support both old format (uuid/name/file) and new format (env/uuid/name/file)
    let uuid: string;
    let setName: string;
    let fileName: string;
    let folderPath: string;
    let key: string;
    
    if (pathParts.length === 4) {
      // New format: env/uuid/name/file - filter by current environment
      const envPrefix = pathParts[0];
      if (envPrefix !== currentEnvPrefix) continue; // Skip documents from other environments
      
      uuid = pathParts[1];
      setName = pathParts[2];
      fileName = pathParts[3];
      
      if (!isValidUUID(uuid)) continue;
      
      folderPath = `${envPrefix}/${uuid}/${setName}/`;
      key = `${envPrefix}/${uuid}/${setName}`;
    } else if (pathParts.length === 3) {
      // Old format: uuid/name/file (legacy documents without environment prefix)
      // Show legacy documents in BOTH environments for backward compatibility
      // This allows users to see historical data while new documents are isolated
      uuid = pathParts[0];
      setName = pathParts[1];
      fileName = pathParts[2];
      
      if (!isValidUUID(uuid)) continue;
      
      folderPath = `${uuid}/${setName}/`;
      key = `${uuid}/${setName}`;
    } else {
      continue;
    }

    if (!documentSets.has(key)) {
      documentSets.set(key, {
        folderPath,
        name: setName,
        pdfPaths: [],
        pdfFiles: [],
        jsonPath: null,
      });
    }

    const entry = documentSets.get(key)!;
    const lowerFileName = fileName.toLowerCase();

    if (lowerFileName.endsWith(".pdf")) {
      entry.pdfPaths.push(blob.name);
      entry.pdfFiles.push({
        path: blob.name,
        lastModified: blob.properties.lastModified?.toISOString() || null,
      });
    } else if (lowerFileName.endsWith(".json")) {
      entry.jsonPath = blob.name;
    }
  }

  const results: DocumentSet[] = [];

  for (const [key, data] of Array.from(documentSets.entries())) {
    let combinedPdfPath: string | null = null;

    for (const pdfPath of data.pdfPaths) {
      const lowerPath = pdfPath.toLowerCase();
      if (lowerPath.includes("combined")) {
        combinedPdfPath = pdfPath;
        break;
      }
    }

    if (!combinedPdfPath) {
      for (const pdfPath of data.pdfPaths) {
        const lowerPath = pdfPath.toLowerCase();
        if (lowerPath.includes("lease") && !lowerPath.includes("amendment") && !lowerPath.includes("letter")) {
          combinedPdfPath = pdfPath;
          break;
        }
      }
    }

    if (!combinedPdfPath && data.pdfPaths.length > 0) {
      combinedPdfPath = data.pdfPaths[0];
    }

    results.push({
      id: key,
      name: data.name,
      folderPath: data.folderPath,
      combinedPdfPath,
      allPdfPaths: data.pdfPaths,
      allPdfFiles: data.pdfFiles,
      jsonPath: data.jsonPath,
    });
  }

  return results;
}

export async function readJsonFromBlob(blobPath: string): Promise<ExtractedDataFromJson | null> {
  try {
    const client = getContainerClient();
    const blobClient = client.getBlobClient(blobPath);
    const downloadResponse = await blobClient.download();

    if (!downloadResponse.readableStreamBody) {
      return null;
    }

    const chunks: Buffer[] = [];
    for await (const chunk of downloadResponse.readableStreamBody) {
      chunks.push(Buffer.from(chunk));
    }

    const jsonString = Buffer.concat(chunks).toString("utf-8");
    const parsed = JSON.parse(jsonString);

    console.log("JSON blob parsed, top-level keys:", Object.keys(parsed));

    // Handle Content Understanding API format (result.contents[].fields)
    if (parsed.contents && Array.isArray(parsed.contents)) {
      console.log("Found Content Understanding format with contents array");
      const transformed = transformContentUnderstandingResponse(parsed);
      console.log("Transformed categories count:", transformed.categories?.length || 0);
      return transformed;
    }

    if (parsed.analyzeResult) {
      console.log("Found analyzeResult, transforming Azure Document Intelligence response");
      const transformed = transformAzureDocumentIntelligenceResponse(parsed);
      console.log("Transformed categories count:", transformed.categories?.length || 0);
      return transformed;
    }

    if (parsed.categories && Array.isArray(parsed.categories)) {
      console.log("Found categories array with count:", parsed.categories.length);
      return parsed as ExtractedDataFromJson;
    }

    const categories: ExtractedDataFromJson["categories"] = [];
    
    for (const [categoryName, categoryData] of Object.entries(parsed)) {
      if (typeof categoryData === "object" && categoryData !== null) {
        const fields: ExtractedDataFromJson["categories"][0]["fields"] = [];
        const catData = categoryData as any;
        
        // Check if categoryData has a nested "fields" object - this is the Azure DI structure
        const fieldsSource = catData.fields && typeof catData.fields === "object" 
          ? catData.fields 
          : categoryData;
        
        if (Array.isArray(fieldsSource)) {
          fieldsSource.forEach((item, index) => {
            if (typeof item === "object" && item !== null) {
              // Check if array item has nested "fields"
              const itemFields = item.fields && typeof item.fields === "object" ? item.fields : item;
              
              for (const [fieldName, fieldData] of Object.entries(itemFields)) {
                const fd = fieldData as any;
                
                const boundingRegions = extractBoundingRegions(fd);
                const spans = extractSpans(fd);
                const content = extractContent(fd);
                
                fields.push({
                  name: `${fieldName}_${index}`,
                  type: fd?.type || "string",
                  value: fd?.value ?? fd?.content ?? (typeof fd === "string" ? fd : null),
                  confidence: fd?.confidence ?? null,
                  boundingRegions,
                  spans,
                  content,
                });
              }
            }
          });
        } else if (typeof fieldsSource === "object") {
          for (const [fieldName, fieldData] of Object.entries(fieldsSource as object)) {
            const fd = fieldData as any;
            
            if (typeof fd === "object" && fd !== null && (fd.value !== undefined || fd.content !== undefined)) {
              const boundingRegions = extractBoundingRegions(fd);
              const spans = extractSpans(fd);
              const content = extractContent(fd);
              
              fields.push({
                name: fieldName,
                type: fd.type || "string",
                value: fd.value ?? fd.content ?? null,
                confidence: fd.confidence ?? null,
                boundingRegions,
                spans,
                content,
              });
            } else if (typeof fd !== "object") {
              fields.push({
                name: fieldName,
                type: "string",
                value: fd !== null ? String(fd) : null,
                confidence: null,
                boundingRegions: [],
                spans: [],
                content: undefined,
              });
            }
          }
        }
        
        if (fields.length > 0) {
          categories.push({
            name: formatCategoryName(categoryName),
            isArray: false,
            fields,
          });
        }
      }
    }

    return { categories };
  } catch (error) {
    console.error("Error reading JSON from blob:", error);
    return null;
  }
}

function extractBoundingRegions(fieldData: any): Array<{ pageNumber: number; polygon: number[] }> {
  if (!fieldData) return [];
  
  if (fieldData.boundingRegions && Array.isArray(fieldData.boundingRegions)) {
    return fieldData.boundingRegions.map((region: any) => ({
      pageNumber: region.pageNumber || 1,
      polygon: region.polygon || [],
    }));
  }
  
  if (fieldData.source?.boundingRegions && Array.isArray(fieldData.source.boundingRegions)) {
    return fieldData.source.boundingRegions.map((region: any) => ({
      pageNumber: region.pageNumber || 1,
      polygon: region.polygon || [],
    }));
  }
  
  return [];
}

function extractSpans(fieldData: any): Array<{ offset: number; length: number }> {
  if (!fieldData) return [];
  
  if (fieldData.spans && Array.isArray(fieldData.spans)) {
    return fieldData.spans.map((span: any) => ({
      offset: span.offset ?? 0,
      length: span.length ?? 0,
    }));
  }
  
  if (fieldData.source?.spans && Array.isArray(fieldData.source.spans)) {
    return fieldData.source.spans.map((span: any) => ({
      offset: span.offset ?? 0,
      length: span.length ?? 0,
    }));
  }
  
  return [];
}

function extractContent(fieldData: any): string | undefined {
  if (!fieldData) return undefined;
  return fieldData.content ?? fieldData.source?.content ?? undefined;
}

function formatCategoryName(name: string): string {
  return name
    .replace(/([A-Z])/g, " $1")
    .replace(/_/g, " ")
    .replace(/^\s+/, "")
    .split(" ")
    .map(word => word.charAt(0).toUpperCase() + word.slice(1).toLowerCase())
    .join(" ");
}

function transformContentUnderstandingResponse(response: any): ExtractedDataFromJson {
  const categories: ExtractedCategoryFromJson[] = [];
  const contents = response.contents || [];
  
  console.log("Processing Content Understanding response with", contents.length, "content items");
  
  for (const contentItem of contents) {
    const fields = contentItem.fields || {};
    console.log("Content item kind:", contentItem.kind, "- Fields count:", Object.keys(fields).length);
    
    // Each top-level field becomes a category
    for (const [fieldName, fieldData] of Object.entries(fields)) {
      const data = fieldData as any;
      const fieldType = data.type || "string";
      
      // Check if this is an array type - if so, the category is an array category
      const isArray = fieldType === "array" && Array.isArray(data.valueArray);
      
      // Find or create category for this top-level field
      let category = categories.find(c => c.name === fieldName);
      if (!category) {
        category = {
          name: fieldName,
          isArray,
          fields: [],
        };
        categories.push(category);
      }
      
      if (isArray) {
        // Process each array item as a separate instance
        const arr = data.valueArray;
        arr.forEach((item: any, index: number) => {
          if (item && item.type === "object" && item.valueObject) {
            // Each property of the object becomes a field with arrayIndex
            for (const [nestedName, nestedData] of Object.entries(item.valueObject)) {
              const nestedFields = flattenContentUnderstandingFieldWithIndex(nestedName, nestedData as any, index);
              category!.fields.push(...nestedFields);
            }
          } else if (item && typeof item === "object" && item.type) {
            // Direct value in array
            const value = extractContentUnderstandingFieldValue(item);
            const boundingRegions = extractBoundingRegionsFromSource(item);
            const spans = extractSpans(item);
            const content = extractContent(item);
            
            category!.fields.push({
              name: "value",
              type: item.type,
              value,
              confidence: item.confidence || null,
              boundingRegions,
              spans,
              content,
              arrayIndex: index,
            });
          }
        });
      } else if (fieldType === "object" && data.valueObject) {
        // Object type - each property becomes a field
        for (const [nestedName, nestedData] of Object.entries(data.valueObject)) {
          const nestedFields = flattenContentUnderstandingFieldWithIndex(nestedName, nestedData as any, null);
          category.fields.push(...nestedFields);
        }
      } else {
        // Primitive value - single field
        const value = extractContentUnderstandingFieldValue(data);
        const boundingRegions = extractBoundingRegionsFromSource(data);
        const spans = extractSpans(data);
        const content = extractContent(data);
        
        category.fields.push({
          name: "value",
          type: fieldType,
          value,
          confidence: data.confidence || null,
          boundingRegions,
          spans,
          content,
          arrayIndex: null,
        });
      }
      
      console.log(`Category "${fieldName}" isArray=${isArray} fields=${category.fields.length}`);
    }
  }

  // Calculate page count from the maximum pageNumber in any bounding region
  let maxPageNumber = 0;
  for (const category of categories) {
    for (const field of category.fields) {
      for (const region of field.boundingRegions || []) {
        if (region.pageNumber > maxPageNumber) {
          maxPageNumber = region.pageNumber;
        }
      }
    }
  }

  return {
    description: response.analyzerId || "Extracted document data",
    categories,
    rawData: response,
    pageCount: maxPageNumber > 0 ? maxPageNumber : undefined,
  };
}

// New flatten function that preserves array index
function flattenContentUnderstandingFieldWithIndex(
  fieldName: string, 
  fieldData: any, 
  arrayIndex: number | null,
  prefix: string = ""
): ExtractedFieldFromJson[] {
  const results: ExtractedFieldFromJson[] = [];
  const fullName = prefix ? `${prefix}.${fieldName}` : fieldName;
  
  if (!fieldData) return results;
  
  const fieldType = fieldData.type || "string";
  
  // Handle nested object types
  if (fieldType === "object" && fieldData.valueObject) {
    for (const [nestedName, nestedData] of Object.entries(fieldData.valueObject)) {
      const nestedFields = flattenContentUnderstandingFieldWithIndex(nestedName, nestedData as any, arrayIndex, fullName);
      results.push(...nestedFields);
    }
    return results;
  }
  
  // Handle nested arrays (arrays within arrays)
  if (fieldType === "array" && fieldData.valueArray) {
    const arr = fieldData.valueArray;
    if (Array.isArray(arr)) {
      arr.forEach((item: any, idx: number) => {
        if (item && item.type === "object" && item.valueObject) {
          for (const [nestedName, nestedData] of Object.entries(item.valueObject)) {
            const nestedFields = flattenContentUnderstandingFieldWithIndex(nestedName, nestedData as any, arrayIndex, `${fullName}[${idx}]`);
            results.push(...nestedFields);
          }
        } else {
          const value = extractContentUnderstandingFieldValue(item);
          results.push({
            name: `${fullName}[${idx}]`,
            type: item?.type || "string",
            value,
            confidence: item?.confidence || null,
            boundingRegions: extractBoundingRegionsFromSource(item),
            spans: extractSpans(item),
            content: extractContent(item),
            arrayIndex,
          });
        }
      });
    }
    return results;
  }
  
  // Primitive value
  const value = extractContentUnderstandingFieldValue(fieldData);
  const boundingRegions = extractBoundingRegionsFromSource(fieldData);
  const spans = extractSpans(fieldData);
  const content = extractContent(fieldData);
  
  results.push({
    name: fullName,
    type: fieldType,
    value,
    confidence: fieldData.confidence || null,
    boundingRegions,
    spans,
    content,
    arrayIndex,
  });
  
  return results;
}

function flattenContentUnderstandingField(
  fieldName: string, 
  fieldData: any, 
  prefix: string = ""
): ExtractedFieldFromJson[] {
  const results: ExtractedFieldFromJson[] = [];
  const fullName = prefix ? `${prefix}_${fieldName}` : fieldName;
  
  if (!fieldData) return results;
  
  const fieldType = fieldData.type || "string";
  
  // Handle object types - flatten nested properties
  if (fieldType === "object" && fieldData.valueObject) {
    for (const [nestedName, nestedData] of Object.entries(fieldData.valueObject)) {
      const nestedFields = flattenContentUnderstandingField(nestedName, nestedData, fullName);
      results.push(...nestedFields);
    }
    return results;
  }
  
  // Handle array types - flatten each item
  if (fieldType === "array" && fieldData.valueArray) {
    const arr = fieldData.valueArray;
    if (Array.isArray(arr)) {
      arr.forEach((item: any, index: number) => {
        if (item && item.type === "object" && item.valueObject) {
          for (const [nestedName, nestedData] of Object.entries(item.valueObject)) {
            const nestedFields = flattenContentUnderstandingField(nestedName, nestedData, `${fullName}_${index}`);
            results.push(...nestedFields);
          }
        } else if (item && typeof item === "object" && item.type) {
          // Item has a type property - process as a structured field
          const itemFields = flattenContentUnderstandingField(String(index), item, fullName);
          results.push(...itemFields);
        } else if (item !== null && item !== undefined) {
          // Primitive value in array - create a simple field
          const primitiveValue = typeof item === "object" ? JSON.stringify(item) : String(item);
          const inferredType = typeof item === "number" ? "number" 
            : typeof item === "boolean" ? "boolean" 
            : "string";
          results.push({
            name: `${fullName}_${index}`,
            type: inferredType,
            value: primitiveValue,
            confidence: null,
            boundingRegions: [],
            spans: [],
            content: primitiveValue,
          });
        }
      });
    }
    return results;
  }
  
  // Extract actual value from the field
  const value = extractContentUnderstandingFieldValue(fieldData);
  const boundingRegions = extractBoundingRegionsFromSource(fieldData);
  const spans = extractSpans(fieldData);
  const content = extractContent(fieldData);
  
  results.push({
    name: fullName,
    type: fieldType,
    value,
    confidence: fieldData.confidence || null,
    boundingRegions,
    spans,
    content,
  });
  
  return results;
}

function extractBoundingRegionsFromSource(fieldData: any): Array<{ pageNumber: number; polygon: number[] }> {
  if (!fieldData) return [];
  
  // Parse the "source" field which contains bounding region data in format like:
  // "D(1,3.2091,3.0540,4.0279,3.0540,4.0279,3.2194,3.2091,3.2194)"
  // Multiple regions can be separated by semicolons:
  // "D(1,x1,y1,...);D(2,x2,y2,...)"
  if (fieldData.source && typeof fieldData.source === "string") {
    const regions: Array<{ pageNumber: number; polygon: number[] }> = [];
    
    // Split by semicolons to handle multiple bounding regions
    const segments = fieldData.source.split(";").map((s: string) => s.trim()).filter(Boolean);
    
    for (const segment of segments) {
      // Match D( or P( prefix with page number and coordinates
      // Regex allows optional whitespace and handles decimal numbers
      const match = segment.match(/[DP]\s*\(\s*(\d+)\s*,\s*([\d.,\s]+)\s*\)/i);
      if (match) {
        const pageNumber = parseInt(match[1], 10);
        const coordsStr = match[2].replace(/\s+/g, "");
        const coords = coordsStr.split(",").map(parseFloat).filter((n: number) => !isNaN(n));
        
        if (coords.length >= 4) {
          regions.push({
            pageNumber,
            polygon: coords,
          });
        }
      }
    }
    
    if (regions.length > 0) {
      return regions;
    }
  }
  
  // Fall back to standard bounding regions
  return extractBoundingRegions(fieldData);
}

function extractContentUnderstandingFieldValue(fieldData: any): string | null {
  if (!fieldData) return null;
  
  if (fieldData.valueString !== undefined) {
    return fieldData.valueString;
  }
  if (fieldData.valueNumber !== undefined) {
    return String(fieldData.valueNumber);
  }
  if (fieldData.valueDate !== undefined) {
    return fieldData.valueDate;
  }
  if (fieldData.valueBoolean !== undefined) {
    return String(fieldData.valueBoolean);
  }
  if (fieldData.valueCurrency !== undefined) {
    const currency = fieldData.valueCurrency;
    return `${currency.currencySymbol || "$"}${currency.amount}`;
  }
  if (fieldData.content !== undefined) {
    return fieldData.content;
  }
  return null;
}

function transformAzureDocumentIntelligenceResponse(response: any): ExtractedDataFromJson {
  const analyzeResult = response.analyzeResult;
  const categories: ExtractedDataFromJson["categories"] = [];
  
  if (analyzeResult.documents && analyzeResult.documents.length > 0) {
    const doc = analyzeResult.documents[0];
    const fields = doc.fields || {};

    const fieldsByCategory: Map<string, ExtractedFieldFromJson[]> = new Map();

    for (const [fieldName, fieldData] of Object.entries(fields)) {
      const data = fieldData as any;
      const categoryName = getCategoryForField(fieldName);

      if (!fieldsByCategory.has(categoryName)) {
        fieldsByCategory.set(categoryName, []);
      }

      const boundingRegions = extractBoundingRegions(data);
      const spans = extractSpans(data);
      const content = extractContent(data);

      fieldsByCategory.get(categoryName)!.push({
        name: fieldName,
        type: data.type || "string",
        value: extractFieldValue(data),
        confidence: data.confidence || null,
        boundingRegions,
        spans,
        content,
      });
    }

    for (const [categoryName, categoryFields] of Array.from(fieldsByCategory.entries())) {
      categories.push({
        name: categoryName,
        isArray: false,
        fields: categoryFields,
      });
    }
  }

  // Calculate page count from the maximum pageNumber in any bounding region
  let maxPageNumber = 0;
  for (const category of categories) {
    for (const field of category.fields) {
      for (const region of field.boundingRegions || []) {
        if (region.pageNumber > maxPageNumber) {
          maxPageNumber = region.pageNumber;
        }
      }
    }
  }

  return {
    description: analyzeResult.modelId || "Extracted document data",
    categories,
    rawData: response,
    pageCount: maxPageNumber > 0 ? maxPageNumber : undefined,
  };
}

function getCategoryForField(fieldName: string): string {
  const lowerName = fieldName.toLowerCase();
  
  if (lowerName.includes("tenant") || lowerName.includes("lessee")) {
    return "Tenant Information";
  }
  if (lowerName.includes("landlord") || lowerName.includes("lessor") || lowerName.includes("owner")) {
    return "Landlord Information";
  }
  if (lowerName.includes("rent") || lowerName.includes("payment") || lowerName.includes("amount") || lowerName.includes("fee")) {
    return "Financial Terms";
  }
  if (lowerName.includes("date") || lowerName.includes("term") || lowerName.includes("period") || lowerName.includes("commence") || lowerName.includes("expir")) {
    return "Lease Terms";
  }
  if (lowerName.includes("address") || lowerName.includes("property") || lowerName.includes("premises") || lowerName.includes("location")) {
    return "Property Details";
  }
  
  return "General Information";
}

function extractFieldValue(fieldData: any): string | null {
  if (fieldData.content) {
    return fieldData.content;
  }
  if (fieldData.valueString) {
    return fieldData.valueString;
  }
  if (fieldData.valueNumber !== undefined) {
    return String(fieldData.valueNumber);
  }
  if (fieldData.valueDate) {
    return fieldData.valueDate;
  }
  if (fieldData.valueCurrency) {
    return `${fieldData.valueCurrency.currencySymbol || "$"}${fieldData.valueCurrency.amount}`;
  }
  if (fieldData.valueArray) {
    return JSON.stringify(fieldData.valueArray);
  }
  if (fieldData.valueObject) {
    return JSON.stringify(fieldData.valueObject);
  }
  return null;
}

export async function getDocumentPdfStream(blobPath: string): Promise<NodeJS.ReadableStream> {
  const client = getContainerClient();
  const blobClient = client.getBlobClient(blobPath);
  const downloadResponse = await blobClient.download();
  
  if (!downloadResponse.readableStreamBody) {
    throw new Error("Failed to download blob");
  }
  
  return downloadResponse.readableStreamBody;
}

export async function getDocumentPdfBuffer(blobPath: string): Promise<Buffer> {
  const client = getContainerClient();
  const blobClient = client.getBlobClient(blobPath);
  const downloadResponse = await blobClient.download();
  
  if (!downloadResponse.readableStreamBody) {
    throw new Error("Failed to download blob");
  }

  const chunks: Buffer[] = [];
  for await (const chunk of downloadResponse.readableStreamBody) {
    chunks.push(Buffer.from(chunk));
  }
  
  return Buffer.concat(chunks);
}

export async function listAllBlobs(): Promise<string[]> {
  const client = getContainerClient();
  const blobs: string[] = [];

  for await (const blob of client.listBlobsFlat()) {
    blobs.push(blob.name);
  }

  return blobs;
}

export async function uploadFileToBlob(
  blobPath: string, 
  content: Buffer, 
  contentType: string
): Promise<void> {
  const client = getContainerClient();
  const blockBlobClient = client.getBlockBlobClient(blobPath);
  
  await blockBlobClient.upload(content, content.length, {
    blobHTTPHeaders: { blobContentType: contentType }
  });
  
  console.log(`Uploaded file to: ${blobPath}`);
}

export async function uploadJsonToBlob(blobPath: string, data: object): Promise<void> {
  const jsonString = JSON.stringify(data, null, 2);
  const buffer = Buffer.from(jsonString, "utf-8");
  
  const client = getContainerClient();
  const blockBlobClient = client.getBlockBlobClient(blobPath);
  
  await blockBlobClient.upload(buffer, buffer.length, {
    blobHTTPHeaders: { blobContentType: "application/json" }
  });
  
  console.log(`Uploaded JSON to: ${blobPath}`);
}

export async function deleteBlob(blobPath: string): Promise<void> {
  try {
    const client = getContainerClient();
    const blobClient = client.getBlobClient(blobPath);
    await blobClient.delete();
    console.log(`Deleted blob: ${blobPath}`);
  } catch (error) {
    console.error(`Failed to delete blob ${blobPath}:`, error);
  }
}

/**
 * Check if a blob exists at the given path
 */
export async function blobExists(blobPath: string): Promise<boolean> {
  try {
    const client = getContainerClient();
    const blobClient = client.getBlobClient(blobPath);
    return await blobClient.exists();
  } catch (error) {
    console.error(`Error checking blob existence ${blobPath}:`, error);
    return false;
  }
}

export async function listBlobsInFolder(folderPath: string): Promise<{ name: string; size: number }[]> {
  const client = getContainerClient();
  const blobs: { name: string; size: number }[] = [];

  for await (const blob of client.listBlobsFlat({ prefix: folderPath })) {
    blobs.push({
      name: blob.name,
      size: blob.properties.contentLength || 0,
    });
  }

  return blobs;
}

/**
 * Get the file size of a specific blob in bytes
 * Returns null if the blob doesn't exist or can't be accessed
 */
export async function getBlobFileSize(blobPath: string): Promise<number | null> {
  try {
    const client = getContainerClient();
    const blobClient = client.getBlobClient(blobPath);
    const properties = await blobClient.getProperties();
    return properties.contentLength ?? null;
  } catch (error) {
    console.error(`Error getting blob size for ${blobPath}:`, error);
    return null;
  }
}

/**
 * Get the current app environment for data isolation
 * Uses APP_ENVIRONMENT env var, defaults to 'development' for dev environments
 */
export function getAppEnvironment(): "development" | "production" {
  const env = process.env.APP_ENVIRONMENT?.toLowerCase();
  if (env === "production" || env === "prod") {
    return "production";
  }
  return "development";
}

/**
 * Get the environment prefix for blob storage paths
 * Returns 'dev/' for development, 'prod/' for production
 */
export function getEnvironmentPrefix(): string {
  return getAppEnvironment() === "production" ? "prod" : "dev";
}

export async function createDocumentSetFolder(name: string): Promise<{ uuid: string; folderPath: string }> {
  const client = getContainerClient();
  const uuid = crypto.randomUUID();
  const envPrefix = getEnvironmentPrefix();
  // Include environment prefix in path: dev/uuid/name/ or prod/uuid/name/
  const folderPath = `${envPrefix}/${uuid}/${name}/`;
  
  const placeholderPath = `${folderPath}.placeholder`;
  const blockBlobClient = client.getBlockBlobClient(placeholderPath);
  await blockBlobClient.upload("", 0);
  
  console.log(`Created document set folder: ${folderPath} (environment: ${getAppEnvironment()})`);
  return { uuid, folderPath };
}

/**
 * Upload a custom icon to Azure Blob Storage
 */
export async function uploadCustomIcon(
  fileBuffer: Buffer,
  fileName: string,
  mimeType: string
): Promise<string> {
  const client = getContainerClient();
  const envPrefix = getEnvironmentPrefix();
  const blobName = `${envPrefix}/icons/${Date.now()}-${fileName}`;
  const blockBlobClient = client.getBlockBlobClient(blobName);
  
  await blockBlobClient.uploadData(fileBuffer, {
    blobHTTPHeaders: { blobContentType: mimeType },
  });
  
  return blobName;
}

/**
 * Get a signed URL for accessing a blob (e.g., custom icon)
 */
export async function getSignedBlobUrl(blobPath: string, expirationMinutes: number = 60): Promise<string> {
  const client = getContainerClient();
  const blockBlobClient = client.getBlockBlobClient(blobPath);
  
  const sasUrl = await blockBlobClient.generateSasUrl({
    permissions: BlobSASPermissions.parse("r"),
    startsOn: new Date(),
    expiresOn: new Date(Date.now() + expirationMinutes * 60 * 1000),
  });
  
  return sasUrl;
}

/**
 * Delete a blob from Azure storage
 */
export async function deleteBlobByPath(blobPath: string): Promise<void> {
  const client = getContainerClient();
  const blockBlobClient = client.getBlockBlobClient(blobPath);
  await blockBlobClient.deleteIfExists();
}
