import ExcelJS from "exceljs";
import { db } from "./db";
import { 
  documents, 
  extractedCategories, 
  extractedFields, 
  analyzerFieldEnumLabels, 
  analyzerFieldLabels,
  folders,
  folderMetadataValues,
  folderTypeMetadataFields,
  documentMetadataValues,
  documentMetadataFields,
} from "@shared/schema";
import { eq, inArray, and, isNull } from "drizzle-orm";
import { getBlobFileSize } from "./azure-storage";
import { calculateFieldAccuracyMetrics } from "./string-similarity";

// Maps analyzer -> categoryName -> { fieldName: customLabel } and category-level labels (null fieldName)
type FieldLabelLookup = Map<string, Map<string, Map<string | null, string>>>;

async function fetchCustomFieldLabelsForAnalyzers(analyzerTypes: string[]): Promise<FieldLabelLookup> {
  const lookup: FieldLabelLookup = new Map();
  
  if (analyzerTypes.length === 0) return lookup;
  
  const records = await db.select().from(analyzerFieldLabels)
    .where(inArray(analyzerFieldLabels.analyzerId, analyzerTypes));
  
  for (const record of records) {
    if (!lookup.has(record.analyzerId)) {
      lookup.set(record.analyzerId, new Map());
    }
    const analyzerMap = lookup.get(record.analyzerId)!;
    
    if (!analyzerMap.has(record.categoryName)) {
      analyzerMap.set(record.categoryName, new Map());
    }
    const categoryMap = analyzerMap.get(record.categoryName)!;
    categoryMap.set(record.fieldName, record.customLabel);
  }
  
  return lookup;
}

function getCustomLabel(
  lookup: FieldLabelLookup,
  analyzerType: string,
  categoryName: string,
  fieldName: string | null,
  defaultLabel: string
): string {
  // Normalize analyzer type to lowercase for lookup (server stores lowercase)
  const normalizedAnalyzer = analyzerType.toLowerCase();
  const analyzerMap = lookup.get(normalizedAnalyzer);
  if (!analyzerMap) return defaultLabel;
  
  // Normalize category name to lowercase for lookup (server stores lowercase)
  const normalizedCategory = categoryName.toLowerCase();
  const categoryMap = analyzerMap.get(normalizedCategory);
  if (!categoryMap) return defaultLabel;
  
  // Normalize field name to lowercase for lookup (server stores lowercase)
  const normalizedField = fieldName?.toLowerCase() || null;
  return categoryMap.get(normalizedField) || defaultLabel;
}

interface ExportField {
  name: string;
  label: string;
  fieldType: string;
  fieldMethod: string | null;
  value: unknown;
  valueType: string;
  confidence: number | null;
  userModified: boolean;
  confirmed: boolean;
  arrayIndex: number | null;
  isNA: boolean;
  categoryName: string;
}

// Maps analyzer -> categoryName.fieldName -> { value: label }
type EnumLabelLookup = Map<string, Map<string, Map<string, string>>>;

async function fetchEnumLabelsForAnalyzers(analyzerTypes: string[]): Promise<EnumLabelLookup> {
  const lookup: EnumLabelLookup = new Map();
  
  if (analyzerTypes.length === 0) return lookup;
  
  const records = await db.select().from(analyzerFieldEnumLabels)
    .where(inArray(analyzerFieldEnumLabels.analyzerId, analyzerTypes));
  
  for (const record of records) {
    if (!lookup.has(record.analyzerId)) {
      lookup.set(record.analyzerId, new Map());
    }
    const analyzerMap = lookup.get(record.analyzerId)!;
    
    // Normalize key: categoryName.fieldName (all lowercase, no spaces/underscores)
    const normalizedCategory = record.categoryName.toLowerCase().replace(/[\s_]/g, "");
    const normalizedField = record.fieldName.toLowerCase().replace(/[\s_]/g, "");
    const key = `${normalizedCategory}.${normalizedField}`;
    
    // Build value -> label map from the enumLabels array
    const valueToLabelMap = new Map<string, string>();
    if (record.enumLabels) {
      for (const mapping of record.enumLabels) {
        valueToLabelMap.set(mapping.value, mapping.label);
      }
    }
    
    analyzerMap.set(key, valueToLabelMap);
  }
  
  return lookup;
}

interface ExportCategory {
  name: string;
  label: string;
  isArray: boolean;
  fields: ExportField[];
}

interface FolderMetadataExport {
  fieldId: number;
  fieldName: string;
  fieldLabel: string;
  value: string | null;
}

interface DocumentMetadataExport {
  fieldId: number;
  fieldName: string;
  fieldLabel: string;
  value: string | null;
}

interface DocumentExport {
  documentId: number;
  documentName: string;
  analyzerType: string;
  analyzerDisplayName: string;
  reviewCompleted: boolean;
  reviewStatus: string;
  lastExtractedAt: string | null;
  updatedAt: string | null;
  modifiedFieldCount: number;
  categories: ExportCategory[];
  folderPath: string | null;
  folderMetadata: FolderMetadataExport[];
  documentMetadata: DocumentMetadataExport[];
}

function parseValue(value: string | null, valueType: string): unknown {
  if (value === null || value === undefined || value === "") return null;
  
  try {
    switch (valueType) {
      case "number":
        const num = parseFloat(value);
        return isNaN(num) ? null : num;
      case "boolean":
        return value === "true";
      case "date":
        return value;
      default:
        return value;
    }
  } catch {
    return value;
  }
}

function formatValueForExcel(value: unknown, valueType: string): string | number | boolean | Date | null {
  if (value === null || value === undefined) return null;
  
  if (valueType === "number" && typeof value === "number") {
    return Math.round(value * 100) / 100;
  }
  
  if (valueType === "boolean") {
    return value === true ? "TRUE" : "FALSE";
  }
  
  if (valueType === "date" && typeof value === "string") {
    return value;
  }
  
  if (typeof value === "string") {
    return value.replace(/[\r\n]+/g, " ").trim();
  }
  
  return String(value);
}

// Compute the status of a document based on review state and modifications
function computeReviewStatus(reviewCompleted: boolean, modifiedFieldCount: number): string {
  if (reviewCompleted) return "Published";
  if (modifiedFieldCount > 0) return "In Review";
  return "Extracted";
}

// Helper to build folder path recursively
async function buildFolderPath(folderId: number, folderCache: Map<number, { name: string; parentFolderId: number | null }>): Promise<string> {
  const folder = folderCache.get(folderId);
  if (!folder) return "";
  
  if (folder.parentFolderId) {
    const parentPath = await buildFolderPath(folder.parentFolderId, folderCache);
    return parentPath ? `${parentPath} > ${folder.name}` : folder.name;
  }
  return folder.name;
}

export async function getDocumentsForExport(documentIds: number[]): Promise<Map<string, DocumentExport[]>> {
  const analyzerGroups = new Map<string, DocumentExport[]>();
  
  const docs = await db.select().from(documents)
    .where(inArray(documents.id, documentIds));
  
  // Accept any document with extractionStatus === "extracted" (even without analyzerType)
  const extractedDocs = docs.filter(d => d.extractionStatus === "extracted");
  
  // Collect all folder IDs from documents
  const folderIds = extractedDocs
    .map(d => d.folderId)
    .filter((id): id is number => id !== null);
  
  // Fetch all folders and build a cache (including parent folders)
  const folderCache = new Map<number, { name: string; parentFolderId: number | null; folderTypeId: number }>();
  if (folderIds.length > 0) {
    // We need to recursively fetch all folders including parents
    const allFolderIds = new Set(folderIds);
    let folderIdsToFetch = [...folderIds];
    
    while (folderIdsToFetch.length > 0) {
      const fetchedFolders = await db.select().from(folders)
        .where(inArray(folders.id, folderIdsToFetch));
      
      const newParentIds: number[] = [];
      for (const f of fetchedFolders) {
        folderCache.set(f.id, { name: f.name, parentFolderId: f.parentFolderId, folderTypeId: f.folderTypeId });
        if (f.parentFolderId && !allFolderIds.has(f.parentFolderId)) {
          allFolderIds.add(f.parentFolderId);
          newParentIds.push(f.parentFolderId);
        }
      }
      folderIdsToFetch = newParentIds;
    }
  }
  
  // Fetch folder metadata values for all relevant folders
  const folderMetadataMap = new Map<number, FolderMetadataExport[]>();
  if (folderIds.length > 0) {
    const metadataValues = await db.select({
      folderId: folderMetadataValues.folderId,
      value: folderMetadataValues.value,
      fieldId: folderTypeMetadataFields.id,
      fieldName: folderTypeMetadataFields.fieldName,
      fieldLabel: folderTypeMetadataFields.fieldLabel,
    })
    .from(folderMetadataValues)
    .innerJoin(folderTypeMetadataFields, eq(folderMetadataValues.metadataFieldId, folderTypeMetadataFields.id))
    .where(inArray(folderMetadataValues.folderId, folderIds));
    
    for (const mv of metadataValues) {
      if (!folderMetadataMap.has(mv.folderId)) {
        folderMetadataMap.set(mv.folderId, []);
      }
      folderMetadataMap.get(mv.folderId)!.push({
        fieldId: mv.fieldId,
        fieldName: mv.fieldName,
        fieldLabel: mv.fieldLabel,
        value: mv.value,
      });
    }
  }
  
  // Fetch document metadata values for all documents
  const docMetadataMap = new Map<number, DocumentMetadataExport[]>();
  if (documentIds.length > 0) {
    const docMetadataValues = await db.select({
      documentId: documentMetadataValues.documentId,
      value: documentMetadataValues.value,
      fieldId: documentMetadataFields.id,
      fieldName: documentMetadataFields.fieldName,
      fieldLabel: documentMetadataFields.fieldLabel,
    })
    .from(documentMetadataValues)
    .innerJoin(documentMetadataFields, eq(documentMetadataValues.metadataFieldId, documentMetadataFields.id))
    .where(inArray(documentMetadataValues.documentId, documentIds));
    
    for (const mv of docMetadataValues) {
      if (!docMetadataMap.has(mv.documentId)) {
        docMetadataMap.set(mv.documentId, []);
      }
      docMetadataMap.get(mv.documentId)!.push({
        fieldId: mv.fieldId,
        fieldName: mv.fieldName,
        fieldLabel: mv.fieldLabel,
        value: mv.value,
      });
    }
  }
  
  for (const doc of extractedDocs) {
    const categories = await db.select().from(extractedCategories)
      .where(eq(extractedCategories.documentId, doc.id));
    
    const exportCategories: ExportCategory[] = [];
    let modifiedFieldCount = 0;
    
    for (const category of categories) {
      const fields = await db.select().from(extractedFields)
        .where(eq(extractedFields.categoryId, category.id));
      
      // Count modified fields
      modifiedFieldCount += fields.filter(f => f.userModified).length;
      
      exportCategories.push({
        name: category.name,
        label: category.label,
        isArray: category.isArray,
        fields: fields.map(f => ({
          name: f.name,
          label: f.label,
          fieldType: f.fieldType,
          fieldMethod: f.fieldMethod,
          value: parseValue(f.value, f.valueType),
          valueType: f.valueType,
          confidence: f.confidence,
          userModified: f.userModified,
          confirmed: f.confirmed,
          arrayIndex: f.arrayIndex,
          isNA: f.isNA,
          categoryName: category.name,
        })),
      });
    }
    
    // Use "Unknown" for documents without analyzerType
    const analyzerType = doc.analyzerType || "Unknown";
    const analyzerDisplayName = analyzerType.replace(/_/g, " ").replace(/\b\w/g, l => l.toUpperCase());
    
    const reviewStatus = computeReviewStatus(doc.reviewCompleted, modifiedFieldCount);
    
    // Build folder path if document is in a folder
    let folderPath: string | null = null;
    if (doc.folderId) {
      folderPath = await buildFolderPath(doc.folderId, folderCache);
    }
    
    // Get folder metadata (from the document's immediate folder)
    const folderMetadata = doc.folderId ? (folderMetadataMap.get(doc.folderId) || []) : [];
    
    // Get document metadata
    const documentMetadata = docMetadataMap.get(doc.id) || [];
    
    const docExport: DocumentExport = {
      documentId: doc.id,
      documentName: doc.name,
      analyzerType,
      analyzerDisplayName,
      reviewCompleted: doc.reviewCompleted,
      reviewStatus,
      lastExtractedAt: doc.lastExtractedAt,
      updatedAt: doc.updatedAt,
      modifiedFieldCount,
      categories: exportCategories,
      folderPath,
      folderMetadata,
      documentMetadata,
    };
    
    if (!analyzerGroups.has(analyzerType)) {
      analyzerGroups.set(analyzerType, []);
    }
    analyzerGroups.get(analyzerType)!.push(docExport);
  }
  
  return analyzerGroups;
}

function sanitizeSheetName(name: string): string {
  return name.replace(/[\\/*?:\[\]]/g, "_").substring(0, 31);
}

interface MainSheetColumnInfo {
  columns: string[];
  folderMetadataFields: Map<string, string>; // fieldName -> fieldLabel
  documentMetadataFields: Map<string, string>; // fieldName -> fieldLabel
  hasFolderColumn: boolean;
}

function buildMainSheetColumns(docs: DocumentExport[]): MainSheetColumnInfo {
  const scalarFieldsSet = new Set<string>();
  const folderMetadataFields = new Map<string, string>();
  const documentMetadataFields = new Map<string, string>();
  
  // Check if any document has a folder
  const hasFolderColumn = docs.some(doc => doc.folderPath !== null);
  
  for (const doc of docs) {
    for (const category of doc.categories) {
      if (!category.isArray) {
        for (const field of category.fields) {
          scalarFieldsSet.add(`${category.name}.${field.name}`);
        }
      }
    }
    
    // Collect all folder metadata field names and labels
    for (const fm of doc.folderMetadata) {
      if (!folderMetadataFields.has(fm.fieldName)) {
        folderMetadataFields.set(fm.fieldName, fm.fieldLabel);
      }
    }
    
    // Collect all document metadata field names and labels
    for (const dm of doc.documentMetadata) {
      if (!documentMetadataFields.has(dm.fieldName)) {
        documentMetadataFields.set(dm.fieldName, dm.fieldLabel);
      }
    }
  }
  
  // Build column order: base columns, folder, folder metadata, document metadata, extracted fields
  const columns: string[] = [
    "documentId", 
    "documentName", 
    "reviewStatus", 
    "reviewCompleted", 
    "lastExtractedAt", 
    "updatedAt"
  ];
  
  if (hasFolderColumn) {
    columns.push("folder");
  }
  
  // Add folder metadata columns (prefixed with "folderMeta:")
  for (const fieldName of Array.from(folderMetadataFields.keys()).sort()) {
    columns.push(`folderMeta:${fieldName}`);
  }
  
  // Add document metadata columns (prefixed with "docMeta:")
  for (const fieldName of Array.from(documentMetadataFields.keys()).sort()) {
    columns.push(`docMeta:${fieldName}`);
  }
  
  // Add extracted field columns
  columns.push(...Array.from(scalarFieldsSet).sort());
  
  return {
    columns,
    folderMetadataFields,
    documentMetadataFields,
    hasFolderColumn,
  };
}

function buildArraySheetColumns(docs: DocumentExport[], categoryName: string): string[] {
  const fieldNamesSet = new Set<string>();
  
  for (const doc of docs) {
    const category = doc.categories.find(c => c.name === categoryName);
    if (category) {
      for (const field of category.fields) {
        fieldNamesSet.add(field.name);
      }
    }
  }
  
  return ["documentId", "documentName", "arrayIndex", ...Array.from(fieldNamesSet).sort()];
}

function getFieldLabelMap(docs: DocumentExport[], customLabelLookup?: FieldLabelLookup): Map<string, string> {
  const labelMap = new Map<string, string>();
  
  for (const doc of docs) {
    for (const category of doc.categories) {
      // Get custom category label if available
      const customCategoryLabel = customLabelLookup 
        ? getCustomLabel(customLabelLookup, doc.analyzerType, category.name, null, category.label)
        : category.label;
      
      for (const field of category.fields) {
        const key = `${category.name}.${field.name}`;
        
        // Get custom field label if available
        const customFieldLabel = customLabelLookup
          ? getCustomLabel(customLabelLookup, doc.analyzerType, category.name, field.name, field.label)
          : field.label;
        
        if (!labelMap.has(key)) {
          labelMap.set(key, `${customCategoryLabel}: ${customFieldLabel}`);
        }
        labelMap.set(field.name, customFieldLabel);
      }
    }
  }
  
  return labelMap;
}

export async function generateExcelWorkbook(docs: DocumentExport[], enumLabelLookup?: EnumLabelLookup, customLabelLookup?: FieldLabelLookup): Promise<ExcelJS.Workbook> {
  const workbook = new ExcelJS.Workbook();
  workbook.created = new Date();
  
  const mainColumnInfo = buildMainSheetColumns(docs);
  const mainColumns = mainColumnInfo.columns;
  const labelMap = getFieldLabelMap(docs, customLabelLookup);
  
  // Helper function to apply custom enum labels to a field value
  const applyEnumLabel = (field: ExportField, analyzerType: string): unknown => {
    if (field.fieldMethod === "classify" && field.value && typeof field.value === "string") {
      const analyzerMap = enumLabelLookup?.get(analyzerType);
      if (analyzerMap) {
        // Normalize category.field key
        const normalizedCategory = field.categoryName.toLowerCase().replace(/[\s_]/g, "");
        const normalizedField = field.name.toLowerCase().replace(/[\s_]/g, "");
        let lookupKey = `${normalizedCategory}.${normalizedField}`;
        
        let valueToLabelMap = analyzerMap.get(lookupKey);
        
        // Try embedded pattern for array fields (e.g., "charge_0_type" -> "charge.type", "charge_detail_0_type" -> "chargedetail.type")
        if (!valueToLabelMap) {
          // Match pattern: anything_NUMBER_anything (where NUMBER is 1+ digits)
          const embeddedMatch = field.name.match(/^(.+)_(\d+)_(.+)$/);
          if (embeddedMatch) {
            // Category is everything before the array index, normalized (no spaces/underscores)
            const embeddedCategory = embeddedMatch[1].toLowerCase().replace(/[\s_]/g, "");
            const actualField = embeddedMatch[3].toLowerCase().replace(/[\s_]/g, "");
            lookupKey = `${embeddedCategory}.${actualField}`;
            valueToLabelMap = analyzerMap.get(lookupKey);
          }
        }
        
        if (valueToLabelMap) {
          return valueToLabelMap.get(field.value) || field.value;
        }
      }
    }
    return field.value;
  };
  
  const mainSheet = workbook.addWorksheet(sanitizeSheetName("Main"));
  
  const mainHeaders = mainColumns.map(col => {
    if (col === "documentId") return "Document ID";
    if (col === "documentName") return "Document Name";
    if (col === "reviewStatus") return "Review Status";
    if (col === "reviewCompleted") return "Human Reviewed";
    if (col === "lastExtractedAt") return "Last Extracted";
    if (col === "updatedAt") return "Updated At";
    if (col === "folder") return "Folder";
    
    // Handle folder metadata columns (prefixed with "folderMeta:")
    if (col.startsWith("folderMeta:")) {
      const fieldName = col.substring("folderMeta:".length);
      const fieldLabel = mainColumnInfo.folderMetadataFields.get(fieldName);
      return fieldLabel ? `Folder: ${fieldLabel}` : fieldName;
    }
    
    // Handle document metadata columns (prefixed with "docMeta:")
    if (col.startsWith("docMeta:")) {
      const fieldName = col.substring("docMeta:".length);
      const fieldLabel = mainColumnInfo.documentMetadataFields.get(fieldName);
      return fieldLabel ? `Doc: ${fieldLabel}` : fieldName;
    }
    
    return labelMap.get(col) || col;
  });
  
  mainSheet.addRow(mainHeaders);
  mainSheet.getRow(1).font = { bold: true };
  mainSheet.getRow(1).fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FFE0E0E0" },
  };
  
  for (const doc of docs) {
    const rowData: (string | number | boolean | null)[] = [];
    
    for (const col of mainColumns) {
      if (col === "documentId") {
        rowData.push(doc.documentId);
      } else if (col === "documentName") {
        rowData.push(doc.documentName);
      } else if (col === "reviewStatus") {
        rowData.push(doc.reviewStatus);
      } else if (col === "reviewCompleted") {
        rowData.push(doc.reviewCompleted ? "Yes" : "No");
      } else if (col === "lastExtractedAt") {
        rowData.push(doc.lastExtractedAt);
      } else if (col === "updatedAt") {
        rowData.push(doc.updatedAt);
      } else if (col === "folder") {
        rowData.push(doc.folderPath);
      } else if (col.startsWith("folderMeta:")) {
        // Folder metadata column
        const fieldName = col.substring("folderMeta:".length);
        const metaValue = doc.folderMetadata.find(fm => fm.fieldName === fieldName);
        rowData.push(metaValue?.value ?? null);
      } else if (col.startsWith("docMeta:")) {
        // Document metadata column
        const fieldName = col.substring("docMeta:".length);
        const metaValue = doc.documentMetadata.find(dm => dm.fieldName === fieldName);
        rowData.push(metaValue?.value ?? null);
      } else {
        const [categoryName, fieldName] = col.split(".");
        const category = doc.categories.find(c => c.name === categoryName && !c.isArray);
        const field = category?.fields.find(f => f.name === fieldName);
        // If field is marked N/A, show "N/A" as value regardless of actual data
        if (field?.isNA) {
          rowData.push("N/A");
        } else if (field) {
          // Apply custom enum labels for classify fields
          const displayValue = applyEnumLabel(field, doc.analyzerType);
          rowData.push(formatValueForExcel(displayValue, field.valueType) as string | number | boolean | null);
        } else {
          rowData.push(null);
        }
      }
    }
    
    mainSheet.addRow(rowData);
  }
  
  mainColumns.forEach((_, idx) => {
    const col = mainSheet.getColumn(idx + 1);
    col.width = 20;
  });
  
  const arrayCategories = new Set<string>();
  for (const doc of docs) {
    for (const category of doc.categories) {
      if (category.isArray) {
        arrayCategories.add(category.name);
      }
    }
  }
  
  for (const categoryName of Array.from(arrayCategories)) {
    const categoryLabel = docs
      .flatMap(d => d.categories)
      .find(c => c.name === categoryName)?.label || categoryName;
    
    const sheet = workbook.addWorksheet(sanitizeSheetName(categoryLabel));
    const columns = buildArraySheetColumns(docs, categoryName);
    
    const headers = columns.map(col => {
      if (col === "documentId") return "Document ID";
      if (col === "documentName") return "Document Name";
      if (col === "arrayIndex") return "Item Index";
      return labelMap.get(col) || col;
    });
    
    sheet.addRow(headers);
    sheet.getRow(1).font = { bold: true };
    sheet.getRow(1).fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FFE0E0E0" },
    };
    
    for (const doc of docs) {
      const category = doc.categories.find(c => c.name === categoryName);
      if (!category) continue;
      
      const arrayIndices = Array.from(new Set(category.fields.map(f => f.arrayIndex))).filter(i => i !== null).sort((a, b) => (a ?? 0) - (b ?? 0));
      
      for (const arrayIndex of arrayIndices) {
        const rowData: (string | number | boolean | null)[] = [];
        
        for (const col of columns) {
          if (col === "documentId") {
            rowData.push(doc.documentId);
          } else if (col === "documentName") {
            rowData.push(doc.documentName);
          } else if (col === "arrayIndex") {
            rowData.push(arrayIndex);
          } else {
            const field = category.fields.find(f => f.name === col && f.arrayIndex === arrayIndex);
            // If field is marked N/A, show "N/A" as value regardless of actual data
            if (field?.isNA) {
              rowData.push("N/A");
            } else if (field) {
              // Apply custom enum labels for classify fields
              const displayValue = applyEnumLabel(field, doc.analyzerType);
              rowData.push(formatValueForExcel(displayValue, field.valueType) as string | number | boolean | null);
            } else {
              rowData.push(null);
            }
          }
        }
        
        sheet.addRow(rowData);
      }
    }
    
    columns.forEach((_, idx) => {
      const col = sheet.getColumn(idx + 1);
      col.width = 20;
    });
  }
  
  return workbook;
}

// Helper to sanitize names for filenames
function sanitizeForFilename(name: string): string {
  return name.replace(/[^a-zA-Z0-9\s]/g, '').replace(/\s+/g, '_');
}

// Helper to generate timestamp for filenames
function generateTimestamp(): string {
  const now = new Date();
  return now.toISOString()
    .replace(/[-:]/g, '')
    .replace('T', '_')
    .substring(0, 15);
}

export interface ExportContext {
  clientName?: string;
  projectName?: string;
}

export async function generateBulkExportZip(
  documentIds: number[], 
  context?: ExportContext
): Promise<{ filename: string; buffer: Buffer }[]> {
  const analyzerGroups = await getDocumentsForExport(documentIds);
  const files: { filename: string; buffer: Buffer }[] = [];
  
  const timestamp = generateTimestamp();
  
  // Build filename prefix from client and project names
  const parts: string[] = [];
  if (context?.clientName) {
    parts.push(sanitizeForFilename(context.clientName));
  }
  if (context?.projectName) {
    parts.push(sanitizeForFilename(context.projectName));
  }
  const contextPrefix = parts.length > 0 ? parts.join('_') + '_' : '';
  
  console.log(`Bulk export: Found ${analyzerGroups.size} analyzer group(s) for ${documentIds.length} documents`);
  
  // Fetch custom enum labels and custom field labels for all analyzer types at once
  const analyzerTypes = Array.from(analyzerGroups.keys());
  const enumLabelLookup = await fetchEnumLabelsForAnalyzers(analyzerTypes);
  const customLabelLookup = await fetchCustomFieldLabelsForAnalyzers(analyzerTypes);
  
  for (const [analyzerType, docs] of Array.from(analyzerGroups)) {
    console.log(`  - Analyzer type "${analyzerType}": ${docs.length} document(s)`);
    const displayName = docs[0]?.analyzerDisplayName || analyzerType;
    const workbook = await generateExcelWorkbook(docs, enumLabelLookup, customLabelLookup);
    
    const buffer = await workbook.xlsx.writeBuffer() as Buffer;
    const safeAnalyzerName = sanitizeForFilename(displayName);
    
    // Format: {ClientName}_{ProjectName}_{AnalyzerLabel}_{Timestamp}.xlsx
    const filename = `${contextPrefix}${safeAnalyzerName}_${timestamp}.xlsx`;
    console.log(`  - Generated file: ${filename}`);
    files.push({
      filename,
      buffer,
    });
  }
  
  console.log(`Bulk export: Returning ${files.length} file(s)`);
  return files;
}

interface StatusReportRow {
  documentId: number;
  documentName: string;
  analyzerType: string;
  reviewStatus: string;
  isProblematic: boolean;
  problematicReasons: string[];
  uploadedBy: string | null;
  uploadDate: string | null;
  lastModified: string | null;
  extractionDate: string | null;
  pageCount: number | null;
  reviewTimeSeconds: number;
  totalFields: number;
  correctFields: number;
  partialFields: number;
  wrongFields: number;
  naFields: number;
  aiAccuracy: number | null;
  uploadDurationMs: number | null;
  combineDurationMs: number | null;
  extractionDurationMs: number | null;
  fileSizeBytes: number | null;
}

function formatReviewTime(totalSeconds: number): string {
  const hours = Math.floor(totalSeconds / 3600);
  const minutes = Math.floor((totalSeconds % 3600) / 60);
  const seconds = totalSeconds % 60;
  return `${hours.toString().padStart(2, '0')}:${minutes.toString().padStart(2, '0')}:${seconds.toString().padStart(2, '0')}`;
}

export async function generateStatusReportWorkbook(documentIds?: number[]): Promise<ExcelJS.Workbook> {
  let allDocs;
  if (documentIds && documentIds.length > 0) {
    allDocs = await db.select().from(documents).where(inArray(documents.id, documentIds));
  } else {
    allDocs = await db.select().from(documents);
  }
  
  const rows: StatusReportRow[] = [];
  
  for (const doc of allDocs) {
    const fields = await db.select().from(extractedFields)
      .where(eq(extractedFields.documentId, doc.id));
    
    // Use the new accuracy metrics that categorize modified fields
    const metrics = calculateFieldAccuracyMetrics(fields);
    const { totalFields, correctFields, partialFields, wrongFields, naFields, aiAccuracy: rawAccuracy } = metrics;
    
    // Round accuracy to 2 decimal places
    const aiAccuracy = rawAccuracy !== null ? Math.round(rawAccuracy * 100) / 100 : null;
    
    const analyzerDisplayName = doc.analyzerType 
      ? doc.analyzerType.replace(/_/g, " ").replace(/\b\w/g, l => l.toUpperCase())
      : "Unknown";
    
    // Get file size - use the azureBlobPath (which points to combined.pdf if it exists,
    // or the single uploaded file otherwise)
    let fileSizeBytes: number | null = null;
    if (doc.azureBlobPath) {
      fileSizeBytes = await getBlobFileSize(doc.azureBlobPath);
    }
    
    rows.push({
      documentId: doc.id,
      documentName: doc.name,
      analyzerType: analyzerDisplayName,
      reviewStatus: doc.reviewCompleted ? "Completed" : "Pending",
      isProblematic: doc.isProblematic ?? false,
      problematicReasons: (doc.problematicReasons as string[]) ?? [],
      uploadedBy: doc.createdBy,
      uploadDate: doc.createdAt,
      lastModified: doc.updatedAt,
      extractionDate: doc.lastExtractedAt,
      pageCount: doc.pageCount,
      reviewTimeSeconds: doc.totalReviewTimeSeconds || 0,
      totalFields,
      correctFields,
      partialFields,
      wrongFields,
      naFields,
      aiAccuracy,
      uploadDurationMs: doc.uploadDurationMs,
      combineDurationMs: doc.combineDurationMs,
      extractionDurationMs: doc.extractionDurationMs,
      fileSizeBytes,
    });
  }
  
  const workbook = new ExcelJS.Workbook();
  workbook.created = new Date();
  
  const sheet = workbook.addWorksheet("Status Report");
  
  const headers = [
    "ID",
    "Document Name",
    "Analyzer Type",
    "Review Status",
    "Problematic",
    "Problematic Reasons",
    "Uploaded By",
    "Upload Date",
    "Last Modified",
    "Extraction Date",
    "Page Count",
    "File Size (MB)",
    "Review Time",
    "Total Fields",
    "AI Correct",
    "AI Partial",
    "AI Wrong",
    "N/A Fields",
    "AI Accuracy %",
    "Upload Time (s)",
    "Combine Time (s)",
    "Extraction Time (s)"
  ];
  
  sheet.addRow(headers);
  sheet.getRow(1).font = { bold: true };
  sheet.getRow(1).fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FF003850" },
  };
  sheet.getRow(1).font = { bold: true, color: { argb: "FFFFFFFF" } };
  
  // Helper to format date with timestamp for Excel export
  const formatDateTimeForExcel = (dateStr: string | null): string => {
    if (!dateStr) return "";
    const date = new Date(dateStr);
    // Format as YYYY-MM-DD HH:MM:SS
    return date.toISOString().replace('T', ' ').replace(/\.\d{3}Z$/, '');
  };

  for (const row of rows) {
    sheet.addRow([
      row.documentId,
      row.documentName,
      row.analyzerType,
      row.reviewStatus,
      row.isProblematic ? "Yes" : "No",
      row.problematicReasons.length > 0 ? row.problematicReasons.join("; ") : "",
      row.uploadedBy ?? "",
      formatDateTimeForExcel(row.uploadDate),
      formatDateTimeForExcel(row.lastModified),
      formatDateTimeForExcel(row.extractionDate),
      row.pageCount ?? null,
      row.fileSizeBytes !== null ? row.fileSizeBytes / (1024 * 1024) : null, // Convert bytes to MB
      formatReviewTime(row.reviewTimeSeconds),
      row.totalFields,
      row.correctFields,
      row.partialFields,
      row.wrongFields,
      row.naFields,
      row.aiAccuracy !== null ? row.aiAccuracy / 100 : null,
      row.uploadDurationMs !== null ? row.uploadDurationMs / 1000 : null,
      row.combineDurationMs !== null ? row.combineDurationMs / 1000 : null,
      row.extractionDurationMs !== null ? row.extractionDurationMs / 1000 : null,
    ]);
  }
  
  // Apply number formatting to columns (shifted by 2 due to Problematic columns at 5 and 6)
  // Column 1 (ID) - integer
  sheet.getColumn(1).numFmt = '0';
  // Column 11 (Page Count) - integer
  sheet.getColumn(11).numFmt = '0';
  // Column 12 (File Size MB) - 2 decimal places
  sheet.getColumn(12).numFmt = '0.00';
  // Columns 14-18 (Total, Correct, Partial, Wrong, N/A Fields) - integer
  sheet.getColumn(14).numFmt = '0';
  sheet.getColumn(15).numFmt = '0';
  sheet.getColumn(16).numFmt = '0';
  sheet.getColumn(17).numFmt = '0';
  sheet.getColumn(18).numFmt = '0';
  // Column 19 (AI Accuracy) - percentage
  sheet.getColumn(19).numFmt = '0.0%';
  // Columns 20-22 (Duration times) - 2 decimal places
  sheet.getColumn(20).numFmt = '0.00';
  sheet.getColumn(21).numFmt = '0.00';
  sheet.getColumn(22).numFmt = '0.00';
  
  // Column widths (added 12, 25 for Problematic and Problematic Reasons)
  const columnWidths = [8, 30, 20, 15, 12, 25, 20, 20, 20, 20, 12, 15, 12, 12, 12, 12, 12, 12, 15, 15, 15, 15];
  columnWidths.forEach((width, idx) => {
    sheet.getColumn(idx + 1).width = width;
  });
  
  for (let i = 2; i <= rows.length + 1; i++) {
    // Review Status column (column 4)
    const statusCell = sheet.getCell(i, 4);
    if (statusCell.value === "Completed") {
      statusCell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FFD4EDDA" },
      };
      statusCell.font = { color: { argb: "FF155724" } };
    } else {
      statusCell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FFFFF3CD" },
      };
      statusCell.font = { color: { argb: "FF856404" } };
    }
    
    // Problematic column (column 5) - red background if "Yes"
    const problematicCell = sheet.getCell(i, 5);
    if (problematicCell.value === "Yes") {
      problematicCell.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FFF8D7DA" },
      };
      problematicCell.font = { color: { argb: "FF721C24" } };
    }
  }
  
  return workbook;
}
