import { sql } from "drizzle-orm";
import { pgTable, text, varchar, integer, real, jsonb, serial, boolean, timestamp, index, uniqueIndex } from "drizzle-orm/pg-core";
import { createInsertSchema } from "drizzle-zod";
import { z } from "zod";

export * from "./models/auth";
export * from "./models/chat";

export const roleEnum = ["super_admin", "client_admin", "user"] as const;
export type UserRole = typeof roleEnum[number];

export const userClientAccess = pgTable("user_client_access", {
  id: serial("id").primaryKey(),
  userId: varchar("user_id").notNull(),
  clientId: integer("client_id").notNull(),
  role: text("role").notNull().default("user"),
  createdAt: text("created_at").default(sql`CURRENT_TIMESTAMP`),
});

export const userProjectAccess = pgTable("user_project_access", {
  id: serial("id").primaryKey(),
  userId: varchar("user_id").notNull(),
  projectId: integer("project_id").notNull(),
  role: text("role").notNull().default("user"),
  createdAt: text("created_at").default(sql`CURRENT_TIMESTAMP`),
});

export const insertUserClientAccessSchema = createInsertSchema(userClientAccess).omit({ id: true, createdAt: true });
export const insertUserProjectAccessSchema = createInsertSchema(userProjectAccess).omit({ id: true, createdAt: true });

export type InsertUserClientAccess = z.infer<typeof insertUserClientAccessSchema>;
export type InsertUserProjectAccess = z.infer<typeof insertUserProjectAccessSchema>;
export type UserClientAccess = typeof userClientAccess.$inferSelect;
export type UserProjectAccess = typeof userProjectAccess.$inferSelect;

// Environment types for data isolation between dev/prod
export const environmentEnum = ["development", "production"] as const;
export type AppEnvironment = typeof environmentEnum[number];

export const documents = pgTable("documents", {
  id: serial("id").primaryKey(),
  name: text("name").notNull(),
  description: text("description"),
  pdfPath: text("pdf_path"),
  azureBlobPath: text("azure_blob_path").unique(),
  azureFolderName: text("azure_folder_name"),
  reviewCompleted: boolean("review_completed").notNull().default(false),
  extractionStatus: text("extraction_status").notNull().default("none"),
  extractionJobId: text("extraction_job_id"),
  extractionError: text("extraction_error"),
  extractionStartedAt: text("extraction_started_at"),
  lastExtractedAt: text("last_extracted_at"),
  analyzerType: text("analyzer_type"),
  updatedAt: text("updated_at"),
  updatedBy: text("updated_by"),
  createdAt: text("created_at").default(sql`now()`),
  createdBy: text("created_by"),
  totalReviewTimeSeconds: integer("total_review_time_seconds").notNull().default(0),
  pageCount: integer("page_count"),
  // Multi-tenancy: associates document with a project (optional for backward compatibility)
  projectId: integer("project_id"),
  // Processing time metrics (in milliseconds)
  uploadDurationMs: integer("upload_duration_ms"),
  combineDurationMs: integer("combine_duration_ms"),
  extractionDurationMs: integer("extraction_duration_ms"),
  // Intelligent extraction tracking
  hasExtracted: boolean("has_extracted").notNull().default(false),
  lastExtractedFileOrder: jsonb("last_extracted_file_order").$type<string[]>(),
  extractionVersion: integer("extraction_version").notNull().default(0),
  // Environment isolation: dev/prod data separation when sharing Azure resources
  environment: text("environment").notNull().default("production"),
  // Page mapping for combined PDF - maps each file to its page range in combined.pdf
  // Used to translate bounding box coordinates when viewing individual documents
  filePageMapping: jsonb("file_page_mapping").$type<import("./schema").FilePageMapping[]>(),
  // Problematic status - documents flagged for issues with optional reasons
  isProblematic: boolean("is_problematic").notNull().default(false),
  problematicReasons: jsonb("problematic_reasons").$type<string[]>().default([]),
  // Folder assignment - documents can be organized into folders within a project
  folderId: integer("folder_id"),
});

export const documentFiles = pgTable("document_files", {
  id: serial("id").primaryKey(),
  documentId: integer("document_id").notNull().references(() => documents.id),
  fileName: text("file_name").notNull(),
  blobPath: text("blob_path").notNull(),
  fileSize: integer("file_size"),
  sortOrder: integer("sort_order").notNull().default(0),
  uploadedAt: text("uploaded_at").notNull(),
  // Track extraction status for incremental extraction
  extractedInVersion: integer("extracted_in_version"),
  // Page count of this individual PDF file (set during combine)
  pageCount: integer("page_count"),
});

// Type for page offset mapping - maps file blob paths to their page ranges in combined PDF
export interface FilePageMapping {
  blobPath: string;
  fileName: string;
  startPage: number;  // 1-indexed page number in combined PDF
  endPage: number;    // 1-indexed page number in combined PDF (inclusive)
  pageCount: number;  // Number of pages in this file
}

/**
 * Archive table for storing previous extraction states before re-extraction
 * Used for internal record-keeping when files are rearranged
 */
export const extractionArchives = pgTable("extraction_archives", {
  id: serial("id").primaryKey(),
  documentId: integer("document_id").notNull().references(() => documents.id),
  version: integer("version").notNull(),
  combinedPdfPath: text("combined_pdf_path"),
  extractionDataPath: text("extraction_data_path"),
  fileOrder: jsonb("file_order").$type<string[]>(),
  reviewCompleted: boolean("review_completed").notNull().default(false),
  analyzerType: text("analyzer_type"),
  archivedAt: text("archived_at").notNull(),
  archivedReason: text("archived_reason").notNull(), // 'file_rearrangement', 'file_removal', etc.
});

export const extractedCategories = pgTable("extracted_categories", {
  id: serial("id").primaryKey(),
  documentId: integer("document_id").notNull().references(() => documents.id),
  name: text("name").notNull(),
  label: text("label").notNull(),
  description: text("description"),
  isArray: boolean("is_array").notNull().default(false),
});

export interface FieldSpan {
  offset: number;
  length: number;
}

export const extractedFields = pgTable("extracted_fields", {
  id: serial("id").primaryKey(),
  categoryId: integer("category_id").notNull().references(() => extractedCategories.id),
  documentId: integer("document_id").notNull().references(() => documents.id),
  name: text("name").notNull(),
  label: text("label").notNull(),
  description: text("description"),
  fieldType: text("field_type").notNull(),
  fieldMethod: text("field_method").notNull().default("extract"),
  enumValues: jsonb("enum_values").$type<string[]>(),
  category: text("category").notNull(),
  arrayIndex: integer("array_index"),
  value: text("value"),
  valueType: text("value_type").notNull(),
  confidence: real("confidence"),
  boundingRegions: jsonb("bounding_regions").$type<BoundingRegion[]>(),
  spans: jsonb("spans").$type<FieldSpan[]>(),
  sourceContent: text("source_content"),
  userModified: boolean("user_modified").notNull().default(false),
  confirmed: boolean("confirmed").notNull().default(false),
  isNA: boolean("is_na").notNull().default(false),
  originalValue: text("original_value"),
  originalBoundingRegions: jsonb("original_bounding_regions").$type<BoundingRegion[]>(),
  originalSpans: jsonb("original_spans").$type<FieldSpan[]>(),
  originalConfidence: real("original_confidence"),
  // Incremental extraction tracking
  extractionVersion: integer("extraction_version").notNull().default(1),
  isFromIncremental: boolean("is_from_incremental").notNull().default(false),
  sourceFileId: integer("source_file_id"),
  // Conflict resolution for single-value fields
  hasConflict: boolean("has_conflict").notNull().default(false),
  conflictingValue: text("conflicting_value"),
  conflictingBoundingRegions: jsonb("conflicting_bounding_regions").$type<BoundingRegion[]>(),
  conflictingConfidence: real("conflicting_confidence"),
  conflictResolved: boolean("conflict_resolved").notNull().default(false),
});

// Sub-field structure for object type fields
export interface FieldSubField {
  name: string;
  label: string;
  description: string | null;
  type: string;
  order: number;
}

export const fieldSchemaDefinitions = pgTable("field_schema_definitions", {
  id: serial("id").primaryKey(),
  analyzerId: text("analyzer_id").notNull(),
  categoryName: text("category_name").notNull(),
  categoryLabel: text("category_label").notNull(),
  categoryDescription: text("category_description"),
  categoryIsArray: boolean("category_is_array").notNull().default(false),
  categoryOrder: integer("category_order").notNull().default(0),
  fieldName: text("field_name").notNull(),
  fieldLabel: text("field_label").notNull(),
  fieldDescription: text("field_description"),
  fieldType: text("field_type").notNull(),
  fieldMethod: text("field_method").notNull().default("extract"),
  fieldEnumValues: jsonb("field_enum_values").$type<string[]>(),
  fieldOrder: integer("field_order").notNull().default(0),
  // Sub-fields for object type fields
  subFields: jsonb("sub_fields").$type<FieldSubField[]>(),
}, (table) => [
  uniqueIndex("field_schema_analyzer_category_field_idx").on(table.analyzerId, table.categoryName, table.fieldName),
]);

export const analyzerDisplayNames = pgTable("analyzer_display_names", {
  analyzerId: text("analyzer_id").primaryKey(),
  displayName: text("display_name"),
  hidden: boolean("hidden").notNull().default(false),
  schemaLastRefreshedAt: timestamp("schema_last_refreshed_at"),
});

/**
 * Custom field ordering per analyzer
 * Allows admins to define custom display order for categories and fields
 * This order is used as "Default" in the review app when viewing documents with this analyzer
 */
export interface CustomFieldOrderCategory {
  categoryName: string;
  fields: string[]; // Field names in desired order
}

export const analyzerCustomFieldOrder = pgTable("analyzer_custom_field_order", {
  analyzerId: text("analyzer_id").primaryKey(),
  // Array of categories in desired order, each containing ordered field names
  categoryOrder: jsonb("category_order").$type<CustomFieldOrderCategory[]>().notNull(),
  updatedAt: text("updated_at").notNull().default(sql`now()`),
  updatedBy: text("updated_by"),
});

/**
 * Custom enum labels for classify fields
 * Allows admins to define user-friendly labels for dropdown options
 * and control the sort order of options in the dropdown
 */
export interface EnumLabelMapping {
  value: string;      // Original enum value from Azure
  label: string;      // User-friendly display label
  sortOrder: number;  // Display order in dropdown
}

export const analyzerFieldEnumLabels = pgTable("analyzer_field_enum_labels", {
  id: serial("id").primaryKey(),
  analyzerId: text("analyzer_id").notNull(),
  categoryName: text("category_name").notNull(),
  fieldName: text("field_name").notNull(),
  // Array of enum value to label mappings with sort order
  enumLabels: jsonb("enum_labels").$type<EnumLabelMapping[]>().notNull(),
  updatedAt: text("updated_at").notNull().default(sql`now()`),
  updatedBy: text("updated_by"),
}, (table) => [
  uniqueIndex("analyzer_field_enum_labels_idx").on(table.analyzerId, table.categoryName, table.fieldName),
]);

/**
 * Custom field labels per analyzer - allows admins to override default field/category labels
 * from the schema with user-friendly display names
 */
export const analyzerFieldLabels = pgTable("analyzer_field_labels", {
  id: serial("id").primaryKey(),
  analyzerId: text("analyzer_id").notNull(),
  categoryName: text("category_name").notNull(),
  fieldName: text("field_name"), // null means this is a category label override
  customLabel: text("custom_label").notNull(),
  updatedAt: text("updated_at").notNull().default(sql`now()`),
  updatedBy: text("updated_by"),
}, (table) => [
  uniqueIndex("analyzer_field_labels_idx").on(table.analyzerId, table.categoryName, table.fieldName),
]);

// Multi-tenancy tables for clients, projects, and project-specific analyzer configurations

/**
 * Client feature flags type definition
 * All features default to false if not specified
 */
export interface ClientFeatureFlags {
  comparison?: boolean;  // AI-powered lease comparison feature
  outline?: boolean;     // Document outline navigation feature (section outline)
  search?: boolean;      // Advanced document search feature (smart search)
  rentRoll?: boolean;    // Rent Roll report builder with Excel export
}

/**
 * Registry of all available client-level features with metadata
 */
export const CLIENT_FEATURE_REGISTRY: Record<keyof ClientFeatureFlags, { 
  label: string; 
  description: string; 
  defaultValue: boolean 
}> = {
  comparison: {
    label: "Lease Comparison",
    description: "AI-powered side-by-side comparison of lease documents",
    defaultValue: false,
  },
  outline: {
    label: "Section Outline",
    description: "Document outline navigation for quick section access",
    defaultValue: false,
  },
  search: {
    label: "Smart Search",
    description: "Advanced search capabilities across document content",
    defaultValue: false,
  },
  rentRoll: {
    label: "Rent Roll Reports",
    description: "Build and export rent roll reports from extracted document data",
    defaultValue: false,
  },
};

/**
 * Clients represent organizations that own projects
 * Example: "MRI Software" as a client
 */
export const clients = pgTable("clients", {
  id: serial("id").primaryKey(),
  name: text("name").notNull().unique(),
  mriClientId: text("mri_client_id").unique(), // Nullable for backwards compatibility, unique when set
  description: text("description"),
  createdAt: text("created_at").notNull().default(sql`now()`),
  updatedAt: text("updated_at"),
  // Feature flags stored as JSON for extensibility
  featureFlags: jsonb("feature_flags").$type<ClientFeatureFlags>().notNull().default({}),
});

/**
 * Projects are containers for documents with specific analyzer configurations
 * Each project belongs to exactly one client
 * Example: "PD Demo" project under "MRI Software" client
 */
export const projects = pgTable("projects", {
  id: serial("id").primaryKey(),
  clientId: integer("client_id").notNull().references(() => clients.id),
  name: text("name").notNull(),
  description: text("description"),
  createdAt: text("created_at").notNull().default(sql`now()`),
  updatedAt: text("updated_at"),
  // Feature flags for project-level settings
  enableSmartSearch: boolean("enable_smart_search").notNull().default(false),
  enableSectionOutline: boolean("enable_section_outline").notNull().default(false),
});

/**
 * Junction table linking projects to their enabled analyzers
 * Defines which analyzer types are available for documents in a project
 */
export const projectAnalyzers = pgTable("project_analyzers", {
  id: serial("id").primaryKey(),
  projectId: integer("project_id").notNull().references(() => projects.id),
  analyzerId: text("analyzer_id").notNull(),
  enabled: boolean("enabled").notNull().default(true),
});

/**
 * Field groups defined at the analyzer level (defaults)
 * These groups organize fields into logical sections for review
 * Example groups: "Rent Terms", "Landlord Information", "Key Dates"
 */
export const analyzerFieldGroups = pgTable("analyzer_field_groups", {
  id: serial("id").primaryKey(),
  analyzerId: text("analyzer_id").notNull(),
  name: text("name").notNull(),
  displayOrder: integer("display_order").notNull().default(0),
  description: text("description"),
  createdAt: text("created_at").notNull().default(sql`now()`),
});

/**
 * Maps fields to groups at the analyzer level (defaults)
 */
export const analyzerFieldGroupAssignments = pgTable("analyzer_field_group_assignments", {
  id: serial("id").primaryKey(),
  groupId: integer("group_id").notNull().references(() => analyzerFieldGroups.id, { onDelete: "cascade" }),
  fieldName: text("field_name").notNull(),
  displayOrder: integer("display_order").notNull().default(0),
});

/**
 * Project-level field groups (overrides analyzer defaults)
 * Projects can customize or create their own groups
 */
export const projectFieldGroups = pgTable("project_field_groups", {
  id: serial("id").primaryKey(),
  projectId: integer("project_id").notNull().references(() => projects.id, { onDelete: "cascade" }),
  analyzerId: text("analyzer_id").notNull(),
  name: text("name").notNull(),
  displayOrder: integer("display_order").notNull().default(0),
  description: text("description"),
  sourceGroupId: integer("source_group_id").references(() => analyzerFieldGroups.id),
  isCustom: boolean("is_custom").notNull().default(false),
  createdAt: text("created_at").notNull().default(sql`now()`),
});

/**
 * Project-level field-to-group assignments (overrides analyzer defaults)
 */
export const projectFieldGroupAssignments = pgTable("project_field_group_assignments", {
  id: serial("id").primaryKey(),
  groupId: integer("group_id").notNull().references(() => projectFieldGroups.id, { onDelete: "cascade" }),
  fieldName: text("field_name").notNull(),
  displayOrder: integer("display_order").notNull().default(0),
});

/**
 * Audit log for tracking all field value changes
 * Records the source of each change (AI extraction, Human edit, N/A marking, etc.)
 */
export const fieldAuditLog = pgTable("field_audit_log", {
  id: serial("id").primaryKey(),
  documentId: integer("document_id").notNull().references(() => documents.id),
  fieldId: integer("field_id").references(() => extractedFields.id), // Nullable for deleted fields
  fieldName: text("field_name").notNull(),
  fieldLabel: text("field_label").notNull(),
  categoryName: text("category_name").notNull(),
  arrayIndex: integer("array_index"),
  action: text("action").notNull(), // 'created', 'updated', 'confirmed', 'marked_na', 'unmarked_na'
  source: text("source").notNull(), // 'ai_extraction', 'human_edit', 'human_confirm', 'system'
  previousValue: text("previous_value"),
  newValue: text("new_value"),
  previousIsNA: boolean("previous_is_na"),
  newIsNA: boolean("new_is_na"),
  confidence: real("confidence"),
  userId: text("user_id"), // For future use when user auth is implemented
  timestamp: text("timestamp").notNull(),
});

/**
 * API Logs for tracking Azure API calls and system events
 * Super admin only feature for debugging and auditing
 */
export const apiLogs = pgTable("api_logs", {
  id: serial("id").primaryKey(),
  timestamp: text("timestamp").notNull().default(sql`now()`),
  type: text("type").notNull(), // 'azure_api', 'system', 'error'
  endpoint: text("endpoint"),
  method: text("method"),
  requestPayload: text("request_payload"),
  responsePayload: text("response_payload"),
  statusCode: integer("status_code"),
  durationMs: integer("duration_ms"),
  errorMessage: text("error_message"),
  documentId: integer("document_id"),
  userId: text("user_id"),
});

export const insertDocumentSchema = createInsertSchema(documents).omit({ id: true });
export const insertCategorySchema = createInsertSchema(extractedCategories).omit({ id: true });
export const insertFieldSchema = createInsertSchema(extractedFields).omit({ id: true });
export const insertFieldSchemaDefinitionSchema = createInsertSchema(fieldSchemaDefinitions).omit({ id: true });
export const insertDocumentFileSchema = createInsertSchema(documentFiles).omit({ id: true });
export const insertExtractionArchiveSchema = createInsertSchema(extractionArchives).omit({ id: true });
export const insertAnalyzerDisplayNameSchema = createInsertSchema(analyzerDisplayNames);
export const insertAnalyzerCustomFieldOrderSchema = createInsertSchema(analyzerCustomFieldOrder);
export const insertAnalyzerFieldEnumLabelsSchema = createInsertSchema(analyzerFieldEnumLabels).omit({ id: true });
export const insertAnalyzerFieldLabelsSchema = createInsertSchema(analyzerFieldLabels).omit({ id: true });
export const insertClientSchema = createInsertSchema(clients).omit({ id: true });
export const insertProjectSchema = createInsertSchema(projects).omit({ id: true });
export const insertProjectAnalyzerSchema = createInsertSchema(projectAnalyzers).omit({ id: true });
export const insertAnalyzerFieldGroupSchema = createInsertSchema(analyzerFieldGroups).omit({ id: true, createdAt: true });
export const insertAnalyzerFieldGroupAssignmentSchema = createInsertSchema(analyzerFieldGroupAssignments).omit({ id: true });
export const insertProjectFieldGroupSchema = createInsertSchema(projectFieldGroups).omit({ id: true, createdAt: true });
export const insertProjectFieldGroupAssignmentSchema = createInsertSchema(projectFieldGroupAssignments).omit({ id: true });
export const insertFieldAuditLogSchema = createInsertSchema(fieldAuditLog).omit({ id: true });
export const insertApiLogSchema = createInsertSchema(apiLogs).omit({ id: true });

export type InsertDocument = z.infer<typeof insertDocumentSchema>;
export type InsertCategory = z.infer<typeof insertCategorySchema>;
export type InsertField = z.infer<typeof insertFieldSchema>;
export type InsertFieldSchemaDefinition = z.infer<typeof insertFieldSchemaDefinitionSchema>;
export type InsertDocumentFile = z.infer<typeof insertDocumentFileSchema>;
export type InsertExtractionArchive = z.infer<typeof insertExtractionArchiveSchema>;
export type InsertAnalyzerDisplayName = z.infer<typeof insertAnalyzerDisplayNameSchema>;
export type InsertAnalyzerCustomFieldOrder = z.infer<typeof insertAnalyzerCustomFieldOrderSchema>;
export type InsertClient = z.infer<typeof insertClientSchema>;
export type InsertProject = z.infer<typeof insertProjectSchema>;
export type InsertProjectAnalyzer = z.infer<typeof insertProjectAnalyzerSchema>;
export type InsertAnalyzerFieldGroup = z.infer<typeof insertAnalyzerFieldGroupSchema>;
export type InsertAnalyzerFieldGroupAssignment = z.infer<typeof insertAnalyzerFieldGroupAssignmentSchema>;
export type InsertProjectFieldGroup = z.infer<typeof insertProjectFieldGroupSchema>;
export type InsertProjectFieldGroupAssignment = z.infer<typeof insertProjectFieldGroupAssignmentSchema>;
export type InsertFieldAuditLog = z.infer<typeof insertFieldAuditLogSchema>;

export type Document = typeof documents.$inferSelect;
export type ExtractedCategoryRecord = typeof extractedCategories.$inferSelect;
export type ExtractedFieldRecord = typeof extractedFields.$inferSelect;
export type FieldSchemaDefinition = typeof fieldSchemaDefinitions.$inferSelect;
export type DocumentFile = typeof documentFiles.$inferSelect;
export type ExtractionArchive = typeof extractionArchives.$inferSelect;
export type AnalyzerDisplayName = typeof analyzerDisplayNames.$inferSelect;
export type AnalyzerCustomFieldOrder = typeof analyzerCustomFieldOrder.$inferSelect;
export type AnalyzerFieldEnumLabels = typeof analyzerFieldEnumLabels.$inferSelect;
export type InsertAnalyzerFieldEnumLabels = z.infer<typeof insertAnalyzerFieldEnumLabelsSchema>;
export type AnalyzerFieldLabels = typeof analyzerFieldLabels.$inferSelect;
export type InsertAnalyzerFieldLabels = z.infer<typeof insertAnalyzerFieldLabelsSchema>;
export type Client = typeof clients.$inferSelect;
export type Project = typeof projects.$inferSelect;
export type ProjectAnalyzer = typeof projectAnalyzers.$inferSelect;
export type AnalyzerFieldGroup = typeof analyzerFieldGroups.$inferSelect;
export type AnalyzerFieldGroupAssignment = typeof analyzerFieldGroupAssignments.$inferSelect;
export type ProjectFieldGroup = typeof projectFieldGroups.$inferSelect;
export type ProjectFieldGroupAssignment = typeof projectFieldGroupAssignments.$inferSelect;
export type FieldAuditLogRecord = typeof fieldAuditLog.$inferSelect;
export type ApiLog = typeof apiLogs.$inferSelect;
export type InsertApiLog = z.infer<typeof insertApiLogSchema>;

export interface BoundingRegion {
  pageNumber: number;
  polygon: number[];
}

export interface FieldSource {
  boundingRegions?: BoundingRegion[];
  content?: string;
  confidence?: number;
  spans?: Array<{ offset: number; length: number }>;
}

export interface ExtractedFieldValue {
  type: string;
  value: string | number | boolean | null;
  content?: string;
  confidence?: number;
  source?: FieldSource;
  boundingRegions?: BoundingRegion[];
}

export interface ExtractedField {
  id?: number;
  name: string;
  label: string;
  description?: string;
  value: ExtractedFieldValue | ExtractedFieldValue[] | null;
  fieldType: "string" | "number" | "boolean" | "date" | "array" | "object";
  fieldMethod?: "extract" | "classify";
  enumValues?: string[];
  category: string;
  arrayIndex?: number;
  source?: FieldSource;
  userModified?: boolean;
  confirmed?: boolean;
  isNA?: boolean;
  originalValue?: ExtractedFieldValue | null;
  // Schema-based ordering for consistent field display
  schemaOrder?: number;
  // Incremental extraction tracking
  extractionVersion?: number;
  isFromIncremental?: boolean;
  sourceFileId?: number;
  // Conflict resolution for single-value fields
  hasConflict?: boolean;
  conflictingValue?: string;
  conflictingBoundingRegions?: BoundingRegion[];
  conflictingConfidence?: number;
  conflictResolved?: boolean;
}

export interface ExtractedCategory {
  id?: number;
  name: string;
  label: string;
  description?: string;
  isArray?: boolean;
  // Schema-based ordering for consistent category display
  schemaOrder?: number;
  fields: ExtractedField[];
}

export interface DocumentData {
  id: number;
  name: string;
  description: string;
  analyzerType: string | null;
  reviewCompleted: boolean;
  categories: ExtractedCategory[];
  rawData: Record<string, unknown>;
  // Total time spent reviewing this document in seconds (persisted to database)
  totalReviewTimeSeconds: number;
  // Project association for feature flags
  projectId: number | null;
  // Files included in this document set with page mapping for coordinate translation
  files?: DocumentFileInfo[];
  filePageMapping?: FilePageMapping[];
  // Problematic status - documents flagged for issues with optional reasons
  isProblematic?: boolean;
  problematicReasons?: string[];
}

export interface DocumentFileInfo {
  id: number;
  fileName: string;
  blobPath: string;
  pageCount: number | null;
  sortOrder: number;
}

export interface DocumentListItem {
  id: number;
  name: string;
  description: string | null;
  reviewCompleted: boolean;
  extractionStatus: string;
  extractionError: string | null;
  lastExtractedAt: string | null;
  files: DocumentFileInfo[];
  // Intelligent extraction tracking
  hasExtracted: boolean;
  extractionVersion: number;
  lastExtractedFileOrder: string[] | null;
}

export interface DocumentFileInfo {
  id: number;
  fileName: string;
  blobPath: string;
  fileSize: number | null;
  uploadedAt: string;
  sortOrder: number;
  extractedInVersion: number | null;
}

export interface HighlightRegion {
  boundingRegions: BoundingRegion[];
  fieldName: string;
  confirmed?: boolean;
}

export interface DraggedTextData {
  text: string;
  pageNumber: number;
  boundingRegion: BoundingRegion;
  // Support for multi-page text selections (text that overflows across pages)
  boundingRegions?: BoundingRegion[];
}

// Shell Configuration Schema Types (for configurable sidebar navigation)

export const NavItemTypeSchema = z.enum([
  "internal",
  "iframe"
]);

export const NavItemSchema = z.object({
  id: z.string()
    .min(1)
    .regex(/^[a-z0-9-]+$/, "ID must be lowercase alphanumeric with hyphens"),
  label: z.string()
    .min(1)
    .max(30),
  icon: z.string()
    .min(1),
  type: NavItemTypeSchema,
  target: z.string()
    .min(1),
  badge: z.string()
    .max(10)
    .optional(),
  badgeColor: z.string()
    .optional()
    .default("bg-purple-500"),
  order: z.number()
    .int()
    .min(0)
    .default(0),
  hidden: z.boolean()
    .default(false),
  superAdminOnly: z.boolean()
    .optional()
    .default(false)
});

export const GatewayAppSchema = z.object({
  name: z.string().min(1),
  icon: z.string().min(1),
  url: z.string().min(1),
  color: z.string().default("bg-slate-100"),
  description: z.string().optional()
});

export const BrandingSchema = z.object({
  appName: z.string()
    .min(1)
    .max(50)
    .default("App Shell"),
  logoUrl: z.string()
    .optional(),
  logoShape: z.enum(["circle", "square"])
    .default("circle"),
  primaryColor: z.string()
    .regex(/^#[0-9A-Fa-f]{6}$/)
    .default("#003850"),
  accentColor: z.string()
    .regex(/^#[0-9A-Fa-f]{6}$/)
    .default("#0090bd")
});

export const GatewayConfigSchema = z.object({
  enabled: z.boolean().default(true),
  apps: z.array(GatewayAppSchema).optional()
});

export const IframeConfigSchema = z.object({
  sandbox: z.string()
    .default("allow-scripts allow-same-origin allow-forms"),
  allowedOrigins: z.array(z.string())
    .default([])
});

export const ShellConfigSchema = z.object({
  branding: BrandingSchema,
  navigation: z.array(NavItemSchema),
  gateway: GatewayConfigSchema,
  iframe: IframeConfigSchema
});

export type NavItem = z.infer<typeof NavItemSchema>;
export type NavItemType = z.infer<typeof NavItemTypeSchema>;
export type GatewayApp = z.infer<typeof GatewayAppSchema>;
export type Branding = z.infer<typeof BrandingSchema>;
export type GatewayConfig = z.infer<typeof GatewayConfigSchema>;
export type IframeConfig = z.infer<typeof IframeConfigSchema>;
export type ShellConfig = z.infer<typeof ShellConfigSchema>;

// ============================================================================
// HIERARCHICAL FOLDER SYSTEM
// ============================================================================

/**
 * Metadata field types for folder type configuration
 */
export const metadataFieldTypeEnum = ["text", "number", "date", "dropdown"] as const;
export type MetadataFieldType = typeof metadataFieldTypeEnum[number];

/**
 * Dropdown options for metadata fields of type 'dropdown'
 */
export interface MetadataDropdownOption {
  value: string;
  label: string;
  sortOrder: number;
}

/**
 * Custom icons uploaded by admins for folder types
 */
export const customIcons = pgTable("custom_icons", {
  id: serial("id").primaryKey(),
  name: text("name").notNull(),
  blobPath: text("blob_path").notNull(),
  mimeType: text("mime_type").notNull(),
  uploadedBy: text("uploaded_by"),
  createdAt: text("created_at").notNull().default(sql`now()`),
});

/**
 * Folder types define the structure and metadata for folders
 * Example types: "Default", "Building", "Suite"
 * Each type has a unique technical name and configurable display properties
 */
export const folderTypes = pgTable("folder_types", {
  id: serial("id").primaryKey(),
  technicalName: text("technical_name").notNull().unique(),
  displayName: text("display_name").notNull(),
  description: text("description"),
  // Icon configuration - either a Lucide icon name or a custom icon ID
  iconType: text("icon_type").notNull().default("lucide"), // 'lucide' or 'custom'
  lucideIconName: text("lucide_icon_name").default("Folder"),
  customIconId: integer("custom_icon_id").references(() => customIcons.id),
  // Indicates if this is a system default type that cannot be deleted
  isSystemDefault: boolean("is_system_default").notNull().default(false),
  // Sort order for display in UI
  displayOrder: integer("display_order").notNull().default(0),
  createdAt: text("created_at").notNull().default(sql`now()`),
  createdBy: text("created_by"),
  updatedAt: text("updated_at"),
});

/**
 * Metadata field definitions for folder types
 * Each folder type can have multiple configurable metadata fields
 */
export const folderTypeMetadataFields = pgTable("folder_type_metadata_fields", {
  id: serial("id").primaryKey(),
  folderTypeId: integer("folder_type_id").notNull().references(() => folderTypes.id, { onDelete: "cascade" }),
  fieldName: text("field_name").notNull(),
  fieldLabel: text("field_label").notNull(),
  fieldType: text("field_type").notNull(), // text, number, date, dropdown
  isRequired: boolean("is_required").notNull().default(false),
  // For dropdown type fields
  dropdownOptions: jsonb("dropdown_options").$type<MetadataDropdownOption[]>(),
  // Display order within the folder type
  displayOrder: integer("display_order").notNull().default(0),
  createdAt: text("created_at").notNull().default(sql`now()`),
}, (table) => [
  uniqueIndex("folder_type_field_name_idx").on(table.folderTypeId, table.fieldName),
]);

/**
 * Nesting rules define which folder types can contain which other types
 * Example: A "Suite" can be inside a "Building", but a "Building" cannot be inside a "Suite"
 */
export const folderTypeNestingRules = pgTable("folder_type_nesting_rules", {
  id: serial("id").primaryKey(),
  parentFolderTypeId: integer("parent_folder_type_id").notNull().references(() => folderTypes.id, { onDelete: "cascade" }),
  childFolderTypeId: integer("child_folder_type_id").notNull().references(() => folderTypes.id, { onDelete: "cascade" }),
  createdAt: text("created_at").notNull().default(sql`now()`),
}, (table) => [
  uniqueIndex("folder_type_nesting_rule_idx").on(table.parentFolderTypeId, table.childFolderTypeId),
]);

/**
 * Folders are hierarchical containers for documents within projects
 * Each folder has a type and optional parent folder
 */
export const folders = pgTable("folders", {
  id: serial("id").primaryKey(),
  // External API ID (UUID) for publishable sync - allows external systems to reference folders
  externalId: varchar("external_id", { length: 36 }).notNull().default(sql`gen_random_uuid()`),
  projectId: integer("project_id").notNull().references(() => projects.id, { onDelete: "cascade" }),
  folderTypeId: integer("folder_type_id").notNull().references(() => folderTypes.id),
  parentFolderId: integer("parent_folder_id").references((): any => folders.id, { onDelete: "cascade" }),
  name: text("name").notNull(),
  description: text("description"),
  // Sort order within parent folder or project root
  sortOrder: integer("sort_order").notNull().default(0),
  createdAt: text("created_at").notNull().default(sql`now()`),
  createdBy: text("created_by"),
  updatedAt: text("updated_at"),
}, (table) => [
  index("folder_project_idx").on(table.projectId),
  index("folder_parent_idx").on(table.parentFolderId),
  uniqueIndex("folder_external_id_idx").on(table.externalId),
]);

/**
 * Metadata values for folder instances
 * Stores the actual values for each metadata field on a folder
 */
export const folderMetadataValues = pgTable("folder_metadata_values", {
  id: serial("id").primaryKey(),
  folderId: integer("folder_id").notNull().references(() => folders.id, { onDelete: "cascade" }),
  metadataFieldId: integer("metadata_field_id").notNull().references(() => folderTypeMetadataFields.id, { onDelete: "cascade" }),
  value: text("value"),
  createdAt: text("created_at").notNull().default(sql`now()`),
  updatedAt: text("updated_at"),
}, (table) => [
  uniqueIndex("folder_metadata_value_idx").on(table.folderId, table.metadataFieldId),
]);

/**
 * Document folder assignment - links documents to folders
 * A document belongs to exactly one folder (or no folder if at project root)
 */
// Note: This is handled by adding folderId to the documents table

/**
 * Document-level metadata field definitions per project and analyzer
 * Allows clients to define custom metadata fields for documents using specific analyzers
 */
export const documentMetadataFields = pgTable("document_metadata_fields", {
  id: serial("id").primaryKey(),
  projectId: integer("project_id").notNull().references(() => projects.id, { onDelete: "cascade" }),
  analyzerId: text("analyzer_id").notNull(),
  fieldName: text("field_name").notNull(),
  fieldLabel: text("field_label").notNull(),
  fieldType: text("field_type").notNull(), // text, number, date, dropdown
  isRequired: boolean("is_required").notNull().default(false),
  dropdownOptions: jsonb("dropdown_options").$type<MetadataDropdownOption[]>(),
  displayOrder: integer("display_order").notNull().default(0),
  createdAt: text("created_at").notNull().default(sql`now()`),
}, (table) => [
  uniqueIndex("document_metadata_field_idx").on(table.projectId, table.analyzerId, table.fieldName),
]);

/**
 * Document-level metadata values
 * Stores custom metadata values for documents based on their analyzer type
 */
export const documentMetadataValues = pgTable("document_metadata_values", {
  id: serial("id").primaryKey(),
  documentId: integer("document_id").notNull().references(() => documents.id, { onDelete: "cascade" }),
  metadataFieldId: integer("metadata_field_id").notNull().references(() => documentMetadataFields.id, { onDelete: "cascade" }),
  value: text("value"),
  createdAt: text("created_at").notNull().default(sql`now()`),
  updatedAt: text("updated_at"),
}, (table) => [
  uniqueIndex("document_metadata_value_idx").on(table.documentId, table.metadataFieldId),
]);

// Insert schemas for folder system
export const insertCustomIconSchema = createInsertSchema(customIcons).omit({ id: true, createdAt: true });
export const insertFolderTypeSchema = createInsertSchema(folderTypes).omit({ id: true, createdAt: true, updatedAt: true });
export const insertFolderTypeMetadataFieldSchema = createInsertSchema(folderTypeMetadataFields).omit({ id: true, createdAt: true });
export const insertFolderTypeNestingRuleSchema = createInsertSchema(folderTypeNestingRules).omit({ id: true, createdAt: true });
export const insertFolderSchema = createInsertSchema(folders).omit({ id: true, createdAt: true, updatedAt: true });
export const insertFolderMetadataValueSchema = createInsertSchema(folderMetadataValues).omit({ id: true, createdAt: true, updatedAt: true });
export const insertDocumentMetadataFieldSchema = createInsertSchema(documentMetadataFields).omit({ id: true, createdAt: true });
export const insertDocumentMetadataValueSchema = createInsertSchema(documentMetadataValues).omit({ id: true, createdAt: true, updatedAt: true });

/**
 * Report status enum
 */
export const reportStatusEnum = ["draft", "active", "archived"] as const;
export type ReportStatus = typeof reportStatusEnum[number];

/**
 * Report type enum - defines what kind of report this is
 */
export const reportTypeEnum = ["rent_roll", "lease_abstract", "critical_dates", "custom"] as const;
export type ReportType = typeof reportTypeEnum[number];

/**
 * Section types for WYSIWYG report builder
 */
export const reportSectionTypeEnum = [
  "header",          // Report header with title, lease ID, status badge
  "info_grid",       // Multi-column info display (tenant info, property info, key dates)
  "info_card",       // Single info card with label-value pairs
  "table",           // Generic data table
  "rate_schedule",   // Rent escalation schedule table
  "options_table",   // Lease options table (renewals, terminations)
  "charges_table",   // Current charges/rent breakdown
  "custom"           // Custom section with user-defined content
] as const;
export type ReportSectionType = typeof reportSectionTypeEnum[number];

/**
 * Field format types for display
 */
export const fieldFormatTypeEnum = [
  "text",            // Plain text
  "date",            // Date formatted (MM/DD/YYYY)
  "currency",        // Currency with $ symbol
  "number",          // Number with comma separators
  "percentage",      // Percentage with % suffix
  "sqft",            // Square footage with SF suffix
  "address",         // Multi-line address
  "badge",           // Status badge (Active, Expired, Pending)
  "monospace"        // Monospace font for IDs
] as const;
export type FieldFormatType = typeof fieldFormatTypeEnum[number];

/**
 * Individual field configuration within a section
 */
export interface ReportFieldConfig {
  id: string;                    // Unique field ID
  key: string;                   // Field key from analyzer schema (e.g., "lease.tenantName")
  label: string;                 // Display label
  format: FieldFormatType;       // How to format the value
  column?: number;               // Column position (1, 2, 3) for multi-column layouts
  sortOrder: number;             // Display order within section
  visible: boolean;              // Whether field is visible
  highlight?: boolean;           // Highlight this field (e.g., expiration dates)
  highlightColor?: string;       // Color for highlighting (amber, red, green)
  prefix?: string;               // Prefix text (e.g., "$" for amounts)
  suffix?: string;               // Suffix text (e.g., "SF" for square feet)
  width?: number;                // Column width in pixels (for tables)
  alignment?: "left" | "center" | "right";  // Text alignment
}

/**
 * Paginated report column configuration (for table sections)
 */
export interface ReportColumnConfig {
  key: string;           // Field key from schema (e.g., "lease.tenantName")
  label: string;         // Display label
  category?: string;     // Category the field belongs to
  width?: number;        // Column width in pixels
  sortOrder: number;     // Display order
  visible: boolean;      // Whether column is visible
  format?: FieldFormatType;  // Value format
  alignment?: "left" | "center" | "right";
}

/**
 * Report section configuration - for WYSIWYG paginated detail views
 */
export interface ReportSectionConfig {
  id: string;
  title: string;
  type: ReportSectionType;
  fields: ReportFieldConfig[];  // Detailed field configurations
  visible: boolean;
  sortOrder: number;
  columns?: number;             // Number of columns for info_grid (2 or 3)
  showTitle?: boolean;          // Whether to show section title
  icon?: string;                // Lucide icon name for section header
  collapsible?: boolean;        // Whether section can be collapsed
  defaultCollapsed?: boolean;   // Initial collapsed state
  style?: {
    backgroundColor?: string;
    borderColor?: string;
    padding?: string;
  };
}

/**
 * Report header configuration
 */
export interface ReportHeaderConfig {
  showLeaseId?: boolean;
  showStatus?: boolean;
  showTenantName?: boolean;
  leaseIdFormat?: string;       // Format template like "{PROPERTY_CODE}-{SEQ}"
  titleField?: string;          // Field key to use as main title
  subtitleField?: string;       // Field key for subtitle
}

/**
 * Report parameter/filter definition
 */
export interface ReportParameterConfig {
  id: string;
  label: string;
  type: "date_range" | "dropdown" | "text" | "project" | "status";
  fieldKey?: string;      // Field to filter on
  options?: string[];     // For dropdown type
  defaultValue?: string;
  required: boolean;
}

/**
 * Report layout configuration for WYSIWYG builder
 */
export interface ReportLayoutConfig {
  headerConfig?: ReportHeaderConfig;
  primaryColor?: string;        // Primary brand color
  accentColor?: string;         // Accent color for highlights
  fontFamily?: string;          // Font family override
  spacing?: "compact" | "normal" | "relaxed";
  showPageNumbers?: boolean;
  showGenerationDate?: boolean;
}

/**
 * Paginated Report Configurations
 * Stores saved report templates that users can run and reuse
 */
export const paginatedReports = pgTable("paginated_reports", {
  id: serial("id").primaryKey(),
  name: text("name").notNull(),
  description: text("description"),
  reportType: text("report_type").notNull().default("custom"), // rent_roll, lease_abstract, critical_dates, custom
  status: text("status").notNull().default("draft"), // draft, active, archived
  analyzerId: text("analyzer_id").notNull(),
  projectId: integer("project_id").references(() => projects.id, { onDelete: "cascade" }),
  clientId: integer("client_id").references(() => clients.id, { onDelete: "cascade" }),
  ownerId: text("owner_id").notNull(), // User who created the report
  columns: jsonb("columns").$type<ReportColumnConfig[]>().default([]),
  sections: jsonb("sections").$type<ReportSectionConfig[]>().default([]),
  parameters: jsonb("parameters").$type<ReportParameterConfig[]>().default([]),
  layout: jsonb("layout").$type<ReportLayoutConfig>().default({}),
  pageSize: text("page_size").default("letter"), // letter, legal, a4
  orientation: text("orientation").default("portrait"), // portrait, landscape
  showHeader: boolean("show_header").notNull().default(true),
  showFooter: boolean("show_footer").notNull().default(true),
  createdAt: text("created_at").notNull().default(sql`now()`),
  updatedAt: text("updated_at"),
  lastRunAt: text("last_run_at"),
}, (table) => [
  index("paginated_report_project_idx").on(table.projectId),
  index("paginated_report_client_idx").on(table.clientId),
  index("paginated_report_owner_idx").on(table.ownerId),
  index("paginated_report_analyzer_idx").on(table.analyzerId),
]);

export const insertPaginatedReportSchema = createInsertSchema(paginatedReports).omit({ 
  id: true, 
  createdAt: true, 
  updatedAt: true,
  lastRunAt: true
});
export type InsertPaginatedReport = z.infer<typeof insertPaginatedReportSchema>;
export type PaginatedReport = typeof paginatedReports.$inferSelect;

// Types for folder system
export type CustomIcon = typeof customIcons.$inferSelect;
export type InsertCustomIcon = z.infer<typeof insertCustomIconSchema>;
export type FolderType = typeof folderTypes.$inferSelect;
export type InsertFolderType = z.infer<typeof insertFolderTypeSchema>;
export type FolderTypeMetadataField = typeof folderTypeMetadataFields.$inferSelect;
export type InsertFolderTypeMetadataField = z.infer<typeof insertFolderTypeMetadataFieldSchema>;
export type FolderTypeNestingRule = typeof folderTypeNestingRules.$inferSelect;
export type InsertFolderTypeNestingRule = z.infer<typeof insertFolderTypeNestingRuleSchema>;
export type Folder = typeof folders.$inferSelect;
export type InsertFolder = z.infer<typeof insertFolderSchema>;
export type FolderMetadataValue = typeof folderMetadataValues.$inferSelect;
export type InsertFolderMetadataValue = z.infer<typeof insertFolderMetadataValueSchema>;
export type DocumentMetadataField = typeof documentMetadataFields.$inferSelect;
export type InsertDocumentMetadataField = z.infer<typeof insertDocumentMetadataFieldSchema>;
export type DocumentMetadataValue = typeof documentMetadataValues.$inferSelect;
export type InsertDocumentMetadataValue = z.infer<typeof insertDocumentMetadataValueSchema>;

/**
 * Extended folder type with metadata fields and nesting rules for API responses
 */
export interface FolderTypeWithDetails extends FolderType {
  metadataFields: FolderTypeMetadataField[];
  allowedChildTypes: number[]; // IDs of folder types that can be children
  allowedParentTypes: number[]; // IDs of folder types that can be parents
  customIcon?: CustomIcon;
}

/**
 * Extended folder with metadata values for API responses
 */
export interface FolderWithMetadata extends Folder {
  folderType: FolderType;
  metadataValues: Array<{
    field: FolderTypeMetadataField;
    value: string | null;
  }>;
  children?: FolderWithMetadata[];
  documentCount?: number;
}
