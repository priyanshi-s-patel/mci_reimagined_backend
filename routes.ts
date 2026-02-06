import type { Express } from "express";
import { createServer, type Server } from "http";
import { z } from "zod";
import { db } from "./db";
import { documents, extractedCategories, extractedFields, fieldSchemaDefinitions, documentFiles, analyzerDisplayNames, analyzerCustomFieldOrder, analyzerFieldEnumLabels, analyzerFieldLabels, analyzerFieldGroups, analyzerFieldGroupAssignments, projectFieldGroups, projectFieldGroupAssignments, clients, projects, projectAnalyzers, fieldAuditLog, users, userClientAccess, userProjectAccess, apiLogs, extractionArchives, folderTypes, folderTypeMetadataFields, folderTypeNestingRules, folders, folderMetadataValues, customIcons, documentMetadataFields, documentMetadataValues, paginatedReports, type EnumLabelMapping, type ClientFeatureFlags, type FolderTypeWithDetails, type FolderWithMetadata } from "@shared/schema";
import { desc } from "drizzle-orm";
import { eq, and, sql, inArray, gt, or, isNull } from "drizzle-orm";
import * as fs from "fs";
import * as path from "path";
import multer from "multer";
import { listDocumentSets, getDocumentPdfBuffer, readJsonFromBlob, uploadFileToBlob, uploadJsonToBlob, deleteBlob, blobExists, listBlobsInFolder, createDocumentSetFolder, getAppEnvironment, getEnvironmentPrefix, uploadCustomIcon, getSignedBlobUrl, deleteBlobByPath, type DocumentSet, type ExtractedDataFromJson } from "./azure-storage";
import { startExtraction, pollExtractionStatus, waitForExtractionComplete, listAnalyzers, getAnalyzerFieldSchema, AnalyzerFieldDefinition } from "./content-understanding";
import { combinePdfs, type FileInfo } from "./pdf-combiner";
import { generateBulkExportZip, generateStatusReportWorkbook } from "./excel-export";
import { generateFormattedRentRollExport, getLeaseFieldMapping, generateLeaseProfileExport } from "./formatted-exports";
import { generateReportPdf, generateReportExcel, type ExportContext } from "./paginated-report-exports";
import archiver from "archiver";
import { calculateFieldAccuracyMetrics } from "./string-similarity";
import { setupAuth, registerAuthRoutes, isAuthenticated } from "./replit_integrations/auth";

const upload = multer({ storage: multer.memoryStorage() });

interface BoundingRegion {
  pageNumber: number;
  polygon: number[];
}

interface FieldSource {
  boundingRegions?: BoundingRegion[];
  content?: string;
  confidence?: number;
}

interface ExtractedFieldValue {
  type: string;
  value: string | number | boolean | null;
  content?: string;
  confidence?: number;
  source?: FieldSource;
  boundingRegions?: BoundingRegion[];
}

interface ExtractedFieldResponse {
  id: number;
  name: string;
  label: string;
  description?: string;
  value: ExtractedFieldValue | ExtractedFieldValue[] | null;
  fieldType: "string" | "number" | "boolean" | "date" | "array" | "object";
  fieldMethod?: "extract" | "classify";
  enumValues?: string[];
  category: string;
  arrayIndex?: number | null;
  source?: FieldSource;
  userModified?: boolean;
  confirmed?: boolean;
  isNA?: boolean;
  originalValue?: ExtractedFieldValue | null;
  schemaOrder?: number;
}

interface ExtractedCategoryResponse {
  id: number;
  name: string;
  label: string;
  description?: string;
  isArray?: boolean;
  schemaOrder?: number;
  fields: ExtractedFieldResponse[];
}

interface DocumentData {
  id: number;
  name: string;
  description: string;
  reviewCompleted: boolean;
  analyzerType?: string | null;
  categories: ExtractedCategoryResponse[];
  rawData: Record<string, unknown>;
  totalReviewTimeSeconds: number;
  projectId?: number | null;
  files?: DocumentFileInfo[];
  filePageMapping?: FilePageMapping[];
  isProblematic?: boolean;
  problematicReasons?: string[];
}

interface DocumentFileInfo {
  id: number;
  fileName: string;
  blobPath: string;
  pageCount: number | null;
  sortOrder: number;
}

interface FilePageMapping {
  blobPath: string;
  fileName: string;
  startPage: number;
  endPage: number;
  pageCount: number;
}

// Helper to check if a document is published (blocks modifications)
async function isDocumentPublished(documentId: number): Promise<boolean> {
  const [doc] = await db.select({ reviewCompleted: documents.reviewCompleted })
    .from(documents)
    .where(eq(documents.id, documentId));
  return doc?.reviewCompleted === true;
}

// Helper to get document ID from field ID
async function getDocumentIdForField(fieldId: number): Promise<number | null> {
  const [field] = await db.select({ documentId: extractedFields.documentId })
    .from(extractedFields)
    .where(eq(extractedFields.id, fieldId));
  return field?.documentId ?? null;
}

// Helper to check if user has access to a document based on project permissions
async function canUserAccessDocument(userId: string, documentId: number): Promise<boolean> {
  const [doc] = await db.select({ projectId: documents.projectId })
    .from(documents)
    .where(eq(documents.id, documentId));
  
  if (!doc || !doc.projectId) return true; // If no project, allow access
  
  const accessInfo = await getUserAccessInfo(userId);
  if (accessInfo.isSuperAdmin) return true;
  
  return accessInfo.projectIds.includes(doc.projectId);
}

function parseValue(value: string | null, valueType: string): string | number | boolean | null {
  if (value === null) return null;
  
  switch (valueType) {
    case "number": {
      const parsed = parseFloat(value);
      return isNaN(parsed) ? value : parsed;
    }
    case "boolean":
      return value === "true";
    default:
      return value;
  }
}

function getCurrentTimestamp(): string {
  return new Date().toISOString();
}

// Helper to get user display name from request
async function getUserDisplayName(req: Request): Promise<string | null> {
  const userId = req.user?.claims?.sub;
  if (!userId) return null;
  
  const [user] = await db.select().from(users).where(eq(users.id, userId));
  if (!user) return null;
  
  return [user.firstName, user.lastName].filter(Boolean).join(" ") || user.email || userId;
}

// Helper to create audit log entry for field changes
async function createAuditLogEntry(params: {
  documentId: number;
  fieldId: number;
  fieldName: string;
  fieldLabel: string;
  categoryName: string;
  arrayIndex?: number | null;
  action: 'created' | 'updated' | 'confirmed' | 'unconfirmed' | 'marked_na' | 'unmarked_na' | 'reverted' | 'deleted';
  source: 'ai_extraction' | 'human_edit' | 'human_confirm' | 'system';
  previousValue?: string | null;
  newValue?: string | null;
  previousIsNA?: boolean | null;
  newIsNA?: boolean | null;
  confidence?: number | null;
  userId?: string | null;
}): Promise<void> {
  try {
    await db.insert(fieldAuditLog).values({
      documentId: params.documentId,
      fieldId: params.fieldId,
      fieldName: params.fieldName,
      fieldLabel: params.fieldLabel,
      categoryName: params.categoryName,
      arrayIndex: params.arrayIndex,
      action: params.action,
      source: params.source,
      previousValue: params.previousValue,
      newValue: params.newValue,
      previousIsNA: params.previousIsNA,
      newIsNA: params.newIsNA,
      confidence: params.confidence,
      userId: params.userId,
      timestamp: getCurrentTimestamp(),
    });
  } catch (error) {
    console.error("Error creating audit log entry:", error);
    // Don't throw - audit logging should not break the main operation
  }
}

// Helper to get category name for a field
async function getCategoryNameForField(fieldId: number): Promise<string> {
  const [result] = await db
    .select({ name: extractedCategories.name })
    .from(extractedFields)
    .innerJoin(extractedCategories, eq(extractedFields.categoryId, extractedCategories.id))
    .where(eq(extractedFields.id, fieldId));
  return result?.name ?? 'Unknown';
}

// Startup migration to ensure default clients/projects exist
async function runStartupMigration(): Promise<void> {
  try {
    console.log("Running startup migration...");
    
    // 0. Ensure sessions table exists for auth
    await db.execute(sql`
      CREATE TABLE IF NOT EXISTS "sessions" (
        "sid" varchar NOT NULL COLLATE "default",
        "sess" json NOT NULL,
        "expire" timestamp(6) NOT NULL,
        PRIMARY KEY ("sid")
      )
    `);
    await db.execute(sql`CREATE INDEX IF NOT EXISTS "IDX_session_expire" ON "sessions" ("expire")`);
    
    // Ensure users table has all required columns for Replit Auth
    await db.execute(sql`ALTER TABLE users ADD COLUMN IF NOT EXISTS email varchar UNIQUE`);
    await db.execute(sql`ALTER TABLE users ADD COLUMN IF NOT EXISTS first_name varchar`);
    await db.execute(sql`ALTER TABLE users ADD COLUMN IF NOT EXISTS last_name varchar`);
    await db.execute(sql`ALTER TABLE users ADD COLUMN IF NOT EXISTS profile_image_url varchar`);
    await db.execute(sql`ALTER TABLE users ADD COLUMN IF NOT EXISTS created_at timestamp DEFAULT now()`);
    await db.execute(sql`ALTER TABLE users ADD COLUMN IF NOT EXISTS updated_at timestamp DEFAULT now()`);
    
    // Make username and password nullable for OIDC auth users
    await db.execute(sql`ALTER TABLE users ALTER COLUMN username DROP NOT NULL`);
    await db.execute(sql`ALTER TABLE users ALTER COLUMN password DROP NOT NULL`);
    
    // 1. Ensure default client "MRI Software" exists
    let [defaultClient] = await db.select().from(clients).where(eq(clients.name, "MRI Software"));
    if (!defaultClient) {
      console.log("Creating default client: MRI Software");
      const [inserted] = await db.insert(clients).values({
        name: "MRI Software",
        mriClientId: "MRI-DEFAULT",
        description: "Default client for Property Document Demo",
      }).returning();
      defaultClient = inserted;
    }
    
    // 2. Ensure default project "PD Demo" exists under MRI Software
    let [defaultProject] = await db.select().from(projects)
      .where(and(eq(projects.name, "PD Demo"), eq(projects.clientId, defaultClient.id)));
    if (!defaultProject) {
      console.log("Creating default project: PD Demo");
      const [inserted] = await db.insert(projects).values({
        clientId: defaultClient.id,
        name: "PD Demo",
        description: "Property Document Demo project",
      }).returning();
      defaultProject = inserted;
      
      // Add default analyzers to the project
      const defaultAnalyzers = ["CRE_TEST_IA", "creLease", "prebuilt-contract", "prebuilt-invoice", "prebuilt-receipt", "prebuilt-utilityBill"];
      for (const analyzerId of defaultAnalyzers) {
        await db.insert(projectAnalyzers).values({
          projectId: defaultProject.id,
          analyzerId,
          enabled: true,
        }).onConflictDoNothing();
      }
    }
    
    // 3. Assign any documents without project_id to the default project
    const orphanedDocs = await db.select({ id: documents.id })
      .from(documents)
      .where(sql`${documents.projectId} IS NULL`);
    
    if (orphanedDocs.length > 0) {
      console.log(`Assigning ${orphanedDocs.length} orphaned documents to PD Demo project`);
      await db.update(documents)
        .set({ projectId: defaultProject.id })
        .where(sql`${documents.projectId} IS NULL`);
    }
    
    // 4. Fix missing extractedInVersion markers for files in extracted documents
    // Update files with NULL extractedInVersion when parent doc has hasExtracted=true
    // BUT only if the file was uploaded BEFORE the last extraction (not new files added after)
    await db.execute(sql`
      UPDATE document_files df
      SET extracted_in_version = d.extraction_version
      FROM documents d
      WHERE df.document_id = d.id
        AND d.has_extracted = true
        AND d.extraction_version > 0
        AND df.extracted_in_version IS NULL
        AND df.file_name != 'combined.pdf'
        AND (d.last_extracted_at IS NULL OR df.uploaded_at <= d.last_extracted_at)
    `);
    
    // 5. Fix missing lastExtractedFileOrder for documents with hasExtracted=true
    const docsNeedingFileOrder = await db.select({ id: documents.id, extractionVersion: documents.extractionVersion })
      .from(documents)
      .where(and(
        eq(documents.hasExtracted, true),
        sql`${documents.lastExtractedFileOrder} IS NULL`
      ));
    
    for (const doc of docsNeedingFileOrder) {
      const files = await db.select({ blobPath: documentFiles.blobPath })
        .from(documentFiles)
        .where(and(
          eq(documentFiles.documentId, doc.id),
          sql`${documentFiles.fileName} != 'combined.pdf'`
        ))
        .orderBy(documentFiles.sortOrder);
      
      if (files.length > 0) {
        await db.update(documents)
          .set({ lastExtractedFileOrder: files.map(f => f.blobPath) })
          .where(eq(documents.id, doc.id));
      }
    }
    
    if (docsNeedingFileOrder.length > 0) {
      console.log(`Fixed lastExtractedFileOrder for ${docsNeedingFileOrder.length} document(s)`);
    }
    
    // Backfill missing field descriptions from analyzer schema
    // Join through documents to get the correct analyzer_id for each field
    await db.execute(sql`
      UPDATE extracted_fields
      SET description = fsd.field_description
      FROM field_schema_definitions fsd, documents d
      WHERE extracted_fields.document_id = d.id
        AND extracted_fields.name = fsd.field_name
        AND extracted_fields.category = fsd.category_name
        AND LOWER(COALESCE(d.analyzer_type, '')) = fsd.analyzer_id
        AND extracted_fields.description IS NULL
        AND fsd.field_description IS NOT NULL
    `);
    console.log("Backfilled missing field descriptions from analyzer schema");
    
    // Backfill missing enum_values and field_method for classify fields
    // This handles both direct field names and array field patterns like "category_0_fieldName"
    await db.execute(sql`
      UPDATE extracted_fields
      SET 
        enum_values = fsd.field_enum_values,
        field_method = fsd.field_method
      FROM field_schema_definitions fsd, documents d
      WHERE extracted_fields.document_id = d.id
        AND LOWER(COALESCE(d.analyzer_type, '')) = fsd.analyzer_id
        AND extracted_fields.enum_values IS NULL
        AND fsd.field_enum_values IS NOT NULL
        AND (
          -- Direct match: field name exactly matches schema field name
          (LOWER(extracted_fields.name) = LOWER(fsd.field_name) 
           AND LOWER(extracted_fields.category) = LOWER(fsd.category_name))
          OR
          -- Array pattern match: field like "category_0_fieldName" -> match schema "category.fieldName"
          (extracted_fields.name ~ '^[a-zA-Z]+_[0-9]+_' 
           AND LOWER(REGEXP_REPLACE(extracted_fields.name, '^[a-zA-Z]+_[0-9]+_', '')) = LOWER(fsd.field_name)
           AND LOWER(REGEXP_REPLACE(extracted_fields.name, '_[0-9]+_.*$', '')) = LOWER(fsd.category_name))
        )
    `);
    console.log("Backfilled missing enum_values and field_method for classify fields");
    
    // Backfill field_type from schema definitions (especially for boolean fields)
    // This ensures fields extracted before proper type handling get corrected
    await db.execute(sql`
      UPDATE extracted_fields
      SET field_type = fsd.field_type
      FROM field_schema_definitions fsd, documents d
      WHERE extracted_fields.document_id = d.id
        AND LOWER(COALESCE(d.analyzer_type, '')) = fsd.analyzer_id
        AND fsd.field_type IS NOT NULL
        AND fsd.field_type != ''
        AND (
          -- Direct match: field name exactly matches schema field name
          (LOWER(extracted_fields.name) = LOWER(fsd.field_name) 
           AND LOWER(extracted_fields.category) = LOWER(fsd.category_name))
          OR
          -- Array pattern match: field like "category_0_fieldName" -> match schema "category.fieldName"
          (extracted_fields.name ~ '^[a-zA-Z]+_[0-9]+_' 
           AND LOWER(REGEXP_REPLACE(extracted_fields.name, '^[a-zA-Z]+_[0-9]+_', '')) = LOWER(fsd.field_name)
           AND LOWER(REGEXP_REPLACE(extracted_fields.name, '_[0-9]+_.*$', '')) = LOWER(fsd.category_name))
        )
    `);
    console.log("Backfilled field_type from analyzer schema");
    
    console.log("Startup migration complete");
  } catch (error) {
    console.error("Error running startup migration:", error);
  }
}

// Helper to get user's role and access permissions
async function getUserAccessInfo(userId: string): Promise<{
  role: string;
  isSuperAdmin: boolean;
  isClientAdmin: boolean;
  clientIds: number[];
  projectIds: number[];
}> {
  const [user] = await db.select().from(users).where(eq(users.id, userId));
  if (!user) {
    return { role: "user", isSuperAdmin: false, isClientAdmin: false, clientIds: [], projectIds: [] };
  }
  
  const isSuperAdmin = user.role === "super_admin";
  
  // Get client access (client admins)
  const clientAccess = await db.select().from(userClientAccess).where(eq(userClientAccess.userId, userId));
  const clientIds = clientAccess.map(ca => ca.clientId);
  const isClientAdmin = user.role === "client_admin" || clientAccess.some(ca => ca.role === "client_admin");
  
  // Get project access
  const projectAccess = await db.select().from(userProjectAccess).where(eq(userProjectAccess.userId, userId));
  let projectIds = projectAccess.map(pa => pa.projectId);
  
  // If client admin, get all projects for their clients
  if (isClientAdmin && clientIds.length > 0) {
    const clientProjects = await db.select({ id: projects.id })
      .from(projects)
      .where(inArray(projects.clientId, clientIds));
    const combinedProjectIds = [...projectIds, ...clientProjects.map(p => p.id)];
    projectIds = Array.from(new Set(combinedProjectIds));
  }
  
  return { role: user.role ?? "user", isSuperAdmin, isClientAdmin, clientIds, projectIds };
}

export async function registerRoutes(
  httpServer: Server,
  app: Express
): Promise<Server> {
  
  // Setup Replit Auth BEFORE other routes
  await setupAuth(app);
  registerAuthRoutes(app);
  
  // Run startup migration before registering routes
  await runStartupMigration();
  
  app.get("/api/config", isAuthenticated, async (req: any, res) => {
    // Check if user has access to any client with comparison or rentRoll enabled
    let showComparison = false;
    let showRentRoll = false;
    const userId = req.user?.claims?.sub;
    
    if (userId) {
      const accessInfo = await getUserAccessInfo(userId);
      
      if (accessInfo.isSuperAdmin) {
        // Super admins can see features if any client has them enabled
        const clientsWithComparison = await db.select({ id: clients.id })
          .from(clients)
          .where(sql`${clients.featureFlags}->>'comparison' = 'true'`)
          .limit(1);
        showComparison = clientsWithComparison.length > 0;
        
        const clientsWithRentRoll = await db.select({ id: clients.id })
          .from(clients)
          .where(sql`${clients.featureFlags}->>'rentRoll' = 'true'`)
          .limit(1);
        showRentRoll = clientsWithRentRoll.length > 0;
      } else if (accessInfo.clientIds.length > 0) {
        // Check if any of user's accessible clients have features enabled
        const clientsWithComparison = await db.select({ id: clients.id })
          .from(clients)
          .where(and(
            inArray(clients.id, accessInfo.clientIds),
            sql`${clients.featureFlags}->>'comparison' = 'true'`
          ))
          .limit(1);
        showComparison = clientsWithComparison.length > 0;
        
        const clientsWithRentRoll = await db.select({ id: clients.id })
          .from(clients)
          .where(and(
            inArray(clients.id, accessInfo.clientIds),
            sql`${clients.featureFlags}->>'rentRoll' = 'true'`
          ))
          .limit(1);
        showRentRoll = clientsWithRentRoll.length > 0;
      }
    }
    
    const shellConfig = {
      branding: {
        appName: "Contract Intelligence",
        logoUrl: "/assets/mri-logo.png",
        logoShape: "circle" as const,
        primaryColor: "#003850",
        accentColor: "#0090bd"
      },
      navigation: [
        {
          id: "home",
          label: "Home",
          icon: "Home",
          type: "internal" as const,
          target: "/",
          order: 0,
          hidden: false,
          badgeColor: "bg-blue-500"
        },
        {
          id: "documents",
          label: "Documents",
          icon: "Files",
          type: "internal" as const,
          target: "/documents",
          order: 1,
          hidden: false,
          badgeColor: "bg-purple-500"
        },
        {
          id: "review",
          label: "Review",
          icon: "Edit",
          type: "internal" as const,
          target: "/review",
          order: 2,
          hidden: false,
          badgeColor: "bg-blue-500"
        },
        ...(showComparison ? [{
          id: "comparison",
          label: "Compare",
          icon: "Scale",
          type: "internal" as const,
          target: "/comparison",
          order: 3,
          hidden: false,
          badgeColor: "bg-teal-500"
        }] : []),
        {
          id: "reports",
          label: "Reports",
          icon: "BarChart3",
          type: "internal" as const,
          target: "/reports",
          order: 5,
          hidden: false,
          badgeColor: "bg-green-500",
          superAdminOnly: true
        },
        {
          id: "settings",
          label: "Settings",
          icon: "Settings",
          type: "internal" as const,
          target: "/settings",
          order: 100,
          hidden: false,
          badgeColor: "bg-purple-500"
        },
        {
          id: "admin",
          label: "Admin",
          icon: "Users",
          type: "internal" as const,
          target: "/admin/users",
          order: 99,
          hidden: false,
          badgeColor: "bg-red-500"
        }
      ],
      gateway: {
        enabled: true,
        apps: [
          {
            name: "Help Center",
            icon: "HelpCircle",
            url: "#",
            color: "bg-blue-100",
            description: "Get help and support"
          },
          {
            name: "Account",
            icon: "User",
            url: "#",
            color: "bg-slate-100",
            description: "Manage your account"
          }
        ]
      },
      iframe: {
        sandbox: "allow-scripts allow-same-origin allow-forms allow-popups",
        allowedOrigins: []
      },
      features: {
        showRentRoll
      }
    };
    res.json(shellConfig);
  });

  // ============================================================================
  // Multi-tenancy API Routes: Clients, Projects, and Project Analyzers
  // ============================================================================
  
  /**
   * GET /api/clients - List all clients
   * Returns array of clients with their project counts
   */
  app.get("/api/clients", async (_req, res) => {
    try {
      const allClients = await db.select().from(clients).orderBy(clients.name);
      
      // Get project counts for each client
      const clientsWithCounts = await Promise.all(
        allClients.map(async (client) => {
          const projectCount = await db.select({ count: sql<number>`count(*)` })
            .from(projects)
            .where(eq(projects.clientId, client.id));
          return {
            ...client,
            projectCount: Number(projectCount[0]?.count || 0)
          };
        })
      );
      
      res.json(clientsWithCounts);
    } catch (error) {
      console.error("Error fetching clients:", error);
      res.status(500).json({ error: "Failed to fetch clients" });
    }
  });
  
  /**
   * POST /api/clients - Create a new client
   */
  app.post("/api/clients", async (req, res) => {
    try {
      const { name, mriClientId, description } = req.body;
      if (!name || typeof name !== "string") {
        return res.status(400).json({ error: "Client name is required" });
      }
      if (!mriClientId || typeof mriClientId !== "string") {
        return res.status(400).json({ error: "MRI Client ID is required" });
      }
      
      const [newClient] = await db.insert(clients)
        .values({ name: name.trim(), mriClientId: mriClientId.trim(), description, createdAt: getCurrentTimestamp() })
        .returning();
      
      res.json(newClient);
    } catch (error: any) {
      if (error.code === "23505") { // Unique constraint violation
        if (error.detail?.includes("mri_client_id")) {
          return res.status(409).json({ error: "A client with this MRI Client ID already exists" });
        }
        return res.status(409).json({ error: "A client with this name already exists" });
      }
      console.error("Error creating client:", error);
      res.status(500).json({ error: "Failed to create client" });
    }
  });
  
  /**
   * PATCH /api/clients/:id - Update a client
   */
  app.patch("/api/clients/:id", async (req, res) => {
    try {
      const clientId = parseInt(req.params.id);
      const { name, mriClientId, description, featureFlags } = req.body;
      
      const updates: { name?: string; mriClientId?: string; description?: string; featureFlags?: ClientFeatureFlags; updatedAt: string } = {
        updatedAt: getCurrentTimestamp()
      };
      if (name !== undefined) updates.name = name.trim();
      if (mriClientId !== undefined) updates.mriClientId = mriClientId.trim();
      if (description !== undefined) updates.description = description;
      
      // Handle featureFlags update (merge with existing flags)
      if (featureFlags !== undefined) {
        const [existingClient] = await db.select({ featureFlags: clients.featureFlags })
          .from(clients)
          .where(eq(clients.id, clientId));
        
        if (existingClient) {
          updates.featureFlags = { ...existingClient.featureFlags, ...featureFlags };
        } else {
          updates.featureFlags = featureFlags;
        }
      }
      
      const [updated] = await db.update(clients)
        .set(updates)
        .where(eq(clients.id, clientId))
        .returning();
      
      if (!updated) {
        return res.status(404).json({ error: "Client not found" });
      }
      
      res.json(updated);
    } catch (error: any) {
      if (error.code === "23505") {
        if (error.detail?.includes("mri_client_id")) {
          return res.status(409).json({ error: "A client with this MRI Client ID already exists" });
        }
        return res.status(409).json({ error: "A client with this name already exists" });
      }
      console.error("Error updating client:", error);
      res.status(500).json({ error: "Failed to update client" });
    }
  });
  
  /**
   * DELETE /api/clients/:id - Delete a client
   * Will fail if client has projects associated
   */
  app.delete("/api/clients/:id", async (req, res) => {
    try {
      const clientId = parseInt(req.params.id);
      
      // Check for associated projects
      const projectCount = await db.select({ count: sql<number>`count(*)` })
        .from(projects)
        .where(eq(projects.clientId, clientId));
      
      if (Number(projectCount[0]?.count) > 0) {
        return res.status(400).json({ 
          error: "Cannot delete client with existing projects. Delete projects first." 
        });
      }
      
      const [deleted] = await db.delete(clients)
        .where(eq(clients.id, clientId))
        .returning();
      
      if (!deleted) {
        return res.status(404).json({ error: "Client not found" });
      }
      
      res.json({ success: true });
    } catch (error) {
      console.error("Error deleting client:", error);
      res.status(500).json({ error: "Failed to delete client" });
    }
  });
  
  /**
   * GET /api/projects - List all projects (optionally filtered by clientId)
   * Enforces multi-tenancy: users only see projects they have access to
   */
  app.get("/api/projects", async (req, res) => {
    try {
      const clientId = req.query.clientId ? parseInt(req.query.clientId as string) : undefined;
      
      // Get user access info for multi-tenancy filtering
      const userId = (req as any).user?.claims?.sub;
      let accessInfo = userId ? await getUserAccessInfo(userId) : null;
      
      let allProjects = await db.select({
        id: projects.id,
        clientId: projects.clientId,
        name: projects.name,
        description: projects.description,
        createdAt: projects.createdAt,
        updatedAt: projects.updatedAt,
        clientName: clients.name,
        enableSmartSearch: projects.enableSmartSearch,
        enableSectionOutline: projects.enableSectionOutline,
      })
      .from(projects)
      .innerJoin(clients, eq(projects.clientId, clients.id))
      .orderBy(clients.name, projects.name);
      
      // Apply clientId filter if provided
      if (clientId) {
        allProjects = allProjects.filter(p => p.clientId === clientId);
      }
      
      // Apply multi-tenancy filtering for non-super-admins
      if (accessInfo && !accessInfo.isSuperAdmin) {
        allProjects = allProjects.filter(p => accessInfo!.projectIds.includes(p.id));
      }
      
      // Get document counts and enabled analyzers for each project
      // Filter document counts by current environment
      const currentEnv = getAppEnvironment();
      console.log(`[Projects API] Current environment: ${currentEnv}, APP_ENVIRONMENT=${process.env.APP_ENVIRONMENT}`);
      const projectsWithDetails = await Promise.all(
        allProjects.map(async (project) => {
          const docCount = await db.select({ count: sql<number>`count(*)` })
            .from(documents)
            .where(and(
              eq(documents.projectId, project.id),
              eq(documents.environment, currentEnv)
            ));
          
          const enabledAnalyzers = await db.select({ analyzerId: projectAnalyzers.analyzerId })
            .from(projectAnalyzers)
            .where(and(
              eq(projectAnalyzers.projectId, project.id),
              eq(projectAnalyzers.enabled, true)
            ));
          
          return {
            ...project,
            documentCount: Number(docCount[0]?.count || 0),
            enabledAnalyzerIds: enabledAnalyzers.map(a => a.analyzerId)
          };
        })
      );
      
      res.json(projectsWithDetails);
    } catch (error) {
      console.error("Error fetching projects:", error);
      res.status(500).json({ error: "Failed to fetch projects" });
    }
  });
  
  /**
   * GET /api/projects/:id - Get a single project with details
   */
  app.get("/api/projects/:id", async (req, res) => {
    try {
      const projectId = parseInt(req.params.id);
      
      const [project] = await db.select({
        id: projects.id,
        clientId: projects.clientId,
        name: projects.name,
        description: projects.description,
        createdAt: projects.createdAt,
        updatedAt: projects.updatedAt,
        clientName: clients.name,
        enableSmartSearch: projects.enableSmartSearch,
        enableSectionOutline: projects.enableSectionOutline,
      })
      .from(projects)
      .innerJoin(clients, eq(projects.clientId, clients.id))
      .where(eq(projects.id, projectId));
      
      if (!project) {
        return res.status(404).json({ error: "Project not found" });
      }
      
      const enabledAnalyzers = await db.select({ analyzerId: projectAnalyzers.analyzerId })
        .from(projectAnalyzers)
        .where(and(
          eq(projectAnalyzers.projectId, projectId),
          eq(projectAnalyzers.enabled, true)
        ));
      
      res.json({
        ...project,
        enabledAnalyzerIds: enabledAnalyzers.map(a => a.analyzerId)
      });
    } catch (error) {
      console.error("Error fetching project:", error);
      res.status(500).json({ error: "Failed to fetch project" });
    }
  });
  
  /**
   * POST /api/projects - Create a new project
   */
  app.post("/api/projects", async (req, res) => {
    try {
      const { clientId, name, description, analyzerIds } = req.body;
      
      if (!clientId || !name) {
        return res.status(400).json({ error: "clientId and name are required" });
      }
      
      // Verify client exists
      const [client] = await db.select().from(clients).where(eq(clients.id, clientId));
      if (!client) {
        return res.status(404).json({ error: "Client not found" });
      }
      
      const [newProject] = await db.insert(projects)
        .values({
          clientId,
          name: name.trim(),
          description,
          createdAt: getCurrentTimestamp()
        })
        .returning();
      
      // Add analyzer associations if provided
      if (Array.isArray(analyzerIds) && analyzerIds.length > 0) {
        await db.insert(projectAnalyzers)
          .values(analyzerIds.map((analyzerId: string) => ({
            projectId: newProject.id,
            analyzerId,
            enabled: true
          })));
      }
      
      res.json(newProject);
    } catch (error) {
      console.error("Error creating project:", error);
      res.status(500).json({ error: "Failed to create project" });
    }
  });
  
  /**
   * PATCH /api/projects/:id - Update a project
   */
  app.patch("/api/projects/:id", async (req, res) => {
    try {
      const projectId = parseInt(req.params.id);
      const { name, description, analyzerIds, enableSmartSearch, enableSectionOutline } = req.body;
      
      const updates: { name?: string; description?: string; updatedAt: string; enableSmartSearch?: boolean; enableSectionOutline?: boolean } = {
        updatedAt: getCurrentTimestamp()
      };
      if (name !== undefined) updates.name = name.trim();
      if (description !== undefined) updates.description = description;
      if (enableSmartSearch !== undefined) updates.enableSmartSearch = enableSmartSearch;
      if (enableSectionOutline !== undefined) updates.enableSectionOutline = enableSectionOutline;
      
      const [updated] = await db.update(projects)
        .set(updates)
        .where(eq(projects.id, projectId))
        .returning();
      
      if (!updated) {
        return res.status(404).json({ error: "Project not found" });
      }
      
      // Update analyzer associations if provided
      if (Array.isArray(analyzerIds)) {
        // Remove existing associations
        await db.delete(projectAnalyzers)
          .where(eq(projectAnalyzers.projectId, projectId));
        
        // Add new associations
        if (analyzerIds.length > 0) {
          await db.insert(projectAnalyzers)
            .values(analyzerIds.map((analyzerId: string) => ({
              projectId,
              analyzerId,
              enabled: true
            })));
        }
      }
      
      res.json(updated);
    } catch (error) {
      console.error("Error updating project:", error);
      res.status(500).json({ error: "Failed to update project" });
    }
  });
  
  /**
   * DELETE /api/projects/:id - Delete a project
   * Will fail if project has documents associated
   */
  app.delete("/api/projects/:id", async (req, res) => {
    try {
      const projectId = parseInt(req.params.id);
      
      // Check for associated documents
      const docCount = await db.select({ count: sql<number>`count(*)` })
        .from(documents)
        .where(eq(documents.projectId, projectId));
      
      if (Number(docCount[0]?.count) > 0) {
        return res.status(400).json({ 
          error: "Cannot delete project with existing documents. Delete documents first." 
        });
      }
      
      // Delete analyzer associations first
      await db.delete(projectAnalyzers)
        .where(eq(projectAnalyzers.projectId, projectId));
      
      const [deleted] = await db.delete(projects)
        .where(eq(projects.id, projectId))
        .returning();
      
      if (!deleted) {
        return res.status(404).json({ error: "Project not found" });
      }
      
      res.json({ success: true });
    } catch (error) {
      console.error("Error deleting project:", error);
      res.status(500).json({ error: "Failed to delete project" });
    }
  });
  
  /**
   * GET /api/projects/:id/analyzers - Get enabled analyzers for a project
   */
  app.get("/api/projects/:id/analyzers", async (req, res) => {
    try {
      const projectId = parseInt(req.params.id);
      
      const enabledAnalyzers = await db.select()
        .from(projectAnalyzers)
        .where(and(
          eq(projectAnalyzers.projectId, projectId),
          eq(projectAnalyzers.enabled, true)
        ));
      
      res.json(enabledAnalyzers);
    } catch (error) {
      console.error("Error fetching project analyzers:", error);
      res.status(500).json({ error: "Failed to fetch project analyzers" });
    }
  });
  
  /**
   * PUT /api/projects/:id/analyzers - Update enabled analyzers for a project
   */
  app.put("/api/projects/:id/analyzers", async (req, res) => {
    try {
      const projectId = parseInt(req.params.id);
      const { analyzerIds } = req.body;
      
      if (!Array.isArray(analyzerIds)) {
        return res.status(400).json({ error: "analyzerIds must be an array" });
      }
      
      // Remove existing associations
      await db.delete(projectAnalyzers)
        .where(eq(projectAnalyzers.projectId, projectId));
      
      // Add new associations
      if (analyzerIds.length > 0) {
        await db.insert(projectAnalyzers)
          .values(analyzerIds.map((analyzerId: string) => ({
            projectId,
            analyzerId,
            enabled: true
          })));
      }
      
      res.json({ success: true, analyzerIds });
    } catch (error) {
      console.error("Error updating project analyzers:", error);
      res.status(500).json({ error: "Failed to update project analyzers" });
    }
  });
  
  app.get("/api/documents", isAuthenticated, async (req: any, res) => {
    try {
      // Optional projectId filter - when provided, only return documents from that project
      const projectId = req.query.projectId ? parseInt(req.query.projectId as string) : undefined;
      
      const documentSets = await listDocumentSets();
      console.log(`[Documents API] listDocumentSets returned ${documentSets.length} document sets`);
      if (documentSets.length > 0) {
        console.log(`[Documents API] First 3 docSet IDs:`, documentSets.slice(0, 3).map(d => d.id));
      }
      
      const documentsWithStatus = await Promise.all(
        documentSets.map(async (docSet) => {
          // docSet.id format varies:
          // - New format (4-part blob): "env/uuid/name" 
          // - Old format (3-part blob): "uuid/name"
          const idParts = docSet.id.split("/");
          const currentEnv = getAppEnvironment();
          const envPrefix = currentEnv === "production" ? "prod" : "dev";
          
          // Extract uuid based on whether path has env prefix
          let uuid: string;
          let folderWithoutEnv: string;
          if (idParts.length === 3 && (idParts[0] === "prod" || idParts[0] === "dev")) {
            // New format: env/uuid/name
            uuid = idParts[1];
            folderWithoutEnv = `${idParts[1]}/${idParts[2]}`;
          } else {
            // Old format: uuid/name
            uuid = idParts[0];
            folderWithoutEnv = docSet.id;
          }
          
          // Try to find by full path first (including env prefix if present)
          let [existingDoc] = await db.select()
            .from(documents)
            .where(eq(documents.azureFolderName, docSet.id));
          
          let lookupMethod = existingDoc ? "full_path" : null;
          
          // If not found, try without environment prefix (for legacy records stored without prefix)
          if (!existingDoc && folderWithoutEnv !== docSet.id) {
            [existingDoc] = await db.select()
              .from(documents)
              .where(eq(documents.azureFolderName, folderWithoutEnv));
            if (existingDoc) lookupMethod = "without_env_prefix";
          }
          
          // If still not found, try UUID-only format (oldest legacy format)
          if (!existingDoc) {
            [existingDoc] = await db.select()
              .from(documents)
              .where(eq(documents.azureFolderName, uuid));
            
            // Migrate legacy record to new format if found
            if (existingDoc) {
              lookupMethod = "uuid_only";
              [existingDoc] = await db.update(documents)
                .set({ azureFolderName: docSet.id, updatedAt: getCurrentTimestamp() })
                .where(eq(documents.id, existingDoc.id))
                .returning();
            }
          }
          
          // Debug log for first few documents
          if (documentSets.indexOf(docSet) < 3) {
            console.log(`[Documents API] Lookup for docSet.id="${docSet.id}": parts=${idParts.length}, folderWithoutEnv="${folderWithoutEnv}", uuid="${uuid}", found=${!!existingDoc}, method=${lookupMethod}, docEnv=${existingDoc?.environment}`);
          }
          
          if (!existingDoc) {
            [existingDoc] = await db.insert(documents).values({
              name: docSet.name,
              description: `Lease document set: ${docSet.name}`,
              azureBlobPath: docSet.combinedPdfPath,
              azureFolderName: docSet.id,
              reviewCompleted: false,
              extractionStatus: docSet.jsonPath ? "extracted" : "none",
              updatedAt: getCurrentTimestamp(),
              environment: getAppEnvironment(),
            }).returning();
          } else if (existingDoc.azureBlobPath !== docSet.combinedPdfPath) {
            [existingDoc] = await db.update(documents)
              .set({ azureBlobPath: docSet.combinedPdfPath, updatedAt: getCurrentTimestamp() })
              .where(eq(documents.id, existingDoc.id))
              .returning();
          }

          // Fix extraction status if jsonPath exists but status shows otherwise
          // This handles stuck "extracting" status or "none" status when extraction actually completed
          if (docSet.jsonPath && existingDoc.extractionStatus !== "extracted") {
            // Calculate extraction duration from database timestamp if available
            let extractionDurationMs: number | undefined;
            if (existingDoc.extractionStartedAt) {
              extractionDurationMs = Date.now() - new Date(existingDoc.extractionStartedAt).getTime();
            }
            
            await db.update(documents)
              .set({ 
                extractionStatus: "extracted",
                extractionJobId: null,
                extractionError: null,
                extractionDurationMs,
                lastExtractedAt: existingDoc.lastExtractedAt || new Date().toISOString(),
                updatedAt: getCurrentTimestamp(),
              })
              .where(eq(documents.id, existingDoc.id));
            existingDoc.extractionStatus = "extracted";
            existingDoc.extractionJobId = null;
            existingDoc.extractionError = null;
          }
          
          // Handle stuck "extracting" status when there's no jsonPath
          // Try to check the extraction job status if we have a job ID
          if (!docSet.jsonPath && existingDoc.extractionStatus === "extracting" && existingDoc.extractionJobId) {
            try {
              const status = await pollExtractionStatus(existingDoc.extractionJobId);
              
              if (status.status.toLowerCase() === "succeeded" && status.result) {
                // Extraction completed - save results
                const jsonPath = `${docSet.id}/extraction-results.json`;
                await uploadJsonToBlob(jsonPath, status.result as object);
                
                // Calculate extraction duration from database timestamp
                let extractionDurationMs: number | undefined;
                if (existingDoc.extractionStartedAt) {
                  extractionDurationMs = Date.now() - new Date(existingDoc.extractionStartedAt).getTime();
                }
                
                await db.update(documents)
                  .set({ 
                    extractionStatus: "extracted",
                    extractionError: null,
                    lastExtractedAt: new Date().toISOString(),
                    extractionJobId: null,
                    extractionDurationMs,
                    updatedAt: getCurrentTimestamp(),
                  })
                  .where(eq(documents.id, existingDoc.id));
                existingDoc.extractionStatus = "extracted";
                existingDoc.extractionJobId = null;
                
                // Also update docSet.jsonPath for downstream processing
                docSet.jsonPath = jsonPath;
              } else if (status.status.toLowerCase() === "failed") {
                await db.update(documents)
                  .set({ 
                    extractionStatus: "error",
                    extractionError: status.error || "Extraction failed",
                    extractionJobId: null,
                    updatedAt: getCurrentTimestamp(),
                  })
                  .where(eq(documents.id, existingDoc.id));
                existingDoc.extractionStatus = "error";
                existingDoc.extractionError = status.error || "Extraction failed";
                existingDoc.extractionJobId = null;
              }
              // If still running, leave status as "extracting"
            } catch (error) {
              // If we can't poll the job (network error, job expired, etc.), mark as error
              console.error(`Failed to check extraction status for document ${existingDoc.id}:`, error);
              await db.update(documents)
                .set({ 
                  extractionStatus: "error",
                  extractionError: "Extraction status check failed - please retry",
                  extractionJobId: null,
                  updatedAt: getCurrentTimestamp(),
                })
                .where(eq(documents.id, existingDoc.id));
              existingDoc.extractionStatus = "error";
              existingDoc.extractionError = "Extraction status check failed - please retry";
              existingDoc.extractionJobId = null;
            }
          }

          if (docSet.jsonPath) {
            const existingCategories = await db.select()
              .from(extractedCategories)
              .where(eq(extractedCategories.documentId, existingDoc.id));

            if (existingCategories.length === 0) {
              const extractedData = await readJsonFromBlob(docSet.jsonPath);
              if (extractedData) {
                const analyzerToUse = existingDoc.analyzerType || "CRE_TEST_IA";
                await upsertFieldSchemaDefinitions(analyzerToUse);
                await saveExtractedDataToDb(existingDoc.id, extractedData, analyzerToUse);
                
                // Backfill pageCount if it's missing
                if (!existingDoc.pageCount && extractedData.pageCount) {
                  await db.update(documents)
                    .set({ pageCount: extractedData.pageCount, updatedAt: getCurrentTimestamp() })
                    .where(eq(documents.id, existingDoc.id));
                  existingDoc.pageCount = extractedData.pageCount;
                }
              }
            } else if (!existingDoc.pageCount) {
              // Categories exist but pageCount is missing - backfill from extraction result
              const extractedData = await readJsonFromBlob(docSet.jsonPath);
              if (extractedData?.pageCount) {
                await db.update(documents)
                  .set({ pageCount: extractedData.pageCount, updatedAt: getCurrentTimestamp() })
                  .where(eq(documents.id, existingDoc.id));
                existingDoc.pageCount = extractedData.pageCount;
              }
            }
          }

          // Count fields that are either confirmed or modified for this document (indicates review activity)
          const reviewedFieldsResult = await db.select({ count: sql<number>`count(*)` })
            .from(extractedFields)
            .innerJoin(extractedCategories, eq(extractedFields.categoryId, extractedCategories.id))
            .where(and(
              eq(extractedCategories.documentId, existingDoc.id),
              or(eq(extractedFields.userModified, true), eq(extractedFields.confirmed, true))
            ));
          const modifiedFieldCount = Number(reviewedFieldsResult[0]?.count || 0);

          // Get file metadata from the database (includes sortOrder and display names)
          const fileRecords = await db.select().from(documentFiles)
            .where(eq(documentFiles.documentId, existingDoc.id));
          
          // Build maps for display names, sort orders, extraction versions, and database IDs
          const fileMetaMap = new Map<string, { fileName: string; sortOrder: number; extractedInVersion: number | null; dbId: number }>();
          for (const record of fileRecords) {
            fileMetaMap.set(record.blobPath, { 
              fileName: record.fileName, 
              sortOrder: record.sortOrder,
              extractedInVersion: record.extractedInVersion ?? null,
              dbId: record.id
            });
          }

          // Map Azure files to include metadata and sort by saved order
          // Track used IDs to prevent duplicates when metadata is missing
          const usedIds = new Set<number>();
          const files = docSet.allPdfFiles.map((pdfFile, index) => {
            const defaultFileName = pdfFile.path.split("/").pop() || pdfFile.path;
            const meta = fileMetaMap.get(pdfFile.path);
            
            // Use database ID for the file id (for PDF fetching), sortOrder for display order
            // If no database record yet (new file), use negative index as temporary ID
            let fileId = meta?.dbId ?? -(index + 1);
            usedIds.add(fileId);
            
            // If no metadata but document was extracted, assume file was part of extraction
            // This handles legacy data where file records are missing
            // BUT only if the file was uploaded BEFORE the last extraction (not new files added after)
            let extractedInVersion = meta?.extractedInVersion ?? null;
            if (extractedInVersion === null && existingDoc.hasExtracted && existingDoc.extractionVersion > 0) {
              // Check if this file is NOT combined.pdf
              if (!defaultFileName.toLowerCase().includes('combined.pdf')) {
                // Only auto-assign if file was uploaded before the last extraction
                const fileUploadDate = pdfFile.lastModified ? new Date(pdfFile.lastModified) : null;
                const lastExtractedDate = existingDoc.lastExtractedAt ? new Date(existingDoc.lastExtractedAt) : null;
                if (!fileUploadDate || !lastExtractedDate || fileUploadDate <= lastExtractedDate) {
                  extractedInVersion = existingDoc.extractionVersion;
                }
                // If file was uploaded AFTER last extraction, keep extractedInVersion as null (new file)
              }
            }
            
            return {
              id: fileId,
              fileName: meta?.fileName || defaultFileName,
              blobPath: pdfFile.path,
              fileSize: null,
              uploadedAt: pdfFile.lastModified || new Date().toISOString(),
              sortOrder: meta?.sortOrder ?? index,
              extractedInVersion,
            };
          });
          
          // Sort files by their saved order (sortOrder field)
          files.sort((a, b) => a.sortOrder - b.sortOrder);
          
          return {
            id: existingDoc.id,
            name: existingDoc.name,
            description: existingDoc.description || `Lease document set: ${docSet.name}`,
            blobPath: docSet.combinedPdfPath,
            reviewCompleted: existingDoc.reviewCompleted,
            extractionStatus: existingDoc.extractionStatus,
            extractionError: existingDoc.extractionError,
            lastExtractedAt: existingDoc.lastExtractedAt,
            analyzerType: existingDoc.analyzerType,
            updatedAt: existingDoc.updatedAt,
            updatedBy: existingDoc.updatedBy,
            modifiedFieldCount,
            files,
            projectId: existingDoc.projectId,
            folderId: existingDoc.folderId,
            // Intelligent extraction tracking
            hasExtracted: existingDoc.hasExtracted ?? false,
            extractionVersion: existingDoc.extractionVersion ?? 0,
            lastExtractedFileOrder: existingDoc.lastExtractedFileOrder as string[] | null,
            // Environment for filtering
            environment: existingDoc.environment,
          };
        })
      );
      
      // Filter by environment to isolate dev/prod data
      const currentEnv = getAppEnvironment();
      console.log(`[Documents API] Current environment: ${currentEnv}, APP_ENVIRONMENT=${process.env.APP_ENVIRONMENT}`);
      console.log(`[Documents API] Total documents before filter: ${documentsWithStatus.length}`);
      let filteredDocuments = documentsWithStatus.filter(doc => doc.environment === currentEnv);
      console.log(`[Documents API] Documents after environment filter: ${filteredDocuments.length}`);
      
      // Filter by projectId if provided
      if (projectId !== undefined) {
        const beforeProjectFilter = filteredDocuments.length;
        filteredDocuments = filteredDocuments.filter(doc => doc.projectId === projectId);
        console.log(`[Documents API] Project filter: ${beforeProjectFilter} -> ${filteredDocuments.length} (projectId=${projectId})`);
      }
      
      // Enforce multi-tenancy: non-super-admins can only see documents from their projects
      const userId = req.user?.claims?.sub;
      if (userId) {
        const accessInfo = await getUserAccessInfo(userId);
        if (!accessInfo.isSuperAdmin) {
          filteredDocuments = filteredDocuments.filter(doc => 
            doc.projectId && accessInfo.projectIds.includes(doc.projectId)
          );
        }
      }
      
      // Sort by document ID descending (newest first)
      filteredDocuments.sort((a, b) => b.id - a.id);
      
      res.json(filteredDocuments);
    } catch (error) {
      console.error("Error fetching documents:", error);
      res.status(500).json({ error: "Failed to fetch documents" });
    }
  });

  app.get("/api/analyzers", async (req, res) => {
    try {
      const analyzers = await listAnalyzers();
      
      // Get display name and hidden mappings
      const displayNameRecords = await db.select().from(analyzerDisplayNames);
      const displayNameMap = new Map(displayNameRecords.map(r => [r.analyzerId, { displayName: r.displayName, hidden: r.hidden }]));
      
      // Add displayName and hidden to each analyzer
      const analyzersWithDisplayNames = analyzers.map(analyzer => {
        const config = displayNameMap.get(analyzer.id);
        return {
          ...analyzer,
          displayName: config?.displayName || analyzer.name,
          hidden: config?.hidden || false,
        };
      });
      
      res.json(analyzersWithDisplayNames);
    } catch (error) {
      console.error("Error fetching analyzers:", error);
      res.status(500).json({ error: "Failed to fetch analyzers", message: error instanceof Error ? error.message : "Unknown error" });
    }
  });

  app.get("/api/analyzer-display-names", async (req, res) => {
    try {
      const displayNames = await db.select().from(analyzerDisplayNames);
      res.json(displayNames);
    } catch (error) {
      console.error("Error fetching analyzer display names:", error);
      res.status(500).json({ error: "Failed to fetch analyzer display names" });
    }
  });

  app.put("/api/analyzer-display-names/:analyzerId", async (req, res) => {
    try {
      const { analyzerId } = req.params;
      const { displayName, hidden } = req.body;
      
      // Build update object
      const updateValues: { displayName?: string | null; hidden?: boolean } = {};
      
      if (displayName !== undefined) {
        updateValues.displayName = displayName?.trim() || null;
      }
      if (hidden !== undefined) {
        updateValues.hidden = hidden === true;
      }
      
      // Check if we have any values to update
      if (Object.keys(updateValues).length === 0) {
        res.status(400).json({ error: "No values provided to update" });
        return;
      }
      
      // Upsert the analyzer settings
      await db.insert(analyzerDisplayNames)
        .values({ 
          analyzerId, 
          displayName: updateValues.displayName ?? null,
          hidden: updateValues.hidden ?? false
        })
        .onConflictDoUpdate({
          target: analyzerDisplayNames.analyzerId,
          set: updateValues
        });
      
      // Fetch the updated record
      const [updated] = await db.select().from(analyzerDisplayNames).where(eq(analyzerDisplayNames.analyzerId, analyzerId));
      res.json({ analyzerId, displayName: updated?.displayName, hidden: updated?.hidden ?? false });
    } catch (error) {
      console.error("Error updating analyzer display name:", error);
      res.status(500).json({ error: "Failed to update analyzer display name" });
    }
  });

  // ============================================
  // ANALYZER FIELD GROUPS (Default Groups)
  // ============================================

  /**
   * GET /api/analyzer-field-groups/:analyzerId - Get all field groups for an analyzer
   */
  app.get("/api/analyzer-field-groups/:analyzerId", isAuthenticated, async (req: any, res) => {
    try {
      const { analyzerId } = req.params;
      const normalizedId = analyzerId.toLowerCase();
      
      const groups = await db.select().from(analyzerFieldGroups)
        .where(eq(analyzerFieldGroups.analyzerId, normalizedId))
        .orderBy(analyzerFieldGroups.displayOrder);
      
      // Get assignments for each group
      const groupsWithAssignments = await Promise.all(groups.map(async (group) => {
        const assignments = await db.select().from(analyzerFieldGroupAssignments)
          .where(eq(analyzerFieldGroupAssignments.groupId, group.id))
          .orderBy(analyzerFieldGroupAssignments.displayOrder);
        return { ...group, fields: assignments.map(a => a.fieldName) };
      }));
      
      res.json(groupsWithAssignments);
    } catch (error) {
      console.error("Error fetching analyzer field groups:", error);
      res.status(500).json({ error: "Failed to fetch analyzer field groups" });
    }
  });

  /**
   * POST /api/analyzer-field-groups/:analyzerId - Create a new field group for an analyzer
   */
  app.post("/api/analyzer-field-groups/:analyzerId", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) {
        res.status(401).json({ error: "Unauthorized" });
        return;
      }
      
      const [user] = await db.select().from(users).where(eq(users.id, userId));
      if (!user || user.role !== "super_admin") {
        res.status(403).json({ error: "Forbidden - Super admin access required" });
        return;
      }
      
      const { analyzerId } = req.params;
      const normalizedId = analyzerId.toLowerCase();
      const { name, description, displayOrder, fields } = req.body;
      
      if (!name || typeof name !== "string") {
        res.status(400).json({ error: "Group name is required" });
        return;
      }
      
      // Get the next display order if not provided
      let order = displayOrder;
      if (order === undefined) {
        const [maxOrder] = await db.select({ max: sql<number>`COALESCE(MAX(display_order), -1) + 1` })
          .from(analyzerFieldGroups)
          .where(eq(analyzerFieldGroups.analyzerId, normalizedId));
        order = maxOrder?.max ?? 0;
      }
      
      // Create the group
      const [newGroup] = await db.insert(analyzerFieldGroups).values({
        analyzerId: normalizedId,
        name: name.trim(),
        description: description?.trim() || null,
        displayOrder: order,
      }).returning();
      
      // Add field assignments if provided
      if (fields && Array.isArray(fields) && fields.length > 0) {
        await db.insert(analyzerFieldGroupAssignments).values(
          fields.map((fieldName: string, idx: number) => ({
            groupId: newGroup.id,
            fieldName,
            displayOrder: idx,
          }))
        );
      }
      
      res.json({ ...newGroup, fields: fields || [] });
    } catch (error) {
      console.error("Error creating analyzer field group:", error);
      res.status(500).json({ error: "Failed to create analyzer field group" });
    }
  });

  /**
   * PUT /api/analyzer-field-groups/:groupId - Update a field group
   */
  app.put("/api/analyzer-field-groups/:groupId", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) {
        res.status(401).json({ error: "Unauthorized" });
        return;
      }
      
      const [user] = await db.select().from(users).where(eq(users.id, userId));
      if (!user || user.role !== "super_admin") {
        res.status(403).json({ error: "Forbidden - Super admin access required" });
        return;
      }
      
      const groupId = parseInt(req.params.groupId);
      const { name, description, displayOrder, fields } = req.body;
      
      // Update the group
      const updates: { name?: string; description?: string | null; displayOrder?: number } = {};
      if (name !== undefined) updates.name = name.trim();
      if (description !== undefined) updates.description = description?.trim() || null;
      if (displayOrder !== undefined) updates.displayOrder = displayOrder;
      
      if (Object.keys(updates).length > 0) {
        await db.update(analyzerFieldGroups).set(updates).where(eq(analyzerFieldGroups.id, groupId));
      }
      
      // Update field assignments if provided
      if (fields !== undefined && Array.isArray(fields)) {
        // Remove existing assignments
        await db.delete(analyzerFieldGroupAssignments).where(eq(analyzerFieldGroupAssignments.groupId, groupId));
        
        // Add new assignments
        if (fields.length > 0) {
          await db.insert(analyzerFieldGroupAssignments).values(
            fields.map((fieldName: string, idx: number) => ({
              groupId,
              fieldName,
              displayOrder: idx,
            }))
          );
        }
      }
      
      // Fetch updated group
      const [updated] = await db.select().from(analyzerFieldGroups).where(eq(analyzerFieldGroups.id, groupId));
      const assignments = await db.select().from(analyzerFieldGroupAssignments)
        .where(eq(analyzerFieldGroupAssignments.groupId, groupId))
        .orderBy(analyzerFieldGroupAssignments.displayOrder);
      
      res.json({ ...updated, fields: assignments.map(a => a.fieldName) });
    } catch (error) {
      console.error("Error updating analyzer field group:", error);
      res.status(500).json({ error: "Failed to update analyzer field group" });
    }
  });

  /**
   * DELETE /api/analyzer-field-groups/:groupId - Delete a field group
   */
  app.delete("/api/analyzer-field-groups/:groupId", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) {
        res.status(401).json({ error: "Unauthorized" });
        return;
      }
      
      const [user] = await db.select().from(users).where(eq(users.id, userId));
      if (!user || user.role !== "super_admin") {
        res.status(403).json({ error: "Forbidden - Super admin access required" });
        return;
      }
      
      const groupId = parseInt(req.params.groupId);
      
      // Assignments will be deleted by CASCADE
      await db.delete(analyzerFieldGroups).where(eq(analyzerFieldGroups.id, groupId));
      
      res.json({ success: true });
    } catch (error) {
      console.error("Error deleting analyzer field group:", error);
      res.status(500).json({ error: "Failed to delete analyzer field group" });
    }
  });

  /**
   * PUT /api/analyzer-field-groups/:analyzerId/reorder - Reorder groups for an analyzer
   */
  app.put("/api/analyzer-field-groups/:analyzerId/reorder", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) {
        res.status(401).json({ error: "Unauthorized" });
        return;
      }
      
      const [user] = await db.select().from(users).where(eq(users.id, userId));
      if (!user || user.role !== "super_admin") {
        res.status(403).json({ error: "Forbidden - Super admin access required" });
        return;
      }
      
      const { groupIds } = req.body;
      if (!Array.isArray(groupIds)) {
        res.status(400).json({ error: "groupIds array is required" });
        return;
      }
      
      // Update display order for each group
      for (let i = 0; i < groupIds.length; i++) {
        await db.update(analyzerFieldGroups)
          .set({ displayOrder: i })
          .where(eq(analyzerFieldGroups.id, groupIds[i]));
      }
      
      res.json({ success: true });
    } catch (error) {
      console.error("Error reordering analyzer field groups:", error);
      res.status(500).json({ error: "Failed to reorder analyzer field groups" });
    }
  });

  // ============================================
  // PROJECT FIELD GROUPS (Project-Level Overrides)
  // ============================================

  /**
   * GET /api/projects/:projectId/field-groups/:analyzerId - Get project field groups
   * Returns project overrides if they exist, otherwise returns analyzer defaults
   */
  app.get("/api/projects/:projectId/field-groups/:analyzerId", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) {
        res.status(401).json({ error: "Unauthorized" });
        return;
      }
      
      const projectId = parseInt(req.params.projectId);
      const analyzerId = req.params.analyzerId.toLowerCase();
      
      // Check project access (super admin or has access to project)
      const [user] = await db.select().from(users).where(eq(users.id, userId));
      if (!user) {
        res.status(403).json({ error: "Forbidden" });
        return;
      }
      
      if (user.role !== "super_admin") {
        const userProjectAccess = await db.select().from(userProjects)
          .where(and(
            eq(userProjects.userId, userId),
            eq(userProjects.projectId, projectId)
          ));
        if (userProjectAccess.length === 0) {
          res.status(403).json({ error: "Forbidden - No access to this project" });
          return;
        }
      }
      
      // Check for project-level overrides
      const projectGroups = await db.select().from(projectFieldGroups)
        .where(and(
          eq(projectFieldGroups.projectId, projectId),
          eq(projectFieldGroups.analyzerId, analyzerId)
        ))
        .orderBy(projectFieldGroups.displayOrder);
      
      if (projectGroups.length > 0) {
        // Return project-level groups
        const groupsWithAssignments = await Promise.all(projectGroups.map(async (group) => {
          const assignments = await db.select().from(projectFieldGroupAssignments)
            .where(eq(projectFieldGroupAssignments.groupId, group.id))
            .orderBy(projectFieldGroupAssignments.displayOrder);
          return { 
            ...group, 
            fieldAssignments: assignments.map(a => ({ 
              fieldKey: a.fieldName, 
              displayOrder: a.displayOrder 
            })),
            isProjectLevel: true 
          };
        }));
        res.json({ groups: groupsWithAssignments, usingProjectOverrides: true });
      } else {
        // Fall back to analyzer defaults
        const analyzerGroups = await db.select().from(analyzerFieldGroups)
          .where(eq(analyzerFieldGroups.analyzerId, analyzerId))
          .orderBy(analyzerFieldGroups.displayOrder);
        
        const groupsWithAssignments = await Promise.all(analyzerGroups.map(async (group) => {
          const assignments = await db.select().from(analyzerFieldGroupAssignments)
            .where(eq(analyzerFieldGroupAssignments.groupId, group.id))
            .orderBy(analyzerFieldGroupAssignments.displayOrder);
          return { 
            ...group, 
            fieldAssignments: assignments.map(a => ({ 
              fieldKey: a.fieldName, 
              displayOrder: a.displayOrder 
            })),
            isProjectLevel: false 
          };
        }));
        res.json({ groups: groupsWithAssignments, usingProjectOverrides: false });
      }
    } catch (error) {
      console.error("Error fetching project field groups:", error);
      res.status(500).json({ error: "Failed to fetch project field groups" });
    }
  });

  /**
   * POST /api/projects/:projectId/field-groups/:analyzerId/initialize - Initialize project groups from analyzer defaults
   */
  app.post("/api/projects/:projectId/field-groups/:analyzerId/initialize", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) {
        res.status(401).json({ error: "Unauthorized" });
        return;
      }
      
      const [user] = await db.select().from(users).where(eq(users.id, userId));
      if (!user || (user.role !== "super_admin" && user.role !== "client_admin")) {
        res.status(403).json({ error: "Forbidden - Admin access required" });
        return;
      }
      
      const projectId = parseInt(req.params.projectId);
      const analyzerId = req.params.analyzerId.toLowerCase();
      
      // Check project access for non-super admins
      if (user.role !== "super_admin") {
        const userProjectAccess = await db.select().from(userProjects)
          .where(and(
            eq(userProjects.userId, userId),
            eq(userProjects.projectId, projectId)
          ));
        if (userProjectAccess.length === 0) {
          res.status(403).json({ error: "Forbidden - No access to this project" });
          return;
        }
      }
      
      // Get analyzer defaults
      const analyzerGroups = await db.select().from(analyzerFieldGroups)
        .where(eq(analyzerFieldGroups.analyzerId, analyzerId))
        .orderBy(analyzerFieldGroups.displayOrder);
      
      // Create project groups from analyzer defaults
      for (const group of analyzerGroups) {
        const [newProjectGroup] = await db.insert(projectFieldGroups).values({
          projectId,
          analyzerId,
          name: group.name,
          description: group.description,
          displayOrder: group.displayOrder,
          sourceGroupId: group.id,
          isCustom: false,
        }).returning();
        
        // Copy field assignments
        const assignments = await db.select().from(analyzerFieldGroupAssignments)
          .where(eq(analyzerFieldGroupAssignments.groupId, group.id));
        
        if (assignments.length > 0) {
          await db.insert(projectFieldGroupAssignments).values(
            assignments.map(a => ({
              groupId: newProjectGroup.id,
              fieldName: a.fieldName,
              displayOrder: a.displayOrder,
            }))
          );
        }
      }
      
      // Fetch created groups
      const createdGroups = await db.select().from(projectFieldGroups)
        .where(and(
          eq(projectFieldGroups.projectId, projectId),
          eq(projectFieldGroups.analyzerId, analyzerId)
        ))
        .orderBy(projectFieldGroups.displayOrder);
      
      const groupsWithAssignments = await Promise.all(createdGroups.map(async (group) => {
        const assignments = await db.select().from(projectFieldGroupAssignments)
          .where(eq(projectFieldGroupAssignments.groupId, group.id));
        return { ...group, fields: assignments.map(a => a.fieldName) };
      }));
      
      res.json({ groups: groupsWithAssignments, usingProjectOverrides: true });
    } catch (error) {
      console.error("Error initializing project field groups:", error);
      res.status(500).json({ error: "Failed to initialize project field groups" });
    }
  });

  /**
   * POST /api/projects/:projectId/field-groups/:analyzerId - Create a custom project field group
   */
  app.post("/api/projects/:projectId/field-groups/:analyzerId", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) {
        res.status(401).json({ error: "Unauthorized" });
        return;
      }
      
      const [user] = await db.select().from(users).where(eq(users.id, userId));
      if (!user || (user.role !== "super_admin" && user.role !== "client_admin")) {
        res.status(403).json({ error: "Forbidden - Admin access required" });
        return;
      }
      
      const projectId = parseInt(req.params.projectId);
      const analyzerId = req.params.analyzerId.toLowerCase();
      const { name, description, displayOrder, fields } = req.body;
      
      // Check project access for non-super admins
      if (user.role !== "super_admin") {
        const userProjectAccess = await db.select().from(userProjects)
          .where(and(
            eq(userProjects.userId, userId),
            eq(userProjects.projectId, projectId)
          ));
        if (userProjectAccess.length === 0) {
          res.status(403).json({ error: "Forbidden - No access to this project" });
          return;
        }
      }
      
      if (!name || typeof name !== "string") {
        res.status(400).json({ error: "Group name is required" });
        return;
      }
      
      // Get the next display order if not provided
      let order = displayOrder;
      if (order === undefined) {
        const [maxOrder] = await db.select({ max: sql<number>`COALESCE(MAX(display_order), -1) + 1` })
          .from(projectFieldGroups)
          .where(and(
            eq(projectFieldGroups.projectId, projectId),
            eq(projectFieldGroups.analyzerId, analyzerId)
          ));
        order = maxOrder?.max ?? 0;
      }
      
      // Create the group
      const [newGroup] = await db.insert(projectFieldGroups).values({
        projectId,
        analyzerId,
        name: name.trim(),
        description: description?.trim() || null,
        displayOrder: order,
        isCustom: true,
      }).returning();
      
      // Add field assignments if provided
      if (fields && Array.isArray(fields) && fields.length > 0) {
        await db.insert(projectFieldGroupAssignments).values(
          fields.map((fieldName: string, idx: number) => ({
            groupId: newGroup.id,
            fieldName,
            displayOrder: idx,
          }))
        );
      }
      
      res.json({ ...newGroup, fields: fields || [] });
    } catch (error) {
      console.error("Error creating project field group:", error);
      res.status(500).json({ error: "Failed to create project field group" });
    }
  });

  /**
   * PUT /api/project-field-groups/:groupId - Update a project field group
   */
  app.put("/api/project-field-groups/:groupId", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) {
        res.status(401).json({ error: "Unauthorized" });
        return;
      }
      
      const [user] = await db.select().from(users).where(eq(users.id, userId));
      if (!user || (user.role !== "super_admin" && user.role !== "client_admin")) {
        res.status(403).json({ error: "Forbidden - Admin access required" });
        return;
      }
      
      const groupId = parseInt(req.params.groupId);
      const { name, description, displayOrder, fields } = req.body;
      
      // Update the group
      const updates: { name?: string; description?: string | null; displayOrder?: number } = {};
      if (name !== undefined) updates.name = name.trim();
      if (description !== undefined) updates.description = description?.trim() || null;
      if (displayOrder !== undefined) updates.displayOrder = displayOrder;
      
      if (Object.keys(updates).length > 0) {
        await db.update(projectFieldGroups).set(updates).where(eq(projectFieldGroups.id, groupId));
      }
      
      // Update field assignments if provided
      if (fields !== undefined && Array.isArray(fields)) {
        await db.delete(projectFieldGroupAssignments).where(eq(projectFieldGroupAssignments.groupId, groupId));
        
        if (fields.length > 0) {
          await db.insert(projectFieldGroupAssignments).values(
            fields.map((fieldName: string, idx: number) => ({
              groupId,
              fieldName,
              displayOrder: idx,
            }))
          );
        }
      }
      
      // Fetch updated group
      const [updated] = await db.select().from(projectFieldGroups).where(eq(projectFieldGroups.id, groupId));
      const assignments = await db.select().from(projectFieldGroupAssignments)
        .where(eq(projectFieldGroupAssignments.groupId, groupId))
        .orderBy(projectFieldGroupAssignments.displayOrder);
      
      res.json({ ...updated, fields: assignments.map(a => a.fieldName) });
    } catch (error) {
      console.error("Error updating project field group:", error);
      res.status(500).json({ error: "Failed to update project field group" });
    }
  });

  /**
   * DELETE /api/project-field-groups/:groupId - Delete a project field group
   */
  app.delete("/api/project-field-groups/:groupId", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) {
        res.status(401).json({ error: "Unauthorized" });
        return;
      }
      
      const [user] = await db.select().from(users).where(eq(users.id, userId));
      if (!user || (user.role !== "super_admin" && user.role !== "client_admin")) {
        res.status(403).json({ error: "Forbidden - Admin access required" });
        return;
      }
      
      const groupId = parseInt(req.params.groupId);
      await db.delete(projectFieldGroups).where(eq(projectFieldGroups.id, groupId));
      
      res.json({ success: true });
    } catch (error) {
      console.error("Error deleting project field group:", error);
      res.status(500).json({ error: "Failed to delete project field group" });
    }
  });

  /**
   * DELETE /api/projects/:projectId/field-groups/:analyzerId - Reset to analyzer defaults
   */
  app.delete("/api/projects/:projectId/field-groups/:analyzerId", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) {
        res.status(401).json({ error: "Unauthorized" });
        return;
      }
      
      const [user] = await db.select().from(users).where(eq(users.id, userId));
      if (!user || (user.role !== "super_admin" && user.role !== "client_admin")) {
        res.status(403).json({ error: "Forbidden - Admin access required" });
        return;
      }
      
      const projectId = parseInt(req.params.projectId);
      const analyzerId = req.params.analyzerId.toLowerCase();
      
      // Check project access for non-super admins
      if (user.role !== "super_admin") {
        const userProjectAccess = await db.select().from(userProjects)
          .where(and(
            eq(userProjects.userId, userId),
            eq(userProjects.projectId, projectId)
          ));
        if (userProjectAccess.length === 0) {
          res.status(403).json({ error: "Forbidden - No access to this project" });
          return;
        }
      }
      
      // Delete all project groups for this analyzer (assignments will cascade)
      await db.delete(projectFieldGroups).where(and(
        eq(projectFieldGroups.projectId, projectId),
        eq(projectFieldGroups.analyzerId, analyzerId)
      ));
      
      res.json({ success: true, usingProjectOverrides: false });
    } catch (error) {
      console.error("Error resetting project field groups:", error);
      res.status(500).json({ error: "Failed to reset project field groups" });
    }
  });

  /**
   * GET /api/analyzer-field-order/:analyzerId - Get custom field order for an analyzer
   * Returns the custom ordering if set, otherwise returns null
   * Requires super_admin role
   */
  app.get("/api/analyzer-field-order/:analyzerId", isAuthenticated, async (req: any, res) => {
    try {
      // Check for super_admin role
      const userId = req.user?.claims?.sub;
      if (!userId) {
        res.status(401).json({ error: "Unauthorized" });
        return;
      }
      
      const [user] = await db.select().from(users).where(eq(users.id, userId));
      if (!user || user.role !== "super_admin") {
        res.status(403).json({ error: "Forbidden - Super admin access required" });
        return;
      }
      
      const { analyzerId } = req.params;
      const normalizedId = analyzerId.toLowerCase();
      
      const [customOrder] = await db.select()
        .from(analyzerCustomFieldOrder)
        .where(eq(analyzerCustomFieldOrder.analyzerId, normalizedId));
      
      if (customOrder) {
        res.json(customOrder);
      } else {
        res.json(null);
      }
    } catch (error) {
      console.error("Error fetching analyzer field order:", error);
      res.status(500).json({ error: "Failed to fetch analyzer field order" });
    }
  });

  /**
   * GET /api/analyzer-schema/:analyzerId - Get the full schema definition for an analyzer
   * Returns categories with their fields based on field_schema_definitions table
   * Requires super_admin role
   */
  app.get("/api/analyzer-schema/:analyzerId", isAuthenticated, async (req: any, res) => {
    try {
      // Check for super_admin role
      const userId = req.user?.claims?.sub;
      if (!userId) {
        res.status(401).json({ error: "Unauthorized" });
        return;
      }
      
      const [user] = await db.select().from(users).where(eq(users.id, userId));
      if (!user || user.role !== "super_admin") {
        res.status(403).json({ error: "Forbidden - Super admin access required" });
        return;
      }
      
      const { analyzerId } = req.params;
      const normalizedId = analyzerId.toLowerCase();
      
      // Get analyzer metadata including last refreshed timestamp
      const [analyzerMeta] = await db.select()
        .from(analyzerDisplayNames)
        .where(eq(analyzerDisplayNames.analyzerId, normalizedId));
      
      // Get all schema definitions for this analyzer
      const schemaDefs = await db.select()
        .from(fieldSchemaDefinitions)
        .where(eq(fieldSchemaDefinitions.analyzerId, normalizedId));
      
      if (schemaDefs.length === 0) {
        res.json({ 
          categories: [],
          schemaLastRefreshedAt: analyzerMeta?.schemaLastRefreshedAt?.toISOString() || null
        });
        return;
      }
      
      // Group by category
      const categoryMap = new Map<string, {
        name: string;
        label: string;
        description: string | null;
        isArray: boolean;
        order: number;
        fields: Array<{
          name: string;
          label: string;
          description: string | null;
          type: string;
          method: string;
          order: number;
          enumValues: string[] | null;
          subFields?: Array<{
            name: string;
            label: string;
            description: string | null;
            type: string;
            order: number;
          }>;
        }>;
      }>();
      
      for (const def of schemaDefs) {
        if (!categoryMap.has(def.categoryName)) {
          categoryMap.set(def.categoryName, {
            name: def.categoryName,
            label: def.categoryLabel,
            description: def.categoryDescription,
            isArray: def.categoryIsArray,
            order: def.categoryOrder,
            fields: [],
          });
        }
        
        categoryMap.get(def.categoryName)!.fields.push({
          name: def.fieldName,
          label: def.fieldLabel,
          description: def.fieldDescription,
          type: def.fieldType,
          method: def.fieldMethod,
          order: def.fieldOrder,
          enumValues: def.fieldEnumValues,
          subFields: def.subFields || undefined,
        });
      }
      
      // Sort categories by order, then sort fields within each category by order
      const categories = Array.from(categoryMap.values())
        .sort((a, b) => a.order - b.order)
        .map(cat => ({
          ...cat,
          fields: cat.fields.sort((a, b) => a.order - b.order),
        }));
      
      res.json({ 
        categories,
        schemaLastRefreshedAt: analyzerMeta?.schemaLastRefreshedAt?.toISOString() || null
      });
    } catch (error) {
      console.error("Error fetching analyzer schema:", error);
      res.status(500).json({ error: "Failed to fetch analyzer schema" });
    }
  });

  /**
   * PUT /api/analyzer-field-order/:analyzerId - Save custom field order for an analyzer
   * Requires super_admin role
   */
  app.put("/api/analyzer-field-order/:analyzerId", isAuthenticated, async (req: any, res) => {
    try {
      // Check for super_admin role
      const userId = req.user?.claims?.sub;
      if (!userId) {
        res.status(401).json({ error: "Unauthorized" });
        return;
      }
      
      const [user] = await db.select().from(users).where(eq(users.id, userId));
      if (!user || user.role !== "super_admin") {
        res.status(403).json({ error: "Forbidden - Super admin access required" });
        return;
      }
      
      const { analyzerId } = req.params;
      const { categoryOrder } = req.body;
      const normalizedId = analyzerId.toLowerCase();
      
      // Validate categoryOrder structure
      if (!Array.isArray(categoryOrder)) {
        res.status(400).json({ error: "categoryOrder must be an array" });
        return;
      }
      
      for (const cat of categoryOrder) {
        if (!cat.categoryName || typeof cat.categoryName !== "string") {
          res.status(400).json({ error: "Each category must have a categoryName string" });
          return;
        }
        if (!Array.isArray(cat.fields)) {
          res.status(400).json({ error: "Each category must have a fields array" });
          return;
        }
      }
      
      // Upsert the custom order
      await db.insert(analyzerCustomFieldOrder)
        .values({
          analyzerId: normalizedId,
          categoryOrder: categoryOrder,
          updatedAt: new Date().toISOString(),
          updatedBy: userId,
        })
        .onConflictDoUpdate({
          target: analyzerCustomFieldOrder.analyzerId,
          set: {
            categoryOrder: categoryOrder,
            updatedAt: new Date().toISOString(),
            updatedBy: userId,
          },
        });
      
      // Fetch and return the updated record
      const [updated] = await db.select()
        .from(analyzerCustomFieldOrder)
        .where(eq(analyzerCustomFieldOrder.analyzerId, normalizedId));
      
      res.json(updated);
    } catch (error) {
      console.error("Error saving analyzer field order:", error);
      res.status(500).json({ error: "Failed to save analyzer field order" });
    }
  });

  /**
   * DELETE /api/analyzer-field-order/:analyzerId - Delete custom field order for an analyzer
   * Resets to default Azure order
   * Requires super_admin role
   */
  app.delete("/api/analyzer-field-order/:analyzerId", isAuthenticated, async (req: any, res) => {
    try {
      // Check for super_admin role
      const userId = req.user?.claims?.sub;
      if (!userId) {
        res.status(401).json({ error: "Unauthorized" });
        return;
      }
      
      const [user] = await db.select().from(users).where(eq(users.id, userId));
      if (!user || user.role !== "super_admin") {
        res.status(403).json({ error: "Forbidden - Super admin access required" });
        return;
      }
      
      const { analyzerId } = req.params;
      const normalizedId = analyzerId.toLowerCase();
      
      await db.delete(analyzerCustomFieldOrder)
        .where(eq(analyzerCustomFieldOrder.analyzerId, normalizedId));
      
      res.json({ success: true, message: "Custom field order deleted, using default order" });
    } catch (error) {
      console.error("Error deleting analyzer field order:", error);
      res.status(500).json({ error: "Failed to delete analyzer field order" });
    }
  });

  /**
   * POST /api/analyzer-schema/:analyzerId/refresh - Force refresh schema definitions for an analyzer
   * Re-fetches schema from Azure and updates the database with latest fields including subFields
   * Requires super_admin role
   */
  app.post("/api/analyzer-schema/:analyzerId/refresh", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) {
        res.status(401).json({ error: "Unauthorized" });
        return;
      }
      
      const [user] = await db.select().from(users).where(eq(users.id, userId));
      if (!user || user.role !== "super_admin") {
        res.status(403).json({ error: "Forbidden - Super admin access required" });
        return;
      }
      
      const { analyzerId } = req.params;
      const normalizedId = analyzerId.toLowerCase();
      
      // Delete existing schema definitions for this analyzer
      await db.delete(fieldSchemaDefinitions)
        .where(eq(fieldSchemaDefinitions.analyzerId, normalizedId));
      
      console.log(`Deleted existing schema definitions for analyzer: ${normalizedId}`);
      
      // Re-fetch and save schema from Azure (pass original case as it handles normalization internally)
      await upsertFieldSchemaDefinitions(analyzerId);
      
      // Update the last refreshed timestamp
      const now = new Date();
      await db.insert(analyzerDisplayNames)
        .values({ analyzerId: normalizedId, schemaLastRefreshedAt: now })
        .onConflictDoUpdate({
          target: analyzerDisplayNames.analyzerId,
          set: { schemaLastRefreshedAt: now }
        });
      
      // Return the new count
      const [count] = await db.select({ count: sql<number>`count(*)` })
        .from(fieldSchemaDefinitions)
        .where(eq(fieldSchemaDefinitions.analyzerId, normalizedId));
      
      res.json({ 
        success: true, 
        message: `Schema refreshed for ${analyzerId}`,
        fieldCount: Number(count?.count || 0),
        lastRefreshedAt: now.toISOString()
      });
    } catch (error) {
      console.error("Error refreshing analyzer schema:", error);
      res.status(500).json({ error: "Failed to refresh analyzer schema" });
    }
  });

  /**
   * GET /api/field-schema - Get schema definitions for an analyzer
   * Used by the comparison feature to show available categories and fields
   * Returns flat array of field schema definitions for the given analyzerId
   */
  app.get("/api/field-schema", isAuthenticated, async (req: any, res) => {
    try {
      const { analyzerId } = req.query;
      
      if (!analyzerId || typeof analyzerId !== 'string') {
        res.status(400).json({ error: "analyzerId query parameter is required" });
        return;
      }
      
      const normalizedId = analyzerId.toLowerCase();
      
      // Get all schema definitions for this analyzer
      const schemaDefs = await db.select()
        .from(fieldSchemaDefinitions)
        .where(eq(fieldSchemaDefinitions.analyzerId, normalizedId));
      
      res.json(schemaDefs);
    } catch (error) {
      console.error("Error fetching field schema:", error);
      res.status(500).json({ error: "Failed to fetch field schema" });
    }
  });

  /**
   * GET /api/analyzer-enum-labels/:analyzerId - Get custom enum labels for an analyzer
   * Returns all custom enum labels for classify fields in this analyzer
   */
  app.get("/api/analyzer-enum-labels/:analyzerId", isAuthenticated, async (req: any, res) => {
    try {
      const { analyzerId } = req.params;
      const normalizedId = analyzerId.toLowerCase();
      
      const labels = await db.select()
        .from(analyzerFieldEnumLabels)
        .where(eq(analyzerFieldEnumLabels.analyzerId, normalizedId));
      
      res.json(labels);
    } catch (error) {
      console.error("Error fetching analyzer enum labels:", error);
      res.status(500).json({ error: "Failed to fetch analyzer enum labels" });
    }
  });

  /**
   * PUT /api/analyzer-enum-labels/:analyzerId/:categoryName/:fieldName - Save custom enum labels for a field
   * Creates or updates the custom enum labels for a classify field
   * Requires super_admin role
   */
  app.put("/api/analyzer-enum-labels/:analyzerId/:categoryName/:fieldName", isAuthenticated, async (req: any, res) => {
    try {
      // Check for super_admin role
      const userId = req.user?.claims?.sub;
      if (!userId) {
        res.status(401).json({ error: "Unauthorized" });
        return;
      }
      
      const [user] = await db.select().from(users).where(eq(users.id, userId));
      if (!user || user.role !== "super_admin") {
        res.status(403).json({ error: "Forbidden - Super admin access required" });
        return;
      }
      
      const { analyzerId, categoryName, fieldName } = req.params;
      const { enumLabels } = req.body as { enumLabels: EnumLabelMapping[] };
      
      if (!Array.isArray(enumLabels)) {
        res.status(400).json({ error: "enumLabels must be an array" });
        return;
      }
      
      const normalizedId = analyzerId.toLowerCase();
      const normalizedCategory = categoryName.toLowerCase();
      const normalizedField = fieldName.toLowerCase();
      
      await db.insert(analyzerFieldEnumLabels)
        .values({
          analyzerId: normalizedId,
          categoryName: normalizedCategory,
          fieldName: normalizedField,
          enumLabels,
          updatedAt: new Date().toISOString(),
          updatedBy: userId,
        })
        .onConflictDoUpdate({
          target: [analyzerFieldEnumLabels.analyzerId, analyzerFieldEnumLabels.categoryName, analyzerFieldEnumLabels.fieldName],
          set: {
            enumLabels,
            updatedAt: new Date().toISOString(),
            updatedBy: userId,
          },
        });
      
      const [saved] = await db.select()
        .from(analyzerFieldEnumLabels)
        .where(and(
          eq(analyzerFieldEnumLabels.analyzerId, normalizedId),
          eq(analyzerFieldEnumLabels.categoryName, normalizedCategory),
          eq(analyzerFieldEnumLabels.fieldName, normalizedField)
        ));
      
      res.json(saved);
    } catch (error) {
      console.error("Error saving analyzer enum labels:", error);
      res.status(500).json({ error: "Failed to save analyzer enum labels" });
    }
  });

  /**
   * DELETE /api/analyzer-enum-labels/:analyzerId/:categoryName/:fieldName - Delete custom enum labels for a field
   * Resets the field to default enum labels from Azure
   * Requires super_admin role
   */
  app.delete("/api/analyzer-enum-labels/:analyzerId/:categoryName/:fieldName", isAuthenticated, async (req: any, res) => {
    try {
      // Check for super_admin role
      const userId = req.user?.claims?.sub;
      if (!userId) {
        res.status(401).json({ error: "Unauthorized" });
        return;
      }
      
      const [user] = await db.select().from(users).where(eq(users.id, userId));
      if (!user || user.role !== "super_admin") {
        res.status(403).json({ error: "Forbidden - Super admin access required" });
        return;
      }
      
      const { analyzerId, categoryName, fieldName } = req.params;
      const normalizedId = analyzerId.toLowerCase();
      const normalizedCategory = categoryName.toLowerCase();
      const normalizedField = fieldName.toLowerCase();
      
      await db.delete(analyzerFieldEnumLabels)
        .where(and(
          eq(analyzerFieldEnumLabels.analyzerId, normalizedId),
          eq(analyzerFieldEnumLabels.categoryName, normalizedCategory),
          eq(analyzerFieldEnumLabels.fieldName, normalizedField)
        ));
      
      res.json({ success: true, message: "Custom enum labels deleted, using default values" });
    } catch (error) {
      console.error("Error deleting analyzer enum labels:", error);
      res.status(500).json({ error: "Failed to delete analyzer enum labels" });
    }
  });

  /**
   * GET /api/analyzer-field-labels/:analyzerId - Get custom field labels for an analyzer
   * Returns all custom field and category labels for this analyzer
   */
  app.get("/api/analyzer-field-labels/:analyzerId", isAuthenticated, async (req: any, res) => {
    try {
      const { analyzerId } = req.params;
      const normalizedId = analyzerId.toLowerCase();
      
      const labels = await db.select()
        .from(analyzerFieldLabels)
        .where(eq(analyzerFieldLabels.analyzerId, normalizedId));
      
      res.json(labels);
    } catch (error) {
      console.error("Error fetching analyzer field labels:", error);
      res.status(500).json({ error: "Failed to fetch analyzer field labels" });
    }
  });

  /**
   * PUT /api/analyzer-field-labels/:analyzerId - Save custom field labels for an analyzer
   * Creates or updates custom field labels (batch operation)
   * Requires super_admin role
   */
  app.put("/api/analyzer-field-labels/:analyzerId", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) {
        res.status(401).json({ error: "Unauthorized" });
        return;
      }
      
      const [user] = await db.select().from(users).where(eq(users.id, userId));
      if (!user || user.role !== "super_admin") {
        res.status(403).json({ error: "Forbidden - Super admin access required" });
        return;
      }
      
      const { analyzerId } = req.params;
      const { labels } = req.body as { labels: Array<{ categoryName: string; fieldName: string | null; customLabel: string }> };
      
      if (!Array.isArray(labels)) {
        res.status(400).json({ error: "labels must be an array" });
        return;
      }
      
      const normalizedId = analyzerId.toLowerCase();
      
      // Upsert each label
      for (const label of labels) {
        const normalizedCategory = label.categoryName.toLowerCase();
        const normalizedField = label.fieldName?.toLowerCase() || null;
        
        await db.insert(analyzerFieldLabels)
          .values({
            analyzerId: normalizedId,
            categoryName: normalizedCategory,
            fieldName: normalizedField,
            customLabel: label.customLabel,
            updatedAt: new Date().toISOString(),
            updatedBy: userId,
          })
          .onConflictDoUpdate({
            target: [analyzerFieldLabels.analyzerId, analyzerFieldLabels.categoryName, analyzerFieldLabels.fieldName],
            set: {
              customLabel: label.customLabel,
              updatedAt: new Date().toISOString(),
              updatedBy: userId,
            },
          });
      }
      
      // Return all labels for this analyzer
      const allLabels = await db.select()
        .from(analyzerFieldLabels)
        .where(eq(analyzerFieldLabels.analyzerId, normalizedId));
      
      res.json(allLabels);
    } catch (error) {
      console.error("Error saving analyzer field labels:", error);
      res.status(500).json({ error: "Failed to save analyzer field labels" });
    }
  });

  /**
   * DELETE /api/analyzer-field-labels/:analyzerId/:categoryName/:fieldName? - Delete a custom field label
   * Resets the field/category to default label from schema
   * Requires super_admin role
   * If fieldName is omitted, deletes the category label
   */
  app.delete("/api/analyzer-field-labels/:analyzerId/:categoryName/:fieldName?", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) {
        res.status(401).json({ error: "Unauthorized" });
        return;
      }
      
      const [user] = await db.select().from(users).where(eq(users.id, userId));
      if (!user || user.role !== "super_admin") {
        res.status(403).json({ error: "Forbidden - Super admin access required" });
        return;
      }
      
      const { analyzerId, categoryName, fieldName } = req.params;
      const normalizedId = analyzerId.toLowerCase();
      const normalizedCategory = categoryName.toLowerCase();
      const normalizedField = fieldName?.toLowerCase() || null;
      
      if (normalizedField) {
        await db.delete(analyzerFieldLabels)
          .where(and(
            eq(analyzerFieldLabels.analyzerId, normalizedId),
            eq(analyzerFieldLabels.categoryName, normalizedCategory),
            eq(analyzerFieldLabels.fieldName, normalizedField)
          ));
      } else {
        await db.delete(analyzerFieldLabels)
          .where(and(
            eq(analyzerFieldLabels.analyzerId, normalizedId),
            eq(analyzerFieldLabels.categoryName, normalizedCategory),
            isNull(analyzerFieldLabels.fieldName)
          ));
      }
      
      res.json({ success: true, message: "Custom field label deleted, using default value" });
    } catch (error) {
      console.error("Error deleting analyzer field label:", error);
      res.status(500).json({ error: "Failed to delete analyzer field label" });
    }
  });

  app.post("/api/documents", isAuthenticated, async (req: any, res) => {
    try {
      const { name, template, projectId, folderId } = req.body;
      
      if (!name || typeof name !== "string") {
        res.status(400).json({ error: "Name is required" });
        return;
      }

      const { uuid, folderPath } = await createDocumentSetFolder(name);
      
      // Use env/uuid/name format to match listDocumentSets() id format with environment prefix
      const envPrefix = getEnvironmentPrefix();
      const azureFolderKey = `${envPrefix}/${uuid}/${name}`;
      
      // Get user display name for createdBy field
      let createdByName: string | null = null;
      const userId = req.user?.claims?.sub;
      if (userId) {
        const [user] = await db.select().from(users).where(eq(users.id, userId));
        if (user) {
          createdByName = [user.firstName, user.lastName].filter(Boolean).join(" ") || user.email || userId;
        }
      }
      
      const [newDocument] = await db.insert(documents).values({
        name,
        description: `Lease document set: ${name}`,
        azureBlobPath: null,
        azureFolderName: azureFolderKey,
        reviewCompleted: false,
        extractionStatus: "none",
        analyzerType: template || null,
        updatedAt: getCurrentTimestamp(),
        createdAt: getCurrentTimestamp(),
        createdBy: createdByName,
        // Associate document with project (multi-tenancy support)
        projectId: projectId ? parseInt(projectId) : null,
        // Environment isolation for dev/prod data separation
        environment: getAppEnvironment(),
        // Folder assignment - documents can be organized into folders within a project
        folderId: folderId ? parseInt(folderId) : null,
      }).returning();

      res.json({
        id: newDocument.id,
        name: newDocument.name,
        description: newDocument.description,
        reviewCompleted: newDocument.reviewCompleted,
        extractionStatus: newDocument.extractionStatus,
        analyzerType: newDocument.analyzerType,
        files: [],
      });
    } catch (error) {
      console.error("Error creating document set:", error);
      res.status(500).json({ error: "Failed to create document set" });
    }
  });

  async function upsertFieldSchemaDefinitions(analyzerId: string): Promise<void> {
    try {
      const definitions = await getAnalyzerFieldSchema(analyzerId);
      if (definitions.length === 0) {
        console.log(`No field definitions to upsert for analyzer ${analyzerId}`);
        return;
      }
      
      // Normalize analyzer ID for consistent lookups
      const normalizedAnalyzerId = analyzerId.toLowerCase();
      
      for (const def of definitions) {
        await db.insert(fieldSchemaDefinitions)
          .values({
            analyzerId: normalizedAnalyzerId,
            categoryName: def.categoryName,
            categoryLabel: def.categoryLabel,
            categoryDescription: def.categoryDescription,
            categoryIsArray: def.categoryIsArray,
            categoryOrder: def.categoryOrder,
            fieldName: def.fieldName,
            fieldLabel: def.fieldLabel,
            fieldDescription: def.fieldDescription,
            fieldType: def.fieldType,
            fieldMethod: def.fieldMethod,
            fieldEnumValues: def.fieldEnumValues,
            fieldOrder: def.fieldOrder,
            subFields: def.subFields || null,
          })
          .onConflictDoUpdate({
            target: [fieldSchemaDefinitions.analyzerId, fieldSchemaDefinitions.categoryName, fieldSchemaDefinitions.fieldName],
            set: {
              categoryLabel: def.categoryLabel,
              categoryDescription: def.categoryDescription,
              categoryIsArray: def.categoryIsArray,
              categoryOrder: def.categoryOrder,
              fieldLabel: def.fieldLabel,
              fieldDescription: def.fieldDescription,
              fieldType: def.fieldType,
              fieldMethod: def.fieldMethod,
              fieldEnumValues: def.fieldEnumValues,
              fieldOrder: def.fieldOrder,
              subFields: def.subFields || null,
            },
          });
      }
      
      console.log(`Upserted ${definitions.length} field schema definitions for analyzer ${analyzerId}`);
    } catch (error) {
      console.error(`Error upserting field schema definitions for ${analyzerId}:`, error);
    }
  }
  
  // One-time schema backfill: populate schema definitions for existing analyzers
  (async () => {
    try {
      console.log("Starting schema backfill check...");
      // Get unique analyzer types from extracted documents
      const analyzersInUse = await db.selectDistinct({ analyzerType: documents.analyzerType })
        .from(documents)
        .where(and(
          eq(documents.hasExtracted, true),
          sql`${documents.analyzerType} IS NOT NULL`
        ));
      
      console.log(`Found ${analyzersInUse.length} unique analyzers in use`);
      
      for (const { analyzerType } of analyzersInUse) {
        if (!analyzerType) continue;
        
        const normalizedId = analyzerType.toLowerCase();
        // Check if schema definitions already exist for this analyzer
        const [existing] = await db.select({ count: sql<number>`count(*)` })
          .from(fieldSchemaDefinitions)
          .where(eq(fieldSchemaDefinitions.analyzerId, normalizedId));
        
        const countValue = existing ? Number(existing.count) : 0;
        
        if (countValue === 0) {
          console.log(`Backfilling schema definitions for analyzer: ${analyzerType}`);
          await upsertFieldSchemaDefinitions(analyzerType);
        } else {
          console.log(`Schema definitions already exist for analyzer: ${analyzerType} (${countValue} fields)`);
        }
      }
      console.log("Schema backfill complete");
    } catch (error) {
      console.error("Error during schema backfill:", error);
    }
  })();

  async function saveExtractedDataToDb(documentId: number, data: ExtractedDataFromJson, analyzerId: string): Promise<void> {
    console.log(`[saveExtractedDataToDb] Starting for document ${documentId}, analyzer: ${analyzerId}`);
    if (!data.categories || !Array.isArray(data.categories)) {
      console.log("[saveExtractedDataToDb] No categories found in extracted data");
      return;
    }
    
    // Defensive check to prevent duplicate insertion from race conditions
    // This should catch cases where multiple concurrent requests try to save data
    const existingCategoriesCheck = await db.select({ id: extractedCategories.id })
      .from(extractedCategories)
      .where(eq(extractedCategories.documentId, documentId))
      .limit(1);
    
    if (existingCategoriesCheck.length > 0) {
      console.log(`[saveExtractedDataToDb] Document ${documentId} already has ${existingCategoriesCheck.length} categories. Skipping to prevent duplicates.`);
      return;
    }
    
    console.log(`[saveExtractedDataToDb] Processing ${data.categories.length} categories`);
    
    // Preload schema definitions for this analyzer
    const normalizedAnalyzerId = analyzerId.toLowerCase();
    const allSchemaDefinitions = await db.select().from(fieldSchemaDefinitions)
      .where(eq(fieldSchemaDefinitions.analyzerId, normalizedAnalyzerId));
    
    // Build a lookup map: normalize(categoryName).normalize(fieldName) -> schemaDef
    const schemaLookupMap = new Map<string, typeof allSchemaDefinitions[0]>();
    // Normalize removes spaces, underscores, and dots to match fields like "address.city" to schema "address_city"
    const normalize = (name: string) => name.toLowerCase().replace(/[\s_\.]/g, "");
    
    for (const schemaDef of allSchemaDefinitions) {
      const key = `${normalize(schemaDef.categoryName)}.${normalize(schemaDef.fieldName)}`;
      schemaLookupMap.set(key, schemaDef);
    }
    
    let categoryIndex = 0;
    for (const category of data.categories) {
      categoryIndex++;
      const categoryName = category.name.toLowerCase().replace(/\s+/g, "_");
      const categoryLabel = formatFieldLabel(category.name);
      console.log(`[saveExtractedDataToDb] Processing category ${categoryIndex}/${data.categories.length}: ${categoryName}`);
      
      const [insertedCategory] = await db.insert(extractedCategories).values({
        documentId,
        name: categoryName,
        label: categoryLabel,
        description: `Extracted ${categoryLabel} data`,
        isArray: category.isArray || false,
      }).returning();

      for (const field of category.fields) {
        const fieldLabel = formatFieldLabel(field.name);
        
        // Look up schema definition for this field to get fieldMethod and enumValues
        // Field names can be like "chargeType" or "charge_0_chargeType"
        let schemaDef: typeof allSchemaDefinitions[0] | undefined;
        
        // First try direct lookup: category.fieldName
        const directKey = `${normalize(categoryName)}.${normalize(field.name)}`;
        schemaDef = schemaLookupMap.get(directKey);
        
        // If not found, try parsing embedded array pattern: embeddedCategory_index_actualField
        if (!schemaDef) {
          const embeddedMatch = field.name.match(/^([a-zA-Z]+)_\d+_(.+)$/);
          if (embeddedMatch) {
            const embeddedCategory = normalize(embeddedMatch[1]);
            const actualField = normalize(embeddedMatch[2]);
            const embeddedKey = `${embeddedCategory}.${actualField}`;
            schemaDef = schemaLookupMap.get(embeddedKey);
          }
        }
        
        // Note: Removed field-name-only fallback as it caused incorrect matches
        // when the same field name exists in multiple categories (e.g., "type" in contact vs clause)
        // Fields should only match by category.fieldName or embedded pattern
        
        // Determine fieldMethod and enumValues from schema
        const fieldMethod = schemaDef?.fieldMethod || "extract";
        const enumValues = schemaDef?.fieldEnumValues as string[] | null;
        // Prefer schema field_type over Azure's returned type (ensures boolean fields stay boolean even with null values)
        const schemaFieldType = schemaDef?.fieldType;
        const effectiveFieldType = schemaFieldType || mapFieldType(field.type);
        
        const [insertedField] = await db.insert(extractedFields).values({
          categoryId: insertedCategory.id,
          documentId,
          name: field.name,
          label: fieldLabel,
          description: schemaDef?.fieldDescription || null,
          fieldType: effectiveFieldType,
          fieldMethod: fieldMethod,
          enumValues: enumValues,
          category: insertedCategory.name,
          arrayIndex: field.arrayIndex ?? null,
          value: field.value,
          valueType: effectiveFieldType,
          confidence: field.confidence,
          boundingRegions: field.boundingRegions || [],
          spans: field.spans || [],
          sourceContent: field.content || field.value,
          userModified: false,
          confirmed: false,
          originalValue: field.value,
          originalBoundingRegions: field.boundingRegions || [],
          originalSpans: field.spans || [],
          originalConfidence: field.confidence,
        }).returning();

        // Create audit log entry for baseline AI-extracted value
        await createAuditLogEntry({
          documentId,
          fieldId: insertedField.id,
          fieldName: field.name,
          fieldLabel: fieldLabel,
          categoryName: categoryName,
          arrayIndex: field.arrayIndex ?? null,
          action: 'created',
          source: 'ai_extraction',
          previousValue: null,
          newValue: field.value,
          previousIsNA: null,
          newIsNA: false,
          confidence: field.confidence,
          userId: null,
        });
      }
    }
    console.log(`[saveExtractedDataToDb] Completed for document ${documentId}`);
  }

  function formatFieldLabel(fieldName: string): string {
    return fieldName
      .replace(/([A-Z])/g, " $1")
      .replace(/_/g, " ")
      .replace(/^\s+/, "")
      .split(" ")
      .map(word => word.charAt(0).toUpperCase() + word.slice(1).toLowerCase())
      .join(" ");
  }

  function mapFieldType(azureType: string): string {
    switch (azureType?.toLowerCase()) {
      case "number":
      case "currency":
      case "integer":
        return "number";
      case "date":
        return "date";
      case "selectionmark":
      case "boolean":
        return "boolean";
      case "array":
        return "array";
      case "object":
        return "object";
      default:
        return "string";
    }
  }

  async function backfillMissingSpansFromJson(documentId: number, azureBlobPath: string | null) {
    try {
      if (!azureBlobPath) return;

      // Get all fields for this document
      const fields = await db.select().from(extractedFields)
        .where(eq(extractedFields.documentId, documentId));

      // Check if any fields have values but missing spans/sourceContent
      const fieldsNeedingBackfill = fields.filter(field => 
        field.value !== null && 
        (!field.spans || (field.spans as any[]).length === 0) &&
        !field.sourceContent
      );

      if (fieldsNeedingBackfill.length === 0) {
        return; // All fields have data, no need to re-fetch
      }

      console.log(`Backfilling spans for ${fieldsNeedingBackfill.length} fields in document ${documentId}`);

      // Derive JSON path from Azure blob path (same folder, look for .json file)
      const folderPath = azureBlobPath.substring(0, azureBlobPath.lastIndexOf('/') + 1);
      const jsonPath = folderPath + "extraction-results.json";

      const extractedData = await readJsonFromBlob(jsonPath);
      if (!extractedData) {
        console.log("No JSON extraction data found at:", jsonPath);
        return;
      }

      // Build a lookup map from JSON field data
      const jsonFieldMap = new Map<string, { spans?: Array<{offset: number; length: number}>; content?: string; boundingRegions?: Array<{pageNumber: number; polygon: number[]}> }>();
      
      for (const category of extractedData.categories) {
        for (const field of category.fields) {
          // Create lookup keys by field name (normalized)
          const normalizedName = field.name.toLowerCase().replace(/[_\s]/g, '');
          jsonFieldMap.set(normalizedName, {
            spans: field.spans,
            content: field.content,
            boundingRegions: field.boundingRegions,
          });
          // Also store with original name
          jsonFieldMap.set(field.name.toLowerCase(), {
            spans: field.spans,
            content: field.content,
            boundingRegions: field.boundingRegions,
          });
        }
      }

      // Update fields that need backfill
      for (const field of fieldsNeedingBackfill) {
        const normalizedName = field.name.toLowerCase().replace(/[_\s]/g, '');
        const jsonField = jsonFieldMap.get(normalizedName) || jsonFieldMap.get(field.name.toLowerCase());

        if (jsonField && (jsonField.spans?.length || jsonField.content || jsonField.boundingRegions?.length)) {
          const updateData: Record<string, unknown> = {};
          
          if (jsonField.spans && jsonField.spans.length > 0) {
            updateData.spans = jsonField.spans;
            updateData.originalSpans = jsonField.spans;
          }
          if (jsonField.content) {
            updateData.sourceContent = jsonField.content;
          }
          if (jsonField.boundingRegions && jsonField.boundingRegions.length > 0 && 
              (!field.boundingRegions || (field.boundingRegions as any[]).length === 0)) {
            updateData.boundingRegions = jsonField.boundingRegions;
            updateData.originalBoundingRegions = jsonField.boundingRegions;
          }

          if (Object.keys(updateData).length > 0) {
            await db.update(extractedFields)
              .set(updateData)
              .where(eq(extractedFields.id, field.id));
            console.log(`Updated field ${field.name} with spans/content from JSON`);
          }
        }
      }
    } catch (error) {
      console.error("Error backfilling spans from JSON:", error);
      // Don't throw - this is a non-critical enhancement
    }
  }

  app.patch("/api/documents/:id/review-status", isAuthenticated, async (req: any, res) => {
    try {
      const documentId = parseInt(req.params.id, 10);
      const userId = req.user?.claims?.sub;
      
      // Check document access
      if (userId && !(await canUserAccessDocument(userId, documentId))) {
        res.status(403).json({ error: "Access denied to this document" });
        return;
      }
      
      const { reviewCompleted } = req.body;

      const [document] = await db.select().from(documents).where(eq(documents.id, documentId));

      if (!document) {
        res.status(404).json({ error: "Document not found" });
        return;
      }

      if (reviewCompleted === true && document.extractionStatus !== "extracted") {
        res.status(400).json({ error: "Cannot publish document without extracted data" });
        return;
      }

      const updatedByName = await getUserDisplayName(req);
      const [updatedDocument] = await db.update(documents)
        .set({ reviewCompleted: reviewCompleted === true, updatedAt: getCurrentTimestamp(), updatedBy: updatedByName })
        .where(eq(documents.id, documentId))
        .returning();

      res.json(updatedDocument);
    } catch (error) {
      console.error("Error updating document review status:", error);
      res.status(500).json({ error: "Failed to update review status" });
    }
  });

  app.patch("/api/documents/:id/review-time", isAuthenticated, async (req: any, res) => {
    try {
      const documentId = parseInt(req.params.id, 10);
      const userId = req.user?.claims?.sub;
      
      // Check document access
      if (userId && !(await canUserAccessDocument(userId, documentId))) {
        res.status(403).json({ error: "Access denied to this document" });
        return;
      }
      
      const { secondsToAdd } = req.body;

      if (typeof secondsToAdd !== "number" || secondsToAdd < 0 || !Number.isInteger(secondsToAdd)) {
        res.status(400).json({ error: "secondsToAdd must be a non-negative integer" });
        return;
      }

      const [document] = await db.select().from(documents).where(eq(documents.id, documentId));

      if (!document) {
        res.status(404).json({ error: "Document not found" });
        return;
      }

      const updatedByName = await getUserDisplayName(req);
      const [updatedDocument] = await db.update(documents)
        .set({ 
          totalReviewTimeSeconds: sql`${documents.totalReviewTimeSeconds} + ${secondsToAdd}`,
          updatedAt: getCurrentTimestamp(),
          updatedBy: updatedByName
        })
        .where(eq(documents.id, documentId))
        .returning();

      res.json({ totalReviewTimeSeconds: updatedDocument.totalReviewTimeSeconds });
    } catch (error) {
      console.error("Error updating document review time:", error);
      res.status(500).json({ error: "Failed to update review time" });
    }
  });

  // Set or clear problematic status on a document
  app.patch("/api/documents/:id/problematic", isAuthenticated, async (req: any, res) => {
    try {
      const documentId = parseInt(req.params.id, 10);
      const userId = req.user?.claims?.sub;
      
      // Check document access
      if (userId && !(await canUserAccessDocument(userId, documentId))) {
        res.status(403).json({ error: "Access denied to this document" });
        return;
      }
      
      const { isProblematic, reasons } = req.body;
      
      if (typeof isProblematic !== "boolean") {
        res.status(400).json({ error: "isProblematic must be a boolean" });
        return;
      }
      
      if (reasons !== undefined && !Array.isArray(reasons)) {
        res.status(400).json({ error: "reasons must be an array of strings" });
        return;
      }
      
      const [document] = await db.select().from(documents).where(eq(documents.id, documentId));
      
      if (!document) {
        res.status(404).json({ error: "Document not found" });
        return;
      }
      
      const updatedByName = await getUserDisplayName(req);
      const [updatedDocument] = await db.update(documents)
        .set({
          isProblematic,
          problematicReasons: reasons || [],
          updatedAt: getCurrentTimestamp(),
          updatedBy: updatedByName,
        })
        .where(eq(documents.id, documentId))
        .returning();
      
      res.json({
        isProblematic: updatedDocument.isProblematic,
        problematicReasons: updatedDocument.problematicReasons,
      });
    } catch (error) {
      console.error("Error updating document problematic status:", error);
      res.status(500).json({ error: "Failed to update problematic status" });
    }
  });

  app.patch("/api/documents/:id/edit", isAuthenticated, async (req: any, res) => {
    try {
      const documentId = parseInt(req.params.id, 10);
      const userId = req.user?.claims?.sub;
      
      // Check document access
      if (userId && !(await canUserAccessDocument(userId, documentId))) {
        res.status(403).json({ error: "Access denied to this document" });
        return;
      }
      
      const { name, analyzerType } = req.body;

      const [existingDoc] = await db.select().from(documents).where(eq(documents.id, documentId));
      
      if (!existingDoc) {
        res.status(404).json({ error: "Document not found" });
        return;
      }

      const updateData: { name?: string; description?: string; analyzerType?: string | null } = {};

      if (name && typeof name === "string" && name.trim().length > 0) {
        const trimmedName = name.trim();
        updateData.name = trimmedName;
        updateData.description = `Lease document set: ${trimmedName}`;
      }

      if (analyzerType !== undefined) {
        // Analyzer type can only be changed if extraction hasn't succeeded yet
        // Allow changes for: no extraction attempted, or extraction failed
        const canChangeAnalyzer = !existingDoc.analyzerType || existingDoc.extractionStatus === "error";
        if (!canChangeAnalyzer) {
          res.status(400).json({ error: "Cannot change analyzer type after successful extraction" });
          return;
        }
        updateData.analyzerType = analyzerType || null;
      }

      if (Object.keys(updateData).length === 0) {
        res.status(400).json({ error: "No valid fields to update" });
        return;
      }

      const updatedByName = await getUserDisplayName(req);
      const [updatedDocument] = await db.update(documents)
        .set({ ...updateData, updatedAt: getCurrentTimestamp(), updatedBy: updatedByName })
        .where(eq(documents.id, documentId))
        .returning();

      res.json(updatedDocument);
    } catch (error) {
      console.error("Error updating document:", error);
      res.status(500).json({ error: "Failed to update document" });
    }
  });

  app.get("/api/documents/:id/pdf", isAuthenticated, async (req: any, res) => {
    try {
      const documentId = parseInt(req.params.id, 10);
      const userId = req.user?.claims?.sub;
      
      // Check document access
      if (userId && !(await canUserAccessDocument(userId, documentId))) {
        res.status(403).json({ error: "Access denied to this document" });
        return;
      }
      
      const [document] = await db.select().from(documents).where(eq(documents.id, documentId));
      
      if (!document) {
        res.status(404).json({ error: "Document not found" });
        return;
      }
      
      if (document.azureBlobPath) {
        const pdfBuffer = await getDocumentPdfBuffer(document.azureBlobPath);
        res.setHeader("Content-Type", "application/pdf");
        res.setHeader("Content-Disposition", `inline; filename="${document.name}.pdf"`);
        res.send(pdfBuffer);
        return;
      }
      
      if (!document.pdfPath) {
        res.status(404).json({ error: "PDF file not found" });
        return;
      }
      
      const pdfPath = path.resolve(process.cwd(), document.pdfPath);
      
      if (!fs.existsSync(pdfPath)) {
        res.status(404).json({ error: "PDF file not found on disk" });
        return;
      }
      
      res.setHeader("Content-Type", "application/pdf");
      res.setHeader("Content-Disposition", "inline; filename=document.pdf");
      
      const fileStream = fs.createReadStream(pdfPath);
      fileStream.pipe(res);
    } catch (error) {
      console.error("Error serving PDF:", error);
      res.status(500).json({ error: "Failed to serve PDF" });
    }
  });
  
  // Serve individual PDF file by file ID (for document tabs feature)
  app.get("/api/documents/:id/files/:fileId/pdf", isAuthenticated, async (req: any, res) => {
    try {
      const documentId = parseInt(req.params.id, 10);
      const fileId = parseInt(req.params.fileId, 10);
      const userId = req.user?.claims?.sub;
      
      console.log(`[Individual PDF] Request for document ${documentId}, file index ${fileId}`);
      
      // Check document access
      if (userId && !(await canUserAccessDocument(userId, documentId))) {
        console.log(`[Individual PDF] Access denied for user ${userId} to document ${documentId}`);
        res.status(403).json({ error: "Access denied to this document" });
        return;
      }
      
      // Get document to find its folder
      const [document] = await db.select().from(documents).where(eq(documents.id, documentId));
      if (!document) {
        console.log(`[Individual PDF] Document ${documentId} not found`);
        res.status(404).json({ error: "Document not found" });
        return;
      }
      
      // Get file metadata from database
      const fileRecords = await db.select().from(documentFiles)
        .where(eq(documentFiles.documentId, documentId));
      
      // Find the file record by ID (fileId is the database record ID)
      let targetFileRecord = fileRecords.find(f => f.id === fileId);
      
      // Fallback: if fileId is negative or not found, check for blobPath query param
      // This handles files that haven't been registered in the database yet
      if (!targetFileRecord && req.query.blobPath) {
        const blobPath = decodeURIComponent(req.query.blobPath as string);
        console.log(`[Individual PDF] Trying blobPath fallback: ${blobPath}`);
        targetFileRecord = fileRecords.find(f => f.blobPath === blobPath) || null;
        
        // If still not found, try fetching directly if the blobPath belongs to this document
        if (!targetFileRecord) {
          // Verify the blob path belongs to this document's folder
          const docUuid = document.blobPath?.split('/')[1] || document.blobPath?.split('/')[0];
          if (docUuid && blobPath.includes(docUuid)) {
            console.log(`[Individual PDF] Fetching unregistered file directly: ${blobPath}`);
            const exists = await blobExists(blobPath);
            if (exists) {
              const pdfBuffer = await getDocumentPdfBuffer(blobPath);
              const fileName = blobPath.split('/').pop() || 'document.pdf';
              console.log(`[Individual PDF] Successfully retrieved unregistered PDF, size: ${pdfBuffer.length} bytes`);
              res.setHeader("Content-Type", "application/pdf");
              res.setHeader("Content-Disposition", `inline; filename="${fileName}"`);
              res.send(pdfBuffer);
              return;
            }
          }
        }
      }
      
      if (!targetFileRecord) {
        console.log(`[Individual PDF] File with ID ${fileId} not found in ${fileRecords.length} files`);
        res.status(404).json({ error: "File not found" });
        return;
      }
      
      const targetFile = {
        path: targetFileRecord.blobPath,
        fileName: targetFileRecord.fileName,
        sortOrder: targetFileRecord.sortOrder
      };
      
      console.log(`[Individual PDF] Found file: ${targetFile.fileName}, blob path: ${targetFile.path}`);
      
      // Check if blob exists before attempting to download
      const exists = await blobExists(targetFile.path);
      if (!exists) {
        console.log(`[Individual PDF] Blob not found in Azure: ${targetFile.path}`);
        res.status(404).json({ error: "PDF file not found in storage" });
        return;
      }
      
      const pdfBuffer = await getDocumentPdfBuffer(targetFile.path);
      console.log(`[Individual PDF] Successfully retrieved PDF buffer, size: ${pdfBuffer.length} bytes`);
      res.setHeader("Content-Type", "application/pdf");
      res.setHeader("Content-Disposition", `inline; filename="${targetFile.fileName}"`);
      res.send(pdfBuffer);
    } catch (error) {
      console.error("Error serving individual PDF:", error);
      res.status(500).json({ error: "Failed to serve PDF" });
    }
  });
  
  app.get("/api/documents/:id/data", isAuthenticated, async (req: any, res) => {
    try {
      const documentId = parseInt(req.params.id, 10);
      const userId = req.user?.claims?.sub;
      
      // Check document access
      if (userId && !(await canUserAccessDocument(userId, documentId))) {
        res.status(403).json({ error: "Access denied to this document" });
        return;
      }
      
      const [document] = await db.select().from(documents).where(eq(documents.id, documentId));
      
      if (!document) {
        res.status(404).json({ error: "Document not found" });
        return;
      }
      
      const categories = await db.select().from(extractedCategories)
        .where(eq(extractedCategories.documentId, document.id));
      
      // Check if any fields are missing spans/sourceContent and re-fetch JSON if needed
      await backfillMissingSpansFromJson(document.id, document.azureBlobPath);
      
      // Fetch field schema definitions for this analyzer for description and order lookup
      const normalizedAnalyzerId = (document.analyzerType || "CRE_TEST_IA").toLowerCase();
      const schemaDefinitions = await db.select().from(fieldSchemaDefinitions)
        .where(eq(fieldSchemaDefinitions.analyzerId, normalizedAnalyzerId));
      
      // Check for custom field order for this analyzer
      const [customFieldOrder] = await db.select().from(analyzerCustomFieldOrder)
        .where(eq(analyzerCustomFieldOrder.analyzerId, normalizedAnalyzerId));
      
      // Create lookup maps for descriptions and order - normalize keys for matching
      // Use the same normalize function for both building and looking up keys
      const normalizeKey = (name: string) => name.toLowerCase().replace(/[\s_]/g, "");
      
      const fieldDescriptionMap = new Map<string, string>();
      const categoryDescriptionMap = new Map<string, string>();
      const fieldOrderMap = new Map<string, number>();
      const categoryOrderMap = new Map<string, number>();
      
      // If custom field order exists, use it; otherwise fall back to schema definitions
      if (customFieldOrder?.categoryOrder) {
        const categoryOrderData = customFieldOrder.categoryOrder as Array<{ categoryName: string; fields: string[] }>;
        categoryOrderData.forEach((cat, catIndex) => {
          const normalizedCategory = normalizeKey(cat.categoryName);
          categoryOrderMap.set(normalizedCategory, catIndex);
          cat.fields.forEach((fieldName, fieldIndex) => {
            const normalizedField = normalizeKey(fieldName);
            const key = `${normalizedCategory}.${normalizedField}`;
            fieldOrderMap.set(key, fieldIndex);
          });
        });
      } else {
        // Fall back to schema order from Azure definitions
        for (const def of schemaDefinitions) {
          const normalizedCategory = normalizeKey(def.categoryName);
          const normalizedField = normalizeKey(def.fieldName);
          const key = `${normalizedCategory}.${normalizedField}`;
          fieldOrderMap.set(key, def.fieldOrder);
          if (!categoryOrderMap.has(normalizedCategory)) {
            categoryOrderMap.set(normalizedCategory, def.categoryOrder);
          }
        }
      }
      
      // Always populate description maps from schema definitions
      for (const def of schemaDefinitions) {
        // Normalize category and field names for matching - use consistent normalization
        const normalizedCategory = normalizeKey(def.categoryName);
        const normalizedField = normalizeKey(def.fieldName);
        const key = `${normalizedCategory}.${normalizedField}`;
        
        if (def.fieldDescription) {
          fieldDescriptionMap.set(key, def.fieldDescription);
        }
        if (def.categoryDescription && !categoryDescriptionMap.has(normalizedCategory)) {
          categoryDescriptionMap.set(normalizedCategory, def.categoryDescription);
        }
      }
      
      const categoriesWithFields: ExtractedCategoryResponse[] = [];
      
      for (const category of categories) {
        const fields = await db.select().from(extractedFields)
          .where(eq(extractedFields.categoryId, category.id));
        
        const fieldResponses: ExtractedFieldResponse[] = fields.map(field => {
          const boundingRegions = field.boundingRegions as BoundingRegion[] || [];
          const originalBoundingRegions = field.originalBoundingRegions as BoundingRegion[] || [];
          const parsedValue = parseValue(field.value, field.valueType);
          const parsedOriginalValue = parseValue(field.originalValue, field.valueType);
          
          // Parse array index from legacy field names like "charge_0_amount" if not already set
          let effectiveArrayIndex = field.arrayIndex;
          let effectiveLabel = field.label;
          // Keep original field name for unique identification
          const effectiveName = field.name;
          
          if (effectiveArrayIndex === null || effectiveArrayIndex === undefined) {
            // Try to extract array index from field name pattern: prefix_N_suffix
            const indexMatch = field.name.match(/^([a-zA-Z]+)_(\d+)_(.+)$/);
            if (indexMatch) {
              const prefix = indexMatch[1]; // e.g., "charge"
              const index = parseInt(indexMatch[2], 10); // e.g., 0
              const suffix = indexMatch[3]; // e.g., "amount"
              
              effectiveArrayIndex = index;
              // Only update label for cleaner display - keep prefix for context
              effectiveLabel = formatFieldLabel(`${prefix}_${suffix}`);
            }
          }
          
          // Look up description from schema definitions
          // Handle field names like "assignmentAndSubletting_0_landlordApprovalPeriod" or "contact_1_address_city"
          // Extract the embedded category and field name for lookup
          let schemaDescription: string | undefined;
          
          // Helper function to normalize names consistently (lowercase, remove whitespace/underscores)
          const normalize = (name: string) => name.toLowerCase().replace(/[\s_]/g, "");
          
          // First try direct lookup by category.field
          const normalizedCategoryName = normalize(category.name);
          const normalizedFieldName = normalize(field.name);
          const directKey = `${normalizedCategoryName}.${normalizedFieldName}`;
          schemaDescription = fieldDescriptionMap.get(directKey);
          
          // If not found, try parsing embedded category pattern: embeddedCategory_index_actualField
          if (!schemaDescription) {
            const embeddedMatch = field.name.match(/^([a-zA-Z]+)_\d+_(.+)$/);
            if (embeddedMatch) {
              const embeddedCategory = normalize(embeddedMatch[1]);
              const actualField = normalize(embeddedMatch[2]);
              const embeddedKey = `${embeddedCategory}.${actualField}`;
              schemaDescription = fieldDescriptionMap.get(embeddedKey);
            }
          }
          
          // If still not found, try just the field name across all categories
          if (!schemaDescription) {
            fieldDescriptionMap.forEach((desc, key) => {
              if (!schemaDescription) {
                const keyField = key.split('.')[1];
                if (keyField === normalizedFieldName) {
                  schemaDescription = desc;
                }
              }
            });
          }
          
          // Look up field schema order using same pattern as description lookup
          let schemaOrder = fieldOrderMap.get(directKey);
          if (schemaOrder === undefined) {
            // Try embedded pattern
            const embeddedMatch = field.name.match(/^([a-zA-Z]+)_\d+_(.+)$/);
            if (embeddedMatch) {
              const embeddedCategory = normalize(embeddedMatch[1]);
              const actualField = normalize(embeddedMatch[2]);
              const embeddedKey = `${embeddedCategory}.${actualField}`;
              schemaOrder = fieldOrderMap.get(embeddedKey);
            }
          }
          // Fallback: try just the field name across all categories
          if (schemaOrder === undefined) {
            fieldOrderMap.forEach((order, key) => {
              if (schemaOrder === undefined) {
                const keyField = key.split('.')[1];
                if (keyField === normalizedFieldName) {
                  schemaOrder = order;
                }
              }
            });
          }
          
          return {
            id: field.id,
            name: effectiveName,
            label: effectiveLabel,
            description: field.description || schemaDescription || undefined,
            fieldType: field.fieldType as ExtractedFieldResponse["fieldType"],
            fieldMethod: (field.fieldMethod as "extract" | "classify") || "extract",
            enumValues: (field.enumValues as string[]) || undefined,
            category: field.category,
            arrayIndex: effectiveArrayIndex,
            boundingRegions,  // Include at top level for highlighting
            schemaOrder: schemaOrder ?? 999,  // Default to 999 if not found in schema
            value: {
              type: field.valueType,
              value: parsedValue,
              confidence: field.confidence || undefined,
              boundingRegions,
            },
            source: {
              boundingRegions,
              content: field.sourceContent || undefined,
              confidence: field.confidence || undefined,
            },
            userModified: field.userModified,
            confirmed: field.confirmed,
            isNA: field.isNA,
            originalValue: field.originalValue !== null ? {
              type: field.valueType,
              value: parsedOriginalValue,
              confidence: field.originalConfidence || undefined,
              boundingRegions: originalBoundingRegions,
            } : null,
          };
        });

        // Sort fields by arrayIndex first, then by schemaOrder, then alphabetically
        fieldResponses.sort((a, b) => {
          const aIdx = a.arrayIndex ?? -1;
          const bIdx = b.arrayIndex ?? -1;
          if (aIdx !== bIdx) return aIdx - bIdx;
          // Within same arrayIndex, sort by schemaOrder
          const aOrder = a.schemaOrder ?? 999;
          const bOrder = b.schemaOrder ?? 999;
          if (aOrder !== bOrder) return aOrder - bOrder;
          return a.name.localeCompare(b.name);
        });
        
        // Derive isArray from field array indices if not set on category
        const hasArrayFields = fieldResponses.some(f => f.arrayIndex !== null && f.arrayIndex !== undefined && f.arrayIndex >= 0);
        
        // Look up category description and order from schema definitions
        const normalizedCatName = category.name.toLowerCase().replace(/\s+/g, "").replace(/_/g, "");
        const schemaCategoryDescription = categoryDescriptionMap.get(normalizedCatName);
        const schemaCategoryOrder = categoryOrderMap.get(normalizedCatName) ?? 999;
        
        categoriesWithFields.push({
          id: category.id,
          name: category.name,
          label: category.label,
          description: category.description || schemaCategoryDescription || undefined,
          isArray: category.isArray || hasArrayFields,
          schemaOrder: schemaCategoryOrder,
          fields: fieldResponses,
        });
      }
      
      // Sort categories by schema order (from analyzer definition), then alphabetically as fallback
      categoriesWithFields.sort((a, b) => {
        const aOrder = (a as any).schemaOrder ?? 999;
        const bOrder = (b as any).schemaOrder ?? 999;
        if (aOrder !== bOrder) return aOrder - bOrder;
        return a.label.localeCompare(b.label);
      });
      
      // Fetch document files for tabs UI
      const files = await db.select().from(documentFiles)
        .where(eq(documentFiles.documentId, document.id))
        .orderBy(documentFiles.sortOrder);
      
      // Build document data response including review time for timer display
      const documentData: DocumentData = {
        id: document.id,
        name: document.name,
        description: document.description || "Commercial Lease Document Analysis",
        analyzerType: document.analyzerType,
        reviewCompleted: document.reviewCompleted,
        categories: categoriesWithFields,
        rawData: {},
        totalReviewTimeSeconds: document.totalReviewTimeSeconds || 0,
        projectId: document.projectId,
        files: files.map(f => ({
          id: f.id,
          fileName: f.fileName,
          blobPath: f.blobPath,
          pageCount: f.pageCount,
          sortOrder: f.sortOrder,
        })),
        filePageMapping: (document.filePageMapping as any) || undefined,
        isProblematic: document.isProblematic,
        problematicReasons: (document.problematicReasons as string[]) || [],
      };
      
      res.json(documentData);
    } catch (error) {
      console.error("Error fetching document data:", error);
      res.status(500).json({ error: "Failed to fetch document data" });
    }
  });

  app.get("/api/documents/:id/download", isAuthenticated, async (req: any, res) => {
    try {
      const documentId = parseInt(req.params.id, 10);
      const userId = req.user?.claims?.sub;
      
      // Check document access
      if (userId && !(await canUserAccessDocument(userId, documentId))) {
        res.status(403).json({ error: "Access denied to this document" });
        return;
      }
      
      const [document] = await db.select().from(documents).where(eq(documents.id, documentId));
      
      if (!document) {
        res.status(404).json({ error: "Document not found" });
        return;
      }

      if (document.extractionStatus !== "extracted") {
        res.status(400).json({ error: "Document has not been extracted yet" });
        return;
      }
      
      // Fetch custom enum labels for this analyzer type
      let enumLabelMap: Map<string, Map<string, string>> = new Map();
      if (document.analyzerType) {
        const enumLabelsRecords = await db.select().from(analyzerFieldEnumLabels)
          .where(eq(analyzerFieldEnumLabels.analyzerId, document.analyzerType));
        
        for (const record of enumLabelsRecords) {
          const normalizedCategory = record.categoryName.toLowerCase().replace(/[\s_]/g, "");
          const normalizedField = record.fieldName.toLowerCase().replace(/[\s_]/g, "");
          const key = `${normalizedCategory}.${normalizedField}`;
          
          if (!enumLabelMap.has(key)) {
            enumLabelMap.set(key, new Map());
          }
          if (record.enumLabels) {
            for (const mapping of record.enumLabels) {
              enumLabelMap.get(key)!.set(mapping.value, mapping.label);
            }
          }
        }
      }
      
      // Helper to apply custom enum label for classify fields
      const applyEnumLabel = (field: any, categoryName: string): unknown => {
        if (field.fieldMethod === "classify" && field.value && typeof field.value === "string") {
          const normalizedCategory = categoryName.toLowerCase().replace(/[\s_]/g, "");
          const normalizedField = field.name.toLowerCase().replace(/[\s_]/g, "");
          let lookupKey = `${normalizedCategory}.${normalizedField}`;
          
          let valueToLabelMap = enumLabelMap.get(lookupKey);
          
          // Try embedded pattern for array fields (e.g., "charge_0_type" -> "charge.type", "charge_detail_0_type" -> "chargedetail.type")
          if (!valueToLabelMap) {
            // Match pattern: anything_NUMBER_anything (where NUMBER is 1+ digits)
            const embeddedMatch = field.name.match(/^(.+)_(\d+)_(.+)$/);
            if (embeddedMatch) {
              // Category is everything before the array index, normalized (no spaces/underscores)
              const embeddedCategory = embeddedMatch[1].toLowerCase().replace(/[\s_]/g, "");
              const actualField = embeddedMatch[3].toLowerCase().replace(/[\s_]/g, "");
              lookupKey = `${embeddedCategory}.${actualField}`;
              valueToLabelMap = enumLabelMap.get(lookupKey);
            }
          }
          
          if (valueToLabelMap) {
            return valueToLabelMap.get(field.value) || field.value;
          }
        }
        return parseValue(field.value, field.valueType);
      };
      
      const categories = await db.select().from(extractedCategories)
        .where(eq(extractedCategories.documentId, document.id));
      
      const exportCategories: Array<{
        name: string;
        label: string;
        description: string | null;
        isArray: boolean;
        fields: Array<{
          name: string;
          label: string;
          description: string | null;
          fieldType: string;
          value: unknown;
          valueType: string;
          confidence: number | null;
          boundingRegions: unknown;
          sourceContent: string | null;
          userModified: boolean;
          confirmed: boolean;
          isNA: boolean;
          arrayIndex: number | null;
          originalValue: string | null;
          originalBoundingRegions: unknown;
        }>;
      }> = [];
      
      for (const category of categories) {
        const fields = await db.select().from(extractedFields)
          .where(eq(extractedFields.categoryId, category.id));
        
        const categoryExport = {
          name: category.name,
          label: category.label,
          description: category.description,
          isArray: category.isArray,
          fields: fields.map(field => ({
            name: field.name,
            label: field.label,
            description: field.description,
            fieldType: field.fieldType,
            value: field.isNA ? "N/A" : applyEnumLabel(field, category.name),
            valueType: field.valueType,
            confidence: field.confidence,
            boundingRegions: field.boundingRegions,
            sourceContent: field.sourceContent,
            userModified: field.userModified,
            confirmed: field.confirmed,
            isNA: field.isNA,
            arrayIndex: field.arrayIndex,
            originalValue: field.originalValue,
            originalBoundingRegions: field.originalBoundingRegions,
          })),
        };
        
        exportCategories.push(categoryExport);
      }
      
      const exportData = {
        documentId: document.id,
        name: document.name,
        description: document.description,
        analyzerType: document.analyzerType,
        reviewCompleted: document.reviewCompleted,
        isProblematic: document.isProblematic ?? false,
        problematicReasons: (document.problematicReasons as string[]) ?? [],
        exportedAt: new Date().toISOString(),
        categories: exportCategories,
      };
      
      const filename = `${document.name.replace(/[^a-zA-Z0-9]/g, '_')}_extracted_data.json`;
      const jsonString = JSON.stringify(exportData, null, 2);
      
      res.setHeader('Content-Type', 'application/json; charset=utf-8');
      res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
      res.status(200).send(jsonString);
    } catch (error) {
      console.error("Error downloading document data:", error);
      res.status(500).json({ error: "Failed to download document data" });
    }
  });

  // Export audit log for a document
  app.get("/api/documents/:id/audit-log", isAuthenticated, async (req: any, res) => {
    try {
      const documentId = parseInt(req.params.id, 10);
      const userId = req.user?.claims?.sub;
      
      // Check document access
      if (userId && !(await canUserAccessDocument(userId, documentId))) {
        res.status(403).json({ error: "Access denied to this document" });
        return;
      }
      
      const format = req.query.format as string || 'json';
      
      const [document] = await db.select().from(documents)
        .where(eq(documents.id, documentId));
      
      if (!document) {
        res.status(404).json({ error: "Document not found" });
        return;
      }
      
      // Get audit log entries for this document
      const auditLogs = await db.select().from(fieldAuditLog)
        .where(eq(fieldAuditLog.documentId, documentId))
        .orderBy(fieldAuditLog.timestamp);
      
      if (format === 'csv') {
        // Generate CSV
        const headers = [
          'Timestamp',
          'Field Name',
          'Field Label',
          'Category',
          'Array Index',
          'Action',
          'Source',
          'Previous Value',
          'New Value',
          'Previous N/A',
          'New N/A',
          'Confidence'
        ];
        
        const rows = auditLogs.map(log => [
          log.timestamp,
          log.fieldName,
          log.fieldLabel,
          log.categoryName,
          log.arrayIndex ?? '',
          log.action,
          log.source,
          log.previousValue ?? '',
          log.newValue ?? '',
          log.previousIsNA != null ? String(log.previousIsNA) : '',
          log.newIsNA != null ? String(log.newIsNA) : '',
          log.confidence ?? ''
        ]);
        
        // Always quote all values for proper CSV encoding
        const escapeCSV = (value: unknown): string => {
          const str = String(value ?? '');
          // Always quote to handle any special characters (commas, quotes, newlines, colons in timestamps)
          return `"${str.replace(/"/g, '""')}"`;
        };
        
        const csvContent = [
          headers.map(h => escapeCSV(h)).join(','),
          ...rows.map(row => row.map(escapeCSV).join(','))
        ].join('\n');
        
        const filename = `${document.name.replace(/[^a-zA-Z0-9]/g, '_')}_audit_log.csv`;
        res.setHeader('Content-Type', 'text/csv; charset=utf-8');
        res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
        res.status(200).send(csvContent);
      } else {
        // Generate JSON
        const exportData = {
          documentId: document.id,
          documentName: document.name,
          analyzerType: document.analyzerType,
          exportedAt: new Date().toISOString(),
          auditEntries: auditLogs.map(log => ({
            timestamp: log.timestamp,
            fieldName: log.fieldName,
            fieldLabel: log.fieldLabel,
            categoryName: log.categoryName,
            arrayIndex: log.arrayIndex,
            action: log.action,
            source: log.source,
            previousValue: log.previousValue,
            newValue: log.newValue,
            previousIsNA: log.previousIsNA,
            newIsNA: log.newIsNA,
            confidence: log.confidence,
          })),
        };
        
        const filename = `${document.name.replace(/[^a-zA-Z0-9]/g, '_')}_audit_log.json`;
        res.setHeader('Content-Type', 'application/json; charset=utf-8');
        res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
        res.status(200).send(JSON.stringify(exportData, null, 2));
      }
    } catch (error) {
      console.error("Error exporting audit log:", error);
      res.status(500).json({ error: "Failed to export audit log" });
    }
  });

  app.get("/api/documents/:id/layout", isAuthenticated, async (req: any, res) => {
    try {
      const documentId = parseInt(req.params.id, 10);
      const userId = req.user?.claims?.sub;
      
      // Check document access
      if (userId && !(await canUserAccessDocument(userId, documentId))) {
        res.status(403).json({ error: "Access denied to this document" });
        return;
      }
      
      const [document] = await db.select().from(documents)
        .where(eq(documents.id, documentId));

      if (!document) {
        res.status(404).json({ error: "Document not found" });
        return;
      }

      if (!document.azureFolderName) {
        res.status(400).json({ error: "Document has no extraction data" });
        return;
      }

      const jsonPath = `${document.azureFolderName}/extraction-results.json`;
      const extractedData = await readJsonFromBlob(jsonPath);

      if (!extractedData) {
        res.status(404).json({ error: "Extraction data not found" });
        return;
      }

      // Extract sections and paragraphs from contents[0]
      const layoutData = {
        sections: [] as Array<{
          span: { offset: number; length: number };
          elements: string[];
        }>,
        paragraphs: [] as Array<{
          content: string;
          source: string;
          span: { offset: number; length: number };
        }>,
        pageCount: extractedData.pageCount || 0,
      };

      // Check if rawData contains the original response with contents array
      const rawData = extractedData.rawData as any;
      if (rawData && rawData.contents && Array.isArray(rawData.contents) && rawData.contents.length > 0) {
        const firstContent = rawData.contents[0];

        // Extract sections if available
        if (firstContent.sections && Array.isArray(firstContent.sections)) {
          layoutData.sections = firstContent.sections.map((section: any) => ({
            span: {
              offset: section.span?.offset ?? 0,
              length: section.span?.length ?? 0,
            },
            elements: section.elements ?? [],
          }));
        }

        // Extract paragraphs if available
        if (firstContent.paragraphs && Array.isArray(firstContent.paragraphs)) {
          layoutData.paragraphs = firstContent.paragraphs.map((paragraph: any) => ({
            content: paragraph.content ?? "",
            source: paragraph.source ?? "",
            span: {
              offset: paragraph.span?.offset ?? 0,
              length: paragraph.span?.length ?? 0,
            },
          }));
        }
      }

      res.json(layoutData);
    } catch (error) {
      console.error("Error fetching layout data:", error);
      res.status(500).json({ error: "Failed to fetch layout data" });
    }
  });

  app.patch("/api/fields/:id", async (req, res) => {
    try {
      const fieldId = parseInt(req.params.id, 10);
      const { value, boundingRegions, sourceContent } = req.body;

      console.log("PATCH /api/fields/:id - Input:", JSON.stringify({ fieldId, value, boundingRegions: boundingRegions?.length, sourceContent }));

      const [field] = await db.select().from(extractedFields)
        .where(eq(extractedFields.id, fieldId));

      if (!field) {
        res.status(404).json({ error: "Field not found" });
        return;
      }

      // Block modifications on published documents
      if (await isDocumentPublished(field.documentId)) {
        res.status(403).json({ error: "Cannot modify fields in a published document" });
        return;
      }

      const updateData: Record<string, unknown> = {};

      // Determine the original value (before any human edits)
      const originalValue = field.userModified ? field.originalValue : field.value;
      
      // Store original values if this is the first modification
      if (!field.userModified) {
        updateData.originalValue = field.value;
        updateData.originalBoundingRegions = field.boundingRegions;
        updateData.originalConfidence = field.confidence;
      }

      let finalValue: string | undefined;
      if (value !== undefined) {
        let typedValue = value;
        if (field.valueType === "number" && typeof value === "string") {
          const parsed = parseFloat(value);
          if (!isNaN(parsed)) {
            typedValue = String(parsed);
          }
        } else if (field.valueType === "boolean" && typeof value === "string") {
          typedValue = value.toLowerCase() === "true" || value.toLowerCase() === "yes" ? "true" : "false";
        } else if (field.valueType === "date" && typeof value === "string") {
          // Try to parse various date formats into ISO format (YYYY-MM-DD)
          const dateValue = value.trim();
          // Check if already in ISO format
          if (/^\d{4}-\d{2}-\d{2}$/.test(dateValue)) {
            typedValue = dateValue;
          } else {
            // Try parsing various common date formats
            const parsedDate = new Date(dateValue);
            if (!isNaN(parsedDate.getTime())) {
              // Convert to ISO date string (YYYY-MM-DD)
              typedValue = parsedDate.toISOString().split('T')[0];
            } else {
              // If parsing fails, try some common formats manually
              // Format: DD/MM/YYYY or DD-MM-YYYY
              const dmyMatch = dateValue.match(/^(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{4})$/);
              if (dmyMatch) {
                const [, day, month, year] = dmyMatch;
                typedValue = `${year}-${month.padStart(2, '0')}-${day.padStart(2, '0')}`;
              } else {
                // Keep original value if we can't parse it
                typedValue = dateValue;
              }
            }
          }
        }
        finalValue = typeof typedValue === "string" ? typedValue : String(typedValue);
        updateData.value = finalValue;
      }

      if (boundingRegions !== undefined) {
        updateData.boundingRegions = boundingRegions;
      }

      if (sourceContent !== undefined) {
        updateData.sourceContent = sourceContent;
      }

      // Determine if the field should be marked as modified
      // Compare new value to original value - normalize empty strings and null/undefined
      const newValueForComparison = (finalValue ?? field.value) || '';
      const originalValueForComparison = originalValue || '';
      const isActuallyModified = newValueForComparison !== originalValueForComparison;
      
      updateData.userModified = isActuallyModified;

      const [updatedField] = await db.update(extractedFields)
        .set(updateData)
        .where(eq(extractedFields.id, fieldId))
        .returning();

      // Log the audit entry for field update using post-update values
      const categoryName = await getCategoryNameForField(fieldId);
      await createAuditLogEntry({
        documentId: updatedField.documentId,
        fieldId: updatedField.id,
        fieldName: updatedField.name,
        fieldLabel: updatedField.label,
        categoryName,
        arrayIndex: updatedField.arrayIndex,
        action: 'updated',
        source: 'human_edit',
        previousValue: field.value,
        newValue: updatedField.value,
        confidence: updatedField.confidence,
      });

      res.json(updatedField);
    } catch (error) {
      console.error("Error updating field:", error);
      res.status(500).json({ error: "Failed to update field" });
    }
  });

  app.patch("/api/fields/:id/confirm", async (req, res) => {
    try {
      const fieldId = parseInt(req.params.id, 10);
      const { confirmed } = req.body;

      const [field] = await db.select().from(extractedFields)
        .where(eq(extractedFields.id, fieldId));

      if (!field) {
        res.status(404).json({ error: "Field not found" });
        return;
      }

      // Block modifications on published documents
      if (await isDocumentPublished(field.documentId)) {
        res.status(403).json({ error: "Cannot modify fields in a published document" });
        return;
      }

      const [updatedField] = await db.update(extractedFields)
        .set({ confirmed: confirmed === true })
        .where(eq(extractedFields.id, fieldId))
        .returning();

      // Log the audit entry for field confirmation using post-update values
      const categoryName = await getCategoryNameForField(fieldId);
      await createAuditLogEntry({
        documentId: updatedField.documentId,
        fieldId: updatedField.id,
        fieldName: updatedField.name,
        fieldLabel: updatedField.label,
        categoryName,
        arrayIndex: updatedField.arrayIndex,
        action: updatedField.confirmed ? 'confirmed' : 'unconfirmed',
        source: 'human_confirm',
        previousValue: field.value,
        newValue: updatedField.value,
        confidence: updatedField.confidence,
      });

      res.json(updatedField);
    } catch (error) {
      console.error("Error toggling field confirmation:", error);
      res.status(500).json({ error: "Failed to toggle field confirmation" });
    }
  });

  app.patch("/api/fields/:id/na", async (req, res) => {
    try {
      const fieldId = parseInt(req.params.id, 10);
      const { isNA } = req.body;

      const [field] = await db.select().from(extractedFields)
        .where(eq(extractedFields.id, fieldId));

      if (!field) {
        res.status(404).json({ error: "Field not found" });
        return;
      }

      // Block modifications on published documents
      if (await isDocumentPublished(field.documentId)) {
        res.status(403).json({ error: "Cannot modify fields in a published document" });
        return;
      }

      // When marking as N/A, clear the bounding regions (link) as well
      const updateData: any = { isNA: isNA === true };
      if (isNA === true) {
        updateData.boundingRegions = [];
      }
      
      const [updatedField] = await db.update(extractedFields)
        .set(updateData)
        .where(eq(extractedFields.id, fieldId))
        .returning();

      // Log the audit entry for N/A toggle using post-update values
      const categoryName = await getCategoryNameForField(fieldId);
      await createAuditLogEntry({
        documentId: updatedField.documentId,
        fieldId: updatedField.id,
        fieldName: updatedField.name,
        fieldLabel: updatedField.label,
        categoryName,
        arrayIndex: updatedField.arrayIndex,
        action: updatedField.isNA ? 'marked_na' : 'unmarked_na',
        source: 'human_edit',
        previousValue: field.value,
        newValue: updatedField.value,
        previousIsNA: field.isNA,
        newIsNA: updatedField.isNA,
        confidence: updatedField.confidence,
      });

      res.json(updatedField);
    } catch (error) {
      console.error("Error toggling field N/A status:", error);
      res.status(500).json({ error: "Failed to toggle field N/A status" });
    }
  });

  /**
   * POST /api/documents/:id/bulk-confirm - Bulk confirm visible fields
   * Confirms all fields matching the provided field IDs
   */
  app.post("/api/documents/:id/bulk-confirm", isAuthenticated, async (req: any, res) => {
    try {
      const documentId = parseInt(req.params.id, 10);
      const userId = req.user?.claims?.sub;
      const { fieldIds } = req.body;

      if (!Array.isArray(fieldIds) || fieldIds.length === 0) {
        res.status(400).json({ error: "fieldIds must be a non-empty array" });
        return;
      }

      // Check document access
      if (userId && !(await canUserAccessDocument(userId, documentId))) {
        res.status(403).json({ error: "Access denied" });
        return;
      }

      // Block modifications on published documents
      if (await isDocumentPublished(documentId)) {
        res.status(403).json({ error: "Cannot modify fields in a published document" });
        return;
      }

      // Update all specified fields that belong to this document and are not already confirmed
      const updatedFields = await db.update(extractedFields)
        .set({ confirmed: true })
        .where(
          and(
            eq(extractedFields.documentId, documentId),
            inArray(extractedFields.id, fieldIds),
            eq(extractedFields.confirmed, false)
          )
        )
        .returning();

      // Log audit entries for each confirmed field
      for (const field of updatedFields) {
        const categoryName = await getCategoryNameForField(field.id);
        await createAuditLogEntry({
          documentId: field.documentId,
          fieldId: field.id,
          fieldName: field.name,
          fieldLabel: field.label,
          categoryName,
          arrayIndex: field.arrayIndex,
          action: 'confirmed',
          source: 'human_confirm',
          previousValue: field.value,
          newValue: field.value,
          confidence: field.confidence,
        });
      }

      res.json({ 
        success: true, 
        confirmedCount: updatedFields.length,
        message: `Confirmed ${updatedFields.length} fields`
      });
    } catch (error) {
      console.error("Error bulk confirming fields:", error);
      res.status(500).json({ error: "Failed to bulk confirm fields" });
    }
  });

  /**
   * POST /api/documents/:id/bulk-na-empty - Mark empty fields as N/A
   * Marks all empty fields (null/empty value) in the document as N/A
   */
  app.post("/api/documents/:id/bulk-na-empty", isAuthenticated, async (req: any, res) => {
    try {
      const documentId = parseInt(req.params.id, 10);
      const userId = req.user?.claims?.sub;

      // Check document access
      if (userId && !(await canUserAccessDocument(userId, documentId))) {
        res.status(403).json({ error: "Access denied" });
        return;
      }

      // Block modifications on published documents
      if (await isDocumentPublished(documentId)) {
        res.status(403).json({ error: "Cannot modify fields in a published document" });
        return;
      }

      // Find all fields that are empty (null or empty string) and not already N/A
      const emptyFields = await db.select()
        .from(extractedFields)
        .where(
          and(
            eq(extractedFields.documentId, documentId),
            eq(extractedFields.isNA, false),
            or(
              isNull(extractedFields.value),
              eq(extractedFields.value, "")
            )
          )
        );

      if (emptyFields.length === 0) {
        res.json({ success: true, markedCount: 0, message: "No empty fields to mark as N/A" });
        return;
      }

      const fieldIds = emptyFields.map(f => f.id);

      // Update all empty fields to N/A
      const updatedFields = await db.update(extractedFields)
        .set({ isNA: true })
        .where(inArray(extractedFields.id, fieldIds))
        .returning();

      // Log audit entries for each marked field
      for (const field of updatedFields) {
        const categoryName = await getCategoryNameForField(field.id);
        await createAuditLogEntry({
          documentId: field.documentId,
          fieldId: field.id,
          fieldName: field.name,
          fieldLabel: field.label,
          categoryName,
          arrayIndex: field.arrayIndex,
          action: 'marked_na',
          source: 'human_edit',
          previousValue: field.value,
          newValue: field.value,
          previousIsNA: false,
          newIsNA: true,
          confidence: field.confidence,
        });
      }

      res.json({ 
        success: true, 
        markedCount: updatedFields.length,
        message: `Marked ${updatedFields.length} empty fields as N/A`
      });
    } catch (error) {
      console.error("Error bulk marking empty fields as N/A:", error);
      res.status(500).json({ error: "Failed to mark empty fields as N/A" });
    }
  });

  app.delete("/api/fields/:id/user-modification", async (req, res) => {
    try {
      const fieldId = parseInt(req.params.id, 10);

      const [field] = await db.select().from(extractedFields)
        .where(eq(extractedFields.id, fieldId));

      if (!field) {
        res.status(404).json({ error: "Field not found" });
        return;
      }

      // Block modifications on published documents
      if (await isDocumentPublished(field.documentId)) {
        res.status(403).json({ error: "Cannot modify fields in a published document" });
        return;
      }

      const [updatedField] = await db.update(extractedFields)
        .set({
          value: field.originalValue,
          boundingRegions: field.originalBoundingRegions,
          confidence: field.originalConfidence,
          userModified: false,
          sourceContent: field.originalValue,
        })
        .where(eq(extractedFields.id, fieldId))
        .returning();

      // Log the audit entry for revert using post-update values
      const categoryName = await getCategoryNameForField(fieldId);
      await createAuditLogEntry({
        documentId: updatedField.documentId,
        fieldId: updatedField.id,
        fieldName: updatedField.name,
        fieldLabel: updatedField.label,
        categoryName,
        arrayIndex: updatedField.arrayIndex,
        action: 'reverted',
        source: 'human_edit',
        previousValue: field.value,
        newValue: updatedField.value,
        confidence: updatedField.confidence,
      });

      res.json(updatedField);
    } catch (error) {
      console.error("Error clearing user modification:", error);
      res.status(500).json({ error: "Failed to clear user modification" });
    }
  });

  app.post("/api/categories/:id/add-instance", async (req, res) => {
    try {
      const categoryId = parseInt(req.params.id, 10);

      const [category] = await db.select().from(extractedCategories)
        .where(eq(extractedCategories.id, categoryId));

      if (!category) {
        res.status(404).json({ error: "Category not found" });
        return;
      }

      // Block modifications on published documents
      if (await isDocumentPublished(category.documentId)) {
        res.status(403).json({ error: "Cannot modify a published document" });
        return;
      }

      if (!category.isArray) {
        res.status(400).json({ error: "Category is not an array type" });
        return;
      }

      // Get document to find analyzer type
      const [document] = await db.select().from(documents)
        .where(eq(documents.id, category.documentId));
      
      if (!document) {
        res.status(404).json({ error: "Document not found" });
        return;
      }

      const existingFields = await db.select().from(extractedFields)
        .where(eq(extractedFields.categoryId, categoryId));

      const maxIndex = existingFields.reduce((max, field) => {
        return Math.max(max, field.arrayIndex ?? -1);
      }, -1);

      const newIndex = maxIndex + 1;

      // Use case-insensitive lookup filtered by analyzer ID
      const normalizedAnalyzerId = (document.analyzerType || "CRE_TEST_IA").toLowerCase();
      const analyzerSchemaFields = await db.select().from(fieldSchemaDefinitions)
        .where(eq(fieldSchemaDefinitions.analyzerId, normalizedAnalyzerId));
      const normalizedCategoryName = category.name.toLowerCase().replace(/[\s_]/g, "");
      const schemaFields = analyzerSchemaFields.filter(
        s => s.categoryName.toLowerCase().replace(/[\s_]/g, "") === normalizedCategoryName
      );

      if (schemaFields.length === 0) {
        console.error(`No schema fields found for category: ${category.name} (normalized: ${normalizedCategoryName})`);
        res.status(400).json({ error: `No schema fields defined for category: ${category.name}` });
        return;
      }

      const insertedFields = [];

      for (const schemaDef of schemaFields) {
        const fullFieldName = `${category.name}_${newIndex}_${schemaDef.fieldName}`;

        const [insertedField] = await db.insert(extractedFields).values({
          categoryId: category.id,
          documentId: category.documentId,
          name: fullFieldName,
          label: schemaDef.fieldLabel,
          description: schemaDef.fieldDescription,
          fieldType: schemaDef.fieldType,
          fieldMethod: schemaDef.fieldMethod,
          enumValues: schemaDef.fieldEnumValues as string[] | null,
          category: category.name,
          arrayIndex: newIndex,
          value: null,
          valueType: schemaDef.fieldType,
          confidence: null,
          boundingRegions: [],
          spans: [],
          sourceContent: null,
          userModified: false,
          originalValue: null,
          originalBoundingRegions: [],
          originalSpans: [],
          originalConfidence: null,
        }).returning();

        insertedFields.push(insertedField);
      }

      res.json({
        arrayIndex: newIndex,
        fields: insertedFields,
      });
    } catch (error) {
      console.error("Error adding array instance:", error);
      res.status(500).json({ error: "Failed to add array instance" });
    }
  });

  app.delete("/api/categories/:id/instance/:index", async (req, res) => {
    try {
      const categoryId = parseInt(req.params.id, 10);
      const arrayIndex = parseInt(req.params.index, 10);

      const [category] = await db.select().from(extractedCategories)
        .where(eq(extractedCategories.id, categoryId));

      if (!category) {
        res.status(404).json({ error: "Category not found" });
        return;
      }

      // Block modifications on published documents
      if (await isDocumentPublished(category.documentId)) {
        res.status(403).json({ error: "Cannot modify a published document" });
        return;
      }

      if (!category.isArray) {
        res.status(400).json({ error: "Category is not an array type" });
        return;
      }

      // Get fields being deleted for audit logging
      const fieldsToDelete = await db.select().from(extractedFields)
        .where(and(
          eq(extractedFields.categoryId, categoryId),
          eq(extractedFields.arrayIndex, arrayIndex)
        ));

      const fieldIdsToDelete = fieldsToDelete.map(f => f.id);

      // Delete existing audit log entries for these fields first (foreign key constraint)
      if (fieldIdsToDelete.length > 0) {
        await db.delete(fieldAuditLog)
          .where(inArray(fieldAuditLog.fieldId, fieldIdsToDelete));
      }

      // Create audit log entries for each deleted field (with null fieldId since field will be gone)
      for (const field of fieldsToDelete) {
        await db.insert(fieldAuditLog).values({
          documentId: category.documentId,
          fieldId: null, // Field is being deleted, so we can't reference it
          fieldName: field.name,
          fieldLabel: field.label,
          categoryName: category.name,
          arrayIndex: field.arrayIndex,
          action: 'deleted',
          source: 'human_edit',
          previousValue: field.value,
          newValue: null,
          previousIsNA: field.isNA || false,
          newIsNA: null,
          timestamp: getCurrentTimestamp(),
        });
      }

      // Delete the fields
      await db.delete(extractedFields)
        .where(and(
          eq(extractedFields.categoryId, categoryId),
          eq(extractedFields.arrayIndex, arrayIndex)
        ));

      // Re-index remaining instances to close the gap
      // Get all remaining fields with arrayIndex > deleted index
      const remainingFields = await db.select().from(extractedFields)
        .where(and(
          eq(extractedFields.categoryId, categoryId),
          gt(extractedFields.arrayIndex, arrayIndex)
        ));

      // Group by arrayIndex and decrement each by 1
      const indicesToUpdate = new Set(remainingFields.map(f => f.arrayIndex).filter((i): i is number => i !== null));
      for (const oldIndex of Array.from(indicesToUpdate).sort((a, b) => a - b)) {
        await db.update(extractedFields)
          .set({ arrayIndex: oldIndex - 1 })
          .where(and(
            eq(extractedFields.categoryId, categoryId),
            eq(extractedFields.arrayIndex, oldIndex)
          ));
      }

      // Update document's updatedAt timestamp
      await db.update(documents)
        .set({ updatedAt: getCurrentTimestamp() })
        .where(eq(documents.id, category.documentId));

      res.json({ success: true, deletedIndex: arrayIndex });
    } catch (error) {
      console.error("Error deleting array instance:", error);
      res.status(500).json({ error: "Failed to delete array instance" });
    }
  });

  app.post("/api/categories/:id/reorder-instances", async (req, res) => {
    try {
      const categoryId = parseInt(req.params.id, 10);
      const { newOrder } = req.body as { newOrder: number[] };

      if (!newOrder || !Array.isArray(newOrder) || newOrder.length === 0) {
        res.status(400).json({ error: "newOrder array is required" });
        return;
      }

      const [category] = await db.select().from(extractedCategories)
        .where(eq(extractedCategories.id, categoryId));

      if (!category) {
        res.status(404).json({ error: "Category not found" });
        return;
      }

      if (await isDocumentPublished(category.documentId)) {
        res.status(403).json({ error: "Cannot modify a published document" });
        return;
      }

      if (!category.isArray) {
        res.status(400).json({ error: "Category is not an array type" });
        return;
      }

      // Get all fields for this category
      const fields = await db.select().from(extractedFields)
        .where(eq(extractedFields.categoryId, categoryId));

      // Group fields by current arrayIndex
      const fieldsByIndex = new Map<number, typeof fields>();
      for (const field of fields) {
        const idx = field.arrayIndex ?? -1;
        if (!fieldsByIndex.has(idx)) {
          fieldsByIndex.set(idx, []);
        }
        fieldsByIndex.get(idx)!.push(field);
      }

      // Get the canonical set of existing indices (excluding -1 which is for non-array fields)
      const existingIndices = Array.from(fieldsByIndex.keys()).filter(i => i >= 0).sort((a, b) => a - b);
      
      // Validate that newOrder is a valid permutation of existing indices
      const sortedNewOrder = [...newOrder].sort((a, b) => a - b);
      if (existingIndices.length !== sortedNewOrder.length) {
        res.status(400).json({ error: "newOrder must contain all existing indices" });
        return;
      }
      for (let i = 0; i < existingIndices.length; i++) {
        if (existingIndices[i] !== sortedNewOrder[i]) {
          res.status(400).json({ error: "newOrder must be a permutation of existing indices" });
          return;
        }
      }

      // Use a temporary negative offset to avoid conflicts
      const tempOffset = -1000;
      
      // First pass: move all to temporary indices
      for (let newPos = 0; newPos < newOrder.length; newPos++) {
        const oldIndex = newOrder[newPos];
        const fieldsToUpdate = fieldsByIndex.get(oldIndex);
        if (fieldsToUpdate) {
          for (const field of fieldsToUpdate) {
            await db.update(extractedFields)
              .set({ arrayIndex: tempOffset - newPos })
              .where(eq(extractedFields.id, field.id));
          }
        }
      }

      // Second pass: update to final indices
      for (let newPos = 0; newPos < newOrder.length; newPos++) {
        await db.update(extractedFields)
          .set({ arrayIndex: newPos })
          .where(and(
            eq(extractedFields.categoryId, categoryId),
            eq(extractedFields.arrayIndex, tempOffset - newPos)
          ));
      }

      res.json({ success: true, newOrder });
    } catch (error) {
      console.error("Error reordering array instances:", error);
      res.status(500).json({ error: "Failed to reorder array instances" });
    }
  });

  app.post("/api/documents/:id/upload", isAuthenticated, upload.array("files"), async (req: any, res) => {
    try {
      const documentId = parseInt(req.params.id, 10);
      const userId = req.user?.claims?.sub;
      
      // Check document access
      if (userId && !(await canUserAccessDocument(userId, documentId))) {
        res.status(403).json({ error: "Access denied to this document" });
        return;
      }
      
      const [document] = await db.select().from(documents).where(eq(documents.id, documentId));
      
      if (!document) {
        res.status(404).json({ error: "Document not found" });
        return;
      }

      if (!document.azureFolderName) {
        res.status(400).json({ error: "Document has no Azure folder" });
        return;
      }

      const files = req.files as Express.Multer.File[];
      if (!files || files.length === 0) {
        res.status(400).json({ error: "No files provided" });
        return;
      }

      const uploadStartTime = Date.now();
      
      // Get max sortOrder for this document to ensure unique values
      const maxSortOrderResult = await db.select({ maxSort: sql<number>`COALESCE(MAX(sort_order), -1)` })
        .from(documentFiles)
        .where(eq(documentFiles.documentId, documentId));
      let nextSortOrder = (maxSortOrderResult[0]?.maxSort ?? -1) + 1;
      
      const uploadedFiles = [];
      for (const file of files) {
        const blobPath = `${document.azureFolderName}/${file.originalname}`;
        await uploadFileToBlob(blobPath, file.buffer, "application/pdf");
        
        const [insertedFile] = await db.insert(documentFiles).values({
          documentId,
          fileName: file.originalname,
          blobPath,
          fileSize: file.size,
          sortOrder: nextSortOrder++,
          uploadedAt: new Date().toISOString(),
        }).returning();

        uploadedFiles.push(insertedFile);
      }
      const uploadDurationMs = Date.now() - uploadStartTime;
      
      await db.update(documents)
        .set({ 
          updatedAt: getCurrentTimestamp(),
          uploadDurationMs: (document.uploadDurationMs || 0) + uploadDurationMs,
        })
        .where(eq(documents.id, documentId));

      res.json({ success: true, files: uploadedFiles, uploadDurationMs });
    } catch (error) {
      console.error("Error uploading files:", error);
      res.status(500).json({ error: "Failed to upload files" });
    }
  });

  // IMPORTANT: This endpoint ONLY saves sort order to the database.
  // DO NOT add PDF combining logic here - that happens at extraction time only.
  // See: /api/documents/:id/extract, /api/documents/:id/restart-extract, /api/documents/:id/incremental-extract
  app.post("/api/documents/:id/reorder", isAuthenticated, async (req: any, res) => {
    try {
      const documentId = parseInt(req.params.id, 10);
      const userId = req.user?.claims?.sub;
      
      // Check document access
      if (userId && !(await canUserAccessDocument(userId, documentId))) {
        res.status(403).json({ error: "Access denied to this document" });
        return;
      }
      
      const { fileOrder } = req.body as { fileOrder: string[] };
      
      if (!fileOrder || !Array.isArray(fileOrder) || fileOrder.length === 0) {
        res.status(400).json({ error: "fileOrder array is required" });
        return;
      }
      
      const [document] = await db.select().from(documents).where(eq(documents.id, documentId));
      
      if (!document) {
        res.status(404).json({ error: "Document not found" });
        return;
      }

      if (!document.azureFolderName) {
        res.status(400).json({ error: "Document has no Azure folder" });
        return;
      }

      // NOTE: Only save sort order here. PDF combining happens at extraction time.
      console.log(`Reordering files for document ${documentId}`);
      console.log(`New file order:`, fileOrder);
      
      // Save the new order to the database only - PDF combining happens at extraction time
      for (let i = 0; i < fileOrder.length; i++) {
        const blobPath = fileOrder[i];
        const [existingFile] = await db.select().from(documentFiles)
          .where(and(
            eq(documentFiles.documentId, documentId),
            eq(documentFiles.blobPath, blobPath)
          ));
        
        if (existingFile) {
          // Update existing record with new sortOrder
          await db.update(documentFiles)
            .set({ sortOrder: i })
            .where(eq(documentFiles.id, existingFile.id));
        } else {
          // Create new record for this file
          const fileName = blobPath.split("/").pop() || blobPath;
          await db.insert(documentFiles).values({
            documentId,
            fileName,
            blobPath,
            sortOrder: i,
            uploadedAt: new Date().toISOString(),
          });
        }
      }
      
      console.log(`File order saved for document ${documentId}`);
      
      res.json({ success: true, message: "File order updated" });
    } catch (error) {
      console.error("Error reordering files:", error);
      res.status(500).json({ error: "Failed to reorder files", message: error instanceof Error ? error.message : "Unknown error" });
    }
  });

  // Archive current extraction state before re-extraction
  app.post("/api/documents/:id/archive-extraction", isAuthenticated, async (req: any, res) => {
    try {
      const documentId = parseInt(req.params.id, 10);
      const userId = req.user?.claims?.sub;
      
      // Check document access
      if (userId && !(await canUserAccessDocument(userId, documentId))) {
        res.status(403).json({ error: "Access denied to this document" });
        return;
      }
      
      const { reason } = req.body as { reason?: string };
      
      const [document] = await db.select().from(documents).where(eq(documents.id, documentId));
      
      if (!document) {
        res.status(404).json({ error: "Document not found" });
        return;
      }

      if (!document.hasExtracted) {
        res.status(400).json({ error: "No extraction to archive" });
        return;
      }

      // Get current file order
      const currentFiles = await db.select()
        .from(documentFiles)
        .where(eq(documentFiles.documentId, documentId))
        .orderBy(documentFiles.sortOrder);
      const fileOrder = currentFiles.map(f => f.blobPath);

      // Create archive entry
      const [archive] = await db.insert(extractionArchives).values({
        documentId,
        version: document.extractionVersion ?? 1,
        combinedPdfPath: document.azureBlobPath,
        extractionDataPath: document.azureFolderName ? `${document.azureFolderName}/extraction-results.json` : null,
        fileOrder,
        reviewCompleted: document.reviewCompleted,
        analyzerType: document.analyzerType,
        archivedAt: new Date().toISOString(),
        archivedReason: reason || "file_rearrangement",
      }).returning();

      // Optionally copy the extraction results to an archived location
      if (document.azureFolderName) {
        const originalJsonPath = `${document.azureFolderName}/extraction-results.json`;
        const archivedJsonPath = `${document.azureFolderName}/archived/extraction-results-v${document.extractionVersion}.json`;
        
        try {
          const jsonData = await readJsonFromBlob(originalJsonPath);
          if (jsonData) {
            await uploadJsonToBlob(archivedJsonPath, jsonData);
            // Update archive record with archived path
            await db.update(extractionArchives)
              .set({ extractionDataPath: archivedJsonPath })
              .where(eq(extractionArchives.id, archive.id));
          }
        } catch (err) {
          console.log(`Could not archive extraction JSON: ${err}`);
        }

        // Also archive the combined PDF
        const originalPdfPath = document.azureBlobPath;
        const archivedPdfPath = `${document.azureFolderName}/archived/combined-v${document.extractionVersion}.pdf`;
        
        if (originalPdfPath) {
          try {
            const pdfData = await getDocumentPdfBuffer(originalPdfPath);
            await uploadFileToBlob(archivedPdfPath, pdfData, "application/pdf");
            // Update archive record with archived path
            await db.update(extractionArchives)
              .set({ combinedPdfPath: archivedPdfPath })
              .where(eq(extractionArchives.id, archive.id));
          } catch (err) {
            console.log(`Could not archive combined PDF: ${err}`);
          }
        }
      }

      console.log(`Created archive ${archive.id} for document ${documentId}, version ${document.extractionVersion}`);
      
      res.json({ 
        success: true, 
        archiveId: archive.id,
        version: document.extractionVersion,
        message: "Extraction state archived successfully"
      });
    } catch (error) {
      console.error("Error archiving extraction:", error);
      res.status(500).json({ error: "Failed to archive extraction" });
    }
  });

  // Check extraction status - determine what action is needed (extract/update/re-extract)
  app.get("/api/documents/:id/extraction-status", isAuthenticated, async (req: any, res) => {
    try {
      const documentId = parseInt(req.params.id, 10);
      const userId = req.user?.claims?.sub;
      
      // Check document access
      if (userId && !(await canUserAccessDocument(userId, documentId))) {
        res.status(403).json({ error: "Access denied to this document" });
        return;
      }
      
      const [document] = await db.select().from(documents).where(eq(documents.id, documentId));
      
      if (!document) {
        res.status(404).json({ error: "Document not found" });
        return;
      }

      // Get current file order from database
      const currentFiles = await db.select()
        .from(documentFiles)
        .where(eq(documentFiles.documentId, documentId))
        .orderBy(documentFiles.sortOrder);
      
      const currentFileOrder = currentFiles.map(f => f.blobPath);
      const lastExtractedFileOrder = (document.lastExtractedFileOrder as string[]) || [];
      
      // Check for new files (files not in lastExtractedFileOrder, excluding combined.pdf which is a generated file)
      const newFiles = currentFiles.filter(f => 
        f.extractedInVersion === null && 
        !f.blobPath?.toLowerCase().endsWith('/combined.pdf')
      );
      
      // Check if order has changed (comparing arrays)
      const filesInBothOrders = currentFileOrder.filter(f => lastExtractedFileOrder.includes(f));
      const orderChanged = !document.hasExtracted ? false : 
        lastExtractedFileOrder.length > 0 && 
        filesInBothOrders.length > 0 &&
        JSON.stringify(filesInBothOrders) !== JSON.stringify(lastExtractedFileOrder.filter(f => currentFileOrder.includes(f)));
      
      // Check if any files were removed
      const removedFiles = lastExtractedFileOrder.filter(f => !currentFileOrder.includes(f));
      
      let actionNeeded: "extract" | "update" | "re-extract" = "extract";
      let reason = "First extraction";
      
      if (!document.hasExtracted) {
        actionNeeded = "extract";
        reason = "First extraction";
      } else if (orderChanged || removedFiles.length > 0) {
        actionNeeded = "re-extract";
        reason = orderChanged ? "File order has changed" : "Files have been removed";
      } else if (newFiles.length > 0) {
        actionNeeded = "update";
        reason = `${newFiles.length} new file(s) added`;
      } else {
        actionNeeded = "extract";
        reason = "Re-run extraction";
      }
      
      res.json({
        documentId,
        hasExtracted: document.hasExtracted ?? false,
        extractionVersion: document.extractionVersion ?? 0,
        extractionStatus: document.extractionStatus,
        actionNeeded,
        reason,
        newFiles: newFiles.map(f => ({ id: f.id, fileName: f.fileName, blobPath: f.blobPath })),
        orderChanged,
        removedFiles,
        currentFileOrder,
        lastExtractedFileOrder,
      });
    } catch (error) {
      console.error("Error checking extraction status:", error);
      res.status(500).json({ error: "Failed to check extraction status" });
    }
  });

  // In-memory lock to prevent concurrent extraction processing for the same document
  const extractionProcessingLocks = new Map<number, Promise<void>>();
  
  // Helper function to process extraction results (used by both polling and cached result paths)
  async function processExtractionResults(
    documentId: number, 
    extractedData: ExtractedDataFromJson, 
    folderName: string,
    extractionDurationMs?: number
  ): Promise<void> {
    // Wait for any existing processing to complete before starting
    const existingLock = extractionProcessingLocks.get(documentId);
    if (existingLock) {
      console.log(`[Extraction] Waiting for existing processing to complete for document ${documentId}`);
      try {
        await existingLock;
      } catch (e) {
        // Previous processing failed, continue with new processing
      }
    }
    
    // Create a new lock for this processing
    let resolveLock: () => void;
    const lockPromise = new Promise<void>((resolve) => { resolveLock = resolve; });
    extractionProcessingLocks.set(documentId, lockPromise);
    
    try {
      await processExtractionResultsInternal(documentId, extractedData, folderName, extractionDurationMs);
    } finally {
      // Release the lock
      resolveLock!();
      extractionProcessingLocks.delete(documentId);
    }
  }
  
  async function processExtractionResultsInternal(
    documentId: number, 
    extractedData: ExtractedDataFromJson, 
    folderName: string,
    extractionDurationMs?: number
  ): Promise<void> {
    console.log(`[Extraction] Processing results for document ${documentId}`);
    
    // Check if this extraction was already processed (to prevent duplicates from race conditions)
    const [currentDocCheck] = await db.select().from(documents).where(eq(documents.id, documentId));
    const existingCategoriesCheck = await db.select({ id: extractedCategories.id })
      .from(extractedCategories)
      .where(eq(extractedCategories.documentId, documentId))
      .limit(1);
    
    if (currentDocCheck?.extractionStatus === 'extracted' && existingCategoriesCheck.length > 0) {
      console.log(`[Extraction] Document ${documentId} already has extracted data. Skipping duplicate processing.`);
      return;
    }
    
    // Delete existing categories and fields
    const existingCategories = await db.select()
      .from(extractedCategories)
      .where(eq(extractedCategories.documentId, documentId));
    
    // Get all field IDs to clear audit log references before deletion
    const fieldIdsToDelete: number[] = [];
    for (const category of existingCategories) {
      const categoryFields = await db.select({ id: extractedFields.id })
        .from(extractedFields)
        .where(eq(extractedFields.categoryId, category.id));
      fieldIdsToDelete.push(...categoryFields.map(f => f.id));
    }
    
    // Clear field references in audit log (set to NULL, preserving history)
    if (fieldIdsToDelete.length > 0) {
      await db.update(fieldAuditLog)
        .set({ fieldId: null })
        .where(inArray(fieldAuditLog.fieldId, fieldIdsToDelete));
    }
    
    for (const category of existingCategories) {
      await db.delete(extractedFields)
        .where(eq(extractedFields.categoryId, category.id));
    }
    await db.delete(extractedCategories)
      .where(eq(extractedCategories.documentId, documentId));
    console.log(`[Extraction] Deleted existing categories for document ${documentId}`);

    // Get the current document for schema and version tracking
    const [currentDoc] = await db.select().from(documents).where(eq(documents.id, documentId));
    console.log(`[Extraction] Fetched current document, analyzerType: ${currentDoc?.analyzerType}`);
    
    const analyzerToUse = currentDoc?.analyzerType || "CRE_TEST_IA";
    console.log(`[Extraction] Upserting schema definitions for ${analyzerToUse}`);
    await upsertFieldSchemaDefinitions(analyzerToUse);
    console.log(`[Extraction] Saving extracted data to DB for document ${documentId}`);
    await saveExtractedDataToDb(documentId, extractedData, analyzerToUse);
    console.log(`[Extraction] Saved extracted data to DB`);
    
    // Get page count from extraction result (derived from max pageNumber in bounding regions)
    const pageCount = extractedData?.pageCount || null;
    
    // Track extraction version
    const newExtractionVersion = (currentDoc?.extractionVersion ?? 0) + 1;
    
    // Get the current file order
    const savedFileOrder = await db.select()
      .from(documentFiles)
      .where(eq(documentFiles.documentId, documentId))
      .orderBy(documentFiles.sortOrder);
    const fileOrderArray = savedFileOrder.map(f => f.blobPath);
    
    await db.update(documents)
      .set({ 
        extractionStatus: "extracted",
        extractionError: null,
        lastExtractedAt: new Date().toISOString(),
        extractionJobId: null,
        extractionDurationMs,
        pageCount,
        updatedAt: getCurrentTimestamp(),
        // Intelligent extraction tracking
        hasExtracted: true,
        extractionVersion: newExtractionVersion,
        lastExtractedFileOrder: fileOrderArray,
      })
      .where(eq(documents.id, documentId));
    
    // Mark all files as extracted in this version
    await db.update(documentFiles)
      .set({ extractedInVersion: newExtractionVersion })
      .where(eq(documentFiles.documentId, documentId));
      
    console.log(`[Extraction] Extraction completed for document ${documentId}, pages: ${pageCount}, version: ${newExtractionVersion}`);
  }

  app.post("/api/documents/:id/extract", isAuthenticated, async (req: any, res) => {
    try {
      const documentId = parseInt(req.params.id, 10);
      const userId = req.user?.claims?.sub;
      
      // Check document access
      if (userId && !(await canUserAccessDocument(userId, documentId))) {
        res.status(403).json({ error: "Access denied to this document" });
        return;
      }
      
      const [document] = await db.select().from(documents).where(eq(documents.id, documentId));
      
      // Once analyzer type is set, it cannot be changed - ignore request body
      // If not set, use request body value or default
      const analyzerType = document?.analyzerType || req.body?.analyzerType || "CRE_TEST_IA";
      
      if (!document) {
        res.status(404).json({ error: "Document not found" });
        return;
      }

      // Prevent duplicate extraction kicks - but allow recovery from stale "extracting" state
      if (document.extractionStatus === "extracting") {
        // Check if extraction started more than 60 minutes ago (likely stuck/timed out)
        const extractionStartedAt = document.extractionStartedAt ? new Date(document.extractionStartedAt).getTime() : 0;
        const sixtyMinutesAgo = Date.now() - (60 * 60 * 1000);
        
        if (extractionStartedAt > sixtyMinutesAgo) {
          // Extraction started recently, still in progress
          res.status(400).json({ error: "Document is already being extracted. Please wait for completion." });
          return;
        } else {
          // Stale extraction state - allow retry
          console.log(`[Extraction] Stale extraction state detected for document ${documentId} (started: ${document.extractionStartedAt}). Allowing retry.`);
        }
      }

      if (!document.azureFolderName) {
        res.status(400).json({ error: "Document has no Azure folder" });
        return;
      }

      // Check if extraction results already exist in blob storage (from a previous timed-out extraction)
      const existingResultPath = `${document.azureFolderName}/extraction-results.json`;
      const hasExistingResult = await blobExists(existingResultPath);
      
      if (hasExistingResult && !document.hasExtracted) {
        // We have results but they weren't processed - likely from a previous timeout
        console.log(`[Extraction] Found existing extraction results for document ${documentId}. Using cached results.`);
        
        try {
          // Read and process the existing results
          const existingData = await readJsonFromBlob(existingResultPath);
          if (existingData) {
            // Process the existing results as if extraction just completed
            await processExtractionResults(documentId, existingData, document.azureFolderName);
            
            res.json({
              success: true,
              message: "Used existing extraction results from previous processing",
              cached: true,
            });
            return;
          }
        } catch (cacheError) {
          console.error(`[Extraction] Failed to use cached results, proceeding with new extraction:`, cacheError);
          // Fall through to start new extraction
        }
      }

      if (!process.env.FOUNDRY_DOMAIN || !process.env.FOUNDRY_API_KEY) {
        res.status(500).json({ error: "Azure Content Understanding credentials not configured" });
        return;
      }

      if (!process.env.AZURE_STORAGE_CONNECTION_STRING) {
        res.status(500).json({ error: "Azure Storage credentials not configured" });
        return;
      }

      await db.update(documents)
        .set({ 
          extractionStatus: "extracting",
          extractionError: null,
          extractionStartedAt: getCurrentTimestamp(),
          analyzerType: analyzerType,
          updatedAt: getCurrentTimestamp(),
        })
        .where(eq(documents.id, documentId));

      const folderPath = document.azureFolderName + "/";
      const blobs = await listBlobsInFolder(folderPath);
      const pdfBlobs = blobs
        .filter(b => b.name.toLowerCase().endsWith(".pdf") && !b.name.toLowerCase().includes("combined"))
        .map(b => b.name);

      if (pdfBlobs.length === 0) {
        await db.update(documents)
          .set({ extractionStatus: "error", extractionError: "No PDF files found", updatedAt: getCurrentTimestamp() })
          .where(eq(documents.id, documentId));
        res.status(400).json({ error: "No PDF files found in document set" });
        return;
      }

      // Get saved file order from database to ensure correct combination order
      const savedFileOrder = await db.select().from(documentFiles)
        .where(eq(documentFiles.documentId, documentId))
        .orderBy(documentFiles.sortOrder);
      
      // Build ordered file list with file info for combining
      let orderedFiles: FileInfo[];
      if (savedFileOrder.length > 0) {
        // Create a map from blobPath to file info
        const fileInfoMap = new Map(savedFileOrder.map(f => [f.blobPath, { blobPath: f.blobPath, fileName: f.fileName }]));
        // Sort by the saved order
        const orderMap = new Map(savedFileOrder.map((f, idx) => [f.blobPath, f.sortOrder ?? idx]));
        orderedFiles = [...pdfBlobs]
          .sort((a, b) => {
            const orderA = orderMap.get(a) ?? 999999;
            const orderB = orderMap.get(b) ?? 999999;
            return orderA - orderB;
          })
          .map(blobPath => fileInfoMap.get(blobPath) || { blobPath, fileName: blobPath.split('/').pop() || blobPath });
        console.log(`Using saved file order for document ${documentId}:`, orderedFiles.map(f => f.blobPath));
      } else {
        orderedFiles = pdfBlobs.map(blobPath => ({ blobPath, fileName: blobPath.split('/').pop() || blobPath }));
        console.log(`No saved file order, using default order for document ${documentId}:`, orderedFiles.map(f => f.blobPath));
      }

      console.log(`Combining ${orderedFiles.length} PDFs for document ${documentId}`);
      const combineStartTime = Date.now();
      const combineResult = await combinePdfs(orderedFiles);
      
      const combinedPath = `${document.azureFolderName}/combined.pdf`;
      await uploadFileToBlob(combinedPath, combineResult.buffer, "application/pdf");
      const combineDurationMs = Date.now() - combineStartTime;
      
      // Update document with combined path and page mapping for coordinate translation
      await db.update(documents)
        .set({ 
          azureBlobPath: combinedPath, 
          combineDurationMs,
          pageCount: combineResult.totalPages,
          filePageMapping: combineResult.pageMapping,
          updatedAt: getCurrentTimestamp(),
        })
        .where(eq(documents.id, documentId));
      
      // Update individual file page counts
      for (const mapping of combineResult.pageMapping) {
        await db.update(documentFiles)
          .set({ pageCount: mapping.pageCount })
          .where(and(
            eq(documentFiles.documentId, documentId),
            eq(documentFiles.blobPath, mapping.blobPath)
          ));
      }

      console.log(`Combined PDFs in ${combineDurationMs}ms`);
      
      console.log(`Starting extraction for: ${combinedPath} with analyzer: ${analyzerType}`);
      const extractionStartTime = Date.now();
      const { jobId, operationLocation, debugInfo } = await startExtraction(combinedPath, analyzerType);
      
      await db.update(documents)
        .set({ extractionJobId: operationLocation, updatedAt: getCurrentTimestamp() })
        .where(eq(documents.id, documentId));

      runExtractionPolling(documentId, operationLocation, document.azureFolderName, extractionStartTime);

      res.json({ 
        success: true, 
        jobId, 
        message: "Extraction started. Polling for results...",
        debugInfo,
      });
    } catch (error) {
      console.error("Error starting extraction:", error);
      const debugInfo = (error as any).debugInfo || null;
      await db.update(documents)
        .set({ 
          extractionStatus: "error", 
          extractionError: error instanceof Error ? error.message : "Unknown error",
          updatedAt: getCurrentTimestamp(),
        })
        .where(eq(documents.id, parseInt(req.params.id, 10)));
      res.status(500).json({ 
        error: "Failed to start extraction", 
        message: error instanceof Error ? error.message : "Unknown error",
        debugInfo,
      });
    }
  });

  async function runExtractionPolling(documentId: number, operationLocation: string, folderName: string, extractionStartTime?: number) {
    console.log(`[Extraction] Starting polling for document ${documentId} (timeout: 50 minutes)`);
    try {
      // Increased timeout: 300 attempts × 10 seconds = 50 minutes for large documents
      const result = await waitForExtractionComplete(operationLocation, 300, 10000);
      console.log(`[Extraction] Polling complete for document ${documentId}, status: ${result.status}`);
      
      if (result.status.toLowerCase() === "succeeded" && result.result) {
        console.log(`[Extraction] Processing successful result for document ${documentId}`);
        // Calculate extraction duration - prefer in-memory time, fallback to database timestamp
        let extractionDurationMs: number | undefined;
        
        if (extractionStartTime) {
          extractionDurationMs = Date.now() - extractionStartTime;
          console.log(`Extraction duration calculated from in-memory timestamp: ${extractionDurationMs}ms`);
        } else {
          // Fallback: calculate from database timestamp (e.g., after server restart)
          const [doc] = await db.select().from(documents).where(eq(documents.id, documentId));
          if (doc?.extractionStartedAt) {
            const startTime = new Date(doc.extractionStartedAt).getTime();
            extractionDurationMs = Date.now() - startTime;
            console.log(`Extraction duration calculated from database timestamp: ${extractionDurationMs}ms`);
          }
        }
        
        // Upload result to blob storage
        const jsonPath = `${folderName}/extraction-results.json`;
        console.log(`[Extraction] Uploading JSON to blob: ${jsonPath}`);
        await uploadJsonToBlob(jsonPath, result.result as object);
        console.log(`[Extraction] JSON uploaded successfully`);
        
        // Read back and process the extracted data
        const extractedData = await readJsonFromBlob(jsonPath);
        console.log(`[Extraction] Read JSON from blob, categories: ${extractedData?.categories?.length || 0}`);
        
        if (extractedData) {
          await processExtractionResults(documentId, extractedData, folderName, extractionDurationMs);
        }
      } else {
        console.log(`[Extraction] Extraction result not succeeded for document ${documentId}, status: ${result.status}`);
      }
    } catch (error) {
      console.error(`[Extraction] Extraction polling failed for document ${documentId}:`, error);
      console.error(`[Extraction] Error stack:`, (error as Error).stack);
      await db.update(documents)
        .set({ 
          extractionStatus: "error",
          extractionError: error instanceof Error ? error.message : "Extraction failed",
          extractionJobId: null,
          updatedAt: getCurrentTimestamp(),
        })
        .where(eq(documents.id, documentId));
    }
  }

  app.post("/api/documents/:id/restart-extract", isAuthenticated, async (req: any, res) => {
    const documentId = parseInt(req.params.id, 10);
    const userId = req.user?.claims?.sub;
    
    // Check document access
    if (userId && !(await canUserAccessDocument(userId, documentId))) {
      res.status(403).json({ error: "Access denied to this document" });
      return;
    }
    
    try {
      const [document] = await db.select().from(documents).where(eq(documents.id, documentId));
      
      if (!document) {
        res.status(404).json({ error: "Document not found" });
        return;
      }

      if (!document.azureFolderName) {
        res.status(400).json({ error: "Document has no Azure folder - please add files first" });
        return;
      }

      // Clean up existing extraction data
      try {
        const jsonPath = `${document.azureFolderName}/extraction-results.json`;
        await deleteBlob(jsonPath);
      } catch (deleteError) {
        // Ignore deletion errors - file may not exist
        console.log(`No existing extraction results to delete for document ${documentId}`);
      }

      const existingCategories = await db.select()
        .from(extractedCategories)
        .where(eq(extractedCategories.documentId, documentId));
      
      // Get all field IDs for this document to clear audit log references
      const fieldIdsToDelete: number[] = [];
      for (const category of existingCategories) {
        const categoryFields = await db.select({ id: extractedFields.id })
          .from(extractedFields)
          .where(eq(extractedFields.categoryId, category.id));
        fieldIdsToDelete.push(...categoryFields.map(f => f.id));
      }
      
      // Clear field references in audit log before deleting fields (set to NULL, preserving history)
      if (fieldIdsToDelete.length > 0) {
        await db.update(fieldAuditLog)
          .set({ fieldId: null })
          .where(inArray(fieldAuditLog.fieldId, fieldIdsToDelete));
      }
      
      for (const category of existingCategories) {
        await db.delete(extractedFields)
          .where(eq(extractedFields.categoryId, category.id));
      }
      await db.delete(extractedCategories)
        .where(eq(extractedCategories.documentId, documentId));

      await db.update(documents)
        .set({ 
          extractionStatus: "none",
          extractionError: null,
          extractionJobId: null,
          updatedAt: getCurrentTimestamp(),
        })
        .where(eq(documents.id, documentId));

      // Once analyzer type is set, it cannot be changed - ignore request body
      // If not set, use request body value or default
      const analyzerType = document.analyzerType || req.body?.analyzerType || "CRE_TEST_IA";
      
      const extractResponse = await fetch(`http://localhost:5000/api/documents/${documentId}/extract`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ analyzerType }),
      });
      
      if (!extractResponse.ok) {
        const errorData = await extractResponse.json().catch(() => ({}));
        const errorMessage = errorData.error || errorData.message || `Extraction failed with status ${extractResponse.status}`;
        console.error(`Re-extraction failed for document ${documentId}:`, errorMessage);
        res.status(extractResponse.status).json({ error: errorMessage });
        return;
      }

      const extractResult = await extractResponse.json();
      res.json({ success: true, ...extractResult });
    } catch (error) {
      console.error(`Error restarting extraction for document ${documentId}:`, error);
      const errorMessage = error instanceof Error ? error.message : "Failed to restart extraction";
      res.status(500).json({ error: errorMessage });
    }
  });

  // Incremental extraction - extract only new files and merge with existing data
  app.post("/api/documents/:id/incremental-extract", isAuthenticated, async (req: any, res) => {
    const documentId = parseInt(req.params.id, 10);
    const userId = req.user?.claims?.sub;
    
    // Check document access
    if (userId && !(await canUserAccessDocument(userId, documentId))) {
      res.status(403).json({ error: "Access denied to this document" });
      return;
    }
    
    try {
      const [document] = await db.select().from(documents).where(eq(documents.id, documentId));
      
      if (!document) {
        res.status(404).json({ error: "Document not found" });
        return;
      }

      // Prevent duplicate extraction kicks
      if (document.extractionStatus === "extracting") {
        res.status(400).json({ error: "Document is already being extracted" });
        return;
      }

      if (!document.hasExtracted) {
        res.status(400).json({ error: "Document must have been extracted first" });
        return;
      }

      if (!document.azureFolderName) {
        res.status(400).json({ error: "Document has no Azure folder" });
        return;
      }

      if (!process.env.FOUNDRY_DOMAIN || !process.env.FOUNDRY_API_KEY) {
        res.status(500).json({ error: "Azure Content Understanding credentials not configured" });
        return;
      }

      // Get files that haven't been extracted yet
      const allFiles = await db.select()
        .from(documentFiles)
        .where(eq(documentFiles.documentId, documentId))
        .orderBy(documentFiles.sortOrder);
      
      // Filter for new files that haven't been extracted, excluding combined.pdf (which is a generated file)
      const newFiles = allFiles.filter(f => 
        f.extractedInVersion === null && 
        !f.blobPath?.toLowerCase().endsWith('/combined.pdf')
      );
      
      if (newFiles.length === 0) {
        res.status(400).json({ error: "No new files to extract" });
        return;
      }

      const analyzerType = document.analyzerType || "CRE_TEST_IA";
      
      // Set extracting status
      await db.update(documents)
        .set({ 
          extractionStatus: "extracting",
          extractionError: null,
          extractionStartedAt: getCurrentTimestamp(),
          updatedAt: getCurrentTimestamp(),
        })
        .where(eq(documents.id, documentId));

      let extractionBlobPath: string;
      let combineStartTime = Date.now();
      
      if (newFiles.length === 1) {
        // Single new file - extract directly without combining
        extractionBlobPath = newFiles[0].blobPath!;
        console.log(`Single new file for document ${documentId}, extracting directly: ${extractionBlobPath}`);
      } else {
        // Multiple new files - combine them first, then extract
        const newFileInfos: FileInfo[] = newFiles.map(f => ({ 
          blobPath: f.blobPath!, 
          fileName: f.fileName 
        }));
        console.log(`Combining ${newFileInfos.length} new files for incremental extraction of document ${documentId}`);
        
        const combineResult = await combinePdfs(newFileInfos);
        
        // Upload to a separate path for incremental extraction
        extractionBlobPath = `${document.azureFolderName}/incremental-combined.pdf`;
        await uploadFileToBlob(extractionBlobPath, combineResult.buffer, "application/pdf");
        
        const combineDurationMs = Date.now() - combineStartTime;
        console.log(`Combined ${newFileInfos.length} new files in ${combineDurationMs}ms`);
      }

      console.log(`Starting incremental extraction for: ${extractionBlobPath} with analyzer: ${analyzerType}`);
      const extractionStartTime = Date.now();
      const { jobId, operationLocation, debugInfo } = await startExtraction(extractionBlobPath, analyzerType);
      
      await db.update(documents)
        .set({ extractionJobId: operationLocation, updatedAt: getCurrentTimestamp() })
        .where(eq(documents.id, documentId));

      // Run incremental polling that merges results
      runIncrementalExtractionPolling(
        documentId, 
        operationLocation, 
        document.azureFolderName, 
        newFiles.map(f => f.id),
        extractionStartTime
      );

      res.json({ 
        success: true, 
        jobId,
        message: `Incremental extraction started for ${newFiles.length} new file(s)`,
        debugInfo,
        newFilesCount: newFiles.length,
        extractionMode: newFiles.length === 1 ? "direct" : "combined",
      });
    } catch (error: any) {
      console.error("Error starting incremental extraction:", error);
      await db.update(documents)
        .set({ 
          extractionStatus: "error",
          extractionError: error.message || "Failed to start incremental extraction",
          updatedAt: getCurrentTimestamp(),
        })
        .where(eq(documents.id, documentId));
      res.status(500).json({ error: error.message || "Failed to start incremental extraction" });
    }
  });
  
  // Polling function for incremental extraction - merges results with existing data
  async function runIncrementalExtractionPolling(
    documentId: number, 
    operationLocation: string, 
    folderName: string,
    newFileIds: number[],
    extractionStartTime?: number
  ) {
    try {
      const result = await waitForExtractionComplete(operationLocation, 60, 5000);
      
      if (result.status.toLowerCase() === "succeeded" && result.result) {
        // Calculate extraction duration
        let extractionDurationMs: number | undefined;
        if (extractionStartTime) {
          extractionDurationMs = Date.now() - extractionStartTime;
          console.log(`Incremental extraction duration: ${extractionDurationMs}ms`);
        }
        
        // Save incremental extraction results to a separate file
        const jsonPath = `${folderName}/incremental-extraction-results.json`;
        await uploadJsonToBlob(jsonPath, result.result as object);
        
        // Read the new extraction data
        const newExtractedData = await readJsonFromBlob(jsonPath);
        
        if (newExtractedData) {
          // Merge new extracted fields with existing ones
          // Strategy: Add new fields, update existing fields if new value is higher confidence
          await mergeExtractedData(documentId, newExtractedData);
        }
        
        // Update extraction version and mark new files as extracted
        const [currentDoc] = await db.select().from(documents).where(eq(documents.id, documentId));
        const newExtractionVersion = (currentDoc?.extractionVersion ?? 0) + 1;
        
        // Update document status
        await db.update(documents)
          .set({ 
            extractionStatus: "extracted",
            extractionError: null,
            lastExtractedAt: new Date().toISOString(),
            extractionJobId: null,
            extractionDurationMs,
            updatedAt: getCurrentTimestamp(),
            extractionVersion: newExtractionVersion,
          })
          .where(eq(documents.id, documentId));
        
        // Mark only the new files as extracted in this version
        for (const fileId of newFileIds) {
          await db.update(documentFiles)
            .set({ extractedInVersion: newExtractionVersion })
            .where(eq(documentFiles.id, fileId));
        }
          
        console.log(`Incremental extraction completed for document ${documentId}, version: ${newExtractionVersion}, new files: ${newFileIds.length}`);
      }
    } catch (error) {
      console.error(`Incremental extraction polling failed for document ${documentId}:`, error);
      await db.update(documents)
        .set({ 
          extractionStatus: "error",
          extractionError: error instanceof Error ? error.message : "Incremental extraction failed",
          extractionJobId: null,
          updatedAt: getCurrentTimestamp(),
        })
        .where(eq(documents.id, documentId));
    }
  }
  
  // Merge new extracted data with existing data - intelligent deduplication
  async function mergeExtractedData(documentId: number, newData: any) {
    // Get existing categories and all existing fields
    const existingCategories = await db.select()
      .from(extractedCategories)
      .where(eq(extractedCategories.documentId, documentId));
    
    const existingFields = await db.select()
      .from(extractedFields)
      .where(eq(extractedFields.documentId, documentId));
    
    // Build a lookup map for existing fields: categoryName.fieldName.arrayIndex -> field
    const existingFieldMap = new Map<string, typeof existingFields[0]>();
    for (const field of existingFields) {
      const category = existingCategories.find(c => c.id === field.categoryId);
      if (category) {
        const key = `${category.name}.${field.name}.${field.arrayIndex ?? 'null'}`;
        existingFieldMap.set(key, field);
      }
    }
    
    // Normalize value for comparison (trim whitespace, normalize numbers)
    const normalizeValue = (val: string | null | undefined): string => {
      if (val === null || val === undefined) return '';
      const trimmed = String(val).trim();
      // Try to normalize numbers
      const num = parseFloat(trimmed);
      if (!isNaN(num) && trimmed === String(num)) {
        return String(num);
      }
      return trimmed.toLowerCase();
    };
    
    // Parse the new extraction result (handle both raw Azure format and our processed format)
    let newCategories: Array<{name: string; fields: Array<{name: string; value: string | null; confidence?: number; arrayIndex?: number | null; boundingRegions?: any[]; spans?: any[]; content?: string; type?: string}>}> = [];
    
    if (newData.categories && Array.isArray(newData.categories)) {
      // Already processed format
      newCategories = newData.categories;
    } else if (newData.contents && Array.isArray(newData.contents)) {
      // Raw Azure format - need to parse
      for (const content of newData.contents) {
        const fields = content.fields || {};
        const parsedFields: typeof newCategories[0]['fields'] = [];
        
        for (const [fieldName, fieldData] of Object.entries(fields)) {
          if (!fieldData) continue;
          
          const typedFieldData = fieldData as {
            valueString?: string;
            valueNumber?: number;
            valueDate?: string;
            valueBoolean?: boolean;
            valueArray?: any[];
            valueObject?: any;
            confidence?: number;
            boundingRegions?: any[];
            spans?: any[];
            content?: string;
          };
          
          // Determine the value
          let value: string | null = null;
          let type = 'string';
          if (typedFieldData.valueString !== undefined) value = typedFieldData.valueString;
          else if (typedFieldData.valueNumber !== undefined) { value = String(typedFieldData.valueNumber); type = 'number'; }
          else if (typedFieldData.valueDate !== undefined) { value = typedFieldData.valueDate; type = 'date'; }
          else if (typedFieldData.valueBoolean !== undefined) { value = String(typedFieldData.valueBoolean); type = 'boolean'; }
          else if (typedFieldData.valueArray !== undefined) { value = JSON.stringify(typedFieldData.valueArray); type = 'array'; }
          else if (typedFieldData.valueObject !== undefined) { value = JSON.stringify(typedFieldData.valueObject); type = 'object'; }
          
          if (value === null) continue;
          
          // Parse array index from field name (e.g., "rentSchedule_0_amount")
          let arrayIndex: number | null = null;
          const arrayMatch = fieldName.match(/_(\d+)_/);
          if (arrayMatch) {
            arrayIndex = parseInt(arrayMatch[1], 10);
          }
          
          parsedFields.push({
            name: fieldName,
            value,
            type,
            confidence: typedFieldData.confidence,
            arrayIndex,
            boundingRegions: typedFieldData.boundingRegions,
            spans: typedFieldData.spans,
            content: typedFieldData.content,
          });
        }
        
        if (parsedFields.length > 0) {
          newCategories.push({
            name: 'extracted_data', // Default category for raw Azure data
            fields: parsedFields,
          });
        }
      }
    }
    
    let updatedCount = 0;
    let skippedCount = 0;
    let addedCount = 0;
    
    for (const newCategory of newCategories) {
      const categoryName = newCategory.name.toLowerCase().replace(/\s+/g, "_");
      
      for (const newField of newCategory.fields) {
        // Build lookup key
        const lookupKey = `${categoryName}.${newField.name}.${newField.arrayIndex ?? 'null'}`;
        
        // Also try to find by field name only across all categories (for schema matching)
        let existingField = existingFieldMap.get(lookupKey);
        
        // If not found by exact key, try to find by field name in any category
        if (!existingField) {
          for (const [key, field] of Array.from(existingFieldMap.entries())) {
            const [, fieldName, arrayIdx] = key.split('.');
            if (fieldName === newField.name && arrayIdx === String(newField.arrayIndex ?? 'null')) {
              existingField = field;
              break;
            }
          }
        }
        
        if (existingField) {
          // Check if values are exactly the same (after normalization)
          const existingNormalized = normalizeValue(existingField.value);
          const newNormalized = normalizeValue(newField.value);
          
          if (existingNormalized === newNormalized) {
            // Exact match - keep original, skip new value
            skippedCount++;
            console.log(`Skipping duplicate value for field ${newField.name}: "${newField.value}"`);
            continue;
          }
          
          // Values are different - only update if:
          // 1. Existing value is empty/null, OR
          // 2. New value has higher confidence AND existing wasn't user-modified
          const existingConfidence = typeof existingField.confidence === 'number' ? existingField.confidence : 0;
          const newConfidence = newField.confidence ?? 0;
          const existingIsEmpty = !existingField.value || existingField.value.trim() === '';
          const newHasHigherConfidence = newConfidence > existingConfidence;
          const existingNotUserModified = !existingField.userModified;
          
          const shouldUpdate = existingIsEmpty || (newHasHigherConfidence && existingNotUserModified);
          
          if (shouldUpdate && newField.value) {
            await db.update(extractedFields)
              .set({ 
                value: newField.value,
                confidence: newConfidence,
                boundingRegions: newField.boundingRegions || existingField.boundingRegions || [],
                spans: newField.spans || existingField.spans || [],
                sourceContent: newField.content || existingField.sourceContent,
              })
              .where(eq(extractedFields.id, existingField.id));
            updatedCount++;
            console.log(`Updated field ${newField.name} with ${existingIsEmpty ? 'non-empty' : 'higher confidence'} value`);
          } else {
            skippedCount++;
            console.log(`Keeping existing value for field ${newField.name} (user modified or lower confidence)`);
          }
        } else {
          // Field doesn't exist - check if it matches the analyzer schema before adding
          // Find the category that this field should belong to based on existing categories
          let targetCategory = existingCategories.find(c => c.name === categoryName);
          
          // If no matching category, don't create new fields that don't match schema
          // This prevents duplicate/orphan fields
          if (!targetCategory) {
            // Try to match field pattern to existing categories
            // E.g., "rentSchedule_0_amount" should go in a rent schedule related category
            const fieldPrefix = newField.name.split('_')[0];
            targetCategory = existingCategories.find(c => 
              c.name.toLowerCase().includes(fieldPrefix.toLowerCase()) ||
              fieldPrefix.toLowerCase().includes(c.name.toLowerCase())
            );
          }
          
          if (targetCategory) {
            // Only add if category exists in schema
            await db.insert(extractedFields)
              .values({
                categoryId: targetCategory.id,
                documentId,
                name: newField.name,
                label: formatFieldLabel(newField.name),
                fieldType: newField.type || 'string',
                category: targetCategory.name,
                arrayIndex: newField.arrayIndex ?? null,
                value: newField.value,
                valueType: newField.type || 'string',
                confidence: newField.confidence ?? 0,
                boundingRegions: newField.boundingRegions || [],
                spans: newField.spans || [],
                sourceContent: newField.content || newField.value,
                userModified: false,
                confirmed: false,
                originalValue: newField.value,
              });
            addedCount++;
            console.log(`Added new field ${newField.name} to category ${targetCategory.name}`);
          } else {
            skippedCount++;
            console.log(`Skipping field ${newField.name} - no matching category in schema`);
          }
        }
      }
    }
    
    console.log(`Merge complete: ${updatedCount} updated, ${addedCount} added, ${skippedCount} skipped (duplicates/no-schema)`);
  }

  app.get("/api/documents/:id/extraction-status", isAuthenticated, async (req: any, res) => {
    try {
      const documentId = parseInt(req.params.id, 10);
      const userId = req.user?.claims?.sub;
      
      // Check document access
      if (userId && !(await canUserAccessDocument(userId, documentId))) {
        res.status(403).json({ error: "Access denied to this document" });
        return;
      }
      
      const [document] = await db.select().from(documents).where(eq(documents.id, documentId));
      
      if (!document) {
        res.status(404).json({ error: "Document not found" });
        return;
      }

      res.json({
        status: document.extractionStatus,
        error: document.extractionError,
        lastExtractedAt: document.lastExtractedAt,
      });
    } catch (error) {
      console.error("Error getting extraction status:", error);
      res.status(500).json({ error: "Failed to get extraction status" });
    }
  });

  app.post("/api/documents/:id/retry-extraction", isAuthenticated, async (req: any, res) => {
    try {
      const documentId = parseInt(req.params.id, 10);
      const userId = req.user?.claims?.sub;
      
      // Check document access
      if (userId && !(await canUserAccessDocument(userId, documentId))) {
        res.status(403).json({ error: "Access denied to this document" });
        return;
      }
      
      const [document] = await db.select().from(documents).where(eq(documents.id, documentId));
      
      if (!document) {
        res.status(404).json({ error: "Document not found" });
        return;
      }

      if (document.extractionStatus !== "extracting") {
        res.status(400).json({ error: "Document is not currently extracting" });
        return;
      }

      if (document.extractionJobId) {
        try {
          const status = await pollExtractionStatus(document.extractionJobId);
          
          if (status.status.toLowerCase() === "succeeded" && status.result) {
            const jsonPath = `${document.azureFolderName}/extraction-results.json`;
            await uploadJsonToBlob(jsonPath, status.result as object);
            
            const existingCategories = await db.select()
              .from(extractedCategories)
              .where(eq(extractedCategories.documentId, documentId));
            
            // Get all field IDs to clear audit log references before deletion
            const retryFieldIdsToDelete: number[] = [];
            for (const category of existingCategories) {
              const categoryFields = await db.select({ id: extractedFields.id })
                .from(extractedFields)
                .where(eq(extractedFields.categoryId, category.id));
              retryFieldIdsToDelete.push(...categoryFields.map(f => f.id));
            }
            
            // Clear field references in audit log (set to NULL, preserving history)
            if (retryFieldIdsToDelete.length > 0) {
              await db.update(fieldAuditLog)
                .set({ fieldId: null })
                .where(inArray(fieldAuditLog.fieldId, retryFieldIdsToDelete));
            }
            
            for (const category of existingCategories) {
              await db.delete(extractedFields)
                .where(eq(extractedFields.categoryId, category.id));
            }
            await db.delete(extractedCategories)
              .where(eq(extractedCategories.documentId, documentId));

            const extractedData = await readJsonFromBlob(jsonPath);
            if (extractedData) {
              const analyzerToUse = document.analyzerType || "CRE_TEST_IA";
              await upsertFieldSchemaDefinitions(analyzerToUse);
              await saveExtractedDataToDb(documentId, extractedData, analyzerToUse);
            }
            
            // Calculate extraction duration from database timestamp
            let extractionDurationMs: number | undefined;
            if (document.extractionStartedAt) {
              extractionDurationMs = Date.now() - new Date(document.extractionStartedAt).getTime();
            }
            
            // Get page count from extraction result
            const pageCount = extractedData?.pageCount || null;
            
            // Get the current document and file order to track extraction version
            const newExtractionVersion = (document.extractionVersion ?? 0) + 1;
            
            // Get the current file order
            const savedFileOrder = await db.select()
              .from(documentFiles)
              .where(eq(documentFiles.documentId, documentId))
              .orderBy(documentFiles.sortOrder);
            const fileOrderArray = savedFileOrder.map(f => f.blobPath);
            
            await db.update(documents)
              .set({ 
                extractionStatus: "extracted",
                extractionError: null,
                lastExtractedAt: new Date().toISOString(),
                extractionJobId: null,
                extractionDurationMs,
                pageCount,
                updatedAt: getCurrentTimestamp(),
                // Intelligent extraction tracking (was missing before!)
                hasExtracted: true,
                extractionVersion: newExtractionVersion,
                lastExtractedFileOrder: fileOrderArray,
              })
              .where(eq(documents.id, documentId));
            
            // Mark all files as extracted in this version
            await db.update(documentFiles)
              .set({ extractedInVersion: newExtractionVersion })
              .where(eq(documentFiles.documentId, documentId));
              
            console.log(`Retry extraction completed for document ${documentId}, version: ${newExtractionVersion}`);
              
            res.json({ success: true, status: "extracted", message: "Extraction completed successfully" });
            return;
          } else if (status.status.toLowerCase() === "failed") {
            await db.update(documents)
              .set({ 
                extractionStatus: "error",
                extractionError: status.error || "Extraction failed",
                extractionJobId: null,
                updatedAt: getCurrentTimestamp(),
              })
              .where(eq(documents.id, documentId));
            res.json({ success: false, status: "error", message: status.error || "Extraction failed" });
            return;
          } else {
            res.json({ success: true, status: status.status, message: "Extraction still in progress" });
            return;
          }
        } catch (pollError) {
          console.error("Error polling extraction status:", pollError);
          await db.update(documents)
            .set({ 
              extractionStatus: "error",
              extractionError: pollError instanceof Error ? pollError.message : "Failed to check extraction status",
              extractionJobId: null,
              updatedAt: getCurrentTimestamp(),
            })
            .where(eq(documents.id, documentId));
          res.json({ success: false, status: "error", message: "Failed to check extraction status" });
          return;
        }
      }

      await db.update(documents)
        .set({ 
          extractionStatus: "error",
          extractionError: "No extraction job found - please restart extraction",
          extractionJobId: null,
          updatedAt: getCurrentTimestamp(),
        })
        .where(eq(documents.id, documentId));
      res.json({ success: false, status: "error", message: "No extraction job found" });
    } catch (error) {
      console.error("Error retrying extraction:", error);
      res.status(500).json({ error: "Failed to retry extraction" });
    }
  });

  // Bulk operations endpoints
  app.post("/api/documents/bulk-delete", isAuthenticated, async (req: any, res) => {
    try {
      const { ids } = req.body;
      const userId = req.user?.claims?.sub;
      
      if (!Array.isArray(ids) || ids.length === 0) {
        res.status(400).json({ error: "ids array is required" });
        return;
      }
      
      // Filter to only documents user can access
      const accessibleIds: number[] = [];
      for (const id of ids) {
        if (!userId || await canUserAccessDocument(userId, id)) {
          accessibleIds.push(id);
        }
      }
      
      let deleted = 0;
      for (const documentId of accessibleIds) {
        const [document] = await db.select().from(documents).where(eq(documents.id, documentId));
        
        if (!document) continue;
        
        // Delete blobs from Azure
        if (document.azureFolderName) {
          const folderPath = document.azureFolderName + "/";
          const blobs = await listBlobsInFolder(folderPath);
          for (const blob of blobs) {
            await deleteBlob(blob.name);
          }
        }
        
        // Delete extracted data
        const categories = await db.select()
          .from(extractedCategories)
          .where(eq(extractedCategories.documentId, documentId));
        
        // Get all field IDs to clear audit log references before deletion
        const bulkDeleteFieldIds: number[] = [];
        for (const category of categories) {
          const categoryFields = await db.select({ id: extractedFields.id })
            .from(extractedFields)
            .where(eq(extractedFields.categoryId, category.id));
          bulkDeleteFieldIds.push(...categoryFields.map(f => f.id));
        }
        
        // Clear field references in audit log and delete audit log entries for this document
        if (bulkDeleteFieldIds.length > 0) {
          await db.update(fieldAuditLog)
            .set({ fieldId: null })
            .where(inArray(fieldAuditLog.fieldId, bulkDeleteFieldIds));
        }
        // Delete audit log entries for this document (since document is being deleted)
        await db.delete(fieldAuditLog)
          .where(eq(fieldAuditLog.documentId, documentId));
        
        for (const category of categories) {
          await db.delete(extractedFields)
            .where(eq(extractedFields.categoryId, category.id));
        }
        await db.delete(extractedCategories)
          .where(eq(extractedCategories.documentId, documentId));
        
        // Delete files
        await db.delete(documentFiles)
          .where(eq(documentFiles.documentId, documentId));
        
        // Delete document
        await db.delete(documents)
          .where(eq(documents.id, documentId));
        
        deleted++;
      }
      
      res.json({ success: true, deleted });
    } catch (error) {
      console.error("Error bulk deleting documents:", error);
      res.status(500).json({ error: "Failed to bulk delete documents" });
    }
  });

  app.post("/api/documents/bulk-extract", isAuthenticated, async (req: any, res) => {
    try {
      const { ids } = req.body;
      const userId = req.user?.claims?.sub;
      
      if (!Array.isArray(ids) || ids.length === 0) {
        res.status(400).json({ error: "ids array is required" });
        return;
      }
      
      if (!process.env.FOUNDRY_DOMAIN || !process.env.FOUNDRY_API_KEY) {
        res.status(500).json({ error: "Azure Content Understanding credentials not configured" });
        return;
      }
      
      if (!process.env.AZURE_STORAGE_CONNECTION_STRING) {
        res.status(500).json({ error: "Azure Storage credentials not configured" });
        return;
      }
      
      // Filter to only documents user can access
      const accessibleIds: number[] = [];
      for (const id of ids) {
        if (!userId || await canUserAccessDocument(userId, id)) {
          accessibleIds.push(id);
        }
      }
      
      let started = 0;
      let skipped = 0;
      let errored = 0;
      
      for (const documentId of accessibleIds) {
        const [document] = await db.select().from(documents).where(eq(documents.id, documentId));
        
        if (!document) {
          skipped++;
          continue;
        }
        
        // Skip if already extracting
        if (document.extractionStatus === "extracting") {
          skipped++;
          continue;
        }
        
        // Skip if no Azure folder
        if (!document.azureFolderName) {
          skipped++;
          continue;
        }
        
        // Check if has analyzer type
        if (!document.analyzerType) {
          skipped++;
          continue;
        }
        
        // Skip documents that already have extraction data - updates should be one at a time
        // Bulk extract is only for first-time extractions
        if (document.hasExtracted) {
          skipped++;
          continue;
        }
        
        // Check if has PDF files
        const folderPath = document.azureFolderName + "/";
        const blobs = await listBlobsInFolder(folderPath);
        const pdfBlobs = blobs
          .filter(b => b.name.toLowerCase().endsWith(".pdf") && !b.name.toLowerCase().includes("combined"))
          .map(b => b.name);
        
        if (pdfBlobs.length === 0) {
          skipped++;
          continue;
        }
        
        // Get saved file order from database to ensure correct combination order
        const savedFileOrder = await db.select().from(documentFiles)
          .where(eq(documentFiles.documentId, documentId))
          .orderBy(documentFiles.sortOrder);
        
        // Build ordered file list with file info for combining
        let orderedFiles: FileInfo[];
        if (savedFileOrder.length > 0) {
          const fileInfoMap = new Map(savedFileOrder.map(f => [f.blobPath, { blobPath: f.blobPath, fileName: f.fileName }]));
          const orderMap = new Map(savedFileOrder.map((f, idx) => [f.blobPath, f.sortOrder ?? idx]));
          orderedFiles = [...pdfBlobs]
            .sort((a, b) => {
              const orderA = orderMap.get(a) ?? 999999;
              const orderB = orderMap.get(b) ?? 999999;
              return orderA - orderB;
            })
            .map(blobPath => fileInfoMap.get(blobPath) || { blobPath, fileName: blobPath.split('/').pop() || blobPath });
        } else {
          orderedFiles = pdfBlobs.map(blobPath => ({ blobPath, fileName: blobPath.split('/').pop() || blobPath }));
        }
        
        try {
          // Mark as extracting
          await db.update(documents)
            .set({ 
              extractionStatus: "extracting",
              extractionError: null,
              extractionStartedAt: getCurrentTimestamp(),
              updatedAt: getCurrentTimestamp(),
            })
            .where(eq(documents.id, documentId));
          
          // Combine PDFs with timing
          const combineStartTime = Date.now();
          const combineResult = await combinePdfs(orderedFiles);
          const combinedPath = `${document.azureFolderName}/combined.pdf`;
          await uploadFileToBlob(combinedPath, combineResult.buffer, "application/pdf");
          const combineDurationMs = Date.now() - combineStartTime;
          
          // Update document with combined path and page mapping
          await db.update(documents)
            .set({ 
              azureBlobPath: combinedPath, 
              combineDurationMs,
              pageCount: combineResult.totalPages,
              filePageMapping: combineResult.pageMapping,
              updatedAt: getCurrentTimestamp(),
            })
            .where(eq(documents.id, documentId));
          
          // Update individual file page counts
          for (const mapping of combineResult.pageMapping) {
            await db.update(documentFiles)
              .set({ pageCount: mapping.pageCount })
              .where(and(
                eq(documentFiles.documentId, documentId),
                eq(documentFiles.blobPath, mapping.blobPath)
              ));
          }
          
          // Start extraction with timing
          const extractionStartTime = Date.now();
          const { operationLocation } = await startExtraction(combinedPath, document.analyzerType);
          
          await db.update(documents)
            .set({ extractionJobId: operationLocation, updatedAt: getCurrentTimestamp() })
            .where(eq(documents.id, documentId));
          
          // Start background polling (don't await)
          runExtractionPolling(documentId, operationLocation, document.azureFolderName, extractionStartTime);
          
          started++;
        } catch (error) {
          console.error(`Error starting extraction for document ${documentId}:`, error);
          await db.update(documents)
            .set({ 
              extractionStatus: "error", 
              extractionError: error instanceof Error ? error.message : "Unknown error",
              updatedAt: getCurrentTimestamp(),
            })
            .where(eq(documents.id, documentId));
          errored++;
        }
      }
      
      res.json({ success: errored === 0, started, skipped, errored });
    } catch (error) {
      console.error("Error bulk extracting documents:", error);
      res.status(500).json({ error: "Failed to bulk extract documents" });
    }
  });

  app.post("/api/documents/bulk-publish", isAuthenticated, async (req: any, res) => {
    try {
      const { ids } = req.body;
      const userId = req.user?.claims?.sub;
      
      if (!Array.isArray(ids) || ids.length === 0) {
        res.status(400).json({ error: "ids array is required" });
        return;
      }
      
      // Filter to only documents user can access
      const accessibleIds: number[] = [];
      for (const id of ids) {
        if (!userId || await canUserAccessDocument(userId, id)) {
          accessibleIds.push(id);
        }
      }
      
      let published = 0;
      let skipped = 0;
      
      for (const documentId of accessibleIds) {
        const [document] = await db.select().from(documents).where(eq(documents.id, documentId));
        
        if (!document) {
          skipped++;
          continue;
        }
        
        // Skip if not extracted
        if (document.extractionStatus !== "extracted") {
          skipped++;
          continue;
        }
        
        // Skip if already published
        if (document.reviewCompleted) {
          skipped++;
          continue;
        }
        
        // Publish
        await db.update(documents)
          .set({ 
            reviewCompleted: true,
            updatedAt: getCurrentTimestamp(),
          })
          .where(eq(documents.id, documentId));
        
        published++;
      }
      
      res.json({ success: true, published, skipped });
    } catch (error) {
      console.error("Error bulk publishing documents:", error);
      res.status(500).json({ error: "Failed to bulk publish documents" });
    }
  });

  /**
   * POST /api/documents/bulk-move - Move multiple documents to a folder
   */
  app.post("/api/documents/bulk-move", isAuthenticated, async (req: any, res) => {
    try {
      const { ids, folderId } = req.body;
      const userId = req.user?.claims?.sub;
      
      if (!userId) {
        res.status(401).json({ error: "Unauthorized" });
        return;
      }
      
      if (!Array.isArray(ids) || ids.length === 0) {
        res.status(400).json({ error: "ids array is required" });
        return;
      }
      
      // Verify user exists in database
      const [dbUser] = await db.select().from(users).where(eq(users.id, userId));
      if (!dbUser) {
        res.status(401).json({ error: "User not found" });
        return;
      }
      
      // Verify folder exists and get its projectId if specified
      let targetFolder: typeof folders.$inferSelect | null = null;
      if (folderId !== null) {
        const [folder] = await db.select().from(folders).where(eq(folders.id, folderId));
        if (!folder) {
          res.status(404).json({ error: "Target folder not found" });
          return;
        }
        targetFolder = folder;
        
        // Verify user has access to the folder's project (unless super admin)
        if (dbUser.role !== "super_admin") {
          const [projectAccess] = await db.select().from(userProjectAccess)
            .where(and(
              eq(userProjectAccess.userId, dbUser.id),
              eq(userProjectAccess.projectId, targetFolder.projectId)
            ));
          if (!projectAccess) {
            res.status(403).json({ error: "Access denied to target folder's project" });
            return;
          }
        }
      }
      
      // Filter to only documents user can access
      const accessibleIds: number[] = [];
      for (const id of ids) {
        if (await canUserAccessDocument(userId, id)) {
          accessibleIds.push(id);
        }
      }
      
      let moved = 0;
      let skipped = 0;
      
      for (const documentId of accessibleIds) {
        const [document] = await db.select().from(documents).where(eq(documents.id, documentId));
        
        if (!document) {
          skipped++;
          continue;
        }
        
        // Ensure folder projectId matches document projectId (if moving to a folder)
        if (targetFolder && document.projectId !== targetFolder.projectId) {
          skipped++;
          continue;
        }
        
        await db.update(documents)
          .set({ 
            folderId: folderId,
            updatedAt: getCurrentTimestamp(),
          })
          .where(eq(documents.id, documentId));
        moved++;
      }
      
      res.json({ success: true, moved, skipped });
    } catch (error) {
      console.error("Error bulk moving documents:", error);
      res.status(500).json({ error: "Failed to bulk move documents" });
    }
  });

  app.post("/api/documents/bulk-export", isAuthenticated, async (req: any, res) => {
    try {
      const { ids } = req.body;
      const userId = req.user?.claims?.sub;
      
      if (!Array.isArray(ids) || ids.length === 0) {
        res.status(400).json({ error: "ids array is required" });
        return;
      }
      
      // Filter to only documents user can access
      const accessibleIds: number[] = [];
      for (const id of ids) {
        if (!userId || await canUserAccessDocument(userId, id)) {
          accessibleIds.push(id);
        }
      }
      
      if (accessibleIds.length === 0) {
        res.status(403).json({ error: "No accessible documents in selection" });
        return;
      }
      
      // Derive client/project names server-side from the first accessible document's project
      let clientName: string | undefined;
      let projectName: string | undefined;
      
      const firstDoc = await db.select().from(documents).where(eq(documents.id, accessibleIds[0]));
      if (firstDoc.length > 0 && firstDoc[0].projectId) {
        const project = await db.select().from(projects).where(eq(projects.id, firstDoc[0].projectId));
        if (project.length > 0) {
          projectName = project[0].name;
          const client = await db.select().from(clients).where(eq(clients.id, project[0].clientId));
          if (client.length > 0) {
            clientName = client[0].name;
          }
        }
      }
      
      // Pass derived context for filename generation (use accessibleIds)
      const files = await generateBulkExportZip(accessibleIds, { clientName, projectName });
      
      if (files.length === 0) {
        res.status(400).json({ error: "No extracted documents found in selection" });
        return;
      }
      
      if (files.length === 1) {
        res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
        res.setHeader("Content-Disposition", `attachment; filename="${files[0].filename}"`);
        res.send(files[0].buffer);
        return;
      }
      
      // Build zip filename with context
      const sanitize = (s: string) => s.replace(/[^a-zA-Z0-9\s]/g, '').replace(/\s+/g, '_');
      const zipNameParts: string[] = [];
      if (clientName) zipNameParts.push(sanitize(clientName));
      if (projectName) zipNameParts.push(sanitize(projectName));
      zipNameParts.push('extracted_data_export');
      const zipFilename = zipNameParts.join('_') + '.zip';
      
      res.setHeader("Content-Type", "application/zip");
      res.setHeader("Content-Disposition", `attachment; filename="${zipFilename}"`);
      
      const archive = archiver("zip", { zlib: { level: 9 } });
      archive.pipe(res);
      
      for (const file of files) {
        archive.append(file.buffer, { name: file.filename });
      }
      
      await archive.finalize();
    } catch (error) {
      console.error("Error bulk exporting documents:", error);
      res.status(500).json({ error: "Failed to bulk export documents" });
    }
  });

  // Reports API - Get status report data for projects (super admin only)
  app.get("/api/reports/status", isAuthenticated, async (req: any, res) => {
    try {
      // Super admin access required for reports
      const userId = req.user?.claims?.sub;
      const accessInfo = await getUserAccessInfo(userId);
      if (!accessInfo.isSuperAdmin) {
        res.status(403).json({ error: "Super admin access required for reports" });
        return;
      }
      
      const projectIdsParam = req.query.projectIds as string;
      
      if (!projectIdsParam) {
        res.status(400).json({ error: "projectIds query parameter is required" });
        return;
      }
      
      const projectIds = projectIdsParam.split(",").map(id => parseInt(id, 10)).filter(id => !isNaN(id));
      
      if (projectIds.length === 0) {
        res.status(400).json({ error: "At least one valid projectId is required" });
        return;
      }
      
      // Get all documents for the selected projects using parameterized query
      // Filter by current environment to prevent dev/prod data mixing
      const currentEnv = getAppEnvironment();
      const docs = await db.select().from(documents).where(
        and(
          inArray(documents.projectId, projectIds),
          eq(documents.environment, currentEnv)
        )
      );
      
      // Get project and client names for each document
      const projectMap = new Map<number, { name: string; clientId: number }>();
      const clientMap = new Map<number, string>();
      
      const allProjects = await db.select().from(projects);
      const allClients = await db.select().from(clients);
      
      for (const project of allProjects) {
        projectMap.set(project.id, { name: project.name, clientId: project.clientId });
      }
      
      for (const client of allClients) {
        clientMap.set(client.id, client.name);
      }
      
      // Batch fetch all fields for all documents to avoid N+1 queries
      const docIds = docs.map(d => d.id);
      const allFields = docIds.length > 0 
        ? await db.select().from(extractedFields).where(inArray(extractedFields.documentId, docIds))
        : [];
      
      // Group fields by document ID for quick lookup
      const fieldsByDocId = new Map<number, typeof allFields>();
      for (const field of allFields) {
        const docFields = fieldsByDocId.get(field.documentId) || [];
        docFields.push(field);
        fieldsByDocId.set(field.documentId, docFields);
      }
      
      // Build report data with field metrics
      const reportData = docs.map((doc) => {
        const fields = fieldsByDocId.get(doc.id) || [];
        
        // Use the new accuracy metrics that categorize modified fields
        const metrics = calculateFieldAccuracyMetrics(fields);
        const { totalFields, correctFields, partialFields, wrongFields, naFields, aiAccuracy } = metrics;
        
        // Processing time: time from extraction started to extraction completed
        let processingTimeSeconds: number | null = null;
        if (doc.extractionStartedAt && doc.lastExtractedAt) {
          const startTime = new Date(doc.extractionStartedAt).getTime();
          const endTime = new Date(doc.lastExtractedAt).getTime();
          processingTimeSeconds = Math.round((endTime - startTime) / 1000);
        }
        
        const project = doc.projectId ? projectMap.get(doc.projectId) : null;
        const projectName = project?.name;
        const clientName = project?.clientId ? clientMap.get(project.clientId) : undefined;
        
        return {
          id: doc.id,
          name: doc.name,
          analyzerType: doc.analyzerType,
          reviewCompleted: doc.reviewCompleted ?? false,
          extractionStatus: doc.extractionStatus ?? "none",
          extractionStartedAt: doc.extractionStartedAt,
          lastExtractedAt: doc.lastExtractedAt,
          createdAt: doc.createdAt,
          updatedAt: doc.updatedAt,
          createdBy: doc.createdBy,
          pageCount: doc.pageCount,
          totalReviewTimeSeconds: doc.totalReviewTimeSeconds ?? 0,
          projectId: doc.projectId,
          projectName,
          clientName,
          totalFields,
          correctFields,
          partialFields,
          wrongFields,
          naFields,
          aiAccuracy,
          processingTimeSeconds,
          uploadDurationMs: doc.uploadDurationMs,
          combineDurationMs: doc.combineDurationMs,
          extractionDurationMs: doc.extractionDurationMs,
        };
      });
      
      res.json(reportData);
    } catch (error) {
      console.error("Error fetching status report data:", error);
      res.status(500).json({ error: "Failed to fetch status report data" });
    }
  });

  // Reports API - Export status report as Excel (super admin only)
  app.get("/api/reports/status/export", isAuthenticated, async (req: any, res) => {
    try {
      // Super admin access required for reports
      const userId = req.user?.claims?.sub;
      const accessInfo = await getUserAccessInfo(userId);
      if (!accessInfo.isSuperAdmin) {
        res.status(403).json({ error: "Super admin access required for reports" });
        return;
      }
      
      const allClients = req.query.all === "true";
      const projectIdsParam = req.query.projectIds as string;
      
      // Filter by current environment to prevent dev/prod data mixing
      const currentEnv = getAppEnvironment();
      let docs: any[];
      let filename: string;
      
      if (allClients) {
        // Super admin requesting ALL clients' data
        docs = await db.select().from(documents).where(
          eq(documents.environment, currentEnv)
        );
        
        if (docs.length === 0) {
          res.status(400).json({ error: "No documents found" });
          return;
        }
        
        const timestamp = new Date().toISOString().split('T')[0];
        filename = `all_clients_status_report_${timestamp}.xlsx`;
      } else {
        // Standard export by project IDs
        if (!projectIdsParam) {
          res.status(400).json({ error: "projectIds query parameter is required" });
          return;
        }
        
        const projectIds = projectIdsParam.split(",").map(id => parseInt(id, 10)).filter(id => !isNaN(id));
        
        if (projectIds.length === 0) {
          res.status(400).json({ error: "At least one valid projectId is required" });
          return;
        }
        
        // Get all documents for the selected projects using parameterized query
        docs = await db.select().from(documents).where(
          and(
            inArray(documents.projectId, projectIds),
            eq(documents.environment, currentEnv)
          )
        );
        
        if (docs.length === 0) {
          res.status(400).json({ error: "No documents found for selected projects" });
          return;
        }
        
        // Get client/project names for filename
        let clientName: string | undefined;
        let projectName: string | undefined;
        
        if (projectIds.length === 1) {
          const project = await db.select().from(projects).where(eq(projects.id, projectIds[0]));
          if (project.length > 0) {
            projectName = project[0].name;
            const client = await db.select().from(clients).where(eq(clients.id, project[0].clientId));
            if (client.length > 0) {
              clientName = client[0].name;
            }
          }
        } else {
          // Multiple projects - use first project's client
          const firstProject = await db.select().from(projects).where(eq(projects.id, projectIds[0]));
          if (firstProject.length > 0) {
            const client = await db.select().from(clients).where(eq(clients.id, firstProject[0].clientId));
            if (client.length > 0) {
              clientName = client[0].name;
            }
          }
        }
        
        const timestamp = new Date().toISOString().split('T')[0];
        const sanitize = (s: string) => s.replace(/[^a-zA-Z0-9\s]/g, '').replace(/\s+/g, '_');
        const nameParts: string[] = [];
        if (clientName) nameParts.push(sanitize(clientName));
        if (projectName) nameParts.push(sanitize(projectName));
        nameParts.push('status_report');
        nameParts.push(timestamp);
        filename = nameParts.join('_') + '.xlsx';
      }
      
      const docIds = docs.map(d => d.id);
      const workbook = await generateStatusReportWorkbook(docIds);
      const buffer = await workbook.xlsx.writeBuffer();
      
      res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      res.setHeader("Content-Disposition", `attachment; filename="${filename}"`);
      res.send(buffer);
    } catch (error) {
      console.error("Error exporting status report:", error);
      res.status(500).json({ error: "Failed to export status report" });
    }
  });

  app.post("/api/export/status-report", async (req, res) => {
    try {
      const { ids } = req.body;
      
      if (!Array.isArray(ids) || ids.length === 0) {
        res.status(400).json({ error: "ids array is required" });
        return;
      }
      
      // Derive client/project names server-side from the first document's project
      let clientName: string | undefined;
      let projectName: string | undefined;
      
      const firstDoc = await db.select().from(documents).where(eq(documents.id, ids[0]));
      if (firstDoc.length > 0 && firstDoc[0].projectId) {
        const project = await db.select().from(projects).where(eq(projects.id, firstDoc[0].projectId));
        if (project.length > 0) {
          projectName = project[0].name;
          const client = await db.select().from(clients).where(eq(clients.id, project[0].clientId));
          if (client.length > 0) {
            clientName = client[0].name;
          }
        }
      }
      
      const workbook = await generateStatusReportWorkbook(ids);
      
      const buffer = await workbook.xlsx.writeBuffer();
      
      const timestamp = new Date().toISOString().split('T')[0];
      
      // Build filename with derived client/project context
      const sanitize = (s: string) => s.replace(/[^a-zA-Z0-9\s]/g, '').replace(/\s+/g, '_');
      const nameParts: string[] = [];
      if (clientName) nameParts.push(sanitize(clientName));
      if (projectName) nameParts.push(sanitize(projectName));
      nameParts.push('status_report');
      nameParts.push(timestamp);
      const filename = nameParts.join('_') + '.xlsx';
      
      res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      res.setHeader("Content-Disposition", `attachment; filename="${filename}"`);
      res.send(buffer);
    } catch (error) {
      console.error("Error generating status report:", error);
      res.status(500).json({ error: "Failed to generate status report" });
    }
  });

  // Field Accuracy Analysis API - Get field-level accuracy statistics (super admin only)
  app.get("/api/reports/field-accuracy", isAuthenticated, async (req: any, res) => {
    try {
      // Super admin access required
      const userId = req.user?.claims?.sub;
      const accessInfo = await getUserAccessInfo(userId);
      if (!accessInfo.isSuperAdmin) {
        res.status(403).json({ error: "Super admin access required for field accuracy reports" });
        return;
      }
      
      const analyzerType = req.query.analyzerType as string | undefined;
      const projectIdsParam = req.query.projectIds as string | undefined;
      const documentIdsParam = req.query.documentIds as string | undefined;
      const allData = req.query.all === "true";
      
      // Filter by current environment
      const currentEnv = getAppEnvironment();
      
      // Build document filter conditions
      let docFilter: any;
      
      if (allData) {
        // All documents in current environment
        docFilter = eq(documents.environment, currentEnv);
      } else if (documentIdsParam) {
        // Specific documents
        const documentIds = documentIdsParam.split(",").map(id => parseInt(id, 10)).filter(id => !isNaN(id));
        if (documentIds.length === 0) {
          res.status(400).json({ error: "At least one valid documentId is required" });
          return;
        }
        docFilter = and(
          inArray(documents.id, documentIds),
          eq(documents.environment, currentEnv)
        );
      } else if (projectIdsParam) {
        // Documents from specific projects
        const projectIds = projectIdsParam.split(",").map(id => parseInt(id, 10)).filter(id => !isNaN(id));
        if (projectIds.length === 0) {
          res.status(400).json({ error: "At least one valid projectId is required" });
          return;
        }
        docFilter = and(
          inArray(documents.projectId, projectIds),
          eq(documents.environment, currentEnv)
        );
      } else {
        res.status(400).json({ error: "Must provide projectIds, documentIds, or all=true" });
        return;
      }
      
      // Add analyzer type filter if provided
      if (analyzerType) {
        docFilter = and(docFilter, eq(documents.analyzerType, analyzerType));
      }
      
      // Get matching documents
      const matchingDocs = await db.select({
        id: documents.id,
        analyzerType: documents.analyzerType,
        projectId: documents.projectId,
      }).from(documents).where(docFilter);
      
      if (matchingDocs.length === 0) {
        res.json({ stats: [], summary: { totalDocuments: 0, totalFields: 0 } });
        return;
      }
      
      const docIds = matchingDocs.map(d => d.id);
      
      // Get all fields for these documents with their categories
      const fields = await db.select({
        id: extractedFields.id,
        documentId: extractedFields.documentId,
        name: extractedFields.name,
        label: extractedFields.label,
        category: extractedFields.category,
        fieldType: extractedFields.fieldType,
        confidence: extractedFields.confidence,
        confirmed: extractedFields.confirmed,
        userModified: extractedFields.userModified,
        isNA: extractedFields.isNA,
        value: extractedFields.value,
        originalValue: extractedFields.originalValue,
      }).from(extractedFields).where(inArray(extractedFields.documentId, docIds));
      
      // Build analyzer type map from documents
      const docAnalyzerMap = new Map<number, string>();
      for (const doc of matchingDocs) {
        if (doc.analyzerType) {
          docAnalyzerMap.set(doc.id, doc.analyzerType);
        }
      }
      
      // Aggregate statistics by analyzer type -> category -> field name
      interface FieldStats {
        analyzerType: string;
        category: string;
        fieldName: string;
        fieldLabel: string;
        fieldType: string;
        totalOccurrences: number;
        confirmedCount: number;
        modifiedCount: number;
        naCount: number;
        confirmedUnmodifiedCount: number;
        totalConfidence: number;
        confidenceCount: number;
        accuracyRate: number | null;
        modificationRate: number | null;
        avgConfidence: number | null;
      }
      
      // Key: analyzerType|category|fieldName
      const statsMap = new Map<string, FieldStats>();
      
      for (const field of fields) {
        const analyzerType = docAnalyzerMap.get(field.documentId) || "unknown";
        const key = `${analyzerType}|${field.category}|${field.name}`;
        
        let stats = statsMap.get(key);
        if (!stats) {
          stats = {
            analyzerType,
            category: field.category,
            fieldName: field.name,
            fieldLabel: field.label || field.name,
            fieldType: field.fieldType || "string",
            totalOccurrences: 0,
            confirmedCount: 0,
            modifiedCount: 0,
            naCount: 0,
            confirmedUnmodifiedCount: 0,
            totalConfidence: 0,
            confidenceCount: 0,
            accuracyRate: null,
            modificationRate: null,
            avgConfidence: null,
          };
          statsMap.set(key, stats);
        }
        
        stats.totalOccurrences++;
        
        if (field.isNA) {
          stats.naCount++;
        } else {
          if (field.confirmed) {
            stats.confirmedCount++;
            if (!field.userModified) {
              stats.confirmedUnmodifiedCount++;
            }
          }
          if (field.userModified) {
            stats.modifiedCount++;
          }
          if (field.confidence !== null && field.confidence !== undefined) {
            stats.totalConfidence += field.confidence;
            stats.confidenceCount++;
          }
        }
      }
      
      // Calculate rates
      const statsArray: FieldStats[] = [];
      const statsValues = Array.from(statsMap.values());
      for (let i = 0; i < statsValues.length; i++) {
        const stats = statsValues[i];
        const applicableFields = stats.totalOccurrences - stats.naCount;
        if (applicableFields > 0) {
          stats.accuracyRate = (stats.confirmedUnmodifiedCount / applicableFields) * 100;
          stats.modificationRate = (stats.modifiedCount / applicableFields) * 100;
        }
        if (stats.confidenceCount > 0) {
          stats.avgConfidence = stats.totalConfidence / stats.confidenceCount;
        }
        statsArray.push(stats);
      }
      
      // Sort by analyzer type, category, field name
      statsArray.sort((a, b) => {
        if (a.analyzerType !== b.analyzerType) return a.analyzerType.localeCompare(b.analyzerType);
        if (a.category !== b.category) return a.category.localeCompare(b.category);
        return a.fieldName.localeCompare(b.fieldName);
      });
      
      res.json({
        stats: statsArray,
        summary: {
          totalDocuments: matchingDocs.length,
          totalFields: fields.length,
          uniqueFields: statsArray.length,
        }
      });
    } catch (error) {
      console.error("Error fetching field accuracy data:", error);
      res.status(500).json({ error: "Failed to fetch field accuracy data" });
    }
  });

  // Field Accuracy Export API - Export field accuracy as Excel (super admin only)
  app.get("/api/reports/field-accuracy/export", isAuthenticated, async (req: any, res) => {
    try {
      // Super admin access required
      const userId = req.user?.claims?.sub;
      const accessInfo = await getUserAccessInfo(userId);
      if (!accessInfo.isSuperAdmin) {
        res.status(403).json({ error: "Super admin access required for field accuracy reports" });
        return;
      }
      
      const analyzerType = req.query.analyzerType as string | undefined;
      const projectIdsParam = req.query.projectIds as string | undefined;
      const documentIdsParam = req.query.documentIds as string | undefined;
      const allData = req.query.all === "true";
      
      // Filter by current environment
      const currentEnv = getAppEnvironment();
      
      // Build document filter conditions (same as above)
      let docFilter: any;
      
      if (allData) {
        docFilter = eq(documents.environment, currentEnv);
      } else if (documentIdsParam) {
        const documentIds = documentIdsParam.split(",").map(id => parseInt(id, 10)).filter(id => !isNaN(id));
        if (documentIds.length === 0) {
          res.status(400).json({ error: "At least one valid documentId is required" });
          return;
        }
        docFilter = and(
          inArray(documents.id, documentIds),
          eq(documents.environment, currentEnv)
        );
      } else if (projectIdsParam) {
        const projectIds = projectIdsParam.split(",").map(id => parseInt(id, 10)).filter(id => !isNaN(id));
        if (projectIds.length === 0) {
          res.status(400).json({ error: "At least one valid projectId is required" });
          return;
        }
        docFilter = and(
          inArray(documents.projectId, projectIds),
          eq(documents.environment, currentEnv)
        );
      } else {
        res.status(400).json({ error: "Must provide projectIds, documentIds, or all=true" });
        return;
      }
      
      if (analyzerType) {
        docFilter = and(docFilter, eq(documents.analyzerType, analyzerType));
      }
      
      // Get matching documents
      const matchingDocs = await db.select({
        id: documents.id,
        analyzerType: documents.analyzerType,
      }).from(documents).where(docFilter);
      
      if (matchingDocs.length === 0) {
        res.status(400).json({ error: "No documents found matching criteria" });
        return;
      }
      
      const docIds = matchingDocs.map(d => d.id);
      
      // Get all fields
      const fields = await db.select({
        id: extractedFields.id,
        documentId: extractedFields.documentId,
        name: extractedFields.name,
        label: extractedFields.label,
        category: extractedFields.category,
        fieldType: extractedFields.fieldType,
        confidence: extractedFields.confidence,
        confirmed: extractedFields.confirmed,
        userModified: extractedFields.userModified,
        isNA: extractedFields.isNA,
      }).from(extractedFields).where(inArray(extractedFields.documentId, docIds));
      
      // Build analyzer type map
      const docAnalyzerMap = new Map<number, string>();
      for (const doc of matchingDocs) {
        if (doc.analyzerType) {
          docAnalyzerMap.set(doc.id, doc.analyzerType);
        }
      }
      
      // Aggregate statistics
      interface FieldStats {
        analyzerType: string;
        category: string;
        fieldName: string;
        fieldLabel: string;
        fieldType: string;
        totalOccurrences: number;
        confirmedCount: number;
        modifiedCount: number;
        naCount: number;
        confirmedUnmodifiedCount: number;
        totalConfidence: number;
        confidenceCount: number;
      }
      
      const statsMap = new Map<string, FieldStats>();
      
      for (const field of fields) {
        const analyzerType = docAnalyzerMap.get(field.documentId) || "unknown";
        const key = `${analyzerType}|${field.category}|${field.name}`;
        
        let stats = statsMap.get(key);
        if (!stats) {
          stats = {
            analyzerType,
            category: field.category,
            fieldName: field.name,
            fieldLabel: field.label || field.name,
            fieldType: field.fieldType || "string",
            totalOccurrences: 0,
            confirmedCount: 0,
            modifiedCount: 0,
            naCount: 0,
            confirmedUnmodifiedCount: 0,
            totalConfidence: 0,
            confidenceCount: 0,
          };
          statsMap.set(key, stats);
        }
        
        stats.totalOccurrences++;
        
        if (field.isNA) {
          stats.naCount++;
        } else {
          if (field.confirmed) {
            stats.confirmedCount++;
            if (!field.userModified) {
              stats.confirmedUnmodifiedCount++;
            }
          }
          if (field.userModified) {
            stats.modifiedCount++;
          }
          if (field.confidence !== null && field.confidence !== undefined) {
            stats.totalConfidence += field.confidence;
            stats.confidenceCount++;
          }
        }
      }
      
      // Create Excel workbook
      const { default: ExcelJS } = await import("exceljs");
      const workbook = new ExcelJS.Workbook();
      const sheet = workbook.addWorksheet("Field Accuracy Analysis");
      
      // Headers
      sheet.columns = [
        { header: "Analyzer Type", key: "analyzerType", width: 25 },
        { header: "Category", key: "category", width: 20 },
        { header: "Field Name", key: "fieldName", width: 25 },
        { header: "Field Label", key: "fieldLabel", width: 30 },
        { header: "Field Type", key: "fieldType", width: 15 },
        { header: "Total Occurrences", key: "totalOccurrences", width: 18 },
        { header: "Confirmed", key: "confirmedCount", width: 12 },
        { header: "Modified", key: "modifiedCount", width: 12 },
        { header: "N/A", key: "naCount", width: 10 },
        { header: "Confirmed (Unmodified)", key: "confirmedUnmodifiedCount", width: 22 },
        { header: "Accuracy Rate %", key: "accuracyRate", width: 16 },
        { header: "Modification Rate %", key: "modificationRate", width: 18 },
        { header: "Avg Confidence", key: "avgConfidence", width: 15 },
      ];
      
      // Style header row
      const headerRow = sheet.getRow(1);
      headerRow.font = { bold: true };
      headerRow.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FFE0E0E0" },
      };
      
      // Sort and add data rows
      const statsArray = Array.from(statsMap.values()).sort((a, b) => {
        if (a.analyzerType !== b.analyzerType) return a.analyzerType.localeCompare(b.analyzerType);
        if (a.category !== b.category) return a.category.localeCompare(b.category);
        return a.fieldName.localeCompare(b.fieldName);
      });
      
      for (const stats of statsArray) {
        const applicableFields = stats.totalOccurrences - stats.naCount;
        const accuracyRate = applicableFields > 0 
          ? (stats.confirmedUnmodifiedCount / applicableFields) * 100 
          : null;
        const modificationRate = applicableFields > 0 
          ? (stats.modifiedCount / applicableFields) * 100 
          : null;
        const avgConfidence = stats.confidenceCount > 0 
          ? stats.totalConfidence / stats.confidenceCount 
          : null;
        
        sheet.addRow({
          analyzerType: stats.analyzerType,
          category: stats.category,
          fieldName: stats.fieldName,
          fieldLabel: stats.fieldLabel,
          fieldType: stats.fieldType,
          totalOccurrences: stats.totalOccurrences,
          confirmedCount: stats.confirmedCount,
          modifiedCount: stats.modifiedCount,
          naCount: stats.naCount,
          confirmedUnmodifiedCount: stats.confirmedUnmodifiedCount,
          accuracyRate: accuracyRate !== null ? Math.round(accuracyRate * 100) / 100 : "",
          modificationRate: modificationRate !== null ? Math.round(modificationRate * 100) / 100 : "",
          avgConfidence: avgConfidence !== null ? Math.round(avgConfidence * 1000) / 1000 : "",
        });
      }
      
      // Add summary sheet
      const summarySheet = workbook.addWorksheet("Summary");
      summarySheet.columns = [
        { header: "Metric", key: "metric", width: 30 },
        { header: "Value", key: "value", width: 20 },
      ];
      
      const summaryHeaderRow = summarySheet.getRow(1);
      summaryHeaderRow.font = { bold: true };
      
      summarySheet.addRow({ metric: "Total Documents Analyzed", value: matchingDocs.length });
      summarySheet.addRow({ metric: "Total Field Occurrences", value: fields.length });
      summarySheet.addRow({ metric: "Unique Field Types", value: statsArray.length });
      summarySheet.addRow({ metric: "Report Generated", value: new Date().toISOString() });
      if (analyzerType) {
        summarySheet.addRow({ metric: "Analyzer Type Filter", value: analyzerType });
      }
      
      const buffer = await workbook.xlsx.writeBuffer();
      
      const timestamp = new Date().toISOString().split('T')[0];
      const filename = analyzerType 
        ? `field_accuracy_${analyzerType}_${timestamp}.xlsx`
        : `field_accuracy_all_analyzers_${timestamp}.xlsx`;
      
      res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      res.setHeader("Content-Disposition", `attachment; filename="${filename}"`);
      res.send(buffer);
    } catch (error) {
      console.error("Error exporting field accuracy data:", error);
      res.status(500).json({ error: "Failed to export field accuracy data" });
    }
  });

  app.delete("/api/documents/:id", isAuthenticated, async (req: any, res) => {
    try {
      const documentId = parseInt(req.params.id, 10);
      const userId = req.user?.claims?.sub;
      
      // Check document access
      if (userId && !(await canUserAccessDocument(userId, documentId))) {
        res.status(403).json({ error: "Access denied to this document" });
        return;
      }
      
      const [document] = await db.select().from(documents).where(eq(documents.id, documentId));
      
      if (!document) {
        res.status(404).json({ error: "Document not found" });
        return;
      }

      if (document.azureFolderName) {
        const folderPath = document.azureFolderName + "/";
        const blobs = await listBlobsInFolder(folderPath);
        for (const blob of blobs) {
          await deleteBlob(blob.name);
        }
        console.log(`Deleted ${blobs.length} blobs from folder: ${folderPath}`);
      }

      const categories = await db.select()
        .from(extractedCategories)
        .where(eq(extractedCategories.documentId, documentId));
      
      // Get all field IDs to clear audit log references before deletion
      const deleteFieldIds: number[] = [];
      for (const category of categories) {
        const categoryFields = await db.select({ id: extractedFields.id })
          .from(extractedFields)
          .where(eq(extractedFields.categoryId, category.id));
        deleteFieldIds.push(...categoryFields.map(f => f.id));
      }
      
      // Clear field references in audit log before deletion
      if (deleteFieldIds.length > 0) {
        await db.update(fieldAuditLog)
          .set({ fieldId: null })
          .where(inArray(fieldAuditLog.fieldId, deleteFieldIds));
      }
      // Delete audit log entries for this document (since document is being deleted)
      await db.delete(fieldAuditLog)
        .where(eq(fieldAuditLog.documentId, documentId));
      
      for (const category of categories) {
        await db.delete(extractedFields)
          .where(eq(extractedFields.categoryId, category.id));
      }
      await db.delete(extractedCategories)
        .where(eq(extractedCategories.documentId, documentId));
      
      await db.delete(documentFiles)
        .where(eq(documentFiles.documentId, documentId));
      
      await db.delete(documents)
        .where(eq(documents.id, documentId));

      res.json({ success: true });
    } catch (error) {
      console.error("Error deleting document:", error);
      res.status(500).json({ error: "Failed to delete document" });
    }
  });

  app.patch("/api/documents/:id/files/rename", isAuthenticated, async (req: any, res) => {
    try {
      const documentId = parseInt(req.params.id, 10);
      const userId = req.user?.claims?.sub;
      
      // Check document access
      if (userId && !(await canUserAccessDocument(userId, documentId))) {
        res.status(403).json({ error: "Access denied to this document" });
        return;
      }
      
      const { blobPath, newFileName } = req.body;
      
      if (!blobPath || !newFileName) {
        res.status(400).json({ error: "blobPath and newFileName are required" });
        return;
      }

      const [document] = await db.select().from(documents).where(eq(documents.id, documentId));
      
      if (!document) {
        res.status(404).json({ error: "Document not found" });
        return;
      }

      // Check if a documentFile record exists for this blobPath
      const [existingFile] = await db.select().from(documentFiles)
        .where(and(
          eq(documentFiles.blobPath, blobPath),
          eq(documentFiles.documentId, documentId)
        ));

      if (existingFile) {
        // Update existing record
        await db.update(documentFiles)
          .set({ fileName: newFileName.trim() })
          .where(eq(documentFiles.id, existingFile.id));
      } else {
        // Create new record with display name override
        // Get max sortOrder for this document to ensure unique values
        const maxSortOrderResult = await db.select({ maxSort: sql<number>`COALESCE(MAX(sort_order), -1)` })
          .from(documentFiles)
          .where(eq(documentFiles.documentId, documentId));
        const nextSortOrder = (maxSortOrderResult[0]?.maxSort ?? -1) + 1;
        
        await db.insert(documentFiles).values({
          documentId,
          fileName: newFileName.trim(),
          blobPath,
          sortOrder: nextSortOrder,
          uploadedAt: new Date().toISOString(),
        });
      }

      // Update the document's updatedAt timestamp and updatedBy
      const updatedByName = await getUserDisplayName(req);
      await db.update(documents)
        .set({ updatedAt: getCurrentTimestamp(), updatedBy: updatedByName })
        .where(eq(documents.id, documentId));

      res.json({ success: true, fileName: newFileName.trim() });
    } catch (error) {
      console.error("Error renaming file:", error);
      res.status(500).json({ error: "Failed to rename file" });
    }
  });

  app.delete("/api/documents/:id/files", isAuthenticated, async (req: any, res) => {
    try {
      const documentId = parseInt(req.params.id, 10);
      const userId = req.user?.claims?.sub;
      
      // Check document access
      if (userId && !(await canUserAccessDocument(userId, documentId))) {
        res.status(403).json({ error: "Access denied to this document" });
        return;
      }
      
      const { blobPath } = req.body;
      
      if (!blobPath) {
        res.status(400).json({ error: "blobPath is required" });
        return;
      }

      const [document] = await db.select().from(documents).where(eq(documents.id, documentId));
      
      if (!document) {
        res.status(404).json({ error: "Document not found" });
        return;
      }

      // Delete only the specific file from Azure
      await deleteBlob(blobPath);
      console.log(`Deleted individual file: ${blobPath}`);

      // Delete the file record from the database
      await db.delete(documentFiles)
        .where(eq(documentFiles.blobPath, blobPath));
      console.log(`Deleted file record for: ${blobPath}`);
      
      // Update the document's updatedAt timestamp and updatedBy
      const updatedByName = await getUserDisplayName(req);
      await db.update(documents)
        .set({ updatedAt: getCurrentTimestamp(), updatedBy: updatedByName })
        .where(eq(documents.id, documentId));

      // Only delete combined.pdf if azureBlobPath actually points to a combined artifact
      // Sometimes azureBlobPath is set to the first source file when no combined.pdf exists
      if (document.azureBlobPath) {
        const isCombinedArtifact = document.azureBlobPath.toLowerCase().includes("combined");
        const isSameAsDeletedFile = document.azureBlobPath === blobPath;
        
        if (isCombinedArtifact && !isSameAsDeletedFile) {
          // Only delete if it's actually a combined PDF and not the file we just deleted
          await deleteBlob(document.azureBlobPath);
          console.log(`Deleted combined PDF: ${document.azureBlobPath}`);
        } else {
          console.log(`Skipping deletion of azureBlobPath (not a combined artifact or same as deleted file): ${document.azureBlobPath}`);
        }
        
        // Always clear the azureBlobPath since it needs regeneration
        await db.update(documents)
          .set({ azureBlobPath: null, updatedAt: getCurrentTimestamp(), updatedBy: updatedByName })
          .where(eq(documents.id, documentId));
      }

      res.json({ success: true });
    } catch (error) {
      console.error("Error deleting file:", error);
      res.status(500).json({ error: "Failed to delete file" });
    }
  });

  // =====================================================
  // USER MANAGEMENT ROUTES (Admin only)
  // =====================================================
  
  // Get all users with their access information
  app.get("/api/admin/users", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      const accessInfo = await getUserAccessInfo(userId);
      
      if (!accessInfo.isSuperAdmin && !accessInfo.isClientAdmin) {
        res.status(403).json({ error: "Admin access required" });
        return;
      }
      
      let allUsers;
      if (accessInfo.isSuperAdmin) {
        allUsers = await db.select().from(users);
      } else {
        // Client admins can only see users who have access to their clients
        const userIdsInClients = await db.select({ userId: userClientAccess.userId })
          .from(userClientAccess)
          .where(inArray(userClientAccess.clientId, accessInfo.clientIds));
        const userIdsInProjects = await db.select({ userId: userProjectAccess.userId })
          .from(userProjectAccess)
          .where(inArray(userProjectAccess.projectId, accessInfo.projectIds));
        
        const uniqueUserIds = Array.from(new Set([
          ...userIdsInClients.map(u => u.userId),
          ...userIdsInProjects.map(u => u.userId),
          userId
        ]));
        
        if (uniqueUserIds.length === 0) {
          res.json([]);
          return;
        }
        
        allUsers = await db.select().from(users).where(inArray(users.id, uniqueUserIds));
      }
      
      // Get client and project access for each user
      const usersWithAccess = await Promise.all(allUsers.map(async (user) => {
        const clientAccessList = await db.select({
          id: userClientAccess.id,
          clientId: userClientAccess.clientId,
          role: userClientAccess.role,
          clientName: clients.name,
        })
          .from(userClientAccess)
          .leftJoin(clients, eq(userClientAccess.clientId, clients.id))
          .where(eq(userClientAccess.userId, user.id));
        
        const projectAccessList = await db.select({
          id: userProjectAccess.id,
          projectId: userProjectAccess.projectId,
          projectName: projects.name,
          clientId: projects.clientId,
          clientName: clients.name,
        })
          .from(userProjectAccess)
          .leftJoin(projects, eq(userProjectAccess.projectId, projects.id))
          .leftJoin(clients, eq(projects.clientId, clients.id))
          .where(eq(userProjectAccess.userId, user.id));
        
        return {
          ...user,
          clientAccess: clientAccessList,
          projectAccess: projectAccessList,
        };
      }));
      
      res.json(usersWithAccess);
    } catch (error) {
      console.error("Error fetching users:", error);
      res.status(500).json({ error: "Failed to fetch users" });
    }
  });
  
  // Update user role (Super Admin only)
  app.patch("/api/admin/users/:id/role", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      const accessInfo = await getUserAccessInfo(userId);
      
      if (!accessInfo.isSuperAdmin) {
        res.status(403).json({ error: "Super Admin access required" });
        return;
      }
      
      const targetUserId = req.params.id;
      const { role } = req.body;
      
      if (!["super_admin", "client_admin", "user"].includes(role)) {
        res.status(400).json({ error: "Invalid role" });
        return;
      }
      
      const [updatedUser] = await db.update(users)
        .set({ role, updatedAt: new Date() })
        .where(eq(users.id, targetUserId))
        .returning();
      
      res.json(updatedUser);
    } catch (error) {
      console.error("Error updating user role:", error);
      res.status(500).json({ error: "Failed to update user role" });
    }
  });
  
  // Suspend/unsuspend user
  app.patch("/api/admin/users/:id/suspend", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      const accessInfo = await getUserAccessInfo(userId);
      
      if (!accessInfo.isSuperAdmin && !accessInfo.isClientAdmin) {
        res.status(403).json({ error: "Admin access required" });
        return;
      }
      
      const targetUserId = req.params.id;
      const { suspended } = req.body;
      
      // Prevent self-suspension
      if (targetUserId === userId) {
        res.status(400).json({ error: "Cannot suspend yourself" });
        return;
      }
      
      const [updatedUser] = await db.update(users)
        .set({ isSuspended: suspended ? "true" : "false", updatedAt: new Date() })
        .where(eq(users.id, targetUserId))
        .returning();
      
      res.json(updatedUser);
    } catch (error) {
      console.error("Error suspending user:", error);
      res.status(500).json({ error: "Failed to suspend user" });
    }
  });
  
  /**
   * Approve a pending user
   * Super admins can approve any user
   * Client admins can only approve users and must assign them to one of their clients
   */
  app.patch("/api/admin/users/:id/approve", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      const accessInfo = await getUserAccessInfo(userId);
      
      if (!accessInfo.isSuperAdmin && !accessInfo.isClientAdmin) {
        res.status(403).json({ error: "Admin access required" });
        return;
      }
      
      const targetUserId = req.params.id;
      const { clientId, projectAccess } = req.body; // clientId optional, projectAccess is array of {projectId, role}
      
      // Check that user is actually pending
      const [targetUser] = await db.select().from(users).where(eq(users.id, targetUserId));
      if (!targetUser) {
        res.status(404).json({ error: "User not found" });
        return;
      }
      
      if (targetUser.approvalStatus !== 'pending') {
        res.status(400).json({ error: "User is not pending approval" });
        return;
      }
      
      // Client admins must assign user to a client they have access to
      if (!accessInfo.isSuperAdmin && clientId) {
        if (!accessInfo.clientIds.includes(clientId)) {
          res.status(403).json({ error: "Cannot assign user to this client" });
          return;
        }
      }
      
      // Validate projectAccess if provided - client admins can only assign projects they have access to
      const validProjectRoles = ['user', 'client_admin'];
      if (projectAccess && Array.isArray(projectAccess) && projectAccess.length > 0) {
        // Validate all roles are valid
        for (const pa of projectAccess) {
          if (pa.role && !validProjectRoles.includes(pa.role)) {
            res.status(400).json({ error: `Invalid role: ${pa.role}. Must be one of: ${validProjectRoles.join(', ')}` });
            return;
          }
        }
        
        if (!accessInfo.isSuperAdmin) {
          // Fetch projects to verify they belong to the client
          const projectIds = projectAccess.map((pa: { projectId: number }) => pa.projectId);
          const projectsData = await db.select().from(projects).where(inArray(projects.id, projectIds));
          
          for (const proj of projectsData) {
            if (!accessInfo.clientIds.includes(proj.clientId)) {
              res.status(403).json({ error: `Cannot assign user to project ${proj.name} - no access to its client` });
              return;
            }
          }
        }
      }
      
      // Update user to approved status
      const [updatedUser] = await db.update(users)
        .set({ 
          approvalStatus: 'approved',
          approvedAt: new Date(),
          approvedByClientId: clientId ? String(clientId) : null,
          updatedAt: new Date() 
        })
        .where(eq(users.id, targetUserId))
        .returning();
      
      // If client ID provided, also grant client access
      if (clientId) {
        await db.insert(userClientAccess)
          .values({ userId: targetUserId, clientId, role: 'user' })
          .onConflictDoNothing();
      }
      
      // If projectAccess provided, grant project access with roles
      if (projectAccess && Array.isArray(projectAccess) && projectAccess.length > 0) {
        for (const pa of projectAccess) {
          if (pa.projectId) {
            await db.insert(userProjectAccess)
              .values({ 
                userId: targetUserId, 
                projectId: pa.projectId, 
                role: pa.role || 'user' 
              })
              .onConflictDoNothing();
          }
        }
      }
      
      res.json(updatedUser);
    } catch (error) {
      console.error("Error approving user:", error);
      res.status(500).json({ error: "Failed to approve user" });
    }
  });
  
  /**
   * Get pending users
   * Super admins see all pending users
   * Client admins see all pending users (they can approve and assign to their client)
   */
  app.get("/api/admin/users/pending", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      const accessInfo = await getUserAccessInfo(userId);
      
      if (!accessInfo.isSuperAdmin && !accessInfo.isClientAdmin) {
        res.status(403).json({ error: "Admin access required" });
        return;
      }
      
      // Get all pending users - both super admins and client admins see all pending
      // Client admins can then choose to approve and assign to their clients
      const pendingUsers = await db.select()
        .from(users)
        .where(eq(users.approvalStatus, 'pending'))
        .orderBy(users.createdAt);
      
      res.json(pendingUsers);
    } catch (error) {
      console.error("Error fetching pending users:", error);
      res.status(500).json({ error: "Failed to fetch pending users" });
    }
  });
  
  // Delete user (Super Admin only)
  app.delete("/api/admin/users/:id", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      const accessInfo = await getUserAccessInfo(userId);
      
      if (!accessInfo.isSuperAdmin) {
        res.status(403).json({ error: "Super Admin access required" });
        return;
      }
      
      const targetUserId = req.params.id;
      
      // Prevent self-deletion
      if (targetUserId === userId) {
        res.status(400).json({ error: "Cannot delete yourself" });
        return;
      }
      
      // Delete all access records first
      await db.delete(userClientAccess).where(eq(userClientAccess.userId, targetUserId));
      await db.delete(userProjectAccess).where(eq(userProjectAccess.userId, targetUserId));
      
      // Delete the user
      await db.delete(users).where(eq(users.id, targetUserId));
      
      res.json({ success: true });
    } catch (error) {
      console.error("Error deleting user:", error);
      res.status(500).json({ error: "Failed to delete user" });
    }
  });
  
  // Grant client access to user
  app.post("/api/admin/users/:id/client-access", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      const accessInfo = await getUserAccessInfo(userId);
      
      if (!accessInfo.isSuperAdmin && !accessInfo.isClientAdmin) {
        res.status(403).json({ error: "Admin access required" });
        return;
      }
      
      const targetUserId = req.params.id;
      const { clientId, role = "user" } = req.body;
      
      // Client admins can only grant access to their own clients
      if (!accessInfo.isSuperAdmin && !accessInfo.clientIds.includes(clientId)) {
        res.status(403).json({ error: "Cannot grant access to this client" });
        return;
      }
      
      const [access] = await db.insert(userClientAccess)
        .values({ userId: targetUserId, clientId, role })
        .onConflictDoNothing()
        .returning();
      
      res.json(access || { userId: targetUserId, clientId, role });
    } catch (error) {
      console.error("Error granting client access:", error);
      res.status(500).json({ error: "Failed to grant client access" });
    }
  });
  
  // Revoke client access from user
  app.delete("/api/admin/users/:id/client-access/:clientId", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      const accessInfo = await getUserAccessInfo(userId);
      
      if (!accessInfo.isSuperAdmin && !accessInfo.isClientAdmin) {
        res.status(403).json({ error: "Admin access required" });
        return;
      }
      
      const targetUserId = req.params.id;
      const clientId = parseInt(req.params.clientId, 10);
      
      // Client admins can only revoke access to their own clients
      if (!accessInfo.isSuperAdmin && !accessInfo.clientIds.includes(clientId)) {
        res.status(403).json({ error: "Cannot revoke access to this client" });
        return;
      }
      
      await db.delete(userClientAccess)
        .where(and(eq(userClientAccess.userId, targetUserId), eq(userClientAccess.clientId, clientId)));
      
      res.json({ success: true });
    } catch (error) {
      console.error("Error revoking client access:", error);
      res.status(500).json({ error: "Failed to revoke client access" });
    }
  });
  
  // Grant project access to user
  app.post("/api/admin/users/:id/project-access", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      const accessInfo = await getUserAccessInfo(userId);
      
      if (!accessInfo.isSuperAdmin && !accessInfo.isClientAdmin) {
        res.status(403).json({ error: "Admin access required" });
        return;
      }
      
      const targetUserId = req.params.id;
      const { projectId, role = 'user' } = req.body;
      
      // Validate role
      const validProjectRoles = ['user', 'client_admin'];
      if (!validProjectRoles.includes(role)) {
        res.status(400).json({ error: `Invalid role: ${role}. Must be one of: ${validProjectRoles.join(', ')}` });
        return;
      }
      
      // Verify the project belongs to a client the admin has access to
      if (!accessInfo.isSuperAdmin) {
        const [project] = await db.select().from(projects).where(eq(projects.id, projectId));
        if (!project || !accessInfo.clientIds.includes(project.clientId)) {
          res.status(403).json({ error: "Cannot grant access to this project" });
          return;
        }
      }
      
      // Check if access already exists - if so, update the role
      const [existingAccess] = await db.select().from(userProjectAccess)
        .where(and(eq(userProjectAccess.userId, targetUserId), eq(userProjectAccess.projectId, projectId)));
      
      if (existingAccess) {
        // Update existing access with new role
        const [updated] = await db.update(userProjectAccess)
          .set({ role })
          .where(eq(userProjectAccess.id, existingAccess.id))
          .returning();
        res.json(updated);
      } else {
        // Insert new access
        const [access] = await db.insert(userProjectAccess)
          .values({ userId: targetUserId, projectId, role })
          .returning();
        res.json(access);
      }
    } catch (error) {
      console.error("Error granting project access:", error);
      res.status(500).json({ error: "Failed to grant project access" });
    }
  });
  
  // Revoke project access from user
  app.delete("/api/admin/users/:id/project-access/:projectId", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      const accessInfo = await getUserAccessInfo(userId);
      
      if (!accessInfo.isSuperAdmin && !accessInfo.isClientAdmin) {
        res.status(403).json({ error: "Admin access required" });
        return;
      }
      
      const targetUserId = req.params.id;
      const projectId = parseInt(req.params.projectId, 10);
      
      // Verify the project belongs to a client the admin has access to
      if (!accessInfo.isSuperAdmin) {
        const [project] = await db.select().from(projects).where(eq(projects.id, projectId));
        if (!project || !accessInfo.clientIds.includes(project.clientId)) {
          res.status(403).json({ error: "Cannot revoke access to this project" });
          return;
        }
      }
      
      await db.delete(userProjectAccess)
        .where(and(eq(userProjectAccess.userId, targetUserId), eq(userProjectAccess.projectId, projectId)));
      
      res.json({ success: true });
    } catch (error) {
      console.error("Error revoking project access:", error);
      res.status(500).json({ error: "Failed to revoke project access" });
    }
  });
  
  // Get current user's access info (for frontend to determine permissions)
  app.get("/api/auth/access", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      const accessInfo = await getUserAccessInfo(userId);
      
      // Get user's basic info
      const [user] = await db.select().from(users).where(eq(users.id, userId));
      
      res.json({
        user,
        ...accessInfo,
      });
    } catch (error) {
      console.error("Error fetching user access:", error);
      res.status(500).json({ error: "Failed to fetch user access" });
    }
  });

  // API Logs - Super admin only
  app.get("/api/admin/logs", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      const accessInfo = await getUserAccessInfo(userId);
      
      if (!accessInfo.isSuperAdmin) {
        res.status(403).json({ error: "Super admin access required" });
        return;
      }
      
      const logs = await db.select().from(apiLogs).orderBy(desc(apiLogs.timestamp)).limit(500);
      res.json(logs);
    } catch (error) {
      console.error("Error fetching API logs:", error);
      res.status(500).json({ error: "Failed to fetch API logs" });
    }
  });

  // Set user's default project
  app.patch("/api/user/default-project", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      const { projectId } = req.body;
      
      if (!userId) {
        res.status(401).json({ error: "Authentication required" });
        return;
      }
      
      // Verify user has access to this project
      const accessInfo = await getUserAccessInfo(userId);
      if (!accessInfo.isSuperAdmin && projectId && !accessInfo.projectIds.includes(projectId)) {
        res.status(403).json({ error: "You don't have access to this project" });
        return;
      }
      
      await db.update(users)
        .set({ defaultProjectId: projectId ? String(projectId) : null })
        .where(eq(users.id, userId));
      
      res.json({ success: true, defaultProjectId: projectId });
    } catch (error) {
      console.error("Error setting default project:", error);
      res.status(500).json({ error: "Failed to set default project" });
    }
  });

  // Dashboard API endpoints
  app.get("/api/dashboard/stats", async (req, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) {
        return res.status(401).json({ error: "Unauthorized" });
      }
      
      const accessInfo = await getUserAccessInfo(userId);
      const currentEnv = process.env.APP_ENVIRONMENT === "production" ? "production" : "development";
      
      // Parse optional filter params
      const clientIdParam = req.query.clientId ? parseInt(req.query.clientId as string) : undefined;
      const projectIdParam = req.query.projectId ? parseInt(req.query.projectId as string) : undefined;
      
      // Validate filter access - super admins can filter by any client/project
      // Non-super admins can only filter within their accessible projects
      let filterProjectIds: number[] | undefined;
      
      if (projectIdParam) {
        // Specific project filter
        if (accessInfo.isSuperAdmin || accessInfo.projectIds.includes(projectIdParam)) {
          filterProjectIds = [projectIdParam];
        } else {
          return res.status(403).json({ error: "Access denied to this project" });
        }
      } else if (clientIdParam && accessInfo.isSuperAdmin) {
        // Super admin filtering by client - get all projects for that client
        const clientProjects = await db.select({ id: projects.id })
          .from(projects)
          .where(eq(projects.clientId, clientIdParam));
        filterProjectIds = clientProjects.map(p => p.id);
      } else if (!accessInfo.isSuperAdmin) {
        // Non-super admin: use their accessible projects
        filterProjectIds = accessInfo.projectIds;
      }
      // If super admin with no filters, filterProjectIds stays undefined (all documents)
      
      // Build query conditions based on user access and filters
      let allDocs: { id: number; extractionStatus: string; reviewCompleted: boolean; analyzerType: string | null; isProblematic: boolean }[] = [];
      
      if (accessInfo.isSuperAdmin && !filterProjectIds) {
        // Super admin with no filter - get all
        allDocs = await db.select({
          id: documents.id,
          extractionStatus: documents.extractionStatus,
          reviewCompleted: documents.reviewCompleted,
          analyzerType: documents.analyzerType,
          isProblematic: documents.isProblematic,
        }).from(documents).where(eq(documents.environment, currentEnv));
      } else if (filterProjectIds && filterProjectIds.length > 0) {
        allDocs = await db.select({
          id: documents.id,
          extractionStatus: documents.extractionStatus,
          reviewCompleted: documents.reviewCompleted,
          analyzerType: documents.analyzerType,
          isProblematic: documents.isProblematic,
        }).from(documents).where(
          and(
            eq(documents.environment, currentEnv),
            inArray(documents.projectId, filterProjectIds)
          )
        );
      } else {
        allDocs = [];
      }
      
      // Calculate stats
      const stats = {
        total: allDocs.length,
        pendingExtraction: 0,
        extracting: 0,
        needsReview: 0,
        published: 0,
        problematic: 0,
        byAnalyzer: {} as Record<string, { total: number; needsReview: number; published: number }>,
      };
      
      for (const doc of allDocs) {
        // Count problematic documents
        if (doc.isProblematic) {
          stats.problematic++;
        }
        
        switch (doc.extractionStatus) {
          case "none":
            stats.pendingExtraction++;
            break;
          case "extracting":
            stats.extracting++;
            break;
          case "extracted":
            if (doc.reviewCompleted) {
              stats.published++;
            } else {
              stats.needsReview++;
            }
            break;
          case "error":
            // Errors are now tracked separately from problematic count
            break;
        }
        
        // Track by analyzer type
        if (doc.analyzerType) {
          if (!stats.byAnalyzer[doc.analyzerType]) {
            stats.byAnalyzer[doc.analyzerType] = { total: 0, needsReview: 0, published: 0 };
          }
          stats.byAnalyzer[doc.analyzerType].total++;
          if (doc.extractionStatus === "extracted") {
            if (doc.reviewCompleted) {
              stats.byAnalyzer[doc.analyzerType].published++;
            } else {
              stats.byAnalyzer[doc.analyzerType].needsReview++;
            }
          }
        }
      }
      
      res.json(stats);
    } catch (error) {
      console.error("Error fetching dashboard stats:", error);
      res.status(500).json({ error: "Failed to fetch dashboard stats" });
    }
  });

  app.get("/api/dashboard/calendar-events", async (req, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) {
        return res.status(401).json({ error: "Unauthorized" });
      }
      
      const accessInfo = await getUserAccessInfo(userId);
      const currentEnv = process.env.APP_ENVIRONMENT === "production" ? "production" : "development";
      
      // Parse optional filter params
      const clientIdParam = req.query.clientId ? parseInt(req.query.clientId as string) : undefined;
      const projectIdParam = req.query.projectId ? parseInt(req.query.projectId as string) : undefined;
      
      // Validate filter access - super admins can filter by any client/project
      let filterProjectIds: number[] | undefined;
      
      if (projectIdParam) {
        if (accessInfo.isSuperAdmin || accessInfo.projectIds.includes(projectIdParam)) {
          filterProjectIds = [projectIdParam];
        } else {
          return res.status(403).json({ error: "Access denied to this project" });
        }
      } else if (clientIdParam && accessInfo.isSuperAdmin) {
        const clientProjects = await db.select({ id: projects.id })
          .from(projects)
          .where(eq(projects.clientId, clientIdParam));
        filterProjectIds = clientProjects.map(p => p.id);
      } else if (!accessInfo.isSuperAdmin) {
        filterProjectIds = accessInfo.projectIds;
      }
      
      // Get documents user can access with project info
      let accessibleDocs: { id: number; projectId: number | null; projectName: string | null }[] = [];
      
      if (accessInfo.isSuperAdmin && !filterProjectIds) {
        accessibleDocs = await db.select({ 
          id: documents.id,
          projectId: documents.projectId,
          projectName: projects.name,
        })
          .from(documents)
          .leftJoin(projects, eq(documents.projectId, projects.id))
          .where(and(
            eq(documents.environment, currentEnv),
            eq(documents.extractionStatus, "extracted")
          ));
      } else if (filterProjectIds && filterProjectIds.length > 0) {
        accessibleDocs = await db.select({ 
          id: documents.id,
          projectId: documents.projectId,
          projectName: projects.name,
        })
          .from(documents)
          .leftJoin(projects, eq(documents.projectId, projects.id))
          .where(and(
            eq(documents.environment, currentEnv),
            eq(documents.extractionStatus, "extracted"),
            inArray(documents.projectId, filterProjectIds)
          ));
      }
      
      if (accessibleDocs.length === 0) {
        return res.json([]);
      }
      
      // Build map of document ID to project info
      const docProjectMap = new Map(accessibleDocs.map(d => [d.id, { projectId: d.projectId, projectName: d.projectName }]));
      const accessibleDocIds = accessibleDocs.map(d => d.id);
      
      // Get date fields from extracted data
      const dateFields = await db.select({
        fieldId: extractedFields.id,
        documentId: extractedFields.documentId,
        fieldName: extractedFields.name,
        fieldLabel: extractedFields.label,
        category: extractedFields.category,
        value: extractedFields.value,
        documentName: documents.name,
      })
      .from(extractedFields)
      .innerJoin(documents, eq(extractedFields.documentId, documents.id))
      .where(and(
        inArray(extractedFields.documentId, accessibleDocIds),
        eq(extractedFields.fieldType, "date"),
        sql`${extractedFields.value} IS NOT NULL`
      ));
      
      // Transform to calendar events with project info
      const events = dateFields
        .filter(field => field.value && field.value.trim() !== "")
        .map(field => {
          const projectInfo = docProjectMap.get(field.documentId);
          return {
            id: `${field.documentId}-${field.fieldId}`,
            documentId: field.documentId,
            documentName: field.documentName,
            fieldName: field.fieldName,
            fieldLabel: field.fieldLabel,
            category: field.category,
            date: field.value,
            projectId: projectInfo?.projectId ?? null,
            projectName: projectInfo?.projectName ?? null,
          };
        });
      
      res.json(events);
    } catch (error) {
      console.error("Error fetching calendar events:", error);
      res.status(500).json({ error: "Failed to fetch calendar events" });
    }
  });

  // Get recent documents for dashboard flat explorer
  app.get("/api/dashboard/recent-documents", async (req, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) {
        return res.status(401).json({ error: "Unauthorized" });
      }
      
      const accessInfo = await getUserAccessInfo(userId);
      const currentEnv = process.env.APP_ENVIRONMENT === "production" ? "production" : "development";
      const limit = Math.min(parseInt(req.query.limit as string) || 10, 50);
      
      // Parse optional filter params
      const clientIdParam = req.query.clientId ? parseInt(req.query.clientId as string) : undefined;
      const projectIdParam = req.query.projectId ? parseInt(req.query.projectId as string) : undefined;
      
      // Validate filter access
      let filterProjectIds: number[] | undefined;
      
      if (projectIdParam) {
        if (accessInfo.isSuperAdmin || accessInfo.projectIds.includes(projectIdParam)) {
          filterProjectIds = [projectIdParam];
        } else {
          return res.status(403).json({ error: "Access denied to this project" });
        }
      } else if (clientIdParam && accessInfo.isSuperAdmin) {
        const clientProjects = await db.select({ id: projects.id })
          .from(projects)
          .where(eq(projects.clientId, clientIdParam));
        filterProjectIds = clientProjects.map(p => p.id);
      } else if (!accessInfo.isSuperAdmin) {
        filterProjectIds = accessInfo.projectIds;
        // If non-super admin has no project access, return empty array
        if (!filterProjectIds || filterProjectIds.length === 0) {
          return res.json([]);
        }
      }
      
      // Build where conditions
      const conditions = [eq(documents.environment, currentEnv)];
      if (filterProjectIds && filterProjectIds.length > 0) {
        conditions.push(inArray(documents.projectId, filterProjectIds));
      }
      
      // Get recent documents with project info
      const recentDocs = await db.select({
        id: documents.id,
        name: documents.name,
        extractionStatus: documents.extractionStatus,
        reviewCompleted: documents.reviewCompleted,
        analyzerType: documents.analyzerType,
        projectId: documents.projectId,
        projectName: projects.name,
        createdAt: documents.createdAt,
      })
      .from(documents)
      .leftJoin(projects, eq(documents.projectId, projects.id))
      .where(and(...conditions))
      .orderBy(desc(documents.createdAt))
      .limit(limit);
      
      res.json(recentDocs);
    } catch (error) {
      console.error("Error fetching recent documents:", error);
      res.status(500).json({ error: "Failed to fetch recent documents" });
    }
  });

  // Diagnostic endpoint to check Azure blob existence for documents
  app.get("/api/admin/azure-diagnostics", isAuthenticated, async (req: any, res) => {
    try {
      // Check super admin status
      const userId = req.user?.claims?.sub;
      if (!userId) {
        return res.status(401).json({ error: "Not authenticated" });
      }
      const accessInfo = await getUserAccessInfo(userId);
      if (!accessInfo.isSuperAdmin) {
        return res.status(403).json({ error: "Super admin access required" });
      }
      
      const documentSets = await listDocumentSets();
      const docSetIds = new Set(documentSets.map(d => d.id));
      
      // Get production documents from database
      const prodDocs = await db.select({
        id: documents.id,
        name: documents.name,
        azureFolderName: documents.azureFolderName,
        environment: documents.environment,
      }).from(documents).where(eq(documents.environment, 'production')).limit(20);
      
      // Check which production docs have matching Azure blobs
      const diagnostics = prodDocs.map(doc => ({
        id: doc.id,
        name: doc.name,
        azureFolderName: doc.azureFolderName,
        existsInAzure: docSetIds.has(doc.azureFolderName || ''),
      }));
      
      res.json({
        totalAzureDocSets: documentSets.length,
        sampleAzureIds: documentSets.slice(0, 10).map(d => d.id),
        productionDocsDiagnostics: diagnostics,
        missingCount: diagnostics.filter(d => !d.existsInAzure).length,
      });
    } catch (error) {
      console.error("Error in Azure diagnostics:", error);
      res.status(500).json({ error: "Failed to run diagnostics" });
    }
  });

  // ============ COMPARISON API ============

  // Helper function to compute comparison data server-side
  async function computeComparison(documentIds: number[], categoryFilter?: string[]): Promise<{
    documents: { id: number; name: string; analyzerType: string | null }[];
    categories: any[];
    summary: { totalFields: number; matchedFields: number; unmatchedFields: number; varianceFields: number; naVarianceFields: number };
  } | { error: string }> {
    // Fetch documents
    const docs = await db.select({
      id: documents.id,
      name: documents.name,
      analyzerType: documents.analyzerType,
      reviewCompleted: documents.reviewCompleted,
    }).from(documents).where(inArray(documents.id, documentIds));
    
    if (docs.length !== documentIds.length) {
      return { error: "One or more documents not found" };
    }
    
    // Verify all documents have same analyzer type
    const analyzerTypes = new Set(docs.map(d => d.analyzerType));
    if (analyzerTypes.size > 1) {
      return { error: "All documents must have the same analyzer type" };
    }
    
    // Get extracted fields for all documents
    const allFields = await db.select({
      documentId: extractedFields.documentId,
      name: extractedFields.name,
      label: extractedFields.label,
      category: extractedFields.category,
      value: extractedFields.value,
      fieldType: extractedFields.fieldType,
      arrayIndex: extractedFields.arrayIndex,
      confirmed: extractedFields.confirmed,
      userModified: extractedFields.userModified,
      isNA: extractedFields.isNA,
      sourceContent: extractedFields.sourceContent,
    }).from(extractedFields).where(inArray(extractedFields.documentId, documentIds));
    
    // Get categories
    const allCategories = await db.select({
      documentId: extractedCategories.documentId,
      name: extractedCategories.name,
      label: extractedCategories.label,
      isArray: extractedCategories.isArray,
    }).from(extractedCategories).where(inArray(extractedCategories.documentId, documentIds));
    
    // Build category labels map
    const categoryLabels = new Map<string, { label: string; isArray: boolean }>();
    allCategories.forEach(cat => {
      if (!categoryLabels.has(cat.name)) {
        categoryLabels.set(cat.name, { label: cat.label, isArray: cat.isArray });
      }
    });
    
    // Group fields by category then by field name
    const categoryFieldMap = new Map<string, Map<string, { label: string; fieldType: string; values: Map<number, string | null>; sourceContents: Map<number, string | null> }>>();
    
    allFields.forEach(field => {
      // Filter by selected categories if provided
      if (categoryFilter && categoryFilter.length > 0 && !categoryFilter.includes(field.category)) {
        return;
      }
      
      if (!categoryFieldMap.has(field.category)) {
        categoryFieldMap.set(field.category, new Map());
      }
      const fieldMap = categoryFieldMap.get(field.category)!;
      
      // For array fields, include arrayIndex in key
      const fieldKey = field.arrayIndex !== null ? `${field.name}[${field.arrayIndex}]` : field.name;
      
      if (!fieldMap.has(fieldKey)) {
        fieldMap.set(fieldKey, {
          label: field.arrayIndex !== null ? `${field.label} [${field.arrayIndex + 1}]` : field.label,
          fieldType: field.fieldType,
          values: new Map(),
          sourceContents: new Map(),
        });
      }
      
      const fieldEntry = fieldMap.get(fieldKey)!;
      fieldEntry.values.set(field.documentId, field.isNA ? "N/A" : field.value);
      fieldEntry.sourceContents.set(field.documentId, field.sourceContent || null);
    });
    
    // Build comparison result
    const comparisonCategories: any[] = [];
    let totalFields = 0;
    let matchedFields = 0;
    let unmatchedFields = 0;
    let varianceFields = 0;
    let naVarianceFields = 0;
    
    categoryFieldMap.forEach((fieldMap, categoryName) => {
      const catInfo = categoryLabels.get(categoryName) || { label: categoryName, isArray: false };
      const fields: any[] = [];
      
      fieldMap.forEach((fieldData, fieldKey) => {
        const values = documentIds.map(docId => fieldData.values.get(docId) ?? null);
        
        // Check for N/A variance: one doc has N/A, another has actual value
        const hasNA = values.some(v => v === "N/A");
        const hasActualValue = values.some(v => v !== null && v !== "N/A" && v.trim() !== "");
        const hasNAVariance = hasNA && hasActualValue;
        
        // Check if all values match (excluding nulls from consideration)
        const nonNullValues = values.filter(v => v !== null);
        const uniqueValues = new Set(nonNullValues);
        const isMatched = uniqueValues.size <= 1 && !hasNAVariance;
        
        // Calculate variance for date/number fields (excluding N/A values)
        let variance: string | undefined;
        const actualValues = nonNullValues.filter(v => v !== "N/A");
        
        if (!isMatched && fieldData.fieldType === "date" && actualValues.length >= 2) {
          try {
            const dates = actualValues.map(v => new Date(v!));
            const validDates = dates.filter(d => !isNaN(d.getTime()));
            if (validDates.length >= 2) {
              const minDate = new Date(Math.min(...validDates.map(d => d.getTime())));
              const maxDate = new Date(Math.max(...validDates.map(d => d.getTime())));
              const diffDays = Math.round((maxDate.getTime() - minDate.getTime()) / (1000 * 60 * 60 * 24));
              variance = `${diffDays} days`;
              varianceFields++;
            }
          } catch (e) {
            // Ignore date parse errors
          }
        } else if (!isMatched && fieldData.fieldType === "number" && actualValues.length >= 2) {
          try {
            const numbers = actualValues.map(v => parseFloat(v!.replace(/[^0-9.-]/g, '')));
            const validNumbers = numbers.filter(n => !isNaN(n));
            if (validNumbers.length >= 2) {
              const min = Math.min(...validNumbers);
              const max = Math.max(...validNumbers);
              variance = `${(max - min).toLocaleString()}`;
              varianceFields++;
            }
          } catch (e) {
            // Ignore number parse errors
          }
        }
        
        totalFields++;
        if (isMatched) {
          matchedFields++;
        } else if (hasNAVariance) {
          naVarianceFields++;
          // Also count as different if no numeric/date variance
          if (!variance) {
            unmatchedFields++;
          }
        } else if (!variance) {
          unmatchedFields++;
        }
        
        // Get source content for each document
        const sourceContents = documentIds.map(docId => fieldData.sourceContents.get(docId) ?? null);
        
        fields.push({
          name: fieldKey,
          label: fieldData.label,
          fieldType: fieldData.fieldType,
          values,
          sourceContents,
          isMatched,
          variance,
          hasNAVariance,
        });
      });
      
      comparisonCategories.push({
        name: categoryName,
        label: catInfo.label,
        isArray: catInfo.isArray,
        fields,
      });
    });
    
    return {
      documents: docs.map(d => ({ id: d.id, name: d.name, analyzerType: d.analyzerType })),
      categories: comparisonCategories,
      summary: {
        totalFields,
        matchedFields,
        unmatchedFields,
        varianceFields,
        naVarianceFields,
      },
    };
  }

  // Run comparison across multiple documents
  app.post("/api/comparison", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) {
        return res.status(401).json({ error: "Not authenticated" });
      }

      const { documentIds, categories } = req.body;
      
      if (!documentIds || !Array.isArray(documentIds) || documentIds.length < 2) {
        return res.status(400).json({ error: "At least 2 document IDs are required" });
      }
      
      if (documentIds.length > 5) {
        return res.status(400).json({ error: "Maximum 5 documents can be compared" });
      }

      // Validate documentIds are numbers
      if (!documentIds.every((id: any) => typeof id === 'number' && Number.isInteger(id))) {
        return res.status(400).json({ error: "All document IDs must be integers" });
      }

      // Verify access to all documents
      for (const docId of documentIds) {
        if (!(await canUserAccessDocument(userId, docId))) {
          return res.status(403).json({ error: "Access denied to one or more documents" });
        }
      }

      const result = await computeComparison(documentIds, categories);
      
      if ('error' in result) {
        return res.status(400).json({ error: result.error });
      }
      
      res.json(result);
    } catch (error) {
      console.error("Error running comparison:", error);
      res.status(500).json({ error: "Failed to run comparison" });
    }
  });

  // Generate AI summary for comparison
  app.post("/api/comparison/summarize", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) {
        return res.status(401).json({ error: "Not authenticated" });
      }

      const { documentIds, categories: categoryFilter } = req.body;
      
      // Validate input
      if (!documentIds || !Array.isArray(documentIds) || documentIds.length < 2) {
        return res.status(400).json({ error: "At least 2 document IDs are required" });
      }
      
      if (documentIds.length > 5) {
        return res.status(400).json({ error: "Maximum 5 documents can be compared" });
      }

      if (!documentIds.every((id: any) => typeof id === 'number' && Number.isInteger(id))) {
        return res.status(400).json({ error: "All document IDs must be integers" });
      }
      
      // Verify access to all documents
      for (const docId of documentIds) {
        if (!(await canUserAccessDocument(userId, docId))) {
          return res.status(403).json({ error: "Access denied to one or more documents" });
        }
      }
      
      // Recompute comparison server-side
      const comparison = await computeComparison(documentIds, categoryFilter);
      
      if ('error' in comparison) {
        return res.status(400).json({ error: comparison.error });
      }
      
      // Check if OpenAI is configured
      const openaiBaseUrl = process.env.AI_INTEGRATIONS_OPENAI_BASE_URL;
      const openaiApiKey = process.env.AI_INTEGRATIONS_OPENAI_API_KEY;
      
      if (!openaiBaseUrl || !openaiApiKey) {
        return res.status(503).json({ error: "AI integration not configured" });
      }
      
      // Build summary prompt with enhanced OCR context
      const documentNames = comparison.documents.map((d: any) => d.name).join(", ");
      const differences: string[] = [];
      const differencesWithContext: string[] = [];
      const similarities: string[] = [];
      
      comparison.categories.forEach((cat: any) => {
        cat.fields.forEach((field: any) => {
          if (field.isMatched) {
            if (field.values[0]) {
              similarities.push(`${cat.label} > ${field.label}: ${field.values[0]}`);
            }
          } else {
            const valueSummary = comparison.documents.map((doc: any, idx: number) => 
              `${doc.name}: ${field.values[idx] || "N/A"}`
            ).join("; ");
            differences.push(`${cat.label} > ${field.label}: ${valueSummary}${field.variance ? ` (Variance: ${field.variance})` : ""}`);
            
            // Build enhanced context with source content (original contract language)
            const hasSourceContent = field.sourceContents?.some((sc: string | null) => sc && sc.trim());
            if (hasSourceContent) {
              const contextEntries = comparison.documents.map((doc: any, idx: number) => {
                const value = field.values[idx] || "N/A";
                const source = field.sourceContents?.[idx];
                if (source && source.trim()) {
                  return `  ${doc.name}:\n    - Extracted Value: ${value}\n    - Contract Language: "${source.substring(0, 200)}${source.length > 200 ? '...' : ''}"`;
                }
                return `  ${doc.name}:\n    - Extracted Value: ${value}`;
              }).join("\n");
              differencesWithContext.push(`${cat.label} > ${field.label}${field.variance ? ` (Variance: ${field.variance})` : ""}:\n${contextEntries}`);
            }
          }
        });
      });
      
      // Use enhanced context for top differences if available
      const contextSection = differencesWithContext.length > 0 
        ? `\nDetailed Differences with Contract Language (top ${Math.min(10, differencesWithContext.length)}):\n${differencesWithContext.slice(0, 10).join("\n\n")}\n`
        : "";
      
      const prompt = `You are analyzing a comparison of ${comparison.documents.length} commercial lease documents: ${documentNames}.

Summary Statistics:
- Total fields compared: ${comparison.summary.totalFields}
- Matching fields: ${comparison.summary.matchedFields}
- Different fields: ${comparison.summary.unmatchedFields}
- Fields with variance calculations: ${comparison.summary.varianceFields}
- N/A differences (one document has value, another marked N/A): ${comparison.summary.naVarianceFields}

Key Differences:
${differences.slice(0, 20).join("\n")}
${differences.length > 20 ? `\n... and ${differences.length - 20} more differences` : ""}
${contextSection}
Key Similarities:
${similarities.slice(0, 10).join("\n")}
${similarities.length > 10 ? `\n... and ${similarities.length - 10} more similarities` : ""}

Please provide a concise executive summary (2-3 paragraphs) highlighting:
1. Overall comparison overview
2. Most significant differences and their business implications (reference specific contract language where available)
3. Notable similarities across the leases
4. Any recommendations for further review

Keep the tone professional and suitable for real estate executives.`;

      // Call OpenAI
      const OpenAI = (await import("openai")).default;
      const openai = new OpenAI({
        apiKey: openaiApiKey,
        baseURL: openaiBaseUrl,
      });
      
      const response = await openai.chat.completions.create({
        model: "gpt-5.1",
        messages: [{ role: "user", content: prompt }],
        max_completion_tokens: 1024,
      });
      
      const summary = response.choices[0]?.message?.content || "Unable to generate summary.";
      
      res.json({ summary });
    } catch (error) {
      console.error("Error generating AI summary:", error);
      res.status(500).json({ error: "Failed to generate summary" });
    }
  });

  // Export comparison to Excel
  app.post("/api/comparison/export", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) {
        return res.status(401).json({ error: "Not authenticated" });
      }

      const { documentIds, categories: categoryFilter, aiSummary } = req.body;
      
      // Validate input
      if (!documentIds || !Array.isArray(documentIds) || documentIds.length < 2) {
        return res.status(400).json({ error: "At least 2 document IDs are required" });
      }
      
      if (documentIds.length > 5) {
        return res.status(400).json({ error: "Maximum 5 documents can be compared" });
      }

      if (!documentIds.every((id: any) => typeof id === 'number' && Number.isInteger(id))) {
        return res.status(400).json({ error: "All document IDs must be integers" });
      }
      
      // Verify access to all documents
      for (const docId of documentIds) {
        if (!(await canUserAccessDocument(userId, docId))) {
          return res.status(403).json({ error: "Access denied to one or more documents" });
        }
      }
      
      // Recompute comparison server-side
      const comparison = await computeComparison(documentIds, categoryFilter);
      
      if ('error' in comparison) {
        return res.status(400).json({ error: comparison.error });
      }
      
      // Import ExcelJS
      const ExcelJS = (await import("exceljs")).default;
      const workbook = new ExcelJS.Workbook();
      
      // Summary sheet
      const summarySheet = workbook.addWorksheet("Summary");
      summarySheet.columns = [
        { header: "Metric", key: "metric", width: 25 },
        { header: "Value", key: "value", width: 20 },
      ];
      summarySheet.addRow({ metric: "Documents Compared", value: comparison.documents.length });
      summarySheet.addRow({ metric: "Total Fields", value: comparison.summary.totalFields });
      summarySheet.addRow({ metric: "Matched Fields", value: comparison.summary.matchedFields });
      summarySheet.addRow({ metric: "Different Fields", value: comparison.summary.unmatchedFields });
      summarySheet.addRow({ metric: "Variance Fields", value: comparison.summary.varianceFields });
      summarySheet.addRow({ metric: "", value: "" });
      summarySheet.addRow({ metric: "Documents:", value: "" });
      comparison.documents.forEach((doc: any) => {
        summarySheet.addRow({ metric: "", value: doc.name });
      });
      
      // Add AI summary if provided (aiSummary is passed from client as a sanitized string)
      if (aiSummary && typeof aiSummary === 'string') {
        summarySheet.addRow({ metric: "", value: "" });
        summarySheet.addRow({ metric: "AI Executive Summary:", value: "" });
        summarySheet.addRow({ metric: aiSummary, value: "" });
      }
      
      // Comparison sheet
      const comparisonSheet = workbook.addWorksheet("Comparison");
      const headers = ["Category", "Field", ...comparison.documents.map((d: any) => d.name), "Status", "Variance"];
      comparisonSheet.columns = headers.map((h, i) => ({
        header: h,
        key: `col${i}`,
        width: i === 0 || i === 1 ? 25 : 20,
      }));
      
      comparison.categories.forEach((cat: any) => {
        cat.fields.forEach((field: any) => {
          const row: any = {
            col0: cat.label,
            col1: field.label,
          };
          field.values.forEach((v: string | null, idx: number) => {
            row[`col${idx + 2}`] = v || "";
          });
          row[`col${field.values.length + 2}`] = field.isMatched ? "Match" : "Different";
          row[`col${field.values.length + 3}`] = field.variance || "";
          comparisonSheet.addRow(row);
        });
      });
      
      // Style headers
      [summarySheet, comparisonSheet].forEach(sheet => {
        sheet.getRow(1).font = { bold: true };
        sheet.getRow(1).fill = {
          type: "pattern",
          pattern: "solid",
          fgColor: { argb: "FFE0E0E0" },
        };
      });
      
      // Generate buffer
      const buffer = await workbook.xlsx.writeBuffer();
      
      res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      res.setHeader("Content-Disposition", `attachment; filename="comparison_report.xlsx"`);
      res.send(Buffer.from(buffer));
    } catch (error) {
      console.error("Error exporting comparison:", error);
      res.status(500).json({ error: "Failed to export comparison" });
    }
  });

  // ==========================================================================
  // HIERARCHICAL FOLDER SYSTEM ROUTES
  // ==========================================================================

  /**
   * GET /api/folder-types - List all folder types with their metadata fields and nesting rules
   */
  app.get("/api/folder-types", async (_req, res) => {
    try {
      const types = await db.select().from(folderTypes).orderBy(folderTypes.displayOrder);
      
      // Get metadata fields for each type
      const fields = await db.select().from(folderTypeMetadataFields).orderBy(folderTypeMetadataFields.displayOrder);
      
      // Get nesting rules
      const nestingRules = await db.select().from(folderTypeNestingRules);
      
      // Get custom icons
      const icons = await db.select().from(customIcons);
      const iconMap = new Map(icons.map(i => [i.id, i]));
      
      const result: FolderTypeWithDetails[] = types.map(type => {
        const typeFields = fields.filter(f => f.folderTypeId === type.id);
        const allowedChildTypes = nestingRules
          .filter(r => r.parentFolderTypeId === type.id)
          .map(r => r.childFolderTypeId);
        const allowedParentTypes = nestingRules
          .filter(r => r.childFolderTypeId === type.id)
          .map(r => r.parentFolderTypeId);
        
        return {
          ...type,
          metadataFields: typeFields,
          allowedChildTypes,
          allowedParentTypes,
          customIcon: type.customIconId ? iconMap.get(type.customIconId) : undefined,
        };
      });
      
      res.json(result);
    } catch (error) {
      console.error("Error fetching folder types:", error);
      res.status(500).json({ error: "Failed to fetch folder types" });
    }
  });

  /**
   * POST /api/folder-types - Create a new folder type (Super Admin only)
   */
  app.post("/api/folder-types", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) {
        return res.status(401).json({ error: "Unauthorized" });
      }
      
      // Get the database user to check role
      const [dbUser] = await db.select().from(users).where(eq(users.id, userId));
      if (!dbUser || dbUser.role !== "super_admin") {
        return res.status(403).json({ error: "Only super admins can create folder types" });
      }
      
      const { technicalName, displayName, description, iconType, lucideIconName, customIconId, metadataFields, allowedChildTypes, allowedParentTypes } = req.body;
      
      // Create the folder type
      const [folderType] = await db.insert(folderTypes).values({
        technicalName,
        displayName,
        description,
        iconType: iconType || "lucide",
        lucideIconName: lucideIconName || "Folder",
        customIconId,
        createdBy: dbUser.id,
      }).returning();
      
      // Add metadata fields if provided
      if (metadataFields && metadataFields.length > 0) {
        await db.insert(folderTypeMetadataFields).values(
          metadataFields.map((field: any, index: number) => ({
            folderTypeId: folderType.id,
            fieldName: field.fieldName,
            fieldLabel: field.fieldLabel,
            fieldType: field.fieldType,
            isRequired: field.isRequired || false,
            dropdownOptions: field.dropdownOptions,
            displayOrder: index,
          }))
        );
      }
      
      // Add nesting rules if provided - this type can contain these child types
      if (allowedChildTypes && allowedChildTypes.length > 0) {
        await db.insert(folderTypeNestingRules).values(
          allowedChildTypes.map((childTypeId: number) => ({
            parentFolderTypeId: folderType.id,
            childFolderTypeId: childTypeId,
          }))
        );
      }
      
      // Add parent rules - this type can be placed inside these parent types
      if (allowedParentTypes && allowedParentTypes.length > 0) {
        await db.insert(folderTypeNestingRules).values(
          allowedParentTypes.map((parentTypeId: number) => ({
            parentFolderTypeId: parentTypeId,
            childFolderTypeId: folderType.id,
          }))
        );
      }
      
      res.status(201).json(folderType);
    } catch (error: any) {
      console.error("Error creating folder type:", error);
      if (error.code === "23505") {
        return res.status(400).json({ error: "A folder type with this technical name already exists" });
      }
      res.status(500).json({ error: "Failed to create folder type" });
    }
  });

  /**
   * PATCH /api/folder-types/:id - Update a folder type (Super Admin only)
   */
  app.patch("/api/folder-types/:id", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) {
        return res.status(401).json({ error: "Unauthorized" });
      }
      
      // Get the database user to check role
      const [dbUser] = await db.select().from(users).where(eq(users.id, userId));
      if (!dbUser || dbUser.role !== "super_admin") {
        return res.status(403).json({ error: "Only super admins can update folder types" });
      }
      
      const folderTypeId = parseInt(req.params.id);
      const { displayName, description, iconType, lucideIconName, customIconId, metadataFields, allowedChildTypes, allowedParentTypes } = req.body;
      
      // Check if type exists
      const [existing] = await db.select().from(folderTypes).where(eq(folderTypes.id, folderTypeId));
      if (!existing) {
        return res.status(404).json({ error: "Folder type not found" });
      }
      
      // Build the update object with only provided fields
      const updateData: Record<string, unknown> = {
        updatedAt: new Date().toISOString(),
      };
      if (displayName !== undefined) updateData.displayName = displayName;
      if (description !== undefined) updateData.description = description;
      if (iconType !== undefined) updateData.iconType = iconType;
      if (lucideIconName !== undefined) updateData.lucideIconName = lucideIconName;
      if (customIconId !== undefined) updateData.customIconId = customIconId;
      
      // Update the folder type
      const [updated] = await db.update(folderTypes)
        .set(updateData)
        .where(eq(folderTypes.id, folderTypeId))
        .returning();
      
      // Update metadata fields if provided
      if (metadataFields !== undefined) {
        console.log(`Updating metadata fields for folder type ${folderTypeId}:`, JSON.stringify(metadataFields, null, 2));
        
        // Delete existing fields
        await db.delete(folderTypeMetadataFields).where(eq(folderTypeMetadataFields.folderTypeId, folderTypeId));
        
        // Insert new fields
        if (metadataFields.length > 0) {
          const insertValues = metadataFields.map((field: any, index: number) => ({
            folderTypeId,
            fieldName: field.fieldName,
            fieldLabel: field.fieldLabel,
            fieldType: field.fieldType,
            isRequired: field.isRequired || false,
            dropdownOptions: field.dropdownOptions,
            displayOrder: index,
          }));
          console.log("Inserting metadata fields:", JSON.stringify(insertValues, null, 2));
          await db.insert(folderTypeMetadataFields).values(insertValues);
          console.log(`Successfully inserted ${metadataFields.length} metadata fields`);
        } else {
          console.log("No metadata fields to insert (empty array)");
        }
      } else {
        console.log("metadataFields is undefined, skipping metadata update");
      }
      
      // Update nesting rules if provided
      if (allowedChildTypes !== undefined) {
        await db.delete(folderTypeNestingRules).where(eq(folderTypeNestingRules.parentFolderTypeId, folderTypeId));
        if (allowedChildTypes.length > 0) {
          await db.insert(folderTypeNestingRules).values(
            allowedChildTypes.map((childTypeId: number) => ({
              parentFolderTypeId: folderTypeId,
              childFolderTypeId: childTypeId,
            }))
          );
        }
      }
      
      if (allowedParentTypes !== undefined) {
        await db.delete(folderTypeNestingRules).where(eq(folderTypeNestingRules.childFolderTypeId, folderTypeId));
        if (allowedParentTypes.length > 0) {
          await db.insert(folderTypeNestingRules).values(
            allowedParentTypes.map((parentTypeId: number) => ({
              parentFolderTypeId: parentTypeId,
              childFolderTypeId: folderTypeId,
            }))
          );
        }
      }
      
      res.json(updated);
    } catch (error) {
      console.error("Error updating folder type:", error);
      res.status(500).json({ error: "Failed to update folder type" });
    }
  });

  /**
   * DELETE /api/folder-types/:id - Delete a folder type (Super Admin only)
   */
  app.delete("/api/folder-types/:id", async (req, res) => {
    try {
      const user = (req as any).user;
      if (!user || user.role !== "super_admin") {
        return res.status(403).json({ error: "Only super admins can delete folder types" });
      }
      
      const folderTypeId = parseInt(req.params.id);
      
      // Check if type exists and is not system default
      const [existing] = await db.select().from(folderTypes).where(eq(folderTypes.id, folderTypeId));
      if (!existing) {
        return res.status(404).json({ error: "Folder type not found" });
      }
      if (existing.isSystemDefault) {
        return res.status(400).json({ error: "Cannot delete system default folder type" });
      }
      
      // Check if any folders use this type
      const [folderCount] = await db.select({ count: sql<number>`count(*)` })
        .from(folders)
        .where(eq(folders.folderTypeId, folderTypeId));
      if (folderCount && folderCount.count > 0) {
        return res.status(400).json({ error: "Cannot delete folder type that is in use by folders" });
      }
      
      await db.delete(folderTypes).where(eq(folderTypes.id, folderTypeId));
      res.json({ success: true });
    } catch (error) {
      console.error("Error deleting folder type:", error);
      res.status(500).json({ error: "Failed to delete folder type" });
    }
  });

  /**
   * POST /api/custom-icons - Upload a custom icon (Super Admin only)
   */
  app.post("/api/custom-icons", upload.single("icon"), async (req, res) => {
    try {
      const user = (req as any).user;
      if (!user || user.role !== "super_admin") {
        return res.status(403).json({ error: "Only super admins can upload custom icons" });
      }
      
      const file = req.file;
      if (!file) {
        return res.status(400).json({ error: "No icon file provided" });
      }
      
      // Validate file type
      const allowedTypes = ["image/png", "image/svg+xml", "image/jpeg", "image/gif"];
      if (!allowedTypes.includes(file.mimetype)) {
        return res.status(400).json({ error: "Invalid file type. Allowed: PNG, SVG, JPEG, GIF" });
      }
      
      // Upload to Azure Blob Storage
      const blobPath = await uploadCustomIcon(file.buffer, file.originalname, file.mimetype);
      
      // Save to database
      const [icon] = await db.insert(customIcons).values({
        name: req.body.name || file.originalname,
        blobPath,
        mimeType: file.mimetype,
        uploadedBy: user.id,
      }).returning();
      
      res.status(201).json(icon);
    } catch (error) {
      console.error("Error uploading custom icon:", error);
      res.status(500).json({ error: "Failed to upload custom icon" });
    }
  });

  /**
   * GET /api/custom-icons - List all custom icons
   */
  app.get("/api/custom-icons", async (_req, res) => {
    try {
      const icons = await db.select().from(customIcons).orderBy(customIcons.name);
      res.json(icons);
    } catch (error) {
      console.error("Error fetching custom icons:", error);
      res.status(500).json({ error: "Failed to fetch custom icons" });
    }
  });

  /**
   * GET /api/custom-icons/:id/url - Get a signed URL for a custom icon
   */
  app.get("/api/custom-icons/:id/url", async (req, res) => {
    try {
      const iconId = parseInt(req.params.id);
      const [icon] = await db.select().from(customIcons).where(eq(customIcons.id, iconId));
      
      if (!icon) {
        return res.status(404).json({ error: "Icon not found" });
      }
      
      const sasUrl = await getSignedBlobUrl(icon.blobPath, 60);
      
      res.json({ url: sasUrl });
    } catch (error) {
      console.error("Error getting icon URL:", error);
      res.status(500).json({ error: "Failed to get icon URL" });
    }
  });

  /**
   * DELETE /api/custom-icons/:id - Delete a custom icon (Super Admin only)
   */
  app.delete("/api/custom-icons/:id", async (req, res) => {
    try {
      const user = (req as any).user;
      if (!user || user.role !== "super_admin") {
        return res.status(403).json({ error: "Only super admins can delete custom icons" });
      }
      
      const iconId = parseInt(req.params.id);
      const [icon] = await db.select().from(customIcons).where(eq(customIcons.id, iconId));
      
      if (!icon) {
        return res.status(404).json({ error: "Icon not found" });
      }
      
      // Check if icon is in use
      const [inUse] = await db.select({ count: sql<number>`count(*)` })
        .from(folderTypes)
        .where(eq(folderTypes.customIconId, iconId));
      if (inUse && inUse.count > 0) {
        return res.status(400).json({ error: "Cannot delete icon that is in use" });
      }
      
      // Delete from Azure
      await deleteBlobByPath(icon.blobPath);
      
      // Delete from database
      await db.delete(customIcons).where(eq(customIcons.id, iconId));
      
      res.json({ success: true });
    } catch (error) {
      console.error("Error deleting custom icon:", error);
      res.status(500).json({ error: "Failed to delete custom icon" });
    }
  });

  /**
   * GET /api/projects/:projectId/folders - Get folder hierarchy for a project
   */
  app.get("/api/projects/:projectId/folders", isAuthenticated, async (req: any, res) => {
    try {
      const projectId = parseInt(req.params.projectId);
      const userId = req.user?.claims?.sub;
      
      if (!userId) {
        return res.status(401).json({ error: "Unauthorized" });
      }
      
      // Get the database user to check role
      const [dbUser] = await db.select().from(users).where(eq(users.id, userId));
      if (!dbUser) {
        return res.status(401).json({ error: "User not found" });
      }
      
      // Verify project access
      if (dbUser.role !== "super_admin") {
        const hasAccess = await db.select().from(userProjectAccess)
          .where(and(
            eq(userProjectAccess.userId, dbUser.id),
            eq(userProjectAccess.projectId, projectId)
          ));
        if (hasAccess.length === 0) {
          return res.status(403).json({ error: "Access denied to this project" });
        }
      }
      
      // Get all folders for the project
      const projectFolders = await db.select().from(folders)
        .where(eq(folders.projectId, projectId))
        .orderBy(folders.sortOrder);
      
      // Get folder types
      const types = await db.select().from(folderTypes);
      const typeMap = new Map(types.map(t => [t.id, t]));
      
      // Get metadata values
      const metaValues = await db.select().from(folderMetadataValues);
      const metaFields = await db.select().from(folderTypeMetadataFields);
      const fieldMap = new Map(metaFields.map(f => [f.id, f]));
      
      // Get document counts per folder
      const docCounts = await db.select({
        folderId: documents.folderId,
        count: sql<number>`count(*)`,
      }).from(documents)
        .where(and(
          eq(documents.projectId, projectId),
          sql`${documents.folderId} IS NOT NULL`
        ))
        .groupBy(documents.folderId);
      const docCountMap = new Map(docCounts.map(d => [d.folderId, d.count]));
      
      // Build folder tree with metadata
      const foldersWithMeta: FolderWithMetadata[] = projectFolders.map(folder => {
        const folderType = typeMap.get(folder.folderTypeId)!;
        const folderMetaValues = metaValues.filter(v => v.folderId === folder.id);
        
        return {
          ...folder,
          folderType,
          metadataValues: folderMetaValues.map(v => ({
            field: fieldMap.get(v.metadataFieldId)!,
            value: v.value,
          })),
          documentCount: docCountMap.get(folder.id) || 0,
        };
      });
      
      // Build hierarchical tree
      const buildTree = (parentId: number | null): FolderWithMetadata[] => {
        return foldersWithMeta
          .filter(f => f.parentFolderId === parentId)
          .map(f => ({
            ...f,
            children: buildTree(f.id),
          }));
      };
      
      const tree = buildTree(null);
      res.json(tree);
    } catch (error) {
      console.error("Error fetching project folders:", error);
      res.status(500).json({ error: "Failed to fetch folders" });
    }
  });

  /**
   * POST /api/projects/:projectId/folders - Create a new folder
   */
  app.post("/api/projects/:projectId/folders", isAuthenticated, async (req: any, res) => {
    try {
      const projectId = parseInt(req.params.projectId);
      const userId = req.user?.claims?.sub;
      
      console.log("[Folder Create] userId:", userId, "projectId:", projectId);
      
      if (!userId) {
        console.log("[Folder Create] No userId found");
        return res.status(401).json({ error: "Unauthorized" });
      }
      
      // Get the database user to check role
      const [dbUser] = await db.select().from(users).where(eq(users.id, userId));
      console.log("[Folder Create] dbUser:", dbUser ? { id: dbUser.id, role: dbUser.role } : null);
      
      if (!dbUser) {
        console.log("[Folder Create] User not found in database");
        return res.status(401).json({ error: "User not found" });
      }
      
      // Verify project access (must be client_admin or super_admin)
      console.log("[Folder Create] Checking role, dbUser.role:", dbUser.role);
      if (dbUser.role !== "super_admin") {
        const [projectAccess] = await db.select().from(userProjectAccess)
          .where(and(
            eq(userProjectAccess.userId, dbUser.id),
            eq(userProjectAccess.projectId, projectId)
          ));
        if (!projectAccess || projectAccess.role === "user") {
          return res.status(403).json({ error: "You need admin access to create folders" });
        }
      }
      
      const { name, description, folderTypeId, parentFolderId, metadataValues: metaVals } = req.body;
      
      // Validate folder type
      const [folderType] = await db.select().from(folderTypes).where(eq(folderTypes.id, folderTypeId));
      if (!folderType) {
        return res.status(400).json({ error: "Invalid folder type" });
      }
      
      // Validate parent folder and nesting rules
      if (parentFolderId) {
        const [parentFolder] = await db.select().from(folders).where(eq(folders.id, parentFolderId));
        if (!parentFolder) {
          return res.status(400).json({ error: "Parent folder not found" });
        }
        
        // Check nesting rules
        const [nestingRule] = await db.select().from(folderTypeNestingRules)
          .where(and(
            eq(folderTypeNestingRules.parentFolderTypeId, parentFolder.folderTypeId),
            eq(folderTypeNestingRules.childFolderTypeId, folderTypeId)
          ));
        if (!nestingRule) {
          return res.status(400).json({ 
            error: `A ${folderType.displayName} cannot be placed inside the selected parent folder` 
          });
        }
      }
      
      // Get next sort order
      const [lastFolder] = await db.select({ maxOrder: sql<number>`COALESCE(MAX(sort_order), -1)` })
        .from(folders)
        .where(and(
          eq(folders.projectId, projectId),
          parentFolderId ? eq(folders.parentFolderId, parentFolderId) : sql`parent_folder_id IS NULL`
        ));
      const nextSortOrder = (lastFolder?.maxOrder ?? -1) + 1;
      
      // Create folder
      const [folder] = await db.insert(folders).values({
        projectId,
        folderTypeId,
        parentFolderId,
        name,
        description,
        sortOrder: nextSortOrder,
        createdBy: dbUser.id,
      }).returning();
      
      // Save metadata values
      if (metaVals && Object.keys(metaVals).length > 0) {
        const metaFields = await db.select().from(folderTypeMetadataFields)
          .where(eq(folderTypeMetadataFields.folderTypeId, folderTypeId));
        
        const valuesToInsert = metaFields
          .filter(field => metaVals[field.fieldName] !== undefined)
          .map(field => ({
            folderId: folder.id,
            metadataFieldId: field.id,
            value: String(metaVals[field.fieldName]),
          }));
        
        if (valuesToInsert.length > 0) {
          await db.insert(folderMetadataValues).values(valuesToInsert);
        }
      }
      
      res.status(201).json(folder);
    } catch (error) {
      console.error("Error creating folder:", error);
      res.status(500).json({ error: "Failed to create folder" });
    }
  });

  /**
   * PATCH /api/folders/:id - Update a folder
   */
  app.patch("/api/folders/:id", isAuthenticated, async (req: any, res) => {
    try {
      const folderId = parseInt(req.params.id);
      const userId = req.user?.claims?.sub;
      
      if (!userId) {
        return res.status(401).json({ error: "Unauthorized" });
      }
      
      const [folder] = await db.select().from(folders).where(eq(folders.id, folderId));
      if (!folder) {
        return res.status(404).json({ error: "Folder not found" });
      }
      
      // Get the database user to check role
      const [dbUser] = await db.select().from(users).where(eq(users.id, userId));
      if (!dbUser) {
        return res.status(401).json({ error: "User not found" });
      }
      
      // Verify project access
      if (dbUser.role !== "super_admin") {
        const [projectAccess] = await db.select().from(userProjectAccess)
          .where(and(
            eq(userProjectAccess.userId, dbUser.id),
            eq(userProjectAccess.projectId, folder.projectId)
          ));
        if (!projectAccess || projectAccess.role === "user") {
          return res.status(403).json({ error: "You need admin access to update folders" });
        }
      }
      
      const { name, description, parentFolderId, metadataValues: metaVals } = req.body;
      
      // If changing parent, validate nesting rules
      if (parentFolderId !== undefined && parentFolderId !== folder.parentFolderId) {
        if (parentFolderId === folderId) {
          return res.status(400).json({ error: "A folder cannot be its own parent" });
        }
        
        if (parentFolderId !== null) {
          const [parentFolder] = await db.select().from(folders).where(eq(folders.id, parentFolderId));
          if (!parentFolder) {
            return res.status(400).json({ error: "Parent folder not found" });
          }
          
          // Check nesting rules - only enforce if rules are defined for the parent folder type
          // If no rules exist for this parent type, allow any nesting (permissive default)
          const parentTypeRules = await db.select().from(folderTypeNestingRules)
            .where(eq(folderTypeNestingRules.parentFolderTypeId, parentFolder.folderTypeId));
          
          if (parentTypeRules.length > 0) {
            // Rules exist for this parent type - check if this child type is allowed
            const isAllowed = parentTypeRules.some(rule => rule.childFolderTypeId === folder.folderTypeId);
            if (!isAllowed) {
              return res.status(400).json({ error: "This folder type cannot be placed inside the selected parent" });
            }
          }
          // If no rules exist for parent type, allow the nesting
        }
      }
      
      // Update folder
      const [updated] = await db.update(folders)
        .set({
          name: name ?? folder.name,
          description: description ?? folder.description,
          parentFolderId: parentFolderId !== undefined ? parentFolderId : folder.parentFolderId,
          updatedAt: new Date().toISOString(),
        })
        .where(eq(folders.id, folderId))
        .returning();
      
      // Update metadata values
      if (metaVals) {
        const metaFields = await db.select().from(folderTypeMetadataFields)
          .where(eq(folderTypeMetadataFields.folderTypeId, folder.folderTypeId));
        
        for (const field of metaFields) {
          if (metaVals[field.fieldName] !== undefined) {
            await db.insert(folderMetadataValues)
              .values({
                folderId,
                metadataFieldId: field.id,
                value: String(metaVals[field.fieldName]),
              })
              .onConflictDoUpdate({
                target: [folderMetadataValues.folderId, folderMetadataValues.metadataFieldId],
                set: { value: String(metaVals[field.fieldName]), updatedAt: new Date().toISOString() },
              });
          }
        }
      }
      
      res.json(updated);
    } catch (error) {
      console.error("Error updating folder:", error);
      res.status(500).json({ error: "Failed to update folder" });
    }
  });

  /**
   * DELETE /api/folders/:id - Delete a folder and optionally its contents
   */
  app.delete("/api/folders/:id", isAuthenticated, async (req: any, res) => {
    try {
      const folderId = parseInt(req.params.id);
      const moveContentsToParent = req.query.moveContentsToParent === "true";
      const userId = req.user?.claims?.sub;
      
      if (!userId) {
        return res.status(401).json({ error: "Unauthorized" });
      }
      
      const [folder] = await db.select().from(folders).where(eq(folders.id, folderId));
      if (!folder) {
        return res.status(404).json({ error: "Folder not found" });
      }
      
      // Get the database user to check role
      const [dbUser] = await db.select().from(users).where(eq(users.id, userId));
      if (!dbUser) {
        return res.status(401).json({ error: "User not found" });
      }
      
      // Verify project access
      if (dbUser.role !== "super_admin") {
        const [projectAccess] = await db.select().from(userProjectAccess)
          .where(and(
            eq(userProjectAccess.userId, dbUser.id),
            eq(userProjectAccess.projectId, folder.projectId)
          ));
        if (!projectAccess || projectAccess.role === "user") {
          return res.status(403).json({ error: "You need admin access to delete folders" });
        }
      }
      
      if (moveContentsToParent) {
        // Move documents to parent folder (or root)
        await db.update(documents)
          .set({ folderId: folder.parentFolderId })
          .where(eq(documents.folderId, folderId));
        
        // Move child folders to parent folder (or root)
        await db.update(folders)
          .set({ parentFolderId: folder.parentFolderId })
          .where(eq(folders.parentFolderId, folderId));
      } else {
        // Move documents in this folder and descendants to root
        const getAllDescendantIds = async (parentId: number): Promise<number[]> => {
          const children = await db.select({ id: folders.id })
            .from(folders)
            .where(eq(folders.parentFolderId, parentId));
          const childIds = children.map(c => c.id);
          const descendantIds: number[] = [];
          for (const childId of childIds) {
            descendantIds.push(childId, ...(await getAllDescendantIds(childId)));
          }
          return descendantIds;
        };
        
        const descendantIds = await getAllDescendantIds(folderId);
        const allFolderIds = [folderId, ...descendantIds];
        
        // Move all documents to root
        for (const id of allFolderIds) {
          await db.update(documents).set({ folderId: null }).where(eq(documents.folderId, id));
        }
      }
      
      // Delete the folder (cascade will handle metadata values and child folders if not moved)
      await db.delete(folders).where(eq(folders.id, folderId));
      
      res.json({ success: true });
    } catch (error) {
      console.error("Error deleting folder:", error);
      res.status(500).json({ error: "Failed to delete folder" });
    }
  });

  /**
   * PATCH /api/documents/:id/folder - Move a document to a folder
   */
  app.patch("/api/documents/:id/folder", isAuthenticated, async (req: any, res) => {
    try {
      const documentId = parseInt(req.params.id);
      const { folderId: targetFolderId } = req.body;
      const userId = req.user?.claims?.sub;
      
      if (!userId) {
        return res.status(401).json({ error: "Unauthorized" });
      }
      
      const [document] = await db.select().from(documents).where(eq(documents.id, documentId));
      if (!document) {
        return res.status(404).json({ error: "Document not found" });
      }
      
      // Get the database user to check role
      const [dbUser] = await db.select().from(users).where(eq(users.id, userId));
      if (!dbUser) {
        return res.status(401).json({ error: "User not found" });
      }
      
      // Verify project access
      if (dbUser.role !== "super_admin" && document.projectId) {
        const [projectAccess] = await db.select().from(userProjectAccess)
          .where(and(
            eq(userProjectAccess.userId, dbUser.id),
            eq(userProjectAccess.projectId, document.projectId)
          ));
        if (!projectAccess) {
          return res.status(403).json({ error: "Access denied to this document" });
        }
      }
      
      // Validate target folder
      if (targetFolderId !== null) {
        const [targetFolder] = await db.select().from(folders).where(eq(folders.id, targetFolderId));
        if (!targetFolder) {
          return res.status(400).json({ error: "Target folder not found" });
        }
        if (document.projectId && targetFolder.projectId !== document.projectId) {
          return res.status(400).json({ error: "Cannot move document to a folder in a different project" });
        }
      }
      
      const [updated] = await db.update(documents)
        .set({ folderId: targetFolderId, updatedAt: new Date().toISOString() })
        .where(eq(documents.id, documentId))
        .returning();
      
      res.json(updated);
    } catch (error) {
      console.error("Error moving document:", error);
      res.status(500).json({ error: "Failed to move document" });
    }
  });

  /**
   * POST /api/documents/:id/metadata - Set document-level metadata values
   */
  app.post("/api/documents/:id/metadata", async (req, res) => {
    try {
      const documentId = parseInt(req.params.id);
      const { values } = req.body;
      const user = (req as any).user;
      
      const [document] = await db.select().from(documents).where(eq(documents.id, documentId));
      if (!document) {
        return res.status(404).json({ error: "Document not found" });
      }
      
      // Get metadata fields for this document's project and analyzer
      if (!document.projectId || !document.analyzerType) {
        return res.status(400).json({ error: "Document must have a project and analyzer type" });
      }
      
      const fields = await db.select().from(documentMetadataFields)
        .where(and(
          eq(documentMetadataFields.projectId, document.projectId),
          eq(documentMetadataFields.analyzerId, document.analyzerType)
        ));
      
      // Save values
      for (const field of fields) {
        if (values[field.fieldName] !== undefined) {
          await db.insert(documentMetadataValues)
            .values({
              documentId,
              metadataFieldId: field.id,
              value: String(values[field.fieldName]),
            })
            .onConflictDoUpdate({
              target: [documentMetadataValues.documentId, documentMetadataValues.metadataFieldId],
              set: { value: String(values[field.fieldName]), updatedAt: new Date().toISOString() },
            });
        }
      }
      
      res.json({ success: true });
    } catch (error) {
      console.error("Error saving document metadata:", error);
      res.status(500).json({ error: "Failed to save document metadata" });
    }
  });

  /**
   * GET /api/documents/:id/metadata - Get document-level metadata values
   */
  app.get("/api/documents/:id/metadata", async (req, res) => {
    try {
      const documentId = parseInt(req.params.id);
      
      const [document] = await db.select().from(documents).where(eq(documents.id, documentId));
      if (!document) {
        return res.status(404).json({ error: "Document not found" });
      }
      
      if (!document.projectId || !document.analyzerType) {
        return res.json({ fields: [], values: {} });
      }
      
      // Get metadata fields
      const fields = await db.select().from(documentMetadataFields)
        .where(and(
          eq(documentMetadataFields.projectId, document.projectId),
          eq(documentMetadataFields.analyzerId, document.analyzerType)
        ))
        .orderBy(documentMetadataFields.displayOrder);
      
      // Get values
      const values = await db.select({
        fieldName: documentMetadataFields.fieldName,
        value: documentMetadataValues.value,
      })
        .from(documentMetadataValues)
        .innerJoin(documentMetadataFields, eq(documentMetadataValues.metadataFieldId, documentMetadataFields.id))
        .where(eq(documentMetadataValues.documentId, documentId));
      
      const valueMap: Record<string, string | null> = {};
      for (const v of values) {
        valueMap[v.fieldName] = v.value;
      }
      
      res.json({ fields, values: valueMap });
    } catch (error) {
      console.error("Error fetching document metadata:", error);
      res.status(500).json({ error: "Failed to fetch document metadata" });
    }
  });

  // ============================================================================
  // Paginated Reports API
  // ============================================================================

  /**
   * GET /api/paginated-reports - Get all paginated reports accessible to user
   */
  app.get("/api/paginated-reports", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) return res.status(401).json({ error: "Unauthorized" });

      const accessInfo = await getUserAccessInfo(userId);
      
      let reports;
      if (accessInfo.isSuperAdmin) {
        reports = await db.select().from(paginatedReports).orderBy(sql`${paginatedReports.updatedAt} DESC NULLS LAST, ${paginatedReports.createdAt} DESC`);
      } else {
        // Get reports owned by user or in accessible projects
        reports = await db.select()
          .from(paginatedReports)
          .where(
            or(
              eq(paginatedReports.ownerId, userId),
              accessInfo.projectIds.length > 0 
                ? inArray(paginatedReports.projectId, accessInfo.projectIds)
                : sql`false`
            )
          )
          .orderBy(sql`${paginatedReports.updatedAt} DESC NULLS LAST, ${paginatedReports.createdAt} DESC`);
      }

      // Enrich with owner info
      const enrichedReports = await Promise.all(reports.map(async (report) => {
        const owner = await db.select().from(users).where(eq(users.id, report.ownerId)).limit(1);
        return {
          ...report,
          ownerName: owner[0] ? `${owner[0].firstName || ''} ${owner[0].lastName || ''}`.trim() || owner[0].email : 'Unknown'
        };
      }));

      res.json(enrichedReports);
    } catch (error) {
      console.error("Error fetching paginated reports:", error);
      res.status(500).json({ error: "Failed to fetch reports" });
    }
  });

  /**
   * GET /api/paginated-reports/:id - Get single report configuration
   */
  app.get("/api/paginated-reports/:id", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) return res.status(401).json({ error: "Unauthorized" });

      const reportId = parseInt(req.params.id);
      if (isNaN(reportId)) return res.status(400).json({ error: "Invalid report ID" });

      const report = await db.select().from(paginatedReports).where(eq(paginatedReports.id, reportId)).limit(1);
      if (!report.length) return res.status(404).json({ error: "Report not found" });

      // Check access
      const accessInfo = await getUserAccessInfo(userId);
      const r = report[0];
      if (!accessInfo.isSuperAdmin && r.ownerId !== userId && r.projectId && !accessInfo.projectIds.includes(r.projectId)) {
        return res.status(403).json({ error: "Access denied" });
      }

      res.json(r);
    } catch (error) {
      console.error("Error fetching paginated report:", error);
      res.status(500).json({ error: "Failed to fetch report" });
    }
  });

  /**
   * POST /api/paginated-reports - Create a new paginated report
   */
  app.post("/api/paginated-reports", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) return res.status(401).json({ error: "Unauthorized" });

      const { name, description, reportType, analyzerId, projectId, clientId, columns, sections, parameters, pageSize, orientation, showHeader, showFooter } = req.body;

      if (!name || !analyzerId) {
        return res.status(400).json({ error: "Name and analyzer ID are required" });
      }

      const result = await db.insert(paginatedReports).values({
        name,
        description: description || null,
        reportType: reportType || 'custom',
        status: 'draft',
        analyzerId,
        projectId: projectId || null,
        clientId: clientId || null,
        ownerId: userId,
        columns: columns || [],
        sections: sections || [],
        parameters: parameters || [],
        pageSize: pageSize || 'letter',
        orientation: orientation || 'portrait',
        showHeader: showHeader !== false,
        showFooter: showFooter !== false,
      }).returning();

      res.status(201).json(result[0]);
    } catch (error) {
      console.error("Error creating paginated report:", error);
      res.status(500).json({ error: "Failed to create report" });
    }
  });

  /**
   * PUT /api/paginated-reports/:id - Update a paginated report
   */
  app.put("/api/paginated-reports/:id", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) return res.status(401).json({ error: "Unauthorized" });

      const reportId = parseInt(req.params.id);
      if (isNaN(reportId)) return res.status(400).json({ error: "Invalid report ID" });

      const existing = await db.select().from(paginatedReports).where(eq(paginatedReports.id, reportId)).limit(1);
      if (!existing.length) return res.status(404).json({ error: "Report not found" });

      // Check ownership or admin
      const accessInfo = await getUserAccessInfo(userId);
      if (!accessInfo.isSuperAdmin && existing[0].ownerId !== userId) {
        return res.status(403).json({ error: "Only owner can edit this report" });
      }

      const { name, description, reportType, status, analyzerId, projectId, clientId, columns, sections, parameters, pageSize, orientation, showHeader, showFooter } = req.body;

      const result = await db.update(paginatedReports)
        .set({
          name: name ?? existing[0].name,
          description: description ?? existing[0].description,
          reportType: reportType ?? existing[0].reportType,
          status: status ?? existing[0].status,
          analyzerId: analyzerId ?? existing[0].analyzerId,
          projectId: projectId !== undefined ? projectId : existing[0].projectId,
          clientId: clientId !== undefined ? clientId : existing[0].clientId,
          columns: columns ?? existing[0].columns,
          sections: sections ?? existing[0].sections,
          parameters: parameters ?? existing[0].parameters,
          pageSize: pageSize ?? existing[0].pageSize,
          orientation: orientation ?? existing[0].orientation,
          showHeader: showHeader !== undefined ? showHeader : existing[0].showHeader,
          showFooter: showFooter !== undefined ? showFooter : existing[0].showFooter,
          updatedAt: new Date().toISOString(),
        })
        .where(eq(paginatedReports.id, reportId))
        .returning();

      res.json(result[0]);
    } catch (error) {
      console.error("Error updating paginated report:", error);
      res.status(500).json({ error: "Failed to update report" });
    }
  });

  /**
   * DELETE /api/paginated-reports/:id - Delete a paginated report
   */
  app.delete("/api/paginated-reports/:id", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) return res.status(401).json({ error: "Unauthorized" });

      const reportId = parseInt(req.params.id);
      if (isNaN(reportId)) return res.status(400).json({ error: "Invalid report ID" });

      const existing = await db.select().from(paginatedReports).where(eq(paginatedReports.id, reportId)).limit(1);
      if (!existing.length) return res.status(404).json({ error: "Report not found" });

      // Check ownership or admin
      const accessInfo = await getUserAccessInfo(userId);
      if (!accessInfo.isSuperAdmin && existing[0].ownerId !== userId) {
        return res.status(403).json({ error: "Only owner can delete this report" });
      }

      await db.delete(paginatedReports).where(eq(paginatedReports.id, reportId));

      res.json({ success: true });
    } catch (error) {
      console.error("Error deleting paginated report:", error);
      res.status(500).json({ error: "Failed to delete report" });
    }
  });

  /**
   * POST /api/paginated-reports/:id/run - Execute a paginated report
   */
  app.post("/api/paginated-reports/:id/run", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) return res.status(401).json({ error: "Unauthorized" });

      const reportId = parseInt(req.params.id);
      if (isNaN(reportId)) return res.status(400).json({ error: "Invalid report ID" });

      const projectId = req.query.projectId ? parseInt(req.query.projectId as string) : null;

      // Get the report template
      const report = await db.select().from(paginatedReports).where(eq(paginatedReports.id, reportId)).limit(1);
      if (!report.length) return res.status(404).json({ error: "Report not found" });

      const reportConfig = report[0];

      // Get user access info
      const accessInfo = await getUserAccessInfo(userId);

      // Authorization check: user must be super admin, owner, or have access to report's project/client
      const isOwner = reportConfig.ownerId === userId;
      const hasProjectAccess = reportConfig.projectId ? accessInfo.projectIds.includes(reportConfig.projectId) : false;
      const hasClientAccess = reportConfig.clientId ? accessInfo.clientIds?.includes(reportConfig.clientId) : false;
      
      if (!accessInfo.isSuperAdmin && !isOwner && !hasProjectAccess && !hasClientAccess) {
        return res.status(403).json({ error: "You don't have access to this report" });
      }

      // Determine which project IDs to query based on report scope
      let queryProjectIds: number[] = [];
      
      // If report is scoped to a specific project, enforce that
      if (reportConfig.projectId) {
        // User must have access to this project
        if (!accessInfo.isSuperAdmin && !accessInfo.projectIds.includes(reportConfig.projectId)) {
          return res.status(403).json({ error: "You don't have access to this report's project" });
        }
        queryProjectIds = [reportConfig.projectId];
      } else if (reportConfig.clientId) {
        // Report is scoped to a client - get all projects for that client the user can access
        const clientProjects = await db.select({ id: projects.id })
          .from(projects)
          .where(eq(projects.clientId, reportConfig.clientId));
        const clientProjectIds = clientProjects.map(p => p.id);
        
        if (accessInfo.isSuperAdmin) {
          queryProjectIds = clientProjectIds;
        } else {
          queryProjectIds = clientProjectIds.filter(pid => accessInfo.projectIds.includes(pid));
        }
      } else if (projectId) {
        // Query param override - user must have access
        if (!accessInfo.isSuperAdmin && !accessInfo.projectIds.includes(projectId)) {
          return res.status(403).json({ error: "You don't have access to this project" });
        }
        queryProjectIds = [projectId];
      } else if (accessInfo.isSuperAdmin) {
        // Super admin without scope - get all projects
        const allProjects = await db.select({ id: projects.id }).from(projects);
        queryProjectIds = allProjects.map(p => p.id);
      } else {
        // Regular user without scope - use their accessible projects
        queryProjectIds = accessInfo.projectIds;
      }

      if (queryProjectIds.length === 0) {
        return res.status(400).json({ error: "No accessible projects found" });
      }

      // Fetch documents matching the analyzer type from accessible projects
      const docs = await db.select().from(documents)
        .where(and(
          eq(documents.extractionStatus, "extracted"),
          eq(documents.analyzerType, reportConfig.analyzerId),
          inArray(documents.projectId, queryProjectIds)
        ));

      if (docs.length === 0) {
        return res.status(400).json({ error: "No extracted documents found matching report criteria" });
      }

      // Get project name for the report
      let projectName = "All Projects";
      if (projectId) {
        const proj = await db.select().from(projects).where(eq(projects.id, projectId)).limit(1);
        if (proj.length) projectName = proj[0].name;
      }

      // Generate Excel based on report type
      const ExcelJS = await import("exceljs");
      const workbook = new ExcelJS.default.Workbook();
      workbook.creator = "PDF Document Analyzer";
      workbook.created = new Date();

      const worksheet = workbook.addWorksheet(reportConfig.name);

      // Add header if enabled
      if (reportConfig.showHeader) {
        worksheet.mergeCells("A1:F1");
        const headerCell = worksheet.getCell("A1");
        headerCell.value = reportConfig.name;
        headerCell.font = { bold: true, size: 16 };
        headerCell.alignment = { horizontal: "center" };
        
        worksheet.mergeCells("A2:F2");
        const subHeaderCell = worksheet.getCell("A2");
        subHeaderCell.value = `Generated: ${new Date().toLocaleDateString()} | Project: ${projectName} | Documents: ${docs.length}`;
        subHeaderCell.font = { size: 10, color: { argb: "FF666666" } };
        subHeaderCell.alignment = { horizontal: "center" };
        
        worksheet.addRow([]);
      }

      // Define columns based on report type
      let columns: { header: string; key: string; width: number }[] = [];
      
      if (reportConfig.reportType === "rent_roll") {
        columns = [
          { header: "Document Name", key: "name", width: 35 },
          { header: "Tenant", key: "tenant", width: 25 },
          { header: "Unit", key: "unit", width: 15 },
          { header: "Lease Start", key: "leaseStart", width: 15 },
          { header: "Lease End", key: "leaseEnd", width: 15 },
          { header: "Monthly Rent", key: "rent", width: 15 },
          { header: "Status", key: "status", width: 15 },
        ];
      } else if (reportConfig.reportType === "critical_dates") {
        columns = [
          { header: "Document Name", key: "name", width: 35 },
          { header: "Date Type", key: "dateType", width: 20 },
          { header: "Date", key: "date", width: 15 },
          { header: "Description", key: "description", width: 40 },
          { header: "Status", key: "status", width: 15 },
        ];
      } else {
        // lease_abstract or custom - use generic structure
        columns = [
          { header: "Document Name", key: "name", width: 35 },
          { header: "Analyzer", key: "analyzer", width: 20 },
          { header: "Extraction Date", key: "extractedAt", width: 18 },
          { header: "Review Status", key: "status", width: 15 },
          { header: "Page Count", key: "pageCount", width: 12 },
        ];
      }

      worksheet.columns = columns;

      // Style header row
      const headerRowNum = reportConfig.showHeader ? 4 : 1;
      const headerRow = worksheet.getRow(headerRowNum);
      headerRow.values = columns.map(c => c.header);
      headerRow.font = { bold: true };
      headerRow.fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FFE0E0E0" },
      };
      headerRow.eachCell((cell) => {
        cell.border = {
          bottom: { style: "thin", color: { argb: "FF999999" } },
        };
      });

      // Add data rows
      docs.forEach((doc, index) => {
        let rowData: Record<string, any> = {};
        
        if (reportConfig.reportType === "rent_roll") {
          rowData = {
            name: doc.name,
            tenant: "—",
            unit: "—",
            leaseStart: "—",
            leaseEnd: "—",
            rent: "—",
            status: doc.reviewCompleted ? "Published" : "In Review",
          };
        } else if (reportConfig.reportType === "critical_dates") {
          rowData = {
            name: doc.name,
            dateType: "Lease Expiration",
            date: "—",
            description: "Critical date from document",
            status: doc.reviewCompleted ? "Published" : "In Review",
          };
        } else {
          rowData = {
            name: doc.name,
            analyzer: reportConfig.analyzerId,
            extractedAt: doc.lastExtractedAt ? new Date(doc.lastExtractedAt).toLocaleDateString() : "—",
            status: doc.reviewCompleted ? "Published" : "In Review",
            pageCount: doc.pageCount || "—",
          };
        }

        const row = worksheet.addRow(rowData);
        if (index % 2 === 1) {
          row.fill = {
            type: "pattern",
            pattern: "solid",
            fgColor: { argb: "FFF5F5F5" },
          };
        }
      });

      // Add footer if enabled
      if (reportConfig.showFooter) {
        worksheet.addRow([]);
        const footerRow = worksheet.addRow([`Total Documents: ${docs.length}`]);
        footerRow.font = { bold: true };
      }

      // Update lastRunAt on the report
      await db.update(paginatedReports)
        .set({ lastRunAt: new Date().toISOString(), updatedAt: new Date().toISOString() })
        .where(eq(paginatedReports.id, reportId));

      // Generate file
      const buffer = await workbook.xlsx.writeBuffer();

      const filename = `${reportConfig.name.replace(/\s+/g, "_")}_${new Date().toISOString().split("T")[0]}.xlsx`;
      
      res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      res.setHeader("Content-Disposition", `attachment; filename="${filename}"`);
      res.send(buffer);
    } catch (error) {
      console.error("Error running paginated report:", error);
      res.status(500).json({ error: "Failed to run report" });
    }
  });

  /**
   * POST /api/paginated-reports/:id/export - Export report for a specific document
   * Body: { documentId: number, format: 'pdf' | 'excel' }
   */
  app.post("/api/paginated-reports/:id/export", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) return res.status(401).json({ error: "Unauthorized" });

      const reportId = parseInt(req.params.id);
      if (isNaN(reportId)) return res.status(400).json({ error: "Invalid report ID" });

      const { documentId, format } = req.body;
      if (!documentId || !format) {
        return res.status(400).json({ error: "documentId and format are required" });
      }
      if (format !== "pdf" && format !== "excel") {
        return res.status(400).json({ error: "format must be 'pdf' or 'excel'" });
      }

      // Get the report template
      const report = await db.select().from(paginatedReports).where(eq(paginatedReports.id, reportId)).limit(1);
      if (!report.length) return res.status(404).json({ error: "Report not found" });
      const reportConfig = report[0];

      // Get user access info
      const accessInfo = await getUserAccessInfo(userId);

      // Authorization check: user must be super admin, owner, or have access to report's project/client
      const isOwner = reportConfig.ownerId === userId;
      const hasProjectAccess = reportConfig.projectId ? accessInfo.projectIds.includes(reportConfig.projectId) : false;
      const hasClientAccess = reportConfig.clientId ? accessInfo.clientIds?.includes(reportConfig.clientId) : false;
      
      if (!accessInfo.isSuperAdmin && !isOwner && !hasProjectAccess && !hasClientAccess) {
        return res.status(403).json({ error: "You don't have access to this report" });
      }

      // Get the document
      const [doc] = await db.select().from(documents).where(eq(documents.id, documentId));
      if (!doc) return res.status(404).json({ error: "Document not found" });

      // Check document access
      if (!accessInfo.isSuperAdmin && doc.projectId && !accessInfo.projectIds.includes(doc.projectId)) {
        return res.status(403).json({ error: "You don't have access to this document" });
      }

      // Verify document uses the same analyzer as the report
      if (doc.analyzerType !== reportConfig.analyzerId) {
        return res.status(400).json({ error: "Document analyzer type does not match report configuration" });
      }

      // Get extracted categories and fields for this document
      const categories = await db.select().from(extractedCategories)
        .where(eq(extractedCategories.documentId, documentId));

      const fields = await db.select().from(extractedFields)
        .where(eq(extractedFields.documentId, documentId));

      // Build document data structure matching the preview component's expectations
      const documentData = {
        id: doc.id,
        name: doc.name,
        categories: categories.map(cat => ({
          name: cat.name,
          label: cat.label,
          fields: fields
            .filter(f => f.categoryId === cat.id)
            .map(f => ({
              name: f.name,
              label: f.label,
              value: f.value !== null ? { type: f.valueType, value: parseValue(f.value, f.valueType) } : null,
              arrayIndex: f.arrayIndex,
            })),
        })),
      };

      // Build export context
      const exportContext: ExportContext = {
        reportName: reportConfig.name,
        sections: reportConfig.sections ?? [],
        layout: reportConfig.layout ?? {},
        pageSize: reportConfig.pageSize ?? "letter",
        orientation: reportConfig.orientation ?? "portrait",
        showHeader: reportConfig.showHeader ?? true,
        showFooter: reportConfig.showFooter ?? true,
        documentData,
        documentName: doc.name,
      };

      let buffer: Buffer;
      let contentType: string;
      let fileExtension: string;

      if (format === "pdf") {
        buffer = await generateReportPdf(exportContext);
        contentType = "application/pdf";
        fileExtension = "pdf";
      } else {
        buffer = await generateReportExcel(exportContext);
        contentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
        fileExtension = "xlsx";
      }

      const safeReportName = reportConfig.name.replace(/[^a-zA-Z0-9-_]/g, "_");
      const safeDocName = doc.name.replace(/[^a-zA-Z0-9-_]/g, "_");
      const filename = `${safeReportName}_${safeDocName}_${new Date().toISOString().split("T")[0]}.${fileExtension}`;

      res.setHeader("Content-Type", contentType);
      res.setHeader("Content-Disposition", `attachment; filename="${filename}"`);
      res.send(buffer);
    } catch (error) {
      console.error("Error exporting paginated report:", error);
      res.status(500).json({ error: "Failed to export report" });
    }
  });

  // ============================================================================
  // Rent Roll Report Builder API
  // ============================================================================

  const rentRollRequestSchema = z.object({
    projectId: z.number().optional(),
    analyzerId: z.string().min(1, "Analyzer ID is required"),
    documentIds: z.array(z.number()).optional(),
    selectedFields: z.array(z.string()).min(1, "At least one field is required"),
    includeDocumentName: z.boolean().optional().default(true),
    includeDocumentStatus: z.boolean().optional().default(true),
    includeExtractedDate: z.boolean().optional().default(true),
    formatted: z.boolean().optional().default(false),
    projectName: z.string().optional(),
  });

  /**
   * POST /api/rent-roll/preview - Generate a preview of rent roll data
   */
  app.post("/api/rent-roll/preview", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) return res.status(401).json({ error: "Unauthorized" });

      // Validate request body
      const parseResult = rentRollRequestSchema.safeParse(req.body);
      if (!parseResult.success) {
        return res.status(400).json({ error: parseResult.error.errors[0].message });
      }

      const { projectId, analyzerId, documentIds, selectedFields, includeDocumentName, includeDocumentStatus, includeExtractedDate } = parseResult.data;

      // Get user access info for multi-tenancy enforcement
      const accessInfo = await getUserAccessInfo(userId);
      const allowedProjectIds = accessInfo.isSuperAdmin ? null : accessInfo.projectIds;

      // If projectId specified, verify user has access
      if (projectId && !accessInfo.isSuperAdmin && !accessInfo.projectIds.includes(projectId)) {
        return res.status(403).json({ error: "You don't have access to this project" });
      }

      // Build base query with access control
      let docsQuery;
      if (accessInfo.isSuperAdmin) {
        if (projectId) {
          docsQuery = db.select().from(documents)
            .where(and(
              eq(documents.extractionStatus, "extracted"),
              eq(documents.analyzerType, analyzerId),
              eq(documents.projectId, projectId)
            ));
        } else {
          docsQuery = db.select().from(documents)
            .where(and(
              eq(documents.extractionStatus, "extracted"),
              eq(documents.analyzerType, analyzerId)
            ));
        }
      } else {
        if (allowedProjectIds && allowedProjectIds.length === 0) {
          return res.json({ columns: [], rows: [], totalDocuments: 0 });
        }
        
        if (projectId) {
          docsQuery = db.select().from(documents)
            .where(and(
              eq(documents.extractionStatus, "extracted"),
              eq(documents.analyzerType, analyzerId),
              eq(documents.projectId, projectId)
            ));
        } else if (allowedProjectIds) {
          docsQuery = db.select().from(documents)
            .where(and(
              eq(documents.extractionStatus, "extracted"),
              eq(documents.analyzerType, analyzerId),
              inArray(documents.projectId, allowedProjectIds)
            ));
        }
      }

      let docs = docsQuery ? await docsQuery : [];

      // Filter to specific document IDs if provided
      if (documentIds && documentIds.length > 0) {
        docs = docs.filter(d => documentIds.includes(d.id));
      }

      // Parse field keys into category.field pairs
      const fieldSelections: { category: string; field: string }[] = selectedFields.map((key: string) => {
        const parts = key.split(".");
        return { category: parts[0], field: parts.slice(1).join(".") };
      });

      // Build columns list
      const columns: { key: string; label: string; type: string }[] = [];
      if (includeDocumentName) {
        columns.push({ key: "documentName", label: "Document Name", type: "string" });
      }
      if (includeDocumentStatus) {
        columns.push({ key: "status", label: "Review Status", type: "string" });
      }
      if (includeExtractedDate) {
        columns.push({ key: "extractedAt", label: "Extracted Date", type: "date" });
      }

      // Get schema info to get proper labels
      const schemaInfo = await db.select().from(fieldSchemaDefinitions)
        .where(eq(fieldSchemaDefinitions.analyzerId, analyzerId));

      const schemaMap = new Map<string, { label: string; type: string }>();
      for (const s of schemaInfo) {
        schemaMap.set(`${s.categoryName}.${s.fieldName}`, { label: s.fieldLabel, type: s.fieldType });
      }

      // Add extracted field columns
      for (const sel of fieldSelections) {
        const key = `${sel.category}.${sel.field}`;
        const info = schemaMap.get(key);
        columns.push({
          key,
          label: info?.label || sel.field,
          type: info?.type || "string",
        });
      }

      // Build rows
      const rows: any[] = [];
      const maxPreviewRows = 100;

      for (const doc of docs.slice(0, maxPreviewRows)) {
        const categories = await db.select().from(extractedCategories)
          .where(eq(extractedCategories.documentId, doc.id));

        const categoryIds = categories.map(c => c.id);
        const categoryNameMap = new Map<number, string>();
        categories.forEach(c => categoryNameMap.set(c.id, c.name));

        const fields = categoryIds.length > 0
          ? await db.select().from(extractedFields).where(inArray(extractedFields.categoryId, categoryIds))
          : [];

        const fieldValues: Record<string, unknown> = {};
        for (const f of fields) {
          const catName = categoryNameMap.get(f.categoryId);
          if (!catName) continue;
          const key = `${catName}.${f.name}`;
          // For array categories, we take the first occurrence (index 0) for simplicity
          // or concatenate if multiple
          if (fieldSelections.some(s => s.category === catName && s.field === f.name)) {
            if (f.arrayIndex === null || f.arrayIndex === 0) {
              fieldValues[key] = f.value;
            }
          }
        }

        rows.push({
          documentId: doc.id,
          documentName: doc.name,
          status: doc.reviewCompleted ? "Published" : "In Review",
          extractedAt: doc.lastExtractedAt,
          fields: fieldValues,
        });
      }

      res.json({
        columns,
        rows,
        totalDocuments: docs.length,
      });
    } catch (error) {
      console.error("Error generating rent roll preview:", error);
      res.status(500).json({ error: "Failed to generate preview" });
    }
  });

  /**
   * POST /api/rent-roll/export - Export rent roll data to Excel
   */
  app.post("/api/rent-roll/export", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) return res.status(401).json({ error: "Unauthorized" });

      // Validate request body
      const parseResult = rentRollRequestSchema.safeParse(req.body);
      if (!parseResult.success) {
        return res.status(400).json({ error: parseResult.error.errors[0].message });
      }

      const { projectId, analyzerId, documentIds, selectedFields, includeDocumentName, includeDocumentStatus, includeExtractedDate, formatted, projectName } = parseResult.data;

      // Get user access info for multi-tenancy enforcement
      const accessInfo = await getUserAccessInfo(userId);
      const allowedProjectIds = accessInfo.isSuperAdmin ? null : accessInfo.projectIds;

      // If projectId specified, verify user has access
      if (projectId && !accessInfo.isSuperAdmin && !accessInfo.projectIds.includes(projectId)) {
        return res.status(403).json({ error: "You don't have access to this project" });
      }

      // Import ExcelJS here
      const ExcelJS = require("exceljs");

      // Build base query with access control
      let docsQuery;
      if (accessInfo.isSuperAdmin) {
        if (projectId) {
          docsQuery = db.select().from(documents)
            .where(and(
              eq(documents.extractionStatus, "extracted"),
              eq(documents.analyzerType, analyzerId),
              eq(documents.projectId, projectId)
            ));
        } else {
          docsQuery = db.select().from(documents)
            .where(and(
              eq(documents.extractionStatus, "extracted"),
              eq(documents.analyzerType, analyzerId)
            ));
        }
      } else {
        if (allowedProjectIds && allowedProjectIds.length === 0) {
          return res.status(400).json({ error: "No accessible documents found" });
        }
        
        if (projectId) {
          docsQuery = db.select().from(documents)
            .where(and(
              eq(documents.extractionStatus, "extracted"),
              eq(documents.analyzerType, analyzerId),
              eq(documents.projectId, projectId)
            ));
        } else if (allowedProjectIds) {
          docsQuery = db.select().from(documents)
            .where(and(
              eq(documents.extractionStatus, "extracted"),
              eq(documents.analyzerType, analyzerId),
              inArray(documents.projectId, allowedProjectIds)
            ));
        }
      }

      let docs = docsQuery ? await docsQuery : [];

      // Filter to specific document IDs if provided (also verify they're in allowed list)
      if (documentIds && documentIds.length > 0) {
        docs = docs.filter(d => documentIds.includes(d.id));
      }

      // Parse field keys
      const fieldSelections: { category: string; field: string }[] = selectedFields.map((key: string) => {
        const parts = key.split(".");
        return { category: parts[0], field: parts.slice(1).join(".") };
      });

      // Get schema info
      const schemaInfo = await db.select().from(fieldSchemaDefinitions)
        .where(eq(fieldSchemaDefinitions.analyzerId, analyzerId));

      const schemaMap = new Map<string, { label: string; type: string; categoryLabel: string }>();
      for (const s of schemaInfo) {
        schemaMap.set(`${s.categoryName}.${s.fieldName}`, { 
          label: s.fieldLabel, 
          type: s.fieldType,
          categoryLabel: s.categoryLabel
        });
      }

      // Build columns
      const columns: { key: string; label: string; type: string }[] = [];
      if (includeDocumentName) {
        columns.push({ key: "documentName", label: "Document Name", type: "string" });
      }
      if (includeDocumentStatus) {
        columns.push({ key: "status", label: "Review Status", type: "string" });
      }
      if (includeExtractedDate) {
        columns.push({ key: "extractedAt", label: "Extracted Date", type: "date" });
      }

      for (const sel of fieldSelections) {
        const key = `${sel.category}.${sel.field}`;
        const info = schemaMap.get(key);
        columns.push({
          key,
          label: info ? `${info.categoryLabel} - ${info.label}` : sel.field,
          type: info?.type || "string",
        });
      }

      // Build rows
      const allRows: any[] = [];
      for (const doc of docs) {
        const categories = await db.select().from(extractedCategories)
          .where(eq(extractedCategories.documentId, doc.id));

        const categoryIds = categories.map(c => c.id);
        const categoryNameMap = new Map<number, string>();
        categories.forEach(c => categoryNameMap.set(c.id, c.name));

        const fields = categoryIds.length > 0
          ? await db.select().from(extractedFields).where(inArray(extractedFields.categoryId, categoryIds))
          : [];

        const fieldValues: Record<string, unknown> = {};
        for (const f of fields) {
          const catName = categoryNameMap.get(f.categoryId);
          if (!catName) continue;
          const key = `${catName}.${f.name}`;
          if (fieldSelections.some(s => s.category === catName && s.field === f.name)) {
            if (f.arrayIndex === null || f.arrayIndex === 0) {
              fieldValues[key] = f.value;
            }
          }
        }

        allRows.push({
          documentId: doc.id,
          documentName: doc.name,
          status: doc.reviewCompleted ? "Published" : "In Review",
          extractedAt: doc.lastExtractedAt,
          fields: fieldValues,
        });
      }

      // Create Excel workbook
      const workbook = new ExcelJS.Workbook();
      workbook.creator = "Contract Intelligence";
      workbook.created = new Date();

      if (formatted) {
        // Use formatted export with professional styling
        // Build document data structure for formatted export
        const formattedData = [];
        for (const doc of docs) {
          const categories = await db.select().from(extractedCategories)
            .where(eq(extractedCategories.documentId, doc.id));

          const categoryData = [];
          for (const cat of categories) {
            const catFields = await db.select().from(extractedFields)
              .where(eq(extractedFields.categoryId, cat.id));
            
            categoryData.push({
              name: cat.name,
              label: cat.name,
              isArray: cat.isArray || false,
              fields: catFields.map(f => ({
                name: f.name,
                label: f.name,
                value: f.value,
                valueType: f.valueType || "string",
                categoryName: cat.name,
                arrayIndex: f.arrayIndex,
              })),
            });
          }

          formattedData.push({
            documentId: doc.id,
            documentName: doc.name,
            analyzerType: doc.analyzerType || analyzerId,
            categories: categoryData,
          });
        }

        await generateFormattedRentRollExport(
          workbook,
          formattedData,
          projectName || "Rent Roll Report",
          analyzerId
        );
      } else {
        // Use standard table export
        const sheet = workbook.addWorksheet("Rent Roll");

        // Add headers
        sheet.columns = columns.map(col => ({
          header: col.label,
          key: col.key,
          width: col.type === "date" ? 15 : Math.max(col.label.length + 5, 20),
        }));

        // Style header row
        const headerRow = sheet.getRow(1);
        headerRow.font = { bold: true };
        headerRow.fill = {
          type: "pattern",
          pattern: "solid",
          fgColor: { argb: "FF003850" },
        };
        headerRow.font = { bold: true, color: { argb: "FFFFFFFF" } };

        // Add data rows
        for (const row of allRows) {
          const rowData: Record<string, unknown> = {};
          for (const col of columns) {
            if (col.key === "documentName") {
              rowData[col.key] = row.documentName;
            } else if (col.key === "status") {
              rowData[col.key] = row.status;
            } else if (col.key === "extractedAt") {
              rowData[col.key] = row.extractedAt ? new Date(row.extractedAt) : null;
            } else {
              rowData[col.key] = row.fields[col.key] ?? "";
            }
          }
          sheet.addRow(rowData);
        }

        // Format date columns
        columns.forEach((col, index) => {
          if (col.type === "date" || col.key === "extractedAt") {
            sheet.getColumn(index + 1).numFmt = "yyyy-mm-dd";
          }
        });

        // Add auto-filter
        sheet.autoFilter = {
          from: { row: 1, column: 1 },
          to: { row: 1, column: columns.length },
        };

        // Freeze header row
        sheet.views = [{ state: "frozen", ySplit: 1 }];
      }

      // Send file
      res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      res.setHeader("Content-Disposition", `attachment; filename=rent-roll-${analyzerId}-${new Date().toISOString().split("T")[0]}.xlsx`);

      await workbook.xlsx.write(res);
      res.end();
    } catch (error) {
      console.error("Error exporting rent roll:", error);
      res.status(500).json({ error: "Failed to export rent roll" });
    }
  });

  // ============================================================================
  // Lease Profile Export API
  // ============================================================================

  /**
   * POST /api/documents/:id/lease-profile - Export lease profile for a single document
   */
  app.post("/api/documents/:id/lease-profile", isAuthenticated, async (req: any, res) => {
    try {
      const userId = req.user?.claims?.sub;
      if (!userId) return res.status(401).json({ error: "Unauthorized" });

      const documentId = parseInt(req.params.id);
      if (isNaN(documentId)) {
        return res.status(400).json({ error: "Invalid document ID" });
      }

      // Get user access info
      const accessInfo = await getUserAccessInfo(userId);

      // Get the document
      const [doc] = await db.select().from(documents).where(eq(documents.id, documentId));
      if (!doc) {
        return res.status(404).json({ error: "Document not found" });
      }

      // Verify user has access to this document's project
      if (!accessInfo.isSuperAdmin && !accessInfo.projectIds.includes(doc.projectId)) {
        return res.status(403).json({ error: "You don't have access to this document" });
      }

      // Get project name
      const [project] = await db.select().from(projects).where(eq(projects.id, doc.projectId));
      const projectName = project?.name || "Lease Profile";

      // Get all categories and fields for this document
      const categories = await db.select().from(extractedCategories)
        .where(eq(extractedCategories.documentId, documentId));

      const categoryData = [];
      for (const cat of categories) {
        const catFields = await db.select().from(extractedFields)
          .where(eq(extractedFields.categoryId, cat.id));
        
        categoryData.push({
          name: cat.name,
          label: cat.name,
          isArray: cat.isArray || false,
          fields: catFields.map(f => ({
            name: f.name,
            label: f.name,
            value: f.value,
            valueType: f.valueType || "string",
            categoryName: cat.name,
            arrayIndex: f.arrayIndex,
          })),
        });
      }

      const documentData = {
        documentId: doc.id,
        documentName: doc.name,
        analyzerType: doc.analyzerType || "unknown",
        categories: categoryData,
      };

      // Create Excel workbook
      const ExcelJS = require("exceljs");
      const workbook = new ExcelJS.Workbook();
      workbook.creator = "Contract Intelligence";
      workbook.created = new Date();

      await generateLeaseProfileExport(
        workbook,
        documentData,
        projectName,
        doc.analyzerType || "unknown"
      );

      // Send file
      res.setHeader("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
      const sanitizedName = doc.name.replace(/[^a-zA-Z0-9\-_]/g, "_").substring(0, 50);
      res.setHeader("Content-Disposition", `attachment; filename=lease-profile-${sanitizedName}-${new Date().toISOString().split("T")[0]}.xlsx`);

      await workbook.xlsx.write(res);
      res.end();
    } catch (error) {
      console.error("Error exporting lease profile:", error);
      res.status(500).json({ error: "Failed to export lease profile" });
    }
  });

  return httpServer;
}
