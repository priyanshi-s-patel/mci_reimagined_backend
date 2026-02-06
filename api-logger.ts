import { db } from "./db";
import { apiLogs } from "@shared/schema";

export interface ApiLogEntry {
  type: string;
  endpoint?: string;
  method?: string;
  requestPayload?: object;
  responsePayload?: object;
  statusCode?: number;
  durationMs?: number;
  errorMessage?: string;
  documentId?: number;
  userId?: string;
}

export async function logApiCall(entry: ApiLogEntry): Promise<void> {
  try {
    await db.insert(apiLogs).values({
      type: entry.type,
      endpoint: entry.endpoint || null,
      method: entry.method || null,
      requestPayload: entry.requestPayload ? JSON.stringify(entry.requestPayload) : null,
      responsePayload: entry.responsePayload ? JSON.stringify(entry.responsePayload) : null,
      statusCode: entry.statusCode || null,
      durationMs: entry.durationMs || null,
      errorMessage: entry.errorMessage || null,
      documentId: entry.documentId || null,
      userId: entry.userId || null,
    });
  } catch (error) {
    console.error("Failed to log API call:", error);
  }
}

export async function logAzureApiCall(options: {
  endpoint: string;
  method: string;
  requestPayload?: object;
  responsePayload?: object;
  statusCode?: number;
  durationMs?: number;
  errorMessage?: string;
  documentId?: number;
  userId?: string;
  success: boolean;
}): Promise<void> {
  await logApiCall({
    type: options.success ? 'azure_api' : 'azure_api_error',
    endpoint: options.endpoint,
    method: options.method,
    requestPayload: options.requestPayload,
    responsePayload: options.responsePayload,
    statusCode: options.statusCode,
    durationMs: options.durationMs,
    errorMessage: options.errorMessage,
    documentId: options.documentId,
    userId: options.userId,
  });
}
