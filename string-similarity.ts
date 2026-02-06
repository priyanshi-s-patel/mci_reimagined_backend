/**
 * Calculate the similarity between two strings using Levenshtein distance.
 * Returns a value between 0 (completely different) and 1 (identical).
 */
export function stringSimilarity(str1: string | null | undefined, str2: string | null | undefined): number {
  // Normalize inputs
  const s1 = normalizeValue(str1);
  const s2 = normalizeValue(str2);
  
  // If both are empty, consider them identical
  if (s1.length === 0 && s2.length === 0) return 1;
  
  // If one is empty and the other is not, they're completely different
  if (s1.length === 0 || s2.length === 0) return 0;
  
  // Calculate Levenshtein distance
  const distance = levenshteinDistance(s1, s2);
  const maxLength = Math.max(s1.length, s2.length);
  
  // Convert distance to similarity (0 to 1)
  return 1 - (distance / maxLength);
}

/**
 * Normalize a value to a comparable string.
 * Handles various types including JSON objects/arrays.
 */
function normalizeValue(value: string | null | undefined): string {
  if (value === null || value === undefined) return "";
  
  // Try to parse as JSON if it looks like JSON
  let parsed = value;
  if (typeof value === "string") {
    try {
      const jsonParsed = JSON.parse(value);
      // For objects/arrays, stringify with sorted keys for consistent comparison
      if (typeof jsonParsed === "object" && jsonParsed !== null) {
        parsed = JSON.stringify(jsonParsed);
      } else {
        parsed = String(jsonParsed);
      }
    } catch {
      // Not JSON, use as-is
      parsed = value;
    }
  }
  
  // Normalize: lowercase, trim, collapse whitespace
  return String(parsed).toLowerCase().trim().replace(/\s+/g, " ");
}

/**
 * Calculate Levenshtein distance between two strings.
 * Uses dynamic programming for efficiency.
 */
function levenshteinDistance(s1: string, s2: string): number {
  const m = s1.length;
  const n = s2.length;
  
  // Create a 2D array to store distances
  const dp: number[][] = Array(m + 1).fill(null).map(() => Array(n + 1).fill(0));
  
  // Initialize first row and column
  for (let i = 0; i <= m; i++) dp[i][0] = i;
  for (let j = 0; j <= n; j++) dp[0][j] = j;
  
  // Fill in the rest of the matrix
  for (let i = 1; i <= m; i++) {
    for (let j = 1; j <= n; j++) {
      if (s1[i - 1] === s2[j - 1]) {
        dp[i][j] = dp[i - 1][j - 1];
      } else {
        dp[i][j] = 1 + Math.min(
          dp[i - 1][j],     // deletion
          dp[i][j - 1],     // insertion
          dp[i - 1][j - 1]  // substitution
        );
      }
    }
  }
  
  return dp[m][n];
}

/**
 * Detect if a field is a date field based on field name or value patterns.
 * Date fields should not have partial credit - they are either right or wrong.
 */
function isDateField(fieldName?: string | null, value?: string | null): boolean {
  // Check field name for date indicators - use specific suffixes/patterns to avoid false positives
  // (e.g., "payday", "holiday", "dayOfWeek" should NOT match)
  if (fieldName) {
    const nameLower = fieldName.toLowerCase();
    // Match fields ending in "date" or containing "date" as a word boundary
    if (nameLower.endsWith('date') || 
        /\bdate\b/.test(nameLower) ||
        nameLower === 'effectivedate' ||
        nameLower === 'enddate' ||
        nameLower === 'startdate' ||
        nameLower === 'duedate' ||
        nameLower === 'expirationdate' ||
        nameLower === 'commencementdate' ||
        nameLower === 'terminationdate') {
      return true;
    }
  }
  
  // Check if value looks like a date
  if (value) {
    const trimmed = value.trim();
    // ISO date format: YYYY-MM-DD
    if (/^\d{4}-\d{2}-\d{2}$/.test(trimmed)) {
      return true;
    }
    // Common date formats: MM/DD/YYYY, DD/MM/YYYY, etc.
    if (/^\d{1,2}[\/\-]\d{1,2}[\/\-]\d{2,4}$/.test(trimmed)) {
      return true;
    }
    // Written dates like "January 15, 2025" or "15 January 2025"
    if (/\b(january|february|march|april|may|june|july|august|september|october|november|december)\b/i.test(trimmed) && /\d{4}/.test(trimmed)) {
      return true;
    }
  }
  
  return false;
}

/**
 * Normalize a date value for comparison.
 * Attempts to parse various date formats and return ISO format for consistency.
 */
function normalizeDateValue(value: string | null | undefined): string {
  if (!value) return "";
  const trimmed = value.trim().toLowerCase();
  
  // Try to parse as a date
  const parsed = new Date(value);
  if (!isNaN(parsed.getTime())) {
    // Return ISO date string for consistent comparison
    return parsed.toISOString().split('T')[0];
  }
  
  // Fallback to normalized string comparison
  return trimmed;
}

/**
 * Categorize a modified field based on similarity between original and current value.
 * 
 * For date fields: Exact match required (no partial credit - right or wrong)
 * For other fields: Uses Levenshtein distance for similarity
 * 
 * @param originalValue - The original AI-extracted value
 * @param currentValue - The current (user-modified) value
 * @param threshold - Similarity threshold (default 0.5 = 50%)
 * @param fieldName - Optional field name to help detect date fields
 * @returns "partial" if similarity >= threshold (non-date only), "wrong" otherwise
 */
export function categorizeModifiedField(
  originalValue: string | null | undefined,
  currentValue: string | null | undefined,
  threshold: number = 0.5,
  fieldName?: string | null
): "partial" | "wrong" {
  // Date fields are always right or wrong - no partial credit
  if (isDateField(fieldName, originalValue) || isDateField(fieldName, currentValue)) {
    // For dates, compare normalized date values
    const normalizedOriginal = normalizeDateValue(originalValue);
    const normalizedCurrent = normalizeDateValue(currentValue);
    
    // If dates are identical after normalization, this shouldn't be categorized as modified
    // But if we're here, the field was marked as modified, so the dates differ
    // Still check for exact match in case of format-only differences
    if (normalizedOriginal === normalizedCurrent) {
      // Same date, different format - shouldn't count as wrong
      // But since this function only categorizes modified fields, 
      // and this is considered "partial" in the non-date sense,
      // for dates we still say "wrong" because we don't give partial credit
      // Actually, if they're equal, the AI was correct - but this function
      // is only called for modified fields. If formats differ, it's still correct.
      // Return partial to avoid penalizing format differences.
      return "partial"; // Format difference only - AI was essentially correct
    }
    
    // Dates that differ are always "wrong" - no partial credit for close dates
    return "wrong";
  }
  
  // For non-date fields, use Levenshtein distance for partial credit
  const similarity = stringSimilarity(originalValue, currentValue);
  return similarity >= threshold ? "partial" : "wrong";
}

/**
 * Calculate AI accuracy metrics for a set of fields.
 * 
 * @param fields - Array of field objects with confirmed, userModified, isNA, originalValue, value, name properties
 * @param similarityThreshold - Threshold for partial vs wrong categorization (default 0.5)
 * @returns Object with totalFields, correctFields, partialFields, wrongFields, naFields, aiAccuracy
 */
export function calculateFieldAccuracyMetrics(
  fields: Array<{
    confirmed?: boolean | null;
    userModified?: boolean | null;
    isNA?: boolean | null;
    originalValue?: string | null;
    value?: unknown;
    name?: string | null;
  }>,
  similarityThreshold: number = 0.5
): {
  totalFields: number;
  correctFields: number;
  partialFields: number;
  wrongFields: number;
  naFields: number;
  aiAccuracy: number | null;
} {
  const totalFields = fields.length;
  const naFields = fields.filter(f => f.isNA === true).length;
  
  // Correct = confirmed and not modified (AI got it right)
  const correctFields = fields.filter(f => f.confirmed === true && f.userModified !== true).length;
  
  // Modified fields need to be categorized
  const modifiedFieldsData = fields.filter(f => f.userModified === true);
  
  let partialFields = 0;
  let wrongFields = 0;
  
  for (const field of modifiedFieldsData) {
    const currentValueStr = field.value !== null && field.value !== undefined 
      ? (typeof field.value === "string" ? field.value : JSON.stringify(field.value))
      : "";
    
    // Pass field name to enable date detection - dates have no partial credit
    const category = categorizeModifiedField(field.originalValue, currentValueStr, similarityThreshold, field.name);
    if (category === "partial") {
      partialFields++;
    } else {
      wrongFields++;
    }
  }
  
  // AI accuracy: (correct + partial) / (total - N/A) * 100
  // Partial means AI was on the right track, just needed minor corrections
  const applicableFields = totalFields - naFields;
  const aiAccuracy = applicableFields > 0 
    ? ((correctFields + partialFields) / applicableFields) * 100 
    : null;
  
  return {
    totalFields,
    correctFields,
    partialFields,
    wrongFields,
    naFields,
    aiAccuracy,
  };
}
