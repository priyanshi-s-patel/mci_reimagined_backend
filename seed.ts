import { db } from "./db";
import { documents, extractedCategories, extractedFields, fieldSchemaDefinitions } from "@shared/schema";
import type { BoundingRegion } from "@shared/schema";
import * as fs from "fs";
import * as path from "path";
import { sql } from "drizzle-orm";

interface SchemaProperty {
  type: string;
  method?: string;
  description?: string;
  enum?: string[];
  properties?: Record<string, SchemaProperty>;
  items?: {
    type: string;
    properties?: Record<string, SchemaProperty>;
  };
}

interface FieldSchema {
  fields: Record<string, SchemaProperty>;
}

interface SchemaFile {
  description: string;
  fieldSchema: FieldSchema;
}

interface ExtractedFieldData {
  type?: string;
  valueString?: string;
  valueNumber?: number;
  valueDate?: string;
  valueBoolean?: boolean;
  content?: string;
  confidence?: number;
  source?: string;
  valueArray?: ExtractedFieldData[];
  valueObject?: Record<string, ExtractedFieldData>;
}

interface ExtractedResult {
  result: {
    contents: Array<{
      fields: Record<string, ExtractedFieldData>;
    }>;
  };
}

function formatLabel(name: string): string {
  return name
    .replace(/([A-Z])/g, " $1")
    .replace(/^./, (str) => str.toUpperCase())
    .trim();
}

function parseSourceToBoundingRegions(source: string | undefined): BoundingRegion[] {
  if (!source) return [];
  
  const regions: BoundingRegion[] = [];
  const regex = /D\((\d+),([\d.]+),([\d.]+),([\d.]+),([\d.]+),([\d.]+),([\d.]+),([\d.]+),([\d.]+)\)/g;
  let match;
  
  while ((match = regex.exec(source)) !== null) {
    const pageNumber = parseInt(match[1], 10);
    const x1 = parseFloat(match[2]);
    const y1 = parseFloat(match[3]);
    const x2 = parseFloat(match[4]);
    const y2 = parseFloat(match[5]);
    const x3 = parseFloat(match[6]);
    const y3 = parseFloat(match[7]);
    const x4 = parseFloat(match[8]);
    const y4 = parseFloat(match[9]);
    
    regions.push({
      pageNumber,
      polygon: [x1, y1, x2, y2, x3, y3, x4, y4],
    });
  }
  
  return regions;
}

function getValue(field: ExtractedFieldData): { value: string | null; type: string } {
  if (field.valueString !== undefined) {
    return { value: field.valueString, type: "string" };
  }
  if (field.valueNumber !== undefined) {
    return { value: String(field.valueNumber), type: "number" };
  }
  if (field.valueDate !== undefined) {
    return { value: field.valueDate, type: "date" };
  }
  if (field.valueBoolean !== undefined) {
    return { value: String(field.valueBoolean), type: "boolean" };
  }
  if (field.content !== undefined) {
    return { value: field.content, type: "string" };
  }
  return { value: null, type: field.type || "string" };
}

async function seed() {
  console.log("Starting database seed...");

  await db.execute(sql`TRUNCATE TABLE extracted_fields, extracted_categories, documents, field_schema_definitions RESTART IDENTITY CASCADE`);

  const schemaPath = path.resolve(process.cwd(), "attached_assets/document-analyzer-schema-compact_1767717831368.json");
  const schemaData: SchemaFile = JSON.parse(fs.readFileSync(schemaPath, "utf-8"));

  console.log("Loading field schema definitions...");
  const schemaDefinitions: Array<{
    categoryName: string;
    categoryLabel: string;
    categoryDescription: string | null;
    categoryIsArray: boolean;
    fieldName: string;
    fieldLabel: string;
    fieldDescription: string | null;
    fieldType: string;
    fieldMethod: string;
    fieldEnumValues: string[] | null;
  }> = [];

  for (const [categoryName, categoryDef] of Object.entries(schemaData.fieldSchema.fields)) {
    const isArray = categoryDef.type === "array";
    const categoryLabel = formatLabel(categoryName);
    const categoryDescription = categoryDef.description || null;

    const properties = isArray
      ? categoryDef.items?.properties || {}
      : categoryDef.properties || {};

    for (const [fieldName, fieldDef] of Object.entries(properties)) {
      if (fieldDef.type === "object" && fieldDef.properties) {
        for (const [nestedFieldName, nestedFieldDef] of Object.entries(fieldDef.properties)) {
          schemaDefinitions.push({
            categoryName,
            categoryLabel,
            categoryDescription,
            categoryIsArray: isArray,
            fieldName: `${fieldName}_${nestedFieldName}`,
            fieldLabel: `${formatLabel(fieldName)} - ${formatLabel(nestedFieldName)}`,
            fieldDescription: nestedFieldDef.description || null,
            fieldType: nestedFieldDef.type,
            fieldMethod: nestedFieldDef.method || "extract",
            fieldEnumValues: nestedFieldDef.enum || null,
          });
        }
      } else if (fieldDef.type !== "array") {
        schemaDefinitions.push({
          categoryName,
          categoryLabel,
          categoryDescription,
          categoryIsArray: isArray,
          fieldName,
          fieldLabel: formatLabel(fieldName),
          fieldDescription: fieldDef.description || null,
          fieldType: fieldDef.type,
          fieldMethod: fieldDef.method || "extract",
          fieldEnumValues: fieldDef.enum || null,
        });
      }
    }
  }

  if (schemaDefinitions.length > 0) {
    await db.insert(fieldSchemaDefinitions).values(schemaDefinitions);
    console.log(`Inserted ${schemaDefinitions.length} field schema definitions`);
  }

  const jsonPath = path.resolve(process.cwd(), "attached_assets/kimco-combined-results.json");
  const rawData: ExtractedResult = JSON.parse(fs.readFileSync(jsonPath, "utf-8"));
  const fieldsData = rawData.result.contents[0].fields;

  const [document] = await db.insert(documents).values({
    name: "Commercial Lease Document",
    description: "Commercial Lease Document Analysis",
    pdfPath: "attached_assets/concatenated-kimco-lease_1767708422966.pdf",
  }).returning();

  console.log(`Created document with ID: ${document.id}`);

  const categoryMap = new Map<string, { id: number; isArray: boolean }>();
  const schemaCategoryInfo = new Map<string, { isArray: boolean; description: string | null }>();

  for (const [categoryName, categoryDef] of Object.entries(schemaData.fieldSchema.fields)) {
    schemaCategoryInfo.set(categoryName, {
      isArray: categoryDef.type === "array",
      description: categoryDef.description || null,
    });
  }

  for (const categoryName of Array.from(schemaCategoryInfo.keys())) {
    const schemaInfo = schemaCategoryInfo.get(categoryName)!;
    const [category] = await db.insert(extractedCategories).values({
      documentId: document.id,
      name: categoryName,
      label: formatLabel(categoryName),
      description: schemaInfo.description,
      isArray: schemaInfo.isArray,
    }).returning();

    categoryMap.set(categoryName, { id: category.id, isArray: schemaInfo.isArray });
  }

  console.log(`Created ${categoryMap.size} categories`);

  const schemaFieldsByCategory = new Map<string, Array<{
    fieldName: string;
    fieldLabel: string;
    fieldDescription: string | null;
    fieldType: string;
    fieldMethod: string;
    fieldEnumValues: string[] | null;
  }>>();

  for (const def of schemaDefinitions) {
    if (!schemaFieldsByCategory.has(def.categoryName)) {
      schemaFieldsByCategory.set(def.categoryName, []);
    }
    schemaFieldsByCategory.get(def.categoryName)!.push({
      fieldName: def.fieldName,
      fieldLabel: def.fieldLabel,
      fieldDescription: def.fieldDescription,
      fieldType: def.fieldType,
      fieldMethod: def.fieldMethod,
      fieldEnumValues: def.fieldEnumValues,
    });
  }

  const extractedByCategory = new Map<string, Map<number, Map<string, ExtractedFieldData>>>();

  for (const [categoryName, categoryData] of Object.entries(fieldsData)) {
    if (!extractedByCategory.has(categoryName)) {
      extractedByCategory.set(categoryName, new Map());
    }
    const categoryExtracted = extractedByCategory.get(categoryName)!;

    if (categoryData.type === "array" && categoryData.valueArray) {
      categoryData.valueArray.forEach((item, index) => {
        if (!categoryExtracted.has(index)) {
          categoryExtracted.set(index, new Map());
        }
        const indexFields = categoryExtracted.get(index)!;

        if (item.type === "object" && item.valueObject) {
          for (const [fieldName, fieldData] of Object.entries(item.valueObject)) {
            if (fieldData.type === "object" && fieldData.valueObject) {
              for (const [nestedName, nestedData] of Object.entries(fieldData.valueObject)) {
                indexFields.set(`${fieldName}_${nestedName}`, nestedData);
              }
            } else {
              indexFields.set(fieldName, fieldData);
            }
          }
        }
      });
    } else if (categoryData.type === "object" && categoryData.valueObject) {
      if (!categoryExtracted.has(0)) {
        categoryExtracted.set(0, new Map());
      }
      const indexFields = categoryExtracted.get(0)!;

      for (const [fieldName, fieldData] of Object.entries(categoryData.valueObject)) {
        if (fieldData.type === "object" && fieldData.valueObject) {
          for (const [nestedName, nestedData] of Object.entries(fieldData.valueObject)) {
            indexFields.set(`${fieldName}_${nestedName}`, nestedData);
          }
        } else {
          indexFields.set(fieldName, fieldData);
        }
      }
    }
  }

  let fieldsInserted = 0;

  for (const [categoryName, categoryInfo] of Array.from(categoryMap.entries())) {
    const extractedData = extractedByCategory.get(categoryName);
    const schemaFields = schemaFieldsByCategory.get(categoryName) || [];

    if (categoryInfo.isArray) {
      const maxIndex = extractedData && extractedData.size > 0
        ? Math.max(...Array.from(extractedData.keys()))
        : -1;

      for (let arrayIndex = 0; arrayIndex <= Math.max(maxIndex, 0); arrayIndex++) {
        const indexFields = extractedData?.get(arrayIndex) || new Map();

        for (const schemaDef of schemaFields) {
          const extractedField = indexFields.get(schemaDef.fieldName);
          const fullFieldName = `${categoryName}_${arrayIndex}_${schemaDef.fieldName}`;

          if (extractedField) {
            const { value, type } = getValue(extractedField);
            const boundingRegions = parseSourceToBoundingRegions(extractedField.source);

            await db.insert(extractedFields).values({
              categoryId: categoryInfo.id,
              documentId: document.id,
              name: fullFieldName,
              label: schemaDef.fieldLabel,
              description: schemaDef.fieldDescription,
              fieldType: schemaDef.fieldType,
              fieldMethod: schemaDef.fieldMethod,
              enumValues: schemaDef.fieldEnumValues,
              category: categoryName,
              arrayIndex,
              value,
              valueType: type,
              confidence: extractedField.confidence || null,
              boundingRegions,
              sourceContent: extractedField.content || value || null,
              userModified: false,
              originalValue: value,
              originalBoundingRegions: boundingRegions,
              originalConfidence: extractedField.confidence || null,
            });
            fieldsInserted++;
          } else {
            await db.insert(extractedFields).values({
              categoryId: categoryInfo.id,
              documentId: document.id,
              name: fullFieldName,
              label: schemaDef.fieldLabel,
              description: schemaDef.fieldDescription,
              fieldType: schemaDef.fieldType,
              fieldMethod: schemaDef.fieldMethod,
              enumValues: schemaDef.fieldEnumValues,
              category: categoryName,
              arrayIndex,
              value: null,
              valueType: schemaDef.fieldType,
              confidence: null,
              boundingRegions: [],
              sourceContent: null,
              userModified: false,
              originalValue: null,
              originalBoundingRegions: [],
              originalConfidence: null,
            });
            fieldsInserted++;
          }
        }
      }
    } else {
      const indexFields = extractedData?.get(0) || new Map();

      for (const schemaDef of schemaFields) {
        const extractedField = indexFields.get(schemaDef.fieldName);
        const fullFieldName = `${categoryName}_${schemaDef.fieldName}`;

        if (extractedField) {
          const { value, type } = getValue(extractedField);
          const boundingRegions = parseSourceToBoundingRegions(extractedField.source);

          await db.insert(extractedFields).values({
            categoryId: categoryInfo.id,
            documentId: document.id,
            name: fullFieldName,
            label: schemaDef.fieldLabel,
            description: schemaDef.fieldDescription,
            fieldType: schemaDef.fieldType,
            fieldMethod: schemaDef.fieldMethod,
            enumValues: schemaDef.fieldEnumValues,
            category: categoryName,
            arrayIndex: null,
            value,
            valueType: type,
            confidence: extractedField.confidence || null,
            boundingRegions,
            sourceContent: extractedField.content || value || null,
            userModified: false,
            originalValue: value,
            originalBoundingRegions: boundingRegions,
            originalConfidence: extractedField.confidence || null,
          });
          fieldsInserted++;
        } else {
          await db.insert(extractedFields).values({
            categoryId: categoryInfo.id,
            documentId: document.id,
            name: fullFieldName,
            label: schemaDef.fieldLabel,
            description: schemaDef.fieldDescription,
            fieldType: schemaDef.fieldType,
            fieldMethod: schemaDef.fieldMethod,
            enumValues: schemaDef.fieldEnumValues,
            category: categoryName,
            arrayIndex: null,
            value: null,
            valueType: schemaDef.fieldType,
            confidence: null,
            boundingRegions: [],
            sourceContent: null,
            userModified: false,
            originalValue: null,
            originalBoundingRegions: [],
            originalConfidence: null,
          });
          fieldsInserted++;
        }
      }
    }
  }

  console.log(`Inserted ${fieldsInserted} fields`);
  console.log("Seed complete!");
  process.exit(0);
}

seed().catch((error) => {
  console.error("Seed failed:", error);
  process.exit(1);
});
