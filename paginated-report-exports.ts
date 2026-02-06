import PDFDocument from "pdfkit";
import ExcelJS from "exceljs";
import type { ReportSectionConfig, ReportFieldConfig, ReportLayoutConfig, FieldFormatType } from "@shared/schema";

interface DocumentExtractedData {
  id: number;
  name: string;
  categories: {
    name: string;
    label: string;
    fields: {
      name: string;
      label: string;
      value: { type: string; value: string | number | boolean | null } | null;
      arrayIndex?: number | null;
    }[];
  }[];
}

export interface ExportContext {
  reportName: string;
  sections: ReportSectionConfig[];
  layout: ReportLayoutConfig;
  pageSize: string;
  orientation: string;
  showHeader: boolean;
  showFooter: boolean;
  documentData: DocumentExtractedData;
  documentName: string;
}

const PAGE_SIZES: Record<string, [number, number]> = {
  letter: [612, 792],
  legal: [612, 1008],
  a4: [595, 842],
};

const COLORS = {
  darkBlue: "#003850",
  lightGray: "#F5F5F5",
  white: "#FFFFFF",
  black: "#000000",
  textMuted: "#666666",
  border: "#CCCCCC",
  success: "#10B981",
};

const EXCEL_COLORS = {
  darkBlue: "FF003850",
  lightGray: "FFF5F5F5",
  white: "FFFFFFFF",
  black: "FF000000",
};

function formatValue(value: string | number | boolean | null | undefined, format: FieldFormatType): string {
  if (value === null || value === undefined || value === "") return "—";
  
  const strValue = String(value);
  
  switch (format) {
    case "currency": {
      const num = parseFloat(strValue);
      if (isNaN(num)) return strValue;
      return new Intl.NumberFormat("en-US", {
        style: "currency",
        currency: "USD",
        minimumFractionDigits: 2,
      }).format(num);
    }
    case "number": {
      const num = parseFloat(strValue);
      if (isNaN(num)) return strValue;
      return new Intl.NumberFormat("en-US").format(num);
    }
    case "percentage": {
      const num = parseFloat(strValue);
      if (isNaN(num)) return strValue;
      return `${num.toFixed(2)}%`;
    }
    case "sqft": {
      const num = parseFloat(strValue);
      if (isNaN(num)) return strValue;
      return `${new Intl.NumberFormat("en-US").format(num)} SF`;
    }
    case "date": {
      try {
        const date = new Date(strValue);
        if (isNaN(date.getTime())) return strValue;
        return date.toLocaleDateString("en-US", {
          year: "numeric",
          month: "2-digit",
          day: "2-digit",
        });
      } catch {
        return strValue;
      }
    }
    case "badge":
      return strValue;
    case "monospace":
    case "address":
    case "text":
    default:
      return strValue;
  }
}

function getFieldValue(
  documentData: DocumentExtractedData,
  fieldKey: string,
  format: FieldFormatType,
  arrayIndex?: number
): string {
  const [catName, fieldName] = fieldKey.split(".");
  if (!catName || !fieldName) return "—";
  
  const category = documentData.categories.find(c => c.name === catName);
  if (!category) return "—";
  
  let field;
  if (arrayIndex !== undefined) {
    field = category.fields.find(f => f.name === fieldName && f.arrayIndex === arrayIndex);
  } else {
    field = category.fields.find(f => f.name === fieldName);
  }
  
  if (!field || !field.value) return "—";
  
  const rawValue = field.value.value;
  return formatValue(rawValue, format);
}

function getArrayDataForSection(
  documentData: DocumentExtractedData,
  fields: ReportFieldConfig[]
): { headers: string[]; rows: string[][] } {
  const headers = fields.filter(f => f.visible).map(f => f.label);
  const rows: string[][] = [];
  
  const arrayCategories: Record<string, Map<number, Record<string, any>>> = {};
  
  for (const cat of documentData.categories) {
    const arrayMap = new Map<number, Record<string, any>>();
    for (const field of cat.fields) {
      if (field.arrayIndex !== null && field.arrayIndex !== undefined) {
        if (!arrayMap.has(field.arrayIndex)) {
          arrayMap.set(field.arrayIndex, {});
        }
        arrayMap.get(field.arrayIndex)![field.name] = field.value?.value;
      }
    }
    if (arrayMap.size > 0) {
      arrayCategories[cat.name] = arrayMap;
    }
  }
  
  let targetCategory: string | null = null;
  for (const field of fields) {
    const [catName] = field.key.split(".");
    if (arrayCategories[catName]) {
      targetCategory = catName;
      break;
    }
  }
  
  if (!targetCategory || !arrayCategories[targetCategory]) {
    return { headers, rows };
  }
  
  const arrayData = arrayCategories[targetCategory];
  const sortedIndices = Array.from(arrayData.keys()).sort((a, b) => a - b);
  
  for (const idx of sortedIndices) {
    const item = arrayData.get(idx)!;
    const row = fields.filter(f => f.visible).map(f => {
      const [, fieldName] = f.key.split(".");
      const rawValue = item[fieldName];
      return formatValue(rawValue, f.format);
    });
    rows.push(row);
  }
  
  return { headers, rows };
}

export async function generateReportPdf(ctx: ExportContext): Promise<Buffer> {
  return new Promise((resolve, reject) => {
    const [baseWidth, baseHeight] = PAGE_SIZES[ctx.pageSize] || PAGE_SIZES.letter;
    const [width, height] = ctx.orientation === "landscape" 
      ? [baseHeight, baseWidth] 
      : [baseWidth, baseHeight];
    
    const doc = new PDFDocument({
      size: [width, height],
      margins: { top: 50, bottom: 50, left: 50, right: 50 },
      bufferPages: true,
    });
    
    const chunks: Buffer[] = [];
    doc.on("data", (chunk) => chunks.push(chunk));
    doc.on("end", () => resolve(Buffer.concat(chunks)));
    doc.on("error", reject);
    
    const contentWidth = width - 100;
    let currentY = 50;
    const leftMargin = 50;
    
    if (ctx.showHeader) {
      doc.fontSize(10).fillColor(COLORS.textMuted);
      doc.text(ctx.reportName, leftMargin, currentY, { align: "left" });
      doc.text(new Date().toLocaleDateString("en-US", {
        year: "numeric",
        month: "short",
        day: "2-digit",
      }), leftMargin, currentY, { align: "right", width: contentWidth });
      currentY += 30;
      
      doc.moveTo(leftMargin, currentY).lineTo(width - 50, currentY).stroke(COLORS.border);
      currentY += 20;
    }
    
    for (const section of ctx.sections.filter(s => s.visible).sort((a, b) => a.sortOrder - b.sortOrder)) {
      if (currentY > height - 100) {
        doc.addPage();
        currentY = 50;
      }
      
      switch (section.type) {
        case "header":
          currentY = renderHeaderSection(doc, section, ctx.documentData, leftMargin, currentY, contentWidth);
          break;
        case "info_grid":
          currentY = renderInfoGridSection(doc, section, ctx.documentData, leftMargin, currentY, contentWidth, height);
          break;
        case "table":
        case "rate_schedule":
        case "options_table":
        case "charges_table":
          currentY = renderTableSection(doc, section, ctx.documentData, leftMargin, currentY, contentWidth, width, height);
          break;
        default:
          currentY = renderInfoGridSection(doc, section, ctx.documentData, leftMargin, currentY, contentWidth, height);
      }
      
      currentY += 20;
    }
    
    if (ctx.showFooter) {
      const pageCount = (doc as any).bufferedPageRange().count;
      for (let i = 0; i < pageCount; i++) {
        doc.switchToPage(i);
        doc.fontSize(9).fillColor(COLORS.textMuted);
        doc.text(
          `Page ${i + 1} of ${pageCount}`,
          0,
          height - 30,
          { align: "center", width }
        );
      }
    }
    
    doc.end();
  });
}

function renderHeaderSection(
  doc: PDFKit.PDFDocument,
  section: ReportSectionConfig,
  documentData: DocumentExtractedData,
  leftMargin: number,
  startY: number,
  contentWidth: number
): number {
  let currentY = startY;
  
  const leaseIdField = section.fields.find(f => 
    f.key.includes("leaseId") || f.key.includes("lease_id")
  );
  const tenantField = section.fields.find(f => 
    f.key.includes("tenantName") || f.key.includes("tenant_name") || f.key.includes("primaryTenant")
  );
  const statusField = section.fields.find(f => 
    f.key.includes("status") || f.key.includes("leaseStatus")
  );
  
  const leaseIdValue = leaseIdField 
    ? getFieldValue(documentData, leaseIdField.key, leaseIdField.format)
    : documentData.name;
  const tenantValue = tenantField 
    ? getFieldValue(documentData, tenantField.key, tenantField.format)
    : documentData.name;
  const statusValue = statusField 
    ? getFieldValue(documentData, statusField.key, statusField.format)
    : "Active";
  
  doc.fontSize(9).fillColor(COLORS.textMuted);
  doc.text(`LEASE ID: ${leaseIdValue}`, leftMargin, currentY);
  
  const badgeX = leftMargin + doc.widthOfString(`LEASE ID: ${leaseIdValue}`) + 10;
  const badgeWidth = doc.widthOfString(statusValue) + 16;
  const badgeHeight = 18;
  
  doc.roundedRect(badgeX, currentY - 2, badgeWidth, badgeHeight, 4)
     .fill(statusValue.toLowerCase() === "active" ? COLORS.success : COLORS.textMuted);
  
  doc.fontSize(9).fillColor(COLORS.white);
  doc.text(statusValue.toUpperCase(), badgeX + 8, currentY + 2);
  
  currentY += 25;
  
  doc.fontSize(20).fillColor(COLORS.black);
  doc.text(tenantValue, leftMargin, currentY);
  currentY += 35;
  
  return currentY;
}

function renderInfoGridSection(
  doc: PDFKit.PDFDocument,
  section: ReportSectionConfig,
  documentData: DocumentExtractedData,
  leftMargin: number,
  startY: number,
  contentWidth: number,
  pageHeight: number
): number {
  let currentY = startY;
  const columns = section.columns ?? 3;
  const columnWidth = contentWidth / columns;
  const visibleFields = section.fields.filter(f => f.visible);
  
  if (section.showTitle !== false && section.title) {
    doc.fontSize(11).fillColor(COLORS.textMuted);
    doc.text(section.title.toUpperCase(), leftMargin, currentY);
    currentY += 20;
  }
  
  if (visibleFields.length === 0) {
    doc.fontSize(10).fillColor(COLORS.textMuted);
    doc.text("No fields configured for this section", leftMargin, currentY, { oblique: true });
    return currentY + 20;
  }
  
  const groupedByColumn: Record<number, ReportFieldConfig[]> = {};
  for (let i = 1; i <= columns; i++) {
    groupedByColumn[i] = visibleFields.filter(f => (f.column ?? 1) === i);
  }
  
  const maxFieldsInColumn = Math.max(
    ...Object.values(groupedByColumn).map(fields => fields.length)
  );
  
  for (let row = 0; row < maxFieldsInColumn; row++) {
    if (currentY > pageHeight - 80) {
      doc.addPage();
      currentY = 50;
    }
    
    for (let col = 1; col <= columns; col++) {
      const field = groupedByColumn[col]?.[row];
      if (!field) continue;
      
      const x = leftMargin + (col - 1) * columnWidth;
      const rawValue = getFieldValue(documentData, field.key, field.format);
      const displayValue = `${field.prefix ?? ""}${rawValue}${field.suffix ?? ""}`;
      
      doc.fontSize(9).fillColor(COLORS.textMuted);
      doc.text(field.label, x, currentY);
      
      doc.fontSize(11).fillColor(COLORS.black);
      if (field.format === "monospace") {
        doc.font("Courier");
      }
      doc.text(displayValue, x, currentY + 12);
      doc.font("Helvetica");
    }
    currentY += 35;
  }
  
  return currentY;
}

function renderTableSection(
  doc: PDFKit.PDFDocument,
  section: ReportSectionConfig,
  documentData: DocumentExtractedData,
  leftMargin: number,
  startY: number,
  contentWidth: number,
  pageWidth: number,
  pageHeight: number
): number {
  let currentY = startY;
  const visibleFields = section.fields.filter(f => f.visible);
  
  if (section.showTitle !== false && section.title) {
    doc.fontSize(11).fillColor(COLORS.textMuted);
    doc.text(section.title.toUpperCase(), leftMargin, currentY);
    currentY += 20;
  }
  
  if (visibleFields.length === 0) {
    doc.fontSize(10).fillColor(COLORS.textMuted);
    doc.text("No columns configured for this table", leftMargin, currentY, { oblique: true });
    return currentY + 20;
  }
  
  const { headers, rows } = getArrayDataForSection(documentData, visibleFields);
  
  if (rows.length === 0) {
    doc.fontSize(10).fillColor(COLORS.textMuted);
    doc.text("No data available for this section", leftMargin, currentY, { oblique: true });
    return currentY + 20;
  }
  
  const colCount = headers.length;
  const colWidth = contentWidth / colCount;
  const rowHeight = 22;
  
  doc.rect(leftMargin, currentY, contentWidth, rowHeight).fill(COLORS.darkBlue);
  
  doc.fontSize(9).fillColor(COLORS.white);
  headers.forEach((header, i) => {
    const x = leftMargin + i * colWidth + 5;
    doc.text(header, x, currentY + 6, { width: colWidth - 10 });
  });
  currentY += rowHeight;
  
  rows.forEach((row, rowIndex) => {
    if (currentY > pageHeight - 60) {
      doc.addPage();
      currentY = 50;
      
      doc.rect(leftMargin, currentY, contentWidth, rowHeight).fill(COLORS.darkBlue);
      doc.fontSize(9).fillColor(COLORS.white);
      headers.forEach((header, i) => {
        const x = leftMargin + i * colWidth + 5;
        doc.text(header, x, currentY + 6, { width: colWidth - 10 });
      });
      currentY += rowHeight;
    }
    
    const bgColor = rowIndex % 2 === 1 ? COLORS.lightGray : COLORS.white;
    doc.rect(leftMargin, currentY, contentWidth, rowHeight).fill(bgColor);
    
    doc.rect(leftMargin, currentY, contentWidth, rowHeight).stroke(COLORS.border);
    
    doc.fontSize(9).fillColor(COLORS.black);
    row.forEach((cell, i) => {
      const field = visibleFields[i];
      const x = leftMargin + i * colWidth + 5;
      
      if (i < colCount - 1) {
        doc.moveTo(leftMargin + (i + 1) * colWidth, currentY)
           .lineTo(leftMargin + (i + 1) * colWidth, currentY + rowHeight)
           .stroke(COLORS.border);
      }
      
      let align: "left" | "center" | "right" = "left";
      if (field?.alignment) {
        align = field.alignment;
      } else if (field?.format === "currency" || field?.format === "number") {
        align = "right";
      }
      
      doc.text(cell, x, currentY + 6, { 
        width: colWidth - 10,
        align,
      });
    });
    
    currentY += rowHeight;
  });
  
  return currentY;
}

export async function generateReportExcel(ctx: ExportContext): Promise<Buffer> {
  const workbook = new ExcelJS.Workbook();
  workbook.creator = "PDF Document Analyzer";
  workbook.created = new Date();
  
  const worksheet = workbook.addWorksheet(ctx.reportName.slice(0, 31));
  
  const thinBorder: Partial<ExcelJS.Border> = { style: "thin", color: { argb: "FF999999" } };
  
  let currentRow = 1;
  
  if (ctx.showHeader) {
    worksheet.mergeCells(currentRow, 1, currentRow, 6);
    const titleCell = worksheet.getCell(currentRow, 1);
    titleCell.value = ctx.reportName;
    titleCell.font = { bold: true, size: 16, color: { argb: EXCEL_COLORS.darkBlue } };
    titleCell.alignment = { horizontal: "left", vertical: "middle" };
    worksheet.getRow(currentRow).height = 30;
    currentRow++;
    
    worksheet.mergeCells(currentRow, 1, currentRow, 6);
    const infoCell = worksheet.getCell(currentRow, 1);
    infoCell.value = `Document: ${ctx.documentName} | Generated: ${new Date().toLocaleDateString("en-US", {
      year: "numeric",
      month: "short",
      day: "2-digit",
    })}`;
    infoCell.font = { size: 10, color: { argb: "FF666666" } };
    infoCell.alignment = { horizontal: "left", vertical: "middle" };
    currentRow += 2;
  }
  
  for (const section of ctx.sections.filter(s => s.visible).sort((a, b) => a.sortOrder - b.sortOrder)) {
    if (section.showTitle !== false && section.title) {
      worksheet.mergeCells(currentRow, 1, currentRow, 4);
      const sectionTitleCell = worksheet.getCell(currentRow, 1);
      sectionTitleCell.value = section.title.toUpperCase();
      sectionTitleCell.font = { bold: true, size: 11, color: { argb: EXCEL_COLORS.darkBlue } };
      sectionTitleCell.alignment = { horizontal: "left", vertical: "middle" };
      currentRow++;
    }
    
    switch (section.type) {
      case "header":
        currentRow = renderExcelHeaderSection(worksheet, section, ctx.documentData, currentRow);
        break;
      case "info_grid":
        currentRow = renderExcelInfoGridSection(worksheet, section, ctx.documentData, currentRow);
        break;
      case "table":
      case "rate_schedule":
      case "options_table":
      case "charges_table":
        currentRow = renderExcelTableSection(worksheet, section, ctx.documentData, currentRow, thinBorder);
        break;
      default:
        currentRow = renderExcelInfoGridSection(worksheet, section, ctx.documentData, currentRow);
    }
    
    currentRow++;
  }
  
  worksheet.columns.forEach((column) => {
    let maxLength = 10;
    column.eachCell?.({ includeEmpty: false }, (cell) => {
      const cellValue = cell.value?.toString() ?? "";
      maxLength = Math.max(maxLength, cellValue.length);
    });
    column.width = Math.min(maxLength + 2, 50);
  });
  
  const buffer = await workbook.xlsx.writeBuffer();
  return Buffer.from(buffer);
}

function renderExcelHeaderSection(
  worksheet: ExcelJS.Worksheet,
  section: ReportSectionConfig,
  documentData: DocumentExtractedData,
  startRow: number
): number {
  let currentRow = startRow;
  
  const leaseIdField = section.fields.find(f => 
    f.key.includes("leaseId") || f.key.includes("lease_id")
  );
  const tenantField = section.fields.find(f => 
    f.key.includes("tenantName") || f.key.includes("tenant_name") || f.key.includes("primaryTenant")
  );
  const statusField = section.fields.find(f => 
    f.key.includes("status") || f.key.includes("leaseStatus")
  );
  
  const leaseIdValue = leaseIdField 
    ? getFieldValue(documentData, leaseIdField.key, leaseIdField.format)
    : documentData.name;
  const tenantValue = tenantField 
    ? getFieldValue(documentData, tenantField.key, tenantField.format)
    : documentData.name;
  const statusValue = statusField 
    ? getFieldValue(documentData, statusField.key, statusField.format)
    : "Active";
  
  worksheet.getCell(currentRow, 1).value = "Lease ID:";
  worksheet.getCell(currentRow, 1).font = { bold: true, size: 10 };
  worksheet.getCell(currentRow, 2).value = leaseIdValue;
  
  worksheet.getCell(currentRow, 3).value = "Status:";
  worksheet.getCell(currentRow, 3).font = { bold: true, size: 10 };
  const statusCell = worksheet.getCell(currentRow, 4);
  statusCell.value = statusValue.toUpperCase();
  statusCell.fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: statusValue.toLowerCase() === "active" ? "FF10B981" : "FF666666" },
  };
  statusCell.font = { bold: true, color: { argb: EXCEL_COLORS.white }, size: 10 };
  statusCell.alignment = { horizontal: "center" };
  currentRow++;
  
  worksheet.mergeCells(currentRow, 1, currentRow, 4);
  const tenantCell = worksheet.getCell(currentRow, 1);
  tenantCell.value = tenantValue;
  tenantCell.font = { bold: true, size: 16 };
  tenantCell.alignment = { horizontal: "left", vertical: "middle" };
  worksheet.getRow(currentRow).height = 25;
  currentRow++;
  
  return currentRow;
}

function renderExcelInfoGridSection(
  worksheet: ExcelJS.Worksheet,
  section: ReportSectionConfig,
  documentData: DocumentExtractedData,
  startRow: number
): number {
  let currentRow = startRow;
  const visibleFields = section.fields.filter(f => f.visible);
  
  if (visibleFields.length === 0) {
    const cell = worksheet.getCell(currentRow, 1);
    cell.value = "No fields configured for this section";
    cell.font = { italic: true, color: { argb: "FF666666" } };
    return currentRow + 1;
  }
  
  for (const field of visibleFields) {
    const rawValue = getFieldValue(documentData, field.key, field.format);
    const displayValue = `${field.prefix ?? ""}${rawValue}${field.suffix ?? ""}`;
    
    const labelCell = worksheet.getCell(currentRow, 1);
    labelCell.value = field.label;
    labelCell.font = { bold: true, size: 10, color: { argb: "FF666666" } };
    
    const valueCell = worksheet.getCell(currentRow, 2);
    valueCell.value = displayValue;
    valueCell.font = { size: 11 };
    
    if (field.format === "monospace") {
      valueCell.font = { ...valueCell.font, name: "Courier New" };
    }
    
    currentRow++;
  }
  
  return currentRow;
}

function renderExcelTableSection(
  worksheet: ExcelJS.Worksheet,
  section: ReportSectionConfig,
  documentData: DocumentExtractedData,
  startRow: number,
  thinBorder: Partial<ExcelJS.Border>
): number {
  let currentRow = startRow;
  const visibleFields = section.fields.filter(f => f.visible);
  
  if (visibleFields.length === 0) {
    const cell = worksheet.getCell(currentRow, 1);
    cell.value = "No columns configured for this table";
    cell.font = { italic: true, color: { argb: "FF666666" } };
    return currentRow + 1;
  }
  
  const { headers, rows } = getArrayDataForSection(documentData, visibleFields);
  
  if (rows.length === 0) {
    const cell = worksheet.getCell(currentRow, 1);
    cell.value = "No data available for this section";
    cell.font = { italic: true, color: { argb: "FF666666" } };
    return currentRow + 1;
  }
  
  headers.forEach((header, i) => {
    const cell = worksheet.getCell(currentRow, i + 1);
    cell.value = header;
    cell.font = { bold: true, color: { argb: EXCEL_COLORS.white }, size: 10 };
    cell.fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: EXCEL_COLORS.darkBlue },
    };
    cell.alignment = { horizontal: "center", vertical: "middle" };
    cell.border = {
      top: thinBorder,
      bottom: thinBorder,
      left: thinBorder,
      right: thinBorder,
    };
  });
  worksheet.getRow(currentRow).height = 22;
  currentRow++;
  
  rows.forEach((row, rowIndex) => {
    const isAlternate = rowIndex % 2 === 1;
    
    row.forEach((cellValue, i) => {
      const field = visibleFields[i];
      const cell = worksheet.getCell(currentRow, i + 1);
      
      if (field?.format === "currency") {
        const numValue = parseFloat(cellValue.replace(/[$,]/g, ""));
        if (!isNaN(numValue)) {
          cell.value = numValue;
          cell.numFmt = "$#,##0.00";
        } else {
          cell.value = cellValue;
        }
      } else if (field?.format === "number") {
        const numValue = parseFloat(cellValue.replace(/,/g, ""));
        if (!isNaN(numValue)) {
          cell.value = numValue;
          cell.numFmt = "#,##0";
        } else {
          cell.value = cellValue;
        }
      } else if (field?.format === "percentage") {
        const numValue = parseFloat(cellValue.replace(/%/g, ""));
        if (!isNaN(numValue)) {
          cell.value = numValue / 100;
          cell.numFmt = "0.00%";
        } else {
          cell.value = cellValue;
        }
      } else if (field?.format === "date") {
        const dateValue = new Date(cellValue);
        if (!isNaN(dateValue.getTime()) && cellValue !== "—") {
          cell.value = dateValue;
          cell.numFmt = "mmm dd, yyyy";
        } else {
          cell.value = cellValue;
        }
      } else {
        cell.value = cellValue;
      }
      
      cell.font = { size: 10 };
      
      if (isAlternate) {
        cell.fill = {
          type: "pattern",
          pattern: "solid",
          fgColor: { argb: EXCEL_COLORS.lightGray },
        };
      }
      
      cell.border = {
        top: thinBorder,
        bottom: thinBorder,
        left: thinBorder,
        right: thinBorder,
      };
      
      let align: "left" | "center" | "right" = "left";
      if (field?.alignment) {
        align = field.alignment;
      } else if (field?.format === "currency" || field?.format === "number" || field?.format === "percentage") {
        align = "right";
      }
      cell.alignment = { horizontal: align, vertical: "middle" };
    });
    
    currentRow++;
  });
  
  return currentRow;
}
