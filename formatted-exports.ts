import ExcelJS from "exceljs";

interface ExtractedFieldData {
  name: string;
  label: string;
  value: string | number | boolean | null;
  valueType: string;
  categoryName: string;
  arrayIndex?: number | null;
}

interface DocumentData {
  documentId: number;
  documentName: string;
  analyzerType: string;
  categories: {
    name: string;
    label: string;
    isArray: boolean;
    fields: ExtractedFieldData[];
  }[];
}

interface RentRollTenant {
  locationTenant: string;
  address: string;
  taxId: string;
  building: string;
  sf: number | null;
  currentRentPerSf: string | number | null;
  currentAnnualRent: number | null;
  initialTermCommencement: string | null;
  renewalTermCommencement: string | null;
  currentTermExpiration: string | null;
  renewByDate: string | null;
  remainingOptions: string | null;
  grossLease: string | null;
  currentTermLessThanYear: string | null;
}

interface RentRollDeal {
  locationTenant: string;
  address: string;
  building: string;
  sf: number | null;
  rentPerSf: number | null;
  annualRent: number | null;
  status: string | null;
  remarks: string | null;
  commissions: number | null;
  tiCost: number | null;
  projectedRentCommencement: string | null;
}

interface RentRollSummary {
  totalSf: number;
  occupiedSf: number;
  occupiedPercent: number;
  vacantSf: number;
  vacantPercent: number;
  dealsSf: number;
  dealsPercent: number;
}

const DARK_BLUE = "FF003850";
const LIGHT_GRAY = "FFF5F5F5";
const WHITE = "FFFFFFFF";
const HEADER_FONT_COLOR = "FFFFFFFF";

const thinBorder: Partial<ExcelJS.Border> = { style: "thin", color: { argb: "FF000000" } };
const mediumBorder: Partial<ExcelJS.Border> = { style: "medium", color: { argb: "FF000000" } };

export function getLeaseFieldMapping(analyzerType: string): Record<string, string[]> {
  const normalizedType = analyzerType.toLowerCase();
  
  const commonMappings: Record<string, string[]> = {
    tenantName: ["tenant_name", "tenantname", "tenant", "location_tenant", "lessee", "lessee_name"],
    address: ["premises_address", "address", "property_address", "location", "street_address"],
    taxId: ["tax_id", "taxid", "parcel_id", "parcel_number", "tax_parcel"],
    building: ["building", "building_name", "property_name", "suite", "unit"],
    squareFeet: ["square_feet", "sf", "sqft", "rentable_sf", "rentable_square_feet", "gla", "premises_area"],
    currentRentPerSf: ["rent_per_sf", "rent_psf", "base_rent_psf", "current_rent_sf", "annual_rent_per_sf"],
    annualRent: ["annual_rent", "total_annual_rent", "base_rent_annual", "current_annual_rent", "yearly_rent"],
    initialTermCommencement: ["initial_term_commencement", "lease_commencement", "commencement_date", "start_date", "initial_commencement"],
    renewalTermCommencement: ["renewal_term_commencement", "renewal_commencement", "renewal_start", "option_commencement"],
    currentTermExpiration: ["current_term_expiration", "expiration_date", "term_expiration", "lease_expiration", "end_date"],
    renewByDate: ["renew_by_date", "renewal_notice_date", "option_notice_date", "renewal_deadline"],
    remainingOptions: ["remaining_options", "renewal_options", "option_terms", "options_remaining"],
    grossLease: ["gross_lease", "lease_type", "is_gross_lease", "net_or_gross"],
    currentTermLessThanYear: ["current_term_less_than_year", "expiring_soon", "short_term"],
    status: ["status", "deal_status", "lease_status", "transaction_status"],
    remarks: ["remarks", "notes", "comments", "description"],
    commissions: ["commissions", "commission", "broker_commission", "leasing_commission"],
    tiCost: ["ti_cost", "tenant_improvement", "ti_allowance", "improvement_cost", "tenant_improvements"],
    projectedRentCommencement: ["projected_rent_commencement", "projected_commencement", "estimated_commencement", "delivery_date"],
  };
  
  if (normalizedType.includes("rent_roll") || normalizedType.includes("rentroll")) {
    return {
      ...commonMappings,
      tenantName: ["tenant_name", "tenantname", "tenant", "location_tenant", "former_tenant"],
    };
  }
  
  if (normalizedType.includes("lease")) {
    return {
      ...commonMappings,
      tenantName: ["lessee", "lessee_name", "tenant_name", "tenant"],
      address: ["premises_address", "leased_premises", "property_address"],
    };
  }
  
  return commonMappings;
}

function findFieldValue(
  data: DocumentData[],
  fieldAliases: string[],
  docIndex: number,
  arrayIndex?: number
): string | number | boolean | null {
  const doc = data[docIndex];
  if (!doc) return null;
  
  for (const category of doc.categories) {
    for (const field of category.fields) {
      const normalizedFieldName = field.name.toLowerCase().replace(/[\s_-]/g, "");
      
      for (const alias of fieldAliases) {
        const normalizedAlias = alias.toLowerCase().replace(/[\s_-]/g, "");
        if (normalizedFieldName === normalizedAlias || normalizedFieldName.includes(normalizedAlias)) {
          if (arrayIndex !== undefined && field.arrayIndex !== arrayIndex) {
            continue;
          }
          return field.value;
        }
      }
    }
  }
  
  return null;
}

function extractTenantsFromData(data: DocumentData[], fieldMapping: Record<string, string[]>): RentRollTenant[] {
  const tenants: RentRollTenant[] = [];
  
  for (let i = 0; i < data.length; i++) {
    const doc = data[i];
    
    const arrayCategories = doc.categories.filter(c => c.isArray);
    if (arrayCategories.length > 0) {
      const tenantCategory = arrayCategories.find(c => 
        c.name.toLowerCase().includes("tenant") || 
        c.name.toLowerCase().includes("lease") ||
        c.name.toLowerCase().includes("occupant")
      );
      
      if (tenantCategory) {
        const maxIndex = Math.max(...tenantCategory.fields.map(f => f.arrayIndex ?? 0), 0);
        
        for (let idx = 0; idx <= maxIndex; idx++) {
          const getFieldForIndex = (aliases: string[]): string | number | boolean | null => {
            for (const field of tenantCategory.fields) {
              if (field.arrayIndex !== idx) continue;
              const normalizedName = field.name.toLowerCase().replace(/[\s_-]/g, "");
              for (const alias of aliases) {
                const normalizedAlias = alias.toLowerCase().replace(/[\s_-]/g, "");
                if (normalizedName === normalizedAlias || normalizedName.includes(normalizedAlias)) {
                  return field.value;
                }
              }
            }
            return null;
          };
          
          tenants.push({
            locationTenant: String(getFieldForIndex(fieldMapping.tenantName) ?? ""),
            address: String(getFieldForIndex(fieldMapping.address) ?? ""),
            taxId: String(getFieldForIndex(fieldMapping.taxId) ?? ""),
            building: String(getFieldForIndex(fieldMapping.building) ?? ""),
            sf: getFieldForIndex(fieldMapping.squareFeet) as number | null,
            currentRentPerSf: getFieldForIndex(fieldMapping.currentRentPerSf) as string | number | null,
            currentAnnualRent: getFieldForIndex(fieldMapping.annualRent) as number | null,
            initialTermCommencement: getFieldForIndex(fieldMapping.initialTermCommencement) as string | null,
            renewalTermCommencement: getFieldForIndex(fieldMapping.renewalTermCommencement) as string | null,
            currentTermExpiration: getFieldForIndex(fieldMapping.currentTermExpiration) as string | null,
            renewByDate: getFieldForIndex(fieldMapping.renewByDate) as string | null,
            remainingOptions: getFieldForIndex(fieldMapping.remainingOptions) as string | null,
            grossLease: getFieldForIndex(fieldMapping.grossLease) as string | null,
            currentTermLessThanYear: getFieldForIndex(fieldMapping.currentTermLessThanYear) as string | null,
          });
        }
        continue;
      }
    }
    
    tenants.push({
      locationTenant: String(findFieldValue(data, fieldMapping.tenantName, i) ?? doc.documentName),
      address: String(findFieldValue(data, fieldMapping.address, i) ?? ""),
      taxId: String(findFieldValue(data, fieldMapping.taxId, i) ?? ""),
      building: String(findFieldValue(data, fieldMapping.building, i) ?? ""),
      sf: findFieldValue(data, fieldMapping.squareFeet, i) as number | null,
      currentRentPerSf: findFieldValue(data, fieldMapping.currentRentPerSf, i) as string | number | null,
      currentAnnualRent: findFieldValue(data, fieldMapping.annualRent, i) as number | null,
      initialTermCommencement: findFieldValue(data, fieldMapping.initialTermCommencement, i) as string | null,
      renewalTermCommencement: findFieldValue(data, fieldMapping.renewalTermCommencement, i) as string | null,
      currentTermExpiration: findFieldValue(data, fieldMapping.currentTermExpiration, i) as string | null,
      renewByDate: findFieldValue(data, fieldMapping.renewByDate, i) as string | null,
      remainingOptions: findFieldValue(data, fieldMapping.remainingOptions, i) as string | null,
      grossLease: findFieldValue(data, fieldMapping.grossLease, i) as string | null,
      currentTermLessThanYear: findFieldValue(data, fieldMapping.currentTermLessThanYear, i) as string | null,
    });
  }
  
  return tenants.filter(t => t.locationTenant || t.sf);
}

function extractDealsFromData(data: DocumentData[], fieldMapping: Record<string, string[]>): RentRollDeal[] {
  const deals: RentRollDeal[] = [];
  
  for (let i = 0; i < data.length; i++) {
    const doc = data[i];
    
    const dealCategory = doc.categories.find(c => 
      c.name.toLowerCase().includes("deal") || 
      c.name.toLowerCase().includes("prospect") ||
      c.name.toLowerCase().includes("pipeline")
    );
    
    if (dealCategory && dealCategory.isArray) {
      const maxIndex = Math.max(...dealCategory.fields.map(f => f.arrayIndex ?? 0), 0);
      
      for (let idx = 0; idx <= maxIndex; idx++) {
        const getFieldForIndex = (aliases: string[]): string | number | boolean | null => {
          for (const field of dealCategory.fields) {
            if (field.arrayIndex !== idx) continue;
            const normalizedName = field.name.toLowerCase().replace(/[\s_-]/g, "");
            for (const alias of aliases) {
              const normalizedAlias = alias.toLowerCase().replace(/[\s_-]/g, "");
              if (normalizedName === normalizedAlias || normalizedName.includes(normalizedAlias)) {
                return field.value;
              }
            }
          }
          return null;
        };
        
        deals.push({
          locationTenant: String(getFieldForIndex(fieldMapping.tenantName) ?? ""),
          address: String(getFieldForIndex(fieldMapping.address) ?? ""),
          building: String(getFieldForIndex(fieldMapping.building) ?? ""),
          sf: getFieldForIndex(fieldMapping.squareFeet) as number | null,
          rentPerSf: getFieldForIndex(fieldMapping.currentRentPerSf) as number | null,
          annualRent: getFieldForIndex(fieldMapping.annualRent) as number | null,
          status: getFieldForIndex(fieldMapping.status) as string | null,
          remarks: getFieldForIndex(fieldMapping.remarks) as string | null,
          commissions: getFieldForIndex(fieldMapping.commissions) as number | null,
          tiCost: getFieldForIndex(fieldMapping.tiCost) as number | null,
          projectedRentCommencement: getFieldForIndex(fieldMapping.projectedRentCommencement) as string | null,
        });
      }
    }
  }
  
  return deals.filter(d => d.locationTenant || d.sf);
}

function calculateSummary(tenants: RentRollTenant[], deals: RentRollDeal[]): RentRollSummary {
  const totalSf = tenants.reduce((sum, t) => sum + (t.sf || 0), 0);
  const occupiedTenants = tenants.filter(t => t.currentAnnualRent && t.currentAnnualRent > 0);
  const occupiedSf = occupiedTenants.reduce((sum, t) => sum + (t.sf || 0), 0);
  const vacantSf = totalSf - occupiedSf;
  const dealsSf = deals.reduce((sum, d) => sum + (d.sf || 0), 0);
  
  return {
    totalSf,
    occupiedSf,
    occupiedPercent: totalSf > 0 ? (occupiedSf / totalSf) * 100 : 0,
    vacantSf,
    vacantPercent: totalSf > 0 ? (vacantSf / totalSf) * 100 : 0,
    dealsSf,
    dealsPercent: totalSf > 0 ? (dealsSf / totalSf) * 100 : 0,
  };
}

function formatCurrency(value: number | null | undefined): string {
  if (value === null || value === undefined) return "";
  return new Intl.NumberFormat("en-US", { style: "currency", currency: "USD", minimumFractionDigits: 0, maximumFractionDigits: 0 }).format(value);
}

function formatNumber(value: number | null | undefined): string {
  if (value === null || value === undefined) return "";
  return new Intl.NumberFormat("en-US").format(value);
}

function formatPercent(value: number | null | undefined): string {
  if (value === null || value === undefined) return "";
  return `${value.toFixed(2)}%`;
}

function getQuarterInfo(date: Date): string {
  const quarter = Math.ceil((date.getMonth() + 1) / 3);
  return `Q${quarter} ${date.getFullYear()}`;
}

function formatDate(date: Date): string {
  return date.toLocaleDateString("en-US", { year: "numeric", month: "long", day: "numeric" });
}

function applyHeaderStyle(cell: ExcelJS.Cell, fontSize: number = 11, bold: boolean = true): void {
  cell.font = { color: { argb: HEADER_FONT_COLOR }, bold, size: fontSize };
  cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: DARK_BLUE } };
  cell.alignment = { horizontal: "center", vertical: "middle" };
}

function applyDataCellStyle(cell: ExcelJS.Cell, isAlternate: boolean): void {
  cell.fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: isAlternate ? LIGHT_GRAY : WHITE },
  };
  cell.border = {
    top: thinBorder,
    bottom: thinBorder,
    left: thinBorder,
    right: thinBorder,
  };
  cell.alignment = { vertical: "middle" };
}

export async function generateFormattedRentRollExport(
  workbook: ExcelJS.Workbook,
  data: DocumentData[],
  projectName: string,
  analyzerType: string
): Promise<ExcelJS.Worksheet> {
  const sheet = workbook.addWorksheet("Rent Roll");
  const fieldMapping = getLeaseFieldMapping(analyzerType);
  const tenants = extractTenantsFromData(data, fieldMapping);
  const deals = extractDealsFromData(data, fieldMapping);
  const summary = calculateSummary(tenants, deals);
  const now = new Date();
  
  const TENANT_COLS = 14;
  const LABEL_COL = 1;
  const DATA_START_COL = 2;
  
  sheet.getColumn(LABEL_COL).width = 3;
  sheet.getColumn(DATA_START_COL).width = 25;
  sheet.getColumn(DATA_START_COL + 1).width = 30;
  sheet.getColumn(DATA_START_COL + 2).width = 12;
  sheet.getColumn(DATA_START_COL + 3).width = 12;
  sheet.getColumn(DATA_START_COL + 4).width = 10;
  sheet.getColumn(DATA_START_COL + 5).width = 15;
  sheet.getColumn(DATA_START_COL + 6).width = 18;
  sheet.getColumn(DATA_START_COL + 7).width = 15;
  sheet.getColumn(DATA_START_COL + 8).width = 15;
  sheet.getColumn(DATA_START_COL + 9).width = 15;
  sheet.getColumn(DATA_START_COL + 10).width = 12;
  sheet.getColumn(DATA_START_COL + 11).width = 12;
  sheet.getColumn(DATA_START_COL + 12).width = 10;
  sheet.getColumn(DATA_START_COL + 13).width = 12;
  
  let currentRow = 1;
  
  sheet.mergeCells(currentRow, DATA_START_COL, currentRow, DATA_START_COL + 3);
  const titleCell = sheet.getCell(currentRow, DATA_START_COL);
  titleCell.value = projectName;
  titleCell.font = { bold: true, size: 18, color: { argb: DARK_BLUE } };
  titleCell.alignment = { horizontal: "left", vertical: "middle" };
  sheet.getRow(currentRow).height = 30;
  
  sheet.mergeCells(currentRow, DATA_START_COL + 6, currentRow, DATA_START_COL + 9);
  const dateCell = sheet.getCell(currentRow, DATA_START_COL + 6);
  dateCell.value = `last updated on ${now.toLocaleDateString("en-US", { month: "numeric", day: "numeric", year: "numeric" })}`;
  dateCell.alignment = { horizontal: "right", vertical: "middle" };
  
  sheet.mergeCells(currentRow, DATA_START_COL + 10, currentRow, DATA_START_COL + 11);
  const quarterCell = sheet.getCell(currentRow, DATA_START_COL + 10);
  quarterCell.value = getQuarterInfo(now);
  quarterCell.font = { bold: true };
  quarterCell.alignment = { horizontal: "center", vertical: "middle" };
  
  sheet.mergeCells(currentRow, DATA_START_COL + 12, currentRow, DATA_START_COL + 13);
  const fullDateCell = sheet.getCell(currentRow, DATA_START_COL + 12);
  fullDateCell.value = formatDate(now);
  fullDateCell.alignment = { horizontal: "right", vertical: "middle" };
  
  currentRow += 2;
  
  const summaryStartRow = currentRow;
  const summaryLabels = ["Total SF", "Current Occupancy", "Current Vacancy", "Current Deals"];
  const summaryData = [
    { sf: summary.totalSf, percent: null, label: "Center SF\nOwned GLA" },
    { sf: summary.occupiedSf, percent: summary.occupiedPercent, label: "SF\n%" },
    { sf: summary.vacantSf, percent: summary.vacantPercent, label: "SF\n%" },
    { sf: summary.dealsSf, percent: summary.dealsPercent, label: "SF\n%" },
  ];
  
  let colOffset = DATA_START_COL;
  for (let i = 0; i < summaryLabels.length; i++) {
    sheet.mergeCells(summaryStartRow, colOffset, summaryStartRow, colOffset + 2);
    const labelCell = sheet.getCell(summaryStartRow, colOffset);
    labelCell.value = summaryLabels[i];
    applyHeaderStyle(labelCell, 10);
    
    sheet.mergeCells(summaryStartRow + 1, colOffset, summaryStartRow + 2, colOffset);
    const typeCell = sheet.getCell(summaryStartRow + 1, colOffset);
    typeCell.value = summaryData[i].label;
    typeCell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
    typeCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: LIGHT_GRAY } };
    typeCell.border = { top: thinBorder, bottom: thinBorder, left: thinBorder, right: thinBorder };
    
    sheet.mergeCells(summaryStartRow + 1, colOffset + 1, summaryStartRow + 1, colOffset + 2);
    const sfCell = sheet.getCell(summaryStartRow + 1, colOffset + 1);
    sfCell.value = formatNumber(summaryData[i].sf);
    sfCell.font = { bold: true, size: 12 };
    sfCell.alignment = { horizontal: "center", vertical: "middle" };
    sfCell.border = { top: thinBorder, bottom: thinBorder, left: thinBorder, right: thinBorder };
    
    sheet.mergeCells(summaryStartRow + 2, colOffset + 1, summaryStartRow + 2, colOffset + 2);
    const percentCell = sheet.getCell(summaryStartRow + 2, colOffset + 1);
    percentCell.value = summaryData[i].percent !== null ? formatPercent(summaryData[i].percent) : "";
    percentCell.font = { bold: true, size: 12 };
    percentCell.alignment = { horizontal: "center", vertical: "middle" };
    percentCell.border = { top: thinBorder, bottom: thinBorder, left: thinBorder, right: thinBorder };
    
    colOffset += 3;
    if (i < summaryLabels.length - 1) {
      colOffset += 1;
    }
  }
  
  currentRow = summaryStartRow + 4;
  
  const tenantHeaders = [
    "Location/\nFormer Tenant",
    "Address",
    "Tax ID#",
    "Building",
    "SF",
    "Current Rent $/SF",
    "Current Annual\nRent",
    "Initial Term\nCommencement",
    "Renewal Term\nCommencement",
    "Current Term\nExpiration",
    "Renew-by\nDate",
    "Remaining\nOptions",
    "Gross\nLease",
    "Current Term\n<=1yr",
  ];
  
  const headerRow = currentRow;
  for (let i = 0; i < tenantHeaders.length; i++) {
    const cell = sheet.getCell(headerRow, DATA_START_COL + i);
    cell.value = tenantHeaders[i];
    applyHeaderStyle(cell, 9);
    cell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
    cell.border = {
      top: mediumBorder,
      bottom: mediumBorder,
      left: i === 0 ? mediumBorder : thinBorder,
      right: i === tenantHeaders.length - 1 ? mediumBorder : thinBorder,
    };
  }
  sheet.getRow(headerRow).height = 35;
  
  currentRow++;
  const tenantDataStartRow = currentRow;
  
  for (let i = 0; i < tenants.length; i++) {
    const tenant = tenants[i];
    const row = sheet.getRow(currentRow);
    const isAlternate = i % 2 === 1;
    
    const values = [
      tenant.locationTenant,
      tenant.address,
      tenant.taxId,
      tenant.building,
      tenant.sf ? formatNumber(tenant.sf) : "",
      typeof tenant.currentRentPerSf === "number" ? `$${tenant.currentRentPerSf.toFixed(2)}` : String(tenant.currentRentPerSf ?? ""),
      tenant.currentAnnualRent ? formatCurrency(tenant.currentAnnualRent) : "",
      tenant.initialTermCommencement ?? "",
      tenant.renewalTermCommencement ?? "",
      tenant.currentTermExpiration ?? "",
      tenant.renewByDate ?? "",
      tenant.remainingOptions ?? "",
      tenant.grossLease ?? "",
      tenant.currentTermLessThanYear ?? "",
    ];
    
    for (let j = 0; j < values.length; j++) {
      const cell = sheet.getCell(currentRow, DATA_START_COL + j);
      cell.value = values[j];
      applyDataCellStyle(cell, isAlternate);
      
      if (j >= 4 && j <= 6) {
        cell.alignment = { horizontal: "right", vertical: "middle" };
      }
      
      if (j === 0) {
        cell.border = { ...cell.border, left: mediumBorder };
      }
      if (j === values.length - 1) {
        cell.border = { ...cell.border, right: mediumBorder };
      }
    }
    
    currentRow++;
  }
  
  const tenantDataEndRow = currentRow - 1;
  
  if (tenants.length > 0) {
    const labelStartRow = tenantDataStartRow;
    const labelEndRow = tenantDataEndRow;
    
    sheet.mergeCells(labelStartRow, LABEL_COL, labelEndRow, LABEL_COL);
    const labelCell = sheet.getCell(labelStartRow, LABEL_COL);
    labelCell.value = "C\nU\nR\nR\nE\nN\nT\n\nT\nE\nN\nA\nN\nT\nS";
    labelCell.font = { bold: true, size: 8 };
    labelCell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
    labelCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: LIGHT_GRAY } };
    labelCell.border = { top: mediumBorder, bottom: mediumBorder, left: mediumBorder, right: thinBorder };
  }
  
  currentRow += 2;
  
  const totalSf = tenants.reduce((sum, t) => sum + (t.sf || 0), 0);
  const totalAnnualRent = tenants.reduce((sum, t) => sum + (t.currentAnnualRent || 0), 0);
  
  sheet.mergeCells(currentRow, DATA_START_COL, currentRow, DATA_START_COL + 3);
  const totalLabelCell = sheet.getCell(currentRow, DATA_START_COL);
  totalLabelCell.value = "TOTAL";
  totalLabelCell.font = { bold: true };
  
  const totalSfCell = sheet.getCell(currentRow, DATA_START_COL + 4);
  totalSfCell.value = `${formatNumber(totalSf)} sq./ft.`;
  totalSfCell.font = { bold: true };
  
  currentRow++;
  
  sheet.mergeCells(currentRow, DATA_START_COL, currentRow, DATA_START_COL + 3);
  const totalRentLabelCell = sheet.getCell(currentRow, DATA_START_COL);
  totalRentLabelCell.value = "TOTAL ANNUAL RENT";
  totalRentLabelCell.font = { bold: true };
  
  const totalRentCell = sheet.getCell(currentRow, DATA_START_COL + 6);
  totalRentCell.value = formatCurrency(totalAnnualRent);
  totalRentCell.font = { bold: true };
  
  currentRow += 3;
  
  if (deals.length > 0) {
    const dealHeaders = [
      "Location/\nTenant",
      "Address",
      "Building",
      "SF",
      "Rent/SF",
      "Annual Rent",
      "Status",
      "Remarks",
      "Commissions",
      "TI Cost\n(Estimated)",
      "Projected Rent\nCommencement",
    ];
    
    const dealHeaderRow = currentRow;
    for (let i = 0; i < dealHeaders.length; i++) {
      const cell = sheet.getCell(dealHeaderRow, DATA_START_COL + i);
      cell.value = dealHeaders[i];
      applyHeaderStyle(cell, 9);
      cell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
      cell.border = {
        top: mediumBorder,
        bottom: mediumBorder,
        left: i === 0 ? mediumBorder : thinBorder,
        right: i === dealHeaders.length - 1 ? mediumBorder : thinBorder,
      };
    }
    sheet.getRow(dealHeaderRow).height = 35;
    
    currentRow++;
    const dealDataStartRow = currentRow;
    
    for (let i = 0; i < deals.length; i++) {
      const deal = deals[i];
      const isAlternate = i % 2 === 1;
      
      const values = [
        deal.locationTenant,
        deal.address,
        deal.building,
        deal.sf ? formatNumber(deal.sf) : "",
        deal.rentPerSf ? `$${deal.rentPerSf.toFixed(2)}` : "",
        deal.annualRent ? formatCurrency(deal.annualRent) : "",
        deal.status ?? "",
        deal.remarks ?? "",
        deal.commissions ? formatCurrency(deal.commissions) : "",
        deal.tiCost ? formatCurrency(deal.tiCost) : "",
        deal.projectedRentCommencement ?? "",
      ];
      
      for (let j = 0; j < values.length; j++) {
        const cell = sheet.getCell(currentRow, DATA_START_COL + j);
        cell.value = values[j];
        applyDataCellStyle(cell, isAlternate);
        
        if (j >= 3 && j <= 5) {
          cell.alignment = { horizontal: "right", vertical: "middle" };
        }
        
        if (j === 0) {
          cell.border = { ...cell.border, left: mediumBorder };
        }
        if (j === values.length - 1) {
          cell.border = { ...cell.border, right: mediumBorder };
        }
      }
      
      currentRow++;
    }
    
    const dealDataEndRow = currentRow - 1;
    
    sheet.mergeCells(dealDataStartRow, LABEL_COL, dealDataEndRow, LABEL_COL);
    const dealLabelCell = sheet.getCell(dealDataStartRow, LABEL_COL);
    dealLabelCell.value = "C\nU\nR\nR\nE\nN\nT\n\nD\nE\nA\nL\nS";
    dealLabelCell.font = { bold: true, size: 8 };
    dealLabelCell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
    dealLabelCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: LIGHT_GRAY } };
    dealLabelCell.border = { top: mediumBorder, bottom: mediumBorder, left: mediumBorder, right: thinBorder };
    
    currentRow += 2;
    
    const dealTotalSf = deals.reduce((sum, d) => sum + (d.sf || 0), 0);
    const dealTotalRent = deals.reduce((sum, d) => sum + (d.annualRent || 0), 0);
    
    sheet.mergeCells(currentRow, DATA_START_COL, currentRow, DATA_START_COL + 2);
    const dealTotalLabelCell = sheet.getCell(currentRow, DATA_START_COL);
    dealTotalLabelCell.value = "TOTAL";
    dealTotalLabelCell.font = { bold: true };
    
    const dealTotalSfCell = sheet.getCell(currentRow, DATA_START_COL + 3);
    dealTotalSfCell.value = formatNumber(dealTotalSf);
    dealTotalSfCell.font = { bold: true };
    
    const dealTotalRentCell = sheet.getCell(currentRow, DATA_START_COL + 5);
    dealTotalRentCell.value = formatCurrency(dealTotalRent);
    dealTotalRentCell.font = { bold: true };
    
    currentRow++;
    
    sheet.mergeCells(currentRow, DATA_START_COL, currentRow, DATA_START_COL + 2);
    const dealRentDeltaLabelCell = sheet.getCell(currentRow, DATA_START_COL);
    dealRentDeltaLabelCell.value = "TOTAL ANNUAL RENT Δ";
    dealRentDeltaLabelCell.font = { bold: true };
    
    const dealRentDeltaCell = sheet.getCell(currentRow, DATA_START_COL + 5);
    dealRentDeltaCell.value = formatCurrency(dealTotalRent);
    dealRentDeltaCell.font = { bold: true };
  }
  
  currentRow += 2;
  const footerCell = sheet.getCell(currentRow, DATA_START_COL + 13);
  footerCell.value = "Page 1 of 1";
  footerCell.alignment = { horizontal: "right" };
  
  return sheet;
}

interface LeaseProfileData {
  databaseName: string;
  leaseId: string;
  masterOccupantId: string;
  tenantName: string;
  propertyName: string;
  address: string;
  cityStateZip: string;
  billToAddress: string;
  billToCityStateZip: string;
  legalName: string;
  contactName: string;
  phoneNo: string;
  faxNo: string;
  tenantId: string;
  tenantTypeId: string;
  sicGroup: string;
  naicsCode: string;
  leaseStop: string;
  buildingId: string;
  suiteId: string;
  leasedSqft: number | null;
  proRataShare: number | null;
  annMktRentPsf: number | null;
  occupancyStatus: string;
  executionDate: string;
  beginningDate: string;
  occupancyDate: string;
  rentStartDate: string;
  expirationDate: string;
  vacateDate: string;
  recurringCharges: {
    category: string;
    description: string;
    sqft: number | null;
    effectiveDate: string;
    monthlyAmount: number | null;
    annualAmount: number | null;
    amountPsf: number | null;
  }[];
  rateChangeSchedule: {
    effectiveDate: string;
    monthlyAmount: number | null;
    annualAmount: number | null;
    amountPsf: number | null;
  }[];
  leaseNotes: {
    effectiveDate: string;
    ref1: string;
    ref2: string;
    note: string;
  }[];
  leaseOptions: {
    number: number;
    effectiveDate: string;
    type: string;
    noticeDate: string;
    cellSiteId: string;
    sqft: number | null;
    term: number | null;
    rate: number | null;
    notes: string;
  }[];
}

function getLeaseProfileFieldMapping(): Record<string, string[]> {
  return {
    databaseName: ["database_name", "database", "db_name", "system_name"],
    leaseId: ["lease_id", "leaseid", "lease_number", "contract_id", "agreement_id"],
    masterOccupantId: ["master_occupant_id", "occupant_id", "master_id", "tenant_master_id"],
    tenantName: ["tenant_name", "tenantname", "tenant", "lessee", "lessee_name", "occupant_name"],
    propertyName: ["property_name", "building_name", "center_name", "premises_name", "property"],
    address: ["address", "street_address", "premises_address", "property_address", "street"],
    cityStateZip: ["city_state_zip", "citystatezip", "city", "location"],
    billToAddress: ["bill_to_address", "billing_address", "invoice_address"],
    billToCityStateZip: ["bill_to_city_state_zip", "billing_city"],
    legalName: ["legal_name", "legalname", "legal_entity", "entity_name"],
    contactName: ["contact_name", "contact", "primary_contact", "contact_person"],
    phoneNo: ["phone", "phone_no", "telephone", "phone_number", "contact_phone"],
    faxNo: ["fax", "fax_no", "fax_number"],
    tenantId: ["tenant_id", "tenantid", "tenant_code"],
    tenantTypeId: ["tenant_type_id", "tenant_type", "type_id"],
    sicGroup: ["sic_group", "sic_code", "sic", "industry_code"],
    naicsCode: ["naics_code", "naics", "naics_number"],
    leaseStop: ["lease_stop", "stop_billing", "billing_stop"],
    buildingId: ["building_id", "buildingid", "bldg_id", "property_id"],
    suiteId: ["suite_id", "suiteid", "suite", "unit_id", "unit", "space_id"],
    leasedSqft: ["leased_sqft", "leasedsqft", "rentable_sf", "square_feet", "sf", "sqft", "premises_area", "gla"],
    proRataShare: ["pro_rata_share", "proratashare", "pro_rata", "share_percentage"],
    annMktRentPsf: ["ann_mkt_rent_psf", "annual_market_rent_psf", "market_rent_psf", "market_rent"],
    occupancyStatus: ["occupancy_status", "occupancystatus", "status", "lease_status"],
    executionDate: ["execution_date", "execution", "executed_date", "signing_date", "agreement_date"],
    beginningDate: ["beginning_date", "beginning", "start_date", "commencement_date", "lease_commencement"],
    occupancyDate: ["occupancy_date", "occupancy", "move_in_date", "possession_date"],
    rentStartDate: ["rent_start_date", "rent_start", "rent_commencement", "first_rent_date"],
    expirationDate: ["expiration_date", "expiration", "end_date", "term_expiration", "lease_expiration"],
    vacateDate: ["vacate_date", "vacate", "move_out_date", "surrender_date"],
    baseRent: ["base_rent", "rent", "monthly_rent", "annual_rent"],
    camCharges: ["cam", "cam_charges", "common_area_maintenance"],
    insuranceCharges: ["insurance", "ins", "insurance_charges"],
    rentEscalation: ["rent_escalation", "escalation", "rent_increase", "annual_increase"],
    optionType: ["option_type", "renewal_option", "option"],
    optionTerm: ["option_term", "renewal_term", "term_months"],
    noticeDate: ["notice_date", "notice_period", "notice_deadline"],
    notes: ["notes", "comments", "remarks", "lease_notes"],
  };
}

function extractLeaseProfileData(documentData: DocumentData): LeaseProfileData {
  const fieldMapping = getLeaseProfileFieldMapping();
  
  const findField = (aliases: string[], arrayIndex?: number): string | number | boolean | null => {
    for (const category of documentData.categories) {
      for (const field of category.fields) {
        const normalizedFieldName = field.name.toLowerCase().replace(/[\s_-]/g, "");
        
        for (const alias of aliases) {
          const normalizedAlias = alias.toLowerCase().replace(/[\s_-]/g, "");
          if (normalizedFieldName === normalizedAlias || normalizedFieldName.includes(normalizedAlias)) {
            if (arrayIndex !== undefined && field.arrayIndex !== arrayIndex) {
              continue;
            }
            return field.value;
          }
        }
      }
    }
    return null;
  };

  const extractArrayData = (
    categoryPatterns: string[],
    fieldMappings: Record<string, string[]>
  ): Record<string, string | number | boolean | null>[] => {
    const results: Record<string, string | number | boolean | null>[] = [];
    
    for (const category of documentData.categories) {
      if (!category.isArray) continue;
      
      const categoryMatch = categoryPatterns.some(pattern => 
        category.name.toLowerCase().includes(pattern.toLowerCase())
      );
      
      if (categoryMatch) {
        const maxIndex = Math.max(...category.fields.map(f => f.arrayIndex ?? 0), 0);
        
        for (let idx = 0; idx <= maxIndex; idx++) {
          const item: Record<string, string | number | boolean | null> = {};
          
          for (const [key, aliases] of Object.entries(fieldMappings)) {
            for (const field of category.fields) {
              if (field.arrayIndex !== idx) continue;
              const normalizedName = field.name.toLowerCase().replace(/[\s_-]/g, "");
              for (const alias of aliases) {
                const normalizedAlias = alias.toLowerCase().replace(/[\s_-]/g, "");
                if (normalizedName === normalizedAlias || normalizedName.includes(normalizedAlias)) {
                  item[key] = field.value;
                  break;
                }
              }
            }
          }
          
          if (Object.keys(item).length > 0) {
            results.push(item);
          }
        }
      }
    }
    
    return results;
  };

  const recurringChargesData = extractArrayData(
    ["charge", "recurring", "rent_schedule", "billing"],
    {
      category: ["category", "cat", "charge_type", "type"],
      description: ["description", "desc", "charge_description", "name"],
      sqft: ["sqft", "sf", "square_feet"],
      effectiveDate: ["effective_date", "effective", "start_date", "date"],
      monthlyAmount: ["monthly_amount", "monthly", "monthly_rent"],
      annualAmount: ["annual_amount", "annual", "annual_rent", "yearly"],
      amountPsf: ["amount_psf", "psf", "per_sf", "rate_psf"],
    }
  );

  const rateScheduleData = extractArrayData(
    ["rate_change", "escalation", "rent_schedule", "rate_schedule"],
    {
      effectiveDate: ["effective_date", "effective", "date", "start_date"],
      monthlyAmount: ["monthly_amount", "monthly", "monthly_rent"],
      annualAmount: ["annual_amount", "annual", "annual_rent"],
      amountPsf: ["amount_psf", "psf", "per_sf"],
    }
  );

  const leaseNotesData = extractArrayData(
    ["notes", "lease_notes", "comments"],
    {
      effectiveDate: ["effective_date", "date"],
      ref1: ["ref_1", "ref1", "reference_1", "reference"],
      ref2: ["ref_2", "ref2", "reference_2"],
      note: ["note", "notes", "comment", "text"],
    }
  );

  const leaseOptionsData = extractArrayData(
    ["option", "renewal", "lease_option"],
    {
      number: ["number", "num", "option_number", "sequence"],
      effectiveDate: ["effective_date", "effective", "date", "start_date"],
      type: ["type", "option_type", "kind"],
      noticeDate: ["notice_date", "notice"],
      cellSiteId: ["cell_site_id", "site_id", "site"],
      sqft: ["sqft", "sf", "square_feet"],
      term: ["term", "term_months", "duration"],
      rate: ["rate", "rent_rate", "amount"],
      notes: ["notes", "note", "comments"],
    }
  );

  return {
    databaseName: String(findField(fieldMapping.databaseName) ?? ""),
    leaseId: String(findField(fieldMapping.leaseId) ?? ""),
    masterOccupantId: String(findField(fieldMapping.masterOccupantId) ?? ""),
    tenantName: String(findField(fieldMapping.tenantName) ?? documentData.documentName),
    propertyName: String(findField(fieldMapping.propertyName) ?? ""),
    address: String(findField(fieldMapping.address) ?? ""),
    cityStateZip: String(findField(fieldMapping.cityStateZip) ?? ""),
    billToAddress: String(findField(fieldMapping.billToAddress) ?? ""),
    billToCityStateZip: String(findField(fieldMapping.billToCityStateZip) ?? ""),
    legalName: String(findField(fieldMapping.legalName) ?? ""),
    contactName: String(findField(fieldMapping.contactName) ?? ""),
    phoneNo: String(findField(fieldMapping.phoneNo) ?? ""),
    faxNo: String(findField(fieldMapping.faxNo) ?? ""),
    tenantId: String(findField(fieldMapping.tenantId) ?? ""),
    tenantTypeId: String(findField(fieldMapping.tenantTypeId) ?? ""),
    sicGroup: String(findField(fieldMapping.sicGroup) ?? ""),
    naicsCode: String(findField(fieldMapping.naicsCode) ?? ""),
    leaseStop: String(findField(fieldMapping.leaseStop) ?? "No"),
    buildingId: String(findField(fieldMapping.buildingId) ?? ""),
    suiteId: String(findField(fieldMapping.suiteId) ?? ""),
    leasedSqft: findField(fieldMapping.leasedSqft) as number | null,
    proRataShare: findField(fieldMapping.proRataShare) as number | null,
    annMktRentPsf: findField(fieldMapping.annMktRentPsf) as number | null,
    occupancyStatus: String(findField(fieldMapping.occupancyStatus) ?? ""),
    executionDate: String(findField(fieldMapping.executionDate) ?? ""),
    beginningDate: String(findField(fieldMapping.beginningDate) ?? ""),
    occupancyDate: String(findField(fieldMapping.occupancyDate) ?? ""),
    rentStartDate: String(findField(fieldMapping.rentStartDate) ?? ""),
    expirationDate: String(findField(fieldMapping.expirationDate) ?? ""),
    vacateDate: String(findField(fieldMapping.vacateDate) ?? ""),
    recurringCharges: recurringChargesData.map((item, idx) => ({
      category: String(item.category ?? ""),
      description: String(item.description ?? ""),
      sqft: item.sqft as number | null,
      effectiveDate: String(item.effectiveDate ?? ""),
      monthlyAmount: item.monthlyAmount as number | null,
      annualAmount: item.annualAmount as number | null,
      amountPsf: item.amountPsf as number | null,
    })),
    rateChangeSchedule: rateScheduleData.map(item => ({
      effectiveDate: String(item.effectiveDate ?? ""),
      monthlyAmount: item.monthlyAmount as number | null,
      annualAmount: item.annualAmount as number | null,
      amountPsf: item.amountPsf as number | null,
    })),
    leaseNotes: leaseNotesData.map(item => ({
      effectiveDate: String(item.effectiveDate ?? ""),
      ref1: String(item.ref1 ?? ""),
      ref2: String(item.ref2 ?? ""),
      note: String(item.note ?? ""),
    })),
    leaseOptions: leaseOptionsData.map((item, idx) => ({
      number: (item.number as number) ?? idx + 1,
      effectiveDate: String(item.effectiveDate ?? ""),
      type: String(item.type ?? ""),
      noticeDate: String(item.noticeDate ?? ""),
      cellSiteId: String(item.cellSiteId ?? ""),
      sqft: item.sqft as number | null,
      term: item.term as number | null,
      rate: item.rate as number | null,
      notes: String(item.notes ?? ""),
    })),
  };
}

function formatCurrencyWithDecimals(value: number | null | undefined): string {
  if (value === null || value === undefined) return "";
  return new Intl.NumberFormat("en-US", { 
    style: "currency", 
    currency: "USD", 
    minimumFractionDigits: 2, 
    maximumFractionDigits: 2 
  }).format(value);
}

function formatDecimal(value: number | null | undefined, decimals: number = 2): string {
  if (value === null || value === undefined) return "";
  return value.toFixed(decimals);
}

export async function generateLeaseProfileExport(
  workbook: ExcelJS.Workbook,
  documentData: DocumentData,
  projectName: string,
  analyzerType: string
): Promise<ExcelJS.Worksheet> {
  const sheet = workbook.addWorksheet("Lease Profile");
  const profileData = extractLeaseProfileData(documentData);
  const now = new Date();
  
  const COL_A = 1;
  const COL_B = 2;
  const COL_C = 3;
  const COL_D = 4;
  const COL_E = 5;
  const COL_F = 6;
  const COL_G = 7;
  const COL_H = 8;
  const COL_I = 9;
  const COL_J = 10;
  const COL_K = 11;
  const COL_L = 12;
  
  sheet.getColumn(COL_A).width = 12;
  sheet.getColumn(COL_B).width = 18;
  sheet.getColumn(COL_C).width = 15;
  sheet.getColumn(COL_D).width = 12;
  sheet.getColumn(COL_E).width = 12;
  sheet.getColumn(COL_F).width = 14;
  sheet.getColumn(COL_G).width = 14;
  sheet.getColumn(COL_H).width = 14;
  sheet.getColumn(COL_I).width = 14;
  sheet.getColumn(COL_J).width = 14;
  sheet.getColumn(COL_K).width = 10;
  sheet.getColumn(COL_L).width = 10;
  
  let currentRow = 1;
  
  const dbCell = sheet.getCell(currentRow, COL_A);
  dbCell.value = "Database:";
  dbCell.font = { bold: true, size: 9 };
  
  sheet.mergeCells(currentRow, COL_B, currentRow, COL_C);
  const dbValueCell = sheet.getCell(currentRow, COL_B);
  dbValueCell.value = profileData.databaseName || projectName;
  dbValueCell.font = { size: 9 };
  
  sheet.mergeCells(currentRow, COL_E, currentRow, COL_H);
  const titleCell = sheet.getCell(currentRow, COL_E);
  titleCell.value = "Lease Profile";
  titleCell.font = { bold: true, size: 14, color: { argb: DARK_BLUE } };
  titleCell.alignment = { horizontal: "center", vertical: "middle" };
  
  const pageCell = sheet.getCell(currentRow, COL_K);
  pageCell.value = "Page:";
  pageCell.font = { size: 9 };
  pageCell.alignment = { horizontal: "right" };
  
  const pageNumCell = sheet.getCell(currentRow, COL_L);
  pageNumCell.value = "1";
  pageNumCell.font = { size: 9 };
  pageNumCell.alignment = { horizontal: "left" };
  
  currentRow++;
  
  const leaseIdLabelCell = sheet.getCell(currentRow, COL_A);
  leaseIdLabelCell.value = "Lease Id:";
  leaseIdLabelCell.font = { bold: true, size: 9 };
  
  sheet.mergeCells(currentRow, COL_B, currentRow, COL_C);
  const leaseIdValueCell = sheet.getCell(currentRow, COL_B);
  leaseIdValueCell.value = profileData.leaseId;
  leaseIdValueCell.font = { size: 9 };
  
  sheet.mergeCells(currentRow, COL_D, currentRow, COL_H);
  const projectCell = sheet.getCell(currentRow, COL_D);
  projectCell.value = projectName;
  projectCell.font = { size: 9 };
  projectCell.alignment = { horizontal: "center" };
  
  const dateLabelCell = sheet.getCell(currentRow, COL_K);
  dateLabelCell.value = "Date:";
  dateLabelCell.font = { size: 9 };
  dateLabelCell.alignment = { horizontal: "right" };
  
  const dateValueCell = sheet.getCell(currentRow, COL_L);
  dateValueCell.value = now.toLocaleDateString("en-US");
  dateValueCell.font = { size: 9 };
  
  currentRow++;
  
  const masterOccLabelCell = sheet.getCell(currentRow, COL_A);
  masterOccLabelCell.value = "Master Occupant Id:";
  masterOccLabelCell.font = { bold: true, size: 9 };
  
  sheet.mergeCells(currentRow, COL_B, currentRow, COL_C);
  const masterOccValueCell = sheet.getCell(currentRow, COL_B);
  masterOccValueCell.value = profileData.masterOccupantId;
  masterOccValueCell.font = { size: 9 };
  
  const timeLabelCell = sheet.getCell(currentRow, COL_K);
  timeLabelCell.value = "Time:";
  timeLabelCell.font = { size: 9 };
  timeLabelCell.alignment = { horizontal: "right" };
  
  const timeValueCell = sheet.getCell(currentRow, COL_L);
  timeValueCell.value = now.toLocaleTimeString("en-US", { hour: "numeric", minute: "2-digit", hour12: true });
  timeValueCell.font = { size: 9 };
  
  currentRow += 2;
  
  const applyBoxStyle = (cell: ExcelJS.Cell, bgColor: string = WHITE) => {
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: bgColor } };
    cell.border = {
      top: thinBorder,
      bottom: thinBorder,
      left: thinBorder,
      right: thinBorder,
    };
    cell.alignment = { vertical: "middle" };
  };
  
  const applySectionHeader = (cell: ExcelJS.Cell, text: string) => {
    cell.value = text;
    cell.font = { bold: true, size: 9, color: { argb: HEADER_FONT_COLOR } };
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: DARK_BLUE } };
    cell.alignment = { horizontal: "left", vertical: "middle" };
    cell.border = { top: thinBorder, bottom: thinBorder, left: thinBorder, right: thinBorder };
  };
  
  const nameLabelCell = sheet.getCell(currentRow, COL_A);
  nameLabelCell.value = "N";
  nameLabelCell.font = { bold: true, size: 10, color: { argb: HEADER_FONT_COLOR } };
  nameLabelCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: DARK_BLUE } };
  nameLabelCell.alignment = { horizontal: "center", vertical: "middle" };
  nameLabelCell.border = { top: thinBorder, bottom: thinBorder, left: thinBorder, right: thinBorder };
  
  sheet.mergeCells(currentRow, COL_B, currentRow, COL_D);
  const tenantNameCell = sheet.getCell(currentRow, COL_B);
  tenantNameCell.value = profileData.tenantName;
  tenantNameCell.font = { size: 9 };
  applyBoxStyle(tenantNameCell);
  
  const billToLabelCell = sheet.getCell(currentRow, COL_F);
  billToLabelCell.value = "B";
  billToLabelCell.font = { bold: true, size: 10, color: { argb: HEADER_FONT_COLOR } };
  billToLabelCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: DARK_BLUE } };
  billToLabelCell.alignment = { horizontal: "center", vertical: "middle" };
  billToLabelCell.border = { top: thinBorder, bottom: thinBorder, left: thinBorder, right: thinBorder };
  
  currentRow++;
  
  const aLabelCell = sheet.getCell(currentRow, COL_A);
  aLabelCell.value = "A";
  aLabelCell.font = { bold: true, size: 10, color: { argb: HEADER_FONT_COLOR } };
  aLabelCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: DARK_BLUE } };
  aLabelCell.alignment = { horizontal: "center", vertical: "middle" };
  aLabelCell.border = { top: thinBorder, bottom: thinBorder, left: thinBorder, right: thinBorder };
  
  sheet.mergeCells(currentRow, COL_B, currentRow, COL_D);
  const propertyNameCell = sheet.getCell(currentRow, COL_B);
  propertyNameCell.value = profileData.propertyName;
  propertyNameCell.font = { size: 9 };
  applyBoxStyle(propertyNameCell);
  
  const iTLabelCell = sheet.getCell(currentRow, COL_F);
  iTLabelCell.value = "I T";
  iTLabelCell.font = { bold: true, size: 10, color: { argb: HEADER_FONT_COLOR } };
  iTLabelCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: DARK_BLUE } };
  iTLabelCell.alignment = { horizontal: "center", vertical: "middle" };
  iTLabelCell.border = { top: thinBorder, bottom: thinBorder, left: thinBorder, right: thinBorder };
  
  sheet.mergeCells(currentRow, COL_G, currentRow, COL_J);
  const billToAddressCell = sheet.getCell(currentRow, COL_G);
  billToAddressCell.value = profileData.billToAddress || profileData.address;
  billToAddressCell.font = { size: 9 };
  applyBoxStyle(billToAddressCell);
  
  currentRow++;
  
  const mLabelCell = sheet.getCell(currentRow, COL_A);
  mLabelCell.value = "M";
  mLabelCell.font = { bold: true, size: 10, color: { argb: HEADER_FONT_COLOR } };
  mLabelCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: DARK_BLUE } };
  mLabelCell.alignment = { horizontal: "center", vertical: "middle" };
  mLabelCell.border = { top: thinBorder, bottom: thinBorder, left: thinBorder, right: thinBorder };
  
  sheet.mergeCells(currentRow, COL_B, currentRow, COL_D);
  const addressCell = sheet.getCell(currentRow, COL_B);
  addressCell.value = profileData.address;
  addressCell.font = { size: 9 };
  applyBoxStyle(addressCell);
  
  const lOLabelCell = sheet.getCell(currentRow, COL_F);
  lOLabelCell.value = "L O";
  lOLabelCell.font = { bold: true, size: 10, color: { argb: HEADER_FONT_COLOR } };
  lOLabelCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: DARK_BLUE } };
  lOLabelCell.alignment = { horizontal: "center", vertical: "middle" };
  lOLabelCell.border = { top: thinBorder, bottom: thinBorder, left: thinBorder, right: thinBorder };
  
  currentRow++;
  
  const eLabelCell = sheet.getCell(currentRow, COL_A);
  eLabelCell.value = "E";
  eLabelCell.font = { bold: true, size: 10, color: { argb: HEADER_FONT_COLOR } };
  eLabelCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: DARK_BLUE } };
  eLabelCell.alignment = { horizontal: "center", vertical: "middle" };
  eLabelCell.border = { top: thinBorder, bottom: thinBorder, left: thinBorder, right: thinBorder };
  
  sheet.mergeCells(currentRow, COL_B, currentRow, COL_D);
  const cityStateZipCell = sheet.getCell(currentRow, COL_B);
  cityStateZipCell.value = profileData.cityStateZip;
  cityStateZipCell.font = { size: 9 };
  applyBoxStyle(cityStateZipCell);
  
  const lLabelCell = sheet.getCell(currentRow, COL_F);
  lLabelCell.value = "L";
  lLabelCell.font = { bold: true, size: 10, color: { argb: HEADER_FONT_COLOR } };
  lLabelCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: DARK_BLUE } };
  lLabelCell.alignment = { horizontal: "center", vertical: "middle" };
  lLabelCell.border = { top: thinBorder, bottom: thinBorder, left: thinBorder, right: thinBorder };
  
  sheet.mergeCells(currentRow, COL_G, currentRow, COL_J);
  const billToCityCell = sheet.getCell(currentRow, COL_G);
  billToCityCell.value = profileData.billToCityStateZip || profileData.cityStateZip;
  billToCityCell.font = { size: 9 };
  applyBoxStyle(billToCityCell);
  
  currentRow += 2;
  
  const legalNameLabel = sheet.getCell(currentRow, COL_A);
  legalNameLabel.value = "Legal Name:";
  legalNameLabel.font = { bold: true, size: 9 };
  
  sheet.mergeCells(currentRow, COL_B, currentRow, COL_C);
  const legalNameValue = sheet.getCell(currentRow, COL_B);
  legalNameValue.value = profileData.legalName;
  legalNameValue.font = { size: 9 };
  
  const tenantIdLabel = sheet.getCell(currentRow, COL_G);
  tenantIdLabel.value = "Tenant Id:";
  tenantIdLabel.font = { bold: true, size: 9 };
  
  sheet.mergeCells(currentRow, COL_H, currentRow, COL_J);
  const tenantIdValue = sheet.getCell(currentRow, COL_H);
  tenantIdValue.value = profileData.tenantId;
  tenantIdValue.font = { size: 9 };
  
  currentRow++;
  
  const contactNameLabel = sheet.getCell(currentRow, COL_A);
  contactNameLabel.value = "Contact Name:";
  contactNameLabel.font = { bold: true, size: 9 };
  
  sheet.mergeCells(currentRow, COL_B, currentRow, COL_C);
  const contactNameValue = sheet.getCell(currentRow, COL_B);
  contactNameValue.value = profileData.contactName;
  contactNameValue.font = { size: 9 };
  
  const tenantTypeLabel = sheet.getCell(currentRow, COL_G);
  tenantTypeLabel.value = "Tenant Type Id:";
  tenantTypeLabel.font = { bold: true, size: 9 };
  
  sheet.mergeCells(currentRow, COL_H, currentRow, COL_J);
  const tenantTypeValue = sheet.getCell(currentRow, COL_H);
  tenantTypeValue.value = profileData.tenantTypeId;
  tenantTypeValue.font = { size: 9 };
  
  currentRow++;
  
  const phoneLabel = sheet.getCell(currentRow, COL_A);
  phoneLabel.value = "Phone No:";
  phoneLabel.font = { bold: true, size: 9 };
  
  sheet.mergeCells(currentRow, COL_B, currentRow, COL_C);
  const phoneValue = sheet.getCell(currentRow, COL_B);
  phoneValue.value = profileData.phoneNo;
  phoneValue.font = { size: 9 };
  
  const sicLabel = sheet.getCell(currentRow, COL_G);
  sicLabel.value = "SIC Group:";
  sicLabel.font = { bold: true, size: 9 };
  
  sheet.mergeCells(currentRow, COL_H, currentRow, COL_J);
  const sicValue = sheet.getCell(currentRow, COL_H);
  sicValue.value = profileData.sicGroup;
  sicValue.font = { size: 9 };
  
  currentRow++;
  
  const faxLabel = sheet.getCell(currentRow, COL_A);
  faxLabel.value = "Fax No:";
  faxLabel.font = { bold: true, size: 9 };
  
  sheet.mergeCells(currentRow, COL_B, currentRow, COL_C);
  const faxValue = sheet.getCell(currentRow, COL_B);
  faxValue.value = profileData.faxNo;
  faxValue.font = { size: 9 };
  
  const naicsLabel = sheet.getCell(currentRow, COL_G);
  naicsLabel.value = "NAICS Code:";
  naicsLabel.font = { bold: true, size: 9 };
  
  sheet.mergeCells(currentRow, COL_H, currentRow, COL_J);
  const naicsValue = sheet.getCell(currentRow, COL_H);
  naicsValue.value = profileData.naicsCode;
  naicsValue.font = { size: 9 };
  
  currentRow++;
  
  const leaseStopLabel = sheet.getCell(currentRow, COL_G);
  leaseStopLabel.value = "Lease Stop:";
  leaseStopLabel.font = { bold: true, size: 9 };
  
  const leaseStopValue = sheet.getCell(currentRow, COL_H);
  leaseStopValue.value = profileData.leaseStop;
  leaseStopValue.font = { size: 9 };
  
  currentRow += 2;
  
  sheet.mergeCells(currentRow, COL_A, currentRow, COL_D);
  const suiteInfoHeader = sheet.getCell(currentRow, COL_A);
  applySectionHeader(suiteInfoHeader, "Suite Information");
  
  sheet.mergeCells(currentRow, COL_F, currentRow, COL_J);
  const chargesHeader = sheet.getCell(currentRow, COL_F);
  applySectionHeader(chargesHeader, "Current Recurring Charges");
  
  currentRow++;
  
  const suiteInfoStartRow = currentRow;
  
  const buildingIdLabel = sheet.getCell(currentRow, COL_A);
  buildingIdLabel.value = "Building Id:";
  buildingIdLabel.font = { bold: true, size: 9 };
  
  const buildingIdValue = sheet.getCell(currentRow, COL_B);
  buildingIdValue.value = profileData.buildingId;
  buildingIdValue.font = { size: 9 };
  
  const executionLabel = sheet.getCell(currentRow, COL_C);
  executionLabel.value = "Execution:";
  executionLabel.font = { bold: true, size: 9 };
  
  const executionValue = sheet.getCell(currentRow, COL_D);
  executionValue.value = profileData.executionDate;
  executionValue.font = { size: 9 };
  
  const chargesHeaders = ["Cat.", "Description", "Sqft.", "Effective\nDate", "Monthly\nAmount", "Annual\nAmount", "Amount\nPSF"];
  for (let i = 0; i < chargesHeaders.length; i++) {
    const cell = sheet.getCell(currentRow, COL_F + i);
    cell.value = chargesHeaders[i];
    cell.font = { bold: true, size: 8, color: { argb: HEADER_FONT_COLOR } };
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: DARK_BLUE } };
    cell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
    cell.border = { top: thinBorder, bottom: thinBorder, left: thinBorder, right: thinBorder };
  }
  
  currentRow++;
  
  const suiteIdLabel = sheet.getCell(currentRow, COL_A);
  suiteIdLabel.value = "Suite Id:";
  suiteIdLabel.font = { bold: true, size: 9 };
  
  const suiteIdValue = sheet.getCell(currentRow, COL_B);
  suiteIdValue.value = profileData.suiteId;
  suiteIdValue.font = { size: 9 };
  
  const beginningLabel = sheet.getCell(currentRow, COL_C);
  beginningLabel.value = "Beginning:";
  beginningLabel.font = { bold: true, size: 9 };
  
  const beginningValue = sheet.getCell(currentRow, COL_D);
  beginningValue.value = profileData.beginningDate;
  beginningValue.font = { size: 9 };
  
  const chargesDataStartRow = currentRow;
  for (let i = 0; i < Math.max(profileData.recurringCharges.length, 1); i++) {
    const charge = profileData.recurringCharges[i];
    const row = chargesDataStartRow + i;
    const isAlternate = i % 2 === 1;
    
    if (charge) {
      const values = [
        charge.category,
        charge.description,
        charge.sqft ? formatNumber(charge.sqft) : "",
        charge.effectiveDate,
        charge.monthlyAmount ? formatCurrencyWithDecimals(charge.monthlyAmount) : "",
        charge.annualAmount ? formatCurrencyWithDecimals(charge.annualAmount) : "",
        charge.amountPsf ? formatDecimal(charge.amountPsf) : "",
      ];
      
      for (let j = 0; j < values.length; j++) {
        const cell = sheet.getCell(row, COL_F + j);
        cell.value = values[j];
        cell.font = { size: 8 };
        applyDataCellStyle(cell, isAlternate);
        if (j >= 4) cell.alignment = { horizontal: "right", vertical: "middle" };
      }
    }
    
    if (i === 0) {
      currentRow++;
      
      const leaseIdLabelSuite = sheet.getCell(currentRow, COL_A);
      leaseIdLabelSuite.value = "Lease Id:";
      leaseIdLabelSuite.font = { bold: true, size: 9 };
      
      const leaseIdValueSuite = sheet.getCell(currentRow, COL_B);
      leaseIdValueSuite.value = profileData.leaseId;
      leaseIdValueSuite.font = { size: 9 };
      
      const occupancyLabel = sheet.getCell(currentRow, COL_C);
      occupancyLabel.value = "Occupancy:";
      occupancyLabel.font = { bold: true, size: 9 };
      
      const occupancyValue = sheet.getCell(currentRow, COL_D);
      occupancyValue.value = profileData.occupancyDate;
      occupancyValue.font = { size: 9 };
    } else if (i === 1) {
      currentRow++;
      
      const leasedSqftLabel = sheet.getCell(currentRow, COL_A);
      leasedSqftLabel.value = "Leased Sqft:";
      leasedSqftLabel.font = { bold: true, size: 9 };
      
      const leasedSqftValue = sheet.getCell(currentRow, COL_B);
      leasedSqftValue.value = profileData.leasedSqft ? formatNumber(profileData.leasedSqft) : "";
      leasedSqftValue.font = { size: 9 };
      
      const rentStartLabel = sheet.getCell(currentRow, COL_C);
      rentStartLabel.value = "Rent Start:";
      rentStartLabel.font = { bold: true, size: 9 };
      
      const rentStartValue = sheet.getCell(currentRow, COL_D);
      rentStartValue.value = profileData.rentStartDate;
      rentStartValue.font = { size: 9 };
    } else if (i === 2) {
      currentRow++;
      
      const proRataLabel = sheet.getCell(currentRow, COL_A);
      proRataLabel.value = "Pro-Rata Share:";
      proRataLabel.font = { bold: true, size: 9 };
      
      const proRataValue = sheet.getCell(currentRow, COL_B);
      proRataValue.value = profileData.proRataShare ? formatDecimal(profileData.proRataShare) : "";
      proRataValue.font = { size: 9 };
      
      const expirationLabel = sheet.getCell(currentRow, COL_C);
      expirationLabel.value = "Expiration:";
      expirationLabel.font = { bold: true, size: 9 };
      
      const expirationValue = sheet.getCell(currentRow, COL_D);
      expirationValue.value = profileData.expirationDate;
      expirationValue.font = { size: 9 };
    } else if (i === 3) {
      currentRow++;
      
      const annMktRentLabel = sheet.getCell(currentRow, COL_A);
      annMktRentLabel.value = "Ann. Mkt. Rent PSF:";
      annMktRentLabel.font = { bold: true, size: 9 };
      
      const annMktRentValue = sheet.getCell(currentRow, COL_B);
      annMktRentValue.value = profileData.annMktRentPsf ? formatDecimal(profileData.annMktRentPsf) : "";
      annMktRentValue.font = { size: 9 };
      
      const vacateLabel = sheet.getCell(currentRow, COL_C);
      vacateLabel.value = "Vacate:";
      vacateLabel.font = { bold: true, size: 9 };
      
      const vacateValue = sheet.getCell(currentRow, COL_D);
      vacateValue.value = profileData.vacateDate;
      vacateValue.font = { size: 9 };
    } else {
      currentRow++;
    }
  }
  
  if (profileData.recurringCharges.length < 4) {
    for (let i = profileData.recurringCharges.length; i < 4; i++) {
      currentRow++;
      
      if (i === 1) {
        const leasedSqftLabel = sheet.getCell(currentRow, COL_A);
        leasedSqftLabel.value = "Leased Sqft:";
        leasedSqftLabel.font = { bold: true, size: 9 };
        
        const leasedSqftValue = sheet.getCell(currentRow, COL_B);
        leasedSqftValue.value = profileData.leasedSqft ? formatNumber(profileData.leasedSqft) : "";
        leasedSqftValue.font = { size: 9 };
        
        const rentStartLabel = sheet.getCell(currentRow, COL_C);
        rentStartLabel.value = "Rent Start:";
        rentStartLabel.font = { bold: true, size: 9 };
        
        const rentStartValue = sheet.getCell(currentRow, COL_D);
        rentStartValue.value = profileData.rentStartDate;
        rentStartValue.font = { size: 9 };
      } else if (i === 2) {
        const proRataLabel = sheet.getCell(currentRow, COL_A);
        proRataLabel.value = "Pro-Rata Share:";
        proRataLabel.font = { bold: true, size: 9 };
        
        const proRataValue = sheet.getCell(currentRow, COL_B);
        proRataValue.value = profileData.proRataShare ? formatDecimal(profileData.proRataShare) : "";
        proRataValue.font = { size: 9 };
        
        const expirationLabel = sheet.getCell(currentRow, COL_C);
        expirationLabel.value = "Expiration:";
        expirationLabel.font = { bold: true, size: 9 };
        
        const expirationValue = sheet.getCell(currentRow, COL_D);
        expirationValue.value = profileData.expirationDate;
        expirationValue.font = { size: 9 };
      } else if (i === 3) {
        const annMktRentLabel = sheet.getCell(currentRow, COL_A);
        annMktRentLabel.value = "Ann. Mkt. Rent PSF:";
        annMktRentLabel.font = { bold: true, size: 9 };
        
        const annMktRentValue = sheet.getCell(currentRow, COL_B);
        annMktRentValue.value = profileData.annMktRentPsf ? formatDecimal(profileData.annMktRentPsf) : "";
        annMktRentValue.font = { size: 9 };
        
        const vacateLabel = sheet.getCell(currentRow, COL_C);
        vacateLabel.value = "Vacate:";
        vacateLabel.font = { bold: true, size: 9 };
        
        const vacateValue = sheet.getCell(currentRow, COL_D);
        vacateValue.value = profileData.vacateDate;
        vacateValue.font = { size: 9 };
      }
    }
  }
  
  currentRow++;
  
  const occupancyStatusLabel = sheet.getCell(currentRow, COL_A);
  occupancyStatusLabel.value = "Occupancy Status:";
  occupancyStatusLabel.font = { bold: true, size: 9 };
  
  const occupancyStatusValue = sheet.getCell(currentRow, COL_B);
  occupancyStatusValue.value = profileData.occupancyStatus;
  occupancyStatusValue.font = { size: 9 };
  
  currentRow += 2;
  
  if (profileData.rateChangeSchedule.length > 0) {
    sheet.mergeCells(currentRow, COL_F, currentRow, COL_J);
    const rateScheduleHeader = sheet.getCell(currentRow, COL_F);
    applySectionHeader(rateScheduleHeader, "Rate Change Schedule");
    
    currentRow++;
    
    const rateHeaders = ["Effective Date", "Monthly Amount", "Annual Amount", "Amount PSF"];
    const rateColStart = COL_G;
    for (let i = 0; i < rateHeaders.length; i++) {
      const cell = sheet.getCell(currentRow, rateColStart + i);
      cell.value = rateHeaders[i];
      cell.font = { bold: true, size: 8, color: { argb: HEADER_FONT_COLOR } };
      cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: DARK_BLUE } };
      cell.alignment = { horizontal: "center", vertical: "middle" };
      cell.border = { top: thinBorder, bottom: thinBorder, left: thinBorder, right: thinBorder };
    }
    
    currentRow++;
    
    for (let i = 0; i < profileData.rateChangeSchedule.length; i++) {
      const rate = profileData.rateChangeSchedule[i];
      const isAlternate = i % 2 === 1;
      
      const values = [
        rate.effectiveDate,
        rate.monthlyAmount ? formatCurrencyWithDecimals(rate.monthlyAmount) : "",
        rate.annualAmount ? formatCurrencyWithDecimals(rate.annualAmount) : "",
        rate.amountPsf ? formatDecimal(rate.amountPsf) : "",
      ];
      
      for (let j = 0; j < values.length; j++) {
        const cell = sheet.getCell(currentRow, rateColStart + j);
        cell.value = values[j];
        cell.font = { size: 8 };
        applyDataCellStyle(cell, isAlternate);
        if (j >= 1) cell.alignment = { horizontal: "right", vertical: "middle" };
      }
      
      currentRow++;
    }
  }
  
  currentRow += 2;
  
  if (profileData.leaseNotes.length > 0) {
    sheet.mergeCells(currentRow, COL_A, currentRow, COL_L);
    const notesHeader = sheet.getCell(currentRow, COL_A);
    applySectionHeader(notesHeader, "Lease Notes");
    
    currentRow++;
    
    const notesHeaders = ["Effective\nDate", "Ref 1", "Ref 2", "Note"];
    const notesColWidths = [2, 2, 2, 6];
    let notesColStart = COL_A;
    
    for (let i = 0; i < notesHeaders.length; i++) {
      if (notesColWidths[i] > 1) {
        sheet.mergeCells(currentRow, notesColStart, currentRow, notesColStart + notesColWidths[i] - 1);
      }
      const cell = sheet.getCell(currentRow, notesColStart);
      cell.value = notesHeaders[i];
      cell.font = { bold: true, size: 8, color: { argb: HEADER_FONT_COLOR } };
      cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: DARK_BLUE } };
      cell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
      cell.border = { top: thinBorder, bottom: thinBorder, left: thinBorder, right: thinBorder };
      notesColStart += notesColWidths[i];
    }
    
    currentRow++;
    
    for (let i = 0; i < profileData.leaseNotes.length; i++) {
      const note = profileData.leaseNotes[i];
      const isAlternate = i % 2 === 1;
      
      const values = [note.effectiveDate, note.ref1, note.ref2, note.note];
      notesColStart = COL_A;
      
      for (let j = 0; j < values.length; j++) {
        if (notesColWidths[j] > 1) {
          sheet.mergeCells(currentRow, notesColStart, currentRow, notesColStart + notesColWidths[j] - 1);
        }
        const cell = sheet.getCell(currentRow, notesColStart);
        cell.value = values[j];
        cell.font = { size: 8 };
        applyDataCellStyle(cell, isAlternate);
        if (j === 3) cell.alignment = { horizontal: "left", vertical: "middle", wrapText: true };
        notesColStart += notesColWidths[j];
      }
      
      currentRow++;
    }
  }
  
  currentRow += 2;
  
  if (profileData.leaseOptions.length > 0) {
    sheet.mergeCells(currentRow, COL_A, currentRow, COL_L);
    const optionsHeader = sheet.getCell(currentRow, COL_A);
    applySectionHeader(optionsHeader, "Lease Options");
    
    currentRow++;
    
    const optionsHeaders = ["#", "Effective\nDate", "Type", "Notice\nDate", "Cell Site Id", "Sqft", "Term", "Rate", "Notes"];
    for (let i = 0; i < optionsHeaders.length; i++) {
      const cell = sheet.getCell(currentRow, COL_A + i);
      cell.value = optionsHeaders[i];
      cell.font = { bold: true, size: 8, color: { argb: HEADER_FONT_COLOR } };
      cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: DARK_BLUE } };
      cell.alignment = { horizontal: "center", vertical: "middle", wrapText: true };
      cell.border = { top: thinBorder, bottom: thinBorder, left: thinBorder, right: thinBorder };
    }
    sheet.getRow(currentRow).height = 25;
    
    currentRow++;
    
    for (let i = 0; i < profileData.leaseOptions.length; i++) {
      const option = profileData.leaseOptions[i];
      const isAlternate = i % 2 === 1;
      
      const values = [
        option.number.toString(),
        option.effectiveDate,
        option.type,
        option.noticeDate,
        option.cellSiteId,
        option.sqft ? formatNumber(option.sqft) : "0",
        option.term?.toString() ?? "0",
        option.rate ? formatDecimal(option.rate) : "0.00",
        option.notes,
      ];
      
      for (let j = 0; j < values.length; j++) {
        const cell = sheet.getCell(currentRow, COL_A + j);
        cell.value = values[j];
        cell.font = { size: 8 };
        applyDataCellStyle(cell, isAlternate);
        if (j === 0 || j >= 5 && j <= 7) cell.alignment = { horizontal: "right", vertical: "middle" };
      }
      
      currentRow++;
    }
  }
  
  currentRow += 2;
  
  const reportIdCell = sheet.getCell(currentRow, COL_A);
  reportIdCell.value = "Report Id WEBX_PROFILE";
  reportIdCell.font = { size: 8 };
  
  const databaseFooterCell = sheet.getCell(currentRow, COL_C);
  databaseFooterCell.value = `Database ${profileData.databaseName || projectName}`;
  databaseFooterCell.font = { size: 8 };
  
  sheet.mergeCells(currentRow, COL_F, currentRow, COL_H);
  const reportedByCell = sheet.getCell(currentRow, COL_F);
  reportedByCell.value = `Reported by System`;
  reportedByCell.font = { size: 8 };
  
  sheet.mergeCells(currentRow, COL_I, currentRow, COL_J);
  const dateTimeFooterCell = sheet.getCell(currentRow, COL_I);
  dateTimeFooterCell.value = `${now.toLocaleDateString("en-US")} ${now.toLocaleTimeString("en-US", { hour: "numeric", minute: "2-digit", hour12: true })}`;
  dateTimeFooterCell.font = { size: 8 };
  
  const pageFooterCell = sheet.getCell(currentRow, COL_L);
  pageFooterCell.value = "Page 1";
  pageFooterCell.font = { size: 8 };
  pageFooterCell.alignment = { horizontal: "right" };
  
  return sheet;
}
