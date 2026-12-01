export type AuditViewId = 'upload' | 'summary' | 'monthly' | 'exceptions' | 'sources';

export interface EngagementMeta {
  clientName: string;
  gstin: string;
  financialYear: string;
  preparedBy: string;
  designation: string;
  firmName: string;
  tolerance: number;
  asOnDate: string;
}

export interface TaxAmounts {
  taxable: number;
  igst: number;
  cgst: number;
  sgst: number;
  cess: number;
  totalTax: number;
  invoiceValue: number;
}

export interface RawSheetData {
  name: string;
  headers: string[];
  rows: Record<string, unknown>[];
  headerRowIndex: number;
}

export interface RawWorkbookState {
  fileName: string;
  sheets: Record<string, RawSheetData>;
  sheetNames: string[];
  loadedAt: string;
}

export interface BooksColumnMapping {
  docNo: string;
  docDate: string;
  gstin: string;
  partyName: string;
  placeOfSupply: string;
  gstTreatment: string;
  shippingBillNo: string;
  hsnCode: string;
  taxRate: string;
  taxableValue: string;
  igst: string;
  cgst: string;
  sgst: string;
  cess: string;
  invoiceValue: string;
  status: string;
  originalInvNo?: string;
}

export interface GstrColumnMapping {
  docNo: string;
  originalDocNo: string;
  originalDocDate?: string;
  docDate: string;
  returnPeriod: string;
  gstin: string;
  partyName: string;
  placeOfSupply: string;
  exportType: string;
  shippingBillNo: string;
  portCode: string;
  taxRate: string;
  taxableValue: string;
  igst: string;
  cgst: string;
  sgst: string;
  cess: string;
  invoiceValue: string;
  noteType: string;
  hsnCode: string;
  hsnDesc: string;
  uqc: string;
  quantity: string;
}

export interface GstrSheetSelection {
  b2b: string;
  b2c: string;
  b2ba: string;
  exp: string;
  cdnr: string;
  cdnra: string;
  cdnur: string;
  cdnura: string;
  hsn: string;
}

export type GstrSectionKey =
  | 'b2b'
  | 'b2c'
  | 'b2ba'
  | 'exp'
  | 'cdnr'
  | 'cdnra'
  | 'cdnur'
  | 'cdnura'
  | 'hsn';

export type SupplyCategory =
  | 'B2B'
  | 'B2C'
  | 'B2BA'
  | 'EXP'
  | 'CDNR'
  | 'CDNRA'
  | 'CDNUR'
  | 'CDNURA';

export type ReasonCode =
  | 'MATCHED'
  | 'ROUNDING_DIFF'
  | 'MISSING_IN_GSTR1'
  | 'EXCESS_IN_GSTR1'
  | 'TIMING_DIFF'
  | 'VALUE_TAX_MISMATCH'
  | 'TAX_HEAD_MISMATCH'
  | 'B2BA_AMENDMENT_DIFF'
  | 'EXP_UNREPORTED'
  | 'EXP_EXCESS_IN_GSTR1'
  | 'EXP_TIMING_DIFF'
  | 'EXP_VALUE_MISMATCH'
  | 'CN_UNREPORTED'
  | 'CN_EXCESS_IN_GSTR1'
  | 'CN_TIMING_MISMATCH'
  | 'CN_VALUE_MISMATCH'
  | 'CDNRA_AMENDMENT_DIFF'
  | 'CDNUR_UNREPORTED'
  | 'CDNUR_EXCESS_IN_GSTR1'
  | 'CDNUR_TIMING_MISMATCH'
  | 'CDNUR_VALUE_MISMATCH'
  | 'CDNURA_AMENDMENT_DIFF'
  | 'B2C_AGGREGATE_DIFF'
  | 'COMMERCIAL_CN_NULLIFIED'
  | 'COMMERCIAL_CN_PARTIAL_DIFF'
  | 'PRIOR_FY_IN_GSTR1';

export interface NormalizedBooksDoc {
  id: string;
  docType: 'INV' | 'CN';
  rawDocNo: string;
  normalizedDocNo: string;
  docDate: string; // YYYY-MM-DD
  returnMonth: string; // Apr-25
  monthKey: string; // 2025-04
  gstin: string;
  partyName: string;
  placeOfSupply: string;
  gstTreatment?: string;
  shippingBillNo?: string;
  supplyCategory: 'B2B' | 'B2C' | 'EXP';
  taxRate: number;
  taxable: number;
  igst: number;
  cgst: number;
  sgst: number;
  cess: number;
  totalTax: number;
  invoiceValue: number;
  lineCount: number;
  originalInvNo?: string;
  sourceSheet: 'Books_Invoices' | 'Books_Credit_Notes';
  matchStatus?: string;
  reasonCode?: ReasonCode;
  reasonLabel?: string;
}

export interface NormalizedGstrDoc {
  id: string;
  section: SupplyCategory;
  rawDocNo: string;
  normalizedDocNo: string;
  originalDocNo?: string;
  normalizedOriginalDocNo?: string;
  originalDocDate?: string; // YYYY-MM-DD (for B2BA/CDNRA/CDNURA prior-FY check)
  docDate: string; // YYYY-MM-DD
  returnMonth: string; // Apr-25
  monthKey: string; // 2025-04
  gstin: string;
  partyName: string;
  placeOfSupply: string;
  exportType?: string;
  shippingBillNo?: string;
  portCode?: string;
  taxRate: number;
  noteType?: 'C' | 'D';
  taxable: number;
  igst: number;
  cgst: number;
  sgst: number;
  cess: number;
  totalTax: number;
  invoiceValue: number;
  // Signed net differential impact for B2BA / CDNRA / CDNURA
  netTaxableImpact?: number;
  netIgstImpact?: number;
  netCgstImpact?: number;
  netSgstImpact?: number;
  netCessImpact?: number;
  sourceSheet:
    | 'GSTR1_B2B'
    | 'GSTR1_B2C'
    | 'GSTR1_B2BA'
    | 'GSTR1_EXP'
    | 'GSTR1_CDNR'
    | 'GSTR1_CDNRA'
    | 'GSTR1_CDNUR'
    | 'GSTR1_CDNURA';
  matchStatus?: string;
  reasonCode?: ReasonCode;
  reasonLabel?: string;
}

export interface NormalizedHsnRow {
  hsnCode: string;
  description: string;
  uqc: string;
  quantity: number;
  taxRate: number;
  taxable: number;
  igst: number;
  cgst: number;
  sgst: number;
  cess: number;
  totalTax: number;
  totalValue: number;
}

export interface HsnComparisonRow {
  hsnCode: string;
  description: string;
  booksTaxable: number;
  booksIgst: number;
  booksCgst: number;
  booksSgst: number;
  booksCess: number;
  booksTotalTax: number;
  gstrTaxable: number;
  gstrIgst: number;
  gstrCgst: number;
  gstrSgst: number;
  gstrCess: number;
  gstrTotalTax: number;
  diffTaxable: number;
  diffTotalTax: number;
  status: 'Matched' | 'Variance' | 'Missing in GSTR-1 HSN' | 'Excess in GSTR-1 HSN';
}

export interface ExceptionRecord {
  id: string;
  docType:
    | 'Invoice (B2B)'
    | 'Invoice (B2C)'
    | 'Export (EXP)'
    | 'Credit Note (CDNR)'
    | 'Credit Note (CDNUR)'
    | 'Amendment (B2BA)'
    | 'CN Amendment (CDNRA)'
    | 'CN Amendment (CDNURA)'
    | 'Invoice & CN (Nullified)';
  key: string;
  docNo: string;
  gstin: string;
  partyName: string;
  booksMonth: string;
  gstrMonth: string;
  relatedMonths?: string[];
  booksDate: string;
  gstrDate: string;
  books: TaxAmounts;
  gstr1: TaxAmounts;
  diff: TaxAmounts;
  reasonCode: ReasonCode;
  reasonLabel: string;
  reasonDetail: string;
  severity: 'ok' | 'warning' | 'error';
  sourceLinkSheet: string;
  caRemark: string;
}

export interface MonthlyReconciliationRow {
  monthKey: string;
  returnMonth: string;
  books: TaxAmounts;
  gstr1: TaxAmounts;
  diff: TaxAmounts;
  exceptionCount: number;
  primaryReasons: string;
}

export interface SummaryCategoryRow {
  category: string;
  description: string;
  books: TaxAmounts;
  gstr1: TaxAmounts;
  diff: TaxAmounts;
  sourceSheet: string;
  remarks: string;
}

export interface VarianceBridgeRow {
  reasonCode: ReasonCode;
  reasonLabel: string;
  count: number;
  taxableImpact: number;
  igstImpact: number;
  cgstImpact: number;
  sgstImpact: number;
  cessImpact: number;
  totalTaxImpact: number;
  recommendedAction: string;
}

export interface ReconciliationResult {
  generatedAt: string;
  meta: EngagementMeta;
  booksTotals: TaxAmounts;
  gstr1Totals: TaxAmounts;
  netDiff: TaxAmounts;
  categoryBreakdown: SummaryCategoryRow[];
  varianceBridge: VarianceBridgeRow[];
  monthlySchedule: MonthlyReconciliationRow[];
  exceptions: ExceptionRecord[];
  hsnComparison: HsnComparisonRow[];
  booksInvoices: NormalizedBooksDoc[];
  booksCreditNotes: NormalizedBooksDoc[];
  gstrB2B: NormalizedGstrDoc[];
  gstrB2C: NormalizedGstrDoc[];
  gstrB2BA: NormalizedGstrDoc[];
  gstrEXP: NormalizedGstrDoc[];
  gstrCDNR: NormalizedGstrDoc[];
  gstrCDNRA: NormalizedGstrDoc[];
  gstrCDNUR: NormalizedGstrDoc[];
  gstrCDNURA: NormalizedGstrDoc[];
  gstrHSN: NormalizedHsnRow[];
  stats: {
    totalBooksInvoices: number;
    totalBooksCN: number;
    excludedVoidInvoices: number;
    excludedVoidCN: number;
    totalGstrB2B: number;
    totalGstrB2C: number;
    totalGstrB2BA: number;
    totalGstrEXP: number;
    totalGstrCDNR: number;
    totalGstrCDNRA: number;
    totalGstrCDNUR: number;
    totalGstrCDNURA: number;
    matchedCount: number;
    timingCount: number;
    nullifiedPairCount: number;
    priorFyCount: number;
    exceptionCount: number;
    reconciliationRate: number;
  };
}
