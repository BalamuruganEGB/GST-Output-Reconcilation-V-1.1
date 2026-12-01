import * as XLSX from 'xlsx';
import type {
  BooksColumnMapping,
  GstrColumnMapping,
  GstrSectionKey,
  GstrSheetSelection,
  RawSheetData,
  RawWorkbookState,
  ReasonCode,
  TaxAmounts,
} from '../types/gst';

export const MONTH_NAMES = [
  'Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun',
  'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec',
] as const;

export function round2(val: number): number {
  if (!Number.isFinite(val)) return 0;
  return Math.round((val + Number.EPSILON) * 100) / 100;
}

export function safeNumber(val: unknown): number {
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  if (val === null || val === undefined || val === '') return 0;
  const cleaned = String(val)
    .replace(/[₹,\s]/g, '')
    .replace(/%$/, '')
    .replace(/^\((.*)\)$/, '-$1');
  const parsed = Number(cleaned);
  return Number.isFinite(parsed) ? parsed : 0;
}

export function emptyTaxAmounts(): TaxAmounts {
  return {
    taxable: 0,
    igst: 0,
    cgst: 0,
    sgst: 0,
    cess: 0,
    totalTax: 0,
    invoiceValue: 0,
  };
}

export function addTaxAmounts(a: TaxAmounts, b: Partial<TaxAmounts>, sign = 1): TaxAmounts {
  const taxable = round2(a.taxable + sign * (b.taxable ?? 0));
  const igst = round2(a.igst + sign * (b.igst ?? 0));
  const cgst = round2(a.cgst + sign * (b.cgst ?? 0));
  const sgst = round2(a.sgst + sign * (b.sgst ?? 0));
  const cess = round2(a.cess + sign * (b.cess ?? 0));
  const totalTax = round2(igst + cgst + sgst + cess);
  const invoiceValue = round2(
    a.invoiceValue +
      sign * (b.invoiceValue ?? (b.taxable ?? 0) + (b.igst ?? 0) + (b.cgst ?? 0) + (b.sgst ?? 0) + (b.cess ?? 0)),
  );
  return { taxable, igst, cgst, sgst, cess, totalTax, invoiceValue };
}

export function diffTaxAmounts(books: TaxAmounts, gstr1: TaxAmounts): TaxAmounts {
  const taxable = round2(books.taxable - gstr1.taxable);
  const igst = round2(books.igst - gstr1.igst);
  const cgst = round2(books.cgst - gstr1.cgst);
  const sgst = round2(books.sgst - gstr1.sgst);
  const cess = round2(books.cess - gstr1.cess);
  const totalTax = round2(books.totalTax - gstr1.totalTax);
  const invoiceValue = round2(books.invoiceValue - gstr1.invoiceValue);
  return { taxable, igst, cgst, sgst, cess, totalTax, invoiceValue };
}

/**
 * Normalizes invoice / credit note numbers for robust CA matching:
 * Splits on punctuation/spaces, strips leading zeros from purely numeric tokens
 * (e.g. CN/25-26/0014 === CN-25-26-14 === CN252614), uppercases, and joins.
 */
export function normalizeInvoiceNo(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  const str = String(raw).trim().toUpperCase();
  if (!str) return '';
  const tokens = str
    .split(/[^A-Z0-9]+/)
    .filter(Boolean)
    .map((tok) => {
      if (/^0+[1-9][0-9]*$/.test(tok)) return tok.replace(/^0+/, '');
      if (/^([A-Z]+)0+([1-9][0-9]*)$/.test(tok)) return tok.replace(/^([A-Z]+)0+([1-9][0-9]*)$/, '$1$2');
      return tok;
    });
  return tokens.join('');
}

export function normalizeGstin(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  const cleaned = String(raw).trim().toUpperCase().replace(/\s+/g, '');
  if (
    cleaned === 'URP' ||
    cleaned === 'UNREGISTERED' ||
    cleaned === 'NA' ||
    cleaned === 'N/A' ||
    cleaned === '-' ||
    cleaned === 'OVERSEAS' ||
    cleaned === 'EXPORT'
  ) {
    return '';
  }
  return cleaned;
}

export function getFyStartYear(fyString: string): number {
  const match = fyString.match(/(\d{4})/);
  return match ? parseInt(match[1], 10) : 2025;
}

/**
 * Checks whether an ISO date (YYYY-MM-DD) falls within, before (prior FY),
 * or after (subsequent FY) the selected Indian Financial Year (01-Apr to 31-Mar).
 */
export function checkDateRelativeToFy(
  isoDate: string,
  fyStartYear: number,
): 'IN_FY' | 'PRIOR_FY' | 'NEXT_FY' | 'UNKNOWN' {
  if (!isoDate || !/^\d{4}-\d{2}-\d{2}$/.test(isoDate)) return 'UNKNOWN';
  const fyStart = `${fyStartYear}-04-01`;
  const fyEnd = `${fyStartYear + 1}-03-31`;
  if (isoDate < fyStart) return 'PRIOR_FY';
  if (isoDate > fyEnd) return 'NEXT_FY';
  return 'IN_FY';
}

/**
 * Parses Excel serial dates, ISO strings, DD-MM-YYYY, DD/MM/YYYY, DD-MMM-YYYY,
 * YYYY-MM, MM-YYYY, MMYYYY, MMM-YY, MMMM YYYY, and standalone month names (e.g. "Nov" / "November").
 */
export function parseFlexibleDate(
  val: unknown,
  fyStartYear = 2025,
): { iso: string; monthKey: string; returnMonth: string } {
  if (val === null || val === undefined || val === '') {
    return { iso: '', monthKey: 'Unknown', returnMonth: 'Unknown' };
  }

  // Excel serial number
  if (typeof val === 'number' && val > 25000 && val < 80000) {
    const utcDays = Math.floor(val - 25569);
    const d = new Date(utcDays * 86400 * 1000);
    if (!Number.isNaN(d.getTime())) {
      return formatParsedDate(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate());
    }
  }

  if (val instanceof Date && !Number.isNaN(val.getTime())) {
    return formatParsedDate(val.getFullYear(), val.getMonth() + 1, val.getDate());
  }

  const s = String(val).trim();
  if (!s) return { iso: '', monthKey: 'Unknown', returnMonth: 'Unknown' };

  // Return Period MMYYYY (e.g. 042025 or 112025)
  const mmyyyy = s.match(/^(\d{2})(\d{4})$/);
  if (mmyyyy) {
    const m = parseInt(mmyyyy[1], 10);
    const y = parseInt(mmyyyy[2], 10);
    if (m >= 1 && m <= 12 && y >= 2017 && y <= 2040) {
      return formatParsedDate(y, m, 1);
    }
  }

  // YYYY-MM-DD or YYYY/MM/DD
  const isoMatch = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
  if (isoMatch) {
    return formatParsedDate(parseInt(isoMatch[1], 10), parseInt(isoMatch[2], 10), parseInt(isoMatch[3], 10));
  }

  // YYYY-MM or YYYY/MM (e.g. 2025-11)
  const ymMatch = s.match(/^(\d{4})[-/](\d{1,2})$/);
  if (ymMatch) {
    const y = parseInt(ymMatch[1], 10);
    const m = parseInt(ymMatch[2], 10);
    if (m >= 1 && m <= 12) return formatParsedDate(y, m, 1);
  }

  // MM-YYYY or MM/YYYY (e.g. 11-2025 or 11/2025)
  const myMatch = s.match(/^(\d{1,2})[-/](\d{4})$/);
  if (myMatch) {
    const m = parseInt(myMatch[1], 10);
    const y = parseInt(myMatch[2], 10);
    if (m >= 1 && m <= 12 && y >= 2017 && y <= 2040) return formatParsedDate(y, m, 1);
  }

  // DD-MMM-YYYY or DD-MMM-YY or DD MMM YYYY (GST portal standard: 14-Apr-2025)
  const dMonY = s.match(/^(\d{1,2})[\s-/]([A-Za-z]{3,9})[\s-/](\d{2,4})/);
  if (dMonY) {
    const day = parseInt(dMonY[1], 10);
    const monIdx = MONTH_NAMES.findIndex((m) => m.toLowerCase() === dMonY[2].slice(0, 3).toLowerCase());
    let year = parseInt(dMonY[3], 10);
    if (year < 100) year += 2000;
    if (monIdx >= 0) {
      return formatParsedDate(year, monIdx + 1, day);
    }
  }

  // MMM-YY or MMM-YYYY or MMMM YYYY (e.g. Nov-25, Nov 2025, November 2025)
  const monY = s.match(/^([A-Za-z]{3,9})[\s-/',]+(\d{2,4})$/);
  if (monY) {
    const monIdx = MONTH_NAMES.findIndex((m) => m.toLowerCase() === monY[1].slice(0, 3).toLowerCase());
    let year = parseInt(monY[2], 10);
    if (year < 100) year += 2000;
    if (monIdx >= 0) {
      return formatParsedDate(year, monIdx + 1, 1);
    }
  }

  // Standalone month name like "November" or "Nov" -> map into engagement Financial Year
  const monOnly = s.match(/^([A-Za-z]{3,9})$/);
  if (monOnly) {
    const monIdx = MONTH_NAMES.findIndex((m) => m.toLowerCase() === monOnly[1].slice(0, 3).toLowerCase());
    if (monIdx >= 0) {
      const monthNum = monIdx + 1;
      const year = monthNum >= 4 ? fyStartYear : fyStartYear + 1;
      return formatParsedDate(year, monthNum, 1);
    }
  }

  // DD-MM-YYYY or DD/MM/YYYY (Indian default)
  const dmy = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})/);
  if (dmy) {
    const p1 = parseInt(dmy[1], 10);
    const p2 = parseInt(dmy[2], 10);
    let year = parseInt(dmy[3], 10);
    if (year < 100) year += 2000;
    const day = p2 > 12 ? p2 : p1;
    const month = p2 > 12 ? p1 : p2;
    if (month >= 1 && month <= 12) {
      return formatParsedDate(year, month, day);
    }
  }

  const fallback = new Date(s);
  if (!Number.isNaN(fallback.getTime())) {
    return formatParsedDate(fallback.getFullYear(), fallback.getMonth() + 1, fallback.getDate());
  }

  return { iso: s, monthKey: 'Unknown', returnMonth: 'Unknown' };
}

function formatParsedDate(year: number, month: number, day: number): { iso: string; monthKey: string; returnMonth: string } {
  const mm = String(month).padStart(2, '0');
  const dd = String(day).padStart(2, '0');
  const yy = String(year).slice(-2);
  const monName = MONTH_NAMES[month - 1] ?? 'Jan';
  return {
    iso: `${year}-${mm}-${dd}`,
    monthKey: `${year}-${mm}`,
    returnMonth: `${monName}-${yy}`,
  };
}

export function getMonthLabelFromKey(monthKey: string): string {
  const m = monthKey.match(/^(\d{4})-(\d{2})$/);
  if (!m) return monthKey;
  const monIdx = parseInt(m[2], 10) - 1;
  return `${MONTH_NAMES[monIdx] ?? 'Jan'}-${m[1].slice(-2)}`;
}

export function getFinancialYearMonths(fyString: string): Array<{ monthKey: string; returnMonth: string }> {
  const startYear = getFyStartYear(fyString);
  const months: Array<{ monthKey: string; returnMonth: string }> = [];
  for (let i = 0; i < 12; i++) {
    const m = ((3 + i) % 12) + 1;
    const y = m >= 4 ? startYear : startYear + 1;
    const monthKey = `${y}-${String(m).padStart(2, '0')}`;
    months.push({ monthKey, returnMonth: getMonthLabelFromKey(monthKey) });
  }
  return months;
}

export function formatINR(amount: number, showSign = false): string {
  const val = round2(amount);
  const absFormatted = new Intl.NumberFormat('en-IN', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  }).format(Math.abs(val));
  if (val < 0) return `-${absFormatted}`;
  if (showSign && val > 0) return `+${absFormatted}`;
  return absFormatted;
}

export function formatINRCompact(amount: number): string {
  const val = round2(amount);
  const abs = Math.abs(val);
  const sign = val < 0 ? '-' : '';
  if (abs >= 1e7) return `${sign}₹${(abs / 1e7).toFixed(2)} Cr`;
  if (abs >= 1e5) return `${sign}₹${(abs / 1e5).toFixed(2)} L`;
  return `${sign}₹${formatINR(abs)}`;
}

export function formatDateIN(isoDate: string): string {
  if (!isoDate) return '—';
  const m = isoDate.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return isoDate;
  const mon = MONTH_NAMES[parseInt(m[2], 10) - 1] ?? m[2];
  return `${m[3]}-${mon}-${m[1]}`;
}

export const REASON_METADATA: Record<
  ReasonCode,
  { label: string; severity: 'ok' | 'warning' | 'error'; action: string }
> = {
  MATCHED: {
    label: 'Matched',
    severity: 'ok',
    action: 'No action required.',
  },
  ROUNDING_DIFF: {
    label: 'Matched (Within Rounding Tolerance)',
    severity: 'ok',
    action: 'Immaterial rounding variance within audit tolerance.',
  },
  MISSING_IN_GSTR1: {
    label: 'Not Reported in GSTR-1 (B2B)',
    severity: 'error',
    action: 'Report omitted B2B invoice in upcoming GSTR-1 & discharge tax liability with applicable interest u/s 50.',
  },
  EXCESS_IN_GSTR1: {
    label: 'Excess Reported in GSTR-1 (Not in Books)',
    severity: 'error',
    action: 'Verify whether invoice is cancelled/unrecorded in Zoho Books; issue Credit Note or amend GSTR-1 if reported in error.',
  },
  TIMING_DIFF: {
    label: 'Period / Month Timing Difference (Annual Impact Nil)',
    severity: 'warning',
    action: 'Net FY impact is Nil; document period cut-off spill-over in GSTR-9 Table 4 / Table 10-11 working paper.',
  },
  VALUE_TAX_MISMATCH: {
    label: 'Taxable Value / Tax Rate Mismatch',
    severity: 'error',
    action: 'Verify tax rate & invoice value against signed tax invoice; file B2BA amendment in GSTR-1 or pass Zoho adjustment.',
  },
  TAX_HEAD_MISMATCH: {
    label: 'Tax Head Mismatch (IGST vs CGST+SGST)',
    severity: 'error',
    action: 'Verify Place of Supply (POS). Rectify inter-state vs intra-state classification via B2BA amendment / Sec 77 adjustment.',
  },
  B2BA_AMENDMENT_DIFF: {
    label: 'Amended in B2BA (Net Variance)',
    severity: 'warning',
    action: 'Confirm revised B2BA figures align with final customer invoice in Zoho Books; verify any residual tax difference.',
  },
  EXP_UNREPORTED: {
    label: 'Export Invoice Not Reported in GSTR-1 (EXP)',
    severity: 'error',
    action: 'Report omitted export invoice (WPAY/WOPAY) with Shipping Bill & Port Code in GSTR-1 Table 6A to protect refund eligibility.',
  },
  EXP_EXCESS_IN_GSTR1: {
    label: 'Export Invoice in GSTR-1 (EXP) Not in Books',
    severity: 'error',
    action: 'Reconcile GSTR-1 EXP entry with Zoho Books export sales ledger and Shipping Bill register; amend via EXPA if erroneous.',
  },
  EXP_TIMING_DIFF: {
    label: 'Export Period Timing Difference (Annual Impact Nil)',
    severity: 'warning',
    action: 'Export invoice accounted and reported in different return periods; net annual impact is Nil.',
  },
  EXP_VALUE_MISMATCH: {
    label: 'Export Invoice Value / IGST Mismatch (EXP)',
    severity: 'error',
    action: 'Verify forex exchange rate / FOB taxable value and IGST (WPAY vs WOPAY); file EXPA amendment if required.',
  },
  CN_UNREPORTED: {
    label: 'Credit Note Not Reported in GSTR-1 (CDNR)',
    severity: 'error',
    action: 'Report Zoho Credit Note in GSTR-1 CDNR before Sec 34(2) statutory deadline (30 Nov) to claim output tax reduction.',
  },
  CN_EXCESS_IN_GSTR1: {
    label: 'Credit Note in GSTR-1 (CDNR) Not in Books',
    severity: 'error',
    action: 'Account missing Credit Note in Zoho Books or reverse erroneous CDNR filing in GSTR-1.',
  },
  CN_TIMING_MISMATCH: {
    label: 'Credit Note Period Timing Difference (Annual Impact Nil)',
    severity: 'warning',
    action: 'Credit Note accounted and filed in a later GSTR-1 return period; annual liability reconciles (Net Impact Nil).',
  },
  CN_VALUE_MISMATCH: {
    label: 'Credit Note Value / Tax Mismatch (CDNR)',
    severity: 'error',
    action: 'Reconcile Credit Note taxable value and GST amounts; amend via CDNRA if GSTR-1 filing is incorrect.',
  },
  CDNRA_AMENDMENT_DIFF: {
    label: 'Amended in CDNRA (Net Variance)',
    severity: 'warning',
    action: 'Confirm revised CDNRA Credit/Debit Note figures align with Zoho Books; reconcile any residual tax difference.',
  },
  CDNUR_UNREPORTED: {
    label: 'Unregistered / Export CN Not Reported in GSTR-1 (CDNUR)',
    severity: 'error',
    action: 'Report Unregistered/Export Credit Note in GSTR-1 Table 9B (CDNUR) to reduce output GST / zero-rated turnover.',
  },
  CDNUR_EXCESS_IN_GSTR1: {
    label: 'GSTR-1 CDNUR Note Not Found in Books',
    severity: 'error',
    action: 'Verify unregistered/export Credit Note in Zoho Books or amend erroneous CDNUR filing via CDNURA.',
  },
  CDNUR_TIMING_MISMATCH: {
    label: 'Unregistered / Export CN Timing Difference (Annual Impact Nil)',
    severity: 'warning',
    action: 'CDNUR Credit Note dated in an earlier month and filed in a subsequent return; net annual impact is Nil.',
  },
  CDNUR_VALUE_MISMATCH: {
    label: 'Unregistered / Export CN Value / Tax Mismatch (CDNUR)',
    severity: 'error',
    action: 'Reconcile CDNUR taxable value and tax amounts against Zoho Credit Note; amend via CDNURA if required.',
  },
  CDNURA_AMENDMENT_DIFF: {
    label: 'Amended in CDNURA (Net Variance)',
    severity: 'warning',
    action: 'Confirm revised CDNURA Unregistered/Export Credit Note aligns with Zoho Books; verify residual tax variance.',
  },
  B2C_AGGREGATE_DIFF: {
    label: 'B2C Aggregate Reporting Variance',
    severity: 'error',
    action: 'Reconcile state-wise & rate-wise B2CS summary against Zoho unregistered customer invoices and adjust in next GSTR-1.',
  },
  COMMERCIAL_CN_NULLIFIED: {
    label: 'Unfiled Invoice & Commercial CN Nullified (Net Impact Nil)',
    severity: 'ok',
    action: 'Both invoice and associated Credit Note were not filed in GSTR-1 and fully offset each other in Books; retain commercial CN documentation for GST audit trail.',
  },
  COMMERCIAL_CN_PARTIAL_DIFF: {
    label: 'Unfiled Invoice Partially Nullified by Unfiled CN (Residual Diff)',
    severity: 'warning',
    action: 'Unfiled Books invoice and associated unfiled Credit Note partially offset each other; verify and report the net residual taxable value & tax difference in GSTR-1.',
  },
  PRIOR_FY_IN_GSTR1: {
    label: 'Previous Year Invoice / Note in GSTR-1 (Outside Selected FY)',
    severity: 'warning',
    action: 'Document date falls outside the selected Financial Year (cannot appear in current-year Books). Verify against prior-year Books and report in GSTR-9 Table 10/11 spillover schedule.',
  },
};

export async function parseSpreadsheetFile(file: File): Promise<RawWorkbookState> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array', cellDates: false });
  const sheets: Record<string, RawSheetData> = {};

  const headerKeywords = [
    'invoice', 'gstin', 'taxable', 'igst', 'cgst', 'sgst', 'cess', 'date',
    'credit note', 'note number', 'note/refund', 'voucher', 'hsn', 'place of supply',
    'rate', 'receiver', 'customer', 'total', 'revised', 'original', 'return period',
    'export', 'shipping bill', 'port code', 'ur type',
  ];

  for (const sheetName of workbook.SheetNames) {
    const ws = workbook.Sheets[sheetName];
    if (!ws) continue;
    const matrix = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
    if (matrix.length === 0) {
      sheets[sheetName] = { name: sheetName, headers: [], rows: [], headerRowIndex: 0 };
      continue;
    }

    let bestRowIdx = 0;
    let bestScore = -1;
    const scanLimit = Math.min(12, matrix.length);
    for (let r = 0; r < scanLimit; r++) {
      const row = matrix[r];
      if (!Array.isArray(row)) continue;
      const nonEmpty = row.filter((c) => String(c ?? '').trim() !== '');
      if (nonEmpty.length < 2) continue;

      let keywordHits = 0;
      for (const cell of nonEmpty) {
        const lower = String(cell).toLowerCase();
        if (headerKeywords.some((k) => lower.includes(k))) {
          keywordHits += 2;
        }
      }
      const score = keywordHits + Math.min(nonEmpty.length, 15) * 0.25;
      if (score > bestScore) {
        bestScore = score;
        bestRowIdx = r;
      }
    }

    const rawHeaderRow = (matrix[bestRowIdx] ?? []) as unknown[];
    const usedHeaders = new Set<string>();
    const headers: string[] = rawHeaderRow.map((h, idx) => {
      const base = String(h ?? '').trim() || `Column_${idx + 1}`;
      let candidate = base;
      let suffix = 2;
      while (usedHeaders.has(candidate)) {
        candidate = `${base} (${suffix++})`;
      }
      usedHeaders.add(candidate);
      return candidate;
    });

    const rows: Record<string, unknown>[] = [];
    for (let r = bestRowIdx + 1; r < matrix.length; r++) {
      const rowArr = matrix[r];
      if (!Array.isArray(rowArr)) continue;
      const obj: Record<string, unknown> = {};
      let hasData = false;
      for (let c = 0; c < headers.length; c++) {
        const val = rowArr[c] ?? '';
        if (String(val).trim() !== '') hasData = true;
        obj[headers[c]] = val;
      }
      if (!hasData) continue;

      const firstTwo = `${String(rowArr[0] ?? '')} ${String(rowArr[1] ?? '')}`.trim().toLowerCase();
      if (/^(grand\s+)?total\b/.test(firstTwo) || /^sub\s*total\b/.test(firstTwo)) {
        continue;
      }
      rows.push(obj);
    }

    sheets[sheetName] = {
      name: sheetName,
      headers,
      rows,
      headerRowIndex: bestRowIdx,
    };
  }

  return {
    fileName: file.name,
    sheets,
    sheetNames: workbook.SheetNames,
    loadedAt: new Date().toISOString(),
  };
}

function matchHeader(headers: string[], patterns: RegExp[], exclude: RegExp[] = []): string {
  for (const pat of patterns) {
    const found = headers.find((h) => {
      const norm = h.trim();
      if (exclude.some((ex) => ex.test(norm))) return false;
      return pat.test(norm);
    });
    if (found) return found;
  }
  return '';
}

export function autoDetectBooksMapping(headers: string[], isCreditNote = false): BooksColumnMapping {
  if (isCreditNote) {
    return {
      docNo: matchHeader(
        headers,
        [
          /credit\s*note\s*(number|no|#|id)/i,
          /note\/refund\s*voucher\s*(number|no)/i,
          /note\s*(number|no|#)/i,
          /cn\s*(no|number|#)/i,
          /document\s*(no|number)/i,
        ],
        [/original/i, /reference/i, /associated/i, /invoice/i],
      ),
      docDate: matchHeader(
        headers,
        [/credit\s*note\s*date/i, /note\/refund\s*voucher\s*date/i, /note\s*date/i, /cn\s*date/i, /\bdate\b/i],
        [/original/i, /invoice\s*date/i, /created/i, /modified/i],
      ),
      gstin: matchHeader(headers, [/gst\s*identification/i, /gstin/i, /gst\s*(no|number)/i, /customer\s*gst/i]),
      partyName: matchHeader(headers, [/customer\s*name/i, /party\s*name/i, /receiver\s*name/i, /contact\s*name/i, /client/i]),
      placeOfSupply: matchHeader(headers, [/place\s*of\s*supply/i, /\bpos\b/i, /state/i]),
      gstTreatment: matchHeader(headers, [/gst\s*treatment/i, /export\s*type/i, /supply\s*type/i, /ur\s*type/i, /category/i, /invoice\s*type/i]),
      shippingBillNo: matchHeader(headers, [/shipping\s*bill/i, /sb\s*(no|number)/i]),
      hsnCode: matchHeader(headers, [/hsn/i, /sac/i]),
      taxRate: matchHeader(headers, [/tax\s*%/i, /gst\s*rate/i, /tax\s*rate/i, /\brate\b/i], [/item\s*price/i, /unit/i, /exchange/i]),
      taxableValue: matchHeader(headers, [/taxable\s*(value|amount|amt)/i, /item\s*total/i, /sub\s*total/i, /subtotal/i, /assessable/i, /net\s*amount/i]),
      igst: matchHeader(headers, [/igst/i, /integrated\s*tax/i]),
      cgst: matchHeader(headers, [/cgst/i, /central\s*tax/i]),
      sgst: matchHeader(headers, [/sgst/i, /utgst/i, /state\s*tax/i]),
      cess: matchHeader(headers, [/cess/i]),
      invoiceValue: matchHeader(headers, [/credit\s*note\s*total/i, /note\s*value/i, /grand\s*total/i, /total\s*(amount|value)/i, /\btotal\b/i], [/sub\s*total/i, /item\s*total/i, /taxable/i]),
      status: matchHeader(headers, [/credit\s*note\s*status/i, /note\s*status/i, /document\s*status/i, /^status$/i, /\bstatus\b/i], [/payment\s*status/i, /einvoice/i, /e-?way/i, /gst\s*filing/i]),
      originalInvNo: matchHeader(
        headers,
        [
          /associate[d]?\s*invoice/i,
          /invoices?\s*credited/i,
          /original\s*invoice/i,
          /reference\s*invoice/i,
          /against\s*invoice/i,
          /linked\s*invoice/i,
          /invoice\s*(number|no|#)/i,
        ],
        [/date/i, /status/i, /amount/i, /value/i, /total/i],
      ),
    };
  }

  return {
    docNo: matchHeader(headers, [/invoice\s*(number|no|#)/i, /bill\s*(no|number)/i, /document\s*(no|number)/i, /voucher\s*(no|number)/i]),
    docDate: matchHeader(headers, [/invoice\s*date/i, /bill\s*date/i, /doc.*date/i, /\bdate\b/i], [/due\s*date/i, /shipping\s*bill/i, /created/i, /modified/i]),
    gstin: matchHeader(headers, [/gst\s*identification/i, /gstin/i, /gst\s*(no|number)/i, /customer\s*gst/i, /uin/i]),
    partyName: matchHeader(headers, [/customer\s*name/i, /party\s*name/i, /receiver\s*name/i, /contact\s*name/i, /buyer/i]),
    placeOfSupply: matchHeader(headers, [/place\s*of\s*supply/i, /\bpos\b/i, /state/i]),
    gstTreatment: matchHeader(headers, [/gst\s*treatment/i, /export\s*type/i, /supply\s*type/i, /invoice\s*type/i, /category/i]),
    shippingBillNo: matchHeader(headers, [/shipping\s*bill\s*(no|number)?/i, /sb\s*(no|number)/i]),
    hsnCode: matchHeader(headers, [/hsn/i, /sac/i]),
    taxRate: matchHeader(headers, [/tax\s*%/i, /gst\s*rate/i, /tax\s*rate/i, /\brate\b/i], [/item\s*price/i, /unit/i, /exchange/i]),
    taxableValue: matchHeader(headers, [/taxable\s*(value|amount|amt)/i, /item\s*total/i, /sub\s*total/i, /subtotal/i, /assessable/i, /net\s*amount/i]),
    igst: matchHeader(headers, [/igst/i, /integrated\s*tax/i]),
    cgst: matchHeader(headers, [/cgst/i, /central\s*tax/i]),
    sgst: matchHeader(headers, [/sgst/i, /utgst/i, /state\s*tax/i]),
    cess: matchHeader(headers, [/cess/i]),
    invoiceValue: matchHeader(headers, [/invoice\s*total/i, /invoice\s*value/i, /grand\s*total/i, /total\s*(amount|value)/i, /\btotal\b/i], [/sub\s*total/i, /item\s*total/i, /taxable/i]),
    status: matchHeader(headers, [/invoice\s*status/i, /document\s*status/i, /bill\s*status/i, /^status$/i, /\bstatus\b/i], [/payment\s*status/i, /einvoice/i, /e-?way/i, /gst\s*filing/i]),
  };
}

export function autoDetectGstrSheets(sheetNames: string[]): GstrSheetSelection {
  const find = (patterns: RegExp[], exclude: RegExp[] = []): string => {
    for (const p of patterns) {
      const hit = sheetNames.find((s) => !exclude.some((ex) => ex.test(s)) && p.test(s.trim()));
      if (hit) return hit;
    }
    return '';
  };

  return {
    b2b: find([/^b2b$/i, /^gstr.*b2b$/i, /\bb2b\b/i], [/b2ba/i, /amend/i]),
    b2c: find([/^b2cs$/i, /^b2c$/i, /^b2cl$/i, /\bb2cs?\b/i, /\bb2c/i], [/b2ca/i, /amend/i]),
    b2ba: find([/^b2ba$/i, /\bb2ba\b/i, /b2b.*amend/i]),
    exp: find([/^exp$/i, /^exports?$/i, /^gstr.*exp$/i, /\bexp\b/i, /export/i], [/expa/i, /amend/i, /cdnur/i, /cndur/i]),
    cdnr: find([/^cdnr$/i, /^cndr$/i, /\bcdnr\b/i, /\bcndr\b/i, /credit.*note.*reg/i], [/cdnra/i, /cndra/i, /cdnur/i, /cndur/i, /unreg/i, /amend/i]),
    cdnra: find([/^cdnra$/i, /^cndra$/i, /\bcdnra\b/i, /\bcndra\b/i, /cdnr.*amend/i, /credit.*note.*amend/i], [/cdnura/i, /cndura/i, /unreg/i]),
    cdnur: find([/^cdnur$/i, /^cndur$/i, /\bcdnur\b/i, /\bcndur\b/i, /unreg.*note/i, /credit.*unreg/i], [/cdnura/i, /cndura/i, /amend/i]),
    cdnura: find([/^cdnura$/i, /^cndura$/i, /\bcdnura\b/i, /\bcndura\b/i, /cdnur.*amend/i, /unreg.*amend/i]),
    hsn: find([/^hsn$/i, /\bhsn\b/i, /hsn.*summary/i, /hsn.*detail/i]),
  };
}

export function autoDetectGstrMapping(headers: string[], section: GstrSectionKey): GstrColumnMapping {
  const isNoteSection = section === 'cdnr' || section === 'cdnur' || section === 'cdnra' || section === 'cdnura';
  const isNoteAmend = section === 'cdnra' || section === 'cdnura';

  const docNo = isNoteAmend
    ? matchHeader(
        headers,
        [
          /revised\s*note\/refund\s*voucher\s*(number|no)/i,
          /revised\s*credit.*note.*(no|number|#)/i,
          /revised\s*note\s*(number|no|#)/i,
          /note\/refund\s*voucher\s*(number|no)/i,
          /note\s*(number|no|#)/i,
          /voucher\s*(number|no)/i,
        ],
        [/original/i, /invoice/i],
      ) || matchHeader(headers, [/revised.*(number|no|#)/i, /note.*(number|no|#)/i], [/original/i])
    : isNoteSection
      ? matchHeader(
          headers,
          [
            /note\/refund\s*voucher\s*(number|no)/i,
            /credit.*note.*(no|number|#)/i,
            /note\s*(number|no|#)/i,
            /voucher\s*(number|no)/i,
            /cn\s*(no|number|#)/i,
            /document\s*(no|number)/i,
          ],
          [/original/i, /invoice/i],
        ) || matchHeader(headers, [/note.*(number|no|#)/i, /voucher.*(number|no)/i], [/original/i])
      : section === 'b2ba'
        ? matchHeader(headers, [/revised\s*invoice\s*(no|number)/i, /invoice\s*(number|no)/i, /document\s*(no|number)/i], [/original/i])
        : matchHeader(headers, [/invoice\s*(number|no|#)/i, /document\s*(no|number)/i, /inv\s*no/i], [/original/i, /shipping/i]);

  const docDate = isNoteAmend
    ? matchHeader(
        headers,
        [
          /revised\s*note\/refund\s*voucher\s*date/i,
          /revised\s*note\s*date/i,
          /note\/refund\s*voucher\s*date/i,
          /note\s*date/i,
          /\bdate\b/i,
        ],
        [/original/i, /invoice\s*date/i, /filing/i, /return/i],
      ) || matchHeader(headers, [/revised.*date/i, /note.*date/i], [/original/i])
    : isNoteSection
      ? matchHeader(
          headers,
          [
            /note\/refund\s*voucher\s*date/i,
            /credit\s*note\s*date/i,
            /note\s*date/i,
            /voucher\s*date/i,
            /cn\s*date/i,
            /doc.*date/i,
            /\bdate\b/i,
          ],
          [/original/i, /invoice\s*date/i, /filing/i, /return/i],
        ) || matchHeader(headers, [/note.*date/i, /voucher.*date/i], [/original/i])
      : section === 'b2ba'
        ? matchHeader(headers, [/revised\s*invoice\s*date/i, /invoice\s*date/i, /\bdate\b/i], [/original/i, /filing/i])
        : matchHeader(headers, [/invoice\s*date/i, /doc.*date/i, /\bdate\b/i], [/original/i, /shipping\s*bill/i, /filing/i]);

  return {
    docNo,
    originalDocNo: matchHeader(headers, [
      /original\s*note\/refund\s*voucher\s*(no|number)/i,
      /original\s*note\s*(no|number)/i,
      /original\s*credit.*note.*(no|number)/i,
      /original\s*invoice\s*(no|number)/i,
      /orig.*(inv|note)/i,
      /invoice\/advance.*number/i,
    ]),
    originalDocDate: matchHeader(headers, [
      /original\s*note\/refund\s*voucher\s*date/i,
      /original\s*note\s*date/i,
      /original\s*credit.*note.*date/i,
      /original\s*invoice\s*date/i,
      /orig.*date/i,
    ]),
    docDate,
    returnPeriod: matchHeader(headers, [
      /return\s*period/i,
      /tax\s*period/i,
      /filing\s*(period|month)/i,
      /gstr.?1\s*(month|period)/i,
      /return\s*month/i,
      /\bmonth\b/i,
      /\bperiod\b/i,
    ]),
    gstin: matchHeader(headers, [/gstin\/uin/i, /gstin/i, /recipient\s*gst/i, /customer\s*gst/i]),
    partyName: matchHeader(headers, [/receiver\s*name/i, /trade.*legal\s*name/i, /legal\s*name/i, /customer\s*name/i, /party\s*name/i]),
    placeOfSupply: matchHeader(headers, [/place\s*of\s*supply/i, /\bpos\b/i, /state/i]),
    exportType: matchHeader(headers, [/export\s*type/i, /ur\s*type/i, /supply\s*type/i, /wpay|wopay/i]),
    shippingBillNo: matchHeader(headers, [/shipping\s*bill\s*(no|number)/i, /sb\s*(no|number)/i]),
    portCode: matchHeader(headers, [/port\s*code/i]),
    taxRate: matchHeader(headers, [/rate/i, /tax\s*%/i, /gst\s*%/i]),
    taxableValue: matchHeader(headers, [/taxable\s*(value|amount|amt)/i, /total\s*taxable/i, /assessable/i]),
    igst: matchHeader(headers, [/integrated\s*tax/i, /igst/i]),
    cgst: matchHeader(headers, [/central\s*tax/i, /cgst/i]),
    sgst: matchHeader(headers, [/state.*ut\s*tax/i, /sgst/i, /utgst/i, /state\s*tax/i]),
    cess: matchHeader(headers, [/cess/i]),
    invoiceValue: matchHeader(headers, [/invoice\s*value/i, /note\/refund\s*voucher\s*value/i, /note\s*value/i, /total\s*value/i, /gross\s*value/i]),
    noteType: matchHeader(headers, [/note\s*type/i, /document\s*type/i, /voucher\s*type/i], [/ur\s*type/i, /export\s*type/i]),
    hsnCode: matchHeader(headers, [/^hsn$/i, /hsn\s*(code|sac)/i, /hsn/i]),
    hsnDesc: matchHeader(headers, [/description/i, /desc/i]),
    uqc: matchHeader(headers, [/uqc/i, /unit/i]),
    quantity: matchHeader(headers, [/total\s*quantity/i, /quantity/i, /qty/i]),
  };
}
