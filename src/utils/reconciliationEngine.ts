import type {
  BooksColumnMapping,
  EngagementMeta,
  ExceptionRecord,
  GstrColumnMapping,
  GstrSectionKey,
  GstrSheetSelection,
  HsnComparisonRow,
  MonthlyReconciliationRow,
  NormalizedBooksDoc,
  NormalizedGstrDoc,
  NormalizedHsnRow,
  RawWorkbookState,
  ReasonCode,
  ReconciliationResult,
  SummaryCategoryRow,
  TaxAmounts,
  VarianceBridgeRow,
} from '../types/gst';
import {
  REASON_METADATA,
  addTaxAmounts,
  checkDateRelativeToFy,
  diffTaxAmounts,
  emptyTaxAmounts,
  formatDateIN,
  getFinancialYearMonths,
  getFyStartYear,
  getMonthLabelFromKey,
  normalizeGstin,
  normalizeInvoiceNo,
  parseFlexibleDate,
  round2,
  safeNumber,
} from './gstUtils';

export interface ReconciliationInput {
  meta: EngagementMeta;
  invoicesWb: RawWorkbookState | null;
  invoicesSheet: string;
  invoicesMapping: BooksColumnMapping;
  creditNotesWb: RawWorkbookState | null;
  creditNotesSheet: string;
  creditNotesMapping: BooksColumnMapping;
  gstrWb: RawWorkbookState | null;
  gstrSheets: GstrSheetSelection;
  gstrMappings: Record<GstrSectionKey, GstrColumnMapping>;
  existingRemarks?: Record<string, string>;
}

interface HsnAccumulator {
  hsnCode: string;
  description: string;
  taxable: number;
  igst: number;
  cgst: number;
  sgst: number;
  cess: number;
}

/**
 * Robust detection for Void / Voided / Draft / Cancelled / Deleted / Annulled / Rejected documents.
 * Uses word-boundary matching so "Void", "Voided", "Void - Duplicate", "Cancelled (Void)", "Draft" are all caught.
 */
function isCancelledStatus(statusVal: unknown): boolean {
  const s = String(statusVal ?? '').trim();
  if (!s) return false;
  return /\b(void|voided|draft|cancelled|canceled|deleted|annulled|rejected)\b/i.test(s);
}

function isExportSupply(gstTreatment: string, placeOfSupply: string, shippingBillNo: string): boolean {
  if (shippingBillNo.trim() !== '') return true;
  if (/(export|overseas|wpay|wopay|lut|expwp|expwop|zero.?rated|foreign)/i.test(gstTreatment)) return true;
  if (/(outside\s*india|export|foreign|other\s*country|\b96\b|overseas)/i.test(placeOfSupply)) return true;
  return false;
}

function extractBooksDocs(
  wb: RawWorkbookState | null,
  sheetName: string,
  mapping: BooksColumnMapping,
  docType: 'INV' | 'CN',
  fyStartYear: number,
  hsnBooksMap: Map<string, HsnAccumulator>,
): { docs: NormalizedBooksDoc[]; excludedVoidCount: number } {
  if (!wb || !sheetName || !wb.sheets[sheetName]) return { docs: [], excludedVoidCount: 0 };
  const sheet = wb.sheets[sheetName];
  const rows = sheet.rows;
  const grouped = new Map<string, NormalizedBooksDoc>();
  const signForHsn = docType === 'INV' ? 1 : -1;

  // Identify status columns to inspect (mapped status column PLUS any fallback status header in raw sheet
  // so Void invoices are NEVER accidentally included even if the user didn't manually map Status!)
  const fallbackStatusHeaders = sheet.headers.filter(
    (h) =>
      /^(invoice\s*|credit\s*note\s*|note\s*|document\s*|bill\s*|voucher\s*)?status$/i.test(h.trim()) &&
      !/payment|einvoice|e-?way|gst/i.test(h),
  );
  const statusColsToCheck = Array.from(
    new Set([mapping.status, ...fallbackStatusHeaders].filter((c): c is string => Boolean(c))),
  );

  // For Credit Notes, also detect fallback "Associated Invoice / Original Invoice" columns if not manually mapped
  const fallbackAssocInvHeaders =
    docType === 'CN'
      ? sheet.headers.filter(
          (h) =>
            /(associate[d]?\s*invoice|invoices?\s*credited|original\s*invoice|reference\s*invoice|against\s*invoice|linked\s*invoice)/i.test(
              h.trim(),
            ) && !/date|status|amount|value|total/i.test(h),
        )
      : [];
  const assocInvColsToCheck = Array.from(
    new Set([mapping.originalInvNo, ...fallbackAssocInvHeaders].filter((c): c is string => Boolean(c))),
  );

  const inspectRowStatus = (row: Record<string, unknown>): { hasExplicit: boolean; isVoid: boolean } => {
    let hasExplicit = false;
    for (const col of statusColsToCheck) {
      const rawVal = String(row[col] ?? '').trim();
      if (!rawVal) continue;
      hasExplicit = true;
      if (isCancelledStatus(rawVal)) {
        return { hasExplicit: true, isVoid: true };
      }
    }
    return { hasExplicit, isVoid: false };
  };

  // Pre-scan (normalizedDocNo, docDate, gstin) signatures so blank-status continuation rows
  // of a purely Void invoice can be identified WITHOUT ever dropping a valid invoice that reuses the same invoice number!
  const sigStatusMap = new Map<string, { anyExplicitVoid: boolean; anyExplicitValid: boolean }>();
  for (const row of rows) {
    const rawDocNo = String(row[mapping.docNo] ?? '').trim();
    if (!rawDocNo) continue;
    const normNo = normalizeInvoiceNo(rawDocNo);
    const gstin = mapping.gstin ? normalizeGstin(row[mapping.gstin]) : '';
    const parsedDate = parseFlexibleDate(mapping.docDate ? row[mapping.docDate] : '', fyStartYear);
    const sig = `${normNo}||${parsedDate.iso}||${gstin}`;
    const st = inspectRowStatus(row);
    if (st.hasExplicit) {
      const cur = sigStatusMap.get(sig) ?? { anyExplicitVoid: false, anyExplicitValid: false };
      if (st.isVoid) cur.anyExplicitVoid = true;
      else cur.anyExplicitValid = true;
      sigStatusMap.set(sig, cur);
    }
  }

  // Row-level + contiguous-block Void exclusion:
  // If the same invoice number appears BOTH as Void (even first!) and as Valid (Paid/Sent/Closed/etc.),
  // ONLY the Void rows are excluded and the Valid invoice rows are preserved and aggregated.
  let excludedVoidCount = 0;
  let prevNormDocNo = '';
  let prevRowIsVoid = false;

  for (let idx = 0; idx < rows.length; idx++) {
    const row = rows[idx];
    const rawDocNo = String(row[mapping.docNo] ?? '').trim();
    if (!rawDocNo) continue;

    const normalizedDocNo = normalizeInvoiceNo(rawDocNo);
    const gstin = mapping.gstin ? normalizeGstin(row[mapping.gstin]) : '';
    const parsedDate = parseFlexibleDate(mapping.docDate ? row[mapping.docDate] : '', fyStartYear);
    const sig = `${normalizedDocNo}||${parsedDate.iso}||${gstin}`;

    const st = inspectRowStatus(row);
    let rowIsVoid = false;
    if (st.hasExplicit) {
      rowIsVoid = st.isVoid;
    } else if (normalizedDocNo === prevNormDocNo) {
      // Continuation line item with blank status inherits from immediately preceding row of same invoice
      rowIsVoid = prevRowIsVoid;
    } else {
      const sigInfo = sigStatusMap.get(sig);
      if (sigInfo && sigInfo.anyExplicitVoid && !sigInfo.anyExplicitValid) {
        rowIsVoid = true;
      }
    }

    if (rowIsVoid) {
      if (!(normalizedDocNo === prevNormDocNo && prevRowIsVoid)) {
        excludedVoidCount += 1;
      }
      prevNormDocNo = normalizedDocNo;
      prevRowIsVoid = true;
      continue;
    }

    prevNormDocNo = normalizedDocNo;
    prevRowIsVoid = false;

    const partyName = mapping.partyName ? String(row[mapping.partyName] ?? '').trim() : '';
    const placeOfSupply = mapping.placeOfSupply ? String(row[mapping.placeOfSupply] ?? '').trim() : '';
    const gstTreatment = mapping.gstTreatment ? String(row[mapping.gstTreatment] ?? '').trim() : '';
    const shippingBillNo = mapping.shippingBillNo ? String(row[mapping.shippingBillNo] ?? '').trim() : '';
    const taxRate = mapping.taxRate ? safeNumber(row[mapping.taxRate]) : 0;
    const hsnCode = mapping.hsnCode ? String(row[mapping.hsnCode] ?? '').trim().replace(/\.0$/, '') : '';

    let rowOriginalInvNo = '';
    for (const col of assocInvColsToCheck) {
      const v = String(row[col] ?? '').trim();
      if (v) {
        rowOriginalInvNo = v;
        break;
      }
    }

    const taxable = round2(Math.abs(safeNumber(mapping.taxableValue ? row[mapping.taxableValue] : 0)));
    const igst = round2(Math.abs(safeNumber(mapping.igst ? row[mapping.igst] : 0)));
    const cgst = round2(Math.abs(safeNumber(mapping.cgst ? row[mapping.cgst] : 0)));
    const sgst = round2(Math.abs(safeNumber(mapping.sgst ? row[mapping.sgst] : 0)));
    const cess = round2(Math.abs(safeNumber(mapping.cess ? row[mapping.cess] : 0)));
    const totalTax = round2(igst + cgst + sgst + cess);
    const rawInvVal = mapping.invoiceValue ? Math.abs(safeNumber(row[mapping.invoiceValue])) : 0;

    if (hsnCode) {
      const existingHsn = hsnBooksMap.get(hsnCode) ?? {
        hsnCode,
        description: '',
        taxable: 0,
        igst: 0,
        cgst: 0,
        sgst: 0,
        cess: 0,
      };
      existingHsn.taxable = round2(existingHsn.taxable + signForHsn * taxable);
      existingHsn.igst = round2(existingHsn.igst + signForHsn * igst);
      existingHsn.cgst = round2(existingHsn.cgst + signForHsn * cgst);
      existingHsn.sgst = round2(existingHsn.sgst + signForHsn * sgst);
      existingHsn.cess = round2(existingHsn.cess + signForHsn * cess);
      hsnBooksMap.set(hsnCode, existingHsn);
    }

    const groupKey = `${normalizedDocNo}||${gstin}`;
    const existing = grouped.get(groupKey);
    if (existing) {
      existing.taxable = round2(existing.taxable + taxable);
      existing.igst = round2(existing.igst + igst);
      existing.cgst = round2(existing.cgst + cgst);
      existing.sgst = round2(existing.sgst + sgst);
      existing.cess = round2(existing.cess + cess);
      existing.totalTax = round2(existing.igst + existing.cgst + existing.sgst + existing.cess);
      existing.invoiceValue = round2(existing.taxable + existing.totalTax);
      existing.lineCount += 1;
      if (!existing.taxRate && taxRate) existing.taxRate = taxRate;
      if (rowOriginalInvNo) {
        if (!existing.originalInvNo) {
          existing.originalInvNo = rowOriginalInvNo;
        } else if (!existing.originalInvNo.includes(rowOriginalInvNo)) {
          existing.originalInvNo = `${existing.originalInvNo}, ${rowOriginalInvNo}`;
        }
      }
      if (isExportSupply(gstTreatment, placeOfSupply, shippingBillNo)) {
        existing.supplyCategory = 'EXP';
      }
    } else {
      const isExp = isExportSupply(gstTreatment, placeOfSupply, shippingBillNo);
      const supplyCategory: 'B2B' | 'B2C' | 'EXP' = isExp ? 'EXP' : gstin.length >= 15 ? 'B2B' : 'B2C';
      grouped.set(groupKey, {
        id: `${docType}-${idx + 1}`,
        docType,
        rawDocNo,
        normalizedDocNo,
        docDate: parsedDate.iso,
        returnMonth: parsedDate.returnMonth,
        monthKey: parsedDate.monthKey,
        gstin,
        partyName: partyName || (supplyCategory === 'EXP' ? 'Overseas Export Customer' : supplyCategory === 'B2C' ? 'Unregistered Customer' : '—'),
        placeOfSupply,
        gstTreatment,
        shippingBillNo,
        supplyCategory,
        taxRate,
        taxable,
        igst,
        cgst,
        sgst,
        cess,
        totalTax,
        invoiceValue: rawInvVal > 0 && Math.abs(rawInvVal - (taxable + totalTax)) <= 5 ? round2(rawInvVal) : round2(taxable + totalTax),
        lineCount: 1,
        originalInvNo: rowOriginalInvNo,
        sourceSheet: docType === 'INV' ? 'Books_Invoices' : 'Books_Credit_Notes',
      });
    }
  }

  return {
    docs: Array.from(grouped.values()).sort((a, b) => a.monthKey.localeCompare(b.monthKey) || a.rawDocNo.localeCompare(b.rawDocNo)),
    excludedVoidCount,
  };
}

function extractGstrDocs(
  wb: RawWorkbookState | null,
  sheetName: string,
  mapping: GstrColumnMapping,
  section: 'B2B' | 'B2C' | 'B2BA' | 'EXP' | 'CDNR' | 'CDNRA' | 'CDNUR' | 'CDNURA',
  fyStartYear: number,
): NormalizedGstrDoc[] {
  if (!wb || !sheetName || !wb.sheets[sheetName]) return [];
  const rows = wb.sheets[sheetName].rows;
  const sourceSheetMap = {
    B2B: 'GSTR1_B2B',
    B2C: 'GSTR1_B2C',
    B2BA: 'GSTR1_B2BA',
    EXP: 'GSTR1_EXP',
    CDNR: 'GSTR1_CDNR',
    CDNRA: 'GSTR1_CDNRA',
    CDNUR: 'GSTR1_CDNUR',
    CDNURA: 'GSTR1_CDNURA',
  } as const;
  const sourceSheet = sourceSheetMap[section];
  const isNoteSection = section === 'CDNR' || section === 'CDNRA' || section === 'CDNUR' || section === 'CDNURA';

  const grouped = new Map<string, NormalizedGstrDoc>();

  for (let idx = 0; idx < rows.length; idx++) {
    const row = rows[idx];
    const taxable = round2(Math.abs(safeNumber(mapping.taxableValue ? row[mapping.taxableValue] : 0)));
    const igst = round2(Math.abs(safeNumber(mapping.igst ? row[mapping.igst] : 0)));
    const cgst = round2(Math.abs(safeNumber(mapping.cgst ? row[mapping.cgst] : 0)));
    const sgst = round2(Math.abs(safeNumber(mapping.sgst ? row[mapping.sgst] : 0)));
    const cess = round2(Math.abs(safeNumber(mapping.cess ? row[mapping.cess] : 0)));
    const totalTax = round2(igst + cgst + sgst + cess);

    if (taxable === 0 && totalTax === 0) continue;

    const rawDocNo = mapping.docNo ? String(row[mapping.docNo] ?? '').trim() : '';
    const originalDocNo = mapping.originalDocNo ? String(row[mapping.originalDocNo] ?? '').trim() : '';
    const gstin = mapping.gstin ? normalizeGstin(row[mapping.gstin]) : '';
    const partyName = mapping.partyName ? String(row[mapping.partyName] ?? '').trim() : '';
    const placeOfSupply = mapping.placeOfSupply ? String(row[mapping.placeOfSupply] ?? '').trim() : '';
    const exportType = mapping.exportType ? String(row[mapping.exportType] ?? '').trim() : '';
    const shippingBillNo = mapping.shippingBillNo ? String(row[mapping.shippingBillNo] ?? '').trim() : '';
    const portCode = mapping.portCode ? String(row[mapping.portCode] ?? '').trim() : '';
    const taxRate = mapping.taxRate ? safeNumber(row[mapping.taxRate]) : 0;

    const docDateParsed = parseFlexibleDate(mapping.docDate ? row[mapping.docDate] : '', fyStartYear);
    const origDateParsed =
      mapping.originalDocDate && String(row[mapping.originalDocDate] ?? '').trim() !== ''
        ? parseFlexibleDate(row[mapping.originalDocDate], fyStartYear)
        : { iso: '', monthKey: 'Unknown', returnMonth: 'Unknown' };
    const periodParsed =
      mapping.returnPeriod && String(row[mapping.returnPeriod] ?? '').trim() !== ''
        ? parseFlexibleDate(row[mapping.returnPeriod], fyStartYear)
        : docDateParsed;

    const monthKey = periodParsed.monthKey !== 'Unknown' ? periodParsed.monthKey : docDateParsed.monthKey;
    const returnMonth = periodParsed.returnMonth !== 'Unknown' ? periodParsed.returnMonth : docDateParsed.returnMonth;

    const rawNoteType = mapping.noteType ? String(row[mapping.noteType] ?? '').trim().toUpperCase() : 'C';
    const noteType: 'C' | 'D' = rawNoteType.startsWith('D') ? 'D' : 'C';

    const effectiveDocNo =
      section === 'B2C'
        ? `B2C-${returnMonth}-${placeOfSupply || 'ALL'}-${taxRate}%`
        : rawDocNo || originalDocNo || `ROW-${idx + 1}`;
    const normalizedDocNo = normalizeInvoiceNo(effectiveDocNo);
    const normalizedOriginalDocNo = originalDocNo ? normalizeInvoiceNo(originalDocNo) : '';

    const groupKey =
      section === 'B2C'
        ? `B2C||${monthKey}||${placeOfSupply}||${taxRate}`
        : `${section}||${normalizedDocNo}||${gstin}||${monthKey}`;

    const existing = grouped.get(groupKey);
    if (existing) {
      existing.taxable = round2(existing.taxable + taxable);
      existing.igst = round2(existing.igst + igst);
      existing.cgst = round2(existing.cgst + cgst);
      existing.sgst = round2(existing.sgst + sgst);
      existing.cess = round2(existing.cess + cess);
      existing.totalTax = round2(existing.igst + existing.cgst + existing.sgst + existing.cess);
      existing.invoiceValue = round2(existing.taxable + existing.totalTax);
    } else {
      const rawInvVal = mapping.invoiceValue ? Math.abs(safeNumber(row[mapping.invoiceValue])) : 0;
      const defaultParty =
        section === 'B2C'
          ? `B2C (${placeOfSupply || 'Consolidated'})`
          : section === 'EXP'
            ? `Export (${exportType || (igst > 0 ? 'WPAY' : 'WOPAY')})`
            : section === 'CDNUR' || section === 'CDNURA'
              ? `Unregistered / Export (${exportType || section})`
              : '—';

      grouped.set(groupKey, {
        id: `${section}-${idx + 1}`,
        section,
        rawDocNo: effectiveDocNo,
        normalizedDocNo,
        originalDocNo: originalDocNo || undefined,
        normalizedOriginalDocNo: normalizedOriginalDocNo || undefined,
        originalDocDate: origDateParsed.iso || undefined,
        docDate: docDateParsed.iso,
        returnMonth,
        monthKey,
        gstin,
        partyName: partyName || defaultParty,
        placeOfSupply: placeOfSupply || (section === 'EXP' ? 'Outside India' : ''),
        exportType: exportType || undefined,
        shippingBillNo: shippingBillNo || undefined,
        portCode: portCode || undefined,
        taxRate,
        noteType: isNoteSection ? noteType : undefined,
        taxable,
        igst,
        cgst,
        sgst,
        cess,
        totalTax,
        invoiceValue: rawInvVal > 0 && Math.abs(rawInvVal - (taxable + totalTax)) <= 5 ? round2(rawInvVal) : round2(taxable + totalTax),
        sourceSheet,
      });
    }
  }

  return Array.from(grouped.values()).sort((a, b) => a.monthKey.localeCompare(b.monthKey) || a.rawDocNo.localeCompare(b.rawDocNo));
}

function extractGstrHsn(
  wb: RawWorkbookState | null,
  sheetName: string,
  mapping: GstrColumnMapping,
): NormalizedHsnRow[] {
  if (!wb || !sheetName || !wb.sheets[sheetName]) return [];
  const rows = wb.sheets[sheetName].rows;
  const grouped = new Map<string, NormalizedHsnRow>();

  for (const row of rows) {
    const hsnCode = mapping.hsnCode ? String(row[mapping.hsnCode] ?? '').trim().replace(/\.0$/, '') : '';
    if (!hsnCode) continue;
    const description = mapping.hsnDesc ? String(row[mapping.hsnDesc] ?? '').trim() : '';
    const uqc = mapping.uqc ? String(row[mapping.uqc] ?? '').trim() : 'NOS';
    const quantity = mapping.quantity ? safeNumber(row[mapping.quantity]) : 0;
    const taxRate = mapping.taxRate ? safeNumber(row[mapping.taxRate]) : 0;
    const taxable = round2(safeNumber(mapping.taxableValue ? row[mapping.taxableValue] : 0));
    const igst = round2(safeNumber(mapping.igst ? row[mapping.igst] : 0));
    const cgst = round2(safeNumber(mapping.cgst ? row[mapping.cgst] : 0));
    const sgst = round2(safeNumber(mapping.sgst ? row[mapping.sgst] : 0));
    const cess = round2(safeNumber(mapping.cess ? row[mapping.cess] : 0));
    const totalTax = round2(igst + cgst + sgst + cess);

    const existing = grouped.get(hsnCode);
    if (existing) {
      existing.quantity = round2(existing.quantity + quantity);
      existing.taxable = round2(existing.taxable + taxable);
      existing.igst = round2(existing.igst + igst);
      existing.cgst = round2(existing.cgst + cgst);
      existing.sgst = round2(existing.sgst + sgst);
      existing.cess = round2(existing.cess + cess);
      existing.totalTax = round2(existing.igst + existing.cgst + existing.sgst + existing.cess);
      existing.totalValue = round2(existing.taxable + existing.totalTax);
    } else {
      grouped.set(hsnCode, {
        hsnCode,
        description,
        uqc,
        quantity: round2(quantity),
        taxRate,
        taxable,
        igst,
        cgst,
        sgst,
        cess,
        totalTax,
        totalValue: round2(taxable + totalTax),
      });
    }
  }

  return Array.from(grouped.values()).sort((a, b) => a.hsnCode.localeCompare(b.hsnCode));
}

function toTaxAmounts(doc: {
  taxable: number;
  igst: number;
  cgst: number;
  sgst: number;
  cess: number;
  totalTax: number;
  invoiceValue: number;
}): TaxAmounts {
  return {
    taxable: round2(doc.taxable),
    igst: round2(doc.igst),
    cgst: round2(doc.cgst),
    sgst: round2(doc.sgst),
    cess: round2(doc.cess),
    totalTax: round2(doc.totalTax),
    invoiceValue: round2(doc.invoiceValue),
  };
}

function negateTaxAmounts(t: TaxAmounts): TaxAmounts {
  return {
    taxable: round2(-t.taxable),
    igst: round2(-t.igst),
    cgst: round2(-t.cgst),
    sgst: round2(-t.sgst),
    cess: round2(-t.cess),
    totalTax: round2(-t.totalTax),
    invoiceValue: round2(-t.invoiceValue),
  };
}

function classifyDifference(
  booksAmt: TaxAmounts,
  gstrAmt: TaxAmounts,
  booksMonth: string,
  gstrMonth: string,
  tolerance: number,
  mode: 'B2B' | 'B2BA' | 'EXP' | 'CDNR' | 'CDNRA' | 'CDNUR' | 'CDNURA',
): { code: ReasonCode; detail: string } {
  const dTaxable = round2(booksAmt.taxable - gstrAmt.taxable);
  const dIgst = round2(booksAmt.igst - gstrAmt.igst);
  const dCgst = round2(booksAmt.cgst - gstrAmt.cgst);
  const dSgst = round2(booksAmt.sgst - gstrAmt.sgst);
  const dCess = round2(booksAmt.cess - gstrAmt.cess);
  const dTotalTax = round2(booksAmt.totalTax - gstrAmt.totalTax);

  const taxableClose = Math.abs(dTaxable) <= tolerance;
  const totalTaxClose = Math.abs(dTotalTax) <= tolerance;
  const allHeadsClose =
    taxableClose &&
    Math.abs(dIgst) <= tolerance &&
    Math.abs(dCgst) <= tolerance &&
    Math.abs(dSgst) <= tolerance &&
    Math.abs(dCess) <= tolerance;

  const isTiming = booksMonth !== gstrMonth && booksMonth !== 'Unknown' && gstrMonth !== 'Unknown';

  const taxHeadSwapped =
    taxableClose &&
    totalTaxClose &&
    !allHeadsClose &&
    Math.abs(dIgst) > tolerance &&
    Math.abs(dCgst + dSgst) > tolerance;

  if (taxHeadSwapped) {
    return {
      code: 'TAX_HEAD_MISMATCH',
      detail: `Total tax reconciles, but tax head differs: Books has ${booksAmt.igst > 0 ? 'IGST' : 'CGST+SGST'} whereas GSTR-1 reports ${gstrAmt.igst > 0 ? 'IGST' : 'CGST+SGST'}.`,
    };
  }

  if (allHeadsClose) {
    if (isTiming) {
      const timingCode: ReasonCode =
        mode === 'EXP'
          ? 'EXP_TIMING_DIFF'
          : mode === 'CDNR' || mode === 'CDNRA'
            ? 'CN_TIMING_MISMATCH'
            : mode === 'CDNUR' || mode === 'CDNURA'
              ? 'CDNUR_TIMING_MISMATCH'
              : 'TIMING_DIFF';
      const amendNote = mode === 'B2BA' || mode === 'CDNRA' || mode === 'CDNURA' ? ` (via ${mode} amendment)` : '';
      return {
        code: timingCode,
        detail: `Accounted in Books (${booksMonth}) and finalized in GSTR-1 (${gstrMonth})${amendNote}. Amounts match; net annual impact is Nil.`,
      };
    }
    const exactZero = dTaxable === 0 && dIgst === 0 && dCgst === 0 && dSgst === 0 && dCess === 0;
    if (exactZero) {
      return {
        code: 'MATCHED',
        detail: mode === 'B2BA' || mode === 'CDNRA' || mode === 'CDNURA' ? `Reconciled after ${mode} amendment.` : 'Exact match across taxable value and all tax heads.',
      };
    }
    return {
      code: 'ROUNDING_DIFF',
      detail: `Minor rounding variance within ±₹${tolerance.toFixed(2)} tolerance (Taxable Δ ₹${dTaxable.toFixed(2)}, Tax Δ ₹${dTotalTax.toFixed(2)}).`,
    };
  }

  if (mode === 'B2BA') {
    return {
      code: 'B2BA_AMENDMENT_DIFF',
      detail: `Amended via GSTR-1 B2BA (${gstrMonth}); residual variance of Taxable ₹${dTaxable.toFixed(2)} and Tax ₹${dTotalTax.toFixed(2)} vs Zoho Books.`,
    };
  }
  if (mode === 'CDNRA') {
    return {
      code: 'CDNRA_AMENDMENT_DIFF',
      detail: `Amended via GSTR-1 CDNRA (${gstrMonth}); residual variance of Taxable ₹${dTaxable.toFixed(2)} and Tax ₹${dTotalTax.toFixed(2)} vs Zoho Books.`,
    };
  }
  if (mode === 'CDNURA') {
    return {
      code: 'CDNURA_AMENDMENT_DIFF',
      detail: `Amended via GSTR-1 CDNURA (${gstrMonth}); residual variance of Taxable ₹${dTaxable.toFixed(2)} and Tax ₹${dTotalTax.toFixed(2)} vs Zoho Books.`,
    };
  }
  if (mode === 'EXP') {
    return {
      code: 'EXP_VALUE_MISMATCH',
      detail: `Export invoice value/IGST mismatch: Taxable Δ ₹${dTaxable.toFixed(2)}, IGST Δ ₹${dIgst.toFixed(2)}${isTiming ? ` (also period shift ${booksMonth} vs ${gstrMonth})` : ''}.`,
    };
  }
  if (mode === 'CDNR') {
    return {
      code: 'CN_VALUE_MISMATCH',
      detail: `Credit Note (CDNR) amounts differ: Taxable Δ ₹${dTaxable.toFixed(2)}, Tax Δ ₹${dTotalTax.toFixed(2)}${isTiming ? ` (also period shift ${booksMonth} vs ${gstrMonth})` : ''}.`,
    };
  }
  if (mode === 'CDNUR') {
    return {
      code: 'CDNUR_VALUE_MISMATCH',
      detail: `Unregistered/Export Credit Note (CDNUR) amounts differ: Taxable Δ ₹${dTaxable.toFixed(2)}, Tax Δ ₹${dTotalTax.toFixed(2)}${isTiming ? ` (also period shift ${booksMonth} vs ${gstrMonth})` : ''}.`,
    };
  }

  return {
    code: 'VALUE_TAX_MISMATCH',
    detail: `Invoice value/tax mismatch: Taxable Δ ₹${dTaxable.toFixed(2)}, Total Tax Δ ₹${dTotalTax.toFixed(2)}${isTiming ? ` (also reported in ${gstrMonth})` : ''}.`,
  };
}

/**
 * Links CN amendment rows (CDNRA / CDNURA) to their original CDNR / CDNUR rows and computes
 * signed Net Differential Impact (RevisedSigned - OriginalSigned) so live SUMIFS never double-counts!
 */
function buildEffectiveNoteList(
  originals: NormalizedGstrDoc[],
  amendments: NormalizedGstrDoc[],
  amendSectionLabel: 'CDNRA' | 'CDNURA',
) {
  const origByKey = new Map<string, NormalizedGstrDoc>();
  const origByNo = new Map<string, NormalizedGstrDoc>();
  for (const o of originals) {
    origByKey.set(`${o.normalizedDocNo}||${o.gstin}`, o);
    if (!origByNo.has(o.normalizedDocNo)) origByNo.set(o.normalizedDocNo, o);
  }

  const supersededIds = new Set<string>();
  const effectiveList: Array<{
    primaryDoc: NormalizedGstrDoc;
    isAmended: boolean;
    originalNote?: NormalizedGstrDoc;
  }> = [];

  for (const amend of amendments) {
    const origNo = amend.normalizedOriginalDocNo || amend.normalizedDocNo;
    const origMatch = origByKey.get(`${origNo}||${amend.gstin}`) ?? origByNo.get(origNo);
    const revSign = amend.noteType === 'D' ? 1 : -1;

    if (origMatch) {
      supersededIds.add(origMatch.id);
      const origSign = origMatch.noteType === 'D' ? 1 : -1;
      amend.netTaxableImpact = round2(revSign * amend.taxable - origSign * origMatch.taxable);
      amend.netIgstImpact = round2(revSign * amend.igst - origSign * origMatch.igst);
      amend.netCgstImpact = round2(revSign * amend.cgst - origSign * origMatch.cgst);
      amend.netSgstImpact = round2(revSign * amend.sgst - origSign * origMatch.sgst);
      amend.netCessImpact = round2(revSign * amend.cess - origSign * origMatch.cess);
      origMatch.matchStatus = `Amended via ${amendSectionLabel}`;
      origMatch.reasonLabel = `Superseded by ${amendSectionLabel} in ${amend.returnMonth}`;
    } else {
      amend.netTaxableImpact = round2(revSign * amend.taxable);
      amend.netIgstImpact = round2(revSign * amend.igst);
      amend.netCgstImpact = round2(revSign * amend.cgst);
      amend.netSgstImpact = round2(revSign * amend.sgst);
      amend.netCessImpact = round2(revSign * amend.cess);
    }

    effectiveList.push({
      primaryDoc: amend,
      isAmended: true,
      originalNote: origMatch,
    });
  }

  for (const o of originals) {
    if (!supersededIds.has(o.id)) {
      effectiveList.push({
        primaryDoc: o,
        isAmended: false,
      });
    }
  }

  return effectiveList;
}

export function runGstReconciliation(input: ReconciliationInput): ReconciliationResult {
  const { meta, existingRemarks = {} } = input;
  const tolerance = Number.isFinite(meta.tolerance) && meta.tolerance >= 0 ? meta.tolerance : 1;
  const fyStartYear = getFyStartYear(meta.financialYear);

  const hsnBooksMap = new Map<string, HsnAccumulator>();

  // 1. Normalize Books Invoices & Credit Notes (with two-pass Void/Draft/Cancelled exclusion!)
  const invExtracted = extractBooksDocs(
    input.invoicesWb,
    input.invoicesSheet,
    input.invoicesMapping,
    'INV',
    fyStartYear,
    hsnBooksMap,
  );
  const booksInvoices = invExtracted.docs;
  const excludedVoidInvoices = invExtracted.excludedVoidCount;

  const cnExtracted = extractBooksDocs(
    input.creditNotesWb,
    input.creditNotesSheet,
    input.creditNotesMapping,
    'CN',
    fyStartYear,
    hsnBooksMap,
  );
  const booksCreditNotes = cnExtracted.docs;
  const excludedVoidCN = cnExtracted.excludedVoidCount;

  // 2. Normalize GSTR-1 multi-sheet datasets (B2B, B2C, B2BA, EXP, CDNR, CDNRA, CDNUR, CDNURA, HSN)
  const gstrB2B = extractGstrDocs(input.gstrWb, input.gstrSheets.b2b, input.gstrMappings.b2b, 'B2B', fyStartYear);
  const gstrB2C = extractGstrDocs(input.gstrWb, input.gstrSheets.b2c, input.gstrMappings.b2c, 'B2C', fyStartYear);
  const gstrB2BA = extractGstrDocs(input.gstrWb, input.gstrSheets.b2ba, input.gstrMappings.b2ba, 'B2BA', fyStartYear);
  const gstrEXP = extractGstrDocs(input.gstrWb, input.gstrSheets.exp, input.gstrMappings.exp, 'EXP', fyStartYear);
  const gstrCDNR = extractGstrDocs(input.gstrWb, input.gstrSheets.cdnr, input.gstrMappings.cdnr, 'CDNR', fyStartYear);
  const gstrCDNRA = extractGstrDocs(input.gstrWb, input.gstrSheets.cdnra, input.gstrMappings.cdnra, 'CDNRA', fyStartYear);
  const gstrCDNUR = extractGstrDocs(input.gstrWb, input.gstrSheets.cdnur, input.gstrMappings.cdnur, 'CDNUR', fyStartYear);
  const gstrCDNURA = extractGstrDocs(input.gstrWb, input.gstrSheets.cdnura, input.gstrMappings.cdnura, 'CDNURA', fyStartYear);
  const gstrHSN = extractGstrHsn(input.gstrWb, input.gstrSheets.hsn, input.gstrMappings.hsn);

  // Reclassify Books Invoices with blank GSTIN whose invoice number appears in GSTR1_EXP
  const gstrExpNoSet = new Set(gstrEXP.map((e) => e.normalizedDocNo));
  for (const inv of booksInvoices) {
    if (inv.supplyCategory === 'B2C' && gstrExpNoSet.has(inv.normalizedDocNo)) {
      inv.supplyCategory = 'EXP';
    }
  }

  // 3. Link B2BA Amendments to Original GSTR1_B2B
  const b2bByKey = new Map<string, NormalizedGstrDoc>();
  const b2bByNo = new Map<string, NormalizedGstrDoc>();
  for (const b of gstrB2B) {
    b2bByKey.set(`${b.normalizedDocNo}||${b.gstin}`, b);
    if (!b2bByNo.has(b.normalizedDocNo)) b2bByNo.set(b.normalizedDocNo, b);
  }

  const supersededB2BIds = new Set<string>();
  const effectiveGstrB2BList: Array<{
    primaryDoc: NormalizedGstrDoc;
    isAmended: boolean;
    originalB2B?: NormalizedGstrDoc;
    effectiveAmounts: TaxAmounts;
  }> = [];

  for (const amend of gstrB2BA) {
    const origNo = amend.normalizedOriginalDocNo || amend.normalizedDocNo;
    const origMatch = b2bByKey.get(`${origNo}||${amend.gstin}`) ?? b2bByNo.get(origNo);

    if (origMatch) {
      supersededB2BIds.add(origMatch.id);
      amend.netTaxableImpact = round2(amend.taxable - origMatch.taxable);
      amend.netIgstImpact = round2(amend.igst - origMatch.igst);
      amend.netCgstImpact = round2(amend.cgst - origMatch.cgst);
      amend.netSgstImpact = round2(amend.sgst - origMatch.sgst);
      amend.netCessImpact = round2(amend.cess - origMatch.cess);
      origMatch.matchStatus = 'Amended via B2BA';
      origMatch.reasonLabel = `Superseded by B2BA in ${amend.returnMonth}`;
    } else {
      amend.netTaxableImpact = amend.taxable;
      amend.netIgstImpact = amend.igst;
      amend.netCgstImpact = amend.cgst;
      amend.netSgstImpact = amend.sgst;
      amend.netCessImpact = amend.cess;
    }

    effectiveGstrB2BList.push({
      primaryDoc: amend,
      isAmended: true,
      originalB2B: origMatch,
      effectiveAmounts: toTaxAmounts(amend),
    });
  }

  for (const b of gstrB2B) {
    if (!supersededB2BIds.has(b.id)) {
      effectiveGstrB2BList.push({
        primaryDoc: b,
        isAmended: false,
        effectiveAmounts: toTaxAmounts(b),
      });
    }
  }

  // 3b. Link CDNRA -> CDNR and CDNURA -> CDNUR
  const effectiveGstrCDNRList = buildEffectiveNoteList(gstrCDNR, gstrCDNRA, 'CDNRA');
  const effectiveGstrCDNURList = buildEffectiveNoteList(gstrCDNUR, gstrCDNURA, 'CDNURA');

  const exceptions: ExceptionRecord[] = [];
  let matchedCount = 0;
  let timingCount = 0;
  let nullifiedPairCount = 0;
  let priorFyCount = 0;

  // Track unfiled Books invoices & CNs so Commercial / Self-Nullifying pairs can be linked via Associated Invoice
  const unfiledInvExceptionMap = new Map<string, { inv: NormalizedBooksDoc; exId: string }>();
  const unfiledCnExceptionMap = new Map<string, { cn: NormalizedBooksDoc; exId: string }>();

  // Helper to check if an unmatched GSTR-1 document's invoice/note date falls outside the selected Financial Year
  const getOutOfFyInfo = (
    gDoc: NormalizedGstrDoc,
  ): { isOutsideFy: boolean; refDate: string; relation: 'PRIOR_FY' | 'NEXT_FY' | 'IN_FY' | 'UNKNOWN' } => {
    const origRel = gDoc.originalDocDate ? checkDateRelativeToFy(gDoc.originalDocDate, fyStartYear) : 'UNKNOWN';
    if (origRel === 'PRIOR_FY' || origRel === 'NEXT_FY') {
      return { isOutsideFy: true, refDate: gDoc.originalDocDate!, relation: origRel };
    }
    const docRel = checkDateRelativeToFy(gDoc.docDate, fyStartYear);
    if (docRel === 'PRIOR_FY' || docRel === 'NEXT_FY') {
      return { isOutsideFy: true, refDate: gDoc.docDate, relation: docRel };
    }
    return { isOutsideFy: false, refDate: gDoc.docDate, relation: docRel };
  };

  const booksB2B = booksInvoices.filter((d) => d.supplyCategory === 'B2B');
  const booksEXP = booksInvoices.filter((d) => d.supplyCategory === 'EXP');
  const booksB2C = booksInvoices.filter((d) => d.supplyCategory === 'B2C');

  // 4. Match Books B2B Invoices vs Effective GSTR-1 B2B (+ B2BA)
  const usedGstrB2BIds = new Set<string>();
  const gstrB2BByExact = new Map<string, typeof effectiveGstrB2BList[number][]>();
  const gstrB2BByNoOnly = new Map<string, typeof effectiveGstrB2BList[number][]>();
  for (const item of effectiveGstrB2BList) {
    const exactKey = `${item.primaryDoc.normalizedDocNo}||${item.primaryDoc.gstin}`;
    gstrB2BByExact.set(exactKey, [...(gstrB2BByExact.get(exactKey) ?? []), item]);
    gstrB2BByNoOnly.set(item.primaryDoc.normalizedDocNo, [...(gstrB2BByNoOnly.get(item.primaryDoc.normalizedDocNo) ?? []), item]);
    if (item.primaryDoc.normalizedOriginalDocNo && item.primaryDoc.normalizedOriginalDocNo !== item.primaryDoc.normalizedDocNo) {
      const origExact = `${item.primaryDoc.normalizedOriginalDocNo}||${item.primaryDoc.gstin}`;
      gstrB2BByExact.set(origExact, [...(gstrB2BByExact.get(origExact) ?? []), item]);
      gstrB2BByNoOnly.set(item.primaryDoc.normalizedOriginalDocNo, [...(gstrB2BByNoOnly.get(item.primaryDoc.normalizedOriginalDocNo) ?? []), item]);
    }
  }

  for (const inv of booksB2B) {
    const exactKey = `${inv.normalizedDocNo}||${inv.gstin}`;
    let candidate = (gstrB2BByExact.get(exactKey) ?? []).find((c) => !usedGstrB2BIds.has(c.primaryDoc.id));
    let gstinMismatchNote = '';

    if (!candidate) {
      candidate = (gstrB2BByNoOnly.get(inv.normalizedDocNo) ?? []).find((c) => !usedGstrB2BIds.has(c.primaryDoc.id));
      if (candidate && candidate.primaryDoc.gstin !== inv.gstin) {
        gstinMismatchNote = ` (GSTIN differs: Books ${inv.gstin || 'Blank'} vs GSTR-1 ${candidate.primaryDoc.gstin || 'Blank'})`;
      }
    }

    const booksAmt = toTaxAmounts(inv);

    if (!candidate) {
      const reasonMeta = REASON_METADATA.MISSING_IN_GSTR1;
      inv.matchStatus = 'Unmatched';
      inv.reasonCode = 'MISSING_IN_GSTR1';
      inv.reasonLabel = reasonMeta.label;
      const exId = `INV-MISS-${inv.normalizedDocNo}-${inv.gstin}`;
      unfiledInvExceptionMap.set(inv.id, { inv, exId });
      exceptions.push({
        id: exId,
        docType: 'Invoice (B2B)',
        key: exactKey,
        docNo: inv.rawDocNo,
        gstin: inv.gstin,
        partyName: inv.partyName,
        booksMonth: inv.returnMonth,
        gstrMonth: 'Not Filed',
        booksDate: inv.docDate,
        gstrDate: '',
        books: booksAmt,
        gstr1: emptyTaxAmounts(),
        diff: booksAmt,
        reasonCode: 'MISSING_IN_GSTR1',
        reasonLabel: reasonMeta.label,
        reasonDetail: `Invoice recorded in Zoho Books (${inv.returnMonth}) not found in Consolidated GSTR-1 B2B/B2BA.`,
        severity: reasonMeta.severity,
        sourceLinkSheet: 'Books_Invoices',
        caRemark: existingRemarks[exId] ?? '',
      });
      continue;
    }

    usedGstrB2BIds.add(candidate.primaryDoc.id);
    const gstrAmt = candidate.effectiveAmounts;
    const diffAmt = diffTaxAmounts(booksAmt, gstrAmt);
    const effectiveGstrMonth = candidate.primaryDoc.returnMonth;

    const classification = classifyDifference(
      booksAmt,
      gstrAmt,
      inv.returnMonth,
      effectiveGstrMonth,
      tolerance,
      candidate.isAmended ? 'B2BA' : 'B2B',
    );

    const reasonMeta = REASON_METADATA[classification.code];
    inv.matchStatus =
      classification.code === 'MATCHED' || classification.code === 'ROUNDING_DIFF'
        ? 'Reconciled'
        : classification.code === 'TIMING_DIFF'
          ? 'Timing Difference'
          : 'Exception';
    inv.reasonCode = classification.code;
    inv.reasonLabel = reasonMeta.label;

    candidate.primaryDoc.matchStatus = inv.matchStatus;
    candidate.primaryDoc.reasonCode = classification.code;
    candidate.primaryDoc.reasonLabel = reasonMeta.label;

    if (classification.code === 'MATCHED') {
      matchedCount += 1;
    } else if (classification.code === 'ROUNDING_DIFF') {
      matchedCount += 1;
      const exId = `INV-RND-${inv.normalizedDocNo}-${inv.gstin}`;
      exceptions.push({
        id: exId,
        docType: candidate.isAmended ? 'Amendment (B2BA)' : 'Invoice (B2B)',
        key: exactKey,
        docNo: inv.rawDocNo,
        gstin: inv.gstin,
        partyName: inv.partyName,
        booksMonth: inv.returnMonth,
        gstrMonth: effectiveGstrMonth,
        booksDate: inv.docDate,
        gstrDate: candidate.primaryDoc.docDate,
        books: booksAmt,
        gstr1: gstrAmt,
        diff: diffAmt,
        reasonCode: 'ROUNDING_DIFF',
        reasonLabel: reasonMeta.label,
        reasonDetail: `${classification.detail}${gstinMismatchNote}`,
        severity: 'ok',
        sourceLinkSheet: candidate.isAmended ? 'GSTR1_B2BA' : 'GSTR1_B2B',
        caRemark: existingRemarks[exId] ?? '',
      });
    } else {
      if (classification.code === 'TIMING_DIFF') {
        matchedCount += 1;
        timingCount += 1;
      }
      const exId = `INV-VAR-${inv.normalizedDocNo}-${inv.gstin}`;
      exceptions.push({
        id: exId,
        docType: candidate.isAmended ? 'Amendment (B2BA)' : 'Invoice (B2B)',
        key: exactKey,
        docNo: inv.rawDocNo,
        gstin: inv.gstin,
        partyName: inv.partyName,
        booksMonth: inv.returnMonth,
        gstrMonth: effectiveGstrMonth,
        booksDate: inv.docDate,
        gstrDate: candidate.primaryDoc.docDate,
        books: booksAmt,
        gstr1: gstrAmt,
        diff: diffAmt,
        reasonCode: classification.code,
        reasonLabel: reasonMeta.label,
        reasonDetail: `${classification.detail}${gstinMismatchNote}`,
        severity: reasonMeta.severity,
        sourceLinkSheet: candidate.isAmended ? 'GSTR1_B2BA' : 'GSTR1_B2B',
        caRemark: existingRemarks[exId] ?? '',
      });
    }
  }

  for (const item of effectiveGstrB2BList) {
    if (usedGstrB2BIds.has(item.primaryDoc.id)) continue;
    const gDoc = item.primaryDoc;
    const fyCheck = getOutOfFyInfo(gDoc);
    const reasonCode: ReasonCode = fyCheck.isOutsideFy ? 'PRIOR_FY_IN_GSTR1' : 'EXCESS_IN_GSTR1';
    const reasonMeta = REASON_METADATA[reasonCode];
    if (fyCheck.isOutsideFy) priorFyCount += 1;

    gDoc.matchStatus = fyCheck.isOutsideFy
      ? fyCheck.relation === 'PRIOR_FY'
        ? 'Previous FY Invoice'
        : 'Outside Selected FY'
      : 'Unmatched';
    gDoc.reasonCode = reasonCode;
    gDoc.reasonLabel = reasonMeta.label;
    const gstrAmt = item.effectiveAmounts;
    const exId = `${fyCheck.isOutsideFy ? 'GSTR-PFY' : 'GSTR-EXC'}-${gDoc.normalizedDocNo}-${gDoc.gstin}`;
    exceptions.push({
      id: exId,
      docType: item.isAmended ? 'Amendment (B2BA)' : 'Invoice (B2B)',
      key: `${gDoc.normalizedDocNo}||${gDoc.gstin}`,
      docNo: gDoc.rawDocNo,
      gstin: gDoc.gstin,
      partyName: gDoc.partyName,
      booksMonth: fyCheck.isOutsideFy ? (fyCheck.relation === 'PRIOR_FY' ? 'Previous FY' : 'Outside FY') : 'Not in Books',
      gstrMonth: gDoc.returnMonth,
      booksDate: '',
      gstrDate: fyCheck.refDate || gDoc.docDate,
      books: emptyTaxAmounts(),
      gstr1: gstrAmt,
      diff: negateTaxAmounts(gstrAmt),
      reasonCode,
      reasonLabel: reasonMeta.label,
      reasonDetail: fyCheck.isOutsideFy
        ? `Invoice dated ${formatDateIN(fyCheck.refDate)} falls ${fyCheck.relation === 'PRIOR_FY' ? 'prior to' : 'after'} selected ${meta.financialYear} and was reported in GSTR-1 ${gDoc.section} (${gDoc.returnMonth}). Cannot be found in current-year Books.`
        : `Invoice reported in GSTR-1 ${gDoc.section} (${gDoc.returnMonth}) not found in Zoho Books Output Invoice dump.`,
      severity: reasonMeta.severity,
      sourceLinkSheet: gDoc.sourceSheet,
      caRemark: existingRemarks[exId] ?? '',
    });
  }

  // 4b. Match Books Export Invoices (EXP) vs GSTR-1 EXP
  const usedGstrExpIds = new Set<string>();
  const gstrExpByNo = new Map<string, NormalizedGstrDoc[]>();
  for (const exp of gstrEXP) {
    gstrExpByNo.set(exp.normalizedDocNo, [...(gstrExpByNo.get(exp.normalizedDocNo) ?? []), exp]);
  }

  for (const inv of booksEXP) {
    const candidate = (gstrExpByNo.get(inv.normalizedDocNo) ?? []).find((e) => !usedGstrExpIds.has(e.id));
    const booksAmt = toTaxAmounts(inv);

    if (!candidate) {
      const reasonMeta = REASON_METADATA.EXP_UNREPORTED;
      inv.matchStatus = 'Unmatched';
      inv.reasonCode = 'EXP_UNREPORTED';
      inv.reasonLabel = reasonMeta.label;
      const exId = `EXP-MISS-${inv.normalizedDocNo}`;
      unfiledInvExceptionMap.set(inv.id, { inv, exId });
      exceptions.push({
        id: exId,
        docType: 'Export (EXP)',
        key: `EXP||${inv.normalizedDocNo}`,
        docNo: inv.rawDocNo,
        gstin: 'Export (Overseas)',
        partyName: inv.partyName,
        booksMonth: inv.returnMonth,
        gstrMonth: 'Not Filed',
        booksDate: inv.docDate,
        gstrDate: '',
        books: booksAmt,
        gstr1: emptyTaxAmounts(),
        diff: booksAmt,
        reasonCode: 'EXP_UNREPORTED',
        reasonLabel: reasonMeta.label,
        reasonDetail: `Export invoice recorded in Zoho Books (${inv.returnMonth}) not found in Consolidated GSTR-1 EXP sheet.`,
        severity: reasonMeta.severity,
        sourceLinkSheet: 'Books_Invoices',
        caRemark: existingRemarks[exId] ?? '',
      });
      continue;
    }

    usedGstrExpIds.add(candidate.id);
    const gstrAmt = toTaxAmounts(candidate);
    const diffAmt = diffTaxAmounts(booksAmt, gstrAmt);
    const classification = classifyDifference(booksAmt, gstrAmt, inv.returnMonth, candidate.returnMonth, tolerance, 'EXP');
    const reasonMeta = REASON_METADATA[classification.code];

    inv.matchStatus =
      classification.code === 'MATCHED' || classification.code === 'ROUNDING_DIFF'
        ? 'Reconciled'
        : classification.code === 'EXP_TIMING_DIFF'
          ? 'Timing Difference'
          : 'Exception';
    inv.reasonCode = classification.code;
    inv.reasonLabel = reasonMeta.label;
    candidate.matchStatus = inv.matchStatus;
    candidate.reasonCode = classification.code;
    candidate.reasonLabel = reasonMeta.label;

    if (classification.code === 'MATCHED') {
      matchedCount += 1;
    } else {
      if (classification.code === 'ROUNDING_DIFF') matchedCount += 1;
      if (classification.code === 'EXP_TIMING_DIFF') {
        matchedCount += 1;
        timingCount += 1;
      }
      const exId = `EXP-VAR-${inv.normalizedDocNo}`;
      exceptions.push({
        id: exId,
        docType: 'Export (EXP)',
        key: `EXP||${inv.normalizedDocNo}`,
        docNo: inv.rawDocNo,
        gstin: 'Export (Overseas)',
        partyName: inv.partyName,
        booksMonth: inv.returnMonth,
        gstrMonth: candidate.returnMonth,
        booksDate: inv.docDate,
        gstrDate: candidate.docDate,
        books: booksAmt,
        gstr1: gstrAmt,
        diff: diffAmt,
        reasonCode: classification.code,
        reasonLabel: reasonMeta.label,
        reasonDetail: classification.detail,
        severity: reasonMeta.severity,
        sourceLinkSheet: 'GSTR1_EXP',
        caRemark: existingRemarks[exId] ?? '',
      });
    }
  }

  for (const exp of gstrEXP) {
    if (usedGstrExpIds.has(exp.id)) continue;
    const fyCheck = getOutOfFyInfo(exp);
    const reasonCode: ReasonCode = fyCheck.isOutsideFy ? 'PRIOR_FY_IN_GSTR1' : 'EXP_EXCESS_IN_GSTR1';
    const reasonMeta = REASON_METADATA[reasonCode];
    if (fyCheck.isOutsideFy) priorFyCount += 1;

    exp.matchStatus = fyCheck.isOutsideFy
      ? fyCheck.relation === 'PRIOR_FY'
        ? 'Previous FY Export'
        : 'Outside Selected FY'
      : 'Unmatched';
    exp.reasonCode = reasonCode;
    exp.reasonLabel = reasonMeta.label;
    const gstrAmt = toTaxAmounts(exp);
    const exId = `${fyCheck.isOutsideFy ? 'EXP-PFY' : 'EXP-EXC'}-${exp.normalizedDocNo}`;
    exceptions.push({
      id: exId,
      docType: 'Export (EXP)',
      key: `EXP||${exp.normalizedDocNo}`,
      docNo: exp.rawDocNo,
      gstin: 'Export (Overseas)',
      partyName: exp.partyName,
      booksMonth: fyCheck.isOutsideFy ? (fyCheck.relation === 'PRIOR_FY' ? 'Previous FY' : 'Outside FY') : 'Not in Books',
      gstrMonth: exp.returnMonth,
      booksDate: '',
      gstrDate: fyCheck.refDate || exp.docDate,
      books: emptyTaxAmounts(),
      gstr1: gstrAmt,
      diff: negateTaxAmounts(gstrAmt),
      reasonCode,
      reasonLabel: reasonMeta.label,
      reasonDetail: fyCheck.isOutsideFy
        ? `Export invoice dated ${formatDateIN(fyCheck.refDate)} falls ${fyCheck.relation === 'PRIOR_FY' ? 'prior to' : 'after'} selected ${meta.financialYear} and was reported in GSTR-1 EXP (${exp.returnMonth}). Cannot be found in current-year Books.`
        : `Export invoice reported in GSTR-1 EXP (${exp.returnMonth}) not found in Zoho Books Output Invoice dump.`,
      severity: reasonMeta.severity,
      sourceLinkSheet: 'GSTR1_EXP',
      caRemark: existingRemarks[exId] ?? '',
    });
  }

  // 5. Match Credit Notes across CDNR (+ CDNRA) AND CDNUR (+ CDNURA) FY-wide!
  const usedCdnrIds = new Set<string>();
  const usedCdnurIds = new Set<string>();

  const cdnrByExact = new Map<string, typeof effectiveGstrCDNRList[number][]>();
  const cdnrByNoOnly = new Map<string, typeof effectiveGstrCDNRList[number][]>();
  for (const item of effectiveGstrCDNRList) {
    const c = item.primaryDoc;
    const exactKey = `${c.normalizedDocNo}||${c.gstin}`;
    cdnrByExact.set(exactKey, [...(cdnrByExact.get(exactKey) ?? []), item]);
    cdnrByNoOnly.set(c.normalizedDocNo, [...(cdnrByNoOnly.get(c.normalizedDocNo) ?? []), item]);
    if (c.normalizedOriginalDocNo && c.normalizedOriginalDocNo !== c.normalizedDocNo) {
      const origExact = `${c.normalizedOriginalDocNo}||${c.gstin}`;
      cdnrByExact.set(origExact, [...(cdnrByExact.get(origExact) ?? []), item]);
      cdnrByNoOnly.set(c.normalizedOriginalDocNo, [...(cdnrByNoOnly.get(c.normalizedOriginalDocNo) ?? []), item]);
    }
  }

  const cdnurByNo = new Map<string, typeof effectiveGstrCDNURList[number][]>();
  for (const item of effectiveGstrCDNURList) {
    const c = item.primaryDoc;
    cdnurByNo.set(c.normalizedDocNo, [...(cdnurByNo.get(c.normalizedDocNo) ?? []), item]);
    if (c.normalizedOriginalDocNo && c.normalizedOriginalDocNo !== c.normalizedDocNo) {
      cdnurByNo.set(c.normalizedOriginalDocNo, [...(cdnurByNo.get(c.normalizedOriginalDocNo) ?? []), item]);
    }
  }

  const booksB2BCN = booksCreditNotes.filter((c) => c.supplyCategory === 'B2B');
  const booksUnregAndExpCN = booksCreditNotes.filter((c) => c.supplyCategory !== 'B2B');

  const recordMatchedCn = (
    cn: NormalizedBooksDoc,
    candidateItem: { primaryDoc: NormalizedGstrDoc; isAmended: boolean },
    baseMode: 'CDNR' | 'CDNUR',
    crossTableNote = '',
  ) => {
    const candidate = candidateItem.primaryDoc;
    const mode = candidateItem.isAmended ? (baseMode === 'CDNR' ? 'CDNRA' : 'CDNURA') : baseMode;
    const booksAmt = toTaxAmounts(cn);
    const gstrSign = candidate.noteType === 'D' ? 1 : -1;
    const gstrNetImpact = gstrSign === -1 ? negateTaxAmounts(toTaxAmounts(candidate)) : toTaxAmounts(candidate);
    const booksNetImpact = negateTaxAmounts(booksAmt);

    const classification = classifyDifference(booksAmt, toTaxAmounts(candidate), cn.returnMonth, candidate.returnMonth, tolerance, mode);
    const reasonMeta = REASON_METADATA[classification.code];

    const isTiming = classification.code === 'CN_TIMING_MISMATCH' || classification.code === 'CDNUR_TIMING_MISMATCH';
    cn.matchStatus =
      classification.code === 'MATCHED' || classification.code === 'ROUNDING_DIFF'
        ? 'Reconciled'
        : isTiming
          ? 'Timing Difference'
          : 'Exception';
    cn.reasonCode = classification.code;
    cn.reasonLabel = reasonMeta.label;
    candidate.matchStatus = cn.matchStatus;
    candidate.reasonCode = classification.code;
    candidate.reasonLabel = reasonMeta.label;

    if (classification.code === 'MATCHED') {
      matchedCount += 1;
    } else {
      if (classification.code === 'ROUNDING_DIFF') matchedCount += 1;
      if (isTiming) {
        matchedCount += 1;
        timingCount += 1;
      }
      const exId = `${mode}-VAR-${cn.normalizedDocNo}-${cn.gstin || 'URP'}`;
      const docType: ExceptionRecord['docType'] =
        mode === 'CDNRA'
          ? 'CN Amendment (CDNRA)'
          : mode === 'CDNURA'
            ? 'CN Amendment (CDNURA)'
            : baseMode === 'CDNUR'
              ? 'Credit Note (CDNUR)'
              : 'Credit Note (CDNR)';
      exceptions.push({
        id: exId,
        docType,
        key: `${cn.normalizedDocNo}||${cn.gstin || 'URP'}`,
        docNo: cn.rawDocNo,
        gstin: cn.gstin || (cn.supplyCategory === 'EXP' ? 'Export (CDNUR)' : 'Unregistered (CDNUR)'),
        partyName: cn.partyName,
        booksMonth: cn.returnMonth,
        gstrMonth: candidate.returnMonth,
        booksDate: cn.docDate,
        gstrDate: candidate.docDate,
        books: booksNetImpact,
        gstr1: gstrNetImpact,
        diff: diffTaxAmounts(booksNetImpact, gstrNetImpact),
        reasonCode: classification.code,
        reasonLabel: reasonMeta.label,
        reasonDetail: `${classification.detail}${crossTableNote}`,
        severity: reasonMeta.severity,
        sourceLinkSheet: candidate.sourceSheet,
        caRemark: existingRemarks[exId] ?? '',
      });
    }
  };

  // 5a. Match Registered Books Credit Notes -> Effective CDNR (+ CDNRA)
  for (const cn of booksB2BCN) {
    const exactKey = `${cn.normalizedDocNo}||${cn.gstin}`;
    let candidate = (cdnrByExact.get(exactKey) ?? []).find((c) => !usedCdnrIds.has(c.primaryDoc.id));
    if (!candidate) {
      candidate = (cdnrByNoOnly.get(cn.normalizedDocNo) ?? []).find((c) => !usedCdnrIds.has(c.primaryDoc.id));
    }
    if (candidate) {
      usedCdnrIds.add(candidate.primaryDoc.id);
      recordMatchedCn(cn, candidate, 'CDNR');
      continue;
    }

    const cdnurFallback = (cdnurByNo.get(cn.normalizedDocNo) ?? []).find((c) => !usedCdnurIds.has(c.primaryDoc.id));
    if (cdnurFallback) {
      usedCdnurIds.add(cdnurFallback.primaryDoc.id);
      recordMatchedCn(cn, cdnurFallback, 'CDNUR', ' (Note: Filed under CDNUR/CDNURA instead of CDNR)');
      continue;
    }

    const booksAmt = toTaxAmounts(cn);
    const reasonMeta = REASON_METADATA.CN_UNREPORTED;
    cn.matchStatus = 'Unmatched';
    cn.reasonCode = 'CN_UNREPORTED';
    cn.reasonLabel = reasonMeta.label;
    const exId = `CN-MISS-${cn.normalizedDocNo}-${cn.gstin}`;
    unfiledCnExceptionMap.set(cn.id, { cn, exId });
    exceptions.push({
      id: exId,
      docType: 'Credit Note (CDNR)',
      key: exactKey,
      docNo: cn.rawDocNo,
      gstin: cn.gstin,
      partyName: cn.partyName,
      booksMonth: cn.returnMonth,
      gstrMonth: 'Not Filed',
      booksDate: cn.docDate,
      gstrDate: '',
      books: negateTaxAmounts(booksAmt),
      gstr1: emptyTaxAmounts(),
      diff: negateTaxAmounts(booksAmt),
      reasonCode: 'CN_UNREPORTED',
      reasonLabel: reasonMeta.label,
      reasonDetail: `Zoho Credit Note (${cn.returnMonth}) reduces Books liability by ₹${booksAmt.totalTax.toFixed(2)}, but is not reported in GSTR-1 CDNR/CDNRA.${booksAmt.totalTax === 0 ? ' (Zero-GST Commercial CN — verify Sec 15(3) applicability)' : ''}`,
      severity: reasonMeta.severity,
      sourceLinkSheet: 'Books_Credit_Notes',
      caRemark: existingRemarks[exId] ?? '',
    });
  }

  // 5b. Match Unregistered & Export Books Credit Notes -> Effective CDNUR (+ CDNURA)
  const matchedCdnurBooksCNs: NormalizedBooksDoc[] = [];
  const unmatchedB2cCNsForB2cCheck: NormalizedBooksDoc[] = [];
  const unreportedCdnurBooksCNs: NormalizedBooksDoc[] = [];

  for (const cn of booksUnregAndExpCN) {
    let candidate = (cdnurByNo.get(cn.normalizedDocNo) ?? []).find((c) => !usedCdnurIds.has(c.primaryDoc.id));
    if (candidate) {
      usedCdnurIds.add(candidate.primaryDoc.id);
      matchedCdnurBooksCNs.push(cn);
      recordMatchedCn(cn, candidate, 'CDNUR');
      continue;
    }

    const cdnrFallback = (cdnrByNoOnly.get(cn.normalizedDocNo) ?? []).find((c) => !usedCdnrIds.has(c.primaryDoc.id));
    if (cdnrFallback) {
      usedCdnrIds.add(cdnrFallback.primaryDoc.id);
      matchedCdnurBooksCNs.push(cn);
      recordMatchedCn(cn, cdnrFallback, 'CDNR', ' (Note: Filed under CDNR/CDNRA instead of CDNUR)');
      continue;
    }

    if (cn.supplyCategory === 'EXP') {
      unreportedCdnurBooksCNs.push(cn);
    } else {
      unmatchedB2cCNsForB2cCheck.push(cn);
    }
  }

  for (const cn of unreportedCdnurBooksCNs) {
    const booksAmt = toTaxAmounts(cn);
    const reasonMeta = REASON_METADATA.CDNUR_UNREPORTED;
    cn.matchStatus = 'Unmatched';
    cn.reasonCode = 'CDNUR_UNREPORTED';
    cn.reasonLabel = reasonMeta.label;
    const exId = `CDNUR-MISS-${cn.normalizedDocNo}`;
    unfiledCnExceptionMap.set(cn.id, { cn, exId });
    exceptions.push({
      id: exId,
      docType: 'Credit Note (CDNUR)',
      key: `CDNUR||${cn.normalizedDocNo}`,
      docNo: cn.rawDocNo,
      gstin: cn.supplyCategory === 'EXP' ? 'Export (CDNUR)' : 'Unregistered (CDNUR)',
      partyName: cn.partyName,
      booksMonth: cn.returnMonth,
      gstrMonth: 'Not Filed',
      booksDate: cn.docDate,
      gstrDate: '',
      books: negateTaxAmounts(booksAmt),
      gstr1: emptyTaxAmounts(),
      diff: negateTaxAmounts(booksAmt),
      reasonCode: 'CDNUR_UNREPORTED',
      reasonLabel: reasonMeta.label,
      reasonDetail: `Unregistered / Export Credit Note (${cn.returnMonth}) in Zoho Books is not reported in GSTR-1 CDNUR/CDNURA.`,
      severity: reasonMeta.severity,
      sourceLinkSheet: 'Books_Credit_Notes',
      caRemark: existingRemarks[exId] ?? '',
    });
  }

  // 5c. Commercial / Self-Nullifying Invoice + Credit Note Offset Pass:
  // If a Books Invoice is NOT filed in GSTR-1 AND its associated Credit Note(s) (via Associated / Original Invoice column)
  // are ALSO NOT filed in GSTR-1, they nullify each other in Books (Net Impact Nil when amounts match!).
  if (unfiledInvExceptionMap.size > 0) {
    const unfiledInvsByNormNo = new Map<string, Array<{ inv: NormalizedBooksDoc; exId: string }>>();
    for (const entry of unfiledInvExceptionMap.values()) {
      const key = entry.inv.normalizedDocNo;
      unfiledInvsByNormNo.set(key, [...(unfiledInvsByNormNo.get(key) ?? []), entry]);
    }

    // Build candidate list of all unfiled CNs (registered, export, plus any B2C CN that explicitly references an unfiled B2B/EXP invoice)
    const candidateUnfiledCns: Array<{ cn: NormalizedBooksDoc; exId: string | null }> = [
      ...Array.from(unfiledCnExceptionMap.values()),
      ...unmatchedB2cCNsForB2cCheck
        .filter((cn) => Boolean(cn.originalInvNo && cn.originalInvNo.trim()))
        .map((cn) => ({ cn, exId: null })),
    ];

    const linkedCnsByInvId = new Map<string, Array<{ cn: NormalizedBooksDoc; exId: string | null }>>();
    const claimedCnIds = new Set<string>();
    const claimedInvIds = new Set<string>();

    for (const cnEntry of candidateUnfiledCns) {
      const rawAssoc = cnEntry.cn.originalInvNo?.trim();
      if (!rawAssoc) continue;
      const assocRefs = rawAssoc
        .split(/[,;|\n]+/)
        .map((s) => normalizeInvoiceNo(s))
        .filter(Boolean);

      for (const refNo of assocRefs) {
        const invMatches = unfiledInvsByNormNo.get(refNo);
        if (!invMatches || invMatches.length === 0) continue;
        // Prefer exact GSTIN match if available
        const invMatch =
          invMatches.find((m) => m.inv.gstin && m.inv.gstin === cnEntry.cn.gstin) ?? invMatches[0];
        if (!invMatch) continue;

        linkedCnsByInvId.set(invMatch.inv.id, [...(linkedCnsByInvId.get(invMatch.inv.id) ?? []), cnEntry]);
        claimedCnIds.add(cnEntry.cn.id);
        claimedInvIds.add(invMatch.inv.id);
        break;
      }
    }

    if (linkedCnsByInvId.size > 0) {
      const exIdsToRemove = new Set<string>();
      const nullifiedB2cCnIds = new Set<string>();

      for (const [invId, cnEntries] of linkedCnsByInvId.entries()) {
        const invEntry = unfiledInvExceptionMap.get(invId);
        if (!invEntry) continue;
        const { inv, exId: invExId } = invEntry;
        exIdsToRemove.add(invExId);
        for (const ce of cnEntries) {
          if (ce.exId) exIdsToRemove.add(ce.exId);
          else nullifiedB2cCnIds.add(ce.cn.id);
        }

        const invAmt = toTaxAmounts(inv);
        const cnTotalAmt = cnEntries.reduce((acc, ce) => addTaxAmounts(acc, ce.cn, 1), emptyTaxAmounts());
        const netResidual = diffTaxAmounts(invAmt, cnTotalAmt);

        const isFullyNullified =
          Math.abs(netResidual.taxable) <= tolerance &&
          Math.abs(netResidual.igst) <= tolerance &&
          Math.abs(netResidual.cgst) <= tolerance &&
          Math.abs(netResidual.sgst) <= tolerance &&
          Math.abs(netResidual.cess) <= tolerance;

        const reasonCode: ReasonCode = isFullyNullified ? 'COMMERCIAL_CN_NULLIFIED' : 'COMMERCIAL_CN_PARTIAL_DIFF';
        const reasonMeta = REASON_METADATA[reasonCode];
        const cnNosLabel = cnEntries.map((ce) => ce.cn.rawDocNo).join(', ');
        const relatedMonths = Array.from(
          new Set([inv.returnMonth, ...cnEntries.map((ce) => ce.cn.returnMonth)].filter((m) => m && m !== 'Unknown')),
        );

        inv.matchStatus = isFullyNullified ? 'Nullified by Unfiled CN' : 'Partially Nullified by CN';
        inv.reasonCode = reasonCode;
        inv.reasonLabel = isFullyNullified
          ? `Nullified by Unfiled CN (${cnNosLabel})`
          : `Partially Nullified by CN (${cnNosLabel})`;

        for (const ce of cnEntries) {
          ce.cn.matchStatus = isFullyNullified ? 'Nullified with Unfiled Inv' : 'Partially Nullifies Inv';
          ce.cn.reasonCode = reasonCode;
          ce.cn.reasonLabel = isFullyNullified
            ? `Commercial / Nullifying CN (${inv.rawDocNo})`
            : `Partial Commercial CN (${inv.rawDocNo})`;
        }

        if (isFullyNullified) {
          matchedCount += 1 + cnEntries.length;
          nullifiedPairCount += 1;
        }

        const exId = `COMM-NULL-${inv.normalizedDocNo}-${cnEntries.map((ce) => ce.cn.normalizedDocNo).join('_')}`;
        const cnMonthsLabel = Array.from(new Set(cnEntries.map((ce) => ce.cn.returnMonth))).join(', ');
        exceptions.push({
          id: exId,
          docType: 'Invoice & CN (Nullified)',
          key: `${inv.normalizedDocNo}||${inv.gstin || 'URP'}`,
          docNo: `${inv.rawDocNo} ↔ ${cnNosLabel}`,
          gstin: inv.gstin || cnEntries[0].cn.gstin || (inv.supplyCategory === 'EXP' ? 'Export (Overseas)' : 'URP'),
          partyName: inv.partyName,
          booksMonth: relatedMonths.join(' / ') || inv.returnMonth,
          relatedMonths,
          gstrMonth: 'Not Filed (Nullified)',
          booksDate: inv.docDate,
          gstrDate: '',
          books: netResidual,
          gstr1: emptyTaxAmounts(),
          diff: netResidual,
          reasonCode,
          reasonLabel: reasonMeta.label,
          reasonDetail: isFullyNullified
            ? `Unfiled Books Invoice ${inv.rawDocNo} (${inv.returnMonth}, Taxable ₹${invAmt.taxable.toFixed(2)}, Tax ₹${invAmt.totalTax.toFixed(2)}) and associated unfiled Credit Note ${cnNosLabel} (${cnMonthsLabel}, Taxable ₹${cnTotalAmt.taxable.toFixed(2)}, Tax ₹${cnTotalAmt.totalTax.toFixed(2)}) nullify each other in Books. Net annual impact is Nil.`
            : `Unfiled Books Invoice ${inv.rawDocNo} (${inv.returnMonth}, Taxable ₹${invAmt.taxable.toFixed(2)}, Tax ₹${invAmt.totalTax.toFixed(2)}) is partially offset by associated unfiled Credit Note ${cnNosLabel} (${cnMonthsLabel}, Taxable ₹${cnTotalAmt.taxable.toFixed(2)}, Tax ₹${cnTotalAmt.totalTax.toFixed(2)}). Residual unreported balance: Taxable ₹${netResidual.taxable.toFixed(2)}, Tax ₹${netResidual.totalTax.toFixed(2)}.`,
          severity: reasonMeta.severity,
          sourceLinkSheet: 'Books_Credit_Notes',
          caRemark: existingRemarks[exId] ?? '',
        });
      }

      // Remove superseded individual unfiled Invoice / CN error records
      if (exIdsToRemove.size > 0) {
        for (let i = exceptions.length - 1; i >= 0; i--) {
          if (exIdsToRemove.has(exceptions[i].id)) {
            exceptions.splice(i, 1);
          }
        }
      }
      // Remove any B2C CN that was matched to an unfiled invoice so it isn't double-counted in B2CS netting
      if (nullifiedB2cCnIds.size > 0) {
        for (let i = unmatchedB2cCNsForB2cCheck.length - 1; i >= 0; i--) {
          if (nullifiedB2cCnIds.has(unmatchedB2cCNsForB2cCheck[i].id)) {
            unmatchedB2cCNsForB2cCheck.splice(i, 1);
          }
        }
      }
    }
  }

  // Remaining unmatched GSTR-1 CDNR / CDNRA -> Previous FY or Excess in GSTR-1
  for (const item of effectiveGstrCDNRList) {
    if (usedCdnrIds.has(item.primaryDoc.id)) continue;
    const cdnr = item.primaryDoc;
    const fyCheck = getOutOfFyInfo(cdnr);
    const reasonCode: ReasonCode = fyCheck.isOutsideFy ? 'PRIOR_FY_IN_GSTR1' : 'CN_EXCESS_IN_GSTR1';
    const reasonMeta = REASON_METADATA[reasonCode];
    if (fyCheck.isOutsideFy) priorFyCount += 1;

    cdnr.matchStatus = fyCheck.isOutsideFy
      ? fyCheck.relation === 'PRIOR_FY'
        ? 'Previous FY Note'
        : 'Outside Selected FY'
      : 'Unmatched';
    cdnr.reasonCode = reasonCode;
    cdnr.reasonLabel = reasonMeta.label;
    const gstrSign = cdnr.noteType === 'D' ? 1 : -1;
    const gstrNetImpact = gstrSign === -1 ? negateTaxAmounts(toTaxAmounts(cdnr)) : toTaxAmounts(cdnr);
    const exId = `${fyCheck.isOutsideFy ? 'CDNR-PFY' : 'CDNR-EXC'}-${cdnr.normalizedDocNo}-${cdnr.gstin}`;
    exceptions.push({
      id: exId,
      docType: item.isAmended ? 'CN Amendment (CDNRA)' : 'Credit Note (CDNR)',
      key: `${cdnr.normalizedDocNo}||${cdnr.gstin}`,
      docNo: cdnr.rawDocNo,
      gstin: cdnr.gstin,
      partyName: cdnr.partyName,
      booksMonth: fyCheck.isOutsideFy ? (fyCheck.relation === 'PRIOR_FY' ? 'Previous FY' : 'Outside FY') : 'Not in Books',
      gstrMonth: cdnr.returnMonth,
      booksDate: '',
      gstrDate: fyCheck.refDate || cdnr.docDate,
      books: emptyTaxAmounts(),
      gstr1: gstrNetImpact,
      diff: diffTaxAmounts(emptyTaxAmounts(), gstrNetImpact),
      reasonCode,
      reasonLabel: reasonMeta.label,
      reasonDetail: fyCheck.isOutsideFy
        ? `GSTR-1 ${cdnr.section} (${cdnr.noteType === 'D' ? 'Debit Note' : 'Credit Note'}) dated ${formatDateIN(fyCheck.refDate)} falls ${fyCheck.relation === 'PRIOR_FY' ? 'prior to' : 'after'} selected ${meta.financialYear} (reported in ${cdnr.returnMonth}). Cannot be found in current-year Books.`
        : `GSTR-1 ${cdnr.section} (${cdnr.noteType === 'D' ? 'Debit Note' : 'Credit Note'}) reported in ${cdnr.returnMonth} is not present in Zoho Credit Notes dump.`,
      severity: reasonMeta.severity,
      sourceLinkSheet: cdnr.sourceSheet,
      caRemark: existingRemarks[exId] ?? '',
    });
  }

  // Remaining unmatched GSTR-1 CDNUR / CDNURA -> Previous FY or Excess in GSTR-1
  for (const item of effectiveGstrCDNURList) {
    if (usedCdnurIds.has(item.primaryDoc.id)) continue;
    const cdnur = item.primaryDoc;
    const fyCheck = getOutOfFyInfo(cdnur);
    const reasonCode: ReasonCode = fyCheck.isOutsideFy ? 'PRIOR_FY_IN_GSTR1' : 'CDNUR_EXCESS_IN_GSTR1';
    const reasonMeta = REASON_METADATA[reasonCode];
    if (fyCheck.isOutsideFy) priorFyCount += 1;

    cdnur.matchStatus = fyCheck.isOutsideFy
      ? fyCheck.relation === 'PRIOR_FY'
        ? 'Previous FY Note'
        : 'Outside Selected FY'
      : 'Unmatched';
    cdnur.reasonCode = reasonCode;
    cdnur.reasonLabel = reasonMeta.label;
    const gstrSign = cdnur.noteType === 'D' ? 1 : -1;
    const gstrNetImpact = gstrSign === -1 ? negateTaxAmounts(toTaxAmounts(cdnur)) : toTaxAmounts(cdnur);
    const exId = `${fyCheck.isOutsideFy ? 'CDNUR-PFY' : 'CDNUR-EXC'}-${cdnur.normalizedDocNo}`;
    exceptions.push({
      id: exId,
      docType: item.isAmended ? 'CN Amendment (CDNURA)' : 'Credit Note (CDNUR)',
      key: `CDNUR||${cdnur.normalizedDocNo}`,
      docNo: cdnur.rawDocNo,
      gstin: 'Unregistered / Export (CDNUR)',
      partyName: cdnur.partyName,
      booksMonth: fyCheck.isOutsideFy ? (fyCheck.relation === 'PRIOR_FY' ? 'Previous FY' : 'Outside FY') : 'Not in Books',
      gstrMonth: cdnur.returnMonth,
      booksDate: '',
      gstrDate: fyCheck.refDate || cdnur.docDate,
      books: emptyTaxAmounts(),
      gstr1: gstrNetImpact,
      diff: diffTaxAmounts(emptyTaxAmounts(), gstrNetImpact),
      reasonCode,
      reasonLabel: reasonMeta.label,
      reasonDetail: fyCheck.isOutsideFy
        ? `GSTR-1 ${cdnur.section} (${cdnur.noteType === 'D' ? 'Debit Note' : 'Credit Note'}) dated ${formatDateIN(fyCheck.refDate)} falls ${fyCheck.relation === 'PRIOR_FY' ? 'prior to' : 'after'} selected ${meta.financialYear} (reported in ${cdnur.returnMonth}). Cannot be found in current-year Books.`
        : `GSTR-1 ${cdnur.section} (${cdnur.noteType === 'D' ? 'Debit Note' : 'Credit Note'}) reported in ${cdnur.returnMonth} is not present in Zoho Credit Notes dump.`,
      severity: reasonMeta.severity,
      sourceLinkSheet: cdnur.sourceSheet,
      caRemark: existingRemarks[exId] ?? '',
    });
  }

  // 6. Month-wise B2C Reconciliation
  const b2csNettedCNs: NormalizedBooksDoc[] = [];
  const b2cMonths = new Set<string>();
  for (const b of booksB2C) b2cMonths.add(b.monthKey);
  for (const c of unmatchedB2cCNsForB2cCheck) b2cMonths.add(c.monthKey);
  for (const g of gstrB2C) b2cMonths.add(g.monthKey);

  for (const mk of Array.from(b2cMonths).sort()) {
    const label = getMonthLabelFromKey(mk);
    let bGrossInv = emptyTaxAmounts();
    for (const b of booksB2C.filter((x) => x.monthKey === mk)) bGrossInv = addTaxAmounts(bGrossInv, b, 1);

    const monthB2cCNs = unmatchedB2cCNsForB2cCheck.filter((x) => x.monthKey === mk);
    let bNetWithCN = { ...bGrossInv };
    for (const c of monthB2cCNs) bNetWithCN = addTaxAmounts(bNetWithCN, c, -1);

    let gAmt = emptyTaxAmounts();
    for (const g of gstrB2C.filter((x) => x.monthKey === mk)) gAmt = addTaxAmounts(gAmt, g, 1);

    const gapGross = Math.abs(bGrossInv.taxable - gAmt.taxable) + Math.abs(bGrossInv.totalTax - gAmt.totalTax);
    const gapNet = Math.abs(bNetWithCN.taxable - gAmt.taxable) + Math.abs(bNetWithCN.totalTax - gAmt.totalTax);

    let effectiveBooksB2C = bNetWithCN;
    if (monthB2cCNs.length > 0 && gapGross <= tolerance && gapNet > tolerance) {
      effectiveBooksB2C = bGrossInv;
      for (const cn of monthB2cCNs) {
        unreportedCdnurBooksCNs.push(cn);
        const booksAmt = toTaxAmounts(cn);
        const reasonMeta = REASON_METADATA.CDNUR_UNREPORTED;
        cn.matchStatus = 'Unmatched';
        cn.reasonCode = 'CDNUR_UNREPORTED';
        cn.reasonLabel = reasonMeta.label;
        const exId = `CDNUR-MISS-${cn.normalizedDocNo}`;
        exceptions.push({
          id: exId,
          docType: 'Credit Note (CDNUR)',
          key: `CDNUR||${cn.normalizedDocNo}`,
          docNo: cn.rawDocNo,
          gstin: 'Unregistered (CDNUR)',
          partyName: cn.partyName,
          booksMonth: cn.returnMonth,
          gstrMonth: 'Not Filed',
          booksDate: cn.docDate,
          gstrDate: '',
          books: negateTaxAmounts(booksAmt),
          gstr1: emptyTaxAmounts(),
          diff: negateTaxAmounts(booksAmt),
          reasonCode: 'CDNUR_UNREPORTED',
          reasonLabel: reasonMeta.label,
          reasonDetail: `Unregistered Credit Note (${cn.returnMonth}) neither netted in GSTR-1 B2CS nor reported in CDNUR.`,
          severity: reasonMeta.severity,
          sourceLinkSheet: 'Books_Credit_Notes',
          caRemark: existingRemarks[exId] ?? '',
        });
      }
    } else {
      for (const cn of monthB2cCNs) b2csNettedCNs.push(cn);
    }

    const dAmt = diffTaxAmounts(effectiveBooksB2C, gAmt);
    const hasDiff =
      Math.abs(dAmt.taxable) > tolerance ||
      Math.abs(dAmt.igst) > tolerance ||
      Math.abs(dAmt.cgst) > tolerance ||
      Math.abs(dAmt.sgst) > tolerance ||
      Math.abs(dAmt.cess) > tolerance;

    const status = hasDiff ? 'B2C Variance' : 'Reconciled (B2C Summary)';
    for (const b of booksB2C.filter((x) => x.monthKey === mk)) {
      b.matchStatus = status;
      b.reasonCode = hasDiff ? 'B2C_AGGREGATE_DIFF' : 'MATCHED';
      b.reasonLabel = hasDiff ? REASON_METADATA.B2C_AGGREGATE_DIFF.label : 'Matched';
    }
    for (const c of b2csNettedCNs.filter((x) => x.monthKey === mk)) {
      c.matchStatus = hasDiff ? 'B2C Variance' : 'Reconciled (Netted in B2CS)';
      c.reasonCode = hasDiff ? 'B2C_AGGREGATE_DIFF' : 'MATCHED';
      c.reasonLabel = hasDiff ? REASON_METADATA.B2C_AGGREGATE_DIFF.label : 'Matched (Netted in B2CS)';
    }
    for (const g of gstrB2C.filter((x) => x.monthKey === mk)) {
      g.matchStatus = status;
      g.reasonCode = hasDiff ? 'B2C_AGGREGATE_DIFF' : 'MATCHED';
      g.reasonLabel = hasDiff ? REASON_METADATA.B2C_AGGREGATE_DIFF.label : 'Matched';
    }

    if (hasDiff) {
      const exId = `B2C-DIFF-${mk}`;
      exceptions.push({
        id: exId,
        docType: 'Invoice (B2C)',
        key: `B2C||${mk}`,
        docNo: `B2C Summary (${label})`,
        gstin: 'Unregistered (B2C)',
        partyName: `Consolidated B2C Supplies — ${label}`,
        booksMonth: label,
        gstrMonth: label,
        booksDate: '',
        gstrDate: '',
        books: effectiveBooksB2C,
        gstr1: gAmt,
        diff: dAmt,
        reasonCode: 'B2C_AGGREGATE_DIFF',
        reasonLabel: REASON_METADATA.B2C_AGGREGATE_DIFF.label,
        reasonDetail: `Monthly B2C aggregate variance in ${label}: Taxable Δ ₹${dAmt.taxable.toFixed(2)}, Total Tax Δ ₹${dAmt.totalTax.toFixed(2)}.`,
        severity: 'error',
        sourceLinkSheet: 'GSTR1_B2C',
        caRemark: existingRemarks[exId] ?? '',
      });
    } else if (effectiveBooksB2C.taxable > 0 || gAmt.taxable > 0) {
      matchedCount += booksB2C.filter((x) => x.monthKey === mk).length || 1;
      const nonZero = dAmt.taxable !== 0 || dAmt.totalTax !== 0;
      if (nonZero) {
        const exId = `B2C-RND-${mk}`;
        exceptions.push({
          id: exId,
          docType: 'Invoice (B2C)',
          key: `B2C||${mk}`,
          docNo: `B2C Summary (${label})`,
          gstin: 'Unregistered (B2C)',
          partyName: `Consolidated B2C Supplies — ${label}`,
          booksMonth: label,
          gstrMonth: label,
          booksDate: '',
          gstrDate: '',
          books: effectiveBooksB2C,
          gstr1: gAmt,
          diff: dAmt,
          reasonCode: 'ROUNDING_DIFF',
          reasonLabel: REASON_METADATA.ROUNDING_DIFF.label,
          reasonDetail: `B2C monthly summary within ±₹${tolerance.toFixed(2)} rounding tolerance.`,
          severity: 'ok',
          sourceLinkSheet: 'GSTR1_B2C',
          caRemark: existingRemarks[exId] ?? '',
        });
      }
    }
  }

  // 7. Build Month-wise Schedule (includes B2B, B2C, EXP, B2BA, CDNR, CDNRA, CDNUR, CDNURA!)
  const fyMonths = getFinancialYearMonths(meta.financialYear);
  const allMonthKeys = new Set<string>(fyMonths.map((m) => m.monthKey));
  for (const d of booksInvoices) if (d.monthKey !== 'Unknown') allMonthKeys.add(d.monthKey);
  for (const d of booksCreditNotes) if (d.monthKey !== 'Unknown') allMonthKeys.add(d.monthKey);
  for (const d of gstrB2B) if (d.monthKey !== 'Unknown') allMonthKeys.add(d.monthKey);
  for (const d of gstrB2C) if (d.monthKey !== 'Unknown') allMonthKeys.add(d.monthKey);
  for (const d of gstrB2BA) if (d.monthKey !== 'Unknown') allMonthKeys.add(d.monthKey);
  for (const d of gstrEXP) if (d.monthKey !== 'Unknown') allMonthKeys.add(d.monthKey);
  for (const d of gstrCDNR) if (d.monthKey !== 'Unknown') allMonthKeys.add(d.monthKey);
  for (const d of gstrCDNRA) if (d.monthKey !== 'Unknown') allMonthKeys.add(d.monthKey);
  for (const d of gstrCDNUR) if (d.monthKey !== 'Unknown') allMonthKeys.add(d.monthKey);
  for (const d of gstrCDNURA) if (d.monthKey !== 'Unknown') allMonthKeys.add(d.monthKey);

  const sortedMonthKeys = Array.from(allMonthKeys).sort();

  const monthlySchedule: MonthlyReconciliationRow[] = sortedMonthKeys.map((monthKey) => {
    const returnMonth = getMonthLabelFromKey(monthKey);
    let books = emptyTaxAmounts();
    for (const inv of booksInvoices) if (inv.monthKey === monthKey) books = addTaxAmounts(books, inv, 1);
    for (const cn of booksCreditNotes) if (cn.monthKey === monthKey) books = addTaxAmounts(books, cn, -1);

    let gstr1 = emptyTaxAmounts();
    for (const b of gstrB2B) if (b.monthKey === monthKey) gstr1 = addTaxAmounts(gstr1, b, 1);
    for (const c of gstrB2C) if (c.monthKey === monthKey) gstr1 = addTaxAmounts(gstr1, c, 1);
    for (const e of gstrEXP) if (e.monthKey === monthKey) gstr1 = addTaxAmounts(gstr1, e, 1);
    for (const a of [...gstrB2BA, ...gstrCDNRA, ...gstrCDNURA]) {
      if (a.monthKey === monthKey) {
        gstr1 = addTaxAmounts(
          gstr1,
          {
            taxable: a.netTaxableImpact ?? 0,
            igst: a.netIgstImpact ?? 0,
            cgst: a.netCgstImpact ?? 0,
            sgst: a.netSgstImpact ?? 0,
            cess: a.netCessImpact ?? 0,
          },
          1,
        );
      }
    }
    for (const cn of gstrCDNR) {
      if (cn.monthKey === monthKey) gstr1 = addTaxAmounts(gstr1, cn, cn.noteType === 'D' ? 1 : -1);
    }
    for (const cn of gstrCDNUR) {
      if (cn.monthKey === monthKey) gstr1 = addTaxAmounts(gstr1, cn, cn.noteType === 'D' ? 1 : -1);
    }

    const diff = diffTaxAmounts(books, gstr1);
    const monthExceptions = exceptions.filter(
      (e) =>
        (e.booksMonth === returnMonth ||
          e.gstrMonth === returnMonth ||
          Boolean(e.relatedMonths?.includes(returnMonth))) &&
        e.reasonCode !== 'ROUNDING_DIFF',
    );
    const uniqueReasons = Array.from(new Set(monthExceptions.map((e) => e.reasonLabel)));

    return {
      monthKey,
      returnMonth,
      books,
      gstr1,
      diff,
      exceptionCount: monthExceptions.length,
      primaryReasons:
        uniqueReasons.length > 0
          ? uniqueReasons.slice(0, 2).join('; ') + (uniqueReasons.length > 2 ? ` (+${uniqueReasons.length - 2} more)` : '')
          : Math.abs(diff.taxable) <= tolerance && Math.abs(diff.totalTax) <= tolerance
            ? 'Reconciled'
            : 'Rounding / Unclassified',
    };
  });

  // 8. Grand Totals
  const booksTotals = monthlySchedule.reduce((acc, m) => addTaxAmounts(acc, m.books, 1), emptyTaxAmounts());
  const gstr1Totals = monthlySchedule.reduce((acc, m) => addTaxAmounts(acc, m.gstr1, 1), emptyTaxAmounts());
  const netDiff = diffTaxAmounts(booksTotals, gstr1Totals);

  // 9. Category-wise Breakdown
  const sumNetImpact = (list: NormalizedGstrDoc[]) =>
    list.reduce(
      (acc, a) =>
        addTaxAmounts(
          acc,
          {
            taxable: a.netTaxableImpact ?? 0,
            igst: a.netIgstImpact ?? 0,
            cgst: a.netCgstImpact ?? 0,
            sgst: a.netSgstImpact ?? 0,
            cess: a.netCessImpact ?? 0,
          },
          1,
        ),
      emptyTaxAmounts(),
    );

  const b2bBooksSum = booksB2B.reduce((acc, d) => addTaxAmounts(acc, d, 1), emptyTaxAmounts());
  const b2bGstrSum = gstrB2B.reduce((acc, d) => addTaxAmounts(acc, d, 1), emptyTaxAmounts());

  const expBooksSum = booksEXP.reduce((acc, d) => addTaxAmounts(acc, d, 1), emptyTaxAmounts());
  const expGstrSum = gstrEXP.reduce((acc, d) => addTaxAmounts(acc, d, 1), emptyTaxAmounts());

  const b2cBooksSum = b2csNettedCNs.reduce(
    (acc, d) => addTaxAmounts(acc, d, -1),
    booksB2C.reduce((acc, d) => addTaxAmounts(acc, d, 1), emptyTaxAmounts()),
  );
  const b2cGstrSum = gstrB2C.reduce((acc, d) => addTaxAmounts(acc, d, 1), emptyTaxAmounts());

  const b2baGstrNetSum = sumNetImpact(gstrB2BA);
  const cdnraGstrNetSum = sumNetImpact(gstrCDNRA);
  const cdnuraGstrNetSum = sumNetImpact(gstrCDNURA);

  const cnRegBooksSum = booksB2BCN.reduce((acc, d) => addTaxAmounts(acc, d, -1), emptyTaxAmounts());
  const cnRegGstrSum = gstrCDNR.reduce((acc, d) => addTaxAmounts(acc, d, d.noteType === 'D' ? 1 : -1), emptyTaxAmounts());

  const cdnurBooksList = [...matchedCdnurBooksCNs, ...unreportedCdnurBooksCNs];
  const cnUnregBooksSum = cdnurBooksList.reduce((acc, d) => addTaxAmounts(acc, d, -1), emptyTaxAmounts());
  const cnUnregGstrSum = gstrCDNUR.reduce((acc, d) => addTaxAmounts(acc, d, d.noteType === 'D' ? 1 : -1), emptyTaxAmounts());

  const categoryBreakdown: SummaryCategoryRow[] = [
    {
      category: 'B2B Outward Supplies',
      description: 'Registered taxable invoices (Books B2B vs GSTR-1 B2B)',
      books: b2bBooksSum,
      gstr1: b2bGstrSum,
      diff: diffTaxAmounts(b2bBooksSum, b2bGstrSum),
      sourceSheet: 'GSTR1_B2B',
      remarks: 'Includes invoices subsequently amended under B2BA (netted below)',
    },
    {
      category: 'B2B Amendments (B2BA Net)',
      description: 'Net differential impact of GSTR-1 B2BA revisions over original B2B',
      books: emptyTaxAmounts(),
      gstr1: b2baGstrNetSum,
      diff: diffTaxAmounts(emptyTaxAmounts(), b2baGstrNetSum),
      sourceSheet: 'GSTR1_B2BA',
      remarks: `${gstrB2BA.length} amendment record(s) netted against original B2B filings`,
    },
    {
      category: 'Export Supplies (EXP)',
      description: 'Zero-rated exports WPAY / WOPAY (Books Exports vs GSTR-1 EXP)',
      books: expBooksSum,
      gstr1: expGstrSum,
      diff: diffTaxAmounts(expBooksSum, expGstrSum),
      sourceSheet: 'GSTR1_EXP',
      remarks: 'Invoice-wise matching across WPAY (IGST) & WOPAY (LUT)',
    },
    {
      category: 'B2C Outward Supplies',
      description: 'Unregistered domestic supplies (Net of B2CS-netted CNs vs GSTR-1 B2C)',
      books: b2cBooksSum,
      gstr1: b2cGstrSum,
      diff: diffTaxAmounts(b2cBooksSum, b2cGstrSum),
      sourceSheet: 'GSTR1_B2C',
      remarks: 'Reconciled at monthly state/rate summary level',
    },
    {
      category: 'Credit / Debit Notes — Registered (CDNR)',
      description: 'Registered Credit Notes reducing output tax liability',
      books: cnRegBooksSum,
      gstr1: cnRegGstrSum,
      diff: diffTaxAmounts(cnRegBooksSum, cnRegGstrSum),
      sourceSheet: 'GSTR1_CDNR',
      remarks: 'Shown as negative; amendments netted in CDNRA row below',
    },
    {
      category: 'Credit Note Amendments — Registered (CDNRA Net)',
      description: 'Net differential impact of GSTR-1 CDNRA revisions over original CDNR',
      books: emptyTaxAmounts(),
      gstr1: cdnraGstrNetSum,
      diff: diffTaxAmounts(emptyTaxAmounts(), cdnraGstrNetSum),
      sourceSheet: 'GSTR1_CDNRA',
      remarks: `${gstrCDNRA.length} CDNR amendment(s) netted against original CDNR filings`,
    },
    {
      category: 'Credit / Debit Notes — Unregistered & Export (CDNUR)',
      description: 'Unregistered (B2CL) & Export Credit Notes vs GSTR-1 CDNUR',
      books: cnUnregBooksSum,
      gstr1: cnUnregGstrSum,
      diff: diffTaxAmounts(cnUnregBooksSum, cnUnregGstrSum),
      sourceSheet: 'GSTR1_CDNUR',
      remarks: 'Shown as negative; includes Export & B2CL Credit Notes',
    },
    {
      category: 'Credit Note Amendments — Unregistered (CDNURA Net)',
      description: 'Net differential impact of GSTR-1 CDNURA revisions over original CDNUR',
      books: emptyTaxAmounts(),
      gstr1: cdnuraGstrNetSum,
      diff: diffTaxAmounts(emptyTaxAmounts(), cdnuraGstrNetSum),
      sourceSheet: 'GSTR1_CDNURA',
      remarks: `${gstrCDNURA.length} CDNUR amendment(s) netted against original CDNUR filings`,
    },
  ];

  // 10. Variance Bridge
  const bridgeMap = new Map<ReasonCode, VarianceBridgeRow>();
  for (const ex of exceptions) {
    const existing = bridgeMap.get(ex.reasonCode) ?? {
      reasonCode: ex.reasonCode,
      reasonLabel: ex.reasonLabel,
      count: 0,
      taxableImpact: 0,
      igstImpact: 0,
      cgstImpact: 0,
      sgstImpact: 0,
      cessImpact: 0,
      totalTaxImpact: 0,
      recommendedAction: REASON_METADATA[ex.reasonCode].action,
    };
    existing.count += 1;
    existing.taxableImpact = round2(existing.taxableImpact + ex.diff.taxable);
    existing.igstImpact = round2(existing.igstImpact + ex.diff.igst);
    existing.cgstImpact = round2(existing.cgstImpact + ex.diff.cgst);
    existing.sgstImpact = round2(existing.sgstImpact + ex.diff.sgst);
    existing.cessImpact = round2(existing.cessImpact + ex.diff.cess);
    existing.totalTaxImpact = round2(existing.totalTaxImpact + ex.diff.totalTax);
    bridgeMap.set(ex.reasonCode, existing);
  }

  const varianceBridge = Array.from(bridgeMap.values()).sort(
    (a, b) => Math.abs(b.totalTaxImpact) + Math.abs(b.taxableImpact) - (Math.abs(a.totalTaxImpact) + Math.abs(a.taxableImpact)),
  );

  // 11. HSN Summary Cross-Check
  const allHsnCodes = new Set<string>();
  for (const code of hsnBooksMap.keys()) allHsnCodes.add(code);
  for (const row of gstrHSN) allHsnCodes.add(row.hsnCode);

  const gstrHsnByCode = new Map<string, NormalizedHsnRow>();
  for (const row of gstrHSN) gstrHsnByCode.set(row.hsnCode, row);

  const hsnComparison: HsnComparisonRow[] = Array.from(allHsnCodes)
    .sort()
    .map((hsnCode) => {
      const b = hsnBooksMap.get(hsnCode);
      const g = gstrHsnByCode.get(hsnCode);
      const booksTaxable = round2(b?.taxable ?? 0);
      const booksIgst = round2(b?.igst ?? 0);
      const booksCgst = round2(b?.cgst ?? 0);
      const booksSgst = round2(b?.sgst ?? 0);
      const booksCess = round2(b?.cess ?? 0);
      const booksTotalTax = round2(booksIgst + booksCgst + booksSgst + booksCess);

      const gstrTaxable = round2(g?.taxable ?? 0);
      const gstrIgst = round2(g?.igst ?? 0);
      const gstrCgst = round2(g?.cgst ?? 0);
      const gstrSgst = round2(g?.sgst ?? 0);
      const gstrCess = round2(g?.cess ?? 0);
      const gstrTotalTax = round2(gstrIgst + gstrCgst + gstrSgst + gstrCess);

      const diffTaxable = round2(booksTaxable - gstrTaxable);
      const diffTotalTax = round2(booksTotalTax - gstrTotalTax);

      let status: HsnComparisonRow['status'] = 'Matched';
      if (!g && (Math.abs(booksTaxable) > tolerance || Math.abs(booksTotalTax) > tolerance)) {
        status = 'Missing in GSTR-1 HSN';
      } else if (!b && (Math.abs(gstrTaxable) > tolerance || Math.abs(gstrTotalTax) > tolerance)) {
        status = 'Excess in GSTR-1 HSN';
      } else if (Math.abs(diffTaxable) > tolerance || Math.abs(diffTotalTax) > tolerance) {
        status = 'Variance';
      }

      return {
        hsnCode,
        description: g?.description || b?.description || 'HSN Summary Item',
        booksTaxable,
        booksIgst,
        booksCgst,
        booksSgst,
        booksCess,
        booksTotalTax,
        gstrTaxable,
        gstrIgst,
        gstrCgst,
        gstrSgst,
        gstrCess,
        gstrTotalTax,
        diffTaxable,
        diffTotalTax,
        status,
      };
    });

  const nonRoundingOrTimingExceptions = exceptions.filter(
    (e) =>
      e.reasonCode !== 'ROUNDING_DIFF' &&
      e.reasonCode !== 'TIMING_DIFF' &&
      e.reasonCode !== 'EXP_TIMING_DIFF' &&
      e.reasonCode !== 'CN_TIMING_MISMATCH' &&
      e.reasonCode !== 'CDNUR_TIMING_MISMATCH' &&
      e.reasonCode !== 'COMMERCIAL_CN_NULLIFIED',
  );
  const totalEvaluated = matchedCount + nonRoundingOrTimingExceptions.length;
  const reconciliationRate = totalEvaluated > 0 ? round2((matchedCount / totalEvaluated) * 100) : 100;

  return {
    generatedAt: new Date().toISOString(),
    meta,
    booksTotals,
    gstr1Totals,
    netDiff,
    categoryBreakdown,
    varianceBridge,
    monthlySchedule,
    exceptions,
    hsnComparison,
    booksInvoices,
    booksCreditNotes,
    gstrB2B,
    gstrB2C,
    gstrB2BA,
    gstrEXP,
    gstrCDNR,
    gstrCDNRA,
    gstrCDNUR,
    gstrCDNURA,
    gstrHSN,
    stats: {
      totalBooksInvoices: booksInvoices.length,
      totalBooksCN: booksCreditNotes.length,
      excludedVoidInvoices,
      excludedVoidCN,
      totalGstrB2B: gstrB2B.length,
      totalGstrB2C: gstrB2C.length,
      totalGstrB2BA: gstrB2BA.length,
      totalGstrEXP: gstrEXP.length,
      totalGstrCDNR: gstrCDNR.length,
      totalGstrCDNRA: gstrCDNRA.length,
      totalGstrCDNUR: gstrCDNUR.length,
      totalGstrCDNURA: gstrCDNURA.length,
      matchedCount,
      timingCount,
      nullifiedPairCount,
      priorFyCount,
      exceptionCount: nonRoundingOrTimingExceptions.length,
      reconciliationRate,
    },
  };
}
