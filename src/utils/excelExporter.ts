import ExcelJS from 'exceljs';
import type { ReconciliationResult } from '../types/gst';
import { formatDateIN, round2 } from './gstUtils';

const INR_FMT = '#,##,##0.00;(#,##,##0.00);"-"';
const INT_FMT = '#,##,##0';

const COLORS = {
  navy: 'FF0F172A',
  slateHeader: 'FF1E293B',
  subHeader: 'FFF1F5F9',
  booksBand: 'FFE0F2FE',
  gstrBand: 'FFECFDF5',
  diffBand: 'FFFEF2F2',
  totalRow: 'FFE2E8F0',
  border: 'FFCBD5E1',
  borderDark: 'FF64748B',
  white: 'FFFFFFFF',
  zebra: 'FFF8FAFC',
  textDark: 'FF0F172A',
  textMuted: 'FF475569',
  linkBlue: 'FF1D4ED8',
  errRed: 'FFB91C1C',
  warnAmber: 'FFB45309',
  okGreen: 'FF15803D',
};

function thinBorder(color = COLORS.border): Partial<ExcelJS.Borders> {
  return {
    top: { style: 'thin', color: { argb: color } },
    left: { style: 'thin', color: { argb: color } },
    bottom: { style: 'thin', color: { argb: color } },
    right: { style: 'thin', color: { argb: color } },
  };
}

function totalBorder(): Partial<ExcelJS.Borders> {
  return {
    top: { style: 'thin', color: { argb: COLORS.navy } },
    bottom: { style: 'double', color: { argb: COLORS.navy } },
    left: { style: 'thin', color: { argb: COLORS.border } },
    right: { style: 'thin', color: { argb: COLORS.border } },
  };
}

function setFormulaCell(
  ws: ExcelJS.Worksheet,
  address: string,
  formula: string,
  result: number,
  options?: { bold?: boolean; numFmt?: string; isDiff?: boolean; fill?: string },
) {
  const cell = ws.getCell(address);
  cell.value = { formula, result: round2(result) };
  cell.numFmt = options?.numFmt ?? INR_FMT;
  cell.alignment = { horizontal: 'right', vertical: 'middle' };
  const fontColor =
    options?.isDiff && Math.abs(result) > 0.01 ? COLORS.errRed : COLORS.textDark;
  cell.font = {
    name: 'Calibri',
    size: 10,
    bold: options?.bold ?? false,
    color: { argb: fontColor },
  };
  if (options?.fill) {
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: options.fill } };
  }
  cell.border = thinBorder();
  return cell;
}

function setHyperlinkCell(
  ws: ExcelJS.Worksheet,
  address: string,
  targetSheet: string,
  targetCell: string,
  label: string,
  align: 'left' | 'center' | 'right' = 'center',
) {
  const cell = ws.getCell(address);
  const safeSheet = targetSheet.includes(' ') ? `'${targetSheet}'` : targetSheet;
  cell.value = {
    formula: `HYPERLINK("#${safeSheet}!${targetCell}","${label.replace(/"/g, '""')}")`,
    result: label,
  };
  cell.font = {
    name: 'Calibri',
    size: 10,
    underline: true,
    color: { argb: COLORS.linkBlue },
  };
  cell.alignment = { horizontal: align, vertical: 'middle' };
  cell.border = thinBorder();
  return cell;
}

function addBackToSummaryBanner(ws: ExcelJS.Worksheet, title: string, subtitle: string, colCount: number) {
  ws.mergeCells(1, 2, 1, Math.max(colCount, 6));
  const linkCell = ws.getCell(1, 1);
  linkCell.value = { formula: `HYPERLINK("#Summary!A1","← Summary")`, result: '← Summary' };
  linkCell.font = { name: 'Calibri', size: 10, bold: true, underline: true, color: { argb: COLORS.white } };
  linkCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.navy } };
  linkCell.alignment = { horizontal: 'center', vertical: 'middle' };

  const titleCell = ws.getCell(1, 2);
  titleCell.value = `${title}  |  ${subtitle}`;
  titleCell.font = { name: 'Calibri', size: 12, bold: true, color: { argb: COLORS.white } };
  titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.navy } };
  titleCell.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };
  ws.getRow(1).height = 28;
}

function styleSourceHeaderRow(ws: ExcelJS.Worksheet, rowNumber: number, headers: string[]) {
  const row = ws.getRow(rowNumber);
  row.height = 26;
  headers.forEach((h, idx) => {
    const cell = row.getCell(idx + 1);
    cell.value = h;
    cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: COLORS.white } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.slateHeader } };
    cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    cell.border = thinBorder(COLORS.borderDark);
  });
}

function autoFitColumns(ws: ExcelJS.Worksheet, minWidth = 12, maxWidth = 38) {
  ws.columns.forEach((col) => {
    let maxLen = minWidth;
    col.eachCell?.({ includeEmpty: false }, (cell, rowNum) => {
      if (rowNum === 1) return;
      const val = cell.value;
      let text = '';
      if (val && typeof val === 'object' && 'result' in val) {
        text = String((val as { result?: unknown }).result ?? '');
      } else if (val !== null && val !== undefined) {
        text = String(val);
      }
      if (text.length + 3 > maxLen) {
        maxLen = Math.min(text.length + 3, maxWidth);
      }
    });
    col.width = Math.max(minWidth, maxLen);
  });
}

function getColumnLetter(colIdx1Based: number): string {
  let n = colIdx1Based;
  let s = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

export async function exportReconciliationWorkbook(result: ReconciliationResult): Promise<void> {
  const wb = new ExcelJS.Workbook();
  wb.creator = result.meta.preparedBy || 'GST Output Reconciliation Workbench';
  wb.created = new Date();
  wb.calcProperties = { fullCalcOnLoad: true };

  // 14 Sheets: Summary, GSTR 1 Vs Books, Invoice_Exceptions, + 11 Source Sheets (including EXP, CDNRA, CDNUR, CDNURA!)
  const wsSummary = wb.addWorksheet('Summary', { views: [{ showGridLines: true, state: 'frozen', ySplit: 6 }] });
  const wsMonthly = wb.addWorksheet('GSTR 1 Vs Books', { views: [{ showGridLines: true, state: 'frozen', xSplit: 1, ySplit: 5 }] });
  const wsExceptions = wb.addWorksheet('Invoice_Exceptions', { views: [{ showGridLines: true, state: 'frozen', xSplit: 3, ySplit: 3 }] });
  const wsBooksInv = wb.addWorksheet('Books_Invoices', { views: [{ showGridLines: true, state: 'frozen', ySplit: 3 }] });
  const wsBooksCN = wb.addWorksheet('Books_Credit_Notes', { views: [{ showGridLines: true, state: 'frozen', ySplit: 3 }] });
  const wsB2B = wb.addWorksheet('GSTR1_B2B', { views: [{ showGridLines: true, state: 'frozen', ySplit: 3 }] });
  const wsB2C = wb.addWorksheet('GSTR1_B2C', { views: [{ showGridLines: true, state: 'frozen', ySplit: 3 }] });
  const wsEXP = wb.addWorksheet('GSTR1_EXP', { views: [{ showGridLines: true, state: 'frozen', ySplit: 3 }] });
  const wsB2BA = wb.addWorksheet('GSTR1_B2BA', { views: [{ showGridLines: true, state: 'frozen', ySplit: 3 }] });
  const wsCDNR = wb.addWorksheet('GSTR1_CDNR', { views: [{ showGridLines: true, state: 'frozen', ySplit: 3 }] });
  const wsCDNRA = wb.addWorksheet('GSTR1_CDNRA', { views: [{ showGridLines: true, state: 'frozen', ySplit: 3 }] });
  const wsCDNUR = wb.addWorksheet('GSTR1_CDNUR', { views: [{ showGridLines: true, state: 'frozen', ySplit: 3 }] });
  const wsCDNURA = wb.addWorksheet('GSTR1_CDNURA', { views: [{ showGridLines: true, state: 'frozen', ySplit: 3 }] });
  const wsHSN = wb.addWorksheet('GSTR1_HSN', { views: [{ showGridLines: true, state: 'frozen', ySplit: 3 }] });

  const clientBanner = `${result.meta.clientName || 'Client'} (GSTIN: ${result.meta.gstin || '—'}) · ${result.meta.financialYear}`;

  // --- Sheet 4: Books_Invoices ---
  // A:Return_Month | I:Taxable | J:IGST | K:CGST | L:SGST | M:Cess | N:Total_Tax | O:Invoice_Value
  const booksInvHeaders = [
    'Return_Month', 'Invoice_No', 'Normalized_No', 'Invoice_Date', 'GSTIN', 'Customer_Name',
    'Category', 'Place_of_Supply', 'Taxable_Value', 'IGST', 'CGST', 'SGST', 'Cess',
    'Total_Tax', 'Invoice_Value', 'Match_Status', 'Variance_Reason',
  ];
  addBackToSummaryBanner(wsBooksInv, 'SOURCE: ZOHO OUTPUT INVOICES (B2B / B2C / EXP — INVOICE-LEVEL AGGREGATED)', clientBanner, booksInvHeaders.length);
  styleSourceHeaderRow(wsBooksInv, 3, booksInvHeaders);

  const booksInvStartRow = 4;
  result.booksInvoices.forEach((doc, i) => {
    const r = booksInvStartRow + i;
    const row = wsBooksInv.getRow(r);
    row.values = [
      doc.returnMonth, doc.rawDocNo, doc.normalizedDocNo, formatDateIN(doc.docDate),
      doc.gstin || (doc.supplyCategory === 'EXP' ? 'EXPORT' : 'URP'), doc.partyName, doc.supplyCategory, doc.placeOfSupply,
      doc.taxable, doc.igst, doc.cgst, doc.sgst, doc.cess,
      { formula: `SUM(J${r}:M${r})`, result: doc.totalTax },
      { formula: `I${r}+N${r}`, result: doc.invoiceValue },
      doc.matchStatus ?? 'Processed', doc.reasonLabel ?? '—',
    ];
    row.height = 20;
    for (let c = 1; c <= booksInvHeaders.length; c++) {
      const cell = row.getCell(c);
      cell.font = { name: 'Calibri', size: 10, color: { argb: COLORS.textDark } };
      cell.border = thinBorder();
      if (c >= 9 && c <= 15) {
        cell.numFmt = INR_FMT;
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: c === 1 || c === 7 ? 'center' : 'left', vertical: 'middle' };
      }
      if (i % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.zebra } };
    }
  });
  const booksInvEndRow = Math.max(booksInvStartRow, booksInvStartRow + result.booksInvoices.length - 1);
  const booksInvTotalRow = booksInvEndRow + 1;
  wsBooksInv.getCell(booksInvTotalRow, 1).value = 'TOTAL';
  wsBooksInv.getCell(booksInvTotalRow, 1).font = { name: 'Calibri', size: 10, bold: true };
  for (let c = 9; c <= 15; c++) {
    const col = getColumnLetter(c);
    const sumVal = result.booksInvoices.reduce((s, d) => {
      const map = [d.taxable, d.igst, d.cgst, d.sgst, d.cess, d.totalTax, d.invoiceValue];
      return s + map[c - 9];
    }, 0);
    const cell = setFormulaCell(
      wsBooksInv,
      `${col}${booksInvTotalRow}`,
      result.booksInvoices.length > 0 ? `SUM(${col}${booksInvStartRow}:${col}${booksInvEndRow})` : '0',
      sumVal,
      { bold: true, fill: COLORS.totalRow },
    );
    cell.border = totalBorder();
  }
  autoFitColumns(wsBooksInv);

  // --- Sheet 5: Books_Credit_Notes ---
  const booksCnHeaders = [
    'Return_Month', 'Credit_Note_No', 'Normalized_No', 'CN_Date', 'GSTIN', 'Customer_Name',
    'Category', 'Original_Invoice', 'Taxable_Value', 'IGST', 'CGST', 'SGST', 'Cess',
    'Total_Tax', 'CN_Value', 'Match_Status', 'Variance_Reason',
  ];
  addBackToSummaryBanner(wsBooksCN, 'SOURCE: ZOHO CREDIT NOTES (B2B / UNREGISTERED / EXPORT — REDUCES OUTPUT LIABILITY)', clientBanner, booksCnHeaders.length);
  styleSourceHeaderRow(wsBooksCN, 3, booksCnHeaders);

  const booksCnStartRow = 4;
  result.booksCreditNotes.forEach((doc, i) => {
    const r = booksCnStartRow + i;
    const row = wsBooksCN.getRow(r);
    row.values = [
      doc.returnMonth, doc.rawDocNo, doc.normalizedDocNo, formatDateIN(doc.docDate),
      doc.gstin || (doc.supplyCategory === 'EXP' ? 'EXPORT' : 'URP'), doc.partyName, doc.supplyCategory, doc.originalInvNo || '—',
      doc.taxable, doc.igst, doc.cgst, doc.sgst, doc.cess,
      { formula: `SUM(J${r}:M${r})`, result: doc.totalTax },
      { formula: `I${r}+N${r}`, result: doc.invoiceValue },
      doc.matchStatus ?? 'Processed', doc.reasonLabel ?? '—',
    ];
    row.height = 20;
    for (let c = 1; c <= booksCnHeaders.length; c++) {
      const cell = row.getCell(c);
      cell.font = { name: 'Calibri', size: 10, color: { argb: COLORS.textDark } };
      cell.border = thinBorder();
      if (c >= 9 && c <= 15) {
        cell.numFmt = INR_FMT;
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: c === 1 || c === 7 ? 'center' : 'left', vertical: 'middle' };
      }
      if (i % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.zebra } };
    }
  });
  const booksCnEndRow = Math.max(booksCnStartRow, booksCnStartRow + result.booksCreditNotes.length - 1);
  const booksCnTotalRow = booksCnEndRow + 1;
  wsBooksCN.getCell(booksCnTotalRow, 1).value = 'TOTAL';
  wsBooksCN.getCell(booksCnTotalRow, 1).font = { name: 'Calibri', size: 10, bold: true };
  for (let c = 9; c <= 15; c++) {
    const col = getColumnLetter(c);
    const sumVal = result.booksCreditNotes.reduce((s, d) => {
      const map = [d.taxable, d.igst, d.cgst, d.sgst, d.cess, d.totalTax, d.invoiceValue];
      return s + map[c - 9];
    }, 0);
    const cell = setFormulaCell(
      wsBooksCN,
      `${col}${booksCnTotalRow}`,
      result.booksCreditNotes.length > 0 ? `SUM(${col}${booksCnStartRow}:${col}${booksCnEndRow})` : '0',
      sumVal,
      { bold: true, fill: COLORS.totalRow },
    );
    cell.border = totalBorder();
  }
  autoFitColumns(wsBooksCN);

  // --- Sheet 6: GSTR1_B2B ---
  const gstrB2bHeaders = [
    'Return_Month', 'Invoice_No', 'Normalized_No', 'Invoice_Date', 'GSTIN', 'Receiver_Name',
    'Place_of_Supply', 'Rate_%', 'Taxable_Value', 'IGST', 'CGST', 'SGST', 'Cess',
    'Total_Tax', 'Invoice_Value', 'Match_Status', 'Variance_Reason',
  ];
  addBackToSummaryBanner(wsB2B, 'SOURCE: CONSOLIDATED GSTR-1 — B2B INVOICES', clientBanner, gstrB2bHeaders.length);
  styleSourceHeaderRow(wsB2B, 3, gstrB2bHeaders);

  const b2bStartRow = 4;
  result.gstrB2B.forEach((doc, i) => {
    const r = b2bStartRow + i;
    const row = wsB2B.getRow(r);
    row.values = [
      doc.returnMonth, doc.rawDocNo, doc.normalizedDocNo, formatDateIN(doc.docDate),
      doc.gstin, doc.partyName, doc.placeOfSupply, doc.taxRate,
      doc.taxable, doc.igst, doc.cgst, doc.sgst, doc.cess,
      { formula: `SUM(J${r}:M${r})`, result: doc.totalTax },
      { formula: `I${r}+N${r}`, result: doc.invoiceValue },
      doc.matchStatus ?? 'Processed', doc.reasonLabel ?? '—',
    ];
    row.height = 20;
    for (let c = 1; c <= gstrB2bHeaders.length; c++) {
      const cell = row.getCell(c);
      cell.font = { name: 'Calibri', size: 10, color: { argb: COLORS.textDark } };
      cell.border = thinBorder();
      if (c >= 9 && c <= 15) {
        cell.numFmt = INR_FMT;
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: c === 1 || c === 8 ? 'center' : 'left', vertical: 'middle' };
      }
      if (i % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.zebra } };
    }
  });
  const b2bEndRow = Math.max(b2bStartRow, b2bStartRow + result.gstrB2B.length - 1);
  const b2bTotalRow = b2bEndRow + 1;
  wsB2B.getCell(b2bTotalRow, 1).value = 'TOTAL';
  wsB2B.getCell(b2bTotalRow, 1).font = { name: 'Calibri', size: 10, bold: true };
  for (let c = 9; c <= 15; c++) {
    const col = getColumnLetter(c);
    const sumVal = result.gstrB2B.reduce((s, d) => {
      const map = [d.taxable, d.igst, d.cgst, d.sgst, d.cess, d.totalTax, d.invoiceValue];
      return s + map[c - 9];
    }, 0);
    const cell = setFormulaCell(
      wsB2B,
      `${col}${b2bTotalRow}`,
      result.gstrB2B.length > 0 ? `SUM(${col}${b2bStartRow}:${col}${b2bEndRow})` : '0',
      sumVal,
      { bold: true, fill: COLORS.totalRow },
    );
    cell.border = totalBorder();
  }
  autoFitColumns(wsB2B);

  // --- Sheet 7: GSTR1_B2C ---
  // A:Return_Month | E:Taxable | F:IGST | G:CGST | H:SGST | I:Cess | J:Total_Tax
  const gstrB2cHeaders = [
    'Return_Month', 'Reference', 'Place_of_Supply', 'Rate_%',
    'Taxable_Value', 'IGST', 'CGST', 'SGST', 'Cess', 'Total_Tax', 'Match_Status',
  ];
  addBackToSummaryBanner(wsB2C, 'SOURCE: CONSOLIDATED GSTR-1 — B2C SUPPLIES', clientBanner, gstrB2cHeaders.length);
  styleSourceHeaderRow(wsB2C, 3, gstrB2cHeaders);

  const b2cStartRow = 4;
  result.gstrB2C.forEach((doc, i) => {
    const r = b2cStartRow + i;
    const row = wsB2C.getRow(r);
    row.values = [
      doc.returnMonth, doc.rawDocNo, doc.placeOfSupply, doc.taxRate,
      doc.taxable, doc.igst, doc.cgst, doc.sgst, doc.cess,
      { formula: `SUM(F${r}:I${r})`, result: doc.totalTax },
      doc.matchStatus ?? 'Processed',
    ];
    row.height = 20;
    for (let c = 1; c <= gstrB2cHeaders.length; c++) {
      const cell = row.getCell(c);
      cell.font = { name: 'Calibri', size: 10, color: { argb: COLORS.textDark } };
      cell.border = thinBorder();
      if (c >= 5 && c <= 10) {
        cell.numFmt = INR_FMT;
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: c === 1 || c === 4 ? 'center' : 'left', vertical: 'middle' };
      }
      if (i % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.zebra } };
    }
  });
  const b2cEndRow = Math.max(b2cStartRow, b2cStartRow + result.gstrB2C.length - 1);
  const b2cTotalRow = b2cEndRow + 1;
  wsB2C.getCell(b2cTotalRow, 1).value = 'TOTAL';
  wsB2C.getCell(b2cTotalRow, 1).font = { name: 'Calibri', size: 10, bold: true };
  for (let c = 5; c <= 10; c++) {
    const col = getColumnLetter(c);
    const sumVal = result.gstrB2C.reduce((s, d) => {
      const map = [d.taxable, d.igst, d.cgst, d.sgst, d.cess, d.totalTax];
      return s + map[c - 5];
    }, 0);
    const cell = setFormulaCell(
      wsB2C,
      `${col}${b2cTotalRow}`,
      result.gstrB2C.length > 0 ? `SUM(${col}${b2cStartRow}:${col}${b2cEndRow})` : '0',
      sumVal,
      { bold: true, fill: COLORS.totalRow },
    );
    cell.border = totalBorder();
  }
  autoFitColumns(wsB2C);

  // --- Sheet 8: GSTR1_EXP ---
  // A:Return_Month | B:Invoice_No | C:Normalized_No | D:Invoice_Date | E:Export_Type | F:Shipping_Bill | G:Port_Code | H:Rate_% | I:Taxable | J:IGST | K:CGST | L:SGST | M:Cess | N:Total_Tax | O:Match_Status | P:Variance_Reason
  const gstrExpHeaders = [
    'Return_Month', 'Invoice_No', 'Normalized_No', 'Invoice_Date', 'Export_Type', 'Shipping_Bill_No',
    'Port_Code', 'Rate_%', 'Taxable_Value', 'IGST', 'CGST', 'SGST', 'Cess',
    'Total_Tax', 'Match_Status', 'Variance_Reason',
  ];
  addBackToSummaryBanner(wsEXP, 'SOURCE: CONSOLIDATED GSTR-1 — EXPORT INVOICES (WPAY / WOPAY)', clientBanner, gstrExpHeaders.length);
  styleSourceHeaderRow(wsEXP, 3, gstrExpHeaders);

  const expStartRow = 4;
  result.gstrEXP.forEach((doc, i) => {
    const r = expStartRow + i;
    const row = wsEXP.getRow(r);
    row.values = [
      doc.returnMonth, doc.rawDocNo, doc.normalizedDocNo, formatDateIN(doc.docDate),
      doc.exportType || (doc.igst > 0 ? 'WPAY' : 'WOPAY'), doc.shippingBillNo || '—', doc.portCode || '—', doc.taxRate,
      doc.taxable, doc.igst, doc.cgst, doc.sgst, doc.cess,
      { formula: `SUM(J${r}:M${r})`, result: doc.totalTax },
      doc.matchStatus ?? 'Processed', doc.reasonLabel ?? '—',
    ];
    row.height = 20;
    for (let c = 1; c <= gstrExpHeaders.length; c++) {
      const cell = row.getCell(c);
      cell.font = { name: 'Calibri', size: 10, color: { argb: COLORS.textDark } };
      cell.border = thinBorder();
      if (c >= 9 && c <= 14) {
        cell.numFmt = INR_FMT;
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: c === 1 || c === 5 || c === 8 ? 'center' : 'left', vertical: 'middle' };
      }
      if (i % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.zebra } };
    }
  });
  const expEndRow = Math.max(expStartRow, expStartRow + result.gstrEXP.length - 1);
  const expTotalRow = expEndRow + 1;
  wsEXP.getCell(expTotalRow, 1).value = 'TOTAL';
  wsEXP.getCell(expTotalRow, 1).font = { name: 'Calibri', size: 10, bold: true };
  for (let c = 9; c <= 14; c++) {
    const col = getColumnLetter(c);
    const sumVal = result.gstrEXP.reduce((s, d) => {
      const map = [d.taxable, d.igst, d.cgst, d.sgst, d.cess, d.totalTax];
      return s + map[c - 9];
    }, 0);
    const cell = setFormulaCell(
      wsEXP,
      `${col}${expTotalRow}`,
      result.gstrEXP.length > 0 ? `SUM(${col}${expStartRow}:${col}${expEndRow})` : '0',
      sumVal,
      { bold: true, fill: COLORS.totalRow },
    );
    cell.border = totalBorder();
  }
  autoFitColumns(wsEXP);

  // --- Sheet 9: GSTR1_B2BA ---
  const gstrB2baHeaders = [
    'Return_Month', 'Original_Inv_No', 'Revised_Inv_No', 'GSTIN', 'Receiver_Name',
    'Revised_Taxable', 'Revised_IGST', 'Revised_CGST', 'Revised_SGST', 'Revised_Cess',
    'Net_Taxable_Impact', 'Net_IGST_Impact', 'Net_CGST_Impact', 'Net_SGST_Impact', 'Net_Cess_Impact',
    'Match_Status',
  ];
  addBackToSummaryBanner(wsB2BA, 'SOURCE: CONSOLIDATED GSTR-1 — B2B AMENDMENTS (B2BA) WITH NET DIFFERENTIAL IMPACT', clientBanner, gstrB2baHeaders.length);
  styleSourceHeaderRow(wsB2BA, 3, gstrB2baHeaders);

  const b2baStartRow = 4;
  result.gstrB2BA.forEach((doc, i) => {
    const r = b2baStartRow + i;
    const row = wsB2BA.getRow(r);
    row.values = [
      doc.returnMonth, doc.originalDocNo ?? doc.rawDocNo, doc.rawDocNo, doc.gstin, doc.partyName,
      doc.taxable, doc.igst, doc.cgst, doc.sgst, doc.cess,
      doc.netTaxableImpact ?? doc.taxable,
      doc.netIgstImpact ?? doc.igst,
      doc.netCgstImpact ?? doc.cgst,
      doc.netSgstImpact ?? doc.sgst,
      doc.netCessImpact ?? doc.cess,
      doc.matchStatus ?? 'Amended',
    ];
    row.height = 20;
    for (let c = 1; c <= gstrB2baHeaders.length; c++) {
      const cell = row.getCell(c);
      cell.font = { name: 'Calibri', size: 10, color: { argb: COLORS.textDark } };
      cell.border = thinBorder();
      if (c >= 6 && c <= 15) {
        cell.numFmt = INR_FMT;
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: c === 1 ? 'center' : 'left', vertical: 'middle' };
      }
      if (i % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.zebra } };
    }
  });
  const b2baEndRow = Math.max(b2baStartRow, b2baStartRow + result.gstrB2BA.length - 1);
  const b2baTotalRow = b2baEndRow + 1;
  wsB2BA.getCell(b2baTotalRow, 1).value = 'TOTAL';
  wsB2BA.getCell(b2baTotalRow, 1).font = { name: 'Calibri', size: 10, bold: true };
  for (let c = 6; c <= 15; c++) {
    const col = getColumnLetter(c);
    const sumVal = result.gstrB2BA.reduce((s, d) => {
      const map = [
        d.taxable, d.igst, d.cgst, d.sgst, d.cess,
        d.netTaxableImpact ?? d.taxable,
        d.netIgstImpact ?? d.igst,
        d.netCgstImpact ?? d.cgst,
        d.netSgstImpact ?? d.sgst,
        d.netCessImpact ?? d.cess,
      ];
      return s + map[c - 6];
    }, 0);
    const cell = setFormulaCell(
      wsB2BA,
      `${col}${b2baTotalRow}`,
      result.gstrB2BA.length > 0 ? `SUM(${col}${b2baStartRow}:${col}${b2baEndRow})` : '0',
      sumVal,
      { bold: true, fill: COLORS.totalRow },
    );
    cell.border = totalBorder();
  }
  autoFitColumns(wsB2BA);

  // --- Sheet 10: GSTR1_CDNR ---
  const gstrCdnrHeaders = [
    'Return_Month', 'Note_No', 'Normalized_No', 'Note_Date', 'GSTIN', 'Receiver_Name',
    'Note_Type', 'Rate_%', 'Net_Taxable_Impact', 'Net_IGST_Impact', 'Net_CGST_Impact',
    'Net_SGST_Impact', 'Net_Cess_Impact', 'Total_Tax_Impact', 'Match_Status', 'Variance_Reason',
  ];
  addBackToSummaryBanner(wsCDNR, 'SOURCE: CONSOLIDATED GSTR-1 — REGISTERED CREDIT / DEBIT NOTES (CDNR) — CREDIT NOTES SHOWN NEGATIVE', clientBanner, gstrCdnrHeaders.length);
  styleSourceHeaderRow(wsCDNR, 3, gstrCdnrHeaders);

  const cdnrStartRow = 4;
  result.gstrCDNR.forEach((doc, i) => {
    const r = cdnrStartRow + i;
    const sign = doc.noteType === 'D' ? 1 : -1;
    const row = wsCDNR.getRow(r);
    row.values = [
      doc.returnMonth, doc.rawDocNo, doc.normalizedDocNo, formatDateIN(doc.docDate),
      doc.gstin, doc.partyName, doc.noteType === 'D' ? 'Debit Note (D)' : 'Credit Note (C)',
      doc.taxRate,
      round2(sign * doc.taxable),
      round2(sign * doc.igst),
      round2(sign * doc.cgst),
      round2(sign * doc.sgst),
      round2(sign * doc.cess),
      { formula: `SUM(J${r}:M${r})`, result: round2(sign * doc.totalTax) },
      doc.matchStatus ?? 'Processed', doc.reasonLabel ?? '—',
    ];
    row.height = 20;
    for (let c = 1; c <= gstrCdnrHeaders.length; c++) {
      const cell = row.getCell(c);
      cell.font = { name: 'Calibri', size: 10, color: { argb: COLORS.textDark } };
      cell.border = thinBorder();
      if (c >= 9 && c <= 14) {
        cell.numFmt = INR_FMT;
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: c === 1 || c === 7 || c === 8 ? 'center' : 'left', vertical: 'middle' };
      }
      if (i % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.zebra } };
    }
  });
  const cdnrEndRow = Math.max(cdnrStartRow, cdnrStartRow + result.gstrCDNR.length - 1);
  const cdnrTotalRow = cdnrEndRow + 1;
  wsCDNR.getCell(cdnrTotalRow, 1).value = 'TOTAL';
  wsCDNR.getCell(cdnrTotalRow, 1).font = { name: 'Calibri', size: 10, bold: true };
  for (let c = 9; c <= 14; c++) {
    const col = getColumnLetter(c);
    const sumVal = result.gstrCDNR.reduce((s, d) => {
      const sign = d.noteType === 'D' ? 1 : -1;
      const map = [d.taxable, d.igst, d.cgst, d.sgst, d.cess, d.totalTax];
      return s + round2(sign * map[c - 9]);
    }, 0);
    const cell = setFormulaCell(
      wsCDNR,
      `${col}${cdnrTotalRow}`,
      result.gstrCDNR.length > 0 ? `SUM(${col}${cdnrStartRow}:${col}${cdnrEndRow})` : '0',
      sumVal,
      { bold: true, fill: COLORS.totalRow },
    );
    cell.border = totalBorder();
  }
  autoFitColumns(wsCDNR);

  // --- Sheet 11: GSTR1_CDNRA ---
  // A:Return_Month | F:J Revised Signed Values | K:O Net Differential Signed Impact
  const gstrCdnraHeaders = [
    'Return_Month', 'Original_Note_No', 'Revised_Note_No', 'GSTIN', 'Receiver_Name',
    'Revised_Taxable', 'Revised_IGST', 'Revised_CGST', 'Revised_SGST', 'Revised_Cess',
    'Net_Taxable_Impact', 'Net_IGST_Impact', 'Net_CGST_Impact', 'Net_SGST_Impact', 'Net_Cess_Impact',
    'Match_Status',
  ];
  addBackToSummaryBanner(wsCDNRA, 'SOURCE: CONSOLIDATED GSTR-1 — REGISTERED CREDIT / DEBIT NOTE AMENDMENTS (CDNRA) WITH NET IMPACT', clientBanner, gstrCdnraHeaders.length);
  styleSourceHeaderRow(wsCDNRA, 3, gstrCdnraHeaders);

  const cdnraStartRow = 4;
  result.gstrCDNRA.forEach((doc, i) => {
    const r = cdnraStartRow + i;
    const sign = doc.noteType === 'D' ? 1 : -1;
    const row = wsCDNRA.getRow(r);
    row.values = [
      doc.returnMonth, doc.originalDocNo ?? doc.rawDocNo, doc.rawDocNo, doc.gstin, doc.partyName,
      round2(sign * doc.taxable), round2(sign * doc.igst), round2(sign * doc.cgst), round2(sign * doc.sgst), round2(sign * doc.cess),
      doc.netTaxableImpact ?? round2(sign * doc.taxable),
      doc.netIgstImpact ?? round2(sign * doc.igst),
      doc.netCgstImpact ?? round2(sign * doc.cgst),
      doc.netSgstImpact ?? round2(sign * doc.sgst),
      doc.netCessImpact ?? round2(sign * doc.cess),
      doc.matchStatus ?? 'Amended',
    ];
    row.height = 20;
    for (let c = 1; c <= gstrCdnraHeaders.length; c++) {
      const cell = row.getCell(c);
      cell.font = { name: 'Calibri', size: 10, color: { argb: COLORS.textDark } };
      cell.border = thinBorder();
      if (c >= 6 && c <= 15) {
        cell.numFmt = INR_FMT;
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: c === 1 ? 'center' : 'left', vertical: 'middle' };
      }
      if (i % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.zebra } };
    }
  });
  const cdnraEndRow = Math.max(cdnraStartRow, cdnraStartRow + result.gstrCDNRA.length - 1);
  const cdnraTotalRow = cdnraEndRow + 1;
  wsCDNRA.getCell(cdnraTotalRow, 1).value = 'TOTAL';
  wsCDNRA.getCell(cdnraTotalRow, 1).font = { name: 'Calibri', size: 10, bold: true };
  for (let c = 6; c <= 15; c++) {
    const col = getColumnLetter(c);
    const sumVal = result.gstrCDNRA.reduce((s, d) => {
      const sign = d.noteType === 'D' ? 1 : -1;
      const map = [
        round2(sign * d.taxable), round2(sign * d.igst), round2(sign * d.cgst), round2(sign * d.sgst), round2(sign * d.cess),
        d.netTaxableImpact ?? round2(sign * d.taxable),
        d.netIgstImpact ?? round2(sign * d.igst),
        d.netCgstImpact ?? round2(sign * d.cgst),
        d.netSgstImpact ?? round2(sign * d.sgst),
        d.netCessImpact ?? round2(sign * d.cess),
      ];
      return s + map[c - 6];
    }, 0);
    const cell = setFormulaCell(
      wsCDNRA,
      `${col}${cdnraTotalRow}`,
      result.gstrCDNRA.length > 0 ? `SUM(${col}${cdnraStartRow}:${col}${cdnraEndRow})` : '0',
      sumVal,
      { bold: true, fill: COLORS.totalRow },
    );
    cell.border = totalBorder();
  }
  autoFitColumns(wsCDNRA);

  // --- Sheet 12: GSTR1_CDNUR ---
  // A:Return_Month | B:Note_No | C:Normalized_No | D:Note_Date | E:UR_Type | F:Place_of_Supply | G:Note_Type | H:Rate_% | I:Net_Taxable | J:Net_IGST | K:Net_CGST | L:Net_SGST | M:Net_Cess | N:Total_Tax_Impact | O:Match_Status | P:Variance_Reason
  const gstrCdnurHeaders = [
    'Return_Month', 'Note_No', 'Normalized_No', 'Note_Date', 'UR_Type', 'Place_of_Supply',
    'Note_Type', 'Rate_%', 'Net_Taxable_Impact', 'Net_IGST_Impact', 'Net_CGST_Impact',
    'Net_SGST_Impact', 'Net_Cess_Impact', 'Total_Tax_Impact', 'Match_Status', 'Variance_Reason',
  ];
  addBackToSummaryBanner(wsCDNUR, 'SOURCE: CONSOLIDATED GSTR-1 — UNREGISTERED & EXPORT CREDIT / DEBIT NOTES (CDNUR)', clientBanner, gstrCdnurHeaders.length);
  styleSourceHeaderRow(wsCDNUR, 3, gstrCdnurHeaders);

  const cdnurStartRow = 4;
  result.gstrCDNUR.forEach((doc, i) => {
    const r = cdnurStartRow + i;
    const sign = doc.noteType === 'D' ? 1 : -1;
    const row = wsCDNUR.getRow(r);
    row.values = [
      doc.returnMonth, doc.rawDocNo, doc.normalizedDocNo, formatDateIN(doc.docDate),
      doc.exportType || 'B2CL/EXP', doc.placeOfSupply || '—',
      doc.noteType === 'D' ? 'Debit Note (D)' : 'Credit Note (C)',
      doc.taxRate,
      round2(sign * doc.taxable),
      round2(sign * doc.igst),
      round2(sign * doc.cgst),
      round2(sign * doc.sgst),
      round2(sign * doc.cess),
      { formula: `SUM(J${r}:M${r})`, result: round2(sign * doc.totalTax) },
      doc.matchStatus ?? 'Processed', doc.reasonLabel ?? '—',
    ];
    row.height = 20;
    for (let c = 1; c <= gstrCdnurHeaders.length; c++) {
      const cell = row.getCell(c);
      cell.font = { name: 'Calibri', size: 10, color: { argb: COLORS.textDark } };
      cell.border = thinBorder();
      if (c >= 9 && c <= 14) {
        cell.numFmt = INR_FMT;
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: c === 1 || c === 7 || c === 8 ? 'center' : 'left', vertical: 'middle' };
      }
      if (i % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.zebra } };
    }
  });
  const cdnurEndRow = Math.max(cdnurStartRow, cdnurStartRow + result.gstrCDNUR.length - 1);
  const cdnurTotalRow = cdnurEndRow + 1;
  wsCDNUR.getCell(cdnurTotalRow, 1).value = 'TOTAL';
  wsCDNUR.getCell(cdnurTotalRow, 1).font = { name: 'Calibri', size: 10, bold: true };
  for (let c = 9; c <= 14; c++) {
    const col = getColumnLetter(c);
    const sumVal = result.gstrCDNUR.reduce((s, d) => {
      const sign = d.noteType === 'D' ? 1 : -1;
      const map = [d.taxable, d.igst, d.cgst, d.sgst, d.cess, d.totalTax];
      return s + round2(sign * map[c - 9]);
    }, 0);
    const cell = setFormulaCell(
      wsCDNUR,
      `${col}${cdnurTotalRow}`,
      result.gstrCDNUR.length > 0 ? `SUM(${col}${cdnurStartRow}:${col}${cdnurEndRow})` : '0',
      sumVal,
      { bold: true, fill: COLORS.totalRow },
    );
    cell.border = totalBorder();
  }
  autoFitColumns(wsCDNUR);

  // --- Sheet 13: GSTR1_CDNURA ---
  // A:Return_Month | F:J Revised Signed Values | K:O Net Differential Signed Impact
  const gstrCdnuraHeaders = [
    'Return_Month', 'Original_Note_No', 'Revised_Note_No', 'UR_Type', 'Place_of_Supply',
    'Revised_Taxable', 'Revised_IGST', 'Revised_CGST', 'Revised_SGST', 'Revised_Cess',
    'Net_Taxable_Impact', 'Net_IGST_Impact', 'Net_CGST_Impact', 'Net_SGST_Impact', 'Net_Cess_Impact',
    'Match_Status',
  ];
  addBackToSummaryBanner(wsCDNURA, 'SOURCE: CONSOLIDATED GSTR-1 — UNREGISTERED / EXPORT CN AMENDMENTS (CDNURA) WITH NET IMPACT', clientBanner, gstrCdnuraHeaders.length);
  styleSourceHeaderRow(wsCDNURA, 3, gstrCdnuraHeaders);

  const cdnuraStartRow = 4;
  result.gstrCDNURA.forEach((doc, i) => {
    const r = cdnuraStartRow + i;
    const sign = doc.noteType === 'D' ? 1 : -1;
    const row = wsCDNURA.getRow(r);
    row.values = [
      doc.returnMonth, doc.originalDocNo ?? doc.rawDocNo, doc.rawDocNo, doc.exportType || 'B2CL/EXP', doc.placeOfSupply || '—',
      round2(sign * doc.taxable), round2(sign * doc.igst), round2(sign * doc.cgst), round2(sign * doc.sgst), round2(sign * doc.cess),
      doc.netTaxableImpact ?? round2(sign * doc.taxable),
      doc.netIgstImpact ?? round2(sign * doc.igst),
      doc.netCgstImpact ?? round2(sign * doc.cgst),
      doc.netSgstImpact ?? round2(sign * doc.sgst),
      doc.netCessImpact ?? round2(sign * doc.cess),
      doc.matchStatus ?? 'Amended',
    ];
    row.height = 20;
    for (let c = 1; c <= gstrCdnuraHeaders.length; c++) {
      const cell = row.getCell(c);
      cell.font = { name: 'Calibri', size: 10, color: { argb: COLORS.textDark } };
      cell.border = thinBorder();
      if (c >= 6 && c <= 15) {
        cell.numFmt = INR_FMT;
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: c === 1 ? 'center' : 'left', vertical: 'middle' };
      }
      if (i % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.zebra } };
    }
  });
  const cdnuraEndRow = Math.max(cdnuraStartRow, cdnuraStartRow + result.gstrCDNURA.length - 1);
  const cdnuraTotalRow = cdnuraEndRow + 1;
  wsCDNURA.getCell(cdnuraTotalRow, 1).value = 'TOTAL';
  wsCDNURA.getCell(cdnuraTotalRow, 1).font = { name: 'Calibri', size: 10, bold: true };
  for (let c = 6; c <= 15; c++) {
    const col = getColumnLetter(c);
    const sumVal = result.gstrCDNURA.reduce((s, d) => {
      const sign = d.noteType === 'D' ? 1 : -1;
      const map = [
        round2(sign * d.taxable), round2(sign * d.igst), round2(sign * d.cgst), round2(sign * d.sgst), round2(sign * d.cess),
        d.netTaxableImpact ?? round2(sign * d.taxable),
        d.netIgstImpact ?? round2(sign * d.igst),
        d.netCgstImpact ?? round2(sign * d.cgst),
        d.netSgstImpact ?? round2(sign * d.sgst),
        d.netCessImpact ?? round2(sign * d.cess),
      ];
      return s + map[c - 6];
    }, 0);
    const cell = setFormulaCell(
      wsCDNURA,
      `${col}${cdnuraTotalRow}`,
      result.gstrCDNURA.length > 0 ? `SUM(${col}${cdnuraStartRow}:${col}${cdnuraEndRow})` : '0',
      sumVal,
      { bold: true, fill: COLORS.totalRow },
    );
    cell.border = totalBorder();
  }
  autoFitColumns(wsCDNURA);

  // --- Sheet 14: GSTR1_HSN ---
  const hsnHeaders = [
    'HSN_Code', 'Description',
    'Books_Taxable', 'Books_Total_Tax',
    'GSTR1_HSN_Taxable', 'GSTR1_HSN_IGST', 'GSTR1_HSN_CGST', 'GSTR1_HSN_SGST', 'GSTR1_HSN_Cess', 'GSTR1_HSN_Total_Tax',
    'Diff_Taxable', 'Diff_Total_Tax', 'Audit_Status',
  ];
  addBackToSummaryBanner(wsHSN, 'SOURCE & AUDIT CHECK: GSTR-1 HSN SUMMARY VS BOOKS HSN', clientBanner, hsnHeaders.length);
  styleSourceHeaderRow(wsHSN, 3, hsnHeaders);

  const hsnStartRow = 4;
  result.hsnComparison.forEach((h, i) => {
    const r = hsnStartRow + i;
    const row = wsHSN.getRow(r);
    row.values = [
      h.hsnCode, h.description,
      h.booksTaxable, h.booksTotalTax,
      h.gstrTaxable, h.gstrIgst, h.gstrCgst, h.gstrSgst, h.gstrCess,
      { formula: `SUM(F${r}:I${r})`, result: h.gstrTotalTax },
      { formula: `C${r}-E${r}`, result: h.diffTaxable },
      { formula: `D${r}-J${r}`, result: h.diffTotalTax },
      h.status,
    ];
    row.height = 20;
    for (let c = 1; c <= hsnHeaders.length; c++) {
      const cell = row.getCell(c);
      const isDiffCol = c === 11 || c === 12;
      const numVal = c === 11 ? h.diffTaxable : c === 12 ? h.diffTotalTax : 0;
      cell.font = {
        name: 'Calibri',
        size: 10,
        color: { argb: isDiffCol && Math.abs(numVal) > 0.01 ? COLORS.errRed : COLORS.textDark },
      };
      cell.border = thinBorder();
      if (c >= 3 && c <= 12) {
        cell.numFmt = INR_FMT;
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: c === 1 ? 'center' : 'left', vertical: 'middle' };
      }
      if (i % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.zebra } };
    }
  });
  const hsnEndRow = Math.max(hsnStartRow, hsnStartRow + result.hsnComparison.length - 1);
  const hsnTotalRow = hsnEndRow + 1;
  wsHSN.getCell(hsnTotalRow, 1).value = 'TOTAL';
  wsHSN.getCell(hsnTotalRow, 1).font = { name: 'Calibri', size: 10, bold: true };
  for (let c = 3; c <= 12; c++) {
    const col = getColumnLetter(c);
    const sumVal = result.hsnComparison.reduce((s, h) => {
      const map = [
        h.booksTaxable, h.booksTotalTax,
        h.gstrTaxable, h.gstrIgst, h.gstrCgst, h.gstrSgst, h.gstrCess, h.gstrTotalTax,
        h.diffTaxable, h.diffTotalTax,
      ];
      return s + map[c - 3];
    }, 0);
    const cell = setFormulaCell(
      wsHSN,
      `${col}${hsnTotalRow}`,
      result.hsnComparison.length > 0 ? `SUM(${col}${hsnStartRow}:${col}${hsnEndRow})` : '0',
      sumVal,
      { bold: true, fill: COLORS.totalRow, isDiff: c >= 11 },
    );
    cell.border = totalBorder();
  }
  autoFitColumns(wsHSN);

  // =========================================================================
  // SHEET 3: Invoice_Exceptions
  // =========================================================================
  const exHeaders = [
    'Doc_Type', 'Document_No', 'GSTIN', 'Party_Name', 'Books_Month', 'GSTR1_Month',
    'Books_Taxable', 'Books_Total_Tax', 'GSTR1_Taxable', 'GSTR1_Total_Tax',
    'Diff_Taxable', 'Diff_IGST', 'Diff_CGST', 'Diff_SGST', 'Diff_Cess', 'Diff_Total_Tax',
    'Variance_Reason', 'Audit_Finding', 'CA_Remarks', 'Source_Tab',
  ];
  addBackToSummaryBanner(wsExceptions, 'INVOICE-WISE RECONCILIATION EXCEPTIONS, TIMING SHIFTS & AUDIT REASONS', clientBanner, exHeaders.length);
  styleSourceHeaderRow(wsExceptions, 3, exHeaders);

  const exStartRow = 4;
  result.exceptions.forEach((ex, i) => {
    const r = exStartRow + i;
    const row = wsExceptions.getRow(r);
    row.values = [
      ex.docType, ex.docNo, ex.gstin || 'URP', ex.partyName, ex.booksMonth, ex.gstrMonth,
      ex.books.taxable, ex.books.totalTax, ex.gstr1.taxable, ex.gstr1.totalTax,
      { formula: `G${r}-I${r}`, result: ex.diff.taxable },
      ex.diff.igst, ex.diff.cgst, ex.diff.sgst, ex.diff.cess,
      { formula: `SUM(L${r}:O${r})`, result: ex.diff.totalTax },
      ex.reasonLabel, ex.reasonDetail, ex.caRemark || '', '',
    ];
    row.height = 22;
    for (let c = 1; c <= 19; c++) {
      const cell = row.getCell(c);
      const isDiff = c >= 11 && c <= 16;
      const valNum = c === 11 ? ex.diff.taxable : c === 16 ? ex.diff.totalTax : 0;
      cell.font = {
        name: 'Calibri',
        size: 10,
        color: {
          argb:
            c === 17
              ? ex.severity === 'error'
                ? COLORS.errRed
                : ex.severity === 'warning'
                  ? COLORS.warnAmber
                  : COLORS.okGreen
              : isDiff && Math.abs(valNum) > 0.01
                ? COLORS.errRed
                : COLORS.textDark,
        },
        bold: c === 17,
      };
      cell.border = thinBorder();
      if (c >= 7 && c <= 16) {
        cell.numFmt = INR_FMT;
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: c === 5 || c === 6 ? 'center' : 'left', vertical: 'middle', wrapText: c === 18 || c === 19 };
      }
      if (i % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.zebra } };
    }
    setHyperlinkCell(wsExceptions, `T${r}`, ex.sourceLinkSheet, 'A1', `Open ${ex.sourceLinkSheet} →`);
  });
  const exEndRow = Math.max(exStartRow, exStartRow + result.exceptions.length - 1);
  const exTotalRow = exEndRow + 1;
  wsExceptions.getCell(exTotalRow, 1).value = 'TOTAL VARIANCE';
  wsExceptions.getCell(exTotalRow, 1).font = { name: 'Calibri', size: 10, bold: true };
  for (let c = 7; c <= 16; c++) {
    const col = getColumnLetter(c);
    const sumVal = result.exceptions.reduce((s, ex) => {
      const map = [
        ex.books.taxable, ex.books.totalTax, ex.gstr1.taxable, ex.gstr1.totalTax,
        ex.diff.taxable, ex.diff.igst, ex.diff.cgst, ex.diff.sgst, ex.diff.cess, ex.diff.totalTax,
      ];
      return s + map[c - 7];
    }, 0);
    const cell = setFormulaCell(
      wsExceptions,
      `${col}${exTotalRow}`,
      result.exceptions.length > 0 ? `SUM(${col}${exStartRow}:${col}${exEndRow})` : '0',
      sumVal,
      { bold: true, fill: COLORS.totalRow, isDiff: c >= 11 },
    );
    cell.border = totalBorder();
  }
  autoFitColumns(wsExceptions, 12, 42);

  // =========================================================================
  // SHEET 2: GSTR 1 Vs Books (Live SUMIFS across ALL 6 GSTR-1 tables + 2 Books tables!)
  // =========================================================================
  addBackToSummaryBanner(wsMonthly, 'SCHEDULE II — MONTH-WISE GST OUTPUT RECONCILIATION (GSTR-1 VS BOOKS)', clientBanner, 19);

  wsMonthly.mergeCells('A2:S2');
  const noteRow = wsMonthly.getCell('A2');
  noteRow.value = 'All figures are dynamically linked via live SUMIFS formulas to Books_Invoices, Books_Credit_Notes, GSTR1_B2B, GSTR1_B2C, GSTR1_EXP, GSTR1_B2BA, GSTR1_CDNR, GSTR1_CDNRA, GSTR1_CDNUR, and GSTR1_CDNURA.';
  noteRow.font = { name: 'Calibri', size: 9, italic: true, color: { argb: COLORS.textMuted } };
  noteRow.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };
  wsMonthly.getRow(2).height = 18;

  wsMonthly.getRow(4).height = 22;
  wsMonthly.getCell('A4').value = 'Return Period';
  wsMonthly.mergeCells('B4:F4');
  wsMonthly.getCell('B4').value = 'BOOKS OF ACCOUNTS (Zoho Invoices less Credit Notes)';
  wsMonthly.mergeCells('G4:K4');
  wsMonthly.getCell('G4').value = 'CONSOLIDATED GSTR-1 (B2B + B2C + EXP + B2BA + CDNR + CDNRA + CDNUR + CDNURA)';
  wsMonthly.mergeCells('L4:Q4');
  wsMonthly.getCell('L4').value = 'DIFFERENCE (BOOKS − GSTR-1)';
  wsMonthly.mergeCells('R4:S4');
  wsMonthly.getCell('R4').value = 'AUDIT REMARKS & DRILL-DOWN';

  const groupFills: Array<[number, number, string, string]> = [
    [1, 1, COLORS.slateHeader, COLORS.white],
    [2, 6, COLORS.booksBand, COLORS.navy],
    [7, 11, COLORS.gstrBand, COLORS.navy],
    [12, 17, COLORS.diffBand, COLORS.errRed],
    [18, 19, COLORS.slateHeader, COLORS.white],
  ];
  for (const [startC, endC, bg, fg] of groupFills) {
    for (let c = startC; c <= endC; c++) {
      const cell = wsMonthly.getCell(4, c);
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bg } };
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: fg } };
      cell.alignment = { horizontal: 'center', vertical: 'middle' };
      cell.border = thinBorder(COLORS.borderDark);
    }
  }

  const monthlySubHeaders = [
    'Month',
    'Taxable', 'IGST', 'CGST', 'SGST', 'Cess',
    'Taxable', 'IGST', 'CGST', 'SGST', 'Cess',
    'Taxable', 'IGST', 'CGST', 'SGST', 'Cess', 'Total Tax Diff',
    'Primary Reason / Status', 'Exceptions',
  ];
  styleSourceHeaderRow(wsMonthly, 5, monthlySubHeaders);

  const monthStartRow = 6;
  const colsStd = ['I', 'J', 'K', 'L', 'M']; // Books_Invoices, Books_Credit_Notes, GSTR1_B2B, GSTR1_EXP, GSTR1_CDNR, GSTR1_CDNUR
  const colsB2c = ['E', 'F', 'G', 'H', 'I'];
  const colsB2ba = ['K', 'L', 'M', 'N', 'O'];

  const buildSumIfsTerm = (sheet: string, col: string, start: number, end: number, count: number, monthCell: string) =>
    count > 0 ? `SUMIFS(${sheet}!$${col}$${start}:$${col}$${end},${sheet}!$A$${start}:$A$${end},${monthCell})` : '0';

  result.monthlySchedule.forEach((m, i) => {
    const r = monthStartRow + i;
    wsMonthly.getRow(r).height = 21;
    const zebraFill = i % 2 === 1 ? COLORS.zebra : undefined;

    const mCell = wsMonthly.getCell(`A${r}`);
    mCell.value = m.returnMonth;
    mCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: COLORS.navy } };
    mCell.alignment = { horizontal: 'center', vertical: 'middle' };
    mCell.border = thinBorder();
    if (zebraFill) mCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: zebraFill } };

    const booksVals = [m.books.taxable, m.books.igst, m.books.cgst, m.books.sgst, m.books.cess];
    const gstrVals = [m.gstr1.taxable, m.gstr1.igst, m.gstr1.cgst, m.gstr1.sgst, m.gstr1.cess];
    const diffVals = [m.diff.taxable, m.diff.igst, m.diff.cgst, m.diff.sgst, m.diff.cess];

    for (let k = 0; k < 5; k++) {
      const booksCol = getColumnLetter(2 + k);
      const bFormula = `${buildSumIfsTerm('Books_Invoices', colsStd[k], booksInvStartRow, booksInvEndRow, result.booksInvoices.length, `$A${r}`)}-${buildSumIfsTerm('Books_Credit_Notes', colsStd[k], booksCnStartRow, booksCnEndRow, result.booksCreditNotes.length, `$A${r}`)}`;
      setFormulaCell(wsMonthly, `${booksCol}${r}`, bFormula, booksVals[k], { fill: zebraFill });

      const gstrCol = getColumnLetter(7 + k);
      const gParts = [
        buildSumIfsTerm('GSTR1_B2B', colsStd[k], b2bStartRow, b2bEndRow, result.gstrB2B.length, `$A${r}`),
        buildSumIfsTerm('GSTR1_B2C', colsB2c[k], b2cStartRow, b2cEndRow, result.gstrB2C.length, `$A${r}`),
        buildSumIfsTerm('GSTR1_EXP', colsStd[k], expStartRow, expEndRow, result.gstrEXP.length, `$A${r}`),
        buildSumIfsTerm('GSTR1_B2BA', colsB2ba[k], b2baStartRow, b2baEndRow, result.gstrB2BA.length, `$A${r}`),
        buildSumIfsTerm('GSTR1_CDNR', colsStd[k], cdnrStartRow, cdnrEndRow, result.gstrCDNR.length, `$A${r}`),
        buildSumIfsTerm('GSTR1_CDNRA', colsB2ba[k], cdnraStartRow, cdnraEndRow, result.gstrCDNRA.length, `$A${r}`),
        buildSumIfsTerm('GSTR1_CDNUR', colsStd[k], cdnurStartRow, cdnurEndRow, result.gstrCDNUR.length, `$A${r}`),
        buildSumIfsTerm('GSTR1_CDNURA', colsB2ba[k], cdnuraStartRow, cdnuraEndRow, result.gstrCDNURA.length, `$A${r}`),
      ];
      setFormulaCell(wsMonthly, `${gstrCol}${r}`, gParts.join('+'), gstrVals[k], { fill: zebraFill });

      const diffCol = getColumnLetter(12 + k);
      setFormulaCell(wsMonthly, `${diffCol}${r}`, `${booksCol}${r}-${gstrCol}${r}`, diffVals[k], {
        isDiff: true,
        fill: zebraFill,
      });
    }

    setFormulaCell(wsMonthly, `Q${r}`, `SUM(M${r}:P${r})`, m.diff.totalTax, {
      bold: Math.abs(m.diff.totalTax) > 0.01,
      isDiff: true,
      fill: zebraFill,
    });

    const rCell = wsMonthly.getCell(`R${r}`);
    rCell.value = m.primaryReasons;
    rCell.font = {
      name: 'Calibri',
      size: 9.5,
      color: { argb: m.exceptionCount > 0 ? COLORS.errRed : COLORS.okGreen },
    };
    rCell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
    rCell.border = thinBorder();
    if (zebraFill) rCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: zebraFill } };

    setHyperlinkCell(wsMonthly, `S${r}`, 'Invoice_Exceptions', 'A1', m.exceptionCount > 0 ? `View (${m.exceptionCount}) →` : 'Inspect →');
  });

  const monthEndRow = monthStartRow + result.monthlySchedule.length - 1;
  const monthTotalRow = monthEndRow + 1;
  wsMonthly.getRow(monthTotalRow).height = 24;
  const mtLabel = wsMonthly.getCell(`A${monthTotalRow}`);
  mtLabel.value = 'GRAND TOTAL';
  mtLabel.font = { name: 'Calibri', size: 10, bold: true, color: { argb: COLORS.navy } };
  mtLabel.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.totalRow } };
  mtLabel.alignment = { horizontal: 'center', vertical: 'middle' };
  mtLabel.border = totalBorder();

  const totalResults = [
    result.booksTotals.taxable, result.booksTotals.igst, result.booksTotals.cgst, result.booksTotals.sgst, result.booksTotals.cess,
    result.gstr1Totals.taxable, result.gstr1Totals.igst, result.gstr1Totals.cgst, result.gstr1Totals.sgst, result.gstr1Totals.cess,
    result.netDiff.taxable, result.netDiff.igst, result.netDiff.cgst, result.netDiff.sgst, result.netDiff.cess, result.netDiff.totalTax,
  ];
  for (let c = 2; c <= 17; c++) {
    const col = getColumnLetter(c);
    const cell = setFormulaCell(
      wsMonthly,
      `${col}${monthTotalRow}`,
      `SUM(${col}${monthStartRow}:${col}${monthEndRow})`,
      totalResults[c - 2],
      { bold: true, fill: COLORS.totalRow, isDiff: c >= 12 },
    );
    cell.border = totalBorder();
  }
  const monthlyTotalNotes = [
    `${result.stats.exceptionCount} Variance(s)`,
    `${result.stats.timingCount} Timing Shift(s)`,
    ...(result.stats.nullifiedPairCount > 0 ? [`${result.stats.nullifiedPairCount} Nullified Inv+CN`] : []),
    ...(result.stats.priorFyCount > 0 ? [`${result.stats.priorFyCount} Prior FY`] : []),
  ].join(' · ');
  wsMonthly.getCell(`R${monthTotalRow}`).value = monthlyTotalNotes;
  wsMonthly.getCell(`R${monthTotalRow}`).font = { name: 'Calibri', size: 10, bold: true, color: { argb: COLORS.navy } };
  wsMonthly.getCell(`R${monthTotalRow}`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.totalRow } };
  wsMonthly.getCell(`R${monthTotalRow}`).border = totalBorder();
  setHyperlinkCell(wsMonthly, `S${monthTotalRow}`, 'Summary', 'A1', '← Summary');

  wsMonthly.columns = [
    { width: 13 },
    { width: 15 }, { width: 13 }, { width: 13 }, { width: 13 }, { width: 11 },
    { width: 15 }, { width: 13 }, { width: 13 }, { width: 13 }, { width: 11 },
    { width: 15 }, { width: 13 }, { width: 13 }, { width: 13 }, { width: 11 }, { width: 15 },
    { width: 36 }, { width: 15 },
  ];
  wsMonthly.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

  // =========================================================================
  // SHEET 1: Summary
  // =========================================================================
  wsSummary.mergeCells('A1:I1');
  const titleCell = wsSummary.getCell('A1');
  titleCell.value = 'GST OUTPUT TAX RECONCILIATION — EXECUTIVE SUMMARY (ZOHO BOOKS VS. CONSOLIDATED GSTR-1)';
  titleCell.font = { name: 'Calibri', size: 13, bold: true, color: { argb: COLORS.white } };
  titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.navy } };
  titleCell.alignment = { horizontal: 'left', vertical: 'middle', indent: 1 };
  wsSummary.getRow(1).height = 30;

  const excludedVoidTotal = result.stats.excludedVoidInvoices + result.stats.excludedVoidCN;
  const metaPairs: Array<[string, string, string, string]> = [
    ['Client Legal Name:', result.meta.clientName || '—', 'Financial Year:', result.meta.financialYear],
    ['GSTIN:', result.meta.gstin || '—', 'Reconciliation Date:', formatDateIN(result.meta.asOnDate)],
    ['Prepared By:', result.meta.preparedBy || '—', 'Designation:', result.meta.designation || '—'],
    [
      'Name of the Firm:',
      result.meta.firmName || '—',
      'Audit Tolerance:',
      excludedVoidTotal > 0
        ? `± ₹${result.meta.tolerance.toFixed(2)}  |  Void/Cancelled Docs Excluded: ${excludedVoidTotal}`
        : `± ₹${result.meta.tolerance.toFixed(2)}`,
    ],
  ];
  metaPairs.forEach((pair, idx) => {
    const r = 2 + idx;
    wsSummary.getRow(r).height = 20;
    wsSummary.getCell(`A${r}`).value = pair[0];
    wsSummary.getCell(`A${r}`).font = { name: 'Calibri', size: 10, bold: true, color: { argb: COLORS.textMuted } };
    wsSummary.mergeCells(`B${r}:E${r}`);
    wsSummary.getCell(`B${r}`).value = pair[1];
    wsSummary.getCell(`B${r}`).font = { name: 'Calibri', size: 10, bold: true, color: { argb: COLORS.navy } };

    wsSummary.getCell(`F${r}`).value = pair[2];
    wsSummary.getCell(`F${r}`).font = { name: 'Calibri', size: 10, bold: true, color: { argb: COLORS.textMuted } };
    wsSummary.mergeCells(`G${r}:I${r}`);
    wsSummary.getCell(`G${r}`).value = pair[3];
    wsSummary.getCell(`G${r}`).font = { name: 'Calibri', size: 10, bold: true, color: { argb: COLORS.navy } };

    for (let c = 1; c <= 9; c++) {
      wsSummary.getCell(r, c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.subHeader } };
      wsSummary.getCell(r, c).border = thinBorder();
    }
  });

  // TABLE 1: Overall Summary
  let curRow = 7;
  wsSummary.mergeCells(`A${curRow}:I${curRow}`);
  wsSummary.getCell(`A${curRow}`).value = '1. OVERALL OUTPUT GST RECONCILIATION SUMMARY (LINKED TO MONTH-WISE SCHEDULE)';
  wsSummary.getCell(`A${curRow}`).font = { name: 'Calibri', size: 11, bold: true, color: { argb: COLORS.navy } };
  wsSummary.getRow(curRow).height = 24;
  curRow++;

  styleSourceHeaderRow(wsSummary, curRow, [
    'Particulars', 'Taxable Value (₹)', 'IGST (₹)', 'CGST (₹)', 'SGST (₹)', 'Cess (₹)', 'Total GST (₹)', 'Total Value (₹)', 'Reference Link',
  ]);
  curRow++;

  const booksSumRow = curRow;
  wsSummary.getRow(booksSumRow).height = 22;
  wsSummary.getCell(`A${booksSumRow}`).value = 'As per Books of Accounts (Zoho Invoices less Credit Notes)';
  wsSummary.getCell(`A${booksSumRow}`).font = { name: 'Calibri', size: 10, bold: true };
  wsSummary.getCell(`A${booksSumRow}`).border = thinBorder();
  setFormulaCell(wsSummary, `B${booksSumRow}`, `'GSTR 1 Vs Books'!B${monthTotalRow}`, result.booksTotals.taxable);
  setFormulaCell(wsSummary, `C${booksSumRow}`, `'GSTR 1 Vs Books'!C${monthTotalRow}`, result.booksTotals.igst);
  setFormulaCell(wsSummary, `D${booksSumRow}`, `'GSTR 1 Vs Books'!D${monthTotalRow}`, result.booksTotals.cgst);
  setFormulaCell(wsSummary, `E${booksSumRow}`, `'GSTR 1 Vs Books'!E${monthTotalRow}`, result.booksTotals.sgst);
  setFormulaCell(wsSummary, `F${booksSumRow}`, `'GSTR 1 Vs Books'!F${monthTotalRow}`, result.booksTotals.cess);
  setFormulaCell(wsSummary, `G${booksSumRow}`, `SUM(C${booksSumRow}:F${booksSumRow})`, result.booksTotals.totalTax, { bold: true });
  setFormulaCell(wsSummary, `H${booksSumRow}`, `B${booksSumRow}+G${booksSumRow}`, result.booksTotals.taxable + result.booksTotals.totalTax, { bold: true });
  setHyperlinkCell(wsSummary, `I${booksSumRow}`, 'Books_Invoices', 'A1', 'Books Invoices →');
  curRow++;

  const gstrSumRow = curRow;
  wsSummary.getRow(gstrSumRow).height = 22;
  wsSummary.getCell(`A${gstrSumRow}`).value = 'As per Consolidated GSTR-1 (B2B + B2C + EXP + B2BA + CDNR + CDNRA + CDNUR + CDNURA)';
  wsSummary.getCell(`A${gstrSumRow}`).font = { name: 'Calibri', size: 10, bold: true };
  wsSummary.getCell(`A${gstrSumRow}`).border = thinBorder();
  setFormulaCell(wsSummary, `B${gstrSumRow}`, `'GSTR 1 Vs Books'!G${monthTotalRow}`, result.gstr1Totals.taxable);
  setFormulaCell(wsSummary, `C${gstrSumRow}`, `'GSTR 1 Vs Books'!H${monthTotalRow}`, result.gstr1Totals.igst);
  setFormulaCell(wsSummary, `D${gstrSumRow}`, `'GSTR 1 Vs Books'!I${monthTotalRow}`, result.gstr1Totals.cgst);
  setFormulaCell(wsSummary, `E${gstrSumRow}`, `'GSTR 1 Vs Books'!J${monthTotalRow}`, result.gstr1Totals.sgst);
  setFormulaCell(wsSummary, `F${gstrSumRow}`, `'GSTR 1 Vs Books'!K${monthTotalRow}`, result.gstr1Totals.cess);
  setFormulaCell(wsSummary, `G${gstrSumRow}`, `SUM(C${gstrSumRow}:F${gstrSumRow})`, result.gstr1Totals.totalTax, { bold: true });
  setFormulaCell(wsSummary, `H${gstrSumRow}`, `B${gstrSumRow}+G${gstrSumRow}`, result.gstr1Totals.taxable + result.gstr1Totals.totalTax, { bold: true });
  setHyperlinkCell(wsSummary, `I${gstrSumRow}`, 'GSTR 1 Vs Books', 'A1', 'Month-wise Schedule →');
  curRow++;

  const diffSumRow = curRow;
  wsSummary.getRow(diffSumRow).height = 24;
  wsSummary.getCell(`A${diffSumRow}`).value = 'Net Difference (Books − GSTR-1)';
  wsSummary.getCell(`A${diffSumRow}`).font = { name: 'Calibri', size: 10, bold: true, color: { argb: COLORS.errRed } };
  wsSummary.getCell(`A${diffSumRow}`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.diffBand } };
  wsSummary.getCell(`A${diffSumRow}`).border = totalBorder();
  const diffCols = ['B', 'C', 'D', 'E', 'F', 'G', 'H'];
  const diffResultVals = [
    result.netDiff.taxable, result.netDiff.igst, result.netDiff.cgst, result.netDiff.sgst,
    result.netDiff.cess, result.netDiff.totalTax, result.netDiff.taxable + result.netDiff.totalTax,
  ];
  diffCols.forEach((col, idx) => {
    const cell = setFormulaCell(
      wsSummary,
      `${col}${diffSumRow}`,
      `${col}${booksSumRow}-${col}${gstrSumRow}`,
      diffResultVals[idx],
      { bold: true, fill: COLORS.diffBand, isDiff: true },
    );
    cell.border = totalBorder();
  });
  setHyperlinkCell(wsSummary, `I${diffSumRow}`, 'Invoice_Exceptions', 'A1', 'Audit Exceptions →');
  curRow += 2;

  // TABLE 2: Variance Bridge
  wsSummary.mergeCells(`A${curRow}:I${curRow}`);
  wsSummary.getCell(`A${curRow}`).value = '2. RECONCILIATION OF DIFFERENCE — REASON-WISE VARIANCE BRIDGE (LINKED TO INVOICE EXCEPTIONS)';
  wsSummary.getCell(`A${curRow}`).font = { name: 'Calibri', size: 11, bold: true, color: { argb: COLORS.navy } };
  wsSummary.getRow(curRow).height = 24;
  curRow++;

  styleSourceHeaderRow(wsSummary, curRow, [
    'Variance Reason Category', 'Doc Count', 'Taxable Diff (₹)', 'IGST Diff (₹)', 'CGST Diff (₹)', 'SGST Diff (₹)', 'Cess Diff (₹)', 'Total Tax Diff (₹)', 'Recommended CA Action',
  ]);
  curRow++;

  const bridgeStartRow = curRow;
  if (result.varianceBridge.length === 0) {
    wsSummary.mergeCells(`A${curRow}:I${curRow}`);
    wsSummary.getCell(`A${curRow}`).value = 'Fully Reconciled — Zero discrepancies identified between Zoho Books and Consolidated GSTR-1.';
    wsSummary.getCell(`A${curRow}`).font = { name: 'Calibri', size: 10, bold: true, color: { argb: COLORS.okGreen } };
    wsSummary.getCell(`A${curRow}`).alignment = { horizontal: 'center', vertical: 'middle' };
    wsSummary.getCell(`A${curRow}`).border = thinBorder();
    curRow++;
  } else {
    result.varianceBridge.forEach((b, i) => {
      const r = curRow;
      wsSummary.getRow(r).height = 28;
      const fill = i % 2 === 1 ? COLORS.zebra : undefined;
      const cA = wsSummary.getCell(`A${r}`);
      cA.value = b.reasonLabel;
      cA.font = { name: 'Calibri', size: 10, bold: true, color: { argb: COLORS.textDark } };
      cA.border = thinBorder();
      if (fill) cA.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fill } };

      setFormulaCell(wsSummary, `B${r}`, `COUNTIF(Invoice_Exceptions!$Q$${exStartRow}:$Q$${exEndRow},A${r})`, b.count, { numFmt: INT_FMT, fill });
      setFormulaCell(wsSummary, `C${r}`, `SUMIFS(Invoice_Exceptions!$K$${exStartRow}:$K$${exEndRow},Invoice_Exceptions!$Q$${exStartRow}:$Q$${exEndRow},A${r})`, b.taxableImpact, { isDiff: true, fill });
      setFormulaCell(wsSummary, `D${r}`, `SUMIFS(Invoice_Exceptions!$L$${exStartRow}:$L$${exEndRow},Invoice_Exceptions!$Q$${exStartRow}:$Q$${exEndRow},A${r})`, b.igstImpact, { isDiff: true, fill });
      setFormulaCell(wsSummary, `E${r}`, `SUMIFS(Invoice_Exceptions!$M$${exStartRow}:$M$${exEndRow},Invoice_Exceptions!$Q$${exStartRow}:$Q$${exEndRow},A${r})`, b.cgstImpact, { isDiff: true, fill });
      setFormulaCell(wsSummary, `F${r}`, `SUMIFS(Invoice_Exceptions!$N$${exStartRow}:$N$${exEndRow},Invoice_Exceptions!$Q$${exStartRow}:$Q$${exEndRow},A${r})`, b.sgstImpact, { isDiff: true, fill });
      setFormulaCell(wsSummary, `G${r}`, `SUMIFS(Invoice_Exceptions!$O$${exStartRow}:$O$${exEndRow},Invoice_Exceptions!$Q$${exStartRow}:$Q$${exEndRow},A${r})`, b.cessImpact, { isDiff: true, fill });
      setFormulaCell(wsSummary, `H${r}`, `SUM(D${r}:G${r})`, b.totalTaxImpact, { bold: true, isDiff: true, fill });

      const cI = wsSummary.getCell(`I${r}`);
      cI.value = b.recommendedAction;
      cI.font = { name: 'Calibri', size: 9, color: { argb: COLORS.textMuted } };
      cI.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
      cI.border = thinBorder();
      if (fill) cI.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fill } };
      curRow++;
    });

    const bridgeEndRow = curRow - 1;
    wsSummary.getRow(curRow).height = 24;
    wsSummary.getCell(`A${curRow}`).value = 'TOTAL EXPLAINED VARIANCE';
    wsSummary.getCell(`A${curRow}`).font = { name: 'Calibri', size: 10, bold: true };
    wsSummary.getCell(`A${curRow}`).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: COLORS.totalRow } };
    wsSummary.getCell(`A${curRow}`).border = totalBorder();

    const bTotalVals = [
      result.varianceBridge.reduce((s, b) => s + b.count, 0),
      result.varianceBridge.reduce((s, b) => s + b.taxableImpact, 0),
      result.varianceBridge.reduce((s, b) => s + b.igstImpact, 0),
      result.varianceBridge.reduce((s, b) => s + b.cgstImpact, 0),
      result.varianceBridge.reduce((s, b) => s + b.sgstImpact, 0),
      result.varianceBridge.reduce((s, b) => s + b.cessImpact, 0),
      result.varianceBridge.reduce((s, b) => s + b.totalTaxImpact, 0),
    ];
    ['B', 'C', 'D', 'E', 'F', 'G', 'H'].forEach((col, idx) => {
      const cell = setFormulaCell(
        wsSummary,
        `${col}${curRow}`,
        `SUM(${col}${bridgeStartRow}:${col}${bridgeEndRow})`,
        bTotalVals[idx],
        { bold: true, fill: COLORS.totalRow, numFmt: idx === 0 ? INT_FMT : INR_FMT, isDiff: idx > 0 },
      );
      cell.border = totalBorder();
    });
    setHyperlinkCell(wsSummary, `I${curRow}`, 'Invoice_Exceptions', 'A1', 'View Detailed Exception Register →');
    curRow++;
  }

  curRow++;

  // TABLE 3: Section Breakdown (now includes EXP & CDNUR!)
  wsSummary.mergeCells(`A${curRow}:I${curRow}`);
  wsSummary.getCell(`A${curRow}`).value = '3. SECTION-WISE BREAKDOWN & WORKING PAPER INDEX (SOURCE DATA LINKS)';
  wsSummary.getCell(`A${curRow}`).font = { name: 'Calibri', size: 11, bold: true, color: { argb: COLORS.navy } };
  wsSummary.getRow(curRow).height = 24;
  curRow++;

  styleSourceHeaderRow(wsSummary, curRow, [
    'Supply Category / Source Tab', 'Books Taxable (₹)', 'Books Total Tax (₹)', 'GSTR-1 Taxable (₹)', 'GSTR-1 Total Tax (₹)', 'Diff Taxable (₹)', 'Diff Total Tax (₹)', 'Audit Notes', 'Go To Source',
  ]);
  curRow++;

  result.categoryBreakdown.forEach((cat, i) => {
    const r = curRow;
    wsSummary.getRow(r).height = 22;
    const fill = i % 2 === 1 ? COLORS.zebra : undefined;
    const cA = wsSummary.getCell(`A${r}`);
    cA.value = cat.category;
    cA.font = { name: 'Calibri', size: 10, bold: true };
    cA.border = thinBorder();
    if (fill) cA.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fill } };

    let gTaxableFormula = String(cat.gstr1.taxable);
    let gTaxFormula = String(cat.gstr1.totalTax);
    if (cat.sourceSheet === 'GSTR1_B2B') {
      gTaxableFormula = `GSTR1_B2B!I${b2bTotalRow}`;
      gTaxFormula = `GSTR1_B2B!N${b2bTotalRow}`;
    } else if (cat.sourceSheet === 'GSTR1_B2BA') {
      gTaxableFormula = `GSTR1_B2BA!K${b2baTotalRow}`;
      gTaxFormula = `SUM(GSTR1_B2BA!L${b2baTotalRow}:O${b2baTotalRow})`;
    } else if (cat.sourceSheet === 'GSTR1_EXP') {
      gTaxableFormula = `GSTR1_EXP!I${expTotalRow}`;
      gTaxFormula = `GSTR1_EXP!N${expTotalRow}`;
    } else if (cat.sourceSheet === 'GSTR1_B2C') {
      gTaxableFormula = `GSTR1_B2C!E${b2cTotalRow}`;
      gTaxFormula = `GSTR1_B2C!J${b2cTotalRow}`;
    } else if (cat.sourceSheet === 'GSTR1_CDNR') {
      gTaxableFormula = `GSTR1_CDNR!I${cdnrTotalRow}`;
      gTaxFormula = `GSTR1_CDNR!N${cdnrTotalRow}`;
    } else if (cat.sourceSheet === 'GSTR1_CDNRA') {
      gTaxableFormula = `GSTR1_CDNRA!K${cdnraTotalRow}`;
      gTaxFormula = `SUM(GSTR1_CDNRA!L${cdnraTotalRow}:O${cdnraTotalRow})`;
    } else if (cat.sourceSheet === 'GSTR1_CDNUR') {
      gTaxableFormula = `GSTR1_CDNUR!I${cdnurTotalRow}`;
      gTaxFormula = `GSTR1_CDNUR!N${cdnurTotalRow}`;
    } else if (cat.sourceSheet === 'GSTR1_CDNURA') {
      gTaxableFormula = `GSTR1_CDNURA!K${cdnuraTotalRow}`;
      gTaxFormula = `SUM(GSTR1_CDNURA!L${cdnuraTotalRow}:O${cdnuraTotalRow})`;
    }

    const bCellT = wsSummary.getCell(`B${r}`);
    bCellT.value = cat.books.taxable;
    bCellT.numFmt = INR_FMT;
    bCellT.alignment = { horizontal: 'right', vertical: 'middle' };
    bCellT.font = { name: 'Calibri', size: 10 };
    bCellT.border = thinBorder();
    if (fill) bCellT.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fill } };

    const bCellG = wsSummary.getCell(`C${r}`);
    bCellG.value = cat.books.totalTax;
    bCellG.numFmt = INR_FMT;
    bCellG.alignment = { horizontal: 'right', vertical: 'middle' };
    bCellG.font = { name: 'Calibri', size: 10 };
    bCellG.border = thinBorder();
    if (fill) bCellG.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fill } };

    setFormulaCell(wsSummary, `D${r}`, gTaxableFormula, cat.gstr1.taxable, { fill });
    setFormulaCell(wsSummary, `E${r}`, gTaxFormula, cat.gstr1.totalTax, { fill });
    setFormulaCell(wsSummary, `F${r}`, `B${r}-D${r}`, cat.diff.taxable, { isDiff: true, fill });
    setFormulaCell(wsSummary, `G${r}`, `C${r}-E${r}`, cat.diff.totalTax, { isDiff: true, fill });

    const cH = wsSummary.getCell(`H${r}`);
    cH.value = cat.remarks;
    cH.font = { name: 'Calibri', size: 9, color: { argb: COLORS.textMuted } };
    cH.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
    cH.border = thinBorder();
    if (fill) cH.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: fill } };

    setHyperlinkCell(wsSummary, `I${r}`, cat.sourceSheet, 'A1', `Open ${cat.sourceSheet} →`);
    curRow++;
  });

  // HSN Cross-Check row
  const hsnRowIdx = curRow;
  wsSummary.getRow(hsnRowIdx).height = 22;
  wsSummary.getCell(`A${hsnRowIdx}`).value = 'HSN Summary Cross-Check (Books HSN vs GSTR-1 HSN)';
  wsSummary.getCell(`A${hsnRowIdx}`).font = { name: 'Calibri', size: 10, bold: true };
  wsSummary.getCell(`A${hsnRowIdx}`).border = thinBorder();
  const hsnBooksTaxable = result.hsnComparison.reduce((s, h) => s + h.booksTaxable, 0);
  const hsnBooksTax = result.hsnComparison.reduce((s, h) => s + h.booksTotalTax, 0);
  const hsnGstrTaxable = result.hsnComparison.reduce((s, h) => s + h.gstrTaxable, 0);
  const hsnGstrTax = result.hsnComparison.reduce((s, h) => s + h.gstrTotalTax, 0);
  setFormulaCell(wsSummary, `B${hsnRowIdx}`, `GSTR1_HSN!C${hsnTotalRow}`, hsnBooksTaxable);
  setFormulaCell(wsSummary, `C${hsnRowIdx}`, `GSTR1_HSN!D${hsnTotalRow}`, hsnBooksTax);
  setFormulaCell(wsSummary, `D${hsnRowIdx}`, `GSTR1_HSN!E${hsnTotalRow}`, hsnGstrTaxable);
  setFormulaCell(wsSummary, `E${hsnRowIdx}`, `GSTR1_HSN!J${hsnTotalRow}`, hsnGstrTax);
  setFormulaCell(wsSummary, `F${hsnRowIdx}`, `B${hsnRowIdx}-D${hsnRowIdx}`, round2(hsnBooksTaxable - hsnGstrTaxable), { isDiff: true });
  setFormulaCell(wsSummary, `G${hsnRowIdx}`, `C${hsnRowIdx}-E${hsnRowIdx}`, round2(hsnBooksTax - hsnGstrTax), { isDiff: true });
  wsSummary.getCell(`H${hsnRowIdx}`).value = `${result.hsnComparison.filter((h) => h.status !== 'Matched').length} HSN code(s) with variance`;
  wsSummary.getCell(`H${hsnRowIdx}`).font = { name: 'Calibri', size: 9, color: { argb: COLORS.textMuted } };
  wsSummary.getCell(`H${hsnRowIdx}`).border = thinBorder();
  setHyperlinkCell(wsSummary, `I${hsnRowIdx}`, 'GSTR1_HSN', 'A1', 'Open GSTR1_HSN →');
  curRow += 2;

  // TABLE 4: Complete Tab Directory
  wsSummary.mergeCells(`A${curRow}:I${curRow}`);
  wsSummary.getCell(`A${curRow}`).value = '4. COMPLETE WORKING PAPER TAB DIRECTORY';
  wsSummary.getCell(`A${curRow}`).font = { name: 'Calibri', size: 11, bold: true, color: { argb: COLORS.navy } };
  wsSummary.getRow(curRow).height = 22;
  curRow++;

  const directoryItems: Array<[string, string, string]> = [
    ['GSTR 1 Vs Books', 'Month-wise Taxable, IGST, CGST, SGST, Cess schedule with live SUMIFS formulas', 'Open Schedule →'],
    ['Invoice_Exceptions', 'Invoice, Export & Credit Note level reconciliation differences, timing shifts & CA remarks', 'Open Exceptions →'],
    [
      'Books_Invoices',
      `Normalized Zoho Output Invoices — B2B, B2C & Export (${result.booksInvoices.length} active${result.stats.excludedVoidInvoices > 0 ? `, ${result.stats.excludedVoidInvoices} void/cancelled excluded` : ''})`,
      'Open Source →',
    ],
    [
      'Books_Credit_Notes',
      `Normalized Zoho Credit Notes — CDNR & CDNUR (${result.booksCreditNotes.length} active${result.stats.excludedVoidCN > 0 ? `, ${result.stats.excludedVoidCN} void/cancelled excluded` : ''})`,
      'Open Source →',
    ],
    ['GSTR1_B2B', `Consolidated GSTR-1 B2B Invoices (${result.gstrB2B.length} records)`, 'Open Source →'],
    ['GSTR1_B2C', `Consolidated GSTR-1 B2C Summary (${result.gstrB2C.length} records)`, 'Open Source →'],
    ['GSTR1_EXP', `Consolidated GSTR-1 Export Invoices WPAY/WOPAY (${result.gstrEXP.length} records)`, 'Open Source →'],
    ['GSTR1_B2BA', `Consolidated GSTR-1 B2B Amendments with Net Impact (${result.gstrB2BA.length} records)`, 'Open Source →'],
    ['GSTR1_CDNR', `Consolidated GSTR-1 Registered Credit / Debit Notes (${result.gstrCDNR.length} records)`, 'Open Source →'],
    ['GSTR1_CDNRA', `Consolidated GSTR-1 Registered CN Amendments with Net Impact (${result.gstrCDNRA.length} records)`, 'Open Source →'],
    ['GSTR1_CDNUR', `Consolidated GSTR-1 Unregistered & Export Credit / Debit Notes (${result.gstrCDNUR.length} records)`, 'Open Source →'],
    ['GSTR1_CDNURA', `Consolidated GSTR-1 Unregistered CN Amendments with Net Impact (${result.gstrCDNURA.length} records)`, 'Open Source →'],
    ['GSTR1_HSN', `GSTR-1 HSN Summary vs Books HSN Cross-Check (${result.hsnComparison.length} HSN codes)`, 'Open Source →'],
  ];

  directoryItems.forEach(([sheet, desc, linkLabel], idx) => {
    const r = curRow + idx;
    wsSummary.getRow(r).height = 20;
    wsSummary.getCell(`A${r}`).value = sheet;
    wsSummary.getCell(`A${r}`).font = { name: 'Calibri', size: 10, bold: true };
    wsSummary.getCell(`A${r}`).border = thinBorder();
    wsSummary.mergeCells(`B${r}:H${r}`);
    wsSummary.getCell(`B${r}`).value = desc;
    wsSummary.getCell(`B${r}`).font = { name: 'Calibri', size: 9.5, color: { argb: COLORS.textMuted } };
    for (let c = 2; c <= 8; c++) wsSummary.getCell(r, c).border = thinBorder();
    setHyperlinkCell(wsSummary, `I${r}`, sheet, 'A1', linkLabel);
  });

  wsSummary.columns = [
    { width: 44 },
    { width: 17 },
    { width: 15 },
    { width: 15 },
    { width: 15 },
    { width: 14 },
    { width: 16 },
    { width: 17 },
    { width: 34 },
  ];
  wsSummary.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };

  const buffer = await wb.xlsx.writeBuffer();
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const safeClient = (result.meta.clientName || 'Client').replace(/[^a-zA-Z0-9]+/g, '_').slice(0, 32);
  const safeFy = (result.meta.financialYear || 'FY').replace(/[^a-zA-Z0-9-]+/g, '_');
  const fileName = `GST_Output_Reconciliation_${safeClient}_${safeFy}.xlsx`;

  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = fileName;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  setTimeout(() => URL.revokeObjectURL(url), 4000);
}
