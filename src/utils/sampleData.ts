import * as XLSX from 'xlsx';
import type { EngagementMeta, RawWorkbookState } from '../types/gst';

export const INITIAL_ENGAGEMENT_META: EngagementMeta = {
  clientName: '',
  gstin: '',
  financialYear: 'FY 2025-26',
  preparedBy: '',
  designation: '',
  firmName: '',
  tolerance: 1,
  asOnDate: new Date().toISOString().slice(0, 10),
};

export const SAMPLE_ENGAGEMENT_META: EngagementMeta = {
  clientName: 'Apex Precision Components Pvt. Ltd.',
  gstin: '27AABCA8942K1Z3',
  financialYear: 'FY 2025-26',
  preparedBy: '',
  designation: '',
  firmName: '',
  tolerance: 1,
  asOnDate: new Date().toISOString().slice(0, 10),
};

interface SampleInvoiceSpec {
  invNo: string;
  date: string;
  returnMonth: string;
  gstin: string;
  customer: string;
  pos: string;
  gstTreatment: 'Registered Business' | 'Consumer' | 'Overseas (WPAY)' | 'Overseas (WOPAY)';
  shippingBillNo?: string;
  portCode?: string;
  isInterstate: boolean;
  lines: Array<{ hsn: string; desc: string; rate: number; taxable: number; cess?: number }>;
  gstrBehavior?: 'MATCH' | 'OMITTED' | 'TIMING_NEXT_MONTH' | 'TAX_HEAD_SWAP' | 'VALUE_DIFF' | 'AMENDED_B2BA';
  gstrMonthOverride?: string;
}

const SAMPLE_CUSTOMERS = [
  { name: 'Bharat Forge & Mobility Ltd', gstin: '27AAACB1245E1Z5', pos: '27-Maharashtra' },
  { name: 'Titan Industrial Systems Pvt Ltd', gstin: '29AABCT7821K1Z8', pos: '29-Karnataka' },
  { name: 'Larsen Precision Automation Ltd', gstin: '24AAACL4419R1Z2', pos: '24-Gujarat' },
  { name: 'Sahyadri Engineering Works LLP', gstin: '27ABAFS9012M1Z9', pos: '27-Maharashtra' },
  { name: 'Southern CNC Robotics Pvt Ltd', gstin: '33AADCS5532L1Z4', pos: '33-Tamil Nadu' },
  { name: 'Deccan Hydraulic Solutions Pvt Ltd', gstin: '36AAECD3318P1Z1', pos: '36-Telangana' },
];

const SAMPLE_HSN = [
  { hsn: '84834000', desc: 'Precision Helical Gears & Shafts', rate: 18 },
  { hsn: '85044090', desc: 'Industrial Servo Power Inverters', rate: 18 },
  { hsn: '73181500', desc: 'High-Tensile Alloy Fasteners', rate: 18 },
  { hsn: '998719', desc: 'CNC Calibration & AMC Services', rate: 18 },
];

export function buildSampleDatasets(): {
  meta: EngagementMeta;
  invoicesWb: RawWorkbookState;
  creditNotesWb: RawWorkbookState;
  gstrWb: RawWorkbookState;
} {
  const specs: SampleInvoiceSpec[] = [
    // Apr-25
    { invNo: 'APC/25-26/001', date: '2025-04-06', returnMonth: 'Apr-25', gstin: SAMPLE_CUSTOMERS[0].gstin, customer: SAMPLE_CUSTOMERS[0].name, pos: SAMPLE_CUSTOMERS[0].pos, gstTreatment: 'Registered Business', isInterstate: false, lines: [{ hsn: '84834000', desc: SAMPLE_HSN[0].desc, rate: 18, taxable: 245000 }, { hsn: '73181500', desc: SAMPLE_HSN[2].desc, rate: 18, taxable: 38000 }], gstrBehavior: 'MATCH' },
    { invNo: 'APC/25-26/002', date: '2025-04-14', returnMonth: 'Apr-25', gstin: SAMPLE_CUSTOMERS[1].gstin, customer: SAMPLE_CUSTOMERS[1].name, pos: SAMPLE_CUSTOMERS[1].pos, gstTreatment: 'Registered Business', isInterstate: true, lines: [{ hsn: '85044090', desc: SAMPLE_HSN[1].desc, rate: 18, taxable: 410000 }], gstrBehavior: 'MATCH' },
    { invNo: 'APC/25-26/003', date: '2025-04-22', returnMonth: 'Apr-25', gstin: '', customer: 'Walk-in Retail Workshop Pune', pos: '27-Maharashtra', gstTreatment: 'Consumer', isInterstate: false, lines: [{ hsn: '73181500', desc: SAMPLE_HSN[2].desc, rate: 18, taxable: 42500 }], gstrBehavior: 'MATCH' },
    // May-25 (includes Export WOPAY under LUT!)
    { invNo: 'APC/25-26/004', date: '2025-05-08', returnMonth: 'May-25', gstin: SAMPLE_CUSTOMERS[2].gstin, customer: SAMPLE_CUSTOMERS[2].name, pos: SAMPLE_CUSTOMERS[2].pos, gstTreatment: 'Registered Business', isInterstate: true, lines: [{ hsn: '84834000', desc: SAMPLE_HSN[0].desc, rate: 18, taxable: 325000 }], gstrBehavior: 'MATCH' },
    { invNo: 'EXP/25-26/001', date: '2025-05-16', returnMonth: 'May-25', gstin: '', customer: 'RheinMetall Precision GmbH (Germany)', pos: 'Outside India', gstTreatment: 'Overseas (WOPAY)', shippingBillNo: 'SB-8941201', portCode: 'INNSA1', isInterstate: true, lines: [{ hsn: '84834000', desc: SAMPLE_HSN[0].desc, rate: 0, taxable: 680000 }], gstrBehavior: 'MATCH' },
    { invNo: 'APC/25-26/005', date: '2025-05-19', returnMonth: 'May-25', gstin: SAMPLE_CUSTOMERS[3].gstin, customer: SAMPLE_CUSTOMERS[3].name, pos: SAMPLE_CUSTOMERS[3].pos, gstTreatment: 'Registered Business', isInterstate: false, lines: [{ hsn: '998719', desc: SAMPLE_HSN[3].desc, rate: 18, taxable: 165000 }], gstrBehavior: 'MATCH' },
    // Jun-25 (includes B2BA Amended Invoice!)
    { invNo: 'APC/25-26/007', date: '2025-06-05', returnMonth: 'Jun-25', gstin: SAMPLE_CUSTOMERS[4].gstin, customer: SAMPLE_CUSTOMERS[4].name, pos: SAMPLE_CUSTOMERS[4].pos, gstTreatment: 'Registered Business', isInterstate: true, lines: [{ hsn: '85044090', desc: SAMPLE_HSN[1].desc, rate: 18, taxable: 520000 }], gstrBehavior: 'AMENDED_B2BA', gstrMonthOverride: 'Aug-25' },
    { invNo: 'APC/25-26/008', date: '2025-06-18', returnMonth: 'Jun-25', gstin: SAMPLE_CUSTOMERS[0].gstin, customer: SAMPLE_CUSTOMERS[0].name, pos: SAMPLE_CUSTOMERS[0].pos, gstTreatment: 'Registered Business', isInterstate: false, lines: [{ hsn: '84834000', desc: SAMPLE_HSN[0].desc, rate: 18, taxable: 290000 }], gstrBehavior: 'MATCH' },
    // Jul-25 (Timing Difference + Export WPAY with IGST!)
    { invNo: 'APC/25-26/009', date: '2025-07-11', returnMonth: 'Jul-25', gstin: SAMPLE_CUSTOMERS[5].gstin, customer: SAMPLE_CUSTOMERS[5].name, pos: SAMPLE_CUSTOMERS[5].pos, gstTreatment: 'Registered Business', isInterstate: true, lines: [{ hsn: '84834000', desc: SAMPLE_HSN[0].desc, rate: 18, taxable: 380000 }], gstrBehavior: 'MATCH' },
    { invNo: 'EXP/25-26/002', date: '2025-07-21', returnMonth: 'Jul-25', gstin: '', customer: 'Nordic Drives AB (Sweden)', pos: 'Outside India', gstTreatment: 'Overseas (WPAY)', shippingBillNo: 'SB-9104432', portCode: 'INNSA1', isInterstate: true, lines: [{ hsn: '85044090', desc: SAMPLE_HSN[1].desc, rate: 18, taxable: 450000 }], gstrBehavior: 'MATCH' },
    { invNo: 'APC/25-26/010', date: '2025-07-31', returnMonth: 'Jul-25', gstin: SAMPLE_CUSTOMERS[1].gstin, customer: SAMPLE_CUSTOMERS[1].name, pos: SAMPLE_CUSTOMERS[1].pos, gstTreatment: 'Registered Business', isInterstate: true, lines: [{ hsn: '85044090', desc: SAMPLE_HSN[1].desc, rate: 18, taxable: 215000 }], gstrBehavior: 'TIMING_NEXT_MONTH', gstrMonthOverride: 'Aug-25' },
    // Aug-25
    { invNo: 'APC/25-26/011', date: '2025-08-12', returnMonth: 'Aug-25', gstin: SAMPLE_CUSTOMERS[3].gstin, customer: SAMPLE_CUSTOMERS[3].name, pos: SAMPLE_CUSTOMERS[3].pos, gstTreatment: 'Registered Business', isInterstate: false, lines: [{ hsn: '73181500', desc: SAMPLE_HSN[2].desc, rate: 18, taxable: 195000 }, { hsn: '998719', desc: SAMPLE_HSN[3].desc, rate: 18, taxable: 75000 }], gstrBehavior: 'MATCH' },
    { invNo: 'APC/25-26/012', date: '2025-08-24', returnMonth: 'Aug-25', gstin: '', customer: 'Direct Retail Counter MH', pos: '27-Maharashtra', gstTreatment: 'Consumer', isInterstate: false, lines: [{ hsn: '73181500', desc: SAMPLE_HSN[2].desc, rate: 18, taxable: 54000 }], gstrBehavior: 'MATCH' },
    // Sep-25 (Tax Head Swap!)
    { invNo: 'APC/25-26/013', date: '2025-09-09', returnMonth: 'Sep-25', gstin: SAMPLE_CUSTOMERS[2].gstin, customer: SAMPLE_CUSTOMERS[2].name, pos: SAMPLE_CUSTOMERS[2].pos, gstTreatment: 'Registered Business', isInterstate: true, lines: [{ hsn: '84834000', desc: SAMPLE_HSN[0].desc, rate: 18, taxable: 310000 }], gstrBehavior: 'TAX_HEAD_SWAP' },
    { invNo: 'APC/25-26/014', date: '2025-09-21', returnMonth: 'Sep-25', gstin: SAMPLE_CUSTOMERS[0].gstin, customer: SAMPLE_CUSTOMERS[0].name, pos: SAMPLE_CUSTOMERS[0].pos, gstTreatment: 'Registered Business', isInterstate: false, lines: [{ hsn: '85044090', desc: SAMPLE_HSN[1].desc, rate: 18, taxable: 460000 }], gstrBehavior: 'MATCH' },
    // Oct-25 (includes unfiled Commercial Invoice APC/25-26/020-COMM nullified by unfiled CN/25-26/004!)
    { invNo: 'APC/25-26/015', date: '2025-10-10', returnMonth: 'Oct-25', gstin: SAMPLE_CUSTOMERS[4].gstin, customer: SAMPLE_CUSTOMERS[4].name, pos: SAMPLE_CUSTOMERS[4].pos, gstTreatment: 'Registered Business', isInterstate: true, lines: [{ hsn: '84834000', desc: SAMPLE_HSN[0].desc, rate: 18, taxable: 390000 }], gstrBehavior: 'MATCH' },
    { invNo: 'APC/25-26/016', date: '2025-10-25', returnMonth: 'Oct-25', gstin: SAMPLE_CUSTOMERS[5].gstin, customer: SAMPLE_CUSTOMERS[5].name, pos: SAMPLE_CUSTOMERS[5].pos, gstTreatment: 'Registered Business', isInterstate: true, lines: [{ hsn: '998719', desc: SAMPLE_HSN[3].desc, rate: 18, taxable: 145000 }], gstrBehavior: 'MATCH' },
    { invNo: 'APC/25-26/020-COMM', date: '2025-10-27', returnMonth: 'Oct-25', gstin: SAMPLE_CUSTOMERS[3].gstin, customer: SAMPLE_CUSTOMERS[3].name, pos: SAMPLE_CUSTOMERS[3].pos, gstTreatment: 'Registered Business', isInterstate: false, lines: [{ hsn: '84834000', desc: SAMPLE_HSN[0].desc, rate: 18, taxable: 90000 }], gstrBehavior: 'OMITTED' },
    // Nov-25 (Value Mismatch!)
    { invNo: 'APC/25-26/017', date: '2025-11-14', returnMonth: 'Nov-25', gstin: SAMPLE_CUSTOMERS[1].gstin, customer: SAMPLE_CUSTOMERS[1].name, pos: SAMPLE_CUSTOMERS[1].pos, gstTreatment: 'Registered Business', isInterstate: true, lines: [{ hsn: '85044090', desc: SAMPLE_HSN[1].desc, rate: 18, taxable: 285000 }], gstrBehavior: 'VALUE_DIFF' },
    { invNo: 'APC/25-26/018', date: '2025-11-22', returnMonth: 'Nov-25', gstin: '', customer: 'Retail Sales Karnataka', pos: '29-Karnataka', gstTreatment: 'Consumer', isInterstate: true, lines: [{ hsn: '73181500', desc: SAMPLE_HSN[2].desc, rate: 18, taxable: 68000 }], gstrBehavior: 'MATCH' },
    // Dec-25 (Omitted Export WPAY Invoice!)
    { invNo: 'APC/25-26/019', date: '2025-12-07', returnMonth: 'Dec-25', gstin: SAMPLE_CUSTOMERS[0].gstin, customer: SAMPLE_CUSTOMERS[0].name, pos: SAMPLE_CUSTOMERS[0].pos, gstTreatment: 'Registered Business', isInterstate: false, lines: [{ hsn: '84834000', desc: SAMPLE_HSN[0].desc, rate: 18, taxable: 510000 }], gstrBehavior: 'MATCH' },
    { invNo: 'EXP/25-26/003', date: '2025-12-22', returnMonth: 'Dec-25', gstin: '', customer: 'Alpine Robotics AG (Switzerland)', pos: 'Outside India', gstTreatment: 'Overseas (WPAY)', shippingBillNo: 'SB-9421108', portCode: 'INBOM4', isInterstate: true, lines: [{ hsn: '84834000', desc: SAMPLE_HSN[0].desc, rate: 18, taxable: 220000 }], gstrBehavior: 'OMITTED' },
    // Jan-26 (B2C Variance)
    { invNo: 'APC/25-26/021', date: '2026-01-11', returnMonth: 'Jan-26', gstin: SAMPLE_CUSTOMERS[2].gstin, customer: SAMPLE_CUSTOMERS[2].name, pos: SAMPLE_CUSTOMERS[2].pos, gstTreatment: 'Registered Business', isInterstate: true, lines: [{ hsn: '85044090', desc: SAMPLE_HSN[1].desc, rate: 18, taxable: 430000 }], gstrBehavior: 'MATCH' },
    { invNo: 'APC/25-26/022', date: '2026-01-23', returnMonth: 'Jan-26', gstin: '', customer: 'Unregistered Direct Buyer MH', pos: '27-Maharashtra', gstTreatment: 'Consumer', isInterstate: false, lines: [{ hsn: '73181500', desc: SAMPLE_HSN[2].desc, rate: 18, taxable: 72000 }], gstrBehavior: 'VALUE_DIFF' },
    // Feb-26
    { invNo: 'APC/25-26/023', date: '2026-02-09', returnMonth: 'Feb-26', gstin: SAMPLE_CUSTOMERS[4].gstin, customer: SAMPLE_CUSTOMERS[4].name, pos: SAMPLE_CUSTOMERS[4].pos, gstTreatment: 'Registered Business', isInterstate: true, lines: [{ hsn: '84834000', desc: SAMPLE_HSN[0].desc, rate: 18, taxable: 365000 }], gstrBehavior: 'MATCH' },
    { invNo: 'APC/25-26/024', date: '2026-02-20', returnMonth: 'Feb-26', gstin: SAMPLE_CUSTOMERS[5].gstin, customer: SAMPLE_CUSTOMERS[5].name, pos: SAMPLE_CUSTOMERS[5].pos, gstTreatment: 'Registered Business', isInterstate: true, lines: [{ hsn: '73181500', desc: SAMPLE_HSN[2].desc, rate: 18, taxable: 180000 }], gstrBehavior: 'MATCH' },
    // Mar-26 (Omitted B2B Invoice)
    { invNo: 'APC/25-26/025', date: '2026-03-14', returnMonth: 'Mar-26', gstin: SAMPLE_CUSTOMERS[0].gstin, customer: SAMPLE_CUSTOMERS[0].name, pos: SAMPLE_CUSTOMERS[0].pos, gstTreatment: 'Registered Business', isInterstate: false, lines: [{ hsn: '84834000', desc: SAMPLE_HSN[0].desc, rate: 18, taxable: 590000 }], gstrBehavior: 'MATCH' },
    { invNo: 'APC/25-26/026', date: '2026-03-29', returnMonth: 'Mar-26', gstin: SAMPLE_CUSTOMERS[2].gstin, customer: SAMPLE_CUSTOMERS[2].name, pos: SAMPLE_CUSTOMERS[2].pos, gstTreatment: 'Registered Business', isInterstate: true, lines: [{ hsn: '85044090', desc: SAMPLE_HSN[1].desc, rate: 18, taxable: 175000 }], gstrBehavior: 'OMITTED' },
  ];

  const zohoInvoiceHeaders = [
    'Invoice Number', 'Invoice Date', 'Invoice Status', 'Customer Name', 'GST Treatment',
    'GST Identification Number (GSTIN)', 'Place of Supply', 'Shipping Bill Number', 'HSN/SAC',
    'Tax %', 'Item Total', 'IGST', 'CGST', 'SGST', 'Cess', 'Invoice Total',
  ];
  const zohoInvoiceRows: Record<string, unknown>[] = [
    // Void row appearing BEFORE the valid Paid rows of the SAME invoice number APC/25-26/001:
    // Only this Void row must be excluded while the valid Paid rows below are preserved and reconciled.
    {
      'Invoice Number': 'APC/25-26/001',
      'Invoice Date': '2025-04-05',
      'Invoice Status': 'Void',
      'Customer Name': SAMPLE_CUSTOMERS[0].name,
      'GST Treatment': 'Registered Business',
      'GST Identification Number (GSTIN)': SAMPLE_CUSTOMERS[0].gstin,
      'Place of Supply': SAMPLE_CUSTOMERS[0].pos,
      'Shipping Bill Number': '',
      'HSN/SAC': '84834000',
      'Tax %': 18,
      'Item Total': 245000,
      IGST: 0,
      CGST: 22050,
      SGST: 22050,
      Cess: 0,
      'Invoice Total': 289100,
    },
  ];

  const b2bHeaders = [
    'GSTIN/UIN of Recipient', 'Receiver Name', 'Invoice Number', 'Invoice date',
    'Return Period', 'Invoice Value', 'Place Of Supply', 'Rate',
    'Taxable Value', 'Integrated Tax', 'Central Tax', 'State/UT Tax', 'Cess',
  ];
  const b2bRows: Record<string, unknown>[] = [];

  const b2cHeaders = [
    'Return Period', 'Place Of Supply', 'Rate', 'Taxable Value',
    'Integrated Tax', 'Central Tax', 'State/UT Tax', 'Cess',
  ];
  const b2cRows: Record<string, unknown>[] = [];

  const expHeaders = [
    'Export Type', 'Invoice Number', 'Invoice date', 'Return Period', 'Invoice Value',
    'Port Code', 'Shipping Bill Number', 'Rate', 'Taxable Value', 'Integrated Tax', 'Cess',
  ];
  const expRows: Record<string, unknown>[] = [];

  const b2baHeaders = [
    'GSTIN/UIN of Recipient', 'Receiver Name', 'Original Invoice Number', 'Original Invoice Date',
    'Revised Invoice Number', 'Revised Invoice Date', 'Return Period', 'Place Of Supply',
    'Rate', 'Taxable Value', 'Integrated Tax', 'Central Tax', 'State/UT Tax', 'Cess', 'Invoice Value',
  ];
  const b2baRows: Record<string, unknown>[] = [];

  const hsnTotals = new Map<string, { hsn: string; desc: string; rate: number; qty: number; taxable: number; igst: number; cgst: number; sgst: number; cess: number }>();

  const addHsn = (hsn: string, desc: string, rate: number, taxable: number, igst: number, cgst: number, sgst: number, cess: number) => {
    const cur = hsnTotals.get(hsn) ?? { hsn, desc, rate, qty: 0, taxable: 0, igst: 0, cgst: 0, sgst: 0, cess: 0 };
    cur.qty += 10;
    cur.taxable += taxable;
    cur.igst += igst;
    cur.cgst += cgst;
    cur.sgst += sgst;
    cur.cess += cess;
    hsnTotals.set(hsn, cur);
  };

  for (const spec of specs) {
    let invTaxable = 0;
    let invIgst = 0;
    let invCgst = 0;
    let invSgst = 0;
    let invCess = 0;

    for (const line of spec.lines) {
      const tax = Math.round(line.taxable * line.rate) / 100;
      const igst = spec.isInterstate ? tax : 0;
      const cgst = spec.isInterstate ? 0 : Math.round((tax / 2) * 100) / 100;
      const sgst = spec.isInterstate ? 0 : Math.round((tax / 2) * 100) / 100;
      const cess = line.cess ?? 0;

      invTaxable += line.taxable;
      invIgst += igst;
      invCgst += cgst;
      invSgst += sgst;
      invCess += cess;

      zohoInvoiceRows.push({
        'Invoice Number': spec.invNo,
        'Invoice Date': spec.date,
        'Invoice Status': 'Paid',
        'Customer Name': spec.customer,
        'GST Treatment': spec.gstTreatment,
        'GST Identification Number (GSTIN)': spec.gstin,
        'Place of Supply': spec.pos,
        'Shipping Bill Number': spec.shippingBillNo ?? '',
        'HSN/SAC': line.hsn,
        'Tax %': line.rate,
        'Item Total': line.taxable,
        IGST: igst,
        CGST: cgst,
        SGST: sgst,
        Cess: cess,
        'Invoice Total': line.taxable + igst + cgst + sgst + cess,
      });

      if (spec.gstrBehavior !== 'OMITTED') {
        const hTaxable = spec.gstrBehavior === 'VALUE_DIFF' ? line.taxable - 15000 : line.taxable;
        const hTax = Math.round(hTaxable * line.rate) / 100;
        const hIgst = spec.gstrBehavior === 'TAX_HEAD_SWAP' ? 0 : spec.isInterstate ? hTax : 0;
        const hCgst = spec.gstrBehavior === 'TAX_HEAD_SWAP' ? hTax / 2 : spec.isInterstate ? 0 : hTax / 2;
        const hSgst = spec.gstrBehavior === 'TAX_HEAD_SWAP' ? hTax / 2 : spec.isInterstate ? 0 : hTax / 2;
        addHsn(line.hsn, line.desc, line.rate, hTaxable, hIgst, hCgst, hSgst, cess);
      }
    }

    const invTotal = invTaxable + invIgst + invCgst + invSgst + invCess;

    if (spec.gstTreatment.startsWith('Overseas')) {
      if (spec.gstrBehavior !== 'OMITTED') {
        expRows.push({
          'Export Type': spec.gstTreatment.includes('WOPAY') ? 'WOPAY' : 'WPAY',
          'Invoice Number': spec.invNo,
          'Invoice date': spec.date,
          'Return Period': spec.gstrMonthOverride ?? spec.returnMonth,
          'Invoice Value': invTotal,
          'Port Code': spec.portCode ?? 'INNSA1',
          'Shipping Bill Number': spec.shippingBillNo ?? '',
          Rate: spec.lines[0].rate,
          'Taxable Value': invTaxable,
          'Integrated Tax': invIgst,
          Cess: invCess,
        });
      }
      continue;
    }

    if (!spec.gstin) {
      const gTaxable = spec.gstrBehavior === 'VALUE_DIFF' ? invTaxable - 12000 : invTaxable;
      const gTax = Math.round(gTaxable * 18) / 100;
      b2cRows.push({
        'Return Period': spec.returnMonth,
        'Place Of Supply': spec.pos,
        Rate: 18,
        'Taxable Value': gTaxable,
        'Integrated Tax': spec.isInterstate ? gTax : 0,
        'Central Tax': spec.isInterstate ? 0 : gTax / 2,
        'State/UT Tax': spec.isInterstate ? 0 : gTax / 2,
        Cess: 0,
      });
      continue;
    }

    if (spec.gstrBehavior === 'OMITTED') continue;

    if (spec.gstrBehavior === 'AMENDED_B2BA') {
      const origTaxable = 480000;
      const origIgst = 86400;
      b2bRows.push({
        'GSTIN/UIN of Recipient': spec.gstin,
        'Receiver Name': spec.customer,
        'Invoice Number': spec.invNo,
        'Invoice date': spec.date,
        'Return Period': spec.returnMonth,
        'Invoice Value': origTaxable + origIgst,
        'Place Of Supply': spec.pos,
        Rate: 18,
        'Taxable Value': origTaxable,
        'Integrated Tax': origIgst,
        'Central Tax': 0,
        'State/UT Tax': 0,
        Cess: 0,
      });
      b2baRows.push({
        'GSTIN/UIN of Recipient': spec.gstin,
        'Receiver Name': spec.customer,
        'Original Invoice Number': spec.invNo,
        'Original Invoice Date': spec.date,
        'Revised Invoice Number': spec.invNo,
        'Revised Invoice Date': spec.date,
        'Return Period': spec.gstrMonthOverride ?? 'Aug-25',
        'Place Of Supply': spec.pos,
        Rate: 18,
        'Taxable Value': invTaxable,
        'Integrated Tax': invIgst,
        'Central Tax': invCgst,
        'State/UT Tax': invSgst,
        Cess: 0,
        'Invoice Value': invTotal,
      });
      continue;
    }

    if (spec.gstrBehavior === 'TAX_HEAD_SWAP') {
      const halfTax = Math.round((invIgst / 2) * 100) / 100;
      b2bRows.push({
        'GSTIN/UIN of Recipient': spec.gstin,
        'Receiver Name': spec.customer,
        'Invoice Number': spec.invNo,
        'Invoice date': spec.date,
        'Return Period': spec.returnMonth,
        'Invoice Value': invTotal,
        'Place Of Supply': spec.pos,
        Rate: 18,
        'Taxable Value': invTaxable,
        'Integrated Tax': 0,
        'Central Tax': halfTax,
        'State/UT Tax': halfTax,
        Cess: 0,
      });
      continue;
    }

    if (spec.gstrBehavior === 'VALUE_DIFF') {
      const gTaxable = invTaxable - 15000;
      const gIgst = Math.round(gTaxable * 18) / 100;
      b2bRows.push({
        'GSTIN/UIN of Recipient': spec.gstin,
        'Receiver Name': spec.customer,
        'Invoice Number': spec.invNo,
        'Invoice date': spec.date,
        'Return Period': spec.returnMonth,
        'Invoice Value': gTaxable + gIgst,
        'Place Of Supply': spec.pos,
        Rate: 18,
        'Taxable Value': gTaxable,
        'Integrated Tax': gIgst,
        'Central Tax': 0,
        'State/UT Tax': 0,
        Cess: 0,
      });
      continue;
    }

    b2bRows.push({
      'GSTIN/UIN of Recipient': spec.gstin,
      'Receiver Name': spec.customer,
      'Invoice Number': spec.invNo,
      'Invoice date': spec.date,
      'Return Period': spec.gstrMonthOverride ?? spec.returnMonth,
      'Invoice Value': invTotal,
      'Place Of Supply': spec.pos,
      Rate: 18,
      'Taxable Value': invTaxable,
      'Integrated Tax': invIgst,
      'Central Tax': invCgst,
      'State/UT Tax': invSgst,
      Cess: invCess,
    });
  }

  // Voided multi-line invoice in Zoho Books (must be excluded from sales reconciliation)
  zohoInvoiceRows.push(
    {
      'Invoice Number': 'APC/25-26/006-VOID',
      'Invoice Date': '2025-05-24',
      'Invoice Status': 'Void',
      'Customer Name': SAMPLE_CUSTOMERS[0].name,
      'GST Treatment': 'Registered Business',
      'GST Identification Number (GSTIN)': SAMPLE_CUSTOMERS[0].gstin,
      'Place of Supply': SAMPLE_CUSTOMERS[0].pos,
      'Shipping Bill Number': '',
      'HSN/SAC': '84834000',
      'Tax %': 18,
      'Item Total': 110000,
      IGST: 0,
      CGST: 9900,
      SGST: 9900,
      Cess: 0,
      'Invoice Total': 129800,
    },
    {
      'Invoice Number': 'APC/25-26/006-VOID',
      'Invoice Date': '2025-05-24',
      'Invoice Status': 'Void',
      'Customer Name': SAMPLE_CUSTOMERS[0].name,
      'GST Treatment': 'Registered Business',
      'GST Identification Number (GSTIN)': SAMPLE_CUSTOMERS[0].gstin,
      'Place of Supply': SAMPLE_CUSTOMERS[0].pos,
      'Shipping Bill Number': '',
      'HSN/SAC': '73181500',
      'Tax %': 18,
      'Item Total': 25000,
      IGST: 0,
      CGST: 2250,
      SGST: 2250,
      Cess: 0,
      'Invoice Total': 29500,
    },
  );

  // Excess Invoice in GSTR-1 B2B (current FY)
  b2bRows.push({
    'GSTIN/UIN of Recipient': SAMPLE_CUSTOMERS[3].gstin,
    'Receiver Name': SAMPLE_CUSTOMERS[3].name,
    'Invoice Number': 'APC/25-26/016A',
    'Invoice date': '2025-10-28',
    'Return Period': 'Oct-25',
    'Invoice Value': 64900,
    'Place Of Supply': SAMPLE_CUSTOMERS[3].pos,
    Rate: 18,
    'Taxable Value': 55000,
    'Integrated Tax': 0,
    'Central Tax': 4950,
    'State/UT Tax': 4950,
    Cess: 0,
  });

  // Previous Financial Year (FY 2024-25) invoice reported in Apr-25 GSTR-1 — flagged separately as Previous FY Invoice!
  b2bRows.push({
    'GSTIN/UIN of Recipient': SAMPLE_CUSTOMERS[2].gstin,
    'Receiver Name': SAMPLE_CUSTOMERS[2].name,
    'Invoice Number': 'APC/24-25/412',
    'Invoice date': '2025-03-26',
    'Return Period': 'Apr-25',
    'Invoice Value': 76700,
    'Place Of Supply': SAMPLE_CUSTOMERS[2].pos,
    Rate: 18,
    'Taxable Value': 65000,
    'Integrated Tax': 11700,
    'Central Tax': 0,
    'State/UT Tax': 0,
    Cess: 0,
  });

  // Zoho Credit Notes (including July-dated CN filed in November return + Unregistered/Export CDNUR Credit Notes!)
  const zohoCnHeaders = [
    'Credit Note Number', 'Credit Note Date', 'Credit Note Status', 'Customer Name', 'GST Treatment',
    'GST Identification Number (GSTIN)', 'Place of Supply', 'Original Invoice Number',
    'HSN/SAC', 'Tax %', 'Taxable Value', 'IGST', 'CGST', 'SGST', 'Cess', 'Credit Note Total',
  ];
  const zohoCnRows: Record<string, unknown>[] = [
    {
      'Credit Note Number': 'CN/25-26/001',
      'Credit Note Date': '2025-05-15',
      'Credit Note Status': 'Closed',
      'Customer Name': SAMPLE_CUSTOMERS[0].name,
      'GST Treatment': 'Registered Business',
      'GST Identification Number (GSTIN)': SAMPLE_CUSTOMERS[0].gstin,
      'Place of Supply': SAMPLE_CUSTOMERS[0].pos,
      'Original Invoice Number': 'APC/25-26/001',
      'HSN/SAC': '84834000',
      'Tax %': 18,
      'Taxable Value': 25000,
      IGST: 0,
      CGST: 2250,
      SGST: 2250,
      Cess: 0,
      'Credit Note Total': 29500,
    },
    {
      // JULY-DATED Credit Note filed in NOVEMBER GSTR-1 return -> Period Timing Difference (Annual Net Impact = ₹0.00)!
      'Credit Note Number': 'CN/25-26/002',
      'Credit Note Date': '2025-07-18',
      'Credit Note Status': 'Closed',
      'Customer Name': SAMPLE_CUSTOMERS[4].name,
      'GST Treatment': 'Registered Business',
      'GST Identification Number (GSTIN)': SAMPLE_CUSTOMERS[4].gstin,
      'Place of Supply': SAMPLE_CUSTOMERS[4].pos,
      'Original Invoice Number': 'APC/25-26/007',
      'HSN/SAC': '85044090',
      'Tax %': 18,
      'Taxable Value': 40000,
      IGST: 7200,
      CGST: 0,
      SGST: 0,
      Cess: 0,
      'Credit Note Total': 47200,
    },
    {
      // Export Credit Note matched in GSTR-1 CDNUR!
      'Credit Note Number': 'CN/EXP/001',
      'Credit Note Date': '2025-08-19',
      'Credit Note Status': 'Closed',
      'Customer Name': 'Nordic Drives AB (Sweden)',
      'GST Treatment': 'Overseas (WPAY)',
      'GST Identification Number (GSTIN)': '',
      'Place of Supply': 'Outside India',
      'Original Invoice Number': 'EXP/25-26/002',
      'HSN/SAC': '85044090',
      'Tax %': 18,
      'Taxable Value': 30000,
      IGST: 5400,
      CGST: 0,
      SGST: 0,
      Cess: 0,
      'Credit Note Total': 35400,
    },
    {
      // Unreported CDNR Credit Note in Feb-26
      'Credit Note Number': 'CN/25-26/003',
      'Credit Note Date': '2026-02-18',
      'Credit Note Status': 'Open',
      'Customer Name': SAMPLE_CUSTOMERS[1].name,
      'GST Treatment': 'Registered Business',
      'GST Identification Number (GSTIN)': SAMPLE_CUSTOMERS[1].gstin,
      'Place of Supply': SAMPLE_CUSTOMERS[1].pos,
      'Original Invoice Number': 'APC/25-26/017',
      'HSN/SAC': '85044090',
      'Tax %': 18,
      'Taxable Value': 35000,
      IGST: 6300,
      CGST: 0,
      SGST: 0,
      Cess: 0,
      'Credit Note Total': 41300,
    },
    {
      // Commercial Credit Note (unfiled in GSTR-1) nullifying unfiled invoice APC/25-26/020-COMM -> Net Impact Nil!
      'Credit Note Number': 'CN/25-26/004',
      'Credit Note Date': '2025-10-29',
      'Credit Note Status': 'Closed',
      'Customer Name': SAMPLE_CUSTOMERS[3].name,
      'GST Treatment': 'Registered Business',
      'GST Identification Number (GSTIN)': SAMPLE_CUSTOMERS[3].gstin,
      'Place of Supply': SAMPLE_CUSTOMERS[3].pos,
      'Original Invoice Number': 'APC/25-26/020-COMM',
      'HSN/SAC': '84834000',
      'Tax %': 18,
      'Taxable Value': 90000,
      IGST: 0,
      CGST: 8100,
      SGST: 8100,
      Cess: 0,
      'Credit Note Total': 106200,
    },
  ];

  // Note: Include BOTH "Invoice/Advance Receipt Number" AND "Note/Refund Voucher Number" just like real GST portal CDNR!
  const cdnrHeaders = [
    'GSTIN/UIN of Recipient', 'Receiver Name', 'Invoice/Advance Receipt Number', 'Note/Refund Voucher Number',
    'Note/Refund Voucher Date', 'Return Period', 'Note Type', 'Place Of Supply', 'Rate',
    'Taxable Value', 'Integrated Tax', 'Central Tax', 'State/UT Tax', 'Cess', 'Note/Refund Voucher Value',
  ];
  const cdnrRows: Record<string, unknown>[] = [
    {
      // Originally filed at ₹20,000 in May-25, then amended to ₹25,000 in Jun-25 CDNRA (matches Zoho Books!)
      'GSTIN/UIN of Recipient': SAMPLE_CUSTOMERS[0].gstin,
      'Receiver Name': SAMPLE_CUSTOMERS[0].name,
      'Invoice/Advance Receipt Number': 'APC/25-26/001',
      'Note/Refund Voucher Number': 'CN/25-26/001',
      'Note/Refund Voucher Date': '2025-05-15',
      'Return Period': 'May-25',
      'Note Type': 'C',
      'Place Of Supply': SAMPLE_CUSTOMERS[0].pos,
      Rate: 18,
      'Taxable Value': 20000,
      'Integrated Tax': 0,
      'Central Tax': 1800,
      'State/UT Tax': 1800,
      Cess: 0,
      'Note/Refund Voucher Value': 23600,
    },
    {
      // July-dated CN filed in November return!
      'GSTIN/UIN of Recipient': SAMPLE_CUSTOMERS[4].gstin,
      'Receiver Name': SAMPLE_CUSTOMERS[4].name,
      'Invoice/Advance Receipt Number': 'APC/25-26/007',
      'Note/Refund Voucher Number': 'CN/25-26/002',
      'Note/Refund Voucher Date': '2025-07-18',
      'Return Period': 'Nov-25',
      'Note Type': 'C',
      'Place Of Supply': SAMPLE_CUSTOMERS[4].pos,
      Rate: 18,
      'Taxable Value': 40000,
      'Integrated Tax': 7200,
      'Central Tax': 0,
      'State/UT Tax': 0,
      Cess: 0,
      'Note/Refund Voucher Value': 47200,
    },
  ];

  const cdnraHeaders = [
    'GSTIN/UIN of Recipient', 'Receiver Name', 'Original Note/Refund Voucher Number', 'Original Note/Refund Voucher Date',
    'Revised Note/Refund Voucher Number', 'Revised Note/Refund Voucher Date', 'Return Period', 'Note Type',
    'Place Of Supply', 'Rate', 'Taxable Value', 'Integrated Tax', 'Central Tax', 'State/UT Tax', 'Cess', 'Note/Refund Voucher Value',
  ];
  const cdnraRows: Record<string, unknown>[] = [
    {
      'GSTIN/UIN of Recipient': SAMPLE_CUSTOMERS[0].gstin,
      'Receiver Name': SAMPLE_CUSTOMERS[0].name,
      'Original Note/Refund Voucher Number': 'CN/25-26/001',
      'Original Note/Refund Voucher Date': '2025-05-15',
      'Revised Note/Refund Voucher Number': 'CN/25-26/001',
      'Revised Note/Refund Voucher Date': '2025-05-15',
      'Return Period': 'Jun-25',
      'Note Type': 'C',
      'Place Of Supply': SAMPLE_CUSTOMERS[0].pos,
      Rate: 18,
      'Taxable Value': 25000,
      'Integrated Tax': 0,
      'Central Tax': 2250,
      'State/UT Tax': 2250,
      Cess: 0,
      'Note/Refund Voucher Value': 29500,
    },
  ];

  const cdnurHeaders = [
    'UR Type', 'Note/Refund Voucher Number', 'Note/Refund Voucher Date', 'Return Period',
    'Note Type', 'Place Of Supply', 'Rate', 'Taxable Value', 'Integrated Tax', 'Cess', 'Note/Refund Voucher Value',
  ];
  const cdnurRows: Record<string, unknown>[] = [
    {
      'UR Type': 'EXPWP',
      'Note/Refund Voucher Number': 'CN/EXP/001',
      'Note/Refund Voucher Date': '2025-08-19',
      'Return Period': 'Aug-25',
      'Note Type': 'C',
      'Place Of Supply': 'Outside India',
      Rate: 18,
      'Taxable Value': 30000,
      'Integrated Tax': 5400,
      Cess: 0,
      'Note/Refund Voucher Value': 35400,
    },
  ];

  addHsn('84834000', SAMPLE_HSN[0].desc, 18, -25000, 0, -2250, -2250, 0);
  addHsn('85044090', SAMPLE_HSN[1].desc, 18, -70000, -12600, 0, 0, 0);

  const hsnHeaders = [
    'HSN', 'Description', 'UQC', 'Total Quantity', 'Rate',
    'Taxable Value', 'Integrated Tax', 'Central Tax', 'State/UT Tax', 'Cess', 'Total Value',
  ];
  const hsnRows: Record<string, unknown>[] = Array.from(hsnTotals.values()).map((h) => ({
    HSN: h.hsn,
    Description: h.desc,
    UQC: h.hsn.startsWith('99') ? 'OTH' : 'NOS',
    'Total Quantity': h.qty,
    Rate: h.rate,
    'Taxable Value': Math.round(h.taxable * 100) / 100,
    'Integrated Tax': Math.round(h.igst * 100) / 100,
    'Central Tax': Math.round(h.cgst * 100) / 100,
    'State/UT Tax': Math.round(h.sgst * 100) / 100,
    Cess: Math.round(h.cess * 100) / 100,
    'Total Value': Math.round((h.taxable + h.igst + h.cgst + h.sgst + h.cess) * 100) / 100,
  }));

  const now = new Date().toISOString();

  return {
    meta: { ...SAMPLE_ENGAGEMENT_META },
    invoicesWb: {
      fileName: 'Sample_Zoho_Output_Invoices_FY25-26.xlsx',
      sheetNames: ['Zoho_Invoices'],
      sheets: {
        Zoho_Invoices: {
          name: 'Zoho_Invoices',
          headers: zohoInvoiceHeaders,
          rows: zohoInvoiceRows,
          headerRowIndex: 0,
        },
      },
      loadedAt: now,
    },
    creditNotesWb: {
      fileName: 'Sample_Zoho_Credit_Notes_FY25-26.xlsx',
      sheetNames: ['Zoho_Credit_Notes'],
      sheets: {
        Zoho_Credit_Notes: {
          name: 'Zoho_Credit_Notes',
          headers: zohoCnHeaders,
          rows: zohoCnRows,
          headerRowIndex: 0,
        },
      },
      loadedAt: now,
    },
    gstrWb: {
      fileName: 'Sample_Consolidated_GSTR1_FY25-26.xlsx',
      sheetNames: ['B2B', 'B2C', 'EXP', 'B2BA', 'CDNR', 'CDNRA', 'CDNUR', 'HSN'],
      sheets: {
        B2B: { name: 'B2B', headers: b2bHeaders, rows: b2bRows, headerRowIndex: 0 },
        B2C: { name: 'B2C', headers: b2cHeaders, rows: b2cRows, headerRowIndex: 0 },
        EXP: { name: 'EXP', headers: expHeaders, rows: expRows, headerRowIndex: 0 },
        B2BA: { name: 'B2BA', headers: b2baHeaders, rows: b2baRows, headerRowIndex: 0 },
        CDNR: { name: 'CDNR', headers: cdnrHeaders, rows: cdnrRows, headerRowIndex: 0 },
        CDNRA: { name: 'CDNRA', headers: cdnraHeaders, rows: cdnraRows, headerRowIndex: 0 },
        CDNUR: { name: 'CDNUR', headers: cdnurHeaders, rows: cdnurRows, headerRowIndex: 0 },
        HSN: { name: 'HSN', headers: hsnHeaders, rows: hsnRows, headerRowIndex: 0 },
      },
      loadedAt: now,
    },
  };
}

export function downloadSampleInputWorkbook(type: 'invoices' | 'creditNotes' | 'gstr1'): void {
  const sample = buildSampleDatasets();
  const target =
    type === 'invoices' ? sample.invoicesWb : type === 'creditNotes' ? sample.creditNotesWb : sample.gstrWb;

  const wb = XLSX.utils.book_new();
  for (const name of target.sheetNames) {
    const sheet = target.sheets[name];
    const ws = XLSX.utils.json_to_sheet(sheet.rows, { header: sheet.headers });
    XLSX.utils.book_append_sheet(wb, ws, name);
  }
  XLSX.writeFile(wb, target.fileName);
}
