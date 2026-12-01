import { useRef, useState } from 'react';
import {
  Upload,
  Check,
  AlertCircle,
  Download,
  SlidersHorizontal,
  Play,
  FileSpreadsheet,
  ChevronDown,
  ChevronUp,
} from 'lucide-react';
import type {
  BooksColumnMapping,
  EngagementMeta,
  GstrColumnMapping,
  GstrSectionKey,
  GstrSheetSelection,
  RawWorkbookState,
} from '../types/gst';
import { downloadSampleInputWorkbook } from '../utils/sampleData';

interface UploadAndMappingViewProps {
  meta: EngagementMeta;
  onChangeMeta: (meta: EngagementMeta) => void;
  invoicesWb: RawWorkbookState | null;
  invoicesSheet: string;
  onChangeInvoicesSheet: (sheet: string) => void;
  invoicesMapping: BooksColumnMapping;
  onChangeInvoicesMapping: (m: BooksColumnMapping) => void;
  creditNotesWb: RawWorkbookState | null;
  creditNotesSheet: string;
  onChangeCreditNotesSheet: (sheet: string) => void;
  creditNotesMapping: BooksColumnMapping;
  onChangeCreditNotesMapping: (m: BooksColumnMapping) => void;
  gstrWb: RawWorkbookState | null;
  gstrSheets: GstrSheetSelection;
  onChangeGstrSheets: (s: GstrSheetSelection) => void;
  gstrMappings: Record<GstrSectionKey, GstrColumnMapping>;
  onChangeGstrMapping: (section: GstrSectionKey, m: GstrColumnMapping) => void;
  onUploadFile: (slot: 'invoices' | 'creditNotes' | 'gstr1', file: File) => Promise<void>;
  onLoadSample: () => void;
  onRunReconciliation: () => void;
  parseError: string | null;
  isParsing: boolean;
}

type MappingTab = 'invoices' | 'creditNotes' | GstrSectionKey;

const BOOKS_FIELD_SPECS: Array<{ key: keyof BooksColumnMapping; label: string; required?: boolean; cnOnly?: boolean }> = [
  { key: 'docNo', label: 'Document / Invoice No.', required: true },
  { key: 'docDate', label: 'Document Date', required: true },
  { key: 'originalInvNo', label: 'Associated / Original Invoice No.', cnOnly: true },
  { key: 'gstin', label: 'Customer GSTIN' },
  { key: 'partyName', label: 'Customer Name' },
  { key: 'placeOfSupply', label: 'Place of Supply' },
  { key: 'gstTreatment', label: 'GST Treatment / Export Type' },
  { key: 'shippingBillNo', label: 'Shipping Bill No. (Exports)' },
  { key: 'hsnCode', label: 'HSN / SAC Code' },
  { key: 'taxRate', label: 'GST Rate (%)' },
  { key: 'taxableValue', label: 'Taxable Value', required: true },
  { key: 'igst', label: 'IGST Amount' },
  { key: 'cgst', label: 'CGST Amount' },
  { key: 'sgst', label: 'SGST / UTGST Amount' },
  { key: 'cess', label: 'Cess Amount' },
  { key: 'invoiceValue', label: 'Total Invoice Value' },
  { key: 'status', label: 'Status (Void/Draft Filter)' },
];

const GSTR_FIELDS_BY_SECTION: Record<
  GstrSectionKey,
  Array<{ key: keyof GstrColumnMapping; label: string; required?: boolean }>
> = {
  b2b: [
    { key: 'docNo', label: 'Invoice Number', required: true },
    { key: 'docDate', label: 'Invoice Date' },
    { key: 'returnPeriod', label: 'Return Period / Month' },
    { key: 'gstin', label: 'Recipient GSTIN', required: true },
    { key: 'partyName', label: 'Receiver Name' },
    { key: 'placeOfSupply', label: 'Place of Supply' },
    { key: 'taxRate', label: 'Rate (%)' },
    { key: 'taxableValue', label: 'Taxable Value', required: true },
    { key: 'igst', label: 'Integrated Tax (IGST)' },
    { key: 'cgst', label: 'Central Tax (CGST)' },
    { key: 'sgst', label: 'State/UT Tax (SGST)' },
    { key: 'cess', label: 'Cess' },
  ],
  b2c: [
    { key: 'returnPeriod', label: 'Return Period / Month', required: true },
    { key: 'docDate', label: 'Date (Fallback if no Period)' },
    { key: 'placeOfSupply', label: 'Place of Supply' },
    { key: 'taxRate', label: 'Rate (%)' },
    { key: 'taxableValue', label: 'Taxable Value', required: true },
    { key: 'igst', label: 'Integrated Tax (IGST)' },
    { key: 'cgst', label: 'Central Tax (CGST)' },
    { key: 'sgst', label: 'State/UT Tax (SGST)' },
    { key: 'cess', label: 'Cess' },
  ],
  b2ba: [
    { key: 'originalDocNo', label: 'Original Invoice No.', required: true },
    { key: 'originalDocDate', label: 'Original Invoice Date' },
    { key: 'docNo', label: 'Revised Invoice No.', required: true },
    { key: 'docDate', label: 'Revised Invoice Date' },
    { key: 'returnPeriod', label: 'Amendment Return Period' },
    { key: 'gstin', label: 'Recipient GSTIN' },
    { key: 'partyName', label: 'Receiver Name' },
    { key: 'taxableValue', label: 'Revised Taxable Value', required: true },
    { key: 'igst', label: 'Revised IGST' },
    { key: 'cgst', label: 'Revised CGST' },
    { key: 'sgst', label: 'Revised SGST' },
    { key: 'cess', label: 'Revised Cess' },
  ],
  exp: [
    { key: 'docNo', label: 'Export Invoice No.', required: true },
    { key: 'docDate', label: 'Invoice Date' },
    { key: 'returnPeriod', label: 'Return Period / Month' },
    { key: 'exportType', label: 'Export Type (WPAY / WOPAY)' },
    { key: 'shippingBillNo', label: 'Shipping Bill No.' },
    { key: 'portCode', label: 'Port Code' },
    { key: 'taxRate', label: 'Rate (%)' },
    { key: 'taxableValue', label: 'Taxable Value', required: true },
    { key: 'igst', label: 'Integrated Tax (IGST)' },
    { key: 'cess', label: 'Cess' },
  ],
  cdnr: [
    { key: 'docNo', label: 'Credit/Debit Note No.', required: true },
    { key: 'docDate', label: 'Note Date' },
    { key: 'returnPeriod', label: 'Return Period / Month' },
    { key: 'noteType', label: 'Note Type (C / D)' },
    { key: 'gstin', label: 'Recipient GSTIN' },
    { key: 'partyName', label: 'Receiver Name' },
    { key: 'taxableValue', label: 'Taxable Value', required: true },
    { key: 'igst', label: 'Integrated Tax (IGST)' },
    { key: 'cgst', label: 'Central Tax (CGST)' },
    { key: 'sgst', label: 'State/UT Tax (SGST)' },
    { key: 'cess', label: 'Cess' },
  ],
  cdnra: [
    { key: 'originalDocNo', label: 'Original Note No.', required: true },
    { key: 'originalDocDate', label: 'Original Note Date' },
    { key: 'docNo', label: 'Revised Note No.', required: true },
    { key: 'docDate', label: 'Revised Note Date' },
    { key: 'returnPeriod', label: 'Amendment Return Period' },
    { key: 'noteType', label: 'Note Type (C / D)' },
    { key: 'gstin', label: 'Recipient GSTIN' },
    { key: 'partyName', label: 'Receiver Name' },
    { key: 'taxableValue', label: 'Revised Taxable Value', required: true },
    { key: 'igst', label: 'Revised IGST' },
    { key: 'cgst', label: 'Revised CGST' },
    { key: 'sgst', label: 'Revised SGST' },
    { key: 'cess', label: 'Revised Cess' },
  ],
  cdnur: [
    { key: 'docNo', label: 'Credit/Debit Note No.', required: true },
    { key: 'docDate', label: 'Note Date' },
    { key: 'returnPeriod', label: 'Return Period / Month' },
    { key: 'exportType', label: 'UR Type (B2CL / EXPWP / EXPWOP)' },
    { key: 'noteType', label: 'Note Type (C / D)' },
    { key: 'placeOfSupply', label: 'Place of Supply' },
    { key: 'taxableValue', label: 'Taxable Value', required: true },
    { key: 'igst', label: 'Integrated Tax (IGST)' },
    { key: 'cgst', label: 'Central Tax (CGST)' },
    { key: 'sgst', label: 'State/UT Tax (SGST)' },
    { key: 'cess', label: 'Cess' },
  ],
  cdnura: [
    { key: 'originalDocNo', label: 'Original Note No.', required: true },
    { key: 'originalDocDate', label: 'Original Note Date' },
    { key: 'docNo', label: 'Revised Note No.', required: true },
    { key: 'docDate', label: 'Revised Note Date' },
    { key: 'returnPeriod', label: 'Amendment Return Period' },
    { key: 'exportType', label: 'UR Type (B2CL / EXPWP / EXPWOP)' },
    { key: 'noteType', label: 'Note Type (C / D)' },
    { key: 'placeOfSupply', label: 'Place of Supply' },
    { key: 'taxableValue', label: 'Revised Taxable Value', required: true },
    { key: 'igst', label: 'Revised IGST' },
    { key: 'cgst', label: 'Revised CGST' },
    { key: 'sgst', label: 'Revised SGST' },
    { key: 'cess', label: 'Revised Cess' },
  ],
  hsn: [
    { key: 'hsnCode', label: 'HSN / SAC Code', required: true },
    { key: 'hsnDesc', label: 'Description' },
    { key: 'uqc', label: 'UQC' },
    { key: 'quantity', label: 'Total Quantity' },
    { key: 'taxRate', label: 'Rate (%)' },
    { key: 'taxableValue', label: 'Taxable Value', required: true },
    { key: 'igst', label: 'Integrated Tax (IGST)' },
    { key: 'cgst', label: 'Central Tax (CGST)' },
    { key: 'sgst', label: 'State/UT Tax (SGST)' },
    { key: 'cess', label: 'Cess' },
  ],
};

export function UploadAndMappingView({
  meta,
  onChangeMeta,
  invoicesWb,
  invoicesSheet,
  onChangeInvoicesSheet,
  invoicesMapping,
  onChangeInvoicesMapping,
  creditNotesWb,
  creditNotesSheet,
  onChangeCreditNotesSheet,
  creditNotesMapping,
  onChangeCreditNotesMapping,
  gstrWb,
  gstrSheets,
  onChangeGstrSheets,
  gstrMappings,
  onChangeGstrMapping,
  onUploadFile,
  onLoadSample,
  onRunReconciliation,
  parseError,
  isParsing,
}: UploadAndMappingViewProps) {
  const invInputRef = useRef<HTMLInputElement>(null);
  const cnInputRef = useRef<HTMLInputElement>(null);
  const gstrInputRef = useRef<HTMLInputElement>(null);

  const [showMappingPanel, setShowMappingPanel] = useState(false);
  const [activeMapTab, setActiveMapTab] = useState<MappingTab>('invoices');

  const canRun = Boolean(invoicesWb && gstrWb);

  const handleFileChange = async (slot: 'invoices' | 'creditNotes' | 'gstr1', e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (file) {
      await onUploadFile(slot, file);
    }
    e.target.value = '';
  };

  const renderMappingContent = () => {
    if (activeMapTab === 'invoices' || activeMapTab === 'creditNotes') {
      const isCn = activeMapTab === 'creditNotes';
      const wb = isCn ? creditNotesWb : invoicesWb;
      const sheetName = isCn ? creditNotesSheet : invoicesSheet;
      const mapping = isCn ? creditNotesMapping : invoicesMapping;
      const onUpdate = isCn ? onChangeCreditNotesMapping : onChangeInvoicesMapping;
      const onSheetUpdate = isCn ? onChangeCreditNotesSheet : onChangeInvoicesSheet;

      if (!wb) {
        return (
          <div className="py-8 text-center text-[13px] text-slate-500">
            Upload the {isCn ? 'Zoho Credit Note dump' : 'Zoho Output Invoice dump'} above to review or override detected columns.
          </div>
        );
      }

      const sheet = wb.sheets[sheetName];
      const headers = sheet?.headers ?? [];
      const previewRows = (sheet?.rows ?? []).slice(0, 3);

      return (
        <div className="space-y-5">
          <div className="flex flex-wrap items-center justify-between gap-4 pb-4 border-b border-slate-200">
            <div className="text-[13px] text-slate-600">
              Source file: <span className="font-medium text-[#0F172A]">{wb.fileName}</span> · {sheet?.rows.length ?? 0} raw rows detected
            </div>
            <div className="flex items-center gap-2">
              <label className="text-[12px] text-slate-600 whitespace-nowrap">Worksheet:</label>
              <select
                value={sheetName}
                onChange={(e) => onSheetUpdate(e.target.value)}
                className="h-8 px-2.5 text-[13px] bg-white border border-slate-300 rounded-md text-[#0F172A] focus:outline-none focus:ring-2 focus:ring-[#0F172A]"
              >
                {wb.sheetNames.map((s) => (
                  <option key={s} value={s}>{s}</option>
                ))}
              </select>
            </div>
          </div>

          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-x-5 gap-y-3.5">
            {BOOKS_FIELD_SPECS.filter((spec) => !spec.cnOnly || isCn).map((spec) => {
              const currentVal = mapping[spec.key] ?? '';
              const isMissingReq = spec.required && !currentVal;
              return (
                <div key={spec.key} className="space-y-1">
                  <label className="block text-[12px] font-medium text-slate-700">
                    {spec.label} {spec.required && <span className="text-red-600">*</span>}
                  </label>
                  <select
                    value={currentVal}
                    onChange={(e) => onUpdate({ ...mapping, [spec.key]: e.target.value })}
                    className={`w-full h-9 px-2.5 text-[13px] bg-white border rounded-md focus:outline-none focus:ring-2 focus:ring-[#0F172A] ${
                      isMissingReq ? 'border-red-400 text-red-800' : 'border-slate-300 text-[#0F172A]'
                    }`}
                  >
                    <option value="">— Not Mapped —</option>
                    {headers.map((h) => (
                      <option key={h} value={h}>{h}</option>
                    ))}
                  </select>
                </div>
              );
            })}
          </div>

          {previewRows.length > 0 && (
            <div className="pt-3 border-t border-slate-200">
              <div className="text-[12px] font-medium text-slate-500 mb-2">
                Raw File Sample (First {previewRows.length} rows)
              </div>
              <div className="overflow-x-auto border border-slate-200 rounded-md">
                <table className="w-full text-left border-collapse text-[12px]">
                  <thead className="bg-slate-50 border-b border-slate-200">
                    <tr>
                      {headers.slice(0, 10).map((h) => (
                        <th key={h} className="px-3 py-2 font-medium text-slate-600 whitespace-nowrap">{h}</th>
                      ))}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 bg-white">
                    {previewRows.map((row, idx) => (
                      <tr key={idx}>
                        {headers.slice(0, 10).map((h) => (
                          <td key={h} className="px-3 py-1.5 text-slate-700 whitespace-nowrap max-w-[180px] truncate">
                            {String(row[h] ?? '')}
                          </td>
                        ))}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          )}
        </div>
      );
    }

    // GSTR-1 sections: b2b | b2c | b2ba | cdnr | hsn
    const section = activeMapTab;
    if (!gstrWb) {
      return (
        <div className="py-8 text-center text-[13px] text-slate-500">
          Upload the Consolidated GSTR-1 multi-sheet workbook above to verify sheet assignments and column mappings.
        </div>
      );
    }

    const assignedSheet = gstrSheets[section];
    const sheet = assignedSheet ? gstrWb.sheets[assignedSheet] : undefined;
    const headers = sheet?.headers ?? [];
    const mapping = gstrMappings[section];
    const specs = GSTR_FIELDS_BY_SECTION[section];

    return (
      <div className="space-y-5">
        <div className="flex flex-wrap items-center justify-between gap-4 pb-4 border-b border-slate-200">
          <div className="text-[13px] text-slate-600">
            Assigned GSTR-1 {section.toUpperCase()} tab:{' '}
            <span className="font-medium text-[#0F172A]">{assignedSheet || 'None assigned'}</span>
            {sheet && ` · ${sheet.rows.length} rows`}
          </div>
          <div className="flex items-center gap-2">
            <label className="text-[12px] text-slate-600 whitespace-nowrap">Workbook Sheet:</label>
            <select
              value={assignedSheet}
              onChange={(e) => onChangeGstrSheets({ ...gstrSheets, [section]: e.target.value })}
              className="h-8 px-2.5 text-[13px] bg-white border border-slate-300 rounded-md text-[#0F172A] focus:outline-none focus:ring-2 focus:ring-[#0F172A]"
            >
              <option value="">— Skip / Not Present —</option>
              {gstrWb.sheetNames.map((s) => (
                <option key={s} value={s}>{s}</option>
              ))}
            </select>
          </div>
        </div>

        {sheet ? (
          <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-x-5 gap-y-3.5">
            {specs.map((spec) => {
              const currentVal = mapping[spec.key] ?? '';
              const isMissingReq = spec.required && !currentVal;
              return (
                <div key={spec.key} className="space-y-1">
                  <label className="block text-[12px] font-medium text-slate-700">
                    {spec.label} {spec.required && <span className="text-red-600">*</span>}
                  </label>
                  <select
                    value={currentVal}
                    onChange={(e) => onChangeGstrMapping(section, { ...mapping, [spec.key]: e.target.value })}
                    className={`w-full h-9 px-2.5 text-[13px] bg-white border rounded-md focus:outline-none focus:ring-2 focus:ring-[#0F172A] ${
                      isMissingReq ? 'border-red-400 text-red-800' : 'border-slate-300 text-[#0F172A]'
                    }`}
                  >
                    <option value="">— Not Mapped —</option>
                    {headers.map((h) => (
                      <option key={h} value={h}>{h}</option>
                    ))}
                  </select>
                </div>
              );
            })}
          </div>
        ) : (
          <div className="py-6 text-[13px] text-slate-500">
            No sheet is currently linked to <span className="font-medium uppercase">{section}</span>. Choose a sheet from the dropdown above if your GSTR-1 file includes it.
          </div>
        )}
      </div>
    );
  };

  return (
    <div className="space-y-8">
      {/* Intro & Sample Action Row */}
      <div className="flex flex-col md:flex-row md:items-end justify-between gap-4">
        <div className="space-y-1">
          <h1 className="text-[22px] font-semibold tracking-tight text-[#0F172A]">
            Engagement Setup & Source Data Ingestion
          </h1>
          <p className="text-[14px] text-slate-600 max-w-2xl">
            Upload your Zoho Output Invoice dump, Zoho Credit Note dump, and multi-sheet Consolidated GSTR-1 Excel workbook. Standard headers are detected automatically with manual override available below.
          </p>
        </div>
        <div className="flex items-center gap-2.5 shrink-0">
          <button
            type="button"
            onClick={onLoadSample}
            className="px-4 py-2 text-[13px] font-medium text-[#0F172A] bg-white border border-slate-300 rounded-md hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            Load Sample FY 2025-26 Dataset
          </button>
          <button
            type="button"
            disabled={!canRun || isParsing}
            onClick={onRunReconciliation}
            className={`inline-flex items-center gap-2 px-4 py-2 text-[13px] font-medium rounded-md transition-colors whitespace-nowrap shrink-0 ${
              canRun && !isParsing
                ? 'bg-[#0F172A] text-white hover:bg-slate-800 cursor-pointer'
                : 'bg-slate-200 text-slate-500 cursor-not-allowed'
            }`}
          >
            <Play className="w-3.5 h-3.5" />
            Run Reconciliation
          </button>
        </div>
      </div>

      {parseError && (
        <div className="flex items-start gap-2.5 p-3.5 bg-red-50 border border-red-200 rounded-md text-[13px] text-red-800">
          <AlertCircle className="w-4 h-4 mt-0.5 shrink-0" />
          <span>{parseError}</span>
        </div>
      )}

      {/* Client Engagement Metadata */}
      <section className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
        <div className="flex items-center justify-between">
          <h2 className="text-[15px] font-semibold text-[#0F172A]">01. Client Engagement Particulars</h2>
          <span className="text-[12px] text-slate-500">Printed on Sheet 1 working paper header</span>
        </div>

        <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-5 gap-4">
          <div className="lg:col-span-2 space-y-1">
            <label className="block text-[12px] font-medium text-slate-600">Client Legal Name</label>
            <input
              type="text"
              value={meta.clientName}
              onChange={(e) => onChangeMeta({ ...meta, clientName: e.target.value })}
              placeholder="e.g. Apex Precision Components Pvt. Ltd."
              className="w-full h-9 px-3 text-[13px] bg-white border border-slate-300 rounded-md text-[#0F172A] focus:outline-none focus:ring-2 focus:ring-[#0F172A]"
            />
          </div>
          <div className="space-y-1">
            <label className="block text-[12px] font-medium text-slate-600">Client GSTIN</label>
            <input
              type="text"
              value={meta.gstin}
              onChange={(e) => onChangeMeta({ ...meta, gstin: e.target.value.toUpperCase() })}
              placeholder="27AABCA8942K1Z3"
              maxLength={15}
              className="w-full h-9 px-3 text-[13px] font-ledger bg-white border border-slate-300 rounded-md text-[#0F172A] focus:outline-none focus:ring-2 focus:ring-[#0F172A]"
            />
          </div>
          <div className="space-y-1">
            <label className="block text-[12px] font-medium text-slate-600">Financial Year</label>
            <select
              value={meta.financialYear}
              onChange={(e) => onChangeMeta({ ...meta, financialYear: e.target.value })}
              className="w-full h-9 px-2.5 text-[13px] bg-white border border-slate-300 rounded-md text-[#0F172A] focus:outline-none focus:ring-2 focus:ring-[#0F172A]"
            >
              <option value="FY 2026-27">FY 2026-27</option>
              <option value="FY 2025-26">FY 2025-26</option>
              <option value="FY 2024-25">FY 2024-25</option>
              <option value="FY 2023-24">FY 2023-24</option>
            </select>
          </div>
          <div className="space-y-1">
            <label className="block text-[12px] font-medium text-slate-600">Rounding Tolerance (₹)</label>
            <input
              type="number"
              min={0}
              max={100}
              step={0.5}
              value={meta.tolerance}
              onChange={(e) => onChangeMeta({ ...meta, tolerance: Math.max(0, Number(e.target.value) || 0) })}
              className="w-full h-9 px-3 text-[13px] font-ledger bg-white border border-slate-300 rounded-md text-[#0F172A] focus:outline-none focus:ring-2 focus:ring-[#0F172A]"
            />
          </div>
        </div>

        <div className="pt-3 border-t border-slate-100 grid grid-cols-1 md:grid-cols-3 gap-4">
          <div className="space-y-1">
            <label className="block text-[12px] font-medium text-slate-600">Prepared By (Name)</label>
            <input
              type="text"
              value={meta.preparedBy}
              onChange={(e) => onChangeMeta({ ...meta, preparedBy: e.target.value })}
              placeholder="e.g. CA Rajesh Sharma"
              className="w-full h-9 px-3 text-[13px] bg-white border border-slate-300 rounded-md text-[#0F172A] focus:outline-none focus:ring-2 focus:ring-[#0F172A]"
            />
          </div>
          <div className="space-y-1">
            <label className="block text-[12px] font-medium text-slate-600">Designation</label>
            <input
              type="text"
              value={meta.designation}
              onChange={(e) => onChangeMeta({ ...meta, designation: e.target.value })}
              placeholder="e.g. Partner / Audit Manager"
              className="w-full h-9 px-3 text-[13px] bg-white border border-slate-300 rounded-md text-[#0F172A] focus:outline-none focus:ring-2 focus:ring-[#0F172A]"
            />
          </div>
          <div className="space-y-1">
            <label className="block text-[12px] font-medium text-slate-600">Name of the Firm</label>
            <input
              type="text"
              value={meta.firmName}
              onChange={(e) => onChangeMeta({ ...meta, firmName: e.target.value })}
              placeholder="e.g. Sharma & Associates, Chartered Accountants"
              className="w-full h-9 px-3 text-[13px] bg-white border border-slate-300 rounded-md text-[#0F172A] focus:outline-none focus:ring-2 focus:ring-[#0F172A]"
            />
          </div>
        </div>
      </section>

      {/* Three Input Upload Zones */}
      <section className="space-y-3">
        <div className="flex items-center justify-between">
          <h2 className="text-[15px] font-semibold text-[#0F172A]">02. Upload Input Workbooks</h2>
          <span className="text-[12px] text-slate-500">Supports .xlsx, .xls, and .csv dumps</span>
        </div>

        <div className="grid grid-cols-1 lg:grid-cols-3 gap-5">
          {/* Slot 1: Zoho Output Invoices */}
          <div className="bg-white border border-slate-200 rounded-lg p-5 flex flex-col justify-between gap-4">
            <div className="space-y-2">
              <div className="flex items-center justify-between">
                <span className="text-[12px] font-medium text-slate-500">Input 1 · Required</span>
                {invoicesWb && (
                  <span className="inline-flex items-center gap-1 text-[12px] font-medium text-emerald-700">
                    <Check className="w-3.5 h-3.5" /> Loaded
                  </span>
                )}
              </div>
              <h3 className="text-[15px] font-semibold text-[#0F172A]">Zoho Output Invoice Dump</h3>
              <p className="text-[13px] text-slate-600 leading-relaxed">
                Total sales register from Zoho Books. Multi-line item rows are automatically aggregated per invoice and GSTIN.
              </p>
              {invoicesWb && (
                <div className="pt-2 border-t border-slate-100 text-[12px] text-slate-600 space-y-0.5">
                  <div className="font-medium text-[#0F172A] truncate">{invoicesWb.fileName}</div>
                  <div>
                    Sheet: {invoicesSheet} · {invoicesWb.sheets[invoicesSheet]?.rows.length ?? 0} rows
                  </div>
                </div>
              )}
            </div>

            <div className="flex items-center justify-between gap-2 pt-2">
              <input
                ref={invInputRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                onChange={(e) => handleFileChange('invoices', e)}
                className="hidden"
              />
              <button
                type="button"
                onClick={() => invInputRef.current?.click()}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 text-[13px] font-medium text-[#0F172A] bg-slate-50 border border-slate-300 rounded-md hover:bg-slate-100 transition-colors whitespace-nowrap cursor-pointer"
              >
                <Upload className="w-3.5 h-3.5" />
                {invoicesWb ? 'Replace File' : 'Upload Dump'}
              </button>
              <button
                type="button"
                onClick={() => downloadSampleInputWorkbook('invoices')}
                className="inline-flex items-center gap-1 text-[12px] text-slate-500 hover:text-[#0F172A] transition-colors whitespace-nowrap cursor-pointer"
              >
                <Download className="w-3.5 h-3.5" /> Template
              </button>
            </div>
          </div>

          {/* Slot 2: Zoho Credit Notes */}
          <div className="bg-white border border-slate-200 rounded-lg p-5 flex flex-col justify-between gap-4">
            <div className="space-y-2">
              <div className="flex items-center justify-between">
                <span className="text-[12px] font-medium text-slate-500">Input 2 · Optional if Nil</span>
                {creditNotesWb && (
                  <span className="inline-flex items-center gap-1 text-[12px] font-medium text-emerald-700">
                    <Check className="w-3.5 h-3.5" /> Loaded
                  </span>
                )}
              </div>
              <h3 className="text-[15px] font-semibold text-[#0F172A]">Zoho Credit Note Dump</h3>
              <p className="text-[13px] text-slate-600 leading-relaxed">
                Sales return & credit note register from Zoho Books. Automatically netted against output tax and matched to GSTR-1 CDNR.
              </p>
              {creditNotesWb && (
                <div className="pt-2 border-t border-slate-100 text-[12px] text-slate-600 space-y-0.5">
                  <div className="font-medium text-[#0F172A] truncate">{creditNotesWb.fileName}</div>
                  <div>
                    Sheet: {creditNotesSheet} · {creditNotesWb.sheets[creditNotesSheet]?.rows.length ?? 0} rows
                  </div>
                </div>
              )}
            </div>

            <div className="flex items-center justify-between gap-2 pt-2">
              <input
                ref={cnInputRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                onChange={(e) => handleFileChange('creditNotes', e)}
                className="hidden"
              />
              <button
                type="button"
                onClick={() => cnInputRef.current?.click()}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 text-[13px] font-medium text-[#0F172A] bg-slate-50 border border-slate-300 rounded-md hover:bg-slate-100 transition-colors whitespace-nowrap cursor-pointer"
              >
                <Upload className="w-3.5 h-3.5" />
                {creditNotesWb ? 'Replace File' : 'Upload Dump'}
              </button>
              <button
                type="button"
                onClick={() => downloadSampleInputWorkbook('creditNotes')}
                className="inline-flex items-center gap-1 text-[12px] text-slate-500 hover:text-[#0F172A] transition-colors whitespace-nowrap cursor-pointer"
              >
                <Download className="w-3.5 h-3.5" /> Template
              </button>
            </div>
          </div>

          {/* Slot 3: Consolidated GSTR-1 Excel */}
          <div className="bg-white border border-slate-200 rounded-lg p-5 flex flex-col justify-between gap-4">
            <div className="space-y-2">
              <div className="flex items-center justify-between">
                <span className="text-[12px] font-medium text-slate-500">Input 3 · Required</span>
                {gstrWb && (
                  <span className="inline-flex items-center gap-1 text-[12px] font-medium text-emerald-700">
                    <Check className="w-3.5 h-3.5" /> Loaded
                  </span>
                )}
              </div>
              <h3 className="text-[15px] font-semibold text-[#0F172A]">Consolidated GSTR-1 Excel</h3>
              <p className="text-[13px] text-slate-600 leading-relaxed">
                Multi-sheet GSTR-1 file with B2B, B2C, EXP, B2BA, CDNR, CDNRA, CDNUR, CDNURA, and HSN tabs. Sheet roles are auto-detected and editable below.
              </p>
              {gstrWb && (
                <div className="pt-2 border-t border-slate-100 text-[12px] text-slate-600 space-y-0.5">
                  <div className="font-medium text-[#0F172A] truncate">{gstrWb.fileName}</div>
                  <div>
                    Detected: {[
                      gstrSheets.b2b && 'B2B',
                      gstrSheets.b2c && 'B2C',
                      gstrSheets.exp && 'EXP',
                      gstrSheets.b2ba && 'B2BA',
                      gstrSheets.cdnr && 'CDNR',
                      gstrSheets.cdnra && 'CDNRA',
                      gstrSheets.cdnur && 'CDNUR',
                      gstrSheets.cdnura && 'CDNURA',
                      gstrSheets.hsn && 'HSN',
                    ].filter(Boolean).join(' · ') || 'Review mapping below'}
                  </div>
                </div>
              )}
            </div>

            <div className="flex items-center justify-between gap-2 pt-2">
              <input
                ref={gstrInputRef}
                type="file"
                accept=".xlsx,.xls"
                onChange={(e) => handleFileChange('gstr1', e)}
                className="hidden"
              />
              <button
                type="button"
                onClick={() => gstrInputRef.current?.click()}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 text-[13px] font-medium text-[#0F172A] bg-slate-50 border border-slate-300 rounded-md hover:bg-slate-100 transition-colors whitespace-nowrap cursor-pointer"
              >
                <FileSpreadsheet className="w-3.5 h-3.5" />
                {gstrWb ? 'Replace File' : 'Upload GSTR-1'}
              </button>
              <button
                type="button"
                onClick={() => downloadSampleInputWorkbook('gstr1')}
                className="inline-flex items-center gap-1 text-[12px] text-slate-500 hover:text-[#0F172A] transition-colors whitespace-nowrap cursor-pointer"
              >
                <Download className="w-3.5 h-3.5" /> Template
              </button>
            </div>
          </div>
        </div>
      </section>

      {/* Auto-Detected Sheet & Column Mapping Fallback Editor */}
      <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <button
          type="button"
          onClick={() => setShowMappingPanel((prev) => !prev)}
          className="w-full px-5 py-4 flex items-center justify-between text-left hover:bg-slate-50 transition-colors cursor-pointer"
        >
          <div className="flex items-center gap-2.5">
            <SlidersHorizontal className="w-4 h-4 text-slate-600" />
            <div>
              <div className="text-[14px] font-semibold text-[#0F172A]">
                03. Sheet & Column Mapping Fallback (Auto-Detected)
              </div>
              <div className="text-[12px] text-slate-500">
                Inspect or override any Zoho or GSTR-1 header assignment before reconciling
              </div>
            </div>
          </div>
          {showMappingPanel ? (
            <ChevronUp className="w-4 h-4 text-slate-500" />
          ) : (
            <ChevronDown className="w-4 h-4 text-slate-500" />
          )}
        </button>

        {showMappingPanel && (
          <div className="border-t border-slate-200 p-5 space-y-5">
            <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 rounded-md w-fit">
              {(
                [
                  ['invoices', 'Zoho Invoices'],
                  ['creditNotes', 'Zoho Credit Notes'],
                  ['b2b', 'GSTR-1 B2B'],
                  ['b2c', 'GSTR-1 B2C'],
                  ['exp', 'GSTR-1 EXP'],
                  ['b2ba', 'GSTR-1 B2BA'],
                  ['cdnr', 'GSTR-1 CDNR'],
                  ['cdnra', 'GSTR-1 CDNRA'],
                  ['cdnur', 'GSTR-1 CDNUR'],
                  ['cdnura', 'GSTR-1 CDNURA'],
                  ['hsn', 'GSTR-1 HSN'],
                ] as Array<[MappingTab, string]>
              ).map(([tabId, label]) => (
                <button
                  key={tabId}
                  type="button"
                  onClick={() => setActiveMapTab(tabId)}
                  className={`px-3 py-1.5 text-[12px] font-medium rounded transition-colors whitespace-nowrap cursor-pointer ${
                    activeMapTab === tabId
                      ? 'bg-white text-[#0F172A] shadow-xs'
                      : 'text-slate-600 hover:text-[#0F172A]'
                  }`}
                >
                  {label}
                </button>
              ))}
            </div>

            {renderMappingContent()}
          </div>
        )}
      </section>
    </div>
  );
}
