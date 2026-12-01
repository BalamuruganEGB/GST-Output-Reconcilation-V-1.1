import { useCallback, useEffect, useRef, useState } from 'react';
import { Download, CheckCircle2, AlertTriangle } from 'lucide-react';
import type {
  AuditViewId,
  BooksColumnMapping,
  EngagementMeta,
  GstrColumnMapping,
  GstrSectionKey,
  GstrSheetSelection,
  RawWorkbookState,
  ReasonCode,
  ReconciliationResult,
} from './types/gst';
import {
  autoDetectBooksMapping,
  autoDetectGstrMapping,
  autoDetectGstrSheets,
  parseSpreadsheetFile,
} from './utils/gstUtils';
import { runGstReconciliation } from './utils/reconciliationEngine';
import { buildSampleDatasets, INITIAL_ENGAGEMENT_META } from './utils/sampleData';
import { exportReconciliationWorkbook } from './utils/excelExporter';
import { Sidebar } from './components/Sidebar';
import { UploadAndMappingView } from './components/UploadAndMappingView';
import { SummaryView } from './components/SummaryView';
import { MonthlyScheduleView } from './components/MonthlyScheduleView';
import { ExceptionsView } from './components/ExceptionsView';
import { SourceAndHsnView, type SourceTabId } from './components/SourceAndHsnView';

const EMPTY_BOOKS_MAP: BooksColumnMapping = {
  docNo: '',
  docDate: '',
  gstin: '',
  partyName: '',
  placeOfSupply: '',
  gstTreatment: '',
  shippingBillNo: '',
  hsnCode: '',
  taxRate: '',
  taxableValue: '',
  igst: '',
  cgst: '',
  sgst: '',
  cess: '',
  invoiceValue: '',
  originalInvNo: '',
  status: '',
};

const EMPTY_GSTR_MAP: GstrColumnMapping = {
  docNo: '',
  originalDocNo: '',
  originalDocDate: '',
  docDate: '',
  returnPeriod: '',
  gstin: '',
  partyName: '',
  placeOfSupply: '',
  exportType: '',
  shippingBillNo: '',
  portCode: '',
  taxRate: '',
  taxableValue: '',
  igst: '',
  cgst: '',
  sgst: '',
  cess: '',
  invoiceValue: '',
  noteType: '',
  hsnCode: '',
  hsnDesc: '',
  uqc: '',
  quantity: '',
};

const VIEW_TITLES: Record<AuditViewId, string> = {
  upload: 'Data Upload & Mapping',
  summary: 'Sheet 1 · Executive Summary',
  monthly: 'Sheet 2 · GSTR 1 Vs Books',
  exceptions: 'Sheet 3 · Invoice Exceptions',
  sources: 'Sheets 4–14 · Source Tabs & HSN',
};

export default function App() {
  const [activeView, setActiveView] = useState<AuditViewId>('upload');
  const [meta, setMeta] = useState<EngagementMeta>({ ...INITIAL_ENGAGEMENT_META });

  // Raw uploaded workbooks
  const [invoicesWb, setInvoicesWb] = useState<RawWorkbookState | null>(null);
  const [invoicesSheet, setInvoicesSheet] = useState<string>('');
  const [invoicesMapping, setInvoicesMapping] = useState<BooksColumnMapping>({ ...EMPTY_BOOKS_MAP });

  const [creditNotesWb, setCreditNotesWb] = useState<RawWorkbookState | null>(null);
  const [creditNotesSheet, setCreditNotesSheet] = useState<string>('');
  const [creditNotesMapping, setCreditNotesMapping] = useState<BooksColumnMapping>({ ...EMPTY_BOOKS_MAP });

  const [gstrWb, setGstrWb] = useState<RawWorkbookState | null>(null);
  const [gstrSheets, setGstrSheets] = useState<GstrSheetSelection>({
    b2b: '',
    b2c: '',
    b2ba: '',
    exp: '',
    cdnr: '',
    cdnra: '',
    cdnur: '',
    cdnura: '',
    hsn: '',
  });
  const [gstrMappings, setGstrMappings] = useState<Record<GstrSectionKey, GstrColumnMapping>>({
    b2b: { ...EMPTY_GSTR_MAP },
    b2c: { ...EMPTY_GSTR_MAP },
    b2ba: { ...EMPTY_GSTR_MAP },
    exp: { ...EMPTY_GSTR_MAP },
    cdnr: { ...EMPTY_GSTR_MAP },
    cdnra: { ...EMPTY_GSTR_MAP },
    cdnur: { ...EMPTY_GSTR_MAP },
    cdnura: { ...EMPTY_GSTR_MAP },
    hsn: { ...EMPTY_GSTR_MAP },
  });

  const [result, setResult] = useState<ReconciliationResult | null>(null);
  const [caRemarks, setCaRemarks] = useState<Record<string, string>>({});
  const [parseError, setParseError] = useState<string | null>(null);
  const [isParsing, setIsParsing] = useState(false);
  const [isExporting, setIsExporting] = useState(false);
  const [toastMessage, setToastMessage] = useState<string | null>(null);
  const [showLeaveModal, setShowLeaveModal] = useState(false);
  const historyGuardedRef = useRef(false);

  // Drill-down navigation state
  const [exceptionReasonFilter, setExceptionReasonFilter] = useState<ReasonCode | 'ALL'>('ALL');
  const [exceptionMonthFilter, setExceptionMonthFilter] = useState<string>('ALL');
  const [activeSourceTab, setActiveSourceTab] = useState<SourceTabId>('Books_Invoices');

  const hasUnsavedWork = Boolean(
    invoicesWb ||
      creditNotesWb ||
      gstrWb ||
      result ||
      Object.keys(caRemarks).length > 0 ||
      meta.clientName.trim() ||
      meta.gstin.trim() ||
      meta.preparedBy.trim() ||
      meta.designation.trim() ||
      meta.firmName.trim(),
  );

  // Warn users before refreshing, closing, or navigating away when unsaved work exists
  useEffect(() => {
    if (!hasUnsavedWork) {
      window.onbeforeunload = null;
      return;
    }

    const warningMessage =
      'Refreshing or leaving this page will result in the loss of all current reconciliation data and unsaved mappings. Do you want to continue?';

    window.onbeforeunload = (e: BeforeUnloadEvent) => {
      e.preventDefault();
      e.returnValue = warningMessage;
      return warningMessage;
    };

    return () => {
      window.onbeforeunload = null;
    };
  }, [hasUnsavedWork]);

  // Also guard browser Back button so accidental back navigation shows a caution dialog
  useEffect(() => {
    if (!hasUnsavedWork) return;

    if (!historyGuardedRef.current) {
      try {
        window.history.pushState({ gstReconGuard: true }, '');
        historyGuardedRef.current = true;
      } catch {
        // Ignore history pushState errors in restricted sandbox contexts
      }
    }

    const handlePopState = () => {
      setShowLeaveModal(true);
    };

    window.addEventListener('popstate', handlePopState);
    return () => {
      window.removeEventListener('popstate', handlePopState);
    };
  }, [hasUnsavedWork]);

  const handleStayOnPage = () => {
    setShowLeaveModal(false);
    try {
      window.history.pushState({ gstReconGuard: true }, '');
      historyGuardedRef.current = true;
    } catch {
      // Ignore history errors
    }
  };

  const handleConfirmLeave = () => {
    setShowLeaveModal(false);
    window.onbeforeunload = null;
    historyGuardedRef.current = false;
    window.history.back();
  };

  const showToast = useCallback((msg: string) => {
    setToastMessage(msg);
    setTimeout(() => {
      setToastMessage((prev) => (prev === msg ? null : prev));
    }, 3600);
  }, []);

  const handleChangeMeta = (nextMeta: EngagementMeta) => {
    setMeta(nextMeta);
    setResult((prev) => (prev ? { ...prev, meta: nextMeta } : prev));
  };

  const handleUploadFile = async (slot: 'invoices' | 'creditNotes' | 'gstr1', file: File) => {
    setParseError(null);
    setIsParsing(true);
    try {
      const parsed = await parseSpreadsheetFile(file);
      if (parsed.sheetNames.length === 0) {
        throw new Error(`No readable worksheets found in ${file.name}.`);
      }

      if (slot === 'invoices') {
        const firstSheet = parsed.sheetNames[0];
        setInvoicesWb(parsed);
        setInvoicesSheet(firstSheet);
        setInvoicesMapping(autoDetectBooksMapping(parsed.sheets[firstSheet]?.headers ?? [], false));
        showToast(`Loaded Zoho Output Invoices (${parsed.sheets[firstSheet]?.rows.length ?? 0} rows)`);
      } else if (slot === 'creditNotes') {
        const firstSheet = parsed.sheetNames[0];
        setCreditNotesWb(parsed);
        setCreditNotesSheet(firstSheet);
        setCreditNotesMapping(autoDetectBooksMapping(parsed.sheets[firstSheet]?.headers ?? [], true));
        showToast(`Loaded Zoho Credit Notes (${parsed.sheets[firstSheet]?.rows.length ?? 0} rows)`);
      } else {
        const detected = autoDetectGstrSheets(parsed.sheetNames);
        setGstrWb(parsed);
        setGstrSheets(detected);
        setGstrMappings({
          b2b: autoDetectGstrMapping(parsed.sheets[detected.b2b]?.headers ?? [], 'b2b'),
          b2c: autoDetectGstrMapping(parsed.sheets[detected.b2c]?.headers ?? [], 'b2c'),
          b2ba: autoDetectGstrMapping(parsed.sheets[detected.b2ba]?.headers ?? [], 'b2ba'),
          exp: autoDetectGstrMapping(parsed.sheets[detected.exp]?.headers ?? [], 'exp'),
          cdnr: autoDetectGstrMapping(parsed.sheets[detected.cdnr]?.headers ?? [], 'cdnr'),
          cdnra: autoDetectGstrMapping(parsed.sheets[detected.cdnra]?.headers ?? [], 'cdnra'),
          cdnur: autoDetectGstrMapping(parsed.sheets[detected.cdnur]?.headers ?? [], 'cdnur'),
          cdnura: autoDetectGstrMapping(parsed.sheets[detected.cdnura]?.headers ?? [], 'cdnura'),
          hsn: autoDetectGstrMapping(parsed.sheets[detected.hsn]?.headers ?? [], 'hsn'),
        });
        showToast(`Loaded Consolidated GSTR-1 (${parsed.sheetNames.length} sheets detected)`);
      }
    } catch (err) {
      setParseError(err instanceof Error ? err.message : 'Unable to parse spreadsheet file.');
    } finally {
      setIsParsing(false);
    }
  };

  const handleInvoicesSheetChange = (sheetName: string) => {
    setInvoicesSheet(sheetName);
    if (invoicesWb?.sheets[sheetName]) {
      setInvoicesMapping(autoDetectBooksMapping(invoicesWb.sheets[sheetName].headers, false));
    }
  };

  const handleCreditNotesSheetChange = (sheetName: string) => {
    setCreditNotesSheet(sheetName);
    if (creditNotesWb?.sheets[sheetName]) {
      setCreditNotesMapping(autoDetectBooksMapping(creditNotesWb.sheets[sheetName].headers, true));
    }
  };

  const handleGstrSheetsChange = (next: GstrSheetSelection) => {
    setGstrSheets(next);
    if (!gstrWb) return;
    setGstrMappings((prev) => ({
      b2b: next.b2b !== gstrSheets.b2b ? autoDetectGstrMapping(gstrWb.sheets[next.b2b]?.headers ?? [], 'b2b') : prev.b2b,
      b2c: next.b2c !== gstrSheets.b2c ? autoDetectGstrMapping(gstrWb.sheets[next.b2c]?.headers ?? [], 'b2c') : prev.b2c,
      b2ba: next.b2ba !== gstrSheets.b2ba ? autoDetectGstrMapping(gstrWb.sheets[next.b2ba]?.headers ?? [], 'b2ba') : prev.b2ba,
      exp: next.exp !== gstrSheets.exp ? autoDetectGstrMapping(gstrWb.sheets[next.exp]?.headers ?? [], 'exp') : prev.exp,
      cdnr: next.cdnr !== gstrSheets.cdnr ? autoDetectGstrMapping(gstrWb.sheets[next.cdnr]?.headers ?? [], 'cdnr') : prev.cdnr,
      cdnra: next.cdnra !== gstrSheets.cdnra ? autoDetectGstrMapping(gstrWb.sheets[next.cdnra]?.headers ?? [], 'cdnra') : prev.cdnra,
      cdnur: next.cdnur !== gstrSheets.cdnur ? autoDetectGstrMapping(gstrWb.sheets[next.cdnur]?.headers ?? [], 'cdnur') : prev.cdnur,
      cdnura: next.cdnura !== gstrSheets.cdnura ? autoDetectGstrMapping(gstrWb.sheets[next.cdnura]?.headers ?? [], 'cdnura') : prev.cdnura,
      hsn: next.hsn !== gstrSheets.hsn ? autoDetectGstrMapping(gstrWb.sheets[next.hsn]?.headers ?? [], 'hsn') : prev.hsn,
    }));
  };

  const handleRunReconciliation = () => {
    setParseError(null);
    if (!invoicesWb || !gstrWb) {
      setParseError('Please upload both the Zoho Output Invoice dump and Consolidated GSTR-1 workbook first.');
      return;
    }
    if (!invoicesMapping.docNo || !invoicesMapping.taxableValue) {
      setParseError('Zoho Output Invoices mapping is missing Document No. or Taxable Value. Open the Mapping Fallback panel to map required fields.');
      return;
    }
    try {
      const recon = runGstReconciliation({
        meta,
        invoicesWb,
        invoicesSheet,
        invoicesMapping,
        creditNotesWb,
        creditNotesSheet,
        creditNotesMapping,
        gstrWb,
        gstrSheets,
        gstrMappings,
        existingRemarks: caRemarks,
      });
      setResult(recon);
      setActiveView('summary');
      showToast(`Reconciliation complete — ${recon.stats.exceptionCount} exception(s) identified`);
    } catch (err) {
      setParseError(err instanceof Error ? err.message : 'Error running reconciliation.');
    }
  };

  const handleLoadSample = () => {
    setParseError(null);
    const sample = buildSampleDatasets();
    const invSheet = sample.invoicesWb.sheetNames[0];
    const cnSheet = sample.creditNotesWb.sheetNames[0];
    const detectedGstr = autoDetectGstrSheets(sample.gstrWb.sheetNames);

    const invMap = autoDetectBooksMapping(sample.invoicesWb.sheets[invSheet].headers, false);
    const cnMap = autoDetectBooksMapping(sample.creditNotesWb.sheets[cnSheet].headers, true);
    const gMap: Record<GstrSectionKey, GstrColumnMapping> = {
      b2b: autoDetectGstrMapping(sample.gstrWb.sheets[detectedGstr.b2b]?.headers ?? [], 'b2b'),
      b2c: autoDetectGstrMapping(sample.gstrWb.sheets[detectedGstr.b2c]?.headers ?? [], 'b2c'),
      b2ba: autoDetectGstrMapping(sample.gstrWb.sheets[detectedGstr.b2ba]?.headers ?? [], 'b2ba'),
      exp: autoDetectGstrMapping(sample.gstrWb.sheets[detectedGstr.exp]?.headers ?? [], 'exp'),
      cdnr: autoDetectGstrMapping(sample.gstrWb.sheets[detectedGstr.cdnr]?.headers ?? [], 'cdnr'),
      cdnra: autoDetectGstrMapping(sample.gstrWb.sheets[detectedGstr.cdnra]?.headers ?? [], 'cdnra'),
      cdnur: autoDetectGstrMapping(sample.gstrWb.sheets[detectedGstr.cdnur]?.headers ?? [], 'cdnur'),
      cdnura: autoDetectGstrMapping(sample.gstrWb.sheets[detectedGstr.cdnura]?.headers ?? [], 'cdnura'),
      hsn: autoDetectGstrMapping(sample.gstrWb.sheets[detectedGstr.hsn]?.headers ?? [], 'hsn'),
    };

    const mergedMeta: EngagementMeta = {
      ...sample.meta,
      preparedBy: meta.preparedBy || sample.meta.preparedBy,
      designation: meta.designation || sample.meta.designation,
      firmName: meta.firmName || sample.meta.firmName,
    };

    setMeta(mergedMeta);
    setInvoicesWb(sample.invoicesWb);
    setInvoicesSheet(invSheet);
    setInvoicesMapping(invMap);
    setCreditNotesWb(sample.creditNotesWb);
    setCreditNotesSheet(cnSheet);
    setCreditNotesMapping(cnMap);
    setGstrWb(sample.gstrWb);
    setGstrSheets(detectedGstr);
    setGstrMappings(gMap);

    const recon = runGstReconciliation({
      meta: mergedMeta,
      invoicesWb: sample.invoicesWb,
      invoicesSheet: invSheet,
      invoicesMapping: invMap,
      creditNotesWb: sample.creditNotesWb,
      creditNotesSheet: cnSheet,
      creditNotesMapping: cnMap,
      gstrWb: sample.gstrWb,
      gstrSheets: detectedGstr,
      gstrMappings: gMap,
      existingRemarks: {},
    });
    setCaRemarks({});
    setResult(recon);
    setActiveView('summary');
    showToast('Loaded Sample FY 2025-26 dataset and generated CA reconciliation');
  };

  const handleUpdateRemark = (exceptionId: string, remark: string) => {
    setCaRemarks((prev) => ({ ...prev, [exceptionId]: remark }));
    setResult((prev) => {
      if (!prev) return prev;
      return {
        ...prev,
        exceptions: prev.exceptions.map((ex) => (ex.id === exceptionId ? { ...ex, caRemark: remark } : ex)),
      };
    });
  };

  const handleExportExcel = async () => {
    if (!result) return;
    setIsExporting(true);
    try {
      await exportReconciliationWorkbook({ ...result, meta });
      showToast('Exported formula-linked CA Excel Working Paper (.xlsx)');
    } catch (err) {
      setParseError(err instanceof Error ? err.message : 'Failed to generate Excel workbook.');
    } finally {
      setIsExporting(false);
    }
  };

  const handleJumpToExceptions = (filters: { reason?: ReasonCode | 'ALL'; month?: string }) => {
    setExceptionReasonFilter(filters.reason ?? 'ALL');
    setExceptionMonthFilter(filters.month ?? 'ALL');
    setActiveView('exceptions');
  };

  const handleJumpToSourceTab = (tab: string) => {
    setActiveSourceTab(tab as SourceTabId);
    setActiveView('sources');
  };

  return (
    <div className="min-h-screen flex bg-[#F8FAFC] text-[#0F172A]">
      {/* Left Navigation Sidebar */}
      <Sidebar activeView={activeView} onSelectView={setActiveView} meta={meta} result={result} />

      {/* Main Content Shell */}
      <div className="flex-1 min-w-0 flex flex-col">
        {/* Top Bar Contract: Breadcrumb on Left, Single Primary CTA on Right */}
        <header className="h-14 px-6 bg-white border-b border-slate-200 flex items-center justify-between gap-6 sticky top-0 z-30">
          <div className="flex items-center gap-2 text-[13px] min-w-0">
            <span className="text-slate-500 whitespace-nowrap">GST Output Reconciliation</span>
            <span className="text-slate-300">/</span>
            <span className="font-medium text-[#0F172A] truncate">{VIEW_TITLES[activeView]}</span>
          </div>

          <div className="flex items-center gap-3 shrink-0">
            <button
              type="button"
              disabled={!result || isExporting}
              onClick={handleExportExcel}
              className={`inline-flex items-center gap-2 px-4 py-2 text-[13px] font-medium rounded-md transition-colors whitespace-nowrap shrink-0 ${
                result && !isExporting
                  ? 'bg-[#0F172A] text-white hover:bg-slate-800 cursor-pointer'
                  : 'bg-slate-100 text-slate-400 cursor-not-allowed'
              }`}
            >
              <Download className="w-4 h-4 shrink-0" />
              {isExporting ? 'Generating Working Paper...' : 'Export Excel Working Paper'}
            </button>
          </div>
        </header>

        {/* Active Audit Workspace Viewport */}
        <main className="flex-1 p-6 lg:p-8 max-w-[1440px] w-full mx-auto">
          {activeView === 'upload' && (
            <UploadAndMappingView
              meta={meta}
              onChangeMeta={handleChangeMeta}
              invoicesWb={invoicesWb}
              invoicesSheet={invoicesSheet}
              onChangeInvoicesSheet={handleInvoicesSheetChange}
              invoicesMapping={invoicesMapping}
              onChangeInvoicesMapping={setInvoicesMapping}
              creditNotesWb={creditNotesWb}
              creditNotesSheet={creditNotesSheet}
              onChangeCreditNotesSheet={handleCreditNotesSheetChange}
              creditNotesMapping={creditNotesMapping}
              onChangeCreditNotesMapping={setCreditNotesMapping}
              gstrWb={gstrWb}
              gstrSheets={gstrSheets}
              onChangeGstrSheets={handleGstrSheetsChange}
              gstrMappings={gstrMappings}
              onChangeGstrMapping={(section, m) => setGstrMappings((prev) => ({ ...prev, [section]: m }))}
              onUploadFile={handleUploadFile}
              onLoadSample={handleLoadSample}
              onRunReconciliation={handleRunReconciliation}
              parseError={parseError}
              isParsing={isParsing}
            />
          )}

          {activeView === 'summary' && result && (
            <SummaryView
              result={result}
              onNavigateView={setActiveView}
              onJumpToExceptions={handleJumpToExceptions}
              onJumpToSourceTab={handleJumpToSourceTab}
            />
          )}

          {activeView === 'monthly' && result && (
            <MonthlyScheduleView
              result={result}
              onSelectMonthExceptions={(month) => handleJumpToExceptions({ reason: 'ALL', month })}
            />
          )}

          {activeView === 'exceptions' && result && (
            <ExceptionsView
              result={result}
              initialReasonFilter={exceptionReasonFilter}
              initialMonthFilter={exceptionMonthFilter}
              onClearExternalFilters={() => {
                setExceptionReasonFilter('ALL');
                setExceptionMonthFilter('ALL');
              }}
              onUpdateRemark={handleUpdateRemark}
              onJumpToSourceTab={handleJumpToSourceTab}
            />
          )}

          {activeView === 'sources' && result && (
            <SourceAndHsnView
              result={result}
              activeTab={activeSourceTab}
              onChangeTab={setActiveSourceTab}
            />
          )}
        </main>
      </div>

      {/* Navigation Leave / Back Caution Modal */}
      {showLeaveModal && (
        <div
          role="dialog"
          aria-modal="true"
          aria-labelledby="leave-guard-title"
          className="fixed inset-0 z-50 bg-slate-900/45 flex items-center justify-center p-4"
        >
          <div className="bg-white border border-slate-200 rounded-lg shadow-xl max-w-md w-full p-6 space-y-4">
            <div className="flex items-start gap-3">
              <div className="p-2 rounded-md bg-amber-50 text-amber-700 shrink-0">
                <AlertTriangle className="w-5 h-5" />
              </div>
              <div className="space-y-1">
                <h2 id="leave-guard-title" className="text-[15px] font-semibold text-[#0F172A]">
                  Leave or go back? Unsaved data will be lost
                </h2>
                <p className="text-[13px] text-slate-600 leading-relaxed">
                  Going back or refreshing this page will permanently clear your uploaded workbooks, column mappings, reconciliation results, and CA remarks. Export your Excel working paper first if you need to keep your progress.
                </p>
              </div>
            </div>
            <div className="flex items-center justify-end gap-2.5 pt-2">
              <button
                type="button"
                onClick={handleConfirmLeave}
                className="px-3.5 py-2 text-[13px] font-medium text-red-700 bg-white border border-red-200 rounded-md hover:bg-red-50 transition-colors cursor-pointer"
              >
                Leave &amp; Discard Data
              </button>
              <button
                type="button"
                onClick={handleStayOnPage}
                className="px-4 py-2 text-[13px] font-medium text-white bg-[#0F172A] rounded-md hover:bg-slate-800 transition-colors cursor-pointer"
              >
                Stay on Page
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Subtle Toast Confirmation */}
      {toastMessage && (
        <div
          role="status"
          className="fixed bottom-5 right-5 z-50 flex items-center gap-2.5 px-4 py-2.5 bg-[#0F172A] text-white text-[13px] rounded-md shadow-lg"
        >
          <CheckCircle2 className="w-4 h-4 text-emerald-400 shrink-0" />
          <span>{toastMessage}</span>
        </div>
      )}
    </div>
  );
}
