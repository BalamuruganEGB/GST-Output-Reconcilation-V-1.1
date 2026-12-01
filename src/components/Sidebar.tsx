import {
  FileSpreadsheet,
  LayoutDashboard,
  CalendarRange,
  AlertTriangle,
  Database,
  Upload,
} from 'lucide-react';
import type { AuditViewId, EngagementMeta, ReconciliationResult } from '../types/gst';

interface SidebarProps {
  activeView: AuditViewId;
  onSelectView: (view: AuditViewId) => void;
  meta: EngagementMeta;
  result: ReconciliationResult | null;
}

const NAV_ITEMS: Array<{
  id: AuditViewId;
  label: string;
  sheetHint: string;
  icon: typeof Upload;
  requiresResult: boolean;
}> = [
  { id: 'upload', label: 'Data Upload & Mapping', sheetHint: 'Inputs', icon: Upload, requiresResult: false },
  { id: 'summary', label: 'Executive Summary', sheetHint: 'Sheet 1', icon: LayoutDashboard, requiresResult: true },
  { id: 'monthly', label: 'GSTR-1 vs Books', sheetHint: 'Sheet 2', icon: CalendarRange, requiresResult: true },
  { id: 'exceptions', label: 'Invoice Exceptions', sheetHint: 'Sheet 3', icon: AlertTriangle, requiresResult: true },
  { id: 'sources', label: 'Source Tabs & HSN', sheetHint: 'Sheets 4–14', icon: Database, requiresResult: true },
];

export function Sidebar({ activeView, onSelectView, meta, result }: SidebarProps) {
  return (
    <aside className="w-[256px] shrink-0 bg-white border-r border-slate-200 flex flex-col justify-between min-h-screen sticky top-0 h-screen">
      <div>
        {/* Brand Zone */}
        <div className="h-14 px-5 flex items-center gap-2.5 border-b border-slate-200">
          <FileSpreadsheet className="w-5 h-5 text-[#0F172A] shrink-0" strokeWidth={1.75} />
          <span className="font-semibold text-[15px] tracking-tight text-[#0F172A] whitespace-nowrap truncate">
            GST Recon Workbench
          </span>
        </div>

        {/* Workflow Navigation */}
        <nav className="p-3 space-y-1" aria-label="Audit Working Paper Sections">
          <div className="px-2.5 pt-2 pb-1.5 text-[11px] font-medium text-slate-500">
            Audit Working Papers
          </div>
          {NAV_ITEMS.map((item) => {
            const Icon = item.icon;
            const isActive = activeView === item.id;
            const isDisabled = item.requiresResult && !result;
            const exceptionCount = item.id === 'exceptions' && result ? result.stats.exceptionCount : null;

            return (
              <button
                key={item.id}
                type="button"
                disabled={isDisabled}
                onClick={() => onSelectView(item.id)}
                className={`w-full flex items-center justify-between gap-2 px-2.5 py-2 rounded-md text-left text-[13px] transition-colors duration-150 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-[#0F172A] ${
                  isActive
                    ? 'bg-[#0F172A] text-white font-medium'
                    : isDisabled
                      ? 'text-slate-400 cursor-not-allowed'
                      : 'text-slate-700 hover:bg-slate-100 hover:text-[#0F172A]'
                }`}
              >
                <span className="flex items-center gap-2.5 min-w-0">
                  <Icon className="w-4 h-4 shrink-0" strokeWidth={1.75} />
                  <span className="whitespace-nowrap truncate">{item.label}</span>
                </span>
                <span
                  className={`text-[11px] font-ledger shrink-0 ${
                    isActive
                      ? 'text-slate-300'
                      : exceptionCount && exceptionCount > 0
                        ? 'text-red-700 font-medium'
                        : 'text-slate-400'
                  }`}
                >
                  {exceptionCount !== null ? exceptionCount : item.sheetHint}
                </span>
              </button>
            );
          })}
        </nav>

        {/* Active Engagement Summary */}
        <div className="mx-3 mt-4 pt-4 border-t border-slate-200 px-2.5 space-y-2.5">
          <div className="text-[11px] font-medium text-slate-500">Active Engagement</div>
          <div className="space-y-1">
            <div className="text-[13px] font-medium text-[#0F172A] leading-snug break-words">
              {meta.clientName || 'Unnamed Entity'}
            </div>
            <div className="text-[12px] font-ledger text-slate-500">
              {meta.gstin || 'GSTIN not set'}
            </div>
            <div className="text-[12px] text-slate-500">
              {meta.financialYear} · Tolerance ±₹{meta.tolerance.toFixed(2)}
            </div>
            {(meta.preparedBy || meta.firmName) && (
              <div className="text-[11.5px] text-slate-500 pt-1 leading-snug">
                {[meta.preparedBy, meta.designation].filter(Boolean).join(', ')}
                {meta.firmName && (
                  <div className="text-slate-400 truncate">{meta.firmName}</div>
                )}
              </div>
            )}
          </div>

          {result && (
            <div className="pt-2.5 border-t border-slate-100 space-y-1.5 text-[12px]">
              <div className="flex items-center justify-between text-slate-600">
                <span>Books Invoices</span>
                <span className="font-ledger font-medium text-[#0F172A]">{result.stats.totalBooksInvoices}</span>
              </div>
              <div className="flex items-center justify-between text-slate-600">
                <span>Books Credit Notes</span>
                <span className="font-ledger font-medium text-[#0F172A]">{result.stats.totalBooksCN}</span>
              </div>
              {result.stats.excludedVoidInvoices + result.stats.excludedVoidCN > 0 && (
                <div className="flex items-center justify-between text-slate-500">
                  <span>Void Docs Excluded</span>
                  <span className="font-ledger font-medium text-slate-600">
                    {result.stats.excludedVoidInvoices + result.stats.excludedVoidCN}
                  </span>
                </div>
              )}
              <div className="flex items-center justify-between text-slate-600">
                <span>GSTR-1 Records</span>
                <span className="font-ledger font-medium text-[#0F172A]">
                  {result.stats.totalGstrB2B +
                    result.stats.totalGstrB2C +
                    result.stats.totalGstrEXP +
                    result.stats.totalGstrB2BA +
                    result.stats.totalGstrCDNR +
                    result.stats.totalGstrCDNRA +
                    result.stats.totalGstrCDNUR +
                    result.stats.totalGstrCDNURA}
                </span>
              </div>
              <div className="flex items-center justify-between text-slate-600">
                <span>Timing Shifts (Nil Annual)</span>
                <span className="font-ledger font-medium text-amber-700">{result.stats.timingCount}</span>
              </div>
              {result.stats.nullifiedPairCount > 0 && (
                <div className="flex items-center justify-between text-slate-600">
                  <span>Nullified Inv + CN</span>
                  <span className="font-ledger font-medium text-emerald-700">{result.stats.nullifiedPairCount}</span>
                </div>
              )}
              {result.stats.priorFyCount > 0 && (
                <div className="flex items-center justify-between text-slate-600">
                  <span>Prior FY in GSTR-1</span>
                  <span className="font-ledger font-medium text-amber-700">{result.stats.priorFyCount}</span>
                </div>
              )}
              <div className="flex items-center justify-between text-slate-600">
                <span>Net Variances</span>
                <span
                  className={`font-ledger font-medium ${
                    result.stats.exceptionCount > 0 ? 'text-red-700' : 'text-emerald-700'
                  }`}
                >
                  {result.stats.exceptionCount}
                </span>
              </div>
            </div>
          )}
        </div>
      </div>

      {/* Local Processing Assurance */}
      <div className="p-4 border-t border-slate-200 text-[11px] text-slate-500 leading-relaxed">
        100% browser-local processing. Client GSTINs and sales ledgers never leave your machine.
      </div>
    </aside>
  );
}
