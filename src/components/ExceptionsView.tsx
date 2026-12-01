import { useMemo, useState } from 'react';
import { Search, X } from 'lucide-react';
import type { ReasonCode, ReconciliationResult } from '../types/gst';
import { formatDateIN, formatINR } from '../utils/gstUtils';

interface ExceptionsViewProps {
  result: ReconciliationResult;
  initialReasonFilter: ReasonCode | 'ALL';
  initialMonthFilter: string;
  onClearExternalFilters: () => void;
  onUpdateRemark: (exceptionId: string, remark: string) => void;
  onJumpToSourceTab: (tab: string) => void;
}

export function ExceptionsView({
  result,
  initialReasonFilter,
  initialMonthFilter,
  onClearExternalFilters,
  onUpdateRemark,
  onJumpToSourceTab,
}: ExceptionsViewProps) {
  const [searchQuery, setSearchQuery] = useState('');
  const [reasonFilter, setReasonFilter] = useState<ReasonCode | 'ALL'>(initialReasonFilter);
  const [monthFilter, setMonthFilter] = useState<string>(initialMonthFilter);
  const [docTypeFilter, setDocTypeFilter] = useState<string>('ALL');

  // Sync external drill-down clicks when props update
  const activeReason = initialReasonFilter !== 'ALL' && reasonFilter === 'ALL' ? initialReasonFilter : reasonFilter;
  const activeMonth = initialMonthFilter !== 'ALL' && monthFilter === 'ALL' ? initialMonthFilter : monthFilter;

  const availableReasons = useMemo(() => {
    const map = new Map<ReasonCode, string>();
    for (const ex of result.exceptions) map.set(ex.reasonCode, ex.reasonLabel);
    return Array.from(map.entries());
  }, [result.exceptions]);

  const availableMonths = useMemo(() => {
    const set = new Set<string>();
    for (const m of result.monthlySchedule) set.add(m.returnMonth);
    return Array.from(set);
  }, [result.monthlySchedule]);

  const filteredExceptions = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return result.exceptions.filter((ex) => {
      if (activeReason !== 'ALL' && ex.reasonCode !== activeReason) return false;
      if (
        activeMonth !== 'ALL' &&
        ex.booksMonth !== activeMonth &&
        ex.gstrMonth !== activeMonth &&
        !ex.relatedMonths?.includes(activeMonth)
      ) {
        return false;
      }
      if (docTypeFilter !== 'ALL' && ex.docType !== docTypeFilter) return false;
      if (q) {
        const hay = `${ex.docNo} ${ex.gstin} ${ex.partyName} ${ex.reasonLabel} ${ex.reasonDetail} ${ex.caRemark}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [result.exceptions, activeReason, activeMonth, docTypeFilter, searchQuery]);

  const filteredDiffTaxable = filteredExceptions.reduce((s, e) => s + e.diff.taxable, 0);
  const filteredDiffTax = filteredExceptions.reduce((s, e) => s + e.diff.totalTax, 0);

  const resetAllFilters = () => {
    setSearchQuery('');
    setReasonFilter('ALL');
    setMonthFilter('ALL');
    setDocTypeFilter('ALL');
    onClearExternalFilters();
  };

  const hasActiveFilter =
    searchQuery.trim() !== '' || activeReason !== 'ALL' || activeMonth !== 'ALL' || docTypeFilter !== 'ALL';

  return (
    <div className="space-y-6">
      {/* Header */}
      <div className="flex flex-col md:flex-row md:items-end justify-between gap-4">
        <div className="space-y-1">
          <div className="text-[12px] text-slate-500">
            Sheet 3 · Invoice_Exceptions · Normalized Invoice No. + GSTIN matching · Remarks carry into Excel export
          </div>
          <h1 className="text-[22px] font-semibold tracking-tight text-[#0F172A]">
            Invoice-wise Discrepancies & Audit Reasons
          </h1>
        </div>
        <div className="text-[13px] font-ledger text-slate-700 whitespace-nowrap">
          Showing {filteredExceptions.length} of {result.exceptions.length} · Taxable Δ{' '}
          <span className="font-semibold text-red-700">₹{formatINR(filteredDiffTaxable, true)}</span> · Tax Δ{' '}
          <span className="font-semibold text-red-700">₹{formatINR(filteredDiffTax, true)}</span>
        </div>
      </div>

      {/* Filter Toolbar */}
      <div className="bg-white border border-slate-200 rounded-lg p-3.5 flex flex-wrap items-center gap-3">
        <div className="relative flex-1 min-w-[220px]">
          <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
          <input
            type="text"
            value={searchQuery}
            onChange={(e) => setSearchQuery(e.target.value)}
            placeholder="Search invoice no, GSTIN, customer, or reason..."
            className="w-full h-9 pl-9 pr-3 text-[13px] bg-white border border-slate-300 rounded-md text-[#0F172A] focus:outline-none focus:ring-2 focus:ring-[#0F172A]"
          />
        </div>

        <select
          value={activeReason}
          onChange={(e) => {
            onClearExternalFilters();
            setReasonFilter(e.target.value as ReasonCode | 'ALL');
          }}
          className="h-9 px-2.5 text-[13px] bg-white border border-slate-300 rounded-md text-[#0F172A] focus:outline-none focus:ring-2 focus:ring-[#0F172A]"
        >
          <option value="ALL">All Variance Reasons</option>
          {availableReasons.map(([code, label]) => (
            <option key={code} value={code}>
              {label}
            </option>
          ))}
        </select>

        <select
          value={activeMonth}
          onChange={(e) => {
            onClearExternalFilters();
            setMonthFilter(e.target.value);
          }}
          className="h-9 px-2.5 text-[13px] bg-white border border-slate-300 rounded-md text-[#0F172A] focus:outline-none focus:ring-2 focus:ring-[#0F172A]"
        >
          <option value="ALL">All Months</option>
          {availableMonths.map((m) => (
            <option key={m} value={m}>
              {m}
            </option>
          ))}
        </select>

        <select
          value={docTypeFilter}
          onChange={(e) => setDocTypeFilter(e.target.value)}
          className="h-9 px-2.5 text-[13px] bg-white border border-slate-300 rounded-md text-[#0F172A] focus:outline-none focus:ring-2 focus:ring-[#0F172A]"
        >
          <option value="ALL">All Document Types</option>
          <option value="Invoice (B2B)">Invoice (B2B)</option>
          <option value="Invoice (B2C)">Invoice (B2C)</option>
          <option value="Export (EXP)">Export (EXP)</option>
          <option value="Credit Note (CDNR)">Credit Note (CDNR)</option>
          <option value="Credit Note (CDNUR)">Credit Note (CDNUR)</option>
          <option value="Amendment (B2BA)">Amendment (B2BA)</option>
          <option value="CN Amendment (CDNRA)">CN Amendment (CDNRA)</option>
          <option value="CN Amendment (CDNURA)">CN Amendment (CDNURA)</option>
          <option value="Invoice & CN (Nullified)">Invoice &amp; CN (Nullified)</option>
        </select>

        {hasActiveFilter && (
          <button
            type="button"
            onClick={resetAllFilters}
            className="inline-flex items-center gap-1 px-2.5 h-9 text-[12px] font-medium text-slate-600 hover:text-[#0F172A] cursor-pointer whitespace-nowrap"
          >
            <X className="w-3.5 h-3.5" /> Reset
          </button>
        )}
      </div>

      {/* Exceptions Table */}
      <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        {filteredExceptions.length === 0 ? (
          <div className="p-10 text-center text-[13px] text-slate-500">
            No exception records match the current filter criteria.
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-[12.5px]">
              <thead>
                <tr className="bg-slate-50 border-b border-slate-200 text-[11.5px] font-medium text-slate-600">
                  <th className="px-4 py-2.5 text-left whitespace-nowrap">Document & Party</th>
                  <th className="px-3 py-2.5 text-left whitespace-nowrap">Period (Books / GSTR-1)</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">Books Taxable</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">GSTR-1 Taxable</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">Diff Taxable</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">Diff Total Tax</th>
                  <th className="px-4 py-2.5 text-left">Audit Reason & Finding</th>
                  <th className="px-4 py-2.5 text-left whitespace-nowrap">CA Remarks (Exported)</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {filteredExceptions.map((ex) => (
                  <tr key={ex.id} className="hover:bg-slate-50/70 align-top">
                    <td className="px-4 py-3 min-w-[210px]">
                      <div className="font-ledger font-semibold text-[#0F172A]">{ex.docNo}</div>
                      <div className="text-[12px] text-slate-700 mt-0.5">{ex.partyName}</div>
                      <div className="text-[11px] font-ledger text-slate-500 mt-0.5">
                        {ex.docType} · {ex.gstin || 'URP'}
                      </div>
                    </td>

                    <td className="px-3 py-3 whitespace-nowrap text-[12px] text-slate-700">
                      <div>Books: <span className="font-medium text-[#0F172A]">{ex.booksMonth}</span></div>
                      <div className="mt-0.5">GSTR-1: <span className="font-medium text-[#0F172A]">{ex.gstrMonth}</span></div>
                      {(ex.gstrDate || ex.booksDate) && (
                        <div className="mt-0.5 text-[11px] font-ledger text-slate-500">
                          Date: {formatDateIN(ex.gstrDate || ex.booksDate)}
                        </div>
                      )}
                      <button
                        type="button"
                        onClick={() => onJumpToSourceTab(ex.sourceLinkSheet)}
                        className="mt-1 text-[11px] font-medium text-blue-700 hover:underline cursor-pointer"
                      >
                        {ex.sourceLinkSheet} →
                      </button>
                    </td>

                    <td className="px-3 py-3 text-right font-ledger text-slate-800 whitespace-nowrap">
                      <div>{formatINR(ex.books.taxable)}</div>
                      <div className="text-[11px] text-slate-500">Tax {formatINR(ex.books.totalTax)}</div>
                    </td>

                    <td className="px-3 py-3 text-right font-ledger text-slate-800 whitespace-nowrap">
                      <div>{formatINR(ex.gstr1.taxable)}</div>
                      <div className="text-[11px] text-slate-500">Tax {formatINR(ex.gstr1.totalTax)}</div>
                    </td>

                    <td
                      className={`px-3 py-3 text-right font-ledger whitespace-nowrap ${
                        Math.abs(ex.diff.taxable) > result.meta.tolerance ? 'text-red-700 font-medium' : 'text-slate-600'
                      }`}
                    >
                      {formatINR(ex.diff.taxable, true)}
                    </td>

                    <td className="px-3 py-3 text-right font-ledger whitespace-nowrap">
                      <div
                        className={`font-semibold ${
                          Math.abs(ex.diff.totalTax) > result.meta.tolerance
                            ? 'text-red-700'
                            : ex.reasonCode === 'TAX_HEAD_MISMATCH'
                              ? 'text-amber-700'
                              : 'text-emerald-700'
                        }`}
                      >
                        {formatINR(ex.diff.totalTax, true)}
                      </div>
                      {(Math.abs(ex.diff.igst) > 0.01 || Math.abs(ex.diff.cgst) > 0.01) && (
                        <div className="text-[10.5px] text-slate-500 mt-0.5">
                          I:{formatINR(ex.diff.igst, true)} / C:{formatINR(ex.diff.cgst, true)}
                        </div>
                      )}
                    </td>

                    <td className="px-4 py-3 min-w-[260px] max-w-[340px]">
                      <div
                        className={`text-[12.5px] font-semibold ${
                          ex.severity === 'error'
                            ? 'text-red-700'
                            : ex.severity === 'warning'
                              ? 'text-amber-700'
                              : 'text-emerald-700'
                        }`}
                      >
                        {ex.reasonLabel}
                      </div>
                      <p className="text-[12px] text-slate-600 mt-0.5 leading-relaxed">{ex.reasonDetail}</p>
                    </td>

                    <td className="px-4 py-3 min-w-[200px]">
                      <input
                        type="text"
                        value={ex.caRemark}
                        onChange={(e) => onUpdateRemark(ex.id, e.target.value)}
                        placeholder="Add CA audit note..."
                        className="w-full h-8 px-2.5 text-[12px] bg-slate-50 border border-slate-200 rounded focus:bg-white focus:outline-none focus:ring-2 focus:ring-[#0F172A]"
                      />
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
}
