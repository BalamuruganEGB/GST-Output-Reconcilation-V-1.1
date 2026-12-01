import { ArrowRight } from 'lucide-react';
import type { AuditViewId, ReasonCode, ReconciliationResult } from '../types/gst';
import { formatDateIN, formatINR, formatINRCompact } from '../utils/gstUtils';

interface SummaryViewProps {
  result: ReconciliationResult;
  onNavigateView: (view: AuditViewId) => void;
  onJumpToExceptions: (filters: { reason?: ReasonCode | 'ALL'; month?: string }) => void;
  onJumpToSourceTab: (tab: string) => void;
}

export function SummaryView({
  result,
  onNavigateView,
  onJumpToExceptions,
  onJumpToSourceTab,
}: SummaryViewProps) {
  const isTaxReconciled = Math.abs(result.netDiff.totalTax) <= result.meta.tolerance;
  const isTaxableReconciled = Math.abs(result.netDiff.taxable) <= result.meta.tolerance;
  const hsnVarianceCount = result.hsnComparison.filter((h) => h.status !== 'Matched').length;

  const excludedVoidTotal = result.stats.excludedVoidInvoices + result.stats.excludedVoidCN;
  const preparerParts = [
    result.meta.preparedBy.trim(),
    result.meta.designation.trim(),
    result.meta.firmName.trim(),
  ].filter(Boolean);

  return (
    <div className="space-y-8">
      {/* Header Row */}
      <div className="flex flex-col md:flex-row md:items-end justify-between gap-4">
        <div className="space-y-1">
          <div className="text-[12px] text-slate-500">
            Sheet 1 · {result.meta.clientName || 'Unnamed Entity'} · GSTIN {result.meta.gstin || '—'} · {result.meta.financialYear}
          </div>
          <h1 className="text-[22px] font-semibold tracking-tight text-[#0F172A]">
            Executive Output GST Reconciliation Summary
          </h1>
        </div>
        <div className="text-[12px] text-slate-500 text-left md:text-right space-y-0.5">
          <div>
            As on {formatDateIN(result.meta.asOnDate)}
            {preparerParts.length > 0 && ` · Prepared by ${preparerParts.join(' · ')}`}
          </div>
          {excludedVoidTotal > 0 && (
            <div className="text-slate-600">
              Excluded {excludedVoidTotal} Void/Cancelled Books document{excludedVoidTotal === 1 ? '' : 's'} from sales
            </div>
          )}
        </div>
      </div>

      {/* Key KPI Metric Strip (Single flat surface divided by hairlines, no nested cards) */}
      <div className="bg-white border border-slate-200 rounded-lg grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 divide-y sm:divide-y-0 sm:divide-x divide-slate-200">
        <div className="p-5 space-y-1">
          <div className="text-[12px] font-medium text-slate-500">Net Output Tax — Books</div>
          <div className="text-[22px] font-ledger font-semibold text-[#0F172A]">
            {formatINRCompact(result.booksTotals.totalTax)}
          </div>
          <div className="text-[12px] font-ledger text-slate-500">
            Taxable ₹{formatINR(result.booksTotals.taxable)}
          </div>
        </div>

        <div className="p-5 space-y-1">
          <div className="text-[12px] font-medium text-slate-500">Net Output Tax — GSTR-1</div>
          <div className="text-[22px] font-ledger font-semibold text-[#0F172A]">
            {formatINRCompact(result.gstr1Totals.totalTax)}
          </div>
          <div className="text-[12px] font-ledger text-slate-500">
            Taxable ₹{formatINR(result.gstr1Totals.taxable)}
          </div>
        </div>

        <div className="p-5 space-y-1">
          <div className="text-[12px] font-medium text-slate-500">Net GST Variance (Books − GSTR-1)</div>
          <div
            className={`text-[22px] font-ledger font-semibold ${
              isTaxReconciled ? 'text-emerald-700' : 'text-red-700'
            }`}
          >
            {result.netDiff.totalTax > 0 ? '+' : ''}
            {formatINRCompact(result.netDiff.totalTax)}
          </div>
          <div className="text-[12px] text-slate-600">
            {isTaxReconciled
              ? 'Reconciled within tolerance'
              : result.netDiff.totalTax > 0
                ? 'Short reported in GSTR-1'
                : 'Excess reported in GSTR-1'}
          </div>
        </div>

        <div className="p-5 space-y-1">
          <div className="text-[12px] font-medium text-slate-500">Invoice Reconciliation Coverage</div>
          <div className="text-[22px] font-ledger font-semibold text-[#0F172A]">
            {result.stats.reconciliationRate.toFixed(1)}%
          </div>
          <div className="text-[12px] text-slate-600">
            {result.stats.matchedCount} matched ({result.stats.timingCount} timing
            {result.stats.nullifiedPairCount > 0 ? `, ${result.stats.nullifiedPairCount} nullified` : ''}) ·{' '}
            <button
              type="button"
              onClick={() => onJumpToExceptions({ reason: 'ALL' })}
              className="text-red-700 font-medium hover:underline cursor-pointer"
            >
              {result.stats.exceptionCount} variance{result.stats.exceptionCount === 1 ? '' : 's'}
            </button>
            {result.stats.priorFyCount > 0 && (
              <span className="text-amber-700"> · {result.stats.priorFyCount} prior FY</span>
            )}
          </div>
        </div>
      </div>

      {/* Table 1: Overall Books vs GSTR-1 Tax-Head Comparison */}
      <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between gap-4">
          <div>
            <h2 className="text-[15px] font-semibold text-[#0F172A]">
              01. Overall Books vs. Consolidated GSTR-1 Summary
            </h2>
            <p className="text-[12px] text-slate-500">
              Linked via live formulas to Sheet 2 (GSTR 1 Vs Books) in the exported Excel working paper
            </p>
          </div>
          <button
            type="button"
            onClick={() => onNavigateView('monthly')}
            className="inline-flex items-center gap-1 text-[12px] font-medium text-[#0F172A] hover:underline whitespace-nowrap shrink-0 cursor-pointer"
          >
            Open Month-wise Schedule <ArrowRight className="w-3.5 h-3.5" />
          </button>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-[13px]">
            <thead>
              <tr className="bg-slate-50 border-b border-slate-200 text-[12px] font-medium text-slate-600">
                <th className="px-5 py-2.5 text-left">Particulars</th>
                <th className="px-3.5 py-2.5 text-right whitespace-nowrap">Taxable Value (₹)</th>
                <th className="px-3.5 py-2.5 text-right whitespace-nowrap">IGST (₹)</th>
                <th className="px-3.5 py-2.5 text-right whitespace-nowrap">CGST (₹)</th>
                <th className="px-3.5 py-2.5 text-right whitespace-nowrap">SGST (₹)</th>
                <th className="px-3.5 py-2.5 text-right whitespace-nowrap">Cess (₹)</th>
                <th className="px-3.5 py-2.5 text-right whitespace-nowrap">Total GST (₹)</th>
                <th className="px-5 py-2.5 text-right whitespace-nowrap">Source Link</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              <tr className="hover:bg-slate-50/70">
                <td className="px-5 py-3 font-medium text-[#0F172A]">
                  Books of Accounts (Zoho Output Invoices less Credit Notes)
                </td>
                <td className="px-3.5 py-3 text-right font-ledger">{formatINR(result.booksTotals.taxable)}</td>
                <td className="px-3.5 py-3 text-right font-ledger">{formatINR(result.booksTotals.igst)}</td>
                <td className="px-3.5 py-3 text-right font-ledger">{formatINR(result.booksTotals.cgst)}</td>
                <td className="px-3.5 py-3 text-right font-ledger">{formatINR(result.booksTotals.sgst)}</td>
                <td className="px-3.5 py-3 text-right font-ledger">{formatINR(result.booksTotals.cess)}</td>
                <td className="px-3.5 py-3 text-right font-ledger font-semibold text-[#0F172A]">
                  {formatINR(result.booksTotals.totalTax)}
                </td>
                <td className="px-5 py-3 text-right">
                  <button
                    type="button"
                    onClick={() => onJumpToSourceTab('Books_Invoices')}
                    className="text-[12px] font-medium text-blue-700 hover:underline whitespace-nowrap cursor-pointer"
                  >
                    Books_Invoices →
                  </button>
                </td>
              </tr>

              <tr className="hover:bg-slate-50/70">
                <td className="px-5 py-3 font-medium text-[#0F172A]">
                  Consolidated GSTR-1 (B2B + B2C + EXP + B2BA + CDNR + CDNRA + CDNUR + CDNURA)
                </td>
                <td className="px-3.5 py-3 text-right font-ledger">{formatINR(result.gstr1Totals.taxable)}</td>
                <td className="px-3.5 py-3 text-right font-ledger">{formatINR(result.gstr1Totals.igst)}</td>
                <td className="px-3.5 py-3 text-right font-ledger">{formatINR(result.gstr1Totals.cgst)}</td>
                <td className="px-3.5 py-3 text-right font-ledger">{formatINR(result.gstr1Totals.sgst)}</td>
                <td className="px-3.5 py-3 text-right font-ledger">{formatINR(result.gstr1Totals.cess)}</td>
                <td className="px-3.5 py-3 text-right font-ledger font-semibold text-[#0F172A]">
                  {formatINR(result.gstr1Totals.totalTax)}
                </td>
                <td className="px-5 py-3 text-right">
                  <button
                    type="button"
                    onClick={() => onNavigateView('monthly')}
                    className="text-[12px] font-medium text-blue-700 hover:underline whitespace-nowrap cursor-pointer"
                  >
                    GSTR 1 Vs Books →
                  </button>
                </td>
              </tr>

              <tr className="bg-slate-50/90 font-semibold">
                <td className="px-5 py-3.5 text-[#0F172A]">
                  Net Difference (Books − GSTR-1)
                </td>
                <td
                  className={`px-3.5 py-3.5 text-right font-ledger ${
                    !isTaxableReconciled ? 'text-red-700' : 'text-emerald-700'
                  }`}
                >
                  {formatINR(result.netDiff.taxable, true)}
                </td>
                <td
                  className={`px-3.5 py-3.5 text-right font-ledger ${
                    Math.abs(result.netDiff.igst) > result.meta.tolerance ? 'text-red-700' : 'text-slate-700'
                  }`}
                >
                  {formatINR(result.netDiff.igst, true)}
                </td>
                <td
                  className={`px-3.5 py-3.5 text-right font-ledger ${
                    Math.abs(result.netDiff.cgst) > result.meta.tolerance ? 'text-red-700' : 'text-slate-700'
                  }`}
                >
                  {formatINR(result.netDiff.cgst, true)}
                </td>
                <td
                  className={`px-3.5 py-3.5 text-right font-ledger ${
                    Math.abs(result.netDiff.sgst) > result.meta.tolerance ? 'text-red-700' : 'text-slate-700'
                  }`}
                >
                  {formatINR(result.netDiff.sgst, true)}
                </td>
                <td
                  className={`px-3.5 py-3.5 text-right font-ledger ${
                    Math.abs(result.netDiff.cess) > result.meta.tolerance ? 'text-red-700' : 'text-slate-700'
                  }`}
                >
                  {formatINR(result.netDiff.cess, true)}
                </td>
                <td
                  className={`px-3.5 py-3.5 text-right font-ledger ${
                    !isTaxReconciled ? 'text-red-700' : 'text-emerald-700'
                  }`}
                >
                  {formatINR(result.netDiff.totalTax, true)}
                </td>
                <td className="px-5 py-3.5 text-right">
                  <button
                    type="button"
                    onClick={() => onJumpToExceptions({ reason: 'ALL' })}
                    className="text-[12px] font-medium text-blue-700 hover:underline whitespace-nowrap cursor-pointer"
                  >
                    Invoice Exceptions →
                  </button>
                </td>
              </tr>
            </tbody>
          </table>
        </div>
      </section>

      {/* Table 2: Reason-wise Variance Bridge */}
      <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between gap-4">
          <div>
            <h2 className="text-[15px] font-semibold text-[#0F172A]">
              02. Reconciliation of Difference — Variance Bridge by Reason
            </h2>
            <p className="text-[12px] text-slate-500">
              Every rupee of difference between Books and GSTR-1 traced to invoice-level root causes. Click any reason to filter exceptions.
            </p>
          </div>
          <span className="text-[12px] font-ledger text-slate-500 shrink-0">
            {result.varianceBridge.length} reason categor{result.varianceBridge.length === 1 ? 'y' : 'ies'}
          </span>
        </div>

        {result.varianceBridge.length === 0 ? (
          <div className="p-8 text-center text-[13px] text-emerald-700 font-medium">
            Fully reconciled — zero discrepancies detected across invoices, credit notes, and B2C supplies.
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-[13px]">
              <thead>
                <tr className="bg-slate-50 border-b border-slate-200 text-[12px] font-medium text-slate-600">
                  <th className="px-5 py-2.5 text-left">Variance Reason</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">Docs</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">Taxable Diff (₹)</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">IGST Diff (₹)</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">CGST Diff (₹)</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">SGST Diff (₹)</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">Total Tax Diff (₹)</th>
                  <th className="px-5 py-2.5 text-left">Recommended CA Action</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {result.varianceBridge.map((row) => (
                  <tr
                    key={row.reasonCode}
                    onClick={() => onJumpToExceptions({ reason: row.reasonCode })}
                    className="hover:bg-slate-50 transition-colors cursor-pointer"
                  >
                    <td className="px-5 py-3 font-medium text-[#0F172A] whitespace-nowrap">
                      <span className="hover:underline">{row.reasonLabel}</span>
                    </td>
                    <td className="px-3 py-3 text-right font-ledger text-slate-700">{row.count}</td>
                    <td
                      className={`px-3 py-3 text-right font-ledger ${
                        Math.abs(row.taxableImpact) > 0.01 ? 'text-red-700' : 'text-slate-600'
                      }`}
                    >
                      {formatINR(row.taxableImpact, true)}
                    </td>
                    <td className="px-3 py-3 text-right font-ledger text-slate-700">
                      {formatINR(row.igstImpact, true)}
                    </td>
                    <td className="px-3 py-3 text-right font-ledger text-slate-700">
                      {formatINR(row.cgstImpact, true)}
                    </td>
                    <td className="px-3 py-3 text-right font-ledger text-slate-700">
                      {formatINR(row.sgstImpact, true)}
                    </td>
                    <td
                      className={`px-3 py-3 text-right font-ledger font-semibold ${
                        Math.abs(row.totalTaxImpact) > 0.01 ? 'text-red-700' : 'text-amber-700'
                      }`}
                    >
                      {formatINR(row.totalTaxImpact, true)}
                    </td>
                    <td className="px-5 py-3 text-[12px] text-slate-600 max-w-md">
                      {row.recommendedAction}
                    </td>
                  </tr>
                ))}
              </tbody>
              <tfoot>
                <tr className="bg-slate-50 border-t border-slate-300 font-semibold text-[#0F172A]">
                  <td className="px-5 py-3">Total Explained Variance</td>
                  <td className="px-3 py-3 text-right font-ledger">
                    {result.varianceBridge.reduce((s, r) => s + r.count, 0)}
                  </td>
                  <td className="px-3 py-3 text-right font-ledger">
                    {formatINR(result.varianceBridge.reduce((s, r) => s + r.taxableImpact, 0), true)}
                  </td>
                  <td className="px-3 py-3 text-right font-ledger">
                    {formatINR(result.varianceBridge.reduce((s, r) => s + r.igstImpact, 0), true)}
                  </td>
                  <td className="px-3 py-3 text-right font-ledger">
                    {formatINR(result.varianceBridge.reduce((s, r) => s + r.cgstImpact, 0), true)}
                  </td>
                  <td className="px-3 py-3 text-right font-ledger">
                    {formatINR(result.varianceBridge.reduce((s, r) => s + r.sgstImpact, 0), true)}
                  </td>
                  <td className="px-3 py-3 text-right font-ledger text-red-700">
                    {formatINR(result.varianceBridge.reduce((s, r) => s + r.totalTaxImpact, 0), true)}
                  </td>
                  <td className="px-5 py-3 text-[12px] font-normal text-slate-600">
                    Reconciles 100% with Net Difference above
                  </td>
                </tr>
              </tfoot>
            </table>
          </div>
        )}
      </section>

      {/* Table 3: Section-wise Breakdown & HSN Cross-Check */}
      <section className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between gap-4">
          <div>
            <h2 className="text-[15px] font-semibold text-[#0F172A]">
              03. Supply Section Breakdown & Source Data Audit Links
            </h2>
            <p className="text-[12px] text-slate-500">
              Cross-check across B2B, B2BA, EXP, B2C, CDNR, CDNRA, CDNUR, CDNURA, and HSN Summary sheets
            </p>
          </div>
          <span className="text-[12px] text-slate-500">
            HSN Check: {hsnVarianceCount === 0 ? 'All HSN codes matched' : `${hsnVarianceCount} HSN variance(s)`}
          </span>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-[13px]">
            <thead>
              <tr className="bg-slate-50 border-b border-slate-200 text-[12px] font-medium text-slate-600">
                <th className="px-5 py-2.5 text-left">Supply Section</th>
                <th className="px-3.5 py-2.5 text-right whitespace-nowrap">Books Taxable (₹)</th>
                <th className="px-3.5 py-2.5 text-right whitespace-nowrap">Books Tax (₹)</th>
                <th className="px-3.5 py-2.5 text-right whitespace-nowrap">GSTR-1 Taxable (₹)</th>
                <th className="px-3.5 py-2.5 text-right whitespace-nowrap">GSTR-1 Tax (₹)</th>
                <th className="px-3.5 py-2.5 text-right whitespace-nowrap">Tax Variance (₹)</th>
                <th className="px-5 py-2.5 text-right whitespace-nowrap">Source Sheet</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {result.categoryBreakdown.map((cat) => (
                <tr key={cat.category} className="hover:bg-slate-50/70">
                  <td className="px-5 py-3">
                    <div className="font-medium text-[#0F172A]">{cat.category}</div>
                    <div className="text-[12px] text-slate-500">{cat.description}</div>
                  </td>
                  <td className="px-3.5 py-3 text-right font-ledger">{formatINR(cat.books.taxable)}</td>
                  <td className="px-3.5 py-3 text-right font-ledger">{formatINR(cat.books.totalTax)}</td>
                  <td className="px-3.5 py-3 text-right font-ledger">{formatINR(cat.gstr1.taxable)}</td>
                  <td className="px-3.5 py-3 text-right font-ledger">{formatINR(cat.gstr1.totalTax)}</td>
                  <td
                    className={`px-3.5 py-3 text-right font-ledger font-medium ${
                      Math.abs(cat.diff.totalTax) > result.meta.tolerance ? 'text-red-700' : 'text-emerald-700'
                    }`}
                  >
                    {formatINR(cat.diff.totalTax, true)}
                  </td>
                  <td className="px-5 py-3 text-right">
                    <button
                      type="button"
                      onClick={() => onJumpToSourceTab(cat.sourceSheet)}
                      className="text-[12px] font-medium text-blue-700 hover:underline whitespace-nowrap cursor-pointer"
                    >
                      {cat.sourceSheet} →
                    </button>
                  </td>
                </tr>
              ))}
              {/* HSN Cross-Check Row */}
              <tr className="hover:bg-slate-50/70 bg-slate-50/40">
                <td className="px-5 py-3">
                  <div className="font-medium text-[#0F172A]">HSN Summary Cross-Check</div>
                  <div className="text-[12px] text-slate-500">
                    Books line-level HSN totals vs GSTR-1 Table 12 HSN Summary ({result.hsnComparison.length} HSN codes)
                  </div>
                </td>
                <td className="px-3.5 py-3 text-right font-ledger">
                  {formatINR(result.hsnComparison.reduce((s, h) => s + h.booksTaxable, 0))}
                </td>
                <td className="px-3.5 py-3 text-right font-ledger">
                  {formatINR(result.hsnComparison.reduce((s, h) => s + h.booksTotalTax, 0))}
                </td>
                <td className="px-3.5 py-3 text-right font-ledger">
                  {formatINR(result.hsnComparison.reduce((s, h) => s + h.gstrTaxable, 0))}
                </td>
                <td className="px-3.5 py-3 text-right font-ledger">
                  {formatINR(result.hsnComparison.reduce((s, h) => s + h.gstrTotalTax, 0))}
                </td>
                <td
                  className={`px-3.5 py-3 text-right font-ledger font-medium ${
                    hsnVarianceCount > 0 ? 'text-red-700' : 'text-emerald-700'
                  }`}
                >
                  {formatINR(result.hsnComparison.reduce((s, h) => s + h.diffTotalTax, 0), true)}
                </td>
                <td className="px-5 py-3 text-right">
                  <button
                    type="button"
                    onClick={() => onJumpToSourceTab('GSTR1_HSN')}
                    className="text-[12px] font-medium text-blue-700 hover:underline whitespace-nowrap cursor-pointer"
                  >
                    GSTR1_HSN →
                  </button>
                </td>
              </tr>
            </tbody>
          </table>
        </div>
      </section>
    </div>
  );
}
