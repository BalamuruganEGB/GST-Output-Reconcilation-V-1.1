import { useState } from 'react';
import type { ReconciliationResult } from '../types/gst';
import { formatINR } from '../utils/gstUtils';

interface MonthlyScheduleViewProps {
  result: ReconciliationResult;
  onSelectMonthExceptions: (month: string) => void;
}

type ScheduleMode = 'full' | 'variance' | 'books_vs_gstr';

export function MonthlyScheduleView({ result, onSelectMonthExceptions }: MonthlyScheduleViewProps) {
  const [mode, setMode] = useState<ScheduleMode>('full');
  const [onlyDiffMonths, setOnlyDiffMonths] = useState(false);

  const visibleRows = onlyDiffMonths
    ? result.monthlySchedule.filter(
        (m) =>
          Math.abs(m.diff.taxable) > result.meta.tolerance ||
          Math.abs(m.diff.totalTax) > result.meta.tolerance ||
          m.exceptionCount > 0,
      )
    : result.monthlySchedule;

  const showBooks = mode === 'full' || mode === 'books_vs_gstr';
  const showGstr = mode === 'full' || mode === 'books_vs_gstr';
  const showDiff = mode === 'full' || mode === 'variance';

  return (
    <div className="space-y-6">
      {/* Header + Mode Controls */}
      <div className="flex flex-col lg:flex-row lg:items-end justify-between gap-4">
        <div className="space-y-1">
          <div className="text-[12px] text-slate-500">
            Sheet 2 · GSTR 1 Vs Books · Live SUMIFS linked to Books & GSTR-1 source tabs on export
          </div>
          <h1 className="text-[22px] font-semibold tracking-tight text-[#0F172A]">
            Month-wise Output GST Schedule ({result.meta.financialYear})
          </h1>
        </div>

        <div className="flex flex-wrap items-center gap-3">
          <label className="inline-flex items-center gap-2 text-[12px] text-slate-700 cursor-pointer select-none">
            <input
              type="checkbox"
              checked={onlyDiffMonths}
              onChange={(e) => setOnlyDiffMonths(e.target.checked)}
              className="rounded border-slate-300 text-[#0F172A] focus:ring-[#0F172A]"
            />
            Months with variance only
          </label>

          <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-md">
            {(
              [
                ['full', 'Full Schedule (All Columns)'],
                ['variance', 'Variance Focus'],
                ['books_vs_gstr', 'Books vs GSTR-1'],
              ] as Array<[ScheduleMode, string]>
            ).map(([id, label]) => (
              <button
                key={id}
                type="button"
                onClick={() => setMode(id)}
                className={`px-3 py-1.5 text-[12px] font-medium rounded transition-colors whitespace-nowrap cursor-pointer ${
                  mode === id
                    ? 'bg-white text-[#0F172A] shadow-xs'
                    : 'text-slate-600 hover:text-[#0F172A]'
                }`}
              >
                {label}
              </button>
            ))}
          </div>
        </div>
      </div>

      {/* Main High-Density Month-wise Financial Grid */}
      <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-[12px]">
            <thead>
              {/* Group Super Header Row */}
              <tr className="border-b border-slate-200 text-[11px] font-semibold tracking-wide">
                <th className="sticky left-0 z-20 bg-slate-100 px-3.5 py-2 text-left text-[#0F172A] border-r border-slate-200">
                  Period
                </th>
                {showBooks && (
                  <th
                    colSpan={5}
                    className="bg-sky-50/80 px-3 py-2 text-center text-[#0F172A] border-r border-slate-200"
                  >
                    Books of Accounts (Invoices less Credit Notes)
                  </th>
                )}
                {showGstr && (
                  <th
                    colSpan={5}
                    className="bg-emerald-50/70 px-3 py-2 text-center text-[#0F172A] border-r border-slate-200"
                  >
                    Consolidated GSTR-1 (B2B + B2C + EXP + B2BA + CDNR + CDNRA + CDNUR + CDNURA)
                  </th>
                )}
                {showDiff && (
                  <th
                    colSpan={6}
                    className="bg-red-50/70 px-3 py-2 text-center text-red-900 border-r border-slate-200"
                  >
                    Difference (Books − GSTR-1)
                  </th>
                )}
                <th className="bg-slate-100 px-3.5 py-2 text-left text-[#0F172A]">
                  Audit Status & Primary Reason
                </th>
              </tr>

              {/* Tax-Head Sub Headers */}
              <tr className="bg-slate-50 border-b border-slate-300 text-[11px] font-medium text-slate-600">
                <th className="sticky left-0 z-20 bg-slate-50 px-3.5 py-2.5 text-left border-r border-slate-200 whitespace-nowrap">
                  Month
                </th>
                {showBooks && (
                  <>
                    <th className="px-2.5 py-2.5 text-right whitespace-nowrap">Taxable</th>
                    <th className="px-2.5 py-2.5 text-right whitespace-nowrap">IGST</th>
                    <th className="px-2.5 py-2.5 text-right whitespace-nowrap">CGST</th>
                    <th className="px-2.5 py-2.5 text-right whitespace-nowrap">SGST</th>
                    <th className="px-2.5 py-2.5 text-right whitespace-nowrap border-r border-slate-200">Cess</th>
                  </>
                )}
                {showGstr && (
                  <>
                    <th className="px-2.5 py-2.5 text-right whitespace-nowrap">Taxable</th>
                    <th className="px-2.5 py-2.5 text-right whitespace-nowrap">IGST</th>
                    <th className="px-2.5 py-2.5 text-right whitespace-nowrap">CGST</th>
                    <th className="px-2.5 py-2.5 text-right whitespace-nowrap">SGST</th>
                    <th className="px-2.5 py-2.5 text-right whitespace-nowrap border-r border-slate-200">Cess</th>
                  </>
                )}
                {showDiff && (
                  <>
                    <th className="px-2.5 py-2.5 text-right whitespace-nowrap">Taxable</th>
                    <th className="px-2.5 py-2.5 text-right whitespace-nowrap">IGST</th>
                    <th className="px-2.5 py-2.5 text-right whitespace-nowrap">CGST</th>
                    <th className="px-2.5 py-2.5 text-right whitespace-nowrap">SGST</th>
                    <th className="px-2.5 py-2.5 text-right whitespace-nowrap">Cess</th>
                    <th className="px-2.5 py-2.5 text-right whitespace-nowrap border-r border-slate-200 font-semibold text-[#0F172A]">
                      Total Tax Δ
                    </th>
                  </>
                )}
                <th className="px-3.5 py-2.5 text-left whitespace-nowrap">Reason / Exceptions</th>
              </tr>
            </thead>

            <tbody className="divide-y divide-slate-200">
              {visibleRows.map((m) => {
                const hasVar =
                  Math.abs(m.diff.taxable) > result.meta.tolerance ||
                  Math.abs(m.diff.igst) > result.meta.tolerance ||
                  Math.abs(m.diff.cgst) > result.meta.tolerance ||
                  Math.abs(m.diff.sgst) > result.meta.tolerance ||
                  Math.abs(m.diff.cess) > result.meta.tolerance;

                return (
                  <tr
                    key={m.monthKey}
                    onClick={() => m.exceptionCount > 0 && onSelectMonthExceptions(m.returnMonth)}
                    className={`hover:bg-slate-50 transition-colors ${m.exceptionCount > 0 ? 'cursor-pointer' : ''}`}
                  >
                    <td className="sticky left-0 z-10 bg-white px-3.5 py-2.5 font-medium text-[#0F172A] border-r border-slate-200 whitespace-nowrap">
                      {m.returnMonth}
                    </td>

                    {showBooks && (
                      <>
                        <td className="px-2.5 py-2.5 text-right font-ledger text-slate-800">{formatINR(m.books.taxable)}</td>
                        <td className="px-2.5 py-2.5 text-right font-ledger text-slate-700">{formatINR(m.books.igst)}</td>
                        <td className="px-2.5 py-2.5 text-right font-ledger text-slate-700">{formatINR(m.books.cgst)}</td>
                        <td className="px-2.5 py-2.5 text-right font-ledger text-slate-700">{formatINR(m.books.sgst)}</td>
                        <td className="px-2.5 py-2.5 text-right font-ledger text-slate-500 border-r border-slate-200">{formatINR(m.books.cess)}</td>
                      </>
                    )}

                    {showGstr && (
                      <>
                        <td className="px-2.5 py-2.5 text-right font-ledger text-slate-800">{formatINR(m.gstr1.taxable)}</td>
                        <td className="px-2.5 py-2.5 text-right font-ledger text-slate-700">{formatINR(m.gstr1.igst)}</td>
                        <td className="px-2.5 py-2.5 text-right font-ledger text-slate-700">{formatINR(m.gstr1.cgst)}</td>
                        <td className="px-2.5 py-2.5 text-right font-ledger text-slate-700">{formatINR(m.gstr1.sgst)}</td>
                        <td className="px-2.5 py-2.5 text-right font-ledger text-slate-500 border-r border-slate-200">{formatINR(m.gstr1.cess)}</td>
                      </>
                    )}

                    {showDiff && (
                      <>
                        <td
                          className={`px-2.5 py-2.5 text-right font-ledger ${
                            Math.abs(m.diff.taxable) > result.meta.tolerance ? 'text-red-700 font-medium' : 'text-slate-400'
                          }`}
                        >
                          {formatINR(m.diff.taxable, true)}
                        </td>
                        <td
                          className={`px-2.5 py-2.5 text-right font-ledger ${
                            Math.abs(m.diff.igst) > result.meta.tolerance ? 'text-red-700 font-medium' : 'text-slate-400'
                          }`}
                        >
                          {formatINR(m.diff.igst, true)}
                        </td>
                        <td
                          className={`px-2.5 py-2.5 text-right font-ledger ${
                            Math.abs(m.diff.cgst) > result.meta.tolerance ? 'text-red-700 font-medium' : 'text-slate-400'
                          }`}
                        >
                          {formatINR(m.diff.cgst, true)}
                        </td>
                        <td
                          className={`px-2.5 py-2.5 text-right font-ledger ${
                            Math.abs(m.diff.sgst) > result.meta.tolerance ? 'text-red-700 font-medium' : 'text-slate-400'
                          }`}
                        >
                          {formatINR(m.diff.sgst, true)}
                        </td>
                        <td
                          className={`px-2.5 py-2.5 text-right font-ledger ${
                            Math.abs(m.diff.cess) > result.meta.tolerance ? 'text-red-700 font-medium' : 'text-slate-400'
                          }`}
                        >
                          {formatINR(m.diff.cess, true)}
                        </td>
                        <td
                          className={`px-2.5 py-2.5 text-right font-ledger font-semibold border-r border-slate-200 ${
                            Math.abs(m.diff.totalTax) > result.meta.tolerance
                              ? 'text-red-700'
                              : hasVar
                                ? 'text-amber-700'
                                : 'text-emerald-700'
                          }`}
                        >
                          {formatINR(m.diff.totalTax, true)}
                        </td>
                      </>
                    )}

                    <td className="px-3.5 py-2.5 text-left whitespace-nowrap">
                      <div className="flex items-center justify-between gap-3">
                        <span
                          className={
                            m.exceptionCount > 0
                              ? 'text-red-700 font-medium'
                              : 'text-emerald-700'
                          }
                        >
                          {m.primaryReasons}
                        </span>
                        {m.exceptionCount > 0 && (
                          <span className="text-[11px] font-medium text-blue-700 hover:underline shrink-0">
                            Inspect ({m.exceptionCount}) →
                          </span>
                        )}
                      </div>
                    </td>
                  </tr>
                );
              })}
            </tbody>

            {/* Grand Total Row */}
            <tfoot>
              <tr className="bg-slate-100 border-t-2 border-slate-300 font-semibold text-[#0F172A]">
                <td className="sticky left-0 z-10 bg-slate-100 px-3.5 py-3 border-r border-slate-200 whitespace-nowrap">
                  Grand Total
                </td>
                {showBooks && (
                  <>
                    <td className="px-2.5 py-3 text-right font-ledger">{formatINR(result.booksTotals.taxable)}</td>
                    <td className="px-2.5 py-3 text-right font-ledger">{formatINR(result.booksTotals.igst)}</td>
                    <td className="px-2.5 py-3 text-right font-ledger">{formatINR(result.booksTotals.cgst)}</td>
                    <td className="px-2.5 py-3 text-right font-ledger">{formatINR(result.booksTotals.sgst)}</td>
                    <td className="px-2.5 py-3 text-right font-ledger border-r border-slate-200">{formatINR(result.booksTotals.cess)}</td>
                  </>
                )}
                {showGstr && (
                  <>
                    <td className="px-2.5 py-3 text-right font-ledger">{formatINR(result.gstr1Totals.taxable)}</td>
                    <td className="px-2.5 py-3 text-right font-ledger">{formatINR(result.gstr1Totals.igst)}</td>
                    <td className="px-2.5 py-3 text-right font-ledger">{formatINR(result.gstr1Totals.cgst)}</td>
                    <td className="px-2.5 py-3 text-right font-ledger">{formatINR(result.gstr1Totals.sgst)}</td>
                    <td className="px-2.5 py-3 text-right font-ledger border-r border-slate-200">{formatINR(result.gstr1Totals.cess)}</td>
                  </>
                )}
                {showDiff && (
                  <>
                    <td className="px-2.5 py-3 text-right font-ledger text-red-700">{formatINR(result.netDiff.taxable, true)}</td>
                    <td className="px-2.5 py-3 text-right font-ledger text-red-700">{formatINR(result.netDiff.igst, true)}</td>
                    <td className="px-2.5 py-3 text-right font-ledger text-red-700">{formatINR(result.netDiff.cgst, true)}</td>
                    <td className="px-2.5 py-3 text-right font-ledger text-red-700">{formatINR(result.netDiff.sgst, true)}</td>
                    <td className="px-2.5 py-3 text-right font-ledger text-red-700">{formatINR(result.netDiff.cess, true)}</td>
                    <td className="px-2.5 py-3 text-right font-ledger text-red-700 border-r border-slate-200">
                      {formatINR(result.netDiff.totalTax, true)}
                    </td>
                  </>
                )}
                <td className="px-3.5 py-3 text-[12px] text-slate-600 font-normal">
                  Positive (+) = Books &gt; GSTR-1 (Short Reported) · Negative (−) = Excess Reported
                </td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>
    </div>
  );
}
