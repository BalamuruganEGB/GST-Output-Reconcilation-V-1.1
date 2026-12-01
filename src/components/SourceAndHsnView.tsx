import { useMemo, useState } from 'react';
import { Search } from 'lucide-react';
import type { ReconciliationResult } from '../types/gst';
import { formatDateIN, formatINR } from '../utils/gstUtils';

export type SourceTabId =
  | 'Books_Invoices'
  | 'Books_Credit_Notes'
  | 'GSTR1_B2B'
  | 'GSTR1_B2C'
  | 'GSTR1_EXP'
  | 'GSTR1_B2BA'
  | 'GSTR1_CDNR'
  | 'GSTR1_CDNRA'
  | 'GSTR1_CDNUR'
  | 'GSTR1_CDNURA'
  | 'GSTR1_HSN';

interface SourceAndHsnViewProps {
  result: ReconciliationResult;
  activeTab: SourceTabId;
  onChangeTab: (tab: SourceTabId) => void;
}

const SOURCE_TABS: Array<{ id: SourceTabId; label: string }> = [
  { id: 'Books_Invoices', label: 'Books_Invoices' },
  { id: 'Books_Credit_Notes', label: 'Books_Credit_Notes' },
  { id: 'GSTR1_B2B', label: 'GSTR1_B2B' },
  { id: 'GSTR1_B2C', label: 'GSTR1_B2C' },
  { id: 'GSTR1_EXP', label: 'GSTR1_EXP' },
  { id: 'GSTR1_B2BA', label: 'GSTR1_B2BA' },
  { id: 'GSTR1_CDNR', label: 'GSTR1_CDNR' },
  { id: 'GSTR1_CDNRA', label: 'GSTR1_CDNRA' },
  { id: 'GSTR1_CDNUR', label: 'GSTR1_CDNUR' },
  { id: 'GSTR1_CDNURA', label: 'GSTR1_CDNURA' },
  { id: 'GSTR1_HSN', label: 'GSTR1_HSN' },
];

export function SourceAndHsnView({ result, activeTab, onChangeTab }: SourceAndHsnViewProps) {
  const [search, setSearch] = useState('');
  const q = search.trim().toLowerCase();

  const tabCounts: Record<SourceTabId, number> = {
    Books_Invoices: result.booksInvoices.length,
    Books_Credit_Notes: result.booksCreditNotes.length,
    GSTR1_B2B: result.gstrB2B.length,
    GSTR1_B2C: result.gstrB2C.length,
    GSTR1_EXP: result.gstrEXP.length,
    GSTR1_B2BA: result.gstrB2BA.length,
    GSTR1_CDNR: result.gstrCDNR.length,
    GSTR1_CDNRA: result.gstrCDNRA.length,
    GSTR1_CDNUR: result.gstrCDNUR.length,
    GSTR1_CDNURA: result.gstrCDNURA.length,
    GSTR1_HSN: result.hsnComparison.length,
  };

  const filteredBooks = useMemo(() => {
    const list = activeTab === 'Books_Invoices' ? result.booksInvoices : result.booksCreditNotes;
    if (!q) return list;
    return list.filter((d) =>
      `${d.rawDocNo} ${d.gstin} ${d.partyName} ${d.supplyCategory} ${d.returnMonth} ${d.matchStatus ?? ''}`.toLowerCase().includes(q),
    );
  }, [activeTab, result.booksInvoices, result.booksCreditNotes, q]);

  const filteredGstr = useMemo(() => {
    const list =
      activeTab === 'GSTR1_B2B'
        ? result.gstrB2B
        : activeTab === 'GSTR1_B2C'
          ? result.gstrB2C
          : activeTab === 'GSTR1_EXP'
            ? result.gstrEXP
            : activeTab === 'GSTR1_B2BA'
              ? result.gstrB2BA
              : activeTab === 'GSTR1_CDNR'
                ? result.gstrCDNR
                : activeTab === 'GSTR1_CDNRA'
                  ? result.gstrCDNRA
                  : activeTab === 'GSTR1_CDNUR'
                    ? result.gstrCDNUR
                    : result.gstrCDNURA;
    if (!q) return list;
    return list.filter((d) =>
      `${d.rawDocNo} ${d.originalDocNo ?? ''} ${d.gstin} ${d.partyName} ${d.exportType ?? ''} ${d.returnMonth} ${d.matchStatus ?? ''}`
        .toLowerCase()
        .includes(q),
    );
  }, [
    activeTab,
    result.gstrB2B,
    result.gstrB2C,
    result.gstrEXP,
    result.gstrB2BA,
    result.gstrCDNR,
    result.gstrCDNRA,
    result.gstrCDNUR,
    result.gstrCDNURA,
    q,
  ]);

  const filteredHsn = useMemo(() => {
    if (!q) return result.hsnComparison;
    return result.hsnComparison.filter((h) => `${h.hsnCode} ${h.description} ${h.status}`.toLowerCase().includes(q));
  }, [result.hsnComparison, q]);

  return (
    <div className="space-y-6">
      <div className="flex flex-col md:flex-row md:items-end justify-between gap-4">
        <div className="space-y-1">
          <div className="text-[12px] text-slate-500">
            Sheets 4–14 · Normalized source working paper tabs referenced by live SUMIFS formulas
          </div>
          <h1 className="text-[22px] font-semibold tracking-tight text-[#0F172A]">
            Source Data Audit Tabs & HSN Cross-Check
          </h1>
        </div>
        <div className="relative w-full md:w-72">
          <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
          <input
            type="text"
            value={search}
            onChange={(e) => setSearch(e.target.value)}
            placeholder="Filter current tab..."
            className="w-full h-9 pl-9 pr-3 text-[13px] bg-white border border-slate-300 rounded-md text-[#0F172A] focus:outline-none focus:ring-2 focus:ring-[#0F172A]"
          />
        </div>
      </div>

      {/* Tab Selector */}
      <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 rounded-md w-fit">
        {SOURCE_TABS.map((t) => (
          <button
            key={t.id}
            type="button"
            onClick={() => onChangeTab(t.id)}
            className={`px-3 py-1.5 text-[12px] font-medium rounded transition-colors whitespace-nowrap cursor-pointer ${
              activeTab === t.id
                ? 'bg-white text-[#0F172A] shadow-xs'
                : 'text-slate-600 hover:text-[#0F172A]'
            }`}
          >
            {t.label}{' '}
            <span className="font-ledger text-[11px] text-slate-400 ml-1">{tabCounts[t.id]}</span>
          </button>
        ))}
      </div>

      {/* Active Tab Content */}
      <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        {activeTab === 'GSTR1_HSN' ? (
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-[12.5px]">
              <thead>
                <tr className="bg-slate-50 border-b border-slate-200 text-[11.5px] font-medium text-slate-600">
                  <th className="px-4 py-2.5 text-left">HSN / SAC</th>
                  <th className="px-3 py-2.5 text-left">Description</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">Books Taxable (₹)</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">Books Total Tax (₹)</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">GSTR-1 HSN Taxable (₹)</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">GSTR-1 HSN Tax (₹)</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">Taxable Diff (₹)</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">Tax Diff (₹)</th>
                  <th className="px-4 py-2.5 text-left whitespace-nowrap">Audit Status</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {filteredHsn.length === 0 ? (
                  <tr>
                    <td colSpan={9} className="p-8 text-center text-slate-500">
                      No HSN records available in uploaded files.
                    </td>
                  </tr>
                ) : (
                  filteredHsn.map((h) => (
                    <tr key={h.hsnCode} className="hover:bg-slate-50/70">
                      <td className="px-4 py-2.5 font-ledger font-semibold text-[#0F172A]">{h.hsnCode}</td>
                      <td className="px-3 py-2.5 text-slate-700">{h.description}</td>
                      <td className="px-3 py-2.5 text-right font-ledger">{formatINR(h.booksTaxable)}</td>
                      <td className="px-3 py-2.5 text-right font-ledger">{formatINR(h.booksTotalTax)}</td>
                      <td className="px-3 py-2.5 text-right font-ledger">{formatINR(h.gstrTaxable)}</td>
                      <td className="px-3 py-2.5 text-right font-ledger">{formatINR(h.gstrTotalTax)}</td>
                      <td
                        className={`px-3 py-2.5 text-right font-ledger ${
                          Math.abs(h.diffTaxable) > result.meta.tolerance ? 'text-red-700 font-medium' : 'text-slate-500'
                        }`}
                      >
                        {formatINR(h.diffTaxable, true)}
                      </td>
                      <td
                        className={`px-3 py-2.5 text-right font-ledger font-semibold ${
                          Math.abs(h.diffTotalTax) > result.meta.tolerance ? 'text-red-700' : 'text-emerald-700'
                        }`}
                      >
                        {formatINR(h.diffTotalTax, true)}
                      </td>
                      <td
                        className={`px-4 py-2.5 font-medium whitespace-nowrap ${
                          h.status === 'Matched' ? 'text-emerald-700' : 'text-red-700'
                        }`}
                      >
                        {h.status}
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        ) : activeTab === 'Books_Invoices' || activeTab === 'Books_Credit_Notes' ? (
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-[12.5px]">
              <thead>
                <tr className="bg-slate-50 border-b border-slate-200 text-[11.5px] font-medium text-slate-600">
                  <th className="px-3.5 py-2.5 text-left whitespace-nowrap">Month</th>
                  <th className="px-3.5 py-2.5 text-left whitespace-nowrap">Document No.</th>
                  <th className="px-3.5 py-2.5 text-left whitespace-nowrap">Date</th>
                  <th className="px-3.5 py-2.5 text-left whitespace-nowrap">GSTIN</th>
                  <th className="px-3.5 py-2.5 text-left">Customer</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">Taxable (₹)</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">IGST (₹)</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">CGST (₹)</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">SGST (₹)</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">Cess (₹)</th>
                  <th className="px-4 py-2.5 text-left whitespace-nowrap">Recon Status</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {filteredBooks.length === 0 ? (
                  <tr>
                    <td colSpan={11} className="p-8 text-center text-slate-500">
                      No records in {activeTab}.
                    </td>
                  </tr>
                ) : (
                  filteredBooks.map((doc) => (
                    <tr key={doc.id} className="hover:bg-slate-50/70">
                      <td className="px-3.5 py-2.5 font-medium text-[#0F172A] whitespace-nowrap">{doc.returnMonth}</td>
                      <td className="px-3.5 py-2.5 font-ledger text-[#0F172A] whitespace-nowrap">{doc.rawDocNo}</td>
                      <td className="px-3.5 py-2.5 font-ledger text-slate-600 whitespace-nowrap">{formatDateIN(doc.docDate)}</td>
                      <td className="px-3.5 py-2.5 font-ledger text-slate-700 whitespace-nowrap">{doc.gstin || 'URP (B2C)'}</td>
                      <td className="px-3.5 py-2.5 text-slate-700 max-w-[220px] truncate">{doc.partyName}</td>
                      <td className="px-3 py-2.5 text-right font-ledger">{formatINR(doc.taxable)}</td>
                      <td className="px-3 py-2.5 text-right font-ledger">{formatINR(doc.igst)}</td>
                      <td className="px-3 py-2.5 text-right font-ledger">{formatINR(doc.cgst)}</td>
                      <td className="px-3 py-2.5 text-right font-ledger">{formatINR(doc.sgst)}</td>
                      <td className="px-3 py-2.5 text-right font-ledger">{formatINR(doc.cess)}</td>
                      <td
                        className={`px-4 py-2.5 text-[12px] font-medium whitespace-nowrap ${
                          doc.matchStatus?.startsWith('Reconciled') || doc.matchStatus?.startsWith('Nullified')
                            ? 'text-emerald-700'
                            : doc.matchStatus?.startsWith('Partially') || doc.matchStatus === 'Timing Difference'
                              ? 'text-amber-700'
                              : 'text-red-700'
                        }`}
                      >
                        {doc.reasonLabel && doc.reasonLabel !== 'Matched' ? doc.reasonLabel : doc.matchStatus}
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        ) : (
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-[12.5px]">
              <thead>
                <tr className="bg-slate-50 border-b border-slate-200 text-[11.5px] font-medium text-slate-600">
                  <th className="px-3.5 py-2.5 text-left whitespace-nowrap">Month</th>
                  <th className="px-3.5 py-2.5 text-left whitespace-nowrap">
                    {activeTab === 'GSTR1_B2BA' || activeTab === 'GSTR1_CDNRA' || activeTab === 'GSTR1_CDNURA'
                      ? 'Revised / Original No.'
                      : 'Document / Ref'}
                  </th>
                  <th className="px-3.5 py-2.5 text-left whitespace-nowrap">GSTIN</th>
                  <th className="px-3.5 py-2.5 text-left">Receiver / POS</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">
                    {activeTab === 'GSTR1_B2BA' || activeTab === 'GSTR1_CDNRA' || activeTab === 'GSTR1_CDNURA'
                      ? 'Net Taxable Impact'
                      : 'Taxable (₹)'}
                  </th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">IGST (₹)</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">CGST (₹)</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">SGST (₹)</th>
                  <th className="px-3 py-2.5 text-right whitespace-nowrap">Cess (₹)</th>
                  <th className="px-4 py-2.5 text-left whitespace-nowrap">Recon Status</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {filteredGstr.length === 0 ? (
                  <tr>
                    <td colSpan={10} className="p-8 text-center text-slate-500">
                      No records present in {activeTab}.
                    </td>
                  </tr>
                ) : (
                  filteredGstr.map((doc) => {
                    const isAmendment =
                      activeTab === 'GSTR1_B2BA' || activeTab === 'GSTR1_CDNRA' || activeTab === 'GSTR1_CDNURA';
                    const isCdn = activeTab === 'GSTR1_CDNR' || activeTab === 'GSTR1_CDNUR';
                    const sign = isCdn && doc.noteType !== 'D' ? -1 : 1;
                    const taxable = isAmendment ? (doc.netTaxableImpact ?? doc.taxable) : sign * doc.taxable;
                    const igst = isAmendment ? (doc.netIgstImpact ?? doc.igst) : sign * doc.igst;
                    const cgst = isAmendment ? (doc.netCgstImpact ?? doc.cgst) : sign * doc.cgst;
                    const sgst = isAmendment ? (doc.netSgstImpact ?? doc.sgst) : sign * doc.sgst;
                    const cess = isAmendment ? (doc.netCessImpact ?? doc.cess) : sign * doc.cess;

                    return (
                      <tr key={doc.id} className="hover:bg-slate-50/70">
                        <td className="px-3.5 py-2.5 font-medium text-[#0F172A] whitespace-nowrap">{doc.returnMonth}</td>
                        <td className="px-3.5 py-2.5 font-ledger text-[#0F172A] whitespace-nowrap">
                          {doc.rawDocNo}
                          {isAmendment && doc.originalDocNo && (
                            <div className="text-[11px] text-slate-500">Orig: {doc.originalDocNo}</div>
                          )}
                        </td>
                        <td className="px-3.5 py-2.5 font-ledger text-slate-700 whitespace-nowrap">
                          {doc.gstin || (doc.exportType ? doc.exportType : 'URP')}
                        </td>
                        <td className="px-3.5 py-2.5 text-slate-700 max-w-[220px] truncate">
                          {doc.partyName}
                        </td>
                        <td className="px-3 py-2.5 text-right font-ledger">{formatINR(taxable)}</td>
                        <td className="px-3 py-2.5 text-right font-ledger">{formatINR(igst)}</td>
                        <td className="px-3 py-2.5 text-right font-ledger">{formatINR(cgst)}</td>
                        <td className="px-3 py-2.5 text-right font-ledger">{formatINR(sgst)}</td>
                        <td className="px-3 py-2.5 text-right font-ledger">{formatINR(cess)}</td>
                        <td
                          className={`px-4 py-2.5 text-[12px] font-medium whitespace-nowrap ${
                            doc.matchStatus?.startsWith('Reconciled') || doc.matchStatus?.startsWith('Amended')
                              ? 'text-emerald-700'
                              : doc.matchStatus === 'Timing Difference' ||
                                  doc.matchStatus?.startsWith('Previous FY') ||
                                  doc.matchStatus?.startsWith('Outside Selected FY')
                                ? 'text-amber-700'
                                : 'text-red-700'
                          }`}
                        >
                          {doc.reasonLabel && doc.reasonLabel !== 'Matched' ? doc.reasonLabel : doc.matchStatus ?? 'Processed'}
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </div>
  );
}
