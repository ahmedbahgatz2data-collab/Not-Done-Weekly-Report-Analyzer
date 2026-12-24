import React, { useState } from 'react';
import { Download, RefreshCw, ArrowRight, FileArchive, FileSpreadsheet, FileText } from 'lucide-react';
import type { MonthlySummaryRow, PipelineMetrics } from '../types';
import { formatBytes } from './FileDropZone';

interface AnalyticsViewProps {
  jobId: string | null;
  metrics: PipelineMetrics | null;
  onGoToPipeline: () => void;
  onUpdateMonthly: (rows: MonthlySummaryRow[], matched: number, noDate: number, rangeLabel: string) => void;
}

export const AnalyticsView: React.FC<AnalyticsViewProps> = ({
  jobId,
  metrics,
  onGoToPipeline,
  onUpdateMonthly,
}) => {
  const [filterFrom, setFilterFrom] = useState('');
  const [filterTo, setFilterTo] = useState('');
  const [recalcLoading, setRecalcLoading] = useState(false);

  if (!metrics || !jobId) {
    return (
      <div className="rounded-lg border border-slate-200 bg-white px-6 py-16 text-center">
        <h2 className="text-lg font-semibold text-slate-900">No Pipeline Results Yet</h2>
        <p className="mx-auto mt-2 max-w-md text-sm text-slate-500">
          Run a merge job or launch the sample dataset from the Pipeline tab to inspect pivot summaries, operational splits, and downloadable workbooks.
        </p>
        <button
          type="button"
          onClick={onGoToPipeline}
          className="mt-6 inline-flex items-center gap-2 rounded-md bg-slate-900 px-4 py-2 text-sm font-medium text-white hover:bg-slate-800 transition-colors whitespace-nowrap shrink-0"
        >
          <span>Go to Pipeline</span>
          <ArrowRight className="h-4 w-4" />
        </button>
      </div>
    );
  }

  const handleRecalcMonthly = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!jobId) return;
    setRecalcLoading(true);
    try {
      const resp = await fetch(`/api/jobs/${jobId}/recalc-monthly`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ rangeFrom: filterFrom, rangeTo: filterTo }),
      });
      if (resp.ok) {
        const data = await resp.json();
        onUpdateMonthly(data.monthlyRows, data.matched, data.skippedNoDate, data.rangeLabel);
      }
    } finally {
      setRecalcLoading(false);
    }
  };

  const zipArtifact = metrics.artifacts.find((a) => a.kind === 'zip');
  const backPct = metrics.totalRows > 0 ? ((metrics.backCount / metrics.totalRows) * 100).toFixed(1) : '0.0';
  const newPct = metrics.totalRows > 0 ? ((metrics.newCount / metrics.totalRows) * 100).toFixed(1) : '0.0';

  return (
    <div className="space-y-8">
      {/* KPI Summary Strip */}
      <div className="grid grid-cols-2 gap-4 lg:grid-cols-4">
        <div className="rounded-lg border border-slate-200 bg-white px-5 py-4">
          <div className="text-xs font-medium text-slate-500">Total Processed Rows</div>
          <div className="mt-1.5 text-2xl font-semibold text-slate-900 font-mono tabular-nums">
            {metrics.totalRows.toLocaleString()}
          </div>
          <div className="mt-1 text-xs text-slate-500 font-mono tabular-nums">
            Completed in {metrics.elapsedSeconds.toFixed(2)}s
          </div>
        </div>

        <div className="rounded-lg border border-slate-200 bg-white px-5 py-4">
          <div className="text-xs font-medium text-slate-500">Back vs New Split</div>
          <div className="mt-1.5 flex items-baseline gap-2 font-mono tabular-nums">
            <span className="text-2xl font-semibold text-slate-900">{metrics.backCount.toLocaleString()}</span>
            <span className="text-sm text-slate-400">/</span>
            <span className="text-2xl font-semibold text-teal-700">{metrics.newCount.toLocaleString()}</span>
          </div>
          <div className="mt-1 text-xs text-slate-500 font-mono tabular-nums">
            {backPct}% Back · {newPct}% New
          </div>
        </div>

        <div className="rounded-lg border border-slate-200 bg-white px-5 py-4">
          <div className="text-xs font-medium text-slate-500">
            {metrics.mode === 'merge' ? 'Master Matches (New)' : 'Unique New PartIDs'}
          </div>
          <div className="mt-1.5 text-2xl font-semibold text-slate-900 font-mono tabular-nums">
            {metrics.mode === 'merge'
              ? metrics.masterMatched.toLocaleString()
              : (metrics.uniqueNewPartIds ?? 0).toLocaleString()}
          </div>
          <div className="mt-1 text-xs text-slate-500 font-mono tabular-nums">
            {metrics.mode === 'merge'
              ? `${metrics.missingInMasterCount.toLocaleString()} missing in Master`
              : 'Exported to *_PartIDs.txt'}
          </div>
        </div>

        <div className="rounded-lg border border-slate-200 bg-white px-5 py-4">
          <div className="text-xs font-medium text-slate-500">Operational Split Rows</div>
          <div className="mt-1.5 text-2xl font-semibold text-slate-900 font-mono tabular-nums">
            {(metrics.splitCounts.dsPl + metrics.splitCounts.needRun + metrics.splitCounts.csRun).toLocaleString()}
          </div>
          <div className="mt-1 text-xs text-slate-500 font-mono tabular-nums">
            DS&PL {metrics.splitCounts.dsPl.toLocaleString()} · Run {metrics.splitCounts.needRun.toLocaleString()} · CS {metrics.splitCounts.csRun.toLocaleString()}
          </div>
        </div>
      </div>

      {/* Downloads Section */}
      <section className="rounded-lg border border-slate-200 bg-white">
        <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-200 px-5 py-4">
          <div>
            <h2 className="text-base font-semibold text-slate-900">Generated Outputs</h2>
            <p className="mt-0.5 text-xs text-slate-500">
              Styled Excel workbooks, operational split files, and PartID logs ready for download
            </p>
          </div>
          {zipArtifact && (
            <a
              href={`/api/jobs/${jobId}/download/${zipArtifact.id}`}
              className="inline-flex items-center gap-2 rounded-md bg-teal-700 px-4 py-2 text-xs font-semibold text-white hover:bg-teal-800 transition-colors whitespace-nowrap shrink-0"
            >
              <FileArchive className="h-4 w-4" />
              <span>Download All (ZIP · {formatBytes(zipArtifact.sizeBytes)})</span>
            </a>
          )}
        </div>

        <div className="overflow-x-auto">
          <table className="w-full text-left text-sm">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50/70 text-xs font-medium text-slate-500">
                <th className="px-5 py-2.5">Report</th>
                <th className="px-5 py-2.5">File Name</th>
                <th className="px-5 py-2.5 text-right">Rows</th>
                <th className="px-5 py-2.5 text-right">Size</th>
                <th className="px-5 py-2.5 text-right">Action</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {metrics.artifacts
                .filter((a) => a.kind !== 'zip')
                .map((art) => (
                  <tr key={art.id} className="hover:bg-slate-50/60 transition-colors">
                    <td className="px-5 py-3 font-medium text-slate-900">
                      <span className="inline-flex items-center gap-2">
                        {art.kind === 'text' ? (
                          <FileText className="h-4 w-4 text-slate-400 shrink-0" />
                        ) : (
                          <FileSpreadsheet className="h-4 w-4 text-teal-700 shrink-0" />
                        )}
                        <span>{art.label}</span>
                      </span>
                    </td>
                    <td className="px-5 py-3 font-mono text-xs text-slate-600">{art.fileName}</td>
                    <td className="px-5 py-3 text-right font-mono text-xs text-slate-700 tabular-nums">
                      {typeof art.rowCount === 'number' ? art.rowCount.toLocaleString() : '—'}
                    </td>
                    <td className="px-5 py-3 text-right font-mono text-xs text-slate-500 tabular-nums">
                      {formatBytes(art.sizeBytes)}
                    </td>
                    <td className="px-5 py-3 text-right">
                      <a
                        href={`/api/jobs/${jobId}/download/${art.id}`}
                        className="inline-flex items-center gap-1.5 rounded-md border border-slate-200 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:border-slate-300 hover:bg-slate-50 transition-colors whitespace-nowrap"
                      >
                        <Download className="h-3.5 w-3.5" />
                        <span>Download</span>
                      </a>
                    </td>
                  </tr>
                ))}
            </tbody>
          </table>
        </div>
      </section>

      {metrics.mode === 'merge' && (
        <>
          {/* Status Classification Breakdown */}
          <section className="rounded-lg border border-slate-200 bg-white px-5 py-4">
            <div className="flex flex-wrap items-baseline justify-between gap-2 border-b border-slate-200 pb-3">
              <h2 className="text-base font-semibold text-slate-900">Status Rule Classification (Column O)</h2>
              <span className="text-xs text-slate-500 font-mono tabular-nums">
                Excluded Done from Summary: {metrics.excludedDoneInSummary.toLocaleString()}
              </span>
            </div>
            <div className="mt-4 grid grid-cols-2 gap-4 sm:grid-cols-3 lg:grid-cols-6">
              {[
                { label: 'Done (<=14d)', value: metrics.statusCounts.done, tone: 'text-emerald-700' },
                { label: 'NotDone|Site', value: metrics.statusCounts.notDoneSite, tone: 'text-amber-700' },
                { label: 'NotDone|Other', value: metrics.statusCounts.notDoneOther, tone: 'text-slate-900' },
                { label: 'Obsolete (Obs)', value: metrics.statusCounts.obs, tone: 'text-rose-700' },
                { label: 'OutScope', value: metrics.statusCounts.outScope, tone: 'text-slate-600' },
                { label: 'Unchanged', value: metrics.statusCounts.unchanged, tone: 'text-slate-500' },
              ].map((item) => (
                <div key={item.label} className="border-r border-slate-100 last:border-r-0 pr-3">
                  <div className="text-xs text-slate-500">{item.label}</div>
                  <div className={`mt-1 text-xl font-semibold font-mono tabular-nums ${item.tone}`}>
                    {item.value.toLocaleString()}
                  </div>
                </div>
              ))}
            </div>
          </section>

          {/* Pivot Summary Table */}
          <section className="rounded-lg border border-slate-200 bg-white">
            <div className="border-b border-slate-200 px-5 py-4">
              <h2 className="text-base font-semibold text-slate-900">Summary Pivot (Total & Pri by SourceType)</h2>
              <p className="mt-0.5 text-xs text-slate-500">
                Mirrors the styled Summary worksheet (excludes rows where Status is Done)
              </p>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full text-sm">
                <thead>
                  <tr className="bg-slate-900 text-white text-xs font-semibold">
                    <th className="px-4 py-2 text-left border-r border-slate-700" colSpan={2}>Source Classification</th>
                    <th className="px-4 py-2 text-center border-r border-slate-700" colSpan={3}>Total</th>
                    <th className="px-4 py-2 text-center" colSpan={3}>Pri</th>
                  </tr>
                  <tr className="border-b border-slate-200 bg-slate-100 text-xs font-semibold text-slate-700">
                    <th className="px-4 py-2.5 text-left">Date</th>
                    <th className="px-4 py-2.5 text-left">SourceType</th>
                    <th className="px-4 py-2.5 text-right">Grand Total</th>
                    <th className="px-4 py-2.5 text-right">BACK</th>
                    <th className="px-4 py-2.5 text-right">New</th>
                    <th className="px-4 py-2.5 text-right">Grand Total</th>
                    <th className="px-4 py-2.5 text-right">BACK</th>
                    <th className="px-4 py-2.5 text-right">New</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {metrics.summaryRows.map((row) => {
                    const isGt = row.sourceType === 'Grand Total';
                    return (
                      <tr
                        key={row.sourceType}
                        className={isGt ? 'bg-slate-100/90 font-semibold text-slate-900' : 'hover:bg-slate-50/60 text-slate-700'}
                      >
                        <td className="px-4 py-2.5 font-mono text-xs tabular-nums">{row.date}</td>
                        <td className="px-4 py-2.5">{row.sourceType}</td>
                        <td className="px-4 py-2.5 text-right font-mono tabular-nums">{row.totalGrand.toLocaleString()}</td>
                        <td className="px-4 py-2.5 text-right font-mono tabular-nums">{row.totalBack.toLocaleString()}</td>
                        <td className="px-4 py-2.5 text-right font-mono tabular-nums">{row.totalNew.toLocaleString()}</td>
                        <td className="px-4 py-2.5 text-right font-mono tabular-nums">{row.priGrand.toLocaleString()}</td>
                        <td className="px-4 py-2.5 text-right font-mono tabular-nums">{row.priBack.toLocaleString()}</td>
                        <td className="px-4 py-2.5 text-right font-mono tabular-nums">{row.priNew.toLocaleString()}</td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </section>

          {/* Monthly Summary Table with Live Range Recalculation */}
          <section className="rounded-lg border border-slate-200 bg-white">
            <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-200 px-5 py-4">
              <div>
                <h2 className="text-base font-semibold text-slate-900">Monthly Summary (NotDone|Site by LastCheckDate)</h2>
                <p className="mt-0.5 text-xs text-slate-500 font-mono tabular-nums">
                  Range: {metrics.rangeLabel} · Matched: {metrics.monthlyMatched.toLocaleString()} · Missing Date: {metrics.monthlyNoDate.toLocaleString()}
                </p>
              </div>

              <form onSubmit={handleRecalcMonthly} className="flex flex-wrap items-center gap-2">
                <input
                  type="text"
                  value={filterFrom}
                  onChange={(e) => setFilterFrom(e.target.value)}
                  placeholder="From (e.g. 2026-01)"
                  aria-label="Filter From Year-Month"
                  className="w-36 rounded-md border border-slate-200 px-2.5 py-1.5 text-xs font-mono text-slate-800 placeholder:text-slate-400 focus:border-teal-600 focus:outline-none"
                />
                <input
                  type="text"
                  value={filterTo}
                  onChange={(e) => setFilterTo(e.target.value)}
                  placeholder="To (e.g. 2026-12)"
                  aria-label="Filter To Year-Month"
                  className="w-36 rounded-md border border-slate-200 px-2.5 py-1.5 text-xs font-mono text-slate-800 placeholder:text-slate-400 focus:border-teal-600 focus:outline-none"
                />
                <button
                  type="submit"
                  disabled={recalcLoading}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-200 bg-slate-50 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-100 transition-colors whitespace-nowrap"
                >
                  <RefreshCw className={`h-3.5 w-3.5 ${recalcLoading ? 'animate-spin' : ''}`} />
                  <span>Recalculate</span>
                </button>
              </form>
            </div>

            <div className="overflow-x-auto">
              <table className="w-full text-sm">
                <thead>
                  <tr className="bg-slate-900 text-white text-xs font-semibold">
                    <th className="px-4 py-2 text-left border-r border-slate-700">Date</th>
                    <th className="px-4 py-2 text-left border-r border-slate-700">Flag</th>
                    <th className="px-4 py-2 text-right border-r border-slate-700">Grand Total</th>
                    <th className="px-4 py-2 text-center border-r border-slate-700" colSpan={2}>Backlog</th>
                    <th className="px-4 py-2 text-center" colSpan={2}>NewAdd</th>
                  </tr>
                  <tr className="border-b border-slate-200 bg-slate-100 text-xs font-semibold text-slate-700">
                    <th className="px-4 py-2.5 text-left">Date</th>
                    <th className="px-4 py-2.5 text-left">Month</th>
                    <th className="px-4 py-2.5 text-right">Total</th>
                    <th className="px-4 py-2.5 text-right">LC Side</th>
                    <th className="px-4 py-2.5 text-right">Sourcing Side</th>
                    <th className="px-4 py-2.5 text-right">LC Side</th>
                    <th className="px-4 py-2.5 text-right">Sourcing Side</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {metrics.monthlySummaryRows.map((m) => {
                    const isGt = m.month === 'Grand Total';
                    const cellNum = (v: number) => (v === 0 && !isGt ? '—' : v.toLocaleString());
                    return (
                      <tr
                        key={m.month}
                        className={isGt ? 'bg-slate-100/90 font-semibold text-slate-900' : 'hover:bg-slate-50/60 text-slate-700'}
                      >
                        <td className="px-4 py-2.5 font-mono text-xs tabular-nums">{m.date}</td>
                        <td className="px-4 py-2.5 font-mono text-xs">{m.month}</td>
                        <td className="px-4 py-2.5 text-right font-mono tabular-nums">{m.total.toLocaleString()}</td>
                        <td className="px-4 py-2.5 text-right font-mono tabular-nums">{cellNum(m.backlogLc)}</td>
                        <td className="px-4 py-2.5 text-right font-mono tabular-nums">{cellNum(m.backlogSrc)}</td>
                        <td className="px-4 py-2.5 text-right font-mono tabular-nums">{cellNum(m.newAddLc)}</td>
                        <td className="px-4 py-2.5 text-right font-mono tabular-nums">{cellNum(m.newAddSrc)}</td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </section>
        </>
      )}
    </div>
  );
};
