import React, { useEffect, useState } from 'react';
import { Search, ChevronLeft, ChevronRight, ArrowRight } from 'lucide-react';
import type { PipelineMetrics, PreviewRow } from '../types';

interface DataGridViewProps {
  jobId: string | null;
  metrics: PipelineMetrics | null;
  onGoToPipeline: () => void;
}

export const DataGridView: React.FC<DataGridViewProps> = ({ jobId, metrics, onGoToPipeline }) => {
  const [search, setSearch] = useState('');
  const [flagFilter, setFlagFilter] = useState('ALL');
  const [statusFilter, setStatusFilter] = useState('ALL');
  const [offset, setOffset] = useState(0);
  const [rows, setRows] = useState<PreviewRow[]>([]);
  const [totalMatched, setTotalMatched] = useState(0);
  const [loading, setLoading] = useState(false);

  const pageSize = 50;

  useEffect(() => {
    if (!jobId || !metrics) return;
    let cancelled = false;
    const timer = setTimeout(async () => {
      setLoading(true);
      try {
        const params = new URLSearchParams({
          search,
          flag: flagFilter,
          status: statusFilter,
          offset: String(offset),
          limit: String(pageSize),
        });
        const resp = await fetch(`/api/jobs/${jobId}/rows?${params.toString()}`);
        if (resp.ok && !cancelled) {
          const data = await resp.json();
          setRows(data.rows);
          setTotalMatched(data.totalMatched);
        }
      } finally {
        if (!cancelled) setLoading(false);
      }
    }, 150);

    return () => {
      cancelled = true;
      clearTimeout(timer);
    };
  }, [jobId, metrics, search, flagFilter, statusFilter, offset]);

  if (!metrics || !jobId) {
    return (
      <div className="rounded-lg border border-slate-200 bg-white px-6 py-16 text-center">
        <h2 className="text-lg font-semibold text-slate-900">Data Grid Explorer Unavailable</h2>
        <p className="mx-auto mt-2 max-w-md text-sm text-slate-500">
          Execute a pipeline run first to inspect merged Book6 rows, applied Status rules, Side assignments, and Tool mappings.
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

  return (
    <div className="rounded-lg border border-slate-200 bg-white">
      <div className="flex flex-wrap items-center justify-between gap-4 border-b border-slate-200 px-5 py-4">
        <div>
          <h2 className="text-base font-semibold text-slate-900">Merged Book6 Row Explorer</h2>
          <p className="mt-0.5 text-xs text-slate-500 font-mono tabular-nums">
            Showing {rows.length.toLocaleString()} of {totalMatched.toLocaleString()} matching rows
          </p>
        </div>

        <div className="flex flex-wrap items-center gap-2.5">
          <div className="relative">
            <Search className="pointer-events-none absolute left-2.5 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
            <input
              type="text"
              value={search}
              onChange={(e) => {
                setSearch(e.target.value);
                setOffset(0);
              }}
              placeholder="Search PartID, ZPart, Company, Side..."
              className="w-64 rounded-md border border-slate-200 pl-8 pr-3 py-1.5 text-xs text-slate-800 placeholder:text-slate-400 focus:border-teal-600 focus:outline-none"
            />
          </div>

          <div className="flex items-center gap-1 rounded-md bg-slate-100 p-1">
            {['ALL', 'Back', 'New'].map((fl) => (
              <button
                key={fl}
                type="button"
                onClick={() => {
                  setFlagFilter(fl);
                  setOffset(0);
                }}
                className={`rounded px-2.5 py-1 text-xs font-medium transition-colors whitespace-nowrap ${
                  flagFilter === fl
                    ? 'bg-white text-slate-900 shadow-xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                {fl === 'ALL' ? 'All Flags' : fl}
              </button>
            ))}
          </div>

          <select
            value={statusFilter}
            onChange={(e) => {
              setStatusFilter(e.target.value);
              setOffset(0);
            }}
            aria-label="Filter by Status"
            className="rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-xs text-slate-700 focus:border-teal-600 focus:outline-none"
          >
            <option value="ALL">All Statuses</option>
            <option value="Done">Done</option>
            <option value="NotDone|Site">NotDone|Site</option>
            <option value="NotDone|Other">NotDone|Other</option>
            <option value="Obs">Obs</option>
            <option value="OutScope">OutScope</option>
          </select>
        </div>
      </div>

      <div className="overflow-x-auto">
        <table className="w-full text-left text-xs">
          <thead>
            <tr className="border-b border-slate-200 bg-slate-50 text-slate-500 font-semibold">
              <th className="px-4 py-2.5 text-right">#</th>
              <th className="px-4 py-2.5">PartID</th>
              <th className="px-4 py-2.5">Zpart</th>
              <th className="px-4 py-2.5">LatestCompany</th>
              <th className="px-4 py-2.5">Flag</th>
              <th className="px-4 py-2.5">Status</th>
              <th className="px-4 py-2.5">Tool</th>
              <th className="px-4 py-2.5">Side</th>
              <th className="px-4 py-2.5">SourceType</th>
              <th className="px-4 py-2.5">LastCheckDate</th>
              <th className="px-4 py-2.5">ZLC</th>
              <th className="px-4 py-2.5">Final Status</th>
            </tr>
          </thead>
          <tbody className="divide-y divide-slate-100">
            {loading && rows.length === 0 ? (
              Array.from({ length: 8 }).map((_, idx) => (
                <tr key={idx} className="animate-pulse">
                  <td colSpan={12} className="px-4 py-3">
                    <div className="h-3 w-full rounded bg-slate-100" />
                  </td>
                </tr>
              ))
            ) : rows.length === 0 ? (
              <tr>
                <td colSpan={12} className="px-4 py-12 text-center text-sm text-slate-500">
                  No rows match your current search or filter criteria.
                </td>
              </tr>
            ) : (
              rows.map((r) => (
                <tr key={r.rowIndex} className="hover:bg-slate-50/70 transition-colors">
                  <td className="px-4 py-2.5 text-right font-mono text-slate-400 tabular-nums">{r.rowIndex}</td>
                  <td className="px-4 py-2.5 font-mono font-medium text-slate-900 tabular-nums">{r.partId || '—'}</td>
                  <td className="px-4 py-2.5 font-mono text-slate-700 max-w-[140px] truncate">{r.zPart || '—'}</td>
                  <td className="px-4 py-2.5 text-slate-700 max-w-[180px] truncate">{r.latestCompany || r.zCompany || '—'}</td>
                  <td className="px-4 py-2.5 font-medium">
                    <span className={r.flag === 'New' ? 'text-teal-700' : 'text-slate-600'}>{r.flag || '—'}</span>
                  </td>
                  <td className="px-4 py-2.5 font-mono">
                    <span
                      className={
                        r.status === 'Done'
                          ? 'text-emerald-700 font-medium'
                          : r.status === 'NotDone|Site'
                          ? 'text-amber-700 font-medium'
                          : r.status === 'Obs'
                          ? 'text-rose-700 font-medium'
                          : 'text-slate-700'
                      }
                    >
                      {r.status || '—'}
                    </span>
                  </td>
                  <td className="px-4 py-2.5 text-slate-700">{r.tool || '—'}</td>
                  <td className="px-4 py-2.5 font-mono text-slate-700">{r.side || '—'}</td>
                  <td className="px-4 py-2.5 text-slate-700">{r.sourceType || '—'}</td>
                  <td className="px-4 py-2.5 font-mono text-slate-600 tabular-nums">{r.lastCheckDate || '—'}</td>
                  <td className="px-4 py-2.5 text-slate-700">{r.zlc || '—'}</td>
                  <td className="px-4 py-2.5 text-slate-700 max-w-[160px] truncate">{r.finalStatusCurr || '—'}</td>
                </tr>
              ))
            )}
          </tbody>
        </table>
      </div>

      <div className="flex items-center justify-between border-t border-slate-200 px-5 py-3">
        <span className="text-xs text-slate-500 font-mono tabular-nums">
          Page {Math.floor(offset / pageSize) + 1} of {Math.max(1, Math.ceil(totalMatched / pageSize))}
        </span>
        <div className="flex items-center gap-2">
          <button
            type="button"
            disabled={offset === 0}
            onClick={() => setOffset((p) => Math.max(0, p - pageSize))}
            className="inline-flex items-center gap-1 rounded-md border border-slate-200 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 disabled:cursor-not-allowed"
          >
            <ChevronLeft className="h-3.5 w-3.5" />
            <span>Previous</span>
          </button>
          <button
            type="button"
            disabled={offset + pageSize >= totalMatched}
            onClick={() => setOffset((p) => p + pageSize)}
            className="inline-flex items-center gap-1 rounded-md border border-slate-200 px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 disabled:cursor-not-allowed"
          >
            <span>Next</span>
            <ChevronRight className="h-3.5 w-3.5" />
          </button>
        </div>
      </div>
    </div>
  );
};
