import React, { useEffect, useRef, useState } from 'react';
import {
  Play,
  FilePlus2,
  Trash2,
  ArrowUp,
  ArrowDown,
  FlaskConical,
  Download,
  CheckCircle2,
  AlertCircle,
  FolderOpen,
} from 'lucide-react';
import { FileDropZone, formatBytes } from './components/FileDropZone';
import { AnalyticsView } from './components/AnalyticsView';
import { DataGridView } from './components/DataGridView';
import type {
  ExtraLookupItem,
  JobEvent,
  LookupMode,
  MonthlySummaryRow,
  PipelineMetrics,
  SourcingMode,
  SplitMode,
} from './types';

interface DesktopUpdateState {
  status: 'idle' | 'checking' | 'up_to_date' | 'ready' | 'major_update' | 'disabled' | 'error';
  version?: string;
  commit?: string;
  buildTime?: string;
  releasesUrl?: string;
  message?: string;
}

interface ElectronAPI {
  isDesktop: boolean;
  getFilePath: (file: File) => string;
  openPath: (targetPath: string) => Promise<boolean>;
  pickOutputDir: () => Promise<string | null>;
  openExternal?: (url: string) => Promise<boolean>;
  checkForUpdates?: () => Promise<DesktopUpdateState>;
  getUpdateStatus?: () => Promise<DesktopUpdateState>;
  applyUpdate?: () => Promise<boolean>;
  onUpdateStatus?: (cb: (state: DesktopUpdateState) => void) => () => void;
}

declare global {
  interface Window {
    electronAPI?: ElectronAPI;
  }
}

type NavTab = 'pipeline' | 'lookups' | 'analytics' | 'grid';

function getLocalIsoDate(): string {
  const d = new Date();
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `${y}-${m}-${day}`;
}

export default function App() {
  const [activeTab, setActiveTab] = useState<NavTab>('pipeline');

  // Input files
  const [prevFile, setPrevFile] = useState<File | null>(null);
  const [currFile, setCurrFile] = useState<File | null>(null);
  const [masterFile, setMasterFile] = useState<File | null>(null);
  const [toolMappingFile, setToolMappingFile] = useState<File | null>(null);
  const [sourcingFile, setSourcingFile] = useState<File | null>(null);

  // Output names & options
  const [newOutName, setNewOutName] = useState('');
  const [newOutFormat, setNewOutFormat] = useState<'xlsx' | 'csv' | 'txt'>('xlsx');
  const [mergeOutName, setMergeOutName] = useState('');
  const [toolMode, setToolMode] = useState<LookupMode>('fill_blanks');
  const [sourcingMode, setSourcingMode] = useState<SourcingMode>('replace_all');
  const [rangeFrom, setRangeFrom] = useState('');
  const [rangeTo, setRangeTo] = useState('');
  const [reportDate, setReportDate] = useState<string>(() => getLocalIsoDate());
  const [exportSplits, setExportSplits] = useState(true);
  const [splitMode, setSplitMode] = useState<SplitMode>('separate_files');

  // Extra lookup files
  const [extraKeyCol, setExtraKeyCol] = useState('PartID');
  const [extraMode, setExtraMode] = useState<LookupMode>('fill_blanks');
  const [extraList, setExtraList] = useState<ExtraLookupItem[]>([]);
  const extraInputRef = useRef<HTMLInputElement>(null);

  // Execution state
  const [isRunning, setIsRunning] = useState(false);
  const [progress, setProgress] = useState(0);
  const [logs, setLogs] = useState<string[]>([]);
  const [errorMsg, setErrorMsg] = useState<string | null>(null);
  const [jobId, setJobId] = useState<string | null>(null);
  const [metrics, setMetrics] = useState<PipelineMetrics | null>(null);
  const [desktopOutDir, setDesktopOutDir] = useState<string | null>(null);
  const [customOutDir, setCustomOutDir] = useState<string>('');
  const [updateState, setUpdateState] = useState<DesktopUpdateState>({ status: 'idle' });
  const [updateFeedback, setUpdateFeedback] = useState<string | null>(null);

  const isDesktop = Boolean(window.electronAPI?.isDesktop);
  const desktopToken =
    typeof window !== 'undefined' ? new URLSearchParams(window.location.search).get('desktopToken') || '' : '';

  const logEndRef = useRef<HTMLDivElement>(null);
  const eventSourceRef = useRef<EventSource | null>(null);
  const uploadCacheRef = useRef<{ sessionId: string; uploadedKeys: Map<string, string> } | null>(null);

  useEffect(() => {
    logEndRef.current?.scrollIntoView({ behavior: 'smooth' });
  }, [logs]);

  useEffect(() => {
    return () => {
      eventSourceRef.current?.close();
    };
  }, []);

  useEffect(() => {
    if (!isDesktop || !window.electronAPI) return;
    window.electronAPI.getUpdateStatus?.().then((state) => {
      if (state && state.status !== 'idle') setUpdateState(state);
    }).catch(() => {});
    const unsubscribe = window.electronAPI.onUpdateStatus?.((state) => {
      setUpdateState(state);
      if (state.status === 'up_to_date') {
        setUpdateFeedback('Already up to date');
      } else if (state.status === 'checking') {
        setUpdateFeedback('Checking...');
      } else if (state.status === 'error') {
        setUpdateFeedback(state.message || 'Update check failed');
      } else {
        setUpdateFeedback(null);
      }
    });
    return () => {
      unsubscribe?.();
    };
  }, [isDesktop]);

  const handleCurrFileChange = (file: File | null) => {
    setCurrFile(file);
    if (file) {
      const base = file.name.replace(/\.[^.]+$/, '');
      if (!newOutName) setNewOutName(`${base}_New_Only`);
      if (!mergeOutName) setMergeOutName(`${base}_Merged`);
    }
  };

  const appendLogLine = (line: string) => {
    setLogs((prev) => [...prev, line]);
  };

  const uploadFilesChunked = async (entries: Array<{ field: string; file: File }>): Promise<string> => {
    let sessionId = uploadCacheRef.current?.sessionId ?? '';
    let uploadedKeys = uploadCacheRef.current?.uploadedKeys ?? new Map<string, string>();

    if (!sessionId) {
      const initResp = await fetch('/api/uploads/init', { method: 'POST' });
      if (!initResp.ok) throw new Error('Failed to initialize upload session.');
      const initData = await initResp.json();
      sessionId = initData.sessionId;
      uploadedKeys = new Map<string, string>();
      uploadCacheRef.current = { sessionId, uploadedKeys };
    }

    const CHUNK_SIZE = 8 * 1024 * 1024; // 8 MB per request (safe under Cloud Run 32MB limit)
    const CONCURRENCY = 4;
    const totalBytesAll = entries.reduce((acc, e) => acc + Math.max(1, e.file.size), 0);
    let bytesSentAll = 0;

    interface ChunkTask {
      field: string;
      file: File;
      fileSig: string;
      uploadToken: string;
      chunkIndex: number;
      totalChunks: number;
      start: number;
      end: number;
    }

    const tasks: ChunkTask[] = [];
    const remainingPerField = new Map<string, number>();

    for (const { field, file } of entries) {
      const fileSig = `${file.name}:${file.size}:${file.lastModified}`;
      if (uploadedKeys.get(field) === fileSig) {
        bytesSentAll += Math.max(1, file.size);
        appendLogLine(`Using cached upload for ${file.name} (${formatBytes(file.size)}).`);
        setProgress(Math.max(2, Math.min(25, Math.round((bytesSentAll / totalBytesAll) * 25))));
        continue;
      }

      const totalChunks = Math.max(1, Math.ceil(file.size / CHUNK_SIZE));
      const uploadToken = `${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 7)}`;
      remainingPerField.set(field, totalChunks);
      appendLogLine(`Uploading ${file.name} (${formatBytes(file.size)}) in ${totalChunks} chunk(s)...`);

      for (let chunkIndex = 0; chunkIndex < totalChunks; chunkIndex++) {
        const start = chunkIndex * CHUNK_SIZE;
        const end = Math.min(file.size, start + CHUNK_SIZE);
        tasks.push({ field, file, fileSig, uploadToken, chunkIndex, totalChunks, start, end });
      }
    }

    if (tasks.length === 0) return sessionId;

    let taskCursor = 0;
    let sessionExpired = false;

    const runWorker = async () => {
      while (true) {
        if (sessionExpired) return;
        const idx = taskCursor++;
        if (idx >= tasks.length) return;
        const t = tasks[idx];
        const slice = t.file.slice(t.start, t.end);

        const qs = new URLSearchParams({
          sessionId,
          field: t.field,
          fileName: t.file.name,
          chunkIndex: String(t.chunkIndex),
          totalChunks: String(t.totalChunks),
          offset: String(t.start),
          uploadToken: t.uploadToken,
        });

        const chunkResp = await fetch(`/api/uploads/chunk?${qs.toString()}`, {
          method: 'POST',
          headers: { 'Content-Type': 'application/octet-stream' },
          body: slice,
        });

        if (chunkResp.status === 404) {
          sessionExpired = true;
          return;
        }

        if (!chunkResp.ok) {
          let errText = `Upload failed (${chunkResp.status})`;
          try {
            const j = await chunkResp.json();
            if (j?.error) errText = j.error;
          } catch {
            // ignore
          }
          throw new Error(errText);
        }

        bytesSentAll += t.end - t.start;
        setProgress(Math.max(2, Math.min(25, Math.round((bytesSentAll / totalBytesAll) * 25))));

        const rem = (remainingPerField.get(t.field) ?? 1) - 1;
        remainingPerField.set(t.field, rem);
        if (rem === 0) {
          uploadedKeys.set(t.field, t.fileSig);
          appendLogLine(`Uploaded ${t.file.name} (${formatBytes(t.file.size)}).`);
        }
      }
    };

    const workers = Array.from({ length: Math.min(CONCURRENCY, tasks.length) }, () => runWorker());
    await Promise.all(workers);

    if (sessionExpired) {
      uploadCacheRef.current = null;
      return uploadFilesChunked(entries);
    }

    return sessionId;
  };

  const subscribeJobEvents = (id: string) => {
    eventSourceRef.current?.close();
    const es = new EventSource(`/api/jobs/${id}/events`);
    eventSourceRef.current = es;

    es.onmessage = (evt) => {
      try {
        const data: JobEvent = JSON.parse(evt.data);
        if (data.type === 'log' && data.message) {
          setLogs((prev) => [...prev, data.message!]);
        } else if (data.type === 'progress' && typeof data.progress === 'number') {
          setProgress((prev) => Math.max(prev, Math.round(25 + data.progress! * 0.75)));
        } else if (data.type === 'done' && data.metrics) {
          setProgress(100);
          setMetrics(data.metrics);
          setIsRunning(false);
          es.close();
        } else if (data.type === 'error') {
          setErrorMsg(data.message || 'Pipeline execution failed.');
          setIsRunning(false);
          es.close();
        }
      } catch {
        // ignore parse errors
      }
    };

    es.onerror = () => {
      setIsRunning(false);
      es.close();
    };
  };

  const startExtractNew = async () => {
    if (!prevFile || !currFile) {
      setErrorMsg('Please provide both Last Week and Current Week files before exporting New rows.');
      return;
    }
    setErrorMsg(null);
    setMetrics(null);
    setDesktopOutDir(null);
    setLogs([]);
    setProgress(2);
    setIsRunning(true);

    try {
      const prevLocal = isDesktop ? window.electronAPI?.getFilePath(prevFile) || '' : '';
      const currLocal = isDesktop ? window.electronAPI?.getFilePath(currFile) || '' : '';

      if (isDesktop && desktopToken && prevLocal && currLocal) {
        appendLogLine('Desktop mode: reading local files directly from disk (zero upload).');
        setProgress(25);
        const resp = await fetch('/api/jobs/extract-new-local', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json', 'x-desktop-token': desktopToken },
          body: JSON.stringify({
            prevPath: prevLocal,
            currPath: currLocal,
            outputBaseName: newOutName.trim() || 'New_Only',
            outputFormat: newOutFormat,
            customOutDir: customOutDir || undefined,
          }),
        });
        const data = await resp.json();
        if (!resp.ok) throw new Error(data.error || 'Failed to start job');
        if (data.outDir) setDesktopOutDir(data.outDir);
        setJobId(data.jobId);
        subscribeJobEvents(data.jobId);
        return;
      }

      const sessionId = await uploadFilesChunked([
        { field: 'prevFile', file: prevFile },
        { field: 'currFile', file: currFile },
      ]);
      appendLogLine('Starting New-Only extraction worker...');
      const resp = await fetch('/api/jobs/extract-new', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          sessionId,
          outputBaseName: newOutName.trim() || 'New_Only',
          outputFormat: newOutFormat,
        }),
      });
      const data = await resp.json();
      if (!resp.ok) throw new Error(data.error || 'Failed to start job');
      setJobId(data.jobId);
      subscribeJobEvents(data.jobId);
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      appendLogLine(`ERROR: ${msg}`);
      setErrorMsg(msg);
      setIsRunning(false);
    }
  };

  const startMergePipeline = async () => {
    if (!prevFile || !currFile) {
      setErrorMsg('Please provide both Last Week and Current Week files before running the merge.');
      return;
    }
    setErrorMsg(null);
    setMetrics(null);
    setDesktopOutDir(null);
    setLogs([]);
    setProgress(2);
    setIsRunning(true);

    try {
      const prevLocal = isDesktop ? window.electronAPI?.getFilePath(prevFile) || '' : '';
      const currLocal = isDesktop ? window.electronAPI?.getFilePath(currFile) || '' : '';
      const masterLocal = isDesktop && masterFile ? window.electronAPI?.getFilePath(masterFile) || '' : '';
      const toolLocal = isDesktop && toolMappingFile ? window.electronAPI?.getFilePath(toolMappingFile) || '' : '';
      const srcLocal = isDesktop && sourcingFile ? window.electronAPI?.getFilePath(sourcingFile) || '' : '';
      const extraLocalPaths = isDesktop
        ? extraList.map((item) => window.electronAPI?.getFilePath(item.file) || '')
        : [];

      const canUseDirectDisk =
        isDesktop &&
        Boolean(desktopToken) &&
        Boolean(prevLocal) &&
        Boolean(currLocal) &&
        (!masterFile || Boolean(masterLocal)) &&
        (!toolMappingFile || Boolean(toolLocal)) &&
        (!sourcingFile || Boolean(srcLocal)) &&
        extraLocalPaths.every(Boolean);

      if (canUseDirectDisk) {
        appendLogLine('Desktop mode: reading local workbooks directly from disk (zero upload).');
        setProgress(25);
        const resp = await fetch('/api/jobs/merge-local', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json', 'x-desktop-token': desktopToken },
          body: JSON.stringify({
            prevPath: prevLocal,
            currPath: currLocal,
            masterPath: masterLocal || undefined,
            toolMappingPath: toolLocal || undefined,
            sourcingPath: srcLocal || undefined,
            toolMode,
            sourcingMode,
            outputBaseName: mergeOutName.trim() || 'Weekly_Report_Merged',
            rangeFrom: rangeFrom.trim(),
            rangeTo: rangeTo.trim(),
            exportSplits,
            splitMode,
            clientDate: reportDate || getLocalIsoDate(),
            customOutDir: customOutDir || undefined,
            extraMeta: extraList.map((item, idx) => ({
              priority: item.priority,
              fileField: `extra_${idx}`,
              filePath: extraLocalPaths[idx],
              keyCol: item.keyCol,
              mode: item.mode,
            })),
          }),
        });
        const data = await resp.json();
        if (!resp.ok) throw new Error(data.error || 'Failed to start pipeline');
        if (data.outDir) setDesktopOutDir(data.outDir);
        setJobId(data.jobId);
        subscribeJobEvents(data.jobId);
        return;
      }

      const filesToUpload: Array<{ field: string; file: File }> = [
        { field: 'prevFile', file: prevFile },
        { field: 'currFile', file: currFile },
      ];
      if (masterFile) filesToUpload.push({ field: 'masterFile', file: masterFile });
      if (toolMappingFile) filesToUpload.push({ field: 'toolMappingFile', file: toolMappingFile });
      if (sourcingFile) filesToUpload.push({ field: 'sourcingFile', file: sourcingFile });

      const extraMeta = extraList.map((item, idx) => {
        const field = `extra_${idx}`;
        filesToUpload.push({ field, file: item.file });
        return {
          priority: item.priority,
          fileField: field,
          keyCol: item.keyCol,
          mode: item.mode,
        };
      });

      const sessionId = await uploadFilesChunked(filesToUpload);
      appendLogLine('All files uploaded. Starting merge worker...');
      const resp = await fetch('/api/jobs/merge', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          sessionId,
          toolMode,
          sourcingMode,
          outputBaseName: mergeOutName.trim() || 'Weekly_Report_Merged',
          rangeFrom: rangeFrom.trim(),
          rangeTo: rangeTo.trim(),
          exportSplits,
          splitMode,
          clientDate: reportDate || getLocalIsoDate(),
          extraMeta,
        }),
      });
      const data = await resp.json();
      if (!resp.ok) throw new Error(data.error || 'Failed to start pipeline');
      setJobId(data.jobId);
      subscribeJobEvents(data.jobId);
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      appendLogLine(`ERROR: ${msg}`);
      setErrorMsg(msg);
      setIsRunning(false);
    }
  };

  const startSampleRun = async () => {
    setErrorMsg(null);
    setMetrics(null);
    setLogs([]);
    setProgress(2);
    setIsRunning(true);
    setActiveTab('pipeline');

    try {
      const resp = await fetch('/api/jobs/demo', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          toolMode,
          sourcingMode,
          rangeFrom: rangeFrom.trim(),
          rangeTo: rangeTo.trim(),
          exportSplits,
          splitMode,
          clientDate: reportDate || getLocalIsoDate(),
        }),
      });
      const data = await resp.json();
      if (!resp.ok) throw new Error(data.error || 'Failed to run sample dataset');
      setJobId(data.jobId);
      subscribeJobEvents(data.jobId);
    } catch (err) {
      setErrorMsg(err instanceof Error ? err.message : String(err));
      setIsRunning(false);
    }
  };

  const handleAddExtras = (files: FileList | null) => {
    if (!files || files.length === 0) return;
    const key = extraKeyCol.trim() || 'PartID';
    setExtraList((prev) => {
      const next = [...prev];
      for (const file of Array.from(files)) {
        next.push({
          id: `${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
          priority: next.length + 1,
          file,
          keyCol: key,
          mode: extraMode,
        });
      }
      return next;
    });
  };

  const moveExtra = (index: number, delta: -1 | 1) => {
    setExtraList((prev) => {
      const target = index + delta;
      if (target < 0 || target >= prev.length) return prev;
      const copy = [...prev];
      [copy[index], copy[target]] = [copy[target], copy[index]];
      return copy.map((item, i) => ({ ...item, priority: i + 1 }));
    });
  };

  const removeExtra = (id: string) => {
    setExtraList((prev) =>
      prev.filter((item) => item.id !== id).map((item, i) => ({ ...item, priority: i + 1 }))
    );
  };

  const handleUpdateMonthly = (
    rows: MonthlySummaryRow[],
    matched: number,
    noDate: number,
    rangeLabel: string
  ) => {
    setMetrics((prev) =>
      prev
        ? {
            ...prev,
            monthlySummaryRows: rows,
            monthlyMatched: matched,
            monthlyNoDate: noDate,
            rangeLabel,
          }
        : prev
    );
  };

  const mainArtifact = metrics?.artifacts.find((a) => a.id === 'main');
  const zipArtifact = metrics?.artifacts.find((a) => a.id === 'zip');

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 flex flex-col">
      {/* Three-Zone Top Bar */}
      <header className="sticky top-0 z-20 border-b border-slate-200 bg-white">
        <div className="mx-auto flex max-w-7xl items-center justify-between gap-8 px-6 py-3.5">
          {/* Zone 1: Brand Title */}
          <a
            href="#top"
            onClick={(e) => {
              e.preventDefault();
              setActiveTab('pipeline');
            }}
            className="text-base font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0"
          >
            Not Done Weekly Report Analyzer
          </a>

          {/* Zone 2: Primary Navigation Links */}
          <nav className="flex items-center gap-6 overflow-x-auto text-sm font-medium">
            <button
              type="button"
              onClick={() => setActiveTab('pipeline')}
              className={`border-b-2 py-1 transition-colors whitespace-nowrap shrink-0 ${
                activeTab === 'pipeline'
                  ? 'border-teal-700 text-slate-900'
                  : 'border-transparent text-slate-500 hover:text-slate-900'
              }`}
            >
              Pipeline
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('lookups')}
              className={`border-b-2 py-1 transition-colors whitespace-nowrap shrink-0 ${
                activeTab === 'lookups'
                  ? 'border-teal-700 text-slate-900'
                  : 'border-transparent text-slate-500 hover:text-slate-900'
              }`}
            >
              Extra Lookups{extraList.length > 0 ? ` (${extraList.length})` : ''}
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('analytics')}
              className={`border-b-2 py-1 transition-colors whitespace-nowrap shrink-0 ${
                activeTab === 'analytics'
                  ? 'border-teal-700 text-slate-900'
                  : 'border-transparent text-slate-500 hover:text-slate-900'
              }`}
            >
              Analytics
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('grid')}
              className={`border-b-2 py-1 transition-colors whitespace-nowrap shrink-0 ${
                activeTab === 'grid'
                  ? 'border-teal-700 text-slate-900'
                  : 'border-transparent text-slate-500 hover:text-slate-900'
              }`}
            >
              Data Grid
            </button>
          </nav>

          {/* Zone 3: Single Primary Action */}
          <div className="shrink-0">
            <button
              type="button"
              disabled={isRunning}
              onClick={startSampleRun}
              className="inline-flex items-center gap-2 rounded-md border border-slate-200 bg-slate-900 px-3.5 py-2 text-xs font-semibold text-white hover:bg-slate-800 disabled:opacity-50 transition-colors whitespace-nowrap shrink-0"
            >
              <FlaskConical className="h-3.5 w-3.5" />
              <span>Run Sample Dataset</span>
            </button>
          </div>
        </div>
      </header>

      {/* Main Content */}
      <main className="mx-auto w-full max-w-7xl flex-1 px-6 py-8">
        {isDesktop && updateState.status === 'ready' && (
          <div className="mb-6 flex flex-wrap items-center justify-between gap-3 rounded-lg border border-teal-200 bg-teal-50/80 px-4 py-3 text-sm text-slate-900">
            <div className="flex items-center gap-2.5">
              <Download className="h-4 w-4 text-teal-700 shrink-0" />
              <span>
                <span className="font-semibold">Update downloaded.</span> Restart to apply the latest changes{updateState.commit ? ` (${updateState.commit.slice(0, 7)})` : ''}.
              </span>
            </div>
            <button
              type="button"
              disabled={isRunning}
              onClick={() => window.electronAPI?.applyUpdate?.()}
              className="rounded-md bg-teal-700 px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-teal-800 disabled:opacity-50 transition-colors whitespace-nowrap"
            >
              {isRunning ? 'Finish running job first' : 'Restart & Apply Update'}
            </button>
          </div>
        )}

        {isDesktop && updateState.status === 'major_update' && (
          <div className="mb-6 flex flex-wrap items-center justify-between gap-3 rounded-lg border border-amber-200 bg-amber-50/80 px-4 py-3 text-sm text-slate-900">
            <div className="flex items-center gap-2.5">
              <AlertCircle className="h-4 w-4 text-amber-700 shrink-0" />
              <span>{updateState.message || 'A new Desktop installer is available for this update.'}</span>
            </div>
            {updateState.releasesUrl && (
              <button
                type="button"
                onClick={() => window.electronAPI?.openExternal?.(updateState.releasesUrl!)}
                className="rounded-md bg-slate-900 px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-slate-800 transition-colors whitespace-nowrap"
              >
                Open Downloads
              </button>
            )}
          </div>
        )}

        {activeTab === 'pipeline' && (
          <div className="space-y-8">
            {/* Page Intro */}
            <div className="flex flex-wrap items-end justify-between gap-4">
              <div>
                <h1 className="text-2xl font-bold tracking-tight text-slate-900">
                  Not Done Weekly Report Analyzer
                </h1>
                <p className="mt-1 text-sm text-slate-600 max-w-2xl">
                  Compare Current Week against Last Week, enrich new PartIDs from Master, apply Tool Mapping &amp; Sourcing Status rules, and export styled weekly report + operational split workbooks.
                </p>
              </div>
              <div className="text-left sm:text-right space-y-0.5">
                <div className="text-xs font-semibold text-teal-800">
                  By Eng. Ahmed Eldokmery
                </div>
                <div className="text-xs text-slate-500 font-mono">
                  80-Column Schema · Streaming XLSX · Zero-Timezone Date Math
                </div>
              </div>
            </div>

            {/* Error Alert */}
            {errorMsg && (
              <div
                role="alert"
                className="flex items-start gap-3 rounded-lg border border-rose-200 bg-rose-50 px-4 py-3 text-sm text-rose-800"
              >
                <AlertCircle className="mt-0.5 h-4 w-4 shrink-0 text-rose-600" />
                <div>
                  <span className="font-semibold">Execution Error: </span>
                  <span>{errorMsg}</span>
                </div>
              </div>
            )}

            {/* Completion Banner */}
            {metrics && !isRunning && (
              <div className="flex flex-wrap items-center justify-between gap-4 rounded-lg border border-emerald-200 bg-emerald-50/60 px-5 py-3.5">
                <div className="flex items-center gap-3">
                  <CheckCircle2 className="h-5 w-5 text-emerald-700 shrink-0" />
                  <div>
                    <div className="text-sm font-semibold text-slate-900">
                      {metrics.mode === 'merge' ? 'Weekly Merge Completed' : 'New Rows Export Completed'}
                    </div>
                    <div className="text-xs text-slate-600 font-mono tabular-nums">
                      {metrics.totalRows.toLocaleString()} rows · {metrics.backCount.toLocaleString()} Back · {metrics.newCount.toLocaleString()} New · {metrics.elapsedSeconds.toFixed(2)}s
                    </div>
                  </div>
                </div>
                <div className="flex flex-wrap items-center gap-2">
                  {mainArtifact && jobId && (
                    <a
                      href={`/api/jobs/${jobId}/download/${mainArtifact.id}`}
                      className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-semibold text-slate-800 hover:bg-slate-50 whitespace-nowrap"
                    >
                      <Download className="h-3.5 w-3.5" />
                      <span>Download {mainArtifact.fileName}</span>
                    </a>
                  )}
                  {zipArtifact && jobId && (
                    <a
                      href={`/api/jobs/${jobId}/download/${zipArtifact.id}`}
                      className="inline-flex items-center gap-1.5 rounded-md bg-teal-700 px-3 py-1.5 text-xs font-semibold text-white hover:bg-teal-800 whitespace-nowrap"
                    >
                      <Download className="h-3.5 w-3.5" />
                      <span>Download All (ZIP)</span>
                    </a>
                  )}
                  {isDesktop && desktopOutDir && (
                    <button
                      type="button"
                      onClick={() => window.electronAPI?.openPath(desktopOutDir)}
                      className="inline-flex items-center gap-1.5 rounded-md border border-teal-700 bg-white px-3 py-1.5 text-xs font-semibold text-teal-800 hover:bg-teal-50 whitespace-nowrap"
                    >
                      <FolderOpen className="h-3.5 w-3.5" />
                      <span>Open Output Folder</span>
                    </button>
                  )}
                  <button
                    type="button"
                    onClick={() => setActiveTab('analytics')}
                    className="inline-flex items-center gap-1.5 rounded-md bg-slate-900 px-3 py-1.5 text-xs font-semibold text-white hover:bg-slate-800 whitespace-nowrap"
                  >
                    <span>Open Analytics</span>
                  </button>
                </div>
              </div>
            )}

            {/* Input Workbooks Grid */}
            <section className="space-y-3">
              <div className="flex items-baseline justify-between">
                <h2 className="text-sm font-semibold text-slate-900">01. Source &amp; Enrichment Workbooks</h2>
                <span className="text-xs text-slate-500">Supports .xlsx, .xlsb, .xlsm, .xls, .csv, .txt</span>
              </div>
              <div className="grid grid-cols-1 gap-3.5 md:grid-cols-2">
                <FileDropZone
                  label="Last Week Report"
                  description="Baseline for Back / New detection"
                  requirement="Required"
                  accept=".xlsx,.xlsb,.xlsm,.xls,.csv,.txt"
                  file={prevFile}
                  onFileChange={setPrevFile}
                  disabled={isRunning}
                />
                <FileDropZone
                  label="Current Week Report"
                  description="Source rows to compare & merge"
                  requirement="Required"
                  accept=".xlsx,.xlsb,.xlsm,.xls,.csv,.txt"
                  file={currFile}
                  onFileChange={handleCurrFileChange}
                  disabled={isRunning}
                />
                <FileDropZone
                  label="Master File (for New Rows)"
                  description="DB master columns starting at PartID (Col Y)"
                  requirement="Optional"
                  accept=".xlsx,.xlsb,.xlsm,.xls,.csv,.txt"
                  file={masterFile}
                  onFileChange={setMasterFile}
                  disabled={isRunning}
                />
                <FileDropZone
                  label="Tool Mapping Workbook"
                  description="Sheets 'Tool Falg' (Col P) & 'Mapping' (Cols R, S)"
                  requirement="Optional"
                  accept=".xlsx,.xlsb,.xlsm,.xls"
                  file={toolMappingFile}
                  onFileChange={setToolMappingFile}
                  disabled={isRunning}
                />
                <FileDropZone
                  label="Sourcing Status Workbook"
                  description="Shifts V,W -> T,U and updates Final Status (V,W)"
                  requirement="Optional"
                  accept=".xlsx,.xlsb,.xlsm,.xls,.csv,.txt"
                  file={sourcingFile}
                  onFileChange={setSourcingFile}
                  disabled={isRunning}
                />
              </div>
            </section>

            {/* Execution Configuration & Run Panel */}
            <section className="rounded-lg border border-slate-200 bg-white">
              <div className="border-b border-slate-200 px-5 py-3.5">
                <h2 className="text-sm font-semibold text-slate-900">02. Pipeline Rules &amp; Output Configuration</h2>
              </div>

              <div className="grid grid-cols-1 gap-6 p-5 lg:grid-cols-12">
                {/* Options */}
                <div className="grid grid-cols-1 gap-4 sm:grid-cols-2 lg:col-span-8">
                  <div>
                    <label className="block text-xs font-medium text-slate-600" htmlFor="merge-out-name">
                      Merged Workbook Name (.xlsx)
                    </label>
                    <input
                      id="merge-out-name"
                      type="text"
                      value={mergeOutName}
                      onChange={(e) => setMergeOutName(e.target.value)}
                      placeholder="Weekly_Report_Merged"
                      disabled={isRunning}
                      className="mt-1.5 w-full rounded-md border border-slate-200 px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-teal-600 focus:outline-none"
                    />
                  </div>

                  <div className="grid grid-cols-3 gap-2">
                    <div className="col-span-2">
                      <label className="block text-xs font-medium text-slate-600" htmlFor="new-out-name">
                        New-Only File Name
                      </label>
                      <input
                        id="new-out-name"
                        type="text"
                        value={newOutName}
                        onChange={(e) => setNewOutName(e.target.value)}
                        placeholder="New_Only"
                        disabled={isRunning}
                        className="mt-1.5 w-full rounded-md border border-slate-200 px-3 py-2 text-sm text-slate-900 placeholder:text-slate-400 focus:border-teal-600 focus:outline-none"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-medium text-slate-600" htmlFor="new-out-fmt">
                        Format
                      </label>
                      <select
                        id="new-out-fmt"
                        value={newOutFormat}
                        onChange={(e) => setNewOutFormat(e.target.value as 'xlsx' | 'csv' | 'txt')}
                        disabled={isRunning}
                        className="mt-1.5 w-full rounded-md border border-slate-200 bg-white px-2.5 py-2 text-sm text-slate-900 focus:border-teal-600 focus:outline-none"
                      >
                        <option value="xlsx">.xlsx</option>
                        <option value="csv">.csv</option>
                        <option value="txt">.txt</option>
                      </select>
                    </div>
                  </div>

                  <div className="grid grid-cols-2 gap-3">
                    <div>
                      <label className="block text-xs font-medium text-slate-600" htmlFor="tool-mode">
                        Tool Mapping Mode
                      </label>
                      <select
                        id="tool-mode"
                        value={toolMode}
                        onChange={(e) => setToolMode(e.target.value as LookupMode)}
                        disabled={isRunning}
                        className="mt-1.5 w-full rounded-md border border-slate-200 bg-white px-2.5 py-2 text-sm text-slate-900 focus:border-teal-600 focus:outline-none"
                      >
                        <option value="fill_blanks">fill_blanks</option>
                        <option value="overwrite">overwrite</option>
                      </select>
                    </div>
                    <div>
                      <label className="block text-xs font-medium text-slate-600" htmlFor="sourcing-mode">
                        Sourcing Status Mode
                      </label>
                      <select
                        id="sourcing-mode"
                        value={sourcingMode}
                        onChange={(e) => setSourcingMode(e.target.value as SourcingMode)}
                        disabled={isRunning}
                        className="mt-1.5 w-full rounded-md border border-slate-200 bg-white px-2.5 py-2 text-sm text-slate-900 focus:border-teal-600 focus:outline-none"
                      >
                        <option value="replace_all">replace_all</option>
                        <option value="fill_blanks">fill_blanks</option>
                      </select>
                    </div>
                  </div>

                  <div>
                    <label className="block text-xs font-medium text-slate-600">
                      Monthly Summary Date Range (From / To)
                    </label>
                    <div className="mt-1.5 flex items-center gap-2">
                      <input
                        type="text"
                        value={rangeFrom}
                        onChange={(e) => setRangeFrom(e.target.value)}
                        placeholder="YYYY-MM"
                        disabled={isRunning}
                        aria-label="Date Range From"
                        className="w-full rounded-md border border-slate-200 px-3 py-2 text-sm font-mono text-slate-900 placeholder:text-slate-400 focus:border-teal-600 focus:outline-none"
                      />
                      <span className="text-slate-400 text-xs">to</span>
                      <input
                        type="text"
                        value={rangeTo}
                        onChange={(e) => setRangeTo(e.target.value)}
                        placeholder="YYYY-MM"
                        disabled={isRunning}
                        aria-label="Date Range To"
                        className="w-full rounded-md border border-slate-200 px-3 py-2 text-sm font-mono text-slate-900 placeholder:text-slate-400 focus:border-teal-600 focus:outline-none"
                      />
                    </div>
                  </div>

                  <div>
                    <div className="flex items-center justify-between gap-2">
                      <label className="block text-xs font-medium text-slate-600" htmlFor="report-date-override">
                        Report Date (Today Override)
                      </label>
                      {reportDate !== getLocalIsoDate() && (
                        <button
                          type="button"
                          onClick={() => setReportDate(getLocalIsoDate())}
                          disabled={isRunning}
                          className="text-xs font-medium text-teal-700 hover:text-teal-900 disabled:opacity-50"
                        >
                          Reset to Today
                        </button>
                      )}
                    </div>
                    <input
                      id="report-date-override"
                      type="date"
                      value={reportDate}
                      onChange={(e) => setReportDate(e.target.value)}
                      disabled={isRunning}
                      className="mt-1.5 w-full rounded-md border border-slate-200 px-3 py-2 text-sm font-mono text-slate-900 focus:border-teal-600 focus:outline-none"
                    />
                    <p className="mt-1 text-xs text-slate-500">
                      Evaluates Done (&le;14d), Side (&lt;DDMM&gt;), summaries &amp; split filenames.
                    </p>
                  </div>

                  <div className="flex flex-col justify-start gap-2.5 sm:pt-6">
                    <label className="inline-flex items-center gap-2 text-sm font-medium text-slate-800 cursor-pointer">
                      <input
                        type="checkbox"
                        checked={exportSplits}
                        onChange={(e) => setExportSplits(e.target.checked)}
                        disabled={isRunning}
                        className="h-4 w-4 rounded border-slate-300 text-teal-700 focus:ring-teal-600"
                      />
                      <span>Export Operational Split Reports</span>
                    </label>

                    {exportSplits && (
                      <select
                        value={splitMode}
                        onChange={(e) => setSplitMode(e.target.value as SplitMode)}
                        disabled={isRunning}
                        aria-label="Split Export Mode"
                        className="w-full rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-xs font-medium text-slate-700 focus:border-teal-600 focus:outline-none"
                      >
                        <option value="separate_files">Separate .xlsx files + Manifest (DS&amp;PL, Need Run, CS_Run)</option>
                        <option value="sheets_in_workbook">3 Sheets in Companion Workbook</option>
                      </select>
                    )}
                  </div>
                </div>

                {/* Action Buttons */}
                <div className="flex flex-col justify-end gap-3 border-t border-slate-100 pt-4 lg:col-span-4 lg:border-t-0 lg:border-l lg:pl-6 lg:pt-0">
                  <button
                    type="button"
                    disabled={isRunning}
                    onClick={startExtractNew}
                    className="inline-flex w-full items-center justify-center gap-2 rounded-md border border-teal-700 bg-white px-4 py-2.5 text-sm font-semibold text-teal-800 hover:bg-teal-50 disabled:opacity-50 disabled:cursor-not-allowed transition-colors whitespace-nowrap"
                  >
                    <FilePlus2 className="h-4 w-4 shrink-0" />
                    <span>1. Export New Only (+ PartIDs)</span>
                  </button>

                  <button
                    type="button"
                    disabled={isRunning}
                    onClick={startMergePipeline}
                    className="inline-flex w-full items-center justify-center gap-2 rounded-md bg-teal-700 px-4 py-3 text-sm font-semibold text-white hover:bg-teal-800 disabled:opacity-50 disabled:cursor-not-allowed transition-colors whitespace-nowrap"
                  >
                    <Play className="h-4 w-4 shrink-0" />
                    <span>2. Run Merge &amp; Export Single XLSX</span>
                  </button>
                </div>
              </div>
            </section>

            {/* Progress & Execution Log */}
            <section className="rounded-lg border border-slate-200 bg-white">
              <div className="border-b border-slate-200 px-5 py-4">
                <div className="flex items-center justify-between text-xs font-medium">
                  <span className="text-slate-700">Pipeline Progress</span>
                  <span className="font-mono text-slate-600 tabular-nums">
                    {isRunning
                      ? `Processing — ${progress}%`
                      : errorMsg
                        ? `Failed — ${progress}%`
                        : progress === 100
                          ? 'Completed — 100%'
                          : 'Ready — 0%'}
                  </span>
                </div>
                <div className="mt-2.5 h-2.5 w-full overflow-hidden rounded-full bg-slate-100">
                  <div
                    className={`h-full transition-all duration-200 ease-out ${errorMsg ? 'bg-rose-600' : 'bg-teal-700'}`}
                    style={{ width: `${progress}%` }}
                  />
                </div>
              </div>

              <div className="p-5">
                <div className="flex items-center justify-between pb-2.5">
                  <h3 className="text-xs font-semibold text-slate-700">Execution Log</h3>
                  <button
                    type="button"
                    onClick={() => setLogs([])}
                    disabled={logs.length === 0}
                    className="text-xs text-slate-500 hover:text-slate-800 disabled:opacity-40"
                  >
                    Clear Log
                  </button>
                </div>
                <div className="h-44 overflow-y-auto rounded-md bg-slate-900 p-3.5 font-mono text-xs leading-relaxed text-slate-200">
                  {logs.length === 0 ? (
                    <span className="text-slate-500">
                      Waiting for execution. Select your workbooks or click &ldquo;Run Sample Dataset&rdquo; to inspect the pipeline.
                    </span>
                  ) : (
                    logs.map((line, idx) => (
                      <div key={idx} className="whitespace-pre-wrap">
                        <span className="text-slate-500 mr-2 tabular-nums">[{String(idx + 1).padStart(2, '0')}]</span>
                        <span className={line.startsWith('ERROR:') ? 'text-rose-400' : 'text-slate-100'}>{line}</span>
                      </div>
                    ))
                  )}
                  <div ref={logEndRef} />
                </div>
              </div>
            </section>
          </div>
        )}

        {activeTab === 'lookups' && (
          <div className="space-y-6">
            <div>
              <h1 className="text-2xl font-bold tracking-tight text-slate-900">Extra Lookup Files</h1>
              <p className="mt-1 text-sm text-slate-600">
                Apply additional workbooks in priority order by matching a shared key column (such as PartID). Matching columns in the report are filled or overwritten across all matching rows.
              </p>
            </div>

            <div className="rounded-lg border border-slate-200 bg-white p-5">
              <div className="flex flex-wrap items-end gap-4">
                <div>
                  <label className="block text-xs font-medium text-slate-600" htmlFor="extra-key">
                    Key Column
                  </label>
                  <input
                    id="extra-key"
                    type="text"
                    value={extraKeyCol}
                    onChange={(e) => setExtraKeyCol(e.target.value)}
                    className="mt-1.5 w-44 rounded-md border border-slate-200 px-3 py-2 text-sm text-slate-900 focus:border-teal-600 focus:outline-none"
                  />
                </div>
                <div>
                  <label className="block text-xs font-medium text-slate-600" htmlFor="extra-mode">
                    Update Mode
                  </label>
                  <select
                    id="extra-mode"
                    value={extraMode}
                    onChange={(e) => setExtraMode(e.target.value as LookupMode)}
                    className="mt-1.5 w-40 rounded-md border border-slate-200 bg-white px-3 py-2 text-sm text-slate-900 focus:border-teal-600 focus:outline-none"
                  >
                    <option value="fill_blanks">fill_blanks</option>
                    <option value="overwrite">overwrite</option>
                  </select>
                </div>

                <input
                  ref={extraInputRef}
                  type="file"
                  multiple
                  accept=".xlsx,.xlsb,.xlsm,.xls,.csv,.txt"
                  className="hidden"
                  onChange={(e) => {
                    handleAddExtras(e.target.files);
                    e.target.value = '';
                  }}
                />
                <button
                  type="button"
                  onClick={() => extraInputRef.current?.click()}
                  className="inline-flex items-center gap-2 rounded-md bg-teal-700 px-4 py-2 text-sm font-semibold text-white hover:bg-teal-800 transition-colors whitespace-nowrap"
                >
                  <FilePlus2 className="h-4 w-4" />
                  <span>Add Lookup Files</span>
                </button>
              </div>
            </div>

            <div className="rounded-lg border border-slate-200 bg-white overflow-hidden">
              {extraList.length === 0 ? (
                <div className="px-6 py-12 text-center text-sm text-slate-500">
                  No extra lookup files configured. Click &ldquo;Add Lookup Files&rdquo; above if you need supplemental column enrichment.
                </div>
              ) : (
                <table className="w-full text-left text-sm">
                  <thead>
                    <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-500">
                      <th className="px-5 py-3">Priority</th>
                      <th className="px-5 py-3">File Name</th>
                      <th className="px-5 py-3">Key Column</th>
                      <th className="px-5 py-3">Mode</th>
                      <th className="px-5 py-3 text-right">Size</th>
                      <th className="px-5 py-3 text-right">Order &amp; Actions</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {extraList.map((item, idx) => (
                      <tr key={item.id} className="hover:bg-slate-50/70">
                        <td className="px-5 py-3 font-mono font-semibold text-slate-900 tabular-nums">
                          {item.priority}
                        </td>
                        <td className="px-5 py-3 font-mono text-xs text-slate-800">{item.file.name}</td>
                        <td className="px-5 py-3 font-mono text-xs text-slate-600">{item.keyCol}</td>
                        <td className="px-5 py-3 text-xs text-slate-700">{item.mode}</td>
                        <td className="px-5 py-3 text-right font-mono text-xs text-slate-500 tabular-nums">
                          {formatBytes(item.file.size)}
                        </td>
                        <td className="px-5 py-3 text-right">
                          <div className="inline-flex items-center gap-1">
                            <button
                              type="button"
                              disabled={idx === 0}
                              onClick={() => moveExtra(idx, -1)}
                              aria-label="Move up"
                              className="rounded p-1.5 text-slate-500 hover:bg-slate-100 hover:text-slate-900 disabled:opacity-30"
                            >
                              <ArrowUp className="h-4 w-4" />
                            </button>
                            <button
                              type="button"
                              disabled={idx === extraList.length - 1}
                              onClick={() => moveExtra(idx, 1)}
                              aria-label="Move down"
                              className="rounded p-1.5 text-slate-500 hover:bg-slate-100 hover:text-slate-900 disabled:opacity-30"
                            >
                              <ArrowDown className="h-4 w-4" />
                            </button>
                            <button
                              type="button"
                              onClick={() => removeExtra(item.id)}
                              aria-label="Remove lookup file"
                              className="rounded p-1.5 text-rose-500 hover:bg-rose-50 hover:text-rose-700"
                            >
                              <Trash2 className="h-4 w-4" />
                            </button>
                          </div>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              )}
            </div>
          </div>
        )}

        {activeTab === 'analytics' && (
          <AnalyticsView
            jobId={jobId}
            metrics={metrics}
            onGoToPipeline={() => setActiveTab('pipeline')}
            onUpdateMonthly={handleUpdateMonthly}
          />
        )}

        {activeTab === 'grid' && (
          <DataGridView
            jobId={jobId}
            metrics={metrics}
            onGoToPipeline={() => setActiveTab('pipeline')}
          />
        )}
      </main>

      <footer className="border-t border-slate-200 bg-white px-6 py-3">
        <div className="mx-auto flex max-w-7xl flex-wrap items-center justify-between gap-3 text-xs text-slate-500">
          {isDesktop ? (
            <>
              <span className="font-mono">
                By Eng. Ahmed Eldokmery · Desktop Direct-Disk Mode{customOutDir ? ` · Save Folder: ${customOutDir}` : ''}
              </span>
              <div className="flex flex-wrap items-center gap-4">
                {updateFeedback && (
                  <span className="text-slate-600">{updateFeedback}</span>
                )}
                <button
                  type="button"
                  disabled={updateState.status === 'checking'}
                  onClick={() => {
                    setUpdateFeedback('Checking...');
                    window.electronAPI?.checkForUpdates?.();
                  }}
                  className="font-medium text-slate-700 hover:text-teal-800 disabled:opacity-50"
                >
                  Check for Updates
                </button>
                <button
                  type="button"
                  onClick={async () => {
                    const chosen = await window.electronAPI?.pickOutputDir();
                    if (chosen) setCustomOutDir(chosen);
                  }}
                  className="inline-flex items-center gap-1.5 font-medium text-teal-800 hover:text-teal-950"
                >
                  <FolderOpen className="h-3.5 w-3.5" />
                  <span>{customOutDir ? 'Change Output Folder' : 'Choose Output Folder (Optional)'}</span>
                </button>
              </div>
            </>
          ) : (
            <>
              <span>
                <span className="font-semibold text-slate-700">By Eng. Ahmed Eldokmery</span> · For zero-upload local speed on Windows, run the standalone desktop version.
              </span>
              <a
                href="/api/desktop/kit.zip"
                className="inline-flex items-center gap-1.5 font-semibold text-teal-800 hover:text-teal-950"
              >
                <Download className="h-3.5 w-3.5" />
                <span>Download Electron Desktop Kit (.zip)</span>
              </a>
            </>
          )}
        </div>
      </footer>
    </div>
  );
}
