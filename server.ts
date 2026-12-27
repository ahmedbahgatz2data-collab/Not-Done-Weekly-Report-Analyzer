import express from 'express';
import fs from 'fs';
import os from 'os';
import path from 'path';
import readline from 'readline';
import crypto from 'crypto';
import { EventEmitter } from 'events';
import { Worker } from 'worker_threads';
import { fileURLToPath } from 'url';
import { ZipArchive } from 'archiver';
import {
  BOOK6_TEMPLATE_HEADERS,
  FLAG_IDX,
  LAST_CHECK_IDX,
  SIDE_COL_IDX,
  STATUS_COL_IDX,
  computeMonthlySideSummary,
  type CalendarDate,
  type CellValue,
} from './server/pipeline.ts';
import { generateDemoWorkbooks } from './server/sampleData.ts';
import type {
  ExtraLookupSpec,
  ExtractNewConfig,
  JobEvent,
  LookupMode,
  PipelineConfig,
  PipelineMetrics,
  PreviewRow,
  SplitMode,
} from './server/types.ts';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const JOBS_ROOT = path.join(os.tmpdir(), 'not_done_analyzer_jobs');
const UPLOADS_ROOT = path.join(os.tmpdir(), 'not_done_analyzer_uploads');
fs.mkdirSync(JOBS_ROOT, { recursive: true });
fs.mkdirSync(UPLOADS_ROOT, { recursive: true });

interface UploadedFileInfo {
  field: string;
  originalName: string;
  filePath: string;
  sizeBytes: number;
}

interface PendingUploadPart {
  uploadToken: string;
  partPath: string;
  totalChunks: number;
  received: Set<number>;
}

interface UploadSession {
  id: string;
  createdAt: number;
  dir: string;
  files: Map<string, UploadedFileInfo>;
  pending: Map<string, PendingUploadPart>;
}

interface JobRecord {
  id: string;
  createdAt: number;
  status: 'running' | 'done' | 'error';
  progress: number;
  logs: string[];
  metrics?: PipelineMetrics;
  error?: string;
  rowCachePath?: string;
  today?: CalendarDate;
  outDir: string;
  emitter: EventEmitter;
}

const uploadSessions = new Map<string, UploadSession>();
const jobs = new Map<string, JobRecord>();

function cleanupOldState() {
  const cutoff = Date.now() - 2 * 60 * 60 * 1000;
  for (const [id, job] of jobs.entries()) {
    if (job.createdAt < cutoff && job.status !== 'running') {
      jobs.delete(id);
      try {
        fs.rmSync(job.outDir, { recursive: true, force: true });
      } catch {
        // ignore
      }
    }
  }
  for (const [id, sess] of uploadSessions.entries()) {
    if (sess.createdAt < cutoff) {
      uploadSessions.delete(id);
      try {
        fs.rmSync(sess.dir, { recursive: true, force: true });
      } catch {
        // ignore
      }
    }
  }
}

setInterval(cleanupOldState, 15 * 60 * 1000).unref();

function createJob(): { job: JobRecord; uploadDir: string; outDir: string } {
  const id = crypto.randomUUID();
  const baseDir = path.join(JOBS_ROOT, id);
  const uploadDir = path.join(baseDir, 'uploads');
  const outDir = path.join(baseDir, 'outputs');
  fs.mkdirSync(uploadDir, { recursive: true });
  fs.mkdirSync(outDir, { recursive: true });

  const job: JobRecord = {
    id,
    createdAt: Date.now(),
    status: 'running',
    progress: 0,
    logs: [],
    outDir: baseDir,
    emitter: new EventEmitter(),
  };
  job.emitter.setMaxListeners(20);
  jobs.set(id, job);
  return { job, uploadDir, outDir };
}

function emitJobEvent(job: JobRecord, ev: JobEvent) {
  if (ev.type === 'log' && ev.message) {
    job.logs.push(ev.message);
  } else if (ev.type === 'progress' && typeof ev.progress === 'number') {
    job.progress = ev.progress;
  }
  job.emitter.emit('event', ev);
}

function spawnPipelineWorker(
  job: JobRecord,
  mode: 'merge' | 'extract_new',
  config: PipelineConfig | ExtractNewConfig,
  outDir: string
) {
  const bundledWorker = [
    path.resolve(__dirname, 'server', 'worker.mjs'),
    path.resolve(__dirname, 'worker.mjs'),
  ].find((p) => fs.existsSync(p));
  const workerPath = bundledWorker ?? path.resolve(__dirname, 'server', 'worker.ts');

  const worker = new Worker(workerPath, {
    workerData: { mode, config, outDir },
    execArgv: [],
    resourceLimits: { maxOldGenerationSizeMb: 3200 },
  });

  worker.on('message', (msg: { type: string; message?: string; progress?: number; metrics?: PipelineMetrics; rowCachePath?: string; today?: CalendarDate }) => {
    if (msg.type === 'log' && msg.message) {
      emitJobEvent(job, { type: 'log', message: msg.message });
    } else if (msg.type === 'progress' && typeof msg.progress === 'number') {
      emitJobEvent(job, { type: 'progress', progress: msg.progress });
    } else if (msg.type === 'done' && msg.metrics) {
      job.status = 'done';
      job.progress = 100;
      job.metrics = msg.metrics;
      job.rowCachePath = msg.rowCachePath;
      job.today = msg.today;
      emitJobEvent(job, { type: 'done', progress: 100, metrics: msg.metrics });
    } else if (msg.type === 'error') {
      const errTxt = msg.message || 'Worker failed';
      job.status = 'error';
      job.error = errTxt;
      emitJobEvent(job, { type: 'log', message: `ERROR: ${errTxt}` });
      emitJobEvent(job, { type: 'error', message: errTxt });
    }
  });

  worker.on('error', (err) => {
    if (job.status === 'running') {
      const errTxt = err.message || String(err);
      job.status = 'error';
      job.error = errTxt;
      emitJobEvent(job, { type: 'log', message: `ERROR: ${errTxt}` });
      emitJobEvent(job, { type: 'error', message: errTxt });
    }
  });

  worker.on('exit', (code) => {
    if (code !== 0 && job.status === 'running') {
      const errTxt = `Processing worker exited unexpectedly (code ${code}).`;
      job.status = 'error';
      job.error = errTxt;
      emitJobEvent(job, { type: 'log', message: `ERROR: ${errTxt}` });
      emitJobEvent(job, { type: 'error', message: errTxt });
    }
  });
}

async function readPreviewRowsFromCache(
  cachePath: string,
  filter: { search: string; flag: string; status: string; offset: number; limit: number }
): Promise<{ totalMatched: number; rows: PreviewRow[] }> {
  const rl = readline.createInterface({
    input: fs.createReadStream(cachePath, { encoding: 'utf8' }),
    crlfDelay: Infinity,
  });

  const rows: PreviewRow[] = [];
  let totalMatched = 0;

  for await (const line of rl) {
    if (!line) continue;
    const r = JSON.parse(line) as PreviewRow;
    if (filter.flag !== 'ALL' && r.flag.toLowerCase() !== filter.flag.toLowerCase()) continue;
    if (filter.status !== 'ALL' && r.status.toLowerCase() !== filter.status.toLowerCase()) continue;
    if (filter.search) {
      const hay = `${r.partId} ${r.zPart} ${r.zCompany} ${r.latestCompany} ${r.tool} ${r.side} ${r.finalStatusCurr}`.toLowerCase();
      if (!hay.includes(filter.search)) continue;
    }

    if (totalMatched >= filter.offset && rows.length < filter.limit) {
      rows.push(r);
    }
    totalMatched++;
  }
  return { totalMatched, rows };
}

async function recalcMonthlyFromCache(
  cachePath: string,
  today: CalendarDate,
  legacySpec: string,
  rangeFrom: string,
  rangeTo: string
) {
  const rl = readline.createInterface({
    input: fs.createReadStream(cachePath, { encoding: 'utf8' }),
    crlfDelay: Infinity,
  });

  const compactRows: CellValue[][] = [];
  for await (const line of rl) {
    if (!line) continue;
    const r = JSON.parse(line) as PreviewRow;
    if (r.status.trim().toLowerCase() !== 'notdone|site') continue;
    const row = new Array<CellValue>(LAST_CHECK_IDX + 1).fill('');
    row[STATUS_COL_IDX] = r.status;
    row[FLAG_IDX] = r.flag;
    row[SIDE_COL_IDX] = r.side;
    row[LAST_CHECK_IDX] = r.lastCheckDate;
    compactRows.push(row);
  }
  return computeMonthlySideSummary(compactRows, today, legacySpec, rangeFrom, rangeTo);
}

async function startServer() {
  const app = express();

  // Parallel positional chunked binary upload endpoint (must come before express.json)
  app.post(
    '/api/uploads/chunk',
    express.raw({ type: 'application/octet-stream', limit: '16mb' }),
    (req, res) => {
      const sessionId = String(req.query.sessionId || '');
      const field = String(req.query.field || '').replace(/[^a-zA-Z0-9_-]/g, '');
      const fileName = String(req.query.fileName || 'file.xlsx');
      const chunkIndex = Number(req.query.chunkIndex);
      const totalChunks = Number(req.query.totalChunks);
      const offset = Number(req.query.offset);
      const uploadToken = String(req.query.uploadToken || 'default');

      const sess = uploadSessions.get(sessionId);
      if (!sess) {
        res.status(404).json({ error: 'Upload session expired or not found.' });
        return;
      }
      if (
        !field ||
        !Number.isInteger(chunkIndex) ||
        chunkIndex < 0 ||
        !Number.isInteger(totalChunks) ||
        totalChunks <= 0 ||
        !Number.isFinite(offset) ||
        offset < 0
      ) {
        res.status(400).json({ error: 'Invalid chunk parameters.' });
        return;
      }

      const buf = Buffer.isBuffer(req.body) ? req.body : Buffer.alloc(0);
      const safeName = path.basename(fileName).replace(/[^a-zA-Z0-9._-]/g, '_');
      const partPath = path.join(sess.dir, `${field}__${uploadToken}.part`);
      const finalPath = path.join(sess.dir, `${field}__${safeName}`);

      let pending = sess.pending.get(field);
      if (!pending || pending.uploadToken !== uploadToken) {
        pending = { uploadToken, partPath, totalChunks, received: new Set<number>() };
        sess.pending.set(field, pending);
      }

      const fd = fs.openSync(partPath, fs.existsSync(partPath) ? 'r+' : 'w+');
      try {
        let written = 0;
        while (written < buf.length) {
          written += fs.writeSync(fd, buf, written, buf.length - written, offset + written);
        }
      } finally {
        fs.closeSync(fd);
      }

      pending.received.add(chunkIndex);

      if (pending.received.size >= totalChunks) {
        fs.renameSync(partPath, finalPath);
        sess.pending.delete(field);
        const sizeBytes = fs.statSync(finalPath).size;
        sess.files.set(field, {
          field,
          originalName: fileName,
          filePath: finalPath,
          sizeBytes,
        });
        res.json({ ok: true, completed: true, sizeBytes });
        return;
      }

      res.json({ ok: true, completed: false, chunkIndex });
    }
  );

  app.use(express.json({ limit: '4mb' }));

  app.get('/api/health', (_req, res) => {
    res.json({ ok: true, templateCols: BOOK6_TEMPLATE_HEADERS.length });
  });

  app.post('/api/uploads/init', (_req, res) => {
    const id = crypto.randomUUID();
    const dir = path.join(UPLOADS_ROOT, id);
    fs.mkdirSync(dir, { recursive: true });
    uploadSessions.set(id, { id, createdAt: Date.now(), dir, files: new Map(), pending: new Map() });
    res.json({ sessionId: id });
  });

  // Start Merge & Export Job (JSON using uploaded session files)
  app.post('/api/jobs/merge', (req, res) => {
    const sessionId = String(req.body?.sessionId || '');
    const sess = uploadSessions.get(sessionId);
    if (!sess) {
      res.status(400).json({ error: 'Upload session not found. Please re-select files and try again.' });
      return;
    }

    const prevFile = sess.files.get('prevFile');
    const currFile = sess.files.get('currFile');
    if (!prevFile || !currFile) {
      res.status(400).json({ error: 'Both Last Week and Current Week files are required.' });
      return;
    }

    const masterFile = sess.files.get('masterFile');
    const toolFile = sess.files.get('toolMappingFile');
    const sourcingFile = sess.files.get('sourcingFile');

    const extraMeta = Array.isArray(req.body?.extraMeta) ? req.body.extraMeta : [];
    const extraSpecs: ExtraLookupSpec[] = [];
    for (const m of extraMeta) {
      const f = sess.files.get(String(m.fileField || ''));
      if (f) {
        extraSpecs.push({
          priority: Number(m.priority) || 1,
          fileField: f.field,
          fileName: f.originalName,
          filePath: f.filePath,
          keyCol: String(m.keyCol || 'PartID').trim(),
          mode: m.mode === 'overwrite' ? 'overwrite' : 'fill_blanks',
        });
      }
    }

    const { job, outDir } = createJob();
    const defaultBase = `${path.parse(currFile.originalName).name}_Merged`;
    const outputBaseName = String(req.body?.outputBaseName || '').trim() || defaultBase;

    const config: PipelineConfig = {
      prevPath: prevFile.filePath,
      currPath: currFile.filePath,
      masterPath: masterFile?.filePath,
      toolMappingPath: toolFile?.filePath,
      toolMappingMode: req.body?.toolMode === 'overwrite' ? 'overwrite' : 'fill_blanks',
      sourcingPath: sourcingFile?.filePath,
      sourcingMode: req.body?.sourcingMode === 'fill_blanks' ? 'fill_blanks' : 'replace_all',
      outputBaseName,
      extraSpecs,
      rangeFrom: String(req.body?.rangeFrom || ''),
      rangeTo: String(req.body?.rangeTo || ''),
      legacyMonthsSpec: String(req.body?.legacyMonthsSpec || ''),
      exportSplits: req.body?.exportSplits !== false,
      splitMode: (req.body?.splitMode === 'sheets_in_workbook' ? 'sheets_in_workbook' : 'separate_files') as SplitMode,
      clientDate: String(req.body?.clientDate || ''),
    };

    res.json({ jobId: job.id });
    spawnPipelineWorker(job, 'merge', config, outDir);
  });

  // Start Export New Only Job
  app.post('/api/jobs/extract-new', (req, res) => {
    const sessionId = String(req.body?.sessionId || '');
    const sess = uploadSessions.get(sessionId);
    if (!sess) {
      res.status(400).json({ error: 'Upload session not found. Please re-select files and try again.' });
      return;
    }

    const prevFile = sess.files.get('prevFile');
    const currFile = sess.files.get('currFile');
    if (!prevFile || !currFile) {
      res.status(400).json({ error: 'Both Last Week and Current Week files are required.' });
      return;
    }

    const { job, outDir } = createJob();
    const defaultBase = `${path.parse(currFile.originalName).name}_New_Only`;
    const outputBaseName = String(req.body?.outputBaseName || '').trim() || defaultBase;
    const fmt = req.body?.outputFormat === 'csv' ? 'csv' : req.body?.outputFormat === 'txt' ? 'txt' : 'xlsx';

    const config: ExtractNewConfig = {
      prevPath: prevFile.filePath,
      currPath: currFile.filePath,
      outputBaseName,
      outputFormat: fmt,
    };

    res.json({ jobId: job.id });
    spawnPipelineWorker(job, 'extract_new', config, outDir);
  });

  const checkDesktopSecret = (req: express.Request, res: express.Response): boolean => {
    if (process.env.DESKTOP_MODE !== '1' || !process.env.DESKTOP_SECRET) {
      res.status(403).json({ error: 'Local disk paths are only enabled in Desktop mode.' });
      return false;
    }
    if (req.headers['x-desktop-token'] !== process.env.DESKTOP_SECRET) {
      res.status(403).json({ error: 'Invalid desktop token.' });
      return false;
    }
    return true;
  };

  // Desktop zero-upload Merge directly from local file paths
  app.post('/api/jobs/merge-local', (req, res) => {
    if (!checkDesktopSecret(req, res)) return;
    const prevPath = String(req.body?.prevPath || '');
    const currPath = String(req.body?.currPath || '');
    if (!prevPath || !currPath || !fs.existsSync(prevPath) || !fs.existsSync(currPath)) {
      res.status(400).json({ error: 'Both Last Week and Current Week local file paths must exist.' });
      return;
    }
    const masterPath = req.body?.masterPath && fs.existsSync(String(req.body.masterPath)) ? String(req.body.masterPath) : undefined;
    const toolMappingPath = req.body?.toolMappingPath && fs.existsSync(String(req.body.toolMappingPath)) ? String(req.body.toolMappingPath) : undefined;
    const sourcingPath = req.body?.sourcingPath && fs.existsSync(String(req.body.sourcingPath)) ? String(req.body.sourcingPath) : undefined;

    const extraMeta = Array.isArray(req.body?.extraMeta) ? req.body.extraMeta : [];
    const extraSpecs: ExtraLookupSpec[] = [];
    for (const m of extraMeta) {
      const p = String(m.filePath || '');
      if (p && fs.existsSync(p)) {
        extraSpecs.push({
          priority: Number(m.priority) || 1,
          fileField: String(m.fileField || ''),
          fileName: path.basename(p),
          filePath: p,
          keyCol: String(m.keyCol || 'PartID').trim(),
          mode: m.mode === 'overwrite' ? 'overwrite' : 'fill_blanks',
        });
      }
    }

    const { job, outDir } = createJob();
    const customOutDir = String(req.body?.customOutDir || '').trim();
    const effectiveOutDir = customOutDir && fs.existsSync(customOutDir) ? customOutDir : outDir;
    const defaultBase = `${path.parse(currPath).name}_Merged`;
    const outputBaseName = String(req.body?.outputBaseName || '').trim() || defaultBase;

    const config: PipelineConfig = {
      prevPath,
      currPath,
      masterPath,
      toolMappingPath,
      toolMappingMode: req.body?.toolMode === 'overwrite' ? 'overwrite' : 'fill_blanks',
      sourcingPath,
      sourcingMode: req.body?.sourcingMode === 'fill_blanks' ? 'fill_blanks' : 'replace_all',
      outputBaseName,
      extraSpecs,
      rangeFrom: String(req.body?.rangeFrom || ''),
      rangeTo: String(req.body?.rangeTo || ''),
      legacyMonthsSpec: String(req.body?.legacyMonthsSpec || ''),
      exportSplits: req.body?.exportSplits !== false,
      splitMode: (req.body?.splitMode === 'sheets_in_workbook' ? 'sheets_in_workbook' : 'separate_files') as SplitMode,
      clientDate: String(req.body?.clientDate || ''),
    };

    res.json({ jobId: job.id, outDir: effectiveOutDir });
    spawnPipelineWorker(job, 'merge', config, effectiveOutDir);
  });

  // Desktop zero-upload Extract-New directly from local file paths
  app.post('/api/jobs/extract-new-local', (req, res) => {
    if (!checkDesktopSecret(req, res)) return;
    const prevPath = String(req.body?.prevPath || '');
    const currPath = String(req.body?.currPath || '');
    if (!prevPath || !currPath || !fs.existsSync(prevPath) || !fs.existsSync(currPath)) {
      res.status(400).json({ error: 'Both Last Week and Current Week local file paths must exist.' });
      return;
    }
    const { job, outDir } = createJob();
    const customOutDir = String(req.body?.customOutDir || '').trim();
    const effectiveOutDir = customOutDir && fs.existsSync(customOutDir) ? customOutDir : outDir;
    const defaultBase = `${path.parse(currPath).name}_New_Only`;
    const outputBaseName = String(req.body?.outputBaseName || '').trim() || defaultBase;
    const fmt = req.body?.outputFormat === 'csv' ? 'csv' : req.body?.outputFormat === 'txt' ? 'txt' : 'xlsx';

    const config: ExtractNewConfig = {
      prevPath,
      currPath,
      outputBaseName,
      outputFormat: fmt,
    };

    res.json({ jobId: job.id, outDir: effectiveOutDir });
    spawnPipelineWorker(job, 'extract_new', config, effectiveOutDir);
  });

  // Download packaged Windows Electron Desktop Kit (.zip)
  app.get('/api/desktop/kit.zip', (_req, res) => {
    const appRoot = fs.existsSync(path.join(__dirname, 'package.json'))
      ? __dirname
      : path.resolve(__dirname, '..');

    res.setHeader('Content-Type', 'application/zip');
    res.setHeader('Content-Disposition', 'attachment; filename="Not_Done_Weekly_Report_Analyzer_Desktop_Kit.zip"');

    const archive = new ZipArchive({ zlib: { level: 6 } });
    archive.on('error', (err) => {
      if (!res.headersSent) res.status(500).json({ error: err.message });
      else res.end();
    });
    archive.pipe(res);

    const includeFiles = [
      'package.json',
      'tsconfig.json',
      'vite.config.ts',
      'index.html',
      'metadata.json',
      'server.ts',
      'Run-Desktop.bat',
      'Build-Desktop-EXE.bat',
      '.env.example',
      '.npmrc',
    ];
    for (const f of includeFiles) {
      const full = path.join(appRoot, f);
      if (fs.existsSync(full)) archive.file(full, { name: f });
    }
    for (const dirName of ['src', 'server', 'electron', 'scripts', 'dist', 'dist-server', '.github']) {
      const fullDir = path.join(appRoot, dirName);
      if (fs.existsSync(fullDir)) archive.directory(fullDir, dirName);
    }
    archive.finalize();
  });

  // One-click Demo Pipeline Run
  app.post('/api/jobs/demo', (req, res) => {
    const { job, uploadDir, outDir } = createJob();
    res.json({ jobId: job.id });

    setImmediate(() => {
      try {
        emitJobEvent(job, { type: 'log', message: 'Generating synthetic weekly workbooks (2,400 current parts)...' });
        const demo = generateDemoWorkbooks(uploadDir);
        const config: PipelineConfig = {
          prevPath: demo.prevPath,
          currPath: demo.currPath,
          masterPath: demo.masterPath,
          toolMappingPath: demo.toolMappingPath,
          toolMappingMode: req.body?.toolMode === 'overwrite' ? 'overwrite' : 'fill_blanks',
          sourcingPath: demo.sourcingPath,
          sourcingMode: req.body?.sourcingMode === 'fill_blanks' ? 'fill_blanks' : 'replace_all',
          outputBaseName: 'Demo_Weekly_Report_Merged',
          extraSpecs: [],
          rangeFrom: String(req.body?.rangeFrom || ''),
          rangeTo: String(req.body?.rangeTo || ''),
          legacyMonthsSpec: '',
          exportSplits: req.body?.exportSplits !== false,
          splitMode: req.body?.splitMode === 'sheets_in_workbook' ? 'sheets_in_workbook' : 'separate_files',
          clientDate: String(req.body?.clientDate || ''),
        };
        spawnPipelineWorker(job, 'merge', config, outDir);
      } catch (err) {
        const msg = err instanceof Error ? err.message : String(err);
        job.status = 'error';
        job.error = msg;
        emitJobEvent(job, { type: 'log', message: `ERROR: ${msg}` });
        emitJobEvent(job, { type: 'error', message: msg });
      }
    });
  });

  // SSE stream with 5s keepalive heartbeats
  app.get('/api/jobs/:jobId/events', (req, res) => {
    const job = jobs.get(req.params.jobId);
    if (!job) {
      res.status(404).json({ error: 'Job not found' });
      return;
    }

    res.setHeader('Content-Type', 'text/event-stream');
    res.setHeader('Cache-Control', 'no-cache');
    res.setHeader('Connection', 'keep-alive');
    res.flushHeaders();

    const send = (ev: JobEvent) => {
      res.write(`data: ${JSON.stringify(ev)}\n\n`);
    };

    for (const msg of job.logs) send({ type: 'log', message: msg });
    send({ type: 'progress', progress: job.progress });

    if (job.status === 'done' && job.metrics) {
      send({ type: 'done', progress: 100, metrics: job.metrics });
      res.end();
      return;
    }
    if (job.status === 'error') {
      send({ type: 'error', message: job.error || 'Unknown error' });
      res.end();
      return;
    }

    const heartbeat = setInterval(() => {
      res.write(': keepalive\n\n');
    }, 5000);

    const listener = (ev: JobEvent) => {
      send(ev);
      if (ev.type === 'done' || ev.type === 'error') {
        cleanup();
        res.end();
      }
    };

    const cleanup = () => {
      clearInterval(heartbeat);
      job.emitter.off('event', listener);
    };

    job.emitter.on('event', listener);
    req.on('close', cleanup);
  });

  // Live recalculation of Monthly Summary from cached NDJSON
  app.post('/api/jobs/:jobId/recalc-monthly', async (req, res) => {
    const job = jobs.get(req.params.jobId);
    if (!job || !job.rowCachePath || !job.today || !fs.existsSync(job.rowCachePath)) {
      res.status(404).json({ error: 'Job row cache unavailable.' });
      return;
    }
    const rangeFrom = String(req.body?.rangeFrom || '');
    const rangeTo = String(req.body?.rangeTo || '');
    const legacySpec = String(req.body?.legacyMonthsSpec || '');
    const result = await recalcMonthlyFromCache(job.rowCachePath, job.today, legacySpec, rangeFrom, rangeTo);
    res.json(result);
  });

  // Paginated/searchable preview of merged rows
  app.get('/api/jobs/:jobId/rows', async (req, res) => {
    const job = jobs.get(req.params.jobId);
    if (!job) {
      res.status(404).json({ error: 'Job not found' });
      return;
    }

    const search = String(req.query.search || '').trim().toLowerCase();
    const flag = String(req.query.flag || 'ALL');
    const status = String(req.query.status || 'ALL');
    const offset = Math.max(0, Number(req.query.offset) || 0);
    const limit = Math.min(200, Math.max(10, Number(req.query.limit) || 50));

    if (!job.rowCachePath || !fs.existsSync(job.rowCachePath)) {
      const source = job.metrics?.previewRows ?? [];
      const filtered = source.filter((r) => {
        if (flag !== 'ALL' && r.flag.toLowerCase() !== flag.toLowerCase()) return false;
        if (status !== 'ALL' && r.status.toLowerCase() !== status.toLowerCase()) return false;
        if (search) {
          const hay = `${r.partId} ${r.zPart} ${r.zCompany} ${r.latestCompany} ${r.tool} ${r.side} ${r.finalStatusCurr}`.toLowerCase();
          if (!hay.includes(search)) return false;
        }
        return true;
      });
      res.json({ totalMatched: filtered.length, rows: filtered.slice(offset, offset + limit) });
      return;
    }

    const data = await readPreviewRowsFromCache(job.rowCachePath, { search, flag, status, offset, limit });
    res.json(data);
  });

  // Download generated artifact
  app.get('/api/jobs/:jobId/download/:artifactId', (req, res) => {
    const job = jobs.get(req.params.jobId);
    if (!job || !job.metrics) {
      res.status(404).json({ error: 'Job or metrics not found' });
      return;
    }
    const art = job.metrics.artifacts.find((a) => a.id === req.params.artifactId);
    if (!art || !fs.existsSync(art.filePath)) {
      res.status(404).json({ error: 'Artifact file not found' });
      return;
    }
    res.download(art.filePath, art.fileName);
  });

  // Vite middleware in dev, static serving in production
  if (process.env.NODE_ENV !== 'production') {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  } else {
    const envDist = process.env.APP_DIST_DIR ? path.resolve(process.env.APP_DIST_DIR) : '';
    const localDist = path.resolve(__dirname, 'dist');
    const parentDist = path.resolve(__dirname, '..', 'dist');
    const distDir = envDist && fs.existsSync(envDist)
      ? envDist
      : fs.existsSync(localDist)
        ? localDist
        : parentDist;
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  }

  const PORT = Number(process.env.PORT) || 3000;
  const HOST = process.env.HOST || '0.0.0.0';
  app.listen(PORT, HOST, () => {
    console.log(`Server listening on http://${HOST}:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start server:', err);
  process.exit(1);
});
