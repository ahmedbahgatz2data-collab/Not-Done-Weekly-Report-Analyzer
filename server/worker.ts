import fs from 'fs';
import path from 'path';
import { parentPort, workerData } from 'worker_threads';
import {
  FLAG_IDX,
  LAST_CHECK_IDX,
  LATEST_COMP_IDX,
  MAPPING_COL_IDX,
  MODULE_COL_IDX,
  PART_ID_COL_IDX,
  PRI_COL_IDX,
  SIDE_COL_IDX,
  SOURCE_TYPE_IDX,
  STATUS_COL_IDX,
  TOOL_COL_IDX,
  ZCOMP_COL_IDX,
  ZLC_COL_IDX,
  FINAL_STATUS_1_IDX,
  FINAL_STATUS_2_IDX,
  normKey,
  parseDateValue,
  runExtractNew,
  runPipeline,
  type CellValue,
} from './pipeline.ts';
import type { ExtractNewConfig, PipelineConfig, PreviewRow } from './types.ts';

interface WorkerPayload {
  mode: 'merge' | 'extract_new';
  config: PipelineConfig | ExtractNewConfig;
  outDir: string;
}

function formatIsoDay(val: CellValue): string {
  const cd = parseDateValue(val);
  if (!cd) return String(val ?? '');
  return `${String(cd.y).padStart(4, '0')}-${String(cd.m).padStart(2, '0')}-${String(cd.d).padStart(2, '0')}`;
}

function toCompactPreview(r: CellValue[], rowIndex: number): PreviewRow {
  return {
    rowIndex,
    partId: normKey(r[PART_ID_COL_IDX]),
    zPart: String(r[0] ?? ''),
    zCompany: String(r[ZCOMP_COL_IDX] ?? ''),
    latestCompany: String(r[LATEST_COMP_IDX] ?? ''),
    flag: String(r[FLAG_IDX] ?? ''),
    status: String(r[STATUS_COL_IDX] ?? ''),
    tool: String(r[TOOL_COL_IDX] ?? ''),
    side: String(r[SIDE_COL_IDX] ?? ''),
    mapping: String(r[MAPPING_COL_IDX] ?? ''),
    moduleName: String(r[MODULE_COL_IDX] ?? ''),
    finalStatusPrev: String(r[FINAL_STATUS_1_IDX] ?? ''),
    finalStatusCurr: String(r[FINAL_STATUS_2_IDX] ?? ''),
    zlc: String(r[ZLC_COL_IDX] ?? ''),
    sourceType: String(r[SOURCE_TYPE_IDX] ?? ''),
    lastCheckDate: formatIsoDay(r[LAST_CHECK_IDX]),
    pri: String(r[PRI_COL_IDX] ?? ''),
  };
}

function writeRowCacheNdjson(cachePath: string, outRows: CellValue[][]): void {
  const fd = fs.openSync(cachePath, 'w');
  try {
    const chunk: string[] = [];
    for (let i = 0; i < outRows.length; i++) {
      chunk.push(JSON.stringify(toCompactPreview(outRows[i], i + 1)) + '\n');
      if (chunk.length >= 2000) {
        fs.writeSync(fd, chunk.join(''));
        chunk.length = 0;
      }
    }
    if (chunk.length > 0) fs.writeSync(fd, chunk.join(''));
  } finally {
    fs.closeSync(fd);
  }
}

async function main() {
  const port = parentPort;
  if (!port) throw new Error('Worker must run with parentPort');
  const payload = workerData as WorkerPayload;

  const logCb = (message: string) => {
    port.postMessage({ type: 'log', message });
  };
  const progCb = (progress: number) => {
    port.postMessage({ type: 'progress', progress: Math.round(progress) });
  };

  if (payload.mode === 'extract_new') {
    const metrics = await runExtractNew(payload.config as ExtractNewConfig, payload.outDir, logCb, progCb);
    port.postMessage({ type: 'done', metrics });
  } else {
    const res = await runPipeline(payload.config as PipelineConfig, payload.outDir, logCb, progCb);
    const cachePath = path.join(payload.outDir, '_rows_cache.ndjson');
    writeRowCacheNdjson(cachePath, res.outRows);
    port.postMessage({
      type: 'done',
      metrics: res.metrics,
      rowCachePath: cachePath,
      today: res.today,
    });
  }
}

main().catch((err) => {
  const message = err instanceof Error ? err.message : String(err);
  parentPort?.postMessage({ type: 'error', message });
  process.exit(1);
});
