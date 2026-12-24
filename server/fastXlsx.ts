import fs from 'fs';
import zlib from 'zlib';
import { PassThrough } from 'stream';
import { once } from 'events';
import { ZipArchive } from 'archiver';
import type { MonthlySummaryRow, SummaryRow } from './types.ts';

const EXCEL_EPOCH_MS = Date.UTC(1899, 11, 30);
const MS_PER_DAY = 86400000;

export interface ZipEntryMeta {
  name: string;
  method: number;
  compressedSize: number;
  uncompressedSize: number;
  localHeaderOffset: number;
}

/**
 * Pure-Node ZIP Central Directory reader.
 * Supports stored (0), deflate (8), data descriptors (0x08074b50), and ZIP64 offsets/sizes.
 */
export function readZipCentralDirectory(filePath: string): { fd: number; entries: Map<string, ZipEntryMeta> } {
  const fd = fs.openSync(filePath, 'r');
  try {
    const stat = fs.fstatSync(fd);
    const fileSize = stat.size;
    const tailLen = Math.min(fileSize, 65560);
    const tailBuf = Buffer.allocUnsafe(tailLen);
    fs.readSync(fd, tailBuf, 0, tailLen, fileSize - tailLen);

    let eocdPos = -1;
    for (let i = tailLen - 22; i >= 0; i--) {
      if (
        tailBuf[i] === 0x50 &&
        tailBuf[i + 1] === 0x4b &&
        tailBuf[i + 2] === 0x05 &&
        tailBuf[i + 3] === 0x06
      ) {
        const cmtLen = tailBuf.readUInt16LE(i + 20);
        if (i + 22 + cmtLen <= tailLen) {
          eocdPos = i;
          break;
        }
      }
    }
    if (eocdPos < 0) throw new Error('ZIP End of Central Directory not found.');

    let cdSize = tailBuf.readUInt32LE(eocdPos + 12);
    let cdOffset = tailBuf.readUInt32LE(eocdPos + 16);
    let totalEntries = tailBuf.readUInt16LE(eocdPos + 10);

    // Check ZIP64 EOCD Locator (20 bytes right before EOCD)
    if ((cdOffset === 0xffffffff || cdSize === 0xffffffff || totalEntries === 0xffff) && eocdPos >= 20) {
      const locPos = eocdPos - 20;
      if (tailBuf.readUInt32LE(locPos) === 0x07064b50) {
        const z64Offset = Number(tailBuf.readBigUInt64LE(locPos + 8));
        const z64Buf = Buffer.allocUnsafe(56);
        fs.readSync(fd, z64Buf, 0, 56, z64Offset);
        if (z64Buf.readUInt32LE(0) === 0x06064b50) {
          totalEntries = Number(z64Buf.readBigUInt64LE(32));
          cdSize = Number(z64Buf.readBigUInt64LE(40));
          cdOffset = Number(z64Buf.readBigUInt64LE(48));
        }
      }
    }

    const cdBuf = Buffer.allocUnsafe(cdSize);
    let totalRead = 0;
    while (totalRead < cdSize) {
      const n = fs.readSync(fd, cdBuf, totalRead, cdSize - totalRead, cdOffset + totalRead);
      if (n <= 0) break;
      totalRead += n;
    }

    const entries = new Map<string, ZipEntryMeta>();
    let pos = 0;
    for (let e = 0; e < totalEntries && pos + 46 <= cdBuf.length; e++) {
      if (cdBuf.readUInt32LE(pos) !== 0x02014b50) break;
      const method = cdBuf.readUInt16LE(pos + 10);
      let compressedSize = cdBuf.readUInt32LE(pos + 20);
      let uncompressedSize = cdBuf.readUInt32LE(pos + 24);
      const fnLen = cdBuf.readUInt16LE(pos + 28);
      const exLen = cdBuf.readUInt16LE(pos + 30);
      const cmtLen = cdBuf.readUInt16LE(pos + 32);
      let localHeaderOffset = cdBuf.readUInt32LE(pos + 42);

      const name = cdBuf.toString('utf8', pos + 46, pos + 46 + fnLen);

      if (
        (compressedSize === 0xffffffff || uncompressedSize === 0xffffffff || localHeaderOffset === 0xffffffff) &&
        exLen > 0
      ) {
        let ep = pos + 46 + fnLen;
        const exEnd = Math.min(cdBuf.length, ep + exLen);
        while (ep + 4 <= exEnd) {
          const hid = cdBuf.readUInt16LE(ep);
          const hsz = cdBuf.readUInt16LE(ep + 2);
          if (hid === 0x0001) {
            let zp = ep + 4;
            if (uncompressedSize === 0xffffffff && zp + 8 <= ep + 4 + hsz) {
              uncompressedSize = Number(cdBuf.readBigUInt64LE(zp));
              zp += 8;
            }
            if (compressedSize === 0xffffffff && zp + 8 <= ep + 4 + hsz) {
              compressedSize = Number(cdBuf.readBigUInt64LE(zp));
              zp += 8;
            }
            if (localHeaderOffset === 0xffffffff && zp + 8 <= ep + 4 + hsz) {
              localHeaderOffset = Number(cdBuf.readBigUInt64LE(zp));
            }
            break;
          }
          ep += 4 + hsz;
        }
      }

      entries.set(name, { name, method, compressedSize, uncompressedSize, localHeaderOffset });
      pos += 46 + fnLen + exLen + cmtLen;
    }

    return { fd, entries };
  } catch (err) {
    try {
      fs.closeSync(fd);
    } catch {
      // ignore
    }
    throw err;
  }
}

function getZipEntryDataRange(fd: number, meta: ZipEntryMeta): { start: number; end: number } {
  const lh = Buffer.allocUnsafe(30);
  fs.readSync(fd, lh, 0, 30, meta.localHeaderOffset);
  if (lh.readUInt32LE(0) !== 0x04034b50) {
    throw new Error(`Corrupt local header for ${meta.name}`);
  }
  const fnLen = lh.readUInt16LE(26);
  const exLen = lh.readUInt16LE(28);
  const start = meta.localHeaderOffset + 30 + fnLen + exLen;
  return { start, end: start + meta.compressedSize - 1 };
}

function readZipEntryBuffer(filePath: string, fd: number, meta: ZipEntryMeta): Buffer {
  if (meta.compressedSize === 0) return Buffer.alloc(0);
  const { start } = getZipEntryDataRange(fd, meta);
  const compBuf = Buffer.allocUnsafe(meta.compressedSize);
  let total = 0;
  while (total < meta.compressedSize) {
    const n = fs.readSync(fd, compBuf, total, meta.compressedSize - total, start + total);
    if (n <= 0) break;
    total += n;
  }
  if (meta.method === 0) return compBuf;
  if (meta.method === 8) return zlib.inflateRawSync(compBuf);
  throw new Error(`Unsupported ZIP compression method ${meta.method} for ${meta.name}`);
}

function openZipEntryStream(filePath: string, fd: number, meta: ZipEntryMeta): NodeJS.ReadableStream {
  if (meta.compressedSize === 0) {
    const empty = new PassThrough();
    empty.end();
    return empty;
  }
  const { start, end } = getZipEntryDataRange(fd, meta);
  const raw = fs.createReadStream(filePath, { start, end, highWaterMark: 256 * 1024 });
  if (meta.method === 0) return raw;
  if (meta.method === 8) {
    const inf = zlib.createInflateRaw({ chunkSize: 256 * 1024 });
    raw.on('error', (e) => inf.destroy(e));
    return raw.pipe(inf);
  }
  raw.destroy();
  throw new Error(`Unsupported ZIP compression method ${meta.method} for ${meta.name}`);
}

function decodeXmlEntities(s: string): string {
  if (!s.includes('&')) return s;
  return s.replace(/&(#x?[0-9a-fA-F]+|amp|lt|gt|quot|apos);/g, (_m, code: string) => {
    switch (code) {
      case 'amp': return '&';
      case 'lt': return '<';
      case 'gt': return '>';
      case 'quot': return '"';
      case 'apos': return "'";
      default:
        if (code.startsWith('#x') || code.startsWith('#X')) {
          const cp = Number.parseInt(code.slice(2), 16);
          return Number.isFinite(cp) ? String.fromCodePoint(cp) : '';
        }
        if (code.startsWith('#')) {
          const cp = Number.parseInt(code.slice(1), 10);
          return Number.isFinite(cp) ? String.fromCodePoint(cp) : '';
        }
        return '';
    }
  });
}

function decodeExcelColLetters(ref: string, startIdx: number, endIdx: number): number {
  let col = 0;
  for (let i = startIdx; i < endIdx; i++) {
    const c = ref.charCodeAt(i);
    if (c >= 65 && c <= 90) {
      col = col * 26 + (c - 64);
    } else if (c >= 97 && c <= 122) {
      col = col * 26 + (c - 96);
    } else {
      break;
    }
  }
  return col - 1;
}

function extractAttr(tag: string, name: string): string | null {
  const dq = ` ${name}="`;
  let p = tag.indexOf(dq);
  if (p >= 0) {
    const s = p + dq.length;
    const e = tag.indexOf('"', s);
    return e > s ? tag.slice(s, e) : null;
  }
  const sq = ` ${name}='`;
  p = tag.indexOf(sq);
  if (p >= 0) {
    const s = p + sq.length;
    const e = tag.indexOf("'", s);
    return e > s ? tag.slice(s, e) : null;
  }
  return null;
}

function resolveWorkbookTargetEntry(
  entries: Map<string, ZipEntryMeta>,
  fd: number,
  filePath: string,
  sheetName?: string
): string {
  const findCi = (target: string): ZipEntryMeta | undefined => {
    const exact = entries.get(target);
    if (exact) return exact;
    const lc = target.toLowerCase();
    for (const [k, v] of entries.entries()) {
      if (k.toLowerCase() === lc) return v;
    }
    return undefined;
  };

  const wbEntry = findCi('xl/workbook.xml');
  const relsEntry = findCi('xl/_rels/workbook.xml.rels');

  if (wbEntry && relsEntry) {
    const wbXml = readZipEntryBuffer(filePath, fd, wbEntry).toString('utf8');
    const relsXml = readZipEntryBuffer(filePath, fd, relsEntry).toString('utf8');

    const relMap = new Map<string, string>();
    const relRe = /<Relationship\b([^>]+)>/gi;
    let rm: RegExpExecArray | null;
    while ((rm = relRe.exec(relsXml)) !== null) {
      const attrs = rm[1];
      const id = extractAttr(' ' + attrs, 'Id');
      const tgt = extractAttr(' ' + attrs, 'Target');
      if (id && tgt) {
        let norm = tgt.replace(/\\/g, '/').replace(/^\/+/, '');
        if (!norm.startsWith('xl/')) norm = `xl/${norm}`;
        relMap.set(id, norm);
      }
    }

    const sheets: Array<{ name: string; rId: string }> = [];
    const shRe = /<sheet\b([^>]+)>/gi;
    let sm: RegExpExecArray | null;
    while ((sm = shRe.exec(wbXml)) !== null) {
      const attrs = ' ' + sm[1];
      const name = decodeXmlEntities(extractAttr(attrs, 'name') || '');
      const rId = extractAttr(attrs, 'r:id') || extractAttr(attrs, 'id') || '';
      if (rId) sheets.push({ name, rId });
    }

    if (sheets.length > 0) {
      let chosen = sheets[0];
      if (sheetName) {
        const want = sheetName.trim().toLowerCase();
        const found = sheets.find((s) => s.name === sheetName) ?? sheets.find((s) => s.name.trim().toLowerCase() === want);
        if (found) chosen = found;
      }
      const targetPath = relMap.get(chosen.rId);
      if (targetPath && findCi(targetPath)) {
        return findCi(targetPath)!.name;
      }
    }
  }

  for (const k of entries.keys()) {
    if (/^xl\/worksheets\/sheet\d+\.xml$/i.test(k)) return k;
  }
  throw new Error('No worksheet XML found inside XLSX.');
}

async function parseSharedStringsStream(stream: NodeJS.ReadableStream): Promise<string[]> {
  const sst: string[] = [];
  let carry = '';
  const tTagRe = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g;
  const rPhRe = /<rPh\b[\s\S]*?<\/rPh>/g;

  for await (const chunk of stream) {
    const str = carry + (typeof chunk === 'string' ? chunk : (chunk as Buffer).toString('utf8'));
    let pos = 0;
    while (true) {
      const siStart = str.indexOf('<si', pos);
      if (siStart < 0) {
        carry = str.slice(Math.max(pos, str.length - 16));
        break;
      }
      const gt = str.indexOf('>', siStart);
      if (gt < 0) {
        carry = str.slice(siStart);
        break;
      }
      if (str.charCodeAt(gt - 1) === 47) {
        sst.push('');
        pos = gt + 1;
        continue;
      }
      const siEnd = str.indexOf('</si>', gt);
      if (siEnd < 0) {
        carry = str.slice(siStart);
        break;
      }

      let inner = str.slice(gt + 1, siEnd);
      if (inner.includes('<rPh')) {
        inner = inner.replace(rPhRe, '');
      }

      // Fast path for single <t>...</t> without attributes
      if (inner.startsWith('<t>') && inner.endsWith('</t>') && inner.indexOf('<t', 3) < 0) {
        sst.push(decodeXmlEntities(inner.slice(3, -4)));
      } else {
        tTagRe.lastIndex = 0;
        let combined = '';
        let tm: RegExpExecArray | null;
        while ((tm = tTagRe.exec(inner)) !== null) {
          combined += tm[1];
        }
        sst.push(decodeXmlEntities(combined));
      }
      pos = siEnd + 5;
    }
  }
  return sst;
}

function parseSharedStringsBin(buf: Buffer): string[] {
  const sst: string[] = [];
  let pos = 0;
  const len = buf.length;

  while (pos < len) {
    // Varint record type
    let recType = 0;
    let shift = 0;
    while (pos < len) {
      const b = buf[pos++];
      recType |= (b & 0x7f) << shift;
      if ((b & 0x80) === 0) break;
      shift += 7;
    }

    // Varint record length (4-byte max LEB128)
    let recLen = 0;
    shift = 0;
    while (pos < len) {
      const b = buf[pos++];
      recLen |= (b & 0x7f) << shift;
      if ((b & 0x80) === 0) break;
      shift += 7;
    }

    // 0x0013 = BrtSSTItem
    if (recType === 0x0013 && pos + 5 <= len) {
      const charCount = buf.readUInt32LE(pos + 1);
      const strStart = pos + 5;
      const byteLen = charCount * 2;
      if (strStart + byteLen <= pos + recLen && strStart + byteLen <= len) {
        sst.push(buf.toString('utf16le', strStart, strStart + byteLen));
      } else {
        sst.push('');
      }
    }
    pos += recLen;
  }
  return sst;
}

function decodeBiff12Rk(rk: number): number {
  let val: number;
  if ((rk & 0x02) !== 0) {
    // 30-bit signed integer
    val = rk >> 2;
  } else {
    // High 30 bits of 64-bit IEEE float
    const b = Buffer.allocUnsafe(8);
    b.writeUInt32LE(0, 0);
    b.writeInt32LE(rk & ~0x03, 4);
    val = b.readDoubleLE(0);
  }
  if ((rk & 0x01) !== 0) {
    val /= 100;
  }
  return val;
}

/**
 * High-speed streaming XLSX reader using pure-Node ZIP Central Directory + chunked XML scan.
 */
export async function streamXlsxFast(
  filePath: string,
  options: {
    sheetName?: string;
    label?: string;
    logCb?: (msg: string) => void;
    onHeader: (header: string[]) => void;
    onRow: (row: unknown[], rowIdx: number) => void;
  }
): Promise<number> {
  const { sheetName, label = '', logCb, onHeader, onRow } = options;
  const t0 = performance.now();
  const { fd, entries } = readZipCentralDirectory(filePath);

  try {
    const findCi = (target: string): ZipEntryMeta | undefined => {
      const exact = entries.get(target);
      if (exact) return exact;
      const lc = target.toLowerCase();
      for (const [k, v] of entries.entries()) {
        if (k.toLowerCase() === lc) return v;
      }
      return undefined;
    };

    const sstMeta = findCi('xl/sharedStrings.xml');
    let sst: string[] = [];
    if (sstMeta) {
      sst = await parseSharedStringsStream(openZipEntryStream(filePath, fd, sstMeta));
    }

    const sheetEntryName = resolveWorkbookTargetEntry(entries, fd, filePath, sheetName);
    const sheetMeta = entries.get(sheetEntryName)!;
    const sheetStream = openZipEntryStream(filePath, fd, sheetMeta);

    let carry = '';
    let rowCount = 0;
    let headerEmitted = false;
    let maxSeenCols = 0;
    const rowCells: unknown[] = [];

    for await (const chunk of sheetStream) {
      const str = carry + (typeof chunk === 'string' ? chunk : (chunk as Buffer).toString('utf8'));
      let pos = 0;

      while (true) {
        const rowStart = str.indexOf('<row', pos);
        if (rowStart < 0) {
          carry = str.slice(Math.max(pos, str.length - 16));
          break;
        }
        const rowTagEnd = str.indexOf('>', rowStart);
        if (rowTagEnd < 0) {
          carry = str.slice(rowStart);
          break;
        }
        // Self-closing <row .../>
        if (str.charCodeAt(rowTagEnd - 1) === 47) {
          pos = rowTagEnd + 1;
          continue;
        }
        const rowClose = str.indexOf('</row>', rowTagEnd);
        if (rowClose < 0) {
          carry = str.slice(rowStart);
          break;
        }

        const rowBody = str.slice(rowTagEnd + 1, rowClose);
        rowCells.length = 0;
        let lastCol = -1;
        let cPos = 0;

        while (cPos < rowBody.length) {
          const cStart = rowBody.indexOf('<c', cPos);
          if (cStart < 0) break;
          const nextCh = rowBody.charCodeAt(cStart + 2);
          if (nextCh !== 32 && nextCh !== 62 && nextCh !== 47) {
            cPos = cStart + 2;
            continue;
          }
          const cTagEnd = rowBody.indexOf('>', cStart);
          if (cTagEnd < 0) break;

          if (rowBody.charCodeAt(cTagEnd - 1) === 47) {
            // Self-closing empty <c r="..."/>
            cPos = cTagEnd + 1;
            continue;
          }

          const cClose = rowBody.indexOf('</c>', cTagEnd);
          if (cClose < 0) break;

          const cAttrs = rowBody.slice(cStart + 2, cTagEnd);
          let colIdx = lastCol + 1;
          const rPos = cAttrs.indexOf(' r="');
          if (rPos >= 0) {
            const rValStart = rPos + 4;
            const rValEnd = cAttrs.indexOf('"', rValStart);
            if (rValEnd > rValStart) {
              colIdx = decodeExcelColLetters(cAttrs, rValStart, rValEnd);
            }
          } else {
            const rAlt = extractAttr(cAttrs, 'r');
            if (rAlt) colIdx = decodeExcelColLetters(rAlt, 0, rAlt.length);
          }
          lastCol = colIdx;

          let cType = '';
          const tPos = cAttrs.indexOf(' t="');
          if (tPos >= 0) {
            const tValStart = tPos + 4;
            const tValEnd = cAttrs.indexOf('"', tValStart);
            if (tValEnd > tValStart) {
              cType = cAttrs.slice(tValStart, tValEnd);
            }
          } else {
            cType = extractAttr(cAttrs, 't') || '';
          }

          const cInner = rowBody.slice(cTagEnd + 1, cClose);
          let val: unknown = '';

          if (cType === 'inlineStr') {
            const tOpen = cInner.indexOf('<t');
            if (tOpen >= 0) {
              const tGt = cInner.indexOf('>', tOpen);
              const tClose = cInner.indexOf('</t>', tGt);
              if (tGt >= 0 && tClose > tGt) {
                val = decodeXmlEntities(cInner.slice(tGt + 1, tClose));
              }
            }
          } else {
            const vStart = cInner.indexOf('<v>');
            const vEnd = vStart >= 0 ? cInner.indexOf('</v>', vStart + 3) : -1;
            if (vStart >= 0 && vEnd > vStart + 3) {
              const rawV = cInner.slice(vStart + 3, vEnd);
              if (cType === 's') {
                const idx = Number(rawV);
                val = Number.isInteger(idx) && idx >= 0 && idx < sst.length ? sst[idx] : '';
              } else if (cType === 'str') {
                val = decodeXmlEntities(rawV);
              } else if (cType === 'b') {
                val = rawV === '1';
              } else if (cType === 'e') {
                val = '';
              } else {
                const num = Number(rawV);
                val = Number.isNaN(num) ? decodeXmlEntities(rawV) : num;
              }
            }
          }

          while (rowCells.length <= colIdx) rowCells.push('');
          rowCells[colIdx] = val;
          cPos = cClose + 4;
        }

        if (rowCells.length > maxSeenCols) maxSeenCols = rowCells.length;

        if (!headerEmitted) {
          headerEmitted = true;
          onHeader(rowCells.map((h) => (h !== null && h !== undefined ? String(h).trim() : '')));
        } else {
          const outArr = rowCells.slice();
          onRow(outArr, rowCount);
          if (logCb && rowCount % 50000 === 0) {
            logCb(`${label}: Streamed ${rowCount.toLocaleString()} rows (${((performance.now() - t0) / 1000).toFixed(1)}s)...`);
          }
        }
        rowCount++;
        pos = rowClose + 6;
      }
    }

    if (logCb) {
      logCb(`${label}: Loaded ${rowCount.toLocaleString()} rows in ${((performance.now() - t0) / 1000).toFixed(2)}s (fast-stream).`);
    }
    return rowCount;
  } finally {
    fs.closeSync(fd);
  }
}

/**
 * High-speed streaming XLSB (BIFF12) reader with zero intermediate SheetJS cell objects.
 */
export async function streamXlsbFast(
  filePath: string,
  options: {
    sheetName?: string;
    label?: string;
    logCb?: (msg: string) => void;
    onHeader: (header: string[]) => void;
    onRow: (row: unknown[], rowIdx: number) => void;
  }
): Promise<number> {
  const { sheetName, label = '', logCb, onHeader, onRow } = options;
  const t0 = performance.now();
  const { fd, entries } = readZipCentralDirectory(filePath);

  try {
    const findCi = (target: string): ZipEntryMeta | undefined => {
      const exact = entries.get(target);
      if (exact) return exact;
      const lc = target.toLowerCase();
      for (const [k, v] of entries.entries()) {
        if (k.toLowerCase() === lc) return v;
      }
      return undefined;
    };

    const sstMeta = findCi('xl/sharedStrings.bin');
    let sst: string[] = [];
    if (sstMeta) {
      const sstBuf = readZipEntryBuffer(filePath, fd, sstMeta);
      sst = parseSharedStringsBin(sstBuf);
    }

    let sheetMeta: ZipEntryMeta | undefined;
    if (sheetName) {
      const want = sheetName.trim().toLowerCase();
      for (const [k, v] of entries.entries()) {
        if (k.toLowerCase().includes(want) && k.toLowerCase().endsWith('.bin')) {
          sheetMeta = v;
          break;
        }
      }
    }
    if (!sheetMeta) {
      sheetMeta = findCi('xl/worksheets/sheet1.bin');
    }
    if (!sheetMeta) {
      for (const [k, v] of entries.entries()) {
        if (/^xl\/worksheets\/sheet\d+\.bin$/i.test(k)) {
          sheetMeta = v;
          break;
        }
      }
    }
    if (!sheetMeta) throw new Error('No worksheet binary found in XLSB.');

    const sheetBuf = readZipEntryBuffer(filePath, fd, sheetMeta);
    let pos = 0;
    const len = sheetBuf.length;

    let inSheetData = false;
    let hasRow = false;
    let headerEmitted = false;
    let rowCount = 0;
    let lastCol = -1;
    const rowCells: unknown[] = [];

    const setCell = (col: number, val: unknown) => {
      while (rowCells.length <= col) rowCells.push('');
      rowCells[col] = val;
    };

    const flushRow = () => {
      if (!hasRow) return;
      if (!headerEmitted) {
        headerEmitted = true;
        onHeader(rowCells.map((h) => (h !== null && h !== undefined ? String(h).trim() : '')));
      } else {
        onRow(rowCells.slice(), rowCount);
        if (logCb && rowCount % 50000 === 0) {
          logCb(`${label}: Decoded ${rowCount.toLocaleString()} rows (${((performance.now() - t0) / 1000).toFixed(1)}s)...`);
        }
      }
      rowCount++;
      rowCells.length = 0;
      lastCol = -1;
    };

    while (pos < len) {
      let recType = 0;
      let shift = 0;
      while (pos < len) {
        const b = sheetBuf[pos++];
        recType |= (b & 0x7f) << shift;
        if ((b & 0x80) === 0) break;
        shift += 7;
      }

      let recLen = 0;
      shift = 0;
      while (pos < len) {
        const b = sheetBuf[pos++];
        recLen |= (b & 0x7f) << shift;
        if ((b & 0x80) === 0) break;
        shift += 7;
      }

      if (recType === 0x0091) {
        // BrtBeginSheetData
        inSheetData = true;
      } else if (recType === 0x0092) {
        // BrtEndSheetData
        flushRow();
        break;
      } else if (inSheetData) {
        switch (recType) {
          case 0x0000: // BrtRowHdr
            flushRow();
            hasRow = true;
            lastCol = -1;
            break;
          case 0x0001: // BrtCellBlank (explicit col)
          case 0x0003: // BrtCellError (explicit col)
          case 0x000b: // BrtFmlaError (explicit col)
            if (recLen >= 8) lastCol = sheetBuf.readUInt32LE(pos);
            break;
          case 0x0002: // BrtCellRk (explicit col)
            if (recLen >= 12) {
              lastCol = sheetBuf.readUInt32LE(pos);
              setCell(lastCol, decodeBiff12Rk(sheetBuf.readInt32LE(pos + 8)));
            }
            break;
          case 0x0004: // BrtCellBool (explicit col)
          case 0x000a: // BrtFmlaBool (explicit col)
            if (recLen >= 9) {
              lastCol = sheetBuf.readUInt32LE(pos);
              setCell(lastCol, sheetBuf[pos + 8] !== 0);
            }
            break;
          case 0x0005: // BrtCellReal (explicit col)
          case 0x0009: // BrtFmlaNum (explicit col)
            if (recLen >= 16) {
              lastCol = sheetBuf.readUInt32LE(pos);
              setCell(lastCol, sheetBuf.readDoubleLE(pos + 8));
            }
            break;
          case 0x0006: // BrtCellSt (explicit col)
          case 0x0008: // BrtFmlaString (explicit col)
            if (recLen >= 12) {
              lastCol = sheetBuf.readUInt32LE(pos);
              const cch = sheetBuf.readUInt32LE(pos + 8);
              const byteLen = cch * 2;
              setCell(lastCol, pos + 12 + byteLen <= pos + recLen ? sheetBuf.toString('utf16le', pos + 12, pos + 12 + byteLen) : '');
            }
            break;
          case 0x0007: // BrtCellIsst (explicit col)
            if (recLen >= 12) {
              lastCol = sheetBuf.readUInt32LE(pos);
              const isst = sheetBuf.readUInt32LE(pos + 8);
              setCell(lastCol, isst >= 0 && isst < sst.length ? sst[isst] : '');
            }
            break;
          case 0x000c: // Sequential BrtCellBlank
          case 0x000e: // Sequential BrtCellError
            lastCol++;
            break;
          case 0x000d: // Sequential BrtCellRk
            lastCol++;
            if (recLen >= 8) setCell(lastCol, decodeBiff12Rk(sheetBuf.readInt32LE(pos + 4)));
            break;
          case 0x000f: // Sequential BrtCellBool
            lastCol++;
            if (recLen >= 5) setCell(lastCol, sheetBuf[pos + 4] !== 0);
            break;
          case 0x0010: // Sequential BrtCellReal
            lastCol++;
            if (recLen >= 12) setCell(lastCol, sheetBuf.readDoubleLE(pos + 4));
            break;
          case 0x0011: // Sequential BrtCellSt
            lastCol++;
            if (recLen >= 8) {
              const cch = sheetBuf.readUInt32LE(pos + 4);
              const byteLen = cch * 2;
              setCell(lastCol, pos + 8 + byteLen <= pos + recLen ? sheetBuf.toString('utf16le', pos + 8, pos + 8 + byteLen) : '');
            }
            break;
          case 0x0012: // Sequential BrtCellIsst
            lastCol++;
            if (recLen >= 8) {
              const isst = sheetBuf.readUInt32LE(pos + 4);
              setCell(lastCol, isst >= 0 && isst < sst.length ? sst[isst] : '');
            }
            break;
          default:
            break;
        }
      }

      pos += recLen;
    }

    if (logCb) {
      logCb(`${label}: Loaded ${rowCount.toLocaleString()} rows in ${((performance.now() - t0) / 1000).toFixed(2)}s (fast-xlsb).`);
    }
    return rowCount;
  } finally {
    fs.closeSync(fd);
  }
}

// ---------- High-Speed Streaming OpenXML Writer ----------

function colIndexToLetters(idx: number): string {
  let n = idx + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

const COL_LETTERS_CACHE: string[] = Array.from({ length: 120 }, (_, i) => colIndexToLetters(i));

function escapeXml(s: string): string {
  let needs = false;
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    if (c === 38 || c === 60 || c === 62 || (c < 32 && c !== 9 && c !== 10 && c !== 13)) {
      needs = true;
      break;
    }
  }
  if (!needs) return s;

  let out = '';
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    if (c === 38) out += '&amp;';
    else if (c === 60) out += '&lt;';
    else if (c === 62) out += '&gt;';
    else if (c < 32 && c !== 9 && c !== 10 && c !== 13) continue; // strip invalid XML 1.0 chars
    else out += s[i];
  }
  return out;
}

function buildStylesXml(): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="2">
    <numFmt numFmtId="164" formatCode="yyyy-mm-dd"/>
    <numFmt numFmtId="165" formatCode="#,##0"/>
  </numFmts>
  <fonts count="3">
    <font><sz val="11"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF0F172A"/><name val="Calibri"/></font>
  </fonts>
  <fills count="5">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1E293B"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE2E8F0"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFF1F5F9"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFCBD5E1"/></left>
      <right style="thin"><color rgb="FFCBD5E1"/></right>
      <top style="thin"><color rgb="FFCBD5E1"/></top>
      <bottom style="thin"><color rgb="FFCBD5E1"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="8">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="2" fillId="3" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="left"/></xf>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0" applyNumberFormat="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right"/></xf>
    <xf numFmtId="0" fontId="2" fillId="4" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left"/></xf>
    <xf numFmtId="165" fontId="2" fillId="4" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="right"/></xf>
  </cellXfs>
</styleSheet>`;
}

function buildSummarySheetXml(summaryRows: SummaryRow[]): string {
  const parts: string[] = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
    '<cols>',
    '<col min="1" max="1" width="14" customWidth="1"/>',
    '<col min="2" max="2" width="16" customWidth="1"/>',
    '<col min="3" max="8" width="14" customWidth="1"/>',
    '</cols>',
    '<sheetData>',
    '<row r="1">',
    '<c r="C1" s="2" t="inlineStr"><is><t>Total</t></is></c><c r="D1" s="2"/><c r="E1" s="2"/>',
    '<c r="F1" s="2" t="inlineStr"><is><t>Pri</t></is></c><c r="G1" s="2"/><c r="H1" s="2"/>',
    '</row>',
    '<row r="2">',
  ];
  const sub = ['Date', 'SourceType', 'Grand Total', 'BACK', 'New', 'Grand Total', 'BACK', 'New'];
  for (let c = 0; c < sub.length; c++) {
    parts.push(`<c r="${COL_LETTERS_CACHE[c]}2" s="3" t="inlineStr"><is><t>${sub[c]}</t></is></c>`);
  }
  parts.push('</row>');

  for (let i = 0; i < summaryRows.length; i++) {
    const s = summaryRows[i];
    const rn = i + 3;
    const isGt = s.sourceType === 'Grand Total';
    const txtSt = isGt ? '6' : '4';
    const numSt = isGt ? '7' : '5';
    parts.push(`<row r="${rn}">`);
    parts.push(`<c r="A${rn}" s="${txtSt}" t="inlineStr"><is><t>${escapeXml(s.date)}</t></is></c>`);
    parts.push(`<c r="B${rn}" s="${txtSt}" t="inlineStr"><is><t>${escapeXml(s.sourceType)}</t></is></c>`);
    parts.push(`<c r="C${rn}" s="${numSt}"><v>${s.totalGrand}</v></c>`);
    parts.push(`<c r="D${rn}" s="${numSt}"><v>${s.totalBack}</v></c>`);
    parts.push(`<c r="E${rn}" s="${numSt}"><v>${s.totalNew}</v></c>`);
    parts.push(`<c r="F${rn}" s="${numSt}"><v>${s.priGrand}</v></c>`);
    parts.push(`<c r="G${rn}" s="${numSt}"><v>${s.priBack}</v></c>`);
    parts.push(`<c r="H${rn}" s="${numSt}"><v>${s.priNew}</v></c>`);
    parts.push('</row>');
  }

  parts.push('</sheetData>');
  parts.push('<mergeCells count="2"><mergeCell ref="C1:E1"/><mergeCell ref="F1:H1"/></mergeCells>');
  parts.push('</worksheet>');
  return parts.join('');
}

function buildMonthlySheetXml(monthlyRows: MonthlySummaryRow[]): string {
  const parts: string[] = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
    '<cols><col min="1" max="7" width="14" customWidth="1"/></cols>',
    '<sheetData>',
    '<row r="1">',
    '<c r="A1" s="2" t="inlineStr"><is><t>Date</t></is></c>',
    '<c r="B1" s="2" t="inlineStr"><is><t>Flag</t></is></c>',
    '<c r="C1" s="2" t="inlineStr"><is><t>Grand Total</t></is></c>',
    '<c r="D1" s="2" t="inlineStr"><is><t>Backlog</t></is></c><c r="E1" s="2"/>',
    '<c r="F1" s="2" t="inlineStr"><is><t>NewAdd</t></is></c><c r="G1" s="2"/>',
    '</row>',
    '<row r="2">',
  ];
  const sub = ['Date', 'Month', 'Total', 'LC Side', 'Sourcing Side', 'LC Side', 'Sourcing Side'];
  for (let c = 0; c < sub.length; c++) {
    parts.push(`<c r="${COL_LETTERS_CACHE[c]}2" s="3" t="inlineStr"><is><t>${sub[c]}</t></is></c>`);
  }
  parts.push('</row>');

  for (let i = 0; i < monthlyRows.length; i++) {
    const m = monthlyRows[i];
    const rn = i + 3;
    const isGt = m.month === 'Grand Total';
    const txtSt = isGt ? '6' : '4';
    const numSt = isGt ? '7' : '5';
    parts.push(`<row r="${rn}">`);
    parts.push(`<c r="A${rn}" s="${txtSt}" t="inlineStr"><is><t>${escapeXml(m.date)}</t></is></c>`);
    parts.push(`<c r="B${rn}" s="${txtSt}" t="inlineStr"><is><t>${escapeXml(m.month)}</t></is></c>`);
    parts.push(`<c r="C${rn}" s="${numSt}"><v>${m.total}</v></c>`);
    parts.push(m.backlogLc === 0 && !isGt ? `<c r="D${rn}" s="${numSt}"/>` : `<c r="D${rn}" s="${numSt}"><v>${m.backlogLc}</v></c>`);
    parts.push(m.backlogSrc === 0 && !isGt ? `<c r="E${rn}" s="${numSt}"/>` : `<c r="E${rn}" s="${numSt}"><v>${m.backlogSrc}</v></c>`);
    parts.push(m.newAddLc === 0 && !isGt ? `<c r="F${rn}" s="${numSt}"/>` : `<c r="F${rn}" s="${numSt}"><v>${m.newAddLc}</v></c>`);
    parts.push(m.newAddSrc === 0 && !isGt ? `<c r="G${rn}" s="${numSt}"/>` : `<c r="G${rn}" s="${numSt}"><v>${m.newAddSrc}</v></c>`);
    parts.push('</row>');
  }

  parts.push('</sheetData>');
  parts.push('<mergeCells count="2"><mergeCell ref="D1:E1"/><mergeCell ref="F1:G1"/></mergeCells>');
  parts.push('</worksheet>');
  return parts.join('');
}

async function streamDataWorksheet(
  stream: PassThrough,
  header: string[],
  rows: unknown[][],
  isDateCol: Uint8Array,
  preserveFn: (val: unknown, isDate: boolean) => unknown,
  logCb?: (msg: string) => void,
  progCb?: (p: number) => void,
  progStart = 75,
  progEnd = 94
) {
  const ncols = header.length;
  const colLetters: string[] = new Array(ncols);
  for (let c = 0; c < ncols; c++) {
    colLetters[c] = c < COL_LETTERS_CACHE.length ? COL_LETTERS_CACHE[c] : colIndexToLetters(c);
  }

  const headerCells: string[] = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1">'];
  for (let c = 0; c < ncols; c++) {
    const h = header[c] ?? '';
    if (h !== '') {
      headerCells.push(`<c r="${colLetters[c]}1" t="inlineStr"><is><t>${escapeXml(String(h))}</t></is></c>`);
    }
  }
  headerCells.push('</row>');
  stream.write(headerCells.join(''));

  const total = rows.length;
  const t0 = performance.now();
  const bufChunks: string[] = [];
  let bufChars = 0;
  const progStep = 40000;

  for (let idx = 0; idx < total; idx++) {
    const r = rows[idx] ?? [];
    const rn = idx + 2;
    const rnStr = String(rn);
    const limit = Math.min(ncols, r.length);
    bufChunks.push(`<row r="${rnStr}">`);

    for (let c = 0; c < limit; c++) {
      const raw = r[c];
      if (raw === '' || raw === null || raw === undefined) continue;
      const isDt = isDateCol[c] === 1;
      const v = preserveFn(raw, isDt);
      if (v === '' || v === null || v === undefined) continue;

      const cellRef = colLetters[c] + rnStr;
      if (v instanceof Date) {
        const serial = (v.getTime() - EXCEL_EPOCH_MS) / MS_PER_DAY;
        bufChunks.push(`<c r="${cellRef}" s="1"><v>${serial}</v></c>`);
      } else if (typeof v === 'number') {
        bufChunks.push(isDt ? `<c r="${cellRef}" s="1"><v>${v}</v></c>` : `<c r="${cellRef}"><v>${v}</v></c>`);
      } else if (typeof v === 'boolean') {
        bufChunks.push(`<c r="${cellRef}" t="b"><v>${v ? 1 : 0}</v></c>`);
      } else {
        const strVal = String(v);
        const pres = strVal.length > 0 && (strVal.charCodeAt(0) === 32 || strVal.charCodeAt(strVal.length - 1) === 32)
          ? ' xml:space="preserve"'
          : '';
        bufChunks.push(`<c r="${cellRef}" t="inlineStr"><is><t${pres}>${escapeXml(strVal)}</t></is></c>`);
      }
    }
    bufChunks.push('</row>');
    bufChars += 256;

    if (bufChunks.length >= 2000 || bufChars >= 131072) {
      const payload = bufChunks.join('');
      bufChunks.length = 0;
      bufChars = 0;
      if (!stream.write(payload)) {
        await once(stream, 'drain');
      }
    }

    if ((idx + 1) % progStep === 0) {
      const elapsed = (performance.now() - t0) / 1000;
      const rate = elapsed > 0 ? Math.round((idx + 1) / elapsed) : 0;
      if (logCb) {
        logCb(`Writing XLSX: ${(idx + 1).toLocaleString()}/${total.toLocaleString()} (${rate.toLocaleString()} rows/s)`);
      }
      if (progCb && total > 0) {
        progCb(progStart + ((idx + 1) / total) * (progEnd - progStart));
      }
    }
  }

  if (bufChunks.length > 0) {
    if (!stream.write(bufChunks.join(''))) {
      await once(stream, 'drain');
    }
  }
  stream.end('</sheetData></worksheet>');
}

export interface FastWorkbookSheetSpec {
  name: string;
  header: string[];
  rows: unknown[][];
  dateColIndices: Set<number>;
}

/**
 * Streams one or more data sheets (+ optional Summary & Monthly_Summary) directly to an XLSX file
 * at ~30,000-60,000 rows/s (10x-15x faster than ExcelJS WorkbookWriter).
 */
export async function writeFastXlsxAtomic(options: {
  outPath: string;
  sheets: FastWorkbookSheetSpec[];
  preserveFn: (val: unknown, isDate: boolean) => unknown;
  summaryRows?: SummaryRow[];
  monthlySummaryRows?: MonthlySummaryRow[];
  logCb?: (msg: string) => void;
  progCb?: (p: number) => void;
  progStart?: number;
  progEnd?: number;
}) {
  const {
    outPath,
    sheets,
    preserveFn,
    summaryRows,
    monthlySummaryRows,
    logCb,
    progCb,
    progStart = 75,
    progEnd = 94,
  } = options;

  const t0 = performance.now();
  const tmpPath = `${outPath}.tmp.xlsx`;
  const out = fs.createWriteStream(tmpPath, { highWaterMark: 512 * 1024 });
  const archive = new ZipArchive({ zlib: { level: 1 } });

  const donePromise = new Promise<void>((resolve, reject) => {
    out.on('close', resolve);
    out.on('error', reject);
    archive.on('error', reject);
  });

  archive.pipe(out);

  const sheetEntries: Array<{ name: string; file: string; rId: string }> = [];
  for (let i = 0; i < sheets.length; i++) {
    sheetEntries.push({
      name: sheets[i].name,
      file: `xl/worksheets/sheet${i + 1}.xml`,
      rId: `rId${i + 2}`,
    });
  }
  if (summaryRows && summaryRows.length > 0) {
    const idx = sheetEntries.length + 1;
    sheetEntries.push({ name: 'Summary', file: `xl/worksheets/sheet${idx}.xml`, rId: `rId${idx + 1}` });
  }
  if (monthlySummaryRows && monthlySummaryRows.length > 0) {
    const idx = sheetEntries.length + 1;
    sheetEntries.push({ name: 'Monthly_Summary', file: `xl/worksheets/sheet${idx}.xml`, rId: `rId${idx + 1}` });
  }

  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  ${sheetEntries.map((s) => `<Override PartName="/${s.file}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('\n  ')}
</Types>`;

  const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;

  const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    ${sheetEntries.map((s, idx) => `<sheet name="${escapeXml(s.name)}" sheetId="${idx + 1}" r:id="${s.rId}"/>`).join('\n    ')}
  </sheets>
</workbook>`;

  const wbRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  ${sheetEntries.map((s) => `<Relationship Id="${s.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="${s.file.replace(/^xl\//, '')}"/>`).join('\n  ')}
</Relationships>`;

  archive.append(contentTypes, { name: '[Content_Types].xml' });
  archive.append(rootRels, { name: '_rels/.rels' });
  archive.append(workbookXml, { name: 'xl/workbook.xml' });
  archive.append(wbRels, { name: 'xl/_rels/workbook.xml.rels' });
  archive.append(buildStylesXml(), { name: 'xl/styles.xml' });

  let totalRowsAll = 0;
  for (let i = 0; i < sheets.length; i++) {
    const spec = sheets[i];
    totalRowsAll += spec.rows.length;
    const isDateCol = new Uint8Array(spec.header.length);
    for (const dIdx of spec.dateColIndices) {
      if (dIdx >= 0 && dIdx < isDateCol.length) isDateCol[dIdx] = 1;
    }

    const pt = new PassThrough({ highWaterMark: 512 * 1024 });
    archive.append(pt, { name: `xl/worksheets/sheet${i + 1}.xml` });
    await streamDataWorksheet(pt, spec.header, spec.rows, isDateCol, preserveFn, logCb, progCb, progStart, progEnd);
  }

  let nextIdx = sheets.length + 1;
  if (summaryRows && summaryRows.length > 0) {
    archive.append(buildSummarySheetXml(summaryRows), { name: `xl/worksheets/sheet${nextIdx++}.xml` });
    if (logCb) logCb("Added styled 'Summary' tab (Total & Pri by SourceType).");
  }
  if (monthlySummaryRows && monthlySummaryRows.length > 0) {
    archive.append(buildMonthlySheetXml(monthlySummaryRows), { name: `xl/worksheets/sheet${nextIdx++}.xml` });
    if (logCb) logCb("Added styled 'Monthly_Summary' tab (NotDone|Site by LastCheckDate Month).");
  }

  archive.finalize();
  await donePromise;
  fs.renameSync(tmpPath, outPath);

  if (logCb && sheets.length === 1) {
    logCb(`Saved XLSX (${totalRowsAll.toLocaleString()} rows) in ${((performance.now() - t0) / 1000).toFixed(2)}s.`);
  }
}
