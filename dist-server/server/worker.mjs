// server/worker.ts
import fs3 from "fs";
import path2 from "path";
import { parentPort, workerData } from "worker_threads";

// server/pipeline.ts
import fs2 from "fs";
import path from "path";
import readline from "readline";
import XLSX from "xlsx";
import { ZipArchive as ZipArchive2 } from "archiver";

// server/fastXlsx.ts
import fs from "fs";
import zlib from "zlib";
import { PassThrough } from "stream";
import { once } from "events";
import { ZipArchive } from "archiver";
var EXCEL_EPOCH_MS = Date.UTC(1899, 11, 30);
var MS_PER_DAY = 864e5;
function readZipCentralDirectory(filePath) {
  const fd = fs.openSync(filePath, "r");
  try {
    const stat = fs.fstatSync(fd);
    const fileSize = stat.size;
    const tailLen = Math.min(fileSize, 65560);
    const tailBuf = Buffer.allocUnsafe(tailLen);
    fs.readSync(fd, tailBuf, 0, tailLen, fileSize - tailLen);
    let eocdPos = -1;
    for (let i = tailLen - 22; i >= 0; i--) {
      if (tailBuf[i] === 80 && tailBuf[i + 1] === 75 && tailBuf[i + 2] === 5 && tailBuf[i + 3] === 6) {
        const cmtLen = tailBuf.readUInt16LE(i + 20);
        if (i + 22 + cmtLen <= tailLen) {
          eocdPos = i;
          break;
        }
      }
    }
    if (eocdPos < 0) throw new Error("ZIP End of Central Directory not found.");
    let cdSize = tailBuf.readUInt32LE(eocdPos + 12);
    let cdOffset = tailBuf.readUInt32LE(eocdPos + 16);
    let totalEntries = tailBuf.readUInt16LE(eocdPos + 10);
    if ((cdOffset === 4294967295 || cdSize === 4294967295 || totalEntries === 65535) && eocdPos >= 20) {
      const locPos = eocdPos - 20;
      if (tailBuf.readUInt32LE(locPos) === 117853008) {
        const z64Offset = Number(tailBuf.readBigUInt64LE(locPos + 8));
        const z64Buf = Buffer.allocUnsafe(56);
        fs.readSync(fd, z64Buf, 0, 56, z64Offset);
        if (z64Buf.readUInt32LE(0) === 101075792) {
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
    const entries = /* @__PURE__ */ new Map();
    let pos = 0;
    for (let e = 0; e < totalEntries && pos + 46 <= cdBuf.length; e++) {
      if (cdBuf.readUInt32LE(pos) !== 33639248) break;
      const method = cdBuf.readUInt16LE(pos + 10);
      let compressedSize = cdBuf.readUInt32LE(pos + 20);
      let uncompressedSize = cdBuf.readUInt32LE(pos + 24);
      const fnLen = cdBuf.readUInt16LE(pos + 28);
      const exLen = cdBuf.readUInt16LE(pos + 30);
      const cmtLen = cdBuf.readUInt16LE(pos + 32);
      let localHeaderOffset = cdBuf.readUInt32LE(pos + 42);
      const name = cdBuf.toString("utf8", pos + 46, pos + 46 + fnLen);
      if ((compressedSize === 4294967295 || uncompressedSize === 4294967295 || localHeaderOffset === 4294967295) && exLen > 0) {
        let ep = pos + 46 + fnLen;
        const exEnd = Math.min(cdBuf.length, ep + exLen);
        while (ep + 4 <= exEnd) {
          const hid = cdBuf.readUInt16LE(ep);
          const hsz = cdBuf.readUInt16LE(ep + 2);
          if (hid === 1) {
            let zp = ep + 4;
            if (uncompressedSize === 4294967295 && zp + 8 <= ep + 4 + hsz) {
              uncompressedSize = Number(cdBuf.readBigUInt64LE(zp));
              zp += 8;
            }
            if (compressedSize === 4294967295 && zp + 8 <= ep + 4 + hsz) {
              compressedSize = Number(cdBuf.readBigUInt64LE(zp));
              zp += 8;
            }
            if (localHeaderOffset === 4294967295 && zp + 8 <= ep + 4 + hsz) {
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
    }
    throw err;
  }
}
function getZipEntryDataRange(fd, meta) {
  const lh = Buffer.allocUnsafe(30);
  fs.readSync(fd, lh, 0, 30, meta.localHeaderOffset);
  if (lh.readUInt32LE(0) !== 67324752) {
    throw new Error(`Corrupt local header for ${meta.name}`);
  }
  const fnLen = lh.readUInt16LE(26);
  const exLen = lh.readUInt16LE(28);
  const start = meta.localHeaderOffset + 30 + fnLen + exLen;
  return { start, end: start + meta.compressedSize - 1 };
}
function readZipEntryBuffer(filePath, fd, meta) {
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
function openZipEntryStream(filePath, fd, meta) {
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
    raw.on("error", (e) => inf.destroy(e));
    return raw.pipe(inf);
  }
  raw.destroy();
  throw new Error(`Unsupported ZIP compression method ${meta.method} for ${meta.name}`);
}
function decodeXmlEntities(s) {
  if (!s.includes("&")) return s;
  return s.replace(/&(#x?[0-9a-fA-F]+|amp|lt|gt|quot|apos);/g, (_m, code) => {
    switch (code) {
      case "amp":
        return "&";
      case "lt":
        return "<";
      case "gt":
        return ">";
      case "quot":
        return '"';
      case "apos":
        return "'";
      default:
        if (code.startsWith("#x") || code.startsWith("#X")) {
          const cp = Number.parseInt(code.slice(2), 16);
          return Number.isFinite(cp) ? String.fromCodePoint(cp) : "";
        }
        if (code.startsWith("#")) {
          const cp = Number.parseInt(code.slice(1), 10);
          return Number.isFinite(cp) ? String.fromCodePoint(cp) : "";
        }
        return "";
    }
  });
}
function decodeExcelColLetters(ref, startIdx, endIdx) {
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
function extractAttr(tag, name) {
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
function resolveWorkbookTargetEntry(entries, fd, filePath, sheetName) {
  const findCi = (target) => {
    const exact = entries.get(target);
    if (exact) return exact;
    const lc = target.toLowerCase();
    for (const [k, v] of entries.entries()) {
      if (k.toLowerCase() === lc) return v;
    }
    return void 0;
  };
  const wbEntry = findCi("xl/workbook.xml");
  const relsEntry = findCi("xl/_rels/workbook.xml.rels");
  if (wbEntry && relsEntry) {
    const wbXml = readZipEntryBuffer(filePath, fd, wbEntry).toString("utf8");
    const relsXml = readZipEntryBuffer(filePath, fd, relsEntry).toString("utf8");
    const relMap = /* @__PURE__ */ new Map();
    const relRe = /<Relationship\b([^>]+)>/gi;
    let rm;
    while ((rm = relRe.exec(relsXml)) !== null) {
      const attrs = rm[1];
      const id = extractAttr(" " + attrs, "Id");
      const tgt = extractAttr(" " + attrs, "Target");
      if (id && tgt) {
        let norm = tgt.replace(/\\/g, "/").replace(/^\/+/, "");
        if (!norm.startsWith("xl/")) norm = `xl/${norm}`;
        relMap.set(id, norm);
      }
    }
    const sheets = [];
    const shRe = /<sheet\b([^>]+)>/gi;
    let sm;
    while ((sm = shRe.exec(wbXml)) !== null) {
      const attrs = " " + sm[1];
      const name = decodeXmlEntities(extractAttr(attrs, "name") || "");
      const rId = extractAttr(attrs, "r:id") || extractAttr(attrs, "id") || "";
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
        return findCi(targetPath).name;
      }
    }
  }
  for (const k of entries.keys()) {
    if (/^xl\/worksheets\/sheet\d+\.xml$/i.test(k)) return k;
  }
  throw new Error("No worksheet XML found inside XLSX.");
}
async function parseSharedStringsStream(stream) {
  const sst = [];
  let carry = "";
  const tTagRe = /<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g;
  const rPhRe = /<rPh\b[\s\S]*?<\/rPh>/g;
  for await (const chunk of stream) {
    const str = carry + (typeof chunk === "string" ? chunk : chunk.toString("utf8"));
    let pos = 0;
    while (true) {
      const siStart = str.indexOf("<si", pos);
      if (siStart < 0) {
        carry = str.slice(Math.max(pos, str.length - 16));
        break;
      }
      const gt = str.indexOf(">", siStart);
      if (gt < 0) {
        carry = str.slice(siStart);
        break;
      }
      if (str.charCodeAt(gt - 1) === 47) {
        sst.push("");
        pos = gt + 1;
        continue;
      }
      const siEnd = str.indexOf("</si>", gt);
      if (siEnd < 0) {
        carry = str.slice(siStart);
        break;
      }
      let inner = str.slice(gt + 1, siEnd);
      if (inner.includes("<rPh")) {
        inner = inner.replace(rPhRe, "");
      }
      if (inner.startsWith("<t>") && inner.endsWith("</t>") && inner.indexOf("<t", 3) < 0) {
        sst.push(decodeXmlEntities(inner.slice(3, -4)));
      } else {
        tTagRe.lastIndex = 0;
        let combined = "";
        let tm;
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
function parseSharedStringsBin(buf) {
  const sst = [];
  let pos = 0;
  const len = buf.length;
  while (pos < len) {
    let recType = 0;
    let shift = 0;
    while (pos < len) {
      const b = buf[pos++];
      recType |= (b & 127) << shift;
      if ((b & 128) === 0) break;
      shift += 7;
    }
    let recLen = 0;
    shift = 0;
    while (pos < len) {
      const b = buf[pos++];
      recLen |= (b & 127) << shift;
      if ((b & 128) === 0) break;
      shift += 7;
    }
    if (recType === 19 && pos + 5 <= len) {
      const charCount = buf.readUInt32LE(pos + 1);
      const strStart = pos + 5;
      const byteLen = charCount * 2;
      if (strStart + byteLen <= pos + recLen && strStart + byteLen <= len) {
        sst.push(buf.toString("utf16le", strStart, strStart + byteLen));
      } else {
        sst.push("");
      }
    }
    pos += recLen;
  }
  return sst;
}
function decodeBiff12Rk(rk) {
  let val;
  if ((rk & 2) !== 0) {
    val = rk >> 2;
  } else {
    const b = Buffer.allocUnsafe(8);
    b.writeUInt32LE(0, 0);
    b.writeInt32LE(rk & ~3, 4);
    val = b.readDoubleLE(0);
  }
  if ((rk & 1) !== 0) {
    val /= 100;
  }
  return val;
}
async function streamXlsxFast(filePath, options) {
  const { sheetName, label = "", logCb, onHeader, onRow } = options;
  const t0 = performance.now();
  const { fd, entries } = readZipCentralDirectory(filePath);
  try {
    const findCi = (target) => {
      const exact = entries.get(target);
      if (exact) return exact;
      const lc = target.toLowerCase();
      for (const [k, v] of entries.entries()) {
        if (k.toLowerCase() === lc) return v;
      }
      return void 0;
    };
    const sstMeta = findCi("xl/sharedStrings.xml");
    let sst = [];
    if (sstMeta) {
      sst = await parseSharedStringsStream(openZipEntryStream(filePath, fd, sstMeta));
    }
    const sheetEntryName = resolveWorkbookTargetEntry(entries, fd, filePath, sheetName);
    const sheetMeta = entries.get(sheetEntryName);
    const sheetStream = openZipEntryStream(filePath, fd, sheetMeta);
    let carry = "";
    let rowCount = 0;
    let headerEmitted = false;
    let maxSeenCols = 0;
    const rowCells = [];
    for await (const chunk of sheetStream) {
      const str = carry + (typeof chunk === "string" ? chunk : chunk.toString("utf8"));
      let pos = 0;
      while (true) {
        const rowStart = str.indexOf("<row", pos);
        if (rowStart < 0) {
          carry = str.slice(Math.max(pos, str.length - 16));
          break;
        }
        const rowTagEnd = str.indexOf(">", rowStart);
        if (rowTagEnd < 0) {
          carry = str.slice(rowStart);
          break;
        }
        if (str.charCodeAt(rowTagEnd - 1) === 47) {
          pos = rowTagEnd + 1;
          continue;
        }
        const rowClose = str.indexOf("</row>", rowTagEnd);
        if (rowClose < 0) {
          carry = str.slice(rowStart);
          break;
        }
        const rowBody = str.slice(rowTagEnd + 1, rowClose);
        rowCells.length = 0;
        let lastCol = -1;
        let cPos = 0;
        while (cPos < rowBody.length) {
          const cStart = rowBody.indexOf("<c", cPos);
          if (cStart < 0) break;
          const nextCh = rowBody.charCodeAt(cStart + 2);
          if (nextCh !== 32 && nextCh !== 62 && nextCh !== 47) {
            cPos = cStart + 2;
            continue;
          }
          const cTagEnd = rowBody.indexOf(">", cStart);
          if (cTagEnd < 0) break;
          if (rowBody.charCodeAt(cTagEnd - 1) === 47) {
            cPos = cTagEnd + 1;
            continue;
          }
          const cClose = rowBody.indexOf("</c>", cTagEnd);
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
            const rAlt = extractAttr(cAttrs, "r");
            if (rAlt) colIdx = decodeExcelColLetters(rAlt, 0, rAlt.length);
          }
          lastCol = colIdx;
          let cType = "";
          const tPos = cAttrs.indexOf(' t="');
          if (tPos >= 0) {
            const tValStart = tPos + 4;
            const tValEnd = cAttrs.indexOf('"', tValStart);
            if (tValEnd > tValStart) {
              cType = cAttrs.slice(tValStart, tValEnd);
            }
          } else {
            cType = extractAttr(cAttrs, "t") || "";
          }
          const cInner = rowBody.slice(cTagEnd + 1, cClose);
          let val = "";
          if (cType === "inlineStr") {
            const tOpen = cInner.indexOf("<t");
            if (tOpen >= 0) {
              const tGt = cInner.indexOf(">", tOpen);
              const tClose = cInner.indexOf("</t>", tGt);
              if (tGt >= 0 && tClose > tGt) {
                val = decodeXmlEntities(cInner.slice(tGt + 1, tClose));
              }
            }
          } else {
            const vStart = cInner.indexOf("<v>");
            const vEnd = vStart >= 0 ? cInner.indexOf("</v>", vStart + 3) : -1;
            if (vStart >= 0 && vEnd > vStart + 3) {
              const rawV = cInner.slice(vStart + 3, vEnd);
              if (cType === "s") {
                const idx = Number(rawV);
                val = Number.isInteger(idx) && idx >= 0 && idx < sst.length ? sst[idx] : "";
              } else if (cType === "str") {
                val = decodeXmlEntities(rawV);
              } else if (cType === "b") {
                val = rawV === "1";
              } else if (cType === "e") {
                val = "";
              } else {
                const num = Number(rawV);
                val = Number.isNaN(num) ? decodeXmlEntities(rawV) : num;
              }
            }
          }
          while (rowCells.length <= colIdx) rowCells.push("");
          rowCells[colIdx] = val;
          cPos = cClose + 4;
        }
        if (rowCells.length > maxSeenCols) maxSeenCols = rowCells.length;
        if (!headerEmitted) {
          headerEmitted = true;
          onHeader(rowCells.map((h) => h !== null && h !== void 0 ? String(h).trim() : ""));
        } else {
          const outArr = rowCells.slice();
          onRow(outArr, rowCount);
          if (logCb && rowCount % 5e4 === 0) {
            logCb(`${label}: Streamed ${rowCount.toLocaleString()} rows (${((performance.now() - t0) / 1e3).toFixed(1)}s)...`);
          }
        }
        rowCount++;
        pos = rowClose + 6;
      }
    }
    if (logCb) {
      logCb(`${label}: Loaded ${rowCount.toLocaleString()} rows in ${((performance.now() - t0) / 1e3).toFixed(2)}s (fast-stream).`);
    }
    return rowCount;
  } finally {
    fs.closeSync(fd);
  }
}
async function streamXlsbFast(filePath, options) {
  const { sheetName, label = "", logCb, onHeader, onRow } = options;
  const t0 = performance.now();
  const { fd, entries } = readZipCentralDirectory(filePath);
  try {
    const findCi = (target) => {
      const exact = entries.get(target);
      if (exact) return exact;
      const lc = target.toLowerCase();
      for (const [k, v] of entries.entries()) {
        if (k.toLowerCase() === lc) return v;
      }
      return void 0;
    };
    const sstMeta = findCi("xl/sharedStrings.bin");
    let sst = [];
    if (sstMeta) {
      const sstBuf = readZipEntryBuffer(filePath, fd, sstMeta);
      sst = parseSharedStringsBin(sstBuf);
    }
    let sheetMeta;
    if (sheetName) {
      const want = sheetName.trim().toLowerCase();
      for (const [k, v] of entries.entries()) {
        if (k.toLowerCase().includes(want) && k.toLowerCase().endsWith(".bin")) {
          sheetMeta = v;
          break;
        }
      }
    }
    if (!sheetMeta) {
      sheetMeta = findCi("xl/worksheets/sheet1.bin");
    }
    if (!sheetMeta) {
      for (const [k, v] of entries.entries()) {
        if (/^xl\/worksheets\/sheet\d+\.bin$/i.test(k)) {
          sheetMeta = v;
          break;
        }
      }
    }
    if (!sheetMeta) throw new Error("No worksheet binary found in XLSB.");
    const sheetBuf = readZipEntryBuffer(filePath, fd, sheetMeta);
    let pos = 0;
    const len = sheetBuf.length;
    let inSheetData = false;
    let hasRow = false;
    let headerEmitted = false;
    let rowCount = 0;
    let lastCol = -1;
    const rowCells = [];
    const setCell = (col, val) => {
      while (rowCells.length <= col) rowCells.push("");
      rowCells[col] = val;
    };
    const flushRow = () => {
      if (!hasRow) return;
      if (!headerEmitted) {
        headerEmitted = true;
        onHeader(rowCells.map((h) => h !== null && h !== void 0 ? String(h).trim() : ""));
      } else {
        onRow(rowCells.slice(), rowCount);
        if (logCb && rowCount % 5e4 === 0) {
          logCb(`${label}: Decoded ${rowCount.toLocaleString()} rows (${((performance.now() - t0) / 1e3).toFixed(1)}s)...`);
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
        recType |= (b & 127) << shift;
        if ((b & 128) === 0) break;
        shift += 7;
      }
      let recLen = 0;
      shift = 0;
      while (pos < len) {
        const b = sheetBuf[pos++];
        recLen |= (b & 127) << shift;
        if ((b & 128) === 0) break;
        shift += 7;
      }
      if (recType === 145) {
        inSheetData = true;
      } else if (recType === 146) {
        flushRow();
        break;
      } else if (inSheetData) {
        switch (recType) {
          case 0:
            flushRow();
            hasRow = true;
            lastCol = -1;
            break;
          case 1:
          // BrtCellBlank (explicit col)
          case 3:
          // BrtCellError (explicit col)
          case 11:
            if (recLen >= 8) lastCol = sheetBuf.readUInt32LE(pos);
            break;
          case 2:
            if (recLen >= 12) {
              lastCol = sheetBuf.readUInt32LE(pos);
              setCell(lastCol, decodeBiff12Rk(sheetBuf.readInt32LE(pos + 8)));
            }
            break;
          case 4:
          // BrtCellBool (explicit col)
          case 10:
            if (recLen >= 9) {
              lastCol = sheetBuf.readUInt32LE(pos);
              setCell(lastCol, sheetBuf[pos + 8] !== 0);
            }
            break;
          case 5:
          // BrtCellReal (explicit col)
          case 9:
            if (recLen >= 16) {
              lastCol = sheetBuf.readUInt32LE(pos);
              setCell(lastCol, sheetBuf.readDoubleLE(pos + 8));
            }
            break;
          case 6:
          // BrtCellSt (explicit col)
          case 8:
            if (recLen >= 12) {
              lastCol = sheetBuf.readUInt32LE(pos);
              const cch = sheetBuf.readUInt32LE(pos + 8);
              const byteLen = cch * 2;
              setCell(lastCol, pos + 12 + byteLen <= pos + recLen ? sheetBuf.toString("utf16le", pos + 12, pos + 12 + byteLen) : "");
            }
            break;
          case 7:
            if (recLen >= 12) {
              lastCol = sheetBuf.readUInt32LE(pos);
              const isst = sheetBuf.readUInt32LE(pos + 8);
              setCell(lastCol, isst >= 0 && isst < sst.length ? sst[isst] : "");
            }
            break;
          case 12:
          // Sequential BrtCellBlank
          case 14:
            lastCol++;
            break;
          case 13:
            lastCol++;
            if (recLen >= 8) setCell(lastCol, decodeBiff12Rk(sheetBuf.readInt32LE(pos + 4)));
            break;
          case 15:
            lastCol++;
            if (recLen >= 5) setCell(lastCol, sheetBuf[pos + 4] !== 0);
            break;
          case 16:
            lastCol++;
            if (recLen >= 12) setCell(lastCol, sheetBuf.readDoubleLE(pos + 4));
            break;
          case 17:
            lastCol++;
            if (recLen >= 8) {
              const cch = sheetBuf.readUInt32LE(pos + 4);
              const byteLen = cch * 2;
              setCell(lastCol, pos + 8 + byteLen <= pos + recLen ? sheetBuf.toString("utf16le", pos + 8, pos + 8 + byteLen) : "");
            }
            break;
          case 18:
            lastCol++;
            if (recLen >= 8) {
              const isst = sheetBuf.readUInt32LE(pos + 4);
              setCell(lastCol, isst >= 0 && isst < sst.length ? sst[isst] : "");
            }
            break;
          default:
            break;
        }
      }
      pos += recLen;
    }
    if (logCb) {
      logCb(`${label}: Loaded ${rowCount.toLocaleString()} rows in ${((performance.now() - t0) / 1e3).toFixed(2)}s (fast-xlsb).`);
    }
    return rowCount;
  } finally {
    fs.closeSync(fd);
  }
}
function colIndexToLetters(idx) {
  let n = idx + 1;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}
var COL_LETTERS_CACHE = Array.from({ length: 120 }, (_, i) => colIndexToLetters(i));
function escapeXml(s) {
  let needs = false;
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    if (c === 38 || c === 60 || c === 62 || c < 32 && c !== 9 && c !== 10 && c !== 13) {
      needs = true;
      break;
    }
  }
  if (!needs) return s;
  let out = "";
  for (let i = 0; i < s.length; i++) {
    const c = s.charCodeAt(i);
    if (c === 38) out += "&amp;";
    else if (c === 60) out += "&lt;";
    else if (c === 62) out += "&gt;";
    else if (c < 32 && c !== 9 && c !== 10 && c !== 13) continue;
    else out += s[i];
  }
  return out;
}
function buildStylesXml() {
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
function buildSummarySheetXml(summaryRows) {
  const parts = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
    "<cols>",
    '<col min="1" max="1" width="14" customWidth="1"/>',
    '<col min="2" max="2" width="16" customWidth="1"/>',
    '<col min="3" max="8" width="14" customWidth="1"/>',
    "</cols>",
    "<sheetData>",
    '<row r="1">',
    '<c r="C1" s="2" t="inlineStr"><is><t>Total</t></is></c><c r="D1" s="2"/><c r="E1" s="2"/>',
    '<c r="F1" s="2" t="inlineStr"><is><t>Pri</t></is></c><c r="G1" s="2"/><c r="H1" s="2"/>',
    "</row>",
    '<row r="2">'
  ];
  const sub = ["Date", "SourceType", "Grand Total", "BACK", "New", "Grand Total", "BACK", "New"];
  for (let c = 0; c < sub.length; c++) {
    parts.push(`<c r="${COL_LETTERS_CACHE[c]}2" s="3" t="inlineStr"><is><t>${sub[c]}</t></is></c>`);
  }
  parts.push("</row>");
  for (let i = 0; i < summaryRows.length; i++) {
    const s = summaryRows[i];
    const rn = i + 3;
    const isGt = s.sourceType === "Grand Total";
    const txtSt = isGt ? "6" : "4";
    const numSt = isGt ? "7" : "5";
    parts.push(`<row r="${rn}">`);
    parts.push(`<c r="A${rn}" s="${txtSt}" t="inlineStr"><is><t>${escapeXml(s.date)}</t></is></c>`);
    parts.push(`<c r="B${rn}" s="${txtSt}" t="inlineStr"><is><t>${escapeXml(s.sourceType)}</t></is></c>`);
    parts.push(`<c r="C${rn}" s="${numSt}"><v>${s.totalGrand}</v></c>`);
    parts.push(`<c r="D${rn}" s="${numSt}"><v>${s.totalBack}</v></c>`);
    parts.push(`<c r="E${rn}" s="${numSt}"><v>${s.totalNew}</v></c>`);
    parts.push(`<c r="F${rn}" s="${numSt}"><v>${s.priGrand}</v></c>`);
    parts.push(`<c r="G${rn}" s="${numSt}"><v>${s.priBack}</v></c>`);
    parts.push(`<c r="H${rn}" s="${numSt}"><v>${s.priNew}</v></c>`);
    parts.push("</row>");
  }
  parts.push("</sheetData>");
  parts.push('<mergeCells count="2"><mergeCell ref="C1:E1"/><mergeCell ref="F1:H1"/></mergeCells>');
  parts.push("</worksheet>");
  return parts.join("");
}
function buildMonthlySheetXml(monthlyRows) {
  const parts = [
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">',
    '<cols><col min="1" max="7" width="14" customWidth="1"/></cols>',
    "<sheetData>",
    '<row r="1">',
    '<c r="A1" s="2" t="inlineStr"><is><t>Date</t></is></c>',
    '<c r="B1" s="2" t="inlineStr"><is><t>Flag</t></is></c>',
    '<c r="C1" s="2" t="inlineStr"><is><t>Grand Total</t></is></c>',
    '<c r="D1" s="2" t="inlineStr"><is><t>Backlog</t></is></c><c r="E1" s="2"/>',
    '<c r="F1" s="2" t="inlineStr"><is><t>NewAdd</t></is></c><c r="G1" s="2"/>',
    "</row>",
    '<row r="2">'
  ];
  const sub = ["Date", "Month", "Total", "LC Side", "Sourcing Side", "LC Side", "Sourcing Side"];
  for (let c = 0; c < sub.length; c++) {
    parts.push(`<c r="${COL_LETTERS_CACHE[c]}2" s="3" t="inlineStr"><is><t>${sub[c]}</t></is></c>`);
  }
  parts.push("</row>");
  for (let i = 0; i < monthlyRows.length; i++) {
    const m = monthlyRows[i];
    const rn = i + 3;
    const isGt = m.month === "Grand Total";
    const txtSt = isGt ? "6" : "4";
    const numSt = isGt ? "7" : "5";
    parts.push(`<row r="${rn}">`);
    parts.push(`<c r="A${rn}" s="${txtSt}" t="inlineStr"><is><t>${escapeXml(m.date)}</t></is></c>`);
    parts.push(`<c r="B${rn}" s="${txtSt}" t="inlineStr"><is><t>${escapeXml(m.month)}</t></is></c>`);
    parts.push(`<c r="C${rn}" s="${numSt}"><v>${m.total}</v></c>`);
    parts.push(m.backlogLc === 0 && !isGt ? `<c r="D${rn}" s="${numSt}"/>` : `<c r="D${rn}" s="${numSt}"><v>${m.backlogLc}</v></c>`);
    parts.push(m.backlogSrc === 0 && !isGt ? `<c r="E${rn}" s="${numSt}"/>` : `<c r="E${rn}" s="${numSt}"><v>${m.backlogSrc}</v></c>`);
    parts.push(m.newAddLc === 0 && !isGt ? `<c r="F${rn}" s="${numSt}"/>` : `<c r="F${rn}" s="${numSt}"><v>${m.newAddLc}</v></c>`);
    parts.push(m.newAddSrc === 0 && !isGt ? `<c r="G${rn}" s="${numSt}"/>` : `<c r="G${rn}" s="${numSt}"><v>${m.newAddSrc}</v></c>`);
    parts.push("</row>");
  }
  parts.push("</sheetData>");
  parts.push('<mergeCells count="2"><mergeCell ref="D1:E1"/><mergeCell ref="F1:G1"/></mergeCells>');
  parts.push("</worksheet>");
  return parts.join("");
}
async function streamDataWorksheet(stream, header, rows, isDateCol, preserveFn, logCb, progCb, progStart = 75, progEnd = 94) {
  const ncols = header.length;
  const colLetters = new Array(ncols);
  for (let c = 0; c < ncols; c++) {
    colLetters[c] = c < COL_LETTERS_CACHE.length ? COL_LETTERS_CACHE[c] : colIndexToLetters(c);
  }
  const headerCells = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1">'];
  for (let c = 0; c < ncols; c++) {
    const h = header[c] ?? "";
    if (h !== "") {
      headerCells.push(`<c r="${colLetters[c]}1" t="inlineStr"><is><t>${escapeXml(String(h))}</t></is></c>`);
    }
  }
  headerCells.push("</row>");
  stream.write(headerCells.join(""));
  const total = rows.length;
  const t0 = performance.now();
  const bufChunks = [];
  let bufChars = 0;
  const progStep = 4e4;
  for (let idx = 0; idx < total; idx++) {
    const r = rows[idx] ?? [];
    const rn = idx + 2;
    const rnStr = String(rn);
    const limit = Math.min(ncols, r.length);
    bufChunks.push(`<row r="${rnStr}">`);
    for (let c = 0; c < limit; c++) {
      const raw = r[c];
      if (raw === "" || raw === null || raw === void 0) continue;
      const isDt = isDateCol[c] === 1;
      const v = preserveFn(raw, isDt);
      if (v === "" || v === null || v === void 0) continue;
      const cellRef = colLetters[c] + rnStr;
      if (v instanceof Date) {
        const serial = (v.getTime() - EXCEL_EPOCH_MS) / MS_PER_DAY;
        bufChunks.push(`<c r="${cellRef}" s="1"><v>${serial}</v></c>`);
      } else if (typeof v === "number") {
        bufChunks.push(isDt ? `<c r="${cellRef}" s="1"><v>${v}</v></c>` : `<c r="${cellRef}"><v>${v}</v></c>`);
      } else if (typeof v === "boolean") {
        bufChunks.push(`<c r="${cellRef}" t="b"><v>${v ? 1 : 0}</v></c>`);
      } else {
        const strVal = String(v);
        const pres = strVal.length > 0 && (strVal.charCodeAt(0) === 32 || strVal.charCodeAt(strVal.length - 1) === 32) ? ' xml:space="preserve"' : "";
        bufChunks.push(`<c r="${cellRef}" t="inlineStr"><is><t${pres}>${escapeXml(strVal)}</t></is></c>`);
      }
    }
    bufChunks.push("</row>");
    bufChars += 256;
    if (bufChunks.length >= 2e3 || bufChars >= 131072) {
      const payload = bufChunks.join("");
      bufChunks.length = 0;
      bufChars = 0;
      if (!stream.write(payload)) {
        await once(stream, "drain");
      }
    }
    if ((idx + 1) % progStep === 0) {
      const elapsed = (performance.now() - t0) / 1e3;
      const rate = elapsed > 0 ? Math.round((idx + 1) / elapsed) : 0;
      if (logCb) {
        logCb(`Writing XLSX: ${(idx + 1).toLocaleString()}/${total.toLocaleString()} (${rate.toLocaleString()} rows/s)`);
      }
      if (progCb && total > 0) {
        progCb(progStart + (idx + 1) / total * (progEnd - progStart));
      }
    }
  }
  if (bufChunks.length > 0) {
    if (!stream.write(bufChunks.join(""))) {
      await once(stream, "drain");
    }
  }
  stream.end("</sheetData></worksheet>");
}
async function writeFastXlsxAtomic(options) {
  const {
    outPath,
    sheets,
    preserveFn,
    summaryRows,
    monthlySummaryRows,
    logCb,
    progCb,
    progStart = 75,
    progEnd = 94
  } = options;
  const t0 = performance.now();
  const tmpPath = `${outPath}.tmp.xlsx`;
  const out = fs.createWriteStream(tmpPath, { highWaterMark: 512 * 1024 });
  const archive = new ZipArchive({ zlib: { level: 1 } });
  const donePromise = new Promise((resolve, reject) => {
    out.on("close", resolve);
    out.on("error", reject);
    archive.on("error", reject);
  });
  archive.pipe(out);
  const sheetEntries = [];
  for (let i = 0; i < sheets.length; i++) {
    sheetEntries.push({
      name: sheets[i].name,
      file: `xl/worksheets/sheet${i + 1}.xml`,
      rId: `rId${i + 2}`
    });
  }
  if (summaryRows && summaryRows.length > 0) {
    const idx = sheetEntries.length + 1;
    sheetEntries.push({ name: "Summary", file: `xl/worksheets/sheet${idx}.xml`, rId: `rId${idx + 1}` });
  }
  if (monthlySummaryRows && monthlySummaryRows.length > 0) {
    const idx = sheetEntries.length + 1;
    sheetEntries.push({ name: "Monthly_Summary", file: `xl/worksheets/sheet${idx}.xml`, rId: `rId${idx + 1}` });
  }
  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
  ${sheetEntries.map((s) => `<Override PartName="/${s.file}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("\n  ")}
</Types>`;
  const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>`;
  const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets>
    ${sheetEntries.map((s, idx) => `<sheet name="${escapeXml(s.name)}" sheetId="${idx + 1}" r:id="${s.rId}"/>`).join("\n    ")}
  </sheets>
</workbook>`;
  const wbRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  ${sheetEntries.map((s) => `<Relationship Id="${s.rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="${s.file.replace(/^xl\//, "")}"/>`).join("\n  ")}
</Relationships>`;
  archive.append(contentTypes, { name: "[Content_Types].xml" });
  archive.append(rootRels, { name: "_rels/.rels" });
  archive.append(workbookXml, { name: "xl/workbook.xml" });
  archive.append(wbRels, { name: "xl/_rels/workbook.xml.rels" });
  archive.append(buildStylesXml(), { name: "xl/styles.xml" });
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
    logCb(`Saved XLSX (${totalRowsAll.toLocaleString()} rows) in ${((performance.now() - t0) / 1e3).toFixed(2)}s.`);
  }
}

// server/pipeline.ts
var BOOK6_TEMPLATE_HEADERS = [
  "Zpart",
  "ZSupplier",
  "Z Company Latest",
  "Product Line",
  "DataSheet",
  "PartID",
  "Lifecycle",
  "Pri",
  "&& ",
  "Flag",
  "rep",
  "XX",
  "XX",
  "LW-Status",
  "Status",
  "Tool",
  "Side",
  "Mapping",
  "Module Name",
  "Final Status",
  "Final Comment",
  "Final Status",
  "Comment",
  "URLs",
  "PartID",
  "ZPartNumber",
  "ZCompanyName",
  "LatestCompany",
  "CompanyLC",
  "ZLC",
  "LastTimeBuyDate",
  "LastShipDate",
  "EndOfSupportDate",
  "Obsolescence date",
  "LC-change-Date",
  "SourceType",
  "ZURLSource",
  "OnlineSource",
  "OnlineSource",
  "RevisionID",
  "ProccessingDate",
  "LastCheckDate",
  "Comment",
  "Reason",
  "FamilyBasePart",
  "OtherSource",
  "OfflineSource",
  "OtherRevisionID",
  "WebExtractorPart",
  "SourceName",
  "Distributer",
  "SourceTypeDetail",
  "MaskID",
  "LCCode",
  "LCCodeNew",
  "LastKnown-date",
  "Cs Status",
  "LcCustomer",
  "CSCount",
  "WorkedBy",
  "HistoryStatus",
  "Family-ZLC",
  "Mask LC",
  "CreatedBy",
  "CreatedDate",
  "ModifiedBy",
  "ModifiedDate",
  "FamilyName",
  "OnlineURL",
  "LocalURL",
  "ProductName",
  "Part Mask",
  "PartCategory",
  "PartStatus",
  "PartCreatedDate",
  "Common Signature",
  "Part Signature",
  "DatasheetOnline",
  "DatasheetLocal",
  "Status"
];
var TARGET_LEN = BOOK6_TEMPLATE_HEADERS.length;
var MASTER_START_IDX = 24;
var PART_ID_COL_IDX = 5;
var PRI_COL_IDX = 7;
var FLAG_IDX = 9;
var STATUS_COL_IDX = 14;
var TOOL_COL_IDX = 15;
var SIDE_COL_IDX = 16;
var MAPPING_COL_IDX = 17;
var MODULE_COL_IDX = 18;
var FINAL_STATUS_1_IDX = 19;
var FINAL_COMMENT_1_IDX = 20;
var FINAL_STATUS_2_IDX = 21;
var FINAL_COMMENT_2_IDX = 22;
var ZCOMP_COL_IDX = 26;
var LATEST_COMP_IDX = 27;
var ZLC_COL_IDX = 29;
var SOURCE_TYPE_IDX = 35;
var BOOK6_ONLINE_IDX_1 = 37;
var BOOK6_ONLINE_IDX_2 = 38;
var LAST_CHECK_IDX = 41;
var DATE_COLUMNS_NORMALIZED = /* @__PURE__ */ new Set([
  "lasttimebuydate",
  "lastshipdate",
  "endofsupportdate",
  "obsolescence date",
  "lc-change-date",
  "proccessingdate",
  "lastcheckdate",
  "lastknown-date",
  "createddate",
  "modifieddate",
  "partcreateddate"
]);
var DATE_COL_INDICES = new Set(
  BOOK6_TEMPLATE_HEADERS.map((h, i) => DATE_COLUMNS_NORMALIZED.has(h.trim().toLowerCase()) ? i : -1).filter((i) => i >= 0)
);
var INT_DOT_ZERO_RE = /^(-?\d+)\.0$/;
var EXCEL_EPOCH_MS2 = Date.UTC(1899, 11, 30);
var MS_PER_DAY2 = 864e5;
var MONTH_NAMES = ["", "Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
var MONTH_LOOKUP = {
  jan: 1,
  january: 1,
  "1": 1,
  "01": 1,
  feb: 2,
  february: 2,
  "2": 2,
  "02": 2,
  mar: 3,
  march: 3,
  "3": 3,
  "03": 3,
  apr: 4,
  april: 4,
  "4": 4,
  "04": 4,
  may: 5,
  "5": 5,
  "05": 5,
  jun: 6,
  june: 6,
  "6": 6,
  "06": 6,
  jul: 7,
  july: 7,
  "7": 7,
  "07": 7,
  aug: 8,
  august: 8,
  "8": 8,
  "08": 8,
  sep: 9,
  sept: 9,
  september: 9,
  "9": 9,
  "09": 9,
  oct: 10,
  october: 10,
  "10": 10,
  nov: 11,
  november: 11,
  "11": 11,
  dec: 12,
  december: 12,
  "12": 12
};
function getReferenceToday(clientDate) {
  if (clientDate) {
    const m2 = /^(\d{4})-(\d{2})-(\d{2})$/.exec(clientDate.trim());
    if (m2) {
      const y2 = Number(m2[1]);
      const mo = Number(m2[2]);
      const d2 = Number(m2[3]);
      if (mo >= 1 && mo <= 12 && d2 >= 1 && d2 <= 31) {
        return { y: y2, m: mo, d: d2, hh: 0, mm: 0, ss: 0, dayNum: Math.floor(Date.UTC(y2, mo - 1, d2) / MS_PER_DAY2) };
      }
    }
  }
  const now = /* @__PURE__ */ new Date();
  const y = now.getFullYear();
  const m = now.getMonth() + 1;
  const d = now.getDate();
  return { y, m, d, hh: 0, mm: 0, ss: 0, dayNum: Math.floor(Date.UTC(y, m - 1, d) / MS_PER_DAY2) };
}
function makeCalDate(y, m, d, hh = 0, mm = 0, ss = 0) {
  if (m < 1 || m > 12 || d < 1 || d > 31 || y < 1900 || y > 2100) return null;
  const dt = new Date(Date.UTC(y, m - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() + 1 !== m || dt.getUTCDate() !== d) return null;
  return { y, m, d, hh, mm, ss, dayNum: Math.floor(dt.getTime() / MS_PER_DAY2) };
}
function parseExcelSerialDate(num) {
  if (!Number.isFinite(num) || num < 2e4 || num > 6e4) return null;
  const days = Math.floor(num);
  const ms = EXCEL_EPOCH_MS2 + days * MS_PER_DAY2;
  const dt = new Date(ms);
  const y = dt.getUTCFullYear();
  const m = dt.getUTCMonth() + 1;
  const d = dt.getUTCDate();
  const frac = num - days;
  let hh = 0;
  let mm = 0;
  let ss = 0;
  if (frac > 0) {
    const sec = Math.round(frac * 86400);
    hh = Math.floor(sec / 3600);
    const rem = sec % 3600;
    mm = Math.floor(rem / 60);
    ss = rem % 60;
    if (hh >= 24) {
      hh = 0;
      mm = 0;
      ss = 0;
    }
  }
  return { y, m, d, hh, mm, ss, dayNum: Math.floor(Date.UTC(y, m - 1, d) / MS_PER_DAY2) };
}
function parseDateValue(val) {
  if (val === null || val === void 0 || val === "") return null;
  if (val instanceof Date) {
    if (Number.isNaN(val.getTime())) return null;
    return makeCalDate(val.getUTCFullYear(), val.getUTCMonth() + 1, val.getUTCDate(), val.getUTCHours(), val.getUTCMinutes(), val.getUTCSeconds());
  }
  if (typeof val === "number") {
    return parseExcelSerialDate(val);
  }
  if (typeof val === "boolean") return null;
  const s = String(val).trim();
  if (!s) return null;
  if (/^\d{5}(\.\d+)?$/.test(s)) {
    const num = Number(s);
    const serial = parseExcelSerialDate(num);
    if (serial) return serial;
  }
  let m = /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[T\s](\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?/.exec(s);
  if (m) {
    return makeCalDate(Number(m[1]), Number(m[2]), Number(m[3]), Number(m[4] || 0), Number(m[5] || 0), Number(m[6] || 0));
  }
  m = /^(\d{1,2})[-/](\d{1,2})[-/](\d{4})(?:\s+(\d{1,2}):(\d{1,2})(?::(\d{1,2}))?)?/.exec(s);
  if (m) {
    const p1 = Number(m[1]);
    const p2 = Number(m[2]);
    const y = Number(m[3]);
    const hh = Number(m[4] || 0);
    const mm = Number(m[5] || 0);
    const ss = Number(m[6] || 0);
    if (p1 <= 12 && p2 <= 31) {
      return makeCalDate(y, p1, p2, hh, mm, ss);
    }
    if (p2 <= 12 && p1 <= 31) {
      return makeCalDate(y, p2, p1, hh, mm, ss);
    }
    return null;
  }
  m = /^(\d{1,2})-([A-Za-z]{3,9})-(\d{4})$/.exec(s);
  if (m) {
    const d = Number(m[1]);
    const mo = MONTH_LOOKUP[m[2].toLowerCase()];
    const y = Number(m[3]);
    if (mo) return makeCalDate(y, mo, d);
  }
  return null;
}
function calDateToExcelUtcDate(cd) {
  return new Date(Date.UTC(cd.y, cd.m - 1, cd.d, cd.hh, cd.mm, cd.ss));
}
function formatCalDate(cd) {
  const y = String(cd.y).padStart(4, "0");
  const m = String(cd.m).padStart(2, "0");
  const d = String(cd.d).padStart(2, "0");
  if (cd.hh || cd.mm || cd.ss) {
    const hh = String(cd.hh).padStart(2, "0");
    const mm = String(cd.mm).padStart(2, "0");
    const ss = String(cd.ss).padStart(2, "0");
    return `${y}-${m}-${d} ${hh}:${mm}:${ss}`;
  }
  return `${y}-${m}-${d}`;
}
function preserveRawValue(val, isDateCol = false) {
  if (val === null || val === void 0) return "";
  if (isDateCol) {
    const cd = parseDateValue(val);
    if (cd !== null) return calDateToExcelUtcDate(cd);
  }
  if (val instanceof Date) return Number.isNaN(val.getTime()) ? "" : val;
  if (typeof val === "boolean") return val;
  if (typeof val === "number") {
    if (!Number.isFinite(val)) return "";
    return Number.isInteger(val) ? val : val;
  }
  return String(val);
}
function normKey(val) {
  if (val === null || val === void 0 || val === "") return "";
  if (typeof val === "number") {
    if (!Number.isFinite(val)) return "";
    return Number.isInteger(val) ? String(val) : String(val).trim();
  }
  const s = String(val).trim();
  const m = INT_DOT_ZERO_RE.exec(s);
  return m ? m[1] : s;
}
function normCompanyKey(val) {
  if (val === null || val === void 0) return "";
  const s = String(val).trim();
  if (!s) return "";
  return s.replace(/\s+/g, " ").toLowerCase();
}
function cellToTextRaw(val, isDateCol = false) {
  const v = preserveRawValue(val, isDateCol);
  if (v === "") return "";
  if (v instanceof Date) {
    const cd = parseDateValue(v);
    return cd ? formatCalDate(cd) : "";
  }
  if (typeof v === "string") {
    const trimmed = v.trim();
    const m = INT_DOT_ZERO_RE.exec(trimmed);
    return m ? m[1] : v;
  }
  return String(v);
}
function parseCsvLine(line) {
  const out = [];
  let cur = "";
  let inQuotes = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (inQuotes) {
      if (ch === '"') {
        if (i + 1 < line.length && line[i + 1] === '"') {
          cur += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        cur += ch;
      }
    } else {
      if (ch === '"') {
        inQuotes = true;
      } else if (ch === ",") {
        out.push(cur);
        cur = "";
      } else {
        cur += ch;
      }
    }
  }
  out.push(cur);
  return out;
}
function extractDenseRow(srcRow) {
  if (!Array.isArray(srcRow)) return [];
  const rowOut = new Array(srcRow.length);
  for (let c = 0; c < srcRow.length; c++) {
    const cell = srcRow[c];
    rowOut[c] = cell !== void 0 && cell !== null && cell.v !== void 0 ? cell.v : "";
  }
  return rowOut;
}
async function streamSheetRowsFast(filePath, options) {
  const { sheetName, label = "", logCb, onReset, onHeader, onRow } = options;
  const t0 = performance.now();
  const ext = path.extname(filePath).toLowerCase();
  if (ext === ".txt" || ext === ".tsv" || ext === ".csv") {
    const isCsv = ext === ".csv";
    const rl = readline.createInterface({
      input: fs2.createReadStream(filePath, { encoding: "utf8" }),
      crlfDelay: Infinity
    });
    let rowIdx = 0;
    for await (let line of rl) {
      if (rowIdx === 0 && line.charCodeAt(0) === 65279) {
        line = line.slice(1);
      }
      if (rowIdx > 0 && line === "") continue;
      const cells = isCsv ? line.includes('"') ? parseCsvLine(line) : line.split(",") : line.split("	");
      if (rowIdx === 0) {
        onHeader(cells.map((h) => String(h ?? "").trim()));
      } else {
        onRow(cells, rowIdx);
        if (logCb && rowIdx % 5e4 === 0) {
          logCb(`${label}: Scanned ${rowIdx.toLocaleString()} rows (${((performance.now() - t0) / 1e3).toFixed(1)}s)...`);
        }
      }
      rowIdx++;
    }
    if (logCb) {
      logCb(`${label}: Loaded ${rowIdx.toLocaleString()} rows in ${((performance.now() - t0) / 1e3).toFixed(2)}s (${isCsv ? "CSV" : "TSV"}).`);
    }
    return rowIdx;
  }
  if ((ext === ".xlsx" || ext === ".xlsm") && !sheetName) {
    if (logCb) logCb(`${label}: Streaming XLSX worksheet...`);
    try {
      return await streamXlsxFast(filePath, {
        sheetName,
        label,
        logCb,
        onHeader,
        onRow
      });
    } catch (streamErr) {
      const msg = streamErr instanceof Error ? streamErr.message : String(streamErr);
      if (logCb) {
        logCb(`${label}: Fast stream fallback (${msg}) \u2014 switching to standard XLSX parser...`);
      }
      if (onReset) onReset();
    }
  }
  if (ext === ".xlsb" && !sheetName) {
    if (logCb) logCb(`${label}: Decoding binary XLSB stream...`);
    try {
      return await streamXlsbFast(filePath, {
        sheetName,
        label,
        logCb,
        onHeader,
        onRow
      });
    } catch (xlsbErr) {
      const msg = xlsbErr instanceof Error ? xlsbErr.message : String(xlsbErr);
      if (logCb) {
        logCb(`${label}: Fast XLSB fallback (${msg}) \u2014 switching to standard XLSB parser...`);
      }
      if (onReset) onReset();
    }
  }
  if (logCb && (ext === ".xlsb" || ext === ".xls")) {
    logCb(`${label}: Reading binary workbook (${ext})...`);
  }
  const wb = XLSX.readFile(filePath, {
    dense: true,
    sheets: sheetName ? [sheetName] : 0,
    cellDates: false,
    cellNF: false,
    cellStyles: false,
    cellHTML: false,
    cellFormula: false
  });
  let targetSheet = wb.SheetNames[0];
  if (sheetName) {
    const exact = wb.SheetNames.find((n) => n === sheetName);
    const ci = exact ?? wb.SheetNames.find((n) => n.trim().toLowerCase() === sheetName.trim().toLowerCase());
    if (ci) targetSheet = ci;
  }
  const ws = wb.Sheets[targetSheet];
  if (!ws) return 0;
  let rowCount = 0;
  if (Array.isArray(ws["!data"])) {
    const denseData = ws["!data"];
    for (let r = 0; r < denseData.length; r++) {
      const cells = extractDenseRow(denseData[r]);
      if (r === 0) onHeader(cells.map((h) => h !== null && h !== void 0 ? String(h).trim() : ""));
      else onRow(cells, r);
      rowCount++;
    }
  } else if (ws["!ref"]) {
    const range = XLSX.utils.decode_range(ws["!ref"]);
    for (let r = range.s.r; r <= range.e.r; r++) {
      const cells = extractDenseRow(ws[String(r)]);
      if (rowCount === 0) {
        onHeader(cells.map((h) => h !== null && h !== void 0 ? String(h).trim() : ""));
      } else {
        onRow(cells, rowCount);
        if (logCb && rowCount % 5e4 === 0) {
          logCb(`${label}: Indexed ${rowCount.toLocaleString()} rows (${((performance.now() - t0) / 1e3).toFixed(1)}s)...`);
        }
      }
      rowCount++;
    }
  } else {
    const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: "" });
    for (let r = 0; r < aoa.length; r++) {
      const cells = aoa[r] ?? [];
      if (r === 0) onHeader(cells.map((h) => h !== null && h !== void 0 ? String(h).trim() : ""));
      else onRow(cells, r);
      rowCount++;
    }
  }
  if (logCb) {
    logCb(`${label}: Loaded ${rowCount.toLocaleString()} rows from '${targetSheet}' in ${((performance.now() - t0) / 1e3).toFixed(2)}s.`);
  }
  return rowCount;
}
function readSheetRowsFast(filePath, sheetName, logCb, label = "") {
  const t0 = performance.now();
  const ext = path.extname(filePath).toLowerCase();
  if (ext === ".txt" || ext === ".tsv") {
    let content = fs2.readFileSync(filePath, "utf8");
    if (content.charCodeAt(0) === 65279) content = content.slice(1);
    const lines = content.split(/\r?\n/);
    if (lines.length > 0 && lines[lines.length - 1] === "") lines.pop();
    const rows2 = lines.map((line) => line.split("	"));
    if (logCb) {
      logCb(`${label}: Loaded ${rows2.length.toLocaleString()} rows in ${((performance.now() - t0) / 1e3).toFixed(2)}s (TSV).`);
    }
    return rows2;
  }
  if (ext === ".csv") {
    let content = fs2.readFileSync(filePath, "utf8");
    if (content.charCodeAt(0) === 65279) content = content.slice(1);
    const lines = content.split(/\r?\n/);
    if (lines.length > 0 && lines[lines.length - 1] === "") lines.pop();
    const rows2 = lines.map((line) => line.includes('"') ? parseCsvLine(line) : line.split(","));
    if (logCb) {
      logCb(`${label}: Loaded ${rows2.length.toLocaleString()} rows in ${((performance.now() - t0) / 1e3).toFixed(2)}s (CSV).`);
    }
    return rows2;
  }
  const wb = XLSX.readFile(filePath, {
    dense: true,
    sheets: sheetName ? [sheetName] : 0,
    cellDates: false,
    cellNF: false,
    cellStyles: false,
    cellHTML: false,
    cellFormula: false
  });
  let targetSheet = wb.SheetNames[0];
  if (sheetName) {
    const exact = wb.SheetNames.find((n) => n === sheetName);
    const ci = exact ?? wb.SheetNames.find((n) => n.trim().toLowerCase() === sheetName.trim().toLowerCase());
    if (ci) targetSheet = ci;
  }
  const ws = wb.Sheets[targetSheet];
  if (!ws) return [];
  let rows = [];
  if (Array.isArray(ws["!data"])) {
    rows = ws["!data"].map(extractDenseRow);
  } else if (ws["!ref"]) {
    const range = XLSX.utils.decode_range(ws["!ref"]);
    rows = new Array(range.e.r - range.s.r + 1);
    let idx = 0;
    for (let r = range.s.r; r <= range.e.r; r++) {
      rows[idx++] = extractDenseRow(ws[String(r)]);
    }
  } else {
    rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: "" });
  }
  if (logCb) {
    logCb(`${label}: Loaded ${rows.length.toLocaleString()} rows from '${targetSheet}' in ${((performance.now() - t0) / 1e3).toFixed(2)}s.`);
  }
  return rows;
}
function findHeaderIdx(headers, name) {
  const exact = headers.indexOf(name);
  if (exact >= 0) return exact;
  const target = name.trim().toLowerCase();
  return headers.findIndex((h) => h.trim().toLowerCase() === target);
}
function buildBackRow(prevRow) {
  const out = new Array(TARGET_LEN).fill("");
  const n = Math.min(prevRow.length, TARGET_LEN);
  for (let i = 0; i < n; i++) {
    out[i] = preserveRawValue(prevRow[i], DATE_COL_INDICES.has(i));
  }
  out[FLAG_IDX] = "Back";
  return out;
}
function buildNewRowExact(currRow, masterRowDup) {
  const out = new Array(TARGET_LEN).fill("");
  const lc = Math.min(currRow.length, MASTER_START_IDX);
  for (let i = 0; i < lc; i++) {
    out[i] = preserveRawValue(currRow[i], DATE_COL_INDICES.has(i));
  }
  out[FLAG_IDX] = "New";
  if (masterRowDup !== null) {
    const maxCopy = Math.min(masterRowDup.length, TARGET_LEN - MASTER_START_IDX);
    for (let j = 0; j < maxCopy; j++) {
      const tIdx = MASTER_START_IDX + j;
      out[tIdx] = preserveRawValue(masterRowDup[j], DATE_COL_INDICES.has(tIdx));
    }
    if (out[BOOK6_ONLINE_IDX_1] !== "" && out[BOOK6_ONLINE_IDX_2] === "") {
      out[BOOK6_ONLINE_IDX_2] = out[BOOK6_ONLINE_IDX_1];
    } else if (out[BOOK6_ONLINE_IDX_2] !== "" && out[BOOK6_ONLINE_IDX_1] === "") {
      out[BOOK6_ONLINE_IDX_1] = out[BOOK6_ONLINE_IDX_2];
    }
  }
  return out;
}
function applyToolMappingWorkbook(rows, toolMappingPath, mode, logCb) {
  if (!toolMappingPath) return rows;
  const t0 = performance.now();
  const wbSheets = (() => {
    try {
      return XLSX.readFile(toolMappingPath, { bookSheets: true }).SheetNames;
    } catch {
      return [];
    }
  })();
  const toolMap = /* @__PURE__ */ new Map();
  try {
    const toolSheetName = wbSheets.find((s) => {
      const lc = s.trim().toLowerCase();
      return lc === "tool falg" || lc === "tool flag";
    }) ?? "Tool Falg";
    const tRows = readSheetRowsFast(toolMappingPath, toolSheetName, logCb, "Tool Falg");
    if (tRows.length > 0) {
      const th = tRows[0].map((h) => h !== null && h !== void 0 ? String(h).trim() : "");
      const lcIdx = findHeaderIdx(th, "LatestCompany");
      const keyIdx = lcIdx >= 0 ? lcIdx : 0;
      const tfIdx = findHeaderIdx(th, "Tool_Flag");
      const valIdx = tfIdx >= 0 ? tfIdx : 1;
      for (let i = 1; i < tRows.length; i++) {
        const r = tRows[i];
        if (!r || keyIdx >= r.length || valIdx >= r.length) continue;
        const k = normCompanyKey(r[keyIdx]);
        const v = preserveRawValue(r[valIdx]);
        if (k && v !== "" && !toolMap.has(k)) {
          toolMap.set(k, v);
        }
      }
    }
  } catch (err) {
    if (logCb) logCb(`Tool Falg warning: ${err.message}`);
  }
  const mapDict = /* @__PURE__ */ new Map();
  try {
    const mappingSheetName = wbSheets.find((s) => s.trim().toLowerCase() === "mapping") ?? "Mapping";
    const mRows = readSheetRowsFast(toolMappingPath, mappingSheetName, logCb, "Mapping");
    if (mRows.length > 0) {
      const mh = mRows[0].map((h) => h !== null && h !== void 0 ? String(h).trim() : "");
      const zcIdx = findHeaderIdx(mh, "ZCompanyName");
      const keyIdx = zcIdx >= 0 ? zcIdx : 0;
      const mpFound = findHeaderIdx(mh, "Mapping");
      const mpIdx = mpFound >= 0 ? mpFound : 1;
      const modFound = findHeaderIdx(mh, "Module Name");
      const modIdx = modFound >= 0 ? modFound : 2;
      for (let i = 1; i < mRows.length; i++) {
        const r = mRows[i];
        if (!r || keyIdx >= r.length) continue;
        const k = normCompanyKey(r[keyIdx]);
        const mpV = mpIdx < r.length ? preserveRawValue(r[mpIdx]) : "";
        const modV = modIdx < r.length ? preserveRawValue(r[modIdx]) : "";
        if (k && !mapDict.has(k)) {
          mapDict.set(k, [mpV, modV]);
        }
      }
    }
  } catch (err) {
    if (logCb) logCb(`Mapping sheet warning: ${err.message}`);
  }
  let toolHits = 0;
  let mapHits = 0;
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const latestK = normCompanyKey(r[LATEST_COMP_IDX]);
    const zcompK = normCompanyKey(r[ZCOMP_COL_IDX]);
    const tVal = toolMap.get(latestK);
    if (tVal !== void 0 && tVal !== "") {
      if (mode === "overwrite" || r[TOOL_COL_IDX] === "") {
        if (r[TOOL_COL_IDX] !== tVal) {
          r[TOOL_COL_IDX] = tVal;
          toolHits++;
        }
      }
    }
    const mEntry = mapDict.get(zcompK);
    if (mEntry !== void 0) {
      const [mpV, modV] = mEntry;
      let updated = false;
      if (mpV !== "" && (mode === "overwrite" || r[MAPPING_COL_IDX] === "")) {
        r[MAPPING_COL_IDX] = mpV;
        updated = true;
      }
      if (modV !== "" && (mode === "overwrite" || r[MODULE_COL_IDX] === "")) {
        r[MODULE_COL_IDX] = modV;
        updated = true;
      }
      if (updated) mapHits++;
    }
  }
  if (logCb) {
    logCb(
      `Tool Mapping applied (${mode}): Tool(P) updated=${toolHits.toLocaleString()}, Mapping/Module(R,S) updated=${mapHits.toLocaleString()} in ${((performance.now() - t0) / 1e3).toFixed(2)}s.`
    );
  }
  return rows;
}
async function applySourcingStatusWorkbook(rows, sourcingPath, mode, neededPids, logCb) {
  if (rows.length === 0) return rows;
  let shifted = 0;
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const vVal = r[FINAL_STATUS_2_IDX];
    const wVal = r[FINAL_COMMENT_2_IDX];
    if (vVal !== "" || wVal !== "") {
      r[FINAL_STATUS_1_IDX] = vVal;
      r[FINAL_COMMENT_1_IDX] = wVal;
      shifted++;
    }
  }
  if (logCb) logCb(`Shifted V,W -> T,U on ${shifted.toLocaleString()} rows.`);
  if (!sourcingPath) {
    if (mode === "replace_all") {
      let cleared = 0;
      for (let i = 0; i < rows.length; i++) {
        const r = rows[i];
        if (r[FINAL_STATUS_2_IDX] !== "" || r[FINAL_COMMENT_2_IDX] !== "") {
          r[FINAL_STATUS_2_IDX] = "";
          r[FINAL_COMMENT_2_IDX] = "";
          cleared++;
        }
      }
      if (logCb) logCb(`Sourcing Status (replace_all, no file): cleared V,W on ${cleared.toLocaleString()} rows.`);
    }
    return rows;
  }
  const t0 = performance.now();
  let sHeader = [];
  let pidIdx = 0;
  let valCol1 = -1;
  let valCol2 = -1;
  const sMap = /* @__PURE__ */ new Map();
  await streamSheetRowsFast(sourcingPath, {
    label: "Sourcing Status",
    logCb,
    onReset: () => {
      sHeader = [];
      pidIdx = 0;
      valCol1 = -1;
      valCol2 = -1;
      sMap.clear();
    },
    onHeader: (hdr) => {
      sHeader = hdr;
      const foundPid = findHeaderIdx(sHeader, "PartID");
      pidIdx = foundPid >= 0 ? foundPid : 0;
      if (sHeader.length >= 2) {
        valCol1 = sHeader.length - 2;
        valCol2 = sHeader.length - 1;
      }
    },
    onRow: (r) => {
      if (valCol1 < 0 || !r || pidIdx >= r.length) return;
      const k = normKey(r[pidIdx]);
      if (k && neededPids.has(k) && !sMap.has(k)) {
        const c1 = valCol1 < r.length ? preserveRawValue(r[valCol1]) : "";
        const c2 = valCol2 < r.length ? preserveRawValue(r[valCol2]) : "";
        sMap.set(k, [c1, c2]);
      }
    }
  });
  if (sHeader.length === 0) return rows;
  if (sHeader.length < 2) {
    if (logCb) logCb("Sourcing Status warning: fewer than 2 columns found.");
    return rows;
  }
  let hits = 0;
  let clearedMissing = 0;
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const pid = normKey(r[PART_ID_COL_IDX]);
    const entry = sMap.get(pid);
    if (entry === void 0) {
      if (mode === "replace_all" && (r[FINAL_STATUS_2_IDX] !== "" || r[FINAL_COMMENT_2_IDX] !== "")) {
        r[FINAL_STATUS_2_IDX] = "";
        r[FINAL_COMMENT_2_IDX] = "";
        clearedMissing++;
      }
      continue;
    }
    const [c1, c2] = entry;
    if (mode === "replace_all") {
      if (r[FINAL_STATUS_2_IDX] !== c1 || r[FINAL_COMMENT_2_IDX] !== c2) {
        r[FINAL_STATUS_2_IDX] = c1;
        r[FINAL_COMMENT_2_IDX] = c2;
        hits++;
      }
    } else {
      let changed = false;
      if (r[FINAL_STATUS_2_IDX] === "" && c1 !== "") {
        r[FINAL_STATUS_2_IDX] = c1;
        changed = true;
      }
      if (r[FINAL_COMMENT_2_IDX] === "" && c2 !== "") {
        r[FINAL_COMMENT_2_IDX] = c2;
        changed = true;
      }
      if (changed) hits++;
    }
  }
  if (logCb) {
    logCb(
      `Sourcing Status applied (${mode}) from cols '${sHeader[valCol1]}', '${sHeader[valCol2]}' -> V,W: updated=${hits.toLocaleString()}, cleared_missing=${clearedMissing.toLocaleString()} in ${((performance.now() - t0) / 1e3).toFixed(2)}s.`
    );
  }
  return rows;
}
function applySideFromFinalStatus(rows, today, logCb) {
  const t0 = performance.now();
  const ddmm = `${String(today.d).padStart(2, "0")}${String(today.m).padStart(2, "0")}`;
  const lcVal = `LC${ddmm}`;
  const srcVal = `SRC${ddmm}`;
  const statusSideMap = {
    "found": "LC",
    "erorr & output pattern": "Sourcing & LC",
    "error & output pattern": "Sourcing & LC",
    "in progress": "Sourcing",
    "failed block": "Sourcing",
    "broken & notfound": "LC",
    "failed many times": "Sourcing & LC",
    "don't meet configuration": "LC",
    "wrong module name": "Sourcing",
    "need module name": "Sourcing",
    "wrong file type": "Sourcing",
    "need file type": "Sourcing",
    "pdf": "LC"
  };
  const lcMappingMarkers = ["website (no config)", "website (manual)"];
  const emptyModuleMarkers = /* @__PURE__ */ new Set(["", "0", "0.0", "#n/a", "n/a", "na", "none", "null", "nan"]);
  let obsCount = 0;
  let lcCount = 0;
  let srcCount = 0;
  let fbLcCount = 0;
  let fbSrcCount = 0;
  let unchanged = 0;
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const zlcCf = r[ZLC_COL_IDX] !== "" ? String(r[ZLC_COL_IDX]).trim().toLowerCase() : "";
    if (zlcCf === "obsolete") {
      r[SIDE_COL_IDX] = "Obs";
      obsCount++;
      continue;
    }
    let handled = false;
    const fsRaw = r[FINAL_STATUS_2_IDX] !== "" ? String(r[FINAL_STATUS_2_IDX]).trim() : "";
    if (fsRaw) {
      const sideLabel = statusSideMap[fsRaw.toLowerCase()];
      if (sideLabel) {
        const slCf = sideLabel.toLowerCase();
        if (slCf.includes("sourcing")) {
          r[SIDE_COL_IDX] = srcVal;
          srcCount++;
          handled = true;
        } else if (slCf === "lc") {
          r[SIDE_COL_IDX] = lcVal;
          lcCount++;
          handled = true;
        }
      }
    }
    if (!handled) {
      const curSide = r[SIDE_COL_IDX] !== "" ? String(r[SIDE_COL_IDX]).trim().toLowerCase() : "";
      if (curSide.startsWith("src")) {
        r[SIDE_COL_IDX] = srcVal;
        srcCount++;
        handled = true;
      } else if (curSide.startsWith("lc")) {
        r[SIDE_COL_IDX] = lcVal;
        lcCount++;
        handled = true;
      }
    }
    if (handled) continue;
    const sideStillEmpty = String(r[SIDE_COL_IDX] ?? "").trim() === "";
    if (!sideStillEmpty) {
      unchanged++;
      continue;
    }
    const modCf = String(r[MODULE_COL_IDX] ?? "").trim().toLowerCase();
    const mapRaw = String(r[MAPPING_COL_IDX] ?? "").trim();
    const mapCf = mapRaw.toLowerCase();
    if (emptyModuleMarkers.has(modCf)) {
      r[SIDE_COL_IDX] = lcVal;
      fbLcCount++;
    } else if (lcMappingMarkers.some((marker) => mapCf.includes(marker))) {
      r[SIDE_COL_IDX] = lcVal;
      fbLcCount++;
    } else if (mapRaw !== "") {
      r[SIDE_COL_IDX] = srcVal;
      fbSrcCount++;
    } else {
      unchanged++;
    }
  }
  if (logCb) {
    logCb(
      `Side rules applied (Col Q) in ${((performance.now() - t0) / 1e3).toFixed(2)}s: Obs=${obsCount.toLocaleString()}, ${lcVal}=${lcCount.toLocaleString()}, ${srcVal}=${srcCount.toLocaleString()}, FallbackLC=${fbLcCount.toLocaleString()}, FallbackSRC=${fbSrcCount.toLocaleString()}, Unchanged=${unchanged.toLocaleString()}.`
    );
  }
  return rows;
}
async function applyExtraLookups(header, rows, extraSpecs, logCb) {
  if (!extraSpecs || extraSpecs.length === 0) return rows;
  const ordered = [...extraSpecs].sort((a, b) => a.priority - b.priority);
  const headerNorm = header.map((h) => h.trim());
  const colIndicesByName = /* @__PURE__ */ new Map();
  for (let idx = 0; idx < headerNorm.length; idx++) {
    const name = headerNorm[idx];
    const list = colIndicesByName.get(name);
    if (list) list.push(idx);
    else colIndicesByName.set(name, [idx]);
  }
  const pidFound = headerNorm.indexOf("PartID");
  const pidColPrimary = pidFound >= 0 ? pidFound : PART_ID_COL_IDX;
  const rowLookup = /* @__PURE__ */ new Map();
  for (let rIdx = 0; rIdx < rows.length; rIdx++) {
    const pid = normKey(rows[rIdx][pidColPrimary]);
    if (pid) {
      const list = rowLookup.get(pid);
      if (list) list.push(rIdx);
      else rowLookup.set(pid, [rIdx]);
    }
  }
  for (const spec of ordered) {
    const keyCol = (spec.keyCol || "PartID").trim() || "PartID";
    const mode = spec.mode || "fill_blanks";
    const t0 = performance.now();
    let extHeader = [];
    let extKeyIdx = -1;
    let mappings = [];
    const extMap = /* @__PURE__ */ new Map();
    await streamSheetRowsFast(spec.filePath, {
      label: `Extra(${spec.fileName})`,
      logCb,
      onReset: () => {
        extHeader = [];
        extKeyIdx = -1;
        mappings = [];
        extMap.clear();
      },
      onHeader: (hdr) => {
        extHeader = hdr;
        extKeyIdx = findHeaderIdx(extHeader, keyCol);
        if (extKeyIdx >= 0) {
          for (let eIdx = 0; eIdx < extHeader.length; eIdx++) {
            const eName = extHeader[eIdx];
            if (eIdx === extKeyIdx || !eName) continue;
            const tIndices = colIndicesByName.get(eName);
            if (tIndices) {
              for (const tIdx of tIndices) mappings.push([eIdx, tIdx]);
            }
          }
        }
      },
      onRow: (r) => {
        if (extKeyIdx < 0 || !r || extKeyIdx >= r.length) return;
        const k = normKey(r[extKeyIdx]);
        if (k && rowLookup.has(k) && !extMap.has(k)) {
          extMap.set(k, r);
        }
      }
    });
    if (extHeader.length === 0) continue;
    if (extKeyIdx < 0) {
      if (logCb) logCb(`Extra skipped (${spec.fileName}): key '${keyCol}' not found.`);
      continue;
    }
    let appliedCells = 0;
    let matchedRows = 0;
    for (const [pid, rIndices] of rowLookup.entries()) {
      const extR = extMap.get(pid);
      if (!extR) continue;
      for (const rIdx of rIndices) {
        matchedRows++;
        const targetR = rows[rIdx];
        for (const [eIdx, tIdx] of mappings) {
          if (eIdx >= extR.length) continue;
          const val = preserveRawValue(extR[eIdx], DATE_COL_INDICES.has(tIdx));
          if (val === "") continue;
          if (mode === "overwrite" || targetR[tIdx] === "") {
            if (targetR[tIdx] !== val) {
              targetR[tIdx] = val;
              appliedCells++;
            }
          }
        }
      }
    }
    if (logCb) {
      logCb(
        `Extra applied (${spec.fileName} | ${mode}): ${matchedRows.toLocaleString()} rows matched, ${appliedCells.toLocaleString()} cells updated in ${((performance.now() - t0) / 1e3).toFixed(2)}s.`
      );
    }
  }
  return rows;
}
function applyStatusRules(rows, today, logCb) {
  const t0 = performance.now();
  const outscopeTypes = /* @__PURE__ */ new Set(["contact", "pcn", "pdn"]);
  const otherTypes = /* @__PURE__ */ new Set(["datasheet", "other document", "part list", "direct feed"]);
  const counts = {
    done: 0,
    obs: 0,
    outScope: 0,
    notDoneOther: 0,
    notDoneSite: 0,
    unchanged: 0
  };
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const lcDt = parseDateValue(r[LAST_CHECK_IDX]);
    if (lcDt !== null) {
      const diffDays = today.dayNum - lcDt.dayNum;
      if (diffDays >= 0 && diffDays <= 14) {
        r[STATUS_COL_IDX] = "Done";
        counts.done++;
        continue;
      }
    }
    const zlcVal = r[ZLC_COL_IDX] !== "" ? String(r[ZLC_COL_IDX]).trim().toLowerCase() : "";
    if (zlcVal === "obsolete") {
      r[STATUS_COL_IDX] = "Obs";
      counts.obs++;
      continue;
    }
    const stVal = r[SOURCE_TYPE_IDX] !== "" ? String(r[SOURCE_TYPE_IDX]).trim().toLowerCase() : "";
    if (!stVal) {
      counts.unchanged++;
      continue;
    }
    if (outscopeTypes.has(stVal)) {
      r[STATUS_COL_IDX] = "OutScope";
      counts.outScope++;
    } else if (otherTypes.has(stVal)) {
      r[STATUS_COL_IDX] = "NotDone|Other";
      counts.notDoneOther++;
    } else if (stVal === "website") {
      r[STATUS_COL_IDX] = "NotDone|Site";
      counts.notDoneSite++;
    } else {
      counts.unchanged++;
    }
  }
  if (logCb) {
    logCb(
      `Status rules applied (Col O) in ${((performance.now() - t0) / 1e3).toFixed(2)}s: Done=${counts.done.toLocaleString()}, Obs=${counts.obs.toLocaleString()}, OutScope=${counts.outScope.toLocaleString()}, NotDone|Other=${counts.notDoneOther.toLocaleString()}, NotDone|Site=${counts.notDoneSite.toLocaleString()}, Unchanged=${counts.unchanged.toLocaleString()}.`
    );
  }
  return { rows, counts };
}
function formatMdy(today) {
  return `${String(today.m).padStart(2, "0")}/${String(today.d).padStart(2, "0")}/${today.y}`;
}
function computeSummaryRows(rows, today) {
  const reportDate = formatMdy(today);
  const buckets = ["Datasheet", "Website", "Part List", "Others"];
  const stats = {
    Datasheet: { tBack: 0, tNew: 0, pBack: 0, pNew: 0 },
    Website: { tBack: 0, tNew: 0, pBack: 0, pNew: 0 },
    "Part List": { tBack: 0, tNew: 0, pBack: 0, pNew: 0 },
    Others: { tBack: 0, tNew: 0, pBack: 0, pNew: 0 }
  };
  let excludedDone = 0;
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const statusCf = String(r[STATUS_COL_IDX] ?? "").trim().toLowerCase();
    if (statusCf === "done") {
      excludedDone++;
      continue;
    }
    const stCf = String(r[SOURCE_TYPE_IDX] ?? "").trim().toLowerCase();
    let bucket = "Others";
    if (stCf === "datasheet") bucket = "Datasheet";
    else if (stCf === "website") bucket = "Website";
    else if (stCf === "part list") bucket = "Part List";
    const flagCf = String(r[FLAG_IDX] ?? "").trim().toLowerCase();
    const isBack = flagCf === "back";
    const isNew = flagCf === "new";
    const priRaw = r[PRI_COL_IDX];
    let isPri = false;
    if (typeof priRaw === "boolean") {
      isPri = priRaw;
    } else if (typeof priRaw === "number") {
      isPri = priRaw !== 0;
    } else {
      const pStr = String(priRaw ?? "").trim().toLowerCase();
      isPri = pStr !== "" && pStr !== "0" && pStr !== "0.0" && pStr !== "false" && pStr !== "no" && pStr !== "none" && pStr !== "nan";
    }
    if (isBack) {
      stats[bucket].tBack++;
      if (isPri) stats[bucket].pBack++;
    } else if (isNew) {
      stats[bucket].tNew++;
      if (isPri) stats[bucket].pNew++;
    }
  }
  const summaryRows = [];
  let gtTb = 0;
  let gtTn = 0;
  let gtPb = 0;
  let gtPn = 0;
  for (const b of buckets) {
    const s = stats[b];
    summaryRows.push({
      date: reportDate,
      sourceType: b,
      totalGrand: s.tBack + s.tNew,
      totalBack: s.tBack,
      totalNew: s.tNew,
      priGrand: s.pBack + s.pNew,
      priBack: s.pBack,
      priNew: s.pNew
    });
    gtTb += s.tBack;
    gtTn += s.tNew;
    gtPb += s.pBack;
    gtPn += s.pNew;
  }
  summaryRows.push({
    date: reportDate,
    sourceType: "Grand Total",
    totalGrand: gtTb + gtTn,
    totalBack: gtTb,
    totalNew: gtTn,
    priGrand: gtPb + gtPn,
    priBack: gtPb,
    priNew: gtPn
  });
  return { summaryRows, excludedDone };
}
function parseYmToken(token) {
  if (!token) return null;
  const t = token.trim();
  let m = /^(\d{4})[-/](\d{1,2})[-/](\d{1,2})$/.exec(t);
  if (m) {
    const y = Number(m[1]), mo = Number(m[2]), d = Number(m[3]);
    if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) return [y, mo, d];
  }
  m = /^(\d{4})[-/](\d{1,2})$/.exec(t);
  if (m) {
    const y = Number(m[1]), mo = Number(m[2]);
    if (mo >= 1 && mo <= 12) return [y, mo, null];
  }
  m = /^(\d{1,2})[-/](\d{4})$/.exec(t);
  if (m) {
    const mo = Number(m[1]), y = Number(m[2]);
    if (mo >= 1 && mo <= 12) return [y, mo, null];
  }
  m = /^([A-Za-z]+)\s+(\d{4})$/.exec(t);
  if (m) {
    const mo = MONTH_LOOKUP[m[1].toLowerCase()];
    const y = Number(m[2]);
    if (mo) return [y, mo, null];
  }
  return null;
}
function parseSelectedMonths(spec) {
  if (!spec || !spec.trim()) return null;
  const selected = /* @__PURE__ */ new Set();
  const parts = spec.trim().split(/[,;\s]+/);
  for (const p of parts) {
    if (!p) continue;
    if (p.includes("-")) {
      const [aRaw, bRaw] = p.split("-", 2);
      const a = MONTH_LOOKUP[aRaw.trim().toLowerCase()];
      const b = MONTH_LOOKUP[bRaw.trim().toLowerCase()];
      if (a && b) {
        if (a <= b) {
          for (let i = a; i <= b; i++) selected.add(i);
        } else {
          for (let i = a; i <= 12; i++) selected.add(i);
          for (let i = 1; i <= b; i++) selected.add(i);
        }
      }
    } else {
      const m = MONTH_LOOKUP[p.trim().toLowerCase()];
      if (m) selected.add(m);
    }
  }
  return selected.size > 0 ? selected : null;
}
function parseDateMonthRange(rangeFrom = "", rangeTo = "", legacySpec = "") {
  let rf = rangeFrom.trim();
  let rt = rangeTo.trim();
  const leg = legacySpec.trim();
  if (!rf && !rt && leg) {
    const parts = leg.split(/\s*(?:to|\.\.|~)\s*/i);
    if (parts.length === 2 && (parseYmToken(parts[0]) || parseYmToken(parts[1]))) {
      rf = parts[0];
      rt = parts[1];
    } else {
      const months = parseSelectedMonths(leg);
      if (months) return { kind: "legacy_months", months };
      return { kind: "none" };
    }
  }
  if (!rf && !rt) return { kind: "none" };
  const tokA = rf ? parseYmToken(rf) : null;
  const tokB = rt ? parseYmToken(rt) : null;
  if (!tokA && !tokB) return { kind: "none" };
  const hasDay = tokA && tokA[2] !== null || tokB && tokB[2] !== null;
  if (hasDay) {
    const startCal = tokA && tokA[2] !== null ? makeCalDate(tokA[0], tokA[1], tokA[2]) : tokA ? makeCalDate(tokA[0], tokA[1], 1) : makeCalDate(1900, 1, 1);
    let endCal = null;
    if (tokB && tokB[2] !== null) {
      endCal = makeCalDate(tokB[0], tokB[1], tokB[2]);
    } else if (tokB) {
      const lastDay = new Date(Date.UTC(tokB[0], tokB[1], 0)).getUTCDate();
      endCal = makeCalDate(tokB[0], tokB[1], lastDay);
    } else {
      endCal = makeCalDate(2099, 12, 31);
    }
    if (!startCal || !endCal) return { kind: "none" };
    let sDay = startCal.dayNum;
    let eDay = endCal.dayNum;
    let sStr = formatCalDate(startCal).slice(0, 10);
    let eStr = formatCalDate(endCal).slice(0, 10);
    if (sDay > eDay) {
      [sDay, eDay] = [eDay, sDay];
      [sStr, eStr] = [eStr, sStr];
    }
    return { kind: "date_range", startDay: sDay, endDay: eDay, startStr: sStr, endStr: eStr };
  }
  let sTuple = tokA ? [tokA[0], tokA[1]] : [0, 0];
  let eTuple = tokB ? [tokB[0], tokB[1]] : [9999, 12];
  let sNum = sTuple[0] * 100 + sTuple[1];
  let eNum = eTuple[0] * 100 + eTuple[1];
  if (sNum > eNum) {
    [sNum, eNum] = [eNum, sNum];
    [sTuple, eTuple] = [eTuple, sTuple];
  }
  return { kind: "ym_range", start: sNum, end: eNum, startTuple: sTuple, endTuple: eTuple };
}
function computeMonthlySideSummary(rows, today, selectedMonthsSpec = "", rangeFrom = "", rangeTo = "") {
  const reportDate = formatMdy(today);
  const rng = parseDateMonthRange(rangeFrom, rangeTo, selectedMonthsSpec);
  const buckets = /* @__PURE__ */ new Map();
  let matched = 0;
  let skippedNoDate = 0;
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const statusCf = String(r[STATUS_COL_IDX] ?? "").trim().toLowerCase();
    if (statusCf !== "notdone|site") continue;
    const lcDt = parseDateValue(r[LAST_CHECK_IDX]);
    if (lcDt === null) {
      skippedNoDate++;
      continue;
    }
    const ymKey = lcDt.y * 100 + lcDt.m;
    if (rng.kind === "date_range") {
      if (lcDt.dayNum < rng.startDay || lcDt.dayNum > rng.endDay) continue;
    } else if (rng.kind === "ym_range") {
      if (ymKey < rng.start || ymKey > rng.end) continue;
    } else if (rng.kind === "legacy_months") {
      if (!rng.months.has(lcDt.m)) continue;
    }
    const flagCf = String(r[FLAG_IDX] ?? "").trim().toLowerCase();
    const sideCf = String(r[SIDE_COL_IDX] ?? "").trim().toLowerCase();
    const isLc = sideCf.startsWith("lc");
    const isSrc = sideCf.startsWith("src");
    if (flagCf === "back" || flagCf === "new") {
      let b = buckets.get(ymKey);
      if (!b) {
        b = { y: lcDt.y, m: lcDt.m, bLc: 0, bSrc: 0, nLc: 0, nSrc: 0 };
        buckets.set(ymKey, b);
      }
      if (flagCf === "back") {
        if (isLc) b.bLc++;
        else if (isSrc) b.bSrc++;
      } else {
        if (isLc) b.nLc++;
        else if (isSrc) b.nSrc++;
      }
      matched++;
    }
  }
  const orderedKeys = Array.from(buckets.keys()).sort((a, b) => a - b);
  const monthlyRows = [];
  let gtBLc = 0;
  let gtBSrc = 0;
  let gtNLc = 0;
  let gtNSrc = 0;
  for (const k of orderedKeys) {
    const s = buckets.get(k);
    const rowTot = s.bLc + s.bSrc + s.nLc + s.nSrc;
    monthlyRows.push({
      date: reportDate,
      month: `${s.y}-${MONTH_NAMES[s.m]}`,
      total: rowTot,
      backlogLc: s.bLc,
      backlogSrc: s.bSrc,
      newAddLc: s.nLc,
      newAddSrc: s.nSrc
    });
    gtBLc += s.bLc;
    gtBSrc += s.bSrc;
    gtNLc += s.nLc;
    gtNSrc += s.nSrc;
  }
  monthlyRows.push({
    date: reportDate,
    month: "Grand Total",
    total: gtBLc + gtBSrc + gtNLc + gtNSrc,
    backlogLc: gtBLc,
    backlogSrc: gtBSrc,
    newAddLc: gtNLc,
    newAddSrc: gtNSrc
  });
  let rangeLabel = "ALL";
  if (rng.kind === "date_range") rangeLabel = `${rng.startStr} .. ${rng.endStr}`;
  else if (rng.kind === "ym_range") {
    const sa = rng.startTuple[0] > 0 ? `${String(rng.startTuple[0]).padStart(4, "0")}-${String(rng.startTuple[1]).padStart(2, "0")}` : "START";
    const sb = rng.endTuple[0] < 9999 ? `${String(rng.endTuple[0]).padStart(4, "0")}-${String(rng.endTuple[1]).padStart(2, "0")}` : "END";
    rangeLabel = `${sa} .. ${sb}`;
  } else if (rng.kind === "legacy_months") {
    rangeLabel = `LEGACY_MONTHS(${selectedMonthsSpec})`;
  }
  return { monthlyRows, matched, skippedNoDate, rangeLabel };
}
function sanitizeSheetName(name, fallback = "Sheet1") {
  const cleaned = String(name || fallback).replace(/[\\/*?:\[\]]/g, "_").trim();
  return (cleaned || fallback).slice(0, 31);
}
function buildSplitDatasets(rows, today) {
  const dmy = `${String(today.d).padStart(2, "0")}-${String(today.m).padStart(2, "0")}-${today.y}`;
  const ddMmm = `${String(today.d).padStart(2, "0")}_${MONTH_NAMES[today.m].toUpperCase()}`;
  const dsPlRows = [];
  const needRunRows = [];
  const csRunRows = [];
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const statusCf = String(r[STATUS_COL_IDX] ?? "").trim().toLowerCase();
    const stCf = String(r[SOURCE_TYPE_IDX] ?? "").trim().toLowerCase();
    const toolCf = String(r[TOOL_COL_IDX] ?? "").trim().toLowerCase();
    const sideCf = String(r[SIDE_COL_IDX] ?? "").trim().toLowerCase();
    if ((stCf === "datasheet" || stCf === "part list") && statusCf !== "done") {
      dsPlRows.push(r);
    }
    if (statusCf === "notdone|site") {
      if (toolCf === "tool") needRunRows.push(r);
      if (sideCf.startsWith("src")) csRunRows.push(r);
    }
  }
  return {
    datasets: {
      ds_pl: { fileName: `DS&PL Not Done ${dmy}.xlsx`, sheetName: sanitizeSheetName(`DS_PL_NotDone_${dmy}`), rows: dsPlRows },
      need_run: { fileName: `Need Run ${dmy}.xlsx`, sheetName: sanitizeSheetName(`Need_Run_${dmy}`), rows: needRunRows },
      cs_run: { fileName: `CS_Run_${ddMmm}.xlsx`, sheetName: sanitizeSheetName(`CS_Run_${ddMmm}`), rows: csRunRows }
    },
    counts: {
      dsPl: dsPlRows.length,
      needRun: needRunRows.length,
      csRun: csRunRows.length
    }
  };
}
async function writeXlsxStreamAtomic(options) {
  await writeFastXlsxAtomic({
    outPath: options.outPath,
    sheets: [
      {
        name: options.sheetName,
        header: options.header,
        rows: options.rows,
        dateColIndices: options.dateColIndices ?? DATE_COL_INDICES
      }
    ],
    preserveFn: preserveRawValue,
    summaryRows: options.summaryRows,
    monthlySummaryRows: options.monthlySummaryRows,
    logCb: options.logCb,
    progCb: options.progCb,
    progStart: options.progStart ?? 75,
    progEnd: options.progEnd ?? 94
  });
}
async function writeSplitWorkbookSheets(companionPath, header, datasets, counts, logCb) {
  await writeFastXlsxAtomic({
    outPath: companionPath,
    sheets: ["ds_pl", "need_run", "cs_run"].map((k) => ({
      name: datasets[k].sheetName,
      header,
      rows: datasets[k].rows,
      dateColIndices: DATE_COL_INDICES
    })),
    preserveFn: preserveRawValue
  });
  if (logCb) {
    logCb(
      `Split workbook saved: ${path.basename(companionPath)} (DS&PL=${counts.dsPl.toLocaleString()}, NeedRun=${counts.needRun.toLocaleString()}, CS_Run=${counts.csRun.toLocaleString()}).`
    );
  }
}
function writeTextRowsAtomic(outPath, header, rows, sep, logCb) {
  const t0 = performance.now();
  const tmpPath = `${outPath}.tmp`;
  const fd = fs2.openSync(tmpPath, "w");
  try {
    fs2.writeSync(fd, "\uFEFF" + header.map((v) => v == null ? "" : String(v)).join(sep) + "\n");
    const chunk = [];
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i] ?? [];
      const lineVals = new Array(header.length);
      for (let c = 0; c < header.length; c++) {
        let s = cellToTextRaw(c < r.length ? r[c] : "", false);
        if (sep === "," && (s.includes(",") || s.includes('"') || s.includes("\n"))) {
          s = '"' + s.replace(/"/g, '""') + '"';
        }
        lineVals[c] = s;
      }
      chunk.push(lineVals.join(sep) + "\n");
      if (chunk.length >= 4e3) {
        fs2.writeSync(fd, chunk.join(""));
        chunk.length = 0;
      }
    }
    if (chunk.length > 0) fs2.writeSync(fd, chunk.join(""));
  } finally {
    fs2.closeSync(fd);
  }
  fs2.renameSync(tmpPath, outPath);
  if (logCb) logCb(`Saved text file (${rows.length.toLocaleString()} rows) in ${((performance.now() - t0) / 1e3).toFixed(2)}s.`);
}
async function createZipBundle(zipPath, files) {
  await new Promise((resolve, reject) => {
    const output = fs2.createWriteStream(zipPath);
    const archive = new ZipArchive2({ store: true });
    output.on("close", () => resolve());
    archive.on("error", (err) => reject(err));
    archive.pipe(output);
    for (const f of files) {
      if (fs2.existsSync(f.filePath)) {
        archive.file(f.filePath, { name: f.fileName });
      }
    }
    archive.finalize();
  });
}
function buildPreviewRow(r, rowIndex) {
  const lcDt = parseDateValue(r[LAST_CHECK_IDX]);
  return {
    rowIndex,
    partId: normKey(r[PART_ID_COL_IDX]),
    zPart: String(r[0] ?? ""),
    zCompany: String(r[ZCOMP_COL_IDX] ?? ""),
    latestCompany: String(r[LATEST_COMP_IDX] ?? ""),
    flag: String(r[FLAG_IDX] ?? ""),
    status: String(r[STATUS_COL_IDX] ?? ""),
    tool: String(r[TOOL_COL_IDX] ?? ""),
    side: String(r[SIDE_COL_IDX] ?? ""),
    mapping: String(r[MAPPING_COL_IDX] ?? ""),
    moduleName: String(r[MODULE_COL_IDX] ?? ""),
    finalStatusPrev: String(r[FINAL_STATUS_1_IDX] ?? ""),
    finalStatusCurr: String(r[FINAL_STATUS_2_IDX] ?? ""),
    zlc: String(r[ZLC_COL_IDX] ?? ""),
    sourceType: String(r[SOURCE_TYPE_IDX] ?? ""),
    lastCheckDate: lcDt ? formatCalDate(lcDt).slice(0, 10) : String(r[LAST_CHECK_IDX] ?? ""),
    pri: String(r[PRI_COL_IDX] ?? "")
  };
}
async function runExtractNew(config, outDir, logCb = () => {
}, progCb = () => {
}) {
  const tAll = performance.now();
  fs2.mkdirSync(outDir, { recursive: true });
  let prevHeader = [];
  let prevPidIdx = -1;
  const prevPids = /* @__PURE__ */ new Set();
  await streamSheetRowsFast(config.prevPath, {
    label: "Last Week",
    logCb,
    onReset: () => {
      prevHeader = [];
      prevPidIdx = -1;
      prevPids.clear();
    },
    onHeader: (hdr) => {
      prevHeader = hdr;
      prevPidIdx = findHeaderIdx(prevHeader, "PartID");
    },
    onRow: (r) => {
      if (prevPidIdx >= 0 && prevPidIdx < r.length) {
        const pid = normKey(r[prevPidIdx]);
        if (pid) prevPids.add(pid);
      }
    }
  });
  if (prevHeader.length === 0) throw new Error("Last Week file is empty.");
  if (prevPidIdx < 0) throw new Error("Column 'PartID' not found in Last Week file.");
  progCb(35);
  let currHeader = [];
  let currPidIdx = -1;
  let totalCurr = 0;
  const newRows = [];
  const newPids = [];
  const seenNewPids = /* @__PURE__ */ new Set();
  let backCount = 0;
  await streamSheetRowsFast(config.currPath, {
    label: "Current Week",
    logCb,
    onReset: () => {
      currHeader = [];
      currPidIdx = -1;
      totalCurr = 0;
      newRows.length = 0;
      newPids.length = 0;
      seenNewPids.clear();
      backCount = 0;
    },
    onHeader: (hdr) => {
      currHeader = hdr;
      currPidIdx = findHeaderIdx(currHeader, "PartID");
    },
    onRow: (r) => {
      if (!r || r.length === 0) return;
      totalCurr++;
      const pid = currPidIdx >= 0 && currPidIdx < r.length ? normKey(r[currPidIdx]) : "";
      if (pid && prevPids.has(pid)) {
        backCount++;
      } else {
        newRows.push(r);
        if (pid && !seenNewPids.has(pid)) {
          seenNewPids.add(pid);
          newPids.push(pid);
        }
      }
    }
  });
  if (currHeader.length === 0) throw new Error("Current Week file is empty.");
  if (currPidIdx < 0) throw new Error("Column 'PartID' not found in Current Week file.");
  progCb(70);
  const safeBase = config.outputBaseName.replace(/[^a-zA-Z0-9._-]/g, "_") || "New_Only";
  const ext = config.outputFormat === "csv" ? ".csv" : config.outputFormat === "txt" ? ".txt" : ".xlsx";
  const mainFileName = `${safeBase}${ext}`;
  const mainOutPath = path.join(outDir, mainFileName);
  if (ext === ".txt") {
    writeTextRowsAtomic(mainOutPath, currHeader, newRows, "	", logCb);
  } else if (ext === ".csv") {
    writeTextRowsAtomic(mainOutPath, currHeader, newRows, ",", logCb);
  } else {
    await writeXlsxStreamAtomic({
      outPath: mainOutPath,
      header: currHeader,
      rows: newRows,
      sheetName: "New_Rows",
      dateColIndices: /* @__PURE__ */ new Set(),
      logCb,
      progCb,
      progStart: 75,
      progEnd: 95
    });
  }
  const idsFileName = `${safeBase}_PartIDs.txt`;
  const idsOutPath = path.join(outDir, idsFileName);
  fs2.writeFileSync(idsOutPath, newPids.join("\n"), "utf8");
  const artifacts = [
    {
      id: "main",
      label: `New Rows (${config.outputFormat.toUpperCase()})`,
      fileName: mainFileName,
      filePath: mainOutPath,
      sizeBytes: fs2.statSync(mainOutPath).size,
      rowCount: newRows.length,
      kind: "main"
    },
    {
      id: "part_ids",
      label: "Unique New PartIDs",
      fileName: idsFileName,
      filePath: idsOutPath,
      sizeBytes: fs2.statSync(idsOutPath).size,
      rowCount: newPids.length,
      kind: "text"
    }
  ];
  const zipName = `${safeBase}_Bundle.zip`;
  const zipPath = path.join(outDir, zipName);
  await createZipBundle(zipPath, artifacts.map((a) => ({ filePath: a.filePath, fileName: a.fileName })));
  artifacts.push({
    id: "zip",
    label: "All Outputs Bundle (ZIP)",
    fileName: zipName,
    filePath: zipPath,
    sizeBytes: fs2.statSync(zipPath).size,
    kind: "zip"
  });
  progCb(100);
  const elapsedSeconds = Number(((performance.now() - tAll) / 1e3).toFixed(2));
  logCb(
    `Export New Complete in ${elapsedSeconds.toFixed(2)}s! Current: ${totalCurr.toLocaleString()} | Back: ${backCount.toLocaleString()} | New: ${newRows.length.toLocaleString()} | Unique New PartIDs: ${newPids.length.toLocaleString()}`
  );
  const previewRows = [];
  const limit = Math.min(250, newRows.length);
  for (let i = 0; i < limit; i++) {
    const r = newRows[i];
    previewRows.push({
      rowIndex: i + 1,
      partId: currPidIdx < r.length ? normKey(r[currPidIdx]) : "",
      zPart: String(r[0] ?? ""),
      zCompany: String(r[2] ?? r[1] ?? ""),
      latestCompany: String(r[2] ?? ""),
      flag: "New",
      status: String(r[14] ?? ""),
      tool: String(r[15] ?? ""),
      side: String(r[16] ?? ""),
      mapping: String(r[17] ?? ""),
      moduleName: String(r[18] ?? ""),
      finalStatusPrev: "",
      finalStatusCurr: "",
      zlc: String(r[6] ?? ""),
      sourceType: "",
      lastCheckDate: "",
      pri: String(r[7] ?? "")
    });
  }
  return {
    mode: "extract_new",
    elapsedSeconds,
    totalRows: totalCurr,
    backCount,
    newCount: newRows.length,
    uniqueNewPartIds: newPids.length,
    masterMatched: 0,
    missingInMasterCount: 0,
    excludedDoneInSummary: 0,
    monthlyMatched: 0,
    monthlyNoDate: 0,
    rangeLabel: "N/A",
    statusCounts: { done: 0, obs: 0, outScope: 0, notDoneOther: 0, notDoneSite: 0, unchanged: 0 },
    splitCounts: { dsPl: 0, needRun: 0, csRun: 0 },
    summaryRows: [],
    monthlySummaryRows: [],
    artifacts,
    previewRows
  };
}
async function runPipeline(config, outDir, logCb = () => {
}, progCb = () => {
}) {
  const tAll = performance.now();
  fs2.mkdirSync(outDir, { recursive: true });
  const today = getReferenceToday(config.clientDate);
  let currHeader = [];
  let currPidIdx = -1;
  const currData = [];
  const neededPids = /* @__PURE__ */ new Set();
  const currPidsList = [];
  await streamSheetRowsFast(config.currPath, {
    label: "Current Week",
    logCb,
    onReset: () => {
      currHeader = [];
      currPidIdx = -1;
      currData.length = 0;
      neededPids.clear();
      currPidsList.length = 0;
    },
    onHeader: (hdr) => {
      currHeader = hdr;
      currPidIdx = findHeaderIdx(currHeader, "PartID");
    },
    onRow: (r) => {
      const pid = currPidIdx >= 0 && currPidIdx < r.length ? normKey(r[currPidIdx]) : "";
      currData.push(r.length > MASTER_START_IDX ? r.slice(0, MASTER_START_IDX) : r);
      currPidsList.push(pid);
      if (pid) neededPids.add(pid);
    }
  });
  if (currHeader.length === 0) throw new Error("Current Week file is empty.");
  if (currPidIdx < 0) throw new Error("Column 'PartID' not found in Current Week file.");
  progCb(35);
  let prevHeader = [];
  let prevPidIdx = -1;
  const prevMap = /* @__PURE__ */ new Map();
  await streamSheetRowsFast(config.prevPath, {
    label: "Last Week",
    logCb,
    onReset: () => {
      prevHeader = [];
      prevPidIdx = -1;
      prevMap.clear();
    },
    onHeader: (hdr) => {
      prevHeader = hdr;
      prevPidIdx = findHeaderIdx(prevHeader, "PartID");
    },
    onRow: (r) => {
      if (prevPidIdx >= 0 && prevPidIdx < r.length) {
        const pid = normKey(r[prevPidIdx]);
        if (pid && neededPids.has(pid) && !prevMap.has(pid)) {
          prevMap.set(pid, r.length > TARGET_LEN ? r.slice(0, TARGET_LEN) : r);
        }
      }
    }
  });
  if (prevHeader.length === 0) throw new Error("Last Week file is empty.");
  if (prevPidIdx < 0) throw new Error("Column 'PartID' not found in Last Week file.");
  logCb(`Indexed ${prevMap.size.toLocaleString()} matching PartIDs from Last Week.`);
  progCb(48);
  const newNeededPids = /* @__PURE__ */ new Set();
  for (const pid of neededPids) {
    if (!prevMap.has(pid)) newNeededPids.add(pid);
  }
  const masterMap = /* @__PURE__ */ new Map();
  if (config.masterPath && newNeededPids.size > 0) {
    let masterHeader = [];
    let mPidIdxOrig = -1;
    let onlineIdx = -1;
    await streamSheetRowsFast(config.masterPath, {
      label: "Master",
      logCb,
      onReset: () => {
        masterHeader = [];
        mPidIdxOrig = -1;
        onlineIdx = -1;
        masterMap.clear();
      },
      onHeader: (hdr) => {
        masterHeader = hdr;
        mPidIdxOrig = findHeaderIdx(masterHeader, "PartID");
        onlineIdx = findHeaderIdx(masterHeader, "OnlineSource");
      },
      onRow: (r) => {
        if (mPidIdxOrig < 0 || mPidIdxOrig >= r.length) return;
        const pid = normKey(r[mPidIdxOrig]);
        if (pid && newNeededPids.has(pid) && !masterMap.has(pid)) {
          if (onlineIdx >= 0) {
            const copy = r.slice();
            while (copy.length <= onlineIdx) copy.push("");
            copy.splice(onlineIdx + 1, 0, copy[onlineIdx]);
            masterMap.set(pid, copy);
          } else {
            masterMap.set(pid, r);
          }
        }
      }
    });
    if (masterHeader.length === 0) throw new Error("Master file is empty.");
    if (mPidIdxOrig < 0) throw new Error("Column 'PartID' not found in Master file.");
    logCb(`Indexed ${masterMap.size.toLocaleString()} matching New PartIDs from Master.`);
  }
  progCb(56);
  const tMerge = performance.now();
  let outRows = new Array(currData.length);
  let backCount = 0;
  let newCount = 0;
  let masterMatched = 0;
  const missingMasterPids = [];
  const seenMissing = /* @__PURE__ */ new Set();
  for (let i = 0; i < currData.length; i++) {
    const r = currData[i];
    const pid = currPidsList[i];
    const prevR = pid ? prevMap.get(pid) : void 0;
    if (prevR !== void 0) {
      backCount++;
      outRows[i] = buildBackRow(prevR);
    } else {
      newCount++;
      const mRow = config.masterPath && pid ? masterMap.get(pid) ?? null : null;
      if (mRow !== null) {
        masterMatched++;
      } else if (config.masterPath && pid && !seenMissing.has(pid)) {
        seenMissing.add(pid);
        missingMasterPids.push(pid);
      }
      outRows[i] = buildNewRowExact(r, mRow);
    }
  }
  prevMap.clear();
  masterMap.clear();
  currData.length = 0;
  currPidsList.length = 0;
  logCb(`Merged ${outRows.length.toLocaleString()} rows in ${((performance.now() - tMerge) / 1e3).toFixed(2)}s.`);
  progCb(62);
  if (config.toolMappingPath) {
    outRows = applyToolMappingWorkbook(outRows, config.toolMappingPath, config.toolMappingMode, logCb);
  }
  progCb(65);
  outRows = await applySourcingStatusWorkbook(outRows, config.sourcingPath, config.sourcingMode, neededPids, logCb);
  outRows = applySideFromFinalStatus(outRows, today, logCb);
  progCb(69);
  if (config.extraSpecs.length > 0) {
    outRows = await applyExtraLookups(BOOK6_TEMPLATE_HEADERS, outRows, config.extraSpecs, logCb);
  }
  progCb(72);
  const statusRes = applyStatusRules(outRows, today, logCb);
  outRows = statusRes.rows;
  progCb(73);
  const { summaryRows, excludedDone } = computeSummaryRows(outRows, today);
  const gt = summaryRows[summaryRows.length - 1];
  logCb(
    `Summary (excl. Done=${excludedDone.toLocaleString()}) -> Total=${gt.totalGrand.toLocaleString()} (BACK=${gt.totalBack.toLocaleString()}, New=${gt.totalNew.toLocaleString()}) | Pri=${gt.priGrand.toLocaleString()} (BACK=${gt.priBack.toLocaleString()}, New=${gt.priNew.toLocaleString()})`
  );
  const { monthlyRows, matched: mMatched, skippedNoDate: mNoDate, rangeLabel } = computeMonthlySideSummary(
    outRows,
    today,
    config.legacyMonthsSpec,
    config.rangeFrom,
    config.rangeTo
  );
  const mGt = monthlyRows[monthlyRows.length - 1];
  logCb(
    `Monthly_Summary (NotDone|Site=${mMatched.toLocaleString()}, NoDate=${mNoDate.toLocaleString()}, Range='${rangeLabel}') -> Total=${mGt.total.toLocaleString()} | Back(LC=${mGt.backlogLc.toLocaleString()}, SRC=${mGt.backlogSrc.toLocaleString()}) | New(LC=${mGt.newAddLc.toLocaleString()}, SRC=${mGt.newAddSrc.toLocaleString()})`
  );
  const safeBase = config.outputBaseName.replace(/[^a-zA-Z0-9._-]/g, "_") || "Weekly_Report_Merged";
  const mainFileName = safeBase.toLowerCase().endsWith(".xlsx") ? safeBase : `${safeBase}.xlsx`;
  const mainOutPath = path.join(outDir, mainFileName);
  const baseNoExt = mainFileName.replace(/\.xlsx$/i, "");
  await writeXlsxStreamAtomic({
    outPath: mainOutPath,
    header: BOOK6_TEMPLATE_HEADERS,
    rows: outRows,
    sheetName: "Sheet1",
    dateColIndices: DATE_COL_INDICES,
    summaryRows,
    monthlySummaryRows: monthlyRows,
    logCb,
    progCb,
    progStart: 75,
    progEnd: 94
  });
  const artifacts = [
    {
      id: "main",
      label: "Merged Weekly Report (Sheet1 + Summary + Monthly_Summary)",
      fileName: mainFileName,
      filePath: mainOutPath,
      sizeBytes: fs2.statSync(mainOutPath).size,
      rowCount: outRows.length,
      kind: "main"
    }
  ];
  if (missingMasterPids.length > 0) {
    const missName = `${baseNoExt}_Missing_In_Master.txt`;
    const missPath = path.join(outDir, missName);
    fs2.writeFileSync(missPath, missingMasterPids.join("\n"), "utf8");
    logCb(`Missing in Master: ${missingMasterPids.length.toLocaleString()} (saved: ${missName})`);
    artifacts.push({
      id: "missing_master",
      label: "Missing in Master PartIDs",
      fileName: missName,
      filePath: missPath,
      sizeBytes: fs2.statSync(missPath).size,
      rowCount: missingMasterPids.length,
      kind: "text"
    });
  }
  const { datasets, counts: splitCounts } = buildSplitDatasets(outRows, today);
  if (config.exportSplits) {
    progCb(95);
    if (config.splitMode === "sheets_in_workbook") {
      const compName = `${baseNoExt}_Operational_Splits.xlsx`;
      const compPath = path.join(outDir, compName);
      await writeSplitWorkbookSheets(compPath, BOOK6_TEMPLATE_HEADERS, datasets, splitCounts, logCb);
      artifacts.push({
        id: "splits_wb",
        label: "Operational Splits Workbook (3 Tabs)",
        fileName: compName,
        filePath: compPath,
        sizeBytes: fs2.statSync(compPath).size,
        rowCount: splitCounts.dsPl + splitCounts.needRun + splitCounts.csRun,
        kind: "split"
      });
    } else {
      const splitLabels = {
        ds_pl: "DS & PL Not Done",
        need_run: "Need Run (Tool)",
        cs_run: "CS Run (Sourcing Side)"
      };
      await Promise.all(
        ["ds_pl", "need_run", "cs_run"].map(async (key) => {
          const ds = datasets[key];
          const fPath = path.join(outDir, ds.fileName);
          await writeXlsxStreamAtomic({
            outPath: fPath,
            header: BOOK6_TEMPLATE_HEADERS,
            rows: ds.rows,
            sheetName: ds.sheetName,
            dateColIndices: DATE_COL_INDICES
          });
          logCb(`Split file saved: ${ds.fileName} (${ds.rows.length.toLocaleString()} rows).`);
          artifacts.push({
            id: `split_${key}`,
            label: splitLabels[key],
            fileName: ds.fileName,
            filePath: fPath,
            sizeBytes: fs2.statSync(fPath).size,
            rowCount: ds.rows.length,
            kind: "split"
          });
        })
      );
    }
    const manifestName = `${baseNoExt}_Split_Manifest.txt`;
    const manifestPath = path.join(outDir, manifestName);
    const lines = [
      `Generated At: ${(/* @__PURE__ */ new Date()).toISOString()}`,
      `Source Workbook: ${mainFileName}`,
      `Export Mode: ${config.splitMode}`,
      `DS&PL Not Done rows: ${splitCounts.dsPl.toLocaleString()}`,
      `Need Run rows: ${splitCounts.needRun.toLocaleString()}`,
      `CS_Run rows: ${splitCounts.csRun.toLocaleString()}`,
      "Files:",
      ...artifacts.filter((a) => a.kind === "split").map((a) => `  - ${a.fileName}`)
    ];
    fs2.writeFileSync(manifestPath, lines.join("\n") + "\n", "utf8");
    artifacts.push({
      id: "manifest",
      label: "Split Manifest",
      fileName: manifestName,
      filePath: manifestPath,
      sizeBytes: fs2.statSync(manifestPath).size,
      kind: "text"
    });
  }
  progCb(98);
  const zipName = `${baseNoExt}_All_Outputs.zip`;
  const zipPath = path.join(outDir, zipName);
  await createZipBundle(zipPath, artifacts.map((a) => ({ filePath: a.filePath, fileName: a.fileName })));
  artifacts.push({
    id: "zip",
    label: "All Outputs Bundle (ZIP)",
    fileName: zipName,
    filePath: zipPath,
    sizeBytes: fs2.statSync(zipPath).size,
    kind: "zip"
  });
  progCb(100);
  const elapsedSeconds = Number(((performance.now() - tAll) / 1e3).toFixed(2));
  logCb(
    `Completed in ${elapsedSeconds.toFixed(2)}s! Total Rows: ${(backCount + newCount).toLocaleString()} | Back: ${backCount.toLocaleString()} | New: ${newCount.toLocaleString()} | Master Matched: ${masterMatched.toLocaleString()}`
  );
  const previewLimit = Math.min(300, outRows.length);
  const previewRows = new Array(previewLimit);
  for (let i = 0; i < previewLimit; i++) {
    previewRows[i] = buildPreviewRow(outRows[i], i + 1);
  }
  const metrics = {
    mode: "merge",
    elapsedSeconds,
    totalRows: backCount + newCount,
    backCount,
    newCount,
    masterMatched,
    missingInMasterCount: missingMasterPids.length,
    excludedDoneInSummary: excludedDone,
    monthlyMatched: mMatched,
    monthlyNoDate: mNoDate,
    rangeLabel,
    statusCounts: statusRes.counts,
    splitCounts,
    summaryRows,
    monthlySummaryRows: monthlyRows,
    artifacts,
    previewRows
  };
  return { metrics, outRows, today };
}

// server/worker.ts
function formatIsoDay(val) {
  const cd = parseDateValue(val);
  if (!cd) return String(val ?? "");
  return `${String(cd.y).padStart(4, "0")}-${String(cd.m).padStart(2, "0")}-${String(cd.d).padStart(2, "0")}`;
}
function toCompactPreview(r, rowIndex) {
  return {
    rowIndex,
    partId: normKey(r[PART_ID_COL_IDX]),
    zPart: String(r[0] ?? ""),
    zCompany: String(r[ZCOMP_COL_IDX] ?? ""),
    latestCompany: String(r[LATEST_COMP_IDX] ?? ""),
    flag: String(r[FLAG_IDX] ?? ""),
    status: String(r[STATUS_COL_IDX] ?? ""),
    tool: String(r[TOOL_COL_IDX] ?? ""),
    side: String(r[SIDE_COL_IDX] ?? ""),
    mapping: String(r[MAPPING_COL_IDX] ?? ""),
    moduleName: String(r[MODULE_COL_IDX] ?? ""),
    finalStatusPrev: String(r[FINAL_STATUS_1_IDX] ?? ""),
    finalStatusCurr: String(r[FINAL_STATUS_2_IDX] ?? ""),
    zlc: String(r[ZLC_COL_IDX] ?? ""),
    sourceType: String(r[SOURCE_TYPE_IDX] ?? ""),
    lastCheckDate: formatIsoDay(r[LAST_CHECK_IDX]),
    pri: String(r[PRI_COL_IDX] ?? "")
  };
}
function writeRowCacheNdjson(cachePath, outRows) {
  const fd = fs3.openSync(cachePath, "w");
  try {
    const chunk = [];
    for (let i = 0; i < outRows.length; i++) {
      chunk.push(JSON.stringify(toCompactPreview(outRows[i], i + 1)) + "\n");
      if (chunk.length >= 2e3) {
        fs3.writeSync(fd, chunk.join(""));
        chunk.length = 0;
      }
    }
    if (chunk.length > 0) fs3.writeSync(fd, chunk.join(""));
  } finally {
    fs3.closeSync(fd);
  }
}
async function main() {
  const port = parentPort;
  if (!port) throw new Error("Worker must run with parentPort");
  const payload = workerData;
  const logCb = (message) => {
    port.postMessage({ type: "log", message });
  };
  const progCb = (progress) => {
    port.postMessage({ type: "progress", progress: Math.round(progress) });
  };
  if (payload.mode === "extract_new") {
    const metrics = await runExtractNew(payload.config, payload.outDir, logCb, progCb);
    port.postMessage({ type: "done", metrics });
  } else {
    const res = await runPipeline(payload.config, payload.outDir, logCb, progCb);
    const cachePath = path2.join(payload.outDir, "_rows_cache.ndjson");
    writeRowCacheNdjson(cachePath, res.outRows);
    port.postMessage({
      type: "done",
      metrics: res.metrics,
      rowCachePath: cachePath,
      today: res.today
    });
  }
}
main().catch((err) => {
  const message = err instanceof Error ? err.message : String(err);
  parentPort?.postMessage({ type: "error", message });
  process.exit(1);
});
