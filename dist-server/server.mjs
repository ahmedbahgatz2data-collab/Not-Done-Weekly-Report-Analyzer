// server.ts
import express from "express";
import fs2 from "fs";
import os from "os";
import path2 from "path";
import readline from "readline";
import crypto from "crypto";
import { EventEmitter } from "events";
import { Worker } from "worker_threads";
import { fileURLToPath } from "url";
import { ZipArchive as ZipArchive3 } from "archiver";

// server/pipeline.ts
import XLSX from "xlsx";
import { ZipArchive as ZipArchive2 } from "archiver";

// server/fastXlsx.ts
import { ZipArchive } from "archiver";
var EXCEL_EPOCH_MS = Date.UTC(1899, 11, 30);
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
var FLAG_IDX = 9;
var STATUS_COL_IDX = 14;
var SIDE_COL_IDX = 16;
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
var EXCEL_EPOCH_MS2 = Date.UTC(1899, 11, 30);
var MS_PER_DAY = 864e5;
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
function makeCalDate(y, m, d, hh = 0, mm = 0, ss = 0) {
  if (m < 1 || m > 12 || d < 1 || d > 31 || y < 1900 || y > 2100) return null;
  const dt = new Date(Date.UTC(y, m - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() + 1 !== m || dt.getUTCDate() !== d) return null;
  return { y, m, d, hh, mm, ss, dayNum: Math.floor(dt.getTime() / MS_PER_DAY) };
}
function parseExcelSerialDate(num) {
  if (!Number.isFinite(num) || num < 2e4 || num > 6e4) return null;
  const days = Math.floor(num);
  const ms = EXCEL_EPOCH_MS2 + days * MS_PER_DAY;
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
  return { y, m, d, hh, mm, ss, dayNum: Math.floor(Date.UTC(y, m - 1, d) / MS_PER_DAY) };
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
function formatMdy(today) {
  return `${String(today.m).padStart(2, "0")}/${String(today.d).padStart(2, "0")}/${today.y}`;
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

// server/sampleData.ts
import fs from "fs";
import path from "path";
import XLSX2 from "xlsx";
function isoDateOffset(daysOffset) {
  const dt = new Date(Date.now() + daysOffset * 864e5);
  const y = dt.getFullYear();
  const m = String(dt.getMonth() + 1).padStart(2, "0");
  const d = String(dt.getDate()).padStart(2, "0");
  return `${y}-${m}-${d}`;
}
function generateDemoWorkbooks(targetDir) {
  fs.mkdirSync(targetDir, { recursive: true });
  const companies = [
    { z: "Texas Instruments", latest: "Texas Instruments Inc.", mapping: "Website (Auto)", mod: "ti_scraper_v3", tool: "Tool" },
    { z: "Analog Devices", latest: "Analog Devices Inc.", mapping: "Website (Config)", mod: "adi_spider", tool: "Tool" },
    { z: "STMicroelectronics", latest: "STMicroelectronics NV", mapping: "Website (Manual)", mod: "st_manual", tool: "Manual" },
    { z: "Microchip Tech", latest: "Microchip Technology", mapping: "Website (No config)", mod: "0", tool: "Manual" },
    { z: "Infineon Tech", latest: "Infineon Technologies AG", mapping: "Website (Auto)", mod: "infineon_bot", tool: "Tool" },
    { z: "NXP Semiconductors", latest: "NXP Semiconductors NV", mapping: "Distributor Feed", mod: "nxp_feed", tool: "Tool" }
  ];
  const sourceTypes = ["Website", "Website", "Website", "Datasheet", "Part List", "Other Document", "PCN", "Contact"];
  const finalStatuses = [
    "Found",
    "In Progress",
    "Failed Block",
    "Wrong Module Name",
    "Broken & NotFound",
    "Erorr & Output Pattern",
    "PDF",
    "",
    ""
  ];
  const totalPrev = 1800;
  const totalCurr = 2400;
  const overlapStart = 401;
  const prevAoA = [BOOK6_TEMPLATE_HEADERS];
  for (let i = 1; i <= totalPrev; i++) {
    const pid = 1e5 + i;
    const comp = companies[i % companies.length];
    const st = sourceTypes[i % sourceTypes.length];
    const isObs = i % 19 === 0;
    const daysAgo = i % 90 + 1;
    const row = new Array(80).fill("");
    row[0] = `ZP-${pid}`;
    row[1] = comp.z;
    row[2] = comp.latest;
    row[3] = i % 2 === 0 ? "Power ICs" : "Microcontrollers";
    row[5] = pid;
    row[6] = isObs ? "Obsolete" : "Active";
    row[7] = i % 3 === 0 ? 1 : "";
    row[9] = "New";
    row[15] = comp.tool;
    row[16] = i % 2 === 0 ? "LC0112" : "SRC0112";
    row[17] = comp.mapping;
    row[18] = comp.mod;
    row[21] = finalStatuses[i % finalStatuses.length];
    row[22] = row[21] ? `Prev note for ${pid}` : "";
    row[24] = pid;
    row[25] = `MFR-${pid}`;
    row[26] = comp.z;
    row[27] = comp.latest;
    row[29] = isObs ? "Obsolete" : "Active";
    row[35] = st;
    row[37] = `https://vendor.example.com/part/${pid}`;
    row[38] = `https://vendor.example.com/part/${pid}`;
    row[41] = isoDateOffset(-daysAgo);
    prevAoA.push(row);
  }
  const currHeaders = BOOK6_TEMPLATE_HEADERS.slice(0, 24);
  const currAoA = [currHeaders];
  for (let i = overlapStart; i < overlapStart + totalCurr; i++) {
    const pid = 1e5 + i;
    const comp = companies[i % companies.length];
    const row = new Array(24).fill("");
    row[0] = `ZP-${pid}`;
    row[1] = comp.z;
    row[2] = comp.latest;
    row[3] = i % 2 === 0 ? "Power ICs" : "Microcontrollers";
    row[5] = pid;
    row[6] = i % 19 === 0 ? "Obsolete" : "Active";
    row[7] = i % 3 === 0 ? 1 : "";
    currAoA.push(row);
  }
  const masterHeaders = [
    ...BOOK6_TEMPLATE_HEADERS.slice(24, 38),
    ...BOOK6_TEMPLATE_HEADERS.slice(39)
  ];
  const masterAoA = [masterHeaders];
  for (let i = totalPrev + 1; i < overlapStart + totalCurr - 35; i++) {
    const pid = 1e5 + i;
    const comp = companies[i % companies.length];
    const st = sourceTypes[i % sourceTypes.length];
    const isObs = i % 17 === 0;
    const daysAgo = i % 120 + 1;
    const row = new Array(masterHeaders.length).fill("");
    row[0] = pid;
    row[1] = `MFR-${pid}`;
    row[2] = comp.z;
    row[3] = comp.latest;
    row[5] = isObs ? "Obsolete" : "Active";
    row[11] = st;
    row[13] = `https://master.example.com/p/${pid}`;
    row[16] = isoDateOffset(-daysAgo);
    masterAoA.push(row);
  }
  const toolFalgAoA = [["LatestCompany", "Tool_Flag"]];
  const mappingAoA = [["ZCompanyName", "Mapping", "Module Name"]];
  for (const c of companies) {
    toolFalgAoA.push([c.latest, c.tool]);
    mappingAoA.push([c.z, c.mapping, c.mod]);
  }
  const sourcingAoA = [["PartID", "ZPart", "Final Status", "Comment"]];
  for (let i = overlapStart; i < overlapStart + totalCurr; i += 4) {
    const pid = 1e5 + i;
    const fs3 = finalStatuses[i % finalStatuses.length];
    if (fs3) {
      sourcingAoA.push([pid, `ZP-${pid}`, fs3, `Checked ${isoDateOffset(0)}`]);
    }
  }
  const writeWb = (name, sheets) => {
    const wb = XLSX2.utils.book_new();
    for (const s of sheets) {
      const ws = XLSX2.utils.aoa_to_sheet(s.data);
      XLSX2.utils.book_append_sheet(wb, ws, s.name);
    }
    const p = path.join(targetDir, name);
    XLSX2.writeFile(wb, p);
    return p;
  };
  return {
    prevPath: writeWb("Demo_Last_Week.xlsx", [{ name: "Sheet1", data: prevAoA }]),
    currPath: writeWb("Demo_Current_Week.xlsx", [{ name: "Sheet1", data: currAoA }]),
    masterPath: writeWb("Demo_Master.xlsx", [{ name: "Master", data: masterAoA }]),
    toolMappingPath: writeWb("Demo_Tool_Mapping.xlsx", [
      { name: "Tool Falg", data: toolFalgAoA },
      { name: "Mapping", data: mappingAoA }
    ]),
    sourcingPath: writeWb("Demo_Sourcing_Status.xlsx", [{ name: "CS_Run", data: sourcingAoA }])
  };
}

// server.ts
var __filename = fileURLToPath(import.meta.url);
var __dirname = path2.dirname(__filename);
var JOBS_ROOT = path2.join(os.tmpdir(), "not_done_analyzer_jobs");
var UPLOADS_ROOT = path2.join(os.tmpdir(), "not_done_analyzer_uploads");
fs2.mkdirSync(JOBS_ROOT, { recursive: true });
fs2.mkdirSync(UPLOADS_ROOT, { recursive: true });
var uploadSessions = /* @__PURE__ */ new Map();
var jobs = /* @__PURE__ */ new Map();
function cleanupOldState() {
  const cutoff = Date.now() - 2 * 60 * 60 * 1e3;
  for (const [id, job] of jobs.entries()) {
    if (job.createdAt < cutoff && job.status !== "running") {
      jobs.delete(id);
      try {
        fs2.rmSync(job.outDir, { recursive: true, force: true });
      } catch {
      }
    }
  }
  for (const [id, sess] of uploadSessions.entries()) {
    if (sess.createdAt < cutoff) {
      uploadSessions.delete(id);
      try {
        fs2.rmSync(sess.dir, { recursive: true, force: true });
      } catch {
      }
    }
  }
}
setInterval(cleanupOldState, 15 * 60 * 1e3).unref();
function createJob() {
  const id = crypto.randomUUID();
  const baseDir = path2.join(JOBS_ROOT, id);
  const uploadDir = path2.join(baseDir, "uploads");
  const outDir = path2.join(baseDir, "outputs");
  fs2.mkdirSync(uploadDir, { recursive: true });
  fs2.mkdirSync(outDir, { recursive: true });
  const job = {
    id,
    createdAt: Date.now(),
    status: "running",
    progress: 0,
    logs: [],
    outDir: baseDir,
    emitter: new EventEmitter()
  };
  job.emitter.setMaxListeners(20);
  jobs.set(id, job);
  return { job, uploadDir, outDir };
}
function emitJobEvent(job, ev) {
  if (ev.type === "log" && ev.message) {
    job.logs.push(ev.message);
  } else if (ev.type === "progress" && typeof ev.progress === "number") {
    job.progress = ev.progress;
  }
  job.emitter.emit("event", ev);
}
function spawnPipelineWorker(job, mode, config, outDir) {
  const bundledWorker = [
    path2.resolve(__dirname, "server", "worker.mjs"),
    path2.resolve(__dirname, "worker.mjs")
  ].find((p) => fs2.existsSync(p));
  const workerPath = bundledWorker ?? path2.resolve(__dirname, "server", "worker.ts");
  const worker = new Worker(workerPath, {
    workerData: { mode, config, outDir },
    execArgv: [],
    resourceLimits: { maxOldGenerationSizeMb: 3200 }
  });
  worker.on("message", (msg) => {
    if (msg.type === "log" && msg.message) {
      emitJobEvent(job, { type: "log", message: msg.message });
    } else if (msg.type === "progress" && typeof msg.progress === "number") {
      emitJobEvent(job, { type: "progress", progress: msg.progress });
    } else if (msg.type === "done" && msg.metrics) {
      job.status = "done";
      job.progress = 100;
      job.metrics = msg.metrics;
      job.rowCachePath = msg.rowCachePath;
      job.today = msg.today;
      emitJobEvent(job, { type: "done", progress: 100, metrics: msg.metrics });
    } else if (msg.type === "error") {
      const errTxt = msg.message || "Worker failed";
      job.status = "error";
      job.error = errTxt;
      emitJobEvent(job, { type: "log", message: `ERROR: ${errTxt}` });
      emitJobEvent(job, { type: "error", message: errTxt });
    }
  });
  worker.on("error", (err) => {
    if (job.status === "running") {
      const errTxt = err.message || String(err);
      job.status = "error";
      job.error = errTxt;
      emitJobEvent(job, { type: "log", message: `ERROR: ${errTxt}` });
      emitJobEvent(job, { type: "error", message: errTxt });
    }
  });
  worker.on("exit", (code) => {
    if (code !== 0 && job.status === "running") {
      const errTxt = `Processing worker exited unexpectedly (code ${code}).`;
      job.status = "error";
      job.error = errTxt;
      emitJobEvent(job, { type: "log", message: `ERROR: ${errTxt}` });
      emitJobEvent(job, { type: "error", message: errTxt });
    }
  });
}
async function readPreviewRowsFromCache(cachePath, filter) {
  const rl = readline.createInterface({
    input: fs2.createReadStream(cachePath, { encoding: "utf8" }),
    crlfDelay: Infinity
  });
  const rows = [];
  let totalMatched = 0;
  for await (const line of rl) {
    if (!line) continue;
    const r = JSON.parse(line);
    if (filter.flag !== "ALL" && r.flag.toLowerCase() !== filter.flag.toLowerCase()) continue;
    if (filter.status !== "ALL" && r.status.toLowerCase() !== filter.status.toLowerCase()) continue;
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
async function recalcMonthlyFromCache(cachePath, today, legacySpec, rangeFrom, rangeTo) {
  const rl = readline.createInterface({
    input: fs2.createReadStream(cachePath, { encoding: "utf8" }),
    crlfDelay: Infinity
  });
  const compactRows = [];
  for await (const line of rl) {
    if (!line) continue;
    const r = JSON.parse(line);
    if (r.status.trim().toLowerCase() !== "notdone|site") continue;
    const row = new Array(LAST_CHECK_IDX + 1).fill("");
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
  app.post(
    "/api/uploads/chunk",
    express.raw({ type: "application/octet-stream", limit: "16mb" }),
    (req, res) => {
      const sessionId = String(req.query.sessionId || "");
      const field = String(req.query.field || "").replace(/[^a-zA-Z0-9_-]/g, "");
      const fileName = String(req.query.fileName || "file.xlsx");
      const chunkIndex = Number(req.query.chunkIndex);
      const totalChunks = Number(req.query.totalChunks);
      const offset = Number(req.query.offset);
      const uploadToken = String(req.query.uploadToken || "default");
      const sess = uploadSessions.get(sessionId);
      if (!sess) {
        res.status(404).json({ error: "Upload session expired or not found." });
        return;
      }
      if (!field || !Number.isInteger(chunkIndex) || chunkIndex < 0 || !Number.isInteger(totalChunks) || totalChunks <= 0 || !Number.isFinite(offset) || offset < 0) {
        res.status(400).json({ error: "Invalid chunk parameters." });
        return;
      }
      const buf = Buffer.isBuffer(req.body) ? req.body : Buffer.alloc(0);
      const safeName = path2.basename(fileName).replace(/[^a-zA-Z0-9._-]/g, "_");
      const partPath = path2.join(sess.dir, `${field}__${uploadToken}.part`);
      const finalPath = path2.join(sess.dir, `${field}__${safeName}`);
      let pending = sess.pending.get(field);
      if (!pending || pending.uploadToken !== uploadToken) {
        pending = { uploadToken, partPath, totalChunks, received: /* @__PURE__ */ new Set() };
        sess.pending.set(field, pending);
      }
      const fd = fs2.openSync(partPath, fs2.existsSync(partPath) ? "r+" : "w+");
      try {
        let written = 0;
        while (written < buf.length) {
          written += fs2.writeSync(fd, buf, written, buf.length - written, offset + written);
        }
      } finally {
        fs2.closeSync(fd);
      }
      pending.received.add(chunkIndex);
      if (pending.received.size >= totalChunks) {
        fs2.renameSync(partPath, finalPath);
        sess.pending.delete(field);
        const sizeBytes = fs2.statSync(finalPath).size;
        sess.files.set(field, {
          field,
          originalName: fileName,
          filePath: finalPath,
          sizeBytes
        });
        res.json({ ok: true, completed: true, sizeBytes });
        return;
      }
      res.json({ ok: true, completed: false, chunkIndex });
    }
  );
  app.use(express.json({ limit: "4mb" }));
  app.get("/api/health", (_req, res) => {
    res.json({ ok: true, templateCols: BOOK6_TEMPLATE_HEADERS.length });
  });
  app.post("/api/uploads/init", (_req, res) => {
    const id = crypto.randomUUID();
    const dir = path2.join(UPLOADS_ROOT, id);
    fs2.mkdirSync(dir, { recursive: true });
    uploadSessions.set(id, { id, createdAt: Date.now(), dir, files: /* @__PURE__ */ new Map(), pending: /* @__PURE__ */ new Map() });
    res.json({ sessionId: id });
  });
  app.post("/api/jobs/merge", (req, res) => {
    const sessionId = String(req.body?.sessionId || "");
    const sess = uploadSessions.get(sessionId);
    if (!sess) {
      res.status(400).json({ error: "Upload session not found. Please re-select files and try again." });
      return;
    }
    const prevFile = sess.files.get("prevFile");
    const currFile = sess.files.get("currFile");
    if (!prevFile || !currFile) {
      res.status(400).json({ error: "Both Last Week and Current Week files are required." });
      return;
    }
    const masterFile = sess.files.get("masterFile");
    const toolFile = sess.files.get("toolMappingFile");
    const sourcingFile = sess.files.get("sourcingFile");
    const extraMeta = Array.isArray(req.body?.extraMeta) ? req.body.extraMeta : [];
    const extraSpecs = [];
    for (const m of extraMeta) {
      const f = sess.files.get(String(m.fileField || ""));
      if (f) {
        extraSpecs.push({
          priority: Number(m.priority) || 1,
          fileField: f.field,
          fileName: f.originalName,
          filePath: f.filePath,
          keyCol: String(m.keyCol || "PartID").trim(),
          mode: m.mode === "overwrite" ? "overwrite" : "fill_blanks"
        });
      }
    }
    const { job, outDir } = createJob();
    const defaultBase = `${path2.parse(currFile.originalName).name}_Merged`;
    const outputBaseName = String(req.body?.outputBaseName || "").trim() || defaultBase;
    const config = {
      prevPath: prevFile.filePath,
      currPath: currFile.filePath,
      masterPath: masterFile?.filePath,
      toolMappingPath: toolFile?.filePath,
      toolMappingMode: req.body?.toolMode === "overwrite" ? "overwrite" : "fill_blanks",
      sourcingPath: sourcingFile?.filePath,
      sourcingMode: req.body?.sourcingMode === "fill_blanks" ? "fill_blanks" : "replace_all",
      outputBaseName,
      extraSpecs,
      rangeFrom: String(req.body?.rangeFrom || ""),
      rangeTo: String(req.body?.rangeTo || ""),
      legacyMonthsSpec: String(req.body?.legacyMonthsSpec || ""),
      exportSplits: req.body?.exportSplits !== false,
      splitMode: req.body?.splitMode === "sheets_in_workbook" ? "sheets_in_workbook" : "separate_files",
      clientDate: String(req.body?.clientDate || "")
    };
    res.json({ jobId: job.id });
    spawnPipelineWorker(job, "merge", config, outDir);
  });
  app.post("/api/jobs/extract-new", (req, res) => {
    const sessionId = String(req.body?.sessionId || "");
    const sess = uploadSessions.get(sessionId);
    if (!sess) {
      res.status(400).json({ error: "Upload session not found. Please re-select files and try again." });
      return;
    }
    const prevFile = sess.files.get("prevFile");
    const currFile = sess.files.get("currFile");
    if (!prevFile || !currFile) {
      res.status(400).json({ error: "Both Last Week and Current Week files are required." });
      return;
    }
    const { job, outDir } = createJob();
    const defaultBase = `${path2.parse(currFile.originalName).name}_New_Only`;
    const outputBaseName = String(req.body?.outputBaseName || "").trim() || defaultBase;
    const fmt = req.body?.outputFormat === "csv" ? "csv" : req.body?.outputFormat === "txt" ? "txt" : "xlsx";
    const config = {
      prevPath: prevFile.filePath,
      currPath: currFile.filePath,
      outputBaseName,
      outputFormat: fmt
    };
    res.json({ jobId: job.id });
    spawnPipelineWorker(job, "extract_new", config, outDir);
  });
  const checkDesktopSecret = (req, res) => {
    if (process.env.DESKTOP_MODE !== "1" || !process.env.DESKTOP_SECRET) {
      res.status(403).json({ error: "Local disk paths are only enabled in Desktop mode." });
      return false;
    }
    if (req.headers["x-desktop-token"] !== process.env.DESKTOP_SECRET) {
      res.status(403).json({ error: "Invalid desktop token." });
      return false;
    }
    return true;
  };
  app.post("/api/jobs/merge-local", (req, res) => {
    if (!checkDesktopSecret(req, res)) return;
    const prevPath = String(req.body?.prevPath || "");
    const currPath = String(req.body?.currPath || "");
    if (!prevPath || !currPath || !fs2.existsSync(prevPath) || !fs2.existsSync(currPath)) {
      res.status(400).json({ error: "Both Last Week and Current Week local file paths must exist." });
      return;
    }
    const masterPath = req.body?.masterPath && fs2.existsSync(String(req.body.masterPath)) ? String(req.body.masterPath) : void 0;
    const toolMappingPath = req.body?.toolMappingPath && fs2.existsSync(String(req.body.toolMappingPath)) ? String(req.body.toolMappingPath) : void 0;
    const sourcingPath = req.body?.sourcingPath && fs2.existsSync(String(req.body.sourcingPath)) ? String(req.body.sourcingPath) : void 0;
    const extraMeta = Array.isArray(req.body?.extraMeta) ? req.body.extraMeta : [];
    const extraSpecs = [];
    for (const m of extraMeta) {
      const p = String(m.filePath || "");
      if (p && fs2.existsSync(p)) {
        extraSpecs.push({
          priority: Number(m.priority) || 1,
          fileField: String(m.fileField || ""),
          fileName: path2.basename(p),
          filePath: p,
          keyCol: String(m.keyCol || "PartID").trim(),
          mode: m.mode === "overwrite" ? "overwrite" : "fill_blanks"
        });
      }
    }
    const { job, outDir } = createJob();
    const customOutDir = String(req.body?.customOutDir || "").trim();
    const effectiveOutDir = customOutDir && fs2.existsSync(customOutDir) ? customOutDir : outDir;
    const defaultBase = `${path2.parse(currPath).name}_Merged`;
    const outputBaseName = String(req.body?.outputBaseName || "").trim() || defaultBase;
    const config = {
      prevPath,
      currPath,
      masterPath,
      toolMappingPath,
      toolMappingMode: req.body?.toolMode === "overwrite" ? "overwrite" : "fill_blanks",
      sourcingPath,
      sourcingMode: req.body?.sourcingMode === "fill_blanks" ? "fill_blanks" : "replace_all",
      outputBaseName,
      extraSpecs,
      rangeFrom: String(req.body?.rangeFrom || ""),
      rangeTo: String(req.body?.rangeTo || ""),
      legacyMonthsSpec: String(req.body?.legacyMonthsSpec || ""),
      exportSplits: req.body?.exportSplits !== false,
      splitMode: req.body?.splitMode === "sheets_in_workbook" ? "sheets_in_workbook" : "separate_files",
      clientDate: String(req.body?.clientDate || "")
    };
    res.json({ jobId: job.id, outDir: effectiveOutDir });
    spawnPipelineWorker(job, "merge", config, effectiveOutDir);
  });
  app.post("/api/jobs/extract-new-local", (req, res) => {
    if (!checkDesktopSecret(req, res)) return;
    const prevPath = String(req.body?.prevPath || "");
    const currPath = String(req.body?.currPath || "");
    if (!prevPath || !currPath || !fs2.existsSync(prevPath) || !fs2.existsSync(currPath)) {
      res.status(400).json({ error: "Both Last Week and Current Week local file paths must exist." });
      return;
    }
    const { job, outDir } = createJob();
    const customOutDir = String(req.body?.customOutDir || "").trim();
    const effectiveOutDir = customOutDir && fs2.existsSync(customOutDir) ? customOutDir : outDir;
    const defaultBase = `${path2.parse(currPath).name}_New_Only`;
    const outputBaseName = String(req.body?.outputBaseName || "").trim() || defaultBase;
    const fmt = req.body?.outputFormat === "csv" ? "csv" : req.body?.outputFormat === "txt" ? "txt" : "xlsx";
    const config = {
      prevPath,
      currPath,
      outputBaseName,
      outputFormat: fmt
    };
    res.json({ jobId: job.id, outDir: effectiveOutDir });
    spawnPipelineWorker(job, "extract_new", config, effectiveOutDir);
  });
  app.get("/api/desktop/kit.zip", (_req, res) => {
    const appRoot = fs2.existsSync(path2.join(__dirname, "package.json")) ? __dirname : path2.resolve(__dirname, "..");
    res.setHeader("Content-Type", "application/zip");
    res.setHeader("Content-Disposition", 'attachment; filename="Not_Done_Weekly_Report_Analyzer_Desktop_Kit.zip"');
    const archive = new ZipArchive3({ zlib: { level: 6 } });
    archive.on("error", (err) => {
      if (!res.headersSent) res.status(500).json({ error: err.message });
      else res.end();
    });
    archive.pipe(res);
    const includeFiles = [
      "package.json",
      "tsconfig.json",
      "vite.config.ts",
      "index.html",
      "metadata.json",
      "server.ts",
      "Run-Desktop.bat",
      "Build-Desktop-EXE.bat",
      ".env.example",
      ".npmrc"
    ];
    for (const f of includeFiles) {
      const full = path2.join(appRoot, f);
      if (fs2.existsSync(full)) archive.file(full, { name: f });
    }
    for (const dirName of ["src", "server", "electron", "scripts", "dist", "dist-server", ".github"]) {
      const fullDir = path2.join(appRoot, dirName);
      if (fs2.existsSync(fullDir)) archive.directory(fullDir, dirName);
    }
    archive.finalize();
  });
  app.post("/api/jobs/demo", (req, res) => {
    const { job, uploadDir, outDir } = createJob();
    res.json({ jobId: job.id });
    setImmediate(() => {
      try {
        emitJobEvent(job, { type: "log", message: "Generating synthetic weekly workbooks (2,400 current parts)..." });
        const demo = generateDemoWorkbooks(uploadDir);
        const config = {
          prevPath: demo.prevPath,
          currPath: demo.currPath,
          masterPath: demo.masterPath,
          toolMappingPath: demo.toolMappingPath,
          toolMappingMode: req.body?.toolMode === "overwrite" ? "overwrite" : "fill_blanks",
          sourcingPath: demo.sourcingPath,
          sourcingMode: req.body?.sourcingMode === "fill_blanks" ? "fill_blanks" : "replace_all",
          outputBaseName: "Demo_Weekly_Report_Merged",
          extraSpecs: [],
          rangeFrom: String(req.body?.rangeFrom || ""),
          rangeTo: String(req.body?.rangeTo || ""),
          legacyMonthsSpec: "",
          exportSplits: req.body?.exportSplits !== false,
          splitMode: req.body?.splitMode === "sheets_in_workbook" ? "sheets_in_workbook" : "separate_files",
          clientDate: String(req.body?.clientDate || "")
        };
        spawnPipelineWorker(job, "merge", config, outDir);
      } catch (err) {
        const msg = err instanceof Error ? err.message : String(err);
        job.status = "error";
        job.error = msg;
        emitJobEvent(job, { type: "log", message: `ERROR: ${msg}` });
        emitJobEvent(job, { type: "error", message: msg });
      }
    });
  });
  app.get("/api/jobs/:jobId/events", (req, res) => {
    const job = jobs.get(req.params.jobId);
    if (!job) {
      res.status(404).json({ error: "Job not found" });
      return;
    }
    res.setHeader("Content-Type", "text/event-stream");
    res.setHeader("Cache-Control", "no-cache");
    res.setHeader("Connection", "keep-alive");
    res.flushHeaders();
    const send = (ev) => {
      res.write(`data: ${JSON.stringify(ev)}

`);
    };
    for (const msg of job.logs) send({ type: "log", message: msg });
    send({ type: "progress", progress: job.progress });
    if (job.status === "done" && job.metrics) {
      send({ type: "done", progress: 100, metrics: job.metrics });
      res.end();
      return;
    }
    if (job.status === "error") {
      send({ type: "error", message: job.error || "Unknown error" });
      res.end();
      return;
    }
    const heartbeat = setInterval(() => {
      res.write(": keepalive\n\n");
    }, 5e3);
    const listener = (ev) => {
      send(ev);
      if (ev.type === "done" || ev.type === "error") {
        cleanup();
        res.end();
      }
    };
    const cleanup = () => {
      clearInterval(heartbeat);
      job.emitter.off("event", listener);
    };
    job.emitter.on("event", listener);
    req.on("close", cleanup);
  });
  app.post("/api/jobs/:jobId/recalc-monthly", async (req, res) => {
    const job = jobs.get(req.params.jobId);
    if (!job || !job.rowCachePath || !job.today || !fs2.existsSync(job.rowCachePath)) {
      res.status(404).json({ error: "Job row cache unavailable." });
      return;
    }
    const rangeFrom = String(req.body?.rangeFrom || "");
    const rangeTo = String(req.body?.rangeTo || "");
    const legacySpec = String(req.body?.legacyMonthsSpec || "");
    const result = await recalcMonthlyFromCache(job.rowCachePath, job.today, legacySpec, rangeFrom, rangeTo);
    res.json(result);
  });
  app.get("/api/jobs/:jobId/rows", async (req, res) => {
    const job = jobs.get(req.params.jobId);
    if (!job) {
      res.status(404).json({ error: "Job not found" });
      return;
    }
    const search = String(req.query.search || "").trim().toLowerCase();
    const flag = String(req.query.flag || "ALL");
    const status = String(req.query.status || "ALL");
    const offset = Math.max(0, Number(req.query.offset) || 0);
    const limit = Math.min(200, Math.max(10, Number(req.query.limit) || 50));
    if (!job.rowCachePath || !fs2.existsSync(job.rowCachePath)) {
      const source = job.metrics?.previewRows ?? [];
      const filtered = source.filter((r) => {
        if (flag !== "ALL" && r.flag.toLowerCase() !== flag.toLowerCase()) return false;
        if (status !== "ALL" && r.status.toLowerCase() !== status.toLowerCase()) return false;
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
  app.get("/api/jobs/:jobId/download/:artifactId", (req, res) => {
    const job = jobs.get(req.params.jobId);
    if (!job || !job.metrics) {
      res.status(404).json({ error: "Job or metrics not found" });
      return;
    }
    const art = job.metrics.artifacts.find((a) => a.id === req.params.artifactId);
    if (!art || !fs2.existsSync(art.filePath)) {
      res.status(404).json({ error: "Artifact file not found" });
      return;
    }
    res.download(art.filePath, art.fileName);
  });
  if (process.env.NODE_ENV !== "production") {
    const { createServer: createViteServer } = await import("vite");
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: "spa"
    });
    app.use(vite.middlewares);
  } else {
    const envDist = process.env.APP_DIST_DIR ? path2.resolve(process.env.APP_DIST_DIR) : "";
    const localDist = path2.resolve(__dirname, "dist");
    const parentDist = path2.resolve(__dirname, "..", "dist");
    const distDir = envDist && fs2.existsSync(envDist) ? envDist : fs2.existsSync(localDist) ? localDist : parentDist;
    app.use(express.static(distDir));
    app.get("*", (_req, res) => {
      res.sendFile(path2.join(distDir, "index.html"));
    });
  }
  const PORT = Number(process.env.PORT) || 3e3;
  const HOST = process.env.HOST || "0.0.0.0";
  app.listen(PORT, HOST, () => {
    console.log(`Server listening on http://${HOST}:${PORT}`);
  });
}
startServer().catch((err) => {
  console.error("Failed to start server:", err);
  process.exit(1);
});
