import fs from 'fs';
import path from 'path';
import XLSX from 'xlsx';
import { BOOK6_TEMPLATE_HEADERS } from './pipeline.ts';

function isoDateOffset(daysOffset: number): string {
  const dt = new Date(Date.now() + daysOffset * 86400000);
  const y = dt.getFullYear();
  const m = String(dt.getMonth() + 1).padStart(2, '0');
  const d = String(dt.getDate()).padStart(2, '0');
  return `${y}-${m}-${d}`;
}

export function generateDemoWorkbooks(targetDir: string) {
  fs.mkdirSync(targetDir, { recursive: true });

  const companies = [
    { z: 'Texas Instruments', latest: 'Texas Instruments Inc.', mapping: 'Website (Auto)', mod: 'ti_scraper_v3', tool: 'Tool' },
    { z: 'Analog Devices', latest: 'Analog Devices Inc.', mapping: 'Website (Config)', mod: 'adi_spider', tool: 'Tool' },
    { z: 'STMicroelectronics', latest: 'STMicroelectronics NV', mapping: 'Website (Manual)', mod: 'st_manual', tool: 'Manual' },
    { z: 'Microchip Tech', latest: 'Microchip Technology', mapping: 'Website (No config)', mod: '0', tool: 'Manual' },
    { z: 'Infineon Tech', latest: 'Infineon Technologies AG', mapping: 'Website (Auto)', mod: 'infineon_bot', tool: 'Tool' },
    { z: 'NXP Semiconductors', latest: 'NXP Semiconductors NV', mapping: 'Distributor Feed', mod: 'nxp_feed', tool: 'Tool' },
  ];

  const sourceTypes = ['Website', 'Website', 'Website', 'Datasheet', 'Part List', 'Other Document', 'PCN', 'Contact'];
  const finalStatuses = [
    'Found', 'In Progress', 'Failed Block', 'Wrong Module Name',
    'Broken & NotFound', 'Erorr & Output Pattern', 'PDF', '', '',
  ];

  const totalPrev = 1800;
  const totalCurr = 2400; // 1400 overlap (Back) + 1000 New
  const overlapStart = 401;

  // 1. Last Week (80 columns matching weekly report template)
  const prevAoA: unknown[][] = [BOOK6_TEMPLATE_HEADERS];
  for (let i = 1; i <= totalPrev; i++) {
    const pid = 100000 + i;
    const comp = companies[i % companies.length];
    const st = sourceTypes[i % sourceTypes.length];
    const isObs = i % 19 === 0;
    const daysAgo = (i % 90) + 1;
    const row = new Array(80).fill('');
    row[0] = `ZP-${pid}`;
    row[1] = comp.z;
    row[2] = comp.latest;
    row[3] = i % 2 === 0 ? 'Power ICs' : 'Microcontrollers';
    row[5] = pid;
    row[6] = isObs ? 'Obsolete' : 'Active';
    row[7] = i % 3 === 0 ? 1 : '';
    row[9] = 'New';
    row[15] = comp.tool;
    row[16] = i % 2 === 0 ? 'LC0112' : 'SRC0112';
    row[17] = comp.mapping;
    row[18] = comp.mod;
    row[21] = finalStatuses[i % finalStatuses.length];
    row[22] = row[21] ? `Prev note for ${pid}` : '';
    row[24] = pid;
    row[25] = `MFR-${pid}`;
    row[26] = comp.z;
    row[27] = comp.latest;
    row[29] = isObs ? 'Obsolete' : 'Active';
    row[35] = st;
    row[37] = `https://vendor.example.com/part/${pid}`;
    row[38] = `https://vendor.example.com/part/${pid}`;
    row[41] = isoDateOffset(-daysAgo);
    prevAoA.push(row);
  }

  // 2. Current Week (24 cols)
  const currHeaders = BOOK6_TEMPLATE_HEADERS.slice(0, 24);
  const currAoA: unknown[][] = [currHeaders];
  for (let i = overlapStart; i < overlapStart + totalCurr; i++) {
    const pid = 100000 + i;
    const comp = companies[i % companies.length];
    const row = new Array(24).fill('');
    row[0] = `ZP-${pid}`;
    row[1] = comp.z;
    row[2] = comp.latest;
    row[3] = i % 2 === 0 ? 'Power ICs' : 'Microcontrollers';
    row[5] = pid;
    row[6] = i % 19 === 0 ? 'Obsolete' : 'Active';
    row[7] = i % 3 === 0 ? 1 : '';
    currAoA.push(row);
  }

  // 3. Master File (starts at PartID -> Col Y after OnlineSource duplication)
  const masterHeaders = [
    ...BOOK6_TEMPLATE_HEADERS.slice(24, 38),
    ...BOOK6_TEMPLATE_HEADERS.slice(39),
  ];
  const masterAoA: unknown[][] = [masterHeaders];
  for (let i = totalPrev + 1; i < overlapStart + totalCurr - 35; i++) {
    const pid = 100000 + i;
    const comp = companies[i % companies.length];
    const st = sourceTypes[i % sourceTypes.length];
    const isObs = i % 17 === 0;
    const daysAgo = (i % 120) + 1;
    const row = new Array(masterHeaders.length).fill('');
    row[0] = pid;
    row[1] = `MFR-${pid}`;
    row[2] = comp.z;
    row[3] = comp.latest;
    row[5] = isObs ? 'Obsolete' : 'Active';
    row[11] = st;
    row[13] = `https://master.example.com/p/${pid}`;
    row[16] = isoDateOffset(-daysAgo);
    masterAoA.push(row);
  }

  // 4. Tool Mapping Workbook ('Tool Falg' & 'Mapping')
  const toolFalgAoA: unknown[][] = [['LatestCompany', 'Tool_Flag']];
  const mappingAoA: unknown[][] = [['ZCompanyName', 'Mapping', 'Module Name']];
  for (const c of companies) {
    toolFalgAoA.push([c.latest, c.tool]);
    mappingAoA.push([c.z, c.mapping, c.mod]);
  }

  // 5. Sourcing Status Workbook (CS_Run)
  const sourcingAoA: unknown[][] = [['PartID', 'ZPart', 'Final Status', 'Comment']];
  for (let i = overlapStart; i < overlapStart + totalCurr; i += 4) {
    const pid = 100000 + i;
    const fs = finalStatuses[i % finalStatuses.length];
    if (fs) {
      sourcingAoA.push([pid, `ZP-${pid}`, fs, `Checked ${isoDateOffset(0)}`]);
    }
  }

  const writeWb = (name: string, sheets: Array<{ name: string; data: unknown[][] }>) => {
    const wb = XLSX.utils.book_new();
    for (const s of sheets) {
      const ws = XLSX.utils.aoa_to_sheet(s.data);
      XLSX.utils.book_append_sheet(wb, ws, s.name);
    }
    const p = path.join(targetDir, name);
    XLSX.writeFile(wb, p);
    return p;
  };

  return {
    prevPath: writeWb('Demo_Last_Week.xlsx', [{ name: 'Sheet1', data: prevAoA }]),
    currPath: writeWb('Demo_Current_Week.xlsx', [{ name: 'Sheet1', data: currAoA }]),
    masterPath: writeWb('Demo_Master.xlsx', [{ name: 'Master', data: masterAoA }]),
    toolMappingPath: writeWb('Demo_Tool_Mapping.xlsx', [
      { name: 'Tool Falg', data: toolFalgAoA },
      { name: 'Mapping', data: mappingAoA },
    ]),
    sourcingPath: writeWb('Demo_Sourcing_Status.xlsx', [{ name: 'CS_Run', data: sourcingAoA }]),
  };
}
