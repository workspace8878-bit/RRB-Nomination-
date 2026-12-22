/* ============================================================================
 * RRB Nomination Builder Mobile v1.3 (100% Client-Side Offline PWA)
 * Exact port of nomination_builder.py v1.3 for Android (Motorola Edge 50 Neo)
 * All Excel / Word / PDF processing happens strictly on-device.
 * ============================================================================ */

'use strict';

if (window.pdfjsLib) {
  window.pdfjsLib.GlobalWorkerOptions.workerSrc =
    'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
}

// ---------------------------------------------------------------------------
// Constants & Jurisdiction Rules (exact match to desktop v1.3)
// ---------------------------------------------------------------------------
const CEN_RE = /\bCEN\s*[-–/]?\s*\d{1,2}\s*\/\s*\d{4}\b/gi;
const CODE_RE = /(?:CC[-\s]?|\/\s*|\()(\d{4,5})\)?/i;
const PHONE_RE = /(?<!\d)[6-9]\d{9}(?!\d)/g;

const STANDARD_COLS = [
  'Date', 'Event_Type', 'Division', 'City', 'Centre_Code', 'Centre_Name',
  'Regional_Officer', 'Centre_Coordinator', 'Addl_Coordinator',
  'Supervisors', 'ST_Staff', 'S1', 'S2', 'S3', 'Changed_Tags', 'Source'
];

const CITY_ALIASES = {
  trivandrum: [
    'trivandrum', 'trivandum', 'trivadrum', 'trivendrum',
    'thiruvananthapuram', 'thiruvanthapuram', 'tvc',
    'attingal', 'venjaramoodu', 'kanjiramkulam',
    'rajadhani', 'mount carmel', 'exatech'
  ],
  kollam: ['kollam', 'qln', 'kallumthazham'],
  kottayam: ['kottayam', 'ktym', 'ettumanoor'],
  ernakulam: ['ernakulam', 'aluva', 'ers', 'erm', 'kochi', 'cochin'],
  thrissur: ['thrissur', 'tcr', 'poothole'],
  kozhikode: ['kozhikode', 'calicut', 'clt'],
  kannur: ['kannur', 'can', 'cherukunnu'],
  mangaluru: ['mangaluru', 'mangalore', 'maq', 'bondel'],
  madurai: [
    'madurai', 'mdu', 'madurai iii', 'madurai iv',
    'kidaripatti', 'vadapalanji', 'enathi', 'austinpatti',
    'latha mathavan', 'senthamarai', 'vickram'
  ],
  tirunelveli: ['tirunelveli', 'ten', 'tharuvai', 'psn'],
  palakkad: ['palakkad', 'palghat', 'pgt']
};

const RO_CORR_SCOPE = {
  trivandrum: {
    exactCities: new Set(['trivandrum']),
    exactTokens: [
      'rajadhani', 'mount carmel', 'exatech', '7967', '15799',
      'attingal', 'venjaramoodu', 'kanjiramkulam'
    ],
    fullCities: new Set(['trivandrum', 'kollam', 'kottayam', 'ernakulam']),
    fullTokens: [
      'rajadhani', 'mount carmel', 'exatech', '7967', '15799',
      'kollam', '9498', 'kottayam', '9496', 'aluva', 'ernakulam', '12176'
    ]
  },
  madurai: {
    exactCities: new Set(['madurai']),
    exactTokens: [
      'madurai iii', 'madurai iv', 'kidaripatti', 'vadapalanji', 'enathi',
      'latha mathavan', 'senthamarai', 'vickram', '8775', '8773', '7960'
    ],
    fullCities: new Set(['madurai']),
    fullTokens: [
      'madurai iii', 'madurai iv', 'kidaripatti', 'vadapalanji', 'enathi',
      'latha mathavan', 'senthamarai', 'vickram', '8775', '8773', '7960'
    ]
  }
};

const SKIP_MAIN_SHEETS = new Set([
  'officers', 'employees', 'sheet4', 'acquittance roll handover',
  'final 16 exam centres', 'for print', 'tvc nomination old',
  'for control room', 'tvc nomination corrected'
]);

// ---------------------------------------------------------------------------
// App State
// ---------------------------------------------------------------------------
const state = {
  divFiles: { TVC: [], PGT: [], MDU: [] },
  corrFiles: { TVC: [], PGT: [], MDU: [] },
  scheduleFile: null,
  masterRows: [],
  corrLog: [],
  examTitle: 'CEN 06/2026',
  savedAt: null,
  deferredInstallPrompt: null
};

// ---------------------------------------------------------------------------
// Utility & Normalization Helpers
// ---------------------------------------------------------------------------
function pad2(n) {
  return String(n).padStart(2, '0');
}

function escapeRegex(s) {
  return s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function escapeHtml(s) {
  return String(s || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function cleanCell(val) {
  if (val === null || val === undefined) return '';
  if (typeof val === 'number') {
    if (Number.isNaN(val)) return '';
    return Number.isInteger(val) ? String(val) : String(val);
  }
  const s = String(val).replace(/\r\n/g, '\n').replace(/\r/g, '\n').trim();
  const sl = s.toLowerCase();
  return (sl === 'nan' || sl === 'none' || sl === 'nat') ? '' : s;
}

function stripBoldMarkers(text) {
  return cleanCell(text).replace(/\[\[B\]\]/g, '').replace(/\[\[\/B\]\]/g, '');
}

function normCity(text) {
  const s = String(text || '').replace(/\s+/g, ' ').trim().toLowerCase();
  if (!s) return '';
  for (const [canon, aliases] of Object.entries(CITY_ALIASES)) {
    for (const a of aliases) {
      const re = new RegExp(`(?<![a-z])${escapeRegex(a)}(?![a-z])`);
      if (re.test(s)) return canon;
    }
  }
  return s;
}

function titleCase(s) {
  return String(s || '').replace(/\b\w/g, (c) => c.toUpperCase());
}

function fixWrappedPdfDates(raw) {
  return String(raw || '').replace(/([./-]\d{1,3})\s*\n\s*(\d{1,3})\b/g, '$1$2');
}

function parseDdmmyyyy(dStr) {
  const m = /^(\d{2})\.(\d{2})\.(\d{4})$/.exec(String(dStr || '').trim());
  if (!m) return null;
  const d = Number(m[1]), mo = Number(m[2]), y = Number(m[3]);
  const dt = new Date(Date.UTC(y, mo - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== mo - 1 || dt.getUTCDate() !== d) return null;
  return dt;
}

function formatDateObj(dt) {
  return `${pad2(dt.getUTCDate())}.${pad2(dt.getUTCMonth() + 1)}.${dt.getUTCFullYear()}`;
}

function addDays(dStr, days) {
  const dt = parseDdmmyyyy(dStr);
  if (!dt) return '';
  dt.setUTCDate(dt.getUTCDate() + days);
  return formatDateObj(dt);
}

function normDate(val) {
  if (val === null || val === undefined) return '';
  if (val instanceof Date && !Number.isNaN(val.getTime())) {
    return `${pad2(val.getDate())}.${pad2(val.getMonth() + 1)}.${val.getFullYear()}`;
  }
  const raw = String(val).trim();
  if (!raw || ['nan', 'none', 'nat'].includes(raw.toLowerCase())) return '';
  const compact = fixWrappedPdfDates(raw);

  const mIso = /\b(20\d{2})[-./](\d{1,2})[-./](\d{1,2})\b/.exec(compact);
  if (mIso) {
    return `${pad2(Number(mIso[3]))}.${pad2(Number(mIso[2]))}.${mIso[1]}`;
  }
  const m = /\b(\d{1,2})[./-](\d{1,2})[./-](\d{4}|\d{2})\b/.exec(compact);
  if (m) {
    const y = m[3].length === 2 ? '20' + m[3] : m[3];
    return `${pad2(Number(m[1]))}.${pad2(Number(m[2]))}.${y}`;
  }
  return '';
}

function extractAllDates(val) {
  if (val instanceof Date && !Number.isNaN(val.getTime())) return [normDate(val)];
  const raw = fixWrappedPdfDates(String(val || ''));
  const dates = [];
  const addUnique = (d) => { if (d && !dates.includes(d)) dates.push(d); };

  const rangeRe = /(\d{1,2}[./-]\d{1,2}[./-]\d{2,4})\s*(?:to|-)\s*(\d{1,2}[./-]\d{1,2}[./-]\d{2,4})/gi;
  let rm;
  while ((rm = rangeRe.exec(raw)) !== null) {
    const d1 = parseDdmmyyyy(normDate(rm[1]));
    const d2 = parseDdmmyyyy(normDate(rm[2]));
    if (d1 && d2 && d1 <= d2 && ((d2 - d1) / 86400000) <= 31) {
      const cur = new Date(d1.getTime());
      while (cur <= d2) {
        addUnique(formatDateObj(cur));
        cur.setUTCDate(cur.getUTCDate() + 1);
      }
    }
  }

  const singleRe = /\b(20\d{2})[-./](\d{1,2})[-./](\d{1,2})\b|\b(\d{1,2})[./-](\d{1,2})[./-](\d{4}|\d{2})\b/g;
  let sm;
  while ((sm = singleRe.exec(raw)) !== null) {
    addUnique(normDate(sm[0]));
  }
  return dates;
}

function extractCode(text) {
  const s = String(text || '').trim();
  if (/^\d{4,5}(?:\.0)?$/.test(s)) return s.split('.')[0];
  const m = CODE_RE.exec(s);
  return m ? m[1] : '';
}

function extractPhones(text) {
  const compact = String(text || '').replace(/\s+/g, '');
  return compact.match(PHONE_RE) || [];
}

function findCens(text) {
  const s = String(text || '').replace(/_/g, '/');
  const out = [];
  const matches = s.match(CEN_RE) || [];
  for (const m of matches) {
    const norm = m.replace(/\s+/g, ' ').toUpperCase();
    if (!out.includes(norm)) out.push(norm);
  }
  return out;
}

function stripDatesFromPersonText(text) {
  const s = cleanCell(text);
  if (!s) return '';
  const parenRe = /\(\s*(?:(?:on|dates?|from|only|and|&|,|\.|;|-|to|\s|\d{1,2}[./-]\d{1,2}[./-]\d{2,4})+)\)/gi;
  const cleaned = s.replace(parenRe, (m) => (/\d{1,2}[./-]\d{1,2}[./-]\d{2,4}/.test(m) ? '' : m));
  const outLines = [];
  for (const ln of cleaned.split('\n')) {
    const ls = ln.trim();
    if (!ls) continue;
    if (/\d{1,2}[./-]\d{1,2}[./-]\d{2,4}/.test(ls)) {
      let rem = ls.replace(/\b\d{1,2}[./-]\d{1,2}[./-]\d{2,4}\b/g, '');
      rem = rem.replace(/\b(on|date|dates|only|and|to|from)\b/gi, '');
      rem = rem.replace(/[\s,.;:&/\-()]+/g, '');
      if (!rem) continue;
    }
    outLines.push(ls);
  }
  return outLines.join('\n');
}

function emptyRow() {
  const r = {};
  for (const c of STANDARD_COLS) r[c] = '';
  return r;
}

// ---------------------------------------------------------------------------
// Header Mapping
// ---------------------------------------------------------------------------
function mapHeaderCol(headerText) {
  let h = String(headerText || '').replace(/\s+/g, ' ').trim().toLowerCase();
  h = h.replace(/co-\s*ordinator/g, 'coordinator');
  if (!h) return '';

  const stKeys = [
    's&t', 's & t', 's and t', 'server room', 'server', 'it qualified',
    'it supervisor', 'it staff', 'it official', 'it personnel', 'it/s&t',
    's&t staff', 'telecom', 'signal', 'technical staff', 'tech staff'
  ];
  if (stKeys.some((k) => h.includes(k))) {
    return h.includes('now') ? 'ST_Staff_Now' : 'ST_Staff';
  }
  if ((h.includes('date') && (h.includes('exam') || h.includes('mock'))) || h === 'date') {
    return 'Date';
  }
  if (h === 'city' || (h.includes('city') && !h.includes('centre'))) {
    return 'City';
  }
  if (['centre name', 'name of centre', 'centre/ centre', 'centre code', 'center name'].some((k) => h.includes(k))) {
    return 'Centre_Name';
  }
  if (h.includes('regional officer')) return 'Regional_Officer';
  if (h.includes('coordinator') && (h.includes(' and addl') || h.includes('& addl') || h.includes('and additional'))) {
    return h.includes('now') ? 'Centre_Coordinator_Now' : 'Centre_Coordinator';
  }
  if (h.includes('addl') || h.includes('additional')) {
    return h.includes('now') ? 'Addl_Coordinator_Now' : 'Addl_Coordinator';
  }
  if (h.includes('coordinator')) {
    return h.includes('now') ? 'Centre_Coordinator_Now' : 'Centre_Coordinator';
  }
  if (['supervisor', 'invigilator', 'lab duty', 'gr.', 'gr’c', "gr'c"].some((k) => h.includes(k))) {
    if (h.includes('requirement')) return '';
    return h.includes('now') ? 'Supervisors_Now' : 'Supervisors';
  }
  if (h === 's1') return 'S1';
  if (h === 's2') return 'S2';
  if (h === 's3') return 'S3';
  return '';
}

// ---------------------------------------------------------------------------
// File Format Readers (Excel / Word / Selectable-Text PDF)
// ---------------------------------------------------------------------------
function excelCellToString(cell) {
  if (!cell || cell.v === undefined || cell.v === null) return '';
  if (cell.t === 'd' && cell.v instanceof Date && !Number.isNaN(cell.v.getTime())) {
    return `${pad2(cell.v.getDate())}.${pad2(cell.v.getMonth() + 1)}.${cell.v.getFullYear()}`;
  }
  if (cell.t === 'n') {
    const fmt = String(cell.z || '').replace(/"[^"]*"/g, '').replace(/\[[^\]]*\]/g, '');
    if (fmt && fmt !== 'General' && /[dmy]/i.test(fmt) && cell.v > 20000 && cell.v < 80000 && window.XLSX && XLSX.SSF) {
      const dc = XLSX.SSF.parse_date_code(cell.v);
      if (dc && dc.y && dc.m && dc.d) {
        return `${pad2(dc.d)}.${pad2(dc.m)}.${dc.y}`;
      }
    }
    return Number.isInteger(cell.v) ? String(cell.v) : String(cell.v);
  }
  return cleanCell(cell.v);
}

function sheetToRows(ws) {
  if (!ws || !ws['!ref']) return [];
  const range = XLSX.utils.decode_range(ws['!ref']);
  const maxR = Math.min(range.e.r, range.s.r + 3000);
  const maxC = Math.min(range.e.c, range.s.c + 80);
  const rows = [];
  for (let r = range.s.r; r <= maxR; r++) {
    const row = [];
    for (let c = range.s.c; c <= maxC; c++) {
      const addr = XLSX.utils.encode_cell({ r, c });
      row.push(ws[addr] ? excelCellToString(ws[addr]) : '');
    }
    rows.push(row);
  }
  return rows;
}

async function readExcelWorkbook(file) {
  const buf = await file.arrayBuffer();
  return XLSX.read(buf, { type: 'array', cellDates: false, cellNF: true, cellText: false });
}

function getWordElementText(el) {
  // Walk paragraphs inside cell/element preserving line breaks and tabs
  const paras = [];
  const walkParagraphs = (node) => {
    for (const ch of node.children) {
      if (ch.localName === 'p') {
        let line = '';
        const walkRuns = (pn) => {
          for (const rc of pn.children) {
            const ln = rc.localName;
            if (ln === 't') line += rc.textContent || '';
            else if (ln === 'br' || ln === 'cr') line += '\n';
            else if (ln === 'tab') line += ' ';
            else if (rc.children && rc.children.length) walkRuns(rc);
          }
        };
        walkRuns(ch);
        paras.push(line);
      } else if (ch.localName === 'tbl') {
        // Nested table text flattened gently
        paras.push(ch.textContent || '');
      }
    }
  };
  if (el.localName === 'p') {
    let line = '';
    const walkRuns = (pn) => {
      for (const rc of pn.children) {
        const ln = rc.localName;
        if (ln === 't') line += rc.textContent || '';
        else if (ln === 'br' || ln === 'cr') line += '\n';
        else if (ln === 'tab') line += ' ';
        else if (rc.children && rc.children.length) walkRuns(rc);
      }
    };
    walkRuns(el);
    return cleanCell(line);
  }
  walkParagraphs(el);
  return cleanCell(paras.join('\n'));
}

function parseWordTable(tblNode) {
  const rawRows = Array.from(tblNode.children).filter((n) => n.localName === 'tr');
  const grid = [];
  const activeVMerge = []; // colIndex -> text

  for (const tr of rawRows) {
    const rowCells = [];
    let colCursor = 0;
    const tcs = Array.from(tr.children).filter((n) => n.localName === 'tc');
    for (const tc of tcs) {
      const tcPr = Array.from(tc.children).find((n) => n.localName === 'tcPr');
      let span = 1;
      let vMergeMode = null; // 'restart' | 'continue' | null
      if (tcPr) {
        const gs = Array.from(tcPr.children).find((n) => n.localName === 'gridSpan');
        if (gs) {
          const v = Number(gs.getAttribute('w:val') || gs.getAttribute('val') || 1);
          if (v > 1) span = v;
        }
        const vm = Array.from(tcPr.children).find((n) => n.localName === 'vMerge');
        if (vm) {
          const vmVal = vm.getAttribute('w:val') || vm.getAttribute('val') || '';
          vMergeMode = vmVal === 'restart' ? 'restart' : 'continue';
        }
      }
      const txt = getWordElementText(tc);
      for (let k = 0; k < span; k++) {
        let cellTxt = txt;
        if (vMergeMode === 'continue') {
          cellTxt = activeVMerge[colCursor] || txt;
        } else if (vMergeMode === 'restart') {
          activeVMerge[colCursor] = txt;
        } else {
          activeVMerge[colCursor] = '';
        }
        rowCells[colCursor] = cellTxt;
        colCursor++;
      }
    }
    grid.push(rowCells);
  }
  return grid;
}

async function readDocxData(file) {
  const buf = await file.arrayBuffer();
  const zip = await JSZip.loadAsync(buf);
  const docFile = zip.file('word/document.xml');
  if (!docFile) throw new Error(`'${file.name}' does not look like a valid .docx file.`);
  const xmlStr = await docFile.async('string');
  const parser = new DOMParser();
  const xmlDoc = parser.parseFromString(xmlStr, 'application/xml');
  const body = Array.from(xmlDoc.getElementsByTagName('*')).find((n) => n.localName === 'body');
  if (!body) return { paraText: '', tables: [] };

  const paras = [];
  const tables = [];
  for (const ch of body.children) {
    if (ch.localName === 'p') {
      const t = getWordElementText(ch);
      if (t) paras.push(t);
    } else if (ch.localName === 'tbl') {
      tables.push(parseWordTable(ch));
    }
  }
  return { paraText: paras.join('\n'), tables };
}

function pdfItemsToLines(items) {
  // Group PDF text items by Y coordinate (within 3.5 pt)
  const buckets = [];
  for (const it of items) {
    const str = String(it.str || '');
    if (!str.trim()) continue;
    const x = it.transform[4];
    const y = it.transform[5];
    const w = it.width || 0;
    let b = buckets.find((bk) => Math.abs(bk.y - y) <= 3.5);
    if (!b) {
      b = { y, items: [] };
      buckets.push(b);
    }
    b.items.push({ x, w, str });
  }
  buckets.sort((a, b) => b.y - a.y);
  for (const b of buckets) {
    b.items.sort((a, c) => a.x - c.x);
  }
  return buckets;
}

function pdfLinesToTableRows(lineBuckets) {
  // Cluster X-start positions across multi-item lines into stable column anchors
  const multiLines = lineBuckets.filter((b) => b.items.length >= 3);
  if (!multiLines.length) return [];

  const xs = [];
  for (const b of multiLines) {
    for (const it of b.items) xs.push(it.x);
  }
  xs.sort((a, b) => a - b);

  const anchors = [];
  const binGap = 18;
  for (const x of xs) {
    if (!anchors.length || x - anchors[anchors.length - 1].max > binGap) {
      anchors.push({ sum: x, count: 1, min: x, max: x, avg: x });
    } else {
      const a = anchors[anchors.length - 1];
      a.sum += x;
      a.count += 1;
      a.max = x;
      a.avg = a.sum / a.count;
    }
  }
  if (anchors.length < 3) return [];

  const findCol = (x) => {
    let best = 0, bestD = Infinity;
    for (let i = 0; i < anchors.length; i++) {
      const d = Math.abs(anchors[i].avg - x);
      if (d < bestD) { bestD = d; best = i; }
    }
    return best;
  };

  return lineBuckets.map((b) => {
    const row = new Array(anchors.length).fill('');
    for (const it of b.items) {
      const ci = findCol(it.x);
      row[ci] = row[ci] ? `${row[ci]} ${it.str.trim()}` : it.str.trim();
    }
    return row;
  });
}

async function readPdfData(file) {
  const buf = await file.arrayBuffer();
  const doc = await window.pdfjsLib.getDocument({ data: buf }).promise;
  let allText = '';
  const pages = [];

  for (let p = 1; p <= doc.numPages; p++) {
    const page = await doc.getPage(p);
    const tc = await page.getTextContent();
    const lines = pdfItemsToLines(tc.items);
    const pageText = lines.map((b) => b.items.map((it) => it.str.trim()).join(' ')).join('\n');
    allText += '\n' + pageText;
    const rows = pdfLinesToTableRows(lines);
    pages.push({ pageText, rows });
  }
  return { allText: allText.trim(), pages };
}

// ---------------------------------------------------------------------------
// Candidate Schedule & Auxiliary Lookups (RO & S&T / Server Room)
// ---------------------------------------------------------------------------
async function parseCandidateSchedule(file) {
  const wb = await readExcelWorkbook(file);
  const scheduleMap = new Map();
  const cens = [];

  for (const sheet of wb.SheetNames) {
    const raw = sheetToRows(wb.Sheets[sheet]);
    if (raw.length < 3) continue;

    for (let r = 0; r < Math.min(3, raw.length); r++) {
      const txt = raw[r].join(' ');
      for (const c of findCens(txt)) {
        if (!cens.includes(c)) cens.push(c);
      }
    }

    let subHdrRow = -1;
    for (let r = 0; r < Math.min(6, raw.length); r++) {
      const rl = raw[r].map((v) => cleanCell(v).toLowerCase());
      if (rl.some((c) => c.includes('tc code') || c.includes('centre code')) && rl.includes('s1')) {
        subHdrRow = r;
        break;
      }
    }
    if (subHdrRow <= 0) continue;

    const dateRowVals = raw[subHdrRow - 1];
    const subRowVals = raw[subHdrRow].map((v) => cleanCell(v));

    let tcCodeCol = -1, tcNameCol = -1, cityCol = -1;
    for (let i = 0; i < subRowVals.length; i++) {
      const hl = subRowVals[i].toLowerCase();
      if (hl.includes('tc code') || hl.includes('centre code')) tcCodeCol = i;
      else if (hl.includes('tc name') || hl.includes('centre name')) tcNameCol = i;
      else if (hl === 'city') cityCol = i;
    }
    if (tcCodeCol < 0) continue;

    const colDateShift = {};
    let activeDate = '';
    for (let i = 0; i < subRowVals.length; i++) {
      const d = normDate(dateRowVals[i]);
      if (d) activeDate = d;
      const sh = subRowVals[i].toUpperCase();
      if ((sh === 'S1' || sh === 'S2' || sh === 'S3') && activeDate) {
        colDateShift[i] = [activeDate, sh];
      }
    }

    for (let r = subHdrRow + 1; r < raw.length; r++) {
      const tcCode = extractCode(cleanCell(raw[r][tcCodeCol]));
      if (!tcCode) continue;
      const tcName = tcNameCol >= 0 ? cleanCell(raw[r][tcNameCol]) : '';
      const city = cityCol >= 0 ? cleanCell(raw[r][cityCol]) : '';

      for (const [colIdxStr, [dt, sh]] of Object.entries(colDateShift)) {
        const val = cleanCell(raw[r][Number(colIdxStr)]);
        if (!val) continue;
        const key = `${dt}||${tcCode}`;
        if (!scheduleMap.has(key)) {
          scheduleMap.set(key, { S1: '', S2: '', S3: '', City: city, TC_Name: tcName });
        }
        scheduleMap.get(key)[sh] = val;
      }
    }
  }
  return { scheduleMap, cens };
}

function appendUniqueStaff(map, key, entry) {
  if (!entry) return;
  const existing = map.get(key) || '';
  if (!existing) {
    map.set(key, entry);
    return;
  }
  const ne = entry.replace(/\s+/g, ' ').trim().toLowerCase();
  if (!existing.replace(/\s+/g, ' ').trim().toLowerCase().includes(ne)) {
    map.set(key, existing + '\n' + entry);
  }
}

function extractAuxiliaryLookups(rowsList, sheetName = '') {
  const roMap = new Map();
  const stMap = new Map();

  const shL = String(sheetName || '').trim().toLowerCase();
  let mode = null;
  if (['ro', 'regional officer', 'regional officers'].includes(shL)) mode = 'RO';
  else if (['s&t', 's & t', 'server', 'it staff', 'it ', 'telecom', 'tech'].some((k) => shL.includes(k))) mode = 'ST';

  let colIdx = {};
  let lastStDates = [];

  for (const vals of rowsList) {
    const nonEmpty = vals.filter((v) => v);
    if (!nonEmpty.length) continue;
    const joinedL = nonEmpty.join(' ').toLowerCase();

    if (joinedL.includes('regional officer') && nonEmpty.length <= 2) {
      mode = 'RO';
      colIdx = {};
      continue;
    }
    if (['server room', 's&t staff', 's & t staff', 's&t', 'it staff', 'it supervisor', 'telecom staff', 'technical staff'].some((k) => joinedL.includes(k)) && nonEmpty.length <= 2) {
      mode = 'ST';
      colIdx = {};
      lastStDates = [];
      continue;
    }

    const valsL = vals.map((v) => String(v || '').replace(/\s+/g, ' ').trim().toLowerCase());
    const hasCityOrCentre = valsL.some((v) => ['city', 'centre', 'center', 'station', 'venue', 'centre code', 'tc code'].includes(v) || v.includes('city') || v.includes('centre') || v.includes('center'));
    const hasOfficer = valsL.some((v) => v.includes('regional officer') || v.includes('officer'));
    const hasStCol = valsL.some((v) => ['s&t', 's & t', 'server', 'it staff', 'it supervisor', 'telecom', 'technical'].some((k) => v.includes(k)));
    const hasNameDesig = valsL.some((v) => v.includes('name') || v.includes('official') || v.includes('staff')) && valsL.some((v) => v.includes('designation') || v.includes('desig'));
    const hasCoord = valsL.some((v) => v.includes('co-ordinator') || v.includes('coordinator') || v.includes('co- ordinator'));

    if (!hasCoord && (hasNameDesig || (mode === 'ST' && hasCityOrCentre) || (hasStCol && hasCityOrCentre))) {
      mode = 'ST';
      colIdx = {};
      lastStDates = [];
      valsL.forEach((v, i) => {
        if (['s&t', 's & t', 'server', 'it staff', 'it supervisor', 'name of the nominated', 'official', 'name'].some((k) => v.includes(k)) && !v.includes('centre') && !v.includes('center')) {
          if (colIdx.name === undefined) colIdx.name = i;
        } else if (v.includes('designation') || v.includes('desig')) colIdx.desig = i;
        else if (v.includes('code') && (v.includes('centre') || v.includes('center') || v.includes('tc'))) colIdx.code = i;
        else if (v.includes('centre') || v.includes('center') || v.includes('city') || v.includes('station') || v.includes('venue')) {
          if (colIdx.city === undefined) colIdx.city = i;
        } else if (v.includes('date')) colIdx.date = i;
        else if (v.includes('contact') || v.includes('phone') || v.includes('mobile') || v.includes('ph')) colIdx.phone = i;
      });
      continue;
    }

    if (hasCityOrCentre && hasOfficer && !hasCoord) {
      mode = 'RO';
      colIdx = {};
      valsL.forEach((v, i) => {
        if (v.includes('code') && (v.includes('centre') || v.includes('center'))) colIdx.code = i;
        else if (v.includes('city') || v === 'centre' || v === 'center' || v.includes('centre')) {
          if (colIdx.city === undefined) colIdx.city = i;
        } else if (v.includes('officer')) colIdx.officer = i;
        else if (v.includes('contact') || v.includes('phone') || v.includes('mobile')) colIdx.phone = i;
        else if (v.includes('date')) colIdx.date = i;
      });
      continue;
    }

    if (nonEmpty.length === 1 && nonEmpty[0].length > 120) {
      mode = null;
      colIdx = {};
      continue;
    }

    if (mode === 'RO' && (colIdx.city !== undefined || colIdx.code !== undefined) && colIdx.officer !== undefined) {
      const cRaw = colIdx.city !== undefined ? (vals[colIdx.city] || '') : '';
      const codeRaw = colIdx.code !== undefined ? (vals[colIdx.code] || '') : '';
      const oRaw = vals[colIdx.officer] || '';
      const pRaw = colIdx.phone !== undefined ? (vals[colIdx.phone] || '') : '';
      const dtColRaw = colIdx.date !== undefined ? (vals[colIdx.date] || '') : '';
      const ck = normCity(cRaw);
      const ccode = extractCode(codeRaw) || extractCode(cRaw);
      if ((ck || ccode) && oRaw) {
        const roDates = [...extractAllDates(oRaw), ...extractAllDates(dtColRaw)];
        const cleanO = stripDatesFromPersonText(oRaw);
        const fullRo = (pRaw && !cleanO.includes(pRaw)) ? `${cleanO}\n${pRaw}`.trim() : cleanO;
        const keys = [ccode, ck].filter(Boolean);
        for (const lk of keys) {
          if (roDates.length) {
            for (const dt of roDates) roMap.set(`${dt}||${lk}`, fullRo);
            if (!roMap.has(`||${lk}`)) roMap.set(`||${lk}`, fullRo);
          } else {
            roMap.set(`||${lk}`, fullRo);
          }
        }
      }
    } else if (mode === 'ST' && colIdx.name !== undefined && (colIdx.city !== undefined || colIdx.code !== undefined)) {
      const nRaw = vals[colIdx.name] || '';
      const dRaw = colIdx.desig !== undefined ? (vals[colIdx.desig] || '') : '';
      const cRaw = colIdx.city !== undefined ? (vals[colIdx.city] || '') : '';
      const codeRaw = colIdx.code !== undefined ? (vals[colIdx.code] || '') : '';
      const pRaw = colIdx.phone !== undefined ? (vals[colIdx.phone] || '') : '';
      const dtRaw = colIdx.date !== undefined ? (vals[colIdx.date] || '') : '';

      const ck = normCity(cRaw);
      const ccode = extractCode(codeRaw) || extractCode(cRaw);
      if ((ck || ccode) && nRaw) {
        const nClean = stripDatesFromPersonText(nRaw);
        const parts = [nClean || nRaw];
        if (dRaw && !nRaw.includes(dRaw)) parts.push(dRaw);
        if (pRaw && !nRaw.includes(pRaw)) parts.push(pRaw);
        const fullSt = parts.join('\n');

        let dates = [...extractAllDates(dtRaw), ...extractAllDates(nRaw)];
        if (dates.length) lastStDates = dates;
        else if (colIdx.date !== undefined && !dtRaw && lastStDates.length) dates = lastStDates;

        const keys = [ccode, ck].filter(Boolean);
        for (const lk of keys) {
          if (dates.length) {
            for (const dt of dates) {
              appendUniqueStaff(stMap, `${dt}||${lk}`, fullSt);
              const pd = dt.split('.');
              if (pd.length === 3 && Number(pd[0]) <= 12 && Number(pd[1]) <= 12) {
                const swapped = `${pd[1]}.${pd[0]}.${pd[2]}`;
                appendUniqueStaff(stMap, `${swapped}||${lk}`, fullSt);
              }
            }
          } else {
            appendUniqueStaff(stMap, `||${lk}`, fullSt);
          }
        }
      }
    }
  }
  return { roMap, stMap };
}

function parseRowsWithHeaders(rowsList, sourceLabel, defaultDate = '', isMockSheet = false, divisionTag = '') {
  const records = [];
  let colMap = null;
  let currentDate = defaultDate;

  for (let r = 0; r < rowsList.length; r++) {
    const vals = rowsList[r].map((v) => cleanCell(v));
    const nonEmpty = vals.filter((v) => v);
    if (!nonEmpty.length) continue;
    const joined = nonEmpty.join(' ');
    const jl = joined.toLowerCase();

    const isLetterhead = ['no.', 'no ', 'ref:', 'ref ', 'dtd', 'dated', 'letter', 'office', 'railway', 'sub:', 'subject'].some((k) => jl.includes(k));
    if (nonEmpty.length <= 2 && normDate(joined) && !extractCode(joined) && !isLetterhead) {
      currentDate = normDate(joined);
      if (jl.includes('mock')) isMockSheet = true;
      continue;
    }

    const mapped = vals.map((v) => mapHeaderCol(v));
    const roles = new Set(mapped.filter(Boolean));
    if (roles.has('Centre_Name') && (roles.has('Centre_Coordinator') || roles.has('Supervisors'))) {
      colMap = mapped;
      continue;
    }
    if (!colMap) continue;

    const rec = emptyRow();
    rec.Division = divisionTag;
    rec.Event_Type = isMockSheet ? 'Mock Test' : 'Exam';
    rec.Source = `${sourceLabel}:R${r + 1}`;
    let ccNow = '', addlNow = '', supNow = '', stNow = '';

    for (let i = 0; i < colMap.length; i++) {
      const role = colMap[i];
      if (!role || i >= vals.length) continue;
      const val = vals[i];
      if (!val) continue;
      if (role === 'Date') {
        if (val.toLowerCase().includes('mock')) rec.Event_Type = 'Mock Test';
        const d = normDate(val);
        if (d) { currentDate = d; rec.Date = d; }
      } else if (role === 'Centre_Coordinator_Now') ccNow = val;
      else if (role === 'Addl_Coordinator_Now') addlNow = val;
      else if (role === 'Supervisors_Now') supNow = val;
      else if (role === 'ST_Staff_Now') stNow = val;
      else rec[role] = rec[role] ? `${rec[role]}\n${val}` : val;
    }

    if (ccNow) rec.Centre_Coordinator = ccNow;
    if (addlNow) rec.Addl_Coordinator = addlNow;
    if (supNow) rec.Supervisors = supNow;
    if (stNow) rec.ST_Staff = stNow;
    if (!rec.Date) rec.Date = currentDate;

    if (!rec.Centre_Name || (!rec.Centre_Coordinator && !rec.Supervisors)) continue;
    if (['3 shifts', 'all 3 shifts', 'all shifts'].includes(rec.Addl_Coordinator.toLowerCase())) {
      rec.Addl_Coordinator = '';
    }
    rec.Centre_Code = extractCode(rec.Centre_Name);
    if (!rec.City) rec.City = titleCase(normCity(rec.Centre_Name));
    if (rec.Date) records.push(rec);
  }
  return records;
}

async function parseNominationFile(file, divisionTag) {
  const ext = (file.name.split('.').pop() || '').toLowerCase();
  const records = [];
  const cens = [];
  const roMap = new Map();
  const stMap = new Map();

  const mergeMaps = (aux) => {
    for (const [k, v] of aux.roMap.entries()) roMap.set(k, v);
    for (const [k, v] of aux.stMap.entries()) appendUniqueStaff(stMap, k, v);
  };
  const addCens = (list) => {
    for (const c of list) if (!cens.includes(c)) cens.push(c);
  };

  if (ext === 'xlsx' || ext === 'xls') {
    const wb = await readExcelWorkbook(file);
    const skip = new Set(SKIP_MAIN_SHEETS);
    if (wb.SheetNames.some((s) => s.trim().toLowerCase() === 'control')) skip.add('cc');

    for (const sheet of wb.SheetNames) {
      const rowsList = sheetToRows(wb.Sheets[sheet]).map((r) => r.map(cleanCell));
      if (!rowsList.length) continue;
      for (let r = 0; r < Math.min(5, rowsList.length); r++) addCens(findCens(rowsList[r].join(' ')));
      mergeMaps(extractAuxiliaryLookups(rowsList, sheet));

      const sl = sheet.trim().toLowerCase();
      if (skip.has(sl) || sl === 'ro') continue;

      const isMock = sl.includes('mock') || rowsList.slice(0, 3).some((r) => r.join(' ').toLowerCase().includes('mock test'));
      records.push(...parseRowsWithHeaders(rowsList, `${file.name} [${sheet}]`, normDate(sheet), isMock, divisionTag));
    }
  } else if (ext === 'docx') {
    const { paraText, tables } = await readDocxData(file);
    addCens(findCens(paraText));
    const docDate = normDate(paraText);
    const isMock = paraText.toLowerCase().includes('mock test');
    tables.forEach((tbl, i) => {
      const rowsList = tbl.map((r) => r.map(cleanCell));
      mergeMaps(extractAuxiliaryLookups(rowsList, ''));
      records.push(...parseRowsWithHeaders(rowsList, `${file.name} [T${i + 1}]`, docDate, isMock, divisionTag));
    });
  } else if (ext === 'pdf') {
    const { allText, pages } = await readPdfData(file);
    if (!allText) {
      throw new Error(`'${file.name}' is a scanned image PDF with no selectable text. Please convert it to Word (.docx) or Excel (.xlsx).`);
    }
    addCens(findCens(allText));
    const docDate = normDate(allText);
    pages.forEach((pg, i) => {
      if (!pg.rows.length) return;
      const rowsList = pg.rows.map((r) => r.map(cleanCell));
      mergeMaps(extractAuxiliaryLookups(rowsList, ''));
      records.push(...parseRowsWithHeaders(rowsList, `${file.name} [P${i + 1}]`, docDate, pg.pageText.toLowerCase().includes('mock test'), divisionTag));
    });
  }
  return { records, cens, roMap, stMap };
}

// ---------------------------------------------------------------------------
// Enrichment, Schedule Date Filtering & Mock Test Auto-Generation
// ---------------------------------------------------------------------------
function lookupRo(roMap, dt, nextDt, key) {
  if (!key || !roMap.size) return '';
  if (roMap.has(`${dt}||${key}`)) return roMap.get(`${dt}||${key}`);
  if (nextDt && roMap.has(`${nextDt}||${key}`)) return roMap.get(`${nextDt}||${key}`);
  if (roMap.has(`||${key}`)) return roMap.get(`||${key}`);
  return '';
}

function filterToScheduleDates(rows, scheduleMap) {
  if (!rows.length || !scheduleMap.size) return { rows, removed: 0 };
  const schedDates = new Set();
  const validMockDates = new Set();
  for (const key of scheduleMap.keys()) {
    const dt = key.split('||')[0];
    if (!dt) continue;
    schedDates.add(dt);
    validMockDates.add(dt);
    const prev = addDays(dt, -1);
    if (prev) validMockDates.add(prev);
  }
  const filtered = rows.filter((r) =>
    r.Event_Type === 'Mock Test' ? validMockDates.has(r.Date) : schedDates.has(r.Date)
  );
  return { rows: filtered, removed: rows.length - filtered.length };
}

function enrichMasterRows(rows, roMap, stMap, scheduleMap) {
  const schedByCode = new Map();
  for (const [k, val] of scheduleMap.entries()) {
    const [sdt, scode] = k.split('||');
    if (!schedByCode.has(scode)) schedByCode.set(scode, []);
    schedByCode.get(scode).push([sdt, val]);
  }
  for (const list of schedByCode.values()) {
    list.sort((a, b) => (parseDdmmyyyy(a[0]) || new Date(8640000000000000)) - (parseDdmmyyyy(b[0]) || new Date(8640000000000000)));
  }

  return rows.map((orig) => {
    const r = { ...orig };
    const dt = cleanCell(r.Date);
    const ev = cleanCell(r.Event_Type) || 'Exam';
    const code = cleanCell(r.Centre_Code);
    const ck = normCity(r.City) || normCity(r.Centre_Name);
    const nextDt = ev === 'Mock Test' ? addDays(dt, 1) : '';

    if (!cleanCell(r.Regional_Officer)) {
      const roVal = lookupRo(roMap, dt, nextDt, code) || lookupRo(roMap, dt, nextDt, ck);
      if (roVal) r.Regional_Officer = roVal;
    }

    if (!cleanCell(r.ST_Staff)) {
      let stVal = '';
      for (const lk of [code, ck]) {
        if (!lk) continue;
        if (stMap.has(`${dt}||${lk}`)) { stVal = stMap.get(`${dt}||${lk}`); break; }
        if (nextDt && stMap.has(`${nextDt}||${lk}`)) { stVal = stMap.get(`${nextDt}||${lk}`); break; }
        if (stMap.has(`||${lk}`)) { stVal = stMap.get(`||${lk}`); break; }
      }
      if (stVal) r.ST_Staff = stVal;
    }

    let sched = null;
    if (scheduleMap.size && code) {
      if (scheduleMap.has(`${dt}||${code}`)) sched = scheduleMap.get(`${dt}||${code}`);
      else if (ev === 'Mock Test') {
        if (nextDt && scheduleMap.has(`${nextDt}||${code}`)) sched = scheduleMap.get(`${nextDt}||${code}`);
        else if (schedByCode.has(code) && schedByCode.get(code).length) sched = schedByCode.get(code)[0][1];
      }
    }
    if (sched) {
      for (const sh of ['S1', 'S2', 'S3']) {
        if (sched[sh]) r[sh] = sched[sh];
      }
      if (!ck && sched.City) {
        r.City = sched.City;
        const ck2 = normCity(sched.City);
        if (!cleanCell(r.Regional_Officer)) {
          const roVal = lookupRo(roMap, dt, nextDt, ck2);
          if (roVal) r.Regional_Officer = roVal;
        }
      }
    }

    for (const col of ['Regional_Officer', 'Centre_Coordinator', 'Addl_Coordinator', 'Supervisors', 'ST_Staff']) {
      if (r[col]) r[col] = stripDatesFromPersonText(r[col]);
    }
    return r;
  });
}

function ensureMockTestNominations(rows) {
  if (!rows.length) return { rows, autoCount: 0 };
  const centresWithMock = new Set();
  for (const r of rows) {
    if (r.Event_Type === 'Mock Test') {
      const ck = cleanCell(r.Centre_Code) || cleanCell(r.Centre_Name).toLowerCase();
      if (ck) centresWithMock.add(ck);
    }
  }
  const examRows = rows
    .filter((r) => r.Event_Type !== 'Mock Test' && parseDdmmyyyy(r.Date))
    .slice()
    .sort((a, b) => parseDdmmyyyy(a.Date) - parseDdmmyyyy(b.Date));

  const seen = new Set();
  const autoMocks = [];
  for (const r of examRows) {
    const ck = cleanCell(r.Centre_Code) || cleanCell(r.Centre_Name).toLowerCase();
    if (!ck || centresWithMock.has(ck) || seen.has(ck)) continue;
    seen.add(ck);
    const mockDate = addDays(r.Date, -1);
    if (!mockDate) continue;
    const copy = { ...r, Date: mockDate, Event_Type: 'Mock Test', Source: `Auto-Mock (from ${r.Date} exam)` };
    autoMocks.push(copy);
  }
  return { rows: autoMocks.length ? [...rows, ...autoMocks] : rows, autoCount: autoMocks.length };
}

// ---------------------------------------------------------------------------
// Corrigendum Extraction & Smart Patching (exact v1.3 RO/City Scope)
// ---------------------------------------------------------------------------
function mapCorrigendumRole(roleText) {
  let r = String(roleText || '').replace(/\s+/g, ' ').trim().toLowerCase();
  r = r.replace(/co-\s*ordinator/g, 'coordinator');
  if (['server', 's&t', 's & t', 'it qualified', 'it supervisor', 'it staff', 'telecom', 'technical'].some((k) => r.includes(k))) return 'ST_Staff';
  if (r.includes('addl') || r.includes('additional')) return 'Addl_Coordinator';
  if (r.includes('coordinator')) return 'Centre_Coordinator';
  if (r.includes('regional')) return 'Regional_Officer';
  if (['invigilator', 'supervisor', 'gr.', "gr'c", 'gr’c'].some((k) => r.includes(k))) return 'Supervisors';
  return '';
}

function inferRoleFromTextBlock(text) {
  const t = String(text || '').replace(/\s+/g, ' ').trim().toLowerCase();
  if (!t) return '';
  if (t.includes('regional officer')) return 'Regional_Officer';
  if (['server room', 's&t', 's & t', 'it staff', 'it supervisor', 'telecom'].some((k) => t.includes(k))) return 'ST_Staff';
  if (['additional centre', 'addl centre', 'additional center', 'addl. centre', 'addl coordinator'].some((k) => t.includes(k))) return 'Addl_Coordinator';
  if (['centre co-ordinator', 'centre coordinator', 'center coordinator', 'co-ordinator'].some((k) => t.includes(k))) return 'Centre_Coordinator';
  if (t.includes('supervisor') || t.includes('invigilator')) return 'Supervisors';
  return '';
}

function extractCorrigendumFromTables(tablesRows, defaultExamDate, sourceName, divisionTag = '', defaultRole = '') {
  const changes = [];
  for (const rows of tablesRows) {
    if (rows.length < 2) continue;
    let hdrIdx = -1;
    const colMap = {};

    for (let r = 0; r < Math.min(4, rows.length); r++) {
      const hdrL = rows[r].map((c) => cleanCell(c).replace(/\s+/g, ' ').toLowerCase());
      const joinedH = hdrL.join(' ');
      const triggerKeys = [
        'already', 'earlier', 'existing', 'previously', 'previous',
        'now nominated', 'nominated now', 'revised', 'modified', 'changed',
        'substitute', 'in place of', 'rrb role'
      ];
      if (triggerKeys.some((k) => joinedH.includes(k))) {
        hdrIdx = r;
        hdrL.forEach((h, c) => {
          if (['already', 'earlier', 'existing', 'previously', 'previous', 'old', 'in place of'].some((k) => h.includes(k))) {
            colMap.old = c;
          } else if (['now', 'revised', 'modified', 'new', 'substitute', 'changed'].some((k) => h.includes(k))) {
            colMap.new = c;
          } else if (['nominated as', 'role', 'category', 'duty', 'post'].some((k) => h.includes(k))) {
            colMap.role = c;
          } else if ((h.includes('centre') || h.includes('center') || h.includes('venue')) && !h.includes('no. of') && !h.includes('no of')) {
            colMap.centre = c;
          } else if (h.includes('city') || h.includes('station') || h.includes('district')) {
            colMap.city = c;
          } else if (h.includes('date')) {
            colMap.date = c;
          }
        });
        break;
      }
    }

    if (hdrIdx < 0 || colMap.new === undefined) continue;

    const hdrRow = rows[hdrIdx];
    const oldHdrTxt = colMap.old !== undefined ? cleanCell(hdrRow[colMap.old]) : '';
    const newHdrTxt = cleanCell(hdrRow[colMap.new]);
    const hdrInferredRole = inferRoleFromTextBlock(newHdrTxt) || inferRoleFromTextBlock(oldHdrTxt) || defaultRole;

    const hasStructured = ['role', 'city', 'centre', 'date'].some((k) => colMap[k] !== undefined);
    if (!hasStructured && hdrRow.length >= 3) {
      if (colMap.role === undefined) colMap.role = 0;
      if (colMap.old === undefined) colMap.old = 1;
      if (colMap.new === undefined) colMap.new = 2;
    }

    let currentDate = defaultExamDate;
    let currentCentre = '';
    let currentCity = '';

    for (let r = hdrIdx + 1; r < rows.length; r++) {
      const cleaned = rows[r].map(cleanCell);
      const nonEmpty = cleaned.filter(Boolean);
      if (!nonEmpty.length) continue;
      const joined = nonEmpty.join(' ');

      if (nonEmpty.length <= 2 && (joined.toLowerCase().includes('date of exam') || (normDate(joined) && !extractCode(joined) && !extractPhones(joined).length))) {
        const d = normDate(joined);
        if (d) currentDate = d;
        continue;
      }

      const uniqueNonEmpty = [...new Set(nonEmpty)];
      if (uniqueNonEmpty.length === 1 && (extractCode(uniqueNonEmpty[0]) || ['digital zone', 'college', 'school'].some((k) => uniqueNonEmpty[0].toLowerCase().includes(k)))) {
        currentCentre = uniqueNonEmpty[0];
        continue;
      }

      const get = (k) => (colMap[k] !== undefined && colMap[k] < cleaned.length ? cleaned[colMap[k]] : '');
      const dateCell = get('date');
      let rowDates = dateCell ? extractAllDates(dateCell) : [];
      if (!rowDates.length && currentDate) rowDates = [currentDate];
      else if (rowDates.length) currentDate = rowDates[0];

      let rowCity = get('city') || currentCity;
      if (get('city')) currentCity = get('city');

      const rowCentre = get('centre') || currentCentre;
      if (get('centre')) currentCentre = get('centre');

      const roleRaw = get('role');
      const oldRaw = get('old');
      const newRaw = get('new');
      if (!newRaw && !oldRaw) continue;

      let targetCol = roleRaw ? mapCorrigendumRole(roleRaw) : '';
      if (!targetCol) targetCol = hdrInferredRole || mapCorrigendumRole(`${oldHdrTxt} ${newHdrTxt}`);
      if (!targetCol) targetCol = mapCorrigendumRole(`${oldRaw} ${newRaw}`);

      const cCode = extractCode(rowCentre);
      if (!rowCity && rowCentre) rowCity = titleCase(normCity(rowCentre));

      for (const rDt of (rowDates.length ? rowDates : [''])) {
        changes.push({
          Division: divisionTag,
          Date: rDt,
          City: rowCity,
          Centre_Code: cCode,
          Centre_Name: rowCentre,
          Target_Col: targetCol,
          Role_Raw: roleRaw || targetCol,
          Old: oldRaw,
          New: newRaw,
          Old_Phones: extractPhones(oldRaw),
          Source: sourceName
        });
      }
    }
  }
  return changes;
}

async function parseCorrigendumFile(file, divisionTag) {
  const ext = (file.name.split('.').pop() || '').toLowerCase();
  if (ext === 'docx') {
    const { paraText, tables } = await readDocxData(file);
    let examDate = '';
    for (const ln of paraText.split('\n')) {
      if (ln.toLowerCase().includes('date of exam') || ln.toLowerCase().includes('exam date')) {
        examDate = normDate(ln);
        if (examDate) break;
      }
    }
    if (!examDate) examDate = normDate(paraText + '\n' + tables.flat(2).join(' '));
    const ptL = paraText.toLowerCase();
    const defaultRole = (ptL.includes('regional officer') && !ptL.includes('co-ordinator') && !ptL.includes('coordinator'))
      ? 'Regional_Officer' : inferRoleFromTextBlock(paraText);
    return extractCorrigendumFromTables(tables, examDate, file.name, divisionTag, defaultRole);
  }
  if (ext === 'pdf') {
    const { allText, pages } = await readPdfData(file);
    if (!allText) {
      throw new Error(`'${file.name}' is a scanned image PDF with no selectable text.\nPlease convert it to Word (.docx) or Excel (.xlsx) and upload that file.`);
    }
    let examDate = '';
    for (const ln of allText.split('\n')) {
      if (ln.toLowerCase().includes('date of exam') || ln.toLowerCase().includes('exam date')) {
        examDate = normDate(ln);
        if (examDate) break;
      }
    }
    if (!examDate) {
      const dts = extractAllDates(allText);
      examDate = dts.length ? dts[dts.length - 1] : '';
    }
    const atL = allText.toLowerCase();
    const defaultRole = (atL.includes('regional officer') && !atL.includes('co-ordinator') && !atL.includes('coordinator'))
      ? 'Regional_Officer' : '';
    const tables = pages.map((p) => p.rows).filter((r) => r.length >= 2);
    return extractCorrigendumFromTables(tables, examDate, file.name, divisionTag, defaultRole);
  }
  if (ext === 'xlsx' || ext === 'xls') {
    const wb = await readExcelWorkbook(file);
    const all = [];
    for (const sheet of wb.SheetNames) {
      const rowsList = sheetToRows(wb.Sheets[sheet]).map((r) => r.map(cleanCell));
      if (!rowsList.length) continue;
      const topTxt = rowsList.slice(0, 6).map((r) => r.join(' ')).join('\n');
      const examDate = normDate(topTxt) || normDate(sheet);
      const tL = topTxt.toLowerCase();
      const defaultRole = (tL.includes('regional officer') && !tL.includes('co-ordinator') && !tL.includes('coordinator'))
        ? 'Regional_Officer' : '';
      all.push(...extractCorrigendumFromTables([rowsList], examDate, `${file.name} [${sheet}]`, divisionTag, defaultRole));
    }
    return all;
  }
  return [];
}

function extractNameKey(personText) {
  const s = stripBoldMarkers(personText);
  if (!s) return '';
  let namePart = s.split('\n')[0].split(',')[0].trim();
  namePart = namePart.replace(/^\s*\d+\s*[.)]\s*/, '');
  namePart = namePart.replace(/\b(s\/shri|shri|smt|ms|dr|mr|mrs)\.?\s*/gi, '');
  namePart = namePart.split(/\b(?:os|ch\.?\s*os|sr\.?\s*clerk|jr\.?\s*clerk|clerk|apo|adme|adee|adfm|adste|cdo|acm|pro|osd|acms|dmo|je|tech|teacher|principal)\//i)[0];
  return namePart.toLowerCase().replace(/[^a-z]/g, '');
}

function blockMatchesOld(blockText, oldPhones, oldNameKey, oldRaw = '') {
  const plain = stripBoldMarkers(blockText);
  if (oldPhones && oldPhones.length) {
    const compactB = plain.replace(/\s+/g, '');
    if (oldPhones.some((p) => compactB.includes(p))) return true;
  }
  if (oldNameKey && oldNameKey.length >= 4) {
    const bAlpha = plain.toLowerCase().replace(/[^a-z]/g, '');
    if (bAlpha.includes(oldNameKey)) return true;
  }
  if (oldRaw) {
    let firstLine = stripBoldMarkers(oldRaw).split('\n')[0].split(',')[0];
    firstLine = firstLine.replace(/\b(s\/shri|shri|smt|ms|dr|mr|mrs)\.?\s*/gi, '');
    const words = (firstLine.match(/[A-Za-z]{5,}/g) || []).map((w) => w.toLowerCase());
    const plainWords = new Set(plain.toLowerCase().match(/[a-z]{5,}/g) || []);
    const skip = new Set(['kumar', 'singh', 'sharma', 'officer', 'clerk', 'teacher', 'principal', 'division', 'railway']);
    const distinct = words.filter((w) => !skip.has(w));
    if (distinct.length && distinct.every((w) => plainWords.has(w))) return true;
  }
  return false;
}

function replacePersonInMultilineCell(cellText, oldPhones, oldNameKey, newEntryBold, oldRaw = '') {
  if (!cellText.trim()) return { text: cellText, ok: false };
  const blocks = cellText.trim().split(/(?=(?:^|\n)\s*\d+\s*[.)]\s*)/).filter((b) => b.trim());
  if (blocks.length > 1) {
    let replaced = false;
    const out = blocks.map((b) => {
      if (blockMatchesOld(b, oldPhones, oldNameKey, oldRaw)) {
        const pm = /^(\s*\d+\s*[.)]\s*)/.exec(b.replace(/^\n+/, ''));
        const prefix = pm ? pm[1] : '';
        replaced = true;
        return prefix + newEntryBold;
      }
      return b.replace(/^\n+|\n+$/g, '');
    });
    return { text: replaced ? out.join('\n') : cellText, ok: replaced };
  }
  if (blockMatchesOld(cellText, oldPhones, oldNameKey, oldRaw)) {
    return { text: newEntryBold, ok: true };
  }
  return { text: cellText, ok: false };
}

function rowInScope(row, cityKey, useFullScope = true) {
  const rCity = normCity(row.City);
  const rCode = cleanCell(row.Centre_Code);
  const rName = cleanCell(row.Centre_Name).toLowerCase();
  const rNameCity = normCity(rName);
  const combined = `${rCode} ${rName}`;

  if (RO_CORR_SCOPE[cityKey]) {
    const cfg = RO_CORR_SCOPE[cityKey];
    const cities = useFullScope ? cfg.fullCities : cfg.exactCities;
    const tokens = useFullScope ? cfg.fullTokens : cfg.exactTokens;
    if (cities.has(rCity) || cities.has(rNameCity)) return true;
    if (tokens.some((tok) => combined.includes(tok))) return true;
    return false;
  }
  return Boolean(cityKey) && (rCity === cityKey || rNameCity === cityKey);
}

function applyCorrigenda(rows, changes) {
  const log = [];
  if (!rows.length || !changes.length) return { rows, log };

  const out = rows.map((r) => ({ ...r, Changed_Tags: cleanCell(r.Changed_Tags) }));

  for (const ch of changes) {
    const col = ch.Target_Col;
    if (!col || !STANDARD_COLS.includes(col)) {
      log.push({ ...ch, Centres_Updated: '', Event_Labels: '', Status: 'SKIPPED (Unknown Role)' });
      continue;
    }

    const newClean = stripDatesFromPersonText(ch.New) || cleanCell(ch.New);
    const newBold = `[[B]]${newClean}[[/B]]`;
    const oldRaw = cleanCell(ch.Old);
    const oldPhones = (ch.Old_Phones && ch.Old_Phones.length) ? ch.Old_Phones : extractPhones(oldRaw);
    const oldNameKey = extractNameKey(oldRaw);

    const chDate = cleanCell(ch.Date);
    const chCode = cleanCell(ch.Centre_Code);
    const chCityKey = normCity(ch.City || ch.Centre_Name);

    const dateIdxs = [];
    out.forEach((r, i) => { if (r.Date === chDate) dateIdxs.push(i); });
    if (!dateIdxs.length) {
      log.push({ ...ch, Centres_Updated: '', Event_Labels: '', Status: 'NOT FOUND (Date mismatch)' });
      continue;
    }

    let matchedIdxs = [];
    let cityMode = false;

    if (chCode) {
      matchedIdxs = dateIdxs.filter((i) => out[i].Centre_Code === chCode);
      if (!matchedIdxs.length) {
        log.push({ ...ch, Centres_Updated: '', Event_Labels: '', Status: 'NOT FOUND (Date/Centre mismatch)' });
        continue;
      }
    } else if (chCityKey) {
      cityMode = true;
      const fullIdxs = dateIdxs.filter((i) => rowInScope(out[i], chCityKey, true));
      const exactIdxs = dateIdxs.filter((i) => rowInScope(out[i], chCityKey, false));
      if (!fullIdxs.length) {
        log.push({ ...ch, Centres_Updated: '', Event_Labels: '', Status: `NOT FOUND (No centres for city '${ch.City || chCityKey}')` });
        continue;
      }
      if (oldPhones.length || oldNameKey) {
        matchedIdxs = fullIdxs.filter((i) => blockMatchesOld(String(out[i][col] || ''), oldPhones, oldNameKey, oldRaw));
        if (!matchedIdxs.length) {
          const blankExact = exactIdxs.filter((i) => !cleanCell(out[i][col]));
          if (blankExact.length) matchedIdxs = blankExact;
        }
        if (!matchedIdxs.length) {
          log.push({ ...ch, Centres_Updated: '', Event_Labels: '', Status: 'NO MATCH IN CITY SCOPE (Old officer not found)' });
          continue;
        }
      } else {
        matchedIdxs = exactIdxs.length ? exactIdxs : fullIdxs;
      }
    } else {
      log.push({ ...ch, Centres_Updated: '', Event_Labels: '', Status: 'NOT FOUND (Missing Centre Code & City)' });
      continue;
    }

    const updatedCodes = [];
    const updatedLabels = [];
    for (const idx of matchedIdxs) {
      let appliedCol = col;
      const oldVal = String(out[idx][col] || '');
      let rowUpdated = false;

      if (col === 'Supervisors') {
        const res = replacePersonInMultilineCell(oldVal, oldPhones, oldNameKey, newBold, oldRaw);
        if (res.ok) {
          out[idx][col] = res.text;
          rowUpdated = true;
        } else if (!cityMode) {
          for (const altCol of ['ST_Staff', 'Addl_Coordinator']) {
            const altRes = replacePersonInMultilineCell(String(out[idx][altCol] || ''), oldPhones, oldNameKey, newBold, oldRaw);
            if (altRes.ok) {
              out[idx][altCol] = altRes.text;
              appliedCol = altCol;
              rowUpdated = true;
              break;
            }
          }
          if (!rowUpdated && !oldVal.trim()) {
            out[idx][col] = newBold;
            rowUpdated = true;
          }
        }
      } else {
        out[idx][col] = newBold;
        rowUpdated = true;
      }

      if (rowUpdated) {
        const codeLbl = cleanCell(out[idx].Centre_Code) || cleanCell(out[idx].City) || `R${idx + 1}`;
        if (!updatedCodes.includes(codeLbl)) updatedCodes.push(codeLbl);
        const evLbl = out[idx].Event_Type === 'Mock Test' ? `Mock Test - ${chDate}` : chDate;
        if (!updatedLabels.includes(evLbl)) updatedLabels.push(evLbl);

        const tags = cleanCell(out[idx].Changed_Tags).split(',').filter(Boolean);
        if (!tags.includes(appliedCol)) tags.push(appliedCol);
        out[idx].Changed_Tags = tags.join(',');
      }
    }

    log.push({
      ...ch,
      Centres_Updated: updatedCodes.join(', '),
      Event_Labels: updatedLabels.join('|'),
      Status: updatedCodes.length ? 'APPLIED' : 'NO MATCH IN CELL'
    });
  }

  return { rows: out, log };
}

// ---------------------------------------------------------------------------
// Date Label Sorting
// ---------------------------------------------------------------------------
function eventLabelSortKey(lbl) {
  const isMock = lbl.startsWith('Mock Test - ');
  const dt = isMock ? lbl.replace('Mock Test - ', '') : lbl;
  const dObj = parseDdmmyyyy(dt);
  return (dObj ? dObj.getTime() : Number.MAX_SAFE_INTEGER) + (isMock ? 0 : 1);
}

function getAllEventLabels(rows) {
  const set = new Set();
  for (const r of rows) {
    if (!r.Date) continue;
    set.add(r.Event_Type === 'Mock Test' ? `Mock Test - ${r.Date}` : r.Date);
  }
  return Array.from(set).sort((a, b) => eventLabelSortKey(a) - eventLabelSortKey(b));
}

function filterRowsForLabel(rows, lbl) {
  const isMock = lbl.startsWith('Mock Test - ');
  const dt = isMock ? lbl.replace('Mock Test - ', '') : lbl;
  const ev = isMock ? 'Mock Test' : 'Exam';
  return rows.filter((r) => r.Date === dt && r.Event_Type === ev);
}

function safeTitle(title) {
  return String(title || 'Exam').replace(/[^\w\- ]+/g, '_').trim() || 'Exam';
}

// ---------------------------------------------------------------------------
// Pure Black-and-White PDF Generation (jsPDF + AutoTable with inline bold)
// ---------------------------------------------------------------------------
function tokenizeRichLines(rawText) {
  // Returns array of logical lines; each line is array of { text, bold } chunks
  const logical = [];
  let bold = false;
  const parts = cleanCell(rawText).split('\n');
  for (const p of parts) {
    const tokens = [];
    const segs = p.split(/(\[\[B\]\]|\[\[\/B\]\])/);
    for (const seg of segs) {
      if (seg === '[[B]]') bold = true;
      else if (seg === '[[/B]]') bold = false;
      else if (seg) tokens.push({ text: seg, bold });
    }
    logical.push(tokens);
  }
  return logical;
}

function wrapRichText(doc, rawText, maxWidthMm, fontSizePt) {
  const logical = tokenizeRichLines(rawText);
  const wrapped = [];
  doc.setFontSize(fontSizePt);

  for (const lineTokens of logical) {
    if (!lineTokens.length) {
      wrapped.push([]);
      continue;
    }
    // Split tokens into word + whitespace atoms while preserving bold state
    const atoms = [];
    for (const tk of lineTokens) {
      const pieces = tk.text.match(/(\s+|\S+)/g) || [];
      for (const pc of pieces) {
        doc.setFont('helvetica', tk.bold ? 'bold' : 'normal');
        const w = doc.getTextWidth(pc);
        atoms.push({ text: pc, bold: tk.bold, width: w, isSpace: /^\s+$/.test(pc) });
      }
    }

    let curLine = [];
    let curW = 0;
    for (const atom of atoms) {
      if (!curLine.length && atom.isSpace) continue;
      if (curW + atom.width > maxWidthMm && curLine.length > 0) {
        if (atom.isSpace) continue;
        // Trim trailing space
        while (curLine.length && curLine[curLine.length - 1].isSpace) {
          curW -= curLine.pop().width;
        }
        wrapped.push(curLine);
        curLine = [atom];
        curW = atom.width;
      } else {
        curLine.push(atom);
        curW += atom.width;
      }
    }
    if (curLine.length) {
      while (curLine.length && curLine[curLine.length - 1].isSpace) curLine.pop();
      if (curLine.length) wrapped.push(curLine);
    }
  }
  return wrapped.length ? wrapped : [[]];
}

function buildBwPdf(rows, examTitle, label, model) {
  const { jsPDF } = window.jspdf;
  const isMock = label.startsWith('Mock Test - ');
  const dt = isMock ? label.replace('Mock Test - ', '') : label;
  const pdfTitle = `Nominations ${isMock ? `${examTitle} (MOCK TEST)` : examTitle}   Date: ${dt}`;

  const doc = new jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' });
  doc.setTextColor(0, 0, 0);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(11);
  doc.text(pdfTitle, 148.5, 11, { align: 'center' });

  const isAS = model === 'AS';
  const marginX = isAS ? 6.5 : 5.0;
  const fontSize = isAS ? 7.5 : 6.8;
  const headFontSize = isAS ? 8.0 : 7.0;
  const lineH = fontSize * 0.352778 * 1.3;
  const padX = 1.6;
  const padY = 1.5;

  const colWidths = isAS
    ? [22, 11, 81, 60, 60, 16, 16, 16]          // sum = 282 mm (usable 284 mm)
    : [17.5, 8.5, 44, 30, 31.5, 30, 58, 30, 12, 12, 12]; // sum = 285.5 mm (usable 287 mm)

  const head = isAS
    ? [[
        'Date of Exam', 'Sl No.', 'Centre Name, Address & Centre Code',
        'Centre Co-ordinator\n(Shri./Smt./Ms.)',
        'Additional Centre Co-ordinator\n(Shri./Smt./Ms.)',
        'S1', 'S2', 'S3'
      ]]
    : [[
        'Date of\nExam', 'Sl\nNo.', 'Centre Name, Address & Centre Code',
        'Regional Officer\n(Shri./Ms./Smt.)',
        'Centre Co-ordinator\n(Shri./Smt./Ms.)',
        'Additional Centre\nCo-ordinator',
        'Supervisors nominated\n(Shri./Smt./Ms.)',
        'S&T Staff', 'S1', 'S2', 'S3'
      ]];

  const centerCols = isAS ? new Set([0, 1, 5, 6, 7]) : new Set([0, 1, 8, 9, 10]);

  const rawBody = rows.map((r, i) => (
    isAS
      ? [r.Date, String(i + 1), r.Centre_Name, r.Centre_Coordinator, r.Addl_Coordinator || 'NIL', r.S1, r.S2, r.S3]
      : [r.Date, String(i + 1), r.Centre_Name, r.Regional_Officer, r.Centre_Coordinator, r.Addl_Coordinator || 'NIL', r.Supervisors, r.ST_Staff, r.S1, r.S2, r.S3]
  ));

  const columnStyles = {};
  colWidths.forEach((w, idx) => {
    columnStyles[idx] = { cellWidth: w, halign: centerCols.has(idx) ? 'center' : 'left' };
  });

  // Pre-wrap every body cell for exact bold-aware line heights
  const wrappedCache = rawBody.map((row) =>
    row.map((cellVal, ci) => wrapRichText(doc, cellVal, colWidths[ci] - padX * 2, fontSize))
  );

  const blankBody = rawBody.map((row) => row.map(() => ''));

  doc.autoTable({
    startY: 14.5,
    margin: { left: marginX, right: marginX, top: 10, bottom: 10 },
    head,
    body: blankBody,
    theme: 'grid',
    showHead: 'everyPage',
    rowPageBreak: 'avoid',
    styles: {
      font: 'helvetica',
      fontSize,
      fillColor: [255, 255, 255],
      textColor: [0, 0, 0],
      lineColor: [0, 0, 0],
      lineWidth: 0.21,
      cellPadding: { top: padY, right: padX, bottom: padY, left: padX },
      valign: 'top',
      overflow: 'linebreak'
    },
    headStyles: {
      font: 'helvetica',
      fontSize: headFontSize,
      fontStyle: 'bold',
      fillColor: [255, 255, 255],
      textColor: [0, 0, 0],
      halign: 'center',
      valign: 'middle',
      lineColor: [0, 0, 0],
      lineWidth: 0.25,
      cellPadding: { top: 2, right: 1.2, bottom: 2, left: 1.2 }
    },
    columnStyles,
    didParseCell(data) {
      if (data.section === 'body') {
        const lines = wrappedCache[data.row.index]?.[data.column.index] || [[]];
        const neededH = Math.max(6, lines.length * lineH + padY * 2);
        data.cell.styles.minCellHeight = neededH;
      }
    },
    didDrawCell(data) {
      if (data.section === 'head') {
        // Stronger bottom border under table header row (1 pt black)
        doc.setDrawColor(0, 0, 0);
        doc.setLineWidth(0.38);
        doc.line(data.cell.x, data.cell.y + data.cell.height, data.cell.x + data.cell.width, data.cell.y + data.cell.height);
        return;
      }
      if (data.section === 'body') {
        const lines = wrappedCache[data.row.index]?.[data.column.index] || [];
        doc.setTextColor(0, 0, 0);
        doc.setFontSize(fontSize);
        const baselineStart = data.cell.y + padY + fontSize * 0.352778 * 0.88;
        const isCentered = centerCols.has(data.column.index);

        lines.forEach((lineAtoms, li) => {
          const y = baselineStart + li * lineH;
          if (y > data.cell.y + data.cell.height - 0.5) return;
          let x = data.cell.x + padX;
          if (isCentered) {
            const totalW = lineAtoms.reduce((acc, a) => acc + a.width, 0);
            x = data.cell.x + (data.cell.width - totalW) / 2;
          }
          for (const a of lineAtoms) {
            doc.setFont('helvetica', a.bold ? 'bold' : 'normal');
            doc.text(a.text, x, y);
            x += a.width;
          }
        });
      }
    }
  });

  const prefix = isMock ? `MockTest_${dt}` : dt;
  const st = safeTitle(examTitle);
  const filename = isAS ? `AS_${prefix}_${st}.pdf` : `${prefix}_${st}_Full.pdf`;
  return { filename, blob: doc.output('blob') };
}

function buildCombinedExcelBlob(masterRows, corrLog, examTitle) {
  const wb = XLSX.utils.book_new();
  const stripCols = ['Regional_Officer', 'Centre_Coordinator', 'Addl_Coordinator', 'Supervisors', 'ST_Staff'];
  const cleanRows = masterRows.map((r) => {
    const copy = {};
    for (const c of STANDARD_COLS) {
      copy[c] = stripCols.includes(c) ? stripBoldMarkers(r[c]) : cleanCell(r[c]);
    }
    return copy;
  });

  const safeSheet = (name) => String(name).replace(/[\\/:*?[\]]/g, '_').slice(0, 31);
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(cleanRows, { header: STANDARD_COLS }), 'All_Nominations');

  for (const lbl of getAllEventLabels(masterRows)) {
    const isMock = lbl.startsWith('Mock Test - ');
    const dt = isMock ? lbl.replace('Mock Test - ', '') : lbl;
    const ev = isMock ? 'Mock Test' : 'Exam';
    const dayRows = cleanRows.filter((r) => r.Date === dt && r.Event_Type === ev);
    if (dayRows.length) {
      XLSX.utils.book_append_sheet(
        wb,
        XLSX.utils.json_to_sheet(dayRows, { header: STANDARD_COLS }),
        safeSheet(isMock ? `Mock_${dt}` : dt)
      );
    }
  }

  if (corrLog && corrLog.length) {
    const logClean = corrLog.map((x) => ({
      ...x,
      Old_Phones: Array.isArray(x.Old_Phones) ? x.Old_Phones.join(', ') : String(x.Old_Phones || '')
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(logClean), 'Corrigendum_Log');
  }

  const masterOut = masterRows.map((r) => {
    const copy = {};
    for (const c of STANDARD_COLS) copy[c] = cleanCell(r[c]);
    return copy;
  });
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(masterOut, { header: STANDARD_COLS }), 'Master_State');

  const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  return {
    filename: `Combined_${safeTitle(examTitle)}.xlsx`,
    blob: new Blob([wbout], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })
  };
}

function triggerDownload(blob, filename) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  setTimeout(() => {
    URL.revokeObjectURL(url);
    a.remove();
  }, 1500);
}

async function exportBundleZip(labels, zipLabel) {
  const zip = new JSZip();
  for (const lbl of labels) {
    const dayRows = filterRowsForLabel(state.masterRows, lbl);
    if (!dayRows.length) continue;
    const asPdf = buildBwPdf(dayRows, state.examTitle, lbl, 'AS');
    const fullPdf = buildBwPdf(dayRows, state.examTitle, lbl, 'Full');
    zip.file(asPdf.filename, asPdf.blob);
    zip.file(fullPdf.filename, fullPdf.blob);
  }
  const excelObj = buildCombinedExcelBlob(state.masterRows, state.corrLog, state.examTitle);
  zip.file(excelObj.filename, excelObj.blob);

  const zipBlob = await zip.generateAsync({ type: 'blob' });
  const zipName = `${zipLabel}_${safeTitle(state.examTitle)}.zip`;
  triggerDownload(zipBlob, zipName);
  return { zipName, pdfCount: labels.length * 2, excelName: excelObj.filename };
}

// ---------------------------------------------------------------------------
// On-Device Persistence (IndexedDB)
// ---------------------------------------------------------------------------
const IDB_NAME = 'rrb_nom_builder_db';
const IDB_STORE = 'app_state';

function idbOpen() {
  return new Promise((resolve, reject) => {
    if (!window.indexedDB) return resolve(null);
    const req = indexedDB.open(IDB_NAME, 1);
    req.onupgradeneeded = () => {
      if (!req.result.objectStoreNames.contains(IDB_STORE)) {
        req.result.createObjectStore(IDB_STORE);
      }
    };
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  });
}

async function saveStateLocal() {
  try {
    const db = await idbOpen();
    if (!db) return;
    state.savedAt = new Date().toISOString();
    const tx = db.transaction(IDB_STORE, 'readwrite');
    tx.objectStore(IDB_STORE).put({
      masterRows: state.masterRows,
      corrLog: state.corrLog,
      examTitle: state.examTitle,
      savedAt: state.savedAt
    }, 'current');
    updateStorageInfo();
  } catch (e) {
    // Non-fatal
  }
}

async function loadStateLocal() {
  try {
    const db = await idbOpen();
    if (!db) return;
    const tx = db.transaction(IDB_STORE, 'readonly');
    const req = tx.objectStore(IDB_STORE).get('current');
    await new Promise((resolve) => {
      req.onsuccess = () => {
        if (req.result && Array.isArray(req.result.masterRows) && req.result.masterRows.length) {
          state.masterRows = req.result.masterRows;
          state.corrLog = req.result.corrLog || [];
          state.examTitle = req.result.examTitle || 'CEN 06/2026';
          state.savedAt = req.result.savedAt || null;
        }
        resolve();
      };
      req.onerror = () => resolve();
    });
  } catch (e) {
    // Ignore
  }
}

async function clearStateLocal() {
  const db = await idbOpen();
  if (db) {
    const tx = db.transaction(IDB_STORE, 'readwrite');
    tx.objectStore(IDB_STORE).delete('current');
  }
  state.masterRows = [];
  state.corrLog = [];
  state.savedAt = null;
  refreshAllViews();
  setStatus('Saved schedule cleared from device.', 'info');
}

// ---------------------------------------------------------------------------
// UI Rendering & Interactions
// ---------------------------------------------------------------------------
const $ = (id) => document.getElementById(id);

function setStatus(msg, type = 'info') {
  const el = $('statusBar');
  el.textContent = msg;
  el.className = `status-banner ${type}`;
}

function showLoader(msg) {
  $('loaderText').textContent = msg || 'Processing locally...';
  $('loader').classList.remove('hidden');
}

function hideLoader() {
  $('loader').classList.add('hidden');
}

function showModal(title, body) {
  $('modalTitle').textContent = title;
  $('modalBody').textContent = body;
  $('modal').classList.remove('hidden');
}

function switchTab(tabId) {
  document.querySelectorAll('.tab-panel').forEach((p) => p.classList.toggle('active', p.id === tabId));
  document.querySelectorAll('.nav-btn').forEach((b) => b.classList.toggle('active', b.dataset.tab === tabId));
  window.scrollTo({ top: 0, behavior: 'instant' });
}

function renderFileList(elId, files, emptyText) {
  const el = $(elId);
  if (!files || !files.length) {
    el.textContent = emptyText;
    el.className = 'file-list empty';
  } else {
    el.textContent = files.map((f) => f.name).join(', ');
    el.className = 'file-list';
  }
}

function formatRichHtmlWithPhones(rawText) {
  if (!rawText) return '<span style="color:#777">NIL</span>';
  const parts = cleanCell(rawText).split(/(\[\[B\]\]|\[\[\/B\]\])/);
  let bold = false;
  let html = '';
  for (const seg of parts) {
    if (seg === '[[B]]') { bold = true; html += '<strong>'; }
    else if (seg === '[[/B]]') { bold = false; html += '</strong>'; }
    else if (seg) {
      let esc = escapeHtml(seg);
      // Turn 10-digit Indian mobile numbers into tap-to-call links
      esc = esc.replace(/(?<!\d)([6-9]\d{4})\s?(\d{5})(?!\d)/g, (m, a, b) => `<a class="tel-link" href="tel:${a}${b}">${m}</a>`);
      html += esc;
    }
  }
  if (bold) html += '</strong>';
  return html;
}

function updateStorageInfo() {
  const el = $('storageInfo');
  if (!state.masterRows.length) {
    el.textContent = 'No schedule saved on device.';
    return;
  }
  const labels = getAllEventLabels(state.masterRows);
  const when = state.savedAt ? new Date(state.savedAt).toLocaleString() : 'just now';
  el.textContent = `${state.examTitle} • ${state.masterRows.length} rows • ${labels.length} day(s) • Saved: ${when}`;
}

function refreshDateDropdowns(preferLabel = '') {
  const labels = getAllEventLabels(state.masterRows);
  for (const id of ['viewDateSelect', 'exportDateSelect']) {
    const sel = $(id);
    const prev = preferLabel || sel.value;
    sel.innerHTML = '';
    if (!labels.length) {
      const opt = document.createElement('option');
      opt.value = '';
      opt.textContent = 'No dates loaded';
      sel.appendChild(opt);
      continue;
    }
    for (const lbl of labels) {
      const opt = document.createElement('option');
      opt.value = lbl;
      opt.textContent = lbl;
      sel.appendChild(opt);
    }
    if (prev && labels.includes(prev)) sel.value = prev;
  }
}

function renderCards() {
  const container = $('cardsContainer');
  const stats = $('dayStats');
  const lbl = $('viewDateSelect').value;
  if (!state.masterRows.length || !lbl) {
    stats.innerHTML = '';
    container.innerHTML = `<div class="card empty-state"><p>No schedule loaded yet.</p><p class="card-hint">Go to <strong>Files</strong> to combine divisions, or <strong>Patch</strong> to load an existing <code>Combined_*.xlsx</code>.</p></div>`;
    return;
  }

  const q = $('searchInput').value.trim().toLowerCase();
  const dayRows = filterRowsForLabel(state.masterRows, lbl);
  const visible = q
    ? dayRows.filter((r) => STANDARD_COLS.some((c) => String(r[c] || '').toLowerCase().includes(q)))
    : dayRows;

  let totalCand = 0;
  let changedCnt = 0;
  for (const r of dayRows) {
    for (const sh of ['S1', 'S2', 'S3']) {
      const n = parseInt(String(r[sh] || '').replace(/[^\d]/g, ''), 10);
      if (!Number.isNaN(n)) totalCand += n;
    }
    if (cleanCell(r.Changed_Tags)) changedCnt++;
  }

  stats.innerHTML =
    `<span class="stat-chip">${visible.length}/${dayRows.length} Centres</span>` +
    (totalCand ? `<span class="stat-chip">${totalCand.toLocaleString()} Candidates</span>` : '') +
    (changedCnt ? `<span class="stat-chip bold-chip">${changedCnt} Updated</span>` : '');

  if (!visible.length) {
    container.innerHTML = `<div class="card empty-state"><p>No centres match "${escapeHtml(q)}".</p></div>`;
    return;
  }

  container.innerHTML = visible.map((r, i) => {
    const tags = cleanCell(r.Changed_Tags);
    const hasChange = Boolean(tags);
    const roleHtml = (label, key) => `
      <div class="role-row">
        <div class="role-label">${label}${tags.split(',').includes(key) ? ' &bull; <strong>UPDATED</strong>' : ''}</div>
        <div class="role-val">${formatRichHtmlWithPhones(r[key])}</div>
      </div>`;
    return `
      <article class="centre-card">
        <div class="centre-card-head">
          <div>
            <span class="centre-badge">#${i + 1}</span>
            ${r.Division ? `<span class="centre-badge">${escapeHtml(r.Division)}</span>` : ''}
            ${r.Centre_Code ? `<span class="centre-badge">${escapeHtml(r.Centre_Code)}</span>` : ''}
            ${hasChange ? `<span class="centre-badge changed">BOLD UPDATED</span>` : ''}
            <h4 class="centre-title">${escapeHtml(r.Centre_Name)}</h4>
          </div>
          <div class="shift-pills">
            <div class="shift-pill"><span>S1</span>${escapeHtml(r.S1 || '-')}</div>
            <div class="shift-pill"><span>S2</span>${escapeHtml(r.S2 || '-')}</div>
            <div class="shift-pill"><span>S3</span>${escapeHtml(r.S3 || '-')}</div>
          </div>
        </div>
        ${roleHtml('Regional Officer (RO)', 'Regional_Officer')}
        ${roleHtml('Centre Co-ordinator', 'Centre_Coordinator')}
        ${roleHtml('Additional Co-ordinator', 'Addl_Coordinator')}
        ${roleHtml('Supervisors', 'Supervisors')}
        ${roleHtml('S&T / Server Room Staff', 'ST_Staff')}
      </article>
    `;
  }).join('');
}

function renderCorrLog() {
  $('corrLogCount').textContent = String(state.corrLog.length);
  const el = $('corrLogContainer');
  if (!state.corrLog.length) {
    el.innerHTML = '<p class="empty-msg">No corrigenda applied yet.</p>';
    return;
  }
  el.innerHTML = state.corrLog.slice().reverse().map((x) => {
    const ok = x.Status === 'APPLIED';
    return `
      <div class="log-item ${ok ? 'applied' : 'missed'}">
        <strong>${escapeHtml(x.Status)}</strong> &bull; ${escapeHtml(x.Date || 'No date')} &bull; ${escapeHtml(x.Target_Col || x.Role_Raw || '')}<br/>
        <span>Centre(s): ${escapeHtml(x.Centres_Updated || x.Centre_Code || x.City || '-')}</span><br/>
        <span>New: ${escapeHtml(stripDatesFromPersonText(x.New || '').replace(/\n/g, ', '))}</span>
      </div>`;
  }).join('');
}

function refreshAllViews(preferLabel = '') {
  $('examTitleInput').value = state.examTitle;
  refreshDateDropdowns(preferLabel);
  renderCards();
  renderCorrLog();
  updateStorageInfo();
  const sum = $('loadedSummary');
  if (state.masterRows.length) {
    const lbls = getAllEventLabels(state.masterRows);
    sum.classList.remove('hidden');
    sum.textContent = `Active: ${state.examTitle} • ${state.masterRows.length} rows across ${lbls.length} day(s)`;
  } else {
    sum.classList.add('hidden');
  }
}

// ---------------------------------------------------------------------------
// Core Workflows
// ---------------------------------------------------------------------------
async function handleCombine() {
  const hasAny = ['TVC', 'PGT', 'MDU'].some((k) => state.divFiles[k].length > 0);
  if (!hasAny) {
    showModal('No Files', 'Upload at least one division nomination file (TVC, PGT, or MDU) first.');
    return;
  }
  if (!window.XLSX || !window.JSZip) {
    showModal('Offline Library Missing', 'Connect to the internet once so the app can cache its Excel/Word/PDF libraries.');
    return;
  }

  showLoader('Combining division nominations & schedule...');
  try {
    let allRecs = [];
    const allCens = [];
    const allRo = new Map();
    const allSt = new Map();
    const allChanges = [];
    let scheduleMap = new Map();

    for (const divKey of ['TVC', 'PGT', 'MDU']) {
      for (const f of state.divFiles[divKey]) {
        const res = await parseNominationFile(f, divKey);
        allRecs.push(...res.records);
        for (const c of res.cens) if (!allCens.includes(c)) allCens.push(c);
        for (const [k, v] of res.roMap.entries()) allRo.set(k, v);
        for (const [k, v] of res.stMap.entries()) appendUniqueStaff(allSt, k, v);
      }
    }

    if (state.scheduleFile) {
      const sRes = await parseCandidateSchedule(state.scheduleFile);
      scheduleMap = sRes.scheduleMap;
      for (const c of sRes.cens) if (!allCens.includes(c)) allCens.push(c);
    }

    for (const divKey of ['TVC', 'PGT', 'MDU']) {
      for (const cf of state.corrFiles[divKey]) {
        const chs = await parseCorrigendumFile(cf, divKey);
        allChanges.push(...chs);
      }
    }

    if (!allRecs.length) {
      hideLoader();
      showModal('No Data Found', 'No nomination rows could be extracted from the selected files.');
      return;
    }

    let removedOld = 0;
    if (scheduleMap.size && $('chkFilterSched').checked) {
      const fRes = filterToScheduleDates(allRecs, scheduleMap);
      allRecs = fRes.rows;
      removedOld = fRes.removed;
    }

    allRecs = enrichMasterRows(allRecs, allRo, allSt, scheduleMap);
    const appliedRes = applyCorrigenda(allRecs, allChanges);
    allRecs = appliedRes.rows;
    const mockRes = ensureMockTestNominations(allRecs);
    allRecs = mockRes.rows;

    state.masterRows = allRecs;
    state.corrLog = appliedRes.log;
    state.examTitle = allCens[0] || $('examTitleInput').value.trim() || 'CEN 06/2026';

    await saveStateLocal();
    refreshAllViews();
    hideLoader();

    const labels = getAllEventLabels(state.masterRows);
    const explicitMock = state.masterRows.filter((r) => r.Event_Type === 'Mock Test').length - mockRes.autoCount;
    const appliedCnt = state.corrLog.filter((x) => x.Status === 'APPLIED').length;

    setStatus(`Combined ${allRecs.length} rows | ${labels.length} day(s) | Ready to view & export.`, 'ok');
    showModal(
      'Combined Successfully',
      `Rows loaded: ${allRecs.length} across ${labels.length} day(s)\n` +
      `Mock Test rows: ${explicitMock} given, ${mockRes.autoCount} auto-generated\n` +
      `RO entries fetched: ${allRo.size}\n` +
      `S&T / Server Room entries: ${allSt.size}\n` +
      `Schedule entries loaded: ${scheduleMap.size}\n` +
      (removedOld ? `Old unscheduled rows filtered out: ${removedOld}\n` : '') +
      `Corrigenda applied: ${appliedCnt}/${state.corrLog.length}\n\n` +
      `Tip: Open the View tab to inspect cards, or Export to download B&W PDFs.`
    );
    switchTab('tabView');
  } catch (err) {
    hideLoader();
    setStatus(`Error: ${err.message}`, 'err');
    showModal('Parse Error', err.message || String(err));
  }
}

async function handleLoadCombinedExcel(file) {
  showLoader('Loading existing Combined Excel...');
  try {
    const wb = await readExcelWorkbook(file);
    const sheetName = wb.SheetNames.includes('Master_State') ? 'Master_State' : (wb.SheetNames.includes('All_Nominations') ? 'All_Nominations' : wb.SheetNames[0]);
    const rowsRaw = sheetToRows(wb.Sheets[sheetName]);
    if (rowsRaw.length < 2) throw new Error('Selected Excel sheet has no data rows.');

    const headers = rowsRaw[0].map(cleanCell);
    const rows = [];
    for (let r = 1; r < rowsRaw.length; r++) {
      const vals = rowsRaw[r];
      if (!vals.some((v) => v !== '')) continue;
      const obj = emptyRow();
      headers.forEach((h, ci) => {
        if (STANDARD_COLS.includes(h)) obj[h] = cleanCell(vals[ci]);
      });
      if (obj.Date || obj.Centre_Name) rows.push(obj);
    }

    let corrLog = [];
    if (wb.SheetNames.includes('Corrigendum_Log')) {
      const lr = sheetToRows(wb.Sheets['Corrigendum_Log']);
      if (lr.length >= 2) {
        const lh = lr[0].map(cleanCell);
        for (let r = 1; r < lr.length; r++) {
          const obj = {};
          lh.forEach((h, ci) => { obj[h] = cleanCell(lr[r][ci]); });
          corrLog.push(obj);
        }
      }
    }

    state.masterRows = rows;
    state.corrLog = corrLog;
    const cenFromName = findCens(file.name);
    if (cenFromName.length) state.examTitle = cenFromName[0];

    await saveStateLocal();
    refreshAllViews();
    hideLoader();
    setStatus(`Loaded ${rows.length} rows from ${file.name}. Ready for new corrigenda.`, 'ok');
    showModal(
      'Combined Excel Loaded',
      `Loaded ${rows.length} rows from ${file.name} (sheet: ${sheetName}).\n\n` +
      `Upload your new corrigendum file(s) below and tap 'Apply New Corrigendum Only'.`
    );
  } catch (err) {
    hideLoader();
    setStatus(`Load Error: ${err.message}`, 'err');
    showModal('Load Error', err.message || String(err));
  }
}

async function handleApplyCorrigendaOnly() {
  if (!state.masterRows.length) {
    showModal('No Schedule Loaded', 'First combine divisions in the Files tab or load an existing Combined_*.xlsx above.');
    return;
  }
  const hasCorr = ['TVC', 'PGT', 'MDU'].some((k) => state.corrFiles[k].length > 0);
  if (!hasCorr) {
    showModal('No Corrigendum Selected', 'Upload at least one corrigendum file under TVC, PGT, or MDU first.');
    return;
  }

  showLoader('Applying corrigendum & rebuilding affected PDFs...');
  try {
    const allChanges = [];
    for (const divKey of ['TVC', 'PGT', 'MDU']) {
      for (const cf of state.corrFiles[divKey]) {
        const chs = await parseCorrigendumFile(cf, divKey);
        allChanges.push(...chs);
      }
    }
    if (!allChanges.length) {
      hideLoader();
      showModal('No Changes Found', 'No valid corrigendum entries could be parsed from the uploaded file(s).');
      return;
    }

    const res = applyCorrigenda(state.masterRows, allChanges);
    state.masterRows = res.rows;
    state.corrLog.push(...res.log);
    await saveStateLocal();

    const applied = res.log.filter((x) => x.Status === 'APPLIED');
    const affectedSet = new Set();
    for (const x of applied) {
      if (x.Event_Labels) {
        for (const lbl of x.Event_Labels.split('|')) if (lbl) affectedSet.add(lbl);
      } else if (x.Date) {
        affectedSet.add(x.Date);
      }
    }
    const affectedLabels = Array.from(affectedSet).sort((a, b) => eventLabelSortKey(a) - eventLabelSortKey(b));

    refreshAllViews(affectedLabels[0] || '');

    let exportNote = '';
    if (applied.length && $('chkAutoExport').checked) {
      const bundle = await exportBundleZip(affectedLabels, 'Updated_PDFs');
      exportNote = `\n\nDownloaded: ${bundle.zipName}\nContains ${bundle.pdfCount} updated B&W PDF(s) + ${bundle.excelName} (all date tabs kept).`;
    }

    hideLoader();
    const lines = applied.slice(0, 15).map((x) => `• ${x.Date} | ${x.Centres_Updated} | ${x.Target_Col}`);
    if (applied.length > 15) lines.push(`...and ${applied.length - 15} more`);

    setStatus(`Patched ${applied.length}/${res.log.length} item(s) | Dates: ${affectedLabels.join(', ') || 'None'}`, applied.length ? 'ok' : 'warn');
    showModal(
      'Corrigendum Applied',
      `Applied ${applied.length} of ${res.log.length} change(s).\n` +
      `Concerned Date(s): ${affectedLabels.join(', ') || 'None'}\n\n` +
      lines.join('\n') +
      exportNote +
      `\n\nChanged persons appear in BOLD in View & PDFs.`
    );
  } catch (err) {
    hideLoader();
    setStatus(`Corrigendum Error: ${err.message}`, 'err');
    showModal('Corrigendum Parse Error', err.message || String(err));
  }
}

async function handleExportSingle(model, shareMode = false) {
  if (!state.masterRows.length) {
    showModal('No Data', 'Load or combine nominations first.');
    return;
  }
  const lbl = $('exportDateSelect').value;
  if (!lbl) return;
  const rows = filterRowsForLabel(state.masterRows, lbl);
  if (!rows.length) return;

  showLoader(`Generating ${model} PDF (B&W)...`);
  try {
    state.examTitle = $('examTitleInput').value.trim() || state.examTitle;
    const { filename, blob } = buildBwPdf(rows, state.examTitle, lbl, model);
    hideLoader();

    if (shareMode && navigator.canShare) {
      const pdfFile = new File([blob], filename, { type: 'application/pdf' });
      if (navigator.canShare({ files: [pdfFile] })) {
        await navigator.share({ title: filename, files: [pdfFile] });
        return;
      }
    }
    triggerDownload(blob, filename);
    setStatus(`Saved ${filename}`, 'ok');
    if (shareMode) {
      showModal('Downloaded', `Direct sharing is not supported in this browser mode — downloaded ${filename} instead.`);
    }
  } catch (err) {
    hideLoader();
    if (err.name !== 'AbortError') showModal('Export Error', err.message || String(err));
  }
}

async function handleExportAllZip() {
  if (!state.masterRows.length) {
    showModal('No Data', 'Load or combine nominations first.');
    return;
  }
  showLoader('Building ALL dates B&W PDFs + Excel ZIP...');
  try {
    state.examTitle = $('examTitleInput').value.trim() || state.examTitle;
    const labels = getAllEventLabels(state.masterRows);
    const bundle = await exportBundleZip(labels, 'All_Nominations');
    hideLoader();
    setStatus(`Downloaded ${bundle.zipName} (${bundle.pdfCount} PDFs + Excel)`, 'ok');
    showModal('Export Complete', `Downloaded ${bundle.zipName}\nContains:\n• ${bundle.pdfCount} B&W PDFs (AS & Full for ${labels.length} day(s))\n• ${bundle.excelName} (all date tabs + Master_State)`);
  } catch (err) {
    hideLoader();
    showModal('Export Error', err.message || String(err));
  }
}

function handleExportExcelOnly() {
  if (!state.masterRows.length) {
    showModal('No Data', 'Load or combine nominations first.');
    return;
  }
  state.examTitle = $('examTitleInput').value.trim() || state.examTitle;
  const ex = buildCombinedExcelBlob(state.masterRows, state.corrLog, state.examTitle);
  triggerDownload(ex.blob, ex.filename);
  setStatus(`Downloaded ${ex.filename}`, 'ok');
}

// ---------------------------------------------------------------------------
// Bootstrap & Event Wiring
// ---------------------------------------------------------------------------
function updateOnlineIndicator() {
  const dot = $('offlineBadge');
  if (navigator.onLine) {
    dot.textContent = 'Online';
    dot.classList.remove('offline');
  } else {
    dot.textContent = 'Offline';
    dot.classList.add('offline');
  }
}

async function init() {
  // Tabs
  document.querySelectorAll('.nav-btn').forEach((btn) => {
    btn.addEventListener('click', () => switchTab(btn.dataset.tab));
  });

  // Division nominations
  for (const divKey of ['TVC', 'PGT', 'MDU']) {
    $(`inputNom${divKey}`).addEventListener('change', (e) => {
      const files = Array.from(e.target.files || []);
      for (const f of files) {
        if (!state.divFiles[divKey].some((x) => x.name === f.name && x.size === f.size)) {
          state.divFiles[divKey].push(f);
        }
      }
      renderFileList(`listNom${divKey}`, state.divFiles[divKey], 'No file selected');
      e.target.value = '';
    });

    $(`inputCorr${divKey}`).addEventListener('change', (e) => {
      const files = Array.from(e.target.files || []);
      for (const f of files) {
        if (!state.corrFiles[divKey].some((x) => x.name === f.name && x.size === f.size)) {
          state.corrFiles[divKey].push(f);
        }
      }
      renderFileList(`listCorr${divKey}`, state.corrFiles[divKey], 'No corrigendum selected');
      e.target.value = '';
    });
  }

  document.querySelectorAll('[data-clear-nom]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const k = btn.dataset.clearNom;
      state.divFiles[k] = [];
      renderFileList(`listNom${k}`, [], 'No file selected');
    });
  });

  document.querySelectorAll('[data-clear-corr]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const k = btn.dataset.clearCorr;
      state.corrFiles[k] = [];
      renderFileList(`listCorr${k}`, [], 'No corrigendum selected');
    });
  });

  $('inputSchedule').addEventListener('change', (e) => {
    state.scheduleFile = (e.target.files && e.target.files[0]) || null;
    renderFileList('listSchedule', state.scheduleFile ? [state.scheduleFile] : [], 'No schedule file selected (optional)');
    e.target.value = '';
  });
  $('btnClearSchedule').addEventListener('click', () => {
    state.scheduleFile = null;
    renderFileList('listSchedule', [], 'No schedule file selected (optional)');
  });

  $('examTitleInput').addEventListener('input', (e) => {
    state.examTitle = e.target.value.trim() || 'CEN 06/2026';
  });

  $('inputCombinedExcel').addEventListener('change', (e) => {
    const f = e.target.files && e.target.files[0];
    if (f) handleLoadCombinedExcel(f);
    e.target.value = '';
  });

  $('btnCombine').addEventListener('click', handleCombine);
  $('btnApplyCorr').addEventListener('click', handleApplyCorrigendaOnly);

  // Sync single-day dropdowns across View & Export
  $('viewDateSelect').addEventListener('change', () => {
    $('exportDateSelect').value = $('viewDateSelect').value;
    renderCards();
  });
  $('exportDateSelect').addEventListener('change', () => {
    $('viewDateSelect').value = $('exportDateSelect').value;
    renderCards();
  });
  $('searchInput').addEventListener('input', renderCards);

  $('btnExportAS').addEventListener('click', () => handleExportSingle('AS', false));
  $('btnExportFull').addEventListener('click', () => handleExportSingle('Full', false));
  $('btnShareAS').addEventListener('click', () => handleExportSingle('AS', true));
  $('btnShareFull').addEventListener('click', () => handleExportSingle('Full', true));
  $('btnExportAllZip').addEventListener('click', handleExportAllZip);
  $('btnExportExcelOnly').addEventListener('click', handleExportExcelOnly);
  $('btnClearSaved').addEventListener('click', () => {
    if (confirm('Clear the saved schedule data from this phone?')) clearStateLocal();
  });

  $('modalClose').addEventListener('click', () => $('modal').classList.add('hidden'));

  // PWA install prompt
  window.addEventListener('beforeinstallprompt', (e) => {
    e.preventDefault();
    state.deferredInstallPrompt = e;
    $('btnInstall').classList.remove('hidden');
  });
  $('btnInstall').addEventListener('click', async () => {
    if (!state.deferredInstallPrompt) return;
    state.deferredInstallPrompt.prompt();
    await state.deferredInstallPrompt.userChoice;
    state.deferredInstallPrompt = null;
    $('btnInstall').classList.add('hidden');
  });

  window.addEventListener('online', updateOnlineIndicator);
  window.addEventListener('offline', updateOnlineIndicator);
  updateOnlineIndicator();

  // Register Service Worker (only works on https:// or localhost)
  if ('serviceWorker' in navigator && (location.protocol === 'https:' || location.hostname === 'localhost' || location.hostname === '127.0.0.1')) {
    navigator.serviceWorker.register('./sw.js').catch(() => {});
  }

  // Restore saved schedule from IndexedDB
  await loadStateLocal();
  refreshAllViews();
  if (state.masterRows.length) {
    setStatus(`Restored saved ${state.examTitle} schedule (${state.masterRows.length} rows).`, 'ok');
  }
}

document.addEventListener('DOMContentLoaded', init);
