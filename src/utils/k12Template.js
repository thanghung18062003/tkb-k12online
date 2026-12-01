import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import {
  cleanText,
  makeSlotKey,
  normalizeClassName,
  parseDayNumber,
  parseSessionCode,
} from './subjectMapper.js';

function colLetterToIndex(letter) {
  let idx = 0;
  for (let i = 0; i < letter.length; i++) {
    idx = idx * 26 + (letter.charCodeAt(i) - 64);
  }
  return idx - 1;
}

function splitCellRef(ref) {
  const m = String(ref || '').match(/^([A-Z]+)(\d+)$/i);
  if (!m) return null;
  return { col: m[1].toUpperCase(), row: Number(m[2]), colIdx: colLetterToIndex(m[1].toUpperCase()) };
}

function expandSqref(sqref) {
  const ranges = [];
  const parts = cleanText(sqref).split(/\s+/);
  for (const part of parts) {
    if (!part) continue;
    const [startStr, endStr] = part.split(':');
    const s = splitCellRef(startStr);
    const e = endStr ? splitCellRef(endStr) : s;
    if (s && e) {
      ranges.push({
        sCol: Math.min(s.colIdx, e.colIdx),
        eCol: Math.max(s.colIdx, e.colIdx),
        sRow: Math.min(s.row, e.row),
        eRow: Math.max(s.row, e.row),
      });
    }
  }
  return ranges;
}

function readRangeValues(wb, defaultSheetName, formulaText) {
  let expr = cleanText(formulaText);
  if (!expr) return [];
  if (expr.startsWith('=')) expr = expr.slice(1).trim();

  // Named range lookup
  if (wb.Workbook && Array.isArray(wb.Workbook.Names)) {
    const named = wb.Workbook.Names.find(
      (n) => cleanText(n.Name).toLowerCase() === expr.toLowerCase()
    );
    if (named && named.Ref) {
      expr = cleanText(named.Ref);
      if (expr.startsWith('=')) expr = expr.slice(1).trim();
    }
  }

  // Quoted inline list (e.g. "Toán,Ngữ văn,Vật lí")
  if (expr.startsWith('"') && expr.endsWith('"')) {
    const inner = expr.slice(1, -1);
    return inner
      .split(',')
      .map((item) => cleanText(item))
      .filter(Boolean);
  }

  // Sheet!Range reference
  let targetSheet = defaultSheetName;
  let rangePart = expr;
  const bangIdx = expr.lastIndexOf('!');
  if (bangIdx !== -1) {
    let rawSheet = expr.slice(0, bangIdx).trim();
    if (rawSheet.startsWith("'") && rawSheet.endsWith("'")) {
      rawSheet = rawSheet.slice(1, -1).replace(/''/g, "'");
    }
    targetSheet = rawSheet;
    rangePart = expr.slice(bangIdx + 1).trim();
  }

  const ws = wb.Sheets[targetSheet];
  if (!ws) return [];

  const cleanRange = rangePart.replace(/\$/g, '');
  let decoded;
  try {
    decoded = XLSX.utils.decode_range(cleanRange);
  } catch {
    return [];
  }

  const values = [];
  for (let r = decoded.s.r; r <= decoded.e.r; r++) {
    for (let c = decoded.s.c; c <= decoded.e.c; c++) {
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = ws[addr];
      if (cell) {
        const txt = cleanText(cell.w !== undefined ? cell.w : cell.v);
        if (txt) values.push(txt);
      }
    }
  }
  return values;
}

function getElementsByLocalName(root, localName) {
  const result = [];
  const walk = (node) => {
    if (!node) return;
    if (node.nodeType === 1) {
      const ln = node.localName || (node.nodeName ? node.nodeName.split(':').pop() : '');
      if (ln === localName) result.push(node);
    }
    const children = node.childNodes;
    if (children) {
      for (let i = 0; i < children.length; i++) {
        walk(children[i]);
      }
    }
  };
  walk(root);
  return result;
}

function getDefaultXmlTools(customTools = {}) {
  const DOMParserCtor = customTools.DOMParser || globalThis.DOMParser;
  const XMLSerializerCtor = customTools.XMLSerializer || globalThis.XMLSerializer;
  if (!DOMParserCtor || !XMLSerializerCtor) {
    throw new Error('Missing DOMParser/XMLSerializer implementation');
  }
  return {
    parseXml: (str) => new DOMParserCtor().parseFromString(str, 'application/xml'),
    serializeXml: (doc) => new XMLSerializerCtor().serializeToString(doc),
  };
}

async function resolveSheetXmlPath(zip, sheetName, xmlTools) {
  const workbookXmlStr = await zip.file('xl/workbook.xml')?.async('string');
  const relsXmlStr = await zip.file('xl/_rels/workbook.xml.rels')?.async('string');
  if (!workbookXmlStr || !relsXmlStr) {
    return 'xl/worksheets/sheet1.xml';
  }

  const wbDoc = xmlTools.parseXml(workbookXmlStr);
  const relsDoc = xmlTools.parseXml(relsXmlStr);

  const sheets = getElementsByLocalName(wbDoc, 'sheet');
  let targetRid = null;
  for (const s of sheets) {
    if (s.getAttribute('name') === sheetName) {
      targetRid =
        s.getAttribute('r:id') ||
        s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      break;
    }
  }
  if (!targetRid && sheets.length > 0) {
    const first = sheets[0];
    targetRid =
      first.getAttribute('r:id') ||
      first.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
  }

  if (targetRid) {
    const rels = getElementsByLocalName(relsDoc, 'Relationship');
    for (const rel of rels) {
      if (rel.getAttribute('Id') === targetRid) {
        let target = rel.getAttribute('Target') || '';
        target = target.replace(/^\/+/, '');
        if (!target.startsWith('xl/')) {
          target = `xl/${target}`;
        }
        if (zip.file(target)) return target;
      }
    }
  }

  return 'xl/worksheets/sheet1.xml';
}

function extractDropdownsFromXml(sheetXmlStr, wb, sheetName, classCols, xmlTools) {
  const doc = xmlTools.parseXml(sheetXmlStr);
  const validations = getElementsByLocalName(doc, 'dataValidation');
  const colToOptions = {};

  for (const dv of validations) {
    const type = dv.getAttribute('type');
    if (type && type !== 'list') continue;

    let sqref = dv.getAttribute('sqref') || '';
    if (!sqref) {
      const sqNodes = getElementsByLocalName(dv, 'sqref');
      if (sqNodes.length > 0) sqref = cleanText(sqNodes[0].textContent);
    }

    let formula1 = '';
    const f1Nodes = getElementsByLocalName(dv, 'formula1');
    if (f1Nodes.length > 0) {
      const xmF = getElementsByLocalName(f1Nodes[0], 'f');
      formula1 = xmF.length > 0 ? cleanText(xmF[0].textContent) : cleanText(f1Nodes[0].textContent);
    }
    if (!sqref || !formula1) continue;

    const ranges = expandSqref(sqref);
    const options = readRangeValues(wb, sheetName, formula1);
    if (options.length === 0) continue;

    for (const col of classCols) {
      const applies = ranges.some(
        (rg) => col.colIdx >= rg.sCol && col.colIdx <= rg.eCol && rg.eRow >= 2
      );
      if (applies) {
        colToOptions[col.normalizedName] = options;
      }
    }
  }

  return colToOptions;
}

/**
 * Fallback: if a template stores dropdown lists in a secondary sheet where each column/block
 * has a class name header, or if parsed from a CSV dump.
 */
function extractFallbackDropdownsFromOtherSheets(wb, mainSheetName, classCols) {
  const result = {};
  const classSet = new Set(classCols.map((c) => c.normalizedName));

  for (const sName of wb.SheetNames) {
    if (sName === mainSheetName) continue;
    const ws = wb.Sheets[sName];
    if (!ws || !ws['!ref']) continue;
    const range = XLSX.utils.decode_range(ws['!ref']);

    for (let c = range.s.c; c <= range.e.c; c++) {
      for (let r = range.s.r; r <= Math.min(range.e.r, range.s.r + 5); r++) {
        const addr = XLSX.utils.encode_cell({ r, c });
        const val = ws[addr] ? cleanText(ws[addr].w ?? ws[addr].v) : '';
        const norm = normalizeClassName(val);
        if (classSet.has(norm) && !result[norm]) {
          const opts = [];
          for (let rr = r + 1; rr <= range.e.r; rr++) {
            const subAddr = XLSX.utils.encode_cell({ r: rr, c });
            const subVal = ws[subAddr] ? cleanText(ws[subAddr].w ?? ws[subAddr].v) : '';
            if (!subVal || classSet.has(normalizeClassName(subVal))) break;
            opts.push(subVal);
          }
          if (opts.length > 0) result[norm] = opts;
        }
      }
    }
  }
  return result;
}

/**
 * Parses a K12Online import template (.xlsx ArrayBuffer).
 */
export async function parseK12Template(arrayBuffer, xmlToolsArg = {}) {
  const xmlTools = getDefaultXmlTools(xmlToolsArg);
  const wb = XLSX.read(arrayBuffer, { type: 'array' });

  let mainSheetName = wb.SheetNames[0];
  let headerRowIdx = -1;

  for (const name of wb.SheetNames) {
    const ws = wb.Sheets[name];
    if (!ws || !ws['!ref']) continue;
    const range = XLSX.utils.decode_range(ws['!ref']);
    for (let r = range.s.r; r <= Math.min(range.e.r, range.s.r + 5); r++) {
      const c0 = cleanText(ws[XLSX.utils.encode_cell({ r, c: 0 })]?.w ?? ws[XLSX.utils.encode_cell({ r, c: 0 })]?.v).toLowerCase();
      const c1 = cleanText(ws[XLSX.utils.encode_cell({ r, c: 1 })]?.w ?? ws[XLSX.utils.encode_cell({ r, c: 1 })]?.v).toLowerCase();
      const c2 = cleanText(ws[XLSX.utils.encode_cell({ r, c: 2 })]?.w ?? ws[XLSX.utils.encode_cell({ r, c: 2 })]?.v).toLowerCase();
      if (c0 === 'thứ' && c1 === 'buổi' && c2 === 'tiết') {
        mainSheetName = name;
        headerRowIdx = r;
        break;
      }
    }
    if (headerRowIdx !== -1) break;
  }

  if (headerRowIdx === -1) {
    throw new Error('Không tìm thấy bảng mẫu K12 (cần có cột Thứ, Buổi, Tiết ở 3 cột đầu).');
  }

  const ws = wb.Sheets[mainSheetName];
  const range = XLSX.utils.decode_range(ws['!ref']);

  const classCols = [];
  for (let c = 3; c <= range.e.c; c++) {
    const addr = XLSX.utils.encode_cell({ r: headerRowIdx, c });
    const cell = ws[addr];
    const name = cell ? cleanText(cell.w !== undefined ? cell.w : cell.v) : '';
    if (name) {
      classCols.push({
        colIdx: c,
        colLetter: XLSX.utils.encode_col(c),
        className: name,
        normalizedName: normalizeClassName(name),
      });
    }
  }

  if (classCols.length === 0) {
    throw new Error('Không tìm thấy cột lớp nào trong file mẫu K12.');
  }

  const slots = [];
  let curDay = null;
  let curSession = null;

  for (let r = headerRowIdx + 1; r <= range.e.r; r++) {
    const v0 = cleanText(ws[XLSX.utils.encode_cell({ r, c: 0 })]?.w ?? ws[XLSX.utils.encode_cell({ r, c: 0 })]?.v);
    const v1 = cleanText(ws[XLSX.utils.encode_cell({ r, c: 1 })]?.w ?? ws[XLSX.utils.encode_cell({ r, c: 1 })]?.v);
    const v2 = cleanText(ws[XLSX.utils.encode_cell({ r, c: 2 })]?.w ?? ws[XLSX.utils.encode_cell({ r, c: 2 })]?.v);

    if (v0) {
      const parsedDay = parseDayNumber(v0);
      if (parsedDay) curDay = parsedDay;
      else if (classCols.some((cc) => cc.normalizedName === normalizeClassName(v0))) {
        // Reached secondary list section if any
        break;
      }
    }
    if (v1) {
      const parsedSess = parseSessionCode(v1);
      if (parsedSess) curSession = parsedSess;
    }

    const periodNum = /^\d+$/.test(v2) ? Number(v2) : null;
    if (!curDay || !curSession || !periodNum) continue;

    slots.push({
      rowIdx0: r,
      excelRow: r + 1,
      day: curDay,
      session: curSession,
      period: periodNum,
      slotKey: makeSlotKey(curDay, curSession, periodNum),
      dayLabel: v0,
      sessionLabel: v1,
    });
  }

  // Inspect ZIP for data validations (dropdown options)
  let dropdowns = {};
  let sheetXmlPath = 'xl/worksheets/sheet1.xml';
  let isXlsxZip = false;

  try {
    const zip = await JSZip.loadAsync(arrayBuffer);
    isXlsxZip = true;
    sheetXmlPath = await resolveSheetXmlPath(zip, mainSheetName, xmlTools);
    const sheetXmlStr = await zip.file(sheetXmlPath)?.async('string');
    if (sheetXmlStr) {
      dropdowns = extractDropdownsFromXml(sheetXmlStr, wb, mainSheetName, classCols, xmlTools);
    }
  } catch {
    isXlsxZip = false;
  }

  if (Object.keys(dropdowns).length === 0) {
    dropdowns = extractFallbackDropdownsFromOtherSheets(wb, mainSheetName, classCols);
  }

  return {
    mainSheetName,
    sheetXmlPath,
    isXlsxZip,
    classCols,
    slots,
    dropdowns,
    rawBuffer: arrayBuffer,
  };
}

function getSharedStringText(siNode) {
  const tNodes = getElementsByLocalName(siNode, 't');
  return tNodes.map((t) => t.textContent || '').join('');
}

/**
 * Writes the mapped values into the original K12 .xlsx template via JSZip,
 * preserving 100% of original styles, merged cells, formulas, and dropdown data validations.
 */
export async function generateFilledK12Xlsx({
  templateBuffer,
  sheetXmlPath,
  slots,
  classCols,
  gridValues, // Map/object: `${slotKey}::${normalizedClassName}` -> string value
  xmlTools: xmlToolsArg = {},
}) {
  const xmlTools = getDefaultXmlTools(xmlToolsArg);
  const zip = await JSZip.loadAsync(templateBuffer);

  const sheetFile = zip.file(sheetXmlPath);
  if (!sheetFile) {
    throw new Error(`Không tìm thấy worksheet XML: ${sheetXmlPath}`);
  }
  const sheetXmlStr = await sheetFile.async('string');
  const sheetDoc = xmlTools.parseXml(sheetXmlStr);
  const sheetNs = sheetDoc.documentElement.namespaceURI || 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

  // Load sharedStrings.xml if present
  const ssFile = zip.file('xl/sharedStrings.xml');
  let ssDoc = null;
  let ssNs = sheetNs;
  let ssRoot = null;
  const stringToIndex = new Map();
  let nextSsIndex = 0;

  if (ssFile) {
    const ssXmlStr = await ssFile.async('string');
    ssDoc = xmlTools.parseXml(ssXmlStr);
    ssRoot = ssDoc.documentElement;
    ssNs = ssRoot.namespaceURI || sheetNs;
    const siList = getElementsByLocalName(ssRoot, 'si');
    for (let i = 0; i < siList.length; i++) {
      const txt = getSharedStringText(siList[i]);
      if (!stringToIndex.has(txt)) {
        stringToIndex.set(txt, i);
      }
    }
    nextSsIndex = siList.length;
  }

  const getOrAddSharedString = (text) => {
    if (stringToIndex.has(text)) return stringToIndex.get(text);
    const idx = nextSsIndex++;
    stringToIndex.set(text, idx);
    const si = ssDoc.createElementNS(ssNs, 'si');
    const t = ssDoc.createElementNS(ssNs, 't');
    if (/^\s|\s$/.test(text)) {
      t.setAttribute('xml:space', 'preserve');
    }
    t.textContent = text;
    si.appendChild(t);
    ssRoot.appendChild(si);
    return idx;
  };

  // Index existing <row> elements by row number
  const sheetDataList = getElementsByLocalName(sheetDoc, 'sheetData');
  if (sheetDataList.length === 0) {
    throw new Error('File mẫu K12 thiếu thẻ sheetData.');
  }
  const sheetData = sheetDataList[0];
  const rowMap = new Map();
  for (const rowEl of getElementsByLocalName(sheetData, 'row')) {
    const rAttr = Number(rowEl.getAttribute('r'));
    if (rAttr) rowMap.set(rAttr, rowEl);
  }

  let addedSharedCount = 0;

  for (const slot of slots) {
    const excelRow = slot.excelRow;
    let rowEl = rowMap.get(excelRow);
    if (!rowEl) {
      rowEl = sheetDoc.createElementNS(sheetNs, 'row');
      rowEl.setAttribute('r', String(excelRow));
      sheetData.appendChild(rowEl);
      rowMap.set(excelRow, rowEl);
    }

    // Index existing <c> elements in this row
    const cellMap = new Map();
    const rowChildren = Array.from(rowEl.childNodes).filter(
      (n) => n.nodeType === 1 && (n.localName || n.nodeName.split(':').pop()) === 'c'
    );
    for (const cEl of rowChildren) {
      const rRef = cEl.getAttribute('r');
      if (rRef) cellMap.set(rRef.toUpperCase(), cEl);
    }

    for (const col of classCols) {
      const cellRef = `${col.colLetter}${excelRow}`;
      const val = cleanText(gridValues[`${slot.slotKey}::${col.normalizedName}`] || '');
      let cEl = cellMap.get(cellRef);

      if (!cEl) {
        if (!val) continue; // Nothing to write and no existing cell
        cEl = sheetDoc.createElementNS(sheetNs, 'c');
        cEl.setAttribute('r', cellRef);
        // Insert in ascending column order
        let inserted = false;
        const currentCells = Array.from(rowEl.childNodes).filter(
          (n) => n.nodeType === 1 && (n.localName || n.nodeName.split(':').pop()) === 'c'
        );
        for (const existing of currentCells) {
          const parsed = splitCellRef(existing.getAttribute('r'));
          if (parsed && parsed.colIdx > col.colIdx) {
            rowEl.insertBefore(cEl, existing);
            inserted = true;
            break;
          }
        }
        if (!inserted) rowEl.appendChild(cEl);
        cellMap.set(cellRef, cEl);
      }

      // Clear old children (<v>, <is>, <f>)
      while (cEl.firstChild) {
        cEl.removeChild(cEl.firstChild);
      }

      if (!val) {
        cEl.removeAttribute('t');
      } else if (ssDoc) {
        const beforeSize = nextSsIndex;
        const ssIdx = getOrAddSharedString(val);
        if (nextSsIndex > beforeSize) addedSharedCount++;
        cEl.setAttribute('t', 's');
        const vEl = sheetDoc.createElementNS(sheetNs, 'v');
        vEl.textContent = String(ssIdx);
        cEl.appendChild(vEl);
      } else {
        cEl.setAttribute('t', 'inlineStr');
        const isEl = sheetDoc.createElementNS(sheetNs, 'is');
        const tEl = sheetDoc.createElementNS(sheetNs, 't');
        if (/^\s|\s$/.test(val)) {
          tEl.setAttribute('xml:space', 'preserve');
        }
        tEl.textContent = val;
        isEl.appendChild(tEl);
        cEl.appendChild(isEl);
      }
    }
  }

  // Update sharedStrings.xml counts if modified
  if (ssDoc && addedSharedCount > 0) {
    const curCount = Number(ssRoot.getAttribute('count') || 0);
    if (curCount) ssRoot.setAttribute('count', String(curCount + addedSharedCount));
    ssRoot.setAttribute('uniqueCount', String(nextSsIndex));
  }

  zip.file(sheetXmlPath, xmlTools.serializeXml(sheetDoc));
  if (ssDoc) {
    zip.file('xl/sharedStrings.xml', xmlTools.serializeXml(ssDoc));
  }

  return await zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
}
