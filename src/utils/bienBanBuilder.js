import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import { isDateExcluded } from './logbookAnalyzer.js';
import { cleanText, normalizeClassName, stripAccentsAndSpaces } from './subjectMapper.js';

export const DEFAULT_BIEN_BAN_TEACHERS = [
  { stt: 1, name: 'Lê Phú Hải', gvcnClass: '' },
  { stt: 2, name: 'Đặng Nguyễn Anh Huy', gvcnClass: '' },
  { stt: 3, name: 'Huỳnh Thị Thục Nghi', gvcnClass: '' },
  { stt: 4, name: 'Lê Hoàng Linh', gvcnClass: '' },
  { stt: 5, name: 'Nguyễn Thị Cẩm Châu', gvcnClass: '12A2' },
  { stt: 6, name: 'Nguyễn Thị Ngọc Loan', gvcnClass: '12A14' },
  { stt: 7, name: 'Nguyễn Thị Hà Thi', gvcnClass: '12A15' },
  { stt: 8, name: 'Nguyễn Thị Thùy Liên', gvcnClass: '10A8' },
  { stt: 9, name: 'Hồ Trọng Chinh', gvcnClass: '12A10' },
  { stt: 10, name: 'Đinh Tấn Phát', gvcnClass: '11A1' },
  { stt: 11, name: 'Nguyễn Thị Quỳnh', gvcnClass: '10A3' },
  { stt: 12, name: 'Dương Phúc Trân Châu', gvcnClass: '10A2' },
  { stt: 13, name: 'Châu Huy', gvcnClass: '10A4' },
  { stt: 14, name: 'Võ Huy Hoàng', gvcnClass: '12A7' },
  { stt: 15, name: 'La Diễm Kiều', gvcnClass: '' },
  { stt: 16, name: 'Hồng Phương Quyên', gvcnClass: '10A12' },
  { stt: 17, name: 'Trịnh Thị Thùy', gvcnClass: '12A5' },
  { stt: 18, name: 'Trần Thị Diễm Hương', gvcnClass: '12A8' },
  { stt: 19, name: 'Phạm Ngọc Khoa', gvcnClass: '' },
  { stt: 20, name: 'Phạm Thị Thùy Dung', gvcnClass: '12A9' },
  { stt: 21, name: 'Nguyễn Thanh Hiền', gvcnClass: '11A8' },
  { stt: 22, name: 'Nguyễn Thị Hồng Nhung', gvcnClass: '12A3' },
  { stt: 23, name: 'Nguyễn Thị My Na', gvcnClass: '10A7' },
  { stt: 24, name: 'Lâm Văn Giống', gvcnClass: '' },
  { stt: 25, name: 'Châu Văn Duy', gvcnClass: '' },
  { stt: 26, name: 'Nguyễn Thị Mỹ Uyên', gvcnClass: '' },
  { stt: 27, name: 'Đặng Nguyễn Thủy Tiên', gvcnClass: '' },
  { stt: 28, name: 'Hồ Thị Ngọc Dung', gvcnClass: '12A1' },
  { stt: 29, name: 'Võ Thị Lang', gvcnClass: '12A12' },
  { stt: 30, name: 'Nguyễn Văn Hiền', gvcnClass: '11A4' },
  { stt: 31, name: 'Nguyễn Thị Minh', gvcnClass: '12A6' },
  { stt: 32, name: 'Trần Thị An', gvcnClass: '12A4' },
  { stt: 33, name: 'Võ Hồng Yến', gvcnClass: '11A5' },
  { stt: 34, name: 'Nguyễn Thúy Ngọc', gvcnClass: '10A14' },
  { stt: 35, name: 'Hoàng Thị Hồng Nhung', gvcnClass: '10A11' },
  { stt: 36, name: 'Trương Thị Thiên Lý', gvcnClass: '10A9' },
  { stt: 37, name: 'Ngô Nguyên Hưng', gvcnClass: '' },
  { stt: 38, name: 'Nguyễn Minh Tuấn', gvcnClass: '12A11' },
  { stt: 39, name: 'Võ Thị Vinh', gvcnClass: '11A2' },
  { stt: 40, name: 'Huỳnh Tiến Dũng', gvcnClass: '' },
  { stt: 41, name: 'Lê Quốc Thái', gvcnClass: '' },
  { stt: 42, name: 'Phạm Văn Sang', gvcnClass: '12A13' },
  { stt: 43, name: 'Ngô Thị Bạch Diệp', gvcnClass: '' },
  { stt: 44, name: 'Trương Hồng Ân', gvcnClass: '11A7' },
  { stt: 45, name: 'Nguyễn Thị Kiều Oanh', gvcnClass: '' },
  { stt: 46, name: 'Phan Thị Hồng', gvcnClass: '11A6' },
  { stt: 47, name: 'Huỳnh Hồng Hà', gvcnClass: '' },
  { stt: 48, name: 'Tạ Thị Phi Oanh', gvcnClass: '' },
  { stt: 49, name: 'Trương Thị Bích Liên', gvcnClass: '11A3' },
  { stt: 50, name: 'Lê Thị Hoa Mộng', gvcnClass: '10A6' },
  { stt: 51, name: 'Phan Huỳnh Đăng Khoa', gvcnClass: '10A13' },
  { stt: 52, name: 'Nguyễn Võ Phương Uyên', gvcnClass: '' },
  { stt: 53, name: 'Nguyễn Thị Yến', gvcnClass: '' },
  { stt: 54, name: 'Ngô Thị Diễm', gvcnClass: '10A1' },
  { stt: 55, name: 'Trương Thị Hồng Đào', gvcnClass: '' },
  { stt: 56, name: 'Trần Trương Kim Ngọc', gvcnClass: '10A10' },
  { stt: 57, name: 'Nguyễn Bảo Anh', gvcnClass: '' },
  { stt: 58, name: 'Hà Thu Hiền', gvcnClass: '' },
  { stt: 59, name: 'Đỗ Ngọc Nhung', gvcnClass: '' },
  { stt: 60, name: 'Trần Thị Mỹ Ân', gvcnClass: '' },
  { stt: 61, name: 'Trần Thảo Ngọc', gvcnClass: '' },
  { stt: 62, name: 'Lê Trát Công Nguyên', gvcnClass: '' },
  { stt: 63, name: 'Đỗ Trần Thiên Phúc', gvcnClass: '' },
  { stt: 64, name: 'Chu Văn Tuyên', gvcnClass: '' },
  { stt: 65, name: 'Đặng Đình Cường', gvcnClass: '' },
  { stt: 66, name: 'Phạm Cao Trí', gvcnClass: '10A5' },
  { stt: 67, name: 'Hồ Thị Ngọc Thùy', gvcnClass: '' },
  { stt: 68, name: 'Nguyễn Hồng Vân', gvcnClass: '' },
  { stt: 69, name: 'Phạm Thị Ánh Nguyệt', gvcnClass: '' },
  { stt: 70, name: 'Phạm Thái Duy Khang', gvcnClass: '' },
];

function normalizeTeacherKey(name) {
  return cleanText(name).normalize('NFC').toLowerCase();
}

function normalizeTeacherLooseKey(name) {
  return stripAccentsAndSpaces(name);
}

function extractShortDate(dayLabel) {
  const m = cleanText(dayLabel).match(/(\d{1,2})\/(\d{1,2})(?:\/\d{2,4})?/);
  if (!m) return '';
  return `${m[1].padStart(2, '0')}/${m[2].padStart(2, '0')}`;
}

function extractShortSession(session) {
  const s = cleanText(session).toLowerCase();
  if (s.includes('chiều') || s === 'c') return 'chiều';
  return 'sáng';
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
      for (let i = 0; i < children.length; i++) walk(children[i]);
    }
  };
  walk(root);
  return result;
}

function getDefaultXmlTools(customTools = {}) {
  const DOMParserCtor = customTools.DOMParser || globalThis.DOMParser;
  const XMLSerializerCtor = customTools.XMLSerializer || globalThis.XMLSerializer;
  if (!DOMParserCtor || !XMLSerializerCtor) {
    throw new Error('Missing DOMParser/XMLSerializer');
  }
  return {
    parseXml: (str) => new DOMParserCtor().parseFromString(str, 'application/xml'),
    serializeXml: (doc) => new XMLSerializerCtor().serializeToString(doc),
  };
}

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

async function resolveSheetXmlPath(zip, sheetName, xmlTools) {
  const workbookXmlStr = await zip.file('xl/workbook.xml')?.async('string');
  const relsXmlStr = await zip.file('xl/_rels/workbook.xml.rels')?.async('string');
  if (!workbookXmlStr || !relsXmlStr) return 'xl/worksheets/sheet1.xml';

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
    for (const rel of getElementsByLocalName(relsDoc, 'Relationship')) {
      if (rel.getAttribute('Id') === targetRid) {
        let target = (rel.getAttribute('Target') || '').replace(/^\/+/, '');
        if (!target.startsWith('xl/')) target = `xl/${target}`;
        if (zip.file(target)) return target;
      }
    }
  }
  return 'xl/worksheets/sheet1.xml';
}

/**
 * Parses an existing "BIÊN BẢN KIỂM TRA SỔ ĐẦU BÀI" (.xlsx/.xls/.csv)
 * so we can populate a specific week while keeping previous weeks intact.
 */
export async function parseBienBanTemplate(arrayBuffer, xmlToolsArg = {}) {
  const xmlTools = getDefaultXmlTools(xmlToolsArg);
  const wb = XLSX.read(arrayBuffer, { type: 'array' });
  const sheetName = wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];
  if (!ws || !ws['!ref']) {
    throw new Error('File Biên bản trống hoặc không hợp lệ.');
  }
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

  let headerRowIdx = -1;
  let colStt = 0;
  let colName = 1;
  let colGvcn = 2;

  for (let r = 0; r < Math.min(rows.length, 20); r++) {
    const row = rows[r].map((v) => cleanText(v).toLowerCase());
    const nameCol = row.findIndex((c) => c.includes('họ và tên'));
    if (nameCol !== -1) {
      headerRowIdx = r;
      colName = nameCol;
      const sttIdx = row.findIndex((c) => c === 'stt');
      if (sttIdx !== -1) colStt = sttIdx;
      const gvcnIdx = row.findIndex((c) => c === 'gvcn');
      if (gvcnIdx !== -1) colGvcn = gvcnIdx;
      break;
    }
  }

  if (headerRowIdx === -1) {
    throw new Error('Không tìm thấy dòng tiêu đề "Họ và tên GV-NV" trong file Biên bản.');
  }

  const weekRow = rows[headerRowIdx] || [];
  const subRow = rows[headerRowIdx + 1] || [];
  const weekColumns = {};

  for (let c = colGvcn + 1; c < weekRow.length; c++) {
    const cellText = cleanText(weekRow[c]);
    const m = cellText.match(/Tuần\s*(\d+)/i);
    if (m) {
      const weekNum = String(Number(m[1]));
      const sub0 = cleanText(subRow[c]).toUpperCase();
      const sub1 = cleanText(subRow[c + 1]).toUpperCase();
      let gvbmColIdx = c;
      let gvcnColIdx = c + 1;
      if (sub0 === 'GVCN' && sub1 === 'GVBM') {
        gvcnColIdx = c;
        gvbmColIdx = c + 1;
      }
      weekColumns[weekNum] = {
        weekNum,
        weekLabel: `Tuần ${weekNum}`,
        gvbmColIdx,
        gvcnColIdx,
        gvbmColLetter: XLSX.utils.encode_col(gvbmColIdx),
        gvcnColLetter: XLSX.utils.encode_col(gvcnColIdx),
      };
    }
  }

  const dataStartRow = subRow.some((s) => /gvbm|gvcn/i.test(cleanText(s)))
    ? headerRowIdx + 2
    : headerRowIdx + 1;

  const teachers = [];
  for (let r = dataStartRow; r < rows.length; r++) {
    const row = rows[r];
    const name = cleanText(row[colName]).normalize('NFC');
    if (!name) continue;
    if (/thành phố hồ chí minh|người lập bảng|hiệu trưởng/i.test(name)) break;

    const sttVal = cleanText(row[colStt]);
    const gvcnClass = cleanText(row[colGvcn]);
    teachers.push({
      excelRow: r + 1,
      stt: sttVal || String(teachers.length + 1),
      name,
      gvcnClass,
    });
  }

  if (teachers.length === 0) {
    throw new Error('Không đọc được danh sách giáo viên nào từ file Biên bản.');
  }

  let isXlsxZip = false;
  let sheetXmlPath = 'xl/worksheets/sheet1.xml';
  try {
    const zip = await JSZip.loadAsync(arrayBuffer);
    isXlsxZip = true;
    sheetXmlPath = await resolveSheetXmlPath(zip, sheetName, xmlTools);
  } catch {
    isXlsxZip = false;
  }

  return {
    sheetName,
    sheetXmlPath,
    isXlsxZip,
    rawBuffer: arrayBuffer,
    weekColumns,
    teachers,
  };
}

/**
 * Computes GVBM and GVCN status strings for each teacher based on the collected K12 logbook JSON.
 */
export function computeBienBanRows({
  teachers = DEFAULT_BIEN_BAN_TEACHERS,
  logbookPayload,
  classSummaryMap = null,
  excludedDates = [],
}) {
  const classes = logbookPayload?.classes || [];

  // Map normalized class name -> { gvcnSigned }
  const classGvcnMap = {};
  for (const cls of classes) {
    const norm = normalizeClassName(cls.className);
    const summaryGvcn = classSummaryMap?.[norm]?.gvcnStatus || '';
    const isSigned =
      Boolean(cls.gvcnSigned) ||
      (/đã\s*ký/i.test(cls.gvcnStatus || '') && !/chưa\s*ký/i.test(cls.gvcnStatus || '')) ||
      (/đã\s*ký/i.test(summaryGvcn) && !/chưa\s*ký/i.test(summaryGvcn));
    classGvcnMap[norm] = {
      className: cls.className,
      gvcnSigned: isSigned,
    };
  }

  // Index teachers by both exact NFC key and loose accent-stripped key
  const exactTeacherIndex = new Map();
  const looseTeacherIndex = new Map();
  teachers.forEach((t, idx) => {
    const ek = normalizeTeacherKey(t.name);
    const lk = normalizeTeacherLooseKey(t.name);
    if (!exactTeacherIndex.has(ek)) exactTeacherIndex.set(ek, idx);
    if (!looseTeacherIndex.has(lk)) looseTeacherIndex.set(lk, idx);
  });

  const teacherUnsigned = teachers.map(() => []);

  for (const cls of classes) {
    const className = cleanText(cls.className);
    for (const entry of cls.entries || []) {
      if (entry.signed) continue;
      if (isDateExcluded(entry.dayLabel, excludedDates)) continue;
      const rawTeacher = cleanText(entry.teacher);
      if (!rawTeacher) continue;

      const hasScore = entry.score !== null && entry.score !== undefined && entry.score !== '';
      const hasContent = Boolean(cleanText(entry.comment) || cleanText(entry.lesson) || hasScore);
      const statusType = hasContent ? 'CHUA_KY' : 'CHUA_NX_KY';
      const dateShort = extractShortDate(entry.dayLabel);
      const sessionShort = extractShortSession(entry.session);
      const periodNum = Number(entry.period) || cleanText(entry.period);

      const parts = rawTeacher
        .split(/[,;/]+/)
        .map((p) => cleanText(p))
        .filter(Boolean);

      for (const tName of parts) {
        let tIdx = exactTeacherIndex.get(normalizeTeacherKey(tName));
        if (tIdx === undefined) {
          tIdx = looseTeacherIndex.get(normalizeTeacherLooseKey(tName));
        }
        if (tIdx !== undefined) {
          teacherUnsigned[tIdx].push({
            statusType,
            className,
            dateShort,
            sessionShort,
            periodNum,
          });
        }
      }
    }
  }

  const formatStatusGroup = (items, prefix) => {
    if (items.length === 0) return '';
    // Group by (dateShort, sessionShort, className)
    const groupMap = new Map();
    for (const item of items) {
      const key = `${item.dateShort}::${item.sessionShort}::${item.className}`;
      if (!groupMap.has(key)) {
        groupMap.set(key, {
          dateShort: item.dateShort,
          sessionShort: item.sessionShort,
          className: item.className,
          periods: [],
        });
      }
      const g = groupMap.get(key);
      if (!g.periods.includes(item.periodNum)) {
        g.periods.push(item.periodNum);
      }
    }

    const segments = [];
    for (const g of groupMap.values()) {
      g.periods.sort((a, b) => Number(a) - Number(b));
      const pText = g.periods.join(',');
      const datePart = g.dateShort ? ` ${g.dateShort}` : '';
      segments.push(`tiết ${pText} ${g.sessionShort}${datePart} ${g.className}`);
    }
    return `${prefix} ${segments.join(', ')}`;
  };

  return teachers.map((t, idx) => {
    const unsignedItems = teacherUnsigned[idx];
    let gvbmText = 'Đầy đủ';
    if (unsignedItems.length > 0) {
      const chuaNxKy = unsignedItems.filter((x) => x.statusType === 'CHUA_NX_KY');
      const chuaKy = unsignedItems.filter((x) => x.statusType === 'CHUA_KY');
      const parts = [];
      if (chuaNxKy.length > 0) parts.push(formatStatusGroup(chuaNxKy, 'Chưa NX, ký'));
      if (chuaKy.length > 0) parts.push(formatStatusGroup(chuaKy, 'Chưa ký'));
      gvbmText = parts.join('; ');
    }

    let gvcnText = '';
    if (cleanText(t.gvcnClass)) {
      const clsInfo = classGvcnMap[normalizeClassName(t.gvcnClass)];
      if (!clsInfo) {
        gvcnText = 'Chưa có dữ liệu';
      } else {
        gvcnText = clsInfo.gvcnSigned ? 'Đầy đủ' : 'Chưa ký';
      }
    }

    return {
      ...t,
      gvbmText,
      gvcnText,
      unsignedCount: unsignedItems.length,
    };
  });
}

/**
 * Exports the Biên bản Excel (.xlsx).
 * - If templateData.isXlsxZip is true, surgically updates ONLY the chosen week's
 *   (GVBM, GVCN) cells via JSZip so all other weeks, borders, fonts, and signatures remain intact!
 * - Otherwise generates a formatted 6-week (Tuần 12..17) Excel workbook with the chosen week filled.
 */
export async function exportBienBanXlsx({
  templateData = null,
  weekNumber,
  computedRows,
  schoolYear = 'NĂM HỌC 2026-2027',
  xmlTools: xmlToolsArg = {},
}) {
  const targetWeekStr = String(Number(weekNumber) || 12);

  if (templateData && templateData.isXlsxZip && templateData.weekColumns[targetWeekStr]) {
    const xmlTools = getDefaultXmlTools(xmlToolsArg);
    const zip = await JSZip.loadAsync(templateData.rawBuffer);
    const sheetFile = zip.file(templateData.sheetXmlPath);
    if (!sheetFile) throw new Error('Không tìm thấy sheet XML trong file Biên bản.');

    const sheetDoc = xmlTools.parseXml(await sheetFile.async('string'));
    const sheetNs =
      sheetDoc.documentElement.namespaceURI ||
      'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

    const ssFile = zip.file('xl/sharedStrings.xml');
    let ssDoc = null;
    let ssRoot = null;
    let ssNs = sheetNs;
    const stringToIndex = new Map();
    let nextSsIndex = 0;

    if (ssFile) {
      ssDoc = xmlTools.parseXml(await ssFile.async('string'));
      ssRoot = ssDoc.documentElement;
      ssNs = ssRoot.namespaceURI || sheetNs;
      const siList = getElementsByLocalName(ssRoot, 'si');
      for (let i = 0; i < siList.length; i++) {
        const txt = getElementsByLocalName(siList[i], 't')
          .map((t) => t.textContent || '')
          .join('');
        if (!stringToIndex.has(txt)) stringToIndex.set(txt, i);
      }
      nextSsIndex = siList.length;
    }

    const getOrAddSharedString = (text) => {
      if (stringToIndex.has(text)) return stringToIndex.get(text);
      const idx = nextSsIndex++;
      stringToIndex.set(text, idx);
      const si = ssDoc.createElementNS(ssNs, 'si');
      const t = ssDoc.createElementNS(ssNs, 't');
      if (/^\s|\s$/.test(text)) t.setAttribute('xml:space', 'preserve');
      t.textContent = text;
      si.appendChild(t);
      ssRoot.appendChild(si);
      return idx;
    };

    const sheetData = getElementsByLocalName(sheetDoc, 'sheetData')[0];
    const rowMap = new Map();
    for (const rowEl of getElementsByLocalName(sheetData, 'row')) {
      const rAttr = Number(rowEl.getAttribute('r'));
      if (rAttr) rowMap.set(rAttr, rowEl);
    }

    const wkCol = templateData.weekColumns[targetWeekStr];
    let addedSharedCount = 0;

    const writeCell = (excelRow, colIdx, colLetter, val) => {
      let rowEl = rowMap.get(excelRow);
      if (!rowEl) {
        rowEl = sheetDoc.createElementNS(sheetNs, 'row');
        rowEl.setAttribute('r', String(excelRow));
        sheetData.appendChild(rowEl);
        rowMap.set(excelRow, rowEl);
      }
      const cellRef = `${colLetter}${excelRow}`;
      const rowCells = Array.from(rowEl.childNodes).filter(
        (n) => n.nodeType === 1 && (n.localName || n.nodeName.split(':').pop()) === 'c'
      );
      let cEl = rowCells.find((c) => (c.getAttribute('r') || '').toUpperCase() === cellRef);

      if (!cEl) {
        if (!val) return;
        cEl = sheetDoc.createElementNS(sheetNs, 'c');
        cEl.setAttribute('r', cellRef);
        let inserted = false;
        for (const existing of rowCells) {
          const parsed = splitCellRef(existing.getAttribute('r'));
          if (parsed && parsed.colIdx > colIdx) {
            rowEl.insertBefore(cEl, existing);
            inserted = true;
            break;
          }
        }
        if (!inserted) rowEl.appendChild(cEl);
      }

      while (cEl.firstChild) cEl.removeChild(cEl.firstChild);

      if (!val) {
        cEl.removeAttribute('t');
      } else if (ssDoc) {
        const before = nextSsIndex;
        const ssIdx = getOrAddSharedString(val);
        if (nextSsIndex > before) addedSharedCount++;
        cEl.setAttribute('t', 's');
        const vEl = sheetDoc.createElementNS(ssNs, 'v');
        vEl.textContent = String(ssIdx);
        cEl.appendChild(vEl);
      } else {
        cEl.setAttribute('t', 'inlineStr');
        const isEl = sheetDoc.createElementNS(sheetNs, 'is');
        const tEl = sheetDoc.createElementNS(sheetNs, 't');
        tEl.textContent = val;
        isEl.appendChild(tEl);
        cEl.appendChild(isEl);
      }
    };

    const teacherRowByKey = new Map();
    (templateData.teachers || []).forEach((t) => {
      teacherRowByKey.set(normalizeTeacherKey(t.name), t.excelRow);
    });

    for (const row of computedRows) {
      const excelRow = row.excelRow || teacherRowByKey.get(normalizeTeacherKey(row.name));
      if (!excelRow) continue;
      writeCell(excelRow, wkCol.gvbmColIdx, wkCol.gvbmColLetter, row.gvbmText);
      writeCell(excelRow, wkCol.gvcnColIdx, wkCol.gvcnColLetter, row.gvcnText);
    }

    if (ssDoc && addedSharedCount > 0) {
      const curCount = Number(ssRoot.getAttribute('count') || 0);
      if (curCount) ssRoot.setAttribute('count', String(curCount + addedSharedCount));
      ssRoot.setAttribute('uniqueCount', String(nextSsIndex));
      zip.file('xl/sharedStrings.xml', xmlTools.serializeXml(ssDoc));
    }
    zip.file(templateData.sheetXmlPath, xmlTools.serializeXml(sheetDoc));

    return await zip.generateAsync({
      type: 'uint8array',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 },
    });
  }

  // Generate fresh multi-week workbook (Tuần 12..17 or starting from targetWeek)
  const startW = Math.min(12, Number(targetWeekStr) || 12);
  const weeks = Array.from({ length: 6 }, (_, i) => String(startW + i));
  if (!weeks.includes(targetWeekStr)) {
    weeks[0] = targetWeekStr;
  }

  const headerRow1 = ['STT', 'Họ và tên GV-NV', 'GVCN'];
  const headerRow2 = ['', '', ''];
  const merges = [
    { s: { r: 6, c: 0 }, e: { r: 7, c: 0 } },
    { s: { r: 6, c: 1 }, e: { r: 7, c: 1 } },
    { s: { r: 6, c: 2 }, e: { r: 7, c: 2 } },
  ];

  weeks.forEach((w, idx) => {
    const colStart = 3 + idx * 2;
    headerRow1.push(`Tuần ${w}`, '');
    headerRow2.push('GVBM', 'GVCN');
    merges.push({ s: { r: 6, c: colStart }, e: { r: 6, c: colStart + 1 } });
  });

  const aoa = [
    ['SỞ GIÁO DỤC VÀ ĐÀO TẠO', '', '', '', 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM'],
    ['THÀNH PHỐ HỒ CHÍ MINH', '', '', '', 'Độc lập - Tự do - Hạnh phúc'],
    ['TRƯỜNG THPT ĐA PHƯỚC'],
    [],
    [`BIÊN BẢN KIỂM TRA SỔ ĐẦU BÀI — TỪ TUẦN ${weeks[0]} ĐẾN TUẦN ${weeks[weeks.length - 1]} - ${schoolYear.toUpperCase()}`],
    [],
    headerRow1,
    headerRow2,
  ];

  for (const r of computedRows) {
    const rowArr = [r.stt, r.name, r.gvcnClass || ''];
    for (const w of weeks) {
      if (w === targetWeekStr) {
        rowArr.push(r.gvbmText, r.gvcnText);
      } else {
        rowArr.push('', '');
      }
    }
    aoa.push(rowArr);
  }

  const now = new Date();
  aoa.push([]);
  aoa.push([
    '',
    '',
    '',
    '',
    '',
    '',
    '',
    '',
    `Thành phố Hồ Chí Minh, ngày ${now.getDate()} tháng ${now.getMonth() + 1} năm ${now.getFullYear()}`,
  ]);
  aoa.push(['NGƯỜI LẬP BẢNG', '', '', '', '', '', '', '', 'KT. HIỆU TRƯỞNG']);
  aoa.push(['', '', '', '', '', '', '', '', 'PHÓ HIỆU TRƯỞNG']);
  aoa.push([]);
  aoa.push([]);
  aoa.push(['Phạm Lê Thắng Hùng', '', '', '', '', '', '', '', 'Huỳnh Thị Thục Nghi']);

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!merges'] = merges;
  ws['!cols'] = [
    { wch: 6 },
    { wch: 26 },
    { wch: 9 },
    ...weeks.flatMap(() => [{ wch: 36 }, { wch: 11 }]),
  ];
  XLSX.utils.book_append_sheet(wb, ws, 'Bien ban kiem tra');
  return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }));
}

/**
 * Generates an Excel file (.xlsx Uint8Array) listing all teachers who entered wrong/invalid scores
 * (score > maxScore, negative score, or signed with empty score), plus a second sheet for unsigned-with-score.
 */
export function exportWrongScoreTeachersXlsx({ analysis, maxScorePerPeriod = 40 }) {
  const wb = XLSX.utils.book_new();
  const metaLine = [
    analysis.schoolYear,
    analysis.semester,
    analysis.weekLabel || (analysis.week ? `Tuần ${analysis.week}` : ''),
    analysis.dateRange ? `(${analysis.dateRange})` : '',
  ]
    .filter(Boolean)
    .join(' · ');

  const wrongRows = analysis.allAnomalies || [];
  const aoa1 = [
    [`DANH SÁCH GIÁO VIÊN NHẬP SAI ĐIỂM SỔ ĐẦU BÀI (ĐIỂM > ${maxScorePerPeriod} HOẶC THIẾU ĐIỂM)`],
    [metaLine],
    [
      'STT',
      'Giáo viên',
      'Lớp',
      'Thứ / Ngày',
      'Buổi',
      'Tiết',
      'Môn học',
      'Điểm đã nhập',
      'Điểm sau chỉnh sửa',
      'Lỗi chi tiết',
    ],
    ...wrongRows.map((a, idx) => [
      idx + 1,
      a.teacher || '(Không rõ GV)',
      a.className,
      a.dayLabel,
      a.session,
      a.period,
      a.subject || '(Chưa ghi môn)',
      a.rawScore ?? 'Trống',
      a.effectiveScore ?? '',
      a.reason,
    ]),
  ];
  const ws1 = XLSX.utils.aoa_to_sheet(aoa1);
  ws1['!cols'] = [
    { wch: 6 },
    { wch: 26 },
    { wch: 10 },
    { wch: 22 },
    { wch: 9 },
    { wch: 7 },
    { wch: 24 },
    { wch: 14 },
    { wch: 18 },
    { wch: 36 },
  ];
  XLSX.utils.book_append_sheet(wb, ws1, 'GV nhap sai diem');

  const unsignedScored = (analysis.unsignedWithContent || []).filter(
    (u) => u.score !== null && u.score !== undefined
  );
  const aoa2 = [
    ['DANH SÁCH GIÁO VIÊN ĐÃ NHẬP ĐIỂM NHƯNG CHƯA BẤM KÝ'],
    [metaLine],
    ['STT', 'Giáo viên', 'Lớp', 'Thứ / Ngày', 'Buổi', 'Tiết', 'Môn học', 'Điểm đã nhập', 'Nhận xét'],
    ...unsignedScored.map((u, idx) => [
      idx + 1,
      u.teacher || '(Không rõ GV)',
      u.className,
      u.dayLabel,
      u.session,
      u.period,
      u.subject || '(Chưa ghi môn)',
      u.score,
      u.comment || '',
    ]),
  ];
  const ws2 = XLSX.utils.aoa_to_sheet(aoa2);
  ws2['!cols'] = [
    { wch: 6 },
    { wch: 26 },
    { wch: 10 },
    { wch: 22 },
    { wch: 9 },
    { wch: 7 },
    { wch: 24 },
    { wch: 14 },
    { wch: 26 },
  ];
  XLSX.utils.book_append_sheet(wb, ws2, 'GV nhap diem chua ky');

  return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }));
}
