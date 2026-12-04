import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import { cleanText, normalizeClassName } from './subjectMapper.js';

export const GRADE_FIELDS = ['TX1', 'TX2', 'TX3', 'TX4', 'GK', 'CK', 'TB', 'NhanXet'];

export function normalizePersonName(name) {
  return cleanText(name)
    .normalize('NFC')
    .toLowerCase();
}

export function stripVietnameseAccents(str) {
  return cleanText(str)
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D')
    .normalize('NFC');
}

export function normalizeSubjectKey(rawSubject) {
  const plain = stripVietnameseAccents(rawSubject)
    .toLowerCase()
    .replace(/&/g, ' ')
    .replace(/[^a-z0-9\s]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  if (!plain) return '';

  const compact = plain.replace(/\s+/g, '');

  if (compact === 'toan' || compact === 'toanhoc') return 'TOAN';
  if (compact === 'nguvan' || compact === 'van') return 'NGU_VAN';
  if (
    compact === 'ngoaingu1' ||
    compact === 'ngoaingu' ||
    compact === 'tienganh' ||
    compact === 'anhvan' ||
    compact === 'anh'
  ) {
    return 'NGOAI_NGU';
  }
  if (compact === 'vatli' || compact === 'vatly' || compact === 'ly' || compact === 'li') {
    return 'VAT_LI';
  }
  if (compact === 'hoahoc' || compact === 'hoa') return 'HOA_HOC';
  if (compact === 'sinhhoc' || compact === 'sinh') return 'SINH_HOC';
  if (compact === 'lichsu' || compact === 'su') return 'LICH_SU';
  if (compact === 'diali' || compact === 'dialy' || compact === 'dia') return 'DIA_LI';
  if (
    compact === 'giaoducktpl' ||
    compact === 'giaoduckinhtevaphapluat' ||
    compact === 'giaoduckinhtephapluat' ||
    compact === 'gdktpl' ||
    compact === 'ktpl'
  ) {
    return 'GDKTPL';
  }
  if (compact === 'giaoducthechat' || compact === 'gdtc' || compact === 'theduc') {
    return 'GDTC';
  }
  if (compact === 'giaoducdiaphuong' || compact === 'gddp') return 'GDDP';
  if (compact === 'tinhoc' || compact === 'tin') return 'TIN_HOC';
  if (compact === 'congnghe' || compact === 'cn') return 'CONG_NGHE';
  if (
    compact === 'giaoducqpan' ||
    compact === 'giaoducquocphongvaanninh' ||
    compact === 'giaoducquocphonganninh' ||
    compact === 'gdqpan' ||
    compact === 'qpan'
  ) {
    return 'GDQPAN';
  }
  if (
    compact.includes('hoatdongtrainghiem') ||
    compact === 'hdtn' ||
    compact === 'hdtnhn' ||
    compact === 'tnhn'
  ) {
    return 'HDTN';
  }
  if (compact === 'gdcd' || compact === 'giaoduccongdan') return 'GDCD';

  return compact.toUpperCase();
}

function colIndexToLetter(idx) {
  let n = idx + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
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

function getDefaultXmlTools(overrides = {}) {
  const Parser = overrides.DOMParser || globalThis.DOMParser;
  const Serializer = overrides.XMLSerializer || globalThis.XMLSerializer;
  if (!Parser || !Serializer) {
    throw new Error('Thiếu DOMParser/XMLSerializer để xử lý file Excel .xlsx.');
  }
  return {
    parseXml: (xmlStr) => new Parser().parseFromString(xmlStr, 'application/xml'),
    serializeXml: (doc) => new Serializer().serializeToString(doc),
  };
}

async function resolveFirstSheetXmlPath(zip, sheetName, xmlTools) {
  const wbFile = zip.file('xl/workbook.xml');
  const relsFile = zip.file('xl/_rels/workbook.xml.rels');
  if (!wbFile || !relsFile) return 'xl/worksheets/sheet1.xml';

  const wbDoc = xmlTools.parseXml(await wbFile.async('string'));
  const relsDoc = xmlTools.parseXml(await relsFile.async('string'));

  const relMap = {};
  for (const rel of getElementsByLocalName(relsDoc, 'Relationship')) {
    const id = rel.getAttribute('Id');
    const target = rel.getAttribute('Target');
    if (id && target) {
      relMap[id] = target.startsWith('/') ? target.slice(1) : `xl/${target.replace(/^\.?\//, '')}`;
    }
  }

  const sheets = getElementsByLocalName(wbDoc, 'sheet');
  for (const sh of sheets) {
    if (sh.getAttribute('name') === sheetName) {
      const rId = sh.getAttribute('r:id') || sh.getAttributeNS(
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
        'id'
      );
      if (rId && relMap[rId]) return relMap[rId];
    }
  }
  return 'xl/worksheets/sheet1.xml';
}

function normalizeGradeValue(raw) {
  if (raw === null || raw === undefined) return '';
  if (typeof raw === 'number') {
    if (Number.isNaN(raw)) return '';
    return raw;
  }
  const s = cleanText(raw);
  if (!s) return '';
  // Convert Vietnamese decimal comma like "8,5" -> 8.5 when purely numeric
  const numCandidate = s.replace(',', '.');
  if (/^-?\d+(?:\.\d+)?$/.test(numCandidate)) {
    const n = Number(numCandidate);
    if (!Number.isNaN(n)) return n;
  }
  return s;
}

function extractClassAndSubjectFromName(text) {
  const cleaned = cleanText(text)
    .replace(/\.(xlsx|xls|csv)$/i, '')
    .replace(/^SDGHS_/i, '')
    .replace(/_20\d{2}-20\d{2}(\s*\(\d+\))?$/i, '');

  const classMatch = cleaned.match(/(?:^|[\s_\-/\\])((?:10|11|12)[A-Za-z]\d+)(?:$|[\s_\-/\\])/);
  const className = classMatch ? normalizeClassName(classMatch[1]) : '';
  let subjectPart = cleaned;
  if (classMatch) {
    subjectPart = cleanText(
      cleaned
        .replace(classMatch[0], ' ')
        .replace(/[_\-/\\]+/g, ' ')
    );
  } else {
    subjectPart = cleanText(cleaned.replace(/[_\-/\\]+/g, ' '));
  }
  return { className, subjectName: subjectPart };
}

function isZipBytes(u8) {
  return u8 && u8.length >= 4 && u8[0] === 0x50 && u8[1] === 0x4b;
}

/**
 * Unpacks any .zip files in fileInputs into inner spreadsheet files + optional manifest.json.
 */
async function expandFileInputs(fileInputs, allowedExts = /\.(xlsx|xls|csv)$/i) {
  const out = [];
  let manifestFiles = null;

  for (const input of fileInputs) {
    const u8 = input.buffer instanceof Uint8Array ? input.buffer : new Uint8Array(input.buffer);
    const lower = (input.name || '').toLowerCase();

    if (lower.endsWith('.zip') || isZipBytes(u8)) {
      let zip;
      try {
        zip = await JSZip.loadAsync(u8);
      } catch {
        // Not a zip, treat as normal file
        out.push({ name: input.name, path: input.name, buffer: u8 });
        continue;
      }

      // Check if this is actually a single .xlsx workbook (contains xl/workbook.xml)
      if (zip.file('xl/workbook.xml')) {
        out.push({ name: input.name, path: input.name, buffer: u8 });
        continue;
      }

      // It's a real .zip bundle!
      const manifestEntry = zip.file('manifest.json');
      if (manifestEntry) {
        try {
          const mObj = JSON.parse(await manifestEntry.async('string'));
          if (Array.isArray(mObj?.files)) manifestFiles = mObj.files;
        } catch {}
      }

      const entries = Object.values(zip.files).filter((f) => !f.dir && allowedExts.test(f.name) && !f.name.startsWith('__MACOSX'));
      for (const entry of entries) {
        const bytes = await entry.async('uint8array');
        out.push({
          name: entry.name.split('/').pop(),
          path: entry.name,
          buffer: bytes,
        });
      }
    } else {
      out.push({ name: input.name, path: input.name, buffer: u8 });
    }
  }

  return { files: out, manifestFiles };
}

/**
 * Parses SMAS grade workbooks (.zip of SDGHS_*.xlsx or individual .xlsx/.xls workbooks).
 */
export async function parseSmasWorkbooks(fileInputs) {
  const { files } = await expandFileInputs(fileInputs, /\.(xlsx|xls)$/i);
  const sheets = [];
  const classesByNorm = {};
  const subjectNamesMap = new Map();

  for (const file of files) {
    let wb;
    try {
      wb = XLSX.read(file.buffer, { type: 'array', codepage: 65001 });
    } catch {
      continue;
    }

    const fileFallback = extractClassAndSubjectFromName(file.name);

    for (const sheetName of wb.SheetNames) {
      const ws = wb.Sheets[sheetName];
      if (!ws) continue;
      const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
      if (rows.length < 5) continue;

      // Detect metadata from row 0 (SMAS hidden metadata row) and sheetName
      const row0 = rows[0] || [];
      const sheetParsed = extractClassAndSubjectFromName(sheetName);
      const rawClass = cleanText(row0[3]) || sheetParsed.className;
      const className = normalizeClassName(rawClass);
      const rawSubject = cleanText(row0[11]) || sheetParsed.subjectName || fileFallback.subjectName;
      const subjectKey = normalizeSubjectKey(rawSubject);

      if (!className || !subjectKey) continue;

      // Locate header row ("Họ và tên")
      let headerIdx = -1;
      for (let r = 0; r < Math.min(20, rows.length); r++) {
        const joined = rows[r].map((c) => cleanText(c).toLowerCase()).join('|');
        if (joined.includes('họ và tên')) {
          headerIdx = r;
          break;
        }
      }
      if (headerIdx === -1) continue;

      const colMap = {
        stt: -1,
        smasCode: -1,
        name: -1,
        TX1: -1,
        TX2: -1,
        TX3: -1,
        TX4: -1,
        GK: -1,
        CK: -1,
        TB: -1,
        NhanXet: -1,
      };

      const headerRow = rows[headerIdx] || [];
      headerRow.forEach((cell, idx) => {
        const t = cleanText(cell).toLowerCase();
        if (t === 'stt') colMap.stt = idx;
        else if (t === 'mã học sinh') colMap.smasCode = idx;
        else if (t === 'họ và tên') colMap.name = idx;
      });

      // Prefer JSON metadata row directly above headerIdx (SMAS row 10)
      const jsonRow = headerIdx > 0 ? rows[headerIdx - 1] : [];
      let foundPointCodes = false;
      jsonRow.forEach((cell, idx) => {
        if (typeof cell !== 'string' || !cell.trim().startsWith('{')) return;
        try {
          const meta = JSON.parse(cell);
          const code = String(meta.PointCode || '');
          if (code === 'TX1') { colMap.TX1 = idx; foundPointCodes = true; }
          else if (code === 'TX2') { colMap.TX2 = idx; foundPointCodes = true; }
          else if (code === 'TX3') { colMap.TX3 = idx; foundPointCodes = true; }
          else if (code === 'TX4') { colMap.TX4 = idx; foundPointCodes = true; }
          else if (/^DDGgk$/i.test(code)) { colMap.GK = idx; foundPointCodes = true; }
          else if (/^DDGck$/i.test(code)) { colMap.CK = idx; foundPointCodes = true; }
          else if (/^TBM/i.test(code)) { colMap.TB = idx; foundPointCodes = true; }
          else if (/^NhanXet/i.test(code)) { colMap.NhanXet = idx; foundPointCodes = true; }
        } catch {}
      });

      // Fallback header scanning if JSON metadata row isn't present
      if (!foundPointCodes) {
        const subRow = rows[headerIdx + 1] || [];
        let txStart = -1;
        headerRow.forEach((cell, idx) => {
          const t = cleanText(cell).toLowerCase();
          if (t.includes('đđg tx') || t === 'tx') txStart = idx;
          else if (t.includes('đđg gk') || t === 'gk') colMap.GK = idx;
          else if (t.includes('đđg ck') || t === 'ck') colMap.CK = idx;
          else if (t.includes('tbm') || t.includes('tb')) colMap.TB = idx;
          else if (t.includes('nhận xét')) colMap.NhanXet = idx;
        });
        if (txStart !== -1) {
          for (let c = txStart; c < headerRow.length; c++) {
            const sub = cleanText(subRow[c]);
            if (sub === '1') colMap.TX1 = c;
            else if (sub === '2') colMap.TX2 = c;
            else if (sub === '3') colMap.TX3 = c;
            else if (sub === '4') colMap.TX4 = c;
          }
        }
      }

      if (colMap.name === -1) continue;

      // Determine first student row (skip optional subheader row with "1", "2", "3", "4")
      let dataStart = headerIdx + 1;
      if (dataStart < rows.length && !cleanText(rows[dataStart][colMap.name])) {
        dataStart++;
      }

      const students = [];
      const nameCounts = {};
      for (let r = dataStart; r < rows.length; r++) {
        const row = rows[r];
        const fullName = cleanText(row[colMap.name]);
        if (!fullName) continue;
        const normName = normalizePersonName(fullName);
        nameCounts[normName] = (nameCounts[normName] || 0) + 1;

        const grades = {
          TX1: colMap.TX1 >= 0 ? normalizeGradeValue(row[colMap.TX1]) : '',
          TX2: colMap.TX2 >= 0 ? normalizeGradeValue(row[colMap.TX2]) : '',
          TX3: colMap.TX3 >= 0 ? normalizeGradeValue(row[colMap.TX3]) : '',
          TX4: colMap.TX4 >= 0 ? normalizeGradeValue(row[colMap.TX4]) : '',
          GK: colMap.GK >= 0 ? normalizeGradeValue(row[colMap.GK]) : '',
          CK: colMap.CK >= 0 ? normalizeGradeValue(row[colMap.CK]) : '',
          TB: colMap.TB >= 0 ? normalizeGradeValue(row[colMap.TB]) : '',
          NhanXet: colMap.NhanXet >= 0 ? cleanText(row[colMap.NhanXet]) : '',
        };

        students.push({
          stt: colMap.stt >= 0 ? cleanText(row[colMap.stt]) : String(students.length + 1),
          smasCode: colMap.smasCode >= 0 ? cleanText(row[colMap.smasCode]) : '',
          fullName,
          normalizedName: normName,
          accentFreeName: stripVietnameseAccents(fullName).toLowerCase(),
          grades,
        });
      }

      if (students.length === 0) continue;

      const sheetId = `${className}::${subjectKey}::${sheets.length}`;
      const sheetObj = {
        id: sheetId,
        fileName: file.name,
        sheetName,
        className,
        subjectName: rawSubject,
        subjectKey,
        students,
        duplicateNames: Object.keys(nameCounts).filter((k) => nameCounts[k] > 1),
      };
      sheets.push(sheetObj);

      if (!subjectNamesMap.has(subjectKey)) {
        subjectNamesMap.set(subjectKey, rawSubject);
      }

      if (!classesByNorm[className]) {
        classesByNorm[className] = {
          className,
          studentNameSet: new Set(students.map((s) => s.normalizedName)),
          sheetsBySubject: {},
        };
      }
      classesByNorm[className].sheetsBySubject[subjectKey] = sheetObj;
    }
  }

  return {
    sheets,
    classesByNorm,
    subjects: Array.from(subjectNamesMap.entries()).map(([key, name]) => ({ key, name })),
    fileCount: files.length,
  };
}

/**
 * Parses K12Online grade import templates (.zip bundle, .xlsx, .xls, or .csv).
 */
export async function parseK12GradeFiles(fileInputs, xmlToolsArg = {}) {
  const xmlTools = getDefaultXmlTools(xmlToolsArg);
  const { files, manifestFiles } = await expandFileInputs(fileInputs, /\.(xlsx|xls|csv)$/i);

  const manifestByPath = new Map();
  if (Array.isArray(manifestFiles)) {
    for (const m of manifestFiles) {
      if (m.filePath) manifestByPath.set(m.filePath, m);
    }
  }

  const templates = [];

  for (let i = 0; i < files.length; i++) {
    const file = files[i];
    const u8 = file.buffer;

    let wb;
    try {
      wb = XLSX.read(u8, { type: 'array', codepage: 65001 });
    } catch {
      continue;
    }

    const mainSheetName = wb.SheetNames[0];
    const ws = wb.Sheets[mainSheetName];
    if (!ws) continue;

    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
    if (rows.length < 2) continue;

    let headerIdx = -1;
    for (let r = 0; r < Math.min(10, rows.length); r++) {
      const joined = rows[r].map((c) => cleanText(c).toLowerCase()).join('|');
      if (joined.includes('họ và tên') && (joined.includes('tx1') || joined.includes('mã học sinh') || joined.includes('stt'))) {
        headerIdx = r;
        break;
      }
    }
    if (headerIdx === -1) continue;

    const headers = rows[headerIdx].map((h) => cleanText(h));
    const colMap = {
      stt: -1,
      hcmCode: -1,
      studentCode: -1,
      name: -1,
      TX1: -1,
      TX2: -1,
      TX3: -1,
      TX4: -1,
      GK: -1,
      CK: -1,
      TB: -1,
      NhanXet: -1,
      classCode: -1,
      subjectCode: -1,
    };

    headers.forEach((h, idx) => {
      const low = h.toLowerCase();
      if (low === 'stt') colMap.stt = idx;
      else if (low.includes('mã hcm')) colMap.hcmCode = idx;
      else if (low.includes('mã học sinh')) colMap.studentCode = idx;
      else if (low.includes('họ và tên')) colMap.name = idx;
      else if (low === 'tx1') colMap.TX1 = idx;
      else if (low === 'tx2') colMap.TX2 = idx;
      else if (low === 'tx3') colMap.TX3 = idx;
      else if (low === 'tx4') colMap.TX4 = idx;
      else if (low === 'gk') colMap.GK = idx;
      else if (low === 'ck') colMap.CK = idx;
      else if (low.includes('tb kỳ') || low === 'tb' || low.includes('tb kì')) colMap.TB = idx;
      else if (low.includes('nhận xét')) colMap.NhanXet = idx;
      else if (low.includes('mã lớp')) colMap.classCode = idx;
      else if (low.includes('mã môn')) colMap.subjectCode = idx;
    });

    if (colMap.name === -1) continue;

    const students = [];
    let classCode = '';
    let subjectCode = '';

    for (let r = headerIdx + 1; r < rows.length; r++) {
      const row = rows[r];
      const fullName = cleanText(row[colMap.name]);
      if (!fullName) continue;

      const cCode = colMap.classCode >= 0 ? cleanText(row[colMap.classCode]) : '';
      const sCode = colMap.subjectCode >= 0 ? cleanText(row[colMap.subjectCode]) : '';
      if (cCode && !classCode) classCode = cCode;
      if (sCode && !subjectCode) subjectCode = sCode;

      students.push({
        rowIndex: r,
        excelRow: r + 1,
        stt: colMap.stt >= 0 ? cleanText(row[colMap.stt]) : String(students.length + 1),
        hcmCode: colMap.hcmCode >= 0 ? cleanText(row[colMap.hcmCode]) : '',
        studentCode: colMap.studentCode >= 0 ? cleanText(row[colMap.studentCode]) : '',
        fullName,
        normalizedName: normalizePersonName(fullName),
        accentFreeName: stripVietnameseAccents(fullName).toLowerCase(),
        classCode: cCode,
        subjectCode: sCode,
        currentGrades: {
          TX1: colMap.TX1 >= 0 ? normalizeGradeValue(row[colMap.TX1]) : '',
          TX2: colMap.TX2 >= 0 ? normalizeGradeValue(row[colMap.TX2]) : '',
          TX3: colMap.TX3 >= 0 ? normalizeGradeValue(row[colMap.TX3]) : '',
          TX4: colMap.TX4 >= 0 ? normalizeGradeValue(row[colMap.TX4]) : '',
          GK: colMap.GK >= 0 ? normalizeGradeValue(row[colMap.GK]) : '',
          CK: colMap.CK >= 0 ? normalizeGradeValue(row[colMap.CK]) : '',
          TB: colMap.TB >= 0 ? normalizeGradeValue(row[colMap.TB]) : '',
          NhanXet: colMap.NhanXet >= 0 ? cleanText(row[colMap.NhanXet]) : '',
        },
      });
    }

    if (students.length === 0) continue;

    // Detect if original file is lossless .xlsx zip
    let isXlsxZip = false;
    let sheetXmlPath = 'xl/worksheets/sheet1.xml';
    if (isZipBytes(u8)) {
      try {
        const zip = await JSZip.loadAsync(u8);
        if (zip.file('xl/workbook.xml')) {
          isXlsxZip = true;
          sheetXmlPath = await resolveFirstSheetXmlPath(zip, mainSheetName, xmlTools);
        }
      } catch {
        isXlsxZip = false;
      }
    }

    const metaFromManifest = manifestByPath.get(file.path);
    const nameHint = extractClassAndSubjectFromName(file.path || file.name);

    const detectedClassName = normalizeClassName(
      metaFromManifest?.className || nameHint.className || ''
    );
    const detectedSubjectName = cleanText(
      metaFromManifest?.subjectName || nameHint.subjectName || ''
    );
    const gradeMatch = detectedClassName.match(/^(10|11|12)/);

    templates.push({
      id: `k12_${i}_${file.name}`,
      fileName: file.name,
      filePath: file.path,
      mainSheetName,
      isXlsxZip,
      sheetXmlPath,
      rawBuffer: u8,
      aoaRows: rows,
      headerIdx,
      headers,
      colMap,
      classCode,
      subjectCode,
      k12Grade: metaFromManifest?.grade || (gradeMatch ? gradeMatch[1] : ''),
      k12ClassId: metaFromManifest?.classId || '',
      k12CodeSubject: metaFromManifest?.codeSubject || '',
      detectedClassName,
      detectedSubjectName,
      students,
    });
  }

  return templates;
}

/**
 * Matches all K12 templates against SMAS sheets and prepares merged grades + diagnostics.
 */
export function matchK12WithSmas({
  k12Templates,
  smasData,
  options = {},
  subjectOverrides = {},
  classOverrides = {},
  studentOverrides = {},
}) {
  const opts = {
    includeTX: true,
    includeGK: true,
    includeCK: true,
    includeTB: false,
    includeNhanXet: false,
    overwriteExisting: false,
    ...options,
  };

  const results = [];
  let totalMatchedFiles = 0;
  let totalStudents = 0;
  let totalMatchedStudents = 0;
  let totalFilledCells = 0;
  let totalWarnings = 0;

  for (const tpl of k12Templates) {
    // 1. Resolve Class Name (explicit override -> detected -> student roster inference)
    let resolvedClass = normalizeClassName(
      classOverrides[tpl.id] ||
      (tpl.classCode && classOverrides[`CC:${tpl.classCode}`]) ||
      tpl.detectedClassName
    );
    let classInferred = false;

    if (!resolvedClass && smasData && Object.keys(smasData.classesByNorm).length > 0) {
      let bestClass = '';
      let bestRatio = 0;
      for (const [clsName, clsInfo] of Object.entries(smasData.classesByNorm)) {
        let hits = 0;
        for (const st of tpl.students) {
          if (clsInfo.studentNameSet.has(st.normalizedName)) hits++;
        }
        const ratio = hits / tpl.students.length;
        if (ratio > bestRatio) {
          bestRatio = ratio;
          bestClass = clsName;
        }
      }
      if (bestRatio >= 0.5) {
        resolvedClass = bestClass;
        classInferred = true;
      }
    }

    // 2. Resolve Subject Name & Key
    const rawSubject = cleanText(
      subjectOverrides[tpl.id] ||
      (tpl.subjectCode && subjectOverrides[`SC:${tpl.subjectCode}`]) ||
      tpl.detectedSubjectName
    );
    const resolvedSubjectKey = normalizeSubjectKey(rawSubject);

    // 3. Find SMAS sheet
    const clsInfo = resolvedClass ? smasData?.classesByNorm?.[resolvedClass] : null;
    const smasSheet = clsInfo && resolvedSubjectKey
      ? clsInfo.sheetsBySubject?.[resolvedSubjectKey] || null
      : null;

    // Build lookup indexes on SMAS sheet
    const exactBuckets = new Map();
    const accentFreeBuckets = new Map();
    if (smasSheet) {
      for (let idx = 0; idx < smasSheet.students.length; idx++) {
        const s = smasSheet.students[idx];
        if (!exactBuckets.has(s.normalizedName)) exactBuckets.set(s.normalizedName, []);
        exactBuckets.get(s.normalizedName).push({ ...s, smasIdx: idx });

        if (!accentFreeBuckets.has(s.accentFreeName)) accentFreeBuckets.set(s.accentFreeName, []);
        accentFreeBuckets.get(s.accentFreeName).push({ ...s, smasIdx: idx });
      }
    }

    const usedExactOccurrence = new Map();
    const usedAccentOccurrence = new Map();
    const matchedRows = [];
    const fileWarnings = [];

    let fileMatchedStudents = 0;
    let fileFilledCells = 0;

    for (const k12St of tpl.students) {
      totalStudents++;
      let smasMatch = null;
      let matchType = 'unmatched';

      if (smasSheet) {
        const overrideKey = `${tpl.id}::${k12St.rowIndex}`;
        const pickedSmasCode = studentOverrides[overrideKey]?.smasCode;

        if (pickedSmasCode) {
          smasMatch = smasSheet.students.find((s) => s.smasCode === pickedSmasCode) || null;
          if (smasMatch) matchType = 'manual';
        }

        if (!smasMatch) {
          const exactList = exactBuckets.get(k12St.normalizedName) || [];
          if (exactList.length === 1) {
            smasMatch = exactList[0];
            matchType = 'exact';
          } else if (exactList.length > 1) {
            const occ = usedExactOccurrence.get(k12St.normalizedName) || 0;
            usedExactOccurrence.set(k12St.normalizedName, occ + 1);
            smasMatch = exactList[Math.min(occ, exactList.length - 1)];
            matchType = 'duplicate';
            fileWarnings.push({
              type: 'duplicate',
              rowIndex: k12St.rowIndex,
              studentName: k12St.fullName,
              message: `Trùng tên "${k12St.fullName}" trong lớp ${resolvedClass} (ghép với mã SMAS ${smasMatch.smasCode}). Cần kiểm tra thứ tự đúng!`,
            });
          } else {
            const afList = accentFreeBuckets.get(k12St.accentFreeName) || [];
            if (afList.length > 0) {
              const occ = usedAccentOccurrence.get(k12St.accentFreeName) || 0;
              usedAccentOccurrence.set(k12St.accentFreeName, occ + 1);
              smasMatch = afList[Math.min(occ, afList.length - 1)];
              matchType = 'fuzzy';
              fileWarnings.push({
                type: 'fuzzy',
                rowIndex: k12St.rowIndex,
                studentName: k12St.fullName,
                message: `Khớp không dấu: K12 "${k12St.fullName}" ↔ SMAS "${smasMatch.fullName}"`,
              });
            }
          }
        }
      }

      if (smasMatch) {
        fileMatchedStudents++;
        totalMatchedStudents++;
      } else if (smasSheet) {
        fileWarnings.push({
          type: 'unmatched_student',
          rowIndex: k12St.rowIndex,
          studentName: k12St.fullName,
          message: `Không tìm thấy học sinh "${k12St.fullName}" trong bảng điểm SMAS ${smasSheet.sheetName}.`,
        });
      }

      const finalGrades = {};
      const cellOverrideObj = studentOverrides[`${tpl.id}::${k12St.rowIndex}`]?.cells || {};

      for (const field of GRADE_FIELDS) {
        const colExists = tpl.colMap[field] >= 0;
        if (!colExists) {
          finalGrades[field] = '';
          continue;
        }

        if (Object.prototype.hasOwnProperty.call(cellOverrideObj, field)) {
          finalGrades[field] = cellOverrideObj[field];
          if (finalGrades[field] !== '') fileFilledCells++;
          continue;
        }

        const existing = k12St.currentGrades[field];
        const allowField =
          (field.startsWith('TX') && opts.includeTX) ||
          (field === 'GK' && opts.includeGK) ||
          (field === 'CK' && opts.includeCK) ||
          (field === 'TB' && opts.includeTB) ||
          (field === 'NhanXet' && opts.includeNhanXet);

        const incoming = allowField && smasMatch ? smasMatch.grades[field] : '';
        if (existing !== '' && !opts.overwriteExisting) {
          finalGrades[field] = existing;
        } else if (incoming !== '' && incoming !== undefined && incoming !== null) {
          finalGrades[field] = incoming;
          fileFilledCells++;
        } else {
          finalGrades[field] = existing;
        }
      }

      matchedRows.push({
        ...k12St,
        matchType,
        smasStudent: smasMatch,
        smasCandidates: smasSheet
          ? (exactBuckets.get(k12St.normalizedName) || accentFreeBuckets.get(k12St.accentFreeName) || [])
          : [],
        finalGrades,
      });
    }

    if (!smasSheet) {
      fileWarnings.unshift({
        type: 'unmatched_sheet',
        rowIndex: -1,
        studentName: '',
        message: !resolvedClass
          ? 'Chưa nhận diện được tên Lớp của file K12 này.'
          : !rawSubject
            ? `Đã nhận diện lớp ${resolvedClass}, nhưng chưa rõ tên Môn (Mã môn K12: ${tpl.subjectCode || '?'}) để ghép với SMAS.`
            : `Không tìm thấy sheet SMAS cho lớp ${resolvedClass} · môn ${rawSubject}.`,
      });
    } else {
      totalMatchedFiles++;
    }

    totalFilledCells += fileFilledCells;
    totalWarnings += fileWarnings.length;

    results.push({
      template: tpl,
      resolvedClass,
      classInferred,
      resolvedSubjectName: smasSheet?.subjectName || rawSubject,
      resolvedSubjectKey,
      smasSheet,
      matchedRows,
      matchedStudentsCount: fileMatchedStudents,
      totalStudentsCount: tpl.students.length,
      filledCellsCount: fileFilledCells,
      warnings: fileWarnings,
    });
  }

  return {
    files: results,
    stats: {
      totalFiles: k12Templates.length,
      matchedFiles: totalMatchedFiles,
      totalStudents,
      matchedStudents: totalMatchedStudents,
      filledCells: totalFilledCells,
      warningCount: totalWarnings,
    },
  };
}

/**
 * Exports a single filled K12 file as .xlsx Uint8Array.
 * Preserves original .xlsx XML formatting/styles when template is .xlsx;
 * falls back cleanly to SheetJS .xlsx output when source template is .csv or .xls.
 */
export async function exportFilledK12Xlsx(mergedResult, xmlToolsArg = {}) {
  const { template, matchedRows } = mergedResult;

  if (template.isXlsxZip) {
    const xmlTools = getDefaultXmlTools(xmlToolsArg);
    const zip = await JSZip.loadAsync(template.rawBuffer);
    const sheetFile = zip.file(template.sheetXmlPath);
    if (!sheetFile) {
      throw new Error(`Không tìm thấy worksheet XML: ${template.sheetXmlPath}`);
    }

    const sheetDoc = xmlTools.parseXml(await sheetFile.async('string'));
    const sheetNs = sheetDoc.documentElement.namespaceURI || 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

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
        const txt = getElementsByLocalName(siList[i], 't').map((t) => t.textContent || '').join('');
        if (!stringToIndex.has(txt)) stringToIndex.set(txt, i);
      }
      nextSsIndex = siList.length;
    }

    let addedSs = 0;
    const getOrAddSharedString = (text) => {
      if (stringToIndex.has(text)) return stringToIndex.get(text);
      const idx = nextSsIndex++;
      stringToIndex.set(text, idx);
      addedSs++;
      const si = ssDoc.createElementNS(ssNs, 'si');
      const t = ssDoc.createElementNS(ssNs, 't');
      if (/^\s|\s$/.test(text)) t.setAttribute('xml:space', 'preserve');
      t.textContent = text;
      si.appendChild(t);
      ssRoot.appendChild(si);
      return idx;
    };

    const sheetData = getElementsByLocalName(sheetDoc, 'sheetData')[0];
    if (!sheetData) throw new Error('File mẫu K12 thiếu sheetData.');

    const rowMap = new Map();
    for (const rowEl of getElementsByLocalName(sheetData, 'row')) {
      const rNum = Number(rowEl.getAttribute('r'));
      if (rNum) rowMap.set(rNum, rowEl);
    }

    for (const st of matchedRows) {
      let rowEl = rowMap.get(st.excelRow);
      if (!rowEl) {
        rowEl = sheetDoc.createElementNS(sheetNs, 'row');
        rowEl.setAttribute('r', String(st.excelRow));
        sheetData.appendChild(rowEl);
        rowMap.set(st.excelRow, rowEl);
      }

      const cellMap = new Map();
      const rowCells = Array.from(rowEl.childNodes).filter(
        (n) => n.nodeType === 1 && (n.localName || n.nodeName.split(':').pop()) === 'c'
      );
      for (const cEl of rowCells) {
        const rRef = cEl.getAttribute('r');
        if (rRef) cellMap.set(rRef.toUpperCase(), cEl);
      }

      for (const field of GRADE_FIELDS) {
        const colIdx = template.colMap[field];
        if (colIdx < 0) continue;

        const val = st.finalGrades[field];
        const colLetter = colIndexToLetter(colIdx);
        const cellRef = `${colLetter}${st.excelRow}`;
        let cEl = cellMap.get(cellRef);

        if (!cEl) {
          if (val === '' || val === null || val === undefined) continue;
          cEl = sheetDoc.createElementNS(sheetNs, 'c');
          cEl.setAttribute('r', cellRef);
          let inserted = false;
          const existingCells = Array.from(rowEl.childNodes).filter(
            (n) => n.nodeType === 1 && (n.localName || n.nodeName.split(':').pop()) === 'c'
          );
          for (const existing of existingCells) {
            const parsed = splitCellRef(existing.getAttribute('r'));
            if (parsed && parsed.colIdx > colIdx) {
              rowEl.insertBefore(cEl, existing);
              inserted = true;
              break;
            }
          }
          if (!inserted) rowEl.appendChild(cEl);
          cellMap.set(cellRef, cEl);
        }

        while (cEl.firstChild) cEl.removeChild(cEl.firstChild);

        if (val === '' || val === null || val === undefined) {
          cEl.removeAttribute('t');
        } else if (typeof val === 'number' && !Number.isNaN(val)) {
          cEl.removeAttribute('t');
          const vEl = sheetDoc.createElementNS(sheetNs, 'v');
          vEl.textContent = String(val);
          cEl.appendChild(vEl);
        } else {
          const textVal = String(val);
          if (ssDoc) {
            const ssIdx = getOrAddSharedString(textVal);
            cEl.setAttribute('t', 's');
            const vEl = sheetDoc.createElementNS(sheetNs, 'v');
            vEl.textContent = String(ssIdx);
            cEl.appendChild(vEl);
          } else {
            cEl.setAttribute('t', 'inlineStr');
            const isEl = sheetDoc.createElementNS(sheetNs, 'is');
            const tEl = sheetDoc.createElementNS(ssNs, 't');
            if (/^\s|\s$/.test(textVal)) tEl.setAttribute('xml:space', 'preserve');
            tEl.textContent = textVal;
            isEl.appendChild(tEl);
            cEl.appendChild(isEl);
          }
        }
      }
    }

    if (ssDoc && addedSs > 0) {
      const curCount = Number(ssRoot.getAttribute('count') || 0);
      if (curCount) ssRoot.setAttribute('count', String(curCount + addedSs));
      ssRoot.setAttribute('uniqueCount', String(nextSsIndex));
    }

    zip.file(template.sheetXmlPath, xmlTools.serializeXml(sheetDoc));
    if (ssDoc) {
      zip.file('xl/sharedStrings.xml', xmlTools.serializeXml(ssDoc));
    }

    return await zip.generateAsync({
      type: 'uint8array',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 },
    });
  }

  // Fallback for .csv or .xls input: build clean .xlsx preserving every non-grade column verbatim
  const outAoa = template.aoaRows.map((r) => [...r]);
  for (const st of matchedRows) {
    const rowArr = outAoa[st.rowIndex];
    if (!rowArr) continue;
    for (const field of GRADE_FIELDS) {
      const colIdx = template.colMap[field];
      if (colIdx < 0) continue;
      rowArr[colIdx] = st.finalGrades[field] ?? '';
    }
  }

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(outAoa);
  ws['!cols'] = [
    { wch: 6 },
    { wch: 22 },
    { wch: 16 },
    { wch: 26 },
    { wch: 8 },
    { wch: 8 },
    { wch: 8 },
    { wch: 8 },
    { wch: 8 },
    { wch: 8 },
    { wch: 9 },
    { wch: 24 },
    { wch: 28 },
    { wch: 18 },
  ];
  XLSX.utils.book_append_sheet(wb, ws, template.mainSheetName || 'Sheet1');
  const buf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });
  return new Uint8Array(buf);
}

export function buildOutputFileName(mergedResult) {
  const cls = mergedResult.resolvedClass || 'Lop';
  const subj = cleanText(
    mergedResult.template.detectedSubjectName ||
      mergedResult.resolvedSubjectName ||
      mergedResult.template.subjectCode ||
      'Mon'
  ).replace(/[\\/:*?"<>|]/g, '_');
  if (cls && subj) return `${cls}__${subj}_K12.xlsx`;
  return mergedResult.template.fileName.replace(/\.(xlsx|xls|csv)$/i, '') + '_DaNhap.xlsx';
}

/**
 * Bundles all filled K12 .xlsx files into one .zip grouped by Class folder.
 */
export async function exportAllFilledK12Zip(mergedResults, xmlToolsArg = {}) {
  const zip = new JSZip();
  const usedPaths = new Set();
  const manifest = [];

  for (const res of mergedResults) {
    const bytes = await exportFilledK12Xlsx(res, xmlToolsArg);
    const folder = (res.resolvedClass || 'ChuaPhanLop').replace(/[\\/:*?"<>|]/g, '_');
    let baseName = buildOutputFileName(res);
    let fullPath = `${folder}/${baseName}`;
    let dup = 2;
    while (usedPaths.has(fullPath)) {
      fullPath = `${folder}/${baseName.replace(/\.xlsx$/i, `_${dup}.xlsx`)}`;
      dup++;
    }
    usedPaths.add(fullPath);
    zip.file(fullPath, bytes);
    const gMatch = (res.resolvedClass || '').match(/^(10|11|12)/);
    manifest.push({
      filePath: fullPath,
      grade: res.template.k12Grade || (gMatch ? gMatch[1] : ''),
      className: res.resolvedClass || '',
      subjectName: res.resolvedSubjectName || '',
      classId: res.template.k12ClassId || '',
      codeSubject: res.template.k12CodeSubject || '',
      matchedStudentsCount: res.matchedStudentsCount,
      filledCellsCount: res.filledCellsCount,
    });
  }

  zip.file(
    'manifest.json',
    JSON.stringify(
      {
        source: 'k12-filled-grades-v1',
        exportedAt: new Date().toISOString(),
        count: manifest.length,
        files: manifest,
      },
      null,
      2
    )
  );

  return await zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
}
