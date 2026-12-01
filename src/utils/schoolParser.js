import * as XLSX from 'xlsx';
import {
  cleanText,
  makeSlotKey,
  normalizeClassName,
  parseDayNumber,
  parseSessionCode,
} from './subjectMapper.js';

/**
 * Converts a SheetJS worksheet into a 2D array of string cell values,
 * preserving exact row/column indices.
 */
function sheetToMatrix(ws) {
  if (!ws || !ws['!ref']) return [];
  const range = XLSX.utils.decode_range(ws['!ref']);
  const rows = [];
  for (let r = range.s.r; r <= range.e.r; r++) {
    const row = new Array(range.e.c + 1).fill('');
    for (let c = range.s.c; c <= range.e.c; c++) {
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = ws[addr];
      if (cell) {
        const val = cell.w !== undefined ? cell.w : cell.v;
        row[c] = cleanText(val);
      }
    }
    rows.push(row);
  }
  return rows;
}

/**
 * Parses a sheet in "HS" (Học Sinh) block layout where classes appear
 * vertically and/or side-by-side (e.g. 10A1 beside 10A2).
 */
function parseHsLayout(matrix) {
  const classes = {};
  const anchors = [];

  for (let r = 0; r < matrix.length; r++) {
    const row = matrix[r];
    for (let c = 0; c < row.length; c++) {
      const cell = row[c];
      if (!cell) continue;
      const match = cell.match(/Tên\s*lớp\s*:\s*(.+)/i);
      if (match) {
        let rawName = cleanText(match[1]);
        if (!rawName) {
          // Class name might be in the adjacent cell
          rawName = cleanText(row[c + 1]) || cleanText(row[c + 2]);
        }
        if (rawName) {
          anchors.push({ r, c, rawName });
        }
      }
    }
  }

  for (const anchor of anchors) {
    const classKey = normalizeClassName(anchor.rawName);
    let homeroom = '';

    // Check 1-3 rows below anchor for "Chủ nhiệm : ..."
    for (let rr = anchor.r + 1; rr <= Math.min(anchor.r + 3, matrix.length - 1); rr++) {
      for (let cc = Math.max(0, anchor.c - 1); cc <= Math.min(anchor.c + 4, matrix[rr].length - 1); cc++) {
        const text = matrix[rr][cc];
        const hmMatch = text.match(/Chủ\s*nhiệm\s*:\s*(.+)/i);
        if (hmMatch) {
          homeroom = cleanText(hmMatch[1]) || cleanText(matrix[rr][cc + 1]);
          break;
        }
      }
      if (homeroom) break;
    }

    // Find the T2..T7 header row within [anchor.r + 1 .. anchor.r + 6]
    let headerRowIdx = -1;
    let dayCols = {};
    const colSearchMin = Math.max(0, anchor.c - 2);
    const colSearchMax = anchor.c + 12;

    for (let rr = anchor.r + 1; rr <= Math.min(anchor.r + 6, matrix.length - 1); rr++) {
      const candidateCols = {};
      for (let cc = colSearchMin; cc <= Math.min(colSearchMax, matrix[rr].length - 1); cc++) {
        const day = parseDayNumber(matrix[rr][cc]);
        if (day && day >= 2 && day <= 7 && candidateCols[day] === undefined) {
          candidateCols[day] = cc;
        }
      }
      if (Object.keys(candidateCols).length >= 4) {
        headerRowIdx = rr;
        dayCols = candidateCols;
        break;
      }
    }

    if (headerRowIdx === -1) continue;

    const minDayCol = Math.min(...Object.values(dayCols));
    const periodCol = minDayCol - 1;
    const sessionCol = minDayCol - 2;

    const slots = {};
    let currentSession = null;
    let emptyStreak = 0;

    for (let rr = headerRowIdx + 1; rr < Math.min(headerRowIdx + 18, matrix.length); rr++) {
      const row = matrix[rr];
      const leftWindowText = [
        row[Math.max(0, anchor.c)] || '',
        row[Math.max(0, sessionCol)] || '',
        row[Math.max(0, periodCol)] || '',
      ].join(' ');

      if (/Trường\s*THPT|Tên\s*lớp\s*:/i.test(leftWindowText)) {
        break;
      }

      if (sessionCol >= 0 && row[sessionCol]) {
        const parsedSess = parseSessionCode(row[sessionCol]);
        if (parsedSess) currentSession = parsedSess;
      }

      const rawPeriod = periodCol >= 0 ? cleanText(row[periodCol]) : '';
      let periodNum = null;
      let rowSession = currentSession;

      const spMatch = rawPeriod.match(/^([SC])\s*(\d+)$/i);
      if (spMatch) {
        rowSession = spMatch[1].toUpperCase();
        currentSession = rowSession;
        periodNum = Number(spMatch[2]);
      } else if (/^\d+$/.test(rawPeriod)) {
        periodNum = Number(rawPeriod);
      }

      if (!rowSession || !periodNum) {
        emptyStreak++;
        if (emptyStreak >= 3) break;
        continue;
      }
      emptyStreak = 0;

      for (const [dayStr, colIdx] of Object.entries(dayCols)) {
        const subject = cleanText(row[colIdx]);
        if (subject) {
          slots[makeSlotKey(Number(dayStr), rowSession, periodNum)] = subject;
        }
      }
    }

    classes[classKey] = {
      className: cleanText(anchor.rawName),
      normalizedName: classKey,
      homeroom,
      slots,
    };
  }

  return classes;
}

/**
 * Fallback parser for master grid sheets ("Thứ | Buổi | Tiết | 10A1 | 10A2 ...").
 */
function parseMasterGridLayout(matrix) {
  const classes = {};
  for (let r = 0; r < matrix.length; r++) {
    const row = matrix[r];
    if (
      cleanText(row[0]).toLowerCase() === 'thứ' &&
      cleanText(row[1]).toLowerCase() === 'buổi' &&
      cleanText(row[2]).toLowerCase() === 'tiết'
    ) {
      const classCols = [];
      for (let c = 3; c < row.length; c++) {
        const name = cleanText(row[c]);
        if (name) {
          const norm = normalizeClassName(name);
          classCols.push({ c, norm, name });
          if (!classes[norm]) {
            classes[norm] = {
              className: name,
              normalizedName: norm,
              homeroom: '',
              slots: {},
            };
          }
        }
      }

      let curDay = null;
      let curSession = null;
      for (let rr = r + 1; rr < matrix.length; rr++) {
        const rRow = matrix[rr];
        if (cleanText(rRow[0]).toLowerCase() === 'thứ' && cleanText(rRow[1]).toLowerCase() === 'buổi') {
          r = rr - 1;
          break;
        }
        if (rRow[0]) {
          const d = parseDayNumber(rRow[0]);
          if (d) curDay = d;
        }
        if (rRow[1]) {
          const s = parseSessionCode(rRow[1]);
          if (s) curSession = s;
        }
        const periodNum = /^\d+$/.test(cleanText(rRow[2])) ? Number(cleanText(rRow[2])) : null;
        if (!curDay || !curSession || !periodNum) continue;

        for (const col of classCols) {
          let val = cleanText(rRow[col.c]);
          if (!val) continue;
          // Master grid cells look like "TNHN-Diễm KT" or "QP-AN-Nguyệt"
          if (/^QP-AN-/i.test(val)) {
            val = 'QP-AN';
          } else if (val.includes('-')) {
            val = cleanText(val.split('-')[0]);
          }
          classes[col.norm].slots[makeSlotKey(curDay, curSession, periodNum)] = val;
        }
      }
    }
  }
  return classes;
}

/**
 * Reads a school timetable file (ArrayBuffer) and returns workbook metadata + parsed classes.
 */
export function parseSchoolWorkbook(arrayBuffer, preferredSheetName = null) {
  const wb = XLSX.read(arrayBuffer, { type: 'array' });
  const sheetNames = wb.SheetNames || [];

  let selectedSheet = preferredSheetName && sheetNames.includes(preferredSheetName)
    ? preferredSheetName
    : null;

  if (!selectedSheet) {
    // Prefer exact "HS" (case-insensitive)
    selectedSheet = sheetNames.find((n) => cleanText(n).toUpperCase() === 'HS') || null;
  }

  // If no sheet named HS, scan sheets for "Tên lớp :" layout
  if (!selectedSheet) {
    for (const name of sheetNames) {
      const m = sheetToMatrix(wb.Sheets[name]);
      const parsed = parseHsLayout(m);
      if (Object.keys(parsed).length > 0) {
        selectedSheet = name;
        break;
      }
    }
  }

  if (!selectedSheet && sheetNames.length > 0) {
    selectedSheet = sheetNames[0];
  }

  const ws = selectedSheet ? wb.Sheets[selectedSheet] : null;
  const matrix = sheetToMatrix(ws);

  let classes = parseHsLayout(matrix);
  let detectedFormat = 'HS';
  if (Object.keys(classes).length === 0) {
    classes = parseMasterGridLayout(matrix);
    detectedFormat = Object.keys(classes).length > 0 ? 'MASTER_GRID' : 'UNKNOWN';
  }

  return {
    sheetNames,
    selectedSheet,
    detectedFormat,
    classes,
    workbook: wb,
  };
}

/**
 * Re-parses a specific sheet from an already-loaded SheetJS workbook.
 */
export function parseSchoolSheetFromWorkbook(wb, sheetName) {
  const ws = wb.Sheets[sheetName];
  const matrix = sheetToMatrix(ws);
  let classes = parseHsLayout(matrix);
  let detectedFormat = 'HS';
  if (Object.keys(classes).length === 0) {
    classes = parseMasterGridLayout(matrix);
    detectedFormat = Object.keys(classes).length > 0 ? 'MASTER_GRID' : 'UNKNOWN';
  }
  return {
    sheetNames: wb.SheetNames || [],
    selectedSheet: sheetName,
    detectedFormat,
    classes,
    workbook: wb,
  };
}
