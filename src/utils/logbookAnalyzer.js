import * as XLSX from 'xlsx';
import { cleanText, normalizeClassName } from './subjectMapper.js';

/**
 * Extracts grade level ('10', '11', '12') from class name like '10A1', '11A5', '12A15'.
 */
export function detectGradeFromClass(className) {
  const m = cleanText(className).match(/^(10|11|12)\b|^(10|11|12)[A-Za-z]/);
  if (m) return m[1] || m[2];
  return 'Khác';
}

export function extractDateKey(dayLabel) {
  const text = cleanText(dayLabel);
  const full = text.match(/(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (full) {
    return `${full[1].padStart(2, '0')}/${full[2].padStart(2, '0')}/${full[3]}`;
  }
  const short = text.match(/(\d{1,2})\/(\d{1,2})/);
  if (short) {
    return `${short[1].padStart(2, '0')}/${short[2].padStart(2, '0')}`;
  }
  return text;
}

export function isDateExcluded(dayLabel, excludedDates = []) {
  if (!excludedDates || excludedDates.length === 0) return false;
  const key = extractDateKey(dayLabel);
  const shortKey = key.slice(0, 5);
  return excludedDates.some((ex) => {
    const exNorm = extractDateKey(ex);
    return exNorm === key || (shortKey.length === 5 && exNorm.slice(0, 5) === shortKey);
  });
}

export function extractAvailableDays(logbookPayload) {
  const map = new Map();
  const addLabel = (raw) => {
    const label = cleanText(raw);
    if (!label) return;
    const key = extractDateKey(label);
    if (!key || map.has(key)) return;
    const shortMatch = key.match(/^(\d{2}\/\d{2})/);
    map.set(key, {
      key,
      label,
      shortDate: shortMatch ? shortMatch[1] : label,
    });
  };

  for (const cls of logbookPayload?.classes || []) {
    for (const h of cls.dayHeaders || []) addLabel(h);
    for (const e of cls.entries || []) addLabel(e.dayLabel);
  }

  const dayOrder = (lbl) => {
    const l = lbl.toLowerCase();
    if (l.includes('thứ hai') || l.includes('thứ 2')) return 2;
    if (l.includes('thứ ba') || l.includes('thứ 3')) return 3;
    if (l.includes('thứ tư') || l.includes('thứ 4')) return 4;
    if (l.includes('thứ năm') || l.includes('thứ 5')) return 5;
    if (l.includes('thứ sáu') || l.includes('thứ 6')) return 6;
    if (l.includes('thứ bảy') || l.includes('thứ 7')) return 7;
    return 99;
  };

  return Array.from(map.values()).sort((a, b) => dayOrder(a.label) - dayOrder(b.label));
}

/**
 * Parses the optional Excel/CSV "THỐNG KÊ TÌNH HÌNH CỦA LỚP THEO TUẦN".
 */
export function parseClassSummaryExcel(arrayBuffer) {
  const wb = XLSX.read(arrayBuffer, { type: 'array' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

  let headerIdx = -1;
  for (let r = 0; r < Math.min(rows.length, 15); r++) {
    const joined = rows[r].map((c) => cleanText(c).toLowerCase()).join('|');
    if (joined.includes('lớp') && joined.includes('tổng số tiết') && joined.includes('đã ký')) {
      headerIdx = r;
      break;
    }
  }
  if (headerIdx === -1) {
    throw new Error('Không nhận diện được bảng "Thống kê tình hình của lớp theo tuần".');
  }

  const headers = rows[headerIdx].map((h) => cleanText(h).toLowerCase());
  const colIdx = {
    grade: headers.findIndex((h) => h.includes('khối')),
    className: headers.findIndex((h) => h === 'lớp' || h.includes('tên lớp')),
    totalPeriods: headers.findIndex((h) => h.includes('tổng số tiết')),
    signedPeriods: headers.findIndex((h) => h.includes('đã ký')),
    score: headers.findIndex((h) => h.includes('điểm xếp loại')),
    gvcnStatus: headers.findIndex((h) => h.includes('ký chốt')),
  };

  const result = {};
  for (let r = headerIdx + 1; r < rows.length; r++) {
    const row = rows[r];
    const rawClass = cleanText(row[colIdx.className]);
    if (!rawClass) continue;
    const norm = normalizeClassName(rawClass);
    result[norm] = {
      className: rawClass,
      normalizedName: norm,
      grade: colIdx.grade >= 0 ? cleanText(row[colIdx.grade]) : `Khối ${detectGradeFromClass(rawClass)}`,
      totalPeriods: Number(row[colIdx.totalPeriods]) || 0,
      signedPeriods: Number(row[colIdx.signedPeriods]) || 0,
      k12ReportedScore: Number(row[colIdx.score]) || 0,
      gvcnStatus: colIdx.gvcnStatus >= 0 ? cleanText(row[colIdx.gvcnStatus]) : '',
    };
  }
  return result;
}

/**
 * Parses the optional Excel/CSV "THỐNG KÊ TÌNH HÌNH CỦA GIÁO VIÊN THEO TUẦN".
 */
export function parseTeacherSummaryExcel(arrayBuffer) {
  const wb = XLSX.read(arrayBuffer, { type: 'array' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

  let headerIdx = -1;
  for (let r = 0; r < Math.min(rows.length, 15); r++) {
    const joined = rows[r].map((c) => cleanText(c).toLowerCase()).join('|');
    if (joined.includes('giáo viên') && joined.includes('tổng số tiết')) {
      headerIdx = r;
      break;
    }
  }
  if (headerIdx === -1) {
    throw new Error('Không nhận diện được bảng "Thống kê tình hình của giáo viên theo tuần".');
  }

  const headers = rows[headerIdx].map((h) => cleanText(h).toLowerCase());
  const colIdx = {
    teacher: headers.findIndex((h) => h.includes('giáo viên')),
    account: headers.findIndex((h) => h.includes('tài khoản')),
    totalPeriods: headers.findIndex((h) => h.includes('tổng số tiết')),
    mainSigned: headers.findIndex((h) => h.includes('ký chính')),
    subSigned: headers.findIndex((h) => h.includes('ký thay')),
  };

  const teachers = [];
  for (let r = headerIdx + 1; r < rows.length; r++) {
    const row = rows[r];
    const name = cleanText(row[colIdx.teacher]);
    if (!name) continue;
    teachers.push({
      teacher: name,
      account: colIdx.account >= 0 ? cleanText(row[colIdx.account]) : '',
      totalPeriods: Number(row[colIdx.totalPeriods]) || 0,
      mainSigned: Number(row[colIdx.mainSigned]) || 0,
      subSigned: Number(row[colIdx.subSigned]) || 0,
    });
  }
  return teachers;
}

/**
 * Computes exact per-class averages, anomalies, unsigned periods, and grade rankings
 * from the detailed logbook JSON collected from K12Online.
 */
export function analyzeLogbookData({
  logbookPayload,
  classSummaryMap = null,
  maxScorePerPeriod = 40,
  autoCapOverMax = false,
  tieBreakBySignedCount = true,
  scoreOverrides = {}, // periodId -> number | null
  excludedDates = [], // e.g. ['24/11/2026']
}) {
  const classes = logbookPayload?.classes || [];
  const classResults = [];
  const allAnomalies = [];
  const unsignedWithContent = [];
  const unsignedEmpty = [];

  for (const cls of classes) {
    const className = cleanText(cls.className);
    const normalizedName = normalizeClassName(className);
    const grade = detectGradeFromClass(className);
    const entries = cls.entries || [];
    const summaryInfo = classSummaryMap?.[normalizedName] || null;

    let activePeriodCount = 0;
    let excludedPeriodCount = 0;
    let signedCount = 0;
    let validScoreSum = 0;
    let rawSignedScoreSum = 0;
    let unsignedWithScoreCount = 0;
    let unsignedWithScoreSum = 0;
    let unsignedCommentOnlyCount = 0;
    let unsignedEmptyCount = 0;
    let anomalyCount = 0;
    const annotatedEntries = [];

    for (let idx = 0; idx < entries.length; idx++) {
      const entry = entries[idx];
      const isHoliday = isDateExcluded(entry.dayLabel, excludedDates);
      annotatedEntries.push({ ...entry, isHoliday });
      if (isHoliday) {
        excludedPeriodCount++;
        continue;
      }
      activePeriodCount++;
      const entryId = entry.id || `${normalizedName}::${entry.dayLabel}::${entry.session}::${entry.period}::${idx}`;
      const hasOverride = Object.prototype.hasOwnProperty.call(scoreOverrides, entryId);
      const rawScore = entry.score !== null && entry.score !== undefined && entry.score !== ''
        ? Number(entry.score)
        : null;

      let effectiveScore = hasOverride
        ? (scoreOverrides[entryId] === '' || scoreOverrides[entryId] === null ? null : Number(scoreOverrides[entryId]))
        : rawScore;

      const isSigned = Boolean(entry.signed);
      const hasLessonOrComment = Boolean(cleanText(entry.lesson) || cleanText(entry.comment));

      if (isSigned) {
        signedCount++;
        if (rawScore !== null && !Number.isNaN(rawScore)) {
          rawSignedScoreSum += rawScore;
        }

        const isMissingScore = effectiveScore === null || Number.isNaN(effectiveScore);
        const isOverMax = !isMissingScore && effectiveScore > maxScorePerPeriod;
        const isNegative = !isMissingScore && effectiveScore < 0;

        if (isOverMax && autoCapOverMax && !hasOverride) {
          effectiveScore = maxScorePerPeriod;
        }

        if (isMissingScore || (isOverMax && !autoCapOverMax) || isNegative) {
          anomalyCount++;
          allAnomalies.push({
            entryId,
            className,
            normalizedName,
            grade,
            dayLabel: entry.dayLabel || '',
            session: entry.session || '',
            period: entry.period || '',
            subject: entry.subject || '',
            teacher: entry.teacher || '',
            rawScore,
            effectiveScore,
            reason: isMissingScore
              ? 'GVBM đã ký nhưng không có điểm xếp loại'
              : isNegative
              ? `Điểm âm (${effectiveScore})`
              : `Điểm nhập vượt trần ${maxScorePerPeriod} (${effectiveScore} điểm)`,
            edited: hasOverride,
          });
        } else if (isOverMax && autoCapOverMax) {
          // Record informational note when auto-capped
          allAnomalies.push({
            entryId,
            className,
            normalizedName,
            grade,
            dayLabel: entry.dayLabel || '',
            session: entry.session || '',
            period: entry.period || '',
            subject: entry.subject || '',
            teacher: entry.teacher || '',
            rawScore,
            effectiveScore,
            reason: `Đã tự cắt từ ${rawScore} về ${maxScorePerPeriod} điểm`,
            autoCapped: true,
            edited: hasOverride,
          });
        }

        if (effectiveScore !== null && !Number.isNaN(effectiveScore)) {
          validScoreSum += effectiveScore;
        }
      } else {
        // Unsigned period!
        const hasScore = rawScore !== null && !Number.isNaN(rawScore);
        if (hasScore) {
          unsignedWithScoreCount++;
          unsignedWithScoreSum += rawScore;
          unsignedWithContent.push({
            entryId,
            className,
            normalizedName,
            grade,
            dayLabel: entry.dayLabel || '',
            session: entry.session || '',
            period: entry.period || '',
            subject: entry.subject || '',
            teacher: entry.teacher || '',
            score: rawScore,
            comment: entry.comment || '',
            statusLabel: `Có điểm (${rawScore}) nhưng CHƯA KÝ`,
          });
        } else if (hasLessonOrComment) {
          unsignedCommentOnlyCount++;
          unsignedWithContent.push({
            entryId,
            className,
            normalizedName,
            grade,
            dayLabel: entry.dayLabel || '',
            session: entry.session || '',
            period: entry.period || '',
            subject: entry.subject || '',
            teacher: entry.teacher || '',
            score: null,
            comment: entry.comment || '',
            statusLabel: 'Có bài/nhận xét nhưng CHƯA KÝ',
          });
        } else {
          unsignedEmptyCount++;
          unsignedEmpty.push({
            entryId,
            className,
            normalizedName,
            grade,
            dayLabel: entry.dayLabel || '',
            session: entry.session || '',
            period: entry.period || '',
            subject: entry.subject || '',
            teacher: entry.teacher || '',
          });
        }
      }
    }

    const totalPeriods = entries.length > 0 ? activePeriodCount : (cls.summaryTotalPeriods || summaryInfo?.totalPeriods || 0);
    const avgScore = signedCount > 0 ? validScoreSum / signedCount : 0;
    const avgScoreRounded = Math.round(avgScore * 100) / 100;
    const signedRate = totalPeriods > 0 ? Math.round((signedCount / totalPeriods) * 1000) / 10 : 0;

    // Cross-check with K12 summary (either from Classroom/list or uploaded Excel)
    const k12TotalScore = summaryInfo?.k12ReportedScore ?? cls.summaryScore ?? null;
    const k12Diff =
      k12TotalScore !== null && k12TotalScore !== undefined
        ? Math.round((k12TotalScore - validScoreSum) * 100) / 100
        : null;

    classResults.push({
      className,
      normalizedName,
      grade,
      totalPeriods,
      excludedPeriodCount,
      signedCount,
      unsignedWithScoreCount,
      unsignedWithScoreSum,
      unsignedCommentOnlyCount,
      unsignedEmptyCount,
      unsignedTotalCount: totalPeriods - signedCount,
      signedRate,
      validScoreSum,
      rawSignedScoreSum,
      avgScore,
      avgScoreRounded,
      anomalyCount,
      k12TotalScore,
      k12Diff,
      gvcnSigned:
        Boolean(cls.gvcnSigned) ||
        (/đã\s*ký/i.test(summaryInfo?.gvcnStatus || cls.gvcnStatus || '') &&
          !/chưa\s*ký/i.test(summaryInfo?.gvcnStatus || cls.gvcnStatus || '')),
      gvcnStatus:
        summaryInfo?.gvcnStatus ||
        (cls.gvcnSigned ? 'GVCN đã ký' : cls.gvcnStatus || '--'),
      entries: annotatedEntries,
    });
  }

  // Group and rank per grade: '10', '11', '12'
  const rankingsByGrade = { '10': [], '11': [], '12': [] };
  for (const gradeKey of ['10', '11', '12']) {
    const list = classResults
      .filter((c) => c.grade === gradeKey)
      .sort((a, b) => {
        if (Math.abs(b.avgScoreRounded - a.avgScoreRounded) > 1e-9) {
          return b.avgScoreRounded - a.avgScoreRounded;
        }
        if (tieBreakBySignedCount && b.signedCount !== a.signedCount) {
          return b.signedCount - a.signedCount;
        }
        return a.className.localeCompare(b.className, 'vi');
      });

    let currentRank = 0;
    let prevKey = null;
    list.forEach((item, idx) => {
      const rankKey = tieBreakBySignedCount
        ? `${item.avgScoreRounded}::${item.signedCount}`
        : `${item.avgScoreRounded}`;
      if (rankKey !== prevKey) {
        currentRank = idx + 1;
        prevKey = rankKey;
      }
      item.rank = currentRank;
    });

    rankingsByGrade[gradeKey] = list;
  }

  // Infer dateRange from entries' dayLabel ("Thứ hai (23/11/2026)") if not provided
  let dateRange = logbookPayload?.dateRange || '';
  if (!dateRange) {
    const foundDates = [];
    for (const cls of classes) {
      for (const e of cls.entries || []) {
        const m = cleanText(e.dayLabel).match(/\d{2}\/\d{2}\/\d{4}/);
        if (m && !foundDates.includes(m[0])) foundDates.push(m[0]);
      }
      if (foundDates.length >= 2) break;
    }
    if (foundDates.length >= 2) {
      dateRange = `${foundDates[0]} – ${foundDates[foundDates.length - 1]}`;
    } else if (foundDates.length === 1) {
      dateRange = foundDates[0];
    }
  }

  return {
    schoolYear: logbookPayload?.schoolYear || '',
    semester: logbookPayload?.semester || '',
    week: logbookPayload?.week || '',
    weekLabel: logbookPayload?.weekLabel || '',
    dateRange,
    exportedAt: logbookPayload?.exportedAt || '',
    excludedDates,
    classResults,
    rankingsByGrade,
    allAnomalies,
    unsignedWithContent,
    unsignedEmpty,
  };
}
