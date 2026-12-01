/**
 * Utilities for normalizing schedule slots and mapping school timetable subjects
 * to K12Online dropdown options.
 */

export const DEFAULT_IGNORED_SUBJECTS = ['KNS', 'MOS', 'STEM', 'AVBN', 'GD AI'];

export const DEFAULT_SUBJECT_ALIASES = {
  KTPL: 'Giáo dục kinh tế và pháp luật',
  GDKTPL: 'Giáo dục kinh tế và pháp luật',
  'GDKT&PL': 'Giáo dục kinh tế và pháp luật',
  GDTC: 'Giáo dục thể chất',
  'GDĐP': 'Giáo dục địa phương',
  GDDP: 'Giáo dục địa phương',
  'QP-AN': 'GDQP-AN',
  QPAN: 'GDQP-AN',
  GDQP: 'GDQP-AN',
  'GDQP-AN': 'GDQP-AN',
  'VẬT LÍ': 'Vật lí',
  'VẬT LÝ': 'Vật lí',
  'ĐỊA LÍ': 'Địa lí',
  'ĐỊA LÝ': 'Địa lí',
  'HÓA HỌC': 'Hóa học',
  'HOÁ HỌC': 'Hóa học',
  'TOÁN': 'Toán',
  'NGỮ VĂN': 'Ngữ văn',
  'NGOẠI NGỮ': 'Ngoại ngữ',
  'TIẾNG ANH': 'Ngoại ngữ',
  'SINH HỌC': 'Sinh học',
  'LỊCH SỬ': 'Lịch sử',
  'TIN HỌC': 'Tin học',
  'CÔNG NGHỆ': 'Công nghệ',
};

export const TNHN_SPECIAL_2 = 'Hoạt động trải nghiệm, hướng nghiệp 2';
export const TNHN_NORMAL = 'Hoạt động trải nghiệm, hướng nghiệp';

export const DAY_LABELS = {
  2: 'Thứ hai',
  3: 'Thứ ba',
  4: 'Thứ tư',
  5: 'Thứ năm',
  6: 'Thứ sáu',
  7: 'Thứ bảy',
  8: 'Chủ nhật',
};

export const SESSION_LABELS = {
  S: 'Buổi sáng',
  C: 'Buổi chiều',
};

export function cleanText(value) {
  if (value === null || value === undefined) return '';
  return String(value).replace(/\u00A0/g, ' ').replace(/\s+/g, ' ').trim();
}

export function normalizeClassName(name) {
  return cleanText(name).toUpperCase().replace(/\s+/g, '');
}

/**
 * Normalizes Vietnamese text for tolerant matching (e.g., "Vật lý" vs "Vật lí",
 * "Hoá học" vs "Hóa học").
 */
export function normalizeForCompare(str) {
  return cleanText(str)
    .toLowerCase()
    .replace(/hoá/g, 'hóa')
    .replace(/toá/g, 'tóa')
    .replace(/lý/g, 'lí')
    .replace(/kỹ/g, 'kĩ')
    .replace(/mỹ/g, 'mĩ')
    .replace(/thuỷ/g, 'thủy')
    .replace(/quý/g, 'quí')
    .replace(/\s+/g, ' ')
    .trim();
}

export function stripAccentsAndSpaces(str) {
  return cleanText(str)
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D')
    .toUpperCase()
    .replace(/[^A-Z0-9]/g, '');
}

export function parseDayNumber(raw) {
  const s = normalizeForCompare(raw);
  if (!s) return null;
  if (/^t?2$/.test(s) || s.includes('thứ hai') || s.includes('thứ 2')) return 2;
  if (/^t?3$/.test(s) || s.includes('thứ ba') || s.includes('thứ 3')) return 3;
  if (/^t?4$/.test(s) || s.includes('thứ tư') || s.includes('thứ 4')) return 4;
  if (/^t?5$/.test(s) || s.includes('thứ năm') || s.includes('thứ 5')) return 5;
  if (/^t?6$/.test(s) || s.includes('thứ sáu') || s.includes('thứ 6')) return 6;
  if (/^t?7$/.test(s) || s.includes('thứ bảy') || s.includes('thứ 7')) return 7;
  if (s === 'cn' || s.includes('chủ nhật')) return 8;
  return null;
}

export function parseSessionCode(raw) {
  const s = normalizeForCompare(raw);
  if (!s) return null;
  if (s === 's' || s === 'sáng' || s.includes('buổi sáng')) return 'S';
  if (s === 'c' || s === 'chiều' || s.includes('buổi chiều')) return 'C';
  return null;
}

export function makeSlotKey(day, session, period) {
  return `${day}-${session}-${period}`;
}

function matchInDropdown(candidate, allowedOptions) {
  if (!allowedOptions || allowedOptions.length === 0) {
    return candidate;
  }
  const exact = allowedOptions.find((opt) => opt === candidate);
  if (exact) return exact;

  const trimmed = cleanText(candidate);
  const exactTrim = allowedOptions.find((opt) => cleanText(opt) === trimmed);
  if (exactTrim) return exactTrim;

  const normCandidate = normalizeForCompare(candidate);
  const normMatch = allowedOptions.find((opt) => normalizeForCompare(opt) === normCandidate);
  if (normMatch) return normMatch;

  return null;
}

export function isIgnoredSubject(rawSubject, ignoredList = DEFAULT_IGNORED_SUBJECTS) {
  const cleaned = cleanText(rawSubject);
  if (!cleaned) return false;
  const compactSubject = stripAccentsAndSpaces(cleaned);
  return ignoredList.some((item) => {
    const cleanedItem = cleanText(item);
    if (!cleanedItem) return false;
    if (cleaned.toUpperCase() === cleanedItem.toUpperCase()) return true;
    return compactSubject === stripAccentsAndSpaces(cleanedItem);
  });
}

function isTnhnSubject(rawSubject) {
  const upper = cleanText(rawSubject).toUpperCase();
  const compact = stripAccentsAndSpaces(rawSubject);
  return (
    upper === 'TNHN' ||
    upper === 'HĐTN' ||
    upper === 'HĐTNHN' ||
    compact === 'TNHN' ||
    compact === 'HDTN' ||
    compact === 'HDTNHN' ||
    normalizeForCompare(rawSubject) === normalizeForCompare(TNHN_NORMAL) ||
    normalizeForCompare(rawSubject) === normalizeForCompare(TNHN_SPECIAL_2)
  );
}

/**
 * Resolves a single timetable cell from the school's HS sheet into a K12 dropdown value.
 */
export function resolveSubject({
  rawSubject,
  day,
  session,
  period,
  allowedOptions = null,
  ignoredSubjects = DEFAULT_IGNORED_SUBJECTS,
  customAliases = {},
  fallbackTnhn2 = true,
}) {
  const cleaned = cleanText(rawSubject);
  if (!cleaned) {
    return {
      rawSubject: '',
      value: '',
      status: 'empty',
      reason: '',
      isTnhn2: false,
      isSkipped: false,
    };
  }

  // 1. Check ignored subjects (KNS, MOS, STEM, AVBN, GD AI, ...)
  if (isIgnoredSubject(cleaned, ignoredSubjects)) {
    return {
      rawSubject: cleaned,
      value: '',
      status: 'skipped',
      reason: `Bỏ trống theo quy tắc (môn ngoài chương trình: ${cleaned})`,
      isTnhn2: false,
      isSkipped: true,
    };
  }

  // 2. Special rule for TNHN
  if (isTnhnSubject(cleaned)) {
    const isMondayFirstTwo = Number(day) === 2 && session === 'S' && (Number(period) === 1 || Number(period) === 2);
    if (isMondayFirstTwo) {
      const matched2 = matchInDropdown(TNHN_SPECIAL_2, allowedOptions);
      if (matched2) {
        return {
          rawSubject: cleaned,
          value: matched2,
          status: 'ok',
          reason: 'TNHN 2 tiết đầu sáng Thứ 2',
          isTnhn2: true,
          isSkipped: false,
        };
      }
      // Class dropdown does not include "Hoạt động trải nghiệm, hướng nghiệp 2"
      if (fallbackTnhn2) {
        const matchedNormal = matchInDropdown(TNHN_NORMAL, allowedOptions);
        if (matchedNormal) {
          return {
            rawSubject: cleaned,
            value: matchedNormal,
            status: 'fallback',
            reason: `Hộp thả K12 của lớp không có "${TNHN_SPECIAL_2}", đã tự chọn "${matchedNormal}"`,
            isTnhn2: false,
            isSkipped: false,
          };
        }
      }
      return {
        rawSubject: cleaned,
        value: TNHN_SPECIAL_2,
        status: 'unmatched',
        reason: `Không tìm thấy "${TNHN_SPECIAL_2}" trong hộp thả K12 của lớp`,
        isTnhn2: true,
        isSkipped: false,
      };
    } else {
      const matchedNormal = matchInDropdown(TNHN_NORMAL, allowedOptions);
      if (matchedNormal) {
        return {
          rawSubject: cleaned,
          value: matchedNormal,
          status: 'ok',
          reason: 'TNHN ngoài 2 tiết đầu sáng Thứ 2',
          isTnhn2: false,
          isSkipped: false,
        };
      }
      return {
        rawSubject: cleaned,
        value: TNHN_NORMAL,
        status: 'unmatched',
        reason: `Không tìm thấy "${TNHN_NORMAL}" trong hộp thả K12 của lớp`,
        isTnhn2: false,
        isSkipped: false,
      };
    }
  }

  // 3. Custom + default alias mapping
  const mergedAliases = { ...DEFAULT_SUBJECT_ALIASES, ...customAliases };
  const upperKey = cleaned.toUpperCase();
  let candidate = mergedAliases[upperKey] || mergedAliases[cleaned] || cleaned;

  // Also check alias keys ignoring accents/punctuation
  if (candidate === cleaned) {
    const compactKey = stripAccentsAndSpaces(cleaned);
    for (const [k, v] of Object.entries(mergedAliases)) {
      if (stripAccentsAndSpaces(k) === compactKey) {
        candidate = v;
        break;
      }
    }
  }

  const matched = matchInDropdown(candidate, allowedOptions);
  if (matched) {
    return {
      rawSubject: cleaned,
      value: matched,
      status: 'ok',
      reason: '',
      isTnhn2: false,
      isSkipped: false,
    };
  }

  // Try matching raw directly if alias didn't match dropdown
  if (candidate !== cleaned) {
    const rawMatched = matchInDropdown(cleaned, allowedOptions);
    if (rawMatched) {
      return {
        rawSubject: cleaned,
        value: rawMatched,
        status: 'ok',
        reason: '',
        isTnhn2: false,
        isSkipped: false,
      };
    }
  }

  return {
    rawSubject: cleaned,
    value: candidate,
    status: 'unmatched',
    reason: `Môn "${cleaned}" (${candidate}) chưa khớp hộp thả của lớp`,
    isTnhn2: false,
    isSkipped: false,
  };
}
