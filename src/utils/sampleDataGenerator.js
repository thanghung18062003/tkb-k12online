import JSZip from 'jszip';
import * as XLSX from 'xlsx';

const SAMPLE_K12_CLASSES = [
  '12A9', '12A8', '12A7', '12A6', '12A5', '12A4', '12A3', '12A2',
  '12A15', '12A13', '12A1', '11A7', '11A1', '10A2', '10A1',
];

const BASE_SUBJECTS = [
  'Giáo dục thể chất',
  'Giáo dục địa phương',
  'GDQP-AN',
  'Hoạt động trải nghiệm, hướng nghiệp',
  'Hoạt động trải nghiệm, hướng nghiệp 2',
  'Công nghệ',
  'Địa lí',
  'Lịch sử',
  'Ngữ văn',
  'Sinh học',
  'Hóa học',
  'Vật lí',
  'Tin học',
  'Giáo dục kinh tế và pháp luật',
  'Toán',
  'Ngoại ngữ',
];

const CLASSES_WITHOUT_TNHN2 = new Set(['12A6', '12A4', '12A3', '12A13']);
const CLASSES_WITH_AVBN_DROPDOWN = new Set(['11A7', '10A2']);

const SAMPLE_HS_SCHEDULES = {
  '10A1': {
    homeroom: 'Ngô Thị Diễm',
    S: {
      1: ['TNHN', 'Ngoại ngữ', 'Tin học', 'Hóa học', 'AVBN', ''],
      2: ['TNHN', 'Vật lí', 'Ngoại ngữ', 'Lịch sử', 'AVBN', ''],
      3: ['Vật lí', 'Ngữ văn', 'GDĐP', 'GDTC', 'STEM', ''],
      4: ['Tin học', 'Ngữ văn', 'TNHN', 'GDTC', 'KNS', ''],
      5: ['', '', '', '', '', ''],
    },
    C: {
      1: ['Hóa học', 'GD AI', 'Toán', 'Vật lí', 'KTPL', ''],
      2: ['Toán', 'MOS', 'Toán', 'QP-AN', 'Hóa học', ''],
      3: ['Toán', 'MOS', 'KTPL', 'Ngoại ngữ', 'Ngữ văn', ''],
      4: ['', '', '', '', '', ''],
      5: ['', '', '', '', '', ''],
    },
  },
  '10A2': {
    homeroom: 'Dương Phúc Trân Châu',
    S: {
      1: ['TNHN', 'GD AI', 'KTPL', 'Toán', 'Lịch sử', ''],
      2: ['TNHN', 'STEM', 'GDĐP', 'QP-AN', 'Ngoại ngữ', ''],
      3: ['Toán', 'MOS', 'GDTC', 'Tin học', 'Ngoại ngữ', ''],
      4: ['Ngữ văn', 'AVBN', 'GDTC', 'Tin học', 'Vật lí', ''],
      5: ['', '', '', '', '', ''],
    },
    C: {
      1: ['Hóa học', 'Ngoại ngữ', 'Toán', 'Vật lí', 'AVBN', ''],
      2: ['Hóa học', 'Hóa học', 'Toán', 'Ngữ văn', 'MOS', ''],
      3: ['Vật lí', 'KTPL', 'TNHN', 'Ngữ văn', 'KNS', ''],
      4: ['', '', '', '', '', ''],
      5: ['', '', '', '', '', ''],
    },
  },
  '11A1': {
    homeroom: 'Đinh Tấn Phát',
    S: {
      1: ['TNHN', 'Ngoại ngữ', 'KNS', 'Toán', 'GDĐP', ''],
      2: ['TNHN', 'KTPL', 'MOS', 'Toán', 'Hóa học', ''],
      3: ['Vật lí', 'Tin học', 'AVBN', 'Ngữ văn', 'Tin học', ''],
      4: ['Vật lí', 'Hóa học', 'STEM', 'Ngoại ngữ', 'KTPL', ''],
      5: ['', '', '', '', '', ''],
    },
    C: {
      1: ['Toán', 'TNHN', 'GDTC', 'Vật lí', 'MOS', ''],
      2: ['Toán', 'Ngữ văn', 'GDTC', 'QP-AN', 'AVBN', ''],
      3: ['Hóa học', 'Ngữ văn', 'Ngoại ngữ', 'Lịch sử', 'GD AI', ''],
      4: ['', '', '', '', '', ''],
      5: ['', '', '', '', '', ''],
    },
  },
  '11A7': {
    homeroom: 'Trương Hồng Ân',
    S: {
      1: ['TNHN', 'Ngoại ngữ', 'Ngoại ngữ', 'Toán', 'AVBN', ''],
      2: ['TNHN', 'Vật lí', 'Tin học', 'Toán', 'KNS', ''],
      3: ['Toán', 'GDTC', 'Lịch sử', 'Tin học', 'MOS', ''],
      4: ['Ngữ văn', 'GDTC', 'Địa lí', 'Ngoại ngữ', 'GD AI', ''],
      5: ['', '', '', '', '', ''],
    },
    C: {
      1: ['KTPL', 'QP-AN', 'STEM', 'Ngữ văn', 'GDĐP', ''],
      2: ['Lịch sử', 'TNHN', 'MOS', 'Vật lí', 'Ngữ văn', ''],
      3: ['Địa lí', 'KTPL', 'AVBN', 'Địa lí', 'Ngữ văn', ''],
      4: ['', '', '', '', '', ''],
      5: ['', '', '', '', '', ''],
    },
  },
  '12A1': {
    homeroom: 'Hồ Thị Ngọc Dung',
    S: {
      1: ['TNHN', 'GDTC', 'GD AI', 'Ngữ văn', 'Toán', ''],
      2: ['TNHN', 'GDTC', 'KNS', 'Ngữ văn', 'Toán', ''],
      3: ['Ngoại ngữ', 'Ngoại ngữ', 'AVBN', 'Sinh học', 'Lịch sử', ''],
      4: ['Vật lí', '', 'AVBN', 'Ngoại ngữ', 'Tin học', ''],
      5: ['', '', '', '', '', ''],
    },
    C: {
      1: ['Hóa học', 'Sinh học', 'Tin học', 'Toán', 'QP-AN', ''],
      2: ['Toán', 'Hóa học', 'Lịch sử', 'Vật lí', 'Vật lí', ''],
      3: ['GDĐP', 'Ngữ văn', 'TNHN', 'Hóa học', '', ''],
      4: ['', '', '', '', '', ''],
      5: ['', '', '', '', '', ''],
    },
  },
  '12A3': {
    homeroom: 'Nguyễn Thị Hồng Nhung',
    S: {
      1: ['TNHN', 'Hóa học', 'Lịch sử', 'Sinh học', 'Ngữ văn', ''],
      2: ['TNHN', 'Sinh học', 'Ngoại ngữ', 'Vật lí', 'Ngữ văn', ''],
      3: ['Toán', 'TNHN', 'Tin học', 'Vật lí', 'GDTC', ''],
      4: ['Ngữ văn', 'Vật lí', 'GDĐP', '', 'GDTC', ''],
      5: ['', '', '', '', '', ''],
    },
    C: {
      1: ['Ngoại ngữ', 'Ngoại ngữ', 'AVBN', 'GD AI', 'Toán', ''],
      2: ['Lịch sử', 'Tin học', 'AVBN', 'KNS', 'Toán', ''],
      3: ['Hóa học', 'QP-AN', 'Toán', 'Hóa học', '', ''],
      4: ['', '', '', '', '', ''],
      5: ['', '', '', '', '', ''],
    },
  },
  '12A4': {
    homeroom: 'Trần Thị An',
    S: {
      1: ['TNHN', 'KTPL', 'GDTC', 'GD AI', 'Tin học', ''],
      2: ['TNHN', 'Ngữ văn', 'GDTC', 'KNS', 'Lịch sử', ''],
      3: ['Toán', 'Vật lí', 'KTPL', 'AVBN', 'Toán', ''],
      4: ['Vật lí', 'Hóa học', 'Lịch sử', 'AVBN', 'Toán', ''],
      5: ['', '', '', '', '', ''],
    },
    C: {
      1: ['Toán', 'GDĐP', 'Ngoại ngữ', 'QP-AN', 'Ngữ văn', ''],
      2: ['Ngoại ngữ', 'Ngoại ngữ', 'Tin học', 'Vật lí', 'Ngữ văn', ''],
      3: ['', 'TNHN', '', 'Hóa học', 'Hóa học', ''],
      4: ['', '', '', '', '', ''],
      5: ['', '', '', '', '', ''],
    },
  },
  '12A6': {
    homeroom: 'Nguyễn Thị Minh',
    S: {
      1: ['TNHN', 'Hóa học', 'Toán', 'Tin học', 'GDTC', ''],
      2: ['TNHN', 'Ngoại ngữ', 'Toán', 'Toán', 'GDTC', ''],
      3: ['Hóa học', 'Ngoại ngữ', 'Lịch sử', 'Ngữ văn', 'KTPL', ''],
      4: ['Toán', 'QP-AN', 'GDĐP', 'Ngữ văn', 'Lịch sử', ''],
      5: ['', '', '', '', '', ''],
    },
    C: {
      1: ['KTPL', 'Vật lí', 'AVBN', 'KNS', 'Ngữ văn', ''],
      2: ['Vật lí', 'Vật lí', 'AVBN', 'GD AI', 'TNHN', ''],
      3: ['Ngoại ngữ', 'Tin học', '', '', 'Hóa học', ''],
      4: ['', '', '', '', '', ''],
      5: ['', '', '', '', '', ''],
    },
  },
  '12A8': {
    homeroom: 'Trần Thị Diễm Hương',
    S: {
      1: ['TNHN', 'Vật lí', 'Ngoại ngữ', 'Ngữ văn', 'QP-AN', ''],
      2: ['TNHN', 'Ngoại ngữ', 'Lịch sử', 'Ngữ văn', 'Lịch sử', ''],
      3: ['KTPL', 'Ngữ văn', 'TNHN', 'Tin học', 'Tin học', ''],
      4: ['Ngoại ngữ', 'GDĐP', 'Tin học', '', 'KTPL', ''],
      5: ['', '', '', '', '', ''],
    },
    C: {
      1: ['GDTC', 'KNS', 'Sinh học', 'Sinh học', 'GD AI', ''],
      2: ['GDTC', 'AVBN', 'Toán', 'Toán', 'AVBN', ''],
      3: ['Vật lí', 'Vật lí', 'Toán', 'Toán', '', ''],
      4: ['', '', '', '', '', ''],
      5: ['', '', '', '', '', ''],
    },
  },
  '12A9': {
    homeroom: 'Phạm Thị Thùy Dung',
    S: {
      1: ['TNHN', 'GD AI', 'GDTC', 'Công nghệ', 'TNHN', ''],
      2: ['TNHN', 'KNS', 'GDTC', 'Sinh học', 'Ngữ văn', ''],
      3: ['Ngữ văn', 'AVBN', 'Ngoại ngữ', 'Toán', 'Ngữ văn', ''],
      4: ['Hóa học', 'AVBN', 'Ngoại ngữ', '', 'Lịch sử', ''],
      5: ['', '', '', '', '', ''],
    },
    C: {
      1: ['Lịch sử', 'Hóa học', 'Địa lí', 'Địa lí', 'Toán', ''],
      2: ['GDĐP', 'Sinh học', 'Toán', 'Hóa học', 'Toán', ''],
      3: ['Công nghệ', 'Sinh học', 'QP-AN', 'Ngoại ngữ', '', ''],
      4: ['', '', '', '', '', ''],
      5: ['', '', '', '', '', ''],
    },
  },
  '12A13': {
    homeroom: 'Phạm Văn Sang',
    S: {
      1: ['TNHN', 'KTPL', 'Địa lí', 'GDĐP', 'Ngữ văn', ''],
      2: ['TNHN', 'Ngữ văn', 'TNHN', 'Sinh học', 'Ngữ văn', ''],
      3: ['Địa lí', 'Công nghệ', 'Ngoại ngữ', 'Toán', 'KTPL', ''],
      4: ['Ngoại ngữ', 'Ngoại ngữ', 'KTPL', 'Toán', 'Lịch sử', ''],
      5: ['', '', '', '', '', ''],
    },
    C: {
      1: ['Ngữ văn', 'AVBN', 'KNS', 'Lịch sử', 'GDTC', ''],
      2: ['Sinh học', 'GD AI', 'AVBN', 'Công nghệ', 'GDTC', ''],
      3: ['Toán', '', '', 'Địa lí', 'QP-AN', ''],
      4: ['', '', '', '', '', ''],
      5: ['', '', '', '', '', ''],
    },
  },
  '12A15': {
    homeroom: 'Nguyễn Thị Hà Thi',
    S: {
      1: ['TNHN', 'Ngữ văn', 'GDĐP', 'AVBN', 'Ngữ văn', ''],
      2: ['TNHN', 'Công nghệ', 'Địa lí', 'AVBN', 'Ngữ văn', ''],
      3: ['Ngoại ngữ', 'TNHN', 'KTPL', 'KNS', 'GDTC', ''],
      4: ['Toán', 'KTPL', 'Sinh học', 'GD AI', 'GDTC', ''],
      5: ['', '', '', '', '', ''],
    },
    C: {
      1: ['Lịch sử', 'Ngoại ngữ', 'QP-AN', 'Địa lí', 'KTPL', ''],
      2: ['Địa lí', 'Ngữ văn', 'Ngoại ngữ', 'Sinh học', 'Toán', ''],
      3: ['', '', 'Lịch sử', 'Công nghệ', 'Toán', ''],
      4: ['', '', '', '', '', ''],
      5: ['', '', '', '', '', ''],
    },
  },
};

// Fill remaining sample classes (12A7, 12A5, 12A2) for completeness
SAMPLE_HS_SCHEDULES['12A7'] = { ...SAMPLE_HS_SCHEDULES['12A8'], homeroom: 'Võ Huy Hoàng' };
SAMPLE_HS_SCHEDULES['12A5'] = { ...SAMPLE_HS_SCHEDULES['12A9'], homeroom: 'Trịnh Thị Thùy' };
SAMPLE_HS_SCHEDULES['12A2'] = { ...SAMPLE_HS_SCHEDULES['12A1'], homeroom: 'Nguyễn Thị Cẩm Châu' };

/**
 * Generates an authentic K12Online import template .xlsx (Uint8Array)
 * with merged cells and Excel <dataValidations> dropdown lists on Sheet2.
 */
export async function createSampleK12TemplateBuffer() {
  const days = ['Thứ hai', 'Thứ ba', 'Thứ tư', 'Thứ năm', 'Thứ sáu', 'Thứ bảy'];
  const rows = [['Thứ', 'Buổi', 'Tiết', ...SAMPLE_K12_CLASSES]];
  const merges = [];

  let rowIdx = 1;
  for (let dIdx = 0; dIdx < days.length; dIdx++) {
    const dayName = days[dIdx];
    const sessions = dIdx === days.length - 1 ? ['Buổi sáng'] : ['Buổi sáng', 'Buổi chiều'];
    const dayStart = rowIdx;

    for (const sess of sessions) {
      const sessStart = rowIdx;
      for (let p = 1; p <= 5; p++) {
        rows.push([
          p === 1 && sess === 'Buổi sáng' ? dayName : '',
          p === 1 ? sess : '',
          p,
          ...SAMPLE_K12_CLASSES.map(() => ''),
        ]);
        rowIdx++;
      }
      merges.push({ s: { r: sessStart, c: 1 }, e: { r: rowIdx - 1, c: 1 } });
    }
    merges.push({ s: { r: dayStart, c: 0 }, e: { r: rowIdx - 1, c: 0 } });
  }

  const wb = XLSX.utils.book_new();
  const ws1 = XLSX.utils.aoa_to_sheet(rows);
  ws1['!merges'] = merges;
  ws1['!cols'] = [{ wch: 12 }, { wch: 12 }, { wch: 7 }, ...SAMPLE_K12_CLASSES.map(() => ({ wch: 24 }))];
  XLSX.utils.book_append_sheet(wb, ws1, 'ThoiKhoaBieu');

  // Build Sheet2 (DanhMucMon) holding dropdown lists per class
  const maxOptRows = BASE_SUBJECTS.length + 1;
  const sheet2Aoa = Array.from({ length: maxOptRows + 1 }, () =>
    new Array(SAMPLE_K12_CLASSES.length).fill('')
  );

  const classOptCounts = [];
  SAMPLE_K12_CLASSES.forEach((cls, idx) => {
    sheet2Aoa[0][idx] = cls;
    let opts = [...BASE_SUBJECTS];
    if (CLASSES_WITHOUT_TNHN2.has(cls)) {
      opts = opts.filter((o) => o !== 'Hoạt động trải nghiệm, hướng nghiệp 2');
    }
    if (CLASSES_WITH_AVBN_DROPDOWN.has(cls)) {
      opts.push('Tiếng anh bản ngữ');
    }
    opts.forEach((opt, rIdx) => {
      sheet2Aoa[rIdx + 1][idx] = opt;
    });
    classOptCounts.push(opts.length);
  });

  const ws2 = XLSX.utils.aoa_to_sheet(sheet2Aoa);
  XLSX.utils.book_append_sheet(wb, ws2, 'DanhMucMon');

  const baseBuf = XLSX.write(wb, { type: 'array', bookType: 'xlsx' });

  // Inject real <dataValidations> into xl/worksheets/sheet1.xml via JSZip
  const zip = await JSZip.loadAsync(baseBuf);
  let sheet1Xml = await zip.file('xl/worksheets/sheet1.xml').async('string');

  const dvEntries = SAMPLE_K12_CLASSES.map((_, idx) => {
    const col1 = XLSX.utils.encode_col(idx + 3);
    const col2 = XLSX.utils.encode_col(idx);
    const lastOptRow = classOptCounts[idx] + 1;
    return `<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="${col1}2:${col1}56"><formula1>DanhMucMon!$${col2}$2:$${col2}$${lastOptRow}</formula1></dataValidation>`;
  });

  const dvBlock = `<dataValidations count="${dvEntries.length}">${dvEntries.join('')}</dataValidations>`;
  if (sheet1Xml.includes('</worksheet>')) {
    sheet1Xml = sheet1Xml.replace('</worksheet>', `${dvBlock}</worksheet>`);
  }
  zip.file('xl/worksheets/sheet1.xml', sheet1Xml);

  return await zip.generateAsync({ type: 'uint8array' });
}

/**
 * Generates an authentic School Timetable .xlsx (Uint8Array) with sheet "HS"
 * arranged 2 classes side-by-side just like THPT Đa Phước's file.
 */
export function createSampleSchoolWorkbookBuffer() {
  const orderedClasses = Object.keys(SAMPLE_HS_SCHEDULES);
  const aoa = [];

  for (let i = 0; i < orderedClasses.length; i += 2) {
    const leftName = orderedClasses[i];
    const rightName = orderedClasses[i + 1];
    const leftData = SAMPLE_HS_SCHEDULES[leftName];
    const rightData = rightName ? SAMPLE_HS_SCHEDULES[rightName] : null;

    const pushPairRow = (leftCells, rightCells = []) => {
      const row = new Array(20).fill('');
      leftCells.forEach((v, idx) => {
        row[idx] = v;
      });
      if (rightData) {
        rightCells.forEach((v, idx) => {
          row[11 + idx] = v;
        });
      }
      aoa.push(row);
    };

    pushPairRow(['Trường THPT Đa Phước'], ['Trường THPT Đa Phước']);
    pushPairRow(['TKB HK1 NH 2026 - 2027'], ['TKB HK1 NH 2026 - 2027']);
    pushPairRow(['(Từ 30/11/2026)'], ['(Từ 30/11/2026)']);
    pushPairRow([`  - Tên lớp    : ${leftName}`], rightData ? [`  - Tên lớp    : ${rightName}`] : []);
    pushPairRow(
      [`  - Chủ nhiệm        : ${leftData.homeroom}`],
      rightData ? [`  - Chủ nhiệm        : ${rightData.homeroom}`] : []
    );
    pushPairRow(['', '', '', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7'], ['', '', '', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7']);

    for (let p = 1; p <= 5; p++) {
      pushPairRow(
        ['', p === 1 ? 'SÁNG' : '', `S${p}`, ...(leftData.S[p] || [])],
        rightData ? ['', p === 1 ? 'SÁNG' : '', `S${p}`, ...(rightData.S[p] || [])] : []
      );
    }
    for (let p = 1; p <= 5; p++) {
      pushPairRow(
        ['', p === 1 ? 'CHIỀU' : '', `C${p}`, ...(leftData.C[p] || [])],
        rightData ? ['', p === 1 ? 'CHIỀU' : '', `C${p}`, ...(rightData.C[p] || [])] : []
      );
    }
    aoa.push([]);
  }

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  XLSX.utils.book_append_sheet(wb, ws, 'HS');
  return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }));
}
