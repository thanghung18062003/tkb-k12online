import assert from 'node:assert/strict';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import * as XLSX from 'xlsx';
import {
  analyzeLogbookData,
  extractAvailableDays,
  parseClassSummaryExcel,
  parseTeacherSummaryExcel,
} from '../src/utils/logbookAnalyzer.js';
import {
  DEFAULT_BIEN_BAN_TEACHERS,
  computeBienBanRows,
  exportBienBanXlsx,
  exportWrongScoreTeachersXlsx,
  parseBienBanTemplate,
} from '../src/utils/bienBanBuilder.js';
import { getK12BookmarkletHref, getK12CollectorCode } from '../src/utils/k12CollectorScript.js';
import { createSampleLogbookPayload } from '../src/utils/logbookSample.js';

const xmlTools = { DOMParser, XMLSerializer };

async function runLogbookTests() {
  console.log('1. Validating Bookmarklet & Console collector script syntax...');
  const scriptCode = getK12CollectorCode();
  new Function(scriptCode);

  const bmHref = getK12BookmarkletHref();
  assert.ok(bmHref.startsWith('javascript:'), 'Bookmarklet starts with javascript:');
  const decodedBm = decodeURIComponent(bmHref.slice('javascript:'.length));
  new Function(decodedBm);

  console.log('2. Testing analyzeLogbookData (signed vs unsigned-with-score & >40 anomaly)...');
  const sample = createSampleLogbookPayload();
  const res = analyzeLogbookData({
    logbookPayload: sample,
    maxScorePerPeriod: 40,
    autoCapOverMax: false,
    tieBreakBySignedCount: true,
  });

  // 12A6: 21*40 + 1*48 = 888 over 22 signed periods -> 40.36, 1 anomaly, 2 unsigned with score (+80)
  const c12a6 = res.classResults.find((c) => c.normalizedName === '12A6');
  assert.equal(c12a6.signedCount, 22);
  assert.equal(c12a6.validScoreSum, 888);
  assert.equal(c12a6.unsignedWithScoreCount, 2);
  assert.equal(c12a6.unsignedWithScoreSum, 80);
  assert.equal(c12a6.anomalyCount, 1);
  assert.equal(c12a6.k12Diff, 80, 'K12 summary 968 - 888 = +80 from 2 unsigned periods');

  // 12A7: 26*39 = 1014 valid, excluded 1 unsigned period with score 40!
  const c12a7 = res.classResults.find((c) => c.normalizedName === '12A7');
  assert.equal(c12a7.signedCount, 26);
  assert.equal(c12a7.validScoreSum, 1014);
  assert.equal(c12a7.avgScoreRounded, 39);
  assert.equal(c12a7.unsignedWithScoreCount, 1);

  // Ranking per grade: 10A1 (40.00) beats 10A5 (39.54)
  assert.equal(res.rankingsByGrade['10'][0].normalizedName, '10A1');
  assert.equal(res.rankingsByGrade['10'][0].rank, 1);
  assert.equal(res.rankingsByGrade['10'][1].normalizedName, '10A5');
  assert.equal(res.rankingsByGrade['10'][1].rank, 2);

  // Test manual override fixing 12A6's 48 -> 40
  const anomaly12a6 = res.allAnomalies.find((a) => a.normalizedName === '12A6');
  const resFixed = analyzeLogbookData({
    logbookPayload: sample,
    maxScorePerPeriod: 40,
    autoCapOverMax: false,
    scoreOverrides: { [anomaly12a6.entryId]: 40 },
  });
  const c12a6Fixed = resFixed.classResults.find((c) => c.normalizedName === '12A6');
  assert.equal(c12a6Fixed.validScoreSum, 880);
  assert.equal(c12a6Fixed.avgScoreRounded, 40);
  assert.equal(c12a6Fixed.anomalyCount, 0);

  // Auto-cap test
  const resAutoCap = analyzeLogbookData({
    logbookPayload: sample,
    maxScorePerPeriod: 40,
    autoCapOverMax: true,
  });
  assert.equal(
    resAutoCap.classResults.find((c) => c.normalizedName === '12A6').avgScoreRounded,
    40
  );

  console.log('3. Testing optional Class & Teacher summary Excel parsers...');
  const classWb = XLSX.utils.book_new();
  const classWs = XLSX.utils.aoa_to_sheet([
    ['THỐNG KÊ TÌNH HÌNH CỦA LỚP THEO TUẦN'],
    ['STT', 'Khối', 'Lớp', 'Tổng số tiết', 'Số tiết đã ký', 'Điểm xếp loại', 'Thông tin ký chốt tuần'],
    [1, 'Khối 12', '12A6', 29, 22, 968, 'GVCN đã ký'],
  ]);
  XLSX.utils.book_append_sheet(classWb, classWs, 'Sheet1');
  const classBuf = new Uint8Array(XLSX.write(classWb, { type: 'array', bookType: 'xlsx' }));
  const parsedClassMap = parseClassSummaryExcel(classBuf);
  assert.equal(parsedClassMap['12A6'].k12ReportedScore, 968);

  const teacherWb = XLSX.utils.book_new();
  const teacherWs = XLSX.utils.aoa_to_sheet([
    ['THỐNG KÊ TÌNH HÌNH CỦA GIÁO VIÊN THEO TUẦN'],
    ['STT', 'Giáo viên', 'Tài khoản', 'Tổng số tiết', 'Số tiết ký chính', 'Số tiết ký thay'],
    [1, 'Châu Huy', '7903764721', 16, 16, 0],
  ]);
  XLSX.utils.book_append_sheet(teacherWb, teacherWs, 'Sheet1');
  const teacherBuf = new Uint8Array(XLSX.write(teacherWb, { type: 'array', bookType: 'xlsx' }));
  const parsedTeachers = parseTeacherSummaryExcel(teacherBuf);
  assert.equal(parsedTeachers[0].teacher, 'Châu Huy');
  assert.equal(parsedTeachers[0].mainSigned, 16);

  console.log('4. Testing Bien Ban rows, multi-week .xlsx surgical update, and wrong-score Excel...');
  const bbPayload = {
    schoolYear: 'Năm học 2026-2027',
    semester: 'Học kì I',
    week: '12',
    weekLabel: 'Tuần 12',
    classes: [
      {
        className: '10A14',
        gvcnSigned: true,
        entries: [
          {
            dayLabel: 'Thứ hai (23/11/2026)',
            session: 'Sáng',
            period: 1,
            signed: true,
            subject: 'Toán',
            teacher: 'Nguyễn Thúy Ngọc',
            score: 40,
            comment: 'Tốt',
          },
        ],
      },
      {
        className: '10A5',
        gvcnSigned: false,
        entries: [
          {
            dayLabel: 'Thứ hai (23/11/2026)',
            session: 'Sáng',
            period: 1,
            signed: false,
            subject: 'TNHN',
            teacher: 'Lê Phú Hải',
            lesson: '',
            score: null,
            comment: '',
          },
          {
            dayLabel: 'Thứ hai (23/11/2026)',
            session: 'Sáng',
            period: 2,
            signed: false,
            subject: 'TNHN',
            teacher: 'Lê Phú Hải',
            lesson: '',
            score: null,
            comment: '',
          },
        ],
      },
      {
        className: '11A2',
        gvcnSigned: true,
        entries: [
          {
            dayLabel: 'Thứ tư (25/11/2026)',
            session: 'Sáng',
            period: 3,
            signed: false,
            subject: 'Toán',
            teacher: 'Nguyễn Thị Hà Thi',
            lesson: 'Bài 5',
            score: 40,
            comment: 'Khá',
          },
          {
            dayLabel: 'Thứ tư (25/11/2026)',
            session: 'Sáng',
            period: 4,
            signed: false,
            subject: 'Toán',
            teacher: 'Nguyễn Thị Hà Thi',
            lesson: 'Bài 5',
            score: 40,
            comment: 'Khá',
          },
        ],
      },
      {
        className: '11A3',
        gvcnSigned: true,
        entries: [
          {
            dayLabel: 'Thứ năm (26/11/2026)',
            session: 'Chiều',
            period: 2,
            signed: true,
            subject: 'Ngoại ngữ',
            teacher: 'Trương Thị Bich Liên', // NFD + missing accent test
            score: 40,
            comment: 'Tốt',
          },
        ],
      },
    ],
  };

  const bbRows = computeBienBanRows({
    teachers: DEFAULT_BIEN_BAN_TEACHERS,
    logbookPayload: bbPayload,
  });

  const hai = bbRows.find((r) => r.name === 'Lê Phú Hải');
  assert.equal(hai.gvcnText, '', 'Non-GVCN has blank GVCN column');
  assert.equal(hai.gvbmText, 'Chưa NX, ký tiết 1,2 sáng 23/11 10A5');

  const thi = bbRows.find((r) => r.name === 'Nguyễn Thị Hà Thi');
  assert.equal(thi.gvcnText, 'Chưa có dữ liệu', '12A15 not in payload');
  assert.equal(thi.gvbmText, 'Chưa ký tiết 3,4 sáng 25/11 11A2');

  const ngoc = bbRows.find((r) => r.name === 'Nguyễn Thúy Ngọc');
  assert.equal(ngoc.gvcnText, 'Đầy đủ', '10A14 has GVCN Đã ký -> Đầy đủ');
  assert.equal(ngoc.gvbmText, 'Đầy đủ');

  const tri = bbRows.find((r) => r.name === 'Phạm Cao Trí');
  assert.equal(tri.gvcnText, 'Chưa ký', '10A5 has gvcnSigned false -> Chưa ký');

  const lien = bbRows.find((r) => r.name === 'Trương Thị Bích Liên');
  assert.equal(lien.gvcnText, 'Đầy đủ');
  assert.equal(lien.gvbmText, 'Đầy đủ');

  // Export Week 12 -> Re-parse -> Surgically export Week 13 -> Verify Week 12 & 13 both preserved!
  const w12Bytes = await exportBienBanXlsx({
    weekNumber: '12',
    computedRows: bbRows,
    xmlTools,
  });
  const parsedTemplate = await parseBienBanTemplate(w12Bytes, xmlTools);
  assert.equal(parsedTemplate.teachers.length, 70);
  assert.ok(parsedTemplate.weekColumns['12']);
  assert.ok(parsedTemplate.weekColumns['13']);

  const bbRowsW13 = computeBienBanRows({
    teachers: parsedTemplate.teachers,
    logbookPayload: bbPayload,
  }).map((r) => (r.name === 'Lê Phú Hải' ? { ...r, gvbmText: 'Đầy đủ' } : r));
  const w13Bytes = await exportBienBanXlsx({
    templateData: parsedTemplate,
    weekNumber: '13',
    computedRows: bbRowsW13,
    xmlTools,
  });
  const verifyWb = XLSX.read(w13Bytes, { type: 'array' });
  const verifyRows = XLSX.utils.sheet_to_json(verifyWb.Sheets[verifyWb.SheetNames[0]], {
    header: 1,
    defval: '',
  });
  const haiRow = verifyRows.find((row) => String(row[1]).includes('Lê Phú Hải'));
  assert.equal(haiRow[3], 'Chưa NX, ký tiết 1,2 sáng 23/11 10A5', 'Week 12 GVBM preserved!');
  assert.equal(haiRow[5], 'Đầy đủ', 'Week 13 GVBM written!');

  // Wrong-score teachers Excel
  const wrongScoreBytes = exportWrongScoreTeachersXlsx({
    analysis: res,
    maxScorePerPeriod: 40,
  });
  const wrongWb = XLSX.read(wrongScoreBytes, { type: 'array' });
  assert.deepEqual(wrongWb.SheetNames, ['GV nhap sai diem', 'GV nhap diem chua ky']);
  const wrongSheet1 = XLSX.utils.sheet_to_json(wrongWb.Sheets['GV nhap sai diem'], {
    header: 1,
    defval: '',
  });
  assert.ok(wrongSheet1.some((row) => String(row[1]).includes('Trần Thị Diễm Hương')));

  console.log('5. Testing holiday exclusion (e.g. 24/11/2026)...');
  const holidayPayload = {
    week: '12',
    classes: [
      {
        className: '10A1',
        gvcnSigned: true,
        entries: [
          { dayLabel: 'Thứ hai (23/11/2026)', session: 'Sáng', period: 1, signed: true, subject: 'Toán', teacher: 'Châu Huy', score: 40, comment: 'Tốt' },
          { dayLabel: 'Thứ ba (24/11/2026)', session: 'Sáng', period: 1, signed: false, subject: 'Lý', teacher: 'La Diễm Kiều', score: null, comment: '' },
          { dayLabel: 'Thứ ba (24/11/2026)', session: 'Sáng', period: 2, signed: true, subject: 'Lý', teacher: 'La Diễm Kiều', score: 30, comment: 'Nhầm' },
        ],
      },
    ],
  };
  const availDays = extractAvailableDays(holidayPayload);
  assert.equal(availDays.length, 2);
  assert.equal(availDays[1].key, '24/11/2026');

  const resHoliday = analyzeLogbookData({
    logbookPayload: holidayPayload,
    excludedDates: ['24/11/2026'],
  });
  const c10a1H = resHoliday.classResults[0];
  assert.equal(c10a1H.totalPeriods, 1, 'Holiday 24/11 excluded from totalPeriods');
  assert.equal(c10a1H.signedCount, 1, 'Holiday 24/11 excluded from signedCount');
  assert.equal(c10a1H.validScoreSum, 40, 'Holiday 24/11 excluded from score sum');
  assert.equal(c10a1H.avgScoreRounded, 40);

  const bbHoliday = computeBienBanRows({
    teachers: DEFAULT_BIEN_BAN_TEACHERS,
    logbookPayload: holidayPayload,
    excludedDates: ['24/11/2026'],
  });
  assert.equal(bbHoliday.find((r) => r.name === 'La Diễm Kiều').gvbmText, 'Đầy đủ', 'Unsigned period on 24/11 ignored when 24/11 is holiday');

  console.log('ALL LOGBOOK TESTS PASSED!');
}

runLogbookTests().catch((err) => {
  console.error('LOGBOOK TEST FAILED:', err);
  process.exit(1);
});
