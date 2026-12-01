import assert from 'node:assert/strict';
import * as XLSX from 'xlsx';
import {
  analyzeLogbookData,
  parseClassSummaryExcel,
  parseTeacherSummaryExcel,
} from '../src/utils/logbookAnalyzer.js';
import { getK12BookmarkletHref, getK12CollectorCode } from '../src/utils/k12CollectorScript.js';
import { createSampleLogbookPayload } from '../src/utils/logbookSample.js';

function runLogbookTests() {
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

  console.log('ALL LOGBOOK TESTS PASSED!');
}

runLogbookTests();
