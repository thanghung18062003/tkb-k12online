import assert from 'node:assert/strict';
import fs from 'node:fs';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import * as XLSX from 'xlsx';
import {
  exportAllFilledK12Zip,
  exportFilledK12Xlsx,
  matchK12WithSmas,
  normalizeSubjectKey,
  parseK12GradeFiles,
  parseSmasWorkbooks,
} from '../src/utils/gradeImporter.js';
import { createSampleGradeDatasets } from '../src/utils/gradeSample.js';
import {
  getK12GradeBookmarkletHref,
  getK12GradeCollectorCode,
} from '../src/utils/k12GradeCollectorScript.js';

const xmlTools = { DOMParser, XMLSerializer };

async function runGradeImporterTests() {
  console.log('1. Validating K12 Grade Collector script & Bookmarklet syntax...');
  const code = getK12GradeCollectorCode();
  new Function(code);

  const bmHref = getK12GradeBookmarkletHref();
  assert.ok(bmHref.startsWith('javascript:'), 'Bookmarklet must start with javascript:');
  const decodedBm = decodeURIComponent(bmHref.slice('javascript:'.length));
  new Function(decodedBm);

  console.log('2. Testing subject normalization aliases (SMAS <-> K12)...');
  assert.equal(normalizeSubjectKey('Ngoại ngữ 1'), normalizeSubjectKey('Tiếng Anh'));
  assert.equal(normalizeSubjectKey('Giáo dục KT & PL'), normalizeSubjectKey('Giáo dục kinh tế và pháp luật'));
  assert.equal(normalizeSubjectKey('Vật lí'), normalizeSubjectKey('Vật lý'));
  assert.equal(normalizeSubjectKey('Địa lí'), normalizeSubjectKey('Địa lý'));
  assert.equal(normalizeSubjectKey('Giáo dục thể chất'), normalizeSubjectKey('GDTC'));

  console.log('3. Testing sample dataset (inverted order + Đ/CĐ + duplicate name in 10A7)...');
  const { k12ZipBytes, smasZipBytes } = await createSampleGradeDatasets();
  const [k12Templates, smasData] = await Promise.all([
    parseK12GradeFiles([{ name: 'K12_Sample.zip', buffer: k12ZipBytes }], xmlTools),
    parseSmasWorkbooks([{ name: 'SMAS_Sample.zip', buffer: smasZipBytes }]),
  ]);

  assert.equal(k12Templates.length, 4);
  assert.equal(smasData.sheets.length, 4);

  const merged = matchK12WithSmas({ k12Templates, smasData });
  assert.equal(merged.stats.matchedFiles, 4);
  assert.equal(merged.stats.matchedStudents, 24); // (8 + 4) * 2 subjects

  // Verify 10A1 Toán filled Bùi Quang Khải accurately even though K12 order != SMAS order
  const toan10A1 = merged.files.find(
    (f) => f.resolvedClass === '10A1' && f.resolvedSubjectKey === 'TOAN'
  );
  assert.ok(toan10A1, 'Should match Toán 10A1');
  const khai = toan10A1.matchedRows.find((r) => r.fullName === 'Bùi Quang Khải');
  assert.equal(khai.finalGrades.TX1, 9);
  assert.equal(khai.finalGrades.TX2, 8.5);
  assert.equal(khai.finalGrades.GK, 9.2);

  // Verify GDTC 10A1 keeps "Đ"
  const gdtc10A1 = merged.files.find(
    (f) => f.resolvedClass === '10A1' && f.resolvedSubjectKey === 'GDTC'
  );
  const khaiGdtc = gdtc10A1.matchedRows.find((r) => r.fullName === 'Bùi Quang Khải');
  assert.equal(khaiGdtc.finalGrades.TX1, 'Đ');
  assert.equal(khaiGdtc.finalGrades.GK, 'Đ');

  // Verify 10A7 duplicate name warning triggered for Lê Ngọc Anh Thư
  const toan10A7 = merged.files.find(
    (f) => f.resolvedClass === '10A7' && f.resolvedSubjectKey === 'TOAN'
  );
  const dupWarnings = toan10A7.warnings.filter((w) => w.type === 'duplicate');
  assert.equal(dupWarnings.length, 2);

  console.log('4. Testing lossless .xlsx export and round-trip verification...');
  const xlsxBytes = await exportFilledK12Xlsx(toan10A1, xmlTools);
  const readBackWb = XLSX.read(xlsxBytes, { type: 'array' });
  const readBackRows = XLSX.utils.sheet_to_json(readBackWb.Sheets[readBackWb.SheetNames[0]], {
    header: 1,
    defval: '',
  });
  const khaiRow = readBackRows.find((r) => r[3] === 'Bùi Quang Khải');
  assert.ok(khaiRow, 'Exported xlsx must preserve student row');
  assert.equal(khaiRow[4], 9);
  assert.equal(khaiRow[5], 8.5);
  assert.equal(khaiRow[8], 9.2);
  assert.equal(khaiRow[12], '88163_osclass_2026_79000807');
  assert.equal(String(khaiRow[13]), '14');

  const allZipBytes = await exportAllFilledK12Zip(merged.files, xmlTools);
  assert.ok(allZipBytes.length > 1000, 'Batch ZIP export should be non-empty');

  console.log('5. Testing CSV K12 template parsing (50 students of 10A1) + class auto-inference...');
  const sampleCsv = [
    'STT,Mã HCM,Mã học sinh,Họ và tên,TX1,TX2,TX3,TX4,GK,CK,TB kỳ,Nhận xét,Mã lớp (không sửa),Mã môn (không sửa)',
    '1,HSSSO2685492685,khaibq346,Bùi Quang Khải,,,,,,,,,88163_osclass_2026_79000807,14',
    '2,HSSSO2484844392,phongct578,Cao Thiên Phong,,,,,,,,,88163_osclass_2026_79000807,14',
    '3,HSSSO21248964769,lehnp17,Huỳnh Nguyễn Pha Lê,,,,,,,,,88163_osclass_2026_79000807,14',
    '4,HSSSO21301678618,anhnnq2759,Nguyễn Ngọc Quỳnh Anh,,,,,,,,,88163_osclass_2026_79000807,14',
    '5,HSSSO21456898959,anhtlv124,Trịnh Lê Vân Anh,,,,,,,,,88163_osclass_2026_79000807,14',
  ].join('\n');

  const csvTemplates = await parseK12GradeFiles(
    [{ name: 'BangDiem_Mau.csv', buffer: new TextEncoder().encode(sampleCsv) }],
    xmlTools
  );
  assert.equal(csvTemplates.length, 1);
  assert.equal(csvTemplates[0].isXlsxZip, false);

  const csvMerged = matchK12WithSmas({
    k12Templates: csvTemplates,
    smasData,
    subjectOverrides: { 'SC:14': 'Toán' },
  });
  assert.equal(csvMerged.files[0].resolvedClass, '10A1', 'Should infer class 10A1 from student roster');
  assert.equal(csvMerged.files[0].matchedStudentsCount, 4); // 4 of those 5 are in our 8-student 10A1 sample
  const csvXlsx = await exportFilledK12Xlsx(csvMerged.files[0], xmlTools);
  const csvReadBack = XLSX.read(csvXlsx, { type: 'array' });
  const csvRows = XLSX.utils.sheet_to_json(csvReadBack.Sheets[csvReadBack.SheetNames[0]], { header: 1, defval: '' });
  const anhRow = csvRows.find((r) => r[3] === 'Nguyễn Ngọc Quỳnh Anh');
  assert.equal(anhRow[4], 8);
  assert.equal(anhRow[8], 10);
  assert.equal(anhRow[12], '88163_osclass_2026_79000807');

  // Optional check on real uploaded SMAS zip if present
  const realZipPath = 'C:/Users/THANG HUNG/.gemini/antigravity/brain/015b371d-1d05-4c0c-9c3e-17423f620aaf/.user_uploaded/media_1796353663329_9a670ed1.zip';
  if (fs.existsSync(realZipPath)) {
    console.log('6. Verifying full real SMAS zip parsing (all 12 subjects)...');
    const realBuf = new Uint8Array(fs.readFileSync(realZipPath));
    const realSmas = await parseSmasWorkbooks([{ name: 'real_smas.zip', buffer: realBuf }]);
    assert.equal(realSmas.subjects.length, 12);
    assert.ok(realSmas.sheets.length > 300);
    console.log(`   Parsed ${realSmas.subjects.length} subjects and ${realSmas.sheets.length} sheets from real SMAS zip.`);
  }

  console.log('ALL GRADE IMPORTER TESTS PASSED!');
}

runGradeImporterTests().catch((err) => {
  console.error(err);
  process.exit(1);
});
