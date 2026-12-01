import assert from 'node:assert/strict';
import { DOMParser, XMLSerializer } from '@xmldom/xmldom';
import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import { generateFilledK12Xlsx, parseK12Template } from '../src/utils/k12Template.js';
import { parseSchoolWorkbook } from '../src/utils/schoolParser.js';
import { buildScheduleMapping } from '../src/utils/scheduleConverter.js';
import {
  createSampleK12TemplateBuffer,
  createSampleSchoolWorkbookBuffer,
} from '../src/utils/sampleDataGenerator.js';
import {
  DEFAULT_IGNORED_SUBJECTS,
  TNHN_NORMAL,
  TNHN_SPECIAL_2,
  makeSlotKey,
} from '../src/utils/subjectMapper.js';

const xmlTools = { DOMParser, XMLSerializer };

async function runTests() {
  console.log('1. Generating sample K12 template and School HS workbook...');
  const k12Buf = await createSampleK12TemplateBuffer();
  const schoolBuf = createSampleSchoolWorkbookBuffer();

  console.log('2. Parsing K12 template (including <dataValidations> dropdowns)...');
  const k12 = await parseK12Template(k12Buf, xmlTools);
  assert.equal(k12.classCols.length, 15, 'Should detect 15 sample classes');
  assert.equal(k12.slots.length, 55, 'Should detect 55 weekly slots (Mon-Fri 10, Sat 5)');
  assert.ok(k12.dropdowns['10A1'].includes(TNHN_SPECIAL_2), '10A1 dropdown should include TNHN 2');
  assert.ok(!k12.dropdowns['12A6'].includes(TNHN_SPECIAL_2), '12A6 dropdown should NOT include TNHN 2');
  assert.ok(k12.dropdowns['11A7'].includes('Tiếng anh bản ngữ'), '11A7 dropdown includes Tiếng anh bản ngữ');

  console.log('3. Parsing School HS workbook...');
  const school = parseSchoolWorkbook(schoolBuf);
  assert.equal(school.selectedSheet, 'HS');
  assert.equal(school.detectedFormat, 'HS');
  assert.equal(Object.keys(school.classes).length, 15, 'Should parse all 15 classes from HS sheet');
  assert.equal(school.classes['10A1'].slots[makeSlotKey(2, 'S', 1)], 'TNHN');
  assert.equal(school.classes['10A1'].slots[makeSlotKey(6, 'C', 1)], 'KTPL');
  assert.equal(school.classes['10A1'].slots[makeSlotKey(5, 'C', 2)], 'QP-AN');

  console.log('4. Running schedule conversion & rule checks...');
  const result = buildScheduleMapping({
    k12Template: k12,
    schoolData: school,
    config: {
      ignoredSubjects: DEFAULT_IGNORED_SUBJECTS,
      customAliases: {},
      fallbackTnhn2: true,
    },
  });

  // TNHN rules
  assert.equal(result.gridValues['2-S-1::10A1'], TNHN_SPECIAL_2, '10A1 Mon S1 TNHN -> TNHN 2');
  assert.equal(result.gridValues['2-S-2::10A1'], TNHN_SPECIAL_2, '10A1 Mon S2 TNHN -> TNHN 2');
  assert.equal(result.gridValues['4-S-4::10A1'], TNHN_NORMAL, '10A1 Wed S4 TNHN -> TNHN normal');
  assert.equal(result.gridValues['4-C-3::10A2'], TNHN_NORMAL, '10A2 Wed C3 TNHN -> TNHN normal');

  // Fallback for classes without TNHN 2 in K12 dropdown (12A6, 12A4, 12A3, 12A13)
  assert.equal(result.gridValues['2-S-1::12A6'], TNHN_NORMAL, '12A6 Mon S1 falls back to TNHN normal');
  assert.equal(result.cells['2-S-1::12A6'].status, 'fallback');
  assert.equal(result.stats.fallbackCount, 8, '4 classes x 2 periods = 8 fallback cells');
  assert.equal(result.stats.unmatchedCount, 0, '0 unmatched cells');

  // Ignored subjects (KNS, MOS, STEM, AVBN, GD AI)
  assert.equal(result.gridValues['6-S-1::10A1'], '', 'AVBN skipped');
  assert.equal(result.gridValues['6-S-3::10A1'], '', 'STEM skipped');
  assert.equal(result.gridValues['6-S-4::10A1'], '', 'KNS skipped');
  assert.equal(result.gridValues['3-C-1::10A1'], '', 'GD AI skipped');
  assert.equal(result.gridValues['3-C-2::10A1'], '', 'MOS skipped');
  assert.equal(result.gridValues['6-S-1::11A7'], '', 'AVBN skipped even when dropdown has Tiếng anh bản ngữ');

  // Subject abbreviation mappings
  assert.equal(result.gridValues['6-C-1::10A1'], 'Giáo dục kinh tế và pháp luật', 'KTPL mapped');
  assert.equal(result.gridValues['5-S-3::10A1'], 'Giáo dục thể chất', 'GDTC mapped');
  assert.equal(result.gridValues['4-S-3::10A1'], 'Giáo dục địa phương', 'GDĐP mapped');
  assert.equal(result.gridValues['5-C-2::10A1'], 'GDQP-AN', 'QP-AN mapped');

  console.log('5. Generating filled .xlsx and verifying preservation of dropdowns & formatting...');
  const outputBytes = await generateFilledK12Xlsx({
    templateBuffer: k12.rawBuffer,
    sheetXmlPath: k12.sheetXmlPath,
    slots: k12.slots,
    classCols: k12.classCols,
    gridValues: result.gridValues,
    xmlTools,
  });

  // Verify output via SheetJS
  const outWb = XLSX.read(outputBytes, { type: 'array' });
  assert.deepEqual(outWb.SheetNames, ['ThoiKhoaBieu', 'DanhMucMon']);
  const outWs = outWb.Sheets['ThoiKhoaBieu'];
  assert.ok(outWs['!merges'] && outWs['!merges'].length > 0, 'Merged cells preserved');

  // Find column for 10A1 and check row 2 (Mon S1) and row 15 (Wed S4 -> row 2+13? let's compute)
  const col10A1 = k12.classCols.find((c) => c.normalizedName === '10A1').colLetter;
  assert.equal(outWs[`${col10A1}2`]?.v, TNHN_SPECIAL_2, 'Excel cell for 10A1 Mon S1 is TNHN 2');
  assert.equal(outWs[`${col10A1}3`]?.v, TNHN_SPECIAL_2, 'Excel cell for 10A1 Mon S2 is TNHN 2');

  // Verify dataValidations remain intact in ZIP XML
  const outZip = await JSZip.loadAsync(outputBytes);
  const outSheetXml = await outZip.file('xl/worksheets/sheet1.xml').async('string');
  assert.ok(outSheetXml.includes('dataValidation'), '<dataValidations> preserved in output .xlsx');
  assert.ok(outSheetXml.includes('DanhMucMon!'), 'Dropdown range references preserved');

  console.log('ALL TESTS PASSED!');
}

runTests().catch((err) => {
  console.error('TEST FAILED:', err);
  process.exit(1);
});
