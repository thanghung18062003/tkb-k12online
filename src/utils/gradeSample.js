import JSZip from 'jszip';
import * as XLSX from 'xlsx';

/**
 * Creates a realistic sample pair of (K12 template .zip + SMAS workbook .zip)
 * demonstrating inverted student name sorting, numeric + Đ/CĐ subjects, and duplicate-name handling.
 */
export async function createSampleGradeDatasets() {
  const class10A1SmasOrder = [
    { code: '79000807-00-18531', name: 'Nguyễn Ngọc Quỳnh Anh', toan: [8, 9, '', '', 10], gdtc: ['Đ', 'Đ', 'Đ'] },
    { code: '79000807-00-18532', name: 'Trịnh Lê Vân Anh', toan: [8, 7, '', '', 9], gdtc: ['Đ', 'Đ', 'Đ'] },
    { code: '79000807-00-18533', name: 'Lê Huỳnh Gia Bảo', toan: [8, 9, '', '', 10], gdtc: ['Đ', 'Đ', 'Đ'] },
    { code: '79000807-00-18534', name: 'Nguyễn Tuấn Dũng', toan: [8, 7, '', '', 9], gdtc: ['Đ', 'Đ', 'Đ'] },
    { code: '79000807-00-18535', name: 'Đàm Tấn Đạt', toan: [8, 9, '', '', 9.8], gdtc: ['Đ', 'Đ', 'Đ'] },
    { code: '79000807-00-18536', name: 'Phạm Gia Hân', toan: [8, 9, '', '', 9.5], gdtc: ['Đ', 'Đ', 'Đ'] },
    { code: '79000807-00-18537', name: 'Bùi Quang Khải', toan: [9, 8.5, '', '', 9.2], gdtc: ['Đ', 'Đ', 'Đ'] },
    { code: '79000807-00-18538', name: 'Cao Thiên Phong', toan: [7.5, 8, '', '', 8.5], gdtc: ['Đ', 'Đ', 'Đ'] },
  ];

  const class10A7SmasOrder = [
    { code: '79000807-00-18831', name: 'Trần Minh An', toan: [8.5, 9, '', '', 9], gdtc: ['Đ', 'Đ', 'Đ'] },
    { code: '79000807-00-18837', name: 'Lê Ngọc Anh Thư', toan: [9, 9.5, '', '', 9.5], gdtc: ['Đ', 'Đ', 'Đ'] },
    { code: '79000807-00-18838', name: 'Lê Ngọc Anh Thư', toan: [7, 7.5, '', '', 7.8], gdtc: ['Đ', 'Đ', 'Đ'] },
    { code: '79000807-00-18839', name: 'Đặng Kim Thành', toan: [8, 8, '', '', 8.5], gdtc: ['Đ', 'Đ', 'Đ'] },
  ];

  // Build SMAS Toán & GDTC workbooks
  const buildSmasSheet = (className, subjectName, students, isNumeric) => {
    const aoa = Array.from({ length: 13 }, () => Array(12).fill(''));
    aoa[0][3] = className;
    aoa[0][11] = subjectName;
    aoa[3][0] = 'Trường THPT Đa Phước';
    aoa[5][0] = `BẢNG KẾT QUẢ ĐÁNH GIÁ MÔN ${subjectName.toUpperCase()} - LỚP ${className}`;
    aoa[10][4] = JSON.stringify({ PointCode: 'TX1' });
    aoa[10][5] = JSON.stringify({ PointCode: 'TX2' });
    if (isNumeric) {
      aoa[10][6] = JSON.stringify({ PointCode: 'TX3' });
      aoa[10][7] = JSON.stringify({ PointCode: 'TX4' });
      aoa[10][8] = JSON.stringify({ PointCode: 'DDGgk' });
      aoa[10][9] = JSON.stringify({ PointCode: 'DDGck' });
      aoa[10][10] = JSON.stringify({ PointCode: 'TBM_HKI' });
      aoa[10][11] = JSON.stringify({ PointCode: 'NhanXet_HKI' });
      aoa[11] = ['STT', 'StudentId', 'Mã học sinh', 'Họ và tên', 'ĐĐG TX', '', '', '', 'ĐĐG GK', 'ĐĐG CK', 'TBM HKI', 'Nhận xét HKI'];
      aoa[12] = ['', '', '', '', '1', '2', '3', '4', '', '', '', ''];
    } else {
      aoa[10][6] = JSON.stringify({ PointCode: 'DDGgk' });
      aoa[10][7] = JSON.stringify({ PointCode: 'DDGck' });
      aoa[10][8] = JSON.stringify({ PointCode: 'TBM_HKI' });
      aoa[10][9] = JSON.stringify({ PointCode: 'NhanXet_HKI' });
      aoa[11] = ['STT', 'StudentId', 'Mã học sinh', 'Họ và tên', 'ĐĐG TX', '', 'ĐĐG GK', 'ĐĐG CK', 'TBM HKI', 'Nhận xét HKI'];
      aoa[12] = ['', '', '', '', '1', '2', '', '', '', ''];
    }

    students.forEach((st, idx) => {
      if (isNumeric) {
        aoa.push([idx + 1, `uuid-${st.code}`, st.code, st.name, ...st.toan, '', '', '']);
      } else {
        aoa.push([idx + 1, `uuid-${st.code}`, st.code, st.name, st.gdtc[0], st.gdtc[1], st.gdtc[2], '', '', '']);
      }
    });
    return XLSX.utils.aoa_to_sheet(aoa);
  };

  const wbToan = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wbToan, buildSmasSheet('10A1', 'Toán', class10A1SmasOrder, true), 'Toán 10A1');
  XLSX.utils.book_append_sheet(wbToan, buildSmasSheet('10A7', 'Toán', class10A7SmasOrder, true), 'Toán 10A7');

  const wbGdtc = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wbGdtc, buildSmasSheet('10A1', 'Giáo dục thể chất', class10A1SmasOrder, false), 'Giáo dục thể chất 10A1');
  XLSX.utils.book_append_sheet(wbGdtc, buildSmasSheet('10A7', 'Giáo dục thể chất', class10A7SmasOrder, false), 'Giáo dục thể chất 10A7');

  const smasZip = new JSZip();
  smasZip.file('SDGHS_Toán_2026-2027.xlsx', XLSX.write(wbToan, { type: 'array', bookType: 'xlsx' }));
  smasZip.file('SDGHS_Giáo dục thể chất_2026-2027.xlsx', XLSX.write(wbGdtc, { type: 'array', bookType: 'xlsx' }));
  const smasZipBytes = await smasZip.generateAsync({ type: 'uint8array' });

  // Build K12 templates (sorted alphabetically by FULL NAME — inverted compared to SMAS!)
  const buildK12WorkbookBytes = (students, classCode, subjectCode) => {
    const sorted = [...students].sort((a, b) => a.name.localeCompare(b.name, 'vi'));
    const aoa = [
      ['STT', 'Mã HCM', 'Mã học sinh', 'Họ và tên', 'TX1', 'TX2', 'TX3', 'TX4', 'GK', 'CK', 'TB kỳ', 'Nhận xét', 'Mã lớp (không sửa)', 'Mã môn (không sửa)'],
      ...sorted.map((st, idx) => [
        idx + 1,
        `HSSSO${st.code.replace(/\D/g, '')}`,
        `hs_${idx + 1}`,
        st.name,
        '', '', '', '', '', '', '', '',
        classCode,
        subjectCode,
      ]),
    ];
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), 'BangDiem');
    return new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx' }));
  };

  const k12Zip = new JSZip();
  const manifest = [];
  const items = [
    { filePath: '10A1/10A1__Toán.xlsx', className: '10A1', subjectName: 'Toán', students: class10A1SmasOrder, classCode: '88163_osclass_2026_79000807', subjectCode: '14' },
    { filePath: '10A1/10A1__Giáo dục thể chất.xlsx', className: '10A1', subjectName: 'Giáo dục thể chất', students: class10A1SmasOrder, classCode: '88163_osclass_2026_79000807', subjectCode: '21' },
    { filePath: '10A7/10A7__Toán.xlsx', className: '10A7', subjectName: 'Toán', students: class10A7SmasOrder, classCode: '88169_osclass_2026_79000807', subjectCode: '14' },
    { filePath: '10A7/10A7__Giáo dục thể chất.xlsx', className: '10A7', subjectName: 'Giáo dục thể chất', students: class10A7SmasOrder, classCode: '88169_osclass_2026_79000807', subjectCode: '21' },
  ];

  for (const it of items) {
    const bytes = buildK12WorkbookBytes(it.students, it.classCode, it.subjectCode);
    k12Zip.file(it.filePath, bytes);
    manifest.push({ filePath: it.filePath, className: it.className, subjectName: it.subjectName });
  }
  k12Zip.file('manifest.json', JSON.stringify({ source: 'sample', files: manifest }, null, 2));
  const k12ZipBytes = await k12Zip.generateAsync({ type: 'uint8array' });

  return { k12ZipBytes, smasZipBytes };
}
