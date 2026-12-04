import React, { useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  Award,
  Calendar,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Download,
  FileSpreadsheet,
  Filter,
  FlaskConical,
  Info,
  RotateCcw,
  Settings2,
  Table2,
  Upload,
} from 'lucide-react';
import LogbookRankingView from './components/LogbookRankingView.jsx';
import GradeImporterView from './components/GradeImporterView.jsx';
import { generateFilledK12Xlsx, parseK12Template } from './utils/k12Template.js';
import { parseSchoolSheetFromWorkbook, parseSchoolWorkbook } from './utils/schoolParser.js';
import { buildScheduleMapping } from './utils/scheduleConverter.js';
import {
  DAY_LABELS,
  DEFAULT_IGNORED_SUBJECTS,
  DEFAULT_SUBJECT_ALIASES,
  SESSION_LABELS,
  makeSlotKey,
} from './utils/subjectMapper.js';
import {
  createSampleK12TemplateBuffer,
  createSampleSchoolWorkbookBuffer,
} from './utils/sampleDataGenerator.js';

function triggerBrowserDownload(bytes, filename) {
  const blob = new Blob([bytes], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

export default function App() {
  const [appMode, setAppMode] = useState('tkb'); // 'tkb' | 'logbook'
  const [k12FileMeta, setK12FileMeta] = useState(null);
  const [k12Data, setK12Data] = useState(null);
  const [schoolFileMeta, setSchoolFileMeta] = useState(null);
  const [schoolData, setSchoolData] = useState(null);

  const [errorMsg, setErrorMsg] = useState('');
  const [isExporting, setIsExporting] = useState(false);
  const [isLoadingSample, setIsLoadingSample] = useState(false);
  const [draggingZone, setDraggingZone] = useState(null);

  // Rules & mapping config
  const [showRules, setShowRules] = useState(false);
  const [ignoredSubjects, setIgnoredSubjects] = useState(DEFAULT_IGNORED_SUBJECTS);
  const [newIgnoredInput, setNewIgnoredInput] = useState('');
  const [fallbackTnhn2, setFallbackTnhn2] = useState(true);
  const [customAliases, setCustomAliases] = useState({});
  const [aliasKeyInput, setAliasKeyInput] = useState('');
  const [aliasValInput, setAliasValInput] = useState('');

  // Preview state
  const [activeTab, setActiveTab] = useState('matrix'); // 'matrix' | 'class' | 'warnings'
  const [gradeFilter, setGradeFilter] = useState('ALL');
  const [classSearch, setClassSearch] = useState('');
  const [showSkippedTags, setShowSkippedTags] = useState(true);
  const [selectedClassNorm, setSelectedClassNorm] = useState('');
  const [manualOverrides, setManualOverrides] = useState({});
  const [editingCell, setEditingCell] = useState(null); // { cellKey, className, dayLabel, sessionLabel, period, value, rawSubject, allowedOptions }

  const k12InputRef = useRef(null);
  const schoolInputRef = useRef(null);

  const config = useMemo(
    () => ({
      ignoredSubjects,
      customAliases,
      fallbackTnhn2,
    }),
    [ignoredSubjects, customAliases, fallbackTnhn2]
  );

  const mappingResult = useMemo(() => {
    if (!k12Data || !schoolData) return null;
    return buildScheduleMapping({
      k12Template: k12Data,
      schoolData,
      config,
      manualOverrides,
    });
  }, [k12Data, schoolData, config, manualOverrides]);

  const activeClassNorm = useMemo(() => {
    if (!k12Data || k12Data.classCols.length === 0) return '';
    if (selectedClassNorm && k12Data.classCols.some((c) => c.normalizedName === selectedClassNorm)) {
      return selectedClassNorm;
    }
    return k12Data.classCols[0].normalizedName;
  }, [k12Data, selectedClassNorm]);

  const filteredClassCols = useMemo(() => {
    if (!k12Data) return [];
    return k12Data.classCols.filter((col) => {
      if (gradeFilter !== 'ALL' && !col.normalizedName.startsWith(gradeFilter)) {
        return false;
      }
      if (classSearch.trim()) {
        return col.normalizedName.includes(classSearch.trim().toUpperCase());
      }
      return true;
    });
  }, [k12Data, gradeFilter, classSearch]);

  const handleK12File = async (file) => {
    if (!file) return;
    setErrorMsg('');
    try {
      const buf = new Uint8Array(await file.arrayBuffer());
      const parsed = await parseK12Template(buf);
      setK12Data(parsed);
      setK12FileMeta({ name: file.name, size: file.size });
      setManualOverrides({});
      if (parsed.classCols.length > 0) {
        setSelectedClassNorm(parsed.classCols[0].normalizedName);
      }
    } catch (err) {
      setErrorMsg(`Lỗi đọc file mẫu K12 (${file.name}): ${err.message}`);
    }
  };

  const handleSchoolFile = async (file) => {
    if (!file) return;
    setErrorMsg('');
    try {
      const buf = new Uint8Array(await file.arrayBuffer());
      const parsed = parseSchoolWorkbook(buf);
      if (Object.keys(parsed.classes).length === 0) {
        setErrorMsg(
          `Đã đọc file "${file.name}" nhưng chưa tìm thấy dữ liệu lớp học ở sheet "${parsed.selectedSheet}". Hãy chọn đúng sheet "HS" trong danh sách sheet.`
        );
      }
      setSchoolData(parsed);
      setSchoolFileMeta({ name: file.name, size: file.size });
      setManualOverrides({});
    } catch (err) {
      setErrorMsg(`Lỗi đọc file TKB trường (${file.name}): ${err.message}`);
    }
  };

  const handleSheetChange = (sheetName) => {
    if (!schoolData?.workbook) return;
    setErrorMsg('');
    const parsed = parseSchoolSheetFromWorkbook(schoolData.workbook, sheetName);
    if (Object.keys(parsed.classes).length === 0) {
      setErrorMsg(`Sheet "${sheetName}" không có cấu trúc thời khóa biểu hợp lệ (cần sheet "HS").`);
    }
    setSchoolData(parsed);
    setManualOverrides({});
  };

  const handleLoadSample = async () => {
    setErrorMsg('');
    setIsLoadingSample(true);
    try {
      const [k12Buf, schoolBuf] = await Promise.all([
        createSampleK12TemplateBuffer(),
        Promise.resolve(createSampleSchoolWorkbookBuffer()),
      ]);
      const parsedK12 = await parseK12Template(k12Buf);
      const parsedSchool = parseSchoolWorkbook(schoolBuf, 'HS');
      setK12Data(parsedK12);
      setK12FileMeta({ name: 'Mau_Import_K12_THPT_DaPhuoc.xlsx (Dữ liệu mẫu)', size: k12Buf.length });
      setSchoolData(parsedSchool);
      setSchoolFileMeta({ name: 'TKB_THPT_DaPhuoc_30_11_2026.xlsx (Dữ liệu mẫu)', size: schoolBuf.length });
      setManualOverrides({});
      setSelectedClassNorm(parsedK12.classCols[0]?.normalizedName || '');
    } catch (err) {
      setErrorMsg(`Không thể tạo dữ liệu mẫu: ${err.message}`);
    } finally {
      setIsLoadingSample(false);
    }
  };

  const handleDownload = async () => {
    if (!k12Data || !mappingResult) return;
    setIsExporting(true);
    setErrorMsg('');
    try {
      const filledBytes = await generateFilledK12Xlsx({
        templateBuffer: k12Data.rawBuffer,
        sheetXmlPath: k12Data.sheetXmlPath,
        slots: k12Data.slots,
        classCols: k12Data.classCols,
        gridValues: mappingResult.gridValues,
      });
      const today = new Date().toISOString().slice(0, 10);
      triggerBrowserDownload(filledBytes, `K12_TKB_DaNhap_${today}.xlsx`);
    } catch (err) {
      setErrorMsg(`Lỗi khi xuất file Excel: ${err.message}`);
    } finally {
      setIsExporting(false);
    }
  };

  const addIgnoredTag = () => {
    const val = newIgnoredInput.trim();
    if (!val) return;
    if (!ignoredSubjects.some((x) => x.toUpperCase() === val.toUpperCase())) {
      setIgnoredSubjects([...ignoredSubjects, val]);
    }
    setNewIgnoredInput('');
  };

  const addCustomAlias = () => {
    const k = aliasKeyInput.trim();
    const v = aliasValInput.trim();
    if (!k || !v) return;
    setCustomAliases({ ...customAliases, [k.toUpperCase()]: v });
    setAliasKeyInput('');
    setAliasValInput('');
  };

  const dropdownCount = k12Data ? Object.keys(k12Data.dropdowns).length : 0;

  const classWarningMap = useMemo(() => {
    const map = {};
    if (!mappingResult) return map;
    for (const w of mappingResult.warnings) {
      map[w.normalizedClass] = (map[w.normalizedClass] || 0) + 1;
    }
    return map;
  }, [mappingResult]);

  return (
    <div className="app-container">
      {/* Header */}
      <header className="app-header">
        <div className="header-brand">
          <div className="header-logo-wrap">
            <img
              src="./logo-da-phuoc.jpg"
              alt="Logo Trường THPT Đa Phước"
              className="header-logo-img"
            />
          </div>
          <div>
            <h1>Bộ Công Cụ Hỗ Trợ K12Online · Trường THPT Đa Phước</h1>
            <p>
              Nhập Thời khóa biểu · Xếp hạng Sổ đầu bài · Nhập điểm hàng loạt từ SMAS sang K12Online
            </p>
          </div>
        </div>
        {appMode === 'tkb' && (
          <div className="header-actions">
            <button
              type="button"
              className="btn btn-ghost-light"
              onClick={handleLoadSample}
              disabled={isLoadingSample}
            >
              <FlaskConical size={16} />
              {isLoadingSample ? 'Đang tạo mẫu...' : 'Chạy thử dữ liệu mẫu THPT Đa Phước'}
            </button>
            {(k12Data || schoolData) && (
              <button
                type="button"
                className="btn btn-ghost-light"
                onClick={() => {
                  setK12Data(null);
                  setK12FileMeta(null);
                  setSchoolData(null);
                  setSchoolFileMeta(null);
                  setManualOverrides({});
                  setErrorMsg('');
                }}
              >
                <RotateCcw size={16} />
                Làm lại
              </button>
            )}
          </div>
        )}
      </header>

      {/* Main Feature Switcher */}
      <nav className="mode-switcher">
        <button
          type="button"
          className={`mode-btn ${appMode === 'tkb' ? 'active' : ''}`}
          onClick={() => setAppMode('tkb')}
        >
          <Calendar size={18} />
          1. Nhập Thời Khóa Biểu K12
        </button>
        <button
          type="button"
          className={`mode-btn ${appMode === 'logbook' ? 'active' : ''}`}
          onClick={() => setAppMode('logbook')}
        >
          <Award size={18} />
          2. Tính điểm &amp; Xếp hạng Sổ đầu bài (Khối 10/11/12)
        </button>
        <button
          type="button"
          className={`mode-btn ${appMode === 'grades' ? 'active' : ''}`}
          onClick={() => setAppMode('grades')}
        >
          <FileSpreadsheet size={18} />
          3. Nhập điểm K12Online (Từ SMAS)
        </button>
      </nav>

      {appMode === 'logbook' ? (
        <LogbookRankingView />
      ) : appMode === 'grades' ? (
        <GradeImporterView />
      ) : (
        <>

          {errorMsg && (
            <div className="alert-banner alert-error">
              <AlertTriangle size={18} style={{ flexShrink: 0, marginTop: 2 }} />
              <div>{errorMsg}</div>
            </div>
          )}

          {/* Upload Cards */}
          <div className="upload-grid">
            {/* Card 1: K12 Template */}
            <section className="card upload-card">
              <div className="upload-card-head">
                <div>
                  <span className="step-badge">Bước 1 · File đích K12Online</span>
                  <h2>File mẫu Import K12 (.xlsx)</h2>
                  <p className="subtitle">
                    Tải từ mục <b>Nhập excel → Chọn tất cả lớp → Tải file mẫu</b> trên trang K12Online
                  </p>
                </div>
                {k12Data && <CheckCircle2 size={22} color="#16a34a" />}
              </div>

              <input
                ref={k12InputRef}
                type="file"
                accept=".xlsx,.xls"
                style={{ display: 'none' }}
                onChange={(e) => {
                  handleK12File(e.target.files?.[0]);
                  e.target.value = '';
                }}
              />

              <div
                className={`dropzone ${k12Data ? 'loaded' : ''} ${draggingZone === 'k12' ? 'dragging' : ''}`}
                onClick={() => k12InputRef.current?.click()}
                onDragOver={(e) => {
                  e.preventDefault();
                  setDraggingZone('k12');
                }}
                onDragLeave={() => setDraggingZone(null)}
                onDrop={(e) => {
                  e.preventDefault();
                  setDraggingZone(null);
                  handleK12File(e.dataTransfer.files?.[0]);
                }}
              >
                <div className="dropzone-main">
                  <Upload size={18} />
                  <span>{k12FileMeta ? k12FileMeta.name : 'Chọn hoặc kéo thả file mẫu K12 (.xlsx) vào đây'}</span>
                </div>
                <div className="dropzone-hint">
                  {k12FileMeta ? 'Nhấp để thay file khác' : 'File gốc sẽ được giữ nguyên định dạng & danh sách hộp thả'}
                </div>
              </div>

              {k12Data && (
                <div className="file-meta">
                  <span className="meta-pill ok">{k12Data.classCols.length} lớp trong mẫu</span>
                  <span className="meta-pill">{k12Data.slots.length} tiết/tuần</span>
                  <span className="meta-pill">
                    {dropdownCount > 0
                      ? `Đã đọc hộp thả: ${dropdownCount}/${k12Data.classCols.length} lớp`
                      : 'Không có dataValidation hộp thả'}
                  </span>
                </div>
              )}
            </section>

            {/* Card 2: School Timetable */}
            <section className="card upload-card">
              <div className="upload-card-head">
                <div>
                  <span className="step-badge">Bước 2 · File nguồn của trường</span>
                  <h2>File Thời khóa biểu trường (.xlsx / .xls)</h2>
                  <p className="subtitle">
                    Phần mềm tự động tìm và đọc dữ liệu tại sheet <b>&quot;HS&quot;</b> cho tất cả các lớp
                  </p>
                </div>
                {schoolData && Object.keys(schoolData.classes).length > 0 && <CheckCircle2 size={22} color="#16a34a" />}
              </div>

              <input
                ref={schoolInputRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                style={{ display: 'none' }}
                onChange={(e) => {
                  handleSchoolFile(e.target.files?.[0]);
                  e.target.value = '';
                }}
              />

              <div
                className={`dropzone ${schoolData && Object.keys(schoolData.classes).length > 0 ? 'loaded' : ''
                  } ${draggingZone === 'school' ? 'dragging' : ''}`}
                onClick={() => schoolInputRef.current?.click()}
                onDragOver={(e) => {
                  e.preventDefault();
                  setDraggingZone('school');
                }}
                onDragLeave={() => setDraggingZone(null)}
                onDrop={(e) => {
                  e.preventDefault();
                  setDraggingZone(null);
                  handleSchoolFile(e.dataTransfer.files?.[0]);
                }}
              >
                <div className="dropzone-main">
                  <FileSpreadsheet size={18} />
                  <span>{schoolFileMeta ? schoolFileMeta.name : 'Chọn hoặc kéo thả file TKB của trường vào đây'}</span>
                </div>
                <div className="dropzone-hint">
                  {schoolFileMeta ? 'Nhấp để thay file khác' : 'Hỗ trợ file Excel có sheet "HS" (xếp 2 lớp song song hoặc dọc)'}
                </div>
              </div>

              {schoolData && (
                <div className="file-meta">
                  <span className="meta-pill ok">{Object.keys(schoolData.classes).length} lớp đã đọc</span>
                  <div className="sheet-select-row">
                    <span>Sheet đang đọc:</span>
                    <select
                      value={schoolData.selectedSheet || ''}
                      onChange={(e) => handleSheetChange(e.target.value)}
                    >
                      {schoolData.sheetNames.map((s) => (
                        <option key={s} value={s}>
                          {s}
                        </option>
                      ))}
                    </select>
                  </div>
                </div>
              )}
            </section>
          </div>

          {/* Rules & Mapping Panel */}
          <section className="card rules-card">
            <button
              type="button"
              className="rules-toggle"
              onClick={() => setShowRules((v) => !v)}
            >
              <span style={{ display: 'inline-flex', alignItems: 'center', gap: 8 }}>
                <Settings2 size={17} color="#2563eb" />
                Quy tắc chuyển đổi môn học (TNHN, môn bỏ trống, viết tắt)
              </span>
              {showRules ? <ChevronUp size={18} /> : <ChevronDown size={18} />}
            </button>

            {showRules && (
              <div className="rules-body">
                {/* TNHN Rule */}
                <div className="rule-box">
                  <h3>1. Quy tắc môn TNHN</h3>
                  <p>
                    • <b>Thứ hai, Buổi sáng, Tiết 1 &amp; 2</b>: tự động chọn{' '}
                    <code>Hoạt động trải nghiệm, hướng nghiệp 2</code>
                    <br />• <b>Các tiết TNHN còn lại</b>: tự động chọn{' '}
                    <code>Hoạt động trải nghiệm, hướng nghiệp</code>
                  </p>
                  <label className="checkbox-row">
                    <input
                      type="checkbox"
                      checked={fallbackTnhn2}
                      onChange={(e) => setFallbackTnhn2(e.target.checked)}
                    />
                    <span>
                      Nếu hộp thả của lớp trên K12 không có &quot;... hướng nghiệp 2&quot;, tự động chọn &quot;Hoạt động trải nghiệm, hướng nghiệp&quot; (và đánh dấu vàng để kiểm tra)
                    </span>
                  </label>
                </div>

                {/* Ignored Subjects */}
                <div className="rule-box">
                  <h3>2. Các môn bỏ trống (không nhập vào K12)</h3>
                  <p>Các môn dưới đây sẽ được giữ ô trống trong file import K12:</p>
                  <div className="chip-list">
                    {ignoredSubjects.map((item) => (
                      <span key={item} className="chip">
                        {item}
                        <button
                          type="button"
                          title="Xóa"
                          onClick={() =>
                            setIgnoredSubjects(ignoredSubjects.filter((x) => x !== item))
                          }
                        >
                          ×
                        </button>
                      </span>
                    ))}
                  </div>
                  <div className="inline-add">
                    <input
                      type="text"
                      placeholder="Thêm môn bỏ trống (vd: CLB)..."
                      value={newIgnoredInput}
                      onChange={(e) => setNewIgnoredInput(e.target.value)}
                      onKeyDown={(e) => e.key === 'Enter' && addIgnoredTag()}
                    />
                    <button type="button" className="btn btn-outline btn-sm" onClick={addIgnoredTag}>
                      Thêm
                    </button>
                  </div>
                </div>

                {/* Aliases */}
                <div className="rule-box">
                  <h3>3. Quy đổi tên môn viết tắt</h3>
                  <div className="alias-list">
                    {Object.entries({
                      KTPL: 'Giáo dục kinh tế và pháp luật',
                      GDTC: 'Giáo dục thể chất',
                      'GDĐP': 'Giáo dục địa phương',
                      'QP-AN': 'GDQP-AN',
                      ...customAliases,
                    }).map(([k, v]) => (
                      <div key={k} className="alias-item">
                        <b>{k}</b>
                        <span>→ {v}</span>
                      </div>
                    ))}
                  </div>
                  <div className="inline-add" style={{ marginTop: 8 }}>
                    <input
                      type="text"
                      placeholder="Tên TKB"
                      value={aliasKeyInput}
                      onChange={(e) => setAliasKeyInput(e.target.value)}
                    />
                    <input
                      type="text"
                      placeholder="Tên K12"
                      value={aliasValInput}
                      onChange={(e) => setAliasValInput(e.target.value)}
                    />
                    <button type="button" className="btn btn-outline btn-sm" onClick={addCustomAlias}>
                      Lưu
                    </button>
                  </div>
                </div>
              </div>
            )}
          </section>

          {/* Preview Workspace */}
          {!mappingResult ? (
            <div className="card empty-state">
              <Table2 size={42} color="#94a3b8" />
              <h3>Chưa có dữ liệu xem trước</h3>
              <p style={{ maxWidth: 560, margin: '0 auto 16px', fontSize: '0.9rem' }}>
                Hãy tải lên <b>File mẫu Import K12 (.xlsx)</b> và <b>File Thời khóa biểu trường (sheet &quot;HS&quot;)</b> ở phía trên, hoặc nhấn nút <b>Chạy thử dữ liệu mẫu THPT Đa Phước</b> để xem trước kết quả ngay.
              </p>
            </div>
          ) : (
            <>
              {/* KPI Strip */}
              <div className="kpi-grid">
                <div className="kpi-card">
                  <div className="kpi-label">Lớp khớp giữa 2 file</div>
                  <div className="kpi-value">
                    {mappingResult.stats.matchedClassesCount}/{mappingResult.stats.totalK12Classes}
                  </div>
                  <div className="kpi-sub">
                    {mappingResult.stats.missingInSchool.length > 0
                      ? `Thiếu trong TKB: ${mappingResult.stats.missingInSchool.map((c) => c.className).join(', ')}`
                      : 'Đủ toàn bộ lớp trong mẫu K12'}
                  </div>
                </div>

                <div className="kpi-card">
                  <div className="kpi-label">Tổng số tiết đã điền</div>
                  <div className="kpi-value" style={{ color: '#15803d' }}>
                    {mappingResult.stats.totalSlotsFilled}
                  </div>
                  <div className="kpi-sub">Sẵn sàng import vào K12Online</div>
                </div>

                <div className="kpi-card">
                  <div className="kpi-label">TNHN (Sáng T2 T1-2 / Khác)</div>
                  <div className="kpi-value" style={{ color: '#4338ca' }}>
                    {mappingResult.stats.totalTnhn2} / {mappingResult.stats.totalTnhnNormal}
                  </div>
                  <div className="kpi-sub">TNHN 2 (tiết 1-2 T2) / TNHN thường</div>
                </div>

                <div className="kpi-card">
                  <div className="kpi-label">Tiết bỏ trống (Ngoài trường)</div>
                  <div className="kpi-value" style={{ color: '#475569' }}>
                    {mappingResult.stats.totalSkipped}
                  </div>
                  <div className="kpi-sub">
                    {Object.entries(mappingResult.stats.skippedBreakdown)
                      .map(([k, v]) => `${k}: ${v}`)
                      .join(', ') || 'Không có'}
                  </div>
                </div>

                <div className="kpi-card">
                  <div className="kpi-label">Lưu ý / Cần kiểm tra</div>
                  <div
                    className="kpi-value"
                    style={{
                      color:
                        mappingResult.warnings.length > 0 ? '#d97706' : '#16a34a',
                    }}
                  >
                    {mappingResult.warnings.length}
                  </div>
                  <div className="kpi-sub">
                    {mappingResult.warnings.length > 0
                      ? 'Nhấp tab "Kiểm tra & Cảnh báo" để xem'
                      : '100% khớp hoàn hảo với hộp thả'}
                  </div>
                </div>
              </div>

              {mappingResult.stats.fallbackCount > 0 && (
                <div className="alert-banner alert-warning">
                  <Info size={18} style={{ flexShrink: 0, marginTop: 2 }} />
                  <div>
                    Có <b>{mappingResult.stats.fallbackCount}</b> tiết TNHN sáng Thứ 2 (tiết 1-2) thuộc các lớp mà hộp thả K12 không có mục{' '}
                    <i>&quot;Hoạt động trải nghiệm, hướng nghiệp 2&quot;</i> (như một số lớp 12). Phần mềm đã tự động chọn{' '}
                    <i>&quot;Hoạt động trải nghiệm, hướng nghiệp&quot;</i> và tô màu vàng để thầy/cô kiểm tra lại trước khi tải về.
                  </div>
                </div>
              )}

              {/* Main Preview Card */}
              <section className="card preview-card">
                <div className="preview-toolbar">
                  <div className="tabs">
                    <button
                      type="button"
                      className={`tab-btn ${activeTab === 'matrix' ? 'active' : ''}`}
                      onClick={() => setActiveTab('matrix')}
                    >
                      <Table2 size={16} />
                      Xem trước Bảng Import K12
                      <span className="tab-count">{k12Data.classCols.length} lớp</span>
                    </button>
                    <button
                      type="button"
                      className={`tab-btn ${activeTab === 'class' ? 'active' : ''}`}
                      onClick={() => setActiveTab('class')}
                    >
                      <Calendar size={16} />
                      Xem chi tiết từng lớp
                    </button>
                    <button
                      type="button"
                      className={`tab-btn ${activeTab === 'warnings' ? 'active' : ''}`}
                      onClick={() => setActiveTab('warnings')}
                    >
                      <AlertTriangle size={16} />
                      Kiểm tra &amp; Cảnh báo
                      <span className="tab-count">{mappingResult.warnings.length}</span>
                    </button>
                  </div>

                  {activeTab === 'matrix' && (
                    <div className="filter-controls">
                      <Filter size={15} color="#64748b" />
                      <select
                        className="filter-select"
                        value={gradeFilter}
                        onChange={(e) => setGradeFilter(e.target.value)}
                      >
                        <option value="ALL">Tất cả khối ({k12Data.classCols.length} lớp)</option>
                        <option value="12">Khối 12</option>
                        <option value="11">Khối 11</option>
                        <option value="10">Khối 10</option>
                      </select>
                      <input
                        type="text"
                        className="search-input"
                        placeholder="Tìm lớp (vd: 10A1)..."
                        value={classSearch}
                        onChange={(e) => setClassSearch(e.target.value)}
                      />
                      <label className="checkbox-row" style={{ alignItems: 'center' }}>
                        <input
                          type="checkbox"
                          checked={showSkippedTags}
                          onChange={(e) => setShowSkippedTags(e.target.checked)}
                        />
                        <span>Hiện môn đã bỏ trống</span>
                      </label>
                    </div>
                  )}
                </div>

                {/* Tab 1: Matrix View */}
                {activeTab === 'matrix' && (
                  <div className="table-scroll">
                    <table className="k12-table">
                      <thead>
                        <tr>
                          <th className="sticky-col-0">Thứ</th>
                          <th className="sticky-col-1">Buổi</th>
                          <th className="sticky-col-2">Tiết</th>
                          {filteredClassCols.map((col) => (
                            <th key={col.normalizedName}>{col.className}</th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {k12Data.slots.map((slot, sIdx) => {
                          const prevSlot = sIdx > 0 ? k12Data.slots[sIdx - 1] : null;
                          const isNewDay = !prevSlot || prevSlot.day !== slot.day;
                          const isNewSession = isNewDay || prevSlot.session !== slot.session;
                          const isMonday12 = slot.day === 2 && slot.session === 'S' && (slot.period === 1 || slot.period === 2);

                          return (
                            <tr
                              key={slot.slotKey}
                              className={`${isNewDay && sIdx > 0 ? 'day-divider' : ''} ${isMonday12 ? 'row-monday-s12' : ''
                                }`}
                            >
                              <td className="sticky-col-0">
                                {isNewDay ? DAY_LABELS[slot.day] || `Thứ ${slot.day}` : ''}
                              </td>
                              <td className="sticky-col-1">
                                {isNewSession ? SESSION_LABELS[slot.session] || slot.session : ''}
                              </td>
                              <td className="sticky-col-2">{slot.period}</td>
                              {filteredClassCols.map((col) => {
                                const cellKey = `${slot.slotKey}::${col.normalizedName}`;
                                const cell = mappingResult.cells[cellKey];
                                let statusClass = '';
                                if (cell.editedByUser) statusClass = 'is-manual';
                                else if (cell.status === 'fallback') statusClass = 'is-fallback';
                                else if (cell.status === 'unmatched') statusClass = 'is-unmatched';
                                else if (cell.isTnhn2) statusClass = 'is-tnhn2';
                                else if (cell.value === 'Hoạt động trải nghiệm, hướng nghiệp') {
                                  statusClass = 'is-tnhn';
                                }

                                return (
                                  <td
                                    key={col.normalizedName}
                                    className={`k12-cell ${statusClass}`}
                                    title={
                                      cell.reason ||
                                      (cell.rawSubject
                                        ? `TKB trường: ${cell.rawSubject} → K12: ${cell.value || '(Trống)'} (Nhấp để sửa)`
                                        : 'Nhấp để chọn môn từ hộp thả')
                                    }
                                    onClick={() =>
                                      setEditingCell({
                                        cellKey,
                                        className: col.className,
                                        dayLabel: DAY_LABELS[slot.day],
                                        sessionLabel: SESSION_LABELS[slot.session],
                                        period: slot.period,
                                        value: cell.value,
                                        rawSubject: cell.rawSubject,
                                        allowedOptions: cell.allowedOptions,
                                      })
                                    }
                                  >
                                    {cell.value ? (
                                      <span className="cell-text">{cell.value}</span>
                                    ) : cell.isSkipped && showSkippedTags ? (
                                      <span className="cell-skipped-tag">Bỏ trống ({cell.rawSubject})</span>
                                    ) : null}
                                  </td>
                                );
                              })}
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                )}

                {/* Tab 2: Single Class View */}
                {activeTab === 'class' && (
                  <div className="class-view-wrap">
                    <div className="class-pills">
                      {k12Data.classCols.map((col) => (
                        <button
                          key={col.normalizedName}
                          type="button"
                          className={`class-pill ${activeClassNorm === col.normalizedName ? 'active' : ''
                            }`}
                          onClick={() => setSelectedClassNorm(col.normalizedName)}
                        >
                          {col.className}
                          {classWarningMap[col.normalizedName] > 0 && <span className="dot-warn" />}
                        </button>
                      ))}
                    </div>

                    {activeClassNorm && (
                      <div className="class-detail-layout">
                        <div>
                          <div style={{ marginBottom: 10, fontSize: '0.88rem', color: '#475569' }}>
                            Đối chiếu lớp <b>{activeClassNorm}</b>
                            {schoolData.classes[activeClassNorm]?.homeroom
                              ? ` — GVCN: ${schoolData.classes[activeClassNorm].homeroom}`
                              : ''}
                            {' · '}
                            <i>Nhấp vào từng tiết để chỉnh sửa theo hộp thả K12</i>
                          </div>

                          <table className="class-tt-table">
                            <thead>
                              <tr>
                                <th style={{ width: 70 }}>Buổi</th>
                                <th style={{ width: 50 }}>Tiết</th>
                                {[2, 3, 4, 5, 6, 7].map((d) => (
                                  <th key={d}>{DAY_LABELS[d]}</th>
                                ))}
                              </tr>
                            </thead>
                            <tbody>
                              {['S', 'C'].map((sess) =>
                                [1, 2, 3, 4, 5].map((p) => (
                                  <tr key={`${sess}-${p}`}>
                                    {p === 1 && (
                                      <td
                                        rowSpan={5}
                                        style={{
                                          textAlign: 'center',
                                          fontWeight: 700,
                                          background: '#f8fafc',
                                          verticalAlign: 'middle',
                                        }}
                                      >
                                        {SESSION_LABELS[sess]}
                                      </td>
                                    )}
                                    <td style={{ textAlign: 'center', fontWeight: 700, background: '#f8fafc' }}>
                                      {p}
                                    </td>
                                    {[2, 3, 4, 5, 6, 7].map((d) => {
                                      const slotKey = makeSlotKey(d, sess, p);
                                      const cellKey = `${slotKey}::${activeClassNorm}`;
                                      const cell = mappingResult.cells[cellKey];
                                      if (!cell) {
                                        return (
                                          <td key={d} style={{ background: '#f8fafc', color: '#94a3b8' }}>
                                            —
                                          </td>
                                        );
                                      }
                                      let bg = '#fff';
                                      if (cell.editedByUser) bg = '#f3e8ff';
                                      else if (cell.status === 'fallback') bg = '#fffbeb';
                                      else if (cell.status === 'unmatched') bg = '#fef2f2';
                                      else if (cell.isTnhn2) bg = '#eef2ff';
                                      else if (cell.value === 'Hoạt động trải nghiệm, hướng nghiệp') {
                                        bg = '#f0fdfa';
                                      }

                                      return (
                                        <td
                                          key={d}
                                          style={{ background: bg }}
                                          onClick={() =>
                                            setEditingCell({
                                              cellKey,
                                              className: activeClassNorm,
                                              dayLabel: DAY_LABELS[d],
                                              sessionLabel: SESSION_LABELS[sess],
                                              period: p,
                                              value: cell.value,
                                              rawSubject: cell.rawSubject,
                                              allowedOptions: cell.allowedOptions,
                                            })
                                          }
                                        >
                                          <div className="slot-box">
                                            {cell.rawSubject && (
                                              <span className="slot-raw">TKB: {cell.rawSubject}</span>
                                            )}
                                            {cell.value ? (
                                              <span className="slot-k12">{cell.value}</span>
                                            ) : cell.isSkipped ? (
                                              <span className="cell-skipped-tag">Bỏ trống</span>
                                            ) : null}
                                          </div>
                                        </td>
                                      );
                                    })}
                                  </tr>
                                ))
                              )}
                            </tbody>
                          </table>
                        </div>

                        {/* Dropdown Reference */}
                        <aside className="dropdown-ref-box">
                          <h4>Hộp thả K12 của lớp {activeClassNorm}</h4>
                          {k12Data.dropdowns[activeClassNorm]?.length ? (
                            <ul className="dropdown-ref-list">
                              {k12Data.dropdowns[activeClassNorm].map((opt) => (
                                <li key={opt}>{opt}</li>
                              ))}
                            </ul>
                          ) : (
                            <p style={{ fontSize: '0.8rem', color: '#64748b', margin: 0 }}>
                              Không đọc được danh sách hộp thả riêng cho lớp này trong file mẫu.
                            </p>
                          )}
                        </aside>
                      </div>
                    )}
                  </div>
                )}

                {/* Tab 3: Warnings */}
                {activeTab === 'warnings' && (
                  <div className="warnings-wrap">
                    {mappingResult.warnings.length === 0 ? (
                      <div className="empty-state" style={{ padding: '28px 16px' }}>
                        <CheckCircle2 size={38} color="#16a34a" />
                        <h3>Không có cảnh báo nào!</h3>
                        <p>Mọi tiết học đều khớp chính xác với hộp thả của K12Online.</p>
                      </div>
                    ) : (
                      <table className="warning-table">
                        <thead>
                          <tr>
                            <th>Lớp</th>
                            <th>Thời điểm</th>
                            <th>Môn TKB (HS)</th>
                            <th>Giá trị đang chọn</th>
                            <th>Chi tiết</th>
                            <th>Sửa nhanh</th>
                          </tr>
                        </thead>
                        <tbody>
                          {mappingResult.warnings.map((w) => {
                            const cell = mappingResult.cells[w.cellKey];
                            return (
                              <tr key={w.cellKey}>
                                <td>
                                  <b>{w.className}</b>
                                </td>
                                <td>
                                  {w.dayLabel} · {w.sessionLabel} · Tiết {w.period}
                                </td>
                                <td>{w.rawSubject}</td>
                                <td>
                                  <span
                                    className={`badge ${w.status === 'unmatched' ? 'badge-red' : 'badge-amber'
                                      }`}
                                  >
                                    {cell.value || '(Trống)'}
                                  </span>
                                </td>
                                <td>{w.reason}</td>
                                <td>
                                  <button
                                    type="button"
                                    className="btn btn-outline btn-sm"
                                    onClick={() =>
                                      setEditingCell({
                                        cellKey: w.cellKey,
                                        className: w.className,
                                        dayLabel: w.dayLabel,
                                        sessionLabel: w.sessionLabel,
                                        period: w.period,
                                        value: cell.value,
                                        rawSubject: w.rawSubject,
                                        allowedOptions: cell.allowedOptions,
                                      })
                                    }
                                  >
                                    Chọn lại
                                  </button>
                                </td>
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    )}
                  </div>
                )}
              </section>
            </>
          )}

          {/* Inline Cell Editor Modal */}
          {editingCell && (
            <div className="modal-backdrop" onClick={() => setEditingCell(null)}>
              <div className="modal-card" onClick={(e) => e.stopPropagation()}>
                <h3>
                  Chỉnh sửa ô: Lớp {editingCell.className}
                </h3>
                <div className="modal-meta">
                  {editingCell.dayLabel} · {editingCell.sessionLabel} · Tiết {editingCell.period}
                  {editingCell.rawSubject ? ` (TKB trường: "${editingCell.rawSubject}")` : ''}
                </div>

                {editingCell.allowedOptions && editingCell.allowedOptions.length > 0 ? (
                  <select
                    className="modal-select"
                    value={editingCell.value}
                    onChange={(e) =>
                      setEditingCell({ ...editingCell, value: e.target.value })
                    }
                  >
                    <option value="">— Bỏ trống ô này —</option>
                    {editingCell.allowedOptions.map((opt) => (
                      <option key={opt} value={opt}>
                        {opt}
                      </option>
                    ))}
                  </select>
                ) : (
                  <input
                    type="text"
                    className="modal-select"
                    value={editingCell.value}
                    placeholder="Nhập tên môn học..."
                    onChange={(e) =>
                      setEditingCell({ ...editingCell, value: e.target.value })
                    }
                  />
                )}

                <div className="modal-actions">
                  {Object.prototype.hasOwnProperty.call(manualOverrides, editingCell.cellKey) && (
                    <button
                      type="button"
                      className="btn btn-outline"
                      onClick={() => {
                        const next = { ...manualOverrides };
                        delete next[editingCell.cellKey];
                        setManualOverrides(next);
                        setEditingCell(null);
                      }}
                    >
                      Khôi phục tự động
                    </button>
                  )}
                  <button
                    type="button"
                    className="btn btn-outline"
                    onClick={() => setEditingCell(null)}
                  >
                    Hủy
                  </button>
                  <button
                    type="button"
                    className="btn btn-primary"
                    onClick={() => {
                      setManualOverrides({
                        ...manualOverrides,
                        [editingCell.cellKey]: editingCell.value,
                      });
                      setEditingCell(null);
                    }}
                  >
                    Áp dụng
                  </button>
                </div>
              </div>
            </div>
          )}

          {/* Sticky Download Footer */}
          {mappingResult && (
            <div className="sticky-download-bar">
              <div className="sticky-download-inner">
                <div className="legend-row">
                  <span className="legend-item">
                    <span className="legend-swatch" style={{ background: '#eef2ff' }} />
                    TNHN 2 (Tiết 1-2 sáng T2)
                  </span>
                  <span className="legend-item">
                    <span className="legend-swatch" style={{ background: '#f0fdfa' }} />
                    TNHN thường
                  </span>
                  <span className="legend-item">
                    <span className="legend-swatch" style={{ background: '#fffbeb' }} />
                    Tự chuyển vì thiếu TNHN 2 trong hộp thả
                  </span>
                  <span className="legend-item">
                    <span className="legend-swatch" style={{ background: '#f3e8ff' }} />
                    Đã sửa tay
                  </span>
                </div>

                <button
                  type="button"
                  className="btn btn-success"
                  onClick={handleDownload}
                  disabled={isExporting}
                >
                  <Download size={18} />
                  {isExporting
                    ? 'Đang tạo file Excel...'
                    : 'Tải về File Excel K12 đã nhập (.xlsx)'}
                </button>
              </div>
            </div>
          )}
        </>
      )}
    </div>
  );
}
