import React, { useEffect, useMemo, useRef, useState } from 'react';
import * as XLSX from 'xlsx';
import {
  AlertTriangle,
  Award,
  Bookmark,
  Check,
  CheckCircle2,
  ClipboardCopy,
  ClipboardList,
  Download,
  ExternalLink,
  FileSpreadsheet,
  FileWarning,
  FlaskConical,
  Search,
  Sparkles,
  Upload,
  UserCheck,
} from 'lucide-react';
import {
  analyzeLogbookData,
  extractAvailableDays,
  parseClassSummaryExcel,
  parseTeacherSummaryExcel,
} from '../utils/logbookAnalyzer.js';
import {
  DEFAULT_BIEN_BAN_TEACHERS,
  computeBienBanRows,
  exportBienBanXlsx,
  exportWrongScoreTeachersXlsx,
  parseBienBanTemplate,
} from '../utils/bienBanBuilder.js';
import { getK12BookmarkletHref, getK12CollectorCode } from '../utils/k12CollectorScript.js';
import { createSampleLogbookPayload } from '../utils/logbookSample.js';

function triggerXlsxDownload(bytes, filename) {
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

const K12_LOGBOOK_URL =
  'https://hcm.k12online.vn/79000807/page/Software/School/ClassLogbook/Admin/Classroom/list?&&roles[0]=64bb52e205f1479a3c000708&roles[1]=5a52cdc5e138230385181692&hideInModule=0&isDisplayedInModule=0&isModuleRootMenu=0&showWhenHaveChild=0&targetBlank=0&menuId=68f3031f2a75cd29d80b1d54&m=68ee078eb693496395098e66&site=2003502';

export default function LogbookRankingView() {
  const [logbookPayload, setLogbookPayload] = useState(null);
  const [logbookFileName, setLogbookFileName] = useState('');
  const [classSummaryMap, setClassSummaryMap] = useState(null);
  const [classSummaryFileName, setClassSummaryFileName] = useState('');
  const [teacherSummaryList, setTeacherSummaryList] = useState(null);
  const [teacherSummaryFileName, setTeacherSummaryFileName] = useState('');

  const [errorMsg, setErrorMsg] = useState('');
  const [copiedScript, setCopiedScript] = useState(false);
  const [showPasteModal, setShowPasteModal] = useState(false);
  const [pasteText, setPasteText] = useState('');

  // Scoring rules
  const [maxScorePerPeriod, setMaxScorePerPeriod] = useState(40);
  const [autoCapOverMax, setAutoCapOverMax] = useState(false);
  const [tieBreakBySignedCount, setTieBreakBySignedCount] = useState(true);
  const [scoreOverrides, setScoreOverrides] = useState({});
  const [excludedDates, setExcludedDates] = useState([]);
  const [customHolidayInput, setCustomHolidayInput] = useState('');

  // View tabs
  const [subTab, setSubTab] = useState('rankings'); // 'rankings' | 'anomalies' | 'unsigned' | 'detail' | 'bienban'
  const [unsignedFilterClass, setUnsignedFilterClass] = useState('ALL');
  const [unsignedSearch, setUnsignedSearch] = useState('');
  const [onlyWithContent, setOnlyWithContent] = useState(false);
  const [selectedDetailClass, setSelectedDetailClass] = useState('');

  // Bien ban state
  const [bienBanTemplate, setBienBanTemplate] = useState(null);
  const [bienBanFileName, setBienBanFileName] = useState('');
  const [bienBanWeek, setBienBanWeek] = useState('');
  const [bienBanFilter, setBienBanFilter] = useState('ALL'); // 'ALL' | 'NOT_FULL' | 'GVCN_UNSIGNED'
  const [bienBanSearch, setBienBanSearch] = useState('');
  const [isExportingBienBan, setIsExportingBienBan] = useState(false);

  const jsonInputRef = useRef(null);
  const classSummaryRef = useRef(null);
  const teacherSummaryRef = useRef(null);
  const bienBanInputRef = useRef(null);
  const bookmarkletAnchorRef = useRef(null);

  useEffect(() => {
    if (bookmarkletAnchorRef.current) {
      bookmarkletAnchorRef.current.href = getK12BookmarkletHref();
    }
  }, []);

  const availableDays = useMemo(() => {
    if (!logbookPayload) return [];
    return extractAvailableDays(logbookPayload);
  }, [logbookPayload]);

  const analysis = useMemo(() => {
    if (!logbookPayload) return null;
    return analyzeLogbookData({
      logbookPayload,
      classSummaryMap,
      maxScorePerPeriod: Number(maxScorePerPeriod) || 40,
      autoCapOverMax,
      tieBreakBySignedCount,
      scoreOverrides,
      excludedDates,
    });
  }, [
    logbookPayload,
    classSummaryMap,
    maxScorePerPeriod,
    autoCapOverMax,
    tieBreakBySignedCount,
    scoreOverrides,
    excludedDates,
  ]);

  const activeDetailClass = useMemo(() => {
    if (!analysis || analysis.classResults.length === 0) return null;
    return (
      analysis.classResults.find((c) => c.normalizedName === selectedDetailClass) ||
      analysis.classResults[0]
    );
  }, [analysis, selectedDetailClass]);

  const targetBienBanWeek = useMemo(() => {
    if (bienBanWeek) return bienBanWeek;
    if (analysis?.week) return String(Number(analysis.week) || 12);
    return '12';
  }, [bienBanWeek, analysis]);

  const bienBanWeekChoices = useMemo(() => {
    if (bienBanTemplate && Object.keys(bienBanTemplate.weekColumns).length > 0) {
      return Object.keys(bienBanTemplate.weekColumns).sort((a, b) => Number(a) - Number(b));
    }
    const base = ['12', '13', '14', '15', '16', '17'];
    if (analysis?.week && !base.includes(String(analysis.week))) {
      return [String(analysis.week), ...base].sort((a, b) => Number(a) - Number(b));
    }
    return base;
  }, [bienBanTemplate, analysis]);

  const bienBanRows = useMemo(() => {
    if (!logbookPayload) return [];
    const teachers = bienBanTemplate?.teachers || DEFAULT_BIEN_BAN_TEACHERS;
    return computeBienBanRows({
      teachers,
      logbookPayload,
      classSummaryMap,
      excludedDates,
    });
  }, [logbookPayload, bienBanTemplate, classSummaryMap, excludedDates]);

  const filteredBienBanRows = useMemo(() => {
    return bienBanRows.filter((r) => {
      if (bienBanFilter === 'NOT_FULL' && r.gvbmText === 'Đầy đủ') return false;
      if (bienBanFilter === 'GVCN_UNSIGNED' && r.gvcnText !== 'Chưa ký') return false;
      if (bienBanSearch.trim()) {
        const q = bienBanSearch.trim().toLowerCase();
        return (
          r.name.toLowerCase().includes(q) ||
          r.gvcnClass.toLowerCase().includes(q) ||
          r.gvbmText.toLowerCase().includes(q)
        );
      }
      return true;
    });
  }, [bienBanRows, bienBanFilter, bienBanSearch]);

  const handleBienBanUpload = async (file) => {
    if (!file) return;
    setErrorMsg('');
    try {
      const buf = new Uint8Array(await file.arrayBuffer());
      const parsed = await parseBienBanTemplate(buf);
      setBienBanTemplate(parsed);
      setBienBanFileName(file.name);
      if (analysis?.week && parsed.weekColumns[String(analysis.week)]) {
        setBienBanWeek(String(analysis.week));
      } else {
        const firstW = Object.keys(parsed.weekColumns).sort((a, b) => Number(a) - Number(b))[0];
        if (firstW) setBienBanWeek(firstW);
      }
    } catch (err) {
      setErrorMsg(`Lỗi đọc file Biên bản (${file.name}): ${err.message}`);
    }
  };

  const handleExportBienBan = async () => {
    if (!logbookPayload || bienBanRows.length === 0) return;
    setIsExportingBienBan(true);
    setErrorMsg('');
    try {
      const bytes = await exportBienBanXlsx({
        templateData: bienBanTemplate,
        weekNumber: targetBienBanWeek,
        computedRows: bienBanRows,
        schoolYear: analysis?.schoolYear || 'NĂM HỌC 2026-2027',
      });
      const today = new Date().toISOString().slice(0, 10);
      triggerXlsxDownload(bytes, `BienBan_SoDauBai_Tuan_${targetBienBanWeek}_${today}.xlsx`);
    } catch (err) {
      setErrorMsg(`Lỗi xuất Excel Biên bản: ${err.message}`);
    } finally {
      setIsExportingBienBan(false);
    }
  };

  const handleExportWrongScores = () => {
    if (!analysis) return;
    const bytes = exportWrongScoreTeachersXlsx({
      analysis,
      maxScorePerPeriod: Number(maxScorePerPeriod) || 40,
    });
    const wk = analysis.week ? `Tuan_${analysis.week}_` : '';
    const today = new Date().toISOString().slice(0, 10);
    triggerXlsxDownload(bytes, `GV_NhapSaiDiem_${wk}${today}.xlsx`);
  };

  const loadJsonPayload = (text, label) => {
    setErrorMsg('');
    try {
      const parsed = JSON.parse(text);
      if (!parsed || !Array.isArray(parsed.classes)) {
        throw new Error('File JSON không đúng định dạng Sổ đầu bài K12.');
      }
      setLogbookPayload(parsed);
      setLogbookFileName(label);
      setScoreOverrides({});
      setExcludedDates([]);
      setSelectedDetailClass(parsed.classes[0]?.className?.toUpperCase() || '');
    } catch (err) {
      setErrorMsg(`Lỗi đọc dữ liệu Sổ đầu bài: ${err.message}`);
    }
  };

  const handleJsonFile = async (file) => {
    if (!file) return;
    const text = await file.text();
    loadJsonPayload(text, file.name);
  };

  const handleClassSummaryFile = async (file) => {
    if (!file) return;
    setErrorMsg('');
    try {
      const buf = new Uint8Array(await file.arrayBuffer());
      const map = parseClassSummaryExcel(buf);
      setClassSummaryMap(map);
      setClassSummaryFileName(file.name);
    } catch (err) {
      setErrorMsg(`Lỗi đọc file Thống kê lớp: ${err.message}`);
    }
  };

  const handleTeacherSummaryFile = async (file) => {
    if (!file) return;
    setErrorMsg('');
    try {
      const buf = new Uint8Array(await file.arrayBuffer());
      const list = parseTeacherSummaryExcel(buf);
      setTeacherSummaryList(list);
      setTeacherSummaryFileName(file.name);
    } catch (err) {
      setErrorMsg(`Lỗi đọc file Thống kê giáo viên: ${err.message}`);
    }
  };

  const handleCopyCollectorScript = async () => {
    await navigator.clipboard.writeText(getK12CollectorCode());
    setCopiedScript(true);
    setTimeout(() => setCopiedScript(false), 2500);
  };

  const handleLoadSample = () => {
    const sample = createSampleLogbookPayload();
    setLogbookPayload(sample);
    setLogbookFileName('SoDauBai_Tuan_12_Mau_THPT_DaPhuoc.json (Dữ liệu mẫu)');
    setScoreOverrides({});
    setExcludedDates([]);
    setSelectedDetailClass('12A6');
    setErrorMsg('');
  };

  const formatVnTime = (iso) => {
    if (!iso) return '';
    const d = new Date(iso);
    if (Number.isNaN(d.getTime())) return iso;
    return d.toLocaleString('vi-VN', {
      day: '2-digit',
      month: '2-digit',
      year: 'numeric',
      hour: '2-digit',
      minute: '2-digit',
    });
  };

  const handleExportExcel = () => {
    if (!analysis) return;
    const wb = XLSX.utils.book_new();
    const metaLine = [
      analysis.schoolYear,
      analysis.semester,
      analysis.weekLabel || (analysis.week ? `Tuần ${analysis.week}` : ''),
      analysis.dateRange ? `(${analysis.dateRange})` : '',
      excludedDates.length > 0 ? `Đã bỏ ngày nghỉ: ${excludedDates.join(', ')}` : '',
      analysis.exportedAt ? `Quét lúc: ${formatVnTime(analysis.exportedAt)}` : '',
    ]
      .filter(Boolean)
      .join(' · ');

    for (const gradeKey of ['10', '11', '12']) {
      const rows = analysis.rankingsByGrade[gradeKey] || [];
      const aoa = [
        [`BẢNG XẾP HẠNG SỔ ĐẦU BÀI - KHỐI ${gradeKey}`],
        [metaLine],
        [
          'Hạng',
          'Lớp',
          'Tổng số tiết',
          'Số tiết GVBM đã ký',
          'Tiết có điểm nhưng chưa ký',
          'Tổng điểm đã ký',
          'Điểm trung bình',
          'GVCN ký chốt tuần',
          'Ghi chú bất thường',
        ],
        ...rows.map((r) => [
          r.rank,
          r.className,
          r.totalPeriods,
          r.signedCount,
          r.unsignedWithScoreCount,
          r.validScoreSum,
          r.avgScoreRounded,
          r.gvcnStatus,
          r.anomalyCount > 0 ? `${r.anomalyCount} tiết lỗi` : '',
        ]),
      ];
      const ws = XLSX.utils.aoa_to_sheet(aoa);
      ws['!cols'] = [
        { wch: 7 },
        { wch: 10 },
        { wch: 13 },
        { wch: 18 },
        { wch: 24 },
        { wch: 18 },
        { wch: 16 },
        { wch: 18 },
        { wch: 18 },
      ];
      XLSX.utils.book_append_sheet(wb, ws, `Xep hang Khoi ${gradeKey}`);
    }

    // Sheet: Anomalies & Unsigned with score/comment
    const issueAoa = [
      ['DANH SÁCH TIẾT BẤT THƯỜNG VÀ TIẾT CHƯA KÝ CÓ ĐIỂM / NHẬN XÉT'],
      ['Loại', 'Lớp', 'Thứ', 'Buổi', 'Tiết', 'Môn học', 'Giáo viên', 'Điểm hiện tại', 'Chi tiết'],
      ...analysis.allAnomalies.map((a) => [
        'Bất thường điểm',
        a.className,
        a.dayLabel,
        a.session,
        a.period,
        a.subject,
        a.teacher,
        a.effectiveScore ?? '',
        a.reason,
      ]),
      ...analysis.unsignedWithContent.map((u) => [
        'Chưa ký',
        u.className,
        u.dayLabel,
        u.session,
        u.period,
        u.subject,
        u.teacher,
        u.score ?? '',
        u.statusLabel,
      ]),
    ];
    const wsIssues = XLSX.utils.aoa_to_sheet(issueAoa);
    wsIssues['!cols'] = [
      { wch: 16 },
      { wch: 10 },
      { wch: 18 },
      { wch: 10 },
      { wch: 7 },
      { wch: 24 },
      { wch: 24 },
      { wch: 14 },
      { wch: 32 },
    ];
    XLSX.utils.book_append_sheet(wb, wsIssues, 'Bat thuong & Chua ky');

    const today = new Date().toISOString().slice(0, 10);
    XLSX.writeFile(wb, `XepHang_SoDauBai_${today}.xlsx`);
  };

  const filteredUnsignedList = useMemo(() => {
    if (!analysis) return [];
    const base = onlyWithContent
      ? analysis.unsignedWithContent
      : [...analysis.unsignedWithContent, ...analysis.unsignedEmpty.map((e) => ({
          ...e,
          score: null,
          comment: '',
          statusLabel: 'Chưa nhận xét & chưa ký',
        }))];

    return base.filter((item) => {
      if (unsignedFilterClass !== 'ALL' && item.normalizedName !== unsignedFilterClass) {
        return false;
      }
      if (unsignedSearch.trim()) {
        const q = unsignedSearch.trim().toLowerCase();
        return (
          item.className.toLowerCase().includes(q) ||
          item.teacher.toLowerCase().includes(q) ||
          item.subject.toLowerCase().includes(q)
        );
      }
      return true;
    });
  }, [analysis, onlyWithContent, unsignedFilterClass, unsignedSearch]);

  const totalSigned = analysis
    ? analysis.classResults.reduce((s, c) => s + c.signedCount, 0)
    : 0;
  const totalUnsignedWithScore = analysis
    ? analysis.classResults.reduce((s, c) => s + c.unsignedWithScoreCount, 0)
    : 0;
  const activeAnomaliesCount = analysis
    ? analysis.allAnomalies.filter((a) => !a.autoCapped).length
    : 0;

  return (
    <div>
      {errorMsg && (
        <div className="alert-banner alert-error">
          <AlertTriangle size={18} style={{ flexShrink: 0, marginTop: 2 }} />
          <div>{errorMsg}</div>
        </div>
      )}

      {/* Step 1: 1-Click K12 Collector Box */}
      <section className="card collector-card">
        <div className="collector-head">
          <div>
            <span className="step-badge">Bước 1 · Thu thập 37 lớp trong 10 giây</span>
            <h2>Công cụ lấy Sổ đầu bài 1-Click ngay trên trang K12Online</h2>
            <p className="subtitle">
              Vì K12Online yêu cầu đăng nhập, thầy/cô chạy nút dưới đây ngay trên tab K12Online để tự động đọc từng tiết của cả 37 lớp (tách chuẩn tiết <b>GVBM đã ký</b> vs <b>đã nhận xét nhưng chưa ký</b>).
            </p>
          </div>
          <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
            <a
              href={K12_LOGBOOK_URL}
              target="_blank"
              rel="noreferrer"
              className="btn btn-outline btn-sm"
            >
              <ExternalLink size={15} />
              Mở trang Ký chốt Sổ đầu bài K12
            </a>
            <button type="button" className="btn btn-outline btn-sm" onClick={handleLoadSample}>
              <FlaskConical size={15} />
              Chạy thử dữ liệu mẫu
            </button>
          </div>
        </div>

        <div className="collector-methods">
          <div className="collector-method-box">
            <div className="method-title">
              <Bookmark size={16} color="#2563eb" />
              Cách 1 (Khuyên dùng · 1-Click): Bookmarklet trên thanh dấu trang
            </div>
            <p>
              Kéo nút màu xanh bên dưới lên <b>Thanh dấu trang (Bookmarks Bar)</b> của Edge/Chrome (bấm <code>Ctrl+Shift+B</code> nếu chưa thấy thanh). Sau này chỉ cần mở trang K12Online → bấm vào dấu trang đó!
            </p>
            <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap' }}>
              <a
                ref={bookmarkletAnchorRef}
                className="btn btn-primary btn-sm bookmarklet-pill"
                onClick={(e) => {
                  e.preventDefault();
                  alert(
                    'Hãy KÉO nút này thả lên thanh Dấu trang (Bookmarks Bar) của trình duyệt, sau đó sang tab K12Online và bấm vào nó!'
                  );
                }}
              >
                <Sparkles size={15} />
                Lấy Sổ Đầu Bài K12 (Kéo lên thanh dấu trang)
              </a>
            </div>
          </div>

          <div className="collector-method-box">
            <div className="method-title">
              <ClipboardCopy size={16} color="#0d9488" />
              Cách 2: Copy mã Script chạy nhanh trong Console (F12)
            </div>
            <p>
              Ở tab K12Online → bấm <code>F12</code> → chọn tab <b>Console</b> → gõ <code>allow pasting</code> (nếu được hỏi) → dán mã vừa copy rồi nhấn <code>Enter</code>.
            </p>
            <button type="button" className="btn btn-outline btn-sm" onClick={handleCopyCollectorScript}>
              {copiedScript ? <Check size={15} color="#16a34a" /> : <ClipboardCopy size={15} />}
              {copiedScript ? 'Đã copy mã Script!' : 'Copy mã Script lấy 37 lớp'}
            </button>
          </div>
        </div>
      </section>

      {/* Step 2: Upload collected JSON + Optional cross-check Excels */}
      <div className="upload-grid">
        <section className="card upload-card">
          <div className="upload-card-head">
            <div>
              <span className="step-badge">Bước 2 · Dữ liệu chi tiết từng tiết</span>
              <h2>Tải file JSON Sổ đầu bài (từ công cụ 1-Click)</h2>
              <p className="subtitle">
                File <code>SoDauBai_Tuan_XX.json</code> vừa tải về từ trang K12Online
              </p>
            </div>
            {logbookPayload && <CheckCircle2 size={22} color="#16a34a" />}
          </div>

          <input
            ref={jsonInputRef}
            type="file"
            accept=".json,application/json"
            style={{ display: 'none' }}
            onChange={(e) => {
              handleJsonFile(e.target.files?.[0]);
              e.target.value = '';
            }}
          />

          <div
            className={`dropzone ${logbookPayload ? 'loaded' : ''}`}
            onClick={() => jsonInputRef.current?.click()}
            onDragOver={(e) => e.preventDefault()}
            onDrop={(e) => {
              e.preventDefault();
              handleJsonFile(e.dataTransfer.files?.[0]);
            }}
          >
            <div className="dropzone-main">
              <Upload size={18} />
              <span>
                {logbookFileName || 'Chọn hoặc kéo thả file SoDauBai_Tuan_XX.json vào đây'}
              </span>
            </div>
            <div className="dropzone-hint">
              Hoặc dùng nút dán JSON trực tiếp nếu thầy/cô chọn Copy JSON trên K12
            </div>
          </div>

          <div className="file-meta">
            <button
              type="button"
              className="btn btn-outline btn-sm"
              onClick={() => setShowPasteModal(true)}
            >
              Dán JSON trực tiếp
            </button>
            {logbookPayload && (
              <>
                <span className="meta-pill ok">{logbookPayload.classes.length} lớp</span>
                {logbookPayload.weekLabel && (
                  <span className="meta-pill">{logbookPayload.weekLabel}</span>
                )}
              </>
            )}
          </div>
        </section>

        <section className="card upload-card">
          <div className="upload-card-head">
            <div>
              <span className="step-badge">Tùy chọn · Đối chiếu thêm Excel K12</span>
              <h2>File Thống kê Lớp &amp; Giáo viên theo tuần (.xlsx/.csv)</h2>
              <p className="subtitle">
                Không bắt buộc — dùng để so sánh chênh lệch giữa báo cáo gốc K12 và điểm thực tế đã ký
              </p>
            </div>
          </div>

          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: 10 }}>
            <div>
              <input
                ref={classSummaryRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                style={{ display: 'none' }}
                onChange={(e) => {
                  handleClassSummaryFile(e.target.files?.[0]);
                  e.target.value = '';
                }}
              />
              <button
                type="button"
                className="btn btn-outline btn-sm"
                style={{ width: '100%', justifyContent: 'center' }}
                onClick={() => classSummaryRef.current?.click()}
              >
                <FileSpreadsheet size={15} />
                {classSummaryFileName ? 'Đã tải TK Lớp' : 'Tải file TK Lớp'}
              </button>
            </div>

            <div>
              <input
                ref={teacherSummaryRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                style={{ display: 'none' }}
                onChange={(e) => {
                  handleTeacherSummaryFile(e.target.files?.[0]);
                  e.target.value = '';
                }}
              />
              <button
                type="button"
                className="btn btn-outline btn-sm"
                style={{ width: '100%', justifyContent: 'center' }}
                onClick={() => teacherSummaryRef.current?.click()}
              >
                <UserCheck size={15} />
                {teacherSummaryFileName ? 'Đã tải TK Giáo viên' : 'Tải file TK Giáo viên'}
              </button>
            </div>
          </div>

          {(classSummaryMap || teacherSummaryList) && (
            <div className="file-meta">
              {classSummaryMap && (
                <span className="meta-pill ok">
                  TK Lớp: {Object.keys(classSummaryMap).length} lớp
                </span>
              )}
              {teacherSummaryList && (
                <span className="meta-pill ok">
                  TK Giáo viên: {teacherSummaryList.length} GV
                </span>
              )}
            </div>
          )}

          {/* Scoring Rules Controls */}
          <div className="rule-inline-box">
            <div style={{ display: 'flex', alignItems: 'center', gap: 8, marginBottom: 6 }}>
              <span style={{ fontSize: '0.82rem', fontWeight: 600 }}>Điểm tối đa mỗi tiết:</span>
              <input
                type="number"
                value={maxScorePerPeriod}
                onChange={(e) => setMaxScorePerPeriod(e.target.value)}
                style={{
                  width: 68,
                  padding: '3px 7px',
                  borderRadius: 6,
                  border: '1px solid #cbd5e1',
                  fontSize: '0.82rem',
                }}
              />
            </div>
            <label className="checkbox-row" style={{ marginBottom: 4 }}>
              <input
                type="checkbox"
                checked={autoCapOverMax}
                onChange={(e) => setAutoCapOverMax(e.target.checked)}
              />
              <span>Tự động giới hạn điểm &gt; {maxScorePerPeriod} về {maxScorePerPeriod} (nếu tắt: báo đỏ để sửa tay)</span>
            </label>
            <label className="checkbox-row">
              <input
                type="checkbox"
                checked={tieBreakBySignedCount}
                onChange={(e) => setTieBreakBySignedCount(e.target.checked)}
              />
              <span>Nếu bằng Điểm TB, ưu tiên lớp có nhiều tiết đã ký hơn (bỏ chọn = đồng hạng)</span>
            </label>
          </div>
        </section>
      </div>

      {/* Results Area */}
      {!analysis ? (
        <div className="card empty-state">
          <Award size={44} color="#94a3b8" />
          <h3>Chưa có dữ liệu Sổ đầu bài</h3>
          <p style={{ maxWidth: 560, margin: '0 auto 14px', fontSize: '0.9rem' }}>
            Hãy chạy công cụ 1-Click trên tab K12Online để tải file <code>SoDauBai_Tuan_XX.json</code> về rồi kéo thả vào ô bên trên, hoặc bấm <b>Chạy thử dữ liệu mẫu</b> để xem trước cách xếp hạng.
          </p>
        </div>
      ) : (
        <>
          {/* Clear Time / School Year / Semester / Week Banner */}
          <div className="card" style={{ padding: '12px 18px', marginBottom: 14, background: '#eff6ff', borderColor: '#bfdbfe' }}>
            <div style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', gap: 14, fontSize: '0.88rem', color: '#1e3a8a' }}>
              <span>
                <b>Năm học:</b> {analysis.schoolYear || 'Chưa rõ'}
              </span>
              <span>·</span>
              <span>
                <b>Học kì:</b> {analysis.semester || 'Chưa rõ'}
              </span>
              <span>·</span>
              <span>
                <b>Tuần:</b> {analysis.weekLabel || (analysis.week ? `Tuần ${analysis.week}` : 'Chưa rõ')}
              </span>
              {analysis.dateRange && (
                <>
                  <span>·</span>
                  <span>
                    <b>Ngày học:</b> {analysis.dateRange}
                  </span>
                </>
              )}
              {analysis.exportedAt && (
                <>
                  <span>·</span>
                  <span>
                    <b>Thời gian quét:</b> {formatVnTime(analysis.exportedAt)}
                  </span>
                </>
              )}
            </div>
          </div>

          {/* KPIs */}
          <div className="kpi-grid">
            <div className="kpi-card">
              <div className="kpi-label">Tổng số lớp</div>
              <div className="kpi-value">{analysis.classResults.length}</div>
              <div className="kpi-sub">
                K10: {analysis.rankingsByGrade['10'].length} · K11: {analysis.rankingsByGrade['11'].length} · K12: {analysis.rankingsByGrade['12'].length}
              </div>
            </div>

            <div className="kpi-card">
              <div className="kpi-label">Tiết GVBM đã ký</div>
              <div className="kpi-value" style={{ color: '#15803d' }}>
                {totalSigned}
              </div>
              <div className="kpi-sub">Được tính vào Điểm TB thi đua</div>
            </div>

            <div className="kpi-card">
              <div className="kpi-label">Có điểm nhưng chưa ký</div>
              <div className="kpi-value" style={{ color: totalUnsignedWithScore > 0 ? '#d97706' : '#16a34a' }}>
                {totalUnsignedWithScore}
              </div>
              <div className="kpi-sub">Đã loại khỏi điểm xếp hạng (K12 cộng nhầm!)</div>
            </div>

            <div className="kpi-card">
              <div className="kpi-label">Tiết bất thường</div>
              <div className="kpi-value" style={{ color: activeAnomaliesCount > 0 ? '#dc2626' : '#16a34a' }}>
                {activeAnomaliesCount}
              </div>
              <div className="kpi-sub">Điểm &gt; {maxScorePerPeriod} hoặc đã ký thiếu điểm</div>
            </div>

            <div className="kpi-card" style={{ display: 'flex', flexDirection: 'column', gap: 6, justifyContent: 'center' }}>
              <button type="button" className="btn btn-success btn-sm" style={{ justifyContent: 'center' }} onClick={handleExportExcel}>
                <Download size={15} />
                Xuất Excel Xếp hạng
              </button>
              <button type="button" className="btn btn-primary btn-sm" style={{ justifyContent: 'center' }} onClick={() => setSubTab('bienban')}>
                <ClipboardList size={15} />
                Báo cáo Sổ đầu bài (GVBM/GVCN)
              </button>
              <button type="button" className="btn btn-outline btn-sm" style={{ justifyContent: 'center' }} onClick={handleExportWrongScores}>
                <FileSpreadsheet size={15} />
                Xuất Excel GV sai điểm
              </button>
            </div>
          </div>

          {/* Holiday Selector Card (positioned right above the 5 tabs so it is always visible) */}
          <div
            className="card"
            style={{
              padding: '12px 18px',
              marginBottom: 14,
              background: '#fff7ed',
              borderColor: '#fed7aa',
              display: 'flex',
              flexWrap: 'wrap',
              alignItems: 'center',
              gap: 8,
            }}
          >
            <span style={{ fontSize: '0.85rem', fontWeight: 700, color: '#9a3412' }}>
              Ngày nghỉ (không tính điểm &amp; không tính ký):
            </span>
            {availableDays.map((d) => {
              const checked = excludedDates.includes(d.key);
              return (
                <label
                  key={d.key}
                  style={{
                    display: 'inline-flex',
                    alignItems: 'center',
                    gap: 5,
                    padding: '4px 10px',
                    borderRadius: 999,
                    fontSize: '0.8rem',
                    fontWeight: 600,
                    cursor: 'pointer',
                    background: checked ? '#dc2626' : '#ffffff',
                    color: checked ? '#ffffff' : '#334155',
                    border: `1px solid ${checked ? '#dc2626' : '#cbd5e1'}`,
                  }}
                >
                  <input
                    type="checkbox"
                    checked={checked}
                    onChange={() =>
                      setExcludedDates((prev) =>
                        prev.includes(d.key)
                          ? prev.filter((x) => x !== d.key)
                          : [...prev, d.key]
                      )
                    }
                  />
                  <span>{d.label}</span>
                </label>
              );
            })}
            <div style={{ display: 'inline-flex', alignItems: 'center', gap: 5 }}>
              <input
                type="text"
                placeholder="Hoặc nhập ngày (vd: 24/11)"
                value={customHolidayInput}
                onChange={(e) => setCustomHolidayInput(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter' && customHolidayInput.trim()) {
                    const v = customHolidayInput.trim();
                    if (!excludedDates.includes(v)) setExcludedDates([...excludedDates, v]);
                    setCustomHolidayInput('');
                  }
                }}
                style={{
                  padding: '4px 9px',
                  borderRadius: 8,
                  border: '1px solid #cbd5e1',
                  fontSize: '0.8rem',
                  width: 170,
                }}
              />
              <button
                type="button"
                className="btn btn-outline btn-sm"
                onClick={() => {
                  const v = customHolidayInput.trim();
                  if (!v) return;
                  if (!excludedDates.includes(v)) setExcludedDates([...excludedDates, v]);
                  setCustomHolidayInput('');
                }}
              >
                + Thêm ngày nghỉ
              </button>
            </div>
            {excludedDates.length > 0 && (
              <button
                type="button"
                className="btn btn-outline btn-sm"
                onClick={() => setExcludedDates([])}
              >
                Bỏ chọn hết ({excludedDates.length})
              </button>
            )}
          </div>

          <section className="card preview-card">
            <div className="preview-toolbar">
              <div className="tabs">
                <button
                  type="button"
                  className={`tab-btn ${subTab === 'rankings' ? 'active' : ''}`}
                  onClick={() => setSubTab('rankings')}
                >
                  <Award size={16} />
                  Bảng Xếp Hạng Khối 10 / 11 / 12
                </button>
                <button
                  type="button"
                  className={`tab-btn ${subTab === 'bienban' ? 'active' : ''}`}
                  onClick={() => setSubTab('bienban')}
                >
                  <ClipboardList size={16} />
                  Xuất Báo cáo Sổ đầu bài (GVBM &amp; GVCN)
                  <span className="tab-count">{bienBanRows.length}</span>
                </button>
                <button
                  type="button"
                  className={`tab-btn ${subTab === 'anomalies' ? 'active' : ''}`}
                  onClick={() => setSubTab('anomalies')}
                >
                  <AlertTriangle size={16} />
                  Tiết bất thường (&gt;{maxScorePerPeriod}đ / thiếu điểm)
                  <span className="tab-count">{analysis.allAnomalies.length}</span>
                </button>
                <button
                  type="button"
                  className={`tab-btn ${subTab === 'unsigned' ? 'active' : ''}`}
                  onClick={() => setSubTab('unsigned')}
                >
                  <FileWarning size={16} />
                  Tiết CHƯA KÝ
                  <span className="tab-count">
                    {analysis.unsignedWithContent.length + analysis.unsignedEmpty.length}
                  </span>
                </button>
                <button
                  type="button"
                  className={`tab-btn ${subTab === 'detail' ? 'active' : ''}`}
                  onClick={() => setSubTab('detail')}
                >
                  <Search size={16} />
                  Chi tiết từng lớp
                </button>
              </div>
            </div>

            {/* Subtab 1: Rankings by Grade */}
            {subTab === 'rankings' && (
              <div className="ranking-grades-wrap">
                {['10', '11', '12'].map((gradeKey) => {
                  const rows = analysis.rankingsByGrade[gradeKey] || [];
                  if (rows.length === 0) return null;
                  return (
                    <div key={gradeKey} className="grade-block">
                      <h3 className="grade-title">Bảng Xếp Hạng Khối {gradeKey} ({rows.length} lớp)</h3>
                      <div style={{ overflowX: 'auto' }}>
                        <table className="warning-table">
                          <thead>
                            <tr>
                              <th style={{ width: 65 }}>Hạng</th>
                              <th>Lớp</th>
                              <th>Tổng tiết</th>
                              <th>Đã ký</th>
                              <th>Có điểm chưa ký (đã loại)</th>
                              <th>Tổng điểm đã ký</th>
                              <th>Điểm TB</th>
                              <th>GVCN chốt tuần</th>
                              <th>Tình trạng</th>
                            </tr>
                          </thead>
                          <tbody>
                            {rows.map((r) => (
                              <tr key={r.normalizedName}>
                                <td>
                                  <span
                                    className={`rank-badge ${
                                      r.rank === 1
                                        ? 'rank-1'
                                        : r.rank === 2
                                        ? 'rank-2'
                                        : r.rank === 3
                                        ? 'rank-3'
                                        : ''
                                    }`}
                                  >
                                    #{r.rank}
                                  </span>
                                </td>
                                <td>
                                  <b>{r.className}</b>
                                </td>
                                <td>{r.totalPeriods}</td>
                                <td>
                                  <b>{r.signedCount}</b> ({r.signedRate}%)
                                </td>
                                <td>
                                  {r.unsignedWithScoreCount > 0 ? (
                                    <span className="badge badge-amber">
                                      {r.unsignedWithScoreCount} tiết (+{r.unsignedWithScoreSum}đ)
                                    </span>
                                  ) : (
                                    '0'
                                  )}
                                </td>
                                <td>
                                  <b>{r.validScoreSum}</b>
                                </td>
                                <td>
                                  <b style={{ fontSize: '0.96rem', color: '#1d4ed8' }}>
                                    {r.avgScoreRounded.toFixed(2)}
                                  </b>
                                </td>
                                <td>{r.gvcnStatus}</td>
                                <td>
                                  {r.anomalyCount > 0 ? (
                                    <button
                                      type="button"
                                      className="badge badge-red"
                                      style={{ cursor: 'pointer', border: '1px solid #fecaca' }}
                                      onClick={() => setSubTab('anomalies')}
                                    >
                                      {r.anomalyCount} tiết lỗi — Sửa
                                    </button>
                                  ) : (
                                    <span style={{ color: '#16a34a', fontWeight: 600 }}>Chuẩn</span>
                                  )}
                                </td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  );
                })}
              </div>
            )}

            {/* Subtab 2: Anomalies */}
            {subTab === 'anomalies' && (
              <div className="warnings-wrap">
                <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', flexWrap: 'wrap', gap: 10, marginBottom: 14 }}>
                  <div style={{ fontSize: '0.86rem', color: '#475569' }}>
                    Danh sách các tiết giáo viên nhập điểm vượt {maxScorePerPeriod}, điểm âm, hoặc đã ký nhưng bỏ trống điểm:
                  </div>
                  <button type="button" className="btn btn-primary btn-sm" onClick={handleExportWrongScores}>
                    <Download size={15} />
                    Xuất Excel GV nhập sai điểm (.xlsx)
                  </button>
                </div>
                {analysis.allAnomalies.length === 0 ? (
                  <div className="empty-state" style={{ padding: '28px 16px' }}>
                    <CheckCircle2 size={38} color="#16a34a" />
                    <h3>Không có tiết nào bị lỗi điểm!</h3>
                    <p>Tất cả tiết đã ký đều có điểm hợp lệ từ 0 đến {maxScorePerPeriod}.</p>
                  </div>
                ) : (
                  <table className="warning-table">
                    <thead>
                      <tr>
                        <th>Lớp</th>
                        <th>Thời điểm</th>
                        <th>Môn / Giáo viên</th>
                        <th>Điểm gốc</th>
                        <th>Lý do</th>
                        <th>Sửa điểm trực tiếp</th>
                      </tr>
                    </thead>
                    <tbody>
                      {analysis.allAnomalies.map((a) => (
                        <tr key={a.entryId}>
                          <td>
                            <b>{a.className}</b>
                          </td>
                          <td>
                            {a.dayLabel} · {a.session} · Tiết {a.period}
                          </td>
                          <td>
                            <div>
                              {a.subject || (
                                <span style={{ color: '#94a3b8', fontStyle: 'italic' }}>
                                  (K12 chưa ghi môn)
                                </span>
                              )}
                            </div>
                            <div style={{ fontSize: '0.76rem', color: '#64748b' }}>{a.teacher}</div>
                          </td>
                          <td>
                            <span className="badge badge-red">
                              {a.rawScore ?? 'Trống'}
                            </span>
                          </td>
                          <td>{a.reason}</td>
                          <td>
                            <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                              <input
                                type="number"
                                style={{
                                  width: 72,
                                  padding: '5px 8px',
                                  borderRadius: 7,
                                  border: '1px solid #cbd5e1',
                                }}
                                value={
                                  Object.prototype.hasOwnProperty.call(scoreOverrides, a.entryId)
                                    ? scoreOverrides[a.entryId]
                                    : a.effectiveScore ?? ''
                                }
                                onChange={(e) =>
                                  setScoreOverrides({
                                    ...scoreOverrides,
                                    [a.entryId]: e.target.value,
                                  })
                                }
                              />
                              <button
                                type="button"
                                className="btn btn-outline btn-sm"
                                onClick={() =>
                                  setScoreOverrides({
                                    ...scoreOverrides,
                                    [a.entryId]: maxScorePerPeriod,
                                  })
                                }
                              >
                                Đặt = {maxScorePerPeriod}
                              </button>
                            </div>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </div>
            )}

            {/* Subtab 3: Unsigned Periods */}
            {subTab === 'unsigned' && (
              <div className="warnings-wrap">
                <div className="filter-controls" style={{ marginBottom: 14 }}>
                  <select
                    className="filter-select"
                    value={unsignedFilterClass}
                    onChange={(e) => setUnsignedFilterClass(e.target.value)}
                  >
                    <option value="ALL">Tất cả các lớp ({analysis.classResults.length})</option>
                    {analysis.classResults.map((c) => (
                      <option key={c.normalizedName} value={c.normalizedName}>
                        {c.className}
                      </option>
                    ))}
                  </select>
                  <input
                    type="text"
                    className="search-input"
                    placeholder="Tìm tên giáo viên, môn, lớp..."
                    value={unsignedSearch}
                    onChange={(e) => setUnsignedSearch(e.target.value)}
                  />
                  <label className="checkbox-row" style={{ alignItems: 'center' }}>
                    <input
                      type="checkbox"
                      checked={onlyWithContent}
                      onChange={(e) => setOnlyWithContent(e.target.checked)}
                    />
                    <span>Chỉ hiện tiết đã nhập điểm/nhận xét nhưng quên ký</span>
                  </label>
                </div>

                {filteredUnsignedList.length === 0 ? (
                  <div className="empty-state" style={{ padding: '24px' }}>
                    <CheckCircle2 size={34} color="#16a34a" />
                    <h3>Không có tiết nào khớp bộ lọc</h3>
                  </div>
                ) : (
                  <table className="warning-table">
                    <thead>
                      <tr>
                        <th>Lớp</th>
                        <th>Thời điểm</th>
                        <th>Môn học</th>
                        <th>Giáo viên</th>
                        <th>Điểm nhập</th>
                        <th>Trạng thái</th>
                      </tr>
                    </thead>
                    <tbody>
                      {filteredUnsignedList.map((u) => (
                        <tr key={u.entryId}>
                          <td>
                            <b>{u.className}</b>
                          </td>
                          <td>
                            {u.dayLabel} · {u.session} · Tiết {u.period}
                          </td>
                          <td>
                            {u.subject || (
                              <span style={{ color: '#94a3b8', fontStyle: 'italic' }}>
                                (K12 chưa ghi môn)
                              </span>
                            )}
                          </td>
                          <td>{u.teacher || '—'}</td>
                          <td>
                            {u.score !== null ? <b>{u.score}</b> : '—'}
                          </td>
                          <td>
                            <span
                              className={`badge ${
                                u.score !== null ? 'badge-amber' : 'badge-red'
                              }`}
                            >
                              {u.statusLabel}
                            </span>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </div>
            )}

            {/* Subtab 4: Detail per class */}
            {subTab === 'detail' && (
              <div className="class-view-wrap">
                <div className="class-pills">
                  {analysis.classResults.map((c) => (
                    <button
                      key={c.normalizedName}
                      type="button"
                      className={`class-pill ${
                        activeDetailClass?.normalizedName === c.normalizedName ? 'active' : ''
                      }`}
                      onClick={() => setSelectedDetailClass(c.normalizedName)}
                    >
                      {c.className}
                    </button>
                  ))}
                </div>

                {activeDetailClass && (
                  <div>
                    <div style={{ marginBottom: 10, fontSize: '0.88rem', color: '#475569' }}>
                      Lớp <b>{activeDetailClass.className}</b> · Đã ký:{' '}
                      <b>
                        {activeDetailClass.signedCount}/{activeDetailClass.totalPeriods}
                      </b>{' '}
                      · Tổng điểm hợp lệ: <b>{activeDetailClass.validScoreSum}</b> · Điểm TB:{' '}
                      <b style={{ color: '#1d4ed8' }}>{activeDetailClass.avgScoreRounded.toFixed(2)}</b>
                    </div>
                    <table className="warning-table">
                      <thead>
                        <tr>
                          <th>Thứ</th>
                          <th>Buổi</th>
                          <th>Tiết</th>
                          <th>Trạng thái</th>
                          <th>Môn học</th>
                          <th>Giáo viên</th>
                          <th>Điểm</th>
                          <th>Nhận xét</th>
                        </tr>
                      </thead>
                      <tbody>
                        {activeDetailClass.entries.map((e, i) => (
                          <tr
                            key={i}
                            style={e.isHoliday ? { background: '#f8fafc', opacity: 0.55 } : undefined}
                          >
                            <td>{e.dayLabel}</td>
                            <td>{e.session}</td>
                            <td>{e.period}</td>
                            <td>
                              {e.isHoliday ? (
                                <span
                                  className="badge"
                                  style={{ background: '#e2e8f0', color: '#475569' }}
                                >
                                  Ngày nghỉ (không tính)
                                </span>
                              ) : e.signed ? (
                                <span
                                  className="badge"
                                  style={{ background: '#f0fdf4', color: '#166534', border: '1px solid #bbf7d0' }}
                                >
                                  GVBM đã ký
                                </span>
                              ) : (
                                <span className="badge badge-amber">Chưa ký</span>
                              )}
                            </td>
                            <td>
                              {e.subject || (
                                <span style={{ color: '#94a3b8', fontStyle: 'italic' }}>
                                  (K12 chưa ghi môn)
                                </span>
                              )}
                            </td>
                            <td>{e.teacher}</td>
                            <td>
                              <b>{e.score ?? '—'}</b>
                            </td>
                            <td>{e.comment || '—'}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                )}
              </div>
            )}

            {/* Subtab 5: Bien Ban Kiem Tra (GVBM & GVCN) */}
            {subTab === 'bienban' && (
              <div className="warnings-wrap">
                <div
                  className="rule-box"
                  style={{
                    marginBottom: 16,
                    display: 'flex',
                    flexWrap: 'wrap',
                    alignItems: 'center',
                    justifyContent: 'space-between',
                    gap: 12,
                  }}
                >
                  <div>
                    <h3 style={{ marginBottom: 4 }}>
                      Xuất Biên bản Kiểm tra Sổ đầu bài (Cột GVBM &amp; GVCN)
                    </h3>
                    <p style={{ margin: 0 }}>
                      {bienBanTemplate ? (
                        <>
                          Đang dùng file mẫu của thầy/cô: <b>{bienBanFileName}</b> ({bienBanTemplate.teachers.length} GV). Khi xuất <b>Tuần {targetBienBanWeek}</b>, các tuần khác trong file vẫn được giữ nguyên!
                        </>
                      ) : (
                        <>
                          Đang dùng danh sách mặc định <b>70 GV-NV Trường THPT Đa Phước</b> (hoặc tải file Excel Biên bản của các tuần trước lên để ghi nối tiếp vào Tuần tiếp theo).
                        </>
                      )}
                    </p>
                  </div>

                  <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap', alignItems: 'center' }}>
                    <input
                      ref={bienBanInputRef}
                      type="file"
                      accept=".xlsx,.xls"
                      style={{ display: 'none' }}
                      onChange={(e) => {
                        handleBienBanUpload(e.target.files?.[0]);
                        e.target.value = '';
                      }}
                    />
                    <button
                      type="button"
                      className="btn btn-outline btn-sm"
                      onClick={() => bienBanInputRef.current?.click()}
                    >
                      <Upload size={15} />
                      {bienBanTemplate ? 'Đổi file Biên bản (.xlsx)' : 'Tải file Biên bản cũ lên (.xlsx)'}
                    </button>
                    {bienBanTemplate && (
                      <button
                        type="button"
                        className="btn btn-outline btn-sm"
                        onClick={() => {
                          setBienBanTemplate(null);
                          setBienBanFileName('');
                        }}
                      >
                        Dùng mẫu mặc định
                      </button>
                    )}
                    <button
                      type="button"
                      className="btn btn-success btn-sm"
                      onClick={handleExportBienBan}
                      disabled={isExportingBienBan}
                    >
                      <Download size={15} />
                      {isExportingBienBan
                        ? 'Đang xuất...'
                        : `Xuất Excel Biên bản Tuần ${targetBienBanWeek} (.xlsx)`}
                    </button>
                  </div>
                </div>

                {/* Controls & Preview filters */}
                <div className="filter-controls" style={{ marginBottom: 14 }}>
                  <div style={{ display: 'flex', alignItems: 'center', gap: 6 }}>
                    <span style={{ fontSize: '0.84rem', fontWeight: 600 }}>Điền vào cột:</span>
                    <select
                      className="filter-select"
                      value={targetBienBanWeek}
                      onChange={(e) => setBienBanWeek(e.target.value)}
                    >
                      {bienBanWeekChoices.map((w) => (
                        <option key={w} value={w}>
                          Tuần {w}
                        </option>
                      ))}
                    </select>
                  </div>

                  <select
                    className="filter-select"
                    value={bienBanFilter}
                    onChange={(e) => setBienBanFilter(e.target.value)}
                  >
                    <option value="ALL">Tất cả giáo viên ({bienBanRows.length})</option>
                    <option value="NOT_FULL">
                      GVBM chưa đầy đủ ({bienBanRows.filter((r) => r.gvbmText !== 'Đầy đủ').length})
                    </option>
                    <option value="GVCN_UNSIGNED">
                      GVCN chưa ký ({bienBanRows.filter((r) => r.gvcnText === 'Chưa ký').length})
                    </option>
                  </select>

                  <input
                    type="text"
                    className="search-input"
                    placeholder="Tìm tên giáo viên hoặc lớp CN..."
                    value={bienBanSearch}
                    onChange={(e) => setBienBanSearch(e.target.value)}
                  />
                </div>

                <div style={{ overflowX: 'auto' }}>
                  <table className="warning-table">
                    <thead>
                      <tr>
                        <th style={{ width: 55 }}>STT</th>
                        <th>Họ và tên GV-NV</th>
                        <th style={{ width: 85 }}>GVCN</th>
                        <th>Cột GVBM (Tuần {targetBienBanWeek})</th>
                        <th style={{ width: 120 }}>Cột GVCN (Tuần {targetBienBanWeek})</th>
                      </tr>
                    </thead>
                    <tbody>
                      {filteredBienBanRows.map((r) => (
                        <tr key={`${r.stt}-${r.name}`}>
                          <td>{r.stt}</td>
                          <td>
                            <b>{r.name}</b>
                          </td>
                          <td>{r.gvcnClass || ''}</td>
                          <td>
                            {r.gvbmText === 'Đầy đủ' ? (
                              <span style={{ color: '#16a34a', fontWeight: 600 }}>Đầy đủ</span>
                            ) : (
                              <span className="badge badge-amber" style={{ whiteSpace: 'normal', textAlign: 'left', borderRadius: 8, padding: '4px 9px' }}>
                                {r.gvbmText}
                              </span>
                            )}
                          </td>
                          <td>
                            {!r.gvcnText ? (
                              ''
                            ) : r.gvcnText === 'Đầy đủ' ? (
                              <span style={{ color: '#16a34a', fontWeight: 600 }}>Đầy đủ</span>
                            ) : (
                              <span className="badge badge-red">{r.gvcnText}</span>
                            )}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}
          </section>
        </>
      )}

      {/* Paste JSON Modal */}
      {showPasteModal && (
        <div className="modal-backdrop" onClick={() => setShowPasteModal(false)}>
          <div className="modal-card" style={{ maxWidth: 560 }} onClick={(e) => e.stopPropagation()}>
            <h3>Dán dữ liệu JSON Sổ đầu bài</h3>
            <div className="modal-meta">
              Dán chuỗi JSON đã copy từ công cụ thu thập 1-Click trên K12Online:
            </div>
            <textarea
              rows={8}
              style={{
                width: '100%',
                padding: 10,
                borderRadius: 8,
                border: '1px solid #cbd5e1',
                fontFamily: 'monospace',
                fontSize: '0.8rem',
                marginBottom: 12,
              }}
              value={pasteText}
              onChange={(e) => setPasteText(e.target.value)}
              placeholder='{"source":"k12online-collector-v1","classes":[...]}'
            />
            <div className="modal-actions">
              <button type="button" className="btn btn-outline" onClick={() => setShowPasteModal(false)}>
                Hủy
              </button>
              <button
                type="button"
                className="btn btn-primary"
                onClick={() => {
                  loadJsonPayload(pasteText, 'Dữ liệu JSON dán trực tiếp');
                  setShowPasteModal(false);
                  setPasteText('');
                }}
              >
                Nạp dữ liệu
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
