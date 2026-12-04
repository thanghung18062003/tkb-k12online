import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  Bookmark,
  Check,
  CheckCircle2,
  ClipboardCopy,
  Download,
  ExternalLink,
  FileSpreadsheet,
  FlaskConical,
  FolderOpen,
  RotateCcw,
  Search,
  Sparkles,
  Upload,
} from 'lucide-react';
import {
  buildOutputFileName,
  exportAllFilledK12Zip,
  exportFilledK12Xlsx,
  matchK12WithSmas,
  parseK12GradeFiles,
  parseSmasWorkbooks,
} from '../utils/gradeImporter.js';
import {
  getK12GradeBookmarkletHref,
  getK12GradeCollectorCode,
} from '../utils/k12GradeCollectorScript.js';
import { createSampleGradeDatasets } from '../utils/gradeSample.js';

const K12_GRADE_URL =
  'https://hcm.k12online.vn/79000807/page/Software/School/Learning/Admin/TrainingAccount/detail?&hideInModule=0&isDisplayedInModule=0&isModuleRootMenu=0&showWhenHaveChild=0&targetBlank=0';

function triggerDownloadBytes(bytes, filename, mimeType) {
  const blob = new Blob([bytes], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

export default function GradeImporterView() {
  const [k12Templates, setK12Templates] = useState([]);
  const [k12SourceLabel, setK12SourceLabel] = useState('');
  const [smasData, setSmasData] = useState(null);
  const [smasSourceLabel, setSmasSourceLabel] = useState('');

  const [errorMsg, setErrorMsg] = useState('');
  const [copiedScript, setCopiedScript] = useState(false);
  const [isLoadingSample, setIsLoadingSample] = useState(false);
  const [isExporting, setIsExporting] = useState(false);
  const [isParsingK12, setIsParsingK12] = useState(false);
  const [isParsingSmas, setIsParsingSmas] = useState(false);

  // Import column options
  const [includeTX, setIncludeTX] = useState(true);
  const [includeGK, setIncludeGK] = useState(true);
  const [includeCK, setIncludeCK] = useState(true);
  const [includeTB, setIncludeTB] = useState(false);
  const [includeNhanXet, setIncludeNhanXet] = useState(false);
  const [overwriteExisting, setOverwriteExisting] = useState(false);
  const [onlyExportMatched, setOnlyExportMatched] = useState(true);
  const [skipLegacyDuplicateSubjects, setSkipLegacyDuplicateSubjects] = useState(true);

  // Manual overrides
  const [classOverrides, setClassOverrides] = useState({});
  const [subjectOverrides, setSubjectOverrides] = useState({});
  const [studentOverrides, setStudentOverrides] = useState({});

  // View state
  const [subTab, setSubTab] = useState('files'); // 'files' | 'detail' | 'warnings'
  const [gradeFilter, setGradeFilter] = useState('ALL');
  const [searchQuery, setSearchQuery] = useState('');
  const [onlyWarnings, setOnlyWarnings] = useState(false);
  const [selectedFileId, setSelectedFileId] = useState('');

  const k12InputRef = useRef(null);
  const k12FolderRef = useRef(null);
  const smasInputRef = useRef(null);
  const smasFolderRef = useRef(null);
  const bookmarkletAnchorRef = useRef(null);

  useEffect(() => {
    if (bookmarkletAnchorRef.current) {
      bookmarkletAnchorRef.current.href = getK12GradeBookmarkletHref();
    }
    [k12FolderRef.current, smasFolderRef.current].forEach((inp) => {
      if (inp) {
        inp.setAttribute('webkitdirectory', '');
        inp.setAttribute('directory', '');
      }
    });
  }, []);

  const extractFilesFromDrop = async (dataTransfer) => {
    const items = Array.from(dataTransfer?.items || []);
    const entries = items
      .map((it) => (typeof it.webkitGetAsEntry === 'function' ? it.webkitGetAsEntry() : null))
      .filter(Boolean);

    if (entries.length === 0) {
      return Array.from(dataTransfer?.files || []);
    }

    const collected = [];
    const readAllEntries = (dirReader) =>
      new Promise((resolve) => {
        const all = [];
        const step = () => {
          dirReader.readEntries(
            (batch) => {
              if (!batch || batch.length === 0) resolve(all);
              else {
                all.push(...batch);
                step();
              }
            },
            () => resolve(all)
          );
        };
        step();
      });

    const walkEntry = async (entry) => {
      if (entry.isFile) {
        const file = await new Promise((res) => entry.file(res, () => res(null)));
        if (file) collected.push(file);
      } else if (entry.isDirectory) {
        const sub = await readAllEntries(entry.createReader());
        for (const child of sub) await walkEntry(child);
      }
    };

    for (const ent of entries) await walkEntry(ent);
    return collected;
  };

  const readFileListToInputs = async (fileList, allowedRe) => {
    const arr = Array.from(fileList || []).filter((f) =>
      !allowedRe || allowedRe.test(f.name || '')
    );
    return Promise.all(
      arr.map(async (f) => ({
        name: f.webkitRelativePath || f.name,
        buffer: new Uint8Array(await f.arrayBuffer()),
      }))
    );
  };

  const handleK12Files = async (fileList, labelOverride = '') => {
    const arr = Array.from(fileList || []).filter((f) => /\.(zip|xlsx|xls|csv)$/i.test(f.name || ''));
    if (arr.length === 0) {
      setErrorMsg('Không tìm thấy file .zip hoặc Excel (.xlsx, .xls, .csv) nào trong thư mục đã chọn.');
      return;
    }
    setErrorMsg('');
    setIsParsingK12(true);
    try {
      const inputs = await readFileListToInputs(arr);
      const parsed = await parseK12GradeFiles(inputs);
      if (parsed.length === 0) {
        throw new Error('Không đọc được bảng điểm mẫu K12 nào (cần có cột "Họ và tên", "TX1", "STT").');
      }
      setK12Templates(parsed);
      const folderRoot = arr[0]?.webkitRelativePath ? arr[0].webkitRelativePath.split('/')[0] : '';
      setK12SourceLabel(
        labelOverride ||
          (folderRoot ? `Thư mục "${folderRoot}" (${arr.length} file)` : arr.length === 1 ? arr[0].name : `${arr.length} file K12`)
      );
      setSelectedFileId(parsed[0].id);
      setClassOverrides({});
      setSubjectOverrides({});
      setStudentOverrides({});
    } catch (err) {
      setErrorMsg(`Lỗi đọc file mẫu K12: ${err.message}`);
    } finally {
      setIsParsingK12(false);
    }
  };

  const handleSmasFiles = async (fileList, labelOverride = '') => {
    const arr = Array.from(fileList || []).filter((f) => /\.(zip|xlsx|xls)$/i.test(f.name || ''));
    if (arr.length === 0) {
      setErrorMsg('Không tìm thấy file .zip hoặc Excel (.xlsx, .xls) nào trong thư mục SMAS đã chọn.');
      return;
    }
    setErrorMsg('');
    setIsParsingSmas(true);
    try {
      const inputs = await readFileListToInputs(arr);
      const parsed = await parseSmasWorkbooks(inputs);
      if (parsed.sheets.length === 0) {
        throw new Error('Không tìm thấy bảng điểm SMAS hợp lệ trong các file vừa chọn.');
      }
      setSmasData(parsed);
      const folderRoot = arr[0]?.webkitRelativePath ? arr[0].webkitRelativePath.split('/')[0] : '';
      setSmasSourceLabel(
        labelOverride ||
          (folderRoot ? `Thư mục "${folderRoot}" (${arr.length} file)` : arr.length === 1 ? arr[0].name : `${arr.length} file SMAS`)
      );
      setStudentOverrides({});
    } catch (err) {
      setErrorMsg(`Lỗi đọc bảng điểm SMAS: ${err.message}`);
    } finally {
      setIsParsingSmas(false);
    }
  };

  const handleLoadSample = async () => {
    setErrorMsg('');
    setIsLoadingSample(true);
    try {
      const { k12ZipBytes, smasZipBytes } = await createSampleGradeDatasets();
      const [parsedK12, parsedSmas] = await Promise.all([
        parseK12GradeFiles([{ name: 'K12_Mau_BangDiem_Sample.zip', buffer: k12ZipBytes }]),
        parseSmasWorkbooks([{ name: 'BangDiem_SMAS_Sample.zip', buffer: smasZipBytes }]),
      ]);
      setK12Templates(parsedK12);
      setK12SourceLabel('K12_Mau_BangDiem_Sample.zip (Dữ liệu mẫu)');
      setSmasData(parsedSmas);
      setSmasSourceLabel('BangDiem_SMAS_Sample.zip (Dữ liệu mẫu)');
      setSelectedFileId(parsedK12[0]?.id || '');
      setClassOverrides({});
      setSubjectOverrides({});
      setStudentOverrides({});
    } catch (err) {
      setErrorMsg(`Không thể tạo dữ liệu mẫu: ${err.message}`);
    } finally {
      setIsLoadingSample(false);
    }
  };

  const handleCopyScript = async () => {
    await navigator.clipboard.writeText(getK12GradeCollectorCode());
    setCopiedScript(true);
    setTimeout(() => setCopiedScript(false), 2500);
  };

  const activeK12Templates = useMemo(() => {
    if (!skipLegacyDuplicateSubjects || k12Templates.length === 0) return k12Templates;
    const byClass = new Map();
    for (const t of k12Templates) {
      const cls = t.detectedClassName || '';
      if (!byClass.has(cls)) byClass.set(cls, new Set());
      byClass.get(cls).add((t.detectedSubjectName || '').trim().toLowerCase());
    }
    return k12Templates.filter((t) => {
      const cls = t.detectedClassName || '';
      const subj = (t.detectedSubjectName || '').trim().toLowerCase();
      const set = byClass.get(cls);
      if (!set) return true;
      if (subj === 'thể dục' && set.has('giáo dục thể chất')) return false;
      if (subj === 'tiếng anh' && set.has('ngoại ngữ')) return false;
      return true;
    });
  }, [k12Templates, skipLegacyDuplicateSubjects]);

  const mergeResult = useMemo(() => {
    if (activeK12Templates.length === 0) return null;
    return matchK12WithSmas({
      k12Templates: activeK12Templates,
      smasData,
      options: {
        includeTX,
        includeGK,
        includeCK,
        includeTB,
        includeNhanXet,
        overwriteExisting,
      },
      subjectOverrides,
      classOverrides,
      studentOverrides,
    });
  }, [
    activeK12Templates,
    smasData,
    includeTX,
    includeGK,
    includeCK,
    includeTB,
    includeNhanXet,
    overwriteExisting,
    subjectOverrides,
    classOverrides,
    studentOverrides,
  ]);

  const availableSmasClasses = useMemo(() => {
    if (!smasData) return [];
    return Object.keys(smasData.classesByNorm).sort((a, b) => a.localeCompare(b, 'vi', { numeric: true }));
  }, [smasData]);

  const availableSmasSubjects = useMemo(() => {
    if (!smasData) return [];
    return [...smasData.subjects].sort((a, b) => a.name.localeCompare(b.name, 'vi'));
  }, [smasData]);

  const filteredFiles = useMemo(() => {
    if (!mergeResult) return [];
    return mergeResult.files.filter((f) => {
      if (gradeFilter !== 'ALL' && !f.resolvedClass.startsWith(gradeFilter)) return false;
      if (onlyWarnings && f.warnings.length === 0) return false;
      if (searchQuery.trim()) {
        const q = searchQuery.trim().toLowerCase();
        const hay = `${f.resolvedClass} ${f.resolvedSubjectName} ${f.template.fileName}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [mergeResult, gradeFilter, onlyWarnings, searchQuery]);

  const activeDetailFile = useMemo(() => {
    if (!mergeResult || mergeResult.files.length === 0) return null;
    return (
      mergeResult.files.find((f) => f.template.id === selectedFileId) ||
      mergeResult.files[0]
    );
  }, [mergeResult, selectedFileId]);

  const allWarnings = useMemo(() => {
    if (!mergeResult) return [];
    const out = [];
    for (const f of mergeResult.files) {
      for (const w of f.warnings) {
        out.push({
          ...w,
          fileId: f.template.id,
          fileName: f.template.fileName,
          className: f.resolvedClass || '—',
          subjectName: f.resolvedSubjectName || '—',
        });
      }
    }
    return out;
  }, [mergeResult]);

  const handleExportSingle = async (fileRes) => {
    setIsExporting(true);
    setErrorMsg('');
    try {
      const bytes = await exportFilledK12Xlsx(fileRes);
      triggerDownloadBytes(
        bytes,
        buildOutputFileName(fileRes),
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );
    } catch (err) {
      setErrorMsg(`Lỗi xuất file ${fileRes.template.fileName}: ${err.message}`);
    } finally {
      setIsExporting(false);
    }
  };

  const exportTargetFiles = useMemo(() => {
    if (!mergeResult) return [];
    if (onlyExportMatched && smasData) {
      const matched = mergeResult.files.filter((f) => Boolean(f.smasSheet));
      if (matched.length > 0) return matched;
    }
    return mergeResult.files;
  }, [mergeResult, onlyExportMatched, smasData]);

  const handleExportAll = async () => {
    if (exportTargetFiles.length === 0) return;
    setIsExporting(true);
    setErrorMsg('');
    try {
      if (exportTargetFiles.length === 1) {
        const single = exportTargetFiles[0];
        const bytes = await exportFilledK12Xlsx(single);
        triggerDownloadBytes(
          bytes,
          buildOutputFileName(single),
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        );
      } else {
        const zipBytes = await exportAllFilledK12Zip(exportTargetFiles);
        const today = new Date().toISOString().slice(0, 10);
        triggerDownloadBytes(zipBytes, `K12_BangDiem_DaNhap_${today}.zip`, 'application/zip');
      }
    } catch (err) {
      setErrorMsg(`Lỗi khi xuất bộ file K12: ${err.message}`);
    } finally {
      setIsExporting(false);
    }
  };

  const updateCellOverride = (templateId, rowIndex, field, rawVal) => {
    const key = `${templateId}::${rowIndex}`;
    const trimmed = String(rawVal ?? '').trim();
    let val = trimmed;
    if (field !== 'NhanXet' && trimmed !== '') {
      const normNum = trimmed.replace(',', '.');
      if (/^-?\d+(?:\.\d+)?$/.test(normNum)) {
        val = Number(normNum);
      }
    }
    setStudentOverrides((prev) => ({
      ...prev,
      [key]: {
        ...(prev[key] || {}),
        cells: {
          ...(prev[key]?.cells || {}),
          [field]: val,
        },
      },
    }));
  };

  const updateDuplicateSmasPick = (templateId, rowIndex, smasCode) => {
    const key = `${templateId}::${rowIndex}`;
    setStudentOverrides((prev) => ({
      ...prev,
      [key]: {
        ...(prev[key] || {}),
        smasCode,
      },
    }));
  };

  return (
    <div>
      {errorMsg && (
        <div className="alert-banner alert-error">
          <AlertTriangle size={18} style={{ flexShrink: 0, marginTop: 2 }} />
          <div>{errorMsg}</div>
        </div>
      )}

      {/* Step 1: 1-Click K12 Grade Template Batch Downloader */}
      <section className="card collector-card">
        <div className="collector-head">
          <div>
            <span className="step-badge">Bước 1 &amp; Bước 4 · Tải mẫu &amp; Đưa điểm hàng loạt lên K12Online</span>
            <h2>Công cụ K12Online 2 trong 1 (Tải mẫu về &amp; Đẩy tất cả bảng điểm lên)</h2>
            <p className="subtitle">
              Chạy công cụ bên dưới ngay trên trang <b>Kết quả học tập &gt; Bảng điểm</b> của K12Online: dùng tab <b>1. Tải file mẫu về máy</b> để gom toàn trường thành 1 file <code>.zip</code>; sau khi ghép điểm SMAS ở Bước 2 &amp; 3 xong, bấm lại dấu trang đó và chọn tab <b>2. Đưa điểm hàng loạt lên K12</b> để tự động nạp hết tất cả các lớp–môn lên hệ thống!
            </p>
          </div>
          <div style={{ display: 'flex', gap: 8, flexWrap: 'wrap' }}>
            <a
              href={K12_GRADE_URL}
              target="_blank"
              rel="noreferrer"
              className="btn btn-outline btn-sm"
            >
              <ExternalLink size={15} />
              Mở trang Bảng điểm K12
            </a>
            <button
              type="button"
              className="btn btn-outline btn-sm"
              onClick={handleLoadSample}
              disabled={isLoadingSample}
            >
              <FlaskConical size={15} />
              {isLoadingSample ? 'Đang tạo mẫu...' : 'Chạy thử dữ liệu mẫu'}
            </button>
            {(k12Templates.length > 0 || smasData) && (
              <button
                type="button"
                className="btn btn-outline btn-sm"
                onClick={() => {
                  setK12Templates([]);
                  setK12SourceLabel('');
                  setSmasData(null);
                  setSmasSourceLabel('');
                  setClassOverrides({});
                  setSubjectOverrides({});
                  setStudentOverrides({});
                  setErrorMsg('');
                }}
              >
                <RotateCcw size={15} />
                Làm lại
              </button>
            )}
          </div>
        </div>

        <div className="collector-methods">
          <div className="collector-method-box">
            <div className="method-title">
              <Bookmark size={16} color="#2563eb" />
              Cách 1 (Nhanh nhất · Bấm 1 lần): Kéo nút lên thanh dấu trang
            </div>
            <p>
              Kéo nút màu xanh bên dưới thả lên <b>Thanh dấu trang</b> của trình duyệt (bấm <code>Ctrl+Shift+B</code> nếu chưa hiện). Khi đang mở trang Bảng điểm K12Online, chỉ cần bấm vào dấu trang đó!
            </p>
            <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap' }}>
              <a
                ref={bookmarkletAnchorRef}
                className="btn btn-primary btn-sm bookmarklet-pill"
                onClick={(e) => {
                  e.preventDefault();
                  alert(
                    'Hãy KÉO nút này thả lên thanh Dấu trang của trình duyệt, sau đó sang tab Bảng điểm K12Online và bấm vào nó!'
                  );
                }}
              >
                <Sparkles size={15} />
                Công cụ Điểm K12 (Kéo lên thanh dấu trang)
              </a>
            </div>
          </div>

          <div className="collector-method-box">
            <div className="method-title">
              <ClipboardCopy size={16} color="#0d9488" />
              Cách 2: Dán đoạn mã chạy nhanh trên trình duyệt
            </div>
            <p>
              Ở tab Bảng điểm K12Online → bấm <code>F12</code> → chọn mục <b>Console</b> → gõ <code>allow pasting</code> (nếu trình duyệt hỏi) → dán đoạn mã vừa copy rồi nhấn <code>Enter</code>.
            </p>
            <button type="button" className="btn btn-outline btn-sm" onClick={handleCopyScript}>
              {copiedScript ? <Check size={15} color="#16a34a" /> : <ClipboardCopy size={15} />}
              {copiedScript ? 'Đã copy đoạn mã!' : 'Copy đoạn mã tải hàng loạt'}
            </button>
          </div>
        </div>
      </section>

      {/* Step 2: Upload K12 templates + SMAS gradebooks */}
      <div className="upload-grid">
        <section className="card upload-card">
          <div className="upload-card-head">
            <div>
              <span className="step-badge">Bước 2A · File mẫu K12Online</span>
              <h2>Tải lên file mẫu K12 (.zip, thư mục hoặc file Excel)</h2>
              <p className="subtitle">
                Chọn 1 file <code>.zip</code> tải từ Bước 1, chọn nguyên cả thư mục, hoặc chọn nhiều file Excel mẫu của K12.
              </p>
            </div>
            {k12Templates.length > 0 && <CheckCircle2 size={22} color="#16a34a" />}
          </div>

          <input
            ref={k12InputRef}
            type="file"
            multiple
            accept=".zip,.xlsx,.xls,.csv"
            style={{ display: 'none' }}
            onChange={(e) => {
              handleK12Files(e.target.files);
              e.target.value = '';
            }}
          />
          <input
            ref={k12FolderRef}
            type="file"
            multiple
            style={{ display: 'none' }}
            onChange={(e) => {
              handleK12Files(e.target.files);
              e.target.value = '';
            }}
          />

          <div
            className={`dropzone ${k12Templates.length > 0 ? 'loaded' : ''}`}
            onClick={() => k12InputRef.current?.click()}
            onDragOver={(e) => e.preventDefault()}
            onDrop={async (e) => {
              e.preventDefault();
              const dropped = await extractFilesFromDrop(e.dataTransfer);
              handleK12Files(dropped);
            }}
          >
            <div className="dropzone-main">
              <Upload size={18} />
              <span>
                {isParsingK12
                  ? 'Đang đọc các file K12...'
                  : k12SourceLabel || 'Bấm chọn file hoặc kéo thả file .zip / cả thư mục vào đây'}
              </span>
            </div>
            <div className="dropzone-hint">
              Giữ nguyên toàn bộ cột Mã HCM, Mã học sinh, Mã lớp, Mã môn (không sửa)
            </div>
          </div>

          <div className="file-meta">
            <button
              type="button"
              className="btn btn-outline btn-sm"
              onClick={() => k12FolderRef.current?.click()}
            >
              <FolderOpen size={15} />
              Chọn cả thư mục K12
            </button>
            {k12Templates.length > 0 && (
              <>
                <span className="meta-pill ok">{k12Templates.length} file bảng điểm K12</span>
                <span className="meta-pill">
                  {k12Templates.reduce((s, t) => s + t.students.length, 0)} lượt học sinh
                </span>
              </>
            )}
          </div>
        </section>

        <section className="card upload-card">
          <div className="upload-card-head">
            <div>
              <span className="step-badge">Bước 2B · Bảng điểm nguồn SMAS</span>
              <h2>Tải lên thư mục / file điểm từ SMAS</h2>
              <p className="subtitle">
                Chọn <b>cả thư mục</b> chứa các file <code>SDGHS_...xlsx</code>, file <code>.zip</code>, hoặc kéo thả nguyên thư mục vào ô bên dưới.
              </p>
            </div>
            {smasData && <CheckCircle2 size={22} color="#16a34a" />}
          </div>

          <input
            ref={smasInputRef}
            type="file"
            multiple
            accept=".zip,.xlsx,.xls"
            style={{ display: 'none' }}
            onChange={(e) => {
              handleSmasFiles(e.target.files);
              e.target.value = '';
            }}
          />
          <input
            ref={smasFolderRef}
            type="file"
            multiple
            style={{ display: 'none' }}
            onChange={(e) => {
              handleSmasFiles(e.target.files);
              e.target.value = '';
            }}
          />

          <div
            className={`dropzone ${smasData ? 'loaded' : ''}`}
            onClick={() => smasInputRef.current?.click()}
            onDragOver={(e) => e.preventDefault()}
            onDrop={async (e) => {
              e.preventDefault();
              const dropped = await extractFilesFromDrop(e.dataTransfer);
              handleSmasFiles(dropped);
            }}
          >
            <div className="dropzone-main">
              <FileSpreadsheet size={18} />
              <span>
                {isParsingSmas
                  ? 'Đang đọc bảng điểm SMAS...'
                  : smasSourceLabel || 'Bấm chọn file hoặc kéo thả nguyên thư mục / file .zip SMAS vào đây'}
              </span>
            </div>
            <div className="dropzone-hint">
              Tự động ghép đúng tên học sinh dù thứ tự danh sách K12 bị đảo so với SMAS
            </div>
          </div>

          <div className="file-meta">
            <button
              type="button"
              className="btn btn-outline btn-sm"
              onClick={() => smasFolderRef.current?.click()}
            >
              <FolderOpen size={15} />
              Chọn cả thư mục SMAS
            </button>
            {smasData && (
              <>
                <span className="meta-pill ok">{smasData.subjects.length} môn học</span>
                <span className="meta-pill">{smasData.sheets.length} bảng điểm lớp-môn</span>
                <span className="meta-pill">{availableSmasClasses.length} lớp</span>
              </>
            )}
          </div>
        </section>
      </div>

      {/* Step 3: Column options */}
      {k12Templates.length > 0 && (
        <section className="card rules-panel">
          <div className="rules-head">
            <div>
              <h3 style={{ margin: 0, fontSize: '0.98rem' }}>
                Tùy chọn cột điểm cần đổ từ SMAS sang file K12
              </h3>
              <p style={{ margin: '2px 0 0', fontSize: '0.82rem', color: '#64748b' }}>
                Hỗ trợ cả môn tính điểm (số) và môn đánh giá nhận xét (Đ / CĐ như GDTC, GDĐP)
              </p>
            </div>
          </div>
          <div className="grade-options-row">
            <label className="checkbox-pill">
              <input type="checkbox" checked={includeTX} onChange={(e) => setIncludeTX(e.target.checked)} />
              Điểm TX (TX1–TX4)
            </label>
            <label className="checkbox-pill">
              <input type="checkbox" checked={includeGK} onChange={(e) => setIncludeGK(e.target.checked)} />
              Điểm Giữa kỳ (GK)
            </label>
            <label className="checkbox-pill">
              <input type="checkbox" checked={includeCK} onChange={(e) => setIncludeCK(e.target.checked)} />
              Điểm Cuối kỳ (CK)
            </label>
            <label className="checkbox-pill">
              <input type="checkbox" checked={includeTB} onChange={(e) => setIncludeTB(e.target.checked)} />
              TB kỳ (TBM)
            </label>
            <label className="checkbox-pill">
              <input type="checkbox" checked={includeNhanXet} onChange={(e) => setIncludeNhanXet(e.target.checked)} />
              Nhận xét
            </label>
            <label className="checkbox-pill">
              <input
                type="checkbox"
                checked={overwriteExisting}
                onChange={(e) => setOverwriteExisting(e.target.checked)}
              />
              Ghi đè điểm đã có sẵn trên K12
            </label>
            <label className="checkbox-pill">
              <input
                type="checkbox"
                checked={onlyExportMatched}
                onChange={(e) => setOnlyExportMatched(e.target.checked)}
              />
              Chỉ xuất các file đã ghép được điểm từ SMAS
            </label>
            <label className="checkbox-pill">
              <input
                type="checkbox"
                checked={skipLegacyDuplicateSubjects}
                onChange={(e) => setSkipLegacyDuplicateSubjects(e.target.checked)}
              />
              Bỏ môn trùng/cũ trên K12 (Thể dục, Tiếng Anh — giữ GD thể chất &amp; Ngoại ngữ)
            </label>
          </div>
        </section>
      )}

      {/* Step 4: Results & Preview */}
      {mergeResult && (
        <>
          <div className="summary-strip">
            <div className="stat-card">
              <div className="stat-label">Tổng file K12</div>
              <div className="stat-value">{mergeResult.stats.totalFiles}</div>
              <div className="stat-sub">Đã tải vào phần mềm</div>
            </div>
            <div className="stat-card">
              <div className="stat-label">Khớp bảng điểm SMAS</div>
              <div className="stat-value ok">{mergeResult.stats.matchedFiles}</div>
              <div className="stat-sub">
                {smasData ? `/${mergeResult.stats.totalFiles} file khớp lớp-môn` : 'Chưa tải file SMAS'}
              </div>
            </div>
            <div className="stat-card">
              <div className="stat-label">Học sinh đã ghép</div>
              <div className="stat-value">{mergeResult.stats.matchedStudents}</div>
              <div className="stat-sub">/{mergeResult.stats.totalStudents} lượt học sinh</div>
            </div>
            <div className="stat-card">
              <div className="stat-label">Số ô điểm đã điền</div>
              <div className="stat-value ok">{mergeResult.stats.filledCells}</div>
              <div className="stat-sub">Tự động sắp đúng dòng K12</div>
            </div>
            <div className="stat-card">
              <div className="stat-label">Cảnh báo / Trùng tên</div>
              <div className={`stat-value ${mergeResult.stats.warningCount > 0 ? 'warn' : 'ok'}`}>
                {mergeResult.stats.warningCount}
              </div>
              <div className="stat-sub">
                {mergeResult.stats.warningCount > 0 ? 'Bấm tab Cảnh báo để kiểm tra' : 'Khớp hoàn hảo'}
              </div>
            </div>
          </div>

          <section className="card preview-card">
            <div className="preview-toolbar">
              <div className="tab-bar">
                <button
                  type="button"
                  className={`tab-btn ${subTab === 'files' ? 'active' : ''}`}
                  onClick={() => setSubTab('files')}
                >
                  Danh sách file Lớp – Môn ({mergeResult.files.length})
                </button>
                <button
                  type="button"
                  className={`tab-btn ${subTab === 'detail' ? 'active' : ''}`}
                  onClick={() => setSubTab('detail')}
                >
                  Chi tiết học sinh &amp; Sửa điểm
                </button>
                <button
                  type="button"
                  className={`tab-btn ${subTab === 'warnings' ? 'active' : ''}`}
                  onClick={() => setSubTab('warnings')}
                >
                  Cảnh báo &amp; Trùng tên ({allWarnings.length})
                </button>
              </div>

              {subTab === 'files' && (
                <div className="filter-group">
                  <select
                    className="select-sm"
                    value={gradeFilter}
                    onChange={(e) => setGradeFilter(e.target.value)}
                  >
                    <option value="ALL">Tất cả khối</option>
                    <option value="10">Khối 10</option>
                    <option value="11">Khối 11</option>
                    <option value="12">Khối 12</option>
                  </select>
                  <div style={{ position: 'relative' }}>
                    <Search
                      size={14}
                      style={{ position: 'absolute', left: 9, top: '50%', transform: 'translateY(-50%)', color: '#94a3b8' }}
                    />
                    <input
                      type="text"
                      className="input-sm"
                      style={{ paddingLeft: 28 }}
                      placeholder="Tìm lớp hoặc môn..."
                      value={searchQuery}
                      onChange={(e) => setSearchQuery(e.target.value)}
                    />
                  </div>
                  <label className="checkbox-pill" style={{ fontSize: '0.8rem', padding: '5px 10px' }}>
                    <input
                      type="checkbox"
                      checked={onlyWarnings}
                      onChange={(e) => setOnlyWarnings(e.target.checked)}
                    />
                    Chỉ file có cảnh báo
                  </label>
                </div>
              )}
            </div>

            {/* Sub-tab 1: Files List */}
            {subTab === 'files' && (
              <div className="matrix-wrap">
                <table className="warning-table">
                  <thead>
                    <tr>
                      <th style={{ width: 50 }}>STT</th>
                      <th>File mẫu K12</th>
                      <th>Lớp</th>
                      <th>Môn học</th>
                      <th>Sheet SMAS ghép</th>
                      <th>HS khớp</th>
                      <th>Ô đã điền</th>
                      <th>Trạng thái</th>
                      <th style={{ width: 190 }}>Thao tác</th>
                    </tr>
                  </thead>
                  <tbody>
                    {filteredFiles.map((f, idx) => (
                      <tr key={f.template.id}>
                        <td>{idx + 1}</td>
                        <td>
                          <div style={{ fontWeight: 600, fontSize: '0.84rem' }}>{f.template.fileName}</div>
                          {f.template.subjectCode && (
                            <div style={{ fontSize: '0.75rem', color: '#64748b' }}>
                              Mã môn K12: {f.template.subjectCode}
                            </div>
                          )}
                        </td>
                        <td>
                          {availableSmasClasses.length > 0 ? (
                            <select
                              className="select-sm"
                              value={f.resolvedClass}
                              onChange={(e) =>
                                setClassOverrides((prev) => ({
                                  ...prev,
                                  [f.template.id]: e.target.value,
                                }))
                              }
                            >
                              <option value="">— Chọn lớp —</option>
                              {availableSmasClasses.map((c) => (
                                <option key={c} value={c}>
                                  {c}
                                </option>
                              ))}
                            </select>
                          ) : (
                            <b>{f.resolvedClass || '—'}</b>
                          )}
                          {f.classInferred && (
                            <div style={{ fontSize: '0.72rem', color: '#2563eb' }}>Tự nhận diện qua DS HS</div>
                          )}
                        </td>
                        <td>
                          {availableSmasSubjects.length > 0 ? (
                            <select
                              className="select-sm"
                              value={f.resolvedSubjectName}
                              onChange={(e) => {
                                const val = e.target.value;
                                setSubjectOverrides((prev) => {
                                  const next = { ...prev, [f.template.id]: val };
                                  if (f.template.subjectCode) {
                                    next[`SC:${f.template.subjectCode}`] = val;
                                  }
                                  return next;
                                });
                              }}
                            >
                              <option value="">— Chọn môn SMAS —</option>
                              {availableSmasSubjects.map((s) => (
                                <option key={s.key} value={s.name}>
                                  {s.name}
                                </option>
                              ))}
                            </select>
                          ) : (
                            <span>{f.resolvedSubjectName || '—'}</span>
                          )}
                        </td>
                        <td>
                          {f.smasSheet ? (
                            <span className="badge badge-green">{f.smasSheet.sheetName}</span>
                          ) : (
                            <span className="badge badge-red">Chưa ghép được</span>
                          )}
                        </td>
                        <td>
                          <b>{f.matchedStudentsCount}</b>/{f.totalStudentsCount}
                        </td>
                        <td>
                          <b>{f.filledCellsCount}</b>
                        </td>
                        <td>
                          {f.warnings.length === 0 ? (
                            <span className="badge badge-green">Sẵn sàng</span>
                          ) : (
                            <span className="badge badge-amber">{f.warnings.length} lưu ý</span>
                          )}
                        </td>
                        <td>
                          <div style={{ display: 'flex', gap: 6 }}>
                            <button
                              type="button"
                              className="btn btn-outline btn-sm"
                              onClick={() => {
                                setSelectedFileId(f.template.id);
                                setSubTab('detail');
                              }}
                            >
                              Chi tiết
                            </button>
                            <button
                              type="button"
                              className="btn btn-primary btn-sm"
                              onClick={() => handleExportSingle(f)}
                              disabled={isExporting}
                            >
                              <Download size={13} />
                              Tải
                            </button>
                          </div>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}

            {/* Sub-tab 2: Detailed Student-by-Student Mapping & Editor */}
            {subTab === 'detail' && activeDetailFile && (
              <div style={{ padding: 16 }}>
                <div
                  style={{
                    display: 'flex',
                    flexWrap: 'wrap',
                    alignItems: 'center',
                    justifyContent: 'space-between',
                    gap: 10,
                    marginBottom: 14,
                  }}
                >
                  <div style={{ display: 'flex', alignItems: 'center', gap: 10, flexWrap: 'wrap' }}>
                    <label style={{ fontWeight: 600, fontSize: '0.88rem' }}>Đang xem bảng điểm:</label>
                    <select
                      className="select-sm"
                      style={{ minWidth: 260 }}
                      value={activeDetailFile.template.id}
                      onChange={(e) => setSelectedFileId(e.target.value)}
                    >
                      {mergeResult.files.map((f) => (
                        <option key={f.template.id} value={f.template.id}>
                          {(f.resolvedClass || '?')} · {(f.resolvedSubjectName || f.template.fileName)} ({f.matchedStudentsCount}/{f.totalStudentsCount} HS)
                        </option>
                      ))}
                    </select>
                    {activeDetailFile.smasSheet && (
                      <span className="badge badge-green">
                        SMAS: {activeDetailFile.smasSheet.sheetName}
                      </span>
                    )}
                  </div>

                  <button
                    type="button"
                    className="btn btn-primary btn-sm"
                    onClick={() => handleExportSingle(activeDetailFile)}
                    disabled={isExporting}
                  >
                    <Download size={14} />
                    Tải file {buildOutputFileName(activeDetailFile)}
                  </button>
                </div>

                <div className="matrix-wrap">
                  <table className="warning-table grade-detail-table">
                    <thead>
                      <tr>
                        <th style={{ width: 48 }}>STT</th>
                        <th>Mã học sinh K12</th>
                        <th>Họ và tên (thứ tự K12)</th>
                        <th>Ghép SMAS</th>
                        <th style={{ width: 64 }}>TX1</th>
                        <th style={{ width: 64 }}>TX2</th>
                        <th style={{ width: 64 }}>TX3</th>
                        <th style={{ width: 64 }}>TX4</th>
                        <th style={{ width: 64 }}>GK</th>
                        <th style={{ width: 64 }}>CK</th>
                        <th style={{ width: 68 }}>TB kỳ</th>
                        <th style={{ minWidth: 150 }}>Nhận xét</th>
                      </tr>
                    </thead>
                    <tbody>
                      {activeDetailFile.matchedRows.map((st) => {
                        const rowBg =
                          st.matchType === 'duplicate'
                            ? '#fffbeb'
                            : st.matchType === 'unmatched'
                              ? '#fef2f2'
                              : st.matchType === 'fuzzy'
                                ? '#eef2ff'
                                : undefined;

                        return (
                          <tr key={st.rowIndex} style={{ background: rowBg }}>
                            <td>{st.stt}</td>
                            <td style={{ fontFamily: 'monospace', fontSize: '0.8rem' }}>
                              {st.studentCode || st.hcmCode}
                            </td>
                            <td>
                              <b>{st.fullName}</b>
                            </td>
                            <td>
                              {st.matchType === 'exact' && (
                                <span className="badge badge-green" title={`SMAS: ${st.smasStudent?.smasCode}`}>
                                  Khớp chuẩn
                                </span>
                              )}
                              {st.matchType === 'fuzzy' && (
                                <span className="badge badge-amber">
                                  Khớp không dấu ({st.smasStudent?.fullName})
                                </span>
                              )}
                              {(st.matchType === 'duplicate' || st.matchType === 'manual') &&
                                st.smasCandidates.length > 1 && (
                                  <div style={{ display: 'flex', flexDirection: 'column', gap: 4 }}>
                                    <span className="badge badge-amber">
                                      Trùng tên ({st.smasCandidates.length} HS)
                                    </span>
                                    <select
                                      className="select-sm"
                                      style={{ fontSize: '0.75rem', padding: '3px 6px' }}
                                      value={st.smasStudent?.smasCode || ''}
                                      onChange={(e) =>
                                        updateDuplicateSmasPick(
                                          activeDetailFile.template.id,
                                          st.rowIndex,
                                          e.target.value
                                        )
                                      }
                                    >
                                      {st.smasCandidates.map((cand) => (
                                        <option key={cand.smasCode} value={cand.smasCode}>
                                          {cand.smasCode} (TX: {cand.grades.TX1}/{cand.grades.TX2}, GK: {cand.grades.GK})
                                        </option>
                                      ))}
                                    </select>
                                  </div>
                                )}
                              {st.matchType === 'manual' && st.smasCandidates.length <= 1 && (
                                <span className="badge badge-green">Đã chọn tay</span>
                              )}
                              {st.matchType === 'unmatched' && (
                                <span className="badge badge-red">Chưa khớp</span>
                              )}
                            </td>
                            {['TX1', 'TX2', 'TX3', 'TX4', 'GK', 'CK', 'TB'].map((field) => (
                              <td key={field} style={{ padding: '4px 6px' }}>
                                <input
                                  type="text"
                                  className="grade-cell-input"
                                  value={st.finalGrades[field] ?? ''}
                                  disabled={activeDetailFile.template.colMap[field] < 0}
                                  onChange={(e) =>
                                    updateCellOverride(
                                      activeDetailFile.template.id,
                                      st.rowIndex,
                                      field,
                                      e.target.value
                                    )
                                  }
                                />
                              </td>
                            ))}
                            <td style={{ padding: '4px 6px' }}>
                              <input
                                type="text"
                                className="grade-cell-input"
                                style={{ textAlign: 'left', width: '100%' }}
                                value={st.finalGrades.NhanXet ?? ''}
                                disabled={activeDetailFile.template.colMap.NhanXet < 0}
                                onChange={(e) =>
                                  updateCellOverride(
                                    activeDetailFile.template.id,
                                    st.rowIndex,
                                    'NhanXet',
                                    e.target.value
                                  )
                                }
                              />
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            )}

            {/* Sub-tab 3: Warnings & Duplicate Names */}
            {subTab === 'warnings' && (
              <div className="warnings-wrap">
                {allWarnings.length === 0 ? (
                  <div className="empty-state" style={{ padding: '28px 16px' }}>
                    <CheckCircle2 size={38} color="#16a34a" />
                    <h3>Không có cảnh báo nào!</h3>
                    <p>Tất cả học sinh và bảng điểm K12 đều khớp chính xác với SMAS.</p>
                  </div>
                ) : (
                  <table className="warning-table">
                    <thead>
                      <tr>
                        <th>Lớp</th>
                        <th>Môn</th>
                        <th>File K12</th>
                        <th>Loại</th>
                        <th>Chi tiết</th>
                        <th>Kiểm tra</th>
                      </tr>
                    </thead>
                    <tbody>
                      {allWarnings.map((w, idx) => (
                        <tr key={`${w.fileId}-${w.rowIndex}-${idx}`}>
                          <td>
                            <b>{w.className}</b>
                          </td>
                          <td>{w.subjectName}</td>
                          <td style={{ fontSize: '0.82rem' }}>{w.fileName}</td>
                          <td>
                            <span
                              className={`badge ${
                                w.type === 'unmatched_sheet' || w.type === 'unmatched_student'
                                  ? 'badge-red'
                                  : 'badge-amber'
                              }`}
                            >
                              {w.type === 'duplicate'
                                ? 'Trùng tên trong lớp'
                                : w.type === 'fuzzy'
                                  ? 'Khớp không dấu'
                                  : w.type === 'unmatched_sheet'
                                    ? 'Thiếu sheet SMAS'
                                    : 'Chưa khớp HS'}
                            </span>
                          </td>
                          <td>{w.message}</td>
                          <td>
                            <button
                              type="button"
                              className="btn btn-outline btn-sm"
                              onClick={() => {
                                setSelectedFileId(w.fileId);
                                setSubTab(w.type === 'unmatched_sheet' ? 'files' : 'detail');
                              }}
                            >
                              Mở xem
                            </button>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                )}
              </div>
            )}
          </section>

          {/* Sticky Export Footer */}
          <div className="sticky-download-bar">
            <div className="sticky-download-inner">
              <div className="legend-row">
                <span className="legend-item">
                  Đã khớp <b>{mergeResult.stats.matchedFiles}/{mergeResult.stats.totalFiles}</b> file ·{' '}
                  <b>{mergeResult.stats.filledCells}</b> ô điểm sẵn sàng đưa lên K12Online
                </span>
              </div>
              <button
                type="button"
                className="btn btn-success"
                onClick={handleExportAll}
                disabled={isExporting}
              >
                <Download size={18} />
                {isExporting
                  ? 'Đang đóng gói file Excel...'
                  : exportTargetFiles.length === 1
                    ? 'Tải về File Excel K12 đã nhập (.xlsx)'
                    : `Tải ${exportTargetFiles.length} file K12 đã nhập điểm (.zip)`}
              </button>
            </div>
          </div>
        </>
      )}
    </div>
  );
}
