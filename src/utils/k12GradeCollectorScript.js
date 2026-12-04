/**
 * Generates a self-contained browser script (for Console F12 or Bookmarklet)
 * that runs on hcm.k12online.vn (page: Kết quả học tập > Bảng điểm / TrainingAccount/detail)
 * while the user is logged in.
 *
 * Features:
 * 1. Dynamically lists ALL subjects from K12Online's subject filter (default-checking
 *    the 12 core curriculum subjects while allowing 1-click selection of any subject,
 *    including newly added school subjects without code changes).
 * 2. Dynamically loads classes for Grades 10/11/12 with Grade + Class filters.
 * 3. Supports batch downloading all templates to 1 .ZIP AND batch uploading
 *    filled Excel files back to K12Online (with 31s cooldown + resume history).
 */

export function getK12GradeCollectorCode() {
  return `(async function () {
  const HOST_ID = '__k12_grade_collector_host__';
  const old = document.getElementById(HOST_ID);
  if (old) old.remove();

  if (!location.hostname.includes('k12online.vn')) {
    alert('Vui lòng mở trang "Kết quả học tập > Bảng điểm" trên hcm.k12online.vn trước khi chạy công cụ này!');
    return;
  }

  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const clean = (s) => String(s || '').replace(/\\u00A0/g, ' ').replace(/\\s+/g, ' ').trim();
  const safeFile = (s) => clean(s).replace(/[\\\\/:*?"<>|]/g, '_').replace(/\\s+/g, ' ');
  const normClass = (s) => clean(s).toUpperCase().replace(/\\s+/g, '');

  const normSubjKey = (raw) => {
    const c = clean(raw)
      .normalize('NFD')
      .replace(/[\\u0300-\\u036f]/g, '')
      .replace(/đ/g, 'd')
      .replace(/Đ/g, 'D')
      .toLowerCase()
      .replace(/&/g, ' ')
      .replace(/[^a-z0-9]/g, '');
    if (c === 'toan' || c === 'toanhoc') return 'TOAN';
    if (c === 'nguvan' || c === 'van') return 'NGU_VAN';
    if (c === 'ngoaingu1' || c === 'ngoaingu') return 'NGOAI_NGU';
    if (c === 'tienganh' || c === 'anhvan' || c === 'anh') return 'TIENG_ANH_KHAC';
    if (c === 'vatli' || c === 'vatly' || c === 'ly' || c === 'li') return 'VAT_LI';
    if (c === 'hoahoc' || c === 'hoa') return 'HOA_HOC';
    if (c === 'sinhhoc' || c === 'sinh') return 'SINH_HOC';
    if (c === 'lichsu' || c === 'su') return 'LICH_SU';
    if (c === 'diali' || c === 'dialy' || c === 'dia') return 'DIA_LI';
    if (c === 'giaoducktpl' || c === 'giaoduckinhtevaphapluat' || c === 'giaoduckinhtephapluat' || c === 'gdktpl' || c === 'ktpl') return 'GDKTPL';
    if (c === 'giaoducthechat' || c === 'gdtc') return 'GDTC';
    if (c === 'theduc') return 'THE_DUC';
    if (c === 'giaoducdiaphuong' || c === 'gddp') return 'GDDP';
    if (c === 'tinhoc' || c === 'tin') return 'TIN_HOC';
    if (c === 'congnghe' || c === 'cn') return 'CONG_NGHE';
    if (c === 'giaoducqpan' || c === 'giaoducquocphongvaanninh' || c === 'giaoducquocphonganninh' || c === 'gdqpan' || c === 'qpan') return 'GDQPAN';
    if (c.includes('hoatdongtrainghiem') || c === 'hdtn' || c === 'hdtnhn' || c === 'tnhn') return 'HDTN';
    return c.toUpperCase();
  };

  const DEFAULT_SUBJECT_KEYS = new Set([
    'TOAN',
    'NGU_VAN',
    'NGOAI_NGU',
    'VAT_LI',
    'HOA_HOC',
    'SINH_HOC',
    'LICH_SU',
    'DIA_LI',
    'GDKTPL',
    'TIN_HOC',
    'GDTC',
    'GDDP',
  ]);

  // Pure-JS CRC32 + STORE ZIP writer
  const crcTable = (() => {
    const t = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
      let c = i;
      for (let k = 0; k < 8; k++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
      t[i] = c >>> 0;
    }
    return t;
  })();
  const crc32 = (u8) => {
    let c = 0xffffffff;
    for (let i = 0; i < u8.length; i++) c = crcTable[(c ^ u8[i]) & 0xff] ^ (c >>> 8);
    return (c ^ 0xffffffff) >>> 0;
  };
  const buildZip = (entries) => {
    const enc = new TextEncoder();
    const localParts = [];
    const centralParts = [];
    let offset = 0;
    const now = new Date();
    const dosTime = ((now.getHours() & 0x1f) << 11) | ((now.getMinutes() & 0x3f) << 5) | ((now.getSeconds() >> 1) & 0x1f);
    const dosDate = (((Math.max(1980, now.getFullYear()) - 1980) & 0x7f) << 9) | (((now.getMonth() + 1) & 0xf) << 5) | (now.getDate() & 0x1f);

    for (const item of entries) {
      const nameBytes = enc.encode(item.name);
      const data = item.data instanceof Uint8Array ? item.data : new Uint8Array(item.data);
      const crc = crc32(data);

      const lh = new Uint8Array(30 + nameBytes.length);
      const lv = new DataView(lh.buffer);
      lv.setUint32(0, 0x04034b50, true);
      lv.setUint16(4, 20, true);
      lv.setUint16(6, 0x0800, true);
      lv.setUint16(8, 0, true);
      lv.setUint16(10, dosTime, true);
      lv.setUint16(12, dosDate, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, data.length, true);
      lv.setUint32(22, data.length, true);
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);
      lh.set(nameBytes, 30);
      localParts.push(lh, data);

      const ch = new Uint8Array(46 + nameBytes.length);
      const cv = new DataView(ch.buffer);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, 20, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(8, 0x0800, true);
      cv.setUint16(10, 0, true);
      cv.setUint16(12, dosTime, true);
      cv.setUint16(14, dosDate, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, data.length, true);
      cv.setUint32(24, data.length, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint16(30, 0, true);
      cv.setUint16(32, 0, true);
      cv.setUint16(34, 0, true);
      cv.setUint16(36, 0, true);
      cv.setUint32(38, 0, true);
      cv.setUint32(42, offset, true);
      ch.set(nameBytes, 46);
      centralParts.push(ch);
      offset += lh.length + data.length;
    }

    const centralSize = centralParts.reduce((s, p) => s + p.length, 0);
    const eocd = new Uint8Array(22);
    const ev = new DataView(eocd.buffer);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, entries.length, true);
    ev.setUint16(10, entries.length, true);
    ev.setUint32(12, centralSize, true);
    ev.setUint32(16, offset, true);
    ev.setUint16(20, 0, true);

    return new Blob([...localParts, ...centralParts, eocd], { type: 'application/zip' });
  };

  // Pure-JS ZIP reader supporting STORE (0) & DEFLATE (8 via DecompressionStream)
  async function readZipEntries(arrayBuffer) {
    const u8 = new Uint8Array(arrayBuffer);
    const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
    let eocdPos = -1;
    for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) {
      if (dv.getUint32(i, true) === 0x06054b50) {
        eocdPos = i;
        break;
      }
    }
    if (eocdPos < 0) throw new Error('File .zip không hợp lệ.');
    const totalEntries = dv.getUint16(eocdPos + 10, true);
    const cdOffset = dv.getUint32(eocdPos + 16, true);

    const dec = new TextDecoder('utf-8');
    const results = [];
    let p = cdOffset;
    for (let i = 0; i < totalEntries && p + 46 <= u8.length; i++) {
      if (dv.getUint32(p, true) !== 0x02014b50) break;
      const method = dv.getUint16(p + 10, true);
      const compSize = dv.getUint32(p + 20, true);
      const nameLen = dv.getUint16(p + 28, true);
      const extraLen = dv.getUint16(p + 30, true);
      const commentLen = dv.getUint16(p + 32, true);
      const localOffset = dv.getUint32(p + 42, true);
      const name = dec.decode(u8.subarray(p + 46, p + 46 + nameLen));
      p += 46 + nameLen + extraLen + commentLen;

      if (name.endsWith('/')) continue;
      if (dv.getUint32(localOffset, true) !== 0x04034b50) continue;
      const lNameLen = dv.getUint16(localOffset + 26, true);
      const lExtraLen = dv.getUint16(localOffset + 28, true);
      const dataStart = localOffset + 30 + lNameLen + lExtraLen;
      const compressed = u8.subarray(dataStart, dataStart + compSize);

      let data;
      if (method === 0) {
        data = new Uint8Array(compressed);
      } else if (method === 8) {
        const ds = new DecompressionStream('deflate-raw');
        const stream = new Blob([compressed]).stream().pipeThrough(ds);
        data = new Uint8Array(await new Response(stream).arrayBuffer());
      } else {
        continue;
      }
      results.push({ name, data });
    }
    return results;
  }

  // Shadow DOM UI
  const host = document.createElement('div');
  host.id = HOST_ID;
  host.style.cssText = 'position:fixed;inset:0;z-index:2147483647;margin:0;padding:0;';
  const shadow = host.attachShadow({ mode: 'open' });

  shadow.innerHTML = \`
    <style>
      :host { all: initial; font-family: "Segoe UI", Arial, sans-serif; }
      * { box-sizing: border-box; }
      .backdrop {
        position: fixed; inset: 0;
        background: rgba(15, 23, 42, 0.56);
        display: flex; align-items: center; justify-content: center;
        padding: 12px;
      }
      .card {
        background: #ffffff; border-radius: 14px;
        max-width: 680px; width: 100%; max-height: 94vh; overflow-y: auto;
        padding: 18px 20px;
        box-shadow: 0 20px 45px rgba(0, 0, 0, 0.34);
        color: #0f172a;
      }
      .head { display: flex; justify-content: space-between; align-items: center; margin-bottom: 10px; }
      .head h3 { margin: 0; font-size: 16.5px; color: #1e3a8a; }
      .close-btn {
        border: none; background: #f1f5f9; border-radius: 8px;
        width: 30px; height: 30px; cursor: pointer; font-size: 16px; color: #334155;
      }
      .close-btn:hover { background: #e2e8f0; }
      .mode-tabs {
        display: grid; grid-template-columns: 1fr 1fr; gap: 6px;
        background: #f1f5f9; padding: 4px; border-radius: 10px; margin-bottom: 10px;
      }
      .mode-tab {
        padding: 8px 10px; border: none; border-radius: 8px;
        background: transparent; color: #475569; font-weight: 600;
        font-size: 13px; cursor: pointer;
      }
      .mode-tab.active {
        background: #ffffff; color: #1e3a8a;
        box-shadow: 0 1px 3px rgba(15, 23, 42, 0.12);
      }
      .status { font-size: 13px; color: #334155; margin-bottom: 10px; line-height: 1.45; }
      .grid2 { display: grid; grid-template-columns: 1fr 1fr; gap: 10px; margin-bottom: 10px; }
      .grid3 { display: grid; grid-template-columns: 1fr 1fr 1fr; gap: 8px; margin-bottom: 10px; }
      .label { display: block; font-size: 12px; font-weight: 600; margin-bottom: 4px; color: #334155; }
      .sel {
        width: 100%; padding: 7px 9px; border: 1px solid #cbd5e1;
        border-radius: 8px; font-size: 12.5px; background: #fff; color: #0f172a;
      }
      .filter-box {
        background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 9px;
        padding: 9px 11px; margin-bottom: 10px;
      }
      .filter-head {
        display: flex; justify-content: space-between; align-items: center; gap: 8px; flex-wrap: wrap;
        font-size: 12px; font-weight: 600; color: #334155; margin-bottom: 6px;
      }
      .filter-actions { display: flex; align-items: center; gap: 6px; flex-wrap: wrap; }
      .mini-search {
        padding: 3px 8px; border: 1px solid #cbd5e1; border-radius: 6px;
        font-size: 11.5px; width: 130px; background: #fff; color: #0f172a;
      }
      .subj-link {
        background: none; border: none; color: #2563eb; cursor: pointer;
        font-size: 11.5px; padding: 0; font-weight: 600;
      }
      .check-grid-subj {
        display: grid; grid-template-columns: repeat(3, 1fr); gap: 4px 8px;
        max-height: 135px; overflow-y: auto; padding-right: 4px;
      }
      .check-grid-cls {
        display: grid; grid-template-columns: repeat(5, 1fr); gap: 4px 6px;
        max-height: 92px; overflow-y: auto; padding-right: 4px;
      }
      .chk-item {
        display: flex; align-items: center; gap: 5px;
        font-size: 11.5px; color: #1e293b; cursor: pointer; user-select: none;
        white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
      }
      .chk-item span { overflow: hidden; text-overflow: ellipsis; }
      .drop-box {
        border: 2px dashed #94a3b8; border-radius: 10px; padding: 13px;
        text-align: center; background: #f8fafc; cursor: pointer; margin-bottom: 10px;
      }
      .drop-box:hover { border-color: #2563eb; background: #eff6ff; }
      .drop-box strong { display: block; font-size: 13px; color: #1e3a8a; margin-bottom: 3px; }
      .drop-box span { font-size: 11.5px; color: #64748b; }
      .btn-row { display: flex; gap: 8px; margin-bottom: 9px; }
      .start-btn {
        flex: 1; padding: 9px 14px; border: none; border-radius: 9px;
        background: #2563eb; color: #fff; font-weight: 700; font-size: 13.5px; cursor: pointer;
      }
      .start-btn:hover:not(:disabled) { background: #1d4ed8; }
      .start-btn:disabled { opacity: 0.6; cursor: not-allowed; }
      .btn-green {
        flex: 1; padding: 9px 14px; border: none; border-radius: 9px;
        background: #15803d; color: #fff; font-weight: 700; font-size: 13.5px; cursor: pointer;
      }
      .btn-green:hover:not(:disabled) { background: #166534; }
      .btn-green:disabled { opacity: 0.6; cursor: not-allowed; }
      .stop-btn {
        padding: 9px 14px; border: 1px solid #fecaca; border-radius: 9px;
        background: #fef2f2; color: #dc2626; font-weight: 600; font-size: 12.5px; cursor: pointer;
        display: none;
      }
      .track { background: #e2e8f0; border-radius: 999px; height: 9px; overflow: hidden; margin-bottom: 8px; }
      .bar { width: 0%; height: 100%; background: #16a34a; transition: width 0.15s linear; }
      .log {
        font-size: 11.5px; color: #475569; height: 125px; overflow-y: auto;
        background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 8px; padding: 7px 9px;
      }
      .log div { margin-bottom: 2px; }
      .done-actions { display: none; margin-top: 9px; gap: 8px; }
    </style>
    <div class="backdrop">
      <div class="card">
        <div class="head">
          <h3>Công cụ Bảng điểm K12Online (Tải mẫu &amp; Đưa điểm lên)</h3>
          <button id="closeBtn" class="close-btn" type="button">×</button>
        </div>

        <div class="mode-tabs">
          <button id="tabDownload" class="mode-tab active" type="button">1. Tải file mẫu về máy</button>
          <button id="tabUpload" class="mode-tab" type="button">2. Đưa điểm hàng loạt lên K12</button>
        </div>

        <div id="statusEl" class="status">Đang đọc danh sách khối, lớp và tất cả các môn từ K12Online...</div>

        <!-- Pane 1: Download templates -->
        <div id="paneDownload" style="display:none;">
          <div class="grid2" style="margin-bottom:8px;">
            <div>
              <label class="label" for="gradeScope">Phạm vi Khối:</label>
              <select id="gradeScope" class="sel">
                <option value="ALL">Tất cả Khối 10, 11, 12</option>
                <option value="10">Chỉ Khối 10</option>
                <option value="11">Chỉ Khối 11</option>
                <option value="12">Chỉ Khối 12</option>
              </select>
            </div>
            <div>
              <label class="label" for="classQuickPick">Chọn nhanh 1 lớp (hoặc tích bên dưới):</label>
              <select id="classQuickPick" class="sel">
                <option value="MULTI">Theo danh sách lớp đã tích bên dưới</option>
              </select>
            </div>
          </div>

          <div id="clsBoxEl" class="filter-box">
            <div class="filter-head">
              <span id="clsCountLabel">Lọc theo Lớp học:</span>
              <div class="filter-actions">
                <input id="clsSearchInp" class="mini-search" type="text" placeholder="Tìm lớp (VD: 10A1)..." />
                <button id="clsAllBtn" class="subj-link" type="button">Tất cả</button> ·
                <button id="clsNoneBtn" class="subj-link" type="button">Bỏ hết</button>
              </div>
            </div>
            <div id="clsGridEl" class="check-grid-cls"></div>
          </div>

          <div id="subjBoxEl" class="filter-box">
            <div class="filter-head">
              <span id="subjCountLabel">Tất cả các môn trên K12:</span>
              <div class="filter-actions">
                <input id="subjSearchInp" class="mini-search" type="text" placeholder="Tìm tên môn..." />
                <button id="subjDefaultBtn" class="subj-link" type="button">Mặc định</button> ·
                <button id="subjAllBtn" class="subj-link" type="button">Tất cả</button> ·
                <button id="subjNoneBtn" class="subj-link" type="button">Bỏ hết</button>
              </div>
            </div>
            <div id="subjGridEl" class="check-grid-subj"></div>
          </div>

          <div class="btn-row">
            <button id="startBtn" class="start-btn" type="button">Bắt đầu tải tất cả về 1 file .ZIP</button>
            <button id="stopDlBtn" class="stop-btn" type="button">Dừng &amp; Lưu ngay</button>
          </div>
        </div>

        <!-- Pane 2: Batch Upload filled grades -->
        <div id="paneUpload" style="display:none;">
          <input id="upFileInput" type="file" accept=".zip,.xlsx" multiple style="display:none;" />
          <div id="upDropBox" class="drop-box">
            <strong id="upPickLabel">Bấm để chọn file K12_BangDiem_DaNhap_....zip</strong>
            <span>Hoặc chọn cùng lúc nhiều file .xlsx đã điền điểm từ phần mềm</span>
          </div>
          <div class="grid3">
            <div>
              <label class="label" for="upGradeScope">Phạm vi Khối:</label>
              <select id="upGradeScope" class="sel">
                <option value="ALL">Tất cả Khối</option>
                <option value="10">Chỉ Khối 10</option>
                <option value="11">Chỉ Khối 11</option>
                <option value="12">Chỉ Khối 12</option>
              </select>
            </div>
            <div>
              <label class="label" for="upClassScope">Phạm vi Lớp:</label>
              <select id="upClassScope" class="sel">
                <option value="ALL">Tất cả các lớp</option>
              </select>
            </div>
            <div>
              <label class="label" for="upSubjectScope">Phạm vi Môn:</label>
              <select id="upSubjectScope" class="sel">
                <option value="ALL">Tất cả các môn</option>
              </select>
            </div>
          </div>
          <div class="grid2" style="margin-bottom:10px;align-items:center;">
            <div>
              <label class="label" for="upDelaySec">Giãn cách mỗi file (K12 quy định 30s):</label>
              <input id="upDelaySec" class="sel" type="number" min="1" max="120" value="31" />
            </div>
            <div style="font-size:12px;color:#334155;padding-top:14px;">
              <div id="upReadyCount">Chưa chọn file nào</div>
              <label style="display:inline-flex;align-items:center;gap:5px;margin-top:4px;cursor:pointer;">
                <input id="upSkipDone" type="checkbox" checked />
                <span>Bỏ qua file đã đẩy xong</span>
              </label>
              <button id="upClearHist" class="subj-link" type="button" style="margin-left:6px;">(Xóa nhớ)</button>
            </div>
          </div>
          <div class="btn-row">
            <button id="startUploadBtn" class="btn-green" type="button" disabled>Bắt đầu đưa điểm lên K12Online</button>
            <button id="stopUpBtn" class="stop-btn" type="button">Dừng đẩy</button>
          </div>
        </div>

        <div class="track"><div id="barEl" class="bar"></div></div>
        <div id="logEl" class="log"></div>
        <div id="doneEl" class="done-actions">
          <button id="redownloadBtn" class="btn-green" type="button">Tải lại file .ZIP</button>
        </div>
      </div>
    </div>
  \`;
  document.documentElement.appendChild(host);

  const statusEl = shadow.getElementById('statusEl');
  const tabDownload = shadow.getElementById('tabDownload');
  const tabUpload = shadow.getElementById('tabUpload');
  const paneDownload = shadow.getElementById('paneDownload');
  const paneUpload = shadow.getElementById('paneUpload');

  const gradeScopeEl = shadow.getElementById('gradeScope');
  const classQuickPick = shadow.getElementById('classQuickPick');
  const clsBoxEl = shadow.getElementById('clsBoxEl');
  const clsCountLabel = shadow.getElementById('clsCountLabel');
  const clsSearchInp = shadow.getElementById('clsSearchInp');
  const clsGridEl = shadow.getElementById('clsGridEl');
  const subjCountLabel = shadow.getElementById('subjCountLabel');
  const subjSearchInp = shadow.getElementById('subjSearchInp');
  const subjGridEl = shadow.getElementById('subjGridEl');
  const startBtn = shadow.getElementById('startBtn');
  const stopDlBtn = shadow.getElementById('stopDlBtn');

  const upFileInput = shadow.getElementById('upFileInput');
  const upDropBox = shadow.getElementById('upDropBox');
  const upPickLabel = shadow.getElementById('upPickLabel');
  const upGradeScope = shadow.getElementById('upGradeScope');
  const upClassScope = shadow.getElementById('upClassScope');
  const upSubjectScope = shadow.getElementById('upSubjectScope');
  const upDelaySec = shadow.getElementById('upDelaySec');
  const upSkipDone = shadow.getElementById('upSkipDone');
  const upClearHist = shadow.getElementById('upClearHist');
  const upReadyCount = shadow.getElementById('upReadyCount');
  const startUploadBtn = shadow.getElementById('startUploadBtn');
  const stopUpBtn = shadow.getElementById('stopUpBtn');

  const barEl = shadow.getElementById('barEl');
  const logEl = shadow.getElementById('logEl');
  const doneEl = shadow.getElementById('doneEl');

  let aborted = false;

  shadow.getElementById('closeBtn').onclick = () => {
    aborted = true;
    host.remove();
  };

  const log = (msg) => {
    const p = document.createElement('div');
    p.textContent = msg;
    logEl.appendChild(p);
    logEl.scrollTop = logEl.scrollHeight;
  };

  const HIST_KEY = '__k12_grade_uploaded_v1__';
  const loadDoneSet = () => {
    try {
      const arr = JSON.parse(localStorage.getItem(HIST_KEY) || '[]');
      return new Set(Array.isArray(arr) ? arr : []);
    } catch {
      return new Set();
    }
  };
  const saveDoneSet = (set) => {
    try { localStorage.setItem(HIST_KEY, JSON.stringify(Array.from(set))); } catch {}
  };
  let doneHistory = loadDoneSet();
  upClearHist.onclick = () => {
    doneHistory = new Set();
    saveDoneSet(doneHistory);
    log('Đã xóa lịch sử các file đã đẩy.');
  };

  const switchMode = (m) => {
    tabDownload.classList.toggle('active', m === 'download');
    tabUpload.classList.toggle('active', m === 'upload');
    paneDownload.style.display = m === 'download' ? 'block' : 'none';
    paneUpload.style.display = m === 'upload' ? 'block' : 'none';
    doneEl.style.display = 'none';
  };
  tabDownload.onclick = () => switchMode('download');
  tabUpload.onclick = () => switchMode('upload');

  // Extract page parameters
  const pathParts = location.pathname.split('/').filter(Boolean);
  const schoolCode = pathParts[0] || '79000807';
  const urlParams = new URLSearchParams(location.search);
  let securityToken =
    document.querySelector('input[name="securityToken"]')?.value ||
    urlParams.get('securityToken') ||
    '';

  const allScriptsText = Array.from(document.scripts).map((s) => s.textContent || '').join('\\n');
  let siteId = urlParams.get('site') || (allScriptsText.match(/site=(\\d+)/) || [])[1] || '2003502';
  let groupId = (allScriptsText.match(/groupId=([a-f0-9]{24})/i) || [])[1] || '';
  let accountId = (allScriptsText.match(/accountId['":\\s=]+([a-f0-9]{24})/i) || [])[1] || '';

  function extractSelectOptions(doc, selectName) {
    const sel = doc.querySelector(\`select[name="\${selectName}"]\`);
    if (!sel) return [];
    return Array.from(sel.options)
      .filter((o) => {
        const v = clean(o.value);
        const t = clean(o.textContent);
        return v !== '' && v !== '0' && !/^--/.test(t) && !/^Ch[oọ]n\\s/i.test(t);
      })
      .map((o) => ({ value: clean(o.value), label: clean(o.textContent) }));
  }

  function detectFileExt(u8, fallbackName = '') {
    if (u8.length >= 2 && u8[0] === 0x50 && u8[1] === 0x4b) return 'xlsx';
    if (u8.length >= 4 && u8[0] === 0xd0 && u8[1] === 0xcf && u8[2] === 0x11 && u8[3] === 0xe0) return 'xls';
    const head = new TextDecoder('utf-8', { fatal: false }).decode(u8.slice(0, 400));
    if (/<table|<html/i.test(head)) return 'xls';
    if (/STT|Họ và tên|Mã học sinh/i.test(head)) return 'csv';
    const extMatch = fallbackName.match(/\\.(xlsx|xls|csv)$/i);
    return extMatch ? extMatch[1].toLowerCase() : null;
  }

  function extractCdFilename(cd) {
    if (!cd) return '';
    const m = cd.match(/filename\\*?=(?:UTF-8'')?["']?([^;"'\\n]+)/i);
    return m ? decodeURIComponent(m[1].trim()) : '';
  }

  let gradeOptions = extractSelectOptions(document, 'filters[grades]');
  if (gradeOptions.length === 0) {
    gradeOptions = [
      { value: '10', label: 'Khối 10' },
      { value: '11', label: 'Khối 11' },
      { value: '12', label: 'Khối 12' },
    ];
  }
  const initialSubjectOptions = extractSelectOptions(document, 'filters[codeSubject]');

  if (initialSubjectOptions.length === 0) {
    statusEl.innerHTML = '<span style="color:#dc2626;font-weight:700;">Không tìm thấy danh sách môn học!</span> Thầy/cô hãy mở đúng trang <b>Kết quả học tập &gt; Bảng điểm</b> trên K12Online rồi bấm lại công cụ này.';
    return;
  }

  function parseClassListJson(payload) {
    const out = [];
    const seen = new Set();
    const add = (id, name) => {
      const v = clean(id);
      const l = clean(name);
      if (!v || !l || /^--/.test(l) || /^Ch[oọ]n\\s/i.test(l) || seen.has(v)) return;
      seen.add(v);
      out.push({ value: v, label: l });
    };
    const walk = (node) => {
      if (!node || typeof node !== 'object') return;
      if (Array.isArray(node)) {
        for (const item of node) {
          if (item && typeof item === 'object') {
            const id = item.id || item._id || item.value || item.classroomId || item.code || '';
            const label = item.title || item.name || item.text || item.label || item.className || '';
            if (id && label) add(id, label);
          }
        }
        return;
      }
      for (const k of ['items', 'data', 'results', 'list', 'rows', 'records']) {
        if (node[k] && typeof node[k] === 'object') {
          walk(node[k]);
          if (out.length > 0) return;
        }
      }
      for (const [k, v] of Object.entries(node)) {
        if (typeof v === 'string' && /^(10|11|12)[A-Za-z]\\d+/.test(clean(v))) {
          add(k, v);
        } else if (v && typeof v === 'object' && !Array.isArray(v)) {
          const id = v.id || v._id || v.value || k;
          const label = v.title || v.name || v.text || v.label || v.className || '';
          if (id && label) add(id, label);
        }
      }
    };
    walk(payload);
    return out;
  }

  const classesCacheByGrade = new Map();
  async function fetchClassesForGrade(gradeVal) {
    if (classesCacheByGrade.has(gradeVal)) return classesCacheByGrade.get(gradeVal);

    const curGrade = document.querySelector('select[name="filters[grades]"]')?.value || '';
    if (curGrade === gradeVal) {
      const local = extractSelectOptions(document, 'filters[classroomId]');
      if (local.length > 0) {
        classesCacheByGrade.set(gradeVal, local);
        return local;
      }
    }

    const apiBase = \`\${location.origin}/\${schoolCode}/api/LMS/Classroom/SchoolYearClass/selectList\`;
    const qs = new URLSearchParams({
      'filters[getAll]': '1',
      'filters[grades]': gradeVal,
      site: siteId,
    });
    if (securityToken) qs.set('securityToken', securityToken);

    for (const req of [
      { url: \`\${apiBase}?\${qs.toString()}\`, init: { method: 'GET', credentials: 'include' } },
      {
        url: apiBase,
        init: {
          method: 'POST',
          credentials: 'include',
          headers: { 'Content-Type': 'application/x-www-form-urlencoded; charset=UTF-8', 'X-Requested-With': 'XMLHttpRequest' },
          body: qs.toString(),
        },
      },
    ]) {
      try {
        const res = await fetch(req.url, req.init);
        const txt = await res.text();
        if (/^\\s*[\\{\\[]/.test(txt)) {
          const parsed = parseClassListJson(JSON.parse(txt));
          if (parsed.length > 0) {
            classesCacheByGrade.set(gradeVal, parsed);
            return parsed;
          }
        }
      } catch {}
    }

    if (window.VHV && window.jQuery) {
      try {
        const classesViaVhv = await new Promise((resolve) => {
          const wrap = document.createElement('div');
          wrap.style.cssText = 'position:fixed;left:-9999px;top:-9999px;visibility:hidden;';
          const tmpSel = document.createElement('select');
          tmpSel.id = '__k12_tmp_cls_' + gradeVal;
          wrap.appendChild(tmpSel);
          document.body.appendChild(wrap);

          const cleanup = () => { try { wrap.remove(); } catch {} };
          const timer = setTimeout(() => {
            const opts = Array.from(tmpSel.options)
              .filter((o) => clean(o.value) && !/^--/.test(clean(o.textContent)))
              .map((o) => ({ value: clean(o.value), label: clean(o.textContent) }));
            cleanup();
            resolve(opts);
          }, 2200);

          window.VHV.load('Common.Input.Select', function () {
            try {
              const inst = new window.VHV.Common.Input.Select(window.jQuery(tmpSel), {
                type: 'Form.Select',
                class: 'form-control',
                name: 'filters[classroomId]',
                service: 'LMS.Classroom.SchoolYearClass.selectList',
                description: '-- Chọn lớp học --',
                filters: { getAll: '1', grades: gradeVal },
                mid: 4003,
                moduleId: 4003,
              });
              inst.draw();
              const poll = setInterval(() => {
                if (tmpSel.options.length > 1) {
                  clearInterval(poll);
                  clearTimeout(timer);
                  const opts = Array.from(tmpSel.options)
                    .filter((o) => clean(o.value) && !/^--/.test(clean(o.textContent)))
                    .map((o) => ({ value: clean(o.value), label: clean(o.textContent) }));
                  cleanup();
                  resolve(opts);
                }
              }, 100);
            } catch {
              clearTimeout(timer);
              cleanup();
              resolve([]);
            }
          });
        });
        if (classesViaVhv.length > 0) {
          classesCacheByGrade.set(gradeVal, classesViaVhv);
          return classesViaVhv;
        }
      } catch {}
    }
    return [];
  }

  // Build dynamic Subject checklist from ALL subjects in K12's dropdown
  const subjectEntries = [...initialSubjectOptions].sort((a, b) => {
    const aDef = DEFAULT_SUBJECT_KEYS.has(normSubjKey(a.label)) ? 0 : 1;
    const bDef = DEFAULT_SUBJECT_KEYS.has(normSubjKey(b.label)) ? 0 : 1;
    if (aDef !== bDef) return aDef - bDef;
    return a.label.localeCompare(b.label, 'vi');
  });

  const subjectCheckedSet = new Set(
    subjectEntries
      .filter((s) => DEFAULT_SUBJECT_KEYS.has(normSubjKey(s.label)))
      .map((s) => s.value)
  );

  function renderSubjectChecklist() {
    const q = clean(subjSearchInp.value).toLowerCase();
    subjGridEl.textContent = '';
    for (const s of subjectEntries) {
      if (q && !s.label.toLowerCase().includes(q)) continue;
      const lbl = document.createElement('label');
      lbl.className = 'chk-item';
      lbl.title = s.label;
      const cb = document.createElement('input');
      cb.type = 'checkbox';
      cb.value = s.value;
      cb.checked = subjectCheckedSet.has(s.value);
      cb.onchange = () => {
        if (cb.checked) subjectCheckedSet.add(s.value);
        else subjectCheckedSet.delete(s.value);
        updateSubjCountLabel();
      };
      const sp = document.createElement('span');
      sp.textContent = s.label;
      lbl.appendChild(cb);
      lbl.appendChild(sp);
      subjGridEl.appendChild(lbl);
    }
    updateSubjCountLabel();
  }

  function updateSubjCountLabel() {
    subjCountLabel.textContent = \`Các môn trên K12 (đã chọn \${subjectCheckedSet.size}/\${subjectEntries.length} môn):\`;
  }

  subjSearchInp.oninput = renderSubjectChecklist;
  shadow.getElementById('subjDefaultBtn').onclick = () => {
    subjectCheckedSet.clear();
    subjectEntries.forEach((s) => {
      if (DEFAULT_SUBJECT_KEYS.has(normSubjKey(s.label))) subjectCheckedSet.add(s.value);
    });
    renderSubjectChecklist();
  };
  shadow.getElementById('subjAllBtn').onclick = () => {
    subjectEntries.forEach((s) => subjectCheckedSet.add(s.value));
    renderSubjectChecklist();
  };
  shadow.getElementById('subjNoneBtn').onclick = () => {
    subjectCheckedSet.clear();
    renderSubjectChecklist();
  };
  renderSubjectChecklist();

  // Dynamic Class checklist for Mode 1
  let allSchoolClasses = [];
  const classCheckedSet = new Set();

  function getClassesForSelectedGrade() {
    const g = gradeScopeEl.value;
    return g === 'ALL'
      ? allSchoolClasses
      : allSchoolClasses.filter((c) => c.grade === g || c.label.startsWith(g));
  }

  function renderClassChecklist() {
    const gClasses = getClassesForSelectedGrade();
    const q = clean(clsSearchInp.value).toLowerCase();

    const prevQuick = classQuickPick.value;
    classQuickPick.innerHTML = '<option value="MULTI">Theo danh sách lớp đã tích bên dưới</option>';
    gClasses.forEach((c) => {
      const o = document.createElement('option');
      o.value = c.value;
      o.textContent = c.label;
      classQuickPick.appendChild(o);
    });
    if (gClasses.some((c) => c.value === prevQuick)) classQuickPick.value = prevQuick;

    clsGridEl.textContent = '';
    for (const c of gClasses) {
      if (q && !c.label.toLowerCase().includes(q)) continue;
      const lbl = document.createElement('label');
      lbl.className = 'chk-item';
      const cb = document.createElement('input');
      cb.type = 'checkbox';
      cb.value = c.value;
      cb.checked = classCheckedSet.has(c.value);
      cb.onchange = () => {
        if (cb.checked) classCheckedSet.add(c.value);
        else classCheckedSet.delete(c.value);
        classQuickPick.value = 'MULTI';
        updateClsCountLabel();
      };
      const sp = document.createElement('span');
      sp.textContent = c.label;
      lbl.appendChild(cb);
      lbl.appendChild(sp);
      clsGridEl.appendChild(lbl);
    }
    updateClsCountLabel();
  }

  function updateClsCountLabel() {
    const gClasses = getClassesForSelectedGrade();
    const selectedInGrade = gClasses.filter((c) => classCheckedSet.has(c.value)).length;
    clsCountLabel.textContent = \`Lọc theo Lớp học (đã chọn \${selectedInGrade}/\${gClasses.length} lớp):\`;
  }

  classQuickPick.onchange = () => {
    const val = classQuickPick.value;
    if (val !== 'MULTI') {
      clsBoxEl.style.opacity = '0.55';
    } else {
      clsBoxEl.style.opacity = '1';
    }
  };
  gradeScopeEl.onchange = () => {
    const gClasses = getClassesForSelectedGrade();
    classCheckedSet.clear();
    gClasses.forEach((c) => classCheckedSet.add(c.value));
    classQuickPick.value = 'MULTI';
    clsBoxEl.style.opacity = '1';
    renderClassChecklist();
  };
  clsSearchInp.oninput = renderClassChecklist;
  shadow.getElementById('clsAllBtn').onclick = () => {
    getClassesForSelectedGrade().forEach((c) => classCheckedSet.add(c.value));
    classQuickPick.value = 'MULTI';
    clsBoxEl.style.opacity = '1';
    renderClassChecklist();
  };
  shadow.getElementById('clsNoneBtn').onclick = () => {
    getClassesForSelectedGrade().forEach((c) => classCheckedSet.delete(c.value));
    classQuickPick.value = 'MULTI';
    clsBoxEl.style.opacity = '1';
    renderClassChecklist();
  };

  // Preload all classes across Grades 10, 11, 12 in parallel
  paneDownload.style.display = 'block';
  const loadedGrades = await Promise.all(
    gradeOptions.map(async (g) => {
      const list = await fetchClassesForGrade(g.value);
      return list.map((c) => ({ ...c, grade: g.value }));
    })
  );
  allSchoolClasses = loadedGrades
    .flat()
    .sort((a, b) => a.label.localeCompare(b.label, 'vi', { numeric: true }));
  allSchoolClasses.forEach((c) => classCheckedSet.add(c.value));
  renderClassChecklist();

  statusEl.innerHTML = \`Sẵn sàng! Đã tải <b>\${allSchoolClasses.length} lớp</b> (\${gradeOptions.length} khối) và <b>\${subjectEntries.length} môn</b> từ K12Online (mặc định tích sẵn \${subjectCheckedSet.size} môn chính).\`;

  let importFormMeta = null;
  async function resolveImportFormMeta(sampleGrade = '10', sampleClassId = '', sampleSubjectCode = '08') {
    if (importFormMeta) return importFormMeta;
    const meta = {
      groupId: groupId || '5f86cf5382485b49be6da39d',
      securityToken: securityToken,
      accountId: accountId,
      submitFormId: '14002',
      moduleId: '14002',
    };
    try {
      const formUrl = \`\${location.origin}/\${schoolCode}/?&module=Content.Listing&moduleId=14002&site=\${encodeURIComponent(siteId)}\`;
      const body = new URLSearchParams({
        m: '',
        grandParentModuleId: '3',
        gridModuleParentId: '10002',
        sizeLimit: '10485760',
        hasData: '',
        sampleExportService: 'Software.School.Learning.Admin.ResultStudy.ScoreImport.sampleExport',
        submitService: 'Software.School.Learning.Admin.ResultStudy.ScoreImport.importExcel',
        'options[itemsPerPage]': '20',
        'options[pageNo]': '1',
        'options[type]': 'TrainingAccount',
        layout: 'Software.School.Learning.Admin.ResultStudy.TrainingAccount.importForm',
        'filters[grades]': sampleGrade,
        'filters[classroomId]': sampleClassId,
        'filters[codeSubject]': sampleSubjectCode,
        site: siteId,
      });
      const res = await fetch(formUrl, {
        method: 'POST',
        credentials: 'include',
        headers: {
          'Content-Type': 'application/x-www-form-urlencoded; charset=UTF-8',
          'X-Requested-With': 'XMLHttpRequest',
        },
        body: body.toString(),
      });
      const html = await res.text();
      const mG = html.match(/groupId=([a-f0-9]{24})/i);
      if (mG) meta.groupId = mG[1];
      const doc = new DOMParser().parseFromString(html, 'text/html');
      const tok = doc.querySelector('input[name="securityToken"]')?.value;
      if (tok) meta.securityToken = tok;
      const acc = doc.querySelector('input[name="accountId"]')?.value || (html.match(/accountId['":\\s=]+([a-f0-9]{24})/i) || [])[1];
      if (acc) meta.accountId = acc;
      const mod = doc.querySelector('input[name="moduleId"]')?.value;
      if (mod) {
        meta.moduleId = mod;
        meta.submitFormId = doc.querySelector('input[name="submitFormId"]')?.value || mod;
      }
    } catch {}
    importFormMeta = meta;
    return meta;
  }

  // ==================== MODE 1: BATCH DOWNLOAD ====================
  let finalZipBlob = null;
  let finalZipName = 'K12_Mau_BangDiem.zip';

  const triggerZipSave = () => {
    if (!finalZipBlob) return;
    const url = URL.createObjectURL(finalZipBlob);
    const a = document.createElement('a');
    a.href = url;
    a.download = finalZipName;
    host.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 5000);
  };

  shadow.getElementById('redownloadBtn').onclick = triggerZipSave;

  startBtn.onclick = async () => {
    aborted = false;
    startBtn.disabled = true;
    startBtn.textContent = 'Đang tải...';
    stopDlBtn.style.display = 'inline-block';
    stopDlBtn.disabled = false;
    stopDlBtn.textContent = 'Dừng & Lưu ngay';
    doneEl.style.display = 'none';
    logEl.textContent = '';
    barEl.style.width = '0%';

    const zipEntries = [];
    const manifest = [];

    try {
      const targetSubjects = subjectEntries.filter((s) => subjectCheckedSet.has(s.value));
      if (targetSubjects.length === 0) {
        statusEl.innerHTML = '<span style="color:#dc2626;font-weight:700;">Chưa chọn môn học nào để tải!</span>';
        return;
      }

      const gClasses = getClassesForSelectedGrade();
      let allClassTasks = [];
      if (classQuickPick.value !== 'MULTI') {
        const picked = gClasses.find((c) => c.value === classQuickPick.value);
        if (picked) allClassTasks = [{ grade: picked.grade, classId: picked.value, className: picked.label }];
      } else {
        allClassTasks = gClasses
          .filter((c) => classCheckedSet.has(c.value))
          .map((c) => ({ grade: c.grade, classId: c.value, className: c.label }));
      }

      if (allClassTasks.length === 0) {
        statusEl.innerHTML = '<span style="color:#dc2626;font-weight:700;">Chưa chọn lớp nào để tải!</span>';
        return;
      }

      log(\`Đã chọn \${allClassTasks.length} lớp × \${targetSubjects.length} môn: \${targetSubjects.map((s) => s.label).join(', ')}\`);

      const meta = await resolveImportFormMeta(
        allClassTasks[0].grade,
        allClassTasks[0].classId,
        targetSubjects[0].value
      );
      log(\`Đã kết nối máy chủ K12Online, bắt đầu tải \${allClassTasks.length * targetSubjects.length} bảng điểm mẫu...\`);

      const jobs = [];
      for (const cls of allClassTasks) {
        for (const subj of targetSubjects) {
          jobs.push({ ...cls, codeSubject: subj.value, subjectName: subj.label });
        }
      }

      let completed = 0;
      const total = jobs.length;
      const queue = [...jobs];

      const worker = async () => {
        while (queue.length > 0 && !aborted) {
          const job = queue.shift();
          try {
            const exportUrl =
              \`\${location.origin}/\${schoolCode}/api/Software/School/Learning/Admin/ResultStudy/ScoreImport/sampleExport\` +
              \`?isSample=1&m=&site=\${encodeURIComponent(siteId)}&groupId=\${encodeURIComponent(meta.groupId)}&hasData=\` +
              \`&options[itemsPerPage]=20&options[pageNo]=1&options[type]=TrainingAccount\` +
              \`&filters[grades]=\${encodeURIComponent(job.grade)}\` +
              \`&filters[classroomId]=\${encodeURIComponent(job.classId)}\` +
              \`&filters[codeSubject]=\${encodeURIComponent(job.codeSubject)}\`;

            const res = await fetch(exportUrl, { credentials: 'include' });
            const ct = (res.headers.get('content-type') || '').toLowerCase();
            const cd = res.headers.get('content-disposition') || '';
            if (res.ok && !ct.includes('json')) {
              const u8 = new Uint8Array(await res.arrayBuffer());
              const ext = detectFileExt(u8, extractCdFilename(cd));
              if (ext && u8.length > 0) {
                const clsSafe = safeFile(job.className);
                const subjSafe = safeFile(job.subjectName);
                const filePath = \`\${clsSafe}/\${clsSafe}__\${subjSafe}.\${ext}\`;
                zipEntries.push({ name: filePath, data: u8 });
                manifest.push({
                  filePath,
                  grade: job.grade,
                  className: job.className,
                  subjectName: job.subjectName,
                  classId: job.classId,
                  codeSubject: job.codeSubject,
                  size: u8.length,
                });
                log(\`✓ \${job.className} · \${job.subjectName}\`);
              } else {
                log(\`– Bỏ qua \${job.className} · \${job.subjectName} (không có dữ liệu)\`);
              }
            } else {
              log(\`– Bỏ qua \${job.className} · \${job.subjectName}\`);
            }
          } catch (err) {
            log(\`✗ Lỗi \${job.className} · \${job.subjectName}: \${err.message}\`);
          }

          completed++;
          const pct = Math.round((completed / total) * 100);
          barEl.style.width = pct + '%';
          statusEl.textContent = \`Đang tải: \${completed}/\${total} (\${pct}%) · đã lấy được \${zipEntries.length} file...\`;
          await sleep(40);
        }
      };

      await Promise.all([worker(), worker(), worker(), worker()]);

      if (zipEntries.length === 0) {
        statusEl.innerHTML = '<span style="color:#dc2626;font-weight:700;">Chưa tải được file Excel nào!</span> Kiểm tra lại log bên dưới.';
      } else {
        const manifestBytes = new TextEncoder().encode(JSON.stringify({
          source: 'k12online-grade-collector-v5',
          exportedAt: new Date().toISOString(),
          count: manifest.length,
          files: manifest,
        }, null, 2));
        zipEntries.push({ name: 'manifest.json', data: manifestBytes });

        finalZipBlob = buildZip(zipEntries);
        const today = new Date().toISOString().slice(0, 10);
        finalZipName = \`K12_Mau_BangDiem_\${today}.zip\`;
        triggerZipSave();

        barEl.style.width = '100%';
        statusEl.innerHTML = \`<span style="color:#15803d;font-weight:700;">Hoàn tất! Đã tải \${manifest.length} file vào \${finalZipName}.</span> Hãy thả file .zip này vào mục <b>3. Nhập điểm K12Online</b>.\`;
        doneEl.style.display = 'flex';
      }
    } catch (err) {
      statusEl.innerHTML = '<span style="color:#dc2626;font-weight:700;">Lỗi: </span>' + err.message;
      log('✗ Lỗi: ' + err.message);
    } finally {
      stopDlBtn.style.display = 'none';
      startBtn.disabled = false;
      startBtn.textContent = 'Tải lại';
    }
  };

  stopDlBtn.onclick = () => {
    aborted = true;
    stopDlBtn.disabled = true;
    stopDlBtn.textContent = 'Đang dừng & đóng gói...';
  };

  // ==================== MODE 2: BATCH UPLOAD ====================
  // { fileName, u8, grade, className, subjectName, classId, codeSubject }
  let loadedUploadItems = [];

  upDropBox.onclick = () => upFileInput.click();
  upDropBox.ondragover = (e) => e.preventDefault();
  upDropBox.ondrop = async (e) => {
    e.preventDefault();
    await handleUploadPicker(e.dataTransfer.files);
  };
  upFileInput.onchange = async (e) => {
    await handleUploadPicker(e.target.files);
    e.target.value = '';
  };

  async function handleUploadPicker(fileList) {
    const files = Array.from(fileList || []);
    if (files.length === 0) return;

    loadedUploadItems = [];
    logEl.textContent = '';
    statusEl.textContent = 'Đang đọc danh sách file điểm cần đẩy lên K12...';

    const classMapByNorm = new Map();
    for (const c of allSchoolClasses) {
      classMapByNorm.set(normClass(c.label), { classId: c.value, className: c.label, grade: c.grade });
    }
    const subjByKey = new Map();
    for (const s of initialSubjectOptions) {
      const k = normSubjKey(s.label);
      if (!subjByKey.has(k)) subjByKey.set(k, { codeSubject: s.value, subjectName: s.label });
    }

    const resolveItemMeta = (filePath, hintMeta = null) => {
      const baseName = filePath.split('/').pop();
      let cName = hintMeta?.className || '';
      let sName = hintMeta?.subjectName || '';
      if (!cName || !sName) {
        const stripped = baseName.replace(/\\.(xlsx|xls)$/i, '').replace(/_K12$/i, '');
        const parts = stripped.split('__');
        if (parts.length >= 2) {
          cName = cName || parts[0];
          sName = sName || parts.slice(1).join(' ');
        } else {
          const m = stripped.match(/((?:10|11|12)[A-Za-z]\\d+)/);
          if (m) cName = cName || m[1];
        }
      }
      const clsMatch = classMapByNorm.get(normClass(cName));
      const subjMatch = subjByKey.get(normSubjKey(sName));

      return {
        grade: hintMeta?.grade || clsMatch?.grade || '',
        className: clsMatch?.className || cName,
        subjectName: subjMatch?.subjectName || sName,
        classId: hintMeta?.classId || clsMatch?.classId || '',
        codeSubject: hintMeta?.codeSubject || subjMatch?.codeSubject || '',
      };
    };

    for (const f of files) {
      const low = f.name.toLowerCase();
      const buf = await f.arrayBuffer();
      if (low.endsWith('.zip')) {
        const entries = await readZipEntries(buf);
        const mfEntry = entries.find((e) => e.name.toLowerCase() === 'manifest.json');
        const mfMap = new Map();
        if (mfEntry) {
          try {
            const mfObj = JSON.parse(new TextDecoder().decode(mfEntry.data));
            for (const row of mfObj.files || []) {
              if (row.filePath) mfMap.set(row.filePath, row);
            }
          } catch {}
        }
        for (const ent of entries) {
          if (!/\\.(xlsx|xls)$/i.test(ent.name)) continue;
          const meta = resolveItemMeta(ent.name, mfMap.get(ent.name));
          loadedUploadItems.push({
            fileName: ent.name.split('/').pop(),
            u8: ent.data,
            ...meta,
          });
        }
      } else if (/\\.(xlsx|xls)$/i.test(low)) {
        const meta = resolveItemMeta(f.name);
        loadedUploadItems.push({
          fileName: f.name,
          u8: new Uint8Array(buf),
          ...meta,
        });
      }
    }

    const readyItems = loadedUploadItems.filter((it) => it.classId && it.codeSubject);
    const readyCount = readyItems.length;

    const uniqClasses = Array.from(new Set(readyItems.map((it) => it.className).filter(Boolean)))
      .sort((a, b) => a.localeCompare(b, 'vi', { numeric: true }));
    upClassScope.innerHTML = '<option value="ALL">Tất cả các lớp</option>';
    uniqClasses.forEach((cn) => {
      const o = document.createElement('option');
      o.value = cn;
      o.textContent = cn;
      upClassScope.appendChild(o);
    });

    const uniqSubj = Array.from(new Set(readyItems.map((it) => it.subjectName).filter(Boolean)))
      .sort((a, b) => a.localeCompare(b, 'vi'));
    upSubjectScope.innerHTML = '<option value="ALL">Tất cả các môn</option>';
    uniqSubj.forEach((sn) => {
      const o = document.createElement('option');
      o.value = sn;
      o.textContent = sn;
      upSubjectScope.appendChild(o);
    });

    upPickLabel.textContent = files.length === 1 ? files[0].name : \`Đã chọn \${files.length} file\`;
    upReadyCount.innerHTML = \`Khớp K12: <b>\${readyCount}</b>/\${loadedUploadItems.length} file\`;
    startUploadBtn.disabled = readyCount === 0;
    statusEl.innerHTML = readyCount > 0
      ? \`Đã sẵn sàng <b>\${readyCount}</b> file. Lưu ý: K12 giới hạn tối đa 1 file mỗi 30 giây nên công cụ sẽ tự chờ giữa các file.\`
      : '<span style="color:#dc2626;font-weight:700;">Không khớp được lớp/môn nào!</span> Hãy chọn đúng file .zip xuất ra từ mục 3.';
  }

  async function postOneExcelToK12(item, meta) {
    const fd = new FormData();
    fd.append('fields[classroomId]', item.classId);
    fd.append('fields[codeSubject]', item.codeSubject);
    fd.append('file', new File([item.u8], item.fileName, {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    }));
    fd.append('removeFields[file]', '');
    if (meta.securityToken) fd.append('securityToken', meta.securityToken);
    fd.append('submitFormId', meta.submitFormId);
    fd.append('moduleId', meta.moduleId);
    if (meta.accountId) fd.append('accountId', meta.accountId);

    let importUrl = \`\${location.origin}/api/Software/School/Learning/Admin/ResultStudy/ScoreImport/importExcel?site=\${encodeURIComponent(siteId)}\`;
    let res = await fetch(importUrl, {
      method: 'POST',
      credentials: 'include',
      headers: { 'X-Requested-With': 'XMLHttpRequest' },
      body: fd,
    });
    if (res.status === 404) {
      importUrl = \`\${location.origin}/\${schoolCode}/api/Software/School/Learning/Admin/ResultStudy/ScoreImport/importExcel?site=\${encodeURIComponent(siteId)}\`;
      res = await fetch(importUrl, {
        method: 'POST',
        credentials: 'include',
        headers: { 'X-Requested-With': 'XMLHttpRequest' },
        body: fd,
      });
    }
    const txt = await res.text();
    let data = null;
    try { data = JSON.parse(txt); } catch {}
    if (!data || data.status !== 'SUCCESS' || !data.taskId) {
      throw new Error(data?.message || data?.error || txt.slice(0, 120) || 'Không gửi được file');
    }

    const checkUrl = \`\${location.origin}/api/Data/TaskQueue/Account/TaskQueue/check\`;
    for (let attempt = 0; attempt < 40; attempt++) {
      await sleep(500);
      const qBody = new URLSearchParams({
        id: data.taskId,
        site: siteId,
      });
      if (meta.accountId) qBody.set('accountId', meta.accountId);
      if (meta.securityToken) qBody.set('securityToken', meta.securityToken);

      const cRes = await fetch(checkUrl, {
        method: 'POST',
        credentials: 'include',
        headers: {
          'Content-Type': 'application/x-www-form-urlencoded; charset=UTF-8',
          'X-Requested-With': 'XMLHttpRequest',
        },
        body: qBody.toString(),
      });
      const cTxt = await cRes.text();
      try {
        const cObj = JSON.parse(cTxt);
        if (Number(cObj.status) === 1) {
          return cObj.responseText || 'Nhập dữ liệu thành công';
        }
        if (Number(cObj.status) >= 2 || /lỗi|thất bại|fail|error/i.test(cObj.responseText || '')) {
          throw new Error(cObj.responseText || 'K12 báo lỗi khi nhập file');
        }
      } catch (e) {
        if (e.message && !e.message.includes('JSON')) throw e;
      }
    }
    return 'Đã gửi lên hàng đợi K12';
  }

  async function waitWithCountdown(seconds, prefixText) {
    for (let s = seconds; s > 0 && !aborted; s--) {
      statusEl.textContent = \`\${prefixText} · chờ \${s}s...\`;
      await sleep(1000);
    }
  }

  startUploadBtn.onclick = async () => {
    const gScope = upGradeScope.value;
    const cScope = upClassScope.value;
    const sScope = upSubjectScope.value;
    const skipDone = upSkipDone.checked;
    const delaySec = Math.max(1, Math.min(120, Number(upDelaySec.value) || 31));

    const targets = loadedUploadItems.filter((it) => {
      if (!it.classId || !it.codeSubject) return false;
      if (gScope !== 'ALL' && it.grade !== gScope && !it.className.startsWith(gScope)) return false;
      if (cScope !== 'ALL' && it.className !== cScope) return false;
      if (sScope !== 'ALL' && it.subjectName !== sScope) return false;
      if (skipDone && doneHistory.has(it.classId + '::' + it.codeSubject)) return false;
      return true;
    });
    if (targets.length === 0) {
      statusEl.innerHTML = '<span style="color:#d97706;font-weight:700;">Không còn file nào cần đẩy!</span> (Có thể các file này đã được đẩy xong trước đó — bấm "Xóa nhớ" nếu muốn đẩy lại).';
      return;
    }

    aborted = false;
    startUploadBtn.disabled = true;
    startUploadBtn.textContent = 'Đang đẩy điểm lên K12...';
    stopUpBtn.style.display = 'inline-block';
    stopUpBtn.disabled = false;
    stopUpBtn.textContent = 'Dừng đẩy';
    logEl.textContent = '';
    barEl.style.width = '0%';

    let okCount = 0;
    let errCount = 0;

    try {
      const meta = await resolveImportFormMeta(
        targets[0].grade || '10',
        targets[0].classId,
        targets[0].codeSubject
      );

      for (let i = 0; i < targets.length && !aborted; i++) {
        const item = targets[i];
        const etaMin = Math.ceil(((targets.length - i) * delaySec) / 60);
        statusEl.textContent = \`Đang gửi [\${i + 1}/\${targets.length}] \${item.className} · \${item.subjectName} (còn ~\${etaMin} phút)...\`;

        let success = false;
        let lastErr = '';
        for (let attempt = 1; attempt <= 3 && !aborted; attempt++) {
          try {
            const msg = await postOneExcelToK12(item, meta);
            doneHistory.add(item.classId + '::' + item.codeSubject);
            saveDoneSet(doneHistory);
            okCount++;
            success = true;
            log(\`✓ [\${i + 1}/\${targets.length}] \${item.className} · \${item.subjectName}: \${msg}\`);
            break;
          } catch (err) {
            lastErr = err.message || 'Lỗi không xác định';
            if (/tần suất|30s|chờ thêm/i.test(lastErr) && attempt < 3) {
              log(\`⏳ \${item.className} · \${item.subjectName}: K12 yêu cầu chờ 30s, tự thử lại lần \${attempt + 1}...\`);
              await waitWithCountdown(delaySec, \`[\${i + 1}/\${targets.length}] Đợi giới hạn 30s của K12\`);
            } else {
              break;
            }
          }
        }

        if (!success && !aborted) {
          errCount++;
          log(\`✗ [\${i + 1}/\${targets.length}] \${item.className} · \${item.subjectName}: \${lastErr}\`);
        }

        const pct = Math.round(((i + 1) / targets.length) * 100);
        barEl.style.width = pct + '%';

        if (i < targets.length - 1 && !aborted) {
          const nextItem = targets[i + 1];
          await waitWithCountdown(
            delaySec,
            \`Đã xong \${i + 1}/\${targets.length} (Thành công: \${okCount}) · Kế tiếp: \${nextItem.className} · \${nextItem.subjectName}\`
          );
        }
      }

      barEl.style.width = aborted ? barEl.style.width : '100%';
      statusEl.innerHTML = aborted
        ? \`<span style="color:#d97706;font-weight:700;">Đã tạm dừng!</span> Đã đẩy <b>\${okCount}/\${targets.length}</b> file (lần sau bấm đẩy lại sẽ tự đi tiếp các file còn lại).\`
        : \`<span style="color:#15803d;font-weight:700;">Hoàn tất! Đã đẩy \${okCount}/\${targets.length} bảng điểm lên K12Online</span>\${errCount ? \` (\${errCount} lỗi — xem log bên dưới)\` : '!'}\`;
    } catch (err) {
      statusEl.innerHTML = '<span style="color:#dc2626;font-weight:700;">Lỗi: </span>' + err.message;
      log('✗ Lỗi: ' + err.message);
    } finally {
      stopUpBtn.style.display = 'none';
      startUploadBtn.disabled = false;
      startUploadBtn.textContent = 'Đẩy tiếp các file còn lại';
    }
  };

  stopUpBtn.onclick = () => {
    aborted = true;
    stopUpBtn.disabled = true;
    stopUpBtn.textContent = 'Đang dừng...';
  };
})();`;
}

/**
 * Minifies the collector code into a javascript: URL for Bookmarklet dragging.
 */
export function getK12GradeBookmarkletHref() {
  const code = getK12GradeCollectorCode();
  const compact = code
    .replace(/^\s*\/\/.*$/gm, '')
    .replace(/\s+/g, ' ')
    .trim();
  return `javascript:${encodeURIComponent(compact)}`;
}
