/**
 * Generates a self-contained browser script (for Console or Bookmarklet)
 * that runs on hcm.k12online.vn while the user is logged in,
 * scans all classes in "Ký chốt sổ đầu bài", and downloads a clean JSON file
 * for the Logbook Ranking page.
 *
 * Uses an isolated Shadow DOM container so K12Online's global CSS/MutationObserver
 * (e.g. Common.Input.Select.js) never hijacks our UI or causes layout flicker.
 */

export function getK12CollectorCode() {
  return `(async function () {
  const HOST_ID = '__k12_logbook_collector_host__';
  const old = document.getElementById(HOST_ID);
  if (old) old.remove();

  if (!location.hostname.includes('k12online.vn')) {
    alert('Vui lòng mở trang "Ký chốt sổ đầu bài" trên hcm.k12online.vn trước khi chạy công cụ này!');
    return;
  }

  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const clean = (s) => String(s || '').replace(/\\u00A0/g, ' ').replace(/\\s+/g, ' ').trim();

  // Create isolated Shadow DOM UI so K12Online scripts/CSS cannot interfere or cause flicker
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
        padding: 16px;
      }
      .card {
        background: #ffffff;
        border-radius: 14px;
        max-width: 520px; width: 100%;
        padding: 22px;
        box-shadow: 0 20px 45px rgba(0, 0, 0, 0.32);
        color: #0f172a;
      }
      .head {
        display: flex; justify-content: space-between; align-items: center;
        margin-bottom: 10px;
      }
      .head h3 { margin: 0; font-size: 17px; color: #1e3a8a; }
      .close-btn {
        border: none; background: #f1f5f9; border-radius: 8px;
        width: 30px; height: 30px; cursor: pointer; font-size: 16px;
        color: #334155;
      }
      .close-btn:hover { background: #e2e8f0; }
      .status {
        font-size: 13.5px; color: #334155;
        margin-bottom: 14px; min-height: 20px; line-height: 1.45;
      }
      .controls { display: none; margin-bottom: 14px; }
      .label {
        display: block; font-size: 13px; font-weight: 600; margin-bottom: 6px;
      }
      .week-select {
        width: 100%; padding: 8px 10px;
        border: 1px solid #cbd5e1; border-radius: 8px;
        font-size: 13.5px; margin-bottom: 12px;
        background: #fff; color: #0f172a;
      }
      .start-btn {
        width: 100%; padding: 10px 14px;
        border: none; border-radius: 9px;
        background: #2563eb; color: #fff;
        font-weight: 700; font-size: 14px; cursor: pointer;
      }
      .start-btn:hover:not(:disabled) { background: #1d4ed8; }
      .start-btn:disabled { opacity: 0.65; cursor: not-allowed; }
      .track {
        background: #e2e8f0; border-radius: 999px;
        height: 10px; overflow: hidden; margin-bottom: 10px;
      }
      .bar {
        width: 0%; height: 100%; background: #16a34a;
        transition: width 0.15s linear;
      }
      .log {
        font-size: 12px; color: #475569;
        height: 110px; overflow-y: auto;
        background: #f8fafc; border: 1px solid #e2e8f0;
        border-radius: 8px; padding: 8px 10px;
      }
      .log div { margin-bottom: 2px; }
      .done-actions {
        display: none; margin-top: 12px; gap: 8px; flex-wrap: wrap;
      }
      .btn-green {
        flex: 1; padding: 9px 12px; border: none; border-radius: 8px;
        background: #15803d; color: #fff; font-weight: 600; cursor: pointer;
      }
      .btn-outline {
        flex: 1; padding: 9px 12px; border: 1px solid #cbd5e1; border-radius: 8px;
        background: #fff; color: #0f172a; font-weight: 600; cursor: pointer;
      }
    </style>
    <div class="backdrop">
      <div class="card">
        <div class="head">
          <h3>Thu thập Sổ đầu bài toàn trường (K12Online)</h3>
          <button id="closeBtn" class="close-btn" type="button">×</button>
        </div>
        <div id="statusEl" class="status">Đang đọc danh sách lớp từ K12Online...</div>
        <div id="controlsEl" class="controls">
          <label class="label" for="weekSel">Chọn tuần cần lấy số liệu:</label>
          <select id="weekSel" class="week-select"></select>
          <button id="startBtn" class="start-btn" type="button">Bắt đầu quét toàn bộ các lớp</button>
        </div>
        <div class="track"><div id="barEl" class="bar"></div></div>
        <div id="logEl" class="log"></div>
        <div id="doneEl" class="done-actions">
          <button id="redownloadBtn" class="btn-green" type="button">Tải lại file JSON</button>
          <button id="copyBtn" class="btn-outline" type="button">Copy JSON</button>
        </div>
      </div>
    </div>
  \`;
  document.documentElement.appendChild(host);

  const statusEl = shadow.getElementById('statusEl');
  const controlsEl = shadow.getElementById('controlsEl');
  const weekSelectEl = shadow.getElementById('weekSel');
  const startBtn = shadow.getElementById('startBtn');
  const barEl = shadow.getElementById('barEl');
  const logEl = shadow.getElementById('logEl');
  const doneActionsEl = shadow.getElementById('doneEl');
  shadow.getElementById('closeBtn').onclick = () => host.remove();

  const log = (msg) => {
    const p = document.createElement('div');
    p.textContent = msg;
    logEl.appendChild(p);
    logEl.scrollTop = logEl.scrollHeight;
  };

  const pathParts = location.pathname.split('/').filter(Boolean);
  const schoolCode = pathParts[0] || '79000807';
  const urlParams = new URLSearchParams(location.search);
  const siteId = urlParams.get('site') || '2003502';
  const menuId = urlParams.get('menuId') || '';
  const mParam = urlParams.get('m') || '';

  function findWeekSelect(doc) {
    const selects = Array.from(doc.querySelectorAll('select'));
    return (
      selects.find((sel) =>
        Array.from(sel.options).some((opt) => /Tuần\\s*\\d+/i.test(opt.textContent || ''))
      ) || null
    );
  }

  function extractClassesFromDoc(doc) {
    const found = [];
    const seen = new Set();
    const links = doc.querySelectorAll('a[href*="/Classroom/detail/"]');
    links.forEach((a) => {
      const href = a.getAttribute('href') || '';
      const idMatch = href.match(/\\/Classroom\\/detail\\/([a-f0-9]+)/i);
      if (!idMatch) return;
      const id = idMatch[1];
      if (seen.has(id)) return;
      seen.add(id);

      const tr = a.closest('tr');
      let className = '';
      let summaryTotalPeriods = null;
      let summarySigned = null;
      let summaryScore = null;
      if (tr) {
        const tds = Array.from(tr.querySelectorAll('td'));
        for (const td of tds) {
          const t = clean(td.textContent);
          if (/^(10|11|12)[A-Za-z]\\d+/.test(t)) {
            className = t;
            break;
          }
        }
        const rowText = clean(tr.textContent);
        const mTot = rowText.match(/Tổng\\s*tiết\\s*:\\s*(\\d+)/i);
        const mSig = rowText.match(/SL\\s*GVBM\\s*đã\\s*ký\\s*:\\s*(\\d+)/i);
        const mScr = rowText.match(/Tổng\\s*xếp\\s*loại\\s*:\\s*([0-9]+(?:[.,][0-9]+)?)/i);
        if (mTot) summaryTotalPeriods = Number(mTot[1]);
        if (mSig) summarySigned = Number(mSig[1]);
        if (mScr) summaryScore = Number(mScr[1].replace(',', '.'));
      }
      const absUrl = new URL(href, location.origin).href;
      found.push({ classroomId: id, className, detailUrl: absUrl, summaryTotalPeriods, summarySigned, summaryScore });
    });
    return found;
  }

  function findListFormParams(doc) {
    const forms = Array.from(doc.querySelectorAll('form'));
    for (const form of forms) {
      const inputs = Array.from(form.querySelectorAll('input, select'));
      const map = {};
      inputs.forEach((el) => {
        if (el.name) map[el.name] = el.value || '';
      });
      if (map.service || map.widgetCode || String(map.page || '').includes('ClassLogbook')) {
        return { form, map };
      }
    }
    return null;
  }

  async function postRedraw(pageName, paramsObj) {
    const modId = paramsObj.moduleId || '3';
    const endpoint = \`\${location.origin}/\${schoolCode}/?module=Content.Listing&moduleId=\${encodeURIComponent(modId)}&cmd=redraw&site=\${encodeURIComponent(siteId)}&url_mode=rewrite&submitFormId=\${encodeURIComponent(modId)}&page=\${encodeURIComponent(pageName)}\`;
    const body = new URLSearchParams();
    Object.entries(paramsObj).forEach(([k, v]) => {
      if (v !== undefined && v !== null) body.set(k, String(v));
    });
    const res = await fetch(endpoint, {
      method: 'POST',
      credentials: 'include',
      headers: {
        'Content-Type': 'application/x-www-form-urlencoded; charset=UTF-8',
        'X-Requested-With': 'XMLHttpRequest',
      },
      body: body.toString(),
    });
    return await res.text();
  }

  // Step 1: Collect all classes (works whether started from /Classroom/list OR /Classroom/detail/...)
  let classList = extractClassesFromDoc(document);
  const seenIds = new Set(classList.map((c) => c.classroomId));
  let listFormInfo = location.pathname.includes('/Classroom/list') ? findListFormParams(document) : null;
  const listPageUrl = \`\${location.origin}/\${schoolCode}/page/Software/School/ClassLogbook/Admin/Classroom/list?menuId=\${encodeURIComponent(menuId)}&m=\${encodeURIComponent(mParam)}&site=\${encodeURIComponent(siteId)}\`;
  let listWeekDetected = '';
  const detectWeekFromDoc = (doc) => {
    const wSel = findWeekSelect(doc);
    if (wSel && wSel.value) return wSel.value;
    let hint = '';
    doc.querySelectorAll('.select2-selection__rendered').forEach((el) => {
      const m = clean(el.textContent).match(/Tuần\\s*(\\d+)/i);
      if (m) hint = m[1];
    });
    return hint;
  };
  if (location.pathname.includes('/Classroom/list')) {
    listWeekDetected = detectWeekFromDoc(document);
  }

  try {
    let listDoc = document;

    if (classList.length === 0) {
      const listHtml = await (await fetch(listPageUrl, { credentials: 'include' })).text();
      listDoc = new DOMParser().parseFromString(listHtml, 'text/html');
      extractClassesFromDoc(listDoc).forEach((c) => {
        if (!seenIds.has(c.classroomId)) {
          seenIds.add(c.classroomId);
          classList.push(c);
        }
      });
      listFormInfo = findListFormParams(listDoc);
      if (!listFormInfo) {
        const mSvc = listHtml.match(/Software\\.School\\.ClassLogbook\\.Admin\\.Classroom\\.[a-zA-Z0-9_]+/);
        const mWc = listHtml.match(/widgetCode['":\\s=]+([a-f0-9]{24})/i);
        const mWt = listHtml.match(/widgetTemplateId['":\\s=]+([a-f0-9]{24})/i);
        listFormInfo = {
          map: {
            layout: 'Software.School.ClassLogbook.Admin.Classroom.list',
            page: 'Software.School.ClassLogbook.Admin.Classroom.list',
            type: 'Classroom',
            service: mSvc ? mSvc[0] : 'Software.School.ClassLogbook.Admin.Classroom.selectAll',
            widgetCode: mWc ? mWc[1] : '',
            widgetTemplateId: mWt ? mWt[1] : '',
            moduleId: '3',
            menuid: menuId,
            m: mParam,
            phpModuleName: 'Content.Listing',
          },
        };
      }
    }

    if (listFormInfo) {
      const p1 = { ...listFormInfo.map, itemsPerPage: '100', pageNo: '1', _lastUrl: listPageUrl };
      const htmlAll = await postRedraw(p1.page || 'Software.School.ClassLogbook.Admin.Classroom.list', p1);
      const docAll = new DOMParser().parseFromString(htmlAll, 'text/html');
      const more = extractClassesFromDoc(docAll);
      more.forEach((c) => {
        if (!seenIds.has(c.classroomId)) {
          seenIds.add(c.classroomId);
          classList.push(c);
        }
      });
      if (more.length === 20 || classList.length === 20) {
        for (let pg = 2; pg <= 5; pg++) {
          const pNext = { ...listFormInfo.map, pageNo: String(pg), _lastUrl: listPageUrl };
          const htmlNext = await postRedraw(pNext.page || 'Software.School.ClassLogbook.Admin.Classroom.list', pNext);
          const docNext = new DOMParser().parseFromString(htmlNext, 'text/html');
          const nextClasses = extractClassesFromDoc(docNext);
          let added = 0;
          nextClasses.forEach((c) => {
            if (!seenIds.has(c.classroomId)) {
              seenIds.add(c.classroomId);
              classList.push(c);
              added++;
            }
          });
          if (nextClasses.length === 0 || added === 0) break;
        }
      }
    }
  } catch (e) {
    log('Lưu ý khi đọc danh sách lớp: ' + e.message);
  }

  // Fallback to current detail class only if list fetch yielded 0
  if (classList.length === 0) {
    const curMatch = location.pathname.match(/\\/Classroom\\/detail\\/([a-f0-9]+)/i);
    if (curMatch) {
      classList.push({ classroomId: curMatch[1], className: '', detailUrl: location.href });
    }
  }

  if (classList.length === 0) {
    statusEl.innerHTML = '<span style="color:#dc2626;font-weight:700;">Không tìm thấy danh sách lớp nào!</span> Hãy mở trang <b>Ký chốt sổ đầu bài</b> (danh sách các lớp) rồi bấm lại công cụ này.';
    return;
  }

  // Step 2: Inspect week options & form params from detail redraw
  let detailFormParams = null;
  let weekOptions = [];
  let serverSelectedWeek = '';
  let liveSelectedWeek = '';

  const readWeekOptionsFromDoc = (doc, isLiveDoc = false) => {
    const wSel = findWeekSelect(doc);
    if (!wSel) return false;
    weekOptions = [];
    Array.from(wSel.options).forEach((opt) => {
      if (opt.value && /Tuần\\s*\\d+/i.test(opt.textContent || '')) {
        weekOptions.push({ value: opt.value, label: clean(opt.textContent) });
        if (opt.selected) serverSelectedWeek = opt.value;
      }
    });
    if (isLiveDoc && wSel.value && weekOptions.some((w) => w.value === wSel.value)) {
      liveSelectedWeek = wSel.value;
    }
    return weekOptions.length > 0;
  };

  // Check visible select2 label on live page (e.g. "Tuần 12 (Từ ngày ...)")
  let liveWeekHintNum = null;
  document.querySelectorAll('.select2-selection__rendered').forEach((el) => {
    const txt = clean(el.getAttribute('title') || el.textContent);
    const m = txt.match(/Tuần\\s*(\\d+)/i);
    if (m && el.offsetParent !== null) {
      liveWeekHintNum = m[1];
    }
  });
  if (!liveWeekHintNum) {
    document.querySelectorAll('.select2-selection__rendered').forEach((el) => {
      const txt = clean(el.getAttribute('title') || el.textContent);
      const m = txt.match(/Tuần\\s*(\\d+)/i);
      if (m) liveWeekHintNum = m[1];
    });
  }

  try {
    readWeekOptionsFromDoc(document, true);

    const firstHtml = await (await fetch(classList[0].detailUrl, { credentials: 'include' })).text();
    const firstDoc = new DOMParser().parseFromString(firstHtml, 'text/html');
    if (weekOptions.length === 0) readWeekOptionsFromDoc(firstDoc, false);

    const fInfo = findListFormParams(firstDoc);
    if (fInfo) detailFormParams = fInfo.map;

    if (weekOptions.length === 0 || !detailFormParams) {
      const fallbackParams = {
        layout: 'Software.School.ClassLogbook.Admin.Classroom.detail',
        'filters[classroomId]': classList[0].classroomId,
        type: 'ClassLogbookDate',
        pageNo: '1',
        itemsPerPage: '20',
        hasInnerActions: '0',
        hasHeaderInnerActions: '0',
        clearFilterText: 'Xóa bộ lọc',
        layoutType: 'table',
        hideComponentInfo: '0',
        service: 'Software.School.ClassLogbook.Admin.ClassLogbookDate.selectAll',
        widgetCode: '5feff3974e02c90f5613f133',
        itemId: classList[0].classroomId,
        widgetTemplateId: '60efc1079c72b9009820a1b7',
        isMainModule: '1',
        'options[getClassroomWeekInfo]': '1',
        page: 'Software.School.ClassLogbook.Admin.Classroom.detail',
        moduleId: '3',
        menuid: menuId,
        m: mParam,
        phpModuleName: 'Content.Listing',
        _lastUrl: classList[0].detailUrl,
      };
      const redrawHtml = await postRedraw('Software.School.ClassLogbook.Admin.Classroom.detail', fallbackParams);
      const rDoc = new DOMParser().parseFromString(redrawHtml, 'text/html');
      if (weekOptions.length === 0) readWeekOptionsFromDoc(rDoc, false);
      if (!detailFormParams) detailFormParams = fallbackParams;
    }
  } catch (e) {
    log('Lỗi khởi tạo thông số tuần: ' + e.message);
  }

  if (weekOptions.length === 0) {
    for (let w = 1; w <= 35; w++) weekOptions.push({ value: String(w), label: 'Tuần ' + w });
  }

  let defaultWeek = '';
  // Priority 1: Live visible week on the user's screen
  if (liveWeekHintNum) {
    const matchedLive = weekOptions.find(
      (w) => w.value === liveWeekHintNum || new RegExp('^Tuần\\\\s*' + liveWeekHintNum + '\\\\b', 'i').test(w.label)
    );
    if (matchedLive) defaultWeek = matchedLive.value;
  }
  if (!defaultWeek && liveSelectedWeek) {
    defaultWeek = liveSelectedWeek;
  }
  // Priority 2: Match current date against "(Từ ngày DD/MM/YYYY đến ngày DD/MM/YYYY)"
  if (!defaultWeek) {
    const now = new Date();
    const parseVnDate = (s) => {
      const [d, m, y] = s.split('/').map(Number);
      return new Date(y, m - 1, d);
    };
    const byDate = weekOptions.find((w) => {
      const m = w.label.match(/(\\d{2}\\/\\d{2}\\/\\d{4}).*?(\\d{2}\\/\\d{2}\\/\\d{4})/);
      if (!m) return false;
      const start = parseVnDate(m[1]);
      const end = parseVnDate(m[2]);
      end.setHours(23, 59, 59, 999);
      return now >= start && now <= end;
    });
    if (byDate) defaultWeek = byDate.value;
  }
  // Priority 3: Server selected fallback or first week
  if (!defaultWeek) {
    defaultWeek = serverSelectedWeek || weekOptions[0].value;
  }

  weekOptions.forEach((w) => {
    const o = document.createElement('option');
    o.value = w.value;
    o.textContent = w.label;
    if (w.value === defaultWeek) o.selected = true;
    weekSelectEl.appendChild(o);
  });

  const detectHeaderSelectText = (pattern) => {
    let found = '';
    document.querySelectorAll('.select2-selection__rendered, select option:checked').forEach((el) => {
      const txt = clean(el.textContent);
      if (!found && pattern.test(txt)) found = txt;
    });
    if (!found) {
      document.querySelectorAll('select').forEach((sel) => {
        const opt = sel.options[sel.selectedIndex];
        const txt = clean(opt?.textContent || '');
        if (!found && pattern.test(txt)) found = txt;
      });
    }
    return found;
  };
  const schoolYear = detectHeaderSelectText(/Năm\\s*học/i) || '';
  const semester = detectHeaderSelectText(/Học\\s*k[ìi]/i) || '';
  const contextText = [schoolYear, semester].filter(Boolean).join(' · ');

  if (classList.length === 1 && !location.pathname.includes('/Classroom/list')) {
    statusEl.innerHTML = 'Đang ở trang chi tiết 1 lớp (nên chỉ quét được <b>1 lớp</b>). Để quét cả <b>37 lớp</b>, hãy quay ra trang danh sách <b>Ký chốt sổ đầu bài</b> rồi bấm lại công cụ này.';
  } else {
    statusEl.innerHTML = \`Đã tìm thấy <b>\${classList.length} lớp</b>\${contextText ? ' (' + contextText + ')' : ''}. Chọn tuần rồi bấm nút bên dưới để quét dữ liệu chi tiết từng tiết.\`;
  }
  controlsEl.style.display = 'block';

  function parseCardsFromCell(td) {
    const clone = td.cloneNode(true);
    clone.querySelectorAll('br').forEach((br) => br.replaceWith('\\n'));
    clone.querySelectorAll('div, p, li, tr, span, b, strong, a').forEach((el) => {
      el.appendChild(document.createTextNode('\\n'));
    });
    const lines = (clone.textContent || '')
      .split(/\\n+/)
      .map((l) => clean(l))
      .filter(Boolean);

    if (lines.length === 0) return [];

    const cards = [];
    let current = null;
    const isStatusBadge = (txt) => /GVBM\\s*(đã|chưa)\\s*ký|Chưa\\s*ký|Đã\\s*ký/i.test(txt);

    for (let i = 0; i < lines.length; i++) {
      const line = lines[i];
      if (/^Môn học\\s*:/i.test(line)) {
        if (current) cards.push(current);
        const prev = i > 0 ? lines[i - 1] : '';
        current = {
          lines: [line],
          signed: /GVBM\\s*đã\\s*ký/i.test(prev) && !/chưa\\s*ký/i.test(prev),
        };
      } else if (current) {
        if (!isStatusBadge(line) || /^Xem chi tiết$/i.test(line)) {
          current.lines.push(line);
        }
      }
    }
    if (current) cards.push(current);

    return cards.map((card) => {
      const joined = card.lines.join('\\n');
      const pick = (label) => {
        const re = new RegExp(label + '\\\\s*:?\\\\s*([^\\\\n]*)', 'i');
        for (let idx = 0; idx < card.lines.length; idx++) {
          const m = card.lines[idx].match(new RegExp('^' + label + '\\\\s*:\\\\s*(.*)$', 'i'));
          if (m) {
            if (clean(m[1])) return clean(m[1]);
            const next = card.lines[idx + 1] || '';
            if (next && !/^(Môn học|Lớp|Bài|GV|Sĩ số|Vắng|Xếp loại|Nhận xét|Hình thức dạy|Xem chi tiết)\\s*:?/i.test(next)) {
              return clean(next);
            }
            return '';
          }
        }
        const m2 = joined.match(re);
        return m2 ? clean(m2[1]) : '';
      };

      const scoreStr = pick('Xếp loại').replace(',', '.');
      const scoreMatch = scoreStr.match(/-?\\d+(?:\\.\\d+)?/);
      return {
        signed: card.signed,
        subject: pick('Môn học'),
        lesson: pick('Bài'),
        teacher: pick('GV'),
        classSize: pick('Sĩ số'),
        absent: pick('Vắng'),
        score: scoreMatch ? Number(scoreMatch[0]) : null,
        comment: pick('Nhận xét'),
        mode: pick('Hình thức dạy'),
      };
    });
  }

  function parseDetailHtml(html, fallbackClass) {
    const doc = new DOMParser().parseFromString(html, 'text/html');
    let className = fallbackClass.className || '';
    const spans = Array.from(doc.querySelectorAll('span'));
    for (const sp of spans) {
      if (/Tên lớp\\s*:/i.test(sp.textContent || '')) {
        const sib = sp.parentElement?.nextElementSibling;
        if (sib && clean(sib.textContent)) {
          className = clean(sib.textContent);
          break;
        }
      }
    }

    const table = doc.querySelector('.detail-content table, table.layout-c, table');
    // Detect "GVCN Đã ký" purple badge outside the period table
    let gvcnSigned = false;
    const statusAreaClone = doc.body ? doc.body.cloneNode(true) : null;
    if (statusAreaClone) {
      statusAreaClone.querySelectorAll('table').forEach((t) => t.remove());
      const headerTxt = clean(statusAreaClone.textContent);
      if (/GVCN\\s*đã\\s*ký/i.test(headerTxt) && !/GVCN\\s*chưa\\s*ký/i.test(headerTxt)) {
        gvcnSigned = true;
      }
    }
    if (!table) {
      return {
        className,
        gvcnSigned,
        gvcnStatus: gvcnSigned ? 'GVCN đã ký' : '--',
        entries: [],
      };
    }

    const headers = Array.from(table.querySelectorAll('thead th')).map((th) => clean(th.textContent));
    const dayColStart = headers.findIndex((h) => /^Thứ\\s/i.test(h));
    const startCol = dayColStart >= 0 ? dayColStart : 2;

    const entries = [];
    let currentSession = '';
    const rows = Array.from(table.querySelectorAll('tbody tr'));

    for (const tr of rows) {
      const cells = Array.from(tr.children).filter((el) => el.tagName === 'TD' || el.tagName === 'TH');
      if (cells.length === 0) continue;

      let offset = 0;
      const firstText = clean(cells[0]?.textContent);
      if (/^(Buổi\\s*)?(Sáng|Chiều)$/i.test(firstText)) {
        currentSession = firstText;
        offset = 1;
      }

      const periodText = clean(cells[offset]?.textContent);
      const periodMatch = periodText.match(/\\d+/);
      const period = periodMatch ? Number(periodMatch[0]) : periodText;
      const dayCells = cells.slice(offset + 1);

      dayCells.forEach((td, dIdx) => {
        const dayLabel = headers[startCol + dIdx] || \`Thứ \${dIdx + 2}\`;
        const cards = parseCardsFromCell(td);
        cards.forEach((c) => {
          entries.push({
            dayLabel,
            session: currentSession || 'Sáng',
            period,
            ...c,
          });
        });
      });
    }

    return {
      className,
      classroomId: fallbackClass.classroomId,
      gvcnSigned,
      gvcnStatus: gvcnSigned ? 'GVCN đã ký' : '--',
      summaryTotalPeriods: fallbackClass.summaryTotalPeriods,
      summarySigned: fallbackClass.summarySigned,
      summaryScore: fallbackClass.summaryScore,
      dayHeaders: headers.slice(startCol).filter(Boolean),
      entries,
    };
  }

  let finalJsonText = '';
  let finalFileName = '';

  const downloadJson = () => {
    const blob = new Blob([finalJsonText], { type: 'application/json;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = finalFileName;
    host.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  };

  startBtn.onclick = async () => {
    startBtn.disabled = true;
    startBtn.textContent = 'Đang quét...';
    logEl.textContent = '';
    const selectedWeek = weekSelectEl.value;
    const selectedWeekLabel = weekSelectEl.options[weekSelectEl.selectedIndex]?.textContent || ('Tuần ' + selectedWeek);

    // Sync Classroom/list summary numbers with selectedWeek (or clear stale numbers from another week)
    if (listWeekDetected !== selectedWeek) {
      let syncedMap = {};
      if (listFormInfo) {
        try {
          const listSyncUrl = new URL(listPageUrl);
          listSyncUrl.searchParams.set('week', selectedWeek);
          for (let pg = 1; pg <= 3; pg++) {
            const syncHtml = await postRedraw(
              listFormInfo.map.page || 'Software.School.ClassLogbook.Admin.Classroom.list',
              { ...listFormInfo.map, itemsPerPage: '100', pageNo: String(pg), week: selectedWeek, _lastUrl: listSyncUrl.href }
            );
            const syncDoc = new DOMParser().parseFromString(syncHtml, 'text/html');
            const rows = extractClassesFromDoc(syncDoc);
            rows.forEach((r) => { syncedMap[r.classroomId] = r; });
            if (rows.length < 20) break;
          }
        } catch {
          syncedMap = {};
        }
      }
      classList = classList.map((c) => {
        const s = syncedMap[c.classroomId];
        return {
          ...c,
          summaryTotalPeriods: s ? s.summaryTotalPeriods : null,
          summarySigned: s ? s.summarySigned : null,
          summaryScore: s ? s.summaryScore : null,
        };
      });
    }

    const results = new Array(classList.length);
    let completed = 0;

    const baseParams = {
      layout: 'Software.School.ClassLogbook.Admin.Classroom.detail',
      type: 'ClassLogbookDate',
      pageNo: '1',
      itemsPerPage: '20',
      hasInnerActions: '0',
      hasHeaderInnerActions: '0',
      clearFilterText: 'Xóa bộ lọc',
      layoutType: 'table',
      hideComponentInfo: '0',
      service: 'Software.School.ClassLogbook.Admin.ClassLogbookDate.selectAll',
      widgetCode: '5feff3974e02c90f5613f133',
      widgetTemplateId: '60efc1079c72b9009820a1b7',
      isMainModule: '1',
      'options[getClassroomWeekInfo]': '1',
      page: 'Software.School.ClassLogbook.Admin.Classroom.detail',
      moduleId: '3',
      menuid: menuId,
      m: mParam,
      phpModuleName: 'Content.Listing',
      ...(detailFormParams || {}),
      week: selectedWeek,
    };

    const queue = classList.map((cls, idx) => ({ cls, idx }));
    const worker = async () => {
      while (queue.length > 0) {
        const { cls, idx } = queue.shift();
        try {
          const lastUrlObj = new URL(cls.detailUrl, location.origin);
          lastUrlObj.searchParams.set('week', selectedWeek);
          lastUrlObj.searchParams.set('site', siteId);
          const reqParams = {
            ...baseParams,
            'filters[classroomId]': cls.classroomId,
            itemId: cls.classroomId,
            week: selectedWeek,
            _lastUrl: lastUrlObj.href,
          };
          const html = await postRedraw('Software.School.ClassLogbook.Admin.Classroom.detail', reqParams);
          const parsed = parseDetailHtml(html, cls);
          results[idx] = parsed;
          log(\`✓ \${parsed.className || cls.classroomId}: \${parsed.entries.length} tiết\`);
        } catch (err) {
          results[idx] = { className: cls.className || cls.classroomId, classroomId: cls.classroomId, entries: [], error: err.message };
          log(\`✗ Lỗi lớp \${cls.className || cls.classroomId}: \${err.message}\`);
        }
        completed++;
        const pct = Math.round((completed / classList.length) * 100);
        barEl.style.width = pct + '%';
        statusEl.textContent = \`Đang quét \${completed}/\${classList.length} lớp (\${pct}%)...\`;
        await sleep(80);
      }
    };

    await Promise.all([worker(), worker(), worker(), worker()]);

    const validClasses = results.filter(Boolean);
    let dateRange = '';
    for (const c of validClasses) {
      if (c.dayHeaders && c.dayHeaders.length > 0) {
        const dates = c.dayHeaders
          .map((h) => (h.match(/\\d{2}\\/\\d{2}\\/\\d{4}/) || [])[0])
          .filter(Boolean);
        if (dates.length >= 2) {
          dateRange = \`\${dates[0]} – \${dates[dates.length - 1]}\`;
          break;
        }
      }
    }

    const payload = {
      source: 'k12online-collector-v1',
      schoolCode,
      schoolYear,
      semester,
      week: selectedWeek,
      weekLabel: selectedWeekLabel,
      dateRange,
      exportedAt: new Date().toISOString(),
      classes: validClasses,
    };

    finalJsonText = JSON.stringify(payload, null, 2);
    finalFileName = \`SoDauBai_Tuan_\${selectedWeek}.json\`;
    downloadJson();

    statusEl.innerHTML = \`<span style="color:#15803d;font-weight:700;">Hoàn tất quét \${payload.classes.length} lớp!</span> File <b>\${finalFileName}</b> đã được tải về máy. Hãy đưa file này vào trang <b>Xếp hạng Sổ đầu bài</b>.\`;
    startBtn.textContent = 'Quét lại';
    startBtn.disabled = false;
    doneActionsEl.style.display = 'flex';
    shadow.getElementById('redownloadBtn').onclick = downloadJson;
    shadow.getElementById('copyBtn').onclick = async () => {
      await navigator.clipboard.writeText(finalJsonText);
      alert('Đã copy dữ liệu JSON vào bộ nhớ tạm!');
    };
  };
})();`;
}

/**
 * Minifies the collector code into a javascript: URL for Bookmarklet dragging.
 */
export function getK12BookmarkletHref() {
  const code = getK12CollectorCode();
  const compact = code
    .replace(/^\s*\/\/.*$/gm, '')
    .replace(/\s+/g, ' ')
    .trim();
  return `javascript:${encodeURIComponent(compact)}`;
}
