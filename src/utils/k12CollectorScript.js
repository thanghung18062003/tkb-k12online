/**
 * Generates a self-contained browser script (for Console or Bookmarklet)
 * that runs on hcm.k12online.vn while the user is logged in,
 * scans all classes in "Ký chốt sổ đầu bài", and downloads a clean JSON file
 * for the Logbook Ranking page.
 */

export function getK12CollectorCode() {
  return `(async function () {
  const MODAL_ID = '__k12_logbook_collector__';
  const old = document.getElementById(MODAL_ID);
  if (old) old.remove();

  if (!location.hostname.includes('k12online.vn')) {
    alert('Vui lòng mở trang "Ký chốt sổ đầu bài" trên hcm.k12online.vn trước khi chạy công cụ này!');
    return;
  }

  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
  const clean = (s) => String(s || '').replace(/\\u00A0/g, ' ').replace(/\\s+/g, ' ').trim();

  // Build floating UI
  const overlay = document.createElement('div');
  overlay.id = MODAL_ID;
  overlay.style.cssText = 'position:fixed;inset:0;background:rgba(15,23,42,.55);z-index:999999;display:flex;align-items:center;justify-content:center;font-family:Segoe UI,Arial,sans-serif;padding:16px;';
  overlay.innerHTML = \`
    <div style="background:#fff;border-radius:14px;max-width:520px;width:100%;padding:22px;box-shadow:0 20px 45px rgba(0,0,0,.3);color:#0f172a;">
      <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:10px;">
        <h3 style="margin:0;font-size:17px;color:#1e3a8a;">Thu thập Sổ đầu bài toàn trường (K12Online)</h3>
        <button id="__k12_close" style="border:none;background:#f1f5f9;border-radius:8px;width:30px;height:30px;cursor:pointer;font-size:16px;">×</button>
      </div>
      <div id="__k12_status" style="font-size:13.5px;color:#334155;margin-bottom:14px;">Đang đọc danh sách lớp từ K12Online...</div>
      <div id="__k12_controls" style="display:none;margin-bottom:14px;">
        <label style="display:block;font-size:13px;font-weight:600;margin-bottom:6px;">Chọn tuần cần lấy số liệu:</label>
        <select id="__k12_week" style="width:100%;padding:8px 10px;border:1px solid #cbd5e1;border-radius:8px;font-size:13.5px;margin-bottom:12px;"></select>
        <button id="__k12_start" style="width:100%;padding:10px 14px;border:none;border-radius:9px;background:#2563eb;color:#fff;font-weight:700;font-size:14px;cursor:pointer;">Bắt đầu quét toàn bộ các lớp</button>
      </div>
      <div style="background:#e2e8f0;border-radius:999px;height:10px;overflow:hidden;margin-bottom:10px;">
        <div id="__k12_bar" style="width:0%;height:100%;background:#16a34a;transition:width .2s;"></div>
      </div>
      <div id="__k12_log" style="font-size:12px;color:#64748b;max-height:110px;overflow:auto;"></div>
      <div id="__k12_done_actions" style="display:none;margin-top:14px;display:none;gap:8px;flex-wrap:wrap;">
        <button id="__k12_redownload" style="flex:1;padding:9px 12px;border:none;border-radius:8px;background:#15803d;color:#fff;font-weight:600;cursor:pointer;">Tải lại file JSON</button>
        <button id="__k12_copy" style="flex:1;padding:9px 12px;border:1px solid #cbd5e1;border-radius:8px;background:#fff;color:#0f172a;font-weight:600;cursor:pointer;">Copy JSON</button>
      </div>
    </div>
  \`;
  document.body.appendChild(overlay);

  const statusEl = document.getElementById('__k12_status');
  const controlsEl = document.getElementById('__k12_controls');
  const weekSelectEl = document.getElementById('__k12_week');
  const startBtn = document.getElementById('__k12_start');
  const barEl = document.getElementById('__k12_bar');
  const logEl = document.getElementById('__k12_log');
  const doneActionsEl = document.getElementById('__k12_done_actions');
  document.getElementById('__k12_close').onclick = () => overlay.remove();

  const log = (msg) => {
    const p = document.createElement('div');
    p.textContent = msg;
    logEl.appendChild(p);
    logEl.scrollTop = logEl.scrollHeight;
  };

  // Detect school prefix & URL params
  const pathParts = location.pathname.split('/').filter(Boolean);
  const schoolCode = pathParts[0] || '79000807';
  const urlParams = new URLSearchParams(location.search);
  const siteId = urlParams.get('site') || '2003502';
  const menuId = urlParams.get('menuId') || '';
  const mParam = urlParams.get('m') || '';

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
      headers: { 'Content-Type': 'application/x-www-form-urlencoded; charset=UTF-8', 'X-Requested-With': 'XMLHttpRequest' },
      body: body.toString(),
    });
    return await res.text();
  }

  // Step 1: Collect all classes from current page + pagination (itemsPerPage=100 or pageNo=2)
  let classList = extractClassesFromDoc(document);
  const seenIds = new Set(classList.map((c) => c.classroomId));

  try {
    const listFormInfo = findListFormParams(document);
    if (listFormInfo) {
      const p1 = { ...listFormInfo.map, itemsPerPage: '100', pageNo: '1', _lastUrl: location.href };
      const htmlAll = await postRedraw(p1.page || 'Software.School.ClassLogbook.Admin.Classroom.list', p1);
      const docAll = new DOMParser().parseFromString(htmlAll, 'text/html');
      const more = extractClassesFromDoc(docAll);
      more.forEach((c) => {
        if (!seenIds.has(c.classroomId)) {
          seenIds.add(c.classroomId);
          classList.push(c);
        }
      });
      // If backend caps itemsPerPage at 20, iterate pageNo = 2, 3, ...
      if (more.length === 20 || classList.length === 20) {
        for (let pg = 2; pg <= 5; pg++) {
          const pNext = { ...listFormInfo.map, pageNo: String(pg), _lastUrl: location.href };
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
    // Also check explicit pagination links just in case
    if (classList.length <= 20) {
      const pageLinks = Array.from(document.querySelectorAll('.pagination a, a[href*="pageNo="]'));
      for (const a of pageLinks) {
        const href = a.getAttribute('href') || '';
        if (!href || href.startsWith('javascript')) continue;
        const pageHtml = await (await fetch(new URL(href, location.origin).href, { credentials: 'include' })).text();
        const pDoc = new DOMParser().parseFromString(pageHtml, 'text/html');
        extractClassesFromDoc(pDoc).forEach((c) => {
          if (!seenIds.has(c.classroomId)) {
            seenIds.add(c.classroomId);
            classList.push(c);
          }
        });
      }
    }
  } catch (e) {
    log('Lưu ý khi đọc phân trang: ' + e.message);
  }

  // If still on a detail page and found 0 classes, offer current class at least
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

  // Step 2: Inspect first class detail page to read week options & form params
  let detailFormParams = null;
  let weekOptions = [];
  let defaultWeek = '';

  try {
    const firstHtml = await (await fetch(classList[0].detailUrl, { credentials: 'include' })).text();
    const firstDoc = new DOMParser().parseFromString(firstHtml, 'text/html');
    const weekSel = firstDoc.querySelector('select[name="week"], select');
    if (weekSel) {
      Array.from(weekSel.options).forEach((opt) => {
        if (opt.value) {
          weekOptions.push({ value: opt.value, label: clean(opt.textContent) });
          if (opt.selected) defaultWeek = opt.value;
        }
      });
    }
    const fInfo = findListFormParams(firstDoc);
    if (fInfo) detailFormParams = fInfo.map;

    // Fallback: call redraw once without week override if weekOptions empty
    if (weekOptions.length === 0) {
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
      const rWeek = rDoc.querySelector('select[name="week"], select');
      if (rWeek) {
        Array.from(rWeek.options).forEach((opt) => {
          if (opt.value) {
            weekOptions.push({ value: opt.value, label: clean(opt.textContent) });
            if (opt.selected) defaultWeek = opt.value;
          }
        });
      }
      if (!detailFormParams) detailFormParams = fallbackParams;
    }
  } catch (e) {
    log('Lỗi khởi tạo thông số tuần: ' + e.message);
  }

  // Populate week selector from list page if still empty
  if (weekOptions.length === 0) {
    const listWeekSel = document.querySelector('select');
    if (listWeekSel) {
      Array.from(listWeekSel.options).forEach((opt) => {
        if (opt.value) {
          weekOptions.push({ value: opt.value, label: clean(opt.textContent) });
          if (opt.selected) defaultWeek = opt.value;
        }
      });
    }
  }

  if (weekOptions.length === 0) {
    for (let w = 1; w <= 35; w++) weekOptions.push({ value: String(w), label: 'Tuần ' + w });
  }
  if (!defaultWeek) defaultWeek = weekOptions[weekOptions.length - 1].value;

  weekOptions.forEach((w) => {
    const o = document.createElement('option');
    o.value = w.value;
    o.textContent = w.label;
    if (w.value === defaultWeek) o.selected = true;
    weekSelectEl.appendChild(o);
  });

  statusEl.innerHTML = \`Đã tìm thấy <b>\${classList.length} lớp</b>. Chọn tuần rồi bấm nút bên dưới để quét dữ liệu chi tiết từng tiết.\`;
  controlsEl.style.display = 'block';

  function parseCardsFromCell(td) {
    // Get raw lines preserving block structure
    const rawHtml = td.innerHTML || '';
    const tmp = document.createElement('div');
    tmp.innerHTML = rawHtml.replace(/<\\/(div|p|li|tr|br|span|b|strong|a)>/gi, '\\n');
    const lines = (tmp.textContent || '')
      .split(/\\n+/)
      .map((l) => clean(l))
      .filter(Boolean);

    if (lines.length === 0) return [];

    // Split into cards whenever we see "Môn học:" (keep optional status badge right before it)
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
        // Check same line first; if empty after colon, take next line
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
    if (!table) return { className, entries: [] };

    const headers = Array.from(table.querySelectorAll('thead th')).map((th) => clean(th.textContent));
    // Day columns start after "Buổi" & "Tiết"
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
      if (/^(Buổi\s*)?(Sáng|Chiều)$/i.test(firstText)) {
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
      summaryTotalPeriods: fallbackClass.summaryTotalPeriods,
      summarySigned: fallbackClass.summarySigned,
      summaryScore: fallbackClass.summaryScore,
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
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
  };

  startBtn.onclick = async () => {
    startBtn.disabled = true;
    startBtn.textContent = 'Đang quét...';
    const selectedWeek = weekSelectEl.value;
    const selectedWeekLabel = weekSelectEl.options[weekSelectEl.selectedIndex]?.textContent || ('Tuần ' + selectedWeek);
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
          const reqParams = {
            ...baseParams,
            'filters[classroomId]': cls.classroomId,
            itemId: cls.classroomId,
            week: selectedWeek,
            _lastUrl: cls.detailUrl + (cls.detailUrl.includes('?') ? '&' : '?') + 'week=' + encodeURIComponent(selectedWeek) + '&site=' + encodeURIComponent(siteId),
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

    const payload = {
      source: 'k12online-collector-v1',
      schoolCode,
      week: selectedWeek,
      weekLabel: selectedWeekLabel,
      exportedAt: new Date().toISOString(),
      classes: results.filter(Boolean),
    };

    finalJsonText = JSON.stringify(payload, null, 2);
    finalFileName = \`SoDauBai_Tuan_\${selectedWeek}.json\`;
    downloadJson();

    statusEl.innerHTML = \`<span style="color:#15803d;font-weight:700;">Hoàn tất quét \${payload.classes.length} lớp!</span> File <b>\${finalFileName}</b> đã được tải về máy. Hãy đưa file này vào trang <b>Xếp hạng Sổ đầu bài</b>.\`;
    startBtn.textContent = 'Quét lại';
    startBtn.disabled = false;
    doneActionsEl.style.display = 'flex';
    document.getElementById('__k12_redownload').onclick = downloadJson;
    document.getElementById('__k12_copy').onclick = async () => {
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
  // Strip single-line comments safely and collapse whitespace
  const compact = code
    .replace(/^\s*\/\/.*$/gm, '')
    .replace(/\s+/g, ' ')
    .trim();
  return `javascript:${encodeURIComponent(compact)}`;
}
