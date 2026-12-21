// 例會統計 page: the HIS list 藥物過敏明細 found in the ADR folder (or picked)
// → case counts, four charts with PNG downloads and the agenda text. The
// monthly trend is kept in ADR例會統計.json in the ADR folder (or in this
// browser when there is no folder), so each meeting only adds its own months.
(function () {
  'use strict';

  const S = window.ADRStats;
  const F = window.ADRForms;
  const $ = id => document.getElementById(id);
  const TREND_FILE = 'ADR例會統計.json';
  const TREND_KEY = 'adr-stats-trend';
  const COLOR = '#2f6f73';
  const INK = '#1f2a2b';
  const MUTED = '#5b6b6c';
  const GRID = '#e3e8e8';
  const FONT = '"Microsoft JhengHei", "PingFang TC", "Noto Sans TC", Arial, sans-serif';

  let folder = null;
  const sources = [];     // { name, text }
  let data = null;        // ADRStats.combine
  let summary = null;
  let trend = Object.assign({}, S.SEED);
  let forms = null;       // written-up cases (通報表), null until read
  let excluded = [];      // 識別碼 left out of 已撰寫案例 (e.g. a re-entry of an older case)

  function toast(text) {
    const t = $('toast');
    t.textContent = text;
    t.hidden = false;
    clearTimeout(toast.timer);
    toast.timer = setTimeout(() => { t.hidden = true; }, 1800);
  }
  const monthNum = label => { const [y, m] = label.split('/').map(Number); return y * 12 + m; };
  const labelOf = n => `${Math.floor((n - 1) / 12)}/${(n - 1) % 12 + 1}`;
  // "2026/8" → "11508", the 識別碼 month of the report forms.
  const rocKey = label => { const [y, m] = label.split('/').map(Number); return String(y - 1911) + String(m).padStart(2, '0'); };

  // ---- input ----

  function textOf(bytes, name) {
    if (/\.(xlsx?|ods)$/i.test(name)) {
      // Real dates as yyyy/mm/dd hh:mm:ss, whatever format the cell shows.
      const wb = XLSX.read(bytes, { type: 'array', cellDates: true });
      const two = n => String(n).padStart(2, '0');
      const cell = v => v instanceof Date
        ? `${v.getFullYear()}/${two(v.getMonth() + 1)}/${two(v.getDate())} ${two(v.getHours())}:${two(v.getMinutes())}:${two(Math.round(v.getSeconds() + v.getMilliseconds() / 1000) % 60)}`
        : String(v).replace(/[\t\r]/g, ' ');
      return wb.SheetNames.map(n => XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: '', blankrows: false })
        .map(r => r.map(cell).join('\t')).join('\n')).join('\n');
    }
    const utf8 = new TextDecoder('utf-8').decode(bytes);
    if (!/�/.test(utf8)) return utf8;
    try { return new TextDecoder('big5').decode(bytes); } catch (e) { return utf8; }
  }

  function addSource(name, text) {
    if (!String(text).trim()) return;
    sources.push({ name, text });
    refresh();
  }

  function refresh() {
    if (!sources.length) {
      data = null;
      $('results').hidden = true;
      return;
    }
    data = S.combine(sources.map(s => s.text));
    const skipped = data.skipped.length ? `；${data.skipped.length} 列無法讀取（略過）` : '';
    $('sourceStatus').textContent = `讀取：${sources.map(s => s.name).join('、')}${skipped}`;
    if (!S.monthsOf(data.rows).length) { $('results').hidden = true; return; }
    fillPeriod();
    $('results').hidden = false;
    render();
  }

  // Month pickers: every month in the data; default the last 4.
  function fillPeriod() {
    const nums = S.monthsOf(data.rows).map(monthNum);
    const lo = Math.min(...nums);
    const hi = Math.max(...nums);
    const opts = [];
    for (let n = lo; n <= hi; n++) opts.push(labelOf(n));
    for (const id of ['fromMonth', 'toMonth']) {
      $(id).replaceChildren(...opts.map(o => new Option(o, o)));
    }
    $('fromMonth').value = labelOf(Math.max(lo, hi - 3));
    $('toMonth').value = labelOf(hi);
  }

  // ---- results ----

  function render() {
    let from = $('fromMonth').value;
    let to = $('toMonth').value;
    if (monthNum(from) > monthNum(to)) { [from, to] = [to, from]; }
    summary = S.summarize(data, from, to);
    $('statCases').textContent = summary.cases;
    $('statRows').textContent = summary.allergies;
    $('statNsaid').textContent = summary.nsaidCases;
    $('statAb').textContent = summary.antibioticCases;
    $('monthRows').replaceChildren(...summary.byMonth.map(m => {
      const tr = document.createElement('tr');
      for (const v of [m.name, m.n]) { const td = document.createElement('td'); td.textContent = v; tr.append(td); }
      return tr;
    }));
    $('agenda').textContent = S.agendaText(summary);
    drawCharts();
    showChecks();
    showWritten();
  }

  // The months on the trend chart: the saved list, plus this period's months
  // that are not saved yet (from the export).
  function trendNow() {
    const t = Object.assign({}, trend);
    if (summary) summary.byMonth.forEach(m => { if (!(m.name in t)) t[m.name] = m.n; });
    return t;
  }

  function drawCharts() {
    const t = trendNow();
    const win = S.trendWindow(t, summary.to);
    const years = [...new Set(win.map(m => m.name.split('/')[0]))];
    const title = years.length > 1 ? `${years[0]}-${years.at(-1)}年通報數` : `${years[0] || ''}年通報數`;
    columnChart($('chartTrend'), title, win);
    barChart($('chartClass'), '藥品不良反應', summary.classes);
    barChart($('chartNsaid'), 'NSAID 類藥物不良反應', summary.nsaid);
    barChart($('chartAb'), '抗生素類藥物不良反應', summary.antibiotics);
  }

  function showChecks() {
    const box = $('checks');
    box.replaceChildren();
    const add = (title, lines) => {
      if (!lines.length) return;
      const d = document.createElement('details');
      d.className = 'st-check';
      const s = document.createElement('summary');
      s.textContent = `${title}（${lines.length}）`;
      const ul = document.createElement('ul');
      lines.forEach(l => { const li = document.createElement('li'); li.textContent = l; ul.append(li); });
      d.append(s, ul);
      box.append(d);
    };
    add('沒有 ATC 的藥品（算在總件數，不在分類圖）', summary.noAtc);
    add('不在分類名稱表的 ATC（圖上顯示代碼）', summary.unknown);
    add('HIS 沒有 ATC、依藥名補上 ATC 的藥品（請確認）', summary.byName);
  }

  // ---- charts (canvas, plain spreadsheet style) ----

  const W = 640;
  function setup(canvas, height) {
    const ratio = 2;
    canvas.width = W * ratio;
    canvas.height = height * ratio;
    canvas.style.width = W + 'px';
    canvas.style.maxWidth = '100%';
    const ctx = canvas.getContext('2d');
    ctx.scale(ratio, ratio);
    ctx.fillStyle = '#fff';
    ctx.fillRect(0, 0, W, height);
    return ctx;
  }
  // A round axis: { max, ticks } with at most 5 steps of 1, 2 or 5 × 10^k.
  function niceScale(v) {
    const rough = Math.max(1, v) / 5;
    const pow = Math.pow(10, Math.floor(Math.log10(rough)));
    const step = [1, 2, 5, 10].map(k => k * pow).find(s => s >= rough);
    const ticks = Math.max(1, Math.ceil(v / step));
    return { max: ticks * step, ticks };
  }
  function roundTop(ctx, x, y, w, h, r) {
    // A bar whose data end (top) is rounded; anchored square at the baseline.
    r = Math.min(r, w / 2, h);
    ctx.beginPath();
    ctx.moveTo(x, y + h);
    ctx.lineTo(x, y + r);
    ctx.quadraticCurveTo(x, y, x + r, y);
    ctx.lineTo(x + w - r, y);
    ctx.quadraticCurveTo(x + w, y, x + w, y + r);
    ctx.lineTo(x + w, y + h);
    ctx.closePath();
    ctx.fill();
  }
  function roundRight(ctx, x, y, w, h, r) {
    r = Math.min(r, h / 2, w);
    ctx.beginPath();
    ctx.moveTo(x, y);
    ctx.lineTo(x + w - r, y);
    ctx.quadraticCurveTo(x + w, y, x + w, y + r);
    ctx.lineTo(x + w, y + h - r);
    ctx.quadraticCurveTo(x + w, y + h, x + w - r, y + h);
    ctx.lineTo(x, y + h);
    ctx.closePath();
    ctx.fill();
  }
  function heading(ctx, title) {
    ctx.fillStyle = INK;
    ctx.font = `bold 16px ${FONT}`;
    ctx.textAlign = 'center';
    ctx.textBaseline = 'top';
    ctx.fillText(title, W / 2, 14);
  }
  function empty(ctx, h) {
    ctx.fillStyle = MUTED;
    ctx.font = `13px ${FONT}`;
    ctx.textAlign = 'center';
    ctx.fillText('本期沒有案例', W / 2, h / 2);
  }

  // Monthly trend: vertical bars, value on top, x labels yyyy/m.
  function columnChart(canvas, title, items) {
    const H = 340;
    const ctx = setup(canvas, H);
    heading(ctx, title);
    canvas.dataset.title = title;
    if (!items.length) return empty(ctx, H);
    const left = 44, right = 16, top = 52, bottom = 56;
    const pw = W - left - right, ph = H - top - bottom;
    const { max, ticks } = niceScale(Math.max(...items.map(i => i.n)) * 1.08);
    ctx.font = `11px ${FONT}`;
    ctx.textBaseline = 'middle';
    ctx.textAlign = 'right';
    for (let i = 0; i <= ticks; i++) {
      const v = max * i / ticks;
      const y = top + ph - ph * i / ticks;
      ctx.strokeStyle = GRID;
      ctx.lineWidth = 1;
      ctx.beginPath(); ctx.moveTo(left, Math.round(y) + 0.5); ctx.lineTo(W - right, Math.round(y) + 0.5); ctx.stroke();
      ctx.fillStyle = MUTED;
      ctx.fillText(String(Math.round(v)), left - 6, y);
    }
    const slot = pw / items.length;
    const bw = Math.max(4, Math.min(28, slot - 6));
    items.forEach((it, i) => {
      const x = left + slot * i + (slot - bw) / 2;
      const h = ph * it.n / max;
      ctx.fillStyle = COLOR;
      roundTop(ctx, x, top + ph - h, bw, h, 3);
      ctx.fillStyle = INK;
      ctx.font = `10px ${FONT}`;
      ctx.textAlign = 'center';
      ctx.textBaseline = 'bottom';
      ctx.fillText(String(it.n), x + bw / 2, top + ph - h - 3);
      ctx.save();
      ctx.translate(x + bw / 2, top + ph + 8);
      ctx.rotate(-Math.PI / 4);
      ctx.fillStyle = MUTED;
      ctx.textAlign = 'right';
      ctx.textBaseline = 'middle';
      ctx.fillText(it.name, 0, 0);
      ctx.restore();
    });
  }

  // Counts by name: horizontal bars, largest first, value at the bar end.
  function barChart(canvas, title, items) {
    const row = 24;
    const top = 50;
    const H = top + Math.max(1, items.length) * row + 34;
    const ctx = setup(canvas, H);
    heading(ctx, title);
    canvas.dataset.title = title;
    if (!items.length) return empty(ctx, H);
    ctx.font = `12px ${FONT}`;
    const labelW = Math.min(240, Math.max(...items.map(i => ctx.measureText(i.name).width)) + 12);
    const left = labelW + 8, right = 40;
    const pw = W - left - right;
    const { max, ticks } = niceScale(Math.max(...items.map(i => i.n)) * 1.05);
    const ph = items.length * row;
    // Recessive vertical grid + scale at the bottom.
    ctx.font = `11px ${FONT}`;
    ctx.textAlign = 'center';
    ctx.textBaseline = 'top';
    for (let i = 0; i <= ticks; i++) {
      const x = left + pw * i / ticks;
      ctx.strokeStyle = GRID;
      ctx.beginPath(); ctx.moveTo(Math.round(x) + 0.5, top); ctx.lineTo(Math.round(x) + 0.5, top + ph); ctx.stroke();
      ctx.fillStyle = MUTED;
      ctx.fillText(String(Math.round(max * i / ticks)), x, top + ph + 6);
    }
    items.forEach((it, i) => {
      const y = top + i * row;
      const bh = 14;
      const w = pw * it.n / max;
      ctx.fillStyle = COLOR;
      roundRight(ctx, left, y + (row - bh) / 2, w, bh, 3);
      ctx.font = `12px ${FONT}`;
      ctx.textBaseline = 'middle';
      ctx.textAlign = 'right';
      ctx.fillStyle = INK;
      let name = it.name;
      while (ctx.measureText(name).width > labelW - 4 && name.length > 4) name = name.slice(0, -2) + '…';
      ctx.fillText(name, left - 8, y + row / 2);
      ctx.textAlign = 'left';
      ctx.font = `11px ${FONT}`;
      ctx.fillText(String(it.n), left + w + 5, y + row / 2);
    });
  }

  function downloadPng(canvas) {
    const a = document.createElement('a');
    a.href = canvas.toDataURL('image/png');
    a.download = `${canvas.dataset.title || canvas.id}_${summary.from.replace('/', '-')}_${summary.to.replace('/', '-')}.png`;
    document.body.append(a);
    a.click();
    a.remove();
  }

  // ---- written-up cases (通報表 exports): Naranjo and Hartwig ----

  const bytesOf = async file => new Uint8Array(await file.arrayBuffer());
  const formsFrom = bytes => {
    const wb = XLSX.read(bytes, { type: 'array' });
    return wb.SheetNames.flatMap(n => F.readCases(XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: false, defval: '' })));
  };

  async function loadForms() {
    await window.ADRIdFix.load(folder);
    const found = [];
    const pdfs = [];
    const scan = async dir => {
      for await (const name of dir.keys()) {
        if (!window.ADRPdfForm.isFormFile(name)) continue;
        if (/\.pdf$/i.test(name)) { pdfs.push({ dir, name }); continue; }
        try {
          const f = formsFrom(await bytesOf(await (await dir.getFileHandle(name)).getFile()));
          if (f.length) found.push(f);
        } catch (e) { /* not a readable form */ }
      }
    };
    await scan(folder);
    for await (const name of folder.keys()) {
      if (/^ADR_\d{5}$/.test(name)) await scan(await folder.getDirectoryHandle(name));
    }
    forms = F.mergeCases(found);
    showWritten();
    for (const p of pdfs) {
      try {
        const file = await (await p.dir.getFileHandle(p.name)).getFile();
        const c = await window.ADRPdfForm.readCached(p.name, await bytesOf(file), file.lastModified);
        if (c && /^\d{7}$/.test(c.id)) found.push([c]);
      } catch (e) { /* the PDF reader could not load */ }
    }
    if (pdfs.length) { forms = F.mergeCases(found); showWritten(); }
  }

  async function pickForms(files) {
    await window.ADRIdFix.load(folder);
    const found = [];
    for (const f of files) {
      const bytes = await bytesOf(f);
      try {
        if (/\.pdf$/i.test(f.name)) { const c = await window.ADRPdfForm.readCached(f.name, bytes); if (c) found.push([c]); }
        else found.push(formsFrom(bytes));
      } catch (e) { /* skip */ }
    }
    forms = F.mergeCases(found.concat(forms ? [forms] : []));
    showWritten();
  }

  function showWritten() {
    const box = $('written');
    if (!summary) return;
    const picker = document.createElement('label');
    picker.className = 'file-btn secondary';
    picker.textContent = '選擇通報表檔案';
    const input = document.createElement('input');
    input.type = 'file'; input.multiple = true; input.hidden = true; input.accept = '.xls,.xlsx,.pdf';
    input.addEventListener('change', () => { pickForms([...input.files]); input.value = ''; });
    picker.append(input);
    if (!forms) {
      box.replaceChildren(folder ? '讀取中…' : '沒有 ADR 資料夾：可選取這期的「通報表」Excel 或 PDF。', ' ', folder ? '' : picker);
      return;
    }
    const lo = rocKey(summary.from);
    const hi = rocKey(summary.to);
    const inPeriod = forms.filter(f => /^\d{7}$/.test(f.id) && F.monthOf(f) >= lo && F.monthOf(f) <= hi && !excluded.includes(f.id));
    const nar = S.naranjoBreakdown(inPeriod);
    const hartwig = inPeriod.filter(f => F.hartwigLevel(f.hartwig) >= 4).length;
    const p = document.createElement('p');
    p.textContent = `本期已撰寫 ${inPeriod.length} 件（識別碼 ${lo}–${hi}）；表單記錄 Hartwig ≥4 級 ${hartwig} 件。`;
    const table = document.createElement('table');
    table.className = 'st-months';
    table.innerHTML = '<thead><tr><th>Naranjo</th><th>件數</th><th>%</th></tr></thead>';
    const tb = document.createElement('tbody');
    nar.groups.forEach(g => {
      const tr = document.createElement('tr');
      for (const v of [g.name, g.n, g.pct]) { const td = document.createElement('td'); td.textContent = v; tr.append(td); }
      tb.append(tr);
    });
    table.append(tb);
    const copy = document.createElement('button');
    copy.type = 'button';
    copy.className = 'secondary';
    copy.textContent = '複製 Naranjo 表';
    copy.addEventListener('click', () => copyText(['Naranjo\t件數\t%', ...nar.groups.map(g => `${g.name}\t${g.n}\t${g.pct}`), `Hartwig ≥4 級\t${hartwig}\t`].join('\n')));
    const wrap = document.createElement('div');
    wrap.className = 'table-wrap';
    wrap.append(table);
    const controls = document.createElement('div');
    controls.className = 'controls';
    controls.append(copy, picker);
    // Ids not to count, kept with the trend; and the ids that are counted.
    const ex = document.createElement('label');
    ex.className = 'st-exclude';
    ex.textContent = '不計的識別碼（如重複輸入的舊案例）：';
    const exInput = document.createElement('input');
    exInput.type = 'text';
    exInput.value = excluded.join(' ');
    exInput.placeholder = '1151010';
    exInput.addEventListener('change', async () => {
      excluded = [...new Set(exInput.value.match(/\d{7}/g) || [])];
      showWritten();
      await saveState();
    });
    ex.append(exInput);
    const ids = document.createElement('details');
    ids.className = 'st-check';
    const sum = document.createElement('summary');
    sum.textContent = `計入的識別碼（${inPeriod.length}）`;
    const list = document.createElement('p');
    list.className = 'hint';
    list.textContent = inPeriod.map(f => f.id).sort().join('、');
    ids.append(sum, list);
    box.replaceChildren(p, wrap, controls, ex, ids);
  }

  // ---- trend list ----

  async function loadTrend() {
    let saved = null;
    try {
      if (folder) {
        const file = await (await folder.getFileHandle(TREND_FILE)).getFile();
        const state = JSON.parse(await file.text());
        saved = state.trend;
        excluded = Array.isArray(state.excluded) ? state.excluded : [];
      }
    } catch (e) { /* none yet */ }
    if (!saved) {
      try {
        saved = JSON.parse(localStorage.getItem(TREND_KEY) || 'null');
        excluded = JSON.parse(localStorage.getItem(TREND_KEY + '-excluded') || '[]');
      } catch (e) { /* blocked */ }
    }
    trend = saved && typeof saved === 'object' ? saved : Object.assign({}, S.SEED);
    $('trend').value = S.trendText(trend);
  }

  async function saveTrend() {
    const t = S.parseTrend($('trend').value);
    if (!Object.keys(t).length) { $('trendStatus').textContent = '沒有可讀的月份（每行「年/月 件數」）。'; return; }
    trend = t;
    $('trend').value = S.trendText(trend);
    await saveState();
    if (summary) drawCharts();
  }

  // The trend months and the left-out ids: ADR例會統計.json (or this browser).
  async function saveState() {
    try {
      localStorage.setItem(TREND_KEY, JSON.stringify(trend));
      localStorage.setItem(TREND_KEY + '-excluded', JSON.stringify(excluded));
    } catch (e) { /* blocked */ }
    try {
      if (folder) {
        await window.ADRLocal.serial(async () => {
          const w = await (await folder.getFileHandle(TREND_FILE, { create: true })).createWritable();
          await w.write(JSON.stringify({ trend, excluded, saved: new Date().toISOString() }, null, 1));
          await w.close();
        });
        $('trendStatus').textContent = `已存入 ${TREND_FILE}`;
      } else {
        $('trendStatus').textContent = '已存在這個瀏覽器（沒有 ADR 資料夾）';
      }
    } catch (e) {
      $('trendStatus').textContent = '存檔失敗：' + e.message;
    }
  }

  function addPeriodMonths() {
    if (!summary) { $('trendStatus').textContent = '先貼上 HIS 清單。'; return; }
    const t = Object.assign(S.parseTrend($('trend').value), {});
    summary.byMonth.forEach(m => { t[m.name] = m.n; });
    $('trend').value = S.trendText(t);
    $('trendStatus').textContent = `已加入 ${summary.byMonth.map(m => m.name).join('、')}，按「儲存」保留。`;
  }

  async function copyText(text) {
    try { await navigator.clipboard.writeText(text); toast('已複製'); }
    catch (e) { toast('無法複製：' + e.message); }
  }

  // ---- wiring ----

  $('fileInput').addEventListener('change', async e => {
    for (const f of [...e.target.files]) {
      try {
        const text = textOf(await bytesOf(f), f.name);
        if (isHisText(text)) addSource(f.name, text); else toast(`${f.name} 不是 HIS 清單`);
      }
      catch (err) { toast(`${f.name} 無法讀取：${err.message}`); }
    }
    e.target.value = '';
  });
  $('fromMonth').addEventListener('change', render);
  $('toMonth').addEventListener('change', render);
  $('copyAgenda').addEventListener('click', () => copyText($('agenda').textContent));
  $('copyTable').addEventListener('click', () => copyText(S.countsTsv(summary)));
  document.querySelectorAll('[data-png]').forEach(b => b.addEventListener('click', () => downloadPng($(b.dataset.png))));
  $('saveTrend').addEventListener('click', saveTrend);
  $('addMonths').addEventListener('click', addPeriodMonths);
  $('trend').addEventListener('change', () => { trend = S.parseTrend($('trend').value); if (summary) drawCharts(); });

  // The HIS list (藥物過敏明細) saved in the ADR folder or one of its folders,
  // e.g. ADR\20261224_ADR_meeting\藥物過敏明細.xlsx: any spreadsheet or text
  // file with the HIS header (病歷號 … 是否過敏 / ATC …).
  const isHisText = text => /病歷號/.test(text) && /(^|\t)\s*(是否過敏|ATC)\s*(\t|$)/m.test(text);
  async function loadFolderLists() {
    $('sourceStatus').textContent = '讀取 ADR 資料夾…';
    // One list is often saved as .xlsx and .txt too: read one copy of each name.
    const RANK = { xlsx: 0, xls: 1, txt: 2, tsv: 3, csv: 4 };
    const scan = async (dir, prefix) => {
      const pick = new Map();
      for await (const name of dir.keys()) {
        const m = name.match(/^(.*)\.(xlsx?|txt|tsv|csv)$/i);
        if (!m || /^~\$/.test(name) || /通報表|^ADR通報\.xlsx$/i.test(name)) continue;
        const old = pick.get(m[1]);
        if (!old || RANK[m[2].toLowerCase()] < RANK[old.match(/\.(\w+)$/)[1].toLowerCase()]) pick.set(m[1], name);
      }
      for (const name of pick.values()) {
        try {
          const text = textOf(await bytesOf(await (await dir.getFileHandle(name)).getFile()), name);
          if (isHisText(text)) sources.push({ name: prefix + name, text });
        } catch (e) { /* not readable */ }
      }
    };
    await scan(folder, '');
    for await (const name of folder.keys()) {
      if (/\.[a-z0-9]{2,5}$/i.test(name) || /^(ADR_cards|backups|\.git)$/i.test(name)) continue;
      let dir = null;
      try { dir = await folder.getDirectoryHandle(name); } catch (e) { continue; }
      await scan(dir, name + '\\');
    }
    if (sources.length) refresh();
    else $('sourceStatus').textContent = 'ADR 資料夾裡沒有找到 HIS 清單（藥物過敏明細）。可按「選擇檔案」。';
  }

  (async () => {
    folder = window.ADRLocal ? await window.ADRLocal.detect() : null;
    await loadTrend();
    if (folder) await loadFolderLists().catch(e => { $('sourceStatus').textContent = '讀取失敗：' + e.message; });
    else $('sourceStatus').textContent = '沒有連到 ADR 資料夾：請按「選擇檔案」選取藥物過敏明細。';
    if (folder) loadForms().catch(() => { forms = []; showWritten(); });
  })();
})();
