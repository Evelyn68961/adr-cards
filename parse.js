// Parsing and formatting for ADR cards. Pure functions only, so the same file
// runs in the browser (window.ADRParse) and in Node tests (module.exports).
(function (root) {
  'use strict';

  // Column layouts. With a header row, columns are found by name (aliases
  // cover the HIS export and the monthly Excel sheet); without one, the
  // layout is picked by column count. `date` lists candidates in priority
  // order: 登記日 when HIS filled it in (often empty), else 最後異動時間.
  const HEADER_ALIASES = {
    chartNo: ['病歷號'],
    name: ['姓名'],
    drugCode: ['藥碼'],
    drug: ['MDPNAME', '藥名', '藥品'],
    severity: ['嚴重程度', '嚴重度'],
    source: ['記錄來源', '通報來源', '通報人員'],
    symptom: ['症狀'],
    date: ['得知日期', '登記日', '最後異動時間'],
    // Who keyed the reaction into HIS: the 通報者 on the meeting list.
    hisUser: ['最後異動者'],
    hisUserId: ['最後異動者員編'],
    // For the meeting statistics (stats.js).
    atc: ['ATC'],
    drugClass: ['藥理分類名稱'],
    allergy: ['是否過敏'],
  };
  const LAYOUTS = {
    // HIS export: 病歷號 姓名 藥碼 MDPNAME ATC 藥理分類 藥理分類名稱 嚴重程度 記錄來源
    //             是否過敏 登記日 症狀 疫苗接種日期 疫苗接種院所 最後異動者員編 最後異動者 最後異動時間
    17: { chartNo: 0, name: 1, drugCode: 2, drug: 3, severity: 7, source: 8, symptom: 11, date: [10, 16], hisUserId: 14, hisUser: 15, atc: 4, drugClass: 6, allergy: 9 },
    // Monthly Excel sheet: 識別碼 病歷號 姓名 藥碼 藥名 嚴重度 通報來源 症狀 得知日期
    9: { chartNo: 1, name: 2, drugCode: 3, drug: 4, severity: 5, source: 6, symptom: 7, date: [8] },
    // Same without 識別碼 (sheet rows from before the column was added)
    8: { chartNo: 0, name: 1, drugCode: 2, drug: 3, severity: 4, source: 5, symptom: 6, date: [7] },
  };
  const CHART_NO = /^\d{9}[A-Z]$/i;

  function headerLayout(cells) {
    const norm = cells.map(c => c.replace(/\s/g, '').toUpperCase());
    const find = name => norm.indexOf(name.toUpperCase());
    const layout = {};
    for (const [key, names] of Object.entries(HEADER_ALIASES)) {
      const found = names.map(find).filter(i => i >= 0);
      if (found.length) layout[key] = key === 'date' ? found : found[0];
    }
    return 'chartNo' in layout && 'date' in layout ? { cols: layout, width: cells.length } : null;
  }

  // Accepts the formats the date column shows up in:
  //   2026/10/5 9:57[:01], 2026-10-05 09:57   (Gregorian Y/M/D)
  //   115/10/05 09:57                          (ROC Y/M/D)
  //   10/5/26 9:57                             (Excel "m/d/yy h:mm" display)
  function parseDate(text) {
    const m = String(text || '').trim().match(
      /^(\d{1,4})[\/\-.](\d{1,2})[\/\-.](\d{1,4})(?:[ T]+(\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
    if (!m) return null;
    const [a, b, c] = [m[1], m[2], m[3]].map(Number);
    let y, mo, d;
    if (m[1].length === 4) { y = a; mo = b; d = c; }
    else if (m[1].length === 3) { y = a + 1911; mo = b; d = c; }
    else { mo = a; d = b; y = m[3].length === 4 ? c : 2000 + c; }
    const date = new Date(y, mo - 1, d, Number(m[4] || 0), Number(m[5] || 0), Number(m[6] || 0));
    if (date.getMonth() !== mo - 1 || date.getDate() !== d) return null;
    return date;
  }

  // "【RT給】Combivent 吸入 2.5 mL" -> "Combivent 吸入 2.5 mL"
  // "★Vancomycin SANDOZ 針 1 g"   -> "Vancomycin SANDOZ 針 1 g"
  // "Cefin 針【禁用含鈣溶液】2 g/Vial" -> "Cefin 針 2 g/Vial"
  function cleanDrug(text) {
    return String(text || '')
      .replace(/【[^】]*】/g, ' ')
      .replace(/[★☆◎●○▲△■□◆◇※＊*]/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();
  }

  // "Rash,Swelling of the skin" -> "Rash、Swelling of the skin"
  function cleanSymptom(text) {
    return String(text || '')
      .split(/\s*[,，;；、]\s*/)
      .map(s => s.trim())
      .filter(Boolean)
      .join('、');
  }

  function formatDate(date) {
    return `${date.getFullYear()}/${date.getMonth() + 1}/${date.getDate()}`;
  }

  function formatDateTime(date) {
    const pad = n => String(n).padStart(2, '0');
    return `${formatDate(date)} ${pad(date.getHours())}:${pad(date.getMinutes())}:${pad(date.getSeconds())}`;
  }

  // 識別碼 prefix: ROC year + 2-digit month, e.g. 2026/10 -> "11510".
  function monthKey(date) {
    return String(date.getFullYear() - 1911) + String(date.getMonth() + 1).padStart(2, '0');
  }

  // Monthly sheet name in the Excel workbook, e.g. 2026/10 -> "202610".
  function sheetName(date) {
    return String(date.getFullYear()) + String(date.getMonth() + 1).padStart(2, '0');
  }

  // HIS puts line breaks inside cells (e.g. 記錄來源), so one record can span
  // several lines. A record starts at a line whose first cell (second, after
  // a 識別碼) is a chart number, or at a header; any other line continues the
  // previous record.
  function splitRecords(text) {
    const records = [];
    String(text || '').split(/\r?\n/).forEach((line, i) => {
      const [first = '', second = ''] = line.split('\t').map(c => c.trim());
      if (CHART_NO.test(first) || CHART_NO.test(second) || first === '病歷號' || second === '病歷號') {
        records.push({ line: i + 1, text: line });
      } else if (records.length && line.trim()) {
        records[records.length - 1].text += '\n' + line;
      }
    });
    return records;
  }

  // Splits a record into cells. A line break inside a record sometimes stands
  // in for a lost tab, so while there are too few cells, the first cell with
  // an inner line break is split at its last break.
  function splitCells(text, width) {
    const cells = text.split('\t');
    while (width && cells.length < width) {
      const i = cells.findIndex(c => c.trim().includes('\n'));
      if (i < 0) break;
      const c = cells[i].trim();
      const cut = c.lastIndexOf('\n');
      cells.splice(i, 1, c.slice(0, cut), c.slice(cut + 1));
    }
    return cells.map(c => c.replace(/\s*\n\s*/g, ' ').trim());
  }

  // 得知日期 from the date columns in priority order (登記日, then
  // 最後異動時間). HIS sometimes keeps a 登記日 from years before (an old
  // record edited again): one more than STALE_DAYS before 最後異動時間 is
  // ignored and returned as `oldDate`, so the page can say so.
  const STALE_DAYS = 31;
  function pickDate(dates) {
    const found = dates.filter(Boolean);
    const [first, last] = [found[0], found[found.length - 1]];
    if (found.length > 1 && last - first > STALE_DAYS * 86400000) return { date: last, oldDate: first };
    return { date: first || null, oldDate: null };
  }

  // Returns { rows, skipped }. Rows keep every field the Excel sheet needs;
  // the card only shows a subset. Records that have a chart number but fail
  // to parse are reported in `skipped`.
  function parseText(text) {
    const rows = [];
    const skipped = [];
    let header = null;
    splitRecords(text).forEach(rec => {
      if (rec.text.split('\t').slice(0, 2).some(c => c.trim() === '病歷號')) {
        header = headerLayout(splitCells(rec.text));
        return;
      }
      const tabs = rec.text.split('\t').length;
      const width = header ? header.width : tabs >= 12 || rec.text.includes('\n') ? 17 : tabs === 9 ? 9 : 8;
      const cells = splitCells(rec.text, width);
      const cols = header ? header.cols : LAYOUTS[width];
      const get = key => (key in cols ? cells[cols[key]] || '' : '');
      const { date, oldDate } = pickDate(cols.date.map(i => parseDate(cells[i])));
      if (!date) { skipped.push({ line: rec.line, reason: '無法辨識得知日期' }); return; }
      rows.push({
        chartNo: get('chartNo').toUpperCase(),
        name: get('name'),
        drugCode: get('drugCode'),
        drugRaw: get('drug'),
        severity: get('severity'),
        source: get('source'),
        hisUser: get('hisUser'),
        hisUserId: get('hisUserId').toUpperCase(),
        symptomRaw: get('symptom'),
        date,
        oldDate,
        drug: cleanDrug(get('drug')),
        symptom: cleanSymptom(get('symptom')),
        atc: get('atc').toUpperCase(),
        drugClass: get('drugClass'),
        // 0_藥物不良反應 or 1_藥物過敏 (allergy history): the meeting counts only the first.
        allergy: get('allergy'),
        // 最後異動時間 (the last date column): the month the meeting counts a record in.
        edited: parseDate(cells[cols.date[cols.date.length - 1]]) || date,
      });
    });
    return { rows: groupCases(rows), skipped, rawRows: rows };
  }

  // HIS lists one row per suspected drug. Rows for the same patient, 得知日期
  // and 症狀 are one case: one card, one 識別碼 and one Excel row, with the
  // drugs joined by DRUG_SEP in paste order.
  const DRUG_SEP = '、';
  function groupCases(rows) {
    const cases = new Map();
    rows.forEach(r => {
      const key = [r.chartNo, formatDateTime(r.date), r.symptom].join('|');
      const c = cases.get(key);
      // Each drug of the case, as HIS gave it (the statistics count by class).
      const item = { drugCode: r.drugCode, drug: r.drug, atc: r.atc, drugClass: r.drugClass };
      if (!c) { cases.set(key, Object.assign({}, r, { items: [item] })); return; }
      if (splitCodes(c.drugCode).includes(String(r.drugCode).trim().toUpperCase())) return;
      c.items.push(item);
      const join = (a, b) => [a, b].filter(Boolean).join(DRUG_SEP);
      c.drugCode = join(c.drugCode, r.drugCode);
      c.drugRaw = join(c.drugRaw, r.drugRaw);
      c.drug = join(c.drug, r.drug);
      if (r.severity && !c.severity.split(DRUG_SEP).includes(r.severity)) c.severity = join(c.severity, r.severity);
    });
    return [...cases.values()];
  }

  // "ISO06、RIF04" -> ['ISO06', 'RIF04']
  function splitCodes(code) {
    return String(code || '').split(/\s*[、,，;；/]\s*/).map(s => s.trim().toUpperCase()).filter(Boolean);
  }

  // Sorts by 得知日期 (date + time) and assigns 識別碼. Cases the workbook already
  // holds keep their number (`ledger.idFor`, marked `recorded`). `startSeq`, when
  // given, applies to the earliest month with new cases; every other month
  // continues from `ledger.nextSeq(key)`, or 1 without a ledger.
  // `fixed` (Map rowKey -> 識別碼) holds numbers typed on a card: that case
  // takes the number (marked `fixed`; `previousId` is its number in Excel, if
  // any), and automatic numbering skips it.
  function assignIds(rows, startSeq, ledger, fixed = new Map()) {
    const sorted = rows.slice().sort((a, b) => a.date - b.date);
    const known = r => (ledger ? ledger.idFor(r) : null);
    const fixedOf = r => fixed.get(rowKey(r.chartNo, r.drugCode, r.date));
    const taken = new Set(sorted.map(fixedOf).filter(Boolean));
    const firstNew = sorted.find(r => !known(r) && !fixedOf(r));
    const firstKey = firstNew ? monthKey(firstNew.date) : null;
    const counters = {};
    return sorted.map(r => {
      const id = known(r);
      const own = fixedOf(r);
      if (own) return Object.assign({}, r, { id: own, fixed: true, recorded: !!id, previousId: id || null });
      if (id) return Object.assign({}, r, { id, recorded: true });
      const key = monthKey(r.date);
      if (!(key in counters)) {
        counters[key] = key === firstKey && startSeq ? Math.max(1, startSeq | 0)
          : ledger ? ledger.nextSeq(key) : 1;
      }
      let next;
      do next = key + String(counters[key]++).padStart(2, '0'); while (taken.has(next));
      return Object.assign({}, r, { id: next });
    });
  }

  // One row of the monthly Excel sheet (raw HIS text, as the sheet stores it).
  const SHEET_HEADER = ['識別碼', '病歷號', '姓名', '藥碼', '藥名', '嚴重度', '通報來源', '症狀', '得知日期'];
  function sheetRow(r) {
    return [r.id || '', r.chartNo, r.name, r.drugCode, r.drugRaw, r.severity, r.source, r.symptomRaw, r.date];
  }

  // Identifies a report across the paste and the workbook, to avoid
  // appending the same row twice. A case's drug codes count in any order.
  function rowKey(chartNo, drugCode, date) {
    return [String(chartNo).trim().toUpperCase(), splitCodes(drugCode).sort().join(DRUG_SEP),
      date instanceof Date ? formatDateTime(date) : ''].join('|');
  }

  // Tab-separated rows (no header) for pasting under an existing month's sheet.
  function toTsv(rows) {
    return rows.map(r => sheetRow(r)
      .map(v => (v instanceof Date ? formatDateTime(v) : String(v).replace(/[\t\r\n]+/g, ' ')))
      .join('\t')).join('\r\n');
  }

  const api = {
    parseDate, cleanDrug, cleanSymptom, formatDate, formatDateTime, monthKey, sheetName,
    parseText, groupCases, assignIds, SHEET_HEADER, sheetRow, rowKey, toTsv, splitCodes,
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.ADRParse = api;
})(typeof window !== 'undefined' ? window : globalThis);
