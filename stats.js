// 例會統計: the counts and charts that open the ADR committee agenda
// ("一、院內通報 ADR 件數"), from the full HIS ADR export of the period.
// Pure: window.ADRStats in the browser, module.exports in Node.
(function (root) {
  'use strict';

  const inNode = typeof module !== 'undefined' && module.exports;
  const P = inNode ? require('./parse.js') : root.ADRParse;

  // ---- reading ----

  // One HIS row, the same in every paste (pastes of overlapping months).
  const rowId = r => [r.chartNo, String(r.drugCode).trim().toUpperCase(), P.formatDateTime(r.date), r.symptom].join('|');

  // Several pastes or files → every HIS row once, and the cases grouped like
  // the cards (same 病歷號 + 得知日期 + 症狀 = one case).
  function combine(texts) {
    const seen = new Map();
    const skipped = [];
    texts.forEach((text, i) => {
      const { rawRows, skipped: s } = P.parseText(text);
      rawRows.forEach(r => { if (!seen.has(rowId(r))) seen.set(rowId(r), r); });
      s.forEach(x => skipped.push(Object.assign({ source: i }, x)));
    });
    const rows = [...seen.values()];
    return { rows, cases: P.groupCases(rows), skipped };
  }

  // "2026/8" for a date: the agenda's month label.
  const monthLabel = d => `${d.getFullYear()}/${d.getMonth() + 1}`;
  const monthNum = label => { const [y, m] = label.split('/').map(Number); return y * 12 + m; };

  // ---- classifying a drug ----

  // ATC level 2 (first 3 characters), for drugs HIS gave no 藥理分類名稱.
  const ATC2 = {
    A02: 'Drugs for acid related disorders', A03: 'Gastrointestinal disorders', A10: 'Blood glucose lowering drugs',
    B01: 'Antithrombotic agents', C01: 'Cardiac therapy', C03: 'Diuretics', C07: 'Beta blocking agents',
    C08: 'Calcium channel blockers', C09: 'Renin-angiotensin system', C10: 'Lipid modifying agents',
    H02: 'Corticosteroids for Systemic Use', J01: 'Antibacterials', J02: 'Antimycotics', J04: 'Antimycobacterials',
    J05: 'Antivirals', J07: 'Vaccines', L01: 'Antineoplastic agents', L04: 'Immunosuppressants',
    M01: 'NSAID', M03: 'Muscle relaxants', M04: 'Antigout preparations', N02: 'Analgesics', N03: 'Antiepileptics',
    N05: 'Psycholeptics', N06: 'Psychoanaleptics', R03: 'Obstructive airway', R05: 'Cough and cold preparations',
    R06: 'Antihistamines', V08: 'Contrast Media',
  };

  // The class a drug is counted under: HIS 藥理分類名稱, else ATC level 2,
  // else "Unclassified" (listed on the page so it can be checked).
  function classOf(item) {
    const name = String(item.drugClass || '').trim();
    if (name) return { name, from: 'HIS' };
    const atc2 = String(item.atc || '').trim().toUpperCase().slice(0, 3);
    if (ATC2[atc2]) return { name: ATC2[atc2], from: 'ATC' };
    return { name: 'Unclassified', from: '' };
  }

  // NSAIDs by ingredient, from the ATC code (brands, strengths and routes
  // of one ingredient share it).
  const NSAID_ATC = {
    M01AB01: 'Indomethacin', M01AB05: 'Diclofenac', M01AB08: 'Etodolac', M01AB15: 'Ketorolac',
    M01AB16: 'Aceclofenac', M01AB55: 'Diclofenac', M01AC01: 'Piroxicam', M01AC02: 'Tenoxicam',
    M01AC06: 'Meloxicam', M01AE01: 'Ibuprofen', M01AE02: 'Naproxen', M01AE03: 'Ketoprofen',
    M01AE09: 'Flurbiprofen', M01AE14: 'Dexibuprofen', M01AE17: 'Dexketoprofen', M01AE51: 'Ibuprofen',
    M01AG01: 'Mefenamic acid', M01AG02: 'Tolfenamic acid', M01AH01: 'Celecoxib', M01AH04: 'Parecoxib',
    M01AH05: 'Etoricoxib', M01AX01: 'Nabumetone', M01AX17: 'Nimesulide',
  };
  const isNsaid = item => /^M01A/i.test(item.atc || '') || /NSAID|non-?steroid/i.test(item.drugClass || '');
  function nsaidName(item) {
    const atc = String(item.atc || '').toUpperCase();
    if (NSAID_ATC[atc]) return NSAID_ATC[atc];
    // Unknown code: the drug's first word ("Voren 25 mg" → "Voren").
    const word = (String(item.drug || '').match(/[A-Za-z][A-Za-z-]+/) || [atc || 'Unknown'])[0];
    return word.charAt(0).toUpperCase() + word.slice(1).toLowerCase();
  }

  // Antibiotics by group, from ATC J01.
  const ANTIBIOTIC_GROUPS = [
    ['J01C', 'Penicillins'], ['J01D', 'Other beta-lactams'], ['J01M', 'Quinolone'], ['J01A', 'Tetracyclines'],
    ['J01F', 'Macrolides'], ['J01E', 'Sulfonamides'],
  ];
  const isAntibiotic = item => /^J01/i.test(item.atc || '');
  function antibioticGroup(item) {
    const atc = String(item.atc || '').toUpperCase();
    const hit = ANTIBIOTIC_GROUPS.find(([prefix]) => atc.startsWith(prefix));
    return hit ? hit[1] : 'Others';
  }

  // ---- counting ----

  // Counts of `keysOf(case)` (each key once per case), largest first.
  function tally(cases, keysOf) {
    const counts = new Map();
    cases.forEach(c => new Set(keysOf(c)).forEach(k => counts.set(k, (counts.get(k) || 0) + 1)));
    return [...counts].map(([name, n]) => ({ name, n })).sort((a, b) => b.n - a.n || a.name.localeCompare(b.name));
  }

  // Everything the agenda needs for months `from`..`to` ("2026/8".."2026/11").
  function summarize({ rows, cases }, from, to) {
    const inPeriod = d => monthNum(monthLabel(d)) >= monthNum(from) && monthNum(monthLabel(d)) <= monthNum(to);
    const periodCases = cases.filter(c => inPeriod(c.date));
    const periodRows = rows.filter(r => inPeriod(r.date));
    const byMonth = tally(periodCases, c => [monthLabel(c.date)]).sort((a, b) => monthNum(a.name) - monthNum(b.name));
    const rowsByMonth = new Map(tally(periodRows.map(r => ({ items: [r], date: r.date })), c => [monthLabel(c.date)]).map(x => [x.name, x.n]));
    const unclassified = [];
    periodCases.forEach(c => c.items.forEach(item => {
      if (classOf(item).name === 'Unclassified') unclassified.push({ month: monthLabel(c.date), drug: item.drug, atc: item.atc || '' });
    }));
    return {
      from, to,
      cases: periodCases.length,
      rows: periodRows.length,
      byMonth: byMonth.map(m => Object.assign(m, { rows: rowsByMonth.get(m.name) || 0 })),
      classes: tally(periodCases, c => c.items.map(i => classOf(i).name)),
      fromAtc: [...new Set(periodCases.flatMap(c => c.items).filter(i => classOf(i).from === 'ATC').map(i => `${i.drug}（${i.atc}）→ ${classOf(i).name}`))],
      unclassified,
      nsaid: tally(periodCases, c => c.items.filter(isNsaid).map(nsaidName)),
      nsaidCases: periodCases.filter(c => c.items.some(isNsaid)).length,
      antibiotics: tally(periodCases, c => c.items.filter(isAntibiotic).map(antibioticGroup)),
      antibioticCases: periodCases.filter(c => c.items.some(isAntibiotic)).length,
    };
  }

  // ---- monthly trend: past agendas + months read from exports ----

  // From the last agenda (第026次); months read later are added to this.
  const SEED = {
    '2025/1': 75, '2025/2': 96, '2025/3': 109, '2025/4': 75, '2025/5': 78, '2025/6': 80, '2025/7': 66,
    '2025/8': 72, '2025/9': 110, '2025/10': 118, '2025/11': 70, '2025/12': 86, '2026/1': 105, '2026/2': 79,
    '2026/3': 111, '2026/4': 109, '2026/5': 88, '2026/6': 90, '2026/7': 102,
  };

  // "2025/1 75" lines ↔ { '2025/1': 75 }, for the editable list on the page.
  const trendText = t => Object.keys(t).sort((a, b) => monthNum(a) - monthNum(b)).map(k => `${k} ${t[k]}`).join('\n');
  function parseTrend(text) {
    const t = {};
    String(text).split(/\r?\n/).forEach(line => {
      const m = line.trim().match(/^(\d{4})\s*[\/\-.]\s*(\d{1,2})\s+(\d+)$/);
      if (m) t[`${m[1]}/${Number(m[2])}`] = Number(m[3]);
    });
    return t;
  }
  // Keeps the months of the last `count` months up to and including `to`.
  function trendWindow(t, to, count = 23) {
    const end = monthNum(to);
    return Object.keys(t).filter(k => monthNum(k) <= end && monthNum(k) > end - count)
      .sort((a, b) => monthNum(a) - monthNum(b)).map(k => ({ name: k, n: t[k] }));
  }

  // ---- agenda text ----

  const roc = label => { const [y, m] = label.split('/').map(Number); return `${y - 1911}年${m}月`; };
  const pct = (k, n) => `${Math.round((k / n) * 100)}%`;
  function agendaText(s) {
    const lines = [`本會期院內通報 ADR 件數共 **${s.cases}** 件 (${roc(s.from)}至${roc(s.to)})`];
    const cls = s.classes.filter(c => c.name !== 'Unclassified');
    if (cls.length) {
      lines.push(`按藥理分類：以**${cls[0].name}**最多，共 **${cls[0].n}** 件` +
        (cls[1] ? `；${cls[1].name} 次之，共 **${cls[1].n}** 件。` : '。'));
    }
    if (s.nsaid.length) {
      lines.push(`NSAID (共 **${s.nsaidCases}** 件) 個別件數：以 ${s.nsaid[0].name} 共 **${s.nsaid[0].n}** 件最多 (${pct(s.nsaid[0].n, s.nsaidCases)})。`);
    }
    if (s.antibiotics.length) {
      lines.push(`抗生素 (共 **${s.antibioticCases}** 件) 個別件數：以 ${s.antibiotics[0].name} 類共 **${s.antibiotics[0].n}** 件最多 (${pct(s.antibiotics[0].n, s.antibioticCases)})。`);
    }
    return lines.join('\n');
  }

  // Tab-separated counts (no names or 病歷號), for pasting into Word/Excel.
  function countsTsv(s) {
    const block = (title, list) => [title, ...list.map(x => `${x.name}\t${x.n}`)].join('\n');
    return [
      block(`藥品不良反應（${s.from}–${s.to}，共 ${s.cases} 件）`, s.classes),
      block(`NSAID 類藥物不良反應（共 ${s.nsaidCases} 件）`, s.nsaid),
      block(`抗生素類藥物不良反應（共 ${s.antibioticCases} 件）`, s.antibiotics),
    ].join('\n\n');
  }

  // ---- written-up cases: Naranjo and Hartwig ----

  // Naranjo groups from the numeric score (the forms' own label is sometimes wrong).
  function naranjoBreakdown(forms) {
    const groups = [['確定 (≥9)', s => s >= 9], ['極可能 (5–8)', s => s >= 5 && s <= 8], ['可能 (1–4)', s => s >= 1 && s <= 4], ['懷疑 (≤0)', s => s <= 0]];
    const scored = forms.map(f => Number((String(f.naranjoScore).match(/-?\d+/) || [])[0])).filter(n => !isNaN(n));
    return {
      scored: scored.length,
      unscored: forms.length - scored.length,
      groups: groups.map(([name, test]) => {
        const n = scored.filter(test).length;
        return { name, n, pct: scored.length ? pct(n, scored.length) : '–' };
      }),
    };
  }

  const api = {
    combine, summarize, classOf, nsaidName, isNsaid, antibioticGroup, isAntibiotic, monthLabel,
    SEED, trendText, parseTrend, trendWindow, agendaText, countsTsv, naranjoBreakdown, roc,
  };
  if (inNode) module.exports = api;
  else root.ADRStats = api;
})(typeof window !== 'undefined' ? window : globalThis);
