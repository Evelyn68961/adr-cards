// 例會統計: the counts and charts that open the ADR committee agenda
// ("一、院內通報 ADR 件數"), from the full HIS ADR export of the period.
// Pure: window.ADRStats in the browser, module.exports in Node.
(function (root) {
  'use strict';

  const inNode = typeof module !== 'undefined' && module.exports;
  const P = inNode ? require('./parse.js') : root.ADRParse;

  // ---- reading ----

  // One HIS row, the same in every file (the list is saved as .xlsx, .txt …).
  const rowId = r => [r.chartNo, String(r.drugCode).trim().toUpperCase(), P.formatDateTime(r.edited), r.symptom, r.allergy].join('|');

  // Several files or pastes → every HIS row once. A row that a file lists
  // twice stays twice; the same list saved in two files counts once (each
  // row is kept as often as the file that has it most often).
  function combine(texts) {
    const best = new Map();   // rowId -> rows
    const skipped = [];
    texts.forEach((text, i) => {
      const { rawRows, skipped: s } = P.parseText(text);
      const here = new Map();
      rawRows.forEach(r => { const k = rowId(r); if (!here.has(k)) here.set(k, []); here.get(k).push(r); });
      here.forEach((list, k) => { if (!best.has(k) || best.get(k).length < list.length) best.set(k, list); });
      s.forEach(x => skipped.push(Object.assign({ source: i }, x)));
    });
    const rows = [...best.values()].flat();
    return { rows, skipped };
  }

  // The meeting counts adverse reactions only: 是否過敏 "0_藥物不良反應",
  // not "1_藥物過敏" (allergy history). A list without the column counts all.
  const isAdr = r => !r.allergy || /^0|不良反應/.test(r.allergy);

  // "2026/8" for a date: the agenda's month label.
  const monthLabel = d => `${d.getFullYear()}/${d.getMonth() + 1}`;
  const monthNum = label => { const [y, m] = label.split('/').map(Number); return y * 12 + m; };

  // ---- classifying a drug ----

  // ATC level 2 (first 3 characters) → the class label on the chart.
  const ATC2 = {
    A01: 'Stomatological preparations', A02: 'Drugs for acid related disorders', A03: 'Gastrointestinal disorders',
    A04: 'Antiemetics', A05: 'Bile and liver therapy', A06: 'Laxatives', A07: 'Antidiarrheals',
    A10: 'Blood glucose lowering drugs', A11: 'Vitamins', A12: 'Mineral supplements', A16: 'Other alimentary tract products',
    B01: 'Antithrombotic agents', B02: 'Antihemorrhagics', B03: 'Antianemic preparations', B05: 'Blood substitutes and perfusion solutions',
    C01: 'Cardiac therapy', C02: 'Antihypertensives', C03: 'Diuretics', C04: 'Peripheral vasodilators', C05: 'Vasoprotectives',
    C07: 'Beta blocking agents', C08: 'Calcium channel blockers', C09: 'Renin-angiotensin system', C10: 'Lipid modifying agents',
    D01: 'Antifungals for dermatological use', D06: 'Dermatological antibiotics', D07: 'Dermatological corticosteroids',
    G03: 'Sex hormones', G04: 'Urologicals', H01: 'Pituitary and hypothalamic hormones', H02: 'Corticosteroids for Systemic Use',
    H03: 'Thyroid therapy', H05: 'Calcium homeostasis', J01: 'Antibacterials', J02: 'Antimycotics', J04: 'Antimycobacterials',
    J05: 'Antivirals', J06: 'Immune sera and immunoglobulins', J07: 'Vaccines', L01: 'Antineoplastic agents',
    L02: 'Endocrine therapy', L03: 'Immunostimulants', L04: 'Immunosuppressants', M01: 'NSAID', M03: 'Muscle relaxants',
    M04: 'Antigout preparations', M05: 'Drugs for bone diseases', N01: 'Anesthetics', N02: 'Analgesics', N03: 'Antiepileptics',
    N04: 'Anti-parkinson drugs', N05: 'Psycholeptics', N06: 'Psychoanaleptics', N07: 'Other nervous system drugs',
    P01: 'Antiprotozoals', P02: 'Anthelmintics', R01: 'Nasal preparations', R03: 'Obstructive airway',
    R05: 'Cough and cold preparations', R06: 'Antihistamines', S01: 'Ophthalmologicals', S02: 'Otologicals', S03: 'Ophthalmological and otological preparations', V03: 'All other therapeutic products',
    V04: 'Diagnostic agents', V08: 'Contrast Media',
  };

  // HIS sometimes leaves ATC empty for a drug keyed by hand: the ATC from
  // the drug name, for common ones (listed on the page as "ATC 依藥名").
  const NAME_ATC = [
    [/clindamycin|lindacin|dalacin/i, 'J01FF01'], [/penicillin\s*G|benzylpenicillin/i, 'J01CE01'],
    [/amoxicillin|amoxil/i, 'J01CA04'], [/augmentin|curam/i, 'J01CR02'], [/ampicillin/i, 'J01CA01'],
    [/piperacillin|tazocin|tapimycin/i, 'J01CR05'], [/cefazolin|cephalexin|keflex/i, 'J01DB'],
    [/ceftriaxone|cefin|rocephin/i, 'J01DD04'], [/cefoperazone|brosym|burotam/i, 'J01DD62'],
    [/levofloxacin|cravit/i, 'J01MA12'], [/ciprofloxacin|ciproxin/i, 'J01MA02'], [/moxifloxacin|avelox/i, 'J01MA14'],
    [/doxycycline/i, 'J01AA02'], [/minocycline/i, 'J01AA08'], [/tigecycline|tygacil/i, 'J01AA12'],
    [/vancomycin/i, 'J01XA01'], [/teicoplanin|teicod|targocid/i, 'J01XA02'], [/sulfamethoxazole|baktar|bactrim/i, 'J01EE01'],
    [/azithromycin|zithromax/i, 'J01FA10'], [/clarithromycin|klaricid/i, 'J01FA09'], [/metronidazole|flagyl/i, 'J01XD01'],
    [/diclofenac|voren|cataflam|meitan/i, 'M01AB05'], [/ibuprofen|ibufor/i, 'M01AE01'], [/ketorolac/i, 'M01AB15'],
    [/mefenamic|ponstan/i, 'M01AG01'], [/celecoxib|celebrex/i, 'M01AH01'], [/acetaminophen|paracetamol|panadol|acetal/i, 'N02BE01'],
  ];
  const nameAtc = r => { const hit = NAME_ATC.find(([re]) => re.test(r.drug || '')); return hit ? hit[1] : ''; };
  // ATC of a row: HIS's, else from the drug name.
  const atcOf = r => String(r.atc || '').trim().toUpperCase() || nameAtc(r);

  // The class a row is counted under: ATC level 2 (M01 = "NSAID"). A row
  // without ATC counts in the total but not in the class chart.
  function classOf(r) {
    const atc2 = atcOf(r).slice(0, 3);
    if (!/^[A-Z]\d\d$/.test(atc2)) return '';
    return ATC2[atc2] || atc2;
  }

  // NSAIDs by ingredient, from the ATC code (brands, strengths and routes
  // of one ingredient share it).
  const NSAID_ATC = {
    M01AB01: 'Indomethacin', M01AB02: 'Sulindac', M01AB05: 'Diclofenac', M01AB08: 'Etodolac', M01AB15: 'Ketorolac',
    M01AB16: 'Aceclofenac', M01AB55: 'Diclofenac', M01AC01: 'Piroxicam', M01AC02: 'Tenoxicam', M01AC05: 'Lornoxicam',
    M01AC06: 'Meloxicam', M01AE01: 'Ibuprofen', M01AE02: 'Naproxen', M01AE03: 'Ketoprofen', M01AE09: 'Flurbiprofen',
    M01AE11: 'Tiaprofenic acid', M01AE14: 'Dexibuprofen', M01AE17: 'Dexketoprofen', M01AE51: 'Ibuprofen',
    M01AG01: 'Mefenamic acid', M01AG02: 'Tolfenamic acid', M01AH01: 'Celecoxib', M01AH04: 'Parecoxib',
    M01AH05: 'Etoricoxib', M01AX01: 'Nabumetone', M01AX17: 'Nimesulide',
  };
  const isNsaid = r => /^M01A/.test(atcOf(r));
  function nsaidName(r) {
    const atc = atcOf(r);
    if (NSAID_ATC[atc]) return NSAID_ATC[atc];
    // Unknown code: the drug's first word ("Voren 25 mg" → "Voren").
    const word = (String(r.drug || '').match(/[A-Za-z][A-Za-z-]+/) || [atc || 'Unknown'])[0];
    return word.charAt(0).toUpperCase() + word.slice(1).toLowerCase();
  }

  // Antibiotics by group, from ATC J01 level 3.
  const ANTIBIOTIC_GROUPS = [
    ['J01C', 'Penicillins'], ['J01D', 'Other beta-lactams'], ['J01M', 'Quinolone'], ['J01A', 'Tetracyclines'],
    ['J01F', 'Macrolides'], ['J01E', 'Sulfonamides'],
  ];
  const isAntibiotic = r => /^J01/.test(atcOf(r));
  function antibioticGroup(r) {
    const atc = atcOf(r);
    const hit = ANTIBIOTIC_GROUPS.find(([prefix]) => atc.startsWith(prefix));
    return hit ? hit[1] : 'Others';
  }

  // ---- counting ----

  // Counts by name, largest first.
  function tally(rows, keyOf) {
    const counts = new Map();
    rows.forEach(r => { const k = keyOf(r); if (k) counts.set(k, (counts.get(k) || 0) + 1); });
    return [...counts].map(([name, n]) => ({ name, n })).sort((a, b) => b.n - a.n || a.name.localeCompare(b.name));
  }

  // Months with adverse-reaction rows, oldest first.
  const monthsOf = rows => [...new Set(rows.filter(isAdr).map(r => monthLabel(r.edited)))].sort((a, b) => monthNum(a) - monthNum(b));

  // Everything the agenda needs for months `from`..`to` ("2026/8".."2026/11").
  // Each HIS row (one drug of one reaction) is one 件, as on past agendas.
  function summarize({ rows }, from, to) {
    const inPeriod = r => monthNum(monthLabel(r.edited)) >= monthNum(from) && monthNum(monthLabel(r.edited)) <= monthNum(to);
    const all = rows.filter(inPeriod);
    const adr = all.filter(isAdr);
    const unknown = tally(adr.filter(r => classOf(r) && !ATC2[atcOf(r).slice(0, 3)]), r => `${atcOf(r).slice(0, 3)}（${r.drug}）`);
    return {
      from, to,
      cases: adr.length,
      allergies: all.length - adr.length,
      byMonth: tally(adr, r => monthLabel(r.edited)).sort((a, b) => monthNum(a.name) - monthNum(b.name)),
      classes: tally(adr, classOf),
      noAtc: tally(adr.filter(r => !classOf(r)), r => r.drug || r.drugCode || '（沒有藥名）').map(x => `${x.name}　${x.n} 件`),
      unknown: unknown.map(u => `${u.name}　${u.n} 件`),
      byName: tally(adr.filter(r => !String(r.atc || '').trim() && nameAtc(r)), r => `${r.drug} → ${nameAtc(r)}`).map(x => `${x.name}　${x.n} 件`),
      nsaid: tally(adr.filter(isNsaid), nsaidName),
      nsaidCases: adr.filter(isNsaid).length,
      antibiotics: tally(adr.filter(isAntibiotic), antibioticGroup),
      antibioticCases: adr.filter(isAntibiotic).length,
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
    // Past agendas say 抗生素 for the antibacterials.
    const cls = s.classes.map(c => (c.name === 'Antibacterials' ? Object.assign({}, c, { name: '抗生素' }) : c));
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

  // Naranjo groups from the numeric score (the forms' own label is sometimes
  // wrong). A blank score, or 0 with every item left blank, is 未評估.
  function naranjoBreakdown(forms) {
    const groups = [['確定 (≥9)', s => s >= 9], ['極可能 (5–8)', s => s >= 5 && s <= 8], ['可能 (1–4)', s => s >= 1 && s <= 4], ['懷疑 (<0)', s => s < 0]];
    const scores = forms.map(f => Number((String(f.naranjoScore == null ? '' : f.naranjoScore).match(/-?\d+/) || [])[0]));
    const scored = scores.filter(n => !isNaN(n) && n !== 0);
    const out = groups.map(([name, test]) => ({ name, n: scored.filter(test).length }));
    out.push({ name: '未評估', n: forms.length - scored.length });
    return {
      total: forms.length,
      unscored: forms.length - scored.length,
      groups: out.map(g => Object.assign(g, { pct: forms.length ? pct(g.n, forms.length) : '–' })),
    };
  }

  const api = {
    combine, summarize, classOf, nsaidName, isNsaid, antibioticGroup, isAntibiotic, isAdr, monthLabel, monthsOf,
    SEED, trendText, parseTrend, trendWindow, agendaText, countsTsv, naranjoBreakdown, roc,
  };
  if (inNode) module.exports = api;
  else root.ADRStats = api;
})(typeof window !== 'undefined' ? window : globalThis);
