// Run with: npm test
// 例會統計 from the full HIS export. All data is made up.
const test = require('node:test');
const assert = require('node:assert/strict');
const S = require('../stats.js');

const HEADER = '病歷號\t姓名\t藥碼\tMDPNAME\tATC\t藥理分類\t藥理分類名稱\t嚴重程度\t記錄來源\t是否過敏\t登記日\t症狀\t疫苗接種日期\t疫苗接種院所\t最後異動者員編\t最後異動者\t最後異動時間';
// One HIS row: chart, drug code, drug, ATC, class name, 登記日, symptom, 最後異動時間.
const his = (chart, code, drug, atc, cls, reg, sym, edited) =>
  [chart, 'X', code, drug, atc, '000000', cls, '1_輕微', '醫療人員提供', '0_藥物不良反應', reg, sym, '', '', 'C00001', '王藥師', edited].join('\t');

const AUG = [
  // One case with two drugs (same patient, 得知日期 and 症狀).
  his('000000001A', 'CEL01', 'Celebrex 膠囊 200 mg', 'M01AH01', 'NSAID', '2026/08/03', 'Rash', '2026/08/03 10:00:00'),
  his('000000001A', 'AUG01', 'Augmentin 錠 1 g', 'J01CR02', 'Antibacterials', '2026/08/03', 'Rash', '2026/08/03 10:00:00'),
  // Two brands of diclofenac: one ingredient.
  his('000000002B', 'VOR01', 'Voren 膠囊 50 mg', 'M01AB05', 'NSAID', '2026/08/10', 'Edema', '2026/08/10 09:00:00'),
  his('000000003C', 'CAT02', 'Cataflam 錠 25 mg', 'M01AB05', 'NSAID', '2026/08/20', 'Rash', '2026/08/20 09:00:00'),
  // No class name: ATC level 2 is used; none at all: Unclassified.
  his('000000004D', 'LEV01', 'Cravit 錠 500 mg', 'J01MA12', '', '2026/08/25', 'Tendinitis', '2026/08/25 09:00:00'),
  his('000000005E', 'ZZZ01', 'Herbal 散', '', '', '2026/08/26', 'Rash', '2026/08/26 09:00:00'),
];
const SEP = [
  // 登記日 years old (an old record edited again): counted in the month it was edited.
  his('000000006F', 'DOX01', 'Doxycycline 膠囊 100 mg', 'J01AA02', 'Antibacterials', '2016/09/21', 'Vomiting', '2026/09/17 21:31:20'),
  his('000000007G', 'CLA01', 'Klaricid 錠 500 mg', 'J01FA09', 'Antibacterials', '2026/09/05', 'Rash', '2026/09/05 09:00:00'),
  his('000000008H', 'XYZ01', 'Tygacil 針 50 mg', 'J01AA12', 'Antibacterials', '2026/09/06', 'Nausea', '2026/09/06 09:00:00'),
];

test('cases are grouped like the cards, pastes may overlap, months follow 得知日期', () => {
  // August pasted twice (overlap), September once, with its header.
  const data = S.combine([[HEADER, ...AUG].join('\n'), [HEADER, ...AUG, ...SEP].join('\n')]);
  assert.equal(data.rows.length, AUG.length + SEP.length);   // overlap counted once
  const s = S.summarize(data, '2026/8', '2026/9');
  assert.equal(s.rows, 9);
  assert.equal(s.cases, 8);                                   // the two-drug case is one
  assert.deepEqual(s.byMonth.map(m => [m.name, m.n, m.rows]), [['2026/8', 5, 6], ['2026/9', 3, 3]]);
  // A period of one month.
  assert.equal(S.summarize(data, '2026/9', '2026/9').cases, 3);
});

test('classes count each class once per case; empty classes use ATC, else Unclassified', () => {
  const s = S.summarize(S.combine([[HEADER, ...AUG, ...SEP].join('\n')]), '2026/8', '2026/9');
  const cls = Object.fromEntries(s.classes.map(c => [c.name, c.n]));
  assert.equal(cls.NSAID, 3);
  assert.equal(cls.Antibacterials, 5);   // 4 by class name + Cravit via ATC J01
  assert.equal(cls.Unclassified, 1);
  assert.equal(s.classes[0].name, 'Antibacterials');
  assert.deepEqual(s.unclassified.map(u => u.drug), ['Herbal 散']);
  assert.ok(s.fromAtc[0].includes('Cravit'));
});

test('NSAIDs merge brands of one ingredient; antibiotics fall into ATC groups', () => {
  const s = S.summarize(S.combine([[HEADER, ...AUG, ...SEP].join('\n')]), '2026/8', '2026/9');
  assert.deepEqual(s.nsaid, [{ name: 'Diclofenac', n: 2 }, { name: 'Celecoxib', n: 1 }]);
  assert.equal(s.nsaidCases, 3);
  const ab = Object.fromEntries(s.antibiotics.map(a => [a.name, a.n]));
  assert.deepEqual(ab, { Penicillins: 1, Quinolone: 1, Tetracyclines: 2, Macrolides: 1 });
  assert.equal(s.antibioticCases, 5);
  assert.equal(S.antibioticGroup({ atc: 'J01DD04' }), 'Other beta-lactams');
  assert.equal(S.antibioticGroup({ atc: 'J01XA01' }), 'Others');
  assert.equal(S.nsaidName({ atc: 'M01AX99', drug: 'NEWDRUG 錠' }), 'Newdrug');
});

test('agenda text, counts table, trend list and Naranjo groups', () => {
  const s = S.summarize(S.combine([[HEADER, ...AUG, ...SEP].join('\n')]), '2026/8', '2026/9');
  const text = S.agendaText(s);
  assert.match(text, /^本會期院內通報 ADR 件數共 \*\*8\*\* 件 \(115年8月至115年9月\)/);
  assert.match(text, /以\*\*Antibacterials\*\*最多，共 \*\*5\*\* 件；NSAID 次之，共 \*\*3\*\* 件。/);
  assert.match(text, /NSAID \(共 \*\*3\*\* 件\) 個別件數：以 Diclofenac 共 \*\*2\*\* 件最多 \(67%\)/);
  const tsv = S.countsTsv(s);
  assert.ok(!/000000|王藥師|X\t/.test(tsv), 'no 病歷號 or names');
  // Trend: the seeded agenda months plus new ones, as editable text.
  const t = Object.assign({}, S.SEED, { '2026/8': 5 });
  assert.deepEqual(S.parseTrend(S.trendText(t)), t);
  assert.equal(S.trendWindow(t, '2026/8').at(-1).name, '2026/8');
  assert.equal(S.trendWindow(t, '2026/8')[0].name, '2024/10' in t ? '2024/10' : '2025/1');
  // Naranjo from the score, not the label.
  const n = S.naranjoBreakdown([{ naranjoScore: '9' }, { naranjoScore: '5', naranjo: '可能' }, { naranjoScore: '2' }, { naranjoScore: '' }]);
  assert.deepEqual(n.groups.map(g => g.n), [1, 1, 1, 0]);
  assert.equal(n.unscored, 1);
});
