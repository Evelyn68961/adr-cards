// Run with: npm test
// 例會統計 from the HIS list 藥物過敏明細 (17 columns). All data is made up.
const test = require('node:test');
const assert = require('node:assert/strict');
const S = require('../stats.js');

const HEADER = '病歷號\t姓名\t藥碼\tMDPNAME\tATC\t藥理分類\t藥理分類名稱\t嚴重程度\t記錄來源\t是否過敏\t登記日\t症狀\t疫苗接種日期\t疫苗接種院所\t最後異動者員編\t最後異動者\t最後異動時間';
// One HIS row: chart, drug code, drug, ATC, 是否過敏, 登記日, symptom, 最後異動時間.
const his = (chart, code, drug, atc, kind, reg, sym, edited) =>
  [chart, 'X', code, drug, atc, '000000', 'cls', '1_輕微', '醫療人員提供', kind, reg, sym, '', '', 'C00001', '王藥師', edited].join('\t');
const ADR = '0_藥物不良反應';
const ALLERGY = '1_藥物過敏';

const ROWS = [
  // August: a two-drug reaction is two 件 (one per HIS row), as on past agendas.
  his('000000001A', 'CEL01', 'Celebrex 膠囊 200 mg', 'M01AH01', ADR, '', 'Rash', '2026/08/03 10:00:00'),
  his('000000001A', 'AUG01', 'Augmentin 錠 1 g', 'J01CR02', ADR, '', 'Rash', '2026/08/03 10:00:00'),
  his('000000002B', 'VOR01', 'Voren 膠囊 50 mg', 'M01AB05', ADR, '', 'Edema', '2026/08/10 09:00:00'),
  his('000000003C', 'CAT02', 'Cataflam 錠 25 mg', 'M01AB05', ADR, '', 'Rash', '2026/08/20 09:00:00'),
  his('000000005E', '自行輸入', 'Herbal 散', '', ADR, '', 'Rash', '2026/08/26 09:00:00'),
  // Allergy history: not counted.
  his('000000009J', '自行輸入', 'Penicillin', '', ALLERGY, '', 'Rash', '2026/08/27 09:00:00'),
  // September: the month is 最後異動時間 even when 登記日 is older.
  his('000000006F', 'DOX01', 'Doxycycline 膠囊 100 mg', 'J01AA02', ADR, '2026/08/21', 'Vomiting', '2026/09/17 21:31:20'),
  his('000000007G', 'CLA01', 'Klaricid 錠 500 mg', 'J01FA09', ADR, '', 'Rash', '2026/09/05 09:00:00'),
  his('000000008H', 'TYG01', 'Tygacil 針 50 mg', 'J01AA12', ADR, '', 'Nausea', '2026/09/06 09:00:00'),
  his('000000004D', 'LEV01', 'Cravit 錠 500 mg', 'J01MA12', ADR, '', 'Tendinitis', '2026/09/25 09:00:00'),
  his('000000004K', 'PLA01', 'Plavix 錠 75 mg', 'B01AC04', ADR, '', 'Bruise', '2026/09/26 09:00:00'),
];
const text = rows => [HEADER, ...rows].join('\n');

test('rows of adverse reactions are counted by 最後異動時間; allergies and repeat files are not', () => {
  // The same list saved twice (.xlsx and .txt) plus a second file overlapping it.
  const data = S.combine([text(ROWS), text(ROWS), text(ROWS.slice(6))]);
  assert.equal(data.rows.length, ROWS.length);
  const s = S.summarize(data, '2026/8', '2026/9');
  assert.equal(s.cases, 10);
  assert.equal(s.allergies, 1);
  assert.deepEqual(s.byMonth.map(m => [m.name, m.n]), [['2026/8', 5], ['2026/9', 5]]);
  assert.equal(S.summarize(data, '2026/9', '2026/9').cases, 5);
  assert.deepEqual(S.monthsOf(data.rows), ['2026/8', '2026/9']);
  // A row a file really lists twice stays twice.
  assert.equal(S.combine([text([ROWS[2], ROWS[2]])]).rows.length, 2);
});

test('classes are ATC level 2 (M01 = NSAID); a row without ATC is only in the total', () => {
  const s = S.summarize(S.combine([text(ROWS)]), '2026/8', '2026/9');
  const cls = Object.fromEntries(s.classes.map(c => [c.name, c.n]));
  assert.deepEqual(cls, { Antibacterials: 5, NSAID: 3, 'Antithrombotic agents': 1 });
  assert.deepEqual(s.noAtc, ['Herbal 散　1 件']);
  // No ATC from HIS but a known drug name: the ATC comes from the name.
  const t = S.summarize(S.combine([text([his('000000010K', '自行輸入', 'LinDACIN 膠囊 150 mg', '', ADR, '', 'Rash', '2026/08/05 09:00:00')])]), '2026/8', '2026/8');
  assert.deepEqual(t.antibiotics, [{ name: 'Macrolides', n: 1 }]);
  assert.deepEqual(t.byName, ['LinDACIN 膠囊 150 mg → J01FF01　1 件']);
});

test('NSAIDs merge brands of one ingredient; antibiotics fall into ATC groups', () => {
  const s = S.summarize(S.combine([text(ROWS)]), '2026/8', '2026/9');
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
  const s = S.summarize(S.combine([text(ROWS)]), '2026/8', '2026/9');
  const t1 = S.agendaText(s);
  assert.match(t1, /^本會期院內通報 ADR 件數共 \*\*10\*\* 件 \(115年8月至115年9月\)/);
  assert.match(t1, /以\*\*抗生素\*\*最多，共 \*\*5\*\* 件；NSAID 次之，共 \*\*3\*\* 件。/);
  assert.match(t1, /NSAID \(共 \*\*3\*\* 件\) 個別件數：以 Diclofenac 共 \*\*2\*\* 件最多 \(67%\)/);
  const tsv = S.countsTsv(s);
  assert.ok(!/000000|王藥師|X\t/.test(tsv), 'no 病歷號 or names');
  const t = Object.assign({}, S.SEED, { '2026/8': 5 });
  assert.deepEqual(S.parseTrend(S.trendText(t)), t);
  assert.equal(S.trendWindow(t, '2026/8').at(-1).name, '2026/8');
  // Naranjo from the score; blank or 0 is 未評估.
  const n = S.naranjoBreakdown([{ naranjoScore: '9' }, { naranjoScore: '5', naranjo: '可能' }, { naranjoScore: '2' }, { naranjoScore: '' }, { naranjoScore: '0' }]);
  assert.deepEqual(n.groups.map(g => [g.name.split(' ')[0], g.n]), [['確定', 1], ['極可能', 1], ['可能', 1], ['懷疑', 0], ['未評估', 2]]);
});
