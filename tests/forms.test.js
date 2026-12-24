// Run with: npm test
// Report-form export -> TFDA fields. All data is made up.
const test = require('node:test');
const assert = require('node:assert/strict');
const F = require('../forms.js');

const HEADER_A = ['臨床訓練計畫', '學員', '不良反應發生之最初日期\r', '通報者獲知日期\r', '國內案件\r',
  '原始藥物不良反應獲知來源\r', '識別代碼 (請先詢問再填答)\r', '原通報單位識別代碼 (病歷號)\r', '性別\r',
  '出生日期或年齡\r', '身高\r', '體重\r', '不良反應症狀\r\r(以中/英醫學詞彙填寫)\r', '不良反應嚴重性【ADR通報中心要求】\r',
  '案件描述\r', '不良反應後續結果\r', '相關檢查及檢驗數據\r', '檢查描述\r', '可疑藥品\r', '併用產品\r'];
// A later form version with columns in another order.
const HEADER_B = ['臨床訓練計畫', '學員', '識別代碼 (請先詢問再填答)\r', '原通報單位識別代碼 (病歷號)\r',
  '通報者獲知日期\r', '不良反應症狀\r', '不良反應嚴重性【ADR通報中心要求】\r', '不良反應後續結果\r', '案件描述\r'];

const DRUG = '[藥品一]\n1. 英文商品名：Fakedrug 5 mg\n2. 中文商品名：假藥錠\n5. 起始日期：2026-9-7\n7. 用藥原因：上腹痛\n延續的說明';

const rowA = ['計畫', '甲', '2026-09-24', '2026-10-05', '是', '民眾', '1151001', '000000001a\t', '男',
  '已知首次發生不良反應年齡 70歲', '160', '0', 'Rash, Pruritus、Fever', '其他嚴重不良反應 (例如: 不需要住院處理的癲癇發作)',
  '病人為七十歲男性，服藥後第三天出現全身紅疹與搔癢。', '未知 (病人未回診)', '1. 2026/9/24。AST 895 U/L', '無', DRUG, '無'];

test('reads every header version and maps columns by name', () => {
  const rows = [HEADER_A, rowA, HEADER_B,
    ['計畫', '乙', '1151002', '000000002B', '2026-10-09', 'EPS', '非嚴重', '已恢復/已解決', '短'],
    ['計畫', '乙', '0', '', '', '', '', '', '']];
  const cases = F.readCases(rows);
  assert.equal(cases.length, 2);
  assert.equal(cases[0].chartNo, '000000001A');
  assert.equal(cases[1].id, '1151002');
  assert.equal(cases[1].symptoms, 'EPS');
});

test('keeps the most complete copy of a duplicated case', () => {
  const full = F.readCases([HEADER_A, rowA])[0];
  const draft = Object.assign({}, full, { suspect: '', filled: 5 });
  const merged = F.mergeCases([[draft], [full]]);
  assert.equal(merged.length, 1);
  assert.equal(merged[0].suspect, DRUG);
});

test('maps choices onto the TFDA options', () => {
  assert.equal(F.pickSource('民眾'), '民眾或其他非醫療人員');
  assert.equal(F.pickSource('藥師'), '藥師');
  assert.equal(F.pickSeriousness('其他嚴重不良反應 (例如: 不需要住院處理的癲癇發作)'), 'Other Medically Important Condition');
  assert.equal(F.pickSeriousness('導致病人住院或延長病人住院時間'), 'Caused/Prolonged Hospitalisation');
  assert.equal(F.pickSeriousness('非嚴重'), 'Non-serious reaction');
  assert.equal(F.pickOutcome('未知 (病人未回診、或已出院無法追蹤)'), '未知');
  assert.equal(F.pickOutcome('已恢復/解決但有後遺症'), '已恢復/解決但有後遺症');
  assert.equal(F.pickOutcome('恢復中/解決中'), '恢復中/解決中');
  assert.deepEqual(F.splitAge('已知出生日期 2018-7-13'), { kind: '已知出生日期', value: '2018-07-13' });
  assert.deepEqual(F.splitAge('僅知大約年齡 50'), { kind: '大約年齡', value: '50' });
});

test('splits symptoms and drug blocks', () => {
  assert.deepEqual(F.splitSymptoms('Rash, Pruritus、Fever'), ['Rash', 'Pruritus', 'Fever']);
  assert.deepEqual(F.splitSymptoms('無'), []);
  const [drug] = F.parseDrugs(DRUG);
  assert.equal(drug.title, '藥品一');
  assert.deepEqual(drug.items.map(i => i.label), ['英文商品名', '中文商品名', '起始日期', '用藥原因']);
  assert.equal(drug.items[2].value, '2026-09-07');
  assert.equal(drug.items[3].value, '上腹痛\n延續的說明');
  assert.deepEqual(F.parseDrugs('無'), []);
});

test('maps a drug block onto the TFDA drug dialog', () => {
  const [drug] = F.parseDrugs('[藥品一]\n1. 英文商品名：CEFIN FOR I.V. INJECTION "X"\n2. 中文商品名：假針\n3. 給藥頻率：STAT\n' +
    '4. 給藥劑量，包含單位：1.2g\n5. 起始日期：2026-10-12\n6. 結束日期：2026-10-16\n9. 批號：未知\n' +
    '11. 處置情形：未改變劑量\n12. 再投藥是否出現同樣反應：沒有再投予、未知');
  const f = Object.fromEntries(F.tfdaDrug(drug).fields.map(x => [x.label, x]));
  assert.equal(f['快速搜尋'].text, 'CEFIN');
  assert.equal(f['劑量'].text, '1.2');
  assert.equal(f['劑量單位'].text, 'g');
  assert.equal(f['藥品使用時間'].text, '5');
  assert.equal(f['批號'].text, '');
  assert.equal(f['處置情形'].pick, '未改變劑量');
  assert.equal(f['再投藥是否出現同樣反應'].pick, '沒有再投予');
});

test('finds the licence number from the product names', () => {
  const L = require('../licenses.js');
  const index = L.buildIndex([
    ['衛署藥製字第000001號', '假舒胃膜衣錠5毫克', 'FAKEPRIDE F.C. TABLETS 5MG', 'X', '膜衣錠', '甲公司'],
    ['衛署藥製字第000002號', '"乙"順胃膜衣錠5毫克', 'Otherpride F.C. Tablet 5mg', 'X', '膜衣錠', '乙公司'],
    ['衛署藥製字第000003號', '假舒胃注射液', 'FAKEPRIDE INJECTION', 'X', '注射劑', '甲公司'],
  ]);
  const hits = L.findLicenses(index, { en: 'Fakepride 5 mg', zh: '假舒胃膜衣錠' });
  assert.equal(hits[0].license, '衛署藥製字第000001號');
  const [drug] = F.parseDrugs('[藥品一]\n1. 英文商品名：Fakepride 5 mg\n2. 中文商品名：假舒胃膜衣錠');
  const search = F.tfdaDrug(drug, q => L.findLicenses(index, q)).fields[0];
  assert.equal(search.text, '衛署藥製字第000001號');
  assert.ok(search.candidates.length >= 1);
});

test('reads hospital drug pages and maps 健保碼 to the licence', () => {
  const H = require('../hospital.js');
  const L = require('../licenses.js');
  const search = '<div class="Subjectlist lookresult"><a href="/Key_Search/P4?query=FAK01"><div class="Subject">' +
    '<div class="ImgLabelP3Frame"><div class="ImgLabelP3"><div class="label"><span>藥品學名</span></div>Fakepride 5 mg <i class="fas fa-pills"></i></div>' +
    '<div class="ImgLabelP3"><div class="label"><span>英文商品名</span></div>Fake 錠劑 5 mg</div>' +
    '<div class="ImgLabelP3"><div class="label"><span>中文商品名</span></div>假舒胃膜衣錠</div></div></div></a></div>';
  assert.deepEqual(H.parseSearch(search), [{ code: 'FAK01', generic: 'Fakepride 5 mg', en: 'Fake 錠劑 5 mg', zh: '假舒胃膜衣錠' }]);
  const page = '<div class="MedLabelText">藥碼</div></div><div class="MedInput"><div class="MedInputText">FAK01</div>' +
    '<div class="MedLabelText">健保碼</div></div><div class="MedInput"><div class="MedInputText">AC000011G0</div>';
  assert.equal(H.parseDetail(page).nhi, 'AC000011G0');
  assert.equal(H.parseDetail('<p>nothing</p>'), null);
  const index = L.buildIndex([['衛部藥製字第000001號', '假舒胃膜衣錠5毫克', 'FAKE', 'X', '錠', '甲'],
    ['衛署藥輸字第000001號', '別的藥', 'OTHER', 'X', '錠', '乙']]);
  assert.equal(L.licenseFromNhiCode(index, 'AC000011G0').license, '衛部藥製字第000001號');
  assert.equal(L.licenseFromNhiCode(index, 'BC00001100').license, '衛署藥輸字第000001號');
  assert.equal(L.licenseFromNhiCode(index, 'AC000021G0').guessed, true);
  assert.equal(L.licenseFromNhiCode(index, 'X'), null);
});

test('builds TFDA sections and points lab results at the attachment', () => {
  const c = F.readCases([HEADER_A, rowA])[0];
  const { sections, warnings } = F.tfdaSections(c);
  assert.deepEqual(sections.map(s => s.tab), ['General Information', 'Patient Information',
    'Reaction Information(1)', 'Reaction Information(2)', 'Drug Information', 'Upload Attachment']);
  const byLabel = Object.fromEntries(sections.flatMap(s => s.fields).map(f => [f.label, f]));
  assert.equal(byLabel['獲知藥品不良反應日期'].text, '2026-10-05');
  assert.equal(byLabel['體重(公斤)'].text, '');
  assert.match(byLabel['檢驗說明'].text, /ADR_1151001_檢驗資料\.pdf/);
  assert.ok(warnings.includes('身高或體重未填'));
  assert.ok(F.hasLabs(c));
  assert.equal(F.attachmentContent(c).blocks[0].text, '1. 2026/9/24。AST 895 U/L');
});

test('處置 is appended to 不良反應描述, since TFDA has no field for it', () => {
  const description = c => Object.fromEntries(F.tfdaSections(c).sections.flatMap(s => s.fields).map(f => [f.label, f]))['不良反應描述'].text;
  const base = F.readCases([HEADER_A, rowA])[0];
  const withTreatment = Object.assign({}, base, { treatment: '停用假藥，給予 Diphenhydramine。' });
  assert.equal(description(withTreatment), '病人為七十歲男性，服藥後第三天出現全身紅疹與搔癢。\n處置：停用假藥，給予 Diphenhydramine。');
  assert.equal(description(Object.assign({}, base, { treatment: '無' })), base.description);
  // Already in the description: not added twice.
  const inside = Object.assign({}, withTreatment, { description: base.description + '停用假藥， 給予 Diphenhydramine。' });
  assert.equal(description(inside), inside.description);
  assert.ok(!F.tfdaSections(withTreatment).sections.flatMap(s => s.fields).some(f => f.label.startsWith('處置')));
});

test('a header row is found by its columns, and empty results are explained', () => {
  // A copy (e.g. from Google Sheets) that starts with 時間戳記 instead of 臨床訓練計畫.
  const head = ['時間戳記', '學員', '識別代碼 (請先詢問再填答)\r', '原通報單位識別代碼 (病歷號)\r', '不良反應症狀\r', '案件描述\r'];
  const stats = {};
  const cases = F.readCases([head, ['x', '甲', '１１５１１０３ ', '000000001A', 'Rash', '描述'], ['x', '乙', '', '000000002B', 'EPS', '短']], stats);
  assert.deepEqual(cases.map(c => c.id), ['1151103']);
  assert.deepEqual(stats, { headers: 1, rows: 2, noId: 1 });
  const none = {};
  assert.equal(F.readCases([['病歷號', '姓名'], ['000000001A', 'X']], none).length, 0);
  assert.equal(none.headers, 0);
});

test('every case gets the attachment; a long 檢查描述 goes into it', () => {
  const base = F.readCases([HEADER_A, rowA])[0];
  const field = (c, label) => F.tfdaSections(c).sections.flatMap(s => s.fields).find(f => f.label === label);
  // Lab details only in a 檢查描述 too long for TFDA's 檢驗說明 (250).
  const longNote = Object.assign({}, base, { labs: '', labNote: 'CBC：' + '正常範圍內。'.repeat(50) });
  assert.equal(field(longNote, '檢驗說明').text, `檢查描述詳見附件 ADR_1151001_檢驗資料.pdf。`);
  assert.ok(!F.tfdaSections(longNote).warnings.some(w => /檢驗說明/.test(w)));
  assert.ok(F.hasLabs(longNote));
  // Nothing at all: still an attachment, which says 無.
  const none = Object.assign({}, base, { labs: '無', labNote: '無' });
  assert.equal(F.hasLabs(none), false);
  assert.equal(field(none, '附件').attachment, true);
  assert.deepEqual(F.attachmentContent(none).blocks.map(b => b.text), ['無', '無']);
  // A short 檢查描述 still goes straight into 檢驗說明.
  const short = Object.assign({}, base, { labs: '無', labNote: '胸部X光正常' });
  assert.equal(field(short, '檢驗說明').text, '胸部X光正常');
});

test('a 識別碼 typed wrong on a form can be corrected; merging keeps it', () => {
  const head = ['時間戳記', '學員', '識別代碼 (請先詢問再填答)\r', '原通報單位識別代碼 (病歷號)\r', '不良反應症狀\r', '案件描述\r'];
  // Two different patients both typed as 1151201.
  const cases = () => F.readCases([head, ['x', '甲', '1151201', '000000001A', 'Rash', '描述'], ['x', '乙', '1151201', '000000002B', 'EPS', '描述']]);
  F.setIdFixes({ '1151201|000000002B': '1151204' });
  let merged = F.mergeCases([cases()]);
  assert.deepEqual(merged.map(c => [c.id, c.origId]), [['1151201', '1151201'], ['1151204', '1151201']]);
  // Merging again (the same objects) gives the same numbers; the key is the form's own number.
  merged = F.mergeCases([merged]);
  assert.deepEqual(merged.map(c => c.id), ['1151201', '1151204']);
  assert.equal(F.fixKey(merged[1]), '1151201|000000002B');
  F.setIdFixes({});
  assert.deepEqual(F.mergeCases([merged]).map(c => c.id), ['1151201', '1151201']);
});

test('a form whose 識別碼 is not the card\'s takes the card\'s number for that 病歷號', () => {
  const head = ['時間戳記', '學員', '識別代碼 (請先詢問再填答)\r', '原通報單位識別代碼 (病歷號)\r', '通報者獲知日期\r', '不良反應症狀\r'];
  const forms = () => F.readCases([head,
    ['x', '甲', '1151201', '000000001A', '2026/12/1', 'Nausea'],
    ['x', '乙', '1151201', '000000002B', '2026/12/3', 'Rash'],      // typed 01, card says 04
    ['x', '丙', '1151202', '000000003C', '2026/12/2', 'EPS'],       // matches its card
    ['x', '丁', '1151205', '000000004D', '2026/12/9', 'Itch'],      // two cards: same 得知日期 decides
    ['x', '戊', '1151299', '000000009Z', '2026/12/9', 'Cough']]);  // no card: kept
  F.setIdFixes({});
  F.setBook([
    { id: '1151201', chartNo: '000000001A', day: '2026-12-01' }, { id: '1151204', chartNo: '000000002B', day: '2026-12-03' },
    { id: '1151202', chartNo: '000000003C', day: '2026-12-02' },
    { id: '1151206', chartNo: '000000004D', day: '2026-12-09' }, { id: '1151208', chartNo: '000000004D', day: '2026-12-15' }]);
  const got = F.mergeCases([forms()]).map(c => [c.origId, c.id, c.idFrom]);
  assert.deepEqual(got, [
    ['1151201', '1151201', ''], ['1151202', '1151202', ''], ['1151201', '1151204', 'cards'],
    ['1151205', '1151206', 'cards'], ['1151299', '1151299', '']]);
  // A correction by hand wins over the cards.
  F.setIdFixes({ '1151201|000000002B': '1151207' });
  assert.ok(F.mergeCases([forms()]).some(c => c.id === '1151207'));
  F.setIdFixes({});
  F.setBook([]);
});

test('the page says why a form\'s 識別碼 does not match the cards', () => {
  F.setBook([]);
  assert.match(F.cardProblem({ id: '1151201', chartNo: '000000002B' }), /讀不到/);
  F.setBook([{ id: '1151201', chartNo: '000000001A', day: '' }, { id: '1151203', chartNo: '000000003C', day: '' }]);
  assert.equal(F.cardProblem({ id: '1151201', chartNo: '000000001A' }), '');
  assert.equal(F.cardProblem({ id: '1141001', chartNo: '000000009Z' }), '');   // month without cards
  const why = F.cardProblem({ id: '1151201', chartNo: '000000002B' });
  assert.match(why, /沒有病歷號 000000002B/);
  assert.match(why, /1151201 是另一位病人（病歷號 …001A）/);
  assert.match(F.cardProblem({ id: '1151201', chartNo: '000000003C' }), /這位病人是 1151203/);
  F.setBook([]);
});

test('a warning when the form\'s 可疑藥品 do not include the card\'s drug', () => {
  const form = (suspect, extra = {}) => Object.assign({ suspect, concomitant: '無', interacting: '', description: '', other: '' }, extra);
  const taita = '[藥品一]\n1. 英文商品名：TAITA NO.2 INJECTION "OTSUKA"\n2. 許可證字號：衛署藥製字第012345號';
  const cefin = '[藥品一]\n1. 英文商品名：Cefin Injection 2 g\n2. 成分：Ceftriaxone';
  // 1151205: the card has CEF10 Cefin; the form lists only Taita, Cefin is only in the narrative.
  const msg = F.cardDrugCheck(form(taita, { description: '使用 Cefin 後出現皮疹' }), ['CEF10'], ['Cefin 針 2 g/Vial']);
  assert.equal(msg, '可疑藥品與通報卡藥碼（CEF10 Cefin 針）不符；通報卡的藥品只出現在案件描述，請確認表單。');
  // One of several suspects matching is enough; the code alone also matches.
  assert.equal(F.cardDrugCheck(form(taita + '\n' + cefin.replace('藥品一', '藥品二')), ['CEF10'], ['Cefin 針 2 g/Vial']), '');
  assert.equal(F.cardDrugCheck(form('[藥品一]\n1. 院內藥碼：CEF10'), ['CEF10'], ['']), '');
  // No suspect at all, no card: said or silent.
  assert.match(F.cardDrugCheck(form(''), ['CEF10'], ['Cefin 針 2 g/Vial']), /表單沒有填可疑藥品/);
  assert.equal(F.cardDrugCheck(form(taita), [], []), '');
});

test('another brand of the card\'s ingredient is not a mismatch', () => {
  const c = { suspect: '[藥品一]\n1. 英文商品名：ACETAL 500 mg\n[藥品二]\n1. 英文商品名：SOLACON', concomitant: '', interacting: '', description: '', other: '' };
  // 1151201: card PAR07 Paraflex (chlorzoxazone); the TFDA licence of Solacon names chlorzoxazone.
  assert.equal(F.cardDrugCheck(c, ['PAR07'], ['Paraflex'], { card: ['CHLORZOXAZONE'], suspects: [['ACETAMINOPHEN'], ['CHLORZOXAZONE 200 MG']] }), '');
  // 1151208: Buporin SR vs Wellbutrin XL, both bupropion hydrochloride.
  const w = { suspect: '[藥品一]\n1. 英文商品名：Buporin SR\n2. 成分：Bupropion HCl', concomitant: '', interacting: '', description: '', other: '' };
  assert.equal(F.cardDrugCheck(w, ['WEL02'], ['Wellbutrin XL'], { card: ['Bupropion Hydrochloride'] }), '');
  // A salt word alone is not the same ingredient.
  assert.notEqual(F.cardDrugCheck(w, ['X1'], ['Other'], { card: ['Metformin hydrochloride'] }), '');
});
