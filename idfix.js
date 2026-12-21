// 識別碼 corrected by hand (a form typed with the wrong number), kept in
// ADR識別碼修正.json in the ADR folder so every page uses the same numbers:
// { "fixes": { "<識別碼 on the form>|<病歷號>": "<right 識別碼>" } }.
// Without the desktop helper they are kept in this browser only.
(function (root) {
  'use strict';

  const FILE = 'ADR識別碼修正.json';
  const KEY = 'adr-id-fixes';
  let fixes = {};

  // Reads the corrections and hands them to ADRForms (used by mergeCases).
  async function load(folder) {
    let found = null;
    if (folder) {
      try {
        const file = await (await folder.getFileHandle(FILE)).getFile();
        found = JSON.parse(await file.text()).fixes;
      } catch (e) { /* none yet */ }
    }
    if (!found) {
      try { found = JSON.parse(localStorage.getItem(KEY) || 'null'); } catch (e) { /* blocked */ }
    }
    fixes = found && typeof found === 'object' ? found : {};
    root.ADRForms.setIdFixes(fixes);
    root.ADRForms.setBook(folder ? await readBook(folder) : []);
    return fixes;
  }

  // 識別碼, 病歷號 and 得知日期 of every case in ADR通報.xlsx (the cards), which
  // a form typed with the wrong 識別碼 is matched to.
  async function readBook(folder) {
    try {
      const file = await root.ADRLocal.workbookFile(await folder.getFileHandle('ADR通報.xlsx'));
      const wb = root.XLSX.read(new Uint8Array(await file.arrayBuffer()), { type: 'array', cellDates: true });
      const two = n => String(n).padStart(2, '0');
      const out = [];
      wb.SheetNames.filter(n => /^\d{6}$/.test(n)).forEach(n => {
        if (root.ADRWorkbook) root.ADRWorkbook.fitRange(root.XLSX, wb.Sheets[n]);
        root.XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: '' }).forEach(r => {
          const d = r[8] instanceof Date ? r[8] : root.ADRParse && root.ADRParse.parseDate(String(r[8] || ''));
          const day = d ? `${d.getFullYear()}-${two(d.getMonth() + 1)}-${two(d.getDate())}` : '';
          out.push({ id: String(r[0]).trim(), chartNo: String(r[1]).trim(), day });
        });
      });
      return out;
    } catch (e) {
      return [];   // no workbook: forms keep their own numbers
    }
  }

  // Sets the right 識別碼 for a case (back to the form's own number removes
  // the correction) and saves.
  async function set(folder, c, id) {
    const key = root.ADRForms.fixKey(c);
    const next = Object.assign({}, fixes);
    // Back to the form's own number: no correction needed, unless the cards
    // would change it (then the hand choice is kept).
    if (id === (c.origId || c.id) && c.idFrom !== 'cards') delete next[key];
    else next[key] = id;
    try { localStorage.setItem(KEY, JSON.stringify(next)); } catch (e) { /* blocked */ }
    if (folder) {
      await root.ADRLocal.serial(async () => {
        const w = await (await folder.getFileHandle(FILE, { create: true })).createWritable();
        await w.write(JSON.stringify({ fixes: next, saved: new Date().toISOString() }, null, 1));
        await w.close();
      });
    }
    fixes = next;
    root.ADRForms.setIdFixes(fixes);
  }

  root.ADRIdFix = { load, set };
})(window);
