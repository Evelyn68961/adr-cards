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
    return fixes;
  }

  // Sets the right 識別碼 for a case (back to the form's own number removes
  // the correction) and saves.
  async function set(folder, c, id) {
    const key = root.ADRForms.fixKey(c);
    const next = Object.assign({}, fixes);
    if (id === (c.origId || c.id)) delete next[key];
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
