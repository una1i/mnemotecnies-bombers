/**
 * Mnemotècnies oposició bombers: connexió entre la web i aquest full.
 * La web llegeix (GET) i desa (POST) totes les pestanyes del full.
 *
 * Instal·lació:
 * 1. Al full: Extensions → Apps Script.
 * 2. Esborra el que hi hagi a Codi.gs i enganxa-hi aquest codi. Desa.
 * 3. Implementa → Implementació nova → tipus «Aplicació web».
 *    - Executa com a: Jo
 *    - Qui hi té accés: Qualsevol
 * 4. Autoritza l'accés i copia l'URL que acaba en /exec.
 */

const TABS = ['Temes', 'Blocs', 'Targetes', 'Paraules clau', 'Unitats', 'Fitxes', 'Textos', 'Imatges'];

function doGet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const out = {};
  TABS.forEach(function (n) {
    const sh = ss.getSheetByName(n);
    out[n] = sh && sh.getLastRow() > 0 ? sh.getDataRange().getDisplayValues() : [];
  });
  return json_(out);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const data = JSON.parse(e.postData.contents);
    // Protecció: no desar mai un full buit per error.
    if (!data.Temes || data.Temes.length < 2 || !data.Targetes) {
      return json_({ ok: false, error: 'Dades incompletes: no s\'ha desat res.' });
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    copiaSeguretat_(ss);
    TABS.forEach(function (n) {
      if (!data[n]) return;
      const rows = data[n];
      const sh = ss.getSheetByName(n) || ss.insertSheet(n);
      sh.clearContents();
      if (!rows.length) return;
      const w = Math.max.apply(null, rows.map(function (r) { return r.length; }));
      const vals = rows.map(function (r) {
        const a = r.map(function (v) { return v == null ? '' : String(v); });
        while (a.length < w) a.push('');
        return a;
      });
      const rg = sh.getRange(1, 1, vals.length, w);
      rg.setNumberFormat('@'); // tot com a text: «05» no es converteix en 5
      rg.setValues(vals);
      sh.getRange(1, 1, 1, w).setFontWeight('bold');
      sh.setFrozenRows(1);
    });
    return json_({ ok: true, desat: new Date().toISOString() });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// Guarda una còpia de les targetes i paraules clau abans de cada desada (només l'última).
function copiaSeguretat_(ss) {
  ['Targetes', 'Paraules clau'].forEach(function (n) {
    const sh = ss.getSheetByName(n);
    if (!sh || sh.getLastRow() < 2) return;
    const nom = 'Còpia ' + n;
    const old = ss.getSheetByName(nom);
    if (old) ss.deleteSheet(old);
    const c = sh.copyTo(ss).setName(nom);
    c.hideSheet();
  });
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
