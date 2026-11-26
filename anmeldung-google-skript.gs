// Anmeldeliste für die Eröffnung von Kart & Fun Heuchelheim.
// Einrichten:
// 1. Neue Google-Tabelle anlegen, erste Zeile: Zeit | Name | E-Mail | Personen | Zeitfenster | Quelle
// 2. Erweiterungen → Apps Script, diesen Code einfügen.
// 3. Bereitstellen → Neue Bereitstellung → Web-App, "Ausführen als: Ich", "Zugriff: Jeder".
// 4. Die Web-App-Adresse in index.html bei KF_CFG.endpoint eintragen.
// LIMIT muss zum Wert "limit" in index.html passen.

const LIMIT = 40;

function sheet() { return SpreadsheetApp.getActiveSpreadsheet().getSheets()[0]; }

function counts() {
  const rows = sheet().getDataRange().getValues().slice(1), c = {};
  rows.forEach(r => { if (r[4]) c[r[4]] = (c[r[4]] || 0) + (Number(r[3]) || 0); });
  return c;
}

function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function doGet() { return json(counts()); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents), people = Math.min(8, Math.max(1, Number(d.people) || 1)), c = counts();
    if (!d.name || !d.email || !d.slot) return json({ ok: false });
    if ((c[d.slot] || 0) + people > LIMIT) return json({ ok: false, full: true, counts: c });
    sheet().appendRow([new Date(), String(d.name).slice(0, 80), String(d.email).slice(0, 120), people, String(d.slot).slice(0, 30), String(d.source || '').slice(0, 40)]);
    return json({ ok: true });
  } finally { lock.releaseLock(); }
}
