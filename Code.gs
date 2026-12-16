/**
 * Getränke-Bestellbuch – Datenquelle für die App auf dem iPhone
 * SV Blau Weiß Etteln 1923 e.V.
 *
 * Was dieses Skript macht:
 *  - liest jede Stunde deine Octopus-Bestellmails aus Gmail (nur lesen)
 *  - speichert die Bestellungen in einer Google-Tabelle „Getränke-Bestellbuch“
 *  - liefert die Bestellungen an deine App (nur mit deinem geheimen Schlüssel)
 *  - speichert Artikel, Preise (mit „gültig ab“) und zusammengeführte Artikel im Blatt „Artikel“,
 *    damit sie auf jedem Handy gleich sind (Pfand wird nicht berücksichtigt)
 *  - Bestellungen können einer Veranstaltung (z. B. Turnier) mit Beleg-Nr. zugeordnet werden;
 *    Positionen dürfen einen Rechnungspreis „p“ (brutto) tragen, der den Listenpreis ersetzt
 *  - Lieferschein-Fotos: legt sie in Google Drive ab (Ordner „Getränke-Bestellbuch/Lieferscheine/Jahr“),
 *    liest Artikel-Nr. und Mengen per Texterkennung und speichert die tatsächlich gelieferten Mengen
 *
 * Einrichtung: siehe ANLEITUNG. Kurz: als Web-App bereitstellen, dann „einrichten“ ausführen.
 */

var SUCHE = '(from:octopusorder.com OR "Octopus Bestellung" OR "Einzelheiten der Bestellung") newer_than:400d';

/* ---------- Einmal ausführen ---------- */
function einrichten() {
  var p = PropertiesService.getScriptProperties();
  if (!p.getProperty('KEY')) p.setProperty('KEY', Utilities.getUuid().replace(/-/g, ''));
  tabelle_();
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'mailsAbrufen') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('mailsAbrufen').timeBased().everyHours(1).create();
  var neu = mailsAbrufen();
  var url = ScriptApp.getService().getUrl();
  Logger.log('Fertig. ' + neu + ' Bestellung(en) übernommen.');
  if (url) {
    Logger.log('Diesen Link kopierst du in die App:');
    Logger.log(url + '?k=' + p.getProperty('KEY'));
  } else {
    Logger.log('Noch keine Web-App bereitgestellt: erst „Bereitstellen → Neue Bereitstellung → Web-App“, dann „einrichten“ noch einmal ausführen.');
  }
}

/* ---------- Läuft jede Stunde ---------- */
function mailsAbrufen() {
  var sh = tabelle_(), vorhanden = {}, gmailIds = {};
  var werte = sh.getDataRange().getValues();
  for (var r = 1; r < werte.length; r++) { vorhanden[werte[r][0]] = true; if (werte[r][4]) gmailIds[werte[r][4]] = true; }
  var neu = 0;
  GmailApp.search(SUCHE, 0, 200).forEach(function (thread) {
    thread.getMessages().forEach(function (msg) {
      var mid = msg.getId();
      if (gmailIds[mid]) return;
      var o = parseMail_(msg.getPlainBody() || '', msg.getDate());
      if (!o.items.length) return;
      o.id = docId_(o, mid);
      if (vorhanden[o.id]) return;
      sh.appendRow([o.id, o.date, o.orderNo, JSON.stringify(o.items), mid, 'E-Mail', new Date().toISOString()]);
      vorhanden[o.id] = true; gmailIds[mid] = true; neu++;
    });
  });
  return neu;
}

/* ---------- Schnittstelle für die App ---------- */
function doGet(e) {
  if (!erlaubt_(e.parameter.k)) return json_({ ok: false, error: 'Falscher Schlüssel' });
  if (e.parameter.a === 'sync') mailsAbrufen();
  return json_({ ok: true, orders: alle_(), meta: metaLesen_() });
}

function doPost(e) {
  var b = {};
  try { b = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'Ungültige Anfrage' }); }
  if (!erlaubt_(b.k)) return json_({ ok: false, error: 'Falscher Schlüssel' });
  if (b.a === 'meta' && Array.isArray(b.ops)) return metaAendern_(b.ops);
  if (b.a === 'lsUpload' && b.id && b.data) return lieferscheinHochladen_(b);
  var sh = tabelle_(), werte = sh.getDataRange().getValues();
  if (b.a === 'save' && b.order && b.order.items && b.order.items.length) {
    var o = b.order, id = String(o.id || docId_(o, 'man-' + Date.now()));
    for (var r = 1; r < werte.length; r++) if (werte[r][0] === id) return json_({ ok: true, exists: true, orders: alle_() });
    kopf_(sh);
    var quelle = o.source === 'Rechnung' ? 'Rechnung' : 'manuell';
    sh.appendRow([id, o.date, o.orderNo || '', JSON.stringify(o.items), '', quelle, new Date().toISOString(), String(o.event || '').slice(0, 80), String(o.beleg || '').slice(0, 40)]);
  } else if (b.a === 'lsSkip' && b.id) {
    kopf_(sh);
    for (var k = 1; k < werte.length; k++) if (werte[k][0] === b.id) sh.getRange(k + 1, 12).setValue(b.skip ? 'kein Lieferschein' : '');
  } else if (b.a === 'deliver' && b.id) {
    kopf_(sh);
    for (var g = 1; g < werte.length; g++) if (werte[g][0] === b.id) sh.getRange(g + 1, 10).setValue(Array.isArray(b.delivered) ? JSON.stringify(b.delivered) : '');
  } else if (b.a === 'tag' && b.id) {
    kopf_(sh);
    for (var t = 1; t < werte.length; t++) if (werte[t][0] === b.id) sh.getRange(t + 1, 8, 1, 2).setValues([[String(b.event || '').slice(0, 80), String(b.beleg || '').slice(0, 40)]]);
  } else if (b.a === 'delete' && b.id) {
    for (var i = werte.length - 1; i >= 1; i--) if (werte[i][0] === b.id) sh.deleteRow(i + 1);
  }
  return json_({ ok: true, orders: alle_() });
}

/* ---------- Hilfsfunktionen ---------- */
function erlaubt_(k) { var key = PropertiesService.getScriptProperties().getProperty('KEY'); return !!key && k === key; }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function tabelle_() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('SHEET'), ss = null;
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch (e) { ss = null; } }
  if (!ss) {
    ss = SpreadsheetApp.create('Getränke-Bestellbuch');
    p.setProperty('SHEET', ss.getId());
    ss.getSheets()[0].setName('Bestellungen').appendRow(['ID', 'Datum', 'Bestellnummer', 'Artikel (JSON)', 'Gmail-ID', 'Quelle', 'Eingetragen']);
    ss.getSheets()[0].setFrozenRows(1);
  }
  return ss.getSheets()[0];
}

// Spalten H/I (Veranstaltung, Beleg-Nr.) bei Bedarf anlegen
function kopf_(sh) {
  if (sh.getRange(1, 12).getValue() !== 'Lieferschein-Status') sh.getRange(1, 8, 1, 5).setValues([['Veranstaltung', 'Beleg-Nr.', 'Geliefert (JSON)', 'Lieferschein-Fotos', 'Lieferschein-Status']]);
}

function alle_() {
  var werte = tabelle_().getDataRange().getValues(), out = [];
  for (var r = 1; r < werte.length; r++) {
    var w = werte[r], items = [];
    try { items = JSON.parse(w[3]); } catch (e) {}
    var d = w[1] instanceof Date ? Utilities.formatDate(w[1], 'Europe/Berlin', 'yyyy-MM-dd') : String(w[1]);
    var geliefert = null, fotos = [];
    try { if (w[9]) geliefert = JSON.parse(w[9]); } catch (e) { geliefert = null; }
    try { if (w[10]) fotos = JSON.parse(w[10]); } catch (e) { fotos = []; }
    out.push({ id: String(w[0]), date: d, orderNo: String(w[2] || ''), items: items, source: String(w[5] || ''), event: String(w[7] || ''), beleg: String(w[8] || ''), delivered: geliefert, photos: fotos, noLs: String(w[11] || '') === 'kein Lieferschein' });
  }
  out.sort(function (a, b) { return a.date < b.date ? 1 : -1; });
  return out;
}

function docId_(o, fallback) {
  return o.orderNo ? 'b-' + String(o.orderNo).replace(/[^A-Za-z0-9.-]/g, '-') : 'm-' + fallback;
}

function iso_(d) { return Utilities.formatDate(d, 'Europe/Berlin', 'yyyy-MM-dd'); }

function parseMail_(raw, fallbackDate) {
  var t = raw.replace(/ /g, ' ').replace(/\r/g, '');
  var items = [], re = /\(\s*Einheit:\s*([^;)]*);?\s*(?:Gebinde:\s*([^)]*))?\)[\s|*]*(\d{1,4})(?!\d)/g, m, last = 0;
  while ((m = re.exec(t))) {
    var seg = t.slice(last, m.index); last = re.lastIndex;
    var rn = /(?:^|[\s|*])(\d{5,8})(?=[\s|*])/g, n = null, x;
    while ((x = rn.exec(seg))) n = x;
    if (!n) continue;
    var name = seg.slice(n.index + n[0].length).replace(/[|*]/g, ' ').replace(/\s+/g, ' ').trim();
    if (!name) continue;
    items.push({ nr: n[1], name: name, einheit: (m[1] || '').trim(), gebinde: (m[2] || '').replace(/\s+/g, '').trim(), qty: +m[3] });
  }
  var pats = [/Erstellung[^\n\d]{0,40}(\d{1,2})\.(\d{1,2})\.(\d{2,4})/i, /Bestell(?:datum|ung vom)[^\n\d]{0,20}(\d{1,2})\.(\d{1,2})\.(\d{2,4})/i, /Lieferzeitpunkt[^\n\d]{0,20}(\d{1,2})\.(\d{1,2})\.(\d{2,4})/i];
  var dm = null; for (var i = 0; i < pats.length && !dm; i++) dm = t.match(pats[i]);
  var date = iso_(fallbackDate || new Date());
  if (dm) { var y = +dm[3]; if (y < 100) y += 2000; date = iso_(new Date(y, +dm[2] - 1, +dm[1])); }
  var on = t.match(/(?:Octopus ID|Bestell(?:nummer|-?nr\.?|ungsnummer))[\s:|*]*([A-Za-z0-9][A-Za-z0-9./-]{3,}[A-Za-z0-9])/i);
  return { items: items, date: date, orderNo: on ? on[1] : '' };
}

/* ---------- Artikel & Preise (Blatt „Artikel“) ---------- */
function metaAendern_(ops) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var m = metaLesen_(), umbenannt = false;
    ops.slice(0, 60).forEach(function (op) {
      if (!op) return;
      if (op.a === 'artRekey' && bestellungenUmschluesseln_(String(op.from || ''), String(op.to || ''))) umbenannt = true;
      metaOp_(m, op);
    });
    metaSchreiben_(m);
    var out = { ok: true, meta: m };
    if (umbenannt) out.orders = alle_();
    return json_(out);
  } finally {
    lock.releaseLock();
  }
}

function metaBlatt_() {
  var ss = tabelle_().getParent(), sh = ss.getSheetByName('Artikel');
  if (!sh) {
    sh = ss.insertSheet('Artikel');
    sh.getRange('A:A').setNumberFormat('@');
    sh.appendRow(['Schlüssel', 'Daten (JSON)', 'Gespeichert']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function metaLesen_() {
  var w = metaBlatt_().getDataRange().getValues(), m = { arts: {}, groups: {} };
  for (var r = 1; r < w.length; r++) {
    var d = null;
    try { d = JSON.parse(w[r][1]); } catch (e) { d = null; }
    if (!d) continue;
    var k = String(d.key || w[r][0]);
    if (k.indexOf('grp:') === 0) { d.id = k.slice(4); delete d.key; m.groups[d.id] = d; }
    else { d.key = k; m.arts[k] = d; }
  }
  return m;
}

function metaSchreiben_(m) {
  var sh = metaBlatt_(), jetzt = new Date().toISOString(), rows = [];
  Object.keys(m.arts).forEach(function (k) { rows.push([k, JSON.stringify(m.arts[k]), jetzt]); });
  Object.keys(m.groups).forEach(function (id) { var g = m.groups[id]; rows.push(['grp:' + id, JSON.stringify({ key: 'grp:' + id, name: g.name, members: g.members }), jetzt]); });
  var last = sh.getLastRow();
  if (last > 1) sh.getRange(2, 1, last - 1, 3).clearContent();
  if (rows.length) {
    sh.getRange(2, 1, rows.length, 1).setNumberFormat('@');
    sh.getRange(2, 1, rows.length, 3).setValues(rows);
  }
}

// Gleiche Logik wie metaApply() in der App
function metaOp_(m, op) {
  var k = String(op.key || ''), DATUM = /^\d{4}-\d{2}-\d{2}$/;
  function sortiere(r) { r.prices.sort(function (a, b) { return a.from < b.from ? -1 : a.from > b.from ? 1 : 0; }); }
  function entferne(keys) { Object.keys(m.groups).forEach(function (id) { m.groups[id].members = (m.groups[id].members || []).filter(function (x) { return keys.indexOf(x) < 0; }); }); }
  if (op.a === 'artPut' && k) {
    var r = m.arts[k] || (m.arts[k] = { key: k, prices: [] }), d = op.data || {};
    ['nr', 'name', 'einheit', 'gebinde', 'cat'].forEach(function (f) { if (d[f] !== undefined && d[f] !== null) r[f] = String(d[f]).slice(0, 120); });
    if (d.custom !== undefined) r.custom = !!d.custom;
  } else if (op.a === 'artDel' && k) {
    delete m.arts[k]; entferne([k]);
  } else if (op.a === 'priceAdd' && k && DATUM.test(String(op.from)) && isFinite(op.p) && +op.p >= 0) {
    var r2 = m.arts[k] || (m.arts[k] = { key: k, prices: [] });
    r2.prices = (r2.prices || []).filter(function (x) { return x.from !== op.from; });
    r2.prices.push({ from: String(op.from), p: Math.round(+op.p * 100) / 100 });
    sortiere(r2);
  } else if (op.a === 'priceDel' && m.arts[k]) {
    m.arts[k].prices = (m.arts[k].prices || []).filter(function (x) { return x.from !== op.from; });
  } else if (op.a === 'groupPut') {
    var mem = (op.members || []).map(String), id = String(op.id || ('g' + Date.now().toString(36)));
    entferne(mem);
    m.groups[id] = { id: id, name: String(op.name || '').slice(0, 120), members: mem };
  } else if (op.a === 'groupDel') {
    delete m.groups[String(op.id)];
  } else if (op.a === 'artRekey') {
    var f = String(op.from || ''), t = String(op.to || '');
    if (f && t && f !== t && m.arts[f]) {
      var src = m.arts[f], dst = m.arts[t];
      if (!dst) { dst = m.arts[t] = JSON.parse(JSON.stringify(src)); dst.key = t; dst.nr = t; }
      else { dst.prices = dst.prices || []; (src.prices || []).forEach(function (p) { if (!dst.prices.some(function (x) { return x.from === p.from; })) dst.prices.push(p); }); sortiere(dst); }
      delete m.arts[f];
      Object.keys(m.groups).forEach(function (gid) { m.groups[gid].members = m.groups[gid].members.map(function (x) { return x === f ? t : x; }); });
    }
  }
  Object.keys(m.groups).forEach(function (gid) {
    var g = m.groups[gid];
    g.members = (g.members || []).filter(function (x, i, a) { return a.indexOf(x) === i; });
    if (g.members.length < 2) delete m.groups[gid];
  });
}

// Eigener Artikel bekommt nachträglich eine Artikel-Nr.: von Hand eingetragene Bestellungen mitziehen
function bestellungenUmschluesseln_(f, t) {
  if (!f || !t || f === t) return false;
  var sh = tabelle_(), werte = sh.getDataRange().getValues(), geaendert = false;
  for (var r = 1; r < werte.length; r++) {
    var items = [];
    try { items = JSON.parse(werte[r][3]); } catch (e) { continue; }
    var hit = false;
    items.forEach(function (i) { if (String(i.nr) === f) { i.nr = t; hit = true; } });
    if (hit) { sh.getRange(r + 1, 4).setValue(JSON.stringify(items)); geaendert = true; }
  }
  return geaendert;
}

/* ---------- Lieferschein-Fotos ---------- */
function ordner_(eltern, name) {
  var it = eltern.getFoldersByName(name);
  return it.hasNext() ? it.next() : eltern.createFolder(name);
}

function lieferscheinHochladen_(b) {
  var sh = tabelle_(), werte = sh.getDataRange().getValues(), zeile = -1, datum = '';
  for (var r = 1; r < werte.length; r++) if (werte[r][0] === b.id) { zeile = r; datum = werte[r][1] instanceof Date ? iso_(werte[r][1]) : String(werte[r][1]); }
  if (zeile < 0) return json_({ ok: false, error: 'Bestellung nicht gefunden' });
  kopf_(sh);
  var jahr = (datum || iso_(new Date())).slice(0, 4);
  var ziel = ordner_(ordner_(ordner_(DriveApp.getRootFolder(), 'Getränke-Bestellbuch'), 'Lieferscheine'), jahr);
  var nr = String(werte[zeile][2] || werte[zeile][8] || b.id).replace(/[^A-Za-z0-9.-]/g, '-');
  var fotos = [];
  try { if (werte[zeile][10]) fotos = JSON.parse(werte[zeile][10]); } catch (e) { fotos = []; }
  var blob = Utilities.newBlob(Utilities.base64Decode(String(b.data).replace(/^data:[^,]*,/, '')), 'image/jpeg', datum + ' Lieferschein ' + nr + ' S' + (fotos.length + 1) + '.jpg');
  var datei = ziel.createFile(blob);
  var foto = { id: datei.getId(), url: datei.getUrl(), name: datei.getName() };
  fotos.push(foto);
  sh.getRange(zeile + 1, 11).setValue(JSON.stringify(fotos));
  var text = '', fehler = '';
  try { text = ocr_(blob); } catch (e) { fehler = String(e && e.message || e); }
  return json_({ ok: true, ls: true, file: foto, photos: fotos, found: lieferscheinLesen_(text, bestelltNr_(werte[zeile][3])), text: text.slice(0, 20000), ocrError: fehler });
}

function bestelltNr_(json) { try { return JSON.parse(json).map(function (i) { return String(i.nr); }); } catch (e) { return []; } }

// Texterkennung über den Google-Drive-Import (Bild -> Google-Dokument -> Text)
function ocr_(blob) {
  var token = ScriptApp.getOAuthToken(), grenze = 'gb' + Date.now();
  var meta = JSON.stringify({ name: 'OCR temporär', mimeType: 'application/vnd.google-apps.document' });
  var kopf = '--' + grenze + '\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n' + meta + '\r\n--' + grenze + '\r\nContent-Type: image/jpeg\r\n\r\n';
  var nutzlast = Utilities.newBlob(kopf).getBytes().concat(blob.getBytes()).concat(Utilities.newBlob('\r\n--' + grenze + '--').getBytes());
  var antwort = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=multipart&ocrLanguage=de&fields=id', {
    method: 'post', contentType: 'multipart/related; boundary=' + grenze, payload: nutzlast, headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
  if (antwort.getResponseCode() >= 300) throw new Error('Texterkennung fehlgeschlagen (' + antwort.getResponseCode() + ')');
  var docId = JSON.parse(antwort.getContentText()).id;
  try {
    return UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + docId + '/export?mimeType=text/plain', { headers: { Authorization: 'Bearer ' + token } }).getContentText();
  } finally {
    try { DriveApp.getFileById(docId).setTrashed(true); } catch (e) {}
  }
}

// Artikelzeilen erkennen. Google liefert die Tabelle oft so:
//   „000130 Warsteiner Pils KEG“ … „2 Fass“ (Menge in eigener Zeile, manchmal mehrere Nummern hintereinander)
// Daher: Nummern in eine Warteschlange, jede Menge geht an die älteste Nummer ohne Menge.
// Fehlende Ziffern (z. B. „01607“ statt „401607“) werden über die bestellten Artikel ergänzt. Rückgabe: „4- Fass“.
function lieferscheinLesen_(text, bestellt) {
  bestellt = (bestellt || []).map(String);
  var summe = {}, reihe = [], EINHEIT = '(Fass|F[äa]sser|Kasten|K[äa]sten|Kiste|Kisten|Kst|Stk|Stück|Flasche|Flaschen|Fl|Karton|Tray|KA|KI|LE)';
  var reMenge = new RegExp('(?:^|\\s)(\\d{1,4})\\s*(-?)\\s*' + EINHEIT + '(?=\\s|$|[.,;])', 'i');
  var reNL = /nicht\s*(mehr\s*)?liefer|nicht\s*verf[üu]gbar|ausverkauft|fehlt\s*(beim|im)\s*lieferant|nachlieferung/i;
  var nummer = function (n) {
    if (n.length === 6 || !bestellt.length) return n;
    var t = bestellt.filter(function (b) { return b.length > n.length && b.slice(-n.length) === n; });
    return t.length === 1 ? t[0] : (n.length === 6 ? n : null);
  };
  var eintrag = function (nr, name) { if (!summe[nr]) { summe[nr] = { nr: nr, name: name, qty: 0, unsicher: false, nichtLieferbar: false, treffer: 0 }; reihe.push(summe[nr]); } return summe[nr]; };
  // 1. Durchgang: Ereignisse sammeln (Artikelzeile, Mengenzeile, „nicht lieferbar“)
  var ev = [], zeilen = String(text || '').replace(/\r/g, '').split('\n'), start = 0, letzter = null;
  for (var i = 0; i < zeilen.length; i++) if (/Artikelbezeichnung/i.test(zeilen[i])) { start = i; break; }
  for (var j = start; j < zeilen.length; j++) {
    var z = zeilen[j].replace(/[|]/g, ' ').replace(/\s+/g, ' ').trim();
    if (/^Leergut/i.test(z)) break;
    var m = z.match(/^(?:\S{0,2}\s)?(\d{4,6})(?=\s|$)\s*(.*)$/), q;
    if (m && !/^\d+[.,]\d/.test(m[2])) {
      var nr = nummer(m[1]), rest = m[2]; if (!nr) continue;
      q = rest.match(reMenge);
      var name = q ? rest.slice(0, q.index).replace(/\s\d+([.,]\d+)?\s*(x\s*\d+([.,]\d+)?)?\s*$/i, '').trim() : rest;
      var e = eintrag(nr, name); letzter = { e: e, inline: !!q };
      ev.push({ t: 'nr', e: e, q: q ? (+q[1]) * (q[2] === '-' ? -1 : 1) : null });
      if (reNL.test(rest)) e.nichtLieferbar = true;
      continue;
    }
    if (reNL.test(z) && letzter) { letzter.e.nichtLieferbar = true; continue; }
    q = z.match(reMenge);
    if (q) ev.push({ t: 'q', q: (+q[1]) * (q[2] === '-' ? -1 : 1) });
  }
  // 2. Durchgang: Mengen der Reihe nach den wartenden Artikeln zuordnen.
  // Gibt es weniger Mengen als wartende Artikel, haben „nicht lieferbare“ Artikel keine Menge und werden übersprungen.
  var wartendGesamt = ev.filter(function (x) { return x.t === 'nr' && x.q === null; }).length, mengenGesamt = ev.filter(function (x) { return x.t === 'q'; }).length;
  var nlOhneMenge = mengenGesamt < wartendGesamt, warte = [];
  ev.forEach(function (x) {
    if (x.t === 'nr') {
      if (x.q !== null) { x.e.qty += x.q; x.e.treffer++; }
      else if (!(nlOhneMenge && x.e.nichtLieferbar)) warte.push(x.e);
    } else if (warte.length) { var w = warte.shift(); w.qty += x.q; w.treffer++; }
  });
  reihe.forEach(function (e) {
    if (e.nichtLieferbar) { e.qty = 0; e.unsicher = false; }
    else if (!e.treffer) e.unsicher = true;
    delete e.treffer;
  });
  return reihe;
}

// Einmal im Editor ausführen, damit Google die neuen Berechtigungen (Drive, Texterkennung) freigibt
function berechtigungenFreigeben() {
  var o = ordner_(ordner_(DriveApp.getRootFolder(), 'Getränke-Bestellbuch'), 'Lieferscheine');
  UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/about?fields=user', { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } });
  Logger.log('Fertig – Ordner: ' + o.getUrl());
}
