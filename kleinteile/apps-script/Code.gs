/**
 * Kleinteile Lager App Meffle – Server-Teil (Google Apps Script)
 * Kopie der Lager-App Meffle. Gehört in eine EIGENE Tabelle "Kleinteilelager Meffle",
 * nicht in die Tabelle des Materiallagers:
 * Erweiterungen > Apps Script, diesen Code in Code.gs einfügen,
 * dazu eine HTML-Datei "Index" mit dem Inhalt von Index.html.
 */

var BLATT = {
  BUCHUNGEN: 'Buchungen',
  LAGERPLAETZE: 'Lagerplätze',
  ARTIKEL: 'Artikel',
  MITARBEITER: 'Mitarbeiter'
};

var AKTIONEN = ['Einlagern', 'Auslagern', 'Anfangsbestand'];
// Buchungen: M Storniert von, N Storniert am, O Storno zu Zeile
var SP_STORNO_VON = 13, SP_STORNO_AM = 14, SP_STORNO_ZU = 15;

/** Liefert die App-Seite aus. */
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Kleinteile Lager Meffle')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Daten-Schnittstelle für die installierbare App (GitHub Pages).
 * Die App schickt {fn: 'buchen', args: [...]} als Text und bekommt JSON zurück.
 * Nur die unten erlaubten Funktionen sind aufrufbar.
 */
function apiFunktionen_() {
  return {
    getStammdaten: getStammdaten, login: login, getBestand: getBestand,
    getLetzteBuchungen: getLetzteBuchungen, buchen: buchen, anlegen: anlegen,
    stornieren: stornieren, getVerwendungen: getVerwendungen
  };
}

function doPost(e) {
  var antwort;
  try {
    var anfrage = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var f = apiFunktionen_();
    var fn = String(anfrage.fn || '');
    if (!Object.prototype.hasOwnProperty.call(f, fn)) throw new Error('Unbekannter Aufruf.');
    var args = Array.isArray(anfrage.args) ? anfrage.args : [];
    antwort = { ok: true, data: f[fn].apply(null, args) };
  } catch (err) {
    antwort = { ok: false, error: (err && err.message) || String(err) };
  }
  return ContentService.createTextOutput(JSON.stringify(antwort))
    .setMimeType(ContentService.MimeType.JSON);
}

// ---------- Hilfsfunktionen ----------

function blatt_(name) {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sh) throw new Error('Blatt "' + name + '" fehlt in der Tabelle.');
  return sh;
}

/** Liest ein Blatt ab Zeile 2 als Liste von Zeilen (nur die ersten n Spalten). */
function zeilen_(name, n) {
  var sh = blatt_(name);
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, n).getDisplayValues()
    .filter(function (r) { return String(r[0]).trim() !== ''; });
}

function einheitText_(n, e) {
  return (e === 'Palette' && Number(n) !== 1) ? 'Paletten' : e;
}

/** Platzart aus den Blättern Lagerplätze und Artikel: Stellplatz = Lager (Paletten), Regalplatz = Farbenlager (Säcke). */
function platzArt_(v) {
  var t = String(v).trim();
  if (t === 'Stellplatz') return 'Lager';
  if (t === 'Regalplatz') return 'Farbenlager';
  return t;
}

function istJa_(v) {
  return String(v).trim().toLowerCase() === 'ja';
}

function mitarbeiterPruefen_(name, pin) {
  var liste = zeilen_(BLATT.MITARBEITER, 8);
  for (var i = 0; i < liste.length; i++) {
    var r = liste[i];
    if (r[0].trim() === String(name).trim() && istJa_(r[3])) {
      if (r[1].trim() === String(pin).trim()) {
        return {
          name: r[0].trim(), darfAnfangsbestand: istJa_(r[2]), darfStammdaten: istJa_(r[4]),
          darfEinlagern: istJa_(r[5]), darfAuslagern: istJa_(r[6]), admin: istJa_(r[7])
        };
      }
      break;
    }
  }
  throw new Error('Name oder PIN ist falsch.');
}

/** Zahl aus der Tabelle lesen (auch "12,5"). */
function zahl_(v) {
  return Number(String(v).replace(',', '.')) || 0;
}

/** Kilo-Angabe als Schlüssel, z. B. "12" oder "12.5". */
function kgKey_(v) {
  var n = Math.round(zahl_(v) * 10) / 10;
  return n ? String(n) : '';
}

/**
 * Bestand als Objekt. Schlüssel: Lagerplatz|Materialnummer|Typ|Kilo
 * Typ ist "voll" (Palette oder voller Sack) oder "anbruch" (Anbruchsack mit Kilo).
 */
function bestandMap_() {
  var map = {};
  zeilen_(BLATT.BUCHUNGEN, 12).forEach(function (r) {
    var aktion = r[3], platz = r[5], mat = r[6];
    // Auslagern zieht ab, alles andere (Einlagern, Anfangsbestand, Storno) zählt mit Vorzeichen dazu
    var menge = zahl_(r[7]);
    var anbruch = r[8] === 'Anbruchsack';
    var key = platz + '|' + mat + '|' + (anbruch ? 'anbruch|' + kgKey_(r[11]) : 'voll|');
    map[key] = (map[key] || 0) + (aktion === 'Auslagern' ? -menge : menge);
  });
  return map;
}

// ---------- Aufrufe aus der App ----------

/** Stammdaten für die Dropdowns (ohne PINs). */
function getStammdaten() {
  var plaetze = zeilen_(BLATT.LAGERPLAETZE, 4)
    .filter(function (r) { return istJa_(r[3]); })
    .map(function (r) { return { code: r[0].trim(), name: r[1].trim(), lager: platzArt_(r[2]) }; });
  // Blatt Artikel: A Artikel (Bezeichnung / Materialnummer), B Lager, C Einheit, D Aktiv, E Sackgewicht (kg)
  var artikel = zeilen_(BLATT.ARTIKEL, 5)
    .filter(function (r) { return istJa_(r[3]); })
    .map(function (r) {
      var lager = platzArt_(r[1]);
      var text = r[0].trim();
      var einheit = r[2].trim() || (lager === 'Farbenlager' ? 'Sack' : 'Palette');
      return { nr: text, name: text, lager: lager, einheit: einheit, sackKg: einheit === 'Sack' ? (zahl_(r[4]) || 25) : 0 };
    });
  var mitarbeiter = zeilen_(BLATT.MITARBEITER, 4)
    .filter(function (r) { return istJa_(r[3]); })
    .map(function (r) { return r[0].trim(); });
  return { plaetze: plaetze, artikel: artikel, mitarbeiter: mitarbeiter };
}

function login(name, pin) {
  return mitarbeiterPruefen_(name, pin);
}

/**
 * Aktueller Bestand als Liste, sortiert nach Lagerplatz.
 * Jeder Eintrag: { platz, nr, name, lager, einheit, menge, anbruch: [kg, kg, ...] }
 */
function getBestand() {
  var map = bestandMap_();
  var artikel = {};
  getStammdaten().artikel.forEach(function (a) { artikel[a.nr] = a; });
  var info = {};
  zeilen_(BLATT.BUCHUNGEN, 7).forEach(function (r) { info[r[5] + '|' + r[6]] = { lager: r[4], bez: r[6] }; });
  var liste = {};
  Object.keys(map).forEach(function (k) {
    if (map[k] <= 0) return;
    var t = k.split('|'), id = t[0] + '|' + t[1];
    var a = artikel[t[1]] || {};
    var e = liste[id] || (liste[id] = {
      platz: t[0], nr: t[1], name: a.name || info[id].bez, lager: info[id].lager,
      einheit: a.einheit || (info[id].lager === 'Farbenlager' ? 'Sack' : 'Palette'), menge: 0, anbruch: []
    });
    if (t[2] === 'anbruch') {
      for (var i = 0; i < map[k]; i++) e.anbruch.push(Number(t[3]));
    } else {
      e.menge += map[k];
    }
  });
  return Object.keys(liste).map(function (id) {
    liste[id].anbruch.sort(function (x, y) { return y - x; });
    return liste[id];
  }).sort(function (a, b) { return (a.platz + a.nr).localeCompare(b.platz + b.nr, 'de', { numeric: true }); });
}

/** Die letzten Buchungen (neueste zuerst), mit Zeilennummer und Storno-Vermerk. */
function getLetzteBuchungen(anzahl) {
  var sh = blatt_(BLATT.BUCHUNGEN);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var n = Math.min(last - 1, Math.max(anzahl || 15, 1));
  var start = last - n + 1;
  var werte = sh.getRange(start, 1, n, SP_STORNO_ZU).getDisplayValues();
  var out = [];
  for (var i = werte.length - 1; i >= 0; i--) {
    var r = werte[i];
    if (String(r[0]).trim() === '') continue;
    out.push({
      zeile: start + i, zeit: r[0], wer: r[1], aktion: r[3], platz: r[5], nr: r[6], name: r[6],
      menge: r[7], einheit: r[8], verw: r[10], kg: r[11],
      stornoVon: r[SP_STORNO_VON - 1], stornoAm: r[SP_STORNO_AM - 1], stornoZu: r[SP_STORNO_ZU - 1]
    });
  }
  return out;
}

/** Frühere Einträge im Feld "Wofür?" (alle Handys), häufigste zuerst. */
function getVerwendungen() {
  var zaehler = {}, schreib = {};
  zeilen_(BLATT.BUCHUNGEN, 11).forEach(function (r) {
    var t = String(r[10] || '').trim();
    if (!t) return;
    var k = t.toLowerCase();
    zaehler[k] = (zaehler[k] || 0) + 1;
    if (!schreib[k]) schreib[k] = t;
  });
  return Object.keys(zaehler).sort(function (a, b) { return zaehler[b] - zaehler[a]; })
    .slice(0, 100).map(function (k) { return schreib[k]; });
}

/**
 * Bucht eine Bewegung. Prüft PIN, Lagerplatz, Artikel, Menge,
 * Berechtigungen und beim Auslagern den Bestand.
 * Anbruchsack (nur Artikel in Säcken): daten.anbruch = true, daten.kg = Kilo des Sacks.
 */
function buchen(daten) {
  var ma = mitarbeiterPruefen_(daten.name, daten.pin);
  var aktion = String(daten.aktion);
  if (AKTIONEN.indexOf(aktion) < 0) throw new Error('Unbekannte Aktion.');
  if (aktion === 'Anfangsbestand' && !ma.darfAnfangsbestand) {
    throw new Error('Du darfst keinen Anfangsbestand buchen.');
  }
  if (aktion === 'Einlagern' && !ma.darfEinlagern) throw new Error('Du darfst nicht einlagern.');
  if (aktion === 'Auslagern' && !ma.darfAuslagern) throw new Error('Du darfst nicht auslagern.');
  var menge = Number(daten.menge);
  var istAnf = aktion === 'Anfangsbestand';
  if (Math.floor(menge) !== menge || menge < 0 || (!istAnf && menge === 0)) {
    throw new Error(istAnf ? 'Bitte eine ganze Menge ab 0 eingeben.' : 'Menge muss größer als 0 sein.');
  }
  var verw = String(daten.verwendung || '').trim().slice(0, 80);
  if (aktion === 'Auslagern' && !verw) throw new Error('Bitte beim Auslagern eintragen, wofür.');

  var stamm = getStammdaten();
  var platz = stamm.plaetze.filter(function (p) { return p.code === daten.platz; })[0];
  if (!platz) throw new Error('Lagerplatz nicht gefunden.');
  var art = stamm.artikel.filter(function (a) { return a.nr === daten.nr; })[0];
  if (!art) throw new Error('Artikel nicht gefunden.');
  if (art.lager !== platz.lager) {
    throw new Error(art.name + ' gehört ins ' + art.lager + ', ' + platz.code + ' ist im ' + platz.lager + '.');
  }

  var anbruch = !!daten.anbruch;
  var kg = '';
  if (anbruch) {
    if (art.einheit !== 'Sack') throw new Error('Anbruchsäcke gibt es nur bei Sackware.');
    kg = kgKey_(String(daten.kg));
    var voll = art.sackKg || 25;
    if (!kg || Number(kg) <= 0 || Number(kg) >= voll) throw new Error('Bitte die Kilo des Anbruchsacks eingeben (mehr als 0 und unter ' + String(voll).replace('.', ',') + ').');
  }
  var einheit = anbruch ? 'Anbruchsack' : art.einheit;
  var was = anbruch ? (menge === 1 ? 'Anbruchsack ' : 'Anbruchsäcke ') + kg.replace('.', ',') + ' kg' : einheitText_(menge, art.einheit);

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var key = platz.code + '|' + art.nr + '|' + (anbruch ? 'anbruch|' + kg : 'voll|');
    var vorher = bestandMap_()[key] || 0;
    // Anfangsbestand setzt den Bestand auf genau diesen Wert: gebucht wird die Differenz.
    var buchMenge = istAnf ? menge - vorher : menge;
    if (aktion === 'Auslagern' && menge > vorher) {
      throw new Error(anbruch
        ? 'Auf ' + platz.code + ' gibt es ' + (vorher ? 'nur ' + vorher : 'keinen') + ' Anbruchsack ' + art.name + ' mit ' + kg.replace('.', ',') + ' kg.'
        : 'Auf ' + platz.code + ' sind nur ' + vorher + ' ' + einheitText_(vorher, art.einheit) + ' ' + art.name + '.');
    }
    var sh = blatt_(BLATT.BUCHUNGEN);
    var row = sh.getLastRow() + 1;
    sh.getRange(row, 7).setNumberFormat('@');
    // Blatt Buchungen: A Zeit, B Mitarbeiter, C Gerät, D Aktion, E Lager, F Lagerplatz,
    // G Artikel, H Menge, I Einheit, J Bestandsänderung (Formel), K Verwendung, L Kilo
    sh.getRange(row, 1, 1, 9).setValues([[
      new Date(), ma.name, String(daten.geraet || '').slice(0, 40), aktion,
      platz.lager, platz.code, art.name, buchMenge, einheit
    ]]);
    if (verw) sh.getRange(row, 11).setValue(verw);
    if (anbruch) sh.getRange(row, 12).setValue(Number(kg));
    SpreadsheetApp.flush();
    var nachher = istAnf ? menge : vorher + (aktion === 'Auslagern' ? -menge : menge);
    return {
      ok: true,
      text: istAnf
        ? 'Bestand ' + art.name + ' auf ' + platz.code + ' auf ' + menge + ' ' + was + ' gesetzt (vorher ' + vorher + ')'
        : aktion + ': ' + menge + ' ' + was + ' ' + art.name + ' auf ' + platz.code,
      rest: anbruch ? '' : 'Neuer Bestand: ' + nachher + ' ' + einheitText_(nachher, art.einheit)
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Legt einen neuen Artikel oder Lagerplatz an (nur mit "Darf Stammdaten" = ja).
 * daten: { name, pin, typ: 'Artikel'|'Lagerplatz', code, bezeichnung, lager }
 */
function anlegen(daten) {
  var ma = mitarbeiterPruefen_(daten.name, daten.pin);
  if (!ma.darfStammdaten) throw new Error('Du darfst keine Artikel oder Lagerplätze anlegen.');
  var code = String(daten.code || '').trim();
  var bez = String(daten.bezeichnung || '').trim();
  var lager = String(daten.lager || '').trim();
  if (!code) throw new Error(daten.typ === 'Artikel' ? 'Bitte den Artikel eingeben (Bezeichnung / Materialnummer).' : 'Bitte einen Lagerplatz-Code eingeben.');
  if (!bez && daten.typ !== 'Artikel') throw new Error('Bitte eine Bezeichnung eingeben.');
  if (lager !== 'Lager' && lager !== 'Farbenlager') throw new Error('Bitte ein Gebinde wählen.');
  if (code.length > 80 || bez.length > 80) throw new Error('Eingabe ist zu lang.');

  var istArtikel = daten.typ === 'Artikel';
  var blattName = istArtikel ? BLATT.ARTIKEL : BLATT.LAGERPLAETZE;
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var vorhanden = zeilen_(blattName, 1).some(function (r) {
      return r[0].trim().toLowerCase() === code.toLowerCase();
    });
    if (vorhanden) throw new Error((istArtikel ? 'Artikel ' : 'Lagerplatz ') + code + ' gibt es schon.');
    var sh = blatt_(blattName);
    var row = sh.getLastRow() + 1;
    sh.getRange(row, 1).setNumberFormat('@');
    if (istArtikel) {
      // Spalte C (Einheit) wird per Formel aus dem Lager berechnet
      sh.getRange(row, 1, 1, 2).setValues([[code, lager === 'Farbenlager' ? 'Regalplatz' : 'Stellplatz']]);
      sh.getRange(row, 4).setValue('ja');
      if (lager === 'Farbenlager') {
        var sackKg = zahl_(daten.sackKg) || 25;
        if (sackKg <= 0 || sackKg > 1500) throw new Error('Bitte ein Sackgewicht in kg eingeben.');
        sh.getRange(row, 5).setValue(sackKg);
      }
    } else {
      sh.getRange(row, 1, 1, 4).setValues([[code, bez, lager === 'Farbenlager' ? 'Regalplatz' : 'Stellplatz', 'ja']]);
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return { ok: true, text: (istArtikel ? 'Artikel ' + code : 'Lagerplatz ' + code + ' – ' + bez) + ' angelegt' };
}

/**
 * Storniert eine Buchung: Gegenbuchung als neue Zeile (Aktion "Storno", Menge mit Vorzeichen),
 * die ursprüngliche Zeile bekommt Name und Zeitpunkt des Stornos.
 * Eigene Buchungen darf jeder stornieren, fremde nur ein Admin.
 * daten: { name, pin, geraet, zeile }
 */
function stornieren(daten) {
  var ma = mitarbeiterPruefen_(daten.name, daten.pin);
  var zeile = Number(daten.zeile);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = blatt_(BLATT.BUCHUNGEN);
    if (!(zeile >= 2) || zeile > sh.getLastRow() || Math.floor(zeile) !== zeile) throw new Error('Buchung nicht gefunden.');
    var r = sh.getRange(zeile, 1, 1, SP_STORNO_ZU).getValues()[0];
    var aktion = String(r[3]);
    if (!aktion) throw new Error('Buchung nicht gefunden.');
    if (aktion === 'Storno') throw new Error('Ein Storno kann nicht storniert werden.');
    if (String(r[SP_STORNO_VON - 1]).trim()) throw new Error('Diese Buchung ist schon storniert.');
    if (String(r[1]).trim() !== ma.name && !ma.admin) throw new Error('Fremde Buchungen darf nur der Admin stornieren.');
    var menge = zahl_(r[7]);
    var wirkung = aktion === 'Auslagern' ? -menge : menge;
    var gegen = -wirkung;
    var anbruch = String(r[8]) === 'Anbruchsack';
    var kg = anbruch ? kgKey_(r[11]) : '';
    var key = r[5] + '|' + r[6] + '|' + (anbruch ? 'anbruch|' + kg : 'voll|');
    var vorher = bestandMap_()[key] || 0;
    if (vorher + gegen < 0) {
      throw new Error('Storno nicht möglich: Auf ' + r[5] + ' sind nur noch ' + vorher + ' vorhanden.');
    }
    var row = sh.getLastRow() + 1;
    sh.getRange(row, 7).setNumberFormat('@');
    sh.getRange(row, 1, 1, 9).setValues([[
      new Date(), ma.name, String(daten.geraet || '').slice(0, 40), 'Storno',
      r[4], r[5], r[6], gegen, r[8]
    ]]);
    if (anbruch) sh.getRange(row, 12).setValue(Number(kg));
    sh.getRange(row, SP_STORNO_ZU).setValue(zeile);
    sh.getRange(zeile, SP_STORNO_VON, 1, 2).setValues([[ma.name, new Date()]]);
    SpreadsheetApp.flush();
    return { ok: true, text: 'Storniert: ' + aktion + ' ' + r[7] + ' ' + r[8] + ' ' + r[6] + ' auf ' + r[5] };
  } finally {
    lock.releaseLock();
  }
}
