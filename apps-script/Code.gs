/**
 * Lager-App Meffle – Server-Teil (Google Apps Script)
 * Gehört in die Tabelle "Lagerverwaltung Meffle (Prototyp)":
 * Erweiterungen > Apps Script, diesen Code in Code.gs einfügen,
 * dazu eine HTML-Datei "Index" mit dem Inhalt von Index.html.
 */

var BLATT = {
  BUCHUNGEN: 'Buchungen',
  LAGERPLAETZE: 'Lagerplätze',
  ARTIKEL: 'Artikel (Material)',
  ARTIKEL_ALT: 'Artikel',               // so hieß das Blatt früher, da standen auch die Kartonagen darin
  KARTONAGEN: 'Artikel (Kartonagen)',
  MITARBEITER: 'Mitarbeiter',
  BUERO: 'E-Mail Büro'                  // A Name, B E-Mail-Adresse, C Aktiv (leer = ja). Adressen stehen nur hier, nie im Code
};

// Verpackungsarten im Blatt Artikel (Material), Spalte F, und was daraus folgt
var VERPACKUNG = {
  'Säcke auf Palette': { lager: 'Lager', einheit: 'Palette' },
  'Octabin': { lager: 'Lager', einheit: 'Octabin' },
  'Kartonagen': { lager: 'Verpackung', einheit: 'Palette' },
  'Einzelsäcke': { lager: 'Farbenlager', einheit: 'Sack' }
};
// Platzart in der Tabelle -> interner Name
var PLATZARTEN = { 'Stellplatz': 'Lager', 'Regalplatz': 'Farbenlager', 'Verpackungsplatz': 'Verpackung' };

var AKTIONEN = ['Einlagern', 'Auslagern', 'Anfangsbestand'];
// Buchungen: M Storniert von, N Storniert am, O Storno zu Zeile
var SP_STORNO_VON = 13, SP_STORNO_AM = 14, SP_STORNO_ZU = 15;
// Buchungen: P Kilo gesamt (Palettenware, Octabins), Q Stück gesamt (Kartonagen), beide mit Vorzeichen:
// Zugang plus, Abgang minus. Leer, solange beim Artikel nichts eingetragen ist.
// R Säcke auf der Anbruchpalette (nur Einheit "Anbruchpalette"; Kilo je Anbruchpalette steht wie beim Anbruchsack in L)
var SP_KILO = 16, SP_STUECK = 17, SP_SAECKE = 18;
// Einzelne Säcke auslagern braucht mehrere Zeilen (z. B. 1 Palette ab, 1 Anbruchpalette zurück als Auslagern mit Menge -1).
// S Einzelne Säcke: Anzahl, nur in der ersten Zeile. T Gehört zu Zeile: in den weiteren Zeilen die Nummer der ersten.
var SP_EINZELN = 19, SP_GEHOERT_ZU = 20;

/** Liefert die App-Seite aus. */
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Lager Meffle')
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
    getLetzteBuchungen: getLetzteBuchungen, getVerlaufNamen: getVerlaufNamen, buchen: buchen, anlegen: anlegen,
    materialSpeichern: materialSpeichern,
    stornieren: stornieren, getVerwendungen: getVerwendungen, mailBuero: mailBuero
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

function gibtEs_(name) {
  return !!SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
}

/** Name des Blattes, in dem Artikel mit dieser Verpackung stehen. Ohne eigenes Kartonagen-Blatt stehen alle zusammen. */
function artikelBlatt_(verpackung) {
  if (verpackung === 'Kartonagen' && gibtEs_(BLATT.KARTONAGEN)) return BLATT.KARTONAGEN;
  return gibtEs_(BLATT.ARTIKEL) ? BLATT.ARTIKEL : BLATT.ARTIKEL_ALT;
}

/** Nummer der Spalte „Mindestbestand“ in einem Artikel-Blatt (nach der Überschrift), 0 wenn es sie nicht gibt. */
function mindestSpalte_(blattName) {
  var sh = blatt_(blattName);
  return sh.getRange(1, 1, 1, sh.getLastColumn()).getDisplayValues()[0]
    .map(function (k) { return String(k).trim().toLowerCase(); }).indexOf('mindestbestand') + 1;
}

/** Worin der Mindestbestand gezählt wird: Kartonagen in Paletten, Farbe in Säcken, alles andere in Kilo. */
function mindestEinheit_(verpackung) { return verpackung === 'Kartonagen' ? 'Paletten' : verpackung === 'Einzelsäcke' ? 'Säcke' : 'kg'; }

/** Prüft den Mindestbestand aus der App: Zahl oder '' (keiner). undefined = eine ältere App kennt das Feld noch nicht. */
function mindestWert_(daten) {
  if (daten.mindest === undefined) return undefined;
  var roh = String(daten.mindest == null ? '' : daten.mindest).trim(), n = zahl_(roh);
  if (!roh || /^0+$/.test(roh)) return '';
  if (!(n > 0 && n <= 1000000)) throw new Error('Der Mindestbestand muss eine Zahl über 0 sein, höchstens 1.000.000.');
  if (mindestEinheit_(daten.verpackung) !== 'kg' && Math.floor(n) !== n) throw new Error('Der Mindestbestand muss eine ganze Zahl sein.');
  return rund_(n);
}

/** Erste freie Zeile nach dem letzten Eintrag in Spalte A. */
function freieZeile_(sh) {
  var last = sh.getLastRow();
  var werte = last < 2 ? [] : sh.getRange(2, 1, last - 1, 1).getDisplayValues();
  while (werte.length && !String(werte[werte.length - 1][0]).trim()) werte.pop();
  return werte.length + 2;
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
  if (Number(n) === 1) return e;
  return e === 'Palette' ? 'Paletten' : e === 'Octabin' ? 'Octabins' : e === 'Anbruchpalette' ? 'Anbruchpaletten' : e;
}

/** Platzart aus den Blättern Lagerplätze und Artikel: Stellplatz = Lager (Paletten, Octabins), Regalplatz = Farbenlager (Säcke), Verpackungsplatz = Verpackung (Kartons). */
function platzArt_(v) {
  var t = String(v).trim();
  return Object.prototype.hasOwnProperty.call(PLATZARTEN, t) ? PLATZARTEN[t] : t;
}

/** Umgekehrt: interner Name -> Platzart, wie sie in der Tabelle steht. */
function platzName_(lager) {
  return Object.keys(PLATZARTEN).filter(function (k) { return PLATZARTEN[k] === lager; })[0] || lager;
}

/** Art eines Lagerplatzes: auf Palettenplätze (Lager) dürfen Material und Kartonagen. Alte „Verpackungsplätze“ zählen als Palettenplatz. */
function platzVon_(v) {
  var lager = platzArt_(v);
  return lager === 'Verpackung' ? 'Lager' : lager;
}

/** Darf Ware dieser Art auf so einen Platz? In die Farbregale nur Einzelsäcke; Material und Kartonagen nie zusammen, siehe andereArt_. */
function platzPasst_(platzLager, artLager) {
  return platzLager === artLager || (platzLager === 'Lager' && artLager === 'Verpackung');
}

/** Material und Kartonagen nie zusammen auf einem Platz: Text, was dort im Weg steht, sonst leer. */
function andereArt_(platzCode, artLager) {
  var da = getBestand().filter(function (b) { return b.platz === platzCode; });
  if (!da.length || da.some(function (b) { return b.lager === artLager; })) return '';
  return 'Auf ' + platzCode + (da[0].lager === 'Verpackung' ? ' stehen Kartonagen. Material' : ' steht Material. Kartonagen')
    + (artLager === 'Verpackung' ? ' gehen' : ' geht') + ' dort erst, wenn der Platz leer ist.';
}

function istJa_(v) {
  return String(v).trim().toLowerCase() === 'ja';
}

// Rechte im Blatt Mitarbeiter: Überschrift der Spalte -> Feld in der App.
// Gelesen wird nach der Überschrift, die Reihenfolge der Spalten ist egal.
// Fehlt eine Überschrift oder steht sie doppelt da, hat niemand dieses Recht.
var RECHTE = {
  'Darf Anfangsbestand': 'darfAnfangsbestand',
  'Darf Lagerort': 'darfStammdaten',
  'Darf Einlagern': 'darfEinlagern',
  'Darf Auslagern': 'darfAuslagern',
  'Darf Artikel': 'darfMaterial',
  'Admin': 'admin'
};

/**
 * Blatt Mitarbeiter: Überschriften und Zeilen, in einem Zug gelesen, damit beides zusammenpasst.
 * Fest sind nur A Name und B PIN, alles andere wird nach der Überschrift gesucht.
 */
function mitarbeiterBlatt_() {
  var sh = blatt_(BLATT.MITARBEITER);
  var werte = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getDisplayValues();
  var kopf = werte[0].map(function (k) { return String(k).trim().toLowerCase(); });
  /** Spalte zu einer Überschrift, -1 wenn sie fehlt oder doppelt dasteht. */
  function spalte(titel) {
    var sp = kopf.indexOf(titel.toLowerCase());
    return kopf.lastIndexOf(titel.toLowerCase()) === sp ? sp : -1;
  }
  var aktiv = spalte('Aktiv');
  if (aktiv < 0) throw new Error('Im Blatt Mitarbeiter muss die Überschrift „Aktiv“ genau einmal stehen.');
  return {
    spalte: spalte,
    aktive: werte.slice(1).filter(function (r) { return r[0].trim() && istJa_(r[aktiv]); })
  };
}

/** Prüft Name, PIN und Aktiv und liefert die Rechte. */
function mitarbeiterPruefen_(name, pin) {
  var blatt = mitarbeiterBlatt_();
  var r = blatt.aktive.filter(function (z) { return z[0].trim() === String(name).trim(); })[0];
  if (!r || r[1].trim() !== String(pin).trim()) throw new Error('Name oder PIN ist falsch.');
  var ma = { name: r[0].trim() };
  Object.keys(RECHTE).forEach(function (titel) {
    var sp = blatt.spalte(titel);
    ma[RECHTE[titel]] = sp >= 0 && istJa_(r[sp]);
  });
  return ma;
}

/** Zahl lesen: "12,5", "12.5" und mit Tausenderpunkt "1.350" oder "1.350,5". */
function zahl_(v) {
  var t = String(v == null ? '' : v).trim();
  if (/^[1-9]\d{0,2}(\.\d{3})+(,\d+)?$/.test(t)) t = t.replace(/\./g, '');
  return Number(t.replace(',', '.')) || 0;
}

/** Kilo-Angabe als Schlüssel, z. B. "12" oder "12.5". */
function kgKey_(v) {
  var n = Math.round(zahl_(v) * 10) / 10;
  return n ? String(n) : '';
}

/** Letzter Teil des Bestand-Schlüssels, siehe bestandMap_. */
function typKey_(einheit, kg, saecke) {
  if (einheit === 'Anbruchsack') return 'anbruch|' + kgKey_(kg);
  if (einheit === 'Anbruchpalette') return 'anbruchpalette|' + rund_(zahl_(kg)) + '|' + zahl_(saecke);
  if (einheit === 'Octabin') return 'voll|' + (rund_(zahl_(kg)) || '');
  return 'voll|';
}

/**
 * Bestand als Objekt. Schlüssel: Lagerplatz|Materialnummer|Typ|Kilo
 * Typ ist "voll" (Palette oder voller Sack), "anbruch" (Anbruchsack mit Kilo)
 * oder "anbruchpalette" (Kilo, dahinter noch |Säcke). Bei Octabins steht hinter "voll" das Gewicht
 * des einzelnen Octabins (Spalte L, sonst das beim Artikel), leer = nicht bekannt.
 */
function bestandMap_() {
  var map = {}, gewicht = null;
  zeilen_(BLATT.BUCHUNGEN, SP_SAECKE).forEach(function (r) {
    var aktion = r[3], platz = r[5], mat = r[6];
    // Auslagern zieht ab, alles andere (Einlagern, Anfangsbestand, Storno) zählt mit Vorzeichen dazu
    var menge = zahl_(r[7]);
    var kg = r[11];
    if (r[8] === 'Octabin' && !kg) {
      if (!gewicht) { gewicht = {}; getStammdaten().artikel.forEach(function (a) { gewicht[a.nr] = a.gewicht; }); }
      kg = String(gewicht[mat] || '').replace('.', ',');
    }
    var key = platz + '|' + mat + '|' + typKey_(r[8], kg, r[SP_SAECKE - 1]);
    map[key] = (map[key] || 0) + (aktion === 'Auslagern' ? -menge : menge);
  });
  return map;
}

/** z. B. "1 Sack", "mit 44 Säcken". */
function saeckeText_(n) { return n + (n === 1 ? ' Sack' : ' Säcken'); }

/**
 * Einzelne Säcke auslagern: welche Paletten dafür ab- und angebrochen werden.
 * Passt eine Anbruchpalette genau, wird sie genommen. Sonst zuerst von den Anbruchpaletten (kleinste zuerst),
 * dann wird eine volle Palette angebrochen; der Rest bleibt als Anbruchpalette stehen.
 * e = { menge, kg, anbruchPal }: volle Paletten, deren Kilo, Anbruchpaletten [{ saecke, kg }]
 * Ergebnis: { raus: [{ voll, saecke, kg }], rest: { saecke, kg } oder null, kg, genau, voll } oder { fehler }
 */
function entnahme_(e, n, proPalette) {
  var genau = e.anbruchPal.filter(function (p) { return p.saecke === n; })[0];
  if (genau) return { raus: [{ voll: false, saecke: n, kg: genau.kg }], rest: null, kg: genau.kg, genau: true, voll: false };
  if (proPalette && n >= proPalette) return { fehler: 'Eine volle Palette hat ' + proPalette + ' Säcke. Volle Paletten bitte über „Volle Palette“ auslagern.' };
  var da = e.anbruchPal.reduce(function (s, p) { return s + p.saecke; }, 0);
  if (n > da && e.menge > 0 && !(proPalette && e.kg)) return { fehler: 'Bei diesem Artikel fehlt noch, wie viele Säcke auf einer Palette sind. Bitte zuerst beim Artikel eintragen.' };
  if (n > da + e.menge * proPalette) return { fehler: da ? 'Dort sind nur ' + da + (da === 1 ? ' Sack.' : ' Säcke.') : 'Davon liegt dort nichts.' };
  var raus = [], rest = null, offen = n, angebrochen = false;
  e.anbruchPal.slice().sort(function (x, y) { return x.saecke - y.saecke || x.kg - y.kg; }).forEach(function (p) {
    if (offen > 0) nimm(p.saecke, p.kg, false);
  });
  if (offen > 0) { angebrochen = true; nimm(proPalette, rund_(e.kg / e.menge), true); }
  function nimm(saecke, kg, voll) {
    raus.push({ voll: voll, saecke: saecke, kg: kg });
    if (saecke > offen) rest = { saecke: saecke - offen, kg: rund_(kg * (saecke - offen) / saecke) };
    offen = Math.max(0, offen - saecke);
  }
  var summe = raus.reduce(function (s, p) { return s + p.kg; }, 0) - (rest ? rest.kg : 0);
  return { raus: raus, rest: rest, kg: rund_(summe), genau: false, voll: angebrochen };
}

/**
 * Einzelne Säcke einlagern: zuerst Anbruchpaletten auffüllen (die vollste zuerst), volle werden zur vollen Palette,
 * der Rest wird eine neue Anbruchpalette. Ohne Säcke pro Palette lässt sich nichts auffüllen.
 * Ergebnis: { weg: [{ saecke, kg }] bisherige Anbruchpaletten, voll, vollKg: neue volle Paletten, rest: { saecke, kg } oder null }
 */
function zugang_(e, n, proPalette, sackKg) {
  var offen = n, weg = [], voll = 0, vollKg = 0, rest = null;
  e.anbruchPal.filter(function (p) { return p.saecke < proPalette; })
    .sort(function (x, y) { return y.saecke - x.saecke || y.kg - x.kg; }).forEach(function (p) {
      if (!offen) return;
      var dazu = Math.min(offen, proPalette - p.saecke), kg = p.kg + dazu * sackKg;
      weg.push(p);
      offen -= dazu;
      if (p.saecke + dazu === proPalette) { voll++; vollKg += kg; } else rest = { saecke: p.saecke + dazu, kg: rund_(kg) };
    });
  if (proPalette && offen >= proPalette) {
    var ganze = Math.floor(offen / proPalette);
    voll += ganze;
    vollKg += ganze * proPalette * sackKg;
    offen -= ganze * proPalette;
  }
  if (offen) rest = { saecke: offen, kg: rund_(offen * sackKg) };
  return { weg: weg, voll: voll, vollKg: rund_(vollKg), rest: rest };
}

/** Kilo pro Palette/Octabin oder Stück pro Palette (Kartonagen). 0 = nicht eingetragen oder Einzelsäcke. */
function proEinheit_(art) {
  if (!art || art.einheit === 'Sack') return 0;
  return (art.verpackung === 'Kartonagen' ? art.saecke : art.gewicht) || 0;
}

function spalteWert_(art) { return art.verpackung === 'Kartonagen' ? SP_STUECK : SP_KILO; }

function rund_(n) { return Math.round(n * 100) / 100; }

/** z. B. "2.700 kg" oder "6.000 Stück", leer bei 0. */
function wertText_(art, n) {
  if (!n) return '';
  var t = String(rund_(Math.abs(n))).split('.');
  return (n < 0 ? '-' : '') + t[0].replace(/\B(?=(\d{3})+$)/g, '.') + (t[1] ? ',' + t[1] : '') + (art.verpackung === 'Kartonagen' ? ' Stück' : ' kg');
}

/**
 * Kilo bzw. Stück je Lagerplatz|Artikel, ohne Einzelsäcke, Octabins und Anbruchpaletten: { n, wert, ohne }
 * (Octabins haben ein eigenes Gewicht je Stück, siehe bestandMap_.)
 * n = Paletten, wert = Kilo oder Stück, ohne = davon ohne Angabe.
 * Buchungen ohne gespeicherten Wert zählen mit der jetzigen Angabe beim Artikel.
 */
function wertMap_(artikel) {
  var sh = blatt_(BLATT.BUCHUNGEN);
  var last = sh.getLastRow();
  var map = {};
  if (last < 2) return map;
  var proArt = {};
  artikel.forEach(function (a) { proArt[a.nr] = a; });
  var texte = sh.getRange(2, 1, last - 1, 9).getDisplayValues();
  var werte = sh.getRange(2, SP_KILO, last - 1, 2).getValues();
  texte.forEach(function (r, i) {
    var a = proArt[r[6]];
    if (r[0].trim() === '' || !a || a.einheit === 'Sack' || a.einheit === 'Octabin' || r[8] !== a.einheit) return;
    var e = map[r[5] + '|' + r[6]] || (map[r[5] + '|' + r[6]] = { n: 0, wert: 0, nWert: 0 });
    var menge = zahl_(r[7]) * (r[3] === 'Auslagern' ? -1 : 1);
    var w = werte[i][spalteWert_(a) - SP_KILO];
    if (w === '' && proEinheit_(a)) w = menge * proEinheit_(a);
    e.n += menge;
    if (w !== '') { e.wert += Number(w); e.nWert += menge; }
  });
  Object.keys(map).forEach(function (k) {
    var e = map[k];
    e.ohne = Math.min(Math.max(e.n - e.nWert, 0), Math.max(e.n, 0));
    // Mehr ohne Angabe ausgelagert als eingelagert: anteilig
    if (e.nWert > e.n && e.n > 0) e.wert = e.wert * e.n / e.nWert;
    e.wert = rund_(e.wert);
  });
  return map;
}

/**
 * Trägt bei Buchungen dieses Artikels ohne Kilo/Stück den Wert nach (pro Palette bzw. Octabin).
 * So bleiben sie richtig, auch wenn die Angabe beim Artikel später geändert wird. Nur innerhalb der Sperre aufrufen.
 */
function wertNachtragen_(art, pro) {
  var sh = blatt_(BLATT.BUCHUNGEN);
  var last = sh.getLastRow();
  if (!pro || art.einheit === 'Sack' || last < 2) return;
  var bereich = sh.getRange(2, spalteWert_(art), last - 1, 1);
  var werte = bereich.getValues(), neu = false;
  sh.getRange(2, 1, last - 1, 9).getDisplayValues().forEach(function (r, i) {
    if (r[6] !== art.nr || r[8] !== art.einheit || r[0].trim() === '' || werte[i][0] !== '') return;
    werte[i][0] = rund_(zahl_(r[7]) * (r[3] === 'Auslagern' ? -1 : 1) * pro);
    neu = true;
  });
  if (neu && art.einheit === 'Octabin') {
    var einzeln = sh.getRange(2, 12, last - 1, 1), kg = einzeln.getValues();
    sh.getRange(2, 1, last - 1, 9).getDisplayValues().forEach(function (r, i) {
      if (r[6] === art.nr && r[8] === 'Octabin' && r[0].trim() !== '' && kg[i][0] === '') kg[i][0] = pro;
    });
    einzeln.setValues(kg);
  }
  if (neu) { bereich.setValues(werte); SpreadsheetApp.flush(); }
}

// ---------- Aufrufe aus der App ----------

/** Stammdaten für die Dropdowns (ohne PINs). */
function getStammdaten() {
  var plaetze = zeilen_(BLATT.LAGERPLAETZE, 4)
    .filter(function (r) { return istJa_(r[3]); })
    .map(function (r) { return { code: r[0].trim(), name: r[1].trim(), lager: platzVon_(r[2]) }; });
  // Blatt Artikel (Material): A Artikel (Bezeichnung / Materialnummer), B Lager, C Einheit (Formel), D Aktiv, E Sackgewicht (kg),
  // F Verpackung, G Säcke pro Palette (Formel H / E), H Gewicht pro Palette/Octabin (kg), I Interne Materialnummer
  // Blatt Artikel (Kartonagen): A Artikel, B Stück pro Palette, C Aktiv, D Interne Materialnummer
  // In beiden Blättern dazu die Spalte „Mindestbestand“ (nach Überschrift): Kilo, bei Einzelsäcken Säcke, bei Kartonagen Paletten
  var mk = gibtEs_(BLATT.KARTONAGEN) ? mindestSpalte_(BLATT.KARTONAGEN) : 0, mm = mindestSpalte_(artikelBlatt_(''));
  var kartons = !gibtEs_(BLATT.KARTONAGEN) ? [] : zeilen_(BLATT.KARTONAGEN, Math.max(3, mk))
    .filter(function (r) { return istJa_(r[2]); })
    .map(function (r) {
      var text = r[0].trim();
      return { nr: text, name: text, lager: 'Verpackung', einheit: 'Palette', verpackung: 'Kartonagen', sackKg: 0, saecke: zahl_(r[1]), gewicht: 0, mindest: mk ? zahl_(r[mk - 1]) : 0 };
    });
  var artikel = zeilen_(artikelBlatt_(''), Math.max(8, mm))
    .filter(function (r) { return istJa_(r[3]); })
    .map(function (r) {
      var lager = platzArt_(r[1]);
      var text = r[0].trim();
      var verp = r[5].trim();
      if (!Object.prototype.hasOwnProperty.call(VERPACKUNG, verp)) verp = '';
      var einheit = verp ? VERPACKUNG[verp].einheit : r[2].trim() || (lager === 'Farbenlager' ? 'Sack' : 'Palette');
      var sackKg = zahl_(r[4]) || (einheit === 'Sack' ? 25 : 0), saecke = zahl_(r[6]), gewicht = zahl_(r[7]);
      // Direkt in der Tabelle nur eins von beiden eingetragen: das andere ausrechnen
      if (verp === 'Säcke auf Palette' && sackKg) {
        if (!gewicht) gewicht = rund_(saecke * sackKg);
        else if (!saecke && Math.abs(gewicht / sackKg - Math.round(gewicht / sackKg)) < 0.0001) saecke = Math.round(gewicht / sackKg);
      }
      return {
        nr: text, name: text, lager: lager, einheit: einheit, verpackung: verp,
        sackKg: sackKg, saecke: saecke, gewicht: gewicht, mindest: mm ? zahl_(r[mm - 1]) : 0
      };
    })
    // Steht ein Name in beiden Blättern, gilt das Blatt Kartonagen
    .filter(function (a) { return !kartons.some(function (k) { return k.nr === a.nr; }); })
    .concat(kartons);
  var mitarbeiter = mitarbeiterBlatt_().aktive
    .map(function (r) { return r[0].trim(); });
  return { plaetze: plaetze, artikel: artikel, mitarbeiter: mitarbeiter };
}

/** Rechte des Mitarbeiters, dazu die Namen (ohne Adressen), an die eine E-Mail gehen kann. */
function login(name, pin) {
  var ma = mitarbeiterPruefen_(name, pin);
  ma.buero = bueroListe_().map(function (b) { return b.name; });
  return ma;
}

/**
 * Aktueller Bestand als Liste, sortiert nach Lagerplatz.
 * Jeder Eintrag: { platz, nr, name, lager, einheit, menge, anbruch: [kg, kg, ...], kg, stueck, ohne }
 * octabins = [{ kg, n }] nach Gewicht, kg 0 = ohne Gewicht
 * anbruchPal = Anbruchpaletten [{ saecke, kg }], ihre Kilo sind in kg nicht enthalten
 * kg = Kilo der vollen Paletten/Octabins, stueck = Stück der Kartonagen, ohne = Paletten/Octabins ohne diese Angabe
 */
function getBestand() {
  var map = bestandMap_();
  var artikel = {};
  var alle = getStammdaten().artikel;
  alle.forEach(function (a) { artikel[a.nr] = a; });
  var werte = wertMap_(alle);
  var info = {};
  zeilen_(BLATT.BUCHUNGEN, 7).forEach(function (r) { info[r[5] + '|' + r[6]] = { lager: r[4], bez: r[6] }; });
  var liste = {};
  Object.keys(map).forEach(function (k) {
    if (map[k] <= 0) return;
    var t = k.split('|'), id = t[0] + '|' + t[1];
    var a = artikel[t[1]] || {};
    var e = liste[id] || (liste[id] = {
      platz: t[0], nr: t[1], name: a.name || info[id].bez, lager: a.lager || info[id].lager,
      einheit: a.einheit || (info[id].lager === 'Farbenlager' ? 'Sack' : 'Palette'), menge: 0, anbruch: [], anbruchPal: [], octabins: [], kg: 0, stueck: 0, ohne: 0
    });
    if (t[2] === 'anbruch') {
      for (var i = 0; i < map[k]; i++) e.anbruch.push(Number(t[3]));
    } else if (t[2] === 'anbruchpalette') {
      for (var j = 0; j < map[k]; j++) e.anbruchPal.push({ saecke: Number(t[4]), kg: Number(t[3]) });
    } else if (e.einheit === 'Octabin') {
      var je = Number(t[3]) || 0;
      e.menge += map[k];
      e.octabins.push({ kg: je, n: map[k] });
      e.kg = rund_(e.kg + je * map[k]);
      if (!je) e.ohne += map[k];
    } else {
      e.menge += map[k];
      var w = werte[id];
      if (w) { e[a.verpackung === 'Kartonagen' ? 'stueck' : 'kg'] = w.wert; e.ohne = w.ohne; }
    }
  });
  return Object.keys(liste).map(function (id) {
    liste[id].anbruch.sort(function (x, y) { return y - x; });
    liste[id].anbruchPal.sort(function (x, y) { return y.saecke - x.saecke || y.kg - x.kg; });
    liste[id].octabins.sort(function (x, y) { return y.kg - x.kg; });
    return liste[id];
  }).sort(function (a, b) { return (a.platz + a.nr).localeCompare(b.platz + b.nr, 'de', { numeric: true }); });
}

/** Wer im Verlauf vorkommt (Auswahl für den Filter), alphabetisch. */
function getVerlaufNamen() {
  var da = {};
  zeilen_(BLATT.BUCHUNGEN, 2).forEach(function (r) { var n = String(r[1]).trim(); if (n) da[n] = true; });
  return Object.keys(da).sort(function (a, b) { return a.localeCompare(b, 'de'); });
}

/**
 * Die letzten Buchungen (neueste zuerst), mit Zeilennummer und Storno-Vermerk.
 * wer = nur Buchungen dieses Mitarbeiters (auch Stornos, die er gemacht hat), leer = alle.
 */
function getLetzteBuchungen(anzahl, wer) {
  var sh = blatt_(BLATT.BUCHUNGEN);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var gesucht = Math.max(anzahl || 15, 1);
  // Mehr Zeilen lesen, weil eine Buchung einzelner Säcke aus mehreren Zeilen besteht
  var n = wer ? last - 1 : Math.min(last - 1, gesucht * 4);   // für einen Mitarbeiter alles durchsuchen
  var start = last - n + 1;
  var werte = sh.getRange(start, 1, n, SP_STORNO_ZU).getDisplayValues();
  var summen = sh.getRange(start, SP_KILO, n, 5).getValues();
  var out = [];
  var dazu = {}, weg = {};   // Kilo der weiteren Zeilen einer Buchung und was ein Anfangsbestand entfernt hat
  for (var i = werte.length - 1; i >= 0 && out.length < gesucht; i--) {
    var r = werte[i];
    if (String(r[0]).trim() === '' || (wer && String(r[1]).trim() !== wer)) continue;
    var zu = summen[i][SP_GEHOERT_ZU - SP_KILO], einzeln = summen[i][SP_EINZELN - SP_KILO];
    if (zu !== '') {
      dazu[zu] = (dazu[zu] || 0) + Number(summen[i][0]);
      if (r[3] === 'Anfangsbestand') { weg[zu] = weg[zu] || {}; weg[zu][r[8]] = (weg[zu][r[8]] || 0) - zahl_(r[7]); }
      continue;
    }
    if (einzeln !== '') {
      r[7] = String(einzeln);
      r[8] = Math.abs(einzeln) === 1 ? 'Sack' : 'Säcke';
      summen[i][2] = '';
    }
    if (dazu[start + i]) summen[i][0] = rund_(Number(summen[i][0]) + dazu[start + i]);
    out.push({
      zeile: start + i, zeit: r[0], wer: r[1], aktion: r[3], platz: r[5], nr: r[6], name: r[6],
      menge: r[7], einheit: r[8], verw: r[10], kg: r[8] === 'Anbruchsack' ? r[11] : '', kgGes: summen[i][0], stueckGes: summen[i][1], saecke: summen[i][2], weg: weg[start + i] || null,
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
 * Octabin: daten.kg = Gewicht pro Octabin, leer = das beim Artikel eingetragene. Ausgelagert werden Octabins mit genau diesem Gewicht.
 * Anfangsbestand in vollen Einheiten setzt den Artikel auf dem Platz ganz neu: Anbruchpaletten, Anbruchsäcke und
 * Octabins mit anderem Gewicht fallen weg (eigene Zeilen mit Minus, "Gehört zu Zeile").
 * Einzelne Säcke (nur Säcke auf Palette): daten.anbruchPalette = true, daten.saecke = Anzahl. Einlagern füllt
 * zuerst Anbruchpaletten auf (zugang_), Auslagern nimmt sie von einer Anbruchpalette oder bricht eine volle an (entnahme_).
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
  var pal = !!daten.anbruchPalette;
  var menge = pal ? 1 : Number(daten.menge);
  var istAnf = aktion === 'Anfangsbestand';
  if (Math.floor(menge) !== menge || menge < 0 || (!istAnf && menge === 0)) {
    throw new Error(istAnf ? 'Bitte eine ganze Menge ab 0 eingeben.' : 'Menge muss größer als 0 sein.');
  }
  // Seit 22.12.2026 freiwillig, die App fragt es nicht mehr ab (Spalte K bleibt für alte Buchungen)
  var verw = String(daten.verwendung || '').trim().slice(0, 80);

  var stamm = getStammdaten();
  var platz = stamm.plaetze.filter(function (p) { return p.code === daten.platz; })[0];
  if (!platz) throw new Error('Lagerplatz nicht gefunden.');
  var art = stamm.artikel.filter(function (a) { return a.nr === daten.nr; })[0];
  if (!art) throw new Error('Artikel nicht gefunden.');
  if (!platzPasst_(platz.lager, art.lager)) {
    throw new Error(art.name + ' gehört auf einen ' + platzName_(art.lager === 'Verpackung' ? 'Lager' : art.lager) + ', ' + platz.code + ' ist ein ' + platzName_(platz.lager) + '.');
  }

  var anbruch = !!daten.anbruch && !pal;
  var kg = '';
  if (anbruch) {
    if (art.einheit !== 'Sack') throw new Error('Anbruchsäcke gibt es nur bei Sackware.');
    kg = kgKey_(String(daten.kg));
    var voll = art.sackKg || 25;
    if (!kg || Number(kg) <= 0 || Number(kg) >= voll) throw new Error('Bitte die Kilo des Anbruchsacks eingeben (mehr als 0 und unter ' + String(voll).replace('.', ',') + ').');
  }
  var saecke = 0;
  if (pal) {
    if (art.verpackung !== 'Säcke auf Palette') throw new Error('Anbruchpaletten gibt es nur bei Säcken auf Palette.');
    saecke = Number(daten.saecke);
    if (!(saecke >= 1 && saecke <= 1000) || Math.floor(saecke) !== saecke) throw new Error('Bitte die Zahl der Säcke eingeben (ganze Zahl ab 1).');
    if (aktion !== 'Auslagern') {
      if (!art.sackKg) throw new Error('Bei ' + art.name + ' fehlt noch das Sackgewicht.');
      if (istAnf && art.saecke && saecke >= art.saecke) throw new Error('Eine volle Palette ' + art.name + ' hat ' + art.saecke + ' Säcke. Auf einer Anbruchpalette müssen es weniger sein.');
      kg = String(rund_(saecke * art.sackKg));
    }
  }
  var okt = art.einheit === 'Octabin';
  if (okt) {
    var eingabe = String(daten.kg == null ? '' : daten.kg).trim();
    var je = eingabe ? rund_(zahl_(eingabe)) : art.gewicht;
    if (eingabe && !(je > 0 && je <= 5000)) throw new Error('Das Gewicht pro Octabin muss über 0 und höchstens 5.000 kg sein.');
    kg = je ? String(je) : '';
  }
  var einheit = pal ? 'Anbruchpalette' : anbruch ? 'Anbruchsack' : art.einheit;
  var was = anbruch ? (menge === 1 ? 'Anbruchsack ' : 'Anbruchsäcke ') + kg.replace('.', ',') + ' kg' : einheitText_(menge, art.einheit);

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    // Der Platz könnte gerade auf einem anderen Handy geändert worden sein
    var platzRow = zeileVon_(BLATT.LAGERPLAETZE, platz.code);
    if (!platzRow) throw new Error('Lagerplatz ' + platz.code + ' gibt es nicht mehr. Bitte die App neu öffnen.');
    if (!platzPasst_(platzLager_(platzRow), art.lager)) throw new Error('Lagerplatz ' + platz.code + ' wurde gerade geändert. Bitte die App neu öffnen.');
    var imWeg = aktion === 'Auslagern' ? '' : andereArt_(platz.code, art.lager);
    if (imWeg) throw new Error(imWeg);
    var stand = bestandMap_(), basis = platz.code + '|' + art.nr + '|';
    if (pal && aktion === 'Auslagern') return saeckeAuslagern_(ma, daten, platz, art, saecke);
    if (pal && aktion === 'Einlagern') return saeckeEinlagern_(ma, daten, platz, art, saecke);
    var key = basis + (pal ? 'anbruchpalette|' + kg + '|' + saecke : anbruch ? 'anbruch|' + kg : 'voll|' + (okt ? kg : ''));
    var vorher = stand[key] || 0;
    if (pal && istAnf && vorher) throw new Error('Diese Anbruchpalette ist auf ' + platz.code + ' schon erfasst. Weitere Säcke bitte mit „Einlagern“ buchen.');
    var pro = proEinheit_(art);
    wertNachtragen_(art, pro);
    if (okt) pro = Number(kg);
    var alt = wertMap_([art])[platz.code + '|' + art.nr] || { wert: 0, ohne: 0 };
    // Anfangsbestand setzt den Bestand auf genau diesen Wert: gebucht wird die Differenz.
    var buchMenge = istAnf ? menge - vorher : menge;
    if (aktion === 'Auslagern' && menge > vorher) {
      throw new Error(anbruch
        ? 'Auf ' + platz.code + ' gibt es ' + (vorher ? 'nur ' + vorher : 'keinen') + ' Anbruchsack ' + art.name + ' mit ' + kg.replace('.', ',') + ' kg.'
        : okt ? 'Auf ' + platz.code + ' gibt es ' + (vorher ? 'nur ' + vorher + ' ' + einheitText_(vorher, 'Octabin') : 'kein Octabin') + ' ' + art.name + (kg ? ' mit ' + wertText_(art, Number(kg)) : ' ohne Gewicht') + '.'
        : 'Auf ' + platz.code + ' sind nur ' + vorher + ' ' + einheitText_(vorher, art.einheit) + ' ' + art.name + '.');
    }
    var sh = blatt_(BLATT.BUCHUNGEN);
    var row = sh.getLastRow() + 1;
    sh.getRange(row, 6, 1, 2).setNumberFormat('@');   // Platz und Artikel als Text, auch "1"
    // Blatt Buchungen: A Zeit, B Mitarbeiter, C Gerät, D Aktion, E Lager, F Lagerplatz,
    // G Artikel, H Menge, I Einheit, J Bestandsänderung (Formel), K Verwendung, L Kilo
    sh.getRange(row, 1, 1, 9).setValues([[
      new Date(), ma.name, String(daten.geraet || '').slice(0, 40), aktion,
      art.lager, platz.code, art.name, buchMenge, einheit
    ]]);
    if (verw) sh.getRange(row, 11).setValue(verw);
    if (anbruch || pal || (okt && kg)) sh.getRange(row, 12).setValue(Number(kg));
    if (pal) {
      sh.getRange(row, SP_KILO).setValue(Number(kg));
      sh.getRange(row, SP_SAECKE).setValue(saecke);
    }
    // Kilo bzw. Stück dieser Buchung. Abgang: Anteil an dem, was dort liegt (nicht das jetzige Gewicht beim Artikel)
    var wert = '';
    if (art.einheit !== 'Sack' && !pal) {
      if (okt) wert = kg ? rund_((aktion === 'Auslagern' ? -menge : buchMenge) * Number(kg)) : '';
      else if (aktion === 'Auslagern') wert = alt.ohne || !alt.wert ? '' : menge === vorher ? -alt.wert : -rund_(alt.wert * menge / vorher);
      else if (pro) wert = rund_(menge * pro - (istAnf ? alt.wert : 0));
      if (wert !== '') sh.getRange(row, spalteWert_(art)).setValue(wert);
    }
    var entfernt = istAnf && !pal && !anbruch ? andereEntfernen_(stand, basis, key) : [];
    if (entfernt.length) gruppeSchreiben_(ma, daten.geraet, aktion, art.lager, platz.code, art.name, entfernt, '', row);
    SpreadsheetApp.flush();
    var wertDanach = wert === '' || alt.ohne ? '' : wertText_(art, alt.wert + wert);
    var wertHier = wert === '' ? '' : wertText_(art, istAnf ? menge * pro : Math.abs(wert));
    if (wertHier) wertHier = ' (' + wertHier + ')';
    var nachher = istAnf ? menge : vorher + (aktion === 'Auslagern' ? -menge : menge);
    if (pal) {
      return { ok: true, rest: '', text: aktion + ': Anbruchpalette mit ' + saeckeText_(saecke) + ' (' + wertText_(art, Number(kg)) + ') ' + art.name + ' auf ' + platz.code };
    }
    if (okt) {
      // Alle Octabins dieses Artikels auf dem Platz, auch die mit anderem Gewicht
      stand[key] = nachher;
      var zahl = 0, summe = 0, unklar = false;
      Object.keys(stand).forEach(function (k) {
        if (k.indexOf(basis + 'voll|') !== 0 || !stand[k]) return;
        var g = Number(k.slice((basis + 'voll|').length));
        zahl += stand[k]; summe += stand[k] * g; if (!g) unklar = true;
      });
      nachher = zahl;
      wertDanach = unklar ? '' : wertText_(art, summe);
    }
    return {
      ok: true,
      text: istAnf
        ? 'Bestand ' + art.name + ' auf ' + platz.code + ' auf ' + menge + ' ' + was + wertHier + ' gesetzt (vorher ' + vorher + ')' + entferntText_(entfernt)
        : aktion + ': ' + menge + ' ' + was + wertHier + ' ' + art.name + ' auf ' + platz.code,
      rest: anbruch ? '' : 'Neuer Bestand: ' + nachher + ' ' + einheitText_(nachher, art.einheit) + (wertDanach ? ', ' + wertDanach : '')
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Anfangsbestand: Zeilen, die alles andere dieses Artikels auf dem Platz (basis) entfernen, also alles außer key.
 * Nimmt es auch aus stand heraus.
 */
function andereEntfernen_(stand, basis, key) {
  return Object.keys(stand).filter(function (k) { return k.indexOf(basis) === 0 && k !== key && stand[k] > 0; }).map(function (k) {
    var t = k.slice(basis.length).split('|'), n = stand[k], kg = Number(t[1]) || 0;
    stand[k] = 0;
    return {
      menge: -n, einheit: t[0] === 'anbruch' ? 'Anbruchsack' : t[0] === 'anbruchpalette' ? 'Anbruchpalette' : 'Octabin',
      kg: kg || '', kilo: t[0] === 'anbruch' || !kg ? '' : -rund_(n * kg), saecke: t[2] ? Number(t[2]) : ''
    };
  });
}

/** z. B. ". Entfernt: 1 Anbruchpalette" */
function entferntText_(zeilen) {
  if (!zeilen.length) return '';
  var n = zeilen.reduce(function (s, z) { return s - z.menge; }, 0), e = zeilen[0].einheit;
  return '. Entfernt: ' + n + ' ' + (n === 1 ? e : { Anbruchsack: 'Anbruchsäcke', Anbruchpalette: 'Anbruchpaletten', Octabin: 'Octabins' }[e]) + (e === 'Octabin' ? ' mit anderem Gewicht' : '');
}

/** Einzelne Säcke einlagern (siehe zugang_). Nur innerhalb der Sperre aufrufen. */
function saeckeEinlagern_(ma, daten, platz, art, n) {
  wertNachtragen_(art, proEinheit_(art));
  var e = getBestand().filter(function (b) { return b.platz === platz.code && b.nr === art.nr; })[0] || { anbruchPal: [] };
  var plan = zugang_(e, n, art.saecke, art.sackKg);
  var zeilen = plan.weg.map(function (p) { return { menge: -1, einheit: 'Anbruchpalette', kg: p.kg, kilo: -p.kg, saecke: p.saecke }; });
  if (plan.voll) zeilen.push({ menge: plan.voll, einheit: 'Palette', kilo: plan.vollKg });
  if (plan.rest) zeilen.push({ menge: 1, einheit: 'Anbruchpalette', kg: plan.rest.kg, kilo: plan.rest.kg, saecke: plan.rest.saecke });
  var neu = !plan.weg.length && !plan.voll;   // nichts aufzufüllen: einfach eine neue Anbruchpalette
  gruppeSchreiben_(ma, daten.geraet, 'Einlagern', art.lager, platz.code, art.name, zeilen, neu ? '' : n);
  var kg = ' (' + wertText_(art, rund_(n * art.sackKg)) + ') ' + art.name + ' auf ' + platz.code;
  if (neu) return { ok: true, rest: '', text: 'Einlagern: Anbruchpalette mit ' + saeckeText_(n) + kg };
  var rest = [];
  if (plan.voll) rest.push(plan.voll === 1 ? 'Eine Palette ist jetzt voll' : plan.voll + ' Paletten sind jetzt voll');
  if (plan.rest) rest.push('Anbruchpalette mit ' + saeckeText_(plan.rest.saecke));
  return { ok: true, text: 'Einlagern: ' + n + (n === 1 ? ' Sack' : ' Säcke') + kg, rest: rest.join(', ') };
}

/** Einzelne Säcke auslagern (siehe entnahme_). Nur innerhalb der Sperre aufrufen. */
function saeckeAuslagern_(ma, daten, platz, art, n) {
  wertNachtragen_(art, proEinheit_(art));
  var e = getBestand().filter(function (b) { return b.platz === platz.code && b.nr === art.nr; })[0] || { menge: 0, kg: 0, anbruchPal: [] };
  var plan = entnahme_(e, n, art.saecke);
  if (plan.fehler) throw new Error(plan.fehler);
  var zeilen = plan.raus.map(function (p) {
    return p.voll ? { menge: 1, einheit: 'Palette', kilo: -p.kg } : { menge: 1, einheit: 'Anbruchpalette', kg: p.kg, kilo: -p.kg, saecke: p.saecke };
  });
  if (plan.rest) zeilen.push({ menge: -1, einheit: 'Anbruchpalette', kg: plan.rest.kg, kilo: plan.rest.kg, saecke: plan.rest.saecke });
  gruppeSchreiben_(ma, daten.geraet, 'Auslagern', art.lager, platz.code, art.name, zeilen, plan.genau ? '' : n);
  if (plan.genau) return { ok: true, rest: '', text: 'Auslagern: Anbruchpalette mit ' + saeckeText_(n) + ' (' + wertText_(art, plan.kg) + ') ' + art.name + ' von ' + platz.code };
  return {
    ok: true,
    text: 'Auslagern: ' + n + (n === 1 ? ' Sack' : ' Säcke') + ' (' + wertText_(art, plan.kg) + ') ' + art.name + ' von ' + platz.code,
    rest: plan.rest ? 'Rest: Anbruchpalette mit ' + saeckeText_(plan.rest.saecke) : ''
  };
}

/**
 * Schreibt zusammengehörige Buchungszeilen: [{ menge, einheit, kg, kilo, saecke }]. einzeln = Zahl der einzelnen Säcke
 * (mit Vorzeichen beim Storno), leer = eine normale Zeile. zu = Zeile, zu der alle gehören (sonst zur ersten). Liefert die Nummer der ersten Zeile. Nur innerhalb der Sperre aufrufen.
 */
function gruppeSchreiben_(ma, geraet, aktion, lager, platzCode, artikel, zeilen, einzeln, zu) {
  var sh = blatt_(BLATT.BUCHUNGEN);
  var erste = sh.getLastRow() + 1, zeit = new Date();
  sh.getRange(erste, 6, zeilen.length, 2).setNumberFormat('@');   // Platz und Artikel als Text, auch "1"
  sh.getRange(erste, 1, zeilen.length, 9).setValues(zeilen.map(function (z) {
    return [zeit, ma.name, String(geraet || '').slice(0, 40), aktion, lager, platzCode, artikel, z.menge, z.einheit];
  }));
  sh.getRange(erste, 12, zeilen.length, 1).setValues(zeilen.map(function (z) { return [z.kg == null ? '' : z.kg]; }));
  sh.getRange(erste, SP_KILO, zeilen.length, 5).setValues(zeilen.map(function (z, i) {
    return [z.kilo, '', z.saecke == null ? '' : z.saecke, i ? '' : einzeln, zu || (i ? erste : '')];
  }));
  SpreadsheetApp.flush();
  return erste;
}

/** Storno für einzelne Säcke und für einen Anfangsbestand, der anderes entfernt hat: alle Zeilen der Buchung zusammen zurücknehmen. Nur innerhalb der Sperre aufrufen. */
function saeckeStornieren_(ma, daten, zeile) {
  var sh = blatt_(BLATT.BUCHUNGEN);
  var alle = sh.getRange(zeile, 1, Math.min(sh.getLastRow() - zeile + 1, 50), SP_GEHOERT_ZU).getValues();
  var teile = alle.filter(function (r, i) { return i === 0 || Number(r[SP_GEHOERT_ZU - 1]) === zeile; });
  var r0 = teile[0], platz = String(r0[5]).trim();
  var platzRow = zeileVon_(BLATT.LAGERPLAETZE, platz);
  if (platzRow && !platzPasst_(platzLager_(platzRow), String(r0[4]))) throw new Error('Storno nicht möglich: Auf ' + platz + ' wird inzwischen andere Ware gelagert.');
  var imWeg = andereArt_(platz, String(r0[4]));
  if (imWeg) throw new Error('Storno nicht möglich: ' + imWeg);
  var aktion = String(r0[3]), stand = bestandMap_();
  var art = getStammdaten().artikel.filter(function (a) { return a.nr === String(r0[6]); })[0];
  var alt = art && wertMap_([art])[platz + '|' + r0[6]];
  var zurueck = teile.map(function (r) {
    var gegen = aktion === 'Auslagern' ? Number(r[7]) : -Number(r[7]) || 0, pal = String(r[8]) === 'Anbruchpalette';
    var z = { menge: gegen, einheit: r[8], kg: r[11], kilo: r[SP_KILO - 1] === '' ? '' : -Number(r[SP_KILO - 1]), saecke: r[SP_SAECKE - 1] };
    if (gegen > 0) return z;   // kommt beim Storno zurück
    var da = stand[platz + '|' + r[6] + '|' + typKey_(String(r[8]), r[11] || (String(r[8]) === 'Octabin' && art ? art.gewicht : ''), r[SP_SAECKE - 1])] || 0;
    if (da + gegen < 0) {
      throw new Error('Storno nicht möglich: ' + (pal ? 'Die Anbruchpalette mit ' + saeckeText_(Number(r[SP_SAECKE - 1])) + ' steht' : String(r[8]) === 'Palette' ? 'Die volle Palette steht' : 'Der Bestand ist') + ' nicht mehr so auf ' + platz + '. Bitte zuerst die späteren Buchungen stornieren.');
    }
    if (String(r[8]) === 'Palette' && da + gegen === 0 && alt && !alt.ohne) z.kilo = -alt.wert;   // keine volle Palette mehr da, also auch kein Rest
    return z;
  });
  var n = r0[SP_EINZELN - 1] === '' ? '' : Number(r0[SP_EINZELN - 1]);
  var row = gruppeSchreiben_(ma, daten.geraet, 'Storno', r0[4], r0[5], r0[6], zurueck, n === '' ? '' : aktion === 'Auslagern' ? n : -n);
  sh.getRange(row, SP_STORNO_ZU).setValue(zeile);
  sh.getRange(zeile, SP_STORNO_VON, 1, 2).setValues([[ma.name, new Date()]]);
  SpreadsheetApp.flush();
  return { ok: true, text: 'Storniert: ' + aktion + ' ' + (n === '' ? r0[7] + ' ' + r0[8] + ' ' : n + (n === 1 ? ' Sack ' : ' Säcke ')) + r0[6] + ' auf ' + platz };
}

/**
 * Legt einen neuen Lagerplatz an oder ändert Name und Beschreibung (nur mit "Darf Lagerort" = ja, Spalte E im Blatt Mitarbeiter).
 * alt = Code des vorhandenen Platzes beim Ändern, sonst leer. Die Beschreibung ist freiwillig.
 * Was dort gelagert wird, lässt sich nur bei leeren Plätzen ändern.
 * Beim Umbenennen wird der Platz auch in allen Buchungen umbenannt, damit Bestand und Verlauf mitziehen.
 * daten: { name, pin, typ: 'Lagerplatz', alt, code, bezeichnung, lager: 'Lager'|'Farbenlager' }
 */
function anlegen(daten) {
  var ma = mitarbeiterPruefen_(daten.name, daten.pin);
  if (daten.typ !== 'Lagerplatz') throw new Error('Diese App-Version ist veraltet. Bitte die App schließen und neu öffnen.');
  if (!ma.darfStammdaten) throw new Error('Du darfst keine Lagerplätze anlegen oder ändern.');
  var alt = String(daten.alt || '').trim();
  var code = String(daten.code || '').trim() || alt;
  var bez = String(daten.bezeichnung || '').trim();
  var lager = platzVon_(daten.lager || '');
  if (!code) throw new Error('Bitte einen Lagerplatz eingeben.');
  if (!(alt && !lager) && ['Lager', 'Farbenlager'].indexOf(lager) < 0) throw new Error('Bitte wählen, was dort gelagert wird.');
  if (code.length > 80 || bez.length > 80) throw new Error('Eingabe ist zu lang.');
  if (code !== alt && code.indexOf('|') >= 0) throw new Error('Das Zeichen | ist im Namen nicht erlaubt.');

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = blatt_(BLATT.LAGERPLAETZE);
    var row = zeileVon_(BLATT.LAGERPLAETZE, code);
    if (alt) {
      var altRow = zeileVon_(BLATT.LAGERPLAETZE, alt);
      if (!altRow) throw new Error('Lagerplatz ' + alt + ' nicht gefunden.');
      if (row && row !== altRow) throw new Error('Lagerplatz ' + code + ' gibt es schon.');
      if (lager && lager !== platzLager_(altRow)) {
        var map = bestandMap_();
        if (Object.keys(map).some(function (k) { return map[k] > 0 && k.split('|')[0] === alt; })) {
          throw new Error('Auf ' + alt + ' liegt noch Ware. Was dort gelagert wird, lässt sich erst ändern, wenn der Platz leer ist.');
        }
        sh.getRange(altRow, 3).setValue(platzName_(lager));
      }
      if (code !== alt) {
        platzUmbenennen_(alt, code);
        sh.getRange(altRow, 1).setNumberFormat('@').setValue(code);
      }
      sh.getRange(altRow, 2).setValue(bez);
    } else {
      if (row) throw new Error('Lagerplatz ' + code + ' gibt es schon.');
      row = sh.getLastRow() + 1;
      sh.getRange(row, 1).setNumberFormat('@');
      sh.getRange(row, 1, 1, 4).setValues([[code, bez, platzName_(lager), 'ja']]);
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  if (alt && code !== alt) return { ok: true, text: 'Lagerplatz ' + alt + ' heißt jetzt ' + code + (bez ? ' (' + bez + ')' : '') };
  return { ok: true, text: 'Lagerplatz ' + code + (bez ? ' (' + bez + ')' : '') + (alt ? ' geändert' : ' angelegt') };
}

/** Was auf dem Platz in dieser Zeile gelagert wird (interner Name), direkt aus der Tabelle. */
function platzLager_(row) {
  return platzVon_(blatt_(BLATT.LAGERPLAETZE).getRange(row, 3, 1, 1).getDisplayValues()[0][0]);
}

/** Schreibt in allen Buchungen den Platz alt auf neu um (Spalte F). Nur innerhalb der Sperre aufrufen. */
function platzUmbenennen_(alt, neu) {
  var sh = blatt_(BLATT.BUCHUNGEN);
  var last = sh.getLastRow();
  if (last < 2) return;
  var zellen = [];
  sh.getRange(2, 6, last - 1, 1).getDisplayValues().forEach(function (r, i) {
    var p = r[0].trim();
    // Buchungen eines früher gelöschten Platzes würden sich sonst untrennbar mit diesem mischen
    if (p !== alt && p.toLowerCase() === neu.toLowerCase()) throw new Error('Der Name ' + neu + ' kommt schon in alten Buchungen vor. Bitte einen anderen Namen nehmen.');
    if (p === alt) zellen.push('F' + (i + 2));
  });
  if (zellen.length) sh.getRangeList(zellen).setNumberFormat('@').setValue(neu);
}

/** Zeilennummer eines Eintrags in Spalte A (Groß/Klein egal), 0 = nicht vorhanden. */
function zeileVon_(blattName, wert) {
  var sh = blatt_(blattName);
  var last = sh.getLastRow();
  if (last < 2) return 0;
  var werte = sh.getRange(2, 1, last - 1, 1).getDisplayValues();
  for (var i = 0; i < werte.length; i++) {
    if (werte[i][0].trim().toLowerCase() === wert.toLowerCase()) return i + 2;
  }
  return 0;
}

/** Prüft die Gewichtsangaben und liefert { sackKg, saecke, gewicht }, leere Felder als ''. */
function gewichte_(daten) {
  var verp = daten.verpackung;
  var sackKg = zahl_(daten.sackKg), saecke = zahl_(daten.saecke), gewicht = zahl_(daten.gewicht);
  var hatGewicht = String(daten.gewicht == null ? '' : daten.gewicht).trim() !== '';
  if (verp === 'Säcke auf Palette' || verp === 'Einzelsäcke') {
    if (!(sackKg > 0 && sackKg <= 1500)) throw new Error('Bitte ein Sackgewicht in kg eingeben.');
  }
  if (verp === 'Einzelsäcke') return { sackKg: sackKg, saecke: '', gewicht: '' };
  if (verp === 'Säcke auf Palette') {
    // Einer der beiden Werte genügt, der andere wird ausgerechnet
    if (!saecke && gewicht) saecke = gewicht / sackKg;
    if (!gewicht && saecke) gewicht = Math.round(saecke * sackKg * 100) / 100;
    var ganz = Math.round(saecke);
    if (!(ganz >= 1) || Math.abs(saecke - ganz) >= 0.0001) throw new Error('Säcke pro Palette muss eine ganze Zahl ab 1 sein. Bitte die Gewichte prüfen.');
    if (Math.abs(ganz * sackKg - gewicht) > 0.01) throw new Error('Säcke, Sackgewicht und Palettengewicht passen nicht zusammen.');
    if (gewicht > 5000) throw new Error('Das Gewicht darf höchstens 5.000 kg sein.');
    return { sackKg: sackKg, saecke: ganz, gewicht: gewicht };
  }
  if (verp === 'Kartonagen') {
    // Statt Gewicht eine freiwillige Stückzahl pro Palette
    if (String(daten.saecke == null ? '' : daten.saecke).trim() === '') return { sackKg: '', saecke: '', gewicht: '' };
    if (!(saecke >= 1 && saecke <= 100000) || Math.floor(saecke) !== saecke) throw new Error('Die Stückzahl muss eine ganze Zahl ab 1 sein.');
    return { sackKg: '', saecke: saecke, gewicht: '' };
  }
  // Octabin: Gewicht ist freiwillig
  if (hatGewicht && !(gewicht > 0 && gewicht <= 5000)) throw new Error('Das Gewicht muss über 0 und höchstens 5.000 kg sein.');
  return { sackKg: '', saecke: '', gewicht: hatGewicht ? gewicht : '' };
}

/**
 * Legt Material an oder ändert es (nur mit "Darf Artikel" = ja).
 * daten: { name, pin, alt, material, verpackung, sackKg, saecke, gewicht, mindest }
 * alt = Name des vorhandenen Materials beim Ändern, sonst leer. Der Name selbst bleibt beim
 * Ändern gleich, weil die Buchungen darüber zugeordnet sind.
 */
function materialSpeichern(daten) {
  var ma = mitarbeiterPruefen_(daten.name, daten.pin);
  if (!ma.darfMaterial) throw new Error('Du darfst keine Artikel anlegen oder ändern.');
  var alt = String(daten.alt || '').trim();
  var material = alt || String(daten.material || '').trim();
  if (!material) throw new Error('Bitte den Artikel eingeben (Bezeichnung / Materialnummer).');
  if (material.length > 80) throw new Error('Eingabe ist zu lang.');
  if (!alt && material.indexOf('|') >= 0) throw new Error('Das Zeichen | ist im Namen nicht erlaubt.');
  if (!Object.prototype.hasOwnProperty.call(VERPACKUNG, daten.verpackung)) throw new Error('Bitte eine Verpackung wählen.');
  var art = VERPACKUNG[daten.verpackung];
  var g = gewichte_(daten), mindest = mindestWert_(daten);

  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    // Kartonagen stehen in einem eigenen Blatt: Name in beiden suchen
    var ziel = artikelBlatt_(daten.verpackung), blattAlt = artikelBlatt_('Kartonagen');
    var row = zeileVon_(blattAlt, material);
    if (!row) { blattAlt = artikelBlatt_(''); row = zeileVon_(blattAlt, material); }
    var sh = blatt_(ziel), hinweis = '', nummer = '', altZeile = 0;
    var mSpalte = mindestSpalte_(ziel);
    if (mindest && !mSpalte) throw new Error('Im Blatt ' + ziel + ' fehlt die Spalte „Mindestbestand“.');
    if (!alt && row) throw new Error('Artikel ' + material + ' gibt es schon.');
    if (alt) {
      if (!row) throw new Error('Artikel ' + material + ' nicht gefunden.');
      var vorher = getStammdaten().artikel.filter(function (a) { return a.nr === material; })[0];
      if (!vorher) throw new Error('Artikel ' + material + ' ist nicht aktiv.');
      // Liegt noch Bestand im Lager, dürfen Einheit und Platzart nicht wechseln.
      // Ausnahme: altes Material ohne eingetragene Verpackung darf die Platzart einmal nachtragen.
      var wechsel = vorher.einheit !== art.einheit || (vorher.verpackung !== '' && vorher.verpackung !== daten.verpackung);
      if (wechsel) {
        var map = bestandMap_();
        var liegt = Object.keys(map).some(function (k) { return map[k] > 0 && k.split('|')[1] === material; });
        if (liegt) throw new Error('Von ' + material + ' liegt noch Bestand im Lager. Die Verpackung lässt sich erst ändern, wenn er ausgelagert ist.');
      }
      // Buchungen ohne Kilo/Stück jetzt festschreiben: mit der alten Angabe, oder erstmals mit der neuen
      var jetzt = { nr: material, einheit: art.einheit, verpackung: daten.verpackung, saecke: g.saecke, gewicht: g.gewicht };
      var proAlt = wechsel ? 0 : proEinheit_(vorher), proNeu = proEinheit_(jetzt);
      wertNachtragen_(jetzt, proAlt || proNeu);
      var stand = bestandMap_();
      if (proAlt && proNeu !== proAlt && Object.keys(stand).some(function (k) { return stand[k] > 0 && k.split('|')[1] === material; })) {
        hinweis = '. Was schon im Lager liegt, behält die alte Angabe';
      }
      // Andere Einheit und kein neuer Wert von der App: der alte Mindestbestand würde nicht mehr stimmen
      if (mindest === undefined && mindestEinheit_(vorher.verpackung) !== mindestEinheit_(daten.verpackung)) mindest = '';
      if (blattAlt !== ziel) {
        // Wechsel zwischen Material und Kartonagen: ins andere Blatt umziehen, interne Materialnummer mitnehmen
        nummer = blatt_(blattAlt).getRange(row, blattAlt === BLATT.KARTONAGEN ? 4 : 9, 1, 1).getDisplayValues()[0][0];
        altZeile = row;
      }
    }
    var inKartons = ziel === BLATT.KARTONAGEN;
    if (!alt || altZeile) {
      row = freieZeile_(sh);
      sh.getRange(row, 1).setNumberFormat('@');
      sh.getRange(row, 1).setValue(material);
      sh.getRange(row, inKartons ? 3 : 4).setValue('ja');
      if (nummer) {
        sh.getRange(row, inKartons ? 4 : 9).setNumberFormat('@');
        sh.getRange(row, inKartons ? 4 : 9).setValue(nummer);
      }
    }
    if (inKartons) {
      sh.getRange(row, 2).setValue(g.saecke);
    } else {
      // Spalte C (Einheit) ist eine Formel und bleibt unberührt, ebenso G (Säcke pro Palette), wenn dort die Formel steht
      sh.getRange(row, 2).setValue(platzName_(art.lager));
      sh.getRange(row, 5, 1, 2).setValues([[g.sackKg, daten.verpackung]]);
      if (!sh.getRange(1, 7).getFormula()) sh.getRange(row, 7).setValue(g.saecke);
      sh.getRange(row, 8).setValue(g.gewicht);
    }
    if (mSpalte && mindest !== undefined) sh.getRange(row, mSpalte).setValue(mindest);
    if (altZeile) blatt_(blattAlt).deleteRow(altZeile);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return { ok: true, text: 'Artikel ' + material + (alt ? ' geändert' : ' angelegt') + hinweis };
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
    var art = getStammdaten().artikel.filter(function (a) { return a.nr === String(sh.getRange(zeile, 7, 1, 1).getDisplayValues()[0][0]); })[0];
    if (art) wertNachtragen_(art, proEinheit_(art));
    var r = sh.getRange(zeile, 1, 1, SP_GEHOERT_ZU).getValues()[0];
    var aktion = String(r[3]);
    if (!aktion) throw new Error('Buchung nicht gefunden.');
    if (aktion === 'Storno') throw new Error('Ein Storno kann nicht storniert werden.');
    if (String(r[SP_STORNO_VON - 1]).trim()) throw new Error('Diese Buchung ist schon storniert.');
    if (String(r[1]).trim() !== ma.name && !ma.admin) throw new Error('Fremde Buchungen darf nur der Admin stornieren.');
    if (r[SP_GEHOERT_ZU - 1] !== '') throw new Error('Diese Zeile gehört zu einer anderen Buchung. Bitte die ganze Buchung stornieren.');
    var mehr = zeile < sh.getLastRow() && Number(sh.getRange(zeile + 1, SP_GEHOERT_ZU).getValues()[0][0]) === zeile;
    if (r[SP_EINZELN - 1] !== '' || mehr) return saeckeStornieren_(ma, daten, zeile);
    var menge = zahl_(r[7]);
    var wirkung = aktion === 'Auslagern' ? -menge : menge;
    var gegen = -wirkung;
    var anbruch = String(r[8]) === 'Anbruchsack';
    var pal = String(r[8]) === 'Anbruchpalette';
    var kg = anbruch ? kgKey_(r[11]) : pal || String(r[8]) === 'Octabin' ? r[11] : '';
    var key = r[5] + '|' + r[6] + '|' + typKey_(String(r[8]), r[11], r[SP_SAECKE - 1]);
    var vorher = bestandMap_()[key] || 0;
    if (vorher + gegen < 0) {
      throw new Error('Storno nicht möglich: Auf ' + r[5] + ' sind nur noch ' + vorher + ' vorhanden.');
    }
    var alt = art && wertMap_([art])[r[5] + '|' + r[6]];
    // Storno einer Auslagerung bringt Ware zurück: nur, wenn der Platz noch für diese Ware da ist
    var platzRow = zeileVon_(BLATT.LAGERPLAETZE, String(r[5]).trim());
    if (gegen > 0 && platzRow && !platzPasst_(platzLager_(platzRow), String(r[4]))) {
      throw new Error('Storno nicht möglich: Auf ' + r[5] + ' wird inzwischen andere Ware gelagert.');
    }
    var imWeg = gegen > 0 ? andereArt_(String(r[5]).trim(), art ? art.lager : String(r[4])) : '';
    if (imWeg) throw new Error('Storno nicht möglich: ' + imWeg);
    var row = sh.getLastRow() + 1;
    sh.getRange(row, 6, 1, 2).setNumberFormat('@');   // Platz und Artikel als Text, auch "1"
    sh.getRange(row, 1, 1, 9).setValues([[
      new Date(), ma.name, String(daten.geraet || '').slice(0, 40), 'Storno',
      r[4], r[5], r[6], gegen, r[8]
    ]]);
    if (kg !== '') sh.getRange(row, 12).setValue(Number(kg));
    if (pal) sh.getRange(row, SP_SAECKE).setValue(r[SP_SAECKE - 1]);
    // Kilo bzw. Stück genau zurücknehmen. Wird der Platz dabei leer, bleibt auch kein Rest stehen
    [SP_KILO, SP_STUECK].forEach(function (sp) {
      if (r[sp - 1] === '') return;
      var leer = !pal && alt && sp === spalteWert_(art) && vorher + gegen === 0 && !alt.ohne;
      sh.getRange(row, sp).setValue(leer ? -alt.wert : -Number(r[sp - 1]));
    });
    sh.getRange(row, SP_STORNO_ZU).setValue(zeile);
    sh.getRange(zeile, SP_STORNO_VON, 1, 2).setValues([[ma.name, new Date()]]);
    SpreadsheetApp.flush();
    return { ok: true, text: 'Storniert: ' + aktion + ' ' + r[7] + ' ' + r[8] + ' ' + r[6] + ' auf ' + r[5] };
  } finally {
    lock.releaseLock();
  }
}

// ---------- E-Mail bei Mindestbestand ----------

/**
 * Einmal im Editor ausführen, bevor diese Version bereitgestellt wird: Google fragt dann nach der Erlaubnis, E-Mails zu senden.
 * Ohne diese Erlaubnis startet die Web-App nicht. Es wird dabei keine E-Mail verschickt.
 */
function mailErlauben() {
  console.log('Erlaubnis ist da. Heute noch möglich: ' + MailApp.getRemainingDailyQuota() + ' E-Mails.');
}

/** Blatt „E-Mail Büro“: A Name, B E-Mail-Adresse, C Aktiv (leer zählt als ja). Fehlt das Blatt, gibt es keine Empfänger. */
function bueroListe_() {
  if (!gibtEs_(BLATT.BUERO)) return [];
  return zeilen_(BLATT.BUERO, 3)
    .filter(function (r) { return r[1].trim() && (!r[2].trim() || istJa_(r[2])); })
    .map(function (r) { return { name: r[0].trim(), mail: r[1].trim() }; });
}

/** Blatt „E-Mail Büro“, Spalte E ab Zeile 2: Wen man bei Rückfragen anruft, je Zeile einer, z. B. „Kurzwahl 12 (Name)“. */
function rueckfragen_() {
  var sh = blatt_(BLATT.BUERO), last = sh.getLastRow();
  return last < 2 ? [] : sh.getRange(2, 5, last - 1, 1).getDisplayValues()
    .map(function (r) { return r[0].trim(); }).filter(function (t) { return t; });
}

function mindestText_(verpackung, n) {
  return n.toLocaleString('de-DE', { maximumFractionDigits: 2 }) + ' ' + ({ Paletten: n === 1 ? 'Palette' : 'Paletten', 'Säcke': n === 1 ? 'Sack' : 'Säcke' }[mindestEinheit_(verpackung)] || 'kg');
}

/**
 * daten: { name, pin, nr (Artikel), empfaenger: [Namen aus dem Blatt „E-Mail Büro“], senden }
 * senden = false liefert nur die Vorschau. Verschickt wird über das Google-Konto, unter dem die Web-App läuft.
 */
function mailBuero(daten) {
  var ma = mitarbeiterPruefen_(daten.name, daten.pin);
  var art = getStammdaten().artikel.filter(function (a) { return a.nr === daten.nr; })[0];
  if (!art) throw new Error('Artikel nicht gefunden.');
  if (!(art.mindest > 0)) throw new Error('Für ' + art.name + ' ist kein Mindestbestand eingetragen.');
  var wahl = Array.isArray(daten.empfaenger) ? daten.empfaenger.map(String) : [];
  var an = bueroListe_().filter(function (b) { return wahl.indexOf(b.name) >= 0; });
  if (!an.length) throw new Error('Bitte mindestens einen Empfänger ankreuzen.');

  // Bestand aller Plätze zusammen, gezählt wie in der App (Anbruchpaletten zählen, angebrochene Farbsäcke nicht)
  var inKilo = mindestEinheit_(art.verpackung) === 'kg', gesamt = 0, plaetze = [];
  getBestand().filter(function (e) { return e.nr === art.nr; }).forEach(function (e) {
    if (inKilo && e.ohne) throw new Error('Von ' + art.name + ' liegt Ware ohne Gewicht im Lager, der Vergleich mit dem Mindestbestand geht nicht.');
    var n = !inKilo ? e.menge : rund_(e.kg + e.anbruchPal.reduce(function (s, p) { return s + p.kg; }, 0));
    if (!n) return;
    gesamt = rund_(gesamt + n);
    plaetze.push({ platz: e.platz, text: mindestText_(art.verpackung, n) });
  });
  if (gesamt > art.mindest) throw new Error('Von ' + art.name + ' ist inzwischen wieder genug da (' + mindestText_(art.verpackung, gesamt) + ').');
  var tz = Session.getScriptTimeZone(), jetzt = new Date();
  var d = {
    name: art.name, unter: gesamt < art.mindest, gesamt: gesamt ? mindestText_(art.verpackung, gesamt) : 'nichts mehr da',
    min: mindestText_(art.verpackung, art.mindest), fehlt: mindestText_(art.verpackung, rund_(art.mindest - gesamt)), plaetze: plaetze, rueckfragen: rueckfragen_(),
    wer: ma.name, datum: Utilities.formatDate(jetzt, tz, 'dd.MM.yyyy'), zeit: Utilities.formatDate(jetzt, tz, 'HH:mm')
  };
  var namen = an.map(function (b) { return b.name; });
  if (daten.senden !== true) return { an: namen, betreff: mailBetreff_(d), html: mailHtml_(d) };
  MailApp.sendEmail({
    to: an.map(function (b) { return b.mail; }).join(','),
    subject: mailBetreff_(d), body: mailText_(d), htmlBody: mailHtml_(d), name: MAIL_ABSENDER
  });
  return { ok: true, text: 'E-Mail gesendet an ' + namen.join(', ') };
}

/** Inhalt der E-Mail (gleich in index.html und Code.gs). d = { name, min, gesamt, fehlt, unter, plaetze: [{ platz, text }], rueckfragen: [Text], wer, datum, zeit }, Mengen als fertiger Text */
var MAIL_ABSENDER = 'Materiallager / Kartonlager';
function mailBetreff_(d) { return MAIL_ABSENDER + ': ' + d.name + (d.unter ? ' unter Mindestbestand' : ' auf Mindestbestand'); }
function mailZeilen_(d) {
  return [['Artikel', d.name], ['Bestand gesamt', d.gesamt], ['Mindestbestand', d.min]]
    .concat(d.unter ? [['Es fehlen', d.fehlt]] : [])
    .concat([['Lagerplatz', d.plaetze.map(function (p) { return p.platz + ': ' + p.text; }).join('\n') || 'nirgends mehr']]);
}
function mailSatz_(d) { return 'im Materiallager / Kartonlager ist ein Artikel ' + (d.unter ? 'unter' : 'auf') + ' den Mindestbestand gefallen:'; }
function mailFuss_(d) { return 'Gemeldet von ' + d.wer + ' am ' + d.datum + ' um ' + d.zeit + ' Uhr'; }
function mailHinweis_(d) { return 'Bitte auf diese E-Mail nicht antworten.' + (d.rueckfragen.length ? ' Rückfragen bitte ausschließlich über 3CX, Telefon ' + d.rueckfragen.join(', alternativ ') + '.' : ''); }
function mailText_(d) {
  return mailHinweis_(d) + '\n\nHallo,\n' + mailSatz_(d) + '\nStand: ' + d.datum + '\n\n' +
    mailZeilen_(d).map(function (z) { return z[0] + ': ' + z[1].replace(/\n/g, ', '); }).join('\n') + '\n\n' + mailFuss_(d);
}
function mailHtml_(d) {
  function e(t) { return String(t).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }).replace(/\n/g, '<br>'); }
  var stil = { 'Artikel': 'font-weight:bold', 'Bestand gesamt': 'font-weight:bold;color:' + (d.unter ? '#c62828' : '#b85c00'), 'Es fehlen': 'font-weight:bold' };
  return '<div style="font-family:Arial,Helvetica,sans-serif;font-size:15px;line-height:1.4;color:#222;max-width:560px">' +
    '<div style="background:#fff3cd;border:2px solid #c49b2d;border-radius:6px;padding:10px 12px;margin:0 0 16px;font-weight:bold">' + e(mailHinweis_(d)) + '</div>' +
    '<div style="margin:0 0 8px">Hallo,</div><div style="margin:0 0 12px">' + e(mailSatz_(d)) + '<br><span style="color:#555">Stand: ' + e(d.datum) + '</span></div>' +
    '<table style="border-collapse:collapse;margin:0 0 16px">' + mailZeilen_(d).map(function (z) {
      return '<tr><td style="padding:6px 16px 6px 0;color:#555;vertical-align:top;white-space:nowrap">' + e(z[0]) + '</td><td style="padding:6px 0;' + (stil[z[0]] || '') + '">' + e(z[1]) + '</td></tr>';
    }).join('') + '</table><div style="color:#555;font-size:13px">' + e(mailFuss_(d)) + '</div></div>';
}
