/**
 * Lager-App Meffle – Export (Schritt 4)
 * Fügt in der Tabelle ein Menü "Lager" hinzu. Die Dateien landen
 * im selben Drive-Ordner wie die Tabelle, mit Datum und Uhrzeit im Namen.
 * CSV: Semikolon getrennt, UTF-8 – öffnet sich direkt in deutschem Excel.
 */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Lager')
    .addItem('Buchungen als CSV exportieren', 'exportBuchungenCsv')
    .addItem('Bestand als CSV exportieren', 'exportBestandCsv')
    .addSeparator()
    .addItem('Ganze Tabelle als Excel-Datei (.xlsx)', 'exportExcel')
    .addToUi();
}

function exportOrdner_() {
  var file = DriveApp.getFileById(SpreadsheetApp.getActiveSpreadsheet().getId());
  var parents = file.getParents();
  return parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
}

function zeitstempel_() {
  return Utilities.formatDate(new Date(), 'Europe/Berlin', 'yyyy-MM-dd_HH-mm');
}

function csvFeld_(v) {
  var s = String(v == null ? '' : v);
  return /[";\n\r]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
}

function csvSpeichern_(name, zeilen) {
  var text = '\uFEFF' + zeilen.map(function (r) { return r.map(csvFeld_).join(';'); }).join('\r\n');
  var datei = exportOrdner_().createFile(name + '_' + zeitstempel_() + '.csv', text, 'text/csv');
  fertig_(datei);
}

function fertig_(datei) {
  var html = HtmlService.createHtmlOutput(
    '<p style="font-family:Arial">Gespeichert im Drive-Ordner:<br><b>' + datei.getName() + '</b></p>' +
    '<p style="font-family:Arial"><a href="' + datei.getUrl() + '" target="_blank">Datei öffnen</a></p>'
  ).setWidth(380).setHeight(140);
  SpreadsheetApp.getUi().showModalDialog(html, 'Export fertig');
}

function exportBuchungenCsv() {
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Buchungen');
  var werte = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 20).getDisplayValues();
  csvSpeichern_('Buchungen', werte.filter(function (r, i) { return i === 0 || r[0] !== ''; }));
}

function exportBestandCsv() {
  var kopf = [['Lagerplatz', 'Artikel', 'Einheit', 'Kilo', 'Lager', 'Bestand', 'Kilo gesamt', 'Stück gesamt', 'Säcke auf Anbruchpalette']];
  var daten = [];
  // Kilo gesamt / Stück gesamt bleiben leer, wenn beim Artikel (teilweise) nichts eingetragen ist
  function summe(b, n) { return n && !b.ohne ? String(n).replace('.', ',') : ''; }
  getBestand().forEach(function (b) {
    b.octabins.forEach(function (o) {
      var je = o.kg ? String(o.kg).replace('.', ',') : '';
      daten.push([b.platz, b.name, b.einheit, je, b.lager, o.n, o.kg ? String(Math.round(o.kg * o.n * 100) / 100).replace('.', ',') : '', '', '']);
    });
    if (b.menge > 0 && !b.octabins.length) daten.push([b.platz, b.name, b.einheit, '', b.lager, b.menge, summe(b, b.kg), summe(b, b.stueck), '']);
    b.anbruchPal.forEach(function (p) {
      var kg = String(p.kg).replace('.', ',');
      daten.push([b.platz, b.name, 'Anbruchpalette', kg, b.lager, 1, kg, '', p.saecke]);
    });
    b.anbruch.forEach(function (kg) {
      daten.push([b.platz, b.name, 'Anbruchsack', String(kg).replace('.', ','), b.lager, 1, '', '', '']);
    });
  });
  csvSpeichern_('Bestand', kopf.concat(daten));
}

function exportExcel() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx';
  var blob = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }
  }).getBlob().setName('Lagerverwaltung_' + zeitstempel_() + '.xlsx');
  fertig_(exportOrdner_().createFile(blob));
}
