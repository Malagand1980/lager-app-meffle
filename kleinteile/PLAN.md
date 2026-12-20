# Kleinteile Lager App Meffle – Plan

Stand: 20.12.2026

Die Kleinteile-App ist eine 1:1-Kopie der bestehenden Lager-App Meffle (Materiallager).
Wir bauen sie Schritt für Schritt zum Kleinteilelager um. Die Materiallager-App bleibt
dabei unverändert und läuft weiter.

## Wo liegt was?

| Teil | Materiallager (bestehend, bleibt) | Kleinteilelager (neu) |
|---|---|---|
| Oberfläche (PWA) | `/` im Repo → https://malagand1980.github.io/lager-app-meffle/ | `/kleinteile/` im Repo → https://malagand1980.github.io/lager-app-meffle/kleinteile/ |
| Server (Apps Script) | in der Tabelle „Lagerverwaltung Meffle (Prototyp)“ | `kleinteile/apps-script/Code.gs` und `Export.gs` (Kopie), kommt in eine **eigene** Tabelle |
| Daten | Google-Tabelle Materiallager | eigene Google-Tabelle „Kleinteilelager Meffle“ (noch anzulegen) |
| Anmeldung auf dem Handy | Speicher `lagerMeffle.v1` | eigener Speicher `kleinteileMeffle.v1` (beide Apps stören sich nicht) |
| Service Worker | Cache `lager-meffle-vNN` | Cache `kleinteile-meffle-vNN` |

`kleinteile/index.html` ist gleichzeitig die Datei „Index“ im Apps Script der neuen Tabelle
(wie bisher: beide Versionen immer gleich halten).

## Schritt 0 – Kopie (erledigt)

- Oberfläche, Manifest, Service Worker, Icons und Hintergrund nach `kleinteile/` kopiert.
- Namen geändert: Titel „Kleinteilelager“, App-Name „Kleinteile Lager Meffle“ (Kurzname „Kleinteile“).
- Server-Adresse (`API_URL`) ist **leer**, damit nichts versehentlich ins Materiallager gebucht wird.
  Bis Schritt 1 erledigt ist, funktioniert nur „Demo ausprobieren“.
- Code.gs und Export.gs aus dem Drive-Ordner „Lager-App Meffle“ nach `kleinteile/apps-script/` kopiert.
  Bitte prüfen, ob diese Drive-Kopie dem Stand im Apps Script entspricht (Code.gs in Drive ist vom 20.12., 01:01 Uhr).

## Schritt 1 – Eigene Tabelle und eigener Server (Marcel, ca. 10 Minuten)

1. Tabelle „Lagerverwaltung Meffle (Prototyp)“ öffnen > Datei > **Kopie erstellen**.
   Name: „Kleinteilelager Meffle“, Ordner: z. B. *Claude-Ablage > Eigene Apps > Kleinteile Lager Meffle*.
   Das gebundene Apps Script wird dabei mitkopiert.
2. In der Kopie: Reiter **Buchungen** ab Zeile 2 leeren (Kopfzeile und Formel in Spalte J behalten),
   Beispiel-Lagerplätze und -Artikel löschen (nur die Spalten „von Hand: ja“). Mitarbeiter prüfen.
3. Erweiterungen > Apps Script: Code.gs, Export.gs und Index durch die Dateien aus `kleinteile/` ersetzen.
4. **Bereitstellen > Neue Bereitstellung > Web-App**, „Ausführen als: Ich“, „Zugriff: Jeder“.
5. Die neue Web-App-URL an Claude geben. Claude trägt sie als `API_URL` in `kleinteile/index.html` ein.

## Schritt 2 – Lagerplätze für Kleinteile

Statt „Stellplatz (Paletten)“ und „Regalplatz (Farbenlager, Säcke)“ eine Lagerart mit Fächern.
Vorschlag: Code nach dem Muster **Regal-Ebene-Fach**, z. B. `R1-2-05` (Regal 1, Ebene 2, Fach 5),
dazu eine Bezeichnung. Offene Fragen: Wie sind die Regale/Schubladen/Kisten heute beschriftet?
Gibt es mehrere Bereiche (z. B. Werkstatt, Ersatzteile, Verbrauchsmaterial)?

Betrifft: Reiter Lagerplätze, `platzArt_()` in Code.gs, Formular „Neu“, Bestandsanzeige.

## Schritt 3 – Einheiten: Stück statt Paletten und Säcke

- Einheit je Artikel: Stück (Standard), evtl. auch Packung / Karton / Meter.
- Voller Sack / Anbruchsack mit Kilo-Feld entfällt komplett.
- Menge per − / + und direkt eintippbar (bei Kleinteilen oft größere Zahlen, z. B. 250 Schrauben).

Betrifft: Buchen-Reiter, `buchen()`, `bestandMap_()`, Spalte L (Kilo) in Buchungen, Bestand-Formeln.

## Schritt 4 – Artikel-Stammdaten

- Getrennte Felder **Artikelnummer** und **Bezeichnung** (heute ein Feld), evtl. Hersteller-/Lieferantennummer.
- **Mindestbestand** je Artikel (Grundlage für Schritt 5).
- Ein Artikel darf auf mehreren Plätzen liegen (wie bisher).

## Schritt 5 – Kleinteile-Funktionen (nach Bedarf)

- Warnung / Liste „unter Mindestbestand“ (Nachbestellliste), auch als CSV-Export.
- „Wofür?“: bleibt „Maschine [Zahl]“ oder freier Text / Auftragsnummer – zu klären.
- Barcode- oder QR-Code-Scan von Fach- und Artikeletiketten mit der Handykamera.
- Inventur-Modus: Fach für Fach den Ist-Bestand erfassen (heute: „Anfangsbestand“).

## Schritt 6 – Feinschliff

- Eigenes App-Symbol (damit man es auf dem Handy vom Materiallager unterscheiden kann) und evtl. Akzentfarbe.
- Demo-Daten auf Kleinteile umstellen.
- Export.gs: Spalten an die neue Struktur anpassen; CSV für Alpha Plus, sobald das Format bekannt ist.

## Hinweis

Der Service Worker der Materiallager-App löscht beim Aktualisieren alle fremden Caches auf
der Seite, also auch den der Kleinteile-App. Das stört nur die Offline-Anzeige der Kleinteile-App
kurzzeitig; bei der nächsten Änderung an der Materiallager-App kann man das mit einer Zeile beheben.
