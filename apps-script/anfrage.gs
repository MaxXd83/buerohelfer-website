/**
 * Anfrageformular buerohelfer.com → Google Tabelle + Benachrichtigung per Mail.
 *
 * Einrichtung (einmalig):
 *   1. Google Tabelle "Website-Anfragen" anlegen.
 *   2. Erweiterungen → Apps Script, diesen Code komplett einfügen, speichern.
 *   3. Oben die Funktion "einrichten" wählen → Ausführen → Berechtigungen bestätigen.
 *      (Merkt sich die Tabelle und schickt eine Bestätigungsmail.)
 *   4. Bereitstellen → Neue Bereitstellung → Typ "Web-App"
 *        Ausführen als: Ich   ·   Zugriff: Jeder
 *      Bei Code-Änderungen: Bereitstellungen verwalten → Bearbeiten → Version "Neue Version".
 *
 * Es werden KEINE Mails an Absender verschickt, nur eine Benachrichtigung an den Inhaber.
 */

var BLATT = 'Anfragen';
var KOPF = ['Eingang', 'Kontaktweg', 'Erreichbarkeit', 'Name', 'Betrieb', 'Telefon', 'E-Mail', 'Nachricht', 'Status'];
var MAX_LAENGE = 1000;
var MIN_DAUER_MS = 3000;          // schneller ausgefüllt = Bot
var MAX_PRO_STUNDE = 30;          // Schutz vor Massen-Einsendungen
var AUFBEWAHRUNG_TAGE = 183;      // ca. 6 Monate, siehe Datenschutzerklärung

// Einmal im Editor ausführen: merkt sich die Tabelle (im Web-App-Aufruf gibt es keine "aktive" Tabelle),
// legt das Blatt an und holt alle Berechtigungen ein (Tabelle + Mail).
function einrichten() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Bitte das Skript über die Tabelle öffnen: Erweiterungen → Apps Script');
  PropertiesService.getScriptProperties().setProperty('TABELLE_ID', ss.getId());
  blattHolen();
  MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Anfrageformular eingerichtet',
    'Das Anfrageformular von buerohelfer.com ist jetzt mit dieser Tabelle verbunden:\n' + ss.getUrl());
}

function tabelle() {
  var id = PropertiesService.getScriptProperties().getProperty('TABELLE_ID');
  if (id) return SpreadsheetApp.openById(id);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Tabelle unbekannt: bitte einmal die Funktion "einrichten" ausführen');
  return ss;
}

function doGet() {
  return ContentService.createTextOutput('ok');
}

function doPost(e) {
  try {
    var p = (e && e.parameter) || {};

    // Spam-Schutz: Honeypot muss leer sein, Formular darf nicht in Sekundenbruchteilen ausgefüllt sein
    if (feld(p.firma_web)) return antwort(true);              // Bots nichts verraten
    var dauer = parseInt(p.dauer, 10);
    if (!(dauer >= MIN_DAUER_MS)) return antwort(false, 'zu_schnell');
    if (!unterLimit()) return antwort(false, 'limit');

    var a = {
      kontaktweg: feld(p.kontaktweg) === 'email' ? 'E-Mail' : 'Rückruf',
      erreichbarkeit: feld(p.erreichbarkeit),
      name: feld(p.name),
      betrieb: feld(p.betrieb),
      telefon: feld(p.telefon),
      email: feld(p.email),
      nachricht: feld(p.nachricht)
    };

    if (!a.name || !a.betrieb) return antwort(false, 'pflichtfelder');
    if (a.kontaktweg === 'Rückruf' && !/[0-9]{5,}/.test(a.telefon.replace(/\D/g, ''))) return antwort(false, 'telefon');
    if (a.kontaktweg === 'E-Mail' && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(a.email)) return antwort(false, 'email');
    if (a.email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(a.email)) a.email = '';
    if (a.kontaktweg === 'E-Mail') a.erreichbarkeit = '';

    var blatt = blattHolen();
    blatt.appendRow([
      new Date(), a.kontaktweg, sicher(a.erreichbarkeit), sicher(a.name), sicher(a.betrieb),
      sicher(a.telefon), sicher(a.email), sicher(a.nachricht), 'neu'
    ]);

    benachrichtigen(a);
    aufraeumen(blatt);
    return antwort(true);
  } catch (err) {
    console.error(err);
    return antwort(false, 'fehler: ' + String(err && err.message || err).slice(0, 200));
  }
}

function feld(v) {
  return String(v == null ? '' : v).trim().slice(0, MAX_LAENGE);
}

// Verhindert, dass Eingaben wie "=..." oder "+49..." als Formel in der Tabelle landen
function sicher(v) {
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function blattHolen() {
  var ss = tabelle();
  var blatt = ss.getSheetByName(BLATT);
  if (!blatt) {
    blatt = ss.insertSheet(BLATT);
    blatt.appendRow(KOPF);
    blatt.setFrozenRows(1);
    blatt.getRange(1, 1, 1, KOPF.length).setFontWeight('bold');
  }
  return blatt;
}

function unterLimit() {
  var cache = CacheService.getScriptCache();
  var key = 'anz_' + Utilities.formatDate(new Date(), 'Europe/Berlin', 'yyyyMMddHH');
  var n = parseInt(cache.get(key) || '0', 10) + 1;
  cache.put(key, String(n), 3700);
  return n <= MAX_PRO_STUNDE;
}

function benachrichtigen(a) {
  var an = Session.getEffectiveUser().getEmail();
  var betreff = 'Website-Anfrage: ' + a.kontaktweg + ' – ' + a.betrieb;
  var zeilen = [
    'Neue Anfrage über buerohelfer.com',
    '',
    'Gewünscht:      ' + (a.kontaktweg === 'Rückruf' ? 'Rückruf' + (a.erreichbarkeit ? ' (' + a.erreichbarkeit + ')' : '') : 'Antwort per E-Mail'),
    'Name:           ' + a.name,
    'Betrieb:        ' + a.betrieb,
    'Telefon:        ' + (a.telefon || '–'),
    'E-Mail:         ' + (a.email || '–'),
    '',
    'Nachricht:',
    a.nachricht || '–',
    '',
    'Alle Anfragen: ' + tabelle().getUrl()
  ];
  var opt = {};
  if (a.email) opt.replyTo = a.email;
  MailApp.sendEmail(an, betreff, zeilen.join('\n'), opt);
}

// Löscht Anfragen, die älter als AUFBEWAHRUNG_TAGE sind – außer der Status enthält "kunde" oder "behalten"
function aufraeumen(blatt) {
  var werte = blatt.getDataRange().getValues();
  var grenze = new Date(Date.now() - AUFBEWAHRUNG_TAGE * 24 * 3600 * 1000);
  for (var i = werte.length - 1; i >= 1; i--) {
    var datum = werte[i][0];
    var status = String(werte[i][8] || '').toLowerCase();
    if (datum instanceof Date && datum < grenze && status.indexOf('kunde') < 0 && status.indexOf('behalten') < 0) {
      blatt.deleteRow(i + 1);
    }
  }
}

function antwort(ok, grund) {
  var body = { ok: ok };
  if (grund) body.grund = grund;
  return ContentService.createTextOutput(JSON.stringify(body)).setMimeType(ContentService.MimeType.JSON);
}
