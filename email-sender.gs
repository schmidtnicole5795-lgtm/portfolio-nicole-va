// ══════════════════════════════════════════════════════════════════
// Nicole Schmidt VA · Gmail-Massen-E-Mail via Google Sheets CRM
// ══════════════════════════════════════════════════════════════════
// Anleitung:
// 1. Google Sheet öffnen
// 2. Erweiterungen → Apps Script → Dieses Script einfügen
// 3. sendCampaign() einmalig manuell ausführen (zum Testen)
// 4. Danach: sendNewLeads() per Trigger automatisieren
// ══════════════════════════════════════════════════════════════════

// ── Einstellungen ────────────────────────────────────────────────
const CONFIG = {
  SHEET_NAME:    'CRM',          // Name des Tabellenblatts
  FROM_NAME:     'Nicole Schmidt · Virtuelle Assistenz',
  SUBJECT:       'Anfrage: Büroentlastung für {{Betrieb}}',
  DAILY_LIMIT:   80,             // Gmail-Tageslimit (Gratis: 100/Tag)
  TEST_MODE:     true,           // true = nur an dich senden, kein Sheet-Update
  TEST_EMAIL:    'schmidt.nicole5795@gmail.com',

  // Spalten (0-basiert: A=0, B=1, ...)
  COL: {
    NAME:         0,  // A: Ansprechpartner-Name (z.B. "Herr Müller")
    BETRIEB:      1,  // B: Firmenname
    EMAIL:        2,  // C: E-Mail-Adresse
    BRANCHE:      3,  // D: Branche (z.B. "Handwerk", "Praxis")
    STATUS:       4,  // E: Status (leer = neu, "Gesendet", "Antwort", "Abgesagt")
    GESENDET_AM:  5,  // F: Datum des Versands (wird automatisch gesetzt)
    NOTIZEN:      6,  // G: Notizen
  }
};

// ── Haupt-Funktion: alle neuen Leads anschreiben ─────────────────
function sendNewLeads() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) { Logger.log('Sheet "' + CONFIG.SHEET_NAME + '" nicht gefunden.'); return; }

  const rows = sheet.getDataRange().getValues();
  let sent = 0;

  for (let i = 1; i < rows.length; i++) { // Zeile 1 = Header überspringen
    if (sent >= CONFIG.DAILY_LIMIT) { Logger.log('Tageslimit erreicht.'); break; }

    const row    = rows[i];
    const status = (row[CONFIG.COL.STATUS] || '').trim().toLowerCase();
    const email  = (row[CONFIG.COL.EMAIL]  || '').trim();

    // Nur versenden wenn: Status leer ODER "neu" UND E-Mail vorhanden
    if ((status === '' || status === 'neu') && email) {
      const lead = {
        name:    row[CONFIG.COL.NAME]    || 'Inhaberin / Inhaber',
        betrieb: row[CONFIG.COL.BETRIEB] || 'Ihrem Betrieb',
        email:   email,
        branche: row[CONFIG.COL.BRANCHE] || '',
      };

      try {
        sendMail(lead);

        if (!CONFIG.TEST_MODE) {
          sheet.getRange(i + 1, CONFIG.COL.STATUS + 1).setValue('Gesendet');
          sheet.getRange(i + 1, CONFIG.COL.GESENDET_AM + 1).setValue(
            Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd.MM.yyyy HH:mm')
          );
        }

        sent++;
        Logger.log('✓ Gesendet an: ' + lead.email + ' (' + lead.betrieb + ')');
        Utilities.sleep(2000); // 2 Sekunden Pause zwischen E-Mails

      } catch (e) {
        Logger.log('✗ Fehler bei ' + lead.email + ': ' + e.message);
      }
    }
  }

  Logger.log('Fertig. ' + sent + ' E-Mail(s) versendet.');
}

// ── E-Mail versenden ─────────────────────────────────────────────
function sendMail(lead) {
  const to      = CONFIG.TEST_MODE ? CONFIG.TEST_EMAIL : lead.email;
  const subject = fillTemplate(CONFIG.SUBJECT, lead);
  const html    = fillTemplate(getHtmlTemplate(), lead);

  GmailApp.sendEmail(to, subject, '', {
    htmlBody: html,
    name:     CONFIG.FROM_NAME,
    replyTo:  'schmidt.nicole5795@gmail.com',
  });
}

// ── Platzhalter ersetzen ─────────────────────────────────────────
function fillTemplate(str, lead) {
  return str
    .replace(/\{\{Name\}\}/g,    lead.name)
    .replace(/\{\{Betrieb\}\}/g, lead.betrieb)
    .replace(/\{\{Branche\}\}/g, lead.branche || 'Ihrem Betrieb');
}

// ── Manueller Test: eine Test-E-Mail an dich senden ──────────────
function sendTestMail() {
  const testLead = {
    name:    'Frau Mustermann',
    betrieb: 'Muster GmbH',
    email:   CONFIG.TEST_EMAIL,
    branche: 'Handwerk',
  };
  sendMail(testLead);
  Logger.log('Test-E-Mail gesendet an ' + CONFIG.TEST_EMAIL);
}

// ── Statistik anzeigen ───────────────────────────────────────────
function showStats() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) return;
  const rows = sheet.getDataRange().getValues().slice(1);
  const total    = rows.filter(r => r[CONFIG.COL.EMAIL]).length;
  const gesendet = rows.filter(r => (r[CONFIG.COL.STATUS]+'').toLowerCase() === 'gesendet').length;
  const antwort  = rows.filter(r => (r[CONFIG.COL.STATUS]+'').toLowerCase() === 'antwort').length;
  Logger.log('Gesamt: ' + total + ' | Gesendet: ' + gesendet + ' | Antworten: ' + antwort);
}

// ══════════════════════════════════════════════════════════════════
// HTML-TEMPLATE
// Platzhalter: {{Name}}, {{Betrieb}}, {{Branche}}
// ══════════════════════════════════════════════════════════════════
function getHtmlTemplate() {
  return `<!doctype html>
<html lang="de">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>Nicole Schmidt · Virtuelle Assistenz</title>
<link href="https://fonts.googleapis.com/css2?family=Cormorant+Garamond:ital,wght@0,400;0,600;1,400&family=Manrope:wght@400;500;600;700&display=swap" rel="stylesheet">
<style>
body{margin:0;padding:0;background:#ede8e1;font-family:'Manrope',Arial,sans-serif}
a{text-decoration:none}
@media(max-width:620px){
  .wrap{width:100%!important}
  .hero-h{font-size:30px!important;line-height:1.15!important}
  .col3{display:block!important;width:100%!important;padding:0 0 10px 0!important}
  .portrait-cell{display:none!important}
  .pad-sm{padding:28px 20px!important}
  .pad-sm-s{padding:20px!important}
}
</style>
</head>
<body style="margin:0;padding:0;background:#ede8e1">
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="background:#ede8e1">
<tr><td align="center" style="padding:28px 16px 48px">
<table role="presentation" class="wrap" width="600" cellpadding="0" cellspacing="0" border="0" style="max-width:600px;width:100%">

  <!-- HEADER -->
  <tr>
    <td style="background:#1e1c18;border-radius:12px 12px 0 0;padding:26px 44px" class="pad-sm">
      <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
        <tr>
          <td>
            <table role="presentation" cellpadding="0" cellspacing="0" border="0">
              <tr>
                <td style="width:40px;height:40px;border:1px solid rgba(196,170,138,.45);border-radius:50%;text-align:center;vertical-align:middle">
                  <span style="font-family:'Cormorant Garamond',Georgia,serif;font-size:16px;font-weight:600;color:#c4aa8a;line-height:40px;display:block">NS</span>
                </td>
                <td style="padding-left:12px;vertical-align:middle">
                  <span style="font-family:'Manrope',Arial,sans-serif;font-size:12px;font-weight:700;color:#e8ddd1;letter-spacing:.14em;text-transform:uppercase;display:block">Nicole Schmidt</span>
                  <span style="font-family:'Manrope',Arial,sans-serif;font-size:10px;font-weight:500;color:rgba(196,170,138,.7);letter-spacing:.1em;text-transform:uppercase;display:block;margin-top:2px">Virtuelle Assistenz</span>
                </td>
              </tr>
            </table>
          </td>
          <td align="right" style="vertical-align:middle">
            <span style="font-family:'Manrope',Arial,sans-serif;font-size:10px;color:rgba(232,221,209,.35);letter-spacing:.12em;text-transform:uppercase">Sulingen · 2026</span>
          </td>
        </tr>
      </table>
    </td>
  </tr>

  <!-- HERO -->
  <tr>
    <td style="background:#1e1c18;padding:0">
      <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0">
        <tr>
          <td style="padding:40px 0 44px 44px;vertical-align:middle" class="pad-sm">
            <div style="height:1px;background:linear-gradient(to right,#8b7055,transparent);margin-bottom:28px"></div>
            <p style="margin:0 0 14px;font-family:'Manrope',Arial,sans-serif;font-size:10px;font-weight:700;letter-spacing:.22em;text-transform:uppercase;color:#8b7055">Persönliche Anfrage</p>
            <h1 class="hero-h" style="margin:0 0 18px;font-family:'Cormorant Garamond',Georgia,serif;font-size:38px;font-weight:600;line-height:1.12;color:#f7f4ef">
              Weniger Bürostress.<br>
              <em style="font-style:italic;color:#c4aa8a">Mehr Zeit für {{Betrieb}}.</em>
            </h1>
            <p style="margin:0 0 26px;font-family:'Manrope',Arial,sans-serif;font-size:13px;line-height:1.75;color:rgba(232,221,209,.78)">
              Ich übernehme Ihre Büroaufgaben verlässlich und vertraulich, stundenweise auf Rechnung, ohne Vertragsbindung.
            </p>
            <table role="presentation" cellpadding="0" cellspacing="0" border="0">
              <tr>
                <td style="background:#8b7055;border-radius:7px">
                  <a href="https://nicoleschmidt-va.netlify.app/#kontakt" style="display:inline-block;padding:12px 22px;font-family:'Manrope',Arial,sans-serif;font-size:11px;font-weight:700;letter-spacing:.1em;text-transform:uppercase;color:#fff">Gespräch vereinbaren</a>
                </td>
              </tr>
            </table>
          </td>
          <td class="portrait-cell" style="vertical-align:bottom;width:180px;padding:0" align="right">
            <img src="https://nicoleschmidt-va.netlify.app/assets/img/nicole-hero.jpg"
                 alt="Nicole Schmidt" width="180" height="240"
                 style="width:180px;height:240px;object-fit:cover;object-position:center top;display:block;border-radius:0 0 12px 0;opacity:.95">
          </td>
        </tr>
      </table>
    </td>
  </tr>

  <!-- DIVIDER -->
  <tr><td style="background:#f7f4ef;padding:0"><div style="height:3px;background:linear-gradient(to right,#1e1c18,#8b7055,#c4aa8a,#8b7055,#1e1c18)"></div></td></tr>

  <!-- INTRO -->
  <tr>
    <td style="background:#f7f4ef;padding:40px 44px 28px" class="pad-sm">
      <p style="margin:0 0 6px;font-family:'Manrope',Arial,sans-serif;font-size:10px;font-weight:700;letter-spacing:.2em;text-transform:uppercase;color:#8b7055">Guten Tag, {{Name}},</p>
      <p style="margin:0 0 16px;font-family:'Cormorant Garamond',Georgia,serif;font-size:24px;font-weight:400;line-height:1.45;color:#1e1c18">
        ich wende mich an Sie, weil ich davon ausgehe, dass Ihnen als Inhaberin oder Inhaber wenig Zeit für Büroarbeit bleibt.
      </p>
      <p style="margin:0;font-family:'Manrope',Arial,sans-serif;font-size:14px;line-height:1.8;color:#4a4540">
        E-Mails beantworten, Termine koordinieren, Angebote nachfassen, die Website aktuell halten, Belege sortieren: Das sind Aufgaben, die jeden Tag anfallen und trotzdem oft liegen bleiben. Ich übernehme das, damit Sie sich auf das konzentrieren können, was {{Betrieb}} wirklich voranbringt.
      </p>
    </td>
  </tr>

  <!-- SERVICES HEADER -->
  <tr><td style="background:#f7f4ef;padding:0 44px 18px" class="pad-sm">
    <p style="margin:0;font-family:'Manrope',Arial,sans-serif;font-size:10px;font-weight:700;letter-spacing:.2em;text-transform:uppercase;color:#1e1c18">Was ich übernehme</p>
  </td></tr>

  <!-- SERVICES ROW 1 -->
  <tr><td style="background:#f7f4ef;padding:0 44px 10px" class="pad-sm">
    <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr>
      <td class="col3" width="33%" style="vertical-align:top;padding-right:8px;padding-bottom:10px">
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr><td style="background:#fff;border:1px solid #ddd3c5;border-radius:8px;padding:16px">
          <p style="margin:0 0 4px;font-family:'Manrope',Arial,sans-serif;font-size:10px;font-weight:700;letter-spacing:.12em;text-transform:uppercase;color:#8b7055">E-Mails &amp; Anfragen</p>
          <p style="margin:0;font-family:'Manrope',Arial,sans-serif;font-size:12px;line-height:1.6;color:#4a4540">Postfach ordnen, Anfragen beantworten, Reklamationen vorsortieren</p>
        </td></tr></table>
      </td>
      <td class="col3" width="33%" style="vertical-align:top;padding:0 4px 10px">
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr><td style="background:#fff;border:1px solid #ddd3c5;border-radius:8px;padding:16px">
          <p style="margin:0 0 4px;font-family:'Manrope',Arial,sans-serif;font-size:10px;font-weight:700;letter-spacing:.12em;text-transform:uppercase;color:#8b7055">Termine &amp; Abläufe</p>
          <p style="margin:0;font-family:'Manrope',Arial,sans-serif;font-size:12px;line-height:1.6;color:#4a4540">Kalender pflegen, Erinnerungen versenden, Anmeldungen verwalten</p>
        </td></tr></table>
      </td>
      <td class="col3" width="34%" style="vertical-align:top;padding-left:8px;padding-bottom:10px">
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr><td style="background:#fff;border:1px solid #ddd3c5;border-radius:8px;padding:16px">
          <p style="margin:0 0 4px;font-family:'Manrope',Arial,sans-serif;font-size:10px;font-weight:700;letter-spacing:.12em;text-transform:uppercase;color:#8b7055">Angebote nachfassen</p>
          <p style="margin:0;font-family:'Manrope',Arial,sans-serif;font-size:12px;line-height:1.6;color:#4a4540">Offene Angebote im Blick, freundlich nachfragen, Kontakte pflegen</p>
        </td></tr></table>
      </td>
    </tr></table>
  </td></tr>

  <!-- SERVICES ROW 2 -->
  <tr><td style="background:#f7f4ef;padding:0 44px 10px" class="pad-sm">
    <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr>
      <td class="col3" width="33%" style="vertical-align:top;padding-right:8px;padding-bottom:10px">
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr><td style="background:#fff;border:1px solid #ddd3c5;border-radius:8px;padding:16px">
          <p style="margin:0 0 4px;font-family:'Manrope',Arial,sans-serif;font-size:10px;font-weight:700;letter-spacing:.12em;text-transform:uppercase;color:#8b7055">Buchhaltung</p>
          <p style="margin:0;font-family:'Manrope',Arial,sans-serif;font-size:12px;line-height:1.6;color:#4a4540">Belege sortieren, Rechnungen stellen, Zahlungseingänge prüfen</p>
        </td></tr></table>
      </td>
      <td class="col3" width="33%" style="vertical-align:top;padding:0 4px 10px">
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr><td style="background:#fff;border:1px solid #ddd3c5;border-radius:8px;padding:16px">
          <p style="margin:0 0 4px;font-family:'Manrope',Arial,sans-serif;font-size:10px;font-weight:700;letter-spacing:.12em;text-transform:uppercase;color:#8b7055">Website &amp; Online</p>
          <p style="margin:0;font-family:'Manrope',Arial,sans-serif;font-size:12px;line-height:1.6;color:#4a4540">Texte, Preise und Öffnungszeiten aktuell halten, Formulare einrichten</p>
        </td></tr></table>
      </td>
      <td class="col3" width="34%" style="vertical-align:top;padding-left:8px;padding-bottom:10px">
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr><td style="background:#fff;border:1px solid #ddd3c5;border-radius:8px;padding:16px">
          <p style="margin:0 0 4px;font-family:'Manrope',Arial,sans-serif;font-size:10px;font-weight:700;letter-spacing:.12em;text-transform:uppercase;color:#8b7055">Beschaffung</p>
          <p style="margin:0;font-family:'Manrope',Arial,sans-serif;font-size:12px;line-height:1.6;color:#4a4540">Angebote einholen, Lieferanten koordinieren, Bestellungen nachhalten</p>
        </td></tr></table>
      </td>
    </tr></table>
  </td></tr>

  <!-- SERVICES ROW 3 -->
  <tr><td style="background:#f7f4ef;padding:0 44px 36px" class="pad-sm">
    <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr>
      <td class="col3" width="33%" style="vertical-align:top;padding-right:8px">
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr><td style="background:#fff;border:1px solid #ddd3c5;border-radius:8px;padding:16px">
          <p style="margin:0 0 4px;font-family:'Manrope',Arial,sans-serif;font-size:10px;font-weight:700;letter-spacing:.12em;text-transform:uppercase;color:#8b7055">Newsletter</p>
          <p style="margin:0;font-family:'Manrope',Arial,sans-serif;font-size:12px;line-height:1.6;color:#4a4540">Rundbrief aus Ihren Stichpunkten, Links prüfen, versandfertig übergeben</p>
        </td></tr></table>
      </td>
      <td class="col3" width="33%" style="vertical-align:top;padding:0 4px">
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr><td style="background:#fff;border:1px solid #ddd3c5;border-radius:8px;padding:16px">
          <p style="margin:0 0 4px;font-family:'Manrope',Arial,sans-serif;font-size:10px;font-weight:700;letter-spacing:.12em;text-transform:uppercase;color:#8b7055">Social Media</p>
          <p style="margin:0;font-family:'Manrope',Arial,sans-serif;font-size:12px;line-height:1.6;color:#4a4540">Beiträge für Instagram vorbereiten: Text, Bildhinweise, Hashtags</p>
        </td></tr></table>
      </td>
      <td class="col3" width="34%" style="vertical-align:top;padding-left:8px">
        <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr><td style="background:#fff;border:1px solid #ddd3c5;border-radius:8px;padding:16px">
          <p style="margin:0 0 4px;font-family:'Manrope',Arial,sans-serif;font-size:10px;font-weight:700;letter-spacing:.12em;text-transform:uppercase;color:#8b7055">Recherche</p>
          <p style="margin:0;font-family:'Manrope',Arial,sans-serif;font-size:12px;line-height:1.6;color:#4a4540">Lieferanten, Software oder Fördermittel vergleichen, Ergebnis aufbereiten</p>
        </td></tr></table>
      </td>
    </tr></table>
  </td></tr>

  <!-- QUOTE -->
  <tr><td style="background:#e8ddd1;padding:34px 44px" class="pad-sm-s">
    <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr>
      <td style="border-left:3px solid #8b7055;padding-left:20px">
        <p style="margin:0 0 10px;font-family:'Cormorant Garamond',Georgia,serif;font-size:20px;font-style:italic;line-height:1.55;color:#1e1c18">
          "Sie zahlen nur die Zeit, die tatsächlich anfällt, mit Stundennachweis, ohne Mindestlaufzeit und ohne feste Stellen."
        </p>
        <p style="margin:0;font-family:'Manrope',Arial,sans-serif;font-size:11px;font-weight:700;letter-spacing:.1em;text-transform:uppercase;color:#8b7055">Nicole Schmidt · Virtuelle Assistenz</p>
      </td>
    </tr></table>
  </td></tr>

  <!-- HOW IT WORKS -->
  <tr><td style="background:#f7f4ef;padding:40px 44px 34px" class="pad-sm">
    <p style="margin:0 0 24px;font-family:'Manrope',Arial,sans-serif;font-size:10px;font-weight:700;letter-spacing:.2em;text-transform:uppercase;color:#1e1c18">So funktioniert die Zusammenarbeit</p>
    <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-bottom:14px"><tr>
      <td width="38" style="vertical-align:top;padding-top:1px"><div style="width:28px;height:28px;border-radius:50%;background:#1e1c18;text-align:center;line-height:28px;font-family:'Manrope',Arial,sans-serif;font-size:12px;font-weight:700;color:#c4aa8a">1</div></td>
      <td style="padding-left:10px;vertical-align:top"><p style="margin:0 0 2px;font-family:'Manrope',Arial,sans-serif;font-size:14px;font-weight:700;color:#1e1c18">Kurzes Gespräch</p><p style="margin:0;font-family:'Manrope',Arial,sans-serif;font-size:13px;line-height:1.6;color:#4a4540">Ca. 20 Minuten, kostenlos. Sie erzählen mir, was liegen bleibt.</p></td>
    </tr></table>
    <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="margin-bottom:14px"><tr>
      <td width="38" style="vertical-align:top;padding-top:1px"><div style="width:28px;height:28px;border-radius:50%;background:#1e1c18;text-align:center;line-height:28px;font-family:'Manrope',Arial,sans-serif;font-size:12px;font-weight:700;color:#c4aa8a">2</div></td>
      <td style="padding-left:10px;vertical-align:top"><p style="margin:0 0 2px;font-family:'Manrope',Arial,sans-serif;font-size:14px;font-weight:700;color:#1e1c18">Erster Auftrag, Ihr Thema</p><p style="margin:0;font-family:'Manrope',Arial,sans-serif;font-size:13px;line-height:1.6;color:#4a4540">Wir wählen eine konkrete Aufgabe zusammen aus. Umfang und Honorar legen wir vorher gemeinsam fest.</p></td>
    </tr></table>
    <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr>
      <td width="38" style="vertical-align:top;padding-top:1px"><div style="width:28px;height:28px;border-radius:50%;background:#1e1c18;text-align:center;line-height:28px;font-family:'Manrope',Arial,sans-serif;font-size:12px;font-weight:700;color:#c4aa8a">3</div></td>
      <td style="padding-left:10px;vertical-align:top"><p style="margin:0 0 2px;font-family:'Manrope',Arial,sans-serif;font-size:14px;font-weight:700;color:#1e1c18">Regelmäßige Unterstützung</p><p style="margin:0;font-family:'Manrope',Arial,sans-serif;font-size:13px;line-height:1.6;color:#4a4540">Feste Stunden pro Woche oder Monat, jederzeit anpassbar oder pausierbar.</p></td>
    </tr></table>
  </td></tr>

  <!-- TRUST PILLS -->
  <tr><td style="background:#f7f4ef;padding:0 44px 40px" class="pad-sm">
    <table role="presentation" cellpadding="0" cellspacing="0" border="0"><tr>
      <td style="padding-right:8px;padding-bottom:8px"><span style="display:inline-block;border:1px solid #c4aa8a;border-radius:20px;padding:6px 14px;font-family:'Manrope',Arial,sans-serif;font-size:11px;font-weight:600;color:#8b7055">Persönlich erreichbar</span></td>
      <td style="padding-right:8px;padding-bottom:8px"><span style="display:inline-block;border:1px solid #c4aa8a;border-radius:20px;padding:6px 14px;font-family:'Manrope',Arial,sans-serif;font-size:11px;font-weight:600;color:#8b7055">Keine Vertragsbindung</span></td>
      <td style="padding-bottom:8px"><span style="display:inline-block;border:1px solid #c4aa8a;border-radius:20px;padding:6px 14px;font-family:'Manrope',Arial,sans-serif;font-size:11px;font-weight:600;color:#8b7055">DSGVO-bewusst</span></td>
    </tr></table>
  </td></tr>

  <!-- CTA BANNER -->
  <tr><td style="background:#1e1c18;padding:40px 44px;text-align:center" class="pad-sm">
    <p style="margin:0 0 6px;font-family:'Manrope',Arial,sans-serif;font-size:10px;font-weight:700;letter-spacing:.22em;text-transform:uppercase;color:#8b7055">Bereit, Büroarbeit abzugeben?</p>
    <p style="margin:0 0 24px;font-family:'Cormorant Garamond',Georgia,serif;font-size:28px;font-weight:400;line-height:1.3;color:#f7f4ef">20 Minuten. Kostenlos. Unverbindlich.</p>
    <table role="presentation" cellpadding="0" cellspacing="0" border="0" style="margin:0 auto 16px">
      <tr><td style="background:#8b7055;border-radius:8px">
        <a href="https://nicoleschmidt-va.netlify.app/#kontakt" style="display:inline-block;padding:14px 28px;font-family:'Manrope',Arial,sans-serif;font-size:12px;font-weight:700;letter-spacing:.1em;text-transform:uppercase;color:#fff">Jetzt Gespräch vereinbaren</a>
      </td></tr>
    </table>
    <p style="margin:0;font-family:'Manrope',Arial,sans-serif;font-size:13px;color:rgba(196,170,138,.65)">
      oder rufen Sie mich an: <a href="tel:+491733139411" style="color:#c4aa8a">0173 3139411</a>
    </p>
  </td></tr>

  <!-- FOOTER -->
  <tr><td style="background:#ede8e1;border-radius:0 0 12px 12px;padding:26px 44px 22px;border-top:1px solid #d6cfc7" class="pad-sm">
    <table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0"><tr>
      <td style="vertical-align:top">
        <p style="margin:0 0 2px;font-family:'Manrope',Arial,sans-serif;font-size:12px;font-weight:700;color:#1e1c18">Nicole Schmidt</p>
        <p style="margin:0;font-family:'Manrope',Arial,sans-serif;font-size:12px;line-height:1.65;color:#7a7068">
          Virtuelle Assistenz · Sulingen, Niedersachsen<br>
          <a href="tel:+491733139411" style="color:#8b7055">0173 3139411</a> ·
          <a href="mailto:schmidt.nicole5795@gmail.com" style="color:#8b7055">schmidt.nicole5795@gmail.com</a>
        </p>
      </td>
      <td align="right" style="vertical-align:top">
        <a href="https://nicoleschmidt-va.netlify.app" style="font-family:'Manrope',Arial,sans-serif;font-size:11px;font-weight:700;letter-spacing:.1em;text-transform:uppercase;color:#8b7055">Portfolio →</a>
      </td>
    </tr></table>
    <div style="height:1px;background:#d6cfc7;margin:16px 0"></div>
    <p style="margin:0;font-family:'Manrope',Arial,sans-serif;font-size:11px;line-height:1.6;color:#a09488;text-align:center">
      Sie erhalten diese E-Mail, weil ich glaube, dass meine Unterstützung Ihrem Betrieb nützen könnte.<br>
      Wenn Sie keine weiteren E-Mails wünschen, antworten Sie kurz mit "Abmelden".
    </p>
  </td></tr>

</table>
</td></tr>
</table>
</body>
</html>`;
}
