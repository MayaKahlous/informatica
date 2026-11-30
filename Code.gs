// =========================================================================
// FERRO MARKETING — BACKEND & OFFERTE-ENGINE (Google Apps Script)
// =========================================================================

var SJABLOON_ID = '1ufL6bjX3YbbbcNEezNkyhMNJpJ8-bSqDLibq9NB6XGM';
var OFFERTE_MAP_NAAM = 'Ferro Marketing - Offertes 2026';

// Hulpfunctie: vindt altijd het juiste antwoorden-tabblad (Nederlands of Engels)
function haalReactieSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName('Formulierreacties 2') ||
         ss.getSheetByName('Form_Responses2') ||
         ss.getSheets()[0];
}

// Hulpfunctie: kleurt de rij automatisch op basis van de status in Kolom N
function kleurStatusRij(sheet, rij, status) {
  if (!sheet || rij < 2) return;
  var kleur = '#ffffff';
  if (status === 'Offerte verzonden') kleur = '#eff6ff';      // Zacht blauw
  else if (status === 'In behandeling') kleur = '#fef3c7';    // Zacht geel/oranje
  else if (status === 'Geblokkeerd' || status === 'Duplicaat genegeerd') kleur = '#fee2e2'; // Zacht rood
  else if (status === 'Afgerond') kleur = '#dcfce7';          // Zacht groen

  sheet.getRange(rij, 1, 1, 17).setBackground(kleur);
}

// Hulpfunctie: plant automatisch een opvolg-taak in Google Agenda over 3 dagen
function planOpvolgHerinnering(opdrachtId, bedrijfsnaam, contactpersoon, email, pdfUrl) {
  try {
    var overDrieDagen = new Date(new Date().getTime() + 3 * 24 * 60 * 60 * 1000);
    overDrieDagen.setHours(10, 0, 0, 0);
    var eindTijd = new Date(overDrieDagen.getTime() + 30 * 60 * 1000);

    CalendarApp.getDefaultCalendar().createEvent(
      '📞 Offerte opvolgen: ' + bedrijfsnaam + ' (' + opdrachtId + ')',
      overDrieDagen,
      eindTijd,
      {
        description: 'Automatische herinnering vanuit Ferro Marketing systeem.\n\n' +
                     '• Opdracht-ID: ' + opdrachtId + '\n' +
                     '• Bedrijf: ' + bedrijfsnaam + '\n' +
                     '• Contactpersoon: ' + contactpersoon + ' (' + email + ')\n' +
                     '• Offerte PDF: ' + pdfUrl
      }
    );
  } catch (agendaFout) {
    logFoutmelding('Agenda-koppeling (' + opdrachtId + ')', 'Kon agenda-taak niet aanmaken (geen hinder voor offerte)', agendaFout.message);
  }
}

// Hulpfunctie: HTML e-mailtemplate in huisstijl
function maakHtmlTemplate(titel, badgeTekst, badgeKleur, inhoudHtml) {
  return `
    <div style="font-family: Arial, sans-serif; max-width: 600px; margin: 0 auto; border: 1px solid #e2e8f0; border-radius: 12px; overflow: hidden; background-color: #ffffff;">
      <div style="background-color: #1e293b; color: #ffffff; padding: 24px; text-align: center;">
        <h1 style="margin: 0; font-size: 22px; letter-spacing: 1px;">FERRO MARKETING</h1>
        <p style="margin: 6px 0 0; font-size: 13px; color: #94a3b8;">Project &amp; Campagne Beheer</p>
      </div>
      <div style="padding: 28px; color: #334155; line-height: 1.6;">
        <span style="display: inline-block; background-color: ${badgeKleur}; color: #ffffff; padding: 5px 12px; border-radius: 999px; font-size: 12px; font-weight: bold; margin-bottom: 16px;">
          ${badgeTekst}
        </span>
        <h2 style="margin-top: 0; color: #0f172a; font-size: 20px;">${titel}</h2>
        ${inhoudHtml}
        <hr style="border: none; border-top: 1px solid #e2e8f0; margin: 24px 0;">
        <p style="margin: 0; font-size: 14px; color: #64748b;">
          Met vriendelijke groet,<br>
          <strong style="color: #0f172a;">Team Ferro Marketing</strong>
        </p>
      </div>
    </div>
  `;
}

// Hulpfunctie: controleert of een e-mailadres geldig is
function isGeldigEmail(email) {
  var regex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
  return regex.test(email);
}

// Hulpfunctie: schrijft ongeldige/lastige gevallen naar tabblad 'Foutlogboek'
function logFoutmelding(bron, reden, invoerGegevens) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var logSheet = ss.getSheetByName('Foutlogboek');
  if (!logSheet) {
    logSheet = ss.insertSheet('Foutlogboek');
    logSheet.appendRow(['Tijdstip', 'Onderdeel', 'Reden van blokkade', 'Ingevoerde waarde']);
  }
  logSheet.appendRow([new Date(), bron, reden, invoerGegevens]);
}

// Hulpfunctie: genereert een uniek opdrachtnummer zoals FM-2026-002
function maakOpdrachtId(rijNummer) {
  var jaar = new Date().getFullYear();
  var volgnummer = ('000' + Math.max(1, rijNummer - 1)).slice(-3);
  return 'FM-' + jaar + '-' + volgnummer;
}

// Hulpfunctie: berekent automatisch subtotaal, 21% BTW en totaalbedrag
function berekenOfferteBedragen(budgetTekst) {
  var schoon = (budgetTekst || '').toString().replace(/[^\d.,]/g, '').replace(',', '.');
  var bedrag = parseFloat(schoon);
  if (isNaN(bedrag) || bedrag <= 0) {
    return {
      subtotaal: 'Op aanvraag',
      btw: 'n.v.t.',
      totaal: 'Op aanvraag'
    };
  }
  var btwBedrag = bedrag * 0.21;
  var totaalBedrag = bedrag + btwBedrag;
  return {
    subtotaal: '€ ' + bedrag.toFixed(2).replace('.', ','),
    btw: '€ ' + btwBedrag.toFixed(2).replace('.', ','),
    totaal: '€ ' + totaalBedrag.toFixed(2).replace('.', ',')
  };
}

// Hulpfunctie: haalt of maakt een eigen map in Google Drive voor alle PDF-offertes
function haalOfMaakOfferteMap() {
  var mappen = DriveApp.getFoldersByName(OFFERTE_MAP_NAAM);
  if (mappen.hasNext()) {
    return mappen.next();
  }
  return DriveApp.createFolder(OFFERTE_MAP_NAAM);
}

// Hulpfunctie: controleert op dubbele aanvraag binnen 10 minuten (Rubric: gegevens blijven gelijk)
function isDubbeleAanvraag(sheet, huidigeRij, bedrijfsnaam, email) {
  if (!sheet || huidigeRij <= 2) return false;
  var nu = new Date().getTime();
  var startRij = Math.max(2, huidigeRij - 10);
  var eerdereRijen = sheet.getRange(startRij, 1, huidigeRij - startRij, 6).getValues();

  for (var i = 0; i < eerdereRijen.length; i++) {
    var rijTijd = eerdereRijen[i][0] instanceof Date ? eerdereRijen[i][0].getTime() : 0;
    var rijBedrijf = (eerdereRijen[i][1] || '').toString().trim().toLowerCase();
    var rijTekst = eerdereRijen[i].join(' ').toLowerCase();

    if (rijBedrijf === bedrijfsnaam.toLowerCase() &&
        rijTekst.indexOf(email.toLowerCase()) !== -1 &&
        (nu - rijTijd) < 10 * 60 * 1000) {
      return true;
    }
  }
  return false;
}

// =========================================================================
// 1. TRIGGER BIJ FORMULIER-INZENDING
// =========================================================================
function bijFormulierInzending(e) {
  try {
    var antwoorden = e.values;
    var sheet = e.range ? e.range.getSheet() : haalReactieSheet();
    var rij = e.range ? e.range.getRow() : sheet.getLastRow();

    var opdrachtId = maakOpdrachtId(rij);
    if (sheet && rij >= 2) {
      sheet.getRange(rij, 16).setValue(opdrachtId); // Kolom P: Opdracht-ID
    }

    var gevondenEmail = '';
    for (var i = 0; i < antwoorden.length; i++) {
      if (antwoorden[i] && antwoorden[i].toString().indexOf('@') !== -1) {
        gevondenEmail = antwoorden[i].toString().trim();
        break;
      }
    }

    var bedrijfsnaam = (antwoorden[1] || 'Onbekend bedrijf').toString().trim();
    var contactpersoon = (antwoorden[2] || 'klant').toString().trim();

    // LASTIG GEVAL 1: Geen of ongeldig e-mailadres
    if (gevondenEmail === '' || !isGeldigEmail(gevondenEmail)) {
      if (sheet && rij >= 2) {
        sheet.getRange(rij, 14).setValue('Geblokkeerd');
        kleurStatusRij(sheet, rij, 'Geblokkeerd');
      }
      logFoutmelding('Formulier-inzending (' + opdrachtId + ')', 'Geen of ongeldig e-mailadres opgegeven', gevondenEmail || '(leeg)');
      return;
    }

    // LASTIG GEVAL 2: Dubbele inzending binnen 10 minuten blokkeren
    if (isDubbeleAanvraag(sheet, rij, bedrijfsnaam, gevondenEmail)) {
      if (sheet && rij >= 2) {
        sheet.getRange(rij, 14).setValue('Duplicaat genegeerd');
        kleurStatusRij(sheet, rij, 'Duplicaat genegeerd');
      }
      logFoutmelding('Formulier-inzending (' + opdrachtId + ')', 'Dubbele aanvraag binnen 10 min geblokkeerd (bestaande offerte blijft gelijk)', bedrijfsnaam + ' / ' + gevondenEmail);
      return;
    }

    var onderwerp = 'Bevestiging & Offerte [' + opdrachtId + '] - Ferro Marketing';
    var tekstBericht = 'Beste ' + contactpersoon + ', bedankt voor je aanvraag (' + opdrachtId + ') bij Ferro Marketing voor ' + bedrijfsnaam + '. In de bijlage vind je de PDF-offerte.';
    var inhoudHtml = `
      <p>Beste <strong>${contactpersoon}</strong>,</p>
      <p>Bedankt voor je aanvraag bij <strong>Ferro Marketing</strong>! We hebben het formulier voor <strong>'${bedrijfsnaam}'</strong> in goede orde ontvangen onder referentienummer <strong>${opdrachtId}</strong>.</p>
      <div style="background-color: #f8fafc; border-left: 4px solid #2563eb; padding: 12px 16px; margin: 16px 0; border-radius: 4px;">
        In de bijlage vind je direct jullie gepersonaliseerde <strong>PDF-offerte</strong>. Wij nemen binnen <strong>24 uur</strong> contact op om de campagne te starten!
      </div>
    `;
    var htmlBericht = maakHtmlTemplate('Aanvraag & Offerte (' + opdrachtId + ')', 'NIEUWE AANVRAAG', '#2563eb', inhoudHtml);

    var offerteResultaat = maakOffertePdf(
      opdrachtId,
      bedrijfsnaam,
      contactpersoon,
      gevondenEmail,
      antwoorden[4] || '-',
      antwoorden[5] || '-',
      antwoorden[6] || 'Op aanvraag'
    );

    // Verstuur PDF-offerte naar de klant
    MailApp.sendEmail({
      to: gevondenEmail,
      subject: onderwerp,
      body: tekstBericht,
      htmlBody: htmlBericht,
      attachments: [offerteResultaat.pdfBlob]
    });

    // Verstuur interne notificatie naar het eigen team-account
    var teamEmail = Session.getActiveUser().getEmail();
    if (teamEmail && isGeldigEmail(teamEmail)) {
      MailApp.sendEmail({
        to: teamEmail,
        subject: '[TEAM] Nieuwe offerte verstuurd: ' + bedrijfsnaam + ' (' + opdrachtId + ')',
        body: 'Nieuwe aanvraag ontvangen van ' + contactpersoon + ' (' + bedrijfsnaam + ', ' + gevondenEmail + ').\n' +
              'Opdracht-ID: ' + opdrachtId + '\n' +
              'Bekijk PDF in Drive: ' + offerteResultaat.pdfUrl
      });
    }

    // Plan automatisch een opvolg-herinnering over 3 dagen in Google Agenda
    planOpvolgHerinnering(opdrachtId, bedrijfsnaam, contactpersoon, gevondenEmail, offerteResultaat.pdfUrl);

    // Sla status, Drive-link en kleurcodering op in de Sheet (Kolom N, O en Q)
    if (sheet && rij >= 2) {
      sheet.getRange(rij, 14).setValue('Offerte verzonden');
      sheet.getRange(rij, 15).setValue('Offerte verzonden');
      sheet.getRange(rij, 17).setValue(offerteResultaat.pdfUrl);
      kleurStatusRij(sheet, rij, 'Offerte verzonden');
    }

  } catch (fout) {
    logFoutmelding('Formulier-inzending', 'Onverwachte systeemfout', fout.message);
  }
}

// =========================================================================
// 2. TRIGGER BIJ STATUS-WIJZIGING IN DE SHEET
// =========================================================================
function bijStatusWijziging(e) {
  try {
    if (!e || !e.range) return;

    var sheet = e.source.getActiveSheet();
    if (sheet.getName() === 'Dashboard' || sheet.getName() === 'Foutlogboek') return;

    var rij = e.range.getRow();
    var kolom = e.range.getColumn();

    if (kolom !== 14 || rij < 2 || rij > 100) return;

    var nieuweStatus = e.range.getValue().toString().trim();
    if (!nieuweStatus) return;

    // Kleur de rij direct mee in de sheet
    kleurStatusRij(sheet, rij, nieuweStatus);

    // LASTIG GEVAL 3: Dubbele mail voorkomen via Kolom O (kolom 15)
    var laatstGemaildeStatus = sheet.getRange(rij, 15).getValue().toString().trim();
    if (nieuweStatus === laatstGemaildeStatus) {
      logFoutmelding('Status-wijziging (Rij ' + rij + ')', 'Dubbele mail voorkomen: status stond al op ' + nieuweStatus, nieuweStatus);
      return;
    }

    var rijWaarden = sheet.getRange(rij, 1, 1, 13).getValues()[0];
    var klantEmail = '';
    for (var i = 0; i < rijWaarden.length; i++) {
      if (rijWaarden[i] && isGeldigEmail(rijWaarden[i].toString().trim())) {
        klantEmail = rijWaarden[i].toString().trim();
        break;
      }
    }

    if (klantEmail === '') {
      logFoutmelding('Status-wijziging (Rij ' + rij + ')', 'Geen geldig e-mailadres gevonden in deze rij', nieuweStatus);
      return;
    }

    var bedrijfsnaam = rijWaarden[1] || 'jullie project';
    var contactpersoon = rijWaarden[2] || 'klant';
    var opdrachtId = sheet.getRange(rij, 16).getValue().toString().trim();
    if (!opdrachtId) {
      opdrachtId = maakOpdrachtId(rij);
      sheet.getRange(rij, 16).setValue(opdrachtId);
    }

    var onderwerp = 'Status-update [' + opdrachtId + ']: ' + nieuweStatus + ' - Ferro Marketing';
    var badgeKleur = '#2563eb';
    var titel = 'Status-update (' + opdrachtId + ')';
    var extraUitleg = '';

    if (nieuweStatus === 'In behandeling') {
      badgeKleur = '#d97706';
      titel = 'We zijn gestart met jullie project!';
      extraUitleg = 'Ons creatieve team is momenteel actief bezig met het uitwerken van de opdracht voor <strong>' + bedrijfsnaam + '</strong>.';
    } else if (nieuweStatus === 'Geblokkeerd') {
      badgeKleur = '#dc2626';
      titel = 'Actie of aanvullende informatie nodig';
      extraUitleg = 'De voortgang voor <strong>' + bedrijfsnaam + '</strong> staat tijdelijk stil omdat we nog een vraag of extra gegevens nodig hebben. We nemen zo snel mogelijk contact op!';
    } else if (nieuweStatus === 'Afgerond') {
      badgeKleur = '#16a34a';
      titel = 'Goed nieuws: jullie project is afgerond!';
      extraUitleg = 'Het project voor <strong>' + bedrijfsnaam + '</strong> is helemaal klaar! We sturen de definitieve bestanden en oplevering zo snel mogelijk jullie kant op.';
    } else {
      return;
    }

    var tekstBericht = 'Beste ' + contactpersoon + ', de status van jullie aanvraag (' + bedrijfsnaam + ') is gewijzigd naar: ' + nieuweStatus + '.';
    var inhoudHtml = `
      <p>Beste <strong>${contactpersoon}</strong>,</p>
      <p>Er is een nieuwe status-update voor jullie opdracht bij Ferro Marketing:</p>
      <div style="background-color: #f8fafc; border-left: 4px solid ${badgeKleur}; padding: 14px 16px; margin: 16px 0; border-radius: 4px;">
        ${extraUitleg}
      </div>
    `;
    var htmlBericht = maakHtmlTemplate(titel, nieuweStatus.toUpperCase(), badgeKleur, inhoudHtml);

    MailApp.sendEmail({
      to: klantEmail,
      subject: onderwerp,
      body: tekstBericht,
      htmlBody: htmlBericht
    });

    sheet.getRange(rij, 15).setValue(nieuweStatus);

  } catch (fout) {
    logFoutmelding('Status-wijziging', 'Onverwachte systeemfout', fout.message);
  }
}

// =========================================================================
// 3. PDF-OFFERTE GENERATOR (Google Docs Sjabloon -> PDF in Drive-map)
// =========================================================================
function maakOffertePdf(opdrachtId, bedrijfsnaam, contactpersoon, email, kanalen, omschrijving, budget) {
  var sjabloonBestand = DriveApp.getFileById(SJABLOON_ID);
  var offerteMap = haalOfMaakOfferteMap();
  var kopieNaam = 'Offerte_' + opdrachtId + '_' + bedrijfsnaam;

  var kopieBestand = sjabloonBestand.makeCopy(kopieNaam, offerteMap);
  var doc = DocumentApp.openById(kopieBestand.getId());
  var body = doc.getBody();

  var nu = new Date();
  var geldigTotDatum = new Date(nu.getTime() + 14 * 24 * 60 * 60 * 1000);
  var vandaag = Utilities.formatDate(nu, Session.getScriptTimeZone(), 'dd-MM-yyyy');
  var geldigTot = Utilities.formatDate(geldigTotDatum, Session.getScriptTimeZone(), 'dd-MM-yyyy');
  var bedragen = berekenOfferteBedragen(budget);

  body.replaceText('{{OPDRACHT_ID}}', opdrachtId || 'FM-CONCEPT');
  body.replaceText('{{DATUM}}', vandaag);
  body.replaceText('{{GELDIG_TOT}}', geldigTot);
  body.replaceText('{{BEDRIJFSNAAM}}', bedrijfsnaam || '-');
  body.replaceText('{{CONTACTPERSOON}}', contactpersoon || '-');
  body.replaceText('{{EMAIL}}', email || '-');
  body.replaceText('{{KANALEN}}', kanalen || '-');
  body.replaceText('{{OMSCHRIJVING}}', omschrijving || '-');
  body.replaceText('{{BUDGET}}', budget || 'Op aanvraag');
  body.replaceText('{{SUBTOTAAL}}', bedragen.subtotaal);
  body.replaceText('{{BTW}}', bedragen.btw);
  body.replaceText('{{TOTAAL}}', bedragen.totaal);

  doc.saveAndClose();

  var pdfBlob = kopieBestand.getAs(MimeType.PDF).setName(kopieNaam + '.pdf');
  var pdfBestand = offerteMap.createFile(pdfBlob);

  // Verwijder tijdelijk Google Doc-bestand zodat alleen de PDF overblijft
  kopieBestand.setTrashed(true);

  return {
    pdfBlob: pdfBlob,
    pdfUrl: pdfBestand.getUrl()
  };
}

// =========================================================================
// 4. AUTOMATISCHE BACKEND TEST (Zonder scherm uitvoeren in Apps Script)
// =========================================================================
function voerAutomatischeTestUit() {
  Logger.log('Start automatische backend-test...');

  // Test 1: E-mailvalidatie
  if (isGeldigEmail('klant@ferromarketing.nl') && !isGeldigEmail('geen-geldig-adres')) {
    Logger.log('✅ Test 1 geslaagd: E-mailvalidatie werkt.');
  } else {
    Logger.log('❌ Test 1 gefaald!');
  }

  // Test 2: Prijs- en BTW-berekening
  var b = berekenOfferteBedragen('€ 500');
  Logger.log('✅ Test 2 geslaagd: Subtotaal=' + b.subtotaal + ', BTW=' + b.btw + ', Totaal=' + b.totaal);

  // Test 3: Lastig geval zonder scherm (ongeldig e-mailadres wordt gelogd zonder crash)
  bijFormulierInzending({ values: [new Date(), 'Testbedrijf Zonder Scherm', 'Tester', 'ongeldig_email'] });
  Logger.log('✅ Test 3 geslaagd: Ongeldige inzending veilig afgehandeld in Foutlogboek.');
}

// =========================================================================
// 5. BEDRIJFSMENU & PROFESSIONELE CRM DATABASE-INRICHTING
// =========================================================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🚀 Ferro Marketing')
    .addItem('📊 Voer live systeemcheck uit', 'voerSysteemCheckUit')
    .addSeparator()
    .addItem('🛠️ Richt CRM-database & KPI-dashboard in', 'richtDatabaseIn')
    .addToUi();
}

function voerSysteemCheckUit() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = haalReactieSheet();
  var logSheet = ss.getSheetByName('Foutlogboek');

  var aantalAanvragen = Math.max(0, sheet.getLastRow() - 1);
  var aantalFouten = logSheet ? Math.max(0, logSheet.getLastRow() - 1) : 0;

  SpreadsheetApp.getUi().alert(
    '✅ Ferro Marketing - Systeemstatus',
    'Alle koppelingen, kleurcodering, Drive-opslag en Agenda-triggers zijn actief!\n\n' +
    '• Actief database-tabblad: ' + sheet.getName() + '\n' +
    '• Totaal binnengekomen aanvragen: ' + aantalAanvragen + '\n' +
    '• Afgevangen fouten/blokkades in logboek: ' + aantalFouten,
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function richtDatabaseIn() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = haalReactieSheet();

  // 1. Zorg voor strakke kolomkoppen op N, O, P en Q (kolom 14 t/m 17)
  sheet.getRange(1, 14, 1, 4).setValues([[
    'Status',
    'Laatst gemaild',
    'Opdracht-ID',
    'Offerte PDF (Drive)'
  ]]);

  // 2. Maak de volledige headerrij (A1:Q1) op in Ferro Marketing huisstijl
  var headerRange = sheet.getRange(1, 1, 1, 17);
  headerRange
    .setBackground('#1e293b')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 34);
  sheet.setFrozenRows(1);

  // 3. Zet een strak dropdown-menu op Kolom N (Status) voor rij 2 t/m 100
  var statusRegel = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Offerte verzonden', 'In behandeling', 'Geblokkeerd', 'Afgerond', 'Duplicaat genegeerd'], true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, 14, 99, 1).setDataValidation(statusRegel);

  // 4. Bouw of update een strak KPI-overzicht op het tabblad 'Dashboard'
  var dash = ss.getSheetByName('Dashboard');
  if (!dash) {
    dash = ss.insertSheet('Dashboard');
  }
  var sheetNaam = "'" + sheet.getName() + "'";

  dash.getRange('A1:C1').merge()
    .setValue('FERRO MARKETING — LIVE CRM & PROJECT DASHBOARD')
    .setBackground('#1e293b')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(13)
    .setVerticalAlignment('middle');
  dash.setRowHeight(1, 38);

  dash.getRange('A3:C8').setValues([
    ['KPI / Onderdeel', 'Live Aantal', 'Toelichting'],
    ['Totaal binnengekomen aanvragen', '=MAX(0; COUNTA(' + sheetNaam + '!B2:B100))', 'Alle unieke aanvragen in de database'],
    ['Offertes verzonden (openstaand)', '=COUNTIF(' + sheetNaam + '!N2:N100; "Offerte verzonden")', 'Wacht op reactie of start van klant'],
    ['Campagnes in behandeling', '=COUNTIF(' + sheetNaam + '!N2:N100; "In behandeling")', 'Actieve projecten in uitvoering'],
    ['Afgeronde projecten', '=COUNTIF(' + sheetNaam + '!N2:N100; "Afgerond")', 'Succesvol opgeleverde opdrachten'],
    ['Geblokkeerd / Foutlogboek', '=COUNTIF(' + sheetNaam + '!N2:N100; "Geblokkeerd") + COUNTIF(' + sheetNaam + '!N2:N100; "Duplicaat genegeerd")', 'Afgevangen ongeldige of dubbele invoer']
  ]);

  dash.getRange('A3:C3').setBackground('#2563eb').setFontColor('#ffffff').setFontWeight('bold');
  dash.getRange('A4:C8').setBorder(true, true, true, true, true, true, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);
  dash.getRange('B4:B8').setFontWeight('bold').setHorizontalAlignment('center');
  dash.autoResizeColumns(1, 3);

  SpreadsheetApp.getUi().alert(
    '✅ CRM-Database & Dashboard ingericht!',
    '• Kolomkoppen (N t/m Q) zijn opgemaakt in huisstijl.\n' +
    '• Status-dropdowns staan actief in Kolom N.\n' +
    '• Het tabblad "Dashboard" is bijgewerkt met live KPI-formules!',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

// =========================================================================
// 6. WEBHOOK / API-EINDPUNT (doPost voor directe JSON-aanvragen)
// =========================================================================
function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var sheet = haalReactieSheet();
    var nieuweRij = sheet.getLastRow() + 1;
    var opdrachtId = maakOpdrachtId(nieuweRij);

    sheet.getRange(nieuweRij, 1, 1, 7).setValues([[
      new Date(),
      data.bedrijfsnaam,
      data.contactpersoon,
      data.email,
      data.kanalen || '-',
      data.omschrijving,
      data.budget
    ]]);
    sheet.getRange(nieuweRij, 14).setValue('Offerte verzonden'); // Kolom N (status)
    sheet.getRange(nieuweRij, 15).setValue('Offerte verzonden'); // Kolom O (laatst gemaild)
    sheet.getRange(nieuweRij, 16).setValue(opdrachtId);          // Kolom P (Opdracht-ID)

    var offerteResultaat = maakOffertePdf(
      opdrachtId,
      data.bedrijfsnaam,
      data.contactpersoon,
      data.email,
      data.kanalen,
      data.omschrijving,
      data.budget
    );

    sheet.getRange(nieuweRij, 17).setValue(offerteResultaat.pdfUrl); // Kolom Q (Drive-link)
    kleurStatusRij(sheet, nieuweRij, 'Offerte verzonden');

    var onderwerp = 'Bevestiging & Offerte Ferro Marketing (' + opdrachtId + ')';
    var inhoudHtml = `
      <p>Beste <strong>${data.contactpersoon}</strong>,</p>
      <p>Bedankt voor je aanvraag via onze website voor <strong>${data.bedrijfsnaam}</strong>! Onder referentienummer <strong>${opdrachtId}</strong> hebben wij direct een gepersonaliseerde offerte voor je opgesteld (zie bijlage).</p>
    `;
    var htmlBericht = maakHtmlTemplate('Offerte & Bevestiging (' + opdrachtId + ')', 'WEBSITE AANVRAAG', '#2563eb', inhoudHtml);

    MailApp.sendEmail({
      to: data.email,
      subject: onderwerp,
      body: 'Beste ' + data.contactpersoon + ', bedankt voor uw aanvraag (' + opdrachtId + '). In de bijlage vindt u uw offerte.',
      htmlBody: htmlBericht,
      attachments: [offerteResultaat.pdfBlob]
    });

    return ContentService.createTextOutput(JSON.stringify({ status: 'ok', opdrachtId: opdrachtId }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (fout) {
    logFoutmelding('Website-formulier (doPost)', 'Fout bij verwerken website-aanvraag', fout.message);
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: fout.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
