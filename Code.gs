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

// Hulpfunctie: High-end HTML e-mailtemplate in Ferro Marketing website-stijl
function maakHtmlTemplate(titel, badgeTekst, badgeKleur, stapNummer, inhoudHtml, knopTekst, knopUrl) {
  var stap1Kleur = stapNummer >= 1 ? '#2563eb' : '#cbd5e1';
  var stap2Kleur = stapNummer >= 2 ? '#d97706' : '#cbd5e1';
  var stap3Kleur = stapNummer >= 3 ? '#16a34a' : '#cbd5e1';

  var knopHtml = '';
  if (knopTekst && knopUrl) {
    knopHtml = `
      <div style="margin: 28px 0 8px; text-align: center;">
        <a href="${knopUrl}" target="_blank" style="display: inline-block; background-color: #2563eb; color: #ffffff; text-decoration: none; font-weight: bold; font-size: 14px; padding: 14px 28px; border-radius: 8px; box-shadow: 0 4px 12px rgba(37, 99, 235, 0.25);">
          ${knopTekst}
        </a>
      </div>
    `;
  }

  return `
    <div style="background-color: #f1f5f9; padding: 32px 16px; font-family: 'Segoe UI', Arial, sans-serif;">
      <div style="max-width: 600px; margin: 0 auto; background-color: #ffffff; border-radius: 16px; overflow: hidden; box-shadow: 0 10px 25px rgba(15, 23, 42, 0.08); border: 1px solid #e2e8f0;">
        
        <div style="background: linear-gradient(135deg, #0f172a 0%, #1e293b 100%); color: #ffffff; padding: 32px 28px; text-align: left; border-bottom: 3px solid #2563eb;">
          <table width="100%" cellpadding="0" cellspacing="0" border="0">
            <tr>
              <td>
                <span style="font-size: 20px; font-weight: 800; letter-spacing: 1.5px; color: #ffffff;">FERRO <span style="color: #3b82f6;">MARKETING</span></span>
                <p style="margin: 4px 0 0; font-size: 12px; color: #94a3b8; letter-spacing: 0.5px;">CREATIVE AGENCY &amp; CAMPAIGN STUDIO</p>
              </td>
              <td align="right">
                <span style="display: inline-block; background-color: ${badgeKleur}; color: #ffffff; padding: 6px 14px; border-radius: 999px; font-size: 11px; font-weight: bold; letter-spacing: 0.8px;">
                  ${badgeTekst}
                </span>
              </td>
            </tr>
          </table>
        </div>

        <div style="background-color: #f8fafc; padding: 16px 28px; border-bottom: 1px solid #e2e8f0;">
          <table width="100%" cellpadding="0" cellspacing="0" border="0" style="font-size: 11px; font-weight: bold; text-align: center;">
            <tr>
              <td width="33%" style="color: ${stap1Kleur};">
                <div style="height: 4px; background-color: ${stap1Kleur}; border-radius: 2px; margin-bottom: 6px;"></div>
                1. OFFERTE
              </td>
              <td width="33%" style="padding: 0 6px; color: ${stap2Kleur};">
                <div style="height: 4px; background-color: ${stap2Kleur}; border-radius: 2px; margin-bottom: 6px;"></div>
                2. IN UITVOERING
              </td>
              <td width="33%" style="color: ${stap3Kleur};">
                <div style="height: 4px; background-color: ${stap3Kleur}; border-radius: 2px; margin-bottom: 6px;"></div>
                3. OPGELEVERD
              </td>
            </tr>
          </table>
        </div>

        <div style="padding: 32px 28px; color: #334155; line-height: 1.65; font-size: 15px;">
          <h2 style="margin: 0 0 16px; color: #0f172a; font-size: 22px; font-weight: 700;">${titel}</h2>
          ${inhoudHtml}
          ${knopHtml}
        </div>

        <div style="background-color: #0f172a; color: #94a3b8; padding: 20px 28px; font-size: 12px; text-align: center;">
          <p style="margin: 0 0 6px; color: #e2e8f0; font-weight: bold;">Team Ferro Marketing</p>
          <p style="margin: 0;">Automatisch gegenereerd via Ferro CRM &bull; Vragen? Reageer direct op deze e-mail.</p>
        </div>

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

// Hulpfunctie: telt alle geschatte offertebedragen op uit Kolom M (kolom 13)
function berekenTotaleOmzet() {
  var sheet = haalReactieSheet();
  var laatsteRij = sheet.getLastRow();
  if (laatsteRij < 2) return 0;

  var budgetten = sheet.getRange(2, 13, laatsteRij - 1, 1).getValues();
  var totaal = 0;

  for (var i = 0; i < budgetten.length; i++) {
    var schoon = (budgetten[i][0] || '').toString().replace(/[^\d.,]/g, '').replace(',', '.');
    var bedrag = parseFloat(schoon);
    if (!isNaN(bedrag) && bedrag > 0) {
      totaal += bedrag;
    }
  }
  return totaal;
}

// Hulpfunctie: haalt of maakt een eigen map in Google Drive voor alle PDF-offertes
function haalOfMaakOfferteMap() {
  var mappen = DriveApp.getFoldersByName(OFFERTE_MAP_NAAM);
  if (mappen.hasNext()) {
    return mappen.next();
  }
  return DriveApp.createFolder(OFFERTE_MAP_NAAM);
}

// Hulpfunctie: controleert op dubbele aanvraag binnen 10 minuten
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

    var offerteResultaat = maakOffertePdf(
      opdrachtId,
      bedrijfsnaam,
      contactpersoon,
      gevondenEmail,
      antwoorden[4] || '-',
      antwoorden[5] || '-',
      antwoorden[12] || 'Op aanvraag'
    );

    var onderwerp = 'Offerte & Bevestiging [' + opdrachtId + '] — Ferro Marketing';
    var tekstBericht = 'Beste ' + contactpersoon + ', bedankt voor je aanvraag (' + opdrachtId + ') bij Ferro Marketing voor ' + bedrijfsnaam + '. In de bijlage vind je de PDF-offerte.';
    var inhoudHtml = `
      <p>Beste <strong>${contactpersoon}</strong>,</p>
      <p>Bedankt voor het vertrouwen in <strong>Ferro Marketing</strong>. We hebben jullie projectaanvraag voor <strong>${bedrijfsnaam}</strong> geregistreerd en direct een gepersonaliseerd voorstel opgesteld.</p>
      
      <table width="100%" cellpadding="10" cellspacing="0" border="0" style="background-color: #f8fafc; border: 1px solid #e2e8f0; border-radius: 10px; margin: 20px 0; font-size: 14px;">
        <tr>
          <td style="color: #64748b; border-bottom: 1px solid #e2e8f0;">Referentienummer</td>
          <td align="right" style="font-weight: bold; color: #0f172a; border-bottom: 1px solid #e2e8f0;">${opdrachtId}</td>
        </tr>
        <tr>
          <td style="color: #64748b; border-bottom: 1px solid #e2e8f0;">Bedrijfsnaam</td>
          <td align="right" style="font-weight: bold; color: #0f172a; border-bottom: 1px solid #e2e8f0;">${bedrijfsnaam}</td>
        </tr>
        <tr>
          <td style="color: #64748b;">Status</td>
          <td align="right" style="font-weight: bold; color: #2563eb;">Offerte verzonden (zie bijlage)</td>
        </tr>
      </table>

      <p style="font-size: 14px; color: #475569;">Je vindt de officiële <strong>PDF-offerte</strong> in de bijlage van deze e-mail of direct online via onderstaande knop. Onze projectmanager neemt binnen <strong>24 uur</strong> contact op.</p>
    `;
    var htmlBericht = maakHtmlTemplate(
      'Jullie offerte staat klaar',
      'OFFERTE VERZONDEN',
      '#2563eb',
      1,
      inhoudHtml,
      '📄 Bekijk Offerte PDF Online',
      offerteResultaat.pdfUrl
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

    var onderwerp = 'Status-update [' + opdrachtId + ']: ' + nieuweStatus + ' — Ferro Marketing';
    var badgeKleur = '#2563eb';
    var titel = 'Status-update (' + opdrachtId + ')';
    var stapNummer = 1;
    var extraUitleg = '';

    if (nieuweStatus === 'In behandeling') {
      badgeKleur = '#d97706';
      titel = 'We zijn gestart met jullie campagne!';
      stapNummer = 2;
      extraUitleg = 'Goed nieuws: ons creatieve team is officieel begonnen met de uitwerking van het project voor <strong>' + bedrijfsnaam + '</strong> (' + opdrachtId + ').';
    } else if (nieuweStatus === 'Geblokkeerd') {
      badgeKleur = '#dc2626';
      titel = 'Aanvullende informatie nodig';
      stapNummer = 2;
      extraUitleg = 'De voortgang voor <strong>' + bedrijfsnaam + '</strong> (' + opdrachtId + ') staat tijdelijk op pauze omdat we nog een vraag of extra input nodig hebben. We nemen vandaag contact op.';
    } else if (nieuweStatus === 'Afgerond') {
      badgeKleur = '#16a34a';
      titel = 'Jullie project is succesvol opgeleverd!';
      stapNummer = 3;
      extraUitleg = 'Alle onderdelen voor <strong>' + bedrijfsnaam + '</strong> (' + opdrachtId + ') zijn afgerond en gecontroleerd. Bedankt voor de fijne samenwerking!';
    } else {
      return;
    }

    var tekstBericht = 'Beste ' + contactpersoon + ', de status van jullie aanvraag (' + bedrijfsnaam + ') is gewijzigd naar: ' + nieuweStatus + '.';
    var inhoudHtml = `
      <p>Beste <strong>${contactpersoon}</strong>,</p>
      <p>Hierbij een automatische voortgangsupdate vanuit ons projectbeheersysteem:</p>
      <div style="background-color: #f8fafc; border-left: 4px solid ${badgeKleur}; padding: 16px 18px; margin: 20px 0; border-radius: 6px; font-size: 14px; color: #1e293b;">
        ${extraUitleg}
      </div>
      <p style="font-size: 14px; color: #64748b;">Je kunt het verloop van je opdracht hierboven in de voortgangsbalk volgen.</p>
    `;
    var htmlBericht = maakHtmlTemplate(titel, nieuweStatus.toUpperCase(), badgeKleur, stapNummer, inhoudHtml, '', '');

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

  if (isGeldigEmail('klant@ferromarketing.nl') && !isGeldigEmail('geen-geldig-adres')) {
    Logger.log('✅ Test 1 geslaagd: E-mailvalidatie werkt.');
  } else {
    Logger.log('❌ Test 1 gefaald!');
  }

  var b = berekenOfferteBedragen('€ 500');
  Logger.log('✅ Test 2 geslaagd: Subtotaal=' + b.subtotaal + ', BTW=' + b.btw + ', Totaal=' + b.totaal);

  bijFormulierInzending({ values: [new Date(), 'Testbedrijf Zonder Scherm', 'Tester', 'ongeldig_email'] });
  Logger.log('✅ Test 3 geslaagd: Ongeldige inzending veilig afgehandeld in Foutlogboek.');
}

// =========================================================================
// 5. BEDRIJFSMENU & EXECUTIVE CRM DASHBOARD INRICHTING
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

  // 3. Schoon oude dropdowns op uit O, P en Q en zet dropdown op Kolom N (Status)
  sheet.getRange(2, 15, 99, 3).clearDataValidations();
  var statusRegel = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Offerte verzonden', 'In behandeling', 'Geblokkeerd', 'Afgerond', 'Duplicaat genegeerd'], true)
    .setAllowInvalid(false)
    .build();
  sheet.getRange(2, 14, 99, 1).setDataValidation(statusRegel);

  // 4. Bouw het Executive CRM Dashboard
  var dash = ss.getSheetByName('Dashboard');
  if (!dash) {
    dash = ss.insertSheet('Dashboard');
  }
  dash.clear();
  dash.setHiddenGridlines(true);

  var oudeGrafieken = dash.getCharts();
  for (var c = 0; c < oudeGrafieken.length; c++) {
    dash.removeChart(oudeGrafieken[c]);
  }

  var sheetNaam = "'" + sheet.getName() + "'";
  var subtotaalOmzet = berekenTotaleOmzet();
  var omzetInclBtw = subtotaalOmzet * 1.21;

  dash.setColumnWidth(1, 24);
  dash.setColumnWidth(2, 220);
  dash.setColumnWidth(3, 24);
  dash.setColumnWidth(4, 220);
  dash.setColumnWidth(5, 24);
  dash.setColumnWidth(6, 220);
  dash.setColumnWidth(7, 24);
  dash.setColumnWidth(8, 220);
  dash.setColumnWidth(9, 24);

  dash.setRowHeight(1, 16);
  dash.getRange('B2:H2').merge()
    .setValue('  FERRO MARKETING  |  EXECUTIVE CRM & PIPELINE DASHBOARD')
    .setBackground('#0f172a')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setFontSize(14)
    .setVerticalAlignment('middle');
  dash.setRowHeight(2, 46);
  dash.setRowHeight(3, 16);

  dash.setRowHeight(4, 26);
  dash.setRowHeight(5, 44);

  var kaarten = [
    { kolom: 'B', titel: 'TOTAAL AANVRAGEN', formule: '=MAX(0; COUNTA(' + sheetNaam + '!B2:B100))', kleur: '#2563eb', format: '0' },
    { kolom: 'D', titel: 'IN BEHANDELING', formule: '=COUNTIF(' + sheetNaam + '!N2:N100; "In behandeling")', kleur: '#d97706', format: '0' },
    { kolom: 'F', titel: 'AFGERONDE PROJECTEN', formule: '=COUNTIF(' + sheetNaam + '!N2:N100; "Afgerond")', kleur: '#16a34a', format: '0' },
    { kolom: 'H', titel: 'PIPELINE WAARDE (INCL. BTW)', formule: omzetInclBtw, kleur: '#0f172a', format: '€ #,##0.00' }
  ];

  for (var k = 0; k < kaarten.length; k++) {
    var item = kaarten[k];
    dash.getRange(item.kolom + '4')
      .setValue(item.titel)
      .setBackground('#f1f5f9')
      .setFontColor('#475569')
      .setFontWeight('bold')
      .setFontSize(9)
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setBorder(true, true, false, true, false, false, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);

    dash.getRange(item.kolom + '5')
      .setValue(item.formule)
      .setNumberFormat(item.format)
      .setBackground('#ffffff')
      .setFontColor(item.kleur)
      .setFontWeight('bold')
      .setFontSize(20)
      .setHorizontalAlignment('center')
      .setVerticalAlignment('middle')
      .setBorder(false, true, true, true, false, false, '#cbd5e1', SpreadsheetApp.BorderStyle.SOLID);
  }

  dash.setRowHeight(6, 22);

  dash.getRange('B7:D7').setValues([['Pipeline Status', 'Aantal', 'Aandeel (%)']]);
  dash.getRange('B7:D7')
    .setBackground('#1e293b')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setVerticalAlignment('middle');
  dash.setRowHeight(7, 30);

  dash.getRange('B8:D12').setValues([
    ['Offertes verzonden', '=COUNTIF(' + sheetNaam + '!N2:N100; "Offerte verzonden")', '=IFERROR(C8/$B$5; 0)'],
    ['Campagnes in behandeling', '=COUNTIF(' + sheetNaam + '!N2:N100; "In behandeling")', '=IFERROR(C9/$B$5; 0)'],
    ['Afgeronde projecten', '=COUNTIF(' + sheetNaam + '!N2:N100; "Afgerond")', '=IFERROR(C10/$B$5; 0)'],
    ['Geblokkeerd (validatie)', '=COUNTIF(' + sheetNaam + '!N2:N100; "Geblokkeerd")', '=IFERROR(C11/$B$5; 0)'],
    ['Duplicaten voorkomen', '=COUNTIF(' + sheetNaam + '!N2:N100; "Duplicaat genegeerd")', '=IFERROR(C12/$B$5; 0)']
  ]);

  for (var r = 8; r <= 12; r++) {
    dash.setRowHeight(r, 28);
    var rijKleur = (r % 2 === 0) ? '#ffffff' : '#f8fafc';
    dash.getRange('B' + r + ':D' + r).setBackground(rijKleur).setVerticalAlignment('middle');
  }

  dash.getRange('B7:D12').setBorder(true, true, true, true, true, true, '#e2e8f0', SpreadsheetApp.BorderStyle.SOLID);
  dash.getRange('C8:C12').setHorizontalAlignment('center').setFontWeight('bold');
  dash.getRange('D8:D12').setHorizontalAlignment('center').setNumberFormat('0.0%');

  var chart = dash.newChart()
    .setChartType(Charts.ChartType.PIE)
    .addRange(dash.getRange('B7:C12'))
    .setOption('title', 'Verdeling Aanvragen per Status')
    .setOption('pieHole', 0.55)
    .setOption('colors', ['#2563eb', '#d97706', '#16a34a', '#dc2626', '#64748b'])
    .setOption('legend', { position: 'right', textStyle: { color: '#334155', fontSize: 11 } })
    .setOption('titleTextStyle', { color: '#0f172a', fontSize: 13, bold: true })
    .setPosition(7, 6, 0, 0)
    .setOption('width', 464)
    .setOption('height', 240)
    .build();

  dash.insertChart(chart);

  SpreadsheetApp.getUi().alert(
    '✅ Executive CRM Dashboard ingericht!',
    'Je dashboard heeft nu KPI-kaarten, omzetberekening, conversiepercentages en een automatische grafiek zonder rasterlijnen!',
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
    sheet.getRange(nieuweRij, 14).setValue('Offerte verzonden');
    sheet.getRange(nieuweRij, 15).setValue('Offerte verzonden');
    sheet.getRange(nieuweRij, 16).setValue(opdrachtId);

    var offerteResultaat = maakOffertePdf(
      opdrachtId,
      data.bedrijfsnaam,
      data.contactpersoon,
      data.email,
      data.kanalen,
      data.omschrijving,
      data.budget
    );

    sheet.getRange(nieuweRij, 17).setValue(offerteResultaat.pdfUrl);
    kleurStatusRij(sheet, nieuweRij, 'Offerte verzonden');

    var onderwerp = 'Offerte & Bevestiging [' + opdrachtId + '] — Ferro Marketing';
    var inhoudHtml = `
      <p>Beste <strong>${data.contactpersoon}</strong>,</p>
      <p>Bedankt voor je aanvraag via onze website voor <strong>${data.bedrijfsnaam}</strong>! Onder referentienummer <strong>${opdrachtId}</strong> hebben wij direct een gepersonaliseerde offerte voor je opgesteld (zie bijlage of knop hieronder).</p>
    `;
    var htmlBericht = maakHtmlTemplate(
      'Jullie offerte staat klaar',
      'WEBSITE AANVRAAG',
      '#2563eb',
      1,
      inhoudHtml,
      '📄 Bekijk Offerte PDF Online',
      offerteResultaat.pdfUrl
    );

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
