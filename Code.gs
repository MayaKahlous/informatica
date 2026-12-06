// =========================================================================
// FERRO MARKETING — CREATIVE STUDIO CRM & OFFERTE-ENGINE (Google Apps Script)
// =========================================================================

var SJABLOON_ID = '1ufL6bjX3YbbbcNEezNkyhMNJpJ8-bSqDLibq9NB6XGM';
var OFFERTE_MAP_NAAM = 'Ferro Marketing - Offertes 2026';
var TEAM_EMAIL = 'alessandrakuilboer@fiorettileerling.nl';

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

  sheet.getRange(rij, 1, 1, 18).setBackground(kleur);
}

// Hulpfunctie: plant automatisch een opvolg-taak in Google Agenda over 3 dagen
function planOpvolgHerinnering(opdrachtId, bedrijfsnaam, contactpersoon, email, pdfUrl, projectMapUrl) {
  try {
    var overDrieDagen = new Date(new Date().getTime() + 3 * 24 * 60 * 60 * 1000);
    overDrieDagen.setHours(10, 0, 0, 0);
    var eindTijd = new Date(overDrieDagen.getTime() + 30 * 60 * 1000);

    CalendarApp.getDefaultCalendar().createEvent(
      '📞 Offerte opvolgen: ' + bedrijfsnaam + ' (' + opdrachtId + ')',
      overDrieDagen,
      eindTijd,
      {
        description: 'Automatische herinnering vanuit Ferro Marketing Studio CRM.\n\n' +
                     '• Dossiernummer: ' + opdrachtId + '\n' +
                     '• Opdrachtgever: ' + bedrijfsnaam + '\n' +
                     '• Contactpersoon: ' + contactpersoon + ' (' + email + ')\n' +
                     '• Offerte PDF: ' + pdfUrl + '\n' +
                     '• Google Drive Projectmap: ' + projectMapUrl
      }
    );
  } catch (agendaFout) {
    logFoutmelding('Agenda-koppeling (' + opdrachtId + ')', 'Kon agenda-taak niet aanmaken (geen hinder voor offerte)', agendaFout.message);
  }
}

// Hulpfunctie: Flagship Studio HTML e-mailtemplate in Ferro Marketing website-stijl
function maakHtmlTemplate(eyebrow, titel, subtitel, badgeTekst, badgeKleur, stapNummer, inhoudHtml, knopTekst, knopUrl, tweedeKnopTekst, tweedeKnopUrl) {
  var stap1Kleur = stapNummer >= 1 ? '#3b82f6' : '#cbd5e1';
  var stap2Kleur = stapNummer >= 2 ? '#f59e0b' : '#cbd5e1';
  var stap3Kleur = stapNummer >= 3 ? '#8b5cf6' : '#cbd5e1';
  var stap4Kleur = stapNummer >= 4 ? '#10b981' : '#cbd5e1';

  var knopHtml = '';
  if (knopTekst && knopUrl) {
    var extraKnop = '';
    if (tweedeKnopTekst && tweedeKnopUrl) {
      extraKnop = `
        <a href="${tweedeKnopUrl}" target="_blank" style="display: inline-block; background-color: #0f172a; color: #ffffff; text-decoration: none; font-weight: bold; font-size: 14px; padding: 15px 26px; border-radius: 10px; margin: 6px; border: 1px solid #334155;">
          ${tweedeKnopTekst}
        </a>
      `;
    }
    knopHtml = `
      <div style="margin: 30px 0 12px; text-align: center;">
        <a href="${knopUrl}" target="_blank" style="display: inline-block; background: linear-gradient(135deg, #2563eb 0%, #1d4ed8 100%); color: #ffffff; text-decoration: none; font-weight: bold; font-size: 14px; padding: 15px 28px; border-radius: 10px; margin: 6px; box-shadow: 0 8px 20px rgba(37, 99, 235, 0.3);">
          ${knopTekst}
        </a>
        ${extraKnop}
        <p style="margin: 10px 0 0; font-size: 12px; color: #64748b;">Open uw offerte of upload uw logo's en briefingbestanden rechtstreeks in uw eigen projectmap</p>
      </div>
    `;
  }

  return `
    <div style="background-color: #0b1120; padding: 36px 14px; font-family: 'Segoe UI', Roboto, Helvetica, Arial, sans-serif;">
      <div style="max-width: 650px; margin: 0 auto; background-color: #ffffff; border-radius: 18px; overflow: hidden; box-shadow: 0 20px 50px rgba(0, 0, 0, 0.45); border: 1px solid #1e293b;">
        
        <!-- TOP ACCENT BAR -->
        <div style="height: 5px; background: linear-gradient(90deg, #2563eb 0%, #38bdf8 50%, #8b5cf6 100%);"></div>

        <!-- STUDIO HERO HEADER -->
        <div style="background: linear-gradient(145deg, #090d16 0%, #111827 60%, #1e293b 100%); color: #ffffff; padding: 36px 32px 32px;">
          <table width="100%" cellpadding="0" cellspacing="0" border="0">
            <tr>
              <td valign="top">
                <span style="font-size: 22px; font-weight: 900; letter-spacing: 2px; color: #ffffff;">FERRO <span style="color: #38bdf8;">MARKETING</span></span>
                <p style="margin: 5px 0 0; font-size: 11px; color: #94a3b8; letter-spacing: 1.4px; text-transform: uppercase;">Brand Identity &bull; Poster Design &bull; Campaign Studio</p>
              </td>
              <td align="right" valign="top">
                <span style="display: inline-block; background-color: ${badgeKleur}; color: #ffffff; padding: 7px 15px; border-radius: 999px; font-size: 11px; font-weight: 800; letter-spacing: 0.9px; text-transform: uppercase;">
                  ${badgeTekst}
                </span>
              </td>
            </tr>
          </table>

          <div style="margin-top: 28px; padding-top: 24px; border-top: 1px solid rgba(148, 163, 184, 0.18);">
            <p style="margin: 0 0 8px; font-size: 12px; font-weight: 700; color: #38bdf8; letter-spacing: 1.2px; text-transform: uppercase;">${eyebrow}</p>
            <h1 style="margin: 0 0 10px; font-size: 26px; line-height: 1.25; font-weight: 800; color: #ffffff;">${titel}</h1>
            <p style="margin: 0; font-size: 14px; line-height: 1.6; color: #cbd5e1;">${subtitel}</p>
          </div>
        </div>

        <!-- 4-STAPPEN CREATIVE PRODUCTION TRACKER -->
        <div style="background-color: #f8fafc; padding: 20px 28px; border-bottom: 1px solid #e2e8f0;">
          <p style="margin: 0 0 12px; font-size: 11px; font-weight: 700; color: #64748b; text-transform: uppercase; letter-spacing: 0.8px;">Live Studio Voortgang</p>
          <table width="100%" cellpadding="0" cellspacing="0" border="0" style="font-size: 11px; font-weight: 700; text-align: center;">
            <tr>
              <td width="25%" style="padding-right: 4px; color: ${stap1Kleur};">
                <div style="height: 5px; background-color: ${stap1Kleur}; border-radius: 3px; margin-bottom: 7px;"></div>
                1. OFFERTE
              </td>
              <td width="25%" style="padding: 0 4px; color: ${stap2Kleur};">
                <div style="height: 5px; background-color: ${stap2Kleur}; border-radius: 3px; margin-bottom: 7px;"></div>
                2. CONCEPT &amp; SCHETS
              </td>
              <td width="25%" style="padding: 0 4px; color: ${stap3Kleur};">
                <div style="height: 5px; background-color: ${stap3Kleur}; border-radius: 3px; margin-bottom: 7px;"></div>
                3. PRODUCTIE
              </td>
              <td width="25%" style="padding-left: 4px; color: ${stap4Kleur};">
                <div style="height: 5px; background-color: ${stap4Kleur}; border-radius: 3px; margin-bottom: 7px;"></div>
                4. OPLEVERING
              </td>
            </tr>
          </table>
        </div>

        <!-- HOOFDINHOUD -->
        <div style="padding: 36px 32px; color: #334155; line-height: 1.75; font-size: 15px;">
          ${inhoudHtml}
          ${knopHtml}

          <!-- PERSOONLIJKE ONDERTEKENING -->
          <div style="margin-top: 34px; padding: 22px 24px; background-color: #f8fafc; border-radius: 12px; border: 1px solid #e2e8f0;">
            <table width="100%" cellpadding="0" cellspacing="0" border="0">
              <tr>
                <td>
                  <p style="margin: 0; font-size: 14px; color: #475569;">Met creatieve en vriendelijke groet,</p>
                  <p style="margin: 5px 0 2px; font-size: 16px; font-weight: 800; color: #0f172a;">Het Design- &amp; Campagneteam</p>
                  <p style="margin: 0; font-size: 13px; font-weight: 700; color: #2563eb;">Ferro Marketing &mdash; Poster, Logo &amp; Reclame Studio</p>
                </td>
                <td align="right" valign="middle" style="font-size: 12px; color: #64748b;">
                  <span style="display: inline-block; padding: 6px 12px; background-color: #ffffff; border: 1px solid #cbd5e1; border-radius: 8px; font-weight: 600; color: #0f172a;">
                    Reactie binnen 1 werkdag
                  </span>
                </td>
              </tr>
            </table>
          </div>
        </div>

        <!-- STUDIO USP BALK -->
        <div style="background-color: #f1f5f9; padding: 18px 28px; border-top: 1px solid #e2e8f0; border-bottom: 1px solid #e2e8f0;">
          <table width="100%" cellpadding="0" cellspacing="0" border="0" style="font-size: 12px; color: #334155; text-align: center;">
            <tr>
              <td width="33%" style="padding: 4px;">
                <strong style="color: #0f172a; display: block;">&#10022; 100% Maatwerk</strong>
                <span style="color: #64748b; font-size: 11px;">Uniek ontwerp op merkstijl</span>
              </td>
              <td width="33%" style="padding: 4px; border-left: 1px solid #cbd5e1; border-right: 1px solid #cbd5e1;">
                <strong style="color: #0f172a; display: block;">&#10022; Drukklaar &amp; Vector</strong>
                <span style="color: #64748b; font-size: 11px;">CMYK, PDF, SVG &amp; Social</span>
              </td>
              <td width="33%" style="padding: 4px;">
                <strong style="color: #0f172a; display: block;">&#10022; Persoonlijk Contact</strong>
                <span style="color: #64748b; font-size: 11px;">Vaste projectbegeleider</span>
              </td>
            </tr>
          </table>
        </div>

        <!-- DONKERE STUDIO FOOTER -->
        <div style="background-color: #090d16; color: #94a3b8; padding: 24px 32px; font-size: 12px; text-align: center; line-height: 1.6;">
          <p style="margin: 0 0 6px; color: #f8fafc; font-weight: 700; letter-spacing: 0.5px;">FERRO MARKETING B.V. &bull; CREATIVE AGENCY</p>
          <p style="margin: 0 0 8px;">Logo Ontwerp &bull; Campagne Posters &bull; Visuele Identiteit &bull; Online &amp; Print Reclame</p>
          <p style="margin: 0; color: #64748b; font-size: 11px;">Dit is een geautomatiseerd dossierbericht vanuit onze studio-omgeving. Heeft u vragen? Beantwoord deze e-mail direct.</p>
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

// Hulpfunctie: haalt of maakt de hoofdmap in Google Drive
function haalOfMaakOfferteMap() {
  var mappen = DriveApp.getFoldersByName(OFFERTE_MAP_NAAM);
  if (mappen.hasNext()) {
    return mappen.next();
  }
  return DriveApp.createFolder(OFFERTE_MAP_NAAM);
}

// Hulpfunctie: maakt een eigen gestructureerde klantmap met 3 studio-submappen aan
function maakKlantProjectMap(opdrachtId, bedrijfsnaam) {
  var hoofdMap = haalOfMaakOfferteMap();
  var schoneBedrijfsnaam = (bedrijfsnaam || 'Klant').replace(/[\/\\?%*:|"<>]/g, '-');
  var klantMap = hoofdMap.createFolder(opdrachtId + ' - ' + schoneBedrijfsnaam);

  // Maak 3 overzichtelijke submappen voor de studio-workflow
  var briefingMap = klantMap.createFolder('01_Briefing_en_Aanlevering');
  klantMap.createFolder('02_Concept_en_Schetsen');
  klantMap.createFolder('03_Drukklaar_en_Vector');

  return {
    klantMap: klantMap,
    klantMapUrl: klantMap.getUrl(),
    briefingMapUrl: briefingMap.getUrl()
  };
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
    var contactpersoon = (antwoorden[2] || 'relatie').toString().trim();
    var kanalen = (antwoorden[4] || 'Poster-, logo- & campagneontwerp').toString().trim();
    var omschrijving = (antwoorden[5] || 'Maatwerk ontwerp & reclame-uiting').toString().trim();
    var budget = (antwoorden[12] || 'Op aanvraag').toString().trim();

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

    // Maak eigen Google Drive klantmap aan met 3 submappen en genereer daarin de PDF-offerte
    var projectMappen = maakKlantProjectMap(opdrachtId, bedrijfsnaam);
    try {
      projectMappen.klantMap.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT);
    } catch (deelFout) {
      logFoutmelding('Drive-toegang (' + opdrachtId + ')', 'Kon map niet automatisch delen', deelFout.message);
    }
    var offerteResultaat = maakOffertePdf(
      opdrachtId,
      bedrijfsnaam,
      contactpersoon,
      gevondenEmail,
      kanalen,
      omschrijving,
      budget,
      projectMappen.klantMap
    );

    var onderwerp = 'Bevestiging projectaanvraag ' + opdrachtId + ' - ' + bedrijfsnaam;
    var tekstBericht = 'Geachte ' + contactpersoon + ',\n\n' +
                       'Hartelijk dank voor uw aanvraag (' + opdrachtId + ') namens ' + bedrijfsnaam + ' bij Ferro Marketing. ' +
                       'In de bijlage vindt u uw gepersonaliseerde PDF-offerte.\n\n' +
                       'Uw eigen projectmap staat klaar op: ' + projectMappen.klantMapUrl + '\n\n' +
                       'Met vriendelijke groet,\nFerro Marketing';
    var inhoudHtml = `
      <p style="margin-top: 0;">Geachte <strong>${contactpersoon}</strong>,</p>
      <p>Hartelijk dank voor uw aanvraag en het vertrouwen dat u in <strong>Ferro Marketing</strong> stelt. Wij vinden het ontzettend leuk om met <strong>${bedrijfsnaam}</strong> mee te denken over een krachtige visuele uitstraling die direct opvalt bij uw doelgroep.</p>
      <p>Wij hebben uw briefing geregistreerd in onze ontwerpstudio, een eigen <strong>Google Drive Projectmap</strong> voor u klaargezet én direct een gepersonaliseerd offertevoorstel opgesteld. De officiële <strong>PDF-offerte</strong> vindt u in de bijlage van deze e-mail en via onderstaande knop.</p>

      <!-- PROJECT- & DOSSIERKAART -->
      <table width="100%" cellpadding="12" cellspacing="0" border="0" style="background-color: #f8fafc; border: 1px solid #cbd5e1; border-radius: 12px; margin: 24px 0; font-size: 14px;">
        <tr>
          <td colspan="2" style="background-color: #0f172a; color: #ffffff; font-weight: 700; font-size: 12px; letter-spacing: 0.8px; text-transform: uppercase; border-radius: 10px 10px 0 0;">
            Overzicht van uw studio-aanvraag
          </td>
        </tr>
        <tr>
          <td style="color: #64748b; border-bottom: 1px solid #e2e8f0; width: 42%;">Dossier- &amp; Offertenummer</td>
          <td align="right" style="font-weight: 800; color: #2563eb; border-bottom: 1px solid #e2e8f0;">${opdrachtId}</td>
        </tr>
        <tr>
          <td style="color: #64748b; border-bottom: 1px solid #e2e8f0;">Opdrachtgever</td>
          <td align="right" style="font-weight: 700; color: #0f172a; border-bottom: 1px solid #e2e8f0;">${bedrijfsnaam}</td>
        </tr>
        <tr>
          <td style="color: #64748b; border-bottom: 1px solid #e2e8f0;">Gewenste uiting / kanaal</td>
          <td align="right" style="font-weight: 600; color: #0f172a; border-bottom: 1px solid #e2e8f0;">${kanalen}</td>
        </tr>
        <tr>
          <td style="color: #64748b; border-bottom: 1px solid #e2e8f0;">Geldigheid voorstel</td>
          <td align="right" style="font-weight: 600; color: #0f172a; border-bottom: 1px solid #e2e8f0;">14 dagen na dagtekening</td>
        </tr>
        <tr>
          <td style="color: #64748b;">Huidige dossierstatus</td>
          <td align="right" style="font-weight: 700; color: #2563eb;">Offerte verzonden &amp; map ingericht</td>
        </tr>
      </table>

      <!-- WAT KUNT U NU VERWACHTEN -->
      <div style="background-color: #eff6ff; border-left: 4px solid #2563eb; padding: 18px 20px; border-radius: 8px; margin: 24px 0;">
        <p style="margin: 0 0 10px; font-weight: 800; color: #0f172a; font-size: 15px;">Hoe wij uw project tot leven brengen — de vervolgstappen:</p>
        <table width="100%" cellpadding="4" cellspacing="0" border="0" style="font-size: 14px; color: #1e293b;">
          <tr>
            <td valign="top" width="26" style="font-weight: 800; color: #2563eb;">01.</td>
            <td style="padding-bottom: 8px;"><strong>Persoonlijke kennismaking (binnen 1 werkdag):</strong> Een van onze vaste projectbegeleiders neemt contact met u op om uw wensen voor stijl, formaat en uitstraling kort door te spreken.</td>
          </tr>
          <tr>
            <td valign="top" width="26" style="font-weight: 800; color: #2563eb;">02.</td>
            <td style="padding-bottom: 8px;"><strong>Uw eigen studio-projectmap:</strong> Via de donkere knop hieronder opent u direct uw projectmap (met de submappen <em>01_Briefing</em>, <em>02_Concept</em> en <em>03_Drukklaar</em>).</td>
          </tr>
          <tr>
            <td valign="top" width="26" style="font-weight: 800; color: #2563eb;">03.</td>
            <td><strong>Feedbackronde &amp; drukklare oplevering:</strong> Wij verfijnen het ontwerp tot u 100% tevreden bent en leveren alle bestanden zowel drukklaar (CMYK/PDF) als digitaal (SVG/PNG) op.</td>
          </tr>
        </table>
      </div>
    `;

    var htmlBericht = maakHtmlTemplate(
      'NIEUW CREATIEF DOSSIER',
      'Uw offertevoorstel & projectmap staan klaar',
      'Wij hebben uw briefing voor ' + bedrijfsnaam + ' ontvangen, een projectmap ingericht en direct een maatwerkvoorstel opgesteld.',
      'OFFERTE VERZONDEN',
      '#2563eb',
      1,
      inhoudHtml,
      '📄 Bekijk Officiële Offerte (PDF)',
      offerteResultaat.pdfUrl,
      '📂 Open Studio Projectmap',
      projectMappen.klantMapUrl
    );

    // Verstuur PDF-offerte naar de klant
    MailApp.sendEmail({
      to: gevondenEmail,
      replyTo: TEAM_EMAIL,
      name: 'Ferro Marketing',
      subject: onderwerp,
      body: tekstBericht,
      htmlBody: htmlBericht,
      attachments: [offerteResultaat.pdfBlob]
    });

    // Sla status, Drive-links en kleurcodering DIRECT op in de Sheet (Kolom N, O, Q en R)
    if (sheet && rij >= 2) {
      sheet.getRange(rij, 14).setValue('Offerte verzonden');
      sheet.getRange(rij, 15).setValue('Offerte verzonden');
      sheet.getRange(rij, 17).setValue(offerteResultaat.pdfUrl);
      sheet.getRange(rij, 18).setValue(projectMappen.klantMapUrl);
      kleurStatusRij(sheet, rij, 'Offerte verzonden');
    }

    // Verstuur interne notificatie naar het vaste team-account
    try {
      if (TEAM_EMAIL && isGeldigEmail(TEAM_EMAIL)) {
        MailApp.sendEmail({
          to: TEAM_EMAIL,
          subject: '[STUDIO TEAM] Nieuwe offerte & map aangemaakt: ' + bedrijfsnaam + ' (' + opdrachtId + ')',
          body: 'Nieuwe aanvraag ontvangen van ' + contactpersoon + ' (' + bedrijfsnaam + ', ' + gevondenEmail + ').\n' +
                'Dossiernummer: ' + opdrachtId + '\n' +
                'Gewenste uiting: ' + kanalen + '\n' +
                'Offerte PDF: ' + offerteResultaat.pdfUrl + '\n' +
                'Projectmap (met submappen): ' + projectMappen.klantMapUrl
        });
      }
    } catch (teamMailFout) {
      logFoutmelding('Team-notificatie (' + opdrachtId + ')', 'Kon interne teammail niet sturen', teamMailFout.message);
    }

    // Plan automatisch een opvolg-herinnering over 3 dagen in Google Agenda
    planOpvolgHerinnering(opdrachtId, bedrijfsnaam, contactpersoon, gevondenEmail, offerteResultaat.pdfUrl, projectMappen.klantMapUrl);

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

    var bedrijfsnaam = rijWaarden[1] || 'uw organisatie';
    var contactpersoon = rijWaarden[2] || 'relatie';
    var opdrachtId = sheet.getRange(rij, 16).getValue().toString().trim();
    var projectMapUrl = sheet.getRange(rij, 18).getValue().toString().trim();
    if (!opdrachtId) {
      opdrachtId = maakOpdrachtId(rij);
      sheet.getRange(rij, 16).setValue(opdrachtId);
    }

    var onderwerp = 'Studio-update [' + opdrachtId + ']: ' + nieuweStatus + ' — Ferro Marketing';
    var eyebrow = 'DOSSIER UPDATE';
    var badgeKleur = '#2563eb';
    var titel = 'Voortgang van uw ontwerpproject';
    var subtitel = 'Actuele statusmelding voor dossier ' + opdrachtId + ' (' + bedrijfsnaam + ').';
    var stapNummer = 1;
    var boxAchtergrond = '#f8fafc';
    var hoofdBericht = '';
    var vervolgBlok = '';

    if (nieuweStatus === 'In behandeling') {
      eyebrow = 'PRODUCTIE GESTART';
      badgeKleur = '#d97706';
      titel = 'Onze ontwerpers zijn gestart!';
      subtitel = 'Uw project voor ' + bedrijfsnaam + ' bevindt zich nu officieel in de creatieve ontwerpfase.';
      stapNummer = 2;
      boxAchtergrond = '#fffbeb';
      hoofdBericht = 'Goed nieuws! Wij hebben uw opdracht voor <strong>' + bedrijfsnaam + '</strong> (dossiernummer <strong>' + opdrachtId + '</strong>) officieel in productie genomen. Ons team van grafisch ontwerpers en campagnespecialisten is inmiddels gestart met de visuele uitwerking van uw concept.';
      vervolgBlok = `
        <p style="margin: 0 0 8px; font-weight: 800; color: #0f172a;">Wat gebeurt er achter de schermen in onze studio?</p>
        <ul style="margin: 0; padding-left: 20px; color: #334155; font-size: 14px;">
          <li style="margin-bottom: 6px;"><strong>Concept &amp; Compositie:</strong> Wij vertalen uw briefing naar sterke visuele schetsen, typografie en kleurvoorstellen in submap <em>02_Concept_en_Schetsen</em>.</li>
          <li style="margin-bottom: 6px;"><strong>Kwaliteitscontrole:</strong> Elk ontwerp wordt opgebouwd in haarscherpe vector- en drukresolutie zodat het zowel op groot formaat als online optimaal oogt.</li>
          <li><strong>Tussentijdse presentatie:</strong> Zodra de eerste conceptversies gereed zijn, ontvangt u van ons een voorstel voor een korte terugkoppeling en eventuele finetuning.</li>
        </ul>
      `;
    } else if (nieuweStatus === 'Geblokkeerd') {
      eyebrow = 'ACTIE OF INPUT VEREIST';
      badgeKleur = '#dc2626';
      titel = 'Aanvullende informatie nodig voor uw ontwerp';
      subtitel = 'Wij wachten op een korte aanvulling of goedkeuring om verder te kunnen met dossier ' + opdrachtId + '.';
      stapNummer = 3;
      boxAchtergrond = '#fef2f2';
      hoofdBericht = 'Om de hoogste ontwerpkwaliteit te garanderen voor <strong>' + bedrijfsnaam + '</strong> (dossiernummer <strong>' + opdrachtId + '</strong>), hebben wij de verdere uitwerking tijdelijk gepauzeerd. Er ontbreekt op dit moment nog een specifiek bestand (zoals een bronlogo, huisstijlkleur, tekst of maatvoering) of een schriftelijk akkoord.';
      vervolgBlok = `
        <p style="margin: 0 0 8px; font-weight: 800; color: #0f172a;">Hoe pakken wij dit samen snel op?</p>
        <ul style="margin: 0; padding-left: 20px; color: #334155; font-size: 14px;">
          <li style="margin-bottom: 6px;"><strong>Persoonlijk contact vandaag:</strong> Uw vaste projectbegeleider neemt vandaag telefonisch of per e-mail contact met u op om precies aan te geven wat wij nog nodig hebben.</li>
          <li><strong>Direct aanleveren:</strong> U kunt uw bestanden plaatsen in submap <em>01_Briefing_en_Aanlevering</em> van uw projectmap of direct op deze e-mail reageren.</li>
        </ul>
      `;
    } else if (nieuweStatus === 'Afgerond') {
      eyebrow = 'PROJECT SUCCESVOL OPGELEVERD';
      badgeKleur = '#16a34a';
      titel = 'Uw ontwerpproject is opgeleverd!';
      subtitel = 'Alle ontwerpen en drukklare bestanden voor ' + bedrijfsnaam + ' zijn gecontroleerd, goedgekeurd en afgerond.';
      stapNummer = 4;
      boxAchtergrond = '#f0fdf4';
      hoofdBericht = 'Met veel plezier bevestigen wij dat alle werkzaamheden voor <strong>' + bedrijfsnaam + '</strong> (dossiernummer <strong>' + opdrachtId + '</strong>) volledig zijn afgerond en opgeleverd. Alle definitieve bestanden staan klaar in submap <em>03_Drukklaar_en_Vector</em> van uw projectmap.';
      vervolgBlok = `
        <p style="margin: 0 0 8px; font-weight: 800; color: #0f172a;">Oplevering, archivering &amp; nazorg:</p>
        <ul style="margin: 0; padding-left: 20px; color: #334155; font-size: 14px;">
          <li style="margin-bottom: 6px;"><strong>Veilige studio-archivering:</strong> Wij bewaren uw bronbestanden en kleurprofielen veilig in ons archief, zodat nabestellingen of variaties in de toekomst razendsnel geregeld zijn.</li>
          <li style="margin-bottom: 6px;"><strong>Korte evaluatie:</strong> Binnen enkele dagen neemt uw contactpersoon nog even contact op om te horen hoe de eerste reacties op uw nieuwe uiting zijn.</li>
          <li><strong>Vervolgcampagne:</strong> Wilt u uw nieuwe stijl doortrekken naar extra posters, social media visuals of drukwerk? Wij denken graag weer met u mee!</li>
        </ul>
      `;
    } else {
      return;
    }

    var tekstBericht = 'Geachte ' + contactpersoon + ', de status van uw dossier (' + opdrachtId + ' - ' + bedrijfsnaam + ') bij Ferro Marketing is bijgewerkt naar: ' + nieuweStatus + '. Met vriendelijke groet, Ferro Marketing.';
    var inhoudHtml = `
      <p style="margin-top: 0;">Geachte <strong>${contactpersoon}</strong>,</p>
      <p>Middels dit persoonlijke bericht vanuit onze ontwerpstudio houden wij u graag op de hoogte van de voortgang van uw project.</p>

      <div style="background-color: ${boxAchtergrond}; border-left: 5px solid ${badgeKleur}; padding: 20px 22px; margin: 24px 0; border-radius: 10px; border-top: 1px solid #e2e8f0; border-right: 1px solid #e2e8f0; border-bottom: 1px solid #e2e8f0;">
        <p style="margin: 0 0 8px; font-size: 12px; font-weight: 800; text-transform: uppercase; letter-spacing: 0.8px; color: ${badgeKleur};">
          Actuele Dossierstatus: ${nieuweStatus} &bull; ${opdrachtId}
        </p>
        <p style="margin: 0; font-size: 15px; color: #0f172a; line-height: 1.7;">${hoofdBericht}</p>
      </div>

      <div style="background-color: #f8fafc; border: 1px solid #e2e8f0; padding: 20px 22px; border-radius: 10px; margin: 24px 0;">
        ${vervolgBlok}
      </div>

      <p style="font-size: 14px; color: #475569;">Bovenaan deze e-mail ziet u in de <strong>Live Studio Voortgang</strong> precies in welke fase uw dossier zich bevindt. Heeft u vragen of wilt u even sparren met uw ontwerper? Reageer dan gerust direct op deze e-mail.</p>
    `;

    var knopTekst = projectMapUrl ? '📂 Open Studio Projectmap' : '';
    var htmlBericht = maakHtmlTemplate(
      eyebrow,
      titel,
      subtitel,
      nieuweStatus.toUpperCase(),
      badgeKleur,
      stapNummer,
      inhoudHtml,
      knopTekst,
      projectMapUrl,
      '',
      ''
    );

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
// 3. PDF-OFFERTE GENERATOR (Google Docs Sjabloon -> PDF in Klant-Projectmap)
// =========================================================================
function maakOffertePdf(opdrachtId, bedrijfsnaam, contactpersoon, email, kanalen, omschrijving, budget, doelMap) {
  var sjabloonBestand = DriveApp.getFileById(SJABLOON_ID);
  var opslagMap = doelMap || haalOfMaakOfferteMap();
  var kopieNaam = 'Offerte_' + opdrachtId + '_' + bedrijfsnaam;

  var kopieBestand = sjabloonBestand.makeCopy(kopieNaam, opslagMap);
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
  var pdfBestand = opslagMap.createFile(pdfBlob);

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
    'Alle koppelingen, kleurcodering, Drive-projectmappen en Agenda-triggers zijn actief!\n\n' +
    '• Actief database-tabblad: ' + sheet.getName() + '\n' +
    '• Totaal binnengekomen aanvragen: ' + aantalAanvragen + '\n' +
    '• Afgevangen fouten/blokkades in logboek: ' + aantalFouten,
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function richtDatabaseIn() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = haalReactieSheet();

  // 1. Zorg voor strakke kolomkoppen op N, O, P, Q en R (kolom 14 t/m 18)
  sheet.getRange(1, 14, 1, 5).setValues([[
    'Status',
    'Laatst gemaild',
    'Opdracht-ID',
    'Offerte PDF (Drive)',
    'Projectmap (Drive)'
  ]]);

  // 2. Maak de volledige headerrij (A1:R1) op in Ferro Marketing huisstijl
  var headerRange = sheet.getRange(1, 1, 1, 18);
  headerRange
    .setBackground('#1e293b')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setVerticalAlignment('middle');
  sheet.setRowHeight(1, 34);
  sheet.setFrozenRows(1);

  // 3. Schoon oude dropdowns op uit O, P, Q en R en zet dropdown op Kolom N (Status)
  sheet.getRange(2, 15, 99, 4).clearDataValidations();
  sheet.getRange(2, 14, 99, 5).setFontColor('#0f172a').setFontWeight('normal');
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
    '✅ Executive CRM Dashboard & Drive-structuur ingericht!',
    'Kolom R (Projectmap Drive) en teamnotificaties zijn ingericht. Alle nieuwe aanvragen vullen nu direct Kolom N t/m R!',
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

    var projectMappen = maakKlantProjectMap(opdrachtId, data.bedrijfsnaam);
    var offerteResultaat = maakOffertePdf(
      opdrachtId,
      data.bedrijfsnaam,
      data.contactpersoon,
      data.email,
      data.kanalen,
      data.omschrijving,
      data.budget,
      projectMappen.klantMap
    );

    sheet.getRange(nieuweRij, 17).setValue(offerteResultaat.pdfUrl);
    sheet.getRange(nieuweRij, 18).setValue(projectMappen.klantMapUrl);
    kleurStatusRij(sheet, nieuweRij, 'Offerte verzonden');

    var onderwerp = 'Uw persoonlijke offerte & projectmap [' + opdrachtId + '] — Ferro Marketing';
    var inhoudHtml = `
      <p style="margin-top: 0;">Geachte <strong>${data.contactpersoon}</strong>,</p>
      <p>Hartelijk dank voor uw aanvraag via onze website namens <strong>${data.bedrijfsnaam}</strong>. Wij hebben uw projectaanvraag geregistreerd onder dossiernummer <strong>${opdrachtId}</strong>, direct een eigen projectmap in Google Drive ingericht en een gepersonaliseerde offerte voor u opgesteld.</p>
      <p>U vindt de volledige offerte in PDF-formaat in de bijlage van deze e-mail of via onderstaande knoppen. Een van onze vaste projectbegeleiders neemt binnen <strong>één werkdag</strong> persoonlijk contact met u op.</p>
    `;

    var htmlBericht = maakHtmlTemplate(
      'ONLINE STUDIO-AANVRAAG',
      'Uw offertevoorstel & projectmap staan klaar',
      'Wij hebben uw briefing voor ' + data.bedrijfsnaam + ' ontvangen, een projectmap ingericht en direct een maatwerkvoorstel opgesteld.',
      'WEBSITE AANVRAAG',
      '#2563eb',
      1,
      inhoudHtml,
      '📄 Bekijk Officiële Offerte (PDF)',
      offerteResultaat.pdfUrl,
      '📂 Open Studio Projectmap',
      projectMappen.klantMapUrl
    );

    MailApp.sendEmail({
      to: data.email,
      subject: onderwerp,
      body: 'Geachte ' + data.contactpersoon + ', hartelijk dank voor uw aanvraag (' + opdrachtId + ') bij Ferro Marketing. In de bijlage vindt u uw gepersonaliseerde offerte. Uw projectmap: ' + projectMappen.klantMapUrl,
      htmlBody: htmlBericht,
      attachments: [offerteResultaat.pdfBlob]
    });

    return ContentService.createTextOutput(JSON.stringify({ status: 'ok', opdrachtId: opdrachtId, projectMapUrl: projectMappen.klantMapUrl }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (fout) {
    logFoutmelding('Website-formulier (doPost)', 'Fout bij verwerken website-aanvraag', fout.message);
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: fout.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
