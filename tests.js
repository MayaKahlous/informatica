// Kwaliteit (H) - Testoverzicht voor Versie 9 (fictieve testgegevens)

const testSamenvattingKwaliteit = {
  getesteVersie: "Versie 9",
  project: "Landingspagina reclamebureau (Google Forms, Google Sheets & Google Apps Script)",
  tests: [
    {
      naam: "Gewone situatie (happy path)",
      beginstand: "Lege testrij in Google Sheets en een leeg Google Formulier.",
      invoer: {
        email: "eigen.testadres@voorbeeld.nl",
        overigeVelden: "Fictieve aanvraaggegevens (Jan de Vries)"
      },
      verwachteUitvoer:
        "Gegevens op de juiste plek in de tabel, bevestigingsmail ontvangen en voortgangsmail over de productie verstuurd.",
      echteUitvoer:
        "Gegevens in de tabel geplaatst, bevestigingsmail ontvangen en voortgangsmail over de productie verstuurd.",
      oordeel: "Geslaagd"
    },
    {
      naam: "Lastige situatie (foutief e-mailadres)",
      beginstand: "Leeg formulier, lege hoofdtabel en leeg foutenlogboek (tweede tabel).",
      invoer: {
        naam: "Sanne Bakker",
        email: "sanne.test@ongeldig"
      },
      verwachteUitvoer:
        "Fout geregistreerd in de tweede tabel (logboek) zonder dat het proces ongecontroleerd vastloopt.",
      echteUitvoer:
        "Inzending verscheen in de overzichtstabel en de fout werd gelogd in de tweede tabel (geen dataverlies en wel inzicht in de fout).",
      oordeel: "Geslaagd"
    },
    {
      naam: "Backendproef zonder scherm",
      beginstand: "Google Apps Script-editor geopend op de verwerkingsfunctie.",
      invoer: "Handmatige uitvoering van de scriptfunctie zonder het formulier in te vullen.",
      verwachteUitvoer: "Uitvoering voltooid zonder crashes of onafgevangen foutmeldingen.",
      echteUitvoer: "Uitvoeringslogboek toonde 'Uitvoering voltooid'.",
      oordeel: "Geslaagd"
    }
  ],
  gekozenVerbeterpunt:
    "Validatie op het e-mailveld in Google Forms (of een foutstatus in de overzichtstabel) toevoegen zodat typfouten in het e-mailadres direct opvallen."
};

function runQualitySummary() {
  console.log(`=== Kwaliteit (H) | ${testSamenvattingKwaliteit.getesteVersie} ===`);
  testSamenvattingKwaliteit.tests.forEach((test, index) => {
    console.log(`${index + 1}. ${test.naam} -> ${test.oordeel}`);
    console.log(`   Verwacht: ${test.verwachteUitvoer}`);
    console.log(`   Echt:     ${test.echteUitvoer}`);
  });
  console.log(`Verbeterpunt: ${testSamenvattingKwaliteit.gekozenVerbeterpunt}`);
}

if (require.main === module) {
  runQualitySummary();
}

module.exports = { testSamenvattingKwaliteit, runQualitySummary };

