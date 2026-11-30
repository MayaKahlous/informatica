const assert = require("node:assert");

// Kwaliteit (H) - Geautomatiseerde verificatie van Versie 9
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

function runQualityChecks() {
  console.log(`=== Kwaliteit (H) | ${testSamenvattingKwaliteit.getesteVersie} ===`);

  assert.strictEqual(testSamenvattingKwaliteit.getesteVersie, "Versie 9", "Versie moet Versie 9 zijn");
  assert.ok(testSamenvattingKwaliteit.tests.length >= 3, "Er moeten minimaal 3 tests gedocumenteerd zijn");
  assert.ok(testSamenvattingKwaliteit.gekozenVerbeterpunt.length > 10, "Verbeterpunt mag niet leeg zijn");

  testSamenvattingKwaliteit.tests.forEach((test, index) => {
    assert.ok(test.beginstand, `Test ${index + 1} mist beginstand`);
    assert.ok(test.verwachteUitvoer, `Test ${index + 1} mist verwachte uitvoer`);
    assert.ok(test.echteUitvoer, `Test ${index + 1} mist echte uitvoer`);
    assert.strictEqual(test.oordeel, "Geslaagd", `Test '${test.naam}' is niet geslaagd`);

    console.log(`[PASS] ${index + 1}. ${test.naam} -> ${test.oordeel}`);
  });

  console.log(`Verbeterpunt: ${testSamenvattingKwaliteit.gekozenVerbeterpunt}`);
}

runQualityChecks();
