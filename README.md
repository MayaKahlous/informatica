# 🚀 Ferro Marketing — Geautomatiseerd Studio CRM & Offertesysteem

## Klantwens

Ferro Marketing is een creatief reclame- en ontwerpbureau (logo's, posters en campagnes) dat zijn offerte- en projectproces wil automatiseren. Wanneer een klant een aanvraag instuurt, wil het bureau dat er automatisch een uniek dossiernummer (`Opdracht-ID`) wordt aangemaakt, een gepersonaliseerde PDF-offerte met 21% BTW wordt gegenereerd, een gestructureerde Google Drive-projectmap wordt ingericht en de klant direct een bevestigingsmail én automatische status-updates ontvangt.

## Hoofdissues

* [[D] Klantvraag en ontwerp (#14)](https://github.com/MayaKahlous/informatica/issues/14)
* [[E] Bouw en eerste tests (#18)](https://github.com/MayaKahlous/informatica/issues/18)
* [[I] Verbetering en hertests (#20)](https://github.com/MayaKahlous/informatica/issues/20)
* [[M] Uitleg en samenwerking (#21)](https://github.com/MayaKahlous/informatica/issues/21)

## Zo gebruik je het

1. **Start bij het aanvraagformulier (of de website):** Open de [Live Website & Aanvraagformulier](https://mayakahlous.github.io/informatica/) en vul als klant een nieuwe aanvraag in met bedrijfsnaam, contactpersoon, een geldig e-mailadres en het gewenste budget.
2. **Automatische verwerking & resultaat:** Binnen enkele seconden verschijnt de aanvraag in de [Google Sheets Database](https://docs.google.com/spreadsheets/d/1v4pFO9YCxTah6K7xeOyanGI1GlK_m5u6mppTwLbjY7M/edit?pli=1&gid=1751855187#gid=1751855187) (`Form_Responses2`) met een uniek `Opdracht-ID` (`FM-2026-...`) in **kolom P**, status `Offerte verzonden` in **kolom N**, een link naar de gegenereerde **PDF-offerte** in **kolom Q** en een link naar de **Google Drive-projectmap** (met 3 submappen) in **kolom R**. Tegelijk ontvangt de klant de offerte per e-mail en wordt in Google Agenda een opvolg-herinnering ingepland.
3. **Status bijwerken & lastige gevallen testen:** Wijzig in **kolom N** (`Status`) de waarde naar `In behandeling`, `Geblokkeerd` of `Afgerond` ➡️ de rij kleurt mee en de klant ontvangt direct een voortgangsmail. Dubbele statusmails (via **kolom O**), dubbele aanvragen binnen 10 minuten en ongeldige e-mailadressen worden automatisch geblokkeerd en gelogd in het tabblad `Foutlogboek`.

## Code en demo

* [Broncode (`Code.gs`)](https://github.com/MayaKahlous/informatica/blob/main/Code.gs)
* [Frontend (`index.html`)](https://github.com/MayaKahlous/informatica/blob/main/index.html)
* [Open de demo (Live Website & Formulier)](https://mayakahlous.github.io/informatica/)
* [Open de demo (Google Sheets Database & Dashboard)](https://docs.google.com/spreadsheets/d/1v4pFO9YCxTah6K7xeOyanGI1GlK_m5u6mppTwLbjY7M/edit?pli=1&gid=1751855187#gid=1751855187)

## 🏗️ Architectuur & Functies (`Code.gs`)

Ons systeem bestaat uit strak gekoppelde Google-diensten aangestuurd vanuit `Code.gs`:

1. **Google Aanvraagformulier & Website (Frontend):** Klanten vullen online hun bedrijfsgegevens, wensen, kanalen en budget in.
2. **Google Sheets Database (`Form_Responses2`):** Centrale opslag met automatische nummering (`FM-2026-...` in kolom P), kleurcodering per status en een apart tabblad `Foutlogboek`.
3. **Google Apps Script Backend (`Code.gs`):**
   * `bijFormulierInzending(e)`: Verwerkt nieuwe aanvragen, blokkeert ongeldige e-mails of duplicaten binnen 10 minuten en verstuurt de HTML-welkomstmail met bijlage.
   * `maakKlantProjectMap(...)`: Maakt automatisch een eigen Google Drive-projectmap aan met drie vaste submappen (`01_Briefing_en_Aanlevering`, `02_Concept_en_Schetsen`, `03_Drukklaar_en_Vector`) en deelt deze via linktoegang zonder extra spam-notificaties.
   * `maakOffertePdf(...)`: Vult het Google Docs-sjabloon met klantgegevens en automatische 21% BTW-berekening en slaat deze op als PDF.
   * `bijStatusWijziging(e)`: Verstuurt bij wijziging in **kolom N** een gekleurde Studio voortgangsmail en voorkomt dubbele mails via **kolom O** (`Laatst gemaild`).
   * `planOpvolgHerinnering(...)`: Plant automatisch een opvolg-taak over 3 dagen in Google Agenda.
   * `richtDatabaseIn()`: Bouwt het live `Dashboard` (KPI-kaarten, pipeline-waarde incl. BTW en cirkeldiagram) en stelt de gegevensvalidatie in.

---

## 👥 Het Team (Ferro Marketing & Product)

| Rol | Naam | GitHub Account | Verantwoordelijkheden in dit project |
| :--- | :--- | :--- | :--- |
| **Chef Kwaliteit** | Maya | [@MayaKahlous](https://github.com/MayaKahlous) | Opstellen testplan, uitvoeren van gewone & lastige tests, geautomatiseerde GitHub Actions checks (`tests.js`) en controle op hertests (Issues C, H, K, M). |
| **Chef Marketing** | Anastasia | [@AnastasiaIro](https://github.com/AnastasiaIro) | Uitwerken klantvraag, klantwaarde, e-mailcommunicatie en projectpresentatie (Issues D, G, J, O). |
| **Chef Product** | Alessandra | [@alessandrakuilboer](https://github.com/alessandrakuilboer) | Ontwerpen en bouwen van de geautomatiseerde backend-pipeline (`Code.gs`), PDF-offertegeneratie, Drive-koppeling en frontend-integratie (Issues B, F, I, N). |
| **Manager** | Livia | [@LiviaHuang1102](https://github.com/LiviaHuang1102) | Projectplanning, afstemming tussen rollen, bewaken van deadlines, eindcontroles en reflectie op samenwerking (Issues A, E, L, P). |
