# 🚀 Ferro Marketing — Geautomatiseerd Aanvraag- & Statussysteem



Welkom bij de repository van **Ferro Marketing** (SE 2 Informatica). Dit systeem automatiseert onze volledige klantintake, orderregistratie, status-updates per e-mail en live voortgangsrapportage.



---



## 🏗️ Architectuur & Werking



Ons systeem werkt zonder losse, ongebruikte bestanden en bestaat uit vier strak gekoppelde onderdelen:



1. **Google Aanvraagformulier (Frontend):** Klanten vullen online hun bedrijfsgegevens, wensen, doelgroep, budget en deadline in.

2. **Google Sheets Database (`Formulierreacties 2`):** Alle antwoorden komen direct in een overzichtelijke tabel terecht en krijgen automatisch een uniek `Opdracht-ID` (bijv. `FM-2026-001`) in **kolom P**.

3. **Google Apps Script Backend (`Code.gs`):**

   * Verstuurt direct een professionele HTML-bevestigingsmail zodra een klant het formulier instuurt (`bijFormulierInzending`).

   * Verstuurt automatisch een gekleurde HTML status-mail zodra een medewerker de status in **kolom N** wijzigt naar *In behandeling*, *Geblokkeerd* of *Afgerond* (`bijStatusWijziging`).

   * Voorkomt dubbele e-mails via controle-kolom O (`Laatst gemaild`) en logt ongeldige invoer of lege rijen automatisch in een apart tabblad **`Foutlogboek`**.

4. **Live `Dashboard`:** Telt automatisch het totaal aantal aanvragen en toont de verdeling per status in een live cirkeldiagram.



---



## 🧪 Demo & Test-handleiding



1. **Gewone situatie testen:**

   * Open het **Google Aanvraagformulier** en vul fictieve gegevens in met een geldig e-mailadres.

   * Bekijk de nieuwe rij in tabblad `Formulierreacties 2` (inclusief gegenereerd `Opdracht-ID` in kolom P) en controleer de ontvangen HTML-bevestigingsmail.

   * Wijzig de status in **kolom N** naar `In behandeling` of `Afgerond` ➡️ de klant ontvangt direct een status-mail en het `Dashboard` telt live op.



2. **Lastige situatie testen (Foutafhandeling):**

   * Kies in **kolom N** op een lege rij een status, of klik twee keer achter elkaar op dezelfde status.

   * Het systeem stuurt **geen** dubbele of foutieve mail, bestaande klantgegevens blijven ongewijzigd en de blokkade verschijnt netjes in het tabblad **`Foutlogboek`**.



---



## 🔗 Belangrijke Links & Projectbestanden



* **Backend Code & Beslisregels:** [Code.gs](./Code.gs) *(Apps Script met triggers, e-mailvalidatie, HTML-templates en foutlogboek)*
* **Google Aanvraagformulier (Frontend):** [Open Live Website & Formulier](https://mayakahlous.github.io/informatica/)
* **Google Sheets Database & Dashboard:** [Open Ferro Marketing Database](https://docs.google.com/spreadsheets/d/1v4pF09YCxTah6K7xeOyanGI1GlK_m5u6mppTwLbjY7M/edit?gid=1751855187#gid=1751855187)
* **Project Issues & Testbewijs:** Zie het tabblad **Issues** bovenin deze repository (Issues D, E, I en M).
* **Project Issues & Testbewijs:** Zie het tabblad **Issues** bovenin deze repository (Issues D, E, I en M).



---



## 👥 Het Team (Ferro Marketing & Product)



| Rol | Naam | GitHub Account | Verantwoordelijkheden in dit project |

| :--- | :--- | :--- | :--- |

| **Chef Kwaliteit** | Maya | [@MayaKahlous](https://github.com/MayaKahlous) | Opstellen testplan, uitvoeren van gewone & lastige tests, en controle op hertests (Issues C, H, K, M). |

| **Chef Marketing** | Anastasia | [@AnastasiaIro](https://github.com/AnastasiaIro) | Uitwerken klantvraag, klantwaarde, e-mailcommunicatie en projectpresentatie (Issues D, G, J, O). |

| **Chef Product** | Alessandra | [@alessandrakuilboer](https://github.com/alessandrakuilboer) | Ontwerp en bouw van `Code.gs` (triggers, validatie, HTML-mails, `Foutlogboek`) en het live `Dashboard` (Issues B, F, I, N). |

| **Manager** | Livia | [@LiviaUsername](https://github.com/LiviaUsername) | Planning, voortgangsbewaking, integratie van onderdelen en eindcontrole van alle Issues (Issues A, E, L, P). |



---



📬 **Contact:** Vragen over het systeem of een projectaanvraag? Neem contact op met het Ferro Marketing-ontwikkelteam via deze repository.
