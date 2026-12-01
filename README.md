# Handleiding voor de leraar — Les 18: Wie is er nu binnen? (Onthaal 1)

<!-- Beginvragen (stap 1 van CONTEXT.md), beantwoord door Jonas op 01-12-2026:
     klassen 3ORLO, 4ORLOa, 4ORLOb · les 18 van het jaarplan (module 4), uur 1 van W13: 4ORLOb di 1-12 (8ste uur),
     3ORLO di 1-12 (9de uur), 4ORLOa wo 2-12 (4de uur); "Ja, vandaag al" · les 17 (formulier) is nooit gemaakt en vervalt
     ("Les 18 + 19 zoals gepland"): les 18 start met een rekenblad met fictieve antwoorden van het onthaalformulier ·
     vorige les: E1 (les 15) en het afwerkuur → lesstart met een herkenbare situatie (brandoefening) · lokaal 18,
     Windows 11 · werkdocument volgens de standaard, het rekenblad als tweede kopie per leerling (geen zip). -->

**Vak:** Toegepaste Informatica
**Doelgroep:** 3ORLO, 4ORLOa en 4ORLOb — 2de graad Organisatie en logistiek, arbeidsmarktgerichte finaliteit
**Lesduur:** 1 × 50 minuten: **10 minuten instructie + 40 minuten keuzewerktijd**
**Context:** NovaDepot (fictief), het onthaal en een brandoefening: de bezoekerslijst in een rekenblad filteren voor Sara Claes van de preventiedienst
**Waar:** lokaal 18 (Windows 11)
**Lesdag:** 4ORLOb di 1 december 2026 (8ste uur, 14.35–15.25) · 3ORLO di 1 december (9de uur, 15.25–16.15) · 4ORLOa wo 2 december (4de uur, 11.15–12.05)
**Kernleerplandoelen:** `BK2_02.11.02` · `BV2_04.03` · voorbereidend `BK2_02.05.03`
**Opdracht in Classroom:** *Onthaal 1 — Wie is er nu binnen?*, onderwerp *Digitale competenties*, 20 punten, deadline vrijdag 4 december 2026, 20.00 uur
**Titel in Classroom:** Onthaal 1 — Wie is er nu binnen? · **Werkdocument:** ON1_Wie-is-er-binnen · **Rekenblad:** Bezoekers-NovaDepot

## 1. Inhoud van het pakket

```text
W13 - Les 18 - ORLO - Wie is er nu binnen/
├── index.html              de lespagina: startpagina in beelden · route · drie stappen · Inleveren · checklist (8 taken)
├── presentatie.html        6 dia's voor het bord; dia 1 is de vaste startdia, dia 6 heeft kloktijden uit de planning
├── css/style.css           opmaak van de lespagina (onderaan: de tekeningen van het rekenblad en het filtermenu)
├── css/slides.css          opmaak van de dia's
├── js/script.js, js/slides.js   interactie (zelftest + codewoord VERZAMELPLAATS in stap 4, kloktijden)
├── assets/                 logo's NovaDepot en GO! Dalton Gent, lettertypes (OFL), mascotte, video/inleveren.mp4
├── werkdocument/
│   ├── ON1_Wie-is-er-binnen.docx          het werkdocument dat de leerling INLEVERT (een kopie per leerling)
│   ├── Bezoekers-NovaDepot.xlsx           het rekenblad (22 bezoekers): een tweede kopie per leerling, wordt een Google-spreadsheet
│   ├── maak_werkdocumenten.py             genereert beide en de verbetersleutel
│   ├── huisstijl.py, go-dalton-gent.png   de huisstijl van het werkdocument
│   └── sleutel/                           de verbetersleutel (niet op GitHub)
├── lesvoorbereiding.md     de lesvoorbereiding (28 punten + bronnenonderzoek)
├── dalton-lesfiche.html    de Dalton-lesfiche (instructie 10 + KWT 40)
├── lesdoelen.json, classroom.json, README.md
```

Geen zip: het rekenblad is een **tweede kopie per leerling** in de opdracht, naast het werkdocument. Beide gaan samen mee bij **Inleveren**.

### 1b. Hoe de lespagina werkt

Volgens de regels van 26-11-2026: één kern (een filter in een rekenblad), drie delen, één nieuwe handeling (het filter), de uitleg in een
blauw kader onderaan elke stap, zes dia's. Elke stap **begint** met *Maak deel n in je werkdocument.*; de vette regels hebben hoogstens 8 woorden.

- **Startpagina**: *Wat heb je nodig?* in vier beelden (opdracht, lespagina, rekenblad, werkdocument), *Dit maak je vandaag*, *Na deze les kan je*, *Vast?*.
- **Stap 1** *Het rekenblad lezen*: rij, kolom, cel, koprij, met een tekening van het rekenblad. **Stap 2** *Wie is er nog binnen?*: **Gegevens › Een filter maken**,
  filtericoon bij *Vertrek*, **Wissen**, **(Leeg)**, **OK**, met tekeningen van het filtermenu. **Stap 3** *Wie is er nog in het magazijn?*: tweede filter op *Afdeling*.
  **Stap 4** *Inleveren*: zelftest van drie vragen, dan het codewoord **VERZAMELPLAATS** en de stappen om in te leveren.
- Alle beelden zijn tekeningen in HTML en CSS (geen schermafbeeldingen, geen filmpjes behalve het inlevermoment).
- **Geen AI-hulp** (`data-ai-hulp="uit"`).

## 2. Klaarzetten

### Stap 1 — Publiceren via GitHub Pages

Repository `jonasdaltongent/Binnen-NovaDepot`, Pages op branch `main`, map `/ (root)`:
- **Lespagina:** <https://jonasdaltongent.github.io/Binnen-NovaDepot/>
- **Presentatie:** <https://jonasdaltongent.github.io/Binnen-NovaDepot/presentatie.html>

### Stap 2 — De opdracht in Classroom, met de koppeling

De opdracht staat als **concept** klaar in `3ORLO 2027 - Informatica`, `4ORLOa 2027 - Informatica` en `4ORLOb 2027 - Informatica` (de ids staan in `_index/logboek.md`).
Inplannen: een half uur vóór het lesuur (4ORLOb di 1-12 om 14.05, 3ORLO di 1-12 om 14.55, 4ORLOa wo 2-12 om 10.45).

| | Opdracht: **Onthaal 1 — Wie is er nu binnen?** |
|---|---|
| **Onderwerp** | Digitale competenties |
| **Bijlage 1** | de link naar de lespagina |
| **Bijlage 2** | `ON1_Wie-is-er-binnen` (Google-document) — **Een kopie maken voor elke leerling** |
| **Bijlage 3** | `Bezoekers-NovaDepot` (Google-spreadsheet) — **Een kopie maken voor elke leerling** |
| **Punten / deadline** | 20 · vrijdag 4 december 2026, 20.00 uur |

### Stap 3 — Met de hand, als de koppeling niet werkt

Upload `werkdocument/ON1_Wie-is-er-binnen.docx` en `werkdocument/Bezoekers-NovaDepot.xlsx` in Drive (**Nieuw** › **Bestand uploaden**). Maak in Classroom een
opdracht met **Bijvoegen** › **Link** (de lespagina) en twee keer **Bijvoegen** › **Drive** (**Een kopie maken voor elke leerling**), 20 punten, deadline vr 4-12 om 20.00 uur.

### Afvinklijst vóór de les

- [ ] De lespagina en presentatie staan online (HTTP 200).
- [ ] De opdracht is gepubliceerd (of ingepland) in de drie klassen.
- [ ] Open het rekenblad één keer vanuit de opdracht en probeer het filter uit (zie 2b: de namen in het filtermenu).
- [ ] Het wachtwoord van de klascomputers op het bord (staat nooit op een dia).
- [ ] Open `presentatie.html` op **dia 1** terwijl de leerlingen binnenkomen.
- [ ] Kopieer de Dalton-lesfiche uit `dalton-lesfiche.html` naar je planner.

### 2b. Nagelezen klikpaden

| Handeling | Klikpad / naam | Bron |
|---|---|---|
| Een filter maken | **Gegevens** › **Een filter maken** (of rechtsklikken › **Een filter maken**) | [Docs 3540681](https://support.google.com/docs/answer/3540681?hl=nl), gelezen op 01-12-2026 |
| Op een kolom filteren | het filtericoon in de cel › **Filteren op waarden** (vinkje weghalen) › **OK** | idem |
| Het filter weg | **Gegevens** › **Filter verwijderen** | idem |
| **Wissen**, **Alle N selecteren**, **(Leeg)** in de lijst van **Filteren op waarden** | boven de lijst de links **Alle N selecteren** (N = het aantal verschillende waarden: 16 bij *Vertrek*, 4 bij *Afdeling*) en **Wissen**; een lege cel heet **(Leeg)**; ernaast *N tonen* | nagelezen in Spreadsheets (Nederlands), hoofdsessie, 01-12-2026 |
| Rijnummers bij een actief filter | op de pagina staat alleen dat ze **verspringen** (niet de kleur): kleur nog na te kijken | — |
| Inleveren | **Inleveren** › venster **Je werk inleveren?** › **Inleveren** | `_afspraken/klikpaden.md` |

## 3. Het verloop van de les

### Instructie en demo (10 minuten, dia 1–6)

- **Dia 1 (0–1'):** *Zo start je.* Wacht tot de meesten de lespagina open hebben.
- **Dia 2 (1–4'):** de brandoefening: *op welke lijst staat een bezoeker?* → het onthaal (**2**). Eén zin over het formulier op de tablet en het rekenblad, en één zin over privacy.
- **Dia 3 (4–5'):** het bericht van Sara en het werkdocument als skelet.
- **Dia 4 (5–8'):** demo: rij, kolom, cel, koprij; **Gegevens › Een filter maken**; filter op *Vertrek* met **Wissen** en **(Leeg)**; de rijnummers verspringen; weer alles zien. Deel 1 niet voordoen.
- **Dia 5 (8–10'):** *Wissen en meteen OK, zonder iets aan te vinken: wat zie ik?* → **2** (geen enkele bezoeker).
- **Dia 6 (10'):** *Zo werk je verder.* Stap 1 (het rekenblad openen, 3') doen ze nu samen: duim omhoog.

### Keuzewerktijd (40 minuten)

- **Rondgang stap 1:** Tom Peeters gelezen in *Komt voor* (niet in *Naam bezoeker*)? De koprij niet meegeteld?
- **Rondgang stap 2:** echt een filter gezet en **(Leeg)** aangevinkt, niet rijen met de hand gewist?
- **Rondgang stap 3:** staat het filter op *Vertrek* nog naast dat op *Afdeling*?
- **Laatste minuut:** de exitvraag in het laatste deel; wie niet klaar is, levert toch in of werkt thuis af vóór vr 4-12 20.00 uur.

## 4. Verbetersleutel

Het ingevulde werkdocument staat in `werkdocument/sleutel/` (niet op GitHub; privé in Drive via `zet_sleutel_klaar.py`). Per criterium van § 22 (samen 20):

- **Codewoord** in het laatste deel: **VERZAMELPLAATS** (leeg of fout = −2; een tikfout telt als juist).
- **Deel 1 (3 punten):** vraag 2 = **Wim Goossens, Brandblussers Goossens** (naam 1, bedrijf 1; rij 5 van het rekenblad, de eerste rij met *Tom Peeters* in *Komt voor*); vraag 3 = **22** (1). Niet: 23 (de koprij meegeteld).
- **Deel 2, het filter (4 punten):** in het ingeleverde rekenblad staat een filter op *Vertrek* dat alleen de lege cellen toont (zie je het filter niet, dan 0; rijen met de hand gewist = 0).
- **Deel 2, vraag 4 (2 punten):** **7**.
- **Deel 2, vraag 5 (5 punten, −1 per ontbrekende of foute bezoeker, minimum 0):** de 7 bezoekers die nog binnen zijn, met bedrijf en afdeling: Sofie Lemmens (Vervoer Lemmens, Magazijn), Peter Willaert (Kantoorinrichting Willaert, Kantoor), Luc Mertens (Heftrucks Mertens, Magazijn), Dries Wouters (Catering De Smaak, Kantine), Karen Hendrickx (IT-Service Claeys, Kantoor), Yves Michiels (Etiketten Vanhoutte, Magazijn), Lien Baert (Elektro Pauwels, Winkel).
- **Deel 3, vraag 7 (3 punten):** **Sofie Lemmens, Luc Mertens, Yves Michiels** (1 per bezoeker).
- **Deel 3, vraag 8 (2 punten):** een juiste reden (veiligheid bij brand of evacuatie, weten wie er buiten moet zijn, de bezoekers kennen de weg niet).
- **Laatste deel (1 punt):** de exitvraag juist (het filter verwijderen of alles weer aanvinken). Het codewoord geeft geen punten: leeg of fout = −2 (`_afspraken/evaluatie-en-privacy.md`).

Wat niet telt: een tikfout in een naam, hoofdletters, de opmaak van de tabel, de volgorde van de namen, de zinsbouw. Aftrek volgens `_afspraken/evaluatie-en-privacy.md`.

### Essentiële fouten — geef hier altijd feedback op

- Een bezoeker **vergeten** die nog binnen is (in een echte evacuatie blijft iemand binnen).
- Het filter **niet gezet**: de rijen met de hand gewist of verborgen.
- **Wissen zonder (Leeg)**: er blijft niets over, en de leerling antwoordt "0".

## 5. Schermafbeeldingen (optioneel)

Alle beelden zijn tekeningen in HTML en CSS (het rekenblad, het filtericoon, het filtermenu, de tabbladen van Chrome, de opdracht in Classroom). Echte schermafbeeldingen van
Spreadsheets zijn niet gemaakt (tijdsdruk); `assets/screenshots/LEESMIJ.md` houdt dat bij.

## 6. Het materiaal opnieuw maken

```bash
cd "/Volumes/Littlecisboy/Google drive/Toegepaste Informatica/2026-2027/W13 - Les 18 - ORLO - Wie is er nu binnen/werkdocument" && python3 maak_werkdocumenten.py
```

Het script maakt ook het rekenblad en de **verbetersleutel**. Zet de sleutel daarna privé in je Drive:

```bash
cd "/Volumes/Littlecisboy/Google drive/Toegepaste Informatica" && python3 _tools/zet_sleutel_klaar.py "2026-2027/W13 - Les 18 - ORLO - Wie is er nu binnen" && python3 _tools/maak_overzicht.py
```

## 7. Leerplandoelen in je jaaroverzicht

`lesdoelen.json` (klasgroep `ORLO`): `BK2_02.11.02` (kern) · `BV2_04.03` (kern) · `BK2_02.05.03` (voorbereidend). De pre-push hook werkt `Leerplandoelen 2026-2027.xlsx` bij.

## 8. Wat nog moet blijken in de klas

- **De namen in het filtermenu:** nagelezen op 01-12-2026 (**Wissen**, **Alle N selecteren**, **(Leeg)**). Let op: een volledig lege rij breekt het bereik van het filter af; het rekenblad heeft er geen.
- **De rijnummers bij een filter:** op de pagina staat dat ze verspringen; de kleur is niet beschreven.
- **Het rekenblad als kopie per leerling:** opent het vlot vanuit de opdracht, en bewaart het filter bij **Inleveren**? Ziet de verbetertool het filter in de ingeleverde kopie?
- **Tijd:** past deel 2 (filter, lijst met 7 rijen typen) in 14 minuten?
- **Het filter weer weghalen:** staat alleen in de demo; zeggen de leerlingen het bij de exitvraag?
- **Tom Peeters en de Peeters:** zoeken leerlingen in *Komt voor* of in *Naam bezoeker*?
- **Het bericht van de leerlingen over de formuliervoorstelling:** les 17 vervalt; begrijpen ze dat de antwoorden "vanzelf" in het rekenblad komen?
- **Niet goedgekeurd:** `_vakinhoud/rekenblad.md` is een concept van 01-12-2026 (Jonas keurt het één keer goed).
