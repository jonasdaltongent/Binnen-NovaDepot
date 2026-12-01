#!/usr/bin/env python3
"""
maak_werkdocumenten.py
Genereert het materiaal voor ORLO les 18 "Wie is er nu binnen?" (Onthaal 1, NovaDepot, 3ORLO, 4ORLOa en 4ORLOb):

  ON1_Wie-is-er-binnen.docx        het werkdocument dat de leerling INLEVERT (een kopie per leerling)
  Bezoekers-NovaDepot.xlsx         het rekenblad: een tweede kopie per leerling (wordt in Classroom een Google-spreadsheet,
                                   de leerling zet er een filter op en levert het mee in)
  sleutel/ON1_... - verbetersleutel.docx   het ingevulde werkdocument voor Jonas (nooit op GitHub)

Gebruik:  python3 maak_werkdocumenten.py     (vereist python-docx, openpyxl en Pillow; huisstijl.py en go-dalton-gent.png
          staan ernaast)

LET OP bij aanpassen:
 - Alle namen en bedrijven zijn verzonnen (geen echte bedrijven of merken).
 - Het rekenblad en lesvoorbereiding § 4, § 14 en § 22 horen bij elkaar: 22 bezoekers, 7 zonder vertrek (nog binnen),
   waarvan 3 in het Magazijn. Wijzig je een rij, tel dan opnieuw (het script controleert de aantallen) en pas ANTWOORDEN aan.
 - Uren staan overal als tekst in de vorm 08:05. Een lege cel bij Vertrek = nog binnen: laat ze echt leeg.
 - Vraag 1 staat al ingevuld (grijs): het voorbeeld.
 - Elk antwoord staat in een eigen vak en hoort bij één criterium van § 22 (_afspraken/verbeteren.md).
"""
import os

import huisstijl as hs

HERE = os.path.dirname(os.path.abspath(__file__))
UIT = os.path.join(HERE, "ON1_Wie-is-er-binnen.docx")
REKENBLAD = os.path.join(HERE, "Bezoekers-NovaDepot.xlsx")
SLEUTEL = os.path.join(HERE, "sleutel", "ON1_Wie-is-er-binnen - verbetersleutel.docx")
B = hs.BREEDTE

# ---- Het rekenblad: één rij per bezoeker, op volgorde van aankomst.
# (naam, bedrijf, komt voor, afdeling, aankomst, vertrek) ; vertrek None = nog binnen
KOP = ["Datum", "Naam bezoeker", "Bedrijf", "Komt voor", "Afdeling", "Aankomst", "Vertrek"]
DATUM = "01-12-2026"
BEZOEKERS = [
    ("Dirk Maertens", "Schoonmaak Maertens", "Lotte Maes", "Kantoor", "08:05", "09:15"),
    ("Koen Peeters", "Pallethandel De Brug", "Sara Claes", "Magazijn", "08:20", "09:40"),
    ("Ilse Verhaeghe", "Koeltechniek Verhaeghe", "Bart Willems", "Magazijn", "08:35", "10:05"),
    ("Wim Goossens", "Brandblussers Goossens", "Tom Peeters", "Kantoor", "08:50", "09:30"),
    ("Sofie Lemmens", "Vervoer Lemmens", "Eva Dhondt", "Magazijn", "09:00", None),
    ("Jan Rooms", "Verpakkingen Rooms", "Bart Willems", "Magazijn", "09:10", "10:20"),
    ("Nathalie Claeys", "IT-Service Claeys", "Lotte Maes", "Kantoor", "09:25", "11:00"),
    ("Peter Willaert", "Kantoorinrichting Willaert", "Sara Claes", "Kantoor", "09:40", None),
    ("Marie Dewulf", "Veiligheid Dewulf", "Sara Claes", "Winkel", "09:55", "10:45"),
    ("Kris Pauwels", "Elektro Pauwels", "Tom Peeters", "Winkel", "10:10", "11:30"),
    ("Griet Vanhoutte", "Etiketten Vanhoutte", "Jef Claessens", "Magazijn", "10:30", "11:15"),
    ("Luc Mertens", "Heftrucks Mertens", "Eva Dhondt", "Magazijn", "10:45", None),
    ("Anja De Smet", "Catering De Smaak", "Lotte Maes", "Kantine", "11:00", "12:10"),
    ("Stef Verstraete", "Papierhandel Verstraete", "Tom Peeters", "Kantoor", "11:20", "12:00"),
    ("Els Peeters", "Koeltechniek Verhaeghe", "Bart Willems", "Magazijn", "11:45", "12:30"),
    ("Dries Wouters", "Catering De Smaak", "Lotte Maes", "Kantine", "12:30", None),
    ("Hilde Vermeulen", "Veiligheid Dewulf", "Eva Dhondt", "Winkel", "12:50", "13:40"),
    ("Bram Declercq", "Heftrucks Mertens", "Jef Claessens", "Magazijn", "13:05", "13:50"),
    ("Karen Hendrickx", "IT-Service Claeys", "Tom Peeters", "Kantoor", "13:20", None),
    ("Yves Michiels", "Etiketten Vanhoutte", "Bart Willems", "Magazijn", "13:40", None),
    ("Lien Baert", "Elektro Pauwels", "Sara Claes", "Winkel", "14:00", None),
    ("Tim Segers", "Verpakkingen Rooms", "Jef Claessens", "Kantoor", "14:20", "14:35"),
]

# Wat de verbetersleutel en de lesvoorbereiding moeten kloppen met (het script controleert het).
BINNEN = [b for b in BEZOEKERS if b[5] is None]
MAGAZIJN_BINNEN = [b for b in BINNEN if b[3] == "Magazijn"]
EERSTE_TOM = next(b for b in BEZOEKERS if b[2] == "Tom Peeters")
LOTTE = [b for b in BEZOEKERS if b[2] == "Lotte Maes"]
assert len(BEZOEKERS) == 22
assert len(BINNEN) == 7 and len(MAGAZIJN_BINNEN) == 3
assert all(b[4] < b[5] for b in BEZOEKERS if b[5])
assert [b[4] for b in BEZOEKERS] == sorted(b[4] for b in BEZOEKERS)
assert EERSTE_TOM[0] == "Wim Goossens"


def rekenblad():
    """Het rekenblad: één blad *Bezoekers*, koprij vet en bevroren (rij 1), geen filter (dat zet de leerling)."""
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font, PatternFill

    wb = Workbook()
    ws = wb.active
    ws.title = "Bezoekers"
    ws.append(KOP)
    for naam, bedrijf, voor, afd, aank, vertrek in BEZOEKERS:
        ws.append([DATUM, naam, bedrijf, voor, afd, aank, vertrek if vertrek else None])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="3C51A0")
        c.alignment = Alignment(vertical="center")
    for kolom, breedte in zip("ABCDEFG", (13, 20, 28, 16, 12, 11, 11)):
        ws.column_dimensions[kolom].width = breedte
    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 22
    wb.properties.title = "Bezoekers NovaDepot"
    wb.properties.creator = "Toegepaste Informatica"
    wb.save(REKENBLAD)


# De criteria van lesvoorbereiding § 22 (samen 20): 3 · 4 · 2 · 4 · 3 · 2 · 2
CRITERIA = [
    ("Deel 1: vraag 2 (naam en bedrijf) en vraag 3 (het aantal bezoekers) zijn juist.", 3),
    ("Deel 2: in je rekenblad staat een filter op Vertrek dat alleen de lege cellen toont.", 4),
    ("Deel 2: vraag 4 zegt hoeveel bezoekers er nog binnen zijn.", 2),
    ("Deel 2: in de lijst voor Sara staan de bezoekers die nog binnen zijn, met bedrijf en afdeling.", 4),
    ("Deel 3: vraag 7 geeft de namen van de bezoekers die nog in het magazijn zijn.", 3),
    ("Deel 3: vraag 8 geeft een juiste reden.", 2),
    ("Laatste deel: het codewoord en de exitvraag zijn ingevuld.", 2),
]


def werkdocument():
    """In de huisstijl van 26-11-2026 (huisstijl.py): per deel de opdracht en de vragen met cijfers. De uitleg staat op
    de lespagina, in het blauwe kader van de stap. Elk deel begint op een nieuw blad."""
    doc = hs.nieuw_document()
    doc.core_properties.title = "Onthaal 1 - Wie is er nu binnen - werkdocument"
    doc.core_properties.author = "Toegepaste Informatica"
    hs.kopblok(doc, "WIE IS ER NU BINNEN?", punten=20)

    hs.kader(doc, "NovaDepot, dinsdag 1 december, aan het onthaal", [
        ("Situatie:", "Bezoekers melden zich aan het onthaal. De antwoorden van het onthaalformulier staan in het rekenblad "
                      "Bezoekers-NovaDepot. Elke rij is één bezoeker."),
        ("Let op:", "Een lege cel bij Vertrek betekent: die bezoeker is nog binnen."),
    ])

    # ---- Deel 1: het rekenblad lezen
    hs.deel(doc, 1, "Het rekenblad lezen")
    hs.opdracht(doc, "Open het rekenblad Bezoekers-NovaDepot. Gebruik de koprij om de gegevens te vinden.")
    hs.vraag(doc, "1.  In welke kolom staat het uur van vertrek? Geef de letter. (Voorbeeld: al ingevuld.)")
    hs.tabel(doc, ["Kolom", "Waarom?"], [("G", "De koprij zegt Vertrek. Die staat in kolom G.")],
             [2.4, B - 2.4], invul=(0, 1), voorbeeld_rij=1)
    hs.vraag(doc, "2.  Wie kwam Tom Peeters als eerste bezoeken vandaag? Geef de naam en het bedrijf.")
    hs.tabel(doc, ["Naam bezoeker", "Bedrijf"], [("", "")], [B / 2, B / 2], invul=(0, 1), rijhoogte=1.1)
    hs.vraag(doc, "3.  Hoeveel bezoekers registreerden zich vandaag?")
    hs.antwoordvak(doc, 0.9)

    # ---- Deel 2: wie is er nog binnen?
    hs.deel(doc, 2, "Wie is er nog binnen?")
    hs.opdracht(doc, "Het is 14.40 uur: het brandalarm gaat. Zet in je rekenblad een filter op de kolom Vertrek. "
                     "Toon alleen de lege cellen.")
    hs.vraag(doc, "4.  Hoeveel bezoekers zijn er nog binnen?")
    hs.antwoordvak(doc, 0.9)
    hs.vraag(doc, "5.  Maak de lijst voor Sara Claes van de preventiedienst: wie is er nog binnen? "
                  "Typen mag, of kopiëren en plakken.")
    hs.tabel(doc, ["Naam bezoeker", "Bedrijf", "Afdeling"], [("", "", "")] * 7,
             [5.6, B - 5.6 - 3.4, 3.4], invul=(0, 1, 2), rijhoogte=0.9)
    v6 = hs.vraag(doc, "6.  Laat het filter staan in je rekenblad. Jonas kijkt het na.")
    v6.paragraph_format.keep_with_next = False   # anders springt ze mee naar het blad van deel 3

    # ---- Deel 3: wie is er nog in het magazijn?
    hs.deel(doc, 3, "Wie is er nog in het magazijn?")
    hs.opdracht(doc, "De brandweer vraagt eerst naar het magazijn. Filter nu ook op de kolom Afdeling: alleen Magazijn. "
                     "Het filter op Vertrek blijft staan.")
    hs.vraag(doc, "7.  Welke bezoekers zijn er nog in het magazijn? Geef hun namen.")
    hs.antwoordvak(doc, 1.8)
    hs.vraag(doc, "8.  Waarom moet het onthaal weten wie er binnen is? Eén zin, kort mag.")
    hs.antwoordvak(doc, 1.6)

    # ---- Laatste deel: klaar
    hs.deel(doc, None, "Klaar?")
    hs.opdracht(doc, "Typ het codewoord. Kruis aan wat klopt. Beantwoord de exitvraag.")
    hs.vraag(doc, "Het codewoord van de zelftest (stap 4 op de lespagina):")
    hs.antwoordvak(doc, 0.9)
    hs.controletabel(doc, CRITERIA)
    hs.vraag(doc, "Exitvraag: wat doe je in het rekenblad als je alle bezoekers weer wil zien?")
    hs.antwoordvak(doc, 1.4)

    # ---- Extra
    hs.deel(doc, None, "Extra — niet verplicht")
    hs.opdracht(doc, "Lotte Maes vraagt welke bezoekers vandaag voor haar kwamen. Filter op de kolom Komt voor.")
    hs.vraag(doc, "1.  Welke bezoekers kwamen voor Lotte Maes? Geef hun namen.")
    hs.antwoordvak(doc, 1.8)

    doc.save(UIT)


# ---- De verbetersleutel: hetzelfde werkdocument, elk lichtblauw vak ingevuld met het verwachte antwoord.
# Uit lesvoorbereiding § 14 en § 22. Het bestand komt in werkdocument/sleutel/ (niet op GitHub) en gaat met
# _tools/zet_sleutel_klaar.py als privé Google-document naar Jonas' Drive.
TELT_NIET = hs.TELT_NIET
SARA = [(b[0], b[1], b[3]) for b in BINNEN]
ANTWOORDEN = [
    # Deel 1, vraag 2 (2 punten: naam 1, bedrijf 1; vraag 3 = 1 punt)
    EERSTE_TOM[0] + TELT_NIET + "een tikfout in de naam; Koen of Els Peeters (dat zijn bezoekers, geen Tom Peeters).",
    EERSTE_TOM[1],
    # Deel 1, vraag 3 (1 punt)
    "22" + TELT_NIET + "23 (de koprij meegeteld): zie Typische fouten.",
    # Deel 2, vraag 4 (2 punten)
    "7",
    # Deel 2, vraag 5 (4 punten: ± 0,5 per juiste rij, afgerond naar boven)
]
for naam, bedrijf, afdeling in SARA:
    ANTWOORDEN += [naam, bedrijf, afdeling]
ANTWOORDEN[-1] += TELT_NIET + "de volgorde van de rijen, de opmaak, een tikfout in een naam."
ANTWOORDEN += [
    # Deel 3, vraag 7 (3 punten: 1 per bezoeker)
    ", ".join(b[0] for b in MAGAZIJN_BINNEN) + TELT_NIET + "de volgorde van de namen, een tikfout.",
    # Deel 3, vraag 8 (2 punten)
    "Bij brand (of evacuatie) moet het onthaal weten wie er nog binnen is, zodat niemand binnen blijft en ze buiten "
    "geteld kunnen worden." + TELT_NIET + "de zinsbouw; elke juiste reden telt (veiligheid, bezoekers kennen de weg niet, "
    "weten wie er buiten moet zijn).",
    # Laatste deel: codewoord (−2 als het leeg of fout is; een tikfout telt als juist)
    "VERZAMELPLAATS",
    # controletabel, kolom Klopt?
    *["x"] * len(CRITERIA),
    # exitvraag (telt alleen als ingevuld)
    "Het filter verwijderen (Gegevens › Filter verwijderen), of in het filtermenu alles aanvinken."
    + TELT_NIET + "de zinsbouw; elk antwoord dat zegt dat alle rijen weer zichtbaar worden.",
    # Extra (telt niet mee)
    ", ".join(b[0] for b in LOTTE),
]


def sleutel():
    hs.sleutel(UIT, SLEUTEL, ANTWOORDEN, titel="ON1 Wie is er nu binnen - verbetersleutel")


if __name__ == "__main__":
    rekenblad()
    print("Gemaakt: Bezoekers-NovaDepot.xlsx")
    werkdocument()
    print("Gemaakt: ON1_Wie-is-er-binnen.docx")
    sleutel()
    print("Gemaakt: sleutel/ON1_Wie-is-er-binnen - verbetersleutel.docx (niet op GitHub)")
