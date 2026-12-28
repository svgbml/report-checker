# Report Checker

Kijkt een Word-verslag na op dingen die je zelf makkelijk mist:

- **Bronnen:** verwijzingen die niet in de literatuurlijst staan, bronnen die je nergens noemt, en jaartallen of namen die verschillen
- **Figuren en tabellen:** figuren die je nergens noemt, verwijzingen naar een figuur die niet bestaat, en dubbele nummers
- **Eenheden:** `ml` naast `mL`, `50ul` naast `50 µL`, `sec` in plaats van `s`, en komma's en punten door elkaar in getallen
- **Afkortingen:** nergens uitgelegd, pas later uitgelegd, dubbel uitgelegd of daarna niet meer gebruikt, en een afkortingenlijst die niet klopt
- **Koppen:** overgeslagen niveaus, koppen zonder tekst, één losse subkop, verkeerde nummers en een verouderde inhoudsopgave
- **Getallen:** open het Excel- of CSV-bestand met je metingen erbij en het programma zoekt de getallen uit je resultaten daarin op, ook als gemiddelde, standaarddeviatie of som
- **Rubric:** plak je beoordelingscriteria erbij en het programma zoekt per punt op wat te tellen is; de rest vink je zelf af

Het werkt met vaste regels, zonder AI. Je verslag blijft op je eigen computer.

*English: checks a Word report for citations missing from the reference list, figures never mentioned in the text, inconsistent units, unexplained abbreviations and heading mistakes, looks up the numbers of your results in your Excel file, and goes through a rubric you paste in. Runs offline in your browser; use the English button at the top right. Works on Dutch and English reports.*

<!-- screenshots:start -->
<img src="docs/screenshots/overview.png" alt="Report Checker met het verzonnen voorbeeldverslag: links de gevonden punten, rechts het verslag met markeringen" width="1200">
<!-- screenshots:end -->

## Gebruiken

1. Download `Report-Checker.html` bij [Releases](../../releases/latest).
2. Dubbelklik op het bestand. Het opent in je browser en werkt ook zonder internet.
3. Sleep je verslag (`.docx`) in het venster.

Klik op een punt om de plek in je verslag te zien. Je Excel-bestand open je bij *Getallen*, of sleep je in het venster, ook samen met je verslag. Verbeter het in Word, sla op en open het bestand opnieuw. Het programma verandert zelf niets aan je verslag.

## Updates

Het programma zoekt hoogstens één keer per dag bij GitHub naar een nieuwe versie en zet die klaar. Met *Bijwerken* vervang je in Chrome en Edge het programma zelf; andere browsers slaan het nieuwe bestand op als download. Uitzetten kan bij *Uitleg*.

Zoeken kan alleen als er geen verslag open is. Zodra je een verslag opent, blokkeert de browser elke verbinding, tot je op *Leegmaken* klikt. Er gaat dus niets uit je verslag naar internet.

Had je al een versie van vóór 1.1.0? Die heeft geen updater, dus download de nieuwe één keer zelf.

## Waar je op moet letten

- Het herkent verwijzingen met naam en jaartal (APA) en met nummers (Vancouver, IEEE). Voetnoten als bronvermelding herkent het niet.
- Het kijkt of een bron in de lijst staat, niet of de bron bestaat of klopt met wat je schrijft.
- Een figuur telt pas mee als er een bijschrift met een nummer bij staat, zoals `Figuur 1`.
- Koppen herkent het aan de Word-stijlen Kop 1, Kop 2 enzovoort. Nummers die Word zelf toevoegt, staan niet in de tekst en worden niet nagekeken.
- Of een afkorting uitleg nodig heeft, hangt af van je lezer. Bekende afkortingen zoals DNA slaat het over. Ook namen in hoofdletters kan het als afkorting melden.
- Bij de rubric telt het woorden, bronnen, figuren en tabellen, en zoekt het koppen en woorden als *ik* en *wij* op. Het zegt nooit dat je aan een criterium voldoet en beoordeelt de inhoud niet. Pagina's telt het niet.
- Het woordental is zonder literatuurlijst, inhoudsopgave, tabellen, bijschriften, voetnoten en bijlagen. Kijk na of je opleiding dat ook zo telt.
- Bij de getallen kijkt het of een getal ergens in Excel staat, afgerond zoals jij het schrijft. Dat zegt niet dat het de juiste cel is: hoe minder cijfers en hoe groter het bestand, hoe vaker een fout getal er toevallig ook in staat. Klap *Teruggevonden getallen* open om te zien welke cel het is.
- Precies per cel vergelijkt het alleen in tabellen waarvan de rijnaam, de kolomnaam en de eenheid in de kolomnaam hetzelfde zijn als in Excel.
- Het vergelijkt getallen met een komma of een eenheid, en getallen in tabellen. Losse hele getallen in de tekst, p-waarden zoals `p < 0,05` en getallen in de inleiding, methode, bijlagen en koppen slaat het over.
- Gemiddelden, standaarddeviaties (steekproef) en sommen rekent het uit over aaneengesloten getallen in een kolom. Een eigen selectie of andere statistiek vindt het alleen als de uitkomst in Excel staat.
- Oude `.xls`-bestanden en bestanden met een wachtwoord leest het niet.
- Je rubric en je Excel-bestand worden niet bewaard als je het programma sluit.
- Tekst in afbeeldingen, formules en kop- en voetteksten leest het niet.
- Boven aan de lijst staat hoeveel bronnen, verwijzingen en figuren het heeft gevonden. Klopt dat niet met je verslag, kijk dat deel dan zelf na.
- Geen punten is geen garantie.

## Regels

- Persoonlijke communicatie hoort niet in de literatuurlijst en wordt overgeslagen ([Hogeschool Rotterdam, APA 7](https://www.hogeschoolrotterdam.nl/globalassets/mediatheek/downloads/apa7-verwijswijzer-hr.pdf)).
- Figuren zijn genummerd en worden in de tekst genoemd ([HAN, checklist APA 7](https://www.han.nl/over-de-han/organisatie/bedrijfsonderdelen/bibliotheek/apa/Checklist-APA-richtlijnen-APA7.pdf)).
- Tussen getal en eenheid staat een spatie, ook bij °C ([NIST SP 811, hoofdstuk 7](https://www.nist.gov/pml/special-publication-811/nist-guide-si-chapter-7-rules-and-style-conventions-expressing-values)). Bij % let het programma alleen op of je het steeds hetzelfde doet.
- Afkortingen als `sec` en `cc` zijn geen juiste symbolen ([NIST SP 811, hoofdstuk 6](https://www.nist.gov/pml/special-publication-811/nist-guide-si-chapter-6-rules-and-style-conventions-printing-and-using)).
- Leg een afkorting uit bij het eerste gebruik, in de samenvatting apart, en laat woordenboekwoorden en maateenheden weg ([APA, afkortingen](https://apastyle.apa.org/style-grammar-guidelines/abbreviations/definition)).
- Gebruik niet één losse subkop ([APA, koppen](https://apastyle.apa.org/style-grammar-guidelines/paper-format/headings)). De andere controles op koppen zijn eigen keuzes van dit programma.

## Voor ontwikkelaars

Er zijn geen dependencies. `docx.js` leest het Word-bestand, `check.js` bevat de controles op bronnen, figuren en eenheden, `structure.js` die op afkortingen en koppen, `rubric.js` de rubric, `sheet.js` leest Excel en CSV, `numbers.js` zoekt de getallen op, `app.js` de interface, `text.js` de teksten en `example.js` het verzonnen voorbeeld. `kit.js`, `kit-text.js` en `build.js` komen ongewijzigd uit [tool-starter](https://github.com/svgbml/tool-starter); daar zit ook de updater in.

```
node --test       # tests
node build.js     # maakt dist/Report-Checker.html
```

Het gebouwde bestand bevat een Content Security Policy die alleen verbinding met de eigen updates toestaat. Bij het openen van een verslag gaat ook die dicht.

Nieuwe versie uitbrengen: verhoog `version` in `tool.js`, schrijf in `NIEUWS.md` in een paar regels wat er nieuw is en start bij *Actions* de workflow *Release*.
