# Oefenhoek informatica, 3de jaar

## Mappen
- `index.html`: de homepage met de kaarten
- `word/`: Word stap voor stap (met `word/rem/` voor de remediëring)
- `excel/`: overzicht van Excel, met `excel/schermonderdelen/` en `excel/remediering/` (remediëring Gamecon, startbestanden in `bestanden/`)
- `excel/remediering-t1/` en `powerpoint/remediering-t1/`: remediëring trimester 1 (zelfde T1-code voor beide). Instellingen (Forms-link en -woord) bovenaan in `index.html`. Leerkrachtmodus: `.../remediering-t1/?leerkracht`.
- `powerpoint/`: overzicht PowerPoint.
- `sjabloon-thema/`: lege pagina om een nieuw thema mee te starten (staat niet op de homepage)

## Een nieuw thema toevoegen
1. Kopieer de map `sjabloon-thema` en geef ze een korte naam zonder spaties, bv. `veilig-online`.
2. Open `veilig-online/index.html` en pas onderaan het blok **INSTELLINGEN** aan: titel, uitleg, kleur, icoon en de lijst met opdrachten.
3. Zet de fiches en opgaves (pdf, docx) in dezelfde map.
4. Open de `index.html` van de homepage en voeg bij **THEMAS** een blokje toe:
   `{ naam:"Veilig online", link:"veilig-online/", kleur:"coral", icoon:"veilig", uitleg:"Sterke wachtwoorden en phishing herkennen." },`

Een nieuw programma (bv. PowerPoint) gaat net zo, maar dan bij **PROGRAMMAS**. Laat je `link` leeg, dan toont de kaart "Binnenkort".

Kleuren: word, excel, ppt, coral, violet, teal, pink.
Iconen: word, excel, ppt, internet, veilig, computer, code, ai, beeld, boek.

## Uploaden naar GitHub
Pak de zip eerst uit en sleep dan de **mappen zelf** (word, excel, ...) samen met index.html naar GitHub. Sleep je losse bestanden, dan komen ze in de verkeerde map terecht en werken de downloads niet meer.
