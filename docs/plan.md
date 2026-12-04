# Avig.Kalkyl — plan till 1.0

Alla fem milstolparna ska vara klara innan 1.0.0 släpps (beslut 2026-11-23, se `analys.md`).

| # | Milstolpe | Status |
| --- | --- | --- |
| 1 | Strömmande läsare och skrivare, stilar, datum | Klar 2026-11-23 |
| 2 | Typad mappning med källgenerator (`Read<T>`, `Write(list)`, `Result` per rad) | Klar 2026-11-23 |
| 3 | Dokumentmodell: öppna, ändra, spara, och bevara det paketet inte förstår | Klar 2026-11-23 |
| 4 | Formelmotorns grund: parser, beroendegraf, omräkning, cirkelreferenser, delade formler | Klar 2026-11-23 |
| 5 | Funktionsbiblioteket: 345 funktioner i tio kategorier | Klar 2026-11-23 |

## Arkitektur i korthet

- `Internal/` — datum, talformat, textkodning, sökvägar i paketet, och `CellXml`/`SheetXml` som
  skriver och tolkar celler och bladens omgivande element. Gemensamt för alla tre lägena.
- `Reading/`, `Writing/` — strömläget. `StyleTable` läser styles.xml, `StyleRegistry` skriver den
  (ny fil, eller tillägg till en öppnad fils stilar).
- `Mapping/` — körtidsdelen av den typade mappningen. Generatorn ligger i `Avig.Kalkyl.Generators`
  (netstandard2.0) och packas under `analyzers/dotnet/cs`.
- `Document/` — `Workbook`, `Worksheet`, `DocumentLoader` (behåller varje cells ursprungliga XML)
  och `DocumentSaver` (kopierar allt den inte äger, skriver om `sheetData`).
- `Formulas/` — lexer, parser, `Evaluator`, `FunctionCall`, `Recalculator` och en klass per
  funktionskategori under `Functions/`.

## Funktionsbiblioteket

333 funktioner från början (345 sedan databasfunktionerna lades till 2026-11-24): matematik och trigonometri (79), statistik och fördelningar (106), text (31), information (16), logik (11), datum och tid (25), uppslag och referens (19), finans (27) och teknik (23). Byggt av fem parallella agenter i var sin worktree, en per kategorigrupp, och sammanslaget utan konflikter. 1 490 tester. Kända avvikelser som agenterna själva redovisade:

- AREAS ger alltid 1 och INDEX tar bara område 1, eftersom motorn saknar referenser med flera områden.
- SUBTOTAL 101–111 beter sig som 1–11, eftersom dolda rader inte följs.
- TEXT stöder inte bråkformat (# ?/?) eller villkorsavsnitt ([>100]).
- DOLLAR visar negativa belopp inom parentes, som i Microsofts exempel.

## Jämförelse med Excel 365

2026-11-24 räknades alla konstanta formler i testerna i både Avig.Kalkyl och Excel 365 (16.0, build 20625) via COM. Det var cirka 7 800 formler: de ursprungliga, samma formler med varje argument utbytt mot `#DIV/0!` och mot `"abc"`, och några hundra fall med celler. Jämförelsen hittade drygt 30 avvikelser, och alla är rättade med regressionstester i `ExcelFindingsTests.cs`:

- AND, OR, XOR och MODE hoppar över text som står direkt som argument.
- AGGREGATE 1–13 kräver referenser, och 15–19 (SMALL, PERCENTILE, QUARTILE) finns nu.
- SMALL trunkerar k, och LARGE och SMALL ger `#NUM!` för k under 1.
- VLOOKUP och HLOOKUP söker innan kolumnnumret kontrolleras. En tabell som är ett enda värde ger `#VALUE!` om den är text och annars `#N/A`.
- XLOOKUP jämför returområdets storlek innan sökningen. Lägena ±1 jämför över typer, och "näst större" tar en tom cell när inget är större. Match_mode 3 är ett reguljärt uttryck. Det körs utan backtracking, så lookaround och bakåtreferenser ger `#VALUE!`.
- XNPV och XIRR läser celler som Excel: XNPV ger `#NUM!` för allt som inte är tal, medan XIRR hoppar över tomma värden och läser datum skrivna som text. IRR och XIRR hittar räntor nära −100 %.
- Kantvärden i GAMMA.DIST, BETA.DIST och WEIBULL.DIST, PERMUT(0;0), NPER med ränta och betalning 0, T.INV.2T upp till 2, YEARFRAC bas 1 kring 1900, REPT över 2³¹, NETWORKDAYS.INTL med bara helgdagar, SERIESSUM med tomma celler, databasvillkor som inte är celler, och TEXTBEFORE/TEXTAFTER med instans och match_end.

Kvarstående avvikelser:

- **Två fel samtidigt:** när två argument är fel samtidigt väljer Excel ibland det andra felet. Det gäller till exempel BITAND, DEC2BIN, DELTA, F.DIST, T.DIST och DECIMAL.
- **Tal som blir text** (`1/3&""`) skrivs alltid med punkt. `Workbook.Culture` styr bara hur text läses som tal.
- **Formler som Excel vägrar:** motorn räknar ut formler som Excel inte låter en skriva in, som RANK med en matris och IFS med ett udda antal argument.

TEXT, DOLLAR och FIXED gick inte att jämföra, eftersom Excel på maskinen är svenskt och formatkoderna där är lokala.

2026-12-04, senare: automatisk kolumnbredd (`AutoFitColumns`, `SheetWriter.FitWidth`; teckenbredder ur typsnitten via
`tools/Avig.Kalkyl.FontGen`, modellen anpassad mot Excels AutoFit för 66 texter, högst ~5 px för smal), sammanslagna
celler i båda skrivarna (filens läses in), kopiering av blad och områden (`CopySheet`, `CopyRange`), CSV in och ut,
sortering i Excels ordning och filter med värden eller villkor (facit: Excel med svenska inställningar, samma ordning
och samma dolda rader), Excel 365:s trådade kommentarer (`AddComment`, läses och läggs till i en fils egna delar),
arbetsboksskydd (`Workbook.Protection`) och lösenordskrypterade filer (`Workbook.Password`, `OpenAsync(path,
password)`: Agile Encryption i en egen CFB-läsare och -skrivare; Excel öppnar filerna med rätt lösenord och vägrar
fel, och Excels krypterade filer öppnas här). Infoga/ta bort flyttar nu också filens sammanslagningar, regler,
verifiering, länkar, anteckningar (comments och VML), trådar, ritningsankare, diagramformler och tabeller (rader),
som Excel gjorde för samma fil via COM; definierade namn i en öppnad fil följer nu också med när den sparas.
Kvar som vägras: pivotdata, data för diagram från `AddChart`, kolumner inuti en tabell från fil, utsnitt och äldre
matrisformler från fil.

2026-12-04: rader och kolumner (höjd, dolt, gruppering), utskrift (`PageSetup`: orientering, papper,
anpassning, marginaler, sidhuvud/sidfot, utskriftsområde, rubrikrader, sidbrytningar), bladskydd med Excels
SHA-512-lösenord och olåsta celler, anteckningar (också tillagda i en fils egna), och infoga/ta bort rader och
kolumner med formler, namn, tabeller, regler, länkar, sparklines, anteckningar och utskrift som följer med.
Formlerna efter infoga/ta bort är Excels för 26 formler och fyra operationer. Infoga/ta bort vägrar (`Invalid`)
ett blad med ritningar, diagram- eller pivotdata, eller med sammanslagna celler, regler, verifiering, länkar,
anteckningar, tabeller eller äldre matrisformler från en fil: de flyttas inte än.

2026-12-03, ännu senare: formler som text kontrolleras när koden kompilerar. `FormulaAnalyzer` (med i
paketet) ger KALK010 för en okänd funktion (varning, eftersom en namngiven LAMBDA anropas likadant),
KALK011 för fel antal argument och KALK012 för en formel som inte går att läsa, från samma tabell som Fx.
Refaktoreringen "Build the formula with Fx" gör om texten till Fx när resultatet kompilerar; testerna kör
den omgjorda koden och kräver att den ger samma formel. Provat med det packade paketet i ett eget projekt.

2026-12-03, ännu senare: sparklines (`AddSparklines` i `Worksheet` och `SheetWriter`): linje, stapel och
vinst/förlust, med markörer, punkterna, axeln, färgerna, linjebredden, tomma celler och axelns skala.
Cellerna paras med datans rader eller kolumner som i Excel. XML:en är den Excel 365 skrev via COM för samma
grupper, och Excel läser tillbaka varje inställning (också i en fil Excel själv sparat med egna sparklines).

2026-12-03, ännu senare: motorns luckor. VSTACK och HSTACK tar 3D-referenser (bladens block efter
varandra, tomt som 0), INDIRECT läser R1C1 (`R2C3`, `R[-1]C`, `C1:C3`, `Jan!R1C1:R2C1`; också svenska Excel tar
R och C där), och CHOOSE med en matris som index över referenser visade sig redan räknas rätt sedan
lyftningen. Facit: 40 formler i `StackIndirectChooseTests`, från Excel via COM.

2026-12-03, ännu senare: Excel-tabeller i API:t. `Worksheet.AddTable` med stil, rubrikrad, filterknappar,
randning och totalrad (SUBTOTAL per kolumn), `Workbook.Tables`, och `Fx.Table`/`Fx.Name` för strukturerade
referenser och definierade namn. Tabelldelen skrivs som Excel 365 skriver den; Excel öppnar filerna utan
reparation och räknar fram samma värden (kontrollerat via COM, också en fil Excel själv sparat med en
tabell till på samma blad). Kolumnnamn skrivs med enkla hakparenteser och bara ' [ ] # skyddade, som
Excel gör i filen (`Sales[Unit Price]`, `Sales['#Items]`).

2026-12-03, senare: formler byggda i C# (`Fx`), som alternativ till text. En metod per funktion
(409), genererad från `Fx/functions.txt`, med fyra värdetyper så att fel sorts argument, fel antal
argument och felstavade funktioner blir kompileringsfel. Beslutet och de bortvalda alternativen
(bara antal argument, typer per matris, en Roslyn-generator) står i Knowledge.

2026-12-03: lyftning (en funktion som vill ha ett värde och får en matris räknas ut för varje
element, `SUMIFS(B:B,A:A,D1#)`; facit 68 formler i `LiftingTests`), 3D-referenser (72 formler i
`ThreeDReferenceTests`), och namnbyten som följs av villkorsstyrd formatering och dataverifiering.
Arbetsboken med 478 000 formler öppnas på 4,7 s (förut 7,3), räknas om på 3,1 s (4,5) och sparas
på 2,3 s (2,6): en cell med den vanliga formen läses utan en egen XmlReader, en delad formel
tolkas en gång och flyttas när den räknas ut, och formler utan nyare funktioner tokeniseras inte
när de sparas.

2026-12-02, senare samma dag: Excel 365:s dynamiska matriser (spill, `A1#`, `#SPILL!`, metadata.xml),
FILTER, SORT, SORTBY, UNIQUE, SEQUENCE, RANDARRAY, VSTACK, HSTACK, TAKE, DROP, CHOOSECOLS,
CHOOSEROWS, TOCOL, TOROW, WRAPROWS, WRAPCOLS, EXPAND, LET, LAMBDA, MAP, REDUCE, SCAN, BYROW,
BYCOL, MAKEARRAY, REGEXTEST, REGEXEXTRACT, REGEXREPLACE, GROUPBY, PIVOTBY, ARRAYTOTEXT och
ANCHORARRAY, strukturerade referenser, `Worksheet.Rename` och `Workbook.RemoveSheet`, och prefixen
`_xlfn.`/`_xlpm.`/`_xleta.` när formler skrivs. Facit är Excel 365 via COM
(`ArrayAndLambdaFunctionTests`, 309 formler; spill, tabeller och namnbyten i filer som Excel öppnade
utan reparation).

2026-12-02 kom de saknade funktionerna till: TEXTSPLIT, de gamla namnen BETADIST, BETAINV, CHIDIST, CHIINV, CHITEST, CRITBINOM, FDIST, FINV, FTEST, GAMMADIST, GAMMAINV, HYPGEOMDIST, LOGINV, LOGNORMDIST, NEGBINOMDIST, TDIST, TINV, TTEST, WEIBULL och ZTEST, och de moderna som också saknades: BETA.INV, BINOM.INV, CHISQ.TEST, F.INV.RT, F.TEST, GAMMA.INV, HYPGEOM.DIST, NEGBINOM.DIST, T.TEST och Z.TEST. 377 funktioner. Facit är Excel 365 via COM för 120 formler (`LegacyAndInferenceFunctionTests`). Excel 365 ger 0 i stället för `#NUM!` för ett omöjligt utfall i HYPGEOM.DIST, tvärtemot dokumentationen,.

## Medvetna begränsningar

- En formel från `Cell.FromFormula` är en dynamisk matrisformel och spiller; en formel ur en fil
  spiller bara när filen markerar den så (`cm` i metadata.xml), och bara då lyfts funktionerna
  över matriser (en äldre formel skär av området med sin rad, som i Excel).
- 3D-referenser räknas ut i de funktioner Excel tar dem i (SUM, AVERAGE, COUNT, MAX, MIN,
  STDEV …, CONCAT, TEXTJOIN, AND, OR, och VSTACK och HSTACK, som staplar bladen). R1C1 i INDIRECT
  stöds (en relativ del som går utanför bladet kommer in från andra sidan, som i Excel);
  externa arbetsböcker stöds inte. Strukturerade referenser fungerar mot tabellerna i en öppnad
  fil och mot dem som lagts till med `AddTable`; en tabell växer inte med nya rader och kan inte
  ändras i storlek eller tas bort via API:et.
- Ett blad som döps om eller tas bort följs av formler, definierade namn, diagramserier,
  pivotcacher och formlerna i villkorsstyrd formatering och dataverifiering (också x14), men
  inte av länkar till celler (`location`): Excel ändrar dem inte heller (kontrollerat via COM
  2026-12-03). Ett borttaget blad blir `#REF!` i stället för Excels `#REF!$A$1`.
- Ändrar man rubrikcellerna i en Excel-tabell blir tabelldefinitionen inaktuell.
- Skrivaren använder inline-strängar; Excel gör om dem till delade strängar när filen sparas.
- Kryptering finns bara i dokumentmodellen (paketet måste finnas helt i minnet), och bara Agile Encryption med
  lösenord: Standard-krypteringen från Excel 2007 och certifikat vägras. Den ligger i Kalkyl (`CompoundFile`,
  `AgileEncryption`) men hör hemma i Avig.OpenXml, där Avig.Ord kan använda den; flyttas när Avig.OpenXml släpps nästa gång.
- `AutoFitColumns` mäter med typsnittens linjära bredder, inte med Excels hintade GDI-bredder, och kan bli några
  pixlar bredare än Excels egen; andra typsnitt än Calibri, Arial, Times New Roman och Verdana mäts som Calibri.

## Fuzzning

`tools/Avig.Kalkyl.Fuzz` (2026-11-23) har åtta mål: delar av en arbetsbok, formler, ett svep
över alla funktioner, flyttade formler, rundturer av värden, textkodningen, datumen och
celladresserna. Den första omgången hittade tretton fel, som alla är rättade och har
regressionstester i `FuzzFindingsTests.cs`. Tre av dem var dataförlust vid sparning av en fil
med element som paketet inte känner till eller med en relation utan Target. Varje mål är
verifierat genom sabotage. libFuzzer-läget är inte kört än, eftersom `libfuzzer-dotnet.exe`
saknas på byggmaskinen.

## Kompatibilitet med riktiga filer

`tests/Avig.Kalkyl.Compatibility` (2026-11-24) läser 38 arbetsböcker från Excel-handledningar med Avig.Kalkyl och fyra andra bibliotek, sparar och skriver kopior som de andra läser, och räknar om alla formler mot de värden Excel sparade. Första körningen hittade nio fel, som alla är rättade: bland annat en omräkning som aldrig blev klar (bladets storlek räknades fram vid varje områdesläsning), mellanslag som försvann i sparade textresultat, COUNTIF och CHOOSE med matriser, de saknade databasfunktionerna, och datumtext som alltid lästes amerikanskt. Det sista löstes med `Workbook.Culture`, som är maskinens kultur som standard, som i Excel (beslut 2026-11-24).

## Gränser för filer utifrån

`KalkylLimits` (2026-11-24) är påslagna från början: högst 1 GiB uppackat (kontrolleras mot zip-katalogen innan något läses, och varje del hålls till storleken i sitt huvud), högst 20 miljoner celler i dokumentmodellen och högst 10 miljoner värden i en matris i en formel (större ger #NUM!). Tid begränsas med `CancellationToken`, som nu också `Workbook.Evaluate` tar. Alltid på, som i Excel: högst 8 192 tecken per formel, 255 nivåer nästling och 64 funktioner i varandra (beslut 2026-11-24).

## Testplan

`docs/testplan.md` (2026-11-24) är testplanen för kvalitet och säkerhet. Den har funktionella tester, attackscenarier, prestandatester, fuzzning, beroenden, en riskmatris och acceptanskriterier för 1.0. Alla brister som hittades den dagen är åtgärdade samma dag. Det gäller lång text, XML-djup, dubbla zip-poster och namn utanför paketet, gränsen för delade strängar, aggregat över hela kolumner, makron (`HasMacros` och `RemoveMacros`), content types som saknas, allokering vid öppning, NuGet Audit och låsfiler. Fuzzern har fått målen `zip-raw` och `attribute-sweep` samt `corpus-check.ps1`. Det som återstår kräver Excel, libFuzzer, en isolerad miljö eller en ny lagring av cellerna för snabbare funktioner över hela kolumner (`docs/benchmarks/baseline.md`).

## Att göra före 1.0

- Gå igenom det i `docs/excel-checklista.md` som kräver ögon: diagrammens utseende, makrona och jämförelsen med originalen. Att filerna öppnas utan reparation och räknar om till samma värden är kontrollerat (2026-11-24).
- Prova läsaren och dokumentmodellen på riktiga filer från LibreOffice och Google Sheets. Filer från Excel och WPS är provade (kompatibilitetstesterna).
- Jämför formelmotorn med Excel på fler riktiga arbetsböcker; 400 000 formler från handledningar stämmer nu.
- Uppfyll de acceptanskriterier i `docs/testplan.md`, avsnitt 8, som kräver en miljö: Excel, libFuzzer och belastningstester i en container.
- Skapa GitHub-repot och Trusted Publishing-policyn på nuget.org.
- Kör fuzzern täckningsstyrt med libFuzzer (`fuzz.ps1`), minst en natt för `xlsx-part` och `roundtrip`.
