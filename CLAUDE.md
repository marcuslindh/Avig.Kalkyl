# CLAUDE.md

Knowledge-projekt: avigkalkyl
Dokumentation, beslut och agentlogg för projektet finns i Knowledge — se ~/.claude/CLAUDE.md.

Vägledning för Claude Code (claude.ai/code) i det här repot.

## Vad det här är

NuGet-paketet Avig.Kalkyl: läsa och skriva Excel-filer (.xlsx), som ett eget alternativ till
NPOI, ClosedXML och EPPlus. Valen bakom API:t och jämförelsen med förebilderna står i
`docs/analys.md`; planen med milstolparna i `docs/plan.md`.

## Kommandon

```powershell
dotnet build Avig.Kalkyl.slnx
dotnet test Avig.Kalkyl.slnx
./publish.ps1                 # testar, packar, formkontrollerar, lägger i G:\LocalNugetRepo
./release.ps1 -DryRun

# Fuzzning (tools/Avig.Kalkyl.Fuzz, se dess README)
dotnet run --project tools/Avig.Kalkyl.Fuzz -c Release -- all --smoke
dotnet run --project tools/Avig.Kalkyl.Fuzz -c Release -- formula-sweep --smoke --iter 110000
dotnet run --project tools/Avig.Kalkyl.Fuzz -c Release -- xlsx-corrupt --undamaged   # riktiga filer utan skada, först
dotnet run --project tools/Avig.Kalkyl.Fuzz -c Release -- xlsx-corrupt --smoke --iter 1000 --seed 1   # också xlsx-decay
dotnet run --project tools/Avig.Kalkyl.Fuzz -c Release -- xlsx-variant --undamaged   # samma fil skriven på andra sätt
dotnet run --project tools/Avig.Kalkyl.Fuzz -c Release -- xlsx-edit --smoke --iter 200 --seed 1   # också recalc, writers, xlsx-broken, xlsx-cost
tools/Avig.Kalkyl.Fuzz/check-in-excel.ps1 -Count 300 -Seed 1       # det som sparats öppnas i Excel
tools/Avig.Kalkyl.Fuzz/compare-with-excel.ps1 -Count 2000 -Seed 1  # slumpade formler räknas av båda

# Teckenbredderna för AutoFitColumns (Windows): skriver src/Avig.Kalkyl/Internal/FontMetrics.g.cs
dotnet run --project tools/Avig.Kalkyl.FontGen

# README-galleriet: skriver arbetsböckerna till artifacts/gallery och, med Excel, bilderna
dotnet run --project samples/Avig.Kalkyl.Samples

# Exempelsamlingen: ett exempel per funktion, README:erna och, med Excel, bilderna
dotnet run --project samples/Avig.Kalkyl.Features
```

`samples/Avig.Kalkyl.Samples` är README:ns galleri: en fil per arbetsbok, bara publikt API.
Programmet tar bilderna i `docs/images/gallery` med Excel 365 via COM (`ExcelRenderer`) och
skriver om PNG:n under 300 KB (`PngOptimizer`). Titta på varje bild efter en ändring.
`GalleryTests` schemavaliderar och räknar om varje arbetsbok; ExcelCheck skriver dem som fil 19–26.

`samples/Avig.Kalkyl.Features` har ett körbart exempel per funktion, en mapp per exempel (`NN-namn/Sample.cs`, en
`FeatureSample`). Koden mellan `#region sample` och `#endregion` är den som README:n visar; programmet kör exemplet i
`artifacts/features/NN-namn`, skriver mappens README.md (beskrivning, kod, utskrift, bild) och listan i samlingens
README.md, och tar `result.png` med samma renderare som galleriet. Skriv aldrig README:erna för hand: ändra
`Sample.cs` och kör programmet. `FeatureSampleTests` failar när en README inte är vad exemplet ger, när en bild
saknas och när en fil som exemplet sparar inte klarar schemavalidatorn. En ny funktion ska få ett exempel. Excel här
är svenskt, så bilderna visar svenska tal och namn; använd neutrala format (`yyyy-mm-dd`).

`tests/Avig.Kalkyl.Compatibility` läser riktiga arbetsböcker från Excel-handledningar
(hämtas med `download.ps1`, committas inte) med Avig.Kalkyl och ExcelDataReader, ClosedXML,
Sylvan och MiniExcel, och räknar om formlerna mot Excels sparade värden. Kör det efter ändringar
i läsaren, skrivaren, saveren eller formelmotorn. Ett fynd blir ett test i
`CompatibilityFindingsTests.cs`. Huvudtesterna körs med en-US (`TestCulture.cs`), eftersom
`Workbook.Culture` annars är maskinens.

`tools/Avig.Kalkyl.Fuzz` är en SharpFuzz-harness som Medusa.Fuzz, och den ingår inte i paketet.
Kör smoke-läget efter ändringar i läsaren, saveren, `CellText`, `ExcelDate`, lexern eller
funktionerna. Ett fynd blir ett regressionstest i `FuzzFindingsTests.cs`, och ett nytt mål ska
vara verifierat genom sabotage (tabellen i README:n).

## Regler som betyder mest

- **Inga beroenden utom Avig.Result och Avig.OpenXml.** Inget zip-, XML- eller bildbibliotek:
  allt görs med `System.IO.Compression` och `XmlReader`/`XmlWriter`. `publish.ps1` failar annars.
  Testerna får använda vad de vill (DocumentFormat.OpenXml används för schemavalidering).
- **Paketlagret finns i Avig.OpenXml** (`G:\OneDrive\SkunkWorks\Prod\Lib\Avig.OpenXml`), som
  delas med Avig.Ord: zip-kontrollerna, storleksgränserna, XmlReader med djupgräns, relationer
  och sökvägar, och från 0.2.0 också DrawingML-lagret och `Length` (se nedan). `XmlParts` och
  `Ooxml` är tunna omslag kring paketlagret. Ett fel där rättas i
  Avig.OpenXml, och då ska både Kalkyls och Ords tester köras. Paketet är 0.x i
  `G:\LocalNugetRepo` (se `nuget.config`) tills det släpps med Kalkyl 1.0.0; det måste ligga på
  nuget.org innan en tagg pushas, eftersom publiceringsflödet inte når G:\. Krypteringen
  (`Avig.OpenXml.Encryption`: `PackageEncryption`, `CompoundFile`) ligger där från 0.4.0.
- **0-baserat överallt** i det publika API:t. Excels adresser (C2) bara i `CellAddress.Parse`,
  `ToString` och i felmeddelanden, som alltid ska ange båda: "cell B2 (row 1, column 1)".
- **Förväntade fel är `Result`**, inte undantag: fel format, saknad fil, ogiltigt bladnamn.
  Undantag är för programmeringsfel (fel ordning, värden Excel inte kan lagra) och för en fil
  som visar sig vara skadad mitt i en ström.
- **Bara async** för allt som gör I/O, och `CancellationToken` förs alltid vidare.
- **Säkert för trimning och AOT** (`IsAotCompatible`). Ingen reflektion; den typade
  mappningen i milstolpe 2 blir en källgenerator.
- **En fil utifrån får inte kunna ta slut på minnet eller stacken.** Allt som läser en zip-post går via `XmlParts.OpenEntryAsync`, alla XmlReader skapas med `XmlParts.CreateReader` (djupgräns 100), och allt som skapar en matris går via `ValueArray` (`KalkylLimits.MaxArrayCells`). Ingen rekursion som växer med indata utan gräns: parsern begränsar nästling, och evaluatorn går igenom operatorkedjor i en loop. Aggregat över stora områden går via `FunctionCall.NonBlankValues` eller rutnätets `StoredValues`, inte position för position. Nya attackfiler blir tester i `HostileFilesTests.cs`; testplanen är `docs/testplan.md`.
- **Aktivt innehåll och strikt zip.** `KalkylLimits.StrictZip` (på som standard, också i
  `Unlimited`) gör att `XlsxReader.OpenSeekableAsync` kör `OpcZip.CheckStructureAsync` innan
  `ZipArchive` skapas. Alla vägar in (läsaren, dokumentmodellen, den typade läsningen) går dit,
  och en ny väg in måste också göra det. `PackageScan` går en gång igenom innehållstyper,
  relationer, externa länkar (DDE) och customXml (Power Query) och ger `Workbook.ActiveContent`,
  `Workbook.ExternalReferences` och `XlsxReader.GetActiveContentAsync`. Vad som räknas står i
  `ActiveContentRules`; enumvärdena delas med Avig.Ord. `RemoveActiveContent` går via
  `ActiveContentRemoval`: relationerna till aktivt innehåll markeras, de delar som fortfarande går
  att nå från roten behålls (allt annat följer inte med), och kvarvarande delar som pekade på
  något borttaget städas när de kopieras. Pivottabeller på en anslutning och datamodellen följer
  med anslutningarna (cellerna behåller sina värden, CUBE-formler sina sista värden, `x15:dataModel`
  och `_xlcn.`-namnen tas bort); diagram från en annan arbetsbok får sina cachade värden som
  `numLit`/`strLit` (`ChartLiterals`). Det som ändå inte går (ett utsnitt eller en tidslinje på en
  pivottabell på en anslutning) ger `Invalid` direkt i `RemoveActiveContent`. Samma åtkomstanalys
  tar bort ett blad som `Workbook.RemoveSheet` har tagit bort (`WithoutWorkbookRelationships`). Bladlistan skrivs via `SheetList`, som behåller
  diagram-, makro- och dialogblad på sina platser så att `localSheetId` och `activeTab` stämmer.
  Testerna finns i `ActiveContentTests.cs` och `StrictZipTests.cs`; filerna byggs av
  `ActiveWorkbook`, som också ExcelCheck-fil 13 använder. En rensad fil ska öppnas i Excel utan
  reparation.
- **Ett fel om en fil ska få en felkod.** Meddelanden om skadade filer börjar med `The file is damaged`, meddelanden om gränser innehåller `the limit set in KalkylLimits.`, och meddelanden om filer som inte är .xlsx börjar med `The file is not an .xlsx workbook`. Det är så `KalkylError.ErrorKind()` känner igen dem. Ett `InvalidDataException` som blir ett `Result` går via `KalkylError.Describe`. Fuzzern och `HostileFilesTests` kräver en felkod för varje fil som avvisas.
- **Läs XML på lokalt namn**, inte namnrymd, så att Strict OOXML fungerar. Ingen DTD. Därför märker vår egen
  läsare inte ett element som skrivits utan namnrymd, men Excel vägrar filen. Roten i en del som kopieras med
  ändringar skrivs med `RootXml.WriteStartAsync`, som gör filens namnrymd till standard också när filen har
  prefix (`x:worksheet`, som Open XML SDK skriver).
- **Vad som räknas om.** `Changed` räknar det som beror på ändrade celler. En ändring som påverkar formler på annat
  sätt (namn, blad, tabeller, struktur, dolda rader, ett spill som försvinner) sätter `Workbook.EverythingChanged`,
  som gör nästa omräkning till `All`. En ny sådan ändring måste också göra det; `recalc` i fuzzern jämför de två.
  Cirklar hittas med Tarjan i `Recalculator.FindCircles`: bara cellerna i cirkeln blir 0, och en referens som aldrig
  följs (IF) är ingen cirkel.
- **Tal som blir text** går via `Coerce.ToText(value, conversion)` och får kulturens decimaltecken, som i Excel.
  Funktionerna från Analysis ToolPak (`FunctionCall.RangeRefusers`) nekar ett område men lyfter en matris.
- **Bruten eller avbruten ström.** `XlsxWriter` minns att en skrivning inte blev klar (`Abandoned`): `DisposeAsync`
  stänger då tyst, så att strömmens eget undantag når anroparen. En sparning som inte blev klar får inte ändra modellen.
- **Det som skrivs ska klara Microsofts schemavalidator.** Testet
  `A_file_with_every_feature_passes_Microsofts_schema_validation` ska täcka varje ny funktion
  i skrivaren.
- **README-exemplen är tester.** Varje kodblock i README.md har en rad `<!-- example: namn -->`
  före sig och ska vara exakt koden i `#region example: namn` i
  `tests/Avig.Kalkyl.Tests/ReadmeExamples.cs`. Ändra koden där, kör testerna, och kopiera
  sedan in den i README. `Every_README_example_is_code_that_runs_here` failar om de skiljer sig,
  och varje csharp-block i README måste vara ett sådant exempel. Ett nytt publikt API ska få ett
  scenario och en rad i README:s "The API at a glance".
- **Diagram, bilder, villkorsstyrd formatering och sparklines** samlas per blad i `SheetExtras`, som både
  `SheetWriter` och `Worksheet` använder, och skrivs av `DrawingXml`, `DrawingPackage` och
  `ConditionalFormatXml`. Ett blad har högst en ritning: i en öppnad fil läggs nya ankare till i
  den som finns, och nya regler läggs efter de befintliga med högre `priority`. Regelstilarna
  blir `dxf`-poster i `StyleRegistry`. Sparklines skrivs av `SparklineXml` som x14-tillägget i bladets
  `extLst` (i en öppnad fil i filens egen `sparklineGroups` om den finns); testerna finns i `SparklineTests.cs`.
  Strict OOXML får inga ritningar. Testerna finns i
  `DrawingTests.cs`; Excel-checkfil 10–12 visar dem i riktiga Excel.
- **DrawingML ligger i Avig.OpenXml** (namnrymden `Avig.OpenXml.Drawing`, delad med Avig.Ord och
  Avig.Bildspel): `Shape`, `ShapeKind`, `Fill`, `GradientStop`, `Outline`, `Shadow`, `TextFont`,
  `TextRun`, `ShapeText` (med `TextAlignment`/`TextAnchor`, inte Kalkyls `HorizontalAlignment`),
  `Hyperlink`, `DrawingBounds` (i `Length`), `ShapeGroup`, `GroupItem`, `Picture` och diagrammens
  stil (`ChartType`, `ChartAxis`, `DataLabels` …, och `ChartSpace`/`ChartSpaceSeries` för hela
  diagramdelen). Skrivningen av formerna, bilderna, grupperna, diagramramen och diagramdelen görs
  av `DrawingWriter` och `ChartWriter` där, och `DrawingContext` samlar id:n och relationer.
  Kalkyl behåller det Excel-specifika: ankarna, ritningsdelen, `Chart` och `ChartSeries` (serier
  som pekar på celler; `Chart.ToChartSpace` gör om dem till formler på bladet), `Hyperlink.ToCell`
  (`HyperlinkExtensions`, C# 14-tillägg), pivottabeller och utsnitt. En ändring i DrawingML görs i
  Avig.OpenXml och testas där, i Kalkyl (tester, ExcelCheck) och i Bildspel innan den släpps.
  Testprojekten, samples och verktygen har `<Using Include="Avig.OpenXml.Drawing" />`.
- **Former, grupper, SVG och diagramval.** `DrawingXml` skriver ankare (cellområde, cell med
  storlek, eller `absoluteAnchor` för `DrawingBounds`) och lämnar det som finns i dem till
  `DrawingWriter` i xdr-namnrymden (`DrawingXml.Tree`); `ChartXml` lämnar diagramdelarna till
  `ChartWriter`. Under skrivningen samlar `DrawingContext` id:n för former,
  diagram, bilder och länkar (samma bild och samma länk delar en relation), och
  `DrawingPackage` skriver delarna efter ritningen, eftersom en zip bara har en post öppen.
  Varje element skrivs i schemats ordning, som Excel kontrollerar; ett diagramval som Excel
  skulle reparera (etikettposition som typen inte tar, typer som inte går att kombinera) ger
  `ArgumentException` i `Chart.Validate` (som går via `ChartSpace.Validate`). En länk inuti
  arbetsboken är relationen `#'Blad'!A1` utan `TargetMode`, som Excel skriver den. `SheetView` och cellänkar skrivs av
  `SheetXml`; i en öppnad fil skrivs `sheetViews`, `sheetPr` och `hyperlinks` om med filens
  eget element som utgångspunkt (`patches` i `WritePatchedSheetAsync`), så att det modellen
  inte känner till blir kvar. Testerna finns i `DashboardTests.cs`, dashboarden i
  `DashboardWorkbook.cs` (också ExcelCheck-fil 14–15), och fil 16 har varje val.
  `tools/Avig.Kalkyl.ExcelCheck/open-in-excel.ps1` öppnar filerna i Excel via COM och säger om
  Excel vägrar eller reparerar.

- **Pivottabeller och utsnitt** finns bara i dokumentmodellen. `PivotRegistry` (i `Workbook.Pivots`)
  håller dem som lagts till och dem filen hade (`PivotReader`, bara definitionerna, inte posterna).
  `PivotRender` räknar ut en tabell som Excel lägger ut den (raderna och kolumnerna, `rowItems` och
  `colItems`, cellerna) och skriver den i bladets celler när den läggs till, när ett utsnitt läggs
  till, i `RecalculateAsync` och i `SaveAsync`. `PivotPackage` och `PivotXml` skriver cachen med
  posterna (`refreshOnLoad="1"`), tabellerna, utsnittscacharna och utsnitten; saveren lägger in
  `pivotCaches`, `extLst` och namnen `Slicer_…` i workbook.xml och utsnittslistan i bladets
  `extLst`. Utsnittens ankare är `DrawingItem` med `Slicer`. GETPIVOTDATA (`PivotFunctions`,
  volatil) läser värdet ur tabellens celler via `PivotGrid`, både för nya tabeller och för filens.
  Facit är Excel 365 via COM: testerna i `PivotTests.cs` jämför med det Excel sparade för samma
  data, och ExcelCheck-fil 17–18 är instrumentpanelen. `RefreshPivotTablesOnOpen` sätter
  `refreshOnLoad` på filens egna cachedefinitioner när de kopieras. Strict OOXML får inga pivottabeller.

- **Excel-tabeller** finns bara i dokumentmodellen. `TableRegistry` (`Workbook.TableList`) håller dem
  som lagts till; varje tabell blir också en `TableDefinition` i `Pivots.Loaded.TableDefinitions` bredvid
  filens egna, så att strukturerade referenser, pivottabellkällor och `Workbook.Tables` ser den direkt.
  Rubrikerna läses om från cellerna i `RecalculateAsync`, `Workbook.Tables` och `SaveAsync` (`Refresh`).
  `PivotPackage` skriver tabelldelarna (`TableXml`) och bladen får `tableParts` (i en öppnad fil läggs de
  nya efter filens egna). Facit är vad Excel 365 sparar; testerna finns i `TableTests.cs`.

- **Rader, kolumner, utskrift, skydd och anteckningar.** Kolumnernas inställningar ligger i `ColumnSet`
  (delad av skrivaren och dokumentmodellen; en `<col>` utan bredd får Excels 9.140625, annars visar Excel
  den som dold). Radernas höjd, dolt och nivå är attribut på `RowEntry`, och `sheetFormatPr` får de djupaste
  nivåerna (Excel räknar fram dem själv om de saknas, så skrivaren skriver inte `sheetFormatPr`).
  `PageSetupXml` skriver utskriftselementen och namnen `_xlnm.Print_Area`/`_xlnm.Print_Titles`; de ersätter
  filens bara för ett blad där `PageSetup` satts. `ProtectionXml` skriver `sheetProtection` med Excels
  SHA-512-hash (kontrollerad via COM med rätt och fel lösenord); `Style.Unlocked`/`HideFormula` blir
  `<protection>` i `xf`. Anteckningar skrivs av `NotesXml` (comments-del och VML, `legacyDrawing`); i en
  öppnad fil läggs nya till i filens egna delar (`PivotPackage.WriteNotesAsync`, `ReplacedPaths`). Excel
  kan inte ändra sidinställningar via COM utan utskriftsspooler, men läser dem; facit är därför vad Excel
  läser tillbaka. `InsertRows`/`DeleteRows`/`InsertColumns`/`DeleteColumns` (`WorksheetStructure.cs`) flyttar
  celler, formler på alla blad (`FormulaMover`, facit 26 formler från Excel i `StructureTests`), namn,
  tabeller, sammanslagningar, `SheetExtras` (också ritningarnas ankare) och utskriften. Varje ändring sparas i
  `Workbook.StructureChanges`, och saveren flyttar det filen har utanför modellen med `StructureXml`: regler,
  verifiering, länkar och x14-tillägg i bladdelen, comments och VML-ankare, trådar, ritningens ankare, tabelldelar,
  diagrammens `c:f` och filens definierade namn (facit: Excel gjorde samma fyra ändringar på en fil med allt detta).
  Det som inte kan flyttas säkert (pivotdata, data för diagram från `AddChart`, en radering som tar alla celler
  under en bild, kolumner inuti en tabell från fil, utsnitt och äldre matrisformler från fil, bilder tillagda i en
  fils ritning) ger `Invalid` med orsaken (`Blocker`).

- **Kolumnbredd, sammanslagning, kopiering, CSV, sortering och filter.** `AutoFitColumns` mäter med
  `FontMetrics` (linjära teckenbredder i `FontMetrics.g.cs` från `tools/Avig.Kalkyl.FontGen`; modellen är anpassad
  mot Excels AutoFit via COM, `AutoFitTests`). Sammanslagningar ligger i `MergeSet` (båda skrivarna, filens läses in
  och skrivs om när de ändrats). `CopySheet` och `CopyRange` (`WorksheetCopy.cs`) kopierar modellen; från en öppnad
  fil tar kopian bladdelens egna element (`CopiedElements`, med namnbyten och flyttar efter kopieringen) och lokala
  namn (`CopiedNames`), och vägrar det som inte kan kopieras (`CopyBlocker`). Filens ritning och tabeller kopieras när
  boken sparas (`CopySheetPartsAsync`): ritningen med sina diagram och deras delar under nya namn
  (`DrawingPackage.CopyTreeAsync`; bilderna delas), diagrammens serier till kopians blad och ankarna med flyttarna före
  och efter kopieringen; tabellerna med kopians namn (`CopiedTables`, `Namn_2`, också i kopians formler) och nytt id;
  länkarna till webbsidor med egna relationer. CSV finns i `WorksheetCsv.cs`; ett fält
  som börjar med = blir aldrig en formel, och fält och rader som inte får plats avvisas medan de läses. `Sort` och
  `Filter` (`WorksheetSort.cs`) följer Excels ordning och dolda rader (facit i `SortFilterTests`). En sortering sparas
  som en flytt i `StructureChanges` med radordningen (`FormulaMover.Change.Sorted`, Count 0, så att formler, områden,
  verifiering och villkorsstyrd formatering står kvar som i Excel); bara det som sitter på en cell följer
  (`FormulaMover.SortCell`): filens anteckningar och VML-rutor, trådar och länkar.

- **Kommentarer, arbetsboksskydd och kryptering.** Trådade kommentarer skrivs av `ThreadedCommentsXml`: en
  threadedComments-del per blad, en personlista och en anteckning per tråd med författaren `tc={id}` (som Excel);
  läses in i `LoadedComments`, och de nya läggs i filens egna delar. `WorkbookProtection` blir `workbookProtection`
  med samma SHA-512-hash som bladskyddet. `Workbook.Password` och `XlsxWriter.Password` krypterar med Avig.OpenXmls
  `PackageEncryption` (Agile, som Excel 365; skrivaren samlar paketet i `DeferredStream` tills `CompleteAsync`); en
  krypterad fil, också Excel 2007:s Standard-kryptering, öppnas genom `OpenBytesAsync`, så det dekrypterade paketet
  går samma väg (strikt zip, gränser) som en vanlig fil. CFB-läsaren tål kedjor som loopar och pekar fel
  (`EncryptionTests`). Facit för allt detta är Excel 365 via COM.

- **Dataverifiering, formaterad text, formatmallar, tema och delade strängar.** `DataValidation` skrivs av
  `DataValidationXml` som Excel (standardvärdena utelämnade, `showDropDown="1"` döljer pilen); filens regler först,
  sedan modellens, i ett element. `RichText` ligger i `Cell.RichText` och skrivs som inline-text med `<r>`
  (`RichTextXml`): en formaterad bit får hela typsnittet, cellens sammanslaget, som Excel; en bit ur en fil behåller sin
  `<rPr>` (`RichTextRun.Source`) så länge formateringen är oförändrad, så att temafärger och typsnittsfamilj följer
  med när cellen flyttas. `Style`-färger tar temafärgernas namn (`ThemeColors`, skrivs `theme="N"`, läses utan tint);
  diagram och färgskalor tar bara `#RRGGBB` (`Style.NormalizeHexColor`). `NamedStyle` (Excels egna med `builtinId`,
  typsnitt och fyllning i `Style`, kantlinjer och tonade fyllningar som Excels XML) går via `StyleRegistry.Named`: en
  öppnad fils egen mall med samma `builtinId` eller namn används, annars skrivs `cellStyleXfs`, `borders` och
  `cellStyles` till; cellens egna egenskaper vinner. `Workbook.Theme` läses ur temadelen (`ThemeXml`) och skrivs ny
  (ny bok) eller in i filens del; då tas `defaultThemeVersion` bort, annars visar Excel sitt inbyggda tema. Tabeller
  ändras med `ResizeTable`, `AddTableRow` och `RemoveTable` (`WorksheetTables.cs`); filens tabelldelar skrivs om vid
  sparning (`TableXml.ApplyChange`, `EditedTables`), en borttagen tabell lämnas ute med relationen
  (`RemovedTables`, `ActiveContentRemoval.WithoutRelationships`) och formler och namn får cellerna
  (`StructuredReferences.ToRanges`, som Excels Konvertera till område). Nya filer, från båda skrivarna, har delade
  strängar (`SharedStringTable`, med tak); en öppnad fil behåller sin tabell och nya texter skrivs i cellen. Facit är
  Excel 365 via COM för alltihop (testerna `DataValidationTests`, `RichTextTests`, `NamedStyleTests`,
  `TableChangeTests`, `SharedStringTests`).

- **Kantlinjer, namn, borttagning, filens ritning och bilder i celler.** `CellBorder`, mönster, genomstrykning,
  indrag, rotation och krympning skrivs av `StyleRegistry` (kantlinjer och mönster som rå XML i `borders`/`fills`,
  som Excel) och läses av `StyleTable`. `Workbook.DefineName`/`RemoveName` (`WorkbookNames.cs`) ändrar modellens
  namnlista; saveren skriver de ändrade namnen därifrån (`ChangedNameElements`) och hoppar över filens borttagna
  (`ReplacesFileName`). Att ta bort filens poster (`WorksheetRemove.cs`: anteckningar, trådar, länkar, regler,
  verifiering) och att flytta eller ta bort filens bilder och diagram (`WorksheetDrawings.cs`) sparas som flyttar
  med `Count` 0 i `StructureChanges` (`FormulaMover.Change.Cleared` och `DrawingEdit`), så att de tillämpas i tur och
  ordning med infoga/ta bort när filens delar skrivs (`StructureXml.MoveRanges`, `TryMoveCell`, `MoveDrawing`);
  listorna räknas fram ur filen med samma flyttar (`FileElements`, `TryGetFileDrawing`). Bilder i celler
  (`Cell.FromPicture`, `Cell.Picture` delar fält med `RichText`) skrivs av `CellPictureTable` som rich values
  (`_localImage`, `vm`, `XLRICHVALUE` i `metadata.xml` bredvid `XLDAPR`); en öppnad fil med egen metadatadel tar inga.
  Facit är Excel 365 via COM; för bilder i celler Excels läsning och omsparning (COM kan inte placera en bild i en
  cell här).
- **Hitta och ersätt, kryssrutor, typade listor i dokumentmodellen och filens diagram.** `WorksheetFind.cs` söker i
  formelfältets text (filens engelska form, `FormulaBarText`), i visade värden (`DisplayText`), anteckningar och trådar;
  `Replace` planerar alla ändringar först (`PlanReplace`) och gör inga om en formel blir ogiltig, och en konstant läses
  in igen som i CSV (`CsvCell`) men blir aldrig en formel. En `*` matchar så lite som möjligt utom sist, som Excels
  Ersätt. Kryssrutor är `Style.Checkbox`: ett `xf` med `xfpb:xfComplement` som pekar via `FeaturePropertyBags` på en
  Checkbox-kedja; i en öppnad fil används filens kedja, läggs till i dess del eller skrivs en ny del. Typade listor i
  dokumentmodellen ligger i `KalkylDocumentMapping.cs` (samma `MappedRow` och rubrikmatchning som strömläsaren;
  `ReadTable` matchar på tabellens kolumnnamn). Filens diagram ändras med `ChartEdit` (`ChartParts`): ändringen sparas
  som en flytt med `Count` 0 i `StructureChanges` och görs i tur och ordning med infoga/ta bort i `StructureXml.MoveChart`
  när diagramdelen skrivs, så att en referens som satts här bara flyttas av det som kommer efter. Facit är Excel 365 via
  COM för alltihop (`FindReplaceTests`, `CheckboxTests`, `ChartEditTests`).
- **Spårning, autofyll, delsummor, målsökning, iteration, regler, pivottabeller, diagram, bilder och HTML.** `Precedents`
  och `Dependents` (`WorksheetTrace.cs`) bygger formelgrafen med `Recalculator.Graph` utan att räkna. `ConvertToValues`
  (`WorksheetValues.cs`) gör spill till värden. `AutoFill` (`WorksheetFill.cs`) delar exemplen i löpningar som Excel
  (tal: minsta kvadrat, datum: månader eller dagar, text med tal sist, namnlistor ur `Workbook.Culture`, tre första
  bokstäverna som förkortning). `Subtotal` (`WorksheetSubtotal.cs`) infogar rader med `InsertRows`, grupperar och sätter
  `SummaryRowsBelow` (outlinePr). `Workbook.Iteration` (`IterativeCalculation`, calcPr) räknar cirklar i varv i
  `Recalculator.Iterate`; `InCircles` ser till att de räknas i varje omräkning. `GoalSeekAsync` är sekantmetoden med
  omräkning. Trimreferenser är `ReferenceToken.Trim`; parsern gör om dem (och `_xlfn._TRO_…`) till TRIMRANGE, och
  `FormulaFile` skriver `_xlfn._TRO_…`. Filens regler ändras med `RuleEdit` (prioritet för villkorsstyrd formatering,
  x14-tvillingen via id; celler för verifiering) som flyttar med `Count` 0 i `StructureChanges`, och
  `StructureXml.MoveSheetElement` gör dem i tur och ordning. `ReplacePivotTable` (`WorkbookPivots.cs`) tar bort filens
  pivotdel med `RemovedPivotRelationships` (åtkomstanalysen) och lägger till en modelltabell på samma plats.
  Diagramtyperna (`ChartParts.SetType`, `SetSeriesType`, `BuildGroup`) slår ihop grupper, skapar och tar bort axlar.
  Filens bilder i celler läses av `FileCellPictures`; finns bara XLDAPR och XLRICHVALUE skriver saveren om metadata och
  rich data när nya bilder läggs till. `ToHtml` (`WorksheetHtml.cs`) kodar text själv (inget System.Net). SUBTOTAL/AGGREGATE hoppar
  över dolda rader via `Worksheet.IsRowFiltered` (modellens filter, filens autoFilter-område eller en tabell), och
  `StructureXml` flyttar inte en länks location, som Excel. Filens gnistlinjer ändras med `SparklineEdit` (gruppens plats bland bladets `sparklineGroup`, bara det som skiljer skrivs) i samma flöde; `SplitPanes` skriver en `pane` utan state med avståndet i twips (`WorksheetPanes.cs`). Dokumentegenskaperna (`DocumentProperties`) läses och skrivs av `DocumentPropertiesXml`: en fils del ändras bara i de fält som skiljer från det som lästes (`LoadedProperties`), och en ny del får relation från paketet och innehållstyp. Facit är
  Excel 365 via COM (`TraceAndValuesTests`, `AutoFillTests`, `SubtotalTests`, `IterationAndGoalSeekTests`,
  `ModernFunctionsTests`, `RuleEditTests`, `PivotEditTests`, `ChartEditTests`, `CellPictureTests`).- **Dynamiska matriser.** `Cell.Dynamic` skiljer en dynamisk formel (från `Cell.FromFormula`, eller
  med `cm` som pekar på XLDAPR i metadata.xml, `DynamicArrayMetadata`) från en äldre. Omräkningen
  spiller en matris in i "spökceller" (`CellEntry.SpillAnchor`, `Worksheet.Spills`), ger `#SPILL!`
  när något är i vägen och räknar om allt en gång till när ett spill flyttas. Saveren skriver
  `cm`, `<f t="array" ref>` och metadata.xml, och `FormulaFile` sätter prefixen `_xlfn.`,
  `_xlfn._xlws.`, `_xlpm.` och `_xleta.`; facit är vad Excel 365 sparar. `#SPILL!` och `#CALC!`
  sparas som `#VALUE!`, som Excel gör (utan dess rich value). LET/LAMBDA är lokala namn i
  `EvaluationContext.Locals`; en funktion som värde är `ValueKind.Lambda`. Strukturerade referenser
  löses mot `TableDefinition` (från tabelldelarna i `PivotReader`). Lyftning: i en dynamisk formel
  (`Evaluator.Lifting`) noterar `FunctionCall.Scalar` ett argument som är en matris eller ett
  område, och `Evaluator.Run` kör funktionen en gång per element; en funktion som inte ska lyftas
  läser argumentet med `First` (N, T). En 3D-referens (`Jan:Mar!B2`, bladnamn med kolon) blir
  värdena från alla bladen bara i `ThreeDFunctions`. En cell i en delad formel har
  `Cell.Shared` (`SharedOrigin`): omräkningen tolkar den första cellens formel en gång och flyttar
  referenserna med `EvaluationContext.RowShift`/`ColumnShift`; INDIRECT och definierade namn
  utvärderas `Unshifted`. Nya formelfunktioner kontrolleras
  mot Excel via COM: skripten skriver formlerna till en cell och läser `Value2` (och `ARRAYTOTEXT`
  för matriser); det svenska Excel här ger `Totalt`, decimalkomma och `\` som kolumnavgränsare.

- **Formler i C# (`Fx`).** Varje funktion i `FunctionLibrary` har en metod på `Fx` med Excels
  argument och typer (`FxNumber`, `FxText`, `FxLogical`, `FxReference`, `FxValue` för vad som
  helst, `FxAny` för det som kan bli vad som helst, `FxLambda`). Metoderna genereras från
  `src/Avig.Kalkyl/Fx/functions.txt` av `tools/Avig.Kalkyl.FxGen` till `Fx.Functions.g.cs`, som
  checkas in; det som tabellen inte kan uttrycka (LET, LAMBDA, MAP, REDUCE, SCAN, SORTBY, SWITCH)
  skrivs för hand i `Fx.cs` och har `!` i tabellen. **En ny funktion i motorn ska få en rad i
  tabellen** och generatorn köras: `FxTests` failar annars, både när filen inte är vad tabellen
  ger och när antalet argument skiljer sig från motorns. `FxTests` kompilerar också kod med Roslyn
  för att visa att felen API:t ska fånga inte kompilerar.
  Samma tabell ger analyzerns `FormulaFunctions.g.cs` (i `Avig.Kalkyl.Generators`): `FormulaAnalyzer`
  kontrollerar formler som konstant text (KALK010 okänd funktion, varning; KALK011 fel antal argument och
  KALK012 oläslig formel, fel) med `FormulaScanner`, och refaktoreringen "Build the formula with Fx" i
  `Avig.Kalkyl.CodeFixes` (egen assembly, eftersom den behöver Workspaces) gör om texten med `FormulaToFx`
  och erbjuds bara när resultatet kompilerar. Båda dll:erna packas under `analyzers/dotnet/cs`, och
  `publish.ps1` kräver dem. Testprojektet stänger av KALK010–012, eftersom testerna har fel formler med flit.

## Versioner

0.x tills alla fem milstolparna är klara; första publika versionen blir 1.0.0. Ett publicerat
nummer byts aldrig ut (se `publish.ps1` och `release.ps1`).

## Konventioner

- **Explicita typer** — aldrig `var`
- **Filomfattande namnrymder**
- **Klammrar alltid**, även för en rad
- **Explicita bool-jämförelser** — `if (x == true)`, `if (x == false)`
- **Ingen `?:`** (AVIG0024) — skriv en if-sats eller ett switch-uttryck
- CRLF och UTF-8. Filer som skapas med verktyg som skriver LF måste konverteras, annars
  failar bygget på AVIG0006.
- **All XML-dokumentation och alla kommentarer är på engelska**, även på interna och privata
  medlemmar, i projektfiler och i skripten. Det gäller också README och `<Description>`.
  Bara den här filen och `docs/` är på svenska.

Avig.Analyzers kör med alla AVIG-regler på `error`.

## Publiceringen

Som i Avig.Result: `release.ps1` skjuter upp en `vX.Y.Z`-tagg, som kör
`.github/workflows/publish.yml` och publicerar via Trusted Publishing. GitHub-repot och
policyn på nuget.org är inte uppsatta än.
