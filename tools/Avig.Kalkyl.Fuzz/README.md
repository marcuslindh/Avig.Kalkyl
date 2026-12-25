# Avig.Kalkyl.Fuzz

Fuzz harness for Avig.Kalkyl, built on [SharpFuzz](https://github.com/Metalnem/sharpfuzz) and
libFuzzer the way `Medusa.Fuzz` is. Two scripts let Excel judge the results (see "Excel as the judge").
The harness has three modes:

- **smoke**: seeded random input with no coverage feedback, and nothing to install.
- **libFuzzer**: coverage-guided mutation, run through `fuzz.ps1`.
- **repro**: runs one saved input again and prints the whole exception.

The project is not part of the package: `publish.ps1` packs only `src/Avig.Kalkyl`.

## Targets

| Target | Kind | What it checks |
|---|---|---|
| `xlsx-part` | crash and invariant | One part of a valid workbook is replaced by the input. The file is read with the streaming reader and opened in the document model. It is then recalculated, changed and saved. The saved file must open and read through again, with the change and every sheet still there. Then its active content is removed and it is saved again: unless `RemoveActiveContent` refused, that file must open, with no active content and every sheet. |
| `attribute-sweep` | crash and invariant | Every number attribute of the template (style and font indexes, row and column numbers, counts, sizes, sheet ids) gets each of 18 edge values in turn, with the harness of `xlsx-part`. About 2,000 inputs; run with `--iter 3000`. |
| `xlsx-corrupt` | crash and invariant | A few damages in a real workbook (see below). Both readers must give the same cells. The workbook is then changed and saved: the saved file must open, hold everything the model said before saving, and be the same when it is saved again. |
| `xlsx-decay` | crash and invariant | The same checks on a real workbook of which a share, 0.1 to 50 percent, is damaged. |
| `xlsx-variant` | invariant | A real workbook written another way that means the same: another prefix, no cell addresses, texts in the cells, UTF-16, other part names, the strict form and so on (23 rewrites). The model must be the same when it is opened, after the same change, and after saving. |
| `xlsx-edit` | invariant | A real workbook and up to 30 calls in a row (60 kinds). Rows inserted and deleted again leave it as it was, the saved file is what the model said, and saving in the middle makes no difference. |
| `recalc` | invariant | Formulas on two sheets and up to 30 changes. Calculating what changed gives what calculating everything gives. |
| `writers` | invariant | `XlsxWriter` and `Workbook` make the same workbook of the same data, and both pass the schema. |
| `xlsx-broken` | crash and invariant | Nothing is wrong with the file but with the stream: it gives a few bytes at a time, breaks, or the call is cancelled. Only the stream's own exception, a failure or `OperationCanceledException` may come out, and a save that did not finish leaves the workbook as it was. |
| `xlsx-cost` | time and memory | Small files, made worse step by step where they cost the most. Over 2.5 s or 400 MB for a file of a few kB is a finding. |
| `encrypted` | crash, error kind | The template workbook encrypted with a known password (10 rounds, to stay fast) and mutated where the compound file and the encryption are: header fields, FAT and directory entries, numbers and base64 in the encryption description, and a cut file. Every input must open or give a `Result` with an error kind. |
| `zip-raw` | crash | The bytes of the valid template workbook are mutated where the zip structure is: fields in local headers and the central directory (sizes, offsets, compression method, name lengths), a truncated file, junk in front, and repeated chunks. Each input is read with `KalkylLimits.StrictZip` on, which refuses most of them at once, and then with it off, so that the checks behind it are reached too. |
| `formula` | crash | The formula engine gets any formula text. **Every** exception is a finding. |
| `formula-sweep` | crash | The same harness as `formula`, but every function is called in turn with every pair of edge values. |
| `formula-shift` | invariant | A formula moved there and back is unchanged. Moving it by nothing changes nothing. If the formula parses, the moved one parses too. |
| `roundtrip` | invariant | A value the package agrees to write reads back as the same value. This holds for the writer and reader, and for the document model. |
| `cell-text` | invariant | `Decode(Encode(s)) == s`, and the encoded text holds only characters XML allows. |
| `excel-date` | invariant | Serial number and date conversions agree in both directions, in both the 1900 and the 1904 system. A later serial number is never an earlier date. |
| `cell-address` | invariant | What `CellAddress` parses, it formats back to the same address. `Parse` and `TryParse` give the same answer. |

### What counts as a finding

`InvalidDataException` is the only exception that is swallowed. It is how the package says a
file is damaged, and the README at the repo root promises exactly that. The package's other
exceptions (`ArgumentException` and `InvalidOperationException`) mean the caller did something
wrong, and the harness never does. So if one of them is thrown, it is a finding. This is stricter
than Medusa, where `SafeRun` also swallows `ArgumentException` and `FormatException`. Here that
would have hidden five of the findings below.

An invariant target that sees a wrong answer throws `InvariantViolationException`. It is its
own type, so it can never be mistaken for an exception the package throws on purpose.

### Why `xlsx-part` does not mutate a whole .xlsx

Nearly every change to a zip file breaks the deflate stream or the CRC. The fuzzer would then
only test .NET's zip reader. Instead, the first input byte picks one of eight parts of a small
template workbook, and the rest of the input replaces that part. The mutations land in the XML
the package actually parses.

### Real files: `xlsx-corrupt` and `xlsx-decay`

`xlsx-part` starts from one small template. These two start from real workbooks: the ones the
compatibility tests download (`tests/Avig.Kalkyl.Compatibility/download.ps1`), and those the
samples write to `artifacts/features` and `artifacts/gallery`, up to 256 KB each. Without any of
them they use the template. The input is a recipe, not a file: four bytes choose the workbook,
one says what to do before saving, and the rest are the damages. A saved input therefore needs
the same workbooks to give the same result, and a real finding becomes a small test built by hand.

- **What is damaged.** Some damages are to the bytes of the file. Most are to the XML of a part,
  which is packed again and stays well-formed: a number becomes an edge value, or an attribute or
  an element is removed, repeated, moved, or taken from another place. Random bytes in XML only
  test the branch that rejects broken XML.
- **What is done before saving.** Nothing, a recalculation, `RemoveActiveContent`, or inserted
  rows and a deleted column. In some inputs a note, a comment, a link, a rule, a validation and
  a style are added too, since adding is what merges the package's own parts with damaged ones.
  Most of the later findings came from that.
- **Undamaged first.** `xlsx-corrupt --undamaged` runs every workbook without damage, in each
  way. Run it first, and after every change to the checks: a failure there is a wrong check, or a
  bug that needs no damage.

`xlsx-decay --report 60 --seed 1` says how much is left of a damaged workbook. On 60 files with
68,143 cells (2026-12-25), the share that opens and the share of the cells that are read:

| Damage | 0.1 % | 1 % | 5 % | 20 % | 50 % |
|---|---|---|---|---|---|
| Bytes in one part | 75 / 63 | 18 / 2 | 18 / 2 | 18 / 2 | 18 / 2 |
| Values in one part | 97 / 100 | 90 / 99 | 90 / 99 | 78 / 81 | 83 / 81 |
| Values in every part | 77 / 23 | 28 / 0 | 32 / 0 | 85 / 0 | 98 / 0 |

Bytes anywhere in the file: at 0.1 percent 2 percent of the files open, and from 0.5 percent
none. This is by design. The package refuses a damaged zip or broken XML and says so, and does not
guess at what was there. With half of the values in every part gone nearly every file opens, but
as a workbook without sheets that can be found.

### Another way to write the same, and many calls in a row

`xlsx-variant` and `xlsx-edit` use the same workbooks, and need no damage: what they find happens to
ordinary files.

- `xlsx-variant --undamaged` runs every workbook with each rewrite alone. Run it after every change to the reader.
- `xlsx-edit --shrink FILE` (also `recalc`) takes away every call that a finding does not need, and writes
  `FILE.min`. A sequence of 30 calls is usually two or three.
- Microsoft's schema validator judges one saved file in four, against what the original already breaks. It misses
  an element without a namespace, so `xlsx-variant` looks for that itself.
- Some differences are right and are left out in the targets, with a comment that says why: the first filter
  replaces the file's own, and a chart added here can do more than one read from a file.

### Excel as the judge

```powershell
./check-in-excel.ps1 -Count 300 -Seed 1       # what xlsx-edit and xlsx-variant save, opened in Excel
./compare-with-excel.ps1 -Count 2000 -Seed 1  # random formulas calculated by both
```

`check-in-excel.ps1` fails when Excel refuses or repairs a file whose original it opens. With seeds 2
and 3 (2026-12-25) it opened 593 of 598, had none to repair, and could not open the original of the other 5.

`compare-with-excel.ps1` lists where a formula differs. In the last round (seed 7) 1,417 of the 1,453
formulas Excel takes were the same. It exits with 1 when any differ, which it always does. What is left is known:

- which error wins when two arguments are wrong, and `#NUM!` or `#DIV/0!` for arguments no one uses
  (a t distribution with 0 degrees of freedom);
- an argument Excel cuts or rounds in its own way at the extremes (`PPMT` with half a period, `OFFSET`
  with half a row, `EOMONTH` around the made-up 29 February 1900, `MOD` with a very small divisor);
- the last digits of `F.INV`, `RATE` and `POISSON`;
- `TEXT` with the format codes of the computer's language, which are always English here;
- an array where Excel wants one value in `GROUPBY`, `SCAN`, `SWITCH`, `IFERROR` and `XLOOKUP`.

Whole columns that spill are not compared.

### Why `formula-sweep` exists

`REPT("",2147483648)` threw `ArgumentOutOfRangeException` once in the first run of `formula`.
Then it did not come back in 20,000 inputs. A random formula spreads its luck over 333 functions
and about 85 operands, so a bug that needs one function and two particular arguments is a
needle. The sweep goes through every function with every pair of 18 edge values, about 110,000
inputs, and finds such bugs every time. In libFuzzer mode, finding them is the job of coverage
guidance instead.

## Findings

The first round found thirteen bugs. Later rounds found four more: deep formulas, two sheets on one part, and an entry without a name, after the security test plan (`docs/testplan.md`) had shown where to look, and a workbook without root relationships that lost its shared strings in `RemoveActiveContent`. The nightly runs, and the smoke run after their fixes, then found four more. The rows after them are from `xlsx-corrupt` and `xlsx-decay`. All are fixed and have regression tests in
`tests/Avig.Kalkyl.Tests/FuzzFindingsTests.cs`:

| Target | Bug | Effect |
|---|---|---|
| `xlsx-part` | The saver treated an unknown element at sheet level (`mc:AlternateContent`, another program's extension) as "after everything". It wrote the new `sheetData` before it and then copied the original as well. | The file had two `sheetData` elements and **the edit was lost** when the file was opened again. |
| `xlsx-part` | The same bug in `workbook.xml`. | **Every sheet appeared twice** after saving. |
| `xlsx-part` | The saver rebuilt relationships it does not own, and filled in `Target=""` where the attribute was missing. | A relationship the reader had skipped replaced another one with the same Id, so **a sheet disappeared**. |
| `xlsx-part` | A broken `[Content_Types].xml` was not read when the file was opened, only when it was saved. | `OpenAsync` succeeded and `SaveAsync` threw `XmlException`. |
| `xlsx-part` | Broken XML inside a cell (`<v>`, `<f>`, `<is>`) came out as `XmlException`. | The README promises `InvalidDataException`. |
| `xlsx-part` | `<v>1e309</v>` and `NaN` got through `double.TryParse`. | `ArgumentOutOfRangeException` from `CellValue.Number`. |
| `xlsx-part` | A row number after row 1,048,576 was accepted. | It crashed later, during recalculation. |
| `xlsx-part` | A font size outside 1–409 points in styles.xml. | `ArgumentOutOfRangeException` when the file was opened. |
| `formula` | `REPT` with empty text and a count above `int.MaxValue`. The limit check multiplied, and could also overflow. | `ArgumentOutOfRangeException`. |
| `formula` (added later) | About 820 nested parentheses, 700 terms of `1+1+…+1`, or 730 nested functions overflowed the stack. The parser and the evaluator recursed once per level, and the evaluator also recursed once per term of a left-associative chain. | **The process ended.** A stack overflow cannot be caught, so one formula from a user or a file brought down the program. Nesting is now limited to 255 levels and functions inside functions to Excel's 64; deeper gives Invalid. Chains are evaluated in a loop, and the evaluator checks how much stack is left. |
| `xlsx-part` (added later) | Two `<sheet>` elements with the same relationship id opened as two sheets on one part. | Saving wrote the part twice, so the saved file had a duplicate zip entry that no program can read. Two sheets on one part are now a damaged file. |
| `xlsx-part` and `zip-raw` (2026-11-25) | `RemoveActiveContent` kept only the parts the package root led to, but the reader also finds `xl/workbook.xml` when `_rels/.rels` is missing or empty. | The shared strings were left out, and the saved file was **damaged**. The search now starts from the workbook part too. |
| `zip-raw` | A central directory record with a name length of 0 opened. | Saving failed with `ArgumentException`, since an entry cannot be written without a name. Such a file is now damaged when it is opened. |
| `formula-shift` | The lexer did not accept `Sheet!#REF!`, which Excel itself writes and which the shifter writes when a reference ends up off the sheet. | A shared formula moved off the sheet no longer parsed. |
| `roundtrip` | A lone `\r` in text was written as it was. Every XML reader turns it into `\n`. | The text changed silently. It is now written as `_x000D_`, as Excel does. |
| `roundtrip` | `_xc1e5` before a character that gets encoded (a lone surrogate) became `_xc1e5_xD800_`, where the surrogate's escape closes the escape-lookalike before it. | The text came back as `\uC1E5xD800_`. |
| `roundtrip` and `excel-date` | `TryFromSerial` had a fixed end that was too narrow for the 1900 system and too wide for the 1904 system. | The last millisecond of 9999 came back as a number. In the 1904 system the reader threw instead of returning false. |
| `formula-shift` (night runs 2026-11-26 to 12-02) | The lexer read the second sheet of a 3D range with fewer characters than the first, so in `A1:X1$!A1` the sheet was `X1$` and `A1` a cell. And `A1:A1A` was a broken area, so `A1` became a name. | A moved formula was written as `A1:'X1$'!AP25`, which reads as a different formula, and moving it back gave `#REF!`. |
| `zip-raw` (2026-12-02) | A central directory entry named `xl/worksheets\sheet1.xml`. The reader finds it under its slash name, but the saver marked it written under the backslash name. | It was also copied as an unknown part, so the saved file had the sheet twice and was **damaged**. Parts are now written with slashes. |
| `xlsx-part` (corpus-check, out of memory under a 1 GiB heap) | Each array kept to `MaxArrayCells`, but `A*B` holds A, B and the result at once: three arrays of 10 million values are 1.2 GB, and a chain of them more. | **The process ran out of memory** on a formula from a file. The arrays of one formula together may now hold twice `MaxArrayCells`; past that the formula is `#NUM!`. |
| `encrypted` (smoke, 2026-12-04, its first run) | The messages for an encryption Avig.Kalkyl does not read (another cipher, Standard encryption, a certificate) did not start with a known prefix. | `ErrorKind()` gave `Unknown`. They now start like the other password messages and give `PasswordProtected`. |
| `formula` (smoke, 2026-12-02) | A reference that runs to the sheet's edge holds only the cells that are there, so `XFD1` on an empty sheet is an array of one row and no columns. `VLOOKUP` read its first column anyway. | `IndexOutOfRangeException`. It is now `#N/A`. |
| `xlsx-corrupt` and `xlsx-decay` (2026-12-25, their first runs) | An index, an id or a list that is missing in the styles: a cell with a format that is not there, no `cellXfs`, two of them, a first font, fill or border that is gone. | What was added took the free place, so **other cells got the new cell's style**, or the new cell another one. |
| the same | A link whose relationship is gone. | It got the id, and so **the address, of a link that was added**. |
| the same | Elements out of order or twice in a sheet or in `workbook.xml`. | **Names and validations were lost** when something was added. |
| the same | A part in two roles: a sheet that is also the styles, comments that are the note boxes, styles added under the name of a sheet part. | The part was written twice and the saved file was **damaged**. |
| the same | The two readers took different ones of two `sheetData`, of two cells in one place, and of the value and the picture of a cell. | `XlsxReader` and `Workbook` gave different cells. |
| the same | A part that `Workbook.OpenAsync` reads late does not unpack. | It threw `InvalidDataException`, where it promises a result. |
| the same | Numbers in a rule's priority, a rich value, a note box or a picture's anchor that are no numbers or are off the sheet. | `FormatException`, `OverflowException` or `ArgumentOutOfRangeException`. |
| the same | A drawing or comments part with broken XML, read for the first time when the workbook is saved. | `XmlException`. It is now the `InvalidDataException` the README promises. |
| the same | Two relationships with one id, a drawing relationship without an id, a name of a sheet that is not there, a pivot cache that points to another part, comments with two relationships. | What the model showed was not what was saved. |
| `xlsx-corrupt` and `xlsx-decay` (two hours of libFuzzer, 2026-12-25) | Cells without an address (`<c>` without `r`, which the format allows), or with a damaged one. | **The cells after one that was removed or cleared moved to the left** when the workbook was saved. This needs no damage. |
| the same | A link added to a cell that has one in the file already. | Both were listed until the workbook was saved, and removing the new one brought back the old. This needs no damage. |
| the same | Frozen panes beyond the sheet. | `ArgumentOutOfRangeException` when the workbook was saved. |
| the same | A calculation chain that is the shared strings, and a second styles relationship to a part that is not there. | The strings were left out and **the file could not be opened again**; the styles were lost. |
| the same | A reply on another cell than its comment, a table two sheets point to, two sheets with one name. | Inserting and deleting rows and columns moved or left the wrong things. With two sheets of one name it is now refused. |
| opening the saved files in Excel (2026-12-25) | A file without a `Default` for `rels` in its content types, as older LibreOffice writes. | A link, note or picture that was added gave the sheet a relationships part without a type, and **Excel refused the file**. This needs no damage. |
| `check-in-excel.ps1` (2026-12-25) | A file with a prefix on its elements (`x:worksheet`), as Microsoft's Open XML SDK writes. What was written into its parts had no prefix and so no namespace. | **Excel refused every such file after it was saved.** The package read it, since it goes by local names. |
| `xlsx-edit` (2026-12-25) | Names, tables, rules, copies, filters and drawings after several calls: a sheet renamed under a pivot table, a table heading changed, a copy of a copy, a file's filter after rows were moved. | What was saved was not what the model said, or depended on when it was saved. |
| the same | A filter over a sheet with a table. | **Excel refused the file.** It is now `Conflict`. |
| `recalc` (2026-12-25) | A changed name, a new sheet, a table made larger, a hidden row, a spill that went away. | What depended on it **kept its old value** in `RecalculateAsync()`. |
| the same | Everything that depended on a circular reference was 0, and a reference in the branch of `IF` that is not taken was called a circle. | Wrong values where Excel has right ones. |
| `xlsx-broken` (2026-12-25) | `await using` on a writer whose stream had broken or been cancelled tried to finish the file. | The caller got `InvalidOperationException` or an unusable file in place of the stream's own exception. |
| `compare-with-excel.ps1` (2026-12-25) | Numbers in text did not follow the culture; 43 functions from the Analysis ToolPak took a range; `STDEVA`, `MAXA` and others counted text in an array; `CHOOSE` gave one error for a whole array; `PMT` over very many periods; and about ten more. | Other values than Excel. The answers are in `ExcelComparisonTests.cs`. |
| `xlsx-edit` (libFuzzer, 2026-12-25) | The rows of all the sparklines of a file deleted. | An empty list of them was left, and **Excel refused the file**. |
| the same | A sheet copied, or rows inserted, before an array formula was calculated. | It was saved as an ordinary formula and **showed only its first value**. |
| the same | Columns put into a table got their headings when the workbook was saved. | `AutoFitColumns` and formulas saw empty headings until then. Excel writes them at once. |
| the same | `Subtotal` on rows in six or seven groups. | `InvalidOperationException` with half of the rows inserted. It is now `Invalid`, before anything is changed. |
| `formula` (2026-12-25) | `=A1:XF57665`, a range alone in a cell, over `MaxArrayCells`. | `RecalculateAsync` **threw** and calculated nothing. The cell is now `#NUM!`. |

`writers` and `xlsx-cost` have found nothing.

Two findings were bugs in the harness, not in the package. `excel-date` complained about the
order around day 60. That is the made-up date 1900-02-29, which reads as the 28th on purpose.
`formula-shift` complained about `==x`, because the shifter takes off one leading `=`. Both cases
are now excluded in the targets, with a comment that says why.

## Checking that a target is alive

A target that cannot find anything reports zero findings just as confidently as a target that
tests bug-free code. The only way to tell them apart is to break the code on purpose and see
whether the fuzzer notices. These are the results with `--seed 11`:

| Target | Sabotage | Result |
|---|---|---|
| `xlsx-part` | remove the row limit in `CellXml.RowIndex` | 5 findings in 456 inputs |
| `xlsx-part` | remove the 32,767-character check in `CellXml.Text` | 5 findings in 1,065 inputs. The first version found nothing: the long-text token rarely landed inside a cell, so the generator now puts long text in the template's own cells. |
| `zip-raw` | remove the empty-name check in `XmlParts.CheckEntriesAsync` | 5 findings in 8,775 inputs |
| `xlsx-corrupt` | keep a cell's format index when the file has no such format (`DocumentLoader`) | 5 findings in 502 inputs |
| `xlsx-decay` | the same | 4 findings in 3,000 inputs |
| `xlsx-variant` | keep the root's prefix (`RootXml`) | 5 findings in 50 inputs |
| `xlsx-edit` | do not move the anchors in a file's drawing when rows are inserted (`StructureXml.MoveDrawingBy`) | 5 findings in 270 inputs |
| `recalc` | ignore `Workbook.EverythingChanged` | 5 findings in 86 inputs |
| `writers` | leave out `hidden` on rows in `SheetWriter` | 5 findings in 5 inputs |
| `xlsx-broken` | finish the file in `XlsxWriter.DisposeAsync` also after a failed write | 5 findings in 48 inputs |
| `xlsx-cost` | allocate 64 bytes per row number for every row | 5 findings in 285 inputs |
| `encrypted` | remove the bounds check in `CompoundFile.Sector` | 5 findings in 39 inputs |
| `formula` | make `FunctionCall.TryInteger` throw instead of returning `#NUM!` | 4 findings in 20,000 inputs |
| `formula` | raise the parser's nesting limit from 255 to 1,000,000 | the process ends with a stack overflow; run with `--trace` to keep the input |
| `formula-sweep` | remove the empty-text check in `REPT` | 3 findings in 110,000 inputs |
| `formula-shift` | move the limit in `FormulaShifter` by one | 5 findings in 3,134 inputs |
| `roundtrip` | stop encoding `\r` in `CellText` | 5 findings in 35 inputs |
| `cell-text` | use `LooksLikeEscape` instead of `WouldLookLikeEscape` | 5 findings in 690 inputs |
| `excel-date` | round towards zero instead of away from zero | 5 findings in 16 inputs |
| `cell-address` | make `ToString` add a row for columns from 16,000 | 5 findings in 115 inputs |

Two attempts showed why the check is needed.

- **The REPT bug:** removing the REPT fix gave zero findings in `formula`. That is why
  `formula-sweep` exists.
- **Unknown elements:** putting the unknown-element bug back in the saver also gave zero
  findings. The fix that skips an element already written covers the same bug, so the sabotage
  broke nothing.

`formula` is the weakest target. Four findings in 20,000 inputs is enough to show that it is
alive, but not to trust it to find a bug in one particular function. That is the job of
`formula-sweep` and libFuzzer.

## Running

```powershell
# Every target, 20,000 inputs each
dotnet run -c Release -- all --smoke

# One target with a fixed seed, so that a finding can be reproduced
dotnet run -c Release -- roundtrip --smoke --iter 100000 --seed 42

# The whole sweep over the functions (about 110,000 inputs, 40 s)
dotnet run -c Release -- formula-sweep --smoke --iter 110000

# Print the whole exception for a saved input
dotnet run -c Release -- xlsx-part --repro findings/xlsx-part/crash-00000004-000543.bin

# For xlsx-part: also write out the built file and the saved file, to open and compare them
dotnet run -c Release -- xlsx-part --repro <file> --dump C:\temp\dump
```

```powershell
# Real workbooks: without damage first, then damaged, then how much is left of them
dotnet run -c Release -- xlsx-corrupt --undamaged
dotnet run -c Release -- xlsx-corrupt --smoke --iter 1000 --seed 1
dotnet run -c Release -- xlsx-decay --report 60 --seed 1

# The same workbook written in other ways, and calls in a row (a few hundred inputs a minute)
dotnet run -c Release -- xlsx-variant --undamaged
dotnet run -c Release -- xlsx-edit --smoke --iter 200 --seed 1
dotnet run -c Release -- xlsx-edit --shrink findings/xlsx-edit/crash-0000003e-000033.bin
```

To run every saved input (`corpus/` and `findings/`) in a process of its own, with a time limit and a 1 GiB heap, use `./corpus-check.ps1`. That catches the stack overflows, out-of-memory failures and hangs that end or stall the smoke runner.

Findings are saved in `findings/<target>/` as `crash-<seed>-<iteration>.bin`. An input that
takes more than five seconds is saved as `slow-…`. A stack overflow ends the process before any
`catch` runs. In that case, run again with the same `--seed` and add `--trace`: every input is
then written to `findings/<target>/last-input.bin` before it runs. `findings/` is not under
version control. A real finding should become a regression test instead.

### Coverage-guided with libFuzzer

Two programs are needed:

1. `sharpfuzz`, which `fuzz.ps1` installs if it is missing: `dotnet tool install -g SharpFuzz.CommandLine`
2. `libfuzzer-dotnet.exe`, from [Metalnem/libfuzzer-dotnet](https://github.com/Metalnem/libfuzzer-dotnet/releases). Put it in `~\bin\` or on `PATH`.

```powershell
./fuzz.ps1 -Target xlsx-part                              # 60 s
./fuzz.ps1 -Target formula -RuntimeSeconds 600 -Workers 4
./fuzz.ps1 -Target roundtrip -RuntimeSeconds 28800         # overnight
./fuzz-night.ps1 -TotalHours 8 -Workers 4                  # every target in turn, then corpus-check
```

The script publishes the harness and instruments only `Avig.Kalkyl.dll`. It then runs
libFuzzer with `corpus/<target>/` as seeds. The inputs libFuzzer finds interesting go to
`%LOCALAPPDATA%\Avig.Kalkyl.Fuzz\corpus-work\<target>\`. That is outside the repo, so the seeds
stay small and OneDrive does not upload a night's thousands of files. The seeds were made with
`--write-corpus 16 --seed 1` and can be made again the same way.

`fuzz-night.ps1` splits the time by weight: the package targets get the most, and
`attribute-sweep` is left out, because under libFuzzer it runs the harness of `xlsx-part`. It
writes a log to `findings/night-<date>.log`, ends with `corpus-check.ps1` and, where Excel is
installed, `check-in-excel.ps1` and `compare-with-excel.ps1` with the date as the seed, and keeps the
computer awake until it is done. The comparison is for reading and does not fail the night.

#### Every night

`schedule-night.ps1` puts `fuzz-night.ps1` in Windows Task Scheduler as the task
`Avig.Kalkyl fuzz night`:

```powershell
./schedule-night.ps1                                      # every night 23:00, 7 h, 4 workers
./schedule-night.ps1 -At 22:30 -TotalHours 8 -Workers 8
./schedule-night.ps1 -Once                                # the coming night only
./schedule-night.ps1 -Show                                # next run, last result, latest log
./schedule-night.ps1 -Remove
```

The task runs as you, and only while you are logged on (a locked screen is fine), so it needs
no stored password and no administrator. It wakes the computer from sleep. A night missed
because the computer was off is not made up in the morning. A last result of 0 means nothing
was found; 1 means a finding, or that corpus-check or Excel failed: read the log.

The first libFuzzer runs (2026-11-24, libfuzzer-dotnet v2025.05.02) found two bugs within a
minute that 50,000 smoke inputs had missed:

- **A defect in .NET 10's `System.Xml`.** `XmlTextReaderImpl` throws
  `ArgumentOutOfRangeException` from `Buffer.BlockCopy` for one malformed XML declaration read
  from a deflate stream. .NET 11 gives `XmlException`. `DepthLimitedXmlReader` now reports it as
  broken XML. Note that a file-based app (`dotnet run probe.cs`) runs on the newest runtime
  installed, not on .NET 10, so a probe of this kind must say `#:property TargetFramework=net10.0`.
- **`<sheet>` outside `<sheets>`.** A mutated `<sheetz>` still gave its sheets to the reader,
  and the saver wrote them twice. Sheets and names are now read only from their own sections.

After the fixes, three minutes each with 4 workers (about 610,000 inputs for `xlsx-part` and
2 million for `zip-raw`) gave nothing.

## Adding a target

1. Write a `FuzzTarget` with a harness and a generator. The generator should mostly give valid
   input, with a dense sprinkling of what tends to go wrong. Random bytes never become a
   formula or a sheet, and then the target only tests the branch that rejects the input.
2. Add the target to `Program.Targets` and to the `ValidateSet` in `fuzz.ps1`.
3. Run `--write-corpus 16` for the target.
4. **Break the code on purpose** and check that the target finds it. Add the sabotage to the
   table above.
