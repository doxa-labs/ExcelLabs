# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

ExcelLabs is a small C# library (NuGet package `Excel.Labs`) for creating `.xlsx` files via DocumentFormat.OpenXml. The publishable library is the single project `Excel.Labs/` (netstandard2.0); everything else in the solution is a demo console app exercising it on different frameworks (.NET Framework 4.7.2, .NET 5–8, .NET 10).

## Commands

```powershell
dotnet build --configuration Release   # build (CI: windows-latest, .NET 8 + 10 SDKs)
dotnet test                            # runs Excel.Labs.Tests on net10.0, net8.0 and net472
dotnet run --project Excel.Labs.NET10Demo   # run the current demo; writes an .xlsx under bin/.../Files/
```

- Building the full solution requires Windows/.NET Framework reference assemblies (the `Excel.Labs.Demo` project is old-style csproj targeting net472). Building just `Excel.Labs/Excel.Labs.csproj` needs only the .NET SDK.
- `GeneratePackageOnBuild` is on for the library, so every build produces the NuGet package. The package `Version` lives in `Excel.Labs/Excel.Labs.csproj` (currently 4.3.0) and must be bumped for releases; release notes go in the csproj `PackageReleaseNotes` and the README.
- The nuget.org page shows `Excel.Labs/README.nuget.md` (packed as `README.md`), not the root README. Keep it short, use only absolute links and images, and update it when the public API changes. `dotnet pack Excel.Labs/Excel.Labs.csproj -c Release` also makes a `.snupkg`. SourceLink (`Microsoft.SourceLink.GitHub`, `PrivateAssets=all`) is build-only: the nuspec must list no dependencies. On GitHub Actions `ContinuousIntegrationBuild` turns on by itself. Pack a release for nuget.org from a clean, committed tree with `dotnet pack Excel.Labs/Excel.Labs.csproj -c Release -p:ContinuousIntegrationBuild=true`, so the PDB has repository-relative paths and the build is reproducible.
- Releasing: `.github/workflows/release.yml` publishes to nuget.org with Trusted Publishing (OIDC, no stored API key) when a tag `vX.Y.Z` matching `<Version>` is pushed. It builds, tests, packs, checks the nuspec has no dependencies, pushes `.nupkg` + `.snupkg`, then creates the GitHub release. The `publish` job runs in the `nuget` environment, which only `v*.*.*` tags can deploy to; the nuget.org policy needs workflow file `release.yml` and environment `nuget`, and the repo secret `NUGET_USER` holds the nuget.org profile name. A manual run (workflow_dispatch) only packs.
- The library uses `GenerateDocumentationFile`, so XML doc comments are required on public members.
- `Excel.Labs.Tests` (xUnit) references `DocumentFormat.OpenXml` only to validate generated files against the official schema (`XlsxAssert.IsValid`). That dependency must never move into the library.
- End-of-life demo targets (net5/6/7, net472) are kept on purpose: the library promises support for old runtimes. The README "Platform support" chart (mermaid gantt) and table list Microsoft end dates; update both when a new .NET version ships or a support date passes.

## Architecture

Since v4.0.0 the library has **no package dependencies**: it writes the .xlsx ZIP package itself with `System.IO.Compression`. Public types live in namespace `Doxa.Labs.Excel.Models` (the namespace does not match the folder/assembly name); the writer lives in `Doxa.Labs.Excel.Internal`.

- `Models/ExcelLabs.cs`: static API for one sheet. `SaveFile`, `SaveFileWithCleanXmlText`, `SaveToStream`, `ToBytes`, `SaveList`, `ListToBytes`. Helpers: `CleanTextForXml`, `ColumnIndexToColumnLetter`, `ColumnLetterToColumnIndex`.
- `Models/ExcelWorkbook.cs`, `Models/ExcelSheet.cs`: several sheets; `AddTable` for `IEnumerable<T>` / `DataTable`. Named `Excel*` on purpose: `Workbook`/`Worksheet` clash with `DocumentFormat.OpenXml.Spreadsheet`.
- `Models/TableOptions.cs` (+ `ExcelColumnAttribute`). `ExcelFormula` and `ExcelLink` live in `Cellx.cs`; `Cellx(int, object?, string)` keeps typed values in `TypedValue`, and setting `Value` clears it.
- `Models/SheetFeatures.cs`: `PrintSettings`, `PaperSize`, `HighlightCondition`, `DocumentProperties`. Rules (conditional formats, validations, protection) are methods on `SheetOptions` and live as data in `Internal/SheetRules.cs`.
- `Models/ExcelStreamWriter.cs`: one sheet written row by row with inline strings (no shared string table, flat memory). It reuses `XlsxWriter.WriteSheetStart/WriteRowStart/WriteCell/WriteSheetEnd/WriteWorkbookParts`. Non-seekable streams are wrapped in `Internal/PositionCountingStream` because .NET Framework's `ZipArchive` reads `Position`.
- Every entry point goes through `Internal/SheetBuilder.Add` (cells → `SheetModel`, typed values, links, tables) and then `XlsxWriter`. `Internal/FileOutput.cs` validates the title (path traversal).
- `Models/Cellx.cs`: `{RowIndex, ColumnName, Value}`. `RowIndex` starts at 1 (lower throws `ZeroIndexException`). `ColumnName` of `"-1"` (the default), null or empty means "next column": after the last used column of that row.
- `Models/Exceptions.cs`: `ZeroIndexException`, `NullCellListException`.
- `Models/CellStyle.cs` (+ `BorderLine`, `HorizontalAlign`, `VerticalAlign`) and `Models/SheetOptions.cs`: styling and sheet layout. Enum names avoid `BorderStyle`/`HorizontalAlignment` so they do not clash with WinForms or OpenXml types.
- `Internal/StyleTable.cs`: dedups fonts/fills/borders/number formats/cell formats and writes `styles.xml`. Custom number format ids start at 164.
- `Internal/DisplayLength.cs`: estimates displayed text length (with number formats) for `AutoFitColumns`.
- `Internal/WorkbookModel.cs`: sorted rows/columns per sheet (cells may arrive in any order; the same cell twice → last wins) and format limits.
- `Internal/TableDefinition.cs`, `NumberFormats.cs`: table validation (names, styles, unique headers) and default formats for dates (built-in 14/22) and durations.
- `Internal/XlsxWriter.cs`: writes `[Content_Types].xml`, rels, `workbook.xml`, `styles.xml`, one `sheetN.xml` per sheet and `sharedStrings.xml` by hand. Worksheet children must follow the schema order: `sheetPr`, `sheetViews`, `cols`, `sheetData`, `sheetProtection`, `mergeCells`, `conditionalFormatting`, `dataValidations`, `hyperlinks`, `printOptions`, `pageMargins`, `pageSetup`, `headerFooter`, `legacyDrawing`, `tableParts`. Sheet relationship ids come from `SheetRelationships` (external hyperlinks, tables, comments, VML note shapes). Notes need both `commentsN.xml` and a legacy `vmlDrawingN.vml`, or Excel does not show them. Formulas are written without cached values, so `workbook.xml` gets `calcPr fullCalcOnLoad="1"`.
- `Internal/XmlText.cs`, `CellReference.cs`, `SheetNames.cs`: escaping/validation, A1 references, sheet name sanitizing.

Rules the writer relies on:
- A value is a Number only in the invariant xsd:double form (`1500`, `-2.5`, `1e3`); `"1,500"` stays text. Never use culture-aware parsing.
- Validate user input before `FileOutput.Open` (in `SheetBuilder`/`ApplyOptions`/`ExcelWorkbook.Build`): an exception inside `XlsxWriter` leaves a half-written file.
- Every user string goes through `XmlText` escaping. Invalid XML characters throw in `SaveFile`; `SaveFileWithCleanXmlText` removes them.
- The title is validated as a plain file name (no separators, no `..`) to prevent path traversal.

Verify generated files with the tests (`XlsxAssert.IsValid` runs the official validator) and, on a machine with Excel, `tools/Test-InExcel.ps1`, which opens files in real Excel and reports any that need repair.

When the public API changes, update the demo projects (at minimum `Excel.Labs.NET10Demo`) and the usage examples in `README.md`, which serves as the package documentation. `README.tr.md` is its Turkish twin: give it the same change (same sections and code blocks, translated text and release notes), and keep the `English · Türkçe` switch at the top of both.
