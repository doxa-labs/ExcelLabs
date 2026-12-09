<p align="right"><b>English</b> · <a href="README.tr.md">Türkçe</a></p>

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="docs/brand/logo-white.svg">
    <source media="(prefers-color-scheme: light)" srcset="docs/brand/logo-dark.svg">
    <img src="docs/brand/logo-dark.svg" height="120" alt="ExcelLabs">
  </picture>
</p>

<h3 align="center">Create Excel files from C#.<br>No dependencies, one small DLL, every .NET.</h3>

<p align="center">
  <a href="https://github.com/doxa-labs/ExcelLabs/actions/workflows/workflow.yml"><img src="https://github.com/doxa-labs/ExcelLabs/actions/workflows/workflow.yml/badge.svg?branch=master" alt="Build and test"></a>
  <a href="https://github.com/doxa-labs/ExcelLabs/actions/workflows/codeql.yml"><img src="https://github.com/doxa-labs/ExcelLabs/actions/workflows/codeql.yml/badge.svg?branch=master" alt="CodeQL"></a>
  <br>
  <a href="https://www.nuget.org/packages/Excel.Labs"><img src="https://badgen.net/nuget/v/Excel.Labs?label=NuGet&color=004880" alt="NuGet version"></a>
  <a href="https://www.nuget.org/packages/Excel.Labs"><img src="https://badgen.net/nuget/dt/Excel.Labs?label=downloads&color=004880" alt="NuGet downloads"></a>
  <img src="https://badgen.net/badge/.NET%20Standard/2.0/512BD4" alt=".NET Standard 2.0">
  <img src="https://badgen.net/badge/dependencies/0/2ea44f" alt="Zero dependencies">
  <a href="LICENSE"><img src="https://badgen.net/badge/license/MIT/2ea44f" alt="MIT license"></a>
</p>

<table align="center">
  <tr>
    <td align="center" width="170"><b>164 tests</b><br><sub>on .NET 10, .NET 8 and .NET Framework 4.7.2</sub></td>
    <td align="center" width="170"><b>Millions of rows</b><br><sub>streaming writer, flat memory</sub></td>
    <td align="center" width="170"><b>~100 KB</b><br><sub>one DLL, no OpenXml</sub></td>
    <td align="center" width="170"><b>.NET Framework 4.6.2 to .NET 11</b><br><sub>one .NET Standard 2.0 build</sub></td>
  </tr>
</table>

<p align="center">
  <a href="#installation">Install</a> ·
  <a href="#features">Features</a> ·
  <a href="#platform-support">Platform support</a> ·
  <a href="#release-notes">Release notes</a> ·
  <a href="https://github.com/sponsors/doxa-labs">Sponsor</a>
</p>

***

### Features

This tool provides a C# based solution to create Excel files without complex queries. This package supports Android, iOS, Linux, macOS and Windows.

- **Zero dependencies** since v4.0.0: the package writes the .xlsx format itself. No DocumentFormat.OpenXml, no System.IO.Packaging.
- **Small:** one DLL of about 100 KB. v3 pulled about 8.5 MB of OpenXml assemblies into every app.
- **Runs everywhere .NET Standard 2.0 runs:** .NET Framework 4.6.2+, .NET Core 2.0+, .NET 5 to .NET 11, Mono, Xamarin and Unity.
- **Styles and layout:** fonts, colors, borders, number formats, merged titles, frozen panes, auto-fit columns.
- **Data:** several sheets, Excel tables from `List<T>` or `DataTable`, typed values, formulas, links.
- **Rules and output:** conditional formats, dropdowns, notes, printing, sheet protection, and a streaming writer for millions of rows.

### Platform support
Microsoft ends support for each .NET version on a fixed date. Many apps keep running on those versions for years, so **Excel.Labs keeps supporting them**. The package targets .NET Standard 2.0. CI runs the tests on .NET Framework 4.7.2, .NET 8 and .NET 10, and builds the .NET 5, 6 and 7 demo apps.

In the chart, each section has two bars. **Microsoft** is Microsoft's support window; a finished (faded) bar means that support has ended. **Excel.Labs** is our support, which goes on after Microsoft stops. Bars that reach the end of 2029 have no fixed end date: 2029 is only the edge of the chart.

```mermaid
gantt
    title Microsoft support vs Excel.Labs support
    dateFormat YYYY-MM-DD
    axisFormat %Y
    todayMarker stroke-width:3px,stroke:#d33

    section .NET Framework 4.6.2
    Microsoft      :        2016-08-02, 2027-01-12
    Excel.Labs     :active, 2019-09-02, 2029-12-31
    section .NET Framework 4.7.2 / 4.8
    Microsoft (follows Windows, no end date) : 2018-04-30, 2029-12-31
    Excel.Labs     :active, 2019-09-02, 2029-12-31
    section .NET Core 2.1 / 3.1
    Microsoft      :done,   2018-05-30, 2022-12-13
    Excel.Labs (since .NET Standard 2.0 release) :active, 2019-09-02, 2029-12-31
    section .NET 5
    Microsoft      :done,   2020-11-10, 2022-05-10
    Excel.Labs     :active, 2021-02-22, 2029-12-31
    section .NET 6
    Microsoft      :done,   2021-11-08, 2024-11-12
    Excel.Labs     :active, 2021-11-30, 2029-12-31
    section .NET 7
    Microsoft      :done,   2022-11-08, 2024-05-14
    Excel.Labs     :active, 2023-03-28, 2029-12-31
    section .NET 8
    Microsoft      :done,   2023-11-14, 2026-11-10
    Excel.Labs     :active, 2024-06-11, 2029-12-31
    section .NET 9
    Microsoft      :done,   2024-11-12, 2026-11-10
    Excel.Labs     :active, 2024-11-12, 2029-12-31
    section .NET 10
    Microsoft      :        2025-11-11, 2028-11-14
    Excel.Labs     :active, 2026-06-03, 2029-12-31
    section .NET 11
    Microsoft      :        2026-11-10, 2028-11-14
    Excel.Labs     :active, 2026-11-10, 2029-12-31
```

| Runtime | Microsoft support ends | Excel.Labs | How we check it |
| :-- | :-- | :-- | :-- |
| .NET Framework 4.6.2 | 12 Jan 2027 | ✅ Supported | Same build as 4.7.2 |
| .NET Framework 4.7.2 / 4.8 / 4.8.1 | With Windows | ✅ Supported | Tests run on net472, demo app |
| .NET Core 2.1 / 3.1 | Ended 2021 / 2022 | ✅ Supported since the .NET Standard 2.0 release (Sep 2019) | .NET Standard 2.0 build |
| .NET 5 | Ended May 2022 | ✅ Supported | Demo app |
| .NET 6 | Ended Nov 2024 | ✅ Supported | Demo app |
| .NET 7 | Ended May 2024 | ✅ Supported | Demo app |
| .NET 8 (LTS) | Ended Nov 2026 | ✅ Supported | Tests run on net8.0, demo app |
| .NET 9 | Ended Nov 2026 | ✅ Supported | .NET Standard 2.0 build |
| .NET 10 (LTS) | Nov 2028 | ✅ Supported | Tests run on net10.0, demo app |
| .NET 11 | Nov 2028 | ✅ Supported | .NET Standard 2.0 build |

Excel.Labs versions over the years: v1 (2019, first .NET Standard 2.0 release), v2 (2021, .NET 5), v3 (2024, OpenXml 3, .NET 8), v3.0.4 (June 2026, .NET 10), v4 (December 2026, no dependencies).

### Installation

#### NuGet Package Manager
```C#
PM> Install-Package Excel.Labs
```

#### .NET CLI
```C#
> dotnet add package Excel.Labs
```

<a name="release-notes"></a>

#### Release Notes - v4.3.1 - December 2026
- **Package icon:** Visual Studio and nuget.org now show the Excel.Labs logo next to the package.
- **New logo:** an X on a spreadsheet grid. This README shows a white logo on dark themes and a navy one on light themes.
- No code changes. The library is the same as in 4.3.0.

#### Release Notes - v4.3.0 - December 2026
- **New:** `ExcelStreamWriter` writes millions of rows with flat memory (100,000 rows in about half a second).
- **New:** conditional formats: `AddDataBar`, `AddColorScale`, `AddHighlight`.
- **New:** data validation: `AddDropdown`, `AddDropdownFromRange`, `AddNumberRule`.
- **New:** cell notes with `Cellx.Note`.
- **New:** sheet protection with `Protect(password)` (salted SHA-512, as Excel stores it) and `CellStyle.Locked = false` for editable cells.
- **New:** printing: landscape, paper size, fit to page width, repeated header rows, page header and footer. `ShowGridLines = false` for clean reports.
- **New:** document properties (title, author, company...) with `ExcelWorkbook.Properties`.
- **Renamed:** `Formula` → `ExcelFormula` and `Link` → `ExcelLink`, so they do not clash with `DocumentFormat.OpenXml` types.
- **Package:** a README on the nuget.org page, SourceLink and a symbol package (`.snupkg`), so you can step into the library source while debugging. Still no package dependencies.

#### Release Notes - v4.2.0 - December 2026
- **New:** `ExcelWorkbook` and `ExcelSheet` for workbooks with several sheets.
- **New:** `ExcelSheet.AddTable` writes a `List<T>` or a `DataTable` as an Excel table with filter buttons and banded rows. `[ExcelColumn]` renames, orders, formats or skips properties.
- **New:** `ExcelLabs.SaveList` and `ExcelLabs.ListToBytes`: a whole list in one line.
- **New:** typed values. `new Cellx(row, value)` accepts numbers, `bool`, `DateTime`, `DateTimeOffset` and `TimeSpan`. Dates get the user's short date format.
- **New:** `ExcelFormula` cells, calculated by Excel when the file opens, and `ExcelLink` cells for web, e-mail and in-workbook links.

#### Release Notes - v4.1.0 - December 2026
- **New:** `Cellx.Style` with `CellStyle`: bold, italic, underline, strikethrough, font name, size and color, fill color, borders, alignment, wrap text and number formats.
- **New:** `SheetOptions`: column widths, auto-fit columns, row heights, merged cells and frozen rows/columns.
- Equal styles are stored once in the file, however many cells use them.
- Empty values are written as empty cells, so a styled empty cell can fill a merged title.

#### Release Notes - v4.0.0 - December 2026
- **No package dependencies:** DocumentFormat.OpenXml is removed. Your app no longer downloads ~8.5 MB of transitive packages.
- **Fixed:** cells without a column name now get real references (A1, B1, ...) instead of an invalid `-1`.
- **Fixed:** numbers no longer depend on the machine's culture. `1500.75` is a number, `1,500` stays text, so Excel never asks to repair the file.
- **Fixed:** cells can be added in any order. Rows and columns are sorted for you.
- **Safer:** the title must be a plain file name (no `..` or path separators). Invalid sheet names are made valid instead of corrupting the file.
- **New:** `SaveToStream` and `ToBytes` to return files from web APIs without touching the disk.
- **New:** `ColumnLetterToColumnIndex`, the reverse of `ColumnIndexToColumnLetter`.
- The public API is unchanged. Existing code compiles and runs as before.

#### Release Notes - v3.0.4 - June 2026
- .NET 10 support
- DocumentFormat.OpenXml 3.5.1
- Fixed issue where temp files were shareable and not deleted on close
- SaveFileWithCleanXmlText, CleanTextForXml and ColumnIndexToColumnLetter functions added

### Definition

#### Model
```C#
public class Cellx
{
   public int RowIndex { get; set; }
   public string ColumnName { get; set; }
   public string Value { get; set; }
}
```

#### Usage
```markdown
1. Create a Cell List
2. Add Some Data
3. Call SaveFile Function

Optionals with June 2024 v3.0.3 Update
4. Call XML-safe SaveFileWithCleanXmlText Function
5. Call CleanTextForXml to clean not-allowed XML characters
6. Call ColumnIndexToColumnLetter to Convert integer to Excel Column Letter like 1 to A

New with December 2026 v4.0.0 Update
7. Call ToBytes or SaveToStream to get the file without writing to disk
8. Call ColumnLetterToColumnIndex to Convert Excel Column Letter to integer like AB to 28
```

```C#
string title = "Excel Labs NuGet";
string sheetName = "Simple and Fast";
string path = AppDomain.CurrentDomain.BaseDirectory;

// 1. create a cell list
List<Cellx> cells = new List<Cellx>();

// 2. values as an array
List<string> languages = new List<string>() {
    "Java", // A
    "C#", // B
    "Javascript", // C
    "Swift", // D
    "Php", // E
    "Python", // F
    "Go", // G
    "Swift", // H
    "", // I
    "", // J
    "", // K
    "Objective-C", // L
    "C++", // M
    "F#", // N
    "2024 June" // O
};
    
foreach (string lang in languages)
{
    // no column name for ordered columns
    cells.Add(new Cellx(1, lang));
}

// 3. single value with column name
cells.Add(new Cellx(2, "Fortran", "A"));
cells.Add(new Cellx(2, "Cobol", "D"));
cells.Add(new Cellx(2, "Pascal", "I"));

// 4. single value without column name
cells.Add(new Cellx(3, "Visual Studio"));
cells.Add(new Cellx(3, "Webstorm"));
cells.Add(new Cellx(3, "Xcode"));
cells.Add(new Cellx(3, "Notepad"));

// call save function
ExcelLabs.SaveFile(title, path, sheetName, cells);

// call safe save function
ExcelLabs.SaveFileWithCleanXmlText(title, path, sheetName, cells);

// clean not-allowed XML characters
string safeToWriteText = ExcelLabs.CleanTextForXml(title + " safe");
Console.WriteLine("Safe text: " + safeToWriteText);

// convert integer to Excel Column Letter like 1 to A
string excelColumnLetter1 = ExcelLabs.ColumnIndexToColumnLetter(1);
Console.WriteLine("1 to column letter: " + excelColumnLetter1); // A

// convert integer to Excel Column Letter like 1 to G
string excelColumnLetter7 = ExcelLabs.ColumnIndexToColumnLetter(7);
Console.WriteLine("7 to column letter: " + excelColumnLetter7); // G

// v4.0.0: get the file as bytes, for example in an ASP.NET Core controller
byte[] bytes = ExcelLabs.ToBytes(sheetName, cells);
// return File(bytes, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "report.xlsx");

// v4.0.0: or write it straight into any stream
using (var stream = File.Create(Path.Combine(path, "report.xlsx")))
{
    ExcelLabs.SaveToStream(stream, sheetName, cells);
}

// v4.0.0: convert Excel Column Letter to integer like AB to 28
int columnIndex = ExcelLabs.ColumnLetterToColumnIndex("AB"); // 28
```

#### Styling and layout (v4.1.0)
![Styled report](docs/images/styled-report.png)

```C#
var title = new CellStyle { Bold = true, FontSize = 16, FontColor = "#FFFFFF", FillColor = "#1F4E78", HorizontalAlign = HorizontalAlign.Center };
var header = new CellStyle { Bold = true, FillColor = "#DDEBF7", Border = BorderLine.Thin, HorizontalAlign = HorizontalAlign.Center };
var money = new CellStyle { NumberFormat = "#,##0.00", Border = BorderLine.Thin };
var percent = new CellStyle { NumberFormat = "0.0%", FontColor = "#375623" };

var cells = new List<Cellx>
{
    new Cellx(1, "Sales Report 2026") { Style = title },
    new Cellx(2, "Region") { Style = header }, new Cellx(2, "Q1") { Style = header }, new Cellx(2, "Growth") { Style = header },
    new Cellx(3, "Europe"), new Cellx(3, "120500.5") { Style = money }, new Cellx(3, "0.1137") { Style = percent },
};

var layout = new SheetOptions { FreezeRows = 2, AutoFitColumns = true }
    .Merge("A1:C1")          // title across three columns
    .SetRowHeight(1, 28)
    .SetColumnWidth("A", 20); // manual widths win over auto-fit

ExcelLabs.SaveFile("report", path, "Sales", cells, layout);
```

| `CellStyle` | Values |
| :-- | :-- |
| `Bold`, `Italic`, `Underline`, `Strikethrough`, `WrapText` | `true` / `false` |
| `FontName`, `FontSize` | `"Arial"`, `12` (default Calibri 11) |
| `FontColor`, `FillColor`, `BorderColor` | `"#C00000"`, `"C00000"` or `"FFC00000"` |
| `Border` | `BorderLine.Thin`, `Medium`, `Thick`, `Dashed`, `Dotted`, `Double` |
| `HorizontalAlign`, `VerticalAlign` | `Left`, `Center`, `Right`, `Justify` / `Top`, `Center`, `Bottom` |
| `NumberFormat` | Any Excel format: `"#,##0.00"`, `"0%"`, `"dd.mm.yyyy"`, `"#,##0 \"₺\""` |

#### Lists, tables and workbooks (v4.2.0)
![Excel table](docs/images/excel-table.png)

```C#
public class Product
{
    [ExcelColumn(Order = 0)] public int Id { get; set; }
    public string Name { get; set; }
    [ExcelColumn(NumberFormat = "#,##0.00")] public decimal Price { get; set; }
    public DateTime Added { get; set; }
    public bool InStock { get; set; }
    [ExcelColumn(Ignore = true)] public string InternalCode { get; set; }
}

// one line: an Excel table with a frozen header and fitted columns
ExcelLabs.SaveList("products", path, "Products", products);

// several sheets, formulas and links
var workbook = new ExcelWorkbook();
workbook.AddSheet("Products").AddTable(products, "A1", new TableOptions { Name = "Products", Style = "TableStyleMedium2" });

workbook.AddSheet("Summary")
    .Add(new Cellx(1, "Total price"))
    .Add(new Cellx(1, new ExcelFormula("SUM(Products[Price])")))
    .Add(new Cellx(2, "Created"))
    .Add(new Cellx(2, DateTime.Today))
    .Add(new Cellx(3, new ExcelLink("https://github.com/doxa-labs/ExcelLabs", "ExcelLabs on GitHub")))
    .Add(new Cellx(4, new ExcelLink("#Products!A1", "Back to the list")));

workbook.SaveFile("report", path);            // or workbook.ToBytes() / workbook.SaveToStream(stream)
```

![Formulas and links](docs/images/formulas-links.png)

`AddTable` also accepts a `DataTable`. Set `TableOptions.AsExcelTable = false` for plain cells with a bold header.

#### Rules, notes, printing and protection (v4.3.0)
![Conditional formats](docs/images/conditional-formats.png)

```C#
var workbook = new ExcelWorkbook();
workbook.Properties.Title = "Targets 2026";
workbook.Properties.Author = "Doxa Labs";

ExcelSheet sheet = workbook.AddSheet("Targets");
sheet.Add(new Cellx(1, "Status") { Note = "Pick a status from the list" });
// ... rows ...
sheet.Add(new Cellx(2, "Open", "D") { Style = new CellStyle { Locked = false } }); // stays editable

sheet.Options
    .AddDataBar("B2:B5")
    .AddColorScale("C2:C5")
    .AddHighlight("C2:C5", HighlightCondition.LessThan, 50, new CellStyle { FontColor = "#9C0006", Bold = true })
    .AddDropdown("D2:D5", new[] { "Open", "Done", "Late" }, "Use Open, Done or Late.")
    .AddNumberRule("E2:E5", 0, 100, wholeNumbersOnly: true)
    .Protect("password");

sheet.Options.ShowGridLines = false;
sheet.Options.Print.Landscape = true;
sheet.Options.Print.PaperSize = PaperSize.A4;
sheet.Options.Print.FitToPageWidth = true;
sheet.Options.Print.RepeatHeaderRows = 1;
sheet.Options.Print.Footer = "Page &P of &N";

workbook.SaveFile("targets", path);
```

#### Millions of rows (v4.3.0)
`ExcelStreamWriter` writes each row straight into the file. Memory stays flat, so a million rows is fine.

```C#
using (var writer = ExcelStreamWriter.CreateFile("orders", path, "Orders"))   // or new ExcelStreamWriter(stream)
{
    writer.Options.FreezeRows = 1;
    writer.Options.SetColumnWidth("D", 18);   // set widths before the first row
    writer.WriteHeader("Id", "Customer", "Amount", "Date");
    foreach (var order in orders)
    {
        writer.WriteRow(order.Id, order.Customer, order.Amount, order.Date);
    }
}
```

Text is never turned into numbers in `WriteRow`, so `"007"` stays `"007"`. `AutoFitColumns` is ignored here, because the rows are not kept in memory.

#### How values are written
| Value | Written as |
| :-- | :-- |
| `"1500"`, `"-2.5"`, `"1e3"` | Number |
| `"1,500"`, `"1,5"`, `"12abc"` | Text (numbers use the invariant format, whatever the machine's culture) |
| `null` or `""` | Empty cell (`"-"` in `SaveFileWithCleanXmlText`) |
| Cell without a column name | The column after the last used column of the same row |
| Same cell twice | The last value wins |
| `int`, `long`, `decimal`, `double`... | Number |
| A `string` passed as `object`, or a string property in `AddTable` | Text as is: `"007"` keeps its zeros |
| `bool` | TRUE / FALSE |
| `DateTime`, `DateTimeOffset` | Date shown in the user's short date format (before 1900: text) |
| `TimeSpan` | Duration such as 26:30:00 |
| `ExcelFormula` | Formula, calculated when Excel opens the file |
| `ExcelLink` | Clickable link text |

#### Screenshot
![labs](https://user-images.githubusercontent.com/602600/108699615-7f46aa80-7516-11eb-9d46-ff845187ae87.jpg)

### Support or Contact

Please visit https://github.com/doxa-labs/ExcelLabs or http://doxalabs.co.uk

### License

Excel Labs is released under the [MIT license](LICENSE).