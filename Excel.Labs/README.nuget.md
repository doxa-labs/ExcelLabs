# Excel.Labs

**Create Excel files from C#. No dependencies, one small DLL, every .NET.**

| At a glance | |
| :-- | :-- |
| **164 tests** | on .NET 10, .NET 8 and .NET Framework 4.7.2 |
| **Millions of rows** | streaming writer, flat memory |
| **~100 KB** | one DLL, no OpenXml |
| **.NET Framework 4.6.2 to .NET 11** | one .NET Standard 2.0 build |

- **Zero dependencies** since v4.0.0. No DocumentFormat.OpenXml, no System.IO.Packaging.
- **Runs everywhere .NET Standard 2.0 runs:** .NET Framework 4.6.2+, .NET Core 2.0+, .NET 5 to .NET 11, Mono, Xamarin and Unity.
- **Styles and layout:** fonts, colors, borders, number formats, merged titles, frozen panes, auto-fit columns.
- **Data:** several sheets, Excel tables from `List<T>` or `DataTable`, typed values, formulas, links.
- **Rules and output:** conditional formats, dropdowns, notes, printing, sheet protection, and a streaming writer for millions of rows.

![Styled report](https://raw.githubusercontent.com/doxa-labs/ExcelLabs/master/docs/images/styled-report.png)

## Install

```
dotnet add package Excel.Labs
```

## What's new in 4.x

**4.3.1** adds a package icon and a new logo. The code is the same as in 4.3.0.

4.3.0 was the first 4.x package on nuget.org. It brought all of these steps at once:

- **4.3.0:** `ExcelStreamWriter` for millions of rows, conditional formats, dropdowns and number rules, cell notes, sheet protection, print settings, document properties.
- **4.2.0:** `ExcelWorkbook` with several sheets, Excel tables from `List<T>` and `DataTable`, typed values, formulas and links.
- **4.1.0:** cell styles and sheet layout: fonts, colors, borders, number formats, merged cells, frozen panes, auto-fit.
- **4.0.0:** no package dependencies. Valid cell references, culture-independent numbers, cells in any order, `SaveToStream` and `ToBytes`.

### Upgrading from 3.x
Existing code keeps working: `SaveFile`, `SaveFileWithCleanXmlText`, `CleanTextForXml` and `ColumnIndexToColumnLetter` have the same signatures. Check these points:

- DocumentFormat.OpenXml is no longer pulled in. If your app uses OpenXml directly, add that package yourself.
- `title` must be a plain file name: path separators and `..` throw an `ArgumentException`.
- `"1,500"` is now text. Before 4.0 it was marked as a number and Excel asked to repair the file.
- Values with characters XML does not allow throw in `SaveFile`. `SaveFileWithCleanXmlText` removes them.
- Empty values (`""` or `null`) are written as empty cells.
- Sheet names Excel does not accept are made valid: `: \ / ? * [ ]` become `_` and the name is cut to 31 characters.

## Quick start

```csharp
using Doxa.Labs.Excel.Models;

string path = AppDomain.CurrentDomain.BaseDirectory;

var cells = new List<Cellx>
{
    new Cellx(1, "Region"), new Cellx(1, "Q1"),        // no column name: next free column
    new Cellx(2, "Europe"), new Cellx(2, "120500.5"),  // invariant numbers become numbers
    new Cellx(3, "Asia"),   new Cellx(3, "98200"),
    new Cellx(4, "Total", "A"),
    new Cellx(4, new ExcelFormula("SUM(B2:B3)"), "B"), // calculated when Excel opens the file
};

ExcelLabs.SaveFile("report", path, "Sales", cells);   // writes report.xlsx
byte[] bytes = ExcelLabs.ToBytes("Sales", cells);      // or keep it in memory
```

A whole list as an Excel table, in one line:

```csharp
ExcelLabs.SaveList("products", path, "Products", products);
```

Several sheets, styles, tables, rules and printing:

```csharp
var workbook = new ExcelWorkbook();
workbook.AddSheet("Products").AddTable(products);

ExcelSheet summary = workbook.AddSheet("Summary");
summary.Add(new Cellx(1, "Created") { Style = new CellStyle { Bold = true } });
summary.Add(new Cellx(1, DateTime.Today));
summary.Options.AutoFitColumns = true;

workbook.SaveFile("report", path);
```

Millions of rows with flat memory:

```csharp
using (var writer = ExcelStreamWriter.CreateFile("orders", path, "Orders"))
{
    writer.WriteHeader("Id", "Customer", "Amount");
    foreach (var order in orders)
        writer.WriteRow(order.Id, order.Customer, order.Amount);
}
```

## How values are written

- A `string` in invariant number form (`"1500"`, `"-2.5"`, `"1e3"`) becomes a number. `"1,500"` stays text. The machine's culture never changes the result.
- A `string` passed as `object`, or a string property in `AddTable`, stays text as is: `"007"` keeps its zeros.
- `int`, `decimal`, `bool`, `DateTime`, `TimeSpan` keep their type. Dates use the user's short date format.
- Text never becomes a formula. Only `ExcelFormula` writes a formula.

## Documentation and support

- Full guide, examples and release notes: <https://github.com/doxa-labs/ExcelLabs>
- Report a bug: <https://github.com/doxa-labs/ExcelLabs/issues>
- Report a security problem privately: <https://github.com/doxa-labs/ExcelLabs/security/advisories/new>

The package ships with SourceLink and a symbol package, so you can step into the library source while debugging.

Released under the MIT license.
