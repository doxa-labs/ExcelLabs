// import Doxa Labs Excel package
using Doxa.Labs.Excel.Models;

// See https://aka.ms/new-console-template for more information
Console.WriteLine("Hello to new .NET10 Console Template!");

// define variables
string title = "Excel Labs NuGet " + DateTime.Now.ToString("dd.MM.yyyy HH.mm.ss");
string sheetName = "Simple and Fast";

// TODO: create a folder named Files to run this demo
// TODO: or, you may change the path
// TODO: full path: C:\Users\...\ExcelLabs\Excel.Labs.NET10Demo\bin\Debug\net10.0\Files
string path = AppDomain.CurrentDomain.BaseDirectory + @"Files\";

if (!Directory.Exists(path))
{
    Directory.CreateDirectory(path);
}

// 1. create a cell list
List<Cellx> cells = [];

// 2. values as an array
List<string> languages =
[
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
];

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

// v4.0.0: numbers are culture independent, so "1,500" stays text and 1500 is a number
cells.Add(new Cellx(4, "Invariant number"));
cells.Add(new Cellx(4, "1500.75"));
cells.Add(new Cellx(4, "Text with comma"));
cells.Add(new Cellx(4, "1,500"));

// v4.0.0: get the file as bytes, for example to return it from a web API
byte[] bytes = ExcelLabs.ToBytes(sheetName, cells);
File.WriteAllBytes(Path.Combine(path, title + " (bytes).xlsx"), bytes);
Console.WriteLine("ToBytes: " + bytes.Length + " bytes");

// v4.0.0: write into any stream, for example an HTTP response body
using (var stream = File.Create(Path.Combine(path, title + " (stream).xlsx")))
{
    ExcelLabs.SaveToStream(stream, sheetName, cells);
}

// v4.0.0: convert column letters to a number like AB to 28
Console.WriteLine("AB to column index: " + ExcelLabs.ColumnLetterToColumnIndex("AB")); // 28

// v4.1.0: styles and sheet layout
var titleStyle = new CellStyle { Bold = true, FontSize = 16, FontColor = "#FFFFFF", FillColor = "#1F4E78", HorizontalAlign = HorizontalAlign.Center, VerticalAlign = VerticalAlign.Center };
var headerStyle = new CellStyle { Bold = true, FillColor = "#DDEBF7", Border = BorderLine.Thin, BorderColor = "#9BC2E6", HorizontalAlign = HorizontalAlign.Center };
var moneyStyle = new CellStyle { NumberFormat = "#,##0.00", Border = BorderLine.Thin, BorderColor = "#D9D9D9" };
var percentStyle = new CellStyle { NumberFormat = "0.0%", Border = BorderLine.Thin, BorderColor = "#D9D9D9", FontColor = "#375623" };
var textStyle = new CellStyle { Border = BorderLine.Thin, BorderColor = "#D9D9D9" };

List<Cellx> report =
[
    new Cellx(1, "Sales Report 2026") { Style = titleStyle },
    new Cellx(1, "") { Style = titleStyle },
    new Cellx(1, "") { Style = titleStyle },
    new Cellx(1, "") { Style = titleStyle },
];
foreach (string header in new[] { "Region", "Q1", "Q2", "Growth" })
{
    report.Add(new Cellx(2, header) { Style = headerStyle });
}
var rows = new (string Region, double Q1, double Q2)[] { ("Europe", 120500.5, 134200), ("Asia Pacific", 98250, 121400.75), ("Americas", 143000, 139800.25) };
for (int i = 0; i < rows.Length; i++)
{
    int r = i + 3;
    report.Add(new Cellx(r, rows[i].Region) { Style = textStyle });
    report.Add(new Cellx(r, rows[i].Q1.ToString(System.Globalization.CultureInfo.InvariantCulture)) { Style = moneyStyle });
    report.Add(new Cellx(r, rows[i].Q2.ToString(System.Globalization.CultureInfo.InvariantCulture)) { Style = moneyStyle });
    report.Add(new Cellx(r, ((rows[i].Q2 - rows[i].Q1) / rows[i].Q1).ToString(System.Globalization.CultureInfo.InvariantCulture)) { Style = percentStyle });
}

var layout = new SheetOptions { FreezeRows = 2, AutoFitColumns = true }
    .Merge("A1:D1")
    .SetRowHeight(1, 28);
ExcelLabs.SaveFile(title + " (styled)", path, "Sales", report, layout);

// v4.2.0: a workbook with several sheets, an Excel table from a list, typed values, formulas and links
var products = new List<Product>
{
    new() { Id = 1, Name = "Keyboard", Price = 1499.90m, Added = new DateTime(2026, 1, 15), InStock = true },
    new() { Id = 2, Name = "Mouse", Price = 349m, Added = new DateTime(2026, 3, 2), InStock = false },
    new() { Id = 3, Name = "Monitor 27\"", Price = 8999.99m, Added = new DateTime(2026, 6, 30), InStock = true },
};

var workbook = new ExcelWorkbook();
ExcelSheet productSheet = workbook.AddSheet("Products");
productSheet.Options.FreezeRows = 1;
productSheet.Options.AutoFitColumns = true;
productSheet.AddTable(products, "A1", new TableOptions { Name = "Products" });

ExcelSheet summary = workbook.AddSheet("Summary");
summary.Options.AutoFitColumns = true;
summary.Add(new Cellx(1, "Products"))
       .Add(new Cellx(1, new ExcelFormula("COUNTA(Products[Name])")))
       .Add(new Cellx(2, "Total price"))
       .Add(new Cellx(2, new ExcelFormula("SUM(Products[Price])")) { Style = new CellStyle { NumberFormat = "#,##0.00" } })
       .Add(new Cellx(3, "In stock"))
       .Add(new Cellx(3, new ExcelFormula("COUNTIF(Products[InStock],TRUE)")))
       .Add(new Cellx(4, "Created"))
       .Add(new Cellx(4, new DateTime(2026, 12, 7)))
       .Add(new Cellx(5, "Website"))
       .Add(new Cellx(5, new ExcelLink("https://github.com/doxa-labs/ExcelLabs", "ExcelLabs on GitHub")))
       .Add(new Cellx(6, "Back to list"))
       .Add(new Cellx(6, new ExcelLink("#Products!A1", "Products sheet")));

workbook.SaveFile(title + " (workbook)", path);

// v4.2.0: one line for a whole list
ExcelLabs.SaveList(title + " (list)", path, "Products", products);

// v4.3.0: conditional formats, dropdowns, notes, printing, protection and document properties
var advanced = new ExcelWorkbook();
advanced.Properties.Title = "Targets 2026";
advanced.Properties.Author = "Doxa Labs";
advanced.Properties.Company = "Doxa Labs Ltd";

ExcelSheet targets = advanced.AddSheet("Targets");
targets.Add(new Cellx(1, "Rep") { Style = headerStyle })
       .Add(new Cellx(1, "Sales") { Style = headerStyle })
       .Add(new Cellx(1, "Score") { Style = headerStyle })
       .Add(new Cellx(1, "Status") { Style = headerStyle, Note = "Pick a status from the list" });
var reps = new (string Name, int Sales, int Score, string Status)[]
{
    ("Ada", 182000, 92, "Done"), ("Grace", 94000, 48, "Open"), ("Linus", 131500, 71, "Open"), ("Margaret", 60250, 25, "Late"),
};
for (int i = 0; i < reps.Length; i++)
{
    int r = i + 2;
    targets.Add(new Cellx(r, reps[i].Name))
           .Add(new Cellx(r, reps[i].Sales) { Style = new CellStyle { NumberFormat = "#,##0" } })
           .Add(new Cellx(r, reps[i].Score))
           .Add(new Cellx(r, reps[i].Status) { Style = new CellStyle { Locked = false } });
}
targets.Options.AutoFitColumns = true;
targets.Options.ShowGridLines = false;
targets.Options
    .AddDataBar("B2:B5")
    .AddColorScale("C2:C5")
    .AddHighlight("C2:C5", HighlightCondition.LessThan, 50, new CellStyle { FontColor = "#9C0006", Bold = true })
    .AddDropdown("D2:D5", new[] { "Open", "Done", "Late" }, "Use Open, Done or Late.")
    .Protect("demo");
targets.Options.Print.Landscape = true;
targets.Options.Print.PaperSize = PaperSize.A4;
targets.Options.Print.RepeatHeaderRows = 1;
targets.Options.Print.Footer = "Page &P of &N";
advanced.SaveFile(title + " (advanced)", path);

// v4.3.0: stream 100,000 rows straight to disk with flat memory
var watch = System.Diagnostics.Stopwatch.StartNew();
using (var writer = ExcelStreamWriter.CreateFile(title + " (stream 100k)", path, "Orders"))
{
    writer.Options.FreezeRows = 1;
    writer.Options.SetColumnWidth("B", 16).SetColumnWidth("C", 12).SetColumnWidth("D", 18);
    writer.WriteHeader("Id", "Customer", "Amount", "Date");
    var start = new DateTime(2026, 1, 1);
    for (int i = 1; i <= 100_000; i++)
    {
        writer.WriteRow(i, "Customer " + (i % 500), Math.Round(i * 1.37, 2), start.AddMinutes(i));
    }
}
Console.WriteLine($"Streamed 100,000 rows in {watch.ElapsedMilliseconds} ms");

// clean not-allowed XML characters
string safeToWriteText = ExcelLabs.CleanTextForXml(title + " safe");
Console.WriteLine("Safe text: " + safeToWriteText);

// convert integer to Excel Column Letter like 1 to A
string excelColumnLetter1 = ExcelLabs.ColumnIndexToColumnLetter(1);
Console.WriteLine("1 to column letter: " + excelColumnLetter1); // A

// convert integer to Excel Column Letter like 1 to G
string excelColumnLetter7 = ExcelLabs.ColumnIndexToColumnLetter(7);
Console.WriteLine("7 to column letter: " + excelColumnLetter7); // G

Console.WriteLine("Done. Check the path now to see the Excel file.");
Console.ReadLine();
// a sample type for AddTable and SaveList
class Product
{
    [ExcelColumn(Order = 0)]
    public int Id { get; set; }

    [ExcelColumn(Name = "Name", Order = 1)]
    public string Name { get; set; } = "";

    [ExcelColumn(NumberFormat = "#,##0.00")]
    public decimal Price { get; set; }

    public DateTime Added { get; set; }

    public bool InStock { get; set; }
}
