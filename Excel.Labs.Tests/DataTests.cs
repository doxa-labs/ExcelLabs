using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.Linq;
using Doxa.Labs.Excel.Models;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using Xunit;
using CellStyle = Doxa.Labs.Excel.Models.CellStyle;

namespace Excel.Labs.Tests
{
    /// <summary>Workbooks, typed values, formulas, links and tables (v4.2.0).</summary>
    public class DataTests
    {
        private sealed class Product
        {
            [ExcelColumn(Name = "Product name", Order = 1)]
            public string Name { get; set; } = "";

            [ExcelColumn(Order = 0)]
            public int Id { get; set; }

            [ExcelColumn(NumberFormat = "#,##0.00")]
            public decimal Price { get; set; }

            public DateTime Added { get; set; }

            public bool InStock { get; set; }

            public double? Rating { get; set; }

            [ExcelColumn(Ignore = true)]
            public string Secret { get; set; } = "hidden";

            public string this[int index] => "indexers are skipped";
        }

        private static readonly List<Product> Products = new List<Product>
        {
            new Product { Id = 1, Name = "Keyboard", Price = 1499.90m, Added = new DateTime(2026, 1, 15), InStock = true, Rating = 4.5 },
            new Product { Id = 2, Name = "Mouse", Price = 349m, Added = new DateTime(2026, 3, 2, 14, 30, 0), InStock = false, Rating = null },
        };

        private static void Inspect(ExcelWorkbook workbook, Action<SpreadsheetDocument, string> inspect)
        {
            using (var dir = new TempFolder())
            {
                workbook.SaveFile("t", dir.Path);
                string file = dir.File("t");
                XlsxAssert.IsValid(file);
                using (var doc = SpreadsheetDocument.Open(file, false))
                {
                    inspect(doc, file);
                }
            }
        }

        private static WorksheetPart SheetPart(SpreadsheetDocument doc, int index)
        {
            var wb = doc.WorkbookPart!;
            var sheet = wb.Workbook!.Sheets!.Elements<Sheet>().ElementAt(index);
            return (WorksheetPart)wb.GetPartById(sheet.Id!);
        }

        private static uint FormatIdOf(SpreadsheetDocument doc, Cell cell) =>
            doc.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.CellFormats!.Elements<CellFormat>()
                .ElementAt((int)(cell.StyleIndex?.Value ?? 0)).NumberFormatId!.Value;

        [Fact]
        public void Workbook_WritesSheetsInOrder()
        {
            var workbook = new ExcelWorkbook();
            workbook.AddSheet("First").Add(new Cellx(1, "one"));
            workbook.AddSheet("Second: data").Add(new Cellx(1, "two"));

            Assert.Equal("Second_ data", workbook.Sheets[1].Name);
            Inspect(workbook, (doc, file) =>
            {
                var names = doc.WorkbookPart!.Workbook!.Sheets!.Elements<Sheet>().Select(s => s.Name!.Value).ToList();
                Assert.Equal(new[] { "First", "Second_ data" }, names);
                Assert.Equal("two", XlsxAssert.ReadCells(file, 1)["A1"].Text);
            });
        }

        [Fact]
        public void Workbook_DuplicateSheetName_Throws()
        {
            var workbook = new ExcelWorkbook();
            workbook.AddSheet("Data");
            Assert.Throws<ArgumentException>(() => workbook.AddSheet("DATA"));
            Assert.Equal("Data_", workbook.AddSheet("Data[").Name); // sanitized, so it is a different name
        }

        [Fact]
        public void EmptyWorkbook_GetsOneSheet()
        {
            Inspect(new ExcelWorkbook(), (doc, file) =>
                Assert.Equal("Sheet1", doc.WorkbookPart!.Workbook!.Sheets!.Elements<Sheet>().Single().Name!.Value));
        }

        [Fact]
        public void TypedValues_KeepTheirType()
        {
            var sheet = new ExcelWorkbook();
            var ws = sheet.AddSheet("Types");
            ws.Add(new Cellx(1, 42, "A"))
              .Add(new Cellx(1, 9007199254740993L, "B"))
              .Add(new Cellx(1, 1499.90m, "C"))
              .Add(new Cellx(1, 2.5, "D"))
              .Add(new Cellx(1, 0.1f, "E"))
              .Add(new Cellx(1, true, "F"))
              .Add(new Cellx(1, new DateTime(2026, 12, 7), "G"))
              .Add(new Cellx(1, new DateTime(2026, 12, 7, 18, 30, 0), "H"))
              .Add(new Cellx(1, new TimeSpan(26, 30, 0), "I"))
              .Add(new Cellx(1, Guid.Empty, "J"))
              .Add(new Cellx(1, DayOfWeek.Monday, "K"))
              .Add(new Cellx(1, double.NaN, "L"))
              .Add(new Cellx(1, (object?)null, "M"))
              .Add(new Cellx(1, new DateTimeOffset(2026, 12, 7, 0, 0, 0, TimeSpan.FromHours(3)), "N"));

            Inspect(sheet, (doc, file) =>
            {
                var read = XlsxAssert.ReadCells(file);
                Assert.Equal(("n", "42"), read["A1"]);
                Assert.Equal(("n", "9007199254740993"), read["B1"]);
                Assert.Equal(("n", "1499.90"), read["C1"]);
                Assert.Equal(("n", "2.5"), read["D1"]);
                Assert.Equal(("n", "0.1"), read["E1"]);
                Assert.Equal(("b", "1"), read["F1"]);
                Assert.Equal(("n", "46363"), read["G1"]);
                Assert.Equal("n", read["H1"].Type);
                Assert.Equal(46363.770833333336, double.Parse(read["H1"].Text, CultureInfo.InvariantCulture), 9);
                Assert.Equal(1.1041666666666667, double.Parse(read["I1"].Text, CultureInfo.InvariantCulture), 9);
                Assert.Equal(("s", "00000000-0000-0000-0000-000000000000"), read["J1"]);
                Assert.Equal(("s", "Monday"), read["K1"]);
                Assert.Equal(("s", "NaN"), read["L1"]);
                Assert.Equal("", read["M1"].Text);
                Assert.Equal(("n", "46363"), read["N1"]);

                var cells = SheetPart(doc, 0).Worksheet!.Descendants<Cell>().ToDictionary(c => c.CellReference!.Value!);
                Assert.Equal(14u, FormatIdOf(doc, cells["G1"])); // short date
                Assert.Equal(22u, FormatIdOf(doc, cells["H1"])); // date and time
                Assert.True(FormatIdOf(doc, cells["I1"]) >= 164); // [h]:mm:ss
            });
        }

        [Fact]
        public void Dates_FollowExcelCalendar()
        {
            var workbook = new ExcelWorkbook();
            workbook.AddSheet("D")
                .Add(new Cellx(1, new DateTime(1900, 1, 1), "A"))
                .Add(new Cellx(1, new DateTime(1900, 2, 28), "B"))
                .Add(new Cellx(1, new DateTime(1900, 3, 1), "C"))
                .Add(new Cellx(1, new DateTime(1850, 5, 6), "D"))
                .Add(new Cellx(1, new DateTime(2026, 12, 7)) { Style = new CellStyle { NumberFormat = "dd mmmm yyyy" } });

            Inspect(workbook, (doc, file) =>
            {
                var read = XlsxAssert.ReadCells(file);
                Assert.Equal("1", read["A1"].Text);
                Assert.Equal("59", read["B1"].Text);
                Assert.Equal("61", read["C1"].Text);
                Assert.Equal(("s", "1850-05-06 00:00:00"), read["D1"]);
                var e1 = SheetPart(doc, 0).Worksheet!.Descendants<Cell>().Single(c => c.CellReference!.Value == "E1");
                Assert.True(FormatIdOf(doc, e1) >= 164); // the user's format wins over the default date format
            });
        }

        [Fact]
        public void SettingValue_ReplacesTypedValue()
        {
            var cell = new Cellx(1, 42, "A");
            Assert.Equal("42", cell.Value);
            cell.Value = "text now";
            byte[] bytes = ExcelLabs.ToBytes("S", new[] { cell });
            using (var dir = new TempFolder())
            {
                System.IO.File.WriteAllBytes(dir.File("v"), bytes);
                Assert.Equal(("s", "text now"), XlsxAssert.ReadCells(dir.File("v"))["A1"]);
            }
        }

        [Fact]
        public void Formulas_AreWritten_AndCalculatedOnOpen()
        {
            var workbook = new ExcelWorkbook();
            workbook.AddSheet("F")
                .Add(new Cellx(1, 10, "A")).Add(new Cellx(2, 32, "A"))
                .Add(new Cellx(3, new ExcelFormula("=SUM(A1:A2)"), "A"))
                .Add(new Cellx(4, new ExcelFormula("IF(A3>40,\"big\",\"small\")"), "A"));

            Inspect(workbook, (doc, file) =>
            {
                var read = XlsxAssert.ReadCells(file);
                Assert.Equal("=SUM(A1:A2)", read["A3"].Text);
                Assert.Equal("=IF(A3>40,\"big\",\"small\")", read["A4"].Text);
                Assert.True(doc.WorkbookPart!.Workbook!.CalculationProperties!.FullCalculationOnLoad!.Value);
            });
        }

        [Fact]
        public void NoFormulas_NoCalcProperties()
        {
            var workbook = new ExcelWorkbook();
            workbook.AddSheet("S").Add(new Cellx(1, 1));
            Inspect(workbook, (doc, file) => Assert.Null(doc.WorkbookPart!.Workbook!.CalculationProperties));
        }

        [Fact]
        public void Links_ExternalAndInternal()
        {
            var workbook = new ExcelWorkbook();
            workbook.AddSheet("Links")
                .Add(new Cellx(1, new ExcelLink("https://doxalabs.co.uk/excel?a=1&b=2", "Doxa Labs"), "A"))
                .Add(new Cellx(2, new ExcelLink("mailto:info@example.com"), "A"))
                .Add(new Cellx(3, new ExcelLink("#'Second sheet'!B2", "Go to B2"), "A"));
            workbook.AddSheet("Second sheet").Add(new Cellx(2, "target", "B"));

            Inspect(workbook, (doc, file) =>
            {
                var part = SheetPart(doc, 0);
                var links = part.Worksheet!.Descendants<Hyperlink>().ToList();
                Assert.Equal(3, links.Count);

                var external = part.HyperlinkRelationships.ToList();
                Assert.Equal(2, external.Count);
                Assert.Equal("https://doxalabs.co.uk/excel?a=1&b=2", external.Single(r => r.Id == links[0].Id!.Value).Uri.AbsoluteUri);
                Assert.Equal("'Second sheet'!B2", links[2].Location!.Value);

                var read = XlsxAssert.ReadCells(file);
                Assert.Equal("Doxa Labs", read["A1"].Text);
                Assert.Equal("mailto:info@example.com", read["A2"].Text);
                Assert.Equal("Go to B2", read["A3"].Text);

                // links look like links unless a style is set
                var a1 = part.Worksheet.Descendants<Cell>().First();
                var format = doc.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.CellFormats!.Elements<CellFormat>().ElementAt((int)a1.StyleIndex!.Value);
                var font = doc.WorkbookPart.WorkbookStylesPart.Stylesheet.Fonts!.Elements<Font>().ElementAt((int)format.FontId!.Value);
                Assert.NotNull(font.Underline);
            });
        }

        [Theory]
        [InlineData("www.example.com")]
        [InlineData("relative/path")]
        public void RelativeLink_Throws(string target)
        {
            Assert.Throws<ArgumentException>(() => ExcelLabs.ToBytes("S", new[] { new Cellx(1, new ExcelLink(target)) }));
        }

        [Fact]
        public void AddTable_FromList_WritesExcelTable()
        {
            var workbook = new ExcelWorkbook();
            workbook.AddSheet("Products").AddTable(Products, "B2", new TableOptions { Name = "Products", Style = "TableStyleLight9" });

            Inspect(workbook, (doc, file) =>
            {
                var read = XlsxAssert.ReadCells(file);
                Assert.Equal("Id", read["B2"].Text);
                Assert.Equal("Product name", read["C2"].Text);
                Assert.Equal("Price", read["D2"].Text);
                Assert.Equal("Added", read["E2"].Text);
                Assert.Equal("InStock", read["F2"].Text);
                Assert.Equal("Rating", read["G2"].Text);
                Assert.DoesNotContain(read, c => c.Value.Text == "Secret" || c.Value.Text == "hidden");

                Assert.Equal(("n", "1"), read["B3"]);
                Assert.Equal(("s", "Keyboard"), read["C3"]);
                Assert.Equal(("n", "1499.90"), read["D3"]);
                Assert.Equal(("b", "0"), read["F4"]);
                Assert.False(read.ContainsKey("G4")); // null rating → no cell

                var table = SheetPart(doc, 0).TableDefinitionParts.Single().Table!;
                Assert.Equal("Products", table.Name!.Value);
                Assert.Equal("B2:G4", table.Reference!.Value);
                Assert.Equal("B2:G4", table.AutoFilter!.Reference!.Value);
                Assert.Equal(6, table.TableColumns!.Elements<TableColumn>().Count());
                Assert.Equal("TableStyleLight9", table.TableStyleInfo!.Name!.Value);
            });
        }

        [Fact]
        public void Tables_GetUniqueNamesAcrossSheets()
        {
            var workbook = new ExcelWorkbook();
            workbook.AddSheet("A").AddTable(Products).AddTable(new[] { 1, 2, 3 }, "J1");
            workbook.AddSheet("B").AddTable(Products);

            Inspect(workbook, (doc, file) =>
            {
                var names = Enumerable.Range(0, 2).SelectMany(i => SheetPart(doc, i).TableDefinitionParts)
                    .Select(t => t.Table!.Name!.Value).OrderBy(n => n).ToList();
                Assert.Equal(new[] { "Table1", "Table2", "Table3" }, names);
                Assert.Equal("Value", XlsxAssert.ReadCells(file)["J1"].Text);
            });
        }

        [Fact]
        public void DuplicateTableName_Throws()
        {
            var workbook = new ExcelWorkbook();
            workbook.AddSheet("A").AddTable(Products, "A1", new TableOptions { Name = "Sales" });
            workbook.AddSheet("B").AddTable(Products, "A1", new TableOptions { Name = "sales" });
            Assert.Throws<ArgumentException>(() => workbook.ToBytes());
        }

        [Theory]
        [InlineData("My Table")]
        [InlineData("1Table")]
        [InlineData("A1")]
        [InlineData("R1C1")]
        [InlineData("C")]
        public void InvalidTableName_Throws(string name)
        {
            var sheet = new ExcelWorkbook().AddSheet("S");
            Assert.Throws<ArgumentException>(() => sheet.AddTable(Products, "A1", new TableOptions { Name = name }));
        }

        [Fact]
        public void InvalidTableStyle_Throws()
        {
            var sheet = new ExcelWorkbook().AddSheet("S");
            Assert.Throws<ArgumentException>(() => sheet.AddTable(Products, "A1", new TableOptions { Style = "TableStyleMedium29" }));
        }

        [Fact]
        public void EmptyList_StillMakesAValidTable()
        {
            var workbook = new ExcelWorkbook();
            workbook.AddSheet("S").AddTable(new List<Product>());
            Inspect(workbook, (doc, file) =>
                Assert.Equal("A1:F2", SheetPart(doc, 0).TableDefinitionParts.Single().Table!.Reference!.Value));
        }

        [Fact]
        public void PlainTable_HasBoldHeaderAndNoTablePart()
        {
            var workbook = new ExcelWorkbook();
            workbook.AddSheet("S").AddTable(Products, "A1", new TableOptions { AsExcelTable = false });
            Inspect(workbook, (doc, file) =>
            {
                var part = SheetPart(doc, 0);
                Assert.Empty(part.TableDefinitionParts);
                var a1 = part.Worksheet!.Descendants<Cell>().First();
                var format = doc.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.CellFormats!.Elements<CellFormat>().ElementAt((int)a1.StyleIndex!.Value);
                Assert.NotNull(doc.WorkbookPart.WorkbookStylesPart.Stylesheet.Fonts!.Elements<Font>().ElementAt((int)format.FontId!.Value).Bold);
            });
        }

        [Fact]
        public void OverlappingTables_Throw()
        {
            var sheet = new ExcelWorkbook().AddSheet("S").AddTable(Products, "A1");
            Assert.Throws<ArgumentException>(() => sheet.AddTable(Products, "C2"));
        }

        [Fact]
        public void TableOverMergedCells_Throws()
        {
            var workbook = new ExcelWorkbook();
            var sheet = workbook.AddSheet("S").AddTable(Products, "A1");
            sheet.Options.Merge("A5:B5");
            sheet.Options.Merge("B2:C2");
            Assert.Throws<ArgumentException>(() => workbook.ToBytes());
        }

        [Fact]
        public void DataTable_IsWritten()
        {
            var data = new DataTable();
            data.Columns.Add("City", typeof(string));
            data.Columns.Add("Population", typeof(int));
            data.Columns.Add("city", typeof(string)); // duplicate header, case-insensitive
            data.Columns.Add("", typeof(double)); // DataTable names it Column1
            data.Rows.Add("İstanbul", 15655924, "x", 1.5);
            data.Rows.Add("Ankara", DBNull.Value, null, DBNull.Value);

            var workbook = new ExcelWorkbook();
            workbook.AddSheet("Cities").AddTable(data);

            Inspect(workbook, (doc, file) =>
            {
                var read = XlsxAssert.ReadCells(file);
                Assert.Equal(new[] { "City", "Population", "city2", "Column1" }, new[] { read["A1"].Text, read["B1"].Text, read["C1"].Text, read["D1"].Text });
                Assert.Equal(("n", "15655924"), read["B2"]);
                Assert.Equal(("n", "1.5"), read["D2"]);
                Assert.False(read.ContainsKey("B3"));
                Assert.Equal("A1:D3", SheetPart(doc, 0).TableDefinitionParts.Single().Table!.Reference!.Value);
            });
        }

        private sealed class Customer
        {
            public string Zip { get; set; } = "";
            public string Code { get; set; } = "";
        }

        [Fact]
        public void StringProperties_StayText()
        {
            var workbook = new ExcelWorkbook();
            workbook.AddSheet("S").AddTable(new[] { new Customer { Zip = "01234", Code = "1e3" } });
            Inspect(workbook, (doc, file) =>
            {
                var read = XlsxAssert.ReadCells(file);
                Assert.Equal(("s", "01234"), read["A2"]);
                Assert.Equal(("s", "1e3"), read["B2"]);
            });

            // the typed constructor keeps strings as text, the string constructor still detects numbers
            Assert.Equal("007", new Cellx(1, (object)"007").Value);
            byte[] bytes = ExcelLabs.ToBytes("S", new[] { new Cellx(1, (object)"007", "A"), new Cellx(1, "007", "B") });
            using (var dir = new TempFolder())
            {
                System.IO.File.WriteAllBytes(dir.File("x"), bytes);
                var read = XlsxAssert.ReadCells(dir.File("x"));
                Assert.Equal(("s", "007"), read["A1"]);
                Assert.Equal(("n", "7"), read["B1"]);
            }
        }

        [Fact]
        public void TableHeaderWithOoxmlEscape_MatchesTableColumn()
        {
            var data = new DataTable();
            data.Columns.Add("code_x0041_", typeof(string));
            data.Rows.Add("v");
            var workbook = new ExcelWorkbook();
            workbook.AddSheet("S").AddTable(data);
            Inspect(workbook, (doc, file) =>
            {
                var column = SheetPart(doc, 0).TableDefinitionParts.Single().Table!.TableColumns!.Elements<TableColumn>().Single();
                Assert.Equal("code_x005F_x0041_", column.Name!.Value);
            });
        }

        [Fact]
        public void NegativeDuration_IsText()
        {
            byte[] bytes = ExcelLabs.ToBytes("S", new[] { new Cellx(1, TimeSpan.FromMinutes(-90), "A"), new Cellx(1, new TimeSpan(-2, -3, -4, -5), "B") });
            using (var dir = new TempFolder())
            {
                System.IO.File.WriteAllBytes(dir.File("t"), bytes);
                var read = XlsxAssert.ReadCells(dir.File("t"));
                Assert.Equal(("s", "-01:30:00"), read["A1"]);
                Assert.Equal(("s", "-51:04:05"), read["B1"]);
            }
        }

        [Theory]
        [InlineData("/docs/readme")]
        [InlineData("C:\\reports\\a.xlsx")]
        public void PathLikeLink_Throws_OnEveryPlatform(string target)
        {
            Assert.Throws<ArgumentException>(() => ExcelLabs.ToBytes("S", new[] { new Cellx(1, new ExcelLink(target)) }));
        }

        [Fact]
        public void ExplicitFileLink_IsAllowed()
        {
            ExcelLabs.ToBytes("S", new[] { new Cellx(1, new ExcelLink("file:///C:/reports/a.xlsx", "Report")) });
        }

        [Fact]
        public void InternalLinkToMissingSheet_Throws()
        {
            var workbook = new ExcelWorkbook();
            workbook.AddSheet("Data").Add(new Cellx(1, new ExcelLink("#'Totals 2026'!A1")));
            var ex = Assert.Throws<ArgumentException>(() => workbook.ToBytes());
            Assert.Contains("Totals 2026", ex.Message);

            workbook.AddSheet("Totals 2026");
            workbook.ToBytes();

            // targets without a sheet (table or range names) are not checked
            ExcelLabs.ToBytes("S", new[] { new Cellx(1, new ExcelLink("#Products")) });
        }

        [Fact]
        public void SaveList_OneLiner()
        {
            using (var dir = new TempFolder())
            {
                ExcelLabs.SaveList("products", dir.Path, "Products", Products);
                string file = dir.File("products");
                XlsxAssert.IsValid(file);
                using (var doc = SpreadsheetDocument.Open(file, false))
                {
                    var ws = SheetPart(doc, 0).Worksheet!;
                    Assert.Equal(1, ws.Descendants<Pane>().Single().VerticalSplit!.Value);
                    Assert.NotEmpty(ws.Descendants<Column>());
                }
            }

            byte[] bytes = ExcelLabs.ListToBytes("Products", Products, new TableOptions { AsExcelTable = false });
            Assert.True(bytes.Length > 0);
        }
    }
}
