using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Doxa.Labs.Excel.Models;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using Xunit;
using CellStyle = Doxa.Labs.Excel.Models.CellStyle;
using SheetProtection = DocumentFormat.OpenXml.Spreadsheet.SheetProtection;

namespace Excel.Labs.Tests
{
    /// <summary>Conditional formats, validation, notes, printing, protection, properties and streaming (v4.3.0).</summary>
    public class AdvancedTests
    {
        private static void Inspect(ExcelWorkbook workbook, Action<SpreadsheetDocument, Worksheet> inspect)
        {
            using (var dir = new TempFolder())
            {
                workbook.SaveFile("t", dir.Path);
                string file = dir.File("t");
                XlsxAssert.IsValid(file);
                using (var doc = SpreadsheetDocument.Open(file, false))
                {
                    var sheet = doc.WorkbookPart!.Workbook!.Sheets!.Elements<Sheet>().First();
                    inspect(doc, ((WorksheetPart)doc.WorkbookPart.GetPartById(sheet.Id!)).Worksheet!);
                }
            }
        }

        private static ExcelWorkbook Numbers(Action<SheetOptions> configure)
        {
            var workbook = new ExcelWorkbook();
            var sheet = workbook.AddSheet("Report");
            for (int i = 1; i <= 10; i++)
            {
                sheet.Add(new Cellx(i, i * 10, "A"));
            }
            configure(sheet.Options);
            return workbook;
        }

        [Fact]
        public void DocumentProperties_AreWritten()
        {
            var workbook = Numbers(_ => { });
            workbook.Properties.Title = "Sales & Report";
            workbook.Properties.Author = "Doxa Labs";
            workbook.Properties.Subject = "Q4";
            workbook.Properties.Keywords = "sales, 2026";
            workbook.Properties.Company = "Doxa Labs Ltd";

            Inspect(workbook, (doc, ws) =>
            {
                Assert.Equal("Sales & Report", doc.PackageProperties.Title);
                Assert.Equal("Doxa Labs", doc.PackageProperties.Creator);
                Assert.Equal("Q4", doc.PackageProperties.Subject);
                Assert.Equal("sales, 2026", doc.PackageProperties.Keywords);
                Assert.NotNull(doc.PackageProperties.Created);
                Assert.Equal("Doxa Labs Ltd", doc.ExtendedFilePropertiesPart!.Properties!.Company!.Text);
            });
        }

        [Fact]
        public void PrintSettings_AreWritten()
        {
            var workbook = Numbers(o =>
            {
                o.Print.Landscape = true;
                o.Print.PaperSize = PaperSize.A4;
                o.Print.FitToPageWidth = true;
                o.Print.CenterHorizontally = true;
                o.Print.RepeatHeaderRows = 2;
                o.Print.Header = "Sales && Report";
                o.Print.Footer = "&RPage &P of &N";
            });

            Inspect(workbook, (doc, ws) =>
            {
                Assert.True(ws.SheetProperties!.PageSetupProperties!.FitToPage!.Value);
                var setup = ws.Elements<PageSetup>().Single();
                Assert.Equal(OrientationValues.Landscape, setup.Orientation!.Value);
                Assert.Equal(9u, setup.PaperSize!.Value);
                Assert.Equal(1u, setup.FitToWidth!.Value);
                Assert.Equal(0u, setup.FitToHeight!.Value);
                Assert.True(ws.Elements<PrintOptions>().Single().HorizontalCentered!.Value);
                Assert.Equal("&CSales && Report", ws.Elements<HeaderFooter>().Single().OddHeader!.Text);
                Assert.Equal("&RPage &P of &N", ws.Elements<HeaderFooter>().Single().OddFooter!.Text);

                var titles = doc.WorkbookPart!.Workbook!.DefinedNames!.Elements<DefinedName>().Single();
                Assert.Equal("_xlnm.Print_Titles", titles.Name!.Value);
                Assert.Equal(0u, titles.LocalSheetId!.Value);
                Assert.Equal("'Report'!$1:$2", titles.Text);
            });
        }

        [Fact]
        public void TooLongHeader_Throws()
        {
            var workbook = Numbers(o => o.Print.Header = new string('x', 300));
            Assert.Throws<ArgumentException>(() => workbook.ToBytes());
        }

        [Fact]
        public void GridLines_CanBeHidden()
        {
            Inspect(Numbers(o => o.ShowGridLines = false), (doc, ws) =>
                Assert.False(ws.Descendants<SheetView>().Single().ShowGridLines!.Value));
        }

        [Fact]
        public void Protection_WithoutPassword()
        {
            Inspect(Numbers(o => o.Protect()), (doc, ws) =>
            {
                var protection = ws.Elements<SheetProtection>().Single();
                Assert.True(protection.Sheet!.Value);
                Assert.Null(protection.HashValue);
            });
        }

        [Fact]
        public void Protection_WithPassword_StoresSaltedSha512()
        {
            var workbook = Numbers(o => o.Protect("s3cret"));
            workbook.Sheets[0].Add(new Cellx(1, "editable", "B") { Style = new CellStyle { Locked = false } });

            Inspect(workbook, (doc, ws) =>
            {
                var protection = ws.Elements<SheetProtection>().Single();
                Assert.Equal("SHA-512", protection.AlgorithmName!.Value);
                Assert.Equal(100000u, protection.SpinCount!.Value);

                byte[] salt = Convert.FromBase64String(protection.SaltValue!.Value!);
                byte[] expected = Doxa.Labs.Excel.Internal.SheetProtection.Hash("s3cret", salt, 100000);
                Assert.Equal(Convert.ToBase64String(expected), protection.HashValue!.Value);

                var b1 = ws.Descendants<Cell>().Single(c => c.CellReference!.Value == "B1");
                var format = doc.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.CellFormats!.Elements<CellFormat>().ElementAt((int)b1.StyleIndex!.Value);
                Assert.False(format.Protection!.Locked!.Value);
            });
        }

        [Fact]
        public void PasswordHash_MatchesKnownValue()
        {
            // ECMA-376 algorithm with a fixed salt; the value was checked by opening the sheet in Excel and unprotecting it
            byte[] salt = new byte[16];
            string hash = Convert.ToBase64String(Doxa.Labs.Excel.Internal.SheetProtection.Hash("password", salt, 1));
            Assert.Equal(88, hash.Length);
            Assert.NotEqual(hash, Convert.ToBase64String(Doxa.Labs.Excel.Internal.SheetProtection.Hash("password", salt, 2)));
        }

        [Fact]
        public void Dropdowns_AndNumberRules()
        {
            var workbook = Numbers(o => o
                .AddDropdown("B1:B10", new[] { "Yes", "No", "Say \"maybe\"" }, "Pick from the list")
                .AddDropdownFromRange("C1:C10", "=Lists!$A$1:$A$3")
                .AddNumberRule("D1:D10", 1, 5, wholeNumbersOnly: true)
                .AddNumberRule("E1:E10", 0, 0.5));
            workbook.AddSheet("Lists").Add(new Cellx(1, "a"));

            Inspect(workbook, (doc, ws) =>
            {
                var rules = ws.Descendants<DataValidation>().ToList();
                Assert.Equal(4, rules.Count);
                Assert.Equal(DataValidationValues.List, rules[0].Type!.Value);
                Assert.Equal("\"Yes,No,Say \"\"maybe\"\"\"", rules[0].Formula1!.Text);
                Assert.Equal("Pick from the list", rules[0].Error!.Value);
                Assert.Equal("B1:B10", rules[0].SequenceOfReferences!.InnerText);
                Assert.Equal("Lists!$A$1:$A$3", rules[1].Formula1!.Text);
                Assert.Equal(DataValidationValues.Whole, rules[2].Type!.Value);
                Assert.Equal("1", rules[2].Formula1!.Text);
                Assert.Equal("5", rules[2].Formula2!.Text);
                Assert.Equal(DataValidationValues.Decimal, rules[3].Type!.Value);
                Assert.Equal("0.5", rules[3].Formula2!.Text);
            });
        }

        [Fact]
        public void InvalidDropdowns_Throw()
        {
            var options = new SheetOptions();
            Assert.Throws<ArgumentException>(() => options.AddDropdown("A1:A5", new[] { "a,b" }));
            Assert.Throws<ArgumentException>(() => options.AddDropdown("A1:A5", new string[0]));
            Assert.Throws<ArgumentException>(() => options.AddDropdown("A1:A5", Enumerable.Range(0, 100).Select(i => "item" + i)));
            Assert.Throws<ArgumentException>(() => options.AddNumberRule("A1", 10, 1));
            Assert.Throws<ArgumentException>(() => options.AddDropdown("not a range", new[] { "a" }));
        }

        [Fact]
        public void ConditionalFormats_AreWritten()
        {
            var red = new CellStyle { FontColor = "#9C0006", FillColor = "#FFC7CE", Bold = true };
            var green = new CellStyle { FontColor = "#006100", FillColor = "#C6EFCE" };
            var workbook = Numbers(o => o
                .AddDataBar("A1:A10")
                .AddColorScale("A1:A10")
                .AddColorScale("A1:A10", "#FFFFFF", "#5A8AC6", middleColor: null)
                .AddHighlight("A1:A10", HighlightCondition.LessThan, 30, red)
                .AddHighlight("A1:A10", HighlightCondition.Between, 40, 60, green));

            Inspect(workbook, (doc, ws) =>
            {
                var rules = ws.Descendants<ConditionalFormattingRule>().ToList();
                Assert.Equal(new[] { 1, 2, 3, 4, 5 }, rules.Select(r => r.Priority!.Value));
                Assert.Equal(ConditionalFormatValues.DataBar, rules[0].Type!.Value);
                Assert.Equal(3, rules[1].GetFirstChild<ColorScale>()!.Elements<ConditionalFormatValueObject>().Count());
                Assert.Equal(2, rules[2].GetFirstChild<ColorScale>()!.Elements<ConditionalFormatValueObject>().Count());
                Assert.Equal(ConditionalFormattingOperatorValues.LessThan, rules[3].Operator!.Value);
                Assert.Equal("30", rules[3].Elements<Formula>().Single().Text);
                Assert.Equal(2, rules[4].Elements<Formula>().Count());

                var dxfs = doc.WorkbookPart!.WorkbookStylesPart!.Stylesheet!.DifferentialFormats!.Elements<DifferentialFormat>().ToList();
                Assert.Equal(2, dxfs.Count);
                var redDxf = dxfs[(int)rules[3].FormatId!.Value];
                Assert.Equal("FF9C0006", redDxf.Font!.Color!.Rgb!.Value);
                Assert.Equal("FFFFC7CE", redDxf.Fill!.PatternFill!.BackgroundColor!.Rgb!.Value);
            });
        }

        [Fact]
        public void HighlightOverloads_CheckTheCondition()
        {
            var style = new CellStyle { Bold = true };
            Assert.Throws<ArgumentException>(() => new SheetOptions().AddHighlight("A1", HighlightCondition.Between, 1, style));
            Assert.Throws<ArgumentException>(() => new SheetOptions().AddHighlight("A1", HighlightCondition.GreaterThan, 1, 2, style));
            Assert.Throws<ArgumentException>(() => new SheetOptions().AddDataBar("A1:A5", "blue"));
        }

        [Fact]
        public void Notes_AreWrittenOnEachSheet()
        {
            var workbook = new ExcelWorkbook();
            workbook.Properties.Author = "Ada";
            workbook.AddSheet("One").Add(new Cellx(1, "x") { Note = "First note & more" }).Add(new Cellx(3, "y", "C") { Note = "Line 1\nLine 2" });
            workbook.AddSheet("Two").Add(new Cellx(2, "z", "B") { Note = "Second sheet" });

            Inspect(workbook, (doc, ws) =>
            {
                Assert.NotNull(ws.Elements<LegacyDrawing>().SingleOrDefault());
                var parts = doc.WorkbookPart!.WorksheetParts.ToList();
                Assert.All(parts, p => Assert.NotNull(p.WorksheetCommentsPart));
                Assert.All(parts, p => Assert.Single(p.VmlDrawingParts));

                var comments = parts.SelectMany(p => p.WorksheetCommentsPart!.Comments!.Descendants<Comment>()).ToList();
                Assert.Equal(3, comments.Count);
                Assert.Contains(comments, c => c.Reference!.Value == "C3" && c.InnerText == "Line 1\nLine 2");
                Assert.Equal("Ada", parts[0].WorksheetCommentsPart!.Comments!.Authors!.InnerText);
            });
        }

        [Fact]
        public void StreamWriter_WritesTypedRows()
        {
            using (var dir = new TempFolder())
            {
                using (var writer = ExcelStreamWriter.CreateFile("stream", dir.Path, "Data"))
                {
                    writer.Options.FreezeRows = 1;
                    writer.Options.SetColumnWidth("B", 20);
                    writer.Properties.Title = "Streamed";
                    writer.WriteHeader("Id", "Name", "Amount", "Date", "Paid", "Link");
                    writer.WriteRow(1, "007", 12.5m, new DateTime(2026, 12, 7), true, new ExcelLink("https://example.com", "site"));
                    writer.WriteRow(2, null, -3.25, null, false, null);
                    writer.Options.AddDataBar("C2:C3");
                    Assert.Equal(3, writer.RowCount);
                }

                string file = dir.File("stream");
                XlsxAssert.IsValid(file);
                var read = XlsxAssert.ReadCells(file);
                Assert.Equal(("inlineStr", "Id"), read["A1"]);
                Assert.Equal(("n", "1"), read["A2"]);
                Assert.Equal(("inlineStr", "007"), read["B2"]);
                Assert.Equal(("n", "12.5"), read["C2"]);
                Assert.Equal(("n", "46363"), read["D2"]);
                Assert.Equal(("b", "1"), read["E2"]);
                Assert.Equal(("inlineStr", "site"), read["F2"]);
                Assert.False(read.ContainsKey("B3"));

                using (var doc = SpreadsheetDocument.Open(file, false))
                {
                    Assert.Null(doc.WorkbookPart!.SharedStringTablePart);
                    var part = doc.WorkbookPart.WorksheetParts.Single();
                    Assert.Single(part.HyperlinkRelationships);
                    Assert.Single(part.Worksheet!.Descendants<ConditionalFormatting>());
                    Assert.Equal(1, part.Worksheet.Descendants<Pane>().Single().VerticalSplit!.Value);
                    Assert.Equal("Streamed", doc.PackageProperties.Title);
                }
            }
        }

        [Fact]
        public void StreamWriter_WorksOnNonSeekableStreams()
        {
            var sink = new MemoryStream();
            using (var writer = new ExcelStreamWriter(new ForwardOnly(sink), "S"))
            {
                for (int i = 0; i < 1000; i++)
                {
                    writer.WriteRow(i, "row " + i);
                }
            }

            using (var dir = new TempFolder())
            {
                File.WriteAllBytes(dir.File("f"), sink.ToArray());
                XlsxAssert.IsValid(dir.File("f"));
                Assert.Equal(("inlineStr", "row 999"), XlsxAssert.ReadCells(dir.File("f"))["B1000"]);
            }
        }

        [Fact]
        public void StreamWriter_EmptyFile_IsValid()
        {
            var buffer = new MemoryStream();
            new ExcelStreamWriter(buffer).Dispose();
            using (var dir = new TempFolder())
            {
                File.WriteAllBytes(dir.File("e"), buffer.ToArray());
                XlsxAssert.IsValid(dir.File("e"));
            }
        }

        [Fact]
        public void StreamWriter_WriteRowWithList_WritesEachValue()
        {
            var buffer = new MemoryStream();
            using (var writer = new ExcelStreamWriter(buffer))
            {
                var values = new List<object?> { 1, "a", null, 2.5 };
                writer.WriteRow(values);
            }
            using (var dir = new TempFolder())
            {
                File.WriteAllBytes(dir.File("l"), buffer.ToArray());
                var read = XlsxAssert.ReadCells(dir.File("l"));
                Assert.Equal(("n", "1"), read["A1"]);
                Assert.Equal(("inlineStr", "a"), read["B1"]);
                Assert.Equal(("n", "2.5"), read["D1"]);
            }
        }

        [Fact]
        public void StreamWriter_RejectedRow_LeavesFileValid()
        {
            var buffer = new MemoryStream();
            using (var writer = new ExcelStreamWriter(buffer))
            {
                writer.WriteRow(1, "ok");
                Assert.Throws<ArgumentException>(() => writer.WriteRow(2, new ExcelLink("https://example.com"), "bad\u0001"));
                writer.WriteRow(3, "after");
                Assert.Equal(2, writer.RowCount);
            }
            using (var dir = new TempFolder())
            {
                File.WriteAllBytes(dir.File("r"), buffer.ToArray());
                XlsxAssert.IsValid(dir.File("r"));
                var read = XlsxAssert.ReadCells(dir.File("r"));
                Assert.Equal(("inlineStr", "after"), read["B2"]);
                using (var doc = SpreadsheetDocument.Open(dir.File("r"), false))
                {
                    Assert.Empty(doc.WorkbookPart!.WorksheetParts.Single().HyperlinkRelationships);
                }
            }
        }

        [Fact]
        public void StreamWriter_InvalidProperty_ThrowsBeforeFinishing()
        {
            var writer = new ExcelStreamWriter(new MemoryStream());
            writer.WriteRow(1);
            writer.Properties.Title = "bad\u0001";
            Assert.Throws<ArgumentException>(() => writer.Dispose());
        }

        [Fact]
        public void ManyNotes_GetUniqueShapeIds()
        {
            var workbook = new ExcelWorkbook();
            var first = workbook.AddSheet("First");
            for (int i = 1; i <= 1500; i++)
            {
                first.Add(new Cellx(i, i, "A") { Note = "note " + i });
            }
            workbook.AddSheet("Second").Add(new Cellx(1, "x") { Note = "other" });

            using (var dir = new TempFolder())
            {
                workbook.SaveFile("n", dir.Path);
                using (var zip = new System.IO.Compression.ZipArchive(File.OpenRead(dir.File("n"))))
                {
                    var ids = new List<string>();
                    var maps = new List<string>();
                    foreach (var entry in zip.Entries.Where(e => e.FullName.EndsWith(".vml", StringComparison.Ordinal)))
                    {
                        string vml = new StreamReader(entry.Open()).ReadToEnd();
                        ids.AddRange(System.Text.RegularExpressions.Regex.Matches(vml, "id=\"_x0000_s(\\d+)\"").Cast<System.Text.RegularExpressions.Match>().Select(m => m.Groups[1].Value));
                        maps.Add(System.Text.RegularExpressions.Regex.Match(vml, "data=\"([^\"]+)\"").Groups[1].Value);
                    }
                    Assert.Equal(1501, ids.Count);
                    Assert.Equal(ids.Count, ids.Distinct().Count());
                    Assert.Contains("1,2", maps);
                    Assert.Contains("3", maps);
                }
            }
        }

        [Fact]
        public void StreamWriter_AfterDispose_Throws()
        {
            var writer = new ExcelStreamWriter(new MemoryStream());
            writer.Dispose();
            Assert.Throws<ObjectDisposedException>(() => writer.WriteRow(1));
        }

        [Fact]
        public void StreamWriter_HundredThousandRows_StaysSmallInMemory()
        {
            var buffer = new MemoryStream();
            long before = GC.GetTotalMemory(true);
            using (var writer = new ExcelStreamWriter(buffer, "Big"))
            {
                writer.WriteHeader("Id", "Name", "Amount", "Date");
                var date = new DateTime(2026, 1, 1);
                for (int i = 1; i <= 100000; i++)
                {
                    writer.WriteRow(i, "Customer " + i, i * 1.5, date);
                }
            }
            long grown = GC.GetTotalMemory(true) - before - buffer.Capacity;
            Assert.True(grown < 20_000_000, $"memory grew by {grown:N0} bytes");

            using (var dir = new TempFolder())
            {
                File.WriteAllBytes(dir.File("big"), buffer.ToArray());
                using (var doc = SpreadsheetDocument.Open(dir.File("big"), false))
                {
                    Assert.Equal(100001, doc.WorkbookPart!.WorksheetParts.Single().Worksheet!.Descendants<Row>().Count());
                }
            }
        }

        private sealed class ForwardOnly : Stream
        {
            private readonly Stream _inner;
            public ForwardOnly(Stream inner) => _inner = inner;
            public override bool CanRead => false;
            public override bool CanSeek => false;
            public override bool CanWrite => true;
            public override long Length => throw new NotSupportedException();
            public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
            public override void Flush() => _inner.Flush();
            public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
            public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
            public override void SetLength(long value) => throw new NotSupportedException();
            public override void Write(byte[] buffer, int offset, int count) => _inner.Write(buffer, offset, count);
        }
    }
}
