using System;
using System.Collections.Generic;
using System.Linq;
using Doxa.Labs.Excel.Models;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using Xunit;
using CellStyle = Doxa.Labs.Excel.Models.CellStyle;

namespace Excel.Labs.Tests
{
    /// <summary>Cell styles and sheet layout (v4.1.0).</summary>
    public class FormattingTests
    {
        private static readonly CellStyle Header = new CellStyle
        {
            Bold = true,
            FontSize = 14,
            FontColor = "#FFFFFF",
            FillColor = "1F4E78",
            Border = BorderLine.Thin,
            BorderColor = "#BFBFBF",
            HorizontalAlign = HorizontalAlign.Center,
            VerticalAlign = VerticalAlign.Center,
            WrapText = true,
        };

        /// <summary>Saves, validates, and hands the open document to the assertions.</summary>
        private static void SaveAndInspect(List<Cellx> cells, SheetOptions? options, Action<WorkbookPart, Worksheet> inspect)
        {
            using (var dir = new TempFolder())
            {
                ExcelLabs.SaveFile("t", dir.Path, "Report", cells, options);
                string file = dir.File("t");
                XlsxAssert.IsValid(file);
                using (var doc = SpreadsheetDocument.Open(file, false))
                {
                    var wb = doc.WorkbookPart!;
                    var sheet = wb.Workbook!.Sheets!.Elements<Sheet>().First();
                    inspect(wb, ((WorksheetPart)wb.GetPartById(sheet.Id!)).Worksheet!);
                }
            }
        }

        private static Cell CellAt(Worksheet ws, string reference) =>
            ws.Descendants<Cell>().Single(c => c.CellReference!.Value == reference);

        private static CellFormat FormatOf(WorkbookPart wb, Cell cell) =>
            wb.WorkbookStylesPart!.Stylesheet!.CellFormats!.Elements<CellFormat>().ElementAt((int)(cell.StyleIndex?.Value ?? 0));

        [Fact]
        public void HeaderStyle_IsWrittenCompletely()
        {
            var cells = new List<Cellx> { new Cellx(1, "Name") { Style = Header }, new Cellx(2, "Ada") };

            SaveAndInspect(cells, null, (wb, ws) =>
            {
                var styles = wb.WorkbookStylesPart!.Stylesheet!;
                var format = FormatOf(wb, CellAt(ws, "A1"));

                var font = styles.Fonts!.Elements<Font>().ElementAt((int)format.FontId!.Value);
                Assert.NotNull(font.Bold);
                Assert.Equal(14, font.FontSize!.Val!.Value);
                Assert.Equal("FFFFFFFF", font.Color!.Rgb!.Value);

                var fill = styles.Fills!.Elements<Fill>().ElementAt((int)format.FillId!.Value);
                Assert.Equal("FF1F4E78", fill.PatternFill!.ForegroundColor!.Rgb!.Value);

                var border = styles.Borders!.Elements<Border>().ElementAt((int)format.BorderId!.Value);
                Assert.Equal(BorderStyleValues.Thin, border.LeftBorder!.Style!.Value);
                Assert.Equal("FFBFBFBF", border.BottomBorder!.Color!.Rgb!.Value);

                Assert.Equal(HorizontalAlignmentValues.Center, format.Alignment!.Horizontal!.Value);
                Assert.Equal(VerticalAlignmentValues.Center, format.Alignment.Vertical!.Value);
                Assert.True(format.Alignment.WrapText!.Value);

                // unstyled cell keeps the default format
                Assert.Null(CellAt(ws, "A2").StyleIndex);
            });
        }

        [Fact]
        public void EqualStyles_AreStoredOnce()
        {
            var cells = new List<Cellx>
            {
                new Cellx(1, "a") { Style = Header },
                new Cellx(1, "b") { Style = Header },
                new Cellx(1, "c") { Style = new CellStyle { Bold = true, FontSize = 14, FontColor = "FFFFFF", FillColor = "#1f4e78", Border = BorderLine.Thin, BorderColor = "BFBFBF", HorizontalAlign = HorizontalAlign.Center, VerticalAlign = VerticalAlign.Center, WrapText = true } },
                new Cellx(1, "d") { Style = new CellStyle() },
            };

            SaveAndInspect(cells, null, (wb, ws) =>
            {
                var a = CellAt(ws, "A1").StyleIndex!.Value;
                Assert.Equal(a, CellAt(ws, "B1").StyleIndex!.Value);
                Assert.Equal(a, CellAt(ws, "C1").StyleIndex!.Value);
                Assert.Null(CellAt(ws, "D1").StyleIndex);
                Assert.Equal(2, wb.WorkbookStylesPart!.Stylesheet!.CellFormats!.Count());
            });
        }

        [Fact]
        public void NumberFormats_GetCustomIds()
        {
            var money = new CellStyle { NumberFormat = "#,##0.00 \"₺\"" };
            var percent = new CellStyle { NumberFormat = "0.0%" };
            var cells = new List<Cellx>
            {
                new Cellx(1, "1234.5") { Style = money },
                new Cellx(1, "0.256") { Style = percent },
                new Cellx(1, "99") { Style = money },
            };

            SaveAndInspect(cells, null, (wb, ws) =>
            {
                var formats = wb.WorkbookStylesPart!.Stylesheet!.NumberingFormats!.Elements<NumberingFormat>().ToList();
                Assert.Equal(2, formats.Count);
                Assert.Equal(164u, formats[0].NumberFormatId!.Value);
                Assert.Equal("#,##0.00 \"₺\"", formats[0].FormatCode!.Value);
                Assert.Equal(164u, FormatOf(wb, CellAt(ws, "A1")).NumberFormatId!.Value);
                Assert.Equal(165u, FormatOf(wb, CellAt(ws, "B1")).NumberFormatId!.Value);
                Assert.Equal(CellAt(ws, "A1").StyleIndex!.Value, CellAt(ws, "C1").StyleIndex!.Value);
            });
        }

        [Fact]
        public void AllBorderAndAlignmentValues_AreValid()
        {
            var cells = new List<Cellx>();
            int row = 1;
            foreach (BorderLine line in Enum.GetValues(typeof(BorderLine)))
            {
                foreach (HorizontalAlign h in Enum.GetValues(typeof(HorizontalAlign)))
                {
                    foreach (VerticalAlign v in Enum.GetValues(typeof(VerticalAlign)))
                    {
                        cells.Add(new Cellx(row++, "x", "A")
                        {
                            Style = new CellStyle { Border = line, HorizontalAlign = h, VerticalAlign = v, Italic = true, Underline = true, Strikethrough = true, FontName = "Arial" },
                        });
                    }
                }
            }

            SaveAndInspect(cells, null, (wb, ws) => Assert.Equal(cells.Count, ws.Descendants<Cell>().Count()));
        }

        [Theory]
        [InlineData("red")]
        [InlineData("#FFF")]
        [InlineData("#GG0000")]
        [InlineData("")]
        public void InvalidColor_Throws(string color)
        {
            var cells = new[] { new Cellx(1, "x") { Style = new CellStyle { FillColor = color } } };
            var ex = Assert.Throws<ArgumentException>(() => ExcelLabs.ToBytes("S", cells));
            Assert.Contains("FillColor", ex.Message);
        }

        [Fact]
        public void InvalidFontSize_Throws()
        {
            var cells = new[] { new Cellx(1, "x") { Style = new CellStyle { FontSize = 0 } } };
            Assert.Throws<ArgumentOutOfRangeException>(() => ExcelLabs.ToBytes("S", cells));
        }

        [Fact]
        public void MergedTitle_FrozenHeader_WidthsAndHeights()
        {
            var title = new CellStyle { Bold = true, FontSize = 16, HorizontalAlign = HorizontalAlign.Center, FillColor = "#DDEBF7" };
            var cells = new List<Cellx>
            {
                new Cellx(1, "Sales Report 2026") { Style = title },
                new Cellx(1, "") { Style = title }, // styled empty cells keep the fill across the merge
                new Cellx(1, "") { Style = title },
                new Cellx(2, "Region"), new Cellx(2, "Q1"), new Cellx(2, "Q2"),
                new Cellx(3, "Europe"), new Cellx(3, "1200"), new Cellx(3, "1350"),
            };
            var options = new SheetOptions { FreezeRows = 2, FreezeColumns = 1 }
                .Merge("A1:C1")
                .SetColumnWidth("A", 24)
                .SetColumnWidth(3, 12.5)
                .SetRowHeight(1, 30)
                .SetRowHeight(10, 5);

            SaveAndInspect(cells, options, (wb, ws) =>
            {
                Assert.Equal("A1:C1", ws.Descendants<MergeCell>().Single().Reference!.Value);

                var pane = ws.Descendants<Pane>().Single();
                Assert.Equal(1, pane.HorizontalSplit!.Value);
                Assert.Equal(2, pane.VerticalSplit!.Value);
                Assert.Equal("B3", pane.TopLeftCell!.Value);
                Assert.Equal(PaneStateValues.Frozen, pane.State!.Value);
                Assert.Equal(PaneValues.BottomRight, pane.ActivePane!.Value);

                var columns = ws.Descendants<Column>().ToList();
                Assert.Equal(24, columns.Single(c => c.Min!.Value == 1).Width!.Value);
                Assert.Equal(12.5, columns.Single(c => c.Min!.Value == 3).Width!.Value);

                var rows = ws.Descendants<Row>().ToDictionary(r => r.RowIndex!.Value);
                Assert.Equal(30, rows[1].Height!.Value);
                Assert.Equal(5, rows[10].Height!.Value);
                Assert.Empty(rows[10].Elements<Cell>());

                // the empty title cells are styled but hold no value
                var b1 = CellAt(ws, "B1");
                Assert.Null(b1.CellValue);
                Assert.Equal(CellAt(ws, "A1").StyleIndex!.Value, b1.StyleIndex!.Value);
            });
        }

        [Theory]
        [InlineData(1, 0, "bottomLeft", "A2")]
        [InlineData(0, 2, "topRight", "C1")]
        public void FreezeOnlyRowsOrColumns(int rows, int columns, string pane, string topLeft)
        {
            SaveAndInspect(new List<Cellx> { new Cellx(1, "x") }, new SheetOptions { FreezeRows = rows, FreezeColumns = columns }, (wb, ws) =>
            {
                var p = ws.Descendants<Pane>().Single();
                Assert.Equal(pane, p.ActivePane!.InnerText);
                Assert.Equal(topLeft, p.TopLeftCell!.Value);
            });
        }

        [Fact]
        public void AutoFit_WidensLongColumns_AndKeepsManualWidths()
        {
            var cells = new List<Cellx>
            {
                new Cellx(1, "Id"), new Cellx(1, "A rather long product description"), new Cellx(1, "Manual"),
                new Cellx(2, "1"), new Cellx(2, "Short"), new Cellx(2, "This text is long too"),
                new Cellx(3, "Merged title that is very very long", "A"),
            };
            var options = new SheetOptions { AutoFitColumns = true }.SetColumnWidth("C", 9).Merge("A3:C3");

            SaveAndInspect(cells, options, (wb, ws) =>
            {
                var widths = ws.Descendants<Column>().ToDictionary(c => c.Min!.Value, c => c.Width!.Value);
                Assert.Equal(8.43, widths[1]); // "Id" and "1" are short, the merged title is ignored
                Assert.True(widths[2] > 30);
                Assert.Equal(9, widths[3]);
            });
        }

        [Fact]
        public void BoldAndLargerFont_AutoFitWider()
        {
            var big = new CellStyle { Bold = true, FontSize = 20 };
            var cells = new List<Cellx> { new Cellx(1, "Same length text", "A"), new Cellx(1, "Same length text", "B") { Style = big } };

            SaveAndInspect(cells, new SheetOptions { AutoFitColumns = true }, (wb, ws) =>
            {
                var widths = ws.Descendants<Column>().ToDictionary(c => c.Min!.Value, c => c.Width!.Value);
                Assert.True(widths[2] > widths[1] * 1.8);
            });
        }

        [Fact]
        public void AutoFit_IgnoresWrappedText()
        {
            var wrap = new CellStyle { WrapText = true };
            var cells = new List<Cellx> { new Cellx(1, new string('x', 400)) { Style = wrap }, new Cellx(2, "Short", "A") };

            SaveAndInspect(cells, new SheetOptions { AutoFitColumns = true }, (wb, ws) =>
                Assert.Equal(8.43, ws.Descendants<Column>().Single(c => c.Min!.Value == 1).Width!.Value));
        }

        [Fact]
        public void TooManyDistinctStyles_ThrowsClearError()
        {
            var cells = Enumerable.Range(0, 64001)
                .Select(i => new Cellx(i + 1, "x", "A") { Style = new CellStyle { FillColor = (i * 7).ToString("X6") } });
            var ex = Assert.Throws<InvalidOperationException>(() => ExcelLabs.ToBytes("S", cells));
            Assert.Contains("64000", ex.Message);
        }

        [Theory]
        [InlineData("A1:C3", "B2:D4")]
        [InlineData("A1:C1", "C1:C5")]
        public void OverlappingMerges_Throw(string first, string second)
        {
            var options = new SheetOptions().Merge(first);
            Assert.Throws<ArgumentException>(() => options.Merge(second));
        }

        [Theory]
        [InlineData("A1")]
        [InlineData("A1:B")]
        [InlineData("A1:B2:C3")]
        [InlineData("")]
        public void InvalidMergeRange_Throws(string range)
        {
            Assert.Throws<ArgumentException>(() => new SheetOptions().Merge(range));
        }

        [Fact]
        public void ReversedMergeRange_IsNormalized()
        {
            SaveAndInspect(new List<Cellx> { new Cellx(1, "x") }, new SheetOptions().Merge("C2:A1"), (wb, ws) =>
                Assert.Equal("A1:C2", ws.Descendants<MergeCell>().Single().Reference!.Value));
        }

        [Fact]
        public void OptionLimits_Throw()
        {
            Assert.Throws<ArgumentOutOfRangeException>(() => new SheetOptions().SetColumnWidth("A", 256));
            Assert.Throws<ArgumentOutOfRangeException>(() => new SheetOptions().SetColumnWidth(0, 10));
            Assert.Throws<ArgumentException>(() => new SheetOptions().SetColumnWidth("1A", 10));
            Assert.Throws<ArgumentOutOfRangeException>(() => new SheetOptions().SetRowHeight(1, 410));
            Assert.Throws<ArgumentOutOfRangeException>(() => new SheetOptions { FreezeRows = -1 });
        }

        [Fact]
        public void ToBytes_AcceptsOptions()
        {
            byte[] bytes = ExcelLabs.ToBytes("S", new[] { new Cellx(1, "x") }, options: new SheetOptions { FreezeRows = 1 });
            using (var dir = new TempFolder())
            {
                System.IO.File.WriteAllBytes(dir.File("b"), bytes);
                XlsxAssert.IsValid(dir.File("b"));
            }
        }
    }
}
