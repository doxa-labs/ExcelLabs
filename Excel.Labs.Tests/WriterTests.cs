using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using Doxa.Labs.Excel.Models;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using Xunit;

namespace Excel.Labs.Tests
{
    /// <summary>Behavior of the dependency-free writer introduced in v4.0.0.</summary>
    public class WriterTests
    {
        private static Dictionary<string, (string Type, string Text)> SaveAndRead(List<Cellx> cells, string sheetName = "Sheet")
        {
            using (var dir = new TempFolder())
            {
                ExcelLabs.SaveFile("t", dir.Path, sheetName, cells);
                XlsxAssert.IsValid(dir.File("t"));
                return XlsxAssert.ReadCells(dir.File("t"));
            }
        }

        [Fact]
        public void ReadmeExample_OrderedColumns_GetRealReferences()
        {
            var cells = new List<Cellx>();
            foreach (string lang in new[] { "Java", "C#", "Javascript", "Swift", "Php", "Python", "Go", "Swift", "", "", "", "Objective-C", "C++", "F#", "2024 June" })
            {
                cells.Add(new Cellx(1, lang));
            }
            cells.Add(new Cellx(2, "Fortran", "A"));
            cells.Add(new Cellx(2, "Cobol", "D"));
            cells.Add(new Cellx(2, "Pascal", "I"));
            cells.Add(new Cellx(3, "Visual Studio"));
            cells.Add(new Cellx(3, "Webstorm"));
            cells.Add(new Cellx(3, "Xcode"));
            cells.Add(new Cellx(3, "Notepad"));

            var read = SaveAndRead(cells);

            Assert.Equal("Java", read["A1"].Text);
            Assert.Equal("Objective-C", read["L1"].Text);
            Assert.Equal("2024 June", read["O1"].Text);
            Assert.Equal("Cobol", read["D2"].Text);
            Assert.Equal("Pascal", read["I2"].Text);
            Assert.Equal("Notepad", read["D3"].Text);
            Assert.DoesNotContain("-1", read.Keys);
        }

        [Fact]
        public void OrderedCell_GoesAfterLastUsedColumnOfRow()
        {
            var read = SaveAndRead(new List<Cellx>
            {
                new Cellx(1, "d", "D"),
                new Cellx(1, "e"),
                new Cellx(1, "a", "a"),
                new Cellx(1, "b", null!),
                new Cellx(1, "c", ""),
                new Cellx(1, "h", " H "),
            });

            Assert.Equal("h", read["H1"].Text);

            Assert.Equal("d", read["D1"].Text);
            Assert.Equal("e", read["E1"].Text);
            Assert.Equal("a", read["A1"].Text);
            Assert.Equal("b", read["F1"].Text);
            Assert.Equal("c", read["G1"].Text);
        }

        [Fact]
        public void CellsInAnyOrder_AreSortedIntoRows()
        {
            var read = SaveAndRead(new List<Cellx>
            {
                new Cellx(3, "r3", "A"),
                new Cellx(1, "r1b", "B"),
                new Cellx(2, "r2", "A"),
                new Cellx(1, "r1a", "A"),
                new Cellx(1, "r1c"),
            });

            Assert.Equal("r1a", read["A1"].Text);
            Assert.Equal("r1b", read["B1"].Text);
            Assert.Equal("r1c", read["C1"].Text);
            Assert.Equal("r2", read["A2"].Text);
            Assert.Equal("r3", read["A3"].Text);
        }

        [Fact]
        public void SameCellTwice_LastValueWins()
        {
            var read = SaveAndRead(new List<Cellx> { new Cellx(1, "first", "A"), new Cellx(1, "second", "A") });
            Assert.Equal("second", read["A1"].Text);
            Assert.Single(read);
        }

        [Theory]
        [InlineData("2000", "n", "2000")]
        [InlineData("1.5", "n", "1.5")]
        [InlineData("-2.5e3", "n", "-2500")]
        [InlineData(" 42 ", "n", "42")]
        [InlineData("007", "n", "7")]
        [InlineData("1,500", "s", "1,500")]
        [InlineData("1,5", "s", "1,5")]
        [InlineData("NaN", "s", "NaN")]
        [InlineData("Infinity", "s", "Infinity")]
        [InlineData("1e400", "s", "1e400")]
        [InlineData("12abc", "s", "12abc")]
        [InlineData("", "n", "")] // empty value → empty cell without a value
        public void NumberDetection_IsCultureIndependent(string value, string type, string expected)
        {
            foreach (string culture in new[] { "en-US", "tr-TR", "de-DE" })
            {
                CultureInfo previous = CultureInfo.CurrentCulture;
                CultureInfo.CurrentCulture = new CultureInfo(culture);
                try
                {
                    var read = SaveAndRead(new List<Cellx> { new Cellx(1, value, "A") });
                    Assert.Equal(type, read["A1"].Type);
                    Assert.Equal(expected, read["A1"].Text);
                }
                finally
                {
                    CultureInfo.CurrentCulture = previous;
                }
            }
        }

        [Theory]
        [InlineData("<b>Tom & \"Jerry\"</b>")]
        [InlineData("  leading and trailing  ")]
        [InlineData("line1\nline2\ttab")]
        [InlineData("windows\r\nline break")]
        [InlineData("Türkçe ğüşıöç İ — 😀 日本語")]
        public void Text_RoundTripsExactly(string value)
        {
            var read = SaveAndRead(new List<Cellx> { new Cellx(1, value, "A") });
            Assert.Equal(value, read["A1"].Text);
            Assert.Equal("s", read["A1"].Type);
        }

        [Fact]
        public void LiteralOoxmlEscape_IsProtected()
        {
            byte[] bytes = ExcelLabs.ToBytes("S", new[] { new Cellx(1, "code _x0041_ here", "A") });
            using (var zip = new ZipArchive(new MemoryStream(bytes)))
            using (var reader = new StreamReader(zip.GetEntry("xl/sharedStrings.xml")!.Open()))
            {
                Assert.Contains("code _x005F_x0041_ here", reader.ReadToEnd());
            }
        }

        [Fact]
        public void NullValue_WritesEmptyText()
        {
            var read = SaveAndRead(new List<Cellx> { new Cellx(1, null!, "A"), new Cellx(1, "next") });
            Assert.Equal("", read["A1"].Text);
            Assert.Equal("next", read["B1"].Text);
        }

        [Fact]
        public void EmptyList_WritesValidEmptySheet()
        {
            Assert.Empty(SaveAndRead(new List<Cellx>()));
        }

        [Fact]
        public void InvalidXmlCharacter_ThrowsInSaveFile_AndIsRemovedInCleanVersion()
        {
            using (var dir = new TempFolder())
            {
                var cells = new List<Cellx> { new Cellx(1, "bad\u0001", "A") };
                var ex = Assert.Throws<ArgumentException>(() => ExcelLabs.SaveFile("t", dir.Path, "S", cells));
                Assert.Contains("A1", ex.Message);
                Assert.False(File.Exists(dir.File("t")));

                ExcelLabs.SaveFileWithCleanXmlText("t", dir.Path, "S", cells);
                XlsxAssert.IsValid(dir.File("t"));
            }
        }

        [Fact]
        public void CleanVersion_ResolvesTypeFromCleanedValue()
        {
            using (var dir = new TempFolder())
            {
                ExcelLabs.SaveFileWithCleanXmlText("t", dir.Path, "S", new List<Cellx> { new Cellx(1, "&#49;2", "A"), new Cellx(1, "") });
                var read = XlsxAssert.ReadCells(dir.File("t"));
                Assert.Equal(("n", "12"), read["A1"]);
                Assert.Equal(("s", "-"), read["B1"]);
            }
        }

        [Theory]
        [InlineData("A1")]
        [InlineData("1")]
        [InlineData("XFE")]
        [InlineData("AAAA")]
        [InlineData("Ç")]
        public void InvalidColumnName_Throws(string column)
        {
            using (var dir = new TempFolder())
            {
                Assert.Throws<ArgumentException>(() => ExcelLabs.SaveFile("t", dir.Path, "S", new List<Cellx> { new Cellx(1, "x", column) }));
            }
        }

        [Fact]
        public void RowLimits_AreEnforced()
        {
            using (var dir = new TempFolder())
            {
                Assert.Throws<ZeroIndexException>(() => ExcelLabs.SaveFile("t", dir.Path, "S", new List<Cellx> { new Cellx(-3, "x", "A") }));
                Assert.Throws<ArgumentOutOfRangeException>(() => ExcelLabs.SaveFile("t", dir.Path, "S", new List<Cellx> { new Cellx(1048577, "x", "A") }));
            }

            var read = SaveAndRead(new List<Cellx> { new Cellx(1048576, "last row", "XFD") });
            Assert.Equal("last row", read["XFD1048576"].Text);
        }

        [Fact]
        public void TooLongText_Throws()
        {
            Assert.Throws<ArgumentException>(() => ExcelLabs.ToBytes("S", new[] { new Cellx(1, new string('x', 32768), "A") }));
            ExcelLabs.ToBytes("S", new[] { new Cellx(1, new string('x', 32767), "A") });
        }

        [Theory]
        [InlineData("../evil")]
        [InlineData("..\\evil")]
        [InlineData("sub/file")]
        [InlineData("..")]
        [InlineData("")]
        [InlineData("CON")]
        [InlineData("nul")]
        public void UnsafeTitle_Throws_AndWritesNothing(string title)
        {
            using (var dir = new TempFolder())
            {
                Assert.Throws<ArgumentException>(() => ExcelLabs.SaveFile(title, dir.Path, "S", new List<Cellx> { new Cellx(1, "x", "A") }));
                string parent = Path.GetDirectoryName(dir.Path)!;
                Assert.False(File.Exists(Path.Combine(parent, "evil.xlsx")));
                Assert.Empty(Directory.GetFileSystemEntries(dir.Path));
            }
        }

        [Theory]
        [InlineData("Sales: 2026/Q1 [draft]", "Sales_ 2026_Q1 _draft_")]
        [InlineData("'quoted'", "quoted")]
        [InlineData("", "Sheet1")]
        [InlineData("history", "history_")]
        [InlineData("A name that is much longer than thirty one characters", "A name that is much longer than")]
        public void SheetName_IsMadeValid(string input, string expected)
        {
            using (var dir = new TempFolder())
            {
                ExcelLabs.SaveFile("t", dir.Path, input, new List<Cellx> { new Cellx(1, "x", "A") });
                XlsxAssert.IsValid(dir.File("t"));
                using (var doc = SpreadsheetDocument.Open(dir.File("t"), false))
                {
                    Assert.Equal(expected, doc.WorkbookPart!.Workbook!.Sheets!.Elements<Sheet>().Single().Name!.Value);
                }
            }
        }

        [Fact]
        public void ToBytes_And_SaveToStream_WriteTheSameValidWorkbook()
        {
            var cells = new[] { new Cellx(1, "Name"), new Cellx(1, "Score"), new Cellx(2, "Ada"), new Cellx(2, "99") };

            byte[] bytes = ExcelLabs.ToBytes("Scores", cells);
            using (var dir = new TempFolder())
            {
                string file = dir.File("bytes");
                File.WriteAllBytes(file, bytes);
                XlsxAssert.IsValid(file);
                Assert.Equal(("n", "99"), XlsxAssert.ReadCells(file)["B2"]);
            }

            // A non-seekable stream, like an HTTP response body
            var sink = new MemoryStream();
            ExcelLabs.SaveToStream(new ForwardOnlyStream(sink), "Scores", cells);
            Assert.True(sink.Length > 0);
            using (var dir = new TempFolder())
            {
                string file = dir.File("stream");
                File.WriteAllBytes(file, sink.ToArray());
                XlsxAssert.IsValid(file);
                Assert.Equal("Ada", XlsxAssert.ReadCells(file)["A2"].Text);
            }
        }

        [Fact]
        public void SaveToStream_LeavesStreamOpen()
        {
            var stream = new MemoryStream();
            ExcelLabs.SaveToStream(stream, "S", new[] { new Cellx(1, "x") });
            Assert.True(stream.CanWrite);
        }

        [Fact]
        public void ColumnLetterToColumnIndex_RoundTripsAllColumns()
        {
            for (int i = 1; i <= 16384; i++)
            {
                Assert.Equal(i, ExcelLabs.ColumnLetterToColumnIndex(ExcelLabs.ColumnIndexToColumnLetter(i)));
            }
            Assert.Equal(28, ExcelLabs.ColumnLetterToColumnIndex("ab"));
            Assert.Equal(0, ExcelLabs.ColumnLetterToColumnIndex("XFE"));
            Assert.Equal(0, ExcelLabs.ColumnLetterToColumnIndex(""));
            Assert.Equal(0, ExcelLabs.ColumnLetterToColumnIndex("A1"));
            Assert.Equal("", ExcelLabs.ColumnIndexToColumnLetter(0));
        }

        [Fact]
        public void Library_HasNoPackageDependencies()
        {
            var references = typeof(ExcelLabs).Assembly.GetReferencedAssemblies().Select(a => a.Name).ToList();
            Assert.Equal(new[] { "netstandard" }, references);
        }

        private sealed class ForwardOnlyStream : Stream
        {
            private readonly Stream _inner;
            public ForwardOnlyStream(Stream inner) => _inner = inner;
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
