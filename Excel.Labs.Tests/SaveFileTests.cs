using System.Collections.Generic;
using System.IO;
using Doxa.Labs.Excel.Models;
using Xunit;

namespace Excel.Labs.Tests
{
    public class SaveFileTests
    {
        [Fact]
        public void SaveFile_NullList_Throws()
        {
            using (var dir = new TempFolder())
            {
                Assert.Throws<NullCellListException>(() => ExcelLabs.SaveFile("t", dir.Path, "Sheet", null!));
                Assert.Throws<NullCellListException>(() => ExcelLabs.SaveFileWithCleanXmlText("t", dir.Path, "Sheet", null!));
            }
        }

        [Fact]
        public void SaveFile_ZeroRowIndex_Throws()
        {
            using (var dir = new TempFolder())
            {
                var cells = new List<Cellx> { new Cellx(0, "x", "A") };
                Assert.Throws<ZeroIndexException>(() => ExcelLabs.SaveFile("t", dir.Path, "Sheet", cells));
                Assert.Throws<ZeroIndexException>(() => ExcelLabs.SaveFileWithCleanXmlText("t", dir.Path, "Sheet", cells));
            }
        }

        [Fact]
        public void SaveFile_ExplicitColumns_WritesValidFileWithValues()
        {
            using (var dir = new TempFolder())
            {
                var cells = new List<Cellx>
                {
                    new Cellx(1, "Language", "A"),
                    new Cellx(1, "Year", "B"),
                    new Cellx(2, "C#", "A"),
                    new Cellx(2, "2000", "B"),
                    new Cellx(3, "Fortran", "D"),
                };

                ExcelLabs.SaveFile("explicit", dir.Path, "Languages", cells);

                string file = dir.File("explicit");
                Assert.True(File.Exists(file));
                XlsxAssert.IsValid(file);

                var read = XlsxAssert.ReadCells(file);
                Assert.Equal("Language", read["A1"].Text);
                Assert.Equal("C#", read["A2"].Text);
                Assert.Equal("2000", read["B2"].Text);
                Assert.Equal("n", read["B2"].Type);
                Assert.Equal("Fortran", read["D3"].Text);
            }
        }

        [Fact]
        public void SaveFileWithCleanXmlText_RemovesInvalidCharacters()
        {
            using (var dir = new TempFolder())
            {
                var cells = new List<Cellx> { new Cellx(1, "a\u0001b", "A") };

                ExcelLabs.SaveFileWithCleanXmlText("clean", dir.Path, "Sheet", cells);

                string file = dir.File("clean");
                XlsxAssert.IsValid(file);
                Assert.Equal("ab", XlsxAssert.ReadCells(file)["A1"].Text);
            }
        }
    }
}
