using Doxa.Labs.Excel.Models;
using Xunit;

namespace Excel.Labs.Tests
{
    public class HelperTests
    {
        [Theory]
        [InlineData(1, "A")]
        [InlineData(7, "G")]
        [InlineData(26, "Z")]
        [InlineData(27, "AA")]
        [InlineData(52, "AZ")]
        [InlineData(702, "ZZ")]
        [InlineData(703, "AAA")]
        [InlineData(16384, "XFD")]
        public void ColumnIndexToColumnLetter_ConvertsIndex(int index, string expected)
        {
            Assert.Equal(expected, ExcelLabs.ColumnIndexToColumnLetter(index));
        }

        [Theory]
        [InlineData(null, "-")]
        [InlineData("", "-")]
        [InlineData("plain text", "plain text")]
        [InlineData("Tom &amp; Jerry", "Tom & Jerry")]
        [InlineData("bad\u0001char\u001F", "badchar")]
        [InlineData("Türkçe ğüşıöç", "Türkçe ğüşıöç")]
        [InlineData("Great 😀 done", "Great 😀 done")]
        public void CleanTextForXml_RemovesInvalidCharacters(string? input, string expected)
        {
            Assert.Equal(expected, ExcelLabs.CleanTextForXml(input!));
        }

        [Fact]
        public void CleanTextForXml_DropsLoneSurrogate()
        {
            // built at runtime: attribute data cannot carry a lone surrogate
            string input = "lone " + (char)0xD800 + " surrogate";
            Assert.Equal("lone  surrogate", ExcelLabs.CleanTextForXml(input));
        }
    }
}
