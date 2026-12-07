using Doxa.Labs.Excel.Internal;
using Xunit;

namespace Excel.Labs.Tests
{
    public class DisplayLengthTests
    {
        [Theory]
        [InlineData("0.11373", "0.0%", 5)]          // 11.4%
        [InlineData("-0.022", "0.0%", 5)]           // -2.2%
        [InlineData("120500.5", "#,##0.00", 10)]    // 120,500.50
        [InlineData("1500", "#,##0 \"₺\"", 7)]       // 1,500 ₺
        [InlineData("1500", "[$€-x-euro2] #,##0", 7)] // € 1,500
        [InlineData("46000", "dd.mm.yyyy", 10)]     // 07.12.2025
        [InlineData("46000", "[Red]0", 5)]          // 46000
        [InlineData("1234", null, 4)]
        [InlineData("0.123456789012345", null, 11)] // General shows at most 11 characters
        [InlineData("1E+300", "#,##0", 16)]
        [InlineData("12345", "0.00E+00", 8)]         // 1.23E+04
        [InlineData("-12345", "0.0E+0", 7)]          // -1.2E+04
        public void OfNumber_EstimatesFormattedLength(string value, string? format, int expected)
        {
            Assert.Equal(expected, DisplayLength.OfNumber(value, format));
        }

        [Theory]
        [InlineData("one line", 8)]
        [InlineData("short\nmuch longer line", 16)]
        [InlineData("windows\r\nbreak", 7)]
        [InlineData("", 0)]
        public void OfText_UsesLongestLine(string text, int expected)
        {
            Assert.Equal(expected, DisplayLength.OfText(text));
        }
    }
}
