using System;
using System.Globalization;
using System.Text.RegularExpressions;

namespace Doxa.Labs.Excel.Internal
{
    /// <summary>Converts between column numbers, column letters and A1-style references.</summary>
    internal static class CellReference
    {
        /// <summary>1 → A, 27 → AA, 16384 → XFD.</summary>
        public static string ColumnLetters(int column)
        {
            var letters = new char[7]; // enough for int.MaxValue
            int pos = letters.Length;
            while (column > 0)
            {
                int mod = (column - 1) % 26;
                letters[--pos] = (char)('A' + mod);
                column = (column - mod) / 26;
            }
            return new string(letters, pos, letters.Length - pos);
        }

        /// <summary>A → 1, aa → 27. Returns 0 when the text is not a valid column name.</summary>
        public static int ColumnIndex(string? letters)
        {
            if (string.IsNullOrEmpty(letters) || letters!.Length > 3)
            {
                return 0;
            }

            int index = 0;
            foreach (char raw in letters)
            {
                char c = char.ToUpperInvariant(raw);
                if (c < 'A' || c > 'Z')
                {
                    return 0;
                }
                index = index * 26 + (c - 'A' + 1);
            }
            return index <= ExcelLimits.MaxColumns ? index : 0;
        }

        /// <summary>(2, 5) → B5.</summary>
        public static string Create(int column, int row)
        {
            return ColumnLetters(column) + row.ToString(CultureInfo.InvariantCulture);
        }

        private static readonly Regex A1 = new Regex("^([A-Za-z]{1,3})([1-9][0-9]{0,6})$", RegexOptions.CultureInvariant);

        /// <summary>Parses "B5" into (column 2, row 5). Throws on invalid input.</summary>
        public static (int Column, int Row) Parse(string reference)
        {
            Match m = A1.Match(reference ?? "");
            int column = m.Success ? ColumnIndex(m.Groups[1].Value) : 0;
            int row = m.Success ? int.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture) : 0;
            if (column == 0 || row > ExcelLimits.MaxRows)
            {
                throw new ArgumentException($"'{reference}' is not a valid cell reference. Use the A1 style, for example \"B5\".");
            }
            return (column, row);
        }
    }
}
