namespace Doxa.Labs.Excel.Models
{
    /// <summary>
    /// OpenXml Cell Wrapper
    /// </summary>
    public class Cellx
    {
        /// <summary>
        /// Row Number
        /// </summary>
        public int RowIndex { get; set; }
        /// <summary>
        /// Column name like A, B, C, AA, AB
        /// </summary>
        public string ColumnName { get; set; }
        /// <summary>
        /// Your data as String or Number
        /// </summary>
        public string Value { get; set; }
        /// <summary>
        /// How the cell looks: font, colors, border, alignment and number format. Null keeps Excel's default look.
        /// One <see cref="CellStyle"/> object can be shared by many cells.
        /// </summary>
        public CellStyle? Style { get; set; }

        /// <summary>
        /// Creates a cell.
        /// </summary>
        /// <param name="rowIndex">Row number, starting from 1.</param>
        /// <param name="value">The value. Numbers in the invariant format (1500, -2.5) are written as numbers, the rest as text.</param>
        /// <param name="columnName">Column letters such as "A" or "AB". Leave it out to put the cell after the last used column of the same row.</param>
        public Cellx(int rowIndex, string value, string columnName = "-1")
        {
            RowIndex = rowIndex;
            Value = value;
            ColumnName = columnName;
        }

        /// <summary>True when the column name means "next column": the default "-1", null or empty.</summary>
        internal static bool IsOrdered(string? columnName)
        {
            return string.IsNullOrWhiteSpace(columnName) || columnName == "-1";
        }
    }
}