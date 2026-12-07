using System;
using System.Globalization;

namespace Doxa.Labs.Excel.Models
{
    /// <summary>
    /// One cell: its row, its column and its value.
    /// </summary>
    public class Cellx
    {
        private string _value;
        private object? _typedValue;

        /// <summary>
        /// Row Number
        /// </summary>
        public int RowIndex { get; set; }
        /// <summary>
        /// Column name like A, B, C, AA, AB
        /// </summary>
        public string ColumnName { get; set; }
        /// <summary>
        /// The value as text. Numbers in the invariant format (1500, -2.5) are written as numbers, the rest as text.
        /// Setting it replaces a typed value given to the constructor.
        /// </summary>
        public string Value
        {
            get => _value;
            set
            {
                _value = value;
                _typedValue = null;
            }
        }
        /// <summary>
        /// How the cell looks: font, colors, border, alignment and number format. Null keeps Excel's default look.
        /// One <see cref="CellStyle"/> object can be shared by many cells.
        /// </summary>
        public CellStyle? Style { get; set; }
        /// <summary>
        /// A note shown when the mouse is over the cell (a red triangle marks it). Null means no note.
        /// </summary>
        public string? Note { get; set; }

        /// <summary>The value given to the typed constructor, or null for text cells.</summary>
        internal object? TypedValue => _typedValue;

        /// <summary>
        /// Creates a cell.
        /// </summary>
        /// <param name="rowIndex">Row number, starting from 1.</param>
        /// <param name="value">The value. Numbers in the invariant format (1500, -2.5) are written as numbers, the rest as text.</param>
        /// <param name="columnName">Column letters such as "A" or "AB". Leave it out to put the cell after the last used column of the same row.</param>
        public Cellx(int rowIndex, string value, string columnName = "-1")
        {
            RowIndex = rowIndex;
            _value = value;
            ColumnName = columnName;
        }

        /// <summary>
        /// Creates a cell with a typed value: a number (int, long, double, decimal...), bool, DateTime,
        /// DateTimeOffset, TimeSpan, <see cref="ExcelFormula"/> or <see cref="ExcelLink"/>. Other values, strings included,
        /// are written as text without number detection, so "007" keeps its zeros.
        /// Dates get a date format unless the style sets one.
        /// </summary>
        /// <param name="rowIndex">Row number, starting from 1.</param>
        /// <param name="value">The value.</param>
        /// <param name="columnName">Column letters such as "A" or "AB". Leave it out to put the cell after the last used column of the same row.</param>
        public Cellx(int rowIndex, object? value, string columnName = "-1")
        {
            RowIndex = rowIndex;
            ColumnName = columnName;
            // A string here is explicit text: "007" stays "007". The string constructor detects numbers instead.
            _typedValue = value;
            _value = ToText(value);
        }

        /// <summary>True when the column name means "next column": the default "-1", null or empty.</summary>
        internal static bool IsOrdered(string? columnName)
        {
            return string.IsNullOrWhiteSpace(columnName) || columnName == "-1";
        }

        private static string ToText(object? value)
        {
            switch (value)
            {
                case null: return "";
                case DateTime date: return date.ToString("yyyy-MM-ddTHH:mm:ss", CultureInfo.InvariantCulture);
                case DateTimeOffset date: return date.ToString("yyyy-MM-ddTHH:mm:sszzz", CultureInfo.InvariantCulture);
                case bool flag: return flag ? "TRUE" : "FALSE";
                case IFormattable formattable: return formattable.ToString(null, CultureInfo.InvariantCulture);
                default: return value.ToString() ?? "";
            }
        }
    }

    /// <summary>
    /// A formula such as "SUM(B2:B10)". Excel calculates it when the file opens.
    /// Use English function names and commas between arguments, as in the file format.
    /// </summary>
    public sealed class ExcelFormula
    {
        /// <summary>Creates a formula. A leading "=" is optional.</summary>
        /// <param name="expression">The formula, for example "SUM(B2:B10)" or "=A1*2".</param>
        public ExcelFormula(string expression)
        {
            if (string.IsNullOrWhiteSpace(expression))
            {
                throw new ArgumentException("A formula cannot be empty.", nameof(expression));
            }
            string trimmed = expression.Trim();
            Expression = trimmed.StartsWith("=", StringComparison.Ordinal) ? trimmed.Substring(1) : trimmed;
        }

        /// <summary>The formula without the leading "=".</summary>
        public string Expression { get; }

        /// <inheritdoc/>
        public override string ToString() => "=" + Expression;
    }

    /// <summary>
    /// A clickable link: a web address, an e-mail ("mailto:...") or a place in the workbook ("#'Sheet 2'!A1").
    /// </summary>
    public sealed class ExcelLink
    {
        /// <summary>Creates a link.</summary>
        /// <param name="target">"https://...", "mailto:..." or "#Sheet!A1" for a place in this workbook.</param>
        /// <param name="text">The text shown in the cell. Null shows the target.</param>
        public ExcelLink(string target, string? text = null)
        {
            if (string.IsNullOrWhiteSpace(target))
            {
                throw new ArgumentException("A link target cannot be empty.", nameof(target));
            }
            Target = target.Trim();
            Text = string.IsNullOrEmpty(text) ? Target.TrimStart('#') : text!;
        }

        /// <summary>Where the link goes.</summary>
        public string Target { get; }

        /// <summary>The text shown in the cell.</summary>
        public string Text { get; }

        /// <summary>True for a place inside the workbook ("#Sheet!A1").</summary>
        public bool IsInternal => Target.StartsWith("#", StringComparison.Ordinal);

        /// <inheritdoc/>
        public override string ToString() => Text;
    }
}
