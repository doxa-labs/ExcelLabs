using System;
using System.Collections.Generic;
using Doxa.Labs.Excel.Internal;

namespace Doxa.Labs.Excel.Models
{
    /// <summary>
    /// Sheet layout and rules: column widths, row heights, merged cells, frozen panes, grid lines,
    /// printing, protection, dropdowns, number rules and conditional formats.
    /// Methods return the same object, so calls can be chained.
    /// </summary>
    public class SheetOptions
    {
        internal SortedDictionary<int, double> ColumnWidths { get; } = new SortedDictionary<int, double>();
        internal Dictionary<int, double> RowHeights { get; } = new Dictionary<int, double>();
        internal List<CellRange> MergedRanges { get; } = new List<CellRange>();
        internal List<ConditionalRule> ConditionalRules { get; } = new List<ConditionalRule>();
        internal List<ValidationRule> Validations { get; } = new List<ValidationRule>();
        internal SheetProtection? Protection { get; private set; }

        /// <summary>Shows the gray cell grid. False gives a cleaner report look.</summary>
        public bool ShowGridLines { get; set; } = true;

        /// <summary>Print layout: orientation, paper, fit to width, repeated header rows, page header and footer.</summary>
        public PrintSettings Print { get; } = new PrintSettings();

        /// <summary>
        /// Protects the sheet against changes. Cells stay editable only when their style sets
        /// <see cref="CellStyle.Locked"/> to false. The password is stored as a salted SHA-512 hash.
        /// It stops accidental edits, not a determined attacker.
        /// </summary>
        /// <param name="password">Password to unprotect the sheet. Null protects without a password.</param>
        public SheetOptions Protect(string? password = null)
        {
            Protection = SheetProtection.Create(password);
            return this;
        }

        /// <summary>Adds a dropdown list to a range, for example "C2:C100". Other values are rejected.</summary>
        /// <param name="range">Cells that get the dropdown.</param>
        /// <param name="items">The choices. They cannot contain commas, and together they can have at most 255 characters.</param>
        /// <param name="errorMessage">Message shown for a value that is not in the list. Null uses Excel's message.</param>
        public SheetOptions AddDropdown(string range, IEnumerable<string> items, string? errorMessage = null)
        {
            if (items == null)
            {
                throw new ArgumentNullException(nameof(items));
            }

            var list = new List<string>();
            foreach (string item in items)
            {
                if (string.IsNullOrEmpty(item) || item.IndexOf(',') >= 0)
                {
                    throw new ArgumentException($"Dropdown item '{item}' is empty or has a comma. Use AddDropdownFromRange for such values.", nameof(items));
                }
                XmlText.EnsureValid(item, "A dropdown item");
                list.Add(item.Replace("\"", "\"\""));
            }
            if (list.Count == 0)
            {
                throw new ArgumentException("A dropdown needs at least one item.", nameof(items));
            }

            string joined = string.Join(",", list);
            if (joined.Length > 255)
            {
                throw new ArgumentException("Dropdown items can have at most 255 characters in total. Use AddDropdownFromRange for long lists.", nameof(items));
            }
            Validations.Add(new ValidationRule(CellRange.Parse(range), "list", null, "\"" + joined + "\"", null, Message(errorMessage)));
            return this;
        }

        /// <summary>Adds a dropdown whose choices come from cells, for example "Lists!$A$1:$A$20".</summary>
        /// <param name="range">Cells that get the dropdown.</param>
        /// <param name="sourceRange">The cells holding the choices, as a reference or a defined name.</param>
        /// <param name="errorMessage">Message shown for a value that is not in the list. Null uses Excel's message.</param>
        public SheetOptions AddDropdownFromRange(string range, string sourceRange, string? errorMessage = null)
        {
            if (string.IsNullOrWhiteSpace(sourceRange))
            {
                throw new ArgumentException("The source range cannot be empty.", nameof(sourceRange));
            }
            string source = sourceRange.Trim().TrimStart('=');
            XmlText.EnsureValid(source, "The source range");
            Validations.Add(new ValidationRule(CellRange.Parse(range), "list", null, source, null, Message(errorMessage)));
            return this;
        }

        /// <summary>Accepts only numbers between two values in a range.</summary>
        /// <param name="range">Cells to check.</param>
        /// <param name="minimum">Lowest allowed value.</param>
        /// <param name="maximum">Highest allowed value.</param>
        /// <param name="wholeNumbersOnly">True accepts only whole numbers.</param>
        /// <param name="errorMessage">Message shown for a value outside the range. Null uses Excel's message.</param>
        public SheetOptions AddNumberRule(string range, double minimum, double maximum, bool wholeNumbersOnly = false, string? errorMessage = null)
        {
            if (double.IsNaN(minimum) || double.IsNaN(maximum) || double.IsInfinity(minimum) || double.IsInfinity(maximum) || minimum > maximum)
            {
                throw new ArgumentException("The minimum must be a number lower than or equal to the maximum.");
            }
            Validations.Add(new ValidationRule(CellRange.Parse(range), wholeNumbersOnly ? "whole" : "decimal", "between",
                Invariant.Num(minimum), Invariant.Num(maximum), Message(errorMessage)));
            return this;
        }

        /// <summary>Draws a bar in each cell of a range, as long as the value is large.</summary>
        /// <param name="range">Cells with numbers, for example "D2:D50".</param>
        /// <param name="color">Bar color as hex.</param>
        public SheetOptions AddDataBar(string range, string color = "#638EC6")
        {
            ConditionalRules.Add(new DataBarRule(CellRange.Parse(range), StyleTable.Color(color, nameof(color))));
            return this;
        }

        /// <summary>Colors each cell of a range on a scale from the lowest to the highest value.</summary>
        /// <param name="range">Cells with numbers.</param>
        /// <param name="lowColor">Color of the lowest value.</param>
        /// <param name="highColor">Color of the highest value.</param>
        /// <param name="middleColor">Color of the middle (50th percentile) value. Null makes a two-color scale.</param>
        public SheetOptions AddColorScale(string range, string lowColor = "#F8696B", string highColor = "#63BE7B", string? middleColor = "#FFEB84")
        {
            ConditionalRules.Add(new ColorScaleRule(CellRange.Parse(range),
                StyleTable.Color(lowColor, nameof(lowColor)),
                middleColor == null ? null : StyleTable.Color(middleColor, nameof(middleColor)),
                StyleTable.Color(highColor, nameof(highColor))));
            return this;
        }

        /// <summary>Applies a style to the cells of a range whose value meets a condition, for example red text below 0.</summary>
        /// <param name="range">Cells to check.</param>
        /// <param name="condition">The comparison. For Between and NotBetween use the overload with two values.</param>
        /// <param name="value">The value to compare with.</param>
        /// <param name="style">Font (bold, italic, underline, strikethrough, color), fill and border are used.</param>
        public SheetOptions AddHighlight(string range, HighlightCondition condition, double value, CellStyle style)
        {
            if (condition == HighlightCondition.Between || condition == HighlightCondition.NotBetween)
            {
                throw new ArgumentException("Between and NotBetween need two values. Use the overload with a second value.", nameof(condition));
            }
            return Highlight(range, condition, value, null, style);
        }

        /// <summary>Applies a style to the cells of a range whose value is (or is not) between two values.</summary>
        /// <param name="range">Cells to check.</param>
        /// <param name="condition">Between or NotBetween.</param>
        /// <param name="first">Lower value.</param>
        /// <param name="second">Upper value.</param>
        /// <param name="style">Font (bold, italic, underline, strikethrough, color), fill and border are used.</param>
        public SheetOptions AddHighlight(string range, HighlightCondition condition, double first, double second, CellStyle style)
        {
            if (condition != HighlightCondition.Between && condition != HighlightCondition.NotBetween)
            {
                throw new ArgumentException("Two values work only with Between and NotBetween.", nameof(condition));
            }
            return Highlight(range, condition, first, second, style);
        }

        private SheetOptions Highlight(string range, HighlightCondition condition, double first, double? second, CellStyle style)
        {
            if (style == null)
            {
                throw new ArgumentNullException(nameof(style));
            }
            if (double.IsNaN(first) || double.IsInfinity(first) || (second.HasValue && (double.IsNaN(second.Value) || double.IsInfinity(second.Value))))
            {
                throw new ArgumentException("Highlight values must be finite numbers.");
            }
            ConditionalRules.Add(new HighlightRule(CellRange.Parse(range), condition, first, second, style));
            return this;
        }

        private static string? Message(string? message)
        {
            if (message == null)
            {
                return null;
            }
            XmlText.EnsureValid(message, "The error message");
            return message.Length > 255 ? message.Substring(0, 255) : message;
        }

        private int _freezeRows;
        private int _freezeColumns;

        /// <summary>Number of top rows that stay visible while scrolling, for example 1 for a header row.</summary>
        public int FreezeRows
        {
            get => _freezeRows;
            set => _freezeRows = value >= 0 && value < ExcelLimits.MaxRows ? value : throw new ArgumentOutOfRangeException(nameof(value));
        }

        /// <summary>Number of left columns that stay visible while scrolling.</summary>
        public int FreezeColumns
        {
            get => _freezeColumns;
            set => _freezeColumns = value >= 0 && value < ExcelLimits.MaxColumns ? value : throw new ArgumentOutOfRangeException(nameof(value));
        }

        /// <summary>
        /// Sets each column width from its longest value. Columns with a width from <see cref="SetColumnWidth(string, double)"/> keep it.
        /// The width is an estimate: the file format stores no font metrics.
        /// </summary>
        public bool AutoFitColumns { get; set; }

        /// <summary>Sets a column width in characters (Excel's default is 8.43).</summary>
        /// <param name="column">Column letters such as "A".</param>
        /// <param name="width">Width from 0 to 255.</param>
        public SheetOptions SetColumnWidth(string column, double width)
        {
            int index = CellReference.ColumnIndex(column?.Trim());
            if (index == 0)
            {
                throw new ArgumentException($"'{column}' is not a valid column name.", nameof(column));
            }
            return SetColumnWidth(index, width);
        }

        /// <summary>Sets a column width in characters (Excel's default is 8.43).</summary>
        /// <param name="column">Column number, starting from 1.</param>
        /// <param name="width">Width from 0 to 255.</param>
        public SheetOptions SetColumnWidth(int column, double width)
        {
            if (column < 1 || column > ExcelLimits.MaxColumns)
            {
                throw new ArgumentOutOfRangeException(nameof(column));
            }
            if (double.IsNaN(width) || width < 0 || width > 255)
            {
                throw new ArgumentOutOfRangeException(nameof(width), "Width must be between 0 and 255.");
            }
            ColumnWidths[column] = width;
            return this;
        }

        /// <summary>Sets a row height in points (Excel's default is 15).</summary>
        /// <param name="row">Row number, starting from 1.</param>
        /// <param name="height">Height from 0 to 409.</param>
        public SheetOptions SetRowHeight(int row, double height)
        {
            if (row < 1 || row > ExcelLimits.MaxRows)
            {
                throw new ArgumentOutOfRangeException(nameof(row));
            }
            if (double.IsNaN(height) || height < 0 || height > 409)
            {
                throw new ArgumentOutOfRangeException(nameof(height), "Height must be between 0 and 409.");
            }
            RowHeights[row] = height;
            return this;
        }

        /// <summary>
        /// Merges a range into one cell, for example a title over "A1:E1". Excel shows only the value of the
        /// top-left cell: values in the other cells stay in the file but are hidden. Give those cells an empty
        /// value with the same style to carry a fill or border across the title. Ranges cannot overlap.
        /// </summary>
        /// <param name="range">A range such as "A1:E1".</param>
        public SheetOptions Merge(string range)
        {
            CellRange merged = CellRange.Parse(range);
            if (merged.IsSingleCell)
            {
                throw new ArgumentException($"'{range}' is a single cell. A merge needs at least two cells.", nameof(range));
            }
            foreach (CellRange existing in MergedRanges)
            {
                if (existing.Overlaps(merged))
                {
                    throw new ArgumentException($"'{range}' overlaps the merged range '{existing}'.", nameof(range));
                }
            }
            MergedRanges.Add(merged);
            return this;
        }
    }
}
