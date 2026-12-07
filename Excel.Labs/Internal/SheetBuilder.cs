using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;
using Doxa.Labs.Excel.Models;

namespace Doxa.Labs.Excel.Internal
{
    /// <summary>Turns cells, options and tables into a <see cref="SheetModel"/> of a workbook.</summary>
    internal static class SheetBuilder
    {
        /// <summary>Excel's limit for a formula, in characters.</summary>
        private const int MaxFormulaLength = 8192;

        /// <summary>Excel's limit for a hyperlink address.</summary>
        private const int MaxLinkLength = 2079;

        private static readonly CellStyle LinkStyle = new CellStyle { FontColor = "#0563C1", Underline = true };

        public static void Add(WorkbookModel workbook, string sheetName, IEnumerable<Cellx>? cells, bool cleanXmlText,
            SheetOptions? options, IReadOnlyList<TableDefinition> tables)
        {
            // check for null cell list
            if (cells == null)
            {
                throw new NullCellListException("Cell List cannot be null.");
            }

            var sheet = new SheetModel(SheetNames.Sanitize(sheetName));

            // ordered cells (no column name) go after the last used column of the same row
            var lastColumnOfRow = new Dictionary<int, int>();

            foreach (Cellx item in cells)
            {
                if (item == null)
                {
                    throw new NullCellListException("Cell List cannot contain null cells.");
                }

                // check for rowindex == 0
                if (item.RowIndex < 1)
                {
                    throw new ZeroIndexException("RowIndex should be greater than 0. It starts from 1.");
                }

                if (item.RowIndex > ExcelLimits.MaxRows)
                {
                    throw new ArgumentOutOfRangeException(nameof(cells), $"RowIndex {item.RowIndex} is above the Excel limit of {ExcelLimits.MaxRows} rows.");
                }

                int column = ResolveColumn(item, lastColumnOfRow);
                lastColumnOfRow.TryGetValue(item.RowIndex, out int lastUsed);
                lastColumnOfRow[item.RowIndex] = Math.Max(lastUsed, column);

                string reference = CellReference.Create(column, item.RowIndex);
                CellModel cell = item.TypedValue == null
                    ? ResolveText(cleanXmlText ? ExcelLabs.CleanTextForXml(item.Value) : item.Value ?? "", reference, item.Style, workbook.Styles)
                    : ResolveTyped(item.TypedValue, reference, item.Style, workbook, sheet, cleanXmlText);
                sheet.Set(item.RowIndex, column, cell);

                if (!string.IsNullOrEmpty(item.Note))
                {
                    string note = cleanXmlText ? ExcelLabs.CleanTextForXml(item.Note) : item.Note!;
                    XmlText.EnsureValid(note, $"The note of cell {reference}");
                    if (note.Length > ExcelLimits.MaxCellTextLength)
                    {
                        throw new ArgumentException($"The note of cell {reference} is longer than {ExcelLimits.MaxCellTextLength} characters.");
                    }
                    sheet.Notes.RemoveAll(n => n.Row == item.RowIndex && n.Column == column);
                    sheet.Notes.Add(new NoteModel(item.RowIndex, column, note));
                }
            }

            sheet.ApplyOptions(options, workbook.Styles);
            AddTables(workbook, sheet, tables);
            if (sheet.AutoFitColumns)
            {
                // after the tables: their header cells need room for the filter button
                sheet.AutoFit(workbook.Styles);
            }
            workbook.Sheets.Add(sheet);
        }

        private static void AddTables(WorkbookModel workbook, SheetModel sheet, IReadOnlyList<TableDefinition> tables)
        {
            foreach (TableDefinition table in tables)
            {
                foreach (CellRange merged in sheet.MergedRanges)
                {
                    if (merged.Overlaps(table.Range))
                    {
                        throw new ArgumentException($"The table at {table.Range} overlaps the merged range {merged}. Excel does not allow merged cells in a table.");
                    }
                }

                // the header cells must hold the column names exactly
                for (int i = 0; i < table.Columns.Count; i++)
                {
                    sheet.Set(table.Range.FirstRow, table.Range.FirstColumn + i, new CellModel { Kind = CellKind.String, Text = table.Columns[i] });
                }

                int id = workbook.TableCount + 1;
                string name = table.Name ?? NextTableName(workbook);
                if (!workbook.TableNames.Add(name))
                {
                    throw new ArgumentException($"The workbook already has a table named '{name}'. Table names must be unique.");
                }
                workbook.TableCount = id;
                sheet.Tables.Add(new TableModel(id, name, table));
            }
        }

        private static string NextTableName(WorkbookModel workbook)
        {
            for (int n = workbook.TableCount + 1; ; n++)
            {
                string candidate = "Table" + n;
                if (!workbook.TableNames.Contains(candidate))
                {
                    return candidate;
                }
            }
        }

        private static int ResolveColumn(Cellx item, Dictionary<int, int> lastColumnOfRow)
        {
            if (Cellx.IsOrdered(item.ColumnName))
            {
                lastColumnOfRow.TryGetValue(item.RowIndex, out int last);
                if (last >= ExcelLimits.MaxColumns)
                {
                    throw new ArgumentOutOfRangeException(nameof(item), $"Row {item.RowIndex} has more than {ExcelLimits.MaxColumns} columns, the Excel limit.");
                }
                return last + 1;
            }

            int column = CellReference.ColumnIndex(item.ColumnName.Trim());
            if (column == 0)
            {
                throw new ArgumentException($"'{item.ColumnName}' is not a valid column name (row {item.RowIndex}). Use letters from A to XFD, or leave it empty for the next column.");
            }
            return column;
        }

        // xsd:double without the INF/NaN forms. Thousand separators and decimal commas are text.
        private static readonly Regex NumberPattern =
            new Regex(@"^\s*[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?\s*$", RegexOptions.CultureInvariant);

        /// <summary>
        /// Detects the type of a text value. A value is a number only in the invariant format (1500, -2.5, 1e3),
        /// so the result does not depend on the machine's culture.
        /// </summary>
        private static CellModel ResolveText(string value, string reference, CellStyle? style, StyleTable styles)
        {
            if (value.Length == 0)
            {
                return new CellModel { Kind = CellKind.Empty, Style = styles.Register(style) };
            }

            if (NumberPattern.IsMatch(value)
                && double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
                && !double.IsInfinity(number) && !double.IsNaN(number))
            {
                return new CellModel { Kind = CellKind.Number, Text = number.ToString("R", CultureInfo.InvariantCulture), Style = styles.Register(style) };
            }

            return Text(value, reference, styles.Register(style));
        }

        private static CellModel Text(string value, string reference, int style)
        {
            XmlText.EnsureValid(value, $"The value of cell {reference}");
            if (value.Length > ExcelLimits.MaxCellTextLength)
            {
                throw new ArgumentException($"The value of cell {reference} has {value.Length} characters. Excel allows at most {ExcelLimits.MaxCellTextLength}.");
            }
            return new CellModel { Kind = CellKind.String, Text = value, Style = style };
        }

        private static CellModel Number(string invariant, int style) =>
            new CellModel { Kind = CellKind.Number, Text = invariant, Style = style };

        internal static CellModel ResolveTyped(object value, string reference, CellStyle? style, WorkbookModel workbook, SheetModel sheet, bool cleanXmlText)
        {
            StyleTable styles = workbook.Styles;
            switch (value)
            {
                case bool flag:
                    return new CellModel { Kind = CellKind.Boolean, Text = flag ? "1" : "0", Style = styles.Register(style) };

                case byte _: case sbyte _: case short _: case ushort _: case int _: case uint _: case long _: case ulong _: case decimal _:
                    return Number(((IFormattable)value).ToString(null, CultureInfo.InvariantCulture), styles.Register(style));

                case float single:
                    return float.IsNaN(single) || float.IsInfinity(single)
                        ? Text(single.ToString(CultureInfo.InvariantCulture), reference, styles.Register(style))
                        : Number(single.ToString("R", CultureInfo.InvariantCulture), styles.Register(style));

                case double real:
                    return double.IsNaN(real) || double.IsInfinity(real)
                        ? Text(real.ToString(CultureInfo.InvariantCulture), reference, styles.Register(style))
                        : Number(real.ToString("R", CultureInfo.InvariantCulture), styles.Register(style));

                case DateTime date:
                    return Date(date, reference, style, styles);

                case DateTimeOffset offset:
                    return Date(offset.DateTime, reference, style, styles);

                case TimeSpan span when span < TimeSpan.Zero:
                    // Excel cannot show negative times: keep them readable as text
                    TimeSpan positive = span.Duration();
                    return Text(string.Format(CultureInfo.InvariantCulture, "-{0:00}:{1:00}:{2:00}", (long)positive.TotalHours, positive.Minutes, positive.Seconds),
                        reference, styles.Register(style));

                case TimeSpan span:
                    return Number(span.TotalDays.ToString("R", CultureInfo.InvariantCulture),
                        styles.Register(style, NumberFormats.Duration));

                case ExcelFormula formula:
                    XmlText.EnsureValid(formula.Expression, $"The formula of cell {reference}");
                    if (formula.Expression.Length > MaxFormulaLength)
                    {
                        throw new ArgumentException($"The formula of cell {reference} is longer than {MaxFormulaLength} characters.");
                    }
                    workbook.HasFormulas = true;
                    return new CellModel { Kind = CellKind.Formula, Text = formula.Expression, Style = styles.Register(style) };

                case ExcelLink link:
                    AddLink(link, reference, sheet);
                    string text = cleanXmlText ? ExcelLabs.CleanTextForXml(link.Text) : link.Text;
                    return Text(text, reference, styles.Register(style ?? LinkStyle));

                default:
                    string other = ((value as IFormattable)?.ToString(null, CultureInfo.InvariantCulture) ?? value.ToString()) ?? "";
                    if (cleanXmlText)
                    {
                        other = ExcelLabs.CleanTextForXml(other);
                    }
                    return other.Length == 0
                        ? new CellModel { Kind = CellKind.Empty, Style = styles.Register(style) }
                        : Text(other, reference, styles.Register(style));
            }
        }

        private static CellModel Date(DateTime date, string reference, CellStyle? style, StyleTable styles)
        {
            double serial = date.ToOADate();
            if (serial < 1)
            {
                // Excel cannot show dates before 1900: keep them readable as text
                return Text(date.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture), reference, styles.Register(style));
            }
            if (serial < 61)
            {
                // Excel counts a 29 February 1900 that never existed: days before it are one lower
                serial -= 1;
            }

            NumberFormats.Default format = date.TimeOfDay == TimeSpan.Zero ? NumberFormats.ShortDate : NumberFormats.DateTime;
            return Number(serial.ToString("R", CultureInfo.InvariantCulture), styles.Register(style, format));
        }

        /// <summary>
        /// Checks that links to "#Sheet!A1" name a sheet of the workbook. Runs after all sheets are built.
        /// Targets without "!" may be table or range names and are not checked.
        /// </summary>
        public static void ValidateInternalLinks(WorkbookModel workbook)
        {
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (SheetModel sheet in workbook.Sheets)
            {
                names.Add(sheet.Name);
            }

            foreach (SheetModel sheet in workbook.Sheets)
            {
                foreach (HyperlinkModel link in sheet.Hyperlinks)
                {
                    int bang = link.Target.LastIndexOf('!');
                    if (!link.IsInternal || bang <= 0)
                    {
                        continue;
                    }
                    string target = link.Target.Substring(0, bang);
                    if (target.Length >= 2 && target[0] == '\'' && target[target.Length - 1] == '\'')
                    {
                        target = target.Substring(1, target.Length - 2).Replace("''", "'");
                    }
                    if (!names.Contains(target))
                    {
                        throw new ArgumentException($"The link in cell {sheet.Name}!{link.Reference} goes to sheet '{target}', which is not in the workbook.");
                    }
                }
            }
        }

        private static void AddLink(ExcelLink link, string reference, SheetModel sheet)
        {
            if (link.Target.Length > MaxLinkLength)
            {
                throw new ArgumentException($"The link in cell {reference} is longer than {MaxLinkLength} characters, the Excel limit.");
            }
            XmlText.EnsureValid(link.Target, $"The link in cell {reference}");

            if (link.IsInternal)
            {
                sheet.Hyperlinks.Add(new HyperlinkModel(reference, link.Target.Substring(1), isInternal: true));
                return;
            }

            bool explicitFile = link.Target.StartsWith("file:", StringComparison.OrdinalIgnoreCase);
            if (!Uri.TryCreate(link.Target, UriKind.Absolute, out Uri? uri) || (uri.IsFile && !explicitFile))
            {
                throw new ArgumentException($"The link in cell {reference} is not an absolute address: '{link.Target}'. Use https://..., mailto:... or #Sheet!A1.");
            }
            sheet.Hyperlinks.Add(new HyperlinkModel(reference, uri.AbsoluteUri, isInternal: false));
        }
    }
}
