using System;
using System.Collections.Generic;
using Doxa.Labs.Excel.Models;

namespace Doxa.Labs.Excel.Internal
{
    /// <summary>What a cell holds once its value is resolved.</summary>
    internal enum CellKind
    {
        String,
        Number,
        /// <summary>No value. Written only to carry a style, for example inside a merged title.</summary>
        Empty,
        /// <summary>TRUE or FALSE. Text is "1" or "0".</summary>
        Boolean,
        /// <summary>A formula without the leading "=". Excel calculates it on open.</summary>
        Formula,
    }

    /// <summary>A hyperlink on a cell: an external address or a place in the workbook.</summary>
    internal sealed class HyperlinkModel
    {
        public HyperlinkModel(string reference, string target, bool isInternal)
        {
            Reference = reference;
            Target = target;
            IsInternal = isInternal;
        }

        public string Reference { get; }
        public string Target { get; }
        public bool IsInternal { get; }
    }

    /// <summary>A note (comment) attached to a cell.</summary>
    internal sealed class NoteModel
    {
        public NoteModel(int row, int column, string text)
        {
            Row = row;
            Column = column;
            Text = text;
        }

        public int Row { get; }
        public int Column { get; }
        public string Text { get; }
        public string Reference => CellReference.Create(Column, Row);
    }

    /// <summary>An Excel table with its workbook-wide id and name.</summary>
    internal sealed class TableModel
    {
        public TableModel(int id, string name, TableDefinition definition)
        {
            Id = id;
            Name = name;
            Definition = definition;
        }

        public int Id { get; }
        public string Name { get; }
        public TableDefinition Definition { get; }
    }

    /// <summary>One resolved cell, ready to be written.</summary>
    internal sealed class CellModel
    {
        public CellKind Kind;

        /// <summary>The text to write. For numbers it is an invariant-culture xsd:double.</summary>
        public string Text = "";

        /// <summary>Index into the workbook's cell formats. 0 is the default look.</summary>
        public int Style;
    }

    /// <summary>One worksheet: rows and columns are kept sorted, as the file format requires.</summary>
    internal sealed class SheetModel
    {
        public SheetModel(string name)
        {
            Name = name;
        }

        public string Name { get; }

        public SortedDictionary<int, SortedDictionary<int, CellModel>> Rows { get; } =
            new SortedDictionary<int, SortedDictionary<int, CellModel>>();

        public SortedDictionary<int, double> ColumnWidths { get; } = new SortedDictionary<int, double>();
        public Dictionary<int, double> RowHeights { get; } = new Dictionary<int, double>();
        public List<CellRange> MergedRanges { get; } = new List<CellRange>();
        public int FreezeRows { get; set; }
        public int FreezeColumns { get; set; }
        public List<HyperlinkModel> Hyperlinks { get; } = new List<HyperlinkModel>();
        public List<TableModel> Tables { get; } = new List<TableModel>();
        public bool ShowGridLines { get; set; } = true;
        public PrintSettings? Print { get; set; }
        public SheetProtection? Protection { get; set; }
        public List<ValidationRule> Validations { get; } = new List<ValidationRule>();

        /// <summary>Conditional formats with the dxf index of highlight rules (-1 for bars and scales).</summary>
        public List<(ConditionalRule Rule, int Dxf)> ConditionalRules { get; } = new List<(ConditionalRule, int)>();

        /// <summary>Cell notes: reference, row, column and text.</summary>
        public List<NoteModel> Notes { get; } = new List<NoteModel>();

        /// <summary>Puts a cell at (row, column). A second value at the same place replaces the first.</summary>
        public void Set(int row, int column, CellModel cell)
        {
            if (!Rows.TryGetValue(row, out var cells))
            {
                cells = new SortedDictionary<int, CellModel>();
                Rows.Add(row, cells);
            }
            cells[column] = cell;
        }

        /// <summary>Copies layout settings. Widths the user set are kept by <see cref="AutoFit"/>.</summary>
        public void ApplyOptions(SheetOptions? options, StyleTable styles)
        {
            if (options == null)
            {
                return;
            }

            foreach (var width in options.ColumnWidths)
            {
                ColumnWidths[width.Key] = width.Value;
            }
            foreach (var height in options.RowHeights)
            {
                RowHeights[height.Key] = height.Value;
            }
            FreezeRows = options.FreezeRows;
            FreezeColumns = options.FreezeColumns;
            AutoFitColumns = options.AutoFitColumns;
            ShowGridLines = options.ShowGridLines;
            ApplyLateOptions(options, styles);
        }

        /// <summary>
        /// Copies the settings written after the rows: merges, protection, rules, printing.
        /// The streaming writer calls it when it finishes, so rules added after the first row count.
        /// </summary>
        public void ApplyLateOptions(SheetOptions options, StyleTable styles)
        {
            MergedRanges.Clear();
            MergedRanges.AddRange(options.MergedRanges);
            Print = options.Print.IsSet ? options.Print : null;
            ValidateHeaderFooter(options.Print.Header, "header");
            ValidateHeaderFooter(options.Print.Footer, "footer");
            Protection = options.Protection;
            Validations.Clear();
            Validations.AddRange(options.Validations);
            ConditionalRules.Clear();
            foreach (ConditionalRule rule in options.ConditionalRules)
            {
                int dxf = rule is HighlightRule highlight ? styles.RegisterDifferential(highlight.Style) : -1;
                ConditionalRules.Add((rule, dxf));
            }
        }

        public bool AutoFitColumns { get; private set; }

        private static void ValidateHeaderFooter(string? text, string what)
        {
            if (text == null)
            {
                return;
            }
            XmlText.EnsureValid(text, $"The page {what}");
            if (XlsxWriter.HeaderFooterText(text).Length > 255)
            {
                throw new ArgumentException($"The page {what} can have at most 255 characters, Excel codes included.");
            }
        }

        /// <summary>
        /// Estimates column widths from the longest value. Excel stores no font metrics, so this uses
        /// character counts scaled by font size: close enough for typical tables.
        /// </summary>
        public void AutoFit(StyleTable styles)
        {
            var widths = new Dictionary<int, double>();
            foreach (var row in Rows)
            {
                foreach (var cell in row.Value)
                {
                    if (ColumnWidths.ContainsKey(cell.Key) || cell.Value.Kind == CellKind.Empty || InWideMerge(cell.Key, row.Key))
                    {
                        continue;
                    }

                    var font = styles.FontOf(cell.Value.Style);
                    if (font.WrapText)
                    {
                        // wrapped text fits any width: measuring it would undo the wrapping
                        continue;
                    }
                    int length = cell.Value.Kind == CellKind.Number
                        ? DisplayLength.OfNumber(cell.Value.Text, font.NumberFormat)
                        : DisplayLength.OfText(cell.Value.Text);
                    double width = length * (font.Size / StyleTable.DefaultFontSize) * (font.Bold ? 1.1 : 1.0) + 2;
                    if (IsTableHeader(cell.Key, row.Key))
                    {
                        // room for the filter button
                        width += 3;
                    }
                    widths.TryGetValue(cell.Key, out double current);
                    widths[cell.Key] = Math.Max(current, width);
                }
            }

            foreach (var width in widths)
            {
                ColumnWidths[width.Key] = Math.Round(Math.Min(Math.Max(width.Value, 8.43), 100), 2);
            }
        }

        private bool IsTableHeader(int column, int row)
        {
            foreach (TableModel table in Tables)
            {
                CellRange range = table.Definition.Range;
                if (row == range.FirstRow && column >= range.FirstColumn && column <= range.LastColumn)
                {
                    return true;
                }
            }
            return false;
        }

        private bool InWideMerge(int column, int row)
        {
            foreach (CellRange range in MergedRanges)
            {
                if (range.ColumnCount > 1 && range.Contains(column, row))
                {
                    return true;
                }
            }
            return false;
        }
    }

    /// <summary>The whole workbook the writer turns into an .xlsx package.</summary>
    internal sealed class WorkbookModel
    {
        public List<SheetModel> Sheets { get; } = new List<SheetModel>();

        public StyleTable Styles { get; } = new StyleTable();

        /// <summary>Title, author and the like. Null writes only the application name.</summary>
        public DocumentProperties? Properties { get; set; }

        /// <summary>True when a cell has a formula: the workbook then asks Excel to calculate on open.</summary>
        public bool HasFormulas { get; set; }

        public int TableCount { get; set; }

        /// <summary>Table names are unique across the workbook, not case sensitive.</summary>
        public HashSet<string> TableNames { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    }

    /// <summary>Limits of the .xlsx format.</summary>
    internal static class ExcelLimits
    {
        public const int MaxRows = 1048576;
        public const int MaxColumns = 16384;
        public const int MaxCellTextLength = 32767;
        public const int MaxSheetNameLength = 31;
    }
}
