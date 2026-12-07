using System;
using System.Collections.Generic;
using System.Data;
using System.Linq;
using System.Reflection;
using Doxa.Labs.Excel.Internal;

namespace Doxa.Labs.Excel.Models
{
    /// <summary>
    /// One sheet of a <see cref="ExcelWorkbook"/>: its cells, its layout and its tables.
    /// </summary>
    public class ExcelSheet
    {
        internal ExcelSheet(string name)
        {
            Name = name;
        }

        /// <summary>The sheet name as Excel shows it.</summary>
        public string Name { get; }

        /// <summary>The cells of the sheet. Add <see cref="Cellx"/> objects here or with <see cref="Add"/>.</summary>
        public List<Cellx> Cells { get; } = new List<Cellx>();

        /// <summary>Column widths, row heights, merged cells and frozen panes.</summary>
        public SheetOptions Options { get; set; } = new SheetOptions();

        internal List<TableDefinition> Tables { get; } = new List<TableDefinition>();

        /// <summary>Adds a cell.</summary>
        public ExcelSheet Add(Cellx cell)
        {
            Cells.Add(cell ?? throw new ArgumentNullException(nameof(cell)));
            return this;
        }

        /// <summary>Adds cells.</summary>
        public ExcelSheet AddRange(IEnumerable<Cellx> cells)
        {
            foreach (Cellx cell in cells ?? throw new ArgumentNullException(nameof(cells)))
            {
                Add(cell);
            }
            return this;
        }

        /// <summary>
        /// Writes a list as a table: one header row from the property names, then one row per item.
        /// Numbers, dates and booleans keep their type. Use <see cref="ExcelColumnAttribute"/> to rename,
        /// order, format or skip properties.
        /// </summary>
        /// <typeparam name="T">The item type. Its public readable properties become columns.</typeparam>
        /// <param name="items">The rows.</param>
        /// <param name="startCell">Top-left cell of the table, such as "A1".</param>
        /// <param name="options">Excel table or plain cells, name and style. Null writes an Excel table with the default style.</param>
        public ExcelSheet AddTable<T>(IEnumerable<T> items, string startCell = "A1", TableOptions? options = null)
        {
            if (items == null)
            {
                throw new ArgumentNullException(nameof(items));
            }

            List<ColumnSource> columns = ColumnsOf(typeof(T));
            IEnumerable<object?[]> rows = items.Select(item => columns.Select(c => item == null ? null : c.Read(item)).ToArray());
            return AddRows(columns, rows, startCell, options);
        }

        /// <summary>
        /// Writes a DataTable as a table: one header row from the column names, then one row per data row.
        /// </summary>
        /// <param name="table">The data.</param>
        /// <param name="startCell">Top-left cell of the table, such as "A1".</param>
        /// <param name="options">Excel table or plain cells, name and style. Null writes an Excel table with the default style.</param>
        public ExcelSheet AddTable(DataTable table, string startCell = "A1", TableOptions? options = null)
        {
            if (table == null)
            {
                throw new ArgumentNullException(nameof(table));
            }

            var columns = table.Columns.Cast<DataColumn>()
                .Select(c => new ColumnSource(string.IsNullOrEmpty(c.Caption) ? c.ColumnName : c.Caption, null, _ => null))
                .ToList();
            IEnumerable<object?[]> rows = table.Rows.Cast<DataRow>()
                .Where(r => r.RowState != DataRowState.Deleted)
                .Select(r => r.ItemArray.Select(v => v is DBNull ? null : v).ToArray());
            return AddRows(columns, rows, startCell, options);
        }

        private ExcelSheet AddRows(List<ColumnSource> columns, IEnumerable<object?[]> rows, string startCell, TableOptions? options)
        {
            options ??= new TableOptions();
            var (startColumn, startRow) = CellReference.Parse(startCell?.Trim() ?? "");
            if (columns.Count == 0)
            {
                throw new ArgumentException("The table has no columns: the type has no public readable properties.");
            }
            if (startColumn + columns.Count - 1 > ExcelLimits.MaxColumns)
            {
                throw new ArgumentException($"The table does not fit: it needs {columns.Count} columns from {startCell}.");
            }
            if (options.AsExcelTable)
            {
                TableDefinition.ValidateName(options.Name);
                TableDefinition.ValidateStyle(options.Style);
            }

            List<string> headers = options.AsExcelTable ? TableDefinition.UniqueHeaders(columns.Select(c => c.Header)) : columns.Select(c => c.Header).ToList();
            CellStyle headerStyle = options.HeaderStyle ?? new CellStyle { Bold = true };
            var columnStyles = columns.Select(c => c.NumberFormat == null ? null : new CellStyle { NumberFormat = c.NumberFormat }).ToList();

            for (int c = 0; c < columns.Count; c++)
            {
                Cells.Add(new Cellx(startRow, headers[c], CellReference.ColumnLetters(startColumn + c))
                {
                    Style = options.AsExcelTable ? null : headerStyle,
                });
            }

            int row = startRow;
            foreach (object?[] values in rows)
            {
                row++;
                if (row > ExcelLimits.MaxRows)
                {
                    throw new ArgumentOutOfRangeException(nameof(rows), $"The table does not fit: Excel has {ExcelLimits.MaxRows} rows.");
                }
                for (int c = 0; c < columns.Count; c++)
                {
                    if (values[c] == null)
                    {
                        continue;
                    }
                    Cells.Add(new Cellx(row, values[c], CellReference.ColumnLetters(startColumn + c)) { Style = columnStyles[c] });
                }
            }

            if (options.AsExcelTable)
            {
                // a table needs at least one data row, even an empty one
                int lastRow = Math.Max(row, startRow + 1);
                if (lastRow > ExcelLimits.MaxRows)
                {
                    throw new ArgumentException("The table does not fit: a table needs a row under its header.");
                }
                var range = new CellRange(startColumn, startRow, startColumn + columns.Count - 1, lastRow);
                foreach (TableDefinition existing in Tables)
                {
                    if (existing.Range.Overlaps(range))
                    {
                        throw new ArgumentException($"The table at {range} overlaps the table at {existing.Range}.");
                    }
                }
                Tables.Add(new TableDefinition(range, headers, options));
            }
            return this;
        }

        private static readonly Dictionary<Type, List<ColumnSource>> ColumnCache = new Dictionary<Type, List<ColumnSource>>();

        private static List<ColumnSource> ColumnsOf(Type type)
        {
            lock (ColumnCache)
            {
                if (ColumnCache.TryGetValue(type, out var cached))
                {
                    return cached;
                }
            }

            List<ColumnSource> columns;
            if (IsSimple(type))
            {
                // a list of numbers or strings: one column
                columns = new List<ColumnSource> { new ColumnSource("Value", null, item => item) };
            }
            else
            {
                columns = type.GetProperties(BindingFlags.Public | BindingFlags.Instance)
                    .Where(p => p.CanRead && p.GetIndexParameters().Length == 0 && p.GetGetMethod() != null)
                    .Select((p, index) => (Property: p, Index: index, Attribute: p.GetCustomAttribute<ExcelColumnAttribute>()))
                    .Where(x => x.Attribute == null || !x.Attribute.Ignore)
                    .OrderBy(x => x.Attribute?.Order ?? int.MaxValue)
                    .ThenBy(x => x.Index)
                    .Select(x => new ColumnSource(
                        string.IsNullOrWhiteSpace(x.Attribute?.Name) ? x.Property.Name : x.Attribute!.Name!,
                        x.Attribute?.NumberFormat,
                        item => x.Property.GetValue(item)))
                    .ToList();
            }

            lock (ColumnCache)
            {
                ColumnCache[type] = columns;
            }
            return columns;
        }

        private static bool IsSimple(Type type)
        {
            Type t = Nullable.GetUnderlyingType(type) ?? type;
            return t.IsPrimitive || t.IsEnum || t == typeof(string) || t == typeof(decimal) || t == typeof(DateTime)
                || t == typeof(DateTimeOffset) || t == typeof(TimeSpan) || t == typeof(Guid);
        }

        private sealed class ColumnSource
        {
            public ColumnSource(string header, string? numberFormat, Func<object, object?> read)
            {
                Header = header;
                NumberFormat = numberFormat;
                Read = read;
            }

            public string Header { get; }
            public string? NumberFormat { get; }
            public Func<object, object?> Read { get; }
        }
    }
}
