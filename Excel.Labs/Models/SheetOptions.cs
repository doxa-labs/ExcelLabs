using System;
using System.Collections.Generic;
using Doxa.Labs.Excel.Internal;

namespace Doxa.Labs.Excel.Models
{
    /// <summary>
    /// Sheet layout: column widths, row heights, merged cells and frozen panes.
    /// Methods return the same object, so calls can be chained.
    /// </summary>
    public class SheetOptions
    {
        internal SortedDictionary<int, double> ColumnWidths { get; } = new SortedDictionary<int, double>();
        internal Dictionary<int, double> RowHeights { get; } = new Dictionary<int, double>();
        internal List<CellRange> MergedRanges { get; } = new List<CellRange>();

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
