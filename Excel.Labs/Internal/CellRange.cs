using System;

namespace Doxa.Labs.Excel.Internal
{
    /// <summary>A rectangular range such as A1:E1, kept with top-left first.</summary>
    internal readonly struct CellRange
    {
        public CellRange(int firstColumn, int firstRow, int lastColumn, int lastRow)
        {
            FirstColumn = Math.Min(firstColumn, lastColumn);
            LastColumn = Math.Max(firstColumn, lastColumn);
            FirstRow = Math.Min(firstRow, lastRow);
            LastRow = Math.Max(firstRow, lastRow);
        }

        public int FirstColumn { get; }
        public int FirstRow { get; }
        public int LastColumn { get; }
        public int LastRow { get; }

        public bool IsSingleCell => FirstColumn == LastColumn && FirstRow == LastRow;

        public int ColumnCount => LastColumn - FirstColumn + 1;

        public bool Contains(int column, int row) =>
            column >= FirstColumn && column <= LastColumn && row >= FirstRow && row <= LastRow;

        public bool Overlaps(CellRange other) =>
            FirstColumn <= other.LastColumn && other.FirstColumn <= LastColumn
            && FirstRow <= other.LastRow && other.FirstRow <= LastRow;

        /// <summary>Parses "A1:E1" or a single "B5".</summary>
        public static CellRange Parse(string range)
        {
            if (string.IsNullOrWhiteSpace(range))
            {
                throw new ArgumentException("Range cannot be empty. Use the A1:E1 style.", nameof(range));
            }

            string[] parts = range.Trim().Split(':');
            if (parts.Length > 2)
            {
                throw new ArgumentException($"'{range}' is not a valid range. Use the A1:E1 style.", nameof(range));
            }

            var first = CellReference.Parse(parts[0].Trim());
            var last = parts.Length == 2 ? CellReference.Parse(parts[1].Trim()) : first;
            return new CellRange(first.Column, first.Row, last.Column, last.Row);
        }

        public override string ToString()
        {
            string first = CellReference.Create(FirstColumn, FirstRow);
            return IsSingleCell ? first : first + ":" + CellReference.Create(LastColumn, LastRow);
        }
    }
}
