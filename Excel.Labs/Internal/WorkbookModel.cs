using System;
using System.Collections.Generic;

namespace Doxa.Labs.Excel.Internal
{
    /// <summary>What a cell holds once its value is resolved.</summary>
    internal enum CellKind
    {
        String,
        Number,
    }

    /// <summary>One resolved cell, ready to be written.</summary>
    internal sealed class CellModel
    {
        public CellKind Kind;

        /// <summary>The text to write. For numbers it is an invariant-culture xsd:double.</summary>
        public string Text = "";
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
    }

    /// <summary>The whole workbook the writer turns into an .xlsx package.</summary>
    internal sealed class WorkbookModel
    {
        public List<SheetModel> Sheets { get; } = new List<SheetModel>();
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
