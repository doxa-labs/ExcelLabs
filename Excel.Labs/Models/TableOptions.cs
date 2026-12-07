using System;

namespace Doxa.Labs.Excel.Models
{
    /// <summary>
    /// How <see cref="ExcelSheet.AddTable{T}"/> writes a list: as an Excel table with filter buttons
    /// and banded rows, or as plain cells with a bold header.
    /// </summary>
    public class TableOptions
    {
        /// <summary>
        /// True (default) writes an Excel table: filter buttons, banded rows, and formulas can refer to it by name.
        /// False writes plain cells with a bold header row.
        /// </summary>
        public bool AsExcelTable { get; set; } = true;

        /// <summary>Table name used in formulas, such as "Sales". Null picks Table1, Table2, ...</summary>
        public string? Name { get; set; }

        /// <summary>
        /// A built-in table style: "TableStyleLight1" to "TableStyleLight21", "TableStyleMedium1" to
        /// "TableStyleMedium28" or "TableStyleDark1" to "TableStyleDark11". Null means no style.
        /// </summary>
        public string? Style { get; set; } = "TableStyleMedium2";

        /// <summary>Banded rows.</summary>
        public bool ShowRowStripes { get; set; } = true;

        /// <summary>Banded columns.</summary>
        public bool ShowColumnStripes { get; set; }

        /// <summary>Highlights the first column.</summary>
        public bool ShowFirstColumn { get; set; }

        /// <summary>Highlights the last column.</summary>
        public bool ShowLastColumn { get; set; }

        /// <summary>Style for the header row when <see cref="AsExcelTable"/> is false. Null uses bold text.</summary>
        public CellStyle? HeaderStyle { get; set; }
    }

    /// <summary>
    /// Controls how a property is written by <see cref="ExcelSheet.AddTable{T}"/>.
    /// </summary>
    [AttributeUsage(AttributeTargets.Property, AllowMultiple = false)]
    public sealed class ExcelColumnAttribute : Attribute
    {
        /// <summary>Header text. Null uses the property name.</summary>
        public string? Name { get; set; }

        /// <summary>Column order. Lower comes first. Properties without an order keep their declaration order after ordered ones.</summary>
        public int Order { get; set; } = int.MaxValue;

        /// <summary>Excel number format for the column, such as "#,##0.00" or "dd.mm.yyyy".</summary>
        public string? NumberFormat { get; set; }

        /// <summary>True leaves the property out.</summary>
        public bool Ignore { get; set; }
    }
}
