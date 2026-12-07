using System;
using Doxa.Labs.Excel.Internal;

namespace Doxa.Labs.Excel.Models
{
    /// <summary>Print layout of a sheet.</summary>
    public class PrintSettings
    {
        private int _repeatHeaderRows;

        /// <summary>Prints across the wider side of the paper.</summary>
        public bool Landscape { get; set; }

        /// <summary>Paper size. Default keeps the printer's own setting.</summary>
        public PaperSize PaperSize { get; set; }

        /// <summary>Shrinks the sheet so all columns fit on one page width. Rows still flow onto more pages.</summary>
        public bool FitToPageWidth { get; set; }

        /// <summary>Centers the printed area between the left and right margins.</summary>
        public bool CenterHorizontally { get; set; }

        /// <summary>Number of top rows printed again on every page, for example 1 for a header row.</summary>
        public int RepeatHeaderRows
        {
            get => _repeatHeaderRows;
            set => _repeatHeaderRows = value >= 0 && value <= ExcelLimits.MaxRows ? value : throw new ArgumentOutOfRangeException(nameof(value));
        }

        /// <summary>
        /// Page header text. Excel codes work: &amp;P page number, &amp;N page count, &amp;D date, &amp;A sheet name.
        /// Write &amp;&amp; for a literal ampersand ("Sales &amp;&amp; Report"). Text is centered unless it starts with &amp;L or &amp;R.
        /// </summary>
        public string? Header { get; set; }

        /// <summary>Page footer text, with the same codes as <see cref="Header"/>. For example "Page &amp;P of &amp;N".</summary>
        public string? Footer { get; set; }

        internal bool HasPageSetup => Landscape || PaperSize != PaperSize.Default || FitToPageWidth;

        internal bool IsSet => HasPageSetup || CenterHorizontally || RepeatHeaderRows > 0 || Header != null || Footer != null;
    }

    /// <summary>Paper sizes. The numbers are Excel's paper codes.</summary>
    public enum PaperSize
    {
        /// <summary>The printer's default.</summary>
        Default = 0,
        /// <summary>US Letter, 8.5 × 11 in.</summary>
        Letter = 1,
        /// <summary>US Legal, 8.5 × 14 in.</summary>
        Legal = 5,
        /// <summary>A3, 297 × 420 mm.</summary>
        A3 = 8,
        /// <summary>A4, 210 × 297 mm.</summary>
        A4 = 9,
        /// <summary>A5, 148 × 210 mm.</summary>
        A5 = 11,
    }

    /// <summary>When <see cref="SheetOptions.AddHighlight(string, HighlightCondition, double, CellStyle)"/> applies its style.</summary>
    public enum HighlightCondition
    {
        /// <summary>Value &gt; first value.</summary>
        GreaterThan,
        /// <summary>Value ≥ first value.</summary>
        GreaterThanOrEqual,
        /// <summary>Value &lt; first value.</summary>
        LessThan,
        /// <summary>Value ≤ first value.</summary>
        LessThanOrEqual,
        /// <summary>Value = first value.</summary>
        Equal,
        /// <summary>Value ≠ first value.</summary>
        NotEqual,
        /// <summary>First value ≤ value ≤ second value.</summary>
        Between,
        /// <summary>Value outside the two values.</summary>
        NotBetween,
    }

    /// <summary>Title, author and other properties shown in File &gt; Info.</summary>
    public class DocumentProperties
    {
        /// <summary>Document title.</summary>
        public string? Title { get; set; }

        /// <summary>Subject.</summary>
        public string? Subject { get; set; }

        /// <summary>Author. Also shown as the author of cell notes.</summary>
        public string? Author { get; set; }

        /// <summary>Company.</summary>
        public string? Company { get; set; }

        /// <summary>Keywords, for example "sales, 2026".</summary>
        public string? Keywords { get; set; }

        /// <summary>Throws when a property holds a character Excel files cannot store.</summary>
        internal void Validate()
        {
            foreach (string? value in new[] { Title, Subject, Author, Company, Keywords })
            {
                if (value != null)
                {
                    XmlText.EnsureValid(value, "A document property");
                }
            }
        }
    }
}
