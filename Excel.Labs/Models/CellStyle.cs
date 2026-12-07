namespace Doxa.Labs.Excel.Models
{
    /// <summary>
    /// How a cell looks: font, colors, border, alignment and number format.
    /// The same settings are stored once in the file, however many cells use them.
    /// </summary>
    public class CellStyle
    {
        /// <summary>Bold text.</summary>
        public bool Bold { get; set; }

        /// <summary>Italic text.</summary>
        public bool Italic { get; set; }

        /// <summary>Single underline.</summary>
        public bool Underline { get; set; }

        /// <summary>Strikethrough text.</summary>
        public bool Strikethrough { get; set; }

        /// <summary>Font name such as "Arial". Null keeps the default, Calibri.</summary>
        public string? FontName { get; set; }

        /// <summary>Font size in points. Null keeps the default, 11.</summary>
        public double? FontSize { get; set; }

        /// <summary>Text color as hex: "#C00000", "C00000" or "FFC00000".</summary>
        public string? FontColor { get; set; }

        /// <summary>Background color as hex: "#DDEBF7", "DDEBF7" or "FFDDEBF7".</summary>
        public string? FillColor { get; set; }

        /// <summary>Border line on all four sides.</summary>
        public BorderLine Border { get; set; }

        /// <summary>Border color as hex. Null means black.</summary>
        public string? BorderColor { get; set; }

        /// <summary>Horizontal alignment.</summary>
        public HorizontalAlign HorizontalAlign { get; set; }

        /// <summary>Vertical alignment.</summary>
        public VerticalAlign VerticalAlign { get; set; }

        /// <summary>Wrap long text onto several lines.</summary>
        public bool WrapText { get; set; }

        /// <summary>
        /// Excel number format such as "#,##0.00", "0%", "dd.mm.yyyy" or "[$€-x-euro2] #,##0.00".
        /// It changes how numbers look, not their value.
        /// </summary>
        public string? NumberFormat { get; set; }

        /// <summary>
        /// False keeps the cell editable when the sheet is protected with <see cref="SheetOptions.Protect"/>.
        /// Default true, as in Excel. Has no effect on unprotected sheets.
        /// </summary>
        public bool Locked { get; set; } = true;
    }

    /// <summary>Border line style.</summary>
    public enum BorderLine
    {
        /// <summary>No border.</summary>
        None,
        /// <summary>Thin line.</summary>
        Thin,
        /// <summary>Medium line.</summary>
        Medium,
        /// <summary>Thick line.</summary>
        Thick,
        /// <summary>Dashed line.</summary>
        Dashed,
        /// <summary>Dotted line.</summary>
        Dotted,
        /// <summary>Double line.</summary>
        Double,
    }

    /// <summary>Horizontal alignment.</summary>
    public enum HorizontalAlign
    {
        /// <summary>Excel's default: text left, numbers right.</summary>
        Default,
        /// <summary>Left.</summary>
        Left,
        /// <summary>Center.</summary>
        Center,
        /// <summary>Right.</summary>
        Right,
        /// <summary>Justify.</summary>
        Justify,
    }

    /// <summary>Vertical alignment.</summary>
    public enum VerticalAlign
    {
        /// <summary>Excel's default: bottom.</summary>
        Default,
        /// <summary>Top.</summary>
        Top,
        /// <summary>Center.</summary>
        Center,
        /// <summary>Bottom.</summary>
        Bottom,
    }
}
