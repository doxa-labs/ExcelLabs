using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text.RegularExpressions;
using Doxa.Labs.Excel.Models;

namespace Doxa.Labs.Excel.Internal
{
    /// <summary>
    /// Collects the styles used in a workbook and writes styles.xml.
    /// Fonts, fills, borders, number formats and cell formats are each stored once.
    /// </summary>
    internal sealed class StyleTable
    {
        public const string DefaultFontName = "Calibri";
        public const double DefaultFontSize = 11;

        /// <summary>Excel's limit on cell formats per workbook.</summary>
        public const int MaxCellFormats = 64000;

        private readonly IndexedSet _fonts = new IndexedSet();
        private readonly IndexedSet _fills = new IndexedSet();
        private readonly IndexedSet _borders = new IndexedSet();
        private readonly IndexedSet _cellFormats = new IndexedSet();
        private readonly Dictionary<string, int> _numberFormats = new Dictionary<string, int>(StringComparer.Ordinal);

        // Font size, bold and number format of each registered cell format, for column auto-fit.
        private readonly List<(double Size, bool Bold, string? NumberFormat, bool WrapText)> _fontOfFormat = new List<(double, bool, string?, bool)>();

        public StyleTable()
        {
            _fonts.Add(FontXml(new CellStyle()));
            _fills.Add("<fill><patternFill patternType=\"none\"/></fill>");
            _fills.Add("<fill><patternFill patternType=\"gray125\"/></fill>");
            _borders.Add("<border><left/><right/><top/><bottom/><diagonal/></border>");
            _cellFormats.Add("<xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/>");
            _fontOfFormat.Add((DefaultFontSize, false, null, false));
        }

        /// <summary>Returns the cell format index for a style. Null means the default format, 0.</summary>
        public int Register(CellStyle? style) => Register(style, null);

        /// <summary>
        /// Returns the cell format index for a style. When the style sets no number format, the fallback is used:
        /// dates get a date format without the caller building a style.
        /// </summary>
        public int Register(CellStyle? style, NumberFormats.Default? fallback)
        {
            bool useFallback = fallback != null && string.IsNullOrEmpty(style?.NumberFormat);
            if (style == null && !useFallback)
            {
                return 0;
            }
            style ??= new CellStyle();

            int font = _fonts.Add(FontXml(style));
            int fill = style.FillColor == null ? 0 : _fills.Add(
                $"<fill><patternFill patternType=\"solid\"><fgColor rgb=\"{Color(style.FillColor, nameof(style.FillColor))}\"/><bgColor indexed=\"64\"/></patternFill></fill>");
            int border = style.Border == BorderLine.None ? 0 : _borders.Add(BorderXml(style));
            int numberFormat = useFallback
                ? (fallback!.BuiltInId ?? NumberFormatId(fallback.Code))
                : NumberFormatId(style.NumberFormat);
            string? estimateFormat = useFallback ? fallback!.Estimate : style.NumberFormat;
            string alignment = AlignmentXml(style);
            string protection = style.Locked ? "" : "<protection locked=\"0\"/>";
            string children = alignment + protection;

            string xf = $"<xf numFmtId=\"{numberFormat}\" fontId=\"{font}\" fillId=\"{fill}\" borderId=\"{border}\" xfId=\"0\""
                + (numberFormat != 0 ? " applyNumberFormat=\"1\"" : "")
                + (font != 0 ? " applyFont=\"1\"" : "")
                + (fill != 0 ? " applyFill=\"1\"" : "")
                + (border != 0 ? " applyBorder=\"1\"" : "")
                + (alignment.Length > 0 ? " applyAlignment=\"1\"" : "")
                + (protection.Length > 0 ? " applyProtection=\"1\"" : "")
                + (children.Length > 0 ? ">" + children + "</xf>" : "/>");

            int index = _cellFormats.Add(xf);
            if (index >= MaxCellFormats)
            {
                throw new InvalidOperationException(
                    $"The workbook uses more than {MaxCellFormats} different cell styles, the Excel limit. Reuse CellStyle objects for cells that look the same.");
            }
            if (index == _fontOfFormat.Count)
            {
                _fontOfFormat.Add((style.FontSize ?? DefaultFontSize, style.Bold, numberFormat == 0 ? null : estimateFormat, style.WrapText));
            }
            return index;
        }

        /// <summary>Font size, bold, number format and wrapping of a registered cell format.</summary>
        public (double Size, bool Bold, string? NumberFormat, bool WrapText) FontOf(int cellFormat) => _fontOfFormat[cellFormat];

        public void Write(TextWriter w)
        {
            w.Write("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
            if (_numberFormats.Count > 0)
            {
                w.Write($"<numFmts count=\"{_numberFormats.Count}\">");
                foreach (var format in _numberFormats)
                {
                    w.Write($"<numFmt numFmtId=\"{format.Value}\" formatCode=\"");
                    XmlText.WriteAttribute(w, format.Key);
                    w.Write("\"/>");
                }
                w.Write("</numFmts>");
            }
            _fonts.Write(w, "fonts");
            _fills.Write(w, "fills");
            _borders.Write(w, "borders");
            w.Write("<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>");
            _cellFormats.Write(w, "cellXfs");
            w.Write("<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>");
            if (_differentialFormats.Count > 0)
            {
                _differentialFormats.Write(w, "dxfs");
            }
            w.Write("</styleSheet>");
        }

        private readonly IndexedSet _differentialFormats = new IndexedSet();

        /// <summary>
        /// Registers the look a conditional format applies (a "dxf"): font style and color, fill and border.
        /// Font name, size, alignment and number format are not part of it.
        /// </summary>
        public int RegisterDifferential(CellStyle style)
        {
            var w = new StringWriter(CultureInfo.InvariantCulture);
            w.Write("<dxf>");
            bool font = style.Bold || style.Italic || style.Underline || style.Strikethrough || style.FontColor != null;
            if (font)
            {
                w.Write("<font>");
                if (style.Bold) w.Write("<b/>");
                if (style.Italic) w.Write("<i/>");
                if (style.Strikethrough) w.Write("<strike/>");
                if (style.Underline) w.Write("<u/>");
                if (style.FontColor != null) w.Write($"<color rgb=\"{Color(style.FontColor, nameof(style.FontColor))}\"/>");
                w.Write("</font>");
            }
            if (style.FillColor != null)
            {
                // in a dxf the solid fill color is the background color
                w.Write($"<fill><patternFill patternType=\"solid\"><bgColor rgb=\"{Color(style.FillColor, nameof(style.FillColor))}\"/></patternFill></fill>");
            }
            if (style.Border != BorderLine.None)
            {
                string border = BorderXml(style);
                w.Write(border.Replace("<diagonal/>", ""));
            }
            w.Write("</dxf>");
            return _differentialFormats.Add(w.ToString());
        }

        private static string FontXml(CellStyle style)
        {
            double size = style.FontSize ?? DefaultFontSize;
            if (double.IsNaN(size) || size < 1 || size > 409)
            {
                throw new ArgumentOutOfRangeException(nameof(style.FontSize), "Font size must be between 1 and 409.");
            }

            var w = new StringWriter(CultureInfo.InvariantCulture);
            w.Write("<font>");
            if (style.Bold) w.Write("<b/>");
            if (style.Italic) w.Write("<i/>");
            if (style.Strikethrough) w.Write("<strike/>");
            if (style.Underline) w.Write("<u/>");
            w.Write($"<sz val=\"{size.ToString("R", CultureInfo.InvariantCulture)}\"/>");
            if (style.FontColor != null)
            {
                w.Write($"<color rgb=\"{Color(style.FontColor, nameof(style.FontColor))}\"/>");
            }

            string name = string.IsNullOrWhiteSpace(style.FontName) ? DefaultFontName : style.FontName!.Trim();
            if (name.Length > 31)
            {
                throw new ArgumentException($"Font name '{name}' is longer than 31 characters.", nameof(style.FontName));
            }
            XmlText.EnsureValid(name, "The font name");
            w.Write("<name val=\"");
            XmlText.WriteAttribute(w, name);
            w.Write("\"/><family val=\"2\"/></font>");
            return w.ToString();
        }

        private static string BorderXml(CellStyle style)
        {
            string line = style.Border switch
            {
                BorderLine.Thin => "thin",
                BorderLine.Medium => "medium",
                BorderLine.Thick => "thick",
                BorderLine.Dashed => "dashed",
                BorderLine.Dotted => "dotted",
                BorderLine.Double => "double",
                _ => throw new ArgumentOutOfRangeException(nameof(style.Border)),
            };
            string color = $"<color rgb=\"{(style.BorderColor == null ? "FF000000" : Color(style.BorderColor, nameof(style.BorderColor)))}\"/>";
            string side(string name) => $"<{name} style=\"{line}\">{color}</{name}>";
            return "<border>" + side("left") + side("right") + side("top") + side("bottom") + "<diagonal/></border>";
        }

        private static string AlignmentXml(CellStyle style)
        {
            string horizontal = style.HorizontalAlign switch
            {
                HorizontalAlign.Default => "",
                HorizontalAlign.Left => " horizontal=\"left\"",
                HorizontalAlign.Center => " horizontal=\"center\"",
                HorizontalAlign.Right => " horizontal=\"right\"",
                HorizontalAlign.Justify => " horizontal=\"justify\"",
                _ => throw new ArgumentOutOfRangeException(nameof(style.HorizontalAlign)),
            };
            string vertical = style.VerticalAlign switch
            {
                VerticalAlign.Default => "",
                VerticalAlign.Top => " vertical=\"top\"",
                VerticalAlign.Center => " vertical=\"center\"",
                VerticalAlign.Bottom => " vertical=\"bottom\"",
                _ => throw new ArgumentOutOfRangeException(nameof(style.VerticalAlign)),
            };
            string wrap = style.WrapText ? " wrapText=\"1\"" : "";
            string attributes = horizontal + vertical + wrap;
            return attributes.Length == 0 ? "" : "<alignment" + attributes + "/>";
        }

        private int NumberFormatId(string? code)
        {
            if (string.IsNullOrEmpty(code) || code == "General")
            {
                return 0;
            }
            if (code!.Length > 255)
            {
                throw new ArgumentException("A number format can have at most 255 characters.", nameof(CellStyle.NumberFormat));
            }
            XmlText.EnsureValid(code, "The number format");

            if (!_numberFormats.TryGetValue(code, out int id))
            {
                // ids below 164 are Excel's built-in formats
                id = 164 + _numberFormats.Count;
                _numberFormats.Add(code, id);
            }
            return id;
        }

        private static readonly Regex Hex = new Regex("^#?([0-9A-Fa-f]{6}|[0-9A-Fa-f]{8})$", RegexOptions.CultureInvariant);

        /// <summary>"#C00000", "C00000" or "FFC00000" → "FFC00000".</summary>
        internal static string Color(string value, string property)
        {
            Match m = Hex.Match(value?.Trim() ?? "");
            if (!m.Success)
            {
                throw new ArgumentException($"{property} '{value}' is not a hex color. Use \"#RRGGBB\", for example \"#C00000\".", property);
            }
            string hex = m.Groups[1].Value.ToUpperInvariant();
            return hex.Length == 6 ? "FF" + hex : hex;
        }

        /// <summary>A list of XML fragments where each distinct fragment gets one index.</summary>
        private sealed class IndexedSet
        {
            private readonly Dictionary<string, int> _index = new Dictionary<string, int>(StringComparer.Ordinal);
            private readonly List<string> _items = new List<string>();

            public int Count => _items.Count;

            public int Add(string xml)
            {
                if (!_index.TryGetValue(xml, out int index))
                {
                    index = _items.Count;
                    _index.Add(xml, index);
                    _items.Add(xml);
                }
                return index;
            }

            public void Write(TextWriter w, string element)
            {
                w.Write($"<{element} count=\"{_items.Count}\">");
                foreach (string item in _items)
                {
                    w.Write(item);
                }
                w.Write($"</{element}>");
            }
        }
    }
}
