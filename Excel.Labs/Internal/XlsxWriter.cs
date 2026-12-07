using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;

namespace Doxa.Labs.Excel.Internal
{
    /// <summary>
    /// Writes a <see cref="WorkbookModel"/> as an .xlsx package: a ZIP archive of SpreadsheetML parts.
    /// Uses only System.IO.Compression, so the library has no package dependencies.
    /// </summary>
    internal static class XlsxWriter
    {
        private const string MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private const string RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string PackageRelNs = "http://schemas.openxmlformats.org/package/2006/relationships";

        private static readonly Encoding Utf8 = new UTF8Encoding(false);

        /// <summary>Writes the package to a stream. The stream stays open.</summary>
        public static void Write(Stream output, WorkbookModel workbook)
        {
            if (!output.CanSeek)
            {
                // ZipArchive writes data descriptors on non-seekable streams. Buffer to keep the archive plain.
                using (var buffer = new MemoryStream())
                {
                    Write(buffer, workbook);
                    buffer.Position = 0;
                    buffer.CopyTo(output);
                }
                return;
            }

            var sharedStrings = new SharedStringTable();

            using (var zip = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true))
            {
                WritePart(zip, "[Content_Types].xml", w => WriteContentTypes(w, workbook));
                WritePart(zip, "_rels/.rels", WriteRootRels);
                WritePart(zip, "xl/workbook.xml", w => WriteWorkbook(w, workbook));
                WritePart(zip, "xl/_rels/workbook.xml.rels", w => WriteWorkbookRels(w, workbook));
                WritePart(zip, "xl/styles.xml", WriteStyles);

                for (int i = 0; i < workbook.Sheets.Count; i++)
                {
                    SheetModel sheet = workbook.Sheets[i];
                    WritePart(zip, $"xl/worksheets/sheet{i + 1}.xml", w => WriteSheet(w, sheet, sharedStrings));
                }

                // Written last: the sheets fill the table.
                WritePart(zip, "xl/sharedStrings.xml", sharedStrings.Write);
            }
        }

        private static void WritePart(ZipArchive zip, string name, System.Action<TextWriter> write)
        {
            ZipArchiveEntry entry = zip.CreateEntry(name, CompressionLevel.Optimal);
            using (var w = new StreamWriter(entry.Open(), Utf8, 64 * 1024))
            {
                w.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n");
                write(w);
            }
        }

        private static void WriteContentTypes(TextWriter w, WorkbookModel workbook)
        {
            w.Write("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">");
            w.Write("<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>");
            w.Write("<Default Extension=\"xml\" ContentType=\"application/xml\"/>");
            w.Write("<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>");
            for (int i = 0; i < workbook.Sheets.Count; i++)
            {
                w.Write($"<Override PartName=\"/xl/worksheets/sheet{i + 1}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>");
            }
            w.Write("<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>");
            w.Write("<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>");
            w.Write("</Types>");
        }

        private static void WriteRootRels(TextWriter w)
        {
            w.Write($"<Relationships xmlns=\"{PackageRelNs}\">");
            w.Write($"<Relationship Id=\"rId1\" Type=\"{RelNs}/officeDocument\" Target=\"xl/workbook.xml\"/>");
            w.Write("</Relationships>");
        }

        private static void WriteWorkbook(TextWriter w, WorkbookModel workbook)
        {
            w.Write($"<workbook xmlns=\"{MainNs}\" xmlns:r=\"{RelNs}\"><sheets>");
            for (int i = 0; i < workbook.Sheets.Count; i++)
            {
                w.Write("<sheet name=\"");
                XmlText.WriteAttribute(w, workbook.Sheets[i].Name);
                w.Write($"\" sheetId=\"{i + 1}\" r:id=\"rId{i + 1}\"/>");
            }
            w.Write("</sheets></workbook>");
        }

        private static void WriteWorkbookRels(TextWriter w, WorkbookModel workbook)
        {
            int count = workbook.Sheets.Count;
            w.Write($"<Relationships xmlns=\"{PackageRelNs}\">");
            for (int i = 0; i < count; i++)
            {
                w.Write($"<Relationship Id=\"rId{i + 1}\" Type=\"{RelNs}/worksheet\" Target=\"worksheets/sheet{i + 1}.xml\"/>");
            }
            w.Write($"<Relationship Id=\"rId{count + 1}\" Type=\"{RelNs}/styles\" Target=\"styles.xml\"/>");
            w.Write($"<Relationship Id=\"rId{count + 2}\" Type=\"{RelNs}/sharedStrings\" Target=\"sharedStrings.xml\"/>");
            w.Write("</Relationships>");
        }

        private static void WriteStyles(TextWriter w)
        {
            w.Write($"<styleSheet xmlns=\"{MainNs}\">");
            w.Write("<fonts count=\"1\"><font><sz val=\"11\"/><name val=\"Calibri\"/><family val=\"2\"/></font></fonts>");
            w.Write("<fills count=\"2\"><fill><patternFill patternType=\"none\"/></fill><fill><patternFill patternType=\"gray125\"/></fill></fills>");
            w.Write("<borders count=\"1\"><border><left/><right/><top/><bottom/><diagonal/></border></borders>");
            w.Write("<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>");
            w.Write("<cellXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\" xfId=\"0\"/></cellXfs>");
            w.Write("<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>");
            w.Write("</styleSheet>");
        }

        private static void WriteSheet(TextWriter w, SheetModel sheet, SharedStringTable sharedStrings)
        {
            w.Write($"<worksheet xmlns=\"{MainNs}\" xmlns:r=\"{RelNs}\"><sheetData>");
            foreach (var row in sheet.Rows)
            {
                w.Write("<row r=\"");
                w.Write(row.Key.ToString(CultureInfo.InvariantCulture));
                w.Write("\">");
                foreach (var cell in row.Value)
                {
                    WriteCell(w, CellReference.Create(cell.Key, row.Key), cell.Value, sharedStrings);
                }
                w.Write("</row>");
            }
            w.Write("</sheetData></worksheet>");
        }

        private static void WriteCell(TextWriter w, string reference, CellModel cell, SharedStringTable sharedStrings)
        {
            w.Write("<c r=\"");
            w.Write(reference);
            switch (cell.Kind)
            {
                case CellKind.Number:
                    w.Write("\"><v>");
                    w.Write(cell.Text);
                    w.Write("</v></c>");
                    break;

                default:
                    w.Write("\" t=\"s\"><v>");
                    w.Write(sharedStrings.IndexOf(cell.Text).ToString(CultureInfo.InvariantCulture));
                    w.Write("</v></c>");
                    break;
            }
        }

        private static readonly System.Text.RegularExpressions.Regex OoxmlEscape =
            new System.Text.RegularExpressions.Regex("_(x[0-9A-Fa-f]{4}_)", System.Text.RegularExpressions.RegexOptions.CultureInvariant);

        /// <summary>
        /// Excel reads "_x0041_" in text as the character U+0041. Escape the leading underscore
        /// so a literal "_x0041_" stays as typed.
        /// </summary>
        private static string EscapeOoxmlEscapes(string text)
        {
            return text.IndexOf("_x", System.StringComparison.Ordinal) < 0 ? text : OoxmlEscape.Replace(text, "_x005F_$1");
        }

        /// <summary>Stores each distinct text once. Cells point to it by index.</summary>
        private sealed class SharedStringTable
        {
            private readonly Dictionary<string, int> _index = new Dictionary<string, int>(System.StringComparer.Ordinal);
            private readonly List<string> _items = new List<string>();
            private int _references;

            public int IndexOf(string text)
            {
                _references++;
                if (!_index.TryGetValue(text, out int index))
                {
                    index = _items.Count;
                    _index.Add(text, index);
                    _items.Add(text);
                }
                return index;
            }

            public void Write(TextWriter w)
            {
                w.Write($"<sst xmlns=\"{MainNs}\" count=\"{_references}\" uniqueCount=\"{_items.Count}\">");
                foreach (string item in _items)
                {
                    w.Write(XmlText.NeedsPreserve(item) ? "<si><t xml:space=\"preserve\">" : "<si><t>");
                    XmlText.WriteText(w, EscapeOoxmlEscapes(item));
                    w.Write("</t></si>");
                }
                w.Write("</sst>");
            }
        }
    }
}
