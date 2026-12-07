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
                WritePart(zip, "xl/styles.xml", workbook.Styles.Write);

                for (int i = 0; i < workbook.Sheets.Count; i++)
                {
                    SheetModel sheet = workbook.Sheets[i];
                    WritePart(zip, $"xl/worksheets/sheet{i + 1}.xml", w => WriteSheet(w, sheet, sharedStrings));
                    if (sheet.Hyperlinks.Exists(h => !h.IsInternal) || sheet.Tables.Count > 0)
                    {
                        WritePart(zip, $"xl/worksheets/_rels/sheet{i + 1}.xml.rels", w => WriteSheetRels(w, sheet));
                    }
                    foreach (TableModel table in sheet.Tables)
                    {
                        WritePart(zip, $"xl/tables/table{table.Id}.xml", w => WriteTable(w, table));
                    }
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
            foreach (SheetModel sheet in workbook.Sheets)
            {
                foreach (TableModel table in sheet.Tables)
                {
                    w.Write($"<Override PartName=\"/xl/tables/table{table.Id}.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml\"/>");
                }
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
            w.Write("</sheets>");
            if (workbook.HasFormulas)
            {
                // no cached results are written, so Excel must calculate when it opens the file
                w.Write("<calcPr calcId=\"191029\" fullCalcOnLoad=\"1\"/>");
            }
            w.Write("</workbook>");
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

        private static void WriteSheetRels(TextWriter w, SheetModel sheet)
        {
            w.Write($"<Relationships xmlns=\"{PackageRelNs}\">");
            int id = 0;
            foreach (HyperlinkModel link in sheet.Hyperlinks)
            {
                if (link.IsInternal)
                {
                    continue;
                }
                id++;
                w.Write($"<Relationship Id=\"rId{id}\" Type=\"{RelNs}/hyperlink\" Target=\"");
                XmlText.WriteAttribute(w, link.Target);
                w.Write("\" TargetMode=\"External\"/>");
            }
            foreach (TableModel table in sheet.Tables)
            {
                id++;
                w.Write($"<Relationship Id=\"rId{id}\" Type=\"{RelNs}/table\" Target=\"../tables/table{table.Id}.xml\"/>");
            }
            w.Write("</Relationships>");
        }

        private static void WriteTable(TextWriter w, TableModel table)
        {
            TableDefinition t = table.Definition;
            w.Write($"<table xmlns=\"{MainNs}\" id=\"{table.Id}\" name=\"{table.Name}\" displayName=\"{table.Name}\" ref=\"{t.Range}\" totalsRowShown=\"0\">");
            w.Write($"<autoFilter ref=\"{t.Range}\"/>");
            w.Write($"<tableColumns count=\"{t.Columns.Count}\">");
            for (int i = 0; i < t.Columns.Count; i++)
            {
                w.Write($"<tableColumn id=\"{i + 1}\" name=\"");
                // escaped like the header cell text, so both decode to the same name
                XmlText.WriteAttribute(w, EscapeOoxmlEscapes(t.Columns[i]));
                w.Write("\"/>");
            }
            w.Write("</tableColumns>");
            w.Write("<tableStyleInfo");
            if (t.Style != null)
            {
                w.Write($" name=\"{t.Style}\"");
            }
            w.Write($" showFirstColumn=\"{Flag(t.ShowFirstColumn)}\" showLastColumn=\"{Flag(t.ShowLastColumn)}\" showRowStripes=\"{Flag(t.ShowRowStripes)}\" showColumnStripes=\"{Flag(t.ShowColumnStripes)}\"/>");
            w.Write("</table>");
        }

        private static string Flag(bool value) => value ? "1" : "0";

        private static string Num(double value) => value.ToString("R", CultureInfo.InvariantCulture);

        private static void WriteSheet(TextWriter w, SheetModel sheet, SharedStringTable sharedStrings)
        {
            w.Write($"<worksheet xmlns=\"{MainNs}\" xmlns:r=\"{RelNs}\">");
            WriteSheetViews(w, sheet);

            if (sheet.ColumnWidths.Count > 0)
            {
                w.Write("<cols>");
                foreach (var width in sheet.ColumnWidths)
                {
                    w.Write($"<col min=\"{width.Key}\" max=\"{width.Key}\" width=\"{Num(width.Value)}\" customWidth=\"1\"/>");
                }
                w.Write("</cols>");
            }

            w.Write("<sheetData>");
            var rowNumbers = new SortedSet<int>(sheet.Rows.Keys);
            rowNumbers.UnionWith(sheet.RowHeights.Keys);
            foreach (int rowNumber in rowNumbers)
            {
                w.Write("<row r=\"");
                w.Write(rowNumber.ToString(CultureInfo.InvariantCulture));
                w.Write("\"");
                if (sheet.RowHeights.TryGetValue(rowNumber, out double height))
                {
                    w.Write($" ht=\"{Num(height)}\" customHeight=\"1\"");
                }

                if (!sheet.Rows.TryGetValue(rowNumber, out var cells))
                {
                    w.Write("/>");
                    continue;
                }

                w.Write(">");
                foreach (var cell in cells)
                {
                    WriteCell(w, CellReference.Create(cell.Key, rowNumber), cell.Value, sharedStrings);
                }
                w.Write("</row>");
            }
            w.Write("</sheetData>");

            if (sheet.MergedRanges.Count > 0)
            {
                w.Write($"<mergeCells count=\"{sheet.MergedRanges.Count}\">");
                foreach (CellRange range in sheet.MergedRanges)
                {
                    w.Write($"<mergeCell ref=\"{range}\"/>");
                }
                w.Write("</mergeCells>");
            }

            if (sheet.Hyperlinks.Count > 0)
            {
                w.Write("<hyperlinks>");
                int id = 0;
                foreach (HyperlinkModel link in sheet.Hyperlinks)
                {
                    w.Write($"<hyperlink ref=\"{link.Reference}\"");
                    if (link.IsInternal)
                    {
                        w.Write(" location=\"");
                        XmlText.WriteAttribute(w, link.Target);
                        w.Write("\"");
                    }
                    else
                    {
                        w.Write($" r:id=\"rId{++id}\"");
                    }
                    w.Write("/>");
                }
                w.Write("</hyperlinks>");
            }

            if (sheet.Tables.Count > 0)
            {
                // relationship ids continue after the external hyperlinks, as in WriteSheetRels
                int id = sheet.Hyperlinks.FindAll(h => !h.IsInternal).Count;
                w.Write($"<tableParts count=\"{sheet.Tables.Count}\">");
                foreach (TableModel table in sheet.Tables)
                {
                    w.Write($"<tablePart r:id=\"rId{++id}\"/>");
                }
                w.Write("</tableParts>");
            }

            w.Write("</worksheet>");
        }

        private static void WriteSheetViews(TextWriter w, SheetModel sheet)
        {
            int rows = sheet.FreezeRows;
            int columns = sheet.FreezeColumns;
            if (rows == 0 && columns == 0)
            {
                return;
            }

            string pane = rows > 0 && columns > 0 ? "bottomRight" : rows > 0 ? "bottomLeft" : "topRight";
            string topLeft = CellReference.Create(columns + 1, rows + 1);
            w.Write("<sheetViews><sheetView workbookViewId=\"0\"><pane");
            if (columns > 0) w.Write($" xSplit=\"{columns}\"");
            if (rows > 0) w.Write($" ySplit=\"{rows}\"");
            w.Write($" topLeftCell=\"{topLeft}\" activePane=\"{pane}\" state=\"frozen\"/>");
            w.Write($"<selection pane=\"{pane}\" activeCell=\"{topLeft}\" sqref=\"{topLeft}\"/>");
            w.Write("</sheetView></sheetViews>");
        }

        private static void WriteCell(TextWriter w, string reference, CellModel cell, SharedStringTable sharedStrings)
        {
            w.Write("<c r=\"");
            w.Write(reference);
            w.Write("\"");
            if (cell.Style != 0)
            {
                w.Write(" s=\"");
                w.Write(cell.Style.ToString(CultureInfo.InvariantCulture));
                w.Write("\"");
            }

            switch (cell.Kind)
            {
                case CellKind.Number:
                    w.Write("><v>");
                    w.Write(cell.Text);
                    w.Write("</v></c>");
                    break;

                case CellKind.Empty:
                    w.Write("/>");
                    break;

                case CellKind.Boolean:
                    w.Write(" t=\"b\"><v>");
                    w.Write(cell.Text);
                    w.Write("</v></c>");
                    break;

                case CellKind.Formula:
                    w.Write("><f>");
                    XmlText.WriteText(w, cell.Text);
                    w.Write("</f></c>");
                    break;

                default:
                    w.Write(" t=\"s\"><v>");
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
