using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using Doxa.Labs.Excel.Models;

namespace Doxa.Labs.Excel.Internal
{
    /// <summary>
    /// Writes a <see cref="WorkbookModel"/> as an .xlsx package: a ZIP archive of SpreadsheetML parts.
    /// Uses only System.IO.Compression, so the library has no package dependencies.
    /// </summary>
    internal static class XlsxWriter
    {
        internal const string MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        internal const string RelNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string PackageRelNs = "http://schemas.openxmlformats.org/package/2006/relationships";

        internal static readonly Encoding Utf8 = new UTF8Encoding(false);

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
                int nextShapeBlock = 1;
                for (int i = 0; i < workbook.Sheets.Count; i++)
                {
                    SheetModel sheet = workbook.Sheets[i];
                    int number = i + 1;
                    int firstShapeBlock = nextShapeBlock;
                    nextShapeBlock += NoteShapeBlocks(sheet);
                    var rels = SheetRelationships.For(sheet, number);
                    WritePart(zip, $"xl/worksheets/sheet{number}.xml", w => WriteSheet(w, sheet, rels, sharedStrings));
                    if (rels.Items.Count > 0)
                    {
                        WritePart(zip, $"xl/worksheets/_rels/sheet{number}.xml.rels", rels.Write);
                    }
                    foreach (TableModel table in sheet.Tables)
                    {
                        WritePart(zip, $"xl/tables/table{table.Id}.xml", w => WriteTable(w, table));
                    }
                    if (sheet.Notes.Count > 0)
                    {
                        string author = workbook.Properties?.Author ?? "Author";
                        WritePart(zip, $"xl/comments{number}.xml", w => WriteComments(w, sheet, author));
                        WritePart(zip, $"xl/drawings/vmlDrawing{number}.vml", w => WriteNoteShapes(w, sheet, firstShapeBlock), xmlDeclaration: false);
                    }
                }

                WriteWorkbookParts(zip, workbook, hasSharedStrings: true);
                // Written last: the sheets fill the table.
                WritePart(zip, "xl/sharedStrings.xml", sharedStrings.Write);
            }
        }

        /// <summary>Writes every part except the sheets and the shared strings.</summary>
        internal static void WriteWorkbookParts(ZipArchive zip, WorkbookModel workbook, bool hasSharedStrings)
        {
            WritePart(zip, "[Content_Types].xml", w => WriteContentTypes(w, workbook, hasSharedStrings));
            WritePart(zip, "_rels/.rels", WriteRootRels);
            WritePart(zip, "docProps/core.xml", w => WriteCoreProperties(w, workbook.Properties));
            WritePart(zip, "docProps/app.xml", w => WriteAppProperties(w, workbook.Properties));
            WritePart(zip, "xl/workbook.xml", w => WriteWorkbook(w, workbook));
            WritePart(zip, "xl/_rels/workbook.xml.rels", w => WriteWorkbookRels(w, workbook, hasSharedStrings));
            WritePart(zip, "xl/styles.xml", workbook.Styles.Write);
        }

        internal static void WritePart(ZipArchive zip, string name, Action<TextWriter> write, bool xmlDeclaration = true)
        {
            ZipArchiveEntry entry = zip.CreateEntry(name, CompressionLevel.Optimal);
            using (var w = new StreamWriter(entry.Open(), Utf8, 64 * 1024))
            {
                if (xmlDeclaration)
                {
                    w.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n");
                }
                write(w);
            }
        }

        private static void WriteContentTypes(TextWriter w, WorkbookModel workbook, bool hasSharedStrings)
        {
            const string Sml = "application/vnd.openxmlformats-officedocument.spreadsheetml";
            w.Write("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">");
            w.Write("<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>");
            w.Write("<Default Extension=\"xml\" ContentType=\"application/xml\"/>");
            if (workbook.Sheets.Exists(s => s.Notes.Count > 0))
            {
                w.Write("<Default Extension=\"vml\" ContentType=\"application/vnd.openxmlformats-officedocument.vmlDrawing\"/>");
            }
            w.Write($"<Override PartName=\"/xl/workbook.xml\" ContentType=\"{Sml}.sheet.main+xml\"/>");
            for (int i = 0; i < workbook.Sheets.Count; i++)
            {
                SheetModel sheet = workbook.Sheets[i];
                w.Write($"<Override PartName=\"/xl/worksheets/sheet{i + 1}.xml\" ContentType=\"{Sml}.worksheet+xml\"/>");
                foreach (TableModel table in sheet.Tables)
                {
                    w.Write($"<Override PartName=\"/xl/tables/table{table.Id}.xml\" ContentType=\"{Sml}.table+xml\"/>");
                }
                if (sheet.Notes.Count > 0)
                {
                    w.Write($"<Override PartName=\"/xl/comments{i + 1}.xml\" ContentType=\"{Sml}.comments+xml\"/>");
                }
            }
            w.Write($"<Override PartName=\"/xl/styles.xml\" ContentType=\"{Sml}.styles+xml\"/>");
            if (hasSharedStrings)
            {
                w.Write($"<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"{Sml}.sharedStrings+xml\"/>");
            }
            w.Write("<Override PartName=\"/docProps/core.xml\" ContentType=\"application/vnd.openxmlformats-package.core-properties+xml\"/>");
            w.Write("<Override PartName=\"/docProps/app.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.extended-properties+xml\"/>");
            w.Write("</Types>");
        }

        private static void WriteRootRels(TextWriter w)
        {
            w.Write($"<Relationships xmlns=\"{PackageRelNs}\">");
            w.Write($"<Relationship Id=\"rId1\" Type=\"{RelNs}/officeDocument\" Target=\"xl/workbook.xml\"/>");
            w.Write($"<Relationship Id=\"rId2\" Type=\"{PackageRelNs}/metadata/core-properties\" Target=\"docProps/core.xml\"/>");
            w.Write($"<Relationship Id=\"rId3\" Type=\"{RelNs}/extended-properties\" Target=\"docProps/app.xml\"/>");
            w.Write("</Relationships>");
        }

        private static void WriteCoreProperties(TextWriter w, DocumentProperties? properties)
        {
            w.Write("<cp:coreProperties xmlns:cp=\"http://schemas.openxmlformats.org/package/2006/metadata/core-properties\""
                + " xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:dcterms=\"http://purl.org/dc/terms/\""
                + " xmlns:dcmitype=\"http://purl.org/dc/dcmitype/\" xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\">");
            WriteElement(w, "dc:title", properties?.Title);
            WriteElement(w, "dc:subject", properties?.Subject);
            WriteElement(w, "dc:creator", properties?.Author);
            WriteElement(w, "cp:keywords", properties?.Keywords);
            string now = DateTime.UtcNow.ToString("yyyy-MM-ddTHH:mm:ssZ", CultureInfo.InvariantCulture);
            w.Write($"<dcterms:created xsi:type=\"dcterms:W3CDTF\">{now}</dcterms:created>");
            w.Write($"<dcterms:modified xsi:type=\"dcterms:W3CDTF\">{now}</dcterms:modified>");
            w.Write("</cp:coreProperties>");
        }

        private static void WriteAppProperties(TextWriter w, DocumentProperties? properties)
        {
            w.Write("<Properties xmlns=\"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties\">");
            w.Write("<Application>Doxa Labs Excel.Labs</Application>");
            WriteElement(w, "Company", properties?.Company);
            w.Write("</Properties>");
        }

        private static void WriteElement(TextWriter w, string name, string? value)
        {
            if (string.IsNullOrEmpty(value))
            {
                return;
            }
            XmlText.EnsureValid(value!, $"The document property {name}");
            w.Write($"<{name}>");
            XmlText.WriteText(w, value!);
            w.Write($"</{name}>");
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

            bool definedNames = false;
            for (int i = 0; i < workbook.Sheets.Count; i++)
            {
                SheetModel sheet = workbook.Sheets[i];
                int rows = sheet.Print?.RepeatHeaderRows ?? 0;
                if (rows == 0)
                {
                    continue;
                }
                if (!definedNames)
                {
                    w.Write("<definedNames>");
                    definedNames = true;
                }
                w.Write($"<definedName name=\"_xlnm.Print_Titles\" localSheetId=\"{i}\">");
                XmlText.WriteText(w, $"'{sheet.Name.Replace("'", "''")}'!$1:${rows}");
                w.Write("</definedName>");
            }
            if (definedNames)
            {
                w.Write("</definedNames>");
            }

            if (workbook.HasFormulas)
            {
                // no cached results are written, so Excel must calculate when it opens the file
                w.Write("<calcPr calcId=\"191029\" fullCalcOnLoad=\"1\"/>");
            }
            w.Write("</workbook>");
        }

        private static void WriteWorkbookRels(TextWriter w, WorkbookModel workbook, bool hasSharedStrings)
        {
            int count = workbook.Sheets.Count;
            w.Write($"<Relationships xmlns=\"{PackageRelNs}\">");
            for (int i = 0; i < count; i++)
            {
                w.Write($"<Relationship Id=\"rId{i + 1}\" Type=\"{RelNs}/worksheet\" Target=\"worksheets/sheet{i + 1}.xml\"/>");
            }
            w.Write($"<Relationship Id=\"rId{count + 1}\" Type=\"{RelNs}/styles\" Target=\"styles.xml\"/>");
            if (hasSharedStrings)
            {
                w.Write($"<Relationship Id=\"rId{count + 2}\" Type=\"{RelNs}/sharedStrings\" Target=\"sharedStrings.xml\"/>");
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

        private static string Num(double value) => Invariant.Num(value);

        private static void WriteSheet(TextWriter w, SheetModel sheet, SheetRelationships rels, SharedStringTable sharedStrings)
        {
            WriteSheetStart(w, sheet);

            var rowNumbers = new SortedSet<int>(sheet.Rows.Keys);
            rowNumbers.UnionWith(sheet.RowHeights.Keys);
            foreach (int rowNumber in rowNumbers)
            {
                sheet.RowHeights.TryGetValue(rowNumber, out double height);
                sheet.Rows.TryGetValue(rowNumber, out var cells);
                WriteRowStart(w, rowNumber, height);
                if (cells != null)
                {
                    foreach (var cell in cells)
                    {
                        WriteCell(w, CellReference.Create(cell.Key, rowNumber), cell.Value, sharedStrings);
                    }
                }
                w.Write("</row>");
            }

            WriteSheetEnd(w, sheet, rels);
        }

        /// <summary>Everything before the first row: properties, views, columns and the opening sheetData tag.</summary>
        internal static void WriteSheetStart(TextWriter w, SheetModel sheet)
        {
            w.Write($"<worksheet xmlns=\"{MainNs}\" xmlns:r=\"{RelNs}\">");
            if (sheet.Print?.FitToPageWidth == true)
            {
                w.Write("<sheetPr><pageSetUpPr fitToPage=\"1\"/></sheetPr>");
            }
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
        }

        internal static void WriteRowStart(TextWriter w, int rowNumber, double height)
        {
            w.Write("<row r=\"");
            w.Write(rowNumber.ToString(CultureInfo.InvariantCulture));
            w.Write("\"");
            if (height > 0)
            {
                w.Write($" ht=\"{Num(height)}\" customHeight=\"1\"");
            }
            w.Write(">");
        }

        /// <summary>Everything after the last row, in the order the schema requires.</summary>
        internal static void WriteSheetEnd(TextWriter w, SheetModel sheet, SheetRelationships rels)
        {
            w.Write("</sheetData>");

            if (sheet.Protection != null)
            {
                w.Write("<sheetProtection");
                if (sheet.Protection.HashValue != null)
                {
                    w.Write($" algorithmName=\"SHA-512\" hashValue=\"{sheet.Protection.HashValue}\" saltValue=\"{sheet.Protection.SaltValue}\" spinCount=\"{SheetProtection.SpinCount}\"");
                }
                w.Write(" sheet=\"1\" objects=\"1\" scenarios=\"1\"/>");
            }

            if (sheet.MergedRanges.Count > 0)
            {
                w.Write($"<mergeCells count=\"{sheet.MergedRanges.Count}\">");
                foreach (CellRange range in sheet.MergedRanges)
                {
                    w.Write($"<mergeCell ref=\"{range}\"/>");
                }
                w.Write("</mergeCells>");
            }

            WriteConditionalFormats(w, sheet);
            WriteValidations(w, sheet);

            if (sheet.Hyperlinks.Count > 0)
            {
                w.Write("<hyperlinks>");
                int external = 0;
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
                        w.Write($" r:id=\"{rels.HyperlinkIds[external++]}\"");
                    }
                    w.Write("/>");
                }
                w.Write("</hyperlinks>");
            }

            WritePrint(w, sheet.Print);

            if (rels.NoteShapesId != null)
            {
                w.Write($"<legacyDrawing r:id=\"{rels.NoteShapesId}\"/>");
            }

            if (sheet.Tables.Count > 0)
            {
                w.Write($"<tableParts count=\"{sheet.Tables.Count}\">");
                foreach (string id in rels.TableIds)
                {
                    w.Write($"<tablePart r:id=\"{id}\"/>");
                }
                w.Write("</tableParts>");
            }

            w.Write("</worksheet>");
        }

        private static void WriteSheetViews(TextWriter w, SheetModel sheet)
        {
            int rows = sheet.FreezeRows;
            int columns = sheet.FreezeColumns;
            bool frozen = rows > 0 || columns > 0;
            if (!frozen && sheet.ShowGridLines)
            {
                return;
            }

            w.Write("<sheetViews><sheetView");
            if (!sheet.ShowGridLines)
            {
                w.Write(" showGridLines=\"0\"");
            }
            w.Write(" workbookViewId=\"0\"");
            if (!frozen)
            {
                w.Write("/></sheetViews>");
                return;
            }

            string pane = rows > 0 && columns > 0 ? "bottomRight" : rows > 0 ? "bottomLeft" : "topRight";
            string topLeft = CellReference.Create(columns + 1, rows + 1);
            w.Write("><pane");
            if (columns > 0) w.Write($" xSplit=\"{columns}\"");
            if (rows > 0) w.Write($" ySplit=\"{rows}\"");
            w.Write($" topLeftCell=\"{topLeft}\" activePane=\"{pane}\" state=\"frozen\"/>");
            w.Write($"<selection pane=\"{pane}\" activeCell=\"{topLeft}\" sqref=\"{topLeft}\"/>");
            w.Write("</sheetView></sheetViews>");
        }

        private static void WriteConditionalFormats(TextWriter w, SheetModel sheet)
        {
            int priority = 0;
            foreach (var (rule, dxf) in sheet.ConditionalRules)
            {
                priority++;
                w.Write($"<conditionalFormatting sqref=\"{rule.Range}\">");
                switch (rule)
                {
                    case DataBarRule bar:
                        w.Write($"<cfRule type=\"dataBar\" priority=\"{priority}\"><dataBar><cfvo type=\"min\"/><cfvo type=\"max\"/><color rgb=\"{bar.Color}\"/></dataBar></cfRule>");
                        break;

                    case ColorScaleRule scale:
                        w.Write($"<cfRule type=\"colorScale\" priority=\"{priority}\"><colorScale><cfvo type=\"min\"/>");
                        if (scale.Middle != null)
                        {
                            w.Write("<cfvo type=\"percentile\" val=\"50\"/>");
                        }
                        w.Write($"<cfvo type=\"max\"/><color rgb=\"{scale.Low}\"/>");
                        if (scale.Middle != null)
                        {
                            w.Write($"<color rgb=\"{scale.Middle}\"/>");
                        }
                        w.Write($"<color rgb=\"{scale.High}\"/></colorScale></cfRule>");
                        break;

                    case HighlightRule highlight:
                        w.Write($"<cfRule type=\"cellIs\" dxfId=\"{dxf}\" priority=\"{priority}\" operator=\"{highlight.Operator}\"><formula>{Num(highlight.First)}</formula>");
                        if (highlight.Second.HasValue)
                        {
                            w.Write($"<formula>{Num(highlight.Second.Value)}</formula>");
                        }
                        w.Write("</cfRule>");
                        break;
                }
                w.Write("</conditionalFormatting>");
            }
        }

        private static void WriteValidations(TextWriter w, SheetModel sheet)
        {
            if (sheet.Validations.Count == 0)
            {
                return;
            }

            w.Write($"<dataValidations count=\"{sheet.Validations.Count}\">");
            foreach (ValidationRule rule in sheet.Validations)
            {
                w.Write($"<dataValidation type=\"{rule.Type}\"");
                if (rule.Operator != null)
                {
                    w.Write($" operator=\"{rule.Operator}\"");
                }
                w.Write(" allowBlank=\"1\" showErrorMessage=\"1\"");
                if (rule.Error != null)
                {
                    w.Write(" error=\"");
                    XmlText.WriteAttribute(w, rule.Error);
                    w.Write("\"");
                }
                w.Write($" sqref=\"{rule.Range}\"><formula1>");
                XmlText.WriteText(w, rule.Formula1);
                w.Write("</formula1>");
                if (rule.Formula2 != null)
                {
                    w.Write("<formula2>");
                    XmlText.WriteText(w, rule.Formula2);
                    w.Write("</formula2>");
                }
                w.Write("</dataValidation>");
            }
            w.Write("</dataValidations>");
        }

        private static void WritePrint(TextWriter w, PrintSettings? print)
        {
            if (print == null)
            {
                return;
            }

            if (print.CenterHorizontally)
            {
                w.Write("<printOptions horizontalCentered=\"1\"/>");
            }
            w.Write("<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>");
            if (print.HasPageSetup)
            {
                w.Write("<pageSetup");
                if (print.PaperSize != PaperSize.Default)
                {
                    w.Write($" paperSize=\"{(int)print.PaperSize}\"");
                }
                if (print.FitToPageWidth)
                {
                    w.Write(" fitToWidth=\"1\" fitToHeight=\"0\"");
                }
                w.Write(print.Landscape ? " orientation=\"landscape\"/>" : " orientation=\"portrait\"/>");
            }
            if (print.Header != null || print.Footer != null)
            {
                w.Write("<headerFooter>");
                if (print.Header != null)
                {
                    w.Write("<oddHeader>");
                    XmlText.WriteText(w, HeaderFooterText(print.Header));
                    w.Write("</oddHeader>");
                }
                if (print.Footer != null)
                {
                    w.Write("<oddFooter>");
                    XmlText.WriteText(w, HeaderFooterText(print.Footer));
                    w.Write("</oddFooter>");
                }
                w.Write("</headerFooter>");
            }
        }

        /// <summary>Centers text that does not pick a section with &amp;L, &amp;C or &amp;R.</summary>
        internal static string HeaderFooterText(string text)
        {
            bool hasSection = text.StartsWith("&L", StringComparison.Ordinal) || text.StartsWith("&C", StringComparison.Ordinal) || text.StartsWith("&R", StringComparison.Ordinal);
            return hasSection ? text : "&C" + text;
        }

        private static void WriteComments(TextWriter w, SheetModel sheet, string author)
        {
            XmlText.EnsureValid(author, "The author");
            w.Write($"<comments xmlns=\"{MainNs}\"><authors><author>");
            XmlText.WriteText(w, author);
            w.Write("</author></authors><commentList>");
            foreach (NoteModel note in sheet.Notes)
            {
                w.Write($"<comment ref=\"{note.Reference}\" authorId=\"0\"><text><t xml:space=\"preserve\">");
                XmlText.WriteText(w, EscapeOoxmlEscapes(note.Text));
                w.Write("</t></text></comment>");
            }
            w.Write("</commentList></comments>");
        }

        /// <summary>The legacy VML shapes Excel uses to draw note boxes.</summary>
        /// <summary>Shape ids come in blocks of 1024; a block holds at most 1023 shapes.</summary>
        internal static int NoteShapeBlocks(SheetModel sheet) => sheet.Notes.Count == 0 ? 0 : (sheet.Notes.Count - 1) / 1023 + 1;

        private static void WriteNoteShapes(TextWriter w, SheetModel sheet, int firstBlock)
        {
            int blocks = NoteShapeBlocks(sheet);
            var blockList = new List<string>();
            for (int b = 0; b < blocks; b++)
            {
                blockList.Add((firstBlock + b).ToString(CultureInfo.InvariantCulture));
            }

            w.Write("<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">");
            w.Write($"<o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"{string.Join(",", blockList)}\"/></o:shapelayout>");
            w.Write("<v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\">");
            w.Write("<v:stroke joinstyle=\"miter\"/><v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype>");
            int index = -1;
            foreach (NoteModel note in sheet.Notes)
            {
                index++;
                int shapeId = (firstBlock + index / 1023) * 1024 + index % 1023 + 1;
                int row = note.Row - 1;
                int column = note.Column - 1;
                w.Write($"<v:shape id=\"_x0000_s{shapeId}\" type=\"#_x0000_t202\" style=\"position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:{index + 1};visibility:hidden\" fillcolor=\"#ffffe1\" o:insetmode=\"auto\">");
                w.Write("<v:fill color2=\"#ffffe1\"/><v:shadow on=\"t\" color=\"black\" obscured=\"t\"/><v:path o:connecttype=\"none\"/>");
                w.Write("<v:textbox style=\"mso-direction-alt:auto\"><div style=\"text-align:left\"></div></v:textbox>");
                w.Write("<x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/>");
                w.Write($"<x:Anchor>{column + 1}, 15, {Math.Max(row - 1, 0)}, 2, {column + 3}, 15, {Math.Max(row - 1, 0) + 4}, 16</x:Anchor>");
                w.Write($"<x:AutoFill>False</x:AutoFill><x:Row>{row}</x:Row><x:Column>{column}</x:Column></x:ClientData>");
                w.Write("</v:shape>");
            }
            w.Write("</xml>");
        }

        internal static void WriteCell(TextWriter w, string reference, CellModel cell, SharedStringTable? sharedStrings)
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
                    if (sharedStrings == null)
                    {
                        // streaming: inline strings keep memory flat
                        w.Write(XmlText.NeedsPreserve(cell.Text) ? " t=\"inlineStr\"><is><t xml:space=\"preserve\">" : " t=\"inlineStr\"><is><t>");
                        XmlText.WriteText(w, EscapeOoxmlEscapes(cell.Text));
                        w.Write("</t></is></c>");
                    }
                    else
                    {
                        w.Write(" t=\"s\"><v>");
                        w.Write(sharedStrings.IndexOf(cell.Text).ToString(CultureInfo.InvariantCulture));
                        w.Write("</v></c>");
                    }
                    break;
            }
        }

        private static readonly Regex OoxmlEscape = new Regex("_(x[0-9A-Fa-f]{4}_)", RegexOptions.CultureInvariant);

        /// <summary>
        /// Excel reads "_x0041_" in text as the character U+0041. Escape the leading underscore
        /// so a literal "_x0041_" stays as typed.
        /// </summary>
        internal static string EscapeOoxmlEscapes(string text)
        {
            return text.IndexOf("_x", StringComparison.Ordinal) < 0 ? text : OoxmlEscape.Replace(text, "_x005F_$1");
        }

        /// <summary>Stores each distinct text once. Cells point to it by index.</summary>
        internal sealed class SharedStringTable
        {
            private readonly Dictionary<string, int> _index = new Dictionary<string, int>(StringComparer.Ordinal);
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

    /// <summary>The relationships of one sheet and the ids the sheet XML refers to.</summary>
    internal sealed class SheetRelationships
    {
        private const string RelNs = XlsxWriter.RelNs;

        public List<(string Id, string Type, string Target, bool External)> Items { get; } = new List<(string, string, string, bool)>();
        public List<string> HyperlinkIds { get; } = new List<string>();
        public List<string> TableIds { get; } = new List<string>();
        public string? NoteShapesId { get; private set; }

        private string Add(string type, string target, bool external)
        {
            string id = "rId" + (Items.Count + 1);
            Items.Add((id, type, target, external));
            return id;
        }

        public static SheetRelationships For(SheetModel sheet, int sheetNumber)
        {
            var rels = new SheetRelationships();
            foreach (HyperlinkModel link in sheet.Hyperlinks)
            {
                if (!link.IsInternal)
                {
                    rels.HyperlinkIds.Add(rels.Add($"{RelNs}/hyperlink", link.Target, external: true));
                }
            }
            foreach (TableModel table in sheet.Tables)
            {
                rels.TableIds.Add(rels.Add($"{RelNs}/table", $"../tables/table{table.Id}.xml", external: false));
            }
            if (sheet.Notes.Count > 0)
            {
                rels.Add($"{RelNs}/comments", $"../comments{sheetNumber}.xml", external: false);
                rels.NoteShapesId = rels.Add($"{RelNs}/vmlDrawing", $"../drawings/vmlDrawing{sheetNumber}.vml", external: false);
            }
            return rels;
        }

        public void Write(TextWriter w)
        {
            w.Write("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
            foreach (var (id, type, target, external) in Items)
            {
                w.Write($"<Relationship Id=\"{id}\" Type=\"{type}\" Target=\"");
                XmlText.WriteAttribute(w, target);
                w.Write(external ? "\" TargetMode=\"External\"/>" : "\"/>");
            }
            w.Write("</Relationships>");
        }
    }
}
