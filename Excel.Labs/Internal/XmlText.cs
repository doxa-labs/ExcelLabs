using System;
using System.IO;

namespace Doxa.Labs.Excel.Internal
{
    /// <summary>
    /// Writes escaped XML text. The writer builds XML by hand, so every user value passes through here.
    /// </summary>
    internal static class XmlText
    {
        /// <summary>Writes element text, escaping &amp;, &lt; and &gt;.</summary>
        public static void WriteText(TextWriter w, string value) => Write(w, value, false);

        /// <summary>Writes attribute text, escaping quotes, tabs and line breaks too.</summary>
        public static void WriteAttribute(TextWriter w, string value) => Write(w, value, true);

        private static void Write(TextWriter w, string value, bool attribute)
        {
            int start = 0;
            for (int i = 0; i < value.Length; i++)
            {
                string? entity = Entity(value[i], attribute);
                if (entity != null)
                {
                    w.Write(value.Substring(start, i - start));
                    w.Write(entity);
                    start = i + 1;
                }
            }
            w.Write(start == 0 ? value : value.Substring(start));
        }

        private static string? Entity(char c, bool attribute)
        {
            switch (c)
            {
                case '&': return "&amp;";
                case '<': return "&lt;";
                case '>': return "&gt;";
                // parsers turn a raw CR into LF, so keep it as a character reference
                case (char)13: return "&#13;";
            }

            if (!attribute)
            {
                return null;
            }

            // XML parsers normalize whitespace in attribute values, so keep it as character references
            switch (c)
            {
                case '"': return "&quot;";
                case (char)10: return "&#10;";
                case (char)13: return "&#13;";
                case (char)9: return "&#9;";
                default: return null;
            }
        }

        /// <summary>Returns the index of the first character XML 1.0 does not allow, or -1.</summary>
        public static int IndexOfInvalidChar(string value)
        {
            for (int i = 0; i < value.Length; i++)
            {
                char c = value[i];
                if (char.IsHighSurrogate(c))
                {
                    if (i + 1 < value.Length && char.IsLowSurrogate(value[i + 1]))
                    {
                        i++;
                        continue;
                    }
                    return i;
                }

                bool valid = c == 9 || c == 10 || c == 13
                    || (c >= 0x20 && c <= 0xD7FF)
                    || (c >= 0xE000 && c <= 0xFFFD);
                if (!valid)
                {
                    return i;
                }
            }
            return -1;
        }

        /// <summary>Returns the text without characters XML 1.0 does not allow.</summary>
        public static string RemoveInvalid(string value)
        {
            if (IndexOfInvalidChar(value) < 0)
            {
                return value;
            }
            var sb = new System.Text.StringBuilder(value.Length);
            for (int i = 0; i < value.Length; i++)
            {
                char c = value[i];
                if (char.IsHighSurrogate(c) && i + 1 < value.Length && char.IsLowSurrogate(value[i + 1]))
                {
                    sb.Append(c).Append(value[++i]);
                }
                else if (IndexOfInvalidChar(c.ToString()) < 0)
                {
                    sb.Append(c);
                }
            }
            return sb.ToString();
        }

        /// <summary>True when the text needs xml:space="preserve" to keep its outer whitespace.</summary>
        public static bool NeedsPreserve(string value)
        {
            return value.Length > 0 && (char.IsWhiteSpace(value[0]) || char.IsWhiteSpace(value[value.Length - 1]));
        }

        /// <summary>Throws when the text holds a character that XML 1.0 does not allow.</summary>
        public static void EnsureValid(string value, string what)
        {
            int bad = IndexOfInvalidChar(value);
            if (bad >= 0)
            {
                throw new ArgumentException(
                    $"{what} contains a character that is not allowed in Excel files (U+{(int)value[bad]:X4} at position {bad}). " +
                    "Use SaveFileWithCleanXmlText or ExcelLabs.CleanTextForXml to remove it.");
            }
        }
    }
}
