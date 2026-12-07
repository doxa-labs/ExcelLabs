using System.Text;

namespace Doxa.Labs.Excel.Internal
{
    /// <summary>Makes a worksheet name Excel accepts, so a bad name never corrupts the file.</summary>
    internal static class SheetNames
    {
        /// <summary>
        /// Replaces : \ / ? * [ ] and invalid XML characters with "_", trims apostrophes at both ends,
        /// cuts the name to 31 characters and falls back to "Sheet1" when nothing is left.
        /// </summary>
        public static string Sanitize(string? name, string fallback = "Sheet1")
        {
            var sb = new StringBuilder(name ?? "");
            for (int i = 0; i < sb.Length; i++)
            {
                char c = sb[i];
                bool forbidden = c == ':' || c == '\\' || c == '/' || c == '?' || c == '*' || c == '[' || c == ']';
                bool surrogatePair = char.IsHighSurrogate(c) && i + 1 < sb.Length && char.IsLowSurrogate(sb[i + 1]);
                if (surrogatePair)
                {
                    i++;
                    continue;
                }
                if (forbidden || XmlText.IndexOfInvalidChar(c.ToString()) >= 0)
                {
                    sb[i] = '_';
                }
            }

            string result = sb.ToString().Trim().Trim('\'');
            if (result.Length > ExcelLimits.MaxSheetNameLength)
            {
                int cut = ExcelLimits.MaxSheetNameLength;
                if (char.IsHighSurrogate(result[cut - 1]))
                {
                    cut--;
                }
                result = result.Substring(0, cut).TrimEnd().TrimEnd('\'');
            }

            if (result.Length == 0)
            {
                return fallback;
            }

            // Excel reserves "History" for change tracking.
            return string.Equals(result, "History", System.StringComparison.OrdinalIgnoreCase) ? result + "_" : result;
        }
    }
}
