using System;
using System.Globalization;

namespace Doxa.Labs.Excel.Internal
{
    /// <summary>
    /// Estimates how many characters Excel shows for a value. Used only for column auto-fit,
    /// so close is good enough: Excel renders the real text.
    /// </summary>
    internal static class DisplayLength
    {
        /// <summary>The longest line of a text.</summary>
        public static int OfText(string text)
        {
            int longest = 0;
            int current = 0;
            foreach (char c in text)
            {
                if (c == '\n')
                {
                    longest = Math.Max(longest, current);
                    current = 0;
                }
                else if (c != '\r')
                {
                    current++;
                }
            }
            return Math.Max(longest, current);
        }

        /// <summary>
        /// The length of a number as shown with its format: "0.1137" with "0.0%" shows "11.4%".
        /// Without a format Excel's General shows at most 11 characters.
        /// </summary>
        public static int OfNumber(string invariant, string? format)
        {
            if (!double.TryParse(invariant, NumberStyles.Float, CultureInfo.InvariantCulture, out double value))
            {
                return invariant.Length;
            }

            if (string.IsNullOrEmpty(format))
            {
                return Math.Min(invariant.Length, 11);
            }

            // only the positive section matters for an estimate
            string section = format!.Split(';')[0];

            int exponent = section.IndexOfAny(new[] { 'E', 'e' });
            if (exponent > 0 && exponent + 1 < section.Length && (section[exponent + 1] == '+' || section[exponent + 1] == '-'))
            {
                // scientific: mantissa as formatted, then "E+" and the exponent digits
                int exponentDigits = 0;
                for (int i = exponent + 2; i < section.Length && (section[i] == '0' || section[i] == '#'); i++)
                {
                    exponentDigits++;
                }
                double magnitude = Math.Abs(value);
                int power = magnitude > 0 ? (int)Math.Abs(Math.Floor(Math.Log10(magnitude))) : 0;
                int powerDigits = power.ToString(CultureInfo.InvariantCulture).Length;
                return OfNumber("1", section.Substring(0, exponent)) + (value < 0 ? 1 : 0) + 2 + Math.Max(exponentDigits, powerDigits);
            }

            if (IsDateFormat(section))
            {
                // dates show about as many characters as the format has; long names add some
                string visible = section.Replace("\"", "").Replace("\\", "");
                int names = (visible.IndexOf("mmmm", StringComparison.OrdinalIgnoreCase) >= 0 ? 5 : 0)
                    + (visible.IndexOf("dddd", StringComparison.OrdinalIgnoreCase) >= 0 ? 5 : 0);
                return StripBrackets(visible).Length + names;
            }
            int extra = 0;
            bool inQuotes = false;
            bool thousands = false;
            int decimals = 0;
            bool afterPoint = false;
            bool percent = false;

            for (int i = 0; i < section.Length; i++)
            {
                char c = section[i];
                if (c == '"')
                {
                    inQuotes = !inQuotes;
                    continue;
                }
                if (inQuotes)
                {
                    extra++;
                    continue;
                }
                switch (c)
                {
                    case '[':
                        // [Red], [$€-x-euro2]: count only the currency text after '$'
                        int end = section.IndexOf(']', i);
                        if (end < 0) { end = section.Length - 1; }
                        int dollar = section.IndexOf('$', i);
                        if (dollar >= 0 && dollar < end)
                        {
                            int dash = section.IndexOf('-', dollar);
                            extra += (dash >= 0 && dash < end ? dash : end) - dollar - 1;
                        }
                        i = end;
                        break;
                    case '\\':
                        extra++;
                        i++;
                        break;
                    case '.':
                        afterPoint = true;
                        break;
                    case ',':
                        thousands = true;
                        break;
                    case '%':
                        percent = true;
                        extra++;
                        break;
                    case '0':
                    case '#':
                    case '?':
                        if (afterPoint) decimals++;
                        break;
                    case ' ':
                    case '-':
                    case '(':
                    case ')':
                    case '/':
                    case ':':
                        extra++;
                        break;
                    default:
                        // date and time letters (d, m, y, h, s) and literals: one character each
                        extra++;
                        break;
                }
            }

            if (percent)
            {
                value *= 100;
            }

            double whole = Math.Floor(Math.Abs(value));
            if (double.IsInfinity(whole) || whole >= 1e15)
            {
                return 16 + extra;
            }
            int digits = whole < 1 ? 1 : (int)Math.Floor(Math.Log10(whole)) + 1;
            int separators = thousands ? (digits - 1) / 3 : 0;
            int sign = value < 0 ? 1 : 0;
            return sign + digits + separators + (decimals > 0 ? decimals + 1 : 0) + extra;
        }

        /// <summary>True when the format has date or time letters outside quotes and brackets.</summary>
        internal static bool IsDateFormat(string section)
        {
            bool inQuotes = false;
            bool inBrackets = false;
            for (int i = 0; i < section.Length; i++)
            {
                char c = section[i];
                if (c == '"') { inQuotes = !inQuotes; continue; }
                if (inQuotes) continue;
                if (c == '\\') { i++; continue; }
                if (c == '[') { inBrackets = true; continue; }
                if (c == ']') { inBrackets = false; continue; }
                if (!inBrackets && "dmyhsDMYHS".IndexOf(c) >= 0) return true;
            }
            return false;
        }

        private static string StripBrackets(string text)
        {
            var sb = new System.Text.StringBuilder(text.Length);
            bool inBrackets = false;
            foreach (char c in text)
            {
                if (c == '[') { inBrackets = true; continue; }
                if (c == ']') { inBrackets = false; continue; }
                if (!inBrackets) sb.Append(c);
            }
            return sb.ToString();
        }
    }
}
