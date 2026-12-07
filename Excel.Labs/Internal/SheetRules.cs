using System;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using Doxa.Labs.Excel.Models;

namespace Doxa.Labs.Excel.Internal
{
    /// <summary>A conditional format on a range.</summary>
    internal abstract class ConditionalRule
    {
        protected ConditionalRule(CellRange range)
        {
            Range = range;
        }

        public CellRange Range { get; }
    }

    internal sealed class DataBarRule : ConditionalRule
    {
        public DataBarRule(CellRange range, string color) : base(range)
        {
            Color = color;
        }

        public string Color { get; }
    }

    internal sealed class ColorScaleRule : ConditionalRule
    {
        public ColorScaleRule(CellRange range, string low, string? middle, string high) : base(range)
        {
            Low = low;
            Middle = middle;
            High = high;
        }

        public string Low { get; }
        public string? Middle { get; }
        public string High { get; }
    }

    internal sealed class HighlightRule : ConditionalRule
    {
        public HighlightRule(CellRange range, HighlightCondition condition, double first, double? second, CellStyle style) : base(range)
        {
            Condition = condition;
            First = first;
            Second = second;
            Style = style;
        }

        public HighlightCondition Condition { get; }
        public double First { get; }
        public double? Second { get; }
        public CellStyle Style { get; }

        public string Operator => Condition switch
        {
            HighlightCondition.GreaterThan => "greaterThan",
            HighlightCondition.GreaterThanOrEqual => "greaterThanOrEqual",
            HighlightCondition.LessThan => "lessThan",
            HighlightCondition.LessThanOrEqual => "lessThanOrEqual",
            HighlightCondition.Equal => "equal",
            HighlightCondition.NotEqual => "notEqual",
            HighlightCondition.Between => "between",
            HighlightCondition.NotBetween => "notBetween",
            _ => throw new ArgumentOutOfRangeException(nameof(Condition)),
        };
    }

    /// <summary>A data validation (dropdown list or number range) on a range.</summary>
    internal sealed class ValidationRule
    {
        public ValidationRule(CellRange range, string type, string? op, string formula1, string? formula2, string? error)
        {
            Range = range;
            Type = type;
            Operator = op;
            Formula1 = formula1;
            Formula2 = formula2;
            Error = error;
        }

        public CellRange Range { get; }
        public string Type { get; }
        public string? Operator { get; }
        public string Formula1 { get; }
        public string? Formula2 { get; }
        public string? Error { get; }
    }

    /// <summary>Sheet protection, with the password stored as a salted SHA-512 hash as Excel does.</summary>
    internal sealed class SheetProtection
    {
        public const int SpinCount = 100000;

        private SheetProtection(string? hash, string? salt)
        {
            HashValue = hash;
            SaltValue = salt;
        }

        public string? HashValue { get; }
        public string? SaltValue { get; }

        public static SheetProtection Create(string? password)
        {
            if (string.IsNullOrEmpty(password))
            {
                return new SheetProtection(null, null);
            }
            if (password!.Length > 255)
            {
                throw new ArgumentException("A sheet password can have at most 255 characters.", nameof(password));
            }

            var salt = new byte[16];
            using (var random = RandomNumberGenerator.Create())
            {
                random.GetBytes(salt);
            }
            return new SheetProtection(Convert.ToBase64String(Hash(password, salt, SpinCount)), Convert.ToBase64String(salt));
        }

        /// <summary>ECMA-376 password hash: H0 = SHA512(salt + UTF-16LE password), Hn = SHA512(Hn-1 + n as 4-byte LE).</summary>
        internal static byte[] Hash(string password, byte[] salt, int spinCount)
        {
            using (SHA512 sha = SHA512.Create())
            {
                byte[] passwordBytes = Encoding.Unicode.GetBytes(password);
                var first = new byte[salt.Length + passwordBytes.Length];
                Buffer.BlockCopy(salt, 0, first, 0, salt.Length);
                Buffer.BlockCopy(passwordBytes, 0, first, salt.Length, passwordBytes.Length);
                byte[] hash = sha.ComputeHash(first);

                var buffer = new byte[hash.Length + 4];
                for (int i = 0; i < spinCount; i++)
                {
                    Buffer.BlockCopy(hash, 0, buffer, 0, hash.Length);
                    buffer[hash.Length] = (byte)i;
                    buffer[hash.Length + 1] = (byte)(i >> 8);
                    buffer[hash.Length + 2] = (byte)(i >> 16);
                    buffer[hash.Length + 3] = (byte)(i >> 24);
                    hash = sha.ComputeHash(buffer);
                }
                return hash;
            }
        }
    }

    internal static class Invariant
    {
        public static string Num(double value) => value.ToString("R", CultureInfo.InvariantCulture);
    }
}
