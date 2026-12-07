namespace Doxa.Labs.Excel.Internal
{
    /// <summary>Number formats the writer applies when a typed value has no format of its own.</summary>
    internal static class NumberFormats
    {
        /// <summary>A built-in format id, or a custom format code, plus a sample pattern for auto-fit.</summary>
        internal sealed class Default
        {
            public Default(int? builtInId, string? code, string estimate)
            {
                BuiltInId = builtInId;
                Code = code;
                Estimate = estimate;
            }

            public int? BuiltInId { get; }
            public string? Code { get; }
            public string Estimate { get; }
        }

        /// <summary>Built-in 14: Excel shows it as the user's short date (07.12.2026, 12/7/2026, ...).</summary>
        public static readonly Default ShortDate = new Default(14, null, "dd.mm.yyyy");

        /// <summary>Built-in 22: the user's short date with hours and minutes.</summary>
        public static readonly Default DateTime = new Default(22, null, "dd.mm.yyyy hh:mm");

        /// <summary>Durations above 24 hours keep counting hours: 26:30:00.</summary>
        public static readonly Default Duration = new Default(null, "[h]:mm:ss", "[h]:mm:ss");
    }
}
