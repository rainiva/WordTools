namespace WordTools.Services.Tables
{
    internal static partial class TableCellInspector
    {
        // Legacy comparison removes NBSP entirely; NormalizeText retains word separation.
        // Keep these distinct until callers explicitly adopt the newer classification contract.
        internal static string CleanCellText(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            return text.Replace("\r", "").Replace("\n", "")
                .Replace("\t", "").Replace("\a", "").Replace("\u00A0", "").Trim();
        }

        internal static bool ShouldTreatCellCountMismatchAsMerged(
            int requestedColumn, int visibleCellCount, int totalColumnCount)
            => requestedColumn > visibleCellCount && visibleCellCount < totalColumnCount;
    }
}
