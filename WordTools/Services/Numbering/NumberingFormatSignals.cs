namespace WordTools.Services.Numbering
{
    public sealed class NumberingFormatSignals
    {
        public NumberingFormatSignals(bool hasListFormat, bool hasSeqField, string cellText)
        {
            HasListFormat = hasListFormat;
            HasSeqField = hasSeqField;
            CellText = cellText ?? string.Empty;
        }

        public bool HasListFormat { get; }
        public bool HasSeqField { get; }
        public string CellText { get; }
    }
}
