namespace WordTools.Services.Numbering
{
    public static class NumberingFormatClassifier
    {
        public static NumberingFormat Classify(NumberingFormatSignals signals)
        {
            if (signals == null)
            {
                return NumberingFormat.None;
            }

            if (signals.HasListFormat)
            {
                return NumberingFormat.Native;
            }

            if (signals.HasSeqField)
            {
                return NumberingFormat.LegacySeq;
            }

            if (NumberingTextParser.TryParseLeadingNumber(signals.CellText, out _))
            {
                return NumberingFormat.PlainText;
            }

            return NumberingFormat.None;
        }
    }
}
