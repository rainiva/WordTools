using System.Text.RegularExpressions;

namespace WordTools.Services.Numbering
{
    /// <summary>
    /// 纯文本编号解析与剥离（无 COM 依赖，便于单元测试）。
    /// </summary>
    public static class NumberingTextParser
    {
        private static readonly Regex LeadingNumberRegex = new Regex(@"^(\d+)\.(?:\s+|$)", RegexOptions.Compiled);
        private static readonly Regex StripPrefixRegex = new Regex(@"^\d+\.(?:\s+|$)", RegexOptions.Compiled);
        private static readonly Regex PlainNumberPrefixRegex = new Regex(
            @"^\d+\.(?:\s+|$)", RegexOptions.Compiled);

        public static bool TryParseLeadingNumber(string text, out int number)
        {
            number = 0;
            if (string.IsNullOrEmpty(text))
            {
                return false;
            }

            var match = LeadingNumberRegex.Match(text);
            if (!match.Success)
            {
                return false;
            }

            return int.TryParse(match.Groups[1].Value, out number);
        }

        public static string StripPlainTextNumberPrefix(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return text ?? string.Empty;
            }

            return StripPrefixRegex.Replace(text, string.Empty);
        }

        public static string PrepareCellTextForNativeNumbering(string text)
        {
            return StripPlainTextNumberPrefix(text ?? string.Empty).Trim();
        }

        public static string PrepareCellTextForPlainNumbering(string text)
        {
            return PlainNumberPrefixRegex.Replace(text ?? string.Empty, string.Empty).Trim();
        }
    }
}
