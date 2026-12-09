
using System;
using System.Globalization;
using System.Text.RegularExpressions;

namespace ACLTools.Helpers
{
    public static class TextExtractor
    {
        public static bool RegexTest(
            string inputText,
            string pattern)
        {
            return Regex.IsMatch(
                (inputText ?? "").Trim(),
                pattern,
                RegexOptions.IgnoreCase);
        }

        public static int CountText(
            string txt,
            string pattern)
        {
            return Regex.Matches(
                txt ?? "",
                pattern,
                RegexOptions.IgnoreCase).Count;
        }

        public static double? GetBracketLength(string txt)
        {
            Match match = Regex.Match(
                txt ?? "",
                @"\(\s*(\d{1,4}(?:\.\d+)?)\s*'\s*\)",
                RegexOptions.IgnoreCase);

            if (!match.Success)
                return null;

            if (double.TryParse(
                match.Groups[1].Value,
                NumberStyles.Float,
                CultureInfo.InvariantCulture,
                out double result))
            {
                return result;
            }

            return null;
        }

        public static int GetCountBeforeSize(
            string txt,
            string size)
        {
            string pattern =
                @"(?<!\d)(\d+)\s*-\s*" +
                Regex.Escape(size) +
                @"(?![\d.])";

            Match match = Regex.Match(
                txt ?? "",
                pattern,
                RegexOptions.IgnoreCase);

            if (match.Success &&
                int.TryParse(
                    match.Groups[1].Value,
                    NumberStyles.Integer,
                    CultureInfo.InvariantCulture,
                    out int count))
            {
                return count;
            }

            return 0;
        }

        public static string GetGridNumberKey(object cellValue)
        {
            if (cellValue == null ||
                cellValue == DBNull.Value)
                return "";

            string txt = Convert.ToString(cellValue).Trim();

            MatchCollection matches =
                Regex.Matches(txt, @"\d+");

            if (matches.Count == 0)
                return "";

            string result = "";

            foreach (Match match in matches)
                result += match.Value;

            if (long.TryParse(result, out long number))
                return number.ToString();

            return result;
        }
    }
}
