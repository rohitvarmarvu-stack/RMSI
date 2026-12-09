
using ACLTools.AutoCAD;
using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace ACLTools.Validation
{
    public static class MTextValidator
    {
        public static List<string> Validate(
            List<MTextRecord> records)
        {
            var errors = new List<string>();

            Regex bracketRegex =
                new Regex(@"\(([^)]*)\)");

            Regex measurementRegex =
                new Regex(@"^\d{1,4}(\.\d+)?'$");

            foreach (var item in records)
            {
                string txt = item.Text ?? "";

                // RULE 1: EX. DIG is not permitted
                if (txt.IndexOf(
                    "EX. DIG",
                    StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    errors.Add(
                        $"Layout: {item.Layout}\n" +
                        $"MTEXT: {txt}\n" +
                        "Error: EX. DIG is not permitted");
                }

                // RULE 2: Validate only BORE / ROUTE / COVERED
                bool shouldValidate =
                    txt.Contains("BORE",
                        StringComparison.OrdinalIgnoreCase) ||
                    txt.Contains("ROUTE",
                        StringComparison.OrdinalIgnoreCase) ||
                    txt.Contains("COVERED",
                        StringComparison.OrdinalIgnoreCase);

                if (!shouldValidate)
                    continue;

                MatchCollection matches =
                    bracketRegex.Matches(txt);

                foreach (Match match in matches)
                {
                    string bracketText =
                        match.Groups[1].Value.Trim();

                    // RULE 3: Ignore D- and FB- brackets
                    if (bracketText.Contains(
                            "D-",
                            StringComparison.OrdinalIgnoreCase) ||
                        bracketText.Contains(
                            "FB-",
                            StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    // RULE 4: Measurement must end with apostrophe
                    if (!measurementRegex.IsMatch(bracketText))
                    {
                        errors.Add(
                            $"Layout: {item.Layout}\n" +
                            $"MTEXT: {txt}\n" +
                            $"Invalid Measurement: {bracketText}");
                    }
                }
            }

            return errors;
        }
    }
}
