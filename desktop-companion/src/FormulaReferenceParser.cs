using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace DependencyExplorerDesktop
{
    public static class FormulaReferenceParser
    {
        private static readonly Regex StringLiteralRegex = new Regex("\"(?:[^\"]|\"\")*\"", RegexOptions.Compiled);
        private static readonly Regex ReferenceRegex = new Regex(
            @"(?:(?:'(?<quotedSheet>[^']+(?:''[^']+)*)'|(?<sheet>[A-Za-z_][A-Za-z0-9_\. ]*))!)?\$?(?<col>[A-Z]{1,3})\$?(?<row>\d{1,7})(?:\:\$?(?<col2>[A-Z]{1,3})\$?(?<row2>\d{1,7}))?",
            RegexOptions.Compiled | RegexOptions.IgnoreCase);

        public static List<FormulaReference> Parse(string formula, string defaultWorksheet)
        {
            List<FormulaReference> references = new List<FormulaReference>();
            if (string.IsNullOrEmpty(formula) || formula[0] != '=')
            {
                return references;
            }

            string safeFormula = StringLiteralRegex.Replace(formula, "\"\"");
            MatchCollection matches = ReferenceRegex.Matches(safeFormula);
            foreach (Match match in matches)
            {
                if (!LooksLikeRealReference(safeFormula, match))
                {
                    continue;
                }

                string worksheet = match.Groups["quotedSheet"].Success
                    ? match.Groups["quotedSheet"].Value.Replace("''", "'")
                    : match.Groups["sheet"].Success ? match.Groups["sheet"].Value : defaultWorksheet;

                string address = match.Groups["col"].Value.ToUpperInvariant() + match.Groups["row"].Value;
                if (match.Groups["col2"].Success)
                {
                    address += ":" + match.Groups["col2"].Value.ToUpperInvariant() + match.Groups["row2"].Value;
                }

                references.Add(new FormulaReference
                {
                    Worksheet = worksheet,
                    Address = address,
                    Text = match.Value
                });
            }

            return references;
        }

        private static bool LooksLikeRealReference(string formula, Match match)
        {
            int start = match.Index;
            int end = match.Index + match.Length;

            if (start > 0)
            {
                char previous = formula[start - 1];
                if (char.IsLetterOrDigit(previous) || previous == '_' || previous == '.')
                {
                    return false;
                }
            }

            if (end < formula.Length)
            {
                char next = formula[end];
                if (char.IsLetterOrDigit(next) || next == '_' || next == '.')
                {
                    return false;
                }
            }

            return true;
        }
    }
}
