using System.Collections.Generic;

namespace ExcelNumberFormat
{
    internal class DecimalSection
    {
        public bool ThousandSeparator { get; set; }

        /// <summary>
        /// The power of ten that the % and comma tokens scale the value by.
        /// </summary>
        public int PowerOfTen { get; set; }

        public List<string> BeforeDecimal { get; set; }

        public bool DecimalSeparator { get; set; }

        public List<string> AfterDecimal { get; set; }

        public static bool TryParse(List<string> tokens, out DecimalSection format)
        {
            if (Parser.ParseNumberTokens(tokens, 0, out var beforeDecimal, out var decimalSeparator, out var afterDecimal) == tokens.Count)
            {
                format = new DecimalSection()
                {
                    BeforeDecimal = beforeDecimal,
                    DecimalSeparator = decimalSeparator,
                    AfterDecimal = afterDecimal,
                    PowerOfTen = 2 * Parser.GetPercentCount(tokens) - 3 * GetTrailingCommaCount(tokens),
                    ThousandSeparator = beforeDecimal != null && Parser.HasThousandSeparator(beforeDecimal)
                };

                return true;
            }

            format = null;
            return false;
        }

        static int GetTrailingCommaCount(List<string> tokens)
        {
            // Each comma right after the last placeholder or digit divides the result by 1000
            var last = tokens.FindLastIndex(Token.IsPlaceholderOrDigit);
            var end = last + 1;
            while (last >= 0 && end < tokens.Count && tokens[end] == ",")
                end++;

            return end - last - 1;
        }
    }
}
