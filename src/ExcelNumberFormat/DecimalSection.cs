using System.Collections.Generic;

namespace ExcelNumberFormat
{
    internal class DecimalSection
    {
        public bool ThousandSeparator { get; set; }

        /// <summary>
        /// The power of ten that the % and comma tokens scale the value by.
        /// Excel keeps it in a signed byte, with the number of decimals added, so 43 commas multiply by 10^127 and do not divide by 10^129.
        /// </summary>
        public int PowerOfTen { get; set; }

        public List<string> BeforeDecimal { get; set; }

        public bool DecimalSeparator { get; set; }

        public List<string> AfterDecimal { get; set; }

        public static bool TryParse(List<string> tokens, out DecimalSection format)
        {
            if (Parser.ParseNumberTokens(tokens, 0, out var beforeDecimal, out var decimalSeparator, out var afterDecimal) == tokens.Count)
            {
                var decimals = afterDecimal == null ? 0 : afterDecimal.FindAll(Token.IsPlaceholder).Count;
                format = new DecimalSection()
                {
                    BeforeDecimal = decimalSeparator ? Parser.AddImpliedPlaceholder(beforeDecimal) : beforeDecimal,
                    DecimalSeparator = decimalSeparator,
                    AfterDecimal = afterDecimal,
                    PowerOfTen = unchecked((sbyte)(2 * Parser.GetPercentCount(tokens) - 3 * GetScalingCommaCount(tokens) + decimals)) - decimals,
                    ThousandSeparator = Parser.HasThousandSeparator(beforeDecimal)
                };

                return true;
            }

            format = null;
            return false;
        }

        /// <summary>
        /// Counts the commas that divide by 1000: those after the last placeholder, digit or decimal point of the section,
        /// and those right before a decimal point if no literal comes between them and that last one.
        /// So 0,.0 scales, but 0,.0"a"0 does not.
        /// </summary>
        static int GetScalingCommaCount(List<string> tokens)
        {
            var last = tokens.FindLastIndex(Token.IsNumberPart);
            var end = last + 1;
            while (end < tokens.Count && tokens[end] == ",")
                end++;

            var count = end - last - 1;
            for (var i = last; i > 0 && (tokens[i] == "," || Token.IsNumberPart(tokens[i])); i--)
            {
                if (tokens[i] != ".")
                    continue;

                for (; tokens[i - 1] == ","; i--)
                    count++;
            }

            return count;
        }
    }
}
