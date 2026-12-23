using System.Collections.Generic;

namespace ExcelNumberFormat
{
    internal class DecimalSection
    {
        public bool ThousandSeparator { get; set; }

        public double ThousandDivisor { get; set; }

        public double PercentMultiplier { get; set; }

        public List<string> BeforeDecimal { get; set; }

        public bool DecimalSeparator { get; set; }

        public List<string> AfterDecimal { get; set; }

        public static bool TryParse(List<string> tokens, out DecimalSection format)
        {
            if (Parser.ParseNumberTokens(tokens, 0, out var beforeDecimal, out var decimalSeparator, out var afterDecimal) == tokens.Count)
            {
                var divisor = GetTrailingCommasDivisor(tokens);
                var multiplier = GetPercentMultiplier(tokens);

                format = new DecimalSection()
                {
                    BeforeDecimal = beforeDecimal,
                    DecimalSeparator = decimalSeparator,
                    AfterDecimal = afterDecimal,
                    PercentMultiplier = multiplier,
                    ThousandDivisor = divisor,
                    ThousandSeparator = beforeDecimal != null && Parser.HasThousandSeparator(beforeDecimal)
                };

                return true;
            }

            format = null;
            return false;
        }

        static double GetPercentMultiplier(List<string> tokens)
        {
            // If there is a percentage literal in the part list, multiply the result by 100
            foreach (var token in tokens)
            {
                if (token == "%")
                    return 100;
            }

            return 1;
        }

        static double GetTrailingCommasDivisor(List<string> tokens)
        {
            // Each comma right after the last placeholder or digit divides the result by 1000
            var divisor = 1.0;
            for (var i = tokens.FindLastIndex(Token.IsPlaceholderOrDigit) + 1; i > 0 && i < tokens.Count && tokens[i] == ","; i++)
                divisor *= 1000.0;

            return divisor;
        }
    }
}