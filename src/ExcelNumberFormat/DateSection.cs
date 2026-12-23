using System.Collections.Generic;

namespace ExcelNumberFormat
{
    internal static class DateSection
    {
        private const int MaxSubSecondDigits = 3;

        /// <summary>
        /// Whether Excel accepts a section with a date, time or elapsed time. Excel's rules, found by testing Excel 16:
        /// digits are allowed only as the .0, .00 or .000 of a second, and a % only in a section where AM/PM is the only code.
        /// A . or / needs a date part or a colon before it. There is one elapsed time such as [m], with no AM/PM after it, and no hour or time of the same unit before it.
        /// </summary>
        public static bool IsValid(List<string> tokens)
        {
            var allowsPercent = !tokens.Exists(token => token == "0" || (Token.IsDatePart(token) && !Token.IsAmPm(token)));
            var hasStarted = false;
            var hasElapsedTime = false;
            var subSecondDigits = MaxSubSecondDigits;
            var usedUnits = "";
            var previous = '\0';

            foreach (var token in tokens)
            {
                if (token == "0" && subSecondDigits < MaxSubSecondDigits)
                {
                    subSecondDigits++;
                    continue;
                }

                // A lowercase e is the year, and the sign after it is text
                var isExponent = Token.IsExponent(token) && token[0] == 'E';
                if (Token.IsPlaceholderOrDigit(token) || isExponent || (token == "%" && !allowsPercent))
                    return false;

                if ((token == "." || token == "/") && !hasStarted)
                    return false;

                subSecondDigits = token == "." ? 0 : MaxSubSecondDigits;

                var isDatePart = Token.IsDatePart(token);
                hasStarted |= isDatePart || token == ":";
                if (!isDatePart)
                    continue;

                var unit = char.ToLowerInvariant(token[0]);
                if (Token.IsDurationPart(token))
                {
                    if (hasElapsedTime || usedUnits.Contains('h') || usedUnits.Contains(char.ToLowerInvariant(token[1])))
                        return false;

                    hasElapsedTime = true;
                }
                else if (Token.IsAmPm(token))
                {
                    if (hasElapsedTime)
                        return false;
                }
                else if (unit == 'h' || unit == 's')
                {
                    usedUnits += unit;
                }

                // An m next to an hour or a second is a minute
                if ((unit == 's' && previous == 'm') || (unit == 'm' && (previous == 'h' || previous == 's')))
                    usedUnits += 'm';

                previous = unit;
            }

            return true;
        }
    }
}
