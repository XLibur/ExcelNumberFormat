using System.Collections.Generic;

namespace ExcelNumberFormat
{
    internal static class DateSection
    {
        private const int MaxSubSecondDigits = 3;

        /// <summary>
        /// Whether Excel accepts a section with a date, time or elapsed time. Excel's rules, found by testing Excel 16:
        /// digits are allowed only as the .0, .00 or .000 of a second, and a % only in a section where AM/PM is the only code.
        /// A . or / needs a date part, a colon or the B1 of <paramref name="hasCalendarPrefix"/> before it. There is one elapsed time such as [m], with no AM/PM after it, and no hour or time of the same unit before it.
        /// </summary>
        public static bool IsValid(List<string> tokens, bool hasCalendarPrefix)
        {
            var allowsPercent = !tokens.Exists(token => token == "0" || (Token.IsDatePart(token) && !Token.IsAmPm(token)));
            var hasStarted = hasCalendarPrefix;
            var hasElapsedTime = false;
            var subSecondDigits = MaxSubSecondDigits;
            var usedUnits = "";
            var isMinute = DateToken.FindMinutes(tokens);

            for (var i = 0; i < tokens.Count; i++)
            {
                var token = tokens[i];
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
                else if (unit == 'h' || unit == 's' || isMinute[i])
                {
                    usedUnits += unit;
                }
            }

            return true;
        }
    }
}
