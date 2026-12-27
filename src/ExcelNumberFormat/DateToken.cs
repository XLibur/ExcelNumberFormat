using System;
using System.Collections.Generic;

namespace ExcelNumberFormat
{
    internal enum DateTokenKind : byte
    {
        Year,
        ThaiYear,
        Month,
        Minute,
        Day,
        Weekday,
        Hour,
        Second,
        Era,
        EraYear,
        AmPm,
        AmPmShort,
        SubSecond,

        /// <summary>The whole date in the long date pattern of the culture.</summary>
        SystemDate,

        /// <summary>The whole time in the long time pattern of the culture.</summary>
        SystemTime,

        /// <summary>The kinds from here on do not need the date or time of the value.</summary>
        Elapsed,
        General,
        DateSeparator,
        Comma,
        Literal,
    }

    /// <summary>
    /// A token of a date section, classified once when the format is parsed so that formatting a value
    /// does not have to inspect the token text again.
    /// </summary>
    internal readonly struct DateToken
    {
        public DateToken(DateTokenKind kind, int digits = 0, string text = null, int secondsPerUnit = 0, int yearOffset = 0, HijriPrefixName prefixName = HijriPrefixName.None)
        {
            SecondsPerUnit = secondsPerUnit;
            YearOffset = yearOffset;
            Kind = kind;
            Digits = digits;
            Text = text;
            PrefixName = prefixName;
        }

        public DateTokenKind Kind { get; }

        /// <summary>
        /// The number of digits to print, or the number of fractional second digits for a sub-second token.
        /// For a year this is already 2 or 4.
        /// </summary>
        public int Digits { get; }

        /// <summary>
        /// The text to print for a literal, or an "a/p" as it was written.
        /// </summary>
        public string Text { get; }

        /// <summary>
        /// The length of the hour, minute or second that an elapsed time counts.
        /// </summary>
        public int SecondsPerUnit { get; }

        /// <summary>
        /// The years that a year code adds to the year of the usual calendar.
        /// </summary>
        public int YearOffset { get; }

        /// <summary>
        /// The name that a weekday code or the name of a month shows after B2.
        /// </summary>
        public HijriPrefixName PrefixName { get; }

        /// <summary>
        /// Whether the token is a "y" or "b" code.
        /// </summary>
        public static bool IsYearCode(string token)
        {
            return char.ToLowerInvariant(token[0]) is 'y' or 'b';
        }

        /// <summary>
        /// Classifies the tokens of a date section. Sets <paramref name="containsAmPm"/> if the section uses a 12 hour clock.
        /// Excel's rule, found by testing Excel 16: the calendar of the locale code <paramref name="lcid"/> changes the year of the year codes after the code.
        /// The first <paramref name="yearCodesBeforeLocale"/> year codes come before it, or all of them without a locale code. There "y" is the usual year and "b" the Thai year.
        /// After B2, <paramref name="prefixState"/> is the state that the names of the section start in.
        /// </summary>
        public static DateToken[] Create(List<string> tokens, int lcid, int yearCodesBeforeLocale, out bool containsAmPm, HijriPrefixState prefixState = HijriPrefixState.None)
        {
            containsAmPm = ContainsAmPm(tokens);
            var isMinute = FindMinutes(tokens);

            // An "e-" or "e+" token turns into two date tokens
            var size = tokens.Count;
            for (var i = 0; i < tokens.Count; i++)
            {
                if (tokens[i] == "e-" || tokens[i] == "e+")
                    size++;
            }

            var result = new DateToken[size];
            var count = 0;
            var yearCodes = 0;
            DateTokenKind? largestTimeUnit = null;
            for (var i = 0; i < tokens.Count; i++)
            {
                var token = tokens[i];
                var first = token.Length > 0 ? char.ToLowerInvariant(token[0]) : '\0';

                switch (first)
                {
                    case 'y':
                        // One digit prints as two, and three or more as four
                        result[count++] = (new DateToken(DateTokenKind.Year, token.Length < 3 && !LocaleCode.HasLongYears(lcid) ? 2 : 4, yearOffset: yearCodes++ < yearCodesBeforeLocale ? 0 : LocaleCode.GetYearOffset(lcid)));
                        continue;

                    case 'b':
                        result[count++] = (new DateToken(DateTokenKind.ThaiYear, token.Length < 3 ? 2 : 4, yearOffset: yearCodes++ < yearCodesBeforeLocale ? LocaleCode.ThaiYearOffset : LocaleCode.GetThaiYearOffset(lcid)));
                        continue;

                    case 'm':
                        result[count++] = (new DateToken(isMinute[i] ? DateTokenKind.Minute : DateTokenKind.Month, token.Length > 5 ? 4 : token.Length));
                        continue;

                    case 'd' when token.Length > 2:
                        result[count++] = (new DateToken(DateTokenKind.Weekday, token.Length));
                        continue;

                    case 'd':
                        result[count++] = (new DateToken(DateTokenKind.Day, token.Length));
                        continue;

                    case 'h':
                        result[count++] = (new DateToken(DateTokenKind.Hour, Math.Min(token.Length, 2)));
                        continue;

                    case 's':
                        result[count++] = (new DateToken(DateTokenKind.Second, Math.Min(token.Length, 2)));
                        continue;

                    case 'g' when !Token.IsGeneral(token):
                        result[count++] = (new DateToken(DateTokenKind.Era, token.Length));
                        continue;

                    case '[':
                        var elapsedKind = GetTimeKind(token[1]);
                        result[count++] = (new DateToken(elapsedKind, token.Length - 2));
                        largestTimeUnit = elapsedKind;
                        continue;

                    case 'e' when token[0] == 'e':
                        // The tokenizer reads "e-" and "e+" as exponents, but in a date they are an era year and a literal
                        result[count++] = (new DateToken(DateTokenKind.EraYear, token.Length == 1 || Token.IsExponent(token) ? 1 : 2));
                        if (Token.IsExponent(token))
                            result[count++] = (new DateToken(DateTokenKind.Literal, text: token.Substring(1)));
                        continue;
                }

                if (Token.IsGeneral(token))
                {
                    result[count++] = (new DateToken(DateTokenKind.General));
                }
                else if (Token.IsWeekday(token))
                {
                    result[count++] = (new DateToken(DateTokenKind.Weekday, token.Length));
                }
                else if (string.Equals(token, "am/pm", StringComparison.OrdinalIgnoreCase))
                {
                    result[count++] = (new DateToken(DateTokenKind.AmPm));
                }
                else if (string.Equals(token, "a/p", StringComparison.OrdinalIgnoreCase))
                {
                    result[count++] = (new DateToken(DateTokenKind.AmPmShort, text: token));
                }
                else if (Token.IsSubSecond(token))
                {
                    result[count++] = (new DateToken(DateTokenKind.SubSecond, token.Length - 1));
                }
                else if (token == "/")
                {
                    result[count++] = (new DateToken(DateTokenKind.DateSeparator));
                }
                else if (token == ",")
                {
                    // A run of commas prints a single one
                    while (i < tokens.Count - 1 && tokens[i + 1] == ",")
                    {
                        i++;
                    }

                    result[count++] = (new DateToken(DateTokenKind.Comma));
                }
                else
                {
                    result[count++] = (new DateToken(DateTokenKind.Literal, text: Formatter.GetLiteral(token)));
                }
            }

            // Runs of commas collapse into one token, so the array can be shorter than the list of tokens
            if (count < result.Length)
                Array.Resize(ref result, count);

            if (largestTimeUnit != null)
                SetElapsedTime(result, largestTimeUnit.Value);

            if (prefixState != HijriPrefixState.None)
                SetPrefixNames(result, prefixState);

            return result;
        }

        /// <summary>
        /// Sets the name that each weekday code and each name of a month shows after B2. Excel's rule, found by testing Excel 16 and likely a defect of it:
        /// "mmm" is always the Arabic name of the month, and so is the name of a month that is the first date code. After one of these, a weekday code shows the weekday that has the number of the month.
        /// A weekday code that is the first date code shows the real weekday, and then so do the weekday codes, "mmmm" and "mmmmm" after it.
        /// After a number or a time, and with a language that Excel knows, a weekday code and "mmmm" show the names of the locale code. An elapsed time and a literal are no date code here.
        /// </summary>
        private static void SetPrefixNames(DateToken[] tokens, HijriPrefixState state)
        {
            const int AbbreviatedDigits = 3;
            for (var i = 0; i < tokens.Length; i++)
            {
                var token = tokens[i];
                HijriPrefixName name;
                if (token.Kind == DateTokenKind.Weekday)
                {
                    name = state switch
                    {
                        HijriPrefixState.Month => HijriPrefixName.WeekdayOfMonth,
                        HijriPrefixState.Date => HijriPrefixName.Locale,
                        _ => HijriPrefixName.RealWeekday,
                    };
                    if (name == HijriPrefixName.RealWeekday)
                        state = HijriPrefixState.Weekday;
                }
                else if (token.Kind == DateTokenKind.Month && token.Digits >= AbbreviatedDigits)
                {
                    name = token.Digits == AbbreviatedDigits ? HijriPrefixName.ArabicMonth : state switch
                    {
                        HijriPrefixState.Weekday => HijriPrefixName.RealWeekday,
                        HijriPrefixState.Date => HijriPrefixName.Locale,
                        _ => HijriPrefixName.ArabicMonth,
                    };
                    if (name == HijriPrefixName.ArabicMonth)
                        state = HijriPrefixState.Month;
                }
                else
                {
                    if (state == HijriPrefixState.Start && NeedsDate(token))
                        state = HijriPrefixState.Date;

                    continue;
                }

                tokens[i] = new DateToken(token.Kind, token.Digits, prefixName: name);
            }
        }

        /// <summary>
        /// The brackets of an elapsed time such as [m] apply to the largest unit of time in the section, wherever they are, and to each code for it. So [m] h is the minute and the elapsed hours.
        /// </summary>
        private static void SetElapsedTime(DateToken[] tokens, DateTokenKind largestUnit)
        {
            foreach (var token in tokens)
            {
                if (token.Kind == DateTokenKind.Hour || (token.Kind == DateTokenKind.Minute && largestUnit == DateTokenKind.Second))
                    largestUnit = token.Kind;
            }

            var secondsPerUnit = largestUnit == DateTokenKind.Hour ? 3600 : largestUnit == DateTokenKind.Minute ? 60 : 1;
            for (var i = 0; i < tokens.Length; i++)
            {
                if (tokens[i].Kind == largestUnit)
                    tokens[i] = new DateToken(DateTokenKind.Elapsed, tokens[i].Digits, secondsPerUnit: secondsPerUnit);
            }
        }

        private static DateTokenKind GetTimeKind(char unit)
        {
            switch (char.ToLowerInvariant(unit))
            {
                case 'h':
                    return DateTokenKind.Hour;
                case 'm':
                    return DateTokenKind.Minute;
                default:
                    return DateTokenKind.Second;
            }
        }

        public static bool NeedsDate(DateToken token)
        {
            return token.Kind < DateTokenKind.Elapsed;
        }

        /// <summary>
        /// Finds the "m" and "mm" that are a minute, not a month. Excel's rule, found by testing Excel 16: a minute is the first m after an hour,
        /// the first m after a second if no minute came before, and an m that is the last code before a second, apart from AM/PM, "e" and "g".
        /// The fraction of a second counts as a second. After an elapsed minute such as [m] only an hour makes a minute.
        /// </summary>
        public static bool[] FindMinutes(List<string> tokens)
        {
            var isMinute = new bool[tokens.Count];
            var expectsMinute = false;
            var hasMinute = false;
            var hasElapsedMinute = false;
            var lastMonth = -1;

            for (var i = 0; i < tokens.Count; i++)
            {
                var token = tokens[i];
                var isSubSecond = Token.IsSubSecond(token) || (token == "." && i + 1 < tokens.Count && tokens[i + 1] == "0");
                if (Token.IsAmPm(token) || (!isSubSecond && !Token.IsDatePart(token)))
                    continue;

                var isElapsed = Token.IsDurationPart(token);
                var unit = isSubSecond ? 's' : char.ToLowerInvariant(token[isElapsed ? 1 : 0]);
                if (unit is 'e' or 'g')
                    continue;

                var isMonth = false;
                if (unit == 'h')
                {
                    expectsMinute = true;
                    hasMinute = false;
                }
                else if (unit == 's' && !isElapsed && lastMonth >= 0 && !hasElapsedMinute)
                {
                    isMinute[lastMonth] = true;
                    expectsMinute = false;
                    hasMinute = true;
                }
                else if (unit == 's')
                {
                    expectsMinute |= !hasMinute;
                }
                else if (unit == 'm' && (isElapsed || (expectsMinute && token.Length < 3)))
                {
                    isMinute[i] = !isElapsed;
                    expectsMinute = false;
                    hasMinute = true;
                    hasElapsedMinute |= isElapsed;
                }
                else
                {
                    isMonth = unit == 'm' && token.Length < 3;
                }

                lastMonth = isMonth ? i : -1;
            }

            return isMinute;
        }

        private static bool ContainsAmPm(List<string> tokens)
        {
            foreach (var token in tokens)
            {
                if (string.Equals(token, "am/pm", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(token, "a/p", StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }

            return false;
        }
    }
}
