using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace ExcelNumberFormat
{
    static internal class Formatter
    {
        /// <summary>
        /// The most characters Excel can show for a number. It shows ##### for a longer text.
        /// </summary>
        public const int MaxTextLength = 255;

        private const double SecondsPerDay = 86400;

        private const int DaysPerWeek = 7;

        /// <summary>
        /// Formats a value with a section, or returns null if Excel has no text for it, in which case the caller shows the plain value.
        /// </summary>
        static public string Format(FormatValue value, Section node, CultureInfo culture, bool isDate1904)
        {
            if (node.NumberWithAmPm != null)
                return FormatNumberWithAmPm(value, node, culture, isDate1904);

            switch (node.Type)
            {
                case SectionType.Number:
                    return FormatNumber(ToDoubleHidingSign(value, node, culture), node.Number, node.Numerals, culture);

                case SectionType.Date:
                case SectionType.Duration:
                    // The 1900 date system has no negative dates (Excel shows #####)
                    if (value.IsNegative && value.Kind == FormatValueKind.Number && !isDate1904 && Array.Exists(node.DateTokens, DateToken.NeedsDate))
                        return null;

                    // Excel lays out the fraction that a system date or time replaced, and shows ##### if it cannot
                    if (node.Fraction != null && value.Kind == FormatValueKind.Number && FormatFraction(value.Number, node, culture) == null)
                        return null;

                    // Elsewhere a negative date or time shows its magnitude, and a minus sign where a number would show one
                    if (value.IsNegative)
                    {
                        var magnitude = FormatDateOrDuration(value.Negate(), node, culture, isDate1904);
                        return node.HidesSign ? magnitude : "-" + magnitude;
                    }

                    return FormatDateOrDuration(value, node, culture, isDate1904);

                case SectionType.General:
                case SectionType.Text:
                    // A number reaches a text section only when it is the lone section, and Excel then ignores the section
                    if (node.Type == SectionType.Text && value.Kind == FormatValueKind.Number && Evaluator.IsTextPlaceholderSection(node))
                        return value.ToString(culture);

                    if (node.Type == SectionType.Text && !Evaluator.IsTextPlaceholderSection(node))
                    {
                        // A section of only literal text, or an empty one, shows a minus sign where a number section would
                        var literal = FormatGeneralText(string.Empty, node.GeneralTextDateDurationParts);
                        return value.IsNegative && !node.HidesSign ? "-" + literal : literal;
                    }

                    // The minus sign goes before the whole section, its literals included: -5 with "a"General is -a5
                    var general = FormatGeneralText(GetGeneralText(value.IsNegative ? value.Negate() : value, node, culture), node.GeneralTextDateDurationParts);
                    if (value.IsNegative && !node.HidesSign)
                        general = (value.Kind == FormatValueKind.TimeSpan ? "-" : NumberFormatInfo.GetInstance(culture).NegativeSign) + general;

                    return value.Kind == FormatValueKind.Number && general.Length > MaxTextLength ? null : general;

                case SectionType.Exponential:
                    return FormatExponential(ToDoubleHidingSign(value, node, culture), node, culture);

                case SectionType.Fraction:
                    return FormatFraction(ToDoubleHidingSign(value, node, culture), node, culture);

                default:
                    throw new InvalidOperationException("Unknown number format section");
            }
        }

        /// <summary>
        /// Shows the number, and the AM or PM of the same value as a date.
        /// Excel shows ##### for a value without a date. In the 1900 date system that is any negative number, unless it rounds to a zero without a sign.
        /// It is also a date that the calendar of the section does not have.
        /// </summary>
        static string FormatNumberWithAmPm(FormatValue value, Section node, CultureInfo culture, bool isDate1904)
        {
            if (value.Kind != FormatValueKind.Number || (value.IsNegative && node.HidesSign && !isDate1904))
                return null;

            var magnitude = value.IsNegative ? value.Negate() : value;
            if (!ExcelDateTime.TryConvert(RoundSeconds(magnitude, 0), isDate1904, culture, out var date) || !date.HasDate(node.Calendar, false))
                return null;

            var tokens = Parser.ReplaceAmPm(node.NumberWithAmPm, token =>
                FormatDate(date, new Section() { Lcid = node.Lcid, TagIndex = node.TagIndex, DateTokens = DateToken.Create(new List<string>() { token }, node.Lcid, 0, out _) }, culture, 0, 0, 0));
            var section = new Section() { HidesSign = node.HidesSign, Numerals = node.Numerals };
            Parser.TryParseNumber(tokens, section);
            var text = Format(value, section, culture, isDate1904);
            if (!value.IsNegative || isDate1904)
                return text;

            // A section such as 1/8AM/PM is only text to the library, so it cannot tell if Excel rounds the value to zero
            var unsigned = Format(magnitude, section, culture, isDate1904);
            return text == unsigned || section.Type == SectionType.Text ? unsigned : null;
        }

        static string FormatDateOrDuration(FormatValue value, Section node, CultureInfo culture, bool isDate1904)
        {
            var digits = GetFractionDigits(node.GeneralTextDateDurationParts);
            var rounded = RoundSeconds(value, digits);
            if (node.Type == SectionType.Duration)
            {
                // Excel rounds an elapsed time to the whole second in another way if there is no other date code, see GetElapsedUnits.
                var needsDate = Array.Exists(node.DateTokens, DateToken.NeedsDate);
                if (value.Kind == FormatValueKind.Number && !needsDate && digits == 0)
                    rounded = value;

                value = ToDays(value);
                rounded = ToDays(rounded);
                if (!double.IsFinite(value.Number * SecondsPerDay))
                    throw new FormatException("Not a duration");

                // An elapsed time without any other date code has no upper limit
                ExcelDateTime date = null;
                if (needsDate && !(ExcelDateTime.TryConvert(rounded, isDate1904, culture, out date) && HasDate(date, node)))
                    throw new FormatException("Unexpected date value");

                var text = FormatDate(date, node, culture, value.Number, rounded.Number, digits);
                if (text.Length > MaxTextLength)
                    throw new FormatException("Too long for a cell");

                return text;
            }

            if (!ExcelDateTime.TryConvert(rounded, isDate1904, culture, out var excelDateTime) || !HasDate(excelDateTime, node))
                throw new FormatException("Unexpected date value");

            var days = value.Kind == FormatValueKind.DateTime ? value.DateTime.TimeOfDay.TotalDays : value.Number;
            return FormatDate(excelDateTime, node, culture, days, days, digits);
        }

        /// <summary>
        /// Whether the calendar of the section has the date, and the real weekday of it if a code shows that after B2.
        /// </summary>
        private static bool HasDate(ExcelDateTime date, Section node)
        {
            var hasRealWeekdayName = Array.Exists(node.DateTokens, token => token.PrefixName == HijriPrefixName.RealWeekday);
            return date.HasDate(node.Calendar, hasRealWeekdayName) && !(hasRealWeekdayName && !LocaleCode.HasRealWeekday(node.Lcid));
        }

        static string GetGeneralText(FormatValue value, Section node, CultureInfo culture)
        {
            return value.Kind == FormatValueKind.Number ? FormatGeneralNumber(value.Number, node, culture) : value.ToString(culture);
        }

        static string FormatGeneralNumber(double value, Section node, CultureInfo culture)
        {
            var text = node.HasLongGeneral ? GeneralNumber.FormatLong(value, culture) : GeneralNumber.Format(value, culture);
            if (node.Numerals == null || (node.HasNumeralsOfShape && text.Contains('E')))
                return text;

            var result = new StringBuilder(text);
            node.Numerals.ReplaceNumber(result, 0);
            return result.ToString();
        }

        static FormatValue ToDays(FormatValue value)
        {
            return value.Kind == FormatValueKind.TimeSpan ? FormatValue.FromDouble(value.TimeSpan.TotalDays) : value;
        }

        /// <summary>
        /// The whole hours, minutes or seconds in a number of days, which Excel first rounds to the displayed fraction of a second. It shows 15 significant digits, as for any number.
        /// </summary>
        static void AppendElapsedTime(StringBuilder result, double days, DateToken token, NumeralSystem numerals, int digits)
        {
            double elapsed;
            if (digits == 0)
            {
                elapsed = GetElapsedUnits(days, token.SecondsPerUnit);
            }
            else
            {
                var units = Math.Round(RoundDays(days, digits) * SecondsPerDay * PowersOfTen[digits], MidpointRounding.AwayFromZero);
                elapsed = Math.Floor(units / (PowersOfTen[digits] * token.SecondsPerUnit));
            }

            var start = result.Length;
            result.Append(RoundToFixed(elapsed, 0, 0).PadLeft(token.Digits, '0'));
            numerals?.ReplaceNumber(result, start);
        }

        /// <summary>
        /// The whole hours, minutes or seconds in a number of days when the format shows no fraction of a second.
        /// Excel adds half a second to the days. It multiplies them by 60 for the seconds, by 60 for the minutes and then by 24.
        /// The steps here are the same, as its text also has their rounding errors: 0.01171875 is 1012.5 seconds and shows 1012.
        /// </summary>
        static double GetElapsedUnits(double days, int secondsPerUnit)
        {
            const int SecondsPerMinute = 60;
            const int SecondsPerHour = 3600;
            var units = days + 0.5 / SecondsPerDay;
            if (secondsPerUnit < SecondsPerMinute)
                units *= 60;

            if (secondsPerUnit < SecondsPerHour)
                units *= 60;

            return Math.Floor(units * 24);
        }

        /// <summary>
        /// What Excel keeps of a number of days once it has taken the date and time from it, for an elapsed time that follows and for General.
        /// It is the seconds of the minute, or the last displayed digit's units of the second, with the half that was added to round them. An elapsed time takes it for a number of days.
        /// The steps are those of Excel, as its text also has their rounding errors.
        /// </summary>
        static double GetRestOfDate(double days, int digits)
        {
            var unitsPerSecond = PowersOfTen[digits];
            var rest = days + 0.5 / (SecondsPerDay * unitsPerSecond);
            rest = (rest - Math.Floor(rest)) * 24;
            rest = (rest - Math.Floor(rest)) * 60;
            rest = (rest - Math.Floor(rest)) * 60;
            return digits == 0 ? rest : (rest - Math.Floor(rest)) * unitsPerSecond;
        }

        /// <summary>
        /// The most fractional second digits that a ".0" token of the section requests, or 0 if there is none. Excel supports up to 3.
        /// Excel rounds the value once to these digits. A token with fewer digits drops the others.
        /// </summary>
        static int GetFractionDigits(List<string> tokens)
        {
            var digits = 0;
            foreach (var token in tokens)
            {
                if (Token.IsSubSecond(token))
                    digits = Math.Max(digits, Math.Min(token.Length - 1, 3));
            }

            return digits;
        }

        /// <summary>
        /// Rounds a date, time or duration to the displayed number of fractional second digits, or to the whole second
        /// when the format shows none (half up, like Excel), so that a carry ripples into the minutes, hours and days.
        /// </summary>
        static FormatValue RoundSeconds(FormatValue value, int digits)
        {
            switch (value.Kind)
            {
                case FormatValueKind.Number:
                    return FormatValue.FromDouble(RoundDays(value.Number, digits));
                case FormatValueKind.DateTime:
                    var dt = value.DateTime;
                    var unit = TicksPerFractionDigit(digits);
                    var roundedTicks = (dt.Ticks + unit / 2) / unit * unit;
                    return roundedTicks > DateTime.MaxValue.Ticks ? value : FormatValue.FromDateTime(new DateTime(roundedTicks, dt.Kind));
                case FormatValueKind.TimeSpan:
                    var ts = value.TimeSpan;
                    var tsUnit = TicksPerFractionDigit(digits);
                    if (ts.Ticks == long.MinValue || Math.Abs(ts.Ticks) > long.MaxValue - tsUnit)
                        return value;

                    var tsTicks = (Math.Abs(ts.Ticks) + tsUnit / 2) / tsUnit * tsUnit;
                    return FormatValue.FromTimeSpan(new TimeSpan(ts.Ticks < 0 ? -tsTicks : tsTicks));
                default:
                    return value;
            }
        }

        static long TicksPerFractionDigit(int digits)
        {
            var unit = TimeSpan.TicksPerSecond;
            for (var i = 0; i < digits; i++)
                unit /= 10;
            return unit;
        }

        /// <summary>
        /// Rounds a numeric day count to whole seconds, or to a whole number of 10^-digits seconds.
        /// Excel adds half a unit and then takes the hours, minutes and seconds off one after the other. It reads the decimals of the second from 15 significant digits.
        /// The steps here are the same, as its text also has their rounding errors.
        /// </summary>
        static double RoundDays(double value, int digits)
        {
            // The units of a larger value do not fit in a double
            if (!(Math.Abs(value) <= 1e7))
                return digits == 0 ? Math.Round(value * SecondsPerDay, MidpointRounding.AwayFromZero) / SecondsPerDay : value;

            var unitsPerDay = SecondsPerDay * PowersOfTen[digits];
            var rest = Math.Abs(value) + 0.5 / unitsPerDay;
            var units = Math.Floor(rest);
            foreach (var count in stackalloc double[] { 24, 60, 60 })
            {
                rest = (rest - Math.Floor(rest)) * count;
                units = units * count + Math.Floor(rest);
            }

            if (digits > 0)
            {
                rest = (rest - Math.Floor(rest)) * PowersOfTen[digits];
                var places = rest < 1 ? 15 : rest < 10 ? 14 : rest < 100 ? 13 : 12;
                units = units * PowersOfTen[digits] + Math.Floor(Math.Round(rest, places));
            }

            return Math.CopySign(units / unitsPerDay, value);
        }

        /// <summary>
        /// Converts the value to a double, without its sign in a section that hides it.
        /// </summary>
        static double ToDoubleHidingSign(FormatValue value, Section node, CultureInfo culture)
        {
            var number = value.ToDouble(culture);
            return node.HidesSign ? Math.Abs(number) : number;
        }

        static string FormatGeneralText(string text, List<string> tokens)
        {
            var result = StringBuilderCache.Acquire();
            for (var i = 0; i < tokens.Count; i++)
            {
                var token = tokens[i];
                if (Token.IsGeneral(token) || token == "@")
                {
                    result.Append(text);
                }
                else
                {
                    FormatLiteral(token, result);
                }
            }
            return StringBuilderCache.GetStringAndRelease(result);
        }

        /// <summary>
        /// Formats a date section or a duration. The value is <paramref name="days"/>, <paramref name="roundedDays"/> is the value that the date shows, and <paramref name="date"/> is null if no code needs it.
        /// </summary>
        private static string FormatDate(ExcelDateTime date, Section node, CultureInfo culture, double days, double roundedDays, int fractionDigits)
        {
            var lcid = node.Lcid;
            var numerals = node.Numerals;
            var hasReadDate = false;
            int year = 0, month = 0, day = 0;
            if (date != null)
                date.GetDate(node.Calendar, out year, out month, out day);

            // The eras are those of the usual calendar
            var hasJapaneseEras = !(node.Calendar is DateCalendar.Hijri or DateCalendar.UmAlQura or DateCalendar.HijriPrefix) && LocaleCode.HasJapaneseEras(lcid);
            var isJapanesePrefix = node.Calendar == DateCalendar.JapanesePrefix;

            // Excel shows the first year of an era as a name only after the era as "gg" or "ggg"
            var hasFirstYearName = false;

            // "yyyy" and "yy" show the same year as "e" anywhere in the Japanese calendar, and after an era in the Japanese language, also in a calendar without eras
            var hasEraYears = LocaleCode.HasJapaneseYears(lcid);
            var result = StringBuilderCache.Acquire();
            foreach (var token in node.DateTokens)
            {
                hasReadDate |= DateToken.NeedsDate(token);

                switch (token.Kind)
                {
                    case DateTokenKind.Year:
                        // Excel leaves the calendar out of "yy" where date codes show words
                        var hasOffset = !(token.Digits == 2 && numerals != null && numerals.HasDateWords);
                        var shownYear = hasOffset ? year + token.YearOffset : year;
                        if (isJapanesePrefix)
                            AppendPrefixYear(result, numerals, () => AppendJapanesePrefixYear(result, year, month, day));
                        else if (node.Calendar == DateCalendar.TaiwanPrefix)
                            AppendPrefixYear(result, numerals, () => AppendShortYear(result, year));
                        else if (hasEraYears && hasJapaneseEras && JapaneseEra.TryGet(date.AdjustedDateTime, out var japaneseEra))
                            AppendEraYear(result, date.Year - japaneseEra.StartYear + 1, 2, hasFirstYearName, numerals);
                        else if (hasEraYears)
                            AppendPadded(result, year, 4, numerals);
                        else
                            AppendPadded(result, token.Digits == 2 ? shownYear % 100 : shownYear, token.Digits, numerals);

                        break;

                    case DateTokenKind.ThaiYear:
                        var thaiYear = year + token.YearOffset;
                        if (token.Digits == 2)
                        {
                            // Excel takes the third and fourth digit, also of a year with five digits
                            thaiYear = (thaiYear > 9999 ? thaiYear / 10 : thaiYear) % 100;
                        }

                        if (token.Digits > 2 && (isJapanesePrefix || node.Calendar == DateCalendar.TaiwanPrefix))
                            AppendPrefixYear(result, numerals, () => AppendShortYear(result, thaiYear));
                        else if (token.Digits == 2 && numerals != null && numerals.HasWords)
                            AppendRepeatedYear(result, thaiYear, numerals);
                        else
                            AppendPadded(result, thaiYear, token.Digits, numerals);

                        break;

                    case DateTokenKind.Minute:
                        AppendPadded(result, date.Minute, token.Digits, numerals);
                        break;

                    case DateTokenKind.Month:
                        if (token.PrefixName == HijriPrefixName.RealWeekday)
                        {
                            result.Append(LocaleCode.GetRealWeekdayNames().GetDayName(date.GetRealDayOfWeek(node.Calendar, year)));
                        }
                        else if (token.Digits >= 3 && token.PrefixName != HijriPrefixName.CalendarMonth && HasHebrewNames(node) && !HebrewCalendar.HasMonthNames(year, LocaleCode.IsHebrew(lcid)))
                        {
                            throw new FormatException("A month without a name");
                        }
                        else if (token.Digits == 3)
                        {
                            result.Append(GetName(GetDateNames(node, token, culture, year).AbbreviatedMonthNames, month));
                        }
                        else if (token.Digits == 4)
                        {
                            result.Append(GetMonthName(node, token, culture, year, month));
                        }
                        else if (token.Digits == 5)
                        {
                            AppendMonthInitial(result, GetMonthName(node, token, culture, year, month), token.PrefixName <= HijriPrefixName.Locale && HasHebrewNames(node));
                        }
                        else
                        {
                            AppendPadded(result, month, token.Digits, numerals);
                        }

                        break;

                    case DateTokenKind.Day:
                        AppendPadded(result, day, token.Digits, numerals);
                        break;

                    case DateTokenKind.Weekday:
                        var dayOfWeek = token.PrefixName switch
                        {
                            HijriPrefixName.RealWeekday => date.GetRealDayOfWeek(node.Calendar, year),
                            HijriPrefixName.WeekdayOfMonth => (DayOfWeek)(Math.Min(month, DaysPerWeek) - 1),
                            _ => date.DayOfWeek,
                        };
                        var dayNames = GetDateNames(node, token, culture, year);
                        result.Append(token.Digits == 3 ? dayNames.GetAbbreviatedDayName(dayOfWeek) : dayNames.GetDayName(dayOfWeek));
                        break;

                    case DateTokenKind.Hour:
                        AppendPadded(result, node.DateContainsAmPm ? (date.Hour + 11) % 12 + 1 : date.Hour, token.Digits, numerals);
                        break;

                    case DateTokenKind.Second:
                        AppendPadded(result, date.Second, token.Digits, numerals);
                        break;

                    case DateTokenKind.Era:
                        // Excel shows nothing in other locales
                        if (isJapanesePrefix)
                            AppendEraName(result, JapaneseEra.GetForPrefix(year, month, day), token.Digits);
                        else if (hasJapaneseEras && JapaneseEra.TryGet(date.AdjustedDateTime, out var japaneseEra))
                            AppendEraName(result, japaneseEra, token.Digits);

                        hasFirstYearName |= node.Variant == LanguageVariant.FirstYearName && token.Digits > 1;
                        hasEraYears |= LocaleCode.IsJapanese(lcid);
                        break;

                    case DateTokenKind.EraYear:
                        // Only the Japanese locale and calendar count years from the start of the era, all others print the year
                        if (isJapanesePrefix)
                            AppendPrefixYear(result, numerals, () => AppendJapanesePrefixYear(result, year, month, day));
                        else if (node.Calendar == DateCalendar.TaiwanPrefix)
                            AppendPrefixYear(result, numerals, () => AppendShortYear(result, year));
                        else if (hasJapaneseEras && JapaneseEra.TryGet(date.AdjustedDateTime, out var japaneseEra))
                            AppendEraYear(result, date.Year - japaneseEra.StartYear + 1, token.Digits, hasFirstYearName, numerals);
                        else
                            AppendPadded(result, year, 4, numerals);

                        break;

                    case DateTokenKind.ThaiDay:
                        AppendThaiDigits(result, day, token.Digits);
                        break;

                    case DateTokenKind.ThaiMonth:
                        AppendThaiDigits(result, month, token.Digits);
                        break;

                    case DateTokenKind.ThaiWeekday:
                        result.Append(LocaleCode.GetThaiNames().GetAbbreviatedDayName(date.DayOfWeek));
                        break;

                    case DateTokenKind.AmPm:
                        result.Append(GetAmPmDesignator(date.Hour, node, culture));
                        break;

                    case DateTokenKind.AmPmShort:
                        if (LocaleCode.GetDateTimeFormat(lcid, node.TagIndex) != null)
                            result.Append(GetAmPmDesignator(date.Hour, node, culture));
                        else
                            result.Append(token.Text[date.Hour < 12 ? 0 : 2]);

                        break;

                    case DateTokenKind.SubSecond:
                        var subSecondStart = result.Length;
                        AppendSubSeconds(result, date.Millisecond, token.Digits);
                        numerals?.ReplaceDigits(result, subSecondStart);
                        break;

                    case DateTokenKind.SystemDate:
                        result.Append(date.ToLongDateString(culture));
                        break;

                    case DateTokenKind.SystemTime:
                        result.Append(date.ToString(culture.DateTimeFormat.LongTimePattern, culture));
                        break;

                    case DateTokenKind.Elapsed:
                        AppendElapsedTime(result, hasReadDate ? GetRestOfDate(days, fractionDigits) : roundedDays, token, numerals, fractionDigits);
                        break;

                    case DateTokenKind.General:
                        result.Append(FormatGeneralNumber(date != null ? GetRestOfDate(days, fractionDigits) : days, node, culture));
                        break;

                    case DateTokenKind.DateSeparator:
                        result.Append(culture.DateTimeFormat.DateSeparator);
                        break;

                    case DateTokenKind.Comma:
                        result.Append(',');
                        break;

                    default:
                        result.Append(token.Text);
                        break;
                }
            }

            return StringBuilderCache.GetStringAndRelease(result);
        }

        private static void AppendThaiDigits(StringBuilder result, int value, int digits)
        {
            const int ThaiZero = 0x0E50;
            var start = result.Length;
            AppendPadded(result, value, digits);
            for (var i = start; i < result.Length; i++)
                result[i] = (char)(result[i] - '0' + ThaiZero);
        }

        /// <summary>
        /// Appends the year of a Japanese era. The first year can have the name 元, which is gannen. Excel shows the digit one instead where date codes show words.
        /// </summary>
        private static void AppendEraYear(StringBuilder result, int year, int digits, bool hasFirstYearName, NumeralSystem numerals)
        {
            if (year == 1 && hasFirstYearName)
                result.Append(numerals != null && numerals.HasDateWords ? NumeralSystem.GetDigit(numerals, '1') : '元');
            else
                AppendPadded(result, year, digits, numerals);
        }

        /// <summary>
        /// Appends what "bb" shows in a numeral system with words. Excel has a defect there: the two digits of the year replace the two characters before them, and then appear again.
        /// </summary>
        private static void AppendRepeatedYear(StringBuilder result, int year, NumeralSystem numerals)
        {
            result.Length = Math.Max(0, result.Length - 2);
            var start = result.Length;
            AppendPadded(result, year, 2);
            AppendPadded(result, year, 2);
            numerals.ReplaceDigits(result, start);
        }

        private static void AppendPrefixYear(StringBuilder result, NumeralSystem numerals, Action append)
        {
            var start = result.Length;
            append();
            numerals?.ReplaceDigits(result, start);
        }

        private static void AppendEraName(StringBuilder result, JapaneseEra era, int digits)
        {
            result.Append(digits == 1 ? era.Initial : digits == 2 ? era.ShortName : era.Name);
        }

        /// <summary>
        /// Appends the year of the calendar 03 after B2. Excel takes the year of an era, such as 2 for 2020, as a year of the usual calendar and shows the year of its era. The number has no sign and 32 bits, so 2 is 4294965431.
        /// </summary>
        private static void AppendJapanesePrefixYear(StringBuilder result, int year, int month, int day)
        {
            var eraYear = unchecked((uint)(year - JapaneseEra.GetForPrefix(year, month, day).StartYear + 1));
            result.Append(eraYear.ToString("00", CultureInfo.InvariantCulture));
        }

        /// <summary>
        /// Appends a year of the calendars 03 and 04 after B2. Excel shows a zero and the first digit of a year before 1000, likely a defect of it.
        /// </summary>
        private static void AppendShortYear(StringBuilder result, int year)
        {
            const int FirstWholeYear = 1000;
            var text = year.ToString(CultureInfo.InvariantCulture);
            if (year < FirstWholeYear)
                result.Append('0').Append(text[0]);
            else
                result.Append(text);
        }

        /// <summary>
        /// The date texts of the locale in a [$-XXX] code, or of the culture if the format has none.
        /// </summary>
        private static DateTimeFormatInfo GetDateTimeFormat(Section node, CultureInfo culture)
        {
            return LocaleCode.GetDateTimeFormat(node.Lcid, node.TagIndex) ?? culture.DateTimeFormat;
        }

        /// <summary>
        /// The names of months and weekdays for a code of a section: those of the calendar or the locale in a [$-XXX] code, or of the culture if the format has none.
        /// After B2 they are in the language of the calendar where Excel does not show the names of the locale code, and the real weekday is Arabic.
        /// </summary>
        private static DateTimeFormatInfo GetDateNames(Section node, DateToken token, CultureInfo culture, int year)
        {
            if (token.PrefixName == HijriPrefixName.RealWeekday)
                return LocaleCode.GetRealWeekdayNames();

            if (token.PrefixName > HijriPrefixName.Locale)
                return LocaleCode.GetHijriPrefixNames(node.Lcid);

            var isCommonYear = node.Calendar == DateCalendar.Hebrew && !HebrewCalendar.IsLeapYear(year);
            return LocaleCode.GetDateNames(node, isCommonYear) ?? culture.DateTimeFormat;
        }

        /// <summary>
        /// The name that "mmmm" shows, in the case that the private part of the language tag asks for.
        /// </summary>
        private static string GetMonthName(Section node, DateToken token, CultureInfo culture, int year, int month)
        {
            var name = GetName(GetDateNames(node, token, culture, year).MonthNames, month);
            return node.Calendar == DateCalendar.HijriPrefix || token.PrefixName > HijriPrefixName.Locale ? name : LocaleCode.ChangeMonthCase(name, month, node);
        }

        /// <summary>
        /// The name of a month. A lunar calendar has a month 14 on one day of some years, such as 18 February 1905. Excel shows the name of the month 13 for it.
        /// </summary>
        private static string GetName(string[] names, int month)
        {
            return names[Math.Min(month, names.Length) - 1];
        }

        /// <summary>
        /// Whether a code shows a name of the Hebrew calendar, and not a name of the culture for the number of the month.
        /// </summary>
        private static bool HasHebrewNames(Section node)
        {
            return node.Calendar == DateCalendar.Hebrew && LocaleCode.GetDateNames(node, false) != null;
        }

        /// <summary>
        /// Appends what "mmmmm" shows for the name of a month: its first letter, or the whole name of a Hebrew month.
        /// </summary>
        private static void AppendMonthInitial(StringBuilder result, string name, bool hasWholeName)
        {
            if (hasWholeName)
            {
                result.Append(name);
            }
            else if (name.Length == 0)
            {
                // Excel shows the end of the text for a month 13 that has no name
                result.Append('\0');
            }
            else if (!char.IsSurrogate(name[0]))
            {
                // Excel shows nothing for a first letter that takes two UTF-16 code units
                result.Append(name[0]);
            }
        }

        /// <summary>
        /// The AM or PM designator, which is AM or PM if the locale has none.
        /// </summary>
        private static string GetAmPmDesignator(int hour, Section node, CultureInfo culture)
        {
            var format = GetDateTimeFormat(node, culture);
            var designator = hour < 12 ? format.AMDesignator : format.PMDesignator;
            return string.IsNullOrEmpty(designator) ? (hour < 12 ? "AM" : "PM") : designator;
        }

        private static readonly long[] PowersOfTen = { 1, 10, 100, 1000, 10000, 100000, 1000000, 10000000, 100000000, 1000000000 };

        private static readonly string[] PaddedFormats = { "D0", "D1", "D2", "D3", "D4", "D5", "D6", "D7", "D8", "D9" };

        /// <summary>
        /// Appends the number of a date code in the digits or words of the section, see <see cref="AppendPadded(StringBuilder, long, int)"/>.
        /// </summary>
        private static void AppendPadded(StringBuilder result, long value, int digits, NumeralSystem numerals)
        {
            var start = result.Length;
            AppendPadded(result, value, digits);
            numerals?.ReplaceDateNumber(result, start);
        }

        /// <summary>
        /// Appends a number left-padded with zeros to at least the given number of digits, like ToString("D" + digits) does.
        /// </summary>
        private static void AppendPadded(StringBuilder result, long value, int digits)
        {
            if (value >= 0 && digits < PowersOfTen.Length && value < PowersOfTen[digits])
            {
                for (var place = digits - 1; place >= 0; place--)
                    result.Append((char)('0' + value / PowersOfTen[place] % 10));

                return;
            }

            result.Append(value.ToString(digits < PaddedFormats.Length ? PaddedFormats[digits] : "D" + digits.ToString(CultureInfo.InvariantCulture)));
        }

        /// <summary>
        /// Appends the fractional seconds with exactly as many digits as the format asks for.
        /// The value is expected to be rounded already by RoundDays.
        /// </summary>
        static void AppendSubSeconds(StringBuilder result, int milliseconds, int digits)
        {
            if (milliseconds < 0 || milliseconds > 999)
            {
                result.Append("." + milliseconds.ToString("D3", CultureInfo.InvariantCulture).Substring(0, Math.Min(digits, 3)).PadRight(digits, '0'));
                return;
            }

            result.Append('.');
            for (var i = 0; i < digits; i++)
            {
                result.Append(i == 0 ? (char)('0' + milliseconds / 100) :
                              i == 1 ? (char)('0' + milliseconds / 10 % 10) :
                              i == 2 ? (char)('0' + milliseconds % 10) : '0');
            }
        }

        static string FormatNumber(double value, DecimalSection format, NumeralSystem numerals, CultureInfo culture)
        {
            // NaN and infinity have no digits to lay out
            if (double.IsNaN(value) || double.IsInfinity(value))
                return value.ToString(culture);

            var decimals = format.AfterDecimal != null ? GetDigitCount(format.AfterDecimal) : 0;
            var valueString = RoundToFixed(Math.Abs(value), format.PowerOfTen, decimals);

            // A number that rounds to zero has no sign
            var sign = value < 0 && valueString.AsSpan().IndexOfAnyInRange('1', '9') >= 0;

            var result = StringBuilderCache.Acquire();
            FormatNumber(valueString, sign, format.BeforeDecimal, format.DecimalSeparator, format.AfterDecimal, format.ThousandSeparator, numerals, culture, result);
            var text = StringBuilderCache.GetStringAndRelease(result);
            return text.Length > MaxTextLength ? null : text;
        }

        /// <summary>
        /// Lays out a number that is rounded already, with a point before its decimals if it has any.
        /// </summary>
        static void FormatNumber(string valueString, bool sign, List<string> beforeDecimal, bool decimalSeparator, List<string> afterDecimal, bool thousandSeparator, NumeralSystem numerals, CultureInfo culture, StringBuilder result)
        {
            var decimalPoint = valueString.IndexOf('.');
            var thousandsString = decimalPoint < 0 ? valueString : valueString.Substring(0, decimalPoint);
            var decimalString = decimalPoint < 0 ? "" : valueString.Substring(decimalPoint + 1).TrimEnd('0');

            if (sign)
            {
                result.Append("-");
            }

            if (beforeDecimal != null)
            {
                // Without a placeholder, as in the format "1", there is no place for the digits
                if (beforeDecimal.Exists(Token.IsPlaceholder))
                    FormatThousands(thousandsString, thousandSeparator, false, beforeDecimal, numerals, culture, result);
                else
                    result.Append(GetLiterals(beforeDecimal));
            }

            if (decimalSeparator) { 
                result.Append(culture.NumberFormat.NumberDecimalSeparator);
            }

            if (afterDecimal != null)
            {
                FormatDecimals(decimalString, afterDecimal, numerals, result);
            }
        }

        // "F0" to "F15", so the common digit counts do not build a format string on every call
        private static readonly string[] FixedFormats =
        {
            "F0", "F1", "F2", "F3", "F4", "F5", "F6", "F7", "F8", "F9", "F10", "F11", "F12", "F13", "F14", "F15"
        };

        private static readonly double[] Pow10 =
        {
            1e0, 1e1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e10, 1e11, 1e12, 1e13, 1e14, 1e15
        };

        /// <summary>
        /// Formats a non-negative value times a power of ten with a fixed number of decimals, rounding half away from zero like Excel.
        /// The double is first reduced to 15 significant digits, as Excel does, so 2.675 rounds to 2.68.
        /// </summary>
        static string RoundToFixed(double value, int powerOfTen, int digits)
        {
            // Double.ToString("F") is exact, so it only disagrees with Excel's 15 digit rounding at or very near a tie.
            // Away from a tie the plain format gives the same digits and skips the decimal digits below.
            // The scaled value stays under 1e9, which keeps the error in its fractional part well below the margin.
            if (digits < FixedFormats.Length && Math.Abs(powerOfTen) < Pow10.Length)
            {
                var shifted = powerOfTen < 0 ? value / Pow10[-powerOfTen] : value * Pow10[powerOfTen];
                var scaled = shifted * Pow10[digits];
                if (scaled < 1e9)
                {
                    var fraction = scaled - Math.Floor(scaled);
                    if (Math.Abs(fraction - 0.5) > 1e-6)
                        return shifted.ToString(FixedFormats[digits], CultureInfo.InvariantCulture);
                }
            }

            return SignificantDigits.FromDouble(value).Scale(powerOfTen).ToFixed(digits);
        }

        /// <summary>
        /// Prints right-aligned, left-padded integer before the decimal separator. With optional most-significant zero.
        /// </summary>
        public static void FormatThousands(string valueString, bool thousandSeparator, bool significantZero, List<string> tokens, NumeralSystem numerals, CultureInfo culture, StringBuilder result)
        {
            var significant = false;
            var formatDigits = GetDigitCount(tokens);
            valueString = valueString.PadLeft(formatDigits, '0');

            // Print literals occurring before any placeholders
            var tokenIndex = 0;
            for (; tokenIndex < tokens.Count; tokenIndex++)
            {
                var token = tokens[tokenIndex];
                if (Token.IsPlaceholder(token))
                    break;
                else
                    FormatLiteral(token, result);
            }

            // Print value digits until there are as many digits remaining as there are placeholders
            var digitIndex = 0;
            for (; digitIndex < (valueString.Length - formatDigits); digitIndex++)
            {
                significant = true;
                result.Append(NumeralSystem.GetDigit(numerals, valueString[digitIndex]));

                if (thousandSeparator)
                    FormatThousandSeparator(valueString, digitIndex, culture.NumberFormat.NumberGroupSeparator, result);
            }

            // Print remaining value digits and format literals
            for (; tokenIndex < tokens.Count; ++tokenIndex)
            {
                var token = tokens[tokenIndex];
                if (Token.IsPlaceholder(token))
                {
                    var c = valueString[digitIndex];
                    if (c != '0' || (significantZero && digitIndex == valueString.Length - 1)) significant = true;

                    FormatPlaceholder(token, c, significant, numerals, result);

                    if (thousandSeparator && (significant || token.Equals("0")))
                        FormatThousandSeparator(valueString, digitIndex, culture.NumberFormat.NumberGroupSeparator, result);
                    else if (thousandSeparator && token.Equals("?"))
                        FormatThousandSeparator(valueString, digitIndex, " ", result);

                    digitIndex++;
                }
                else
                {
                    FormatLiteral(token, result);
                }
            }
        }

        static void FormatThousandSeparator(string valueString, int digit, string separator, StringBuilder result)
        {
            var positionInTens = valueString.Length - 1 - digit;
            if (positionInTens > 0 && (positionInTens % 3) == 0)
            {
                result.Append(separator);
            }
        }

        /// <summary>
        /// Prints left-aligned, right-padded integer after the decimal separator. Does not print significant zero.
        /// </summary>
        public static void FormatDecimals(string valueString, List<string> tokens, NumeralSystem numerals, StringBuilder result)
        {
            var significant = true;
            var unpaddedDigits = valueString.Length;
            var formatDigits = GetDigitCount(tokens);

            valueString = valueString.PadRight(formatDigits, '0');

            // Print all format digits
            var valueIndex = 0;
            for (var tokenIndex = 0; tokenIndex < tokens.Count; ++tokenIndex)
            {
                var token = tokens[tokenIndex];
                if (Token.IsPlaceholder(token))
                {
                    var c = valueString[valueIndex];
                    significant = valueIndex < unpaddedDigits;

                    FormatPlaceholder(token, c, significant, numerals, result);
                    valueIndex++;
                }
                else
                {
                    FormatLiteral(token, result);
                }
            }
        }

        static string FormatExponential(double value, Section format, CultureInfo culture)
        {
            // NaN and infinity have no digits to lay out
            if (double.IsNaN(value) || double.IsInfinity(value))
                return value.ToString(culture);

            // The application shall display a number to the right of 
            // the "E" symbol that corresponds to the number of places that 
            // the decimal point was moved. 

            var node = format.Exponential;
            var baseDigits = node.BeforeDecimal != null ? GetDigitCount(node.BeforeDecimal) : 0;
            var decimals = node.AfterDecimal != null ? GetDigitCount(node.AfterDecimal) : 0;
            if (node.ThousandSeparator)
                baseDigits = Math.Max(baseDigits, 4);

            // How far one step of the exponent moves the decimal point
            var step = Math.Max(baseDigits, 1);

            var exponent = 0;
            string mantissa;
            var beforeDecimal = node.BeforeDecimal;
            if (value == 0)
            {
                // Zero fills the whole mantissa: ##0.0E+0 shows 000.0E+0
                mantissa = new string('0', step);
                beforeDecimal = beforeDecimal?.ConvertAll(token => Token.IsPlaceholder(token) ? "0" : token);
            }
            else
            {
                var digits = SignificantDigits.FromDouble(value);

                // Without a placeholder before the decimal point the mantissa is under 1
                exponent = baseDigits == 0 ? digits.Exponent + 1 : (int)Math.Floor(digits.Exponent / (double)step) * step;
                mantissa = digits.Scale(-exponent).ToFixed(decimals);

                // Rounding the mantissa can carry it out of its range, 9.999 with 0.00E+00 becomes 10.00.
                // Move to the next exponent, as Excel does: 1.00E+01.
                if (GetWholeDigitCount(mantissa) > baseDigits)
                {
                    exponent += step;
                    mantissa = digits.Scale(-exponent).ToFixed(decimals);
                }
                else if (baseDigits == 0 && decimals == 0)
                {
                    // Excel's exponent for a mantissa without any digits that rounds to 0
                    exponent = 1;
                }
            }

            var result = StringBuilderCache.Acquire();
            FormatNumber(mantissa, value < 0, beforeDecimal, node.DecimalSeparator, node.AfterDecimal, node.ThousandSeparator, format.Numerals, culture, result);

            result.Append(node.ExponentialToken[0]);
            result.Append(GetLiterals(node.PowerPrefix));

            if (node.ExponentialToken[1] == '+' && exponent >= 0)
            {
                result.Append("+");
            }
            else if (exponent < 0)
            {
                result.Append("-");
            }

            if (node.Power.Exists(Token.IsPlaceholder))
                FormatThousands(Math.Abs(exponent).ToString(CultureInfo.InvariantCulture), node.ThousandSeparator, true, node.Power, format.Numerals, culture, result);
            else
                result.Append(GetLiterals(node.Power));

            if (node.PowerAfterDecimal != null)
            {
                result.Append(culture.NumberFormat.NumberDecimalSeparator);
                FormatDecimals("", node.PowerAfterDecimal, format.Numerals, result);
            }

            return StringBuilderCache.GetStringAndRelease(result);
        }

        /// <summary>
        /// The number of digits before the decimal point, or 0 if that part is zero.
        /// </summary>
        static int GetWholeDigitCount(string valueString)
        {
            var whole = valueString.AsSpan();
            var decimalPoint = whole.IndexOf('.');
            if (decimalPoint >= 0)
                whole = whole.Slice(0, decimalPoint);

            return whole.TrimStart('0').Length;
        }

        static string FormatFraction(double value, Section format, CultureInfo culture)
        {
            // NaN and infinity have no digits to lay out
            if (double.IsNaN(value) || double.IsInfinity(value))
                return value.ToString(culture);

            // Kept as double, a whole part can be larger than an int
            double integral = 0;
            double numerator;
            int denominator;

            bool sign = value < 0;

            // Excel keeps a constant denominator in 16 bits, so 70000 is 4464. A result of 0, or one from 32769 up,
            // makes Excel approximate as for ? digits: 65535 as for "?/?", 65534 as for "?/??", the rest as for 7 digits.
            var constant = (int)(format.Fraction.DenominatorValue % 65536);
            var dividesByConstant = constant >= 1 && constant <= 32768;

            // Excel shows 0 for a value that overflows a double when it is scaled, or that reaches 2^1023 when it is multiplied by the denominator
            value = Math.Abs(value) * format.Fraction.Scale;
            if (double.IsInfinity(value) || (format.Fraction.IntegerPart == null && dividesByConstant && value * constant >= 8.98846567431158E+307))
                value = 0;

            // Excel shows the whole part of the value rounded to 15 digits, but takes the fraction from the value as it is.
            // So 123456789012345.6 with "# ?/?" is 123456789012346 3/5. A fraction that carries has its whole part in integral.
            var whole = value;

            if (format.Fraction.IntegerPart != null)
            {
                // Too long for the 255 characters that Excel can show
                if (value >= 1E+255)
                    return null;

                // The fraction comes from the value as it is, but the integer part from the value rounded to 15 digits
                integral = Math.Truncate(value);
                value -= integral;
            }
            else if (value >= int.MaxValue)
            {
                // Excel cannot show this fraction and gives #####. The library shows the plain value.
                return null;
            }

            if (dividesByConstant)
            {
                denominator = constant;
                var rr = Math.Round(ScaleUpByEpsilon(value) * denominator, MidpointRounding.AwayFromZero);

                // Excel keeps this numerator in 16 bits too, before any carry, and shows ##### when it does not fit. The library shows the plain value.
                if (rr > short.MaxValue)
                    return null;

                // Without an integer part the fraction stays improper (7/4). With one, a carry (3/3) goes to the integer part.
                if (format.Fraction.IntegerPart != null)
                {
                    if (denominator == 1)
                    {
                        // A denominator of 1 leaves no fraction, and Excel rounds the whole value as the format "0" does
                        integral = double.Parse(RoundToFixed(integral + value, 0, 0), CultureInfo.InvariantCulture);
                        whole = integral;
                        rr = 0;
                    }

                    var carry = Math.Floor(rr / denominator);
                    integral += carry;
                    rr -= carry * denominator;
                    if (carry > 0)
                        whole = integral;
                }

                numerator = rr;
            }
            else
            {
                var denominatorDigits = format.Fraction.DenominatorConstant == 0 ? GetDigitCount(format.Fraction.Denominator)
                    : constant == 0 ? 7
                    : 65536 - constant;
                denominatorDigits = Math.Min(denominatorDigits, 7);
                GetFraction(value, (int)Math.Pow(10, denominatorDigits) - 1, out numerator, out denominator);

                if (format.Fraction.IntegerPart != null && numerator >= denominator)
                {
                    integral += Math.Floor(numerator / denominator);
                    whole = integral;
                    numerator = 0;
                    denominator = 1;
                }
            }

            // Don't hide fraction if at least one zero in the numerator format
            var hideFraction = (format.Fraction.IntegerPart != null && numerator == 0 && !format.Fraction.HasZeroInNumerator);

            var result = StringBuilderCache.Acquire();

            // Without an integer part, a fraction that rounds to 0/8 has no sign. With one, -0.01 with "# ?/8" keeps it.
            if (sign && (format.Fraction.IntegerPart != null || numerator != 0))
                result.Append("-");

            // Print integer part with significant zero if fraction part is hidden
            var integerSuffix = string.Empty;
            if (format.Fraction.IntegerPart != null)
            {
                var lastPlaceholder = format.Fraction.IntegerPart.FindLast(Token.IsPlaceholder);
                var firstNumeratorPlaceholder = format.Fraction.Numerator.Find(Token.IsPlaceholder);

                // Excel shows the 0 of "0 0/8" too, but not for a last # directly before a numerator that starts with 0, as in "# 0/8"
                var significantZero = numerator == 0 && !(lastPlaceholder == "#" && firstNumeratorPlaceholder == "0");
                FormatThousands(SignificantDigits.FromDouble(whole).ToWhole(), format.Fraction.ThousandSeparator, significantZero, format.Fraction.IntegerPart, format.Numerals, culture, result);

                // Excel keeps the usual 0 where a # shows a zero, also next to a fraction that it shows as in "# ?0/8"
                if (significantZero && integral == 0 && lastPlaceholder == "#" && format.Numerals != null)
                    result[result.Length - 1] = '0';

                // After an integer part that shows no 0, Excel keeps the literals if the last integer placeholder is 0. It blanks them if that is ? or the numerator starts with ?, and drops them otherwise.
                // It cannot show the value then if it added the numerator's placeholder. With a numerator of only digits, it keeps the literals.
                integerSuffix = GetLiterals(format.Fraction.IntegerSuffix);
                if (!significantZero && integral == 0 && lastPlaceholder != "0" && firstNumeratorPlaceholder != null)
                {
                    if (format.Fraction.AfterImpliedNumerator != null)
                    {
                        StringBuilderCache.GetStringAndRelease(result);
                        return null;
                    }

                    var blank = lastPlaceholder == "?" || firstNumeratorPlaceholder == "?";
                    integerSuffix = blank ? new string(' ', integerSuffix.Length) : string.Empty;
                }
            }

            var numeratorString = Math.Abs(numerator).ToString("F0", CultureInfo.InvariantCulture);
            var denominatorString = denominator.ToString("F0", CultureInfo.InvariantCulture);

            var fraction = new StringBuilder();

            if (format.Fraction.Numerator.Exists(Token.IsPlaceholder))
                FormatThousands(numeratorString, false, true, format.Fraction.Numerator, format.Numerals, culture, fraction);
            else
                fraction.Append(GetLiterals(format.Fraction.Numerator));

            FormatFractionSuffix(format.Fraction.AfterImpliedNumerator, new DenominatorSuffixWriter(string.Empty, 0, 0, false), format.Numerals, fraction);

            fraction.Append("/");

            if (format.Fraction.DenominatorPrefix != null)
                FormatThousands("", false, false, format.Fraction.DenominatorPrefix, format.Numerals, culture, fraction);

            var denominatorStart = fraction.Length;
            DenominatorSuffixWriter suffixWriter;
            var groupSeparator = format.Fraction.ThousandSeparator ? culture.NumberFormat.NumberGroupSeparator : null;
            var padded = format.Fraction.IntegerPart?.FindLast(Token.IsPlaceholder) == "?" || format.Fraction.HasSpaceInNumerator;
            if (format.Fraction.DenominatorConstant != 0)
            {
                // Excel shows one digit of the constant as written for each digit of the denominator it used.
                // A ? that ends the integer part or is in the numerator pads the unused digits with spaces. Without one, extra denominator digits follow, unless there is a decimal point before the slash.
                var constantString = string.Concat(format.Fraction.Denominator);
                var shown = Math.Min(denominatorString.Length, constantString.Length);
                fraction.Append(constantString, 0, shown);
                if (padded)
                    fraction.Append(' ', constantString.Length - shown);

                if (padded || format.Fraction.HasDecimalPoint)
                {
                    suffixWriter = new DenominatorSuffixWriter(denominatorString.Substring(shown), constantString.Length - shown, 0, format.Fraction.HasDecimalPoint, groupSeparator);
                }
                else
                {
                    fraction.Append(denominatorString, shown, denominatorString.Length - shown);
                    suffixWriter = new DenominatorSuffixWriter(string.Empty, 0, 0, false, groupSeparator);
                }
            }
            else if (format.Fraction.HasDecimalPoint)
            {
                FormatDenominatorAfterPoint(denominatorString, format.Fraction.Denominator, fraction, out var unused);
                suffixWriter = new DenominatorSuffixWriter(string.Empty, unused, 0, true);
            }
            else
            {
                FormatDenominator(denominatorString, format.Fraction.Denominator, fraction, out var blanks, out var zeros);
                suffixWriter = new DenominatorSuffixWriter(string.Empty, blanks, zeros, false, groupSeparator);
            }

            format.Numerals?.ReplaceDigits(fraction, denominatorStart);
            var hiddenEnd = FormatFractionSuffix(format.Fraction.DenominatorSuffix, suffixWriter, format.Numerals, fraction);
            if (suffixWriter.IsUnprintable)
            {
                StringBuilderCache.GetStringAndRelease(result);
                return null;
            }

            // Excel cannot show more than 255 characters, and counts a hidden fraction in full
            var fullLength = result.Length + integerSuffix.Length + fraction.Length;

            if (hideFraction)
                result.Append(' ', GetHiddenWidth(format.Fraction, integerSuffix.Length, fraction.Length, denominatorStart, hiddenEnd));
            else
                result.Append(integerSuffix).Append(fraction);

            var fractionSuffixStart = result.Length;
            hiddenEnd = FormatFractionSuffix(format.Fraction.FractionSuffix, suffixWriter, format.Numerals, result);
            fullLength += result.Length - fractionSuffixStart;

            if (hideFraction)
            {
                // Without a ? to pad it, a hidden fraction leaves no spaces
                var hiddenLength = hiddenEnd - fractionSuffixStart;
                result.Remove(fractionSuffixStart, hiddenLength);
                if (padded)
                    result.Insert(fractionSuffixStart, " ", hiddenLength);
            }

            var text = StringBuilderCache.GetStringAndRelease(result);
            return fullLength > MaxTextLength ? null : text;
        }

        /// <summary>
        /// Returns how many spaces a hidden fraction leaves.
        /// </summary>
        /// <param name="fraction">The format</param>
        /// <param name="literalsLength">The length of the literals before the fraction</param>
        /// <param name="length">The length of the fraction as it would print, up to the last placeholder of the section</param>
        /// <param name="denominatorStart">Where the denominator starts in the fraction</param>
        /// <param name="hiddenEnd">Where the text ends that the fraction drops when no ? pads it</param>
        static int GetHiddenWidth(FractionSection fraction, int literalsLength, int length, int denominatorStart, int hiddenEnd)
        {
            var firstBlank = fraction.Denominator.IndexOf("?");

            // Excel blanks a hidden fraction and the literals before it when a ? ends the integer part, is in the numerator or starts the denominator
            if (fraction.IntegerPart.FindLast(Token.IsPlaceholder) == "?" || fraction.HasSpaceInNumerator || firstBlank == 0)
                return literalsLength + length;

            // Otherwise it blanks from the first ? on. Before that ?, the denominator 1 printed only a zero for each 0, or its own digits after a decimal point.
            if (firstBlank > 0)
            {
                var beforeBlank = fraction.Denominator.GetRange(0, firstBlank);
                return length - denominatorStart - (fraction.HasDecimalPoint ? GetLengthAfterPoint(beforeBlank) : GetZeroCount(beforeBlank));
            }

            return length - hiddenEnd;
        }

        static int GetLengthAfterPoint(List<string> placeholders)
        {
            var text = new StringBuilder();
            FormatDenominatorAfterPoint("1", placeholders, text, out _);
            return text.Length;
        }

        static int FormatFractionSuffix(List<string> tokens, DenominatorSuffixWriter suffixWriter, NumeralSystem numerals, StringBuilder result)
        {
            return tokens == null ? result.Length : suffixWriter.Format(tokens, numerals, result);
        }

        /// <summary>
        /// Multiplies a non-negative value by 1 + 2^-52, as Excel does before it scales a fraction to a constant denominator.
        /// This is why 0.37499999999999994 with "?/4" is 2/4. Excel (32-bit) multiplies in x87 extended precision and then
        /// stores a double, so the result is rounded twice. The steps below give the same double.
        /// </summary>
        static double ScaleUpByEpsilon(double value)
        {
            // Zero has no mantissa to scale, and a value of 2^53 or more has no fraction part to round
            if (value < 2.2250738585072014E-308 || value >= 9007199254740992.0)
                return value;

            var bits = BitConverter.DoubleToInt64Bits(value);
            var mantissa = (bits & 0xFFFFFFFFFFFFFL) | 0x10000000000000L;

            // The exact product is the mantissa plus mantissa / 2^52 units in the last place, between 1 and 2 units.
            // Extended precision keeps 11 bits more than a double, so it holds that addend in 2048ths, rounded half to even.
            var addend = mantissa >> 41;
            var rest = mantissa & 0x1FFFFFFFFFFL;
            if (rest > 0x10000000000L || (rest == 0x10000000000L && (addend & 1) == 1))
                addend++;

            // The store to a double rounds the 2048ths to a whole unit. 3072 is one and a half units, a tie that goes to the even mantissa.
            long units;
            if (addend < 3072)
                units = 1;
            else if (addend > 3072)
                units = 2;
            else
                units = 2 - (mantissa & 1);

            // Adding to the bits steps to the next doubles. The largest mantissa is one unit under the next power of two, where a unit is twice as large.
            if (mantissa == 0x1FFFFFFFFFFFFFL)
                units = 1;

            return BitConverter.Int64BitsToDouble(bits + units);
        }

        // Adapted from ssf.js 'frac()' helper
        static void GetFraction(double x, int D, out double nom, out int den)
        {
            var sgn = x < 0 ? -1 : 1;
            var target = x * sgn;
            var B = target;
            var P_2 = 0.0;
            var P_1 = 1.0;
            var P = 0.0;
            var Q_2 = 1.0;
            var Q_1 = 0.0;
            var Q = 0.0;
            var A = Math.Floor(B);
            while (Q_1 < D)
            {
                A = Math.Floor(B);

                // Excel stops when the next term times the last numerator passes Int32. It keeps the last denominator and rounds the value to it,
                // which gives the last numerator again unless the value is halfway: 1500000000.5 is 1500000001/1.
                if (Q_1 > 0 && A * P_1 > int.MaxValue)
                {
                    Q = Q_1;
                    P = Math.Floor(target * Q + 0.5);
                    break;
                }

                P = A * P_1 + P_2;
                Q = A * Q_1 + Q_2;

                if ((B - A) < 0.00000005) break;
                B = 1 / (B - A);
                P_2 = P_1; P_1 = P;
                Q_2 = Q_1; Q_1 = Q;
            }
            if (Q > D) { if (Q_1 > D) { Q = Q_2; P = P_2; } else { Q = Q_1; P = P_1; } }
            nom = sgn * P;
            den = (int)Q;
        }

        /// <summary>
        /// Prints a denominator, which has at most as many digits as there are placeholders. Each ? takes the next digit,
        /// and the 0 and # are right-aligned to the digits that are left.
        /// </summary>
        /// <param name="digits">The digits of the denominator</param>
        /// <param name="placeholders">The placeholders of the denominator</param>
        /// <param name="result">Receives the text</param>
        /// <param name="blanks">The number of ? that printed a space</param>
        /// <param name="zeros">The number of ? that printed a zero. After a 0 or #, Excel does this once for each ? that was blank before.</param>
        static void FormatDenominator(string digits, List<string> placeholders, StringBuilder result, out int blanks, out int zeros)
        {
            var next = 0;
            var owed = 0;
            blanks = 0;
            zeros = 0;
            for (var i = 0; i < placeholders.Count; i++)
            {
                var token = placeholders[i];
                var left = digits.Length - next;
                if (left > 0 && (token == "?" || left >= placeholders.Count - i))
                {
                    result.Append(digits[next++]);
                }
                else if (token != "?")
                {
                    if (token == "0")
                        result.Append('0');

                    owed = blanks - zeros;
                }
                else if (owed > 0)
                {
                    result.Append('0');
                    owed--;
                    zeros++;
                }
                else
                {
                    result.Append(' ');
                    blanks++;
                }
            }
        }

        /// <summary>
        /// Prints a denominator when there is a decimal point before the slash. Its digits start at the first placeholder then, as decimals do.
        /// </summary>
        /// <param name="digits">The digits of the denominator</param>
        /// <param name="placeholders">The placeholders of the denominator</param>
        /// <param name="result">Receives the text</param>
        /// <param name="unused">The number of placeholders without a digit that nothing made up for</param>
        static void FormatDenominatorAfterPoint(string digits, List<string> placeholders, StringBuilder result, out int unused)
        {
            var writer = new DecimalPlaceholderWriter(digits, 0);
            foreach (var placeholder in placeholders)
                writer.Append(placeholder, result);

            unused = writer.Unmatched;
        }

        static void FormatPlaceholder(string token, char c, bool significant, NumeralSystem numerals, StringBuilder result)
        {
            c = NumeralSystem.GetDigit(numerals, c);
            if (token == "0")
            {
                if (significant)
                    result.Append(c);
                else
                    result.Append(NumeralSystem.GetDigit(numerals, '0'));
            }
            else if (token == "#")
            {
                if (significant)
                    result.Append(c);
            }
            else if (token == "?")
            {
                if (significant)
                    result.Append(c);
                else
                    result.Append(" ");
            }
        }

        static int GetDigitCount(List<string> tokens)
        {
            var counter = 0;
            foreach (var token in tokens)
            {
                if (Token.IsPlaceholder(token))
                {
                    counter++;
                }
            }
            return counter;
        }

        static int GetZeroCount(List<string> tokens)
        {
            var counter = 0;
            foreach (var token in tokens)
            {
                if (token == "0")
                {
                    counter++;
                }
            }
            return counter;
        }

        static string GetLiterals(List<string> tokens)
        {
            var result = new StringBuilder();
            foreach (var token in tokens)
                FormatLiteral(token, result);
            return result.ToString();
        }

        static void FormatLiteral(string token, StringBuilder result)
        {
            result.Append(GetLiteral(token));
        }

        /// <summary>
        /// The text a literal token prints: commas are skipped, fill characters too, and quotes and escapes are removed.
        /// </summary>
        internal static string GetLiteral(string token)
        {
            if (token == ",")
            {
                return string.Empty; // skip commas
            }

            // A * repeats the next character to fill the width of a cell. Text has no width, and Excel's TEXT function leaves the character out.
            if (token.Length == 2 && token[0] == '*')
            {
                return string.Empty;
            }

            if (token.Length == 2 && token[0] == '\\')
            {
                return token[1].ToString();
            }

            if (token.Length == 2 && token[0] == '_')
            {
                return " ";
            }

            if (token.Length > 0 && token[0] == '"')
            {
                return token.Substring(1, token.Length - 2);
            }

            return token;
        }
    }
}
