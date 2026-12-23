using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;

namespace ExcelNumberFormat
{
    static internal class Formatter
    {
        private const int JapaneseLcid = 0x411;

        /// <summary>
        /// The most characters Excel can show for a number. It shows ##### for a longer text.
        /// </summary>
        private const int MaxTextLength = 255;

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
                    return FormatNumber(ToDoubleHidingSign(value, node, culture), node.Number, culture);

                case SectionType.Date:
                case SectionType.Duration:
                    // A negative date or time shows its magnitude, and a minus sign where a number would show one.
                    // The 1900 date system has no negative dates (Excel shows #####), so there a date gets the serial as it is.
                    if (value.IsNegative && (isDate1904 || node.Type == SectionType.Duration))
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

                    if (!value.IsNegative)
                        return FormatGeneralText(value.ToString(culture), node.GeneralTextDateDurationParts);

                    // The minus sign goes before the whole section, its literals included: -5 with "a"General is -a5
                    var general = FormatGeneralText(value.Negate().ToString(culture), node.GeneralTextDateDurationParts);
                    if (node.HidesSign)
                        return general;
                    var sign = value.Kind == FormatValueKind.TimeSpan ? "-" : NumberFormatInfo.GetInstance(culture).NegativeSign;
                    return sign + general;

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
        /// </summary>
        static string FormatNumberWithAmPm(FormatValue value, Section node, CultureInfo culture, bool isDate1904)
        {
            if (value.Kind != FormatValueKind.Number || (value.IsNegative && node.HidesSign && !isDate1904))
                return null;

            var magnitude = value.IsNegative ? value.Negate() : value;
            if (!ExcelDateTime.TryConvert(RoundSeconds(magnitude, 0), isDate1904, culture, out var date))
                return null;

            var tokens = Parser.ReplaceAmPm(node.NumberWithAmPm, token =>
                FormatDate(date, DateToken.Create(new List<string>() { token }, out _), true, node.Lcid, culture));
            var section = new Section() { HidesSign = node.HidesSign };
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
            if (node.Type == SectionType.Duration && value.Kind == FormatValueKind.Number && IsElapsedTimeAlone(node.GeneralTextDateDurationParts))
                return FormatElapsedTime(value.Number, node.GeneralTextDateDurationParts);

            var digits = GetFractionDigits(node.GeneralTextDateDurationParts);
            value = RoundSeconds(value, digits);
            if (node.Type == SectionType.Duration)
            {
                var timeSpan = value.Kind == FormatValueKind.TimeSpan ? value.TimeSpan : DaysToTimeSpan(value.Number, digits);
                return FormatTimeSpan(timeSpan, node, culture, isDate1904);
            }

            if (!ExcelDateTime.TryConvert(value, isDate1904, culture, out var excelDateTime))
                throw new FormatException("Unexpected date value");

            // System long date/time: the rest of the format is ignored
            if (node.Lcid == 0xF800)
                return excelDateTime.ToString(culture.DateTimeFormat.LongDatePattern, culture);
            if (node.Lcid == 0xF400)
                return excelDateTime.ToString(culture.DateTimeFormat.LongTimePattern, culture);

            return FormatDate(excelDateTime, node.DateTokens, node.DateContainsAmPm, node.Lcid, culture);
        }

        static bool IsElapsedTimeAlone(List<string> tokens)
        {
            return tokens.FindAll(token => Token.IsDatePart(token) || Token.IsSubSecond(token)).Count == 1;
        }

        /// <summary>
        /// Formats a day count with one elapsed time such as [h] and literals. Excel has no upper limit here, unlike for a date or a clock time.
        /// It rounds to whole seconds, cuts to whole units, and then shows 15 significant digits as for any number.
        /// </summary>
        static string FormatElapsedTime(double days, List<string> tokens)
        {
            var seconds = Math.Round(days * 86400, MidpointRounding.AwayFromZero);
            if (!double.IsFinite(seconds))
                throw new FormatException("Not a duration");

            var result = StringBuilderCache.Acquire();
            foreach (var token in tokens)
            {
                if (!Token.IsDurationPart(token))
                {
                    FormatLiteral(token, result);
                    continue;
                }

                var unit = char.ToLowerInvariant(token[1]);
                var secondsPerUnit = unit == 'h' ? 3600 : unit == 'm' ? 60 : 1;
                result.Append(RoundToFixed(Math.Floor(seconds / secondsPerUnit), 0, 0).PadLeft(token.Length - 2, '0'));
            }

            var text = StringBuilderCache.GetStringAndRelease(result);
            if (text.Length > MaxTextLength)
                throw new FormatException("Too long for a cell");

            return text;
        }

        /// <summary>
        /// A day count already rounded to the displayed digits, as a duration. It goes through the whole number of displayed
        /// units, because days times ticks per day can fall a tick short past about 1e4 days, and the [s] token then drops a second.
        /// </summary>
        static TimeSpan DaysToTimeSpan(double days, int digits)
        {
            var unitsPerSecond = PowersOfTen[digits];
            var units = Math.Round(days * 86400 * unitsPerSecond);
            return TimeSpan.FromTicks(checked((long)units * (TimeSpan.TicksPerSecond / unitsPerSecond)));
        }

        /// <summary>
        /// Number of fractional second digits requested by a ".0" token, or 0 if there is none. Excel supports up to 3.
        /// </summary>
        static int GetFractionDigits(List<string> tokens)
        {
            var digits = 0;
            foreach (var token in tokens)
            {
                if (Token.IsSubSecond(token))
                    digits = Math.Min(token.Length - 1, 3);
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
                    return FormatValue.FromDouble(digits == 0 ? RoundToSecond(value.Number) : RoundSubSeconds(value.Number, digits));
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
        /// Rounds a numeric day count to whole seconds, half away from zero.
        /// At an exact half second Excel follows no rule found: of 223 recorded ties this matches 186 for [s] and 141 for
        /// the time of day, more in all than rounding the exact value of the double or its 15 significant digits.
        /// </summary>
        static double RoundToSecond(double days)
        {
            return Math.Round(days * 86400, MidpointRounding.AwayFromZero) / 86400;
        }

        /// <summary>
        /// Rounds a numeric day count to a whole number of 10^-digits seconds, half away from zero on the exact value of the double.
        /// Excel does the same: 3661.25 seconds is stored just below .25 and shows as .2, while 12.35 is stored just above and shows as .4.
        /// </summary>
        static double RoundSubSeconds(double value, int digits)
        {
            if (double.IsNaN(value) || double.IsInfinity(value) || Math.Abs(value) > 1e7)
                return value;

            // |value| = mantissa * 2^exponent
            var bits = BitConverter.DoubleToInt64Bits(Math.Abs(value));
            var exponent = (int)((bits >> 52) & 0x7FF);
            var mantissa = bits & 0xFFFFFFFFFFFFFL;
            if (exponent == 0)
                exponent++;
            else
                mantissa |= 1L << 52;
            exponent -= 1075;

            // Units per day: 86400 seconds, each split in 10^digits parts. The mantissa has 53 bits and the
            // units per day fit in 27, so the product fits in a UInt128 and nothing is allocated.
            var unitsPerDay = 86400UL * (digits == 1 ? 10UL : digits == 2 ? 100UL : 1000UL);
            var numerator = (UInt128)(ulong)mantissa * unitsPerDay;

            // The guard above keeps the value under 1e7 days, so the exponent is always negative here
            var shift = -exponent;
            ulong units;
            if (shift > 120)
            {
                // The value is far below one unit
                units = 0;
            }
            else
            {
                var denominator = UInt128.One << shift;
                units = (ulong)((numerator * 2 + denominator) / (denominator * 2));
            }

            var rounded = (double)units / (double)unitsPerDay;
            return value < 0 ? -rounded : rounded;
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

        private static string FormatTimeSpan(TimeSpan timeSpan, Section node, CultureInfo culture, bool isDate1904)
        {
            var tokens = node.GeneralTextDateDurationParts;

            // Day 0 is a Saturday, or a Friday in the 1904 date system
            var dayOfWeek = (DayOfWeek)((timeSpan.Days + (isDate1904 ? 5 : 6)) % 7);

            // NOTE/TODO: assumes there is exactly one [hh], [mm] or [ss] using the integer part of TimeSpan.TotalXXX when formatting.
            // The timeSpan input is then truncated to the remainder fraction, which is used to format mm and/or ss.
            var result = StringBuilderCache.Acquire();
            for (var i = 0; i < tokens.Count; i++)
            {
                var token = tokens[i];

                if (token.StartsWith("m", StringComparison.OrdinalIgnoreCase))
                {
                    var value = timeSpan.Minutes;
                    var digits = token.Length;
                    AppendPadded(result, value, digits);
                }
                else if (token.StartsWith("s", StringComparison.OrdinalIgnoreCase))
                {
                    AppendPadded(result, timeSpan.Seconds, token.Length);
                }
                else if (token.StartsWith("[h", StringComparison.OrdinalIgnoreCase))
                {
                    var value = timeSpan.Ticks / TimeSpan.TicksPerHour;
                    var digits = token.Length - 2;
                    AppendPadded(result, value, digits);
                    timeSpan = new TimeSpan(0, 0, timeSpan.Minutes, timeSpan.Seconds, timeSpan.Milliseconds);
                }
                else if (token.StartsWith("[m", StringComparison.OrdinalIgnoreCase))
                {
                    var value = timeSpan.Ticks / TimeSpan.TicksPerMinute;
                    var digits = token.Length - 2;
                    AppendPadded(result, value, digits);
                    timeSpan = new TimeSpan(0, 0, 0, timeSpan.Seconds, timeSpan.Milliseconds);
                }
                else if (token.StartsWith("[s", StringComparison.OrdinalIgnoreCase))
                {
                    // Integer ticks: TotalSeconds goes through a double, which past 2^53 ticks can cut a second
                    var value = timeSpan.Ticks / TimeSpan.TicksPerSecond;
                    var digits = token.Length - 2;
                    AppendPadded(result, value, digits);
                    timeSpan = new TimeSpan(0, 0, 0, 0, timeSpan.Milliseconds);
                }
                else if (Token.IsSubSecond(token)) {
                    AppendSubSeconds(result, timeSpan.Milliseconds, token.Length - 1);
                }
                else if (Token.IsWeekday(token))
                {
                    AppendWeekday(result, dayOfWeek, token.Length, node.Lcid, culture);
                }
                else
                {
                    FormatLiteral(token, result);
                }
            }

            return StringBuilderCache.GetStringAndRelease(result);
        }

        private static string FormatDate(ExcelDateTime date, DateToken[] tokens, bool containsAmPm, int lcid, CultureInfo culture)
        {
            var result = StringBuilderCache.Acquire();
            for (var i = 0; i < tokens.Length; i++)
            {
                var token = tokens[i];

                switch (token.Kind)
                {
                    case DateTokenKind.Year:
                        AppendPadded(result, token.Digits == 2 ? date.Year % 100 : date.Year, token.Digits);
                        break;

                    case DateTokenKind.Minute:
                        AppendPadded(result, date.Minute, token.Digits);
                        break;

                    case DateTokenKind.Month:
                        if (token.Digits == 3)
                        {
                            result.Append(culture.DateTimeFormat.AbbreviatedMonthNames[date.Month - 1]);
                        }
                        else if (token.Digits == 4)
                        {
                            result.Append(culture.DateTimeFormat.MonthNames[date.Month - 1]);
                        }
                        else if (token.Digits == 5)
                        {
                            result.Append(culture.DateTimeFormat.MonthNames[date.Month - 1][0]);
                        }
                        else
                        {
                            AppendPadded(result, date.Month, token.Digits);
                        }

                        break;

                    case DateTokenKind.Day:
                        if (token.Digits == 3)
                        {
                            // Sun-Sat
                            result.Append(culture.DateTimeFormat.AbbreviatedDayNames[(int)date.DayOfWeek]);
                        }
                        else if (token.Digits == 4)
                        {
                            // Sunday-Saturday
                            result.Append(culture.DateTimeFormat.DayNames[(int)date.DayOfWeek]);
                        }
                        else
                        {
                            AppendPadded(result, date.Day, token.Digits);
                        }

                        break;

                    case DateTokenKind.Weekday:
                        AppendWeekday(result, date.DayOfWeek, token.Digits, lcid, culture);
                        break;

                    case DateTokenKind.Hour:
                        AppendPadded(result, containsAmPm ? (date.Hour + 11) % 12 + 1 : date.Hour, token.Digits);
                        break;

                    case DateTokenKind.Second:
                        AppendPadded(result, date.Second, token.Digits);
                        break;

                    case DateTokenKind.Era:
                        if (lcid == JapaneseLcid && JapaneseEra.TryGet(date.AdjustedDateTime, out var japaneseEra))
                        {
                            result.Append(token.Digits == 1 ? japaneseEra.Initial : token.Digits == 2 ? japaneseEra.ShortName : japaneseEra.Name);
                            break;
                        }

                        var era = culture.DateTimeFormat.Calendar.GetEra(date.AdjustedDateTime);
                        if (token.Digits < 3)
                        {
                            result.Append(culture.DateTimeFormat.GetAbbreviatedEraName(era));
                        }
                        else
                        {
                            result.Append(culture.DateTimeFormat.GetEraName(era));
                        }

                        break;

                    case DateTokenKind.EraYear:
                        // Only the Japanese locale counts years from the start of the era, all others print the year
                        if (lcid == JapaneseLcid && JapaneseEra.TryGet(date.AdjustedDateTime, out japaneseEra))
                            AppendPadded(result, date.Year - japaneseEra.StartYear + 1, token.Digits);
                        else
                            AppendPadded(result, date.Year, 4);

                        break;

                    case DateTokenKind.AmPm:
                        result.Append(GetAmPmDesignator(date.Hour, lcid, culture));
                        break;

                    case DateTokenKind.AmPmShort:
                        if (lcid != 0)
                            result.Append(GetAmPmDesignator(date.Hour, lcid, culture));
                        else if (token.IsUpper)
                            result.Append(date.Hour < 12 ? 'A' : 'P');
                        else
                            result.Append(date.Hour < 12 ? 'a' : 'p');

                        break;

                    case DateTokenKind.SubSecond:
                        AppendSubSeconds(result, date.Millisecond, token.Digits);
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

        /// <summary>
        /// Appends the weekday of "aaa" or "aaaa". Unlike the names of ddd and dddd here, it follows the locale in a [$-XXX] code, as in Japanese dates.
        /// </summary>
        private static void AppendWeekday(StringBuilder result, DayOfWeek dayOfWeek, int digits, int lcid, CultureInfo culture)
        {
            var names = ((lcid != 0 ? GetLcidCulture(lcid) : null) ?? culture).DateTimeFormat;
            result.Append(digits == 3 ? names.GetAbbreviatedDayName(dayOfWeek) : names.GetDayName(dayOfWeek));
        }

        /// <summary>
        /// The AM or PM designator of the locale in a [$-XXX] code, or of the culture if the format has none.
        /// </summary>
        private static string GetAmPmDesignator(int hour, int lcid, CultureInfo culture)
        {
            var format = (lcid != 0 ? GetLcidCulture(lcid) : null) ?? culture;
            var designator = hour < 12 ? format.DateTimeFormat.AMDesignator : format.DateTimeFormat.PMDesignator;
            return string.IsNullOrEmpty(designator) ? (hour < 12 ? "AM" : "PM") : designator;
        }

        private static CultureInfo GetLcidCulture(int lcid)
        {
            // The language is in the low 16 bits, the rest selects calendar and numeral systems
            var language = lcid & 0xFFFF;
            if (language == 0)
                return null;

            try
            {
                return CultureInfo.GetCultureInfo(language);
            }
            catch (CultureNotFoundException)
            {
                return null;
            }
        }

        private static readonly long[] PowersOfTen = { 1, 10, 100, 1000, 10000, 100000, 1000000, 10000000, 100000000, 1000000000 };

        private static readonly string[] PaddedFormats = { "D0", "D1", "D2", "D3", "D4", "D5", "D6", "D7", "D8", "D9" };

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
        /// The value is expected to be rounded already by RoundSubSeconds.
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

        static string FormatNumber(double value, DecimalSection format, CultureInfo culture)
        {
            // NaN and infinity have no digits to lay out
            if (double.IsNaN(value) || double.IsInfinity(value))
                return value.ToString(culture);

            var decimals = format.AfterDecimal != null ? GetDigitCount(format.AfterDecimal) : 0;
            var valueString = RoundToFixed(Math.Abs(value), format.PowerOfTen, decimals);

            // A number that rounds to zero has no sign
            var sign = value < 0 && valueString.AsSpan().IndexOfAnyInRange('1', '9') >= 0;

            var result = StringBuilderCache.Acquire();
            FormatNumber(valueString, sign, format.BeforeDecimal, format.DecimalSeparator, format.AfterDecimal, format.ThousandSeparator, culture, result);
            var text = StringBuilderCache.GetStringAndRelease(result);
            return text.Length > MaxTextLength ? null : text;
        }

        /// <summary>
        /// Lays out a number that is rounded already, with a point before its decimals if it has any.
        /// </summary>
        static void FormatNumber(string valueString, bool sign, List<string> beforeDecimal, bool decimalSeparator, List<string> afterDecimal, bool thousandSeparator, CultureInfo culture, StringBuilder result)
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
                    FormatThousands(thousandsString, thousandSeparator, false, beforeDecimal, culture, result);
                else
                    result.Append(GetLiterals(beforeDecimal));
            }

            if (decimalSeparator) { 
                result.Append(culture.NumberFormat.NumberDecimalSeparator);
            }

            if (afterDecimal != null)
            {
                FormatDecimals(decimalString, afterDecimal, result);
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
        public static void FormatThousands(string valueString, bool thousandSeparator, bool significantZero, List<string> tokens, CultureInfo culture, StringBuilder result)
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
                result.Append(valueString[digitIndex]);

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

                    FormatPlaceholder(token, c, significant, result);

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
        public static void FormatDecimals(string valueString, List<string> tokens, StringBuilder result)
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

                    FormatPlaceholder(token, c, significant, result);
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
            FormatNumber(mantissa, value < 0, beforeDecimal, node.DecimalSeparator, node.AfterDecimal, node.ThousandSeparator, culture, result);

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
                FormatThousands(Math.Abs(exponent).ToString(CultureInfo.InvariantCulture), node.ThousandSeparator, true, node.Power, culture, result);
            else
                result.Append(GetLiterals(node.Power));

            if (node.PowerAfterDecimal != null)
            {
                result.Append(culture.NumberFormat.NumberDecimalSeparator);
                FormatDecimals("", node.PowerAfterDecimal, result);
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
                FormatThousands(SignificantDigits.FromDouble(whole).ToWhole(), format.Fraction.ThousandSeparator, significantZero, format.Fraction.IntegerPart, culture, result);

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
                FormatThousands(numeratorString, false, true, format.Fraction.Numerator, culture, fraction);
            else
                fraction.Append(GetLiterals(format.Fraction.Numerator));

            FormatFractionSuffix(format.Fraction.AfterImpliedNumerator, new DenominatorSuffixWriter(string.Empty, 0, 0, false), fraction);

            fraction.Append("/");

            if (format.Fraction.DenominatorPrefix != null)
                FormatThousands("", false, false, format.Fraction.DenominatorPrefix, culture, fraction);

            var denominatorStart = fraction.Length;
            DenominatorSuffixWriter suffixWriter;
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
                    suffixWriter = new DenominatorSuffixWriter(denominatorString.Substring(shown), constantString.Length - shown, 0, format.Fraction.HasDecimalPoint);
                }
                else
                {
                    fraction.Append(denominatorString, shown, denominatorString.Length - shown);
                    suffixWriter = new DenominatorSuffixWriter(string.Empty, 0, 0, false);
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
                suffixWriter = new DenominatorSuffixWriter(string.Empty, blanks, zeros, false);
            }

            var hiddenEnd = FormatFractionSuffix(format.Fraction.DenominatorSuffix, suffixWriter, fraction);

            // Excel cannot show more than 255 characters, and counts a hidden fraction in full
            var fullLength = result.Length + integerSuffix.Length + fraction.Length;

            if (hideFraction)
                result.Append(' ', GetHiddenWidth(format.Fraction, integerSuffix.Length, fraction.Length, denominatorStart, hiddenEnd));
            else
                result.Append(integerSuffix).Append(fraction);

            var fractionSuffixStart = result.Length;
            hiddenEnd = FormatFractionSuffix(format.Fraction.FractionSuffix, suffixWriter, result);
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

        static int FormatFractionSuffix(List<string> tokens, DenominatorSuffixWriter suffixWriter, StringBuilder result)
        {
            return tokens == null ? result.Length : suffixWriter.Format(tokens, result);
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
        /// Excel's rule for the placeholders left over, found by testing Excel 16: a 0 prints a zero, and a # or ? prints nothing or a space.
        /// But a # or ? after a different placeholder without a digit makes up for that one with a zero: 1 with 00# is 100, with #?# it is "1 0".
        /// </summary>
        /// <param name="digits">The digits of the denominator</param>
        /// <param name="placeholders">The placeholders of the denominator</param>
        /// <param name="result">Receives the text</param>
        /// <param name="unused">The number of placeholders without a digit that nothing made up for</param>
        static void FormatDenominatorAfterPoint(string digits, List<string> placeholders, StringBuilder result, out int unused)
        {
            result.Append(digits);

            // Above 0 for zeros, below 0 for blanks
            var balance = 0;
            string blankToken = null;
            for (var i = digits.Length; i < placeholders.Count; i++)
            {
                var token = placeholders[i];
                if (token == "0")
                {
                    result.Append('0');
                    balance++;
                    blankToken = null;
                }
                else if (balance == 0 || blankToken == token)
                {
                    if (token == "?")
                        result.Append(' ');
                    balance--;
                    blankToken = token;
                }
                else
                {
                    result.Append('0');
                    balance -= Math.Sign(balance);
                    blankToken = null;
                }
            }

            unused = Math.Abs(balance);
        }

        static void FormatPlaceholder(string token, char c, bool significant, StringBuilder result)
        {
            if (token == "0")
            {
                if (significant)
                    result.Append(c);
                else
                    result.Append("0");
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
