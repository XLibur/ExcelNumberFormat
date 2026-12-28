using System;
using System.Globalization;
using System.Text;

namespace ExcelNumberFormat
{
    /// <summary>
    /// Similar to regular .NET DateTime, but also supports 0/1 1900 and 29/2 1900.
    /// </summary>
    internal class ExcelDateTime
    {
        private static readonly PersianCalendar PersianCalendar = new PersianCalendar();

        /// <summary>
        /// The calendar 04 counts from 1911.
        /// </summary>
        private const int TaiwanYearOffset = 1911;

        /// <summary>
        /// The closest .NET DateTime to the specified excel date. 
        /// </summary>
        public DateTime AdjustedDateTime { get; }

        /// <summary>
        /// Number of days to adjust by in post.
        /// </summary>
        public int AdjustDaysPost { get; }

        /// <summary>
        /// Constructs a new ExcelDateTime from a numeric value.
        /// </summary>
        public ExcelDateTime(double numericDate, bool isDate1904)
        {
            if (isDate1904)
            {
                numericDate += 1462.0;
                AdjustedDateTime = new DateTime(DoubleDateToTicks(numericDate), DateTimeKind.Unspecified);
                DayOfWeek = AdjustedDateTime.DayOfWeek;
            }
            else
            {
                // internal dates before 30/12/1899 should add two days to get the real date
                // internal dates on 30/12 19899 should add two days, but subtract a day post to get the real date
                // internal dates before 28/2/1900 should add one day to get the real date
                // internal dates on 28/2 1900 should use the same date, but add a day post to get the real date

                var internalDateTime = new DateTime(DoubleDateToTicks(numericDate), DateTimeKind.Unspecified);

                // Excel counts weekdays back from March 1900 through February 29, so January 1 1900 is a Sunday, not the Monday it was
                DayOfWeek = internalDateTime.DayOfWeek;
                if (internalDateTime < Excel1900ZeroethMinDate)
                {
                    AdjustDaysPost = 0;
                    AdjustedDateTime = internalDateTime.AddDays(2);
                }

                else if (internalDateTime < Excel1900ZeroethMaxDate)
                {
                    AdjustDaysPost = -1;
                    AdjustedDateTime = internalDateTime.AddDays(2);
                }

                else if (internalDateTime < Excel1900LeapMinDate)
                {
                    AdjustDaysPost = 0;
                    AdjustedDateTime = internalDateTime.AddDays(1);
                }

                else if (internalDateTime < Excel1900LeapMaxDate)
                {
                    AdjustDaysPost = 1;
                    AdjustedDateTime = internalDateTime;
                }
                else
                {
                    AdjustDaysPost = 0;
                    AdjustedDateTime = internalDateTime;
                }
            }
        }

        static DateTime Excel1900LeapMinDate = new DateTime(1900, 2, 28);
        static DateTime Excel1900LeapMaxDate = new DateTime(1900, 3, 1);
        static DateTime Excel1900ZeroethMinDate = new DateTime(1899, 12, 30);
        static DateTime Excel1900ZeroethMaxDate = new DateTime(1899, 12, 31);

        /// <summary>
        /// Wraps a regular .NET datetime.
        /// </summary>
        /// <param name="value"></param>
        public ExcelDateTime(DateTime value)
        {
            AdjustedDateTime = value;
            AdjustDaysPost = 0;
            DayOfWeek = value.DayOfWeek;
        }

        public int Year => AdjustedDateTime.Year;

        public int Month => AdjustedDateTime.Month;

        public int Day => AdjustedDateTime.Day + AdjustDaysPost;

        /// <summary>
        /// Whether a calendar has this date. Only the calendar of Excel has 29 February 1900. Excel shows ##### for it in the others.
        /// </summary>
        /// <param name="calendar">The calendar of the section.</param>
        /// <param name="hasRealWeekdayName">Whether the section shows the real weekday after B2. Excel shows ##### for it from a year of the calendar on.</param>
        public bool HasDate(DateCalendar calendar, bool hasRealWeekdayName)
        {
            const int FirstPrefixYearWithoutWeekdayNames = 9000;
            switch (calendar)
            {
                case DateCalendar.Excel:
                    return true;
                case DateCalendar.Unknown:
                    return false;
                case DateCalendar.Hijri:
                case DateCalendar.UmAlQura:
                    return AdjustDaysPost <= 0 && HijriCalendar.TryGetDate(AdjustedDateTime, out _, out _, out _);
                case DateCalendar.HijriPrefix:
                    return AdjustDaysPost <= 0 && HijriCalendar.TryGetDate(AdjustedDateTime, out var year, out _, out _)
                        && !(hasRealWeekdayName && year >= FirstPrefixYearWithoutWeekdayNames);
                case DateCalendar.ExcelPrefix:
                    return !(hasRealWeekdayName && AdjustDaysPost > 0);
                case DateCalendar.JapaneseLunar:
                case DateCalendar.ChineseLunar:
                    return AdjustDaysPost <= 0 && !(hasRealWeekdayName && !LunarCalendar.TryGetDayOfWeek(AdjustedDateTime, calendar == DateCalendar.ChineseLunar, out _));
                case DateCalendar.Hebrew:
                    HebrewCalendar.GetDate(AdjustedDateTime, out var hebrewYear, out _, out _);
                    return AdjustDaysPost <= 0 && !(hasRealWeekdayName && hebrewYear >= HebrewCalendar.FirstYearWithoutMonthNames);
                case DateCalendar.TaiwanPrefix:
                    return AdjustedDateTime.Year > TaiwanYearOffset;
                case DateCalendar.KoreanPrefix:
                    return AdjustDaysPost <= 0 && !(hasRealWeekdayName && AdjustedDateTime.Year + LocaleCode.KoreanYearOffset > DateTime.MaxValue.Year);
                default:
                    return AdjustDaysPost <= 0;
            }
        }

        /// <summary>
        /// The year, month and day in a calendar that has this date. Only the calendar of Excel has a day 0 of January 1900. It is 1 January in the others.
        /// </summary>
        public void GetDate(DateCalendar calendar, out int year, out int month, out int day)
        {
            if (calendar is DateCalendar.Hijri or DateCalendar.HijriPrefix && HijriCalendar.TryGetDate(AdjustedDateTime, out year, out month, out day))
                return;

            if (calendar == DateCalendar.UmAlQura && UmAlQuraCalendar.TryGetDate(AdjustedDateTime, out year, out month, out day))
                return;

            if (calendar == DateCalendar.Hebrew)
            {
                HebrewCalendar.GetDate(AdjustedDateTime, out year, out month, out day);
                return;
            }

            if (calendar is DateCalendar.JapaneseLunar or DateCalendar.ChineseLunar)
            {
                LunarCalendar.GetDate(AdjustedDateTime, calendar == DateCalendar.ChineseLunar, out year, out month, out day);
                return;
            }

            if (calendar == DateCalendar.Saka && SakaCalendar.TryGetDate(AdjustedDateTime, out year, out month, out day))
                return;

            if (calendar == DateCalendar.Persian && AdjustedDateTime >= PersianCalendar.MinSupportedDateTime)
            {
                year = PersianCalendar.GetYear(AdjustedDateTime);
                month = PersianCalendar.GetMonth(AdjustedDateTime);
                day = PersianCalendar.GetDayOfMonth(AdjustedDateTime);
                return;
            }

            year = Year;
            if (calendar == DateCalendar.JapanesePrefix && JapaneseEra.TryGet(AdjustedDateTime, out var era))
                year = Year - era.StartYear + 1;
            else if (calendar == DateCalendar.TaiwanPrefix)
                year = Year - TaiwanYearOffset;
            else if (calendar == DateCalendar.KoreanPrefix)
                year = Year + LocaleCode.KoreanYearOffset;
            else if (calendar == DateCalendar.ThaiPrefix)
                year = Year + LocaleCode.ThaiYearOffset;

            month = Month;
            day = calendar == DateCalendar.Excel || (calendar == DateCalendar.ExcelPrefix && AdjustDaysPost > 0) ? Day : AdjustedDateTime.Day;
        }

        /// <summary>
        /// The weekday that Excel shows after B2 where no names of a locale code apply. On 1 January 1900 it is Monday, where <see cref="DayOfWeek"/> is Sunday.
        /// The calendar 03 takes the year of the era, here <paramref name="year"/>, as a year of the last era. A 29 February that this year does not have is 1 March.
        /// </summary>
        public DayOfWeek GetRealDayOfWeek(DateCalendar calendar, int year)
        {
            if (calendar is DateCalendar.JapaneseLunar or DateCalendar.ChineseLunar && LunarCalendar.TryGetDayOfWeek(AdjustedDateTime, calendar == DateCalendar.ChineseLunar, out var dayOfWeek))
                return dayOfWeek;

            if (calendar == DateCalendar.Hebrew)
                return HebrewCalendar.GetDayOfWeek(AdjustedDateTime);

            if (calendar != DateCalendar.JapanesePrefix)
                return AdjustedDateTime.DayOfWeek;

            return new DateTime(JapaneseEra.LastStartYear + year - 1, Month, 1).AddDays(AdjustedDateTime.Day - 1).DayOfWeek;
        }

        public int Hour => AdjustedDateTime.Hour;

        public int Minute => AdjustedDateTime.Minute;

        public int Second => AdjustedDateTime.Second;

        public int Millisecond => AdjustedDateTime.Millisecond;

        public DayOfWeek DayOfWeek { get; }

        public string ToString(string numberFormat, CultureInfo culture)
        {
            return AdjustedDateTime.ToString(numberFormat, culture);
        }

        /// <summary>
        /// The date in the long date pattern of the culture. Before March 1900 .NET has another weekday than Excel, and for January 0 and February 29 another day.
        /// </summary>
        public string ToLongDateString(CultureInfo culture)
        {
            var pattern = culture.DateTimeFormat.LongDatePattern;
            if (AdjustDaysPost == 0 && DayOfWeek == AdjustedDateTime.DayOfWeek)
                return AdjustedDateTime.ToString(pattern, culture);

            var result = new StringBuilder();
            var quote = '\0';
            for (var i = 0; i < pattern.Length; i++)
            {
                var c = pattern[i];
                if (c == '\\' && i + 1 < pattern.Length)
                {
                    result.Append(c).Append(pattern[++i]);
                    continue;
                }

                if (quote == '\0' && (c == 'd' || c == 'M'))
                {
                    var length = 1;
                    while (i + 1 < pattern.Length && pattern[i + 1] == c)
                    {
                        length++;
                        i++;
                    }

                    // .NET picks the form of a month name by the d or dd next to it, so a new day needs the name as text
                    if ((c == 'M' && length < 3) || (AdjustDaysPost == 0 && (c == 'M' || length < 3)))
                    {
                        result.Append(c, length);
                        continue;
                    }

                    var text = c == 'M' ? (length == 3 ? culture.DateTimeFormat.AbbreviatedMonthGenitiveNames : culture.DateTimeFormat.MonthGenitiveNames)[Month - 1]
                        : length == 1 ? Day.ToString(CultureInfo.InvariantCulture)
                        : length == 2 ? Day.ToString("00", CultureInfo.InvariantCulture)
                        : length == 3 ? culture.DateTimeFormat.GetAbbreviatedDayName(DayOfWeek)
                        : culture.DateTimeFormat.GetDayName(DayOfWeek);
                    foreach (var letter in text)
                        result.Append('\\').Append(letter);

                    continue;
                }

                if (quote == '\0' && (c == '\'' || c == '"'))
                    quote = c;
                else if (c == quote)
                    quote = '\0';

                result.Append(c);
            }

            return AdjustedDateTime.ToString(result.ToString(), culture);
        }

        public static bool TryConvert(FormatValue value, bool isDate1904, CultureInfo culture, out ExcelDateTime result)
        {
            if (value.Kind == FormatValueKind.Number)
            {
                var number = value.Number;

                // NaN, infinity and serials outside the DateTime range have no date
                if (double.IsNaN(number) || Math.Abs(number) > 1e7)
                {
                    result = null;
                    return false;
                }

                try
                {
                    result = new ExcelDateTime(number, isDate1904);
                    return true;
                }
                catch (ArgumentOutOfRangeException)
                {
                    result = null;
                    return false;
                }
            }

            if (value.Kind == FormatValueKind.DateTime)
            {
                result = new ExcelDateTime(value.DateTime);
                return true;
            }

            result = null;
            return false;
        }

        // From DateTime class to enable OADate in PCL
        // Number of 100ns ticks per time unit
        private const long TicksPerMillisecond = 10000;
        private const long TicksPerSecond = TicksPerMillisecond * 1000;
        private const long TicksPerMinute = TicksPerSecond * 60;
        private const long TicksPerHour = TicksPerMinute * 60;
        private const long TicksPerDay = TicksPerHour * 24;

        private const int MillisPerSecond = 1000;
        private const int MillisPerMinute = MillisPerSecond * 60;
        private const int MillisPerHour = MillisPerMinute * 60;
        private const int MillisPerDay = MillisPerHour * 24;

        // Number of days in a non-leap year
        private const int DaysPerYear = 365;

        // Number of days in 4 years
        private const int DaysPer4Years = DaysPerYear * 4 + 1;

        // Number of days in 100 years
        private const int DaysPer100Years = DaysPer4Years * 25 - 1;

        // Number of days in 400 years
        private const int DaysPer400Years = DaysPer100Years * 4 + 1;

        // Number of days from 1/1/0001 to 12/30/1899
        private const int DaysTo1899 = DaysPer400Years * 4 + DaysPer100Years * 3 - 367;

        private const long DoubleDateOffset = DaysTo1899 * TicksPerDay;

        internal static long DoubleDateToTicks(double value)
        {
            long millis = (long)(value * MillisPerDay + (value >= 0 ? 0.5 : -0.5));

            // The interesting thing here is when you have a value like 12.5 it all positive 12 days and 12 hours from 01/01/1899
            // However if you a value of -12.25 it is minus 12 days but still positive 6 hours, almost as though you meant -11.75 all negative
            // This line below fixes up the millis in the negative case
            if (millis < 0)
            {
                millis -= millis % MillisPerDay * 2;
            }

            millis += DoubleDateOffset / TicksPerMillisecond;
            return millis * TicksPerMillisecond;
        }
    }
}
