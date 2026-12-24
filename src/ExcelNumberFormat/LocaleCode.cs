using System.Collections.Concurrent;
using System.Globalization;

namespace ExcelNumberFormat
{
    /// <summary>
    /// The date texts of the locale in a [$-XXX] code, found by testing Excel 16.
    /// </summary>
    internal static class LocaleCode
    {
        private const int MonthsPerYear = 12;

        private const int EnglishLanguage = 0x409;
        private const int JapaneseLanguage = 0x411;
        private const int KoreanLanguage = 0x412;
        private const int ThaiLanguage = 0x41E;

        private const int JapaneseCalendar = 3;
        private const int KoreanCalendar = 5;
        private const int ThaiCalendar = 7;

        /// <summary>
        /// The Thai calendar counts from 543 BC.
        /// </summary>
        public const int ThaiYearOffset = 543;

        /// <summary>
        /// The Korean calendar counts from 2333 BC.
        /// </summary>
        private const int KoreanYearOffset = 2333;

        private static readonly ConcurrentDictionary<int, DateTimeFormatInfo> Formats = new ConcurrentDictionary<int, DateTimeFormatInfo>();

        /// <summary>
        /// The names of months and weekdays and the AM and PM designators for a locale id, or null if it selects no language and the culture's own apply.
        /// </summary>
        public static DateTimeFormatInfo GetDateTimeFormat(int lcid)
        {
            // The language is in the low 16 bits, the rest selects calendar and numeral systems
            var language = lcid & 0xFFFF;
            return SelectsLanguage(language) ? Formats.GetOrAdd(language, CreateDateTimeFormat) : null;
        }

        /// <summary>
        /// The names of months and weekdays for a locale id, or null if the culture's own apply. Some calendars have names of their own, whatever the language.
        /// </summary>
        public static DateTimeFormatInfo GetDateNames(int lcid)
        {
            var language = lcid & 0xFFFF;
            switch (GetCalendar(lcid))
            {
                case 0x02:
                case 0x0D:
                case 0x15:
                    return GetDateTimeFormat(EnglishLanguage);
                case JapaneseCalendar:
                    return GetDateTimeFormat(language == JapaneseLanguage ? language : EnglishLanguage);
                case KoreanCalendar:
                    return GetDateTimeFormat(language == KoreanLanguage ? language : EnglishLanguage);
                case ThaiCalendar:
                    return GetDateTimeFormat(ThaiLanguage);
                default:
                    return GetDateTimeFormat(language);
            }
        }

        /// <summary>
        /// Whether "yyyy" and "yy" show the year of the Japanese era.
        /// </summary>
        public static bool HasJapaneseYears(int lcid)
        {
            return GetCalendar(lcid) == JapaneseCalendar;
        }

        /// <summary>
        /// Whether "g" shows the Japanese era and "e" its year. The Japanese language has them without a calendar too.
        /// </summary>
        public static bool HasJapaneseEras(int lcid)
        {
            var calendar = GetCalendar(lcid);
            return calendar == JapaneseCalendar || (calendar == 0 && (lcid & 0xFFFF) == JapaneseLanguage);
        }

        /// <summary>
        /// Whether "b" shows the Thai year. Any other calendar of a locale code shows its own year.
        /// </summary>
        public static bool HasThaiYears(int lcid)
        {
            return GetCalendar(lcid) == ThaiCalendar;
        }

        /// <summary>
        /// The years that "yyyy" and "yy" add to the year.
        /// </summary>
        public static int GetYearOffset(int lcid)
        {
            switch (GetCalendar(lcid))
            {
                case KoreanCalendar:
                    return KoreanYearOffset;
                case ThaiCalendar:
                    return ThaiYearOffset;
                default:
                    return 0;
            }
        }

        /// <summary>
        /// The calendar is in the third byte of a locale id. Excel ignores the top bit.
        /// </summary>
        private static int GetCalendar(int lcid)
        {
            return (lcid >> 16) & 0x7F;
        }

        /// <summary>
        /// Whether a locale id names a language. [$-1] and [$-2] select the user's own settings, [$-F800] and [$-F400] the system formats.
        /// </summary>
        private static bool SelectsLanguage(int language)
        {
            switch (language)
            {
                case 0:
                case 1:
                case 2:
                case Parser.SystemDateLcid:
                case Parser.SystemTimeLcid:
                    return false;
                default:
                    return true;
            }
        }

        /// <summary>
        /// The names that Excel shows for a locale id, or null for an id that Excel does not know. It shows the user's own names for such an id.
        /// </summary>
        private static DateTimeFormatInfo CreateDateTimeFormat(int language)
        {
            var row = FindRow(language);
            if (row < 0)
                return null;

            var designators = LocaleNames.Designators[LocaleNames.Rows[row + 5]].Split('|');
            return new DateTimeFormatInfo()
            {
                AbbreviatedMonthNames = SplitMonths(LocaleNames.AbbreviatedMonths[LocaleNames.Rows[row + 1]]),
                MonthNames = SplitMonths(LocaleNames.Months[LocaleNames.Rows[row + 2]]),
                AbbreviatedDayNames = LocaleNames.AbbreviatedDays[LocaleNames.Rows[row + 3]].Split('|'),
                DayNames = LocaleNames.Days[LocaleNames.Rows[row + 4]].Split('|'),
                AMDesignator = designators[0],
                PMDesignator = designators[1]
            };
        }

        /// <summary>
        /// The index in <see cref="LocaleNames.Rows"/> of the row for a locale id, or -1 if there is none.
        /// </summary>
        private static int FindRow(int language)
        {
            var low = 0;
            var high = LocaleNames.Rows.Length / LocaleNames.RowLength - 1;
            while (low <= high)
            {
                var middle = (low + high) / 2;
                var id = LocaleNames.Rows[middle * LocaleNames.RowLength];
                if (id == language)
                    return middle * LocaleNames.RowLength;

                if (id < language)
                    low = middle + 1;
                else
                    high = middle - 1;
            }

            return -1;
        }

        /// <summary>
        /// .NET wants a thirteenth month, which is empty in a calendar of twelve.
        /// </summary>
        private static string[] SplitMonths(string names)
        {
            var months = new string[MonthsPerYear + 1];
            names.Split('|').CopyTo(months, 0);
            months[MonthsPerYear] = string.Empty;
            return months;
        }
    }
}
