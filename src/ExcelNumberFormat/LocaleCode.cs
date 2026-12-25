using System;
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
        private const int JapaneseNeutralLanguage = 0x11;
        private const int KoreanLanguage = 0x412;
        private const int ThaiLanguage = 0x41E;
        private const int TaiwanLanguage = 0x404;
        private const int FrenchLanguage = 0x40C;
        private const int IraqLanguage = 0x801;
        private const int SaudiLanguage = 0x401;

        /// <summary>
        /// The key in <see cref="Formats"/> of the names of the calendar 14. A locale id is 0 or more.
        /// </summary>
        private const int KoreanNamesKey = -1;

        /// <summary>
        /// The names of months that Excel shows for the calendar 14.
        /// </summary>
        private const string KoreanMonthNames = "정월|이월|삼월|사월|오월|유월|칠월|팔월|구월|시월|동짓달|섣달";

        private const int JapaneseCalendar = 3;
        private const int KoreanCalendar = 5;
        private const int ExcelCalendarId = 1;
        private const int TaiwanCalendar = 4;
        private const int HijriCalendarId = 6;
        private const int ThaiCalendar = 7;
        private const int FirstRealDateCalendar = 8;
        private const int FrenchCalendar = 9;
        private const int ArabicCalendar = 0x0A;
        private const int EnglishCalendar = 0x0D;
        private const int LastRealDateCalendar = 0x13;
        private const int KoreanNamesCalendar = 0x14;
        private const int PersianCalendar = 0x16;
        private const int HijriTabularCalendarId = 0x17;

        /// <summary>
        /// The Thai calendar counts from 543 BC.
        /// </summary>
        public const int ThaiYearOffset = 543;

        /// <summary>
        /// The Korean calendar counts from 2333 BC.
        /// </summary>
        private const int KoreanYearOffset = 2333;

        /// <summary>
        /// The index of a locale code without a language tag.
        /// </summary>
        public const int NoTag = -1;

        /// <summary>
        /// The key in <see cref="Formats"/> of the first language tag. A locale id is its own key and has 16 bits.
        /// </summary>
        private const int FirstTagKey = 0x10000;

        private static readonly ConcurrentDictionary<int, DateTimeFormatInfo> Formats = new ConcurrentDictionary<int, DateTimeFormatInfo>();

        /// <summary>
        /// The index in <see cref="LocaleNames.Tags"/> of the longest tag that Excel knows and that the locale of a locale code starts with, or <see cref="NoTag"/>.
        /// Excel takes a tag in any case, and it drops the parts that it does not know from the end: ja-XX is ja.
        /// </summary>
        public static int FindTag(string locale)
        {
            var tag = locale.ToLowerInvariant();
            while (true)
            {
                var index = Array.BinarySearch(LocaleNames.Tags, tag, StringComparer.Ordinal);
                if (index >= 0)
                    return index;

                var dash = tag.LastIndexOf('-');
                if (dash < 0)
                    return NoTag;

                tag = tag.Substring(0, dash);
            }
        }

        /// <summary>
        /// The locale id of a language tag, or 0 if it has none.
        /// </summary>
        public static int GetLcid(int tagIndex)
        {
            return LocaleNames.TagRows[tagIndex * LocaleNames.RowLength];
        }

        /// <summary>
        /// The names of months and weekdays and the AM and PM designators for a language tag or a locale id, or null if they select no language and the culture's own apply.
        /// </summary>
        public static DateTimeFormatInfo GetDateTimeFormat(int lcid, int tagIndex)
        {
            return tagIndex == NoTag ? GetDateTimeFormat(lcid) : Formats.GetOrAdd(FirstTagKey + tagIndex, CreateDateTimeFormat);
        }

        /// <summary>
        /// The names of months and weekdays for a language tag or a locale id, or null if the culture's own apply. A tag selects no calendar.
        /// </summary>
        public static DateTimeFormatInfo GetDateNames(int lcid, int tagIndex)
        {
            return tagIndex == NoTag ? GetDateNames(lcid) : GetDateTimeFormat(lcid, tagIndex);
        }

        /// <summary>
        /// The names of months and weekdays and the AM and PM designators for a locale id, or null if it selects no language and the culture's own apply.
        /// </summary>
        private static DateTimeFormatInfo GetDateTimeFormat(int lcid)
        {
            // The language is in the low 16 bits, the rest selects calendar and numeral systems
            var language = lcid & 0xFFFF;
            return SelectsLanguage(language) ? Formats.GetOrAdd(language, CreateDateTimeFormat) : null;
        }

        /// <summary>
        /// The names of months and weekdays for a locale id, or null if the culture's own apply. Some calendars have names of their own, whatever the language.
        /// </summary>
        private static DateTimeFormatInfo GetDateNames(int lcid)
        {
            var language = lcid & 0xFFFF;
            switch (GetCalendar(lcid))
            {
                case 0x02:
                case EnglishCalendar:
                case 0x15:
                    return GetDateTimeFormat(EnglishLanguage);
                case TaiwanCalendar:
                    return IsKnownLanguage(language) ? GetDateTimeFormat(TaiwanLanguage) : null;
                case FrenchCalendar:
                    return GetDateTimeFormat(FrenchLanguage);
                case ArabicCalendar:
                    return GetDateTimeFormat(IraqLanguage);
                case 0x0B:
                case 0x0C:
                    return GetDateTimeFormat(SaudiLanguage);
                case KoreanNamesCalendar:
                    return IsKnownLanguage(language) ? Formats.GetOrAdd(KoreanNamesKey, CreateKoreanNames) : null;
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
        /// Whether Excel knows the language of a locale id. The calendars 04 and 14 show the names of the user without one.
        /// The ids 0400, 0800 and 0C00 are the locales of the user and the system in Windows, and Excel knows them here.
        /// </summary>
        private static bool IsKnownLanguage(int language)
        {
            return language is 0x0400 or 0x0800 or 0x0C00 || GetDateTimeFormat(language) != null;
        }

        /// <summary>
        /// Whether "yyyy" and "yy" show the year of the Japanese era.
        /// </summary>
        public static bool HasJapaneseYears(int lcid)
        {
            return GetCalendar(lcid) == JapaneseCalendar;
        }

        /// <summary>
        /// Whether "g" shows the Japanese era and "e" its year. The Japanese language has them without a calendar too, also as the id 11 or the tag ja, which name no country.
        /// </summary>
        public static bool HasJapaneseEras(int lcid)
        {
            var calendar = GetCalendar(lcid);
            return calendar == JapaneseCalendar || (calendar == 0 && (lcid & 0xFFFF) is JapaneseLanguage or JapaneseNeutralLanguage);
        }

        /// <summary>
        /// Whether "yy" shows all digits of the year, as "yyyy" does. Excel does so for the calendar 04.
        /// </summary>
        public static bool HasLongYears(int lcid)
        {
            return GetCalendar(lcid) == TaiwanCalendar;
        }

        /// <summary>
        /// The years that "b" adds to the year after a locale code. Only the Thai calendar shows the Thai year there.
        /// </summary>
        public static int GetThaiYearOffset(int lcid)
        {
            return GetCalendar(lcid) == ThaiCalendar ? ThaiYearOffset : 0;
        }

        /// <summary>
        /// The calendar for the year, the number of the month and the day of a section. The calendars 06 and 17 of a locale code are the Hijri calendar,
        /// and so is B2, here <paramref name="hasHijriPrefix"/>, without a calendar in the locale code. The calendar 01 is that of Excel, also after B2.
        /// After B2, the library does not know what Excel shows for another calendar.
        /// Excel shows real dates for the calendars 08 to 0C, 0E to 13 and 16. Of these, 09 to 0C are the usual calendar. The library has no other calendar for the rest.
        /// </summary>
        public static DateCalendar GetDateCalendar(int lcid, bool hasHijriPrefix)
        {
            var calendar = GetCalendar(lcid);
            switch (calendar)
            {
                case 0:
                    return hasHijriPrefix ? DateCalendar.Hijri : DateCalendar.Excel;
                case ExcelCalendarId:
                    return DateCalendar.Excel;
                case HijriCalendarId:
                case HijriTabularCalendarId:
                    return DateCalendar.Hijri;
            }

            if (hasHijriPrefix)
                return DateCalendar.Unknown;

            return calendar is (>= FirstRealDateCalendar and <= LastRealDateCalendar and not EnglishCalendar) or PersianCalendar ? DateCalendar.Gregorian : DateCalendar.Excel;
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
        /// The names that Excel shows for a language tag or a locale id, or null for an id that Excel does not know. It shows the user's own names for such an id.
        /// </summary>
        private static DateTimeFormatInfo CreateDateTimeFormat(int key)
        {
            if (key >= FirstTagKey)
                return CreateDateTimeFormat(LocaleNames.TagRows, (key - FirstTagKey) * LocaleNames.RowLength);

            var row = FindRow(key);
            return row < 0 ? null : CreateDateTimeFormat(LocaleNames.Rows, row);
        }

        /// <summary>
        /// The Korean names of weekdays, with the names of months of the calendar 14, which has no abbreviations.
        /// </summary>
        private static DateTimeFormatInfo CreateKoreanNames(int key)
        {
            var names = (DateTimeFormatInfo)GetDateTimeFormat(KoreanLanguage).Clone();
            names.MonthNames = SplitMonths(KoreanMonthNames);
            names.AbbreviatedMonthNames = SplitMonths(KoreanMonthNames);
            return names;
        }

        private static DateTimeFormatInfo CreateDateTimeFormat(ushort[] rows, int row)
        {
            var designators = LocaleNames.Designators[rows[row + 5]].Split('|');
            return new DateTimeFormatInfo()
            {
                AbbreviatedMonthNames = SplitMonths(LocaleNames.AbbreviatedMonths[rows[row + 1]]),
                MonthNames = SplitMonths(LocaleNames.Months[rows[row + 2]]),
                AbbreviatedDayNames = LocaleNames.AbbreviatedDays[rows[row + 3]].Split('|'),
                DayNames = LocaleNames.Days[rows[row + 4]].Split('|'),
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
