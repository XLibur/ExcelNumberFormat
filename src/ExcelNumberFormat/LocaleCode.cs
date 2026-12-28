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
        private const int KoreanNeutralLanguage = 0x12;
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
        private const int HebrewCalendarId = 8;
        private const int FirstRealDateCalendar = 8;
        private const int FrenchCalendar = 9;
        private const int ArabicCalendar = 0x0A;
        private const int EnglishCalendar = 0x0D;
        private const int SakaCalendarId = 0x10;
        private const int LastRealDateCalendar = 0x13;
        private const int KoreanNamesCalendar = 0x14;
        private const int PersianCalendar = 0x16;
        private const int UmAlQuraCalendarId = 0x17;
        private const int LastCalendar = UmAlQuraCalendarId;

        private const int ExplicitRows = 0;
        private const int KnownLanguageRows = 1;
        private const int NoLanguageRows = 2;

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
        /// The names of a calendar, by the key that <see cref="GetCalendarNames(int, int, bool)"/> makes of their table, their index in it and the kind of year.
        /// </summary>
        private static readonly ConcurrentDictionary<int, DateTimeFormatInfo> CalendarFormats = new ConcurrentDictionary<int, DateTimeFormatInfo>();

        /// <summary>
        /// The index in <see cref="LocaleNames.Tags"/> of the longest tag that Excel knows and that the locale of a locale code starts with, or <see cref="NoTag"/>.
        /// Excel takes a tag in any case, and it drops the parts that it does not know from the end: ja-XX is ja.
        /// </summary>
        public static int FindTag(string locale)
        {
            return FindTag(LocaleNames.Tags, locale);
        }

        /// <summary>
        /// The index in <see cref="MonthCases.Tags"/> of the tag for the locale of a locale code, found as in <see cref="FindTag(string)"/>, or <see cref="NoTag"/>.
        /// </summary>
        public static int FindMonthCases(string locale)
        {
            return FindTag(MonthCases.Tags, locale);
        }

        private static int FindTag(string[] tags, string locale)
        {
            var tag = locale.ToLowerInvariant();
            while (true)
            {
                var index = Array.BinarySearch(tags, tag, StringComparer.Ordinal);
                if (index >= 0)
                    return index;

                var dash = tag.LastIndexOf('-');
                if (dash < 0)
                    return NoTag;

                tag = tag.Substring(0, dash);
            }
        }

        /// <summary>
        /// The locale id in the row of a language tag, see <see cref="LocaleNames.TagRows"/>, or 0 if it has none.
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
        /// The names of months and weekdays for a language tag or a locale id, or null if the culture's own apply. Some calendars have names of their own, whatever the language.
        /// After B2, here <paramref name="hasHijriPrefix"/>, a locale code without a calendar has the names of the calendar 06.
        /// The names of the Hebrew calendar depend on <paramref name="isCommonYear"/>, whether the year has 12 months.
        /// </summary>
        public static DateTimeFormatInfo GetDateNames(int lcid, int tagIndex, bool hasHijriPrefix, bool isCommonYear)
        {
            var language = lcid & 0xFFFF;
            if (hasHijriPrefix)
                return GetCalendarNames(HijriCalendarId, language, tagIndex);

            switch (GetCalendar(lcid))
            {
                case 0x02:
                case EnglishCalendar:
                case 0x15:
                    return GetDateTimeFormat(EnglishLanguage);
                case TaiwanCalendar:
                    return IsKnownLanguage(language, tagIndex) ? GetDateTimeFormat(TaiwanLanguage) : null;
                case FrenchCalendar:
                    return GetDateTimeFormat(FrenchLanguage);
                case ArabicCalendar:
                    return GetDateTimeFormat(IraqLanguage);
                case 0x0B:
                case 0x0C:
                    return GetDateTimeFormat(SaudiLanguage);
                case KoreanNamesCalendar:
                    return IsKnownLanguage(language, tagIndex) ? Formats.GetOrAdd(KoreanNamesKey, CreateKoreanNames) : null;
                case JapaneseCalendar:
                    return GetDateTimeFormat(IsJapanese(lcid) ? JapaneseLanguage : EnglishLanguage);
                case KoreanCalendar:
                    return GetDateTimeFormat(language is KoreanLanguage or KoreanNeutralLanguage ? KoreanLanguage : EnglishLanguage);
                case ThaiCalendar:
                    return GetDateTimeFormat(ThaiLanguage);
                case HebrewCalendarId:
                    return GetCalendarNames(HebrewCalendarId, language, tagIndex, isCommonYear);
                case HijriCalendarId:
                case UmAlQuraCalendarId:
                case SakaCalendarId:
                case PersianCalendar:
                    return GetCalendarNames(GetCalendar(lcid), language, tagIndex);
                default:
                    return GetDateTimeFormat(lcid, tagIndex);
            }
        }

        /// <summary>
        /// The name of a month for a private part such as x-genlower. Excel's rule, found by testing Excel 16: x-genlower shows the genitive name as it is, x-genupper shows it with a first letter 32 code points lower,
        /// and x-nomlower shows the usual name with a first letter 32 code points higher. These are the other case in ASCII and in most of Russian. Excel shifts any letter, so <c>травень</c> becomes <c>Ѣравень</c>.
        /// Without a calendar only a few languages have a genitive, and Excel does not change the names of the others. The calendar 01 has one for most languages. The calendar 09 shows French names, and changes these.
        /// </summary>
        public static string ChangeMonthCase(string name, int month, Section section)
        {
            const int CaseOffset = 0x20;
            if (section.Variant < LanguageVariant.GenitiveLower || name.Length == 0)
                return name;

            string genitive;
            switch (GetCalendar(section.Lcid))
            {
                case ExcelCalendarId:
                    genitive = GetGenitive(name, month, section.MonthCasesIndex, 1);
                    break;
                case FrenchCalendar:
                    genitive = name;
                    break;
                case 0:
                case > LastCalendar:
                    genitive = GetGenitive(name, month, section.MonthCasesIndex, 0);
                    break;
                default:
                    return name;
            }

            if (genitive == null)
                return name;

            switch (section.Variant)
            {
                case LanguageVariant.GenitiveUpper:
                    return (char)(genitive[0] - CaseOffset) + genitive.Substring(1);
                case LanguageVariant.NominativeLower:
                    return (char)(name[0] + CaseOffset) + name.Substring(1);
                default:
                    return genitive;
            }
        }

        /// <summary>
        /// The genitive name of a month, or null if Excel has none. The column of <see cref="MonthCases.Rows"/> is 0 without a calendar and 1 for the calendar 01.
        /// </summary>
        private static string GetGenitive(string name, int month, int row, int column)
        {
            var index = row == NoTag ? (column == 0 ? MonthCases.None : MonthCases.OwnNames) : MonthCases.Rows[row * MonthCases.RowLength + column];
            if (index == MonthCases.None)
                return null;

            if (index == MonthCases.OwnNames)
                return name;

            var genitives = MonthCases.Genitives[index].Split('|');
            return month <= genitives.Length ? genitives[month - 1] : null;
        }

        /// <summary>
        /// The Arabic names of months and weekdays that Excel shows after B2 where the names of the locale code do not apply.
        /// </summary>
        public static DateTimeFormatInfo GetHijriPrefixNames()
        {
            return GetCalendarNames(HijriCalendarId, 0, NoTag);
        }

        /// <summary>
        /// The Thai names of months and weekdays.
        /// </summary>
        public static DateTimeFormatInfo GetThaiNames()
        {
            return GetDateTimeFormat(ThaiLanguage);
        }

        /// <summary>
        /// Whether a locale code selects a language that Excel knows, or a calendar with names of its own.
        /// </summary>
        public static bool HasDateNames(int lcid, int tagIndex)
        {
            return IsKnownLanguage(lcid & 0xFFFF, tagIndex) || GetDateNames(lcid, tagIndex, false, false) != null;
        }

        /// <summary>
        /// The state that the names of a section after B2 start in, see <see cref="DateToken.SetPrefixNames"/>. The names of B2 apply in the Hijri calendar only.
        /// </summary>
        public static HijriPrefixState GetHijriPrefixState(int lcid, int tagIndex, DateCalendar calendar, bool hasHijriPrefix)
        {
            if (!hasHijriPrefix)
                return HijriPrefixState.None;

            switch (calendar)
            {
                case DateCalendar.HijriPrefix:
                    return IsKnownLanguage(lcid & 0xFFFF, tagIndex) ? HijriPrefixState.Date : HijriPrefixState.Start;
                case DateCalendar.Hijri:
                case DateCalendar.UmAlQura:
                    return HijriPrefixState.Date;
                default:
                    return HijriPrefixState.None;
            }
        }

        /// <summary>
        /// The names of months and weekdays of a calendar that has names of its own, or null if Excel shows the names of the culture.
        /// A language that Excel knows has the names of its row, or else those that most languages share. Other ids have the names of the calendar without a language.
        /// </summary>
        private static DateTimeFormatInfo GetCalendarNames(int calendar, int language, int tagIndex, bool isCommonYear = false)
        {
            var row = FindCalendarRow(calendar, language);
            if (row >= 0)
                return CalendarNames.Rows[row + 2] == CalendarNames.CultureNames ? null : GetCalendarNames(ExplicitRows, row + 2, isCommonYear);

            // A language tag with a locale id has the names of the id
            var isKnown = language == 0 ? tagIndex != NoTag : FindRow(language) >= 0;
            var defaults = isKnown ? CalendarNames.KnownLanguageRows : CalendarNames.NoLanguageRows;
            for (var i = 0; i < defaults.Length; i += CalendarNames.DefaultRowLength)
            {
                if (defaults[i] == calendar)
                    return GetCalendarNames(isKnown ? KnownLanguageRows : NoLanguageRows, i + 1, isCommonYear);
            }

            return null;
        }

        /// <summary>
        /// The names whose indexes start at <paramref name="index"/> in a table of <see cref="CalendarNames"/>.
        /// The key of <see cref="CalendarFormats"/> has the kind of year in its lowest bit and the table in the two bits above it.
        /// </summary>
        private static DateTimeFormatInfo GetCalendarNames(int table, int index, bool isCommonYear)
        {
            return CalendarFormats.GetOrAdd(((index << 2 | table) << 1) | (isCommonYear ? 1 : 0), CreateCalendarNames);
        }

        /// <summary>
        /// The names at a key of <see cref="CalendarFormats"/>.
        /// </summary>
        private static DateTimeFormatInfo CreateCalendarNames(int key)
        {
            var isCommonYear = (key & 1) != 0;
            var index = key >> 3;
            var rows = ((key >> 1) & 3) switch
            {
                KnownLanguageRows => CalendarNames.KnownLanguageRows,
                NoLanguageRows => CalendarNames.NoLanguageRows,
                _ => CalendarNames.Rows,
            };
            return new DateTimeFormatInfo()
            {
                AbbreviatedMonthNames = SplitCalendarMonths(CalendarNames.Months[rows[index]], isCommonYear),
                MonthNames = SplitCalendarMonths(CalendarNames.Months[rows[index + 1]], isCommonYear),
                AbbreviatedDayNames = CalendarNames.Days[rows[index + 2]].Split('|'),
                DayNames = CalendarNames.Days[rows[index + 3]].Split('|')
            };
        }

        /// <summary>
        /// The names of the months of a calendar. The Hebrew calendar can have a 14th name, which is that of the month 6 in a common year.
        /// The names after the month 7 of a leap year then move up in a common year, which has one month Adar and not two.
        /// </summary>
        private static string[] SplitCalendarMonths(string names, bool isCommonYear)
        {
            const int FirstAdar = 5;
            var parts = names.Split('|');
            var months = new string[MonthsPerYear + 1];
            months[MonthsPerYear] = string.Empty;
            if (parts.Length <= months.Length)
            {
                parts.CopyTo(months, 0);
                return months;
            }

            if (!isCommonYear)
            {
                Array.Copy(parts, months, months.Length);
                return months;
            }

            Array.Copy(parts, months, FirstAdar);
            months[FirstAdar] = parts[months.Length];
            Array.Copy(parts, FirstAdar + 2, months, FirstAdar + 1, MonthsPerYear - FirstAdar - 1);
            return months;
        }

        /// <summary>
        /// The index in <see cref="CalendarNames.Rows"/> of the row for a calendar and a locale id, or -1 if there is none.
        /// </summary>
        private static int FindCalendarRow(int calendar, int language)
        {
            var rows = CalendarNames.Rows;
            var low = 0;
            var high = rows.Length / CalendarNames.RowLength - 1;
            while (low <= high)
            {
                var middle = (low + high) / 2;
                var row = middle * CalendarNames.RowLength;
                var order = rows[row] != calendar ? rows[row] - calendar : rows[row + 1] - language;
                if (order == 0)
                    return row;

                if (order < 0)
                    low = middle + 1;
                else
                    high = middle - 1;
            }

            return -1;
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
        /// Whether Excel knows the language of a language tag or a locale id. The calendars 04 and 14 show the names of the user without one.
        /// The ids 0400, 0800 and 0C00 are the locales of the user and the system in Windows, and Excel knows them here.
        /// </summary>
        private static bool IsKnownLanguage(int language, int tagIndex)
        {
            return tagIndex != NoTag || language is 0x0400 or 0x0800 or 0x0C00 || GetDateTimeFormat(language) != null;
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
            return calendar == JapaneseCalendar || (calendar == 0 && IsJapanese(lcid));
        }

        /// <summary>
        /// Whether the language is Japanese, in any calendar.
        /// </summary>
        public static bool IsJapanese(int lcid)
        {
            return (lcid & 0xFFFF) is JapaneseLanguage or JapaneseNeutralLanguage;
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
        /// The calendar for the year, the number of the month and the day of a section. The calendar 06 of a locale code is the Hijri calendar, the calendar 17 is the Um Al Qura calendar,
        /// and so is B2, here <paramref name="hasHijriPrefix"/>, without a calendar in the locale code. The calendar 01 is that of Excel, also after B2.
        /// After B2, the library does not know what Excel shows for another calendar.
        /// The calendar 08 is the Hebrew calendar, 10 is the Saka calendar and 16 is the Persian calendar.
        /// Excel shows real dates for the calendars 08 to 0C, 0E to 13 and 16. Of these, 09 to 0C are the usual calendar. The library has no other calendar for 0E, 0F and 11 to 13.
        /// </summary>
        public static DateCalendar GetDateCalendar(int lcid, bool hasHijriPrefix)
        {
            var calendar = GetCalendar(lcid);
            switch (calendar)
            {
                case 0:
                    return hasHijriPrefix ? DateCalendar.HijriPrefix : DateCalendar.Excel;
                case ExcelCalendarId:
                    return DateCalendar.Excel;
                case HijriCalendarId:
                    return DateCalendar.Hijri;
                case UmAlQuraCalendarId:
                    return DateCalendar.UmAlQura;
                case HebrewCalendarId when !hasHijriPrefix:
                    return DateCalendar.Hebrew;
                case SakaCalendarId when !hasHijriPrefix:
                    return DateCalendar.Saka;
                case PersianCalendar when !hasHijriPrefix:
                    return DateCalendar.Persian;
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
            months[MonthsPerYear] = string.Empty;
            names.Split('|').CopyTo(months, 0);
            return months;
        }
    }
}
