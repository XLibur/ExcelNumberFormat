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
        private const int HebrewNeutralLanguage = 0x0D;
        private const int KoreanLanguage = 0x412;
        private const int KoreanNeutralLanguage = 0x12;
        private const int ThaiLanguage = 0x41E;
        private const int FrenchLanguage = 0x40C;
        private const int IraqLanguage = 0x801;
        private const int SaudiLanguage = 0x401;

        private const int EnglishNamesCalendar = 2;
        private const int JapaneseCalendar = 3;
        private const int KoreanCalendar = 5;
        private const int ExcelCalendarId = 1;
        private const int TaiwanCalendar = 4;
        private const int HijriCalendarId = 6;
        private const int ThaiCalendar = 7;
        private const int HebrewCalendarId = 8;
        private const int FrenchCalendar = 9;
        private const int ArabicCalendar = 0x0A;
        private const int EnglishCalendar = 0x0D;
        private const int JapaneseLunarCalendar = 0x0E;
        private const int ChineseLunarCalendar = 0x0F;
        private const int SakaCalendarId = 0x10;
        private const int ChineseEtoCalendar = 0x11;
        private const int KoreanEtoCalendar = 0x12;
        private const int RokuyouCalendar = 0x13;
        private const int LastFrenchOrArabicCalendar = 0x0C;
        private const int KoreanNamesCalendar = 0x14;
        private const int PersianCalendar = 0x16;
        private const int UmAlQuraCalendarId = 0x17;
        private const int LastCalendar = UmAlQuraCalendarId;

        private const int ExplicitRows = 0;
        private const int KnownLanguageRows = 1;
        private const int NoLanguageRows = 2;
        private const int TagRows = 3;
        private const int PrefixRows = 4;

        /// <summary>
        /// The Thai calendar counts from 543 BC.
        /// </summary>
        public const int ThaiYearOffset = 543;

        /// <summary>
        /// The Korean calendar counts from 2333 BC.
        /// </summary>
        public const int KoreanYearOffset = 2333;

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

        /// <summary>
        /// The index in <see cref="CalendarTags.Tags"/> of the language tag of a locale code, or <see cref="NoTag"/>. The whole tag has to match, also if <see cref="FindTag(string)"/> finds its first parts.
        /// The tags mul, und and zxx name no language, and Excel shows the same names for them with any other part.
        /// </summary>
        public static int FindCalendarTag(string locale)
        {
            var tag = locale.ToLowerInvariant();
            var language = tag.Split('-')[0];
            var index = Array.BinarySearch(CalendarTags.Tags, language is "mul" or "und" or "zxx" ? language : tag, StringComparer.Ordinal);
            return index < 0 ? NoTag : index;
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
        /// The names of months and weekdays for a section with a language tag or a locale id, or null if the culture's own apply. Some calendars have names of their own, whatever the language.
        /// After B2, a locale code without a calendar has the names of the calendar 06.
        /// The names of the Hebrew calendar depend on <paramref name="isCommonYear"/>, whether the year has 12 months.
        /// </summary>
        public static DateTimeFormatInfo GetDateNames(Section section, bool isCommonYear)
        {
            var lcid = section.Lcid;
            var language = lcid & 0xFFFF;
            if (section.Calendar == DateCalendar.HijriPrefix)
                return GetCalendarNames(HijriCalendarId, section);

            var calendar = GetCalendar(lcid);
            switch (calendar)
            {
                case EnglishNamesCalendar:
                case EnglishCalendar:
                case 0x15:
                    return GetDateTimeFormat(EnglishLanguage);
                case FrenchCalendar:
                    return GetDateTimeFormat(FrenchLanguage);
                case ArabicCalendar:
                    return GetDateTimeFormat(IraqLanguage);
                case 0x0B:
                case 0x0C:
                    return GetDateTimeFormat(SaudiLanguage);
                case JapaneseCalendar:
                    return GetDateTimeFormat(IsJapanese(lcid) ? JapaneseLanguage : EnglishLanguage);
                case KoreanCalendar:
                    return GetDateTimeFormat(language is KoreanLanguage or KoreanNeutralLanguage ? KoreanLanguage : EnglishLanguage);
                case ThaiCalendar:
                    return GetDateTimeFormat(ThaiLanguage);
                case HebrewCalendarId:
                    return GetCalendarNames(HebrewCalendarId, section, isCommonYear);
                case TaiwanCalendar:
                case HijriCalendarId:
                case JapaneseLunarCalendar:
                case ChineseLunarCalendar:
                case SakaCalendarId:
                case ChineseEtoCalendar:
                case KoreanEtoCalendar:
                case RokuyouCalendar:
                case KoreanNamesCalendar:
                case PersianCalendar:
                case UmAlQuraCalendarId:
                    return GetCalendarNames(calendar, section);
                default:
                    return GetDateTimeFormat(lcid, section.TagIndex);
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
        /// The names of months and weekdays that Excel shows after B2 where the names of the locale code do not apply. They are in the language of the calendar, which is Arabic without a calendar.
        /// </summary>
        public static DateTimeFormatInfo GetHijriPrefixNames(int lcid)
        {
            var calendar = GetCalendar(lcid);
            return GetDefaultNames(CalendarNames.PrefixRows, PrefixRows, calendar == 0 ? HijriCalendarId : calendar, false);
        }

        /// <summary>
        /// Whether the library knows the real weekday that B2 shows in a calendar without a language. Excel shows ##### for it in the calendars 11 and 12, and a name for one of the six days of the calendar 13.
        /// </summary>
        public static bool HasRealWeekday(int lcid)
        {
            return !(GetCalendar(lcid) is ChineseEtoCalendar or KoreanEtoCalendar or RokuyouCalendar);
        }

        /// <summary>
        /// The Arabic names of weekdays that Excel shows after B2 for the real weekday.
        /// </summary>
        public static DateTimeFormatInfo GetRealWeekdayNames()
        {
            return GetHijriPrefixNames(0);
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
            if (IsKnownLanguage(lcid & 0xFFFF, tagIndex))
                return true;

            switch (GetCalendar(lcid))
            {
                case EnglishNamesCalendar:
                case EnglishCalendar:
                case 0x15:
                case FrenchCalendar:
                case ArabicCalendar:
                case 0x0B:
                case 0x0C:
                case JapaneseCalendar:
                case KoreanCalendar:
                case ThaiCalendar:
                case HebrewCalendarId:
                case HijriCalendarId:
                case UmAlQuraCalendarId:
                case SakaCalendarId:
                case PersianCalendar:
                    return true;
                default:
                    return false;
            }
        }

        /// <summary>
        /// The state that the names of a section after B2 start in, see <see cref="DateToken.SetPrefixNames"/>.
        /// Some calendars show the same names for each language, also without one.
        /// </summary>
        public static HijriPrefixState GetHijriPrefixState(int lcid, int tagIndex, DateCalendar calendar, bool hasHijriPrefix)
        {
            if (!hasHijriPrefix || calendar == DateCalendar.Unknown)
                return HijriPrefixState.None;

            if (IsKnownLanguage(lcid & 0xFFFF, tagIndex))
                return HijriPrefixState.Date;

            switch (calendar)
            {
                case DateCalendar.HijriPrefix:
                    return HijriPrefixState.Start;
                case DateCalendar.Hijri:
                case DateCalendar.UmAlQura:
                case DateCalendar.Gregorian:
                case DateCalendar.ThaiPrefix:
                    return HijriPrefixState.Date;
                default:
                    return HijriPrefixState.NoLanguage;
            }
        }

        /// <summary>
        /// The names of months and weekdays of a calendar that has names of its own, or null if Excel shows the names of the culture.
        /// A language tag has the names of its row in <see cref="CalendarTags"/>.
        /// A locale id that Excel knows has the names of its row, or else those that most languages share. Other ids have the names of the calendar without a language.
        /// </summary>
        private static DateTimeFormatInfo GetCalendarNames(int calendar, Section section, bool isCommonYear = false)
        {
            if (section.CalendarTagIndex != NoTag)
            {
                var column = Array.IndexOf(CalendarTags.Calendars, (byte)calendar);
                if (column >= 0)
                {
                    var names = CalendarTags.Rows[CalendarTags.TagRows[section.CalendarTagIndex] * CalendarTags.Calendars.Length + column];
                    return GetCalendarNames(TagRows, names * CalendarTags.NamesRowLength, isCommonYear);
                }
            }

            var language = section.Lcid & 0xFFFF;
            var row = FindCalendarRow(calendar, language);
            if (row >= 0)
                return CalendarNames.Rows[row + 2] == CalendarNames.CultureNames ? null : GetCalendarNames(ExplicitRows, row + 2, isCommonYear);

            return GetDefaultCalendarNames(calendar, IsKnownLanguage(language, section.TagIndex), isCommonYear);
        }

        /// <summary>
        /// The names of a calendar for most languages that Excel knows, or without a language. They are null if Excel shows the names of the culture.
        /// </summary>
        private static DateTimeFormatInfo GetDefaultCalendarNames(int calendar, bool isKnown, bool isCommonYear)
        {
            return isKnown ? GetDefaultNames(CalendarNames.KnownLanguageRows, KnownLanguageRows, calendar, isCommonYear)
                : GetDefaultNames(CalendarNames.NoLanguageRows, NoLanguageRows, calendar, isCommonYear);
        }

        /// <summary>
        /// The names of a calendar in a table of <see cref="CalendarNames"/> without locale ids, or null if it has no row there.
        /// </summary>
        private static DateTimeFormatInfo GetDefaultNames(ushort[] rows, int table, int calendar, bool isCommonYear)
        {
            for (var i = 0; i < rows.Length; i += CalendarNames.DefaultRowLength)
            {
                if (rows[i] == calendar)
                    return GetCalendarNames(table, i + 1, isCommonYear);
            }

            return null;
        }

        /// <summary>
        /// The names whose indexes start at <paramref name="index"/> in a table of <see cref="CalendarNames"/>.
        /// The key of <see cref="CalendarFormats"/> has the kind of year in its lowest bit and the table in the three bits above it.
        /// </summary>
        private static DateTimeFormatInfo GetCalendarNames(int table, int index, bool isCommonYear)
        {
            return CalendarFormats.GetOrAdd(((index << 3 | table) << 1) | (isCommonYear ? 1 : 0), CreateCalendarNames);
        }

        /// <summary>
        /// The names at a key of <see cref="CalendarFormats"/>.
        /// </summary>
        private static DateTimeFormatInfo CreateCalendarNames(int key)
        {
            var isCommonYear = (key & 1) != 0;
            var index = key >> 4;
            var rows = ((key >> 1) & 7) switch
            {
                KnownLanguageRows => CalendarNames.KnownLanguageRows,
                NoLanguageRows => CalendarNames.NoLanguageRows,
                TagRows => CalendarTags.Names,
                PrefixRows => CalendarNames.PrefixRows,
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
        /// Whether Excel knows the language of a language tag or a locale id. Most calendars show the names of the user without one.
        /// The ids 0400, 0800 and 0C00 are the locales of the user and the system in Windows, and Excel knows them here.
        /// </summary>
        private static bool IsKnownLanguage(int language, int tagIndex)
        {
            return tagIndex != NoTag || language is 0x0400 or 0x0800 or 0x0C00 || GetDateTimeFormat(language) != null;
        }

        /// <summary>
        /// Whether the language is Hebrew, in any calendar.
        /// </summary>
        public static bool IsHebrew(int lcid)
        {
            const int PrimaryLanguageBits = 0x3FF;
            return (lcid & PrimaryLanguageBits) == HebrewNeutralLanguage;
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
        /// and so is B2, here <paramref name="hasHijriPrefix"/>, without a calendar in the locale code.
        /// The calendar 08 is the Hebrew calendar, 10 is the Saka calendar and 16 is the Persian calendar. The calendars 0E, 0F and 11 to 13 are lunar calendars.
        /// The calendars 09 to 0C are the usual calendar with real dates, and the calendar 01 is that of Excel.
        /// Excel's rule for B2, found by testing Excel 16: it converts the date to the calendar of the locale code, and then shows the result as it does without B2.
        /// So the year codes add the years of the calendars 05 and 07 again. The calendar 14 is a lunar calendar only there, and other calendars have no date.
        /// </summary>
        public static DateCalendar GetDateCalendar(int lcid, bool hasHijriPrefix)
        {
            switch (GetCalendar(lcid))
            {
                case 0:
                    return hasHijriPrefix ? DateCalendar.HijriPrefix : DateCalendar.Excel;
                case ExcelCalendarId:
                    return hasHijriPrefix ? DateCalendar.ExcelPrefix : DateCalendar.Excel;
                case HijriCalendarId:
                    return DateCalendar.Hijri;
                case UmAlQuraCalendarId:
                    return DateCalendar.UmAlQura;
                case HebrewCalendarId:
                    return DateCalendar.Hebrew;
                case SakaCalendarId:
                    return DateCalendar.Saka;
                case PersianCalendar:
                    return DateCalendar.Persian;
                case JapaneseLunarCalendar:
                case KoreanEtoCalendar:
                case RokuyouCalendar:
                case KoreanNamesCalendar when hasHijriPrefix:
                    return DateCalendar.JapaneseLunar;
                case ChineseLunarCalendar:
                case ChineseEtoCalendar:
                    return DateCalendar.ChineseLunar;
                case >= FrenchCalendar and <= LastFrenchOrArabicCalendar:
                case EnglishNamesCalendar when hasHijriPrefix:
                    return DateCalendar.Gregorian;
                case JapaneseCalendar when hasHijriPrefix:
                    return DateCalendar.JapanesePrefix;
                case TaiwanCalendar when hasHijriPrefix:
                    return DateCalendar.TaiwanPrefix;
                case KoreanCalendar when hasHijriPrefix:
                    return DateCalendar.KoreanPrefix;
                case ThaiCalendar when hasHijriPrefix:
                    return DateCalendar.ThaiPrefix;
                default:
                    return hasHijriPrefix ? DateCalendar.Unknown : DateCalendar.Excel;
            }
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
