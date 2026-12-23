using System.Collections.Concurrent;
using System.Globalization;

namespace ExcelNumberFormat
{
    /// <summary>
    /// The date texts of the locale in a [$-XXX] code, found by testing Excel 16.
    /// </summary>
    internal static class LocaleCode
    {
        private static readonly ConcurrentDictionary<int, DateTimeFormatInfo> Formats = new ConcurrentDictionary<int, DateTimeFormatInfo>();

        /// <summary>
        /// The names of months and weekdays and the AM and PM designators for a locale id, or null if it selects no language and the culture's own apply.
        /// </summary>
        public static DateTimeFormatInfo GetDateTimeFormat(int lcid)
        {
            // The language is in the low 16 bits, the rest selects calendar and numeral systems
            var language = lcid & 0xFFFF;
            if (!SelectsLanguage(language))
                return null;

            if (Formats.TryGetValue(language, out var format))
                return format;

            try
            {
                format = CreateDateTimeFormat(language);
            }
            catch (CultureNotFoundException)
            {
                format = null;
            }

            Formats[language] = format;
            return format;
        }

        /// <summary>
        /// Whether a locale id names a language. [$-1] and [$-2] select the user's own settings, [$-F800] and [$-F400] the system formats.
        /// </summary>
        private static bool SelectsLanguage(int lcid)
        {
            switch (lcid & 0xFFFF)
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

        private static DateTimeFormatInfo CreateDateTimeFormat(int language)
        {
            switch (language)
            {
                // The United Kingdom, Australia, Canada, India and Malaysia: Excel shows Sep, AM and PM, and .NET shows Sept or another AM and PM
                case 0x809:
                case 0xC09:
                case 0x1009:
                case 0x4009:
                case 0x4409:
                    return DateTimeFormatInfo.InvariantInfo;
            }

            var format = CultureInfo.GetCultureInfo(language).DateTimeFormat;

            // .NET has no names for some locales, and numbers their months M01 to M12. Excel shows most of these in English.
            if (format.MonthNames[0] == "M01")
                return DateTimeFormatInfo.InvariantInfo;

            // The date codes count months of the Gregorian calendar, whatever calendar the locale uses
            if (!(format.Calendar is GregorianCalendar))
            {
                format = (DateTimeFormatInfo)format.Clone();
                format.Calendar = new GregorianCalendar();
            }

            return format;
        }
    }
}
