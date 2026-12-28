namespace ExcelNumberFormat
{
    /// <summary>
    /// The calendar that gives a date section its year, the number of its month and its day.
    /// </summary>
    internal enum DateCalendar : byte
    {
        /// <summary>The usual calendar as Excel counts it in the 1900 date system, with a day 0 of January 1900 and a 29 February 1900.</summary>
        Excel,

        /// <summary>The usual calendar with real dates. It has no day 0 of January 1900 and no 29 February 1900.</summary>
        Gregorian,

        /// <summary>The Hijri calendar, see <see cref="HijriCalendar"/>.</summary>
        Hijri,

        /// <summary>The Um Al Qura calendar, see <see cref="UmAlQuraCalendar"/>. It is a Hijri calendar with other days in some years.</summary>
        UmAlQura,

        /// <summary>The Persian calendar, as .NET counts it. It has real dates.</summary>
        Persian,

        /// <summary>The Hebrew calendar, see <see cref="HebrewCalendar"/>. It has real dates.</summary>
        Hebrew,

        /// <summary>The Saka calendar, see <see cref="SakaCalendar"/>. It has real dates.</summary>
        Saka,

        /// <summary>The lunar calendar of the calendars 0E, 12 and 13, see <see cref="LunarCalendar"/>. It has real dates.</summary>
        JapaneseLunar,

        /// <summary>The lunar calendar of the calendars 0F and 11, see <see cref="LunarCalendar"/>. It has real dates.</summary>
        ChineseLunar,

        /// <summary>The Hijri calendar of the B2 prefix without a calendar in a locale code. Excel shows no real weekday in it from the year 9000 on.</summary>
        HijriPrefix,

        /// <summary>A calendar that the library does not know, for which it shows no date.</summary>
        Unknown,
    }
}
