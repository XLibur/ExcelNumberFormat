namespace ExcelNumberFormat
{
    /// <summary>
    /// The name that a weekday code or the name of a month shows after B2, found by testing Excel 16.
    /// It depends on the date codes before it in the section, see <see cref="DateToken.SetPrefixNames"/>.
    /// </summary>
    internal enum HijriPrefixName : byte
    {
        /// <summary>The section has no B2 that names apply to.</summary>
        None,

        /// <summary>The name of the weekday of Excel or of the month, in the names of the locale code.</summary>
        Locale,

        /// <summary>The name of the month in the language of the calendar, which is Arabic without a calendar in the locale code.</summary>
        CalendarMonth,

        /// <summary>The Arabic name of the real weekday, also for a month code. On 1 January 1900 it is Monday, where the weekday of Excel is Sunday.</summary>
        RealWeekday,

        /// <summary>The name of the weekday that has the number of the month, and Saturday from the month 7 on, in the language of the calendar.</summary>
        WeekdayOfMonth,
    }

    /// <summary>
    /// What the date codes of a section after B2 have shown so far.
    /// </summary>
    internal enum HijriPrefixState : byte
    {
        /// <summary>The section has no B2 that names apply to.</summary>
        None,

        /// <summary>No date code yet, in a section without a language that Excel knows.</summary>
        Start,

        /// <summary>A number or a time came first, or the section has a language that Excel knows or a calendar with the same names for each language.</summary>
        Date,

        /// <summary>The name of a weekday came first.</summary>
        Weekday,

        /// <summary>The name of a month in the language of the calendar was shown.</summary>
        Month,

        /// <summary>The section has a calendar in its locale code, without a language that Excel knows.</summary>
        NoLanguage,
    }
}
