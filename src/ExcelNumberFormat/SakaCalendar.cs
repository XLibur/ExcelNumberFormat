using System;

namespace ExcelNumberFormat
{
    /// <summary>
    /// The Saka calendar that Excel 16 shows for the calendar 10 of a locale code, found by testing Excel 16. It is the national calendar of India.
    /// Its year starts on 22 March, or on 21 March in a leap year of the usual calendar. The first month has 30 days, or 31 in a leap year,
    /// the next five have 31 and the last six have 30.
    /// </summary>
    internal static class SakaCalendar
    {
        /// <summary>
        /// The years that the Saka year is behind the usual year in which it starts.
        /// </summary>
        private const int YearOffset = 78;

        private const int DaysPerShortMonth = 30;

        private const int DaysPerLongMonth = 31;

        private const int LongMonths = 5;

        /// <summary>
        /// Converts a date of the usual calendar.
        /// </summary>
        public static void GetDate(DateTime date, out int year, out int month, out int day)
        {
            var startYear = date.Year;
            var start = GetFirstDay(startYear);
            if (date < start)
                start = GetFirstDay(--startYear);

            year = startYear - YearOffset;
            var dayOfYear = (date.Date - start).Days;
            var firstMonth = DateTime.IsLeapYear(startYear) ? DaysPerLongMonth : DaysPerShortMonth;
            if (dayOfYear < firstMonth)
            {
                month = 1;
                day = dayOfYear + 1;
                return;
            }

            dayOfYear -= firstMonth;
            if (dayOfYear < LongMonths * DaysPerLongMonth)
            {
                month = 2 + dayOfYear / DaysPerLongMonth;
                day = dayOfYear % DaysPerLongMonth + 1;
                return;
            }

            dayOfYear -= LongMonths * DaysPerLongMonth;
            month = 2 + LongMonths + dayOfYear / DaysPerShortMonth;
            day = dayOfYear % DaysPerShortMonth + 1;
        }

        private static DateTime GetFirstDay(int year)
        {
            return new DateTime(year, 3, DateTime.IsLeapYear(year) ? 21 : 22);
        }
    }
}
