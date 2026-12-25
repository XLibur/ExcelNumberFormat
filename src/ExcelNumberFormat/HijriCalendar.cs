using System;

namespace ExcelNumberFormat
{
    /// <summary>
    /// The Hijri calendar that Excel 16 shows after B2, found by testing Excel 16. It is the tabular calendar: twelve months of 30 and 29 days in turn,
    /// and a last month of 30 days in the years 2, 5, 7, 10, 13, 15, 18, 21, 24, 26 and 29 of each 30 years. The .NET calendars count other days.
    /// </summary>
    internal static class HijriCalendar
    {
        private const int DaysPerYear = 354;

        private const int YearsPerCycle = 30;

        private const int LeapYearsPerCycle = 11;

        private const int DaysPerCycle = DaysPerYear * YearsPerCycle + LeapYearsPerCycle;

        /// <summary>
        /// The days from 1 January of the year 1 to the day before the first day of the Hijri year 1, which is 15 July 622 in the calendar of .NET.
        /// </summary>
        private const int DaysBeforeFirstYear = 227012;

        /// <summary>
        /// Converts a date of the usual calendar. Returns false for a date before the Hijri year 1.
        /// </summary>
        public static bool TryGetDate(DateTime date, out int year, out int month, out int day)
        {
            var dayNumber = (int)(date.Ticks / TimeSpan.TicksPerDay) - DaysBeforeFirstYear;
            year = (int)((long)YearsPerCycle * (dayNumber - 1) / DaysPerCycle) + 1;
            while (year > 1 && GetDaysBeforeYear(year) >= dayNumber)
                year--;

            while (GetDaysBeforeYear(year + 1) < dayNumber)
                year++;

            // Two months have 59 days, and the last month takes the day that a leap year adds
            var dayOfYear = dayNumber - GetDaysBeforeYear(year);
            month = Math.Min(12, (dayOfYear - 1) * 2 / 59 + 1);
            day = dayOfYear - (29 * (month - 1) + month / 2);
            return dayNumber > 0;
        }

        private static int GetDaysBeforeYear(int year)
        {
            return DaysPerYear * (year - 1) + (LeapYearsPerCycle * (year - 1) + 15) / YearsPerCycle;
        }
    }
}
