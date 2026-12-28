using System;

namespace ExcelNumberFormat
{
    /// <summary>
    /// The Hebrew calendar that Excel 16 shows for the calendar 08 of a locale code, found by testing Excel 16. A year has 12 months, or 13 in a leap year,
    /// and the months 6 and 7 of a leap year are the two months Adar. Excel has the years 1585 to 2238 of the usual calendar in a table,
    /// and repeats them after 2238. So the year 5999 is no true Hebrew year, and it starts again as the year 5345 did. All days up to 31 December 9999 were compared.
    /// </summary>
    internal static class HebrewCalendar
    {
        private const int YearsPerCycle = 19;

        private const int MonthsPerCycle = 235;

        private const int LeapYearsPerCycle = 7;

        private const int DaysPerShortMonth = 29;

        /// <summary>
        /// The parts of a day. A month of the moon has 29 days and <see cref="PartsPerMonth"/> parts.
        /// </summary>
        private const int PartsPerDay = 25920;

        private const int PartsPerMonth = 13753;

        /// <summary>
        /// The parts of the day at which the first month of the year 1 starts.
        /// </summary>
        private const int FirstMonthParts = 12084;

        private const int FirstTableYear = 1585;

        private const int LastTableYear = 2238;

        /// <summary>
        /// The Hebrew year on 1 January of <see cref="FirstTableYear"/>.
        /// </summary>
        private const int FirstHebrewTableYear = 5345;

        private const int TableYears = LastTableYear - FirstTableYear + 1;

        /// <summary>
        /// The first year in which Excel shows no name of a month, but #####.
        /// </summary>
        public const int FirstYearWithoutMonthNames = 8263;

        private const double AverageDaysPerYear = 365.2468;

        /// <summary>
        /// The days from the first day of the Hebrew year 1 to 1 January of the year 1 in the calendar of .NET.
        /// </summary>
        private const int DaysBeforeFirstDate = 1373428;

        /// <summary>
        /// Converts a date of the usual calendar.
        /// </summary>
        public static void GetDate(DateTime date, out int year, out int month, out int day)
        {
            var repeatedYears = 0;
            var firstDay = new DateTime(date.Year, 1, 1);
            var dayOfDateYear = date.DayOfYear - 1;
            if (date.Year > LastTableYear)
            {
                repeatedYears = (date.Year - FirstTableYear) / TableYears * TableYears;
                firstDay = new DateTime(date.Year - repeatedYears, 1, 1);

                // Excel counts 29 February in each fourth year here, also in 2300, which has none
                if (date.Month > 2 && date.Year % 4 == 0 && !DateTime.IsLeapYear(date.Year))
                    dayOfDateYear++;
            }

            var dayNumber = (int)(firstDay.Ticks / TimeSpan.TicksPerDay) + dayOfDateYear + DaysBeforeFirstDate;
            var firstDayAfterTable = GetFirstDay(FirstHebrewTableYear + TableYears);
            if (dayNumber >= firstDayAfterTable && firstDay.Year == LastTableYear)
            {
                dayNumber += GetFirstDay(FirstHebrewTableYear) - firstDayAfterTable;
                repeatedYears += TableYears;
            }

            year = (int)(dayNumber / AverageDaysPerYear) + 1;
            while (GetFirstDay(year) > dayNumber)
                year--;

            while (GetFirstDay(year + 1) <= dayNumber)
                year++;

            var dayOfYear = dayNumber - GetFirstDay(year);
            var daysInYear = GetFirstDay(year + 1) - GetFirstDay(year);
            month = 1;
            for (var days = GetDaysInMonth(month, daysInYear); dayOfYear >= days; days = GetDaysInMonth(month, daysInYear))
            {
                dayOfYear -= days;
                month++;
            }

            day = dayOfYear + 1;
            year += repeatedYears;
        }

        /// <summary>
        /// The weekday that Excel shows for a date after B2. After its table, it counts 29 February in each fourth year, also in 2300, and takes 31 December of such a year for the day after it if the year that it repeats has none.
        /// </summary>
        public static DayOfWeek GetDayOfWeek(DateTime date)
        {
            const int DaysPerWeek = 7;
            if (date.Year <= LastTableYear)
                return date.DayOfWeek;

            var extraDays = GetSkippedLeapDays(date.Month > 2 ? date.Year : date.Year - 1) - GetSkippedLeapDays(LastTableYear);
            if (date.Year % 4 == 0 && date.Month == 12 && date.Day == 31)
            {
                // The Hebrew date is in the year before the table then, and 1584 has a 29 February
                var repeatedYear = FirstTableYear + (date.Year - FirstTableYear) % TableYears;
                if (repeatedYear != LastTableYear && !DateTime.IsLeapYear(repeatedYear))
                    extraDays++;
            }

            return (DayOfWeek)(((int)date.DayOfWeek + extraDays) % DaysPerWeek);
        }

        /// <summary>
        /// The number of fourth years up to a year that have no 29 February.
        /// </summary>
        private static int GetSkippedLeapDays(int year)
        {
            return year / 100 - year / 400;
        }

        /// <summary>
        /// Whether a year has 13 months. After the table of Excel, it is the length of the year that Excel repeats.
        /// </summary>
        public static bool IsLeapYear(int year)
        {
            if (year >= FirstHebrewTableYear + TableYears)
                year = FirstHebrewTableYear + (year - FirstHebrewTableYear) % TableYears;

            return (LeapYearsPerCycle * year + 1) % YearsPerCycle < LeapYearsPerCycle;
        }

        /// <summary>
        /// Whether Excel shows the names of the months of a year. It shows ##### from the year 8263 on, and in the Hebrew language also in each year that 1000 divides, such as 6000.
        /// </summary>
        public static bool HasMonthNames(int year, bool isHebrew)
        {
            return year < FirstYearWithoutMonthNames && !(isHebrew && year % 1000 == 0);
        }

        /// <summary>
        /// The days of a month in a year of 353, 354 or 355 days, or of 383, 384 or 385 days in a leap year.
        /// </summary>
        private static int GetDaysInMonth(int month, int daysInYear)
        {
            const int FirstLeapYearDays = 383;
            const int FirstMonthOfTurns = 6;
            var isLeapYear = daysInYear >= FirstLeapYearDays;
            var extraDays = daysInYear - (isLeapYear ? FirstLeapYearDays : FirstLeapYearDays - DaysPerShortMonth - 1);
            switch (month)
            {
                case 1:
                case 5:
                    return DaysPerShortMonth + 1;
                case 2:
                    return extraDays == 2 ? DaysPerShortMonth + 1 : DaysPerShortMonth;
                case 3:
                    return extraDays == 0 ? DaysPerShortMonth : DaysPerShortMonth + 1;
                case 4:
                    return DaysPerShortMonth;
            }

            // The months have 30 and 29 days in turn. A leap year adds a month of 30 days before them
            var isLongMonth = (month - FirstMonthOfTurns) % 2 == (isLeapYear ? 0 : 1);
            return isLongMonth ? DaysPerShortMonth + 1 : DaysPerShortMonth;
        }

        /// <summary>
        /// The days from the first day of the year 1 to the first day of a year.
        /// The year starts on the day of its new moon or up to two days later, so that no year has 356 or 382 days.
        /// </summary>
        private static int GetFirstDay(int year)
        {
            const int DaysOfTooLongYear = 356;
            const int DaysOfTooShortYear = 382;
            var day = GetNewMoonDay(year);
            if (GetNewMoonDay(year + 1) - day == DaysOfTooLongYear)
                return day + 2;

            return day - GetNewMoonDay(year - 1) == DaysOfTooShortYear ? day + 1 : day;
        }

        /// <summary>
        /// The day of the new moon of the first month of a year, moved by a day if it is a Sunday, a Wednesday or a Friday.
        /// </summary>
        private static int GetNewMoonDay(int year)
        {
            const int DaysPerWeek = 7;
            var months = ((long)MonthsPerCycle * year - (MonthsPerCycle - 1)) / YearsPerCycle;
            var parts = FirstMonthParts + PartsPerMonth * months;
            var day = (int)(months * DaysPerShortMonth + parts / PartsPerDay);
            return 3 * (day + 1) % DaysPerWeek < 3 ? day + 1 : day;
        }
    }
}
