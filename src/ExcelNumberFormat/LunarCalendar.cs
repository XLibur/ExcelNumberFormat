using System;

namespace ExcelNumberFormat
{
    /// <summary>
    /// The lunar calendars that Excel 16 shows for the calendars 0E, 0F, 11, 12 and 13 of a locale code, recorded from Excel 16 and compared for each day up to 31 December 9999.
    /// The months of a year have the numbers 1 to 12, or 1 to 13 in a year with a leap month. Excel has the years 1960 to 2050 in a table and repeats them before and after it.
    /// So the dates are those of the real calendar only in these years. The calendars of .NET do not repeat years.
    /// </summary>
    internal static class LunarCalendar
    {
        private const int FirstYear = 1960;

        private const int DaysPerShortMonth = 29;

        private const int MonthBits = 13;

        private const int DaysPerCommonYear = 365;

        /// <summary>
        /// A value for each year from <see cref="FirstYear"/> of the calendars 0E, 12 and 13. The low 13 bits are the months, and the bit of a month is set if the month has 30 days. The lowest bit is the first month.
        /// The bits above them are the days from 1 January to the first day of the lunar year.
        /// </summary>
        private static readonly int[] JapaneseYears =
        {
            0x36AB5, 0x5AAD5, 0x466D2, 0x30EA5, 0x56EA5, 0x40E4A, 0x2AC96, 0x4EA9B, 0x3B556, 0x5E56A,
            0x48B59, 0x35752, 0x5A752, 0x42725, 0x2D64B, 0x52A4B, 0x3D2AB, 0x602AD, 0x4A56B, 0x36B69,
            0x5CDA9, 0x46D92, 0x31B25, 0x56D25, 0x41A4D, 0x64A56, 0x4E2B6, 0x395AD, 0x606D4, 0x48DA9,
            0x35D92, 0x5AE92, 0x44D26, 0x2CA56, 0x50A57, 0x3D2B6, 0x62B5A, 0x4C6D4, 0x36EC9, 0x5C749,
            0x46693, 0x2F527, 0x5452B, 0x3EA5B, 0x2B55A, 0x4E36A, 0x39B55, 0x60BA4, 0x4AB49, 0x33A93,
            0x58A95, 0x4252D, 0x2CA5D, 0x50AAD, 0x3D5AA, 0x625D2, 0x4CDA5, 0x37D4A, 0x5CD4A, 0x46A95,
            0x3152D, 0x54556, 0x3EAB5, 0x2B5AA, 0x506D2, 0x38EA5, 0x5EEA5, 0x4AE4A, 0x34C96, 0x56C9B,
            0x4255A, 0x2CAD5, 0x52B69, 0x3D752, 0x62752, 0x4CB25, 0x3764B, 0x5AA4B, 0x444AB, 0x2E55B,
            0x5456D, 0x3EB69, 0x2BB52, 0x50D92, 0x3BD25, 0x5ED25, 0x48A4D, 0x334AD, 0x582B6, 0x405B5,
            0x2CDA9,
        };

        /// <summary>
        /// The same for the calendars 0F and 11, which have other days in 36 of the years.
        /// </summary>
        private static readonly int[] ChineseYears =
        {
            0x36AB5, 0x5AAD5, 0x466D2, 0x30EA5, 0x56EA5, 0x4064A, 0x28C97, 0x4EA9B, 0x3B55A, 0x5E56A,
            0x48B69, 0x35752, 0x5AB52, 0x42B25, 0x2D64B, 0x52A4B, 0x3D4AB, 0x602AD, 0x4A56D, 0x36B69,
            0x5CDA9, 0x46D92, 0x31D25, 0x56D25, 0x41A4D, 0x64A56, 0x4E2B6, 0x385B5, 0x5E6D5, 0x48EC9,
            0x35E92, 0x5AE92, 0x44D26, 0x2CA56, 0x50A57, 0x3D4D6, 0x6235A, 0x4A6D5, 0x376C9, 0x5C749,
            0x46693, 0x2F52B, 0x5452B, 0x3EA5B, 0x2B55A, 0x4E56A, 0x39B55, 0x60BA4, 0x4AB49, 0x33A93,
            0x58A95, 0x4252D, 0x2CAAD, 0x50AB5, 0x3D5AA, 0x625D2, 0x4CDA5, 0x37D4A, 0x5CD4A, 0x46C95,
            0x3152E, 0x54556, 0x3EAB5, 0x2B5B2, 0x506D2, 0x38EA5, 0x5E725, 0x4864B, 0x32C97, 0x56CAB,
            0x4255A, 0x2CAD6, 0x52B69, 0x3D752, 0x62B52, 0x4CB25, 0x37A4B, 0x5AA4B, 0x444AB, 0x2E55B,
            0x545AD, 0x3EB6A, 0x2BB52, 0x50D92, 0x3BD25, 0x5ED25, 0x48A55, 0x334AD, 0x584B6, 0x405B5,
            0x2CDAA,
        };

        /// <summary>
        /// Converts a date of the usual calendar.
        /// </summary>
        public static void GetDate(DateTime date, bool isChinese, out int year, out int month, out int day)
        {
            var years = isChinese ? ChineseYears : JapaneseYears;
            var dayOfYear = GetDayOfYear(date, years, out var index, out year);
            month = 1;
            for (var months = years[index]; ; months >>= 1)
            {
                var days = DaysPerShortMonth + (months & 1);
                if (dayOfYear < days)
                    break;

                dayOfYear -= days;
                month++;
            }

            day = dayOfYear + 1;
        }

        /// <summary>
        /// The weekday that Excel shows for a date after B2. It makes the date from the lunar date again, so it has none for a day that is not in the lunar year of the table,
        /// and that of the day before if the lunar year is the last one of the table.
        /// </summary>
        public static bool TryGetDayOfWeek(DateTime date, bool isChinese, out DayOfWeek dayOfWeek)
        {
            const int DaysPerWeek = 7;
            var years = isChinese ? ChineseYears : JapaneseYears;
            var dayOfYear = GetDayOfYear(date, years, out var index, out _);
            dayOfWeek = date.DayOfWeek;
            if (index == years.Length - 1)
            {
                if (GetRemainder(date.Year - FirstYear, years.Length) == 0)
                    dayOfWeek = (DayOfWeek)(((int)dayOfWeek + DaysPerWeek - 1) % DaysPerWeek);

                return true;
            }

            var daysInYear = DateTime.IsLeapYear(FirstYear + index) ? DaysPerCommonYear + 1 : DaysPerCommonYear;
            return dayOfYear < daysInYear + (years[index + 1] >> MonthBits) - (years[index] >> MonthBits);
        }

        /// <summary>
        /// The number of days before a date in its lunar year, the index of that year in the table and its number.
        /// </summary>
        private static int GetDayOfYear(DateTime date, int[] years, out int index, out int year)
        {
            index = GetRemainder(date.Year - FirstYear, years.Length);
            year = date.Year;
            var dayOfYear = date.DayOfYear - 1 - (years[index] >> MonthBits);
            if (dayOfYear < 0)
            {
                // The date is in the lunar year before. Where that is the last year of the table, Excel does not count the year down, and takes it for a common year
                var isFirstYear = index == 0;
                index = isFirstYear ? years.Length - 1 : index - 1;
                if (!isFirstYear)
                    year--;

                var daysInYear = !isFirstYear && year > 0 && DateTime.IsLeapYear(year) ? DaysPerCommonYear + 1 : DaysPerCommonYear;
                dayOfYear = date.DayOfYear - 1 + daysInYear - (years[index] >> MonthBits);
            }

            return dayOfYear;
        }

        private static int GetRemainder(int value, int divisor)
        {
            var remainder = value % divisor;
            return remainder < 0 ? remainder + divisor : remainder;
        }
    }
}
