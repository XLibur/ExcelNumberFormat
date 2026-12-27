using System;

namespace ExcelNumberFormat
{
    /// <summary>
    /// The Um Al Qura calendar that Excel 16 shows for the calendar 17 of a locale code, recorded from Excel 16 for each day of its years.
    /// Excel has it for the Hijri years 1318 to 1450, which are 30 April 1900 to 14 May 2029. It shows the days of <see cref="HijriCalendar"/> outside these years.
    /// The calendar of .NET has other days after the year 1450.
    /// </summary>
    internal static class UmAlQuraCalendar
    {
        private const int FirstYear = 1318;

        private const int MonthsPerYear = 12;

        private const int DaysPerShortMonth = 29;

        /// <summary>
        /// The first day of the first year, 30 April 1900, as a number of days from 1 January of the year 1.
        /// </summary>
        private const int FirstDayNumber = 693714;

        /// <summary>
        /// A value for each year from <see cref="FirstYear"/>. The bit of a month is set if the month has 30 days, the lowest bit is the first month.
        /// </summary>
        private static readonly ushort[] LongMonths =
        {
            0x2EA, 0x6E9, 0xED2, 0xEA4, 0xD4A, 0xA96, 0x536, 0xAB5, 0xDAA, 0xBA4,
            0xB49, 0xA93, 0x52B, 0xA57, 0x4B6, 0xAB5, 0x5AA, 0xD55, 0xD2A, 0xA56,
            0x4AE, 0x95D, 0x2EC, 0x6D5, 0x6AA, 0x555, 0x4AB, 0x95B, 0x2BA, 0x575,
            0xBB2, 0x764, 0x749, 0x655, 0x2AB, 0x55B, 0xADA, 0x6D4, 0xEC9, 0xD92,
            0xD25, 0xA4D, 0x2AD, 0x56D, 0xB6A, 0xB52, 0xAA5, 0xA4B, 0x497, 0x937,
            0x2B6, 0x575, 0xD6A, 0xD52, 0xA96, 0x92D, 0x25D, 0x4DD, 0xADA, 0x5D4,
            0xDA9, 0xD52, 0xAAA, 0x4D6, 0x9B6, 0x374, 0x769, 0x752, 0x6A5, 0x54B,
            0xAAB, 0x55A, 0xAD5, 0xDD2, 0xDA4, 0xD49, 0xA95, 0x52D, 0xA5D, 0x55A,
            0xAD5, 0x6AA, 0x695, 0x52B, 0xA57, 0x4AE, 0x976, 0x56C, 0xB55, 0xAAA,
            0xA55, 0x4AD, 0x95D, 0x2DA, 0x5D9, 0xDB2, 0xBA4, 0xB4A, 0xA55, 0x2B5,
            0x575, 0xB6A, 0xBD2, 0xBC4, 0xB89, 0xA95, 0x52D, 0x5AD, 0xB6A, 0x6D4,
            0xDC9, 0xD92, 0xAA6, 0x956, 0x2AE, 0x56D, 0x36A, 0xB55, 0xAAA, 0x94D,
            0x49D, 0x95D, 0x2BA, 0x5B5, 0x5AA, 0xD55, 0xA9A, 0x92E, 0x26E, 0x55D,
            0xADA, 0x6D4, 0x6A5,
        };

        /// <summary>
        /// Converts a date of the usual calendar. Returns false for a date before the Hijri year 1.
        /// </summary>
        public static bool TryGetDate(DateTime date, out int year, out int month, out int day)
        {
            var dayOfYear = (int)(date.Ticks / TimeSpan.TicksPerDay) - FirstDayNumber;
            if (dayOfYear < 0)
                return HijriCalendar.TryGetDate(date, out year, out month, out day);

            for (var i = 0; i < LongMonths.Length; i++)
            {
                for (var j = 0; j < MonthsPerYear; j++)
                {
                    var days = DaysPerShortMonth + ((LongMonths[i] >> j) & 1);
                    if (dayOfYear < days)
                    {
                        year = FirstYear + i;
                        month = j + 1;
                        day = dayOfYear + 1;
                        return true;
                    }

                    dayOfYear -= days;
                }
            }

            return HijriCalendar.TryGetDate(date, out year, out month, out day);
        }
    }
}
