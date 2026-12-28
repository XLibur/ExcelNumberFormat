namespace ExcelNumberFormat
{
    /// <summary>
    /// The code directly after an elapsed hour such as [h], in a section with an AM/PM before it and no other hour. Excel 16 misreads it, which is likely a defect of it.
    /// Recordings show that Excel adds 11 to the byte of the code after [h], so "d" becomes the code of the minute and "yyyy" becomes a code that shows nothing.
    /// </summary>
    internal static class MisreadCode
    {
        /// <summary>
        /// Gets the token that Excel shows for a code, or null in <paramref name="misread"/> if it shows nothing.
        /// Returns false for the parts that take more than one byte or become the code of such a part: "m", "yy", "mmm", "mmmm", a fraction of a second and a literal.
        /// Excel then runs the bytes after them as codes, and the library shows them as they are written.
        /// </summary>
        public static bool TryCreate(string token, int lcid, int tagIndex, bool hasLocaleBefore, bool hasHijriPrefix, out DateToken? misread)
        {
            misread = null;
            if (Token.IsGeneral(token) || Token.IsWeekday(token))
                return true;

            if (!Token.IsDatePart(token))
                return false;

            const int WholeName = 4;
            const int ShortName = 3;
            var length = token.Length;
            switch (char.ToLowerInvariant(token[0]))
            {
                case 'd' when length == 1:
                    misread = new DateToken(DateTokenKind.Minute, 2);
                    return true;

                case 'd' when length < 4:
                    misread = new DateToken(DateTokenKind.Second, length - 1);
                    return true;

                case 'd':
                    misread = new DateToken(DateTokenKind.Year, hasLocaleBefore && LocaleCode.HasLongYears(lcid) ? 4 : 2, yearOffset: hasLocaleBefore ? LocaleCode.GetYearOffset(lcid) : 0);
                    return true;

                case 's':
                    misread = length == 1 ? new DateToken(DateTokenKind.DateSeparator) : new DateToken(DateTokenKind.Literal, text: ":");
                    return true;

                case 'e' when length == 1:
                    misread = new DateToken(hasLocaleBefore ? DateTokenKind.Day : DateTokenKind.ThaiDay, 2);
                    return true;

                case 'e':
                    // A locale code without a language that Excel knows has no short names here
                    var hasShortNames = hasHijriPrefix || LocaleCode.HasDateNames(lcid, tagIndex);
                    misread = hasLocaleBefore ? new DateToken(DateTokenKind.Weekday, hasShortNames ? ShortName : WholeName) : new DateToken(DateTokenKind.ThaiWeekday);
                    return true;

                case 'g' when length > 2:
                    misread = new DateToken(hasLocaleBefore ? DateTokenKind.Day : DateTokenKind.ThaiDay, 1);
                    return true;

                case 'm' when length == 5:
                    misread = new DateToken(hasLocaleBefore ? DateTokenKind.Month : DateTokenKind.ThaiMonth, 1);
                    return true;

                case 'm':
                    return length == 2;

                case 'y':
                    return length > 2;

                case 'g':
                case 'b':
                    return true;

                default:
                    return false;
            }
        }
    }
}
