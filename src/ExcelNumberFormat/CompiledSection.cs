using System.Collections.Generic;

namespace ExcelNumberFormat
{
    /// <summary>
    /// The size of a section as Excel 16 compiles it, found by testing Excel 16. Excel writes the parts of a section to a buffer of 255 bytes, and starts no part after byte 246.
    /// It then stores the sections of a format one after the other in 255 bytes. Most parts take the same room in both: 3 bytes for a literal character, 2 for each character of quoted text and 2 more, 1 byte for a date code.
    /// </summary>
    internal sealed class CompiledSection
    {
        public const int Capacity = 255;

        public const string CalendarPrefix = "B1";

        private const int LastPartStart = 246;

        private const int CharacterSize = 3;

        private const int LongAmPmSize = 11;

        private const int ShortAmPmSize = 7;

        private readonly int storedBefore;

        private int written;

        private int stored;

        private CompiledSection(int storedBefore)
        {
            this.storedBefore = storedBefore;
        }

        public bool Overflows { get; private set; }

        public int StoredSize => stored;

        public bool HasTextPlaceholder { get; private set; }

        public bool IsBareGeneral { get; private set; }

        /// <summary>
        /// The bytes that Excel adds for the sections a format does not have. A format without a section for text gets one of 2 bytes, and a lone section for text gets a General of 1 byte for numbers.
        /// A format that starts with a section of only General gets neither.
        /// </summary>
        public static int ImpliedSize(int sectionCount, bool hasTextSection, bool startsWithGeneral)
        {
            const int MaxSections = 4;
            if (sectionCount >= MaxSections || startsWithGeneral)
                return 0;

            if (hasTextSection)
                return sectionCount == 1 ? 1 : 0;

            return 2;
        }

        public static CompiledSection Measure(List<string> tokens, bool isDate, int storedBefore)
        {
            var section = new CompiledSection(storedBefore);
            section.Add(tokens, isDate);
            section.Overflows |= section.written > Capacity;
            return section;
        }

        private void Add(List<string> tokens, bool isDate)
        {
            var number = new NumberLayout();
            var parts = 0;
            var generals = 0;
            var hasSubSecond = false;
            var hasDateCode = false;
            var isElapsed = FindElapsed(tokens);
            var amPmSize = 0;
            string previous = null;

            for (var i = 0; i < tokens.Count; i++)
            {
                var token = tokens[i];
                var before = previous;
                var amPmBefore = amPmSize;
                previous = token;
                amPmSize = 0;

                if (token[0] == '[' && !Token.IsDurationPart(token))
                {
                    if (token.Length > 1 && token[1] == '$')
                    {
                        number.EndRun();
                        AddLocale(token);
                        parts++;
                    }
                    else
                    {
                        const int ConditionSize = 10;
                        stored += token.Length > 1 && token[1] is '<' or '>' or '=' ? ConditionSize : 2;
                    }

                    continue;
                }

                parts++;
                if (token == ",")
                {
                    if (before == ",")
                        continue;

                    var isAfterNumber = !isDate && before != null && Token.IsNumberPart(before);
                    number.AddComma(isAfterNumber);
                    Write(isAfterNumber ? 0 : CharacterSize);
                    continue;
                }

                if (Token.IsPlaceholder(token) && !isDate)
                {
                    if (number.AddPlaceholder(token[0]))
                        Write(2);

                    continue;
                }

                var wasCommaAfterNumber = number.IsAfterNumberComma;
                number.EndRun();
                if (Token.IsDurationPart(token))
                {
                    WriteTimeCode(0, isElapsed[i]);
                    hasDateCode = true;
                }
                else if (Token.IsAmPm(token))
                {
                    // After an AM/PM or a colon Excel reads no more of a number
                    amPmSize = token.Length == 5 ? LongAmPmSize : ShortAmPmSize;
                    isDate = true;
                    if (amPmBefore == 0)
                    {
                        Write(amPmSize);
                    }
                    else
                    {
                        // A run of AM/PM and A/P is one AM/PM
                        written += LongAmPmSize - amPmBefore;
                        stored += LongAmPmSize - amPmBefore;
                        amPmSize = LongAmPmSize;
                    }
                }
                else if (token == ":")
                {
                    // A run of colons is one, and is stored as 1 byte after a date code
                    if (before != ":")
                        Write(CharacterSize, hasDateCode ? 1 : CharacterSize);

                    isDate = true;
                }
                else if (token == ".")
                {
                    if (!isDate)
                    {
                        number.AddDecimalPoint();
                        Write(1);
                    }
                    else if (i + 1 < tokens.Count && tokens[i + 1] == "0")
                    {
                        // The first fraction of a second stores 2 bytes more
                        Write(2, hasSubSecond ? 2 : 4);
                        hasSubSecond = true;
                        hasDateCode = true;
                        while (i + 1 < tokens.Count && tokens[i + 1] == "0")
                            i++;
                    }
                    else
                    {
                        Write(CharacterSize);
                    }
                }
                else if (Token.IsDigit19(token))
                {
                    if (!isDate)
                        number.AddDigit(wasCommaAfterNumber);

                    Write(CharacterSize);
                }
                else if (token == "/")
                {
                    if (isDate)
                    {
                        Write(1);
                    }
                    else
                    {
                        Write(1, 3);
                        var slash = i;
                        i = AddConstantDenominator(tokens, i);
                        number.AddSlash(i == slash);
                        previous = tokens[i];
                    }
                }
                else if (Token.IsExponent(token))
                {
                    if (isDate)
                    {
                        // An era year and a sign as text
                        Write(1);
                        Write(CharacterSize);
                        hasDateCode = true;
                    }
                    else
                    {
                        Write(3, 5);
                        number.AddExponent();
                    }
                }
                else if (token == "$" || token == "@" || Token.IsGeneral(token) || token == CalendarPrefix)
                {
                    // After a B1 or B2 a section takes no number
                    Write(1);
                    isDate |= token == CalendarPrefix;
                    HasTextPlaceholder |= token == "@";
                    if (Token.IsGeneral(token))
                        generals++;
                }
                else if (Token.IsDatePart(token))
                {
                    WriteTimeCode(1, isElapsed != null && isElapsed[i]);
                    hasDateCode = true;
                }
                else if (token[0] == '"')
                {
                    Write(2 * (token.Length - 2) + 2);
                }
                else
                {
                    Write(CharacterSize);
                }
            }

            stored += number.StoredExtra;

            // Excel shows a section of only a color or a condition as General
            if (parts == 0 && tokens.Count > 0)
                stored++;

            IsBareGeneral = tokens.Count > 0 && parts == generals;
        }

        /// <summary>
        /// Finds the codes that show an elapsed time, or returns null if the section has none. The brackets of an elapsed time such as [m] apply to the largest unit of time in the section, and to each code for it.
        /// So in "[m] h" the h is the elapsed time and the [m] is the minute.
        /// </summary>
        private static bool[] FindElapsed(List<string> tokens)
        {
            var largest = '\0';
            foreach (var token in tokens)
            {
                if (Token.IsDurationPart(token))
                    largest = char.ToLowerInvariant(token[1]);
            }

            if (largest == '\0')
                return null;

            var isMinute = DateToken.FindMinutes(tokens);
            var units = new char[tokens.Count];
            for (var i = 0; i < tokens.Count; i++)
            {
                var token = tokens[i];
                if (Token.IsDurationPart(token))
                    units[i] = char.ToLowerInvariant(token[1]);
                else if (token != CalendarPrefix && !Token.IsAmPm(token) && Token.IsDatePart(token) && char.ToLowerInvariant(token[0]) is 'h' or 's')
                    units[i] = char.ToLowerInvariant(token[0]);
                else if (isMinute[i])
                    units[i] = 'm';

                if (units[i] == 'h' || (units[i] == 'm' && largest == 's' && isMinute[i]))
                    largest = units[i];
            }

            var isElapsed = new bool[tokens.Count];
            for (var i = 0; i < tokens.Count; i++)
                isElapsed[i] = units[i] == largest;

            return isElapsed;
        }

        /// <summary>
        /// A code for an elapsed time stores 2 bytes, and Excel needs room for 4 bytes to store it. A code in brackets that is not the elapsed time stores 1 byte, as other date codes do.
        /// </summary>
        private void WriteTimeCode(int writtenSize, bool isElapsed)
        {
            Write(writtenSize, isElapsed ? 2 : 1);
            Overflows |= isElapsed && storedBefore + stored + 2 > Capacity;
        }

        /// <summary>
        /// A denominator that is a number, as in "0/16" or "0/05". Excel stores it as quoted text. Returns the position of its last digit, or of the slash if the denominator has placeholders only.
        /// </summary>
        private int AddConstantDenominator(List<string> tokens, int slash)
        {
            var end = slash;
            var isNumber = false;
            while (end + 1 < tokens.Count && Token.IsDigit09(tokens[end + 1]))
            {
                end++;
                isNumber |= Token.IsDigit19(tokens[end]);
            }

            if (!isNumber)
                return slash;

            var digits = end - slash;
            Write(CharacterSize * digits, 2 * digits + 2);
            return end;
        }

        /// <summary>
        /// A [$symbol-locale] part takes 11 bytes and 2 for each character of the symbol. Excel first writes the text of the locale too, with 2 bytes for each character.
        /// </summary>
        private void AddLocale(string token)
        {
            const int EmptySize = 11;
            const int BracketsAndDash = 4;
            var dash = token.IndexOf('-');
            var symbolLength = (dash < 0 ? token.Length - 1 : dash) - 2;
            Overflows |= dash >= 0 && written + 2 * (token.Length - BracketsAndDash) + 4 > LastPartStart;
            Write(EmptySize + 2 * symbolLength);
        }

        private void Write(int size)
        {
            Write(size, size);
        }

        private void Write(int writtenSize, int storedSize)
        {
            Overflows |= written > LastPartStart;
            written += writtenSize;
            stored += storedSize;
        }

        private struct NumberLayout
        {
            private bool hasNumber;
            private bool hasThousands;
            private bool hasDecimalPoint;
            private bool hasExponent;
            private bool hasSlash;
            private bool isInDenominator;
            private bool hasPartAfterFraction;
            private bool isCommaAfterNumber;
            private char run;
            private char firstPlaceholder;
            private int integerPlaceholders;
            private int placeholdersInRow;
            private int lastRunLength;

            public readonly bool IsAfterNumberComma => isCommaAfterNumber;

            private readonly bool IsInInteger => !hasDecimalPoint && !hasExponent && !hasSlash;

            /// <summary>
            /// A number stores 4 bytes more. A thousands separator stores 1 more, and 1 more for each of an exponent and a placeholder, digit or decimal point after a fraction.
            /// Excel stores a number with a thousands separator with at least four placeholders before the decimal point, and adds # for those. They take 2 bytes unless the number starts with #.
            /// </summary>
            public readonly int StoredExtra
            {
                get
                {
                    const int GroupSize = 4;
                    if (!hasNumber)
                        return 0;

                    var extra = 4;
                    if (hasThousands)
                    {
                        extra += 1 + (hasExponent ? 1 : 0) + (hasPartAfterFraction ? 1 : 0);
                        if (integerPlaceholders < GroupSize && firstPlaceholder != '#')
                            extra += 2;
                    }

                    return extra;
                }
            }

            /// <summary>
            /// Adds a placeholder and returns whether it starts a run. A run has one kind of placeholder, and a comma after a placeholder does not end it.
            /// </summary>
            public bool AddPlaceholder(char placeholder)
            {
                hasNumber = true;
                var startsRun = run != placeholder;
                run = placeholder;
                placeholdersInRow++;
                hasPartAfterFraction |= hasSlash && !isInDenominator;

                if (IsInInteger)
                {
                    integerPlaceholders++;
                    hasThousands |= isCommaAfterNumber;
                    if (firstPlaceholder == '\0')
                        firstPlaceholder = placeholder;
                }

                isCommaAfterNumber = false;
                return startsRun;
            }

            public void AddComma(bool isAfterNumber)
            {
                isCommaAfterNumber = isAfterNumber;
            }

            public void AddDigit(bool wasCommaAfterNumber)
            {
                hasNumber = true;
                hasThousands |= wasCommaAfterNumber && IsInInteger;
                hasPartAfterFraction |= hasSlash;
            }

            public void AddDecimalPoint()
            {
                hasNumber = true;
                hasPartAfterFraction |= hasSlash;
                hasDecimalPoint = true;
            }

            public void AddExponent()
            {
                hasExponent = true;
            }

            public void AddSlash(bool hasPlaceholderDenominator)
            {
                if (IsInInteger)
                    integerPlaceholders -= lastRunLength;

                hasSlash = true;
                isInDenominator = hasPlaceholderDenominator;
            }

            public void EndRun()
            {
                isCommaAfterNumber = false;
                if (run != '\0')
                    isInDenominator = false;

                run = '\0';
                lastRunLength = placeholdersInRow;
                placeholdersInRow = 0;
            }
        }
    }
}
