using System;
using System.Buffers;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace ExcelNumberFormat
{
    internal static class Parser
    {
        public const int SystemDateLcid = 0xF800;

        public const int SystemTimeLcid = 0xF400;

        private const string SystemDatePart = "sysdate";

        private const string SystemTimePart = "systime";


        /// <summary>
        /// The most characters Excel takes for a format, counted as UTF-16 code units.
        /// </summary>
        private const int MaxFormatLength = 255;

        /// <summary>
        /// The most digit placeholders Excel takes after the decimal point of a section.
        /// </summary>
        private const int MaxDecimalPlaces = 127;

        /// <summary>
        /// The most items Excel takes in a section, see <see cref="CountItems"/>.
        /// </summary>
        private const int MaxItems = 32;

        public static List<Section> ParseSections(string formatString, out bool syntaxError)
        {
            var sections = new List<Section>();
            syntaxError = formatString != null && formatString.Length > MaxFormatLength;
            if (syntaxError)
                return sections;

            var tokenizer = new Tokenizer(formatString);
            while (true)
            {
                var section = ParseSection(tokenizer, sections.Count, out var sectionSyntaxError, out var endedWithSeparator);

                if (sectionSyntaxError)
                    syntaxError = true;

                if (section == null)
                    break;

                sections.Add(section);

                // A trailing separator ("0;") opens one more section, which is empty and hides the value.
                if (endedWithSeparator && !tokenizer.HasMore)
                {
                    sections.Add(CreateEmptySection(sections.Count));
                    break;
                }
            }

            if (!AreSectionsValid(sections) || !FitsCompiled(sections))
                syntaxError = true;

            // Excel shows a number that misses the condition of a lone section as General, as if "[<0]0.00" were "[<0]0.00;General".
            // A General section with a literal, even an empty one such as "", counts too. Only a bare "[<0]General" does not.
            if (sections.Count == 1 && sections[0].Condition != null && !IsBareGeneral(sections[0]) && !Evaluator.IsTextPlaceholderSection(sections[0]))
                sections.Add(CreateGeneralSection(1));

            ReplaceSystemFormats(sections);

            for (var i = 0; i < sections.Count; i++)
            {
                var section = sections[i];
                section.HidesSign = HidesSign(sections, i);

                // Excel applies the locale of the first section to all, but a numeral shape only to its own
                var localeNumerals = NumeralSystem.Find(sections[0].Lcid);
                section.Numerals = localeNumerals ?? NumeralSystem.Find(sections[0].Lcid, section.NumeralShape);
                section.HasNumeralsOfShape = localeNumerals == null;
            }

            return sections;
        }

        /// <summary>
        /// In the first section, [$-F800] shows the long date of the system and [$-F400] its long time, whatever else the section has.
        /// A later section with either code then shows the same as the first. Only a section for text stays as it is.
        /// </summary>
        private static void ReplaceSystemFormats(List<Section> sections)
        {
            if (sections.Count == 0 || !HasSystemFormat(sections[0]))
                return;

            var kind = (sections[0].Lcid & 0xFFFF) == SystemDateLcid ? DateTokenKind.SystemDate : DateTokenKind.SystemTime;
            for (var i = 0; i < sections.Count; i++)
            {
                if (HasSystemFormat(sections[i]))
                    sections[i] = CreateSystemSection(sections[i], kind);
            }
        }

        private static bool FitsCompiled(List<Section> sections)
        {
            var size = 0;
            var hasTextSection = false;
            var startsWithGeneral = false;
            for (var i = 0; i < sections.Count; i++)
            {
                var compiled = CompiledSection.Measure(sections[i].WrittenTokens, sections[i].IsWrittenAsDate, size);
                if (compiled.Overflows)
                    return false;

                size += compiled.StoredSize;
                hasTextSection |= compiled.HasTextPlaceholder;
                startsWithGeneral |= i == 0 && compiled.IsBareGeneral;
            }

            return size + CompiledSection.ImpliedSize(sections.Count, hasTextSection, startsWithGeneral) <= CompiledSection.Capacity;
        }

        private static bool HasSystemFormat(Section section)
        {
            return (section.Lcid & 0xFFFF) is SystemDateLcid or SystemTimeLcid && !Evaluator.IsTextPlaceholderSection(section);
        }

        private static Section CreateSystemSection(Section section, DateTokenKind kind)
        {
            return new Section()
            {
                Type = SectionType.Date,
                SectionIndex = section.SectionIndex,
                Color = section.Color,
                Condition = section.Condition,
                Lcid = section.Lcid,
                Fraction = section.Type == SectionType.Fraction ? section.Fraction : null,
                GeneralTextDateDurationParts = new List<string>(),
                DateTokens = new[] { new DateToken(kind) }
            };
        }

        /// <summary>
        /// Excel's rules, found by testing Excel 16: a format has up to four sections, and one with @ is the last. The fourth is for text and has no part of a number or date.
        /// A section with @ has no condition.
        /// </summary>
        private static bool AreSectionsValid(List<Section> sections)
        {
            if (sections.Count > 4 || (sections.Count == 4 && !IsForText(sections[3])))
                return false;

            for (var i = 0; i < sections.Count; i++)
            {
                if (Evaluator.IsTextPlaceholderSection(sections[i]) && (i < sections.Count - 1 || sections[i].Condition != null))
                    return false;
            }

            return true;
        }

        /// <summary>
        /// A run of commas prints one, and a color or condition ends the run too, so "x,[Red]," prints two.
        /// Commas right after a digit of a number do not print, but their positions are added to <paramref name="endedCommas"/>.
        /// </summary>
        private static void EndCommaRun(List<string> tokens, bool hasDateParts, SortedSet<int> endedCommas)
        {
            var start = tokens.FindLastIndex(token => token != ",") + 1;
            if (start > 0 && Token.IsNumberPart(tokens[start - 1]) && !hasDateParts && !tokens.Contains(":"))
            {
                for (var i = start; i < tokens.Count; i++)
                    endedCommas.Add(i);

                return;
            }

            tokens.RemoveRange(start, tokens.Count - start);
            tokens.Add("\",\"");
        }

        /// <summary>
        /// Excel divides by 1000 for each comma that a color or condition ended, if only commas and digits follow it up to the last digit.
        /// This is what a comma after the last digit does, so "0,[Red],#" becomes "0,#,".
        /// </summary>
        private static void MoveEndedCommas(List<string> tokens, SortedSet<int> endedCommas)
        {
            var end = FindEndOfNumber(tokens);
            var last = tokens.FindLastIndex(end - 1, Token.IsNumberPart);
            var literal = tokens.FindLastIndex(last, token => token != "," && !Token.IsNumberPart(token));
            foreach (var position in endedCommas.Reverse())
            {
                if (position < last && position > literal)
                {
                    tokens.Insert(last + 1, ",");
                    tokens.RemoveAt(position);
                }
            }
        }

        /// <summary>
        /// The position of the colon or AM/PM that ends a number, or the number of tokens if there is none.
        /// </summary>
        private static int FindEndOfNumber(List<string> tokens)
        {
            var end = tokens.FindIndex(token => token == ":" || Token.IsAmPm(token));
            return end < 0 ? tokens.Count : end;
        }

        private static bool IsForText(Section section)
        {
            return section.GeneralTextDateDurationParts != null
                && !section.GeneralTextDateDurationParts.Exists(token => Token.IsPercent(token) || Token.IsDigit19(token) || Token.IsSubSecond(token) || Token.IsDatePart(token));
        }

        /// <summary>
        /// Excel's rule, found by testing Excel 16: only the first two sections can hide the minus sign, and show the number's magnitude.
        /// A section with a condition that only a negative number can meet hides it, but a first section does so only if another number section follows.
        /// A second section without a condition hides it, except after a first section with "=", or with an operand above 0, when they are the only two number sections.
        /// </summary>
        private static bool HidesSign(List<Section> sections, int index)
        {
            var section = sections[index];
            var firstCondition = sections[0].Condition;
            switch (index)
            {
                case 0:
                    return section.Condition != null && section.Condition.HidesSignWhenMet && Evaluator.NumberSectionCount(sections) > 1;
                case 1:
                    if (section.Condition != null)
                        return section.Condition.HidesSignWhenMet;
                    if (firstCondition == null || Evaluator.NumberSectionCount(sections) > 2)
                        return true;
                    return firstCondition.Operator != "=" && firstCondition.Value <= 0;
                default:
                    return false;
            }
        }

        private static bool IsBareGeneral(Section section)
        {
            return section.Type == SectionType.General && section.GeneralTextDateDurationParts.TrueForAll(Token.IsGeneral);
        }

        private static Section CreateGeneralSection(int index)
        {
            return new Section()
            {
                Type = SectionType.General,
                SectionIndex = index,
                GeneralTextDateDurationParts = new List<string>() { "General" }
            };
        }

        /// <summary>
        /// An empty section, as in the middle of "0;;0". It formats every value as an empty string, or a lone minus sign where one is due.
        /// </summary>
        private static Section CreateEmptySection(int index)
        {
            return new Section()
            {
                Type = SectionType.Text,
                SectionIndex = index,
                WrittenTokens = new List<string>(),
                GeneralTextDateDurationParts = new List<string>()
            };
        }

        private static Section ParseSection(Tokenizer reader, int index, out bool syntaxError, out bool endedWithSeparator)
        {
            endedWithSeparator = false;
            var invalidBrackets = false;
            var bracketKinds = BracketKinds.None;
            var numeralShape = 0;
            bool hasDateParts = false;
            bool hasDurationParts = false;
            bool hasGeneralPart = false;
            bool hasRepeatedGeneral = false;
            bool hasTextPart = false;
            Condition condition = null;
            Color color = null;
            var lcid = 0;
            var yearCodesBeforeLocale = 0;
            var hasLocale = false;
            var hasLocaleBeforeElapsed = false;
            var variant = LanguageVariant.None;
            var monthCasesIndex = LocaleCode.NoTag;
            var tagIndex = LocaleCode.NoTag;
            var calendarTagIndex = LocaleCode.NoTag;
            string token;
            string previous = null;
            List<string> tokens = new List<string>();
            var parts = new List<string>();
            var endedCommas = new SortedSet<int>();

            syntaxError = false;
            var calendarPrefix = ReadCalendarPrefix(reader);
            var calendarPosition = calendarPrefix == '\0' ? -1 : 0;
            if (calendarPosition == 0)
                parts.Add(CompiledSection.CalendarPrefix);

            var hasHijriPrefix = calendarPrefix == '2';
            var hasOnlyBrackets = true;
            var points = new List<char>();
            var hasBrokenZeros = false;
            var start = -1;
            while (true)
            {
                var previousStart = start;
                start = reader.Peek();
                if ((token = ReadToken(reader, out syntaxError)) == null)
                    break;

                hasBrokenZeros |= token == "0" && tokens.Count > 0 && tokens[tokens.Count - 1] == "0" && (previous != "0" || start != previousStart);
                if (token == ".")
                    points.Add((char)start);

                if (token != ";")
                    parts.Add(TrimElapsedTime(token));

                if (token.Length > 0 && token[0] == '[' && hasOnlyBrackets && !Token.IsDatePart(token))
                {
                    // Of the brackets, only a locale code adds a token below. Excel takes a B1 in one place only. A later one is read as a "b" and a digit, which no section can have
                    if (calendarPosition < 0 && (calendarPrefix = ReadCalendarPrefix(reader)) != '\0')
                    {
                        // After a locale code a B2 is a B1
                        var isLocale = token[1] == '$';
                        calendarPosition = tokens.Count + (isLocale ? 1 : 0);
                        parts.Add(CompiledSection.CalendarPrefix);
                        hasHijriPrefix = calendarPrefix == '2' && !hasLocale && !isLocale;
                    }
                }
                else
                {
                    hasOnlyBrackets = false;
                }

                if (token == ";")
                {
                    endedWithSeparator = true;
                    break;
                }

                // A run of colons prints one, but a color or condition in between ends the run
                var isRepeatedColon = token == ":" && previous == ":";
                var isAmPmBefore = previous != null && Token.IsAmPm(previous);
                var isAfterBracket = previous != null && previous[0] == '[';
                previous = token;
                if (isRepeatedColon)
                    continue;

                if (token == "," && isAfterBracket && tokens.Count > 0 && tokens[tokens.Count - 1] == ",")
                    EndCommaRun(tokens, hasDateParts || calendarPosition >= 0, endedCommas);

                token = TrimElapsedTime(token);

                // A run of AM/PM and A/P prints one AM/PM
                if (Token.IsAmPm(token) && isAmPmBefore)
                {
                    tokens[tokens.Count - 1] = "AM/PM";
                    continue;
                }

                if (Token.IsDatePart(token))
                {
                    hasDateParts |= true;
                    if (Token.IsDurationPart(token))
                    {
                        hasDurationParts = true;
                        hasLocaleBeforeElapsed = hasLocale;
                    }

                    if (!hasLocale && DateToken.IsYearCode(token))
                        yearCodesBeforeLocale++;

                    tokens.Add(token);
                }
                else if (Token.IsGeneral(token))
                {
                    // Excel accepts one General in a section
                    hasRepeatedGeneral |= hasGeneralPart;
                    hasGeneralPart |= true;
                    tokens.Add(token);
                }
                else if (token == "@")
                {
                    hasTextPart |= true;
                    tokens.Add(token);
                }
                else if (token.Length > 0 && token[0] == '[')
                {
                    // Does not add to tokens. Absolute/elapsed time tokens
                    // also start with '[', but handled as date part above
                    var expression = token.Substring(1, token.Length - 2);
                    var kind = BracketKinds.None;
                    if (TryParseCondition(expression, out var parseCondition))
                    {
                        kind = BracketKinds.Condition;
                        condition = parseCondition;
                    }
                    else if (TryParseColor(expression, out var parseColor))
                    {
                        kind = BracketKinds.Color;
                        color = parseColor;
                    }
                    else if (TryParseCurrencySymbol(expression, out var parseCurrencySymbol))
                    {
                        kind = HasValidLocale(expression) ? BracketKinds.Locale : BracketKinds.None;
                        tokens.Add("\"" + parseCurrencySymbol + "\"");
                        lcid = ParseLcid(expression, out tagIndex, out variant, out monthCasesIndex, out calendarTagIndex);
                        hasLocale = true;
                    }
                    else if (TryParseNumeralShape(expression, out var parseNumeralShape))
                    {
                        kind = BracketKinds.NumeralShape;
                        numeralShape = parseNumeralShape;
                    }
                    else if (IsLanguage(expression))
                        kind = BracketKinds.Language;

                    // Excel rejects other text in brackets, and a second pair of brackets of the same kind in a section
                    invalidBrackets |= kind == BracketKinds.None || (bracketKinds & kind) != 0;
                    bracketKinds |= kind;
                }
                else
                {
                    tokens.Add(token);
                }
            }

            if (invalidBrackets)
                syntaxError = true;

            if (syntaxError)
                return null;

            // Excel allows a condition only in the first two sections
            if (condition != null && index > 1)
            {
                syntaxError = true;
                return null;
            }

            var hasCalendarPrefix = calendarPosition >= 0;
            if (hasCalendarPrefix)
            {
                hasDateParts |= HasSubSecond(tokens);
                if (!hasDateParts && tokens.Exists(Token.IsPlaceholderOrDigit))
                {
                    syntaxError = true;
                    return null;
                }

                if (tokens.Count == 0)
                    tokens.Add("\"\"");
            }

            if (tokens.Count == 0)
            {
                // Empty section between separators ("0;;0"), as opposed to the end of the format
                if (bracketKinds == BracketKinds.None)
                    return endedWithSeparator ? CreateEmptySection(index) : null;

                // A section of only a color, condition or the like, as in "[Red];0", shows the value as General
                tokens.Add("General");
            }

            if (endedCommas.Count > 0)
                MoveEndedCommas(tokens, endedCommas);

            hasDateParts |= HasSubSecondAfterColon(tokens);

            // The section for text has no time to show, so an AM/PM there or next to @ is only text
            var hasAmPmText = hasDateParts && (index == 3 || hasTextPart) && !tokens.Exists(IsDatePartOtherThanAmPm);
            if (hasAmPmText)
                hasDateParts = false;

            if (hasRepeatedGeneral || (hasTextPart && (hasGeneralPart || hasDateParts)))
            {
                // Cannot mix text with date or general parts
                syntaxError = true;
                return null;
            }

            // An AM/PM after a number does not make a date, but follows the number. After B1 or B2 it always makes a date, which has no number
            var hasAmPmAfterNumber = hasDateParts && !hasCalendarPrefix && IsNumberWithAmPm(tokens);
            if (hasAmPmAfterNumber)
                hasDateParts = false;

            if (CountItems(tokens, hasDateParts, calendarPosition) > MaxItems)
            {
                syntaxError = true;
                return null;
            }

            // After a B1 without a date code a . or / is only text
            for (var i = 0; hasCalendarPrefix && !hasDateParts && i < tokens.Count; i++)
            {
                if (tokens[i] == "/")
                    tokens[i] = "\\/";
            }

            // So is a . after a colon or an AM/PM that follows a number
            if (!hasDateParts)
                EscapePoints(tokens, points, hasCalendarPrefix ? 0 : FindEndOfNumber(tokens));

            if (!hasDateParts && tokens.Exists(Token.IsBareLiteral) && !AllowsBareLiterals(tokens))
            {
                syntaxError = true;
                return null;
            }

            if (!hasDateParts && (!TryQuoteAfterNumber(tokens, out tokens) || (tokens.Contains("/") && !FractionSection.IsValid(tokens))))
            {
                syntaxError = true;
                return null;
            }

            if (hasAmPmText)
                tokens = ReplaceAmPm(tokens, token => token.Length == 3 ? token.Substring(0, 1) : "AM");

            var hasNumberPart = tokens.Exists(Token.IsNumberPart);
            var hasPercent = tokens.Exists(Token.IsPercent);
            if (!hasDateParts && CountDecimalPlaces(tokens) > MaxDecimalPlaces)
            {
                syntaxError = true;
                return null;
            }

            if (
                (hasTextPart && (hasNumberPart || hasPercent)) ||
                (hasGeneralPart && !hasDateParts && (hasNumberPart || tokens.Exists(Token.IsExponent))) ||
                (hasDateParts && (hasBrokenZeros || !DateSection.IsValid(tokens, hasCalendarPrefix))))
            {
                // Excel accepts General% and AM/PM%, but no other %, digit or exponent next to these parts. The zeros of a second are one character, with no brackets between them
                syntaxError = true;
                return null;
            }

            var section = new Section()
            {
                SectionIndex = index,
                WrittenTokens = parts,
                IsWrittenAsDate = hasDateParts,
                Color = color,
                Condition = condition,
                Lcid = lcid,
                TagIndex = tagIndex,
                Variant = variant,
                MonthCasesIndex = monthCasesIndex,
                CalendarTagIndex = calendarTagIndex,
                Calendar = LocaleCode.GetDateCalendar(lcid, hasHijriPrefix),
                NumeralShape = numeralShape,
                HasLongGeneral = numeralShape != 0 && !(numeralShape == 4 && hasLocale)
            };

            if (hasDateParts)
            {
                ParseMilliseconds(tokens, points, out var dateParts);
                section.Type = hasDurationParts ? SectionType.Duration : SectionType.Date;
                section.GeneralTextDateDurationParts = dateParts;
                var prefixState = LocaleCode.GetHijriPrefixState(lcid, tagIndex, section.Calendar, hasHijriPrefix);
                section.DateTokens = DateToken.Create(dateParts, lcid, yearCodesBeforeLocale, out var dateContainsAmPm, prefixState, tagIndex, hasLocaleBeforeElapsed);
                section.DateContainsAmPm = dateContainsAmPm;
                return section;
            }

            if (hasAmPmAfterNumber)
            {
                section.NumberWithAmPm = tokens;
                tokens = ReplaceAmPm(tokens, _ => "AM");
            }

            if (TryParseNumber(tokens, section))
                return section;

            // Unable to parse format string
            syntaxError = true;
            return null;
        }

        /// <summary>
        /// Parses the tokens of a number, General or text into a section.
        /// </summary>
        internal static bool TryParseNumber(List<string> tokens, Section section)
        {
            var hasPlaceholders = tokens.Exists(Token.IsPlaceholder);
            if (tokens.Contains("/") && FractionSection.TryParse(tokens, out var fraction))
            {
                section.Type = SectionType.Fraction;
                section.Fraction = fraction;
                return true;
            }

            tokens = QuoteLiteralCommas(tokens);
            if (tokens.Exists(Token.IsGeneral))
            {
                section.Type = SectionType.General;
                section.GeneralTextDateDurationParts = tokens;
                return true;
            }

            var hasNumberPart = tokens.Exists(Token.IsNumberPart);
            if (hasNumberPart && ExponentialSection.TryParse(tokens, out var exponential))
            {
                section.Type = SectionType.Exponential;
                section.Exponential = exponential;
                return true;
            }

            if (hasNumberPart && DecimalSection.TryParse(tokens, out var number))
            {
                section.Type = SectionType.Number;
                section.Number = number;
                return true;
            }

            if (hasPlaceholders || tokens.Exists(Token.IsExponent))
                return false;

            section.Type = SectionType.Text;
            section.GeneralTextDateDurationParts = tokens;
            return true;
        }

        /// <summary>
        /// The parts of a section as Excel counts them, found by testing Excel 16. A run of digits, with its decimal points and commas, is one item, and so is a run of literals.
        /// Any other token is an item of its own, such as a %, a date code or a slash. Colors and conditions do not count.
        /// In a date, and after a colon or AM/PM, each decimal point is an item, with the zeros after it, and a comma is a literal.
        /// A B1 is an item before the token at <paramref name="calendarPosition"/>, which is -1 without a B1.
        /// </summary>
        private static int CountItems(List<string> tokens, bool hasDateParts, int calendarPosition)
        {
            var count = 0;
            var isNumberAllowed = !hasDateParts && calendarPosition < 0;
            var isAfterNumber = false;
            var isAfterLiteral = false;
            for (var i = 0; i < tokens.Count; i++)
            {
                var token = tokens[i];
                if (i == calendarPosition)
                {
                    count++;
                    isAfterLiteral = false;
                }

                if (token == ":" || Token.IsAmPm(token))
                    isNumberAllowed = false;

                // The zeros of a fraction of a second belong to its decimal point
                if (!isNumberAllowed && token == "0")
                    continue;

                var isNumber = isNumberAllowed && (Token.IsNumberPart(token) || (token == "," && isAfterNumber));
                var isLiteral = !isNumber && !Token.IsPercent(token) && Token.IsLiteral(token);
                if (!(isNumber && isAfterNumber) && !(isLiteral && isAfterLiteral))
                    count++;

                isAfterNumber = isNumber;
                isAfterLiteral = isLiteral;
            }

            return count;
        }

        /// <summary>
        /// The digit placeholders after the first decimal point of a number, up to its exponent. Excel counts them also after text or a second point. It does not count them in a fraction.
        /// </summary>
        private static int CountDecimalPlaces(List<string> tokens)
        {
            if (tokens.Contains("/"))
                return 0;

            var count = 0;
            for (var i = tokens.IndexOf(".") + 1; i > 0 && i < tokens.Count && !Token.IsExponent(tokens[i]); i++)
            {
                if (Token.IsPlaceholder(tokens[i]))
                    count++;
            }

            return count;
        }

        /// <summary>
        /// Makes each decimal point from a position on a literal, with its character in <paramref name="points"/>. Excel takes some other characters for a point, and prints them as they are in a literal.
        /// </summary>
        private static void EscapePoints(List<string> tokens, List<char> points, int start)
        {
            var point = 0;
            for (var i = 0; i < tokens.Count; i++)
            {
                if (tokens[i] != ".")
                    continue;

                if (i >= start)
                    tokens[i] = "\\" + points[point];

                point++;
            }
        }

        /// <summary>
        /// Whether the section shows the fraction of a second after a colon, as in ":.0". Excel takes that as a date without any date code.
        /// </summary>
        private static bool HasSubSecondAfterColon(List<string> tokens)
        {
            var colon = tokens.IndexOf(":");
            return colon >= 0 && HasSubSecond(tokens, colon + 1);
        }

        private static bool HasSubSecond(List<string> tokens, int start = 0)
        {
            for (var i = start + 1; i < tokens.Count; i++)
            {
                if (tokens[i] == "0" && tokens[i - 1] == ".")
                    return true;
            }

            return false;
        }

        /// <summary>
        /// Reads the B1 that selects the usual calendar at the start of a section, or the B2 that selects the Hijri calendar, and returns its digit. Returns '\0' if there is none.
        /// It prints nothing, and the section then takes no digits of a number. Excel takes a run of the same one, as in B2B2.
        /// </summary>
        private static char ReadCalendarPrefix(Tokenizer reader)
        {
            var digit = '\0';
            while (Token.GetDateCode(reader.Peek()) == 'b' && reader.Peek(1) is '1' or '2' && (digit == '\0' || reader.Peek(1) == digit))
            {
                digit = (char)reader.Peek(1);
                reader.Advance(2);
            }

            return digit;
        }

        /// <summary>
        /// Whether the only date parts are AM/PM and a number comes before them, as in "0 AM/PM". After a colon, as in ":.0AM/PM", the digits are those of a second.
        /// </summary>
        private static bool IsNumberWithAmPm(List<string> tokens)
        {
            return !tokens.Exists(IsDatePartOtherThanAmPm)
                && tokens.FindIndex(Token.IsNumberPart) is var number and >= 0
                && number < tokens.FindIndex(token => token == ":" || Token.IsAmPm(token));
        }

        private static bool IsDatePartOtherThanAmPm(string token)
        {
            return Token.IsDatePart(token) && !Token.IsAmPm(token);
        }

        /// <summary>
        /// Replaces each AM/PM and A/P with a literal.
        /// </summary>
        internal static List<string> ReplaceAmPm(List<string> tokens, Func<string, string> getText)
        {
            return tokens.ConvertAll(token => Token.IsAmPm(token) ? "\"" + getText(token) + "\"" : token);
        }

        /// <summary>
        /// Letters often contain a code by accident. Excel rejects "0E+x", because it allows only one exponent, with a digit or a decimal point on both sides.
        /// </summary>
        private static bool AllowsBareLiterals(List<string> tokens)
        {
            var exponent = tokens.FindIndex(Token.IsExponent);
            if (exponent < 0)
                return true;

            return tokens.FindLastIndex(Token.IsExponent) == exponent
                && tokens.FindIndex(Token.IsNumberPart) < exponent
                && tokens.FindLastIndex(Token.IsNumberPart) > exponent;
        }

        /// <summary>
        /// Parses as many placeholders and literals needed to format a number with optional decimals. 
        /// Returns number of tokens parsed, or 0 if the tokens didn't form a number.
        /// </summary>
        internal static int ParseNumberTokens(List<string> tokens, int startPosition, out List<string> beforeDecimal, out bool decimalSeparator, out List<string> afterDecimal)
        {
            beforeDecimal = null;
            afterDecimal = null;
            decimalSeparator = false;

            List<string> remainder = new List<string>();
            var index = 0;
            for (index = 0; index < tokens.Count; ++index)
            {
                var token = tokens[index];
                if (token == "." && beforeDecimal == null)
                {
                    decimalSeparator = true;
                    beforeDecimal = tokens.GetRange(0, index); // TODO: why not remainder? has only valid tokens...

                    remainder = new List<string>();
                }
                else if (Token.IsNumberLiteral(token))
                {
                    remainder.Add(token);
                }
                else if (token.Length > 0 && token[0] == '[')
                {
                    // ignore
                }
                else
                {
                    break;
                }
            }

            if (remainder.Count > 0)
            {
                if (beforeDecimal != null)
                {
                    afterDecimal = remainder;
                }
                else
                {
                    beforeDecimal = remainder;
                }
            }

            return index;
        }

        /// <summary>
        /// Commas group the digits only when they are directly between two placeholders before the decimal point.
        /// Next to a literal, as in ?,"a"???, they do not.
        /// </summary>
        internal static bool HasThousandSeparator(List<string> beforeDecimal)
        {
            var afterDigit = false;
            for (var i = 0; i < beforeDecimal.Count; i++)
            {
                if (beforeDecimal[i] == ",")
                    continue;

                var isDigit = Token.IsPlaceholderOrDigit(beforeDecimal[i]);
                if (isDigit && afterDigit && beforeDecimal[i - 1] == ",")
                    return true;

                afterDigit = isDigit;
            }

            return false;
        }

        /// <summary>
        /// Quotes the commas that Excel prints: those that do not come right after a placeholder, a digit or the decimal point.
        /// A run of such commas prints one. The other commas stay, and group the digits, scale the number or do nothing.
        /// </summary>
        private static List<string> QuoteLiteralCommas(List<string> tokens)
        {
            var result = new List<string>(tokens.Count);
            for (var i = 0; i < tokens.Count; i++)
            {
                if (tokens[i] != ",")
                {
                    result.Add(tokens[i]);
                    continue;
                }

                var isPrinted = i == 0 || !Token.IsNumberPart(tokens[i - 1]);
                result.Add(isPrinted ? "\",\"" : ",");

                for (; i + 1 < tokens.Count && tokens[i + 1] == ","; i++)
                {
                    if (!isPrinted)
                        result.Add(",");
                }
            }

            return result;
        }

        /// <summary>
        /// After a colon or an AM/PM, Excel takes a / or , as text, and rejects a digit or an exponent. A run of commas prints one.
        /// A % still scales the number.
        /// </summary>
        private static bool TryQuoteAfterNumber(List<string> tokens, out List<string> result)
        {
            result = tokens;
            var end = FindEndOfNumber(tokens);
            if (end == tokens.Count)
                return true;

            result = tokens.GetRange(0, end);
            for (var i = end; i < tokens.Count; i++)
            {
                var token = tokens[i];
                if (Token.IsPlaceholderOrDigit(token) || Token.IsExponent(token))
                    return false;

                if (token == "," && tokens[i - 1] == ",")
                    continue;

                result.Add(token == ":" || token == "/" || token == "," ? "\"" + token + "\"" : token);
            }

            return true;
        }

        /// <summary>
        /// Excel puts the digits of a whole part without placeholders right before the decimal point, as if there were a # there.
        /// </summary>
        internal static List<string> AddImpliedPlaceholder(List<string> beforeDecimal)
        {
            return beforeDecimal.Exists(Token.IsPlaceholder) ? beforeDecimal : new List<string>(beforeDecimal) { "#" };
        }

        /// <summary>
        /// Each % anywhere in a decimal or fraction section multiplies the value by 100. An escaped or quoted % does not.
        /// </summary>
        internal static double GetPercentMultiplier(List<string> tokens)
        {
            return Math.Pow(100, GetPercentCount(tokens));
        }

        internal static int GetPercentCount(List<string> tokens)
        {
            return tokens.FindAll(Token.IsPercent).Count;
        }

        private static void ParseMilliseconds(List<string> tokens, List<char> points, out List<string> result)
        {
            // if tokens form .0 through .000.., combine to single subsecond token. Another point prints the character of the format
            var point = 0;
            result = new List<string>();
            for (var i = 0; i < tokens.Count; i++)
            {
                var token = tokens[i];
                if (token == ".")
                {
                    var zeros = 0;
                    while (i + 1 < tokens.Count && tokens[i + 1] == "0")
                    {
                        i++;
                        zeros++;
                    }

                    if (zeros > 0)
                        result.Add("." + new string('0', zeros));
                    else
                        result.Add(points[point] == '.' ? "." : "\\" + points[point]);

                    point++;
                }
                else
                {
                    result.Add(token);
                }
            }
        }

        private static readonly SearchValues<char> SymbolCharacters = SearchValues.Create("#?,!&%+-$€£0123456789{}():;/.@ ");

        private static readonly SearchValues<char> Digits = SearchValues.Create("0123456789");

        private static string ReadToken(Tokenizer reader, out bool syntaxError)
        {
            var dateCode = ReadDateCode(reader);
            if (dateCode != null)
            {
                syntaxError = false;
                return dateCode;
            }

            var symbol = ReadNonAsciiSymbol(reader);
            if (symbol != null)
            {
                syntaxError = false;
                return symbol;
            }

            var offset = reader.Position;
            if (
                ReadLiteral(reader) ||
                reader.ReadEnclosed('[', ']') ||

                // Symbols
                reader.ReadOneOf(SymbolCharacters) ||
                reader.ReadString("E+") ||
                reader.ReadString("E-") ||
                reader.ReadString("General", true) ||

                // Date
                reader.ReadString("am/pm", true) ||
                reader.ReadString("a/p", true) ||
                reader.ReadOneOrMore('e') ||
                ReadWeekday(reader) ||
                reader.ReadOneOf(Token.BareLiterals) ||
                ReadNonAsciiLiteral(reader))
            {
                syntaxError = false;
                var length = reader.Position - offset;
                return reader.Token(offset, length);
            }

            syntaxError = reader.Position < reader.Length;
            return null;
        }

        /// <summary>
        /// Reads a run of one date code letter in any case, as in "Yyyy", and returns null if there is none.
        /// </summary>
        private static string ReadDateCode(Tokenizer reader)
        {
            var code = Token.GetDateCode(reader.Peek());
            if (code == '\0')
                return null;

            var isAscii = true;
            var length = 0;
            while (Token.GetDateCode(reader.Peek(length)) == code && (code != 'g' || !reader.PeekString("general", length)))
            {
                isAscii &= reader.Peek(length) < 128;
                length++;
            }

            if (length == 0 || (code == 'b' && IsUnfinishedB(reader, length)))
                return null;

            var start = reader.Position;
            reader.Advance(length);
            return isAscii ? reader.Token(start, length) : new string(code, length);
        }

        /// <summary>
        /// Reads a character that Excel takes for a symbol of a number, and returns null if there is none. Excel prints it as that symbol, but a % and the E of an exponent as they are.
        /// </summary>
        private static string ReadNonAsciiSymbol(Tokenizer reader)
        {
            var c = reader.Peek();
            var symbol = c < 128 ? '\0' : NonAsciiCodes.GetSymbol((char)c);
            var next = reader.Peek(1);
            var length = symbol is '*' or 'E' ? 2 : 1;
            if (symbol == '\0' || (symbol == '*' && next < 0) || (symbol == 'E' && next is not ('+' or '-')))
                return null;

            var start = reader.Position;
            reader.Advance(length);
            switch (symbol)
            {
                case '%':
                case 'E':
                    return reader.Token(start, length);
                case '*':
                    return "*" + (char)next;
                default:
                    return symbol.ToString();
            }
        }

        /// <summary>
        /// Excel looks for the 1 or 2 of a B1 or B2 after a single B, and rejects the format if it ends there. It does not do so for a small b.
        /// </summary>
        private static bool IsUnfinishedB(Tokenizer reader, int length)
        {
            var last = reader.Peek(length - 1);
            return last != 'b' && reader.Peek(length) < 0 && (length == 1 || reader.Peek(length - 2) != last);
        }

        /// <summary>
        /// Excel reads three or more A in one case as the weekday. Other runs, such as "aa" and "aAa", are literals.
        /// Two weekdays in a row, as in "aaaAAA", are one.
        /// </summary>
        private static bool ReadWeekday(Tokenizer reader)
        {
            var start = reader.Position;
            int length;
            while ((length = GetWeekdayLength(reader)) >= 3)
                reader.Advance(length);

            return reader.Position > start;
        }

        /// <summary>
        /// The number of A in a row, less the one that starts an "am/pm" or "a/p".
        /// </summary>
        private static int GetWeekdayLength(Tokenizer reader)
        {
            var c = reader.Peek();
            if (c != 'a' && c != 'A')
                return 0;

            var length = 1;
            while (reader.Peek(length) == c)
                length++;

            return reader.PeekString("am/pm", length - 1) || reader.PeekString("a/p", length - 1) ? length - 1 : length;
        }

        private static bool ReadNonAsciiLiteral(Tokenizer reader)
        {
            var c = reader.Peek();
            if (c < 0 || !Token.IsNonAsciiLiteral((char)c))
                return false;

            reader.Advance();
            return true;
        }

        private static bool ReadLiteral(Tokenizer reader)
        {
            // Excel rejects an escape at the end of the format, with no character after it
            if ((reader.Peek() == '\\' || reader.Peek() == '*' || reader.Peek() == '_') && reader.Peek(1) >= 0)
            {
                reader.Advance(2);
                return true;
            }
            else if (reader.ReadEnclosed('"', '"'))
            {
                return true;
            }

            return false;
        }

        private static bool TryParseCondition(string token, out Condition result)
        {
            var tokenizer = new Tokenizer(token);

            if (tokenizer.ReadString("<=") ||
                tokenizer.ReadString("<>") ||
                tokenizer.ReadString("<") ||
                tokenizer.ReadString(">=") ||
                tokenizer.ReadString(">") ||
                tokenizer.ReadString("="))
            {
                var op = tokenizer.Substring(0, tokenizer.Position);

                if (TryReadConditionValue(tokenizer, out var value))
                {
                    result = new Condition()
                    {
                        Operator = op,
                        Value = value
                    };
                    return true;
                }
            }

            result = null;
            return false;
        }

        /// <summary>
        /// What the brackets of a section can hold, other than an elapsed time such as [h].
        /// </summary>
        [Flags]
        private enum BracketKinds
        {
            None = 0,
            Condition = 1,
            Color = 2,
            Locale = 4,
            NumeralShape = 8,
            Language = 16,
        }

        /// <summary>
        /// Removes the spaces that Excel allows in an elapsed time, as in [ h ], and replaces letters that Excel takes for a code, as in [ĥ].
        /// </summary>
        private static string TrimElapsedTime(string token)
        {
            if (token[0] != '[')
                return token;

            var letters = Array.ConvertAll(token.Substring(1, token.Length - 2).Trim(' ').ToCharArray(), c => c >= 128 && Token.GetDateCode(c) is var code and not '\0' ? code : c);
            var trimmed = "[" + new string(letters) + "]";
            return Token.IsDurationPart(trimmed) ? trimmed : token;
        }

        /// <summary>
        /// [DBNum1] to [DBNum4]. Excel ignores what follows the digit.
        /// </summary>
        private static bool TryParseNumeralShape(string token, out int shape)
        {
            const string Prefix = "dbnum";
            var tokenizer = new Tokenizer(token);
            var isShape = tokenizer.ReadString(Prefix, true) && tokenizer.ReadOneOf("1234");
            shape = isShape ? token[Prefix.Length] - '0' : 0;
            return isShape;
        }

        /// <summary>
        /// A language such as [ENG] or [TWN], which files from other locales have. An English (Australia) Excel 16 rejects them, but the library keeps showing these formats.
        /// </summary>
        private static bool IsLanguage(string token)
        {
            return token.Length == 3 && char.IsAsciiLetterUpper(token[0]) && char.IsAsciiLetterUpper(token[1]) && char.IsAsciiLetterUpper(token[2]);
        }

        /// <summary>
        /// Reads the number a condition compares with. Excel's rule, found by testing Excel 16: it skips spaces, reads one number and ignores what follows.
        /// Without a number there, as in [=x], it compares with 0. An exponent without digits, as in [=1e], is invalid.
        /// It keeps 15 digits and drops the rest. Written as 0.1 to 1 times a power of ten, the number must have a power from -308 to 308, also when it is 0.
        /// </summary>
        private static bool TryReadConditionValue(Tokenizer tokenizer, out double value)
        {
            value = 0;
            tokenizer.ReadOneOrMore(' ');

            var isNegative = ReadSign(tokenizer);
            var whole = ReadDigits(tokenizer);
            var decimals = tokenizer.ReadString(".") ? ReadDigits(tokenizer) : string.Empty;

            var exponent = 0;
            if (tokenizer.ReadString("e", true))
            {
                var isNegativeExponent = ReadSign(tokenizer);
                if (!int.TryParse(ReadDigits(tokenizer), NumberStyles.None, CultureInfo.InvariantCulture, out exponent))
                    return false;

                if (isNegativeExponent)
                    exponent = -exponent;
            }

            if (whole.Length + decimals.Length == 0)
                return true;

            whole = whole.TrimStart('0');
            var significant = decimals.TrimStart('0');
            long power = (long)exponent + (whole.Length > 0 ? whole.Length : significant.Length - decimals.Length);
            if (power < -308 || power > 308)
                return false;

            var digits = whole.Length > 0 ? whole + decimals : significant;
            if (digits.Length > SignificantDigits.Count)
                digits = digits.Substring(0, SignificantDigits.Count);

            value = double.Parse("0." + digits + "0E" + power.ToString(CultureInfo.InvariantCulture), NumberStyles.Float, CultureInfo.InvariantCulture);
            if (!double.IsNormal(value))
                value = 0;
            else if (isNegative)
                value = -value;

            return true;
        }

        private static bool ReadSign(Tokenizer tokenizer)
        {
            var isNegative = tokenizer.ReadString("-");
            if (!isNegative)
                tokenizer.ReadString("+");

            return isNegative;
        }

        private static string ReadDigits(Tokenizer tokenizer)
        {
            var start = tokenizer.Position;
            while (tokenizer.ReadOneOf(Digits))
            {
            }

            return tokenizer.Substring(start, tokenizer.Position - start);
        }

        private static bool TryParseColor(string token, out Color color)
        {
            // As Excel does, ignore any text after the color
            var tokenizer = new Tokenizer(token);
            if (
                tokenizer.ReadString("black", true) ||
                tokenizer.ReadString("blue", true) ||
                tokenizer.ReadString("cyan", true) ||
                tokenizer.ReadString("green", true) ||
                tokenizer.ReadString("magenta", true) ||
                tokenizer.ReadString("red", true) ||
                tokenizer.ReadString("white", true) ||
                tokenizer.ReadString("yellow", true) ||
                ReadNumberedColor(tokenizer))
            {
                color = new Color()
                {
                    Value = tokenizer.Substring(0, tokenizer.Position)
                };
                return true;
            }

            color = null;
            return false;
        }

        /// <summary>
        /// Reads [Color1] to [Color56], the spelling in the file format. An English (Australia) Excel 16 takes only "Colour". Excel allows spaces and zeros before the number.
        /// </summary>
        private static bool ReadNumberedColor(Tokenizer tokenizer)
        {
            if (!tokenizer.ReadString("color", true) && !tokenizer.ReadString("colour", true))
                return false;

            tokenizer.ReadOneOrMore(' ');
            return int.TryParse(ReadDigits(tokenizer), NumberStyles.None, CultureInfo.InvariantCulture, out var number)
                && number >= 1 && number <= 56;
        }

        /// <summary>
        /// The locale of [$symbol-locale] is the text after the first dash. Excel's rule, found by testing Excel 16: it rejects a locale that starts with a dash, as in [$--409], and one with a character that is not ASCII.
        /// It also rejects a locale where nothing follows the first comma, as in [$-ru,], and a private part that does not go with the language, see <see cref="IsValidPrivatePart"/>.
        /// </summary>
        private static bool HasValidLocale(string token)
        {
            const char LastAsciiCharacter = '\u007f';
            var start = token.IndexOf('-') + 1;
            if (start == 0)
                return true;

            if (start < token.Length && token[start] == '-')
                return false;

            for (var i = start; i < token.Length; i++)
            {
                if (token[i] > LastAsciiCharacter)
                    return false;
            }

            var language = token.Substring(start);
            var comma = language.IndexOf(',');
            if (comma >= 0)
            {
                if (comma == language.Length - 1)
                    return false;

                language = language.Substring(0, comma);
            }

            var privatePart = GetPrivatePart(language, out language);
            return privatePart == null || IsValidPrivatePart(privatePart, language);
        }

        /// <summary>
        /// The locale of [$symbol-locale] can be a language tag such as ja-JP, where a part of only "x" starts the private part, as in x-sysdate. Returns the text after the last such "x-", or null if there is none.
        /// </summary>
        /// <param name="language">The locale up to its first comma.</param>
        /// <param name="rest">The language without the private part.</param>
        private static string GetPrivatePart(string language, out string rest)
        {
            var start = ("-" + language).LastIndexOf("-x-", StringComparison.OrdinalIgnoreCase);
            rest = start < 0 ? language : language.Substring(0, Math.Max(0, start - 1));
            return start < 0 ? null : language.Substring(start + 2);
        }

        /// <summary>
        /// Excel's rule, found by testing Excel 16: a private part has up to 8 characters, whatever they are. It takes the parts of the system date and time and of the euro only without a language tag that it knows,
        /// and the parts that change the names of months or the first year of an era only with one. A locale id such as 411 is no language tag.
        /// </summary>
        private static bool IsValidPrivatePart(string privatePart, string language)
        {
            const int MaxPrivateLength = 8;
            if (privatePart.Length > MaxPrivateLength)
                return false;

            switch (privatePart.ToLowerInvariant())
            {
                case SystemDatePart:
                case SystemTimePart:
                case "euro1":
                case "euro2":
                    return LocaleCode.FindTag(language) == LocaleCode.NoTag;
                default:
                    return GetVariant(privatePart) == LanguageVariant.None || LocaleCode.FindTag(language) != LocaleCode.NoTag;
            }
        }

        /// <summary>
        /// What a private part changes in the names that a language tag shows. Excel takes the part in any case.
        /// </summary>
        private static LanguageVariant GetVariant(string privatePart)
        {
            return privatePart?.ToLowerInvariant() switch
            {
                "gannen" => LanguageVariant.FirstYearName,
                "genlower" => LanguageVariant.GenitiveLower,
                "genupper" => LanguageVariant.GenitiveUpper,
                "nomlower" => LanguageVariant.NominativeLower,
                _ => LanguageVariant.None,
            };
        }

        /// <summary>
        /// The id of the system date or time for the private part x-sysdate or x-systime, or else 0. Excel takes the part in any case.
        /// </summary>
        private static int GetSystemLcid(string privatePart)
        {
            return string.Equals(privatePart, SystemDatePart, StringComparison.OrdinalIgnoreCase) ? SystemDateLcid
                : string.Equals(privatePart, SystemTimePart, StringComparison.OrdinalIgnoreCase) ? SystemTimeLcid
                : 0;
        }

        /// <summary>
        /// Reads the locale of [$symbol-locale], the text after the first dash. It is a language tag such as ja-JP, or else a hexadecimal locale id.
        /// A tag comes first, as in Excel: de is German and not the id DE. A code without a locale has the id 0.
        /// With a comma, the text before it is a tag, and Excel reads the text after it as the number above the 16 bits of the language, which selects the calendar: [$-de,7] is [$-70407].
        /// A text before the comma that is no tag Excel knows selects no language, also if it is a locale id.
        /// </summary>
        private static int ParseLcid(string token, out int tagIndex, out LanguageVariant variant, out int monthCasesIndex, out int calendarTagIndex)
        {
            tagIndex = LocaleCode.NoTag;
            variant = LanguageVariant.None;
            monthCasesIndex = LocaleCode.NoTag;
            calendarTagIndex = LocaleCode.NoTag;
            var dash = token.IndexOf('-');
            if (dash < 0)
                return 0;

            const int LanguageBits = 16;
            var locale = token.Substring(dash + 1);
            var comma = locale.IndexOf(',');
            var language = comma < 0 ? locale : locale.Substring(0, comma);
            var privatePart = GetPrivatePart(language, out language);
            variant = GetVariant(privatePart);
            var systemLcid = GetSystemLcid(privatePart);
            if (systemLcid != 0)
                return systemLcid;

            tagIndex = LocaleCode.FindTag(language);
            if (variant != LanguageVariant.None)
                monthCasesIndex = LocaleCode.FindMonthCases(language);

            if (tagIndex != LocaleCode.NoTag)
                calendarTagIndex = LocaleCode.FindCalendarTag(language);

            if (comma < 0)
            {
                if (tagIndex != LocaleCode.NoTag)
                    return LocaleCode.GetLcid(tagIndex);

                // A text with a private part is a tag and no locale id, so [$-x-409-409] selects no calendar
                return privatePart != null ? 0 : ParseLocaleId(locale);
            }

            var languageId = tagIndex == LocaleCode.NoTag ? 0 : LocaleCode.GetLcid(tagIndex);
            return languageId | unchecked(ParseLocaleId(locale.Substring(comma + 1)) << LanguageBits);
        }

        /// <summary>
        /// Reads a locale as a hexadecimal number the way Excel 16 does: it takes any text. A letter after F is a digit too, so G is 16 and X is 33,
        /// and any other character is its distance from the digit 0, so a space is -16. The number has 32 bits and the rest is lost.
        /// This is why [$-407 ] selects no language, and [$- 407] selects German.
        /// </summary>
        private static int ParseLocaleId(string locale)
        {
            const int Radix = 16;
            const int FirstLetterValue = 10;
            var id = 0;
            foreach (var c in locale)
            {
                var lower = c | 0x20;
                var digit = lower >= 'a' && lower <= 'z' ? lower - 'a' + FirstLetterValue : c - '0';
                id = unchecked(id * Radix + digit);
            }

            return id;
        }

        private static bool TryParseCurrencySymbol(string token, out string currencySymbol)
        {
            if (string.IsNullOrEmpty(token)
                || token[0] != '$')
            {
                currencySymbol = null;
                return false;
            }


            if (token.Contains("-"))
                currencySymbol = token.Substring(1, token.IndexOf('-') - 1);
            else
                currencySymbol = token.Substring(1);

            return true;
        }
    }
}
