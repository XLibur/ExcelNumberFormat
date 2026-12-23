using System;
using System.Buffers;
using System.Collections.Generic;
using System.Globalization;

namespace ExcelNumberFormat
{
    internal static class Parser
    {
        public static List<Section> ParseSections(string formatString, out bool syntaxError)
        {
            var tokenizer = new Tokenizer(formatString);
            var sections = new List<Section>();
            syntaxError = false;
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

            if (!AreSectionsValid(sections))
                syntaxError = true;

            // Excel shows a number that misses the condition of a lone section as General, as if "[<0]0.00" were "[<0]0.00;General".
            // A General section with a literal, even an empty one such as "", counts too. Only a bare "[<0]General" does not.
            if (sections.Count == 1 && sections[0].Condition != null && !IsBareGeneral(sections[0]) && !Evaluator.IsTextPlaceholderSection(sections[0]))
                sections.Add(CreateGeneralSection(1));

            for (var i = 0; i < sections.Count; i++)
                sections[i].HidesSign = HidesSign(sections, i);

            return sections;
        }

        /// <summary>
        /// Excel's rules, found by testing Excel 16: a format has up to four sections, and one with @ is the last. The fourth is for text and has no part of a number or date.
        /// Only the first two sections can have a condition, and one with @ cannot.
        /// </summary>
        private static bool AreSectionsValid(List<Section> sections)
        {
            if (sections.Count > 4 || (sections.Count == 4 && !IsForText(sections[3])))
                return false;

            for (var i = 0; i < sections.Count; i++)
            {
                var isPlaceholder = Evaluator.IsTextPlaceholderSection(sections[i]);
                if ((isPlaceholder && i < sections.Count - 1) || (sections[i].Condition != null && (isPlaceholder || i > 1)))
                    return false;
            }

            return true;
        }

        private static bool IsForText(Section section)
        {
            // Excel takes AM/PM as text here
            return section.GeneralTextDateDurationParts != null
                && !section.GeneralTextDateDurationParts.Exists(token => token == "%" || Token.IsDigit19(token) || Token.IsSubSecond(token) || (Token.IsDatePart(token) && !Token.IsAmPm(token)));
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
                    return section.Condition != null && section.Condition.OnlyNegativesMeet && Evaluator.NumberSectionCount(sections) > 1;
                case 1:
                    if (section.Condition != null)
                        return section.Condition.OnlyNegativesMeet;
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
                GeneralTextDateDurationParts = new List<string>()
            };
        }

        private static Section ParseSection(Tokenizer reader, int index, out bool syntaxError, out bool endedWithSeparator)
        {
            endedWithSeparator = false;
            var invalidBrackets = false;
            var bracketKinds = BracketKinds.None;
            bool hasDateParts = false;
            bool hasDurationParts = false;
            bool hasGeneralPart = false;
            bool hasTextPart = false;
            Condition condition = null;
            Color color = null;
            var lcid = 0;
            string token;
            string previous = null;
            List<string> tokens = new List<string>();

            syntaxError = false;
            while ((token = ReadToken(reader, out syntaxError)) != null)
            {
                if (token == ";")
                {
                    endedWithSeparator = true;
                    break;
                }

                // Excel prints a run of colons as one
                var isRepeatedColon = token == ":" && previous == ":";
                previous = token;
                if (isRepeatedColon)
                    continue;

                token = TrimElapsedTime(token);

                if (Token.IsDatePart(token))
                {
                    hasDateParts |= true;
                    hasDurationParts |= Token.IsDurationPart(token);
                    tokens.Add(token);
                }
                else if (Token.IsGeneral(token))
                {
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
                        kind = BracketKinds.Locale;
                        tokens.Add("\"" + parseCurrencySymbol + "\"");
                        if (TryParseLcid(expression, out var parseLcid))
                            lcid = parseLcid;
                    }
                    else if (IsNumeralShape(expression))
                        kind = BracketKinds.NumeralShape;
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

            if (tokens.Count == 0)
            {
                // Empty section between separators ("0;;0"), as opposed to the end of the format
                return endedWithSeparator ? CreateEmptySection(index) : null;
            }

            if (
                (hasDateParts && (hasGeneralPart || hasTextPart)) ||
                (hasGeneralPart && (hasDateParts || hasTextPart)) ||
                (hasTextPart && (hasGeneralPart || hasDateParts)))
            {
                // Cannot mix date, general and/or text parts
                syntaxError = true;
                return null;
            }

            // An AM/PM after a number does not make a date, but follows the number
            var hasAmPmAfterNumber = hasDateParts && IsNumberWithAmPm(tokens);
            if (hasAmPmAfterNumber)
                hasDateParts = false;

            if (tokens.Exists(Token.IsBareLiteral) && !AllowsBareLiterals(tokens, hasDateParts))
            {
                syntaxError = true;
                return null;
            }

            if (!hasDateParts && (!TryQuoteAfterNumber(tokens, out tokens) || (tokens.Contains("/") && !FractionSection.IsValid(tokens))))
            {
                syntaxError = true;
                return null;
            }

            var hasNumberPart = tokens.Exists(Token.IsNumberPart);
            var hasPercent = tokens.Contains("%");
            if (
                (hasTextPart && (hasNumberPart || hasPercent)) ||
                (hasGeneralPart && hasNumberPart) ||
                (hasDateParts && HasNumberInDate(tokens)))
            {
                // Excel accepts General% and AM/PM%, but no other % or digit next to these parts
                syntaxError = true;
                return null;
            }

            var section = new Section()
            {
                SectionIndex = index,
                Color = color,
                Condition = condition,
                Lcid = lcid
            };

            if (hasDateParts)
            {
                ParseMilliseconds(tokens, out var dateParts);
                if (hasDurationParts)
                {
                    section.Type = SectionType.Duration;
                    section.GeneralTextDateDurationParts = QuoteLiteralCommas(dateParts, false);
                }
                else
                {
                    section.Type = SectionType.Date;
                    section.GeneralTextDateDurationParts = dateParts;
                    section.DateTokens = DateToken.Create(dateParts, out var dateContainsAmPm);
                    section.DateContainsAmPm = dateContainsAmPm;
                }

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
            if (hasPlaceholders && FractionSection.TryParse(tokens, out var fraction))
            {
                section.Type = SectionType.Fraction;
                section.Fraction = fraction;
                return true;
            }

            tokens = QuoteLiteralCommas(tokens, true);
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
        /// Whether the only date parts are AM/PM and a number comes before them, as in "0 AM/PM".
        /// </summary>
        private static bool IsNumberWithAmPm(List<string> tokens)
        {
            return !tokens.Exists(token => Token.IsDatePart(token) && !Token.IsAmPm(token))
                && tokens.FindIndex(Token.IsNumberPart) is var number and >= 0
                && number < tokens.FindIndex(Token.IsAmPm);
        }

        /// <summary>
        /// Replaces each AM/PM and A/P with a literal.
        /// </summary>
        internal static List<string> ReplaceAmPm(List<string> tokens, Func<string, string> getText)
        {
            return tokens.ConvertAll(token => Token.IsAmPm(token) ? "\"" + getText(token) + "\"" : token);
        }

        /// <summary>
        /// Letters often contain a code by accident. Excel rejects "0 pcs", because the s is a date code next to a number, and "0E+x", because one exponent with a digit on both sides is allowed.
        /// </summary>
        private static bool AllowsBareLiterals(List<string> tokens, bool hasDateParts)
        {
            if (hasDateParts)
                return !tokens.Exists(Token.IsPlaceholderOrDigit);

            var exponent = tokens.FindIndex(Token.IsExponent);
            if (exponent < 0)
                return true;

            return tokens.FindLastIndex(Token.IsExponent) == exponent
                && tokens.FindIndex(Token.IsNumberPart) < exponent
                && tokens.FindLastIndex(Token.IsPlaceholderOrDigit) > exponent;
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
        /// A duration is not a number, and prints all its commas.
        /// </summary>
        private static List<string> QuoteLiteralCommas(List<string> tokens, bool isNumber)
        {
            var result = new List<string>(tokens.Count);
            for (var i = 0; i < tokens.Count; i++)
            {
                if (tokens[i] != ",")
                {
                    result.Add(tokens[i]);
                    continue;
                }

                var isPrinted = !isNumber || i == 0 || !Token.IsNumberPart(tokens[i - 1]);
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
        /// Whether a date section has a %, a digit or a placeholder that is not part of a fraction of a second such as ".00". Excel rejects these.
        /// A section with only AM/PM is not a date to Excel in this respect, and may have them.
        /// </summary>
        private static bool HasNumberInDate(List<string> tokens)
        {
            if (!tokens.Exists(token => Token.IsDatePart(token) && !Token.IsAmPm(token)))
                return false;

            var inSubSecond = false;
            var afterDatePart = false;
            foreach (var token in tokens)
            {
                if (token == "." && afterDatePart)
                    inSubSecond = true;
                else if (token != "0" || !inSubSecond)
                {
                    if (token == "%" || Token.IsPlaceholderOrDigit(token))
                        return true;

                    inSubSecond = false;
                    afterDatePart |= Token.IsDatePart(token);
                }
            }

            return false;
        }

        /// <summary>
        /// After a colon or an AM/PM, Excel takes a . or / as text, and rejects a digit or an exponent.
        /// A % still scales the number.
        /// </summary>
        private static bool TryQuoteAfterNumber(List<string> tokens, out List<string> result)
        {
            result = tokens;
            var end = tokens.FindIndex(token => token == ":" || Token.IsAmPm(token));
            if (end < 0)
                return true;

            result = tokens.GetRange(0, end);
            for (var i = end; i < tokens.Count; i++)
            {
                var token = tokens[i];
                if (Token.IsPlaceholderOrDigit(token) || Token.IsExponent(token))
                    return false;

                result.Add(token == ":" || token == "." || token == "/" ? "\"" + token + "\"" : token);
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
            return tokens.FindAll(token => token == "%").Count;
        }

        private static void ParseMilliseconds(List<string> tokens, out List<string> result)
        {
            // if tokens form .0 through .000.., combine to single subsecond token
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
                        result.Add(".");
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
            var offset = reader.Position;
            if (
                ReadLiteral(reader) ||
                reader.ReadEnclosed('[', ']') ||

                // Symbols
                reader.ReadOneOf(SymbolCharacters) ||
                reader.ReadString("e+", true) ||
                reader.ReadString("e-", true) ||
                reader.ReadString("General", true) ||

                // Date
                reader.ReadString("am/pm", true) ||
                reader.ReadString("a/p", true) ||
                reader.ReadOneOrMore('y') ||
                reader.ReadOneOrMore('Y') ||
                reader.ReadOneOrMore('m') ||
                reader.ReadOneOrMore('M') ||
                reader.ReadOneOrMore('d') ||
                reader.ReadOneOrMore('D') ||
                reader.ReadOneOrMore('h') ||
                reader.ReadOneOrMore('H') ||
                reader.ReadOneOrMore('s') ||
                reader.ReadOneOrMore('S') ||
                reader.ReadOneOrMore('g') ||
                reader.ReadOneOrMore('G') ||
                reader.ReadOneOrMore('e') ||
                (!IsWeekday(reader) && reader.ReadOneOf(Token.BareLiterals)))
            {
                syntaxError = false;
                var length = reader.Position - offset;
                return reader.Token(offset, length);
            }

            syntaxError = reader.Position < reader.Length;
            return null;
        }

        /// <summary>
        /// Excel reads three or more A in one case as the weekday, which the library does not support. Other runs, such as "aa" and "aAa", are literals.
        /// </summary>
        private static bool IsWeekday(Tokenizer reader)
        {
            var c = reader.Peek();
            return (c == 'a' || c == 'A') && reader.Peek(1) == c && reader.Peek(2) == c;
        }

        private static bool ReadLiteral(Tokenizer reader)
        {
            if (reader.Peek() == '\\' || reader.Peek() == '*' || reader.Peek() == '_')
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
                var conditionPosition = tokenizer.Position;
                var op = tokenizer.Substring(0, conditionPosition);

                if (ReadConditionValue(tokenizer))
                {
                    var valueString = tokenizer.Substring(conditionPosition, tokenizer.Position - conditionPosition);

                    if (double.TryParse(valueString, NumberStyles.Float, CultureInfo.InvariantCulture, out var value))
                    {
                        result = new Condition()
                        {
                            Operator = op,
                            Value = value
                        };
                        return true;
                    }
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
        /// Removes the spaces that Excel allows in an elapsed time, as in [ h ].
        /// </summary>
        private static string TrimElapsedTime(string token)
        {
            if (token[0] != '[')
                return token;

            var trimmed = "[" + token.Substring(1, token.Length - 2).Trim(' ') + "]";
            return Token.IsDurationPart(trimmed) ? trimmed : token;
        }

        /// <summary>
        /// [DBNum1] to [DBNum4]. Excel ignores what follows the digit.
        /// </summary>
        private static bool IsNumeralShape(string token)
        {
            var tokenizer = new Tokenizer(token);
            return tokenizer.ReadString("dbnum", true) && tokenizer.ReadOneOf("1234");
        }

        /// <summary>
        /// A language such as [ENG] or [TWN], which files from other locales have. An English (Australia) Excel 16 rejects them, but the library keeps showing these formats.
        /// </summary>
        private static bool IsLanguage(string token)
        {
            return token.Length == 3 && char.IsAsciiLetterUpper(token[0]) && char.IsAsciiLetterUpper(token[1]) && char.IsAsciiLetterUpper(token[2]);
        }

        private static bool ReadConditionValue(Tokenizer tokenizer)
        {
            // NFPartCondNum = [ASCII-HYPHEN-MINUS] NFPartIntNum [INTL-CHAR-DECIMAL-SEP NFPartIntNum] [NFPartExponential NFPartIntNum]
            tokenizer.ReadString("-");
            while (tokenizer.ReadOneOf(Digits))
            {
            }

            if (tokenizer.ReadString("."))
            {
                while (tokenizer.ReadOneOf(Digits))
                {
                }
            }

            if (tokenizer.ReadString("e+", true) || tokenizer.ReadString("e-", true))
            {
                if (tokenizer.ReadOneOf(Digits))
                {
                    while (tokenizer.ReadOneOf(Digits))
                    {
                    }
                }
                else
                {
                    return false;
                }
            }

            return true;
        }

        private static bool TryParseColor(string token, out Color color)
        {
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
                ReadColorNumber(tokenizer))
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
        /// Color1 to Color56. This is the spelling in the file format. An English (Australia) Excel 16 takes only "Colour".
        /// </summary>
        private static bool ReadColorNumber(Tokenizer tokenizer)
        {
            if (!tokenizer.ReadString("color", true) && !tokenizer.ReadString("colour", true))
                return false;

            while (tokenizer.ReadString(" "))
            {
            }

            var start = tokenizer.Position;
            while (tokenizer.ReadOneOf(Digits))
            {
            }

            return int.TryParse(tokenizer.Substring(start, tokenizer.Position - start), NumberStyles.None, CultureInfo.InvariantCulture, out var number)
                && number >= 1 && number <= 56;
        }

        private static bool TryParseLcid(string token, out int lcid)
        {
            // [$symbol-HEX]: hexadecimal locale id after the first dash
            var dash = token.IndexOf('-');
            if (dash >= 0 && int.TryParse(token.Substring(dash + 1), System.Globalization.NumberStyles.HexNumber, System.Globalization.CultureInfo.InvariantCulture, out lcid))
                return true;

            lcid = 0;
            return false;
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
