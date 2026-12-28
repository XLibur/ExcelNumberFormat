using System.Buffers;

namespace ExcelNumberFormat
{
    /// <summary>
    /// The characters outside ASCII that Excel does not print as they are when they are not quoted or escaped.
    /// Excel compares each character with its codes by the sort order of Windows, so é is the code letter E, and ٠ is the placeholder 0.
    /// .NET cannot repeat that comparison on every platform, so this is the whole list, found by setting the format 0 with each
    /// character from U+0080 to U+FFFF after it in Excel 16. The library rejects those that are not in <see cref="DateCodes"/> or <see cref="Symbols"/>. Excel accepts a few more: seven Thai letters are date codes with Thai digits, and U+204D starts a quoted text.
    /// </summary>
    internal static class NonAsciiCodes
    {
        private static readonly SearchValues<char> Characters = SearchValues.Create(
            "\u00C8\u00C9\u00CA\u00CB\u00D0\u00D1\u00DD\u00E8\u00E9\u00EA\u00EB\u00F0\u00F1\u00FD\u00FF\u010E\u010F\u0110\u0111\u0112" +
            "\u0113\u0114\u0115\u0116\u0117\u0118\u0119\u011A\u011B\u011C\u011D\u011E\u011F\u0120\u0121\u0122\u0123\u0124\u0125\u0126" +
            "\u0127\u0143\u0144\u0145\u0146\u0147\u0148\u0149\u015A\u015B\u015C\u015D\u015E\u015F\u0160\u0161\u0176\u0177\u0178\u0180" +
            "\u0181\u0182\u0183\u0184\u0185\u018A\u018B\u018C\u018D\u018E\u018F\u0193\u0194\u019C\u019D\u019E\u01A7\u01A8\u01A9\u01AA" +
            "\u01B3\u01B4\u01DD\u01E4\u01E5\u01E6\u01E7\u01F4\u01F5\u01F8\u01F9\u0204\u0205\u0206\u0207\u0218\u0219\u021E\u021F\u0220" +
            "\u0228\u0229\u0232\u0233\u023F\u0243\u0246\u0247\u024E\u024F\u0253\u0257\u0258\u0259\u025A\u0260\u0261\u0263\u0264\u0265" +
            "\u0266\u026F\u0270\u0271\u0272\u0273\u0282\u0283\u0285\u0286\u028E\u02A4\u02B0\u02B1\u02B8\u02C9\u02E0\u02E2\u0364\u0369" +
            "\u036A\u036B\u037E\u061E\u0660\u06F0\u07C0\u0966\u09E6\u0A66\u0AE6\u0B66\u0B75\u0BE6\u0C66\u0C78\u0CE6\u0D66\u0E04\u0E0A" +
            "\u0E14\u0E17\u0E19\u0E1B\u0E27\u0ED0\u0F20\u1040\u1090\u17E0\u1810\u1946\u19D0\u1A80\u1A90\u1B50\u1BB0\u1C40\u1C50\u1D1F" +
            "\u1D2E\u1D2F\u1D30\u1D31\u1D32\u1D33\u1D34\u1D39\u1D3A\u1D3B\u1D47\u1D48\u1D49\u1D4A\u1D4D\u1D50\u1D5A\u1D6C\u1D6D\u1D6F" +
            "\u1D70\u1D74\u1D77\u1D80\u1D81\u1D83\u1D86\u1D87\u1D8A\u1D8B\u1D91\u1D92\u1D95\u1D98\u1D9E\u1DA2\u1DA3\u1DAC\u1DAD\u1DAE" +
            "\u1DAF\u1DB3\u1DB4\u1DD8\u1DD9\u1DDA\u1DE0\u1DE4\u1E02\u1E03\u1E04\u1E05\u1E06\u1E07\u1E0A\u1E0B\u1E0C\u1E0D\u1E0E\u1E0F" +
            "\u1E10\u1E11\u1E12\u1E13\u1E14\u1E15\u1E16\u1E17\u1E18\u1E19\u1E1A\u1E1B\u1E1C\u1E1D\u1E20\u1E21\u1E22\u1E23\u1E24\u1E25" +
            "\u1E26\u1E27\u1E28\u1E29\u1E2A\u1E2B\u1E3E\u1E3F\u1E40\u1E41\u1E42\u1E43\u1E44\u1E45\u1E46\u1E47\u1E48\u1E49\u1E4A\u1E4B" +
            "\u1E60\u1E61\u1E62\u1E63\u1E64\u1E65\u1E66\u1E67\u1E68\u1E69\u1E8E\u1E8F\u1E96\u1E99\u1EB8\u1EB9\u1EBA\u1EBB\u1EBC\u1EBD" +
            "\u1EBE\u1EBF\u1EC0\u1EC1\u1EC2\u1EC3\u1EC4\u1EC5\u1EC6\u1EC7\u1EF2\u1EF3\u1EF4\u1EF5\u1EF6\u1EF7\u1EF8\u1EF9\u1EFE\u1EFF" +
            "\u2024\u2045\u2047\u2048\u204D\u204F\u2051\u2052\u2057\u210A\u210B\u210C\u210D\u210E\u210F\u2115\u212C\u212E\u212F\u2130" +
            "\u2133\u2140\u2141\u2144\u2145\u2146\u2147\u2189\u249D\u249F\u24A0\u24A2\u24A3\u24A8\u24A9\u24AE\u24B4\u24B7\u24B9\u24BA" +
            "\u24BC\u24BD\u24C2\u24C3\u24C8\u24CE\u24D1\u24D3\u24D4\u24D6\u24D7\u24DC\u24DD\u24E2\u24E8\u24FF\u2C67\u2C68\u2C6E\u2C78" +
            "\u2C7E\u2CF9\u2CFA\u2CFB\u2E18\u2E20\u2E2E\u3007\u3358\uA60F\uA620\uA673\uA6EF\uA773\uA779\uA77A\uA77E\uA77F\uA7A0\uA7A1" +
            "\uA7A4\uA7A5\uA7FD\uA8D0\uA900\uA9D0\uAA50\uABF0");

        /// <summary>
        /// The characters that Excel 16 takes for a date code, such as ý for a year and ḿ for a month. A run of them, also mixed with the code letter, is one code.
        /// </summary>
        private static readonly (char Code, SearchValues<char> Letters)[] DateCodes =
        {
            ('y', SearchValues.Create(
                "\u00DD\u00FD\u00FF\u0176\u0177\u0178\u01B3\u01B4\u0232\u0233\u024E\u024F\u028E\u02B8\u1E8E\u1E8F\u1E99\u1EF2\u1EF3\u1EF4" +
                "\u1EF5\u1EF6\u1EF7\u1EF8\u1EF9\u1EFE\u1EFF\u2144\u24B4\u24CE\u24E8")),
            ('m', SearchValues.Create(
                "\u019C\u026F\u0270\u0271\u036B\u1D1F\u1D39\u1D50\u1D5A\u1D6F\u1D86\u1DAC\u1DAD\u1E3E\u1E3F\u1E40\u1E41\u1E42\u1E43\u2133" +
                "\u24A8\u24C2\u24DC\u2C6E\uA773\uA7FD")),
            ('d', SearchValues.Create(
                "\u00D0\u00F0\u010E\u010F\u0110\u0111\u018A\u018B\u018C\u018D\u0257\u02A4\u0369\u1D30\u1D48\u1D6D\u1D81\u1D91\u1D9E\u1DD8" +
                "\u1DD9\u1E0A\u1E0B\u1E0C\u1E0D\u1E0E\u1E0F\u1E10\u1E11\u1E12\u1E13\u2145\u2146\u249F\u24B9\u24D3\uA779\uA77A")),
            ('h', SearchValues.Create(
                "\u0124\u0125\u0126\u0127\u021E\u021F\u0265\u0266\u02B0\u02B1\u036A\u1D34\u1DA3\u1E22\u1E23\u1E24\u1E25\u1E26\u1E27\u1E28" +
                "\u1E29\u1E2A\u1E2B\u1E96\u210B\u210C\u210D\u210E\u210F\u24A3\u24BD\u24D7\u2C67\u2C68")),
            ('s', SearchValues.Create(
                "\u015A\u015B\u015C\u015D\u015E\u015F\u0160\u0161\u01A7\u01A8\u01A9\u01AA\u0218\u0219\u023F\u0282\u0283\u0285\u0286\u02E2" +
                "\u1D74\u1D8A\u1D8B\u1D98\u1DB3\u1DB4\u1DE4\u1E60\u1E61\u1E62\u1E63\u1E64\u1E65\u1E66\u1E67\u1E68\u1E69\u24AE\u24C8\u24E2" +
                "\u2C7E")),
            ('g', SearchValues.Create(
                "\u011C\u011D\u011E\u011F\u0120\u0121\u0122\u0123\u0193\u0194\u01E4\u01E5\u01E6\u01E7\u01F4\u01F5\u0260\u0261\u0263\u0264" +
                "\u02E0\u1D33\u1D4D\u1D77\u1D83\u1DA2\u1DDA\u1E20\u1E21\u210A\u2141\u24A2\u24BC\u24D6\uA77E\uA77F\uA7A0\uA7A1")),
            ('b', SearchValues.Create(
                "\u0180\u0181\u0182\u0183\u0184\u0185\u0243\u0253\u1D2E\u1D2F\u1D47\u1D6C\u1D80\u1E02\u1E03\u1E04\u1E05\u1E06\u1E07\u212C" +
                "\u249D\u24B7\u24D1")),
        };

        /// <summary>
        /// The characters that Excel 16 takes for a symbol of a number, such as ٠ for a 0. It does not do so in brackets, in quoted text or after an escape.
        /// </summary>
        private static readonly (char Code, SearchValues<char> Characters)[] Symbols =
        {
            ('0', SearchValues.Create(
                "\u0660\u06F0\u07C0\u0966\u09E6\u0A66\u0AE6\u0B66\u0B75\u0BE6\u0C66\u0C78\u0CE6\u0D66\u0ED0\u0F20\u1040\u1090\u17E0\u1810" +
                "\u1946\u19D0\u1A80\u1A90\u1B50\u1BB0\u1C40\u1C50\u2189\u24FF\u3007\u3358\uA620\uA6EF\uA8D0\uA900\uA9D0\uAA50\uABF0")),
            ('#', SearchValues.Create("\u061E\u2057")),
            ('?', SearchValues.Create("\u2047\u2048\u2CFA\u2CFB\u2E18\u2E2E\uA60F")),
            (';', SearchValues.Create("\u037E")),
            ('.', SearchValues.Create("\u2024\u2CF9")),
            ('%', SearchValues.Create("\u204F")),
            ('$', SearchValues.Create("\u2052")),
            ('*', SearchValues.Create("\u02C9\u2051\uA673")),
            ('E', SearchValues.Create(
                "\u00C8\u00C9\u00CA\u00CB\u00E8\u00E9\u00EA\u00EB\u0112\u0113\u0114\u0115\u0116\u0117\u0118\u0119\u011A\u011B\u018E\u018F" +
                "\u01DD\u0204\u0205\u0206\u0207\u0228\u0229\u0246\u0247\u0258\u0259\u025A\u0364\u1D31\u1D32\u1D49\u1D4A\u1D92\u1D95\u1E14" +
                "\u1E15\u1E16\u1E17\u1E18\u1E19\u1E1A\u1E1B\u1E1C\u1E1D\u1EB8\u1EB9\u1EBA\u1EBB\u1EBC\u1EBD\u1EBE\u1EBF\u1EC0\u1EC1\u1EC2" +
                "\u1EC3\u1EC4\u1EC5\u1EC6\u1EC7\u212E\u212F\u2130\u2140\u2147\u24A0\u24BA\u24D4\u2C78")),
        };

        public static bool Contains(char c) => Characters.Contains(c);

        /// <summary>
        /// The code letter that Excel reads a character as, in lower case, or '\0' if it is not a date code.
        /// </summary>
        public static char GetDateCode(char c)
        {
            return Find(DateCodes, c);
        }

        /// <summary>
        /// The symbol that Excel reads a character as, or '\0' if it is not one. It is E for a letter that starts an exponent.
        /// </summary>
        public static char GetSymbol(char c)
        {
            return Find(Symbols, c);
        }

        private static char Find((char Code, SearchValues<char> Characters)[] codes, char c)
        {
            if (Characters.Contains(c))
            {
                foreach (var (code, characters) in codes)
                {
                    if (characters.Contains(c))
                        return code;
                }
            }

            return '\0';
        }
    }
}
