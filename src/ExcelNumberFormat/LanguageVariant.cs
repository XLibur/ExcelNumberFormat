namespace ExcelNumberFormat
{
    /// <summary>
    /// What the private part of a language tag changes, as in [$-ru-x-genlower].
    /// </summary>
    internal enum LanguageVariant : byte
    {
        None,

        /// <summary>x-gannen: the first year of a Japanese era has the name 元 and not the number 1.</summary>
        FirstYearName,

        /// <summary>x-genlower: the genitive names of months.</summary>
        GenitiveLower,

        /// <summary>x-genupper: the genitive names of months with an upper case first letter.</summary>
        GenitiveUpper,

        /// <summary>x-nomlower: the usual names of months with a lower case first letter.</summary>
        NominativeLower,
    }
}
