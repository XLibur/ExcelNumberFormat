# Changelog

## Contents

- [Unreleased](#unreleased)
- [v1.2.5](#v125---2026-12-17)
- [v1.2.4](#v124---2026-12-16)
- [v1.2.3](#v123---2026-10-31)
- [v1.2.2](#v122---2026-10-30)
- [v1.2.1](#v121---2026-10-30)
- [v1.2.0](#v120---2026-10-30)

## Unreleased

### 🐛 Bug Fixes

- **The last placeholder of a zero integer part decides the space before the fraction, as Excel does.** A `?` anywhere in the integer part blanked the space, and a `0` anywhere kept it, so 0.5 with `?# #/#` was `  1/2` and with `?0# #/#` was ` 0 1/2`. Now a last `#` drops the space, so they are ` 1/2` and ` 01/2`. A last `0` keeps it and a last `?` blanks it, and so does a numerator that starts with `?` after a last `#`. The same rule applies to other literals, so 0.5 with `0?" and "#/#` is `0      1/2` ([XLibur/ExcelNumberFormat#65](https://github.com/XLibur/ExcelNumberFormat/issues/65)).
- **A hidden fraction with a `?` after the first digit of its denominator is padded only from that `?`, as Excel does.** The whole fraction was padded, so 0 with `?# #/#?` was ` 0    `. Now it is ` 0 ` and 0 with `# #/#??` is `0` followed by two spaces. A `?` after a literal in the denominator now pads too, so 7 with `# #/#"cd"?` is `7` followed by three spaces. A `?` that ends the integer part, is in the numerator or starts the denominator still pads the whole fraction, so 0 with `# #/?#` is `0    ` ([XLibur/ExcelNumberFormat#66](https://github.com/XLibur/ExcelNumberFormat/issues/66)).
- **A fraction without an integer part shows the plain number from 2147483647 up.** Excel cannot show such a fraction: the cell shows `#####` and `TEXT` gives `#VALUE!`, but the library printed the fraction, so 2147483647 with `?/?` was `2147483647/1`. Now it is `2147483647`, and 3000000000.5 with `??/??` is `3000000000.5`, as for a number that no section takes. The limit is for the value after `%` scaling, so 21474836.47 with `?/?%` is `21474836.47`, and it is the same for negative numbers. With an integer part there is no such limit, so 3000000000.5 with `# ?/?` is still `3000000000 1/2` ([XLibur/ExcelNumberFormat#71](https://github.com/XLibur/ExcelNumberFormat/issues/71)).
- **A fraction with a constant denominator and a numerator over 32767 shows the plain number.** Excel keeps the numerator in 16 bits. When it does not fit, the cell shows `#####` and `TEXT` gives `#VALUE!`, but the library printed the fraction, so 4 with `?/9999` was `39996/9999`. Now the library shows the plain number, as it does for a number that no section takes: 4 with `?/9999` is `4`, 32768 with `?/1` is `32768` and 32767 is still `32767/1`. With an integer part this happens only for a denominator of 32768, when the fraction rounds up to a whole: 1.99999 with `# ?/32768` is `1.99999`. A fraction that Excel approximates, such as `?/?` or `?/1 0`, has no such limit ([XLibur/ExcelNumberFormat#68](https://github.com/XLibur/ExcelNumberFormat/issues/68)).
- **Each `%` in a decimal format multiplies the value by 100, as Excel does.** Only the first one did, so 0.5 with `0%%` was `50%%`. Now it is `5000%%`, 0.5 with `0.0%%` is `5000.0%%` and 1234.5678 with `0,%%` is `12346%%`. An escaped or quoted `%` still does not scale, so 0.5 with `0\%%` is `50%%`, and a `%` in a scientific format does not scale either ([XLibur/ExcelNumberFormat#63](https://github.com/XLibur/ExcelNumberFormat/issues/63)).
- **A best-fit fraction with a numerator near Int32 is the one Excel picks.** The search stopped when the next numerator passed Int32 and took the nearer of the last fraction and the mediant of the last two. Excel stops on a different test and keeps the last fraction. Now 700000000.412594 with `?/?` is `1400000001/2`, 1200000032.7114048 is `1200000033/1` and 700000000.75 is `2800000003/4` ([XLibur/ExcelNumberFormat#57](https://github.com/XLibur/ExcelNumberFormat/issues/57)).
- **A constant denominator over 32768 gives the fraction Excel gives.** Excel keeps a constant denominator in 16 bits, but the library used the number as written, so 0.5 with `?/99999` was `50000/99999`. Now a constant wraps at 65536, so 0.3 with `?/70000` is `1339/7000 ` (70000 is 4464). A constant that wraps to 0, or to 32769 or more, makes Excel approximate as for `?` digits and show the leading digits of the constant, one for each digit of the denominator it used: 0.5 with `?/99999` is `1/9    `, 0.3 is `3/99   `, and 0.3 with `?/65535` is `2/6    `, as for `?/?`. Without a `?` before the slash there is no padding, and extra digits follow, so 3.14159265358979 with `#/99999` is `5419351/9999933`. A constant of more than 5 digits, such as `?/100000`, makes the format invalid ([XLibur/ExcelNumberFormat#59](https://github.com/XLibur/ExcelNumberFormat/issues/59)).
- **A hidden fraction is padded with spaces only when a `?` ends the integer part or is in the fraction, as Excel does.** A `?` anywhere in the integer part padded it, so -0.001 with `?# #/#` was `- 0    `. Now it is `- 0`, 3 with `#?# #/#` is ` 3` and 0 with `?0 #/#` is ` 0`. A `?` at the end of the integer part still pads, so -0.001 with `#? #/#` is `-0    `, and a `?` in the fraction still pads, so 0 with `?# ?/8` is ` 0    ` ([XLibur/ExcelNumberFormat#60](https://github.com/XLibur/ExcelNumberFormat/issues/60)).
- **A `%` in a fraction format multiplies the value by 100, as Excel does.** The `%` was shown but the value was not scaled, so 0.5 with `#%?/?` was ` 1/2`. Now it is `50    `, 0.123 with `# ?/?%` is `12 1/3%` and with `?/?%` is `37/3%`. Each `%` multiplies by 100 again, so 0.123 with `# ?/?%%` is `1230    %%`. An escaped or quoted `%` does not scale, so 0.5 with `\%# ?/?` is still `% 1/2` ([XLibur/ExcelNumberFormat#58](https://github.com/XLibur/ExcelNumberFormat/issues/58)).
- **A fraction with a fixed denominator rounds a half up, as Excel does.** It rounded a half to the even numerator, so 0.5 with `?/1` was `0/1` and 2.5 was `2/1`. Now 0.5 with `?/1` is `1/1`, 2.5 is `3/1`, 0.25 with `?/2` is `1/2` and -0.625 with `# ?/4` is `- 3/4`. A half that rounds up to the denominator carries to the integer part, so 7.75 with `# ?/2` is `8` ([XLibur/ExcelNumberFormat#61](https://github.com/XLibur/ExcelNumberFormat/issues/61)).
- **A thousands comma in the numerator or denominator of a fraction makes the format invalid, as in Excel.** The library accepted `#,##0/##` and showed 408.4912697209919 as `40828/57`. Now `IsValid` is false for it, and for `#,###/#`, `0,000/1` and `# ?/1,000`, and `Format()` returns the value as plain text. A comma in a separate integer part, as in `#,##0 ?/?`, or after the last digit, as in `#,/#`, is still valid, and so is one with a literal between it and the numerator or the integer part, as in `#,"x"#/#` and `#"x",#/#` ([XLibur/ExcelNumberFormat#75](https://github.com/XLibur/ExcelNumberFormat/issues/75)).

## v1.2.5 - 2026-12-17

### ✨ New Features

- **A playground runs in the browser.** Try a format code, a value and a culture at <https://xlibur.github.io/ExcelNumberFormat/>.

### 🐛 Bug Fixes

- **A negative number's minus sign follows Excel's rule, not the section's position.** A section with a condition hid the sign whatever the condition was. Now it hides the sign only when no number of 0 or more can meet the condition, so -0.25 with `[<=0]0.00` is `-0.25` and with `[<0]0.00` is `0.25`. A second section without a condition keeps the sign after a first section with `=`, or with an operand above 0, so -2 with `[>5]0.00;0.00` is `-2.00`. A trailing `@` section does not count as a number section, so `[<0]0;@` shows -3 as `-3`. A number that misses the condition of a lone section is shown as General, so -0.25 with `[<-0.5]0.00` is `0.25`. A number that rounds to zero has no sign: -0.25 with `0` is `0`. A section of only literal text shows the sign: -2 with `"lit"` is `-lit`. A `General` section that hides the sign now hides it too: -2 with `0;General` is `2` ([XLibur/ExcelNumberFormat#31](https://github.com/XLibur/ExcelNumberFormat/issues/31)).
- **General fits a number into 11 characters, as Excel does.** It showed up to 15 significant digits, so 3.14159265358979 was `3.14159265358979`. Now it rounds the number, or switches to scientific notation, to fit 11 characters, not counting the minus sign: 3.14159265358979 is `3.141592654`, 2.89351851851852E-05 is `2.89352E-05`, 123456789012 is `1.23457E+11` and 2.5E-07 is `0.00000025`. A number with an exponent of three digits keeps 5 significant digits, so 1.23456E+99 is `1.2346E+99`. The same rule applies to a General second section, to the General shown for a number that misses a lone condition, and to a number in an `@` section ([XLibur/ExcelNumberFormat#35](https://github.com/XLibur/ExcelNumberFormat/issues/35)).
- **A General section with literals shows the minus sign before them, as Excel does.** The sign went in front of the number, so -5 with `"a"General` was `a-5`. Now it goes before the whole section: -5 with `"a"General` is `-a5`, with `"a" General` is `-a 5` and with `[$€-x-euro2]General` is `-€5`. A General first section with a condition now hides the sign by the same rule as any other section, so -2 with `[<0]General;0` is `2`, while `[<0]General` alone still shows `-2` ([XLibur/ExcelNumberFormat#37](https://github.com/XLibur/ExcelNumberFormat/issues/37)).
- **A subnormal number is shown as 0, as Excel does.** Excel stores a number smaller in size than 2.2250738585072014E-308 as 0, but it was formatted as itself, so 5E-324 with `General` was `4.9407E-324` and -7.887E-320 with `0;-0;"zero"` was `-0`. Now such a number, positive or negative, is shown as 0 in every format: 5E-324 with `General` is `0`, with `0.00E+00` is `0.00E+00` and with `yyyy-mm-dd` is `1900-01-00`, and -7.887E-320 with `0;-0;"zero"` is `zero` and with `0;"neg"` is `0` ([XLibur/ExcelNumberFormat#38](https://github.com/XLibur/ExcelNumberFormat/issues/38)).
- **A number in a lone text section is shown as General, as Excel does.** A format with only a text section, such as `"a"@`, showed its literals around a number, so 5 was `a5`. Excel ignores the section for a number: 5 with `"a"@` is `5`, -5 with `[Red]"a"@` is `-5` and 3.14159265358979 with `"a"@` is `3.141592654` ([XLibur/ExcelNumberFormat#41](https://github.com/XLibur/ExcelNumberFormat/issues/41)).
- **A negative fraction that rounds to a zero numerator has no sign when the format has no integer part, as Excel does.** -0.01 with `?/8` was `-0/8` and is now `0/8`, and with `"a"?/8` it is `a0/8`. A fraction with an integer part keeps the sign: -0.01 with `# ?/8` is still `-0` ([XLibur/ExcelNumberFormat#46](https://github.com/XLibur/ExcelNumberFormat/issues/46)).
- **A lone conditional General section with a literal hides the minus sign, as Excel does.** Excel treats such a section as it treats a lone conditional number section, as if the format ended with `;General`. So -2 with `[<0]"a"General` is `a2` and 2 is `2`, and -0.5 with `[<-1]"a"General` is `0.5`. Any literal counts, even `""` or `[$-409]`. A bare `[<0]General` still shows `-2` ([XLibur/ExcelNumberFormat#44](https://github.com/XLibur/ExcelNumberFormat/issues/44)).
- **A fraction whose `#` integer part prints no digit has no space before it, as Excel does.** -0.01 with `# 0/8` was `- 0/8` and is now `-0/8`, and 0 with `# 0/0` is `0/1`. Excel drops the literals between an empty integer part and the fraction, so 0.5 with `# "and" #/#` is `1/2`. It shows them as spaces when the integer part ends with a `?` or the numerator starts with one, so 0.5 with `# ?/8` is still ` 4/8` and with `# "and" ?/?` is `     1/2` ([XLibur/ExcelNumberFormat#49](https://github.com/XLibur/ExcelNumberFormat/issues/49)).
- **A hidden fraction without a `?` leaves no trailing spaces, as Excel does.** When a fraction with an integer part rounds to a whole number, the fraction was replaced by spaces, so -0.01 with `# #/#` was `-0    `. Excel shows only the integer unless a `?` in the format would pad it: -0.01 with `# #/#` is now `-0` and 2 with `# #/# "x"` is `2 x`, while -0.01 with `# ?/?` is still `-0    `. The literals between the integer and the fraction are hidden with it, so 0 with `# "and" #/#` is `0` and with `# "and" ?/?` is `0` followed by eight spaces ([XLibur/ExcelNumberFormat#50](https://github.com/XLibur/ExcelNumberFormat/issues/50)).
- **A fraction's integer part shows its thousands separator, as Excel does.** The separator was dropped, so -12345.001 with `#,##0 ?/?` was `-12345    `. Now it is `-12,345    `, and 999.5 with `0,000 ?/?` is `0,999 1/2`. A trailing comma does not scale a fraction, so 1234567.25 with `#,##0, ?/?` is `1,234,567 1/4` and 1234.5 with `0, ?/?` is `1234 1/2` ([XLibur/ExcelNumberFormat#51](https://github.com/XLibur/ExcelNumberFormat/issues/51)).
- **A best-fit fraction without an integer part no longer overflows for a large number.** The numerator was cut off at Int32, so -123456789.01 with `??/??` was `-2147483647/99`. Excel stops the search before a numerator passes Int32 and keeps the nearer of the last fraction and the mediant of the last two: -123456789.01 with `??/??` is now `-123456789/1 `, 1500000000.5 with `?/?` is `1500000001/1` and 1073741823.4 with `?/?` is `3221225470/3` ([XLibur/ExcelNumberFormat#52](https://github.com/XLibur/ExcelNumberFormat/issues/52)).

## v1.2.4 - 2026-12-16

### 🐛 Bug Fixes

- **A time is rounded to the nearest second.** A format without fractions of a second cut the time down: 0.7601 with `hh:mm:ss` showed `18:14:32`. It now shows `18:14:33`, as Excel does, and the carry reaches the minutes, hours and day, so 0.999995 with `yyyy-mm-dd` is `1900-01-01`. Elapsed tokens round the same way, so `[ss]` shows `03` for 2.5 seconds ([XLibur/XLibur#1276](https://github.com/XLibur/XLibur/issues/1276)).
- **A negative date or time shows its sign as a number does.** It showed a calendar day before 1904, or kept its minus sign in a section for negative numbers. Now it shows the date or time of its magnitude, with a minus sign only where a number section would show one: -1 in the 1904 date system is `-1904-01-02` with `yyyy-mm-dd` and `1904-01-02` with `0;yyyy-mm-dd`. A last section with `@` is only for text, so `0.00;@` shows -1.5 as `-1.50` ([XLibur/ExcelNumberFormat#30](https://github.com/XLibur/ExcelNumberFormat/issues/30)).

## v1.2.3 - 2026-10-31

### 🐛 Bug Fixes

- **NaN and infinity print as plain text in decimal formats.** `Format(double.NaN, "0.00")` returned `NaN.00`. It now returns `NaN`, and infinity returns `Infinity` or `-Infinity`, as scientific and fraction formats already did ([XLibur/ExcelNumberFormat#25](https://github.com/XLibur/ExcelNumberFormat/issues/25)).

## v1.2.2 - 2026-10-30

### 🐛 Bug Fixes

- **The `e` date code and Japanese eras are supported.** A format with `e`, such as `[$-411]ggge"年"m"月"d"日"` or `[$-411]ge.m.d`, was invalid, so the value came back unformatted. With the Japanese locale `[$-411]`, `g`, `gg` and `ggg` print the era as `R`, `令` and `令和`, and `e` and `ee` print the year of the era, as Excel does. In all other locales `e` and `ee` print the four digit year ([andersnm/ExcelNumberFormat#39](https://github.com/andersnm/ExcelNumberFormat/issues/39)).
- **`AM/PM` and `A/P` use the locale's designators.** They always printed `AM`, `PM`, `A` and `P`. Now the locale in a `[$-XXX]` code, or the culture if there is none, supplies them, so `[$-405]h:mm AM/PM` prints `dop.` and `odp.`, as Excel does. Without a locale code `A/P` still prints a single letter. With one it prints the full designator, as Excel does ([andersnm/ExcelNumberFormat#45](https://github.com/andersnm/ExcelNumberFormat/issues/45)).

## v1.2.1 - 2026-10-30

### 🐛 Bug Fixes

- Fixed readme

## v1.2.0 - 2026-10-30

### 💥 Breaking Changes

- **The package and assembly are renamed to `Xlibur.ExcelNumberFormat`.** Replace the `ExcelNumberFormat` package reference with `Xlibur.ExcelNumberFormat`. The namespace stays `ExcelNumberFormat`, so no code changes are needed.
- **The library targets `net8.0`, `net10.0` and `net11.0`.** `net20`, `netstandard1.0` and `netstandard2.0` are no longer built.

### ✨ New Features

- **`byte`, `sbyte`, `ushort`, `uint`, `long`, `ulong`, `float`, `decimal`, `DateOnly` and `TimeOnly` values are formatted.** Only `double`, `int` and `short` were treated as numbers, so any other type came back as plain text. `float` goes through its shortest round-trip string, so `1234.56f` formats as `1234.56` ([#5](https://github.com/XLibur/ExcelNumberFormat/issues/5)).
- **`[$-F800]` and `[$-F400]` format with the culture's long date and long time pattern.** Excel ignores the rest of the format for these system codes, and so does the library now ([#3](https://github.com/XLibur/ExcelNumberFormat/issues/3)).
- **`NumberFormat.GetOrCreate(string)` reuses parsed formats.** Parsing a format costs more than formatting a value with it, so callers that see the same format strings again and again, such as once per cell, can share one instance. A `NumberFormat` is immutable and safe to use from several threads. The cache holds at most 256 formats and starts over when full, so it cannot grow without bound.
- **`Format` has overloads for `double`, `float`, `decimal`, `long`, `ulong`, `DateTime` and `TimeSpan`.** They format the value without boxing it and give the same result as the `object` overload. Other numeric types, such as `int` and `short`, bind to the `long` overload. The `ulong` overload is not CLS-compliant.

### 🐛 Bug Fixes

- **Empty sections hide the value.** `;;;`, `0;;0`, `0;` and `0.00;;"zero"` stopped parsing at the first empty section, so later sections were dropped and the value was shown. A trailing `;` now opens an empty section too, and text is hidden by `;;;` as in Excel.
- **Scientific formats handle zero and rounding carries.** `Format(0, "0.00E+00")` threw; it now gives `0.00E+00`. `9.999` gave `10.00E+01` instead of `1.00E+01`, and `99999` with `0.0E+0` gave `10.0E+4` instead of `1.0E+5`.
- **Fractions round and carry like Excel.** `-0.25` with `?/4` gave `-3/4` instead of `-1/4`, `1.75` with `?/4` gave `3/4` instead of `7/4`, and `2.99` with `# ?/4` gave `2` instead of `3`. Whole parts larger than an `int` no longer wrap around.
- **The sign is hidden in the second section of scientific and fraction formats**, as it already was for numbers: `-5` with `0.0E+00;0.0E+00` gives `5.0E+00`.
- **Malformed input no longer throws.** A condition without a number (`[<]0`) makes the format invalid instead of throwing from the constructor, as does a denominator constant too large for an `int`. NaN, infinity and date serials outside the supported range are shown as plain text, and durations over 2^31 seconds do not wrap around.
- **Whole `float` values keep their exact value.** `123456792f` with `0` gave `123456790`.
- **Numbers round half away from zero, as Excel does.** `2.5` with `0` gave `2`, and `0.125` with `0.00` gave `0.12`. The value is reduced to 15 significant digits and rounded half up, so `2.675` with `0.00` gives `2.68` ([#1](https://github.com/XLibur/ExcelNumberFormat/issues/1)).
- **Literal text in a text section is kept when the format has fewer than four sections.** `"Prefix: "@` formatted `abc` as `abc`; it now gives `Prefix: abc` ([#1](https://github.com/XLibur/ExcelNumberFormat/issues/1)).
- **`.0`, `.00` and `.000` show that many fractional second digits and round.** They always showed three digits and never rounded. `mm:ss.0` of 12.34 seconds gave `00:12.340`; it now gives `00:12.3`, and 59.96 seconds gives `01:00.0`. Excel rounds the exact stored value half up, so does the library; the expected values were checked against Excel 16 ([#8](https://github.com/XLibur/ExcelNumberFormat/issues/8)).

### ⚡ Performance

- **Date and time formats are about 40% faster.** The tokens of a date format are classified once when it is parsed, instead of being compared as text on every call. `yyyy-mm-dd hh:mm:ss` takes about 690 ns instead of 1180 ns and allocates 96 B instead of 712 B. Parsing a date format costs a little more, which is repaid after a call or two on the same `NumberFormat`.
- **Formatting allocates 35% to 90% less.** The result builder is reused for each thread, the number string is no longer split into an array, padded numbers and fractional seconds are written without temporary strings, and typed values are no longer boxed inside the formatter.
- **Rounding takes a shortcut away from ties.** The value is formatted directly unless it lies within 1e-6 of a rounding tie, where the exact 15 digit rounding still applies. The result is the same: a run over 300,000 values, ties included, found no difference on .NET 8, 10 and 11.
- **Parsing is 10% to 25% faster.** Token classification is a `switch` on the first character instead of a series of string comparisons, character sets use `SearchValues<char>`, single character tokens are shared, and culture-sensitive string comparisons are now ordinal.
