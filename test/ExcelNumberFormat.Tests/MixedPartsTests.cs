using System.Threading.Tasks;
using static ExcelNumberFormat.Tests.FormatHelper;

namespace ExcelNumberFormat.Tests
{
    public class MixedPartsTests
    {
        // Checked with Excel 16
        [Test]
        [Arguments("@%")]
        [Arguments("%@")]
        [Arguments("@.")]
        [Arguments(".@")]
        [Arguments("@1")]
        [Arguments("@0")]
        [Arguments("@#")]
        [Arguments("[Red]@%")]
        [Arguments("0%;h%")]
        [Arguments("yyyy%")]
        [Arguments("%yyyy")]
        [Arguments("yyyy\"a\"%")]
        [Arguments("yyyy%mm")]
        [Arguments("yyyy1")]
        [Arguments("yyyy0")]
        [Arguments("yyyy#")]
        [Arguments("yyyy?")]
        [Arguments("h%%")]
        [Arguments("h%")]
        [Arguments("h:mm%")]
        [Arguments("s.00%")]
        [Arguments("[h]%")]
        [Arguments("%[h]")]
        [Arguments("[h]:mm%")]
        [Arguments("[h]0")]
        [Arguments("[s].0%")]
        [Arguments("h:mm AM/PM%")]
        [Arguments("e%")]
        [Arguments("g%")]
        [Arguments("s.#")]
        [Arguments("s.0#")]
        [Arguments("s\"a\"0")]
        [Arguments(".0s")]
        [Arguments("0h")]
        [Arguments("General0")]
        [Arguments("General.")]
        [Arguments(".General")]
        [Arguments("General1")]
        [Arguments("0E+")]
        [Arguments("0E+\"a\"")]
        [Arguments("0E+%")]
        [Arguments("0E+,")]
        [Arguments("0E+0,0")]
        [Arguments("0E+#,##0")]
        [Arguments("0E+?,???")]
        [Arguments("0E+0E+0")]
        [Arguments("0E+0.E+0")]
        [Arguments("0E+0.0\"a\"E+0")]
        [Arguments("\"a\"E+0")]
        [Arguments(",E+0")]
        [Arguments("E+-")]
        [Arguments("0/%%")]
        [Arguments("0/%")]
        public async Task RejectsPercentAndDigitsWhereExcelDoes(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsFalse();
        }

        // Checked with Excel 16
        [Test]
        [Arguments("@\\%")]
        [Arguments("@\"%\"")]
        [Arguments("@-")]
        [Arguments("yyyy\\%")]
        [Arguments("h\"%\"")]
        [Arguments("h_%")]
        [Arguments("yyyy.")]
        [Arguments("yyyy.0")]
        [Arguments("s.0")]
        [Arguments("s\"a\".0")]
        [Arguments("[s].00")]
        [Arguments("AM/PM%")]
        [Arguments("%AM/PM")]
        [Arguments("a/p%")]
        [Arguments("General%")]
        [Arguments("%General")]
        [Arguments("%")]
        [Arguments("0%;@")]
        [Arguments("h;0%")]
        [Arguments("0.0E+00,0")]
        [Arguments("0E+0\"a\"0")]
        [Arguments("[Magenta]0.00")]
        public async Task AcceptsPercentAndDigitsWhereExcelDoes(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsTrue();
        }

        // Recorded with Excel 16. The M of a color is not a duration.
        [Test]
        [Arguments(1234.5678, "[Magenta]0.00", "1234.57")]
        [Arguments(1234.5678, "[MAGENTA]0;[m]", "1235")]
        public async Task MagentaIsAColor(double value, string format, string expected)
        {
            await Test(value, format, expected);
        }

        // Only an upper case E starts an exponent, and it needs a number. Checked with Excel 16
        [Test]
        [Arguments("0e+0")]
        [Arguments("0.0e+0")]
        [Arguments("0e-0")]
        [Arguments("#e+0")]
        [Arguments("0e+")]
        [Arguments("e+0")]
        [Arguments("e+1")]
        [Arguments("1e+")]
        [Arguments(".e+")]
        [Arguments("%e+")]
        [Arguments("e+%")]
        [Arguments("@e+")]
        [Arguments("e+@")]
        [Arguments("0;0;0;e+")]
        [Arguments("B1e+0")]
        [Arguments("E+")]
        [Arguments("E-")]
        [Arguments(",E+")]
        [Arguments("E+.mmm")]
        [Arguments("E+m")]
        [Arguments("yyyyE+")]
        [Arguments("GeneralE+")]
        [Arguments("E-General")]
        [Arguments("B2GeneralE-")]
        [Arguments("[$€-407]E++General")]
        public async Task RejectsAnExponentWhereExcelDoes(string format)
        {
            await Assert.That(new NumberFormat(format).IsValid).IsFalse();
        }
    }
}
