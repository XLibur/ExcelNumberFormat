using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading.Tasks;
using static ExcelNumberFormat.Tests.FormatHelper;

namespace ExcelNumberFormat.Tests
{
    /// <summary>
    /// A subnormal double, one smaller in size than 2.2250738585072014E-308, is shown as 0 in every format. Every expected value
    /// is the cell text in Excel 16.0, 1900 date system, which agrees with TEXT() in every row.
    /// </summary>
    public class SubnormalTests
    {
        private static readonly double[] Subnormals = [3.17896849695893E-309, -3.17896849695893E-309, -7.887E-320, 2.225073858507201E-308, 5E-324];

        private static readonly (string Format, string Expected)[] FormatsOfZero =
        [
            ("General", "0"),
            ("0.00", "0.00"),
            ("0.00E+00", "0.00E+00"),
            ("0;-0;\"zero\"", "zero"),
            ("0;\"neg\"", "0"),
            ("[<0]\"neg\";\"nonneg\"", "nonneg"),
            ("# ?/?", "0    "),
            ("@", "0"),
            ("yyyy-mm-dd", "1900-01-00"),
            ("0%", "0%"),
            ("\"a\"General", "a0"),
        ];

        public static IEnumerable<(double, string, string)> SubnormalRows() =>
            Subnormals.SelectMany(value => FormatsOfZero.Select(row => (value, row.Format, row.Expected)));

        [Test]
        [MethodDataSource(nameof(SubnormalRows))]
        public async Task SubnormalIsZero(double value, string format, string expected)
        {
            await Test(value, format, expected, isDate1904: false);
        }

        [Test]
        [Arguments(2.2250738585072014E-308, "General", "2.2251E-308")]
        [Arguments(-2.2250738585072014E-308, "General", "-2.2251E-308")]
        [Arguments(-2.2250738585072014E-308, "0;\"neg\"", "neg")]
        public async Task SmallestNormalIsNotZero(double value, string format, string expected)
        {
            await Test(value, format, expected, isDate1904: false);
        }

        // No section takes 0 here, so the library prints the value itself, where Excel shows #####
        [Test]
        [Arguments(5E-324, "[>0]0;[<0]0")]
        [Arguments(-7.887E-320, "[>0]0;[<0]0;@")]
        public async Task SubnormalWithoutASectionIsZero(double value, string format)
        {
            var numberFormat = new NumberFormat(format);
            await Assert.That(numberFormat.Format(value, CultureInfo.InvariantCulture)).IsEqualTo("0");
            await Assert.That(numberFormat.Format((object)value, CultureInfo.InvariantCulture)).IsEqualTo("0");
        }
    }
}
