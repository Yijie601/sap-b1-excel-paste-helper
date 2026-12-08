using System.Globalization;
using System.Text.RegularExpressions;

namespace SapB1ExcelHelper.Services.Sap;

/// <summary>Decides whether the value SAP shows matches what Excel asked for.</summary>
public static class SapValueComparer
{
    private const double NumberTolerance = 0.005;

    /// <summary>
    /// An empty Excel cell matches anything: SAP keeps or fills its own default.
    /// Numbers compare by value ("SGD 297.54" equals "297.54", "16.530000" equals
    /// "16.53"); SAP shows a zero Unit Price as a blank cell, so blank counts as 0.
    /// Text compares without case and outer spaces.
    /// </summary>
    public static bool Matches(SapValueKind kind, string excelValue, string sapValue)
    {
        var expected = excelValue.Trim();
        if (expected.Length == 0)
        {
            return true;
        }

        var actual = sapValue.Trim();
        if (kind == SapValueKind.Number)
        {
            var expectedNumber = ParseNumber(expected);
            var actualNumber = actual.Length == 0 ? 0d : ParseNumber(actual);
            return expectedNumber is not null && actualNumber is not null &&
                   Math.Abs(expectedNumber.Value - actualNumber.Value) < NumberTolerance;
        }

        return string.Equals(expected, actual, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// Reads "SGD 62.00", "1,234.50", "10.0", "(62.00)" (negative), "-" (accounting
    /// zero), "1.5E+03" and "15 %". Returns null for anything else.
    /// </summary>
    public static double? ParseNumber(string text)
    {
        var value = text.Trim();
        var negative = false;
        if (value.Length >= 2 && value[0] == '(' && value[^1] == ')')
        {
            negative = true;
            value = value[1..^1].Trim();
        }

        value = Regex.Replace(value, @"^[^0-9.+\-]+", string.Empty); // leading currency
        value = Regex.Replace(value, @"[^0-9.]+$", string.Empty); // trailing text such as " %"
        value = value.Replace(",", string.Empty, StringComparison.Ordinal)
            .Replace(" ", string.Empty, StringComparison.Ordinal);
        if (value is "-" or "")
        {
            return Regex.IsMatch(text.Trim(), @"^\(?\s*-\s*\)?$") ? 0d : null;
        }

        if (!double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number))
        {
            return null;
        }

        return negative ? -number : number;
    }
}
