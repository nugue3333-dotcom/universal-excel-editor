using System;
using System.Globalization;
using System.Text.RegularExpressions;
using UniversalExcelEditor.Core.Models;

namespace UniversalExcelEditor.Core.Services;

public static partial class CellInputParser
{
    [GeneratedRegex(@"^0\d+$", RegexOptions.Compiled)]
    private static partial Regex LeadingZeroDigitsRegex();

    [GeneratedRegex(@"^\d{12,}$", RegexOptions.Compiled)]
    private static partial Regex LongNumericIdRegex();

    [GeneratedRegex(@"^\d{4}-\d{2}-\d{2}$", RegexOptions.Compiled)]
    private static partial Regex IsoDateRegex();

    public static bool ShouldPreserveAsText(string input, bool preserveLeadingZeros)
    {
        if (!preserveLeadingZeros || string.IsNullOrEmpty(input))
        {
            return false;
        }

        string trimmed = input.Trim();
        if (LeadingZeroDigitsRegex().IsMatch(trimmed))
        {
            return true;
        }

        if (LongNumericIdRegex().IsMatch(trimmed))
        {
            return true;
        }

        return false;
    }

    public static void ApplyUserInput(CellData cell, string? rawInput, bool preserveLeadingZeros = true)
    {
        string input = rawInput ?? string.Empty;

        cell.NumericValue = null;
        cell.BooleanValue = null;
        cell.DateValue = null;
        cell.Formula = null;

        if (string.IsNullOrEmpty(input))
        {
            cell.RawInput = string.Empty;
            cell.DisplayValue = string.Empty;
            cell.ValueKind = CellValueKind.Empty;
            return;
        }

        // Explicit Excel text prefix (') forces text preservation
        if (input.StartsWith('\''))
        {
            string text = input[1..];
            cell.ForceText = true;
            cell.Style.NumberFormat = "@";
            cell.ValueKind = CellValueKind.Text;
            cell.RawInput = text;
            cell.DisplayValue = text;
            return;
        }

        // Formula input (unless cell is explicitly forced as text format '@')
        bool explicitTextStyle = cell.ForceText || string.Equals(cell.Style.NumberFormat, "@", StringComparison.Ordinal);
        if (!explicitTextStyle && input.StartsWith('=') && input.Length > 1)
        {
            cell.ValueKind = CellValueKind.Formula;
            cell.Formula = input[1..];
            cell.RawInput = input;
            cell.DisplayValue = input;
            return;
        }

        if (explicitTextStyle || ShouldPreserveAsText(input, preserveLeadingZeros))
        {
            cell.ForceText = true;
            if (string.IsNullOrEmpty(cell.Style.NumberFormat))
            {
                cell.Style.NumberFormat = "@";
            }
            cell.ValueKind = CellValueKind.Text;
            cell.RawInput = input;
            cell.DisplayValue = input;
            return;
        }

        string trimmed = input.Trim();

        if (string.Equals(trimmed, "TRUE", StringComparison.OrdinalIgnoreCase))
        {
            cell.ValueKind = CellValueKind.Boolean;
            cell.BooleanValue = true;
            cell.RawInput = "TRUE";
            cell.DisplayValue = "TRUE";
            return;
        }

        if (string.Equals(trimmed, "FALSE", StringComparison.OrdinalIgnoreCase))
        {
            cell.ValueKind = CellValueKind.Boolean;
            cell.BooleanValue = false;
            cell.RawInput = "FALSE";
            cell.DisplayValue = "FALSE";
            return;
        }

        if (IsoDateRegex().IsMatch(trimmed) &&
            DateTime.TryParseExact(trimmed, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var dt))
        {
            cell.ValueKind = CellValueKind.Date;
            cell.DateValue = dt;
            cell.RawInput = trimmed;
            cell.DisplayValue = trimmed;
            if (string.IsNullOrEmpty(cell.Style.NumberFormat))
            {
                cell.Style.NumberFormat = "yyyy-mm-dd";
            }
            return;
        }

        // Parse plain or comma-formatted numbers (do NOT parse numbers with leading zeros, handled above)
        if (double.TryParse(
            trimmed,
            NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint | NumberStyles.AllowThousands,
            CultureInfo.InvariantCulture,
            out double num) &&
            !double.IsNaN(num) &&
            !double.IsInfinity(num))
        {
            cell.ValueKind = CellValueKind.Number;
            cell.NumericValue = num;
            cell.RawInput = num.ToString("G15", CultureInfo.InvariantCulture);
            cell.DisplayValue = FormatNumericDisplay(num, cell.Style.NumberFormat, trimmed.Contains(','));
            if (trimmed.Contains(',') && string.IsNullOrEmpty(cell.Style.NumberFormat))
            {
                cell.Style.NumberFormat = num == Math.Truncate(num) ? "#,##0" : "#,##0.##";
            }
            return;
        }

        cell.ValueKind = CellValueKind.Text;
        cell.RawInput = input;
        cell.DisplayValue = input;
    }

    public static string FormatNumericDisplay(double value, string? numberFormat, bool preferThousands = false)
    {
        if (!string.IsNullOrEmpty(numberFormat))
        {
            if (numberFormat.Contains('%'))
            {
                return value.ToString("0.##%", CultureInfo.InvariantCulture);
            }
            if (numberFormat.Contains("#,##0"))
            {
                return Math.Abs(value - Math.Truncate(value)) < 1e-9
                    ? value.ToString("#,##0", CultureInfo.InvariantCulture)
                    : value.ToString("#,##0.##", CultureInfo.InvariantCulture);
            }
        }

        if (preferThousands)
        {
            return Math.Abs(value - Math.Truncate(value)) < 1e-9
                ? value.ToString("#,##0", CultureInfo.InvariantCulture)
                : value.ToString("#,##0.##", CultureInfo.InvariantCulture);
        }

        return value.ToString("G15", CultureInfo.InvariantCulture);
    }
}
