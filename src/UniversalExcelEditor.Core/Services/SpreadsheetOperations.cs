using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using UniversalExcelEditor.Core.Models;

namespace UniversalExcelEditor.Core.Services;

public sealed record SearchOptions(
    string Query,
    bool MatchCase = false,
    bool MatchEntireCell = false,
    bool SearchAllSheets = false,
    bool SearchFormulas = false);

public sealed record SearchMatch(
    int SheetIndex,
    string SheetName,
    int Row,
    int Col,
    string DisplayValue,
    string RawInput);

public sealed record SelectionStatistics(
    int SelectedCells,
    int NonEmptyCount,
    int NumericCount,
    double Sum,
    double Average,
    double Min,
    double Max);

public static class SpreadsheetOperations
{
    public static string ColumnIndexToLetters(int colIndex)
    {
        if (colIndex < 0) return string.Empty;
        var sb = new StringBuilder();
        int n = colIndex + 1;
        while (n > 0)
        {
            n--;
            sb.Insert(0, (char)('A' + (n % 26)));
            n /= 26;
        }
        return sb.ToString();
    }

    public static int ColumnLettersToIndex(string letters)
    {
        if (string.IsNullOrWhiteSpace(letters)) return -1;
        int result = 0;
        foreach (char ch in letters.Trim().ToUpperInvariant())
        {
            if (ch < 'A' || ch > 'Z') return -1;
            result = result * 26 + (ch - 'A' + 1);
        }
        return result - 1;
    }

    public static string FormatCellAddress(int row, int col) =>
        $"{ColumnIndexToLetters(col)}{row + 1}";

    public static List<SearchMatch> FindAll(WorkbookDocument doc, SearchOptions options)
    {
        var matches = new List<SearchMatch>();
        if (string.IsNullOrEmpty(options.Query)) return matches;

        var comparison = options.MatchCase
            ? StringComparison.Ordinal
            : StringComparison.OrdinalIgnoreCase;

        int startSheet = options.SearchAllSheets ? 0 : doc.ActiveSheetIndex;
        int endSheet = options.SearchAllSheets ? doc.Sheets.Count - 1 : doc.ActiveSheetIndex;

        for (int s = startSheet; s <= endSheet; s++)
        {
            var sheet = doc.Sheets[s];
            foreach (var kv in sheet.Cells.OrderBy(k => k.Key.Row).ThenBy(k => k.Key.Col))
            {
                var cell = kv.Value;
                string haystack = options.SearchFormulas ? cell.RawInput : cell.DisplayValue;
                if (string.IsNullOrEmpty(haystack)) continue;

                bool isMatch = options.MatchEntireCell
                    ? string.Equals(haystack, options.Query, comparison)
                    : haystack.Contains(options.Query, comparison);

                if (isMatch)
                {
                    matches.Add(new SearchMatch(s, sheet.Name, kv.Key.Row, kv.Key.Col, cell.DisplayValue, cell.RawInput));
                }
            }
        }

        return matches;
    }

    public static int ReplaceAll(WorkbookDocument doc, SearchOptions options, string replacement)
    {
        if (string.IsNullOrEmpty(options.Query)) return 0;

        var matches = FindAll(doc, options);
        var comparison = options.MatchCase
            ? StringComparison.Ordinal
            : StringComparison.OrdinalIgnoreCase;

        int replaced = 0;
        foreach (var match in matches)
        {
            var sheet = doc.Sheets[match.SheetIndex];
            var cell = sheet.GetCell(match.Row, match.Col);
            if (cell is null) continue;

            string source = cell.ValueKind == CellValueKind.Formula ? cell.RawInput : cell.RawInput;
            string updated = options.MatchEntireCell
                ? replacement
                : ReplaceString(source, options.Query, replacement, comparison);

            if (!string.Equals(source, updated, StringComparison.Ordinal))
            {
                CellInputParser.ApplyUserInput(cell, updated, doc.PreserveLeadingZeros);
                replaced++;
            }
        }

        if (replaced > 0)
        {
            doc.IsDirty = true;
        }

        return replaced;
    }

    private static string ReplaceString(string source, string oldValue, string newValue, StringComparison comparison)
    {
        if (string.IsNullOrEmpty(source) || string.IsNullOrEmpty(oldValue)) return source;
        var sb = new StringBuilder();
        int pos = 0;
        while (true)
        {
            int idx = source.IndexOf(oldValue, pos, comparison);
            if (idx < 0)
            {
                sb.Append(source, pos, source.Length - pos);
                break;
            }
            sb.Append(source, pos, idx - pos);
            sb.Append(newValue);
            pos = idx + oldValue.Length;
        }
        return sb.ToString();
    }

    public static void SortSheetByColumn(SheetData sheet, int sortCol, bool ascending, bool hasHeaderRow)
    {
        int maxRow = sheet.MaxUsedRow;
        if (maxRow < 0) return;

        int startRow = hasHeaderRow ? 1 : 0;
        if (startRow > maxRow) return;

        var rowBuckets = new List<(int OriginalRow, Dictionary<int, CellData> RowCells, double? RowHeight, CellData? SortKey)>();

        for (int r = startRow; r <= maxRow; r++)
        {
            var rowCells = new Dictionary<int, CellData>();
            foreach (var kv in sheet.Cells.Where(kv => kv.Key.Row == r))
            {
                rowCells[kv.Key.Col] = kv.Value;
            }
            sheet.RowHeights.TryGetValue(r, out double height);
            double? nullableHeight = sheet.RowHeights.ContainsKey(r) ? height : null;
            rowCells.TryGetValue(sortCol, out var sortKey);
            rowBuckets.Add((r, rowCells, nullableHeight, sortKey));
        }

        rowBuckets.Sort((a, b) => CompareCellsForSort(a.SortKey, b.SortKey, ascending));

        // Remove sorted rows from sheet
        var keysToRemove = sheet.Cells.Keys.Where(k => k.Row >= startRow && k.Row <= maxRow).ToList();
        foreach (var key in keysToRemove) sheet.Cells.Remove(key);
        for (int r = startRow; r <= maxRow; r++) sheet.RowHeights.Remove(r);

        // Re-insert in sorted order
        for (int i = 0; i < rowBuckets.Count; i++)
        {
            int targetRow = startRow + i;
            var bucket = rowBuckets[i];
            foreach (var kv in bucket.RowCells)
            {
                sheet.Cells[(targetRow, kv.Key)] = kv.Value;
            }
            if (bucket.RowHeight.HasValue)
            {
                sheet.RowHeights[targetRow] = bucket.RowHeight.Value;
            }
        }
    }

    private static int CompareCellsForSort(CellData? a, CellData? b, bool ascending)
    {
        bool aEmpty = a is null || string.IsNullOrWhiteSpace(a.DisplayValue);
        bool bEmpty = b is null || string.IsNullOrWhiteSpace(b.DisplayValue);

        // Always keep empty rows at the bottom, matching Excel behavior
        if (aEmpty && bEmpty) return 0;
        if (aEmpty) return 1;
        if (bEmpty) return -1;

        int cmp;
        if (a!.NumericValue.HasValue && b!.NumericValue.HasValue)
        {
            cmp = a.NumericValue.Value.CompareTo(b.NumericValue.Value);
        }
        else if (a!.DateValue.HasValue && b!.DateValue.HasValue)
        {
            cmp = a.DateValue.Value.CompareTo(b.DateValue.Value);
        }
        else
        {
            cmp = string.Compare(a!.DisplayValue, b!.DisplayValue, CultureInfo.CurrentCulture, CompareOptions.None);
        }

        return ascending ? cmp : -cmp;
    }

    public static string SerializeRangeToTsv(SheetData sheet, int r1, int c1, int r2, int c2)
    {
        int minR = Math.Min(r1, r2);
        int maxR = Math.Max(r1, r2);
        int minC = Math.Min(c1, c2);
        int maxC = Math.Max(c1, c2);

        var rows = new List<IReadOnlyList<string>>();
        for (int r = minR; r <= maxR; r++)
        {
            var row = new List<string>(maxC - minC + 1);
            for (int c = minC; c <= maxC; c++)
            {
                var cell = sheet.GetCell(r, c);
                row.Add(cell?.DisplayValue ?? string.Empty);
            }
            rows.Add(row);
        }

        return CsvCodec.Serialize(rows, '\t');
    }

    public static List<List<string>> ParseTsv(string clipboardText)
    {
        if (string.IsNullOrEmpty(clipboardText)) return new List<List<string>>();
        // Strip single trailing newline Excel commonly appends on copy
        string normalized = clipboardText;
        if (normalized.EndsWith("\r\n", StringComparison.Ordinal))
        {
            normalized = normalized[..^2];
        }
        else if (normalized.EndsWith('\n'))
        {
            normalized = normalized[..^1];
        }

        return CsvCodec.Parse(normalized, '\t');
    }

    public static SelectionStatistics ComputeSelectionStats(SheetData sheet, IEnumerable<(int Row, int Col)> coords)
    {
        int total = 0;
        int nonEmpty = 0;
        int numericCount = 0;
        double sum = 0;
        double min = double.MaxValue;
        double max = double.MinValue;

        foreach (var (r, c) in coords)
        {
            total++;
            var cell = sheet.GetCell(r, c);
            if (cell is null || string.IsNullOrWhiteSpace(cell.DisplayValue)) continue;
            nonEmpty++;

            double? val = cell.NumericValue;
            if (!val.HasValue && cell.ValueKind == CellValueKind.Formula &&
                double.TryParse(cell.DisplayValue, NumberStyles.Any, CultureInfo.InvariantCulture, out double parsed))
            {
                val = parsed;
            }

            if (val.HasValue)
            {
                numericCount++;
                sum += val.Value;
                if (val.Value < min) min = val.Value;
                if (val.Value > max) max = val.Value;
            }
        }

        return new SelectionStatistics(
            SelectedCells: total,
            NonEmptyCount: nonEmpty,
            NumericCount: numericCount,
            Sum: numericCount > 0 ? sum : 0,
            Average: numericCount > 0 ? sum / numericCount : 0,
            Min: numericCount > 0 ? min : 0,
            Max: numericCount > 0 ? max : 0);
    }
}
