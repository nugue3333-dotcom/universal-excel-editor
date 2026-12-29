using System;
using System.Collections.Generic;
using System.Linq;

namespace UniversalExcelEditor.Core.Models;

public enum ExcelFileFormat
{
    Xlsx,
    Xls,
    Xlsm,
    Csv
}

public enum CellHorizontalAlignment
{
    General,
    Left,
    Center,
    Right
}

public enum CellVerticalAlignment
{
    Top,
    Center,
    Bottom
}

public enum CellBorderStyle
{
    None,
    Thin,
    Medium
}

public enum CellValueKind
{
    Empty,
    Text,
    Number,
    Boolean,
    Date,
    Formula,
    Error
}

public sealed class CellStyleData : IEquatable<CellStyleData>
{
    public string FontName { get; set; } = "맑은 고딕";
    public float FontSize { get; set; } = 10f;
    public bool Bold { get; set; }
    public bool Italic { get; set; }
    public bool Underline { get; set; }
    public string? FontColorHex { get; set; }
    public string? FillColorHex { get; set; }
    public CellHorizontalAlignment HorizontalAlignment { get; set; } = CellHorizontalAlignment.General;
    public CellVerticalAlignment VerticalAlignment { get; set; } = CellVerticalAlignment.Center;
    public bool WrapText { get; set; }
    public string? NumberFormat { get; set; }
    public CellBorderStyle BorderTop { get; set; } = CellBorderStyle.None;
    public CellBorderStyle BorderBottom { get; set; } = CellBorderStyle.None;
    public CellBorderStyle BorderLeft { get; set; } = CellBorderStyle.None;
    public CellBorderStyle BorderRight { get; set; } = CellBorderStyle.None;

    public bool IsDefault =>
        string.Equals(FontName, "맑은 고딕", StringComparison.OrdinalIgnoreCase) &&
        Math.Abs(FontSize - 10f) < 0.01f &&
        !Bold &&
        !Italic &&
        !Underline &&
        string.IsNullOrEmpty(FontColorHex) &&
        string.IsNullOrEmpty(FillColorHex) &&
        HorizontalAlignment == CellHorizontalAlignment.General &&
        VerticalAlignment == CellVerticalAlignment.Center &&
        !WrapText &&
        string.IsNullOrEmpty(NumberFormat) &&
        BorderTop == CellBorderStyle.None &&
        BorderBottom == CellBorderStyle.None &&
        BorderLeft == CellBorderStyle.None &&
        BorderRight == CellBorderStyle.None;

    public CellStyleData Clone() => new()
    {
        FontName = FontName,
        FontSize = FontSize,
        Bold = Bold,
        Italic = Italic,
        Underline = Underline,
        FontColorHex = FontColorHex,
        FillColorHex = FillColorHex,
        HorizontalAlignment = HorizontalAlignment,
        VerticalAlignment = VerticalAlignment,
        WrapText = WrapText,
        NumberFormat = NumberFormat,
        BorderTop = BorderTop,
        BorderBottom = BorderBottom,
        BorderLeft = BorderLeft,
        BorderRight = BorderRight
    };

    public bool Equals(CellStyleData? other)
    {
        if (other is null) return false;
        if (ReferenceEquals(this, other)) return true;
        return string.Equals(FontName, other.FontName, StringComparison.OrdinalIgnoreCase)
            && Math.Abs(FontSize - other.FontSize) < 0.01f
            && Bold == other.Bold
            && Italic == other.Italic
            && Underline == other.Underline
            && string.Equals(FontColorHex, other.FontColorHex, StringComparison.OrdinalIgnoreCase)
            && string.Equals(FillColorHex, other.FillColorHex, StringComparison.OrdinalIgnoreCase)
            && HorizontalAlignment == other.HorizontalAlignment
            && VerticalAlignment == other.VerticalAlignment
            && WrapText == other.WrapText
            && string.Equals(NumberFormat, other.NumberFormat, StringComparison.Ordinal)
            && BorderTop == other.BorderTop
            && BorderBottom == other.BorderBottom
            && BorderLeft == other.BorderLeft
            && BorderRight == other.BorderRight;
    }

    public override bool Equals(object? obj) => Equals(obj as CellStyleData);

    public override int GetHashCode()
    {
        var hash = new HashCode();
        hash.Add(FontName.ToUpperInvariant());
        hash.Add(Math.Round(FontSize, 2));
        hash.Add(Bold);
        hash.Add(Italic);
        hash.Add(Underline);
        hash.Add(FontColorHex?.ToUpperInvariant());
        hash.Add(FillColorHex?.ToUpperInvariant());
        hash.Add(HorizontalAlignment);
        hash.Add(VerticalAlignment);
        hash.Add(WrapText);
        hash.Add(NumberFormat);
        hash.Add(BorderTop);
        hash.Add(BorderBottom);
        hash.Add(BorderLeft);
        hash.Add(BorderRight);
        return hash.ToHashCode();
    }
}

public sealed class CellData
{
    public string RawInput { get; set; } = string.Empty;
    public string DisplayValue { get; set; } = string.Empty;
    public CellValueKind ValueKind { get; set; } = CellValueKind.Empty;
    public double? NumericValue { get; set; }
    public bool? BooleanValue { get; set; }
    public DateTime? DateValue { get; set; }
    public string? Formula { get; set; }
    public bool ForceText { get; set; }
    public CellStyleData Style { get; set; } = new();

    public bool IsEffectivelyEmpty =>
        ValueKind == CellValueKind.Empty &&
        string.IsNullOrEmpty(RawInput) &&
        string.IsNullOrEmpty(DisplayValue) &&
        Style.IsDefault;

    public CellData Clone() => new()
    {
        RawInput = RawInput,
        DisplayValue = DisplayValue,
        ValueKind = ValueKind,
        NumericValue = NumericValue,
        BooleanValue = BooleanValue,
        DateValue = DateValue,
        Formula = Formula,
        ForceText = ForceText,
        Style = Style.Clone()
    };
}

public readonly record struct MergedRange(int FirstRow, int LastRow, int FirstCol, int LastCol)
{
    public bool Contains(int row, int col) =>
        row >= FirstRow && row <= LastRow && col >= FirstCol && col <= LastCol;

    public bool Intersects(MergedRange other) =>
        FirstRow <= other.LastRow && LastRow >= other.FirstRow &&
        FirstCol <= other.LastCol && LastCol >= other.FirstCol;

    public bool IsTopLeft(int row, int col) => row == FirstRow && col == FirstCol;
}

public sealed class SheetData
{
    public string Name { get; set; } = "Sheet1";
    public Dictionary<(int Row, int Col), CellData> Cells { get; } = new();
    public Dictionary<int, double> ColumnWidths { get; } = new();
    public Dictionary<int, double> RowHeights { get; } = new();
    public List<MergedRange> MergedRanges { get; } = new();

    public int DisplayRowCount { get; set; } = 100;
    public int DisplayColumnCount { get; set; } = 26;

    public int MaxUsedRow => Cells.Count == 0 ? -1 : Cells.Keys.Max(k => k.Row);
    public int MaxUsedCol => Cells.Count == 0 ? -1 : Cells.Keys.Max(k => k.Col);

    public void EnsureGridCapacity(int minRows = 100, int minCols = 26)
    {
        DisplayRowCount = Math.Max(Math.Max(DisplayRowCount, minRows), MaxUsedRow + 20);
        DisplayColumnCount = Math.Max(Math.Max(DisplayColumnCount, minCols), MaxUsedCol + 6);
    }

    public CellData? GetCell(int row, int col) =>
        Cells.TryGetValue((row, col), out var cell) ? cell : null;

    public CellData GetOrCreateCell(int row, int col)
    {
        if (!Cells.TryGetValue((row, col), out var cell))
        {
            cell = new CellData();
            Cells[(row, col)] = cell;
        }
        return cell;
    }

    public void SetCell(int row, int col, CellData? cell)
    {
        if (cell is null || cell.IsEffectivelyEmpty)
        {
            Cells.Remove((row, col));
        }
        else
        {
            Cells[(row, col)] = cell;
        }
    }

    public void InsertRow(int rowIndex)
    {
        if (rowIndex < 0) return;

        var shifted = new Dictionary<(int Row, int Col), CellData>(Cells.Count);
        foreach (var kv in Cells)
        {
            var newRow = kv.Key.Row >= rowIndex ? kv.Key.Row + 1 : kv.Key.Row;
            shifted[(newRow, kv.Key.Col)] = kv.Value;
        }
        Cells.Clear();
        foreach (var kv in shifted) Cells[kv.Key] = kv.Value;

        var shiftedHeights = new Dictionary<int, double>(RowHeights.Count);
        foreach (var kv in RowHeights)
        {
            var newRow = kv.Key >= rowIndex ? kv.Key + 1 : kv.Key;
            shiftedHeights[newRow] = kv.Value;
        }
        RowHeights.Clear();
        foreach (var kv in shiftedHeights) RowHeights[kv.Key] = kv.Value;

        for (int i = 0; i < MergedRanges.Count; i++)
        {
            var r = MergedRanges[i];
            int first = r.FirstRow >= rowIndex ? r.FirstRow + 1 : r.FirstRow;
            int last = r.LastRow >= rowIndex ? r.LastRow + 1 : r.LastRow;
            MergedRanges[i] = new MergedRange(first, last, r.FirstCol, r.LastCol);
        }

        DisplayRowCount++;
    }

    public void DeleteRow(int rowIndex)
    {
        if (rowIndex < 0) return;

        var shifted = new Dictionary<(int Row, int Col), CellData>(Cells.Count);
        foreach (var kv in Cells)
        {
            if (kv.Key.Row == rowIndex) continue;
            var newRow = kv.Key.Row > rowIndex ? kv.Key.Row - 1 : kv.Key.Row;
            shifted[(newRow, kv.Key.Col)] = kv.Value;
        }
        Cells.Clear();
        foreach (var kv in shifted) Cells[kv.Key] = kv.Value;

        var shiftedHeights = new Dictionary<int, double>(RowHeights.Count);
        foreach (var kv in RowHeights)
        {
            if (kv.Key == rowIndex) continue;
            var newRow = kv.Key > rowIndex ? kv.Key - 1 : kv.Key;
            shiftedHeights[newRow] = kv.Value;
        }
        RowHeights.Clear();
        foreach (var kv in shiftedHeights) RowHeights[kv.Key] = kv.Value;

        var updatedMerges = new List<MergedRange>(MergedRanges.Count);
        foreach (var r in MergedRanges)
        {
            if (r.FirstRow == rowIndex && r.LastRow == rowIndex) continue;
            int first = r.FirstRow > rowIndex ? r.FirstRow - 1 : r.FirstRow;
            int last = r.LastRow >= rowIndex ? r.LastRow - 1 : r.LastRow;
            if (last >= first && (last > first || r.LastCol > r.FirstCol))
            {
                updatedMerges.Add(new MergedRange(first, last, r.FirstCol, r.LastCol));
            }
        }
        MergedRanges.Clear();
        MergedRanges.AddRange(updatedMerges);

        if (DisplayRowCount > 50) DisplayRowCount--;
    }

    public void InsertColumn(int colIndex)
    {
        if (colIndex < 0) return;

        var shifted = new Dictionary<(int Row, int Col), CellData>(Cells.Count);
        foreach (var kv in Cells)
        {
            var newCol = kv.Key.Col >= colIndex ? kv.Key.Col + 1 : kv.Key.Col;
            shifted[(kv.Key.Row, newCol)] = kv.Value;
        }
        Cells.Clear();
        foreach (var kv in shifted) Cells[kv.Key] = kv.Value;

        var shiftedWidths = new Dictionary<int, double>(ColumnWidths.Count);
        foreach (var kv in ColumnWidths)
        {
            var newCol = kv.Key >= colIndex ? kv.Key + 1 : kv.Key;
            shiftedWidths[newCol] = kv.Value;
        }
        ColumnWidths.Clear();
        foreach (var kv in shiftedWidths) ColumnWidths[kv.Key] = kv.Value;

        for (int i = 0; i < MergedRanges.Count; i++)
        {
            var r = MergedRanges[i];
            int first = r.FirstCol >= colIndex ? r.FirstCol + 1 : r.FirstCol;
            int last = r.LastCol >= colIndex ? r.LastCol + 1 : r.LastCol;
            MergedRanges[i] = new MergedRange(r.FirstRow, r.LastRow, first, last);
        }

        DisplayColumnCount++;
    }

    public void DeleteColumn(int colIndex)
    {
        if (colIndex < 0) return;

        var shifted = new Dictionary<(int Row, int Col), CellData>(Cells.Count);
        foreach (var kv in Cells)
        {
            if (kv.Key.Col == colIndex) continue;
            var newCol = kv.Key.Col > colIndex ? kv.Key.Col - 1 : kv.Key.Col;
            shifted[(kv.Key.Row, newCol)] = kv.Value;
        }
        Cells.Clear();
        foreach (var kv in shifted) Cells[kv.Key] = kv.Value;

        var shiftedWidths = new Dictionary<int, double>(ColumnWidths.Count);
        foreach (var kv in ColumnWidths)
        {
            if (kv.Key == colIndex) continue;
            var newCol = kv.Key > colIndex ? kv.Key - 1 : kv.Key;
            shiftedWidths[newCol] = kv.Value;
        }
        ColumnWidths.Clear();
        foreach (var kv in shiftedWidths) ColumnWidths[kv.Key] = kv.Value;

        var updatedMerges = new List<MergedRange>(MergedRanges.Count);
        foreach (var r in MergedRanges)
        {
            if (r.FirstCol == colIndex && r.LastCol == colIndex) continue;
            int first = r.FirstCol > colIndex ? r.FirstCol - 1 : r.FirstCol;
            int last = r.LastCol >= colIndex ? r.LastCol - 1 : r.LastCol;
            if (last >= first && (r.LastRow > r.FirstRow || last > first))
            {
                updatedMerges.Add(new MergedRange(r.FirstRow, r.LastRow, first, last));
            }
        }
        MergedRanges.Clear();
        MergedRanges.AddRange(updatedMerges);

        if (DisplayColumnCount > 10) DisplayColumnCount--;
    }

    public bool MergeCells(int r1, int c1, int r2, int c2)
    {
        int firstRow = Math.Min(r1, r2);
        int lastRow = Math.Max(r1, r2);
        int firstCol = Math.Min(c1, c2);
        int lastCol = Math.Max(c1, c2);
        if (firstRow == lastRow && firstCol == lastCol) return false;

        var target = new MergedRange(firstRow, lastRow, firstCol, lastCol);
        MergedRanges.RemoveAll(m => m.Intersects(target));
        MergedRanges.Add(target);
        return true;
    }

    public bool UnmergeCells(int r1, int c1, int r2, int c2)
    {
        int firstRow = Math.Min(r1, r2);
        int lastRow = Math.Max(r1, r2);
        int firstCol = Math.Min(c1, c2);
        int lastCol = Math.Max(c1, c2);
        var target = new MergedRange(firstRow, lastRow, firstCol, lastCol);
        int removed = MergedRanges.RemoveAll(m => m.Intersects(target));
        return removed > 0;
    }

    public MergedRange? FindMergeContaining(int row, int col)
    {
        foreach (var m in MergedRanges)
        {
            if (m.Contains(row, col)) return m;
        }
        return null;
    }

    public SheetData Clone()
    {
        var clone = new SheetData
        {
            Name = Name,
            DisplayRowCount = DisplayRowCount,
            DisplayColumnCount = DisplayColumnCount
        };
        foreach (var kv in Cells) clone.Cells[kv.Key] = kv.Value.Clone();
        foreach (var kv in ColumnWidths) clone.ColumnWidths[kv.Key] = kv.Value;
        foreach (var kv in RowHeights) clone.RowHeights[kv.Key] = kv.Value;
        clone.MergedRanges.AddRange(MergedRanges);
        return clone;
    }
}

public sealed class WorkbookDocument
{
    public string? FilePath { get; set; }
    public ExcelFileFormat Format { get; set; } = ExcelFileFormat.Xlsx;
    public List<SheetData> Sheets { get; } = new();
    public int ActiveSheetIndex { get; set; }
    public string CsvEncodingName { get; set; } = "utf-8-bom";
    public bool IsDirty { get; set; }
    public bool PreserveLeadingZeros { get; set; } = true;

    public SheetData ActiveSheet
    {
        get
        {
            if (Sheets.Count == 0)
            {
                Sheets.Add(new SheetData { Name = "Sheet1" });
            }
            if (ActiveSheetIndex < 0 || ActiveSheetIndex >= Sheets.Count)
            {
                ActiveSheetIndex = 0;
            }
            return Sheets[ActiveSheetIndex];
        }
    }

    public static WorkbookDocument CreateNew()
    {
        var doc = new WorkbookDocument
        {
            Format = ExcelFileFormat.Xlsx,
            PreserveLeadingZeros = true,
            IsDirty = false
        };
        var sheet = new SheetData { Name = "Sheet1" };
        sheet.EnsureGridCapacity();
        doc.Sheets.Add(sheet);
        return doc;
    }

    public string GenerateUniqueSheetName(string baseName = "Sheet")
    {
        int idx = Sheets.Count + 1;
        while (true)
        {
            string candidate = $"{baseName}{idx}";
            if (!Sheets.Any(s => string.Equals(s.Name, candidate, StringComparison.OrdinalIgnoreCase)))
            {
                return candidate;
            }
            idx++;
        }
    }
}
