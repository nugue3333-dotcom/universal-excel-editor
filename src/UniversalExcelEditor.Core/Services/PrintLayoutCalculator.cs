using System;
using System.Collections.Generic;
using System.Linq;
using UniversalExcelEditor.Core.Models;

namespace UniversalExcelEditor.Core.Services;

public sealed class PrintSettingsData
{
    public bool Landscape { get; set; }
    public bool FitAllColumnsOnOnePage { get; set; } = true;
    public bool PrintGridlines { get; set; } = true;
    public bool PrintRowColHeaders { get; set; }
    public bool RepeatFirstRowHeader { get; set; } = true;
    public bool SelectionOnly { get; set; }
    public bool PrintPageHeaderFooter { get; set; } = true;

    public PrintSettingsData Clone() => new()
    {
        Landscape = Landscape,
        FitAllColumnsOnOnePage = FitAllColumnsOnOnePage,
        PrintGridlines = PrintGridlines,
        PrintRowColHeaders = PrintRowColHeaders,
        RepeatFirstRowHeader = RepeatFirstRowHeader,
        SelectionOnly = SelectionOnly,
        PrintPageHeaderFooter = PrintPageHeaderFooter
    };
}

public sealed record PrintPageSlice(
    int PageNumber,
    int TotalPages,
    IReadOnlyList<int> Rows,
    IReadOnlyList<int> Columns,
    float Scale);

public sealed record PrintPlan(
    int StartRow,
    int EndRow,
    int StartCol,
    int EndCol,
    float Scale,
    IReadOnlyDictionary<int, float> ColumnWidths,
    IReadOnlyDictionary<int, float> RowHeights,
    IReadOnlyList<PrintPageSlice> Pages);

public static class PrintLayoutCalculator
{
    private const float DefaultColumnWidthPx = 88f;
    private const float DefaultRowHeightPx = 22f;
    private const float RowHeaderWidthPx = 38f;
    private const float ColHeaderHeightPx = 22f;
    private const float HeaderFooterMarginPx = 24f;

    public static PrintPlan BuildPlan(
        SheetData sheet,
        PrintSettingsData settings,
        float printableWidthPx,
        float printableHeightPx,
        (int MinRow, int MaxRow, int MinCol, int MaxCol)? selectionBounds = null)
    {
        int startRow, endRow, startCol, endCol;

        if (settings.SelectionOnly && selectionBounds.HasValue)
        {
            startRow = Math.Max(0, selectionBounds.Value.MinRow);
            endRow = Math.Max(startRow, selectionBounds.Value.MaxRow);
            startCol = Math.Max(0, selectionBounds.Value.MinCol);
            endCol = Math.Max(startCol, selectionBounds.Value.MaxCol);
        }
        else
        {
            int maxUsedRow = sheet.MaxUsedRow;
            int maxUsedCol = sheet.MaxUsedCol;
            foreach (var merged in sheet.MergedRanges)
            {
                if (merged.LastRow > maxUsedRow) maxUsedRow = merged.LastRow;
                if (merged.LastCol > maxUsedCol) maxUsedCol = merged.LastCol;
            }

            if (maxUsedRow < 0 || maxUsedCol < 0)
            {
                return new PrintPlan(
                    0, -1, 0, -1, 1f,
                    new Dictionary<int, float>(),
                    new Dictionary<int, float>(),
                    Array.Empty<PrintPageSlice>());
            }

            startRow = 0;
            endRow = maxUsedRow;
            startCol = 0;
            endCol = maxUsedCol;
        }

        var colWidths = new Dictionary<int, float>();
        float totalColsWidth = 0f;
        for (int c = startCol; c <= endCol; c++)
        {
            float w = sheet.ColumnWidths.TryGetValue(c, out double charWidth)
                ? (float)Math.Clamp(charWidth * 7.6 + 10.0, 32.0, 420.0)
                : DefaultColumnWidthPx;
            colWidths[c] = w;
            totalColsWidth += w;
        }

        var rowHeights = new Dictionary<int, float>();
        for (int r = startRow; r <= endRow; r++)
        {
            float h = sheet.RowHeights.TryGetValue(r, out double ptHeight)
                ? (float)Math.Clamp(ptHeight * 1.35, 16.0, 260.0)
                : DefaultRowHeightPx;
            rowHeights[r] = h;
        }

        float headerFooterReserve = settings.PrintPageHeaderFooter ? HeaderFooterMarginPx * 2f : 0f;
        float rowHeaderReserve = settings.PrintRowColHeaders ? RowHeaderWidthPx : 0f;
        float colHeaderReserve = settings.PrintRowColHeaders ? ColHeaderHeightPx : 0f;

        float usableWidth = Math.Max(100f, printableWidthPx - rowHeaderReserve);
        float usableHeight = Math.Max(100f, printableHeightPx - headerFooterReserve - colHeaderReserve);

        float scale = 1f;
        if (settings.FitAllColumnsOnOnePage && totalColsWidth > usableWidth && totalColsWidth > 0f)
        {
            scale = Math.Clamp(usableWidth / totalColsWidth, 0.25f, 1f);
        }

        // Partition columns across horizontal pages
        var colGroups = new List<List<int>>();
        if (settings.FitAllColumnsOnOnePage)
        {
            colGroups.Add(Enumerable.Range(startCol, endCol - startCol + 1).ToList());
        }
        else
        {
            var current = new List<int>();
            float accW = 0f;
            for (int c = startCol; c <= endCol; c++)
            {
                float scaledW = colWidths[c] * scale;
                if (current.Count > 0 && accW + scaledW > usableWidth)
                {
                    colGroups.Add(current);
                    current = new List<int>();
                    accW = 0f;
                }
                current.Add(c);
                accW += scaledW;
            }
            if (current.Count > 0) colGroups.Add(current);
        }

        // Partition rows across vertical pages (with optional repeated header row)
        bool repeatHeader = settings.RepeatFirstRowHeader && !settings.SelectionOnly && endRow > startRow;
        float repeatedHeaderHeight = repeatHeader ? rowHeights[startRow] * scale : 0f;

        var rowGroups = new List<List<int>>();
        var currentRows = new List<int>();
        float accH = 0f;

        if (repeatHeader)
        {
            currentRows.Add(startRow);
            accH = repeatedHeaderHeight;
        }

        int bodyStart = repeatHeader ? startRow + 1 : startRow;
        for (int r = bodyStart; r <= endRow; r++)
        {
            float scaledH = rowHeights[r] * scale;
            bool hasBodyRow = repeatHeader ? currentRows.Count > 1 : currentRows.Count > 0;
            if (hasBodyRow && accH + scaledH > usableHeight)
            {
                rowGroups.Add(currentRows);
                currentRows = new List<int>();
                accH = 0f;
                if (repeatHeader)
                {
                    currentRows.Add(startRow);
                    accH = repeatedHeaderHeight;
                }
            }
            currentRows.Add(r);
            accH += scaledH;
        }

        if (currentRows.Count > 0)
        {
            rowGroups.Add(currentRows);
        }

        // Combine rowGroups x colGroups into ordered PrintPageSlice list
        int totalPages = rowGroups.Count * colGroups.Count;
        var pages = new List<PrintPageSlice>(totalPages);
        int pageNum = 1;
        foreach (var rGroup in rowGroups)
        {
            foreach (var cGroup in colGroups)
            {
                pages.Add(new PrintPageSlice(pageNum++, totalPages, rGroup, cGroup, scale));
            }
        }

        return new PrintPlan(startRow, endRow, startCol, endCol, scale, colWidths, rowHeights, pages);
    }
}
