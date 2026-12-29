using System.Linq;
using UniversalExcelEditor.Core.Models;
using UniversalExcelEditor.Core.Services;
using Xunit;

namespace UniversalExcelEditor.Tests;

public sealed class PrintLayoutTests
{
    private static SheetData CreateSheetWithRowsAndCols(int rows, int cols)
    {
        var sheet = new SheetData { Name = "인쇄테스트" };
        for (int r = 0; r < rows; r++)
        {
            for (int c = 0; c < cols; c++)
            {
                var cell = sheet.GetOrCreateCell(r, c);
                CellInputParser.ApplyUserInput(cell, r == 0 ? $"열{c + 1}" : $"값_{r}_{c}");
            }
        }
        return sheet;
    }

    [Fact]
    public void EmptySheet_ProducesZeroPages()
    {
        var sheet = new SheetData { Name = "빈시트" };
        var plan = PrintLayoutCalculator.BuildPlan(sheet, new PrintSettingsData(), 700f, 950f);
        Assert.Empty(plan.Pages);
    }

    [Fact]
    public void FitAllColumnsOnOnePage_ScalesWideTableHorizontally()
    {
        var sheet = CreateSheetWithRowsAndCols(rows: 10, cols: 14);
        var settings = new PrintSettingsData { FitAllColumnsOnOnePage = true };

        var plan = PrintLayoutCalculator.BuildPlan(sheet, settings, printableWidthPx: 650f, printableHeightPx: 950f);

        Assert.Single(plan.Pages);
        Assert.True(plan.Scale < 1f);
        Assert.Equal(14, plan.Pages[0].Columns.Count);
    }

    [Fact]
    public void WithoutFitToWidth_SplitsWideTableAcrossHorizontalPages()
    {
        var sheet = CreateSheetWithRowsAndCols(rows: 5, cols: 14);
        var settings = new PrintSettingsData { FitAllColumnsOnOnePage = false };

        var plan = PrintLayoutCalculator.BuildPlan(sheet, settings, printableWidthPx: 500f, printableHeightPx: 950f);

        Assert.True(plan.Pages.Count >= 2);
        Assert.Equal(1f, plan.Scale);
        var allColsCovered = plan.Pages.SelectMany(p => p.Columns).Distinct().OrderBy(c => c).ToList();
        Assert.Equal(Enumerable.Range(0, 14).ToList(), allColsCovered);
    }

    [Fact]
    public void RepeatFirstRowHeader_IncludesRowZeroOnEveryVerticalPage()
    {
        var sheet = CreateSheetWithRowsAndCols(rows: 60, cols: 4);
        var settings = new PrintSettingsData
        {
            FitAllColumnsOnOnePage = true,
            RepeatFirstRowHeader = true
        };

        var plan = PrintLayoutCalculator.BuildPlan(sheet, settings, printableWidthPx: 700f, printableHeightPx: 400f);

        Assert.True(plan.Pages.Count >= 3);
        foreach (var page in plan.Pages)
        {
            Assert.Equal(0, page.Rows[0]); // Every page starts with header row 0
        }
    }

    [Fact]
    public void SelectionOnly_PrintsOnlyRequestedBounds()
    {
        var sheet = CreateSheetWithRowsAndCols(rows: 20, cols: 10);
        var settings = new PrintSettingsData { SelectionOnly = true };

        var plan = PrintLayoutCalculator.BuildPlan(
            sheet,
            settings,
            printableWidthPx: 700f,
            printableHeightPx: 950f,
            selectionBounds: (MinRow: 2, MaxRow: 5, MinCol: 1, MaxCol: 3));

        Assert.Single(plan.Pages);
        Assert.Equal(new[] { 2, 3, 4, 5 }, plan.Pages[0].Rows);
        Assert.Equal(new[] { 1, 2, 3 }, plan.Pages[0].Columns);
    }
}
