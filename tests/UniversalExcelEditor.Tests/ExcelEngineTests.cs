using System;
using System.IO;
using System.Linq;
using System.Text;
using UniversalExcelEditor.Core.Models;
using UniversalExcelEditor.Core.Services;
using Xunit;

namespace UniversalExcelEditor.Tests;

public sealed class ExcelEngineTests : IDisposable
{
    private readonly string _tempDir;
    private readonly ExcelFileService _service = new();

    public ExcelEngineTests()
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        _tempDir = Path.Combine(Path.GetTempPath(), $"excel_editor_tests_{Guid.NewGuid():N}");
        Directory.CreateDirectory(_tempDir);
    }

    public void Dispose()
    {
        if (Directory.Exists(_tempDir))
        {
            try { Directory.Delete(_tempDir, recursive: true); } catch { }
        }
    }

    private WorkbookDocument CreateRichSampleWorkbook()
    {
        var doc = WorkbookDocument.CreateNew();
        var s1 = doc.Sheets[0];
        s1.Name = "매출현황";

        // Title merged cell with styling
        SetInput(s1, 0, 0, "2026년 1분기 상품 매출표");
        var titleStyle = s1.GetOrCreateCell(0, 0).Style;
        titleStyle.FontName = "맑은 고딕";
        titleStyle.FontSize = 14f;
        titleStyle.Bold = true;
        titleStyle.Italic = true;
        titleStyle.Underline = true;
        titleStyle.FontColorHex = "#FFFFFF";
        titleStyle.FillColorHex = "#217346";
        titleStyle.HorizontalAlignment = CellHorizontalAlignment.Center;
        titleStyle.BorderBottom = CellBorderStyle.Medium;
        s1.MergeCells(0, 0, 0, 3);

        // Headers
        SetInput(s1, 1, 0, "바코드");
        SetInput(s1, 1, 1, "품목코드");
        SetInput(s1, 1, 2, "상품명");
        SetInput(s1, 1, 3, "금액");

        // Data rows with leading zeros and 13-digit EAN barcode
        SetInput(s1, 2, 0, "8801234567890");
        SetInput(s1, 2, 1, "00123");
        SetInput(s1, 2, 2, "프리미엄 라벨지");
        SetInput(s1, 2, 3, "15000");

        SetInput(s1, 3, 0, "000123456789");
        SetInput(s1, 3, 1, "00456");
        SetInput(s1, 3, 2, "감열 리본");
        SetInput(s1, 3, 3, "25000");

        // Formula row
        SetInput(s1, 4, 2, "합계");
        SetInput(s1, 4, 3, "=SUM(D3:D4)");

        s1.ColumnWidths[0] = 18.5;
        s1.ColumnWidths[2] = 24.0;
        s1.RowHeights[0] = 28.0;

        // Second sheet with cross-sheet formula
        var s2 = new SheetData { Name = "요약" };
        SetInput(s2, 0, 0, "총매출");
        SetInput(s2, 0, 1, "=매출현황!D5");
        SetInput(s2, 1, 0, "기준일");
        SetInput(s2, 1, 1, "2026-12-29");
        doc.Sheets.Add(s2);

        _service.RecalculateFormulas(doc);
        return doc;
    }

    private static void SetInput(SheetData sheet, int row, int col, string raw)
    {
        var cell = sheet.GetOrCreateCell(row, col);
        CellInputParser.ApplyUserInput(cell, raw, preserveLeadingZeros: true);
    }

    [Fact]
    public void XlsxRoundTrip_PreservesSheetsFormulasStylesMergesAndLeadingZeros()
    {
        var original = CreateRichSampleWorkbook();
        string path = Path.Combine(_tempDir, "sample.xlsx");

        _service.Save(original, path, ExcelFileFormat.Xlsx);
        Assert.True(File.Exists(path));

        var loaded = _service.Open(path);

        Assert.Equal(ExcelFileFormat.Xlsx, loaded.Format);
        Assert.Equal(2, loaded.Sheets.Count);
        Assert.Equal("매출현황", loaded.Sheets[0].Name);
        Assert.Equal("요약", loaded.Sheets[1].Name);

        var s1 = loaded.Sheets[0];
        Assert.Equal("8801234567890", s1.GetCell(2, 0)?.DisplayValue);
        Assert.Equal(CellValueKind.Text, s1.GetCell(2, 0)?.ValueKind);
        Assert.Equal("00123", s1.GetCell(2, 1)?.DisplayValue);
        Assert.Equal("000123456789", s1.GetCell(3, 0)?.DisplayValue);
        Assert.Equal("=SUM(D3:D4)", s1.GetCell(4, 3)?.RawInput);
        Assert.Equal("40000", s1.GetCell(4, 3)?.DisplayValue);

        // Verify styles
        var title = s1.GetCell(0, 0)!;
        Assert.True(title.Style.Bold);
        Assert.True(title.Style.Italic);
        Assert.True(title.Style.Underline);
        Assert.Equal(14f, title.Style.FontSize);
        Assert.Equal("#217346", title.Style.FillColorHex);
        Assert.Equal("#FFFFFF", title.Style.FontColorHex);
        Assert.Equal(CellHorizontalAlignment.Center, title.Style.HorizontalAlignment);
        Assert.Equal(CellBorderStyle.Medium, title.Style.BorderBottom);

        // Verify merged cells & column widths
        Assert.Contains(new MergedRange(0, 0, 0, 3), s1.MergedRanges);
        Assert.True(s1.ColumnWidths.TryGetValue(0, out double col0Width) && col0Width > 17.0);

        // Verify cross-sheet formula & date
        var s2 = loaded.Sheets[1];
        Assert.Equal("40000", s2.GetCell(0, 1)?.DisplayValue);
        Assert.Equal("2026-12-29", s2.GetCell(1, 1)?.DisplayValue);
    }

    [Fact]
    public void XlsLegacyOffice97_2003RoundTrip_PreservesDataFormulasStylesAndLeadingZeros()
    {
        var original = CreateRichSampleWorkbook();
        string path = Path.Combine(_tempDir, "legacy_office2003.xls");

        _service.Save(original, path, ExcelFileFormat.Xls);
        Assert.True(File.Exists(path));

        // Verify OLE2 BIFF8 magic header (D0 CF 11 E0)
        byte[] header = File.ReadAllBytes(path).Take(4).ToArray();
        Assert.Equal(new byte[] { 0xD0, 0xCF, 0x11, 0xE0 }, header);

        var loaded = _service.Open(path);

        Assert.Equal(ExcelFileFormat.Xls, loaded.Format);
        Assert.Equal(2, loaded.Sheets.Count);
        Assert.Equal("매출현황", loaded.Sheets[0].Name);
        Assert.Equal("8801234567890", loaded.Sheets[0].GetCell(2, 0)?.DisplayValue);
        Assert.Equal("00123", loaded.Sheets[0].GetCell(2, 1)?.DisplayValue);
        Assert.Equal("40000", loaded.Sheets[0].GetCell(4, 3)?.DisplayValue);
        Assert.True(loaded.Sheets[0].GetCell(0, 0)!.Style.Bold);
        Assert.Contains(new MergedRange(0, 0, 0, 3), loaded.Sheets[0].MergedRanges);
        Assert.Equal("40000", loaded.Sheets[1].GetCell(0, 1)?.DisplayValue);
    }

    [Fact]
    public void DisguisedXlsExtensionHoldingXlsxOrCp949Csv_OpensCleanly()
    {
        // Case 1: XLSX bytes saved with .xls extension (very common in Korean ERP exports)
        var doc = CreateRichSampleWorkbook();
        string xlsxPath = Path.Combine(_tempDir, "real.xlsx");
        string disguisedXls = Path.Combine(_tempDir, "erp_export.xls");
        _service.Save(doc, xlsxPath, ExcelFileFormat.Xlsx);
        File.Copy(xlsxPath, disguisedXls);

        var loadedZip = _service.Open(disguisedXls);
        Assert.Equal("프리미엄 라벨지", loadedZip.Sheets[0].GetCell(2, 2)?.DisplayValue);

        // Case 2: CP949 CSV bytes saved with .csv extension
        string cp949CsvPath = Path.Combine(_tempDir, "korean_cp949.csv");
        string csvContent = "바코드,상품명,비고\r\n001234,\"사과, 배 세트\",\"줄바꿈\r\n포함 \"\"특가\"\"\"\r\n";
        File.WriteAllBytes(cp949CsvPath, Encoding.GetEncoding(949).GetBytes(csvContent));

        var loadedCsv = _service.Open(cp949CsvPath);
        Assert.Equal(ExcelFileFormat.Csv, loadedCsv.Format);
        Assert.Equal("cp949", loadedCsv.CsvEncodingName);
        Assert.Equal("001234", loadedCsv.ActiveSheet.GetCell(1, 0)?.DisplayValue);
        Assert.Equal("사과, 배 세트", loadedCsv.ActiveSheet.GetCell(1, 1)?.DisplayValue);
        Assert.Equal("줄바꿈\r\n포함 \"특가\"", loadedCsv.ActiveSheet.GetCell(1, 2)?.DisplayValue);
    }

    [Fact]
    public void RecalculateFormulas_UpdatesDependentCellsAcrossSheets()
    {
        var doc = CreateRichSampleWorkbook();
        Assert.Equal("40000", doc.Sheets[0].GetCell(4, 3)?.DisplayValue);
        Assert.Equal("40000", doc.Sheets[1].GetCell(0, 1)?.DisplayValue);

        // Edit D3 from 15000 -> 35000
        CellInputParser.ApplyUserInput(doc.Sheets[0].GetOrCreateCell(2, 3), "35000");
        _service.RecalculateFormulas(doc);

        Assert.Equal("60000", doc.Sheets[0].GetCell(4, 3)?.DisplayValue);
        Assert.Equal("60000", doc.Sheets[1].GetCell(0, 1)?.DisplayValue);
    }

    [Fact]
    public void LeadingZeroPolicy_PreservesBarcodesAndPhoneLikeDigitsButParsesNormalNumbers()
    {
        var c1 = new CellData();
        CellInputParser.ApplyUserInput(c1, "00042", preserveLeadingZeros: true);
        Assert.Equal(CellValueKind.Text, c1.ValueKind);
        Assert.True(c1.ForceText);
        Assert.Equal("00042", c1.DisplayValue);

        var c2 = new CellData();
        CellInputParser.ApplyUserInput(c2, "8809123456789", preserveLeadingZeros: true);
        Assert.Equal(CellValueKind.Text, c2.ValueKind);
        Assert.Equal("8809123456789", c2.DisplayValue);

        var c3 = new CellData();
        CellInputParser.ApplyUserInput(c3, "0", preserveLeadingZeros: true);
        Assert.Equal(CellValueKind.Number, c3.ValueKind);
        Assert.Equal(0d, c3.NumericValue);

        var c4 = new CellData();
        CellInputParser.ApplyUserInput(c4, "12,500", preserveLeadingZeros: true);
        Assert.Equal(CellValueKind.Number, c4.ValueKind);
        Assert.Equal(12500d, c4.NumericValue);
        Assert.Equal("12,500", c4.DisplayValue);
    }

    [Fact]
    public void SheetStructuralOperations_ShiftCellsAndMergedRangesCorrectly()
    {
        var sheet = new SheetData { Name = "구조테스트" };
        SetInput(sheet, 1, 1, "B2");
        SetInput(sheet, 3, 2, "C4");
        sheet.MergeCells(2, 1, 3, 2);

        sheet.InsertRow(1);
        Assert.Null(sheet.GetCell(1, 1));
        Assert.Equal("B2", sheet.GetCell(2, 1)?.DisplayValue);
        Assert.Equal("C4", sheet.GetCell(4, 2)?.DisplayValue);
        Assert.Contains(new MergedRange(3, 4, 1, 2), sheet.MergedRanges);

        sheet.InsertColumn(1);
        Assert.Equal("B2", sheet.GetCell(2, 2)?.DisplayValue);
        Assert.Contains(new MergedRange(3, 4, 2, 3), sheet.MergedRanges);

        sheet.DeleteRow(1);
        Assert.Equal("B2", sheet.GetCell(1, 2)?.DisplayValue);
        Assert.Contains(new MergedRange(2, 3, 2, 3), sheet.MergedRanges);
    }

    [Fact]
    public void SortFindReplaceClipboardStatsAndUndoRedo_WorkEndToEnd()
    {
        var doc = WorkbookDocument.CreateNew();
        var s = doc.ActiveSheet;
        SetInput(s, 0, 0, "상품명");
        SetInput(s, 0, 1, "가격");
        SetInput(s, 1, 0, "키보드");
        SetInput(s, 1, 1, "50000");
        SetInput(s, 2, 0, "마우스");
        SetInput(s, 2, 1, "15000");
        SetInput(s, 3, 0, "모니터");
        SetInput(s, 3, 1, "200000");

        var undo = new UndoRedoManager();
        undo.CaptureBeforeChange(doc, "가격 오름차순 정렬");

        SpreadsheetOperations.SortSheetByColumn(s, 1, ascending: true, hasHeaderRow: true);
        Assert.Equal("상품명", s.GetCell(0, 0)?.DisplayValue); // header kept
        Assert.Equal("마우스", s.GetCell(1, 0)?.DisplayValue);
        Assert.Equal("키보드", s.GetCell(2, 0)?.DisplayValue);
        Assert.Equal("모니터", s.GetCell(3, 0)?.DisplayValue);

        // Selection stats
        var stats = SpreadsheetOperations.ComputeSelectionStats(s, new[] { (1, 1), (2, 1), (3, 1) });
        Assert.Equal(3, stats.NumericCount);
        Assert.Equal(265000d, stats.Sum);

        // Find & Replace
        var found = SpreadsheetOperations.FindAll(doc, new SearchOptions("마우스"));
        Assert.Single(found);
        Assert.Equal((1, 0), (found[0].Row, found[0].Col));

        int replaced = SpreadsheetOperations.ReplaceAll(doc, new SearchOptions("마우스"), "무선 마우스");
        Assert.Equal(1, replaced);
        Assert.Equal("무선 마우스", s.GetCell(1, 0)?.DisplayValue);

        // TSV clipboard round-trip
        string tsv = SpreadsheetOperations.SerializeRangeToTsv(s, 0, 0, 1, 1);
        var parsedTsv = SpreadsheetOperations.ParseTsv(tsv);
        Assert.Equal(2, parsedTsv.Count);
        Assert.Equal("무선 마우스", parsedTsv[1][0]);

        // Undo restores pre-sort order
        Assert.True(undo.Undo(doc));
        Assert.Equal("키보드", doc.ActiveSheet.GetCell(1, 0)?.DisplayValue);

        // Redo reapplies post-sort state
        Assert.True(undo.Redo(doc));
        Assert.Equal("무선 마우스", doc.ActiveSheet.GetCell(1, 0)?.DisplayValue);
    }

    [Fact]
    public void ColumnAddressConversion_HandlesSingleAndMultiLetterColumns()
    {
        Assert.Equal("A", SpreadsheetOperations.ColumnIndexToLetters(0));
        Assert.Equal("Z", SpreadsheetOperations.ColumnIndexToLetters(25));
        Assert.Equal("AA", SpreadsheetOperations.ColumnIndexToLetters(26));
        Assert.Equal("AZ", SpreadsheetOperations.ColumnIndexToLetters(51));
        Assert.Equal(0, SpreadsheetOperations.ColumnLettersToIndex("A"));
        Assert.Equal(26, SpreadsheetOperations.ColumnLettersToIndex("AA"));
        Assert.Equal(51, SpreadsheetOperations.ColumnLettersToIndex("AZ"));
    }
}
