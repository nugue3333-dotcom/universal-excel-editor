using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using NPOI.HSSF.UserModel;
using NPOI.HSSF.Util;
using NPOI.SS.UserModel;
using NPOI.SS.Util;
using NPOI.XSSF.UserModel;
using UniversalExcelEditor.Core.Models;

namespace UniversalExcelEditor.Core.Services;

public sealed class ExcelFileService
{
    static ExcelFileService()
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
    }

    public static ExcelFileFormat DetectFormatFromExtension(string filePath)
    {
        string ext = Path.GetExtension(filePath).ToLowerInvariant();
        return ext switch
        {
            ".xls" => ExcelFileFormat.Xls,
            ".xlsm" => ExcelFileFormat.Xlsm,
            ".csv" => ExcelFileFormat.Csv,
            _ => ExcelFileFormat.Xlsx
        };
    }

    public WorkbookDocument Open(string filePath)
    {
        if (!File.Exists(filePath))
        {
            throw new FileNotFoundException($"파일을 찾을 수 없습니다: {filePath}", filePath);
        }

        string ext = Path.GetExtension(filePath).ToLowerInvariant();
        byte[] header = ReadHeaderBytes(filePath, 8);

        bool isOle2 = header.Length >= 4 &&
                      header[0] == 0xD0 && header[1] == 0xCF &&
                      header[2] == 0x11 && header[3] == 0xE0;

        bool isZip = header.Length >= 4 &&
                     header[0] == 0x50 && header[1] == 0x4B &&
                     header[2] == 0x03 && header[3] == 0x04;

        if (isOle2)
        {
            return OpenNpoiWorkbook(filePath, ExcelFileFormat.Xls);
        }

        if (isZip)
        {
            var fmt = ext == ".xlsm" ? ExcelFileFormat.Xlsm : ExcelFileFormat.Xlsx;
            return OpenNpoiWorkbook(filePath, fmt);
        }

        if (ext is ".csv" or ".tsv" or ".txt" || IsLikelyTextFile(header))
        {
            char delimiter = ext == ".tsv" ? '\t' : ',';
            return OpenCsv(filePath, delimiter);
        }

        throw new InvalidDataException(
            $"지원하지 않거나 손상된 파일 형식입니다 ({ext}).\n" +
            "지원 형식: .xlsx (Office 2007~365), .xls (Office 97~2003), .xlsm (매크로 통합문서), .csv");
    }

    public void Save(WorkbookDocument doc, string? targetPath = null, ExcelFileFormat? targetFormat = null)
    {
        string path = targetPath ?? doc.FilePath
            ?? throw new InvalidOperationException("저장할 파일 경로가 지정되지 않았습니다.");

        ExcelFileFormat format = targetFormat ?? DetectFormatFromExtension(path);

        string directory = Path.GetDirectoryName(path) ?? Environment.CurrentDirectory;
        if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
        {
            Directory.CreateDirectory(directory);
        }

        string tempPath = Path.Combine(directory, $".{Path.GetFileName(path)}.{Guid.NewGuid():N}.tmp");

        try
        {
            switch (format)
            {
                case ExcelFileFormat.Csv:
                    SaveCsv(doc, tempPath);
                    break;
                case ExcelFileFormat.Xls:
                    SaveHssfWorkbook(doc, tempPath);
                    break;
                case ExcelFileFormat.Xlsm:
                    SaveXlsmWorkbook(doc, path, tempPath);
                    break;
                case ExcelFileFormat.Xlsx:
                default:
                    SaveXssfWorkbook(doc, tempPath);
                    break;
            }

            File.Move(tempPath, path, overwrite: true);
            doc.FilePath = path;
            doc.Format = format;
            doc.IsDirty = false;
        }
        catch (IOException ioEx)
        {
            TryDeleteQuietly(tempPath);
            throw new IOException(
                "파일을 저장할 수 없습니다. 다른 프로그램(예: Microsoft Excel)에서 이 파일을 열고 있다면 닫은 뒤 다시 시도하거나 '다른 이름으로 저장'을 사용해 주세요.\n\n" +
                $"상세 오류: {ioEx.Message}", ioEx);
        }
        catch
        {
            TryDeleteQuietly(tempPath);
            throw;
        }
    }

    public void RecalculateFormulas(WorkbookDocument doc)
    {
        bool hasAnyFormula = doc.Sheets.Any(s => s.Cells.Values.Any(c => c.ValueKind == CellValueKind.Formula));
        if (!hasAnyFormula) return;

        using var wb = new XSSFWorkbook();
        WriteDocumentToWorkbook(doc, wb, includeStyles: false);
        var evaluator = wb.GetCreationHelper().CreateFormulaEvaluator();

        for (int s = 0; s < doc.Sheets.Count; s++)
        {
            var sheetDoc = doc.Sheets[s];
            var npoiSheet = wb.GetSheetAt(s);
            if (npoiSheet is null) continue;

            foreach (var kv in sheetDoc.Cells)
            {
                var cellDoc = kv.Value;
                if (cellDoc.ValueKind != CellValueKind.Formula) continue;

                var npoiCell = npoiSheet.GetRow(kv.Key.Row)?.GetCell(kv.Key.Col);
                if (npoiCell is null) continue;

                try
                {
                    var evaluated = evaluator.Evaluate(npoiCell);
                    ApplyEvaluatedFormulaValue(cellDoc, evaluated);
                }
                catch
                {
                    cellDoc.DisplayValue = "#ERROR!";
                    cellDoc.NumericValue = null;
                }
            }
        }
    }

    private WorkbookDocument OpenNpoiWorkbook(string filePath, ExcelFileFormat format)
    {
        // Open with FileShare.ReadWrite so users can inspect files even if Excel has them open!
        using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using IWorkbook workbook = format == ExcelFileFormat.Xls
            ? new HSSFWorkbook(fs)
            : new XSSFWorkbook(fs);

        var evaluator = workbook.GetCreationHelper().CreateFormulaEvaluator();
        var dataFormatter = new DataFormatter(CultureInfo.InvariantCulture);

        var doc = new WorkbookDocument
        {
            FilePath = filePath,
            Format = format,
            IsDirty = false,
            PreserveLeadingZeros = true
        };

        for (int s = 0; s < workbook.NumberOfSheets; s++)
        {
            var npoiSheet = workbook.GetSheetAt(s);
            if (npoiSheet is null) continue;

            var sheetDoc = new SheetData
            {
                Name = string.IsNullOrWhiteSpace(npoiSheet.SheetName) ? $"Sheet{s + 1}" : npoiSheet.SheetName
            };

            // Read merged regions
            for (int m = 0; m < npoiSheet.NumMergedRegions; m++)
            {
                var region = npoiSheet.GetMergedRegion(m);
                if (region is not null)
                {
                    sheetDoc.MergedRanges.Add(new MergedRange(
                        region.FirstRow, region.LastRow, region.FirstColumn, region.LastColumn));
                }
            }

            int maxColSeen = 0;
            for (int r = npoiSheet.FirstRowNum; r <= npoiSheet.LastRowNum; r++)
            {
                var npoiRow = npoiSheet.GetRow(r);
                if (npoiRow is null) continue;

                if (npoiRow.Height > 0 && npoiRow.Height != npoiSheet.DefaultRowHeight)
                {
                    sheetDoc.RowHeights[r] = npoiRow.HeightInPoints;
                }

                if (npoiRow.FirstCellNum < 0) continue;

                for (int c = npoiRow.FirstCellNum; c < npoiRow.LastCellNum; c++)
                {
                    var npoiCell = npoiRow.GetCell(c);
                    if (npoiCell is null) continue;

                    if (c > maxColSeen) maxColSeen = c;
                    var cellDoc = ReadCell(workbook, npoiCell, evaluator, dataFormatter);
                    if (!cellDoc.IsEffectivelyEmpty)
                    {
                        sheetDoc.Cells[(r, c)] = cellDoc;
                    }
                }
            }

            // Read explicit column widths up to max column
            int colsToInspect = Math.Max(maxColSeen + 1, 26);
            double defaultWidthChars = npoiSheet.DefaultColumnWidth;
            for (int c = 0; c < colsToInspect; c++)
            {
                double widthChars = npoiSheet.GetColumnWidth(c) / 256.0;
                if (widthChars > 0.5 && Math.Abs(widthChars - defaultWidthChars) > 0.4)
                {
                    sheetDoc.ColumnWidths[c] = Math.Round(widthChars, 2);
                }
            }

            sheetDoc.EnsureGridCapacity();
            doc.Sheets.Add(sheetDoc);
        }

        if (doc.Sheets.Count == 0)
        {
            var fallback = new SheetData { Name = "Sheet1" };
            fallback.EnsureGridCapacity();
            doc.Sheets.Add(fallback);
        }

        doc.ActiveSheetIndex = Math.Clamp(workbook.ActiveSheetIndex, 0, doc.Sheets.Count - 1);
        return doc;
    }

    private static CellData ReadCell(
        IWorkbook workbook,
        ICell npoiCell,
        IFormulaEvaluator evaluator,
        DataFormatter dataFormatter)
    {
        var cellDoc = new CellData
        {
            Style = ReadStyle(workbook, npoiCell.CellStyle)
        };

        switch (npoiCell.CellType)
        {
            case CellType.Blank:
                cellDoc.ValueKind = CellValueKind.Empty;
                break;

            case CellType.String:
                {
                    string text = npoiCell.StringCellValue ?? string.Empty;
                    cellDoc.ValueKind = CellValueKind.Text;
                    cellDoc.RawInput = text;
                    cellDoc.DisplayValue = text;
                    cellDoc.ForceText = string.Equals(cellDoc.Style.NumberFormat, "@", StringComparison.Ordinal) ||
                                        CellInputParser.ShouldPreserveAsText(text, preserveLeadingZeros: true);
                    break;
                }

            case CellType.Numeric:
                {
                    if (DateUtil.IsCellDateFormatted(npoiCell))
                    {
                        DateTime? dt = npoiCell.DateCellValue;
                        if (dt.HasValue)
                        {
                            cellDoc.ValueKind = CellValueKind.Date;
                            cellDoc.DateValue = dt.Value;
                            string formatted = dt.Value.TimeOfDay == TimeSpan.Zero
                                ? dt.Value.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture)
                                : dt.Value.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
                            cellDoc.RawInput = formatted;
                            cellDoc.DisplayValue = formatted;
                        }
                    }
                    else
                    {
                        double num = npoiCell.NumericCellValue;
                        cellDoc.ValueKind = CellValueKind.Number;
                        cellDoc.NumericValue = num;
                        cellDoc.RawInput = num.ToString("G15", CultureInfo.InvariantCulture);
                        string formatted = SafeFormatCell(dataFormatter, npoiCell);
                        cellDoc.DisplayValue = string.IsNullOrEmpty(formatted)
                            ? cellDoc.RawInput
                            : formatted;
                    }
                    break;
                }

            case CellType.Boolean:
                {
                    bool b = npoiCell.BooleanCellValue;
                    cellDoc.ValueKind = CellValueKind.Boolean;
                    cellDoc.BooleanValue = b;
                    cellDoc.RawInput = b ? "TRUE" : "FALSE";
                    cellDoc.DisplayValue = cellDoc.RawInput;
                    break;
                }

            case CellType.Formula:
                {
                    string formula = npoiCell.CellFormula ?? string.Empty;
                    cellDoc.ValueKind = CellValueKind.Formula;
                    cellDoc.Formula = formula;
                    cellDoc.RawInput = "=" + formula;
                    try
                    {
                        var eval = evaluator.Evaluate(npoiCell);
                        ApplyEvaluatedFormulaValue(cellDoc, eval);
                    }
                    catch
                    {
                        ReadCachedFormulaValue(npoiCell, cellDoc);
                    }
                    break;
                }

            case CellType.Error:
                {
                    cellDoc.ValueKind = CellValueKind.Error;
                    string err = FormulaError.ForInt(npoiCell.ErrorCellValue).String;
                    cellDoc.RawInput = err;
                    cellDoc.DisplayValue = err;
                    break;
                }
        }

        return cellDoc;
    }

    private static void ApplyEvaluatedFormulaValue(CellData cellDoc, CellValue? evaluated)
    {
        if (evaluated is null)
        {
            cellDoc.DisplayValue = string.Empty;
            cellDoc.NumericValue = null;
            return;
        }

        switch (evaluated.CellType)
        {
            case CellType.Numeric:
                cellDoc.NumericValue = evaluated.NumberValue;
                cellDoc.DisplayValue = CellInputParser.FormatNumericDisplay(
                    evaluated.NumberValue, cellDoc.Style.NumberFormat);
                break;
            case CellType.String:
                cellDoc.NumericValue = null;
                cellDoc.DisplayValue = evaluated.StringValue ?? string.Empty;
                break;
            case CellType.Boolean:
                cellDoc.NumericValue = null;
                cellDoc.BooleanValue = evaluated.BooleanValue;
                cellDoc.DisplayValue = evaluated.BooleanValue ? "TRUE" : "FALSE";
                break;
            case CellType.Error:
                cellDoc.NumericValue = null;
                cellDoc.DisplayValue = FormulaError.ForInt(evaluated.ErrorValue).String;
                break;
            default:
                cellDoc.NumericValue = null;
                cellDoc.DisplayValue = string.Empty;
                break;
        }
    }

    private static void ReadCachedFormulaValue(ICell npoiCell, CellData cellDoc)
    {
        try
        {
            switch (npoiCell.CachedFormulaResultType)
            {
                case CellType.Numeric:
                    cellDoc.NumericValue = npoiCell.NumericCellValue;
                    cellDoc.DisplayValue = CellInputParser.FormatNumericDisplay(
                        npoiCell.NumericCellValue, cellDoc.Style.NumberFormat);
                    break;
                case CellType.String:
                    cellDoc.DisplayValue = npoiCell.StringCellValue ?? string.Empty;
                    break;
                case CellType.Boolean:
                    cellDoc.DisplayValue = npoiCell.BooleanCellValue ? "TRUE" : "FALSE";
                    break;
                default:
                    cellDoc.DisplayValue = cellDoc.RawInput;
                    break;
            }
        }
        catch
        {
            cellDoc.DisplayValue = cellDoc.RawInput;
        }
    }

    private static string SafeFormatCell(DataFormatter formatter, ICell cell)
    {
        try
        {
            return formatter.FormatCellValue(cell);
        }
        catch
        {
            return cell.NumericCellValue.ToString("G15", CultureInfo.InvariantCulture);
        }
    }

    private static CellStyleData ReadStyle(IWorkbook workbook, ICellStyle? style)
    {
        var result = new CellStyleData();
        if (style is null) return result;

        var font = style.GetFont(workbook);
        if (font is not null)
        {
            if (!string.IsNullOrWhiteSpace(font.FontName))
            {
                result.FontName = font.FontName;
            }
            if (font.FontHeightInPoints > 0)
            {
                result.FontSize = (float)font.FontHeightInPoints;
            }
            result.Bold = font.IsBold;
            result.Italic = font.IsItalic;
            result.Underline = font.Underline != FontUnderlineType.None;
            result.FontColorHex = ExtractFontColorHex(workbook, font);
        }

        if (style.FillPattern == FillPattern.SolidForeground)
        {
            result.FillColorHex = ExtractFillColorHex(workbook, style);
        }

        result.HorizontalAlignment = style.Alignment switch
        {
            HorizontalAlignment.Left => CellHorizontalAlignment.Left,
            HorizontalAlignment.Center or HorizontalAlignment.CenterSelection => CellHorizontalAlignment.Center,
            HorizontalAlignment.Right => CellHorizontalAlignment.Right,
            _ => CellHorizontalAlignment.General
        };

        result.VerticalAlignment = style.VerticalAlignment switch
        {
            VerticalAlignment.Top => CellVerticalAlignment.Top,
            VerticalAlignment.Bottom => CellVerticalAlignment.Bottom,
            _ => CellVerticalAlignment.Center
        };

        result.WrapText = style.WrapText;

        string? fmt = style.GetDataFormatString();
        if (!string.IsNullOrWhiteSpace(fmt) && !string.Equals(fmt, "General", StringComparison.OrdinalIgnoreCase))
        {
            result.NumberFormat = fmt;
        }

        result.BorderTop = MapBorderFromNpoi(style.BorderTop);
        result.BorderBottom = MapBorderFromNpoi(style.BorderBottom);
        result.BorderLeft = MapBorderFromNpoi(style.BorderLeft);
        result.BorderRight = MapBorderFromNpoi(style.BorderRight);

        return result;
    }

    private static string? ExtractFontColorHex(IWorkbook workbook, IFont font)
    {
        if (font is XSSFFont xssfFont)
        {
            var xssfColor = xssfFont.GetXSSFColor();
            var hex = XssfColorToHex(xssfColor);
            if (!string.IsNullOrEmpty(hex) && !string.Equals(hex, "#000000", StringComparison.OrdinalIgnoreCase))
            {
                return hex;
            }
        }
        else if (workbook is HSSFWorkbook hssfWb)
        {
            if (font.Color != HSSFColor.Automatic.Index && font.Color != IndexedColors.Black.Index)
            {
                var hssfColor = hssfWb.GetCustomPalette().GetColor(font.Color);
                return HssfColorToHex(hssfColor);
            }
        }
        return null;
    }

    private static string? ExtractFillColorHex(IWorkbook workbook, ICellStyle style)
    {
        if (style is XSSFCellStyle xssfStyle)
        {
            var xssfColor = xssfStyle.FillForegroundXSSFColor;
            var hex = XssfColorToHex(xssfColor);
            if (!string.IsNullOrEmpty(hex))
            {
                return hex;
            }
            if (style.FillForegroundColor != IndexedColors.Automatic.Index &&
                style.FillForegroundColor != 64)
            {
                return IndexedColorToHex(style.FillForegroundColor);
            }
        }
        else if (workbook is HSSFWorkbook hssfWb)
        {
            if (style.FillForegroundColor != HSSFColor.Automatic.Index &&
                style.FillForegroundColor != 64)
            {
                var hssfColor = hssfWb.GetCustomPalette().GetColor(style.FillForegroundColor);
                return HssfColorToHex(hssfColor);
            }
        }
        return null;
    }

    private static string? XssfColorToHex(XSSFColor? color)
    {
        if (color is null) return null;
        try
        {
            byte[]? rgb = color.RGB;
            if (rgb is not null && rgb.Length >= 3)
            {
                int offset = rgb.Length == 4 ? 1 : 0;
                return $"#{rgb[offset]:X2}{rgb[offset + 1]:X2}{rgb[offset + 2]:X2}";
            }
            if (color.IsIndexed && color.Indexed > 0 && color.Indexed != 64)
            {
                return IndexedColorToHex(color.Indexed);
            }
        }
        catch
        {
            // Ignore malformed color records in third-party spreadsheets
        }
        return null;
    }

    private static string? HssfColorToHex(HSSFColor? color)
    {
        if (color is null) return null;
        byte[]? triplet = color.RGB;
        if (triplet is null || triplet.Length < 3) return null;
        return $"#{triplet[0]:X2}{triplet[1]:X2}{triplet[2]:X2}";
    }

    private static string? IndexedColorToHex(short indexed)
    {
        var map = HSSFColor.GetIndexHash();
        if (map.TryGetValue(indexed, out var hssfColor))
        {
            return HssfColorToHex(hssfColor);
        }
        return null;
    }

    private static CellBorderStyle MapBorderFromNpoi(BorderStyle border) => border switch
    {
        BorderStyle.None => CellBorderStyle.None,
        BorderStyle.Medium or BorderStyle.Thick or BorderStyle.Double => CellBorderStyle.Medium,
        _ => CellBorderStyle.Thin
    };

    private static BorderStyle MapBorderToNpoi(CellBorderStyle border) => border switch
    {
        CellBorderStyle.Thin => BorderStyle.Thin,
        CellBorderStyle.Medium => BorderStyle.Medium,
        _ => BorderStyle.None
    };

    private WorkbookDocument OpenCsv(string filePath, char delimiter)
    {
        var (content, encodingName) = CsvCodec.ReadTextWithAutoEncoding(filePath);
        var parsedRows = CsvCodec.Parse(content, delimiter);

        var doc = new WorkbookDocument
        {
            FilePath = filePath,
            Format = ExcelFileFormat.Csv,
            CsvEncodingName = encodingName,
            IsDirty = false,
            PreserveLeadingZeros = true
        };

        var sheet = new SheetData
        {
            Name = Path.GetFileNameWithoutExtension(filePath)
        };
        if (string.IsNullOrWhiteSpace(sheet.Name)) sheet.Name = "Sheet1";

        for (int r = 0; r < parsedRows.Count; r++)
        {
            var row = parsedRows[r];
            for (int c = 0; c < row.Count; c++)
            {
                string raw = row[c];
                if (string.IsNullOrEmpty(raw)) continue;
                var cell = new CellData();
                CellInputParser.ApplyUserInput(cell, raw, preserveLeadingZeros: true);
                sheet.Cells[(r, c)] = cell;
            }
        }

        sheet.EnsureGridCapacity();
        doc.Sheets.Add(sheet);
        return doc;
    }

    private static void SaveCsv(WorkbookDocument doc, string targetPath)
    {
        var sheet = doc.ActiveSheet;
        int maxRow = sheet.MaxUsedRow;
        int maxCol = sheet.MaxUsedCol;

        var rows = new List<IReadOnlyList<string>>();
        for (int r = 0; r <= maxRow; r++)
        {
            var rowValues = new List<string>(Math.Max(0, maxCol + 1));
            for (int c = 0; c <= maxCol; c++)
            {
                var cell = sheet.GetCell(r, c);
                rowValues.Add(cell?.DisplayValue ?? string.Empty);
            }
            rows.Add(rowValues);
        }

        string csvText = CsvCodec.Serialize(rows, ',');
        var encoding = CsvCodec.ResolveSaveEncoding(doc.CsvEncodingName);
        File.WriteAllText(targetPath, csvText, encoding);
    }

    private static void SaveXssfWorkbook(WorkbookDocument doc, string targetPath)
    {
        using var wb = new XSSFWorkbook();
        WriteDocumentToWorkbook(doc, wb, includeStyles: true);
        using var fs = new FileStream(targetPath, FileMode.Create, FileAccess.Write, FileShare.None);
        wb.Write(fs, leaveOpen: false);
    }

    private static void SaveXlsmWorkbook(WorkbookDocument doc, string originalPath, string targetPath)
    {
        // If saving back onto an existing .xlsm file, open the original package so VBA macros are preserved!
        if (File.Exists(originalPath) &&
            string.Equals(Path.GetExtension(originalPath), ".xlsm", StringComparison.OrdinalIgnoreCase))
        {
            byte[] originalBytes = File.ReadAllBytes(originalPath);
            using var ms = new MemoryStream(originalBytes);
            using var wb = new XSSFWorkbook(ms);

            // Replace sheets inside existing macro workbook while retaining workbook-level VBA parts
            while (wb.NumberOfSheets > 0)
            {
                wb.RemoveSheetAt(0);
            }

            WriteDocumentToWorkbook(doc, wb, includeStyles: true);
            using var fs = new FileStream(targetPath, FileMode.Create, FileAccess.Write, FileShare.None);
            wb.Write(fs, leaveOpen: false);
            return;
        }

        SaveXssfWorkbook(doc, targetPath);
    }

    private static void SaveHssfWorkbook(WorkbookDocument doc, string targetPath)
    {
        using var wb = new HSSFWorkbook();
        WriteDocumentToWorkbook(doc, wb, includeStyles: true);
        using var fs = new FileStream(targetPath, FileMode.Create, FileAccess.Write, FileShare.None);
        wb.Write(fs);
    }

    private static void WriteDocumentToWorkbook(WorkbookDocument doc, IWorkbook wb, bool includeStyles)
    {
        var styleCache = new Dictionary<CellStyleData, ICellStyle>();
        var dataFormat = wb.CreateDataFormat();
        var evaluator = wb.GetCreationHelper().CreateFormulaEvaluator();
        bool isHssf = wb is HSSFWorkbook;

        for (int s = 0; s < doc.Sheets.Count; s++)
        {
            var sheetDoc = doc.Sheets[s];
            string safeSheetName = SanitizeSheetName(sheetDoc.Name, s, wb);
            var npoiSheet = wb.CreateSheet(safeSheetName);

            var cellsByRow = sheetDoc.Cells
                .GroupBy(kv => kv.Key.Row)
                .OrderBy(g => g.Key);

            foreach (var rowGroup in cellsByRow)
            {
                int rowIndex = rowGroup.Key;
                if (isHssf && rowIndex > 65535) continue;

                var npoiRow = npoiSheet.CreateRow(rowIndex);
                if (sheetDoc.RowHeights.TryGetValue(rowIndex, out double ptHeight) && ptHeight > 0)
                {
                    npoiRow.HeightInPoints = (float)ptHeight;
                }

                foreach (var kv in rowGroup.OrderBy(x => x.Key.Col))
                {
                    int colIndex = kv.Key.Col;
                    if (isHssf && colIndex > 255) continue;

                    var cellDoc = kv.Value;
                    var npoiCell = npoiRow.CreateCell(colIndex);

                    WriteCellValue(npoiCell, cellDoc, doc.PreserveLeadingZeros);

                    if (includeStyles)
                    {
                        var effectiveStyle = cellDoc.Style;
                        if (cellDoc.ValueKind == CellValueKind.Text &&
                            (cellDoc.ForceText || CellInputParser.ShouldPreserveAsText(cellDoc.RawInput, doc.PreserveLeadingZeros)) &&
                            string.IsNullOrEmpty(effectiveStyle.NumberFormat))
                        {
                            effectiveStyle = effectiveStyle.Clone();
                            effectiveStyle.NumberFormat = "@";
                        }
                        else if (cellDoc.ValueKind == CellValueKind.Date &&
                                 string.IsNullOrEmpty(effectiveStyle.NumberFormat))
                        {
                            effectiveStyle = effectiveStyle.Clone();
                            effectiveStyle.NumberFormat = "yyyy-mm-dd";
                        }

                        if (!effectiveStyle.IsDefault)
                        {
                            npoiCell.CellStyle = GetOrCreateNpoiStyle(wb, dataFormat, styleCache, effectiveStyle);
                        }
                    }
                }
            }

            // Column widths
            foreach (var kv in sheetDoc.ColumnWidths)
            {
                if (isHssf && kv.Key > 255) continue;
                int npoiWidth = (int)Math.Clamp(Math.Round(kv.Value * 256.0), 256, 255 * 256);
                npoiSheet.SetColumnWidth(kv.Key, npoiWidth);
            }

            // Merged regions
            foreach (var merged in sheetDoc.MergedRanges)
            {
                if (isHssf && (merged.LastRow > 65535 || merged.LastCol > 255)) continue;
                if (merged.FirstRow <= merged.LastRow && merged.FirstCol <= merged.LastCol &&
                    (merged.FirstRow != merged.LastRow || merged.FirstCol != merged.LastCol))
                {
                    npoiSheet.AddMergedRegion(new CellRangeAddress(
                        merged.FirstRow, merged.LastRow, merged.FirstCol, merged.LastCol));
                }
            }
        }

        if (wb.NumberOfSheets > 0)
        {
            int activeIdx = Math.Clamp(doc.ActiveSheetIndex, 0, wb.NumberOfSheets - 1);
            wb.SetActiveSheet(activeIdx);
        }

        if (includeStyles)
        {
            try
            {
                // Populate cached formula results so older Excel viewers show values immediately
                evaluator.EvaluateAll();
            }
            catch
            {
                // Individual unimplemented/custom Excel functions should never block saving
            }
        }
    }

    private static void WriteCellValue(ICell npoiCell, CellData cellDoc, bool preserveLeadingZeros)
    {
        switch (cellDoc.ValueKind)
        {
            case CellValueKind.Empty:
                npoiCell.SetBlank();
                break;

            case CellValueKind.Number:
                if (cellDoc.NumericValue.HasValue)
                {
                    npoiCell.SetCellValue(cellDoc.NumericValue.Value);
                }
                else
                {
                    npoiCell.SetCellValue(cellDoc.RawInput);
                }
                break;

            case CellValueKind.Boolean:
                npoiCell.SetCellValue(cellDoc.BooleanValue ?? false);
                break;

            case CellValueKind.Date:
                if (cellDoc.DateValue.HasValue)
                {
                    npoiCell.SetCellValue(cellDoc.DateValue.Value);
                }
                else
                {
                    npoiCell.SetCellValue(cellDoc.RawInput);
                }
                break;

            case CellValueKind.Formula:
                if (!string.IsNullOrWhiteSpace(cellDoc.Formula))
                {
                    try
                    {
                        npoiCell.SetCellFormula(cellDoc.Formula);
                    }
                    catch
                    {
                        npoiCell.SetCellValue(cellDoc.RawInput);
                    }
                }
                break;

            case CellValueKind.Text:
            case CellValueKind.Error:
            default:
                npoiCell.SetCellValue(cellDoc.RawInput ?? string.Empty);
                break;
        }
    }

    private static ICellStyle GetOrCreateNpoiStyle(
        IWorkbook wb,
        IDataFormat dataFormat,
        Dictionary<CellStyleData, ICellStyle> cache,
        CellStyleData styleData)
    {
        if (cache.TryGetValue(styleData, out var cached))
        {
            return cached;
        }

        var npoiStyle = wb.CreateCellStyle();
        var font = wb.CreateFont();
        font.FontName = string.IsNullOrWhiteSpace(styleData.FontName) ? "맑은 고딕" : styleData.FontName;
        font.FontHeightInPoints = Math.Clamp(styleData.FontSize, 6f, 72f);
        font.IsBold = styleData.Bold;
        font.IsItalic = styleData.Italic;
        font.Underline = styleData.Underline ? FontUnderlineType.Single : FontUnderlineType.None;

        if (!string.IsNullOrWhiteSpace(styleData.FontColorHex) && TryParseHexColor(styleData.FontColorHex, out byte fr, out byte fg, out byte fb))
        {
            if (font is XSSFFont xssfFont)
            {
                xssfFont.SetColor(new XSSFColor(new[] { fr, fg, fb }));
            }
            else if (wb is HSSFWorkbook hssfWb)
            {
                var palette = hssfWb.GetCustomPalette();
                var match = palette.FindSimilarColor(fr, fg, fb);
                if (match is not null) font.Color = match.Indexed;
            }
        }
        npoiStyle.SetFont(font);

        if (!string.IsNullOrWhiteSpace(styleData.FillColorHex) && TryParseHexColor(styleData.FillColorHex, out byte br, out byte bg, out byte bb))
        {
            npoiStyle.FillPattern = FillPattern.SolidForeground;
            if (npoiStyle is XSSFCellStyle xssfStyle)
            {
                xssfStyle.SetFillForegroundColor(new XSSFColor(new[] { br, bg, bb }));
            }
            else if (wb is HSSFWorkbook hssfWb)
            {
                var palette = hssfWb.GetCustomPalette();
                var match = palette.FindSimilarColor(br, bg, bb);
                if (match is not null) npoiStyle.FillForegroundColor = match.Indexed;
            }
        }

        npoiStyle.Alignment = styleData.HorizontalAlignment switch
        {
            CellHorizontalAlignment.Left => HorizontalAlignment.Left,
            CellHorizontalAlignment.Center => HorizontalAlignment.Center,
            CellHorizontalAlignment.Right => HorizontalAlignment.Right,
            _ => HorizontalAlignment.General
        };

        npoiStyle.VerticalAlignment = styleData.VerticalAlignment switch
        {
            CellVerticalAlignment.Top => VerticalAlignment.Top,
            CellVerticalAlignment.Bottom => VerticalAlignment.Bottom,
            _ => VerticalAlignment.Center
        };

        npoiStyle.WrapText = styleData.WrapText;

        if (!string.IsNullOrWhiteSpace(styleData.NumberFormat))
        {
            npoiStyle.DataFormat = dataFormat.GetFormat(styleData.NumberFormat);
        }

        npoiStyle.BorderTop = MapBorderToNpoi(styleData.BorderTop);
        npoiStyle.BorderBottom = MapBorderToNpoi(styleData.BorderBottom);
        npoiStyle.BorderLeft = MapBorderToNpoi(styleData.BorderLeft);
        npoiStyle.BorderRight = MapBorderToNpoi(styleData.BorderRight);

        cache[styleData.Clone()] = npoiStyle;
        return npoiStyle;
    }

    private static string SanitizeSheetName(string? name, int index, IWorkbook wb)
    {
        string cleaned = string.IsNullOrWhiteSpace(name) ? $"Sheet{index + 1}" : name.Trim();
        foreach (char bad in new[] { '\\', '/', '?', '*', '[', ']', ':' })
        {
            cleaned = cleaned.Replace(bad, '_');
        }
        if (cleaned.Length > 31) cleaned = cleaned[..31];
        if (string.IsNullOrWhiteSpace(cleaned)) cleaned = $"Sheet{index + 1}";

        string unique = cleaned;
        int suffix = 1;
        while (wb.GetSheet(unique) is not null)
        {
            string tag = $"_{suffix++}";
            unique = cleaned[..Math.Min(cleaned.Length, 31 - tag.Length)] + tag;
        }
        return unique;
    }

    public static bool TryParseHexColor(string? hex, out byte r, out byte g, out byte b)
    {
        r = g = b = 0;
        if (string.IsNullOrWhiteSpace(hex)) return false;
        string s = hex.Trim().TrimStart('#');
        if (s.Length == 8) s = s[2..]; // ARGB -> RGB
        if (s.Length != 6) return false;
        return byte.TryParse(s[0..2], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out r)
            && byte.TryParse(s[2..4], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out g)
            && byte.TryParse(s[4..6], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out b);
    }

    private static byte[] ReadHeaderBytes(string filePath, int maxLength)
    {
        using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        byte[] buffer = new byte[Math.Min(maxLength, fs.Length)];
        int read = fs.Read(buffer, 0, buffer.Length);
        if (read < buffer.Length) Array.Resize(ref buffer, read);
        return buffer;
    }

    private static bool IsLikelyTextFile(byte[] header)
    {
        if (header.Length == 0) return true;
        foreach (byte b in header)
        {
            if (b == 0x00) return false;
        }
        return true;
    }

    private static void TryDeleteQuietly(string path)
    {
        try
        {
            if (File.Exists(path)) File.Delete(path);
        }
        catch
        {
            // Ignore cleanup failure
        }
    }
}
