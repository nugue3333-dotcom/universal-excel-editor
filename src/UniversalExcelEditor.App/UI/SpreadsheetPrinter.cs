using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Printing;
using System.IO;
using System.Linq;
using System.Windows.Forms;
using UniversalExcelEditor.Core.Models;
using UniversalExcelEditor.Core.Services;
using ExcelBorderStyle = UniversalExcelEditor.Core.Models.CellBorderStyle;

namespace UniversalExcelEditor.App.UI;

public sealed class SpreadsheetPrinter : IDisposable
{
    private const float RowHeaderBaseWidth = 38f;
    private const float ColHeaderBaseHeight = 22f;
    private const float HeaderFooterHeight = 22f;

    private readonly PrintDocument _printDocument;
    private PrintSettingsData _settings = new();

    private WorkbookDocument _document = WorkbookDocument.CreateNew();
    private SheetData _sheet = new();
    private (int MinRow, int MaxRow, int MinCol, int MaxCol)? _selectionBounds;
    private PrintPlan? _currentPlan;
    private int _currentPageIndex;

    public PrintSettingsData Settings => _settings;

    public SpreadsheetPrinter()
    {
        _printDocument = new PrintDocument();
        _printDocument.DefaultPageSettings.Margins = new Margins(45, 45, 50, 50);
        _printDocument.BeginPrint += OnBeginPrint;
        _printDocument.PrintPage += OnPrintPage;
        _printDocument.EndPrint += OnEndPrint;
    }

    public void UpdateSettings(PrintSettingsData settings)
    {
        _settings = settings.Clone();
        _printDocument.DefaultPageSettings.Landscape = _settings.Landscape;
    }

    public void ShowNativePageSetup(IWin32Window owner)
    {
        try
        {
            using var dlg = new PageSetupDialog
            {
                Document = _printDocument,
                AllowMargins = true,
                AllowOrientation = true,
                AllowPaper = true,
                AllowPrinter = true,
                EnableMetric = true
            };
            if (dlg.ShowDialog(owner) == DialogResult.OK)
            {
                _settings.Landscape = _printDocument.DefaultPageSettings.Landscape;
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                $"프린터 용지 설정을 열 수 없습니다.\nWindows에 기본 프린터(예: Microsoft Print to PDF)가 설치되어 있는지 확인해 주세요.\n\n상세 오류: {ex.Message}",
                "페이지 설정 오류",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        }
    }

    public void ShowPrintPreview(
        IWin32Window owner,
        WorkbookDocument doc,
        (int MinRow, int MaxRow, int MinCol, int MaxCol) selectionBounds)
    {
        if (!PrepareContext(owner, doc, selectionBounds)) return;

        try
        {
            using var preview = new PrintPreviewDialog
            {
                Document = _printDocument,
                Text = $"인쇄 미리보기 - {_sheet.Name}",
                Width = 1040,
                Height = 760,
                StartPosition = FormStartPosition.CenterParent,
                UseAntiAlias = true
            };
            preview.ShowDialog(owner);
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                $"인쇄 미리보기를 표시할 수 없습니다.\n\n상세 오류: {ex.Message}",
                "인쇄 미리보기 오류",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
    }

    public bool ShowPrintDialog(
        IWin32Window owner,
        WorkbookDocument doc,
        (int MinRow, int MaxRow, int MinCol, int MaxCol) selectionBounds)
    {
        if (!PrepareContext(owner, doc, selectionBounds)) return false;

        try
        {
            using var dialog = new PrintDialog
            {
                Document = _printDocument,
                AllowSomePages = true,
                AllowSelection = false,
                UseEXDialog = true
            };

            if (dialog.ShowDialog(owner) == DialogResult.OK)
            {
                _printDocument.Print();
                return true;
            }
            return false;
        }
        catch (InvalidPrinterException)
        {
            MessageBox.Show(
                "설치된 프린터를 찾을 수 없습니다.\nWindows 설정에서 프린터 또는 'Microsoft Print to PDF'가 활성화되어 있는지 확인해 주세요.",
                "프린터 오류",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
            return false;
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                $"인쇄 중 오류가 발생했습니다.\n\n상세 오류: {ex.Message}",
                "인쇄 오류",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
            return false;
        }
    }

    private bool PrepareContext(
        IWin32Window owner,
        WorkbookDocument doc,
        (int MinRow, int MaxRow, int MinCol, int MaxCol) selectionBounds)
    {
        _document = doc;
        _sheet = doc.ActiveSheet;
        _selectionBounds = selectionBounds;
        _printDocument.DefaultPageSettings.Landscape = _settings.Landscape;

        string docTitle = string.IsNullOrWhiteSpace(doc.FilePath)
            ? $"만능 엑셀 편집기 - {_sheet.Name}"
            : $"{Path.GetFileName(doc.FilePath)} - {_sheet.Name}";
        _printDocument.DocumentName = docTitle;

        if (!_settings.SelectionOnly && _sheet.MaxUsedRow < 0 && _sheet.MergedRanges.Count == 0)
        {
            MessageBox.Show(
                "현재 시트에 인쇄할 데이터가 없습니다.",
                "인쇄 안내",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
            return false;
        }

        return true;
    }

    private void OnBeginPrint(object? sender, PrintEventArgs e)
    {
        _currentPlan = null;
        _currentPageIndex = 0;
    }

    private void OnEndPrint(object? sender, PrintEventArgs e)
    {
        _currentPlan = null;
        _currentPageIndex = 0;
    }

    private void OnPrintPage(object? sender, PrintPageEventArgs e)
    {
        if (e.Graphics is null)
        {
            e.HasMorePages = false;
            return;
        }

        var bounds = e.MarginBounds;
        if (_currentPlan is null)
        {
            _currentPlan = PrintLayoutCalculator.BuildPlan(
                _sheet,
                _settings,
                bounds.Width,
                bounds.Height,
                _selectionBounds);

            if (_printDocument.PrinterSettings.PrintRange == PrintRange.SomePages)
            {
                _currentPageIndex = Math.Max(0, _printDocument.PrinterSettings.FromPage - 1);
            }
            else
            {
                _currentPageIndex = 0;
            }
        }

        if (_currentPlan.Pages.Count == 0 || _currentPageIndex >= _currentPlan.Pages.Count)
        {
            e.HasMorePages = false;
            return;
        }

        var slice = _currentPlan.Pages[_currentPageIndex];
        RenderPage(e.Graphics, bounds, _currentPlan, slice);

        _currentPageIndex++;

        int maxPageExclusive = _currentPlan.Pages.Count;
        if (_printDocument.PrinterSettings.PrintRange == PrintRange.SomePages &&
            _printDocument.PrinterSettings.ToPage > 0)
        {
            maxPageExclusive = Math.Min(maxPageExclusive, _printDocument.PrinterSettings.ToPage);
        }

        e.HasMorePages = _currentPageIndex < maxPageExclusive;
    }

    private void RenderPage(Graphics g, Rectangle bounds, PrintPlan plan, PrintPageSlice slice)
    {
        float scale = slice.Scale;
        float topY = bounds.Top;
        float leftX = bounds.Left;

        using var metaFont = new Font("맑은 고딕", 8f, FontStyle.Regular);
        using var headerFont = new Font("맑은 고딕", Math.Max(6.5f, 8.5f * scale), FontStyle.Bold);
        using var metaBrush = new SolidBrush(Color.FromArgb(90, 95, 102));
        using var headerFill = new SolidBrush(Color.FromArgb(240, 243, 246));
        using var headerTextBrush = new SolidBrush(Color.FromArgb(45, 55, 65));
        using var gridPen = new Pen(Color.FromArgb(205, 212, 220), 0.75f);

        // Page Header & Footer
        if (_settings.PrintPageHeaderFooter)
        {
            string fileLabel = string.IsNullOrWhiteSpace(_document.FilePath)
                ? _sheet.Name
                : $"{Path.GetFileName(_document.FilePath)}  |  {_sheet.Name}";
            string dateLabel = DateTime.Now.ToString("yyyy-MM-dd HH:mm");

            var headerRect = new RectangleF(bounds.Left, bounds.Top, bounds.Width, HeaderFooterHeight);
            using var leftFmt = new StringFormat { Alignment = StringAlignment.Near, LineAlignment = StringAlignment.Center };
            using var rightFmt = new StringFormat { Alignment = StringAlignment.Far, LineAlignment = StringAlignment.Center };
            using var centerFmt = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };

            g.DrawString(fileLabel, metaFont, metaBrush, headerRect, leftFmt);
            g.DrawString(dateLabel, metaFont, metaBrush, headerRect, rightFmt);

            var footerRect = new RectangleF(bounds.Left, bounds.Bottom - HeaderFooterHeight, bounds.Width, HeaderFooterHeight);
            g.DrawString($"{slice.PageNumber} / {slice.TotalPages}", metaFont, metaBrush, footerRect, centerFmt);

            topY += HeaderFooterHeight + 2f;
        }

        float rowHeaderW = _settings.PrintRowColHeaders ? RowHeaderBaseWidth * Math.Max(0.75f, scale) : 0f;
        float colHeaderH = _settings.PrintRowColHeaders ? ColHeaderBaseHeight * Math.Max(0.75f, scale) : 0f;

        // Precompute column X positions & widths on this page
        var colX = new Dictionary<int, float>(slice.Columns.Count);
        var colW = new Dictionary<int, float>(slice.Columns.Count);
        float cursorX = leftX + rowHeaderW;
        foreach (int c in slice.Columns)
        {
            float w = plan.ColumnWidths[c] * scale;
            colX[c] = cursorX;
            colW[c] = w;
            cursorX += w;
        }

        // Precompute row Y positions & heights on this page
        var rowY = new List<float>(slice.Rows.Count);
        var rowH = new List<float>(slice.Rows.Count);
        float cursorY = topY + colHeaderH;
        foreach (int r in slice.Rows)
        {
            float h = plan.RowHeights[r] * scale;
            rowY.Add(cursorY);
            rowH.Add(h);
            cursorY += h;
        }

        // Draw optional column & row headers
        if (_settings.PrintRowColHeaders)
        {
            using var centerFmt = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };

            // Top-left corner
            var cornerRect = new RectangleF(leftX, topY, rowHeaderW, colHeaderH);
            g.FillRectangle(headerFill, cornerRect);
            g.DrawRectangle(gridPen, cornerRect.X, cornerRect.Y, cornerRect.Width, cornerRect.Height);

            foreach (int c in slice.Columns)
            {
                var rect = new RectangleF(colX[c], topY, colW[c], colHeaderH);
                g.FillRectangle(headerFill, rect);
                g.DrawRectangle(gridPen, rect.X, rect.Y, rect.Width, rect.Height);
                g.DrawString(SpreadsheetOperations.ColumnIndexToLetters(c), headerFont, headerTextBrush, rect, centerFmt);
            }

            for (int ri = 0; ri < slice.Rows.Count; ri++)
            {
                var rect = new RectangleF(leftX, rowY[ri], rowHeaderW, rowH[ri]);
                g.FillRectangle(headerFill, rect);
                g.DrawRectangle(gridPen, rect.X, rect.Y, rect.Width, rect.Height);
                g.DrawString((slice.Rows[ri] + 1).ToString(), headerFont, headerTextBrush, rect, centerFmt);
            }
        }

        // Track merged regions already rendered on this page
        var renderedMerges = new HashSet<MergedRange>();

        for (int ri = 0; ri < slice.Rows.Count; ri++)
        {
            int r = slice.Rows[ri];
            float y = rowY[ri];
            float h = rowH[ri];

            foreach (int c in slice.Columns)
            {
                float x = colX[c];
                float w = colW[c];

                var merged = _sheet.FindMergeContaining(r, c);
                if (merged.HasValue)
                {
                    var m = merged.Value;
                    if (!renderedMerges.Add(m))
                    {
                        continue; // Already painted as part of merged span
                    }

                    // Compute visible span of this merged block on the current page
                    float spanW = 0f;
                    foreach (int mc in slice.Columns.Where(colIdx => colIdx >= m.FirstCol && colIdx <= m.LastCol))
                    {
                        spanW += colW[mc];
                    }

                    float spanH = 0f;
                    for (int mri = ri; mri < slice.Rows.Count; mri++)
                    {
                        int mr = slice.Rows[mri];
                        if (mr >= m.FirstRow && mr <= m.LastRow)
                        {
                            spanH += rowH[mri];
                        }
                        else if (mr > m.LastRow)
                        {
                            break;
                        }
                    }

                    var topLeftCell = _sheet.GetCell(m.FirstRow, m.FirstCol);
                    var mergeRect = new RectangleF(x, y, Math.Max(w, spanW), Math.Max(h, spanH));
                    DrawCell(g, mergeRect, topLeftCell, scale, gridPen);
                    continue;
                }

                var cell = _sheet.GetCell(r, c);
                var cellRect = new RectangleF(x, y, w, h);
                DrawCell(g, cellRect, cell, scale, gridPen);
            }
        }
    }

    private void DrawCell(Graphics g, RectangleF rect, CellData? cell, float scale, Pen gridPen)
    {
        var style = cell?.Style ?? new CellStyleData();

        // Fill background
        if (!string.IsNullOrEmpty(style.FillColorHex) &&
            ExcelFileService.TryParseHexColor(style.FillColorHex, out byte br, out byte bg, out byte bb))
        {
            using var fillBrush = new SolidBrush(Color.FromArgb(br, bg, bb));
            g.FillRectangle(fillBrush, rect);
        }

        // Optional gridlines
        if (_settings.PrintGridlines)
        {
            g.DrawRectangle(gridPen, rect.X, rect.Y, rect.Width, rect.Height);
        }

        // Cell text
        string text = cell?.DisplayValue ?? string.Empty;
        if (!string.IsNullOrEmpty(text))
        {
            FontStyle fs = FontStyle.Regular;
            if (style.Bold) fs |= FontStyle.Bold;
            if (style.Italic) fs |= FontStyle.Italic;
            if (style.Underline) fs |= FontStyle.Underline;

            float fontSize = Math.Clamp(style.FontSize * scale, 5.5f, 48f);
            string fontName = string.IsNullOrWhiteSpace(style.FontName) ? "맑은 고딕" : style.FontName;

            Font font;
            try
            {
                font = new Font(fontName, fontSize, fs);
            }
            catch
            {
                font = new Font("맑은 고딕", fontSize, fs);
            }

            using (font)
            {
                Color textColor = Color.FromArgb(24, 24, 24);
                if (!string.IsNullOrEmpty(style.FontColorHex) &&
                    ExcelFileService.TryParseHexColor(style.FontColorHex, out byte fr, out byte fg, out byte fb))
                {
                    textColor = Color.FromArgb(fr, fg, fb);
                }

                using var textBrush = new SolidBrush(textColor);
                using var sf = BuildStringFormat(cell!, style);
                var paddedRect = new RectangleF(
                    rect.X + 3f,
                    rect.Y + 1f,
                    Math.Max(1f, rect.Width - 6f),
                    Math.Max(1f, rect.Height - 2f));

                g.DrawString(text, font, textBrush, paddedRect, sf);
            }
        }

        // Explicit Excel cell borders
        DrawBorder(g, style.BorderTop, rect.Left, rect.Top, rect.Right, rect.Top);
        DrawBorder(g, style.BorderBottom, rect.Left, rect.Bottom, rect.Right, rect.Bottom);
        DrawBorder(g, style.BorderLeft, rect.Left, rect.Top, rect.Left, rect.Bottom);
        DrawBorder(g, style.BorderRight, rect.Right, rect.Top, rect.Right, rect.Bottom);
    }

    private static StringFormat BuildStringFormat(CellData cell, CellStyleData style)
    {
        var horiz = style.HorizontalAlignment;
        if (horiz == CellHorizontalAlignment.General)
        {
            horiz = cell.ValueKind is CellValueKind.Number or CellValueKind.Date
                ? CellHorizontalAlignment.Right
                : CellHorizontalAlignment.Left;
        }

        var sf = new StringFormat
        {
            Alignment = horiz switch
            {
                CellHorizontalAlignment.Center => StringAlignment.Center,
                CellHorizontalAlignment.Right => StringAlignment.Far,
                _ => StringAlignment.Near
            },
            LineAlignment = style.VerticalAlignment switch
            {
                CellVerticalAlignment.Top => StringAlignment.Near,
                CellVerticalAlignment.Bottom => StringAlignment.Far,
                _ => StringAlignment.Center
            },
            Trimming = StringTrimming.EllipsisCharacter
        };

        if (!style.WrapText)
        {
            sf.FormatFlags |= StringFormatFlags.NoWrap;
        }

        return sf;
    }

    private static void DrawBorder(Graphics g, ExcelBorderStyle borderStyle, float x1, float y1, float x2, float y2)
    {
        if (borderStyle == ExcelBorderStyle.None) return;
        float width = borderStyle == ExcelBorderStyle.Medium ? 1.8f : 0.9f;
        using var pen = new Pen(Color.FromArgb(30, 30, 30), width);
        g.DrawLine(pen, x1, y1, x2, y2);
    }

    public void Dispose()
    {
        _printDocument.Dispose();
    }
}
