using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using UniversalExcelEditor.Core.Models;
using UniversalExcelEditor.Core.Services;
using ExcelBorderStyle = UniversalExcelEditor.Core.Models.CellBorderStyle;

namespace UniversalExcelEditor.App.UI;

public sealed class SpreadsheetGrid : DataGridView
{
    private SheetData _sheet = new();
    private bool _isBinding;
    private readonly Dictionary<(string FontName, float Size, FontStyle Style), Font> _fontCache = new();
    private readonly Dictionary<string, Color> _colorCache = new(StringComparer.OrdinalIgnoreCase);

    public event Action<int, int, string>? CellValueCommitted;
    public event Action? SheetMetricsChanged;

    public SheetData BoundSheet => _sheet;

    public SpreadsheetGrid()
    {
        DoubleBuffered = true;
        VirtualMode = true;
        AllowUserToAddRows = false;
        AllowUserToDeleteRows = false;
        AllowUserToOrderColumns = false;
        AllowUserToResizeColumns = true;
        AllowUserToResizeRows = true;
        ClipboardCopyMode = DataGridViewClipboardCopyMode.Disable; // Handled manually for full TSV support
        EditMode = DataGridViewEditMode.EditOnKeystrokeOrF2;
        SelectionMode = DataGridViewSelectionMode.CellSelect;
        MultiSelect = true;
        AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.None;
        RowHeadersWidth = 54;
        ColumnHeadersHeight = 26;
        ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.DisableResizing;
        BackgroundColor = Color.FromArgb(245, 247, 249);
        GridColor = Color.FromArgb(217, 222, 228);
        BorderStyle = BorderStyle.None;
        EnableHeadersVisualStyles = false;

        DefaultCellStyle = new DataGridViewCellStyle
        {
            Font = new Font("맑은 고딕", 10f),
            BackColor = Color.White,
            ForeColor = Color.FromArgb(24, 24, 24),
            SelectionBackColor = Color.FromArgb(215, 236, 223),
            SelectionForeColor = Color.FromArgb(15, 23, 20),
            Alignment = DataGridViewContentAlignment.MiddleLeft
        };

        ColumnHeadersDefaultCellStyle = new DataGridViewCellStyle
        {
            BackColor = Color.FromArgb(240, 243, 246),
            ForeColor = Color.FromArgb(55, 65, 81),
            Font = new Font("맑은 고딕", 9f, FontStyle.Bold),
            Alignment = DataGridViewContentAlignment.MiddleCenter,
            SelectionBackColor = Color.FromArgb(211, 233, 220),
            SelectionForeColor = Color.FromArgb(20, 83, 45)
        };

        RowHeadersDefaultCellStyle = new DataGridViewCellStyle
        {
            BackColor = Color.FromArgb(240, 243, 246),
            ForeColor = Color.FromArgb(75, 85, 99),
            Font = new Font("맑은 고딕", 8.5f),
            Alignment = DataGridViewContentAlignment.MiddleRight,
            SelectionBackColor = Color.FromArgb(211, 233, 220),
            SelectionForeColor = Color.FromArgb(20, 83, 45)
        };

        RowTemplate.Height = 24;

        CellValueNeeded += OnCellValueNeeded;
        CellValuePushed += OnCellValuePushed;
        CellFormatting += OnCellFormatting;
        CellPainting += OnCellPainting;
        RowPostPaint += OnRowPostPaint;
        EditingControlShowing += OnEditingControlShowing;
        ColumnWidthChanged += OnColumnWidthChanged;
        RowHeightChanged += OnRowHeightChanged;
    }

    public void BindSheet(SheetData sheet)
    {
        _isBinding = true;
        try
        {
            if (IsCurrentCellInEditMode)
            {
                EndEdit();
            }

            _sheet = sheet;
            _sheet.EnsureGridCapacity();

            SuspendLayout();
            Rows.Clear();
            Columns.Clear();

            int colCount = Math.Max(26, _sheet.DisplayColumnCount);
            var columns = new DataGridViewTextBoxColumn[colCount];
            for (int c = 0; c < colCount; c++)
            {
                int pixelWidth = 100;
                if (_sheet.ColumnWidths.TryGetValue(c, out double charWidth))
                {
                    pixelWidth = (int)Math.Clamp(Math.Round(charWidth * 8.2 + 12), 28, 700);
                }

                columns[c] = new DataGridViewTextBoxColumn
                {
                    Name = $"C{c}",
                    HeaderText = SpreadsheetOperations.ColumnIndexToLetters(c),
                    Width = pixelWidth,
                    SortMode = DataGridViewColumnSortMode.NotSortable
                };
            }
            Columns.AddRange(columns);

            RowCount = Math.Max(100, _sheet.DisplayRowCount);

            foreach (var kv in _sheet.RowHeights)
            {
                if (kv.Key >= 0 && kv.Key < RowCount)
                {
                    int pxHeight = (int)Math.Clamp(Math.Round(kv.Value * 1.35), 18, 300);
                    Rows[kv.Key].Height = pxHeight;
                }
            }

            if (RowCount > 0 && ColumnCount > 0)
            {
                CurrentCell = this[0, 0];
            }
        }
        finally
        {
            ResumeLayout();
            _isBinding = false;
            Invalidate();
        }
    }

    public void RefreshVisuals()
    {
        Invalidate();
    }

    public (int MinRow, int MaxRow, int MinCol, int MaxCol) GetSelectionBounds()
    {
        if (SelectedCells.Count == 0)
        {
            if (CurrentCell is not null)
            {
                return (CurrentCell.RowIndex, CurrentCell.RowIndex, CurrentCell.ColumnIndex, CurrentCell.ColumnIndex);
            }
            return (0, 0, 0, 0);
        }

        int minR = int.MaxValue, maxR = int.MinValue;
        int minC = int.MaxValue, maxC = int.MinValue;
        foreach (DataGridViewCell cell in SelectedCells)
        {
            if (cell.RowIndex < minR) minR = cell.RowIndex;
            if (cell.RowIndex > maxR) maxR = cell.RowIndex;
            if (cell.ColumnIndex < minC) minC = cell.ColumnIndex;
            if (cell.ColumnIndex > maxC) maxC = cell.ColumnIndex;
        }
        return (minR, maxR, minC, maxC);
    }

    public List<(int Row, int Col)> GetSelectedCoordinates()
    {
        if (SelectedCells.Count == 0 && CurrentCell is not null)
        {
            return new List<(int, int)> { (CurrentCell.RowIndex, CurrentCell.ColumnIndex) };
        }

        var list = new List<(int, int)>(SelectedCells.Count);
        foreach (DataGridViewCell cell in SelectedCells)
        {
            list.Add((cell.RowIndex, cell.ColumnIndex));
        }
        list.Sort((a, b) => a.Item1 != b.Item1 ? a.Item1.CompareTo(b.Item1) : a.Item2.CompareTo(b.Item2));
        return list;
    }

    public void SelectCell(int row, int col)
    {
        if (row < 0 || col < 0) return;
        if (row >= RowCount)
        {
            _sheet.DisplayRowCount = row + 20;
            RowCount = _sheet.DisplayRowCount;
        }
        if (col >= ColumnCount)
        {
            int oldCount = ColumnCount;
            _sheet.DisplayColumnCount = col + 6;
            for (int c = oldCount; c < _sheet.DisplayColumnCount; c++)
            {
                Columns.Add(new DataGridViewTextBoxColumn
                {
                    Name = $"C{c}",
                    HeaderText = SpreadsheetOperations.ColumnIndexToLetters(c),
                    Width = 100,
                    SortMode = DataGridViewColumnSortMode.NotSortable
                });
            }
        }

        ClearSelection();
        CurrentCell = this[col, row];
        this[col, row].Selected = true;
        FirstDisplayedScrollingRowIndex = Math.Max(0, row - 3);
        FirstDisplayedScrollingColumnIndex = Math.Max(0, col - 2);
    }

    public void AutoFitColumn(int colIndex)
    {
        if (colIndex < 0 || colIndex >= ColumnCount) return;

        int maxPixelWidth = 64;
        using var g = CreateGraphics();
        foreach (var kv in _sheet.Cells.Where(kv => kv.Key.Col == colIndex))
        {
            string text = kv.Value.DisplayValue;
            if (string.IsNullOrEmpty(text)) continue;

            var font = GetCachedFont(kv.Value.Style);
            string longestLine = text.Split('\n').OrderByDescending(l => l.Length).FirstOrDefault() ?? text;
            var measured = TextRenderer.MeasureText(g, longestLine, font);
            int needed = measured.Width + 20;
            if (needed > maxPixelWidth) maxPixelWidth = needed;
        }

        int clamped = Math.Clamp(maxPixelWidth, 64, 520);
        Columns[colIndex].Width = clamped;
        _sheet.ColumnWidths[colIndex] = Math.Round((clamped - 12) / 8.2, 2);
        SheetMetricsChanged?.Invoke();
    }

    private void OnCellValueNeeded(object? sender, DataGridViewCellValueEventArgs e)
    {
        var merged = _sheet.FindMergeContaining(e.RowIndex, e.ColumnIndex);
        if (merged.HasValue && !merged.Value.IsTopLeft(e.RowIndex, e.ColumnIndex))
        {
            e.Value = string.Empty;
            return;
        }

        var cell = _sheet.GetCell(e.RowIndex, e.ColumnIndex);
        e.Value = cell?.DisplayValue ?? string.Empty;
    }

    private void OnCellValuePushed(object? sender, DataGridViewCellValueEventArgs e)
    {
        if (_isBinding) return;
        string newValue = e.Value?.ToString() ?? string.Empty;
        CellValueCommitted?.Invoke(e.RowIndex, e.ColumnIndex, newValue);
    }

    private void OnEditingControlShowing(object? sender, DataGridViewEditingControlShowingEventArgs e)
    {
        if (e.Control is TextBox tb && CurrentCell is not null)
        {
            var cell = _sheet.GetCell(CurrentCell.RowIndex, CurrentCell.ColumnIndex);
            if (cell is not null)
            {
                // Show raw formula/value when editing (just like Microsoft Excel)
                tb.Text = cell.RawInput;
                tb.SelectionStart = tb.Text.Length;
            }
        }
    }

    private void OnCellFormatting(object? sender, DataGridViewCellFormattingEventArgs e)
    {
        if (e.RowIndex < 0 || e.ColumnIndex < 0) return;

        var merged = _sheet.FindMergeContaining(e.RowIndex, e.ColumnIndex);
        int styleRow = merged.HasValue ? merged.Value.FirstRow : e.RowIndex;
        int styleCol = merged.HasValue ? merged.Value.FirstCol : e.ColumnIndex;

        var cell = _sheet.GetCell(styleRow, styleCol);
        if (cell is null) return;

        var style = cell.Style;
        e.CellStyle ??= new DataGridViewCellStyle();
        e.CellStyle.Font = GetCachedFont(style);

        if (!string.IsNullOrEmpty(style.FontColorHex) && TryGetCachedColor(style.FontColorHex, out var fg))
        {
            e.CellStyle.ForeColor = fg;
        }

        if (!string.IsNullOrEmpty(style.FillColorHex) && TryGetCachedColor(style.FillColorHex, out var bg))
        {
            e.CellStyle.BackColor = bg;
        }

        e.CellStyle.WrapMode = style.WrapText ? DataGridViewTriState.True : DataGridViewTriState.False;
        e.CellStyle.Alignment = ResolveAlignment(cell);
    }

    private void OnCellPainting(object? sender, DataGridViewCellPaintingEventArgs e)
    {
        if (e.RowIndex < 0 || e.ColumnIndex < 0) return;

        var merged = _sheet.FindMergeContaining(e.RowIndex, e.ColumnIndex);
        var cell = _sheet.GetCell(e.RowIndex, e.ColumnIndex);

        bool hasCustomBorders = cell is not null &&
            (cell.Style.BorderTop != ExcelBorderStyle.None ||
             cell.Style.BorderBottom != ExcelBorderStyle.None ||
             cell.Style.BorderLeft != ExcelBorderStyle.None ||
             cell.Style.BorderRight != ExcelBorderStyle.None);

        if (!merged.HasValue && !hasCustomBorders) return;

        var paintParts = DataGridViewPaintParts.Background |
                         DataGridViewPaintParts.SelectionBackground |
                         DataGridViewPaintParts.ContentForeground |
                         DataGridViewPaintParts.Border;

        e.Paint(e.ClipBounds, paintParts);

        // Clean inner borders for merged ranges
        if (merged.HasValue && e.Graphics is not null)
        {
            var m = merged.Value;
            Color fillColor = e.State.HasFlag(DataGridViewElementStates.Selected)
                ? e.CellStyle!.SelectionBackColor
                : e.CellStyle!.BackColor;

            using var hidePen = new Pen(fillColor, 1);
            if (e.ColumnIndex < m.LastCol)
            {
                e.Graphics.DrawLine(hidePen, e.CellBounds.Right - 1, e.CellBounds.Top, e.CellBounds.Right - 1, e.CellBounds.Bottom - 1);
            }
            if (e.RowIndex < m.LastRow)
            {
                e.Graphics.DrawLine(hidePen, e.CellBounds.Left, e.CellBounds.Bottom - 1, e.CellBounds.Right - 1, e.CellBounds.Bottom - 1);
            }
        }

        // Draw explicit Excel cell borders
        if (hasCustomBorders && cell is not null && e.Graphics is not null)
        {
            DrawBorderEdge(e.Graphics, cell.Style.BorderTop, e.CellBounds.Left, e.CellBounds.Top, e.CellBounds.Right - 1, e.CellBounds.Top);
            DrawBorderEdge(e.Graphics, cell.Style.BorderBottom, e.CellBounds.Left, e.CellBounds.Bottom - 1, e.CellBounds.Right - 1, e.CellBounds.Bottom - 1);
            DrawBorderEdge(e.Graphics, cell.Style.BorderLeft, e.CellBounds.Left, e.CellBounds.Top, e.CellBounds.Left, e.CellBounds.Bottom - 1);
            DrawBorderEdge(e.Graphics, cell.Style.BorderRight, e.CellBounds.Right - 1, e.CellBounds.Top, e.CellBounds.Right - 1, e.CellBounds.Bottom - 1);
        }

        e.Handled = true;
    }

    private static void DrawBorderEdge(Graphics g, ExcelBorderStyle borderStyle, int x1, int y1, int x2, int y2)
    {
        if (borderStyle == ExcelBorderStyle.None) return;
        float width = borderStyle == ExcelBorderStyle.Medium ? 2f : 1f;
        using var pen = new Pen(Color.FromArgb(40, 40, 40), width);
        g.DrawLine(pen, x1, y1, x2, y2);
    }

    private void OnRowPostPaint(object? sender, DataGridViewRowPostPaintEventArgs e)
    {
        string rowNumber = (e.RowIndex + 1).ToString();
        var headerBounds = new Rectangle(
            e.RowBounds.Left,
            e.RowBounds.Top,
            RowHeadersWidth - 6,
            e.RowBounds.Height);

        TextRenderer.DrawText(
            e.Graphics,
            rowNumber,
            RowHeadersDefaultCellStyle.Font,
            headerBounds,
            RowHeadersDefaultCellStyle.ForeColor,
            TextFormatFlags.Right | TextFormatFlags.VerticalCenter);
    }

    private void OnColumnWidthChanged(object? sender, DataGridViewColumnEventArgs e)
    {
        if (_isBinding || e.Column.Index < 0) return;
        double charWidth = Math.Max(2.0, Math.Round((e.Column.Width - 12) / 8.2, 2));
        _sheet.ColumnWidths[e.Column.Index] = charWidth;
        SheetMetricsChanged?.Invoke();
    }

    private void OnRowHeightChanged(object? sender, DataGridViewRowEventArgs e)
    {
        if (_isBinding || e.Row.Index < 0) return;
        double ptHeight = Math.Max(10.0, Math.Round(e.Row.Height / 1.35, 1));
        _sheet.RowHeights[e.Row.Index] = ptHeight;
        SheetMetricsChanged?.Invoke();
    }

    private static DataGridViewContentAlignment ResolveAlignment(CellData cell)
    {
        var horiz = cell.Style.HorizontalAlignment;
        if (horiz == CellHorizontalAlignment.General)
        {
            horiz = cell.ValueKind is CellValueKind.Number or CellValueKind.Date
                ? CellHorizontalAlignment.Right
                : CellHorizontalAlignment.Left;
        }

        return (cell.Style.VerticalAlignment, horiz) switch
        {
            (CellVerticalAlignment.Top, CellHorizontalAlignment.Left) => DataGridViewContentAlignment.TopLeft,
            (CellVerticalAlignment.Top, CellHorizontalAlignment.Center) => DataGridViewContentAlignment.TopCenter,
            (CellVerticalAlignment.Top, CellHorizontalAlignment.Right) => DataGridViewContentAlignment.TopRight,
            (CellVerticalAlignment.Bottom, CellHorizontalAlignment.Left) => DataGridViewContentAlignment.BottomLeft,
            (CellVerticalAlignment.Bottom, CellHorizontalAlignment.Center) => DataGridViewContentAlignment.BottomCenter,
            (CellVerticalAlignment.Bottom, CellHorizontalAlignment.Right) => DataGridViewContentAlignment.BottomRight,
            (_, CellHorizontalAlignment.Center) => DataGridViewContentAlignment.MiddleCenter,
            (_, CellHorizontalAlignment.Right) => DataGridViewContentAlignment.MiddleRight,
            _ => DataGridViewContentAlignment.MiddleLeft
        };
    }

    private Font GetCachedFont(CellStyleData style)
    {
        FontStyle fs = FontStyle.Regular;
        if (style.Bold) fs |= FontStyle.Bold;
        if (style.Italic) fs |= FontStyle.Italic;
        if (style.Underline) fs |= FontStyle.Underline;

        string name = string.IsNullOrWhiteSpace(style.FontName) ? "맑은 고딕" : style.FontName;
        float size = Math.Clamp(style.FontSize, 6f, 48f);
        var key = (name, size, fs);

        if (!_fontCache.TryGetValue(key, out var font))
        {
            try
            {
                font = new Font(name, size, fs);
            }
            catch
            {
                font = new Font("맑은 고딕", size, fs);
            }
            _fontCache[key] = font;
        }
        return font;
    }

    private bool TryGetCachedColor(string hex, out Color color)
    {
        if (_colorCache.TryGetValue(hex, out color)) return true;
        if (ExcelFileService.TryParseHexColor(hex, out byte r, out byte g, out byte b))
        {
            color = Color.FromArgb(r, g, b);
            _colorCache[hex] = color;
            return true;
        }
        color = Color.Empty;
        return false;
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            foreach (var font in _fontCache.Values)
            {
                font.Dispose();
            }
            _fontCache.Clear();
        }
        base.Dispose(disposing);
    }
}
