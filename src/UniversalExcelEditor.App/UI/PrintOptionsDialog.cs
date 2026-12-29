using System;
using System.Drawing;
using System.Windows.Forms;
using UniversalExcelEditor.Core.Services;

namespace UniversalExcelEditor.App.UI;

public enum PrintOptionsDialogAction
{
    Cancel,
    ApplyOnly,
    Preview,
    Print
}

public sealed class PrintOptionsDialog : Form
{
    private readonly RadioButton _portraitRadio;
    private readonly RadioButton _landscapeRadio;
    private readonly RadioButton _allSheetRadio;
    private readonly RadioButton _selectionRadio;
    private readonly CheckBox _fitWidthCheck;
    private readonly CheckBox _repeatHeaderCheck;
    private readonly CheckBox _gridlinesCheck;
    private readonly CheckBox _rowColHeadersCheck;
    private readonly CheckBox _headerFooterCheck;

    public PrintSettingsData ResultSettings { get; private set; }
    public PrintOptionsDialogAction SelectedAction { get; private set; } = PrintOptionsDialogAction.Cancel;

    public event Action? PaperSetupRequested;

    public PrintOptionsDialog(PrintSettingsData currentSettings, bool hasMultiCellSelection)
    {
        ResultSettings = currentSettings.Clone();

        Text = "인쇄 및 페이지 설정";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        StartPosition = FormStartPosition.CenterParent;
        MaximizeBox = false;
        MinimizeBox = false;
        ClientSize = new Size(440, 382);
        Font = new Font("맑은 고딕", 9f);

        // 용지 방향 그룹
        var orientationGroup = new GroupBox
        {
            Text = "용지 방향",
            Left = 16,
            Top = 14,
            Width = 408,
            Height = 62
        };
        _portraitRadio = new RadioButton { Text = "세로 (Portrait)", Left = 18, Top = 26, Width = 140, Checked = !currentSettings.Landscape };
        _landscapeRadio = new RadioButton { Text = "가로 (Landscape)", Left = 180, Top = 26, Width = 160, Checked = currentSettings.Landscape };
        orientationGroup.Controls.AddRange(new Control[] { _portraitRadio, _landscapeRadio });

        // 인쇄 범위 그룹
        var rangeGroup = new GroupBox
        {
            Text = "인쇄 범위",
            Left = 16,
            Top = 86,
            Width = 408,
            Height = 62
        };
        _allSheetRadio = new RadioButton { Text = "현재 시트 전체 데이터", Left = 18, Top = 26, Width = 170, Checked = !currentSettings.SelectionOnly };
        _selectionRadio = new RadioButton
        {
            Text = hasMultiCellSelection ? "선택한 셀 영역만 인쇄" : "선택한 셀 영역만 인쇄 (현재 1셀)",
            Left = 196,
            Top = 26,
            Width = 204,
            Checked = currentSettings.SelectionOnly
        };
        rangeGroup.Controls.AddRange(new Control[] { _allSheetRadio, _selectionRadio });

        // 레이아웃 옵션 그룹
        var layoutGroup = new GroupBox
        {
            Text = "인쇄 레이아웃 옵션",
            Left = 16,
            Top = 158,
            Width = 408,
            Height = 164
        };
        _fitWidthCheck = new CheckBox
        {
            Text = "모든 열을 한 페이지 너비에 자동으로 맞추기 (권장)",
            Left = 18,
            Top = 26,
            Width = 374,
            Checked = currentSettings.FitAllColumnsOnOnePage
        };
        _repeatHeaderCheck = new CheckBox
        {
            Text = "매 페이지 상단에 1행(제목 행) 반복 인쇄",
            Left = 18,
            Top = 54,
            Width = 374,
            Checked = currentSettings.RepeatFirstRowHeader
        };
        _gridlinesCheck = new CheckBox
        {
            Text = "셀 눈금선(격자선) 함께 인쇄",
            Left = 18,
            Top = 82,
            Width = 374,
            Checked = currentSettings.PrintGridlines
        };
        _rowColHeadersCheck = new CheckBox
        {
            Text = "행/열 머리글(A, B, C / 1, 2, 3) 인쇄",
            Left = 18,
            Top = 110,
            Width = 374,
            Checked = currentSettings.PrintRowColHeaders
        };
        _headerFooterCheck = new CheckBox
        {
            Text = "상단 시트명 및 하단 페이지 번호(1 / N) 표시",
            Left = 18,
            Top = 136,
            Width = 374,
            Checked = currentSettings.PrintPageHeaderFooter
        };
        layoutGroup.Controls.AddRange(new Control[]
        {
            _fitWidthCheck, _repeatHeaderCheck, _gridlinesCheck, _rowColHeadersCheck, _headerFooterCheck
        });

        var paperSetupBtn = new Button
        {
            Text = "용지/여백...",
            Left = 16,
            Top = 336,
            Width = 94,
            Height = 32
        };
        paperSetupBtn.Click += (_, _) => PaperSetupRequested?.Invoke();

        var previewBtn = new Button
        {
            Text = "미리보기",
            Left = 148,
            Top = 336,
            Width = 86,
            Height = 32
        };
        previewBtn.Click += (_, _) => FinishWith(PrintOptionsDialogAction.Preview);

        var printBtn = new Button
        {
            Text = "인쇄...",
            Left = 240,
            Top = 336,
            Width = 88,
            Height = 32,
            BackColor = Color.FromArgb(33, 115, 70),
            ForeColor = Color.White,
            FlatStyle = FlatStyle.Flat
        };
        printBtn.FlatAppearance.BorderSize = 0;
        printBtn.Click += (_, _) => FinishWith(PrintOptionsDialogAction.Print);

        var closeBtn = new Button
        {
            Text = "닫기",
            Left = 334,
            Top = 336,
            Width = 90,
            Height = 32
        };
        closeBtn.Click += (_, _) => FinishWith(PrintOptionsDialogAction.ApplyOnly);

        Controls.AddRange(new Control[]
        {
            orientationGroup, rangeGroup, layoutGroup,
            paperSetupBtn, previewBtn, printBtn, closeBtn
        });

        AcceptButton = printBtn;
        CancelButton = closeBtn;
    }

    private void FinishWith(PrintOptionsDialogAction action)
    {
        ResultSettings = new PrintSettingsData
        {
            Landscape = _landscapeRadio.Checked,
            SelectionOnly = _selectionRadio.Checked,
            FitAllColumnsOnOnePage = _fitWidthCheck.Checked,
            RepeatFirstRowHeader = _repeatHeaderCheck.Checked,
            PrintGridlines = _gridlinesCheck.Checked,
            PrintRowColHeaders = _rowColHeadersCheck.Checked,
            PrintPageHeaderFooter = _headerFooterCheck.Checked
        };
        SelectedAction = action;
        DialogResult = action == PrintOptionsDialogAction.Cancel ? DialogResult.Cancel : DialogResult.OK;
        Close();
    }
}
