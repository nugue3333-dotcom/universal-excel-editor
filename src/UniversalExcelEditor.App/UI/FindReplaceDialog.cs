using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using UniversalExcelEditor.Core.Services;

namespace UniversalExcelEditor.App.UI;

public sealed class FindReplaceDialog : Form
{
    private readonly TextBox _findBox;
    private readonly TextBox _replaceBox;
    private readonly CheckBox _matchCaseCheck;
    private readonly CheckBox _wholeCellCheck;
    private readonly CheckBox _allSheetsCheck;
    private readonly CheckBox _searchFormulasCheck;
    private readonly Label _statusLabel;

    public event Action<SearchOptions, bool>? FindRequested;
    public event Action<SearchOptions, string>? ReplaceCurrentRequested;
    public event Action<SearchOptions, string>? ReplaceAllRequested;

    public FindReplaceDialog(bool focusReplace = false)
    {
        Text = "찾기 및 바꾸기";
        FormBorderStyle = FormBorderStyle.FixedToolWindow;
        StartPosition = FormStartPosition.CenterParent;
        ShowInTaskbar = false;
        TopMost = true;
        ClientSize = new Size(460, 238);
        Font = new Font("맑은 고딕", 9f);

        var findLabel = new Label { Text = "찾을 내용:", Left = 14, Top = 18, Width = 78 };
        _findBox = new TextBox { Left = 96, Top = 14, Width = 240 };

        var replaceLabel = new Label { Text = "바꿀 내용:", Left = 14, Top = 50, Width = 78 };
        _replaceBox = new TextBox { Left = 96, Top = 46, Width = 240 };

        _matchCaseCheck = new CheckBox { Text = "대소문자 구분", Left = 16, Top = 86, Width = 140 };
        _wholeCellCheck = new CheckBox { Text = "셀 내용 전체 일치", Left = 168, Top = 86, Width = 160 };
        _allSheetsCheck = new CheckBox { Text = "모든 시트에서 검색", Left = 16, Top = 114, Width = 148 };
        _searchFormulasCheck = new CheckBox { Text = "수식 텍스트 검색", Left = 168, Top = 114, Width = 160 };

        var findNextBtn = new Button { Text = "다음 찾기", Left = 348, Top = 12, Width = 98, Height = 28 };
        var findPrevBtn = new Button { Text = "이전 찾기", Left = 348, Top = 46, Width = 98, Height = 28 };
        var replaceBtn = new Button { Text = "바꾸기", Left = 348, Top = 84, Width = 98, Height = 28 };
        var replaceAllBtn = new Button { Text = "모두 바꾸기", Left = 348, Top = 118, Width = 98, Height = 28 };
        var closeBtn = new Button { Text = "닫기", Left = 348, Top = 194, Width = 98, Height = 28 };

        _statusLabel = new Label
        {
            Text = "검색어를 입력하고 '다음 찾기'를 누르세요.",
            Left = 16,
            Top = 156,
            Width = 428,
            Height = 26,
            ForeColor = Color.FromArgb(40, 90, 60)
        };

        findNextBtn.Click += (_, _) => FindRequested?.Invoke(BuildOptions(), true);
        findPrevBtn.Click += (_, _) => FindRequested?.Invoke(BuildOptions(), false);
        replaceBtn.Click += (_, _) => ReplaceCurrentRequested?.Invoke(BuildOptions(), _replaceBox.Text);
        replaceAllBtn.Click += (_, _) => ReplaceAllRequested?.Invoke(BuildOptions(), _replaceBox.Text);
        closeBtn.Click += (_, _) => Hide();

        Controls.AddRange(new Control[]
        {
            findLabel, _findBox,
            replaceLabel, _replaceBox,
            _matchCaseCheck, _wholeCellCheck,
            _allSheetsCheck, _searchFormulasCheck,
            findNextBtn, findPrevBtn, replaceBtn, replaceAllBtn, closeBtn,
            _statusLabel
        });

        AcceptButton = findNextBtn;
        CancelButton = closeBtn;

        FormClosing += (_, e) =>
        {
            if (e.CloseReason == CloseReason.UserClosing)
            {
                e.Cancel = true;
                Hide();
            }
        };

        Shown += (_, _) =>
        {
            if (focusReplace) _replaceBox.Focus();
            else _findBox.Focus();
        };
    }

    public void FocusInput(bool focusReplace)
    {
        if (focusReplace)
        {
            _replaceBox.Focus();
            _replaceBox.SelectAll();
        }
        else
        {
            _findBox.Focus();
            _findBox.SelectAll();
        }
    }

    public void SetStatus(string message, bool isError = false)
    {
        _statusLabel.ForeColor = isError ? Color.Firebrick : Color.FromArgb(33, 115, 70);
        _statusLabel.Text = message;
    }

    private SearchOptions BuildOptions() => new(
        Query: _findBox.Text,
        MatchCase: _matchCaseCheck.Checked,
        MatchEntireCell: _wholeCellCheck.Checked,
        SearchAllSheets: _allSheetsCheck.Checked,
        SearchFormulas: _searchFormulasCheck.Checked);
}
