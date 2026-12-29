using System;
using System.Drawing;
using System.Windows.Forms;

namespace UniversalExcelEditor.App.UI;

public sealed class InputPromptDialog : Form
{
    private readonly TextBox _inputBox;

    public string InputValue => _inputBox.Text.Trim();

    public InputPromptDialog(string title, string prompt, string defaultValue = "")
    {
        Text = title;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        StartPosition = FormStartPosition.CenterParent;
        MaximizeBox = false;
        MinimizeBox = false;
        ClientSize = new Size(380, 132);
        Font = new Font("맑은 고딕", 9.5f);

        var label = new Label
        {
            Text = prompt,
            Left = 16,
            Top = 16,
            Width = 348,
            AutoSize = false,
            Height = 24
        };

        _inputBox = new TextBox
        {
            Text = defaultValue,
            Left = 16,
            Top = 44,
            Width = 348
        };
        _inputBox.SelectAll();

        var okButton = new Button
        {
            Text = "확인",
            DialogResult = DialogResult.OK,
            Left = 198,
            Top = 84,
            Width = 80,
            Height = 30
        };

        var cancelButton = new Button
        {
            Text = "취소",
            DialogResult = DialogResult.Cancel,
            Left = 284,
            Top = 84,
            Width = 80,
            Height = 30
        };

        Controls.AddRange(new Control[] { label, _inputBox, okButton, cancelButton });
        AcceptButton = okButton;
        CancelButton = cancelButton;
    }
}
