using System;
using System.IO;
using System.Text;
using System.Windows.Forms;
using UniversalExcelEditor.App.UI;

namespace UniversalExcelEditor.App;

internal static class Program
{
    [STAThread]
    private static void Main(string[] args)
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

        ApplicationConfiguration.Initialize();

        Application.SetUnhandledExceptionMode(UnhandledExceptionMode.CatchException);
        Application.ThreadException += (_, e) => ShowFatalError(e.Exception);
        AppDomain.CurrentDomain.UnhandledException += (_, e) =>
        {
            if (e.ExceptionObject is Exception ex)
            {
                ShowFatalError(ex);
            }
        };

        string? initialFile = args.Length > 0 && File.Exists(args[0]) ? args[0] : null;
        Application.Run(new MainForm(initialFile));
    }

    private static void ShowFatalError(Exception ex)
    {
        MessageBox.Show(
            $"예기치 않은 오류가 발생했습니다.\n\n{ex.Message}",
            "만능 엑셀 편집기 - 오류",
            MessageBoxButtons.OK,
            MessageBoxIcon.Error);
    }
}
