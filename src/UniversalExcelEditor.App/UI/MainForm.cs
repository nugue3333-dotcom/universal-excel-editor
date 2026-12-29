using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using UniversalExcelEditor.Core.Models;
using UniversalExcelEditor.Core.Services;

namespace UniversalExcelEditor.App.UI;

public sealed class MainForm : Form
{
    private const string AppTitle = "만능 엑셀 편집기";
    private const string OpenFileFilter =
        "모든 지원 엑셀/CSV 파일 (*.xlsx;*.xls;*.xlsm;*.csv)|*.xlsx;*.xls;*.xlsm;*.csv|" +
        "Excel 통합문서 (*.xlsx)|*.xlsx|" +
        "Excel 97-2003 통합문서 (*.xls)|*.xls|" +
        "Excel 매크로 사용 통합문서 (*.xlsm)|*.xlsm|" +
        "CSV 쉼표로 분리 (*.csv)|*.csv|" +
        "모든 파일 (*.*)|*.*";

    private const string SaveFileFilter =
        "Excel 통합문서 - Office 2007~365 (*.xlsx)|*.xlsx|" +
        "Excel 97-2003 통합문서 (*.xls)|*.xls|" +
        "Excel 매크로 사용 통합문서 (*.xlsm)|*.xlsm|" +
        "CSV 쉼표로 분리 (*.csv)|*.csv";

    private readonly ExcelFileService _fileService = new();
    private readonly UndoRedoManager _undoManager = new();
    private readonly SpreadsheetPrinter _printer = new();

    private WorkbookDocument _document = WorkbookDocument.CreateNew();
    private bool _suppressToolbarEvents;
    private bool _suppressFormulaEvents;

    // UI Controls
    private readonly MenuStrip _menuStrip;
    private readonly ToolStrip _toolStrip;
    private readonly Panel _formulaBarPanel;
    private readonly TextBox _cellAddressBox;
    private readonly TextBox _formulaBox;
    private readonly SpreadsheetGrid _grid;
    private readonly Panel _sheetTabContainer;
    private readonly FlowLayoutPanel _sheetTabFlow;
    private readonly StatusStrip _statusStrip;

    // Toolbar controls synced with active cell
    private ToolStripComboBox _fontCombo = null!;
    private ToolStripComboBox _fontSizeCombo = null!;
    private ToolStripButton _boldBtn = null!;
    private ToolStripButton _italicBtn = null!;
    private ToolStripButton _underlineBtn = null!;
    private ToolStripButton _alignLeftBtn = null!;
    private ToolStripButton _alignCenterBtn = null!;
    private ToolStripButton _alignRightBtn = null!;
    private ToolStripButton _wrapBtn = null!;
    private ToolStripButton _borderBtn = null!;
    private ToolStripButton _textFormatBtn = null!;
    private ToolStripButton _undoBtn = null!;
    private ToolStripButton _redoBtn = null!;

    // Menu checkable items
    private ToolStripMenuItem _preserveLeadingZeroMenu = null!;
    private ToolStripMenuItem _csvUtf8BomMenu = null!;
    private ToolStripMenuItem _csvCp949Menu = null!;
    private ToolStripMenuItem _csvUtf8Menu = null!;

    // Status bar items
    private ToolStripStatusLabel _statusFormatLabel = null!;
    private ToolStripStatusLabel _statusLeadingZeroLabel = null!;
    private ToolStripStatusLabel _statusStatsLabel = null!;
    private ToolStripStatusLabel _statusMessageLabel = null!;

    // Search state
    private FindReplaceDialog? _findDialog;
    private List<SearchMatch> _lastSearchMatches = new();
    private int _lastSearchIndex = -1;
    private SearchOptions? _lastSearchOptions;

    private Color _lastFontColor = Color.FromArgb(200, 30, 30);
    private Color _lastFillColor = Color.FromArgb(255, 249, 196);

    public MainForm(string? initialFilePath = null)
    {
        Text = AppTitle;
        Width = 1280;
        Height = 800;
        MinimumSize = new Size(900, 560);
        StartPosition = FormStartPosition.CenterScreen;
        Font = new Font("맑은 고딕", 9f);
        AllowDrop = true;
        KeyPreview = true;

        _menuStrip = BuildMenuStrip();
        _toolStrip = BuildToolStrip();
        (_formulaBarPanel, _cellAddressBox, _formulaBox) = BuildFormulaBar();

        _grid = new SpreadsheetGrid
        {
            Dock = DockStyle.Fill,
            ContextMenuStrip = BuildGridContextMenu()
        };

        (_sheetTabContainer, _sheetTabFlow) = BuildSheetTabBar();
        _statusStrip = BuildStatusStrip();

        // Dock order matters in WinForms (Fill added first, then Top/Bottom in reverse visual order)
        Controls.Add(_grid);
        Controls.Add(_formulaBarPanel);
        Controls.Add(_toolStrip);
        Controls.Add(_menuStrip);
        Controls.Add(_sheetTabContainer);
        Controls.Add(_statusStrip);
        MainMenuStrip = _menuStrip;

        WireGridEvents();
        WireFormEvents();

        if (!string.IsNullOrEmpty(initialFilePath) && File.Exists(initialFilePath))
        {
            LoadFile(initialFilePath);
        }
        else
        {
            BindDocument(_document);
            SetStatusMessage("준비 완료 — Microsoft Office 없이도 .xlsx, .xls, .xlsm, .csv 파일을 열고 편집할 수 있습니다.");
        }
    }

    private MenuStrip BuildMenuStrip()
    {
        var menu = new MenuStrip
        {
            BackColor = Color.FromArgb(33, 115, 70),
            ForeColor = Color.White,
            Font = new Font("맑은 고딕", 9.5f),
            Padding = new Padding(6, 2, 0, 2)
        };

        // 파일(F)
        var fileMenu = new ToolStripMenuItem("파일(&F)") { ForeColor = Color.White };
        fileMenu.DropDownItems.Add(MakeMenuItem("새 통합문서(&N)", Keys.Control | Keys.N, () => NewDocument()));
        fileMenu.DropDownItems.Add(MakeMenuItem("열기(&O)...", Keys.Control | Keys.O, () => OpenDocumentDialog()));
        fileMenu.DropDownItems.Add(new ToolStripSeparator());
        fileMenu.DropDownItems.Add(MakeMenuItem("저장(&S)", Keys.Control | Keys.S, () => SaveDocument(false)));
        fileMenu.DropDownItems.Add(MakeMenuItem("다른 이름으로 저장(&A)...", Keys.Control | Keys.Shift | Keys.S, () => SaveDocument(true)));
        fileMenu.DropDownItems.Add(new ToolStripSeparator());
        fileMenu.DropDownItems.Add(MakeMenuItem("인쇄(&P)...", Keys.Control | Keys.P, () => ShowPrintDialog()));
        fileMenu.DropDownItems.Add(MakeMenuItem("인쇄 미리보기(&V)...", Keys.Control | Keys.Shift | Keys.P, () => ShowPrintPreview()));
        fileMenu.DropDownItems.Add(MakeMenuItem("페이지 및 인쇄 설정(&U)...", Keys.None, () => ShowPrintOptionsDialog()));
        fileMenu.DropDownItems.Add(new ToolStripSeparator());

        var csvEncodingMenu = new ToolStripMenuItem("CSV 저장 인코딩");
        _csvUtf8BomMenu = new ToolStripMenuItem("UTF-8 BOM (엑셀 한글 권장)") { Checked = true };
        _csvCp949Menu = new ToolStripMenuItem("CP949 / EUC-KR (구버전 한글 호환)");
        _csvUtf8Menu = new ToolStripMenuItem("UTF-8 (BOM 없음)");
        _csvUtf8BomMenu.Click += (_, _) => SetCsvEncoding("utf-8-bom");
        _csvCp949Menu.Click += (_, _) => SetCsvEncoding("cp949");
        _csvUtf8Menu.Click += (_, _) => SetCsvEncoding("utf-8");
        csvEncodingMenu.DropDownItems.AddRange(new ToolStripItem[] { _csvUtf8BomMenu, _csvCp949Menu, _csvUtf8Menu });
        fileMenu.DropDownItems.Add(csvEncodingMenu);

        fileMenu.DropDownItems.Add(new ToolStripSeparator());
        fileMenu.DropDownItems.Add(MakeMenuItem("끝내기(&X)", Keys.Alt | Keys.F4, () => Close()));

        // 편집(E)
        var editMenu = new ToolStripMenuItem("편집(&E)") { ForeColor = Color.White };
        editMenu.DropDownItems.Add(MakeMenuItem("실행 취소(&U)", Keys.Control | Keys.Z, () => PerformUndo()));
        editMenu.DropDownItems.Add(MakeMenuItem("다시 실행(&R)", Keys.Control | Keys.Y, () => PerformRedo()));
        editMenu.DropDownItems.Add(new ToolStripSeparator());
        editMenu.DropDownItems.Add(MakeMenuItem("잘라내기(&T)", Keys.Control | Keys.X, () => CutSelection()));
        editMenu.DropDownItems.Add(MakeMenuItem("복사(&C)", Keys.Control | Keys.C, () => CopySelection()));
        editMenu.DropDownItems.Add(MakeMenuItem("붙여넣기(&P)", Keys.Control | Keys.V, () => PasteSelection()));
        editMenu.DropDownItems.Add(new ToolStripSeparator());
        editMenu.DropDownItems.Add(MakeMenuItem("선택 셀 내용 지우기", Keys.Delete, () => ClearSelectionValues()));
        editMenu.DropDownItems.Add(MakeMenuItem("선택 셀 서식 지우기", Keys.None, () => ClearSelectionStyles()));
        editMenu.DropDownItems.Add(new ToolStripSeparator());
        editMenu.DropDownItems.Add(MakeMenuItem("찾기(&F)...", Keys.Control | Keys.F, () => ShowFindDialog(false)));
        editMenu.DropDownItems.Add(MakeMenuItem("바꾸기(&H)...", Keys.Control | Keys.H, () => ShowFindDialog(true)));
        editMenu.DropDownItems.Add(MakeMenuItem("셀 주소로 이동(&G)...", Keys.Control | Keys.G, () => ShowGoToDialog()));

        // 삽입/삭제(I)
        var insertMenu = new ToolStripMenuItem("삽입/삭제(&I)") { ForeColor = Color.White };
        insertMenu.DropDownItems.Add(MakeMenuItem("현재 행 위에 삽입", Keys.None, () => InsertRowAtSelection(0)));
        insertMenu.DropDownItems.Add(MakeMenuItem("현재 행 아래에 삽입", Keys.None, () => InsertRowAtSelection(1)));
        insertMenu.DropDownItems.Add(MakeMenuItem("선택 행 삭제", Keys.None, () => DeleteSelectedRows()));
        insertMenu.DropDownItems.Add(new ToolStripSeparator());
        insertMenu.DropDownItems.Add(MakeMenuItem("현재 열 왼쪽에 삽입", Keys.None, () => InsertColumnAtSelection(0)));
        insertMenu.DropDownItems.Add(MakeMenuItem("현재 열 오른쪽에 삽입", Keys.None, () => InsertColumnAtSelection(1)));
        insertMenu.DropDownItems.Add(MakeMenuItem("선택 열 삭제", Keys.None, () => DeleteSelectedColumns()));
        insertMenu.DropDownItems.Add(new ToolStripSeparator());
        insertMenu.DropDownItems.Add(MakeMenuItem("새 시트 추가", Keys.None, () => AddNewSheet()));

        // 서식(O)
        var formatMenu = new ToolStripMenuItem("서식(&O)") { ForeColor = Color.White };
        formatMenu.DropDownItems.Add(MakeMenuItem("굵게(&B)", Keys.Control | Keys.B, () => ToggleStyleFlag("굵게 변경", s => s.Bold = !s.Bold)));
        formatMenu.DropDownItems.Add(MakeMenuItem("기울임(&I)", Keys.Control | Keys.I, () => ToggleStyleFlag("기울임 변경", s => s.Italic = !s.Italic)));
        formatMenu.DropDownItems.Add(MakeMenuItem("밑줄(&U)", Keys.Control | Keys.U, () => ToggleStyleFlag("밑줄 변경", s => s.Underline = !s.Underline)));
        formatMenu.DropDownItems.Add(new ToolStripSeparator());
        formatMenu.DropDownItems.Add(MakeMenuItem("글자색 선택...", Keys.None, () => PickFontColor()));
        formatMenu.DropDownItems.Add(MakeMenuItem("채우기(배경) 색 선택...", Keys.None, () => PickFillColor()));
        formatMenu.DropDownItems.Add(MakeMenuItem("배경색 없애기", Keys.None, () => ApplyStyleToSelection("배경색 해제", s => s.FillColorHex = null)));
        formatMenu.DropDownItems.Add(new ToolStripSeparator());
        formatMenu.DropDownItems.Add(MakeMenuItem("모든 테두리 적용/해제", Keys.None, () => ToggleAllBorders()));
        formatMenu.DropDownItems.Add(MakeMenuItem("텍스트 줄바꿈 전환", Keys.None, () => ToggleStyleFlag("줄바꿈 변경", s => s.WrapText = !s.WrapText)));
        formatMenu.DropDownItems.Add(new ToolStripSeparator());
        formatMenu.DropDownItems.Add(MakeMenuItem("선택 셀 병합", Keys.None, () => MergeSelectedCells()));
        formatMenu.DropDownItems.Add(MakeMenuItem("셀 병합 해제", Keys.None, () => UnmergeSelectedCells()));
        formatMenu.DropDownItems.Add(new ToolStripSeparator());
        formatMenu.DropDownItems.Add(MakeMenuItem("텍스트 서식(@) 적용 — 앞자리 0 유지", Keys.None, () => ToggleTextFormat()));
        formatMenu.DropDownItems.Add(MakeMenuItem("선택 열 너비 자동 맞춤", Keys.None, () => AutoFitSelectedColumns()));

        // 데이터(D)
        var dataMenu = new ToolStripMenuItem("데이터(&D)") { ForeColor = Color.White };
        dataMenu.DropDownItems.Add(MakeMenuItem("선택 열 오름차순 정렬 (머리글 유지)", Keys.None, () => SortByActiveColumn(true, true)));
        dataMenu.DropDownItems.Add(MakeMenuItem("선택 열 내림차순 정렬 (머리글 유지)", Keys.None, () => SortByActiveColumn(false, true)));
        dataMenu.DropDownItems.Add(new ToolStripSeparator());
        dataMenu.DropDownItems.Add(MakeMenuItem("선택 열 오름차순 정렬 (전체 행)", Keys.None, () => SortByActiveColumn(true, false)));
        dataMenu.DropDownItems.Add(MakeMenuItem("선택 열 내림차순 정렬 (전체 행)", Keys.None, () => SortByActiveColumn(false, false)));
        dataMenu.DropDownItems.Add(new ToolStripSeparator());
        dataMenu.DropDownItems.Add(MakeMenuItem("수식 모두 다시 계산(&R)", Keys.F9, () => RecalculateAndRefresh()));

        _preserveLeadingZeroMenu = new ToolStripMenuItem("앞자리 0 및 바코드 숫자 자동 보존 (권장)")
        {
            Checked = true,
            CheckOnClick = true
        };
        _preserveLeadingZeroMenu.CheckedChanged += (_, _) =>
        {
            _document.PreserveLeadingZeros = _preserveLeadingZeroMenu.Checked;
            UpdateStatusBar();
        };
        dataMenu.DropDownItems.Add(new ToolStripSeparator());
        dataMenu.DropDownItems.Add(_preserveLeadingZeroMenu);

        // 도움말(H)
        var helpMenu = new ToolStripMenuItem("도움말(&H)") { ForeColor = Color.White };
        helpMenu.DropDownItems.Add(MakeMenuItem("오피스 호환성 및 단축키 안내", Keys.F1, () => ShowHelpDialog()));

        menu.Items.AddRange(new ToolStripItem[] { fileMenu, editMenu, insertMenu, formatMenu, dataMenu, helpMenu });
        return menu;
    }

    private ToolStrip BuildToolStrip()
    {
        var strip = new ToolStrip
        {
            GripStyle = ToolStripGripStyle.Hidden,
            BackColor = Color.FromArgb(247, 249, 251),
            Padding = new Padding(6, 4, 6, 4),
            AutoSize = true
        };

        strip.Items.Add(MakeToolButton("새 파일", "새 통합문서 (Ctrl+N)", () => NewDocument()));
        strip.Items.Add(MakeToolButton("열기", "엑셀/CSV 파일 열기 (Ctrl+O)", () => OpenDocumentDialog()));
        strip.Items.Add(MakeToolButton("저장", "저장 (Ctrl+S)", () => SaveDocument(false)));
        strip.Items.Add(MakeToolButton("다른 이름으로", "다른 형식(.xlsx/.xls/.xlsm/.csv)으로 저장", () => SaveDocument(true)));
        strip.Items.Add(MakeToolButton("인쇄", "프린터로 출력 (Ctrl+P)", () => ShowPrintDialog()));
        strip.Items.Add(MakeToolButton("미리보기", "인쇄 미리보기 및 페이지 설정", () => ShowPrintOptionsDialog()));
        strip.Items.Add(new ToolStripSeparator());

        _undoBtn = MakeToolButton("↶ 취소", "실행 취소 (Ctrl+Z)", () => PerformUndo());
        _redoBtn = MakeToolButton("↷ 다시", "다시 실행 (Ctrl+Y)", () => PerformRedo());
        strip.Items.Add(_undoBtn);
        strip.Items.Add(_redoBtn);
        strip.Items.Add(new ToolStripSeparator());

        _fontCombo = new ToolStripComboBox
        {
            DropDownStyle = ComboBoxStyle.DropDownList,
            Width = 112,
            ToolTipText = "글꼴"
        };
        _fontCombo.Items.AddRange(new object[]
        {
            "맑은 고딕", "굴림", "돋움", "바탕", "나눔고딕", "Arial", "Calibri", "Consolas", "Times New Roman"
        });
        _fontCombo.SelectedIndex = 0;
        _fontCombo.SelectedIndexChanged += (_, _) =>
        {
            if (_suppressToolbarEvents || _fontCombo.SelectedItem is null) return;
            string fontName = _fontCombo.SelectedItem.ToString()!;
            ApplyStyleToSelection("글꼴 변경", s => s.FontName = fontName);
        };
        strip.Items.Add(_fontCombo);

        _fontSizeCombo = new ToolStripComboBox
        {
            DropDownStyle = ComboBoxStyle.DropDownList,
            Width = 54,
            ToolTipText = "글자 크기"
        };
        _fontSizeCombo.Items.AddRange(new object[] { "8", "9", "10", "11", "12", "14", "16", "18", "20", "24", "28", "36" });
        _fontSizeCombo.SelectedItem = "10";
        _fontSizeCombo.SelectedIndexChanged += (_, _) =>
        {
            if (_suppressToolbarEvents || _fontSizeCombo.SelectedItem is null) return;
            if (float.TryParse(_fontSizeCombo.SelectedItem.ToString(), out float size))
            {
                ApplyStyleToSelection("글자 크기 변경", s => s.FontSize = size);
            }
        };
        strip.Items.Add(_fontSizeCombo);
        strip.Items.Add(new ToolStripSeparator());

        _boldBtn = MakeToggleButton("B", "굵게 (Ctrl+B)", FontStyle.Bold, () => ToggleStyleFlag("굵게 변경", s => s.Bold = !s.Bold));
        _italicBtn = MakeToggleButton("I", "기울임 (Ctrl+I)", FontStyle.Italic, () => ToggleStyleFlag("기울임 변경", s => s.Italic = !s.Italic));
        _underlineBtn = MakeToggleButton("U", "밑줄 (Ctrl+U)", FontStyle.Underline, () => ToggleStyleFlag("밑줄 변경", s => s.Underline = !s.Underline));
        strip.Items.Add(_boldBtn);
        strip.Items.Add(_italicBtn);
        strip.Items.Add(_underlineBtn);

        strip.Items.Add(MakeToolButton("A 색", "글자색 선택", () => PickFontColor()));
        strip.Items.Add(MakeToolButton("배경", "셀 채우기 색 선택", () => PickFillColor()));
        _borderBtn = MakeToggleButton("⊞ 테두리", "모든 테두리 적용/해제", FontStyle.Regular, () => ToggleAllBorders());
        strip.Items.Add(_borderBtn);
        strip.Items.Add(new ToolStripSeparator());

        _alignLeftBtn = MakeToggleButton("좌", "왼쪽 정렬", FontStyle.Regular, () => ApplyStyleToSelection("왼쪽 정렬", s => s.HorizontalAlignment = CellHorizontalAlignment.Left));
        _alignCenterBtn = MakeToggleButton("중", "가운데 정렬", FontStyle.Regular, () => ApplyStyleToSelection("가운데 정렬", s => s.HorizontalAlignment = CellHorizontalAlignment.Center));
        _alignRightBtn = MakeToggleButton("우", "오른쪽 정렬", FontStyle.Regular, () => ApplyStyleToSelection("오른쪽 정렬", s => s.HorizontalAlignment = CellHorizontalAlignment.Right));
        _wrapBtn = MakeToggleButton("줄바꿈", "텍스트 줄바꿈", FontStyle.Regular, () => ToggleStyleFlag("줄바꿈 변경", s => s.WrapText = !s.WrapText));
        strip.Items.Add(_alignLeftBtn);
        strip.Items.Add(_alignCenterBtn);
        strip.Items.Add(_alignRightBtn);
        strip.Items.Add(_wrapBtn);
        strip.Items.Add(MakeToolButton("병합", "선택 셀 병합", () => MergeSelectedCells()));
        strip.Items.Add(new ToolStripSeparator());

        _textFormatBtn = MakeToggleButton("00 텍스트", "텍스트 서식(@) 적용 — 앞자리 0/바코드 유지", FontStyle.Regular, () => ToggleTextFormat());
        strip.Items.Add(_textFormatBtn);
        strip.Items.Add(MakeToolButton("너비맞춤", "선택 열 너비 자동 맞춤", () => AutoFitSelectedColumns()));
        strip.Items.Add(MakeToolButton("정렬↑", "선택 열 오름차순 정렬 (머리글 유지)", () => SortByActiveColumn(true, true)));
        strip.Items.Add(MakeToolButton("정렬↓", "선택 열 내림차순 정렬 (머리글 유지)", () => SortByActiveColumn(false, true)));
        strip.Items.Add(MakeToolButton("찾기", "찾기 및 바꾸기 (Ctrl+F)", () => ShowFindDialog(false)));

        return strip;
    }

    private (Panel, TextBox, TextBox) BuildFormulaBar()
    {
        var panel = new Panel
        {
            Dock = DockStyle.Top,
            Height = 32,
            BackColor = Color.White,
            Padding = new Padding(6, 4, 6, 4)
        };

        var addressBox = new TextBox
        {
            Dock = DockStyle.Left,
            Width = 76,
            Text = "A1",
            TextAlign = HorizontalAlignment.Center,
            Font = new Font("맑은 고딕", 9.5f, FontStyle.Bold),
            BorderStyle = BorderStyle.FixedSingle
        };
        addressBox.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                JumpToAddress(addressBox.Text);
            }
        };

        var fxLabel = new Label
        {
            Dock = DockStyle.Left,
            Width = 34,
            Text = "fx",
            TextAlign = ContentAlignment.MiddleCenter,
            Font = new Font("Georgia", 10.5f, FontStyle.Italic | FontStyle.Bold),
            ForeColor = Color.FromArgb(33, 115, 70)
        };

        var formulaBox = new TextBox
        {
            Dock = DockStyle.Fill,
            Font = new Font("맑은 고딕", 9.5f),
            BorderStyle = BorderStyle.FixedSingle
        };
        formulaBox.KeyDown += (_, e) =>
        {
            if (e.KeyCode == Keys.Enter)
            {
                e.SuppressKeyPress = true;
                CommitFormulaBarEdit();
                _grid.Focus();
            }
            else if (e.KeyCode == Keys.Escape)
            {
                e.SuppressKeyPress = true;
                SyncFormulaBarFromActiveCell();
                _grid.Focus();
            }
        };

        panel.Controls.Add(formulaBox);
        panel.Controls.Add(fxLabel);
        panel.Controls.Add(addressBox);

        return (panel, addressBox, formulaBox);
    }

    private ContextMenuStrip BuildGridContextMenu()
    {
        var ctx = new ContextMenuStrip();
        ctx.Items.Add(MakeMenuItem("잘라내기 (Ctrl+X)", Keys.None, () => CutSelection()));
        ctx.Items.Add(MakeMenuItem("복사 (Ctrl+C)", Keys.None, () => CopySelection()));
        ctx.Items.Add(MakeMenuItem("붙여넣기 (Ctrl+V)", Keys.None, () => PasteSelection()));
        ctx.Items.Add(new ToolStripSeparator());
        ctx.Items.Add(MakeMenuItem("위에 행 삽입", Keys.None, () => InsertRowAtSelection(0)));
        ctx.Items.Add(MakeMenuItem("선택 행 삭제", Keys.None, () => DeleteSelectedRows()));
        ctx.Items.Add(MakeMenuItem("왼쪽에 열 삽입", Keys.None, () => InsertColumnAtSelection(0)));
        ctx.Items.Add(MakeMenuItem("선택 열 삭제", Keys.None, () => DeleteSelectedColumns()));
        ctx.Items.Add(new ToolStripSeparator());
        ctx.Items.Add(MakeMenuItem("선택 셀 병합", Keys.None, () => MergeSelectedCells()));
        ctx.Items.Add(MakeMenuItem("셀 병합 해제", Keys.None, () => UnmergeSelectedCells()));
        ctx.Items.Add(MakeMenuItem("텍스트 서식(@) 적용 (앞자리 0 유지)", Keys.None, () => ToggleTextFormat()));
        ctx.Items.Add(MakeMenuItem("열 너비 자동 맞춤", Keys.None, () => AutoFitSelectedColumns()));
        ctx.Items.Add(new ToolStripSeparator());
        ctx.Items.Add(MakeMenuItem("내용 지우기 (Del)", Keys.None, () => ClearSelectionValues()));
        ctx.Items.Add(MakeMenuItem("서식 지우기", Keys.None, () => ClearSelectionStyles()));
        return ctx;
    }

    private (Panel, FlowLayoutPanel) BuildSheetTabBar()
    {
        var container = new Panel
        {
            Dock = DockStyle.Bottom,
            Height = 34,
            BackColor = Color.FromArgb(236, 240, 243),
            Padding = new Padding(6, 4, 6, 2)
        };

        var addBtn = new Button
        {
            Text = "+ 시트 추가",
            Dock = DockStyle.Left,
            Width = 86,
            FlatStyle = FlatStyle.Flat,
            BackColor = Color.FromArgb(33, 115, 70),
            ForeColor = Color.White,
            Font = new Font("맑은 고딕", 8.5f, FontStyle.Bold),
            Cursor = Cursors.Hand
        };
        addBtn.FlatAppearance.BorderSize = 0;
        addBtn.Click += (_, _) => AddNewSheet();

        var flow = new FlowLayoutPanel
        {
            Dock = DockStyle.Fill,
            FlowDirection = FlowDirection.LeftToRight,
            WrapContents = false,
            AutoScroll = true,
            Padding = new Padding(6, 0, 0, 0)
        };

        container.Controls.Add(flow);
        container.Controls.Add(addBtn);
        return (container, flow);
    }

    private StatusStrip BuildStatusStrip()
    {
        var strip = new StatusStrip
        {
            BackColor = Color.FromArgb(242, 245, 248)
        };

        _statusMessageLabel = new ToolStripStatusLabel("준비")
        {
            Spring = true,
            TextAlign = ContentAlignment.MiddleLeft
        };
        _statusStatsLabel = new ToolStripStatusLabel("")
        {
            BorderSides = ToolStripStatusLabelBorderSides.Left,
            Padding = new Padding(8, 0, 8, 0)
        };
        _statusLeadingZeroLabel = new ToolStripStatusLabel("앞자리 0 보호: ON")
        {
            BorderSides = ToolStripStatusLabelBorderSides.Left,
            ForeColor = Color.FromArgb(20, 108, 67),
            Padding = new Padding(8, 0, 8, 0)
        };
        _statusFormatLabel = new ToolStripStatusLabel("XLSX")
        {
            BorderSides = ToolStripStatusLabelBorderSides.Left,
            Font = new Font("맑은 고딕", 8.5f, FontStyle.Bold),
            Padding = new Padding(8, 0, 8, 0)
        };

        strip.Items.AddRange(new ToolStripItem[]
        {
            _statusMessageLabel,
            _statusStatsLabel,
            _statusLeadingZeroLabel,
            _statusFormatLabel
        });

        return strip;
    }

    private void WireGridEvents()
    {
        _grid.CellValueCommitted += OnGridCellValueCommitted;
        _grid.SheetMetricsChanged += () =>
        {
            _document.IsDirty = true;
            UpdateWindowTitle();
        };
        _grid.SelectionChanged += (_, _) =>
        {
            SyncFormulaBarFromActiveCell();
            SyncToolbarFromActiveCell();
            UpdateSelectionStats();
        };
        _grid.CurrentCellChanged += (_, _) =>
        {
            SyncFormulaBarFromActiveCell();
            SyncToolbarFromActiveCell();
        };
    }

    private void WireFormEvents()
    {
        DragEnter += (_, e) =>
        {
            if (e.Data?.GetDataPresent(DataFormats.FileDrop) == true)
            {
                e.Effect = DragDropEffects.Copy;
            }
        };

        DragDrop += (_, e) =>
        {
            if (e.Data?.GetData(DataFormats.FileDrop) is string[] files && files.Length > 0)
            {
                if (ConfirmDiscardUnsavedChanges())
                {
                    LoadFile(files[0]);
                }
            }
        };

        FormClosing += (_, e) =>
        {
            if (!ConfirmDiscardUnsavedChanges())
            {
                e.Cancel = true;
            }
        };
    }

    private void BindDocument(WorkbookDocument doc)
    {
        _document = doc;
        _undoManager.Clear();
        _lastSearchMatches.Clear();
        _lastSearchIndex = -1;
        _preserveLeadingZeroMenu.Checked = _document.PreserveLeadingZeros;
        SyncCsvEncodingMenuChecks();

        _grid.BindSheet(_document.ActiveSheet);
        RebuildSheetTabs();
        SyncFormulaBarFromActiveCell();
        SyncToolbarFromActiveCell();
        UpdateWindowTitle();
        UpdateUndoRedoButtons();
        UpdateStatusBar();
        UpdateSelectionStats();
    }

    private void NewDocument()
    {
        if (!ConfirmDiscardUnsavedChanges()) return;
        BindDocument(WorkbookDocument.CreateNew());
        SetStatusMessage("새 통합문서를 생성했습니다.");
    }

    private void OpenDocumentDialog()
    {
        if (!ConfirmDiscardUnsavedChanges()) return;

        using var ofd = new OpenFileDialog
        {
            Title = "엑셀 / CSV 파일 열기",
            Filter = OpenFileFilter,
            CheckFileExists = true
        };

        if (ofd.ShowDialog(this) == DialogResult.OK)
        {
            LoadFile(ofd.FileName);
        }
    }

    private void LoadFile(string filePath)
    {
        try
        {
            Cursor = Cursors.WaitCursor;
            var doc = _fileService.Open(filePath);
            BindDocument(doc);
            SetStatusMessage($"열기 완료: {Path.GetFileName(filePath)} (시트 {doc.Sheets.Count}개)");
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                $"파일을 열 수 없습니다.\n\n{ex.Message}",
                "열기 오류",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
        }
        finally
        {
            Cursor = Cursors.Default;
        }
    }

    private bool SaveDocument(bool saveAs)
    {
        if (_grid.IsCurrentCellInEditMode)
        {
            _grid.EndEdit();
        }

        string? targetPath = _document.FilePath;
        ExcelFileFormat? targetFormat = _document.Format;

        if (saveAs || string.IsNullOrWhiteSpace(targetPath))
        {
            using var sfd = new SaveFileDialog
            {
                Title = "엑셀 / CSV 파일 저장",
                Filter = SaveFileFilter,
                FileName = string.IsNullOrWhiteSpace(targetPath)
                    ? "새_통합문서.xlsx"
                    : Path.GetFileName(targetPath),
                FilterIndex = _document.Format switch
                {
                    ExcelFileFormat.Xls => 2,
                    ExcelFileFormat.Xlsm => 3,
                    ExcelFileFormat.Csv => 4,
                    _ => 1
                },
                OverwritePrompt = true
            };

            if (sfd.ShowDialog(this) != DialogResult.OK)
            {
                return false;
            }

            targetPath = sfd.FileName;
            targetFormat = ExcelFileService.DetectFormatFromExtension(targetPath);

            if (targetFormat == ExcelFileFormat.Csv && _document.Sheets.Count > 1)
            {
                MessageBox.Show(
                    "CSV 형식은 현재 활성 시트 1개만 저장됩니다. 모든 시트를 보존하려면 .xlsx 또는 .xls 형식으로 저장하세요.",
                    "CSV 저장 안내",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
        }

        try
        {
            Cursor = Cursors.WaitCursor;
            _fileService.Save(_document, targetPath, targetFormat);
            UpdateWindowTitle();
            UpdateStatusBar();
            SetStatusMessage($"저장 완료: {Path.GetFileName(_document.FilePath)}");
            return true;
        }
        catch (Exception ex)
        {
            MessageBox.Show(
                ex.Message,
                "저장 오류",
                MessageBoxButtons.OK,
                MessageBoxIcon.Error);
            return false;
        }
        finally
        {
            Cursor = Cursors.Default;
        }
    }

    private bool ConfirmDiscardUnsavedChanges()
    {
        if (!_document.IsDirty) return true;

        var result = MessageBox.Show(
            "저장하지 않은 변경 내용이 있습니다.\n저장하시겠습니까?",
            AppTitle,
            MessageBoxButtons.YesNoCancel,
            MessageBoxIcon.Question);

        if (result == DialogResult.Cancel) return false;
        if (result == DialogResult.Yes) return SaveDocument(false);
        return true;
    }

    private void OnGridCellValueCommitted(int row, int col, string newValue)
    {
        var sheet = _document.ActiveSheet;
        var existing = sheet.GetCell(row, col);
        string oldRaw = existing?.RawInput ?? string.Empty;
        if (string.Equals(oldRaw, newValue, StringComparison.Ordinal))
        {
            return;
        }

        _undoManager.CaptureBeforeChange(_document, $"셀 편집 ({SpreadsheetOperations.FormatCellAddress(row, col)})");

        if (string.IsNullOrEmpty(newValue) && (existing is null || existing.Style.IsDefault))
        {
            sheet.Cells.Remove((row, col));
        }
        else
        {
            var cell = sheet.GetOrCreateCell(row, col);
            CellInputParser.ApplyUserInput(cell, newValue, _document.PreserveLeadingZeros);
        }

        _document.IsDirty = true;
        RecalculateAndRefresh();
        SyncFormulaBarFromActiveCell();
        UpdateWindowTitle();
        UpdateUndoRedoButtons();
        UpdateSelectionStats();
    }

    private void CommitFormulaBarEdit()
    {
        if (_grid.CurrentCell is null) return;
        OnGridCellValueCommitted(_grid.CurrentCell.RowIndex, _grid.CurrentCell.ColumnIndex, _formulaBox.Text);
    }

    private void RecalculateAndRefresh()
    {
        try
        {
            _fileService.RecalculateFormulas(_document);
        }
        catch (Exception ex)
        {
            SetStatusMessage($"수식 계산 참고: {ex.Message}");
        }
        _grid.RefreshVisuals();
    }

    private void PerformUndo()
    {
        if (_grid.IsCurrentCellInEditMode) _grid.EndEdit();
        string? desc = _undoManager.NextUndoDescription;
        if (_undoManager.Undo(_document))
        {
            _grid.BindSheet(_document.ActiveSheet);
            RebuildSheetTabs();
            RecalculateAndRefresh();
            SyncFormulaBarFromActiveCell();
            SyncToolbarFromActiveCell();
            UpdateWindowTitle();
            UpdateUndoRedoButtons();
            SetStatusMessage($"실행 취소: {desc}");
        }
    }

    private void PerformRedo()
    {
        if (_grid.IsCurrentCellInEditMode) _grid.EndEdit();
        string? desc = _undoManager.NextRedoDescription;
        if (_undoManager.Redo(_document))
        {
            _grid.BindSheet(_document.ActiveSheet);
            RebuildSheetTabs();
            RecalculateAndRefresh();
            SyncFormulaBarFromActiveCell();
            SyncToolbarFromActiveCell();
            UpdateWindowTitle();
            UpdateUndoRedoButtons();
            SetStatusMessage($"다시 실행: {desc}");
        }
    }

    private void CopySelection()
    {
        if (_grid.IsCurrentCellInEditMode) return;
        var (minR, maxR, minC, maxC) = _grid.GetSelectionBounds();
        string tsv = SpreadsheetOperations.SerializeRangeToTsv(_document.ActiveSheet, minR, minC, maxR, maxC);
        if (!string.IsNullOrEmpty(tsv))
        {
            Clipboard.SetText(tsv);
            SetStatusMessage($"복사됨: {SpreadsheetOperations.FormatCellAddress(minR, minC)}:{SpreadsheetOperations.FormatCellAddress(maxR, maxC)}");
        }
    }

    private void CutSelection()
    {
        CopySelection();
        ClearSelectionValues();
    }

    private void PasteSelection()
    {
        if (_grid.IsCurrentCellInEditMode) return;
        if (!Clipboard.ContainsText()) return;

        string text = Clipboard.GetText();
        var parsed = SpreadsheetOperations.ParseTsv(text);
        if (parsed.Count == 0) return;

        var (startR, _, startC, _) = _grid.GetSelectionBounds();
        _undoManager.CaptureBeforeChange(_document, "붙여넣기");

        var sheet = _document.ActiveSheet;
        for (int r = 0; r < parsed.Count; r++)
        {
            var rowValues = parsed[r];
            for (int c = 0; c < rowValues.Count; c++)
            {
                int targetR = startR + r;
                int targetC = startC + c;
                var cell = sheet.GetOrCreateCell(targetR, targetC);
                CellInputParser.ApplyUserInput(cell, rowValues[c], _document.PreserveLeadingZeros);
            }
        }

        sheet.EnsureGridCapacity();
        if (sheet.DisplayRowCount > _grid.RowCount || sheet.DisplayColumnCount > _grid.ColumnCount)
        {
            _grid.BindSheet(sheet);
            _grid.SelectCell(startR, startC);
        }

        _document.IsDirty = true;
        RecalculateAndRefresh();
        SyncFormulaBarFromActiveCell();
        UpdateWindowTitle();
        UpdateUndoRedoButtons();
        UpdateSelectionStats();
        SetStatusMessage($"붙여넣기 완료 ({parsed.Count}행)");
    }

    private void ClearSelectionValues()
    {
        var coords = _grid.GetSelectedCoordinates();
        if (coords.Count == 0) return;

        _undoManager.CaptureBeforeChange(_document, "셀 내용 지우기");
        var sheet = _document.ActiveSheet;
        foreach (var (r, c) in coords)
        {
            var cell = sheet.GetCell(r, c);
            if (cell is null) continue;
            if (cell.Style.IsDefault)
            {
                sheet.Cells.Remove((r, c));
            }
            else
            {
                CellInputParser.ApplyUserInput(cell, string.Empty, _document.PreserveLeadingZeros);
            }
        }

        _document.IsDirty = true;
        RecalculateAndRefresh();
        SyncFormulaBarFromActiveCell();
        UpdateWindowTitle();
        UpdateUndoRedoButtons();
        UpdateSelectionStats();
    }

    private void ClearSelectionStyles()
    {
        var coords = _grid.GetSelectedCoordinates();
        if (coords.Count == 0) return;

        _undoManager.CaptureBeforeChange(_document, "셀 서식 지우기");
        var sheet = _document.ActiveSheet;
        foreach (var (r, c) in coords)
        {
            var cell = sheet.GetCell(r, c);
            if (cell is null) continue;
            cell.Style = new CellStyleData();
            cell.ForceText = false;
            if (cell.IsEffectivelyEmpty) sheet.Cells.Remove((r, c));
        }

        _document.IsDirty = true;
        _grid.RefreshVisuals();
        SyncToolbarFromActiveCell();
        UpdateWindowTitle();
        UpdateUndoRedoButtons();
    }

    private void ApplyStyleToSelection(string description, Action<CellStyleData> mutator)
    {
        var coords = _grid.GetSelectedCoordinates();
        if (coords.Count == 0) return;

        _undoManager.CaptureBeforeChange(_document, description);
        var sheet = _document.ActiveSheet;
        foreach (var (r, c) in coords)
        {
            var cell = sheet.GetOrCreateCell(r, c);
            mutator(cell.Style);
        }

        _document.IsDirty = true;
        _grid.RefreshVisuals();
        SyncToolbarFromActiveCell();
        UpdateWindowTitle();
        UpdateUndoRedoButtons();
    }

    private void ToggleStyleFlag(string description, Action<CellStyleData> toggle)
    {
        var coords = _grid.GetSelectedCoordinates();
        if (coords.Count == 0) return;

        var first = _document.ActiveSheet.GetCell(coords[0].Row, coords[0].Col)?.Style;
        var reference = first?.Clone() ?? new CellStyleData();
        toggle(reference);

        ApplyStyleToSelection(description, s =>
        {
            if (description.Contains("굵게")) s.Bold = reference.Bold;
            else if (description.Contains("기울임")) s.Italic = reference.Italic;
            else if (description.Contains("밑줄")) s.Underline = reference.Underline;
            else if (description.Contains("줄바꿈")) s.WrapText = reference.WrapText;
            else toggle(s);
        });
    }

    private void PickFontColor()
    {
        using var dlg = new ColorDialog { Color = _lastFontColor, FullOpen = true };
        if (dlg.ShowDialog(this) == DialogResult.OK)
        {
            _lastFontColor = dlg.Color;
            string hex = ColorToHex(dlg.Color);
            ApplyStyleToSelection("글자색 변경", s => s.FontColorHex = hex);
        }
    }

    private void PickFillColor()
    {
        using var dlg = new ColorDialog { Color = _lastFillColor, FullOpen = true };
        if (dlg.ShowDialog(this) == DialogResult.OK)
        {
            _lastFillColor = dlg.Color;
            string hex = ColorToHex(dlg.Color);
            ApplyStyleToSelection("배경색 변경", s => s.FillColorHex = hex);
        }
    }

    private void ToggleAllBorders()
    {
        var coords = _grid.GetSelectedCoordinates();
        if (coords.Count == 0) return;

        var first = _document.ActiveSheet.GetCell(coords[0].Row, coords[0].Col)?.Style;
        bool hasBorder = first is not null &&
            (first.BorderTop != CellBorderStyle.None || first.BorderBottom != CellBorderStyle.None);
        var nextBorder = hasBorder ? CellBorderStyle.None : CellBorderStyle.Thin;

        ApplyStyleToSelection(hasBorder ? "테두리 해제" : "테두리 적용", s =>
        {
            s.BorderTop = nextBorder;
            s.BorderBottom = nextBorder;
            s.BorderLeft = nextBorder;
            s.BorderRight = nextBorder;
        });
    }

    private void ToggleTextFormat()
    {
        var coords = _grid.GetSelectedCoordinates();
        if (coords.Count == 0) return;

        var firstCell = _document.ActiveSheet.GetCell(coords[0].Row, coords[0].Col);
        bool turnOn = !(firstCell?.ForceText == true || string.Equals(firstCell?.Style.NumberFormat, "@", StringComparison.Ordinal));

        _undoManager.CaptureBeforeChange(_document, turnOn ? "텍스트 서식(@) 적용" : "일반 서식으로 변경");
        var sheet = _document.ActiveSheet;
        foreach (var (r, c) in coords)
        {
            var cell = sheet.GetOrCreateCell(r, c);
            cell.ForceText = turnOn;
            cell.Style.NumberFormat = turnOn ? "@" : null;
            if (turnOn && cell.ValueKind != CellValueKind.Empty)
            {
                cell.ValueKind = CellValueKind.Text;
                cell.NumericValue = null;
                cell.DisplayValue = cell.RawInput;
            }
        }

        _document.IsDirty = true;
        _grid.RefreshVisuals();
        SyncToolbarFromActiveCell();
        UpdateWindowTitle();
        UpdateUndoRedoButtons();
        SetStatusMessage(turnOn ? "텍스트 서식(@) 적용됨 — 앞자리 0이 그대로 보존됩니다." : "일반 서식으로 전환되었습니다.");
    }

    private void MergeSelectedCells()
    {
        var (minR, maxR, minC, maxC) = _grid.GetSelectionBounds();
        if (minR == maxR && minC == maxC)
        {
            SetStatusMessage("병합하려면 2개 이상의 셀을 선택해 주세요.");
            return;
        }

        _undoManager.CaptureBeforeChange(_document, "셀 병합");
        _document.ActiveSheet.MergeCells(minR, minC, maxR, maxC);
        _document.IsDirty = true;
        _grid.RefreshVisuals();
        UpdateWindowTitle();
        UpdateUndoRedoButtons();
        SetStatusMessage($"셀 병합 완료: {SpreadsheetOperations.FormatCellAddress(minR, minC)}:{SpreadsheetOperations.FormatCellAddress(maxR, maxC)}");
    }

    private void UnmergeSelectedCells()
    {
        var (minR, maxR, minC, maxC) = _grid.GetSelectionBounds();
        _undoManager.CaptureBeforeChange(_document, "셀 병합 해제");
        if (_document.ActiveSheet.UnmergeCells(minR, minC, maxR, maxC))
        {
            _document.IsDirty = true;
            _grid.RefreshVisuals();
            UpdateWindowTitle();
            UpdateUndoRedoButtons();
            SetStatusMessage("셀 병합이 해제되었습니다.");
        }
    }

    private void InsertRowAtSelection(int offset)
    {
        var (minR, _, _, _) = _grid.GetSelectionBounds();
        int targetRow = minR + offset;
        _undoManager.CaptureBeforeChange(_document, "행 삽입");
        _document.ActiveSheet.InsertRow(targetRow);
        _document.IsDirty = true;
        _grid.BindSheet(_document.ActiveSheet);
        _grid.SelectCell(targetRow, 0);
        UpdateWindowTitle();
        UpdateUndoRedoButtons();
        SetStatusMessage($"{targetRow + 1}번 행이 삽입되었습니다.");
    }

    private void DeleteSelectedRows()
    {
        var (minR, maxR, _, _) = _grid.GetSelectionBounds();
        _undoManager.CaptureBeforeChange(_document, "행 삭제");
        for (int r = maxR; r >= minR; r--)
        {
            _document.ActiveSheet.DeleteRow(r);
        }
        _document.IsDirty = true;
        _grid.BindSheet(_document.ActiveSheet);
        _grid.SelectCell(Math.Max(0, minR), 0);
        UpdateWindowTitle();
        UpdateUndoRedoButtons();
        SetStatusMessage($"{maxR - minR + 1}개 행이 삭제되었습니다.");
    }

    private void InsertColumnAtSelection(int offset)
    {
        var (_, _, minC, _) = _grid.GetSelectionBounds();
        int targetCol = minC + offset;
        _undoManager.CaptureBeforeChange(_document, "열 삽입");
        _document.ActiveSheet.InsertColumn(targetCol);
        _document.IsDirty = true;
        _grid.BindSheet(_document.ActiveSheet);
        _grid.SelectCell(0, targetCol);
        UpdateWindowTitle();
        UpdateUndoRedoButtons();
        SetStatusMessage($"{SpreadsheetOperations.ColumnIndexToLetters(targetCol)} 열이 삽입되었습니다.");
    }

    private void DeleteSelectedColumns()
    {
        var (_, _, minC, maxC) = _grid.GetSelectionBounds();
        _undoManager.CaptureBeforeChange(_document, "열 삭제");
        for (int c = maxC; c >= minC; c--)
        {
            _document.ActiveSheet.DeleteColumn(c);
        }
        _document.IsDirty = true;
        _grid.BindSheet(_document.ActiveSheet);
        _grid.SelectCell(0, Math.Max(0, minC));
        UpdateWindowTitle();
        UpdateUndoRedoButtons();
        SetStatusMessage($"{maxC - minC + 1}개 열이 삭제되었습니다.");
    }

    private void AutoFitSelectedColumns()
    {
        var (_, _, minC, maxC) = _grid.GetSelectionBounds();
        for (int c = minC; c <= maxC; c++)
        {
            _grid.AutoFitColumn(c);
        }
        SetStatusMessage("선택한 열의 너비를 내용에 맞게 자동 조정했습니다.");
    }

    private void SortByActiveColumn(bool ascending, bool hasHeaderRow)
    {
        int col = _grid.CurrentCell?.ColumnIndex ?? 0;
        _undoManager.CaptureBeforeChange(_document, ascending ? "오름차순 정렬" : "내림차순 정렬");
        SpreadsheetOperations.SortSheetByColumn(_document.ActiveSheet, col, ascending, hasHeaderRow);
        _document.IsDirty = true;
        RecalculateAndRefresh();
        UpdateWindowTitle();
        UpdateUndoRedoButtons();
        string colLetter = SpreadsheetOperations.ColumnIndexToLetters(col);
        SetStatusMessage($"{colLetter}열 기준 {(ascending ? "오름차순" : "내림차순")} 정렬 완료.");
    }

    private void RebuildSheetTabs()
    {
        _sheetTabFlow.SuspendLayout();
        _sheetTabFlow.Controls.Clear();

        for (int i = 0; i < _document.Sheets.Count; i++)
        {
            int idx = i;
            var sheet = _document.Sheets[i];
            bool isActive = i == _document.ActiveSheetIndex;

            var btn = new Button
            {
                Text = sheet.Name,
                AutoSize = true,
                Height = 25,
                MinimumSize = new Size(72, 25),
                Margin = new Padding(0, 0, 4, 0),
                FlatStyle = FlatStyle.Flat,
                BackColor = isActive ? Color.White : Color.FromArgb(222, 228, 232),
                ForeColor = isActive ? Color.FromArgb(20, 108, 67) : Color.FromArgb(60, 68, 76),
                Font = new Font("맑은 고딕", 8.5f, isActive ? FontStyle.Bold : FontStyle.Regular),
                Cursor = Cursors.Hand
            };
            btn.FlatAppearance.BorderColor = isActive ? Color.FromArgb(33, 115, 70) : Color.FromArgb(190, 198, 204);
            btn.FlatAppearance.BorderSize = 1;

            btn.Click += (_, _) => SwitchSheet(idx);
            btn.ContextMenuStrip = BuildSheetTabContextMenu(idx);
            _sheetTabFlow.Controls.Add(btn);
        }

        _sheetTabFlow.ResumeLayout();
    }

    private ContextMenuStrip BuildSheetTabContextMenu(int sheetIndex)
    {
        var menu = new ContextMenuStrip();
        menu.Items.Add(MakeMenuItem("시트 이름 바꾸기...", Keys.None, () => RenameSheet(sheetIndex)));
        menu.Items.Add(MakeMenuItem("시트 복제", Keys.None, () => DuplicateSheet(sheetIndex)));
        menu.Items.Add(MakeMenuItem("시트 삭제", Keys.None, () => DeleteSheet(sheetIndex)));
        return menu;
    }

    private void SwitchSheet(int sheetIndex)
    {
        if (sheetIndex < 0 || sheetIndex >= _document.Sheets.Count || sheetIndex == _document.ActiveSheetIndex) return;
        if (_grid.IsCurrentCellInEditMode) _grid.EndEdit();

        _document.ActiveSheetIndex = sheetIndex;
        _grid.BindSheet(_document.ActiveSheet);
        RebuildSheetTabs();
        SyncFormulaBarFromActiveCell();
        SyncToolbarFromActiveCell();
        UpdateSelectionStats();
    }

    private void AddNewSheet()
    {
        string defaultName = _document.GenerateUniqueSheetName("Sheet");
        var sheet = new SheetData { Name = defaultName };
        sheet.EnsureGridCapacity();
        _document.Sheets.Add(sheet);
        _document.ActiveSheetIndex = _document.Sheets.Count - 1;
        _document.IsDirty = true;
        _grid.BindSheet(sheet);
        RebuildSheetTabs();
        UpdateWindowTitle();
        SetStatusMessage($"새 시트 '{defaultName}' 추가됨.");
    }

    private void RenameSheet(int sheetIndex)
    {
        var sheet = _document.Sheets[sheetIndex];
        using var dlg = new InputPromptDialog("시트 이름 바꾸기", "새 시트 이름을 입력하세요:", sheet.Name);
        if (dlg.ShowDialog(this) == DialogResult.OK && !string.IsNullOrWhiteSpace(dlg.InputValue))
        {
            string newName = dlg.InputValue;
            if (_document.Sheets.Where((_, i) => i != sheetIndex)
                .Any(s => string.Equals(s.Name, newName, StringComparison.OrdinalIgnoreCase)))
            {
                MessageBox.Show("같은 이름의 시트가 이미 존재합니다.", "이름 변경", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            sheet.Name = newName;
            _document.IsDirty = true;
            RebuildSheetTabs();
            UpdateWindowTitle();
        }
    }

    private void DuplicateSheet(int sheetIndex)
    {
        var copy = _document.Sheets[sheetIndex].Clone();
        copy.Name = _document.GenerateUniqueSheetName($"{copy.Name}_복사");
        _document.Sheets.Insert(sheetIndex + 1, copy);
        _document.ActiveSheetIndex = sheetIndex + 1;
        _document.IsDirty = true;
        _grid.BindSheet(copy);
        RebuildSheetTabs();
        UpdateWindowTitle();
    }

    private void DeleteSheet(int sheetIndex)
    {
        if (_document.Sheets.Count <= 1)
        {
            MessageBox.Show("통합문서에는 최소 1개의 시트가 있어야 합니다.", "시트 삭제", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return;
        }

        string name = _document.Sheets[sheetIndex].Name;
        if (MessageBox.Show($"'{name}' 시트를 삭제하시겠습니까?", "시트 삭제", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
        {
            return;
        }

        _document.Sheets.RemoveAt(sheetIndex);
        _document.ActiveSheetIndex = Math.Clamp(_document.ActiveSheetIndex, 0, _document.Sheets.Count - 1);
        _document.IsDirty = true;
        _grid.BindSheet(_document.ActiveSheet);
        RebuildSheetTabs();
        UpdateWindowTitle();
    }

    private void ShowFindDialog(bool focusReplace)
    {
        if (_findDialog is null || _findDialog.IsDisposed)
        {
            _findDialog = new FindReplaceDialog(focusReplace);
            _findDialog.FindRequested += OnFindRequested;
            _findDialog.ReplaceCurrentRequested += OnReplaceCurrentRequested;
            _findDialog.ReplaceAllRequested += OnReplaceAllRequested;
        }

        if (!_findDialog.Visible)
        {
            _findDialog.Show(this);
        }
        _findDialog.BringToFront();
        _findDialog.FocusInput(focusReplace);
    }

    private void OnFindRequested(SearchOptions options, bool forward)
    {
        if (string.IsNullOrEmpty(options.Query))
        {
            _findDialog?.SetStatus("검색어를 입력하세요.", isError: true);
            return;
        }

        if (!Equals(_lastSearchOptions, options) || _lastSearchMatches.Count == 0)
        {
            _lastSearchMatches = SpreadsheetOperations.FindAll(_document, options);
            _lastSearchOptions = options;
            _lastSearchIndex = forward ? -1 : _lastSearchMatches.Count;
        }

        if (_lastSearchMatches.Count == 0)
        {
            _findDialog?.SetStatus("일치하는 셀을 찾지 못했습니다.", isError: true);
            return;
        }

        _lastSearchIndex = forward
            ? (_lastSearchIndex + 1) % _lastSearchMatches.Count
            : (_lastSearchIndex - 1 + _lastSearchMatches.Count) % _lastSearchMatches.Count;

        var match = _lastSearchMatches[_lastSearchIndex];
        if (match.SheetIndex != _document.ActiveSheetIndex)
        {
            SwitchSheet(match.SheetIndex);
        }
        _grid.SelectCell(match.Row, match.Col);
        _findDialog?.SetStatus(
            $"결과 {_lastSearchIndex + 1} / {_lastSearchMatches.Count} — {match.SheetName}!{SpreadsheetOperations.FormatCellAddress(match.Row, match.Col)}");
    }

    private void OnReplaceCurrentRequested(SearchOptions options, string replacement)
    {
        if (_grid.CurrentCell is null || string.IsNullOrEmpty(options.Query)) return;

        int r = _grid.CurrentCell.RowIndex;
        int c = _grid.CurrentCell.ColumnIndex;
        var cell = _document.ActiveSheet.GetCell(r, c);
        if (cell is null)
        {
            OnFindRequested(options, true);
            return;
        }

        var comparison = options.MatchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        bool matches = options.MatchEntireCell
            ? string.Equals(cell.RawInput, options.Query, comparison)
            : cell.RawInput.Contains(options.Query, comparison);

        if (!matches)
        {
            OnFindRequested(options, true);
            return;
        }

        _undoManager.CaptureBeforeChange(_document, "셀 바꾸기");
        string updated = options.MatchEntireCell
            ? replacement
            : Regex.Replace(
                cell.RawInput,
                Regex.Escape(options.Query),
                replacement.Replace("$", "$$"),
                options.MatchCase ? RegexOptions.None : RegexOptions.IgnoreCase);

        CellInputParser.ApplyUserInput(cell, updated, _document.PreserveLeadingZeros);
        _document.IsDirty = true;
        _lastSearchMatches.Clear();
        RecalculateAndRefresh();
        SyncFormulaBarFromActiveCell();
        UpdateWindowTitle();
        UpdateUndoRedoButtons();
        _findDialog?.SetStatus("현재 셀을 바꾸었습니다.");
        OnFindRequested(options, true);
    }

    private void OnReplaceAllRequested(SearchOptions options, string replacement)
    {
        if (string.IsNullOrEmpty(options.Query))
        {
            _findDialog?.SetStatus("찾을 내용을 입력하세요.", isError: true);
            return;
        }

        _undoManager.CaptureBeforeChange(_document, "모두 바꾸기");
        int count = SpreadsheetOperations.ReplaceAll(_document, options, replacement);
        _lastSearchMatches.Clear();
        if (count > 0)
        {
            RecalculateAndRefresh();
            SyncFormulaBarFromActiveCell();
            UpdateWindowTitle();
            UpdateUndoRedoButtons();
            _findDialog?.SetStatus($"총 {count}개 셀을 바꾸었습니다.");
        }
        else
        {
            _findDialog?.SetStatus("바꿀 일치 항목이 없습니다.", isError: true);
        }
    }

    private void ShowGoToDialog()
    {
        using var dlg = new InputPromptDialog("셀 주소로 이동", "이동할 셀 주소를 입력하세요 (예: A1, D50, AA10):", _cellAddressBox.Text);
        if (dlg.ShowDialog(this) == DialogResult.OK)
        {
            JumpToAddress(dlg.InputValue);
        }
    }

    private void JumpToAddress(string address)
    {
        var match = Regex.Match(address.Trim().ToUpperInvariant(), @"^([A-Z]+)(\d+)$");
        if (!match.Success)
        {
            SetStatusMessage("올바른 셀 주소 형식이 아닙니다 (예: A1, B12, AA5).");
            return;
        }

        int col = SpreadsheetOperations.ColumnLettersToIndex(match.Groups[1].Value);
        if (int.TryParse(match.Groups[2].Value, out int rowNum) && rowNum >= 1 && col >= 0)
        {
            _grid.SelectCell(rowNum - 1, col);
            _grid.Focus();
        }
    }

    private void SetCsvEncoding(string encodingName)
    {
        _document.CsvEncodingName = encodingName;
        SyncCsvEncodingMenuChecks();
        UpdateStatusBar();
        SetStatusMessage($"CSV 저장 인코딩이 '{encodingName}'(으)로 설정되었습니다.");
    }

    private void SyncCsvEncodingMenuChecks()
    {
        string enc = _document.CsvEncodingName.ToLowerInvariant();
        _csvUtf8BomMenu.Checked = enc == "utf-8-bom";
        _csvCp949Menu.Checked = enc is "cp949" or "euc-kr";
        _csvUtf8Menu.Checked = enc == "utf-8";
    }

    private void SyncFormulaBarFromActiveCell()
    {
        if (_suppressFormulaEvents || _grid.CurrentCell is null) return;
        _suppressFormulaEvents = true;
        try
        {
            int r = _grid.CurrentCell.RowIndex;
            int c = _grid.CurrentCell.ColumnIndex;
            _cellAddressBox.Text = SpreadsheetOperations.FormatCellAddress(r, c);
            var cell = _document.ActiveSheet.GetCell(r, c);
            _formulaBox.Text = cell?.RawInput ?? string.Empty;
        }
        finally
        {
            _suppressFormulaEvents = false;
        }
    }

    private void SyncToolbarFromActiveCell()
    {
        if (_grid.CurrentCell is null) return;
        _suppressToolbarEvents = true;
        try
        {
            var cell = _document.ActiveSheet.GetCell(_grid.CurrentCell.RowIndex, _grid.CurrentCell.ColumnIndex);
            var style = cell?.Style ?? new CellStyleData();

            if (_fontCombo.Items.Contains(style.FontName))
            {
                _fontCombo.SelectedItem = style.FontName;
            }
            string sizeStr = ((int)Math.Round(style.FontSize)).ToString(CultureInfo.InvariantCulture);
            if (_fontSizeCombo.Items.Contains(sizeStr))
            {
                _fontSizeCombo.SelectedItem = sizeStr;
            }

            _boldBtn.Checked = style.Bold;
            _italicBtn.Checked = style.Italic;
            _underlineBtn.Checked = style.Underline;
            _alignLeftBtn.Checked = style.HorizontalAlignment == CellHorizontalAlignment.Left;
            _alignCenterBtn.Checked = style.HorizontalAlignment == CellHorizontalAlignment.Center;
            _alignRightBtn.Checked = style.HorizontalAlignment == CellHorizontalAlignment.Right;
            _wrapBtn.Checked = style.WrapText;
            _borderBtn.Checked = style.BorderTop != CellBorderStyle.None || style.BorderBottom != CellBorderStyle.None;
            _textFormatBtn.Checked = cell?.ForceText == true || string.Equals(style.NumberFormat, "@", StringComparison.Ordinal);
        }
        finally
        {
            _suppressToolbarEvents = false;
        }
    }

    private void UpdateWindowTitle()
    {
        string fileName = string.IsNullOrWhiteSpace(_document.FilePath)
            ? "제목 없음"
            : Path.GetFileName(_document.FilePath);
        string dirtyMark = _document.IsDirty ? "*" : string.Empty;
        Text = $"{dirtyMark}{fileName} - {AppTitle}";
    }

    private void UpdateUndoRedoButtons()
    {
        _undoBtn.Enabled = _undoManager.CanUndo;
        _redoBtn.Enabled = _undoManager.CanRedo;
        _undoBtn.ToolTipText = _undoManager.CanUndo ? $"실행 취소: {_undoManager.NextUndoDescription} (Ctrl+Z)" : "실행 취소 (Ctrl+Z)";
        _redoBtn.ToolTipText = _undoManager.CanRedo ? $"다시 실행: {_undoManager.NextRedoDescription} (Ctrl+Y)" : "다시 실행 (Ctrl+Y)";
    }

    private void UpdateStatusBar()
    {
        _statusLeadingZeroLabel.Text = _document.PreserveLeadingZeros ? "앞자리 0 보호: ON" : "앞자리 0 보호: OFF";
        _statusLeadingZeroLabel.ForeColor = _document.PreserveLeadingZeros ? Color.FromArgb(20, 108, 67) : Color.DimGray;

        _statusFormatLabel.Text = _document.Format switch
        {
            ExcelFileFormat.Xls => "XLS (Office 97-2003)",
            ExcelFileFormat.Xlsm => "XLSM (매크로 보존)",
            ExcelFileFormat.Csv => $"CSV ({_document.CsvEncodingName.ToUpperInvariant()})",
            _ => "XLSX (Office 2007~365)"
        };
    }

    private void UpdateSelectionStats()
    {
        var coords = _grid.GetSelectedCoordinates();
        var stats = SpreadsheetOperations.ComputeSelectionStats(_document.ActiveSheet, coords);
        if (stats.NumericCount > 0)
        {
            _statusStatsLabel.Text =
                $"선택: {stats.SelectedCells}셀 | 값: {stats.NonEmptyCount} | 합계: {stats.Sum:#,##0.##} | 평균: {stats.Average:#,##0.##}";
        }
        else
        {
            _statusStatsLabel.Text = $"선택: {stats.SelectedCells}셀 | 값: {stats.NonEmptyCount}";
        }
    }

    private void ShowPrintOptionsDialog()
    {
        if (_grid.IsCurrentCellInEditMode) _grid.EndEdit();

        var bounds = _grid.GetSelectionBounds();
        bool hasMultiCell = bounds.MinRow != bounds.MaxRow || bounds.MinCol != bounds.MaxCol;

        using var dlg = new PrintOptionsDialog(_printer.Settings, hasMultiCell);
        dlg.PaperSetupRequested += () => _printer.ShowNativePageSetup(dlg);

        if (dlg.ShowDialog(this) != DialogResult.OK) return;

        _printer.UpdateSettings(dlg.ResultSettings);
        switch (dlg.SelectedAction)
        {
            case PrintOptionsDialogAction.Preview:
                ShowPrintPreview();
                break;
            case PrintOptionsDialogAction.Print:
                ShowPrintDialog();
                break;
            case PrintOptionsDialogAction.ApplyOnly:
                SetStatusMessage("인쇄 및 페이지 설정이 저장되었습니다.");
                break;
        }
    }

    private void ShowPrintPreview()
    {
        if (_grid.IsCurrentCellInEditMode) _grid.EndEdit();
        _printer.ShowPrintPreview(this, _document, _grid.GetSelectionBounds());
    }

    private void ShowPrintDialog()
    {
        if (_grid.IsCurrentCellInEditMode) _grid.EndEdit();
        if (_printer.ShowPrintDialog(this, _document, _grid.GetSelectionBounds()))
        {
            SetStatusMessage($"인쇄 작업이 프린터로 전송되었습니다 ({_document.ActiveSheet.Name}).");
        }
    }

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            _printer.Dispose();
        }
        base.Dispose(disposing);
    }

    private void SetStatusMessage(string msg) => _statusMessageLabel.Text = msg;

    private static void ShowHelpDialog()
    {
        MessageBox.Show(
            "만능 엑셀 편집기 (Universal Excel Editor) v1.1\n\n" +
            "[오피스 버전 무관 호환성]\n" +
            "• Microsoft Office가 설치되어 있지 않아도 단독 실행됩니다.\n" +
            "• Excel 97~2003 (.xls), Excel 2007~365 (.xlsx), 매크로 문서 (.xlsm), CSV(.csv)를 모두 열고 저장할 수 있습니다.\n" +
            "• 파일 형식을 변환 저장할 수 있습니다 (예: .xls ↔ .xlsx ↔ .csv).\n" +
            "• 한국어 CSV(UTF-8 BOM / CP949) 인코딩을 자동 감지합니다.\n" +
            "• 앞자리 0(예: 00123, 010..., 13자리 바코드)이 숫자로 잘리지 않도록 자동 보존합니다.\n" +
            "• 인쇄 미리보기, 페이지 설정(가로/세로, 한 페이지 너비 맞춤, 제목 행 반복), 프린터 및 PDF 출력 지원.\n\n" +
            "[주요 단축키]\n" +
            "• Ctrl+N / O / S / Shift+S : 새 파일 / 열기 / 저장 / 다른 이름으로 저장\n" +
            "• Ctrl+P / Ctrl+Shift+P : 인쇄 / 인쇄 미리보기\n" +
            "• Ctrl+Z / Y : 실행 취소 / 다시 실행\n" +
            "• Ctrl+C / X / V : 복사 / 잘라내기 / 붙여넣기 (엑셀과 호환)\n" +
            "• Ctrl+F / H / G : 찾기 / 바꾸기 / 셀 주소 이동\n" +
            "• Ctrl+B / I / U : 굵게 / 기울임 / 밑줄\n" +
            "• F2 : 현재 셀 편집 | F9 : 수식 모두 다시 계산",
            "도움말 및 호환성 안내",
            MessageBoxButtons.OK,
            MessageBoxIcon.Information);
    }

    private static ToolStripMenuItem MakeMenuItem(string text, Keys shortcut, Action onClick)
    {
        var item = new ToolStripMenuItem(text)
        {
            ShortcutKeys = shortcut
        };
        item.Click += (_, _) => onClick();
        return item;
    }

    private static ToolStripButton MakeToolButton(string text, string tooltip, Action onClick)
    {
        var btn = new ToolStripButton(text)
        {
            ToolTipText = tooltip,
            DisplayStyle = ToolStripItemDisplayStyle.Text
        };
        btn.Click += (_, _) => onClick();
        return btn;
    }

    private static ToolStripButton MakeToggleButton(string text, string tooltip, FontStyle style, Action onClick)
    {
        var btn = new ToolStripButton(text)
        {
            ToolTipText = tooltip,
            DisplayStyle = ToolStripItemDisplayStyle.Text,
            Font = new Font("맑은 고딕", 9f, style),
            CheckOnClick = false
        };
        btn.Click += (_, _) => onClick();
        return btn;
    }

    private static string ColorToHex(Color color) => $"#{color.R:X2}{color.G:X2}{color.B:X2}";
}
