using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Net;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml.Linq;

namespace MdToPdfApp
{
    static class Program
    {
        [STAThread]
        static void Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainForm(args));
        }
    }

    public class MainForm : Form
    {
        private ListBox fileListBox;
        private TextBox logBox;
        private DarkProgressBar progressBar;
        private Label statusLabel;
        private Label dropHintLabel;
        private Button btnAddFiles;
        private Button btnAddFolder;
        private Button btnClear;
        private Button btnOpenDir;
        private Button btnConvert;
        private DarkCheckBox chkOverwrite;
        private DarkCheckBox chkOpenAfter;
        private DarkNumberBox numWorkers;

        // Customizable PDF layout parameters
        private DarkNumberBox numBodyFont;
        private DarkNumberBox numTableFont;
        private DarkNumberBox numLineHeight;
        private DarkNumberBox numMarginV;
        private DarkNumberBox numMarginH;
        private DarkComboBox cmbPaper;
        private DarkNumberBox numMinFormulaScale;
        private DarkCheckBox chkCompactTable;
        private Button btnShading;
        private Button btnMdRules;
        private Button btnWordRules;
        private Button btnResetParams;
        private ShadingConfig currentShading = ShadingConfig.Load();
        private MdOptions currentMdOpts = MdOptions.Load();
        private WordOptions currentWordOpts = WordOptions.Load();

        // Skin switcher & layout refs for instant live theming
        private Panel headerPanel;
        private Label titleLbl;
        private Label subLbl;
        private Label themeLbl;
        private Button btnHelp;
        private DarkComboBox cmbTheme;
        private Panel toolbarPanel;
        private Panel optionsPanel;
        private Label workerLbl;
        private Label tipLbl;
        private Panel paramPanel;
        private DarkGroupBox grpParams;
        private Panel bottomPanel;
        private SplitContainer splitContainer;
        private Panel listWrapper;
        private Label listLbl;
        private Panel logWrapper;
        private Label logLbl;
        private readonly List<Label> paramLabels = new List<Label>();
        private ThemePalette currentTheme = ThemePalette.CreateDark();
        private bool isInitializingTheme = false;

        private readonly List<string> targetFiles = new List<string>();
        private readonly HashSet<string> targetSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private bool isBusy = false;
        private string lastOutputDir = null;

        public MainForm(string[] initialArgs)
        {
            InitializeComponent();
            ApplyOptionsToUi(PdfOptions.Load());
            if (initialArgs != null && initialArgs.Length > 0)
            {
                AddPaths(initialArgs);
                if (targetFiles.Count > 0)
                {
                    this.Shown += delegate { StartConvert(); };
                }
            }
        }

        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        [DllImport("uxtheme.dll", ExactSpelling = true, CharSet = CharSet.Unicode)]
        private static extern int SetWindowTheme(IntPtr hwnd, string pszSubAppName, string pszSubIdList);

        // Current theme color shortcuts (updated live by ApplyTheme)
        private static Color ColBgMain = Color.FromArgb(34, 36, 40);
        private static Color ColBgHeader = Color.FromArgb(38, 40, 44);
        private static Color ColBgPanel = Color.FromArgb(46, 49, 54);
        private static Color ColBgAltPanel = Color.FromArgb(40, 42, 46);
        private static Color ColBgInput = Color.FromArgb(36, 38, 42);
        private static Color ColBgLog = Color.FromArgb(32, 34, 38);
        private static Color ColBtnSec = Color.FromArgb(66, 70, 77);
        private static Color ColBtnSecHover = Color.FromArgb(84, 89, 98);
        private static Color ColBtnDisabled = Color.FromArgb(52, 55, 61);
        private static Color ColBtnPrimary = Color.FromArgb(37, 99, 235);
        private static Color ColBtnPrimaryHover = Color.FromArgb(29, 78, 216);
        private static Color ColBorder = Color.FromArgb(92, 97, 106);
        private static Color ColBorderSubtle = Color.FromArgb(74, 78, 86);
        private static Color ColTextMain = Color.FromArgb(242, 243, 245);
        private static Color ColTextSub = Color.FromArgb(205, 209, 215);
        private static Color ColTextMuted = Color.FromArgb(152, 158, 168);
        private static Color ColTextDisabled = Color.FromArgb(158, 164, 174);

        private void ApplyScrollBarTheme(Control c, bool dark)
        {
            if (c == null) return;
            Action apply = delegate
            {
                try { SetWindowTheme(c.Handle, dark ? "DarkMode_Explorer" : "", null); } catch { }
            };
            if (c.IsHandleCreated) apply();
            else c.HandleCreated += delegate { apply(); };
        }

        private void ApplyTitleBarTheme(bool dark)
        {
            try
            {
                if (!this.IsHandleCreated) return;
                int useDark = dark ? 1 : 0;
                if (DwmSetWindowAttribute(this.Handle, 20, ref useDark, sizeof(int)) != 0)
                {
                    DwmSetWindowAttribute(this.Handle, 19, ref useDark, sizeof(int));
                }
            }
            catch { }
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            ApplyTitleBarTheme(currentTheme != null && currentTheme.UseDarkChrome);
        }

        private void InitializeComponent()
        {
            this.Text = "Markdown / Word 转 PDF 工具";
            try { this.Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }
            this.Size = new Size(980, 720);
            this.MinimumSize = new Size(900, 620);
            this.StartPosition = FormStartPosition.CenterScreen;
            this.Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Regular);
            this.BackColor = ColBgMain;
            this.ForeColor = ColTextMain;
            this.AllowDrop = true;
            this.DragEnter += OnDragEnterHandler;
            this.DragDrop += OnDragDropHandler;

            // Header panel
            headerPanel = new Panel();
            headerPanel.Dock = DockStyle.Top;
            headerPanel.Height = 64;
            headerPanel.BackColor = ColBgHeader;
            headerPanel.Padding = new Padding(18, 10, 16, 10);

            titleLbl = new Label();
            titleLbl.Text = "Markdown / Word 转 PDF 工具";
            titleLbl.ForeColor = Color.FromArgb(241, 245, 249);
            titleLbl.Font = new Font("Microsoft YaHei UI", 14f, FontStyle.Bold);
            titleLbl.AutoSize = true;
            titleLbl.Location = new Point(18, 10);

            subLbl = new Label();
            subLbl.Text = "支持 .md / .docx / .doc 统一排版、表格、公式及底纹分页规则  |  输出到原文件同目录";
            subLbl.ForeColor = Color.FromArgb(161, 161, 170);
            subLbl.Font = new Font("Microsoft YaHei UI", 8.5f, FontStyle.Regular);
            subLbl.AutoSize = true;
            subLbl.Location = new Point(20, 38);

            FlowLayoutPanel themeBox = new FlowLayoutPanel();
            themeBox.Dock = DockStyle.Right;
            themeBox.AutoSize = true;
            themeBox.FlowDirection = FlowDirection.LeftToRight;
            themeBox.WrapContents = false;
            themeBox.Padding = new Padding(0, 11, 2, 0);
            themeBox.BackColor = Color.Transparent;

            themeLbl = new Label();
            themeLbl.Text = "皮肤：";
            themeLbl.ForeColor = Color.FromArgb(203, 213, 225);
            themeLbl.Font = new Font("Microsoft YaHei UI", 8.8f, FontStyle.Regular);
            themeLbl.AutoSize = true;
            themeLbl.Margin = new Padding(0, 4, 2, 0);

            cmbTheme = new DarkComboBox();
            cmbTheme.Items.AddRange(new object[] { "石墨深色", "经典浅色 (V8)", "柔和雾灰" });
            cmbTheme.SelectedIndex = 0;
            cmbTheme.Width = 118;
            cmbTheme.Margin = new Padding(0, 1, 0, 0);
            cmbTheme.SelectedIndexChanged += delegate
            {
                if (isInitializingTheme) return;
                string id = GetSelectedThemeId();
                ApplyTheme(id);
                PdfOptions cur = ReadOptionsFromUi();
                cur.Save();
            };

            btnHelp = MakeButton("使用教程", Point.Empty, new Size(76, 26), ColBtnSec, ColTextMain);
            btnHelp.Font = new Font("Microsoft YaHei UI", 8.5f, FontStyle.Regular);
            btnHelp.Margin = new Padding(0, 0, 12, 0);
            btnHelp.Click += delegate { OpenHelpDialog(); };

            themeBox.Controls.Add(btnHelp);
            themeBox.Controls.Add(themeLbl);
            themeBox.Controls.Add(cmbTheme);

            headerPanel.Controls.Add(titleLbl);
            headerPanel.Controls.Add(subLbl);
            headerPanel.Controls.Add(themeBox);

            // Toolbar panel (use Dock so buttons never clip off-screen at any width/DPI)
            toolbarPanel = new Panel();
            toolbarPanel.Dock = DockStyle.Top;
            toolbarPanel.Height = 54;
            toolbarPanel.BackColor = ColBgPanel;
            toolbarPanel.Padding = new Padding(14, 10, 14, 10);

            FlowLayoutPanel leftBtns = new FlowLayoutPanel();
            leftBtns.Dock = DockStyle.Fill;
            leftBtns.FlowDirection = FlowDirection.LeftToRight;
            leftBtns.WrapContents = false;
            leftBtns.Margin = new Padding(0);
            leftBtns.Padding = new Padding(0);

            btnAddFiles = MakeButton("选择文件 (MD/Word)", Point.Empty, new Size(156, 34), ColBtnSec, ColTextMain);
            btnAddFiles.Margin = new Padding(0, 0, 8, 0);
            btnAddFiles.Click += delegate { PickFiles(); };

            btnAddFolder = MakeButton("选择文件夹", Point.Empty, new Size(112, 34), ColBtnSec, ColTextMain);
            btnAddFolder.Margin = new Padding(0, 0, 8, 0);
            btnAddFolder.Click += delegate { PickFolder(); };

            btnClear = MakeButton("清空列表", Point.Empty, new Size(92, 34), ColBtnSec, ColTextSub);
            btnClear.Margin = new Padding(0, 0, 8, 0);
            btnClear.Click += delegate { ClearFiles(); };

            btnOpenDir = MakeButton("打开输出目录", Point.Empty, new Size(116, 34), ColBtnDisabled, ColTextDisabled);
            btnOpenDir.FlatAppearance.BorderColor = ColBorderSubtle;
            btnOpenDir.Margin = new Padding(0, 0, 8, 0);
            btnOpenDir.Enabled = false;
            btnOpenDir.Click += delegate { OpenOutputDir(); };

            leftBtns.Controls.AddRange(new Control[] { btnAddFiles, btnAddFolder, btnClear, btnOpenDir });

            btnConvert = MakeButton("开始转换", Point.Empty, new Size(126, 34), ColBtnPrimary, Color.White);
            btnConvert.Dock = DockStyle.Right;
            btnConvert.Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold);
            btnConvert.Click += delegate { StartConvert(); };

            toolbarPanel.Controls.Add(leftBtns);
            toolbarPanel.Controls.Add(btnConvert);

            // Options row
            optionsPanel = new Panel();
            optionsPanel.Dock = DockStyle.Top;
            optionsPanel.Height = 38;
            optionsPanel.BackColor = ColBgAltPanel;
            optionsPanel.Padding = new Padding(14, 6, 14, 6);

            FlowLayoutPanel leftOpts = new FlowLayoutPanel();
            leftOpts.Dock = DockStyle.Fill;
            leftOpts.FlowDirection = FlowDirection.LeftToRight;
            leftOpts.WrapContents = false;

            chkOverwrite = new DarkCheckBox();
            chkOverwrite.Text = "覆盖已存在的同名 PDF";
            chkOverwrite.ForeColor = ColTextMain;
            chkOverwrite.Checked = true;
            chkOverwrite.AutoSize = true;
            chkOverwrite.Margin = new Padding(2, 4, 18, 0);

            chkOpenAfter = new DarkCheckBox();
            chkOpenAfter.Text = "转换完成后打开目录";
            chkOpenAfter.ForeColor = ColTextMain;
            chkOpenAfter.Checked = false;
            chkOpenAfter.AutoSize = true;
            chkOpenAfter.Margin = new Padding(0, 4, 18, 0);

            workerLbl = new Label();
            workerLbl.Text = "并发线程：";
            workerLbl.ForeColor = ColTextSub;
            workerLbl.AutoSize = true;
            workerLbl.Margin = new Padding(0, 6, 4, 0);

            numWorkers = new DarkNumberBox(1m, 8m, 1m, 0, 4m, 64);
            numWorkers.Margin = new Padding(0, 1, 0, 0);

            leftOpts.Controls.AddRange(new Control[] { chkOverwrite, chkOpenAfter, workerLbl, numWorkers });

            tipLbl = new Label();
            tipLbl.Text = "支持直接拖入 .md / .docx / .doc 或文件夹";
            tipLbl.ForeColor = ColTextMuted;
            tipLbl.Font = new Font("Microsoft YaHei UI", 8.5f, FontStyle.Regular);
            tipLbl.Dock = DockStyle.Right;
            tipLbl.TextAlign = ContentAlignment.MiddleRight;
            tipLbl.AutoSize = true;

            optionsPanel.Controls.Add(leftOpts);
            optionsPanel.Controls.Add(tipLbl);

            // Layout parameters panel (customizable by user)
            paramPanel = new Panel();
            paramPanel.Dock = DockStyle.Top;
            paramPanel.Height = 114;
            paramPanel.BackColor = ColBgPanel;
            paramPanel.Padding = new Padding(14, 6, 14, 8);

            grpParams = new DarkGroupBox();
            grpParams.Text = "排版参数（可自行调整，自动记忆）";
            grpParams.Dock = DockStyle.Fill;
            grpParams.Padding = new Padding(10, 16, 10, 6);
            grpParams.Font = new Font("Microsoft YaHei UI", 8.5f, FontStyle.Regular);
            grpParams.ForeColor = ColTextSub;
            grpParams.BackColor = ColBgPanel;
            grpParams.BorderColor = ColBorder;

            FlowLayoutPanel row1 = new FlowLayoutPanel();
            row1.Dock = DockStyle.Top;
            row1.Height = 36;
            row1.FlowDirection = FlowDirection.LeftToRight;
            row1.WrapContents = false;
            row1.Padding = new Padding(2, 4, 2, 2);

            numBodyFont = MakeDecimalUpDown(6.0m, 16.0m, 0.5m, 1, 9.0m, 68);
            numTableFont = MakeDecimalUpDown(6.0m, 16.0m, 0.5m, 1, 9.0m, 68);
            numLineHeight = MakeDecimalUpDown(1.10m, 2.50m, 0.05m, 2, 1.65m, 72);
            numMarginV = MakeDecimalUpDown(5m, 40m, 1m, 0, 16m, 62);
            numMarginH = MakeDecimalUpDown(5m, 40m, 1m, 0, 15m, 62);

            row1.Controls.Add(MakeParamLabel("正文字号(pt):"));
            row1.Controls.Add(numBodyFont);
            row1.Controls.Add(MakeParamLabel("表格字号(pt):"));
            row1.Controls.Add(numTableFont);
            row1.Controls.Add(MakeParamLabel("行间距:"));
            row1.Controls.Add(numLineHeight);
            row1.Controls.Add(MakeParamLabel("上下边距(mm):"));
            row1.Controls.Add(numMarginV);
            row1.Controls.Add(MakeParamLabel("左右边距(mm):"));
            row1.Controls.Add(numMarginH);

            FlowLayoutPanel row2 = new FlowLayoutPanel();
            row2.Dock = DockStyle.Top;
            row2.Height = 38;
            row2.FlowDirection = FlowDirection.LeftToRight;
            row2.WrapContents = false;
            row2.Padding = new Padding(2, 5, 2, 2);

            cmbPaper = new DarkComboBox();
            cmbPaper.Items.AddRange(new object[] { "A4", "A5", "B5", "Letter" });
            cmbPaper.SelectedIndex = 0;
            cmbPaper.Width = 78;
            cmbPaper.Margin = new Padding(0, 1, 14, 0);

            numMinFormulaScale = MakeDecimalUpDown(25m, 100m, 5m, 0, 35m, 68);

            chkCompactTable = new DarkCheckBox();
            chkCompactTable.Text = "表格短列紧凑";
            chkCompactTable.ForeColor = ColTextMain;
            chkCompactTable.Checked = true;
            chkCompactTable.AutoSize = true;
            chkCompactTable.Margin = new Padding(4, 4, 14, 0);

            btnShading = MakeButton("底纹与分页...", Point.Empty, new Size(94, 26), ColBtnSec, ColTextMain);
            btnShading.Font = new Font("Microsoft YaHei UI", 8.5f, FontStyle.Regular);
            btnShading.Margin = new Padding(4, 0, 4, 0);
            btnShading.Click += delegate { OpenShadingDialog(); };

            btnMdRules = MakeButton("MD规则...", Point.Empty, new Size(80, 26), ColBtnSec, ColTextMain);
            btnMdRules.Font = new Font("Microsoft YaHei UI", 8.5f, FontStyle.Regular);
            btnMdRules.Margin = new Padding(4, 0, 4, 0);
            btnMdRules.Click += delegate { OpenMdRulesDialog(); };

            btnWordRules = MakeButton("Word规则...", Point.Empty, new Size(86, 26), ColBtnSec, ColTextMain);
            btnWordRules.Font = new Font("Microsoft YaHei UI", 8.5f, FontStyle.Regular);
            btnWordRules.Margin = new Padding(4, 0, 4, 0);
            btnWordRules.Click += delegate { OpenWordRulesDialog(); };

            btnResetParams = MakeButton("恢复默认", Point.Empty, new Size(76, 26), ColBtnSec, ColTextMain);
            btnResetParams.Font = new Font("Microsoft YaHei UI", 8.5f, FontStyle.Regular);
            btnResetParams.Margin = new Padding(4, 0, 0, 0);
            btnResetParams.Click += delegate
            {
                ApplyOptionsToUi(PdfOptions.CreateDefault());
                AppendLog("排版参数已恢复默认。");
            };

            row2.Controls.Add(MakeParamLabel("纸张:"));
            row2.Controls.Add(cmbPaper);
            row2.Controls.Add(MakeParamLabel("超长公式最小缩放(%):"));
            row2.Controls.Add(numMinFormulaScale);
            row2.Controls.Add(chkCompactTable);
            row2.Controls.Add(btnShading);
            row2.Controls.Add(btnMdRules);
            row2.Controls.Add(btnWordRules);
            row2.Controls.Add(btnResetParams);

            grpParams.Controls.Add(row2);
            grpParams.Controls.Add(row1);
            paramPanel.Controls.Add(grpParams);

            // Bottom status panel
            bottomPanel = new Panel();
            bottomPanel.Dock = DockStyle.Bottom;
            bottomPanel.Height = 56;
            bottomPanel.BackColor = ColBgPanel;
            bottomPanel.Padding = new Padding(16, 8, 16, 8);

            statusLabel = new Label();
            statusLabel.Text = "就绪 — 请添加 .md 文件或文件夹，或直接拖入窗口";
            statusLabel.ForeColor = ColTextSub;
            statusLabel.AutoSize = false;
            statusLabel.Dock = DockStyle.Top;
            statusLabel.Height = 20;

            progressBar = new DarkProgressBar();
            progressBar.Dock = DockStyle.Bottom;
            progressBar.Height = 14;
            progressBar.Minimum = 0;
            progressBar.Maximum = 100;
            progressBar.Value = 0;

            bottomPanel.Controls.Add(statusLabel);
            bottomPanel.Controls.Add(progressBar);

            // Center split container (file list + log)
            splitContainer = new SplitContainer();
            splitContainer.Dock = DockStyle.Fill;
            splitContainer.Orientation = Orientation.Horizontal;
            splitContainer.SplitterDistance = 210;
            splitContainer.SplitterWidth = 6;
            splitContainer.BackColor = ColBgMain;
            splitContainer.Padding = new Padding(14, 10, 14, 10);

            // Top: file list
            listWrapper = new Panel();
            listWrapper.Dock = DockStyle.Fill;
            listWrapper.BackColor = ColBgPanel;

            listLbl = new Label();
            listLbl.Text = "待转换文件列表（可直接拖放文件/文件夹到此处）";
            listLbl.Font = new Font("Microsoft YaHei UI", 9f, FontStyle.Bold);
            listLbl.ForeColor = ColTextMain;
            listLbl.Dock = DockStyle.Top;
            listLbl.Height = 24;
            listLbl.Padding = new Padding(6, 4, 0, 0);

            fileListBox = new ListBox();
            fileListBox.Dock = DockStyle.Fill;
            fileListBox.BorderStyle = BorderStyle.FixedSingle;
            fileListBox.BackColor = ColBgInput;
            fileListBox.ForeColor = ColTextMain;
            fileListBox.HorizontalScrollbar = true;
            fileListBox.AllowDrop = true;
            fileListBox.DragEnter += OnDragEnterHandler;
            fileListBox.DragDrop += OnDragDropHandler;
            ApplyScrollBarTheme(fileListBox, true);

            dropHintLabel = new Label();
            dropHintLabel.Text = "将 .md / .docx / .doc 文件或文件夹拖放到此处\n或点击上方「选择文件 (MD/Word)」/「选择文件夹」";
            dropHintLabel.ForeColor = ColTextMuted;
            dropHintLabel.TextAlign = ContentAlignment.MiddleCenter;
            dropHintLabel.Font = new Font("Microsoft YaHei UI", 10.5f, FontStyle.Regular);
            dropHintLabel.BackColor = ColBgInput;
            dropHintLabel.Dock = DockStyle.Fill;
            dropHintLabel.AllowDrop = true;
            dropHintLabel.DragEnter += OnDragEnterHandler;
            dropHintLabel.DragDrop += OnDragDropHandler;

            Panel listInner = new Panel();
            listInner.Dock = DockStyle.Fill;
            listInner.Controls.Add(fileListBox);
            listInner.Controls.Add(dropHintLabel);
            dropHintLabel.BringToFront();

            listWrapper.Controls.Add(listInner);
            listWrapper.Controls.Add(listLbl);

            // Bottom: log output
            logWrapper = new Panel();
            logWrapper.Dock = DockStyle.Fill;
            logWrapper.BackColor = ColBgPanel;

            logLbl = new Label();
            logLbl.Text = "转换日志";
            logLbl.Font = new Font("Microsoft YaHei UI", 9f, FontStyle.Bold);
            logLbl.ForeColor = ColTextMain;
            logLbl.Dock = DockStyle.Top;
            logLbl.Height = 24;
            logLbl.Padding = new Padding(6, 4, 0, 0);

            logBox = new TextBox();
            logBox.Dock = DockStyle.Fill;
            logBox.Multiline = true;
            logBox.ReadOnly = true;
            logBox.ScrollBars = ScrollBars.Vertical;
            logBox.BackColor = ColBgLog;
            logBox.ForeColor = ColTextSub;
            logBox.Font = new Font("Microsoft YaHei UI", 8.8f, FontStyle.Regular);
            logBox.BorderStyle = BorderStyle.FixedSingle;
            ApplyScrollBarTheme(logBox, true);

            logWrapper.Controls.Add(logBox);
            logWrapper.Controls.Add(logLbl);

            splitContainer.Panel1.Controls.Add(listWrapper);
            splitContainer.Panel2.Controls.Add(logWrapper);

            // Add controls in proper dock order
            this.Controls.Add(splitContainer);
            this.Controls.Add(paramPanel);
            this.Controls.Add(optionsPanel);
            this.Controls.Add(toolbarPanel);
            this.Controls.Add(headerPanel);
            this.Controls.Add(bottomPanel);
        }

        private string GetSelectedThemeId()
        {
            if (cmbTheme == null) return "dark";
            if (cmbTheme.SelectedIndex == 1) return "v8";
            if (cmbTheme.SelectedIndex == 2) return "fog";
            return "dark";
        }

        private void ApplyTheme(string themeId)
        {
            ThemePalette t = ThemePalette.FromId(themeId);
            currentTheme = t;

            ColBgMain = t.BgMain;
            ColBgHeader = t.BgHeader;
            ColBgPanel = t.BgPanel;
            ColBgAltPanel = t.BgAltPanel;
            ColBgInput = t.BgInput;
            ColBgLog = t.BgLog;
            ColBtnSec = t.BtnSec;
            ColBtnSecHover = t.BtnSecHover;
            ColBtnDisabled = t.BtnDisabled;
            ColBtnPrimary = t.BtnPrimary;
            ColBtnPrimaryHover = t.BtnPrimaryHover;
            ColBorder = t.Border;
            ColBorderSubtle = t.BorderSubtle;
            ColTextMain = t.TextMain;
            ColTextSub = t.TextSub;
            ColTextMuted = t.TextMuted;
            ColTextDisabled = t.TextDisabled;

            this.BackColor = t.BgMain;
            this.ForeColor = t.TextMain;

            headerPanel.BackColor = t.BgHeader;
            titleLbl.ForeColor = t.HeaderTitle;
            subLbl.ForeColor = t.HeaderSub;
            themeLbl.ForeColor = t.HeaderSub;

            cmbTheme.ApplyColors(t.HeaderComboBg, t.HeaderComboArrowBg, t.HeaderComboBorder, t.HeaderTitle, t.BtnPrimary);

            toolbarPanel.BackColor = t.BgPanel;
            optionsPanel.BackColor = t.BgAltPanel;
            paramPanel.BackColor = t.BgPanel;
            bottomPanel.BackColor = t.BgPanel;
            splitContainer.BackColor = t.BgMain;
            listWrapper.BackColor = t.BgCard;
            logWrapper.BackColor = t.BgCard;

            grpParams.BackColor = t.BgPanel;
            grpParams.ForeColor = t.TextSub;
            grpParams.BorderColor = t.Border;
            grpParams.Invalidate();

            workerLbl.ForeColor = t.TextSub;
            tipLbl.ForeColor = t.TextMuted;
            statusLabel.ForeColor = t.TextSub;
            listLbl.ForeColor = t.TextMain;
            logLbl.ForeColor = t.TextMain;
            dropHintLabel.BackColor = t.BgInput;
            dropHintLabel.ForeColor = t.TextMuted;

            fileListBox.BackColor = t.BgInput;
            fileListBox.ForeColor = t.TextMain;
            logBox.BackColor = t.BgLog;
            logBox.ForeColor = t.TextSub;

            foreach (Label lbl in paramLabels) lbl.ForeColor = t.TextSub;

            ApplyCheckColors(chkOverwrite, t);
            ApplyCheckColors(chkOpenAfter, t);
            ApplyCheckColors(chkCompactTable, t);

            progressBar.TrackColor = t.ProgressTrack;
            progressBar.BorderColor = t.Border;
            progressBar.FillColor = t.BtnPrimary;
            progressBar.Invalidate();

            cmbPaper.ApplyColors(t.BgInput, t.SpinnerBg, t.Border, t.TextMain, t.BtnPrimary);

            DarkNumberBox[] nums = new DarkNumberBox[] { numWorkers, numBodyFont, numTableFont, numLineHeight, numMarginV, numMarginH, numMinFormulaScale };
            foreach (DarkNumberBox nb in nums)
            {
                nb.ApplyColors(t.BgInput, t.TextMain, t.SpinnerBg, t.SpinnerHover, t.SpinnerArrow, t.Border);
            }

            StyleSecButton(btnAddFiles, true, t);
            StyleSecButton(btnAddFolder, true, t);
            StyleSecButton(btnClear, true, t);
            StyleSecButton(btnShading, true, t);
            StyleSecButton(btnMdRules, true, t);
            StyleSecButton(btnWordRules, true, t);
            StyleSecButton(btnResetParams, true, t);
            if (btnHelp != null) StyleSecButton(btnHelp, true, t);
            StyleSecButton(btnOpenDir, btnOpenDir.Enabled, t);

            btnConvert.BackColor = t.BtnPrimary;
            btnConvert.ForeColor = Color.White;
            btnConvert.FlatAppearance.MouseOverBackColor = t.BtnPrimaryHover;

            ApplyTitleBarTheme(t.UseDarkChrome);
            ApplyScrollBarTheme(fileListBox, t.UseDarkChrome);
            ApplyScrollBarTheme(logBox, t.UseDarkChrome);

            this.Invalidate(true);
        }

        private static void ApplyCheckColors(DarkCheckBox cb, ThemePalette t)
        {
            cb.ForeColor = t.TextMain;
            cb.BoxBg = t.CheckBg;
            cb.BoxHoverBg = t.CheckHoverBg;
            cb.BoxBorder = t.CheckBorder;
            cb.BoxHoverBorder = t.CheckHoverBorder;
            cb.CheckedBg = t.BtnPrimary;
            cb.Invalidate();
        }

        private static void StyleSecButton(Button btn, bool enabledStyle, ThemePalette t)
        {
            btn.BackColor = enabledStyle ? t.BtnSec : t.BtnDisabled;
            btn.ForeColor = enabledStyle ? t.TextMain : t.TextDisabled;
            btn.FlatAppearance.BorderColor = enabledStyle ? t.Border : t.BorderSubtle;
            btn.FlatAppearance.MouseOverBackColor = t.BtnSecHover;
            btn.Invalidate();
        }

        private Label MakeParamLabel(string text)
        {
            Label l = new Label();
            l.Text = text;
            l.ForeColor = ColTextSub;
            l.AutoSize = true;
            l.Margin = new Padding(0, 4, 3, 0);
            paramLabels.Add(l);
            return l;
        }

        private DarkNumberBox MakeDecimalUpDown(decimal min, decimal max, decimal inc, int decimals, decimal val, int width)
        {
            DarkNumberBox n = new DarkNumberBox(min, max, inc, decimals, val, width);
            n.Margin = new Padding(0, 1, 12, 0);
            return n;
        }

        private void OpenHelpDialog()
        {
            using (HelpDialog dlg = new HelpDialog(currentTheme))
            {
                dlg.ShowDialog(this);
            }
        }

        private void OpenShadingDialog()
        {
            using (ShadingDialog dlg = new ShadingDialog(currentShading, currentTheme))
            {
                if (dlg.ShowDialog(this) == DialogResult.OK)
                {
                    currentShading = dlg.ResultConfig;
                    currentShading.Save();
                    AppendLog(string.Format("底纹规则已保存（共 {0} 条关键字规则）。", currentShading.Rules.Count));
                }
            }
        }

        private void OpenMdRulesDialog()
        {
            string sampleMd = targetFiles.FirstOrDefault(f => string.Equals(Path.GetExtension(f), ".md", StringComparison.OrdinalIgnoreCase)) ?? "";
            using (MdOptionsDialog dlg = new MdOptionsDialog(currentMdOpts, sampleMd, currentTheme))
            {
                if (dlg.ShowDialog(this) == DialogResult.OK)
                {
                    currentMdOpts = dlg.ResultOptions;
                    currentMdOpts.Save();
                    AppendLog("MD 规则已保存（当前预设：" + currentMdOpts.GetPresetDisplayName() + "）。");
                }
            }
        }

        private void OpenWordRulesDialog()
        {
            string sampleDocx = targetFiles.FirstOrDefault(f => string.Equals(Path.GetExtension(f), ".docx", StringComparison.OrdinalIgnoreCase)) ?? "";
            using (WordOptionsDialog dlg = new WordOptionsDialog(currentWordOpts, currentShading, sampleDocx, currentTheme))
            {
                if (dlg.ShowDialog(this) == DialogResult.OK)
                {
                    currentWordOpts = dlg.ResultOptions;
                    currentWordOpts.Save();
                    string modeText = (currentWordOpts.EngineMode == "native") ? "原样保真模式" : "统一重排模式";
                    AppendLog("Word 规则已保存（当前模式：" + modeText + "）。");
                }
            }
        }

        private PdfOptions ReadOptionsFromUi()
        {
            PdfOptions o = new PdfOptions();
            o.BodyFontSizePt = (double)numBodyFont.Value;
            o.TableFontSizePt = (double)numTableFont.Value;
            o.LineHeight = (double)numLineHeight.Value;
            o.MarginVerticalMm = (double)numMarginV.Value;
            o.MarginHorizontalMm = (double)numMarginH.Value;
            o.PaperSize = cmbPaper.SelectedItem != null ? cmbPaper.SelectedItem.ToString() : "A4";
            o.MinFormulaScalePercent = (int)numMinFormulaScale.Value;
            o.CompactShortCols = chkCompactTable.Checked;
            o.Theme = GetSelectedThemeId();
            o.Shading = currentShading;
            o.Md = currentMdOpts;
            o.Word = currentWordOpts;
            return o;
        }

        private void ApplyOptionsToUi(PdfOptions o)
        {
            numBodyFont.Value = ClampDecimal((decimal)o.BodyFontSizePt, numBodyFont.Minimum, numBodyFont.Maximum);
            numTableFont.Value = ClampDecimal((decimal)o.TableFontSizePt, numTableFont.Minimum, numTableFont.Maximum);
            numLineHeight.Value = ClampDecimal((decimal)o.LineHeight, numLineHeight.Minimum, numLineHeight.Maximum);
            numMarginV.Value = ClampDecimal((decimal)o.MarginVerticalMm, numMarginV.Minimum, numMarginV.Maximum);
            numMarginH.Value = ClampDecimal((decimal)o.MarginHorizontalMm, numMarginH.Minimum, numMarginH.Maximum);
            int idx = cmbPaper.Items.IndexOf(o.PaperSize);
            cmbPaper.SelectedIndex = idx >= 0 ? idx : 0;
            numMinFormulaScale.Value = ClampDecimal(o.MinFormulaScalePercent, numMinFormulaScale.Minimum, numMinFormulaScale.Maximum);
            chkCompactTable.Checked = o.CompactShortCols;

            isInitializingTheme = true;
            try
            {
                if (o.Theme == "v8") cmbTheme.SelectedIndex = 1;
                else if (o.Theme == "fog") cmbTheme.SelectedIndex = 2;
                else cmbTheme.SelectedIndex = 0;
            }
            finally
            {
                isInitializingTheme = false;
            }
            ApplyTheme(o.Theme);
        }

        private static decimal ClampDecimal(decimal val, decimal min, decimal max)
        {
            if (val < min) return min;
            if (val > max) return max;
            return val;
        }

        private Button MakeButton(string text, Point loc, Size size, Color back, Color fore)
        {
            DarkButton btn = new DarkButton();
            btn.Text = text;
            btn.Location = loc;
            btn.Size = size;
            btn.BackColor = back;
            btn.ForeColor = fore;
            btn.FlatStyle = FlatStyle.Flat;
            btn.FlatAppearance.BorderColor = ColBorder;
            btn.FlatAppearance.BorderSize = (back == ColBtnPrimary) ? 0 : 1;
            btn.FlatAppearance.MouseOverBackColor = (back == ColBtnPrimary) ? ColBtnPrimaryHover : ColBtnSecHover;
            btn.Cursor = Cursors.Hand;
            return btn;
        }

        private void OnDragEnterHandler(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
                e.Effect = DragDropEffects.Copy;
            else
                e.Effect = DragDropEffects.None;
        }

        private void OnDragDropHandler(object sender, DragEventArgs e)
        {
            if (isBusy) return;
            string[] dropped = e.Data.GetData(DataFormats.FileDrop) as string[];
            if (dropped != null && dropped.Length > 0)
            {
                AddPaths(dropped);
            }
        }

        private void PickFiles()
        {
            using (OpenFileDialog dlg = new OpenFileDialog())
            {
                dlg.Title = "选择一个或多个 Markdown / Word 文件";
                dlg.Filter = "支持的文件 (*.md;*.docx;*.doc)|*.md;*.docx;*.doc|Markdown 文件 (*.md)|*.md|Word 文件 (*.docx;*.doc)|*.docx;*.doc|所有文件 (*.*)|*.*";
                dlg.Multiselect = true;
                if (dlg.ShowDialog(this) == DialogResult.OK)
                {
                    AddPaths(dlg.FileNames);
                }
            }
        }

        private void PickFolder()
        {
            using (FolderBrowserDialog dlg = new FolderBrowserDialog())
            {
                dlg.Description = "选择包含 Markdown / Word 文件的文件夹（自动扫描 .md / .docx / .doc）";
                if (dlg.ShowDialog(this) == DialogResult.OK)
                {
                    AddPaths(new string[] { dlg.SelectedPath });
                }
            }
        }

        private static bool IsSupportedFile(string path)
        {
            string name = Path.GetFileName(path);
            if (string.IsNullOrEmpty(name) || name.StartsWith("~$")) return false;
            string ext = Path.GetExtension(path);
            return string.Equals(ext, ".md", StringComparison.OrdinalIgnoreCase)
                || string.Equals(ext, ".docx", StringComparison.OrdinalIgnoreCase)
                || string.Equals(ext, ".doc", StringComparison.OrdinalIgnoreCase);
        }

        private void AddPaths(IEnumerable<string> paths)
        {
            int added = 0;
            foreach (string p in paths)
            {
                if (string.IsNullOrWhiteSpace(p)) continue;
                try
                {
                    if (Directory.Exists(p))
                    {
                        string[] files = Directory.GetFiles(p, "*.*", SearchOption.TopDirectoryOnly)
                            .Where(x => IsSupportedFile(x))
                            .OrderBy(x => x, StringComparer.CurrentCultureIgnoreCase)
                            .ToArray();
                        foreach (string f in files)
                        {
                            if (targetSet.Add(f))
                            {
                                targetFiles.Add(f);
                                fileListBox.Items.Add(f);
                                added++;
                            }
                        }
                        if (files.Length > 0)
                            lastOutputDir = p;
                    }
                    else if (File.Exists(p) && IsSupportedFile(p))
                    {
                        if (targetSet.Add(p))
                        {
                            targetFiles.Add(p);
                            fileListBox.Items.Add(p);
                            added++;
                            lastOutputDir = Path.GetDirectoryName(p);
                        }
                    }
                }
                catch (Exception ex)
                {
                    AppendLog("读取路径失败：" + p + "（" + ex.Message + "）");
                }
            }

            dropHintLabel.Visible = (targetFiles.Count == 0);
            bool canOpen = (!string.IsNullOrEmpty(lastOutputDir) && Directory.Exists(lastOutputDir));
            btnOpenDir.Enabled = canOpen;
            btnOpenDir.BackColor = canOpen ? ColBtnSec : ColBtnDisabled;
            btnOpenDir.ForeColor = canOpen ? ColTextSub : ColTextDisabled;
            btnOpenDir.FlatAppearance.BorderColor = canOpen ? ColBorder : ColBorderSubtle;
            statusLabel.Text = string.Format("当前共 {0} 个待转换文件（本次新增 {1} 个）", targetFiles.Count, added);
            if (added > 0)
                AppendLog(string.Format("已添加 {0} 个待转换文件（.md / .docx / .doc）。", added));
        }

        private void ClearFiles()
        {
            if (isBusy) return;
            targetFiles.Clear();
            targetSet.Clear();
            fileListBox.Items.Clear();
            dropHintLabel.Visible = true;
            progressBar.Value = 0;
            statusLabel.Text = "列表已清空";
        }

        private void OpenOutputDir()
        {
            if (!string.IsNullOrEmpty(lastOutputDir) && Directory.Exists(lastOutputDir))
            {
                Process.Start("explorer.exe", "\"" + lastOutputDir + "\"");
            }
        }

        private void SetBusy(bool busy)
        {
            isBusy = busy;
            btnAddFiles.Enabled = !busy;
            btnAddFolder.Enabled = !busy;
            btnClear.Enabled = !busy;
            btnConvert.Enabled = !busy;
            chkOverwrite.Enabled = !busy;
            numWorkers.Enabled = !busy;
            numBodyFont.Enabled = !busy;
            numTableFont.Enabled = !busy;
            numLineHeight.Enabled = !busy;
            numMarginV.Enabled = !busy;
            numMarginH.Enabled = !busy;
            cmbPaper.Enabled = !busy;
            numMinFormulaScale.Enabled = !busy;
            chkCompactTable.Enabled = !busy;
            btnShading.Enabled = !busy;
            btnMdRules.Enabled = !busy;
            btnWordRules.Enabled = !busy;
            btnResetParams.Enabled = !busy;
        }

        private void AppendLog(string msg)
        {
            if (this.InvokeRequired)
            {
                this.BeginInvoke(new Action<string>(AppendLog), msg);
                return;
            }
            logBox.AppendText(string.Format("[{0}] {1}\r\n", DateTime.Now.ToString("HH:mm:ss"), msg));
        }

        private void UpdateProgress(int done, int total, string text)
        {
            if (this.InvokeRequired)
            {
                this.BeginInvoke(new Action<int, int, string>(UpdateProgress), done, total, text);
                return;
            }
            progressBar.Maximum = Math.Max(1, total);
            progressBar.Value = Math.Min(done, total);
            statusLabel.Text = text;
        }

        private void StartConvert()
        {
            if (isBusy) return;
            if (targetFiles.Count == 0)
            {
                MessageBox.Show(this, "请先选择或拖入至少一个 .md 文件或文件夹。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            string browser = PdfConverter.FindBrowser();
            if (browser == null)
            {
                MessageBox.Show(this, "未找到 Microsoft Edge 或 Google Chrome，请先安装其中之一。", "缺少浏览器", MessageBoxButtons.OK, MessageBoxIcon.Error);
                return;
            }

            List<string> snapshot = new List<string>(targetFiles);
            bool overwrite = chkOverwrite.Checked;
            bool openAfter = chkOpenAfter.Checked;
            int workers = (int)numWorkers.Value;
            PdfOptions pdfOpts = ReadOptionsFromUi();
            pdfOpts.Save();
            lastOutputDir = Path.GetDirectoryName(snapshot[0]);

            SetBusy(true);
            btnOpenDir.Enabled = true;
            btnOpenDir.BackColor = ColBtnSec;
            btnOpenDir.ForeColor = ColTextSub;
            btnOpenDir.FlatAppearance.BorderColor = ColBorder;
            progressBar.Value = 0;
            progressBar.Maximum = snapshot.Count;
            AppendLog(string.Format("开始转换，共 {0} 个文件，并发：{1}，参数：正文 {2}pt / 表格 {3}pt / 行距 {4} / 边距 {5}×{6}mm / {7}",
                snapshot.Count, workers, pdfOpts.BodyFontSizePt, pdfOpts.TableFontSizePt, pdfOpts.LineHeight,
                pdfOpts.MarginVerticalMm, pdfOpts.MarginHorizontalMm, pdfOpts.PaperSize));
            AppendLog("使用渲染内核：" + browser);
            UpdateProgress(0, snapshot.Count, string.Format("准备转换 0/{0} ...", snapshot.Count));

            Task.Run(delegate
            {
                Stopwatch sw = Stopwatch.StartNew();
                int done = 0;
                int okCount = 0;
                int skipCount = 0;
                int failCount = 0;

                ParallelOptions opts = new ParallelOptions();
                opts.MaxDegreeOfParallelism = workers;

                Parallel.ForEach(snapshot, opts, delegate(string mdPath)
                {
                    string statusMsg;
                    int result = PdfConverter.ConvertFile(mdPath, browser, overwrite, pdfOpts, out statusMsg);
                    int cur = Interlocked.Increment(ref done);
                    if (result == 1) Interlocked.Increment(ref okCount);
                    else if (result == 0) Interlocked.Increment(ref skipCount);
                    else Interlocked.Increment(ref failCount);

                    AppendLog(string.Format("[{0}/{1}] {2}", cur, snapshot.Count, statusMsg));
                    UpdateProgress(cur, snapshot.Count, string.Format("正在转换：{0}/{1}（成功 {2}，跳过 {3}，失败 {4}）", cur, snapshot.Count, okCount, skipCount, failCount));
                });

                sw.Stop();
                string summary = string.Format("完成！成功 {0} 个，跳过 {1} 个，失败 {2} 个，耗时 {3:F1} 秒", okCount, skipCount, failCount, sw.Elapsed.TotalSeconds);
                AppendLog(summary);

                this.BeginInvoke(new Action(delegate
                {
                    SetBusy(false);
                    UpdateProgress(snapshot.Count, snapshot.Count, summary);
                    if (openAfter && !string.IsNullOrEmpty(lastOutputDir) && Directory.Exists(lastOutputDir))
                    {
                        Process.Start("explorer.exe", "\"" + lastOutputDir + "\"");
                    }
                    else
                    {
                        MessageBox.Show(this, summary, "转换完成", MessageBoxButtons.OK, failCount == 0 ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
                    }
                }));
            });
        }
    }

    public class PdfOptions
    {
        public double BodyFontSizePt = 9.0;
        public double TableFontSizePt = 9.0;
        public double LineHeight = 1.65;
        public double MarginVerticalMm = 16.0;
        public double MarginHorizontalMm = 15.0;
        public string PaperSize = "A4";
        public int MinFormulaScalePercent = 35;
        public bool CompactShortCols = true;
        public string Theme = "dark";
        public ShadingConfig Shading = ShadingConfig.CreateDefault();
        public MdOptions Md = MdOptions.CreateDefault();
        public WordOptions Word = WordOptions.CreateDefault();

        public static PdfOptions CreateDefault()
        {
            return new PdfOptions();
        }

        public double GetPaperWidthMm()
        {
            switch (PaperSize)
            {
                case "A5": return 148.0;
                case "B5": return 176.0;
                case "Letter": return 215.9;
                default: return 210.0; // A4
            }
        }

        public double GetContentWidthMm()
        {
            double w = GetPaperWidthMm() - 2.0 * MarginHorizontalMm;
            return w > 40.0 ? w : 40.0;
        }

        private static string GetSettingsPath()
        {
            string appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            return Path.Combine(appData, "MdToPdfApp", "settings.ini");
        }

        public static PdfOptions Load()
        {
            PdfOptions o = CreateDefault();
            try
            {
                string path = GetSettingsPath();
                if (!File.Exists(path)) return o;
                foreach (string line in File.ReadAllLines(path, Encoding.UTF8))
                {
                    int eq = line.IndexOf('=');
                    if (eq <= 0) continue;
                    string k = line.Substring(0, eq).Trim();
                    string v = line.Substring(eq + 1).Trim();
                    double dv;
                    int iv;
                    bool bv;
                    if (k == "BodyFontSizePt" && double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out dv)) o.BodyFontSizePt = dv;
                    else if (k == "TableFontSizePt" && double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out dv)) o.TableFontSizePt = dv;
                    else if (k == "LineHeight" && double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out dv)) o.LineHeight = dv;
                    else if (k == "MarginVerticalMm" && double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out dv)) o.MarginVerticalMm = dv;
                    else if (k == "MarginHorizontalMm" && double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out dv)) o.MarginHorizontalMm = dv;
                    else if (k == "PaperSize" && (v == "A4" || v == "A5" || v == "B5" || v == "Letter")) o.PaperSize = v;
                    else if (k == "MinFormulaScalePercent" && int.TryParse(v, out iv)) o.MinFormulaScalePercent = iv;
                    else if (k == "CompactShortCols" && bool.TryParse(v, out bv)) o.CompactShortCols = bv;
                    else if (k == "Theme" && (v == "dark" || v == "v8" || v == "fog")) o.Theme = v;
                }
            }
            catch { }
            return o;
        }

        public void Save()
        {
            try
            {
                string path = GetSettingsPath();
                Directory.CreateDirectory(Path.GetDirectoryName(path));
                StringBuilder sb = new StringBuilder();
                sb.AppendLine("BodyFontSizePt=" + BodyFontSizePt.ToString(CultureInfo.InvariantCulture));
                sb.AppendLine("TableFontSizePt=" + TableFontSizePt.ToString(CultureInfo.InvariantCulture));
                sb.AppendLine("LineHeight=" + LineHeight.ToString(CultureInfo.InvariantCulture));
                sb.AppendLine("MarginVerticalMm=" + MarginVerticalMm.ToString(CultureInfo.InvariantCulture));
                sb.AppendLine("MarginHorizontalMm=" + MarginHorizontalMm.ToString(CultureInfo.InvariantCulture));
                sb.AppendLine("PaperSize=" + PaperSize);
                sb.AppendLine("MinFormulaScalePercent=" + MinFormulaScalePercent.ToString(CultureInfo.InvariantCulture));
                sb.AppendLine("CompactShortCols=" + CompactShortCols.ToString());
                sb.AppendLine("Theme=" + (string.IsNullOrEmpty(Theme) ? "dark" : Theme));
                File.WriteAllText(path, sb.ToString(), Encoding.UTF8);
            }
            catch { }
        }
    }

    static class PdfConverter
    {
        private static readonly string[] BrowserCandidates = new string[]
        {
            @"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
            @"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
            @"C:\Program Files\Google\Chrome\Application\chrome.exe",
            @"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
        };

        private static string BuildCss(PdfOptions opts)
        {
            CultureInfo ci = CultureInfo.InvariantCulture;
            double bodyPt = opts.BodyFontSizePt;
            double tblPt = opts.TableFontSizePt;
            double h1Pt = Math.Round(bodyPt * 1.65, 1);
            double h2Pt = Math.Round(bodyPt * 1.28, 1);
            double h3Pt = Math.Round(bodyPt * 1.09, 1);
            double h4Pt = Math.Round(bodyPt * 1.02, 1);
            double smallPt = Math.Max(7.0, Math.Round(bodyPt - 0.5, 1));
            double codePt = Math.Max(7.0, Math.Round(bodyPt - 0.8, 1));
            double contentW = Math.Round(opts.GetContentWidthMm(), 2);

            ShadingConfig sh = opts.Shading ?? ShadingConfig.CreateDefault();
            Func<bool, string, string, string, string> headingShadeCss = delegate(bool on, string bg, string bd, string offPad)
            {
                if (!on) return offPad;
                string bgPart = !string.IsNullOrWhiteSpace(bg) ? "background: " + bg + "; " : "";
                string bdPart = !string.IsNullOrWhiteSpace(bd) ? "border-left: 4px solid " + bd + "; " : "";
                return "padding: 3px 10px; " + bgPart + bdPart;
            };
            string h1ShadeCss = sh.ShadeH1 ? headingShadeCss(true, sh.H1Bg, sh.H1Border, "") + "padding: 6px 10px; border-radius: 3px; " : "";
            string h2ShadeCss = headingShadeCss(sh.ShadeH2, sh.H2Bg, sh.H2Border, "padding: 2px 0; ");
            string h3ShadeCss = headingShadeCss(sh.ShadeH3, sh.H3Bg, sh.H3Border, "");
            string h4ShadeCss = headingShadeCss(sh.ShadeH4, sh.H4Bg, sh.H4Border, "");
            string h5ShadeCss = headingShadeCss(sh.ShadeH5, sh.H5Bg, sh.H5Border, "");
            string h6ShadeCss = headingShadeCss(sh.ShadeH6, sh.H6Bg, sh.H6Border, "");
            string bqBgCss = sh.ShadeBlockquote && !string.IsNullOrWhiteSpace(sh.BqBg) ? "background: " + sh.BqBg + "; " : "";
            string bqBorderCss = sh.ShadeBlockquote && !string.IsNullOrWhiteSpace(sh.BqBorder) ? "border-left: 3px solid " + sh.BqBorder + "; " : "border-left: 2px solid #cbd5e1; ";
            string codeBgCss = sh.ShadeCode && !string.IsNullOrWhiteSpace(sh.CodeBg) ? "background: " + sh.CodeBg + "; " : "background: none; ";
            string preBgCss = sh.ShadeCode && !string.IsNullOrWhiteSpace(sh.PreBg) ? "background: " + sh.PreBg + "; " : "background: none; ";
            string thBgCss = sh.ShadeTh && !string.IsNullOrWhiteSpace(sh.ThBg) ? "background: " + sh.ThBg + "; " : "background: none; ";
            string zebraCss = sh.ShadeTableZebra && !string.IsNullOrWhiteSpace(sh.ZebraBg) ? "tbody tr:nth-child(even) td {{ background: " + sh.ZebraBg + "; }}\n" : "";

            StringBuilder kwCss = new StringBuilder();
            for (int ri = 0; ri < sh.Rules.Count; ri++)
            {
                ShadingRule r = sh.Rules[ri];
                if (!r.Enabled || string.IsNullOrEmpty(r.Keyword)) continue;
                if (r.Mode == "para" || r.Mode == "line")
                {
                    string bgPart = !string.IsNullOrWhiteSpace(r.BgColor) ? "background: " + r.BgColor + "; " : "";
                    string bdPart = !string.IsNullOrWhiteSpace(r.BorderColor) ? "border-left: 3px solid " + r.BorderColor + "; " : "";
                    string tcPart = !string.IsNullOrWhiteSpace(r.TextColor) ? "color: " + r.TextColor + "; " : "color: #374151; ";
                    kwCss.AppendFormat(ci, "p.kw-para-{0} {{ font-size: {1}pt; {2}{3}{4}padding: 4px 8px; margin: 5px 0 8px 0; page-break-inside: avoid; }}\n",
                        ri, smallPt, tcPart, bgPart, bdPart);
                }
                else
                {
                    string tcPart = !string.IsNullOrWhiteSpace(r.TextColor) ? "color: " + r.TextColor + "; " : "";
                    string bgPart = !string.IsNullOrWhiteSpace(r.BgColor) ? "background: " + r.BgColor + "; padding: 0 3px; border-radius: 2px; " : "";
                    string bdPart = !string.IsNullOrWhiteSpace(r.BorderColor) ? "border-left: 2px solid " + r.BorderColor + "; padding-left: 3px; " : "";
                    kwCss.AppendFormat(ci, ".kw-inline-{0} {{ display: inline-block; font-weight: 700; {1}{2}{3}}}\n",
                        ri, tcPart, bgPart, bdPart);
                }
            }

            MdOptions mdOpt = opts.Md ?? MdOptions.CreateDefault();
            int mdImgMaxW = Math.Max(10, Math.Min(100, mdOpt.ImageMaxWidthPercent));
            string mdImgCss = "img.md-img { max-width: " + mdImgMaxW + "%; height: auto; " +
                              (mdOpt.ImageCenter ? "display: block; margin: 6px auto; " : "display: inline-block; margin: 4px 0; ") + "}\n";

            string autoHeadingCss = mdImgCss + (sh.AutoHeadingHierarchy
                ? ".auto-h-top { text-align: center !important; background: none !important; border-left: none !important; border-bottom: 2px solid #1e3a8a !important; padding: 0 0 5px 0 !important; margin: 0 0 8px 0 !important; }\n" +
                  ".auto-h-sub { text-align: left !important; padding: 3px 10px !important; background: " + (!string.IsNullOrWhiteSpace(sh.H2Bg) ? sh.H2Bg : "#eff6ff") + " !important; border-left: 4px solid " + (!string.IsNullOrWhiteSpace(sh.H2Border) ? sh.H2Border : "#1e3a8a") + " !important; border-bottom: none !important; }\n"
                : "");

            return string.Format(ci, @"
@page {{ size: {0}; margin: {1}mm {2}mm {1}mm {2}mm; }}
* {{ box-sizing: border-box; }}
html, body {{ width: 100%; max-width: 100%; overflow-wrap: break-word; word-break: break-word; }}
body {{ font-family: 'Microsoft YaHei', 'PingFang SC', 'Noto Sans CJK SC', 'SimHei', sans-serif; font-size: {3}pt; line-height: {4}; color: #1f2937; margin: 0; padding: 0; }}
@media print {{ html, body {{ width: {5}mm; max-width: {5}mm; }} }}
h1 {{ font-size: {6}pt; font-weight: 700; text-align: center; color: #111827; margin: 0 0 6px 0; padding-bottom: 5px; border-bottom: 2px solid #1e3a8a; {13}}}
h2 {{ font-size: {7}pt; font-weight: 700; color: #1e3a8a; margin: 14px 0 6px 0; {14}page-break-after: avoid; }}
h3 {{ font-size: {8}pt; font-weight: 700; color: #111827; margin: 10px 0 3px 0; {15}page-break-after: avoid; }}
h4 {{ font-size: {9}pt; font-weight: 700; color: #1f2937; margin: 8px 0 3px 0; {23}page-break-after: avoid; }}
h5 {{ font-size: {3}pt; font-weight: 700; color: #334155; margin: 7px 0 2px 0; {24}page-break-after: avoid; }}
h6 {{ font-size: {10}pt; font-weight: 700; color: #475569; margin: 6px 0 2px 0; {25}page-break-after: avoid; }}
img {{ max-width: 100%; height: auto; display: inline-block; margin: 4px 0; }}
mark {{ background: #fef08a; color: #1f2937; padding: 0 2px; border-radius: 2px; }}
del {{ color: #64748b; text-decoration: line-through; }}
.wikilink-badge {{ background: #eff6ff; color: #1d4ed8; padding: 0 4px; border-radius: 3px; border: 1px solid #bfdbfe; font-size: 0.94em; }}
.yaml-card {{ background: #f8fafc; border: 1px solid #cbd5e1; border-left: 3px solid #475569; border-radius: 3px; padding: 5px 10px; margin: 0 0 10px 0; font-size: {10}pt; color: #334155; }}
.yaml-item {{ display: inline-block; margin-right: 12px; }}
.callout {{ margin: 8px 0; border-radius: 4px; border: 1px solid #cbd5e1; border-left-width: 4px; padding: 6px 10px; page-break-inside: avoid; }}
.callout-title {{ font-weight: 700; margin-bottom: 3px; font-size: {10}pt; }}
.callout-body p {{ margin: 2px 0; }}
.callout-note {{ background: #eff6ff; border-color: #bfdbfe; border-left-color: #2563eb; }} .callout-note .callout-title {{ color: #1e40af; }}
.callout-tip {{ background: #f0fdfa; border-color: #99f6e4; border-left-color: #0d9488; }} .callout-tip .callout-title {{ color: #0f766e; }}
.callout-success {{ background: #f0fdf4; border-color: #bbf7d0; border-left-color: #16a34a; }} .callout-success .callout-title {{ color: #166534; }}
.callout-warning {{ background: #fffbeb; border-color: #fde68a; border-left-color: #d97706; }} .callout-warning .callout-title {{ color: #92400e; }}
.callout-danger {{ background: #fef2f2; border-color: #fecaca; border-left-color: #dc2626; }} .callout-danger .callout-title {{ color: #991b1b; }}
.callout-example {{ background: #f5f3ff; border-color: #ddd6fe; border-left-color: #7c3aed; }} .callout-example .callout-title {{ color: #5b21b6; }}
.callout-quote {{ background: #f8fafc; border-color: #cbd5e1; border-left-color: #64748b; }} .callout-quote .callout-title {{ color: #334155; }}
li.task-item {{ list-style: none; margin-left: -16px; }}
.task-cb {{ display: inline-block; width: 11px; height: 11px; line-height: 10px; text-align: center; border: 1px solid #64748b; border-radius: 2px; margin-right: 4px; font-size: 9px; vertical-align: middle; background: #ffffff; color: #ffffff; }}
.task-cb.checked {{ background: #2563eb; border-color: #2563eb; }}
.footnotes-sep {{ border: none; border-top: 1px dashed #94a3b8; margin: 14px 0 6px 0; }}
.footnotes {{ font-size: {10}pt; color: #475569; }}
.footnote-ref a {{ font-size: 0.8em; color: #1d4ed8; }}
details {{ border: 1px solid #e2e8f0; border-radius: 3px; padding: 4px 8px; margin: 6px 0; }}
summary {{ font-weight: 700; cursor: pointer; }}
p {{ margin: 4px 0; text-align: justify; }}
p.subtitle {{ text-align: center; font-size: {3}pt; color: #374151; margin: 4px 0 12px 0; }}
blockquote {{ margin: 6px 0; padding: 5px 10px; {16}{17}color: #334155; font-size: {10}pt; }}
blockquote p {{ margin: 2px 0; }}
hr {{ border: none; border-top: 1px solid #cbd5e1; margin: 12px 0; }}
ol, ul {{ margin: 3px 0 6px 0; padding-left: 22px; }}
li {{ margin: 3px 0; }}
code {{ font-family: 'Consolas', 'Courier New', monospace; font-size: {11}pt; {18}padding: 1px 4px; border-radius: 3px; }}
pre {{ {19}border: 1px solid #e2e8f0; border-radius: 4px; padding: 6px 8px; overflow-x: auto; font-size: {11}pt; line-height: 1.5; page-break-inside: avoid; white-space: pre-wrap; word-break: break-word; }}
pre code {{ background: none; padding: 0; }}
table {{ width: 100%; max-width: 100%; table-layout: auto; border-collapse: collapse; margin: 8px 0; font-size: {12}pt; page-break-inside: auto; }}
tr {{ page-break-inside: avoid; }}
th, td {{ border: 1px solid #cbd5e1; padding: 5px 8px; text-align: left; vertical-align: top; overflow-wrap: break-word; word-break: break-word; }}
th {{ {20}font-weight: 700; color: #0f172a; }}
{21}a {{ color: #1d4ed8; text-decoration: none; }}
.page-break {{ page-break-before: always; break-before: page; height: 0; margin: 0; padding: 0; border: none; }}
.math-block {{ max-width: 100%; margin: 8px 0; padding: 6px 0; text-align: center; page-break-inside: avoid; overflow: visible; }}
.katex-display {{ max-width: 100%; overflow: visible; margin: 0.45em 0 !important; padding: 0.35em 0; }}
.katex-display > .katex {{ display: inline-block; max-width: none; white-space: nowrap; }}
.katex {{ font-size: 1.02em; line-height: 1.35; }}
{22}{26}", opts.PaperSize, opts.MarginVerticalMm, opts.MarginHorizontalMm, bodyPt, opts.LineHeight,
                contentW, h1Pt, h2Pt, h3Pt, h4Pt, smallPt, codePt, tblPt,
                h1ShadeCss, h2ShadeCss, h3ShadeCss, bqBgCss, bqBorderCss, codeBgCss, preBgCss, thBgCss, zebraCss, kwCss.ToString(), h4ShadeCss, h5ShadeCss, h6ShadeCss, autoHeadingCss);
        }

        public static string FindBrowser()
        {
            foreach (string c in BrowserCandidates)
            {
                if (File.Exists(c)) return c;
            }
            // Fallback: check Windows App Paths registry for Edge or Chrome (non-default install dir on other PCs)
            string[] appKeys = new string[]
            {
                @"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\msedge.exe",
                @"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\chrome.exe",
            };
            foreach (string keyPath in appKeys)
            {
                try
                {
                    using (Microsoft.Win32.RegistryKey key = Microsoft.Win32.Registry.LocalMachine.OpenSubKey(keyPath))
                    {
                        if (key != null)
                        {
                            string val = key.GetValue(null) as string;
                            if (!string.IsNullOrEmpty(val) && File.Exists(val)) return val;
                        }
                    }
                }
                catch { }
            }
            return null;
        }

        /// <summary>返回 1=成功，0=跳过，-1=失败</summary>
        public static int ConvertFile(string mdPath, string browserPath, bool overwrite, PdfOptions pdfOpts, out string message)
        {
            string pdfPath = Path.ChangeExtension(mdPath, ".pdf");
            string pdfName = Path.GetFileName(pdfPath);
            if (File.Exists(pdfPath) && !overwrite)
            {
                message = "跳过（已存在）：" + pdfName;
                return 0;
            }

            string html;
            bool hasMath;
            string ext = Path.GetExtension(mdPath);
            string docTitle = Path.GetFileNameWithoutExtension(mdPath);
            bool isWord = string.Equals(ext, ".docx", StringComparison.OrdinalIgnoreCase)
                || string.Equals(ext, ".doc", StringComparison.OrdinalIgnoreCase);
            string fallbackNote = "";

            if (isWord && pdfOpts.Word != null && pdfOpts.Word.EngineMode == "native")
            {
                string nativeEngine;
                string nativeErr;
                if (NativeWordExporter.TryExportToPdf(mdPath, pdfPath, out nativeEngine, out nativeErr))
                {
                    FileInfo nfi = new FileInfo(pdfPath);
                    message = string.Format("成功（原样保真·{0}）：{1} ({2} KB)", nativeEngine, pdfName, Math.Max(1, nfi.Length / 1024));
                    return 1;
                }
                if (!pdfOpts.Word.FallbackToReflow)
                {
                    message = "失败（原样保真）：" + Path.GetFileName(mdPath) + "（" + nativeErr + "）";
                    return -1;
                }
                fallbackNote = " [原生引擎不可用，已回退重排]";
            }

            try
            {
                if (string.Equals(ext, ".docx", StringComparison.OrdinalIgnoreCase))
                {
                    string bodyHtml = DocxConverter.ConvertToHtml(mdPath, pdfOpts, out hasMath);
                    html = BuildDocumentHtml(bodyHtml, docTitle, hasMath, pdfOpts);
                }
                else if (string.Equals(ext, ".doc", StringComparison.OrdinalIgnoreCase))
                {
                    string bodyHtml = DocxConverter.ConvertLegacyDocToHtml(mdPath, pdfOpts, out hasMath);
                    html = BuildDocumentHtml(bodyHtml, docTitle, hasMath, pdfOpts);
                }
                else
                {
                    string mdText;
                    try
                    {
                        mdText = File.ReadAllText(mdPath, Encoding.UTF8);
                    }
                    catch
                    {
                        mdText = File.ReadAllText(mdPath, Encoding.Default);
                    }
                    string baseDir = Path.GetDirectoryName(mdPath);
                    string bodyHtml = MarkdownEngine.ConvertToHtml(mdText, baseDir, pdfOpts, out hasMath);
                    html = BuildDocumentHtml(bodyHtml, docTitle, hasMath, pdfOpts);
                }
            }
            catch (Exception ex)
            {
                message = "失败：" + Path.GetFileName(mdPath) + "（" + ex.Message + "）";
                return -1;
            }

            string tempDir = Path.Combine(Path.GetTempPath(), "md2pdf_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            try
            {
                string htmlPath = Path.Combine(tempDir, "doc.html");
                string profileDir = Path.Combine(tempDir, "profile");
                File.WriteAllText(htmlPath, html, new UTF8Encoding(false));
                string fileUrl = new Uri(htmlPath).AbsoluteUri;
                string budget = hasMath ? "12000" : "3000";

                string arguments = string.Format(
                    "--headless=new --disable-gpu --no-first-run --no-default-browser-check --no-pdf-header-footer --user-data-dir=\"{0}\" --virtual-time-budget={1} --print-to-pdf=\"{2}\" \"{3}\"",
                    profileDir, budget, pdfPath, fileUrl);

                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = browserPath;
                psi.Arguments = arguments;
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;
                psi.RedirectStandardOutput = false;
                psi.RedirectStandardError = false;

                using (Process proc = Process.Start(psi))
                {
                    if (!proc.WaitForExit(90000))
                    {
                        try { proc.Kill(); } catch { }
                        message = "失败（超时）：" + Path.GetFileName(mdPath);
                        return -1;
                    }
                }

                if (File.Exists(pdfPath))
                {
                    FileInfo fi = new FileInfo(pdfPath);
                    if (fi.Length > 0)
                    {
                        message = string.Format("成功：{0} ({1} KB){2}", pdfName, Math.Max(1, fi.Length / 1024), fallbackNote);
                        return 1;
                    }
                }
                message = "失败：" + Path.GetFileName(mdPath);
                return -1;
            }
            catch (Exception ex)
            {
                message = "失败：" + Path.GetFileName(mdPath) + "（" + ex.Message + "）";
                return -1;
            }
            finally
            {
                try { Directory.Delete(tempDir, true); } catch { }
            }
        }

        private static string FormatInline(string text, ShadingConfig sh)
        {
            Dictionary<string, string> tokens = new Dictionary<string, string>();
            Func<string, string> saveToken = delegate(string val)
            {
                string key = "@@PH" + tokens.Count + "@@";
                tokens[key] = val;
                return key;
            };

            // Inline code
            text = Regex.Replace(text, "`([^`]+)`", m => saveToken("<code>" + WebUtility.HtmlEncode(m.Groups[1].Value) + "</code>"));
            // HTML line breaks (<br>, <br/>, <br />)
            text = Regex.Replace(text, @"<br\s*/?>", m => saveToken("<br>"), RegexOptions.IgnoreCase);
            // Display math inline
            text = Regex.Replace(text, @"\$\$([^$]+?)\$\$", m => saveToken(m.Value));
            // Inline math
            text = Regex.Replace(text, @"(?<!\$)\$(?!\$)(.+?)(?<!\$)\$(?!\$)", m => saveToken(m.Value));
            // Links
            text = Regex.Replace(text, @"\[([^\]]+)\]\(([^)]+)\)", m =>
                saveToken("<a href=\"" + WebUtility.HtmlEncode(m.Groups[2].Value) + "\">" + WebUtility.HtmlEncode(m.Groups[1].Value) + "</a>"));

            text = WebUtility.HtmlEncode(text);
            text = Regex.Replace(text, @"\*\*([^*]+)\*\*", "<strong>$1</strong>");
            text = Regex.Replace(text, @"(?<!\*)\*([^*]+)\*(?!\*)", "<em>$1</em>");

            // Custom keyword rules (longest keyword first, protected with tokens so rules never collide)
            if (sh != null && sh.Rules != null)
            {
                List<KeyValuePair<int, ShadingRule>> inlineRules = new List<KeyValuePair<int, ShadingRule>>();
                for (int ri = 0; ri < sh.Rules.Count; ri++)
                {
                    ShadingRule r = sh.Rules[ri];
                    if (r.Enabled && r.Mode == "inline" && !string.IsNullOrEmpty(r.Keyword))
                    {
                        inlineRules.Add(new KeyValuePair<int, ShadingRule>(ri, r));
                    }
                }
                inlineRules.Sort(delegate(KeyValuePair<int, ShadingRule> a, KeyValuePair<int, ShadingRule> b)
                {
                    return b.Value.Keyword.Length.CompareTo(a.Value.Keyword.Length);
                });
                foreach (KeyValuePair<int, ShadingRule> item in inlineRules)
                {
                    string encodedKw = WebUtility.HtmlEncode(item.Value.Keyword);
                    if (text.Contains(encodedKw))
                    {
                        string span = "<span class=\"kw-inline-" + item.Key + "\">" + encodedKw + "</span>";
                        text = text.Replace(encodedKw, saveToken(span));
                    }
                }
            }

            foreach (KeyValuePair<string, string> kv in tokens)
            {
                text = text.Replace(kv.Key, kv.Value);
            }
            return text;
        }

        private static string MarkdownToHtml(string mdText, string title, bool hasMath, PdfOptions opts)
        {
            ShadingConfig sh = opts.Shading ?? ShadingConfig.CreateDefault();
            mdText = mdText.Replace("\r\n", "\n").Replace("\r", "\n");
            string[] lines = mdText.Split('\n');
            StringBuilder sb = new StringBuilder();
            int i = 0;
            bool inOl = false;
            bool inUl = false;
            bool firstSubtitle = true;

            Action closeLists = delegate
            {
                if (inOl) { sb.AppendLine("</ol>"); inOl = false; }
                if (inUl) { sb.AppendLine("</ul>"); inUl = false; }
            };

            while (i < lines.Length)
            {
                string raw = lines[i];
                string line = raw.Trim();

                if (line.Length == 0)
                {
                    i++;
                    continue;
                }

                // Fenced code block
                if (line.StartsWith("```"))
                {
                    closeLists();
                    StringBuilder code = new StringBuilder();
                    i++;
                    while (i < lines.Length && !lines[i].Trim().StartsWith("```"))
                    {
                        code.AppendLine(lines[i]);
                        i++;
                    }
                    i++;
                    sb.Append("<pre><code>").Append(WebUtility.HtmlEncode(code.ToString().TrimEnd('\r', '\n'))).AppendLine("</code></pre>");
                    continue;
                }

                // Display math block
                if (line.StartsWith("$$"))
                {
                    closeLists();
                    StringBuilder math = new StringBuilder();
                    if (line.EndsWith("$$") && line.Length > 4)
                    {
                        math.Append(line);
                        i++;
                    }
                    else
                    {
                        math.AppendLine(line);
                        i++;
                        while (i < lines.Length)
                        {
                            string ml = lines[i].Trim();
                            math.AppendLine(ml);
                            if (ml.EndsWith("$$"))
                            {
                                i++;
                                break;
                            }
                            i++;
                        }
                    }
                    sb.Append("<div class=\"math-block\">").Append(math.ToString()).AppendLine("</div>");
                    continue;
                }

                // Built-in recognition for standalone HTML page-break divs (e.g. <div style="page-break-after: always;"></div>)
                if (Regex.IsMatch(line, @"^<div\s+style\s*=\s*""[^""]*(page-break-(after|before)|break-(after|before))\s*:\s*(always|page)[^""]*""\s*>\s*</div>$", RegexOptions.IgnoreCase))
                {
                    closeLists();
                    if (sb.Length > 0) sb.AppendLine("<div class=\"page-break\"></div>");
                    i++;
                    continue;
                }

                // Custom page-break rule check (supports one symbol per line; preserves ';' and ',' inside HTML/CSS)
                if (sh != null && sh.EnableCustomPageBreak && !string.IsNullOrWhiteSpace(sh.PageBreakSymbols))
                {
                    string[] pbSyms = ShadingConfig.SplitPageBreakSymbols(sh.PageBreakSymbols);
                    bool matchedExact = false;
                    bool matchedPrefix = false;
                    foreach (string sym in pbSyms)
                    {
                        if (sh.PageBreakMode == "prefix")
                        {
                            if (line.StartsWith(sym, StringComparison.Ordinal))
                            {
                                matchedPrefix = true;
                                break;
                            }
                        }
                        else
                        {
                            if (string.Equals(line, sym, StringComparison.Ordinal))
                            {
                                matchedExact = true;
                                break;
                            }
                        }
                    }
                    if (matchedExact)
                    {
                        closeLists();
                        if (sb.Length > 0) sb.AppendLine("<div class=\"page-break\"></div>");
                        i++;
                        continue;
                    }
                    if (matchedPrefix)
                    {
                        closeLists();
                        if (sb.Length > 0) sb.AppendLine("<div class=\"page-break\"></div>");
                        // Fall through to render this line normally on the new page
                    }
                }

                // Horizontal rule
                if (Regex.IsMatch(line, @"^([-*_])\1{2,}$"))
                {
                    closeLists();
                    sb.AppendLine("<hr>");
                    i++;
                    continue;
                }

                // Blockquote
                if (line.StartsWith(">"))
                {
                    closeLists();
                    sb.Append("<blockquote>");
                    while (i < lines.Length && lines[i].Trim().StartsWith(">"))
                    {
                        string bq = Regex.Replace(lines[i].Trim(), @"^>\s?", "");
                        if (bq.Length > 0)
                            sb.Append("<p>").Append(FormatInline(bq, sh)).Append("</p>");
                        i++;
                    }
                    sb.AppendLine("</blockquote>");
                    continue;
                }

                // Table
                if (line.StartsWith("|") && i + 1 < lines.Length &&
                    Regex.IsMatch(lines[i + 1].Trim(), @"^\|?[\s:\-|]+\|?$") &&
                    lines[i + 1].Contains("-"))
                {
                    closeLists();
                    string[] headers = line.Trim().Trim('|').Split('|');
                    sb.Append("<table><thead><tr>");
                    foreach (string h in headers)
                        sb.Append("<th>").Append(FormatInline(h.Trim(), sh)).Append("</th>");
                    sb.AppendLine("</tr></thead><tbody>");
                    i += 2;
                    while (i < lines.Length && lines[i].Trim().StartsWith("|"))
                    {
                        string[] cells = lines[i].Trim().Trim('|').Split('|');
                        sb.Append("<tr>");
                        foreach (string c in cells)
                            sb.Append("<td>").Append(FormatInline(c.Trim(), sh)).Append("</td>");
                        sb.AppendLine("</tr>");
                        i++;
                    }
                    sb.AppendLine("</tbody></table>");
                    continue;
                }

                // Headings
                if (line.StartsWith("#### "))
                {
                    closeLists();
                    sb.Append("<h4>").Append(FormatInline(line.Substring(5).Trim(), sh)).AppendLine("</h4>");
                    i++;
                    continue;
                }
                if (line.StartsWith("### "))
                {
                    closeLists();
                    sb.Append("<h3>").Append(FormatInline(line.Substring(4).Trim(), sh)).AppendLine("</h3>");
                    i++;
                    continue;
                }
                if (line.StartsWith("## "))
                {
                    closeLists();
                    sb.Append("<h2>").Append(FormatInline(line.Substring(3).Trim(), sh)).AppendLine("</h2>");
                    i++;
                    continue;
                }
                if (line.StartsWith("# "))
                {
                    closeLists();
                    sb.Append("<h1>").Append(FormatInline(line.Substring(2).Trim(), sh)).AppendLine("</h1>");
                    i++;
                    continue;
                }

                // Subtitle under H1
                if (firstSubtitle && line.StartsWith("**科目代码："))
                {
                    closeLists();
                    sb.Append("<p class=\"subtitle\">").Append(FormatInline(line, sh)).AppendLine("</p>");
                    firstSubtitle = false;
                    i++;
                    continue;
                }

                // Indented continuation in list item
                if ((raw.StartsWith("   ") || raw.StartsWith("\t")) && (inOl || inUl))
                {
                    string cur = sb.ToString();
                    int idx = cur.LastIndexOf("</li>", StringComparison.Ordinal);
                    if (idx >= 0)
                    {
                        sb.Length = 0;
                        sb.Append(cur.Substring(0, idx));
                        sb.Append("<br>").Append(FormatInline(line, sh)).Append("</li>");
                        sb.Append(cur.Substring(idx + 5));
                        i++;
                        continue;
                    }
                }

                // Ordered list
                Match mOl = Regex.Match(line, @"^(\d+)\.\s+(.*)$");
                if (mOl.Success)
                {
                    if (inUl) { sb.AppendLine("</ul>"); inUl = false; }
                    if (!inOl) { sb.AppendLine("<ol>"); inOl = true; }
                    sb.Append("<li>").Append(FormatInline(mOl.Groups[2].Value, sh)).AppendLine("</li>");
                    i++;
                    continue;
                }

                // Unordered list
                Match mUl = Regex.Match(line, @"^[-*+]\s+(.*)$");
                if (mUl.Success)
                {
                    if (inOl) { sb.AppendLine("</ol>"); inOl = false; }
                    if (!inUl) { sb.AppendLine("<ul>"); inUl = true; }
                    sb.Append("<li>").Append(FormatInline(mUl.Groups[1].Value, sh)).AppendLine("</li>");
                    i++;
                    continue;
                }

                closeLists();

                // Question heading style like "1、套算汇率"
                if (Regex.IsMatch(line, @"^\d+、") && line.Length < 120)
                {
                    sb.Append("<h3>").Append(FormatInline(line, sh)).AppendLine("</h3>");
                    i++;
                    continue;
                }

                // Custom paragraph-level shading rules (e.g. 【考点】, 答案, etc.)
                int matchedParaIdx = -1;
                if (sh != null && sh.Rules != null)
                {
                    for (int ri = 0; ri < sh.Rules.Count; ri++)
                    {
                        ShadingRule r = sh.Rules[ri];
                        if (r.Enabled && !string.IsNullOrEmpty(r.Keyword) &&
                            ((r.Mode == "para" && line.StartsWith(r.Keyword)) ||
                             (r.Mode == "line" && line.IndexOf(r.Keyword, StringComparison.Ordinal) >= 0)))
                        {
                            matchedParaIdx = ri;
                            break;
                        }
                    }
                }
                if (matchedParaIdx >= 0)
                {
                    sb.Append("<p class=\"kw-para-").Append(matchedParaIdx).Append("\">").Append(FormatInline(line, sh)).AppendLine("</p>");
                    i++;
                    continue;
                }

                sb.Append("<p>").Append(FormatInline(line, sh)).AppendLine("</p>");
                i++;
            }

            closeLists();
            return BuildDocumentHtml(sb.ToString(), title, hasMath, opts);
        }

        private static string ApplyAutoHeadingClasses(string bodyHtml, ShadingConfig sh)
        {
            if (sh == null || string.IsNullOrEmpty(bodyHtml)) return bodyHtml;
            if (!sh.AutoHeadingHierarchy && !sh.PromoteTopHeadingToH1 && !sh.PageBreakBeforeH1) return bodyHtml;

            // Prefer native (# / Word outline) headings when determining the document's top level,
            // so rule-inferred plain-text headings (data-h-src="rule", e.g. "一、选择题") never steal
            // the centered document-title spot from a lower-level native heading (e.g. "### 2024年真题").
            int nativeTop = 7;
            int anyTop = 7;
            foreach (Match m in Regex.Matches(bodyHtml, @"<h([1-6])(\s[^>]*?)?>", RegexOptions.IgnoreCase))
            {
                int lvl = m.Groups[1].Value[0] - '0';
                string attrs = m.Groups[2].Value ?? "";
                bool isRule = attrs.IndexOf("data-h-src=\"rule\"", StringComparison.OrdinalIgnoreCase) >= 0;
                if (lvl < anyTop) anyTop = lvl;
                if (!isRule && lvl < nativeTop) nativeTop = lvl;
            }
            bool hasNative = (nativeTop <= 6);
            int topLevel = hasNative ? nativeTop : anyTop;
            if (topLevel > 6) return bodyHtml;

            // Optional: promote highest heading level up to H1 (e.g. H3 -> H1, H4 -> H2) so it renders with H1 size/style.
            // Uses a pair-aware regex so opening and closing <hN>...</hN> tags stay perfectly balanced.
            if (sh.PromoteTopHeadingToH1 && topLevel > 1)
            {
                int shift = topLevel - 1;
                bodyHtml = Regex.Replace(bodyHtml, @"<h([1-6])(\s[^>]*?)?>([\s\S]*?)</h\1>", delegate(Match m)
                {
                    int lvl = m.Groups[1].Value[0] - '0';
                    string attrs = m.Groups[2].Value ?? "";
                    string inner = m.Groups[3].Value;
                    bool isRule = attrs.IndexOf("data-h-src=\"rule\"", StringComparison.OrdinalIgnoreCase) >= 0;
                    int newLvl = (hasNative && isRule) ? lvl : Math.Max(1, lvl - shift);
                    return "<h" + newLvl + attrs + ">" + inner + "</h" + newLvl + ">";
                }, RegexOptions.IgnoreCase);
                topLevel = 1;
            }

            if (sh.AutoHeadingHierarchy)
            {
                int subLevel = topLevel + 1;

                bodyHtml = Regex.Replace(bodyHtml, @"<h([1-6])(\s[^>]*?)?>", delegate(Match m)
                {
                    int lvl = m.Groups[1].Value[0] - '0';
                    string attrs = m.Groups[2].Value ?? "";
                    bool isRule = attrs.IndexOf("data-h-src=\"rule\"", StringComparison.OrdinalIgnoreCase) >= 0;
                    string addCls = "";
                    if (hasNative && isRule)
                    {
                        // When native # headings exist, rule-inferred headings are never centered as top-level title.
                        // Those at or above subLevel (e.g. H2 "一、选择题" under native H3) become shaded sub-headings.
                        if (lvl <= subLevel) addCls = "auto-h-sub";
                    }
                    else
                    {
                        if (lvl == topLevel) addCls = "auto-h-top";
                        else if (lvl == subLevel) addCls = "auto-h-sub";
                    }
                    if (addCls.Length == 0) return m.Value;
                    if (Regex.IsMatch(attrs, @"class\s*=\s*""[^""]*""", RegexOptions.IgnoreCase))
                    {
                        attrs = Regex.Replace(attrs, @"class\s*=\s*""([^""]*)""", delegate(Match cm)
                        {
                            return "class=\"" + cm.Groups[1].Value + " " + addCls + "\"";
                        }, RegexOptions.IgnoreCase);
                        return "<h" + lvl + attrs + ">";
                    }
                    return "<h" + lvl + attrs + " class=\"" + addCls + "\">";
                }, RegexOptions.IgnoreCase);
            }

            // Optional: force a page break before every H1 (both native H1 and promoted H1),
            // skipping the very first H1 so the document never opens with a blank page.
            if (sh.PageBreakBeforeH1)
            {
                int h1Seen = 0;
                bodyHtml = Regex.Replace(bodyHtml, @"(<div\s+class=""page-break""\s*>\s*</div>\s*)?<h1(\s[^>]*?)?>", delegate(Match m)
                {
                    h1Seen++;
                    if (h1Seen == 1) return m.Value;
                    if (m.Groups[1].Success) return m.Value; // avoid double page-break
                    return "<div class=\"page-break\"></div>\n" + m.Value;
                }, RegexOptions.IgnoreCase);
            }

            return bodyHtml;
        }

        private static string BuildDocumentHtml(string bodyHtml, string title, bool hasMath, PdfOptions opts)
        {
            bodyHtml = ApplyAutoHeadingClasses(bodyHtml, opts.Shading ?? ShadingConfig.CreateDefault());
            string layoutJs = opts.CompactShortCols ?
                "<script>\n" +
                "function optimizeTables() {\n" +
                "  var tables = document.querySelectorAll('table');\n" +
                "  for (var t = 0; t < tables.length; t++) {\n" +
                "    var tbl = tables[t];\n" +
                "    var rows = tbl.rows;\n" +
                "    if (!rows || rows.length === 0 || !rows[0].cells) continue;\n" +
                "    var colCount = rows[0].cells.length;\n" +
                "    if (colCount < 2) continue;\n" +
                "    var maxLens = [];\n" +
                "    for (var c = 0; c < colCount; c++) maxLens[c] = 0;\n" +
                "    for (var r = 0; r < rows.length; r++) {\n" +
                "      for (var c2 = 0; c2 < Math.min(colCount, rows[r].cells.length); c2++) {\n" +
                "        var txt = (rows[r].cells[c2].innerText || '').trim();\n" +
                "        var lines = txt.split(/\\r?\\n/);\n" +
                "        for (var l = 0; l < lines.length; l++) {\n" +
                "          if (lines[l].length > maxLens[c2]) maxLens[c2] = lines[l].length;\n" +
                "        }\n" +
                "      }\n" +
                "    }\n" +
                "    // If a column is consistently short (e.g. 维度/优点/缺点), keep it snug\n" +
                "    var longest = Math.max.apply(null, maxLens);\n" +
                "    if (longest >= 12) {\n" +
                "      for (var c3 = 0; c3 < colCount; c3++) {\n" +
                "        if (maxLens[c3] > 0 && maxLens[c3] <= 8) {\n" +
                "          for (var r2 = 0; r2 < rows.length; r2++) {\n" +
                "            if (rows[r2].cells[c3]) {\n" +
                "              rows[r2].cells[c3].style.width = '1%';\n" +
                "              rows[r2].cells[c3].style.whiteSpace = 'nowrap';\n" +
                "            }\n" +
                "          }\n" +
                "        }\n" +
                "      }\n" +
                "    }\n" +
                "  }\n" +
                "}\n" +
                "document.addEventListener('DOMContentLoaded', optimizeTables);\n" +
                "</script>\n" : "";

            string contentWStr = Math.Round(opts.GetContentWidthMm(), 2).ToString(CultureInfo.InvariantCulture);
            string minRatioStr = (opts.MinFormulaScalePercent / 100.0).ToString("0.00", CultureInfo.InvariantCulture);

            string katexHead = "";
            if (hasMath)
            {
                katexHead =
                    "<link rel=\"stylesheet\" href=\"https://cdn.jsdelivr.net/npm/katex@0.16.11/dist/katex.min.css\">\n" +
                    "<script defer src=\"https://cdn.jsdelivr.net/npm/katex@0.16.11/dist/katex.min.js\"></script>\n" +
                    "<script defer src=\"https://cdn.jsdelivr.net/npm/katex@0.16.11/dist/contrib/auto-render.min.js\"></script>\n" +
                    "<script>\n" +
                    "function fitWideFormulas() {\n" +
                    "  var contentWidth = " + contentWStr + " * 96 / 25.4;\n" +
                    "  var minRatio = " + minRatioStr + ";\n" +
                    "  var displays = document.querySelectorAll('.katex-display');\n" +
                    "  for (var i = 0; i < displays.length; i++) {\n" +
                    "    var disp = displays[i];\n" +
                    "    var inner = disp.querySelector('.katex');\n" +
                    "    if (!inner) continue;\n" +
                    "    inner.style.fontSize = '';\n" +
                    "    var avail = disp.clientWidth > 0 ? Math.min(disp.clientWidth, contentWidth) : contentWidth;\n" +
                    "    var needed = inner.scrollWidth;\n" +
                    "    if (needed > avail - 2) {\n" +
                    "      var ratio = Math.max(minRatio, (avail - 6) / needed);\n" +
                    "      inner.style.fontSize = (ratio * 100).toFixed(2) + '%';\n" +
                    "    }\n" +
                    "  }\n" +
                    "  var inlines = document.querySelectorAll('.katex');\n" +
                    "  for (var j = 0; j < inlines.length; j++) {\n" +
                    "    var el = inlines[j];\n" +
                    "    if (el.closest && el.closest('.katex-display')) continue;\n" +
                    "    el.style.fontSize = '';\n" +
                    "    var p = el.parentElement;\n" +
                    "    while (p && getComputedStyle(p).display === 'inline') p = p.parentElement;\n" +
                    "    var maxW = contentWidth;\n" +
                    "    if (p && p.clientWidth > 0) {\n" +
                    "      var st = getComputedStyle(p);\n" +
                    "      var pw = p.clientWidth - parseFloat(st.paddingLeft || 0) - parseFloat(st.paddingRight || 0);\n" +
                    "      if (pw > 0) maxW = Math.min(pw, contentWidth);\n" +
                    "    }\n" +
                    "    var rw = el.getBoundingClientRect().width;\n" +
                    "    if (rw > maxW - 2) {\n" +
                    "      var r = Math.max(minRatio, (maxW - 6) / rw);\n" +
                    "      el.style.fontSize = (r * 100).toFixed(2) + '%';\n" +
                    "    }\n" +
                    "  }\n" +
                    "}\n" +
                    "document.addEventListener('DOMContentLoaded', function() {\n" +
                    "  if (typeof renderMathInElement === 'function') {\n" +
                    "    renderMathInElement(document.body, {\n" +
                    "      delimiters: [{left: '$$', right: '$$', display: true}, {left: '\\\\[', right: '\\\\]', display: true}, {left: '$', right: '$', display: false}, {left: '\\\\(', right: '\\\\)', display: false}],\n" +
                    "      throwOnError: false\n" +
                    "    });\n" +
                    "    fitWideFormulas();\n" +
                    "    if (document.fonts && document.fonts.ready) {\n" +
                    "      document.fonts.ready.then(fitWideFormulas);\n" +
                    "    }\n" +
                    "  }\n" +
                    "});\n" +
                    "window.addEventListener('beforeprint', fitWideFormulas);\n" +
                    "</script>\n";
            }

            return "<!DOCTYPE html>\n<html lang=\"zh-CN\">\n<head>\n<meta charset=\"utf-8\">\n<title>" +
                   WebUtility.HtmlEncode(title) + "</title>\n" +
                   layoutJs + katexHead + "<style>" + BuildCss(opts) + "</style>\n</head>\n<body>\n" +
                   bodyHtml + "</body>\n</html>\n";
        }
    }

    public class ThemePalette
    {
        public string Id;
        public bool UseDarkChrome;
        public Color BgMain;
        public Color BgHeader;
        public Color HeaderTitle;
        public Color HeaderSub;
        public Color HeaderComboBg;
        public Color HeaderComboArrowBg;
        public Color HeaderComboBorder;
        public Color BgPanel;
        public Color BgAltPanel;
        public Color BgCard;
        public Color BgInput;
        public Color BgLog;
        public Color BtnSec;
        public Color BtnSecHover;
        public Color BtnDisabled;
        public Color BtnPrimary;
        public Color BtnPrimaryHover;
        public Color Border;
        public Color BorderSubtle;
        public Color TextMain;
        public Color TextSub;
        public Color TextMuted;
        public Color TextDisabled;
        public Color ProgressTrack;
        public Color CheckBg;
        public Color CheckHoverBg;
        public Color CheckBorder;
        public Color CheckHoverBorder;
        public Color SpinnerBg;
        public Color SpinnerHover;
        public Color SpinnerArrow;

        public static ThemePalette FromId(string id)
        {
            if (id == "v8") return CreateV8();
            if (id == "fog") return CreateFog();
            return CreateDark();
        }

        public static ThemePalette CreateDark()
        {
            ThemePalette t = new ThemePalette();
            t.Id = "dark";
            t.UseDarkChrome = true;
            t.BgMain = Color.FromArgb(34, 36, 40);
            t.BgHeader = Color.FromArgb(38, 40, 44);
            t.HeaderTitle = Color.FromArgb(241, 245, 249);
            t.HeaderSub = Color.FromArgb(168, 174, 184);
            t.HeaderComboBg = Color.FromArgb(48, 51, 57);
            t.HeaderComboArrowBg = Color.FromArgb(62, 66, 73);
            t.HeaderComboBorder = Color.FromArgb(92, 97, 106);
            t.BgPanel = Color.FromArgb(46, 49, 54);
            t.BgAltPanel = Color.FromArgb(40, 42, 46);
            t.BgCard = Color.FromArgb(46, 49, 54);
            t.BgInput = Color.FromArgb(36, 38, 42);
            t.BgLog = Color.FromArgb(32, 34, 38);
            t.BtnSec = Color.FromArgb(66, 70, 77);
            t.BtnSecHover = Color.FromArgb(84, 89, 98);
            t.BtnDisabled = Color.FromArgb(52, 55, 61);
            t.BtnPrimary = Color.FromArgb(37, 99, 235);
            t.BtnPrimaryHover = Color.FromArgb(29, 78, 216);
            t.Border = Color.FromArgb(92, 97, 106);
            t.BorderSubtle = Color.FromArgb(74, 78, 86);
            t.TextMain = Color.FromArgb(242, 243, 245);
            t.TextSub = Color.FromArgb(205, 209, 215);
            t.TextMuted = Color.FromArgb(152, 158, 168);
            t.TextDisabled = Color.FromArgb(158, 164, 174);
            t.ProgressTrack = Color.FromArgb(60, 64, 70);
            t.CheckBg = Color.FromArgb(36, 38, 42);
            t.CheckHoverBg = Color.FromArgb(54, 58, 64);
            t.CheckBorder = Color.FromArgb(108, 114, 124);
            t.CheckHoverBorder = Color.FromArgb(148, 154, 164);
            t.SpinnerBg = Color.FromArgb(60, 64, 70);
            t.SpinnerHover = Color.FromArgb(84, 89, 98);
            t.SpinnerArrow = Color.FromArgb(220, 224, 230);
            return t;
        }

        public static ThemePalette CreateV8()
        {
            ThemePalette t = new ThemePalette();
            t.Id = "v8";
            t.UseDarkChrome = false;
            t.BgMain = Color.FromArgb(245, 247, 250);
            t.BgHeader = Color.FromArgb(30, 58, 138);
            t.HeaderTitle = Color.White;
            t.HeaderSub = Color.FromArgb(219, 234, 254);
            t.HeaderComboBg = Color.FromArgb(24, 48, 118);
            t.HeaderComboArrowBg = Color.FromArgb(37, 70, 160);
            t.HeaderComboBorder = Color.FromArgb(96, 134, 214);
            t.BgPanel = Color.FromArgb(241, 245, 249);
            t.BgAltPanel = Color.FromArgb(248, 250, 252);
            t.BgCard = Color.White;
            t.BgInput = Color.White;
            t.BgLog = Color.FromArgb(248, 250, 252);
            t.BtnSec = Color.FromArgb(241, 245, 249);
            t.BtnSecHover = Color.FromArgb(226, 232, 240);
            t.BtnDisabled = Color.FromArgb(241, 245, 249);
            t.BtnPrimary = Color.FromArgb(37, 99, 235);
            t.BtnPrimaryHover = Color.FromArgb(29, 78, 216);
            t.Border = Color.FromArgb(203, 213, 225);
            t.BorderSubtle = Color.FromArgb(226, 232, 240);
            t.TextMain = Color.FromArgb(15, 23, 42);
            t.TextSub = Color.FromArgb(51, 65, 85);
            t.TextMuted = Color.FromArgb(100, 116, 139);
            t.TextDisabled = Color.FromArgb(148, 163, 184);
            t.ProgressTrack = Color.FromArgb(226, 232, 240);
            t.CheckBg = Color.White;
            t.CheckHoverBg = Color.FromArgb(241, 245, 249);
            t.CheckBorder = Color.FromArgb(148, 163, 184);
            t.CheckHoverBorder = Color.FromArgb(100, 116, 139);
            t.SpinnerBg = Color.FromArgb(241, 245, 249);
            t.SpinnerHover = Color.FromArgb(226, 232, 240);
            t.SpinnerArrow = Color.FromArgb(71, 85, 105);
            return t;
        }

        public static ThemePalette CreateFog()
        {
            ThemePalette t = new ThemePalette();
            t.Id = "fog";
            t.UseDarkChrome = true;
            // Toned-down low-glare misty slate gray (noticeably softer and darker than near-white)
            t.BgMain = Color.FromArgb(176, 185, 196);
            t.BgHeader = Color.FromArgb(38, 42, 48);
            t.HeaderTitle = Color.FromArgb(241, 245, 249);
            t.HeaderSub = Color.FromArgb(186, 198, 214);
            t.HeaderComboBg = Color.FromArgb(52, 56, 64);
            t.HeaderComboArrowBg = Color.FromArgb(68, 73, 82);
            t.HeaderComboBorder = Color.FromArgb(100, 108, 120);
            t.BgPanel = Color.FromArgb(194, 202, 212);
            t.BgAltPanel = Color.FromArgb(184, 193, 204);
            t.BgCard = Color.FromArgb(194, 202, 212);
            t.BgInput = Color.FromArgb(212, 219, 227);
            t.BgLog = Color.FromArgb(205, 213, 222);
            t.BtnSec = Color.FromArgb(208, 215, 224);
            t.BtnSecHover = Color.FromArgb(186, 195, 206);
            t.BtnDisabled = Color.FromArgb(182, 190, 200);
            t.BtnPrimary = Color.FromArgb(37, 99, 235);
            t.BtnPrimaryHover = Color.FromArgb(29, 78, 216);
            t.Border = Color.FromArgb(138, 150, 164);
            t.BorderSubtle = Color.FromArgb(156, 167, 180);
            t.TextMain = Color.FromArgb(24, 32, 44);
            t.TextSub = Color.FromArgb(48, 60, 76);
            t.TextMuted = Color.FromArgb(84, 96, 112);
            t.TextDisabled = Color.FromArgb(96, 108, 122);
            t.ProgressTrack = Color.FromArgb(170, 179, 190);
            t.CheckBg = Color.FromArgb(214, 221, 229);
            t.CheckHoverBg = Color.FromArgb(194, 203, 214);
            t.CheckBorder = Color.FromArgb(108, 120, 136);
            t.CheckHoverBorder = Color.FromArgb(72, 84, 100);
            t.SpinnerBg = Color.FromArgb(184, 193, 204);
            t.SpinnerHover = Color.FromArgb(164, 174, 188);
            t.SpinnerArrow = Color.FromArgb(48, 60, 76);
            return t;
        }
    }

    public class DarkCheckBox : CheckBox
    {
        private bool hovering = false;
        public Color BoxBg = Color.FromArgb(36, 38, 42);
        public Color BoxHoverBg = Color.FromArgb(54, 58, 64);
        public Color BoxBorder = Color.FromArgb(108, 114, 124);
        public Color BoxHoverBorder = Color.FromArgb(148, 154, 164);
        public Color CheckedBg = Color.FromArgb(37, 99, 235);

        public DarkCheckBox()
        {
            this.SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer, true);
            this.Cursor = Cursors.Hand;
        }

        protected override void OnMouseEnter(EventArgs eventargs) { hovering = true; Invalidate(); base.OnMouseEnter(eventargs); }
        protected override void OnMouseLeave(EventArgs eventargs) { hovering = false; Invalidate(); base.OnMouseLeave(eventargs); }

        public override Size GetPreferredSize(Size proposedSize)
        {
            Size sz = TextRenderer.MeasureText(this.Text, this.Font);
            return new Size(sz.Width + 24, Math.Max(sz.Height + 4, 20));
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(this.Parent != null ? this.Parent.BackColor : Color.FromArgb(30, 30, 30));
            g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;

            int boxSize = 14;
            int boxY = (this.Height - boxSize) / 2;
            Rectangle boxRect = new Rectangle(1, boxY, boxSize, boxSize);

            if (this.Checked)
            {
                Color fill = this.Enabled ? (hovering ? Color.FromArgb(59, 130, 246) : CheckedBg) : BoxBorder;
                using (SolidBrush br = new SolidBrush(fill))
                {
                    g.FillRectangle(br, boxRect);
                }
                using (Pen pen = new Pen(Color.White, 1.8f))
                {
                    pen.StartCap = System.Drawing.Drawing2D.LineCap.Round;
                    pen.EndCap = System.Drawing.Drawing2D.LineCap.Round;
                    pen.LineJoin = System.Drawing.Drawing2D.LineJoin.Round;
                    g.DrawLines(pen, new Point[] {
                        new Point(boxRect.X + 3, boxRect.Y + 7),
                        new Point(boxRect.X + 6, boxRect.Y + 10),
                        new Point(boxRect.X + 11, boxRect.Y + 4)
                    });
                }
            }
            else
            {
                Color fill = hovering ? BoxHoverBg : BoxBg;
                Color border = hovering ? BoxHoverBorder : BoxBorder;
                using (SolidBrush br = new SolidBrush(fill))
                {
                    g.FillRectangle(br, boxRect);
                }
                using (Pen pen = new Pen(border, 1f))
                {
                    g.DrawRectangle(pen, boxRect);
                }
            }

            Color textCol = this.Enabled ? this.ForeColor : Color.FromArgb(115, 115, 122);
            Rectangle textRect = new Rectangle(boxSize + 7, 0, Math.Max(0, this.Width - boxSize - 7), this.Height);
            TextRenderer.DrawText(g, this.Text, this.Font, textRect, textCol, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
        }
    }

    public class DarkProgressBar : Control
    {
        private int _minimum = 0;
        private int _maximum = 100;
        private int _value = 0;
        public Color TrackColor = Color.FromArgb(60, 64, 70);
        public Color FillColor = Color.FromArgb(37, 99, 235);
        public Color BorderColor = Color.FromArgb(88, 92, 100);

        public DarkProgressBar()
        {
            this.SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        }

        public int Minimum { get { return _minimum; } set { _minimum = value; Invalidate(); } }
        public int Maximum { get { return _maximum; } set { _maximum = Math.Max(value, _minimum + 1); Invalidate(); } }
        public int Value
        {
            get { return _value; }
            set
            {
                int v = value;
                if (v < _minimum) v = _minimum;
                if (v > _maximum) v = _maximum;
                _value = v;
                Invalidate();
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            Rectangle rect = new Rectangle(0, 0, this.Width - 1, this.Height - 1);
            using (SolidBrush bg = new SolidBrush(TrackColor))
            {
                g.FillRectangle(bg, rect);
            }
            double ratio = (_maximum > _minimum) ? (double)(_value - _minimum) / (_maximum - _minimum) : 0.0;
            if (ratio > 0)
            {
                int fillW = (int)Math.Round(ratio * (this.Width - 2));
                if (fillW > 0)
                {
                    using (SolidBrush fg = new SolidBrush(FillColor))
                    {
                        g.FillRectangle(fg, 1, 1, fillW, Math.Max(1, this.Height - 2));
                    }
                }
            }
            using (Pen border = new Pen(BorderColor, 1f))
            {
                g.DrawRectangle(border, rect);
            }
        }
    }

    public class DarkGroupBox : Panel
    {
        public Color BorderColor = Color.FromArgb(70, 70, 76);

        public DarkGroupBox()
        {
            this.SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.ResizeRedraw, true);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.Clear(this.BackColor);

            Size textSz = TextRenderer.MeasureText(this.Text, this.Font);
            int topY = Math.Max(6, textSz.Height / 2);
            Rectangle borderRect = new Rectangle(0, topY, this.Width - 1, this.Height - topY - 1);

            using (Pen pen = new Pen(BorderColor, 1f))
            {
                g.DrawRectangle(pen, borderRect);
            }

            if (!string.IsNullOrEmpty(this.Text))
            {
                Rectangle textBg = new Rectangle(10, 0, textSz.Width + 6, textSz.Height + 2);
                using (SolidBrush br = new SolidBrush(this.BackColor))
                {
                    g.FillRectangle(br, textBg);
                }
                TextRenderer.DrawText(g, this.Text, this.Font, new Point(13, 0), this.ForeColor, TextFormatFlags.NoPrefix);
            }
        }
    }

    public class DarkButton : Button
    {
        protected override void OnPaint(PaintEventArgs pevent)
        {
            base.OnPaint(pevent);
            if (!this.Enabled)
            {
                // WinForms draws ultra-dim gray disabled text by default; repaint crisp readable disabled text
                Rectangle inner = new Rectangle(1, 1, Math.Max(0, this.Width - 2), Math.Max(0, this.Height - 2));
                using (SolidBrush br = new SolidBrush(this.BackColor))
                {
                    pevent.Graphics.FillRectangle(br, inner);
                }
                TextRenderer.DrawText(
                    pevent.Graphics,
                    this.Text,
                    this.Font,
                    this.ClientRectangle,
                    this.ForeColor,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
            }
        }
    }

    public class DarkComboBox : ComboBox
    {
        private const int WM_PAINT = 0x000F;
        private Color BgCol = Color.FromArgb(36, 38, 42);
        private Color BorderCol = Color.FromArgb(92, 97, 106);
        private Color ArrowBgCol = Color.FromArgb(60, 64, 70);
        private Color TextCol = Color.FromArgb(242, 243, 245);
        private Color SelectBgCol = Color.FromArgb(37, 99, 235);

        public void ApplyColors(Color bg, Color arrowBg, Color border, Color text, Color selectBg)
        {
            BgCol = bg;
            ArrowBgCol = arrowBg;
            BorderCol = border;
            TextCol = text;
            SelectBgCol = selectBg;
            this.BackColor = bg;
            this.ForeColor = text;
            this.Invalidate();
        }

        public DarkComboBox()
        {
            this.DropDownStyle = ComboBoxStyle.DropDownList;
            this.DrawMode = DrawMode.OwnerDrawFixed;
            this.FlatStyle = FlatStyle.Flat;
            this.BackColor = BgCol;
            this.ForeColor = TextCol;
            this.ItemHeight = 18;
        }

        protected override void OnDrawItem(DrawItemEventArgs e)
        {
            if (e.Index < 0) return;
            bool selected = (e.State & DrawItemState.Selected) == DrawItemState.Selected;
            using (SolidBrush bg = new SolidBrush(selected ? SelectBgCol : BgCol))
            {
                e.Graphics.FillRectangle(bg, e.Bounds);
            }
            string txt = this.Items[e.Index].ToString();
            TextRenderer.DrawText(e.Graphics, txt, this.Font, e.Bounds, selected ? Color.White : TextCol, TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);
        }

        protected override void WndProc(ref Message m)
        {
            base.WndProc(ref m);
            if (m.Msg == WM_PAINT)
            {
                using (Graphics g = Graphics.FromHwnd(this.Handle))
                {
                    int btnW = 20;
                    Rectangle full = new Rectangle(0, 0, this.Width - 1, this.Height - 1);
                    Rectangle btnRect = new Rectangle(this.Width - btnW - 1, 1, btnW, this.Height - 2);

                    using (SolidBrush bg = new SolidBrush(BgCol))
                    {
                        g.FillRectangle(bg, 1, 1, this.Width - btnW - 2, this.Height - 2);
                    }
                    using (SolidBrush abg = new SolidBrush(ArrowBgCol))
                    {
                        g.FillRectangle(abg, btnRect);
                    }
                    using (Pen pen = new Pen(BorderCol, 1f))
                    {
                        g.DrawRectangle(pen, full);
                        g.DrawLine(pen, this.Width - btnW - 1, 1, this.Width - btnW - 1, this.Height - 2);
                    }

                    string txt = this.SelectedItem != null ? this.SelectedItem.ToString() : "";
                    Rectangle textRect = new Rectangle(6, 0, Math.Max(0, this.Width - btnW - 8), this.Height);
                    TextRenderer.DrawText(g, txt, this.Font, textRect, this.Enabled ? TextCol : Color.FromArgb(115, 115, 122), TextFormatFlags.Left | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPrefix);

                    int cx = btnRect.X + btnRect.Width / 2;
                    int cy = btnRect.Y + btnRect.Height / 2;
                    using (Pen ap = new Pen(TextCol, 1.4f))
                    {
                        g.DrawLine(ap, cx - 4, cy - 2, cx, cy + 2);
                        g.DrawLine(ap, cx, cy + 2, cx + 4, cy - 2);
                    }
                }
            }
        }
    }

    public class DarkNumberBox : Panel
    {
        private readonly TextBox txt;
        private readonly Panel txtPad;
        private readonly Panel spinner;
        private readonly Button btnUp;
        private readonly Button btnDown;
        private Color borderCol = Color.FromArgb(92, 97, 106);
        private Color arrowCol = Color.FromArgb(220, 224, 230);
        private decimal _min;
        private decimal _max;
        private decimal _inc;
        private int _decimals;
        private decimal _value;

        public decimal Minimum { get { return _min; } set { _min = value; } }
        public decimal Maximum { get { return _max; } set { _max = value; } }
        public decimal Increment { get { return _inc; } set { _inc = value; } }
        public int DecimalPlaces { get { return _decimals; } set { _decimals = value; UpdateText(); } }

        public decimal Value
        {
            get
            {
                ParseFromText();
                return _value;
            }
            set
            {
                decimal v = value;
                if (v < _min) v = _min;
                if (v > _max) v = _max;
                _value = Math.Round(v, _decimals);
                UpdateText();
            }
        }

        public DarkNumberBox(decimal min, decimal max, decimal inc, int decimals, decimal val, int width)
        {
            _min = min;
            _max = max;
            _inc = inc;
            _decimals = decimals;
            _value = val;

            this.Width = width;
            this.Height = 24;
            this.BackColor = Color.FromArgb(36, 38, 42);
            this.Padding = new Padding(1);

            spinner = new Panel();
            spinner.Dock = DockStyle.Right;
            spinner.Width = 18;
            spinner.BackColor = Color.FromArgb(60, 64, 70);

            btnUp = new Button();
            btnUp.Dock = DockStyle.Top;
            btnUp.Height = 11;
            btnUp.Text = "";
            btnUp.FlatStyle = FlatStyle.Flat;
            btnUp.FlatAppearance.BorderSize = 0;
            btnUp.FlatAppearance.MouseOverBackColor = Color.FromArgb(84, 89, 98);
            btnUp.BackColor = Color.FromArgb(60, 64, 70);
            btnUp.TabStop = false;
            btnUp.Paint += delegate(object s, PaintEventArgs pe)
            {
                int cx = btnUp.Width / 2;
                int cy = btnUp.Height / 2;
                using (Pen ap = new Pen(arrowCol, 1.3f))
                {
                    pe.Graphics.DrawLine(ap, cx - 3, cy + 1, cx, cy - 2);
                    pe.Graphics.DrawLine(ap, cx, cy - 2, cx + 3, cy + 1);
                }
            };
            btnUp.Click += delegate { Step(1); };

            btnDown = new Button();
            btnDown.Dock = DockStyle.Fill;
            btnDown.Text = "";
            btnDown.FlatStyle = FlatStyle.Flat;
            btnDown.FlatAppearance.BorderSize = 0;
            btnDown.FlatAppearance.MouseOverBackColor = Color.FromArgb(84, 89, 98);
            btnDown.BackColor = Color.FromArgb(60, 64, 70);
            btnDown.TabStop = false;
            btnDown.Paint += delegate(object s, PaintEventArgs pe)
            {
                int cx = btnDown.Width / 2;
                int cy = btnDown.Height / 2;
                using (Pen ap = new Pen(arrowCol, 1.3f))
                {
                    pe.Graphics.DrawLine(ap, cx - 3, cy - 1, cx, cy + 2);
                    pe.Graphics.DrawLine(ap, cx, cy + 2, cx + 3, cy - 1);
                }
            };
            btnDown.Click += delegate { Step(-1); };

            spinner.Controls.Add(btnDown);
            spinner.Controls.Add(btnUp);

            txt = new TextBox();
            txt.Dock = DockStyle.Fill;
            txt.BorderStyle = BorderStyle.None;
            txt.BackColor = Color.FromArgb(36, 38, 42);
            txt.ForeColor = Color.FromArgb(242, 243, 245);
            txt.TextAlign = HorizontalAlignment.Center;
            txt.Font = new Font("Microsoft YaHei UI", 8.8f, FontStyle.Regular);
            txt.Leave += delegate { ParseFromText(); UpdateText(); };
            txt.KeyDown += delegate(object s, KeyEventArgs e)
            {
                if (e.KeyCode == Keys.Up) { Step(1); e.SuppressKeyPress = true; }
                else if (e.KeyCode == Keys.Down) { Step(-1); e.SuppressKeyPress = true; }
            };
            txt.MouseWheel += delegate(object s, MouseEventArgs e)
            {
                Step(e.Delta > 0 ? 1 : -1);
            };

            txtPad = new Panel();
            txtPad.Dock = DockStyle.Fill;
            txtPad.BackColor = Color.FromArgb(36, 38, 42);
            txtPad.Padding = new Padding(2, 4, 2, 2);
            txtPad.Controls.Add(txt);

            this.Controls.Add(txtPad);
            this.Controls.Add(spinner);
            UpdateText();
        }

        public void ApplyColors(Color bg, Color text, Color spinBg, Color spinHover, Color spinArrow, Color border)
        {
            this.BackColor = bg;
            txtPad.BackColor = bg;
            txt.BackColor = bg;
            txt.ForeColor = text;
            spinner.BackColor = spinBg;
            btnUp.BackColor = spinBg;
            btnDown.BackColor = spinBg;
            btnUp.FlatAppearance.MouseOverBackColor = spinHover;
            btnDown.FlatAppearance.MouseOverBackColor = spinHover;
            arrowCol = spinArrow;
            borderCol = border;
            btnUp.Invalidate();
            btnDown.Invalidate();
            this.Invalidate();
        }

        private void Step(int dir)
        {
            ParseFromText();
            Value = _value + dir * _inc;
        }

        private void ParseFromText()
        {
            decimal parsed;
            if (decimal.TryParse(txt.Text.Trim(), NumberStyles.Number, CultureInfo.InvariantCulture, out parsed))
            {
                if (parsed < _min) parsed = _min;
                if (parsed > _max) parsed = _max;
                _value = Math.Round(parsed, _decimals);
            }
        }

        private void UpdateText()
        {
            string fmt = _decimals > 0 ? "0." + new string('0', _decimals) : "0";
            txt.Text = _value.ToString(fmt, CultureInfo.InvariantCulture);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            using (Pen pen = new Pen(borderCol, 1f))
            {
                e.Graphics.DrawRectangle(pen, 0, 0, this.Width - 1, this.Height - 1);
            }
        }

        protected override void OnEnabledChanged(EventArgs e)
        {
            base.OnEnabledChanged(e);
            txt.Enabled = this.Enabled;
            btnUp.Enabled = this.Enabled;
            btnDown.Enabled = this.Enabled;
        }
    }

    public class ShadingRule
    {
        public bool Enabled = true;
        public string Keyword = "";
        public string Mode = "inline"; // "inline", "para", or "line"
        public string TextColor = "#1e40af";
        public string BgColor = "";
        public string BorderColor = "";

        public ShadingRule Clone()
        {
            ShadingRule r = new ShadingRule();
            r.Enabled = this.Enabled;
            r.Keyword = this.Keyword;
            r.Mode = this.Mode;
            r.TextColor = this.TextColor;
            r.BgColor = this.BgColor;
            r.BorderColor = this.BorderColor;
            return r;
        }
    }

    public class ShadingConfig
    {
        public bool AutoHeadingHierarchy = true; // Auto-center highest heading present; shade next level down
        public bool PromoteTopHeadingToH1 = false; // If highest heading is H2-H6, shift levels up to H1
        public bool PageBreakBeforeH1 = false; // Insert page break before each H1 (native or promoted), skipping the first one

        public bool ShadeH1 = false;
        public string H1Bg = "#e0e7ff";
        public string H1Border = "";

        public bool ShadeH2 = true;
        public string H2Bg = "#eff6ff";
        public string H2Border = "#1e3a8a";

        public bool ShadeH3 = false;
        public string H3Bg = "#f1f5f9";
        public string H3Border = "#3b82f6";

        public bool ShadeH4 = false;
        public string H4Bg = "#f8fafc";
        public string H4Border = "#64748b";

        public bool ShadeH5 = false;
        public string H5Bg = "#f8fafc";
        public string H5Border = "#94a3b8";

        public bool ShadeH6 = false;
        public string H6Bg = "#f8fafc";
        public string H6Border = "#cbd5e1";

        public bool ShadeBlockquote = true;
        public string BqBg = "#f8fafc";
        public string BqBorder = "#94a3b8";

        public bool ShadeTh = true;
        public string ThBg = "#f1f5f9";

        public bool ShadeTableZebra = false;
        public string ZebraBg = "#f8fafc";

        public bool ShadeCode = true;
        public string CodeBg = "#f3f4f6";
        public string PreBg = "#f8fafc";

        // Custom page-break rule (one symbol per line; preserves ';' and ',' inside HTML/CSS)
        public bool EnableCustomPageBreak = false;
        public string PageBreakSymbols = "[page]\r\n<!-- pagebreak -->\r\n<div style=\"page-break-after: always;\"></div>";
        public string PageBreakMode = "exact"; // "exact" (replace line) or "prefix" (break before line)

        public static string[] SplitPageBreakSymbols(string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return new string[0];
            string normalized = raw.Replace("\r\n", "\n").Replace("\r", "\n");
            string[] lines = normalized.Split(new char[] { '\n' }, StringSplitOptions.RemoveEmptyEntries);
            List<string> list = new List<string>();
            foreach (string l in lines)
            {
                string t = l.Trim();
                if (t.Length > 0) list.Add(t);
            }
            return list.ToArray();
        }

        public List<ShadingRule> Rules = new List<ShadingRule>();

        public static ShadingConfig CreateDefault()
        {
            ShadingConfig c = new ShadingConfig();
            c.Rules.Add(new ShadingRule { Enabled = true, Keyword = "【考点】", Mode = "para", TextColor = "#065f46", BgColor = "#f0fdf4", BorderColor = "#10b981" });
            c.Rules.Add(new ShadingRule { Enabled = true, Keyword = "【答案】", Mode = "inline", TextColor = "#1e40af", BgColor = "", BorderColor = "" });
            c.Rules.Add(new ShadingRule { Enabled = true, Keyword = "【解析】", Mode = "inline", TextColor = "#9a3412", BgColor = "", BorderColor = "" });
            return c;
        }

        public ShadingConfig Clone()
        {
            ShadingConfig c = new ShadingConfig();
            c.AutoHeadingHierarchy = this.AutoHeadingHierarchy;
            c.PromoteTopHeadingToH1 = this.PromoteTopHeadingToH1;
            c.PageBreakBeforeH1 = this.PageBreakBeforeH1;
            c.ShadeH1 = this.ShadeH1;
            c.H1Bg = this.H1Bg;
            c.H1Border = this.H1Border;
            c.ShadeH2 = this.ShadeH2;
            c.H2Bg = this.H2Bg;
            c.H2Border = this.H2Border;
            c.ShadeH3 = this.ShadeH3;
            c.H3Bg = this.H3Bg;
            c.H3Border = this.H3Border;
            c.ShadeH4 = this.ShadeH4;
            c.H4Bg = this.H4Bg;
            c.H4Border = this.H4Border;
            c.ShadeH5 = this.ShadeH5;
            c.H5Bg = this.H5Bg;
            c.H5Border = this.H5Border;
            c.ShadeH6 = this.ShadeH6;
            c.H6Bg = this.H6Bg;
            c.H6Border = this.H6Border;
            c.ShadeBlockquote = this.ShadeBlockquote;
            c.BqBg = this.BqBg;
            c.BqBorder = this.BqBorder;
            c.ShadeTh = this.ShadeTh;
            c.ThBg = this.ThBg;
            c.ShadeTableZebra = this.ShadeTableZebra;
            c.ZebraBg = this.ZebraBg;
            c.ShadeCode = this.ShadeCode;
            c.CodeBg = this.CodeBg;
            c.PreBg = this.PreBg;
            c.EnableCustomPageBreak = this.EnableCustomPageBreak;
            c.PageBreakSymbols = this.PageBreakSymbols;
            c.PageBreakMode = this.PageBreakMode;
            foreach (ShadingRule r in this.Rules) c.Rules.Add(r.Clone());
            return c;
        }

        private static string GetPath()
        {
            string appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            return Path.Combine(appData, "MdToPdfApp", "shading_rules.tsv");
        }

        public static ShadingConfig Load()
        {
            ShadingConfig c = CreateDefault();
            try
            {
                string path = GetPath();
                if (!File.Exists(path)) return c;
                string[] lines = File.ReadAllLines(path, Encoding.UTF8);
                List<ShadingRule> loadedRules = new List<ShadingRule>();
                bool hasRuleLine = false;
                foreach (string line in lines)
                {
                    if (string.IsNullOrWhiteSpace(line)) continue;
                    if (line.StartsWith("OPT\t"))
                    {
                        string[] parts = line.Split('\t');
                        if (parts.Length >= 3)
                        {
                            string k = parts[1];
                            string v = parts[2];
                            bool bv;
                            if (k == "AutoHeadingHierarchy" && bool.TryParse(v, out bv)) c.AutoHeadingHierarchy = bv;
                            else if (k == "PromoteTopHeadingToH1" && bool.TryParse(v, out bv)) c.PromoteTopHeadingToH1 = bv;
                            else if (k == "PageBreakBeforeH1" && bool.TryParse(v, out bv)) c.PageBreakBeforeH1 = bv;
                            else if (k == "ShadeH1" && bool.TryParse(v, out bv)) c.ShadeH1 = bv;
                            else if (k == "H1Bg") c.H1Bg = v;
                            else if (k == "H1Border") c.H1Border = v;
                            else if (k == "ShadeH2" && bool.TryParse(v, out bv)) c.ShadeH2 = bv;
                            else if (k == "H2Bg") c.H2Bg = v;
                            else if (k == "H2Border") c.H2Border = v;
                            else if (k == "ShadeH3" && bool.TryParse(v, out bv)) c.ShadeH3 = bv;
                            else if (k == "H3Bg") c.H3Bg = v;
                            else if (k == "H3Border") c.H3Border = v;
                            else if (k == "ShadeH4" && bool.TryParse(v, out bv)) c.ShadeH4 = bv;
                            else if (k == "H4Bg") c.H4Bg = v;
                            else if (k == "H4Border") c.H4Border = v;
                            else if (k == "ShadeH5" && bool.TryParse(v, out bv)) c.ShadeH5 = bv;
                            else if (k == "H5Bg") c.H5Bg = v;
                            else if (k == "H5Border") c.H5Border = v;
                            else if (k == "ShadeH6" && bool.TryParse(v, out bv)) c.ShadeH6 = bv;
                            else if (k == "H6Bg") c.H6Bg = v;
                            else if (k == "H6Border") c.H6Border = v;
                            else if (k == "ShadeBlockquote" && bool.TryParse(v, out bv)) c.ShadeBlockquote = bv;
                            else if (k == "BqBg") c.BqBg = v;
                            else if (k == "BqBorder") c.BqBorder = v;
                            else if (k == "ShadeTh" && bool.TryParse(v, out bv)) c.ShadeTh = bv;
                            else if (k == "ThBg") c.ThBg = v;
                            else if (k == "ShadeTableZebra" && bool.TryParse(v, out bv)) c.ShadeTableZebra = bv;
                            else if (k == "ZebraBg") c.ZebraBg = v;
                            else if (k == "ShadeCode" && bool.TryParse(v, out bv)) c.ShadeCode = bv;
                            else if (k == "CodeBg") c.CodeBg = v;
                            else if (k == "PreBg") c.PreBg = v;
                            else if (k == "EnableCustomPageBreak" && bool.TryParse(v, out bv)) c.EnableCustomPageBreak = bv;
                            else if (k == "PageBreakSymbols") c.PageBreakSymbols = v.Replace("\\n", "\r\n");
                            else if (k == "PageBreakMode") c.PageBreakMode = (v == "prefix" ? "prefix" : "exact");
                        }
                    }
                    else if (line.StartsWith("RULE\t"))
                    {
                        hasRuleLine = true;
                        string[] parts = line.Split('\t');
                        if (parts.Length >= 7)
                        {
                            bool en;
                            bool.TryParse(parts[1], out en);
                            ShadingRule r = new ShadingRule();
                            r.Enabled = en;
                            r.Keyword = parts[2];
                            r.Mode = (parts[3] == "para" || parts[3] == "line") ? parts[3] : "inline";
                            r.TextColor = parts[4];
                            r.BgColor = parts[5];
                            r.BorderColor = parts[6];
                            loadedRules.Add(r);
                        }
                    }
                }
                if (hasRuleLine) c.Rules = loadedRules;
            }
            catch { }
            return c;
        }

        public void Save()
        {
            try
            {
                string path = GetPath();
                Directory.CreateDirectory(Path.GetDirectoryName(path));
                StringBuilder sb = new StringBuilder();
                sb.AppendLine("OPT\tAutoHeadingHierarchy\t" + AutoHeadingHierarchy);
                sb.AppendLine("OPT\tPromoteTopHeadingToH1\t" + PromoteTopHeadingToH1);
                sb.AppendLine("OPT\tPageBreakBeforeH1\t" + PageBreakBeforeH1);
                sb.AppendLine("OPT\tShadeH1\t" + ShadeH1);
                sb.AppendLine("OPT\tH1Bg\t" + CleanTab(H1Bg));
                sb.AppendLine("OPT\tH1Border\t" + CleanTab(H1Border));
                sb.AppendLine("OPT\tShadeH2\t" + ShadeH2);
                sb.AppendLine("OPT\tH2Bg\t" + CleanTab(H2Bg));
                sb.AppendLine("OPT\tH2Border\t" + CleanTab(H2Border));
                sb.AppendLine("OPT\tShadeH3\t" + ShadeH3);
                sb.AppendLine("OPT\tH3Bg\t" + CleanTab(H3Bg));
                sb.AppendLine("OPT\tH3Border\t" + CleanTab(H3Border));
                sb.AppendLine("OPT\tShadeH4\t" + ShadeH4);
                sb.AppendLine("OPT\tH4Bg\t" + CleanTab(H4Bg));
                sb.AppendLine("OPT\tH4Border\t" + CleanTab(H4Border));
                sb.AppendLine("OPT\tShadeH5\t" + ShadeH5);
                sb.AppendLine("OPT\tH5Bg\t" + CleanTab(H5Bg));
                sb.AppendLine("OPT\tH5Border\t" + CleanTab(H5Border));
                sb.AppendLine("OPT\tShadeH6\t" + ShadeH6);
                sb.AppendLine("OPT\tH6Bg\t" + CleanTab(H6Bg));
                sb.AppendLine("OPT\tH6Border\t" + CleanTab(H6Border));
                sb.AppendLine("OPT\tShadeBlockquote\t" + ShadeBlockquote);
                sb.AppendLine("OPT\tBqBg\t" + CleanTab(BqBg));
                sb.AppendLine("OPT\tBqBorder\t" + CleanTab(BqBorder));
                sb.AppendLine("OPT\tShadeTh\t" + ShadeTh);
                sb.AppendLine("OPT\tThBg\t" + CleanTab(ThBg));
                sb.AppendLine("OPT\tShadeTableZebra\t" + ShadeTableZebra);
                sb.AppendLine("OPT\tZebraBg\t" + CleanTab(ZebraBg));
                sb.AppendLine("OPT\tShadeCode\t" + ShadeCode);
                sb.AppendLine("OPT\tCodeBg\t" + CleanTab(CodeBg));
                sb.AppendLine("OPT\tPreBg\t" + CleanTab(PreBg));
                sb.AppendLine("OPT\tEnableCustomPageBreak\t" + EnableCustomPageBreak);
                sb.AppendLine("OPT\tPageBreakSymbols\t" + CleanTab(PageBreakSymbols).Replace("\r\n", "\\n").Replace("\n", "\\n"));
                sb.AppendLine("OPT\tPageBreakMode\t" + (PageBreakMode == "prefix" ? "prefix" : "exact"));
                foreach (ShadingRule r in Rules)
                {
                    sb.AppendLine("RULE\t" + r.Enabled + "\t" + CleanTab(r.Keyword) + "\t" + r.Mode + "\t" +
                                  CleanTab(r.TextColor) + "\t" + CleanTab(r.BgColor) + "\t" + CleanTab(r.BorderColor));
                }
                File.WriteAllText(path, sb.ToString(), Encoding.UTF8);
            }
            catch { }
        }

        private static string CleanTab(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s.Replace("\t", " ");
        }
    }

    public class ShadingDialog : Form
    {
        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        private readonly ShadingConfig cfg;
        private readonly ThemePalette theme;
        public ShadingConfig ResultConfig { get { return cfg; } }

        private DarkCheckBox chkAutoHeading, chkPromoteH1, chkPbBeforeH1, chkH1, chkH2, chkH3, chkH4, chkH5, chkH6, chkBq, chkTh, chkZebra, chkCode, chkPageBreak;
        private TextBox txtPageBreakSyms;
        private DarkComboBox cmbPageBreakMode;
        private ListBox ruleList;

        public ShadingDialog(ShadingConfig source, ThemePalette t)
        {
            cfg = (source ?? ShadingConfig.CreateDefault()).Clone();
            theme = t ?? ThemePalette.CreateDark();
            BuildUi();
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            try
            {
                int useDark = theme.UseDarkChrome ? 1 : 0;
                if (DwmSetWindowAttribute(this.Handle, 20, ref useDark, sizeof(int)) != 0)
                {
                    DwmSetWindowAttribute(this.Handle, 19, ref useDark, sizeof(int));
                }
            }
            catch { }
        }

        private void BuildUi()
        {
            this.Text = "自定义底纹、关键字与分页规则";
            this.Size = new Size(760, 690);
            this.MinimumSize = new Size(700, 650);
            this.StartPosition = FormStartPosition.CenterParent;
            this.FormBorderStyle = FormBorderStyle.Sizable;
            this.Font = new Font("Microsoft YaHei UI", 9f, FontStyle.Regular);
            this.BackColor = theme.BgMain;
            this.ForeColor = theme.TextMain;

            // Built-in element shading switches (multi-level headings H1-H6 + block elements)
            Panel topPanel = new Panel();
            topPanel.Dock = DockStyle.Top;
            topPanel.Height = 204;
            topPanel.BackColor = theme.BgPanel;
            topPanel.Padding = new Padding(14, 8, 14, 8);

            DarkGroupBox grpBuiltin = new DarkGroupBox();
            grpBuiltin.Text = "基础元素与多级标题底纹开关";
            grpBuiltin.Dock = DockStyle.Fill;
            grpBuiltin.BackColor = theme.BgPanel;
            grpBuiltin.ForeColor = theme.TextSub;
            grpBuiltin.BorderColor = theme.Border;
            grpBuiltin.Padding = new Padding(10, 18, 10, 6);

            FlowLayoutPanel flAuto = new FlowLayoutPanel();
            flAuto.Dock = DockStyle.Top;
            flAuto.Height = 82;
            flAuto.FlowDirection = FlowDirection.TopDown;
            flAuto.WrapContents = false;

            chkAutoHeading = MakeCheck("自动识别最高级标题居中，次一级标题开始设置底纹（兼容 Markdown 与 Word）", cfg.AutoHeadingHierarchy);
            chkPromoteH1 = MakeCheck("最高级标题不是一级时，强制升级到一级 (H1) 显示（如 H3→H1、H4→H2）", cfg.PromoteTopHeadingToH1);
            chkPbBeforeH1 = MakeCheck("在一级标题 (H1) 前强制分页（含强制升级后的 H1，自动跳过文首首个 H1）", cfg.PageBreakBeforeH1);
            flAuto.Controls.Add(chkAutoHeading);
            flAuto.Controls.Add(chkPromoteH1);
            flAuto.Controls.Add(chkPbBeforeH1);

            FlowLayoutPanel flHeadings = new FlowLayoutPanel();
            flHeadings.Dock = DockStyle.Top;
            flHeadings.Height = 32;
            flHeadings.FlowDirection = FlowDirection.LeftToRight;
            flHeadings.WrapContents = false;

            Label lblHdShade = new Label();
            lblHdShade.Text = "标题底纹：";
            lblHdShade.AutoSize = true;
            lblHdShade.ForeColor = theme.TextSub;
            lblHdShade.Margin = new Padding(0, 5, 6, 0);

            chkH1 = MakeCheck("一级 (H1)", cfg.ShadeH1);
            chkH2 = MakeCheck("二级 (H2)", cfg.ShadeH2);
            chkH3 = MakeCheck("三级 (H3)", cfg.ShadeH3);
            chkH4 = MakeCheck("四级 (H4)", cfg.ShadeH4);
            chkH5 = MakeCheck("五级 (H5)", cfg.ShadeH5);
            chkH6 = MakeCheck("六级 (H6)", cfg.ShadeH6);
            flHeadings.Controls.AddRange(new Control[] { lblHdShade, chkH1, chkH2, chkH3, chkH4, chkH5, chkH6 });

            FlowLayoutPanel flBuilt = new FlowLayoutPanel();
            flBuilt.Dock = DockStyle.Fill;
            flBuilt.FlowDirection = FlowDirection.LeftToRight;
            flBuilt.WrapContents = true;

            Label lblOtherShade = new Label();
            lblOtherShade.Text = "其他元素：";
            lblOtherShade.AutoSize = true;
            lblOtherShade.ForeColor = theme.TextSub;
            lblOtherShade.Margin = new Padding(0, 5, 6, 0);

            chkBq = MakeCheck("引用块 (>)", cfg.ShadeBlockquote);
            chkTh = MakeCheck("表头 (th)", cfg.ShadeTh);
            chkZebra = MakeCheck("表格隔行斑马纹", cfg.ShadeTableZebra);
            chkCode = MakeCheck("代码 (code/pre)", cfg.ShadeCode);

            flBuilt.Controls.AddRange(new Control[] { lblOtherShade, chkBq, chkTh, chkZebra, chkCode });
            grpBuiltin.Controls.Add(flBuilt);
            grpBuiltin.Controls.Add(flHeadings);
            grpBuiltin.Controls.Add(flAuto);
            topPanel.Controls.Add(grpBuiltin);

            // Custom page-break rule panel
            Panel pbPanel = new Panel();
            pbPanel.Dock = DockStyle.Top;
            pbPanel.Height = 142;
            pbPanel.BackColor = theme.BgPanel;
            pbPanel.Padding = new Padding(14, 0, 14, 8);

            DarkGroupBox grpPb = new DarkGroupBox();
            grpPb.Text = "自定义分页符规则（每行填一个符号，支持含分号/逗号的 HTML 标签如 <div style=\"page-break-after: always;\"></div>）";
            grpPb.Dock = DockStyle.Fill;
            grpPb.BackColor = theme.BgPanel;
            grpPb.ForeColor = theme.TextSub;
            grpPb.BorderColor = theme.Border;
            grpPb.Padding = new Padding(10, 18, 10, 8);

            FlowLayoutPanel flPb1 = new FlowLayoutPanel();
            flPb1.Dock = DockStyle.Top;
            flPb1.Height = 32;
            flPb1.FlowDirection = FlowDirection.LeftToRight;
            flPb1.WrapContents = false;

            chkPageBreak = MakeCheck("启用自定义分页符", cfg.EnableCustomPageBreak);
            chkPageBreak.Margin = new Padding(0, 4, 18, 0);

            Label lblPbMode = new Label();
            lblPbMode.Text = "触发方式：";
            lblPbMode.AutoSize = true;
            lblPbMode.ForeColor = theme.TextSub;
            lblPbMode.Margin = new Padding(0, 6, 4, 0);

            cmbPageBreakMode = new DarkComboBox();
            cmbPageBreakMode.Items.AddRange(new object[] { "整行匹配并分页（不显示符号本身）", "行首匹配并在该行前分页（保留该行）" });
            cmbPageBreakMode.SelectedIndex = cfg.PageBreakMode == "prefix" ? 1 : 0;
            cmbPageBreakMode.Width = 260;
            cmbPageBreakMode.Margin = new Padding(0, 2, 0, 0);
            cmbPageBreakMode.ApplyColors(theme.BgInput, theme.SpinnerBg, theme.Border, theme.TextMain, theme.BtnPrimary);

            flPb1.Controls.AddRange(new Control[] { chkPageBreak, lblPbMode, cmbPageBreakMode });

            Panel pbRow2 = new Panel();
            pbRow2.Dock = DockStyle.Fill;
            pbRow2.Padding = new Padding(0, 4, 0, 0);

            Label lblPbSym = new Label();
            lblPbSym.Text = "分页符号\n（每行一个）：";
            lblPbSym.AutoSize = false;
            lblPbSym.Width = 88;
            lblPbSym.Dock = DockStyle.Left;
            lblPbSym.ForeColor = theme.TextSub;
            lblPbSym.Padding = new Padding(0, 4, 4, 0);

            txtPageBreakSyms = new TextBox();
            txtPageBreakSyms.Dock = DockStyle.Fill;
            txtPageBreakSyms.Multiline = true;
            txtPageBreakSyms.ScrollBars = ScrollBars.Vertical;
            txtPageBreakSyms.Text = (cfg.PageBreakSymbols ?? "").Replace("\r\n", "\n").Replace("\n", "\r\n");
            txtPageBreakSyms.BackColor = theme.BgInput;
            txtPageBreakSyms.ForeColor = theme.TextMain;
            txtPageBreakSyms.BorderStyle = BorderStyle.FixedSingle;
            txtPageBreakSyms.Font = new Font("Microsoft YaHei UI", 8.8f, FontStyle.Regular);

            pbRow2.Controls.Add(txtPageBreakSyms);
            pbRow2.Controls.Add(lblPbSym);

            grpPb.Controls.Add(pbRow2);
            grpPb.Controls.Add(flPb1);
            pbPanel.Controls.Add(grpPb);

            // Bottom buttons
            Panel bottomPanel = new Panel();
            bottomPanel.Dock = DockStyle.Bottom;
            bottomPanel.Height = 52;
            bottomPanel.BackColor = theme.BgPanel;
            bottomPanel.Padding = new Padding(14, 10, 14, 10);

            FlowLayoutPanel leftAct = new FlowLayoutPanel();
            leftAct.Dock = DockStyle.Left;
            leftAct.AutoSize = true;
            leftAct.FlowDirection = FlowDirection.LeftToRight;
            leftAct.WrapContents = false;

            Button btnAllOff = MakeBtn("一键纯白无底纹", 122, false);
            btnAllOff.Margin = new Padding(0, 0, 8, 0);
            btnAllOff.Click += delegate
            {
                chkAutoHeading.Checked = false;
                chkPromoteH1.Checked = false;
                chkH1.Checked = false;
                chkH2.Checked = false;
                chkH3.Checked = false;
                chkH4.Checked = false;
                chkH5.Checked = false;
                chkH6.Checked = false;
                chkBq.Checked = false;
                chkTh.Checked = false;
                chkZebra.Checked = false;
                chkCode.Checked = false;
                foreach (ShadingRule r in cfg.Rules) r.BgColor = "";
                RefreshList();
            };

            Button btnRestore = MakeBtn("恢复默认规则", 108, false);
            btnRestore.Click += delegate
            {
                ShadingConfig d = ShadingConfig.CreateDefault();
                chkAutoHeading.Checked = d.AutoHeadingHierarchy;
                chkPromoteH1.Checked = d.PromoteTopHeadingToH1;
                chkPbBeforeH1.Checked = d.PageBreakBeforeH1;
                chkH1.Checked = d.ShadeH1;
                chkH2.Checked = d.ShadeH2;
                chkH3.Checked = d.ShadeH3;
                chkH4.Checked = d.ShadeH4;
                chkH5.Checked = d.ShadeH5;
                chkH6.Checked = d.ShadeH6;
                chkBq.Checked = d.ShadeBlockquote;
                chkTh.Checked = d.ShadeTh;
                chkZebra.Checked = d.ShadeTableZebra;
                chkCode.Checked = d.ShadeCode;
                cfg.Rules = d.Rules;
                chkPageBreak.Checked = d.EnableCustomPageBreak;
                txtPageBreakSyms.Text = d.PageBreakSymbols;
                cmbPageBreakMode.SelectedIndex = d.PageBreakMode == "prefix" ? 1 : 0;
                RefreshList();
            };

            leftAct.Controls.Add(btnAllOff);
            leftAct.Controls.Add(btnRestore);

            FlowLayoutPanel rightAct = new FlowLayoutPanel();
            rightAct.Dock = DockStyle.Right;
            rightAct.AutoSize = true;
            rightAct.FlowDirection = FlowDirection.LeftToRight;
            rightAct.WrapContents = false;

            Button btnOk = MakeBtn("保存", 86, true);
            btnOk.Margin = new Padding(0, 0, 8, 0);
            btnOk.Click += delegate
            {
                cfg.AutoHeadingHierarchy = chkAutoHeading.Checked;
                cfg.PromoteTopHeadingToH1 = chkPromoteH1.Checked;
                cfg.PageBreakBeforeH1 = chkPbBeforeH1.Checked;
                cfg.ShadeH1 = chkH1.Checked;
                cfg.ShadeH2 = chkH2.Checked;
                cfg.ShadeH3 = chkH3.Checked;
                cfg.ShadeH4 = chkH4.Checked;
                cfg.ShadeH5 = chkH5.Checked;
                cfg.ShadeH6 = chkH6.Checked;
                cfg.ShadeBlockquote = chkBq.Checked;
                cfg.ShadeTh = chkTh.Checked;
                cfg.ShadeTableZebra = chkZebra.Checked;
                cfg.ShadeCode = chkCode.Checked;
                cfg.EnableCustomPageBreak = chkPageBreak.Checked;
                cfg.PageBreakSymbols = txtPageBreakSyms.Text.Trim();
                cfg.PageBreakMode = cmbPageBreakMode.SelectedIndex == 1 ? "prefix" : "exact";
                this.DialogResult = DialogResult.OK;
                this.Close();
            };

            Button btnCancel = MakeBtn("取消", 76, false);
            btnCancel.Click += delegate
            {
                this.DialogResult = DialogResult.Cancel;
                this.Close();
            };

            DarkButton btnHelpDrawer = RuleHelpDrawer.Attach(this, theme, "shading", 350);
            btnHelpDrawer.Height = 30;
            btnHelpDrawer.Margin = new Padding(0, 0, 8, 0);

            rightAct.Controls.Add(btnHelpDrawer);
            rightAct.Controls.Add(btnOk);
            rightAct.Controls.Add(btnCancel);

            bottomPanel.Controls.Add(leftAct);
            bottomPanel.Controls.Add(rightAct);

            // Center: custom keyword rules list + side buttons
            Panel centerPanel = new Panel();
            centerPanel.Dock = DockStyle.Fill;
            centerPanel.Padding = new Padding(14, 10, 14, 10);
            centerPanel.BackColor = theme.BgMain;

            Label lblTip = new Label();
            lblTip.Text = "自定义关键字规则（可添加如：答案、【答案】、注意、【重点】等；双击可编辑）";
            lblTip.Dock = DockStyle.Top;
            lblTip.Height = 24;
            lblTip.ForeColor = theme.TextSub;

            Panel rightTools = new Panel();
            rightTools.Dock = DockStyle.Right;
            rightTools.Width = 104;
            rightTools.Padding = new Padding(10, 0, 0, 0);

            Button btnAdd = MakeBtn("新增规则", 92, true);
            btnAdd.Location = new Point(10, 0);
            btnAdd.Click += delegate
            {
                ShadingRule nr = new ShadingRule { Enabled = true, Keyword = "答案", Mode = "inline", TextColor = "#1e40af", BgColor = "#eff6ff", BorderColor = "" };
                using (RuleEditDialog ed = new RuleEditDialog(nr, theme, true))
                {
                    if (ed.ShowDialog(this) == DialogResult.OK)
                    {
                        cfg.Rules.Add(nr);
                        RefreshList();
                        ruleList.SelectedIndex = cfg.Rules.Count - 1;
                    }
                }
            };

            Button btnEdit = MakeBtn("编辑规则", 92, false);
            btnEdit.Location = new Point(10, 34);
            btnEdit.Click += delegate { EditSelectedRule(); };

            Button btnCopy = MakeBtn("复制规则", 92, false);
            btnCopy.Location = new Point(10, 68);
            btnCopy.Click += delegate
            {
                int idx = ruleList.SelectedIndex;
                if (idx < 0 || idx >= cfg.Rules.Count)
                {
                    MessageBox.Show(this, "请先在左侧选择一条要复制的规则。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return;
                }
                ShadingRule cloned = cfg.Rules[idx].Clone();
                using (RuleEditDialog ed = new RuleEditDialog(cloned, theme, true))
                {
                    ed.Text = "复制关键字规则";
                    if (ed.ShowDialog(this) == DialogResult.OK)
                    {
                        cfg.Rules.Insert(idx + 1, cloned);
                        RefreshList();
                        ruleList.SelectedIndex = idx + 1;
                    }
                }
            };

            Button btnToggle = MakeBtn("启用/停用", 92, false);
            btnToggle.Location = new Point(10, 102);
            btnToggle.Click += delegate
            {
                int idx = ruleList.SelectedIndex;
                if (idx >= 0 && idx < cfg.Rules.Count)
                {
                    cfg.Rules[idx].Enabled = !cfg.Rules[idx].Enabled;
                    RefreshList();
                    ruleList.SelectedIndex = idx;
                }
            };

            Button btnDel = MakeBtn("删除规则", 92, false);
            btnDel.Location = new Point(10, 136);
            btnDel.Click += delegate
            {
                int idx = ruleList.SelectedIndex;
                if (idx >= 0 && idx < cfg.Rules.Count)
                {
                    cfg.Rules.RemoveAt(idx);
                    RefreshList();
                    if (cfg.Rules.Count > 0) ruleList.SelectedIndex = Math.Min(idx, cfg.Rules.Count - 1);
                }
            };

            rightTools.Controls.AddRange(new Control[] { btnAdd, btnEdit, btnCopy, btnToggle, btnDel });

            ruleList = new ListBox();
            ruleList.Dock = DockStyle.Fill;
            ruleList.BorderStyle = BorderStyle.FixedSingle;
            ruleList.BackColor = theme.BgInput;
            ruleList.ForeColor = theme.TextMain;
            ruleList.Font = new Font("Microsoft YaHei UI", 9.2f, FontStyle.Regular);
            ruleList.ItemHeight = 24;
            ruleList.DoubleClick += delegate { EditSelectedRule(); };

            Panel listArea = new Panel();
            listArea.Dock = DockStyle.Fill;
            listArea.Controls.Add(ruleList);
            listArea.Controls.Add(rightTools);

            centerPanel.Controls.Add(listArea);
            centerPanel.Controls.Add(lblTip);

            this.Controls.Add(centerPanel);
            this.Controls.Add(pbPanel);
            this.Controls.Add(topPanel);
            this.Controls.Add(bottomPanel);

            RefreshList();
        }

        private void EditSelectedRule()
        {
            int idx = ruleList.SelectedIndex;
            if (idx < 0 || idx >= cfg.Rules.Count) return;
            using (RuleEditDialog ed = new RuleEditDialog(cfg.Rules[idx], theme, false))
            {
                if (ed.ShowDialog(this) == DialogResult.OK)
                {
                    RefreshList();
                    ruleList.SelectedIndex = idx;
                }
            }
        }

        private void RefreshList()
        {
            ruleList.Items.Clear();
            foreach (ShadingRule r in cfg.Rules)
            {
                string st = r.Enabled ? "[启用]" : "[停用]";
                string md = r.Mode == "para" ? "整段底纹(开头)" : (r.Mode == "line" ? "整行着色(包含)" : "关键字着色");
                string bg = string.IsNullOrWhiteSpace(r.BgColor) ? "无" : r.BgColor;
                string bd = string.IsNullOrWhiteSpace(r.BorderColor) ? "无" : r.BorderColor;
                string tc = string.IsNullOrWhiteSpace(r.TextColor) ? "默认" : r.TextColor;
                ruleList.Items.Add(string.Format("{0}  {1}  |  {2}  |  字:{3}  底:{4}  边:{5}", st, r.Keyword, md, tc, bg, bd));
            }
        }

        private DarkCheckBox MakeCheck(string text, bool isChecked)
        {
            DarkCheckBox cb = new DarkCheckBox();
            cb.Text = text;
            cb.Checked = isChecked;
            cb.AutoSize = true;
            cb.Margin = new Padding(0, 2, 16, 4);
            cb.ForeColor = theme.TextMain;
            cb.BoxBg = theme.CheckBg;
            cb.BoxHoverBg = theme.CheckHoverBg;
            cb.BoxBorder = theme.CheckBorder;
            cb.BoxHoverBorder = theme.CheckHoverBorder;
            cb.CheckedBg = theme.BtnPrimary;
            return cb;
        }

        private Button MakeBtn(string text, int w, bool primary)
        {
            DarkButton b = new DarkButton();
            b.Text = text;
            b.Size = new Size(w, 30);
            b.BackColor = primary ? theme.BtnPrimary : theme.BtnSec;
            b.ForeColor = primary ? Color.White : theme.TextMain;
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderSize = primary ? 0 : 1;
            b.FlatAppearance.BorderColor = theme.Border;
            b.FlatAppearance.MouseOverBackColor = primary ? theme.BtnPrimaryHover : theme.BtnSecHover;
            b.Cursor = Cursors.Hand;
            return b;
        }
    }

    public class RuleEditDialog : Form
    {
        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        private readonly ShadingRule rule;
        private readonly ThemePalette theme;
        private TextBox txtKw, txtTextCol, txtBgCol, txtBorderCol;
        private DarkComboBox cmbMode;
        private DarkCheckBox chkEn;

        public RuleEditDialog(ShadingRule target, ThemePalette t, bool isNew)
        {
            rule = target;
            theme = t ?? ThemePalette.CreateDark();
            this.Text = isNew ? "新增关键字规则" : "编辑关键字规则";
            this.Size = new Size(450, 310);
            this.FormBorderStyle = FormBorderStyle.FixedDialog;
            this.MaximizeBox = false;
            this.MinimizeBox = false;
            this.StartPosition = FormStartPosition.CenterParent;
            this.Font = new Font("Microsoft YaHei UI", 9f, FontStyle.Regular);
            this.BackColor = theme.BgMain;
            this.ForeColor = theme.TextMain;
            BuildUi();
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            try
            {
                int useDark = theme.UseDarkChrome ? 1 : 0;
                if (DwmSetWindowAttribute(this.Handle, 20, ref useDark, sizeof(int)) != 0)
                {
                    DwmSetWindowAttribute(this.Handle, 19, ref useDark, sizeof(int));
                }
            }
            catch { }
        }

        private void BuildUi()
        {
            int y = 18;
            AddLabel("关键字：", 20, y + 3);
            txtKw = AddBox(rule.Keyword, 120, y, 290);
            y += 38;

            AddLabel("作用模式：", 20, y + 3);
            cmbMode = new DarkComboBox();
            cmbMode.Items.AddRange(new object[] { "关键字着色（行内匹配）", "整段底纹（段落开头匹配）", "整行着色（包含关键字即着色）" });
            cmbMode.SelectedIndex = rule.Mode == "para" ? 1 : (rule.Mode == "line" ? 2 : 0);
            cmbMode.Location = new Point(120, y);
            cmbMode.Width = 290;
            cmbMode.ApplyColors(theme.BgInput, theme.SpinnerBg, theme.Border, theme.TextMain, theme.BtnPrimary);
            this.Controls.Add(cmbMode);
            y += 38;

            AddLabel("文字颜色：", 20, y + 3);
            txtTextCol = AddBox(rule.TextColor, 120, y, 160);
            AddPickBtn(288, y, txtTextCol);
            AddClearBtn(356, y, txtTextCol);
            y += 38;

            AddLabel("底纹颜色：", 20, y + 3);
            txtBgCol = AddBox(rule.BgColor, 120, y, 160);
            AddPickBtn(288, y, txtBgCol);
            AddClearBtn(356, y, txtBgCol);
            y += 38;

            AddLabel("左侧色条：", 20, y + 3);
            txtBorderCol = AddBox(rule.BorderColor, 120, y, 160);
            AddPickBtn(288, y, txtBorderCol);
            AddClearBtn(356, y, txtBorderCol);
            y += 38;

            chkEn = new DarkCheckBox();
            chkEn.Text = "启用此规则";
            chkEn.Checked = rule.Enabled;
            chkEn.AutoSize = true;
            chkEn.Location = new Point(120, y);
            chkEn.ForeColor = theme.TextMain;
            chkEn.BoxBg = theme.CheckBg;
            chkEn.BoxHoverBg = theme.CheckHoverBg;
            chkEn.BoxBorder = theme.CheckBorder;
            chkEn.BoxHoverBorder = theme.CheckHoverBorder;
            chkEn.CheckedBg = theme.BtnPrimary;
            this.Controls.Add(chkEn);

            DarkButton btnOk = new DarkButton();
            btnOk.Text = "确定";
            btnOk.Size = new Size(76, 30);
            btnOk.Location = new Point(250, y - 4);
            btnOk.BackColor = theme.BtnPrimary;
            btnOk.ForeColor = Color.White;
            btnOk.FlatStyle = FlatStyle.Flat;
            btnOk.FlatAppearance.BorderSize = 0;
            btnOk.Click += delegate
            {
                string kw = txtKw.Text.Trim();
                if (string.IsNullOrEmpty(kw))
                {
                    MessageBox.Show(this, "关键字不能为空。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                rule.Keyword = kw;
                rule.Mode = cmbMode.SelectedIndex == 1 ? "para" : (cmbMode.SelectedIndex == 2 ? "line" : "inline");
                rule.TextColor = txtTextCol.Text.Trim();
                rule.BgColor = txtBgCol.Text.Trim();
                rule.BorderColor = txtBorderCol.Text.Trim();
                rule.Enabled = chkEn.Checked;
                this.DialogResult = DialogResult.OK;
                this.Close();
            };

            DarkButton btnCancel = new DarkButton();
            btnCancel.Text = "取消";
            btnCancel.Size = new Size(76, 30);
            btnCancel.Location = new Point(334, y - 4);
            btnCancel.BackColor = theme.BtnSec;
            btnCancel.ForeColor = theme.TextMain;
            btnCancel.FlatStyle = FlatStyle.Flat;
            btnCancel.FlatAppearance.BorderColor = theme.Border;
            btnCancel.FlatAppearance.BorderSize = 1;
            btnCancel.Click += delegate { this.DialogResult = DialogResult.Cancel; this.Close(); };

            this.Controls.Add(btnOk);
            this.Controls.Add(btnCancel);
        }

        private void AddLabel(string text, int x, int y)
        {
            Label l = new Label();
            l.Text = text;
            l.AutoSize = true;
            l.Location = new Point(x, y);
            l.ForeColor = theme.TextSub;
            this.Controls.Add(l);
        }

        private TextBox AddBox(string text, int x, int y, int w)
        {
            TextBox tb = new TextBox();
            tb.Text = text ?? "";
            tb.Location = new Point(x, y);
            tb.Width = w;
            tb.BackColor = theme.BgInput;
            tb.ForeColor = theme.TextMain;
            tb.BorderStyle = BorderStyle.FixedSingle;
            this.Controls.Add(tb);
            return tb;
        }

        private void AddPickBtn(int x, int y, TextBox target)
        {
            DarkButton b = new DarkButton();
            b.Text = "选色";
            b.Size = new Size(60, 24);
            b.Location = new Point(x, y - 1);
            b.BackColor = theme.BtnSec;
            b.ForeColor = theme.TextMain;
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderColor = theme.Border;
            b.FlatAppearance.BorderSize = 1;
            b.Click += delegate
            {
                using (ColorDialog cd = new ColorDialog())
                {
                    try
                    {
                        if (!string.IsNullOrWhiteSpace(target.Text))
                            cd.Color = ColorTranslator.FromHtml(target.Text.Trim());
                    }
                    catch { }
                    if (cd.ShowDialog(this) == DialogResult.OK)
                    {
                        target.Text = string.Format("#{0:x2}{1:x2}{2:x2}", cd.Color.R, cd.Color.G, cd.Color.B);
                    }
                }
            };
            this.Controls.Add(b);
        }

        private void AddClearBtn(int x, int y, TextBox target)
        {
            DarkButton b = new DarkButton();
            b.Text = "清空";
            b.Size = new Size(54, 24);
            b.Location = new Point(x, y - 1);
            b.BackColor = theme.BtnSec;
            b.ForeColor = theme.TextSub;
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderColor = theme.Border;
            b.FlatAppearance.BorderSize = 1;
            b.Click += delegate { target.Text = ""; };
            this.Controls.Add(b);
        }
    }

}
