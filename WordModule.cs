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
using System.Windows.Forms;
using System.Xml.Linq;

namespace MdToPdfApp
{
    public class WordOptions
    {
        // Engine & preset
        public string EngineMode = "reflow"; // "reflow" or "native"
        public bool FallbackToReflow = true;
        public string Preset = "exam"; // "exam", "notes", "report", "faithful", "custom"

        // Heading recognition
        public bool DetectHeadingByStyle = true;
        public bool DetectHeadingByOutline = true;
        public bool DetectHeadingByFontSize = true;
        public bool DetectCenteredBoldAsH1 = true;
        public bool DetectHeadingByNumbering = true;
        public string CustomH2Regex = @"^[一二三四五六七八九十百]+[、．.]\s*\S";
        public string CustomH3Regex = @"^(\([一二三四五六七八九十]+\)|（[一二三四五六七八九十]+）)\s*\S";
        public bool PageBreakBeforeH1 = false;
        public bool SkipToc = false;

        // Formatting & structure
        public bool PreserveAlignment = true;
        public bool PreserveFirstLineIndent = false;
        public bool PreserveTextColor = false;
        public bool PreserveHighlight = true;
        public bool PreserveParagraphShading = false;
        public bool PreserveImages = true;
        public bool PreserveTableMerge = true;
        public bool ConvertWordMath = true;
        public bool ExtractTextBoxes = true;
        public bool ApplyShadingRules = true;
        public bool ApplyCustomPageBreaks = true;

        public static WordOptions CreateDefault()
        {
            WordOptions o = new WordOptions();
            o.ApplyPreset("exam");
            return o;
        }

        public void ApplyPreset(string presetId)
        {
            string p = (presetId ?? "custom").ToLowerInvariant();
            if (p == "exam")
            {
                Preset = "exam";
                DetectHeadingByStyle = true;
                DetectHeadingByOutline = true;
                DetectHeadingByFontSize = true;
                DetectCenteredBoldAsH1 = true;
                DetectHeadingByNumbering = true;
                CustomH2Regex = @"^[一二三四五六七八九十百]+[、．.]\s*\S";
                CustomH3Regex = @"^(\([一二三四五六七八九十]+\)|（[一二三四五六七八九十]+）)\s*\S";
                PageBreakBeforeH1 = true;
                SkipToc = true;
                PreserveAlignment = true;
                PreserveFirstLineIndent = false;
                PreserveTextColor = false;
                PreserveHighlight = true;
                PreserveParagraphShading = false;
                PreserveImages = true;
                PreserveTableMerge = true;
                ConvertWordMath = true;
                ExtractTextBoxes = true;
                ApplyShadingRules = true;
                ApplyCustomPageBreaks = true;
            }
            else if (p == "notes")
            {
                Preset = "notes";
                DetectHeadingByStyle = true;
                DetectHeadingByOutline = true;
                DetectHeadingByFontSize = true;
                DetectCenteredBoldAsH1 = false;
                DetectHeadingByNumbering = true;
                CustomH2Regex = @"^[一二三四五六七八九十百]+[、．.]\s*\S";
                CustomH3Regex = @"^(\([一二三四五六七八九十]+\)|（[一二三四五六七八九十]+）|\d+\.\d+)\s*\S";
                PageBreakBeforeH1 = false;
                SkipToc = false;
                PreserveAlignment = true;
                PreserveFirstLineIndent = false;
                PreserveTextColor = false;
                PreserveHighlight = true;
                PreserveParagraphShading = true;
                PreserveImages = true;
                PreserveTableMerge = true;
                ConvertWordMath = true;
                ExtractTextBoxes = true;
                ApplyShadingRules = true;
                ApplyCustomPageBreaks = true;
            }
            else if (p == "report")
            {
                Preset = "report";
                DetectHeadingByStyle = true;
                DetectHeadingByOutline = true;
                DetectHeadingByFontSize = false;
                DetectCenteredBoldAsH1 = false;
                DetectHeadingByNumbering = false;
                CustomH2Regex = @"^[一二三四五六七八九十百]+[、．.]\s*\S";
                CustomH3Regex = @"^(\([一二三四五六七八九十]+\)|（[一二三四五六七八九十]+）)\s*\S";
                PageBreakBeforeH1 = false;
                SkipToc = false;
                PreserveAlignment = true;
                PreserveFirstLineIndent = true;
                PreserveTextColor = true;
                PreserveHighlight = true;
                PreserveParagraphShading = true;
                PreserveImages = true;
                PreserveTableMerge = true;
                ConvertWordMath = true;
                ExtractTextBoxes = true;
                ApplyShadingRules = false;
                ApplyCustomPageBreaks = true;
            }
            else if (p == "faithful")
            {
                Preset = "faithful";
                DetectHeadingByStyle = true;
                DetectHeadingByOutline = true;
                DetectHeadingByFontSize = false;
                DetectCenteredBoldAsH1 = false;
                DetectHeadingByNumbering = false;
                CustomH2Regex = "";
                CustomH3Regex = "";
                PageBreakBeforeH1 = false;
                SkipToc = false;
                PreserveAlignment = true;
                PreserveFirstLineIndent = true;
                PreserveTextColor = true;
                PreserveHighlight = true;
                PreserveParagraphShading = true;
                PreserveImages = true;
                PreserveTableMerge = true;
                ConvertWordMath = true;
                ExtractTextBoxes = true;
                ApplyShadingRules = false;
                ApplyCustomPageBreaks = true;
            }
            else
            {
                Preset = "custom";
            }
        }

        public WordOptions Clone()
        {
            WordOptions o = new WordOptions();
            o.EngineMode = this.EngineMode;
            o.FallbackToReflow = this.FallbackToReflow;
            o.Preset = this.Preset;
            o.DetectHeadingByStyle = this.DetectHeadingByStyle;
            o.DetectHeadingByOutline = this.DetectHeadingByOutline;
            o.DetectHeadingByFontSize = this.DetectHeadingByFontSize;
            o.DetectCenteredBoldAsH1 = this.DetectCenteredBoldAsH1;
            o.DetectHeadingByNumbering = this.DetectHeadingByNumbering;
            o.CustomH2Regex = this.CustomH2Regex;
            o.CustomH3Regex = this.CustomH3Regex;
            o.PageBreakBeforeH1 = this.PageBreakBeforeH1;
            o.SkipToc = this.SkipToc;
            o.PreserveAlignment = this.PreserveAlignment;
            o.PreserveFirstLineIndent = this.PreserveFirstLineIndent;
            o.PreserveTextColor = this.PreserveTextColor;
            o.PreserveHighlight = this.PreserveHighlight;
            o.PreserveParagraphShading = this.PreserveParagraphShading;
            o.PreserveImages = this.PreserveImages;
            o.PreserveTableMerge = this.PreserveTableMerge;
            o.ConvertWordMath = this.ConvertWordMath;
            o.ExtractTextBoxes = this.ExtractTextBoxes;
            o.ApplyShadingRules = this.ApplyShadingRules;
            o.ApplyCustomPageBreaks = this.ApplyCustomPageBreaks;
            return o;
        }

        private static string GetPath()
        {
            string appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            return Path.Combine(appData, "MdToPdfApp", "word_options.ini");
        }

        public static WordOptions Load()
        {
            WordOptions o = CreateDefault();
            try
            {
                string path = GetPath();
                if (!File.Exists(path)) return o;
                foreach (string line in File.ReadAllLines(path, Encoding.UTF8))
                {
                    int eq = line.IndexOf('=');
                    if (eq <= 0) continue;
                    string k = line.Substring(0, eq).Trim();
                    string v = line.Substring(eq + 1).Trim();
                    bool bv;
                    if (k == "EngineMode" && (v == "reflow" || v == "native")) o.EngineMode = v;
                    else if (k == "FallbackToReflow" && bool.TryParse(v, out bv)) o.FallbackToReflow = bv;
                    else if (k == "Preset") o.Preset = v;
                    else if (k == "DetectHeadingByStyle" && bool.TryParse(v, out bv)) o.DetectHeadingByStyle = bv;
                    else if (k == "DetectHeadingByOutline" && bool.TryParse(v, out bv)) o.DetectHeadingByOutline = bv;
                    else if (k == "DetectHeadingByFontSize" && bool.TryParse(v, out bv)) o.DetectHeadingByFontSize = bv;
                    else if (k == "DetectCenteredBoldAsH1" && bool.TryParse(v, out bv)) o.DetectCenteredBoldAsH1 = bv;
                    else if (k == "DetectHeadingByNumbering" && bool.TryParse(v, out bv)) o.DetectHeadingByNumbering = bv;
                    else if (k == "CustomH2Regex") o.CustomH2Regex = v;
                    else if (k == "CustomH3Regex") o.CustomH3Regex = v;
                    else if (k == "PageBreakBeforeH1" && bool.TryParse(v, out bv)) o.PageBreakBeforeH1 = bv;
                    else if (k == "SkipToc" && bool.TryParse(v, out bv)) o.SkipToc = bv;
                    else if (k == "PreserveAlignment" && bool.TryParse(v, out bv)) o.PreserveAlignment = bv;
                    else if (k == "PreserveFirstLineIndent" && bool.TryParse(v, out bv)) o.PreserveFirstLineIndent = bv;
                    else if (k == "PreserveTextColor" && bool.TryParse(v, out bv)) o.PreserveTextColor = bv;
                    else if (k == "PreserveHighlight" && bool.TryParse(v, out bv)) o.PreserveHighlight = bv;
                    else if (k == "PreserveParagraphShading" && bool.TryParse(v, out bv)) o.PreserveParagraphShading = bv;
                    else if (k == "PreserveImages" && bool.TryParse(v, out bv)) o.PreserveImages = bv;
                    else if (k == "PreserveTableMerge" && bool.TryParse(v, out bv)) o.PreserveTableMerge = bv;
                    else if (k == "ConvertWordMath" && bool.TryParse(v, out bv)) o.ConvertWordMath = bv;
                    else if (k == "ExtractTextBoxes" && bool.TryParse(v, out bv)) o.ExtractTextBoxes = bv;
                    else if (k == "ApplyShadingRules" && bool.TryParse(v, out bv)) o.ApplyShadingRules = bv;
                    else if (k == "ApplyCustomPageBreaks" && bool.TryParse(v, out bv)) o.ApplyCustomPageBreaks = bv;
                }
            }
            catch { }
            return o;
        }

        public void Save()
        {
            try
            {
                string path = GetPath();
                Directory.CreateDirectory(Path.GetDirectoryName(path));
                StringBuilder sb = new StringBuilder();
                sb.AppendLine("EngineMode=" + (string.IsNullOrEmpty(EngineMode) ? "reflow" : EngineMode));
                sb.AppendLine("FallbackToReflow=" + FallbackToReflow);
                sb.AppendLine("Preset=" + (string.IsNullOrEmpty(Preset) ? "custom" : Preset));
                sb.AppendLine("DetectHeadingByStyle=" + DetectHeadingByStyle);
                sb.AppendLine("DetectHeadingByOutline=" + DetectHeadingByOutline);
                sb.AppendLine("DetectHeadingByFontSize=" + DetectHeadingByFontSize);
                sb.AppendLine("DetectCenteredBoldAsH1=" + DetectCenteredBoldAsH1);
                sb.AppendLine("DetectHeadingByNumbering=" + DetectHeadingByNumbering);
                sb.AppendLine("CustomH2Regex=" + (CustomH2Regex ?? ""));
                sb.AppendLine("CustomH3Regex=" + (CustomH3Regex ?? ""));
                sb.AppendLine("PageBreakBeforeH1=" + PageBreakBeforeH1);
                sb.AppendLine("SkipToc=" + SkipToc);
                sb.AppendLine("PreserveAlignment=" + PreserveAlignment);
                sb.AppendLine("PreserveFirstLineIndent=" + PreserveFirstLineIndent);
                sb.AppendLine("PreserveTextColor=" + PreserveTextColor);
                sb.AppendLine("PreserveHighlight=" + PreserveHighlight);
                sb.AppendLine("PreserveParagraphShading=" + PreserveParagraphShading);
                sb.AppendLine("PreserveImages=" + PreserveImages);
                sb.AppendLine("PreserveTableMerge=" + PreserveTableMerge);
                sb.AppendLine("ConvertWordMath=" + ConvertWordMath);
                sb.AppendLine("ExtractTextBoxes=" + ExtractTextBoxes);
                sb.AppendLine("ApplyShadingRules=" + ApplyShadingRules);
                sb.AppendLine("ApplyCustomPageBreaks=" + ApplyCustomPageBreaks);
                File.WriteAllText(path, sb.ToString(), Encoding.UTF8);
            }
            catch { }
        }
    }

    public static class NativeWordExporter
    {
        public static string DetectAvailabilitySummary()
        {
            List<string> found = new List<string>();
            if (IsWordInstalled()) found.Add("Microsoft Word");
            if (IsWpsInstalled()) found.Add("WPS Office");
            if (FindLibreOffice() != null) found.Add("LibreOffice");
            if (found.Count == 0) return "未检测到 Word / WPS / LibreOffice（将使用统一重排引擎）";
            return "已检测到原生引擎：" + string.Join("、", found.ToArray());
        }

        public static bool IsWordInstalled()
        {
            try
            {
                return Type.GetTypeFromProgID("Word.Application") != null;
            }
            catch { return false; }
        }

        public static string FindWpsProgId()
        {
            string[] progIds = new string[] { "KWPS.Application", "Kwps.Application" };
            foreach (string pid in progIds)
            {
                try
                {
                    if (Type.GetTypeFromProgID(pid) != null) return pid;
                }
                catch { }
            }
            return null;
        }

        public static bool IsWpsInstalled()
        {
            return FindWpsProgId() != null;
        }

        public static string FindWordOrWpsProgId(out string displayName)
        {
            if (IsWordInstalled())
            {
                displayName = "Microsoft Word";
                return "Word.Application";
            }
            string wps = FindWpsProgId();
            if (wps != null)
            {
                displayName = "WPS Office";
                return wps;
            }
            displayName = "";
            return null;
        }

        public static string FindLibreOffice()
        {
            string[] candidates = new string[]
            {
                @"C:\Program Files\LibreOffice\program\soffice.exe",
                @"C:\Program Files (x86)\LibreOffice\program\soffice.exe"
            };
            foreach (string c in candidates)
            {
                if (File.Exists(c)) return c;
            }
            return null;
        }

        private static bool TryExportViaCom(string progId, string label, string fullIn, string fullOut, out string error)
        {
            error = "";
            try
            {
                Type appType = Type.GetTypeFromProgID(progId);
                if (appType == null)
                {
                    error = label + " 未注册 COM 接口。";
                    return false;
                }
                object app = Activator.CreateInstance(appType);
                try
                {
                    try { appType.InvokeMember("Visible", System.Reflection.BindingFlags.SetProperty, null, app, new object[] { false }); } catch { }
                    try { appType.InvokeMember("DisplayAlerts", System.Reflection.BindingFlags.SetProperty, null, app, new object[] { 0 }); } catch { }
                    object docs = appType.InvokeMember("Documents", System.Reflection.BindingFlags.GetProperty, null, app, null);
                    object doc = docs.GetType().InvokeMember("Open", System.Reflection.BindingFlags.InvokeMethod, null, docs,
                        new object[] { fullIn, false, true });
                    try
                    {
                        // wdExportFormatPDF = 17
                        doc.GetType().InvokeMember("ExportAsFixedFormat", System.Reflection.BindingFlags.InvokeMethod, null, doc,
                            new object[] { fullOut, 17 });
                    }
                    finally
                    {
                        try { doc.GetType().InvokeMember("Close", System.Reflection.BindingFlags.InvokeMethod, null, doc, new object[] { false }); } catch { }
                        try { Marshal.FinalReleaseComObject(doc); } catch { }
                    }
                    try { Marshal.FinalReleaseComObject(docs); } catch { }
                }
                finally
                {
                    try { appType.InvokeMember("Quit", System.Reflection.BindingFlags.InvokeMethod, null, app, null); } catch { }
                    try { Marshal.FinalReleaseComObject(app); } catch { }
                }

                if (File.Exists(fullOut) && new FileInfo(fullOut).Length > 0)
                {
                    return true;
                }
                error = label + " 导出未生成有效 PDF 文件。";
                return false;
            }
            catch (Exception ex)
            {
                error = label + " 导出失败：" + ex.Message;
                return false;
            }
        }

        public static bool TryExportToPdf(string wordPath, string pdfPath, out string engineName, out string error)
        {
            engineName = "";
            error = "";
            string fullIn = Path.GetFullPath(wordPath);
            string fullOut = Path.GetFullPath(pdfPath);

            // 1. Try Microsoft Word COM first
            if (IsWordInstalled())
            {
                if (TryExportViaCom("Word.Application", "Microsoft Word", fullIn, fullOut, out error))
                {
                    engineName = "Microsoft Word";
                    return true;
                }
            }

            // 2. Fallback: WPS Office native COM (KWPS.Application)
            string wpsProgId = FindWpsProgId();
            if (wpsProgId != null)
            {
                string wpsErr;
                if (TryExportViaCom(wpsProgId, "WPS Office", fullIn, fullOut, out wpsErr))
                {
                    engineName = "WPS Office";
                    error = "";
                    return true;
                }
                error = string.IsNullOrEmpty(error) ? wpsErr : (error + "；" + wpsErr);
            }

            // 3. Fallback: LibreOffice headless
            string soffice = FindLibreOffice();
            if (soffice != null)
            {
                string tempOutDir = Path.Combine(Path.GetTempPath(), "lo_pdf_" + Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(tempOutDir);
                try
                {
                    ProcessStartInfo psi = new ProcessStartInfo();
                    psi.FileName = soffice;
                    psi.Arguments = string.Format("--headless --convert-to pdf --outdir \"{0}\" \"{1}\"", tempOutDir, fullIn);
                    psi.UseShellExecute = false;
                    psi.CreateNoWindow = true;

                    using (Process proc = Process.Start(psi))
                    {
                        if (!proc.WaitForExit(120000))
                        {
                            try { proc.Kill(); } catch { }
                            error = "LibreOffice 导出超时。";
                            return false;
                        }
                    }

                    string expectedPdf = Path.Combine(tempOutDir, Path.GetFileNameWithoutExtension(fullIn) + ".pdf");
                    if (File.Exists(expectedPdf) && new FileInfo(expectedPdf).Length > 0)
                    {
                        if (File.Exists(fullOut)) File.Delete(fullOut);
                        File.Move(expectedPdf, fullOut);
                        engineName = "LibreOffice";
                        error = "";
                        return true;
                    }
                    error = "LibreOffice 未生成有效 PDF 文件。";
                }
                catch (Exception ex)
                {
                    error = "LibreOffice 导出失败：" + ex.Message;
                }
                finally
                {
                    try { Directory.Delete(tempOutDir, true); } catch { }
                }
            }

            if (string.IsNullOrEmpty(error))
                error = "未检测到 Microsoft Word、WPS Office 或 LibreOffice。";
            return false;
        }
    }

    public class WordPreviewItem
    {
        public int Index;
        public string Tag = "";
        public string Reason = "";
        public string Snippet = "";
    }

    public class WordPreviewReport
    {
        public string FilePath = "";
        public double BaseFontPt = 10.5;
        public int TotalParagraphs;
        public int H1Count;
        public int H2Count;
        public int H3Count;
        public int H4Count;
        public int TocCount;
        public int PageBreakCount;
        public int TableCount;
        public int ImageCount;
        public int MathCount;
        public int TextBoxCount;
        public bool HasBuiltInHeadings;
        public int CenteredBoldShortCount;
        public string Suggestion = "";
        public List<WordPreviewItem> Items = new List<WordPreviewItem>();
    }

    public class WordPreviewDialog : Form
    {
        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        [DllImport("uxtheme.dll", ExactSpelling = true, CharSet = CharSet.Unicode)]
        private static extern int SetWindowTheme(IntPtr hwnd, string pszSubAppName, string pszSubIdList);

        private readonly WordOptions opts;
        private readonly ShadingConfig shading;
        private readonly ThemePalette theme;
        private TextBox txtFile;
        private Label lblSummary;
        private Label lblSuggest;
        private ListView lvItems;

        public WordPreviewDialog(string initialFile, WordOptions currentOpts, ShadingConfig currentShading, ThemePalette t)
        {
            opts = currentOpts ?? WordOptions.CreateDefault();
            shading = currentShading ?? ShadingConfig.CreateDefault();
            theme = t ?? ThemePalette.CreateDark();
            BuildUi(initialFile);
            if (!string.IsNullOrEmpty(initialFile) && File.Exists(initialFile))
            {
                RunPreview(initialFile);
            }
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            try
            {
                int useDark = theme.UseDarkChrome ? 1 : 0;
                if (DwmSetWindowAttribute(this.Handle, 20, ref useDark, sizeof(int)) != 0)
                    DwmSetWindowAttribute(this.Handle, 19, ref useDark, sizeof(int));
            }
            catch { }
        }

        private void BuildUi(string initialFile)
        {
            this.Text = "Word 结构识别预览（秒级预检，无需生成 PDF）";
            this.Size = new Size(860, 580);
            this.MinimumSize = new Size(720, 460);
            this.StartPosition = FormStartPosition.CenterParent;
            this.Font = new Font("Microsoft YaHei UI", 9f, FontStyle.Regular);
            this.BackColor = theme.BgMain;
            this.ForeColor = theme.TextMain;

            Panel topBar = new Panel();
            topBar.Dock = DockStyle.Top;
            topBar.Height = 48;
            topBar.BackColor = theme.BgPanel;
            topBar.Padding = new Padding(12, 9, 12, 9);

            Button btnBrowse = MakeBtn("选择 .docx...", 108, false);
            btnBrowse.Dock = DockStyle.Right;
            btnBrowse.Click += delegate
            {
                using (OpenFileDialog dlg = new OpenFileDialog())
                {
                    dlg.Title = "选择要预览结构的 Word (.docx) 文件";
                    dlg.Filter = "Word 文档 (*.docx)|*.docx";
                    if (dlg.ShowDialog(this) == DialogResult.OK)
                    {
                        txtFile.Text = dlg.FileName;
                        RunPreview(dlg.FileName);
                    }
                }
            };

            txtFile = new TextBox();
            txtFile.Dock = DockStyle.Fill;
            txtFile.ReadOnly = true;
            txtFile.BackColor = theme.BgInput;
            txtFile.ForeColor = theme.TextMain;
            txtFile.BorderStyle = BorderStyle.FixedSingle;
            txtFile.Text = initialFile ?? "";

            Panel spacer = new Panel { Dock = DockStyle.Right, Width = 8, BackColor = Color.Transparent };
            topBar.Controls.Add(txtFile);
            topBar.Controls.Add(spacer);
            topBar.Controls.Add(btnBrowse);

            Panel infoPanel = new Panel();
            infoPanel.Dock = DockStyle.Top;
            infoPanel.Height = 56;
            infoPanel.BackColor = theme.BgAltPanel;
            infoPanel.Padding = new Padding(14, 8, 14, 6);

            lblSummary = new Label();
            lblSummary.Dock = DockStyle.Top;
            lblSummary.Height = 20;
            lblSummary.ForeColor = theme.TextMain;
            lblSummary.Text = "请选择一个 .docx 文件查看结构识别结果（仅显示标题、目录、分页符、表格、公式及前 80 条普通段落）。";

            lblSuggest = new Label();
            lblSuggest.Dock = DockStyle.Top;
            lblSuggest.Height = 20;
            lblSuggest.ForeColor = theme.UseDarkChrome ? Color.FromArgb(147, 197, 253) : Color.FromArgb(30, 64, 175);
            lblSuggest.Text = "";

            infoPanel.Controls.Add(lblSuggest);
            infoPanel.Controls.Add(lblSummary);

            Panel bottom = new Panel();
            bottom.Dock = DockStyle.Bottom;
            bottom.Height = 46;
            bottom.BackColor = theme.BgPanel;
            bottom.Padding = new Padding(12, 8, 12, 8);

            Button btnClose = MakeBtn("关闭", 84, true);
            btnClose.Dock = DockStyle.Right;
            btnClose.Click += delegate { this.Close(); };
            bottom.Controls.Add(btnClose);

            lvItems = new ListView();
            lvItems.Dock = DockStyle.Fill;
            lvItems.View = View.Details;
            lvItems.FullRowSelect = true;
            lvItems.GridLines = false;
            lvItems.BackColor = theme.BgInput;
            lvItems.ForeColor = theme.TextMain;
            lvItems.BorderStyle = BorderStyle.FixedSingle;
            lvItems.Columns.Add("#", 48);
            lvItems.Columns.Add("识别类型", 110);
            lvItems.Columns.Add("判断依据", 170);
            lvItems.Columns.Add("内容摘要", 480);
            lvItems.HandleCreated += delegate
            {
                try { SetWindowTheme(lvItems.Handle, theme.UseDarkChrome ? "DarkMode_Explorer" : "", null); } catch { }
            };

            this.Controls.Add(lvItems);
            this.Controls.Add(infoPanel);
            this.Controls.Add(topBar);
            this.Controls.Add(bottom);
        }

        private void RunPreview(string docxPath)
        {
            try
            {
                Stopwatch sw = Stopwatch.StartNew();
                WordPreviewReport rep = DocxConverter.AnalyzeStructure(docxPath, opts, shading);
                sw.Stop();

                lblSummary.Text = string.Format(
                    "耗时 {0}ms ｜ 基准字号 {1:0.#}pt ｜ H1:{2} H2:{3} H3:{4} H4:{5} ｜ 表格:{6} 图片:{7} 公式:{8} 文本框:{9} 分页:{10} 目录:{11}",
                    sw.ElapsedMilliseconds, rep.BaseFontPt, rep.H1Count, rep.H2Count, rep.H3Count, rep.H4Count,
                    rep.TableCount, rep.ImageCount, rep.MathCount, rep.TextBoxCount, rep.PageBreakCount, rep.TocCount);
                lblSuggest.Text = string.IsNullOrEmpty(rep.Suggestion) ? "文档特征正常，可直接开始转换。" : ("智能建议：" + rep.Suggestion);

                lvItems.BeginUpdate();
                lvItems.Items.Clear();
                foreach (WordPreviewItem it in rep.Items)
                {
                    ListViewItem lvi = new ListViewItem(it.Index.ToString());
                    lvi.SubItems.Add(it.Tag);
                    lvi.SubItems.Add(it.Reason);
                    lvi.SubItems.Add(it.Snippet);

                    if (it.Tag == "H1") lvi.ForeColor = theme.UseDarkChrome ? Color.FromArgb(147, 197, 253) : Color.FromArgb(30, 58, 138);
                    else if (it.Tag == "H2") lvi.ForeColor = theme.UseDarkChrome ? Color.FromArgb(110, 231, 183) : Color.FromArgb(4, 120, 87);
                    else if (it.Tag == "H3" || it.Tag == "H4") lvi.ForeColor = theme.UseDarkChrome ? Color.FromArgb(253, 224, 71) : Color.FromArgb(161, 98, 7);
                    else if (it.Tag.Contains("分页")) lvi.ForeColor = theme.UseDarkChrome ? Color.FromArgb(248, 113, 113) : Color.FromArgb(185, 28, 28);
                    else if (it.Tag.Contains("目录")) lvi.ForeColor = theme.TextMuted;

                    lvItems.Items.Add(lvi);
                }
                lvItems.EndUpdate();
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "解析失败：" + ex.Message, "预览错误", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private Button MakeBtn(string text, int w, bool primary)
        {
            DarkButton b = new DarkButton();
            b.Text = text;
            b.Size = new Size(w, 28);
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

    public class WordOptionsDialog : Form
    {
        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        private readonly WordOptions opts;
        private readonly ShadingConfig shading;
        private readonly string sampleDocxPath;
        private readonly ThemePalette theme;
        public WordOptions ResultOptions { get { return opts; } }

        private DarkComboBox cmbEngine, cmbPreset;
        private DarkCheckBox chkFallback;
        private Label lblEngineStatus;
        private DarkCheckBox chkStyleH, chkOutlineH, chkFontH, chkCenterBoldH1, chkNumH;
        private TextBox txtH2Rx, txtH3Rx;
        private DarkCheckBox chkAlign, chkIndent, chkTextCol, chkHighlight, chkParaShd;
        private DarkCheckBox chkImages, chkMerge, chkMath, chkTextBoxes, chkApplyShading, chkApplyPb, chkPbBeforeH1, chkSkipToc;
        private bool suppressPresetEvent = false;

        public WordOptionsDialog(WordOptions source, ShadingConfig currentShading, string sampleDocx, ThemePalette t)
        {
            opts = (source ?? WordOptions.CreateDefault()).Clone();
            shading = currentShading ?? ShadingConfig.CreateDefault();
            sampleDocxPath = sampleDocx ?? "";
            theme = t ?? ThemePalette.CreateDark();
            BuildUi();
            SyncControlsFromOpts();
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
            this.Text = "Word (.docx / .doc) 双轨引擎、预设与识别规则";
            this.Size = new Size(760, 700);
            this.MinimumSize = new Size(700, 620);
            this.StartPosition = FormStartPosition.CenterParent;
            this.Font = new Font("Microsoft YaHei UI", 9f, FontStyle.Regular);
            this.BackColor = theme.BgMain;
            this.ForeColor = theme.TextMain;

            Panel bottom = new Panel();
            bottom.Dock = DockStyle.Bottom;
            bottom.Height = 52;
            bottom.BackColor = theme.BgPanel;
            bottom.Padding = new Padding(14, 10, 14, 10);

            FlowLayoutPanel leftBtns = new FlowLayoutPanel();
            leftBtns.Dock = DockStyle.Left;
            leftBtns.AutoSize = true;
            leftBtns.FlowDirection = FlowDirection.LeftToRight;
            leftBtns.WrapContents = false;

            Button btnPreview = MakeBtn("预览识别结果...", 122, false);
            btnPreview.Margin = new Padding(0, 0, 8, 0);
            btnPreview.Click += delegate
            {
                WordOptions snapshot = ReadCurrentOpts();
                string file = sampleDocxPath;
                if (string.IsNullOrEmpty(file) || !File.Exists(file))
                {
                    using (OpenFileDialog dlg = new OpenFileDialog())
                    {
                        dlg.Title = "选择一个 .docx 文件进行秒级结构预览";
                        dlg.Filter = "Word 文档 (*.docx)|*.docx";
                        if (dlg.ShowDialog(this) != DialogResult.OK) return;
                        file = dlg.FileName;
                    }
                }
                using (WordPreviewDialog pd = new WordPreviewDialog(file, snapshot, shading, theme))
                {
                    pd.ShowDialog(this);
                }
            };

            Button btnReset = MakeBtn("恢复默认", 86, false);
            btnReset.Click += delegate
            {
                opts.ApplyPreset("exam");
                opts.EngineMode = "reflow";
                opts.FallbackToReflow = true;
                SyncControlsFromOpts();
            };

            leftBtns.Controls.Add(btnPreview);
            leftBtns.Controls.Add(btnReset);

            FlowLayoutPanel right = new FlowLayoutPanel();
            right.Dock = DockStyle.Right;
            right.AutoSize = true;
            right.FlowDirection = FlowDirection.LeftToRight;
            right.WrapContents = false;

            Button btnOk = MakeBtn("保存", 86, true);
            btnOk.Margin = new Padding(0, 0, 8, 0);
            btnOk.Click += delegate
            {
                WordOptions cur = ReadCurrentOpts();
                CopyInto(cur, opts);
                this.DialogResult = DialogResult.OK;
                this.Close();
            };

            Button btnCancel = MakeBtn("取消", 76, false);
            btnCancel.Click += delegate { this.DialogResult = DialogResult.Cancel; this.Close(); };
            DarkButton btnWordHelp = RuleHelpDrawer.Attach(this, theme, "word", 350);
            btnWordHelp.Height = 30;
            btnWordHelp.Margin = new Padding(0, 0, 8, 0);

            right.Controls.Add(btnWordHelp);
            right.Controls.Add(btnOk);
            right.Controls.Add(btnCancel);

            bottom.Controls.Add(leftBtns);
            bottom.Controls.Add(right);

            Panel body = new Panel();
            body.Dock = DockStyle.Fill;
            body.Padding = new Padding(14, 10, 14, 10);
            body.BackColor = theme.BgMain;
            body.AutoScroll = true;

            // Group 0: Dual-track engine & preset
            DarkGroupBox g0 = MakeGroup("转换引擎与场景预设（先选引擎与场景，无需每次手动调正则）", 104);
            Label lEng = MakeLbl("转换模式：", 14, 29);
            cmbEngine = MakeCombo(new string[] { "统一重排模式（与 MD 风格一致）", "原样保真模式（Word / WPS / LibreOffice）" }, 88, 25, 250);
            chkFallback = MakeCheck("原生引擎不可用时自动回退重排模式", opts.FallbackToReflow, 356, 28);

            Label lPreset = MakeLbl("场景预设：", 14, 65);
            cmbPreset = MakeCombo(new string[] { "考研真题 / 试卷", "讲义 / 笔记", "报告 / 论文", "通用保真（最小干预）", "自定义" }, 88, 61, 200);
            cmbPreset.SelectedIndexChanged += delegate
            {
                if (suppressPresetEvent) return;
                string pid = IndexToPreset(cmbPreset.SelectedIndex);
                if (pid != "custom")
                {
                    WordOptions tmp = ReadCurrentOpts();
                    tmp.ApplyPreset(pid);
                    CopyInto(tmp, opts);
                    SyncControlsFromOpts();
                }
            };

            lblEngineStatus = MakeLbl(NativeWordExporter.DetectAvailabilitySummary(), 304, 66);
            lblEngineStatus.ForeColor = theme.TextMuted;

            g0.Controls.AddRange(new Control[] { lEng, cmbEngine, chkFallback, lPreset, cmbPreset, lblEngineStatus });

            // Group 1: Heading detection
            DarkGroupBox g1 = MakeGroup("标题识别逻辑（仅重排模式生效，按优先级依次判定）", 224);
            chkStyleH = MakeCheck("1. 识别 Word 内置标题样式（Heading 1~4 / 标题 1~4 / Title）", opts.DetectHeadingByStyle, 14, 24);
            chkOutlineH = MakeCheck("2. 识别 Word 大纲级别（outlineLvl，解析 styles.xml 继承链）", opts.DetectHeadingByOutline, 14, 52);
            chkCenterBoldH1 = MakeCheck("3. 居中且加粗的短段落识别为一级标题 (H1)（如：2024年某某大学真题）", opts.DetectCenteredBoldAsH1, 14, 80);
            chkNumH = MakeCheck("4. 按中文编号正则识别二级/三级标题（如：一、 / （一））", opts.DetectHeadingByNumbering, 14, 108);
            chkFontH = MakeCheck("5. 按有效字号与加粗自动推断标题（明显大于正文基准字号的短行）", opts.DetectHeadingByFontSize, 14, 136);

            Label lH2 = MakeLbl("二级标题(H2)正则：", 14, 168);
            txtH2Rx = MakeBox(opts.CustomH2Regex, 148, 164, 536);
            Label lH3 = MakeLbl("三级标题(H3)正则：", 14, 196);
            txtH3Rx = MakeBox(opts.CustomH3Regex, 148, 192, 536);
            g1.Controls.AddRange(new Control[] { chkStyleH, chkOutlineH, chkCenterBoldH1, chkNumH, chkFontH, lH2, txtH2Rx, lH3, txtH3Rx });

            // Group 2: Paragraph & character style preservation
            DarkGroupBox g2 = MakeGroup("段落与文字格式保留", 118);
            chkAlign = MakeCheck("保留对齐方式（居中/右对齐）", opts.PreserveAlignment, 14, 26);
            chkIndent = MakeCheck("保留首行缩进（如中文两字缩进）", opts.PreserveFirstLineIndent, 286, 26);
            chkHighlight = MakeCheck("保留荧光笔高亮/文字底纹", opts.PreserveHighlight, 14, 56);
            chkTextCol = MakeCheck("保留原文字颜色（关闭则统一配色）", opts.PreserveTextColor, 286, 56);
            chkParaShd = MakeCheck("保留 Word 原段落背景底纹", opts.PreserveParagraphShading, 14, 86);
            g2.Controls.AddRange(new Control[] { chkAlign, chkIndent, chkHighlight, chkTextCol, chkParaShd });

            // Group 3: Tables, images, math, textboxes & pagination
            DarkGroupBox g3 = MakeGroup("表格、图片、公式、文本框与分页联动", 148);
            chkMerge = MakeCheck("保留表格合并单元格（colspan/rowspan）", opts.PreserveTableMerge, 14, 26);
            chkImages = MakeCheck("提取并嵌入文档内图片（Base64 内联）", opts.PreserveImages, 344, 26);
            chkMath = MakeCheck("转换 Word 原生公式（OMML → KaTeX）", opts.ConvertWordMath, 14, 56);
            chkTextBoxes = MakeCheck("提取文本框内容（w:txbxContent）", opts.ExtractTextBoxes, 344, 56);
            chkApplyShading = MakeCheck("应用软件自定义底纹/关键字规则", opts.ApplyShadingRules, 14, 86);
            chkApplyPb = MakeCheck("支持 Word 手动分页符与自定义分页符号", opts.ApplyCustomPageBreaks, 344, 86);
            chkPbBeforeH1 = MakeCheck("每个一级标题 (H1) 前自动分页", opts.PageBreakBeforeH1, 14, 116);
            chkSkipToc = MakeCheck("忽略 Word 目录行（TOC 样式 / 带省略号页码）", opts.SkipToc, 344, 116);
            g3.Controls.AddRange(new Control[] { chkMerge, chkImages, chkMath, chkTextBoxes, chkApplyShading, chkApplyPb, chkPbBeforeH1, chkSkipToc });

            Panel sp0 = new Panel { Dock = DockStyle.Top, Height = 8, BackColor = Color.Transparent };
            Panel sp1 = new Panel { Dock = DockStyle.Top, Height = 8, BackColor = Color.Transparent };
            Panel sp2 = new Panel { Dock = DockStyle.Top, Height = 8, BackColor = Color.Transparent };
            body.Controls.Add(g3);
            body.Controls.Add(sp2);
            body.Controls.Add(g2);
            body.Controls.Add(sp1);
            body.Controls.Add(g1);
            body.Controls.Add(sp0);
            body.Controls.Add(g0);

            this.Controls.Add(body);
            this.Controls.Add(bottom);
        }

        private void SyncControlsFromOpts()
        {
            suppressPresetEvent = true;
            try
            {
                cmbEngine.SelectedIndex = (opts.EngineMode == "native") ? 1 : 0;
                chkFallback.Checked = opts.FallbackToReflow;
                cmbPreset.SelectedIndex = PresetToIndex(opts.Preset);

                chkStyleH.Checked = opts.DetectHeadingByStyle;
                chkOutlineH.Checked = opts.DetectHeadingByOutline;
                chkFontH.Checked = opts.DetectHeadingByFontSize;
                chkCenterBoldH1.Checked = opts.DetectCenteredBoldAsH1;
                chkNumH.Checked = opts.DetectHeadingByNumbering;
                txtH2Rx.Text = opts.CustomH2Regex ?? "";
                txtH3Rx.Text = opts.CustomH3Regex ?? "";

                chkAlign.Checked = opts.PreserveAlignment;
                chkIndent.Checked = opts.PreserveFirstLineIndent;
                chkTextCol.Checked = opts.PreserveTextColor;
                chkHighlight.Checked = opts.PreserveHighlight;
                chkParaShd.Checked = opts.PreserveParagraphShading;

                chkMerge.Checked = opts.PreserveTableMerge;
                chkImages.Checked = opts.PreserveImages;
                chkMath.Checked = opts.ConvertWordMath;
                chkTextBoxes.Checked = opts.ExtractTextBoxes;
                chkApplyShading.Checked = opts.ApplyShadingRules;
                chkApplyPb.Checked = opts.ApplyCustomPageBreaks;
                chkPbBeforeH1.Checked = opts.PageBreakBeforeH1;
                chkSkipToc.Checked = opts.SkipToc;
            }
            finally
            {
                suppressPresetEvent = false;
            }
        }

        private WordOptions ReadCurrentOpts()
        {
            WordOptions o = new WordOptions();
            o.EngineMode = (cmbEngine.SelectedIndex == 1) ? "native" : "reflow";
            o.FallbackToReflow = chkFallback.Checked;
            o.Preset = IndexToPreset(cmbPreset.SelectedIndex);
            o.DetectHeadingByStyle = chkStyleH.Checked;
            o.DetectHeadingByOutline = chkOutlineH.Checked;
            o.DetectHeadingByFontSize = chkFontH.Checked;
            o.DetectCenteredBoldAsH1 = chkCenterBoldH1.Checked;
            o.DetectHeadingByNumbering = chkNumH.Checked;
            o.CustomH2Regex = txtH2Rx.Text.Trim();
            o.CustomH3Regex = txtH3Rx.Text.Trim();
            o.PreserveAlignment = chkAlign.Checked;
            o.PreserveFirstLineIndent = chkIndent.Checked;
            o.PreserveTextColor = chkTextCol.Checked;
            o.PreserveHighlight = chkHighlight.Checked;
            o.PreserveParagraphShading = chkParaShd.Checked;
            o.PreserveTableMerge = chkMerge.Checked;
            o.PreserveImages = chkImages.Checked;
            o.ConvertWordMath = chkMath.Checked;
            o.ExtractTextBoxes = chkTextBoxes.Checked;
            o.ApplyShadingRules = chkApplyShading.Checked;
            o.ApplyCustomPageBreaks = chkApplyPb.Checked;
            o.PageBreakBeforeH1 = chkPbBeforeH1.Checked;
            o.SkipToc = chkSkipToc.Checked;
            return o;
        }

        private static void CopyInto(WordOptions src, WordOptions dst)
        {
            dst.EngineMode = src.EngineMode;
            dst.FallbackToReflow = src.FallbackToReflow;
            dst.Preset = src.Preset;
            dst.DetectHeadingByStyle = src.DetectHeadingByStyle;
            dst.DetectHeadingByOutline = src.DetectHeadingByOutline;
            dst.DetectHeadingByFontSize = src.DetectHeadingByFontSize;
            dst.DetectCenteredBoldAsH1 = src.DetectCenteredBoldAsH1;
            dst.DetectHeadingByNumbering = src.DetectHeadingByNumbering;
            dst.CustomH2Regex = src.CustomH2Regex;
            dst.CustomH3Regex = src.CustomH3Regex;
            dst.PreserveAlignment = src.PreserveAlignment;
            dst.PreserveFirstLineIndent = src.PreserveFirstLineIndent;
            dst.PreserveTextColor = src.PreserveTextColor;
            dst.PreserveHighlight = src.PreserveHighlight;
            dst.PreserveParagraphShading = src.PreserveParagraphShading;
            dst.PreserveTableMerge = src.PreserveTableMerge;
            dst.PreserveImages = src.PreserveImages;
            dst.ConvertWordMath = src.ConvertWordMath;
            dst.ExtractTextBoxes = src.ExtractTextBoxes;
            dst.ApplyShadingRules = src.ApplyShadingRules;
            dst.ApplyCustomPageBreaks = src.ApplyCustomPageBreaks;
            dst.PageBreakBeforeH1 = src.PageBreakBeforeH1;
            dst.SkipToc = src.SkipToc;
        }

        private static int PresetToIndex(string pid)
        {
            switch ((pid ?? "").ToLowerInvariant())
            {
                case "exam": return 0;
                case "notes": return 1;
                case "report": return 2;
                case "faithful": return 3;
                default: return 4;
            }
        }

        private static string IndexToPreset(int idx)
        {
            switch (idx)
            {
                case 0: return "exam";
                case 1: return "notes";
                case 2: return "report";
                case 3: return "faithful";
                default: return "custom";
            }
        }

        private DarkGroupBox MakeGroup(string title, int height)
        {
            DarkGroupBox g = new DarkGroupBox();
            g.Text = title;
            g.Dock = DockStyle.Top;
            g.Height = height;
            g.BackColor = theme.BgPanel;
            g.ForeColor = theme.TextSub;
            g.BorderColor = theme.Border;
            return g;
        }

        private DarkComboBox MakeCombo(string[] items, int x, int y, int w)
        {
            DarkComboBox cb = new DarkComboBox();
            cb.Items.AddRange(items);
            cb.Location = new Point(x, y);
            cb.Width = w;
            cb.ApplyColors(theme.BgInput, theme.SpinnerBg, theme.Border, theme.TextMain, theme.BtnPrimary);
            return cb;
        }

        private DarkCheckBox MakeCheck(string text, bool isChecked, int x, int y)
        {
            DarkCheckBox cb = new DarkCheckBox();
            cb.Text = text;
            cb.Checked = isChecked;
            cb.AutoSize = true;
            cb.Location = new Point(x, y);
            cb.ForeColor = theme.TextMain;
            cb.BoxBg = theme.CheckBg;
            cb.BoxHoverBg = theme.CheckHoverBg;
            cb.BoxBorder = theme.CheckBorder;
            cb.BoxHoverBorder = theme.CheckHoverBorder;
            cb.CheckedBg = theme.BtnPrimary;
            return cb;
        }

        private Label MakeLbl(string text, int x, int y)
        {
            Label l = new Label();
            l.Text = text;
            l.AutoSize = true;
            l.Location = new Point(x, y);
            l.ForeColor = theme.TextSub;
            return l;
        }

        private TextBox MakeBox(string text, int x, int y, int w)
        {
            TextBox tb = new TextBox();
            tb.Text = text ?? "";
            tb.Location = new Point(x, y);
            tb.Width = w;
            tb.BackColor = theme.BgInput;
            tb.ForeColor = theme.TextMain;
            tb.BorderStyle = BorderStyle.FixedSingle;
            return tb;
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

    static class DocxConverter
    {
        private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private static readonly XNamespace M = "http://schemas.openxmlformats.org/officeDocument/2006/math";
        private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
        private static readonly XNamespace WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        private static readonly XNamespace V = "urn:schemas-microsoft-com:vml";
        private static readonly XNamespace RelNs = "http://schemas.openxmlformats.org/package/2006/relationships";

        private class StyleDef
        {
            public string StyleId = "";
            public string Name = "";
            public string BasedOn = "";
            public int? OutlineLvl;
            public string Align = "";
            public double? FontPt;
            public bool? Bold;
            public bool? Italic;
        }

        private class StyleResolver
        {
            private readonly Dictionary<string, StyleDef> styles = new Dictionary<string, StyleDef>(StringComparer.Ordinal);
            public double DefaultFontPt = 10.5;
            public string DefaultAlign = "";

            public static StyleResolver Load(ZipArchive zip)
            {
                StyleResolver sr = new StyleResolver();
                ZipArchiveEntry entry = zip.GetEntry("word/styles.xml");
                if (entry == null) return sr;
                try
                {
                    using (Stream s = entry.Open())
                    {
                        XDocument x = XDocument.Load(s);
                        XElement docDefs = x.Root != null ? x.Root.Element(W + "docDefaults") : null;
                        if (docDefs != null)
                        {
                            XElement rPrDef = docDefs.Element(W + "rPrDefault");
                            if (rPrDef != null)
                            {
                                XElement rPr = rPrDef.Element(W + "rPr");
                                if (rPr != null)
                                {
                                    XElement sz = rPr.Element(W + "sz");
                                    int hp;
                                    if (sz != null && sz.Attribute(W + "val") != null && int.TryParse(sz.Attribute(W + "val").Value, out hp) && hp >= 10)
                                        sr.DefaultFontPt = hp / 2.0;
                                }
                            }
                            XElement pPrDef = docDefs.Element(W + "pPrDefault");
                            if (pPrDef != null)
                            {
                                XElement pPr = pPrDef.Element(W + "pPr");
                                XElement jc = pPr != null ? pPr.Element(W + "jc") : null;
                                if (jc != null && jc.Attribute(W + "val") != null)
                                    sr.DefaultAlign = jc.Attribute(W + "val").Value.ToLowerInvariant();
                            }
                        }

                        foreach (XElement st in x.Descendants(W + "style"))
                        {
                            XAttribute idAttr = st.Attribute(W + "styleId");
                            if (idAttr == null) continue;
                            StyleDef def = new StyleDef();
                            def.StyleId = idAttr.Value;

                            XElement nameEl = st.Element(W + "name");
                            if (nameEl != null && nameEl.Attribute(W + "val") != null)
                                def.Name = nameEl.Attribute(W + "val").Value;

                            XElement basedEl = st.Element(W + "basedOn");
                            if (basedEl != null && basedEl.Attribute(W + "val") != null)
                                def.BasedOn = basedEl.Attribute(W + "val").Value;

                            XElement pPr = st.Element(W + "pPr");
                            if (pPr != null)
                            {
                                XElement ol = pPr.Element(W + "outlineLvl");
                                int lv;
                                if (ol != null && ol.Attribute(W + "val") != null && int.TryParse(ol.Attribute(W + "val").Value, out lv))
                                    def.OutlineLvl = lv;

                                XElement jc = pPr.Element(W + "jc");
                                if (jc != null && jc.Attribute(W + "val") != null)
                                    def.Align = jc.Attribute(W + "val").Value.ToLowerInvariant();
                            }

                            XElement rPr = st.Element(W + "rPr");
                            if (rPr != null)
                            {
                                XElement sz = rPr.Element(W + "sz");
                                int hp;
                                if (sz != null && sz.Attribute(W + "val") != null && int.TryParse(sz.Attribute(W + "val").Value, out hp) && hp >= 10)
                                    def.FontPt = hp / 2.0;

                                XElement b = rPr.Element(W + "b");
                                if (b != null) def.Bold = IsToggleOn(b);

                                XElement i = rPr.Element(W + "i");
                                if (i != null) def.Italic = IsToggleOn(i);
                            }

                            sr.styles[def.StyleId] = def;
                        }
                    }
                }
                catch { }
                return sr;
            }

            public string GetStyleName(string styleId)
            {
                StyleDef d;
                if (!string.IsNullOrEmpty(styleId) && styles.TryGetValue(styleId, out d) && !string.IsNullOrEmpty(d.Name))
                    return d.Name;
                return styleId ?? "";
            }

            public int? GetEffectiveOutlineLvl(string styleId)
            {
                HashSet<string> seen = new HashSet<string>(StringComparer.Ordinal);
                string cur = styleId;
                while (!string.IsNullOrEmpty(cur) && seen.Add(cur))
                {
                    StyleDef d;
                    if (!styles.TryGetValue(cur, out d)) break;
                    if (d.OutlineLvl.HasValue) return d.OutlineLvl.Value;
                    cur = d.BasedOn;
                }
                return null;
            }

            public string GetEffectiveAlign(string styleId)
            {
                HashSet<string> seen = new HashSet<string>(StringComparer.Ordinal);
                string cur = styleId;
                while (!string.IsNullOrEmpty(cur) && seen.Add(cur))
                {
                    StyleDef d;
                    if (!styles.TryGetValue(cur, out d)) break;
                    if (!string.IsNullOrEmpty(d.Align)) return d.Align;
                    cur = d.BasedOn;
                }
                return DefaultAlign;
            }

            public double GetEffectiveFontPt(string styleId)
            {
                HashSet<string> seen = new HashSet<string>(StringComparer.Ordinal);
                string cur = styleId;
                while (!string.IsNullOrEmpty(cur) && seen.Add(cur))
                {
                    StyleDef d;
                    if (!styles.TryGetValue(cur, out d)) break;
                    if (d.FontPt.HasValue) return d.FontPt.Value;
                    cur = d.BasedOn;
                }
                return DefaultFontPt;
            }

            public bool GetEffectiveBold(string styleId)
            {
                HashSet<string> seen = new HashSet<string>(StringComparer.Ordinal);
                string cur = styleId;
                while (!string.IsNullOrEmpty(cur) && seen.Add(cur))
                {
                    StyleDef d;
                    if (!styles.TryGetValue(cur, out d)) break;
                    if (d.Bold.HasValue) return d.Bold.Value;
                    cur = d.BasedOn;
                }
                return false;
            }
        }

        public static WordPreviewReport AnalyzeStructure(string docxPath, WordOptions wo, ShadingConfig sh)
        {
            WordPreviewReport rep = new WordPreviewReport();
            rep.FilePath = docxPath;
            wo = wo ?? WordOptions.CreateDefault();
            Regex h2Rx = TryCompileRegex(wo.CustomH2Regex);
            Regex h3Rx = TryCompileRegex(wo.CustomH3Regex);

            using (FileStream fs = new FileStream(docxPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Read))
            {
                ZipArchiveEntry docEntry = zip.GetEntry("word/document.xml");
                if (docEntry == null) throw new Exception("无效的 .docx 文件（缺少 word/document.xml）。");

                StyleResolver styleRes = StyleResolver.Load(zip);
                Dictionary<string, bool> orderedNumIds = LoadOrderedNumIds(zip);

                XDocument xdoc;
                using (Stream s = docEntry.Open()) xdoc = XDocument.Load(s);
                XElement body = xdoc.Root != null ? xdoc.Root.Element(W + "body") : null;
                if (body == null) return rep;

                double baseFontPt = EstimateBaseFontPt(body, styleRes);
                rep.BaseFontPt = baseFontPt;

                List<XElement> bodyElements = new List<XElement>();
                CollectBodyElements(body, bodyElements, wo.ExtractTextBoxes);

                int idx = 0;
                int normalShown = 0;
                foreach (XElement child in bodyElements)
                {
                    if (child.Name == W + "p")
                    {
                        rep.TotalParagraphs++;
                        string plain = GetParagraphPlainText(child).Trim();
                        bool isManualPb = HasManualPageBreakInPara(child) || HasSectionPageBreak(child);
                        int imgs = child.Descendants(A + "blip").Count();
                        int maths = child.Descendants(M + "oMath").Count();
                        int tbx = child.Descendants(W + "txbxContent").Count();
                        rep.ImageCount += imgs;
                        rep.MathCount += maths;
                        rep.TextBoxCount += tbx;

                        if (string.IsNullOrEmpty(plain) && imgs == 0 && maths == 0)
                        {
                            if (isManualPb)
                            {
                                rep.PageBreakCount++;
                                idx++;
                                rep.Items.Add(new WordPreviewItem { Index = idx, Tag = "分页符", Reason = "Word 手动/分节分页", Snippet = "(空段分页)" });
                            }
                            continue;
                        }

                        if (IsTocParagraph(child, plain, styleRes))
                        {
                            rep.TocCount++;
                            idx++;
                            rep.Items.Add(new WordPreviewItem
                            {
                                Index = idx,
                                Tag = wo.SkipToc ? "目录(已忽略)" : "目录",
                                Reason = "TOC 样式或省略号页码",
                                Snippet = Truncate(plain, 90)
                            });
                            continue;
                        }

                        int listLevel;
                        bool listOrdered;
                        bool isList = DetectList(child, orderedNumIds, out listLevel, out listOrdered);

                        string reason = "";
                        bool isQuote = false;
                        int hLevel = 0;
                        if (!isList)
                        {
                            hLevel = DetectHeading(child, plain, styleRes, baseFontPt, wo, h2Rx, h3Rx, out isQuote, out reason);
                        }

                        if (reason.StartsWith("内置样式")) rep.HasBuiltInHeadings = true;
                        if (reason.StartsWith("居中+加粗")) rep.CenteredBoldShortCount++;

                        if (hLevel > 0)
                        {
                            if (hLevel == 1) rep.H1Count++;
                            else if (hLevel == 2) rep.H2Count++;
                            else if (hLevel == 3) rep.H3Count++;
                            else rep.H4Count++;

                            idx++;
                            rep.Items.Add(new WordPreviewItem
                            {
                                Index = idx,
                                Tag = "H" + hLevel,
                                Reason = reason,
                                Snippet = Truncate(plain, 90)
                            });
                        }
                        else if (isQuote)
                        {
                            idx++;
                            rep.Items.Add(new WordPreviewItem { Index = idx, Tag = "引用", Reason = "Quote/引用样式", Snippet = Truncate(plain, 90) });
                        }
                        else if (normalShown < 40)
                        {
                            normalShown++;
                            idx++;
                            string tag = isList ? (listOrdered ? "有序列表" : "无序列表") : (maths > 0 ? "正文+公式" : (imgs > 0 ? "正文+图片" : "正文"));
                            rep.Items.Add(new WordPreviewItem { Index = idx, Tag = tag, Reason = isList ? ("层级 " + (listLevel + 1)) : "-", Snippet = Truncate(plain, 90) });
                        }

                        if (isManualPb) rep.PageBreakCount++;
                    }
                    else if (child.Name == W + "tbl")
                    {
                        rep.TableCount++;
                        int rows = child.Elements(W + "tr").Count();
                        int maths = child.Descendants(M + "oMath").Count();
                        rep.MathCount += maths;
                        idx++;
                        rep.Items.Add(new WordPreviewItem { Index = idx, Tag = "表格", Reason = rows + " 行", Snippet = Truncate(GetParagraphPlainText(child), 70) });
                    }
                }

                // Smart preset suggestion
                if (!rep.HasBuiltInHeadings && rep.CenteredBoldShortCount >= 2 && wo.Preset != "exam")
                {
                    rep.Suggestion = string.Format("未检测到内置 Heading 样式，但发现 {0} 条居中加粗短标题，建议切换到【考研真题 / 试卷】预设。", rep.CenteredBoldShortCount);
                }
                else if (rep.TextBoxCount >= 3 && wo.EngineMode != "native")
                {
                    rep.Suggestion = string.Format("文档包含 {0} 个文本框，如排版复杂建议切换为【原样保真模式】。", rep.TextBoxCount);
                }
                else if (rep.HasBuiltInHeadings && (rep.H1Count + rep.H2Count + rep.H3Count) > 0 && wo.Preset == "exam")
                {
                    rep.Suggestion = "检测到文档自身带有规范的 Heading 标题样式，也可尝试【讲义 / 笔记】或【报告 / 论文】预设。";
                }
            }
            return rep;
        }

        private static string Truncate(string s, int max)
        {
            if (string.IsNullOrEmpty(s)) return "";
            s = s.Replace("\r", " ").Replace("\n", " ");
            return s.Length <= max ? s : s.Substring(0, max) + "...";
        }

        public static string ConvertLegacyDocToHtml(string docPath, PdfOptions pdfOpts, out bool hasMath)
        {
            string tempDir = Path.Combine(Path.GetTempPath(), "doc2docx_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(tempDir);
            string tempDocx = Path.Combine(tempDir, "temp.docx");
            try
            {
                string engineLabel;
                string progId = NativeWordExporter.FindWordOrWpsProgId(out engineLabel);
                if (progId == null)
                {
                    throw new Exception("本机未安装 Microsoft Word 或 WPS Office，无法直接读取旧版 .doc 文件，请先另存为 .docx 后重试。");
                }
                Type wordType = Type.GetTypeFromProgID(progId);
                object wordApp = Activator.CreateInstance(wordType);
                try
                {
                    try { wordType.InvokeMember("Visible", System.Reflection.BindingFlags.SetProperty, null, wordApp, new object[] { false }); } catch { }
                    try { wordType.InvokeMember("DisplayAlerts", System.Reflection.BindingFlags.SetProperty, null, wordApp, new object[] { 0 }); } catch { }
                    object docs = wordType.InvokeMember("Documents", System.Reflection.BindingFlags.GetProperty, null, wordApp, null);
                    object doc = docs.GetType().InvokeMember("Open", System.Reflection.BindingFlags.InvokeMethod, null, docs, new object[] { docPath, false, true });
                    try
                    {
                        try
                        {
                            doc.GetType().InvokeMember("SaveAs2", System.Reflection.BindingFlags.InvokeMethod, null, doc, new object[] { tempDocx, 16 });
                        }
                        catch
                        {
                            // Fallback for older WPS versions that only expose SaveAs
                            doc.GetType().InvokeMember("SaveAs", System.Reflection.BindingFlags.InvokeMethod, null, doc, new object[] { tempDocx, 16 });
                        }
                    }
                    finally
                    {
                        try { doc.GetType().InvokeMember("Close", System.Reflection.BindingFlags.InvokeMethod, null, doc, new object[] { false }); } catch { }
                        try { Marshal.FinalReleaseComObject(doc); } catch { }
                    }
                    try { Marshal.FinalReleaseComObject(docs); } catch { }
                }
                finally
                {
                    try { wordType.InvokeMember("Quit", System.Reflection.BindingFlags.InvokeMethod, null, wordApp, null); } catch { }
                    try { Marshal.FinalReleaseComObject(wordApp); } catch { }
                }

                if (!File.Exists(tempDocx))
                    throw new Exception("转换旧版 .doc 到临时 .docx 失败。");
                return ConvertToHtml(tempDocx, pdfOpts, out hasMath);
            }
            finally
            {
                try { Directory.Delete(tempDir, true); } catch { }
            }
        }

        public static string ConvertToHtml(string docxPath, PdfOptions pdfOpts, out bool hasMath)
        {
            hasMath = false;
            WordOptions wo = pdfOpts.Word ?? WordOptions.CreateDefault();
            ShadingConfig sh = wo.ApplyShadingRules ? (pdfOpts.Shading ?? ShadingConfig.CreateDefault()) : null;
            ShadingConfig pbSh = wo.ApplyCustomPageBreaks ? (pdfOpts.Shading ?? ShadingConfig.CreateDefault()) : null;

            Regex h2Rx = TryCompileRegex(wo.CustomH2Regex);
            Regex h3Rx = TryCompileRegex(wo.CustomH3Regex);

            using (FileStream fs = new FileStream(docxPath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (ZipArchive zip = new ZipArchive(fs, ZipArchiveMode.Read))
            {
                ZipArchiveEntry docEntry = zip.GetEntry("word/document.xml");
                if (docEntry == null)
                    throw new Exception("无效的 .docx 文件（缺少 word/document.xml）。");

                Dictionary<string, string> rels = LoadRelationships(zip);
                Dictionary<string, bool> orderedNumIds = LoadOrderedNumIds(zip);
                StyleResolver styleRes = StyleResolver.Load(zip);

                XDocument xdoc;
                using (Stream s = docEntry.Open())
                {
                    xdoc = XDocument.Load(s);
                }

                XElement body = xdoc.Root != null ? xdoc.Root.Element(W + "body") : null;
                if (body == null) return "";

                double baseFontPt = EstimateBaseFontPt(body, styleRes);

                StringBuilder sb = new StringBuilder();
                Stack<string> listStack = new Stack<string>();
                bool localHasMath = false;
                bool justEmittedPageBreak = false;

                Action<int> ensureListDepth = delegate(int targetDepth)
                {
                    while (listStack.Count > targetDepth)
                    {
                        sb.AppendLine("</" + listStack.Pop() + ">");
                    }
                };

                Action closeAllLists = delegate
                {
                    while (listStack.Count > 0)
                    {
                        sb.AppendLine("</" + listStack.Pop() + ">");
                    }
                };

                Action emitPageBreak = delegate
                {
                    if (sb.Length > 0 && !justEmittedPageBreak)
                    {
                        closeAllLists();
                        sb.AppendLine("<div class=\"page-break\"></div>");
                        justEmittedPageBreak = true;
                    }
                };

                List<XElement> bodyElements = new List<XElement>();
                CollectBodyElements(body, bodyElements, wo.ExtractTextBoxes);

                foreach (XElement child in bodyElements)
                {
                    if (child.Name == W + "p")
                    {
                        string plainText = GetParagraphPlainText(child).Trim();

                        if (wo.SkipToc && IsTocParagraph(child, plainText, styleRes))
                        {
                            continue;
                        }

                        if (pbSh != null && pbSh.EnableCustomPageBreak && !string.IsNullOrWhiteSpace(pbSh.PageBreakSymbols) && plainText.Length > 0)
                        {
                            string[] pbSyms = ShadingConfig.SplitPageBreakSymbols(pbSh.PageBreakSymbols);
                            bool matchedExact = false;
                            bool matchedPrefix = false;
                            foreach (string sym in pbSyms)
                            {
                                if (pbSh.PageBreakMode == "prefix")
                                {
                                    if (plainText.StartsWith(sym, StringComparison.Ordinal)) { matchedPrefix = true; break; }
                                }
                                else
                                {
                                    if (string.Equals(plainText, sym, StringComparison.Ordinal)) { matchedExact = true; break; }
                                }
                            }
                            if (matchedExact)
                            {
                                emitPageBreak();
                                continue;
                            }
                            if (matchedPrefix)
                            {
                                emitPageBreak();
                            }
                        }

                        int listLevel;
                        bool listOrdered;
                        bool isList = DetectList(child, orderedNumIds, out listLevel, out listOrdered);

                        bool pbBefore;
                        bool pbAfter;
                        bool hasMathInPara;
                        string innerHtml = RenderParagraphRuns(child, zip, rels, wo, styleRes, sh, false, out pbBefore, out pbAfter, out hasMathInPara);
                        if (hasMathInPara) localHasMath = true;

                        if (wo.ApplyCustomPageBreaks && HasSectionPageBreak(child))
                            pbAfter = true;

                        if (wo.ApplyCustomPageBreaks && pbBefore)
                        {
                            emitPageBreak();
                        }

                        if (string.IsNullOrWhiteSpace(innerHtml))
                        {
                            if (wo.ApplyCustomPageBreaks && pbAfter)
                            {
                                emitPageBreak();
                            }
                            continue;
                        }

                        int headingLevel = 0;
                        bool isQuote = false;
                        string reason;
                        if (!isList)
                        {
                            headingLevel = DetectHeading(child, plainText, styleRes, baseFontPt, wo, h2Rx, h3Rx, out isQuote, out reason);
                        }

                        if (isList && headingLevel == 0)
                        {
                            int targetDepth = listLevel + 1;
                            string tag = listOrdered ? "ol" : "ul";
                            ensureListDepth(targetDepth);
                            if (listStack.Count == targetDepth && listStack.Peek() != tag)
                            {
                                sb.AppendLine("</" + listStack.Pop() + ">");
                            }
                            while (listStack.Count < targetDepth)
                            {
                                sb.AppendLine("<" + tag + ">");
                                listStack.Push(tag);
                            }
                            sb.Append("<li>").Append(innerHtml).AppendLine("</li>");
                            justEmittedPageBreak = false;
                        }
                        else
                        {
                            closeAllLists();
                            string styleAttr = BuildParagraphStyleAttr(child, styleRes, wo);

                            if (headingLevel > 0)
                            {
                                if (wo.PageBreakBeforeH1 && headingLevel == 1)
                                {
                                    emitPageBreak();
                                }
                                string cleanH = innerHtml.Replace("<strong>", "").Replace("</strong>", "");
                                string hTag = "h" + headingLevel;
                                sb.Append("<").Append(hTag).Append(styleAttr).Append(">")
                                  .Append(cleanH)
                                  .Append("</").Append(hTag).AppendLine(">");
                            }
                            else if (isQuote)
                            {
                                sb.Append("<blockquote").Append(styleAttr).Append("><p>")
                                  .Append(innerHtml)
                                  .AppendLine("</p></blockquote>");
                            }
                            else
                            {
                                int matchedParaIdx = FindParaRuleIndex(sh, plainText);
                                if (matchedParaIdx >= 0)
                                {
                                    sb.Append("<p class=\"kw-para-").Append(matchedParaIdx).Append("\"").Append(styleAttr).Append(">")
                                      .Append(innerHtml)
                                      .AppendLine("</p>");
                                }
                                else
                                {
                                    sb.Append("<p").Append(styleAttr).Append(">")
                                      .Append(innerHtml)
                                      .AppendLine("</p>");
                                }
                            }
                            justEmittedPageBreak = false;
                        }

                        if (wo.ApplyCustomPageBreaks && pbAfter)
                        {
                            emitPageBreak();
                        }
                    }
                    else if (child.Name == W + "tbl")
                    {
                        closeAllLists();
                        bool tblHasMath;
                        string tblHtml = RenderTable(child, zip, rels, wo, styleRes, sh, out tblHasMath);
                        if (tblHasMath) localHasMath = true;
                        if (!string.IsNullOrWhiteSpace(tblHtml))
                        {
                            sb.AppendLine(tblHtml);
                            justEmittedPageBreak = false;
                        }
                    }
                }

                closeAllLists();
                hasMath = localHasMath;
                return sb.ToString();
            }
        }

        private static void CollectBodyElements(XElement container, List<XElement> output, bool extractTextBoxes)
        {
            foreach (XElement child in container.Elements())
            {
                if (child.Name == W + "p")
                {
                    output.Add(child);
                    if (extractTextBoxes)
                    {
                        foreach (XElement txbx in child.Descendants(W + "txbxContent"))
                        {
                            CollectBodyElements(txbx, output, false);
                        }
                    }
                }
                else if (child.Name == W + "tbl")
                {
                    output.Add(child);
                }
                else if (child.Name == W + "sdt")
                {
                    XElement content = child.Element(W + "sdtContent");
                    if (content != null) CollectBodyElements(content, output, extractTextBoxes);
                }
            }
        }

        private static bool HasManualPageBreakInPara(XElement p)
        {
            XElement pPr = p.Element(W + "pPr");
            if (pPr != null && IsToggleOn(pPr.Element(W + "pageBreakBefore"))) return true;
            foreach (XElement br in p.Descendants(W + "br"))
            {
                XAttribute typeAttr = br.Attribute(W + "type");
                if (typeAttr != null && string.Equals(typeAttr.Value, "page", StringComparison.OrdinalIgnoreCase))
                    return true;
            }
            return false;
        }

        private static string GetParaStyleId(XElement p)
        {
            XElement pPr = p.Element(W + "pPr");
            if (pPr == null) return "";
            XElement pStyle = pPr.Element(W + "pStyle");
            return (pStyle != null && pStyle.Attribute(W + "val") != null) ? pStyle.Attribute(W + "val").Value.Trim() : "";
        }

        private static bool IsTocParagraph(XElement p, string plainText, StyleResolver styleRes)
        {
            string id = GetParaStyleId(p);
            if (!string.IsNullOrEmpty(id))
            {
                string lowId = id.ToLowerInvariant();
                string lowName = styleRes.GetStyleName(id).ToLowerInvariant();
                if (lowId.StartsWith("toc") || lowName.StartsWith("toc") || lowName.Contains("目录")) return true;
            }
            if (!string.IsNullOrEmpty(plainText) && Regex.IsMatch(plainText, @"[.…·•]{3,}\s*\d+\s*$"))
                return true;
            return false;
        }

        private static Regex TryCompileRegex(string pattern)
        {
            if (string.IsNullOrWhiteSpace(pattern)) return null;
            try { return new Regex(pattern, RegexOptions.Compiled); }
            catch { return null; }
        }

        private static double EstimateBaseFontPt(XElement body, StyleResolver styleRes)
        {
            Dictionary<int, int> freq = new Dictionary<int, int>();
            foreach (XElement p in body.Descendants(W + "p"))
            {
                string styleId = GetParaStyleId(p);
                double inheritedPt = styleRes.GetEffectiveFontPt(styleId);
                foreach (XElement r in p.Elements(W + "r"))
                {
                    string t = string.Concat(r.Elements(W + "t").Select(x => x.Value));
                    if (t.Length < 2) continue;
                    double pt = inheritedPt;
                    XElement rPr = r.Element(W + "rPr");
                    if (rPr != null)
                    {
                        XElement sz = rPr.Element(W + "sz");
                        int hp;
                        if (sz != null && sz.Attribute(W + "val") != null && int.TryParse(sz.Attribute(W + "val").Value, out hp) && hp >= 12 && hp <= 40)
                            pt = hp / 2.0;
                    }
                    int key = (int)Math.Round(pt * 2.0);
                    int cur;
                    freq.TryGetValue(key, out cur);
                    freq[key] = cur + t.Length;
                }
            }
            if (freq.Count == 0) return styleRes.DefaultFontPt;
            int bestHalfPt = freq.OrderByDescending(kv => kv.Value).First().Key;
            return bestHalfPt / 2.0;
        }

        private static int DetectHeading(XElement p, string plainText, StyleResolver styleRes, double baseFontPt, WordOptions wo, Regex h2Rx, Regex h3Rx, out bool isQuote, out string reason)
        {
            isQuote = false;
            reason = "";
            XElement pPr = p.Element(W + "pPr");
            string styleId = GetParaStyleId(p);

            // 1. Built-in Word heading style
            if (wo.DetectHeadingByStyle && !string.IsNullOrEmpty(styleId))
            {
                string name = styleRes.GetStyleName(styleId);
                string lowId = styleId.ToLowerInvariant();
                string lowName = name.ToLowerInvariant();

                if (lowId == "title" || lowName == "title" || name == "标题") { reason = "内置样式 Title"; return 1; }
                if (lowId == "heading1" || lowName == "heading 1" || lowId == "1" || name == "标题 1" || name == "标题1") { reason = "内置样式 标题 1"; return 1; }
                if (lowId == "heading2" || lowName == "heading 2" || lowId == "2" || name == "标题 2" || name == "标题2") { reason = "内置样式 标题 2"; return 2; }
                if (lowId == "heading3" || lowName == "heading 3" || lowId == "3" || name == "标题 3" || name == "标题3") { reason = "内置样式 标题 3"; return 3; }
                if (lowId == "heading4" || lowName == "heading 4" || lowId == "4" || name == "标题 4" || name == "标题4") { reason = "内置样式 标题 4"; return 4; }
                if (lowId.Contains("quote") || lowName.Contains("quote") || name.Contains("引用")) { isQuote = true; reason = "引用样式"; return 0; }
            }

            // 2. Word outlineLvl (paragraph or inherited from styles.xml)
            if (wo.DetectHeadingByOutline)
            {
                int? outlineLvl = null;
                if (pPr != null)
                {
                    XElement ol = pPr.Element(W + "outlineLvl");
                    int lv;
                    if (ol != null && ol.Attribute(W + "val") != null && int.TryParse(ol.Attribute(W + "val").Value, out lv))
                        outlineLvl = lv;
                }
                if (!outlineLvl.HasValue && !string.IsNullOrEmpty(styleId))
                    outlineLvl = styleRes.GetEffectiveOutlineLvl(styleId);

                if (outlineLvl.HasValue && outlineLvl.Value >= 0 && outlineLvl.Value <= 3)
                {
                    reason = "大纲级别 " + (outlineLvl.Value + 1);
                    return outlineLvl.Value + 1;
                }
            }

            if (plainText.Length == 0 || plainText.Length > 100) return 0;

            // 3. Centered + bold short line (exam papers / unstyled titles)
            if (wo.DetectCenteredBoldAsH1 && plainText.Length <= 60 && !plainText.EndsWith("。") && !plainText.EndsWith("？") && !plainText.EndsWith("?"))
            {
                string align = "";
                if (pPr != null)
                {
                    XElement jc = pPr.Element(W + "jc");
                    if (jc != null && jc.Attribute(W + "val") != null) align = jc.Attribute(W + "val").Value.ToLowerInvariant();
                }
                if (string.IsNullOrEmpty(align)) align = styleRes.GetEffectiveAlign(styleId);

                if (align == "center")
                {
                    bool inheritedBold = styleRes.GetEffectiveBold(styleId);
                    bool allBoldCenter = true;
                    bool hasTextCenter = false;
                    foreach (XElement r in p.Elements(W + "r"))
                    {
                        string rt = string.Concat(r.Elements(W + "t").Select(x => x.Value)).Trim();
                        if (rt.Length == 0) continue;
                        hasTextCenter = true;
                        XElement rPr = r.Element(W + "rPr");
                        bool b = (rPr != null && rPr.Element(W + "b") != null) ? IsToggleOn(rPr.Element(W + "b")) : inheritedBold;
                        if (!b) { allBoldCenter = false; break; }
                    }
                    if (hasTextCenter && allBoldCenter) { reason = "居中+加粗短标题"; return 1; }
                }
            }

            // 4. Numbering regex
            if (wo.DetectHeadingByNumbering)
            {
                if (h2Rx != null && h2Rx.IsMatch(plainText)) { reason = "H2 编号正则"; return 2; }
                if (h3Rx != null && h3Rx.IsMatch(plainText)) { reason = "H3 编号正则"; return 3; }
            }

            // 5. Effective font size & bold inference
            if (wo.DetectHeadingByFontSize)
            {
                double inheritedPt = styleRes.GetEffectiveFontPt(styleId);
                bool inheritedBold = styleRes.GetEffectiveBold(styleId);
                double maxPt = 0;
                bool allBold = true;
                bool hasText = false;
                foreach (XElement r in p.Elements(W + "r"))
                {
                    string rt = string.Concat(r.Elements(W + "t").Select(x => x.Value)).Trim();
                    if (rt.Length == 0) continue;
                    hasText = true;
                    XElement rPr = r.Element(W + "rPr");
                    bool b = (rPr != null && rPr.Element(W + "b") != null) ? IsToggleOn(rPr.Element(W + "b")) : inheritedBold;
                    if (!b) allBold = false;
                    double pt = inheritedPt;
                    if (rPr != null)
                    {
                        XElement sz = rPr.Element(W + "sz");
                        int hp;
                        if (sz != null && sz.Attribute(W + "val") != null && int.TryParse(sz.Attribute(W + "val").Value, out hp))
                            pt = hp / 2.0;
                    }
                    if (pt > maxPt) maxPt = pt;
                }
                if (hasText && maxPt > 0 && plainText.Length <= 60)
                {
                    if (maxPt >= baseFontPt + 4.0) { reason = string.Format("字号推断 ({0:0.#}pt)", maxPt); return 1; }
                    if (maxPt >= baseFontPt + 2.0) { reason = string.Format("字号推断 ({0:0.#}pt)", maxPt); return 2; }
                    if (maxPt >= baseFontPt + 1.0 && allBold) { reason = string.Format("字号+加粗 ({0:0.#}pt)", maxPt); return 3; }
                }
            }

            return 0;
        }

        private static bool DetectList(XElement p, Dictionary<string, bool> orderedNumIds, out int level, out bool ordered)
        {
            level = 0;
            ordered = false;
            XElement pPr = p.Element(W + "pPr");
            if (pPr == null) return false;
            XElement numPr = pPr.Element(W + "numPr");
            if (numPr == null) return false;
            XElement numIdEl = numPr.Element(W + "numId");
            string numId = (numIdEl != null && numIdEl.Attribute(W + "val") != null) ? numIdEl.Attribute(W + "val").Value : "";
            if (string.IsNullOrEmpty(numId) || numId == "0") return false;

            XElement ilvlEl = numPr.Element(W + "ilvl");
            if (ilvlEl != null && ilvlEl.Attribute(W + "val") != null)
            {
                int lv;
                if (int.TryParse(ilvlEl.Attribute(W + "val").Value, out lv) && lv >= 0 && lv <= 5)
                    level = lv;
            }
            orderedNumIds.TryGetValue(numId, out ordered);
            return true;
        }

        private static bool HasSectionPageBreak(XElement p)
        {
            XElement pPr = p.Element(W + "pPr");
            if (pPr == null) return false;
            XElement sectPr = pPr.Element(W + "sectPr");
            if (sectPr == null) return false;
            XElement typeEl = sectPr.Element(W + "type");
            if (typeEl == null || typeEl.Attribute(W + "val") == null) return true;
            string v = typeEl.Attribute(W + "val").Value.ToLowerInvariant();
            return (v == "nextpage" || v == "oddpage" || v == "evenpage");
        }

        private static string BuildParagraphStyleAttr(XElement p, StyleResolver styleRes, WordOptions wo)
        {
            XElement pPr = p.Element(W + "pPr");
            string styleId = GetParaStyleId(p);
            StringBuilder st = new StringBuilder();

            if (wo.PreserveAlignment)
            {
                string v = "";
                if (pPr != null)
                {
                    XElement jc = pPr.Element(W + "jc");
                    if (jc != null && jc.Attribute(W + "val") != null) v = jc.Attribute(W + "val").Value.ToLowerInvariant();
                }
                if (string.IsNullOrEmpty(v)) v = styleRes.GetEffectiveAlign(styleId);
                if (v == "center") st.Append("text-align:center;");
                else if (v == "right" || v == "end") st.Append("text-align:right;");
                else if (v == "left" || v == "start") st.Append("text-align:left;");
            }

            if (wo.PreserveFirstLineIndent && pPr != null)
            {
                XElement ind = pPr.Element(W + "ind");
                if (ind != null)
                {
                    XAttribute flChars = ind.Attribute(W + "firstLineChars");
                    XAttribute flTwips = ind.Attribute(W + "firstLine");
                    if (flChars != null)
                    {
                        double ch;
                        if (double.TryParse(flChars.Value, out ch) && ch > 0)
                            st.AppendFormat(CultureInfo.InvariantCulture, "text-indent:{0:0.##}em;", ch / 100.0);
                    }
                    else if (flTwips != null)
                    {
                        double tw;
                        if (double.TryParse(flTwips.Value, out tw) && tw > 0)
                            st.AppendFormat(CultureInfo.InvariantCulture, "text-indent:{0:0.##}pt;", tw / 20.0);
                    }
                }
            }

            if (wo.PreserveParagraphShading && pPr != null)
            {
                XElement shd = pPr.Element(W + "shd");
                if (shd != null && shd.Attribute(W + "fill") != null)
                {
                    string hex = shd.Attribute(W + "fill").Value.Trim();
                    if (IsValidHexColor(hex) && !string.Equals(hex, "ffffff", StringComparison.OrdinalIgnoreCase))
                    {
                        st.Append("background:#").Append(hex).Append(";padding:3px 8px;");
                    }
                }
            }

            if (st.Length == 0) return "";
            return " style=\"" + st.ToString() + "\"";
        }

        private static string GetParagraphPlainText(XElement p)
        {
            StringBuilder sb = new StringBuilder();
            foreach (XElement el in p.Descendants())
            {
                if (el.Name == W + "t" || el.Name == M + "t") sb.Append(el.Value);
            }
            return sb.ToString();
        }

        private static int FindParaRuleIndex(ShadingConfig sh, string plainText)
        {
            if (sh == null || sh.Rules == null || string.IsNullOrEmpty(plainText)) return -1;
            for (int ri = 0; ri < sh.Rules.Count; ri++)
            {
                ShadingRule r = sh.Rules[ri];
                if (r.Enabled && !string.IsNullOrEmpty(r.Keyword) &&
                    ((r.Mode == "para" && plainText.StartsWith(r.Keyword)) ||
                     (r.Mode == "line" && plainText.IndexOf(r.Keyword, StringComparison.Ordinal) >= 0)))
                    return ri;
            }
            return -1;
        }

        private static string RenderParagraphRuns(XElement p, ZipArchive zip, Dictionary<string, string> rels, WordOptions wo, StyleResolver styleRes, ShadingConfig sh, bool inTable, out bool pbBefore, out bool pbAfter, out bool hasMath)
        {
            pbBefore = false;
            pbAfter = false;
            hasMath = false;

            XElement pPr = p.Element(W + "pPr");
            if (!inTable && pPr != null && IsToggleOn(pPr.Element(W + "pageBreakBefore")))
                pbBefore = true;

            bool inheritedBold = styleRes.GetEffectiveBold(GetParaStyleId(p));
            StringBuilder sb = new StringBuilder();
            foreach (XElement child in p.Elements())
            {
                if (child.Name == W + "r")
                {
                    bool pb;
                    string rHtml = RenderRun(child, zip, rels, wo, inheritedBold, out pb);
                    if (pb)
                    {
                        if (sb.Length == 0 && string.IsNullOrEmpty(rHtml)) pbBefore = true;
                        else pbAfter = true;
                    }
                    if (rHtml.Contains("$")) hasMath = true;
                    sb.Append(rHtml);
                }
                else if (child.Name == W + "hyperlink")
                {
                    XAttribute ridAttr = child.Attribute(R + "id");
                    string url = "";
                    if (ridAttr != null) rels.TryGetValue(ridAttr.Value, out url);
                    StringBuilder inner = new StringBuilder();
                    foreach (XElement lr in child.Elements(W + "r"))
                    {
                        bool dummy;
                        inner.Append(RenderRun(lr, zip, rels, wo, inheritedBold, out dummy));
                    }
                    if (!string.IsNullOrEmpty(url))
                        sb.Append("<a href=\"").Append(WebUtility.HtmlEncode(url)).Append("\">").Append(inner.ToString()).Append("</a>");
                    else
                        sb.Append(inner.ToString());
                }
                else if (wo.ConvertWordMath && child.Name == M + "oMathPara")
                {
                    foreach (XElement om in child.Elements(M + "oMath"))
                    {
                        string tex = ConvertOmml(om).Trim();
                        if (!string.IsNullOrEmpty(tex))
                        {
                            hasMath = true;
                            if (inTable) sb.Append("$").Append(tex).Append("$");
                            else sb.Append("<div class=\"math-block\">$$").Append(tex).Append("$$</div>");
                        }
                    }
                }
                else if (wo.ConvertWordMath && child.Name == M + "oMath")
                {
                    string tex = ConvertOmml(child).Trim();
                    if (!string.IsNullOrEmpty(tex))
                    {
                        hasMath = true;
                        sb.Append("$").Append(tex).Append("$");
                    }
                }
            }

            return ApplyInlineShadingRules(sb.ToString(), sh);
        }

        private static string RenderRun(XElement r, ZipArchive zip, Dictionary<string, string> rels, WordOptions wo, bool inheritedBold, out bool manualPageBreak)
        {
            manualPageBreak = false;
            XElement rPr = r.Element(W + "rPr");
            bool bold = inheritedBold, italic = false, underline = false, strike = false;
            string vertAlign = "";
            string runColor = "";
            string runBg = "";

            if (rPr != null)
            {
                if (rPr.Element(W + "b") != null) bold = IsToggleOn(rPr.Element(W + "b"));
                italic = IsToggleOn(rPr.Element(W + "i"));
                XElement uEl = rPr.Element(W + "u");
                if (uEl != null)
                {
                    string uv = uEl.Attribute(W + "val") != null ? uEl.Attribute(W + "val").Value.ToLowerInvariant() : "single";
                    underline = (uv != "none");
                }
                strike = IsToggleOn(rPr.Element(W + "strike"));
                XElement vaEl = rPr.Element(W + "vertAlign");
                if (vaEl != null && vaEl.Attribute(W + "val") != null)
                    vertAlign = vaEl.Attribute(W + "val").Value.ToLowerInvariant();

                if (wo.PreserveTextColor)
                {
                    XElement colEl = rPr.Element(W + "color");
                    if (colEl != null && colEl.Attribute(W + "val") != null)
                    {
                        string cv = colEl.Attribute(W + "val").Value.Trim();
                        if (IsValidHexColor(cv) && !string.Equals(cv, "000000", StringComparison.OrdinalIgnoreCase))
                            runColor = "#" + cv;
                    }
                }

                if (wo.PreserveHighlight)
                {
                    XElement hlEl = rPr.Element(W + "highlight");
                    if (hlEl != null && hlEl.Attribute(W + "val") != null)
                    {
                        runBg = MapWordHighlight(hlEl.Attribute(W + "val").Value.ToLowerInvariant());
                    }
                    else
                    {
                        XElement shd = rPr.Element(W + "shd");
                        if (shd != null && shd.Attribute(W + "fill") != null)
                        {
                            string fv = shd.Attribute(W + "fill").Value.Trim();
                            if (IsValidHexColor(fv) && !string.Equals(fv, "ffffff", StringComparison.OrdinalIgnoreCase))
                                runBg = "#" + fv;
                        }
                    }
                }
            }

            StringBuilder sb = new StringBuilder();
            foreach (XElement child in r.Elements())
            {
                if (child.Name == W + "t")
                {
                    sb.Append(WebUtility.HtmlEncode(CleanWordText(child.Value)));
                }
                else if (child.Name == W + "tab")
                {
                    sb.Append("&nbsp;&nbsp;");
                }
                else if (child.Name == W + "br")
                {
                    XAttribute typeAttr = child.Attribute(W + "type");
                    if (typeAttr != null && string.Equals(typeAttr.Value, "page", StringComparison.OrdinalIgnoreCase))
                        manualPageBreak = true;
                    else
                        sb.Append("<br>");
                }
                else if (wo.PreserveImages && child.Name == W + "drawing")
                {
                    foreach (XElement blip in child.Descendants(A + "blip"))
                    {
                        XAttribute embed = blip.Attribute(R + "embed");
                        if (embed == null) continue;
                        string imgTarget;
                        if (rels.TryGetValue(embed.Value, out imgTarget))
                        {
                            string dataUri = LoadImageAsDataUri(zip, imgTarget);
                            if (!string.IsNullOrEmpty(dataUri))
                            {
                                string sizeStyle = ExtractDrawingSizeStyle(child);
                                sb.Append("<img src=\"").Append(dataUri).Append("\" style=\"max-width:100%;").Append(sizeStyle).Append("vertical-align:middle;\">");
                            }
                        }
                    }
                }
                else if (wo.PreserveImages && (child.Name == W + "pict" || child.Name == W + "object"))
                {
                    foreach (XElement imgData in child.Descendants(V + "imagedata"))
                    {
                        XAttribute rid = imgData.Attribute(R + "id") ?? imgData.Attribute(R + "embed");
                        if (rid == null) continue;
                        string imgTarget;
                        if (rels.TryGetValue(rid.Value, out imgTarget))
                        {
                            string dataUri = LoadImageAsDataUri(zip, imgTarget);
                            if (!string.IsNullOrEmpty(dataUri))
                            {
                                string sizeStyle = ExtractVmlSizeStyle(imgData.Parent);
                                sb.Append("<img src=\"").Append(dataUri)
                                  .Append("\" style=\"max-width:100%;").Append(sizeStyle).Append("vertical-align:middle;\">");
                            }
                        }
                    }
                }
            }

            string html = sb.ToString();
            if (html.Length == 0) return "";

            if (vertAlign == "superscript") html = "<sup>" + html + "</sup>";
            else if (vertAlign == "subscript") html = "<sub>" + html + "</sub>";
            if (strike) html = "<del>" + html + "</del>";
            if (underline) html = "<u>" + html + "</u>";
            if (italic) html = "<em>" + html + "</em>";
            if (bold) html = "<strong>" + html + "</strong>";

            if (!string.IsNullOrEmpty(runColor) || !string.IsNullOrEmpty(runBg))
            {
                string st = "";
                if (!string.IsNullOrEmpty(runColor)) st += "color:" + runColor + ";";
                if (!string.IsNullOrEmpty(runBg)) st += "background:" + runBg + ";padding:0 2px;border-radius:2px;";
                html = "<span style=\"" + st + "\">" + html + "</span>";
            }

            return html;
        }

        private static string ApplyInlineShadingRules(string html, ShadingConfig sh)
        {
            if (sh == null || sh.Rules == null || string.IsNullOrEmpty(html)) return html;

            List<KeyValuePair<int, ShadingRule>> inlineRules = new List<KeyValuePair<int, ShadingRule>>();
            for (int ri = 0; ri < sh.Rules.Count; ri++)
            {
                ShadingRule r = sh.Rules[ri];
                if (r.Enabled && r.Mode == "inline" && !string.IsNullOrEmpty(r.Keyword))
                    inlineRules.Add(new KeyValuePair<int, ShadingRule>(ri, r));
            }
            if (inlineRules.Count == 0) return html;

            inlineRules.Sort(delegate(KeyValuePair<int, ShadingRule> a, KeyValuePair<int, ShadingRule> b)
            {
                return b.Value.Keyword.Length.CompareTo(a.Value.Keyword.Length);
            });

            Dictionary<string, string> tokens = new Dictionary<string, string>();
            return Regex.Replace(html, @"(<[^>]+>)|([^<]+)", delegate(Match m)
            {
                if (m.Groups[1].Success) return m.Groups[1].Value;
                string seg = m.Groups[2].Value;
                foreach (KeyValuePair<int, ShadingRule> item in inlineRules)
                {
                    string kw = WebUtility.HtmlEncode(item.Value.Keyword);
                    if (seg.Contains(kw))
                    {
                        string key = "@@WPH" + tokens.Count + "@@";
                        tokens[key] = "<span class=\"kw-inline-" + item.Key + "\">" + kw + "</span>";
                        seg = seg.Replace(kw, key);
                    }
                }
                foreach (KeyValuePair<string, string> kv in tokens)
                {
                    if (seg.Contains(kv.Key)) seg = seg.Replace(kv.Key, kv.Value);
                }
                return seg;
            });
        }

        private static string RenderTable(XElement tbl, ZipArchive zip, Dictionary<string, string> rels, WordOptions wo, StyleResolver styleRes, ShadingConfig sh, out bool hasMath)
        {
            hasMath = false;
            List<XElement> trs = tbl.Elements(W + "tr").ToList();
            if (trs.Count == 0) return "";

            List<List<TableCellInfo>> matrix = new List<List<TableCellInfo>>();
            for (int rIdx = 0; rIdx < trs.Count; rIdx++)
            {
                List<TableCellInfo> rowCells = new List<TableCellInfo>();
                int colCursor = 0;
                foreach (XElement tc in trs[rIdx].Elements(W + "tc"))
                {
                    XElement tcPr = tc.Element(W + "tcPr");
                    int span = 1;
                    string vMerge = "";
                    if (wo.PreserveTableMerge && tcPr != null)
                    {
                        XElement gs = tcPr.Element(W + "gridSpan");
                        if (gs != null && gs.Attribute(W + "val") != null)
                        {
                            int s;
                            if (int.TryParse(gs.Attribute(W + "val").Value, out s) && s > 1) span = s;
                        }
                        XElement vm = tcPr.Element(W + "vMerge");
                        if (vm != null)
                        {
                            vMerge = vm.Attribute(W + "val") != null ? vm.Attribute(W + "val").Value.ToLowerInvariant() : "continue";
                        }
                    }

                    if (wo.PreserveTableMerge && vMerge == "continue" && rIdx > 0)
                    {
                        TableCellInfo above = FindCellAtCol(matrix[rIdx - 1], colCursor);
                        if (above != null)
                        {
                            TableCellInfo root = above.MergeRoot ?? above;
                            root.RowSpan++;
                            TableCellInfo placeholder = new TableCellInfo();
                            placeholder.IsMergedPlaceholder = true;
                            placeholder.StartCol = colCursor;
                            placeholder.ColSpan = span;
                            placeholder.MergeRoot = root;
                            rowCells.Add(placeholder);
                            colCursor += span;
                            continue;
                        }
                    }

                    List<string> pParts = new List<string>();
                    foreach (XElement p in tc.Elements(W + "p"))
                    {
                        bool b1, b2, pm;
                        string pHtml = RenderParagraphRuns(p, zip, rels, wo, styleRes, sh, true, out b1, out b2, out pm);
                        if (pm) hasMath = true;
                        if (!string.IsNullOrWhiteSpace(pHtml)) pParts.Add(pHtml);
                    }

                    TableCellInfo info = new TableCellInfo();
                    info.StartCol = colCursor;
                    info.ColSpan = span;
                    info.RowSpan = 1;
                    info.Html = string.Join("<br>", pParts.ToArray());
                    rowCells.Add(info);
                    colCursor += span;
                }
                matrix.Add(rowCells);
            }

            StringBuilder sb = new StringBuilder();
            sb.AppendLine("<table>");
            for (int rIdx = 0; rIdx < matrix.Count; rIdx++)
            {
                if (rIdx == 0) sb.AppendLine("<thead>");
                else if (rIdx == 1) sb.AppendLine("<tbody>");
                sb.Append("<tr>");
                string cellTag = (rIdx == 0) ? "th" : "td";
                foreach (TableCellInfo cell in matrix[rIdx])
                {
                    if (cell.IsMergedPlaceholder) continue;
                    sb.Append("<").Append(cellTag);
                    if (cell.ColSpan > 1) sb.Append(" colspan=\"").Append(cell.ColSpan).Append("\"");
                    if (cell.RowSpan > 1) sb.Append(" rowspan=\"").Append(cell.RowSpan).Append("\"");
                    sb.Append(">").Append(cell.Html).Append("</").Append(cellTag).Append(">");
                }
                sb.AppendLine("</tr>");
                if (rIdx == 0) sb.AppendLine("</thead>");
            }
            if (matrix.Count > 1) sb.AppendLine("</tbody>");
            sb.AppendLine("</table>");
            return sb.ToString();
        }

        private class TableCellInfo
        {
            public int StartCol;
            public int ColSpan = 1;
            public int RowSpan = 1;
            public string Html = "";
            public bool IsMergedPlaceholder;
            public TableCellInfo MergeRoot;
        }

        private static TableCellInfo FindCellAtCol(List<TableCellInfo> row, int col)
        {
            foreach (TableCellInfo c in row)
            {
                if (col >= c.StartCol && col < c.StartCol + c.ColSpan) return c;
            }
            return null;
        }

        private static string ExtractDrawingSizeStyle(XElement drawingEl)
        {
            if (drawingEl == null) return "height:auto;";
            XElement ext = drawingEl.Descendants(WP + "extent").FirstOrDefault();
            if (ext == null)
            {
                ext = drawingEl.Descendants(A + "xfrm").Select(x => x.Element(A + "ext")).FirstOrDefault(e => e != null);
            }
            if (ext == null) return "height:auto;";
            XAttribute cxAttr = ext.Attribute("cx");
            long cx;
            if (cxAttr != null && long.TryParse(cxAttr.Value, out cx) && cx > 0)
            {
                // 1 inch = 914400 EMU = 25.4 mm
                double wMm = cx / 914400.0 * 25.4;
                if (wMm >= 0.5 && wMm <= 500.0)
                {
                    return string.Format(CultureInfo.InvariantCulture, "width:{0:0.00}mm;height:auto;", wMm);
                }
            }
            return "height:auto;";
        }

        private static string ExtractVmlSizeStyle(XElement shapeEl)
        {
            if (shapeEl == null) return "height:auto;";
            XAttribute styleAttr = shapeEl.Attribute("style");
            if (styleAttr == null || string.IsNullOrEmpty(styleAttr.Value)) return "height:auto;";
            string w = "", h = "";
            Match mw = Regex.Match(styleAttr.Value, @"(?:^|;)\s*width\s*:\s*([0-9.]+\s*(?:pt|px|in|cm|mm))", RegexOptions.IgnoreCase);
            if (mw.Success) w = mw.Groups[1].Value.Trim();
            Match mh = Regex.Match(styleAttr.Value, @"(?:^|;)\s*height\s*:\s*([0-9.]+\s*(?:pt|px|in|cm|mm))", RegexOptions.IgnoreCase);
            if (mh.Success) h = mh.Groups[1].Value.Trim();
            StringBuilder st = new StringBuilder();
            if (!string.IsNullOrEmpty(w)) st.Append("width:").Append(w).Append(";");
            if (!string.IsNullOrEmpty(h)) st.Append("height:").Append(h).Append(";");
            if (st.Length == 0) return "height:auto;";
            return st.ToString();
        }

        private static string LoadImageAsDataUri(ZipArchive zip, string relTarget)
        {
            try
            {
                string path = relTarget.Replace('\\', '/').TrimStart('/');
                if (!path.StartsWith("word/", StringComparison.OrdinalIgnoreCase))
                    path = "word/" + path;
                ZipArchiveEntry entry = zip.GetEntry(path);
                if (entry == null) return "";
                using (Stream s = entry.Open())
                using (MemoryStream ms = new MemoryStream())
                {
                    s.CopyTo(ms);
                    byte[] bytes = ms.ToArray();
                    string ext = Path.GetExtension(path).ToLowerInvariant();
                    if (ext == ".wmf" || ext == ".emf" || ext == ".tif" || ext == ".tiff")
                    {
                        string pngUri = ConvertVectorOrTiffToPngDataUri(bytes);
                        if (!string.IsNullOrEmpty(pngUri)) return pngUri;
                    }
                    string mime = "image/png";
                    if (ext == ".jpg" || ext == ".jpeg") mime = "image/jpeg";
                    else if (ext == ".gif") mime = "image/gif";
                    else if (ext == ".bmp") mime = "image/bmp";
                    else if (ext == ".webp") mime = "image/webp";
                    return "data:" + mime + ";base64," + Convert.ToBase64String(bytes);
                }
            }
            catch
            {
                return "";
            }
        }

        private static string CleanWordText(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            StringBuilder sb = null;
            for (int i = 0; i < s.Length; i++)
            {
                char c = s[i];
                bool drop = (c < 0x20 && c != '\t' && c != '\r' && c != '\n')
                    || c == 0x7F
                    || c == 0xFFFD
                    || c == 0xFFFE
                    || c == 0xFFFF
                    || (c >= 0xE000 && c <= 0xF8FF);
                if (drop)
                {
                    if (sb == null) sb = new StringBuilder(s.Substring(0, i));
                }
                else if (sb != null)
                {
                    sb.Append(c);
                }
            }
            return sb == null ? s : sb.ToString();
        }

        private static string ConvertVectorOrTiffToPngDataUri(byte[] bytes)
        {
            try
            {
                using (MemoryStream inMs = new MemoryStream(bytes))
                using (Image img = Image.FromStream(inMs))
                {
                    // Smart 2x scaling (crisp for print formulas while keeping HTML/PDF fast and compact)
                    int srcW = Math.Max(1, img.Width);
                    int srcH = Math.Max(1, img.Height);
                    double scale = 2.0;
                    if (srcW * scale > 1000) scale = 1000.0 / srcW;
                    if (srcH * scale > 1000) scale = Math.Min(scale, 1000.0 / srcH);
                    if (scale < 1.0) scale = 1.0;

                    int dstW = Math.Max(1, (int)Math.Round(srcW * scale));
                    int dstH = Math.Max(1, (int)Math.Round(srcH * scale));

                    using (Bitmap bmp = new Bitmap(dstW, dstH))
                    {
                        bmp.SetResolution(192f, 192f);
                        using (Graphics g = Graphics.FromImage(bmp))
                        {
                            g.Clear(Color.White);
                            g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.HighQuality;
                            g.InterpolationMode = System.Drawing.Drawing2D.InterpolationMode.HighQualityBicubic;
                            g.PixelOffsetMode = System.Drawing.Drawing2D.PixelOffsetMode.HighQuality;
                            g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
                            g.DrawImage(img, new Rectangle(0, 0, dstW, dstH));
                        }
                        using (MemoryStream outMs = new MemoryStream())
                        {
                            bmp.Save(outMs, System.Drawing.Imaging.ImageFormat.Png);
                            return "data:image/png;base64," + Convert.ToBase64String(outMs.ToArray());
                        }
                    }
                }
            }
            catch
            {
                return "";
            }
        }

        private static Dictionary<string, string> LoadRelationships(ZipArchive zip)
        {
            Dictionary<string, string> map = new Dictionary<string, string>(StringComparer.Ordinal);
            ZipArchiveEntry entry = zip.GetEntry("word/_rels/document.xml.rels");
            if (entry == null) return map;
            try
            {
                using (Stream s = entry.Open())
                {
                    XDocument x = XDocument.Load(s);
                    foreach (XElement el in x.Descendants(RelNs + "Relationship"))
                    {
                        XAttribute idAttr = el.Attribute("Id");
                        XAttribute targetAttr = el.Attribute("Target");
                        if (idAttr != null && targetAttr != null) map[idAttr.Value] = targetAttr.Value;
                    }
                }
            }
            catch { }
            return map;
        }

        private static Dictionary<string, bool> LoadOrderedNumIds(ZipArchive zip)
        {
            Dictionary<string, bool> result = new Dictionary<string, bool>(StringComparer.Ordinal);
            ZipArchiveEntry entry = zip.GetEntry("word/numbering.xml");
            if (entry == null) return result;
            try
            {
                using (Stream s = entry.Open())
                {
                    XDocument x = XDocument.Load(s);
                    Dictionary<string, bool> abstractOrdered = new Dictionary<string, bool>(StringComparer.Ordinal);
                    foreach (XElement ab in x.Descendants(W + "abstractNum"))
                    {
                        XAttribute idAttr = ab.Attribute(W + "abstractNumId");
                        if (idAttr == null) continue;
                        XElement lvl0 = ab.Elements(W + "lvl").FirstOrDefault();
                        if (lvl0 == null) continue;
                        XElement fmt = lvl0.Element(W + "numFmt");
                        string fmtVal = fmt != null && fmt.Attribute(W + "val") != null ? fmt.Attribute(W + "val").Value : "";
                        bool isOrd = !string.Equals(fmtVal, "bullet", StringComparison.OrdinalIgnoreCase) && !string.Equals(fmtVal, "none", StringComparison.OrdinalIgnoreCase);
                        abstractOrdered[idAttr.Value] = isOrd;
                    }
                    foreach (XElement num in x.Descendants(W + "num"))
                    {
                        XAttribute numIdAttr = num.Attribute(W + "numId");
                        XElement abRef = num.Element(W + "abstractNumId");
                        if (numIdAttr == null || abRef == null || abRef.Attribute(W + "val") == null) continue;
                        string abId = abRef.Attribute(W + "val").Value;
                        bool isOrd;
                        if (abstractOrdered.TryGetValue(abId, out isOrd)) result[numIdAttr.Value] = isOrd;
                    }
                }
            }
            catch { }
            return result;
        }

        private static bool IsToggleOn(XElement el)
        {
            if (el == null) return false;
            XAttribute val = el.Attribute(W + "val");
            if (val == null) return true;
            string v = val.Value.Trim().ToLowerInvariant();
            return !(v == "0" || v == "false" || v == "off");
        }

        private static bool IsValidHexColor(string hex)
        {
            if (string.IsNullOrEmpty(hex) || hex.Length != 6) return false;
            for (int i = 0; i < 6; i++)
            {
                char c = hex[i];
                bool ok = (c >= '0' && c <= '9') || (c >= 'a' && c <= 'f') || (c >= 'A' && c <= 'F');
                if (!ok) return false;
            }
            return true;
        }

        private static string MapWordHighlight(string name)
        {
            switch (name)
            {
                case "yellow": return "#fef08a";
                case "green": return "#bbf7d0";
                case "cyan": return "#a5f3fc";
                case "magenta": return "#f5d0fe";
                case "blue": return "#bfdbfe";
                case "red": return "#fecaca";
                case "lightgray": return "#e5e7eb";
                case "darkgray": return "#d1d5db";
                default: return "";
            }
        }

        private static string ConvertOmml(XElement el)
        {
            if (el == null) return "";
            StringBuilder sb = new StringBuilder();
            foreach (XElement child in el.Elements())
            {
                if (child.Name == M + "t") sb.Append(child.Value);
                else if (child.Name == M + "f")
                {
                    sb.Append("\\frac{").Append(ConvertOmml(child.Element(M + "num"))).Append("}{").Append(ConvertOmml(child.Element(M + "den"))).Append("}");
                }
                else if (child.Name == M + "sSup")
                {
                    sb.Append("{").Append(ConvertOmml(child.Element(M + "e"))).Append("}^{").Append(ConvertOmml(child.Element(M + "sup"))).Append("}");
                }
                else if (child.Name == M + "sSub")
                {
                    sb.Append("{").Append(ConvertOmml(child.Element(M + "e"))).Append("}_{").Append(ConvertOmml(child.Element(M + "sub"))).Append("}");
                }
                else if (child.Name == M + "sSubSup")
                {
                    sb.Append("{").Append(ConvertOmml(child.Element(M + "e"))).Append("}_{").Append(ConvertOmml(child.Element(M + "sub"))).Append("}^{").Append(ConvertOmml(child.Element(M + "sup"))).Append("}");
                }
                else if (child.Name == M + "rad")
                {
                    string deg = ConvertOmml(child.Element(M + "deg"));
                    string inner = ConvertOmml(child.Element(M + "e"));
                    if (!string.IsNullOrWhiteSpace(deg))
                        sb.Append("\\sqrt[").Append(deg).Append("]{").Append(inner).Append("}");
                    else
                        sb.Append("\\sqrt{").Append(inner).Append("}");
                }
                else if (child.Name == M + "nary")
                {
                    XElement naryPr = child.Element(M + "naryPr");
                    XElement chrEl = naryPr != null ? naryPr.Element(M + "chr") : null;
                    string sym = (chrEl != null && chrEl.Attribute(M + "val") != null) ? chrEl.Attribute(M + "val").Value : "∑";
                    string op = sym == "∫" ? "\\int" : (sym == "∏" ? "\\prod" : "\\sum");
                    string sub = ConvertOmml(child.Element(M + "sub"));
                    string sup = ConvertOmml(child.Element(M + "sup"));
                    sb.Append(op);
                    if (!string.IsNullOrWhiteSpace(sub)) sb.Append("_{").Append(sub).Append("}");
                    if (!string.IsNullOrWhiteSpace(sup)) sb.Append("^{").Append(sup).Append("}");
                    sb.Append(" ").Append(ConvertOmml(child.Element(M + "e")));
                }
                else if (child.Name == M + "d")
                {
                    sb.Append("\\left(").Append(ConvertOmml(child.Element(M + "e"))).Append("\\right)");
                }
                else
                {
                    sb.Append(ConvertOmml(child));
                }
            }
            return sb.ToString();
        }
    }
}
