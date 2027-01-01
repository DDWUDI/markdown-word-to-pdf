using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace MdToPdfApp
{
    public class HelpDialog : Form
    {
        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        [DllImport("uxtheme.dll", ExactSpelling = true, CharSet = CharSet.Unicode)]
        private static extern int SetWindowTheme(IntPtr hwnd, string pszSubAppName, string pszSubIdList);

        private readonly ThemePalette theme;
        private ListBox navList;
        private RichTextBox contentBox;
        private Label chapterHeaderLbl;
        private readonly List<HelpChapter> chapters = new List<HelpChapter>();

        private class HelpChapter
        {
            public string NavTitle;
            public string FullTitle;
            public Action<RichTextBox, Color, Color, Color, Color, Color> Render;
        }

        public HelpDialog(ThemePalette currentTheme)
        {
            theme = currentTheme ?? ThemePalette.CreateDark();
            BuildChapters();
            InitializeUi();
            if (navList.Items.Count > 0)
            {
                navList.SelectedIndex = 0;
            }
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

        private void ApplyScrollTheme(Control c)
        {
            if (c == null) return;
            Action apply = delegate
            {
                try { SetWindowTheme(c.Handle, theme.UseDarkChrome ? "DarkMode_Explorer" : "", null); } catch { }
            };
            if (c.IsHandleCreated) apply();
            else c.HandleCreated += delegate { apply(); };
        }

        private void InitializeUi()
        {
            this.Text = "使用教程 — Markdown / Word 转 PDF 工具";
            try { this.Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath); } catch { }
            this.Size = new Size(880, 640);
            this.MinimumSize = new Size(740, 520);
            this.StartPosition = FormStartPosition.CenterParent;
            this.Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Regular);
            this.BackColor = theme.BgMain;
            this.ForeColor = theme.TextMain;

            // Top header
            Panel header = new Panel();
            header.Dock = DockStyle.Top;
            header.Height = 58;
            header.BackColor = theme.BgHeader;
            header.Padding = new Padding(18, 10, 18, 8);

            Label title = new Label();
            title.Text = "使用教程与规则说明";
            title.ForeColor = theme.HeaderTitle;
            title.Font = new Font("Microsoft YaHei UI", 13f, FontStyle.Bold);
            title.AutoSize = true;
            title.Location = new Point(18, 8);

            Label sub = new Label();
            sub.Text = "面向新手的完整说明：使用环境、注意事项、排版底纹、Markdown 与 Word 规则及常见问题";
            sub.ForeColor = theme.HeaderSub;
            sub.Font = new Font("Microsoft YaHei UI", 8.5f, FontStyle.Regular);
            sub.AutoSize = true;
            sub.Location = new Point(20, 34);

            header.Controls.Add(title);
            header.Controls.Add(sub);

            // Bottom bar
            Panel bottom = new Panel();
            bottom.Dock = DockStyle.Bottom;
            bottom.Height = 52;
            bottom.BackColor = theme.BgPanel;
            bottom.Padding = new Padding(16, 9, 16, 9);

            DarkButton btnOpenCfg = new DarkButton();
            btnOpenCfg.Text = "打开配置目录";
            btnOpenCfg.Size = new Size(124, 34);
            btnOpenCfg.Dock = DockStyle.Left;
            btnOpenCfg.BackColor = theme.BtnSec;
            btnOpenCfg.ForeColor = theme.TextMain;
            btnOpenCfg.FlatStyle = FlatStyle.Flat;
            btnOpenCfg.FlatAppearance.BorderColor = theme.Border;
            btnOpenCfg.FlatAppearance.BorderSize = 1;
            btnOpenCfg.FlatAppearance.MouseOverBackColor = theme.BtnSecHover;
            btnOpenCfg.Cursor = Cursors.Hand;
            btnOpenCfg.Click += delegate { OpenConfigFolder(); };

            Label cfgHint = new Label();
            cfgHint.Text = "  所有自定义参数与规则都保存在 %APPDATA%\\MdToPdfApp 中，升级软件不会丢失";
            cfgHint.ForeColor = theme.TextMuted;
            cfgHint.Font = new Font("Microsoft YaHei UI", 8.3f, FontStyle.Regular);
            cfgHint.AutoSize = false;
            cfgHint.Dock = DockStyle.Fill;
            cfgHint.TextAlign = ContentAlignment.MiddleLeft;

            DarkButton btnClose = new DarkButton();
            btnClose.Text = "关闭";
            btnClose.Size = new Size(96, 34);
            btnClose.Dock = DockStyle.Right;
            btnClose.BackColor = theme.BtnPrimary;
            btnClose.ForeColor = Color.White;
            btnClose.FlatStyle = FlatStyle.Flat;
            btnClose.FlatAppearance.BorderSize = 0;
            btnClose.FlatAppearance.MouseOverBackColor = theme.BtnPrimaryHover;
            btnClose.Cursor = Cursors.Hand;
            btnClose.Click += delegate { this.Close(); };

            bottom.Controls.Add(cfgHint);
            bottom.Controls.Add(btnOpenCfg);
            bottom.Controls.Add(btnClose);

            // Body container
            Panel body = new Panel();
            body.Dock = DockStyle.Fill;
            body.BackColor = theme.BgMain;
            body.Padding = new Padding(12, 10, 12, 10);

            // Left sidebar
            Panel sidePanel = new Panel();
            sidePanel.Dock = DockStyle.Left;
            sidePanel.Width = 205;
            sidePanel.BackColor = theme.BgPanel;
            sidePanel.Padding = new Padding(6);

            Label navLbl = new Label();
            navLbl.Text = "目录";
            navLbl.ForeColor = theme.TextMuted;
            navLbl.Font = new Font("Microsoft YaHei UI", 8.5f, FontStyle.Bold);
            navLbl.Dock = DockStyle.Top;
            navLbl.Height = 24;
            navLbl.Padding = new Padding(6, 4, 0, 0);

            navList = new ListBox();
            navList.Dock = DockStyle.Fill;
            navList.BorderStyle = BorderStyle.None;
            navList.BackColor = theme.BgPanel;
            navList.ForeColor = theme.TextMain;
            navList.DrawMode = DrawMode.OwnerDrawFixed;
            navList.ItemHeight = 36;
            navList.IntegralHeight = false;
            navList.Font = new Font("Microsoft YaHei UI", 9.2f, FontStyle.Regular);
            navList.DrawItem += NavList_DrawItem;
            navList.SelectedIndexChanged += NavList_SelectedIndexChanged;
            ApplyScrollTheme(navList);

            foreach (HelpChapter ch in chapters)
            {
                navList.Items.Add(ch.NavTitle);
            }

            sidePanel.Controls.Add(navList);
            sidePanel.Controls.Add(navLbl);

            // Spacer
            Panel spacer = new Panel();
            spacer.Dock = DockStyle.Left;
            spacer.Width = 10;
            spacer.BackColor = theme.BgMain;

            // Right content card
            Panel rightPanel = new Panel();
            rightPanel.Dock = DockStyle.Fill;
            rightPanel.BackColor = theme.BgInput;
            rightPanel.Padding = new Padding(18, 12, 14, 12);

            chapterHeaderLbl = new Label();
            chapterHeaderLbl.Dock = DockStyle.Top;
            chapterHeaderLbl.Height = 34;
            chapterHeaderLbl.ForeColor = theme.TextMain;
            chapterHeaderLbl.Font = new Font("Microsoft YaHei UI", 12f, FontStyle.Bold);
            chapterHeaderLbl.TextAlign = ContentAlignment.MiddleLeft;

            Panel headerLine = new Panel();
            headerLine.Dock = DockStyle.Top;
            headerLine.Height = 1;
            headerLine.BackColor = theme.BorderSubtle;

            Panel topPad = new Panel();
            topPad.Dock = DockStyle.Top;
            topPad.Height = 8;
            topPad.BackColor = theme.BgInput;

            contentBox = new RichTextBox();
            contentBox.Dock = DockStyle.Fill;
            contentBox.ReadOnly = true;
            contentBox.BorderStyle = BorderStyle.None;
            contentBox.BackColor = theme.BgInput;
            contentBox.ForeColor = theme.TextMain;
            contentBox.Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Regular);
            contentBox.ScrollBars = RichTextBoxScrollBars.Vertical;
            contentBox.DetectUrls = true;
            contentBox.TabStop = false;
            contentBox.LinkClicked += delegate(object s, LinkClickedEventArgs e)
            {
                try { Process.Start(e.LinkText); } catch { }
            };
            ApplyScrollTheme(contentBox);

            rightPanel.Controls.Add(contentBox);
            rightPanel.Controls.Add(topPad);
            rightPanel.Controls.Add(headerLine);
            rightPanel.Controls.Add(chapterHeaderLbl);

            body.Controls.Add(rightPanel);
            body.Controls.Add(spacer);
            body.Controls.Add(sidePanel);

            this.Controls.Add(body);
            this.Controls.Add(header);
            this.Controls.Add(bottom);
        }

        private void NavList_DrawItem(object sender, DrawItemEventArgs e)
        {
            if (e.Index < 0 || e.Index >= navList.Items.Count) return;
            bool selected = (e.State & DrawItemState.Selected) == DrawItemState.Selected;
            Color bg = selected ? theme.BtnPrimary : theme.BgPanel;
            Color fg = selected ? Color.White : theme.TextMain;

            using (SolidBrush br = new SolidBrush(bg))
            {
                e.Graphics.FillRectangle(br, e.Bounds);
            }
            if (!selected)
            {
                using (Pen pen = new Pen(theme.BorderSubtle))
                {
                    e.Graphics.DrawLine(pen, e.Bounds.Left + 8, e.Bounds.Bottom - 1, e.Bounds.Right - 8, e.Bounds.Bottom - 1);
                }
            }
            Rectangle textRect = new Rectangle(e.Bounds.X + 12, e.Bounds.Y, e.Bounds.Width - 16, e.Bounds.Height);
            Font f = selected ? new Font(navList.Font, FontStyle.Bold) : navList.Font;
            TextRenderer.DrawText(e.Graphics, navList.Items[e.Index].ToString(), f, textRect, fg,
                TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis);
            if (selected) f.Dispose();
        }

        private void NavList_SelectedIndexChanged(object sender, EventArgs e)
        {
            int idx = navList.SelectedIndex;
            if (idx < 0 || idx >= chapters.Count) return;
            HelpChapter ch = chapters[idx];
            chapterHeaderLbl.Text = ch.FullTitle;

            Color headingCol = theme.UseDarkChrome ? Color.FromArgb(125, 180, 255) : Color.FromArgb(29, 78, 216);
            Color bodyCol = theme.TextMain;
            Color mutedCol = theme.TextMuted;
            Color tipCol = theme.UseDarkChrome ? Color.FromArgb(134, 216, 165) : Color.FromArgb(21, 128, 61);
            Color warnCol = theme.UseDarkChrome ? Color.FromArgb(251, 191, 108) : Color.FromArgb(180, 83, 9);

            contentBox.Clear();
            contentBox.SuspendLayout();
            try
            {
                ch.Render(contentBox, headingCol, bodyCol, mutedCol, tipCol, warnCol);
                contentBox.SelectionStart = 0;
                contentBox.ScrollToCaret();
            }
            finally
            {
                contentBox.ResumeLayout();
            }
        }

        private void OpenConfigFolder()
        {
            string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "MdToPdfApp");
            try
            {
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                Process.Start("explorer.exe", "\"" + dir + "\"");
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "无法打开配置目录：" + ex.Message, "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        // RichTextBox helpers (shared with RuleHelpDrawer)
        internal static void AddSection(RichTextBox rtb, string title, Color headingCol)
        {
            if (rtb.TextLength > 0) AddText(rtb, "\n", headingCol, 6f, false);
            AddText(rtb, "▍ " + title + "\n", headingCol, 10.5f, true);
        }

        internal static void AddPara(RichTextBox rtb, string text, Color bodyCol)
        {
            AddText(rtb, text + "\n", bodyCol, 9.5f, false);
        }

        internal static void AddBullet(RichTextBox rtb, string boldPrefix, string text, Color bodyCol, Color boldCol)
        {
            AddText(rtb, "  • ", boldCol, 9.5f, true);
            if (!string.IsNullOrEmpty(boldPrefix))
                AddText(rtb, boldPrefix, boldCol, 9.5f, true);
            AddText(rtb, text + "\n", bodyCol, 9.5f, false);
        }

        internal static void AddTip(RichTextBox rtb, string label, string text, Color tipCol, Color bodyCol)
        {
            AddText(rtb, "  [" + label + "] ", tipCol, 9.2f, true);
            AddText(rtb, text + "\n", bodyCol, 9.2f, false);
        }

        internal static void AddCode(RichTextBox rtb, string code, Color mutedCol)
        {
            AddText(rtb, "    " + code + "\n", mutedCol, 9.0f, false);
        }

        internal static void AddText(RichTextBox rtb, string text, Color col, float sizePt, bool bold)
        {
            int start = rtb.TextLength;
            rtb.AppendText(text);
            rtb.Select(start, text.Length);
            rtb.SelectionColor = col;
            rtb.SelectionFont = new Font("Microsoft YaHei UI", sizePt, bold ? FontStyle.Bold : FontStyle.Regular);
            rtb.Select(rtb.TextLength, 0);
        }

        private void BuildChapters()
        {
            // 1. 快速上手
            chapters.Add(new HelpChapter
            {
                NavTitle = "1. 快速上手",
                FullTitle = "1. 快速上手（3 步把文件转成 PDF）",
                Render = delegate(RichTextBox rtb, Color h, Color b, Color m, Color tip, Color warn)
                {
                    AddSection(rtb, "基本操作流程", h);
                    AddBullet(rtb, "第 1 步 · 添加文件：", "点击「选择文件 (MD/Word)」选择一个或多个 .md / .docx / .doc 文件，或点击「选择文件夹」一次性导入整个文件夹。最省事的方法是直接把文件或文件夹用鼠标拖进窗口中间的列表区。", b, h);
                    AddBullet(rtb, "第 2 步 ·（可选）调整参数：", "默认参数已经适合大多数真题、讲义和笔记，直接转换即可。如需改字号、边距、底纹或识别规则，可在「排版参数」面板里修改，改完会自动记住，下次打开依然有效。", b, h);
                    AddBullet(rtb, "第 3 步 · 开始转换：", "点击右上角蓝色的「开始转换」按钮，等待底部进度条走完。转换好的 PDF 会自动保存在原文件所在的同一个文件夹里，文件名与原文件相同（后缀改为 .pdf）。", b, h);

                    AddSection(rtb, "主界面按钮与选项", h);
                    AddBullet(rtb, "清空列表：", "清空待转换列表，不会删除电脑里的原文件。", b, b);
                    AddBullet(rtb, "打开输出目录：", "添加文件或转换完成后亮起，点击直接打开保存 PDF 的文件夹。", b, b);
                    AddBullet(rtb, "覆盖已存在的同名 PDF：", "勾选后，如果同目录已有同名 PDF 会直接替换；取消勾选则会跳过已有 PDF，避免重复转换。", b, b);
                    AddBullet(rtb, "转换完成后打开目录：", "批量转换结束后自动弹出文件夹窗口。", b, b);
                    AddBullet(rtb, "并发线程：", "同时转换几个文件，默认为 4。电脑配置一般或文件很大时可改成 1~2；电脑性能好可保持 4。", b, b);
                    AddBullet(rtb, "右上角「皮肤」：", "支持即时切换三种界面外观：石墨深色、经典浅色 (V8)、柔和雾灰，切换后会自动记忆。", b, b);

                    AddSection(rtb, "小技巧", h);
                    AddTip(rtb, "推荐", "你也可以直接把 .md / .docx 文件拖到本软件的 .exe 图标上松开，程序会自动打开并立刻开始转换。", tip, b);
                    AddTip(rtb, "推荐", "底部的「转换日志」会实时记录每个文件的耗时、成功或失败原因，遇到问题先看日志最直观。", tip, b);
                }
            });

            // 2. 使用环境
            chapters.Add(new HelpChapter
            {
                NavTitle = "2. 使用环境",
                FullTitle = "2. 使用环境与电脑要求",
                Render = delegate(RichTextBox rtb, Color h, Color b, Color m, Color tip, Color warn)
                {
                    AddSection(rtb, "系统要求", h);
                    AddBullet(rtb, "操作系统：", "Windows 10 / Windows 11（64 位）。系统自带所需运行组件，无需安装 Python、Node.js 或任何额外插件。", b, b);
                    AddBullet(rtb, "单文件绿色软件：", "本软件是一个独立的 .exe 文件，源码和图标都已编译在里面。复制到另一台 Windows 电脑时，只需要复制这一个 .exe 文件即可，双击直接运行。", b, b);

                    AddSection(rtb, "转换 PDF 需要的浏览器内核", h);
                    AddPara(rtb, "Markdown 转 PDF 以及 Word 的「统一重排模式」，会借用电脑里自带的浏览器在后台无界面排版并导出高清 PDF。", b);
                    AddBullet(rtb, "默认内核：", "Windows 10/11 系统通常自带 Microsoft Edge，无需任何操作即可直接用。", b, tip);
                    AddBullet(rtb, "备选内核：", "如果对方电脑精简或卸载了 Edge，软件会自动查找电脑里是否安装了 Google Chrome。只要 Edge 或 Chrome 二选一存在即可正常转换。", b, b);
                    AddTip(rtb, "注意", "如果两者都没有，日志会提示找不到浏览器，此时只需安装一个 Edge 或 Chrome 浏览器即可。", warn, b);

                    AddSection(rtb, "Word 转换的额外环境说明", h);
                    AddBullet(rtb, "统一重排模式：", "不需要安装 Microsoft Office，只要有 Edge/Chrome 即可转换 .docx 文件。", b, b);
                    AddBullet(rtb, "原样保真模式（推荐用于复杂真题卷）：", "会优先调用电脑里安装的 Microsoft Word、WPS Office 或 LibreOffice 直接导出 PDF，排版、页眉页脚、图片和 MathType 公式 100% 还原原稿，且速度通常比统一重排更快。", b, tip);
                    AddBullet(rtb, "老式 .doc 文件：", "同样需要电脑安装了 Microsoft Word、WPS Office 或 LibreOffice 才能读取和转换。", b, b);

                    AddSection(rtb, "网络环境说明", h);
                    AddBullet(rtb, "普通文字与表格：", "完全离线即可转换，不需要联网。", b, b);
                    AddBullet(rtb, "Markdown 数学公式：", "包含 LaTeX 公式（如 $x^2$、\\frac{a}{b}）的文件在转换时会联网加载 KaTeX 数学排版组件，建议转换时保持联网以获得最清晰的公式效果。", b, warn);

                    AddSection(rtb, "配置文件保存位置", h);
                    AddPara(rtb, "软件不会在 .exe 旁边生成杂乱的配置文件，所有个人设置都集中保存在：", b);
                    AddCode(rtb, "%APPDATA%\\MdToPdfApp\\", m);
                    AddBullet(rtb, "settings.ini：", "排版参数与界面皮肤", b, b);
                    AddBullet(rtb, "shading_rules.tsv：", "底纹颜色、多级标题底纹、关键字规则、自定义分页符", b, b);
                    AddBullet(rtb, "md_options.ini / md_heading_rules.tsv：", "Markdown 规则预设与多级标题识别规则", b, b);
                    AddBullet(rtb, "word_options.ini：", "Word 转换模式与识别规则", b, b);
                    AddTip(rtb, "提示", "点击本窗口左下角的「打开配置目录」即可直接进入该文件夹。", tip, b);
                }
            });

            // 3. 注意事项
            chapters.Add(new HelpChapter
            {
                NavTitle = "3. 注意事项",
                FullTitle = "3. 使用前必看的注意事项",
                Render = delegate(RichTextBox rtb, Color h, Color b, Color m, Color tip, Color warn)
                {
                    AddSection(rtb, "文件与覆盖安全", h);
                    AddBullet(rtb, "避免覆盖心血文档：", "如果目标文件夹里已经有一个你自己手动排版好的同名 PDF，请先取消勾选「覆盖已存在的同名 PDF」，或者把源文件单独复制一份到新文件夹再转换。", b, warn);
                    AddBullet(rtb, "文件被占用会失败：", "如果某个同名 PDF 正在用 PDF 阅读器或浏览器打开着，Windows 会锁住它导致写入失败。转换前请先关闭正在预览的同名 PDF，以及正在编辑的 Word 文档。", b, warn);
                    AddBullet(rtb, "临时文件自动跳过：", "Word 打开时会自动生成 ~$ 开头的隐藏临时文件，软件会自动忽略，不用担心报错。", b, b);

                    AddSection(rtb, "公式与排版注意点", h);
                    AddBullet(rtb, "联网渲染公式：", "如果转换后的 PDF 里公式变成了纯英文代码（例如 \\frac{1}{2}），请检查电脑是否能正常联网，或是否开启了拦截外网脚本的代理/防火墙。", b, warn);
                    AddBullet(rtb, "超长公式不要缩太小：", "「超长公式最小缩放(%)」默认 35%。如果个别超长公式还是显得偏小，可以适当调高，或者在原 Markdown 里把长公式拆成两行。", b, b);
                    AddBullet(rtb, "公式上下略微被裁切：", "软件已自动给分式/矩阵增加了上下留白；如仍偶发裁切，可适当调大「行间距」（例如 1.70~1.80）。", b, b);

                    AddSection(rtb, "Word 文档特别提醒", h);
                    AddBullet(rtb, "复杂公式 / MathType 图片公式：", "很多老真题 Word 的公式是用 MathType 或图片插进去的，在「统一重排模式」下可能耗时较长或显示异常（例如出现方框/乱码）。遇到这种文件，请直接点「Word规则...」切换到「原样保真模式」。", b, warn);
                    AddBullet(rtb, "先保真、后重排：", "如果一份 Word 只是想快速转成 PDF 打印，用「原样保真模式」又快又准；只有你想统一改字号、统一加底纹分页时，才建议用「统一重排模式」。", b, tip);

                    AddSection(rtb, "其他常见问题提醒", h);
                    AddBullet(rtb, "首次运行或转换大文件稍慢：", "单文件转 PDF 一般 2~10 秒；如果文档图片很多或页数超过百页，请耐心等待进度条，期间不要强制关闭窗口。", b, b);
                    AddBullet(rtb, "杀毒软件误报 / SmartScreen 提示：", "因为这是自制绿色工具、没有购买商业数字签名，Windows 或杀毒软件首次打开时可能会提示「未知发布者」。点击「更多信息」→「仍要运行」即可，不会影响系统安全。", b, b);
                    AddBullet(rtb, "本地图片路径与大小：", "Markdown 里引用本地图片时，图片必须真实存在且和文档保持相对位置关系；如果觉得图片太大，可在「MD规则...」里调整「图片最大宽度(%)」（默认 80%，只缩小大图、不拉宽小图）和「图片居中显示」。Word 重排模式则会自动按 Word 原文档里的实际尺寸显示。", b, b);
                }
            });

            // 4. 排版、底纹与分页
            chapters.Add(new HelpChapter
            {
                NavTitle = "4. 排版与底纹规则",
                FullTitle = "4. 排版参数、底纹与自定义分页符",
                Render = delegate(RichTextBox rtb, Color h, Color b, Color m, Color tip, Color warn)
                {
                    AddSection(rtb, "主界面「排版参数」说明", h);
                    AddBullet(rtb, "正文字号(pt)：", "正文的基础字号，默认 9.0pt（适合打印紧凑的真题与复习资料）。平时看电子版觉得小可以改成 10.5~11.0pt。", b, b);
                    AddBullet(rtb, "表格字号(pt)：", "表格内文字的字号，默认 8.0~9.0pt。表格列数多时适当调小更不容易挤成一团。", b, b);
                    AddBullet(rtb, "行间距：", "行与行之间的倍数，默认 1.65。觉得拥挤改 1.75，想省纸改 1.45。", b, b);
                    AddBullet(rtb, "上下/左右边距(mm)：", "页面四周留白，默认上下 16mm、左右 15mm。", b, b);
                    AddBullet(rtb, "纸张：", "支持 A4、A5、B5、Letter，日常打印选 A4。", b, b);
                    AddBullet(rtb, "超长公式最小缩放(%)：", "遇到一行放不下的超长公式时，会自动等比缩小到不超出纸张宽度，但不会小于这个百分比，防止缩成蚂蚁字。", b, b);
                    AddBullet(rtb, "表格短列紧凑：", "开启后，像「维度 / 优点 / 缺点 / 序号」这种内容很短的列会自动收窄，把更多宽度留给文字多的列。", b, tip);
                    AddBullet(rtb, "恢复默认：", "一键把以上排版参数改回推荐默认值（不会误删你的底纹和关键字规则）。", b, b);

                    AddSection(rtb, "点击「底纹与分页...」可以设置什么", h);
                    AddBullet(rtb, "自动识别标题层级（默认开启，强烈推荐）：", "软件会自动扫描整篇文章里出现的「最高级原生标题」（例如 # 或 Word 大纲级别；没有 #、从 ### 开始就认 H3），将其自动居中显示并加下划线（无底纹），次一级标题自动加底纹。同时开启了「多级标题识别规则」时，纯文本被规则识别出来的标题（如「一、选择题」）不会抢占居中位置，会按左对齐底纹显示；只有全文没有任何原生 # 标题时，才以规则标题的最高级作为居中标题。", b, tip);
                    AddBullet(rtb, "强制升级到一级 (H1) 显示（可选）：", "勾选后，如果转换时发现文章最高级标题不是 H1（例如从 ### 开始），会自动把原生标题整体上移升级（如 H3→H1、H4→H2），用真正的一级大标题字号与样式展示；规则识别出的纯文本题型标题（data-h-src=\"rule\"）不会被误抬升到 H1。如果全文没有任何原生 # 标题，则按规则标题的最高级升级到 H1。", b, tip);
                    AddBullet(rtb, "一级标题 (H1) 前强制分页（可选）：", "勾选后，无论是原生 # 一级标题还是经上一项「强制升级」得到的 H1，都会在标题前自动另起一页（自动跳过文档第一个 H1，防止首页空白；若已有分页符也不会重复分页）。非常适合一份文件里含多个年份真题或章节的合并文档。", b, tip);
                    AddBullet(rtb, "标题底纹开关（H1 ~ H6）：", "如果你想手动指定哪几级标题加底纹，可以取消自动识别，或单独勾选一级~六级标题底纹。底纹背景色和左侧边框色都可以自由点选。", b, b);
                    AddBullet(rtb, "块级底纹：", "支持单独开关「引用块 (>)」、「代码块」、「表格表头」以及「加粗小标题」的底纹与配色。", b, b);
                    AddBullet(rtb, "自定义关键字底纹：", "可以为特定词语自动加高亮背景或左侧色条，例如：", b, b);
                    AddCode(rtb, "答案、参考答案、【答案】、【解析】、考点、重点、易错点", m);
                    AddPara(rtb, "点击「新增」/「编辑」可以设置关键字、文字色、底纹色、左侧色条以及 3 种作用模式：① 关键字着色（仅标红/高亮词语本身）；② 整段底纹（段落以关键字开头时整段加底纹）；③ 整行着色（只要这一行包含关键字就整行着色）。不需要的规则取消勾选即可停用，或点「复制」快速克隆一条再改关键字。", b);

                    AddSection(rtb, "自定义分页符（想在哪换页就在哪换页）", h);
                    AddPara(rtb, "在「底纹与分页...」里找到分页符设置，填入你想用来强制换页的符号或标记，软件遇到它就会在 PDF 里自动另起一页。常见写法示例：", b);
                    AddCode(rtb, "---page---    或    <div style=\"page-break-after: always;\"></div>", m);
                    AddCode(rtb, "[pagebreak]   或    \\newpage", m);
                    AddTip(rtb, "注意", "多行或带尖括号的 HTML 分页符（如 <div style=\"page-break-after: always;\"></div>）软件已专门兼容，填入时请保证和文档里的文字一致（多出的空格会自动兼容）。", tip, b);
                }
            });

            // 5. Markdown 规则
            chapters.Add(new HelpChapter
            {
                NavTitle = "5. Markdown 规则",
                FullTitle = "5. Markdown 识别规则（MD规则...）",
                Render = delegate(RichTextBox rtb, Color h, Color b, Color m, Color tip, Color warn)
                {
                    AddSection(rtb, "为什么需要 MD 规则？", h);
                    AddPara(rtb, "不同来源的 Markdown 文件写法差别很大：有的是考研真题/讲义，有的是 Obsidian 笔记，有的是 GitHub 文档，有的是学术论文。点击主界面「MD规则...」可以按你的文件类型一键切换最合适的解析方式。", b);

                    AddSection(rtb, "4 套一键场景预设", h);
                    AddBullet(rtb, "真题 / 讲义（默认）：", "针对试卷、答案解析优化，自动识别纯文本/加粗章节标题（如「一、选择题」「（一）」「【考点】」），支持 <br> 换行、公式和自定义底纹分页。", b, tip);
                    AddBullet(rtb, "Obsidian 笔记：", "兼容双链 [[笔记名]]、嵌入图片 ![[pic.png]]、高亮 ==文字==、Callout 提示框（> [!NOTE]）、YAML 文件头卡片、标签与脚注。", b, b);
                    AddBullet(rtb, "GitHub 标准文档 (GFM)：", "贴近 GitHub / Typora 标准，支持任务清单（- [x]）、删除线、表格、围栏代码块和自动链接，关闭激进的中文标题猜测以免误伤正文。", b, b);
                    AddBullet(rtb, "学术论文 / 报告：", "强化多级数字编号（1.1 / 1.1.1）、图表题注、脚注以及 \\(...\\) / \\[...\\] 形式公式。", b, b);

                    AddSection(rtb, "一键预检功能", h);
                    AddPara(rtb, "如果列表中已经添加了 .md 文件，打开「MD规则...」后点击「预检」，软件会自动扫描该文件并告诉你里面检测到了哪些语法（例如 YAML 头、Callout、公式、本地图片、纯文本标题数量），方便你决定开哪些开关。", b);

                    AddSection(rtb, "多级标题识别规则与层级偏移", h);
                    AddPara(rtb, "很多资料不是用 # 号写标题的，而是直接写「第一章」「一、」「（一）」「1、」「1.1」甚至加粗的 **一、名词解释**。在「MD规则...」里可以进入「多级标题规则...」自定义：", b);
                    AddBullet(rtb, "启用自定义标题规则：", "勾选后，软件会按从上到下的顺序用规则匹配普通行或加粗行，自动把它识别为 H1~H6 标题。", b, b);
                    AddBullet(rtb, "规则优先级：", "越靠上的规则越先匹配；可以自由新增、编辑、删除或调整启用状态。例如可以把「【考点】」放前面避免被普通规则吃掉。", b, b);
                    AddBullet(rtb, "标题层级偏移（-2 ~ +2）：", "如果识别出来的标题整体偏大一级或偏小一级，只需把偏移设为 +1（整体降一级，如 H1 变 H2）或 -1（整体升一级），不用逐条改规则！", b, tip);

                    AddSection(rtb, "配合自动标题层级底纹", h);
                    AddPara(rtb, "当「MD规则」把「一、选择题」识别成标题后，再配合「底纹与分页...」里的「自动识别最高级居中，次一级底纹」：如果文档里已经有原生 # 标题（如 ### 2024年真题），原生最高级标题会居中显示，规则识别出的题型标题（如「一、选择题」）不会误居中，而是自动按左对齐底纹显示；若文档完全没有 # 标题，才会以规则标题的最高级居中。", b);
                }
            });

            // 6. Word 规则
            chapters.Add(new HelpChapter
            {
                NavTitle = "6. Word 规则",
                FullTitle = "6. Word 转换规则（Word规则...）",
                Render = delegate(RichTextBox rtb, Color h, Color b, Color m, Color tip, Color warn)
                {
                    AddSection(rtb, "双轨转换引擎（最重要！）", h);
                    AddPara(rtb, "点击主界面「Word规则...」，最核心的选择是切换下面两种模式：", b);
                    AddBullet(rtb, "原样保真模式（推荐优先使用）：", "调用电脑里的 Microsoft Word、WPS Office 或 LibreOffice 直接另存为 PDF。优点：速度极快（通常几秒钟），MathType 图片公式、复杂表格、页眉页脚、目录 100% 忠实还原原稿，不会出现公式变方框。缺点：不会套用本软件的自定义字号和底纹规则。", b, tip);
                    AddBullet(rtb, "统一重排模式：", "由本软件独立解析 .docx 内部结构，再套用统一的字号、边距、底纹和分页规则重新排版导出。优点：不需要装 Office，可以把五花八门的 Word 统一成一样的印刷风格。缺点：对极少数旧版图片公式/复杂文本框兼容度不如保真模式，且超大文档耗时更久。", b, b);

                    AddSection(rtb, "4 套 Word 场景预设（重排模式专用）", h);
                    AddPara(rtb, "在统一重排模式下，可以根据文档特点选择预设：", b);
                    AddBullet(rtb, "通用文档 / 讲义：", "平衡识别 Word 自带标题样式、字号变化和加粗行。", b, b);
                    AddBullet(rtb, "真题 / 试卷：", "专门加强「年份 + 真题」「一、选择题」「（一）」以及「A./B./C./D.」选项排版和「【答案】【解析】」识别。", b, b);
                    AddBullet(rtb, "严格大纲模式：", "只认 Word 里正规设置的「标题 1 / 标题 2...」样式，避免把普通加粗句子误判成标题。", b, b);
                    AddBullet(rtb, "纯文字快速模式：", "尽量保留原始段落，少做额外格式猜测，适合文字稿或小说。", b, b);

                    AddSection(rtb, "预检与预览", h);
                    AddPara(rtb, "列表里有 .docx 文件时，在「Word规则...」里可以点「预检」查看该 Word 使用了哪些标题方式（大纲级别、样式名、字号/加粗、中文序号）以及是否含有大量图片/公式。如果你发现某个文档公式特别多，建议直接切回「原样保真模式」。", b);

                    AddSection(rtb, "老式 .doc 文件说明", h);
                    AddPara(rtb, "后缀为 .doc（Office 97-2003 老格式）的文件无法直接被重排引擎解析，软件会自动尝试通过本机 Microsoft Word 或 LibreOffice 转换成 PDF（或转为临时 .docx）。只要电脑装了 Word 或 WPS/LibreOffice 的兼容组件，通常都能正常处理。", b);
                }
            });

            // 7. 常见问题 FAQ
            chapters.Add(new HelpChapter
            {
                NavTitle = "7. 常见问题 FAQ",
                FullTitle = "7. 常见问题解答（FAQ）",
                Render = delegate(RichTextBox rtb, Color h, Color b, Color m, Color tip, Color warn)
                {
                    AddSection(rtb, "Q1：转换后 PDF 里的公式变成了英文代码怎么办？", h);
                    AddPara(rtb, "A：Markdown 公式需要联网加载 KaTeX 渲染组件。请确认：① 电脑已联网；② 文档里的公式符号成对出现（行内用 $...$，独立块用 $$...$$，或 \\(...\\) / \\[...\\]）；③ 转换日志里没有提示网络超时。检查后再点一次转换即可。", b);

                    AddSection(rtb, "Q2：为什么我设置了分页符，但转换时没有分页？", h);
                    AddPara(rtb, "A：请依次检查：① 分页符是否单独占一行；② 「底纹与分页...」里填写的分页符文本是否和原文档完全一致（例如 <div style=\"page-break-after: always;\"></div> 不能漏掉引号或分号）；③ 确认该分页规则前面的勾已经打上并点击了「确定/保存」。", b);

                    AddSection(rtb, "Q3：Word 转 PDF 后公式变成方框/乱码，或转换特别慢？", h);
                    AddPara(rtb, "A：这通常是因为 Word 文档里混用了 MathType / 老式图片公式或大量嵌入对象。请打开「Word规则...」，把引擎切换为「原样保真模式」再转，不仅显示正常，速度通常也会快好几倍。", b);

                    AddSection(rtb, "Q4：我把软件发给朋友或复制到另一台电脑，需要把源码一起复制吗？", h);
                    AddPara(rtb, "A：不需要！源码和图标都已经打包进单个 .exe 文件里了，只复制这一个 .exe 就行，对方电脑只要是 Windows 10/11 且有 Edge 或 Chrome 就能直接打开使用。", b);

                    AddSection(rtb, "Q5：我改乱了各种规则，怎么恢复到最初状态？", h);
                    AddPara(rtb, "A：主界面点「恢复默认」可以重置字号、边距等排版参数；各个规则窗口里也有对应的默认/重置按钮。如果想彻底清空所有自定义规则重新开始，只需点本窗口左下角「打开配置目录」，关闭主软件后删除该文件夹里的对应文件，再重新打开软件即可自动重建默认值。", b);

                    AddSection(rtb, "Q6：提示「找不到 Edge 或 Chrome 浏览器」怎么办？", h);
                    AddPara(rtb, "A：Markdown 转 PDF 需要借用 Edge 或 Chrome 的排版引擎。请到微软官网安装 Microsoft Edge，或安装 Google Chrome，安装完成后不用重启电脑，直接重新点「开始转换」即可。", b);

                    AddSection(rtb, "Q7：批量转换几十个文件，中途有一个失败了会影响其他文件吗？", h);
                    AddPara(rtb, "A：不会。单个文件出错只会在底部日志里记录错误原因，其余文件会继续正常转换。转换结束后查看日志里的失败项，针对性处理后重转即可。", b);
                }
            });
        }
    }

    /// <summary>
    /// Collapsible right-side tutorial drawer attached to any rule-settings dialog.
    /// </summary>
    public static class RuleHelpDrawer
    {
        [DllImport("uxtheme.dll", ExactSpelling = true, CharSet = CharSet.Unicode)]
        private static extern int SetWindowTheme(IntPtr hwnd, string pszSubAppName, string pszSubIdList);

        public static DarkButton Attach(Form form, ThemePalette theme, string helpKey)
        {
            return Attach(form, theme, helpKey, 350);
        }

        public static DarkButton Attach(Form form, ThemePalette theme, string helpKey, int drawerWidth)
        {
            ThemePalette t = theme ?? ThemePalette.CreateDark();
            bool isExpanded = false;
            int baseMinWidth = form.MinimumSize.Width;

            // Side drawer panel (docked right; SendToBack ensures it reserves full height)
            Panel drawer = new Panel();
            drawer.Dock = DockStyle.Right;
            drawer.Width = drawerWidth;
            drawer.Visible = false;
            drawer.BackColor = t.BgInput;

            Panel leftBorder = new Panel();
            leftBorder.Dock = DockStyle.Left;
            leftBorder.Width = 1;
            leftBorder.BackColor = t.Border;

            Panel dHeader = new Panel();
            dHeader.Dock = DockStyle.Top;
            dHeader.Height = 40;
            dHeader.BackColor = t.BgHeader;
            dHeader.Padding = new Padding(12, 0, 6, 0);

            Label dTitle = new Label();
            dTitle.Text = GetTitle(helpKey);
            dTitle.Dock = DockStyle.Fill;
            dTitle.ForeColor = t.HeaderTitle;
            dTitle.Font = new Font("Microsoft YaHei UI", 9.5f, FontStyle.Bold);
            dTitle.TextAlign = ContentAlignment.MiddleLeft;

            DarkButton btnHide = new DarkButton();
            btnHide.Text = "×";
            btnHide.Dock = DockStyle.Right;
            btnHide.Width = 30;
            btnHide.BackColor = t.BgHeader;
            btnHide.ForeColor = t.HeaderSub;
            btnHide.FlatStyle = FlatStyle.Flat;
            btnHide.FlatAppearance.BorderSize = 0;
            btnHide.FlatAppearance.MouseOverBackColor = t.BtnSecHover;
            btnHide.Font = new Font("Microsoft YaHei UI", 11f, FontStyle.Regular);
            btnHide.Cursor = Cursors.Hand;

            dHeader.Controls.Add(dTitle);
            dHeader.Controls.Add(btnHide);

            Panel pad = new Panel();
            pad.Dock = DockStyle.Fill;
            pad.BackColor = t.BgInput;
            pad.Padding = new Padding(12, 10, 10, 10);

            RichTextBox rtb = new RichTextBox();
            rtb.Dock = DockStyle.Fill;
            rtb.ReadOnly = true;
            rtb.BorderStyle = BorderStyle.None;
            rtb.BackColor = t.BgInput;
            rtb.ForeColor = t.TextMain;
            rtb.Font = new Font("Microsoft YaHei UI", 9.0f, FontStyle.Regular);
            rtb.ScrollBars = RichTextBoxScrollBars.Vertical;
            rtb.TabStop = false;
            Action applyScroll = delegate
            {
                try { SetWindowTheme(rtb.Handle, t.UseDarkChrome ? "DarkMode_Explorer" : "", null); } catch { }
            };
            if (rtb.IsHandleCreated) applyScroll();
            else rtb.HandleCreated += delegate { applyScroll(); };

            RenderContent(rtb, helpKey, t);
            rtb.SelectionStart = 0;
            rtb.ScrollToCaret();

            pad.Controls.Add(rtb);
            drawer.Controls.Add(pad);
            drawer.Controls.Add(dHeader);
            drawer.Controls.Add(leftBorder);

            form.Controls.Add(drawer);
            drawer.SendToBack();

            // Toggle button returned to the caller to place in its toolbar/footer
            DarkButton btnToggle = new DarkButton();
            btnToggle.Text = "设置教程 ▸";
            btnToggle.Size = new Size(94, 30);
            btnToggle.BackColor = t.BtnSec;
            btnToggle.ForeColor = t.TextMain;
            btnToggle.FlatStyle = FlatStyle.Flat;
            btnToggle.FlatAppearance.BorderColor = t.Border;
            btnToggle.FlatAppearance.BorderSize = 1;
            btnToggle.FlatAppearance.MouseOverBackColor = t.BtnSecHover;
            btnToggle.Font = new Font("Microsoft YaHei UI", 8.8f, FontStyle.Regular);
            btnToggle.Cursor = Cursors.Hand;
            btnToggle.Margin = new Padding(0, 0, 10, 0);

            Action toggle = delegate
            {
                if (!isExpanded)
                {
                    isExpanded = true;
                    Screen scr = Screen.FromControl(form);
                    Rectangle work = scr.WorkingArea;
                    int targetW = Math.Min(work.Width - 24, form.Width + drawerWidth);
                    drawer.SendToBack();
                    drawer.Visible = true;
                    form.Width = targetW;
                    if (form.Right > work.Right - 10)
                    {
                        form.Left = Math.Max(work.Left + 10, work.Right - 10 - form.Width);
                    }
                    btnToggle.Text = "收起教程 ◂";
                    btnToggle.BackColor = t.BtnPrimary;
                    btnToggle.ForeColor = Color.White;
                    btnToggle.FlatAppearance.BorderSize = 0;
                    btnToggle.FlatAppearance.MouseOverBackColor = t.BtnPrimaryHover;
                }
                else
                {
                    isExpanded = false;
                    drawer.Visible = false;
                    form.Width = Math.Max(baseMinWidth, form.Width - drawerWidth);
                    btnToggle.Text = "设置教程 ▸";
                    btnToggle.BackColor = t.BtnSec;
                    btnToggle.ForeColor = t.TextMain;
                    btnToggle.FlatAppearance.BorderColor = t.Border;
                    btnToggle.FlatAppearance.BorderSize = 1;
                    btnToggle.FlatAppearance.MouseOverBackColor = t.BtnSecHover;
                }
            };

            btnToggle.Click += delegate { toggle(); };
            btnHide.Click += delegate { if (isExpanded) toggle(); };

            return btnToggle;
        }

        private static string GetTitle(string key)
        {
            if (key == "shading") return "📖 底纹与分页设置教程";
            if (key == "md") return "📖 Markdown 规则设置教程";
            if (key == "md_heading") return "📖 多级标题规则设置教程";
            if (key == "word") return "📖 Word 规则设置教程";
            return "📖 设置教程";
        }

        private static void RenderContent(RichTextBox rtb, string key, ThemePalette t)
        {
            Color h = t.UseDarkChrome ? Color.FromArgb(125, 180, 255) : Color.FromArgb(29, 78, 216);
            Color b = t.TextMain;
            Color m = t.TextMuted;
            Color tip = t.UseDarkChrome ? Color.FromArgb(134, 216, 165) : Color.FromArgb(21, 128, 61);
            Color warn = t.UseDarkChrome ? Color.FromArgb(251, 191, 108) : Color.FromArgb(180, 83, 9);

            if (key == "shading")
            {
                HelpDialog.AddSection(rtb, "自动标题层级（最推荐）", h);
                HelpDialog.AddPara(rtb, "勾选「自动识别最高级标题居中，次一级标题开始设置底纹」后，软件会优先按原生标题（# 或 Word 大纲）判断最高级：", b);
                HelpDialog.AddBullet(rtb, "举例 1：", "文章有 # 和 ## → # 居中加下划线（无底纹），## 加底纹。", b, tip);
                HelpDialog.AddBullet(rtb, "举例 2：", "文章没有 #、从 ### 开始 → ### 居中加下划线；若规则把「一、选择题」识别为 H2，它不会抢占居中，而是自动按左对齐底纹显示。", b, tip);
                HelpDialog.AddBullet(rtb, "举例 3：", "全文没有任何 # 原生标题（纯文本）→ 以规则识别出的最高级标题居中，次一级加底纹。", b, b);
                HelpDialog.AddBullet(rtb, "强制升级到一级 (H1)：", "可选勾选。如果文章最高级标题不是 H1（如从 ### 开始），会自动整体上移到 H1（H3→H1、H4→H2），用真正的一级标题字号显示；规则识别的题型标题不会被误升到 H1。", b, tip);
                HelpDialog.AddBullet(rtb, "H1 前强制分页：", "可选勾选。无论是原生 H1 还是强制升级后的 H1，都会自动在其前方换页（跳过文首第一个 H1，避免空白首页）。", b, tip);
                HelpDialog.AddTip(rtb, "提示", "该功能同时适用于 Markdown 和 Word（重排模式），原生标题与规则标题不会冲突。", tip, b);

                HelpDialog.AddSection(rtb, "H1~H6 与其他元素底纹", h);
                HelpDialog.AddBullet(rtb, "标题底纹 (H1~H6)：", "可单独勾选某一级标题加底纹。如果只想手动控制，可先取消上面的「自动识别」。", b, b);
                HelpDialog.AddBullet(rtb, "引用块 (>)：", "控制 Markdown 引用块的浅灰背景和左边框。", b, b);
                HelpDialog.AddBullet(rtb, "表头 / 斑马纹：", "让表格首行或隔行带淡底纹，长表格更易读。", b, b);
                HelpDialog.AddBullet(rtb, "代码 (code/pre)：", "为行内代码与代码块加浅底色。", b, b);

                HelpDialog.AddSection(rtb, "自定义分页符", h);
                HelpDialog.AddPara(rtb, "每行填一个你想用来强制换页的符号，遇到它就另起一页。常见示例：", b);
                HelpDialog.AddCode(rtb, "---page---", m);
                HelpDialog.AddCode(rtb, "<div style=\"page-break-after: always;\"></div>", m);
                HelpDialog.AddCode(rtb, "[pagebreak]", m);
                HelpDialog.AddBullet(rtb, "精准匹配：", "整行内容必须与符号完全一致（自动忽略首尾空格）。", b, b);
                HelpDialog.AddBullet(rtb, "前缀匹配：", "只要这一行以该符号开头就分页，适合后面还带备注的标记。", b, b);

                HelpDialog.AddSection(rtb, "自定义关键字规则", h);
                HelpDialog.AddPara(rtb, "给常见提示词自动加底纹、文字色或左边框，例如：", b);
                HelpDialog.AddCode(rtb, "答案、参考答案、【答案】、【解析】、考点、重点", m);
                HelpDialog.AddBullet(rtb, "3 种作用模式：", "关键字着色（只给词语本身上色）、整段底纹（段落以关键字开头时整段着底纹）、整行着色（只要该行包含关键字就整行着色）。", b, tip);
                HelpDialog.AddBullet(rtb, "双击编辑：", "双击列表里任意一条即可修改关键字、颜色和作用模式。", b, b);
                HelpDialog.AddBullet(rtb, "复制规则：", "选中一条点「复制」可快速克隆出相似规则，只需改关键字。", b, b);
                HelpDialog.AddBullet(rtb, "全关 / 恢复默认：", "底部左侧可一键关闭所有底纹（纯白印刷风）或恢复默认规则。", b, b);
            }
            else if (key == "md")
            {
                HelpDialog.AddSection(rtb, "先选一个「MD 方言预设」", h);
                HelpDialog.AddBullet(rtb, "考研真题 / 讲义：", "默认推荐。自动识别「一、」「（一）」「【考点】」等中文标题，适合试卷与讲义。", b, tip);
                HelpDialog.AddBullet(rtb, "Obsidian 笔记：", "适合用 Obsidian 写的笔记，支持双链、Callout 提示框、高亮 ==文字== 和嵌入图片。", b, b);
                HelpDialog.AddBullet(rtb, "标准 GFM (GitHub)：", "贴近 GitHub / Typora 标准，避免误判普通中文段落为标题。", b, b);
                HelpDialog.AddBullet(rtb, "学术 / Pandoc：", "强化脚注、1.1 / 1.1.1 编号和 \\( \\) / \\[ \\] 公式。", b, b);
                HelpDialog.AddTip(rtb, "技巧", "不知道怎么选？点右上角「预检当前 MD 文件」，软件会告诉你里面有哪些语法！", tip, b);

                HelpDialog.AddSection(rtb, "常用开关说明", h);
                HelpDialog.AddBullet(rtb, "YAML 元数据：", "可选择隐藏文件开头的 --- 信息块、显示为精致卡片，或原样保留。", b, b);
                HelpDialog.AddBullet(rtb, "双链 [[...]]：", "可转为普通文字、高亮标签，或保留方括号。", b, b);
                HelpDialog.AddBullet(rtb, "Callout 提示框：", "将 > [!NOTE] / > [!WARNING] 等渲染成带标题色条的提示框。", b, b);
                HelpDialog.AddBullet(rtb, "嵌入本地图片：", "支持 ![](图.png) 和 ![[图.png]]；请确保图片和 .md 相对位置正确。", b, warn);
                HelpDialog.AddBullet(rtb, "图片最大宽度(%) 与居中：", "默认 80%（范围 10%~100%）。只限制过大图片不超过版心宽度的该比例，小图不会被拉宽；勾选「图片居中显示」后图片将独占一行并居中排版。Obsidian 指定宽度如 ![[图.png|300]] 仍按指定宽度优先。", b, tip);
                HelpDialog.AddBullet(rtb, "备用公式定界符：", "除 $...$ / $$...$$ 外，也兼容 \\(...\\) 与 \\[...\\]。", b, b);
                HelpDialog.AddBullet(rtb, "真题启发式排版：", "优化选项、题号及答案解析的换行与紧凑度。", b, b);

                HelpDialog.AddSection(rtb, "多级标题规则与层级偏移", h);
                HelpDialog.AddPara(rtb, "如果原文没写 # 号，而是用「第一章」「一、」「（一）」「1、」写标题：", b);
                HelpDialog.AddBullet(rtb, "启用自定义标题规则：", "勾选后按「编辑标题规则」里的规则自动把普通行识别为 H1~H6。", b, tip);
                HelpDialog.AddBullet(rtb, "标题层级偏移：", "觉得识别出来的标题整体偏大一级，选 +1（H1 变 H2）；整体偏小选 -1，不用逐条改规则！", b, b);
                HelpDialog.AddPara(rtb, "提示：改完记得点底部「保存」，下次转换会自动生效。", m);
            }
            else if (key == "md_heading")
            {
                HelpDialog.AddSection(rtb, "匹配原则（必看）", h);
                HelpDialog.AddBullet(rtb, "从上到下顺序匹配：", "每一行文字都会从列表第 1 条开始往下试，命中第一条后立刻停止，后面的规则不再执行。", b, tip);
                HelpDialog.AddBullet(rtb, "优先级技巧：", "越具体、越容易被别的规则抢走的规则（例如「【考点】」或「1.1.1」），越要放在列表上方！用「上移 / 下移」调整。", b, warn);

                HelpDialog.AddSection(rtb, "常见正则模板（可直接抄用）", h);
                HelpDialog.AddBullet(rtb, "H1 章标题：", "", b, b);
                HelpDialog.AddCode(rtb, "^第[一二三四五六七八九十0-9]+[章篇部分]", m);
                HelpDialog.AddBullet(rtb, "H2 中文大题：", "（如：一、选择题）", b, b);
                HelpDialog.AddCode(rtb, "^[一二三四五六七八九十]+、", m);
                HelpDialog.AddBullet(rtb, "H3 括号小节：", "（如：（一）名词解释）", b, b);
                HelpDialog.AddCode(rtb, "^[（(][一二三四五六七八九十]+[）)]", m);
                HelpDialog.AddBullet(rtb, "H3/H4 数字编号：", "（如：1.1、1.1.1）", b, b);
                HelpDialog.AddCode(rtb, "^\\d+\\.\\d+(?!\\d)", m);
                HelpDialog.AddBullet(rtb, "特殊标签：", "（如：【考点】【真题】）", b, b);
                HelpDialog.AddCode(rtb, "^【(考点|真题|重点|总结)】", m);

                HelpDialog.AddSection(rtb, "编辑规则时的两个防误判选项", h);
                HelpDialog.AddBullet(rtb, "最大长度限制：", "例如设为 40~60。超过这个字数的长段落就算开头碰巧是「1、」，也不会被误当成标题！", b, tip);
                HelpDialog.AddBullet(rtb, "剥离首尾加粗 (**)：", "勾选后，像 **一、选择题** 这种整行加粗的标题也能正常识别，且不会留下多余星号。", b, b);

                HelpDialog.AddSection(rtb, "和底纹规则怎么配合？", h);
                HelpDialog.AddPara(rtb, "在这里把普通文字识别成 H1~H6 之后，回到「底纹与分页...」开启「自动识别最高级居中，次一级底纹」。若文档本身含有原生 # 标题（哪怕是 ###），原生最高级标题优先居中，规则识别出的题型标题不会误居中而是左对齐加底纹；若全文无 # 标题，才以规则标题的最高级居中。", b);
            }
            else if (key == "word")
            {
                HelpDialog.AddSection(rtb, "第一步：选对转换引擎（最重要）", h);
                HelpDialog.AddBullet(rtb, "原样保真模式（强烈推荐先试这个）：", "直接调用电脑里的 Microsoft Word / WPS Office / LibreOffice 导出 PDF。速度极快（几秒），MathType 图片公式、复杂表格、页眉页脚 100% 还原原稿，不会变方框。", b, tip);
                HelpDialog.AddBullet(rtb, "统一重排模式：", "不需要装 Office，由本软件重新解析 .docx 并套用统一字号、边距、底纹与分页规则。适合把多份格式杂乱的文档排成同一风格。", b, b);
                HelpDialog.AddTip(rtb, "提醒", "如果「统一重排模式」转换很慢，或公式显示成方框/乱码，请直接切到「原样保真模式」！", warn, b);

                HelpDialog.AddSection(rtb, "第二步：场景预设与预览", h);
                HelpDialog.AddBullet(rtb, "预设切换：", "可根据文档选「真题/试卷」「通用讲义」「严格大纲」「纯文字」等预设，一键调整识别开关。", b, b);
                HelpDialog.AddBullet(rtb, "预览识别结果...：", "点左下角按钮可以秒级预览当前 .docx 被拆解成的标题和段落结构，不用每次等完整导出 PDF。", b, tip);

                HelpDialog.AddSection(rtb, "常用识别开关说明（重排模式）", h);
                HelpDialog.AddBullet(rtb, "标题识别方式：", "可组合使用 Word 样式名、大纲级别、字号加粗、居中大标题和中文编号。文档格式正规时可只开样式/大纲，避免误判。", b, b);
                HelpDialog.AddBullet(rtb, "H2/H3 正则：", "用来识别「一、」「（一）」等非标准样式的标题，写法与 MD 正则一致。", b, b);
                HelpDialog.AddBullet(rtb, "保留段落属性：", "可按需保留居中/右对齐、首行缩进、字体颜色、高亮和底纹。", b, b);
                HelpDialog.AddBullet(rtb, "公式 / 文本框 / 图片：", "默认建议开启；若个别文档因文本框或合并表格报错，可临时关闭排查。", b, b);
                HelpDialog.AddBullet(rtb, "跳过目录 / H1 前分页：", "可自动忽略 Word 自动目录，或在每个一级大标题前自动换页。", b, b);

                HelpDialog.AddSection(rtb, "关于老式 .doc 文件", h);
                HelpDialog.AddPara(rtb, "Office 97-2003 的 .doc 文件无法直接重排，需要本机安装了 Microsoft Word、WPS Office 或 LibreOffice 来自动转换。", b);
            }
        }
    }
}
