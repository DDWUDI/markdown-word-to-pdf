using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Net;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace MdToPdfApp
{
    public class MdHeadingRule
    {
        public bool Enabled = true;
        public int Level = 2; // 1..6 -> h1..h6
        public string MatchType = "regex"; // regex | prefix | contains
        public string Pattern = "";
        public int MaxLength = 80; // 0 = unlimited
        public bool StripBold = true;
        public bool PageBreakBefore = false;
        public string Note = "";

        public MdHeadingRule Clone()
        {
            MdHeadingRule r = new MdHeadingRule();
            r.Enabled = this.Enabled;
            r.Level = this.Level;
            r.MatchType = this.MatchType;
            r.Pattern = this.Pattern;
            r.MaxLength = this.MaxLength;
            r.StripBold = this.StripBold;
            r.PageBreakBefore = this.PageBreakBefore;
            r.Note = this.Note;
            return r;
        }
    }

    public class MdOptions
    {
        public string Preset = "exam"; // exam | obsidian | gfm | academic | custom
        public string YamlMode = "hide"; // hide | card | keep
        public bool EnableObsidianCallouts = true;
        public string WikilinkMode = "text"; // text | highlight | keep
        public bool EnableObsidianHighlight = true;
        public bool StripObsidianComments = true;
        public bool EnableObsidianEmbeds = true;
        public bool EnableGfmTaskLists = true;
        public bool EnableStrikethrough = true;
        public bool EnableFootnotes = true;
        public bool EnableTableAlignment = true;
        public bool EnableNestedLists = true;
        public bool EnableAltMathDelimiters = true;
        public bool EmbedLocalImages = true;
        public int ImageMaxWidthPercent = 80; // 10..100 applied to Markdown images (img.md-img)
        public bool ImageCenter = false;      // Center-align Markdown images (display:block; margin:6px auto;)
        public bool EnableSafeHtmlPassthrough = true;
        public bool EnableExamHeuristics = true;
        public bool EnableSubSup = false;
        public bool EnableCustomHeadingRules = true;
        public int HeadingLevelOffset = 0; // -2..+2 applied to # headings
        public List<MdHeadingRule> HeadingRules = new List<MdHeadingRule>();

        public static List<MdHeadingRule> CreateDefaultHeadingRules(string preset)
        {
            List<MdHeadingRule> list = new List<MdHeadingRule>();
            if (preset == "academic")
            {
                list.Add(new MdHeadingRule { Enabled = true, Level = 1, MatchType = "regex", Pattern = @"^第[一二三四五六七八九十百0-9]+[章篇]", MaxLength = 60, StripBold = true, PageBreakBefore = false, Note = "章节一级标题" });
                list.Add(new MdHeadingRule { Enabled = true, Level = 4, MatchType = "regex", Pattern = @"^\d+\.\d+\.\d+\.\d+\s+", MaxLength = 80, StripBold = true, Note = "四级编号 1.1.1.1" });
                list.Add(new MdHeadingRule { Enabled = true, Level = 3, MatchType = "regex", Pattern = @"^\d+\.\d+\.\d+\s+", MaxLength = 80, StripBold = true, Note = "三级编号 1.1.1" });
                list.Add(new MdHeadingRule { Enabled = true, Level = 2, MatchType = "regex", Pattern = @"^\d+\.\d+\s+", MaxLength = 80, StripBold = true, Note = "二级编号 1.1" });
            }
            else if (preset == "obsidian")
            {
                list.Add(new MdHeadingRule { Enabled = false, Level = 2, MatchType = "regex", Pattern = @"^第[一二三四五六七八九十百0-9]+[章节篇]", MaxLength = 60, StripBold = true, Note = "章节标题（按需开启）" });
                list.Add(new MdHeadingRule { Enabled = false, Level = 2, MatchType = "regex", Pattern = @"^[一二三四五六七八九十]+、", MaxLength = 60, StripBold = true, Note = "中文大题/模块（按需开启）" });
                list.Add(new MdHeadingRule { Enabled = false, Level = 3, MatchType = "regex", Pattern = @"^\d+\.\d+\s+", MaxLength = 80, StripBold = true, Note = "数字小节 1.1（按需开启）" });
            }
            else if (preset == "gfm")
            {
                // Standard GFM relies on # headings only by default
            }
            else // exam
            {
                list.Add(new MdHeadingRule { Enabled = true, Level = 2, MatchType = "regex", Pattern = @"^第[一二三四五六七八九十百0-9]+[章节篇部]", MaxLength = 60, StripBold = true, Note = "章节/篇标题" });
                list.Add(new MdHeadingRule { Enabled = true, Level = 2, MatchType = "regex", Pattern = @"^[一二三四五六七八九十]+、", MaxLength = 60, StripBold = true, Note = "大题标题（一、二、）" });
                list.Add(new MdHeadingRule { Enabled = true, Level = 3, MatchType = "regex", Pattern = @"^（[一二三四五六七八九十]+）", MaxLength = 60, StripBold = true, Note = "中文括号小节" });
                list.Add(new MdHeadingRule { Enabled = true, Level = 3, MatchType = "regex", Pattern = @"^\d+、", MaxLength = 120, StripBold = true, Note = "题号小标题（1、xxx）" });
                list.Add(new MdHeadingRule { Enabled = true, Level = 4, MatchType = "regex", Pattern = @"^\d+\.\d+\s+", MaxLength = 80, StripBold = true, Note = "多级数字编号 1.1" });
            }
            return list;
        }

        public static MdOptions CreateDefault()
        {
            return CreatePreset("exam");
        }

        public static MdOptions CreatePreset(string preset)
        {
            MdOptions o = new MdOptions();
            o.Preset = string.IsNullOrEmpty(preset) ? "exam" : preset;
            switch (o.Preset)
            {
                case "obsidian":
                    o.YamlMode = "card";
                    o.EnableObsidianCallouts = true;
                    o.WikilinkMode = "highlight";
                    o.EnableObsidianHighlight = true;
                    o.StripObsidianComments = true;
                    o.EnableObsidianEmbeds = true;
                    o.EnableGfmTaskLists = true;
                    o.EnableStrikethrough = true;
                    o.EnableFootnotes = true;
                    o.EnableTableAlignment = true;
                    o.EnableNestedLists = true;
                    o.EnableAltMathDelimiters = true;
                    o.EmbedLocalImages = true;
                    o.EnableSafeHtmlPassthrough = true;
                    o.EnableExamHeuristics = false;
                    o.EnableSubSup = false;
                    o.EnableCustomHeadingRules = false;
                    o.HeadingLevelOffset = 0;
                    o.HeadingRules = CreateDefaultHeadingRules("obsidian");
                    break;
                case "gfm":
                    o.YamlMode = "hide";
                    o.EnableObsidianCallouts = false;
                    o.WikilinkMode = "keep";
                    o.EnableObsidianHighlight = false;
                    o.StripObsidianComments = false;
                    o.EnableObsidianEmbeds = false;
                    o.EnableGfmTaskLists = true;
                    o.EnableStrikethrough = true;
                    o.EnableFootnotes = true;
                    o.EnableTableAlignment = true;
                    o.EnableNestedLists = true;
                    o.EnableAltMathDelimiters = true;
                    o.EmbedLocalImages = true;
                    o.EnableSafeHtmlPassthrough = true;
                    o.EnableExamHeuristics = false;
                    o.EnableSubSup = false;
                    o.EnableCustomHeadingRules = false;
                    o.HeadingLevelOffset = 0;
                    o.HeadingRules = CreateDefaultHeadingRules("gfm");
                    break;
                case "academic":
                    o.YamlMode = "card";
                    o.EnableObsidianCallouts = true;
                    o.WikilinkMode = "text";
                    o.EnableObsidianHighlight = false;
                    o.StripObsidianComments = true;
                    o.EnableObsidianEmbeds = false;
                    o.EnableGfmTaskLists = true;
                    o.EnableStrikethrough = true;
                    o.EnableFootnotes = true;
                    o.EnableTableAlignment = true;
                    o.EnableNestedLists = true;
                    o.EnableAltMathDelimiters = true;
                    o.EmbedLocalImages = true;
                    o.EnableSafeHtmlPassthrough = true;
                    o.EnableExamHeuristics = false;
                    o.EnableSubSup = true;
                    o.EnableCustomHeadingRules = true;
                    o.HeadingLevelOffset = 0;
                    o.HeadingRules = CreateDefaultHeadingRules("academic");
                    break;
                default: // "exam"
                    o.Preset = "exam";
                    o.YamlMode = "hide";
                    o.EnableObsidianCallouts = true;
                    o.WikilinkMode = "text";
                    o.EnableObsidianHighlight = true;
                    o.StripObsidianComments = true;
                    o.EnableObsidianEmbeds = true;
                    o.EnableGfmTaskLists = true;
                    o.EnableStrikethrough = true;
                    o.EnableFootnotes = true;
                    o.EnableTableAlignment = true;
                    o.EnableNestedLists = true;
                    o.EnableAltMathDelimiters = true;
                    o.EmbedLocalImages = true;
                    o.EnableSafeHtmlPassthrough = true;
                    o.EnableExamHeuristics = true;
                    o.EnableSubSup = false;
                    o.EnableCustomHeadingRules = true;
                    o.HeadingLevelOffset = 0;
                    o.HeadingRules = CreateDefaultHeadingRules("exam");
                    break;
            }
            return o;
        }

        public MdOptions Clone()
        {
            MdOptions c = new MdOptions();
            c.Preset = this.Preset;
            c.YamlMode = this.YamlMode;
            c.EnableObsidianCallouts = this.EnableObsidianCallouts;
            c.WikilinkMode = this.WikilinkMode;
            c.EnableObsidianHighlight = this.EnableObsidianHighlight;
            c.StripObsidianComments = this.StripObsidianComments;
            c.EnableObsidianEmbeds = this.EnableObsidianEmbeds;
            c.EnableGfmTaskLists = this.EnableGfmTaskLists;
            c.EnableStrikethrough = this.EnableStrikethrough;
            c.EnableFootnotes = this.EnableFootnotes;
            c.EnableTableAlignment = this.EnableTableAlignment;
            c.EnableNestedLists = this.EnableNestedLists;
            c.EnableAltMathDelimiters = this.EnableAltMathDelimiters;
            c.EmbedLocalImages = this.EmbedLocalImages;
            c.ImageMaxWidthPercent = this.ImageMaxWidthPercent;
            c.ImageCenter = this.ImageCenter;
            c.EnableSafeHtmlPassthrough = this.EnableSafeHtmlPassthrough;
            c.EnableExamHeuristics = this.EnableExamHeuristics;
            c.EnableSubSup = this.EnableSubSup;
            c.EnableCustomHeadingRules = this.EnableCustomHeadingRules;
            c.HeadingLevelOffset = this.HeadingLevelOffset;
            c.HeadingRules = new List<MdHeadingRule>();
            if (this.HeadingRules != null)
            {
                foreach (MdHeadingRule r in this.HeadingRules) c.HeadingRules.Add(r.Clone());
            }
            return c;
        }

        public string GetPresetDisplayName()
        {
            switch (Preset)
            {
                case "obsidian": return "Obsidian 笔记";
                case "gfm": return "标准 GFM";
                case "academic": return "学术 / Pandoc";
                case "custom": return "自定义";
                default: return "考研真题 / 讲义";
            }
        }

        private static string GetPath()
        {
            string appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            return Path.Combine(appData, "MdToPdfApp", "md_options.ini");
        }

        private static string GetHeadingRulesPath()
        {
            string appData = Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData);
            return Path.Combine(appData, "MdToPdfApp", "md_heading_rules.tsv");
        }

        public static MdOptions Load()
        {
            MdOptions o = CreateDefault();
            try
            {
                string path = GetPath();
                if (File.Exists(path))
                {
                    foreach (string line in File.ReadAllLines(path, Encoding.UTF8))
                    {
                        int eq = line.IndexOf('=');
                        if (eq <= 0) continue;
                        string k = line.Substring(0, eq).Trim();
                        string v = line.Substring(eq + 1).Trim();
                        bool bv;
                        int iv;
                        if (k == "Preset" && (v == "exam" || v == "obsidian" || v == "gfm" || v == "academic" || v == "custom")) o.Preset = v;
                        else if (k == "YamlMode" && (v == "hide" || v == "card" || v == "keep")) o.YamlMode = v;
                        else if (k == "EnableObsidianCallouts" && bool.TryParse(v, out bv)) o.EnableObsidianCallouts = bv;
                        else if (k == "WikilinkMode" && (v == "text" || v == "highlight" || v == "keep")) o.WikilinkMode = v;
                        else if (k == "EnableObsidianHighlight" && bool.TryParse(v, out bv)) o.EnableObsidianHighlight = bv;
                        else if (k == "StripObsidianComments" && bool.TryParse(v, out bv)) o.StripObsidianComments = bv;
                        else if (k == "EnableObsidianEmbeds" && bool.TryParse(v, out bv)) o.EnableObsidianEmbeds = bv;
                        else if (k == "EnableGfmTaskLists" && bool.TryParse(v, out bv)) o.EnableGfmTaskLists = bv;
                        else if (k == "EnableStrikethrough" && bool.TryParse(v, out bv)) o.EnableStrikethrough = bv;
                        else if (k == "EnableFootnotes" && bool.TryParse(v, out bv)) o.EnableFootnotes = bv;
                        else if (k == "EnableTableAlignment" && bool.TryParse(v, out bv)) o.EnableTableAlignment = bv;
                        else if (k == "EnableNestedLists" && bool.TryParse(v, out bv)) o.EnableNestedLists = bv;
                        else if (k == "EnableAltMathDelimiters" && bool.TryParse(v, out bv)) o.EnableAltMathDelimiters = bv;
                        else if (k == "EmbedLocalImages" && bool.TryParse(v, out bv)) o.EmbedLocalImages = bv;
                        else if (k == "ImageMaxWidthPercent" && int.TryParse(v, out iv)) o.ImageMaxWidthPercent = Math.Max(10, Math.Min(100, iv));
                        else if (k == "ImageCenter" && bool.TryParse(v, out bv)) o.ImageCenter = bv;
                        else if (k == "EnableSafeHtmlPassthrough" && bool.TryParse(v, out bv)) o.EnableSafeHtmlPassthrough = bv;
                        else if (k == "EnableExamHeuristics" && bool.TryParse(v, out bv)) o.EnableExamHeuristics = bv;
                        else if (k == "EnableSubSup" && bool.TryParse(v, out bv)) o.EnableSubSup = bv;
                        else if (k == "EnableCustomHeadingRules" && bool.TryParse(v, out bv)) o.EnableCustomHeadingRules = bv;
                        else if (k == "HeadingLevelOffset" && int.TryParse(v, out iv)) o.HeadingLevelOffset = Math.Max(-2, Math.Min(2, iv));
                    }
                }
            }
            catch { }

            try
            {
                string rp = GetHeadingRulesPath();
                if (File.Exists(rp))
                {
                    List<MdHeadingRule> loaded = new List<MdHeadingRule>();
                    foreach (string line in File.ReadAllLines(rp, Encoding.UTF8))
                    {
                        if (string.IsNullOrWhiteSpace(line) || !line.StartsWith("HR\t")) continue;
                        string[] parts = line.Split('\t');
                        if (parts.Length >= 9)
                        {
                            MdHeadingRule r = new MdHeadingRule();
                            bool b;
                            int iv;
                            if (bool.TryParse(parts[1], out b)) r.Enabled = b;
                            if (int.TryParse(parts[2], out iv)) r.Level = Math.Max(1, Math.Min(6, iv));
                            r.MatchType = (parts[3] == "prefix" || parts[3] == "contains") ? parts[3] : "regex";
                            r.Pattern = parts[4];
                            if (int.TryParse(parts[5], out iv)) r.MaxLength = Math.Max(0, iv);
                            if (bool.TryParse(parts[6], out b)) r.StripBold = b;
                            if (bool.TryParse(parts[7], out b)) r.PageBreakBefore = b;
                            r.Note = parts[8];
                            loaded.Add(r);
                        }
                    }
                    o.HeadingRules = loaded;
                }
                else
                {
                    o.HeadingRules = CreateDefaultHeadingRules(o.Preset);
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
                sb.AppendLine("Preset=" + Preset);
                sb.AppendLine("YamlMode=" + YamlMode);
                sb.AppendLine("EnableObsidianCallouts=" + EnableObsidianCallouts);
                sb.AppendLine("WikilinkMode=" + WikilinkMode);
                sb.AppendLine("EnableObsidianHighlight=" + EnableObsidianHighlight);
                sb.AppendLine("StripObsidianComments=" + StripObsidianComments);
                sb.AppendLine("EnableObsidianEmbeds=" + EnableObsidianEmbeds);
                sb.AppendLine("EnableGfmTaskLists=" + EnableGfmTaskLists);
                sb.AppendLine("EnableStrikethrough=" + EnableStrikethrough);
                sb.AppendLine("EnableFootnotes=" + EnableFootnotes);
                sb.AppendLine("EnableTableAlignment=" + EnableTableAlignment);
                sb.AppendLine("EnableNestedLists=" + EnableNestedLists);
                sb.AppendLine("EnableAltMathDelimiters=" + EnableAltMathDelimiters);
                sb.AppendLine("EmbedLocalImages=" + EmbedLocalImages);
                sb.AppendLine("ImageMaxWidthPercent=" + ImageMaxWidthPercent);
                sb.AppendLine("ImageCenter=" + ImageCenter);
                sb.AppendLine("EnableSafeHtmlPassthrough=" + EnableSafeHtmlPassthrough);
                sb.AppendLine("EnableExamHeuristics=" + EnableExamHeuristics);
                sb.AppendLine("EnableSubSup=" + EnableSubSup);
                sb.AppendLine("EnableCustomHeadingRules=" + EnableCustomHeadingRules);
                sb.AppendLine("HeadingLevelOffset=" + HeadingLevelOffset);
                File.WriteAllText(path, sb.ToString(), Encoding.UTF8);

                StringBuilder rsb = new StringBuilder();
                if (HeadingRules != null)
                {
                    foreach (MdHeadingRule r in HeadingRules)
                    {
                        rsb.AppendLine("HR\t" + r.Enabled + "\t" + r.Level + "\t" + r.MatchType + "\t" +
                            CleanTab(r.Pattern) + "\t" + r.MaxLength + "\t" + r.StripBold + "\t" + r.PageBreakBefore + "\t" + CleanTab(r.Note));
                    }
                }
                File.WriteAllText(GetHeadingRulesPath(), rsb.ToString(), Encoding.UTF8);
            }
            catch { }
        }

        private static string CleanTab(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s.Replace("\t", " ").Replace("\r", "").Replace("\n", "");
        }
    }

    public class MdAnalysisReport
    {
        public bool HasYaml;
        public int CalloutCount;
        public int WikilinkCount;
        public int EmbedCount;
        public int HighlightCount;
        public int CommentCount;
        public int TaskListCount;
        public int StrikethroughCount;
        public int FootnoteCount;
        public int DollarMathCount;
        public int AltMathCount;
        public int LocalImageCount;
        public int HtmlTagCount;
        public int ExamHeadingCount;
        public int PlainHeadingCount;
        public string SuggestedPreset = "exam";

        public string BuildSummaryText(string fileName)
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("文件：" + fileName);
            sb.AppendLine("----------------------------------------");
            sb.AppendLine("YAML Frontmatter（文档头）：" + (HasYaml ? "有" : "无"));
            sb.AppendLine(string.Format("Obsidian 语法：Callout {0} | 双链 {1} | 嵌入 {2} | 高亮 {3} | 注释 {4}",
                CalloutCount, WikilinkCount, EmbedCount, HighlightCount, CommentCount));
            sb.AppendLine(string.Format("GFM 扩展：任务列表 {0} | 删除线 {1} | 脚注 {2}",
                TaskListCount, StrikethroughCount, FootnoteCount));
            sb.AppendLine(string.Format("公式与资源：$公式 {0} | \\(\\)/\\[\\]公式 {1} | 图片 {2} | HTML标签 {3}",
                DollarMathCount, AltMathCount, LocalImageCount, HtmlTagCount));
            sb.AppendLine(string.Format("标题特征：1、题干 {0} | 章节/一、/1.1 等无#标题 {1}",
                ExamHeadingCount, PlainHeadingCount));
            sb.AppendLine("----------------------------------------");
            string name = MdOptions.CreatePreset(SuggestedPreset).GetPresetDisplayName();
            sb.AppendLine("推荐预设：" + name);
            return sb.ToString();
        }
    }

    public static class MdAnalyzer
    {
        public static MdAnalysisReport Analyze(string mdText)
        {
            MdAnalysisReport r = new MdAnalysisReport();
            if (string.IsNullOrEmpty(mdText)) return r;
            string norm = mdText.Replace("\r\n", "\n").Replace("\r", "\n");
            r.HasYaml = Regex.IsMatch(norm, @"\A---\n[\s\S]*?\n---(?:\n|$)");
            r.CalloutCount = Regex.Matches(norm, @"(?m)^>\s*\[![A-Za-z0-9_-]+\]").Count;
            r.EmbedCount = Regex.Matches(norm, @"!\[\[[^\]]+\]\]").Count;
            r.WikilinkCount = Regex.Matches(norm, @"(?<!!)\[\[[^\]]+\]\]").Count;
            r.HighlightCount = Regex.Matches(norm, @"==[^=\n]+==").Count;
            r.CommentCount = Regex.Matches(norm, @"%%[\s\S]*?%%").Count;
            r.TaskListCount = Regex.Matches(norm, @"(?m)^\s*[-*+]\s+\[[ xX]\]\s+").Count;
            r.StrikethroughCount = Regex.Matches(norm, @"~~[^~\n]+~~").Count;
            r.FootnoteCount = Regex.Matches(norm, @"\[\^[A-Za-z0-9_-]+\]").Count;
            r.DollarMathCount = Regex.Matches(norm, @"\$\$[\s\S]*?\$\$|\$[^$\n]+\$").Count;
            r.AltMathCount = Regex.Matches(norm, @"\\\[[\s\S]*?\\\]|\\\([^\n]+?\\\)").Count;
            r.LocalImageCount = Regex.Matches(norm, @"!\[[^\]]*\]\((?!https?://|data:)[^)]+\)").Count;
            r.HtmlTagCount = Regex.Matches(norm, @"<(div|span|u|s|mark|center|font|details|summary|img|sub|sup)\b", RegexOptions.IgnoreCase).Count;
            r.ExamHeadingCount = Regex.Matches(norm, @"(?m)^\d+、").Count;
            r.PlainHeadingCount = Regex.Matches(norm, @"(?m)^(\*\*)?(第[一二三四五六七八九十百0-9]+[章节篇部]|[一二三四五六七八九十]+、|（[一二三四五六七八九十]+）|\d+\.\d+(\.\d+)?\s+)").Count;

            int obsScore = r.CalloutCount * 2 + r.WikilinkCount * 2 + r.EmbedCount * 2 + r.HighlightCount + r.CommentCount;
            if (obsScore >= 2) r.SuggestedPreset = "obsidian";
            else if (r.ExamHeadingCount >= 3 || norm.Contains("**科目代码：") || norm.Contains("【答案】") || norm.Contains("【解析】")) r.SuggestedPreset = "exam";
            else if (r.AltMathCount > 0 || (r.FootnoteCount > 0 && r.HasYaml)) r.SuggestedPreset = "academic";
            else r.SuggestedPreset = "gfm";
            return r;
        }
    }

    public static class MarkdownEngine
    {
        private class ListFrame
        {
            public int Indent;
            public bool Ordered;
        }

        private class FootnoteDef
        {
            public string Id;
            public int Number;
            public string Text;
        }

        public static string ConvertToHtml(string mdText, string baseDir, PdfOptions opts, out bool hasMath)
        {
            ShadingConfig sh = opts.Shading ?? ShadingConfig.CreateDefault();
            MdOptions md = opts.Md ?? MdOptions.CreateDefault();

            mdText = (mdText ?? "").Replace("\r\n", "\n").Replace("\r", "\n");
            // Remove BOM if present
            if (mdText.Length > 0 && mdText[0] == '\uFEFF') mdText = mdText.Substring(1);

            string yamlHtml = "";
            if (mdText.StartsWith("---\n"))
            {
                Match mYaml = Regex.Match(mdText, @"\A---\n([\s\S]*?)\n---(?:\n|$)");
                if (mYaml.Success && mYaml.Groups[1].Value.Contains(":"))
                {
                    string yamlContent = mYaml.Groups[1].Value;
                    if (md.YamlMode == "hide")
                    {
                        mdText = mdText.Substring(mYaml.Length);
                    }
                    else if (md.YamlMode == "card")
                    {
                        yamlHtml = BuildYamlCard(yamlContent);
                        mdText = mdText.Substring(mYaml.Length);
                    }
                    // "keep" falls through and renders normally
                }
            }

            if (md.StripObsidianComments)
            {
                mdText = StripCommentsOutsideCode(mdText);
            }

            hasMath = mdText.Contains("$") || (md.EnableAltMathDelimiters && (mdText.Contains(@"\(") || mdText.Contains(@"\[")));

            string[] lines = mdText.Split('\n');

            // Pre-collect footnote definitions [^id]: text
            Dictionary<string, FootnoteDef> fnDefs = new Dictionary<string, FootnoteDef>(StringComparer.OrdinalIgnoreCase);
            List<FootnoteDef> fnOrder = new List<FootnoteDef>();
            HashSet<int> fnSkipLines = new HashSet<int>();
            if (md.EnableFootnotes)
            {
                bool inFenceScan = false;
                for (int k = 0; k < lines.Length; k++)
                {
                    string tk = lines[k].Trim();
                    if (tk.StartsWith("```") || tk.StartsWith("~~~")) { inFenceScan = !inFenceScan; continue; }
                    if (inFenceScan) continue;
                    Match mFn = Regex.Match(lines[k], @"^\[\^([A-Za-z0-9_-]+)\]:\s*(.*)$");
                    if (mFn.Success)
                    {
                        string id = mFn.Groups[1].Value;
                        StringBuilder fText = new StringBuilder(mFn.Groups[2].Value.Trim());
                        fnSkipLines.Add(k);
                        // Continuation indented lines
                        int next = k + 1;
                        while (next < lines.Length && (lines[next].StartsWith("    ") || lines[next].StartsWith("\t")) && lines[next].Trim().Length > 0)
                        {
                            fText.Append(" ").Append(lines[next].Trim());
                            fnSkipLines.Add(next);
                            next++;
                        }
                        if (!fnDefs.ContainsKey(id))
                        {
                            FootnoteDef fd = new FootnoteDef { Id = id, Number = fnOrder.Count + 1, Text = fText.ToString() };
                            fnDefs[id] = fd;
                            fnOrder.Add(fd);
                        }
                        k = next - 1;
                    }
                }
            }

            StringBuilder sb = new StringBuilder();
            if (!string.IsNullOrEmpty(yamlHtml)) sb.AppendLine(yamlHtml);

            int i = 0;
            bool firstSubtitle = true;
            Stack<ListFrame> listStack = new Stack<ListFrame>();

            Action closeAllLists = delegate
            {
                while (listStack.Count > 0)
                {
                    ListFrame f = listStack.Pop();
                    sb.AppendLine(f.Ordered ? "</li></ol>" : "</li></ul>");
                }
            };

            Action<int, bool, bool, bool> openListItem = delegate(int indent, bool ordered, bool isTask, bool isChecked)
            {
                if (!md.EnableNestedLists)
                {
                    if (listStack.Count == 0)
                    {
                        sb.AppendLine(ordered ? "<ol>" : "<ul>");
                        listStack.Push(new ListFrame { Indent = 0, Ordered = ordered });
                    }
                    else if (listStack.Peek().Ordered != ordered)
                    {
                        ListFrame old = listStack.Pop();
                        sb.AppendLine(old.Ordered ? "</li></ol>" : "</li></ul>");
                        sb.AppendLine(ordered ? "<ol>" : "<ul>");
                        listStack.Push(new ListFrame { Indent = 0, Ordered = ordered });
                    }
                    else
                    {
                        sb.AppendLine("</li>");
                    }
                }
                else
                {
                    if (listStack.Count == 0)
                    {
                        sb.AppendLine(ordered ? "<ol>" : "<ul>");
                        listStack.Push(new ListFrame { Indent = indent, Ordered = ordered });
                    }
                    else if (indent > listStack.Peek().Indent + 1)
                    {
                        sb.AppendLine(ordered ? "\n<ol>" : "\n<ul>");
                        listStack.Push(new ListFrame { Indent = indent, Ordered = ordered });
                    }
                    else
                    {
                        while (listStack.Count > 1 && indent < listStack.Peek().Indent - 1)
                        {
                            ListFrame pop = listStack.Pop();
                            sb.AppendLine(pop.Ordered ? "</li></ol>" : "</li></ul>");
                        }
                        if (listStack.Peek().Ordered != ordered)
                        {
                            ListFrame old = listStack.Pop();
                            sb.AppendLine(old.Ordered ? "</li></ol>" : "</li></ul>");
                            sb.AppendLine(ordered ? "<ol>" : "<ul>");
                            listStack.Push(new ListFrame { Indent = indent, Ordered = ordered });
                        }
                        else
                        {
                            sb.AppendLine("</li>");
                        }
                    }
                }

                if (isTask)
                {
                    sb.Append(isChecked
                        ? "<li class=\"task-item\"><span class=\"task-cb checked\">&#10003;</span> "
                        : "<li class=\"task-item\"><span class=\"task-cb\"></span> ");
                }
                else
                {
                    sb.Append("<li>");
                }
            };

            string[] pbSyms = (sh != null && sh.EnableCustomPageBreak && !string.IsNullOrWhiteSpace(sh.PageBreakSymbols))
                ? ShadingConfig.SplitPageBreakSymbols(sh.PageBreakSymbols)
                : new string[0];

            while (i < lines.Length)
            {
                if (fnSkipLines.Contains(i)) { i++; continue; }

                string raw = lines[i];
                string line = raw.Trim();

                if (line.Length == 0)
                {
                    i++;
                    continue;
                }

                // Fenced code block (``` or ~~~)
                Match mFence = Regex.Match(line, @"^(`{3,}|~{3,})(.*)$");
                if (mFence.Success)
                {
                    closeAllLists();
                    string fenceChar = mFence.Groups[1].Value.Substring(0, 1);
                    int fenceLen = mFence.Groups[1].Value.Length;
                    string lang = mFence.Groups[2].Value.Trim();
                    StringBuilder code = new StringBuilder();
                    i++;
                    while (i < lines.Length)
                    {
                        string cl = lines[i].Trim();
                        if (cl.StartsWith(new string(fenceChar[0], fenceLen)) && cl.Trim(fenceChar[0]).Length == 0)
                        {
                            i++;
                            break;
                        }
                        code.AppendLine(lines[i]);
                        i++;
                    }
                    string clsAttr = !string.IsNullOrEmpty(lang) ? " class=\"language-" + WebUtility.HtmlEncode(lang) + "\"" : "";
                    sb.Append("<pre><code").Append(clsAttr).Append(">")
                      .Append(WebUtility.HtmlEncode(code.ToString().TrimEnd('\r', '\n')))
                      .AppendLine("</code></pre>");
                    continue;
                }

                // Display math block ($$...$$)
                if (line.StartsWith("$$"))
                {
                    closeAllLists();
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
                            if (ml.EndsWith("$$")) { i++; break; }
                            i++;
                        }
                    }
                    sb.Append("<div class=\"math-block\">").Append(math.ToString()).AppendLine("</div>");
                    continue;
                }

                // Alternate display math block (\[...\])
                if (md.EnableAltMathDelimiters && line.StartsWith(@"\["))
                {
                    closeAllLists();
                    StringBuilder math = new StringBuilder();
                    if (line.EndsWith(@"\]") && line.Length > 4)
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
                            if (ml.EndsWith(@"\]")) { i++; break; }
                            i++;
                        }
                    }
                    sb.Append("<div class=\"math-block\">").Append(math.ToString()).AppendLine("</div>");
                    continue;
                }

                // Built-in standalone HTML page-break div
                if (Regex.IsMatch(line, @"^<div\s+style\s*=\s*""[^""]*(page-break-(after|before)|break-(after|before))\s*:\s*(always|page)[^""]*""\s*>\s*</div>$", RegexOptions.IgnoreCase))
                {
                    closeAllLists();
                    if (sb.Length > 0) sb.AppendLine("<div class=\"page-break\"></div>");
                    i++;
                    continue;
                }

                // Custom page-break rules
                if (pbSyms.Length > 0)
                {
                    bool matchedExact = false;
                    bool matchedPrefix = false;
                    foreach (string sym in pbSyms)
                    {
                        if (sh.PageBreakMode == "prefix")
                        {
                            if (line.StartsWith(sym, StringComparison.Ordinal)) { matchedPrefix = true; break; }
                        }
                        else
                        {
                            if (string.Equals(line, sym, StringComparison.Ordinal)) { matchedExact = true; break; }
                        }
                    }
                    if (matchedExact)
                    {
                        closeAllLists();
                        if (sb.Length > 0) sb.AppendLine("<div class=\"page-break\"></div>");
                        i++;
                        continue;
                    }
                    if (matchedPrefix)
                    {
                        closeAllLists();
                        if (sb.Length > 0) sb.AppendLine("<div class=\"page-break\"></div>");
                    }
                }

                // Safe standalone HTML block tags (e.g., <details>, </details>, <summary>, <center>, </div>, <div ...>)
                if (md.EnableSafeHtmlPassthrough && Regex.IsMatch(line, @"^</?(details|summary|center|div)(\s+[^>]*)?>$", RegexOptions.IgnoreCase))
                {
                    closeAllLists();
                    sb.AppendLine(line);
                    i++;
                    continue;
                }

                // Horizontal rule
                if (Regex.IsMatch(line, @"^([-*_])(\s*\1){2,}$"))
                {
                    closeAllLists();
                    sb.AppendLine("<hr>");
                    i++;
                    continue;
                }

                // Blockquote / Obsidian Callout
                if (line.StartsWith(">"))
                {
                    closeAllLists();
                    List<string> bqLines = new List<string>();
                    while (i < lines.Length && lines[i].Trim().StartsWith(">"))
                    {
                        bqLines.Add(Regex.Replace(lines[i].Trim(), @"^>\s?", ""));
                        i++;
                    }
                    if (md.EnableObsidianCallouts && bqLines.Count > 0)
                    {
                        Match mCall = Regex.Match(bqLines[0], @"^\[!([A-Za-z0-9_-]+)\]([+-])?\s*(.*)$");
                        if (mCall.Success)
                        {
                            string rawType = mCall.Groups[1].Value.ToLowerInvariant();
                            string normType = NormalizeCalloutType(rawType);
                            string cTitle = mCall.Groups[3].Value.Trim();
                            if (string.IsNullOrEmpty(cTitle)) cTitle = GetCalloutDefaultTitle(rawType);
                            sb.Append("<div class=\"callout callout-").Append(normType).Append("\">");
                            sb.Append("<div class=\"callout-title\">").Append(FormatInline(cTitle, baseDir, sh, md, fnDefs)).Append("</div>");
                            sb.Append("<div class=\"callout-body\">");
                            for (int bi = 1; bi < bqLines.Count; bi++)
                            {
                                string bq = bqLines[bi].Trim();
                                if (bq.Length > 0)
                                    sb.Append("<p>").Append(FormatInline(bq, baseDir, sh, md, fnDefs)).Append("</p>");
                            }
                            sb.AppendLine("</div></div>");
                            continue;
                        }
                    }
                    sb.Append("<blockquote>");
                    foreach (string bqRaw in bqLines)
                    {
                        string bq = bqRaw.Trim();
                        if (bq.Length > 0)
                            sb.Append("<p>").Append(FormatInline(bq, baseDir, sh, md, fnDefs)).Append("</p>");
                    }
                    sb.AppendLine("</blockquote>");
                    continue;
                }

                // Table with optional alignment
                if (line.Contains("|") && i + 1 < lines.Length &&
                    Regex.IsMatch(lines[i + 1].Trim(), @"^\|?[\s:\-|]+\|?$") &&
                    lines[i + 1].Contains("-"))
                {
                    string[] sepCells = SplitTableRow(lines[i + 1].Trim());
                    string[] headers = SplitTableRow(line);
                    if (sepCells.Length > 0 && headers.Length > 0)
                    {
                        closeAllLists();
                        string[] aligns = new string[Math.Max(headers.Length, sepCells.Length)];
                        for (int ci = 0; ci < sepCells.Length; ci++)
                        {
                            string sc = sepCells[ci].Trim();
                            bool left = sc.StartsWith(":");
                            bool right = sc.EndsWith(":");
                            if (md.EnableTableAlignment)
                            {
                                if (left && right) aligns[ci] = "center";
                                else if (right) aligns[ci] = "right";
                                else if (left) aligns[ci] = "left";
                                else aligns[ci] = "";
                            }
                            else aligns[ci] = "";
                        }

                        sb.Append("<table><thead><tr>");
                        for (int hi = 0; hi < headers.Length; hi++)
                        {
                            string styleAttr = (hi < aligns.Length && aligns[hi].Length > 0) ? " style=\"text-align:" + aligns[hi] + ";\"" : "";
                            sb.Append("<th").Append(styleAttr).Append(">").Append(FormatInline(headers[hi].Trim(), baseDir, sh, md, fnDefs)).Append("</th>");
                        }
                        sb.AppendLine("</tr></thead><tbody>");
                        i += 2;
                        while (i < lines.Length && lines[i].Trim().Contains("|") && lines[i].Trim().Length > 0)
                        {
                            string tLine = lines[i].Trim();
                            if (Regex.IsMatch(tLine, @"^#{1,6}\s")) break;
                            string[] cells = SplitTableRow(tLine);
                            sb.Append("<tr>");
                            for (int ci = 0; ci < cells.Length; ci++)
                            {
                                string styleAttr = (ci < aligns.Length && aligns[ci].Length > 0) ? " style=\"text-align:" + aligns[ci] + ";\"" : "";
                                sb.Append("<td").Append(styleAttr).Append(">").Append(FormatInline(cells[ci].Trim(), baseDir, sh, md, fnDefs)).Append("</td>");
                            }
                            sb.AppendLine("</tr>");
                            i++;
                        }
                        sb.AppendLine("</tbody></table>");
                        continue;
                    }
                }

                // Headings (# to ######) with optional level offset
                Match mH = Regex.Match(line, @"^(#{1,6})\s+(.*)$");
                if (mH.Success)
                {
                    closeAllLists();
                    int level = mH.Groups[1].Value.Length + md.HeadingLevelOffset;
                    if (level < 1) level = 1;
                    if (level > 6) level = 6;
                    string hText = mH.Groups[2].Value.Trim();
                    sb.Append("<h").Append(level).Append(">")
                      .Append(FormatInline(hText, baseDir, sh, md, fnDefs))
                      .Append("</h").Append(level).AppendLine(">");
                    i++;
                    continue;
                }

                // Exam subtitle heuristic under H1
                if (md.EnableExamHeuristics && firstSubtitle && line.StartsWith("**科目代码："))
                {
                    closeAllLists();
                    sb.Append("<p class=\"subtitle\">").Append(FormatInline(line, baseDir, sh, md, fnDefs)).AppendLine("</p>");
                    firstSubtitle = false;
                    i++;
                    continue;
                }

                // List items (ordered / unordered / GFM task list, with nesting)
                int leadingSpaces = CountLeadingIndent(raw);
                Match mOl = Regex.Match(line, @"^(\d+)[.)]\s+(.*)$");
                if (mOl.Success)
                {
                    openListItem(leadingSpaces, true, false, false);
                    sb.Append(FormatInline(mOl.Groups[2].Value, baseDir, sh, md, fnDefs));
                    i++;
                    continue;
                }

                Match mUl = Regex.Match(line, @"^[-*+]\s+(.*)$");
                if (mUl.Success)
                {
                    string body = mUl.Groups[1].Value;
                    bool isTask = false;
                    bool isChecked = false;
                    if (md.EnableGfmTaskLists)
                    {
                        Match mTask = Regex.Match(body, @"^\[([ xX])\]\s+(.*)$");
                        if (mTask.Success)
                        {
                            isTask = true;
                            isChecked = (mTask.Groups[1].Value == "x" || mTask.Groups[1].Value == "X");
                            body = mTask.Groups[2].Value;
                        }
                    }
                    openListItem(leadingSpaces, false, isTask, isChecked);
                    sb.Append(FormatInline(body, baseDir, sh, md, fnDefs));
                    i++;
                    continue;
                }

                // Indented continuation in list item
                if (listStack.Count > 0 && leadingSpaces >= 2)
                {
                    sb.Append("<br>").Append(FormatInline(line, baseDir, sh, md, fnDefs));
                    i++;
                    continue;
                }

                closeAllLists();

                // Custom paragraph-level shading rules (keep shaded tags like 【考点】 as shaded paragraphs)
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
                    sb.Append("<p class=\"kw-para-").Append(matchedParaIdx).Append("\">")
                      .Append(FormatInline(line, baseDir, sh, md, fnDefs)).AppendLine("</p>");
                    i++;
                    continue;
                }

                // Custom multi-level heading recognition rules (e.g. 第X章 / 一、 / （一） / 1、 / 1.1 / 1.1.1)
                if (md.EnableCustomHeadingRules && md.HeadingRules != null && md.HeadingRules.Count > 0)
                {
                    MdHeadingRule matchedRule = null;
                    string renderHeadingText = line;
                    foreach (MdHeadingRule hr in md.HeadingRules)
                    {
                        if (!hr.Enabled || string.IsNullOrEmpty(hr.Pattern)) continue;
                        string candidate = line;
                        if (hr.StripBold)
                        {
                            Match mBold = Regex.Match(candidate, @"^\*\*(.+)\*\*$");
                            if (mBold.Success) candidate = mBold.Groups[1].Value.Trim();
                            else
                            {
                                Match mBold2 = Regex.Match(candidate, @"^__(.+)__$");
                                if (mBold2.Success) candidate = mBold2.Groups[1].Value.Trim();
                            }
                        }
                        if (hr.MaxLength > 0 && candidate.Length > hr.MaxLength) continue;
                        bool hit = false;
                        if (hr.MatchType == "prefix")
                            hit = candidate.StartsWith(hr.Pattern, StringComparison.Ordinal);
                        else if (hr.MatchType == "contains")
                            hit = candidate.IndexOf(hr.Pattern, StringComparison.Ordinal) >= 0;
                        else
                        {
                            try { hit = Regex.IsMatch(candidate, hr.Pattern); }
                            catch { hit = false; }
                        }
                        if (hit)
                        {
                            matchedRule = hr;
                            renderHeadingText = candidate;
                            break;
                        }
                    }
                    if (matchedRule != null)
                    {
                        int lvl = Math.Max(1, Math.Min(6, matchedRule.Level));
                        if (matchedRule.PageBreakBefore && sb.Length > 0)
                            sb.AppendLine("<div class=\"page-break\"></div>");
                        sb.Append("<h").Append(lvl).Append(" data-h-src=\"rule\">")
                          .Append(FormatInline(renderHeadingText, baseDir, sh, md, fnDefs))
                          .Append("</h").Append(lvl).AppendLine(">");
                        i++;
                        continue;
                    }
                }
                else if (md.EnableExamHeuristics && Regex.IsMatch(line, @"^\d+、") && line.Length < 120)
                {
                    // Legacy exam question heading fallback when custom heading rules are disabled
                    sb.Append("<h3 data-h-src=\"rule\">").Append(FormatInline(line, baseDir, sh, md, fnDefs)).AppendLine("</h3>");
                    i++;
                    continue;
                }

                sb.Append("<p>").Append(FormatInline(line, baseDir, sh, md, fnDefs)).AppendLine("</p>");
                i++;
            }

            closeAllLists();

            // Append footnotes section if present
            if (md.EnableFootnotes && fnOrder.Count > 0)
            {
                sb.AppendLine("<hr class=\"footnotes-sep\">");
                sb.AppendLine("<section class=\"footnotes\"><ol>");
                foreach (FootnoteDef fd in fnOrder)
                {
                    sb.Append("<li id=\"fn-").Append(WebUtility.HtmlEncode(fd.Id)).Append("\">")
                      .Append(FormatInline(fd.Text, baseDir, sh, md, null))
                      .AppendLine("</li>");
                }
                sb.AppendLine("</ol></section>");
            }

            return sb.ToString();
        }

        private static string FormatInline(string text, string baseDir, ShadingConfig sh, MdOptions md, Dictionary<string, FootnoteDef> fnDefs)
        {
            if (string.IsNullOrEmpty(text)) return "";
            Dictionary<string, string> tokens = new Dictionary<string, string>();
            Func<string, string> saveToken = delegate(string val)
            {
                string key = "@@MDPH" + tokens.Count + "@@";
                tokens[key] = val;
                return key;
            };

            // Inline code
            text = Regex.Replace(text, "`([^`]+)`", m => saveToken("<code>" + WebUtility.HtmlEncode(m.Groups[1].Value) + "</code>"));

            // Display/inline math protection
            text = Regex.Replace(text, @"\$\$([^$]+?)\$\$", m => saveToken(m.Value));
            text = Regex.Replace(text, @"(?<!\$)\$(?!\$)(.+?)(?<!\$)\$(?!\$)", m => saveToken(m.Value));
            if (md.EnableAltMathDelimiters)
            {
                text = Regex.Replace(text, @"\\\[(.+?)\\\]", m => saveToken(m.Value));
                text = Regex.Replace(text, @"\\\((.+?)\\\)", m => saveToken(m.Value));
            }

            // Obsidian embeds: ![[image.png]] or ![[image.png|300]]
            if (md.EnableObsidianEmbeds)
            {
                text = Regex.Replace(text, @"!\[\[([^\]]+)\]\]", m =>
                {
                    string inner = m.Groups[1].Value.Trim();
                    string target = inner;
                    string widthAttr = "";
                    int pipe = inner.IndexOf('|');
                    if (pipe >= 0)
                    {
                        target = inner.Substring(0, pipe).Trim();
                        string sz = inner.Substring(pipe + 1).Trim();
                        int wNum;
                        if (int.TryParse(sz, out wNum) && wNum > 0)
                            widthAttr = " style=\"max-width:" + wNum + "px;\"";
                    }
                    string src = ResolveImageSrc(target, baseDir, md.EmbedLocalImages);
                    if (!string.IsNullOrEmpty(src))
                        return saveToken("<img class=\"md-img\" src=\"" + src + "\" alt=\"" + WebUtility.HtmlEncode(target) + "\"" + widthAttr + ">");
                    return saveToken("<span class=\"wikilink-badge\">[" + WebUtility.HtmlEncode(target) + "]</span>");
                });
            }

            // Standard Markdown images: ![alt](url)
            text = Regex.Replace(text, @"!\[([^\]]*)\]\(([^)]+)\)", m =>
            {
                string alt = m.Groups[1].Value;
                string rawUrl = m.Groups[2].Value.Trim();
                // Strip optional title inside quotes: path "title"
                int spTitle = rawUrl.IndexOf(" \"", StringComparison.Ordinal);
                if (spTitle > 0) rawUrl = rawUrl.Substring(0, spTitle).Trim();
                string src = ResolveImageSrc(rawUrl, baseDir, md.EmbedLocalImages);
                return saveToken("<img class=\"md-img\" src=\"" + src + "\" alt=\"" + WebUtility.HtmlEncode(alt) + "\">");
            });

            // Obsidian wikilinks: [[target|alias]] or [[target]]
            if (md.WikilinkMode != "keep")
            {
                text = Regex.Replace(text, @"\[\[([^\]]+)\]\]", m =>
                {
                    string inner = m.Groups[1].Value.Trim();
                    string disp = inner;
                    int pipe = inner.IndexOf('|');
                    if (pipe >= 0) disp = inner.Substring(pipe + 1).Trim();
                    else
                    {
                        int hash = inner.IndexOf('#');
                        if (hash >= 0 && hash + 1 < inner.Length) disp = inner.Substring(hash + 1).Trim();
                    }
                    string enc = WebUtility.HtmlEncode(disp);
                    if (md.WikilinkMode == "highlight")
                        return saveToken("<span class=\"wikilink-badge\">" + enc + "</span>");
                    return saveToken(enc);
                });
            }

            // HTML line breaks
            text = Regex.Replace(text, @"<br\s*/?>", m => saveToken("<br>"), RegexOptions.IgnoreCase);

            // Safe inline HTML tags passthrough
            if (md.EnableSafeHtmlPassthrough)
            {
                text = Regex.Replace(text, @"</?(u|s|sub|sup|mark|center|b|i|em|strong|small|span|font|img)(\s+[^>]*)?>", m =>
                {
                    string tag = m.Value;
                    // Rewrite local src inside inline <img> tags when EmbedLocalImages is enabled
                    if (md.EmbedLocalImages && tag.StartsWith("<img", StringComparison.OrdinalIgnoreCase))
                    {
                        tag = Regex.Replace(tag, @"src\s*=\s*""([^""]+)""", sm =>
                        {
                            string resolved = ResolveImageSrc(sm.Groups[1].Value, baseDir, true);
                            return "src=\"" + resolved + "\"";
                        }, RegexOptions.IgnoreCase);
                    }
                    return saveToken(tag);
                }, RegexOptions.IgnoreCase);
            }

            // Links
            text = Regex.Replace(text, @"\[([^\]]+)\]\(([^)]+)\)", m =>
                saveToken("<a href=\"" + WebUtility.HtmlEncode(m.Groups[2].Value.Trim()) + "\">" + WebUtility.HtmlEncode(m.Groups[1].Value) + "</a>"));

            // Footnote references [^id]
            if (md.EnableFootnotes && fnDefs != null)
            {
                text = Regex.Replace(text, @"\[\^([A-Za-z0-9_-]+)\]", m =>
                {
                    string id = m.Groups[1].Value;
                    FootnoteDef fd;
                    if (fnDefs.TryGetValue(id, out fd))
                        return saveToken("<sup class=\"footnote-ref\"><a href=\"#fn-" + WebUtility.HtmlEncode(id) + "\">[" + fd.Number + "]</a></sup>");
                    return m.Value;
                });
            }

            // Encode remaining text
            text = WebUtility.HtmlEncode(text);

            // Inline emphasis, strikethrough, highlight, optional sub/sup
            text = Regex.Replace(text, @"\*\*\*([^*]+)\*\*\*", "<strong><em>$1</em></strong>");
            text = Regex.Replace(text, @"\*\*([^*]+)\*\*", "<strong>$1</strong>");
            text = Regex.Replace(text, @"__([^_]+)__", "<strong>$1</strong>");
            text = Regex.Replace(text, @"(?<!\*)\*([^*]+)\*(?!\*)", "<em>$1</em>");
            text = Regex.Replace(text, @"(?<![A-Za-z0-9_])_([^_]+)_(?![A-Za-z0-9_])", "<em>$1</em>");
            if (md.EnableStrikethrough)
                text = Regex.Replace(text, @"~~([^~]+)~~", "<del>$1</del>");
            if (md.EnableObsidianHighlight)
                text = Regex.Replace(text, @"==([^=]+)==", "<mark>$1</mark>");
            if (md.EnableSubSup)
            {
                text = Regex.Replace(text, @"\^([^\^\s]+)\^", "<sup>$1</sup>");
                text = Regex.Replace(text, @"(?<!~)~([^~\s]+)~(?!~)", "<sub>$1</sub>");
            }

            // Custom keyword rules (longest keyword first)
            if (sh != null && sh.Rules != null)
            {
                List<KeyValuePair<int, ShadingRule>> inlineRules = new List<KeyValuePair<int, ShadingRule>>();
                for (int ri = 0; ri < sh.Rules.Count; ri++)
                {
                    ShadingRule r = sh.Rules[ri];
                    if (r.Enabled && r.Mode == "inline" && !string.IsNullOrEmpty(r.Keyword))
                        inlineRules.Add(new KeyValuePair<int, ShadingRule>(ri, r));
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

            // Restore protected tokens (in reverse order so nested tokens restore cleanly)
            for (int ti = tokens.Count - 1; ti >= 0; ti--)
            {
                string key = "@@MDPH" + ti + "@@";
                string val;
                if (tokens.TryGetValue(key, out val))
                    text = text.Replace(key, val);
            }
            return text;
        }

        private static string StripCommentsOutsideCode(string mdText)
        {
            string[] lines = mdText.Split('\n');
            StringBuilder sb = new StringBuilder();
            bool inFence = false;
            bool inComment = false;
            for (int i = 0; i < lines.Length; i++)
            {
                string line = lines[i];
                string trim = line.Trim();
                if (!inComment && (trim.StartsWith("```") || trim.StartsWith("~~~")))
                {
                    inFence = !inFence;
                    sb.AppendLine(line);
                    continue;
                }
                if (inFence)
                {
                    sb.AppendLine(line);
                    continue;
                }
                if (inComment)
                {
                    int endIdx = line.IndexOf("%%", StringComparison.Ordinal);
                    if (endIdx >= 0)
                    {
                        inComment = false;
                        line = line.Substring(endIdx + 2);
                    }
                    else
                    {
                        continue;
                    }
                }
                // Strip complete inline %%...%%
                line = Regex.Replace(line, @"%%[^%]*?%%", "");
                // Check for start of multiline %%
                int startIdx = line.IndexOf("%%", StringComparison.Ordinal);
                if (startIdx >= 0)
                {
                    inComment = true;
                    line = line.Substring(0, startIdx);
                }
                sb.AppendLine(line);
            }
            return sb.ToString();
        }

        private static string BuildYamlCard(string yamlContent)
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("<div class=\"yaml-card\">");
            foreach (string rawLine in yamlContent.Split('\n'))
            {
                string line = rawLine.Trim();
                if (line.Length == 0 || line.StartsWith("#")) continue;
                int colon = line.IndexOf(':');
                if (colon > 0)
                {
                    string key = line.Substring(0, colon).Trim();
                    string val = line.Substring(colon + 1).Trim().Trim('"', '\'');
                    if (val.Length > 0)
                    {
                        sb.Append("<span class=\"yaml-item\"><strong>").Append(WebUtility.HtmlEncode(key))
                          .Append(":</strong> ").Append(WebUtility.HtmlEncode(val)).Append("</span> ");
                    }
                }
            }
            sb.Append("</div>");
            return sb.ToString();
        }

        private static string[] SplitTableRow(string line)
        {
            string t = line.Trim();
            if (t.StartsWith("|")) t = t.Substring(1);
            if (t.EndsWith("|") && !t.EndsWith(@"\|")) t = t.Substring(0, t.Length - 1);
            // Split on unescaped '|'
            List<string> cells = new List<string>();
            StringBuilder cur = new StringBuilder();
            for (int i = 0; i < t.Length; i++)
            {
                if (t[i] == '\\' && i + 1 < t.Length && t[i + 1] == '|')
                {
                    cur.Append('|');
                    i++;
                }
                else if (t[i] == '|')
                {
                    cells.Add(cur.ToString());
                    cur.Length = 0;
                }
                else
                {
                    cur.Append(t[i]);
                }
            }
            cells.Add(cur.ToString());
            return cells.ToArray();
        }

        private static int CountLeadingIndent(string raw)
        {
            int count = 0;
            foreach (char c in raw)
            {
                if (c == ' ') count++;
                else if (c == '\t') count += 4;
                else break;
            }
            return count;
        }

        private static string NormalizeCalloutType(string rawType)
        {
            switch (rawType)
            {
                case "note":
                case "info":
                case "abstract":
                case "summary":
                case "tldr":
                case "todo":
                    return "note";
                case "tip":
                case "hint":
                case "important":
                    return "tip";
                case "success":
                case "check":
                case "done":
                    return "success";
                case "warning":
                case "caution":
                case "attention":
                case "question":
                case "help":
                case "faq":
                    return "warning";
                case "danger":
                case "error":
                case "fail":
                case "failure":
                case "missing":
                case "bug":
                    return "danger";
                case "example":
                    return "example";
                case "quote":
                case "cite":
                    return "quote";
                default:
                    return "note";
            }
        }

        private static string GetCalloutDefaultTitle(string rawType)
        {
            switch (rawType)
            {
                case "note": return "笔记";
                case "info": return "信息";
                case "abstract":
                case "summary":
                case "tldr": return "摘要";
                case "todo": return "待办";
                case "tip":
                case "hint": return "提示";
                case "important": return "重要";
                case "success":
                case "check":
                case "done": return "结论";
                case "warning":
                case "caution":
                case "attention": return "注意";
                case "question":
                case "help":
                case "faq": return "思考";
                case "danger":
                case "error": return "警告";
                case "fail":
                case "failure": return "易错";
                case "bug": return "问题";
                case "example": return "示例";
                case "quote":
                case "cite": return "引用";
                default: return rawType.ToUpperInvariant();
            }
        }

        private static string ResolveImageSrc(string rawPath, string baseDir, bool embedLocal)
        {
            if (string.IsNullOrEmpty(rawPath)) return "";
            string p = rawPath.Trim();
            if (p.StartsWith("http://", StringComparison.OrdinalIgnoreCase)
                || p.StartsWith("https://", StringComparison.OrdinalIgnoreCase)
                || p.StartsWith("data:", StringComparison.OrdinalIgnoreCase))
            {
                return WebUtility.HtmlEncode(p);
            }

            if (embedLocal)
            {
                string decoded = p;
                try { decoded = Uri.UnescapeDataString(p); } catch { }
                decoded = decoded.Replace('/', Path.DirectorySeparatorChar);
                string candidate = null;
                if (File.Exists(decoded)) candidate = decoded;
                else if (!string.IsNullOrEmpty(baseDir))
                {
                    string rel = Path.Combine(baseDir, decoded);
                    if (File.Exists(rel)) candidate = rel;
                    else
                    {
                        // Also check common Obsidian attachment folders
                        string[] subDirs = new string[] { "attachments", "assets", "images", "img", "media" };
                        foreach (string sd in subDirs)
                        {
                            string sc = Path.Combine(baseDir, sd, Path.GetFileName(decoded));
                            if (File.Exists(sc)) { candidate = sc; break; }
                        }
                    }
                }
                if (candidate != null)
                {
                    try
                    {
                        byte[] bytes = File.ReadAllBytes(candidate);
                        string mime = GetMimeType(candidate);
                        return "data:" + mime + ";base64," + Convert.ToBase64String(bytes);
                    }
                    catch { }
                }
            }
            return WebUtility.HtmlEncode(p);
        }

        private static string GetMimeType(string filePath)
        {
            string ext = (Path.GetExtension(filePath) ?? "").ToLowerInvariant();
            switch (ext)
            {
                case ".jpg":
                case ".jpeg": return "image/jpeg";
                case ".gif": return "image/gif";
                case ".webp": return "image/webp";
                case ".svg": return "image/svg+xml";
                case ".bmp": return "image/bmp";
                default: return "image/png";
            }
        }
    }

    public class MdOptionsDialog : Form
    {
        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        private readonly MdOptions opts;
        private readonly ThemePalette theme;
        private readonly string sampleMdPath;
        public MdOptions ResultOptions { get { return opts; } }

        private DarkComboBox cmbPreset, cmbYaml, cmbWiki;
        private DarkCheckBox chkCallout, chkHighlight, chkComments, chkEmbeds;
        private DarkCheckBox chkTaskList, chkStrike, chkFootnotes, chkTableAlign, chkNestedList;
        private DarkCheckBox chkAltMath, chkLocalImg, chkImgCenter, chkSafeHtml, chkExamHeur, chkSubSup;
        private DarkNumberBox numImgMaxW;
        private DarkCheckBox chkCustomHeadings;
        private DarkComboBox cmbHeadingOffset;
        private DarkButton btnEditHeadingRules;
        private bool loadingUi = false;

        public MdOptionsDialog(MdOptions source, string sampleMd, ThemePalette t)
        {
            opts = (source ?? MdOptions.CreateDefault()).Clone();
            sampleMdPath = sampleMd ?? "";
            theme = t ?? ThemePalette.CreateDark();
            BuildUi();
            ApplyToUi(opts);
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
            this.Text = "Markdown 解析规则与方言预设";
            this.Size = new Size(740, 640);
            this.MinimumSize = new Size(690, 580);
            this.StartPosition = FormStartPosition.CenterParent;
            this.FormBorderStyle = FormBorderStyle.Sizable;
            this.Font = new Font("Microsoft YaHei UI", 9f, FontStyle.Regular);
            this.BackColor = theme.BgMain;
            this.ForeColor = theme.TextMain;

            // Top: Preset bar
            Panel topPanel = new Panel();
            topPanel.Dock = DockStyle.Top;
            topPanel.Height = 56;
            topPanel.BackColor = theme.BgPanel;
            topPanel.Padding = new Padding(14, 12, 14, 10);

            Label lblPreset = new Label();
            lblPreset.Text = "MD 方言预设：";
            lblPreset.AutoSize = true;
            lblPreset.ForeColor = theme.TextMain;
            lblPreset.Font = new Font("Microsoft YaHei UI", 9f, FontStyle.Bold);
            lblPreset.Location = new Point(14, 17);

            cmbPreset = new DarkComboBox();
            cmbPreset.Items.AddRange(new object[] { "考研真题 / 讲义", "Obsidian 笔记", "标准 GFM (GitHub)", "学术 / Pandoc", "自定义" });
            cmbPreset.Location = new Point(116, 13);
            cmbPreset.Width = 190;
            cmbPreset.ApplyColors(theme.BgInput, theme.SpinnerBg, theme.Border, theme.TextMain, theme.BtnPrimary);
            cmbPreset.SelectedIndexChanged += delegate
            {
                if (loadingUi) return;
                string pid = GetPresetIdFromIndex(cmbPreset.SelectedIndex);
                if (pid != "custom")
                {
                    MdOptions p = MdOptions.CreatePreset(pid);
                    CopyOptions(p, opts);
                    ApplyToUi(opts);
                }
            };

            DarkButton btnAnalyze = MakeBtn("预检当前 MD 文件", 146, false);
            btnAnalyze.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnAnalyze.Location = new Point(topPanel.Width - 160, 11);
            topPanel.Resize += delegate { btnAnalyze.Location = new Point(Math.Max(320, topPanel.Width - 160), 11); };
            btnAnalyze.Click += delegate { RunAnalyze(); };

            topPanel.Controls.AddRange(new Control[] { lblPreset, cmbPreset, btnAnalyze });

            // Bottom buttons
            Panel bottomPanel = new Panel();
            bottomPanel.Dock = DockStyle.Bottom;
            bottomPanel.Height = 52;
            bottomPanel.BackColor = theme.BgPanel;
            bottomPanel.Padding = new Padding(14, 10, 14, 10);

            DarkButton btnReset = MakeBtn("恢复默认", 96, false);
            btnReset.Dock = DockStyle.Left;
            btnReset.Click += delegate
            {
                MdOptions d = MdOptions.CreateDefault();
                CopyOptions(d, opts);
                ApplyToUi(opts);
            };

            FlowLayoutPanel rightAct = new FlowLayoutPanel();
            rightAct.Dock = DockStyle.Right;
            rightAct.AutoSize = true;
            rightAct.FlowDirection = FlowDirection.LeftToRight;
            rightAct.WrapContents = false;

            DarkButton btnOk = MakeBtn("保存", 86, true);
            btnOk.Margin = new Padding(0, 0, 8, 0);
            btnOk.Click += delegate
            {
                ReadFromUi(opts);
                this.DialogResult = DialogResult.OK;
                this.Close();
            };

            DarkButton btnCancel = MakeBtn("取消", 76, false);
            btnCancel.Click += delegate
            {
                this.DialogResult = DialogResult.Cancel;
                this.Close();
            };

            DarkButton btnMdHelp = RuleHelpDrawer.Attach(this, theme, "md", 350);
            btnMdHelp.Height = 30;
            btnMdHelp.Margin = new Padding(0, 0, 8, 0);

            rightAct.Controls.Add(btnMdHelp);
            rightAct.Controls.Add(btnOk);
            rightAct.Controls.Add(btnCancel);
            bottomPanel.Controls.Add(btnReset);
            bottomPanel.Controls.Add(rightAct);

            // Center grouped options
            Panel center = new Panel();
            center.Dock = DockStyle.Fill;
            center.Padding = new Padding(14, 10, 14, 10);
            center.AutoScroll = true;

            // Group 1: Frontmatter & Obsidian
            DarkGroupBox grpObs = MakeGroup("文档头与 Obsidian 扩展语法", 142);
            Panel obsRows = new Panel { Dock = DockStyle.Fill, Padding = new Padding(10, 18, 10, 6) };

            FlowLayoutPanel obsR1 = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 34, WrapContents = false };
            Label lblYaml = MakeSubLabel("YAML 文档头 (---)：");
            cmbYaml = new DarkComboBox();
            cmbYaml.Items.AddRange(new object[] { "隐藏忽略", "渲染为顶部信息卡", "原样保留" });
            cmbYaml.Width = 148;
            cmbYaml.Margin = new Padding(0, 1, 20, 0);
            cmbYaml.ApplyColors(theme.BgInput, theme.SpinnerBg, theme.Border, theme.TextMain, theme.BtnPrimary);
            cmbYaml.SelectedIndexChanged += MarkCustom;

            Label lblWiki = MakeSubLabel("双链 [[...]]：");
            cmbWiki = new DarkComboBox();
            cmbWiki.Items.AddRange(new object[] { "转为纯文本", "淡蓝高亮徽标", "原样保留" });
            cmbWiki.Width = 132;
            cmbWiki.Margin = new Padding(0, 1, 0, 0);
            cmbWiki.ApplyColors(theme.BgInput, theme.SpinnerBg, theme.Border, theme.TextMain, theme.BtnPrimary);
            cmbWiki.SelectedIndexChanged += MarkCustom;
            obsR1.Controls.AddRange(new Control[] { lblYaml, cmbYaml, lblWiki, cmbWiki });

            FlowLayoutPanel obsR2 = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = true, Padding = new Padding(0, 6, 0, 0) };
            chkCallout = MakeCheck("Callout 提示块 (> [!NOTE]/[!TIP]/[!WARNING])");
            chkHighlight = MakeCheck("荧光高亮 (==text==)");
            chkComments = MakeCheck("隐藏注释 (%%...%%)");
            chkEmbeds = MakeCheck("嵌入图片 (![[img.png]])");
            obsR2.Controls.AddRange(new Control[] { chkCallout, chkHighlight, chkComments, chkEmbeds });

            obsRows.Controls.Add(obsR2);
            obsRows.Controls.Add(obsR1);
            grpObs.Controls.Add(obsRows);

            // Group 2: GFM & structure
            DarkGroupBox grpGfm = MakeGroup("GFM 通用扩展与排版结构", 118);
            FlowLayoutPanel gfmFl = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = true, Padding = new Padding(10, 20, 10, 6) };
            chkTaskList = MakeCheck("任务列表 (- [ ] / - [x])");
            chkStrike = MakeCheck("删除线 (~~text~~)");
            chkFootnotes = MakeCheck("脚注引用与底部脚注 ([^1])");
            chkTableAlign = MakeCheck("表格列对齐 (:---: / ---:)");
            chkNestedList = MakeCheck("多级缩进嵌套列表");
            chkExamHeur = MakeCheck("考研真题识别 (1、题干转小标题 / 科目代码副标题)");
            gfmFl.Controls.AddRange(new Control[] { chkTaskList, chkStrike, chkFootnotes, chkTableAlign, chkNestedList, chkExamHeur });
            grpGfm.Controls.Add(gfmFl);

            // Group 3: Math, images & HTML
            DarkGroupBox grpRes = MakeGroup("公式定界符、图片与 HTML 兼容", 148);
            FlowLayoutPanel resFl = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = true, Padding = new Padding(10, 20, 10, 6) };
            chkAltMath = MakeCheck("兼容 \\(...\\) 与 \\[...\\] 公式定界符");
            chkLocalImg = MakeCheck("相对路径本地图片自动 Base64 内嵌");
            chkSafeHtml = MakeCheck("透传常用 HTML 标签 (<u>/<center>/<font>/<details>/<img>)");
            chkSubSup = MakeCheck("学术上下标 (^sup^ / ~sub~)");
            Label lblImgW = MakeSubLabel("图片最大宽度(%):");
            numImgMaxW = new DarkNumberBox(10m, 100m, 5m, 0, 80m, 64);
            numImgMaxW.Margin = new Padding(0, 1, 14, 4);
            numImgMaxW.ApplyColors(theme.BgInput, theme.TextMain, theme.SpinnerBg, theme.SpinnerHover, theme.SpinnerArrow, theme.Border);
            chkImgCenter = MakeCheck("图片居中显示");
            resFl.Controls.AddRange(new Control[] { chkAltMath, chkLocalImg, chkSafeHtml, chkSubSup, lblImgW, numImgMaxW, chkImgCenter });
            grpRes.Controls.Add(resFl);

            // Group 4: Multi-level heading recognition
            DarkGroupBox grpHead = MakeGroup("多级标题识别规则（无 # 号的章节 / 一、 / （一） / 1、 / 1.1 等）", 82);
            FlowLayoutPanel headFl = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false, Padding = new Padding(10, 22, 10, 6) };
            chkCustomHeadings = MakeCheck("启用多级标题识别规则");
            chkCustomHeadings.Margin = new Padding(0, 5, 16, 0);

            Label lblOff = MakeSubLabel("#标题层级偏移：");
            cmbHeadingOffset = new DarkComboBox();
            cmbHeadingOffset.Items.AddRange(new object[] { "-2（升2级）", "-1（升1级）", "0（不偏移）", "+1（降1级）", "+2（降2级）" });
            cmbHeadingOffset.Width = 116;
            cmbHeadingOffset.Margin = new Padding(0, 2, 16, 0);
            cmbHeadingOffset.ApplyColors(theme.BgInput, theme.SpinnerBg, theme.Border, theme.TextMain, theme.BtnPrimary);
            cmbHeadingOffset.SelectedIndexChanged += MarkCustom;

            btnEditHeadingRules = MakeBtn("编辑标题规则...", 136, false);
            btnEditHeadingRules.Height = 28;
            btnEditHeadingRules.Margin = new Padding(0, 1, 0, 0);
            btnEditHeadingRules.Click += delegate
            {
                using (MdHeadingRulesDialog hd = new MdHeadingRulesDialog(opts.HeadingRules, opts.Preset, theme))
                {
                    if (hd.ShowDialog(this) == DialogResult.OK)
                    {
                        opts.HeadingRules = hd.ResultRules;
                        UpdateHeadingRuleBtnText();
                    }
                }
            };
            headFl.Controls.AddRange(new Control[] { chkCustomHeadings, lblOff, cmbHeadingOffset, btnEditHeadingRules });
            grpHead.Controls.Add(headFl);

            Label lblNote = new Label();
            lblNote.Text = "提示：若不同来源的 .md 格式混杂，可先点击右上角「预检当前 MD 文件」。多级标题规则支持正则/前缀/包含、去加粗匹配及标题前分页。";
            lblNote.Dock = DockStyle.Top;
            lblNote.Height = 40;
            lblNote.Padding = new Padding(2, 6, 2, 0);
            lblNote.ForeColor = theme.TextMuted;
            lblNote.Font = new Font("Microsoft YaHei UI", 8.5f, FontStyle.Regular);

            center.Controls.Add(lblNote);
            center.Controls.Add(grpHead);
            center.Controls.Add(grpRes);
            center.Controls.Add(grpGfm);
            center.Controls.Add(grpObs);

            this.Controls.Add(center);
            this.Controls.Add(topPanel);
            this.Controls.Add(bottomPanel);
        }

        private void RunAnalyze()
        {
            string target = sampleMdPath;
            if (string.IsNullOrEmpty(target) || !File.Exists(target))
            {
                using (OpenFileDialog ofd = new OpenFileDialog())
                {
                    ofd.Title = "选择一个要预检的 Markdown 文件";
                    ofd.Filter = "Markdown 文件 (*.md)|*.md|所有文件 (*.*)|*.*";
                    if (ofd.ShowDialog(this) != DialogResult.OK) return;
                    target = ofd.FileName;
                }
            }
            try
            {
                string text;
                try { text = File.ReadAllText(target, Encoding.UTF8); }
                catch { text = File.ReadAllText(target, Encoding.Default); }
                MdAnalysisReport rep = MdAnalyzer.Analyze(text);
                string msg = rep.BuildSummaryText(Path.GetFileName(target)) + "\n是否立即应用推荐预设？";
                if (MessageBox.Show(this, msg, "Markdown 语法预检结果", MessageBoxButtons.YesNo, MessageBoxIcon.Information) == DialogResult.Yes)
                {
                    MdOptions p = MdOptions.CreatePreset(rep.SuggestedPreset);
                    CopyOptions(p, opts);
                    ApplyToUi(opts);
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "预检失败：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private void MarkCustom(object sender, EventArgs e)
        {
            if (loadingUi) return;
            loadingUi = true;
            try
            {
                opts.Preset = "custom";
                cmbPreset.SelectedIndex = 4;
            }
            finally { loadingUi = false; }
        }

        private static string GetPresetIdFromIndex(int idx)
        {
            switch (idx)
            {
                case 1: return "obsidian";
                case 2: return "gfm";
                case 3: return "academic";
                case 4: return "custom";
                default: return "exam";
            }
        }

        private static int GetIndexFromPresetId(string id)
        {
            switch (id)
            {
                case "obsidian": return 1;
                case "gfm": return 2;
                case "academic": return 3;
                case "custom": return 4;
                default: return 0;
            }
        }

        private void ApplyToUi(MdOptions o)
        {
            loadingUi = true;
            try
            {
                cmbPreset.SelectedIndex = GetIndexFromPresetId(o.Preset);
                cmbYaml.SelectedIndex = (o.YamlMode == "card") ? 1 : (o.YamlMode == "keep" ? 2 : 0);
                cmbWiki.SelectedIndex = (o.WikilinkMode == "highlight") ? 1 : (o.WikilinkMode == "keep" ? 2 : 0);
                chkCallout.Checked = o.EnableObsidianCallouts;
                chkHighlight.Checked = o.EnableObsidianHighlight;
                chkComments.Checked = o.StripObsidianComments;
                chkEmbeds.Checked = o.EnableObsidianEmbeds;
                chkTaskList.Checked = o.EnableGfmTaskLists;
                chkStrike.Checked = o.EnableStrikethrough;
                chkFootnotes.Checked = o.EnableFootnotes;
                chkTableAlign.Checked = o.EnableTableAlignment;
                chkNestedList.Checked = o.EnableNestedLists;
                chkAltMath.Checked = o.EnableAltMathDelimiters;
                chkLocalImg.Checked = o.EmbedLocalImages;
                numImgMaxW.Value = Math.Max(10m, Math.Min(100m, (decimal)o.ImageMaxWidthPercent));
                chkImgCenter.Checked = o.ImageCenter;
                chkSafeHtml.Checked = o.EnableSafeHtmlPassthrough;
                chkExamHeur.Checked = o.EnableExamHeuristics;
                chkSubSup.Checked = o.EnableSubSup;
                chkCustomHeadings.Checked = o.EnableCustomHeadingRules;
                cmbHeadingOffset.SelectedIndex = Math.Max(0, Math.Min(4, o.HeadingLevelOffset + 2));
                UpdateHeadingRuleBtnText();
            }
            finally { loadingUi = false; }
        }

        private void UpdateHeadingRuleBtnText()
        {
            int total = opts.HeadingRules != null ? opts.HeadingRules.Count : 0;
            int enabled = 0;
            if (opts.HeadingRules != null)
            {
                foreach (MdHeadingRule r in opts.HeadingRules) if (r.Enabled) enabled++;
            }
            btnEditHeadingRules.Text = string.Format("编辑标题规则 ({0}/{1})", enabled, total);
        }

        private void ReadFromUi(MdOptions o)
        {
            o.Preset = GetPresetIdFromIndex(cmbPreset.SelectedIndex);
            o.YamlMode = (cmbYaml.SelectedIndex == 1) ? "card" : (cmbYaml.SelectedIndex == 2 ? "keep" : "hide");
            o.WikilinkMode = (cmbWiki.SelectedIndex == 1) ? "highlight" : (cmbWiki.SelectedIndex == 2 ? "keep" : "text");
            o.EnableObsidianCallouts = chkCallout.Checked;
            o.EnableObsidianHighlight = chkHighlight.Checked;
            o.StripObsidianComments = chkComments.Checked;
            o.EnableObsidianEmbeds = chkEmbeds.Checked;
            o.EnableGfmTaskLists = chkTaskList.Checked;
            o.EnableStrikethrough = chkStrike.Checked;
            o.EnableFootnotes = chkFootnotes.Checked;
            o.EnableTableAlignment = chkTableAlign.Checked;
            o.EnableNestedLists = chkNestedList.Checked;
            o.EnableAltMathDelimiters = chkAltMath.Checked;
            o.EmbedLocalImages = chkLocalImg.Checked;
            o.ImageMaxWidthPercent = (int)numImgMaxW.Value;
            o.ImageCenter = chkImgCenter.Checked;
            o.EnableSafeHtmlPassthrough = chkSafeHtml.Checked;
            o.EnableExamHeuristics = chkExamHeur.Checked;
            o.EnableSubSup = chkSubSup.Checked;
            o.EnableCustomHeadingRules = chkCustomHeadings.Checked;
            o.HeadingLevelOffset = cmbHeadingOffset.SelectedIndex - 2;
        }

        private static void CopyOptions(MdOptions src, MdOptions dst)
        {
            dst.Preset = src.Preset;
            dst.YamlMode = src.YamlMode;
            dst.EnableObsidianCallouts = src.EnableObsidianCallouts;
            dst.WikilinkMode = src.WikilinkMode;
            dst.EnableObsidianHighlight = src.EnableObsidianHighlight;
            dst.StripObsidianComments = src.StripObsidianComments;
            dst.EnableObsidianEmbeds = src.EnableObsidianEmbeds;
            dst.EnableGfmTaskLists = src.EnableGfmTaskLists;
            dst.EnableStrikethrough = src.EnableStrikethrough;
            dst.EnableFootnotes = src.EnableFootnotes;
            dst.EnableTableAlignment = src.EnableTableAlignment;
            dst.EnableNestedLists = src.EnableNestedLists;
            dst.EnableAltMathDelimiters = src.EnableAltMathDelimiters;
            dst.EmbedLocalImages = src.EmbedLocalImages;
            dst.ImageMaxWidthPercent = src.ImageMaxWidthPercent;
            dst.ImageCenter = src.ImageCenter;
            dst.EnableSafeHtmlPassthrough = src.EnableSafeHtmlPassthrough;
            dst.EnableExamHeuristics = src.EnableExamHeuristics;
            dst.EnableSubSup = src.EnableSubSup;
            dst.EnableCustomHeadingRules = src.EnableCustomHeadingRules;
            dst.HeadingLevelOffset = src.HeadingLevelOffset;
            dst.HeadingRules = new List<MdHeadingRule>();
            if (src.HeadingRules != null)
            {
                foreach (MdHeadingRule r in src.HeadingRules) dst.HeadingRules.Add(r.Clone());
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
            g.Margin = new Padding(0, 0, 0, 10);
            return g;
        }

        private Label MakeSubLabel(string text)
        {
            Label l = new Label();
            l.Text = text;
            l.AutoSize = true;
            l.ForeColor = theme.TextSub;
            l.Margin = new Padding(0, 5, 4, 0);
            return l;
        }

        private DarkCheckBox MakeCheck(string text)
        {
            DarkCheckBox cb = new DarkCheckBox();
            cb.Text = text;
            cb.AutoSize = true;
            cb.Margin = new Padding(0, 2, 18, 6);
            cb.ForeColor = theme.TextMain;
            cb.BoxBg = theme.CheckBg;
            cb.BoxHoverBg = theme.CheckHoverBg;
            cb.BoxBorder = theme.CheckBorder;
            cb.BoxHoverBorder = theme.CheckHoverBorder;
            cb.CheckedBg = theme.BtnPrimary;
            cb.CheckedChanged += MarkCustom;
            return cb;
        }

        private DarkButton MakeBtn(string text, int w, bool primary)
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

    public class MdHeadingRulesDialog : Form
    {
        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        private readonly List<MdHeadingRule> rules = new List<MdHeadingRule>();
        private readonly string presetId;
        private readonly ThemePalette theme;
        public List<MdHeadingRule> ResultRules { get { return rules; } }
        private ListBox ruleList;

        public MdHeadingRulesDialog(List<MdHeadingRule> source, string preset, ThemePalette t)
        {
            if (source != null)
            {
                foreach (MdHeadingRule r in source) rules.Add(r.Clone());
            }
            presetId = string.IsNullOrEmpty(preset) ? "exam" : preset;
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
                    DwmSetWindowAttribute(this.Handle, 19, ref useDark, sizeof(int));
            }
            catch { }
        }

        private void BuildUi()
        {
            this.Text = "自定义 Markdown 多级标题识别规则";
            this.Size = new Size(760, 490);
            this.MinimumSize = new Size(680, 420);
            this.StartPosition = FormStartPosition.CenterParent;
            this.Font = new Font("Microsoft YaHei UI", 9f, FontStyle.Regular);
            this.BackColor = theme.BgMain;
            this.ForeColor = theme.TextMain;

            Panel bottomPanel = new Panel { Dock = DockStyle.Bottom, Height = 52, BackColor = theme.BgPanel, Padding = new Padding(14, 10, 14, 10) };
            DarkButton btnRestore = MakeBtn("载入默认规则", 118, false);
            btnRestore.Dock = DockStyle.Left;
            btnRestore.Click += delegate
            {
                rules.Clear();
                string p = (presetId == "custom") ? "exam" : presetId;
                rules.AddRange(MdOptions.CreateDefaultHeadingRules(p));
                RefreshList();
            };

            FlowLayoutPanel rightAct = new FlowLayoutPanel { Dock = DockStyle.Right, AutoSize = true, WrapContents = false };
            DarkButton btnOk = MakeBtn("保存", 86, true);
            btnOk.Margin = new Padding(0, 0, 8, 0);
            btnOk.Click += delegate { this.DialogResult = DialogResult.OK; this.Close(); };
            DarkButton btnCancel = MakeBtn("取消", 76, false);
            btnCancel.Click += delegate { this.DialogResult = DialogResult.Cancel; this.Close(); };
            DarkButton btnHdHelp = RuleHelpDrawer.Attach(this, theme, "md_heading", 350);
            btnHdHelp.Height = 30;
            btnHdHelp.Margin = new Padding(0, 0, 8, 0);

            rightAct.Controls.AddRange(new Control[] { btnHdHelp, btnOk, btnCancel });
            bottomPanel.Controls.Add(btnRestore);
            bottomPanel.Controls.Add(rightAct);

            Panel center = new Panel { Dock = DockStyle.Fill, Padding = new Padding(14, 10, 14, 10) };
            Label lblTip = new Label
            {
                Text = "按从上到下顺序匹配，首条命中生效（双击编辑）。可将如「第1章」「一、」「（一）」「1、」「1.1」「**二、**」识别为 H1~H6。",
                Dock = DockStyle.Top,
                Height = 24,
                ForeColor = theme.TextSub
            };

            Panel side = new Panel { Dock = DockStyle.Right, Width = 104, Padding = new Padding(10, 0, 0, 0) };
            int y = 0;
            DarkButton btnAdd = MakeBtn("新增规则", 92, true); btnAdd.Location = new Point(10, y); y += 36;
            btnAdd.Click += delegate
            {
                MdHeadingRule nr = new MdHeadingRule { Enabled = true, Level = 2, MatchType = "regex", Pattern = @"^[一二三四五六七八九十]+、", MaxLength = 60, StripBold = true, Note = "自定义标题" };
                using (MdHeadingRuleEditDialog ed = new MdHeadingRuleEditDialog(nr, theme, true))
                {
                    if (ed.ShowDialog(this) == DialogResult.OK)
                    {
                        rules.Add(nr);
                        RefreshList();
                        ruleList.SelectedIndex = rules.Count - 1;
                    }
                }
            };
            DarkButton btnEdit = MakeBtn("编辑规则", 92, false); btnEdit.Location = new Point(10, y); y += 36;
            btnEdit.Click += delegate { EditSelected(); };
            DarkButton btnCopy = MakeBtn("复制规则", 92, false); btnCopy.Location = new Point(10, y); y += 36;
            btnCopy.Click += delegate
            {
                int idx = ruleList.SelectedIndex;
                if (idx < 0 || idx >= rules.Count) return;
                MdHeadingRule clone = rules[idx].Clone();
                using (MdHeadingRuleEditDialog ed = new MdHeadingRuleEditDialog(clone, theme, true))
                {
                    ed.Text = "复制多级标题规则";
                    if (ed.ShowDialog(this) == DialogResult.OK)
                    {
                        rules.Insert(idx + 1, clone);
                        RefreshList();
                        ruleList.SelectedIndex = idx + 1;
                    }
                }
            };
            DarkButton btnUp = MakeBtn("上移", 92, false); btnUp.Location = new Point(10, y); y += 36;
            btnUp.Click += delegate
            {
                int idx = ruleList.SelectedIndex;
                if (idx > 0 && idx < rules.Count)
                {
                    MdHeadingRule tmp = rules[idx];
                    rules[idx] = rules[idx - 1];
                    rules[idx - 1] = tmp;
                    RefreshList();
                    ruleList.SelectedIndex = idx - 1;
                }
            };
            DarkButton btnDown = MakeBtn("下移", 92, false); btnDown.Location = new Point(10, y); y += 36;
            btnDown.Click += delegate
            {
                int idx = ruleList.SelectedIndex;
                if (idx >= 0 && idx < rules.Count - 1)
                {
                    MdHeadingRule tmp = rules[idx];
                    rules[idx] = rules[idx + 1];
                    rules[idx + 1] = tmp;
                    RefreshList();
                    ruleList.SelectedIndex = idx + 1;
                }
            };
            DarkButton btnToggle = MakeBtn("启用/停用", 92, false); btnToggle.Location = new Point(10, y); y += 36;
            btnToggle.Click += delegate
            {
                int idx = ruleList.SelectedIndex;
                if (idx >= 0 && idx < rules.Count)
                {
                    rules[idx].Enabled = !rules[idx].Enabled;
                    RefreshList();
                    ruleList.SelectedIndex = idx;
                }
            };
            DarkButton btnDel = MakeBtn("删除规则", 92, false); btnDel.Location = new Point(10, y);
            btnDel.Click += delegate
            {
                int idx = ruleList.SelectedIndex;
                if (idx >= 0 && idx < rules.Count)
                {
                    rules.RemoveAt(idx);
                    RefreshList();
                    if (rules.Count > 0) ruleList.SelectedIndex = Math.Min(idx, rules.Count - 1);
                }
            };
            side.Controls.AddRange(new Control[] { btnAdd, btnEdit, btnCopy, btnUp, btnDown, btnToggle, btnDel });

            ruleList = new ListBox
            {
                Dock = DockStyle.Fill,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = theme.BgInput,
                ForeColor = theme.TextMain,
                Font = new Font("Microsoft YaHei UI", 9.0f, FontStyle.Regular),
                ItemHeight = 24
            };
            ruleList.DoubleClick += delegate { EditSelected(); };

            Panel listArea = new Panel { Dock = DockStyle.Fill };
            listArea.Controls.Add(ruleList);
            listArea.Controls.Add(side);

            center.Controls.Add(listArea);
            center.Controls.Add(lblTip);

            this.Controls.Add(center);
            this.Controls.Add(bottomPanel);
            RefreshList();
        }

        private void EditSelected()
        {
            int idx = ruleList.SelectedIndex;
            if (idx < 0 || idx >= rules.Count) return;
            using (MdHeadingRuleEditDialog ed = new MdHeadingRuleEditDialog(rules[idx], theme, false))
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
            foreach (MdHeadingRule r in rules)
            {
                string st = r.Enabled ? "[启用]" : "[停用]";
                string mt = r.MatchType == "prefix" ? "前缀" : (r.MatchType == "contains" ? "包含" : "正则");
                string len = r.MaxLength > 0 ? ("≤" + r.MaxLength + "字") : "不限长";
                string pb = r.PageBreakBefore ? " | 分页" : "";
                string note = string.IsNullOrWhiteSpace(r.Note) ? "" : ("  (" + r.Note + ")");
                ruleList.Items.Add(string.Format("{0}  H{1}  |  {2}  |  {3}  |  {4}{5}{6}", st, r.Level, mt, r.Pattern, len, pb, note));
            }
        }

        private DarkButton MakeBtn(string text, int w, bool primary)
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

    public class MdHeadingRuleEditDialog : Form
    {
        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        private readonly MdHeadingRule rule;
        private readonly ThemePalette theme;
        private DarkComboBox cmbLevel, cmbType;
        private TextBox txtPattern, txtNote;
        private DarkNumberBox numMaxLen;
        private DarkCheckBox chkEnabled, chkStripBold, chkPbBefore;

        public MdHeadingRuleEditDialog(MdHeadingRule target, ThemePalette t, bool isNew)
        {
            rule = target;
            theme = t ?? ThemePalette.CreateDark();
            this.Text = isNew ? "新增多级标题规则" : "编辑多级标题规则";
            this.Size = new Size(490, 345);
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
                    DwmSetWindowAttribute(this.Handle, 19, ref useDark, sizeof(int));
            }
            catch { }
        }

        private void BuildUi()
        {
            int y = 18;
            AddLabel("目标级别：", 20, y + 3);
            cmbLevel = new DarkComboBox();
            cmbLevel.Items.AddRange(new object[] { "H1（一级标题）", "H2（二级标题）", "H3（三级标题）", "H4（四级标题）", "H5（五级标题）", "H6（六级标题）" });
            cmbLevel.SelectedIndex = Math.Max(0, Math.Min(5, rule.Level - 1));
            cmbLevel.Location = new Point(112, y);
            cmbLevel.Width = 160;
            cmbLevel.ApplyColors(theme.BgInput, theme.SpinnerBg, theme.Border, theme.TextMain, theme.BtnPrimary);
            this.Controls.Add(cmbLevel);

            AddLabel("匹配方式：", 286, y + 3);
            cmbType = new DarkComboBox();
            cmbType.Items.AddRange(new object[] { "正则", "前缀", "包含" });
            cmbType.SelectedIndex = rule.MatchType == "prefix" ? 1 : (rule.MatchType == "contains" ? 2 : 0);
            cmbType.Location = new Point(360, y);
            cmbType.Width = 96;
            cmbType.ApplyColors(theme.BgInput, theme.SpinnerBg, theme.Border, theme.TextMain, theme.BtnPrimary);
            this.Controls.Add(cmbType);
            y += 38;

            AddLabel("匹配规则：", 20, y + 3);
            txtPattern = AddBox(rule.Pattern, 112, y, 344);
            y += 38;

            AddLabel("最大字数：", 20, y + 3);
            numMaxLen = new DarkNumberBox(0m, 300m, 10m, 0, rule.MaxLength, 80);
            numMaxLen.Location = new Point(112, y);
            numMaxLen.ApplyColors(theme.BgInput, theme.TextMain, theme.SpinnerBg, theme.SpinnerHover, theme.SpinnerArrow, theme.Border);
            this.Controls.Add(numMaxLen);
            AddLabel("（0 表示不限长度，建议 60~120 防误判正文）", 200, y + 3);
            y += 38;

            AddLabel("备注说明：", 20, y + 3);
            txtNote = AddBox(rule.Note, 112, y, 344);
            y += 38;

            chkEnabled = MakeCheck("启用", rule.Enabled, 112, y);
            chkStripBold = MakeCheck("忽略外层 **加粗**", rule.StripBold, 186, y);
            chkPbBefore = MakeCheck("标题前自动分页", rule.PageBreakBefore, 336, y);
            y += 42;

            DarkButton btnOk = new DarkButton
            {
                Text = "确定",
                Size = new Size(80, 30),
                Location = new Point(288, y),
                BackColor = theme.BtnPrimary,
                ForeColor = Color.White,
                FlatStyle = FlatStyle.Flat
            };
            btnOk.FlatAppearance.BorderSize = 0;
            btnOk.Click += delegate
            {
                string pat = txtPattern.Text.Trim();
                if (string.IsNullOrEmpty(pat))
                {
                    MessageBox.Show(this, "匹配规则不能为空。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }
                string mt = cmbType.SelectedIndex == 1 ? "prefix" : (cmbType.SelectedIndex == 2 ? "contains" : "regex");
                if (mt == "regex")
                {
                    try { Regex.IsMatch("", pat); }
                    catch (Exception ex)
                    {
                        MessageBox.Show(this, "正则表达式语法有误：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
                        return;
                    }
                }
                rule.Level = cmbLevel.SelectedIndex + 1;
                rule.MatchType = mt;
                rule.Pattern = pat;
                rule.MaxLength = (int)numMaxLen.Value;
                rule.Note = txtNote.Text.Trim();
                rule.Enabled = chkEnabled.Checked;
                rule.StripBold = chkStripBold.Checked;
                rule.PageBreakBefore = chkPbBefore.Checked;
                this.DialogResult = DialogResult.OK;
                this.Close();
            };

            DarkButton btnCancel = new DarkButton
            {
                Text = "取消",
                Size = new Size(80, 30),
                Location = new Point(376, y),
                BackColor = theme.BtnSec,
                ForeColor = theme.TextMain,
                FlatStyle = FlatStyle.Flat
            };
            btnCancel.FlatAppearance.BorderColor = theme.Border;
            btnCancel.FlatAppearance.BorderSize = 1;
            btnCancel.Click += delegate { this.DialogResult = DialogResult.Cancel; this.Close(); };

            this.Controls.Add(btnOk);
            this.Controls.Add(btnCancel);
        }

        private void AddLabel(string text, int x, int y)
        {
            Label l = new Label { Text = text, AutoSize = true, Location = new Point(x, y), ForeColor = theme.TextSub };
            this.Controls.Add(l);
        }

        private TextBox AddBox(string text, int x, int y, int w)
        {
            TextBox tb = new TextBox { Text = text ?? "", Location = new Point(x, y), Width = w, BackColor = theme.BgInput, ForeColor = theme.TextMain, BorderStyle = BorderStyle.FixedSingle };
            this.Controls.Add(tb);
            return tb;
        }

        private DarkCheckBox MakeCheck(string text, bool isChecked, int x, int y)
        {
            DarkCheckBox cb = new DarkCheckBox { Text = text, Checked = isChecked, AutoSize = true, Location = new Point(x, y), ForeColor = theme.TextMain, BoxBg = theme.CheckBg, BoxHoverBg = theme.CheckHoverBg, BoxBorder = theme.CheckBorder, BoxHoverBorder = theme.CheckHoverBorder, CheckedBg = theme.BtnPrimary };
            this.Controls.Add(cb);
            return cb;
        }
    }
}
