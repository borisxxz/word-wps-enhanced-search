using System;
using System.Drawing;
using System.Drawing.Drawing2D;

namespace PluginSetup
{
    internal static class SetupConfig
    {
        public const string AppId = "WordEnhancedSearch";
        public const string Version = ProductInfo.Version;
        public const string Publisher = "Word/WPS Open Plugins";
        public const string RepoUrl = "https://github.com/borisxxz/word-wps-enhanced-search";

        public const string NameZh = "增强搜索 (Word / WPS)";
        public const string NameEn = "Enhanced Search (Word / WPS)";
        public const string ShortTitleZh = "增强搜索";
        public const string ShortTitleEn = "Enhanced Search";
        public const string RibbonTabZh = "增强搜索";
        public const string RibbonTabEn = "Enhanced Search";

        public const string FriendlyName = "增强搜索 (Enhanced Search)";
        public const string Description = "Word/WPS 强化搜索插件：正则+宏、布尔/邻近、简繁模糊、格式过滤与批量清洗";

        public const string DefaultDirName = "WordEnhancedSearch";
        public const string DataDirName = "WordEnhancedSearch";

        public const string ManagedDllName = "EnhancedSearchAddIn.dll";
        public const string NativeDllName = "enhanced_search_core.dll";

        public const string ConnectGuid = "{A1E45D10-6C2B-4B9E-9A11-5E80D2010001}";
        public const string ConnectProgId = "EnhancedSearchAddIn.Connect";
        public const string ConnectClass = "EnhancedSearchAddIn.Connect";

        public const string PaneGuid = "{A1E45D10-6C2B-4B9E-9A11-5E80D2010002}";
        public const string PaneProgId = "EnhancedSearchAddIn.TaskPaneControl";
        public const string PaneClass = "EnhancedSearchAddIn.SearchPaneControl";

        public static readonly Color BrandTop = Color.FromArgb(37, 99, 235);
        public static readonly Color BrandBottom = Color.FromArgb(29, 78, 216);
        public static readonly Color BrandAccent = Color.FromArgb(37, 99, 235);
        public static readonly Color BrandSoftBg = Color.FromArgb(239, 246, 255);
        public static readonly Color BrandSoftBorder = Color.FromArgb(191, 219, 254);

        public static readonly string[] HighlightsZh = {
            "• 用正则、布尔、模糊或格式条件查找内容",
            "• 替换时保留格式，批量清洗前可预览命中",
            "• 查阅正则示例，选择高亮颜色或导出结果",
            "• 在 32 位和 64 位 Word、WPS 文字中本地运行"
        };

        public static readonly string[] HighlightsEn = {
            "• Search by regex, Boolean rules, fuzzy text or formatting",
            "• Preview batch edits and keep formatting during replacements",
            "• Look up regex examples, highlight matches or export results",
            "• Runs locally in 32-bit and 64-bit Word and WPS Writer"
        };

        public static void DrawBrandEmblem(Graphics g, float x, float y, float size)
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            float s = size / 64f;
            var rect = new RectangleF(x + 2 * s, y + 2 * s, 60 * s, 60 * s);
            using (var path = RoundedRect(rect, 14 * s))
            using (var br = new SolidBrush(Color.FromArgb(46, 255, 255, 255)))
            using (var border = new Pen(Color.FromArgb(120, 255, 255, 255), 1.6f * s))
            {
                g.FillPath(br, path);
                g.DrawPath(border, path);
            }
            using (var pen = new Pen(Color.White, 4.6f * s) { StartCap = LineCap.Round, EndCap = LineCap.Round })
            {
                g.DrawEllipse(pen, x + 16 * s, y + 16 * s, 23 * s, 23 * s);
                g.DrawLine(pen, x + 36.5f * s, y + 36.5f * s, x + 48 * s, y + 48 * s);
            }
            using (var brStar = new SolidBrush(Color.FromArgb(254, 240, 138)))
            {
                g.FillEllipse(brStar, x + 42 * s, y + 13 * s, 9 * s, 9 * s);
            }
        }

        private static GraphicsPath RoundedRect(RectangleF r, float radius)
        {
            float d = radius * 2f;
            var p = new GraphicsPath();
            p.AddArc(r.X, r.Y, d, d, 180, 90);
            p.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            p.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            p.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            p.CloseFigure();
            return p;
        }
    }
}
