using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Web.Script.Serialization;
using System.Windows.Forms;

namespace EnhancedSearchAddIn
{
    internal static class UiDpi
    {
        [DllImport("user32.dll")] private static extern IntPtr GetDC(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern int ReleaseDC(IntPtr hwnd, IntPtr hdc);
        [DllImport("gdi32.dll")] private static extern int GetDeviceCaps(IntPtr hdc, int nIndex);
        [DllImport("user32.dll")] private static extern uint GetDpiForWindow(IntPtr hwnd);
        [DllImport("user32.dll")] private static extern int GetSystemMetrics(int nIndex);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, string lParam);

        private const int EM_SETCUEBANNER = 0x1501;

        public static float GetSystemScale()
        {
            try
            {
                IntPtr dc = GetDC(IntPtr.Zero);
                if (dc != IntPtr.Zero)
                {
                    int dpi = GetDeviceCaps(dc, 88);
                    ReleaseDC(IntPtr.Zero, dc);
                    if (dpi >= 96 && dpi <= 384) return dpi / 96f;
                }
            }
            catch { }
            return 1f;
        }

        public static float GetControlScale(Control ctrl)
        {
            try
            {
                if (ctrl != null && ctrl.IsHandleCreated)
                {
                    uint dpi = GetDpiForWindow(ctrl.Handle);
                    if (dpi >= 96 && dpi <= 384) return dpi / 96f;
                }
            }
            catch { }
            return GetSystemScale();
        }

        public static int GetPhysicalScreenWidth()
        {
            try
            {
                int w = GetSystemMetrics(0);
                if (w > 0) return w;
            }
            catch { }
            return Screen.PrimaryScreen.Bounds.Width;
        }

        public static int RecommendedPaneWidthPx(int dip96)
        {
            float sc = GetSystemScale();
            int desired = (int)Math.Round(dip96 * sc);
            int maxW = Math.Max(dip96, (int)(GetPhysicalScreenWidth() * 0.42));
            return Math.Min(desired, maxW);
        }

        public static void SetCueBanner(TextBox tb, string text)
        {
            if (tb == null || tb.Multiline) return;
            Action apply = () =>
            {
                try
                {
                    if (!tb.IsDisposed && tb.IsHandleCreated)
                        SendMessage(tb.Handle, EM_SETCUEBANNER, (IntPtr)1, text ?? "");
                }
                catch { }
            };
            if (tb.IsHandleCreated) apply();
            else tb.HandleCreated += (s, e) => apply();
        }
    }

    [ComVisible(true)]
    [Guid("A1E45D10-6C2B-4B9E-9A11-5E80D2010002")]
    [ProgId("EnhancedSearchAddIn.TaskPaneControl")]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public class SearchPaneControl : UserControl
    {
        [DllImport("user32.dll")] private static extern IntPtr GetFocus();

        private WordSearchAdapter _adapter;
        private readonly JavaScriptSerializer _json = new JavaScriptSerializer { MaxJsonLength = 32 * 1024 * 1024 };
        private readonly float _scale;
        private int _lineH;
        private bool _isZh = true;
        private bool _bindingUi;
        private int _currentPage;
        private bool _pagePending;
        private int _historyCursor = -1;

        private readonly List<Dictionary<string, object>> _matches = new List<Dictionary<string, object>>();
        private string _resultOptions;
        private List<Dictionary<string, object>> _savedPatterns = new List<Dictionary<string, object>>();
        private List<Dictionary<string, object>> _batchProfiles = new List<Dictionary<string, object>>();
        private readonly List<string> _searchHistory = new List<string>();
        private readonly List<Dictionary<string, object>> _templateDefs = new List<Dictionary<string, object>>();
        private readonly List<Label> _wrapLabels = new List<Label>();
        private readonly List<Action> _captionUpdates = new List<Action>();
        private readonly List<Image> _ownedImages = new List<Image>();

        // Cached disposable GDI resources (zero GDI leaks!)
        private readonly Font _fontBase;
        private readonly Font _fontBold;
        private readonly Font _fontTitle;
        private readonly Font _fontCardTitle;
        private readonly Font _fontSmall;
        private readonly Font _fontSmallBold;
        private readonly Font _fontMono;
        private readonly Font _fontMonoSmall;
        private readonly ToolTip _toolTip;
        private readonly System.Windows.Forms.Timer _valTimer;
        private readonly System.Windows.Forms.Timer _focusTimer = new System.Windows.Forms.Timer { Interval = 100 };
        private IntPtr _focusBeforeShow;
        private long _focusDeadline;
        private object _focusContext;
        private ImageList _rowImgList;
        private readonly SolidBrush _brCardBg;
        private readonly SolidBrush _brZebraBg;
        private readonly SolidBrush _brSelBg;
        private readonly SolidBrush _brHdrBg;
        private readonly SolidBrush _brMatchPill;
        private readonly SolidBrush _brNewPill;
        private readonly Pen _penBorder;
        private ImageList _batchImgList;
        private ImageList _regexImgList;

        // Theme palette (WCAG AA compliant)
        // Use the Windows application theme when the add-in loads. Do not change the Office process theme.
        private static bool IsDarkTheme()
        {
            if (SystemInformation.HighContrast) return SystemColors.Window.GetBrightness() < 0.5F;
            try
            {
                object value = Microsoft.Win32.Registry.GetValue(
                    @"HKEY_CURRENT_USER\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize", "AppsUseLightTheme", 1);
                return value is int && (int)value == 0;
            }
            catch { return false; }
        }

        private static readonly bool Dark = IsDarkTheme();
        private static readonly Color ColBg = Dark ? Color.FromArgb(16, 32, 34) : Color.FromArgb(238, 245, 244);
        private static readonly Color ColCard = Dark ? Color.FromArgb(24, 46, 48) : Color.White;
        private static readonly Color ColAlt = Dark ? Color.FromArgb(33, 60, 61) : Color.FromArgb(245, 249, 248);
        private static readonly Color ColBorder = Dark ? Color.FromArgb(71, 99, 101) : Color.FromArgb(201, 216, 214);
        private static readonly Color ColText = Dark ? Color.FromArgb(240, 250, 249) : Color.FromArgb(18, 45, 47);
        private static readonly Color ColMuted = Dark ? Color.FromArgb(183, 205, 206) : Color.FromArgb(69, 96, 98);
        private static readonly Color ColAccent = Dark ? Color.FromArgb(121, 228, 204) : Color.FromArgb(9, 102, 94);
        private static readonly Color ColOnPrimary = Dark ? ColBg : Color.White;
        private static readonly Color ColAccentBg = Dark ? Color.FromArgb(32, 73, 68) : Color.FromArgb(226, 245, 240);
        private static readonly Color ColAccentBorder = Dark ? Color.FromArgb(84, 142, 131) : Color.FromArgb(148, 207, 196);
        private static readonly Color ColDanger = Dark ? Color.FromArgb(255, 181, 175) : Color.FromArgb(172, 48, 48);
        private static readonly Color ColDangerBg = Dark ? Color.FromArgb(73, 37, 43) : Color.FromArgb(254, 242, 242);
        private static readonly Color ColDangerBorder = Dark ? Color.FromArgb(179, 100, 104) : Color.FromArgb(252, 165, 165);
        private static readonly Color ColPillBg = Color.FromArgb(254, 240, 138);
        private static readonly Color ColPillText = Color.FromArgb(120, 53, 15);
        private static readonly Color ColNewPillBg = Color.FromArgb(209, 250, 229);
        private static readonly Color ColNewPillText = Color.FromArgb(6, 95, 70);

        private const string DefaultBatchNameZh = "公文标点与空格规范";
        private const string DefaultBatchNameEn = "Punctuation & Space Cleanup";
        private const string DefaultBatchRulesZh = "# 合并连续空格（保留单个半角空格）\r\n[ \\t\\u{3000}]{2,} =>  \r\n# 英文圆括号转中文括号\r\n\\(([^()]+)\\) => （$1）";
        private const string DefaultBatchRulesEn = "# Collapse consecutive spaces into one space\r\n[ \\t\\u{3000}]{2,} =>  \r\n# Replace straight parentheses with full-width\r\n\\(([^()]+)\\) => （$1）";

        // Selectable highlight colors: { apiKey, labelZh, labelEn } + matching swatch RGB
        private static readonly string[,] HlColorDefs = {
            { "yellow",    "黄色", "Yellow" },
            { "green",     "浅绿", "Green" },
            { "turquoise", "青色", "Turquoise" },
            { "pink",      "粉红", "Pink" },
            { "blue",      "蓝色", "Blue" },
            { "red",       "红色", "Red" },
            { "gray",      "浅灰", "Gray" }
        };
        private static readonly Color[] HlSwatchColors = {
            Color.FromArgb(250, 204, 21),
            Color.FromArgb(74, 222, 128),
            Color.FromArgb(34, 211, 238),
            Color.FromArgb(244, 114, 182),
            Color.FromArgb(96, 165, 250),
            Color.FromArgb(248, 113, 113),
            Color.FromArgb(148, 163, 184)
        };

        // Regex syntax reference entries: { catKey, token, descZh, descEn, exZh, exEn }
        private static readonly string[,] RegexRefItems = {
            // Chars
            { "chars", ".",        "任意单个字符（不含换行）",             "Any single character (except newline)",    "a.c → abc / a1c",           "a.c → abc / a1c" },
            { "chars", @"\d",      "任意单个数字 0-9",                    "Any digit 0-9",                            @"\d{4} → 2026",             @"\d{4} → 2026" },
            { "chars", @"\D",      "任意非数字字符",                      "Any non-digit character",                  @"\D+ → 人民币",             @"\D+ → USD" },
            { "chars", @"\w",      "字母、数字或下划线",                  "Word char (letter, digit, _)",             @"\w+ → item_01",            @"\w+ → item_01" },
            { "chars", @"\W",      "非字母/数字/下划线字符",              "Any non-word character",                   @"\W+ → ，、",               @"\W+ → , !" },
            { "chars", @"\s",      "空白字符（空格/制表符/换行）",        "Whitespace (space, tab, newline)",         @"\s+ → 多个空格",            @"\s+ → spaces" },
            { "chars", @"\S",      "任意非空白字符",                      "Any non-whitespace char",                  @"\S+ → 连续非空词",          @"\S+ → non-space" },
            { "chars", "[abc]",    "字符集合：匹配括号内任意一字",        "Char set: any char inside [...]",          "[甲乙丙]方 → 甲方",          "[abc]1 → a1 / b1" },
            { "chars", "[^abc]",   "排除集合：匹配除括号内以外的字符",    "Negated set: any char NOT in [...]",       @"[^0-9]+ → 非数字",          @"[^0-9]+ → non-digits" },
            { "chars", "[a-z]",    "范围集合：小写英文字母 a 到 z",       "Range: lowercase a to z",                  "[a-z]+ → draft",            "[a-z]+ → draft" },
            { "chars", "[A-Za-z]", "所有英文字母（不区分大小写）",        "Any ASCII letter A-Z or a-z",              "[A-Za-z]+ → Word",          "[A-Za-z]+ → Word" },
            { "chars", @"\.",      @"反斜杠转义特殊符号（如 \. \( \$）", @"Escape special char (\. \( \$)",         @"3\.14 → 字面 3.14",         @"3\.14 → literal 3.14" },
            { "chars", @"\t",      "制表符 Tab",                          "Tab character",                            @"\t+ → 连续 Tab",            @"\t+ → tabs" },
            { "chars", @"\u3000",  "中文全角空格",                        "Full-width ideographic space",             @"[\t \u3000]{2,}",          @"[\t \u3000]{2,}" },
            // Quantifiers
            { "quant", "*",        "重复前一项 0 次或多次（贪婪）",       "0 or more times (greedy)",                 "ab* → a / ab / abbb",       "ab* → a / ab / abbb" },
            { "quant", "+",        "重复前一项 1 次或多次（至少1次）",    "1 or more times (greedy)",                 @"\d+ → 1 / 2026",           @"\d+ → 1 / 2026" },
            { "quant", "?",        "前一项可选（0 次或 1 次）",           "Optional: 0 or 1 time",                    "https? → http / https",     "colou?r → color / colour" },
            { "quant", "{n}",      "恰好重复 n 次",                       "Exactly n times",                          @"\d{4} → 2026",             @"\d{4} → 2026" },
            { "quant", "{n,}",     "至少重复 n 次",                       "At least n times",                         @"\d{3,} → 100 / 10000",     @"\d{3,} → 100 / 10000" },
            { "quant", "{n,m}",    "重复 n 到 m 次之间",                  "Between n and m times",                    @"\d{2,4} → 12 / 2026",      @"\d{2,4} → 12 / 2026" },
            { "quant", "*?",       "非贪婪（最短匹配）0 次或多次",        "Lazy (shortest) 0 or more",                "（.*?） → 逐对括号",          "\\(.*?\\) → each pair" },
            { "quant", "+?",       "非贪婪（最短匹配）1 次或多次",        "Lazy (shortest) 1 or more",                "“[^”]+?” → 单个引号",        "\"[^\"]+?\" → each quote" },
            // Anchors
            { "anchor", "^",       "段落或行开头位置",                    "Start of line / paragraph",                "^第.+条 → 段首条款",         "^Chapter → line start" },
            { "anchor", "$",       "段落或行结尾位置",                    "End of line / paragraph",                  "。$ → 句号结尾",             "\\.$ → ends with dot" },
            { "anchor", @"\b",     "英文单词边界（不误命中子串）",        "Word boundary (whole word)",               @"\bAI\b → 不匹配 said",      @"\bAI\b → skips said" },
            { "anchor", @"\B",     "非单词边界（词内部位置）",            "Non-word boundary",                        @"\Bing\b → 词尾 ing",        @"\Bing\b → ending ing" },
            // Groups & Lookaround
            { "group", "(abc)",    "捕获分组（替换时用 $1 / $2 引用）",   "Capturing group (use $1/$2 in replace)",   @"(\d{4})-(\d{2})",          @"(\d{4})-(\d{2})" },
            { "group", "(?:abc)",  "非捕获分组（仅分组不占 $1 编号）",    "Non-capturing group (no $1 slot)",         "(?:甲方|乙方)签署",          "(?:Mr|Ms)\\. Smith" },
            { "group", "a|b",      "逻辑“或”：匹配左侧或右侧任一表达式",  "Alternation: match left OR right",         "甲方|乙方|丙方",             "draft|final|review" },
            { "group", @"\1",      "反向引用第 1 组（查重复字词）",       "Backreference to group 1 (duplicates)",    @"(\w+)\s+\1 → the the",     @"(\w+)\s+\1 → the the" },
            { "group", "(?=...)",  "正向先行断言：后面紧跟但不包含结果",  "Positive lookahead (followed by)",         @"\d+(?=元) → 仅数字",        @"\d+(?= USD) → digits" },
            { "group", "(?!...)",  "负向先行断言：后面不能紧跟某内容",    "Negative lookahead (NOT followed by)",     @"合同(?!草案)",              @"draft(?!-v2)" },
            { "group", "(?<=...)", "正向后行断言：前面紧跟但不包含结果",  "Positive lookbehind (preceded by)",        @"(?<=第)\d+(?=条)",          @"(?<=\$)\d+" },
            { "group", "(?<!...)", "负向后行断言：前面不能紧跟某内容",    "Negative lookbehind (NOT preceded by)",    @"(?<!不)同意",               @"(?<!un)able" },
            { "group", @"\K",      "重置命中起点：仅选中 \\K 右侧内容",   "Reset match start (keep right of \\K)",    @"日期：\K\date",             @"Date: \K\date" },
            // Built-in Macros
            { "macro", @"\zh",     "内置宏：中文汉字（含扩展区）",        "Macro: Chinese Han characters",            @"\zh{2,4} → 中文词",         @"\zh{2,4} → Han word" },
            { "macro", @"\punc",   "内置宏：中文全角标点符号",            "Macro: Chinese punctuation",               @"\punc+ → ，。；",           @"\punc+ → CJK punct" },
            { "macro", @"\num",    "内置宏：整数、小数与百分比",          "Macro: integer, decimal & percent",        @"\num → 12.5% / 300",       @"\num → 12.5% / 300" },
            { "macro", @"\money",  "内置宏：中英文金额（支持万/千分位）", "Macro: currency amounts",                  @"\money → ¥120,000",        @"\money → $12,500.00" },
            { "macro", @"\date",   "内置宏：中英文常见日期格式",          "Macro: common date formats",               @"\date → 2026年12月28日",    @"\date → 2026-12-28" },
            { "macro", @"\phone",  "内置宏：中国大陆 11 位手机号",        "Macro: mobile phone numbers",              @"\phone → 13800138000",     @"\phone → 13800138000" },
            { "macro", @"\email",  "内置宏：电子邮箱地址",                "Macro: email addresses",                   @"\email → a@demo.com",      @"\email → a@demo.com" },
            { "macro", @"\url",    "内置宏：HTTP / HTTPS 网址",           "Macro: HTTP / HTTPS URLs",                 @"\url → https://...",       @"\url → https://..." },
            { "macro", @"\bracket","内置宏：成对中英文括号及内容",        "Macro: paired brackets & content",         @"\bracket → （附注）",       @"\bracket → (note)" },
            { "macro", @"\clause", "内置宏：法规/合同条款号",             "Macro: legal clause numbers",              @"\clause → 第十二条",        @"\clause → Clause 12" },
            // Replacement directives
            { "replace", "$0",      "替换指令：当前完整命中文本",         "Replace: entire matched text",             "【$0】 → 加方括号",          "[$0] → wrap match" },
            { "replace", "$1",      "替换指令：第 1 个括号捕获分组",      "Replace: capture group #1 ($1..$99)",      "（$1） → 换中文括号",         "($1) → wrap group 1" },
            { "replace", "$U1",     "替换指令：第 1 组转为全大写",        "Replace: group #1 to UPPERCASE",           "$U1 → HELLO",               "$U1 → HELLO" },
            { "replace", "$L1",     "替换指令：第 1 组转为全小写",        "Replace: group #1 to lowercase",           "$L1 → hello",               "$L1 → hello" },
            { "replace", "$T1",     "替换指令：第 1 组英文首字母大写",    "Replace: group #1 to Title Case",          "$T1 → Hello World",         "$T1 → Hello World" },
            { "replace", "$i",      "替换指令：自动递增序号 1, 2, 3...",  "Replace: auto counter 1, 2, 3...",         "$i. $0 → 1. 条目",           "$i. $0 → 1. Item" },
            { "replace", "$i(10,5)","替换指令：自定义起始值与步长序号",   "Replace: counter(start, step)",            "#$i(10,5) → #10, #15",      "#$i(10,5) → #10, #15" },
            { "replace", "$h(0)",   "替换指令：全角字符转为半角",         "Replace: full-width to half-width",        "$h(0) → １２３→123",         "$h(0) → ＡＢ→AB" },
            { "replace", "$f(0)",   "替换指令：半角字符转为全角",         "Replace: half-width to full-width",        "$f(0) → 123→１２３",         "$f(0) → AB→ＡＢ" },
            { "replace", "$y2z(0)", "替换指令：英文标点转中文标点",       "Replace: ASCII punct to CJK punct",        "$y2z(0) → ,→，",             "$y2z(0) → (a)→（a）" },
            { "replace", "$z2y(0)", "替换指令：中文标点转英文标点",       "Replace: CJK punct to ASCII punct",        "$z2y(0) → ，→,",             "$z2y(0) → （a）→(a)" },
            { "replace", "$c2n(1)", "替换指令：中文数字转阿拉伯数字",     "Replace: Chinese numerals to digits",      "第$c2n(1)条 → 第12条",       "$c2n(1) → 12" }
        };

        // Composite practical recipes: { tokZh, tokEn, descZh, descEn, exZh, exEn }
        private static readonly string[,] RegexComboItems = {
            { "^开头词.*$",            "^Prefix.*$",            "复合：段首以指定词开头，到整行/整段结束",      "Combo: starts at line head to line end",       "^ 锚定段首 + .*$ 到段尾",            "^ start + .*$ to end" },
            { @"^\s*开头词.*$",        @"^\s*Prefix.*$",        "复合：兼容段首缩进空格，指定词开头至段尾",     "Combo: optional indent + prefix to end",       @"\s* 忽略段首空格/Tab",              @"\s* skips leading spaces" },
            { "^开头词.*?结尾字",       "^Prefix.*?End",         "复合：段首指定词开头，到首个目标字结尾(含该字)","Combo: prefix to first stop word (inclusive)", "*? 非贪婪遇到首个目标字即停",         "*? stops at first match" },
            { "^开头词.*?(?:结尾字|$)", "^Prefix.*?(?:End|$)",   "复合：有目标字到该字结尾，无则到整段结束",     "Combo: stop word OR line end fallback",        "(?:a|b) 打包“或”条件，兜底到 $",      "(?:a|b) groups OR fallback to $" },
            { "^开头词.*?(?:[。；;]|$)","^Prefix.*?(?:[.;]|$)",  "复合：遇多种候选标点之一或段尾即止",           "Combo: stop at any listed punct OR end",       "[。；;] 方括号内任选一字",            "[.;] matches any listed char" },
            { "^开头词.*?(?=结尾字)",   "^Prefix.*?(?=End)",     "复合：到目标字前停止，不含结尾字本身",         "Combo: up to stop word (exclusive)",           "(?=...) 正向先行：只看不吃",          "(?=...) lookahead excludes end" },
            { "开头词.*?(?:结尾字|$)",  "Prefix.*?(?:End|$)",    "复合：段内任意位置某词开头至目标字或段尾",     "Combo: anywhere in line to stop OR end",       "去掉 ^ 不限段首位置",                 "Omit ^ to match mid-line" },
            { "（.*?）",               @"\(.*?\)",              "复合：逐对提取括号内容（避免跨括号吞并）",     "Combo: match each parenthesized pair",         "*? 防贪婪跨多对括号",                 "*? prevents merging pairs" },
            { @"(?<=第)\d+(?=条)",     @"(?<=Section )\d+",     "复合：前后夹击提取中间数字（不含前后字）",     "Combo: extract value between markers",         "仅命中“第12条”中的 12",               "Extracts 12 from Section 12" },
            { "^.{0,15}关键词.*$",     "^.{0,15}keyword.*$",    "复合：开头 15 字内含关键词的整段",             "Combo: full line if keyword near start",       ".{0,15} 限制前文长度",                ".{0,15} bounds prefix length" }
        };

        // Header & Navigation
        private Label _lblTitle, _lblStatus;
        private bool _showReadyHint = true;
        private bool _showRestoreHint;
        private int _editCount = -1, _editSkipped;
        private bool _editAnnotation;
        private Button _btnLang, _btnOpenLog;
        private Button[] _navBtns;
        private Panel[] _navIndicators;
        private Panel[] _pages;

        // Contextual ? help buttons (topicKey -> Button)
        private readonly Dictionary<string, Button> _ctxHelpBtns = new Dictionary<string, Button>();

        // Page 0: Search & Replace
        private SplitContainer _splitSearch;
        private SearchScrollPanel _searchScroll;
        private TableLayoutPanel _searchStack;
        private ComboBox _cboMode, _cboTemplates, _cboSaved, _cboFuzzyDist, _cboHlColor;
        private SearchEditor _txtQuery, _txtReplace;
        private Label _lblQueryHint, _lblQueryPlaceholder, _lblFuzzyDist, _lblEmptyResults;
        private FlowLayoutPanel _pnlQuickExamples;
        private Button _btnToggleMacros, _btnOpenRegexRef, _btnToggleOpts, _btnToggleFmt, _btnDelSaved, _btnResetFmt;
        private Button _btnSearch, _btnHl, _btnClrHl, _btnRepOne, _btnRepAll, _btnPrev, _btnNext, _btnSaveFav;
        private Panel _pnlMacros, _pnlOptions, _pnlFormat;
        private CheckBox _chkIgnoreCase, _chkMultiline, _chkSelectionOnly, _chkFullHalf, _chkPuncSpace, _chkScTc;
        private CheckBox _chkScopeBody, _chkScopeTables, _chkScopeHeaders, _chkScopeTextBoxes, _chkScopeFootnotes;
        private CheckBox _chkEnableFormat;
        private ComboBox _cboFmtBold, _cboFmtItalic, _cboFmtUnderline, _cboFmtHl;
        private TextBox _txtFmtColor, _txtFmtStyle, _txtFmtFont, _txtFmtMinSz, _txtFmtMaxSz;
        private ListView _lvResults;
        private Label _lblCount;

        // Page 1: Batch Clean (concrete match preview ListView!)
        private ComboBox _cboProfiles;
        private TextBox _txtProfileName, _txtBatchRules;
        private Label _lblBatchReportHdr, _lblBatchSummaryLine, _lblBatchEmpty;
        private ListView _lvBatchPreview;
        private Button _btnRunBatch;
        private readonly List<Dictionary<string, object>> _batchPreviewItems = new List<Dictionary<string, object>>();
        private bool _batchSummaryIsDefault = true;

        // Page 2: Extract & Annotate
        private CheckBox _chkDedupe, _chkWithLoc;
        private Label _lblExtractHdr;
        private TextBox _txtExtractPreview, _txtComment;
        private ComboBox _cboAnnoHlColor;
        private Button _btnAnnoComment, _btnAnnoHl;

        // Page 3: Regex Syntax Reference Table
        private TextBox _txtRegexFilter;
        private ListView _lvRegexRef;
        private Button _btnInsertRegexQuery, _btnInsertRegexReplace;
        private readonly List<Button> _regexCatBtns = new List<Button>();
        private string _activeRegexCat = "all";

        private readonly List<Button> _macroButtons = new List<Button>();

        private static readonly string[,] MacroItems = {
            { @"\zh",      "中文汉字（含扩展区）",             "Chinese Han characters" },
            { @"\punc",    "中文全角标点符号",                 "Chinese punctuation marks" },
            { @"\date",    "中英文常见日期 (2026-12-28)",      "Common dates (YYYY-MM-DD)" },
            { @"\money",   "中英文金额 (¥10000 / 50000元)",    "Currency amounts (¥ / $ / CNY)" },
            { @"\phone",   "中国大陆手机号",                   "Mobile phone numbers" },
            { @"\email",   "电子邮箱地址",                     "Email addresses" },
            { @"\num",     "整数 / 小数 / 百分比",             "Numbers / decimals / percents" },
            { @"\bracket", "成对中英文括号及内容",             "Paired brackets & content" },
            { @"\url",     "HTTP / HTTPS 网址链接",            "HTTP / HTTPS URLs" },
            { @"\clause",  "法规条款号 (第十二条 / 第三款)",    "Legal clause numbers" },
            { @"\K",       "丢弃此前匹配（仅命中 \\K 右侧）",   "Reset match start (match right of \\K)" },
            { @"\s+",      "连续空白字符",                     "Whitespace runs" }
        };

        public SearchPaneControl()
        {
            DiagLog.Startup("constructor begin");
            AutoScaleMode = AutoScaleMode.None;
            _scale = UiDpi.GetSystemScale();
            Dock = DockStyle.Fill;

            _fontBase = new Font("Microsoft YaHei UI", 9.0F, FontStyle.Regular);
            _fontBold = new Font("Microsoft YaHei UI", 9.0F, FontStyle.Bold);
            _fontTitle = new Font("Microsoft YaHei UI", 10.4F, FontStyle.Bold);
            _fontCardTitle = new Font("Microsoft YaHei UI", 9.2F, FontStyle.Bold);
            _fontSmall = new Font("Microsoft YaHei UI", 8.3F, FontStyle.Regular);
            _fontSmallBold = new Font("Microsoft YaHei UI", 8.3F, FontStyle.Bold);
            _fontMono = new Font("Consolas", 9.2F, FontStyle.Regular);
            _fontMonoSmall = new Font("Consolas", 8.6F, FontStyle.Regular);

            _brCardBg = new SolidBrush(ColCard);
            _brZebraBg = new SolidBrush(ColAlt);
            _brSelBg = new SolidBrush(ColAccentBg);
            _brHdrBg = new SolidBrush(ColAlt);
            _brMatchPill = new SolidBrush(ColPillBg);
            _brNewPill = new SolidBrush(ColNewPillBg);
            _penBorder = new Pen(ColBorder, 1);

            _toolTip = new ToolTip { InitialDelay = 350, AutoPopDelay = 8000, ReshowDelay = 120, ShowAlways = true };
            _valTimer = new System.Windows.Forms.Timer { Interval = 150 };
            _valTimer.Tick += (s, e) => { _valTimer.Stop(); ValidateQueryLive(); };
            _focusTimer.Tick += RetrySearchFocus;
            VisibleChanged += (s, e) =>
            {
                if (Visible) return;
                CancelSearchFocus();
                if (_loadedPrefs != null) PersistData();
            };
            HandleDestroyed += (s, e) => CancelSearchFocus();

            Font = _fontBase;
            BackColor = ColBg;
            ForeColor = ColText;
            _lineH = Math.Max(S(18), TextRenderer.MeasureText("中文Ag", _fontBase).Height);

            BuildUI();
            DiagLog.Startup("controls built");
            if (Dark) ThemeInputs(this);
            InitDefaults();
            UpdateModeControls();
            RebuildQuickExamples();
            UpdateToolTips();
            // Word can fire Load at 0x0 and issue a ribbon command before sizing the pane.
            Load += (s, e) => SelectPage(_currentPage);
            SizeChanged += (s, e) =>
            {
                if (!HasPaneArea) return;
                UpdateWrapLabelWidths();
                if (_pagePending) SelectPage(_currentPage);
            };
            DiagLog.Startup("constructor end");
        }

        private bool HasPaneArea { get { return ClientSize.Width > 0 && ClientSize.Height > 0; } }

        private static void ThemeInputs(Control root)
        {
            foreach (Control child in root.Controls)
            {
                if (child is TextBoxBase || child is ComboBox || child is NumericUpDown || child is ListBox)
                {
                    child.BackColor = ColCard;
                    child.ForeColor = ColText;
                }
                else if (child.HasChildren) ThemeInputs(child);
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                if (_loadedPrefs != null) PersistData();
                _loadedPrefs = null;
                _focusTimer.Dispose();
                try { _valTimer.Stop(); _valTimer.Dispose(); } catch { }
                try { _toolTip.Dispose(); } catch { }
                try { if (_rowImgList != null) _rowImgList.Dispose(); } catch { }
                try { if (_batchImgList != null) _batchImgList.Dispose(); } catch { }
                try { if (_regexImgList != null) _regexImgList.Dispose(); } catch { }
                foreach (var img in _ownedImages) { try { img.Dispose(); } catch { } }
                _ownedImages.Clear();
                try { _fontBase.Dispose(); } catch { }
                try { _fontBold.Dispose(); } catch { }
                try { _fontTitle.Dispose(); } catch { }
                try { _fontCardTitle.Dispose(); } catch { }
                try { _fontSmall.Dispose(); } catch { }
                try { _fontSmallBold.Dispose(); } catch { }
                try { _fontMono.Dispose(); } catch { }
                try { _fontMonoSmall.Dispose(); } catch { }
                try { _brCardBg.Dispose(); } catch { }
                try { _brZebraBg.Dispose(); } catch { }
                try { _brSelBg.Dispose(); } catch { }
                try { _brHdrBg.Dispose(); } catch { }
                try { _brMatchPill.Dispose(); } catch { }
                try { _brNewPill.Dispose(); } catch { }
                try { _penBorder.Dispose(); } catch { }
            }
            base.Dispose(disposing);
        }

        private int S(int px96) { return Math.Max(1, (int)Math.Round(px96 * _scale)); }
        private int S0(int px96) { return (int)Math.Round(px96 * _scale); }
        private Padding SP(int all) { int v = S0(all); return new Padding(v); }
        private Padding SP(int l, int t, int r, int b) { return new Padding(S0(l), S0(t), S0(r), S0(b)); }

        private void ApplyBtnIcon(Button btn, string kind, Color color)
        {
            try
            {
                int sz = Math.Max(14, S(14));
                var bmp = RibbonIcons.CreateButtonIcon(kind, sz, color);
                _ownedImages.Add(bmp);
                btn.Image = bmp;
                btn.SizeChanged += (sender, args) => {
                    Image icon = btn.ClientSize.Width >= S(100) ? bmp : null;
                    if (btn.Image != icon) btn.Image = icon;
                };
                btn.ImageAlign = ContentAlignment.MiddleCenter;
                btn.TextAlign = ContentAlignment.MiddleCenter;
                btn.TextImageRelation = TextImageRelation.ImageBeforeText;
            }
            catch { }
        }

        private void UpdateWrapLabelWidths()
        {
            int maxW = Math.Max(S(180), ClientSize.Width - S(58));
            foreach (var lbl in _wrapLabels)
            {
                if (lbl != null && !lbl.IsDisposed) lbl.MaximumSize = new Size(maxW, 0);
            }
            ResizeMatchColumns(_lvResults, _lblEmptyResults);
            ResizeMatchColumns(_lvBatchPreview, _lblBatchEmpty);
            ResizeRegexRefColumns();
        }

        private void ResizeMatchColumns(ListView list, Label empty)
        {
            if (list == null || list.IsDisposed) return;
            // Let the native list finish recalculating its scrollbars before fitting the columns.
            if (list.IsHandleCreated) list.BeginInvoke(new Action(() => FitMatchColumns(list, empty)));
            else FitMatchColumns(list, empty);
        }

        private void FitMatchColumns(ListView list, Label empty)
        {
            if (list.IsDisposed || list.Columns.Count < 3) return;
            int avail = list.ClientSize.Width;
            if (avail < 5) return;
            // Leave at least half the current viewport for the match, including after a scrollbar appears.
            bool batch = list == _lvBatchPreview;
            int location = Math.Min(avail * 3 / 10, Math.Min(S(86), Math.Max(S(64), avail / 4)));
            int number = Math.Min(avail / 5, Math.Min(S(48), Math.Max(S(42), avail / 8)));
            int c0 = batch ? number : location;
            int c1 = batch ? location : number;
            int c2 = avail - c0 - c1;
            if (list.Columns[0].Width != c0) list.Columns[0].Width = c0;
            if (list.Columns[1].Width != c1) list.Columns[1].Width = c1;
            if (list.Columns[2].Width != c2) list.Columns[2].Width = c2;
            if (empty != null && !empty.IsDisposed)
            {
                int topOff = list.Font.Height + S(10);
                empty.SetBounds(S(6), topOff, Math.Max(1, avail - S(12)),
                    Math.Max(1, list.ClientSize.Height - topOff - S(4)));
            }
        }

        private void ResizeRegexRefColumns()
        {
            if (_lvRegexRef == null || _lvRegexRef.IsDisposed || _lvRegexRef.Columns.Count < 3) return;
            int avail = _lvRegexRef.ClientSize.Width;
            if (avail <= S(160)) return;
            int c0 = Math.Min(S(82), Math.Max(S(68), avail / 5));
            int c2 = Math.Min(S(145), Math.Max(S(105), avail / 3));
            int c1 = Math.Max(S(110), avail - c0 - c2 - S(14));
            if (_lvRegexRef.Columns[0].Width != c0) _lvRegexRef.Columns[0].Width = c0;
            if (_lvRegexRef.Columns[1].Width != c1) _lvRegexRef.Columns[1].Width = c1;
            if (_lvRegexRef.Columns[2].Width != c2) _lvRegexRef.Columns[2].Width = c2;
        }

        public void AttachAdapter(WordSearchAdapter adapter)
        {
            CancelSearchFocus();
            _adapter = adapter;
            LoadPersistedData();
        }

        public void SwitchToTab(int idx)
        {
            if (idx < 0 || _pages == null || idx >= _pages.Length) return;
            if (InvokeRequired) BeginInvoke(new Action(() => SelectPage(idx)));
            else SelectPage(idx);
        }

        private bool SelectSearchText(TextBox field)
        {
            if (!HasPaneArea || !field.Focus()) return false;
            RevealSearchField(field);
            if (_pages[0].VerticalScroll.Visible) _pages[0].ScrollControlIntoView(field);
            field.SelectAll();
            return true;
        }

        private void RevealSearchField(TextBox field)
        {
            _searchScroll.AtQuery = false;
            if (field == _txtQuery) _searchScroll.ScrollControlIntoView(_btnToggleMacros.Parent);
            _searchScroll.ScrollControlIntoView(field);
            if (field == _txtQuery) _searchScroll.AtQuery = true;
        }

        public void FocusSearchInput()
        {
            DiagLog.Startup("focus request");
            CancelSearchFocus();
            SwitchToTab(0);
            if (_adapter != null && _cboMode != null && _cboMode.SelectedIndex != 3)
            {
                try
                {
                    var r = _adapter.HandleRpc("doc.getSelectionText", null) as Dictionary<string, object>;
                    string sel = (r != null && r.ContainsKey("text") && r["text"] != null) ? Convert.ToString(r["text"]).Trim() : "";
                    if (!string.IsNullOrEmpty(sel) && sel.Length <= 100 && sel.IndexOf('\r') < 0 && sel.IndexOf('\n') < 0 && sel.IndexOf('\v') < 0)
                    {
                        _txtQuery.Text = sel;
                    }
                }
                catch { }
            }
            if (_txtQuery == null || !_txtQuery.Enabled) return;
            DiagLog.Startup("selection read, can focus=" + _txtQuery.CanFocus);
            if (!SelectSearchText(_txtQuery) && IsHandleCreated && !IsDisposed)
            {
                // Word can report a visible pane several ticks before its ActiveX host is ready.
                _focusBeforeShow = GetFocus();
                if (_adapter != null)
                {
                    _focusContext = _adapter.GetFocusContext();
                    if (_focusContext == null) return;
                }
                _focusDeadline = Stopwatch.GetTimestamp() + 5 * Stopwatch.Frequency;
                _focusTimer.Start();
                // A busy host can keep lower-priority WM_TIMER messages waiting for seconds.
                // Check once when it returns to the message loop, before waiting for a tick.
                BeginInvoke(new Action(() => RetrySearchFocus(this, EventArgs.Empty)));
            }
            DiagLog.Startup("initial focus=" + _txtQuery.Focused + " pending=" + _focusTimer.Enabled);
        }

        private void CancelSearchFocus()
        {
            _focusTimer.Stop();
            _focusContext = null;
        }

        private void RetrySearchFocus(object sender, EventArgs e)
        {
            if (!_focusTimer.Enabled) return;
            bool expired = Stopwatch.GetTimestamp() >= _focusDeadline;
            if (IsDisposed || _currentPage != 0 || !_txtQuery.Enabled ||
                GetFocus() != _focusBeforeShow || expired)
            {
                CancelSearchFocus();
                DiagLog.Startup(expired ? "focus expired" : "focus cancelled");
                return;
            }
            // Wait for readiness without calling Focus repeatedly or re-reading the query.
            if (!HasPaneArea || !Visible || !_txtQuery.CanFocus)
            {
                DiagLog.Startup("editor not ready");
                return;
            }
            object expected = _focusContext;
            CancelSearchFocus();
            if (_adapter != null && !object.Equals(expected, _adapter.GetFocusContext())) return;
            if (GetFocus() == _focusBeforeShow && _currentPage == 0 && _txtQuery.CanFocus &&
                Stopwatch.GetTimestamp() < _focusDeadline)
                SelectSearchText(_txtQuery);
            DiagLog.Startup("retry focus=" + _txtQuery.Focused + (sender == this ? " posted" : " timer"));
        }

        private Button MakeFeatureHelpBtn(string topicKey)
        {
            var b = new Button
            {
                Text = "?",
                Width = S(20),
                Height = Math.Max(S(20), _lineH + S(1)),
                FlatStyle = FlatStyle.Flat,
                BackColor = ColAccentBg,
                ForeColor = ColAccent,
                Font = _fontSmallBold,
                UseMnemonic = false,
                Cursor = Cursors.Hand,
                Dock = DockStyle.None,
                Anchor = AnchorStyles.Right,
                Margin = SP(4, 0, 0, 0),
                Padding = Padding.Empty,
                AccessibleName = "Feature Help"
            };
            b.FlatAppearance.BorderSize = 1;
            b.FlatAppearance.BorderColor = ColAccentBorder;
            b.FlatAppearance.MouseOverBackColor = ColAccentBg;
            b.Click += (s, e) => ShowFeatureHelp(topicKey);
            _ctxHelpBtns[topicKey] = b;
            return b;
        }

        private string GetFeatureHelpTooltip(string topicKey)
        {
            switch (topicKey)
            {
                case "mode": return _isZh ? "查看 4 种搜索模式的用法说明（点击展开）" : "How the 4 search modes work (click for details)";
                case "replace": return _isZh ? "查看高级保格式替换指令（$1 / $U1 / $i / $c2n 等）" : "Replacement directives ($1, $U1, $i, $c2n, etc.)";
                case "highlight": return _isZh ? "查看临时高亮与恢复原色说明" : "How to highlight matches and restore original colors";
                case "format": return _isZh ? "查看格式条件过滤与“仅按格式”用法" : "How to filter by bold, color, style, font & size";
                case "batch": return _isZh ? "查看多规则批量清洗语法与预演说明" : "Batch rule syntax, concrete preview & single-step Ctrl+Z";
                case "annotate": return _isZh ? "查看批量永久标注与批注用法" : "About permanent batch annotations & Word comments";
                default: return _isZh ? "查看当前功能说明" : "Feature help";
            }
        }

        private void ShowFeatureHelp(string topicKey)
        {
            string title, body;
            switch (topicKey)
            {
                case "mode":
                    title = _isZh ? "功能指南 — 搜索模式与复合用法" : "Guide — Search Modes & Recipes";
                    body = _isZh
                        ? "• 正则 + 宏：支持完整正则与中文/办公快捷宏（\\money 金额、\\date 日期、\\phone 手机、\\clause 条款、\\K 仅命中右侧）。\r\n" +
                          "  【高频复合写法模板】（把“开头词/结尾字”替换为实际文字，更多见「正则语法 → 复合实战」）：\r\n" +
                          "   1) 段首某词到整行结束：^开头词.*$（兼容空格写 ^\\s*开头词.*$）\r\n" +
                          "   2) 段首某词到首个目标字结尾：^开头词.*?结尾字（*? 为非贪婪最短匹配）\r\n" +
                          "   3) 有目标字到该字、无则到段尾：^开头词.*?(?:结尾字|$)（(?:a|b) 为打包“或”分组）\r\n" +
                          "   4) 到目标字前但不含该字本身：^开头词.*?(?=结尾字)（去掉 ^ 则不限段首）\r\n\r\n" +
                          "• 布尔 / NEAR 邻近：支持 AND / OR / NOT / 括号与词距检索，例：(甲方 OR 乙方) AND (违约 NEAR/10 赔偿) NOT 草案。\r\n\r\n" +
                          "• 宽松 / 模糊：自动兼容全半角、简繁同搜（搜“协议”命中“協議”），并支持 * ? 通配及 1~2 字拼写容错。\r\n\r\n" +
                          "• 仅按格式查找：无需输入文字，直接按加粗、红字、高亮、样式名或字号定位全文片段。"
                        : "• Regex + Macros: Standard regex plus macros (\\money, \\date, \\phone, \\clause, \\K reset).\r\n" +
                          "  [Common Composite Templates] (replace Prefix/End; more in 'Regex Ref -> Recipes'):\r\n" +
                          "   1) Line starting with Prefix to end: ^Prefix.*$ (with indent: ^\\s*Prefix.*$)\r\n" +
                          "   2) From Prefix to first End: ^Prefix.*?End (*? = lazy shortest match)\r\n" +
                          "   3) Stop at End OR line end: ^Prefix.*?(?:End|$) ((?:a|b) groups OR)\r\n" +
                          "   4) Up to End excluding it: ^Prefix.*?(?=End) (drop ^ for mid-line)\r\n\r\n" +
                          "• Boolean / NEAR: Supports AND / OR / NOT / parentheses & proximity, e.g. (alpha OR beta) AND (term NEAR/10 value) NOT draft.\r\n\r\n" +
                          "• Loose / Fuzzy: Handles full/half-width, SC/TC equivalence, * ? wildcards, and 1-2 edit typo tolerance.\r\n\r\n" +
                          "• Format Only: Leave query empty and locate runs purely by bold, color, highlight, style, or font size.";
                    break;
                case "replace":
                    title = _isZh ? "功能指南 — 保格式替换指令" : "Guide — Replace Directives";
                    body = _isZh
                        ? "替换保留命中文本原有的字体、字号、加粗与颜色，并支持以下动态指令：\r\n\r\n" +
                          "• $0：整个命中文本   |   $1..$99：括号捕获分组\r\n" +
                          "• $U1 / $L1 / $T1：第 1 组转全大写 / 全小写 / 首字母大写\r\n" +
                          "• $i 或 $i(10,5)：自动递增序号（起始值 10，步长 5）\r\n" +
                          "• $h(0) / $f(0)：全角转半角 / 半角转全角\r\n" +
                          "• $y2z(0) / $z2y(0)：英文标点转中文 / 中文标点转英文\r\n" +
                          "• $c2n(1)：中文数字转阿拉伯数字（如 第十二条 → 第12条）\r\n\r\n" +
                          "• 留空直接点击替换 = 删除命中文本；「替换选中并下一处」原位更新不重扫全文。"
                        : "Replacements preserve original font/bold/color and support dynamic directives:\r\n\r\n" +
                          "• $0: Full match  |  $1..$99: Capture groups\r\n" +
                          "• $U1 / $L1 / $T1: UPPERCASE / lowercase / Title Case\r\n" +
                          "• $i or $i(10,5): Auto counter (start=10, step=5)\r\n" +
                          "• $h(0) / $f(0): Full-width <-> Half-width\r\n" +
                          "• $y2z(0) / $z2y(0): ASCII <-> CJK punctuation\r\n" +
                          "• $c2n(1): Chinese numerals to Arabic digits\r\n\r\n" +
                          "• Empty replacement deletes matches; 'Replace & Next' updates in-place without rescanning.";
                    break;
                case "highlight":
                    title = _isZh ? "功能指南 — 临时高亮与颜色" : "Guide — Highlight Colors";
                    body = _isZh
                        ? "• 可在下拉框自由选择 7 种高亮颜色（黄 / 浅绿 / 青 / 粉红 / 蓝 / 红 / 浅灰）。\r\n" +
                          "• 原色混合或无法读取的位置会跳过。点击「清除高亮」或按 Esc 恢复当前文档的原色。\r\n" +
                          "• 若未完全恢复，请在原文档重试，核对颜色后再保存或关闭。\r\n" +
                          "• 如需永久保留高亮，请切换到「提取标注」页使用永久高亮标注。"
                        : "• Pick from 7 highlight colors (Yellow, Green, Turquoise, Pink, Blue, Red, Gray).\r\n" +
                          "• Hits with mixed or unreadable colors are skipped. Press Esc to restore colors in this document.\r\n" +
                          "• If any remain, retry in the same document. Check colors before saving or closing.\r\n" +
                          "• For permanent highlighting, use the 'Extract & Tag' tab.";
                    break;
                case "format":
                    title = _isZh ? "功能指南 — 格式条件过滤" : "Guide — Format Filter";
                    body = _isZh
                        ? "• 勾选「启用」后，仅保留同时满足文字条件与格式条件的命中项。\r\n" +
                          "• 若上方模式切换为「仅按格式查找」，则无需填关键词，直接查找符合格式的全部片段。\r\n" +
                          "• 字体颜色支持十六进制色值（如 #DC2626 红色）或填 COLORED 匹配所有非默认黑色字体。\r\n" +
                          "• 样式名支持模糊包含（如填“标题”可同时匹配标题 1/2/3）。"
                        : "• When enabled, only matches satisfying both text and format criteria are kept.\r\n" +
                          "• In 'Format Only' mode, query is ignored and all matching runs are returned.\r\n" +
                          "• Font Color accepts hex (e.g. #DC2626) or COLORED for any non-automatic color.\r\n" +
                          "• Style Name matches by substring (e.g. Heading matches Heading 1/2/3).";
                    break;
                case "batch":
                    title = _isZh ? "功能指南 — 批量多规则清洗" : "Guide — Batch Multi-Rule Clean";
                    body = _isZh
                        ? "• 每行书写一条规则：正则表达式 => 替换文本（# 开头为注释行；若原文需包含 => 请写 \\=>）。\r\n" +
                          "• 多条规则按从上到下顺序级联生效，全部替换支持 $1、$c2n(1)、$y2z(0) 等高级指令。\r\n" +
                          "• 点击「预演命中结果」会无损列出每一条具体命中的位置与「原文 ──▶ 替换后预览」，点击任一预演条目可直接在文档中跳转定位！\r\n" +
                          "• 点击「一键执行批量清洗」会将所有规则合并为单步 Ctrl+Z 撤销组，随时可一次撤回。"
                        : "• One rule per line: regex => replacement (# for comments; escape literal => as \\=>).\r\n" +
                          "• Rules cascade top-to-bottom and support $1, $c2n(1), $y2z(0), etc.\r\n" +
                          "• 'Preview Hits' safely lists concrete matches with 'Original -> Replacement' previews; click any row to jump directly in the document!\r\n" +
                          "• 'Run Batch Clean' groups all rules into a single Ctrl+Z undo step.";
                    break;
                default:
                    title = _isZh ? "功能指南 — 提取与永久标注" : "Guide — Extract & Permanent Tag";
                    body = _isZh
                        ? "• 自动汇总「搜索替换」页的全部命中项，支持一键去重、附带位置与页码、复制或导出 TXT/CSV。\r\n" +
                          "• 可对全部命中加粗、修改字体颜色、永久高亮或插入批注。\r\n" +
                          "• 永久高亮会先清除当前文档的临时高亮。若未完全恢复，请回到搜索页重试清除。"
                        : "• Summarizes all current search matches for deduplication, copy, or TXT/CSV export.\r\n" +
                          "• Apply bold, font color, permanent highlights or comments to all matches.\r\n" +
                          "• Permanent highlighting first clears temporary marks in this document. If any remain, retry Clear on the Search tab.";
                    break;
            }

            using (var dlg = new Form
            {
                Text = title,
                Width = S(440),
                Height = S(320),
                StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.SizableToolWindow,
                BackColor = ColCard,
                Font = _fontBase
            })
            {
                var tb = new TextBox
                {
                    Multiline = true,
                    ReadOnly = true,
                    Dock = DockStyle.Fill,
                    ScrollBars = ScrollBars.Vertical,
                    BorderStyle = BorderStyle.None,
                    BackColor = ColCard,
                    ForeColor = ColText,
                    Font = _fontBase,
                    Text = body,
                    SelectionStart = 0,
                    SelectionLength = 0
                };
                var pad = new Panel { Dock = DockStyle.Fill, Padding = SP(14, 12, 14, 8), BackColor = ColCard };
                pad.Controls.Add(tb);
                var btnOk = MakeBtn(_isZh ? "知道了" : "Got it", "primary", 30);
                btnOk.Dock = DockStyle.Bottom;
                btnOk.Click += (s, e) => dlg.Close();
                var bot = new Panel { Dock = DockStyle.Bottom, Height = S(44), Padding = SP(14, 5, 14, 8), BackColor = ColBg };
                bot.Controls.Add(btnOk);
                dlg.Controls.Add(pad);
                dlg.Controls.Add(bot);
                dlg.ShowDialog(this);
            }
        }

        private ComboBox MakeDropDown(Padding margin, string accessibleName = null)
        {
            // A fixed-height combo leaves its table row at the default font's height.
            return new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                Dock = DockStyle.Fill, AutoSize = true, Font = _fontBase,
                Margin = margin, AccessibleName = accessibleName
            };
        }

        private ComboBox CreateHighlightColorCombo()
        {
            var cbo = new ComboBox
            {
                DropDownStyle = ComboBoxStyle.DropDownList,
                DrawMode = DrawMode.OwnerDrawFixed,
                DropDownWidth = S(128), // The list must also fit the longest color name in a narrow pane.
                ItemHeight = Math.Max(S(20), _lineH + S(2)),
                Dock = DockStyle.Fill,
                Font = _fontSmall,
                Margin = SP(2, 2, 2, 2)
            };
            cbo.DrawItem += (s, e) =>
            {
                e.DrawBackground();
                if (e.Index < 0 || e.Index >= HlColorDefs.GetLength(0)) return;
                bool sel = (e.State & DrawItemState.Selected) != 0;
                Color fg = sel ? SystemColors.HighlightText : ColText;
                int swSz = Math.Max(S(11), _lineH - S(5));
                int swY = e.Bounds.Top + (e.Bounds.Height - swSz) / 2;
                var swRect = new Rectangle(e.Bounds.Left + S(4), swY, swSz, swSz);
                using (var br = new SolidBrush(HlSwatchColors[e.Index]))
                    e.Graphics.FillRectangle(br, swRect);
                e.Graphics.DrawRectangle(_penBorder, swRect);
                var txtRect = new Rectangle(swRect.Right + S(4), e.Bounds.Top, Math.Max(1, e.Bounds.Right - swRect.Right - S(6)), e.Bounds.Height);
                TextRenderer.DrawText(e.Graphics, cbo.Items[e.Index].ToString(), _fontSmall, txtRect, fg,
                    TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix | TextFormatFlags.NoPadding);
                e.DrawFocusRectangle();
            };
            PopulateColorSwatchCombo(cbo, 0);
            return cbo;
        }

        private void PopulateColorSwatchCombo(ComboBox cbo, int selectIdx)
        {
            if (cbo == null) return;
            _bindingUi = true;
            try
            {
                cbo.Items.Clear();
                for (int i = 0; i < HlColorDefs.GetLength(0); i++)
                    cbo.Items.Add(_isZh ? HlColorDefs[i, 1] : HlColorDefs[i, 2]);
                cbo.SelectedIndex = Math.Max(0, Math.Min(cbo.Items.Count - 1, selectIdx));
            }
            finally { _bindingUi = false; }
        }

        private static string SelectedHlColorKey(ComboBox cbo)
        {
            if (cbo == null) return "yellow";
            int idx = cbo.SelectedIndex;
            if (idx >= 0 && idx < HlColorDefs.GetLength(0)) return HlColorDefs[idx, 0];
            return "yellow";
        }

        private Button MakeBtn(string text, string style = "default", int minHeight96 = 30)
        {
            var b = new Button
            {
                Text = text,
                Height = Math.Max(S(minHeight96), _lineH + S(10)),
                Dock = DockStyle.Fill,
                FlatStyle = FlatStyle.Flat,
                Cursor = Cursors.Hand,
                Margin = SP(3, 3, 3, 3),
                TextAlign = ContentAlignment.MiddleCenter,
                AutoEllipsis = true,
                UseMnemonic = false,
                AccessibleName = text
            };
            b.FlatAppearance.BorderSize = 1;
            if (style == "primary")
            {
                b.BackColor = ColAccent;
                b.ForeColor = ColOnPrimary;
                b.Font = _fontBold;
                b.FlatAppearance.BorderColor = ColAccent;
                b.FlatAppearance.MouseOverBackColor = Dark ? Color.FromArgb(172, 255, 234) : Color.FromArgb(4, 81, 77);
            }
            else if (style == "danger")
            {
                b.BackColor = ColDangerBg;
                b.ForeColor = ColDanger;
                b.Font = _fontBase;
                b.FlatAppearance.BorderColor = ColDangerBorder;
                b.FlatAppearance.MouseOverBackColor = ColDangerBg;
            }
            else if (style == "chip")
            {
                b.BackColor = ColAccentBg;
                b.ForeColor = ColAccent;
                b.Font = _fontMonoSmall;
                b.FlatAppearance.BorderColor = ColAccentBorder;
                b.FlatAppearance.MouseOverBackColor = ColAccentBg;
            }
            else if (style == "example")
            {
                b.BackColor = ColAlt;
                b.ForeColor = ColAccent;
                b.Font = _fontSmall;
                b.FlatAppearance.BorderColor = ColAccentBorder;
                b.FlatAppearance.MouseOverBackColor = ColAccentBg;
                b.Dock = DockStyle.None;
                b.AutoSize = true;
                b.Height = Math.Max(S(23), _lineH + S(4));
                b.Padding = SP(4, 0, 4, 0);
                b.Margin = SP(0, 2, 4, 2);
            }
            else if (style == "toggle")
            {
                b.BackColor = ColAlt;
                b.ForeColor = ColText;
                b.Font = _fontSmall;
                b.FlatAppearance.BorderColor = ColBorder;
                b.FlatAppearance.MouseOverBackColor = ColAccentBg;
            }
            else if (style == "link")
            {
                b.BackColor = Color.Transparent;
                b.ForeColor = ColAccent;
                b.Font = _fontSmallBold;
                b.FlatAppearance.BorderSize = 0;
                b.FlatAppearance.MouseOverBackColor = ColAccentBg;
            }
            else
            {
                b.BackColor = ColCard;
                b.ForeColor = ColText;
                b.Font = _fontBase;
                b.FlatAppearance.BorderColor = ColBorder;
                b.FlatAppearance.MouseOverBackColor = ColAlt;
            }
            return b;
        }

        private void FitCaption(Button button, string full, string compact)
        {
            // Buttons display literal '&' characters (UseMnemonic = false).
            int needed = TextRenderer.MeasureText(full, button.Font, Size.Empty,
                TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine).Width + S(8);
            if (button.Image != null) needed += button.Image.Width + S(4);
            button.AccessibleName = full.Trim();
            button.Text = button.ClientSize.Width >= needed ? full : compact;
        }

        private void CompactCaption(Button button, string shortZh, string shortEn)
        {
            // Keep the full translation key even if the first layout is narrow.
            string key = button.Text;
            Action fit = () => FitCaption(button, _isZh ? key : ZhToEnMap[key], _isZh ? shortZh : shortEn);
            button.SizeChanged += (s, e) => fit();
            _captionUpdates.Add(fit);
            fit();
        }

        private void FitHint(Label label, string full, string brief)
        {
            // Keep the action visible even when the list has room for just one line.
            var bounds = new Size(Math.Max(1, label.ClientSize.Width), int.MaxValue);
            var needed = TextRenderer.MeasureText(full, label.Font, bounds,
                TextFormatFlags.WordBreak | TextFormatFlags.NoPrefix);
            bool fits = needed.Width <= bounds.Width && needed.Height <= label.ClientSize.Height;
            label.Text = fits ? full : brief;
            label.AccessibleName = full;
            _toolTip.SetToolTip(label, fits ? null : full);
        }

        private int DefaultStatusHeight { get { return Math.Max(S(30), _lineH + S(10)); } }

        private void FitEditHeight(string brief)
        {
            var bar = _lblStatus.Parent;
            if (bar == null || _lblStatus.ClientSize.Width <= 0) return;
            int height = DefaultStatusHeight;
            if (brief != null)
            {
                var bounds = new Size(Math.Max(S(88), _lblStatus.ClientSize.Width), int.MaxValue);
                int needed = TextRenderer.MeasureText(brief, _lblStatus.Font, bounds,
                    TextFormatFlags.NoPrefix | TextFormatFlags.WordBreak).Height;
                height = Math.Max(height, needed + bar.Padding.Vertical + _lblStatus.Margin.Vertical);
            }
            if (bar.Height != height) bar.Height = height;
        }

        private void UpdateStatusHint(bool resizeBar = true)
        {
            if (_editCount >= 0)
            {
                string verb = _isZh ? (_editAnnotation ? "标注" : "替换") : (_editAnnotation ? "Annotated" : "Replaced");
                string full = _isZh ? "已" + verb + " " + _editCount + " 处" : verb + " " + _editCount;
                string brief = _isZh ? verb + " " + _editCount : _editCount + " done";
                if (_editSkipped > 0)
                {
                    full += _isZh ? "，跳过 " + _editSkipped + " 处" : ", skipped " + _editSkipped;
                    brief += _isZh ? " 跳过 " + _editSkipped : ", " + _editSkipped + " skipped";
                    if (!_editAnnotation && _editCount == 0)
                        full += _isZh ? "。请检查原文和锁定状态后重新搜索。" : ". Check for changes or locks and search again.";
                }
                if (resizeBar) FitEditHeight(brief);
                FitHint(_lblStatus, full, brief);
                return;
            }
            if (_showRestoreHint)
            {
                FitHint(_lblStatus, _isZh ? "高亮未完全恢复，请重试清除" : "Some highlights remain. Retry Clear.",
                    _isZh ? "重试清除高亮" : "Retry Clear");
                return;
            }
            if (!_showReadyHint) return;
            FitHint(_lblStatus, _isZh ? "就绪 · Ctrl+F 查找 · F3/Shift+F3 跳转" : "Ready · Ctrl+F Find · F3/Shift+F3 Next/Prev",
                _isZh ? "Ctrl+F 查找" : "Ctrl+F Find");
        }

        private void UpdateSearchHint()
        {
            if (_resultOptions != null)
                FitHint(_lblEmptyResults, _isZh
                    ? "未找到符合条件的匹配项\r\n可尝试开启「忽略大小写」或切换「宽松/模糊」模式"
                    : "No matches found.\r\nTry Ignore Case or switch to Loose / Fuzzy mode.",
                    _isZh ? "未找到匹配项" : "No matches found.");
            else
                FitHint(_lblEmptyResults, _isZh
                    ? "① 选择模式或点上方一键示例  ② 按 Enter 搜索文档\r\n③ 点击命中精准跳转，支持原位替换、批量提取与标注"
                    : "1. Pick a mode or click an example above  2. Press Enter to search\r\n3. Click any hit to jump, or replace, extract & annotate in batch",
                    _isZh ? "按 Enter 搜索" : "Press Enter to search");
        }

        private void UpdateBatchHint()
        {
            if (_batchSummaryIsDefault)
                FitHint(_lblBatchEmpty, _isZh
                    ? "暂无预演结果\r\n点击上方「预演命中结果」查看每条规则的具体命中与替换对比"
                    : "No preview results yet\r\nClick 'Preview Hits' above to inspect concrete matches & diffs",
                    _isZh ? "点击「预演命中结果」" : "Click 'Preview Hits'");
            else
                FitHint(_lblBatchEmpty, _isZh ? "当前规则未命中任何文本（共 0 处）" : "No matches found for current rules (0 hits)",
                    _isZh ? "未找到匹配项" : "No matches found.");
        }

        private Label MakeFieldLabel(string text)
        {
            return new Label
            {
                Text = text,
                AutoSize = true,
                ForeColor = ColMuted,
                Font = _fontSmall,
                UseMnemonic = false,
                Margin = SP(0, 2, 0, 2)
            };
        }

        private CheckBox MakeCheck(string text, bool isChecked)
        {
            return new CheckBox
            {
                Text = text,
                AutoSize = true,
                Checked = isChecked,
                ForeColor = ColText,
                Font = _fontBase,
                UseMnemonic = false,
                Margin = SP(0, 2, 4, 2),
                Cursor = Cursors.Hand,
                AccessibleName = text
            };
        }

        private static void AddStackRow(TableLayoutPanel stack, Control ctrl)
        {
            int row = stack.RowCount++;
            stack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            ctrl.Dock = DockStyle.Fill;
            stack.Controls.Add(ctrl, 0, row);
        }

        // Lay out existing controls in reading order, preserving focus and selected values.
        private void WrapGrid(TableLayoutPanel grid, int minWidth96, int narrowColumns = 1)
        {
            int span = grid.ColumnCount / narrowColumns;
            var wide = new TableLayoutPanelCellPosition[grid.Controls.Count];
            for (int i = 0; i < wide.Length; i++) wide[i] = grid.GetCellPosition(grid.Controls[i]);
            bool narrow = false;
            grid.SizeChanged += (s, e) =>
            {
                bool wrap = grid.ClientSize.Width < S(minWidth96);
                if (narrow == wrap) return;
                narrow = wrap;
                grid.SuspendLayout();
                try
                {
                    for (int i = 0; i < wide.Length; i++)
                    {
                        var field = grid.Controls[i];
                        grid.SetCellPosition(field, wrap
                            ? new TableLayoutPanelCellPosition(i % narrowColumns * span, i / narrowColumns)
                            : wide[i]);
                        grid.SetColumnSpan(field, wrap ? span : 1);
                    }
                }
                finally { grid.ResumeLayout(true); }
            };
        }

        private void AddFieldPair(TableLayoutPanel stack, string firstLabel, Control first,
            string secondLabel, Control second, int bottom = 6)
        {
            var grid = new TableLayoutPanel { AutoSize = true, ColumnCount = 2, Margin = SP(0, 0, 0, bottom) };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            grid.Controls.Add(MakeFieldLabel(firstLabel), 0, 0);
            grid.Controls.Add(first, 0, 1);
            grid.Controls.Add(MakeFieldLabel(secondLabel), 1, 0);
            grid.Controls.Add(second, 1, 1);
            WrapGrid(grid, 240);
            AddStackRow(stack, grid);
        }

        private TableLayoutPanel CreateCard(TableLayoutPanel parentStack, string title, Control rightCtrl = null)
        {
            // Let the parent measure wrapped rows at the actual available width. An
            // AutoSize Panel around a top-docked table requests its unwrapped height.
            var card = new TableLayoutPanel
            {
                ColumnCount = 1,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                BackColor = ColCard,
                Padding = SP(12, 10, 12, 10),
                Margin = SP(0, 0, 0, 8)
            };
            card.Paint += (s, e) => e.Graphics.DrawRectangle(_penBorder, 0, 0, card.Width - 1, card.Height - 1);
            card.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));

            if (!string.IsNullOrEmpty(title))
            {
                var hdr = new TableLayoutPanel
                {
                    Dock = DockStyle.Fill,
                    AutoSize = true,
                    ColumnCount = rightCtrl != null ? 2 : 1,
                    Margin = SP(0, 0, 0, 6),
                    BackColor = ColCard
                };
                hdr.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
                if (rightCtrl != null) hdr.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
                hdr.Controls.Add(new Label
                {
                    Text = title,
                    AutoSize = true,
                    Font = _fontCardTitle,
                    ForeColor = ColText,
                    UseMnemonic = false,
                    Anchor = AnchorStyles.Left,
                    Margin = SP(0, 2, 4, 2)
                }, 0, 0);
                if (rightCtrl != null)
                {
                    rightCtrl.Anchor = AnchorStyles.Right;
                    hdr.Controls.Add(rightCtrl, 1, 0);
                    WrapGrid(hdr, 300);
                }
                AddStackRow(card, hdr);
            }

            AddStackRow(parentStack, card);
            return card;
        }

        private void BuildUI()
        {
            // Top Header (clean title + EN/ZH toggle; contextual '?' sits next to each feature!)
            int hdrH = Math.Max(S(42), _lineH + S(18));
            var topBar = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = hdrH,
                ColumnCount = 2,
                BackColor = Color.FromArgb(16, 61, 59),
                Padding = SP(12, 6, 12, 6)
            };
            topBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            topBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));

            _lblTitle = new Label
            {
                Text = "增强搜索",
                AutoSize = true,
                Font = _fontTitle,
                ForeColor = Color.White,
                UseMnemonic = false,
                Anchor = AnchorStyles.Left,
                Margin = SP(0, 2, 0, 2)
            };

            _btnLang = new Button
            {
                Text = "EN",
                Width = S(50),
                Height = Math.Max(S(26), _lineH + S(6)),
                FlatStyle = FlatStyle.Flat,
                BackColor = ColCard,
                ForeColor = ColMuted,
                Font = _fontSmallBold,
                UseMnemonic = false,
                Cursor = Cursors.Hand,
                Anchor = AnchorStyles.Right,
                Margin = Padding.Empty,
                AccessibleName = "Toggle Language"
            };
            _btnLang.FlatAppearance.BorderColor = ColBorder;
            _btnLang.Click += (s, e) => { _isZh = !_isZh; ApplyLanguage(true); };
            topBar.Controls.Add(_lblTitle, 0, 0);
            topBar.Controls.Add(_btnLang, 1, 0);

            // Navigation Bar (4 tabs: Find & Replace | Batch Clean | Extract & Tag | Regex Ref)
            string[] navLabels = { "搜索替换", "批量清洗", "提取标注", "正则语法" };
            int navH = Math.Max(S(36), _lineH + S(14));
            var navBar = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = navH,
                ColumnCount = navLabels.Length,
                RowCount = 2,
                BackColor = ColCard,
                Margin = Padding.Empty,
                Padding = Padding.Empty
            };
            navBar.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            navBar.RowStyles.Add(new RowStyle(SizeType.Absolute, S(3)));
            _navBtns = new Button[navLabels.Length];
            _navIndicators = new Panel[navLabels.Length];
            for (int i = 0; i < navLabels.Length; i++)
            {
                int idx = i;
                navBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F / navLabels.Length));
                var b = new Button
                {
                    Text = navLabels[i],
                    Dock = DockStyle.Fill,
                    FlatStyle = FlatStyle.Flat,
                    BackColor = ColCard,
                    ForeColor = ColMuted,
                    Font = _fontBase,
                    Cursor = Cursors.Hand,
                    UseMnemonic = false,
                    Margin = Padding.Empty,
                    AccessibleName = navLabels[i]
                };
                b.FlatAppearance.BorderSize = 0;
                b.FlatAppearance.MouseOverBackColor = ColAlt;
                b.Click += (s, e) => SelectPage(idx);
                _navBtns[i] = b;
                b.SizeChanged += (s, e) => UpdateTabFont(idx);
                navBar.Controls.Add(b, i, 0);

                var ind = new Panel { Dock = DockStyle.Fill, BackColor = ColBorder, Margin = Padding.Empty };
                _navIndicators[i] = ind;
                navBar.Controls.Add(ind, i, 1);
            }

            // Bottom Status Bar
            var statusBar = new TableLayoutPanel
            {
                Dock = DockStyle.Bottom,
                Height = DefaultStatusHeight,
                ColumnCount = 3,
                BackColor = ColCard,
                Padding = SP(10, 2, 8, 2)
            };
            statusBar.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            statusBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            statusBar.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            statusBar.Paint += (s, e) => e.Graphics.DrawLine(_penBorder, 0, 0, statusBar.Width, 0);

            _lblStatus = new Label
            {
                // A docked Label can revert to its original size when its text changes during layout.
                Anchor = AnchorStyles.Left | AnchorStyles.Right | AnchorStyles.Top | AnchorStyles.Bottom,
                ForeColor = ColMuted,
                Font = _fontSmall,
                UseMnemonic = false,
                AutoEllipsis = true,
                TextAlign = ContentAlignment.MiddleLeft
            };
            // A height change inside the table's own layout can leave the
            // label one layout pass behind its parent. Only fit text here.
            _lblStatus.SizeChanged += (s, e) => UpdateStatusHint(false);
            _btnOpenLog = MakeBtn("日志", "link", 22);
            _btnOpenLog.Dock = DockStyle.None;
            _btnOpenLog.AutoSize = true;
            _btnOpenLog.AutoSizeMode = AutoSizeMode.GrowAndShrink;
            _btnOpenLog.MinimumSize = new Size(S(40), S(24));
            _btnOpenLog.Margin = Padding.Empty;
            _btnOpenLog.Anchor = AnchorStyles.Right;
            _btnOpenLog.Click += (s, e) => DiagLog.OpenLogFolder();
            statusBar.Controls.Add(_lblStatus, 0, 0);
            statusBar.Controls.Add(_btnOpenLog, 1, 0);

            // Pages
            var pageHost = new Panel { Dock = DockStyle.Fill, BackColor = ColBg };
            _pages = new Panel[4];
            _pages[0] = BuildSearchPage();
            _pages[1] = BuildBatchPage();
            _pages[2] = BuildExtractPage();
            _pages[3] = BuildRegexRefPage();
            for (int i = 0; i < _pages.Length; i++)
            {
                _pages[i].Visible = false;
                pageHost.Controls.Add(_pages[i]);
            }

            Controls.Add(pageHost);
            Controls.Add(navBar);
            Controls.Add(topBar);
            Controls.Add(statusBar);

            // Use the status row for the language switch when the title would displace the first hit.
            SizeChanged += (s, e) =>
            {
                if (!HasPaneArea) return;
                bool compact = ClientSize.Height < hdrH + navH + DefaultStatusHeight + _pages[0].AutoScrollMinSize.Height;
                if (compact == (_btnLang.Parent == statusBar)) return;
                bool focused = _btnLang.Focused;
                SuspendLayout();
                try
                {
                    if (compact) statusBar.Controls.Add(_btnLang, 2, 0);
                    topBar.Visible = !compact;
                    if (!compact) topBar.Controls.Add(_btnLang, 1, 0);
                }
                finally { ResumeLayout(true); }
                if (focused) _btnLang.Focus();
            };
            SizeChanged += (s, e) => { if (_editCount >= 0) UpdateStatusHint(); };
        }

        // Changing several labels or showing a group can otherwise remeasure every
        // wrapping row once for each child. Resume from the inner rows outwards.
        private void UpdateSearchLayout(Action update)
        {
            _searchScroll.SuspendLayout();
            _searchStack.SuspendLayout();
            foreach (Control row in _searchStack.Controls) row.SuspendLayout();
            try { update(); }
            finally
            {
                foreach (Control row in _searchStack.Controls) row.ResumeLayout(true);
                _searchStack.ResumeLayout(true);
                _searchScroll.ResumeLayout(true);
            }
        }

        private void SelectPage(int idx)
        {
            if (idx != 0) CancelSearchFocus();
            _currentPage = idx;
            _pagePending = !HasPaneArea;
            if (_pagePending) return;

            for (int i = 0; i < _pages.Length; i++)
            {
                bool active = i == idx;
                if (i == 0 && _pages[0].Visible != active)
                    UpdateSearchLayout(() => _pages[0].Visible = active);
                else _pages[i].Visible = active;
                _navBtns[i].ForeColor = active ? ColAccent : ColMuted;
                _navBtns[i].BackColor = active ? ColAccentBg : ColCard;
                UpdateTabFont(i);
                _navIndicators[i].BackColor = active ? ColAccent : ColBorder;
            }
            if (idx == 2) RefreshExtractPreview();
            if (idx == 3) ResizeRegexRefColumns();
            if (idx == 1) ResizeMatchColumns(_lvBatchPreview, _lblBatchEmpty);
        }

        private void UpdateTabFont(int index)
        {
            var tab = _navBtns[index];
            bool compact = tab.Width < S(66);
            tab.Font = index == _currentPage ? (compact ? _fontSmallBold : _fontBold) : (compact ? _fontSmall : _fontBase);
        }

        private sealed class SearchEditor : TextBox
        {
            internal bool IsComposing { get; private set; }

            internal bool IsLineBreak
            {
                get { return Multiline && (ModifierKeys & (Keys.Shift | Keys.Control)) == Keys.Shift; }
            }

            protected override bool IsInputKey(Keys keyData)
            {
                // Keep the host form's default and cancel buttons out of IME confirmation.
                Keys key = keyData & Keys.KeyCode;
                if (key == Keys.Enter || (IsComposing && key == Keys.Escape)) return true;
                return base.IsInputKey(keyData);
            }

            protected override void WndProc(ref Message msg)
            {
                const int WM_IME_STARTCOMPOSITION = 0x10D, WM_IME_ENDCOMPOSITION = 0x10E;
                const int WM_CHAR = 0x102, WM_KILLFOCUS = 0x08, WM_NCDESTROY = 0x82;
                if (msg.Msg == WM_IME_STARTCOMPOSITION) IsComposing = true;
                else if (msg.Msg == WM_IME_ENDCOMPOSITION || msg.Msg == WM_KILLFOCUS || msg.Msg == WM_NCDESTROY)
                    IsComposing = false;
                // Translated returns can arrive after other keys or the end of composition.
                // Handle line breaks at KeyDown without discarding queued IME characters.
                else if (msg.Msg == WM_CHAR &&
                    (msg.WParam == (IntPtr)'\r' || msg.WParam == (IntPtr)'\n'))
                    return;
                base.WndProc(ref msg);
            }
        }

        private sealed class SearchScrollPanel : Panel
        {
            private int? _queryScrollY;

            internal bool AtQuery
            {
                get { return _queryScrollY == AutoScrollPosition.Y; }
                set { _queryScrollY = value ? AutoScrollPosition.Y : (int?)null; }
            }

            protected override void OnResize(EventArgs e)
            {
                // AutoScroll can clamp the offset before ClientSizeChanged, even if the
                // scrollbar stays visible. Only follow a query the user hasn't scrolled away from.
                bool keepQuery = AtQuery;
                base.OnResize(e);
                if (keepQuery) AtQuery = true;
            }
        }

        private Panel BuildSearchPage()
        {
            var page = new Panel { Dock = DockStyle.Fill, BackColor = ColBg, Padding = SP(10, 8, 10, 8) };
            _splitSearch = new SplitContainer
            {
                Size = new Size(S(480), S(720)),
                Dock = DockStyle.Fill,
                Orientation = Orientation.Horizontal,
                SplitterWidth = S(8),
                BackColor = ColBg,
                // Keep the pinned toolbar and the first result reachable on short, high-DPI panes.
                Panel1MinSize = S(112),
                Panel2MinSize = S(98)
            };
            // SplitContainer rejects even a width change if its two minimum heights cannot fit.
            page.AutoScroll = true;
            page.AutoScrollMinSize = new Size(0, page.Padding.Vertical + _splitSearch.Panel1MinSize
                + _splitSearch.SplitterWidth + _splitSearch.Panel2MinSize);
            _splitSearch.Paint += (s, e) =>
            {
                int y = _splitSearch.SplitterDistance + _splitSearch.SplitterWidth / 2;
                int cx = _splitSearch.Width / 2;
                using (var br = new SolidBrush(ColMuted))
                {
                    int r = Math.Max(2, S(2));
                    for (int k = -2; k <= 2; k++)
                        e.Graphics.FillEllipse(br, cx + k * S(8) - r / 2, y - r / 2, r, r);
                }
            };
            try { _splitSearch.SplitterDistance = S(395); } catch { }
            bool splitInitialized = false;
            _splitSearch.SizeChanged += (s, e) =>
            {
                if (!splitInitialized && _splitSearch.Height > S(360))
                {
                    splitInitialized = true;
                    int min1 = _splitSearch.Panel1MinSize;
                    int max1 = _splitSearch.Height - _splitSearch.Panel2MinSize - _splitSearch.SplitterWidth;
                    int target = Math.Min(max1, Math.Max(min1, (int)(_splitSearch.Height * 0.61)));
                    try { _splitSearch.SplitterDistance = target; } catch { }
                }
            };

            // --- TOP PANEL ---
            _searchScroll = new SearchScrollPanel { Dock = DockStyle.Fill, AutoScroll = true, BackColor = ColBg, Padding = SP(0, 0, 2, 0) };
            var stack = _searchStack = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                BackColor = ColBg
            };
            stack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            stack.SuspendLayout();

            // Card 1: Search & Replace Core
            var c1 = CreateCard(stack, null);
            c1.SuspendLayout();

            var modeGrid = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2, Margin = SP(0, 0, 0, 6) };
            modeGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 46F));
            modeGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 54F));
            var modeLblRow = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.LeftToRight, WrapContents = false, Margin = Padding.Empty, Padding = Padding.Empty };
            modeLblRow.Controls.Add(MakeFieldLabel("搜索模式"));
            modeLblRow.Controls.Add(MakeFeatureHelpBtn("mode"));
            modeGrid.Controls.Add(modeLblRow, 0, 0);
            var templateLabel = MakeFieldLabel("快捷常用模板");
            modeGrid.Controls.Add(templateLabel, 1, 0);
            _cboMode = MakeDropDown(SP(0, 2, 4, 2), "Search Mode");
            _cboTemplates = MakeDropDown(SP(4, 2, 0, 2), "Quick Templates");
            PopulateModeCombo(0);
            _cboTemplates.Items.Add("-- 选择内置正则模板 --");
            _cboTemplates.SelectedIndex = 0;
            modeGrid.Controls.Add(_cboMode, 0, 1);
            modeGrid.Controls.Add(_cboTemplates, 1, 1);
            modeGrid.SizeChanged += (s, e) =>
            {
                bool stackModes = modeGrid.ClientSize.Width < S(205);
                if (stackModes == (modeGrid.GetColumnSpan(modeLblRow) == 2)) return;
                modeGrid.SuspendLayout();
                modeGrid.SetCellPosition(templateLabel, stackModes ? new TableLayoutPanelCellPosition(0, 2) : new TableLayoutPanelCellPosition(1, 0));
                modeGrid.SetCellPosition(_cboTemplates, stackModes ? new TableLayoutPanelCellPosition(0, 3) : new TableLayoutPanelCellPosition(1, 1));
                foreach (Control field in modeGrid.Controls) modeGrid.SetColumnSpan(field, stackModes ? 2 : 1);
                _cboMode.Margin = SP(0, 2, stackModes ? 0 : 4, 2);
                _cboTemplates.Margin = SP(stackModes ? 0 : 4, 2, 0, 2);
                modeGrid.ResumeLayout(true);
            };
            AddStackRow(c1, modeGrid);

            var qHdr = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 3, Margin = SP(0, 0, 0, 2) };
            qHdr.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            qHdr.RowStyles.Add(new RowStyle(SizeType.Absolute, 0));
            qHdr.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            qHdr.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            qHdr.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            var queryLabel = MakeFieldLabel("查找表达式（Enter 搜索 · Alt+↑↓ 历史）");
            qHdr.Controls.Add(queryLabel, 0, 0);
            _btnOpenRegexRef = MakeBtn("正则表", "link", 24);
            _btnOpenRegexRef.Dock = DockStyle.None; _btnOpenRegexRef.AutoSize = true; _btnOpenRegexRef.Margin = SP(0, 0, 4, 0);
            _btnOpenRegexRef.Click += (s, e) => SelectPage(3);
            _btnToggleMacros = MakeBtn("快捷宏 ▸", "toggle", 24);
            _btnToggleMacros.Dock = DockStyle.None; _btnToggleMacros.AutoSize = true; _btnToggleMacros.Margin = Padding.Empty;
            qHdr.Controls.Add(_btnOpenRegexRef, 1, 0);
            qHdr.Controls.Add(_btnToggleMacros, 2, 0);
            int queryToolsHeight = Math.Max(S(28), _lineH + S(10));
            qHdr.SizeChanged += (s, e) =>
            {
                bool wrap = qHdr.ClientSize.Width < S(235);
                queryLabel.MaximumSize = new Size(wrap ? Math.Max(1, qHdr.ClientSize.Width) : 0, 0);
                if (wrap == (qHdr.GetColumnSpan(queryLabel) == 3)) return;
                qHdr.SuspendLayout();
                qHdr.SetColumnSpan(queryLabel, wrap ? 3 : 1);
                qHdr.RowStyles[1].Height = wrap ? queryToolsHeight : 0;
                qHdr.ColumnStyles[0].Width = wrap ? 0F : 100F;
                for (int i = 1; i <= 2; i++)
                {
                    qHdr.ColumnStyles[i].SizeType = wrap ? SizeType.Percent : SizeType.AutoSize;
                    qHdr.ColumnStyles[i].Width = wrap ? 50F : 0F;
                }
                _btnOpenRegexRef.Dock = _btnToggleMacros.Dock = wrap ? DockStyle.Fill : DockStyle.None;
                qHdr.SetRow(_btnOpenRegexRef, wrap ? 1 : 0);
                qHdr.SetRow(_btnToggleMacros, wrap ? 1 : 0);
                qHdr.ResumeLayout(true);
            };
            AddStackRow(c1, qHdr);

            // Query input with clickable placeholder overlay (multiline TextBox doesn't support EM_SETCUEBANNER)
            int queryHeight = Math.Max(S(50), _lineH * 2 + S(14));
            var qWrap = new Panel { Dock = DockStyle.Fill, Height = queryHeight, Margin = SP(0, 2, 0, 3) };
            _txtQuery = new SearchEditor
            {
                Multiline = true,
                Dock = DockStyle.Fill,
                Font = _fontMono,
                ScrollBars = ScrollBars.Vertical,
                BorderStyle = BorderStyle.FixedSingle,
                AccessibleName = "Search Query"
            };
            _lblQueryPlaceholder = new Label
            {
                Location = new Point(S(5), S(4)),
                AutoSize = true,
                BackColor = ColCard,
                ForeColor = ColMuted,
                Font = _fontSmall,
                UseMnemonic = false,
                Cursor = Cursors.IBeam
            };
            _lblQueryPlaceholder.Click += (s, e) => { if (_txtQuery.Enabled) _txtQuery.Focus(); };
            EventHandler fitPlaceholder = (s, e) =>
            {
                if (_lblQueryPlaceholder.IsDisposed) return;
                _lblQueryPlaceholder.MaximumSize = new Size(Math.Max(1, _txtQuery.ClientSize.Width - S(12)), 0);
                int spare = _txtQuery.ClientSize.Height - _lblQueryPlaceholder.Height;
                _lblQueryPlaceholder.Top = Math.Max(0, Math.Min(S(4), spare / 2));
            };
            _txtQuery.SizeChanged += fitPlaceholder;
            _lblQueryPlaceholder.SizeChanged += fitPlaceholder;
            _txtQuery.TextChanged += (s, e) =>
            {
                _lblQueryPlaceholder.Visible = string.IsNullOrEmpty(_txtQuery.Text) && _txtQuery.Enabled;
                if (_bindingUi) return;
                _valTimer.Stop();
                _valTimer.Start();
            };
            _txtQuery.GotFocus += (s, e) => _searchScroll.AtQuery = true;
            _txtQuery.KeyDown += SearchEditorKeyDown;
            _txtQuery.Controls.Add(_lblQueryPlaceholder);
            qWrap.Controls.Add(_txtQuery);
            AddStackRow(c1, qWrap);
            string queryKey = queryLabel.Text;
            Action fitQuery = () =>
            {
                // On a short pane the keyboard hint can wrap to three lines beside the buttons.
                int room = _searchScroll.ClientSize.Height - qHdr.Margin.Bottom - qWrap.Margin.Top;
                bool brief = room < queryHeight + queryLabel.Margin.Vertical + 3 * queryLabel.Font.Height;
                string full = _isZh ? queryKey : ZhToEnMap[queryKey];
                queryLabel.Text = brief ? (_isZh ? "查找表达式" : "Query") : full;
                queryLabel.AccessibleName = full;
                _toolTip.SetToolTip(queryLabel, brief ? full : null);
                room -= queryToolsHeight;
                int height = Math.Max(_txtQuery.Font.Height * 2 + 2, Math.Min(queryHeight, room));
                if (qWrap.Height != height) qWrap.Height = height;
            };
            _searchScroll.ClientSizeChanged += (s, e) =>
            {
                // Fit the caption and editor together before revealing the query.
                // Leave keyboard focus on the list during results navigation.
                bool keepQuery = _searchScroll.AtQuery &&
                    _txtQuery.CanFocus && (_txtQuery.Focused || (_lvResults != null && _lvResults.Focused));
                UpdateSearchLayout(fitQuery);
                if (keepQuery) RevealSearchField(_txtQuery);
            };
            _captionUpdates.Add(fitQuery);

            // Mode-aware 1-click quick-try examples strip (instant discoverability!)
            _pnlQuickExamples = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                BackColor = ColCard,
                Margin = SP(0, 1, 0, 4),
                Padding = Padding.Empty
            };
            AddStackRow(c1, _pnlQuickExamples);

            // Inline syntax validation / macro preview hint
            _lblQueryHint = new Label
            {
                Text = "",
                AutoSize = true,
                Font = _fontSmall,
                ForeColor = ColMuted,
                UseMnemonic = false,
                Visible = false,
                Margin = SP(0, 0, 0, 5)
            };
            _wrapLabels.Add(_lblQueryHint);
            AddStackRow(c1, _lblQueryHint);

            // Two columns in narrow panes keep the longest token (\bracket) readable.
            _pnlMacros = new Panel { Dock = DockStyle.Fill, AutoSize = true, Visible = false, Margin = SP(0, 2, 0, 6) };
            var macroGrid = new TableLayoutPanel { Dock = DockStyle.Top, AutoSize = true, ColumnCount = 4 };
            for (int i = 0; i < 4; i++) macroGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 25F));
            for (int i = 0; i < MacroItems.GetLength(0); i++)
            {
                string tok = MacroItems[i, 0];
                var chip = MakeBtn(tok, "chip", 26);
                chip.Margin = SP(2, 2, 2, 2);
                chip.Click += (s, e) => InsertQueryToken(tok);
                _macroButtons.Add(chip);
                macroGrid.Controls.Add(chip, i % 4, i / 4);
            }
            WrapGrid(macroGrid, 304, 2);
            _pnlMacros.Controls.Add(macroGrid);
            AddStackRow(c1, _pnlMacros);
            _btnToggleMacros.Click += (s, e) => ToggleSearchGroup(_pnlMacros);

            // Replace row + Save + contextual '?' (2-column TableLayoutPanel so '?' never clips even at 340px narrow!)
            var repLblRow = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2, Margin = SP(0, 1, 0, 1) };
            repLblRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            repLblRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            var lblRep = MakeFieldLabel("替换为（Enter 替换选中项 · $1 / $U1 / $i / $h / $y2z / $c2n）");
            lblRep.Dock = DockStyle.Fill;
            lblRep.AutoSize = false;
            lblRep.Height = Math.Max(S(20), _lineH + S(2));
            lblRep.AutoEllipsis = true;
            lblRep.TextAlign = ContentAlignment.MiddleLeft;
            repLblRow.Controls.Add(lblRep, 0, 0);
            repLblRow.Controls.Add(MakeFeatureHelpBtn("replace"), 1, 0);
            AddStackRow(c1, repLblRow);
            var repGrid = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2, Margin = SP(0, 2, 0, 5) };
            repGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            repGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            _txtReplace = new SearchEditor { Dock = DockStyle.Fill, Font = _fontMono, Margin = SP(0, 2, 4, 2), AccessibleName = "Replace Text" };
            UiDpi.SetCueBanner(_txtReplace, "留空表示删除命中文本...");
            _txtReplace.KeyDown += SearchEditorKeyDown;
            _btnSaveFav = MakeBtn("收藏", "default", 27);
            _btnSaveFav.Dock = DockStyle.None; _btnSaveFav.Width = S(62); _btnSaveFav.Margin = Padding.Empty;
            _btnSaveFav.Click += (s, e) => SaveCurrentPattern();
            repGrid.Controls.Add(_txtReplace, 0, 0);
            repGrid.Controls.Add(_btnSaveFav, 1, 0);
            AddStackRow(c1, repGrid);

            var favGrid = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2, Margin = SP(0, 1, 0, 7) };
            favGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            favGrid.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            _cboSaved = MakeDropDown(SP(0, 2, 4, 2), "Saved Patterns");
            _cboSaved.SelectedIndexChanged += (s, e) =>
            {
                if (_bindingUi) return;
                int i = _cboSaved.SelectedIndex - 1;
                if (i >= 0 && i < _savedPatterns.Count)
                {
                    var item = _savedPatterns[i];
                    int mIdx = GetPrefInt(item, "mode", 0);
                    if (mIdx >= 0 && mIdx < _cboMode.Items.Count) _cboMode.SelectedIndex = mIdx;
                    _txtQuery.Text = item.ContainsKey("query") ? Convert.ToString(item["query"]) : "";
                    _txtReplace.Text = item.ContainsKey("replace") ? Convert.ToString(item["replace"]) : "";
                }
                if (_btnDelSaved != null) _btnDelSaved.Enabled = _cboSaved.SelectedIndex > 0;
            };
            _btnDelSaved = MakeBtn("删除", "danger", 26);
            _btnDelSaved.Dock = DockStyle.None; _btnDelSaved.Width = S(62); _btnDelSaved.Margin = Padding.Empty;
            _btnDelSaved.Enabled = false;
            _btnDelSaved.Click += (s, e) => DeleteSelectedSavedPattern();
            favGrid.Controls.Add(_cboSaved, 0, 0);
            favGrid.Controls.Add(_btnDelSaved, 1, 0);
            AddStackRow(c1, favGrid);

            // Action Buttons Row 1 (with crisp vector icons!)
            var act1 = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 3, Margin = SP(0, 1, 0, 3) };
            act1.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 40F));
            act1.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 30F));
            act1.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 30F));
            _btnSearch = MakeBtn(" 搜索文档", "primary", 34); ApplyBtnIcon(_btnSearch, "search", ColOnPrimary); _btnSearch.Click += (s, e) => RunSearch();
            _btnHl = MakeBtn(" 高亮全部", "default", 34); ApplyBtnIcon(_btnHl, "highlight", ColText); _btnHl.Click += (s, e) => HighlightAllMatches();
            _btnClrHl = MakeBtn(" 清除高亮", "default", 34); ApplyBtnIcon(_btnClrHl, "clear", ColMuted); _btnClrHl.Click += (s, e) => ClearHighlights();
            act1.Controls.Add(_btnSearch, 0, 0);
            act1.Controls.Add(_btnHl, 1, 0);
            act1.Controls.Add(_btnClrHl, 2, 0);
            act1.SizeChanged += (s, e) =>
            {
                bool compact = act1.ClientSize.Width < S(270);
                act1.ColumnStyles[0].Width = compact ? 32F : 40F;
                act1.ColumnStyles[1].Width = compact ? 36F : 30F;
                act1.ColumnStyles[2].Width = compact ? 32F : 30F;
                _btnSearch.Margin = _btnHl.Margin = _btnClrHl.Margin = compact ? SP(1, 3, 1, 3) : SP(3);
                _btnSearch.Font = compact ? _fontSmallBold : _fontBold;
                _btnHl.Font = _btnClrHl.Font = compact ? _fontSmall : _fontBase;
            };
            // Pin primary actions above the splitter, outside the scrolling options.
            act1.Dock = DockStyle.Bottom;
            act1.Padding = SP(0, 4, 0, 0);

            // Highlight Color Picker Bar (selectable color swatch + contextual '?'!)
            var hlColorRow = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 3, Margin = SP(0, 0, 0, 4) };
            hlColorRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            hlColorRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            hlColorRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            var lblHlColor = MakeFieldLabel("高亮颜色:");
            lblHlColor.Anchor = AnchorStyles.Left;
            lblHlColor.Margin = SP(2, 4, 6, 2);
            _cboHlColor = CreateHighlightColorCombo();
            _cboHlColor.AccessibleName = "Highlight Color";
            _cboHlColor.SelectedIndexChanged += (s, e) =>
            {
                if (_bindingUi) return;
                if (_cboAnnoHlColor != null && _cboAnnoHlColor.SelectedIndex != _cboHlColor.SelectedIndex && _cboHlColor.SelectedIndex >= 0)
                {
                    _bindingUi = true;
                    try { _cboAnnoHlColor.SelectedIndex = _cboHlColor.SelectedIndex; } finally { _bindingUi = false; }
                }
                PersistData();
            };
            var btnHlHelp = MakeFeatureHelpBtn("highlight");
            btnHlHelp.Anchor = AnchorStyles.Right;
            btnHlHelp.Margin = SP(4, 3, 0, 2);
            hlColorRow.Controls.Add(lblHlColor, 0, 0);
            hlColorRow.Controls.Add(_cboHlColor, 1, 0);
            hlColorRow.Controls.Add(btnHlHelp, 2, 0);
            AddStackRow(c1, hlColorRow);

            // Action Buttons Row 2
            var act2 = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2, Margin = Padding.Empty };
            act2.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            act2.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            _btnRepOne = MakeBtn(" 替换选中并下一处", "default", 31);
            ApplyBtnIcon(_btnRepOne, "replace", ColAccent);
            _btnRepOne.Click += (s, e) => ReplaceMatches(true);
            // Word can deliver Enter to the focused button without a form's default-button click.
            // If dialog processing already clicked it, KeyDown is never dispatched.
            _btnRepOne.KeyDown += (s, e) =>
            {
                if (e.Handled || e.KeyData != Keys.Enter || !_btnRepOne.Focused) return;
                e.SuppressKeyPress = true;
                _btnRepOne.PerformClick();
            };
            _btnRepAll = MakeBtn(" 全部保格式替换", "danger", 31); ApplyBtnIcon(_btnRepAll, "replace", ColDanger); _btnRepAll.Click += (s, e) => ReplaceMatches(false);
            CompactCaption(_btnRepOne, "替换本处", "Replace");
            CompactCaption(_btnRepAll, "全部替换", "Replace All");
            act2.Controls.Add(_btnRepOne, 0, 0);
            act2.Controls.Add(_btnRepAll, 1, 0);
            AddStackRow(c1, act2);

            // Collapsible Toggles Row
            var togGrid = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2, Margin = SP(0, 0, 0, 7) };
            togGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            togGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            _btnToggleOpts = MakeBtn("▸ 搜索选项与范围", "toggle", 29);
            _btnToggleFmt = MakeBtn("▸ 格式条件过滤", "toggle", 29);
            togGrid.Controls.Add(_btnToggleOpts, 0, 0);
            togGrid.Controls.Add(_btnToggleFmt, 1, 0);
            AddStackRow(stack, togGrid);

            // Collapsible Card: Options & Scope
            var cOpt = CreateCard(stack, "搜索选项与扫描范围");
            _pnlOptions = cOpt;
            _pnlOptions.Visible = false;

            var optGrid = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2, Margin = SP(0, 0, 0, 6) };
            optGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            optGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            _chkIgnoreCase = MakeCheck("忽略大小写 (Alt+C)", false);
            _chkMultiline = MakeCheck("多行匹配 (^/$)", true);
            _chkSelectionOnly = MakeCheck("仅当前选区", false);
            _chkFullHalf = MakeCheck("忽略全半角", true);
            _chkPuncSpace = MakeCheck("忽略标点空格", false);
            _chkScTc = MakeCheck("简繁同搜", true);
            optGrid.Controls.Add(_chkIgnoreCase, 0, 0);
            optGrid.Controls.Add(_chkMultiline, 1, 0);
            optGrid.Controls.Add(_chkSelectionOnly, 0, 1);
            optGrid.Controls.Add(_chkFullHalf, 1, 1);
            optGrid.Controls.Add(_chkPuncSpace, 0, 2);
            optGrid.Controls.Add(_chkScTc, 1, 2);
            WrapGrid(optGrid, 294);
            AddStackRow(cOpt, optGrid);

            var fuzRow = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2, Margin = SP(0, 0, 0, 8) };
            fuzRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            fuzRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            _lblFuzzyDist = new Label { Text = "模糊容错距离:", AutoSize = true, Anchor = AnchorStyles.Left, ForeColor = ColMuted, Font = _fontSmall, UseMnemonic = false, Margin = SP(0, 4, 8, 0) };
            _cboFuzzyDist = MakeDropDown(SP(0, 3, 0, 3));
            PopulateFuzzyCombo(0);
            fuzRow.Controls.Add(_lblFuzzyDist, 0, 0);
            fuzRow.Controls.Add(_cboFuzzyDist, 1, 0);
            WrapGrid(fuzRow, 230);
            AddStackRow(cOpt, fuzRow);

            AddStackRow(cOpt, MakeFieldLabel("文档扫描范围"));
            var scGrid = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 3, Margin = Padding.Empty };
            for (int i = 0; i < 3; i++) scGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 33.33F));
            _chkScopeBody = MakeCheck("正文", true);
            _chkScopeTables = MakeCheck("表格", true);
            _chkScopeHeaders = MakeCheck("页眉页脚", true);
            _chkScopeTextBoxes = MakeCheck("文本框", true);
            _chkScopeFootnotes = MakeCheck("脚注尾注", true);
            scGrid.Controls.Add(_chkScopeBody, 0, 0);
            scGrid.Controls.Add(_chkScopeTables, 1, 0);
            scGrid.Controls.Add(_chkScopeHeaders, 2, 0);
            scGrid.Controls.Add(_chkScopeTextBoxes, 0, 1);
            scGrid.Controls.Add(_chkScopeFootnotes, 1, 1);
            WrapGrid(scGrid, 300);
            AddStackRow(cOpt, scGrid);

            // Collapsible Card: Format Filter
            var fmtHdrRight = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.LeftToRight, WrapContents = false, Margin = Padding.Empty, Padding = Padding.Empty };
            _chkEnableFormat = MakeCheck("启用", false);
            _chkEnableFormat.Margin = SP(0, 2, 6, 0);
            _btnResetFmt = MakeBtn("重置", "link", 22);
            _btnResetFmt.Dock = DockStyle.None; _btnResetFmt.AutoSize = true; _btnResetFmt.Margin = Padding.Empty;
            _btnResetFmt.Click += (s, e) => ResetFormatFilter();
            fmtHdrRight.Controls.Add(_chkEnableFormat);
            fmtHdrRight.Controls.Add(_btnResetFmt);
            fmtHdrRight.Controls.Add(MakeFeatureHelpBtn("format"));

            var cFmt = CreateCard(stack, "格式条件联合过滤", fmtHdrRight);
            _pnlFormat = cFmt;
            _pnlFormat.Visible = false;

            var triGrid = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 3, Margin = SP(0, 0, 0, 7) };
            for (int i = 0; i < 3; i++) triGrid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 33.33F));
            _cboFmtBold = MakeDropDown(SP(0, 2, 3, 2));
            _cboFmtItalic = MakeDropDown(SP(2, 2, 2, 2));
            _cboFmtUnderline = MakeDropDown(SP(3, 2, 0, 2));
            PopulateFormatCombos(0, 0, 0, 0);
            triGrid.Controls.Add(_cboFmtBold, 0, 0);
            triGrid.Controls.Add(_cboFmtItalic, 1, 0);
            triGrid.Controls.Add(_cboFmtUnderline, 2, 0);
            WrapGrid(triGrid, 360);
            AddStackRow(cFmt, triGrid);

            _cboFmtHl = MakeDropDown(SP(0, 2, 4, 0));
            PopulateHighlightCombo(0);
            _txtFmtColor = new TextBox { Dock = DockStyle.Fill, Margin = SP(4, 2, 0, 0) };
            AddFieldPair(cFmt, "高亮状态", _cboFmtHl, "字体颜色", _txtFmtColor);

            _txtFmtStyle = new TextBox { Dock = DockStyle.Fill, Margin = SP(0, 2, 4, 0) };
            _txtFmtFont = new TextBox { Dock = DockStyle.Fill, Margin = SP(4, 2, 0, 0) };
            AddFieldPair(cFmt, "段落样式名", _txtFmtStyle, "字体名称", _txtFmtFont);

            _txtFmtMinSz = new TextBox { Dock = DockStyle.Fill, Margin = SP(0, 2, 4, 0) };
            _txtFmtMaxSz = new TextBox { Dock = DockStyle.Fill, Margin = SP(4, 2, 0, 0) };
            AddFieldPair(cFmt, "最小字号 (pt)", _txtFmtMinSz, "最大字号 (pt)", _txtFmtMaxSz, 0);

            _btnToggleOpts.Click += (s, e) => ToggleSearchGroup(_pnlOptions);
            togGrid.SizeChanged += (s, e) => UpdateToggleButtonTexts();
            page.VisibleChanged += (s, e) => { if (page.Visible) UpdateToggleButtonTexts(); };
            _btnToggleFmt.Click += (s, e) => ToggleSearchGroup(_pnlFormat);
            _cboMode.SelectedIndexChanged += (s, e) =>
            {
                if (_bindingUi) return;
                if (_cboMode.SelectedIndex == 3)
                {
                    _pnlFormat.Visible = true;
                    _chkEnableFormat.Checked = true;
                    UpdateToggleButtonTexts();
                }
                UpdateModeControls();
                RebuildQuickExamples();
                _valTimer.Stop();
                _valTimer.Start();
            };

            // Keep the wrapping rows suspended while the split container is being assembled.
            _searchScroll.SuspendLayout();
            _searchScroll.Controls.Add(stack);
            _splitSearch.Panel1.Controls.Add(_searchScroll);
            _splitSearch.Panel1.Controls.Add(act1);

            // --- BOTTOM PANEL (OwnerDraw Results Card) ---
            var resCard = new Panel
            {
                Dock = DockStyle.Fill,
                BackColor = ColCard,
                Padding = SP(10, 8, 10, 9)
            };
            resCard.Paint += (s, e) => e.Graphics.DrawRectangle(_penBorder, 0, 0, resCard.Width - 1, resCard.Height - 1);

            var resHdr = new TableLayoutPanel
            {
                Dock = DockStyle.Top,
                Height = Math.Max(S(30), _lineH + S(10)),
                ColumnCount = 3,
                BackColor = ColCard,
                Margin = Padding.Empty
            };
            resHdr.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            resHdr.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            resHdr.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            _lblCount = new Label
            {
                Text = "暂无匹配结果",
                Dock = DockStyle.Fill,
                ForeColor = ColMuted,
                Font = _fontSmallBold,
                UseMnemonic = false,
                AutoEllipsis = true,
                TextAlign = ContentAlignment.MiddleLeft
            };
            _btnPrev = MakeBtn("▲", "default", 24); _btnPrev.Dock = DockStyle.None; _btnPrev.Width = S(32); _btnPrev.Margin = SP(2, 2, 2, 2);
            _btnNext = MakeBtn("▼", "default", 24); _btnNext.Dock = DockStyle.None; _btnNext.Width = S(32); _btnNext.Margin = SP(2, 2, 0, 2);
            resHdr.SizeChanged += (s, e) => _btnPrev.Width = _btnNext.Width = Math.Min(S(32), resHdr.ClientSize.Width / 5);
            _btnPrev.Click += (s, e) => StepMatch(-1);
            _btnNext.Click += (s, e) => StepMatch(1);
            resHdr.Controls.Add(_lblCount, 0, 0);
            resHdr.Controls.Add(_btnPrev, 1, 0);
            resHdr.Controls.Add(_btnNext, 2, 0);

            var lvWrap = new Panel { Dock = DockStyle.Fill, BackColor = ColCard };
            _rowImgList = new ImageList { ImageSize = new Size(1, Math.Max(S(24), _lineH + S(8))) };
            _lvResults = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                MultiSelect = false,
                GridLines = false,
                HideSelection = false,
                OwnerDraw = true,
                ShowItemToolTips = true,
                SmallImageList = _rowImgList,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = ColCard,
                Font = _fontBase,
                AccessibleName = "Search Results"
            };
            _lvResults.Columns.Add("位置", S(80));
            _lvResults.Columns.Add("页码", S(44));
            _lvResults.Columns.Add("命中与上下文", S(240));
            _lvResults.DrawColumnHeader += OnDrawResultsHeader;
            _lvResults.DrawItem += (s, e) => { };
            _lvResults.DrawSubItem += OnDrawResultsSubItem;
            _lvResults.GotFocus += (s, e) =>
            {
                // Returning from Replace can leave the query's tools just above the viewport.
                // Wait for list focus so the editor never moves under a click or drag.
                if (_searchScroll.AtQuery && _txtQuery.CanFocus) RevealSearchField(_txtQuery);
            };
            _lvResults.SelectedIndexChanged += (s, e) =>
            {
                DiagLog.Startup("selected row=" + (_lvResults.SelectedIndices.Count == 0 ? -1 : _lvResults.SelectedIndices[0]));
                if (_lvResults.SelectedIndices.Count > 0) JumpToMatch(_lvResults.SelectedIndices[0]);
            };
            _lvResults.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Down || e.KeyCode == Keys.Up)
                {
                    DiagLog.Startup("result arrow=" + e.KeyData + " focused row=" +
                        (_lvResults.FocusedItem == null ? -1 : _lvResults.FocusedItem.Index));
                    // When the list has lost its caret, native handling can consume the first
                    // arrow just restoring row zero. Move once from the actual selection.
                    if (e.Modifiers == Keys.None && _lvResults.FocusedItem == null && _lvResults.SelectedIndices.Count == 1)
                    {
                        e.SuppressKeyPress = true;
                        int index = _lvResults.SelectedIndices[0];
                        int next = index + (e.KeyCode == Keys.Down ? 1 : -1);
                        if (next >= 0 && next < _lvResults.Items.Count) SelectMatchRow(next);
                        else _lvResults.Items[index].Focused = true;
                    }
                }
                if (e.KeyCode == Keys.Enter && _lvResults.SelectedIndices.Count > 0)
                {
                    e.SuppressKeyPress = true;
                    JumpToMatch(_lvResults.SelectedIndices[0]);
                }
            };
            _lvResults.ClientSizeChanged += (s, e) => ResizeMatchColumns(_lvResults, _lblEmptyResults);

            _lblEmptyResults = new Label
            {
                Location = new Point(S(8), _lineH + S(18)),
                Size = new Size(S(320), S(80)),
                AutoEllipsis = true,
                BackColor = ColCard,
                ForeColor = ColMuted,
                Font = _fontSmall,
                UseMnemonic = false,
                TextAlign = ContentAlignment.MiddleCenter
            };

            _lblEmptyResults.SizeChanged += (s, e) => UpdateSearchHint();
            _lvResults.Controls.Add(_lblEmptyResults);
            lvWrap.Controls.Add(_lvResults);

            resCard.Controls.Add(lvWrap);
            resCard.Controls.Add(resHdr);
            _splitSearch.Panel2.Controls.Add(resCard);

            page.Controls.Add(_splitSearch);
            c1.ResumeLayout(false);
            stack.ResumeLayout(false);
            _searchScroll.ResumeLayout(false);
            return page;
        }

        private void RebuildQuickExamples()
        {
            if (_pnlQuickExamples == null || _pnlQuickExamples.IsDisposed) return;
            _pnlQuickExamples.SuspendLayout();
            try
            {
                while (_pnlQuickExamples.Controls.Count > 0)
                {
                    var c = _pnlQuickExamples.Controls[0];
                    _pnlQuickExamples.Controls.RemoveAt(0);
                    c.Dispose();
                }
                int m = _cboMode.SelectedIndex;
                var lblPrefix = new Label
                {
                    Text = _isZh ? "试试点选:" : "Try:",
                    AutoSize = true,
                    ForeColor = ColMuted,
                    Font = _fontSmall,
                    UseMnemonic = false,
                    Margin = SP(0, 5, 4, 2)
                };
                _pnlQuickExamples.Controls.Add(lblPrefix);

                if (m == 0)
                {
                    string[,] exs = {
                        { _isZh ? "金额 \\money" : "Money \\money", @"\money" },
                        { _isZh ? "日期 \\date" : "Date \\date", @"\date" },
                        { _isZh ? "手机 \\phone" : "Phone \\phone", @"\phone" },
                        { _isZh ? "条款 \\clause" : "Clause \\clause", @"\clause" }
                    };
                    for (int i = 0; i < exs.GetLength(0); i++)
                    {
                        string q = exs[i, 1];
                        var b = MakeBtn(exs[i, 0], "example", 23);
                        b.Click += (s, e) => { _txtQuery.Text = q; if (_adapter != null) RunSearch(); };
                        _pnlQuickExamples.Controls.Add(b);
                    }
                }
                else if (m == 1)
                {
                    string[,] exs = {
                        { _isZh ? "合同 AND 违约" : "termA AND termB", _isZh ? "合同 AND 违约" : "contract AND clause" },
                        { _isZh ? "甲方 NEAR/10 赔偿" : "alpha NEAR/10 beta", _isZh ? "甲方 NEAR/10 赔偿" : "party NEAR/10 liability" },
                        { _isZh ? "预算 NOT 草案" : "budget NOT draft", _isZh ? "预算 NOT 草案" : "budget NOT draft" }
                    };
                    for (int i = 0; i < exs.GetLength(0); i++)
                    {
                        string q = exs[i, 1];
                        var b = MakeBtn(exs[i, 0], "example", 23);
                        b.Click += (s, e) => { _txtQuery.Text = q; _txtQuery.Focus(); };
                        _pnlQuickExamples.Controls.Add(b);
                    }
                }
                else if (m == 2)
                {
                    var tip = new Label
                    {
                        Text = _isZh ? "支持简繁同搜、全半角忽略、1~2 字拼写容错（点下方“搜索选项”调距离）" : "SC/TC equiv, full/half-width & typo tolerance (adjust distance in Options)",
                        AutoSize = true,
                        ForeColor = ColAccent,
                        Font = _fontSmall,
                        UseMnemonic = false,
                        Margin = SP(0, 5, 0, 2)
                    };
                    _pnlQuickExamples.Controls.Add(tip);
                }
                else
                {
                    var bBold = MakeBtn(_isZh ? "所有加粗" : "All Bold", "example", 23);
                    bBold.Click += (s, e) => { ResetFormatFilter(); _chkEnableFormat.Checked = true; _cboFmtBold.SelectedIndex = 1; if (_adapter != null) RunSearch(); };
                    var bRed = MakeBtn(_isZh ? "红色文字" : "Red Text", "example", 23);
                    bRed.Click += (s, e) => { ResetFormatFilter(); _chkEnableFormat.Checked = true; _txtFmtColor.Text = "#DC2626"; if (_adapter != null) RunSearch(); };
                    var bHl = MakeBtn(_isZh ? "任意高亮" : "Highlighted", "example", 23);
                    bHl.Click += (s, e) => { ResetFormatFilter(); _chkEnableFormat.Checked = true; _cboFmtHl.SelectedIndex = 1; if (_adapter != null) RunSearch(); };
                    _pnlQuickExamples.Controls.Add(bBold);
                    _pnlQuickExamples.Controls.Add(bRed);
                    _pnlQuickExamples.Controls.Add(bHl);
                }
            }
            finally { _pnlQuickExamples.ResumeLayout(true); }
        }

        private Rectangle CellTextBounds(Rectangle bounds)
        {
            int pad = Math.Min(S(4), bounds.Width / 12);
            return new Rectangle(bounds.X + pad, bounds.Y, Math.Max(1, bounds.Width - 2 * pad), bounds.Height);
        }

        private void OnDrawResultsHeader(object sender, DrawListViewColumnHeaderEventArgs e)
        {
            e.Graphics.FillRectangle(_brHdrBg, e.Bounds);
            e.Graphics.DrawLine(_penBorder, e.Bounds.Left, e.Bounds.Bottom - 1, e.Bounds.Right, e.Bounds.Bottom - 1);
            var textRect = CellTextBounds(e.Bounds);
            var flags = TextFormatFlags.SingleLine | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix;
            string caption = e.Header.Text;
            if (TextRenderer.MeasureText(e.Graphics, caption, _fontSmallBold, Size.Empty, flags).Width > textRect.Width)
            {
                // Shorten only the painted caption. Keep the full accessible column name.
                bool batch = sender == _lvBatchPreview;
                if (e.ColumnIndex == 2) caption = batch ? (_isZh ? "替换预览" : "Preview") : (_isZh ? "命中" : "Match");
                else if (e.ColumnIndex == (batch ? 1 : 0)) caption = _isZh ? "位置" : "Loc.";
                else caption = batch ? "#" : (_isZh ? "页" : "P.");
            }
            TextRenderer.DrawText(e.Graphics, caption, _fontSmallBold, textRect, ColMuted,
                flags | TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis);
        }

        private void OnDrawResultsSubItem(object sender, DrawListViewSubItemEventArgs e)
        {
            bool sel = e.Item.Selected;
            Brush bg = sel ? _brSelBg : ((e.ItemIndex % 2 == 1) ? _brZebraBg : _brCardBg);
            e.Graphics.FillRectangle(bg, e.Bounds);
            e.Graphics.DrawLine(_penBorder, e.Bounds.Left, e.Bounds.Bottom - 1, e.Bounds.Right, e.Bounds.Bottom - 1);

            var rect = CellTextBounds(e.Bounds);
            if (e.ColumnIndex == 0)
            {
                TextRenderer.DrawText(e.Graphics, e.SubItem.Text, _fontSmallBold, rect, sel ? ColAccent : ColText,
                    TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
                return;
            }
            if (e.ColumnIndex == 1)
            {
                TextRenderer.DrawText(e.Graphics, e.SubItem.Text, _fontSmall, rect, ColMuted,
                    TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
                return;
            }

            var m = e.Item.Tag as Dictionary<string, object>;
            if (m == null)
            {
                TextRenderer.DrawText(e.Graphics, e.SubItem.Text, _fontBase, rect, ColText,
                    TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
                return;
            }

            string before = CleanSnippet(m.ContainsKey("before") ? Convert.ToString(m["before"]) : "");
            string hit = CleanSnippet(m.ContainsKey("matchText") ? Convert.ToString(m["matchText"]) : "");
            string after = CleanSnippet(m.ContainsKey("after") ? Convert.ToString(m["after"]) : "");
            if (before.Length > 18)
            {
                int start = before.Length - 18;
                if (char.IsLowSurrogate(before[start])) start++;
                before = "…" + before.Substring(start);
            }

            TextFormatFlags measureFlags = TextFormatFlags.SingleLine | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix;
            int x = rect.Left;
            int maxR = rect.Right;
            int yMid = rect.Top + (rect.Height - _lineH) / 2;

            if (!string.IsNullOrEmpty(before) && x < maxR)
            {
                Size szB = TextRenderer.MeasureText(e.Graphics, before, _fontBase, new Size(maxR - x, rect.Height), measureFlags);
                int wB = Math.Min(szB.Width, rect.Width / 3);
                TextRenderer.DrawText(e.Graphics, before, _fontBase, new Rectangle(x, rect.Top, wB, rect.Height), ColMuted,
                    measureFlags | TextFormatFlags.VerticalCenter | TextFormatFlags.Right);
                x += wB;
            }

            if (!string.IsNullOrEmpty(hit) && x < maxR)
            {
                Size szH = TextRenderer.MeasureText(e.Graphics, hit, _fontBold, new Size(Math.Max(1, maxR - x - S(4)), rect.Height), measureFlags);
                int pillPad = S(3);
                int wH = Math.Min(szH.Width + pillPad * 2, maxR - x);
                var pillRect = new Rectangle(x, Math.Max(rect.Top + S(2), yMid - S(1)), Math.Max(1, wH), Math.Min(rect.Height - S(4), _lineH + S(2)));
                e.Graphics.FillRectangle(_brMatchPill, pillRect);
                TextRenderer.DrawText(e.Graphics, hit, _fontBold, new Rectangle(pillRect.X + pillPad, rect.Top, Math.Max(1, pillRect.Width - pillPad), rect.Height), ColPillText,
                    TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
                x += wH + S(2);
            }

            if (!string.IsNullOrEmpty(after) && x < maxR)
            {
                TextRenderer.DrawText(e.Graphics, after, _fontBase, new Rectangle(x, rect.Top, Math.Max(1, maxR - x), rect.Height), ColText,
                    TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
            }
        }

        private static string CleanSnippet(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s.Replace("\r", " ").Replace("\n", " ").Replace("\v", " ").Replace("\t", " ");
        }

        private string FormatLocationForUi(string raw)
        {
            if (_isZh || string.IsNullOrEmpty(raw)) return raw ?? "";
            return raw
                .Replace("正文 ", "Body ")
                .Replace("选区 ", "Sel ")
                .Replace("表", "Tbl")
                .Replace("页眉 ", "Hdr ")
                .Replace("页脚 ", "Ftr ")
                .Replace("文本框 ", "Box ")
                .Replace("脚注 ", "Fn ")
                .Replace("尾注 ", "En ");
        }

        private void StepMatch(int delta)
        {
            if (_lvResults.Items.Count == 0) return;
            int cur = _lvResults.SelectedIndices.Count > 0 ? _lvResults.SelectedIndices[0] : -1;
            int next = (cur + delta + _lvResults.Items.Count) % _lvResults.Items.Count;
            SelectMatchRow(next);
        }

        private void SelectMatchRow(int index)
        {
            _lvResults.SelectedIndices.Clear();
            var item = _lvResults.Items[index];
            // Selection invokes the host synchronously and may pump other input messages.
            item.Focused = true;
            item.EnsureVisible();
            item.Selected = true;
        }

        private void PopulateModeCombo(int selectIdx)
        {
            _bindingUi = true;
            try
            {
                _cboMode.Items.Clear();
                if (_isZh) _cboMode.Items.AddRange(new object[] { "正则 + 宏", "布尔 / NEAR 邻近", "宽松 / 模糊", "仅按格式查找" });
                else _cboMode.Items.AddRange(new object[] { "Regex + Macros", "Boolean / NEAR", "Loose / Fuzzy", "Format Only" });
                _cboMode.SelectedIndex = Math.Max(0, Math.Min(_cboMode.Items.Count - 1, selectIdx));
            }
            finally { _bindingUi = false; }
        }

        private void PopulateFuzzyCombo(int selectIdx)
        {
            _bindingUi = true;
            try
            {
                _cboFuzzyDist.Items.Clear();
                if (_isZh) _cboFuzzyDist.Items.AddRange(new object[] { "0 (精确)", "1 (允许 1 字符差异)", "2 (允许 2 字符差异)" });
                else _cboFuzzyDist.Items.AddRange(new object[] { "0 (Exact)", "1 (Allow 1 edit)", "2 (Allow 2 edits)" });
                _cboFuzzyDist.SelectedIndex = Math.Max(0, Math.Min(_cboFuzzyDist.Items.Count - 1, selectIdx));
            }
            finally { _bindingUi = false; }
        }

        private void PopulateFormatCombos(int bIdx, int iIdx, int uIdx, int hlIdx)
        {
            _bindingUi = true;
            try
            {
                FillTri(_cboFmtBold, _isZh ? "加粗" : "Bold", bIdx);
                FillTri(_cboFmtItalic, _isZh ? "斜体" : "Italic", iIdx);
                FillTri(_cboFmtUnderline, _isZh ? "下划线" : "Underline", uIdx);
                if (_cboFmtHl != null) PopulateHighlightCombo(hlIdx);
            }
            finally { _bindingUi = false; }
        }

        private void PopulateHighlightCombo(int selectIdx)
        {
            _cboFmtHl.Items.Clear();
            if (_isZh) _cboFmtHl.Items.AddRange(new object[] { "高亮: 不限", "任意高亮", "无高亮", "黄色高亮" });
            else _cboFmtHl.Items.AddRange(new object[] { "HL: Any", "Highlighted", "No Highlight", "Yellow" });
            _cboFmtHl.SelectedIndex = Math.Max(0, Math.Min(_cboFmtHl.Items.Count - 1, selectIdx));
        }

        private void FillTri(ComboBox c, string label, int idx)
        {
            c.Items.Clear();
            if (_isZh) c.Items.AddRange(new object[] { label + ": 不限", label + ": 是", label + ": 否" });
            else c.Items.AddRange(new object[] { label + ": Any", label + ": Yes", label + ": No" });
            c.SelectedIndex = Math.Max(0, Math.Min(2, idx));
        }

        private void ResetFormatFilter()
        {
            PopulateFormatCombos(0, 0, 0, 0);
            _txtFmtColor.Text = "";
            _txtFmtStyle.Text = "";
            _txtFmtFont.Text = "";
            _txtFmtMinSz.Text = "";
            _txtFmtMaxSz.Text = "";
            SetStatus(_isZh ? "已重置格式过滤条件" : "Format filter reset");
        }

        private void UpdateModeControls()
        {
            int m = _cboMode.SelectedIndex;
            bool isRegex = m == 0;
            bool isBool = m == 1;
            bool isFuzzy = m == 2;
            bool isFmtOnly = m == 3;

            _txtQuery.Enabled = !isFmtOnly;
            _txtQuery.BackColor = isFmtOnly ? ColAlt : ColCard;
            _lblQueryPlaceholder.Visible = !isFmtOnly && string.IsNullOrEmpty(_txtQuery.Text);
            _lblQueryPlaceholder.Text = isRegex
                ? (_isZh ? "输入关键词或正则，如 \\money" : "Keyword or regex, e.g. \\money")
                : (isBool
                    ? (_isZh ? "如 违约 NEAR/10 赔偿" : "e.g. term NEAR/10 value")
                    : (_isZh ? "输入模糊查找的关键词" : "Keywords for fuzzy search"));

            _btnToggleMacros.Enabled = isRegex;
            if (!isRegex && _pnlMacros.Visible) { _pnlMacros.Visible = false; UpdateToggleButtonTexts(); }

            _chkMultiline.Enabled = isRegex;
            _chkIgnoreCase.Enabled = !isFmtOnly;
            _chkFullHalf.Enabled = isFuzzy;
            _chkPuncSpace.Enabled = isFuzzy;
            _chkScTc.Enabled = isBool || isFuzzy;
            _cboFuzzyDist.Enabled = isFuzzy;
            _lblFuzzyDist.ForeColor = isFuzzy ? ColAccent : ColMuted;
        }

        private void ValidateQueryLive()
        {
            if (IsDisposed || _cboMode.SelectedIndex == 3)
            {
                if (_lblQueryHint != null) _lblQueryHint.Visible = false;
                return;
            }
            string q = _txtQuery.Text;
            if (string.IsNullOrWhiteSpace(q))
            {
                _txtQuery.BackColor = ColCard;
                _lblQueryHint.Visible = false;
                return;
            }
            try
            {
                var opts = new Dictionary<string, object>
                {
                    { "mode", CurrentModeKey() },
                    { "query", q },
                    { "ignoreCase", _chkIgnoreCase.Checked },
                    { "multiline", _chkMultiline.Checked },
                    { "ignoreFullHalf", _chkFullHalf.Checked },
                    { "ignorePuncSpace", _chkPuncSpace.Checked },
                    { "scTcEquiv", _chkScTc.Checked },
                    { "fuzzyDistance", _cboFuzzyDist.SelectedIndex }
                };
                var res = RustCoreBridge.Invoke("validate_query", new Dictionary<string, object> { { "options", opts } }) as Dictionary<string, object>;
                if (res == null) return;
                bool valid = res.ContainsKey("valid") && Convert.ToBoolean(res["valid"]);
                string err = res.ContainsKey("error") && res["error"] != null ? Convert.ToString(res["error"]) : "";
                string expanded = res.ContainsKey("expanded") && res["expanded"] != null ? Convert.ToString(res["expanded"]) : "";

                if (!valid)
                {
                    _txtQuery.BackColor = ColDangerBg;
                    _lblQueryHint.ForeColor = ColDanger;
                    _lblQueryHint.Text = (_isZh ? "✕ 语法错误: " : "✕ Syntax error: ") + err;
                    _lblQueryHint.Visible = true;
                }
                else
                {
                    _txtQuery.BackColor = ColCard;
                    if (!string.IsNullOrEmpty(expanded) && expanded != q && _cboMode.SelectedIndex == 0)
                    {
                        string preview = expanded.Length > 72 ? expanded.Substring(0, 72) + "…" : expanded;
                        _lblQueryHint.ForeColor = ColAccent;
                        _lblQueryHint.Text = (_isZh ? "✓ 宏已展开: " : "✓ Expanded: ") + preview;
                        _lblQueryHint.Visible = true;
                    }
                    else
                    {
                        _lblQueryHint.Visible = false;
                    }
                }
            }
            catch { }
        }

        // Give the editor/list rows room after localized labels and toolbars have wrapped.
        // The page can scroll vertically without forcing a minimum width onto the host.
        private sealed class PageGrid : TableLayoutPanel
        {
            private readonly int _contentHeight;

            internal PageGrid(int rows, int contentHeight)
            {
                _contentHeight = contentHeight;
                Dock = DockStyle.Fill;
                ColumnCount = 1;
                RowCount = rows;
                ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
                BackColor = ColBg;
            }

            protected override void OnLayout(LayoutEventArgs e)
            {
                base.OnLayout(e);
                var page = Parent as Panel;
                if (page == null || !page.AutoScroll) return;
                int height = page.Padding.Vertical + _contentHeight;
                int[] rows = GetRowHeights();
                for (int i = 0; i < rows.Length && i < RowStyles.Count; i++)
                    if (RowStyles[i].SizeType == SizeType.AutoSize) height += rows[i];
                if (page.AutoScrollMinSize.Height != height) page.AutoScrollMinSize = new Size(0, height);
            }
        }

        private Panel BuildBatchPage()
        {
            var page = new Panel { Dock = DockStyle.Fill, BackColor = ColBg, Padding = SP(11, 9, 11, 10), AutoScroll = true };
            var layout = new PageGrid(8, S(166));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 42F));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 58F));

            var r1 = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2, Margin = SP(0, 0, 0, 5) };
            r1.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            r1.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            _cboProfiles = MakeDropDown(SP(0, 3, 6, 3));
            var btnDelP = MakeBtn("删除方案", "danger", 29); btnDelP.Dock = DockStyle.None; btnDelP.Width = S(86); btnDelP.Margin = Padding.Empty;
            r1.SizeChanged += (s, e) => btnDelP.Width = Math.Min(S(86), r1.ClientSize.Width * 2 / 5);
            btnDelP.Click += (s, e) => DeleteBatchProfile();
            _cboProfiles.SelectedIndexChanged += (s, e) => { if (!_bindingUi) LoadSelectedBatchProfile(); };
            r1.Controls.Add(_cboProfiles, 0, 0);
            r1.Controls.Add(btnDelP, 1, 0);

            var r2 = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2, Margin = SP(0, 0, 0, 5) };
            r2.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            r2.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            _txtProfileName = new TextBox { Dock = DockStyle.Fill, Margin = SP(0, 3, 6, 3) };
            var btnSaveP = MakeBtn("保存方案", "default", 29); btnSaveP.Dock = DockStyle.None; btnSaveP.Width = S(86); btnSaveP.Margin = Padding.Empty;
            r2.SizeChanged += (s, e) => btnSaveP.Width = Math.Min(S(86), r2.ClientSize.Width * 2 / 5);
            btnSaveP.Click += (s, e) => SaveBatchProfile();
            r2.Controls.Add(_txtProfileName, 0, 0);
            r2.Controls.Add(btnSaveP, 1, 0);

            var batchHintRow = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2, Margin = SP(0, 0, 0, 2) };
            batchHintRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            batchHintRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            var lblHint = MakeFieldLabel("每行一条规则：正则 => 替换文本（# 注释，字面请写 \\=>）");
            _wrapLabels.Add(lblHint);
            batchHintRow.Controls.Add(lblHint, 0, 0);
            batchHintRow.Controls.Add(MakeFeatureHelpBtn("batch"), 1, 0);

            _txtBatchRules = new TextBox { Multiline = true, Dock = DockStyle.Fill, Font = _fontMono, ScrollBars = ScrollBars.Both, BorderStyle = BorderStyle.FixedSingle, Margin = SP(0, 2, 0, 6) };

            var act = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2, RowCount = 2, Margin = SP(0, 0, 0, 6) };
            act.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            act.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            var btnPre = MakeBtn("预演命中结果", "default", 32); btnPre.Click += (s, e) => PreviewBatchRules();
            _btnRunBatch = MakeBtn(" 一键执行批量清洗", "primary", 32); ApplyBtnIcon(_btnRunBatch, "play", ColOnPrimary); _btnRunBatch.Click += (s, e) => RunBatchRules();
            var btnExp = MakeBtn("导出 JSON 方案", "default", 28); btnExp.Click += (s, e) => ExportBatchProfiles();
            var btnImp = MakeBtn("导入 JSON 方案", "default", 28); btnImp.Click += (s, e) => ImportBatchProfiles();
            CompactCaption(_btnRunBatch, "执行清洗", "Run Batch");
            CompactCaption(btnExp, "导出 JSON", "Export JSON");
            CompactCaption(btnImp, "导入 JSON", "Import JSON");
            act.Controls.Add(btnPre, 0, 0);
            act.Controls.Add(_btnRunBatch, 1, 0);
            act.Controls.Add(btnExp, 0, 1);
            act.Controls.Add(btnImp, 1, 1);

            _lblBatchReportHdr = MakeFieldLabel("预演具体命中结果（点击可跳转定位）");
            _lblBatchSummaryLine = new Label
            {
                Text = "点击「预演命中结果」可查看每条规则的具体命中内容与替换前后对比。",
                AutoSize = true,
                ForeColor = ColMuted,
                Font = _fontSmall,
                UseMnemonic = false,
                Margin = SP(0, 0, 0, 4)
            };
            _wrapLabels.Add(_lblBatchSummaryLine);

            _batchImgList = new ImageList { ImageSize = new Size(1, Math.Max(S(24), _lineH + S(8))) };
            _lvBatchPreview = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                MultiSelect = false,
                HideSelection = false,
                OwnerDraw = true,
                ShowItemToolTips = true,
                SmallImageList = _batchImgList,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = ColCard,
                Font = _fontBase,
                AccessibleName = "Batch Preview Results"
            };
            _lvBatchPreview.Columns.Add("规则", S(42));
            _lvBatchPreview.Columns.Add("位置", S(76));
            _lvBatchPreview.Columns.Add("原文命中 ──▶ 替换后预览", S(240));
            _lvBatchPreview.DrawColumnHeader += OnDrawResultsHeader;
            _lvBatchPreview.DrawItem += (s, e) => { };
            _lvBatchPreview.DrawSubItem += OnDrawBatchPreviewSubItem;
            _lvBatchPreview.SelectedIndexChanged += (s, e) =>
            {
                if (_lvBatchPreview.SelectedIndices.Count > 0)
                    JumpToBatchPreviewItem(_lvBatchPreview.SelectedIndices[0]);
            };
            _lvBatchPreview.ClientSizeChanged += (s, e) => ResizeMatchColumns(_lvBatchPreview, _lblBatchEmpty);

            _lblBatchEmpty = new Label
            {
                Location = new Point(S(8), _lineH + S(16)),
                Size = new Size(S(300), S(60)),
                AutoEllipsis = true,
                BackColor = ColCard,
                ForeColor = ColMuted,
                Font = _fontSmall,
                UseMnemonic = false,
                TextAlign = ContentAlignment.MiddleCenter
            };
            _lblBatchEmpty.SizeChanged += (s, e) => UpdateBatchHint();
            _lvBatchPreview.Controls.Add(_lblBatchEmpty);

            layout.Controls.Add(r1, 0, 0);
            layout.Controls.Add(r2, 0, 1);
            layout.Controls.Add(batchHintRow, 0, 2);
            layout.Controls.Add(_txtBatchRules, 0, 3);
            layout.Controls.Add(act, 0, 4);
            layout.Controls.Add(_lblBatchReportHdr, 0, 5);
            layout.Controls.Add(_lblBatchSummaryLine, 0, 6);
            layout.Controls.Add(_lvBatchPreview, 0, 7);
            page.Controls.Add(layout);
            return page;
        }

        private void OnDrawBatchPreviewSubItem(object sender, DrawListViewSubItemEventArgs e)
        {
            bool sel = e.Item.Selected;
            Brush bg = sel ? _brSelBg : ((e.ItemIndex % 2 == 1) ? _brZebraBg : _brCardBg);
            e.Graphics.FillRectangle(bg, e.Bounds);
            e.Graphics.DrawLine(_penBorder, e.Bounds.Left, e.Bounds.Bottom - 1, e.Bounds.Right, e.Bounds.Bottom - 1);

            var rect = CellTextBounds(e.Bounds);
            if (e.ColumnIndex == 0)
            {
                TextRenderer.DrawText(e.Graphics, e.SubItem.Text, _fontSmallBold, rect, ColAccent,
                    TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
                return;
            }
            if (e.ColumnIndex == 1)
            {
                TextRenderer.DrawText(e.Graphics, e.SubItem.Text, _fontSmall, rect, ColMuted,
                    TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
                return;
            }

            var d = e.Item.Tag as Dictionary<string, object>;
            if (d == null)
            {
                TextRenderer.DrawText(e.Graphics, e.SubItem.Text, _fontBase, rect, ColText,
                    TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix);
                return;
            }

            string oldTxt = CleanSnippet(d.ContainsKey("matchText") ? Convert.ToString(d["matchText"]) : "");
            string newTxt = CleanSnippet(d.ContainsKey("newText") ? Convert.ToString(d["newText"]) : "");
            bool isDelete = string.IsNullOrEmpty(newTxt);
            string displayNew = isDelete ? (_isZh ? "(删除)" : "(delete)") : newTxt;

            TextFormatFlags mf = TextFormatFlags.SingleLine | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix;
            int x = rect.Left;
            int maxR = rect.Right;
            int yMid = rect.Top + (rect.Height - _lineH) / 2;
            int pad = S(3);

            const string arrow = "→";
            int arrowWidth = TextRenderer.MeasureText(e.Graphics, arrow, _fontSmallBold, Size.Empty, mf).Width + S(2);

            // Original match pill (amber)
            if (x < maxR)
            {
                int availHalf = Math.Max(1, (rect.Width - arrowWidth - 2 * pad) / 2);
                Size szOld = TextRenderer.MeasureText(e.Graphics, oldTxt, _fontBold, new Size(availHalf, rect.Height), mf);
                int wOld = Math.Min(szOld.Width + pad * 2, availHalf);
                var pr = new Rectangle(x, Math.Max(rect.Top + S(2), yMid - S(1)), Math.Max(1, wOld), Math.Min(rect.Height - S(4), _lineH + S(2)));
                e.Graphics.FillRectangle(_brMatchPill, pr);
                TextRenderer.DrawText(e.Graphics, oldTxt, _fontBold, new Rectangle(pr.X + pad, rect.Top, Math.Max(1, pr.Width - pad), rect.Height), ColPillText,
                    TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
                x += wOld + S(3);
            }

            // Arrow
            if (x < maxR)
            {
                int wA = Math.Min(arrowWidth, maxR - x);
                TextRenderer.DrawText(e.Graphics, arrow, _fontSmallBold, new Rectangle(x, rect.Top, wA, rect.Height), ColMuted,
                    TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
                x += wA + S(3);
            }

            // Replacement preview pill (emerald green or soft red for delete)
            if (x < maxR)
            {
                int rem = maxR - x;
                Size szNew = TextRenderer.MeasureText(e.Graphics, displayNew, _fontBold, new Size(rem, rect.Height), mf);
                int wNew = Math.Min(szNew.Width + pad * 2, rem);
                var pr2 = new Rectangle(x, Math.Max(rect.Top + S(2), yMid - S(1)), Math.Max(1, wNew), Math.Min(rect.Height - S(4), _lineH + S(2)));
                if (isDelete)
                {
                    using (var brDel = new SolidBrush(ColDangerBg)) e.Graphics.FillRectangle(brDel, pr2);
                    TextRenderer.DrawText(e.Graphics, displayNew, _fontSmallBold, new Rectangle(pr2.X + pad, rect.Top, Math.Max(1, pr2.Width - pad), rect.Height), ColDanger,
                        TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
                }
                else
                {
                    e.Graphics.FillRectangle(_brNewPill, pr2);
                    TextRenderer.DrawText(e.Graphics, displayNew, _fontBold, new Rectangle(pr2.X + pad, rect.Top, Math.Max(1, pr2.Width - pad), rect.Height), ColNewPillText,
                        TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
                }
            }
        }

        private void JumpToBatchPreviewItem(int idx)
        {
            if (_adapter == null || idx < 0 || idx >= _batchPreviewItems.Count) return;
            try
            {
                var item = _batchPreviewItems[idx];
                if (!item.ContainsKey("segmentId")) return;
                var req = new Dictionary<string, object>
                {
                    { "segmentId", item["segmentId"] },
                    { "start", item["start"] },
                    { "length", item["length"] },
                    { "expectedText", item["matchText"] }
                };
                SelectRange(req);
            }
            catch (Exception ex) { SetStatus(ex.Message, true); }
        }

        private Panel BuildExtractPage()
        {
            var page = new Panel { Dock = DockStyle.Fill, BackColor = ColBg, Padding = SP(11, 9, 11, 10), AutoScroll = true };
            var layout = new PageGrid(7, S(90));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var opts = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, WrapContents = true, Margin = SP(0, 0, 0, 5) };
            _chkDedupe = MakeCheck("结果自动去重", false);
            _chkWithLoc = MakeCheck("附带位置与页码", true);
            _chkDedupe.CheckedChanged += (s, e) => RefreshExtractPreview();
            _chkWithLoc.CheckedChanged += (s, e) => RefreshExtractPreview();
            _chkDedupe.Margin = SP(0, 2, 14, 2);
            opts.Controls.Add(_chkDedupe);
            opts.Controls.Add(_chkWithLoc);

            var btns = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 3, Margin = SP(0, 0, 0, 6) };
            btns.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 40F));
            btns.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 30F));
            btns.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 30F));
            var btnCopy = MakeBtn(" 复制命中文本", "primary", 32); ApplyBtnIcon(btnCopy, "copy", ColOnPrimary);
            btnCopy.Click += (s, e) =>
            {
                if (_matches.Count == 0) { SetStatus(_isZh ? "请先在「搜索替换」页执行搜索" : "Run a search first", true); return; }
                if (!string.IsNullOrEmpty(_txtExtractPreview.Text))
                {
                    try { Clipboard.SetText(_txtExtractPreview.Text); SetStatus(_isZh ? "已复制到剪贴板" : "Copied to clipboard"); }
                    catch (Exception ex) { SetStatus(ex.Message, true); }
                }
            };
            var btnTxt = MakeBtn(" 导出 TXT", "default", 32); ApplyBtnIcon(btnTxt, "export", ColText); btnTxt.Click += (s, e) => ExportMatchesFile("txt");
            var btnCsv = MakeBtn(" 导出 CSV", "default", 32); ApplyBtnIcon(btnCsv, "export", ColText); btnCsv.Click += (s, e) => ExportMatchesFile("csv");
            CompactCaption(btnCopy, "复制命中", "Copy");
            CompactCaption(btnTxt, "TXT", "TXT");
            CompactCaption(btnCsv, "CSV", "CSV");
            btns.Controls.Add(btnCopy, 0, 0);
            btns.Controls.Add(btnTxt, 1, 0);
            btns.Controls.Add(btnCsv, 2, 0);

            _lblExtractHdr = MakeFieldLabel("命中提取预览");
            _txtExtractPreview = new TextBox
            {
                Multiline = true, ReadOnly = true, Dock = DockStyle.Fill, Font = _fontMonoSmall,
                ScrollBars = ScrollBars.Both, BackColor = ColCard, BorderStyle = BorderStyle.FixedSingle, Margin = SP(0, 2, 0, 6)
            };

            var annoHdr = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2, Margin = SP(0, 0, 0, 3) };
            annoHdr.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            annoHdr.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            annoHdr.Controls.Add(MakeFieldLabel("对全部命中项批量永久标注"), 0, 0);
            annoHdr.Controls.Add(MakeFeatureHelpBtn("annotate"), 1, 0);

            // Equal thirds for text formatting, equal halves for color and highlight.
            var anno1 = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 6, RowCount = 2, Margin = SP(0, 0, 0, 5) };
            for (int i = 0; i < 6; i++) anno1.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F / 6));
            var bBold = MakeBtn("批量加粗", "default", 30); bBold.Click += (s, e) => AnnotateAll("bold", null, null);
            var bRed = MakeBtn("字体标红", "default", 30); bRed.Click += (s, e) => AnnotateAll("color", "#DC2626", null);
            var bBlue = MakeBtn("字体标蓝", "default", 30); bBlue.Click += (s, e) => AnnotateAll("color", "#2563EB", null);
            CompactCaption(bBold, "加粗", "Bold");
            CompactCaption(bRed, "标红", "Red");
            CompactCaption(bBlue, "标蓝", "Blue");
            _cboAnnoHlColor = CreateHighlightColorCombo();
            _cboAnnoHlColor.AccessibleName = "Permanent Highlight Color";
            _btnAnnoHl = MakeBtn("永久高亮", "default", 30);
            CompactCaption(_btnAnnoHl, "永久高亮", "Highlight");
            _btnAnnoHl.Click += (s, e) => AnnotateAll("highlight", SelectedHlColorKey(_cboAnnoHlColor), null);
            anno1.Controls.Add(bBold, 0, 0);
            anno1.Controls.Add(bRed, 2, 0);
            anno1.Controls.Add(bBlue, 4, 0);
            foreach (Button b in new[] { bBold, bRed, bBlue }) anno1.SetColumnSpan(b, 2);
            anno1.Controls.Add(_cboAnnoHlColor, 0, 1);
            anno1.SetColumnSpan(_cboAnnoHlColor, 3);
            anno1.Controls.Add(_btnAnnoHl, 3, 1);
            anno1.SetColumnSpan(_btnAnnoHl, 3);

            var anno2 = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2, Margin = Padding.Empty };
            anno2.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            anno2.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            _txtComment = new TextBox { Dock = DockStyle.Fill, Text = "请复核", Margin = SP(0, 3, 6, 3) };
            _btnAnnoComment = MakeBtn("批量加批注", "primary", 30); _btnAnnoComment.Dock = DockStyle.None; _btnAnnoComment.Width = S(110); _btnAnnoComment.Margin = Padding.Empty;
            anno2.SizeChanged += (s, e) => _btnAnnoComment.Width = Math.Min(S(124), anno2.ClientSize.Width / 2);
            CompactCaption(_btnAnnoComment, "加批注", "Comment");
            _btnAnnoComment.Click += (s, e) => AnnotateAll("comment", null, _txtComment.Text);
            anno2.Controls.Add(_txtComment, 0, 0);
            anno2.Controls.Add(_btnAnnoComment, 1, 0);

            layout.Controls.Add(opts, 0, 0);
            layout.Controls.Add(btns, 0, 1);
            layout.Controls.Add(_lblExtractHdr, 0, 2);
            layout.Controls.Add(_txtExtractPreview, 0, 3);
            layout.Controls.Add(annoHdr, 0, 4);
            layout.Controls.Add(anno1, 0, 5);
            layout.Controls.Add(anno2, 0, 6);
            page.Controls.Add(layout);
            return page;
        }

        private Panel BuildRegexRefPage()
        {
            var page = new Panel { Dock = DockStyle.Fill, BackColor = ColBg, Padding = SP(11, 9, 11, 10), AutoScroll = true };
            var layout = new PageGrid(5, S(132));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            var lblTip = MakeFieldLabel("正则表达式完整速查表（双击任一行即可直接插入查找框/替换框）");
            _wrapLabels.Add(lblTip);

            _txtRegexFilter = new TextBox { Dock = DockStyle.Fill, Font = _fontBase, Margin = SP(0, 3, 0, 5), AccessibleName = "Filter Regex Table" };
            _txtRegexFilter.TextChanged += (s, e) => PopulateRegexRefList();

            var catWrap = new FlowLayoutPanel
            {
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                BackColor = ColBg,
                Margin = SP(0, 0, 0, 6),
                Padding = Padding.Empty
            };
            string[,] cats = {
                { "all",     "全部",     "All" },
                { "combo",   "复合实战", "Recipes" },
                { "chars",   "字符类",   "Chars" },
                { "quant",   "量词",     "Repeat" },
                { "anchor",  "边界",     "Anchors" },
                { "group",   "分组/前瞻", "Groups" },
                { "macro",   "内置宏",   "Macros" },
                { "replace", "替换指令", "Replace" }
            };
            for (int i = 0; i < cats.GetLength(0); i++)
            {
                string ck = cats[i, 0];
                var b = MakeBtn(cats[i, 1], "example", 24);
                b.Tag = ck;
                b.Click += (s, e) =>
                {
                    _activeRegexCat = ck;
                    UpdateRegexCatStyles();
                    PopulateRegexRefList();
                };
                _regexCatBtns.Add(b);
                catWrap.Controls.Add(b);
            }

            _regexImgList = new ImageList { ImageSize = new Size(1, Math.Max(S(24), _lineH + S(7))) };
            _lvRegexRef = new ListView
            {
                Dock = DockStyle.Fill,
                View = View.Details,
                FullRowSelect = true,
                MultiSelect = false,
                GridLines = true,
                HideSelection = false,
                ShowItemToolTips = true,
                SmallImageList = _regexImgList,
                BorderStyle = BorderStyle.FixedSingle,
                BackColor = ColCard,
                Font = _fontSmall,
                AccessibleName = "Regex Reference Table"
            };
            _lvRegexRef.Columns.Add("语法", S(74));
            _lvRegexRef.Columns.Add("说明", S(170));
            _lvRegexRef.Columns.Add("示例", S(130));
            _lvRegexRef.DoubleClick += (s, e) => InsertSelectedRegexRef(false);
            _lvRegexRef.SizeChanged += (s, e) => ResizeRegexRefColumns();

            var botRow = new TableLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, ColumnCount = 2, Margin = SP(0, 6, 0, 0) };
            botRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            botRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            _btnInsertRegexQuery = MakeBtn("插入到查找框", "primary", 31);
            _btnInsertRegexQuery.Click += (s, e) => InsertSelectedRegexRef(true, false);
            _btnInsertRegexReplace = MakeBtn("插入到替换框", "default", 31);
            CompactCaption(_btnInsertRegexQuery, "插入查找", "To Query");
            CompactCaption(_btnInsertRegexReplace, "插入替换", "To Replace");
            _btnInsertRegexReplace.Click += (s, e) => InsertSelectedRegexRef(true, true);
            botRow.Controls.Add(_btnInsertRegexQuery, 0, 0);
            botRow.Controls.Add(_btnInsertRegexReplace, 1, 0);

            layout.Controls.Add(lblTip, 0, 0);
            layout.Controls.Add(_txtRegexFilter, 0, 1);
            layout.Controls.Add(catWrap, 0, 2);
            layout.Controls.Add(_lvRegexRef, 0, 3);
            layout.Controls.Add(botRow, 0, 4);
            page.Controls.Add(layout);

            UpdateRegexCatStyles();
            PopulateRegexRefList();
            return page;
        }

        private void UpdateRegexCatStyles()
        {
            string[,] cats = {
                { "all",     "全部",     "All" },
                { "combo",   "复合实战", "Recipes" },
                { "chars",   "字符类",   "Chars" },
                { "quant",   "量词",     "Repeat" },
                { "anchor",  "边界",     "Anchors" },
                { "group",   "分组/前瞻", "Groups" },
                { "macro",   "内置宏",   "Macros" },
                { "replace", "替换指令", "Replace" }
            };
            for (int i = 0; i < _regexCatBtns.Count && i < cats.GetLength(0); i++)
            {
                var b = _regexCatBtns[i];
                string ck = cats[i, 0];
                b.Text = _isZh ? cats[i, 1] : cats[i, 2];
                bool active = _activeRegexCat == ck;
                b.BackColor = active ? ColAccent : ColCard;
                b.ForeColor = active ? ColOnPrimary : ColText;
                b.FlatAppearance.BorderColor = active ? ColAccent : ColBorder;
            }
        }

        private void PopulateRegexRefList()
        {
            if (_lvRegexRef == null || _lvRegexRef.IsDisposed) return;
            string kw = (_txtRegexFilter != null ? _txtRegexFilter.Text : "").Trim().ToLowerInvariant();
            _lvRegexRef.BeginUpdate();
            _lvRegexRef.Items.Clear();
            int rowIdx = 0;
            Action<string, string, string, string> addRow = (cat, tok, desc, ex) =>
            {
                if (_activeRegexCat != "all" && cat != _activeRegexCat) return;
                if (!string.IsNullOrEmpty(kw))
                {
                    if (tok.ToLowerInvariant().IndexOf(kw) < 0
                        && desc.ToLowerInvariant().IndexOf(kw) < 0
                        && ex.ToLowerInvariant().IndexOf(kw) < 0)
                        return;
                }
                Color rowBg = (rowIdx++ % 2 == 1) ? ColAlt : ColCard;
                var lvi = new ListViewItem(tok)
                {
                    Tag = cat + "|" + tok,
                    Font = _fontMonoSmall,
                    ForeColor = cat == "combo" ? (Dark ? Color.FromArgb(223, 199, 255) : Color.FromArgb(109, 40, 217)) : ColAccent,
                    BackColor = rowBg,
                    UseItemStyleForSubItems = false,
                    ToolTipText = tok + "  —  " + desc + "\r\n" + ex
                };
                lvi.SubItems.Add(desc, ColText, rowBg, _fontSmall);
                lvi.SubItems.Add(ex, ColMuted, rowBg, _fontMonoSmall);
                _lvRegexRef.Items.Add(lvi);
            };

            if (_activeRegexCat == "combo")
            {
                for (int i = 0; i < RegexComboItems.GetLength(0); i++)
                    addRow("combo", _isZh ? RegexComboItems[i, 0] : RegexComboItems[i, 1], _isZh ? RegexComboItems[i, 2] : RegexComboItems[i, 3], _isZh ? RegexComboItems[i, 4] : RegexComboItems[i, 5]);
            }
            else
            {
                for (int i = 0; i < RegexRefItems.GetLength(0); i++)
                    addRow(RegexRefItems[i, 0], RegexRefItems[i, 1], _isZh ? RegexRefItems[i, 2] : RegexRefItems[i, 3], _isZh ? RegexRefItems[i, 4] : RegexRefItems[i, 5]);
                if (_activeRegexCat == "all")
                {
                    for (int i = 0; i < RegexComboItems.GetLength(0); i++)
                        addRow("combo", _isZh ? RegexComboItems[i, 0] : RegexComboItems[i, 1], _isZh ? RegexComboItems[i, 2] : RegexComboItems[i, 3], _isZh ? RegexComboItems[i, 4] : RegexComboItems[i, 5]);
                }
            }
            _lvRegexRef.EndUpdate();
        }

        private void InsertSelectedRegexRef(bool explicitTarget, bool toReplace = false)
        {
            if (_lvRegexRef == null || _lvRegexRef.SelectedIndices.Count == 0)
            {
                SetStatus(_isZh ? "请先在表格中选中一条语法" : "Select a regex row first", true);
                return;
            }
            string tag = Convert.ToString(_lvRegexRef.SelectedItems[0].Tag) ?? "";
            int sep = tag.IndexOf('|');
            string cat = sep > 0 ? tag.Substring(0, sep) : "";
            string tok = sep >= 0 ? tag.Substring(sep + 1) : tag;
            bool goReplace = explicitTarget ? toReplace : (cat == "replace");

            SelectPage(0);
            if (goReplace)
            {
                int pos = _txtReplace.SelectionStart;
                int len = _txtReplace.SelectionLength;
                string cur = _txtReplace.Text;
                _txtReplace.Text = cur.Substring(0, pos) + tok + cur.Substring(pos + len);
                _txtReplace.SelectionStart = pos + tok.Length;
                _txtReplace.Focus();
                SetStatus((_isZh ? "已插入替换框: " : "Inserted to Replace: ") + tok);
            }
            else
            {
                if (_cboMode.SelectedIndex != 0) _cboMode.SelectedIndex = 0;
                InsertQueryToken(tok);
                SetStatus((_isZh ? "已插入查找框: " : "Inserted to Query: ") + tok);
            }
        }

        private void InitDefaults()
        {
            try
            {
                var macroInfo = RustCoreBridge.Invoke("get_macros", null) as Dictionary<string, object>;
                if (macroInfo != null && macroInfo.ContainsKey("templates"))
                {
                    var templates = macroInfo["templates"] as IEnumerable;
                    if (templates != null)
                    {
                        foreach (var obj in templates)
                        {
                            var d = obj as Dictionary<string, object>;
                            if (d != null) _templateDefs.Add(d);
                        }
                    }
                    PopulateTemplatesCombo();
                    _cboTemplates.SelectedIndexChanged += (s, e) =>
                    {
                        if (_bindingUi) return;
                        int i = _cboTemplates.SelectedIndex - 1;
                        if (i >= 0 && i < _templateDefs.Count)
                        {
                            _cboMode.SelectedIndex = 0;
                            _txtQuery.Text = Convert.ToString(_templateDefs[i]["query"]);
                            _txtQuery.Focus();
                        }
                    };
                }
            }
            catch { }

            _batchProfiles.Add(new Dictionary<string, object>
            {
                { "name", DefaultBatchNameZh },
                { "rulesText", DefaultBatchRulesZh }
            });
            RefreshBatchProfileCombo();
            RefreshSavedCombo();
            RefreshExtractPreview();
            ApplyCueBanners();
        }

        private void ApplyCueBanners()
        {
            UiDpi.SetCueBanner(_txtReplace, _isZh ? "留空表示删除命中文本..." : "Leave empty to delete match...");
            UiDpi.SetCueBanner(_txtFmtColor, _isZh ? "#DC2626 或 COLORED" : "#DC2626 or COLORED");
            UiDpi.SetCueBanner(_txtFmtStyle, _isZh ? "如 标题 1" : "e.g. Heading 1");
            UiDpi.SetCueBanner(_txtFmtFont, _isZh ? "如 微软雅黑" : "e.g. Calibri");
            UiDpi.SetCueBanner(_txtFmtMinSz, _isZh ? "如 12" : "e.g. 12");
            UiDpi.SetCueBanner(_txtFmtMaxSz, _isZh ? "如 24" : "e.g. 24");
            UiDpi.SetCueBanner(_txtProfileName, _isZh ? "输入方案名称..." : "Profile name...");
            UiDpi.SetCueBanner(_txtComment, _isZh ? "输入批注内容..." : "Comment text...");
            UiDpi.SetCueBanner(_txtRegexFilter, _isZh ? "筛选语法或用途（如：数字 / 边界 / 分组 / 金额 / 替换）..." : "Filter syntax or meaning (e.g. digit / boundary / group / money)...");
        }

        private void UpdateToolTips()
        {
            _toolTip.SetToolTip(_btnLang, _isZh ? "切换中文 / English 界面" : "Switch Chinese / English UI");
            _toolTip.SetToolTip(_btnOpenLog, _isZh ? "打开插件诊断日志目录" : "Open diagnostic logs folder");
            _toolTip.SetToolTip(_btnToggleMacros, _isZh ? "展开或收起常用正则表达式快捷宏" : "Toggle regex macro chips");
            if (_btnOpenRegexRef != null) _toolTip.SetToolTip(_btnOpenRegexRef, _isZh ? "打开完整正则语法速查表（支持搜索与一键插入）" : "Open full Regex syntax reference table");
            foreach (var kv in _ctxHelpBtns)
                _toolTip.SetToolTip(kv.Value, GetFeatureHelpTooltip(kv.Key));
            _toolTip.SetToolTip(_txtReplace, _isZh ? "支持 $1..$99、$U1 大写、$L1 小写、$i 序号、$h 半角、$f 全角、$y2z 标点、$c2n 中文数字" : "Supports $1..$99, $U1/$L1 case, $i index, $h/$f width, $y2z punc, $c2n numerals");
            _toolTip.SetToolTip(_btnSaveFav, _isZh ? "收藏当前模式、查找式与替换式" : "Save current pattern to favorites");
            _toolTip.SetToolTip(_btnDelSaved, _isZh ? "删除当前选中的收藏表达式" : "Remove selected saved pattern");
            _toolTip.SetToolTip(_btnSearch, _isZh ? "执行搜索 (Enter)" : "Search document (Enter)");
            _toolTip.SetToolTip(_btnHl, _isZh ? "临时高亮命中项，按 Esc 恢复原色" : "Highlight matches temporarily. Press Esc to restore colors.");
            _toolTip.SetToolTip(_btnClrHl, _isZh ? "恢复所有临时高亮至原始高亮颜色 (Esc)" : "Restore original highlight colors (Esc)");
            _toolTip.SetToolTip(_btnRepOne, _isZh ? "原地替换当前命中并自动跳到下一处，不重扫全文" : "Replace selected match in-place & jump to next");
            _toolTip.SetToolTip(_btnRepAll, _isZh ? "倒序保格式替换全部命中，支持单步 Ctrl+Z 撤销" : "Replace all matches preserving formatting (single Ctrl+Z)");
            _toolTip.SetToolTip(_btnPrev, _isZh ? "上一处命中 (Shift+F3)" : "Previous match (Shift+F3)");
            _toolTip.SetToolTip(_btnNext, _isZh ? "下一处命中 (F3)" : "Next match (F3)");
            _toolTip.SetToolTip(_btnRunBatch, _isZh ? "所有规则合并为单步撤销组，Ctrl+Z 一次全部撤回" : "All rules grouped into a single Ctrl+Z undo step");
            _toolTip.SetToolTip(_btnAnnoComment, _isZh ? "为正文中的命中项批量插入 Word/WPS 批注" : "Add comments to all body matches");
            for (int i = 0; i < _macroButtons.Count && i < MacroItems.GetLength(0); i++)
            {
                _toolTip.SetToolTip(_macroButtons[i], MacroItems[i, 0] + " : " + (_isZh ? MacroItems[i, 1] : MacroItems[i, 2]));
            }
        }

        private void PopulateTemplatesCombo()
        {
            _bindingUi = true;
            try
            {
                int prev = _cboTemplates.SelectedIndex;
                _cboTemplates.Items.Clear();
                _cboTemplates.Items.Add(_isZh ? "-- 选择内置正则模板 --" : "-- Select Built-in Template --");
                foreach (var d in _templateDefs)
                {
                    string lbl = _isZh
                        ? (d.ContainsKey("labelZh") ? Convert.ToString(d["labelZh"]) : Convert.ToString(d["query"]))
                        : (d.ContainsKey("labelEn") ? Convert.ToString(d["labelEn"]) : Convert.ToString(d["labelZh"]));
                    _cboTemplates.Items.Add(lbl + "  (" + Convert.ToString(d["query"]) + ")");
                }
                _cboTemplates.SelectedIndex = (prev >= 0 && prev < _cboTemplates.Items.Count) ? prev : 0;
            }
            finally { _bindingUi = false; }
        }

        private bool IsAnyComboDroppedDown(Control root)
        {
            foreach (Control c in root.Controls)
            {
                var cb = c as ComboBox;
                if (cb != null && cb.DroppedDown) return true;
                if (c.HasChildren && IsAnyComboDroppedDown(c)) return true;
            }
            return false;
        }

        private void SearchEditorKeyDown(object sender, KeyEventArgs e)
        {
            var editor = (SearchEditor)sender;
            // Do not suppress IME input. The committed characters can still be in the queue.
            if (editor.IsComposing) return;
            if (e.KeyCode == Keys.Enter)
            {
                e.Handled = true;
                if (editor.IsLineBreak)
                {
                    // Paste(string) uses the edit control's undo history without touching the clipboard.
                    if (!editor.ReadOnly) editor.Paste(Environment.NewLine);
                }
                else if (editor == _txtQuery) RunSearch();
                else ReplaceMatches(true);
            }
            else if (editor == _txtQuery && e.Alt && (e.KeyCode == Keys.Up || e.KeyCode == Keys.Down))
            {
                e.SuppressKeyPress = true;
                CycleSearchHistory(e.KeyCode == Keys.Up ? 1 : -1);
            }
            else if (e.KeyData == Keys.Escape && ClearHighlightsOnEscape())
                e.SuppressKeyPress = true;
        }

        private bool ClearHighlightsOnEscape()
        {
            return _currentPage == 0 && !IsAnyComboDroppedDown(this) && TryClearHighlights(true);
        }

        private bool IsRepeatedSearchKey(Message msg)
        {
            const int WM_KEYDOWN = 0x100, WM_SYSKEYDOWN = 0x104;
            // Repeats can reach a different control after the IME consumed the initial key.
            if (_currentPage != 0 || (msg.Msg != WM_KEYDOWN && msg.Msg != WM_SYSKEYDOWN) ||
                (msg.LParam.ToInt64() & (1L << 30)) == 0)
                return false;
            var key = (Keys)msg.WParam.ToInt32();
            if (key == Keys.Escape) return ModifierKeys == Keys.None && !IsAnyComboDroppedDown(this);
            if (key != Keys.Enter) return false;
            Control target = Control.FromHandle(msg.HWnd);
            if (target == null) return false;
            if (target == _txtQuery) return !_txtQuery.IsLineBreak;
            return target == _txtReplace || target == _lvResults || target is Button;
        }

        // An embedded control may receive the key directly, without command preprocessing.
        protected override bool ProcessKeyPreview(ref Message msg)
        {
            return IsRepeatedSearchKey(msg) || base.ProcessKeyPreview(ref msg);
        }

        protected override bool ProcessCmdKey(ref Message msg, Keys keyData)
        {
            var editor = Control.FromHandle(msg.HWnd) as SearchEditor;
            if (editor != null && editor.IsComposing) return false;
            if (IsRepeatedSearchKey(msg)) return true;
            if ((keyData == Keys.Left || keyData == Keys.Right || keyData == Keys.Home || keyData == Keys.End)
                && _navBtns != null && _navBtns[_currentPage].Focused)
            {
                int count = _navBtns.Length;
                int next = keyData == Keys.Home ? 0 : keyData == Keys.End ? count - 1
                    : (_currentPage + count + (keyData == Keys.Left ? -1 : 1)) % count;
                SelectPage(next);
                _navBtns[next].Focus();
                return true;
            }
            if (keyData == (Keys.Control | Keys.F))
            {
                SelectPage(0);
                if (_txtQuery.Enabled) SelectSearchText(_txtQuery);
                return true;
            }
            if (keyData == (Keys.Control | Keys.H))
            {
                SelectPage(0);
                SelectSearchText(_txtReplace);
                return true;
            }
            if (keyData == (Keys.Alt | Keys.C))
            {
                if (_chkIgnoreCase.Enabled)
                {
                    _chkIgnoreCase.Checked = !_chkIgnoreCase.Checked;
                    SetStatus(_isZh
                        ? ("忽略大小写：" + (_chkIgnoreCase.Checked ? "开启" : "关闭"))
                        : ("Ignore Case: " + (_chkIgnoreCase.Checked ? "ON" : "OFF")));
                }
                return true;
            }
            if (keyData == Keys.F3) { StepMatch(1); return true; }
            if (keyData == (Keys.Shift | Keys.F3)) { StepMatch(-1); return true; }
            if (keyData == Keys.Escape && ClearHighlightsOnEscape()) return true;
            return base.ProcessCmdKey(ref msg, keyData);
        }

        private void CycleSearchHistory(int dir)
        {
            if (_searchHistory.Count == 0) return;
            _historyCursor += dir;
            if (_historyCursor < 0) _historyCursor = 0;
            if (_historyCursor >= _searchHistory.Count) _historyCursor = _searchHistory.Count - 1;
            _txtQuery.Text = _searchHistory[_historyCursor];
            _txtQuery.SelectionStart = _txtQuery.Text.Length;
        }

        private void RecordSearchHistory(string query)
        {
            if (string.IsNullOrWhiteSpace(query)) return;
            _searchHistory.Remove(query);
            _searchHistory.Insert(0, query);
            if (_searchHistory.Count > 20) _searchHistory.RemoveRange(20, _searchHistory.Count - 20);
            _historyCursor = -1;
        }

        private void InsertQueryToken(string token)
        {
            if (!_txtQuery.Enabled) return;
            int pos = _txtQuery.SelectionStart;
            int len = _txtQuery.SelectionLength;
            string cur = _txtQuery.Text;
            _txtQuery.Text = cur.Substring(0, pos) + token + cur.Substring(pos + len);
            _txtQuery.SelectionStart = pos + token.Length;
            _txtQuery.Focus();
        }

        private Dictionary<string, object> BuildScopeParams(bool forceNoRuns = false)
        {
            bool incRuns = !forceNoRuns && _chkEnableFormat.Checked;
            return new Dictionary<string, object>
            {
                { "selectionOnly", _chkSelectionOnly.Checked },
                { "body", _chkScopeBody.Checked },
                { "tables", _chkScopeTables.Checked },
                { "headersFooters", _chkScopeHeaders.Checked },
                { "textBoxes", _chkScopeTextBoxes.Checked },
                { "footnotes", _chkScopeFootnotes.Checked },
                { "includeRuns", incRuns },
                { "checkFontName", incRuns && !string.IsNullOrWhiteSpace(_txtFmtFont.Text) },
                { "includeStyleName", incRuns && !string.IsNullOrWhiteSpace(_txtFmtStyle.Text) },
                { "deferPages", true }
            };
        }

        private Dictionary<string, object> BuildFormatFilter()
        {
            if (!_chkEnableFormat.Checked) return null;
            var f = new Dictionary<string, object>();
            if (_cboFmtBold.SelectedIndex == 1) f["bold"] = true; else if (_cboFmtBold.SelectedIndex == 2) f["bold"] = false;
            if (_cboFmtItalic.SelectedIndex == 1) f["italic"] = true; else if (_cboFmtItalic.SelectedIndex == 2) f["italic"] = false;
            if (_cboFmtUnderline.SelectedIndex == 1) f["underline"] = true; else if (_cboFmtUnderline.SelectedIndex == 2) f["underline"] = false;
            if (_cboFmtHl.SelectedIndex == 1) f["highlight"] = "highlighted";
            else if (_cboFmtHl.SelectedIndex == 2) f["highlight"] = "none";
            else if (_cboFmtHl.SelectedIndex == 3) f["highlight"] = "yellow";
            if (!string.IsNullOrWhiteSpace(_txtFmtColor.Text)) f["color"] = _txtFmtColor.Text.Trim();
            if (!string.IsNullOrWhiteSpace(_txtFmtStyle.Text)) f["styleName"] = _txtFmtStyle.Text.Trim();
            if (!string.IsNullOrWhiteSpace(_txtFmtFont.Text)) f["fontName"] = _txtFmtFont.Text.Trim();
            double dMin, dMax;
            if (double.TryParse(_txtFmtMinSz.Text, out dMin)) f["fontSizeMin"] = dMin;
            if (double.TryParse(_txtFmtMaxSz.Text, out dMax)) f["fontSizeMax"] = dMax;
            return f.Count > 0 ? f : null;
        }

        private string CurrentModeKey()
        {
            switch (_cboMode.SelectedIndex)
            {
                case 1: return "boolean";
                case 2: return "fuzzy";
                case 3: return "formatOnly";
                default: return "regex";
            }
        }

        private Dictionary<string, object> BuildSearchOptions()
        {
            var opts = new Dictionary<string, object>
            {
                { "mode", CurrentModeKey() },
                { "query", _txtQuery.Text },
                { "ignoreCase", _chkIgnoreCase.Checked },
                { "multiline", _chkMultiline.Checked },
                { "ignoreFullHalf", _chkFullHalf.Checked },
                { "ignorePuncSpace", _chkPuncSpace.Checked },
                { "scTcEquiv", _chkScTc.Checked },
                { "fuzzyDistance", _cboFuzzyDist.SelectedIndex }
            };
            var filter = BuildFormatFilter();
            if (filter != null) opts["formatFilter"] = filter;
            return opts;
        }

        private bool ResultsCurrent()
        {
            if (_resultOptions == _json.Serialize(new[] { BuildScopeParams(), BuildSearchOptions() })) return true;
            SetStatus(_isZh ? "搜索条件或扫描结果已改变，请重新搜索" : "Results are out of date. Search again.", true);
            return false;
        }

        private void SelectRange(Dictionary<string, object> request)
        {
            var result = _adapter.HandleRpc("doc.selectMatch", request) as Dictionary<string, object>;
            if (result == null || !Convert.ToBoolean(result["ok"]))
                SetStatus(_isZh ? "无法定位此结果，请重新搜索或预演" : "Cannot locate this result. Search or preview again.", true);
        }

        public void RunSearch()
        {
            if (_adapter == null) { SetStatus(_isZh ? "未连接到文档宿主" : "Host not connected", true); return; }
            _resultOptions = null;
            try
            {
                string modeKey = CurrentModeKey();
                if (modeKey != "formatOnly" && string.IsNullOrEmpty(_txtQuery.Text))
                {
                    SetStatus(_isZh ? "请输入查找表达式" : "Please enter a search query", true);
                    _txtQuery.Focus();
                    return;
                }
                if (modeKey == "formatOnly" && BuildFormatFilter() == null)
                {
                    SetStatus(_isZh ? "请在「格式条件过滤」中至少指定一项格式条件" : "Specify at least one format filter condition", true);
                    return;
                }

                RecordSearchHistory(_txtQuery.Text);
                var scope = BuildScopeParams();
                var opts = BuildSearchOptions();
                var ext = _adapter.HandleRpc("doc.extractSegments", scope) as Dictionary<string, object>;
                var segs = ext["segments"];

                var rustSw = Stopwatch.StartNew();
                var res = RustCoreBridge.Invoke("search", new Dictionary<string, object> { { "segments", segs }, { "options", opts } }) as Dictionary<string, object>;
                rustSw.Stop();

                _matches.Clear();
                var rawMatches = res["matches"] as IEnumerable;
                int totalSegs = Convert.ToInt32(res["totalSegments"]);
                var topSegIds = new List<string>();
                if (rawMatches != null)
                {
                    foreach (var obj in rawMatches)
                    {
                        var m = obj as Dictionary<string, object>;
                        if (m == null) continue;
                        _matches.Add(m);
                        if (_matches.Count <= 500)
                        {
                            string sid = Convert.ToString(m["segmentId"]);
                            if (!string.IsNullOrEmpty(sid)) topSegIds.Add(sid);
                        }
                    }
                }

                Dictionary<string, object> pageMap = null;
                if (topSegIds.Count > 0)
                {
                    try
                    {
                        var pr = _adapter.HandleRpc("doc.resolveMatchPages", new Dictionary<string, object> { { "segmentIds", topSegIds } }) as Dictionary<string, object>;
                        if (pr != null && pr.ContainsKey("pages")) pageMap = pr["pages"] as Dictionary<string, object>;
                    }
                    catch { }
                }

                _resultOptions = _json.Serialize(new[] { scope, opts });
                RebuildResultsList(pageMap);
                if (_lvResults.Items.Count == 0) UpdateSearchHint();

                UpdateMatchCountLabel(totalSegs, rustSw.ElapsedMilliseconds);
                SetStatus(_lblCount.Text);
                if (_lvResults.Items.Count > 0) SelectMatchRow(0);
                PersistData("searchHistory");
            }
            catch (Exception ex)
            {
                DiagLog.Error("SearchPane", "RunSearch failed", ex);
                SetStatus((_isZh ? "错误: " : "Error: ") + ex.Message, true);
            }
        }

        private void RebuildResultsList(Dictionary<string, object> pageMap)
        {
            _lvResults.BeginUpdate();
            _lvResults.Items.Clear();
            int shown = Math.Min(_matches.Count, 500);
            for (int i = 0; i < shown; i++)
            {
                var m = _matches[i];
                string sid = Convert.ToString(m["segmentId"]);
                if (pageMap != null && pageMap.ContainsKey(sid)) m["page"] = pageMap[sid];
                _lvResults.Items.Add(CreateResultListItem(m));
            }
            _lvResults.EndUpdate();
            _lblEmptyResults.Visible = _lvResults.Items.Count == 0;
        }

        private ListViewItem CreateResultListItem(Dictionary<string, object> m)
        {
            string loc = FormatLocationForUi(Convert.ToString(m["locationLabel"]));
            int pg = m.ContainsKey("page") && m["page"] != null ? Convert.ToInt32(m["page"]) : 0;
            string pgText = pg > 0 ? ("P" + pg) : "—";
            string ctxText = CleanSnippet(Convert.ToString(m["before"])) + " [" + CleanSnippet(Convert.ToString(m["matchText"])) + "] " + CleanSnippet(Convert.ToString(m["after"]));
            var lvi = new ListViewItem(loc) { Tag = m, ToolTipText = loc + " (" + pgText + ")\r\n" + ctxText };
            lvi.SubItems.Add(pgText);
            lvi.SubItems.Add(ctxText);
            return lvi;
        }

        private void UpdateMatchCountLabel(int totalSegs = -1, long rustMs = -1)
        {
            if (_matches.Count == 0)
            {
                _lblCount.Text = _isZh ? "暂无匹配结果" : "No matches yet";
                return;
            }
            string truncNote = _matches.Count > 500
                ? (_isZh ? "（前 500 条）" : " (first 500)")
                : "";
            if (totalSegs >= 0 && rustMs >= 0)
            {
                _lblCount.Text = _isZh
                    ? string.Format("命中 {0} 处（{1} 段 · {2}ms）{3}", _matches.Count, totalSegs, rustMs, truncNote)
                    : string.Format("{0} hit(s) ({1} segs · {2}ms){3}", _matches.Count, totalSegs, rustMs, truncNote);
            }
            else
            {
                _lblCount.Text = _isZh
                    ? string.Format("剩余命中 {0} 处{1}", _matches.Count, truncNote)
                    : string.Format("{0} match(es) left{1}", _matches.Count, truncNote);
            }
        }

        private void JumpToMatch(int idx)
        {
            if (_adapter == null || idx < 0 || idx >= _matches.Count || !ResultsCurrent()) return;
            try
            {
                var m = _matches[idx];
                var req = new Dictionary<string, object>(m);
                if (m.ContainsKey("matchText")) req["expectedText"] = m["matchText"];
                SelectRange(req);
            }
            catch (Exception ex) { SetStatus(ex.Message, true); }
        }

        private void HighlightAllMatches()
        {
            if (_adapter == null || _matches.Count == 0 || !ResultsCurrent()) return;
            try
            {
                string colKey = SelectedHlColorKey(_cboHlColor);
                var r = _adapter.HandleRpc("doc.highlightMatches", new Dictionary<string, object> { { "matches", _matches }, { "color", colKey } }) as Dictionary<string, object>;
                int c = r != null && r.ContainsKey("count") ? Convert.ToInt32(r["count"]) : 0;
                string colName = (_cboHlColor != null && _cboHlColor.SelectedItem != null) ? _cboHlColor.SelectedItem.ToString() : colKey;
                if (c != _matches.Count)
                    SetStatus(string.Format(_isZh ? "已临时高亮 {0} 处，共 {1} 处匹配" :
                        "Highlighted {0} of {1} matches", c, _matches.Count), true);
                else SetStatus(_isZh
                    ? string.Format("已用「{0}」临时高亮 {1} 处（按 Esc 清除）", colName, c)
                    : string.Format("Highlighted {1} match(es) in {0} (Esc to clear)", colName, c));
            }
            catch (Exception ex) { SetStatus(ex.Message, true); }
        }

        public void ClearHighlights()
        {
            TryClearHighlights(false);
        }

        private bool TryClearHighlights(bool fromShortcut)
        {
            if (_adapter == null || (fromShortcut && !_adapter.HasTempHighlights)) return false;
            try
            {
                // The shared adapter can still have snapshots in a different document.
                var result = (Dictionary<string, object>)_adapter.HandleRpc("doc.clearTempHighlights", null);
                if (Convert.ToInt32(result["count"]) == 0)
                {
                    if (!fromShortcut) SetStatus(_isZh ? "当前文档没有临时高亮" : "No temporary highlights in this document");
                    return false;
                }
                SetStatus(_isZh ? "已恢复原始高亮" : "Restored original highlights");
            }
            catch (Exception ex) { SetStatus(ex.Message, true); }
            return true;
        }

        private void ReplaceMatches(bool onlySelected)
        {
            if (_adapter == null || _matches.Count == 0 || !ResultsCurrent()) return;
            try
            {
                if (onlySelected)
                {
                    if (_lvResults.SelectedIndices.Count == 0)
                    {
                        SetStatus(_isZh ? "请先在结果列表选中一条命中项" : "Select a match first", true);
                        return;
                    }
                    int selIdx = _lvResults.SelectedIndices[0];
                    if (selIdx < 0 || selIdx >= _matches.Count) return;
                    var target = _matches[selIdx];

                    var planObj = RustCoreBridge.Invoke("build_replace_plan", new Dictionary<string, object>
                    {
                        { "matches", new List<Dictionary<string, object>> { target } },
                        { "template", _txtReplace.Text }
                    }) as IList;
                    if (planObj == null || planObj.Count == 0) return;

                    var repItem = planObj[0] as Dictionary<string, object>;
                    string oldText = target.ContainsKey("matchText") ? Convert.ToString(target["matchText"]) : "";
                    if (repItem != null && !repItem.ContainsKey("oldText")) repItem["oldText"] = oldText;

                    var r = _adapter.HandleRpc("doc.replaceMatches", new Dictionary<string, object>
                    {
                        { "replacements", planObj },
                        { "undoLabel", _isZh ? "增强搜索单处替换" : "Enhanced Search Replace" }
                    }) as Dictionary<string, object>;

                    int replaced = r != null && r.ContainsKey("count") ? Convert.ToInt32(r["count"]) : 0;
                    int skipped = r != null && r.ContainsKey("skipped") ? Convert.ToInt32(r["skipped"]) : 0;
                    if (replaced == 0)
                    {
                        SetEditStatus(0, skipped, false);
                        return;
                    }

                    string segId = Convert.ToString(target["segmentId"]);
                    int oldEnd = Convert.ToInt32(target["end"]);
                    string newText = repItem != null && repItem.ContainsKey("newText") ? Convert.ToString(repItem["newText"]) : "";
                    int delta = newText.Length - oldText.Length;

                    _matches.RemoveAt(selIdx);
                    for (int k = 0; k < _matches.Count; k++)
                    {
                        var other = _matches[k];
                        if (Convert.ToString(other["segmentId"]) == segId && Convert.ToInt32(other["start"]) >= oldEnd)
                        {
                            other["start"] = Convert.ToInt32(other["start"]) + delta;
                            other["end"] = Convert.ToInt32(other["end"]) + delta;
                        }
                    }

                    _lvResults.BeginUpdate();
                    _lvResults.Items.RemoveAt(selIdx);
                    if (_matches.Count >= 500 && _lvResults.Items.Count < 500)
                        _lvResults.Items.Add(CreateResultListItem(_matches[_lvResults.Items.Count]));
                    _lvResults.EndUpdate();

                    _lblEmptyResults.Visible = _lvResults.Items.Count == 0;
                    if (_lvResults.Items.Count == 0) UpdateSearchHint();
                    UpdateMatchCountLabel();
                    SetStatus(_isZh
                        ? string.Format("已替换当前项，剩余 {0} 处", _matches.Count)
                        : string.Format("Replaced 1 item; {0} remaining", _matches.Count));

                    if (_lvResults.Items.Count > 0)
                    {
                        int nextIdx = Math.Min(selIdx, _lvResults.Items.Count - 1);
                        SelectMatchRow(nextIdx);
                    }
                    return;
                }

                string prompt = _isZh
                    ? string.Format("确认将文档中全部 {0} 处命中项替换为「{1}」？\r\n（单步 Ctrl+Z 可完整撤销）", _matches.Count, string.IsNullOrEmpty(_txtReplace.Text) ? "(空文本/删除)" : _txtReplace.Text)
                    : string.Format("Replace all {0} match(es) with \"{1}\"?\r\n(Supports single-step Ctrl+Z undo)", _matches.Count, _txtReplace.Text);
                if (MessageBox.Show(prompt, _isZh ? "确认全部替换" : "Confirm Replace All", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                    return;

                var plan = RustCoreBridge.Invoke("build_replace_plan", new Dictionary<string, object>
                {
                    { "matches", _matches },
                    { "template", _txtReplace.Text }
                });
                var resAll = _adapter.HandleRpc("doc.replaceMatches", new Dictionary<string, object>
                {
                    { "replacements", plan },
                    { "undoLabel", _isZh ? "增强搜索全部替换" : "Enhanced Search Replace All" }
                }) as Dictionary<string, object>;
                int cAll = resAll != null && resAll.ContainsKey("count") ? Convert.ToInt32(resAll["count"]) : 0;
                int sAll = resAll != null && resAll.ContainsKey("skipped") ? Convert.ToInt32(resAll["skipped"]) : 0;
                RunSearch();
                SetEditStatus(cAll, sAll, false);
            }
            catch (Exception ex) { SetStatus(ex.Message, true); }
        }

        private void PreviewBatchRules()
        {
            if (_adapter == null) return;
            try
            {
                var rules = RustCoreBridge.Invoke("parse_batch_rules", new Dictionary<string, object> { { "text", _txtBatchRules.Text } });
                _resultOptions = null;
                var segs = (_adapter.HandleRpc("doc.extractSegments", BuildScopeParams(true)) as Dictionary<string, object>)["segments"];
                var rows = RustCoreBridge.Invoke("preview_batch_rules", new Dictionary<string, object> { { "segments", segs }, { "rules", rules } }) as IEnumerable;
                var sumParts = new List<string>();
                int total = 0;

                _batchPreviewItems.Clear();
                _lvBatchPreview.BeginUpdate();
                _lvBatchPreview.Items.Clear();

                if (rows != null)
                {
                    foreach (var obj in rows)
                    {
                        var d = obj as Dictionary<string, object>;
                        if (d == null) continue;
                        int rIdx = Convert.ToInt32(d["index"]) + 1;
                        int cnt = Convert.ToInt32(d["count"]);
                        total += cnt;
                        sumParts.Add(_isZh ? string.Format("#{0}: {1}处", rIdx, cnt) : string.Format("#{0}: {1}", rIdx, cnt));

                        var samples = d.ContainsKey("samples") ? d["samples"] as IEnumerable : null;
                        if (samples != null)
                        {
                            int shownForRule = 0;
                            foreach (var sObj in samples)
                            {
                                var sm = sObj as Dictionary<string, object>;
                                if (sm == null) continue;
                                shownForRule++;
                                _batchPreviewItems.Add(sm);
                                string loc = FormatLocationForUi(sm.ContainsKey("locationLabel") ? Convert.ToString(sm["locationLabel"]) : "");
                                string mTxt = CleanSnippet(sm.ContainsKey("matchText") ? Convert.ToString(sm["matchText"]) : "");
                                string nTxt = CleanSnippet(sm.ContainsKey("newText") ? Convert.ToString(sm["newText"]) : "");
                                string bf = CleanSnippet(sm.ContainsKey("before") ? Convert.ToString(sm["before"]) : "");
                                string af = CleanSnippet(sm.ContainsKey("after") ? Convert.ToString(sm["after"]) : "");
                                string dispNew = string.IsNullOrEmpty(nTxt) ? (_isZh ? "(删除)" : "(delete)") : nTxt;
                                var lvi = new ListViewItem("#" + rIdx)
                                {
                                    Tag = sm,
                                    ToolTipText = string.Format("#{0} [{1}]\r\n{2} [{3}] {4}\r\n→ {5}", rIdx, loc, bf, mTxt, af, dispNew)
                                };
                                lvi.SubItems.Add(loc);
                                lvi.SubItems.Add(mTxt + " → " + dispNew);
                                _lvBatchPreview.Items.Add(lvi);
                            }
                            if (cnt > shownForRule)
                            {
                                _batchPreviewItems.Add(new Dictionary<string, object>());
                                var more = new ListViewItem("#" + rIdx);
                                more.SubItems.Add("…");
                                more.SubItems.Add(_isZh
                                    ? string.Format("该规则其余 {0} 处命中已折叠", cnt - shownForRule)
                                    : string.Format("{0} more hit(s) collapsed for rule #{1}", cnt - shownForRule, rIdx));
                                _lvBatchPreview.Items.Add(more);
                            }
                        }
                    }
                }
                _lvBatchPreview.EndUpdate();

                _batchSummaryIsDefault = false;
                _lblBatchEmpty.Visible = _lvBatchPreview.Items.Count == 0;
                if (_lvBatchPreview.Items.Count == 0) UpdateBatchHint();
                _lblBatchSummaryLine.ForeColor = total > 0 ? ColAccent : ColMuted;
                _lblBatchSummaryLine.Text = sumParts.Count > 0
                    ? (_isZh
                        ? string.Format("预演共 {0} 处（{1}）", total, string.Join(" · ", sumParts.ToArray()))
                        : string.Format("Preview: {0} hit(s) ({1})", total, string.Join(" · ", sumParts.ToArray())))
                    : (_isZh ? "（无有效规则）" : "(No valid rules)");
                SetStatus(_isZh ? ("预演完成，共列出 " + total + " 处具体命中") : ("Preview ready: " + total + " concrete hit(s)"));
            }
            catch (Exception ex) { SetStatus(ex.Message, true); }
        }

        private void RunBatchRules()
        {
            if (_adapter == null) return;
            string confirm = _isZh ? "确认按当前多条规则对文档执行批量清洗？\r\n（全部规则将合并为单步 Ctrl+Z 撤销组）" : "Run all batch cleaning rules?\r\n(Combined into a single Ctrl+Z undo step)";
            if (MessageBox.Show(confirm, _isZh ? "确认批量清洗" : "Confirm Batch Clean", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                return;
            try
            {
                var rules = RustCoreBridge.Invoke("parse_batch_rules", new Dictionary<string, object> { { "text", _txtBatchRules.Text } }) as IEnumerable;
                int total = 0, totalSkipped = 0;
                var runParts = new List<string>();

                var scope = BuildScopeParams(true);
                _adapter.HandleRpc("doc.beginUndoGroup", new Dictionary<string, object> { { "label", _isZh ? "增强搜索批量清洗" : "Batch Clean" } });
                _batchPreviewItems.Clear();
                _lvBatchPreview.BeginUpdate();
                try
                {
                    _lvBatchPreview.Items.Clear();
                    if (rules != null)
                    {
                        int idx = 0;
                        foreach (var obj in rules)
                        {
                            idx++;
                            var rule = obj as Dictionary<string, object>;
                            if (rule == null) continue;
                            if (rule.ContainsKey("enabled") && !Convert.ToBoolean(rule["enabled"]))
                            {
                                runParts.Add("#" + idx + (_isZh ? ": 禁用" : ": off"));
                                continue;
                            }
                            string rMode = rule.ContainsKey("mode") && rule["mode"] != null ? Convert.ToString(rule["mode"]) : "regex";
                            bool rIgnore = rule.ContainsKey("ignoreCase") && Convert.ToBoolean(rule["ignoreCase"]);
                            _resultOptions = null;
                            var segs = (_adapter.HandleRpc("doc.extractSegments", scope) as Dictionary<string, object>)["segments"];
                            var res = RustCoreBridge.Invoke("search", new Dictionary<string, object>
                            {
                                { "segments", segs },
                                { "options", new Dictionary<string, object> { { "mode", rMode }, { "query", rule["query"] }, { "ignoreCase", rIgnore }, { "multiline", true } } }
                            }) as Dictionary<string, object>;
                            var mList = res["matches"] as IList;
                            if (mList == null || mList.Count == 0)
                            {
                                runParts.Add("#" + idx + ": 0");
                                _batchPreviewItems.Add(new Dictionary<string, object>());
                                var lvi0 = new ListViewItem("#" + idx);
                                lvi0.SubItems.Add("0");
                                lvi0.SubItems.Add(Convert.ToString(rule["query"]) + (_isZh ? " （未命中）" : " (0 hits)"));
                                _lvBatchPreview.Items.Add(lvi0);
                                continue;
                            }
                            var plan = RustCoreBridge.Invoke("build_replace_plan", new Dictionary<string, object> { { "matches", mList }, { "template", rule["replace"] } });
                            var r = _adapter.HandleRpc("doc.replaceMatches", new Dictionary<string, object> { { "replacements", plan }, { "undoLabel", "Batch #" + idx } }) as Dictionary<string, object>;
                            int c = Convert.ToInt32(r["count"]);
                            int skipped = Convert.ToInt32(r["skipped"]);
                            total += c;
                            totalSkipped += skipped;
                            string skipText = skipped == 0 ? "" : (_isZh ? "跳过 " : "Skipped ") + skipped;
                            runParts.Add("#" + idx + ": " + c + (skipped > 0 ? " " + skipText : ""));
                            _batchPreviewItems.Add(new Dictionary<string, object>());
                            var lvi = new ListViewItem("#" + idx);
                            lvi.SubItems.Add(_isZh ? (c + " 处") : (c + "x"));
                            lvi.SubItems.Add((skipped > 0 ? skipText + " · " : "") +
                                string.Format("{0}  →  {1}", rule["query"], string.IsNullOrEmpty(Convert.ToString(rule["replace"])) ? (_isZh ? "(删除)" : "(delete)") : rule["replace"]));
                            _lvBatchPreview.Items.Add(lvi);
                        }
                    }
                }
                finally
                {
                    try { _adapter.HandleRpc("doc.endUndoGroup", null); } catch { }
                    _lvBatchPreview.EndUpdate();
                }

                _batchSummaryIsDefault = false;
                _lblBatchEmpty.Visible = _lvBatchPreview.Items.Count == 0;
                if (_lvBatchPreview.Items.Count == 0) UpdateBatchHint();
                _lblBatchSummaryLine.ForeColor = totalSkipped > 0 ? ColDanger : ColNewPillText;
                string summary = _isZh ? "已替换 " + total + " 处" : "Replaced " + total;
                if (totalSkipped > 0) summary += _isZh ? "，跳过 " + totalSkipped + " 处" : ", skipped " + totalSkipped;
                if (total > 0) summary += _isZh ? " · Ctrl+Z 撤销" : " · Ctrl+Z to undo";
                _lblBatchSummaryLine.Text = summary + " (" + string.Join(" · ", runParts.ToArray()) + ")";
                SetEditStatus(total, totalSkipped, false);
            }
            catch (Exception ex) { SetStatus(ex.Message, true); }
        }

        private void RefreshExtractPreview()
        {
            if (_matches.Count == 0)
            {
                _lblExtractHdr.Text = _isZh ? "命中提取预览（0 条）" : "Extract Preview (0)";
                _txtExtractPreview.ForeColor = ColMuted;
                _txtExtractPreview.Text = _isZh
                    ? "当前暂无搜索命中结果。请先在「搜索替换」页执行搜索，此处会自动汇总并支持一键去重、导出 TXT/CSV 或批量标注。"
                    : "No search matches yet. Run a search on the Find & Replace tab first to extract, deduplicate, export, or tag results.";
                return;
            }
            try
            {
                var r = RustCoreBridge.Invoke("export_matches", new Dictionary<string, object>
                {
                    { "matches", _matches },
                    { "format", "txt" },
                    { "dedupe", _chkDedupe.Checked },
                    { "withLocation", _chkWithLoc.Checked }
                }) as Dictionary<string, object>;
                string txt = r != null ? Convert.ToString(r["text"]) : "";
                int lines = string.IsNullOrEmpty(txt) ? 0 : txt.Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries).Length;
                _lblExtractHdr.Text = _isZh
                    ? string.Format("命中提取预览（{0} 条）", lines)
                    : string.Format("Extract Preview ({0} items)", lines);
                _txtExtractPreview.ForeColor = ColText;
                _txtExtractPreview.Text = txt;
            }
            catch { }
        }

        private void ExportMatchesFile(string fmt)
        {
            if (_adapter == null) return;
            if (_matches.Count == 0) { SetStatus(_isZh ? "暂无命中结果可导出" : "No matches to export", true); return; }
            try
            {
                var r = RustCoreBridge.Invoke("export_matches", new Dictionary<string, object>
                {
                    { "matches", _matches },
                    { "format", fmt },
                    { "dedupe", _chkDedupe.Checked },
                    { "withLocation", _chkWithLoc.Checked }
                }) as Dictionary<string, object>;
                var saveRes = _adapter.HandleRpc("export.saveText", new Dictionary<string, object>
                {
                    { "defaultName", "search-matches." + fmt },
                    { "text", r["text"] }
                }) as Dictionary<string, object>;
                if (saveRes != null && saveRes.ContainsKey("ok") && Convert.ToBoolean(saveRes["ok"]))
                    SetStatus((_isZh ? "已导出: " : "Exported: ") + Convert.ToString(saveRes["path"]));
                else
                    SetStatus(_isZh ? "已取消导出" : "Export cancelled");
            }
            catch (Exception ex) { SetStatus(ex.Message, true); }
        }

        private void AnnotateAll(string type, string color, string comment)
        {
            if (_adapter == null || _matches.Count == 0)
            {
                SetStatus(_isZh ? "暂无命中结果可标注，请先搜索" : "Run a search first", true);
                return;
            }
            if (!ResultsCurrent()) return;
            string actNameZh = type == "bold" ? "批量加粗" : (type == "comment" ? "批量加批注" : (type == "highlight" ? "永久高亮" : "字体标色"));
            if (_matches.Count >= 5)
            {
                string prompt = _isZh
                    ? string.Format("确认为当前全部 {0} 处命中执行「{1}」？\r\n（支持单步 Ctrl+Z 撤销）", _matches.Count, actNameZh)
                    : string.Format("Apply \"{0}\" to all {1} match(es)?", type, _matches.Count);
                if (MessageBox.Show(prompt, _isZh ? "确认批量标注" : "Confirm Annotate", MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                    return;
            }
            try
            {
                var act = new Dictionary<string, object> { { "type", type } };
                if (color != null) act["color"] = color;
                if (comment != null) act["comment"] = comment;
                var r = _adapter.HandleRpc("doc.annotateMatches", new Dictionary<string, object> { { "matches", _matches }, { "action", act } }) as Dictionary<string, object>;
                int c = r != null && r.ContainsKey("count") ? Convert.ToInt32(r["count"]) : 0;
                int sk = r != null && r.ContainsKey("skipped") ? Convert.ToInt32(r["skipped"]) : 0;
                SetEditStatus(c, sk, true);
            }
            catch (Exception ex) { SetStatus(ex.Message, true); }
        }

        private void SaveCurrentPattern()
        {
            if (string.IsNullOrWhiteSpace(_txtQuery.Text)) return;
            var updated = new List<Dictionary<string, object>>(_savedPatterns);
            updated.Insert(0, new Dictionary<string, object>
            {
                { "mode", _cboMode.SelectedIndex },
                { "query", _txtQuery.Text },
                { "replace", _txtReplace.Text }
            });
            if (updated.Count > 30) updated.RemoveRange(30, updated.Count - 30);
            if (!PersistData("savedPatterns", updated)) return;
            RefreshSavedCombo();
            SetStatus(_isZh ? "已收藏当前表达式" : "Pattern saved");
        }

        private void DeleteSelectedSavedPattern()
        {
            int idx = _cboSaved.SelectedIndex - 1;
            if (idx < 0 || idx >= _savedPatterns.Count) return;
            var updated = new List<Dictionary<string, object>>(_savedPatterns);
            updated.RemoveAt(idx);
            if (!PersistData("savedPatterns", updated)) return;
            RefreshSavedCombo();
            SetStatus(_isZh ? "已删除该收藏表达式" : "Saved pattern removed");
        }

        private void RefreshSavedCombo()
        {
            _bindingUi = true;
            try
            {
                _cboSaved.Items.Clear();
                _cboSaved.Items.Add(_isZh
                    ? ("-- 已收藏表达式 (" + _savedPatterns.Count + ") --")
                    : ("-- Saved Patterns (" + _savedPatterns.Count + ") --"));
                foreach (var p in _savedPatterns)
                {
                    string q = Convert.ToString(p["query"]);
                    string rep = p.ContainsKey("replace") ? Convert.ToString(p["replace"]) : "";
                    _cboSaved.Items.Add(string.IsNullOrEmpty(rep) ? q : (q + "  =>  " + rep));
                }
                _cboSaved.SelectedIndex = 0;
                if (_btnDelSaved != null) _btnDelSaved.Enabled = false;
            }
            finally { _bindingUi = false; }
        }

        private string DisplayBatchProfileName(Dictionary<string, object> p)
        {
            string raw = Convert.ToString(p["name"]);
            if (!_isZh && raw == DefaultBatchNameZh) return DefaultBatchNameEn;
            if (_isZh && raw == DefaultBatchNameEn) return DefaultBatchNameZh;
            return raw;
        }

        private void RefreshBatchProfileCombo(bool preserveDraft = false)
        {
            int prev = _cboProfiles.SelectedIndex;
            _bindingUi = true;
            try
            {
                _cboProfiles.Items.Clear();
                foreach (var p in _batchProfiles) _cboProfiles.Items.Add(DisplayBatchProfileName(p));
                if (_batchProfiles.Count > 0)
                {
                    _cboProfiles.SelectedIndex = (prev >= 0 && prev < _batchProfiles.Count) ? prev : 0;
                }
            }
            finally { _bindingUi = false; }
            if (preserveDraft && prev >= 0 && prev == _cboProfiles.SelectedIndex)
            {
                // A language change must not reload the saved profile over the editor.
                if (_txtProfileName.Text == DefaultBatchNameZh || _txtProfileName.Text == DefaultBatchNameEn)
                    _txtProfileName.Text = _isZh ? DefaultBatchNameZh : DefaultBatchNameEn;
                if (_txtBatchRules.Text == DefaultBatchRulesZh || _txtBatchRules.Text == DefaultBatchRulesEn)
                    _txtBatchRules.Text = _isZh ? DefaultBatchRulesZh : DefaultBatchRulesEn;
            }
            else LoadSelectedBatchProfile();
        }

        private void LoadSelectedBatchProfile()
        {
            int i = _cboProfiles.SelectedIndex;
            if (i >= 0 && i < _batchProfiles.Count)
            {
                _txtProfileName.Text = DisplayBatchProfileName(_batchProfiles[i]);
                string rt = Convert.ToString(_batchProfiles[i]["rulesText"]);
                if (!_isZh && rt == DefaultBatchRulesZh) rt = DefaultBatchRulesEn;
                else if (_isZh && rt == DefaultBatchRulesEn) rt = DefaultBatchRulesZh;
                _txtBatchRules.Text = rt;
            }
        }

        private void SaveBatchProfile()
        {
            string name = string.IsNullOrWhiteSpace(_txtProfileName.Text)
                ? ((_isZh ? "方案 " : "Profile ") + (_batchProfiles.Count + 1))
                : _txtProfileName.Text.Trim();
            int idx = _batchProfiles.FindIndex(p => Convert.ToString(p["name"]) == name || DisplayBatchProfileName(p) == name);
            var updated = new List<Dictionary<string, object>>(_batchProfiles);
            if (idx >= 0)
            {
                updated[idx] = new Dictionary<string, object>(updated[idx]);
                updated[idx]["rulesText"] = _txtBatchRules.Text;
            }
            else updated.Add(new Dictionary<string, object> { { "name", name }, { "rulesText", _txtBatchRules.Text } });
            if (!PersistData("batchProfiles", updated)) return;
            RefreshBatchProfileCombo();
            SetStatus((_isZh ? "已保存清洗方案: " : "Saved profile: ") + name);
        }

        private void DeleteBatchProfile()
        {
            int i = _cboProfiles.SelectedIndex;
            if (i >= 0 && _batchProfiles.Count > 1)
            {
                var updated = new List<Dictionary<string, object>>(_batchProfiles);
                updated.RemoveAt(i);
                if (!PersistData("batchProfiles", updated)) return;
                RefreshBatchProfileCombo();
                SetStatus(_isZh ? "已删除清洗方案" : "Profile deleted");
            }
        }

        private void ExportBatchProfiles()
        {
            if (_adapter == null) return;
            var res = _adapter.HandleRpc("export.saveText", new Dictionary<string, object>
            {
                { "defaultName", "enhanced-search-profiles.json" },
                { "text", _json.Serialize(_batchProfiles) }
            }) as Dictionary<string, object>;
            if (res != null && res.ContainsKey("ok") && Convert.ToBoolean(res["ok"]))
                SetStatus((_isZh ? "已导出方案: " : "Exported: ") + Convert.ToString(res["path"]));
        }

        private void ImportBatchProfiles()
        {
            using (var dlg = new OpenFileDialog { Filter = "JSON|*.json" })
            {
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    try
                    {
                        var arr = _json.Deserialize<List<Dictionary<string, object>>>(File.ReadAllText(dlg.FileName, Encoding.UTF8));
                        var valid = new List<Dictionary<string, object>>();
                        if (arr != null)
                        {
                            foreach (var d in arr)
                            {
                                if (d != null && d.ContainsKey("name") && d.ContainsKey("rulesText"))
                                    valid.Add(d);
                            }
                        }
                        if (valid.Count > 0)
                        {
                            if (!PersistData("batchProfiles", valid)) return;
                            RefreshBatchProfileCombo();
                            SetStatus(_isZh ? "导入成功" : "Imported profiles");
                        }
                        else { SetStatus(_isZh ? "JSON 中无有效方案（需含 name 与 rulesText 字段）" : "No valid profiles in JSON", true); }
                    }
                    catch (Exception ex) { SetStatus(ex.Message, true); }
                }
            }
        }

        // Capture the values after binding. Opening or closing an unchanged pane is read-only.
        private Dictionary<string, object> _loadedPrefs;
        private readonly Dictionary<string, string> _loadedLists = new Dictionary<string, string>();
        private bool _loadingPreferences;

        private Dictionary<string, object> CapturePreferences()
        {
            return new Dictionary<string, object>
            {
                { "isZh", _isZh },
                { "mode", _cboMode.SelectedIndex },
                { "ignoreCase", _chkIgnoreCase.Checked },
                { "multiline", _chkMultiline.Checked },
                { "selectionOnly", _chkSelectionOnly.Checked },
                { "fullHalf", _chkFullHalf.Checked },
                { "puncSpace", _chkPuncSpace.Checked },
                { "scTc", _chkScTc.Checked },
                { "fuzzyDist", _cboFuzzyDist.SelectedIndex },
                { "body", _chkScopeBody.Checked },
                { "tables", _chkScopeTables.Checked },
                { "headers", _chkScopeHeaders.Checked },
                { "textBoxes", _chkScopeTextBoxes.Checked },
                { "footnotes", _chkScopeFootnotes.Checked },
                { "dedupe", _chkDedupe.Checked },
                { "withLoc", _chkWithLoc.Checked },
                { "comment", _txtComment.Text },
                { "hlColorIdx", _cboHlColor != null ? _cboHlColor.SelectedIndex : 0 }
            };
        }

        private static object StoredValue(Dictionary<string, object> data, string key)
        {
            object value;
            return data.TryGetValue(key, out value) ? value : null;
        }

        private bool PersistData(string section = null, List<Dictionary<string, object>> updated = null)
        {
            if (_adapter == null || _loadingPreferences) return false;
            if (_loadedPrefs == null)
            {
                SetStatus(_isZh ? "设置读取失败，本次更改未保存" : "Settings unavailable. Changes were not saved.", true);
                return false;
            }
            Dictionary<string, object> newer = null;
            try
            {
                var current = CapturePreferences();
                var changes = new Dictionary<string, object>();
                foreach (var item in current)
                    if (!object.Equals(item.Value, StoredValue(_loadedPrefs, item.Key))) changes[item.Key] = item.Value;
                if (changes.Count == 0 && section == null) return true;

                // Keep changes made by other panes. A search must not re-save stale favorites
                // or profiles, and a color change must not reset another window's language.
                string savedList = null;
                _adapter.UpdatePaneStorage(data =>
                {
                    if (section == "searchHistory" && _searchHistory.Count > 0)
                    {
                        var history = new List<string> { _searchHistory[0] };
                        var old = StoredValue(data, section) as IEnumerable;
                        if (old != null)
                            foreach (object entry in old)
                            {
                                string text = entry as string;
                                if (!string.IsNullOrEmpty(text) && !history.Contains(text)) history.Add(text);
                                if (history.Count == 20) break;
                            }
                        data[section] = history;
                    }
                    else if (updated != null)
                    {
                        if (_json.Serialize(StoredValue(data, section)) != _loadedLists[section])
                        {
                            newer = data;
                            throw new InvalidOperationException("Stale list");
                        }
                        data[section] = updated;
                        savedList = _json.Serialize(updated);
                    }
                    if (changes.Count != 0)
                    {
                        var prefs = StoredValue(data, "uiPrefs") as Dictionary<string, object> ?? new Dictionary<string, object>();
                        foreach (var item in changes) prefs[item.Key] = item.Value;
                        data["uiPrefs"] = prefs;
                    }
                });
                if (savedList != null)
                {
                    _loadedLists[section] = savedList;
                    if (section == "savedPatterns") _savedPatterns = updated;
                    else _batchProfiles = updated;
                }
                _loadedPrefs = current;
                return true;
            }
            catch (Exception ex)
            {
                // Keep the original file intact. Do not include search terms in diagnostics.
                DiagLog.Warn("Preferences", "Save failed: " + ex.GetType().Name);
                if (newer != null)
                {
                    LoadList(section, StoredValue(newer, section));
                    if (section == "savedPatterns") RefreshSavedCombo();
                    else RefreshBatchProfileCombo(true);
                    SetStatus(_isZh ? "其他窗口已修改列表。已刷新，请核对后重试。"
                        : "Another window changed the list. Review the refreshed list and retry.", true);
                }
                else SetStatus(_isZh ? "保存失败，已保留原设置文件。" : "Could not save. The settings file is unchanged.", true);
                return false;
            }
        }

        private static bool GetPrefBool(Dictionary<string, object> d, string k, bool def)
        {
            if (d == null || !d.ContainsKey(k) || d[k] == null) return def;
            try { return Convert.ToBoolean(d[k]); } catch { return def; }
        }

        private static int GetPrefInt(Dictionary<string, object> d, string k, int def)
        {
            if (d == null || !d.ContainsKey(k) || d[k] == null) return def;
            try { return Convert.ToInt32(d[k]); } catch { return def; }
        }

        private void LoadList(string key, object value)
        {
            _loadedLists[key] = _json.Serialize(value);
            bool favorites = key == "savedPatterns";
            var loaded = new List<Dictionary<string, object>>();
            var entries = value as IEnumerable;
            if (entries != null)
            {
                foreach (var entry in entries)
                {
                    var item = entry as Dictionary<string, object>;
                    if (item == null) continue;
                    if (favorites ? item.ContainsKey("query") : item.ContainsKey("name") && item.ContainsKey("rulesText"))
                        loaded.Add(item);
                }
            }
            if (favorites) _savedPatterns = loaded;
            else if (loaded.Count > 0) _batchProfiles = loaded;
        }

        private void LoadPersistedData()
        {
            if (_adapter == null) return;
            _loadedPrefs = null;
            _loadingPreferences = true;
            try
            {
                var data = _adapter.ReadPaneStorage();
                foreach (string key in new[] { "savedPatterns", "batchProfiles" })
                    LoadList(key, StoredValue(data, key));
                var hist = StoredValue(data, "searchHistory") as IEnumerable;
                if (hist != null)
                {
                    _searchHistory.Clear();
                    foreach (var o in hist)
                    {
                        string s = o != null ? Convert.ToString(o) : "";
                        if (!string.IsNullOrEmpty(s)) _searchHistory.Add(s);
                    }
                }
                var pr = StoredValue(data, "uiPrefs") as Dictionary<string, object>;
                if (pr != null)
                {
                    _isZh = GetPrefBool(pr, "isZh", true);
                    int mIdx = GetPrefInt(pr, "mode", 0);
                    if (mIdx >= 0 && mIdx < _cboMode.Items.Count) _cboMode.SelectedIndex = mIdx;
                    _chkIgnoreCase.Checked = GetPrefBool(pr, "ignoreCase", false);
                    _chkMultiline.Checked = GetPrefBool(pr, "multiline", true);
                    _chkSelectionOnly.Checked = GetPrefBool(pr, "selectionOnly", false);
                    _chkFullHalf.Checked = GetPrefBool(pr, "fullHalf", true);
                    _chkPuncSpace.Checked = GetPrefBool(pr, "puncSpace", false);
                    _chkScTc.Checked = GetPrefBool(pr, "scTc", true);
                    int fIdx = GetPrefInt(pr, "fuzzyDist", 0);
                    if (fIdx >= 0 && fIdx < _cboFuzzyDist.Items.Count) _cboFuzzyDist.SelectedIndex = fIdx;
                    _chkScopeBody.Checked = GetPrefBool(pr, "body", true);
                    _chkScopeTables.Checked = GetPrefBool(pr, "tables", true);
                    _chkScopeHeaders.Checked = GetPrefBool(pr, "headers", true);
                    _chkScopeTextBoxes.Checked = GetPrefBool(pr, "textBoxes", true);
                    _chkScopeFootnotes.Checked = GetPrefBool(pr, "footnotes", true);
                    _chkDedupe.Checked = GetPrefBool(pr, "dedupe", false);
                    _chkWithLoc.Checked = GetPrefBool(pr, "withLoc", true);
                    if (pr.ContainsKey("comment") && pr["comment"] != null) _txtComment.Text = Convert.ToString(pr["comment"]);
                    int hlIdx = GetPrefInt(pr, "hlColorIdx", 0);
                    if (_cboHlColor != null && hlIdx >= 0 && hlIdx < _cboHlColor.Items.Count) _cboHlColor.SelectedIndex = hlIdx;
                    if (_cboAnnoHlColor != null && hlIdx >= 0 && hlIdx < _cboAnnoHlColor.Items.Count) _cboAnnoHlColor.SelectedIndex = hlIdx;
                }
                ApplyLanguage(false);
                _loadedPrefs = CapturePreferences();
            }
            catch (Exception ex)
            {
                DiagLog.Warn("Preferences", "Load failed: " + ex.GetType().Name);
                SetStatus(_isZh ? "无法读取设置，已保留原文件。" : "Cannot read settings. The file is unchanged.", true);
            }
            finally { _loadingPreferences = false; }
        }

        private void ToggleSearchGroup(Panel group)
        {
            UpdateSearchLayout(() =>
            {
                group.Visible = !group.Visible;
                if (group == _pnlFormat && group.Visible) _chkEnableFormat.Checked = true;
                UpdateToggleButtonTexts();
            });
        }

        private void UpdateToggleButtonTexts()
        {
            _btnToggleMacros.Text = _pnlMacros.Visible ? (_isZh ? "快捷宏 ▾" : "Macros ▾") : (_isZh ? "快捷宏 ▸" : "Macros ▸");
            string options = _pnlOptions.Visible ? "▾ " : "▸ ";
            string format = _pnlFormat.Visible ? "▾ " : "▸ ";
            FitCaption(_btnToggleOpts, options + (_isZh ? "搜索选项与范围" : "Options & Scope"),
                options + (_isZh ? "选项与范围" : "Options"));
            FitCaption(_btnToggleFmt, format + (_isZh ? "格式条件过滤" : "Format Filter"),
                format + (_isZh ? "格式过滤" : "Format"));
        }

        private static readonly Dictionary<string, string> ZhToEnMap = new Dictionary<string, string>
        {
            { "搜索模式", "Search Mode" }, { "快捷常用模板", "Quick Templates" },
            { "查找表达式（Enter 搜索 · Alt+↑↓ 历史）", "Query (Enter search · Alt+↑↓ history)" },
            { "替换为（Enter 替换选中项 · $1 / $U1 / $i / $h / $y2z / $c2n）", "Replace (Enter replace one · $1/$U1/$i/$h/$y2z/$c2n)" },
            { "收藏", "Save" }, { "删除", "Del" },
            { " 搜索文档", " Search" }, { " 高亮全部", " Highlight" }, { " 清除高亮", " Clear HL" },
            { "高亮颜色:", "HL Color:" }, { "正则表", "Regex Ref" },
            { " 替换选中并下一处", " Replace & Next" }, { " 全部保格式替换", " Replace All" },
            { "搜索选项与扫描范围", "Options & Scope" }, { "文档扫描范围", "Document Scope" },
            { "模糊容错距离:", "Fuzzy distance:" },
            { "格式条件联合过滤", "Format Filter" }, { "启用", "Enable" }, { "重置", "Reset" },
            { "高亮状态", "Highlight" }, { "字体颜色", "Font Color" },
            { "段落样式名", "Paragraph Style" }, { "字体名称", "Font Family" },
            { "最小字号 (pt)", "Min Size (pt)" }, { "最大字号 (pt)", "Max Size (pt)" },
            { "忽略大小写 (Alt+C)", "Ignore Case (Alt+C)" }, { "多行匹配 (^/$)", "Multiline (^/$)" }, { "仅当前选区", "Selection Only" },
            { "忽略全半角", "Full/Half Width" }, { "忽略标点空格", "Ignore Punc/Space" }, { "简繁同搜", "SC/TC Equiv" },
            { "正文", "Body" }, { "表格", "Tables" }, { "页眉页脚", "Headers/Ftr" }, { "文本框", "TextBoxes" }, { "脚注尾注", "Footnotes" },
            { "删除方案", "Delete" }, { "保存方案", "Save" },
            { "每行一条规则：正则 => 替换文本（# 注释，字面请写 \\=>）", "One rule/line: regex => replace (# comment, escape \\=>)" },
            { "预演命中结果", "Preview Hits" }, { " 一键执行批量清洗", " Run Batch Clean" },
            { "导出 JSON 方案", "Export JSON" }, { "导入 JSON 方案", "Import JSON" },
            { "预演具体命中结果（点击可跳转定位）", "Concrete Preview Hits (Click to Jump)" },
            { "结果自动去重", "Deduplicate" }, { "附带位置与页码", "Include Location" },
            { " 复制命中文本", " Copy Matches" }, { " 导出 TXT", " Export TXT" }, { " 导出 CSV", " Export CSV" },
            { "命中提取预览", "Extract Preview" },
            { "对全部命中项批量永久标注", "Permanent Batch Annotations" },
            { "批量加粗", "Bold All" }, { "字体标红", "Red Text" }, { "字体标蓝", "Blue Text" }, { "永久高亮", "Permanent highlight" },
            { "批量加批注", "Add Comments" },
            { "正则表达式完整速查表（双击任一行即可直接插入查找框/替换框）", "Complete Regex Reference (Double-click any row to insert)" },
            { "插入到查找框", "Insert to Query" }, { "插入到替换框", "Insert to Replace" },
            { "日志", "Logs" }
        };

        private static void TranslateControlTree(Control root, bool toZh)
        {
            foreach (Control c in root.Controls)
            {
                if (c is Label || c is Button || c is CheckBox)
                {
                    if (c.Tag == null && !string.IsNullOrEmpty(c.Text) && ZhToEnMap.ContainsKey(c.Text))
                        c.Tag = c.Text;
                    string zhKey = c.Tag as string;
                    if (!string.IsNullOrEmpty(zhKey) && ZhToEnMap.ContainsKey(zhKey))
                    {
                        bool sameName = c.AccessibleName == c.Text;
                        c.Text = toZh ? zhKey : ZhToEnMap[zhKey];
                        if (sameName) c.AccessibleName = c.Text;
                    }
                }
                if (c.HasChildren) TranslateControlTree(c, toZh);
            }
        }

        private void ApplyLanguage(bool userInitiated)
        {
            UpdateSearchLayout(() => ApplyLanguageCore(userInitiated));
        }

        private void ApplyLanguageCore(bool userInitiated)
        {
            _lblTitle.Text = _isZh ? "增强搜索" : "Enhanced Search";
            _btnLang.Text = _isZh ? "EN" : "中文";
            string[] labels = _isZh
                ? new[] { "搜索替换", "批量清洗", "提取标注", "正则语法" }
                : new[] { "Find & Replace", "Batch Clean", "Extract & Tag", "Regex Ref" };
            for (int i = 0; i < _navBtns.Length; i++) _navBtns[i].AccessibleName = _navBtns[i].Text = labels[i];
            TranslateControlTree(this, _isZh);
            foreach (var update in _captionUpdates) update();
            UpdateToggleButtonTexts();

            PopulateModeCombo(_cboMode.SelectedIndex);
            PopulateFuzzyCombo(_cboFuzzyDist.SelectedIndex);
            PopulateFormatCombos(_cboFmtBold.SelectedIndex, _cboFmtItalic.SelectedIndex, _cboFmtUnderline.SelectedIndex, _cboFmtHl.SelectedIndex);
            PopulateColorSwatchCombo(_cboHlColor, _cboHlColor != null ? _cboHlColor.SelectedIndex : 0);
            PopulateColorSwatchCombo(_cboAnnoHlColor, _cboAnnoHlColor != null ? _cboAnnoHlColor.SelectedIndex : 0);
            PopulateTemplatesCombo();
            RefreshSavedCombo();
            RefreshBatchProfileCombo(userInitiated);
            UpdateModeControls();
            RebuildQuickExamples();
            UpdateRegexCatStyles();
            PopulateRegexRefList();
            ApplyCueBanners();
            UpdateToolTips();

            if (_lvResults.Columns.Count >= 3)
            {
                _lvResults.Columns[0].Text = _isZh ? "位置" : "Location";
                _lvResults.Columns[1].Text = _isZh ? "页码" : "Page";
                _lvResults.Columns[2].Text = _isZh ? "命中与上下文" : "Match & Context";
            }
            if (_lvBatchPreview != null && _lvBatchPreview.Columns.Count >= 3)
            {
                _lvBatchPreview.Columns[0].Text = _isZh ? "规则" : "Rule";
                _lvBatchPreview.Columns[1].Text = _isZh ? "位置" : "Location";
                _lvBatchPreview.Columns[2].Text = _isZh ? "原文命中 ──▶ 替换后预览" : "Original -> Replacement Preview";
            }
            if (_lvRegexRef != null && _lvRegexRef.Columns.Count >= 3)
            {
                _lvRegexRef.Columns[0].Text = _isZh ? "语法" : "Syntax";
                _lvRegexRef.Columns[1].Text = _isZh ? "说明" : "Description";
                _lvRegexRef.Columns[2].Text = _isZh ? "示例" : "Example";
            }

            if (_matches.Count == 0)
            {
                _lblCount.Text = _isZh ? "暂无匹配结果" : "No matches yet";
                UpdateSearchHint();
            }
            else
            {
                RebuildResultsList(null);
                UpdateMatchCountLabel();
            }

            if (_batchSummaryIsDefault)
            {
                _lblBatchSummaryLine.Text = _isZh
                    ? "点击「预演命中结果」可查看每条规则的具体命中内容与替换前后对比。"
                    : "Click 'Preview Hits' to inspect concrete matches and before -> after diffs.";
            }
            UpdateBatchHint();
            if (!_isZh && _txtComment.Text == "请复核") _txtComment.Text = "Please review";
            else if (_isZh && _txtComment.Text == "Please review") _txtComment.Text = "请复核";

            UpdateStatusHint();

            RefreshExtractPreview();
            if (userInitiated) PersistData();
        }

        private void SetEditStatus(int count, int skipped, bool annotation)
        {
            _showReadyHint = _showRestoreHint = false;
            _editCount = count;
            _editSkipped = skipped;
            _editAnnotation = annotation;
            UpdateStatusHint();
            _lblStatus.ForeColor = skipped > 0 ? ColDanger : ColAccent;
        }

        private void SetStatus(string msg, bool isErr = false)
        {
            bool wasEdit = _editCount >= 0;
            bool hadHint = _showReadyHint || _showRestoreHint || wasEdit;
            _editCount = -1;
            if (wasEdit) FitEditHeight(null);
            _showReadyHint = false;
            _showRestoreHint = isErr && msg == WordSearchAdapter.RestorePending;
            if (_showRestoreHint) UpdateStatusHint();
            else
            {
                if (hadHint)
                {
                    _lblStatus.AccessibleName = null;
                    _toolTip.SetToolTip(_lblStatus, null);
                }
                _lblStatus.Text = msg;
            }
            _lblStatus.ForeColor = isErr ? ColDanger : ColAccent;
        }
    }
}
