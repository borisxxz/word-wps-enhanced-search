using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;
using System.Windows.Forms;

namespace EnhancedSearchAddIn
{
    public class WordSearchAdapter : IDisposable
    {
        private readonly dynamic _app;
        private readonly Dictionary<string, dynamic> _segmentRanges = new Dictionary<string, dynamic>();
        private readonly List<HighlightSnapshot> _tempHighlights = new List<HighlightSnapshot>();
        internal bool HasTempHighlights { get { return _tempHighlights.Count > 0; } }
        private readonly JavaScriptSerializer _json = new JavaScriptSerializer { MaxJsonLength = 64 * 1024 * 1024 };
        private static readonly object StorageIoLock = new object();
        private const string StorageMutexName = @"Local\WordEnhancedSearch.Storage.v1";

        private Tuple<string, object> _scannedDocKey;
        private long _scanId;
        private bool _externalUndoActive;
        private string _batchUndoLabel;
        private Tuple<string, object> _batchDocKey;

        private class HighlightSnapshot
        {
            public dynamic Range;
            public int OriginalHighlight;
            public int AppliedHighlight;
            public Tuple<string, object> DocumentKey;
            public object Owner;
        }

        public WordSearchAdapter(object application)
        {
            _app = application;
        }

        private string StorageFilePath
        {
            get
            {
                string dir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                    "WordEnhancedSearch");
                Directory.CreateDirectory(dir);
                return Path.Combine(dir, "storage.json");
            }
        }

        public void Dispose()
        {
            DisposeCachedRanges();
        }

        public object HandleRpc(string method, Dictionary<string, object> p)
        {
            switch (method)
            {
                case "doc.extractSegments":
                    return ExtractSegments(p);
                case "doc.resolveMatchPages":
                    return ResolveMatchPages(p);
                case "doc.selectMatch":
                    return SelectMatch(p);
                case "doc.highlightMatches":
                    return HighlightMatches(p);
                case "doc.clearTempHighlights":
                    return ClearTempHighlights();
                case "doc.replaceMatches":
                    return ReplaceMatches(p);
                case "doc.annotateMatches":
                    return AnnotateMatches(p);
                case "doc.getSelectionText":
                    return GetSelectionText();
                case "doc.beginUndoGroup":
                    return BeginUndoGroup(p);
                case "doc.endUndoGroup":
                    return EndUndoGroup();
                case "storage.get":
                    return StorageGet(p);
                case "storage.set":
                    return StorageSet(p);
                case "storage.setBatch":
                    return StorageSetBatch(p);
                case "export.saveText":
                    return ExportSaveText(p);
                default:
                    throw new InvalidOperationException("Unknown RPC method: " + method);
            }
        }

        private dynamic GetActiveDocument()
        {
            if (_app == null) throw new InvalidOperationException("Word/WPS Application not connected.");
            try
            {
                int count = (int)_app.Documents.Count;
                if (count == 0)
                {
                    int pv = 0;
                    try { pv = Convert.ToInt32(_app.ProtectedViewWindows.Count); } catch { }
                    if (pv > 0)
                        throw new InvalidOperationException("当前文档处于「受保护视图」，请先点击顶部黄色栏「启用编辑」后再使用。 / Document is in Protected View; click 'Enable Editing' first.");
                    throw new InvalidOperationException("请先打开一个文档 / No active document open.");
                }
                return _app.ActiveDocument;
            }
            catch (InvalidOperationException) { throw; }
            catch (Exception ex)
            {
                DiagLog.Error("WordSearchAdapter", "GetActiveDocument failed", ex);
                throw new InvalidOperationException("无法访问当前文档: " + ex.Message);
            }
        }

        private static object DocumentIdentity(object doc)
        {
            if (!Marshal.IsComObject(doc)) return doc;
            IntPtr unk = Marshal.GetIUnknownForObject(doc);
            try { return unk.ToInt64().ToString(); }
            finally { Marshal.Release(unk); }
        }

        private static Tuple<string, object> GetDocKey(dynamic doc)
        {
            string namePart = "";
            try { namePart = Convert.ToString(doc.FullName) ?? ""; } catch { }
            if (string.IsNullOrEmpty(namePart))
            {
                try { namePart = Convert.ToString(doc.Name) ?? ""; } catch { }
            }
            // Retain the object itself when there is no reliable COM identity.
            object identity = doc;
            try { identity = DocumentIdentity((object)doc); } catch { }
            return Tuple.Create(namePart, identity);
        }

        private static void EnsureWritableDocument(dynamic doc)
        {
            try
            {
                if (Convert.ToBoolean(doc.Final))
                    throw new InvalidOperationException("当前文档已标记为最终状态（只读），请先取消标记后再修改。 / Document is marked as Final.");
            }
            catch (InvalidOperationException) { throw; }
            catch { }

            try
            {
                // wdNoProtection = -1
                int pt = Convert.ToInt32(doc.ProtectionType);
                if (pt != -1)
                    throw new InvalidOperationException("当前文档已启用保护限制，无法执行替换或标注。 / Document is protected against editing.");
            }
            catch (InvalidOperationException) { throw; }
            catch { }

            try
            {
                if (Convert.ToBoolean(doc.ReadOnly))
                    throw new InvalidOperationException("当前文档为只读模式，请先另存为可写副本后再执行修改。 / Document is Read-Only.");
            }
            catch (InvalidOperationException) { throw; }
            catch { }
        }

        private void EnsureSameScannedDoc(dynamic doc)
        {
            var key = GetDocKey(doc);
            if (_batchDocKey != null && !_batchDocKey.Equals(key))
                throw new InvalidOperationException("当前活动文档已切换，已停止批量操作 / Active document changed; batch stopped.");
            if (_scannedDocKey != null && !_scannedDocKey.Equals(key))
                throw new InvalidOperationException("当前活动文档已切换，已阻止写入以避免误改其他文档，请重新搜索。 / Active document changed; please search again.");
        }

        private static bool GetBool(Dictionary<string, object> p, string key, bool defVal)
        {
            if (p == null || !p.ContainsKey(key) || p[key] == null) return defVal;
            try { return Convert.ToBoolean(p[key]); } catch { return defVal; }
        }

        private static string GetStr(Dictionary<string, object> p, string key, string defVal = "")
        {
            if (p == null || !p.ContainsKey(key) || p[key] == null) return defVal;
            return Convert.ToString(p[key]) ?? defVal;
        }

        private static int GetInt(Dictionary<string, object> p, string key, int defVal = 0)
        {
            if (p == null || !p.ContainsKey(key) || p[key] == null) return defVal;
            try { return Convert.ToInt32(p[key]); } catch { return defVal; }
        }

        private static string CleanParagraphText(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return string.Empty;
            return raw.TrimEnd('\r', '\n', '\x07');
        }

        private static int SafeGetPage(dynamic rng)
        {
            try { return Convert.ToInt32(rng.Information(1)); }
            catch { return 1; }
        }

        private static string SafeGetStyleName(dynamic rng)
        {
            try { return Convert.ToString(rng.Style.NameLocal) ?? ""; }
            catch
            {
                try { return Convert.ToString(rng.ParagraphStyle.NameLocal) ?? ""; }
                catch { return ""; }
            }
        }

        private static string WordColorToHex(int bgr)
        {
            if (bgr < 0 || bgr == 9999999) return "AUTO";
            int r = bgr & 0xFF;
            int g = (bgr >> 8) & 0xFF;
            int b = (bgr >> 16) & 0xFF;
            return string.Format("#{0:X2}{1:X2}{2:X2}", r, g, b);
        }

        private static int HexToWordColor(string hex)
        {
            if (string.IsNullOrEmpty(hex)) return 0;
            string s = hex.Trim().TrimStart('#');
            if (s.Length != 6) return 0;
            int rgb;
            if (!int.TryParse(s, System.Globalization.NumberStyles.HexNumber, null, out rgb)) return 0;
            int r = (rgb >> 16) & 0xFF;
            int g = (rgb >> 8) & 0xFF;
            int b = rgb & 0xFF;
            return (b << 16) | (g << 8) | r;
        }

        private static string HighlightIndexToName(int idx)
        {
            switch (idx)
            {
                case 0: return "none";
                case 7: return "yellow";
                case 4: return "green";
                case 3: return "turquoise";
                case 5: return "pink";
                case 6: return "red";
                case 2: return "blue";
                case 16: return "gray";
                default: return idx > 0 && idx != 9999999 ? "highlighted" : "none";
            }
        }

        private static int NameToHighlightIndex(string name)
        {
            switch ((name ?? "yellow").ToLowerInvariant())
            {
                case "none": return 0;
                case "green": return 4;
                case "turquoise": return 3;
                case "pink": return 5;
                case "red": return 6;
                case "blue": return 2;
                case "gray": return 16;
                default: return 7;
            }
        }

        private static void ReleaseCom(object obj)
        {
            if (obj != null && Marshal.IsComObject(obj))
            {
                try { Marshal.ReleaseComObject(obj); } catch { }
            }
        }

        public void DisposeCachedRanges()
        {
            foreach (var kv in _segmentRanges) ReleaseCom((object)kv.Value);
            _segmentRanges.Clear();
            foreach (var item in _tempHighlights) ReleaseCom((object)item.Range);
            _tempHighlights.Clear();
            _scannedDocKey = null;
        }

        private static Dictionary<string, object> ReadRunMeta(dynamic rng, int start, int end)
        {
            bool bold = false, italic = false, underline = false;
            string color = "AUTO", highlight = "none", fontName = "";
            double fontSize = 0;

            try { int b = Convert.ToInt32(rng.Font.Bold); bold = b != 0 && b != 9999999; } catch { }
            try { int it = Convert.ToInt32(rng.Font.Italic); italic = it != 0 && it != 9999999; } catch { }
            try { int u = Convert.ToInt32(rng.Font.Underline); underline = u != 0 && u != 9999999; } catch { }
            try { color = WordColorToHex(Convert.ToInt32(rng.Font.Color)); } catch { }
            try { highlight = HighlightIndexToName(Convert.ToInt32(rng.HighlightColorIndex)); } catch { }
            try { fontName = Convert.ToString(rng.Font.Name) ?? ""; } catch { }
            try
            {
                double sz = Convert.ToDouble(rng.Font.Size);
                if (sz > 0 && sz < 10000) fontSize = sz;
            }
            catch { }

            return new Dictionary<string, object>
            {
                { "start", start },
                { "end", end },
                { "bold", bold },
                { "italic", italic },
                { "underline", underline },
                { "color", color },
                { "highlight", highlight },
                { "fontName", fontName },
                { "fontSize", fontSize }
            };
        }

        private static bool IsRangeMixed(dynamic rng, bool checkFontName)
        {
            try
            {
                int b = Convert.ToInt32(rng.Font.Bold);
                int it = Convert.ToInt32(rng.Font.Italic);
                int ul = Convert.ToInt32(rng.Font.Underline);
                int c = Convert.ToInt32(rng.Font.Color);
                int hl = Convert.ToInt32(rng.HighlightColorIndex);
                double sz = Convert.ToDouble(rng.Font.Size);
                if (b == 9999999 || it == 9999999 || ul == 9999999 || c == 9999999 || hl == 9999999 || sz > 999999)
                    return true;
                // Only check Font.Name when user explicitly filters by fontName (mixed CN+EN paragraphs always have empty Font.Name!)
                if (checkFontName)
                {
                    string fn = Convert.ToString(rng.Font.Name);
                    if (string.IsNullOrEmpty(fn)) return true;
                }
                return false;
            }
            catch { return false; }
        }

        private static List<Dictionary<string, object>> ExtractRuns(dynamic paraRange, int textLen, bool checkFontName)
        {
            var runs = new List<Dictionary<string, object>>();
            if (textLen <= 0) return runs;

            if (!IsRangeMixed(paraRange, checkFontName))
            {
                runs.Add(ReadRunMeta(paraRange, 0, textLen));
                return runs;
            }

            try
            {
                // Accumulate visible-text cursor so hyperlinks/hidden field codes never skew run offsets!
                dynamic words = paraRange.Words;
                int wCount = Convert.ToInt32(words.Count);
                int visPos = 0;
                for (int i = 1; i <= wCount && visPos < textLen; i++)
                {
                    dynamic wRng = words.Item(i);
                    try
                    {
                        string wRaw = Convert.ToString(wRng.Text) ?? "";
                        string wVis = CleanParagraphText(wRaw);
                        int wLen = wVis.Length;
                        if (wLen <= 0) continue;
                        int ws = visPos;
                        int we = Math.Min(textLen, visPos + wLen);
                        visPos = we;

                        if (IsRangeMixed(wRng, checkFontName))
                        {
                            dynamic chars = wRng.Characters;
                            int cc = Convert.ToInt32(chars.Count);
                            int cPos = ws;
                            for (int ci = 1; ci <= cc && cPos < we; ci++)
                            {
                                dynamic cRng = chars.Item(ci);
                                try
                                {
                                    string cVis = CleanParagraphText(Convert.ToString(cRng.Text) ?? "");
                                    int cLen = cVis.Length;
                                    if (cLen <= 0) continue;
                                    int cs = cPos;
                                    int ce = Math.Min(we, cPos + cLen);
                                    cPos = ce;
                                    if (ce > cs) runs.Add(ReadRunMeta(cRng, cs, ce));
                                }
                                finally { ReleaseCom((object)cRng); }
                            }
                        }
                        else
                        {
                            runs.Add(ReadRunMeta(wRng, ws, we));
                        }
                    }
                    finally { ReleaseCom((object)wRng); }
                }
            }
            catch
            {
                runs.Add(ReadRunMeta(paraRange, 0, textLen));
            }
            return runs;
        }

        private void AddSegment(
            List<Dictionary<string, object>> list,
            string id,
            string storyType,
            string label,
            dynamic rng,
            bool includeRuns,
            bool checkFontName,
            bool includeStyleName,
            bool deferPages)
        {
            string raw;
            try { raw = Convert.ToString(rng.Text) ?? ""; }
            catch { return; }
            string text = CleanParagraphText(raw);
            if (string.IsNullOrEmpty(text)) return;

            // Another search or batch preview must never rebind an earlier result to this range.
            id += "@" + _scanId;
            _segmentRanges[id] = rng.Duplicate;

            var seg = new Dictionary<string, object>
            {
                { "id", id },
                { "storyType", storyType },
                { "locationLabel", label },
                { "page", deferPages ? 0 : SafeGetPage(rng) },
                { "styleName", includeStyleName ? SafeGetStyleName(rng) : "" },
                { "text", text },
                { "runs", includeRuns ? ExtractRuns(rng, text.Length, checkFontName) : new List<Dictionary<string, object>>() }
            };
            list.Add(seg);
        }

        private void ScanShapeCollection(
            dynamic shapes,
            string prefix,
            List<Dictionary<string, object>> list,
            bool incRuns,
            bool checkFontName,
            bool includeStyleName,
            bool deferPages,
            ref int shapeCounter)
        {
            if (shapes == null) return;
            int shCount = 0;
            try { shCount = Convert.ToInt32(shapes.Count); } catch { return; }
            for (int s = 1; s <= shCount; s++)
            {
                dynamic shp = null;
                try
                {
                    shp = shapes.Item(s);
                    int shType = 0;
                    try { shType = Convert.ToInt32(shp.Type); } catch { }
                    // msoGroup = 6, msoCanvas = 20 -> recurse into grouped shapes
                    if (shType == 6)
                    {
                        try { ScanShapeCollection(shp.GroupItems, prefix, list, incRuns, checkFontName, includeStyleName, deferPages, ref shapeCounter); } catch { }
                        continue;
                    }
                    if (shType == 20)
                    {
                        try { ScanShapeCollection(shp.CanvasItems, prefix, list, incRuns, checkFontName, includeStyleName, deferPages, ref shapeCounter); } catch { }
                        continue;
                    }
                    if (Convert.ToInt32(shp.TextFrame.HasText) != 0)
                    {
                        shapeCounter++;
                        int idxNum = shapeCounter;
                        dynamic tr = shp.TextFrame.TextRange;
                        try
                        {
                            int pc = Convert.ToInt32(tr.Paragraphs.Count);
                            for (int pi = 1; pi <= pc; pi++)
                            {
                                dynamic pr = tr.Paragraphs.Item(pi).Range;
                                try
                                {
                                    AddSegment(list, string.Format("{0}:{1}:{2}", prefix, idxNum, pi), "textbox", "文本框 #" + idxNum, pr, incRuns, checkFontName, includeStyleName, deferPages);
                                }
                                finally { ReleaseCom((object)pr); }
                            }
                        }
                        finally { ReleaseCom((object)tr); }
                    }
                }
                catch { }
                finally { ReleaseCom((object)shp); }
            }
        }

        private object ExtractSegments(Dictionary<string, object> p)
        {
            dynamic doc = GetActiveDocument();
            var docKey = GetDocKey(doc);
            if (_batchDocKey != null && !_batchDocKey.Equals(docKey))
                throw new InvalidOperationException("当前活动文档已切换，已停止批量操作 / Active document changed; batch stopped.");
            DiscardClosedHighlights(docKey);
            _scanId++;
            foreach (var kv in _segmentRanges) ReleaseCom((object)kv.Value);
            _segmentRanges.Clear();
            _scannedDocKey = docKey;
            var list = new List<Dictionary<string, object>>();

            bool selectionOnly = GetBool(p, "selectionOnly", false);
            bool incBody = GetBool(p, "body", true);
            bool incTables = GetBool(p, "tables", true);
            bool incHeaders = GetBool(p, "headersFooters", true);
            bool incTextBoxes = GetBool(p, "textBoxes", true);
            bool incFootnotes = GetBool(p, "footnotes", true);
            bool incRuns = GetBool(p, "includeRuns", false);
            bool checkFontName = GetBool(p, "checkFontName", false);
            bool includeStyleName = GetBool(p, "includeStyleName", incRuns);
            bool deferPages = GetBool(p, "deferPages", false);

            if (selectionOnly)
            {
                dynamic sel = _app.Selection;
                int selType = 0;
                try { selType = Convert.ToInt32(sel.Type); } catch { }
                // wdSelectionShape = 7, wdSelectionInlineShape = 8
                if (selType == 7 || selType == 8)
                {
                    try
                    {
                        dynamic sr = sel.ShapeRange.Item(1);
                        if (Convert.ToInt32(sr.TextFrame.HasText) != 0)
                        {
                            dynamic tr = sr.TextFrame.TextRange;
                            int pc = Convert.ToInt32(tr.Paragraphs.Count);
                            for (int i = 1; i <= pc; i++)
                            {
                                dynamic pr = tr.Paragraphs.Item(i).Range;
                                try { AddSegment(list, "sel:" + i, "selection", "选区 P" + i, pr, incRuns, checkFontName, includeStyleName, deferPages); }
                                finally { ReleaseCom((object)pr); }
                            }
                            return new Dictionary<string, object> { { "segments", list } };
                        }
                    }
                    catch { }
                    throw new InvalidOperationException("当前选中的是图形/图片对象，请先选中正文文字后再仅在选区搜索。 / Selection is a non-text object.");
                }

                int selStart = Convert.ToInt32(sel.Start);
                int selEnd = Convert.ToInt32(sel.End);
                int pCount = Convert.ToInt32(sel.Paragraphs.Count);
                for (int i = 1; i <= pCount; i++)
                {
                    dynamic pr = sel.Paragraphs.Item(i).Range;
                    try
                    {
                        if (selEnd > selStart)
                        {
                            int ps = Math.Max(Convert.ToInt32(pr.Start), selStart);
                            int pe = Math.Min(Convert.ToInt32(pr.End), selEnd);
                            if (pe <= ps) continue;
                            dynamic clamped = pr.Duplicate;
                            try
                            {
                                clamped.SetRange(ps, pe);
                                AddSegment(list, "sel:" + i, "selection", "选区 P" + i, clamped, incRuns, checkFontName, includeStyleName, deferPages);
                            }
                            finally { ReleaseCom((object)clamped); }
                        }
                        else
                        {
                            AddSegment(list, "sel:" + i, "selection", "选区 P" + i, pr, incRuns, checkFontName, includeStyleName, deferPages);
                        }
                    }
                    finally { ReleaseCom((object)pr); }
                }
                return new Dictionary<string, object> { { "segments", list } };
            }

            if (incBody)
            {
                int pCount = Convert.ToInt32(doc.Paragraphs.Count);
                int bodyIdx = 0;
                for (int i = 1; i <= pCount; i++)
                {
                    dynamic pr = doc.Paragraphs.Item(i).Range;
                    try
                    {
                        bool inTable = false;
                        try { inTable = Convert.ToBoolean(pr.Information(12)); } catch { }
                        if (inTable && incTables) continue;
                        bodyIdx++;
                        AddSegment(list, "body:" + i, "body", "正文 P" + bodyIdx, pr, incRuns, checkFontName, includeStyleName, deferPages);
                    }
                    finally { ReleaseCom((object)pr); }
                }
            }

            if (incTables)
            {
                int tCount = 0;
                try { tCount = Convert.ToInt32(doc.Tables.Count); } catch { }
                for (int t = 1; t <= tCount; t++)
                {
                    dynamic tbl = null;
                    try
                    {
                        tbl = doc.Tables.Item(t);
                        dynamic cells = tbl.Range.Cells;
                        int cellCount = Convert.ToInt32(cells.Count);
                        for (int ci = 1; ci <= cellCount; ci++)
                        {
                            dynamic cell = null;
                            try
                            {
                                cell = cells.Item(ci);
                                int r = 0, c = 0;
                                try { r = Convert.ToInt32(cell.RowIndex); c = Convert.ToInt32(cell.ColumnIndex); } catch { }
                                int cpCount = Convert.ToInt32(cell.Range.Paragraphs.Count);
                                for (int cp = 1; cp <= cpCount; cp++)
                                {
                                    dynamic pr = cell.Range.Paragraphs.Item(cp).Range;
                                    try
                                    {
                                        string id = string.Format("tbl:{0}:{1}:{2}:{3}:{4}", t, ci, r, c, cp);
                                        string lbl = string.Format("表{0} R{1}C{2}", t, r, c);
                                        AddSegment(list, id, "table", lbl, pr, incRuns, checkFontName, includeStyleName, deferPages);
                                    }
                                    finally { ReleaseCom((object)pr); }
                                }
                            }
                            catch { }
                            finally { ReleaseCom((object)cell); }
                        }
                    }
                    catch { }
                    finally { ReleaseCom((object)tbl); }
                }
            }

            if (incHeaders)
            {
                try
                {
                    int sCount = Convert.ToInt32(doc.Sections.Count);
                    for (int s = 1; s <= sCount; s++)
                    {
                        dynamic sec = doc.Sections.Item(s);
                        try
                        {
                            for (int idx = 1; idx <= 3; idx++)
                            {
                                try
                                {
                                    dynamic hf = sec.Headers.Item(idx);
                                    if (Convert.ToBoolean(hf.Exists) && (s == 1 || !Convert.ToBoolean(hf.LinkToPrevious)))
                                    {
                                        int pc = Convert.ToInt32(hf.Range.Paragraphs.Count);
                                        for (int pi = 1; pi <= pc; pi++)
                                        {
                                            dynamic pr = hf.Range.Paragraphs.Item(pi).Range;
                                            try { AddSegment(list, string.Format("hdr:{0}:{1}:{2}", s, idx, pi), "header", "页眉 S" + s, pr, incRuns, checkFontName, includeStyleName, deferPages); }
                                            finally { ReleaseCom((object)pr); }
                                        }
                                    }
                                }
                                catch { }
                                try
                                {
                                    dynamic ff = sec.Footers.Item(idx);
                                    if (Convert.ToBoolean(ff.Exists) && (s == 1 || !Convert.ToBoolean(ff.LinkToPrevious)))
                                    {
                                        int pc = Convert.ToInt32(ff.Range.Paragraphs.Count);
                                        for (int pi = 1; pi <= pc; pi++)
                                        {
                                            dynamic pr = ff.Range.Paragraphs.Item(pi).Range;
                                            try { AddSegment(list, string.Format("ftr:{0}:{1}:{2}", s, idx, pi), "footer", "页脚 S" + s, pr, incRuns, checkFontName, includeStyleName, deferPages); }
                                            finally { ReleaseCom((object)pr); }
                                        }
                                    }
                                }
                                catch { }
                            }
                        }
                        finally { ReleaseCom((object)sec); }
                    }
                }
                catch { }
            }

            if (incTextBoxes)
            {
                int shCounter = 0;
                try { ScanShapeCollection(doc.Shapes, "tb", list, incRuns, checkFontName, includeStyleName, deferPages, ref shCounter); } catch { }
            }

            if (incFootnotes)
            {
                try
                {
                    int fnCount = Convert.ToInt32(doc.Footnotes.Count);
                    for (int f = 1; f <= fnCount; f++)
                    {
                        dynamic fn = doc.Footnotes.Item(f);
                        try
                        {
                            int pc = Convert.ToInt32(fn.Range.Paragraphs.Count);
                            for (int pi = 1; pi <= pc; pi++)
                            {
                                dynamic pr = fn.Range.Paragraphs.Item(pi).Range;
                                try { AddSegment(list, string.Format("fn:{0}:{1}", f, pi), "footnote", "脚注 #" + f, pr, incRuns, checkFontName, includeStyleName, deferPages); }
                                finally { ReleaseCom((object)pr); }
                            }
                        }
                        finally { ReleaseCom((object)fn); }
                    }
                }
                catch { }
                try
                {
                    int enCount = Convert.ToInt32(doc.Endnotes.Count);
                    for (int e = 1; e <= enCount; e++)
                    {
                        dynamic en = doc.Endnotes.Item(e);
                        try
                        {
                            int pc = Convert.ToInt32(en.Range.Paragraphs.Count);
                            for (int pi = 1; pi <= pc; pi++)
                            {
                                dynamic pr = en.Range.Paragraphs.Item(pi).Range;
                                try { AddSegment(list, string.Format("en:{0}:{1}", e, pi), "endnote", "尾注 #" + e, pr, incRuns, checkFontName, includeStyleName, deferPages); }
                                finally { ReleaseCom((object)pr); }
                            }
                        }
                        finally { ReleaseCom((object)en); }
                    }
                }
                catch { }
            }

            return new Dictionary<string, object> { { "segments", list } };
        }

        /// Lazy page resolution ONLY for matched segmentIds (avoids forcing Word repagination on all 2,000+ paragraphs!).
        private object ResolveMatchPages(Dictionary<string, object> p)
        {
            EnsureSameScannedDoc(GetActiveDocument());
            var ids = p != null && p.ContainsKey("segmentIds") ? p["segmentIds"] as IEnumerable : null;
            var map = new Dictionary<string, object>();
            if (ids == null) return new Dictionary<string, object> { { "pages", map } };
            foreach (object idObj in ids)
            {
                string segId = Convert.ToString(idObj) ?? "";
                if (string.IsNullOrEmpty(segId) || map.ContainsKey(segId)) continue;
                dynamic rng;
                if (_segmentRanges.TryGetValue(segId, out rng) && rng != null)
                {
                    map[segId] = SafeGetPage(rng);
                }
            }
            return new Dictionary<string, object> { { "pages", map } };
        }

        private static object VerifiedRange(dynamic source, int start, int end, string expectedText)
        {
            dynamic sub = null;
            try
            {
                sub = source.Duplicate;
                sub.SetRange(start, end);
                if (!string.IsNullOrEmpty(expectedText) &&
                    !string.Equals(Convert.ToString(sub.Text) ?? "", expectedText, StringComparison.Ordinal))
                    return null;
                object result = sub;
                sub = null; // Caller owns the verified range.
                return result;
            }
            finally { ReleaseCom((object)sub); }
        }

        /// Resolves a visible UTF-16 span [start, start+length) within a cached segment Range.
        /// Handles both plain paragraphs (O(1)) AND paragraphs with hyperlinks/fields/hidden text (exact character-walk).
        private dynamic ResolveSubRange(string segmentId, int start, int length, string expectedText = null)
        {
            dynamic baseRng;
            if (!_segmentRanges.TryGetValue(segmentId, out baseRng) || baseRng == null)
                return null;

            int baseStart, baseEnd;
            string raw;
            try
            {
                baseStart = Convert.ToInt32(baseRng.Start);
                baseEnd = Convert.ToInt32(baseRng.End);
                raw = Convert.ToString(baseRng.Text) ?? "";
            }
            catch (COMException) { return null; }
            catch (InvalidComObjectException) { return null; }
            string clean = CleanParagraphText(raw);
            int cleanLen = clean.Length;
            if (length <= 0 || start < 0 || length > cleanLen - start) return null;
            // Never relocate a stale hit to another occurrence of the same text.
            if (!string.IsNullOrEmpty(expectedText) && (expectedText.Length != length ||
                string.CompareOrdinal(clean, start, expectedText, 0, length) != 0)) return null;

            int endVis = start + length;
            int storySpan = baseEnd - baseStart;
            int trailing = raw.EndsWith("\x07") ? 2 : (raw.EndsWith("\r") ? 1 : 0);

            // Fast path: no hidden field codes / hyperlinks / hidden text inside paragraph
            if (storySpan <= cleanLen + trailing)
            {
                int s = baseStart + start;
                int e = Math.Min(baseEnd, baseStart + endVis);
                if (e > s)
                {
                    try
                    {
                        object sub = VerifiedRange((object)baseRng, s, e, expectedText);
                        if (sub != null) return sub;
                    }
                    catch (COMException) { return null; }
                    catch (InvalidComObjectException) { return null; }
                }
            }

            // Exact slow path for paragraphs with hyperlinks/fields/hidden text:
            // Walk visible character ranges to map [start, endVis) -> exact story [storyStart, storyEnd)
            dynamic chars = null;
            try
            {
                chars = baseRng.Characters;
                int cc = Convert.ToInt32(chars.Count);
                int visIdx = 0;
                int storyS = -1, storyE = -1;
                for (int ci = 1; ci <= cc; ci++)
                {
                    dynamic cr = chars.Item(ci);
                    try
                    {
                        string ct = Convert.ToString(cr.Text) ?? "";
                        if (ct.Length == 0) continue;
                        // Skip Word paragraph/cell end markers
                        if (ct == "\r" || ct == "\x07" || ct == "\r\x07") break;
                        int nextVis = visIdx + ct.Length;
                        if (storyS < 0 && nextVis > start) storyS = Convert.ToInt32(cr.Start);
                        if (nextVis >= endVis)
                        {
                            storyE = Convert.ToInt32(cr.End);
                            break;
                        }
                        visIdx = nextVis;
                    }
                    finally { ReleaseCom((object)cr); }
                }
                if (storyS >= 0 && storyE > storyS)
                    return VerifiedRange((object)baseRng, storyS, storyE, expectedText);
            }
            catch { }
            finally { ReleaseCom((object)chars); }

            return null;
        }

        private object SelectMatch(Dictionary<string, object> p)
        {
            EnsureSameScannedDoc(GetActiveDocument());
            string segId = GetStr(p, "segmentId");
            int start = GetInt(p, "start");
            int length = GetInt(p, "length");
            string expected = GetStr(p, "expectedText", "");
            dynamic sub = ResolveSubRange(segId, start, length, string.IsNullOrEmpty(expected) ? null : expected);
            if (sub == null) return new Dictionary<string, object> { { "ok", false } };

            try
            {
                int storyType = 1;
                try { storyType = Convert.ToInt32(sub.StoryType); } catch { }
                // Header/Footer stories (6..11): switch SeekView so sub.Select() succeeds instead of throwing!
                if (storyType >= 6 && storyType <= 11)
                {
                    try
                    {
                        // wdSeekCurrentPageHeader=9, wdSeekCurrentPageFooter=10
                        int seek = (storyType == 6 || storyType == 7 || storyType == 10) ? 9 : 10;
                        _app.ActiveWindow.View.SeekView = seek;
                    }
                    catch { }
                }
                else if (storyType == 1)
                {
                    try
                    {
                        if (Convert.ToInt32(_app.ActiveWindow.View.SeekView) != 0)
                            _app.ActiveWindow.View.SeekView = 0;
                    }
                    catch { }
                }

                // WPS can reject an explicit COM Boolean. Keep the default and select last
                // so a viewport change cannot leave only the caret at the end of the match.
                _app.ActiveWindow.ScrollIntoView(sub);
                EnsureSameScannedDoc(GetActiveDocument());
                sub.Select();
                return new Dictionary<string, object> { { "ok", true } };
            }
            catch (Exception ex)
            {
                DiagLog.Warn("WordSearchAdapter", "SelectMatch failed: " + ex.Message);
                return new Dictionary<string, object> { { "ok", false }, { "error", ex.Message } };
            }
            finally
            {
                ReleaseCom((object)sub);
            }
        }

        private static int? ReadHighlight(object range, bool allowMixed = false)
        {
            try
            {
                object value = ((dynamic)range).HighlightColorIndex;
                if (value == null) return null;
                int color = Convert.ToInt32(value);
                if (allowMixed || color != 9999999) return color;
            }
            catch { }
            return null;
        }

        // WPS may roll back every edit in an undo record after a write to
        // a locked control. Most documents have none, so check once per action.
        private static bool HasControls(dynamic doc)
        {
            dynamic controls = null;
            try
            {
                controls = doc.ContentControls;
                return controls != null && Convert.ToInt32(controls.Count) > 0;
            }
            catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { return false; }
            catch { return true; }
            finally { ReleaseCom((object)controls); }
        }

        private static bool IsLocked(dynamic range)
        {
            dynamic parent = null, controls = null;
            try
            {
                // An inner range can have a parent but no child controls. A
                // crossing range can have child controls but no direct parent.
                parent = range.ParentContentControl;
                int depth = 0;
                while (parent != null)
                {
                    if (++depth > 64 || Convert.ToBoolean(parent.LockContents)) return true;
                    object previous = parent;
                    parent = parent.ParentContentControl;
                    ReleaseCom(previous);
                }
                controls = range.ContentControls;
                for (int i = Convert.ToInt32(controls.Count); i > 0; i--)
                {
                    dynamic item = controls.Item(i);
                    try { if (Convert.ToBoolean(item.LockContents)) return true; }
                    finally { ReleaseCom((object)item); }
                }
                return false;
            }
            catch { return true; } // A control was present but its state could not be verified.
            finally
            {
                ReleaseCom((object)parent);
                ReleaseCom((object)controls);
            }
        }

        private object HighlightMatches(Dictionary<string, object> p)
        {
            dynamic doc = GetActiveDocument();
            EnsureSameScannedDoc(doc);
            EnsureWritableDocument(doc);
            ClearTempHighlights();
            EnsureSameScannedDoc(GetActiveDocument());
            bool checkLocks = HasControls((object)doc);
            int hlIndex = NameToHighlightIndex(GetStr(p, "color", "yellow"));
            var matches = p != null && p.ContainsKey("matches") ? p["matches"] as IEnumerable : null;
            if (matches == null) return new Dictionary<string, object> { { "count", 0 } };

            int first = _tempHighlights.Count;
            bool prevUpdate = true;
            bool prevTrack = false;
            bool undoStarted = false;
            try { prevUpdate = Convert.ToBoolean(_app.ScreenUpdating); _app.ScreenUpdating = false; } catch { }
            try { prevTrack = Convert.ToBoolean(doc.TrackRevisions); if (prevTrack) doc.TrackRevisions = false; } catch { }
            try { if (!_externalUndoActive) { _app.UndoRecord.StartCustomRecord("增强搜索临时高亮"); undoStarted = true; } } catch { }
            try
            {
                foreach (object itemObj in matches)
                {
                    var item = itemObj as Dictionary<string, object>;
                    if (item == null) continue;
                    string expected = GetStr(item, "matchText", "");
                    dynamic sub = ResolveSubRange(GetStr(item, "segmentId"), GetInt(item, "start"), GetInt(item, "length"), string.IsNullOrEmpty(expected) ? null : expected);
                    if (sub == null) continue;
                    try
                    {
                        if (checkLocks && IsLocked((object)sub)) continue;
                        int? original = ReadHighlight((object)sub);
                        if (!original.HasValue) continue;
                        var snap = new HighlightSnapshot {
                            Range = sub, OriginalHighlight = original.Value, AppliedHighlight = hlIndex,
                            DocumentKey = _scannedDocKey, Owner = doc
                        };
                        _tempHighlights.Add(snap);
                        sub = null; // The snapshot now owns the live range.
                        snap.Range.HighlightColorIndex = hlIndex;
                    }
                    catch { }
                    finally { ReleaseCom((object)sub); }
                }
            }
            finally
            {
                if (undoStarted) { try { _app.UndoRecord.EndCustomRecord(); } catch { } }
                if (prevTrack) { try { doc.TrackRevisions = true; } catch { } }
                try { _app.ScreenUpdating = prevUpdate; } catch { }
            }
            // WPS can undo neighboring writes when a content control is locked.
            // Retain unreadable ranges for a later clear, but don't count them.
            int count = 0;
            for (int i = first; i < _tempHighlights.Count; i++)
            {
                var snap = _tempHighlights[i];
                int? actual = ReadHighlight((object)snap.Range);
                if (actual == hlIndex) count++;
                else if (actual.HasValue)
                {
                    ReleaseCom((object)snap.Range);
                    snap.Range = null;
                }
            }
            _tempHighlights.RemoveAll(snap => (object)snap.Range == null);
            return new Dictionary<string, object> { { "count", count } };
        }

        private HashSet<object> OpenDocumentIds(object active)
        {
            // A busy host can reject Range.Start even when the document is still
            // open. Only discard an invalid range if its owner has actually gone.
            try
            {
                dynamic documents = _app.Documents;
                int n = (int)documents.Count;
                var ids = new HashSet<object>();
                for (int i = 1; i <= n; i++) ids.Add(DocumentIdentity((object)documents.Item(i)));
                if (ids.Count == n && (int)documents.Count == n && ids.Contains(active)) return ids;
            }
            catch { }
            return null;
        }

        private void DiscardClosedHighlights(Tuple<string, object> active)
        {
            HashSet<object> open = null;
            bool checkedOwners = false;
            _tempHighlights.RemoveAll(snap =>
            {
                if (Equals(snap.DocumentKey.Item2, active.Item2)) return false;
                try { if (snap.Range.Start != null) return false; } catch { }
                if (!checkedOwners)
                {
                    open = OpenDocumentIds(active.Item2);
                    checkedOwners = true;
                }
                if (open == null || open.Contains(snap.DocumentKey.Item2)) return false;
                ReleaseCom((object)snap.Range);
                return true;
            });
        }

        internal const string RestorePending = "高亮未完全恢复，请重试清除 / Some highlights remain. Retry Clear.";

        // Split only mixed hits. A color manually applied after highlighting
        // belongs to the user, even if it covers just one character.
        private static bool CollectTemporaryParts(object source, int applied, List<object> parts,
            List<object> copies, int start = -1, int end = -1)
        {
            object target = source;
            if (start >= 0)
            {
                target = VerifiedRange(source, start, end, null);
                copies.Add(target);
            }
            dynamic range = target;
            object first = range.Start, last = range.End;
            if (first == null || last == null) return false;
            int from = Convert.ToInt32(first), to = Convert.ToInt32(last);
            if (from < 0 || to < from || (start >= 0 && (from != start || to != end))) return false;
            if (from == to) return true;
            int? color = ReadHighlight(target, true);
            if (!color.HasValue) return false;
            if (color == applied) parts.Add(target);
            if (color != 9999999) return true;
            int mid = from + (to - from) / 2;
            return mid > from && CollectTemporaryParts(source, applied, parts, copies, from, mid)
                && CollectTemporaryParts(source, applied, parts, copies, mid, to);
        }

        private object ClearTempHighlights()
        {
            if (_tempHighlights.Count == 0) return new Dictionary<string, object> { { "count", 0 } };
            dynamic doc = GetActiveDocument();
            Tuple<string, object> docKey = GetDocKey(doc);
            DiscardClosedHighlights(docKey);
            // Save As changes the path of the live document, but not its ranges.
            // Only restoration may follow it. Search and batch keys stay path-sensitive.
            var owned = _tempHighlights.FindAll(snap =>
                ReferenceEquals(snap.Owner, (object)doc) || snap.DocumentKey.Equals(docKey));
            if (owned.Count == 0) return new Dictionary<string, object> { { "count", 0 } };
            EnsureWritableDocument(doc);
            var copies = new List<object>();
            try { return RestoreHighlights((object)doc, owned, copies); }
            finally { foreach (var range in copies) ReleaseCom(range); }
        }

        private object RestoreHighlights(dynamic doc, List<HighlightSnapshot> owned, List<object> copies)
        {
            var plans = new Dictionary<HighlightSnapshot, List<object>>();
            bool checkLocks = HasControls((object)doc);
            bool prevUpdate = true;
            bool prevTrack = false;
            bool undoStarted = false;
            try { prevUpdate = Convert.ToBoolean(_app.ScreenUpdating); _app.ScreenUpdating = false; } catch { }
            try { prevTrack = Convert.ToBoolean(doc.TrackRevisions); if (prevTrack) doc.TrackRevisions = false; } catch { }
            try { if (!_externalUndoActive) { _app.UndoRecord.StartCustomRecord("清除临时高亮"); undoStarted = true; } } catch { }
            try
            {
                foreach (var snap in owned)
                {
                    try
                    {
                        var parts = new List<object>();
                        if (!CollectTemporaryParts((object)snap.Range, snap.AppliedHighlight, parts, copies)) continue;
                        plans.Add(snap, parts);
                        foreach (object part in parts)
                        {
                            if (snap.AppliedHighlight != snap.OriginalHighlight && !(checkLocks && IsLocked(part)))
                                ((dynamic)part).HighlightColorIndex = snap.OriginalHighlight;
                        }
                    }
                    catch { } // Confirm the final color after the undo record closes.
                }
            }
            finally
            {
                if (undoStarted) { try { _app.UndoRecord.EndCustomRecord(); } catch { } }
                if (doc != null && prevTrack) { try { doc.TrackRevisions = true; } catch { } }
                try { _app.ScreenUpdating = prevUpdate; } catch { }
            }
            // WPS can roll back a successful write at EndCustomRecord if another
            // hit was locked. A failed batch must stop before replacing anything.
            Predicate<HighlightSnapshot> restored = snap => plans.ContainsKey(snap) &&
                plans[snap].TrueForAll(part => ReadHighlight(part) == snap.OriginalHighlight);
            var confirmed = owned.FindAll(restored);
            if (confirmed.Count != owned.Count && _externalUndoActive)
            {
                FinishBatchUndo();
                confirmed = confirmed.FindAll(restored);
            }
            int count = 0;
            foreach (var snap in confirmed)
            {
                if (plans[snap].Count > 0) count++;
                ReleaseCom((object)snap.Range);
                snap.Range = null;
            }
            _tempHighlights.RemoveAll(snap => (object)snap.Range == null);
            if (confirmed.Count != owned.Count) throw new InvalidOperationException(RestorePending);
            return new Dictionary<string, object> { { "count", count } };
        }

        private object BeginUndoGroup(Dictionary<string, object> p)
        {
            // Bind now. The first replacement opens the text undo record
            // after clearing temporary colors in their own record.
            _batchDocKey = GetDocKey(GetActiveDocument());
            _batchUndoLabel = GetStr(p, "label", "增强搜索批量操作");
            return new Dictionary<string, object> { { "ok", true } };
        }

        private void FinishBatchUndo()
        {
            if (_externalUndoActive)
            {
                _externalUndoActive = false;
                try { _app.UndoRecord.EndCustomRecord(); } catch { }
            }
        }

        private object EndUndoGroup()
        {
            _batchDocKey = null;
            _batchUndoLabel = null;
            FinishBatchUndo();
            return new Dictionary<string, object> { { "ok", true } };
        }

        private object ReplaceMatches(Dictionary<string, object> p)
        {
            dynamic doc = GetActiveDocument();
            EnsureSameScannedDoc(doc);
            EnsureWritableDocument(doc);

            var reps = p != null && p.ContainsKey("replacements") ? p["replacements"] as IEnumerable : null;
            string undoLabel = GetStr(p, "undoLabel", "增强搜索替换");
            bool clearHl = GetBool(p, "clearTempHighlights", true);
            if (reps == null) return new Dictionary<string, object> { { "count", 0 }, { "skipped", 0 } };

            // Collect and defensively sort by (segmentId, start DESC) so edits never shift earlier offsets
            var list = new List<Dictionary<string, object>>();
            foreach (object itemObj in reps)
            {
                var d = itemObj as Dictionary<string, object>;
                if (d != null) list.Add(d);
            }
            list.Sort((a, b) =>
            {
                int cmp = string.CompareOrdinal(GetStr(a, "segmentId"), GetStr(b, "segmentId"));
                if (cmp != 0) return cmp;
                return GetInt(b, "start").CompareTo(GetInt(a, "start"));
            });
            if (list.Count == 0) return new Dictionary<string, object> { { "count", 0 }, { "skipped", 0 } };
            if (clearHl && _tempHighlights.Count > 0) ClearTempHighlights();
            EnsureSameScannedDoc(GetActiveDocument());
            bool checkLocks = HasControls((object)doc);

            bool undoStarted = false;
            bool prevTrack = false;
            try { prevTrack = Convert.ToBoolean(doc.TrackRevisions); if (prevTrack) doc.TrackRevisions = false; } catch { }
            try
            {
                if (!_externalUndoActive)
                {
                    _app.UndoRecord.StartCustomRecord(_batchUndoLabel ?? undoLabel);
                    if (_batchDocKey != null) _externalUndoActive = true;
                    else undoStarted = true;
                }
            }
            catch { }
            bool prevUpdate = true;
            try { prevUpdate = Convert.ToBoolean(_app.ScreenUpdating); _app.ScreenUpdating = false; } catch { }

            int count = 0;
            int skipped = 0;
            try
            {
                foreach (var item in list)
                {
                    string segId = GetStr(item, "segmentId");
                    int start = GetInt(item, "start");
                    int end = GetInt(item, "end");
                    string oldText = GetStr(item, "oldText", "");
                    string newText = GetStr(item, "newText");

                    try
                    {
                        dynamic sub = ResolveSubRange(segId, start, end - start, string.IsNullOrEmpty(oldText) ? null : oldText);
                        if (sub == null) { skipped++; continue; }
                        try
                        {
                            if (checkLocks && IsLocked((object)sub)) { skipped++; continue; }
                            // Double-check live text matches oldText before mutating to prevent stale-offset corruption
                            if (!string.IsNullOrEmpty(oldText))
                            {
                                string live = Convert.ToString(sub.Text) ?? "";
                                if (!string.Equals(live, oldText, StringComparison.Ordinal))
                                {
                                    skipped++;
                                    continue;
                                }
                            }
                            sub.Text = newText;
                            count++;
                        }
                        finally { ReleaseCom((object)sub); }
                    }
                    catch (Exception ex)
                    {
                        DiagLog.Warn("WordSearchAdapter", "Replace item failed: " + ex.Message);
                        skipped++;
                    }
                }
            }
            finally
            {
                try { _app.ScreenUpdating = prevUpdate; } catch { }
                if (undoStarted) { try { _app.UndoRecord.EndCustomRecord(); } catch { } }
                if (prevTrack) { try { doc.TrackRevisions = true; } catch { } }
            }
            return new Dictionary<string, object> { { "count", count }, { "skipped", skipped } };
        }

        private object AnnotateMatches(Dictionary<string, object> p)
        {
            dynamic doc = GetActiveDocument();
            EnsureSameScannedDoc(doc);
            EnsureWritableDocument(doc);
            var matches = p != null && p.ContainsKey("matches") ? p["matches"] as IEnumerable : null;
            var action = p != null && p.ContainsKey("action") ? p["action"] as Dictionary<string, object> : null;
            if (matches == null || action == null) return new Dictionary<string, object> { { "count", 0 }, { "skipped", 0 } };

            string type = GetStr(action, "type");
            bool checkLocks = HasControls((object)doc);
            // Pre-resolve valid targets BEFORE StartCustomRecord so WPS never sees an E_FAIL inside UndoRecord!
            var targets = new List<dynamic>();
            int skipped = 0;
            try
            {
                foreach (object itemObj in matches)
                {
                    var item = itemObj as Dictionary<string, object>;
                    if (item == null) continue;
                    string expected = GetStr(item, "matchText", "");
                    dynamic sub = ResolveSubRange(GetStr(item, "segmentId"), GetInt(item, "start"), GetInt(item, "length"), string.IsNullOrEmpty(expected) ? null : expected);
                    if (sub == null) { skipped++; continue; }
                    if (checkLocks && IsLocked((object)sub))
                    {
                        ReleaseCom((object)sub);
                        skipped++;
                        continue;
                    }
                    if (type == "comment")
                    {
                        int st = 1;
                        try { st = Convert.ToInt32(sub.StoryType); } catch { }
                        if (st != 1) // Word/WPS only allows Comments in MainTextStory (1)
                        {
                            ReleaseCom((object)sub);
                            skipped++;
                            continue;
                        }
                    }
                    targets.Add(sub);
                }

                // Don't clear on a stale request. Finish the restore in a separate
                // undo record before the permanent color can replace it.
                if (type == "highlight" && targets.Count > 0 && _tempHighlights.Count > 0)
                {
                    EnsureSameScannedDoc(GetActiveDocument());
                    ClearTempHighlights();
                }
                int count = 0;
                if (targets.Count > 0)
                {
                    EnsureSameScannedDoc(GetActiveDocument());
                    count = ApplyAnnotations((object)doc, targets, type, action);
                }
                skipped += targets.Count - count;
                return new Dictionary<string, object> { { "count", count }, { "skipped", skipped } };
            }
            finally
            {
                foreach (object sub in targets) ReleaseCom(sub);
            }
        }

        private int ApplyAnnotations(dynamic doc, List<dynamic> targets, string type, Dictionary<string, object> action)
        {
            int color = type == "highlight" ? NameToHighlightIndex(GetStr(action, "color", "yellow")) : 0;
            bool undoStarted = false;
            bool prevTrack = false;
            try { prevTrack = Convert.ToBoolean(doc.TrackRevisions); if (prevTrack) doc.TrackRevisions = false; } catch { }
            try { if (!_externalUndoActive) { _app.UndoRecord.StartCustomRecord("增强搜索批量标注"); undoStarted = true; } } catch { }
            bool prevUpdate = true;
            try { prevUpdate = Convert.ToBoolean(_app.ScreenUpdating); _app.ScreenUpdating = false; } catch { }

            int count = 0;
            try
            {
                foreach (dynamic sub in targets)
                {
                    try
                    {
                        if (type == "bold") sub.Font.Bold = 1;
                        else if (type == "color") sub.Font.Color = HexToWordColor(GetStr(action, "color", "#DC2626"));
                        else if (type == "highlight") sub.HighlightColorIndex = color;
                        else if (type == "comment") doc.Comments.Add(sub, GetStr(action, "comment", "Reviewed"));
                        count++;
                    }
                    catch (Exception ex)
                    {
                        DiagLog.Warn("WordSearchAdapter", "Annotate item failed: " + ex.Message);
                    }
                }
            }
            finally
            {
                try { _app.ScreenUpdating = prevUpdate; } catch { }
                if (undoStarted) { try { _app.UndoRecord.EndCustomRecord(); } catch { } }
                if (prevTrack) { try { doc.TrackRevisions = true; } catch { } }
            }
            // WPS can silently roll back neighboring writes at EndCustomRecord.
            if (type == "highlight")
            {
                count = 0;
                foreach (object sub in targets)
                    if (ReadHighlight(sub) == color) count++;
            }
            return count;
        }

        // A docked pane can outlive a document tab. A pending focus request
        // belongs to the original document and selection, not just its window.
        internal object GetFocusContext()
        {
            try
            {
                Tuple<string, object> doc = GetDocKey(GetActiveDocument());
                dynamic selection = _app.Selection;
                int story = 0;
                try { story = Convert.ToInt32(selection.StoryType); } catch { }
                return Tuple.Create(doc, story, (int)selection.Start, (int)selection.End);
            }
            catch { return null; }
        }

        private object GetSelectionText()
        {
            GetActiveDocument();
            string txt = "";
            try { txt = CleanParagraphText(Convert.ToString(_app.Selection.Text) ?? ""); } catch { }
            return new Dictionary<string, object> { { "text", txt } };
        }

        private T WithStorageLock<T>(Func<T> fn)
        {
            lock (StorageIoLock)
            {
                bool acquired = false;
                using (var mtx = new Mutex(false, StorageMutexName))
                {
                    try
                    {
                        try { acquired = mtx.WaitOne(3000); }
                        catch (AbandonedMutexException) { acquired = true; }
                        if (!acquired) throw new TimeoutException("Settings are busy in another window.");
                        return fn();
                    }
                    finally
                    {
                        if (acquired) { try { mtx.ReleaseMutex(); } catch { } }
                    }
                }
            }
        }

        private Dictionary<string, object> LoadAllStorageUnlocked()
        {
            string path = StorageFilePath;
            if (!File.Exists(path)) return new Dictionary<string, object>();
            // Never turn a locked or unreadable profile into an empty document on the next save.
            var data = _json.Deserialize<Dictionary<string, object>>(File.ReadAllText(path, Encoding.UTF8));
            if (data == null) throw new InvalidDataException("Invalid preference file.");
            return data;
        }

        internal Dictionary<string, object> ReadPaneStorage()
        {
            return WithStorageLock(LoadAllStorageUnlocked);
        }

        internal void UpdatePaneStorage(Action<Dictionary<string, object>> update)
        {
            WithStorageLock(() =>
            {
                var current = LoadAllStorageUnlocked();
                update(current);
                SaveAllStorageUnlocked(current);
                return true;
            });
        }

        private void SaveAllStorageUnlocked(Dictionary<string, object> all)
        {
            string target = StorageFilePath;
            string tmp = target + "." + Guid.NewGuid().ToString("N") + ".tmp";
            string bak = target + ".bak";
            try
            {
                File.WriteAllText(tmp, _json.Serialize(all), Encoding.UTF8);
                if (File.Exists(target))
                {
                    File.Replace(tmp, target, bak, true);
                }
                else File.Move(tmp, target);
            }
            finally
            {
                try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
            }
        }

        private object StorageGet(Dictionary<string, object> p)
        {
            string key = GetStr(p, "key");
            return WithStorageLock<object>(() =>
            {
                var all = LoadAllStorageUnlocked();
                object val = (!string.IsNullOrEmpty(key) && all.ContainsKey(key)) ? all[key] : null;
                return new Dictionary<string, object> { { "value", val } };
            });
        }

        private object StorageSet(Dictionary<string, object> p)
        {
            string key = GetStr(p, "key");
            object val = p != null && p.ContainsKey("value") ? p["value"] : null;
            if (!string.IsNullOrEmpty(key))
            {
                WithStorageLock<bool>(() =>
                {
                    var all = LoadAllStorageUnlocked();
                    all[key] = val;
                    SaveAllStorageUnlocked(all);
                    return true;
                });
            }
            return new Dictionary<string, object> { { "ok", true } };
        }

        private object StorageSetBatch(Dictionary<string, object> p)
        {
            var items = p != null && p.ContainsKey("items") ? p["items"] as Dictionary<string, object> : null;
            if (items != null && items.Count > 0)
            {
                WithStorageLock<bool>(() =>
                {
                    var all = LoadAllStorageUnlocked();
                    foreach (var kv in items) all[kv.Key] = kv.Value;
                    SaveAllStorageUnlocked(all);
                    return true;
                });
            }
            return new Dictionary<string, object> { { "ok", true } };
        }

        private object ExportSaveText(Dictionary<string, object> p)
        {
            string text = GetStr(p, "text");
            if (string.IsNullOrEmpty(text)) text = GetStr(p, "content");
            string defName = GetStr(p, "defaultName");
            if (string.IsNullOrEmpty(defName)) defName = GetStr(p, "filename", "search_results.txt");
            string filter = GetStr(p, "filter", "Text (*.txt)|*.txt|CSV (*.csv)|*.csv|JSON (*.json)|*.json|All (*.*)|*.*");

            using (var dlg = new SaveFileDialog())
            {
                dlg.FileName = defName;
                dlg.Filter = filter;
                if (dlg.ShowDialog() == DialogResult.OK)
                {
                    File.WriteAllText(dlg.FileName, text, new UTF8Encoding(true));
                    return new Dictionary<string, object> { { "ok", true }, { "path", dlg.FileName } };
                }
            }
            return new Dictionary<string, object> { { "ok", false } };
        }
    }
}
