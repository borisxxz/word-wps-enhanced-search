using System;
using System.Collections.Generic;
using EnhancedSearchAddIn;
using Fields = System.Collections.Generic.Dictionary<string, object>;

// In-memory objects for WordSearchAdapter's late-bound API. No Office process or user files.
public static class AdapterRangeSmoke
{
    public sealed class Application
    {
        public Document ActiveDocument;
        public Document[] Open;
        public bool BusyList;
        public Application Documents { get { return this; } }
        private Document[] Available { get { return Array.FindAll(Open, d => !d.Closed); } }
        public int Count { get { return Available.Length; } }
        public Document Item(int index)
        {
            if (BusyList) throw new InvalidOperationException("Document list unavailable.");
            return Available[index - 1];
        }
        public Application ActiveWindow { get { return this; } }
        public Application UndoRecord { get { return this; } }
        public bool RollBackClear;
        public int Ended;
        public void StartCustomRecord(string label) { }
        public void EndCustomRecord()
        {
            Ended++;
            if (RollBackClear) ActiveDocument.Color = ActiveDocument.SecondColor = 7;
        }
        public bool ScreenUpdating = true;
        public int ScrolledTo = -1;
        public void ScrollIntoView(TextRange range)
        {
            ScrolledTo = range.Start;
            // Exercise a host that leaves its caret at the end when scrolling.
            ActiveDocument.Selected = range.End;
        }
    }

    public sealed class Controls
    {
        public readonly int Count;
        public Controls(bool included) { Count = included ? 1 : 0; }
        public Controls Item(int index) { return this; }
        public bool LockContents { get { return true; } }
    }

    public sealed class Document
    {
        public string FullName;
        public string Text = "\U0001F600甲方+甲方。\r";
        public int Selected = -1;
        public int Color = 3;
        public int SecondColor = 4;
        public int[] Colors;
        public int BusyRead = -1, BusyWrite = -1, IgnoredWrite = -1;
        public int Locked = -1;
        public Controls ContentControls { get { return new Controls(Locked >= 0); } }
        public bool TrackRevisions = true;
        public bool Closed;
        public Document Paragraphs { get { return this; } }
        public Document Item(int index) { return this; }
        public int Count { get { return 1; } }
        public TextRange Range { get { return new TextRange(this, 0, Text.Length); } }
    }

    public sealed class TextRange
    {
        private readonly Document doc;
        private int startIndex;
        public int Start
        {
            get {
                if (doc.Closed) throw new InvalidOperationException("Document closed.");
                if (doc.BusyRead == startIndex) throw new System.Runtime.InteropServices.COMException("Try again", unchecked((int)0x8001010A));
                return startIndex;
            }
            set { startIndex = value; }
        }
        // A cached whole paragraph follows edits. Explicit subranges retain their own bounds.
        private int? fixedEnd;
        public int End
        {
            get { return fixedEnd ?? doc.Text.Length; }
            set { fixedEnd = startIndex == 0 && value == doc.Text.Length ? (int?)null : value; }
        }
        public Controls ParentContentControl { get { return Start == doc.Locked ? new Controls(true) : null; } }
        public Controls ContentControls { get { return new Controls(Start < doc.Locked && End > doc.Locked); } }
        public TextRange(Document doc, int start, int end) { this.doc = doc; Find = new Search(this); SetRange(start, end); }
        public TextRange Duplicate { get { return new TextRange(doc, Start, End); } }
        public void SetRange(int start, int end) { Start = start; End = end; }
        public void Select() { doc.Selected = Start; }
        public int HighlightColorIndex
        {
            get {
                if (doc.Colors == null) return Start == 5 ? doc.SecondColor : doc.Color;
                int color = doc.Colors[Start];
                for (int i = Start + 1; i < End; i++) if (doc.Colors[i] != color) return 9999999;
                return color;
            }
            set {
                if (doc.BusyWrite == Start) throw new System.Runtime.InteropServices.COMException("Busy", unchecked((int)0x80010001));
                if (doc.IgnoredWrite == Start) return;
                if (doc.Colors != null)
                {
                    for (int i = Start; i < End; i++) doc.Colors[i] = value;
                    return;
                }
                if (Start == 5) doc.SecondColor = value;
                else doc.Color = value;
            }
        }
        public string Text
        {
            get { return doc.Text.Substring(Start, End - Start); }
            set { doc.Text = doc.Text.Substring(0, Start) + value + doc.Text.Substring(End); }
        }
        public readonly Search Find;
    }

    // Simulate Find locating the *other* occurrence if the adapter falls back to paragraph search.
    public sealed class Search
    {
        private readonly TextRange range;
        public string Text;
        public bool MatchCase, Forward;
        public int Wrap;
        public Search(TextRange range) { this.range = range; }
        public void ClearFormatting() { }
        public bool Execute()
        {
            int index = range.Text.IndexOf(Text, StringComparison.Ordinal);
            if (index < 0) return false;
            range.SetRange(range.Start + index, range.Start + index + Text.Length);
            return true;
        }
    }

    private static Fields Scan(WordSearchAdapter adapter)
    {
        var scan = (Fields)adapter.HandleRpc("doc.extractSegments", new Fields {
            { "tables", false }, { "headersFooters", false }, { "textBoxes", false },
            { "footnotes", false }, { "deferPages", true }
        });
        var segment = ((List<Fields>)scan["segments"])[0];
        return new Fields {
            { "segmentId", segment["id"] }, { "start", 5 }, { "length", 2 }, { "end", 7 },
            { "expectedText", "甲方" }, { "oldText", "甲方" }, { "newText", "乙方" }
        };
    }

    private static int Replace(WordSearchAdapter adapter, Fields hit)
    {
        var args = new Fields { { "replacements", new[] { hit } } };
        return (int)((Fields)adapter.HandleRpc("doc.replaceMatches", args))["count"];
    }

    private static void ExpectRetry(Action action)
    {
        try { action(); }
        catch (InvalidOperationException ex)
        {
            if (ex.Message.Contains("高亮")) return;
            throw;
        }
        throw new Exception("An incomplete highlight restore must be reported.");
    }

    private static Fields[] ScanPair(WordSearchAdapter adapter)
    {
        Fields second = Scan(adapter);
        second["matchText"] = "甲方";
        var first = new Fields(second);
        first["start"] = 2;
        first["end"] = 4;
        return new[] { first, second };
    }

    private static void SetFault(Document doc, int start, int kind)
    {
        if (kind == 1) doc.BusyRead = start;
        if (kind == 2) doc.BusyWrite = start;
        if (kind == 3) doc.IgnoredWrite = start;
    }

    private static void CheckPairedFailures()
    {
        int cases = 0;
        foreach (string op in new[] { "clearTempHighlights", "highlightMatches", "annotateMatches", "replaceMatches", "batch" })
        for (int left = 0; left < 4; left++)
        for (int right = 0; right < 4; right++)
        {
            if (left == right) continue; // One start offset per fault type.
            foreach (bool rollback in new[] { false, true })
            foreach (bool sameName in new[] { false, true })
            foreach (int[] original in new[] { new[] { 0, 3 }, new[] { 4, 0 }, new[] { 3, 4 }, new[] { 4, 3 } })
            {
                var a = new Document { FullName = "a.docx", Color = original[0], SecondColor = original[1] };
                var b = new Document { FullName = sameName ? a.FullName : "b.docx", Color = 8, SecondColor = 9 };
                var app = new Application { ActiveDocument = a, Open = new[] { a, b } };
                string text = a.Text;
                using (var adapter = new WordSearchAdapter(app))
                {
                    adapter.HandleRpc("doc.highlightMatches", new Fields { { "matches", ScanPair(adapter) } });
                    SetFault(a, 2, left);
                    SetFault(a, 5, right);
                    app.ActiveDocument = b;
                    app.BusyList = true;
                    adapter.HandleRpc("doc.highlightMatches", new Fields { { "matches", ScanPair(adapter) } });
                    app.BusyList = false;
                    app.ActiveDocument = a;
                    var hits = ScanPair(adapter);
                    var args = new Fields {
                        { "matches", hits }, { "replacements", hits },
                        { "action", new Fields { { "type", "highlight" }, { "color", "red" } } }
                    };
                    app.RollBackClear = rollback;
                    int before = app.Ended;
                    bool batch = op == "batch";
                    if (batch) adapter.HandleRpc("doc.beginUndoGroup", new Fields());
                    try { ExpectRetry(() => adapter.HandleRpc(batch ? "doc.replaceMatches" : "doc." + op, args)); }
                    catch (Exception ex) { throw new Exception("Failure in " + op + " case " + cases + ": " + ex); }
                    finally { if (batch) adapter.HandleRpc("doc.endUndoGroup", null); }
                    app.RollBackClear = false;
                    a.BusyRead = a.BusyWrite = a.IgnoredWrite = -1;
                    bool pendingLeft = left != 0 || rollback;
                    bool pendingRight = right != 0 || rollback;
                    if (app.Ended != before + 1 || a.Color != (pendingLeft ? 7 : original[0]) ||
                        a.SecondColor != (pendingRight ? 7 : original[1]) || b.Color != 7 || b.SecondColor != 7)
                        throw new Exception("Incorrect partial restore in " + op + " case " + cases);
                    if (!pendingLeft) a.Color = 6;
                    if (!pendingRight) a.SecondColor = 6;
                    Func<int> clear = () => (int)((Fields)adapter.HandleRpc("doc.clearTempHighlights", null))["count"];
                    if (clear() != (pendingLeft && pendingRight ? 2 : 1) || clear() != 0)
                        throw new Exception("Incorrect retry count in " + op + " case " + cases);
                    app.ActiveDocument = b;
                    if (clear() != 2 || a.Color != (pendingLeft ? original[0] : 6) ||
                        a.SecondColor != (pendingRight ? original[1] : 6) || b.Color != 8 || b.SecondColor != 9 ||
                        a.Text != text || b.Text != text || !a.TrackRevisions || !b.TrackRevisions || !app.ScreenUpdating)
                        throw new Exception("Lost text, colors or settings in " + op + " case " + cases);
                }
                cases++;
            }
        }
        if (cases != 960) throw new Exception("Incomplete paired failure coverage.");
        Console.WriteLine("[PASS] 960 paired document failures and retries including permanent annotations.");
    }

    private static void CheckManualColors()
    {
        var doc = new Document { FullName = "colors.docx" };
        var app = new Application { ActiveDocument = doc, Open = new[] { doc } };
        using (var adapter = new WordSearchAdapter(app))
        {
            Func<int> clear = () => (int)((Fields)adapter.HandleRpc("doc.clearTempHighlights", null))["count"];
            Func<string> colors = () => string.Join(",", doc.Colors);
            foreach (int fault in new[] { 0, 1, 2, 3, 4 })
            {
                doc.Colors = new[] { 0, 0, 3, 3, 0, 4, 4, 0, 0 };
                adapter.HandleRpc("doc.highlightMatches", new Fields { { "matches", ScanPair(adapter) } });
                if (colors() != "0,0,7,7,0,7,7,0,0") throw new Exception("Manual color fixture not highlighted.");
                doc.Colors[2] = 6;
                doc.Colors[6] = 0;
                if (fault != 0)
                {
                    if (fault == 4) doc.Locked = 3;
                    else SetFault(doc, 3, fault);
                    ExpectRetry(() => clear());
                    doc.Locked = doc.BusyRead = doc.BusyWrite = doc.IgnoredWrite = -1;
                    if (colors() != "0,0,6,7,0,4,0,0,0") throw new Exception("Partial clear overwrote manual colors.");
                }
                if (clear() != (fault == 0 ? 2 : 1) || clear() != 0 || colors() != "0,0,6,3,0,4,0,0,0")
                    throw new Exception("Retry lost a manual color or an original color.");
            }
            doc.Colors = new[] { 0, 0, 3, 3, 3, 3, 3, 0, 0 };
            var span = ScanPair(adapter)[0];
            span["length"] = 5;
            span["end"] = 7;
            span["matchText"] = "甲方+甲方";
            adapter.HandleRpc("doc.highlightMatches", new Fields { { "matches", new[] { span } }, { "color", "blue" } });
            doc.Colors[3] = 6;
            doc.Colors[5] = 0;
            if (clear() != 1 || colors() != "0,0,3,6,3,0,3,0,0")
                throw new Exception("Did not restore separated spans as one hit.");
        }
        Console.WriteLine("[PASS] Manual colors, separated spans and retries after mixed edits.");
    }

    private static void CheckSaveAs()
    {
        var doc = new Document { FullName = "Document1" };
        var other = new Document { FullName = "saved.docx" };
        var app = new Application { ActiveDocument = doc, Open = new[] { doc, other } };
        using (var adapter = new WordSearchAdapter(app))
        {
            Func<int> clear = () => (int)((Fields)adapter.HandleRpc("doc.clearTempHighlights", null))["count"];
            var hits = ScanPair(adapter);
            adapter.HandleRpc("doc.highlightMatches", new Fields { { "matches", hits } });
            doc.FullName = other.FullName;
            bool stale = false;
            try { Replace(adapter, hits[1]); }
            catch (InvalidOperationException ex) { stale = ex.Message.Contains("Active document changed"); }
            if (!stale) throw new Exception("Save As did not invalidate the previous scan.");
            app.ActiveDocument = other;
            if (clear() != 0 || doc.Color != 7 || doc.SecondColor != 7)
                throw new Exception("An identically named document cleared the original highlights.");
            app.ActiveDocument = doc;
            if (clear() != 2 || doc.Color != 3 || doc.SecondColor != 4 || clear() != 0)
                throw new Exception("Save As lost the original colors.");
            adapter.HandleRpc("doc.highlightMatches", new Fields { { "matches", ScanPair(adapter) } });
            doc.FullName = "renamed.docx";
            adapter.HandleRpc("doc.highlightMatches", new Fields { { "matches", ScanPair(adapter) }, { "color", "red" } });
            if (doc.Color != 6 || doc.SecondColor != 6 || clear() != 2 || doc.Color != 3 || doc.SecondColor != 4)
                throw new Exception("Highlighting again after Save As lost the original colors.");
        }
        Console.WriteLine("[PASS] Save As preserves original colors and invalidates old hits.");
    }

    private static void CheckHighlightRetry()
    {
        var a = new Document { FullName = "shared.docx" };
        var b = new Document { FullName = "shared.docx" };
        var app = new Application { ActiveDocument = a, Open = new[] { a, b } };
        using (var adapter = new WordSearchAdapter(app))
        {
            var pair = ScanPair(adapter);
            var first = pair[0];
            var second = pair[1];
            var args = new Fields { { "matches", pair } };
            adapter.HandleRpc("doc.highlightMatches", args);
            if (a.Color != 7 || a.SecondColor != 7) throw new Exception("Expected two temporary highlights.");
            a.BusyRead = 2;
            app.ActiveDocument = b;
            app.BusyList = true;
            Scan(adapter);
            app.BusyList = false;
            adapter.HandleRpc("doc.clearTempHighlights", null);
            if (a.Color != 7 || a.SecondColor != 7) throw new Exception("Changed the inactive document.");
            app.ActiveDocument = a;
            ExpectRetry(() => adapter.HandleRpc("doc.clearTempHighlights", null));
            if (a.Color != 7 || a.SecondColor != 4 || !app.ScreenUpdating || !a.TrackRevisions)
                throw new Exception("Partial restore damaged the original colors or host settings.");
            a.BusyRead = -1;
            a.SecondColor = 6; // A subsequent manual edit must survive another clear.
            first["segmentId"] = Scan(adapter)["segmentId"];
            a.BusyWrite = 2;
            ExpectRetry(() => adapter.HandleRpc("doc.highlightMatches", new Fields { { "matches", new[] { first } } }));
            string unchanged = a.Text;
            ExpectRetry(() => Replace(adapter, first));
            a.BusyWrite = -1;
            a.IgnoredWrite = 2;
            ExpectRetry(() => adapter.HandleRpc("doc.clearTempHighlights", null));
            a.IgnoredWrite = -1;
            var result = (Fields)adapter.HandleRpc("doc.clearTempHighlights", null);
            if ((int)result["count"] != 1 || a.Text != unchanged || a.Color != 3 || a.SecondColor != 6 ||
                b.Color != 3 || b.SecondColor != 4 || !app.ScreenUpdating || !a.TrackRevisions)
                throw new Exception("Failed to restore just the outstanding range.");
            second["segmentId"] = first["segmentId"];
            foreach (bool batch in new[] { false, true })
            {
                adapter.HandleRpc("doc.highlightMatches", args);
                a.BusyWrite = 2;
                app.RollBackClear = true;
                int endings = app.Ended;
                if (batch) adapter.HandleRpc("doc.beginUndoGroup", new Fields());
                try
                {
                    if (batch) ExpectRetry(() => Replace(adapter, first));
                    else ExpectRetry(() => adapter.HandleRpc("doc.clearTempHighlights", null));
                }
                finally { if (batch) adapter.HandleRpc("doc.endUndoGroup", null); }
                if (app.Ended != endings + 1 || a.Color != 7 || a.SecondColor != 7)
                    throw new Exception("Expected one rollback of the clear.");
                a.BusyWrite = -1;
                app.RollBackClear = false;
                result = (Fields)adapter.HandleRpc("doc.clearTempHighlights", null);
                if ((int)result["count"] != 2 || a.Text != unchanged || a.Color != 3 || a.SecondColor != 6)
                    throw new Exception("Lost a rolled-back highlight when the undo record ended.");
            }
            a.IgnoredWrite = 5;
            result = (Fields)adapter.HandleRpc("doc.highlightMatches", args);
            a.IgnoredWrite = -1;
            if ((int)result["count"] != 1 || a.Color != 7 || a.SecondColor != 6)
                throw new Exception("Counted an ignored highlight write.");
            a.SecondColor = 5;
            result = (Fields)adapter.HandleRpc("doc.clearTempHighlights", null);
            if ((int)result["count"] != 1 || a.Color != 3 || a.SecondColor != 5)
                throw new Exception("Clear overwrote a range we never highlighted.");

            // Clear must never undo a later permanent annotation, even if both use the same color.
            var permanent = new Fields {
                { "matches", new[] { first, second } },
                { "action", new Fields { { "type", "highlight" }, { "color", "red" } } }
            };
            a.Color = 3;
            a.SecondColor = 4;
            adapter.HandleRpc("doc.highlightMatches", args);
            var stale = new Fields(first);
            stale["segmentId"] = "stale";
            permanent["matches"] = new[] { stale };
            result = (Fields)adapter.HandleRpc("doc.annotateMatches", permanent);
            if ((int)result["skipped"] != 1 || a.Color != 7 || a.SecondColor != 7)
                throw new Exception("Stale annotation cleared temporary colors.");
            permanent["matches"] = new[] { first };
            a.BusyWrite = 2;
            ExpectRetry(() => adapter.HandleRpc("doc.annotateMatches", permanent));
            if (a.Color != 7 || a.SecondColor != 4)
                throw new Exception("Annotated through an incomplete restore.");
            a.BusyWrite = -1;
            result = (Fields)adapter.HandleRpc("doc.annotateMatches", permanent);
            if ((int)result["count"] != 1 || (int)result["skipped"] != 0)
                throw new Exception("Expected one permanent color.");
            result = (Fields)adapter.HandleRpc("doc.clearTempHighlights", null);
            if ((int)result["count"] != 0 || a.Color != 6 || a.SecondColor != 4)
                throw new Exception("Clear removed a permanent annotation.");
            permanent["matches"] = new[] { first, second };
            a.Color = 3;
            a.IgnoredWrite = 2;
            result = (Fields)adapter.HandleRpc("doc.annotateMatches", permanent);
            if ((int)result["count"] != 1 || (int)result["skipped"] != 1 || a.Color != 3 || a.SecondColor != 6)
                throw new Exception("Counted a rejected permanent highlight.");
            a.IgnoredWrite = -1;
            app.RollBackClear = true;
            result = (Fields)adapter.HandleRpc("doc.annotateMatches", permanent);
            app.RollBackClear = false;
            if ((int)result["count"] != 0 || (int)result["skipped"] != 2 || !a.TrackRevisions || !app.ScreenUpdating)
                throw new Exception("Counted a rolled-back permanent highlight or left the host settings changed.");
            a.Color = 3;
            a.SecondColor = 4;
            args["color"] = "red";
            adapter.HandleRpc("doc.highlightMatches", args);
            adapter.HandleRpc("doc.annotateMatches", permanent);
            adapter.HandleRpc("doc.clearTempHighlights", null);
            if (a.Color != 6 || a.SecondColor != 6 || a.Text != unchanged)
                throw new Exception("Lost a permanent color that matched the temporary one.");
        }
        Console.WriteLine("[PASS] Highlight retry after busy read, rejected write, ignored write, partial restore and undo rollback.");
        Console.WriteLine("[PASS] Permanent highlight after temporary color, blocked restore, ignored write and rollback.");
    }

    private static void CheckLockedEdits()
    {
        var doc = new Document { FullName = "controls.docx", Locked = 2 };
        var app = new Application { ActiveDocument = doc, Open = new[] { doc } };
        using (var adapter = new WordSearchAdapter(app))
        {
            var hits = ScanPair(adapter);
            var first = hits[0];
            var marked = (Fields)adapter.HandleRpc("doc.highlightMatches", new Fields { { "matches", hits } });
            if ((int)marked["count"] != 1 || doc.Color != 3 || doc.SecondColor != 7)
                throw new Exception("A temporary highlight touched a locked control.");
            int before = app.Ended;
            adapter.HandleRpc("doc.beginUndoGroup", new Fields());
            try
            {
                var result = (Fields)adapter.HandleRpc("doc.replaceMatches", new Fields { { "replacements", hits } });
                if ((int)result["count"] != 1 || (int)result["skipped"] != 1 || Replace(adapter, first) != 0)
                    throw new Exception("An edit inside a locked control was counted.");
            }
            finally { adapter.HandleRpc("doc.endUndoGroup", null); }
            if (app.Ended != before + 2 || doc.Text != "\U0001F600甲方+乙方。\r" ||
                doc.Color != 3 || doc.SecondColor != 4 ||
                (int)((Fields)adapter.HandleRpc("doc.clearTempHighlights", null))["count"] != 0)
                throw new Exception("The batch must restore before opening a single text undo group.");
            doc.Locked = 3;
            foreach (string type in new[] { "highlight", "bold", "color", "comment" })
            {
                var args = new Fields {
                    { "matches", new[] { first } }, { "action", new Fields { { "type", type }, { "color", "red" } } }
                };
                var result = (Fields)adapter.HandleRpc("doc.annotateMatches", args);
                if ((int)result["count"] != 0 || (int)result["skipped"] != 1 || doc.Color != 3)
                    throw new Exception("Annotation crossed a locked control.");
            }
            if (Replace(adapter, first) != 0) throw new Exception("Replacement crossed a locked control.");
            doc.Locked = -1;
            if (Replace(adapter, first) != 1) throw new Exception("A released control is still blocked.");
        }
        Console.WriteLine("[PASS] Locked and intersecting controls, independent clear and grouped replacements.");
    }

    public static void Run()
    {
        var a = new Document { FullName = "first.docx" };
        var b = new Document { FullName = "second.docx" };
        var app = new Application { ActiveDocument = a, Open = new[] { a, b } };
        using (var adapter = new WordSearchAdapter(app))
        {
            var stale = Scan(adapter);
            a.Text = "\U0001F600甲方+丙方。\r";
            var selection = (Fields)adapter.HandleRpc("doc.selectMatch", stale);
            int count = Replace(adapter, stale);
            if ((bool)selection["ok"] || a.Selected != -1 || app.ScrolledTo != -1 || count != 0 || a.Text != "\U0001F600甲方+丙方。\r")
                throw new Exception("Stale hit targeted another occurrence. Selected=" + a.Selected + " replaced=" + count);

            a.Text = b.Text;
            app.ActiveDocument = b;
            try { adapter.HandleRpc("doc.selectMatch", stale); }
            catch (InvalidOperationException) { }
            if (a.Selected != -1) throw new Exception("Selected a result in the inactive document.");

            var current = Scan(adapter);
            if (Replace(adapter, stale) != 0 || a.Text != b.Text)
                throw new Exception("Reused a result from an earlier scan.");
            var located = (Fields)adapter.HandleRpc("doc.selectMatch", current);
            if (!(bool)located["ok"] || b.Selected != 5 || app.ScrolledTo != 5 ||
                Replace(adapter, current) != 1 || b.Text != "\U0001F600甲方+乙方。\r")
                throw new Exception("Current UTF-16 hit was not selected, scrolled into view and replaced correctly.");

            adapter.HandleRpc("doc.beginUndoGroup", new Fields());
            try
            {
                Scan(adapter);
                app.ActiveDocument = a;
                try { Replace(adapter, Scan(adapter)); }
                catch (InvalidOperationException) { }
                if (a.Text != "\U0001F600甲方+甲方。\r")
                    throw new Exception("A batch wrote into a second active document.");
            }
            finally { adapter.HandleRpc("doc.endUndoGroup", null); }
            if (Replace(adapter, Scan(adapter)) != 1) throw new Exception("Batch document guard was not released.");

            b.FullName = a.FullName;
            adapter.HandleRpc("doc.beginUndoGroup", new Fields());
            app.ActiveDocument = b;
            bool rejected = false;
            try { Scan(adapter); }
            catch (InvalidOperationException) { rejected = true; }
            finally { adapter.HandleRpc("doc.endUndoGroup", null); }
            if (!rejected) throw new Exception("A reopened document was identified only by name.");

            var hit = Scan(adapter);
            hit["matchText"] = hit["oldText"];
            hit["start"] = 2;
            adapter.HandleRpc("doc.highlightMatches", new Fields { { "matches", new[] { hit } } });
            app.ActiveDocument = a;
            Scan(adapter);
            adapter.HandleRpc("doc.clearTempHighlights", null);
            if (b.Color != 7) throw new Exception("Cleared a highlight in an inactive document.");
            app.ActiveDocument = b;
            adapter.HandleRpc("doc.clearTempHighlights", null);
            if (b.Color != 3) throw new Exception("Original highlight was not restored.");
            hit["segmentId"] = Scan(adapter)["segmentId"];
            adapter.HandleRpc("doc.highlightMatches", new Fields { { "matches", new[] { hit } } });
            b.Closed = true;
            app.ActiveDocument = a;
            Scan(adapter);
            b.Closed = false;
            app.ActiveDocument = b;
            adapter.HandleRpc("doc.clearTempHighlights", null);
            if (b.Color != 7) throw new Exception("Retained a closed document's highlight range.");
        }
        Console.WriteLine("[PASS] Offline document switching and stale range checks.");
        CheckManualColors();
        CheckSaveAs();
        CheckHighlightRetry();
        CheckLockedEdits();
        CheckPairedFailures();
    }
}
