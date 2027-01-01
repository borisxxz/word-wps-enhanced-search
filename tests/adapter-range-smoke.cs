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

    public sealed class Document
    {
        public string FullName;
        public string Text = "\U0001F600甲方+甲方。\r";
        public int Selected = -1;
        public int Color = 3;
        public int SecondColor = 4;
        public int BusyRead = -1, BusyWrite = -1, IgnoredWrite = -1;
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
        public int End;
        public TextRange(Document doc, int start, int end) { this.doc = doc; Find = new Search(this); SetRange(start, end); }
        public TextRange Duplicate { get { return new TextRange(doc, Start, End); } }
        public void SetRange(int start, int end) { Start = start; End = end; }
        public void Select() { doc.Selected = Start; }
        public int HighlightColorIndex
        {
            get { return Start == 5 ? doc.SecondColor : doc.Color; }
            set {
                if (doc.BusyWrite == Start) throw new System.Runtime.InteropServices.COMException("Busy", unchecked((int)0x80010001));
                if (doc.IgnoredWrite == Start) return;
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

    private static void CheckHighlightRetry()
    {
        var a = new Document { FullName = "shared.docx" };
        var b = new Document { FullName = "shared.docx" };
        var app = new Application { ActiveDocument = a, Open = new[] { a, b } };
        using (var adapter = new WordSearchAdapter(app))
        {
            Fields second = Scan(adapter);
            second["matchText"] = "甲方";
            var first = new Fields(second);
            first["start"] = 2;
            first["end"] = 4;
            var args = new Fields { { "matches", new[] { first, second } } };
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
        }
        Console.WriteLine("[PASS] Highlight retry after busy read, rejected write, ignored write, partial restore and undo rollback.");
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
        CheckHighlightRetry();
    }
}
