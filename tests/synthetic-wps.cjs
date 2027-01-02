'use strict';

// Self-contained so Playwright can also install this JSAPI fixture before the pane loads.
module.exports = function installSyntheticWps(extraStoryLength = 0) {
  function makeDocument(name, origin = 0) {
    const doc = { Name: name, text: '😀甲方+甲方。\r', selected: [], writes: [] };
    const colors = new Map();
    const lockedControl = { LockContents: true };
    const controls = included => ({ Count: included ? 1 : 0, Item: () => included ? lockedControl : null });
    Object.defineProperty(doc, 'ContentControls', { get: () => controls(doc.locked != null) });
    const visibleStart = origin + extraStoryLength;
    function range(start = origin, end) {
      return {
        get Start() {
          if (doc.closed) throw new Error('Document closed');
          if (doc.busyRead === start) throw new Error('Host busy');
          return start;
        },
        // Like WPS, a duplicate of the whole paragraph follows its changing end.
        // A range explicitly clipped to a hit or selection keeps its own bounds.
        get End() { return end === undefined ? visibleStart + doc.text.length : end; },
        set End(value) { end = value; },
        get StoryType() { return doc.storyType || 1; },
        get ParentContentControl() { return this.Start === doc.locked ? lockedControl : null; },
        get ContentControls() { return controls(this.Start < doc.locked && this.End > doc.locked); },
        get HighlightColorIndex() {
          const color = colors.get(this.Start) ?? 3;
          for (let i = this.Start + 1; i < this.End; i++) if ((colors.get(i) ?? 3) !== color) return 9999999;
          return color;
        },
        set HighlightColorIndex(value) {
          if (doc.busyWrite === start) throw new Error('Write rejected');
          if (doc.ignoredWrite === start) return;
          for (let i = this.Start; i < this.End; i++) colors.set(i, value);
        },
        get Duplicate() { return range(this.Start, end); },
        get Text() {
          if (doc.blockedStart === this.Start) throw new Error('Range unavailable');
          return doc.text.slice(Math.max(0, this.Start - visibleStart), Math.max(0, this.End - visibleStart));
        },
        set Text(value) {
          const pos = this.Start - visibleStart;
          doc.writes.push(pos);
          doc.text = doc.text.slice(0, pos) + value + doc.text.slice(this.End - visibleStart);
        },
        SetRange(s, e) { start = s; this.End = e; },
        Select() { doc.selected.push(this.Start); }
      };
    }
    doc.Range = range;
    doc.Paragraphs = { Count: 1, Item: () => ({ Range: range() }) };
    return doc;
  }

  const first = makeDocument('first.docx');
  const second = makeDocument('second.docx');
  const open = () => [first, second].filter(doc => !doc.closed);
  const app = globalThis.Application = {
    ActiveDocument: first,
    Documents: { get Count() { return open().length; }, Item: i => open()[i - 1] },
    ActiveWindow: { ActivePane: { View: {} }, ScrollIntoView() {} }
  };
  return { first, second, app, makeDocument };
};
