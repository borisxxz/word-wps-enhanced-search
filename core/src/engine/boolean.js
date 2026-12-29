(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory(require('./sc-tc.js'));
  } else {
    root.EnhancedSearchBoolean = factory(root.EnhancedSearchScTc);
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function (ScTc) {
  'use strict';

  function closeQuoteFor(ch) {
    if (ch === '“') return '”';
    if (ch === '‘') return '’';
    return ch;
  }

  function tokenize(input) {
    var tokens = [];
    var i = 0;
    var n = input.length;

    while (i < n) {
      if (/\s/.test(input[i])) { i++; continue; }
      var ch = input[i];
      if (ch === '(' || ch === '（') { tokens.push({ type: 'LPAREN' }); i++; continue; }
      if (ch === ')' || ch === '）') { tokens.push({ type: 'RPAREN' }); i++; continue; }
      if (ch === '&') {
        if (input[i + 1] === '&') i++;
        tokens.push({ type: 'AND' }); i++; continue;
      }
      if (ch === '|') {
        if (input[i + 1] === '|') i++;
        tokens.push({ type: 'OR' }); i++; continue;
      }
      if (ch === '!') { tokens.push({ type: 'NOT' }); i++; continue; }
      if (ch === '"' || ch === "'" || ch === '“' || ch === '‘') {
        var closeQ = closeQuoteFor(ch);
        i++;
        var buf = '';
        var closed = false;
        while (i < n) {
          if (input[i] === closeQ) { i++; closed = true; break; }
          if (input[i] === '\\' && i + 1 < n) { buf += input[i + 1]; i += 2; }
          else { buf += input[i]; i++; }
        }
        if (!closed) throw new Error('Unclosed quoted phrase in boolean query');
        if (!buf.trim()) throw new Error('Empty quoted term in boolean query');
        tokens.push({ type: 'TERM', value: buf, quoted: true });
        continue;
      }
      if (ch === '-' && i + 1 < n && !/\s/.test(input[i + 1])) {
        tokens.push({ type: 'NOT' });
        i++;
        continue;
      }

      var start = i;
      while (i < n && !/[\s()（）&|!"'“”‘’]/.test(input[i])) i++;
      var word = input.slice(start, i);
      var upper = word.toUpperCase();

      if (upper === 'AND' || word === '且') {
        tokens.push({ type: 'AND' });
      } else if (upper === 'OR' || word === '或') {
        tokens.push({ type: 'OR' });
      } else if (upper === 'NOT' || word === '非') {
        tokens.push({ type: 'NOT' });
      } else if (/^NEAR(?:\/(\d+))?$/i.test(word)) {
        var nm = word.match(/^NEAR(?:\/(\d+))?$/i);
        var dist = nm && nm[1] ? Math.min(2000, parseInt(nm[1], 10)) : 15;
        tokens.push({ type: 'NEAR', distance: Math.max(0, dist) });
      } else {
        tokens.push({ type: 'TERM', value: word, quoted: false });
      }
    }

    var normalized = [];
    for (var t = 0; t < tokens.length; t++) {
      var cur = tokens[t];
      if (normalized.length > 0) {
        var prev = normalized[normalized.length - 1];
        var prevEndsExpr = prev.type === 'TERM' || prev.type === 'RPAREN';
        var curStartsExpr = cur.type === 'TERM' || cur.type === 'LPAREN' || cur.type === 'NOT';
        if (prevEndsExpr && curStartsExpr) {
          normalized.push({ type: 'AND' });
        }
      }
      normalized.push(cur);
    }
    return normalized;
  }

  function parseBooleanQuery(query) {
    var tokens = tokenize(query || '');
    if (tokens.length === 0) throw new Error('Empty boolean query');
    var pos = 0;
    function peek() { return tokens[pos] || null; }
    function consume() { return tokens[pos++]; }

    function parseOr() {
      var left = parseAnd();
      while (peek() && peek().type === 'OR') {
        consume();
        left = { type: 'OR', left: left, right: parseAnd() };
      }
      return left;
    }
    function parseAnd() {
      var left = parseNot();
      while (peek() && peek().type === 'AND') {
        consume();
        left = { type: 'AND', left: left, right: parseNot() };
      }
      return left;
    }
    function parseNot() {
      if (peek() && peek().type === 'NOT') {
        consume();
        return { type: 'NOT', operand: parseNot() };
      }
      return parseNear();
    }
    function parseNear() {
      var left = parsePrimary();
      while (peek() && peek().type === 'NEAR') {
        var tok = consume();
        left = { type: 'NEAR', distance: tok.distance, left: left, right: parsePrimary() };
      }
      return left;
    }
    function parsePrimary() {
      var tok = peek();
      if (!tok) throw new Error('Unexpected end of boolean query');
      if (tok.type === 'LPAREN') {
        consume();
        var expr = parseOr();
        if (!peek() || peek().type !== 'RPAREN') throw new Error('Missing closing parenthesis ")"');
        consume();
        return expr;
      }
      if (tok.type === 'TERM') {
        consume();
        return tok;
      }
      throw new Error('Unexpected token: ' + tok.type);
    }

    var ast = parseOr();
    if (pos < tokens.length) throw new Error('Unexpected trailing token: ' + tokens[pos].type);
    return ast;
  }

  function findAllTermSpans(origText, normObj, termValue, normOpts, allowOverlap) {
    var needleNorm = ScTc.normalizeWithMap(termValue, normOpts).text;
    if (!needleNorm) return [];
    var hay = normObj.text;
    var spans = [];
    var idx = 0;
    while (idx <= hay.length - needleNorm.length) {
      var found = hay.indexOf(needleNorm, idx);
      if (found === -1) break;
      var mapped = ScTc.mapSpanToOriginal(found, found + needleNorm.length, normObj.map, origText.length);
      spans.push({
        start: mapped.start,
        end: mapped.end,
        normStart: found,
        normEnd: found + needleNorm.length,
        term: termValue
      });
      idx = found + (allowOverlap ? 1 : Math.max(1, needleNorm.length));
    }
    return spans;
  }

  function evaluateNode(node, origText, normObj, normOpts, inNear) {
    switch (node.type) {
      case 'TERM': {
        var spans = findAllTermSpans(origText, normObj, node.value, normOpts, inNear);
        return { matched: spans.length > 0, spans: spans };
      }
      case 'NOT': {
        var inner = evaluateNode(node.operand, origText, normObj, normOpts, false);
        return { matched: !inner.matched, spans: [] };
      }
      case 'AND': {
        var lA = evaluateNode(node.left, origText, normObj, normOpts, inNear);
        if (!lA.matched) return { matched: false, spans: [] };
        var rA = evaluateNode(node.right, origText, normObj, normOpts, inNear);
        if (!rA.matched) return { matched: false, spans: [] };
        return { matched: true, spans: lA.spans.concat(rA.spans) };
      }
      case 'OR': {
        var lO = evaluateNode(node.left, origText, normObj, normOpts, inNear);
        var rO = evaluateNode(node.right, origText, normObj, normOpts, inNear);
        if (!lO.matched && !rO.matched) return { matched: false, spans: [] };
        return { matched: true, spans: (lO.matched ? lO.spans : []).concat(rO.matched ? rO.spans : []) };
      }
      case 'NEAR': {
        var lN = evaluateNode(node.left, origText, normObj, normOpts, true);
        if (!lN.matched) return { matched: false, spans: [] };
        var rN = evaluateNode(node.right, origText, normObj, normOpts, true);
        if (!rN.matched) return { matched: false, spans: [] };

        var lhs = lN.spans.slice().sort(function (a, b) { return a.normStart - b.normStart || a.normEnd - b.normEnd; });
        var rhs = rN.spans.slice().sort(function (a, b) { return a.normStart - b.normStart || a.normEnd - b.normEnd; });
        var nearSpans = [];
        var jStart = 0;
        for (var i = 0; i < lhs.length; i++) {
          var a = lhs[i];
          while (jStart < rhs.length && rhs[jStart].normEnd + node.distance < a.normStart) jStart++;
          for (var j = jStart; j < rhs.length; j++) {
            var b = rhs[j];
            if (b.normStart > a.normEnd + node.distance) break;
            // Reject overlapping/self-matching spans (e.g. `foo NEAR/5 foo`)
            if (a.normEnd > b.normStart && b.normEnd > a.normStart) continue;
            var gap = a.normEnd <= b.normStart ? b.normStart - a.normEnd : a.normStart - b.normEnd;
            if (gap <= node.distance) {
              nearSpans.push({
                start: Math.min(a.start, b.start),
                end: Math.max(a.end, b.end),
                normStart: Math.min(a.normStart, b.normStart),
                normEnd: Math.max(a.normEnd, b.normEnd)
              });
            }
          }
        }
        return { matched: nearSpans.length > 0, spans: nearSpans };
      }
      default:
        return { matched: false, spans: [] };
    }
  }

  function dedupeSpans(spans) {
    spans.sort(function (a, b) { return a.start - b.start || b.end - a.end; });
    var out = [];
    for (var i = 0; i < spans.length; i++) {
      var s = spans[i];
      // Drop overlapping spans so back-to-front Replace All never corrupts neighboring text
      if (out.length > 0 && s.start < out[out.length - 1].end) continue;
      out.push({ start: s.start, end: s.end, groups: [] });
    }
    return out;
  }

  function clampUtf16Boundary(text, maxIdx) {
    var e = Math.min(text.length, maxIdx);
    if (e > 0 && e < text.length) {
      var prev = text.charCodeAt(e - 1);
      if (prev >= 0xD800 && prev <= 0xDBFF) e -= 1;
    }
    return e;
  }

  function matchBooleanParagraph(ast, origText, opts) {
    var normOpts = {
      ignoreCase: opts && opts.ignoreCase !== undefined ? !!opts.ignoreCase : false,
      ignoreFullHalf: opts && opts.ignoreFullHalf !== undefined ? !!opts.ignoreFullHalf : true,
      ignorePuncSpace: !!(opts && opts.ignorePuncSpace),
      scTcEquiv: opts && opts.scTcEquiv !== undefined ? !!opts.scTcEquiv : true
    };
    var normObj = ScTc.normalizeWithMap(origText, normOpts);
    var res = evaluateNode(ast, origText, normObj, normOpts, false);
    if (!res.matched) return [];
    if (res.spans.length === 0) {
      var end = clampUtf16Boundary(origText, 40);
      return end > 0 ? [{ start: 0, end: end, groups: [] }] : [];
    }
    return dedupeSpans(res.spans);
  }

  return {
    tokenize: tokenize,
    parseBooleanQuery: parseBooleanQuery,
    matchBooleanParagraph: matchBooleanParagraph
  };
});
