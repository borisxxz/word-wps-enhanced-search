(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory(require('./sc-tc.js'));
  } else {
    root.EnhancedSearchFuzzy = factory(root.EnhancedSearchScTc);
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function (ScTc) {
  'use strict';

  var MAX_FUZZY_NEEDLE_LEN = 128;

  function escapeRegExpChar(ch) {
    return ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  }

  function wildcardToRegexSource(query) {
    var out = '';
    for (var i = 0; i < query.length; i++) {
      var ch = query[i];
      if (ch === '\\' && i + 1 < query.length) {
        out += escapeRegExpChar(query[i + 1]);
        i++;
      } else if (ch === '*') {
        // Collapse consecutive '*' to prevent V8 ReDoS
        while (i + 1 < query.length && query[i + 1] === '*') i++;
        out += '.*?';
      } else if (ch === '?') {
        out += '.';
      } else {
        out += escapeRegExpChar(ch);
      }
    }
    return out;
  }

  /**
   * Banded Ukkonen Levenshtein distance over codepoint arrays or strings.
   */
  function levenshteinBounded(a, b, maxDist, prevBuf, currBuf) {
    var la = a.length, lb = b.length;
    if (Math.abs(la - lb) > maxDist) return maxDist + 1;
    var inf = maxDist + 1;
    var prev = prevBuf || new Array(lb + 1);
    var curr = currBuf || new Array(lb + 1);
    var jInit = Math.min(lb, maxDist);
    for (var j = 0; j <= jInit; j++) prev[j] = j;
    for (var j2 = jInit + 1; j2 <= lb; j2++) prev[j2] = inf;

    for (var i = 1; i <= la; i++) {
      var jLo = Math.max(1, i - maxDist);
      var jHi = Math.min(lb, i + maxDist);
      curr[0] = i <= maxDist ? i : inf;
      if (jLo > 1) curr[jLo - 1] = inf;
      var rowMin = curr[0];
      var ca = a[i - 1];
      for (var k = jLo; k <= jHi; k++) {
        var cost = ca === b[k - 1] ? 0 : 1;
        var v = Math.min(prev[k] + 1, curr[k - 1] + 1, prev[k - 1] + cost);
        curr[k] = v;
        if (v < rowMin) rowMin = v;
      }
      if (jHi < lb) curr[jHi + 1] = inf;
      if (rowMin > maxDist) return inf;
      var tmp = prev; prev = curr; curr = tmp;
    }
    return prev[lb];
  }

  function compileFuzzy(query, opts) {
    opts = opts || {};
    var normOpts = {
      ignoreCase: opts.ignoreCase !== undefined ? !!opts.ignoreCase : false,
      ignoreFullHalf: opts.ignoreFullHalf !== undefined ? !!opts.ignoreFullHalf : true,
      ignorePuncSpace: !!opts.ignorePuncSpace,
      scTcEquiv: opts.scTcEquiv !== undefined ? !!opts.scTcEquiv : true
    };
    var hasWildcard = /[*?\\]/.test(query);
    var dist = parseInt(opts.fuzzyDistance, 10) || 0;

    if (hasWildcard || dist <= 0) {
      var normQuery = '';
      var hasUnescapedWc = false;
      for (var qi = 0; qi < query.length; qi++) {
        var c = query[qi];
        if (c === '\\' && qi + 1 < query.length) {
          var nx = query[qi + 1];
          if (nx === '*' || nx === '?' || nx === '\\') {
            normQuery += '\\' + nx;
          } else {
            normQuery += ScTc.normalizeWithMap(nx, normOpts).text;
          }
          qi++;
          continue;
        }
        if (c === '*' || c === '?') {
          hasUnescapedWc = true;
          normQuery += c;
        } else {
          normQuery += ScTc.normalizeWithMap(c, normOpts).text;
        }
      }
      if (!normQuery) return { kind: 'empty', normOpts: normOpts };
      if (hasUnescapedWc) {
        return { kind: 'wildcard', rxSrc: wildcardToRegexSource(normQuery), normOpts: normOpts };
      }
      var exact = normQuery.replace(/\\([*?\\])/g, '$1');
      return exact ? { kind: 'exact', needle: exact, normOpts: normOpts } : { kind: 'empty', normOpts: normOpts };
    }

    var normNeedle = ScTc.normalizeWithMap(query, normOpts);
    var needleChars = normNeedle.chars;
    var maxDist = Math.min(2, Math.max(1, dist));
    if (needleChars.length === 0) return { kind: 'empty', normOpts: normOpts };
    if (needleChars.length <= maxDist || needleChars.length > MAX_FUZZY_NEEDLE_LEN) {
      return { kind: 'exact', needle: normNeedle.text, normOpts: normOpts };
    }

    // Pigeonhole disjoint chunks
    var k = maxDist + 1;
    var step = Math.floor(needleChars.length / k);
    var chunks = [];
    for (var ci = 0; ci < k; ci++) {
      var cs = ci * step;
      var ce = ci + 1 === k ? needleChars.length : (ci + 1) * step;
      if (ce > cs) chunks.push(needleChars.slice(cs, ce));
    }
    return { kind: 'levenshtein', needleChars: needleChars, maxDist: maxDist, chunks: chunks, normOpts: normOpts };
  }

  function matchCompiledFuzzy(compiled, origText) {
    if (!compiled || compiled.kind === 'empty') return [];
    var normHay = ScTc.normalizeWithMap(origText, compiled.normOpts);

    if (compiled.kind === 'exact') {
      var hay = normHay.text;
      var needle = compiled.needle;
      if (!needle || needle.length > hay.length) return [];
      var out = [];
      var idx = 0;
      while (idx <= hay.length - needle.length) {
        var found = hay.indexOf(needle, idx);
        if (found === -1) break;
        var mp = ScTc.mapSpanToOriginal(found, found + needle.length, normHay.map, origText.length);
        out.push({ start: mp.start, end: mp.end, groups: [] });
        idx = found + needle.length;
      }
      return out;
    }

    if (compiled.kind === 'wildcard') {
      var re = new RegExp(compiled.rxSrc, 'g');
      var matches = [];
      var m, guard = 0;
      while ((m = re.exec(normHay.text)) !== null && guard < 10000) {
        guard++;
        if (m[0].length === 0) { re.lastIndex++; continue; }
        var mapped = ScTc.mapSpanToOriginal(m.index, m.index + m[0].length, normHay.map, origText.length);
        matches.push({ start: mapped.start, end: mapped.end, groups: [] });
      }
      return matches;
    }

    // Banded Levenshtein with pigeonhole prefilter over codepoints
    var hayChars = normHay.chars;
    var nLen = compiled.needleChars.length;
    var d = compiled.maxDist;
    var minWin = Math.max(1, nLen - d);
    var maxWin = nLen + d;
    if (hayChars.length < minWin) return [];

    // Map codepoint index -> UTF-16 offset inside normHay.text for mapSpanToOriginal
    var cpToU16 = new Array(hayChars.length + 1);
    var u16acc = 0;
    for (var pi = 0; pi < hayChars.length; pi++) {
      cpToU16[pi] = u16acc;
      u16acc += hayChars[pi].length;
    }
    cpToU16[hayChars.length] = u16acc;

    var candStart = new Uint8Array(hayChars.length);
    var anyHit = false;
    for (var chIdx = 0; chIdx < compiled.chunks.length; chIdx++) {
      var chunk = compiled.chunks[chIdx];
      var cl = chunk.length;
      if (cl === 0 || cl > hayChars.length) continue;
      var c0 = chunk[0];
      for (var pos = 0; pos <= hayChars.length - cl; pos++) {
        if (hayChars[pos] !== c0) continue;
        var eq = true;
        for (var q = 1; q < cl; q++) {
          if (hayChars[pos + q] !== chunk[q]) { eq = false; break; }
        }
        if (eq) {
          anyHit = true;
          var lo = Math.max(0, pos - nLen);
          var hi = Math.min(pos, hayChars.length - minWin);
          for (var s0 = lo; s0 <= hi; s0++) candStart[s0] = 1;
        }
      }
    }
    if (!anyHit) return [];

    var prevBuf = new Array(maxWin + 2);
    var currBuf = new Array(maxWin + 2);
    var candidates = [];
    for (var s = 0; s < hayChars.length; s++) {
      if (!candStart[s]) continue;
      var bestDist = d + 1;
      var bestEnd = -1;
      for (var w = minWin; w <= maxWin; w++) {
        if (s + w > hayChars.length) break;
        var distVal = levenshteinBounded(compiled.needleChars, hayChars.slice(s, s + w), d, prevBuf, currBuf);
        if (distVal < bestDist) {
          bestDist = distVal;
          bestEnd = s + w;
          if (distVal === 0) break;
        }
      }
      if (bestEnd !== -1 && bestDist <= d) {
        candidates.push({ normStart: s, normEnd: bestEnd, dist: bestDist });
      }
    }

    candidates.sort(function (a, b) {
      return a.dist - b.dist || a.normStart - b.normStart || (a.normEnd - a.normStart) - (b.normEnd - b.normStart);
    });
    var occupied = new Uint8Array(hayChars.length);
    var chosen = [];
    for (var ci2 = 0; ci2 < candidates.length; ci2++) {
      var cand = candidates[ci2];
      var overlaps = false;
      for (var oc = cand.normStart; oc < cand.normEnd; oc++) {
        if (occupied[oc]) { overlaps = true; break; }
      }
      if (!overlaps) {
        for (var oc2 = cand.normStart; oc2 < cand.normEnd; oc2++) occupied[oc2] = 1;
        chosen.push(cand);
      }
    }
    chosen.sort(function (a, b) { return a.normStart - b.normStart; });

    var result = [];
    for (var r = 0; r < chosen.length; r++) {
      var mf = ScTc.mapSpanToOriginal(cpToU16[chosen[r].normStart], cpToU16[chosen[r].normEnd], normHay.map, origText.length);
      result.push({ start: mf.start, end: mf.end, groups: [], editDistance: chosen[r].dist });
    }
    return result;
  }

  function matchFuzzyParagraph(query, origText, opts) {
    return matchCompiledFuzzy(compileFuzzy(query, opts), origText);
  }

  return {
    wildcardToRegexSource: wildcardToRegexSource,
    levenshteinBounded: levenshteinBounded,
    compileFuzzy: compileFuzzy,
    matchCompiledFuzzy: matchCompiledFuzzy,
    matchFuzzyParagraph: matchFuzzyParagraph
  };
});
