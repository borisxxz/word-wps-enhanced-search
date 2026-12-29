(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory(
      require('./macros.js'),
      require('./boolean.js'),
      require('./fuzzy.js'),
      require('./format-filter.js'),
      require('./replacer.js')
    );
  } else {
    root.EnhancedSearchEngine = factory(
      root.EnhancedSearchMacros,
      root.EnhancedSearchBoolean,
      root.EnhancedSearchFuzzy,
      root.EnhancedSearchFormatFilter,
      root.EnhancedSearchReplacer
    );
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function (Macros, Bool, Fuzzy, FormatFilter, Replacer) {
  'use strict';

  function clampStart(text, idx) {
    if (idx > 0 && idx < text.length) {
      var c = text.charCodeAt(idx);
      if (c >= 0xDC00 && c <= 0xDFFF) return idx + 1;
    }
    return idx;
  }
  function clampEnd(text, idx) {
    if (idx > 0 && idx < text.length) {
      var prev = text.charCodeAt(idx - 1);
      if (prev >= 0xD800 && prev <= 0xDBFF) return idx - 1;
    }
    return idx;
  }

  function buildSnippet(text, start, end, radius) {
    radius = radius || 24;
    var s0 = clampStart(text, Math.max(0, start - radius));
    var e0 = clampEnd(text, Math.min(text.length, end + radius));
    return {
      before: (s0 > 0 ? '…' : '') + text.slice(s0, start),
      matchText: text.slice(start, end),
      after: text.slice(end, e0) + (e0 < text.length ? '…' : '')
    };
  }

  function splitTopLevelAlternation(pat) {
    var parts = [];
    var start = 0, depth = 0, inClass = false, classFirst = false;
    for (var i = 0; i < pat.length; i++) {
      var ch = pat[i];
      if (ch === '\\') { i++; classFirst = false; continue; }
      if (!inClass) {
        if (ch === '[') { inClass = true; classFirst = true; }
        else if (ch === '(') depth++;
        else if (ch === ')') depth = Math.max(0, depth - 1);
        else if (ch === '|' && depth === 0) {
          parts.push(pat.slice(start, i));
          start = i + 1;
        }
      } else if (ch === '^' && classFirst) {
        // stay classFirst
      } else if (ch === ']' && !classFirst) {
        inClass = false;
      } else {
        classFirst = false;
      }
    }
    parts.push(pat.slice(start));
    return parts;
  }

  function findKOutsideClass(branch) {
    var depth = 0, inClass = false, classFirst = false, found = -1;
    for (var i = 0; i < branch.length; i++) {
      var ch = branch[i];
      if (ch === '\\') {
        if (!inClass && i + 1 < branch.length && branch[i + 1] === 'K') {
          if (depth > 0) throw new Error('\\K cannot appear inside parentheses/groups');
          if (found !== -1) throw new Error('Multiple \\K in the same branch are not supported');
          found = i;
        }
        i++;
        classFirst = false;
        continue;
      }
      if (!inClass) {
        if (ch === '[') { inClass = true; classFirst = true; }
        else if (ch === '(') depth++;
        else if (ch === ')') depth = Math.max(0, depth - 1);
      } else if (ch === '^' && classFirst) {
      } else if (ch === ']' && !classFirst) {
        inClass = false;
      } else {
        classFirst = false;
      }
    }
    return found;
  }

  function countCapturingGroups(seg) {
    var count = 0, inClass = false, classFirst = false;
    for (var i = 0; i < seg.length; i++) {
      var ch = seg[i];
      if (ch === '\\') { i++; classFirst = false; continue; }
      if (!inClass) {
        if (ch === '[') { inClass = true; classFirst = true; }
        else if (ch === '(') {
          var nonCap = seg[i + 1] === '?' && !(seg[i + 2] === '<' && seg[i + 3] !== '=' && seg[i + 3] !== '!');
          if (!nonCap) count++;
        }
      } else if (ch === '^' && classFirst) {
      } else if (ch === ']' && !classFirst) {
        inClass = false;
      } else {
        classFirst = false;
      }
    }
    return count;
  }

  function shiftNumericBackrefs(suffix, thresholdExclusive) {
    var out = '', inClass = false, classFirst = false;
    for (var i = 0; i < suffix.length; i++) {
      var ch = suffix[i];
      if (ch === '\\') {
        if (!inClass && i + 1 < suffix.length && /[1-9]/.test(suffix[i + 1])) {
          var dEnd = i + 1;
          while (dEnd < suffix.length && /\d/.test(suffix[dEnd])) dEnd++;
          var num = parseInt(suffix.slice(i + 1, dEnd), 10);
          if (num > thresholdExclusive) {
            out += '\\' + (num + 1);
            i = dEnd - 1;
            classFirst = false;
            continue;
          }
        }
        out += suffix.slice(i, i + 2);
        i++;
        classFirst = false;
        continue;
      }
      if (!inClass && ch === '[') { inClass = true; classFirst = true; }
      else if (inClass) {
        if (ch === '^' && classFirst) {}
        else if (ch === ']' && !classFirst) inClass = false;
        else classFirst = false;
      }
      out += ch;
    }
    return out;
  }

  function compileRegexWithK(pattern, flags) {
    var expanded = Macros.expandMacros(pattern);
    var safeFlags = (flags || '').replace(/[^imsu]/g, '') + 'g';
    var branches = splitTopLevelAlternation(expanded);
    var branchK = [];
    var anyK = false;
    for (var bi = 0; bi < branches.length; bi++) {
      var ki = findKOutsideClass(branches[bi]);
      if (ki !== -1) anyK = true;
      branchK.push(ki);
    }

    if (!anyK) {
      return { regex: new RegExp(expanded, safeFlags), hasK: false, expanded: expanded };
    }

    var rebuilt = [];
    var kGroupIndices = Object.create(null);
    var kGroupNames = [];
    var priorGroups = 0;
    for (var j = 0; j < branches.length; j++) {
      var b = branches[j];
      var pos = branchK[j];
      if (pos !== -1) {
        var prefix = b.slice(0, pos);
        var suffix = b.slice(pos + 2);
        var prefixGroups = countCapturingGroups(prefix);
        var shifted = shiftNumericBackrefs(suffix, priorGroups + prefixGroups);
        var gname = '__es_k_' + j;
        var kIdx = priorGroups + prefixGroups + 1;
        kGroupIndices[kIdx] = true;
        kGroupNames.push(gname);
        rebuilt.push('(?:' + prefix + ')(?<' + gname + '>' + shifted + ')');
        priorGroups += prefixGroups + 1 + countCapturingGroups(suffix);
      } else {
        rebuilt.push(b);
        priorGroups += countCapturingGroups(b);
      }
    }
    var combined = '(?:' + rebuilt.join('|') + ')';
    try {
      return { regex: new RegExp(combined, safeFlags + 'd'), hasK: true, hasIndices: true, kGroupIndices: kGroupIndices, kGroupNames: kGroupNames, expanded: expanded };
    } catch (e) {
      return { regex: new RegExp(combined, safeFlags), hasK: true, hasIndices: false, kGroupIndices: kGroupIndices, kGroupNames: kGroupNames, expanded: expanded };
    }
  }

  function validateQuery(options) {
    options = options || {};
    var mode = options.mode || 'regex';
    var query = options.query || '';
    if (mode === 'formatOnly' || !query.trim()) return { valid: true, error: '', expanded: '' };
    try {
      if (mode === 'regex') {
        var flags = (options.ignoreCase ? 'i' : '') + (options.multiline !== false ? 'm' : '') + (options.dotAll ? 's' : '');
        var c = compileRegexWithK(query, flags);
        return { valid: true, error: '', expanded: c.expanded };
      }
      if (mode === 'boolean') {
        Bool.parseBooleanQuery(query);
        return { valid: true, error: '', expanded: '' };
      }
      if (mode === 'fuzzy') {
        Fuzzy.compileFuzzy(query, options);
        return { valid: true, error: '', expanded: '' };
      }
      return { valid: true, error: '', expanded: '' };
    } catch (e) {
      return { valid: false, error: (e && e.message) || String(e), expanded: Macros.expandMacros(query) };
    }
  }

  function matchRegexParagraph(compiled, text) {
    var spans = [];
    var re = new RegExp(compiled.regex.source, compiled.regex.flags);
    var m;
    var guard = 0;
    while ((m = re.exec(text)) !== null && guard < 20000) {
      guard++;
      if (m[0].length === 0) {
        var c0 = text.charCodeAt(re.lastIndex);
        re.lastIndex += (c0 >= 0xD800 && c0 <= 0xDBFF) ? 2 : 1;
        continue;
      }
      if (compiled.hasK) {
        var activeName = null;
        if (m.groups) {
          for (var kn = 0; kn < compiled.kGroupNames.length; kn++) {
            var name = compiled.kGroupNames[kn];
            if (m.groups[name] !== undefined) { activeName = name; break; }
          }
        }
        var bStart = m.index;
        var bEnd = m.index + m[0].length;
        if (activeName) {
          var body = m.groups[activeName];
          if (compiled.hasIndices && m.indices && m.indices.groups && m.indices.groups[activeName]) {
            bStart = m.indices.groups[activeName][0];
            bEnd = m.indices.groups[activeName][1];
          } else {
            bStart = m.index + m[0].length - body.length;
          }
        }
        if (bEnd > bStart) {
          var grps = [];
          for (var gi = 1; gi < m.length; gi++) {
            if (compiled.kGroupIndices && compiled.kGroupIndices[gi]) continue;
            grps.push(m[gi]);
          }
          spans.push({ start: bStart, end: bEnd, groups: grps });
        }
      } else {
        spans.push({
          start: m.index,
          end: m.index + m[0].length,
          groups: m.slice(1)
        });
      }
    }
    return spans;
  }

  function runSearch(segments, options) {
    options = options || {};
    var mode = options.mode || 'regex';
    var query = options.query || '';
    var formatFilter = options.formatFilter || null;
    var results = [];
    var deadline = Date.now() + 5000;

    var compiledRegex = null;
    var boolAst = null;
    var compiledFuzzy = null;

    if (mode === 'regex') {
      if (!query && !FormatFilter.hasActiveFormatFilter(formatFilter)) {
        return { matches: [], totalSegments: segments.length };
      }
      if (query) {
        var flags = '';
        if (options.ignoreCase) flags += 'i';
        if (options.multiline !== false) flags += 'm';
        if (options.dotAll) flags += 's';
        compiledRegex = compileRegexWithK(query, flags);
      }
    } else if (mode === 'boolean') {
      if (!query.trim()) return { matches: [], totalSegments: segments.length };
      boolAst = Bool.parseBooleanQuery(query);
    } else if (mode === 'fuzzy') {
      if (!query.trim()) return { matches: [], totalSegments: segments.length };
      compiledFuzzy = Fuzzy.compileFuzzy(query, options);
    }

    for (var s = 0; s < segments.length; s++) {
      if (s > 0 && (s & 63) === 0 && Date.now() > deadline) {
        throw new Error('搜索超时（>5秒），请简化正则表达式或缩小范围 / Search timed out');
      }
      var seg = segments[s];
      var text = seg.text || '';
      if (!text) continue;

      var rawSpans = [];
      if (mode === 'formatOnly' || (!query && FormatFilter.hasActiveFormatFilter(formatFilter))) {
        var styleOk = !(formatFilter && formatFilter.styleName && String(formatFilter.styleName).trim()) ||
          String(seg.styleName || '').toLowerCase().indexOf(String(formatFilter.styleName).trim().toLowerCase()) !== -1;
        if (styleOk) {
          var runs = seg.runs || [];
          for (var ri = 0; ri < runs.length; ri++) {
            var r = runs[ri];
            if (r.end > r.start && FormatFilter.runMatchesFilter(r, formatFilter)) {
              if (rawSpans.length > 0 && r.start <= rawSpans[rawSpans.length - 1].end) {
                rawSpans[rawSpans.length - 1].end = Math.max(rawSpans[rawSpans.length - 1].end, r.end);
              } else {
                rawSpans.push({ start: r.start, end: r.end, groups: [] });
              }
            }
          }
        }
      } else if (mode === 'regex') {
        rawSpans = matchRegexParagraph(compiledRegex, text);
      } else if (mode === 'boolean') {
        rawSpans = Bool.matchBooleanParagraph(boolAst, text, options);
      } else if (mode === 'fuzzy') {
        rawSpans = Fuzzy.matchCompiledFuzzy(compiledFuzzy, text);
      }

      for (var k = 0; k < rawSpans.length; k++) {
        var sp = rawSpans[k];
        if (sp.end <= sp.start) continue;
        if (mode !== 'formatOnly' && !FormatFilter.matchSatisfiesFormat(seg, sp.start, sp.end, formatFilter)) continue;

        var snip = buildSnippet(text, sp.start, sp.end, 26);
        results.push({
          matchId: seg.id + ':' + sp.start + ':' + sp.end + ':' + results.length,
          segmentId: seg.id,
          storyType: seg.storyType || 'body',
          locationLabel: seg.locationLabel || seg.id,
          page: seg.page || 1,
          styleName: seg.styleName || '',
          start: sp.start,
          end: sp.end,
          length: sp.end - sp.start,
          matchText: snip.matchText,
          before: snip.before,
          after: snip.after,
          groups: sp.groups || []
        });
      }
    }

    return { matches: results, totalSegments: segments.length };
  }

  function previewBatchRules(segments, rules) {
    var working = segments.map(function (seg) {
      return Object.assign({}, seg, { text: seg.text || '' });
    });
    var segMap = Object.create(null);
    for (var i = 0; i < working.length; i++) segMap[working[i].id] = working[i];
    var summary = [];
    for (var r = 0; r < rules.length; r++) {
      var rule = rules[r];
      if (rule.enabled === false || !rule.query) {
        summary.push({ index: r, query: rule.query || '', replace: rule.replace || '', count: 0, samples: [] });
        continue;
      }
      var res = runSearch(working, {
        mode: rule.mode || 'regex',
        query: rule.query,
        ignoreCase: !!rule.ignoreCase,
        ignoreFullHalf: !!rule.ignoreFullHalf,
        ignorePuncSpace: !!rule.ignorePuncSpace,
        scTcEquiv: !!rule.scTcEquiv
      });
      var samples = [];
      for (var si = 0; si < Math.min(res.matches.length, 30); si++) {
        var sm = res.matches[si];
        samples.push({
          segmentId: sm.segmentId,
          locationLabel: sm.locationLabel,
          start: sm.start,
          length: sm.length,
          before: sm.before || '',
          matchText: sm.matchText,
          newText: Replacer.renderReplacement(rule.replace || '', sm, si),
          after: sm.after || ''
        });
      }
      var plan = Replacer.buildReplacePlan(res.matches, rule.replace || '');
      for (var p = 0; p < plan.length; p++) {
        var item = plan[p];
        var target = segMap[item.segmentId];
        if (target) {
          target.text = target.text.slice(0, item.start) + item.newText + target.text.slice(item.end);
        }
      }
      summary.push({ index: r, query: rule.query, replace: rule.replace || '', count: plan.length, samples: samples });
    }
    return { summary: summary, segments: working };
  }

  function exportMatches(matches, format, opts) {
    opts = opts || {};
    var list = matches || [];
    if (opts.dedupe) {
      var seen = Object.create(null);
      list = list.filter(function (m) {
        if (seen[m.matchText]) return false;
        seen[m.matchText] = true;
        return true;
      });
    }
    if (format === 'csv') {
      var csvEsc = function (v) {
        var s = String(v === undefined || v === null ? '' : v);
        if (/^\s*[=+\-@]/.test(s)) s = "'" + s;
        return '"' + s.replace(/"/g, '""') + '"';
      };
      var rows = ['Location,Page,Match,Context'];
      for (var i = 0; i < list.length; i++) {
        var m = list[i];
        rows.push([
          csvEsc(m.locationLabel),
          csvEsc(m.page),
          csvEsc(m.matchText),
          csvEsc((m.before || '') + (m.matchText || '') + (m.after || ''))
        ].join(','));
      }
      return rows.join('\r\n');
    }
    return list.map(function (m) {
      if (opts.withLocation) return '[' + m.locationLabel + ' P' + m.page + '] ' + m.matchText;
      return m.matchText;
    }).join('\r\n');
  }

  return {
    compileRegexWithK: compileRegexWithK,
    validateQuery: validateQuery,
    runSearch: runSearch,
    buildReplacePlan: Replacer.buildReplacePlan,
    previewBatchRules: previewBatchRules,
    exportMatches: exportMatches
  };
});
