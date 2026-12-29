(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory(require('./sc-tc.js'));
  } else {
    root.EnhancedSearchReplacer = factory(root.EnhancedSearchScTc);
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function (ScTc) {
  'use strict';

  var CN_DIGITS = {
    '零': 0, '〇': 0, '一': 1, '壹': 1, '二': 2, '两': 2, '兩': 2, '贰': 2, '貳': 2,
    '三': 3, '叁': 3, '參': 3, '四': 4, '肆': 4, '五': 5, '伍': 5,
    '六': 6, '陆': 6, '陸': 6, '七': 7, '柒': 7, '八': 8, '捌': 8, '九': 9, '玖': 9
  };
  var CN_UNITS = {
    '十': 10, '拾': 10, '百': 100, '佰': 100, '千': 1000, '仟': 1000,
    '万': 10000, '萬': 10000, '亿': 100000000, '億': 100000000
  };
  var TEN_IMPLICIT_PREV = { '零': 1, '〇': 1, '百': 1, '佰': 1, '千': 1, '仟': 1, '万': 1, '萬': 1, '亿': 1, '億': 1 };

  function chineseNumToArabic(str) {
    if (!str) return str;
    return str.replace(/[零〇一壹二两兩贰貳三叁參四肆五伍六陆陸七柒八捌九玖十拾百佰千仟万萬亿億]+/g, function (token) {
      var allDigits = true;
      for (var k = 0; k < token.length; k++) {
        if (CN_DIGITS[token[k]] === undefined) { allDigits = false; break; }
      }
      if (allDigits) {
        var digits = '';
        for (var k2 = 0; k2 < token.length; k2++) digits += String(CN_DIGITS[token[k2]]);
        return digits;
      }
      var total = 0, section = 0, number = 0, hasDigit = false;
      for (var i = 0; i < token.length; i++) {
        var ch = token[i];
        if (CN_DIGITS[ch] !== undefined) {
          number = CN_DIGITS[ch];
          hasDigit = true;
        } else if (CN_UNITS[ch] !== undefined) {
          var unit = CN_UNITS[ch];
          if (unit >= 10000) {
            var secVal = section + number;
            var base = (secVal === 0 && !hasDigit) ? 1 : secVal;
            if (unit === 100000000) total = (total + base) * unit;
            else total += base * unit;
            section = 0;
          } else {
            if (number === 0 && unit === 10 && (i === 0 || TEN_IMPLICIT_PREV[token[i - 1]])) {
              number = 1;
            } else if (!hasDigit && i === 0) {
              number = 1;
            }
            section += number * unit;
          }
          number = 0;
          hasDigit = false;
        }
      }
      return String(total + section + number);
    });
  }

  function toTitleCase(s) {
    var out = '';
    var capNext = true;
    var str = String(s || '');
    for (var i = 0; i < str.length; i++) {
      var ch = str[i];
      if (/[a-zA-Z]/.test(ch)) {
        out += capNext ? ch.toUpperCase() : ch.toLowerCase();
        capNext = false;
      } else {
        capNext = !/[a-zA-Z0-9]/.test(ch);
        out += ch;
      }
    }
    return out;
  }

  function unescapeTemplateSinglePass(template) {
    var out = '';
    var s = String(template);
    for (var i = 0; i < s.length; i++) {
      if (s[i] === '\\' && i + 1 < s.length) {
        var nx = s[i + 1];
        if (nx === 't') { out += '\t'; i++; continue; }
        if (nx === 'n') { out += '\n'; i++; continue; }
        if (nx === 'r') { out += '\r'; i++; continue; }
        if (nx === '\\') { out += '\\'; i++; continue; }
      }
      out += s[i];
    }
    return out;
  }

  function renderReplacement(template, match, index0) {
    if (template === null || template === undefined) return '';
    var tpl = unescapeTemplateSinglePass(template);

    function getGroup(n) {
      if (n === 0) return match.matchText || '';
      var g = match.groups || [];
      return g[n - 1] !== undefined ? g[n - 1] : '';
    }

    var out = '';
    var i = 0;
    while (i < tpl.length) {
      if (tpl[i] !== '$') {
        out += tpl[i++];
        continue;
      }
      var rest = tpl.slice(i);
      if (rest.startsWith('$$')) { out += '$'; i += 2; continue; }
      if (rest.startsWith('$&')) { out += getGroup(0); i += 2; continue; }

      var braceM = rest.match(/^\$\{(\d+)\}/);
      if (braceM) {
        out += getGroup(parseInt(braceM[1], 10));
        i += braceM[0].length;
        continue;
      }

      var fnM = rest.match(/^\$(h|f|y2z|z2y|c2n)\((\d+)\)/);
      if (fnM) {
        var val = getGroup(parseInt(fnM[2], 10));
        if (fnM[1] === 'h') out += ScTc.toHalfWidth(val);
        else if (fnM[1] === 'f') out += ScTc.toFullWidth(val);
        else if (fnM[1] === 'y2z') out += ScTc.enToCnPunc(val);
        else if (fnM[1] === 'z2y') out += ScTc.cnToEnPunc(val);
        else if (fnM[1] === 'c2n') out += chineseNumToArabic(val);
        i += fnM[0].length;
        continue;
      }

      var seqM = rest.match(/^\$i(?:\((-?\d+)(?:,\s*(-?\d+))?\))?/);
      if (seqM) {
        var startNum = seqM[1] !== undefined ? parseInt(seqM[1], 10) : 1;
        var stepNum = seqM[2] !== undefined ? parseInt(seqM[2], 10) : 1;
        out += String(startNum + index0 * stepNum);
        i += seqM[0].length;
        continue;
      }

      var caseM = rest.match(/^\$([ULT])(\d+)/);
      if (caseM) {
        var gv = getGroup(parseInt(caseM[2], 10));
        if (caseM[1] === 'U') out += gv.toUpperCase();
        else if (caseM[1] === 'L') out += gv.toLowerCase();
        else out += toTitleCase(gv);
        i += caseM[0].length;
        continue;
      }

      var grp2 = rest.match(/^\$(\d{2})/);
      if (grp2 && parseInt(grp2[1], 10) <= (match.groups || []).length) {
        out += getGroup(parseInt(grp2[1], 10));
        i += 3;
        continue;
      }
      var grpM = rest.match(/^\$(\d)/);
      if (grpM) {
        out += getGroup(parseInt(grpM[1], 10));
        i += grpM[0].length;
        continue;
      }

      out += '$';
      i++;
    }
    return out;
  }

  function buildReplacePlan(matches, template) {
    var items = [];
    for (var i = 0; i < matches.length; i++) {
      var m = matches[i];
      items.push({
        segmentId: m.segmentId,
        start: m.start,
        end: m.end,
        oldText: m.matchText,
        newText: renderReplacement(template, m, i)
      });
    }
    items.sort(function (a, b) {
      if (a.segmentId === b.segmentId) return b.start - a.start;
      return a.segmentId < b.segmentId ? -1 : 1;
    });
    return items;
  }

  function parseBatchRulesText(raw) {
    var rules = [];
    var lines = String(raw || '').split(/\r?\n/);
    for (var i = 0; i < lines.length; i++) {
      var line = lines[i].replace(/^\s+/, '');
      if (!line || line.startsWith('#')) continue;
      var splitIdx = -1;
      for (var j = 0; j < line.length - 1; j++) {
        if (line[j] === '=' && line[j + 1] === '>') {
          var bs = 0, k = j;
          while (k > 0 && line[k - 1] === '\\') { bs++; k--; }
          if (bs % 2 === 0) { splitIdx = j; break; }
        }
      }
      if (splitIdx === -1) {
        rules.push({ enabled: true, mode: 'regex', query: line.replace(/\\=>/g, '=>').replace(/\s+$/, ''), replace: '', ignoreCase: false });
      } else {
        var q = line.slice(0, splitIdx).replace(/\\=>/g, '=>').replace(/\s+$/, '');
        var rawR = line.slice(splitIdx + 2);
        var r = (rawR.startsWith(' ') ? rawR.slice(1) : rawR).replace(/\\=>/g, '=>');
        rules.push({ enabled: true, mode: 'regex', query: q, replace: r, ignoreCase: false });
      }
    }
    return rules;
  }

  return {
    chineseNumToArabic: chineseNumToArabic,
    renderReplacement: renderReplacement,
    buildReplacePlan: buildReplacePlan,
    parseBatchRulesText: parseBatchRulesText
  };
});
