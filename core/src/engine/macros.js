(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.EnhancedSearchMacros = factory();
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  var MACROS = [
    {
      token: '\\zh',
      pattern: '[\\u3400-\\u4dbf\\u4e00-\\u9fff\\uf900-\\ufaff]',
      classInner: '\\u3400-\\u4dbf\\u4e00-\\u9fff\\uf900-\\ufaff',
      labelZh: '中文字符',
      labelEn: 'Chinese char',
      example: '\\zh+'
    },
    {
      token: '\\punc',
      pattern: '[!"#$%&\'()*+,\\-./:;<=>?@[\\\\\\]^_`{|}~！“”￥‘’（），、。：；《》？【】……·—～]',
      classInner: '!"#$%&\'()*+,\\-./:;<=>?@[\\\\\\]^_`{|}~！“”￥‘’（），、。：；《》？【】……·—～',
      labelZh: '中英标点',
      labelEn: 'CN/EN Punct',
      example: '\\punc'
    },
    {
      token: '\\date',
      pattern: '(?:\\d{4}[-/.年]\\d{1,2}[-/.月]\\d{1,2}日?)',
      labelZh: '日期',
      labelEn: 'Date',
      example: '\\date'
    },
    {
      token: '\\phone',
      pattern: '(?:(?<!\\d)1[3-9]\\d{9}(?!\\d))',
      labelZh: '手机号',
      labelEn: 'CN Phone',
      example: '\\phone'
    },
    {
      token: '\\email',
      pattern: '(?:[A-Za-z0-9._%+\\-]+@[A-Za-z0-9.\\-]+\\.[A-Za-z]{2,})',
      labelZh: '邮箱',
      labelEn: 'Email',
      example: '\\email'
    },
    {
      token: '\\money',
      pattern: '(?:[¥$€£￥]\\s*(?:\\d{1,3}(?:,\\d{3})+|\\d+)(?:\\.\\d+)?|(?:\\d{1,3}(?:,\\d{3})+|\\d+)(?:\\.\\d+)?\\s*(?:元|万元|亿元|美元|人民币|USD|RMB|CNY))',
      labelZh: '金额',
      labelEn: 'Amount/Money',
      example: '\\money'
    },
    {
      token: '\\bracket',
      pattern: '(?:\\([^()]*\\)|（[^（）]*）|【[^【】]*】|\\[[^\\[\\]]*\\]|《[^《》]*》|「[^「」]*」)',
      labelZh: '括号内容',
      labelEn: 'Bracketed',
      example: '\\bracket'
    },
    {
      token: '\\num',
      pattern: '(?:-?\\d+(?:\\.\\d+)?)',
      labelZh: '数值',
      labelEn: 'Number',
      example: '\\num'
    },
    {
      token: '\\url',
      pattern: '(?:https?:\\/\\/[^\\s\\u4e00-\\u9fff，。；：、（）【】《》"\'<>]+)',
      labelZh: '网址',
      labelEn: 'URL',
      example: '\\url'
    },
    {
      token: '\\clause',
      pattern: '(?:第[一二两兩三四五六七八九十百千万萬亿億零〇\\d]+[条條章节目節款项項编編篇])',
      labelZh: '条款编号',
      labelEn: 'CN Clause',
      example: '\\clause'
    }
  ];

  var PRESET_TEMPLATES = [
    { id: 'cn-words', labelZh: '连续中文词', labelEn: 'Chinese words', query: '\\zh+' },
    { id: 'brackets', labelZh: '所有括号内容', labelEn: 'Bracketed text', query: '\\bracket' },
    { id: 'dates', labelZh: '常见日期', labelEn: 'Dates', query: '\\date' },
    { id: 'money', labelZh: '金额数字', labelEn: 'Monetary amounts', query: '\\money' },
    { id: 'clauses', labelZh: '法律/公文条款', labelEn: 'Clause numbers', query: '\\clause' },
    { id: 'phones', labelZh: '中国大陆手机号', labelEn: 'Phone numbers', query: '\\phone' },
    { id: 'emails', labelZh: '电子邮箱', labelEn: 'Email addresses', query: '\\email' },
    { id: 'urls', labelZh: 'HTTP 链接', labelEn: 'URLs', query: '\\url' },
    { id: 'dup-spaces', labelZh: '多余连续空格', labelEn: 'Extra spaces', query: '[ \\t\\u3000]{2,}' },
    { id: 'en-in-cn', labelZh: '中文间的英文/数字', labelEn: 'Latin/digits in CN', query: '(?<=\\zh)[A-Za-z0-9_\\-.]+(?=\\zh)' }
  ];

  var MACRO_MAP = Object.create(null);
  for (var i = 0; i < MACROS.length; i++) {
    MACRO_MAP[MACROS[i].token.slice(1)] = MACROS[i];
  }

  /**
   * Expands custom macros while respecting `[...]` character classes
   * and normalizing Rust-style `\u{XXXX}` escapes to JS `\uXXXX` (BMP) for cross-platform profile parity.
   */
  function expandMacros(pattern) {
    if (!pattern) return '';
    var out = '';
    var i = 0;
    var inClass = false;
    var classFirst = false;

    while (i < pattern.length) {
      if (pattern[i] === '\\' && i + 1 < pattern.length) {
        var bsStart = i;
        while (i < pattern.length && pattern[i] === '\\') i++;
        var bsCount = i - bsStart;
        var rest = pattern.slice(i);

        if (bsCount % 2 === 1) {
          // Normalize Rust-style \u{XXXX} -> JS \uXXXX when 4 hex digits (so Word batch JSON imports cleanly into WPS)
          var rustU = rest.match(/^u\{([0-9A-Fa-f]{4})\}/);
          if (rustU) {
            out += pattern.slice(bsStart, i - 1) + '\\u' + rustU[1];
            i += rustU[0].length;
            classFirst = false;
            continue;
          }
          var m = rest.match(/^(zh|punc|date|phone|email|money|bracket|num|url|clause)(?![A-Za-z0-9_])/);
          if (m) {
            var def = MACRO_MAP[m[1]];
            if (inClass) {
              if (def.classInner) {
                out += pattern.slice(bsStart, i - 1) + def.classInner;
                i += m[1].length;
                classFirst = false;
                continue;
              }
            } else {
              out += pattern.slice(bsStart, i - 1) + def.pattern;
              i += m[1].length;
              classFirst = false;
              continue;
            }
          }
          // Consume escaped char so \[ or \] never toggles inClass
          if (i < pattern.length) {
            out += pattern.slice(bsStart, i + 1);
            i += 1;
            classFirst = false;
            continue;
          }
        }
        out += pattern.slice(bsStart, i);
        classFirst = false;
      } else {
        var ch = pattern[i];
        if (!inClass && ch === '[') {
          inClass = true;
          classFirst = true;
        } else if (inClass) {
          if (ch === '^' && classFirst) {
            // keep classFirst so [^]...] works
          } else if (ch === ']' && !classFirst) {
            inClass = false;
          } else {
            classFirst = false;
          }
        }
        out += ch;
        i++;
      }
    }
    return out;
  }

  return {
    MACROS: MACROS,
    PRESET_TEMPLATES: PRESET_TEMPLATES,
    expandMacros: expandMacros
  };
});
