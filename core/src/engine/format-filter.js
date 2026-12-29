(function (root, factory) {
  if (typeof module === 'object' && module.exports) {
    module.exports = factory();
  } else {
    root.EnhancedSearchFormatFilter = factory();
  }
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  function normalizeColor(c) {
    if (!c) return '';
    var s = String(c).trim().toUpperCase();
    var hex = s.charAt(0) === '#' ? s.slice(1) : s;
    if (/^[0-9A-F]{3}$/.test(hex)) {
      return '#' + hex[0] + hex[0] + hex[1] + hex[1] + hex[2] + hex[2];
    }
    if (/^[0-9A-F]{6}$/.test(hex)) return '#' + hex;
    return s;
  }

  function isActiveHl(hl) {
    if (!hl) return false;
    var s = String(hl).trim().toLowerCase();
    return !!s && s !== 'any';
  }

  function hasActiveFormatFilter(filter) {
    if (!filter) return false;
    return !!(
      filter.bold === true || filter.bold === false ||
      filter.italic === true || filter.italic === false ||
      filter.underline === true || filter.underline === false ||
      (filter.color && String(filter.color).trim()) ||
      isActiveHl(filter.highlight) ||
      (filter.fontName && String(filter.fontName).trim()) ||
      (filter.styleName && String(filter.styleName).trim()) ||
      (filter.fontSizeMin !== null && filter.fontSizeMin !== undefined && filter.fontSizeMin !== '') ||
      (filter.fontSizeMax !== null && filter.fontSizeMax !== undefined && filter.fontSizeMax !== '')
    );
  }

  function runMatchesFilter(run, filter) {
    if (filter.bold === true && !run.bold) return false;
    if (filter.bold === false && run.bold) return false;
    if (filter.italic === true && !run.italic) return false;
    if (filter.italic === false && run.italic) return false;
    if (filter.underline === true && !run.underline) return false;
    if (filter.underline === false && run.underline) return false;

    if (filter.color && String(filter.color).trim()) {
      var wantColor = normalizeColor(filter.color);
      var runColor = normalizeColor(run.color);
      if (wantColor === 'COLORED') {
        if (!runColor || runColor === '#000000' || runColor === 'AUTO') return false;
      } else if (runColor !== wantColor) {
        return false;
      }
    }

    if (isActiveHl(filter.highlight)) {
      var wantHl = String(filter.highlight).trim().toLowerCase();
      var hl = String(run.highlight || 'none').trim().toLowerCase();
      if (wantHl === 'highlighted') {
        if (!hl || hl === 'none' || hl === '0' || hl === 'nohighlight') return false;
      } else if (wantHl === 'none') {
        if (hl && hl !== 'none' && hl !== '0' && hl !== 'nohighlight') return false;
      } else if (hl !== wantHl) {
        return false;
      }
    }

    if (filter.fontName && String(filter.fontName).trim()) {
      var fn = String(run.fontName || '').toLowerCase();
      if (fn.indexOf(String(filter.fontName).trim().toLowerCase()) === -1) return false;
    }

    var sz = typeof run.fontSize === 'number' ? run.fontSize : parseFloat(run.fontSize);
    if (filter.fontSizeMin !== null && filter.fontSizeMin !== undefined && filter.fontSizeMin !== '') {
      var minSz = parseFloat(filter.fontSizeMin);
      if (!isNaN(minSz) && (isNaN(sz) || sz <= 0 || sz < minSz)) return false;
    }
    if (filter.fontSizeMax !== null && filter.fontSizeMax !== undefined && filter.fontSizeMax !== '') {
      var maxSz = parseFloat(filter.fontSizeMax);
      if (!isNaN(maxSz) && (isNaN(sz) || sz <= 0 || sz > maxSz)) return false;
    }

    return true;
  }

  function matchSatisfiesFormat(segment, start, end, filter) {
    if (!hasActiveFormatFilter(filter)) return true;

    if (filter.styleName && String(filter.styleName).trim()) {
      var st = String(segment.styleName || '').toLowerCase();
      var wantStyle = String(filter.styleName).trim().toLowerCase();
      if (st.indexOf(wantStyle) === -1) return false;
    }

    var needsRunCheck = (
      filter.bold === true || filter.bold === false ||
      filter.italic === true || filter.italic === false ||
      filter.underline === true || filter.underline === false ||
      (filter.color && String(filter.color).trim()) ||
      isActiveHl(filter.highlight) ||
      (filter.fontName && String(filter.fontName).trim()) ||
      (filter.fontSizeMin !== null && filter.fontSizeMin !== undefined && filter.fontSizeMin !== '') ||
      (filter.fontSizeMax !== null && filter.fontSizeMax !== undefined && filter.fontSizeMax !== '')
    );

    if (!needsRunCheck) return true;

    var runs = segment.runs || [];
    if (runs.length === 0 || end <= start) return false;

    var matchedLen = 0;
    var coveredLen = 0;
    for (var i = 0; i < runs.length; i++) {
      var r = runs[i];
      var os = Math.max(r.start, start);
      var oe = Math.min(r.end, end);
      if (oe > os) {
        var ov = oe - os;
        coveredLen += ov;
        if (runMatchesFilter(r, filter)) matchedLen += ov;
      }
    }
    return coveredLen > 0 && matchedLen * 2 >= coveredLen;
  }

  return {
    hasActiveFormatFilter: hasActiveFormatFilter,
    runMatchesFilter: runMatchesFilter,
    matchSatisfiesFormat: matchSatisfiesFormat,
    normalizeColor: normalizeColor
  };
});
