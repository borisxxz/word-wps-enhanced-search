(function () {
  'use strict';

  var Engine = window.EnhancedSearchEngine;
  var Macros = window.EnhancedSearchMacros;
  var Replacer = window.EnhancedSearchReplacer;
  var i18n = window.EnhancedSearchI18n.createI18n('zh-CN');
  var bridge = window.EnhancedSearchBridge.createBridge();

  var state = {
    mode: 'regex',
    matches: [],
    selectedMatchIndex: -1,
    totalSegments: 0,
    hasTempHighlights: false,
    batchRun: null,
    savedPatterns: [],
    searchHistory: [],
    historyCursor: -1,
    lastActionTs: 0,
    batchProfiles: [
      {
        name: i18n.t('batchDefaultName'),
        rulesText: i18n.t('batchDefaultRules')
      }
    ]
  };

  var validateTimer = null;
  var scanVersion = 0;
  var resultOptions = null;
  var helpOpener = null;

  function $(id) { return document.getElementById(id); }

  var statusParams = null;
  function setStatus(text, kind, translationKey, params) {
    var el = $('statusText');
    statusParams = params || null;
    el.dataset.i18n = translationKey || 'statusReadyBar';
    el.textContent = text;
    el.className = kind === 'err' ? 'status-err' : (kind === 'ok' ? 'status-ok' : '');
  }

  function setEditCounts(count, skipped, annotation) {
    var params = { n: count, skipped: skipped };
    var key = annotation ? (skipped ? 'statusAnnotationSkipped' : 'statusAnnotated')
      : (skipped ? 'statusReplaceSkipped' : 'statusDoneReplace');
    setStatus(i18n.t(key, params), skipped ? 'err' : 'ok', key, params);
  }

  function renderBatchRun() {
    if (!state.batchRun) return;
    var isZh = i18n.getLang() === 'zh-CN';
    $('batchSummary').textContent = state.batchRun.map(function (row, index) {
      var counts = row ? i18n.t(row.skipped ? 'statusReplaceSkipped' : 'statusDoneReplace', row)
        : (isZh ? '已禁用' : 'Disabled');
      return '#' + (index + 1) + ' ' + counts + (row ? ' · ' + row.query : '');
    }).join('\n');
  }

  function reportEditError(error) {
    if (error.name === 'HighlightRestoreError') {
      state.hasTempHighlights = true;
      setStatus(i18n.t('statusRestorePending'), 'err', 'statusRestorePending');
    } else setStatus(error.message, 'err');
  }

  function confirmChanges(message) {
    try {
      if (typeof window.confirm === 'function') {
        // WPS Writer on Linux returns 1 for OK and 0 for Cancel or Esc.
        var choice = window.confirm(message);
        if (typeof choice === 'boolean') return choice;
        if (bridge.hostType === 'wps-js' && (choice === 1 || choice === 0)) return choice === 1;
      }
    } catch (err) { /* Some host versions disable modal dialogs. */ }
    setStatus(i18n.getLang() === 'zh-CN' ? '无法确认，已取消操作' : 'Confirmation unavailable. Action cancelled.', 'err');
    return false;
  }

  function escapeHtml(s) {
    return String(s || '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }

  function updateFormatSelectLabels() {
    var isZh = i18n.getLang() === 'zh-CN';
    ['fmtBold', 'fmtItalic', 'fmtUnderline'].forEach(function (id) {
      var sel = $(id);
      if (!sel || sel.options.length < 3) return;
      sel.options[0].textContent = isZh ? '不限' : 'Any';
      sel.options[1].textContent = isZh ? '是' : 'Yes';
      sel.options[2].textContent = isZh ? '否' : 'No';
    });
    var hl = $('fmtHighlight');
    if (hl && hl.options.length >= 4) {
      hl.options[0].textContent = isZh ? '不限' : 'Any';
      hl.options[1].textContent = isZh ? '任意高亮' : 'Highlighted';
      hl.options[2].textContent = isZh ? '无高亮' : 'No Highlight';
      hl.options[3].textContent = isZh ? '黄色' : 'Yellow';
    }
  }

  function formatLocationForUi(loc) {
    var s = String(loc || '');
    if (i18n.getLang() === 'zh-CN') return s;
    return s
      .replace(/^正文\s*P/i, 'Body P')
      .replace(/^表格(\d+)\s*R(\d+)C(\d+)/i, 'Table $1 R$2C$3')
      .replace(/^页眉/i, 'Header')
      .replace(/^页脚/i, 'Footer')
      .replace(/^文本框/i, 'TextBox')
      .replace(/^脚注/i, 'Footnote')
      .replace(/^尾注/i, 'Endnote');
  }

  function renderQuickExamples() {
    var wrap = $('quickExamples');
    if (!wrap) return;
    var isZh = i18n.getLang() === 'zh-CN';
    wrap.innerHTML = '';
    var lbl = document.createElement('span');
    lbl.className = 'quick-try-label';
    lbl.textContent = isZh ? '试试：' : 'Try:';
    wrap.appendChild(lbl);

    var chips = [];
    if (state.mode === 'regex') {
      chips = [
        { label: isZh ? '金额 \\money' : 'Amount \\money', q: '\\money' },
        { label: isZh ? '日期 \\date' : 'Date \\date', q: '\\date' },
        { label: isZh ? '手机 \\phone' : 'Phone \\phone', q: '\\phone' },
        { label: isZh ? '条款 \\clause' : 'Clause \\clause', q: '\\clause' }
      ];
    } else if (state.mode === 'boolean') {
      chips = [
        { label: isZh ? '违约 NEAR/15 赔偿' : 'breach NEAR/15 penalty', q: isZh ? '违约 NEAR/15 赔偿' : 'breach NEAR/15 penalty' },
        { label: isZh ? '甲方 OR 乙方' : 'PartyA OR PartyB', q: isZh ? '甲方 OR 乙方' : 'PartyA OR PartyB' },
        { label: isZh ? '合同 NOT 草案' : 'contract NOT draft', q: isZh ? '合同 NOT 草案' : 'contract NOT draft' }
      ];
    } else if (state.mode === 'fuzzy') {
      chips = [
        { label: isZh ? '简繁: 违约' : 'SC/TC: 违约', q: '违约' },
        { label: isZh ? '通配: *条款*' : 'Wildcard: *clause*', q: isZh ? '*条款*' : '*clause*' }
      ];
    } else {
      chips = [
        { label: isZh ? '查找全部加粗' : 'Find All Bold', fmt: 'bold' },
        { label: isZh ? '查找全部高亮' : 'Find Highlighted', fmt: 'hl' }
      ];
    }

    chips.forEach(function (item) {
      var b = document.createElement('button');
      b.type = 'button';
      b.className = 'quick-chip';
      b.textContent = item.label;
      b.onclick = function () {
        if (item.fmt === 'bold') {
          $('btnResetFmt').click();
          $('fmtBold').value = 'true';
        } else if (item.fmt === 'hl') {
          $('btnResetFmt').click();
          $('fmtHighlight').value = 'highlighted';
        } else {
          $('txtQuery').value = item.q;
          scheduleValidate();
        }
        executeSearch();
      };
      wrap.appendChild(b);
    });
  }

  var HL_COLORS = [
    { key: 'yellow', zh: '黄色', en: 'Yellow' },
    { key: 'green', zh: '浅绿', en: 'Green' },
    { key: 'turquoise', zh: '青色', en: 'Turquoise' },
    { key: 'pink', zh: '粉红', en: 'Pink' },
    { key: 'blue', zh: '蓝色', en: 'Blue' },
    { key: 'red', zh: '红色', en: 'Red' },
    { key: 'gray', zh: '浅灰', en: 'Gray' }
  ];

  var REGEX_REF_ITEMS = [
    ['chars', '.', '任意单个字符（不含换行）', 'Any single character', 'a.c → abc'],
    ['chars', '\\d', '任意单个数字 0-9', 'Any digit 0-9', '\\d{4} → 2026'],
    ['chars', '\\D', '任意非数字字符', 'Any non-digit', '\\D+ → USD'],
    ['chars', '\\w', '字母、数字或下划线', 'Word char (letter/digit/_)', '\\w+ → item_01'],
    ['chars', '\\W', '非单词字符', 'Non-word character', '\\W+ → , !'],
    ['chars', '\\s', '空白字符（空格/Tab/换行）', 'Whitespace', '\\s+ → spaces'],
    ['chars', '\\S', '任意非空白字符', 'Non-whitespace', '\\S+ → word'],
    ['chars', '[abc]', '字符集合：括号内任意一字', 'Char set', '[甲乙丙]方'],
    ['chars', '[^abc]', '排除集合：非括号内字符', 'Negated set', '[^0-9]+'],
    ['chars', '[a-z]', '范围：小写英文字母', 'Range a-z', '[a-z]+ → draft'],
    ['chars', '[A-Za-z]', '所有英文字母', 'ASCII letters', '[A-Za-z]+'],
    ['chars', '\\.', '转义特殊符号 (\\. \\( \\$)', 'Escape metachar', '3\\.14'],
    ['chars', '\\t', '制表符 Tab', 'Tab character', '\\t+'],
    ['chars', '\\u3000', '中文全角空格', 'Full-width space', '[ \\t\\u3000]{2,}'],
    ['quant', '*', '重复 0 次或多次（贪婪）', '0 or more (greedy)', 'ab*'],
    ['quant', '+', '重复 1 次或多次', '1 or more (greedy)', '\\d+'],
    ['quant', '?', '可选（0 次或 1 次）', 'Optional (0 or 1)', 'https?'],
    ['quant', '{n}', '恰好重复 n 次', 'Exactly n times', '\\d{4}'],
    ['quant', '{n,}', '至少重复 n 次', 'At least n times', '\\d{3,}'],
    ['quant', '{n,m}', '重复 n 到 m 次', 'Between n and m', '\\d{2,4}'],
    ['quant', '*?', '非贪婪最短匹配 0+', 'Lazy 0 or more', '（.*?）'],
    ['quant', '+?', '非贪婪最短匹配 1+', 'Lazy 1 or more', '“[^”]+?”'],
    ['anchor', '^', '段落或行开头', 'Start of line', '^第.+条'],
    ['anchor', '$', '段落或行结尾', 'End of line', '。$'],
    ['anchor', '\\b', '英文单词边界', 'Word boundary', '\\bAI\\b'],
    ['anchor', '\\B', '非单词边界', 'Non-word boundary', '\\Bing\\b'],
    ['group', '(abc)', '捕获分组（替换用 $1）', 'Capturing group ($1)', '(\\d{4})-(\\d{2})'],
    ['group', '(?:abc)', '非捕获分组', 'Non-capturing group', '(?:甲方|乙方)'],
    ['group', 'a|b', '或：匹配左侧或右侧', 'Alternation (OR)', '甲方|乙方'],
    ['group', '\\1', '反向引用第 1 组（查重）', 'Backreference #1', '(\\w+)\\s+\\1'],
    ['group', '(?=...)', '正向先行断言（后面紧跟）', 'Positive lookahead', '\\d+(?=元)'],
    ['group', '(?!...)', '负向先行断言（后面不跟）', 'Negative lookahead', '合同(?!草案)'],
    ['group', '(?<=...)', '正向后行断言（前面紧跟）', 'Positive lookbehind', '(?<=第)\\d+'],
    ['group', '(?<!...)', '负向后行断言（前面不跟）', 'Negative lookbehind', '(?<!不)同意'],
    ['group', '\\K', '重置起点：仅命中右侧', 'Reset match start', '日期：\\K\\date'],
    ['macro', '\\zh', '内置宏：中文汉字', 'Macro: Chinese Han', '\\zh{2,4}'],
    ['macro', '\\punc', '内置宏：中文全角标点', 'Macro: CJK punct', '\\punc+'],
    ['macro', '\\num', '内置宏：整数/小数/百分比', 'Macro: numbers', '\\num'],
    ['macro', '\\money', '内置宏：中英文金额', 'Macro: currency', '\\money'],
    ['macro', '\\date', '内置宏：常见日期格式', 'Macro: dates', '\\date'],
    ['macro', '\\phone', '内置宏：11 位手机号', 'Macro: mobile phone', '\\phone'],
    ['macro', '\\email', '内置宏：电子邮箱', 'Macro: email', '\\email'],
    ['macro', '\\url', '内置宏：HTTP/HTTPS 网址', 'Macro: URL', '\\url'],
    ['macro', '\\bracket', '内置宏：成对中英文括号', 'Macro: brackets', '\\bracket'],
    ['macro', '\\clause', '内置宏：合同条款号', 'Macro: clause', '\\clause'],
    ['replace', '$0', '替换：完整命中文本', 'Replace: full match', '【$0】'],
    ['replace', '$1', '替换：第 1 个捕获分组', 'Replace: group #1', '（$1）'],
    ['replace', '$U1', '替换：第 1 组转全大写', 'Replace: UPPERCASE', '$U1'],
    ['replace', '$L1', '替换：第 1 组转全小写', 'Replace: lowercase', '$L1'],
    ['replace', '$T1', '替换：第 1 组首字母大写', 'Replace: Title Case', '$T1'],
    ['replace', '$i', '替换：递增序号 1,2,3...', 'Replace: counter', '$i. $0'],
    ['replace', '$i(10,5)', '替换：起始与步长序号', 'Replace: counter(s,step)', '#$i(10,5)'],
    ['replace', '$h(0)', '替换：全角转半角', 'Replace: half-width', '$h(0)'],
    ['replace', '$f(0)', '替换：半角转全角', 'Replace: full-width', '$f(0)'],
    ['replace', '$y2z(0)', '替换：英标点转中标点', 'Replace: ASCII→CJK punct', '$y2z(0)'],
    ['replace', '$z2y(0)', '替换：中标点转英标点', 'Replace: CJK→ASCII punct', '$z2y(0)'],
    ['replace', '$c2n(1)', '替换：中文数字转阿拉伯', 'Replace: CN→Arabic num', '第$c2n(1)条'],
    ['combo', '^开头词.*$', '复合：段首以指定词开头至整段结束', 'Combo: line start prefix to end', '^ 锚定段首 + .*$ 到段尾', '^Prefix.*$', '^ start + .*$ to end'],
    ['combo', '^\\s*开头词.*$', '复合：兼容段首空格，指定词开头至段尾', 'Combo: optional indent + prefix to end', '\\s* 忽略开头空格', '^\\s*Prefix.*$', '\\s* skips indent'],
    ['combo', '^开头词.*?结尾字', '复合：段首指定词到首个目标字(含该字)', 'Combo: prefix to first stop word', '*? 非贪婪见好就收', '^Prefix.*?End', '*? lazy stop'],
    ['combo', '^开头词.*?(?:结尾字|$)', '复合：有目标字到该字，无则到段尾', 'Combo: stop word OR line end fallback', '(?:a|b) 打包“或”兜底到 $', '^Prefix.*?(?:End|$)', '(?:a|b) fallback to $'],
    ['combo', '^开头词.*?(?:[。；;]|$)', '复合：遇多种候选标点或段尾即止', 'Combo: any listed punct OR end', '[。；;] 任选一字', '^Prefix.*?(?:[.;]|$)', '[.;] char set'],
    ['combo', '^开头词.*?(?=结尾字)', '复合：到目标字前停止(不含该字)', 'Combo: up to stop word (exclusive)', '(?=...) 只看不吃', '^Prefix.*?(?=End)', '(?=...) lookahead'],
    ['combo', '开头词.*?(?:结尾字|$)', '复合：段内任意位置某词至目标字/段尾', 'Combo: mid-line prefix to stop/end', '去掉 ^ 不限段首', 'Prefix.*?(?:End|$)', 'Omit ^ for mid-line'],
    ['combo', '（.*?）', '复合：逐对提取括号内容(防跨对)', 'Combo: each parenthesized pair', '*? 非贪婪逐对', '\\(.*?\\)', '*? per pair'],
    ['combo', '(?<=第)\\d+(?=条)', '复合：前后夹击提取中间数字', 'Combo: extract value between markers', '仅命中“第12条”的 12', '(?<=Section )\\d+', 'Extracts 12'],
    ['combo', '^.{0,15}关键词.*$', '复合：开头15字内含关键词的整段', 'Combo: full line if keyword near start', '.{0,15} 限前文长度', '^.{0,15}keyword.*$', '.{0,15} prefix bound']
  ];

  var activeRegexCat = 'all';
  var selectedRegexRow = null;

  function showFeatureHelp(topic, opener) {
    var isZh = i18n.getLang() === 'zh-CN';
    var body = $('helpBody');
    var modal = $('helpModal');
    if (!body || !modal) return;
    var map = {
      mode: isZh
        ? '【搜索模式与复合用法】\n• 正则 + 宏：支持标准正则与内置中文宏（\\money / \\date / \\phone / \\clause / \\K）。\n  【高频复合写法模板】（替换“开头词/结尾字”，更多见「正则语法 → 复合实战」）：\n  1) 段首某词至段尾：^开头词.*$（含缩进写 ^\\s*开头词.*$）\n  2) 段首到首个目标字：^开头词.*?结尾字（*? 非贪婪最短匹配）\n  3) 有目标字到该字、无则到段尾：^开头词.*?(?:结尾字|$)\n  4) 到目标字前不含该字：^开头词.*?(?=结尾字)（去 ^ 不限段首）\n• 布尔 / 邻近：支持 AND / OR / NOT / 括号与词距。\n• 宽松 / 模糊：全半角、简繁同搜与 1~2 字拼写容错。\n• 仅按格式：留空关键词，直接按格式查找。'
        : '[Search Modes & Recipes]\n• Regex + Macro: Standard regex + macros (\\money, \\date, \\phone, \\clause, \\K).\n  [Composite Templates] (replace Prefix/End; more in Regex Ref -> Recipes):\n  1) Starts with Prefix to end: ^Prefix.*$ (with indent: ^\\s*Prefix.*$)\n  2) Prefix to first End: ^Prefix.*?End (*? lazy match)\n  3) Stop word OR line end: ^Prefix.*?(?:End|$)\n  4) Up to End (exclusive): ^Prefix.*?(?=End)\n• Boolean / NEAR: AND / OR / NOT / parentheses & proximity.\n• Loose / Fuzzy: Width, SC/TC equiv & edit-distance tolerance.\n• Format Only: Leave query empty and match purely by formatting.',
      replace: isZh
        ? '【保格式替换指令】\n• $0 完整命中 · $1..$99 分组 · $U1/$L1/$T1 大小写\n• $i 或 $i(10,5) 递增序号\n• $h(0)/$f(0) 全半角互转 · $y2z(0)/$z2y(0) 中英标点互转\n• $c2n(1) 中文数字转阿拉伯数字（第十二条 → 第12条）\n• 留空替换 = 删除命中文本。'
        : '[Replace Directives]\n• $0 full match · $1..$99 groups · $U1/$L1/$T1 case\n• $i or $i(10,5) counter\n• $h(0)/$f(0) width · $y2z(0)/$z2y(0) punct · $c2n(1) CN numerals\n• Empty replacement deletes matched text.',
      highlight: isZh
        ? '【临时高亮与颜色】\n• 可选 7 种高亮颜色。原色混合或无法读取的位置会跳过。\n• 点「清高亮」或按 Esc 恢复当前文档的原色。\n• 若未完全恢复，请在原文档重试，核对颜色后再保存或关闭。'
        : '[Temporary Highlights]\n• Choose from 7 colors. Hits with mixed or unreadable colors are skipped.\n• Select Clear HL or press Esc to restore colors in this document.\n• If any remain, retry in the same document. Check colors before saving or closing.',
      format: isZh
        ? '【格式条件过滤】\n• 可按加粗、斜体、下划线、高亮、字体色（#DC2626 或 COLORED）、样式名、字体与字号过滤命中项。'
        : '[Format Filter]\n• Filter matches by bold, italic, underline, highlight, font color (#DC2626 or COLORED), style, font & size.',
      batch: isZh
        ? '【批量多规则清洗】\n• 每行写一条规则，格式为 正则 => 替换文本（# 注释，字面请写 \\=>）。\n• 点击「预演命中数」可对照原文和替换结果，点击条目可跳转定位。执行后按 Ctrl+Z 可撤销整批操作。'
        : '[Batch Multi-Rule Clean]\n• One rule per line: regex => replacement (# comment, escape \\=>).\n• Dry-Run shows concrete hits & before -> after previews (click to jump); Run groups into one Ctrl+Z step.',
      annotate: isZh
        ? '【批量永久标注】\n• 对全部命中加粗、修改字体颜色、永久高亮或插入批注。\n• 永久高亮会先清除当前文档的临时高亮。若未完全恢复，请回到搜索页重试清除。'
        : '[Permanent Batch Annotations]\n• Apply bold, font color, permanent highlights or comments to all matches.\n• Permanent highlighting first clears temporary marks in this document. If any remain, retry Clear on the Search tab.'
    };
    body.textContent = map[topic] || map.mode;
    helpOpener = opener;
    document.querySelector('.app-shell').inert = true;
    modal.style.display = 'flex';
    $('btnCloseHelp').focus();
  }

  function closeFeatureHelp() {
    $('helpModal').style.display = 'none';
    document.querySelector('.app-shell').inert = false;
    if (helpOpener) helpOpener.focus();
    helpOpener = null;
  }

  function updateHlColorSelectLabels() {
    var isZh = i18n.getLang() === 'zh-CN';
    ['selHlColor', 'selAnnoHlColor'].forEach(function (id) {
      var sel = $(id);
      if (!sel) return;
      for (var i = 0; i < HL_COLORS.length && i < sel.options.length; i++) {
        sel.options[i].textContent = isZh ? HL_COLORS[i].zh : HL_COLORS[i].en;
      }
    });
  }

  function renderRegexRefTable() {
    var isZh = i18n.getLang() === 'zh-CN';
    var catEl = $('regexCatChips');
    var tbody = $('regexRefBody');
    if (!catEl || !tbody) return;
    if ($('thRegexTok')) $('thRegexTok').textContent = isZh ? '语法' : 'Syntax';
    if ($('thRegexDesc')) $('thRegexDesc').textContent = isZh ? '说明' : 'Description';
    if ($('thRegexEx')) $('thRegexEx').textContent = isZh ? '示例' : 'Example';
    if ($('txtRegexFilter')) $('txtRegexFilter').placeholder = isZh ? '筛选语法或用途（如：数字 / 边界 / 分组 / 金额）...' : 'Filter syntax or meaning (e.g. digit / group / money)...';

    var cats = [
      ['all', '全部', 'All'], ['combo', '复合实战', 'Recipes'], ['chars', '字符类', 'Chars'], ['quant', '量词', 'Repeat'],
      ['anchor', '边界', 'Anchors'], ['group', '分组/前瞻', 'Groups'], ['macro', '内置宏', 'Macros'], ['replace', '替换指令', 'Replace']
    ];
    catEl.innerHTML = '';
    cats.forEach(function (c) {
      var b = document.createElement('button');
      b.type = 'button';
      b.className = 'quick-chip' + (activeRegexCat === c[0] ? ' active' : '');
      b.setAttribute('aria-pressed', String(activeRegexCat === c[0]));
      b.textContent = isZh ? c[1] : c[2];
      b.onclick = function () { activeRegexCat = c[0]; renderRegexRefTable(); };
      catEl.appendChild(b);
    });

    var kw = ($('txtRegexFilter') ? $('txtRegexFilter').value : '').trim().toLowerCase();
    tbody.innerHTML = '';
    REGEX_REF_ITEMS.forEach(function (item) {
      if (activeRegexCat !== 'all' && item[0] !== activeRegexCat) return;
      var tok = (!isZh && item[5]) ? item[5] : item[1];
      var desc = isZh ? item[2] : item[3];
      var ex = (!isZh && item[6]) ? item[6] : item[4];
      if (kw && tok.toLowerCase().indexOf(kw) < 0 && desc.toLowerCase().indexOf(kw) < 0 && ex.toLowerCase().indexOf(kw) < 0) return;
      var tr = document.createElement('tr');
      tr.innerHTML = '<td class="regex-tok">' + escapeHtml(tok) + '</td><td>' + escapeHtml(desc) + '</td><td class="regex-ex">' + escapeHtml(ex) + '</td>';
      tr.onclick = function () {
        tbody.querySelectorAll('tr.selected').forEach(function (x) { x.classList.remove('selected'); });
        tr.classList.add('selected');
        selectedRegexRow = { cat: item[0], tok: tok };
      };
      tr.ondblclick = function () {
        selectedRegexRow = { cat: item[0], tok: tok };
        insertSelectedRegex(false);
      };
      tbody.appendChild(tr);
    });
  }

  function insertSelectedRegex(explicit, toReplace) {
    var isZh = i18n.getLang() === 'zh-CN';
    if (!selectedRegexRow) {
      setStatus(isZh ? '请先选中表格中的一行语法' : 'Select a regex row first', 'err');
      return;
    }
    var goRep = explicit ? !!toReplace : (selectedRegexRow.cat === 'replace');
    document.querySelector('.tab-btn[data-tab="search"]').click();
    if (goRep) {
      var rep = $('txtReplace');
      var s = rep.selectionStart || rep.value.length;
      var e = rep.selectionEnd || rep.value.length;
      rep.value = rep.value.slice(0, s) + selectedRegexRow.tok + rep.value.slice(e);
      rep.focus();
      setStatus((isZh ? '已插入替换框: ' : 'Inserted to Replace: ') + selectedRegexRow.tok, 'ok');
    } else {
      state.mode = 'regex';
      updateModeUI();
      insertAtQuery(selectedRegexRow.tok);
      setStatus((isZh ? '已插入查找框: ' : 'Inserted to Query: ') + selectedRegexRow.tok, 'ok');
    }
  }

  function applyI18n() {
    var isZh = i18n.getLang() === 'zh-CN';
    document.querySelectorAll('[data-i18n]').forEach(function (el) {
      var key = el.getAttribute('data-i18n');
      var tr = i18n.t(key, el.id === 'statusText' ? statusParams : null);
      if (tr && tr !== key) el.textContent = tr;
    });
    document.documentElement.lang = i18n.getLang();
    renderBatchRun();
    $('queryLabel').textContent = isZh ? '查找表达式' : 'Find';
    $('replaceLabel').textContent = isZh ? '替换为' : 'Replace with';
    $('btnLangToggle').textContent = isZh ? 'EN' : '中文';
    $('hostBadge').textContent = bridge.hostType === 'win-com'
      ? i18n.t('hostLabelWin')
      : (bridge.hostType === 'wps-js' ? i18n.t('hostLabelWps') : i18n.t('hostLabelMock'));
    $('txtReplace').placeholder = i18n.t('replacePlaceholder');
    $('txtProfileName').placeholder = i18n.t('batchProfileName');
    $('txtProfileName').setAttribute('aria-label', i18n.t('batchProfileName'));
    $('selHlColor').setAttribute('aria-label', isZh ? '临时高亮颜色' : 'Temporary highlight color');
    $('selAnnoHlColor').setAttribute('aria-label', isZh ? '永久高亮颜色' : 'Permanent highlight color');
    $('selBatchProfile').setAttribute('aria-label', isZh ? '批量清洗方案' : 'Batch cleanup profile');
    $('txtBatchRules').setAttribute('aria-label', isZh ? '批量清洗规则' : 'Batch cleanup rules');
    $('txtCommentBody').setAttribute('aria-label', isZh ? '批注内容' : 'Comment text');
    $('txtExtractPreview').setAttribute('aria-label', isZh ? '命中提取预览' : 'Extracted matches');
    $('txtRegexFilter').setAttribute('aria-label', isZh ? '筛选正则语法' : 'Filter regular expressions');
    $('fmtFont').setAttribute('aria-label', isZh ? '筛选字体名称' : 'Filter by font name');
    $('txtCommentBody').placeholder = i18n.t('commentPlaceholder');
    if ($('txtCommentBody').value === '请复核' && !isZh) $('txtCommentBody').value = 'Please review';
    else if ($('txtCommentBody').value === 'Please review' && isZh) $('txtCommentBody').value = '请复核';
    $('fmtFont').placeholder = isZh ? '字体名（如 宋体）' : 'Font name (e.g. Arial)';
    $('fmtStyle').placeholder = isZh ? '标题 1 / Heading' : 'Heading 1 / Normal';
    $('btnSavePreset').title = isZh ? '收藏当前模式与表达式' : 'Save current mode & query';
    $('btnPrevMatch').title = isZh ? '上一处 (Shift+F3)' : 'Previous match (Shift+F3)';
    $('btnNextMatch').title = isZh ? '下一处 (F3)' : 'Next match (F3)';
    $('btnDelProfile').title = isZh ? '删除方案' : 'Delete profile';
    $('lblBatchReport').textContent = i18n.t('batchReport');
    // Translate only an intact built-in profile. Rebuilding the select would discard the active draft.
    var first = state.batchProfiles[0];
    var other = window.EnhancedSearchI18n.DICT[isZh ? 'en-US' : 'zh-CN'];
    if (first && first.name === other.batchDefaultName && first.rulesText === other.batchDefaultRules) {
      var profiles = $('selBatchProfile');
      if (profiles.selectedIndex === 0) {
        if ($('txtProfileName').value === first.name) $('txtProfileName').value = i18n.t('batchDefaultName');
        if ($('txtBatchRules').value === first.rulesText) $('txtBatchRules').value = i18n.t('batchDefaultRules');
      }
      first.name = i18n.t('batchDefaultName');
      first.rulesText = i18n.t('batchDefaultRules');
      profiles.options[0].textContent = first.name;
    }
    var st = $('statusText');
    if (st && (st.textContent.indexOf('就绪') === 0 || st.textContent.indexOf('Ready') === 0)) {
      st.textContent = i18n.t('statusReadyBar');
    }
    updateFormatSelectLabels();
    updateHlColorSelectLabels();
    updateModeUI();
    renderMacroChips();
    renderSavedPatterns();
    renderRegexRefTable();
    renderResults();
  }

  function updateModeUI() {
    document.querySelectorAll('#modePills .mode-pill').forEach(function (b) {
      var active = b.getAttribute('data-mode') === state.mode;
      b.classList.toggle('active', active);
      b.setAttribute('aria-pressed', String(active));
    });
    var isFmtOnly = state.mode === 'formatOnly';
    var phKey = state.mode === 'regex' ? 'queryPlaceholderRegex'
      : (state.mode === 'boolean' ? 'queryPlaceholderBool'
        : (state.mode === 'fuzzy' ? 'queryPlaceholderFuzzy' : 'queryPlaceholderFormat'));
    $('txtQuery').placeholder = i18n.t(phKey);
    $('txtQuery').disabled = isFmtOnly;
    if (isFmtOnly) $('queryFocusHint').hidden = true;
    $('chkMultiline').disabled = state.mode !== 'regex';
    $('chkIgnoreCase').disabled = isFmtOnly;
    $('looseOptsRow').style.display = (state.mode === 'fuzzy' || state.mode === 'boolean') ? 'flex' : 'none';
    $('chkFullHalf').disabled = state.mode !== 'fuzzy';
    $('chkPuncSpace').disabled = state.mode !== 'fuzzy';
    $('selFuzzyDist').disabled = state.mode !== 'fuzzy';
    $('foldMacros').style.display = state.mode === 'regex' ? 'block' : 'none';
    if (isFmtOnly) {
      $('foldFormat').open = true;
    }
    renderQuickExamples();
    scheduleValidate();
  }

  function scheduleValidate() {
    if (validateTimer) clearTimeout(validateTimer);
    validateTimer = setTimeout(runLiveValidate, 150);
  }

  function runLiveValidate() {
    validateTimer = null;
    var hint = $('queryHint');
    var ta = $('txtQuery');
    if (state.mode === 'formatOnly' || !ta.value.trim()) {
      ta.classList.remove('invalid-input');
      hint.style.display = 'none';
      return;
    }
    if (typeof Engine.validateQuery !== 'function') return;
    var res = Engine.validateQuery(getSearchOptions());
    var isZh = i18n.getLang() === 'zh-CN';
    if (!res.valid) {
      ta.classList.add('invalid-input');
      hint.className = 'query-hint err';
      hint.textContent = (isZh ? '✕ 语法错误: ' : '✕ Syntax error: ') + (res.error || '');
      hint.style.display = 'block';
    } else {
      ta.classList.remove('invalid-input');
      if (state.mode === 'regex' && res.expanded && res.expanded !== ta.value) {
        var preview = res.expanded.length > 72 ? res.expanded.slice(0, 72) + '…' : res.expanded;
        hint.className = 'query-hint info';
        hint.textContent = (isZh ? '✓ 宏已展开: ' : '✓ Expanded: ') + preview;
        hint.style.display = 'block';
      } else {
        hint.style.display = 'none';
      }
    }
  }

  function renderMacroChips() {
    var isZh = i18n.getLang() === 'zh-CN';
    var mEl = $('macroChips');
    mEl.innerHTML = '';
    Macros.MACROS.forEach(function (m) {
      var btn = document.createElement('button');
      btn.className = 'chip';
      btn.title = m.token + ' : ' + (isZh ? m.labelZh : m.labelEn);
      btn.innerHTML = escapeHtml(m.token) + '<span>' + escapeHtml(isZh ? m.labelZh : m.labelEn) + '</span>';
      btn.onclick = function () { insertAtQuery(m.token); };
      mEl.appendChild(btn);
    });

    var tEl = $('templateChips');
    tEl.innerHTML = '';
    Macros.PRESET_TEMPLATES.forEach(function (tpl) {
      var btn = document.createElement('button');
      btn.className = 'chip';
      btn.textContent = isZh ? tpl.labelZh : tpl.labelEn;
      btn.title = tpl.query;
      btn.onclick = function () {
        state.mode = 'regex';
        updateModeUI();
        $('txtQuery').value = tpl.query;
        $('txtQuery').focus();
        scheduleValidate();
      };
      tEl.appendChild(btn);
    });
  }

  function insertAtQuery(snippet) {
    var ta = $('txtQuery');
    if (ta.disabled) return;
    var s = ta.selectionStart || 0;
    var e = ta.selectionEnd || 0;
    ta.value = ta.value.slice(0, s) + snippet + ta.value.slice(e);
    ta.focus();
    ta.setSelectionRange(s + snippet.length, s + snippet.length);
    scheduleValidate();
  }

  function getScopeOptions(forceNoRuns) {
    var incRuns = !forceNoRuns && hasAnyFormatFilter();
    return {
      selectionOnly: $('chkSelectionOnly').checked,
      body: $('scopeBody').checked,
      tables: $('scopeTables').checked,
      headersFooters: $('scopeHeaders').checked,
      textBoxes: $('scopeTextBoxes').checked,
      footnotes: $('scopeFootnotes').checked,
      includeRuns: incRuns,
      checkFontName: incRuns && !!$('fmtFont').value.trim(),
      deferPages: true
    };
  }

  function getFormatFilter() {
    function tri(val) { return val === 'true' ? true : (val === 'false' ? false : null); }
    return {
      bold: tri($('fmtBold').value),
      italic: tri($('fmtItalic').value),
      underline: tri($('fmtUnderline').value),
      highlight: $('fmtHighlight').value,
      color: $('fmtColor').value.trim(),
      styleName: $('fmtStyle').value.trim(),
      fontName: $('fmtFont').value.trim(),
      fontSizeMin: $('fmtSizeMin').value,
      fontSizeMax: $('fmtSizeMax').value
    };
  }

  function hasAnyFormatFilter() {
    return window.EnhancedSearchFormatFilter.hasActiveFormatFilter(getFormatFilter());
  }

  function getSearchOptions() {
    return {
      mode: state.mode,
      query: $('txtQuery').value,
      ignoreCase: $('chkIgnoreCase').checked,
      multiline: $('chkMultiline').checked,
      ignoreFullHalf: $('chkFullHalf').checked,
      ignorePuncSpace: $('chkPuncSpace').checked,
      scTcEquiv: $('chkScTc').checked,
      fuzzyDistance: parseInt($('selFuzzyDist').value, 10) || 0,
      formatFilter: getFormatFilter()
    };
  }

  function recordSearchHistory(q) {
    if (!q || !q.trim()) return;
    var idx = state.searchHistory.indexOf(q);
    if (idx >= 0) state.searchHistory.splice(idx, 1);
    state.searchHistory.unshift(q);
    if (state.searchHistory.length > 20) state.searchHistory.length = 20;
    state.historyCursor = -1;
  }

  function cycleSearchHistory(dir) {
    if (!state.searchHistory.length) return;
    state.historyCursor += dir;
    if (state.historyCursor < 0) state.historyCursor = 0;
    if (state.historyCursor >= state.searchHistory.length) state.historyCursor = state.searchHistory.length - 1;
    $('txtQuery').value = state.searchHistory[state.historyCursor];
    scheduleValidate();
  }

  function renderResults() {
    ['btnPrevMatch', 'btnNextMatch', 'btnReplaceOne', 'btnReplaceAll', 'btnHighlight'].forEach(function (id) {
      $(id).disabled = !state.matches.length;
    });
    var listEl = $('resultsList');
    var countEl = $('resultsCount');
    var isZh = i18n.getLang() === 'zh-CN';
    if (!state.matches || state.matches.length === 0) {
      countEl.textContent = state.totalSegments
        ? i18n.t('resultsCount', { n: 0, s: state.totalSegments })
        : (isZh ? '暂无匹配结果' : 'No matches');
      listEl.innerHTML = '<div class="empty-box">' + escapeHtml(i18n.t('resultsEmpty')) + '</div>';
      updateExtractPreview();
      return;
    }

    var cap = Math.min(state.matches.length, 500);
    var trunc = state.matches.length > cap ? (isZh ? '（显示前 500 条）' : ' (first 500)') : '';
    countEl.textContent = i18n.t('resultsCount', { n: state.matches.length, s: state.totalSegments }) + trunc;

    var html = '';
    for (var i = 0; i < cap; i++) {
      var m = state.matches[i];
      var selCls = i === state.selectedMatchIndex ? ' selected' : '';
      var pg = m.page > 0 ? ('P' + m.page) : '—';
      html += '<div role="button" tabindex="0" class="result-item' + selCls + '" data-idx="' + i + '">' +
        '<div class="result-meta"><span class="loc-tag">' + escapeHtml(formatLocationForUi(m.locationLabel)) + '</span><span>' + pg + '</span></div>' +
        '<div class="result-snippet">' + escapeHtml(m.before) + '<mark>' + escapeHtml(m.matchText) + '</mark>' + escapeHtml(m.after) + '</div>' +
        '</div>';
    }
    if (state.matches.length > cap) {
      html += '<div class="empty-box">… (' + state.matches.length + ' total, showing first ' + cap + ')</div>';
    }
    listEl.innerHTML = html;
    var cards = listEl.querySelectorAll('.result-item');
    var current = cards[state.selectedMatchIndex] || cards[0];
    cards.forEach(function (card, index) {
      card.tabIndex = card === current ? 0 : -1;
      card.setAttribute('aria-current', String(index === state.selectedMatchIndex));
      card.onkeydown = function (event) {
        if (event.defaultPrevented || event.isComposing || event.keyCode === 229) return;
        if (event.altKey || event.metaKey || event.ctrlKey || event.shiftKey) return;
        var next;
        if (event.key === 'ArrowDown') next = Math.min(index + 1, cards.length - 1);
        else if (event.key === 'ArrowUp') next = Math.max(index - 1, 0);
        else if (event.key === 'Home') next = 0;
        else if (event.key === 'End') next = cards.length - 1;
        if (next !== undefined) {
          event.preventDefault();
          card.tabIndex = -1;
          cards[next].tabIndex = 0;
          cards[next].focus();
          return;
        }
        if (event.key === 'Enter' || event.key === ' ') {
          event.preventDefault();
          card.click();
        }
      };
      card.onclick = function () {
        selectMatch(parseInt(card.getAttribute('data-idx'), 10));
      };
    });
    updateExtractPreview();
  }

  function resetResults() {
    scanVersion++;
    resultOptions = null;
    state.matches = [];
    state.totalSegments = 0;
    state.selectedMatchIndex = -1;
    renderResults();
  }

  function resultsCurrent() {
    if (resultOptions === JSON.stringify([getScopeOptions(false), getSearchOptions()])) return true;
    resetResults();
    setStatus(i18n.getLang() === 'zh-CN' ? '搜索条件已改变，请重新搜索' : 'Search options changed. Run the search again.', 'err');
    return false;
  }

  function navigateTo(m) {
    bridge.call('doc.selectMatch', { segmentId: m.segmentId, start: m.start, length: m.length, expectedText: m.matchText })
      .then(function (res) {
        if (res && res.ok === false) setStatus(i18n.getLang() === 'zh-CN'
          ? '无法定位此结果，请重新搜索或预演' : 'Cannot locate this result. Search or preview again.', 'err');
      })
      .catch(function (err) { setStatus(err.message, 'err'); });
  }

  function selectMatch(idx) {
    var m = state.matches[idx];
    if (!m || !resultsCurrent()) return;
    state.selectedMatchIndex = idx;
    var items = document.querySelectorAll('.result-item');
    items.forEach(function (el) {
      var active = parseInt(el.getAttribute('data-idx'), 10) === idx;
      el.classList.toggle('selected', active);
      el.setAttribute('aria-current', String(active));
      el.tabIndex = active ? 0 : -1;
      if (active && el.scrollIntoView) el.scrollIntoView({ block: 'nearest' });
    });
    navigateTo(m);
  }

  function stepMatch(delta) {
    var cap = Math.min(state.matches.length, 500);
    if (!cap) return;
    var cur = state.selectedMatchIndex;
    var next = (cur + delta + cap) % cap;
    selectMatch(next);
  }

  function executeSearch() {
    resetResults();
    var version = scanVersion;
    var isZh = i18n.getLang() === 'zh-CN';
    if (state.mode !== 'formatOnly' && !$('txtQuery').value) {
      setStatus(isZh ? '请输入查找表达式' : 'Enter a search query', 'err');
      $('txtQuery').focus();
      return Promise.resolve();
    }
    recordSearchHistory($('txtQuery').value);
    setStatus(i18n.t('statusSearching'));
    var scope = getScopeOptions(false);
    var opts = getSearchOptions();
    return bridge.call('doc.extractSegments', scope).then(function (resp) {
      if (version !== scanVersion) return;
      var segments = (resp && resp.segments) || [];
      var out = Engine.runSearch(segments, opts);

      var topSegIds = [];
      for (var i = 0; i < Math.min(out.matches.length, 500); i++) {
        if (topSegIds.indexOf(out.matches[i].segmentId) < 0) topSegIds.push(out.matches[i].segmentId);
      }
      var pagePromise = topSegIds.length
        ? bridge.call('doc.resolveMatchPages', { segmentIds: topSegIds }).catch(function () { return {}; })
        : Promise.resolve({});

      return pagePromise.then(function (pr) {
        if (version !== scanVersion) return;
        resultOptions = JSON.stringify([scope, opts]);
        if (!resultsCurrent()) return;
        state.matches = out.matches;
        state.totalSegments = out.totalSegments;
        state.selectedMatchIndex = out.matches.length > 0 ? 0 : -1;
        var pages = (pr && pr.pages) || {};
        for (var k = 0; k < Math.min(state.matches.length, 500); k++) {
          var sid = state.matches[k].segmentId;
          if (pages[sid]) state.matches[k].page = pages[sid];
        }
        renderResults();
        setStatus(i18n.t('resultsCount', { n: out.matches.length, s: out.totalSegments }), 'ok');
        if (out.matches.length > 0) selectMatch(0);
        persistStorage('searchHistory');
      });
    }).catch(function (err) {
      if (version !== scanVersion) return;
      setStatus((err && err.message) || String(err), 'err');
    });
  }

  function executeReplace(onlySelected) {
    if (!state.matches.length || !resultsCurrent()) return;
    var version = scanVersion;
    var isZh = i18n.getLang() === 'zh-CN';
    var repTpl = $('txtReplace').value;

    if (onlySelected) {
      var selIdx = state.selectedMatchIndex;
      if (selIdx < 0 || selIdx >= state.matches.length) {
        setStatus(isZh ? '请先选中一条命中项' : 'Select a match first', 'err');
        return;
      }
      var target = state.matches[selIdx];
      var plan = Engine.buildReplacePlan([target], repTpl);
      if (!plan.length) return;
      plan[0].oldText = target.matchText;

      setStatus(i18n.t('statusReplacing'));
      bridge.call('doc.replaceMatches', { replacements: plan, undoLabel: '增强搜索单处替换' }).then(function (res) {
        if (version !== scanVersion) return;
        state.hasTempHighlights = !!(res && res.remainingHighlights);
        var replaced = (res && res.count) || 0;
        if (replaced === 0) {
          setStatus(i18n.t('statusSkipMatch'), 'err', 'statusSkipMatch');
          return;
        }
        // In-place delta-offset update + auto-advance to NEXT match!
        var delta = String(plan[0].newText || '').length - String(target.matchText || '').length;
        var segId = target.segmentId;
        var oldEnd = target.end;
        state.matches.splice(selIdx, 1);
        for (var k = 0; k < state.matches.length; k++) {
          var other = state.matches[k];
          if (other.segmentId === segId && other.start >= oldEnd) {
            other.start += delta;
            other.end += delta;
          }
        }
        state.selectedMatchIndex = state.matches.length ? Math.min(selIdx, state.matches.length - 1) : -1;
        renderResults();
        setStatus(isZh ? ('已替换 1 处，剩余 ' + state.matches.length + ' 处') : ('Replaced 1; ' + state.matches.length + ' left'), 'ok');
        if (state.selectedMatchIndex >= 0) selectMatch(state.selectedMatchIndex);
      }).catch(reportEditError);
      return;
    }

    // Replace All with safety confirmation
    var promptMsg = isZh
      ? ('确认将全部 ' + state.matches.length + ' 处命中替换为「' + (repTpl || '(空文本/删除)') + '」？\n（支持单步 Ctrl+Z 撤销）')
      : ('Replace all ' + state.matches.length + ' match(es) with "' + repTpl + '"?');
    if (!confirmChanges(promptMsg)) return;

    setStatus(i18n.t('statusReplacing'));
    var allPlan = Engine.buildReplacePlan(state.matches, repTpl);
    allPlan.forEach(function (p) {
      if (p.oldText === undefined && p.matchText !== undefined) p.oldText = p.matchText;
    });
    bridge.call('doc.replaceMatches', { replacements: allPlan, undoLabel: '增强搜索全部替换' }).then(function (res) {
      if (version !== scanVersion) return;
      state.hasTempHighlights = !!(res && res.remainingHighlights);
      if (res && res.skipped) {
        resetResults();
        var counts = { n: res.count, skipped: res.skipped };
        setStatus(i18n.t('statusReplaceRescan', counts), 'err', 'statusReplaceRescan', counts);
        return;
      }
      setStatus(i18n.t('statusDoneReplace', { n: (res && res.count) || 0 }), 'ok');
      return executeSearch();
    }).catch(reportEditError);
  }

  function updateExtractPreview() {
    var isZh = i18n.getLang() === 'zh-CN';
    if (!state.matches.length) {
      $('lblExtractHdr').textContent = isZh ? '命中提取预览（0 条）' : 'Extract Preview (0)';
      $('txtExtractPreview').value = isZh ? '暂无搜索命中结果。请先在「搜索替换」页执行搜索。' : 'No matches yet. Run a search first.';
      return;
    }
    var txt = Engine.exportMatches(state.matches, 'txt', {
      dedupe: $('chkDedupe').checked,
      withLocation: $('chkWithLoc').checked
    });
    var cnt = txt ? txt.split(/\r?\n/).filter(Boolean).length : 0;
    $('lblExtractHdr').textContent = isZh ? ('命中提取预览（' + cnt + ' 条）') : ('Extract Preview (' + cnt + ')');
    $('txtExtractPreview').value = txt;
  }

  function downloadOrSave(filename, content) {
    bridge.call('export.saveText', { defaultName: filename, text: content }).then(function (r) {
      if (r && r.ok) setStatus('Exported: ' + (r.path || filename), 'ok');
    }).catch(function () {
      var blob = new Blob([content], { type: 'text/plain;charset=utf-8' });
      var url = URL.createObjectURL(blob);
      var a = document.createElement('a');
      a.href = url; a.download = filename; a.click();
      setTimeout(function () { URL.revokeObjectURL(url); }, 1000);
    });
  }

  function renderSavedPatterns() {
    var el = $('savedList');
    el.innerHTML = '';
    if (!state.savedPatterns.length) {
      el.innerHTML = '<span style="color:var(--text-muted);font-size:11px;">' + escapeHtml(i18n.t('noSaved')) + '</span>';
      return;
    }
    state.savedPatterns.forEach(function (item, idx) {
      var b = document.createElement('button');
      b.className = 'chip';
      b.textContent = item.query.slice(0, 26);
      b.title = item.query + (item.replace ? ' => ' + item.replace : '') + (i18n.getLang() === 'zh-CN' ? ' (右键删除)' : ' (Right-click to delete)');
      b.onclick = function () {
        state.mode = item.mode || 'regex';
        updateModeUI();
        $('txtQuery').value = item.query;
        $('txtReplace').value = item.replace || '';
        scheduleValidate();
      };
      b.oncontextmenu = function (e) {
        e.preventDefault();
        state.savedPatterns.splice(idx, 1);
        persistStorage('savedPatterns');
        renderSavedPatterns();
      };
      el.appendChild(b);
    });
  }

  function renderBatchProfiles() {
    var sel = $('selBatchProfile');
    sel.innerHTML = '';
    state.batchProfiles.forEach(function (p, i) {
      var opt = document.createElement('option');
      opt.value = String(i);
      opt.textContent = p.name;
      sel.appendChild(opt);
    });
    if (state.batchProfiles.length > 0) {
      $('txtProfileName').value = state.batchProfiles[0].name;
      $('txtBatchRules').value = state.batchProfiles[0].rulesText;
    }
  }

  var loadedPrefs = null;
  var loadedLists = {};

  function currentPrefs() {
    return {
      lang: i18n.getLang(),
      mode: state.mode,
      ignoreCase: $('chkIgnoreCase').checked,
      multiline: $('chkMultiline').checked,
      selectionOnly: $('chkSelectionOnly').checked,
      fullHalf: $('chkFullHalf').checked,
      puncSpace: $('chkPuncSpace').checked,
      scTc: $('chkScTc').checked,
      fuzzyDist: $('selFuzzyDist').value,
      body: $('scopeBody').checked,
      tables: $('scopeTables').checked,
      headers: $('scopeHeaders').checked,
      textBoxes: $('scopeTextBoxes').checked,
      footnotes: $('scopeFootnotes').checked,
      dedupe: $('chkDedupe').checked,
      withLoc: $('chkWithLoc').checked,
      comment: $('txtCommentBody').value,
      hlColor: $('selHlColor').value,
      annoHlColor: $('selAnnoHlColor').value
    };
  }

  function persistStorage(section) {
    if (!loadedPrefs) return;
    var prefs = currentPrefs();
    var updates = {};
    Object.keys(prefs).forEach(function (key) {
      if (prefs[key] !== loadedPrefs[key]) updates[key] = prefs[key];
    });
    var items = {};
    if (Object.keys(updates).length) items.uiPrefs = updates;
    if (section) items[section] = state[section];
    if (!Object.keys(items).length) return;
    // The click handler refreshes the selector before the asynchronous bridge returns.
    var draft = section === 'batchProfiles'
      ? { name: $('txtProfileName').value, rules: $('txtBatchRules').value } : null;
    bridge.call('storage.setBatch', { items: items, expected: loadedLists }).then(function (result) {
      if (result && result.conflict) {
        var key = result.conflict;
        var latest = result.value || [];
        if (!Array.isArray(latest)) throw new Error('Invalid settings list');
        loadedLists[key] = JSON.stringify(result.value);
        state[key] = latest;
        if (key === 'savedPatterns') renderSavedPatterns();
        else {
          renderBatchProfiles();
          $('txtProfileName').value = draft.name;
          $('txtBatchRules').value = draft.rules;
        }
        setStatus(i18n.getLang() === 'zh-CN' ? '其他窗口已修改列表。已刷新，请核对后重试。'
          : 'Another window changed the list. Review the refreshed list and retry.', 'err');
        return;
      }
      if (!result || !result.ok) throw new Error('Settings unavailable');
      loadedPrefs = prefs;
      if (section && section !== 'searchHistory') loadedLists[section] = JSON.stringify(items[section]);
    }).catch(function () {
      setStatus(i18n.getLang() === 'zh-CN' ? '保存失败，请检查本地存储。' : 'Could not save. Check local storage.', 'err');
    });
  }

  function loadStorage() {
    Promise.all([
      bridge.call('storage.get', { key: 'savedPatterns' }),
      bridge.call('storage.get', { key: 'batchProfiles' }),
      bridge.call('storage.get', { key: 'searchHistory' }),
      bridge.call('storage.get', { key: 'uiPrefs' })
    ]).then(function (res) {
      loadedLists.savedPatterns = JSON.stringify(res[0] && res[0].value || null);
      loadedLists.batchProfiles = JSON.stringify(res[1] && res[1].value || null);
      if (res[0] && Array.isArray(res[0].value)) state.savedPatterns = res[0].value;
      if (res[1] && Array.isArray(res[1].value) && res[1].value.length) state.batchProfiles = res[1].value;
      if (res[2] && Array.isArray(res[2].value)) state.searchHistory = res[2].value;
      var p = res[3] && res[3].value;
      if (p) {
        if (p.lang) i18n.setLang(p.lang);
        if (['regex', 'boolean', 'fuzzy', 'formatOnly'].indexOf(p.mode) >= 0) state.mode = p.mode;
        ['selHlColor', 'selAnnoHlColor'].forEach(function (id) {
          var color = id === 'selHlColor' ? p.hlColor : p.annoHlColor;
          if (Array.prototype.some.call($(id).options, function (option) { return option.value === color; })) $(id).value = color;
        });
        if (typeof p.ignoreCase === 'boolean') $('chkIgnoreCase').checked = p.ignoreCase;
        if (typeof p.multiline === 'boolean') $('chkMultiline').checked = p.multiline;
        if (typeof p.selectionOnly === 'boolean') $('chkSelectionOnly').checked = p.selectionOnly;
        if (typeof p.fullHalf === 'boolean') $('chkFullHalf').checked = p.fullHalf;
        if (typeof p.puncSpace === 'boolean') $('chkPuncSpace').checked = p.puncSpace;
        if (typeof p.scTc === 'boolean') $('chkScTc').checked = p.scTc;
        if (p.fuzzyDist !== undefined) $('selFuzzyDist').value = String(p.fuzzyDist);
        if (typeof p.body === 'boolean') $('scopeBody').checked = p.body;
        if (typeof p.tables === 'boolean') $('scopeTables').checked = p.tables;
        if (typeof p.headers === 'boolean') $('scopeHeaders').checked = p.headers;
        if (typeof p.textBoxes === 'boolean') $('scopeTextBoxes').checked = p.textBoxes;
        if (typeof p.footnotes === 'boolean') $('scopeFootnotes').checked = p.footnotes;
        if (typeof p.dedupe === 'boolean') $('chkDedupe').checked = p.dedupe;
        if (typeof p.withLoc === 'boolean') $('chkWithLoc').checked = p.withLoc;
        if (typeof p.comment === 'string') $('txtCommentBody').value = p.comment;
      }
      renderSavedPatterns();
      renderBatchProfiles();
      applyI18n();
      loadedPrefs = currentPrefs();
    }).catch(function () {
      renderSavedPatterns();
      renderBatchProfiles();
      applyI18n();
    });
  }

  function focusSearchInput(id) {
    var input = $(id);
    if (input.disabled) return;
    // A pending syntax hint above Replace can push it out of view after Ctrl+H.
    // Settle that row first so no delayed scroll can override the user's next action.
    if (id === 'txtReplace' && validateTimer !== null) {
      clearTimeout(validateTimer);
      runLiveValidate();
    }
    input.focus();
    input.select();
    // An already focused field can be outside the filter scroller after a wheel gesture.
    if (input.scrollIntoView) input.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  }

  function focusAndAutoFillQuery() {
    function focusQuery() {
      focusSearchInput('txtQuery');
      // Linux WPS can leave keyboard focus in the host when showing a hidden
      // pane, even when the browser's active element is already the query.
      $('queryFocusHint').hidden = bridge.hostType !== 'wps-js' || $('txtQuery').disabled || document.hasFocus();
    }
    document.querySelector('.tab-btn[data-tab="search"]').click();
    if (state.mode !== 'formatOnly') {
      bridge.call('doc.getSelectionText', {}).then(function (r) {
        var sel = (r && r.text || '').trim();
        if (sel && sel.length <= 100 && !/[\r\n\v]/.test(sel)) {
          $('txtQuery').value = sel;
          scheduleValidate();
        }
        focusQuery();
      }).catch(focusQuery);
    }
  }

  function clearTempHighlights(fromShortcut) {
    bridge.call('doc.clearTempHighlights', {}).then(function (r) {
      state.hasTempHighlights = !!(r && r.remainingHighlights);
      if (r && r.count > 0) setStatus(i18n.t('statusClearedHighlight'), 'ok');
      else if (!fromShortcut) setStatus(i18n.t('statusNoHighlights'), 'ok');
    }).catch(reportEditError);
  }

  function bindSearchEnter() {
    var query = $('txtQuery'), replace = $('txtReplace');
    var imePending = false;
    var held = false;
    var releasedAt = null;
    window.addEventListener('blur', function () {
      imePending = held = false;
      releasedAt = null;
    });
    // Focus can move between controls before keyup. Releasing a modifier can
    // also reset the host's repeat flag while Enter is still physically down.
    document.addEventListener('keyup', function (e) {
      if (e.key === 'Enter') {
        held = imePending = false;
        releasedAt = e.timeStamp;
      } else if (e.key === ' ' || e.key === 'Escape' || /^[0-9]$/.test(e.key)) {
        imePending = false;
      }
    }, true);
    // A candidate may close over a different button or result before Enter is
    // released. Check the whole search pane before a row navigates or a button clicks.
    $('pane-search').addEventListener('keydown', function (e) {
      if (e.defaultPrevented) return;
      var target = e.target;
      var editor = target === query || target === replace;
      if (!editor && !target.matches('button, .result-item')) return;
      // Linux WPS can deliver an IME commit as unidentified key 229 + text,
      // then pass the first repeated Enter as a new press without a release.
      if (e.isComposing || e.keyCode === 229) {
        if (e.key === 'Enter' || e.code === 'Enter' || e.code === 'NumpadEnter' ||
            (e.keyCode === 229 && !e.code)) imePending = true;
        if (!editor && e.key === 'Enter') e.preventDefault();
        return;
      }
      if (e.key !== 'Enter') return;
      // X11 may deliver the tail of a repeat as up/down at the same timestamp.
      if (e.timeStamp === releasedAt) { e.preventDefault(); return; }
      var wasHeld = held;
      held = true;
      if (target === query && e.shiftKey && !e.ctrlKey) return;
      if (e.repeat || wasHeld || imePending) {
        e.preventDefault();
        if (imePending && !e.repeat) setStatus(i18n.t('statusReleaseEnter'), '', 'statusReleaseEnter');
        return;
      }
      // Leave an ordinary Enter to the button or result row.
      if (!editor) return;
      e.preventDefault();
      if (target === query) executeSearch();
      else executeReplace(true);
    }, true);
  }

  function bindEvents() {
    // Global Power-User Keyboard Shortcuts
    document.addEventListener('keydown', function (e) {
      if (e.defaultPrevented || e.isComposing || e.keyCode === 229) return;
      var escape = e.key === 'Escape' && !e.repeat && !e.ctrlKey && !e.metaKey && !e.altKey && !e.shiftKey;
      if (helpOpener) {
        if (escape) {
          e.preventDefault();
          closeFeatureHelp();
        }
        return;
      }
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') {
        e.preventDefault();
        document.querySelector('.tab-btn[data-tab="search"]').click();
        focusSearchInput('txtQuery');
      } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'h') {
        e.preventDefault();
        document.querySelector('.tab-btn[data-tab="search"]').click();
        focusSearchInput('txtReplace');
      } else if (e.altKey && e.key.toLowerCase() === 'c') {
        e.preventDefault();
        if (!$('chkIgnoreCase').disabled) {
          $('chkIgnoreCase').checked = !$('chkIgnoreCase').checked;
          setStatus('Ignore Case: ' + ($('chkIgnoreCase').checked ? 'ON' : 'OFF'), 'ok');
        }
      } else if (e.key === 'F3') {
        e.preventDefault();
        stepMatch(e.shiftKey ? -1 : 1);
      } else if (escape && state.hasTempHighlights && $('pane-search').classList.contains('active')) {
        clearTempHighlights(true);
      }
    });

    // Tabs
    var tabs = document.querySelectorAll('.tab-btn');
    function markTab(button, active) {
      button.classList.toggle('active', active);
      button.tabIndex = active ? 0 : -1;
      button.setAttribute('aria-selected', String(active));
      $('pane-' + button.getAttribute('data-tab')).classList.toggle('active', active);
    }
    tabs.forEach(function (btn, index) {
      var tab = btn.getAttribute('data-tab');
      var panel = $('pane-' + tab);
      btn.id = 'tab-' + tab;
      btn.setAttribute('aria-controls', panel.id);
      panel.setAttribute('role', 'tabpanel');
      panel.setAttribute('aria-labelledby', btn.id);
      markTab(btn, btn.classList.contains('active'));
      btn.onclick = function () {
        tabs.forEach(function (b) { markTab(b, b === btn); });
        if (tab === 'extract') updateExtractPreview();
      };
      btn.onkeydown = function (event) {
        if (event.ctrlKey || event.metaKey || event.altKey || event.shiftKey) return;
        var next;
        if (event.key === 'ArrowRight') next = (index + 1) % tabs.length;
        else if (event.key === 'ArrowLeft') next = (index + tabs.length - 1) % tabs.length;
        else if (event.key === 'Home') next = 0;
        else if (event.key === 'End') next = tabs.length - 1;
        else return;
        event.preventDefault();
        tabs[next].click();
        tabs[next].focus();
      };
    });

    // Modes
    document.querySelectorAll('#modePills .mode-pill').forEach(function (btn) {
      btn.onclick = function () {
        state.mode = btn.getAttribute('data-mode');
        updateModeUI();
        persistStorage();
      };
    });

    $('btnLangToggle').onclick = function () {
      i18n.setLang(i18n.getLang() === 'zh-CN' ? 'en-US' : 'zh-CN');
      applyI18n();
      persistStorage();
    };

    document.querySelectorAll('.ctx-help-btn').forEach(function (hb) {
      hb.onclick = function (e) {
        if (e) e.stopPropagation();
        showFeatureHelp(hb.getAttribute('data-help'), hb);
      };
    });
    if ($('btnJumpRegexRef')) $('btnJumpRegexRef').onclick = function () { document.querySelector('.tab-btn[data-tab="regexref"]').click(); };
    if ($('txtRegexFilter')) $('txtRegexFilter').addEventListener('input', renderRegexRefTable);
    if ($('btnInsertRegexQuery')) $('btnInsertRegexQuery').onclick = function () { insertSelectedRegex(true, false); };
    if ($('btnInsertRegexReplace')) $('btnInsertRegexReplace').onclick = function () { insertSelectedRegex(true, true); };
    if ($('selHlColor')) $('selHlColor').onchange = function () {
      if ($('selAnnoHlColor')) $('selAnnoHlColor').value = this.value;
    };
    document.addEventListener('change', function (event) {
      if (event.target.matches('input[type="checkbox"], #selFuzzyDist, #selHlColor, #selAnnoHlColor, #txtCommentBody')) persistStorage();
    });
    if ($('btnCloseHelp')) $('btnCloseHelp').onclick = closeFeatureHelp;
    if ($('helpModal')) $('helpModal').onclick = function (e) { if (e.target === $('helpModal')) closeFeatureHelp(); };

    $('btnSearch').onclick = executeSearch;
    $('btnPrevMatch').onclick = function () { stepMatch(-1); };
    $('btnNextMatch').onclick = function () { stepMatch(1); };

    $('txtQuery').addEventListener('input', scheduleValidate);
    bindSearchEnter();
    $('txtQuery').addEventListener('keydown', function (e) {
      if (e.defaultPrevented || e.isComposing || e.keyCode === 229) return;
      if (e.altKey && (e.key === 'ArrowUp' || e.key === 'ArrowDown')) {
        e.preventDefault();
        cycleSearchHistory(e.key === 'ArrowUp' ? 1 : -1);
      }
    });

    $('btnHighlight').onclick = function () {
      if (!state.matches.length || !resultsCurrent()) return;
      var hlColor = ($('selHlColor') && $('selHlColor').value) || 'yellow';
      bridge.call('doc.highlightMatches', { matches: state.matches, color: hlColor }).then(function (r) {
        var count = (r && r.count) || 0;
        state.hasTempHighlights = count > 0 || !!(r && r.remainingHighlights);
        setStatus(i18n.t('statusDoneHighlight', { n: count }), count === state.matches.length ? 'ok' : 'err');
      }).catch(reportEditError);
    };

    $('btnClearHighlight').onclick = function () { clearTempHighlights(false); };

    $('btnReplaceOne').onclick = function () { executeReplace(true); };
    $('btnReplaceAll').onclick = function () { executeReplace(false); };

    $('btnSavePreset').onclick = function () {
      var q = $('txtQuery').value.trim();
      if (!q) return;
      state.savedPatterns.unshift({ mode: state.mode, query: q, replace: $('txtReplace').value });
      if (state.savedPatterns.length > 30) state.savedPatterns.length = 30;
      persistStorage('savedPatterns');
      renderSavedPatterns();
      setStatus(i18n.getLang() === 'zh-CN' ? '已收藏当前表达式' : 'Pattern saved', 'ok');
    };

    $('btnResetFmt').onclick = function () {
      $('fmtBold').value = 'any';
      $('fmtItalic').value = 'any';
      $('fmtUnderline').value = 'any';
      $('fmtHighlight').value = 'any';
      $('fmtColor').value = '';
      $('fmtStyle').value = '';
      $('fmtFont').value = '';
      $('fmtSizeMin').value = '';
      $('fmtSizeMax').value = '';
      setStatus(i18n.getLang() === 'zh-CN' ? '已重置格式过滤条件' : 'Format filter reset', 'ok');
    };

    // Batch tab
    $('selBatchProfile').onchange = function () {
      var p = state.batchProfiles[parseInt(this.value, 10)];
      if (p) {
        $('txtProfileName').value = p.name;
        $('txtBatchRules').value = p.rulesText;
      }
    };
    $('btnSaveProfile').onclick = function () {
      var isZh = i18n.getLang() === 'zh-CN';
      var name = $('txtProfileName').value.trim() || ((isZh ? '方案 ' : 'Profile ') + (state.batchProfiles.length + 1));
      var rulesText = $('txtBatchRules').value;
      var existing = state.batchProfiles.findIndex(function (p) { return p.name === name; });
      if (existing >= 0) state.batchProfiles[existing].rulesText = rulesText;
      else state.batchProfiles.push({ name: name, rulesText: rulesText });
      persistStorage('batchProfiles');
      renderBatchProfiles();
      setStatus((isZh ? '已保存方案: ' : 'Saved profile: ') + name, 'ok');
    };
    $('btnDelProfile').onclick = function () {
      var isZh = i18n.getLang() === 'zh-CN';
      var idx = parseInt($('selBatchProfile').value, 10);
      if (idx >= 0 && state.batchProfiles.length > 1) {
        if (!confirmChanges(isZh ? '确认删除该清洗方案？' : 'Delete this batch profile?')) return;
        state.batchProfiles.splice(idx, 1);
        persistStorage('batchProfiles');
        renderBatchProfiles();
      }
    };
    $('btnPreviewBatch').onclick = function () {
      resetResults();
      var isZh = i18n.getLang() === 'zh-CN';
      var rules = Replacer.parseBatchRulesText($('txtBatchRules').value);
      bridge.call('doc.extractSegments', getScopeOptions(true)).then(function (resp) {
        var preview = Engine.previewBatchRules((resp && resp.segments) || [], rules);
        state.batchRun = null;
        var box = $('batchSummary');
        box.innerHTML = '';
        var total = 0;
        var sumParts = [];
        preview.summary.forEach(function (s, idx) {
          total += s.count;
          sumParts.push('#' + (idx + 1) + ': ' + s.count);
        });
        var hdr = document.createElement('div');
        hdr.style.fontWeight = '700';
        hdr.style.marginBottom = '4px';
        hdr.style.color = 'var(--primary)';
        hdr.textContent = sumParts.length
          ? ((isZh ? ('预演共 ' + total + ' 处（') : ('Preview: ' + total + ' hit(s) (')) + sumParts.join(' · ') + (isZh ? '）' : ')'))
          : (isZh ? '(无有效规则)' : '(No valid rules)');
        box.appendChild(hdr);

        preview.summary.forEach(function (s, idx) {
          (s.samples || []).forEach(function (sm) {
            var row = document.createElement('div');
            row.className = 'batch-preview-item';
            row.setAttribute('role', 'button');
            row.tabIndex = 0;
            var isDel = !sm.newText;
            var newHtml = isDel
              ? '<span class="pill-del">' + (isZh ? '(删除)' : '(delete)') + '</span>'
              : '<span class="pill-new">' + escapeHtml(sm.newText) + '</span>';
            row.innerHTML = '<span class="batch-rule-tag">#' + (idx + 1) + '</span>' +
              '<span class="batch-loc-tag">' + escapeHtml(formatLocationForUi(sm.locationLabel)) + '</span>' +
              '<span><span class="pill-old">' + escapeHtml(sm.matchText) + '</span> → ' + newHtml + '</span>';
            row.onclick = function () {
              navigateTo(sm);
            };
            row.onkeydown = function (event) {
              if (event.key === 'Enter' || event.key === ' ') {
                event.preventDefault();
                row.click();
              }
            };
            box.appendChild(row);
          });
          if (s.count > (s.samples || []).length) {
            var more = document.createElement('div');
            more.className = 'hint-text';
            more.textContent = isZh ? ('… 规则 #' + (idx + 1) + ' 其余 ' + (s.count - s.samples.length) + ' 处已折叠') : ('… ' + (s.count - s.samples.length) + ' more for rule #' + (idx + 1));
            box.appendChild(more);
          }
        });
        setStatus(isZh ? ('预演完成，共 ' + total + ' 处具体命中') : ('Preview ready: ' + total + ' concrete hit(s)'), 'ok');
      }).catch(function (e) { setStatus(e.message, 'err'); });
    };
    $('btnRunBatch').onclick = function () {
      var isZh = i18n.getLang() === 'zh-CN';
      if (!confirmChanges(isZh ? '确认按当前多条规则执行批量清洗？（合并为单步 Ctrl+Z 撤销）' : 'Run all batch cleaning rules?')) return;
      resetResults();
      var rules = Replacer.parseBatchRulesText($('txtBatchRules').value);
      var totalReplaced = 0;
      var totalSkipped = 0;
      var rows = [];
      var scope = getScopeOptions(true);
      var started = false;
      var chain = bridge.call('doc.beginUndoGroup', { label: '增强搜索批量清洗' }).then(function () { started = true; });
      rules.forEach(function (rule, idx) {
        chain = chain.then(function () {
          if (rule.enabled === false) { rows.push(null); return; }
          return bridge.call('doc.extractSegments', scope).then(function (resp) {
            var res = Engine.runSearch((resp && resp.segments) || [], {
              mode: rule.mode || 'regex', query: rule.query, ignoreCase: !!rule.ignoreCase, multiline: true
            });
            var row = { n: 0, skipped: 0, query: rule.query };
            rows.push(row);
            if (!res.matches.length) return;
            var plan = Engine.buildReplacePlan(res.matches, rule.replace || '');
            return bridge.call('doc.replaceMatches', { replacements: plan, undoLabel: '批量清洗 #' + (idx + 1) }).then(function (r) {
              state.hasTempHighlights = !!(r && r.remainingHighlights);
              row.n = (r && r.count) || 0;
              row.skipped = (r && r.skipped) || 0;
              totalReplaced += row.n;
              totalSkipped += row.skipped;
            });
          });
        });
      });
      chain.then(function () {
        return bridge.call('doc.endUndoGroup', {}).catch(function () {});
      }, function (err) {
        if (!started) throw err;
        return bridge.call('doc.endUndoGroup', {}).catch(function () {}).then(function () { throw err; });
      }).then(function () {
        state.batchRun = rows;
        renderBatchRun();
        setEditCounts(totalReplaced, totalSkipped, false);
      }).catch(reportEditError);
    };
    $('btnExportProfiles').onclick = function () {
      downloadOrSave('enhanced-search-profiles.json', JSON.stringify(state.batchProfiles, null, 2));
    };
    $('btnImportProfiles').onclick = function () { $('fileImportProfiles').click(); };
    $('fileImportProfiles').onchange = function (ev) {
      var file = ev.target.files && ev.target.files[0];
      if (!file) return;
      var reader = new FileReader();
      reader.onload = function () {
        try {
          var arr = JSON.parse(String(reader.result));
          var valid = Array.isArray(arr) ? arr.filter(function (x) { return x && x.name && typeof x.rulesText === 'string'; }) : [];
          if (valid.length) {
            state.batchProfiles = valid;
            persistStorage('batchProfiles');
            renderBatchProfiles();
            setStatus('Imported ' + valid.length + ' profile(s)', 'ok');
          } else {
            setStatus('JSON 无有效方案', 'err');
          }
        } catch (e) { setStatus(e.message, 'err'); }
      };
      reader.readAsText(file);
    };

    // Extract & Annotate
    $('chkDedupe').onchange = updateExtractPreview;
    $('chkWithLoc').onchange = updateExtractPreview;
    $('btnCopyMatches').onclick = function () {
      if (!state.matches.length) return;
      var isZh = i18n.getLang() === 'zh-CN';
      var txt = $('txtExtractPreview').value;
      if (navigator.clipboard && navigator.clipboard.writeText) {
        navigator.clipboard.writeText(txt).then(function () { setStatus(isZh ? '已复制到剪贴板' : 'Copied to clipboard', 'ok'); });
      } else {
        $('txtExtractPreview').select();
        document.execCommand('copy');
        setStatus(isZh ? '已复制到剪贴板' : 'Copied to clipboard', 'ok');
      }
    };
    $('btnExportTxt').onclick = function () {
      if (!state.matches.length) return;
      downloadOrSave('search-matches.txt', Engine.exportMatches(state.matches, 'txt', { dedupe: $('chkDedupe').checked, withLocation: $('chkWithLoc').checked }));
    };
    $('btnExportCsv').onclick = function () {
      if (!state.matches.length) return;
      downloadOrSave('search-matches.csv', Engine.exportMatches(state.matches, 'csv', { dedupe: $('chkDedupe').checked }));
    };

    function runAnnotate(action) {
      var isZh = i18n.getLang() === 'zh-CN';
      if (!state.matches.length) { setStatus(isZh ? '暂无命中项可标注' : 'No matches to annotate', 'err'); return; }
      if (!resultsCurrent()) return;
      if (state.matches.length >= 5) {
        if (!confirmChanges(isZh ? ('确认为全部 ' + state.matches.length + ' 处命中执行批量标注？') : ('Annotate all ' + state.matches.length + ' match(es)?'))) return;
      }
      bridge.call('doc.annotateMatches', { matches: state.matches, action: action }).then(function (r) {
        if (r && r.remainingHighlights != null) state.hasTempHighlights = r.remainingHighlights > 0;
        setEditCounts((r && r.count) || 0, (r && r.skipped) || 0, true);
      }).catch(reportEditError);
    }
    $('btnAnnoBold').onclick = function () { runAnnotate({ type: 'bold' }); };
    $('btnAnnoRed').onclick = function () { runAnnotate({ type: 'color', color: '#DC2626' }); };
    $('btnAnnoBlue').onclick = function () { runAnnotate({ type: 'color', color: '#2563EB' }); };
    $('btnAnnoHl').onclick = function () {
      var c = ($('selAnnoHlColor') && $('selAnnoHlColor').value) || 'yellow';
      runAnnotate({ type: 'highlight', color: c });
    };
    $('btnAnnoComment').onclick = function () {
      var defCmt = i18n.getLang() === 'zh-CN' ? '请复核' : 'Please review';
      runAnnotate({ type: 'comment', comment: $('txtCommentBody').value.trim() || defCmt });
    };

    // Host ribbon shortcut events (COM bridge + WPS PluginStorage/localStorage JSON IPC)
    function dispatchRibbonAction(payload) {
      if (!payload) return;
      if (payload.ts && payload.ts <= state.lastActionTs) return;
      if (payload.ts) state.lastActionTs = payload.ts;
      if (payload.action === 'openBatch') {
        document.querySelector('.tab-btn[data-tab="batch"]').click();
      } else if (payload.action === 'clearHighlights') {
        $('btnClearHighlight').click();
      } else if (payload.action === 'focusSearch') {
        focusAndAutoFillQuery();
      } else if (payload.action === 'openRegexRef') {
        document.querySelector('.tab-btn[data-tab="regexref"]').click();
      }
    }
    bridge.on('ribbon.action', dispatchRibbonAction);

    if (bridge.hostType !== 'wps-js') return;
    var fragment = window.location.hash.slice(1);
    var actionKey = /^es_pending_action_[a-z0-9]+$/.test(fragment) ? fragment : 'es_pending_action';

    // If one store is unavailable, its unclaimed copy may appear on reload.
    // Only retain the last dispatch time in this pane's browser session.
    var receipt = actionKey + '_handled';
    try {
      var last = Number(window.sessionStorage.getItem(receipt));
      if (isFinite(last) && last > 0) state.lastActionTs = last;
    } catch (e) { }

    function consumePendingWpsAction() {
      // Both stores may hold the same command. Drain both before dispatch so a
      // reload cannot replay the other copy. One inaccessible store is harmless.
      var pending = null;
      function take(store) {
        var raw = store.getItem(actionKey);
        if (!raw) return;
        try { store.removeItem(actionKey); }
        catch (e) { store.setItem(actionKey, ''); }
        var item = raw[0] === '{' ? JSON.parse(raw) : { action: raw };
        if (!item || ['openBatch', 'openRegexRef', 'focusSearch', 'clearHighlights'].indexOf(item.action) < 0) return;
        if (item.ts != null && (typeof item.ts !== 'number' || !isFinite(item.ts) || item.ts <= 0)) return;
        if (!pending || (item.ts || 0) > (pending.ts || 0)) pending = item;
      }
      try { take(window.localStorage); } catch (e) { }
      try {
        var app = window.wps || window.Application;
        if (app && app.PluginStorage) take(app.PluginStorage);
      } catch (e) { }
      if (!pending || (pending.ts && pending.ts <= state.lastActionTs)) return;
      if (pending.ts) {
        try { window.sessionStorage.setItem(receipt, String(pending.ts)); } catch (e) { }
      }
      dispatchRibbonAction(pending);
    }
    window.addEventListener('storage', function (e) {
      if (e.key === actionKey && e.newValue) consumePendingWpsAction();
    });
    window.addEventListener('focus', function () {
      $('queryFocusHint').hidden = true;
      consumePendingWpsAction();
    });
    document.addEventListener('visibilitychange', function () { if (!document.hidden) consumePendingWpsAction(); });
    consumePendingWpsAction();
  }

  bindEvents();
  loadStorage();
})();
