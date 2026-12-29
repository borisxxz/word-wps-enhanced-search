use serde::Serialize;

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct MacroDef {
    pub token: &'static str,
    pub pattern: &'static str,
    #[serde(skip_serializing)]
    pub class_inner: Option<&'static str>,
    pub label_zh: &'static str,
    pub label_en: &'static str,
}

#[derive(Serialize)]
#[serde(rename_all = "camelCase")]
pub struct TemplateDef {
    pub id: &'static str,
    pub label_zh: &'static str,
    pub label_en: &'static str,
    pub query: &'static str,
}

pub const MACROS: &[MacroDef] = &[
    MacroDef {
        token: r"\zh",
        pattern: r"[\u{3400}-\u{4dbf}\u{4e00}-\u{9fff}\u{f900}-\u{faff}]",
        class_inner: Some(r"\u{3400}-\u{4dbf}\u{4e00}-\u{9fff}\u{f900}-\u{faff}"),
        label_zh: "中文字符",
        label_en: "Chinese char",
    },
    MacroDef {
        token: r"\punc",
        pattern: r##"[!"#$%&'()*+,\-./:;<=>?@\[\\\]^_`{|}~！“”￥‘’（），、。：；《》？【】……·—～]"##,
        class_inner: Some(r##"!"#$%&'()*+,\-./:;<=>?@\[\\\]^_`{|}~！“”￥‘’（），、。：；《》？【】……·—～"##),
        label_zh: "中英标点",
        label_en: "CN/EN Punct",
    },
    MacroDef {
        token: r"\date",
        pattern: r"(?:\d{4}[-/.年]\d{1,2}[-/.月]\d{1,2}日?)",
        class_inner: None,
        label_zh: "日期",
        label_en: "Date",
    },
    MacroDef {
        token: r"\phone",
        pattern: r"(?:(?<!\d)1[3-9]\d{9}(?!\d))",
        class_inner: None,
        label_zh: "手机号",
        label_en: "CN Phone",
    },
    MacroDef {
        token: r"\email",
        pattern: r"(?:[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,})",
        class_inner: None,
        label_zh: "邮箱",
        label_en: "Email",
    },
    MacroDef {
        token: r"\money",
        pattern: r"(?:[¥$€£￥]\s*(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?|(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?\s*(?:元|万元|亿元|美元|人民币|USD|RMB|CNY))",
        class_inner: None,
        label_zh: "金额",
        label_en: "Amount",
    },
    MacroDef {
        token: r"\bracket",
        pattern: r"(?:\([^()]*\)|（[^（）]*）|【[^【】]*】|\[[^\[\]]*\]|《[^《》]*》|「[^「」]*」)",
        class_inner: None,
        label_zh: "括号内容",
        label_en: "Bracketed",
    },
    MacroDef {
        token: r"\num",
        pattern: r"(?:-?\d+(?:\.\d+)?)",
        class_inner: None,
        label_zh: "数值",
        label_en: "Number",
    },
    MacroDef {
        token: r"\url",
        pattern: r##"(?:https?://[^\s\u{4e00}-\u{9fff}，。；：、（）【】《》"'<>]+)"##,
        class_inner: None,
        label_zh: "网址",
        label_en: "URL",
    },
    MacroDef {
        token: r"\clause",
        pattern: r"(?:第[一二两兩三四五六七八九十百千万萬亿億零〇\d]+[条條章节目節款项項编編篇])",
        class_inner: None,
        label_zh: "条款编号",
        label_en: "CN Clause",
    },
];

pub const TEMPLATES: &[TemplateDef] = &[
    TemplateDef { id: "cn-words", label_zh: "连续中文词", label_en: "Chinese words", query: r"\zh+" },
    TemplateDef { id: "brackets", label_zh: "所有括号内容", label_en: "Bracketed text", query: r"\bracket" },
    TemplateDef { id: "dates", label_zh: "常见日期", label_en: "Dates", query: r"\date" },
    TemplateDef { id: "money", label_zh: "金额数字", label_en: "Monetary amounts", query: r"\money" },
    TemplateDef { id: "clauses", label_zh: "法律/公文条款", label_en: "Clause numbers", query: r"\clause" },
    TemplateDef { id: "phones", label_zh: "中国大陆手机号", label_en: "Phone numbers", query: r"\phone" },
    TemplateDef { id: "emails", label_zh: "电子邮箱", label_en: "Email addresses", query: r"\email" },
    TemplateDef { id: "urls", label_zh: "HTTP 链接", label_en: "URLs", query: r"\url" },
    TemplateDef { id: "dup-spaces", label_zh: "多余连续空格", label_en: "Extra spaces", query: r"[ \t\u{3000}]{2,}" },
    TemplateDef { id: "en-in-cn", label_zh: "中文间的英文/数字", label_en: "Latin/digits in CN", query: r"(?<=\zh)[A-Za-z0-9_\-.]+(?=\zh)" },
];

/// Expands custom macros (\zh, \date, \money...) while respecting character classes `[...]`
/// and normalizing JS-style `\uXXXX` escapes to Rust `\u{XXXX}` for cross-platform profile compatibility.
pub fn expand_macros(pattern: &str) -> String {
    let bytes = pattern.as_bytes();
    let mut out = String::with_capacity(pattern.len() * 2);
    let mut i = 0usize;
    let mut in_class = false;
    let mut class_first = false;

    while i < bytes.len() {
        if bytes[i] == b'\\' {
            let bs_start = i;
            while i < bytes.len() && bytes[i] == b'\\' {
                i += 1;
            }
            let bs_count = i - bs_start;
            let rest = &pattern[i..];

            if bs_count % 2 == 1 {
                // Normalize JS-style \uXXXX -> \u{XXXX} (e.g. imported WPS batch JSON rules)
                if rest.len() >= 5 && rest.as_bytes()[0] == b'u' && rest.as_bytes()[1] != b'{'
                    && rest.as_bytes()[1..5].iter().all(|b| b.is_ascii_hexdigit())
                {
                    out.push_str(&pattern[bs_start..i - 1]);
                    out.push_str(r"\u{");
                    out.push_str(&rest[1..5]);
                    out.push('}');
                    i += 5;
                    class_first = false;
                    continue;
                }

                let mut matched: Option<(usize, &str)> = None;
                for m in MACROS {
                    let name = &m.token[1..];
                    if rest.starts_with(name) {
                        let next_ok = rest[name.len()..]
                            .chars()
                            .next()
                            .map(|c| !(c.is_ascii_alphanumeric() || c == '_'))
                            .unwrap_or(true);
                        if next_ok {
                            if in_class {
                                if let Some(inner) = m.class_inner {
                                    matched = Some((name.len(), inner));
                                }
                            } else {
                                matched = Some((name.len(), m.pattern));
                            }
                            break;
                        }
                    }
                }
                if let Some((name_len, pat)) = matched {
                    out.push_str(&pattern[bs_start..i - 1]);
                    out.push_str(pat);
                    i += name_len;
                    class_first = false;
                    continue;
                }
                // Escaped single char (e.g., \[ or \]): consume next char so it doesn't toggle in_class
                if let Some(next_ch) = rest.chars().next() {
                    out.push_str(&pattern[bs_start..i]);
                    out.push(next_ch);
                    i += next_ch.len_utf8();
                    class_first = false;
                    continue;
                }
            }
            out.push_str(&pattern[bs_start..i]);
            class_first = false;
        } else {
            let ch = pattern[i..].chars().next().unwrap();
            if !in_class && ch == '[' {
                in_class = true;
                class_first = true;
            } else if in_class {
                if ch == '^' && class_first {
                    // Negation right after '[' still allows literal ']' immediately after
                } else if ch == ']' && !class_first {
                    in_class = false;
                } else {
                    class_first = false;
                }
            }
            out.push(ch);
            i += ch.len_utf8();
        }
    }
    out
}
