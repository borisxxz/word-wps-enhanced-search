use serde::{Deserialize, Serialize};
use crate::sc_tc::{cn_to_en_punc, en_to_cn_punc, to_full_width, to_half_width};

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct MatchInput {
    pub segment_id: String,
    pub start: usize,
    pub end: usize,
    pub match_text: String,
    #[serde(default)]
    pub groups: Vec<String>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct ReplaceItem {
    pub segment_id: String,
    pub start: usize,
    pub end: usize,
    pub old_text: String,
    pub new_text: String,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct BatchRule {
    #[serde(default = "default_true")]
    pub enabled: bool,
    #[serde(default = "default_regex")]
    pub mode: String,
    pub query: String,
    #[serde(default)]
    pub replace: String,
    #[serde(default)]
    pub ignore_case: bool,
}

fn default_true() -> bool { true }
fn default_regex() -> String { "regex".to_string() }

fn cn_digit(c: char) -> Option<u64> {
    match c {
        '零' | '〇' => Some(0),
        '一' | '壹' => Some(1),
        '二' | '两' | '兩' | '贰' | '貳' => Some(2),
        '三' | '叁' | '參' => Some(3),
        '四' | '肆' => Some(4),
        '五' | '伍' => Some(5),
        '六' | '陆' | '陸' => Some(6),
        '七' | '柒' => Some(7),
        '八' | '捌' => Some(8),
        '九' | '玖' => Some(9),
        _ => None,
    }
}

fn cn_unit(c: char) -> Option<u64> {
    match c {
        '十' | '拾' => Some(10),
        '百' | '佰' => Some(100),
        '千' | '仟' => Some(1000),
        '万' | '萬' => Some(10_000),
        '亿' | '億' => Some(100_000_000),
        _ => None,
    }
}

fn convert_cn_token(tok: &str) -> String {
    let chars: Vec<char> = tok.chars().collect();
    if chars.iter().all(|&c| cn_digit(c).is_some()) {
        return chars
            .iter()
            .map(|&c| char::from_digit(cn_digit(c).unwrap() as u32, 10).unwrap())
            .collect();
    }
    let mut total = 0u64;
    let mut section = 0u64;
    let mut number = 0u64;
    let mut has_digit = false;
    for (idx, &ch) in chars.iter().enumerate() {
        if let Some(d) = cn_digit(ch) {
            number = d;
            has_digit = true;
        } else if let Some(u) = cn_unit(ch) {
            if u >= 10_000 {
                let sec_val = section.saturating_add(number);
                let base = if sec_val == 0 && !has_digit { 1 } else { sec_val };
                if u == 100_000_000 {
                    total = total.saturating_add(base).saturating_mul(u);
                } else {
                    total = total.saturating_add(base.saturating_mul(u));
                }
                section = 0;
            } else {
                if number == 0 && u == 10 && (idx == 0 || matches!(chars[idx - 1], '零' | '〇' | '百' | '佰' | '千' | '仟' | '万' | '萬' | '亿' | '億')) {
                    number = 1;
                } else if !has_digit && idx == 0 {
                    number = 1;
                }
                section = section.saturating_add(number.saturating_mul(u));
            }
            number = 0;
            has_digit = false;
        }
    }
    total.saturating_add(section).saturating_add(number).to_string()
}

pub fn chinese_num_to_arabic(input: &str) -> String {
    let mut out = String::with_capacity(input.len());
    let mut buf = String::new();
    for ch in input.chars() {
        if cn_digit(ch).is_some() || cn_unit(ch).is_some() {
            buf.push(ch);
        } else {
            if !buf.is_empty() {
                out.push_str(&convert_cn_token(&buf));
                buf.clear();
            }
            out.push(ch);
        }
    }
    if !buf.is_empty() {
        out.push_str(&convert_cn_token(&buf));
    }
    out
}

fn to_title_case(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    let mut cap_next = true;
    for ch in s.chars() {
        if ch.is_ascii_alphabetic() {
            if cap_next {
                out.push(ch.to_ascii_uppercase());
                cap_next = false;
            } else {
                out.push(ch.to_ascii_lowercase());
            }
        } else {
            cap_next = !ch.is_ascii_alphanumeric();
            out.push(ch);
        }
    }
    out
}

fn unescape_template_single_pass(template: &str) -> String {
    let mut out = String::with_capacity(template.len());
    let mut it = template.chars();
    while let Some(ch) = it.next() {
        if ch == '\\' {
            match it.next() {
                Some('t') => out.push('\t'),
                Some('n') => out.push('\n'),
                Some('r') => out.push('\r'),
                Some('\\') => out.push('\\'),
                Some(other) => {
                    out.push('\\');
                    out.push(other);
                }
                None => out.push('\\'),
            }
        } else {
            out.push(ch);
        }
    }
    out
}

fn parse_digits_prefix(s: &str) -> Option<(usize, usize)> {
    let len = s.bytes().take_while(|b| b.is_ascii_digit()).count();
    if len == 0 {
        return None;
    }
    s[..len].parse::<usize>().ok().map(|v| (v, len))
}

pub fn render_replacement(template: &str, m: &MatchInput, index0: usize) -> String {
    let tpl = unescape_template_single_pass(template);
    let get_group = |n: usize| -> &str {
        if n == 0 {
            &m.match_text
        } else {
            m.groups.get(n - 1).map(|s| s.as_str()).unwrap_or("")
        }
    };

    let bytes = tpl.as_bytes();
    let mut out = String::with_capacity(tpl.len() + 16);
    let mut i = 0;

    while i < bytes.len() {
        if bytes[i] != b'$' {
            let ch = tpl[i..].chars().next().unwrap();
            out.push(ch);
            i += ch.len_utf8();
            continue;
        }
        let rest = &tpl[i..];
        if rest.starts_with("$$") {
            out.push('$');
            i += 2;
            continue;
        }
        if rest.starts_with("$&") {
            out.push_str(get_group(0));
            i += 2;
            continue;
        }

        // ${n} explicit multi-digit group
        if let Some(after_brace) = rest.strip_prefix("${") {
            if let Some((gn, dlen)) = parse_digits_prefix(after_brace) {
                if after_brace[dlen..].starts_with('}') {
                    out.push_str(get_group(gn));
                    i += 2 + dlen + 1;
                    continue;
                }
            }
        }

        // $h(n) / $f(n) / $y2z(n) / $z2y(n) / $c2n(n) with multi-digit group support
        let mut matched_fn = false;
        for &(fname, kind) in &[("$h(", 1), ("$f(", 2), ("$y2z(", 3), ("$z2y(", 4), ("$c2n(", 5)] {
            if let Some(after) = rest.strip_prefix(fname) {
                if let Some((gn, dlen)) = parse_digits_prefix(after) {
                    if after[dlen..].starts_with(')') {
                        let val = get_group(gn);
                        match kind {
                            1 => out.push_str(&to_half_width(val)),
                            2 => out.push_str(&to_full_width(val)),
                            3 => out.push_str(&en_to_cn_punc(val)),
                            4 => out.push_str(&cn_to_en_punc(val)),
                            _ => out.push_str(&chinese_num_to_arabic(val)),
                        }
                        i += fname.len() + dlen + 1;
                        matched_fn = true;
                        break;
                    }
                }
            }
        }
        if matched_fn {
            continue;
        }

        // $i or $i(start) or $i(start,step)
        if let Some(after_i) = rest.strip_prefix("$i") {
            if let Some(paren_rest) = after_i.strip_prefix('(') {
                if let Some(close_idx) = paren_rest.find(')') {
                    let inner = &paren_rest[..close_idx];
                    let parts: Vec<&str> = inner.split(',').map(|s| s.trim()).collect();
                    if let Ok(start_num) = parts[0].parse::<i64>() {
                        let step_num = parts.get(1).and_then(|s| s.parse::<i64>().ok()).unwrap_or(1);
                        out.push_str(&(start_num + (index0 as i64) * step_num).to_string());
                        i += 3 + close_idx + 1;
                        continue;
                    }
                }
            }
            out.push_str(&(1 + index0).to_string());
            i += 2;
            continue;
        }

        // $U<n>, $L<n>, $T<n>
        if rest.len() >= 3 && matches!(bytes[i + 1], b'U' | b'L' | b'T') {
            if let Some((gn, dlen)) = parse_digits_prefix(&rest[2..]) {
                let gv = get_group(gn);
                match bytes[i + 1] {
                    b'U' => out.push_str(&gv.to_uppercase()),
                    b'L' => out.push_str(&gv.to_lowercase()),
                    _ => out.push_str(&to_title_case(gv)),
                }
                i += 2 + dlen;
                continue;
            }
        }

        // $0..$99 (prefer 2-digit group only when that group actually exists)
        if rest.len() >= 2 && bytes[i + 1].is_ascii_digit() {
            if rest.len() >= 3 && bytes[i + 2].is_ascii_digit() {
                let two = ((bytes[i + 1] - b'0') as usize) * 10 + ((bytes[i + 2] - b'0') as usize);
                if two <= m.groups.len() {
                    out.push_str(get_group(two));
                    i += 3;
                    continue;
                }
            }
            out.push_str(get_group((bytes[i + 1] - b'0') as usize));
            i += 2;
            continue;
        }

        out.push('$');
        i += 1;
    }

    out
}

pub fn build_replace_plan(matches: &[MatchInput], template: &str) -> Vec<ReplaceItem> {
    let mut items: Vec<ReplaceItem> = matches
        .iter()
        .enumerate()
        .map(|(idx, m)| ReplaceItem {
            segment_id: m.segment_id.clone(),
            start: m.start,
            end: m.end,
            old_text: m.match_text.clone(),
            new_text: render_replacement(template, m, idx),
        })
        .collect();

    items.sort_by(|a, b| {
        a.segment_id
            .cmp(&b.segment_id)
            .then_with(|| b.start.cmp(&a.start))
    });
    items
}

pub fn parse_batch_rules_text(raw: &str) -> Vec<BatchRule> {
    let mut rules = Vec::new();
    for line in raw.lines() {
        let trimmed_start = line.trim_start();
        if trimmed_start.is_empty() || trimmed_start.starts_with('#') {
            continue;
        }
        let bytes = trimmed_start.as_bytes();
        let mut split_idx = None;
        for j in 0..bytes.len().saturating_sub(1) {
            if bytes[j] == b'=' && bytes[j + 1] == b'>' {
                // Count consecutive backslashes immediately before `=>` (odd = escaped, even = separator)
                let mut bs = 0usize;
                let mut k = j;
                while k > 0 && bytes[k - 1] == b'\\' {
                    bs += 1;
                    k -= 1;
                }
                if bs % 2 == 0 {
                    split_idx = Some(j);
                    break;
                }
            }
        }
        if let Some(idx) = split_idx {
            let q = trimmed_start[..idx].replace("\\=>", "=>").trim_end().to_string();
            let raw_r = &trimmed_start[idx + 2..];
            let r_untrimmed = raw_r.strip_prefix(' ').unwrap_or(raw_r);
            let r = r_untrimmed.replace("\\=>", "=>");
            rules.push(BatchRule {
                enabled: true,
                mode: "regex".to_string(),
                query: q,
                replace: r,
                ignore_case: false,
            });
        } else {
            rules.push(BatchRule {
                enabled: true,
                mode: "regex".to_string(),
                query: trimmed_start.replace("\\=>", "=>").trim_end().to_string(),
                replace: String::new(),
                ignore_case: false,
            });
        }
    }
    rules
}
