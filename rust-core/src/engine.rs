use fancy_regex::{Regex, RegexBuilder};
use serde::{Deserialize, Serialize};
use std::collections::{HashMap, HashSet};

use crate::boolean::{compile_boolean_query, match_boolean_paragraph};
use crate::format_filter::{has_active_filter, match_satisfies_format, run_matches, FormatFilter, RunMeta};
use crate::fuzzy::{compile_fuzzy, match_compiled_fuzzy};
use crate::macros::expand_macros;
use crate::replacer::{build_replace_plan, render_replacement, BatchRule, MatchInput};
use crate::sc_tc::NormOptions;

#[derive(Debug, Clone, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SegmentInput {
    pub id: String,
    #[serde(default = "default_body")]
    pub story_type: String,
    #[serde(default)]
    pub location_label: String,
    #[serde(default = "default_page")]
    pub page: i32,
    #[serde(default)]
    pub style_name: String,
    #[serde(default)]
    pub text: String,
    #[serde(default)]
    pub runs: Vec<RunMeta>,
}

fn default_body() -> String { "body".to_string() }
fn default_page() -> i32 { 1 }

#[derive(Debug, Clone, Default, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SearchOptions {
    #[serde(default = "default_mode")]
    pub mode: String,
    #[serde(default)]
    pub query: String,
    #[serde(default)]
    pub ignore_case: bool,
    #[serde(default = "default_true")]
    pub multiline: bool,
    #[serde(default)]
    pub dot_all: bool,
    #[serde(default = "default_true")]
    pub ignore_full_half: bool,
    #[serde(default)]
    pub ignore_punc_space: bool,
    #[serde(default = "default_true")]
    pub sc_tc_equiv: bool,
    #[serde(default)]
    pub fuzzy_distance: usize,
    pub format_filter: Option<FormatFilter>,
}

fn default_mode() -> String { "regex".to_string() }
fn default_true() -> bool { true }

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct SearchMatch {
    pub match_id: String,
    pub segment_id: String,
    pub story_type: String,
    pub location_label: String,
    pub page: i32,
    pub style_name: String,
    /// UTF-16 code unit offset (matches Word/WPS Range & C# string)
    pub start: usize,
    /// UTF-16 code unit offset
    pub end: usize,
    /// UTF-16 code unit length
    pub length: usize,
    pub match_text: String,
    pub before: String,
    pub after: String,
    pub groups: Vec<String>,
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SearchResult {
    pub matches: Vec<SearchMatch>,
    pub total_segments: usize,
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct BatchPreviewSample {
    pub segment_id: String,
    pub location_label: String,
    pub start: usize,
    pub length: usize,
    pub before: String,
    pub match_text: String,
    pub new_text: String,
    pub after: String,
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct BatchPreviewRow {
    pub index: usize,
    pub query: String,
    pub replace: String,
    pub count: usize,
    pub samples: Vec<BatchPreviewSample>,
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct ValidationResult {
    pub valid: bool,
    pub error: String,
    pub expanded: String,
}

fn build_byte_to_utf16(text: &str) -> Vec<usize> {
    let mut map = vec![0usize; text.len() + 1];
    let mut u16_pos = 0usize;
    for (bi, ch) in text.char_indices() {
        map[bi] = u16_pos;
        u16_pos += ch.len_utf16();
        map[bi + ch.len_utf8()] = u16_pos;
    }
    map
}

/// Builds O(1) UTF-16 code-unit -> UTF-8 byte boundary table for fast snippet slicing.
struct Utf16Slicer<'a> {
    text: &'a str,
    total_u16: usize,
    /// For each UTF-16 position `u`, `(start_byte, end_byte)` clamps cleanly away from low surrogates.
    u16_start_byte: Vec<usize>,
    u16_end_byte: Vec<usize>,
}

impl<'a> Utf16Slicer<'a> {
    fn new(text: &'a str) -> Self {
        let mut total_u16 = 0usize;
        let mut u16_start_byte = Vec::with_capacity(text.len() + 1);
        let mut u16_end_byte = Vec::with_capacity(text.len() + 1);
        for (bi, ch) in text.char_indices() {
            let next_b = bi + ch.len_utf8();
            if ch.len_utf16() == 1 {
                u16_start_byte.push(bi);
                u16_end_byte.push(bi);
                total_u16 += 1;
            } else {
                // High surrogate index -> bi; low surrogate index -> start skips to next_b, end clamps back to bi
                u16_start_byte.push(bi);
                u16_end_byte.push(bi);
                u16_start_byte.push(next_b);
                u16_end_byte.push(bi);
                total_u16 += 2;
            }
        }
        u16_start_byte.push(text.len());
        u16_end_byte.push(text.len());
        Self { text, total_u16, u16_start_byte, u16_end_byte }
    }

    fn slice(&self, u16_start: usize, u16_end: usize) -> String {
        if u16_start >= u16_end || self.text.is_empty() || u16_start >= self.total_u16 {
            return String::new();
        }
        let s = u16_start.min(self.total_u16);
        let e = u16_end.min(self.total_u16);
        let bs = self.u16_start_byte[s];
        let be = self.u16_end_byte[e];
        if bs >= be {
            String::new()
        } else {
            self.text[bs..be].to_string()
        }
    }

    fn snippet(&self, u16_start: usize, u16_end: usize, radius: usize) -> (String, String, String) {
        let s0 = u16_start.saturating_sub(radius);
        let e0 = (u16_end + radius).min(self.total_u16);
        let mut before = self.slice(s0, u16_start);
        if s0 > 0 { before = format!("…{}", before); }
        let mid = self.slice(u16_start, u16_end);
        let mut after = self.slice(u16_end, e0);
        if e0 < self.total_u16 { after.push('…'); }
        (before, mid, after)
    }
}

struct CompiledRegex {
    regex: Regex,
    k_group_indices: Vec<usize>,
}

fn split_top_level_alternation(pat: &str) -> Vec<&str> {
    let bytes = pat.as_bytes();
    let mut parts = Vec::new();
    let mut start = 0usize;
    let mut depth = 0usize;
    let mut in_class = false;
    let mut class_first = false;
    let mut i = 0usize;
    while i < bytes.len() {
        if bytes[i] == b'\\' {
            i = (i + 2).min(bytes.len());
            class_first = false;
            continue;
        }
        if !in_class {
            match bytes[i] {
                b'[' => { in_class = true; class_first = true; }
                b'(' => { depth += 1; }
                b')' => { depth = depth.saturating_sub(1); }
                b'|' if depth == 0 => {
                    parts.push(&pat[start..i]);
                    start = i + 1;
                }
                _ => {}
            }
        } else if bytes[i] == b'^' && class_first {
            // stay class_first
        } else if bytes[i] == b']' && !class_first {
            in_class = false;
        } else {
            class_first = false;
        }
        i += 1;
    }
    parts.push(&pat[start..]);
    parts
}

fn find_k_outside_class(branch: &str) -> Result<Option<usize>, String> {
    let bytes = branch.as_bytes();
    let mut depth = 0usize;
    let mut in_class = false;
    let mut class_first = false;
    let mut found: Option<usize> = None;
    let mut i = 0usize;
    while i < bytes.len() {
        if bytes[i] == b'\\' {
            if !in_class && i + 1 < bytes.len() && bytes[i + 1] == b'K' {
                if depth > 0 {
                    return Err(r"\K cannot appear inside parentheses/groups; move \K to top level of branch".to_string());
                }
                if found.is_some() {
                    return Err(r"Multiple \K in the same branch are not supported".to_string());
                }
                found = Some(i);
            }
            i = (i + 2).min(bytes.len());
            class_first = false;
            continue;
        }
        if !in_class {
            match bytes[i] {
                b'[' => { in_class = true; class_first = true; }
                b'(' => { depth += 1; }
                b')' => { depth = depth.saturating_sub(1); }
                _ => {}
            }
        } else if bytes[i] == b'^' && class_first {
        } else if bytes[i] == b']' && !class_first {
            in_class = false;
        } else {
            class_first = false;
        }
        i += 1;
    }
    Ok(found)
}

fn count_capturing_groups(seg: &str) -> usize {
    let bytes = seg.as_bytes();
    let mut count = 0usize;
    let mut in_class = false;
    let mut class_first = false;
    let mut i = 0usize;
    while i < bytes.len() {
        if bytes[i] == b'\\' {
            i = (i + 2).min(bytes.len());
            class_first = false;
            continue;
        }
        if !in_class {
            if bytes[i] == b'[' {
                in_class = true;
                class_first = true;
            } else if bytes[i] == b'(' {
                let is_non_cap = i + 1 < bytes.len() && bytes[i + 1] == b'?' && {
                    // Named groups (?P<name>...) or (?<name>...) ARE capturing!
                    !(seg[i..].starts_with("(?P<") || (i + 2 < bytes.len() && bytes[i + 2] == b'<' && !seg[i..].starts_with("(?<=") && !seg[i..].starts_with("(?<!")))
                };
                if !is_non_cap {
                    count += 1;
                }
            }
        } else if bytes[i] == b'^' && class_first {
        } else if bytes[i] == b']' && !class_first {
            in_class = false;
        } else {
            class_first = false;
        }
        i += 1;
    }
    count
}

fn shift_numeric_backrefs(suffix: &str, threshold_exclusive: usize) -> String {
    let bytes = suffix.as_bytes();
    let mut out = String::with_capacity(suffix.len() + 8);
    let mut in_class = false;
    let mut class_first = false;
    let mut i = 0usize;
    while i < bytes.len() {
        if bytes[i] == b'\\' {
            if !in_class && i + 1 < bytes.len() && bytes[i + 1].is_ascii_digit() && bytes[i + 1] != b'0' {
                let start_d = i + 1;
                let mut end_d = start_d;
                while end_d < bytes.len() && bytes[end_d].is_ascii_digit() {
                    end_d += 1;
                }
                if let Ok(num) = suffix[start_d..end_d].parse::<usize>() {
                    if num > threshold_exclusive {
                        out.push('\\');
                        out.push_str(&(num + 1).to_string());
                        i = end_d;
                        class_first = false;
                        continue;
                    }
                }
            }
            if i + 1 < bytes.len() {
                let ch = suffix[i + 1..].chars().next().unwrap();
                out.push('\\');
                out.push(ch);
                i += 1 + ch.len_utf8();
            } else {
                out.push('\\');
                i += 1;
            }
            class_first = false;
            continue;
        }
        let ch = suffix[i..].chars().next().unwrap();
        if !in_class && ch == '[' { in_class = true; class_first = true; }
        else if in_class {
            if ch == '^' && class_first {}
            else if ch == ']' && !class_first { in_class = false; }
            else { class_first = false; }
        }
        out.push(ch);
        i += ch.len_utf8();
    }
    out
}

fn compile_regex_with_k(pattern: &str, ignore_case: bool, multiline: bool, dot_all: bool) -> Result<(CompiledRegex, String), String> {
    let expanded = expand_macros(pattern);
    let mut flag_prefix = String::new();
    if ignore_case || multiline || dot_all {
        flag_prefix.push_str("(?");
        if ignore_case { flag_prefix.push('i'); }
        if multiline { flag_prefix.push('m'); }
        if dot_all { flag_prefix.push('s'); }
        flag_prefix.push(')');
    }

    let branches = split_top_level_alternation(&expanded);
    let mut any_k = false;
    let mut branch_k = Vec::with_capacity(branches.len());
    for b in &branches {
        let ki = find_k_outside_class(b)?;
        if ki.is_some() { any_k = true; }
        branch_k.push(ki);
    }

    if any_k {
        let mut rebuilt = Vec::with_capacity(branches.len());
        let mut k_indices = Vec::new();
        let mut prior_groups = 0usize;
        for (b, ki) in branches.iter().zip(branch_k.iter()) {
            if let Some(pos) = *ki {
                let prefix = &b[..pos];
                let suffix = &b[pos + 2..];
                let prefix_groups = count_capturing_groups(prefix);
                let shifted_suffix = shift_numeric_backrefs(suffix, prior_groups + prefix_groups);
                // Use an unnamed capturing group (NOT (?P<...>)) because fancy-regex forbids numbered backrefs (\1) when any named group exists!
                let k_idx = prior_groups + prefix_groups + 1;
                k_indices.push(k_idx);
                rebuilt.push(format!("(?:{})({})", prefix, shifted_suffix));
                prior_groups += prefix_groups + 1 + count_capturing_groups(suffix);
            } else {
                rebuilt.push((*b).to_string());
                prior_groups += count_capturing_groups(b);
            }
        }
        let combined = format!("{}(?:{})", flag_prefix, rebuilt.join("|"));
        let re = RegexBuilder::new(&combined)
            .backtrack_limit(100_000)
            .build()
            .map_err(|e| e.to_string())?;
        Ok((CompiledRegex { regex: re, k_group_indices: k_indices }, expanded))
    } else {
        let full = format!("{}{}", flag_prefix, expanded);
        let re = RegexBuilder::new(&full)
            .backtrack_limit(100_000)
            .build()
            .map_err(|e| e.to_string())?;
        Ok((CompiledRegex { regex: re, k_group_indices: Vec::new() }, expanded))
    }
}

pub fn validate_query(opts: &SearchOptions) -> ValidationResult {
    let mode = opts.mode.as_str();
    if mode == "formatOnly" || opts.query.trim().is_empty() {
        return ValidationResult { valid: true, error: String::new(), expanded: String::new() };
    }
    let norm_opts = NormOptions {
        ignore_case: opts.ignore_case,
        ignore_full_half: opts.ignore_full_half,
        ignore_punc_space: opts.ignore_punc_space,
        sc_tc_equiv: opts.sc_tc_equiv,
    };
    match mode {
        "regex" => match compile_regex_with_k(&opts.query, opts.ignore_case, opts.multiline, opts.dot_all) {
            Ok((_, expanded)) => ValidationResult { valid: true, error: String::new(), expanded },
            Err(e) => ValidationResult { valid: false, error: e, expanded: expand_macros(&opts.query) },
        },
        "boolean" => match compile_boolean_query(&opts.query, norm_opts) {
            Ok(_) => ValidationResult { valid: true, error: String::new(), expanded: String::new() },
            Err(e) => ValidationResult { valid: false, error: e, expanded: String::new() },
        },
        "fuzzy" => match compile_fuzzy(&opts.query, norm_opts, opts.fuzzy_distance) {
            Ok(_) => ValidationResult { valid: true, error: String::new(), expanded: String::new() },
            Err(e) => ValidationResult { valid: false, error: e, expanded: String::new() },
        },
        _ => ValidationResult { valid: true, error: String::new(), expanded: String::new() },
    }
}

fn match_regex_paragraph(compiled: &CompiledRegex, text: &str) -> Result<Vec<(usize, usize, Vec<String>)>, String> {
    let mut b2u16: Option<Vec<usize>> = None;
    let mut out = Vec::new();
    let mut pos = 0usize;
    let mut guard = 0usize;
    let has_k = !compiled.k_group_indices.is_empty();

    while pos <= text.len() && guard < 20_000 {
        guard += 1;
        match compiled.regex.captures_from_pos(text, pos) {
            Ok(Some(caps)) => {
                let whole = match caps.get(0) { Some(m) => m, None => break };
                if whole.end() == whole.start() {
                    pos = text[pos..]
                        .chars()
                        .next()
                        .map(|c| pos + c.len_utf8())
                        .unwrap_or(text.len() + 1);
                    continue;
                }
                let map = b2u16.get_or_insert_with(|| build_byte_to_utf16(text));
                if has_k {
                    let mut k_body = None;
                    for &ki in &compiled.k_group_indices {
                        if let Some(m) = caps.get(ki) {
                            k_body = Some(m);
                            break;
                        }
                    }
                    let target = k_body.unwrap_or(whole);
                    if target.end() > target.start() {
                        let mut grps = Vec::new();
                        for gi in 1..caps.len() {
                            if compiled.k_group_indices.contains(&gi) { continue; }
                            grps.push(caps.get(gi).map(|m| m.as_str().to_string()).unwrap_or_default());
                        }
                        out.push((map[target.start()], map[target.end()], grps));
                    }
                } else {
                    let mut grps = Vec::new();
                    for gi in 1..caps.len() {
                        grps.push(caps.get(gi).map(|m| m.as_str().to_string()).unwrap_or_default());
                    }
                    out.push((map[whole.start()], map[whole.end()], grps));
                }
                pos = whole.end();
            }
            Ok(None) => break,
            Err(e) => return Err(format!("正则表达式回溯超限或执行异常 (请简化嵌套量词): {}", e)),
        }
    }
    Ok(out)
}

pub fn run_search(segments: &[SegmentInput], opts: &SearchOptions) -> Result<SearchResult, String> {
    let mode = opts.mode.as_str();
    let fmt = opts.format_filter.as_ref();

    let norm_opts = NormOptions {
        ignore_case: opts.ignore_case,
        ignore_full_half: opts.ignore_full_half,
        ignore_punc_space: opts.ignore_punc_space,
        sc_tc_equiv: opts.sc_tc_equiv,
    };

    let compiled_re = if mode == "regex" {
        if opts.query.is_empty() && !has_active_filter(fmt) {
            return Ok(SearchResult { matches: Vec::new(), total_segments: segments.len() });
        }
        if !opts.query.is_empty() {
            Some(compile_regex_with_k(&opts.query, opts.ignore_case, opts.multiline, opts.dot_all)?.0)
        } else {
            None
        }
    } else {
        None
    };

    let bool_ast = if mode == "boolean" {
        if opts.query.trim().is_empty() {
            return Ok(SearchResult { matches: Vec::new(), total_segments: segments.len() });
        }
        Some(compile_boolean_query(&opts.query, norm_opts)?)
    } else {
        None
    };

    let compiled_fuzzy = if mode == "fuzzy" {
        if opts.query.trim().is_empty() {
            return Ok(SearchResult { matches: Vec::new(), total_segments: segments.len() });
        }
        Some(compile_fuzzy(&opts.query, norm_opts, opts.fuzzy_distance)?)
    } else {
        None
    };

    let mut results = Vec::new();

    for seg in segments {
        if seg.text.is_empty() {
            continue;
        }

        let raw_spans: Vec<(usize, usize, Vec<String>)> = if mode == "formatOnly"
            || (opts.query.is_empty() && has_active_filter(fmt))
        {
            // Merge contiguous matching runs so a bold phrase isn't fragmented into per-word hits
            let mut merged: Vec<(usize, usize, Vec<String>)> = Vec::new();
            if let Some(f) = fmt {
                let style_ok = f.style_name.as_deref()
                    .map(|ws| ws.trim().is_empty() || seg.style_name.to_lowercase().contains(&ws.trim().to_lowercase()))
                    .unwrap_or(true);
                if style_ok {
                    for r in &seg.runs {
                        if r.end > r.start && run_matches(r, f) {
                            if let Some(last) = merged.last_mut() {
                                if r.start <= last.1 {
                                    last.1 = last.1.max(r.end);
                                    continue;
                                }
                            }
                            merged.push((r.start, r.end, Vec::new()));
                        }
                    }
                }
            }
            merged
        } else if let Some(ref re) = compiled_re {
            match_regex_paragraph(re, &seg.text)?
        } else if let Some(ref ast) = bool_ast {
            match_boolean_paragraph(ast, &seg.text, norm_opts)
                .into_iter()
                .map(|(s, e)| (s, e, Vec::new()))
                .collect()
        } else if let Some(ref fz) = compiled_fuzzy {
            match_compiled_fuzzy(fz, &seg.text, norm_opts)?
                .into_iter()
                .map(|(s, e)| (s, e, Vec::new()))
                .collect()
        } else {
            Vec::new()
        };

        if raw_spans.is_empty() {
            continue;
        }

        let mut slicer: Option<Utf16Slicer> = None;
        for (u16_s, u16_e, groups) in raw_spans {
            if u16_e <= u16_s {
                continue;
            }
            if mode != "formatOnly" && !match_satisfies_format(&seg.style_name, &seg.runs, u16_s, u16_e, fmt) {
                continue;
            }
            let sl = slicer.get_or_insert_with(|| Utf16Slicer::new(&seg.text));
            let (before, mid, after) = sl.snippet(u16_s, u16_e, 26);
            let idx = results.len();
            results.push(SearchMatch {
                match_id: format!("{}:{}:{}:{}", seg.id, u16_s, u16_e, idx),
                segment_id: seg.id.clone(),
                story_type: seg.story_type.clone(),
                location_label: if seg.location_label.is_empty() { seg.id.clone() } else { seg.location_label.clone() },
                page: seg.page,
                style_name: seg.style_name.clone(),
                start: u16_s,
                end: u16_e,
                length: u16_e - u16_s,
                match_text: mid,
                before,
                after,
                groups,
            });
        }
    }

    Ok(SearchResult {
        matches: results,
        total_segments: segments.len(),
    })
}

pub fn preview_batch_rules(segments: &[SegmentInput], rules: &[BatchRule]) -> Result<Vec<BatchPreviewRow>, String> {
    let mut working: Vec<SegmentInput> = segments.to_vec();
    let seg_index: HashMap<String, usize> = working
        .iter()
        .enumerate()
        .map(|(i, s)| (s.id.clone(), i))
        .collect();
    let mut summary = Vec::new();

    for (idx, rule) in rules.iter().enumerate() {
        if !rule.enabled || rule.query.is_empty() {
            summary.push(BatchPreviewRow {
                index: idx,
                query: rule.query.clone(),
                replace: rule.replace.clone(),
                count: 0,
                samples: Vec::new(),
            });
            continue;
        }
        let res = run_search(
            &working,
            &SearchOptions {
                mode: rule.mode.clone(),
                query: rule.query.clone(),
                ignore_case: rule.ignore_case,
                multiline: true,
                ..Default::default()
            },
        )?;
        let inputs: Vec<MatchInput> = res
            .matches
            .iter()
            .map(|m| MatchInput {
                segment_id: m.segment_id.clone(),
                start: m.start,
                end: m.end,
                match_text: m.match_text.clone(),
                groups: m.groups.clone(),
            })
            .collect();
        let samples: Vec<BatchPreviewSample> = res
            .matches
            .iter()
            .zip(inputs.iter())
            .enumerate()
            .take(30)
            .map(|(mi, (m, inp))| BatchPreviewSample {
                segment_id: m.segment_id.clone(),
                location_label: m.location_label.clone(),
                start: m.start,
                length: m.length,
                before: m.before.clone(),
                match_text: m.match_text.clone(),
                new_text: render_replacement(&rule.replace, inp, mi),
                after: m.after.clone(),
            })
            .collect();
        let plan = build_replace_plan(&inputs, &rule.replace);

        // Group replacements by segment_id (already sorted DESC by start within each segment)
        let mut by_seg: HashMap<&str, Vec<&crate::replacer::ReplaceItem>> = HashMap::new();
        for item in &plan {
            by_seg.entry(item.segment_id.as_str()).or_default().push(item);
        }
        for (seg_id, mut items) in by_seg {
            if let Some(&wi) = seg_index.get(seg_id) {
                items.sort_by_key(|it| it.start);
                let sl = Utf16Slicer::new(&working[wi].text);
                let mut rebuilt = String::with_capacity(working[wi].text.len());
                let mut cursor = 0usize;
                for it in items {
                    if it.start >= cursor && it.end <= sl.total_u16 {
                        rebuilt.push_str(&sl.slice(cursor, it.start));
                        rebuilt.push_str(&it.new_text);
                        cursor = it.end;
                    }
                }
                rebuilt.push_str(&sl.slice(cursor, sl.total_u16));
                working[wi].text = rebuilt;
            }
        }
        summary.push(BatchPreviewRow {
            index: idx,
            query: rule.query.clone(),
            replace: rule.replace.clone(),
            count: plan.len(),
            samples,
        });
    }
    Ok(summary)
}

fn sanitize_csv_cell(v: &str) -> String {
    let trimmed = v.trim_start();
    let needs_guard = matches!(trimmed.as_bytes().first(), Some(b'=') | Some(b'+') | Some(b'-') | Some(b'@'));
    let safe = if needs_guard { format!("'{}", v) } else { v.to_string() };
    format!("\"{}\"", safe.replace('"', "\"\""))
}

pub fn export_matches(matches: &[SearchMatch], format: &str, dedupe: bool, with_location: bool) -> String {
    let mut seen = HashSet::new();
    let list: Vec<&SearchMatch> = matches
        .iter()
        .filter(|m| !dedupe || seen.insert(m.match_text.clone()))
        .collect();

    if format == "csv" {
        let mut rows = vec!["Location,Page,Match,Context".to_string()];
        for m in list {
            let ctx = format!("{}{}{}", m.before, m.match_text, m.after);
            rows.push(format!(
                "{},{},{},{}",
                sanitize_csv_cell(&m.location_label),
                sanitize_csv_cell(&m.page.to_string()),
                sanitize_csv_cell(&m.match_text),
                sanitize_csv_cell(&ctx)
            ));
        }
        return rows.join("\r\n");
    }

    list.iter()
        .map(|m| {
            if with_location {
                format!("[{} P{}] {}", m.location_label, m.page, m.match_text)
            } else {
                m.match_text.clone()
            }
        })
        .collect::<Vec<_>>()
        .join("\r\n")
}
