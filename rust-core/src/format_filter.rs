use serde::Deserialize;

#[derive(Debug, Clone, Default, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RunMeta {
    pub start: usize,
    pub end: usize,
    #[serde(default)]
    pub bold: bool,
    #[serde(default)]
    pub italic: bool,
    #[serde(default)]
    pub underline: bool,
    #[serde(default)]
    pub color: String,
    #[serde(default)]
    pub highlight: String,
    #[serde(default)]
    pub font_name: String,
    #[serde(default)]
    pub font_size: f64,
}

#[derive(Debug, Clone, Default, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct FormatFilter {
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub underline: Option<bool>,
    pub color: Option<String>,
    pub highlight: Option<String>,
    pub font_name: Option<String>,
    pub style_name: Option<String>,
    pub font_size_min: Option<f64>,
    pub font_size_max: Option<f64>,
}

fn normalize_color(c: &str) -> String {
    let s = c.trim().to_ascii_uppercase();
    let hex = s.strip_prefix('#').unwrap_or(&s);
    if hex.len() == 3 && hex.chars().all(|ch| ch.is_ascii_hexdigit()) {
        let mut exp = String::with_capacity(7);
        exp.push('#');
        for ch in hex.chars() {
            exp.push(ch);
            exp.push(ch);
        }
        return exp;
    }
    if hex.len() == 6 && hex.chars().all(|ch| ch.is_ascii_hexdigit()) {
        return format!("#{}", hex);
    }
    s
}

fn is_active_hl(hl: Option<&str>) -> bool {
    hl.map(|s| {
        let t = s.trim();
        !t.is_empty() && !t.eq_ignore_ascii_case("any")
    })
    .unwrap_or(false)
}

pub fn has_active_filter(f: Option<&FormatFilter>) -> bool {
    let Some(f) = f else { return false };
    f.bold.is_some()
        || f.italic.is_some()
        || f.underline.is_some()
        || f.color.as_deref().map(|s| !s.trim().is_empty()).unwrap_or(false)
        || is_active_hl(f.highlight.as_deref())
        || f.font_name.as_deref().map(|s| !s.trim().is_empty()).unwrap_or(false)
        || f.style_name.as_deref().map(|s| !s.trim().is_empty()).unwrap_or(false)
        || f.font_size_min.is_some()
        || f.font_size_max.is_some()
}

pub fn run_matches(r: &RunMeta, f: &FormatFilter) -> bool {
    if let Some(b) = f.bold { if r.bold != b { return false; } }
    if let Some(it) = f.italic { if r.italic != it { return false; } }
    if let Some(ul) = f.underline { if r.underline != ul { return false; } }

    if let Some(ref want_c) = f.color {
        let wc = normalize_color(want_c);
        if !wc.is_empty() {
            let rc = normalize_color(&r.color);
            if wc == "COLORED" {
                if rc.is_empty() || rc == "#000000" || rc == "AUTO" {
                    return false;
                }
            } else if rc != wc {
                return false;
            }
        }
    }

    if let Some(ref want_hl) = f.highlight {
        let wh = want_hl.trim().to_ascii_lowercase();
        if !wh.is_empty() && wh != "any" {
            let rh = r.highlight.trim().to_ascii_lowercase();
            if wh == "highlighted" {
                if rh.is_empty() || rh == "none" || rh == "0" || rh == "nohighlight" {
                    return false;
                }
            } else if wh == "none" {
                if !rh.is_empty() && rh != "none" && rh != "0" && rh != "nohighlight" {
                    return false;
                }
            } else if rh != wh {
                return false;
            }
        }
    }

    if let Some(ref want_fn) = f.font_name {
        let wfn = want_fn.trim().to_lowercase();
        if !wfn.is_empty() && !r.font_name.to_lowercase().contains(&wfn) {
            return false;
        }
    }

    if let Some(min_sz) = f.font_size_min {
        if r.font_size <= 0.0 || r.font_size < min_sz { return false; }
    }
    if let Some(max_sz) = f.font_size_max {
        if r.font_size <= 0.0 || r.font_size > max_sz { return false; }
    }
    true
}

pub fn match_satisfies_format(
    style_name: &str,
    runs: &[RunMeta],
    start_u16: usize,
    end_u16: usize,
    filter: Option<&FormatFilter>,
) -> bool {
    if !has_active_filter(filter) {
        return true;
    }
    let f = filter.unwrap();

    if let Some(ref want_st) = f.style_name {
        let ws = want_st.trim().to_lowercase();
        if !ws.is_empty() && !style_name.to_lowercase().contains(&ws) {
            return false;
        }
    }

    let needs_run = f.bold.is_some()
        || f.italic.is_some()
        || f.underline.is_some()
        || f.color.as_deref().map(|s| !s.trim().is_empty()).unwrap_or(false)
        || is_active_hl(f.highlight.as_deref())
        || f.font_name.as_deref().map(|s| !s.trim().is_empty()).unwrap_or(false)
        || f.font_size_min.is_some()
        || f.font_size_max.is_some();

    if !needs_run {
        return true;
    }

    let span_len = end_u16.saturating_sub(start_u16);
    if span_len == 0 {
        return false;
    }

    // Require majority (>=50%) span coverage instead of letting a single 1-char edge overlap pass
    let mut matched_len = 0usize;
    let mut covered_len = 0usize;
    for r in runs {
        let os = r.start.max(start_u16);
        let oe = r.end.min(end_u16);
        if oe > os {
            let ov = oe - os;
            covered_len += ov;
            if run_matches(r, f) {
                matched_len += ov;
            }
        }
    }
    if covered_len == 0 {
        return false;
    }
    matched_len * 2 >= covered_len
}
