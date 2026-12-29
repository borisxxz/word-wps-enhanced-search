use fancy_regex::{Regex, RegexBuilder};
use crate::sc_tc::{map_char_span_to_utf16, normalize_with_utf16_map, NormOptions};

const MAX_FUZZY_NEEDLE_LEN: usize = 128;

fn escape_regex_char(ch: char) -> String {
    match ch {
        '.' | '*' | '+' | '?' | '^' | '$' | '{' | '}' | '(' | ')' | '|' | '[' | ']' | '\\' => {
            format!("\\{}", ch)
        }
        _ => ch.to_string(),
    }
}

fn wildcard_to_regex_source(query: &str) -> String {
    let chars: Vec<char> = query.chars().collect();
    let mut out = String::new();
    let mut i = 0;
    while i < chars.len() {
        if chars[i] == '\\' && i + 1 < chars.len() {
            out.push_str(&escape_regex_char(chars[i + 1]));
            i += 2;
        } else if chars[i] == '*' {
            // Collapse consecutive '*' so a*****b never causes exponential backtracking
            while i + 1 < chars.len() && chars[i + 1] == '*' {
                i += 1;
            }
            out.push_str(".*?");
            i += 1;
        } else if chars[i] == '?' {
            out.push('.');
            i += 1;
        } else {
            out.push_str(&escape_regex_char(chars[i]));
            i += 1;
        }
    }
    out
}

/// Banded Ukkonen Levenshtein distance using caller-provided scratch buffers (zero heap alloc per window).
pub fn levenshtein_bounded_banded(
    a: &[char],
    b: &[char],
    max_dist: usize,
    prev: &mut Vec<usize>,
    curr: &mut Vec<usize>,
) -> usize {
    let la = a.len();
    let lb = b.len();
    if la.abs_diff(lb) > max_dist {
        return max_dist + 1;
    }
    let inf = max_dist + 1;
    if prev.len() <= lb {
        prev.resize(lb + 1, inf);
        curr.resize(lb + 1, inf);
    }
    let j_init = lb.min(max_dist);
    for j in 0..=j_init {
        prev[j] = j;
    }
    for j in (j_init + 1)..=lb {
        prev[j] = inf;
    }

    for i in 1..=la {
        let j_lo = i.saturating_sub(max_dist).max(1);
        let j_hi = (i + max_dist).min(lb);
        curr[0] = if i <= max_dist { i } else { inf };
        if j_lo > 1 {
            curr[j_lo - 1] = inf;
        }
        let mut row_min = curr[0];

        for j in j_lo..=j_hi {
            let cost = if a[i - 1] == b[j - 1] { 0 } else { 1 };
            let del = prev[j].saturating_add(1);
            let ins = curr[j - 1].saturating_add(1);
            let sub = prev[j - 1].saturating_add(cost);
            let v = del.min(ins).min(sub).min(inf);
            curr[j] = v;
            if v < row_min {
                row_min = v;
            }
        }
        if j_hi < lb {
            curr[j_hi + 1] = inf;
        }
        if row_min > max_dist {
            return inf;
        }
        std::mem::swap(prev, curr);
    }
    prev[lb]
}

/// Precompiled fuzzy matcher hoisted outside the per-paragraph loop.
pub enum CompiledFuzzy {
    Empty,
    Wildcard(Regex),
    Exact(Vec<char>),
    Levenshtein {
        needle: Vec<char>,
        max_dist: usize,
        /// Pigeonhole disjoint chunks: any match within max_dist MUST contain >= 1 chunk verbatim.
        chunks: Vec<Vec<char>>,
    },
}

pub fn compile_fuzzy(query: &str, opts: NormOptions, fuzzy_distance: usize) -> Result<CompiledFuzzy, String> {
    let has_wildcard = query.contains('*') || query.contains('?');
    let has_escape = query.contains('\\');

    if has_wildcard || has_escape || fuzzy_distance == 0 {
        let mut norm_q = String::new();
        let mut has_unescaped_wc = false;
        let mut it = query.chars();
        while let Some(ch) = it.next() {
            if ch == '\\' {
                if let Some(nx) = it.next() {
                    if nx == '*' || nx == '?' || nx == '\\' {
                        norm_q.push('\\');
                        norm_q.push(nx);
                    } else {
                        for nc in normalize_with_utf16_map(&nx.to_string(), opts).chars {
                            norm_q.push(nc);
                        }
                    }
                }
                continue;
            }
            if ch == '*' || ch == '?' {
                has_unescaped_wc = true;
                norm_q.push(ch);
            } else {
                let s = ch.to_string();
                for nc in normalize_with_utf16_map(&s, opts).chars {
                    norm_q.push(nc);
                }
            }
        }
        if norm_q.is_empty() {
            return Ok(CompiledFuzzy::Empty);
        }
        if has_unescaped_wc {
            let rx_src = wildcard_to_regex_source(&norm_q);
            let re = RegexBuilder::new(&rx_src)
                .backtrack_limit(100_000)
                .build()
                .map_err(|e| e.to_string())?;
            return Ok(CompiledFuzzy::Wildcard(re));
        }
        // Pure exact normalized match (much faster than regex engine!)
        let mut exact_chars = Vec::new();
        let mut it2 = norm_q.chars();
        while let Some(ch) = it2.next() {
            if ch == '\\' {
                if let Some(nx) = it2.next() {
                    exact_chars.push(nx);
                }
            } else {
                exact_chars.push(ch);
            }
        }
        if exact_chars.is_empty() {
            return Ok(CompiledFuzzy::Empty);
        }
        return Ok(CompiledFuzzy::Exact(exact_chars));
    }

    let needle = normalize_with_utf16_map(query, opts).chars;
    if needle.is_empty() {
        return Ok(CompiledFuzzy::Empty);
    }
    let max_dist = fuzzy_distance.min(2).max(1);
    if needle.len() <= max_dist || needle.len() > MAX_FUZZY_NEEDLE_LEN {
        return Ok(CompiledFuzzy::Exact(needle));
    }

    // Pigeonhole principle: split needle into (max_dist + 1) disjoint non-empty pieces.
    let k = max_dist + 1;
    let mut chunks = Vec::with_capacity(k);
    let step = needle.len() / k;
    for idx in 0..k {
        let s = idx * step;
        let e = if idx + 1 == k { needle.len() } else { (idx + 1) * step };
        if e > s {
            chunks.push(needle[s..e].to_vec());
        }
    }

    Ok(CompiledFuzzy::Levenshtein { needle, max_dist, chunks })
}

pub fn match_compiled_fuzzy(
    compiled: &CompiledFuzzy,
    orig_text: &str,
    opts: NormOptions,
) -> Result<Vec<(usize, usize)>, String> {
    match compiled {
        CompiledFuzzy::Empty => Ok(Vec::new()),
        CompiledFuzzy::Exact(needle) => {
            let norm_hay = normalize_with_utf16_map(orig_text, opts);
            let hay = &norm_hay.chars;
            let nl = needle.len();
            if nl == 0 || nl > hay.len() {
                return Ok(Vec::new());
            }
            let mut out = Vec::new();
            let mut i = 0;
            while i + nl <= hay.len() {
                if hay[i..i + nl] == needle[..] {
                    out.push(map_char_span_to_utf16(i, i + nl, &norm_hay.utf16_spans));
                    i += nl;
                } else {
                    i += 1;
                }
            }
            Ok(out)
        }
        CompiledFuzzy::Wildcard(re) => {
            let norm_hay = normalize_with_utf16_map(orig_text, opts);
            if norm_hay.chars.is_empty() {
                return Ok(Vec::new());
            }
            let hay_str: String = norm_hay.chars.iter().collect();
            let mut byte_to_char = vec![0usize; hay_str.len() + 1];
            for (ci, (bi, ch)) in hay_str.char_indices().enumerate() {
                byte_to_char[bi] = ci;
                byte_to_char[bi + ch.len_utf8()] = ci + 1;
            }
            let mut out = Vec::new();
            let mut pos = 0usize;
            let mut guard = 0usize;
            while pos <= hay_str.len() && guard < 10_000 {
                guard += 1;
                match re.find_from_pos(&hay_str, pos) {
                    Ok(Some(m)) => {
                        if m.end() > m.start() {
                            let cs = byte_to_char[m.start()];
                            let ce = byte_to_char[m.end()];
                            out.push(map_char_span_to_utf16(cs, ce, &norm_hay.utf16_spans));
                            pos = m.end();
                        } else {
                            pos = hay_str[pos..]
                                .chars()
                                .next()
                                .map(|c| pos + c.len_utf8())
                                .unwrap_or(hay_str.len() + 1);
                        }
                    }
                    Ok(None) => break,
                    Err(e) => return Err(format!("Wildcard regex limit exceeded: {}", e)),
                }
            }
            Ok(out)
        }
        CompiledFuzzy::Levenshtein { needle, max_dist, chunks } => {
            let norm_hay = normalize_with_utf16_map(orig_text, opts);
            let hay = &norm_hay.chars;
            let m = needle.len();
            let d = *max_dist;
            let min_win = m.saturating_sub(d).max(1);
            let max_win = m + d;
            if hay.len() < min_win {
                return Ok(Vec::new());
            }

            // Pigeonhole prefilter: mark only start positions near an exact chunk match!
            let mut cand_start = vec![false; hay.len()];
            let mut any_hit = false;
            for chunk in chunks {
                let cl = chunk.len();
                if cl == 0 || cl > hay.len() {
                    continue;
                }
                let c0 = chunk[0];
                for pos in 0..=(hay.len() - cl) {
                    if hay[pos] == c0 && hay[pos..pos + cl] == chunk[..] {
                        any_hit = true;
                        let lo = pos.saturating_sub(m);
                        let hi = pos.min(hay.len().saturating_sub(min_win));
                        for s in lo..=hi {
                            cand_start[s] = true;
                        }
                    }
                }
            }
            if !any_hit {
                return Ok(Vec::new());
            }

            let mut prev = vec![0usize; max_win + 2];
            let mut curr = vec![0usize; max_win + 2];
            let mut cands: Vec<(usize, usize, usize)> = Vec::new();

            for s in 0..hay.len() {
                if !cand_start[s] {
                    continue;
                }
                let mut best_d = d + 1;
                let mut best_e = 0usize;
                for w in min_win..=max_win {
                    if s + w > hay.len() {
                        break;
                    }
                    let dist = levenshtein_bounded_banded(needle, &hay[s..s + w], d, &mut prev, &mut curr);
                    if dist < best_d {
                        best_d = dist;
                        best_e = s + w;
                        if dist == 0 {
                            break;
                        }
                    }
                }
                if best_d <= d && best_e > s {
                    cands.push((s, best_e, best_d));
                }
            }

            cands.sort_by(|a, b| {
                a.2.cmp(&b.2)
                    .then(a.0.cmp(&b.0))
                    .then((a.1 - a.0).cmp(&(b.1 - b.0)))
            });

            // O(N) occupancy-array non-overlapping filter (eliminates O(N^2) Vec scan)
            let mut occupied = vec![false; hay.len()];
            let mut chosen: Vec<(usize, usize)> = Vec::new();
            for (s, e, _) in cands {
                if occupied[s..e].iter().any(|&v| v) {
                    continue;
                }
                for flag in &mut occupied[s..e] {
                    *flag = true;
                }
                chosen.push((s, e));
            }
            chosen.sort_by_key(|x| x.0);

            Ok(chosen
                .into_iter()
                .map(|(s, e)| map_char_span_to_utf16(s, e, &norm_hay.utf16_spans))
                .collect())
        }
    }
}
