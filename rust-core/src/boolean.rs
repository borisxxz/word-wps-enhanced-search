use crate::sc_tc::{map_char_span_to_utf16, normalize_with_utf16_map, NormOptions, NormalizedText};

#[derive(Debug, Clone)]
enum Token {
    LParen,
    RParen,
    And,
    Or,
    Not,
    Near(usize),
    Term(String),
}

#[derive(Debug, Clone)]
pub enum CompiledBoolNode {
    Term(Vec<char>),
    Not(Box<CompiledBoolNode>),
    And(Box<CompiledBoolNode>, Box<CompiledBoolNode>),
    Or(Box<CompiledBoolNode>, Box<CompiledBoolNode>),
    Near(Box<CompiledBoolNode>, Box<CompiledBoolNode>, usize),
}

#[derive(Debug, Clone)]
struct SpanHit {
    u16_start: usize,
    u16_end: usize,
    norm_start: usize,
    norm_end: usize,
}

fn matching_close_quote(open: char) -> char {
    match open {
        '“' => '”',
        '‘' => '’',
        other => other,
    }
}

fn tokenize(input: &str) -> Result<Vec<Token>, String> {
    let chars: Vec<char> = input.chars().collect();
    let n = chars.len();
    let mut raw = Vec::new();
    let mut i = 0;

    while i < n {
        if chars[i].is_whitespace() {
            i += 1;
            continue;
        }
        match chars[i] {
            '(' | '（' => { raw.push(Token::LParen); i += 1; }
            ')' | '）' => { raw.push(Token::RParen); i += 1; }
            '&' => {
                if i + 1 < n && chars[i + 1] == '&' { i += 1; }
                raw.push(Token::And); i += 1;
            }
            '|' => {
                if i + 1 < n && chars[i + 1] == '|' { i += 1; }
                raw.push(Token::Or); i += 1;
            }
            '!' => { raw.push(Token::Not); i += 1; }
            '"' | '\'' | '“' | '‘' => {
                let close_q = matching_close_quote(chars[i]);
                i += 1;
                let mut buf = String::new();
                let mut closed = false;
                while i < n {
                    if chars[i] == close_q {
                        i += 1;
                        closed = true;
                        break;
                    }
                    if chars[i] == '\\' && i + 1 < n {
                        buf.push(chars[i + 1]);
                        i += 2;
                    } else {
                        buf.push(chars[i]);
                        i += 1;
                    }
                }
                if !closed {
                    return Err("Unclosed quoted phrase in boolean query".to_string());
                }
                if buf.trim().is_empty() {
                    return Err("Empty quoted term in boolean query".to_string());
                }
                raw.push(Token::Term(buf));
            }
            '-' if i + 1 < n && !chars[i + 1].is_whitespace() => {
                raw.push(Token::Not);
                i += 1;
            }
            _ => {
                let start = i;
                while i < n
                    && !chars[i].is_whitespace()
                    && !matches!(chars[i], '(' | ')' | '（' | '）' | '&' | '|' | '!' | '"' | '\'' | '“' | '”' | '‘' | '’')
                {
                    i += 1;
                }
                let word: String = chars[start..i].iter().collect();
                let upper = word.to_ascii_uppercase();
                if upper == "AND" || word == "且" {
                    raw.push(Token::And);
                } else if upper == "OR" || word == "或" {
                    raw.push(Token::Or);
                } else if upper == "NOT" || word == "非" {
                    raw.push(Token::Not);
                } else if upper == "NEAR" {
                    raw.push(Token::Near(15));
                } else if let Some(rest) = upper.strip_prefix("NEAR/") {
                    if !rest.is_empty() && rest.chars().all(|c| c.is_ascii_digit()) {
                        let dist = rest.parse::<usize>().unwrap_or(15).min(2000);
                        raw.push(Token::Near(dist));
                    } else {
                        raw.push(Token::Term(word));
                    }
                } else {
                    raw.push(Token::Term(word));
                }
            }
        }
    }

    let mut out: Vec<Token> = Vec::with_capacity(raw.len());
    for tok in raw {
        if let Some(prev) = out.last() {
            let prev_end = matches!(prev, Token::Term(_) | Token::RParen);
            let cur_start = matches!(tok, Token::Term(_) | Token::LParen | Token::Not);
            if prev_end && cur_start {
                out.push(Token::And);
            }
        }
        out.push(tok);
    }
    Ok(out)
}

pub fn compile_boolean_query(query: &str, opts: NormOptions) -> Result<CompiledBoolNode, String> {
    let tokens = tokenize(query)?;
    if tokens.is_empty() {
        return Err("Empty boolean query".to_string());
    }
    let mut pos = 0usize;

    fn parse_or(tokens: &[Token], pos: &mut usize, opts: NormOptions) -> Result<CompiledBoolNode, String> {
        let mut left = parse_and(tokens, pos, opts)?;
        while matches!(tokens.get(*pos), Some(Token::Or)) {
            *pos += 1;
            let right = parse_and(tokens, pos, opts)?;
            left = CompiledBoolNode::Or(Box::new(left), Box::new(right));
        }
        Ok(left)
    }

    fn parse_and(tokens: &[Token], pos: &mut usize, opts: NormOptions) -> Result<CompiledBoolNode, String> {
        let mut left = parse_not(tokens, pos, opts)?;
        while matches!(tokens.get(*pos), Some(Token::And)) {
            *pos += 1;
            let right = parse_not(tokens, pos, opts)?;
            left = CompiledBoolNode::And(Box::new(left), Box::new(right));
        }
        Ok(left)
    }

    fn parse_not(tokens: &[Token], pos: &mut usize, opts: NormOptions) -> Result<CompiledBoolNode, String> {
        if matches!(tokens.get(*pos), Some(Token::Not)) {
            *pos += 1;
            let inner = parse_not(tokens, pos, opts)?;
            return Ok(CompiledBoolNode::Not(Box::new(inner)));
        }
        parse_near(tokens, pos, opts)
    }

    fn parse_near(tokens: &[Token], pos: &mut usize, opts: NormOptions) -> Result<CompiledBoolNode, String> {
        let mut left = parse_primary(tokens, pos, opts)?;
        while let Some(Token::Near(dist)) = tokens.get(*pos) {
            let d = *dist;
            *pos += 1;
            let right = parse_primary(tokens, pos, opts)?;
            left = CompiledBoolNode::Near(Box::new(left), Box::new(right), d);
        }
        Ok(left)
    }

    fn parse_primary(tokens: &[Token], pos: &mut usize, opts: NormOptions) -> Result<CompiledBoolNode, String> {
        match tokens.get(*pos) {
            Some(Token::LParen) => {
                *pos += 1;
                let expr = parse_or(tokens, pos, opts)?;
                if !matches!(tokens.get(*pos), Some(Token::RParen)) {
                    return Err("Missing closing ')'".to_string());
                }
                *pos += 1;
                Ok(expr)
            }
            Some(Token::Term(s)) => {
                let needle = normalize_with_utf16_map(s, opts).chars;
                *pos += 1;
                Ok(CompiledBoolNode::Term(needle))
            }
            Some(other) => Err(format!("Unexpected token: {:?}", other)),
            None => Err("Unexpected end of boolean query".to_string()),
        }
    }

    let ast = parse_or(&tokens, &mut pos, opts)?;
    if pos < tokens.len() {
        return Err(format!("Unexpected trailing token: {:?}", tokens[pos]));
    }
    Ok(ast)
}

fn find_term_hits(norm: &NormalizedText, needle: &[char], allow_overlap: bool) -> Vec<SpanHit> {
    if needle.is_empty() || needle.len() > norm.chars.len() {
        return Vec::new();
    }
    let mut hits = Vec::new();
    let nl = needle.len();
    let c0 = needle[0];
    let mut i = 0;
    while i + nl <= norm.chars.len() {
        if norm.chars[i] == c0 && norm.chars[i..i + nl] == needle[..] {
            let (u16_s, u16_e) = map_char_span_to_utf16(i, i + nl, &norm.utf16_spans);
            hits.push(SpanHit {
                u16_start: u16_s,
                u16_end: u16_e,
                norm_start: i,
                norm_end: i + nl,
            });
            i += if allow_overlap { 1 } else { nl };
        } else {
            i += 1;
        }
    }
    hits
}

fn eval_node(node: &CompiledBoolNode, norm: &NormalizedText, in_near: bool) -> (bool, Vec<SpanHit>) {
    match node {
        CompiledBoolNode::Term(needle) => {
            let hits = find_term_hits(norm, needle, in_near);
            (!hits.is_empty(), hits)
        }
        CompiledBoolNode::Not(inner) => {
            let (m, _) = eval_node(inner, norm, false);
            (!m, Vec::new())
        }
        CompiledBoolNode::And(l, r) => {
            let (lm, mut lh) = eval_node(l, norm, in_near);
            if !lm { return (false, Vec::new()); }
            let (rm, rh) = eval_node(r, norm, in_near);
            if !rm { return (false, Vec::new()); }
            lh.extend(rh);
            (true, lh)
        }
        CompiledBoolNode::Or(l, r) => {
            let (lm, lh) = eval_node(l, norm, in_near);
            let (rm, rh) = eval_node(r, norm, in_near);
            if !lm && !rm { return (false, Vec::new()); }
            let mut out = Vec::new();
            if lm { out.extend(lh); }
            if rm { out.extend(rh); }
            (true, out)
        }
        CompiledBoolNode::Near(l, r, dist) => {
            let (lm, mut lh) = eval_node(l, norm, true);
            if !lm { return (false, Vec::new()); }
            let (rm, mut rh) = eval_node(r, norm, true);
            if !rm { return (false, Vec::new()); }

            // Sort both sides and run O(H_l + H_r) window scan, rejecting overlapping/self-matching spans!
            lh.sort_by_key(|x| (x.norm_start, x.norm_end));
            rh.sort_by_key(|x| (x.norm_start, x.norm_end));
            let mut out = Vec::new();
            let mut j_start = 0usize;
            for a in &lh {
                while j_start < rh.len() && rh[j_start].norm_end + *dist < a.norm_start {
                    j_start += 1;
                }
                let mut j = j_start;
                while j < rh.len() {
                    let b = &rh[j];
                    if b.norm_start > a.norm_end + *dist {
                        break;
                    }
                    // Reject identical/overlapping spans (e.g. `foo NEAR/5 foo` self-match)
                    let disjoint = a.norm_end <= b.norm_start || b.norm_end <= a.norm_start;
                    if disjoint {
                        let gap = if a.norm_end <= b.norm_start {
                            b.norm_start - a.norm_end
                        } else {
                            a.norm_start - b.norm_end
                        };
                        if gap <= *dist {
                            out.push(SpanHit {
                                u16_start: a.u16_start.min(b.u16_start),
                                u16_end: a.u16_end.max(b.u16_end),
                                norm_start: a.norm_start.min(b.norm_start),
                                norm_end: a.norm_end.max(b.norm_end),
                            });
                        }
                    }
                    j += 1;
                }
            }
            (!out.is_empty(), out)
        }
    }
}

fn clamp_utf16_end(text: &str, max_u16: usize) -> usize {
    let mut pos = 0usize;
    for ch in text.chars() {
        let next = pos + ch.len_utf16();
        if next > max_u16 {
            return pos;
        }
        pos = next;
    }
    pos
}

pub fn match_boolean_paragraph(ast: &CompiledBoolNode, text: &str, opts: NormOptions) -> Vec<(usize, usize)> {
    let norm = normalize_with_utf16_map(text, opts);
    let (matched, mut hits) = eval_node(ast, &norm, false);
    if !matched {
        return Vec::new();
    }
    if hits.is_empty() {
        let clamped = clamp_utf16_end(text, 40);
        return if clamped > 0 { vec![(0, clamped)] } else { Vec::new() };
    }
    hits.sort_by(|a, b| a.u16_start.cmp(&b.u16_start).then(b.u16_end.cmp(&a.u16_end)));
    let mut out: Vec<(usize, usize)> = Vec::new();
    for h in hits {
        // Drop overlapping spans so back-to-front Replace All never corrupts neighboring text
        if out.last().map(|&(_, pe)| h.u16_start < pe).unwrap_or(false) {
            continue;
        }
        out.push((h.u16_start, h.u16_end));
    }
    out
}
