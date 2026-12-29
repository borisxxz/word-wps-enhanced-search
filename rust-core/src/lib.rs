pub mod boolean;
pub mod engine;
pub mod format_filter;
pub mod fuzzy;
pub mod macros;
pub mod replacer;
pub mod sc_tc;

use serde::{Deserialize, Serialize};
use serde_json::Value;
use std::ffi::{CStr, CString};
use std::os::raw::c_char;

use crate::engine::{export_matches, preview_batch_rules, run_search, validate_query, SearchMatch, SearchOptions, SegmentInput};
use crate::macros::{MACROS, TEMPLATES};
use crate::replacer::{build_replace_plan, parse_batch_rules_text, BatchRule, MatchInput};

#[derive(Deserialize)]
struct RpcRequest {
    method: String,
    #[serde(default)]
    params: Value,
}

#[derive(Serialize)]
struct RpcResponse {
    ok: bool,
    #[serde(skip_serializing_if = "Option::is_none")]
    result: Option<Value>,
    #[serde(skip_serializing_if = "Option::is_none")]
    error: Option<String>,
}

pub fn dispatch_json(req_str: &str) -> String {
    let resp = match serde_json::from_str::<RpcRequest>(req_str) {
        Err(e) => RpcResponse { ok: false, result: None, error: Some(format!("Invalid JSON request: {}", e)) },
        Ok(req) => match handle_method(&req.method, req.params) {
            Ok(val) => RpcResponse { ok: true, result: Some(val), error: None },
            Err(err) => RpcResponse { ok: false, result: None, error: Some(err) },
        },
    };
    serde_json::to_string(&resp).unwrap_or_else(|_| r#"{"ok":false,"error":"Serialization error"}"#.to_string())
}

fn handle_method(method: &str, params: Value) -> Result<Value, String> {
    match method {
        "search" => {
            #[derive(Deserialize)]
            struct P {
                segments: Vec<SegmentInput>,
                #[serde(default)]
                options: SearchOptions,
            }
            let p: P = serde_json::from_value(params).map_err(|e| e.to_string())?;
            let res = run_search(&p.segments, &p.options)?;
            serde_json::to_value(res).map_err(|e| e.to_string())
        }
        "build_replace_plan" => {
            #[derive(Deserialize)]
            struct P {
                matches: Vec<MatchInput>,
                template: String,
            }
            let p: P = serde_json::from_value(params).map_err(|e| e.to_string())?;
            let plan = build_replace_plan(&p.matches, &p.template);
            serde_json::to_value(plan).map_err(|e| e.to_string())
        }
        "parse_batch_rules" => {
            #[derive(Deserialize)]
            struct P { text: String }
            let p: P = serde_json::from_value(params).map_err(|e| e.to_string())?;
            let rules = parse_batch_rules_text(&p.text);
            serde_json::to_value(rules).map_err(|e| e.to_string())
        }
        "preview_batch_rules" => {
            #[derive(Deserialize)]
            struct P {
                segments: Vec<SegmentInput>,
                rules: Vec<BatchRule>,
            }
            let p: P = serde_json::from_value(params).map_err(|e| e.to_string())?;
            let rows = preview_batch_rules(&p.segments, &p.rules)?;
            serde_json::to_value(rows).map_err(|e| e.to_string())
        }
        "export_matches" => {
            #[derive(Deserialize)]
            #[serde(rename_all = "camelCase")]
            struct P {
                matches: Vec<SearchMatch>,
                #[serde(default = "default_txt")]
                format: String,
                #[serde(default)]
                dedupe: bool,
                #[serde(default)]
                with_location: bool,
            }
            fn default_txt() -> String { "txt".to_string() }
            let p: P = serde_json::from_value(params).map_err(|e| e.to_string())?;
            let text = export_matches(&p.matches, &p.format, p.dedupe, p.with_location);
            Ok(serde_json::json!({ "text": text }))
        }
        "validate_query" => {
            #[derive(Deserialize)]
            struct P {
                #[serde(default)]
                options: SearchOptions,
            }
            let p: P = serde_json::from_value(params).map_err(|e| e.to_string())?;
            let res = validate_query(&p.options);
            serde_json::to_value(res).map_err(|e| e.to_string())
        }
        "get_macros" => Ok(serde_json::json!({ "macros": MACROS, "templates": TEMPLATES })),
        _ => Err(format!("Unknown method: {}", method)),
    }
}

/// Single JSON-FFI entry point for C# / native callers.
#[no_mangle]
pub extern "C" fn es_invoke(req_json: *const c_char) -> *mut c_char {
    let out = if req_json.is_null() {
        r#"{"ok":false,"error":"Null request pointer"}"#.to_string()
    } else {
        unsafe {
            match CStr::from_ptr(req_json).to_str() {
                Ok(s) => dispatch_json(s),
                Err(e) => format!(r#"{{"ok":false,"error":"UTF-8 error: {}"}}"#, e),
            }
        }
    };
    CString::new(out)
        .unwrap_or_else(|_| CString::new(r#"{"ok":false,"error":"NUL byte in response"}"#).unwrap())
        .into_raw()
}

/// Releases strings allocated by `es_invoke`.
#[no_mangle]
pub extern "C" fn es_free(ptr: *mut c_char) {
    if !ptr.is_null() {
        unsafe {
            let _ = CString::from_raw(ptr);
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::format_filter::{FormatFilter, RunMeta};

    fn sample_segments() -> Vec<SegmentInput> {
        vec![
            SegmentInput {
                id: "body:1".into(),
                story_type: "body".into(),
                location_label: "正文 P1".into(),
                page: 1,
                style_name: "标题 1".into(),
                text: "第十二条 合同价款为 ¥120,000.00，签署日期 2026年12月28日。".into(),
                runs: vec![
                    RunMeta { start: 0, end: 10, bold: true, color: "#000000".into(), font_size: 16.0, ..Default::default() },
                    RunMeta { start: 10, end: 21, bold: true, color: "#DC2626".into(), highlight: "yellow".into(), font_size: 16.0, ..Default::default() },
                    RunMeta { start: 21, end: 38, bold: false, color: "#000000".into(), font_size: 11.0, ..Default::default() },
                ],
            },
            SegmentInput {
                id: "tbl:1:1:1".into(),
                story_type: "table".into(),
                location_label: "表1 R1C1".into(),
                page: 1,
                style_name: "正文".into(),
                text: "甲方應於到期前履行合約，若違約需承擔賠償責任，電話 13912345678。".into(),
                runs: vec![RunMeta { start: 0, end: 35, font_size: 10.5, ..Default::default() }],
            },
            SegmentInput {
                id: "body:2".into(),
                story_type: "body".into(),
                location_label: "正文 P2".into(),
                page: 2,
                style_name: "正文".into(),
                text: "Hello   WORLD (draft) ＡＢＣ１２３ Machine Lerning".into(),
                runs: vec![RunMeta { start: 0, end: 50, italic: true, font_name: "Calibri".into(), color: "#2563EB".into(), font_size: 12.0, ..Default::default() }],
            },
        ]
    }

    #[test]
    fn test_regex_macros_and_k_with_utf16_offsets() {
        let segs = sample_segments();
        let res = run_search(&segs, &SearchOptions { mode: "regex".into(), query: r"\money".into(), ..Default::default() }).unwrap();
        assert_eq!(res.matches.len(), 1);
        assert_eq!(res.matches[0].match_text, "¥120,000.00");
        // UTF-16 offset: "第十二条 合同价款为 " is 11 UTF-16 code units!
        assert_eq!(res.matches[0].start, 11);
        assert_eq!(res.matches[0].length, 11);

        let res_k = run_search(&segs, &SearchOptions { mode: "regex".into(), query: r"签署日期 \K\date".into(), ..Default::default() }).unwrap();
        assert_eq!(res_k.matches.len(), 1);
        assert_eq!(res_k.matches[0].match_text, "2026年12月28日");
    }

    #[test]
    fn test_boolean_near_and_sc_tc() {
        let segs = sample_segments();
        let res = run_search(&segs, &SearchOptions {
            mode: "boolean".into(),
            query: "(甲方 OR 乙方) AND (违约 NEAR/8 赔偿) NOT 草案".into(),
            sc_tc_equiv: true,
            ..Default::default()
        }).unwrap();
        assert!(!res.matches.is_empty());
        assert_eq!(res.matches[0].segment_id, "tbl:1:1:1");
    }

    #[test]
    fn test_fuzzy_and_full_half_width() {
        let segs = sample_segments();
        let r1 = run_search(&segs, &SearchOptions {
            mode: "fuzzy".into(), query: "abc123".into(), ignore_case: true, ignore_full_half: true, ..Default::default()
        }).unwrap();
        assert_eq!(r1.matches.len(), 1);
        assert_eq!(r1.matches[0].match_text, "ＡＢＣ１２３");

        let r2 = run_search(&segs, &SearchOptions {
            mode: "fuzzy".into(), query: "Machine Learning".into(), ignore_case: true, fuzzy_distance: 1, ..Default::default()
        }).unwrap();
        assert_eq!(r2.matches.len(), 1);
        assert_eq!(r2.matches[0].match_text, "Machine Lerning");
    }

    #[test]
    fn test_format_filter_and_replacer_directives() {
        let segs = sample_segments();
        let r = run_search(&segs, &SearchOptions {
            mode: "regex".into(),
            query: r"\money".into(),
            format_filter: Some(FormatFilter { bold: Some(true), color: Some("#DC2626".into()), style_name: Some("标题".into()), ..Default::default() }),
            ..Default::default()
        }).unwrap();
        assert_eq!(r.matches.len(), 1);

        let clause = run_search(&segs, &SearchOptions { mode: "regex".into(), query: "第([一二三四五六七八九十]+)条".into(), ..Default::default() }).unwrap();
        let inputs: Vec<MatchInput> = clause.matches.iter().map(|m| MatchInput {
            segment_id: m.segment_id.clone(), start: m.start, end: m.end, match_text: m.match_text.clone(), groups: m.groups.clone()
        }).collect();
        let plan = build_replace_plan(&inputs, "第$c2n(1)条 [#$i]");
        assert_eq!(plan[0].new_text, "第12条 [#1]");
    }

    #[test]
    fn test_json_ffi_dispatch() {
        let raw = dispatch_json(r#"{"method":"get_macros","params":{}}"#);
        let v: Value = serde_json::from_str(&raw).unwrap();
        assert_eq!(v["ok"], true);
        assert!(v["result"]["macros"].as_array().unwrap().len() >= 10);
    }

    #[test]
    fn test_utf16_surrogate_pair_offsets_and_snippet_boundaries() {
        let segs = vec![SegmentInput {
            id: "e:1".into(), story_type: "body".into(), location_label: "P1".into(),
            page: 1, style_name: "正文".into(), text: "🚀𠀀价格 ¥120 違約賠償".into(), runs: vec![],
        }];
        let r_re = run_search(&segs, &SearchOptions { mode: "regex".into(), query: r"\money".into(), ..Default::default() }).unwrap();
        assert_eq!((r_re.matches[0].start, r_re.matches[0].length, r_re.matches[0].match_text.as_str()), (7, 4, "¥120"));

        let r_bool = run_search(&segs, &SearchOptions { mode: "boolean".into(), query: "违约 NEAR/2 赔偿".into(), sc_tc_equiv: true, ..Default::default() }).unwrap();
        assert_eq!((r_bool.matches[0].start, r_bool.matches[0].length, r_bool.matches[0].match_text.as_str()), (12, 4, "違約賠償"));

        // Match at offset 0 must not duplicate entire paragraph into before snippet
        let at0 = run_search(&segs, &SearchOptions { mode: "regex".into(), query: "🚀".into(), ..Default::default() }).unwrap();
        assert_eq!(at0.matches[0].before, "");

        // Low-surrogate boundary on snippet start (26 units before HIT lands at UTF-16 index 1)
        let sur_seg = vec![SegmentInput {
            id: "s:1".into(), story_type: "body".into(), location_label: "P1".into(),
            page: 1, style_name: "".into(), text: format!("🚀{}HIT", "a".repeat(25)), runs: vec![],
        }];
        let sur_res = run_search(&sur_seg, &SearchOptions { mode: "regex".into(), query: "HIT".into(), ..Default::default() }).unwrap();
        assert_eq!(sur_res.matches[0].start, 27);
        assert!(sur_res.matches[0].before.contains("aaaaa"));
    }

    #[test]
    fn test_multiline_k_with_prefix_group_and_zero_width() {
        let segs = vec![SegmentInput {
            id: "m:1".into(), story_type: "body".into(), location_label: "P1".into(),
            page: 1, style_name: "".into(), text: "Line1: 100\n签署日期 2026年\n\\K literal".into(), runs: vec![],
        }];
        let k_grp = run_search(&segs, &SearchOptions { mode: "regex".into(), query: r"^(签署|签订)日期 \K(\d{4})年".into(), multiline: true, ..Default::default() }).unwrap();
        assert_eq!(k_grp.matches.len(), 1);
        assert_eq!(k_grp.matches[0].match_text, "2026年");
        assert_eq!(k_grp.matches[0].groups.last().map(String::as_str), Some("2026"));

        let ml_off = run_search(&segs, &SearchOptions { mode: "regex".into(), query: r"^签署".into(), multiline: false, ..Default::default() }).unwrap();
        assert_eq!(ml_off.matches.len(), 0);

        let esc_k = run_search(&segs, &SearchOptions { mode: "regex".into(), query: r"\\K".into(), multiline: true, ..Default::default() }).unwrap();
        assert_eq!(esc_k.matches.len(), 1);
        assert_eq!(esc_k.matches[0].match_text, r"\K");

        let zero_w = run_search(&segs, &SearchOptions { mode: "regex".into(), query: r"a*".into(), multiline: true, ..Default::default() }).unwrap();
        assert_eq!(zero_w.matches.len(), 1);
    }

    #[test]
    fn test_batch_rules_space_preserve_c2n_edge_and_export_csv() {
        let rules = parse_batch_rules_text("# comment\n[ \\t\\u{3000}]{2,} =>  \nA\\=>B => C\\=>D\nDRAFT");
        assert_eq!(rules.len(), 3);
        assert_eq!(rules[0].replace, " ");
        assert_eq!((rules[1].query.as_str(), rules[1].replace.as_str()), ("A=>B", "C=>D"));
        assert_eq!((rules[2].query.as_str(), rules[2].replace.as_str()), ("DRAFT", ""));

        let segs = vec![SegmentInput {
            id: "b:1".into(), story_type: "body".into(), location_label: "P1".into(),
            page: 1, style_name: "".into(), text: "Hello   \u{3000}World A=>B DRAFT".into(), runs: vec![],
        }];
        let rows = preview_batch_rules(&segs, &rules).unwrap();
        assert_eq!(rows.iter().map(|r| r.count).collect::<Vec<_>>(), vec![1, 1, 1]);
        assert_eq!(rows[1].samples.len(), 1);
        assert_eq!(rows[1].samples[0].match_text, "A=>B");
        assert_eq!(rows[1].samples[0].new_text, "C=>D");
        assert_eq!(rows[1].samples[0].location_label, "P1");

        // Chinese numeral edge: 一万零十二 -> 10012
        assert_eq!(crate::replacer::chinese_num_to_arabic("一万零十二"), "10012");

        // CSV export & dedupe
        let m = run_search(&sample_segments(), &SearchOptions { mode: "regex".into(), query: r"\d+".into(), ..Default::default() }).unwrap();
        let csv = export_matches(&m.matches, "csv", true, false);
        assert!(csv.starts_with("Location,Page,Match,Context\r\n"));
        assert!(csv.contains("\"13912345678\""));
    }

    #[test]
    fn test_format_filter_exclusions_replace_order_and_fuzzy_edges() {
        let segs = sample_segments();
        let wrong_color = run_search(&segs, &SearchOptions {
            mode: "regex".into(), query: r"\money".into(),
            format_filter: Some(FormatFilter { bold: Some(true), color: Some("#2563EB".into()), ..Default::default() }),
            ..Default::default()
        }).unwrap();
        assert_eq!(wrong_color.matches.len(), 0);

        let fmt_only = run_search(&segs, &SearchOptions {
            mode: "formatOnly".into(), query: "".into(),
            format_filter: Some(FormatFilter { color: Some("COLORED".into()), highlight: Some("highlighted".into()), font_size_min: Some(15.0), font_size_max: Some(17.0), ..Default::default() }),
            ..Default::default()
        }).unwrap();
        assert_eq!(fmt_only.matches.len(), 1);
        assert_eq!(fmt_only.matches[0].segment_id, "body:1");

        // Multi-match back-to-front ordering + directives
        let res = run_search(&segs, &SearchOptions { mode: "regex".into(), query: "(Hello)|(WORLD)".into(), ..Default::default() }).unwrap();
        let inputs: Vec<MatchInput> = res.matches.iter().map(|m| MatchInput {
            segment_id: m.segment_id.clone(), start: m.start, end: m.end, match_text: m.match_text.clone(), groups: m.groups.clone()
        }).collect();
        let plan = build_replace_plan(&inputs, "$$-$L0-$i(10,5)");
        assert_eq!(plan.len(), 2);
        assert!(plan[0].start > plan[1].start);
        assert_eq!(plan[1].new_text, "$-hello-10");
        assert_eq!(plan[0].new_text, "$-world-15");

        // Fuzzy punc/space ignore + wildcard + escaped wildcard + boolean non-overlapping
        let punc = run_search(&segs, &SearchOptions { mode: "fuzzy".into(), query: "worlddraft".into(), ignore_case: true, ignore_punc_space: true, ..Default::default() }).unwrap();
        assert_eq!(punc.matches.len(), 1);
        assert_eq!(punc.matches[0].match_text, "WORLD (draft");
        let wild = run_search(&segs, &SearchOptions { mode: "fuzzy".into(), query: "Hello*WORLD".into(), ..Default::default() }).unwrap();
        assert_eq!(wild.matches.len(), 1);
        let esc_seg = vec![SegmentInput { id: "b:1".into(), story_type: "body".into(), location_label: "P1".into(), page: 1, style_name: "Normal".into(), text: "x*y and xzy".into(), runs: vec![] }];
        let esc_hit = run_search(&esc_seg, &SearchOptions { mode: "fuzzy".into(), query: r"x\*y".into(), ..Default::default() }).unwrap();
        assert_eq!(esc_hit.matches.len(), 1);
        assert_eq!(esc_hit.matches[0].match_text, "x*y");
        let overlap = run_search(&segs, &SearchOptions { mode: "boolean".into(), query: "(甲方 NEAR/15 违约) AND 违约".into(), sc_tc_equiv: true, ..Default::default() }).unwrap();
        assert_eq!(overlap.matches.len(), 1);
    }

    #[test]
    fn test_deep_audit_backend_fixes_and_2000_para_benchmark() {
        // 1. \money without commas + \zh inside [^...] + \clause Traditional + \uXXXX JS compatibility
        let segs = vec![
            SegmentInput {
                id: "b:1".into(), story_type: "body".into(), location_label: "P1".into(), page: 1, style_name: "Normal".into(),
                text: "金额 ¥10000 或 50000元，第十二條 為什麼最後在這裡恢復聯繫　　abc".into(), runs: vec![]
            },
            SegmentInput {
                id: "b:2".into(), story_type: "body".into(), location_label: "P2".into(), page: 1, style_name: "Normal".into(),
                text: "aaabbb and foo bar foo".into(), runs: vec![]
            },
        ];
        let m_money = run_search(&segs, &SearchOptions { mode: "regex".into(), query: r"\money".into(), ..Default::default() }).unwrap();
        assert_eq!(m_money.matches.len(), 2);
        assert_eq!(m_money.matches[0].match_text, "¥10000");
        assert_eq!(m_money.matches[1].match_text, "50000元");

        let m_neg = run_search(&segs, &SearchOptions { mode: "regex".into(), query: r"[^\zh]+".into(), ..Default::default() }).unwrap();
        assert!(m_neg.matches.iter().any(|m| m.match_text.contains("¥10000")));

        let m_clause = run_search(&segs, &SearchOptions { mode: "regex".into(), query: r"\clause".into(), ..Default::default() }).unwrap();
        assert_eq!(m_clause.matches[0].match_text, "第十二條");

        let m_js_esc = run_search(&segs, &SearchOptions { mode: "regex".into(), query: r"[\u3000]{2,}".into(), ..Default::default() }).unwrap();
        assert_eq!(m_js_esc.matches.len(), 1);

        // 2. Taiwan Traditional -> Simplified coverage
        let m_tc = run_search(&segs, &SearchOptions { mode: "fuzzy".into(), query: "为什么最后在这里恢复联系".into(), sc_tc_equiv: true, fuzzy_distance: 0, ..Default::default() }).unwrap();
        assert_eq!(m_tc.matches.len(), 1);

        // 3. \K with top-level alternation & backrefs after \K
        let seg_k = vec![SegmentInput { id: "k:1".into(), story_type: "body".into(), location_label: "K1".into(), page: 1, style_name: "".into(), text: "a xcc".into(), runs: vec![] }];
        let mk = run_search(&seg_k, &SearchOptions { mode: "regex".into(), query: r"a|x\K(c)\1".into(), ..Default::default() }).unwrap();
        assert_eq!(mk.matches.len(), 2);
        assert_eq!(mk.matches[0].match_text, "a");
        assert_eq!(mk.matches[1].match_text, "cc");

        // 4. $c2n financial & yi + $10 + single-pass \\n
        let mi = MatchInput { segment_id: "s".into(), start: 0, end: 5, match_text: "一亿零五万 壹佰贰拾 一百十".into(), groups: (1..=10).map(|i| format!("G{}", i)).collect() };
        let plan = build_replace_plan(&[mi], r"$c2n(0)|$10|\\n");
        assert_eq!(plan[0].new_text, r"100050000 120 110|G10|\n");

        // 5. Boolean Chinese parens/quotes & no self-match on `foo NEAR/5 foo`
        let seg_near = vec![SegmentInput { id: "n:1".into(), story_type: "body".into(), location_label: "N1".into(), page: 1, style_name: "".into(), text: "only one foo here".into(), runs: vec![] }];
        let mn0 = run_search(&seg_near, &SearchOptions { mode: "boolean".into(), query: "foo NEAR/5 foo".into(), ..Default::default() }).unwrap();
        assert_eq!(mn0.matches.len(), 0);
        let mn1 = run_search(&segs, &SearchOptions { mode: "boolean".into(), query: "（foo 或 bar） 且 “foo bar”".into(), ..Default::default() }).unwrap();
        assert_eq!(mn1.matches.len(), 2); // [foo bar] and trailing non-overlapping [foo]

        // 6. ReDoS backtrack limit surfaces error on fancy-regex VM patterns instead of silent 0
        let redos_seg = vec![SegmentInput { id: "r:1".into(), story_type: "body".into(), location_label: "R1".into(), page: 1, style_name: "".into(), text: "aaaaaaaaaaaaaaaaaaaaaaaaaaaa!".into(), runs: vec![] }];
        let redos = run_search(&redos_seg, &SearchOptions { mode: "regex".into(), query: r"(a+)+\1b".into(), ..Default::default() });
        assert!(redos.is_err());

        // 7. validate_query FFI & CSV formula guard
        let v_bad = validate_query(&SearchOptions { mode: "regex".into(), query: "[unclosed".into(), ..Default::default() });
        assert!(!v_bad.valid && !v_bad.error.is_empty());
        let csv = export_matches(&[SearchMatch {
            match_id: "1".into(), segment_id: "b:1".into(), story_type: "body".into(), location_label: "P1".into(),
            page: 1, style_name: "".into(), start: 0, end: 5, length: 5, match_text: "=CMD()".into(), before: "".into(), after: "".into(), groups: vec![]
        }], "csv", false, false);
        assert!(csv.contains("\"'=CMD()\""));

        // 8. 2,000-paragraph fuzzy benchmark (must finish well under 500ms thanks to pigeonhole + banded DP!)
        let big: Vec<SegmentInput> = (0..2000).map(|i| SegmentInput {
            id: format!("b:{}", i), story_type: "body".into(), location_label: format!("P{}", i), page: 1, style_name: "".into(),
            text: if i == 1500 {
                "Here is a paragraph discussing Machine Lerning optimization in hybrid tractor engines.".into()
            } else {
                format!("第{}段：拖拉机增程式混合动力专用发动机台架标定与热效率试验报告正文内容样本。", i)
            },
            runs: vec![]
        }).collect();
        let t0 = std::time::Instant::now();
        let bf = run_search(&big, &SearchOptions { mode: "fuzzy".into(), query: "Machine Learning".into(), ignore_case: true, fuzzy_distance: 2, ..Default::default() }).unwrap();
        let elapsed_ms = t0.elapsed().as_millis();
        assert_eq!(bf.matches.len(), 1);
        assert_eq!(bf.matches[0].segment_id, "b:1500");
        assert!(elapsed_ms < 500, "2000-para fuzzy search took {}ms!", elapsed_ms);
    }
}
