# -*- coding: utf-8 -*-
"""
Read-only diagnostic analyzer for game localization Excel files (.xlsx/.xlsm).
Extracts sheet structure (visible vs hidden), column semantics, duplicate/empty-row
warnings, dual-pivot workflow eligibility (ZH -> EN+CJK, EN -> Minor Languages),
length-limit bindings (including per-stage pivot routing), line-break stats,
ICU nested-brace detection, and source/target-scoped regex tag candidates.
"""

from __future__ import annotations

import argparse
import collections
import json
import re
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
from openpyxl.utils import get_column_letter

# Canonical language header aliases -> (memoQ 3-letter code, language_group, ambiguity_note)
# language_group: "zh_src", "en", "cjk_t", "minor"
LANG_HEADER_MAP: Dict[str, Tuple[str, str, str]] = {
    "zh": ("zho-CN", "zh_src", ""),
    "zh-cn": ("zho-CN", "zh_src", ""),
    "zh_cn": ("zho-CN", "zh_src", ""),
    "zho-cn": ("zho-CN", "zh_src", ""),
    "zh-hans": ("zho-CN", "zh_src", ""),
    "zh_hans": ("zho-CN", "zh_src", ""),
    "chs": ("zho-CN", "zh_src", ""),
    "cns": ("zho-CN", "zh_src", ""),
    "cn": ("zho-CN", "zh_src", ""),
    "simplified chinese": ("zho-CN", "zh_src", ""),
    "chinese(simplified)": ("zho-CN", "zh_src", ""),
    "chinese(simplifies)": ("zho-CN", "zh_src", ""),
    "chinese (simplified)": ("zho-CN", "zh_src", ""),
    "chinese": ("zho-CN", "zh_src", "确认简中 zho-CN 还是繁中"),
    "中文": ("zho-CN", "zh_src", ""),
    "简体中文": ("zho-CN", "zh_src", ""),
    "简中": ("zho-CN", "zh_src", ""),
    "en": ("eng", "en", "确认 eng 还是 eng-US"),
    "en-us": ("eng-US", "en", ""),
    "en_us": ("eng-US", "en", ""),
    "en-gb": ("eng-GB", "en", ""),
    "en_gb": ("eng-GB", "en", ""),
    "eng": ("eng", "en", ""),
    "english": ("eng", "en", "确认 eng 还是 eng-US"),
    "english (us)": ("eng-US", "en", ""),
    "英文": ("eng", "en", "确认 eng 还是 eng-US"),
    "英语": ("eng", "en", "确认 eng 还是 eng-US"),
    "ja": ("jpn", "cjk_t", ""),
    "ja-jp": ("jpn", "cjk_t", ""),
    "ja_jp": ("jpn", "cjk_t", ""),
    "jp": ("jpn", "cjk_t", ""),
    "jpn": ("jpn", "cjk_t", ""),
    "japanese": ("jpn", "cjk_t", ""),
    "日文": ("jpn", "cjk_t", ""),
    "日语": ("jpn", "cjk_t", ""),
    "ko": ("kor", "cjk_t", ""),
    "ko-kr": ("kor", "cjk_t", ""),
    "ko_kr": ("kor", "cjk_t", ""),
    "kr": ("kor", "cjk_t", ""),
    "kor": ("kor", "cjk_t", ""),
    "korean": ("kor", "cjk_t", ""),
    "韩文": ("kor", "cjk_t", ""),
    "韩语": ("kor", "cjk_t", ""),
    "zh-tw": ("zho-TW", "cjk_t", ""),
    "zh_tw": ("zho-TW", "cjk_t", ""),
    "zho-tw": ("zho-TW", "cjk_t", ""),
    "zh-hant": ("zho-TW", "cjk_t", "确认台繁 zho-TW 还是港繁 zho-HK"),
    "zh_hant": ("zho-TW", "cjk_t", "确认台繁 zho-TW 还是港繁 zho-HK"),
    "cht": ("zho-TW", "cjk_t", ""),
    "traditional chinese": ("zho-TW", "cjk_t", ""),
    "繁体中文": ("zho-TW", "cjk_t", ""),
    "繁中": ("zho-TW", "cjk_t", "确认台繁 zho-TW 还是港繁 zho-HK"),
    "台繁": ("zho-TW", "cjk_t", ""),
    "zh-hk": ("zho-HK", "cjk_t", ""),
    "zh_hk": ("zho-HK", "cjk_t", ""),
    "zho-hk": ("zho-HK", "cjk_t", ""),
    "港繁": ("zho-HK", "cjk_t", ""),
    "ar": ("ara", "minor", ""),
    "ar-sa": ("ara", "minor", ""),
    "ar_sa": ("ara", "minor", ""),
    "ara": ("ara", "minor", ""),
    "arabic": ("ara", "minor", ""),
    "阿语": ("ara", "minor", ""),
    "阿拉伯语": ("ara", "minor", ""),
    "de": ("ger", "minor", ""),
    "de-de": ("ger", "minor", ""),
    "de_de": ("ger", "minor", ""),
    "ger": ("ger", "minor", ""),
    "german": ("ger", "minor", ""),
    "germany": ("ger", "minor", ""),
    "德语": ("ger", "minor", ""),
    "德文": ("ger", "minor", ""),
    "es": ("spa", "minor", "确认 spa 还是拉美西 spa-M9"),
    "es-es": ("spa-ES", "minor", ""),
    "es_es": ("spa-ES", "minor", ""),
    "es-la": ("spa-M9", "minor", ""),
    "es-mx": ("spa-M9", "minor", ""),
    "es_mx": ("spa-M9", "minor", ""),
    "es-419": ("spa-M9", "minor", ""),
    "spa": ("spa", "minor", ""),
    "spanish": ("spa", "minor", "确认 spa 还是拉美西 spa-M9"),
    "西语": ("spa", "minor", "确认 spa 还是拉美西 spa-M9"),
    "西班牙语": ("spa", "minor", "确认 spa 还是拉美西 spa-M9"),
    "拉美西": ("spa-M9", "minor", ""),
    "拉美西班牙语": ("spa-M9", "minor", ""),
    "fr": ("fre", "minor", ""),
    "fr-fr": ("fre", "minor", ""),
    "fr_fr": ("fre", "minor", ""),
    "fre": ("fre", "minor", ""),
    "french": ("fre", "minor", ""),
    "法语": ("fre", "minor", ""),
    "法文": ("fre", "minor", ""),
    "id": ("ind", "minor", ""),
    "id-id": ("ind", "minor", ""),
    "id_id": ("ind", "minor", ""),
    "ind": ("ind", "minor", ""),
    "indonesian": ("ind", "minor", ""),
    "印尼语": ("ind", "minor", ""),
    "印度尼西亚语": ("ind", "minor", ""),
    "it": ("ita", "minor", ""),
    "it-it": ("ita", "minor", ""),
    "it_it": ("ita", "minor", ""),
    "ita": ("ita", "minor", ""),
    "italian": ("ita", "minor", ""),
    "意语": ("ita", "minor", ""),
    "意大利语": ("ita", "minor", ""),
    "pt": ("por", "minor", "确认 por 还是巴葡 por-BR"),
    "pt-br": ("por-BR", "minor", ""),
    "pt_br": ("por-BR", "minor", ""),
    "pt-pt": ("por-PT", "minor", ""),
    "pt_pt": ("por-PT", "minor", ""),
    "por": ("por", "minor", ""),
    "portuguese": ("por", "minor", "确认 por 还是巴葡 por-BR"),
    "brazilian portuguese": ("por-BR", "minor", ""),
    "葡语": ("por", "minor", "确认 por 还是巴葡 por-BR"),
    "葡萄牙语": ("por", "minor", "确认 por 还是巴葡 por-BR"),
    "巴葡": ("por-BR", "minor", ""),
    "巴西葡萄牙语": ("por-BR", "minor", ""),
    "ru": ("rus", "minor", ""),
    "ru-ru": ("rus", "minor", ""),
    "ru_ru": ("rus", "minor", ""),
    "rus": ("rus", "minor", ""),
    "russian": ("rus", "minor", ""),
    "俄语": ("rus", "minor", ""),
    "俄文": ("rus", "minor", ""),
    "th": ("tha", "minor", ""),
    "th-th": ("tha", "minor", ""),
    "th_th": ("tha", "minor", ""),
    "tha": ("tha", "minor", ""),
    "thai": ("tha", "minor", ""),
    "泰语": ("tha", "minor", ""),
    "泰文": ("tha", "minor", ""),
    "tr": ("tur", "minor", ""),
    "tr-tr": ("tur", "minor", ""),
    "tr_tr": ("tur", "minor", ""),
    "tur": ("tur", "minor", ""),
    "turkish": ("tur", "minor", ""),
    "土语": ("tur", "minor", ""),
    "土耳其语": ("tur", "minor", ""),
    "vi": ("vie", "minor", ""),
    "vi-vn": ("vie", "minor", ""),
    "vi_vn": ("vie", "minor", ""),
    "vie": ("vie", "minor", ""),
    "vietnamese": ("vie", "minor", ""),
    "越语": ("vie", "minor", ""),
    "越南语": ("vie", "minor", ""),
    "pl": ("pol", "minor", ""),
    "pl-pl": ("pol", "minor", ""),
    "pol": ("pol", "minor", ""),
    "polish": ("pol", "minor", ""),
    "波兰语": ("pol", "minor", ""),
    "nl": ("dut", "minor", ""),
    "nl-nl": ("dut", "minor", ""),
    "dut": ("dut", "minor", ""),
    "dutch": ("dut", "minor", ""),
    "荷兰语": ("dut", "minor", ""),
    "ms": ("msa", "minor", ""),
    "ms-my": ("msa", "minor", ""),
    "msa": ("msa", "minor", ""),
    "malay": ("msa", "minor", ""),
    "马来语": ("msa", "minor", ""),
    "hi": ("hin", "minor", ""),
    "hi-in": ("hin", "minor", ""),
    "hin": ("hin", "minor", ""),
    "hindi": ("hin", "minor", ""),
    "印地语": ("hin", "minor", ""),
    "sv": ("swe", "minor", ""),
    "sv-se": ("swe", "minor", ""),
    "swe": ("swe", "minor", ""),
    "swedish": ("swe", "minor", ""),
    "瑞典语": ("swe", "minor", ""),
    "tl": ("tgl", "minor", ""),
    "fil": ("tgl", "minor", ""),
    "tgl": ("tgl", "minor", ""),
    "tagalog": ("tgl", "minor", ""),
    "filipino": ("tgl", "minor", ""),
    "菲律宾语": ("tgl", "minor", ""),
}

README_SHEET_RE = re.compile(
    r"^(info(rmation)?|readme|read\s*me|overview|guide|notes?|summary|目录|说明|使用说明|填写说明|备注|版本记录|changelog)",
    re.IGNORECASE,
)

LENGTH_LIMIT_RE = re.compile(
    r"(max(imum)?\s*len(gth)?|max(imum)?\b|char(acter)?\s*limit|length\s*limit|all\s*limits?|limit\b|字符限制|长度限制|字数限制|上限)",
    re.IGNORECASE,
)

KEY_CONTEXT_RE = re.compile(
    r"^(key|loc\s*id|string\s*id|text\s*id|unique\s*name|context(\s*id)?|str\s*key|msg\s*id|tid|id)$",
    re.IGNORECASE,
)

# Identifier columns ending with 'id' (e.g. NPC ID, Item ID, Quest_ID, Dialog ID) must NOT match Indonesian 'id'
NON_LANG_ID_HEADER_RE = re.compile(
    r"^(?:(?!target|tgt|source|src|translation|trans|loc|l10n|lang|language)[A-Za-z0-9\u4e00-\u9fff]+[\s_-]+)id$",
    re.IGNORECASE,
)

SOURCE_GENERIC_RE = re.compile(
    r"^(source|src|text|source\s*text|original(\s*text)?|content|原文|源文|源文本)$",
    re.IGNORECASE,
)

# Comment headers take priority over embedded language markers like 'Comment (EN)' or 'Note_ZH'
COMMENT_PRIORITY_RE = re.compile(
    r"((?<![A-Za-z])(?:comment|notes?|remark)(?![A-Za-z])|translation\s*comment|context\s*note|source\s*location|额外信息|注释|备注|说明|译者注)",
    re.IGNORECASE,
)

COMMENT_RE = re.compile(
    r"((?<![A-Za-z])(?:comment|notes?|remark|speaker|scene|tag)(?![A-Za-z])|context\s*note|source\s*location|额外信息|注释|备注|说明|角色|场景)",
    re.IGNORECASE,
)

NOT_IMPORTED_META_RE = re.compile(
    r"^(namespace|textsimilarityinfo|similarity|status|version|batch|owner|modified|updated|itemid|shortname)$",
    re.IGNORECASE,
)

# Safe, non-greedy exclusion regex detectors (tested on memoQ .NET Regex engine)
SAFE_REGEX_CANDIDATES: List[Dict[str, Any]] = [
    {
        "id": "xml_selfclose",
        "label": "自闭合富文本标签",
        "expression": r"<[A-Za-z_][^/<>\r\n]*/>",
        "tagtype": "Empty",
        "required": True,
    },
    {
        "id": "xml_open",
        "label": "富文本开标签",
        "expression": r"<[A-Za-z_][^/<>\r\n]*>",
        "tagtype": "Open",
        "required": True,
    },
    {
        "id": "xml_close",
        "label": "富文本闭标签（含 UE </>）",
        "expression": r"</[A-Za-z_0-9]*>",
        "tagtype": "Close",
        "required": True,
    },
    {
        "id": "curly_var",
        "label": "花括号变量",
        "expression": r"\{[^{}\r\n]+\}",
        "tagtype": "Empty",
        "required": True,
    },
    {
        "id": "printf_fmt",
        "label": "Printf 格式符 (%s/%d/%.1f/%02d)",
        "expression": r"%(?:\d+\$)?[+\-# 0]*(?:\d+)?(?:\.\d+)?(?:ll?|h)?[sdifuxXoegc]",
        "tagtype": "Empty",
        "required": True,
    },
    {
        "id": "literal_newline",
        "label": "字面转义换行符 (\\n)",
        "expression": r"\\n",
        "tagtype": "Empty",
        "required": True,
    },
    {
        "id": "html_entity",
        "label": "HTML 实体",
        "expression": r"&[A-Za-z0-9#]+?;",
        "tagtype": "Empty",
        "required": True,
    },
]

# High-false-positive patterns: report for human confirmation only, never auto-enable blindly
CAUTION_PATTERNS: List[Tuple[str, str, str]] = [
    ("square_bracket", r"\[[^\[\]\r\n]+\]", "中括号内容（易误伤正文标注，须人工确认是否为引擎标签）"),
    ("dollar_var", r"\$[A-Za-z_][A-Za-z0-9_]*", "$变量（须确认非货币/普通符号）"),
    ("at_token", r"@[A-Za-z0-9_]+", "@标记（须确认非邮箱或称呼）"),
    ("literal_tab", r"\\t", "字面制表符 \\t（请确认是否需作为标签保护）"),
    ("suspicious_backslash", r"\\[a-mo-qs-su-zA-Z]%?", "异常反斜杠序列（如 \\d% 疑似原表笔误，须人工核实）"),
]


def has_nested_braces(text: str) -> bool:
    """Detect nested curly braces (e.g. ICU MessageFormat `{count, plural, one {# item} other {# items}}`)."""
    depth = 0
    for ch in text:
        if ch == "{":
            depth += 1
            if depth >= 2:
                return True
        elif ch == "}":
            depth = max(depth - 1, 0)
    return False


def detect_script_lang(samples: List[str]) -> Optional[Tuple[str, str]]:
    """Heuristic language guess from sample strings when header is generic ('Text'/'Source')."""
    joined = " ".join(samples)
    if not joined.strip():
        return None
    cjk = len(re.findall(r"[\u4e00-\u9fff]", joined))
    jp_kana = len(re.findall(r"[\u3040-\u30ff]", joined))
    ko_hangul = len(re.findall(r"[\uac00-\ud7af]", joined))
    latin = len(re.findall(r"[A-Za-z]", joined))
    if jp_kana >= 3:
        return ("jpn", "cjk_t")
    if ko_hangul >= 3:
        return ("kor", "cjk_t")
    if cjk >= 3 and cjk * 2 >= latin:
        return ("zho-CN", "zh_src")
    if latin >= 5:
        return ("eng", "en")
    return None


def parse_header_language(header: str) -> Optional[Tuple[str, str, str]]:
    """Extract language info from headers like 'en', 'Source(en)', 'TARGET(ZH-CN)', 'French [fr-FR]'."""
    h = header.strip()
    low = h.lower()
    if not low:
        return None
    # Guard: 'NPC ID', 'Item ID', 'Quest_ID', 'Dialog ID' are IDs, NEVER Indonesian 'id'
    if NON_LANG_ID_HEADER_RE.match(h):
        return None
    if low in LANG_HEADER_MAP:
        return LANG_HEADER_MAP[low]
    # Check bracketed or parenthesized language code: Source(en), TARGET(ZH-CN), French [fr-FR]
    for m in re.finditer(r"[\(\[]([^\)\]]+)[\)\]]", h):
        inner = m.group(1).strip().lower()
        if inner in LANG_HEADER_MAP:
            return LANG_HEADER_MAP[inner]
    # Check suffix/prefix tokens: 'Target zh-CN', 'Name Target ja-JP', 'Dialog Text JA'
    tokens = [t for t in re.split(r"[\s_/|:-]+", low) if t]
    for size in (2, 1):
        if len(tokens) >= size:
            tail = " ".join(tokens[-size:])
            if tail == "id" and size == 1:
                # Only treat trailing 'id' as Indonesian when preceded by explicit translation/language cue
                prev = tokens[-2] if len(tokens) >= 2 else ""
                if prev not in ("target", "tgt", "source", "src", "translation", "trans", "localization", "l10n", "lang"):
                    continue
            if tail in LANG_HEADER_MAP:
                return LANG_HEADER_MAP[tail]
            tail_hyphen = "-".join(tokens[-size:])
            if tail_hyphen in LANG_HEADER_MAP:
                return LANG_HEADER_MAP[tail_hyphen]
    return None


def parse_length_limit_target_lang(header: str) -> Optional[str]:
    """If a length-limit header names a specific language (e.g. 'English maximum'), return its memoQ code."""
    low = header.lower()
    if re.search(r"\ball\b|全语|通用|所有", low):
        return None
    for alias, (mq_code, _, _) in sorted(LANG_HEADER_MAP.items(), key=lambda x: -len(x[0])):
        is_ascii = all(ord(ch) < 128 for ch in alias)
        if is_ascii:
            # Always require ASCII word boundaries so 'eng' never matches 'length', 'ara' never matches 'character', etc.
            if re.search(rf"(?<![a-z0-9]){re.escape(alias)}(?![a-z0-9])", low):
                return mq_code
        else:
            if alias in low:
                return mq_code
    return None


def analyze_workbook(path: Path, header_row: int = 1) -> Dict[str, Any]:
    suffix = path.suffix.lower()
    if suffix == ".xls":
        raise ValueError(
            "不支持旧版二进制 .xls 格式，请先在 Excel 中另存为 .xlsx 后再分析。"
        )
    if suffix == ".csv":
        raise ValueError(
            "当前分析脚本仅支持 .xlsx / .xlsm 工作簿；若需处理 .csv，请确认分隔符与编码或转为 .xlsx 后分析。"
        )
    if suffix not in (".xlsx", ".xlsm", ".xltx", ".xltm"):
        raise ValueError(f"不支持的文件扩展名 {suffix!r}，请提供 .xlsx 或 .xlsm 文件。")

    wb_val = openpyxl.load_workbook(path, data_only=True)
    wb_fml = openpyxl.load_workbook(path, data_only=False)

    visible_sheets: List[str] = []
    hidden_sheets: List[str] = []
    sheets_report: List[Dict[str, Any]] = []
    visible_idx = 0

    for phys_idx, name in enumerate(wb_val.sheetnames, 1):
        ws = wb_val[name]
        ws_f = wb_fml[name]
        is_visible = ws.sheet_state == "visible"
        if is_visible:
            visible_idx += 1
            visible_sheets.append(name)
        else:
            hidden_sheets.append(name)

        hidden_rows = [r for r, dim in ws.row_dimensions.items() if dim.hidden]
        hidden_cols = [c for c, dim in ws.column_dimensions.items() if dim.hidden]
        merged_ranges = [str(rng) for rng in ws.merged_cells.ranges]
        autofilter = ws.auto_filter.ref if ws.auto_filter else None

        data_row_count = max(ws.max_row - header_row, 0)
        columns_info: List[Dict[str, Any]] = []
        col_values_cache: Dict[str, List[Optional[str]]] = {}

        for c in range(1, ws.max_column + 1):
            col_let = get_column_letter(c)
            raw_hdr = ws.cell(header_row, c).value
            hdr = str(raw_hdr).strip() if raw_hdr is not None else ""

            non_empty = 0
            formula_cnt = 0
            real_lf_cnt = 0
            lead0_cnt = 0
            comment_cnt = 0
            nbsp_cnt = 0
            fills = collections.Counter()
            samples: List[str] = []
            vals_list: List[Optional[str]] = []
            distinct_vals = set()

            for r in range(header_row + 1, ws.max_row + 1):
                cell = ws.cell(r, c)
                v = cell.value
                vf = ws_f.cell(r, c).value
                if isinstance(vf, str) and vf.startswith("="):
                    formula_cnt += 1
                if cell.comment:
                    comment_cnt += 1
                if cell.fill and cell.fill.fill_type:
                    rgb = getattr(cell.fill.fgColor, "rgb", None)
                    theme = getattr(cell.fill.fgColor, "theme", None)
                    fills[(cell.fill.fill_type, str(rgb) if isinstance(rgb, str) else f"theme:{theme}")] += 1

                if v is not None and str(v).strip() != "":
                    s = str(v)
                    non_empty += 1
                    distinct_vals.add(s)
                    vals_list.append(s)
                    if isinstance(v, str) and re.fullmatch(r"0\d+", s.strip()):
                        lead0_cnt += 1
                    if "\n" in s or "\r" in s:
                        real_lf_cnt += 1
                    if "\xa0" in s:
                        nbsp_cnt += 1
                    if len(samples) < 4:
                        samples.append(s[:80])
                else:
                    vals_list.append(None)

            if not hdr and non_empty == 0:
                continue

            col_values_cache[col_let] = vals_list
            columns_info.append({
                "column": col_let,
                "header": hdr,
                "non_empty": non_empty,
                "total_rows": data_row_count,
                "unique_count": len(distinct_vals),
                "formulas": formula_cnt,
                "real_lf_rows": real_lf_cnt,
                "leading_zero_rows": lead0_cnt,
                "excel_comments": comment_cnt,
                "nbsp_rows": nbsp_cnt,
                "distinct_fills": len(fills),
                "samples": samples,
                "suggested_role": "NotImported",
                "suggested_lang": "",
                "lang_group": "",
                "for_column": "",
                "ambiguity": "",
                "reason": "",
            })

        # Determine if sheet is a Readme / Information sheet
        is_readme = bool(README_SHEET_RE.match(name.strip()))
        lang_hits = sum(
            1
            for ci in columns_info
            if not COMMENT_PRIORITY_RE.search(ci["header"])
            and (parse_header_language(ci["header"]) or SOURCE_GENERIC_RE.match(ci["header"]))
        )
        if not is_readme and lang_hits == 0 and data_row_count <= 25 and len(columns_info) <= 4:
            is_readme = True

        warnings: List[str] = []
        if hidden_rows:
            warnings.append(f"含 {len(hidden_rows)} 行隐藏行（默认 ExcludeHiddenRows=True 不导入）")
        if hidden_cols:
            warnings.append(f"含隐藏列: {', '.join(hidden_cols)}")
        if merged_ranges:
            warnings.append(f"含 {len(merged_ranges)} 处合并单元格（导出回填前须核对）")
        if autofilter:
            warnings.append(f"存在筛选状态 ({autofilter})，建议导入前确认是否取消筛选")

        workflow_mode = "skip"
        pivot_plan: Optional[Dict[str, Any]] = None
        regex_candidates: List[Dict[str, Any]] = []
        caution_findings: List[Dict[str, Any]] = []
        icu_nested_cells: List[Dict[str, str]] = []
        source_real_lf = 0

        if is_visible and not is_readme:
            key_cols: List[Dict[str, Any]] = []
            lang_cols: List[Dict[str, Any]] = []
            limit_cols: List[Dict[str, Any]] = []
            comment_cols: List[Dict[str, Any]] = []

            # Pre-detect whether the sheet has an ISO2/language block so bare lowercase 'id' (Indonesian)
            # is never misclassified as an identifier 'ID' column.
            other_lang_col_indices = {
                idx_c
                for idx_c, ci in enumerate(columns_info)
                if ci["header"].strip().lower() != "id"
                and not COMMENT_PRIORITY_RE.search(ci["header"])
                and parse_header_language(ci["header"])
            }
            has_explicit_key = any(
                KEY_CONTEXT_RE.match(ci["header"]) and ci["header"].strip().lower() != "id"
                for ci in columns_info
            )

            for idx_c, ci in enumerate(columns_info):
                hdr = ci["header"]
                if ci["formulas"] > 0:
                    warnings.append(f"列 {ci['column']} ({hdr}) 含 {ci['formulas']} 个公式（默认不导入公式）")
                if ci["excel_comments"] > 0:
                    warnings.append(f"列 {ci['column']} ({hdr}) 含 {ci['excel_comments']} 条 Excel 批注")
                if ci["distinct_fills"] > 1:
                    warnings.append(f"列 {ci['column']} ({hdr}) 存在 {ci['distinct_fills']} 种单元格填充色，请确认是否按颜色筛选")

                is_indonesian_id = (
                    hdr.strip().lower() == "id"
                    and (
                        (idx_c - 1 in other_lang_col_indices or idx_c + 1 in other_lang_col_indices)
                        or (has_explicit_key and ci["non_empty"] == 0)
                        or (hdr.strip() == "id" and len(other_lang_col_indices) >= 3 and idx_c >= 2)
                    )
                )

                if LENGTH_LIMIT_RE.search(hdr):
                    ci["suggested_role"] = "LengthLimit"
                    ci["reason"] = "表头匹配长度限制"
                    limit_cols.append(ci)
                elif COMMENT_PRIORITY_RE.search(hdr):
                    # Must precede language header matching so 'Comment (EN)' / 'Note_ZH' are never treated as Translation
                    ci["suggested_role"] = "Comment"
                    ci["reason"] = "译员参考注释列"
                    comment_cols.append(ci)
                elif KEY_CONTEXT_RE.match(hdr) and not is_indonesian_id:
                    ci["suggested_role"] = "Context"
                    ci["reason"] = "唯一标识列"
                    key_cols.append(ci)
                elif NON_LANG_ID_HEADER_RE.match(hdr):
                    ci["suggested_role"] = "NotImported"
                    ci["reason"] = "内部编号/业务 ID 列（非印尼语列）"
                elif SOURCE_GENERIC_RE.match(hdr):
                    guessed = detect_script_lang(ci["samples"])
                    ci["suggested_role"] = "SourceText"
                    if guessed:
                        ci["suggested_lang"], ci["lang_group"] = guessed
                    else:
                        ci["ambiguity"] = "源列语种无法从样句判断，请人工确认"
                    ci["reason"] = "通用源文本表头"
                    lang_cols.append(ci)
                elif parse_header_language(hdr):
                    mq_code, grp, amb = parse_header_language(hdr)
                    ci["suggested_lang"] = mq_code
                    ci["lang_group"] = grp
                    ci["ambiguity"] = amb
                    if re.search(r"\bsource\b|\bsrc\b|原文|源文", hdr, re.IGNORECASE):
                        ci["suggested_role"] = "SourceText"
                        ci["reason"] = "表头显式标明源语言"
                    elif re.search(r"\btarget\b|\btgt\b|译文", hdr, re.IGNORECASE):
                        ci["suggested_role"] = "Translation"
                        ci["reason"] = "表头显式标明目标语言"
                    else:
                        ci["suggested_role"] = "Translation"
                        ci["reason"] = "语言代码/名称表头"
                    lang_cols.append(ci)
                elif NOT_IMPORTED_META_RE.match(hdr.replace(" ", "")):
                    ci["suggested_role"] = "NotImported"
                    ci["reason"] = "内部/冗余元数据列"
                elif COMMENT_RE.search(hdr):
                    ci["suggested_role"] = "Comment"
                    ci["reason"] = "译员参考注释列"
                    comment_cols.append(ci)
                else:
                    ci["suggested_role"] = "NotImported"
                    ci["reason"] = "未识别业务列（待确认）"

            # Resolve multiple Key candidates (prefer semantic Unique Name over numeric ID)
            if len(key_cols) >= 2:
                semantic_keys = [k for k in key_cols if k["header"].lower() != "id"]
                chosen = semantic_keys[0] if semantic_keys else key_cols[0]
                for k in key_cols:
                    if k is not chosen:
                        k["suggested_role"] = "Comment"
                        k["reason"] = f"已有语义唯一 Key ({chosen['column']}:{chosen['header']})，此编号列改为注释"

            # Choose primary SourceText if none explicitly marked
            explicit_sources = [c for c in lang_cols if c["suggested_role"] == "SourceText"]
            if not explicit_sources and lang_cols:
                zh_non_empty = [c for c in lang_cols if c["lang_group"] == "zh_src" and c["non_empty"] > 0]
                en_non_empty = [c for c in lang_cols if c["lang_group"] == "en" and c["non_empty"] > 0]
                any_non_empty = [c for c in lang_cols if c["non_empty"] > 0]
                primary = (zh_non_empty or en_non_empty or any_non_empty or lang_cols)[0]
                primary["suggested_role"] = "SourceText"
                primary["reason"] = "非空源语言列"
                explicit_sources = [primary]

            # Detect duplicate source column & bind translations + length limits
            if len(explicit_sources) == 1:
                src_col = explicit_sources[0]
                src_vals = col_values_cache.get(src_col["column"], [])
                for c in lang_cols:
                    if c is src_col:
                        continue
                    if (
                        c["suggested_lang"] == src_col["suggested_lang"]
                        and col_values_cache.get(c["column"], []) == src_vals
                        and src_col["non_empty"] > 0
                    ):
                        c["suggested_role"] = "NotImported"
                        c["reason"] = f"与源列 {src_col['column']} ({src_col['header']}) 内容 100% 相同，避免重复导入"
                        warnings.append(f"列 {c['column']} ({c['header']}) 与源列 {src_col['column']} 内容完全一致，已默认设为 NotImported")

                for c in lang_cols:
                    if c["suggested_role"] == "Translation":
                        c["for_column"] = src_col["column"]

                empty_src = data_row_count - src_col["non_empty"]
                if empty_src > 0:
                    warnings.append(f"源列 {src_col['column']} 有 {empty_src} 行空值，memoQ 导入时会自动跳过")
                if src_col["non_empty"] > src_col["unique_count"]:
                    dup_cnt = src_col["non_empty"] - src_col["unique_count"]
                    warnings.append(f"源列 {src_col['column']} 含 {dup_cnt} 处重复原文，务必保留 Context 列以区分 101% 匹配")
                source_real_lf = src_col["real_lf_rows"]
                if source_real_lf > 0:
                    warnings.append(f"源列 {src_col['column']} 含 {source_real_lf} 行单元格内硬回车，需确认按换行断句或作为行内标签（二选一互斥）")

                for lc in limit_cols:
                    target_lang = parse_length_limit_target_lang(lc["header"])
                    if target_lang:
                        matched_t = [
                            c
                            for c in lang_cols
                            if c["suggested_role"] == "Translation"
                            and c["suggested_lang"].split("-")[0] == target_lang.split("-")[0]
                        ]
                        if matched_t:
                            lc["for_column"] = matched_t[0]["column"]
                            lc["reason"] = f"分语种限长，绑定目标列 {matched_t[0]['column']} ({matched_t[0]['header']})"
                        else:
                            lc["for_column"] = src_col["column"]
                            lc["ambiguity"] = f"表头指向 {target_lang}，但未找到匹配目标列，暂绑源列"
                    else:
                        lc["for_column"] = src_col["column"]
                        lc["reason"] = f"全语种共享限长，绑定源列 {src_col['column']}"

            elif len(explicit_sources) > 1:
                warnings.append(
                    f"检测到 {len(explicit_sources)} 个候选源列 ({', '.join(c['column'] for c in explicit_sources)})，属多组源+译文结构，请逐组确认 ForColumn 绑定与预期总条数"
                )

            # Check Pivot / Relay dual-filter eligibility + exact per-stage LengthLimit routing
            zh_cols = [c for c in lang_cols if c["suggested_role"] in ("SourceText", "Translation") and c["lang_group"] == "zh_src"]
            en_cols = [c for c in lang_cols if c["suggested_role"] in ("SourceText", "Translation") and c["lang_group"] == "en"]
            cjk_cols = [c for c in lang_cols if c["suggested_role"] == "Translation" and c["lang_group"] == "cjk_t"]
            minor_cols = [c for c in lang_cols if c["suggested_role"] == "Translation" and c["lang_group"] == "minor"]

            if zh_cols and en_cols and minor_cols and len(explicit_sources) == 1:
                workflow_mode = "dual_pivot"
                s1_src = zh_cols[0]["column"]
                s2_src = en_cols[0]["column"]
                s1_target_set = {c["column"] for c in (en_cols + cjk_cols)}
                s2_target_set = {c["column"] for c in minor_cols}

                s1_limits: List[Dict[str, str]] = []
                s2_limits: List[Dict[str, str]] = []
                for lc in limit_cols:
                    fc = lc["for_column"]
                    if fc == s1_src:
                        # Global length limit applies in both stages, bound to each stage's own SourceText
                        s1_limits.append({"column": lc["column"], "for_column": s1_src, "scope": "all"})
                        s2_limits.append({"column": lc["column"], "for_column": s2_src, "scope": "all"})
                    elif fc in s1_target_set:
                        s1_limits.append({"column": lc["column"], "for_column": fc, "scope": "target"})
                    elif fc in s2_target_set:
                        s2_limits.append({"column": lc["column"], "for_column": fc, "scope": "target"})

                pivot_plan = {
                    "stage1_zh_source": s1_src,
                    "stage1_targets": [c["column"] for c in (en_cols + cjk_cols)],
                    "stage1_target_langs": [c["suggested_lang"] for c in (en_cols + cjk_cols)],
                    "stage1_length_limits": s1_limits,
                    "stage2_en_source": s2_src,
                    "stage2_targets": [c["column"] for c in minor_cols],
                    "stage2_target_langs": [c["suggested_lang"] for c in minor_cols],
                    "stage2_length_limits": s2_limits,
                    "stage2_zh_column_default": "NotImported",
                }
            else:
                workflow_mode = "single"

            # Scan tags/variables STRICTLY on candidate SourceText and non-empty Translation columns
            scan_cols = [
                c
                for c in columns_info
                if c["suggested_role"] == "SourceText" or (c["suggested_role"] == "Translation" and c["non_empty"] > 0)
            ]

            # 1) Check for ICU MessageFormat / nested curly braces FIRST
            for ci in scan_cols:
                vals = col_values_cache.get(ci["column"], [])
                for idx_r, s in enumerate(vals, header_row + 1):
                    if s and has_nested_braces(s):
                        if len(icu_nested_cells) < 5:
                            icu_nested_cells.append({"cell": f"{ci['column']}{idx_r}", "text": s[:140]})
            if icu_nested_cells:
                warnings.append(
                    f"检测到 {len(icu_nested_cells)}+ 处嵌套花括号（疑似 ICU MessageFormat，如 {icu_nested_cells[0]['cell']}），常规花括号正则会破坏语法，已暂停自动推荐 curly_var，请人工确认！"
                )

            # 2) Safe regex candidates
            for cand in SAFE_REGEX_CANDIDATES:
                if cand["id"] == "curly_var" and icu_nested_cells:
                    continue
                rx = re.compile(cand["expression"])
                hits = collections.Counter()
                examples: List[Dict[str, str]] = []
                for ci in scan_cols:
                    vals = col_values_cache.get(ci["column"], [])
                    for idx_r, s in enumerate(vals, header_row + 1):
                        if not s:
                            continue
                        found = rx.findall(s)
                        if found:
                            for tok in found:
                                hits[tok] += 1
                            if len(examples) < 3:
                                examples.append({"cell": f"{ci['column']}{idx_r}", "text": s[:120]})
                if hits:
                    regex_candidates.append({
                        "id": cand["id"],
                        "label": cand["label"],
                        "expression": cand["expression"],
                        "tagtype": cand["tagtype"],
                        "required": cand["required"],
                        "total_hits": sum(hits.values()),
                        "top_tokens": hits.most_common(8),
                        "examples": examples,
                    })

            # 3) Caution patterns (human review only)
            for cid, cpat, cnote in CAUTION_PATTERNS:
                rx = re.compile(cpat)
                hits = collections.Counter()
                examples = []
                for ci in scan_cols:
                    vals = col_values_cache.get(ci["column"], [])
                    for idx_r, s in enumerate(vals, header_row + 1):
                        if not s:
                            continue
                        found = rx.findall(s)
                        if found:
                            for tok in found:
                                hits[tok] += 1
                            if len(examples) < 2:
                                examples.append({"cell": f"{ci['column']}{idx_r}", "text": s[:120]})
                if hits:
                    caution_findings.append({
                        "id": cid,
                        "note": cnote,
                        "total_hits": sum(hits.values()),
                        "top_tokens": hits.most_common(6),
                        "examples": examples,
                    })

        sheets_report.append({
            "physical_index": phys_idx,
            "visible_index": visible_idx if is_visible else None,
            "name": name,
            "state": ws.sheet_state,
            "is_readme": is_readme,
            "max_row": ws.max_row,
            "max_column": ws.max_column,
            "data_rows": data_row_count,
            "workflow_mode": workflow_mode,
            "pivot_plan": pivot_plan,
            "source_real_lf_rows": source_real_lf,
            "warnings": warnings,
            "icu_nested_cells": icu_nested_cells,
            "columns": columns_info,
            "regex_candidates": regex_candidates,
            "caution_findings": caution_findings,
        })

    wb_val.close()
    wb_fml.close()

    workbook_warnings: List[str] = []
    if header_row > 1:
        workbook_warnings.append(
            f"当前指定表头在第 {header_row} 行；memoQ 多语言过滤器仅支持第 1 行为表头（FirstRowContainsColumnNames），导入前须先移除或隐藏前 {header_row - 1} 行，否则前几行会被当作源文导入"
        )
    if hidden_sheets:
        workbook_warnings.append(
            f"含 {len(hidden_sheets)} 个隐藏 Sheet ({', '.join(hidden_sheets)})；memoQ 在 ImportHiddenSheets=False 下仅按可见 Sheet 顺序编号"
        )

    # Workbook-level heterogeneous visible data sheet checks
    active_sheets = [sh for sh in sheets_report if sh["state"] == "visible" and not sh["is_readme"]]
    if len(active_sheets) >= 2:
        src_lang_sets = {
            tuple(sorted({c["suggested_lang"] for c in sh["columns"] if c["suggested_role"] == "SourceText"}))
            for sh in active_sheets
        }
        if len(src_lang_sets) > 1:
            workbook_warnings.append(
                "多个可见数据 Sheet 的源语言不一致，memoQ 单份过滤器仅允许一个 SourceLanguage，建议拆分为多份过滤器或拆分工作簿导入"
            )
        wf_modes = {sh["workflow_mode"] for sh in active_sheets}
        if len(wf_modes) > 1:
            workbook_warnings.append(
                "多个可见数据 Sheet 的接力模式不一致（部分适合两段接力、部分仅单段），请确认是否按 Sheet 拆套生成过滤器"
            )

    return {
        "file_path": str(path),
        "file_name": path.name,
        "header_row": header_row,
        "total_sheets": len(sheets_report),
        "visible_sheets": visible_sheets,
        "hidden_sheets": hidden_sheets,
        "workbook_warnings": workbook_warnings,
        "sheets": sheets_report,
    }


def render_markdown(report: Dict[str, Any]) -> str:
    lines: List[str] = [
        f"# Excel 诊断报告：{report['file_name']}",
        "",
        f"- 工作表总数：{report['total_sheets']}（可见 {len(report['visible_sheets'])}，隐藏 {len(report['hidden_sheets'])}）",
    ]
    for w in report["workbook_warnings"]:
        lines.append(f"- ⚠️ {w}")
    lines.append("")

    for sh in report["sheets"]:
        vis_tag = f"可见 #{sh['visible_index']}" if sh["visible_index"] else f"隐藏 ({sh['state']})"
        readme_tag = " · 说明页（建议全不导入）" if sh["is_readme"] else ""
        lines.append(
            f"## Sheet {sh['physical_index']}：`{sh['name']}`（{vis_tag}，{sh['data_rows']} 行 × {sh['max_column']} 列{readme_tag}）"
        )
        if sh["warnings"]:
            for w in sh["warnings"]:
                lines.append(f"- ⚠️ {w}")
        if sh["workflow_mode"] == "dual_pivot" and sh["pivot_plan"]:
            pp = sh["pivot_plan"]
            s1_lim = (
                "；限长:" + ",".join(f"{x['column']}->{x['for_column']}" for x in pp["stage1_length_limits"])
                if pp["stage1_length_limits"]
                else ""
            )
            s2_lim = (
                "；限长:" + ",".join(f"{x['column']}->{x['for_column']}" for x in pp["stage2_length_limits"])
                if pp["stage2_length_limits"]
                else ""
            )
            lines.append(
                f"- **建议两段接力拆套**：过滤器 1（`{pp['stage1_zh_source']}` 中 → {', '.join(pp['stage1_target_langs'])}{s1_lim}）；"
                f"过滤器 2（`{pp['stage2_en_source']}` 英 → {', '.join(pp['stage2_target_langs'])}{s2_lim}）"
            )
        if sh["state"] != "visible" or sh["is_readme"]:
            lines.append("")
            continue

        lines.extend([
            "",
            "| 列 | 表头 | 非空 | 建议角色 | 绑定列 | 语言码 | 说明 / 待确认 |",
            "|---|---|---|---|---|---|---|",
        ])
        for ci in sh["columns"]:
            note = ci["reason"] + (f"；⚠️ {ci['ambiguity']}" if ci["ambiguity"] else "")
            lines.append(
                f"| {ci['column']} | `{ci['header']}` | {ci['non_empty']}/{ci['total_rows']} | "
                f"{ci['suggested_role']} | {ci['for_column'] or '—'} | {ci['suggested_lang'] or '—'} | {note} |"
            )

        if sh["regex_candidates"]:
            lines.extend([
                "",
                "### 候选正则规则（仅扫描源列与非空译文列）",
                "| 类型 | 正则表达式 | 标签类型 | 命中数 | 样例 Token |",
                "|---|---|---|---|---|",
            ])
            for rc in sh["regex_candidates"]:
                toks = ", ".join(f"`{k}`×{v}" for k, v in rc["top_tokens"][:5])
                lines.append(f"| {rc['label']} | `{rc['expression']}` | {rc['tagtype']} | {rc['total_hits']} | {toks} |")
        else:
            lines.append("\n- 源文/已有译文列未检出标签或占位符（可直接生成纯 `MuLiDelimitedConverter`）。")

        if sh["caution_findings"]:
            lines.append("\n### 需人工核实的特殊片段（未自动加入正则）")
            for cf in sh["caution_findings"]:
                toks = ", ".join(f"`{k}`×{v}" for k, v in cf["top_tokens"][:5])
                lines.append(f"- ⚠️ {cf['note']}：{toks}")
        lines.append("")

    return "\n".join(lines)


def main() -> int:
    parser = argparse.ArgumentParser(description="Analyze a game localization Excel workbook for memoQ filter generation.")
    parser.add_argument("excel_path", help="Path to .xlsx / .xlsm file")
    parser.add_argument("--header-row", type=int, default=1, help="1-based header row index (default: 1)")
    parser.add_argument("--markdown", action="store_true", help="Print Markdown confirmation summary instead of JSON")
    parser.add_argument("--out", help="Optional output file path")
    args = parser.parse_args()

    path = Path(args.excel_path)
    if not path.exists():
        print(f"File not found: {path}", file=sys.stderr)
        return 1

    try:
        report = analyze_workbook(path, header_row=args.header_row)
    except ValueError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 2

    output = render_markdown(report) if args.markdown else json.dumps(report, ensure_ascii=False, indent=2)
    if args.out:
        Path(args.out).write_text(output, encoding="utf-8")
    else:
        sys.stdout.reconfigure(encoding="utf-8")
        print(output)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
