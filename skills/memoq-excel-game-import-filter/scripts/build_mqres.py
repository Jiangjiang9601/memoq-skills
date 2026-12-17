# -*- coding: utf-8 -*-
"""
Deterministic memoQ 12.x filter (.mqres) builder and validator for game localization Excel files.
Verified on memoQ 12.6 across:
  - Single-sheet & multi-sheet workbooks (with hidden sheets before visible sheets)
  - Existing target translations imported as Edited (TargetImportMode="ImportAsEdited")
  - Per-language and all-language character length limits (MeaningRaw="7")
  - Line-break segmentation vs inline line-break tag mutual exclusion
  - Cascading Regex Tagger (Open / Close including UE </>, Empty vars, printf, literal \\n)
  - Dual-pivot relay pairs (ZH -> EN+CJK, EN -> Minor Languages)
"""

from __future__ import annotations

import argparse
import datetime
import json
import re
import sys
import uuid
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any, Dict, List, Tuple
from xml.sax.saxutils import escape

MEANING_TO_RAW: Dict[str, Tuple[str, str, bool]] = {
    "NotImported": ("NotImported", "0", False),
    "Context": ("Context", "1", True),
    "Comment": ("Comment", "2", True),
    "SourceText": ("SourceText", "4", True),
    "Translation": ("Translation", "5", True),
    # Verified on memoQ 12.6: Length limit (characters) serializes with Meaning="NotImported" & MeaningRaw="7"
    "LengthLimit": ("NotImported", "7", True),
}

TARGET_IMPORT_MODE_TO_RAW: Dict[str, str] = {
    "ImportAsEdited": "0",
    "ImportAsConfirmedAndLocked": "1",
}

MEMOQ_TO_SHORT_LANG: Dict[str, str] = {
    "zho-CN": "ZH",
    "zho-TW": "ZHTW",
    "zho-HK": "ZHHK",
    "eng": "EN",
    "eng-US": "EN",
    "eng-GB": "EN",
    "jpn": "JA",
    "kor": "KO",
    "ger": "DE",
    "ger-DE": "DE",
    "fre": "FR",
    "fre-FR": "FR",
    "spa": "ES",
    "spa-M9": "ES",
    "spa-ES": "ES",
    "por": "PT",
    "por-BR": "PTBR",
    "rus": "RU",
    "ara": "AR",
    "ita": "IT",
    "ind": "ID",
    "tha": "TH",
    "tur": "TR",
    "vie": "VI",
    "dut": "NL",
    "pol": "PL",
    "msa": "MS",
    "hin": "HI",
}

COL_LETTER_RE = re.compile(r"^[A-Z]+$")
GREEDY_DANGER_RE = re.compile(r"(?<!\\)\.[*+](?!\?)")


def sanitize_name_part(text: str) -> str:
    """Strip characters forbidden in Windows paths or memoQ '#' filename separator."""
    cleaned = re.sub(r'[#\\/:*?"<>|\r\n\t]+', "-", text).strip(" .-")
    cleaned = re.sub(r"\s+", " ", cleaned)
    return cleaned


def format_filter_name(
    project_code: str,
    file_label: str,
    source_language: str,
    target_languages: List[str],
    date_str: str | None = None,
    version_suffix: str = "",
    target_tag_override: str = "",
) -> str:
    """Format `<YYYYMMDD>_<项目简称>_<文件名称>_<源语>-<目标>[_vN]`."""
    ymd = date_str or datetime.date.today().strftime("%Y%m%d")
    proj = sanitize_name_part(project_code)
    stem = sanitize_name_part(Path(file_label).stem if "." in file_label else file_label)
    src_short = MEMOQ_TO_SHORT_LANG.get(source_language, source_language.upper())
    if target_tag_override:
        tgt_part = sanitize_name_part(target_tag_override)
    else:
        uniq: List[str] = []
        for t in target_languages:
            code = MEMOQ_TO_SHORT_LANG.get(t, t.upper())
            if code not in uniq:
                uniq.append(code)
        if not uniq:
            tgt_part = "SrcOnly"
        elif len(uniq) <= 3:
            tgt_part = "-".join(uniq)
        else:
            tgt_part = "Multi"
    base = f"{ymd}_{proj}_{stem}_{src_short}-{tgt_part}"
    if version_suffix:
        base = f"{base}_{sanitize_name_part(version_suffix)}"
    return base


def format_zh_description(
    sheet_count: int,
    col_summary: str,
    target_import_mode: str = "ImportAsEdited",
    segmentation_mode: str = "Never",
    segment_on_lb: bool = False,
    regex_summary: str = "",
) -> str:
    """Format compact Chinese description designed to fit inside memoQ's 2-line box (~60 chars)."""
    mode_zh = "已编辑" if target_import_mode == "ImportAsEdited" else "已确认锁定"
    if segment_on_lb:
        seg_zh = "换行断句"
    elif segmentation_mode == "Never":
        seg_zh = "不分句"
    else:
        seg_zh = "按规则断句"
    tail = f"正则:{regex_summary.strip()}" if regex_summary.strip() else "无标签"
    return "｜".join([f"{sheet_count}表", col_summary.strip(), f"{mode_zh}·{seg_zh}", tail])


def col_index_to_letter(idx: int) -> str:
    out: List[str] = []
    n = idx
    while n > 0:
        n, rem = divmod(n - 1, 26)
        out.append(chr(ord("A") + rem))
    return "".join(reversed(out))


def letter_to_col_index(letter: str) -> int:
    up = letter.strip().upper()
    if not COL_LETTER_RE.fullmatch(up):
        raise ValueError(f"Invalid Excel column letter: {letter!r}")
    idx = 0
    for ch in up:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx


def xml_attr(val: str) -> str:
    return escape(val, {'"': "&quot;"})


def normalize_crlf(text: str) -> str:
    return text.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "\r\n")


def validate_spec(spec: Dict[str, Any]) -> None:
    name = str(spec.get("name", "")).strip()
    if not name:
        raise ValueError("spec['name'] is required.")
    if "#" in name or re.search(r'[\\/:*?"<>|\r\n]', name):
        raise ValueError(f"spec['name'] contains forbidden character(s): {name!r}")

    source_lang = str(spec.get("source_language", "")).strip()
    if not source_lang:
        raise ValueError("spec['source_language'] is required.")

    target_mode = spec.get("target_import_mode", "ImportAsEdited")
    if target_mode not in TARGET_IMPORT_MODE_TO_RAW:
        raise ValueError(f"Unsupported target_import_mode: {target_mode!r}")

    seg_mode = spec.get("segmentation_mode", "Never")
    seg_src = bool(spec.get("should_segment_source", False))
    seg_lb = bool(spec.get("should_segment_on_line_break", False))
    inline_lb = bool(spec.get("include_inline_tag_on_line_break", False))

    if seg_lb and inline_lb:
        raise ValueError("should_segment_on_line_break and include_inline_tag_on_line_break are mutually exclusive.")
    if seg_mode == "Never" and (seg_src or seg_lb):
        raise ValueError(
            "Contradictory segmentation flags: segmentation_mode='Never' cannot be combined with should_segment_source=True or should_segment_on_line_break=True."
        )

    sheets = spec.get("sheets")
    if not isinstance(sheets, list) or not sheets:
        raise ValueError("spec['sheets'] must be a non-empty list matching visible sheets in order.")

    for s_idx, sh in enumerate(sheets, 1):
        cols = sh.get("columns", [])
        role_by_col: Dict[str, str] = {}
        for col in cols:
            letter = str(col.get("column", "")).strip().upper()
            if not COL_LETTER_RE.fullmatch(letter):
                raise ValueError(f"Sheet #{s_idx}: invalid column letter {col.get('column')!r}")
            if letter in role_by_col:
                raise ValueError(f"Sheet #{s_idx}: duplicate column definition for {letter!r}")
            role = col.get("role", "")
            if role not in MEANING_TO_RAW:
                raise ValueError(f"Sheet #{s_idx} col {letter}: unsupported role {role!r}")
            role_by_col[letter] = role

        seen_tgt_pairs: set[Tuple[str, str]] = set()
        for col in cols:
            letter = str(col["column"]).strip().upper()
            role = col["role"]
            for_col = str(col.get("for_column", "")).strip().upper()
            if for_col and not COL_LETTER_RE.fullmatch(for_col):
                raise ValueError(f"Sheet #{s_idx} col {letter}: invalid for_column {for_col!r}")

            if role == "Translation":
                if not for_col or role_by_col.get(for_col) != "SourceText":
                    raise ValueError(
                        f"Sheet #{s_idx} Translation col {letter} must set for_column to a SourceText column (got {for_col!r})."
                    )
                lang = str(col.get("lang", "")).strip()
                if not lang:
                    raise ValueError(f"Sheet #{s_idx} Translation col {letter} must specify memoQ 'lang' code.")
                pair = (for_col, lang.lower())
                if pair in seen_tgt_pairs:
                    raise ValueError(
                        f"Sheet #{s_idx} duplicate Translation language {lang!r} for source column {for_col!r} at col {letter}."
                    )
                seen_tgt_pairs.add(pair)
            elif role == "LengthLimit":
                if not for_col or role_by_col.get(for_col) not in ("SourceText", "Translation"):
                    raise ValueError(
                        f"Sheet #{s_idx} LengthLimit col {letter} must set for_column to a SourceText or Translation column (got {for_col!r})."
                    )
            elif role == "Comment":
                if for_col and role_by_col.get(for_col) not in ("SourceText", "Translation"):
                    raise ValueError(
                        f"Sheet #{s_idx} Comment col {letter} for_column must be empty or reference a SourceText/Translation column (got {for_col!r})."
                    )
            elif role in ("Context", "SourceText", "NotImported"):
                if for_col:
                    raise ValueError(
                        f"Sheet #{s_idx} {role} col {letter} must not set for_column (got {for_col!r})."
                    )

    rules = spec.get("regex_rules", [])
    open_idx: int | None = None
    selfclose_idx: int | None = None
    for r_idx, rule in enumerate(rules, 1):
        tagtype = rule.get("tagtype")
        if tagtype not in ("Open", "Close", "Empty"):
            raise ValueError(f"regex_rules[{r_idx}] invalid tagtype: {tagtype!r}")
        expr = str(rule.get("expression", ""))
        if not expr:
            raise ValueError(f"regex_rules[{r_idx}] empty expression.")
        if GREEDY_DANGER_RE.search(expr) and not rule.get("allow_greedy", False):
            raise ValueError(
                f"regex_rules[{r_idx}] contains greedy wildcard in {expr!r}. Use exclusion/non-greedy pattern instead."
            )
        re.compile(expr)
        if tagtype == "Open" and expr.startswith("<") and open_idx is None:
            open_idx = r_idx
        if tagtype == "Empty" and expr.startswith("<") and expr.endswith("/>") and selfclose_idx is None:
            selfclose_idx = r_idx

    if open_idx is not None and selfclose_idx is not None and open_idx < selfclose_idx:
        raise ValueError(
            f"regex_rules ordering error: self-closing tag rule (#{selfclose_idx}) must come BEFORE open tag rule (#{open_idx})."
        )


def build_mqres(spec: Dict[str, Any]) -> Tuple[str, str]:
    """Build (filename, xml_text). Uses ChainedConverter if regex_rules non-empty, else MuLiDelimitedConverter."""
    validate_spec(spec)

    name: str = spec["name"].strip()
    description: str = spec.get("description", "").replace("\r", " ").replace("\n", " ").strip()
    guid: str = spec.get("guid") or str(uuid.uuid4())
    source_lang: str = spec["source_language"].strip()
    first_row_headers: bool = spec.get("first_row_contains_column_names", True)
    is_excel: bool = spec.get("is_excel", True)
    target_import_mode: str = spec.get("target_import_mode", "ImportAsEdited")
    target_import_raw: str = TARGET_IMPORT_MODE_TO_RAW[target_import_mode]
    segmentation_mode: str = spec.get("segmentation_mode", "Never")
    should_segment_source: bool = spec.get("should_segment_source", False)
    segment_on_lb: bool = spec.get("should_segment_on_line_break", False)
    inline_tag_on_lb: bool = spec.get("include_inline_tag_on_line_break", False)

    exclude_hidden_rows: bool = spec.get("exclude_hidden_rows", True)
    import_hidden_sheets: bool = spec.get("import_hidden_sheets", False)
    import_formulas: bool = spec.get("import_formulas", False)
    overwrite_ignored_formulas: bool = spec.get("overwrite_ignored_formulas", False)
    maintain_inline_formatting: bool = spec.get("maintain_inline_formatting", False)
    sample_file_path: str = spec.get("file_path", "")

    sheets_spec: List[Dict[str, Any]] = spec["sheets"]
    regex_rules: List[Dict[str, Any]] = spec.get("regex_rules", [])
    example_text: str = normalize_crlf(str(spec.get("example_text", "")))
    handles_tabs_newlines: bool = spec.get("handles_tabs_and_newlines", False)
    see_already_matched: bool = spec.get("see_already_matched_text", False)

    is_chained = len(regex_rules) > 0
    prefix = "ChainedConverter" if is_chained else "MuLiDelimitedConverter"
    filename_stem = f"{prefix}#{name}"
    b = lambda v: "True" if v else "False"

    lines: List[str] = [
        '<MemoQResource ResourceType="FilterConfigs" Version="1.0">',
        "  <Resource>",
        f"    <Guid>{xml_attr(guid)}</Guid>",
        f"    <FileName>{escape(filename_stem)}</FileName>",
        f"    <Name>{escape(name)}</Name>",
        f"    <Description>{escape(description)}</Description>" if description else "    <Description />",
    ]
    if is_chained:
        lines.extend([
            "    <FilterName>MemoQ.DocConverters.ChainedConverter.ChainedConverter</FilterName>",
            "    <FirstFilterConfigurationConverterName>MemoQ.DocConverters.MuLiDelimited.MuLiDelimitedConverter</FirstFilterConfigurationConverterName>",
        ])
    else:
        lines.append("    <FilterName>MemoQ.DocConverters.MuLiDelimited.MuLiDelimitedConverter</FilterName>")

    lines.extend([
        "  </Resource>",
        "</MemoQResource>",
    ])

    if is_chained:
        lines.extend([
            '<MemoQChainedFilterConfiguration filtername="Chained Filter" version="V1">',
            '  <ChainedFilterConfigurationElement convertername="MemoQ.DocConverters.MuLiDelimited.MuLiDelimitedConverter">',
        ])

    lines.extend([
        (
            f'<MemoQFilterConfiguration filtername="Multilingual delimited text filter" version="v1" '
            f'FirstRowContainsColumnNames="{b(first_row_headers)}" '
            f'IsExcel="{b(is_excel)}" '
            f'IsSimpleBilingual="False" '
            f'SourceLanguage="{xml_attr(source_lang)}" '
            f'TargetImportMode="{xml_attr(target_import_mode)}" '
            f'SelectedTargetLang="" '
            f'FilePath="{xml_attr(sample_file_path)}" '
            f'SegmentationMode="{xml_attr(segmentation_mode)}" '
            f'ShouldSegmentSource="{b(should_segment_source)}" '
            f'ShouldSegmentOnLineBreak="{b(segment_on_lb)}" '
            f'IncludeInlineTagOnLineBreak="{b(inline_tag_on_lb)}" '
            f'TargetImportModeRaw="{xml_attr(target_import_raw)}" '
            f'PreviewUrl="" PreviewWpm="" PreviewCps="" PreviewLineLengthLimit="">'
        ),
        '  <CsvConfigOptions SampleFilePath="">',
        '    <Separator Value="&#09;" />',
        '    <ImportCodePage Value="65001" />',
        '    <ExportCodePage Value="" />',
        '    <WriteBom Value="SameAsImport" />',
        "  </CsvConfigOptions>",
        (
            f'  <ExcelConfigOptions ExcludeHiddenRows="{b(exclude_hidden_rows)}" '
            f'ImportHiddenSheets="{b(import_hidden_sheets)}" '
            f'ImportFormulas="{b(import_formulas)}" '
            f'OverwriteIgnoredFormulas="{b(overwrite_ignored_formulas)}" '
            f'ImportIfBackground="False" '
            f'MaintainInlineFormatting="{b(maintain_inline_formatting)}">'
        ),
        "    <ExcludedBgColors />",
        "  </ExcelConfigOptions>",
        '  <BilingConfigOptions SourceColumn="" TargetColumn="" ContextColumn="" CommentColumn="" />',
        "  <ColumnMeanings>",
    ])

    for sheet in sheets_spec:
        cols_by_letter: Dict[str, Dict[str, Any]] = {}
        max_idx = 26
        for col in sheet.get("columns", []):
            letter = str(col["column"]).strip().upper()
            cols_by_letter[letter] = col
            idx = letter_to_col_index(letter)
            if idx > max_idx:
                max_idx = idx
        if max_idx > 26:
            max_idx = ((max_idx + 25) // 26) * 26

        lines.append("    <Sheet>")
        for i in range(1, max_idx + 1):
            letter = col_index_to_letter(i)
            col = cols_by_letter.get(letter)
            if col is None:
                meaning_xml, raw_xml, show = MEANING_TO_RAW["NotImported"]
                for_col = ""
                lang = ""
            else:
                role = col["role"]
                meaning_xml, raw_xml, show = MEANING_TO_RAW[role]
                for_col = str(col.get("for_column", "")).strip().upper()
                lang = str(col.get("lang", "")).strip()
                if "show_in_preview" in col:
                    show = bool(col["show_in_preview"])
            lines.append(
                f'      <Column ColumnHeader="{letter}" Meaning="{meaning_xml}" '
                f'ForColumn="{xml_attr(for_col)}" Lang="{xml_attr(lang)}" '
                f'ShowInPreview="{b(show)}" MeaningRaw="{raw_xml}" />'
            )
        lines.append("    </Sheet>")

    lines.extend([
        "  </ColumnMeanings>",
        "</MemoQFilterConfiguration>",
    ])

    if is_chained:
        lines.extend([
            "</ChainedFilterConfigurationElement>",
            '  <ChainedFilterConfigurationElement convertername="MemoQ.DocConverters.RegexTagger.RegexConverter">',
            '<MemoQFilterConfiguration filtername="Regex Filter" version="V1">',
            f'  <TaggerRules handlestabsandnewlines="{b(handles_tabs_newlines)}" seealreadymatchedtext="{b(see_already_matched)}">',
        ])
        for rule in regex_rules:
            tagtype = rule["tagtype"]
            required = bool(rule.get("required", True))
            displaytext = str(rule.get("displaytext", "$0"))
            expr = str(rule["expression"])
            lines.append(
                f'    <TaggerRule tagtype="{tagtype}" required="{b(required)}" displaytext="{xml_attr(displaytext)}">'
            )
            lines.append(f"      <Expression>{escape(expr)}</Expression>")
            lines.append("    </TaggerRule>")
        lines.append("  </TaggerRules>")
        if example_text:
            lines.append(f"  <ExampleText>{escape(example_text)}</ExampleText>")
        else:
            lines.append("  <ExampleText />")
        lines.extend([
            "</MemoQFilterConfiguration>",
            "</ChainedFilterConfigurationElement>",
            "</MemoQChainedFilterConfiguration>",
        ])

    return f"{filename_stem}.mqres", "\r\n".join(lines)


def validate_mqres_file(mqres_path: Path) -> Dict[str, Any]:
    """Verify BOM, CRLF, dual-root fragment XML, name consistency, and structural invariants."""
    raw = mqres_path.read_bytes()
    has_bom = raw.startswith(b"\xef\xbb\xbf")
    text = raw.decode("utf-8-sig")
    crlf_cnt = len(re.findall(r"\r\n", text))
    bare_lf_cnt = len(re.findall(r"(?<!\r)\n", text))

    wrapper = ET.fromstring(f"<Root>{text}</Root>")
    children = list(wrapper)
    if len(children) != 2 or children[0].tag != "MemoQResource":
        raise ValueError(f"Expected 2 root elements starting with MemoQResource; got {[c.tag for c in children]}")

    res_name = (children[0].findtext("./Resource/Name") or "").strip()
    res_filename = (children[0].findtext("./Resource/FileName") or "").strip()
    expected_stem = mqres_path.stem
    name_matches = (
        "#" in expected_stem
        and expected_stem.split("#", 1)[1] == res_name
        and res_filename == expected_stem
    )

    second_tag = children[1].tag
    sheets = wrapper.findall(".//ColumnMeanings/Sheet")
    cols = wrapper.findall(".//ColumnMeanings/Sheet/Column")
    rules = wrapper.findall(".//TaggerRules/TaggerRule")

    return {
        "file": str(mqres_path),
        "bom_ok": has_bom,
        "crlf_lines": crlf_cnt,
        "bare_lf": bare_lf_cnt,
        "fragment_xml_ok": True,
        "name_matches_filename": name_matches,
        "second_root": second_tag,
        "sheets": len(sheets),
        "columns": len(cols),
        "regex_rules": len(rules),
    }


def is_validation_ok(res: Dict[str, Any]) -> bool:
    return bool(
        res.get("bom_ok")
        and res.get("bare_lf") == 0
        and res.get("fragment_xml_ok")
        and res.get("name_matches_filename")
    )


def main() -> int:
    parser = argparse.ArgumentParser(description="Build or validate memoQ 12.x .mqres filter configurations.")
    parser.add_argument("input_path", help="Spec JSON file (single dict or list of dicts), or .mqres file with --validate")
    parser.add_argument("output_dir", nargs="?", help="Output directory when building .mqres")
    parser.add_argument("--validate", action="store_true", help="Validate an existing .mqres file")
    args = parser.parse_args()

    sys.stdout.reconfigure(encoding="utf-8")
    in_path = Path(args.input_path)
    if args.validate:
        res = validate_mqres_file(in_path)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if is_validation_ok(res) else 1

    if not args.output_dir:
        parser.error("output_dir is required unless --validate is set.")

    out_dir = Path(args.output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    payload = json.loads(in_path.read_text(encoding="utf-8"))
    specs = payload if isinstance(payload, list) else [payload]

    results = []
    all_ok = True
    for spec in specs:
        fname, xml_text = build_mqres(spec)
        out_file = out_dir / fname
        out_file.write_bytes(b"\xef\xbb\xbf" + xml_text.encode("utf-8"))
        res = validate_mqres_file(out_file)
        if not is_validation_ok(res):
            all_ok = False
        results.append(res)

    print(json.dumps(results, ensure_ascii=False, indent=2))
    return 0 if all_ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
