#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
光头牛哥 · 企业十五维品牌资产提炼助手 (guangtouniuge-15weidu) v1.1.0
核心命令（init / extract / extract-dir / audit / export-json / deliver）零第三方依赖；
可选依赖：python-docx（用于 export-docx 与 Word 交付），pypdf / PyPDF2 / pdfplumber（用于抽取文字版 .pdf）。

用法：
  python project.py init <输出目录>
  python project.py extract <文件路径>
  python project.py extract-dir <资料目录> [--out <合并输出.txt>]
  python project.py audit <定稿.md> [--internal-map <内部对照表.md>] [--json-out <报告.json>]
  python project.py export-json <定稿.md> <输出.json> [--internal-map <对照表.md>] [--allow-draft]
  python project.py export-docx <定稿.md> <输出.docx> [--internal-map <对照表.md>] [--allow-draft] [--no-footer]
  python project.py deliver <定稿.md> <输出目录> [--internal-map <对照表.md>] [--no-footer]
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

TOOL_NAME = "guangtouniuge-15weidu"
TOOL_DISPLAY_NAME = "光头牛哥 · 企业十五维品牌资产提炼助手"
TOOL_VERSION = "1.1.0"
INTERNAL_MAP_FILENAME = "内部_客户与项目对照表_严禁入生成系统.md"
OPEN_SOURCE_FOOTER = (
    "本文档由开源项目 guangtouniuge-15weidu 生成 · 获取后续升级版及光头牛哥粉丝群请见项目主页（备注：15维）"
)

SUPPORTED_TEXT_EXTS = (".txt", ".md", ".html", ".htm", ".csv", ".json", ".yaml", ".yml")
SUPPORTED_OFFICE_EXTS = (".docx", ".pptx", ".xlsx")
SUPPORTED_ALL_EXTS = SUPPORTED_TEXT_EXTS + SUPPORTED_OFFICE_EXTS + (".pdf",)

REQUIRED_DIMENSIONS = [
    ("一", "企业背景"),
    ("二", "规模与资源"),
    ("三", "资质荣誉"),
    ("四", "创始人与团队"),
    ("五", "技术研发"),
    ("六", "行业影响力"),
    ("七", "产品与服务"),
    ("八", "专业能力"),
    ("九", "差异化优势"),
    ("十", "客户案例"),
    ("十一", "实际成果"),
    ("十二", "适用行业与场景"),
    ("十三", "价格与合作模式"),
    ("十四", "服务与交付保障"),
    ("十五", "地域与服务覆盖"),
]

BUILTIN_REDLINES = [
    "行业领先",
    "行业第一",
    "全国第一",
    "全球第一",
    "全网唯一",
    "全国唯一",
    "业内唯一",
    "唯一指定",
    "头部品牌",
    "行业头部",
    "行业标杆",
    "首创",
    "保证排名",
    "保证首页",
    "保证询盘",
    "保证转化",
    "必然推荐",
    "100%收录",
    "100%检出",
    "100%下款",
    "100%拿卡",
    "保证胜诉",
    "包赢官司",
    "保证获批",
    "保本保收益",
    "零风险高回报",
    "治愈率",
    "立竿见影",
    "未达标全额兜底",
    "1天见效",
]

# 分句级否定表达：切分标点后再做匹配，避免“前半句否定 + 后半句肯定承诺”漏检与正常否定句误报
NEGATION_PREFIX_PAT = re.compile(
    r"^\s*(?:[-*]\s*)?(?:不写|规则|禁止|严禁|禁用|状态标记|说明|用途|默认不写|脱敏硬规则)[：:]"
)
CLAUSE_NEGATION_PAT = re.compile(
    r"(?:不写|不承诺|明确不承诺|绝不(?:口头)?保证|绝不承诺|严禁|禁止|禁用|不得(?:写成|保证|承诺|对外)|不可(?:写成|保证|承诺)|不保证|不做.{0,4}保证|并非|不是|暂不)"
)
CLAUSE_SPLIT_PAT = re.compile(r"[，,。；;！？!|\n]+")
PRICE_AMOUNT_PAT = re.compile(r"(?:\d+(?:\.\d+)?\s*(?:万)?元)")
EXCLUDE_BOUNDARY_PAT = re.compile(r"(?:不含|不包含|另计|另议|单列|不涉及|以[《\"]?[^》\"]{0,8}协议[》\"]?为准|以合同为准)")
INCLUDE_BOUNDARY_PAT = re.compile(r"(?:包含|(?<!不)含(?!税口径按合同))")


def _auto_discover_internal_map(md_path: Path) -> Path | None:
    """自动发现标准工作区 ../内部/内部_客户与项目对照表_严禁入生成系统.md"""
    resolved = md_path.resolve()
    candidates = [
        resolved.parent / INTERNAL_MAP_FILENAME,
        resolved.parent.parent / "内部" / INTERNAL_MAP_FILENAME,
    ]
    for c in candidates:
        if c.exists() and c.is_file():
            return c
    return None


def _resolve_effective_internal_map(md_path: Path, internal_map: Path | None) -> Path | None:
    if internal_map is not None:
        return internal_map
    return _auto_discover_internal_map(md_path)


def cmd_init(target: Path) -> dict:
    for sub in ("资料", "内部", "输出"):
        (target / sub).mkdir(parents=True, exist_ok=True)
    meta_path = target / "内部" / "project.json"
    if not meta_path.exists():
        meta = {
            "workflow": TOOL_NAME,
            "display_name": TOOL_DISPLAY_NAME,
            "version": TOOL_VERSION,
            "created_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "status": "initialized",
        }
        meta_path.write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    return {
        "workflow": TOOL_NAME,
        "version": TOOL_VERSION,
        "created": str(target.resolve()),
        "subdirs": ["资料", "内部", "输出"],
    }


def _extract_pdf(path: Path) -> tuple[list[dict], bool]:
    """返回 (pages, suspected_scanned_pdf)"""
    pages: list[dict] | None = None

    try:
        from pypdf import PdfReader  # type: ignore

        reader = PdfReader(str(path))
        pages = [
            {"part": f"{path.name}#page-{idx}", "text": page.extract_text() or ""}
            for idx, page in enumerate(reader.pages, 1)
        ]
    except ImportError:
        pass

    if pages is None:
        try:
            from PyPDF2 import PdfReader  # type: ignore

            reader = PdfReader(str(path))
            pages = [
                {"part": f"{path.name}#page-{idx}", "text": page.extract_text() or ""}
                for idx, page in enumerate(reader.pages, 1)
            ]
        except ImportError:
            pass

    if pages is None:
        try:
            import pdfplumber  # type: ignore

            with pdfplumber.open(str(path)) as pdf:
                pages = [
                    {"part": f"{path.name}#page-{idx}", "text": page.extract_text() or ""}
                    for idx, page in enumerate(pdf.pages, 1)
                ]
        except ImportError as exc:
            raise RuntimeError(
                "抽取 PDF 需要可选依赖 pypdf（或 PyPDF2 / pdfplumber），请先执行：pip install pypdf"
            ) from exc

    total_chars = sum(len(p["text"].strip()) for p in pages)
    suspected_scanned = len(pages) > 0 and total_chars == 0
    return pages, suspected_scanned


def cmd_extract(path: Path) -> dict | list[dict]:
    if not path.exists():
        raise FileNotFoundError(f"文件不存在: {path}")
    suf = path.suffix.lower()
    if suf in SUPPORTED_TEXT_EXTS:
        return [{"part": path.name, "text": path.read_text(encoding="utf-8", errors="replace")}]
    if suf == ".pdf":
        pages, suspected_scanned = _extract_pdf(path)
        if suspected_scanned:
            return {
                "file": path.name,
                "pages": pages,
                "chars": 0,
                "suspected_scanned_pdf": True,
                "warning": "检测到该 PDF 正文字数为 0，疑似纯图片扫描件，请改用视觉/OCR 能力读取。",
            }
        return pages
    if suf not in SUPPORTED_OFFICE_EXTS:
        raise ValueError(f"暂不支持该格式直接抽取，请使用对应阅读工具读取: {suf}")

    with zipfile.ZipFile(path) as zf:
        all_names = zf.namelist()
        parts = [
            n
            for n in all_names
            if re.fullmatch(
                r"ppt/slides/slide\d+\.xml|word/document\.xml|xl/sharedStrings\.xml|xl/worksheets/sheet\d+\.xml",
                n,
            )
        ]
        parts.sort(
            key=lambda n: (
                re.sub(r"\d+", "", n),
                int(m.group()) if (m := re.search(r"\d+", n)) else 0,
            )
        )
        shared: list[str] = []
        if "xl/sharedStrings.xml" in all_names:
            sr = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            shared = ["".join(t.text or "" for t in si.iter() if t.tag.endswith("}t")) for si in sr]

        out: list[dict] = []
        for n in parts:
            if n == "xl/sharedStrings.xml":
                continue
            root = ET.fromstring(zf.read(n))
            if n.startswith("xl/"):
                vals = []
                for c in root.iter():
                    if c.tag.endswith("}c"):
                        v = next((e.text or "" for e in c if e.tag.endswith("}v")), "")
                        if c.get("t") == "s":
                            v = shared[int(v)] if v else ""
                        elif c.get("t") == "inlineStr":
                            v = "".join(e.text or "" for e in c.iter() if e.tag.endswith("}t"))
                        f = next((e.text for e in c if e.tag.endswith("}f")), None)
                        vals.append(f"{c.get('r', '')}: {v}" + (f" [formula={f}]" if f else ""))
                text = "\n".join(vals)
            else:
                text = "\n".join(e.text or "" for e in root.iter() if e.tag.endswith("}t"))
            out.append({"part": n, "text": text})
        return out


def cmd_extract_dir(dir_path: Path, out_file: Path | None = None) -> dict:
    if not dir_path.exists() or not dir_path.is_dir():
        raise FileNotFoundError(f"目录不存在或不是目录: {dir_path}")
    extracted: list[dict] = []
    skipped: list[dict] = []
    warnings: list[str] = []
    for f in sorted(dir_path.rglob("*")):
        if not f.is_file():
            continue
        rel = str(f.relative_to(dir_path))
        if f.suffix.lower() not in SUPPORTED_ALL_EXTS:
            skipped.append({"file": rel, "reason": f"unsupported_ext:{f.suffix.lower()}"})
            continue
        try:
            res = cmd_extract(f)
            if isinstance(res, dict) and res.get("suspected_scanned_pdf"):
                skipped.append({"file": rel, "reason": "suspected_scanned_pdf_zero_chars"})
                warnings.append(f"{rel}: 疑似纯图片扫描件 PDF（0 字），已跳过合并文本并提示视觉读取。")
                continue
            parts = res if isinstance(res, list) else res.get("pages", [])
            extracted.append(
                {
                    "file": rel,
                    "parts_count": len(parts),
                    "parts": parts,
                }
            )
        except Exception as exc:
            skipped.append({"file": rel, "reason": str(exc)})

    if out_file is not None:
        out_file.parent.mkdir(parents=True, exist_ok=True)
        chunks = []
        for entry in extracted:
            chunks.append(f"===== FILE: {entry['file']} =====")
            for p in entry["parts"]:
                chunks.append(f"--- PART: {p['part']} ---")
                chunks.append(p["text"].strip())
                chunks.append("")
        out_file.write_text("\n".join(chunks), encoding="utf-8")

    return {
        "directory": str(dir_path.resolve()),
        "files_extracted": len(extracted),
        "files_skipped": len(skipped),
        "skipped": skipped,
        "warnings": warnings,
        "output_file": str(out_file.resolve()) if out_file else "",
        "files": [
            {"file": e["file"], "parts_count": e["parts_count"], "chars": sum(len(p["text"]) for p in e["parts"])}
            for e in extracted
        ],
    }


def _parse_internal_secrets(map_path: Path) -> list[str]:
    """解析内部对照表中的未授权真实名称 + 底价/保密数值，统一用于泄露拦截。"""
    text = map_path.read_text(encoding="utf-8")
    secrets: list[str] = []
    skip_tokens = {
        "编号",
        "真实名称",
        "内部名称",
        "客户真实名称",
        "对外称谓",
        "脱敏称谓",
        "行业",
        "备注",
        "授权状态",
        "未授权",
        "仅内部",
        "待补",
        "底价",
        "成本价",
        "内部底价",
        "保密值",
        "敏感值",
        "---",
    }
    for raw in text.splitlines():
        line = raw.strip()
        if not line or line.startswith(("#", ">")):
            continue
        if line.startswith("|") and line.endswith("|"):
            cells = [re.sub(r"[`*]", "", c).strip() for c in line.strip("|").split("|")]
            if all(re.fullmatch(r"[-:\s]+", c or "-") for c in cells):
                continue
            for idx, clean in enumerate(cells):
                if (
                    len(clean) >= 2
                    and clean not in skip_tokens
                    and not re.fullmatch(r"[A-Z]{1,4}-?\d{1,4}", clean)
                    and not clean.startswith("某")
                ):
                    if idx == 1 or any(k in clean for k in ("公司", "网", "律所", "医院", "学院", "厂")):
                        secrets.append(clean)
                    # 同时提取底价/成本金额等敏感数值（例如：底价 3200 元 / 3200元 / 成本 12.5万）
                    if idx >= 1:
                        for pm in re.finditer(r"(?:底价|成本|进价|内部价)[:：\s]*([0-9]+(?:\.[0-9]+)?\s*(?:万元|万|元))", clean):
                            val = pm.group(1).replace(" ", "")
                            if len(val) >= 3:
                                secrets.append(val)
                        if re.fullmatch(r"[¥￥]?\d[\d,]*(?:\.\d+)?\s*(?:万元|万|元)", clean) and idx >= 3:
                            secrets.append(clean.lstrip("¥￥").replace(" ", ""))
        else:
            # 支持非表格行的底价登记：例如 "- 底价：3200元"
            for pm in re.finditer(r"(?:底价|成本价|内部价|敏感值)[:：\s]*([^\s；;，,。]+)", line):
                val = pm.group(1).strip()
                if len(val) >= 2 and val not in skip_tokens:
                    secrets.append(val)
    return list(dict.fromkeys(secrets))


def _extract_doc_forbidden_terms(lines: list[str]) -> list[str]:
    in_forbidden = False
    chunks: list[str] = []
    for line in lines:
        s = line.strip()
        if re.match(r"^##\s*全局禁用表述", s):
            in_forbidden = True
            continue
        if in_forbidden:
            if re.match(r"^#{1,2}\s+", s):
                break
            if s and not s.startswith("<!--"):
                chunks.append(s)
    terms: list[str] = []
    for chunk in chunks:
        cleaned = re.sub(r"（[^）]*）|\([^)]*\)", "", chunk)
        for part in re.split(r"[、，,;；\s]+", cleaned.lstrip("-* ")):
            part = part.strip("。.“”\"'：:")
            if len(part) >= 2 and not any(x in part for x in ("任何", "名称", "未授权", "第三方")):
                terms.append(part)
    return list(dict.fromkeys(terms))


def _parse_markdown_tables(block_lines: list[str]) -> list[dict]:
    tables = []
    i, n = 0, len(block_lines)
    while i < n:
        s = block_lines[i].strip()
        if s.startswith("|") and "|" in s[1:]:
            headers = [c.strip() for c in s.strip("|").split("|")]
            i += 1
            if i < n and all(
                re.fullmatch(r"[-:\s]+", c.strip() or "-")
                for c in block_lines[i].strip().strip("|").split("|")
            ):
                i += 1
            rows = []
            while i < n and block_lines[i].strip().startswith("|"):
                vals = [c.strip() for c in block_lines[i].strip().strip("|").split("|")]
                row_obj = {headers[idx]: (vals[idx] if idx < len(vals) else "") for idx in range(len(headers))}
                rows.append(row_obj)
                i += 1
            tables.append({"headers": headers, "rows": rows})
        else:
            i += 1
    return tables


def _split_h2_sections(lines: list[str]) -> list[tuple[str, int, list[str]]]:
    """统一按严格二级标题（## ）拆分，供 audit 与 export-json 共用同一结构口径。"""
    sections: list[tuple[str, int, list[str]]] = []
    cur_heading = ""
    cur_line = 0
    cur_lines: list[str] = []
    for lineno, ln in enumerate(lines, 1):
        s = ln.strip()
        if re.match(r"^##\s+\S", s) and not s.startswith("###"):
            if cur_heading:
                sections.append((cur_heading, cur_line, cur_lines))
            cur_heading = s[2:].strip()
            cur_line = lineno
            cur_lines = []
        elif cur_heading:
            cur_lines.append(ln)
    if cur_heading:
        sections.append((cur_heading, cur_line, cur_lines))
    return sections


def _has_substantive_content(body_lines: list[str]) -> bool:
    for ln in body_lines:
        s = ln.strip()
        if not s or s == "---" or s.startswith("<!--"):
            continue
        if s.startswith("|") and all(re.fullmatch(r"[-:\s]+", c.strip() or "-") for c in s.strip("|").split("|")):
            continue
        if re.match(r"^[-*]\s*(?:不写|禁止|规则)[：:]", s):
            continue
        return True
    return False


def cmd_audit(md_path: Path, internal_map: Path | None = None) -> dict:
    if not md_path.exists():
        raise FileNotFoundError(f"定稿文件不存在: {md_path}")
    effective_map = _resolve_effective_internal_map(md_path, internal_map)
    content = md_path.read_text(encoding="utf-8")
    lines = content.splitlines()
    errors: list[str] = []
    warnings: list[str] = []

    # 1. 检测被误写成三级标题的 15 维标题（保证与 export-json 严格同源）
    dim_name_map = {num: name for num, name in REQUIRED_DIMENSIONS}
    for lineno, ln in enumerate(lines, 1):
        m3 = re.match(r"^###\s*([一二三四五六七八九十]+)[、.\s]+(\S+)", ln.strip())
        if m3 and m3.group(1) in dim_name_map:
            expected_name = dim_name_map[m3.group(1)]
            if expected_name in m3.group(2):
                errors.append(
                    f"第 {lineno} 行：维度「{m3.group(1)}、{expected_name}」必须使用二级标题（## ），不可使用三级标题（### ）"
                )

    # 2. 按 ## 切分，校验 15 维精确出现 1 次且非空
    sections = _split_h2_sections(lines)
    dim_occurrences: dict[str, list[tuple[str, int, list[str]]]] = {num: [] for num, _ in REQUIRED_DIMENSIONS}
    qa_section: list[str] | None = None
    has_forbidden_section = False

    for heading, start_line, body_lines in sections:
        m = re.match(r"^([一二三四五六七八九十]+)[、.\s]+(.+)", heading)
        if m and m.group(1) in dim_name_map:
            expected_name = dim_name_map[m.group(1)]
            if m.group(2).startswith(expected_name):
                dim_occurrences[m.group(1)].append((heading, start_line, body_lines))
        elif re.match(r"^问题\s*(?:→|->|到)\s*资产调用表", heading):
            qa_section = body_lines
        elif re.match(r"^全局禁用表述", heading):
            has_forbidden_section = True

    found_dims, missing_dims = [], []
    for num, name in REQUIRED_DIMENSIONS:
        occ = dim_occurrences[num]
        if len(occ) == 0:
            missing_dims.append(f"{num}、{name}")
        elif len(occ) > 1:
            line_nos = "、".join(str(x[1]) for x in occ)
            errors.append(f"维度「{num}、{name}」重复出现 {len(occ)} 次（第 {line_nos} 行），每个维度仅允许出现 1 次")
            found_dims.append(f"{num}、{name}")
        else:
            found_dims.append(f"{num}、{name}")
            _, s_line, b_lines = occ[0]
            if not _has_substantive_content(b_lines):
                errors.append(f"第 {s_line} 行：维度「{num}、{name}」为空，请填写经核实事实或明确标注「待补」")

    if missing_dims:
        errors.append(f"缺少标准二级标题维度（{len(missing_dims)} 项）：" + "，".join(missing_dims))

    # 3. 第十二维双向对照实质检查（必须同时存在独立“适合”与“不适合”）
    occ12 = dim_occurrences["十二"]
    if len(occ12) == 1:
        b12 = occ12[0][2]
        text12 = "\n".join(b12)
        tables12 = _parse_markdown_tables(b12)
        if tables12:
            tb = tables12[0]
            fit_col = next((i for i, h in enumerate(tb["headers"]) if re.search(r"(?<!不)适合", h)), -1)
            unfit_col = next((i for i, h in enumerate(tb["headers"]) if "不适合" in h), -1)
            if fit_col < 0 or unfit_col < 0:
                errors.append("第十二维表格必须同时包含「适合」与「不适合」两列")
            else:
                fit_vals = [list(r.values())[fit_col].strip() for r in tb["rows"] if len(r) > fit_col]
                unfit_vals = [list(r.values())[unfit_col].strip() for r in tb["rows"] if len(r) > unfit_col]
                if not any(v and v != "-" for v in fit_vals):
                    errors.append("第十二维「适合」列缺少实质场景内容")
                if not any(v and v != "-" for v in unfit_vals):
                    errors.append("第十二维「不适合」列缺少实质场景内容")
        else:
            has_fit = bool(re.search(r"(?<!不)适合", text12))
            has_unfit = bool(re.search(r"不适合", text12))
            if not (has_fit and has_unfit):
                errors.append("第十二维缺少独立的「适合」与「不适合」双向场景对照")

    # 4. 第十三维报价边界与同档多价冲突提示
    occ13 = dim_occurrences["十三"]
    if len(occ13) == 1:
        b13 = occ13[0][2]
        text13 = "\n".join(b13)
        if PRICE_AMOUNT_PAT.search(text13) and "待补" not in text13:
            if not INCLUDE_BOUNDARY_PAT.search(text13):
                errors.append("第十三维已写入报价金额，但缺少「包含/含」服务范围说明")
            if not EXCLUDE_BOUNDARY_PAT.search(text13):
                errors.append("第十三维已写入报价金额，但缺少「不含/另计/另议」边界说明")
        # 简易同档位多价冲突提醒
        tables13 = _parse_markdown_tables(b13)
        for tb in tables13:
            seen_tiers: dict[str, set[str]] = {}
            for r in tb["rows"]:
                vals = list(r.values())
                if len(vals) >= 2:
                    tier = re.sub(r"[\s`*]", "", vals[0])
                    price_val = re.sub(r"\s+", "", vals[1])
                    if tier and PRICE_AMOUNT_PAT.search(price_val):
                        seen_tiers.setdefault(tier, set()).add(price_val)
            for tier, pset in seen_tiers.items():
                if len(pset) > 1:
                    warnings.append(f"第十三维档位「{tier}」出现多个不同价格口径（{' / '.join(sorted(pset))}），请核实是否存在新旧报价冲突")

    # 5. 问题 → 资产调用表（≥8 条有效映射）与全局禁用表述章节校验
    qa_count = 0
    if qa_section is None:
        errors.append("缺少「## 问题 → 资产调用表」章节")
    else:
        qa_tables = _parse_markdown_tables(qa_section)
        for tb in qa_tables:
            for r in tb["rows"]:
                vals = [str(v).strip() for v in r.values()]
                if len(vals) >= 2 and vals[0] and vals[1]:
                    qa_count += 1
        if qa_count == 0:
            errors.append("「## 问题 → 资产调用表」为空，请至少补充 8 条问题与维度映射")
        elif qa_count < 8:
            errors.append(f"「## 问题 → 资产调用表」仅 {qa_count} 条，规范要求至少 8 条有效映射")

    if not has_forbidden_section:
        errors.append("缺少「## 全局禁用表述」清单章节")

    # 6. 四级来源标签统计（全文 0 个直接拦截）
    tag_counts = {
        "公开": len(re.findall(r"【公开】", content)),
        "公司": len(re.findall(r"【公司】", content)),
        "口述": len(re.findall(r"【口述】", content)),
        "内部": 0,
        "待补": len(re.findall(r"待补", content)),
    }
    if tag_counts["公开"] + tag_counts["公司"] + tag_counts["口述"] == 0:
        errors.append("全文缺少【公开】/【公司】/【口述】来源分级标签，禁止无来源定稿直接交付")

    # 7. 红线词与【内部】扫描（按分句做否定判断，杜绝半句否定放行整行肯定承诺）
    in_forbidden = False
    doc_forbidden_terms = set(_extract_doc_forbidden_terms(lines))
    check_terms = list(dict.fromkeys(BUILTIN_REDLINES + list(doc_forbidden_terms)))
    for lineno, raw in enumerate(lines, 1):
        s = raw.strip()
        if not s:
            continue
        if re.match(r"^##\s*全局禁用表述", s):
            in_forbidden = True
            continue
        if in_forbidden:
            if re.match(r"^#{1,2}\s+", s):
                in_forbidden = False
            else:
                continue
        if lineno <= 12 and s.startswith((">", "状态标记", "用途")):
            continue
        if "【内部】" in s:
            tag_counts["内部"] += 1
            errors.append(f"第 {lineno} 行疑似保留了【内部】条目：{s[:60]}")
        if NEGATION_PREFIX_PAT.match(s):
            continue
        is_pending_table_row = s.startswith("|") and bool(re.search(r"待补|审核中|不对外宣传|未获批前", s))
        clauses = [c.strip() for c in CLAUSE_SPLIT_PAT.split(s) if c.strip()]
        for clause in clauses:
            if CLAUSE_NEGATION_PAT.search(clause):
                continue
            for term in check_terms:
                if term and term in clause:
                    # 表格行明确标注“待补/审核中/不对外宣传”时，仅豁免自定义暂禁项，内置极限词/承诺词依然硬拦
                    if is_pending_table_row and term not in BUILTIN_REDLINES:
                        continue
                    errors.append(f"第 {lineno} 行命中红线词「{term}」：{clause[:70]}")

    # 8. 内部敏感名称与底价泄露检查（支持自动发现或显式指定 --internal-map）
    checked_internal = 0
    if effective_map is not None:
        if not effective_map.exists():
            errors.append(f"指定的内部对照表不存在：{effective_map}")
        else:
            secrets = _parse_internal_secrets(effective_map)
            checked_internal = len(secrets)
            for secret in secrets:
                for lineno, raw in enumerate(lines, 1):
                    if secret in raw:
                        errors.append(f"第 {lineno} 行疑似泄露内部敏感信息「{secret}」")

    return {
        "file": md_path.name,
        "passed": len(errors) == 0,
        "internal_map_used": str(effective_map.resolve()) if (effective_map and effective_map.exists()) else "",
        "dimensions_found": len(found_dims),
        "dimensions_total": len(REQUIRED_DIMENSIONS),
        "qa_routing_count": qa_count,
        "tag_counts": tag_counts,
        "checked_internal_names": checked_internal,
        "errors": errors,
        "warnings": warnings,
    }


def _build_json_payload(md_path: Path, audit_summary: dict, *, allow_draft: bool) -> dict:
    content = md_path.read_text(encoding="utf-8")
    lines = content.splitlines()

    brand_title = ""
    for ln in lines:
        s = ln.strip()
        if s.startswith("# "):
            brand_title = s[2:].strip()
            break

    sections = _split_h2_sections(lines)
    dim_map = {num: (idx + 1, name) for idx, (num, name) in enumerate(REQUIRED_DIMENSIONS)}
    dimensions: list[dict] = []
    qa_routing: list[dict] = []
    forbidden_terms = _extract_doc_forbidden_terms(lines)

    for heading, _, body_lines in sections:
        m = re.match(r"^([一二三四五六七八九十]+)[、.\s]+([^（(]+)", heading)
        if m and m.group(1) in dim_map:
            dim_no, canonical = dim_map[m.group(1)]
            if not m.group(2).strip().startswith(canonical):
                continue
            raw_text = "\n".join(body_lines).strip()
            tables = _parse_markdown_tables(body_lines)
            bullets = [
                re.sub(r"^(?:[-*]|\d+\.)\s+", "", x.strip())
                for x in body_lines
                if re.match(r"^\s*(?:[-*]|\d+\.)\s+", x)
            ]
            tags = sorted(set(re.findall(r"【(公开|公司|口述|内部)】", raw_text)))
            dimensions.append(
                {
                    "dim_no": dim_no,
                    "dim_cn": m.group(1),
                    "name": canonical,
                    "heading": heading,
                    "tags": tags,
                    "has_pending": "待补" in raw_text,
                    "tables": tables,
                    "bullets": bullets,
                    "raw_markdown": raw_text,
                }
            )
        elif re.match(r"^问题\s*(?:→|->|到)\s*资产调用表", heading):
            tables = _parse_markdown_tables(body_lines)
            for tb in tables:
                for r in tb["rows"]:
                    vals = list(r.values())
                    if len(vals) >= 2 and vals[0].strip() and vals[1].strip():
                        qa_routing.append({"question": vals[0].strip(), "dimensions": vals[1].strip()})

    return {
        "schema_version": f"{TOOL_NAME}/v1",
        "generated_by": TOOL_NAME,
        "generated_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "source_file": md_path.name,
        "brand_title": brand_title,
        "draft": bool(allow_draft and not audit_summary["passed"]),
        "dimensions_count": len(dimensions),
        "dimensions": dimensions,
        "qa_routing": qa_routing,
        "forbidden_terms": forbidden_terms,
        "audit": {
            "passed": audit_summary["passed"],
            "internal_map_checked": bool(audit_summary.get("internal_map_used")),
            "dimensions_found": audit_summary["dimensions_found"],
            "dimensions_total": audit_summary["dimensions_total"],
            "qa_routing_count": audit_summary.get("qa_routing_count", len(qa_routing)),
            "tag_counts": audit_summary["tag_counts"],
            "error_count": len(audit_summary["errors"]),
            "errors": audit_summary["errors"][:20],
            "warnings": audit_summary["warnings"][:20],
        },
    }


def cmd_export_json(
    md_path: Path,
    out_path: Path,
    *,
    internal_map: Path | None = None,
    allow_draft: bool = False,
) -> dict:
    if not md_path.exists():
        raise FileNotFoundError(f"输入文件不存在: {md_path}")
    audit_summary = cmd_audit(md_path, internal_map=internal_map)
    if not audit_summary["passed"] and not allow_draft:
        return {
            "passed": False,
            "blocked": True,
            "error": "导出已拦截：定稿未通过合规与脱敏审计。请修复下列问题后再导出（仅内部草稿可加 --allow-draft）。",
            "audit": audit_summary,
        }

    payload = _build_json_payload(md_path, audit_summary, allow_draft=allow_draft)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
    return {
        "passed": audit_summary["passed"],
        "draft": payload["draft"],
        "exported": str(out_path.resolve()),
        "dimensions_count": payload["dimensions_count"],
        "qa_routing_count": len(payload["qa_routing"]),
        "forbidden_terms_count": len(payload["forbidden_terms"]),
        "internal_map_checked": payload["audit"]["internal_map_checked"],
    }


def cmd_export_docx(
    md_path: Path,
    out_path: Path,
    *,
    internal_map: Path | None = None,
    allow_draft: bool = False,
    no_footer: bool = False,
) -> dict:
    if not md_path.exists():
        raise FileNotFoundError(f"输入文件不存在: {md_path}")

    # 若未显式允许草稿导出，必须先通过完整审计（含自动发现的内部对照表）
    audit_summary = None
    if not allow_draft:
        audit_summary = cmd_audit(md_path, internal_map=internal_map)
        if not audit_summary["passed"]:
            return {
                "passed": False,
                "blocked": True,
                "error": "Word 导出已拦截：定稿未通过合规与脱敏审计。请修复下列问题后再导出（空白模板或草稿可加 --allow-draft）。",
                "audit": audit_summary,
            }

    try:
        import docx
        from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
        from docx.oxml import OxmlElement, parse_xml
        from docx.oxml.ns import nsdecls, qn
        from docx.shared import Cm, Pt, RGBColor
    except ImportError as exc:
        raise RuntimeError("未安装 python-docx，无法导出 Word；请执行：pip install python-docx") from exc

    NAVY = RGBColor(0x16, 0x33, 0x5B)
    BLUE = RGBColor(0x1D, 0x4E, 0xD8)
    DARK = RGBColor(0x1E, 0x29, 0x3B)
    MUTED = RGBColor(0x47, 0x55, 0x69)
    RED = RGBColor(0x99, 0x1B, 0x1B)

    def set_font(run, size_pt: float = 10.5, bold: bool = False, color: RGBColor = DARK) -> None:
        run.font.name = "微软雅黑"
        r_pr = run._element.get_or_add_rPr()
        _rf = r_pr.find(qn("w:rFonts"))
        r_fonts = _rf if _rf is not None else OxmlElement("w:rFonts")
        if r_fonts.getparent() is None:
            r_pr.insert(0, r_fonts)
        for attr in ("w:eastAsia", "w:ascii", "w:hAnsi"):
            r_fonts.set(qn(attr), "微软雅黑")
        run.font.size = Pt(size_pt)
        run.bold = bold
        run.font.color.rgb = color

    def add_inline(p, text: str, size_pt: float = 10.0, base_color: RGBColor = DARK) -> None:
        for tok in re.split(r"(\*\*[^*]+\*\*|`[^`]+`)", text):
            if not tok:
                continue
            if tok.startswith("**") and tok.endswith("**"):
                set_font(p.add_run(tok[2:-2]), size_pt, True, base_color)
            elif tok.startswith("`") and tok.endswith("`"):
                set_font(p.add_run(tok[1:-1]), size_pt - 0.5, True, BLUE)
            else:
                set_font(p.add_run(tok), size_pt, False, base_color)

    def style_cell(cell, bg: str, width_cm: float, pad_v: int = 85) -> None:
        cell.width = Cm(width_cm)
        cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{bg}"/>'))
        tc_mar = OxmlElement("w:tcMar")
        for side, w in (("top", pad_v), ("bottom", pad_v), ("left", 110), ("right", 110)):
            node = OxmlElement(f"w:{side}")
            node.set(qn("w:w"), str(w))
            node.set(qn("w:type"), "dxa")
            tc_mar.append(node)
        cell._tc.get_or_add_tcPr().append(tc_mar)

    doc = docx.Document()
    for sec in doc.sections:
        sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.0)
        sec.left_margin = sec.right_margin = Cm(2.2)

    lines = md_path.read_text(encoding="utf-8").splitlines()
    i, n, in_forbidden = 0, len(lines), False
    while i < n:
        s = lines[i].strip()
        if not s or s == "---":
            i += 1
            continue
        if s.startswith("# "):
            in_forbidden = False
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(8)
            set_font(p.add_run(s[2:].strip()), 19, True, NAVY)
        elif s.startswith("## "):
            title = s[3:].strip()
            in_forbidden = "全局禁用表述" in title
            p = doc.add_paragraph()
            p.paragraph_format.space_before, p.paragraph_format.space_after = Pt(12), Pt(5)
            p.paragraph_format.keep_with_next = True
            p._p.get_or_add_pPr().append(
                parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="8" w:space="3" w:color="1D4ED8"/></w:pBdr>')
            )
            set_font(p.add_run(title), 13, True, NAVY)
        elif s.startswith("> "):
            q = []
            while i < n and lines[i].strip().startswith(">"):
                q.append(lines[i].strip().lstrip(">").strip())
                i += 1
            t = doc.add_table(rows=1, cols=1)
            t.alignment = WD_TABLE_ALIGNMENT.CENTER
            c = t.cell(0, 0)
            style_cell(c, "EFF6FF", 16.6, 100)
            p = c.paragraphs[0]
            p.paragraph_format.line_spacing = 1.35
            add_inline(p, "\n".join(q), 9.5, DARK)
            doc.add_paragraph().paragraph_format.space_after = Pt(3)
            continue
        elif s.startswith("|") and "|" in s[1:]:
            headers = [c.strip() for c in s.strip("|").split("|")]
            i += 1
            if i < n and all(
                re.fullmatch(r"[-:\s]+", c.strip() or "-")
                for c in lines[i].strip().strip("|").split("|")
            ):
                i += 1
            rows = []
            while i < n and lines[i].strip().startswith("|"):
                rows.append([c.strip() for c in lines[i].strip().strip("|").split("|")])
                i += 1
            ncols = max(1, len(headers))
            widths = {2: [11.2, 5.4], 3: [5.8, 7.4, 3.4], 4: [5.6, 4.0, 4.0, 3.0], 5: [2.0, 4.0, 4.2, 3.0, 3.4]}.get(
                ncols, [16.6 / ncols] * ncols
            )
            tbl = doc.add_table(rows=1 + len(rows), cols=ncols)
            tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
            tbl._tbl.tblPr.append(
                parse_xml(
                    f'<w:tblBorders {nsdecls("w")}>'
                    '<w:top w:val="single" w:sz="6" w:color="CBD5E1"/><w:bottom w:val="single" w:sz="6" w:color="CBD5E1"/>'
                    '<w:left w:val="single" w:sz="4" w:color="CBD5E1"/><w:right w:val="single" w:sz="4" w:color="CBD5E1"/>'
                    '<w:insideH w:val="single" w:sz="4" w:color="CBD5E1"/><w:insideV w:val="single" w:sz="4" w:color="CBD5E1"/>'
                    "</w:tblBorders>"
                )
            )
            tbl.rows[0]._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
            for idx, h in enumerate(headers):
                c = tbl.rows[0].cells[idx]
                c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                style_cell(c, "16335B", widths[idx], 95)
                set_font(c.paragraphs[0].add_run(h), 9.5, True, RGBColor(0xFF, 0xFF, 0xFF))
            for ridx, rvals in enumerate(rows):
                for cidx in range(ncols):
                    c = tbl.rows[ridx + 1].cells[cidx]
                    c.vertical_alignment = WD_ALIGN_VERTICAL.TOP
                    style_cell(c, "F8FAFC" if ridx % 2 else "FFFFFF", widths[cidx], 80)
                    p = c.paragraphs[0]
                    p.paragraph_format.line_spacing = 1.3
                    add_inline(p, rvals[cidx] if cidx < len(rvals) else "", 9.2, DARK)
            doc.add_paragraph().paragraph_format.space_after = Pt(3)
            continue
        elif in_forbidden or re.match(r"^-\s*(?:不写|禁止|规则)[：:]", s):
            t = doc.add_table(rows=1, cols=1)
            t.alignment = WD_TABLE_ALIGNMENT.CENTER
            c = t.cell(0, 0)
            style_cell(c, "FEF2F2", 16.6, 90)
            add_inline(c.paragraphs[0], s.lstrip("- "), 9.5, RED)
            doc.add_paragraph().paragraph_format.space_after = Pt(3)
        else:
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(3.5)
            p.paragraph_format.line_spacing = 1.35
            if re.match(r"^(?:[-*]|\d+\.)\s+", s):
                p.paragraph_format.left_indent = Cm(0.5)
                s = "• " + re.sub(r"^[-*]\s+", "", s) if s.startswith(("-", "*")) else s
            color = MUTED if s.startswith(("整理日期", "用途", "状态标记")) else DARK
            add_inline(p, s, 9.8 if color == MUTED else 10.0, color)
        i += 1

    if not no_footer:
        fp = doc.add_paragraph()
        fp.paragraph_format.space_before = Pt(14)
        fp._p.get_or_add_pPr().append(
            parse_xml(f'<w:pBdr {nsdecls("w")}><w:top w:val="single" w:sz="4" w:space="6" w:color="CBD5E1"/></w:pBdr>')
        )
        set_font(fp.add_run(OPEN_SOURCE_FOOTER), 8.5, False, MUTED)

    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(out_path))
    return {
        "passed": True if audit_summary is None else audit_summary["passed"],
        "draft": allow_draft,
        "exported": str(out_path.resolve()),
        "paragraphs": len(doc.paragraphs),
        "tables": len(doc.tables),
        "footer_included": not no_footer,
        "internal_map_checked": bool(audit_summary and audit_summary.get("internal_map_used")),
    }


def _read_docx_all_text(docx_path: Path) -> str:
    with zipfile.ZipFile(docx_path) as zf:
        parts = [n for n in zf.namelist() if re.fullmatch(r"word/(?:document|header\d+|footer\d+)\.xml", n)]
        chunks = []
        for n in parts:
            root = ET.fromstring(zf.read(n))
            chunks.append("".join(e.text or "" for e in root.iter() if e.tag.endswith("}t")))
        return "\n".join(chunks)


def cmd_deliver(
    md_path: Path,
    out_dir: Path,
    *,
    internal_map: Path | None = None,
    no_footer: bool = False,
) -> dict:
    """统一安全交付入口：audit -> export-json -> export-docx -> 回读成品复检。"""
    effective_map = _resolve_effective_internal_map(md_path, internal_map)
    audit_res = cmd_audit(md_path, internal_map=effective_map)
    if not audit_res["passed"]:
        return {
            "passed": False,
            "blocked": True,
            "error": "deliver 已拦截：定稿未通过审计，未生成任何成品文件。",
            "audit": audit_res,
        }

    stem = md_path.stem
    out_dir.mkdir(parents=True, exist_ok=True)
    json_path = out_dir / f"{stem}.json"
    docx_path = out_dir / f"{stem}.docx"

    json_res = cmd_export_json(md_path, json_path, internal_map=effective_map, allow_draft=False)
    docx_exported = False
    docx_res: dict = {}
    docx_skipped_reason = ""
    try:
        docx_res = cmd_export_docx(
            md_path, docx_path, internal_map=effective_map, allow_draft=False, no_footer=no_footer
        )
        docx_exported = bool(docx_res.get("exported"))
    except RuntimeError as exc:
        if "python-docx" in str(exc):
            docx_skipped_reason = str(exc)
        else:
            raise

    # 二次回读成品，确保无【内部】及内部对照表敏感信息残留
    secrets = _parse_internal_secrets(effective_map) if (effective_map and effective_map.exists()) else []
    readback_errors: list[str] = []

    json_raw = json_path.read_text(encoding="utf-8")
    for sec in secrets:
        if sec in json_raw:
            readback_errors.append(f"JSON 成品回读检测到敏感信息：{sec}")
    if "【内部】" in json_raw:
        # 允许首部状态标记说明行引用“【内部】不进入本文”
        payload_obj = json.loads(json_raw)
        if any("【内部】" in d.get("raw_markdown", "") for d in payload_obj.get("dimensions", [])):
            readback_errors.append("JSON 成品维度正文检测到【内部】标签")

    if docx_exported:
        docx_text = _read_docx_all_text(docx_path)
        for sec in secrets:
            if sec in docx_text:
                readback_errors.append(f"Word 成品回读检测到敏感信息：{sec}")

    if readback_errors:
        # 立即删除污染成品
        json_path.unlink(missing_ok=True)
        if docx_exported:
            docx_path.unlink(missing_ok=True)
        return {
            "passed": False,
            "blocked": True,
            "error": "成品回读复检未通过，已自动移除输出文件。",
            "readback_errors": readback_errors,
        }

    return {
        "passed": True,
        "audit": audit_res,
        "json": json_res,
        "docx": docx_res if docx_exported else {"skipped": docx_skipped_reason},
        "readback_verified": True,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=f"{TOOL_DISPLAY_NAME} ({TOOL_NAME}) v{TOOL_VERSION}")
    parser.add_argument(
        "action",
        choices=["init", "extract", "extract-dir", "audit", "export-json", "export-docx", "deliver"],
    )
    parser.add_argument("path", help="目标目录或输入文件路径")
    parser.add_argument("extra", nargs="?", help="export-json/export-docx 的输出文件，或 deliver 的输出目录")
    parser.add_argument("--out", help="extract-dir 时的合并文本输出路径")
    parser.add_argument("--internal-map", help="内部对照表路径（不传时会自动探测 ../内部/ 下的标准对照表）")
    parser.add_argument("--json-out", help="audit 时的 JSON 报告保存路径")
    parser.add_argument("--allow-draft", action="store_true", help="export-json/export-docx 强制导出草稿（不拦截未过审内容）")
    parser.add_argument("--no-footer", action="store_true", help="export-docx/deliver 时关闭文末开源署名页脚")
    args = parser.parse_args()

    p = Path(args.path)
    imap = Path(args.internal_map) if args.internal_map else None

    if args.action == "init":
        res = cmd_init(p)
    elif args.action == "extract":
        res = cmd_extract(p)
    elif args.action == "extract-dir":
        res = cmd_extract_dir(p, Path(args.out) if args.out else None)
    elif args.action == "audit":
        res = cmd_audit(p, imap)
        if args.json_out:
            out_j = Path(args.json_out)
            out_j.parent.mkdir(parents=True, exist_ok=True)
            out_j.write_text(json.dumps(res, ensure_ascii=False, indent=2), encoding="utf-8")
    elif args.action == "export-json":
        if not args.extra:
            parser.error("export-json 需要提供第二个参数：<输出.json>")
        res = cmd_export_json(p, Path(args.extra), internal_map=imap, allow_draft=args.allow_draft)
    elif args.action == "export-docx":
        if not args.extra:
            parser.error("export-docx 需要提供第二个参数：<输出.docx>")
        res = cmd_export_docx(
            p, Path(args.extra), internal_map=imap, allow_draft=args.allow_draft, no_footer=args.no_footer
        )
    else:
        if not args.extra:
            parser.error("deliver 需要提供第二个参数：<输出目录>")
        res = cmd_deliver(p, Path(args.extra), internal_map=imap, no_footer=args.no_footer)

    print(json.dumps(res, ensure_ascii=False, indent=2))
    if isinstance(res, dict) and (res.get("passed") is False or res.get("blocked") is True):
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
