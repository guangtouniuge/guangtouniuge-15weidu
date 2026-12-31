#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
光头牛哥 · 企业十五维品牌资产提炼助手 (guangtouniuge-15weidu) v1.2.0
核心命令（init / extract / extract-dir / audit / export-json / deliver）零第三方依赖；
可选依赖：python-docx（用于 export-docx 与 Word 交付），pypdf / PyPDF2 / pdfplumber（用于抽取文字版 .pdf）。

用法：
  python project.py init <输出目录>
  python project.py extract <文件路径>
  python project.py extract-dir <资料目录> [--out <合并输出.txt>]
  python project.py audit <定稿.md> [--internal-map <内部对照表.md>] [--evidence-map <证据对照表.md>] [--source-text <原文.txt>] [--json-out <报告.json>]
  python project.py export-json <定稿.md> <输出.json> [--internal-map <对照表.md>] [--evidence-map <证据表.md>] [--source-text <原文.txt>] [--allow-draft]
  python project.py export-docx <定稿.md> <输出.docx> [--internal-map <对照表.md>] [--evidence-map <证据表.md>] [--source-text <原文.txt>] [--allow-draft] [--no-footer]
  python project.py deliver <定稿.md> <输出目录> [--internal-map <对照表.md>] [--evidence-map <证据表.md>] [--source-text <原文.txt>] [--todo-file <待补清单.md>] [--strict] [--allow-missing-todo] [--no-footer]
"""

from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
import re
import shutil
import sys
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

TOOL_NAME = "guangtouniuge-15weidu"
TOOL_DISPLAY_NAME = "光头牛哥 · 企业十五维品牌资产提炼助手"
TOOL_VERSION = "2.1.0"
INTERNAL_MAP_FILENAME = "内部_客户与项目对照表_严禁入生成系统.md"
MANIFEST_FILENAME = "delivery_manifest.json"
STALE_HISTORY_DIR = ".stale_history"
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

CN_NUM_TO_INT = {
    "一": 1,
    "二": 2,
    "三": 3,
    "四": 4,
    "五": 5,
    "六": 6,
    "七": 7,
    "八": 8,
    "九": 9,
    "十": 10,
    "十一": 11,
    "十二": 12,
    "十三": 13,
    "十四": 14,
    "十五": 15,
}
INT_TO_CN_NUM = {v: k for k, v in CN_NUM_TO_INT.items()}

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

# 分句级否定表达与强转折切分：支持自然否定说明（如“我们无法保证排名”），同时拦截转折后的肯定承诺
NEGATION_PREFIX_PAT = re.compile(
    r"^\s*(?:[-*]\s*)?(?:不写|规则|禁止|严禁|禁用|状态标记|说明|用途|默认不写|脱敏硬规则)[：:]"
)
CLAUSE_NEGATION_PAT = re.compile(
    r"(?:不写|不承诺|明确不承诺|绝不(?:口头)?保证|不口头保证|绝不承诺|严禁|禁止|禁用|"
    r"不得(?:写成|保证|承诺|对外)|不可(?:写成|保证|承诺)|不保证|"
    r"无法(?:保证|承诺|确保)|不能(?:保证|承诺|确保)|无权(?:保证|承诺)|"
    r"难以(?:保证|承诺)|不做.{0,4}(?:保证|承诺)|不提供.{0,4}(?:保证|承诺)|"
    r"不会(?:保证|承诺)|并非|不是|暂不)"
)
CLAUSE_SPLIT_PAT = re.compile(r"[，。；;！？!|\n]+|(?<!\d),|,(?!\d)")
CONTRAST_SPLIT_PAT = re.compile(r"\s*(?:但是|但|不过|却|然而|反而)\s*")

# 报价与边界检测
PRICE_RANGE_PAT = re.compile(
    r"[¥￥]?\s*(\d[\d,]*(?:\.\d+)?)\s*(万元|万|元)?\s*[~～—–\-至到]\s*[¥￥]?\s*(\d[\d,]*(?:\.\d+)?)\s*(万元|万|元)"
)
PRICE_SINGLE_PAT = re.compile(
    r"(?:[¥￥]\s*(\d[\d,]*(?:\.\d+)?)\s*(万元|万|元)?|(?<![\d.])(\d[\d,]*(?:\.\d+)?)\s*(万元|万|元)(?![a-zA-Z0-9]))"
)
EXCLUDE_BOUNDARY_PAT = re.compile(
    r"(?:不含|不包含|另计|另议|单列|不涉及|以[《\"]?[^》\"]{0,8}协议[》\"]?为准|以合同为准)"
)
INCLUDE_BOUNDARY_PAT = re.compile(r"(?<!不)(?:包含|涵盖)|(?<!不)(?<!包)含(?!税口径按合同)")

GENERIC_TIER_NAMES = [
    "基础包",
    "标准版",
    "专业版",
    "旗舰版",
    "定制版",
    "企业版",
    "入门版",
    "年度版",
    "单次咨询",
    "常年顾问",
]

HISTORICAL_PRICE_SKIP_PAT = re.compile(r"待补|已停用|已作废|停用|旧版|历史价|原价|废止")

# 人数与规划中状态检测
HEADCOUNT_PATS = [
    re.compile(
        r"(?:全职|在职|专职)?(?:员工|人员|团队(?:规模|人数|成员)?|专职(?:律师|顾问|咨询师|人员|员工)?|"
        r"研发(?:人员|工程师)|技术(?:人员|工程师)|工程师|员工总数|在职人数)"
        r"[^。\n，,；;|]{0,8}?(\d[\d,]*)\s*(?:余)?\s*(?:人|名|位)"
    ),
    re.compile(
        r"(\d[\d,]*)\s*(?:余)?\s*(?:名|位|人)(?:全职|在职|专职)?(?:员工|人员|研发|技术|工程师|律师|顾问|咨询师)"
    ),
]
PUBLIC_HEADCOUNT_BASIS_PAT = re.compile(r"社保|年报|工商|公示|司法局|律协|登记|官网团队页|官网公示|公开年报")

UNRELEASED_STATUS_PAT = re.compile(
    r"待补|待确认|未确认|未经核实|未核实|不采信|不予采信|不采用|无依据|"
    r"规划中|未上线|尚未上线|暂未上线|未正式上线|开发中|内测|"
    r"申请中|审核中|未获批|未开通|尚未开通|筹备中|"
    r"已停用|已作废|停用|作废|旧版|禁用|暂无|"
    r"已过期|过期|已失效|失效|不再有效|有效期已过|仅存档|历史存档"
)
VERIFIED_STATUS_PAT = re.compile(
    r"(?<![未不待无])(?:已核实|已确认|核实通过|采信|采用|确认有效|有效)"
)
BILLING_UNIT_YEAR_PAT = re.compile(r"每年|年费|按年|／年|/年")
BILLING_UNIT_MONTH_PAT = re.compile(r"每月|月费|按月|／月|/月|月租")
BILLING_UNIT_QUARTER_PAT = re.compile(r"每季|每季度|季费|按季|按季度|／季|/季")
BILLING_UNIT_TIME_PAT = re.compile(r"按次|每次|单次收费|／次|/次")
BILLING_UNIT_PROJECT_PAT = re.compile(r"按项目|每项目|／项目|/项目|项目制")
BILLING_UNIT_DEVICE_PAT = re.compile(r"／台|/台|／套|/套|每台|每套")
FACT_ID_PAT = re.compile(r"\bF\d+[A-Za-z]?\b")
GENERIC_LOC_NOISE = {
    "本地", "当地", "工厂", "客户", "现场", "企业", "公司", "园区", "项目", "对方",
    "指定", "约定", "合同", "我们", "贵司", "所有", "全国", "其他", "其它", "不同",
    "各家", "外地", "异地", "城市", "省份", "地区", "区域", "附近", "国内", "省内",
    "长三角", "珠三角", "华东", "华南", "华北", "西南", "西北", "东北",
}
STRICT_ARRIVAL_PROMISE_PAT = re.compile(
    r"(?:承诺|保证|确保|一定|必须|肯定)\s*\d*\s*(?:小时|天|日)?\s*(?:内)?\s*(?:必)?(?:到厂|到场|上门)|必到厂|必上门"
)
COMMON_CN_LOCATIONS = (
    "北京", "上海", "天津", "重庆", "广州", "深圳", "杭州", "南京", "苏州", "宁波",
    "无锡", "常州", "合肥", "郑州", "长沙", "武汉", "成都", "西安", "济南", "青岛",
    "福州", "厦门", "沈阳", "大连", "哈尔滨", "长春", "太原", "石家庄", "昆明", "贵阳",
    "南宁", "海口", "兰州", "乌鲁木齐", "银川", "西宁", "拉萨", "呼和浩特", "佛山", "东莞",
    "珠海", "中山", "温州", "嘉兴", "绍兴", "金华", "台州", "南通", "徐州", "扬州",
    "镇江", "盐城", "昆山", "惠州", "泉州", "烟台", "潍坊", "南昌", "洛阳", "保定",
    "江苏", "浙江", "广东", "四川", "湖北", "湖南", "河南", "河北", "山东", "福建",
    "陕西", "辽宁", "安徽", "江西", "云南", "贵州", "广西", "山西", "吉林", "黑龙江",
)
ONSITE_ACTION_PAT = re.compile(r"现场|上门|到场|到厂|驻场")
REGION_REMOTE_SKIP_PAT = re.compile(r"远程|线上|不含|不提供|暂不|不涉|仅限|限")
QA_PRICE_TOPIC_PAT = re.compile(r"怎么收费|多少钱|报价|费用|价格|收费标准|年费|收费")
QA_CERT_TOPIC_PAT = re.compile(r"证书|资质|认证|执照|许可")
QA_REGION_TOPIC_PAT = re.compile(r"上门|到厂|现场|哪些城市|哪些省份|异地|外地")
DEPRECATED_PRICE_PAT = re.compile(r"已停用|已作废|旧报价|旧版|历史价|废弃|停用")
DOC_QUALIFIED_UNRELEASED_PAT = re.compile(
    r"待补|规划中|未上线|尚未上线|暂未上线|未开通|尚未开通|开发中|审核中|申请中|未获批|预计|拟于|暂不|不对外|禁用|不得|获批前|公布前"
)
AFFIRMATIVE_LIVE_PAT = re.compile(
    r"已上线|已开通|已投入|正式上线|现已支持|现已提供|现已开通|已上线运行|全面上线|已获得|已通过|已落地"
)
SOURCE_UNRELEASED_SENT_PAT = re.compile(
    r"规划中|计划于|预计.{0,10}上线|开发中|暂未上线|尚未上线|尚未开通|未正式上线|筹备中"
)
FEATURE_ANCHOR_NOISE = {
    "系统",
    "模块",
    "平台",
    "功能",
    "看板",
    "接口",
    "小程序",
    "工具",
    "中心",
    "助手",
    "引擎",
    "员工人数",
    "团队人数",
    "人数",
    "规模",
    "官网",
    "报价",
    "价格",
    "基础包",
    "标准版",
    "专业版",
    "版本",
    "功能模块",
    "新功能",
    "新系统",
    "该功能",
    "本项目",
}


def _extract_billing_units(text: str) -> set[str]:
    units: set[str] = set()
    if BILLING_UNIT_YEAR_PAT.search(text):
        units.add("per_year")
    if BILLING_UNIT_MONTH_PAT.search(text):
        units.add("per_month")
    if BILLING_UNIT_QUARTER_PAT.search(text):
        units.add("per_quarter")
    if BILLING_UNIT_TIME_PAT.search(text):
        units.add("per_time")
    if BILLING_UNIT_PROJECT_PAT.search(text):
        units.add("per_project")
    if BILLING_UNIT_DEVICE_PAT.search(text):
        units.add("per_unit")
    return units


def _parse_fact_cards(lines: list[str]) -> tuple[list[dict], list[str]]:
    """解析 ## 可复用事实卡 章节，返回 (cards, duplicate_ids)。支持 F01 / F04b / F06b。"""
    cards: list[dict] = []
    seen_ids: set[str] = set()
    dup_ids: list[str] = []
    sections = _split_h2_sections(lines)
    for heading, _, body_lines in sections:
        if not re.match(r"^可复用事实卡", heading):
            continue
        for tb in _parse_markdown_tables(body_lines):
            for r in tb["rows"]:
                vals = [str(v).strip() for v in r.values()]
                if len(vals) < 2:
                    continue
                m_id = FACT_ID_PAT.search(vals[0])
                if not m_id:
                    continue
                fid = m_id.group(0)
                if fid in seen_ids:
                    dup_ids.append(fid)
                    continue
                seen_ids.add(fid)
                content = vals[1]
                source_tier = vals[2] if len(vals) > 2 else ""
                boundary = vals[3] if len(vals) > 3 else ""
                cadence = vals[4] if len(vals) > 4 else "变更即复核"
                is_usable = not bool(
                    re.search(
                        r"待补|【待补】|已过期|过期|已失效|失效|不再有效|已停用|已作废|未核实|未经核实|不采信|不予采信|规划中|未上线",
                        source_tier,
                    )
                )
                cards.append(
                    {
                        "fact_id": fid,
                        "content": content,
                        "source_tier": source_tier,
                        "boundary": boundary,
                        "review_cadence": cadence,
                        "is_usable": is_usable,
                    }
                )
    return cards, dup_ids


def _extract_region_limits(evidence_entries: list[dict]) -> tuple[bool, set[str]]:
    """同时支持正反语序（仅限苏州现场 / 现场服务仅限苏州）提取允许现场城市集合。"""
    has_local_only = False
    allowed: set[str] = set()
    for ev in evidence_entries:
        if not (ev["is_verified"] and ev["is_region_evidence"]):
            continue
        txt = ev["fact"]
        m_lim = re.search(r"(?:仅限|仅在|限)([^，,。；;]{1,14}?)(?:提供)?(?:现场|上门|到场|到厂)", txt)
        if not m_lim:
            m_lim = re.search(r"(?:现场|上门|到场|到厂)(?:服务)?(?:仅限|仅在|限)([^，,。；;]{1,14})", txt)
        if m_lim:
            has_local_only = True
            seg = m_lim.group(1)
            for loc in COMMON_CN_LOCATIONS:
                if loc in seg:
                    allowed.add(loc)
            # 兜底提取不在内置城市表中的地名
            for gm in re.finditer(r"([\u4e00-\u9fa5]{2,4}?)(?:市|区|县)?$", seg.strip()):
                g = gm.group(1).strip()
                if g and g not in GENERIC_LOC_NOISE:
                    allowed.add(g)
    return has_local_only, allowed


def _detect_disallowed_onsite_location(clause: str, allowed_cities: set[str]) -> str | None:
    """在确认包含现场/到厂语义的非否定分句中，识别是否出现超出允许范围的异地城市。"""
    if not allowed_cities:
        return None
    for loc in COMMON_CN_LOCATIONS:
        if loc in clause and loc not in allowed_cities:
            # 放行如 “江苏省苏州市”：若同句同时含有已允许的市（如苏州），且 loc 为省份，则视为合法全称
            if loc in ("江苏", "浙江", "广东", "四川", "湖北", "湖南", "河南", "河北", "山东", "福建", "陕西", "辽宁", "安徽", "江西", "云南", "贵州", "广西", "山西", "吉林", "黑龙江") and any(ac in clause for ac in allowed_cities):
                continue
            return loc
    for gm in re.finditer(r"(?:到|去|赴|在)([\u4e00-\u9fa5]{2,4}?)(?:市|区|县)?的?(?:工厂|客户|现场|企业|公司|上门|到厂)", clause):
        g = gm.group(1).strip()
        if not g or g in GENERIC_LOC_NOISE:
            continue
        if any(ac in g or g in ac for ac in allowed_cities):
            continue
        return g
    return None


def _sha256_file(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _split_clauses(line: str) -> list[str]:
    """先按标点切分，再按强转折词切分，使“无法保证A，但保证B”被拆为两个独立判断单元。"""
    out: list[str] = []
    for part in CLAUSE_SPLIT_PAT.split(line):
        p = part.strip()
        if not p:
            continue
        for sub in CONTRAST_SPLIT_PAT.split(p):
            s = sub.strip()
            if s:
                out.append(s)
    return out


def _parse_amount_to_yuan(num_str: str, unit: str | None) -> float:
    val = float(num_str.replace(",", "").strip())
    u = (unit or "元").strip()
    if u in ("万", "万元"):
        return round(val * 10000.0, 2)
    return round(val, 2)


def _extract_price_mentions(text: str) -> list[dict]:
    """提取文本中所有带币种/金额单位的归一化金额（自动排除面积、人数、年份等非金额数字）。"""
    results: list[dict] = []
    consumed_spans: list[tuple[int, int]] = []

    for m in PRICE_RANGE_PAT.finditer(text):
        u_right = m.group(4)
        u_left = m.group(2) or u_right
        low = _parse_amount_to_yuan(m.group(1), u_left)
        high = _parse_amount_to_yuan(m.group(3), u_right)
        results.append({"raw": m.group(0).strip(), "kind": "range", "yuan": (low, high), "flat": [low, high]})
        consumed_spans.append(m.span())

    for m in PRICE_SINGLE_PAT.finditer(text):
        s, e = m.span()
        if any(not (e <= cs or s >= ce) for cs, ce in consumed_spans):
            continue
        num = m.group(1) or m.group(3)
        unit = m.group(2) or m.group(4) or "元"
        # 避免将“2026年”或非金额上下文误抓
        if not num:
            continue
        yuan = _parse_amount_to_yuan(num, unit)
        results.append({"raw": m.group(0).strip(), "kind": "single", "yuan": yuan, "flat": [yuan]})
    return results


def _format_price_sig(mention: dict) -> str:
    if mention["kind"] == "range":
        lo, hi = mention["yuan"]
        return f"{lo:g}-{hi:g}元"
    return f"{mention['yuan']:g}元"


def _auto_discover_internal_map(md_path: Path) -> Path | None:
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


def _auto_discover_evidence_map(md_path: Path) -> Path | None:
    resolved = md_path.resolve()
    search_dirs = [resolved.parent, resolved.parent.parent / "内部"]
    for d in search_dirs:
        if not d.exists() or not d.is_dir():
            continue
        matches = sorted(
            [
                f
                for f in d.iterdir()
                if f.is_file()
                and f.suffix.lower() == ".md"
                and ("证据对照表" in f.name or "关键事实" in f.name)
                and "模板" not in f.name
            ]
        )
        if matches:
            return matches[0]
    return None


def _resolve_effective_evidence_map(md_path: Path, evidence_map: Path | None) -> Path | None:
    if evidence_map is not None:
        return evidence_map
    return _auto_discover_evidence_map(md_path)


def _auto_discover_source_text(md_path: Path) -> Path | None:
    resolved = md_path.resolve()
    candidates = [
        resolved.parent / "extracted.txt",
        resolved.parent.parent / "内部" / "extracted.txt",
    ]
    for c in candidates:
        if c.exists() and c.is_file():
            return c
    return None


def _resolve_effective_source_text(md_path: Path, source_text: Path | None) -> Path | None:
    if source_text is not None:
        return source_text
    return _auto_discover_source_text(md_path)


def _normalize_brand_key(name: str) -> str:
    """轻微归一化纯法人/版本修饰词，严禁抹掉‘租赁’、‘科技’等区分不同主体的业务词。"""
    s = re.sub(r"[\s`*\"'“”‘’()（）]+", "", name or "")
    s = re.sub(
        r"(?:品牌事实资产|品牌事实台账|待补资料清单|资料补充清单|关键事实证据对照表|关键事实证据|证据对照表|示范样例|完整版|定稿|草稿|泄露)+$",
        "",
        s,
    )
    return s.strip(" _-·—–|：:")


def _extract_file_brand(path: Path) -> str:
    stem = path.stem
    prev = None
    while prev != stem:
        prev = stem
        stem = re.sub(
            r"[_-]?(?:品牌事实资产|品牌事实台账|待补资料清单|资料补充清单|关键事实证据对照表|关键事实证据|证据对照表|定稿|草稿|示范样例|泄露|个人专业服务示范)$",
            "",
            stem,
        ).strip(" _-")
    stem = re.sub(
        r"[_-]?(?:品牌事实资产|品牌事实台账|待补资料清单|资料补充清单|关键事实证据对照表|关键事实证据|证据对照表|定稿|草稿|示范样例|泄露|个人专业服务示范)$",
        "",
        stem,
    ).strip(" _-")
    if "_" in stem:
        first_part = stem.split("_", 1)[0].strip()
        if len(first_part) >= 2:
            stem = first_part
    return _normalize_brand_key(stem)


def _extract_title_brand(text: str) -> str:
    if not text:
        return ""
    for ln in text.splitlines()[:15]:
        s = ln.strip()
        if s.startswith("# "):
            h = s[2:].strip()
            first_seg = re.split(r"[·—–\-|：:]", h)[0].strip()
            return _normalize_brand_key(first_seg)
    return ""


def _extract_brand_tokens(md_path: Path, text: str = "") -> list[str]:
    """返回精确主体名列表（文件前缀 + 一级标题首段，不做模糊子串扩展）。"""
    out: list[str] = []
    fb = _extract_file_brand(md_path)
    tb = _extract_title_brand(text)
    for tok in (fb, tb):
        if tok and len(tok) >= 2 and tok not in out:
            out.append(tok)
    return out


def _extract_declared_project_id(text: str) -> str:
    m = re.search(r"(?m)^\s*(?:>\s*)?(?:project_id|项目编号)[:：]\s*([A-Za-z0-9._-]+)", text or "")
    return m.group(1).strip() if m else ""


def _check_project_ownership(
    target_path: Path,
    target_text: str,
    owner_tokens: list[str],
    role_label: str,
    *,
    owner_project_id: str = "",
) -> str | None:
    """双重精确归属校验：1) 附件自身文件名与标题须一致；2) 须与当前主体精确相等（禁止子串误判）；3) 可选 project_id 校验。"""
    if owner_project_id:
        tgt_pid = _extract_declared_project_id(target_text)
        if tgt_pid and tgt_pid != owner_project_id:
            return (
                f"{role_label}项目编号不匹配：当前项目为「{owner_project_id}」，"
                f"但文件「{target_path.name}」声明为「{tgt_pid}」，已禁止跨项目混用"
            )
    if not owner_tokens:
        return None

    file_brand = _extract_file_brand(target_path)
    title_brand = _extract_title_brand(target_text)

    # 规则 A：目标文件自身表里不一致（如改名为本品牌，但正文标题仍是另一品牌）
    if file_brand and title_brand and file_brand != title_brand:
        return (
            f"{role_label}文件名与正文标题冲突：文件名归属「{file_brand}」，"
            f"但正文标题归属「{title_brand}」（文件：{target_path.name}），已阻断混用风险"
        )

    # 规则 B：精确匹配，彻底禁止 `ot in tt or tt in ot` 子串包含误判（如 澄屿量具 vs 澄屿量具租赁）
    owner_set = set(owner_tokens)
    target_keys = [k for k in (file_brand, title_brand) if k]
    if not target_keys:
        return None
    if all(k in owner_set for k in target_keys):
        return None
    mismatch_name = next((k for k in target_keys if k not in owner_set), target_keys[0])
    return (
        f"{role_label}归属不匹配：当前项目为「{owner_tokens[0]}」，"
        f"但文件「{target_path.name}」归属「{mismatch_name}」，已禁止跨项目混用"
    )


def _has_substantive_todo_content(todo_text: str) -> bool:
    """待补清单必须含实质内容（至少 1 条数据行、列表项或非标题正文），禁止纯空白/仅标题通过。"""
    lines = todo_text.splitlines()
    tables = _parse_markdown_tables(lines)
    if any(len(tb["rows"]) > 0 for tb in tables):
        return True
    for raw in lines:
        s = raw.strip()
        if not s or s == "---" or s.startswith(("#", ">", "|", "<!--")):
            continue
        if len(s) >= 2:
            return True
    return False


def _auto_discover_todo_file(md_path: Path, out_dir: Path | None = None) -> Path | None:
    """严格按当前项目品牌归属自动发现待补清单，绝不盲目拿走同目录下其他项目的唯一清单。"""
    md_text = md_path.read_text(encoding="utf-8", errors="replace") if md_path.exists() else ""
    owner_tokens = _extract_brand_tokens(md_path, md_text)
    if not owner_tokens:
        return None
    dirs = [d for d in (out_dir, md_path.resolve().parent) if d is not None and d.exists() and d.is_dir()]
    for d in dirs:
        for tok in owner_tokens:
            exact = d / f"{tok}_待补资料清单.md"
            if exact.exists() and exact.is_file():
                return exact
        for f in sorted(d.iterdir()):
            if not (f.is_file() and f.suffix.lower() == ".md" and ("待补资料清单" in f.name or "资料补充清单" in f.name)):
                continue
            ftext = f.read_text(encoding="utf-8", errors="replace")
            if _check_project_ownership(f, ftext, owner_tokens, "待补资料清单") is None:
                return f
    return None


def _load_workspace_project_id(md_path: Path, md_text: str = "") -> str:
    declared = _extract_declared_project_id(md_text)
    if declared:
        return declared
    for cand in (md_path.resolve().parent / "project.json", md_path.resolve().parent.parent / "内部" / "project.json"):
        if cand.exists() and cand.is_file():
            try:
                obj = json.loads(cand.read_text(encoding="utf-8"))
                if obj.get("project_id"):
                    return str(obj["project_id"]).strip()
            except Exception:
                pass
    return ""


def cmd_init(target: Path) -> dict:
    for sub in ("资料", "内部", "输出"):
        (target / sub).mkdir(parents=True, exist_ok=True)
    meta_path = target / "内部" / "project.json"
    if not meta_path.exists():
        pid = "PRJ-" + hashlib.sha1(f"{target.resolve()}-{dt.datetime.now().isoformat()}".encode("utf-8")).hexdigest()[:10]
        meta = {
            "project_id": pid,
            "workflow": TOOL_NAME,
            "display_name": TOOL_DISPLAY_NAME,
            "version": TOOL_VERSION,
            "created_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "status": "initialized",
        }
        meta_path.write_text(json.dumps(meta, ensure_ascii=False, indent=2) + "\n", encoding="utf-8", newline="\n")
    else:
        pid = json.loads(meta_path.read_text(encoding="utf-8")).get("project_id", "")
    return {
        "project_id": pid,
        "workflow": TOOL_NAME,
        "version": TOOL_VERSION,
        "created": str(target.resolve()),
        "subdirs": ["资料", "内部", "输出"],
    }


def _extract_pdf(path: Path) -> tuple[list[dict], bool]:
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


TEMPLATE_PLACEHOLDER_PAT = re.compile(
    r"填写未授权|填写非自有历史|按实际情况保留或删除本行|（如\s*3,200\s*元，仅内部）|\(如\s*3,200\s*元，仅内部\)|请填写"
)
QUANTIFIED_EFFECT_PAT = re.compile(
    r"(?:缩短|降低|下降|提升|提高|节省|减少|增长|增加|提升约|下降约|降低约|缩短了|节省了|提高了|提升了|降低了)\s*(?:约\s*)?(\d+(?:\.\d+)?\s*(?:%|％|倍))"
)
UNQUANTIFIED_NEG_PAT = re.compile(r"未测算|未提供|尚未测算|不承诺|无数据|待补|暂无|不保证|无法保证")
HEADCOUNT_CATEGORY_PAT = re.compile(r"团队|规模|人数|人员|组织|员工|人力")
CASE_CATEGORY_PAT = re.compile(r"案例|成果|效果|验收|业绩|绩效")
PRICE_CATEGORY_PAT = re.compile(r"报价|价格|收费|费用")
REGION_CATEGORY_PAT = re.compile(r"地域|覆盖|现场|上门|服务范围")
REGION_OVERREACH_PAT = re.compile(r"全国(?:均可|统一|全覆盖)?(?:现场|上门)|全国上门|全国现场服务")


def _parse_internal_secrets(map_path: Path) -> dict:
    """严格按 Markdown 表格结构解析内部对照表，表头仅取首行，绝不把数据行误判为表头。"""
    text = map_path.read_text(encoding="utf-8-sig")
    lines = text.splitlines()
    names: list[dict] = []
    prices: list[dict] = []
    seen_names: set[str] = set()
    seen_price_yuan: set[float] = set()
    placeholder_rows: list[str] = []
    anomalous_rows: list[str] = []
    raw_rows_count = 0
    parsed_rows_count = 0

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
        "无",
        "暂无",
        "—",
        "-",
        "---",
    }

    unfilled_template = bool(TEMPLATE_PLACEHOLDER_PAT.search(text))
    confirmed_none = (not unfilled_template) and bool(
        re.search(r"(?:确认)?无未授权(?:客户或底价|客户|敏感项)|本(?:项目|次)无未授权敏感项|无敏感项", text)
    )

    tables = _parse_markdown_tables(lines)
    for t_idx, tb in enumerate(tables, 1):
        headers = [re.sub(r"[`*]", "", h).strip() for h in tb["headers"]]
        id_col = next((i for i, h in enumerate(headers) if "编号" in h or h.upper() == "ID"), 0)
        name_col = next(
            (i for i, h in enumerate(headers) if any(k in h for k in ("真实名称", "内部名称", "客户真实名称"))),
            1 if len(headers) > 1 else -1,
        )
        price_cols = {
            i for i, h in enumerate(headers) if any(k in h for k in ("底价", "成本", "进价", "内部价", "敏感值"))
        }

        for r_idx, row in enumerate(tb["rows"], 1):
            vals = [re.sub(r"[`*]", "", str(v)).strip() for v in row.values()]
            if not any(vals):
                continue
            raw_rows_count += 1
            joined_row = " | ".join(vals)
            if TEMPLATE_PLACEHOLDER_PAT.search(joined_row):
                unfilled_template = True
                placeholder_rows.append(f"T{t_idx}-R{r_idx}")
                continue

            rec_id = vals[id_col] if (0 <= id_col < len(vals) and vals[id_col] and vals[id_col] not in skip_tokens) else f"T{t_idx}-R{r_idx}"
            row_hit = False

            # 1) 真实名称列（绝不因备注或底价列文案而跳过整行）
            if 0 <= name_col < len(vals):
                cname = vals[name_col]
                if (
                    len(cname) >= 2
                    and cname not in skip_tokens
                    and not cname.startswith("某")
                    and not re.fullmatch(r"[A-Z]{1,4}-?\d{1,4}", cname)
                    and not _extract_price_mentions(cname)
                ):
                    if cname not in seen_names:
                        seen_names.add(cname)
                        names.append({"id": rec_id, "value": cname})
                    row_hit = True

            # 2) 其他列中的实体名称兜底（排除编号/底价/对外称谓/备注中的纯说明）
            for idx, clean in enumerate(vals):
                if idx == id_col or idx in price_cols or idx == name_col:
                    continue
                if (
                    len(clean) >= 4
                    and any(k in clean for k in ("公司", "律所", "医院", "学院", "厂"))
                    and not clean.startswith("某")
                    and clean not in skip_tokens
                    and not TEMPLATE_PLACEHOLDER_PAT.search(clean)
                    and not any(k in clean for k in ("未授权", "仅供内部", "仅内部", "脱敏", "对外", "待补"))
                ):
                    if clean not in seen_names:
                        seen_names.add(clean)
                        names.append({"id": rec_id, "value": clean})
                    row_hit = True

            # 3) 底价列及任意含底价/成本前缀或金额形态的列
            for idx, clean in enumerate(vals):
                if not clean or clean in skip_tokens:
                    continue
                is_price_col = idx in price_cols
                if is_price_col or re.search(r"(?:底价|成本|进价|内部价)", clean):
                    for pm in _extract_price_mentions(clean):
                        for y in pm["flat"]:
                            if y > 0:
                                if y not in seen_price_yuan:
                                    seen_price_yuan.add(y)
                                    prices.append({"id": rec_id, "raw": pm["raw"], "yuan": y})
                                row_hit = True
                elif idx >= 3 and re.fullmatch(r"[¥￥]?\s*\d[\d,]*(?:\.\d+)?\s*(?:万元|万|元)", clean):
                    for pm in _extract_price_mentions(clean):
                        for y in pm["flat"]:
                            if y > 0:
                                if y not in seen_price_yuan:
                                    seen_price_yuan.add(y)
                                    prices.append({"id": rec_id, "raw": pm["raw"], "yuan": y})
                                row_hit = True

            if row_hit:
                parsed_rows_count += 1
            else:
                anomalous_rows.append(rec_id)

    # 支持非表格行：如 "- 底价：3,200 元" 或 "- 保密客户：XX有限公司"
    in_table = False
    for ln_idx, raw in enumerate(lines, 1):
        line = raw.strip()
        if line.startswith("|") and line.endswith("|"):
            in_table = True
            continue
        in_table = False
        if not line or line.startswith(("#", ">")):
            continue
        if TEMPLATE_PLACEHOLDER_PAT.search(line):
            continue
        for pm in re.finditer(r"(?:底价|成本价|内部价|敏感值|保密客户)[:：\s]*([^\s；;，,。]+)", line):
            val = pm.group(1).strip()
            if not val or val in skip_tokens:
                continue
            price_hits = _extract_price_mentions(val)
            if price_hits:
                for h in price_hits:
                    for y in h["flat"]:
                        if y > 0 and y not in seen_price_yuan:
                            seen_price_yuan.add(y)
                            prices.append({"id": f"L{ln_idx}", "raw": h["raw"], "yuan": y})
            elif len(val) >= 2 and val not in seen_names:
                seen_names.add(val)
                names.append({"id": f"L{ln_idx}", "value": val})

    return {
        "names": names,
        "prices": prices,
        "raw_rows_count": raw_rows_count,
        "parsed_rows_count": parsed_rows_count,
        "placeholder_rows": placeholder_rows,
        "anomalous_rows": anomalous_rows,
        "unfilled_template": unfilled_template,
        "confirmed_none": confirmed_none,
        "total_items": len(names) + len(prices),
    }


def _find_internal_leaks(lines: list[str], secret_info: dict, *, label_prefix: str = "") -> list[str]:
    """统一泄露检测：报错与日志仅保留行号与记录编号，绝不把客户原名或底价明文写入交付日志。"""
    errors: list[str] = []
    prefix = f"{label_prefix}" if label_prefix else ""
    names = secret_info.get("names", [])
    prices = secret_info.get("prices", [])

    for lineno, raw in enumerate(lines, 1):
        for item in names:
            val = item["value"] if isinstance(item, dict) else item
            rid = item.get("id", "?") if isinstance(item, dict) else "?"
            if val and val in raw:
                errors.append(f"{prefix}第 {lineno} 行疑似泄露内部对照表受保护名称 [{rid}]（已脱敏隐去原值）")
        if prices:
            mentions = _extract_price_mentions(raw)
            if mentions:
                for m in mentions:
                    for y in m["flat"]:
                        for sp in prices:
                            if abs(y - sp["yuan"]) < 1e-4:
                                rid = sp.get("id", "?")
                                errors.append(
                                    f"{prefix}第 {lineno} 行疑似泄露内部对照表受保护底价 [{rid}]（已脱敏隐去金额）"
                                )
    return errors


def _parse_evidence_map(ev_path: Path) -> list[dict]:
    """解析关键事实证据对照表，兼容 4/5/6 列并过滤空白/模板占位符行。"""
    lines = ev_path.read_text(encoding="utf-8-sig").splitlines()
    tables = _parse_markdown_tables(lines)
    entries: list[dict] = []
    for tb in tables:
        headers = tb["headers"]
        id_col_ev = next((i for i, h in enumerate(headers) if "编号" in h or h.upper() == "ID"), -1)
        cat_col = next((i for i, h in enumerate(headers) if "类别" in h or "类型" in h or "维度" in h), -1)
        fact_col = next(
            (
                i
                for i, h in enumerate(headers)
                if i not in (cat_col, id_col_ev) and any(k in h for k in ("关键事实", "原说法", "关键项", "事实", "项目", "内容"))
            ),
            next((i for i in range(len(headers)) if i not in (cat_col, id_col_ev)), 0),
        )
        status_col = next((i for i, h in enumerate(headers) if "状态" in h), -1)
        src_col = next(
            (i for i, h in enumerate(headers) if any(k in h for k in ("原始文件", "出处", "来源", "证据", "位置"))),
            -1,
        )
        date_col = next((i for i, h in enumerate(headers) if any(k in h for k in ("日期", "版本"))), -1)
        dec_col = next((i for i, h in enumerate(headers) if any(k in h for k in ("裁决", "结论", "处理"))), -1)

        for r in tb["rows"]:
            vals = list(r.values())
            fact = vals[fact_col].strip() if 0 <= fact_col < len(vals) else ""
            if not fact or fact in ("-", "示例", "—"):
                continue
            if TEMPLATE_PLACEHOLDER_PAT.search(" ".join(str(v) for v in vals)):
                continue
            category = vals[cat_col].strip() if 0 <= cat_col < len(vals) else ""
            status = vals[status_col].strip() if 0 <= status_col < len(vals) else ""
            source = vals[src_col].strip() if 0 <= src_col < len(vals) else ""
            date_s = vals[date_col].strip() if 0 <= date_col < len(vals) else ""
            decision = vals[dec_col].strip() if 0 <= dec_col < len(vals) else ""
            combined_status = f"{status} {decision}".strip()
            has_source = bool(source and source not in ("-", "—", "无", "暂无", "待补", "缺失"))
            is_unrel = bool(UNRELEASED_STATUS_PAT.search(combined_status))
            # 状态严格互斥：只要含待确认/未确认/未经核实/不采信/不采用等否定词，绝不判为已核实
            is_ver = (not is_unrel) and bool(VERIFIED_STATUS_PAT.search(combined_status)) and has_source
            entries.append(
                {
                    "category": category,
                    "fact": fact,
                    "status": status,
                    "source": source,
                    "date": date_s,
                    "decision": decision,
                    "is_verified": is_ver,
                    "is_unreleased_or_invalid": is_unrel,
                    "is_deprecated_price": bool(DEPRECATED_PRICE_PAT.search(combined_status)),
                    "is_headcount_evidence": bool(
                        HEADCOUNT_CATEGORY_PAT.search(category)
                        or (
                            re.search(r"\d[\d,]*\s*(?:余)?\s*(?:人|名|位)", fact)
                            and not re.search(r"(?:万元|万|元)", fact)
                        )
                    ),
                    "is_price_evidence": bool(
                        PRICE_CATEGORY_PAT.search(category) or bool(_extract_price_mentions(fact))
                    ),
                    "is_case_evidence": bool(CASE_CATEGORY_PAT.search(category)),
                    "is_region_evidence": bool(REGION_CATEGORY_PAT.search(category)),
                }
            )
    return entries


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


def _is_dim_all_pending(body_lines: list[str]) -> bool:
    """判断一个维度是否所有实质内容行都标有「待补」。"""
    substantive: list[str] = []
    tables = _parse_markdown_tables(body_lines)
    if tables:
        for tb in tables:
            for r in tb["rows"]:
                row_txt = " ".join(str(v) for v in r.values()).strip()
                if row_txt:
                    substantive.append(row_txt)
    for ln in body_lines:
        s = ln.strip()
        if not s or s == "---" or s.startswith(("|", "<!--")):
            continue
        if re.match(r"^[-*]\s*(?:不写|禁止|规则)[：:]", s):
            continue
        substantive.append(s)
    return bool(substantive) and all("待补" in x for x in substantive)


def _extract_headcount_numbers(text: str) -> list[tuple[str, str]]:
    """提取具体团队/员工人数声明，返回 [(原始片段, 归一化数字串)]。"""
    found: list[tuple[str, str]] = []
    seen_nums: set[str] = set()
    for pat in HEADCOUNT_PATS:
        for m in pat.finditer(text):
            raw_seg = m.group(0).strip()
            if "法定代表人" in raw_seg:
                continue
            num_norm = m.group(1).replace(",", "")
            if num_norm not in seen_nums:
                seen_nums.add(num_norm)
                found.append((raw_seg, num_norm))
    return found


def _extract_unreleased_anchors(evidence_entries: list[dict], source_text_content: str) -> list[dict]:
    """从证据对照表与合并原文提取处于规划/未上线/申请中/已作废状态的功能或资质锚点。"""
    anchors: list[dict] = []
    seen: set[str] = set()

    def _add(anchor: str, reason: str) -> None:
        a = anchor.strip(" `*'\"“”《》【】()（）:：,，。.;；")
        if len(a) < 2 or len(a) > 22 or a in FEATURE_ANCHOR_NOISE or a in seen:
            return
        if re.fullmatch(r"\d+(?:\.\d+)?\s*(?:万元|万|元|人|名|位|年|天)?", a):
            return
        seen.add(a)
        anchors.append({"anchor": a, "reason": reason})

    for ev in evidence_entries:
        if not ev["is_unreleased_or_invalid"]:
            continue
        fact = ev["fact"]
        # 优先取引号/书名号内明确名称
        quoted = re.findall(r"[《“\"「]([^》”\"」]{2,20})[》”\"」]", fact)
        if quoted:
            for q in quoted:
                _add(q, ev["status"] or ev["decision"] or "未上线/未获核实")
        cleaned = re.sub(r"（[^）]*）|\([^)]*\)", "", fact)
        cleaned = re.sub(
            r"(?:规划中|未上线|尚未上线|开发中|申请中|审核中|预计.{0,6}上线|计划.{0,6}上线|暂未开通|未开通|已停用|已作废|不对外|目前|拟上线|的)",
            "",
            cleaned,
        ).strip()
        if 2 <= len(cleaned) <= 18:
            _add(cleaned, ev["status"] or ev["decision"] or "未上线/未获核实")
        for m in re.finditer(
            r"([\u4e00-\u9fa5A-Za-z0-9]{2,10}(?:系统|模块|平台|功能|看板|接口|小程序|APP|助手|引擎|中心|工具|认证|资质|专利))",
            fact,
        ):
            _add(m.group(1), ev["status"] or ev["decision"] or "未上线/未获核实")

    if source_text_content:
        for sent in re.split(r"[。！？!\n；;]+", source_text_content):
            s = sent.strip()
            if not s or not SOURCE_UNRELEASED_SENT_PAT.search(s):
                continue
            for q in re.findall(r"[《“\"「]([^》”\"」]{2,20})[》”\"」]", s):
                _add(q, "原始资料标注规划中/未上线")
            for m in re.finditer(
                r"([\u4e00-\u9fa5A-Za-z0-9]{2,10}(?:系统|模块|平台|功能|看板|接口|小程序|APP|助手|引擎|中心|工具))",
                s,
            ):
                _add(m.group(1), "原始资料标注规划中/未上线")
    return anchors


def _audit_cross_section_pricing(
    dim_occurrences: dict[str, list[tuple[str, int, list[str]]]],
    evidence_entries: list[dict],
) -> tuple[list[str], list[str]]:
    """全篇跨章节报价冲突与已作废旧报价硬拦截。"""
    errors: list[str] = []
    warnings: list[str] = []

    tier_names: set[str] = set(GENERIC_TIER_NAMES)
    occ13 = dim_occurrences.get("十三", [])
    if len(occ13) == 1:
        for tb in _parse_markdown_tables(occ13[0][2]):
            for r in tb["rows"]:
                vals = list(r.values())
                if vals:
                    t = re.sub(r"[\s`*]", "", vals[0])
                    if 2 <= len(t) <= 18 and not any(k in t for k in ("档位", "项目", "产品", "服务")):
                        tier_names.add(t)

    # 收集全篇每个档位出现的归一化价格口径：{tier: [(dim_cn, sig, raw_excerpt)]}
    tier_prices: dict[str, list[tuple[str, str, str]]] = {}
    deprecated_prices: list[dict] = []
    for ev in evidence_entries:
        if ev["is_deprecated_price"]:
            for pm in _extract_price_mentions(ev["fact"]):
                for y in pm["flat"]:
                    if y > 0:
                        deprecated_prices.append({"raw": pm["raw"], "yuan": y, "fact": ev["fact"]})

    for num, _ in REQUIRED_DIMENSIONS:
        occ = dim_occurrences.get(num, [])
        if len(occ) != 1:
            continue
        _, start_line, body_lines = occ[0]
        # 跳过纯文字说明行里的“不写/禁止”
        for offset, ln in enumerate(body_lines, 1):
            s = ln.strip()
            if not s or NEGATION_PREFIX_PAT.match(s):
                continue
            lineno = start_line + offset
            # 检查表格行与普通文本行
            row_cells = [c.strip() for c in s.strip("|").split("|")] if (s.startswith("|") and s.endswith("|")) else []
            if row_cells and all(re.fullmatch(r"[-:\s]+", c or "-") for c in row_cells):
                continue

            # 若为已作废旧报价检查（按分句跳过“已停用/旧版/历史价”明确标注的句子）
            if deprecated_prices:
                for clause in _split_clauses(s):
                    if HISTORICAL_PRICE_SKIP_PAT.search(clause):
                        continue
                    for pm in _extract_price_mentions(clause):
                        for y in pm["flat"]:
                            for dp in deprecated_prices:
                                if abs(y - dp["yuan"]) < 1e-4:
                                    errors.append(
                                        f"第 {lineno} 行（第{num}维）命中证据表中已停用/旧报价「{dp['raw']}」：{clause[:60]}"
                                    )

            if HISTORICAL_PRICE_SKIP_PAT.search(s):
                continue

            mentions = _extract_price_mentions(s)
            if not mentions:
                continue

            matched_tiers: list[str] = []
            norm_line = re.sub(r"[\s`*]", "", s)
            for t in sorted(tier_names, key=len, reverse=True):
                if t in norm_line:
                    # 避免短通用词在长档位名里重复触发
                    if not any(t in existing for existing in matched_tiers):
                        matched_tiers.append(t)

            if not matched_tiers:
                continue

            for t in matched_tiers:
                # 同一行若同时提到了多个档位名，只看表格首列归属或同行分句归属
                if len(matched_tiers) > 1 and row_cells:
                    first_norm = re.sub(r"[\s`*]", "", row_cells[0])
                    if t not in first_norm:
                        continue
                if len(matched_tiers) > 1 and not row_cells:
                    # 普通段落按分句归属
                    for clause in _split_clauses(s):
                        cnorm = re.sub(r"[\s`*]", "", clause)
                        if t in cnorm:
                            for pm in _extract_price_mentions(clause):
                                tier_prices.setdefault(t, []).append((num, _format_price_sig(pm), pm["raw"]))
                    continue
                for pm in mentions:
                    tier_prices.setdefault(t, []).append((num, _format_price_sig(pm), pm["raw"]))

    for tier, records in tier_prices.items():
        sigs = sorted({r[1] for r in records})
        if len(sigs) > 1:
            dims_involved = "、".join(sorted({f"第{r[0]}维" for r in records}, key=lambda x: CN_NUM_TO_INT.get(x[1:-1], 99)))
            scope = "跨章节" if len({r[0] for r in records}) > 1 else "同表内"
            detail = " / ".join(sigs)
            errors.append(f"报价冲突（{scope} {dims_involved}）：档位「{tier}」出现多个不同价格口径（{detail}），请统一核实")
    return errors, warnings


def _normalize_question(q: str) -> str:
    return re.sub(r"[\s，,。；;！？?!、·\"'“”‘’()（）\[\]【】/\\]+", "", q).lower()


def _char_ngrams(text: str, n: int = 3) -> set[str]:
    if len(text) < n:
        return {text} if text else set()
    return {text[i : i + n] for i in range(len(text) - n + 1)}


def _extract_dim_refs(ref_text: str) -> tuple[list[int], list[str]]:
    """剥离括号内子项说明后，解析维度编号并返回 (合法1..15编号列表, 越界/非法编号列表)。"""
    cleaned = re.sub(r"（[^）]*）|\([^)]*\)", "", ref_text)
    valid: list[int] = []
    invalid: list[str] = []

    # 先识别形如 “第99维” / “99” 等阿拉伯数字（按独立数字token）
    for m in re.finditer(r"第\s*(\d+)\s*维", cleaned):
        num = int(m.group(1))
        if 1 <= num <= 15:
            valid.append(num)
        else:
            invalid.append(m.group(0))
    no_di_wei = re.sub(r"第\s*\d+\s*维", "", cleaned)

    for m in re.finditer(r"(?<![A-Za-z0-9])(\d+)(?![A-Za-z0-9])", no_di_wei):
        num = int(m.group(1))
        if 1 <= num <= 15:
            valid.append(num)
        else:
            invalid.append(m.group(0))

    # 识别越界中文数字（十六及以上）
    for m in re.finditer(r"(?:二十|三十|四十|五十|[一二三四五六七八九]?十[六七八九]|十六|十七|十八|十九)", no_di_wei):
        tok = m.group(0)
        if tok not in CN_NUM_TO_INT:
            invalid.append(tok)
    no_over_cn = re.sub(
        r"(?:二十|三十|四十|五十|[一二三四五六七八九]?十[六七八九]|十六|十七|十八|十九)",
        "",
        no_di_wei,
    )

    # 从长到短识别合法中文维度编号（一..十五）
    cn_pat = re.compile("十五|十四|十三|十二|十一|十|九|八|七|六|五|四|三|二|一")
    for m in cn_pat.finditer(no_over_cn):
        valid.append(CN_NUM_TO_INT[m.group(0)])

    return sorted(set(valid)), list(dict.fromkeys(invalid))


def cmd_audit(
    md_path: Path,
    internal_map: Path | None = None,
    *,
    evidence_map: Path | None = None,
    source_text: Path | None = None,
) -> dict:
    if not md_path.exists():
        raise FileNotFoundError(f"定稿文件不存在: {md_path}")
    effective_map = _resolve_effective_internal_map(md_path, internal_map)
    effective_ev = _resolve_effective_evidence_map(md_path, evidence_map)
    effective_src = _resolve_effective_source_text(md_path, source_text)

    content = md_path.read_text(encoding="utf-8")
    lines = content.splitlines()
    errors: list[str] = []
    warnings: list[str] = []

    # 1. 检测被误写成三级标题的 15 维标题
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
    all_pending_dims: set[int] = set()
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
            elif _is_dim_all_pending(b_lines):
                all_pending_dims.add(CN_NUM_TO_INT[num])

    if missing_dims:
        errors.append(f"缺少标准二级标题维度（{len(missing_dims)} 项）：" + "，".join(missing_dims))

    # 3. 第十二维双向对照实质检查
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

    # 4. 加载证据对照表与合并原文（校验归属一致性与非空实质性）
    owner_tokens = _extract_brand_tokens(md_path, content)
    evidence_entries: list[dict] = []
    evidence_verification = "unverified_no_evidence_map"
    if effective_ev is not None:
        if not effective_ev.exists():
            errors.append(f"指定的关键事实证据对照表不存在：{effective_ev}")
        else:
            ev_text = effective_ev.read_text(encoding="utf-8-sig", errors="replace")
            ev_owner_err = _check_project_ownership(
                effective_ev,
                ev_text,
                owner_tokens,
                "关键事实证据对照表",
                owner_project_id=_load_workspace_project_id(md_path, content),
            )
            if ev_owner_err:
                errors.append(ev_owner_err)
            evidence_entries = _parse_evidence_map(effective_ev)
            if not evidence_entries:
                evidence_verification = "empty_evidence_map"
                errors.append("关键事实证据对照表为空或仅含占位符，禁止当作已核验依据")
            else:
                evidence_verification = "verified_with_evidence_map"

    source_text_content = ""
    if effective_src is not None:
        if not effective_src.exists():
            errors.append(f"指定的原始合并文本不存在：{effective_src}")
        else:
            source_text_content = effective_src.read_text(encoding="utf-8", errors="replace")
            if evidence_verification == "unverified_no_evidence_map":
                evidence_verification = "source_text_unverified"

    # 5. 第十三维报价边界 + 全篇跨章节报价冲突 + 证据表报价金额/缺失/计价单位全闭环核验
    occ13 = dim_occurrences["十三"]
    if len(occ13) == 1:
        b13 = occ13[0][2]
        text13 = "\n".join(b13)
        if _extract_price_mentions(text13) and "待补" not in text13:
            if not INCLUDE_BOUNDARY_PAT.search(text13):
                errors.append("第十三维已写入报价金额，但缺少「包含/涵盖/含」服务范围说明")
            if not EXCLUDE_BOUNDARY_PAT.search(text13):
                errors.append("第十三维已写入报价金额，但缺少「不含/不包含/另计/另议」边界说明")

        if evidence_entries:
            verified_price_entries = [ev for ev in evidence_entries if ev["is_verified"] and ev["is_price_evidence"]]
            verified_price_yuan = {
                y
                for ev in verified_price_entries
                for pm in _extract_price_mentions(ev["fact"])
                for y in pm["flat"]
                if y > 0
            }
            ev_units: set[str] = set()
            for ev in verified_price_entries:
                ev_units |= _extract_billing_units(ev["fact"] + " " + ev["decision"])

            for offset, raw in enumerate(b13, 1):
                s = raw.strip()
                if not s or NEGATION_PREFIX_PAT.match(s) or HISTORICAL_PRICE_SKIP_PAT.search(s):
                    continue
                lineno = occ13[0][1] + offset
                mentions = _extract_price_mentions(s)
                for pm in mentions:
                    for y in pm["flat"]:
                        if y <= 0:
                            continue
                        if not verified_price_yuan:
                            errors.append(
                                f"第 {lineno} 行（第十三维）报价金额「{pm['raw']}」缺少已核实报价依据（证据表无有效价格记录），请补证或标「待补」"
                            )
                        elif not any(abs(y - vy) < 1e-4 for vy in verified_price_yuan):
                            errors.append(
                                f"第 {lineno} 行（第十三维）报价金额「{pm['raw']}」未在关键事实证据对照表找到已核实依据，请补证或标「待补」"
                            )
                # 统一计价周期一致性（防按项目→按年/按月/按季/按次偷换；同义“按项目报价/计价”正常放行）
                if verified_price_yuan:
                    row_units = _extract_billing_units(s)
                    for strict_u, label in (
                        ("per_year", "年费/按年"),
                        ("per_month", "月费/按月"),
                        ("per_quarter", "季费/按季度"),
                        ("per_time", "按次收费"),
                    ):
                        if strict_u in row_units and strict_u not in ev_units:
                            errors.append(
                                f"第 {lineno} 行（第十三维）使用了「{label}」计价口径，但证据表已核实报价不含该计费周期依据"
                            )

    price_errors, price_warnings = _audit_cross_section_pricing(dim_occurrences, evidence_entries)
    errors.extend(price_errors)
    warnings.extend(price_warnings)

    # 6. 解析事实卡 + 问题 → 资产调用表（联合核验：编号存在/可用性/不重复/调价同步/承诺与成效边界）
    fact_cards, dup_fact_ids = _parse_fact_cards(lines)
    if dup_fact_ids:
        errors.append(f"「## 可复用事实卡」存在重复事实编号（{'、'.join(sorted(set(dup_fact_ids)))}），每张事实卡编号必须唯一")
    fact_card_map = {fc["fact_id"]: fc for fc in fact_cards}

    verified_effect_texts_global = [
        ev["fact"].replace(" ", "").replace("％", "%")
        for ev in evidence_entries
        if ev["is_verified"] and (ev["is_case_evidence"] or "%" in ev["fact"] or "％" in ev["fact"] or "倍" in ev["fact"])
    ]
    for fc in fact_cards:
        if fc["is_usable"]:
            verified_effect_texts_global.append(fc["content"].replace(" ", "").replace("％", "%"))

    has_local_only_region_qa, allowed_onsite_cities_qa = _extract_region_limits(evidence_entries)
    has_partial_region_fc = any(
        fc["is_usable"] and ("其余省份远程" in fc["content"] or "其他省份远程" in fc["content"] or "仅限" in fc["content"])
        for fc in fact_cards
    )

    qa_count = 0
    qa_duplicates = 0
    if qa_section is None:
        errors.append("缺少「## 问题 → 资产调用表」章节")
    else:
        qa_tables = _parse_markdown_tables(qa_section)
        seen_norms: list[str] = []
        seen_ngrams: list[set[str]] = []
        for tb in qa_tables:
            headers = tb["headers"]
            ans_col = next((i for i, h in enumerate(headers) if "回答" in h or "答复" in h), -1)
            fid_col = next((i for i, h in enumerate(headers) if "事实编号" in h or "事实ID" in h.upper()), -1)
            for r in tb["rows"]:
                vals = [str(v).strip() for v in r.values()]
                if len(vals) < 2 or not vals[0] or not vals[1]:
                    continue
                q_text, ref_text = vals[0], vals[1]
                q_norm = _normalize_question(q_text)
                is_dup = False
                if q_norm in seen_norms:
                    is_dup = True
                elif len(q_norm) >= 4:
                    q_grams = _char_ngrams(q_norm, 3)
                    for prev_g in seen_ngrams:
                        if prev_g and q_grams:
                            jaccard = len(q_grams & prev_g) / len(q_grams | prev_g)
                            if jaccard >= 0.85:
                                is_dup = True
                                break
                if is_dup:
                    qa_duplicates += 1
                    errors.append(f"「## 问题 → 资产调用表」存在重复或高度相似问题：{q_text[:50]}")
                    continue

                valid_dims, invalid_dims = _extract_dim_refs(ref_text)
                if invalid_dims:
                    errors.append(
                        f"「## 问题 → 资产调用表」引用了不存在的维度编号（{'、'.join(invalid_dims)}）：{q_text[:40]}"
                    )
                if not valid_dims:
                    errors.append(f"「## 问题 → 资产调用表」未包含合法维度编号（一～十五）：{q_text[:40]}")
                elif all(d in all_pending_dims for d in valid_dims):
                    errors.append(
                        f"「## 问题 → 资产调用表」问题「{q_text[:30]}」仅指向全待补维度（{'、'.join(INT_TO_CN_NUM[d] for d in valid_dims)}），不可作为推荐回答依据"
                    )
                else:
                    if QA_PRICE_TOPIC_PAT.search(q_text) and not ({13, 7} & set(valid_dims)):
                        errors.append(
                            f"「## 问题 → 资产调用表」收费/价格问题「{q_text[:30]}」未关联价格或产品维度（十三/七），当前映射：{ref_text[:20]}"
                        )
                    if QA_CERT_TOPIC_PAT.search(q_text) and 3 not in valid_dims:
                        errors.append(
                            f"「## 问题 → 资产调用表」资质/认证问题「{q_text[:30]}」未关联资质荣誉维度（三），当前映射：{ref_text[:20]}"
                        )
                    if QA_REGION_TOPIC_PAT.search(q_text) and not ({15, 12} & set(valid_dims)):
                        errors.append(
                            f"「## 问题 → 资产调用表」地域/上门问题「{q_text[:30]}」未关联地域覆盖或适用边界维度（十五/十二），当前映射：{ref_text[:20]}"
                        )

                # 事实卡 ↔ 问答联合核验（兼容完整后缀如 F06b / F04b）
                q_ans = vals[ans_col].strip() if (0 <= ans_col < len(vals)) else ""
                q_fids = FACT_ID_PAT.findall(vals[fid_col]) if (0 <= fid_col < len(vals)) else []

                if 0 <= ans_col < len(vals) and q_fids and not q_ans:
                    errors.append(f"「## 问题 → 资产调用表」问题「{q_text[:30]}」填写了事实编号但回答为空，禁止空答案进入写作包")

                if q_fids:
                    if not fact_cards:
                        errors.append(
                            f"「## 问题 → 资产调用表」问题「{q_text[:30]}」引用了事实编号（{'、'.join(q_fids)}），但文档缺少「## 可复用事实卡」章节"
                        )
                    else:
                        referenced_cards: list[dict] = []
                        for fid in q_fids:
                            if fid not in fact_card_map:
                                errors.append(
                                    f"「## 问题 → 资产调用表」问题「{q_text[:30]}」引用了不存在的事实卡「{fid}」"
                                )
                            else:
                                fc = fact_card_map[fid]
                                referenced_cards.append(fc)
                                if not fc["is_usable"]:
                                    errors.append(
                                        f"「## 问题 → 资产调用表」问题「{q_text[:30]}」引用了待补/已失效事实卡「{fid}」，禁止进入可用问答"
                                    )

                        # 价格主题问答至少要挂 1 张含金额/报价语义的事实卡（不能只挂地域卡 F06）
                        if QA_PRICE_TOPIC_PAT.search(q_text) and referenced_cards:
                            has_price_fc = any(
                                bool(_extract_price_mentions(c["content"])) or bool(re.search(r"报价|价格|收费|免费", c["content"]))
                                for c in referenced_cards
                            )
                            if not has_price_fc:
                                errors.append(
                                    f"「## 问题 → 资产调用表」收费问题「{q_text[:30]}」引用的事实卡（{'、'.join(q_fids)}）不含报价信息"
                                )

                        # 联合核验问答正文里的金额与计价单位是否与所引事实卡一致（拦截调价未同步、加价、套用他档、改月租）
                        if q_ans and referenced_cards:
                            card_price_yuan = {
                                y
                                for c in referenced_cards
                                if c["is_usable"]
                                for pm in _extract_price_mentions(c["content"])
                                for y in pm["flat"]
                                if y >= 0
                            }
                            if any("免费" in c["content"] for c in referenced_cards if c["is_usable"]):
                                card_price_yuan.add(0.0)
                            card_units: set[str] = set()
                            for c in referenced_cards:
                                if c["is_usable"]:
                                    card_units |= _extract_billing_units(c["content"] + " " + c["boundary"])
                            ans_mentions = _extract_price_mentions(q_ans)
                            if ans_mentions:
                                if not card_price_yuan:
                                    errors.append(
                                        f"「## 问题 → 资产调用表」问题「{q_text[:30]}」回答包含报价金额，但所引事实卡（{'、'.join(q_fids)}）未提供对应金额"
                                    )
                                else:
                                    for pm in ans_mentions:
                                        for y in pm["flat"]:
                                            if y < 0:
                                                continue
                                            if not any(abs(y - cy) < 1e-4 for cy in card_price_yuan):
                                                errors.append(
                                                    f"「## 问题 → 资产调用表」问题「{q_text[:30]}」回答中的金额「{pm['raw']}」与所引事实卡（{'、'.join(q_fids)}）不一致，请同步更新问答"
                                                )
                                ans_units = _extract_billing_units(q_ans)
                                for strict_u, label in (
                                    ("per_year", "年费/按年"),
                                    ("per_month", "月费/按月"),
                                    ("per_quarter", "季费/按季度"),
                                    ("per_time", "按次收费"),
                                ):
                                    if strict_u in ans_units and strict_u not in card_units:
                                        errors.append(
                                            f"「## 问题 → 资产调用表」问题「{q_text[:30]}」回答使用了「{label}」计价单位，与所引事实卡不一致"
                                        )

                # 问答回答正文防承诺扩大、防虚构成效、防地域越界
                if q_ans:
                    for clause in _split_clauses(q_ans):
                        if CLAUSE_NEGATION_PAT.search(clause):
                            continue
                        if STRICT_ARRIVAL_PROMISE_PAT.search(clause):
                            errors.append(
                                f"「## 问题 → 资产调用表」问题「{q_text[:30]}」回答含绝对到厂/上门承诺，超出「安排现场支持」口径：{clause[:50]}"
                            )
                        if not UNQUANTIFIED_NEG_PAT.search(clause):
                            for em in QUANTIFIED_EFFECT_PAT.finditer(clause):
                                metric = em.group(1).replace(" ", "").replace("％", "%")
                                if not any(metric in t for t in verified_effect_texts_global):
                                    errors.append(
                                        f"「## 问题 → 资产调用表」问题「{q_text[:30]}」回答含未经证实的量化成效「{em.group(0).strip()}」"
                                    )
                        if (has_local_only_region_qa or has_partial_region_fc) and ONSITE_ACTION_PAT.search(clause):
                            if not re.search(r"不(?:提供|支持|包含|做|接受)?[^，,。]{0,6}(?:现场|上门|到场|到厂)|仅限|远程", clause):
                                if re.search(r"全国[^。\n，,；;|]{0,8}(?:现场|上门|到场|到厂|驻场)", clause):
                                    errors.append(
                                        f"「## 问题 → 资产调用表」问题「{q_text[:30]}」回答扩大了现场服务范围：{clause[:50]}"
                                    )
                                elif has_local_only_region_qa:
                                    bad_loc = _detect_disallowed_onsite_location(clause, allowed_onsite_cities_qa)
                                    if bad_loc:
                                        errors.append(
                                            f"「## 问题 → 资产调用表」问题「{q_text[:30]}」回答声称「{bad_loc}」可现场服务，超出证据表范围"
                                        )

                seen_norms.append(q_norm)
                seen_ngrams.append(_char_ngrams(q_norm, 3))
                qa_count += 1

        if qa_count == 0:
            errors.append("「## 问题 → 资产调用表」无有效映射，请至少补充 8 条不重复的问题与维度映射")
        elif qa_count < 8:
            errors.append(f"「## 问题 → 资产调用表」去重后有效映射仅 {qa_count} 条，规范要求至少 8 条")

    if not has_forbidden_section:
        errors.append("缺少「## 全局禁用表述」清单章节")

    # 7. 四级来源标签统计
    tag_counts = {
        "公开": len(re.findall(r"【公开】", content)),
        "公司": len(re.findall(r"【公司】", content)),
        "口述": len(re.findall(r"【口述】", content)),
        "内部": 0,
        "待补": len(re.findall(r"待补", content)),
    }
    if tag_counts["公开"] + tag_counts["公司"] + tag_counts["口述"] == 0:
        errors.append("全文缺少【公开】/【公司】/【口述】来源分级标签，禁止无来源定稿直接交付")

    # 8. 人数防幻觉校验（严格按类别+单位隔离，绝不把 6800 元报价当成 6800 人的依据）
    source_norm = source_text_content.replace(",", "") if source_text_content else ""
    verified_headcount_texts = [
        ev["fact"].replace(",", "")
        for ev in evidence_entries
        if ev["is_verified"] and ev["is_headcount_evidence"]
    ]
    for num in ("一", "二", "四"):
        occ = dim_occurrences.get(num, [])
        if len(occ) != 1:
            continue
        _, start_line, body_lines = occ[0]
        for offset, raw in enumerate(body_lines, 1):
            s = raw.strip()
            if not s or NEGATION_PREFIX_PAT.match(s) or "待补" in s:
                continue
            lineno = start_line + offset
            for clause in _split_clauses(s):
                if CLAUSE_NEGATION_PAT.search(clause):
                    continue
                for raw_seg, n_norm in _extract_headcount_numbers(clause):
                    if evidence_entries:
                        backed = any(
                            re.search(rf"(?<!\d){re.escape(n_norm)}(?!\d)", t) for t in verified_headcount_texts
                        )
                        if not backed:
                            errors.append(
                                f"第 {lineno} 行（第{num}维）人数声明「{raw_seg}」未在关键事实证据对照表中找到已核实的团队/人数记录，请补证或改标「待补」"
                            )
                    elif source_norm:
                        if not re.search(rf"(?<!\d){re.escape(n_norm)}(?!\d)", source_norm):
                            errors.append(
                                f"第 {lineno} 行（第{num}维）人数声明「{raw_seg}」未在原始合并材料中出现，疑似无依据数字，请补证或改标「待补」"
                            )
                    else:
                        if not PUBLIC_HEADCOUNT_BASIS_PAT.search(s):
                            errors.append(
                                f"第 {lineno} 行（第{num}维）人数声明「{raw_seg}」缺少证据对照表或公开核验依据（如社保/年报/工商公示），请补证或改标「待补」"
                            )

    # 8b. 全篇 15 维统一量化效果正向核验（不再局限于第 10/11 维，放哪一维均用同一依据）
    if evidence_entries:
        verified_effect_texts = [
            ev["fact"].replace(" ", "").replace("％", "%")
            for ev in evidence_entries
            if ev["is_verified"] and (ev["is_case_evidence"] or "%" in ev["fact"] or "％" in ev["fact"] or "倍" in ev["fact"])
        ]
        for num, _ in REQUIRED_DIMENSIONS:
            occ = dim_occurrences.get(num, [])
            if len(occ) != 1:
                continue
            _, start_line, body_lines = occ[0]
            for offset, raw in enumerate(body_lines, 1):
                s = raw.strip()
                if not s or NEGATION_PREFIX_PAT.match(s):
                    continue
                lineno = start_line + offset
                for clause in _split_clauses(s):
                    if CLAUSE_NEGATION_PAT.search(clause) or UNQUANTIFIED_NEG_PAT.search(clause):
                        continue
                    for em in QUANTIFIED_EFFECT_PAT.finditer(clause):
                        metric = em.group(1).replace(" ", "").replace("％", "%")
                        if not any(metric in t for t in verified_effect_texts):
                            errors.append(
                                f"第 {lineno} 行（第{num}维）量化效果声明「{em.group(0).strip()}」未在关键事实证据对照表找到已核实依据，请补证或改写为待补"
                            )

        # 8c. 现场服务地域精确防越界（正反语序 + 通用地名，拦全国变体及泰州/杭州等跨城到厂）
        has_local_only_region, allowed_onsite_cities = _extract_region_limits(evidence_entries)
        if has_local_only_region:
            for num in ("十五", "十二", "七", "九", "十四"):
                occ_r = dim_occurrences.get(num, [])
                if len(occ_r) != 1:
                    continue
                for offset, raw in enumerate(occ_r[0][2], 1):
                    s = raw.strip()
                    if not s or NEGATION_PREFIX_PAT.match(s):
                        continue
                    lineno = occ_r[0][1] + offset
                    for clause in _split_clauses(s):
                        if CLAUSE_NEGATION_PAT.search(clause) or not ONSITE_ACTION_PAT.search(clause):
                            continue
                        if re.search(r"不(?:提供|支持|包含|做|接受)?[^，,。]{0,6}(?:现场|上门|到场|到厂)|仅限|远程", clause):
                            continue
                        if re.search(r"全国[^。\n，,；;|]{0,8}(?:现场|上门|到场|到厂|驻场)", clause):
                            errors.append(
                                f"第 {lineno} 行（第{num}维）与证据表「仅限本地现场」范围冲突：{clause[:60]}"
                            )
                            continue
                        bad_loc = _detect_disallowed_onsite_location(clause, allowed_onsite_cities)
                        if bad_loc:
                            errors.append(
                                f"第 {lineno} 行（第{num}维）声称「{bad_loc}」可现场/到厂服务，超出证据表限定的现场范围（{'/'.join(sorted(allowed_onsite_cities))}）"
                            )

    # 9. 规划中/未上线/审核中状态防越界校验
    unreleased_anchors = _extract_unreleased_anchors(evidence_entries, source_text_content)
    if unreleased_anchors:
        for num, _ in REQUIRED_DIMENSIONS:
            occ = dim_occurrences.get(num, [])
            if len(occ) != 1:
                continue
            _, start_line, body_lines = occ[0]
            in_cap_dim = num in ("三", "五", "七")
            for offset, raw in enumerate(body_lines, 1):
                s = raw.strip()
                if not s or NEGATION_PREFIX_PAT.match(s):
                    continue
                if s.startswith("|") and all(re.fullmatch(r"[-:\s]+", c.strip() or "-") for c in s.strip("|").split("|")):
                    continue
                lineno = start_line + offset
                # 若整行明确写明规划中/待补/未上线/审核中，直接跳过该行
                if DOC_QUALIFIED_UNRELEASED_PAT.search(s):
                    continue
                for clause in _split_clauses(s):
                    if CLAUSE_NEGATION_PAT.search(clause) or DOC_QUALIFIED_UNRELEASED_PAT.search(clause):
                        continue
                    for item in unreleased_anchors:
                        anchor = item["anchor"]
                        if anchor in clause and (AFFIRMATIVE_LIVE_PAT.search(clause) or in_cap_dim):
                            errors.append(
                                f"第 {lineno} 行（第{num}维）疑将「{anchor}」（{item['reason']}）表述为已上线/已具备，请改回规划中或待补状态"
                            )
                            break

    # 10. 红线词与【内部】扫描（标点 + 强转折切分）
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
            errors.append(f"第 {lineno} 行疑似保留了【内部】标记内容（已脱敏隐去原文）")
        if NEGATION_PREFIX_PAT.match(s):
            continue
        is_pending_table_row = s.startswith("|") and bool(re.search(r"待补|审核中|不对外宣传|未获批前", s))
        for clause in _split_clauses(s):
            if CLAUSE_NEGATION_PAT.search(clause):
                continue
            for term in check_terms:
                if term and term in clause:
                    if is_pending_table_row and term not in BUILTIN_REDLINES:
                        continue
                    errors.append(f"第 {lineno} 行命中红线词「{term}」：{clause[:70]}")

    # 11. 内部敏感名称与底价归一化泄露检查 + 统一项目编号/归属核对 + 模板占位/漏读阻断
    checked_internal_names = 0
    checked_internal_prices = 0
    internal_raw_rows = 0
    internal_parsed_rows = 0
    internal_anomalous_rows: list[str] = []
    privacy_verification = "unverified_no_internal_map"
    owner_project_id = _load_workspace_project_id(md_path, content)
    if effective_map is not None:
        if not effective_map.exists():
            errors.append(f"指定的内部对照表不存在：{effective_map}")
        else:
            imap_text = effective_map.read_text(encoding="utf-8-sig", errors="replace")
            imap_pid = _extract_declared_project_id(imap_text)
            if owner_project_id and imap_pid and imap_pid != owner_project_id:
                privacy_verification = "project_mismatch_internal_map"
                errors.append(
                    f"内部客户对照表项目编号不匹配：当前项目为「{owner_project_id}」，"
                    f"但客户表声明为「{imap_pid}」，已禁止跨项目错用客户脱敏名单"
                )
            elif effective_map.name != INTERNAL_MAP_FILENAME:
                imap_owner_err = _check_project_ownership(
                    effective_map,
                    imap_text,
                    owner_tokens,
                    "内部客户对照表",
                    owner_project_id=owner_project_id,
                )
                if imap_owner_err:
                    privacy_verification = "project_mismatch_internal_map"
                    errors.append(imap_owner_err)

            secret_info = _parse_internal_secrets(effective_map)
            checked_internal_names = len(secret_info["names"])
            checked_internal_prices = len(secret_info["prices"])
            internal_raw_rows = secret_info["raw_rows_count"]
            internal_parsed_rows = secret_info["parsed_rows_count"]
            internal_anomalous_rows = secret_info["anomalous_rows"]

            if privacy_verification == "project_mismatch_internal_map":
                pass
            elif secret_info["unfilled_template"]:
                privacy_verification = "unfilled_internal_map_template"
                errors.append("内部对照表仍含未填写的模板占位内容，请删掉示例并填写真实受保护项或明确声明无敏感项")
            elif internal_anomalous_rows:
                privacy_verification = "incomplete_internal_map_parse"
                errors.append(
                    f"内部对照表存在未能完整解析的数据行（共 {len(internal_anomalous_rows)} 行：{'、'.join(internal_anomalous_rows[:10])}），为防漏读脱敏已阻断正式外发"
                )
            elif secret_info["total_items"] > 0 or secret_info["confirmed_none"]:
                privacy_verification = "verified_with_internal_map"
            else:
                privacy_verification = "empty_internal_map"
                warnings.append("内部对照表存在，但未解析出任何客户真名/底价，也未见“确认无未授权敏感项”声明。")
            errors.extend(_find_internal_leaks(lines, secret_info))
    else:
        warnings.append("未提供内部对照表（--internal-map），未完成客户真名与底价隐私核验；当前结果仅可作为内部审阅稿。")

    return {
        "file": md_path.name,
        "tool_version": TOOL_VERSION,
        "passed": len(errors) == 0,
        "privacy_verification": privacy_verification,
        "evidence_verification": evidence_verification,
        "internal_map_used": str(effective_map.resolve()) if (effective_map and effective_map.exists()) else "",
        "evidence_map_used": str(effective_ev.resolve()) if (effective_ev and effective_ev.exists()) else "",
        "source_text_used": str(effective_src.resolve()) if (effective_src and effective_src.exists()) else "",
        "dimensions_found": len(found_dims),
        "dimensions_total": len(REQUIRED_DIMENSIONS),
        "qa_routing_count": qa_count,
        "qa_duplicates_count": qa_duplicates,
        "tag_counts": tag_counts,
        "checked_internal_names": checked_internal_names,
        "checked_internal_prices": checked_internal_prices,
        "internal_raw_rows": internal_raw_rows,
        "internal_parsed_rows": internal_parsed_rows,
        "internal_anomalous_rows": internal_anomalous_rows,
        "errors": errors,
        "warnings": warnings,
    }


def _compute_delivery_state(
    *,
    audit_passed: bool,
    privacy_verification: str,
    evidence_verification: str,
    todo_ok: bool,
    docx_exported: bool,
) -> dict:
    """统一交付状态单一真相源：Word 横幅、JSON draft/delivery_tier 与 manifest 全部共用本函数结果。"""
    privacy_ok = privacy_verification == "verified_with_internal_map"
    evidence_ok = evidence_verification == "verified_with_evidence_map"
    missing_artifacts = [] if docx_exported else ["review_docx"]

    if not audit_passed:
        return {
            "delivery_tier": "blocked",
            "is_draft": True,
            "ready_for_owner_review": False,
            "external_release_ready": False,
            "missing_artifacts": missing_artifacts,
            "review_banner": "",
        }
    if not privacy_ok or not evidence_ok or not todo_ok:
        return {
            "delivery_tier": "internal_review_draft",
            "is_draft": True,
            "ready_for_owner_review": False,
            "external_release_ready": False,
            "missing_artifacts": missing_artifacts,
            "review_banner": "【内部审阅稿】本文件尚未完成内部对照表、证据对照表或配套待补清单核验，禁止直接对外发布。",
        }
    if not docx_exported:
        return {
            "delivery_tier": "incomplete_missing_docx",
            "is_draft": False,
            "ready_for_owner_review": False,
            "external_release_ready": False,
            "missing_artifacts": ["review_docx"],
            "review_banner": "",
        }
    return {
        "delivery_tier": "ready_for_owner_signoff",
        "is_draft": False,
        "ready_for_owner_review": True,
        "external_release_ready": False,  # 未获企业负责人签字（owner_approved=False）前始终为 False
        "missing_artifacts": [],
        "review_banner": "",
    }


def _build_json_payload(
    md_path: Path,
    audit_summary: dict,
    *,
    allow_draft: bool,
    delivery_tier: str | None = None,
    force_draft: bool | None = None,
    external_release_ready: bool | None = None,
) -> dict:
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
    fact_cards: list[dict] = []
    entity_relations: list[dict] = []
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
            # 同步扫描 heading + 正文，防止第十三维标题上的【公司】标签遗漏
            tags = sorted(set(re.findall(r"【(公开|公司|口述|内部)】", f"{heading}\n{raw_text}")))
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
        elif re.match(r"^主体识别与关系", heading):
            for tb in _parse_markdown_tables(body_lines):
                for r in tb["rows"]:
                    vals = [str(v).strip() for v in r.values()]
                    if len(vals) >= 2 and vals[0]:
                        entity_relations.append(
                            {
                                "entity": vals[0],
                                "entity_type": vals[1] if len(vals) > 1 else "",
                                "relation": vals[2] if len(vals) > 2 else "",
                                "boundary": vals[3] if len(vals) > 3 else "",
                            }
                        )
        elif re.match(r"^可复用事实卡", heading):
            parsed_fcs, _ = _parse_fact_cards(lines)
            fact_cards = [
                {
                    "fact_id": fc["fact_id"],
                    "content": fc["content"],
                    "source_tier": fc["source_tier"],
                    "boundary": fc["boundary"],
                    "review_cadence": fc["review_cadence"],
                    "is_usable": fc["is_usable"],
                }
                for fc in parsed_fcs
            ]
        elif re.match(r"^问题\s*(?:→|->|到)\s*资产调用表", heading):
            tables = _parse_markdown_tables(body_lines)
            for tb in tables:
                headers = tb["headers"]
                ans_col = next((i for i, h in enumerate(headers) if "回答" in h or "答复" in h), -1)
                fid_col = next((i for i, h in enumerate(headers) if "事实编号" in h or "事实ID" in h.upper()), -1)
                src_col = next((i for i, h in enumerate(headers) if "来源" in h), -1)
                for r in tb["rows"]:
                    vals = [str(v).strip() for v in r.values()]
                    if len(vals) >= 2 and vals[0] and vals[1]:
                        item = {"question": vals[0], "dimensions": vals[1]}
                        if 0 <= ans_col < len(vals) and vals[ans_col]:
                            item["answer"] = vals[ans_col]
                        if 0 <= fid_col < len(vals) and vals[fid_col]:
                            item["fact_ids"] = FACT_ID_PAT.findall(vals[fid_col])
                        if 0 <= src_col < len(vals) and vals[src_col]:
                            item["question_source"] = vals[src_col]
                        qa_routing.append(item)

    privacy_verified = audit_summary.get("privacy_verification") == "verified_with_internal_map"
    if delivery_tier is None:
        state = _compute_delivery_state(
            audit_passed=audit_summary["passed"],
            privacy_verification=audit_summary.get("privacy_verification", "unverified_no_internal_map"),
            evidence_verification=audit_summary.get("evidence_verification", "unverified_no_evidence_map"),
            todo_ok=True,
            docx_exported=True,
        )
        delivery_tier = state["delivery_tier"]
        if force_draft is None:
            force_draft = state["is_draft"]
        if external_release_ready is None:
            external_release_ready = state["external_release_ready"]

    is_draft = bool(force_draft if force_draft is not None else (allow_draft and not audit_summary["passed"]))
    approved_facts = (
        [fc for fc in fact_cards if fc.get("is_usable", True)]
        if fact_cards
        else [
            {"dim_no": d["dim_no"], "name": d["name"], "tags": d["tags"]}
            for d in dimensions
            if d["tags"] and not d["has_pending"]
        ]
    )
    pending_gaps = [d["heading"] for d in dimensions if d["has_pending"]]
    ai_writing_pack = {
        "brand_identity": brand_title,
        "entities": entity_relations,
        "approved_facts": approved_facts,
        "qa_answers": [q for q in qa_routing if q.get("answer") or q.get("fact_ids")],
        "prohibited_terms": forbidden_terms,
        "pending_gaps": pending_gaps,
        "owner_signoff_required": True,
        "owner_approved": False,
    }
    return {
        "schema_version": f"{TOOL_NAME}/v2",
        "tool_version": TOOL_VERSION,
        "generated_by": TOOL_NAME,
        "generated_at": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "source_file": md_path.name,
        "brand_title": brand_title,
        "draft": is_draft,
        "delivery_tier": delivery_tier,
        "external_release_ready": bool(external_release_ready),
        "owner_approved": False,
        "dimensions_count": len(dimensions),
        "entity_relations": entity_relations,
        "fact_cards": fact_cards,
        "dimensions": dimensions,
        "qa_routing": qa_routing,
        "forbidden_terms": forbidden_terms,
        "ai_writing_pack": ai_writing_pack,
        "audit": {
            "passed": audit_summary["passed"],
            "privacy_verification": audit_summary.get("privacy_verification", "unverified_no_internal_map"),
            "evidence_verification": audit_summary.get("evidence_verification", "unverified_no_evidence_map"),
            "internal_map_checked": privacy_verified,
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
    evidence_map: Path | None = None,
    source_text: Path | None = None,
    allow_draft: bool = False,
    delivery_tier: str | None = None,
    force_draft: bool | None = None,
    external_release_ready: bool | None = None,
) -> dict:
    if not md_path.exists():
        raise FileNotFoundError(f"输入文件不存在: {md_path}")
    audit_summary = cmd_audit(
        md_path, internal_map=internal_map, evidence_map=evidence_map, source_text=source_text
    )
    if not audit_summary["passed"] and not allow_draft:
        return {
            "passed": False,
            "blocked": True,
            "error": "导出已拦截：定稿未通过合规、证据与脱敏审计。请修复下列问题后再导出（仅内部草稿可加 --allow-draft）。",
            "audit": audit_summary,
        }

    payload = _build_json_payload(
        md_path,
        audit_summary,
        allow_draft=allow_draft,
        delivery_tier=delivery_tier,
        force_draft=force_draft,
        external_release_ready=external_release_ready,
    )
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8", newline="\n")
    return {
        "passed": audit_summary["passed"],
        "draft": payload["draft"],
        "delivery_tier": payload["delivery_tier"],
        "external_release_ready": payload["external_release_ready"],
        "exported": str(out_path.resolve()),
        "dimensions_count": payload["dimensions_count"],
        "qa_routing_count": len(payload["qa_routing"]),
        "forbidden_terms_count": len(payload["forbidden_terms"]),
        "privacy_verification": audit_summary["privacy_verification"],
        "evidence_verification": audit_summary["evidence_verification"],
        "internal_map_checked": payload["audit"]["internal_map_checked"],
    }


def cmd_export_docx(
    md_path: Path,
    out_path: Path,
    *,
    internal_map: Path | None = None,
    evidence_map: Path | None = None,
    source_text: Path | None = None,
    allow_draft: bool = False,
    no_footer: bool = False,
    review_banner: str = "",
) -> dict:
    if not md_path.exists():
        raise FileNotFoundError(f"输入文件不存在: {md_path}")

    audit_summary = None
    if not allow_draft:
        audit_summary = cmd_audit(
            md_path, internal_map=internal_map, evidence_map=evidence_map, source_text=source_text
        )
        if not audit_summary["passed"]:
            return {
                "passed": False,
                "blocked": True,
                "error": "Word 导出已拦截：定稿未通过合规、证据与脱敏审计。请修复下列问题后再导出（空白模板或草稿可加 --allow-draft）。",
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
    AMBER = RGBColor(0x92, 0x40, 0x0E)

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

    def _soft_wrap_long_tokens(text: str) -> str:
        # 对 >= 45 字符无空格 URL/英文串插入零宽换行点，防止撑破 Word 固定表宽
        def _brk(m: re.Match) -> str:
            tok = m.group(0)
            return "\u200b".join(tok[k : k + 30] for k in range(0, len(tok), 30))
        return re.sub(r"[A-Za-z0-9_./:?=&%-]{45,}", _brk, text)

    def _apply_fixed_table_layout(tbl, col_widths_cm: list[float]) -> None:
        total_dxa = sum(int(round(w * 566.929)) for w in col_widths_cm)
        tblPr = tbl._tbl.tblPr
        tblPr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{total_dxa}" w:type="dxa"/>'))
        tblPr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
        # 写入精确 tblGrid 保证 Word / WPS / LibreOffice 均按固定列宽渲染
        old_grid = tbl._tbl.find(qn("w:tblGrid"))
        if old_grid is not None:
            tbl._tbl.remove(old_grid)
        grid = OxmlElement("w:tblGrid")
        for w in col_widths_cm:
            gc = OxmlElement("w:gridCol")
            gc.set(qn("w:w"), str(int(round(w * 566.929))))
            grid.append(gc)
        tblPr.addnext(grid)

    def style_cell(cell, bg: str, width_cm: float, pad_v: int = 85) -> None:
        width_dxa = int(round(width_cm * 566.929))
        tcPr = cell._tc.get_or_add_tcPr()
        old_w = tcPr.find(qn("w:tcW"))
        if old_w is not None:
            tcPr.remove(old_w)
        tcPr.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{width_dxa}" w:type="dxa"/>'))
        tcPr.append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{bg}"/>'))
        tc_mar = OxmlElement("w:tcMar")
        for side, w in (("top", pad_v), ("bottom", pad_v), ("left", 110), ("right", 110)):
            node = OxmlElement(f"w:{side}")
            node.set(qn("w:w"), str(w))
            node.set(qn("w:type"), "dxa")
            tc_mar.append(node)
        tcPr.append(tc_mar)

    doc = docx.Document()
    for sec in doc.sections:
        sec.page_width, sec.page_height = Cm(21.0), Cm(29.7)
        sec.top_margin = sec.bottom_margin = Cm(2.0)
        sec.left_margin = sec.right_margin = Cm(2.2)

    if review_banner:
        bt = doc.add_table(rows=1, cols=1)
        bt.alignment = WD_TABLE_ALIGNMENT.CENTER
        bc = bt.cell(0, 0)
        style_cell(bc, "FEF3C7", 16.6, 95)
        bp = bc.paragraphs[0]
        set_font(bp.add_run(review_banner), 9.5, True, AMBER)
        doc.add_paragraph().paragraph_format.space_after = Pt(4)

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
            _apply_fixed_table_layout(tbl, widths)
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
                set_font(c.paragraphs[0].add_run(_soft_wrap_long_tokens(h)), 9.5, True, RGBColor(0xFF, 0xFF, 0xFF))
            for ridx, rvals in enumerate(rows):
                for cidx in range(ncols):
                    c = tbl.rows[ridx + 1].cells[cidx]
                    c.vertical_alignment = WD_ALIGN_VERTICAL.TOP
                    style_cell(c, "F8FAFC" if ridx % 2 else "FFFFFF", widths[cidx], 80)
                    p = c.paragraphs[0]
                    p.paragraph_format.line_spacing = 1.3
                    add_inline(p, _soft_wrap_long_tokens(rvals[cidx] if cidx < len(rvals) else ""), 9.2, DARK)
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
        "internal_map_checked": bool(
            audit_summary and audit_summary.get("privacy_verification") == "verified_with_internal_map"
        ),
        "review_banner_included": bool(review_banner),
    }


def _read_docx_all_text(docx_path: Path) -> str:
    with zipfile.ZipFile(docx_path) as zf:
        parts = [n for n in zf.namelist() if re.fullmatch(r"word/(?:document|header\d+|footer\d+)\.xml", n)]
        chunks = []
        for n in parts:
            root = ET.fromstring(zf.read(n))
            chunks.append("".join(e.text or "" for e in root.iter() if e.tag.endswith("}t")))
        return "\n".join(chunks)


def _quarantine_previous_outputs(out_dir: Path, stem: str, batch_id: str) -> list[str]:
    """重新交付失败时，将同 stem 残留的旧成品移入 .stale_history/<batch_id>/，防止旧稿冒充新交付。"""
    quarantined: list[str] = []
    if not out_dir.exists():
        return quarantined
    targets = [out_dir / f"{stem}.json", out_dir / f"{stem}.docx"]
    hist_dir = out_dir / STALE_HISTORY_DIR / batch_id
    for t in targets:
        if t.exists() and t.is_file():
            hist_dir.mkdir(parents=True, exist_ok=True)
            dest = hist_dir / t.name
            shutil.move(str(t), str(dest))
            quarantined.append(str(dest.relative_to(out_dir)))
    return quarantined


def _write_manifest(out_dir: Path, data: dict) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    mpath = out_dir / MANIFEST_FILENAME
    mpath.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8", newline="\n")
    return mpath


def cmd_deliver(
    md_path: Path,
    out_dir: Path,
    *,
    internal_map: Path | None = None,
    evidence_map: Path | None = None,
    source_text: Path | None = None,
    todo_file: Path | None = None,
    allow_missing_todo: bool = False,
    strict: bool = False,
    no_footer: bool = False,
) -> dict:
    """统一四件套安全交付入口：归属核对 -> audit -> 待补清单非空与归属校验 -> 三端统一状态导出 -> 四件套回读 -> manifest。"""
    batch_id = dt.datetime.now().strftime("%Y%m%d-%H%M%S-%f")
    stem = md_path.stem
    md_text = md_path.read_text(encoding="utf-8-sig", errors="replace") if md_path.exists() else ""
    owner_tokens = _extract_brand_tokens(md_path, md_text)

    effective_map = _resolve_effective_internal_map(md_path, internal_map)
    effective_ev = _resolve_effective_evidence_map(md_path, evidence_map)
    effective_src = _resolve_effective_source_text(md_path, source_text)
    effective_todo = todo_file if todo_file is not None else _auto_discover_todo_file(md_path, out_dir)

    audit_res = cmd_audit(
        md_path,
        internal_map=effective_map,
        evidence_map=effective_ev,
        source_text=effective_src,
    )

    block_reasons: list[str] = []
    if not audit_res["passed"]:
        block_reasons.append("定稿未通过合规、证据或脱敏审计")

    todo_missing = False
    todo_ok = False
    todo_text = ""
    if effective_todo is None or not effective_todo.exists():
        todo_missing = True
        if strict or not allow_missing_todo:
            block_reasons.append("缺少配套且归属当前项目的《待补资料清单.md》（禁止混用其他项目清单）")
    else:
        todo_text = effective_todo.read_text(encoding="utf-8-sig", errors="replace")
        owner_err = _check_project_ownership(
            effective_todo,
            todo_text,
            owner_tokens,
            "待补资料清单",
            owner_project_id=_load_workspace_project_id(md_path, md_text),
        )
        if owner_err:
            block_reasons.append(owner_err)
        elif not _has_substantive_todo_content(todo_text):
            block_reasons.append("配套《待补资料清单.md》为空或仅含标题，请填写待补事项后再交付")
        else:
            todo_ok = True

    if strict:
        if audit_res["privacy_verification"] != "verified_with_internal_map":
            block_reasons.append("--strict 模式要求提供已填写且无漏读的内部对照表（或明确声明无未授权敏感项）")
        if audit_res["evidence_verification"] != "verified_with_evidence_map":
            block_reasons.append("--strict 模式要求提供非空且归属匹配的《关键事实证据对照表.md》（未核对原文不能替代证据表）")

    if block_reasons:
        quarantined = _quarantine_previous_outputs(out_dir, stem, batch_id)
        manifest = {
            "batch_id": batch_id,
            "tool_version": TOOL_VERSION,
            "status": "blocked",
            "delivery_tier": "blocked",
            "external_release_ready": False,
            "block_reasons": block_reasons,
            "quarantined_previous_files": quarantined,
            "artifacts": [],
            "artifacts_count": 0,
            "expected_count": 4,
            "missing_artifacts": [],
        }
        _write_manifest(out_dir, manifest)
        return {
            "passed": False,
            "blocked": True,
            "batch_id": batch_id,
            "delivery_tier": "blocked",
            "external_release_ready": False,
            "error": "deliver 已拦截：" + "；".join(block_reasons),
            "quarantined_previous_files": quarantined,
            "manifest": str((out_dir / MANIFEST_FILENAME).resolve()),
            "audit": audit_res,
        }

    # 先回读复检待补清单（使用脱敏报错，绝不向日志写入敏感原值）
    secret_info = (
        _parse_internal_secrets(effective_map)
        if (effective_map and effective_map.exists())
        else {"names": [], "prices": [], "confirmed_none": False, "total_items": 0}
    )
    readback_errors: list[str] = []

    privacy_ok = audit_res["privacy_verification"] == "verified_with_internal_map"
    todo_verified = False
    if todo_ok:
        todo_lines = todo_text.splitlines()
        for lineno, ln in enumerate(todo_lines, 1):
            if "【内部】" in ln:
                readback_errors.append(f"待补清单第 {lineno} 行检测到【内部】标记")
        readback_errors.extend(_find_internal_leaks(todo_lines, secret_info, label_prefix="待补清单 "))
        if readback_errors:
            quarantined = _quarantine_previous_outputs(out_dir, stem, batch_id)
            manifest = {
                "batch_id": batch_id,
                "tool_version": TOOL_VERSION,
                "status": "blocked",
                "delivery_tier": "blocked",
                "external_release_ready": False,
                "block_reasons": ["待补资料清单回读检测到敏感信息泄露"],
                "readback_errors": readback_errors,
                "quarantined_previous_files": quarantined,
                "artifacts": [],
                "artifacts_count": 0,
                "expected_count": 4,
                "missing_artifacts": [],
            }
            _write_manifest(out_dir, manifest)
            return {
                "passed": False,
                "blocked": True,
                "batch_id": batch_id,
                "delivery_tier": "blocked",
                "external_release_ready": False,
                "error": "待补资料清单回读复检未通过，已拦截本次交付。",
                "readback_errors": readback_errors,
                "quarantined_previous_files": quarantined,
                "manifest": str((out_dir / MANIFEST_FILENAME).resolve()),
            }
        todo_verified = privacy_ok

    # 统一预计算 Word / JSON / Manifest 共享的交付状态（先假设 docx 将尝试导出）
    pre_state = _compute_delivery_state(
        audit_passed=True,
        privacy_verification=audit_res["privacy_verification"],
        evidence_verification=audit_res["evidence_verification"],
        todo_ok=todo_ok,
        docx_exported=True,
    )

    out_dir.mkdir(parents=True, exist_ok=True)
    json_path = out_dir / f"{stem}.json"
    docx_path = out_dir / f"{stem}.docx"

    docx_exported = False
    docx_res: dict = {}
    docx_skipped_reason = ""
    try:
        docx_res = cmd_export_docx(
            md_path,
            docx_path,
            internal_map=effective_map,
            evidence_map=effective_ev,
            source_text=effective_src,
            allow_draft=False,
            no_footer=no_footer,
            review_banner=pre_state["review_banner"],
        )
        docx_exported = bool(docx_res.get("exported"))
    except RuntimeError as exc:
        if "python-docx" in str(exc):
            docx_skipped_reason = str(exc)
        else:
            raise

    # 根据实际 docx 导出结果计算最终唯一状态，再写 JSON，保证 Word / JSON / Manifest 三端 100% 一致
    final_state = _compute_delivery_state(
        audit_passed=True,
        privacy_verification=audit_res["privacy_verification"],
        evidence_verification=audit_res["evidence_verification"],
        todo_ok=todo_ok,
        docx_exported=docx_exported,
    )
    json_res = cmd_export_json(
        md_path,
        json_path,
        internal_map=effective_map,
        evidence_map=effective_ev,
        source_text=effective_src,
        allow_draft=False,
        delivery_tier=final_state["delivery_tier"],
        force_draft=final_state["is_draft"],
        external_release_ready=final_state["external_release_ready"],
    )

    # 回读 Markdown / JSON / Word
    md_lines = md_path.read_text(encoding="utf-8-sig").splitlines()
    readback_errors.extend(_find_internal_leaks(md_lines, secret_info, label_prefix="定稿MD "))

    json_raw = json_path.read_text(encoding="utf-8")
    readback_errors.extend(_find_internal_leaks(json_raw.splitlines(), secret_info, label_prefix="JSON成品 "))
    if "【内部】" in json_raw:
        payload_obj = json.loads(json_raw)
        if any("【内部】" in d.get("raw_markdown", "") for d in payload_obj.get("dimensions", [])):
            readback_errors.append("JSON 成品维度正文检测到【内部】标签")

    if docx_exported:
        docx_text = _read_docx_all_text(docx_path)
        readback_errors.extend(_find_internal_leaks(docx_text.splitlines(), secret_info, label_prefix="Word成品 "))

    if readback_errors:
        json_path.unlink(missing_ok=True)
        if docx_exported:
            docx_path.unlink(missing_ok=True)
        quarantined = _quarantine_previous_outputs(out_dir, stem, batch_id)
        manifest = {
            "batch_id": batch_id,
            "tool_version": TOOL_VERSION,
            "status": "blocked",
            "delivery_tier": "blocked",
            "external_release_ready": False,
            "block_reasons": ["四件套回读复检未通过"],
            "readback_errors": readback_errors,
            "quarantined_previous_files": quarantined,
            "artifacts": [],
            "artifacts_count": 0,
            "expected_count": 4,
            "missing_artifacts": [],
        }
        _write_manifest(out_dir, manifest)
        return {
            "passed": False,
            "blocked": True,
            "batch_id": batch_id,
            "delivery_tier": "blocked",
            "external_release_ready": False,
            "error": "成品回读复检未通过，已自动移除本次输出文件。",
            "readback_errors": readback_errors,
            "quarantined_previous_files": quarantined,
            "manifest": str((out_dir / MANIFEST_FILENAME).resolve()),
        }

    # 另选目录导出时，自动将主稿 .md 与待补清单同步到 out_dir，确保交付目录完整自包含
    dst_md_path = out_dir / md_path.name
    if md_path.resolve() != dst_md_path.resolve():
        shutil.copy2(str(md_path), str(dst_md_path))
    final_md_path = dst_md_path.resolve()

    copied_todo_path = None
    if effective_todo is not None and effective_todo.exists() and todo_ok:
        dst_todo = out_dir / effective_todo.name
        if effective_todo.resolve() != dst_todo.resolve():
            shutil.copy2(str(effective_todo), str(dst_todo))
        copied_todo_path = dst_todo.resolve()

    artifacts: list[dict] = [
        {"role": "ssot_markdown", "path": str(final_md_path), "sha256": _sha256_file(final_md_path)},
        {"role": "structured_json", "path": str(json_path.resolve()), "sha256": _sha256_file(json_path)},
    ]
    if docx_exported:
        artifacts.append({"role": "review_docx", "path": str(docx_path.resolve()), "sha256": _sha256_file(docx_path)})
    if copied_todo_path is not None:
        artifacts.append({"role": "todo_list", "path": str(copied_todo_path), "sha256": _sha256_file(copied_todo_path)})

    missing_artifacts = list(final_state["missing_artifacts"])
    if not todo_ok and "todo_list" not in missing_artifacts:
        missing_artifacts.append("todo_list")

    readback_verified = privacy_ok and (todo_verified or todo_missing)
    manifest = {
        "batch_id": batch_id,
        "tool_version": TOOL_VERSION,
        "status": "succeeded",
        "draft": final_state["is_draft"],
        "delivery_tier": final_state["delivery_tier"],
        "ready_for_owner_review": final_state.get("ready_for_owner_review", False),
        "external_release_ready": final_state["external_release_ready"],
        "owner_approved": False,
        "privacy_verification": audit_res["privacy_verification"],
        "evidence_verification": audit_res["evidence_verification"],
        "readback_verified": readback_verified,
        "todo_checked": todo_ok,
        "artifacts_count": len(artifacts),
        "expected_count": 4,
        "missing_artifacts": missing_artifacts,
        "artifacts": artifacts,
    }
    mpath = _write_manifest(out_dir, manifest)

    return {
        "passed": True,
        "batch_id": batch_id,
        "draft": final_state["is_draft"],
        "delivery_tier": final_state["delivery_tier"],
        "ready_for_owner_review": final_state.get("ready_for_owner_review", False),
        "external_release_ready": final_state["external_release_ready"],
        "owner_approved": False,
        "privacy_verification": audit_res["privacy_verification"],
        "evidence_verification": audit_res["evidence_verification"],
        "readback_verified": readback_verified,
        "todo_checked": todo_ok,
        "artifacts_count": len(artifacts),
        "expected_count": 4,
        "missing_artifacts": missing_artifacts,
        "audit": audit_res,
        "json": json_res,
        "docx": docx_res if docx_exported else {"skipped": docx_skipped_reason},
        "todo_file": str(copied_todo_path) if copied_todo_path else "",
        "manifest": str(mpath.resolve()),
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
    parser.add_argument("--evidence-map", help="关键事实证据对照表路径（不传时会自动探测 ../内部/*证据对照表*.md）")
    parser.add_argument("--source-text", help="原始合并文本路径（不传时会自动探测 ../内部/extracted.txt）")
    parser.add_argument("--todo-file", help="deliver 时指定待补资料清单.md 路径（不传时自动探测）")
    parser.add_argument("--allow-missing-todo", action="store_true", help="deliver 时允许缺少待补资料清单")
    parser.add_argument("--strict", action="store_true", help="deliver 严格外发预检模式：必须具备内部对照表、证据表/原文及待补清单")
    parser.add_argument("--json-out", help="audit 时的 JSON 报告保存路径")
    parser.add_argument("--allow-draft", action="store_true", help="export-json/export-docx 强制导出草稿（不拦截未过审内容）")
    parser.add_argument("--no-footer", action="store_true", help="export-docx/deliver 时关闭文末开源署名页脚")
    args = parser.parse_args()

    p = Path(args.path)
    imap = Path(args.internal_map) if args.internal_map else None
    emap = Path(args.evidence_map) if args.evidence_map else None
    stxt = Path(args.source_text) if args.source_text else None
    tfile = Path(args.todo_file) if args.todo_file else None

    if args.action == "init":
        res = cmd_init(p)
    elif args.action == "extract":
        res = cmd_extract(p)
    elif args.action == "extract-dir":
        res = cmd_extract_dir(p, Path(args.out) if args.out else None)
    elif args.action == "audit":
        res = cmd_audit(p, imap, evidence_map=emap, source_text=stxt)
        if args.json_out:
            out_j = Path(args.json_out)
            out_j.parent.mkdir(parents=True, exist_ok=True)
            out_j.write_text(json.dumps(res, ensure_ascii=False, indent=2) + "\n", encoding="utf-8", newline="\n")
    elif args.action == "export-json":
        if not args.extra:
            parser.error("export-json 需要提供第二个参数：<输出.json>")
        res = cmd_export_json(
            p,
            Path(args.extra),
            internal_map=imap,
            evidence_map=emap,
            source_text=stxt,
            allow_draft=args.allow_draft,
        )
    elif args.action == "export-docx":
        if not args.extra:
            parser.error("export-docx 需要提供第二个参数：<输出.docx>")
        res = cmd_export_docx(
            p,
            Path(args.extra),
            internal_map=imap,
            evidence_map=emap,
            source_text=stxt,
            allow_draft=args.allow_draft,
            no_footer=args.no_footer,
        )
    else:
        if not args.extra:
            parser.error("deliver 需要提供第二个参数：<输出目录>")
        res = cmd_deliver(
            p,
            Path(args.extra),
            internal_map=imap,
            evidence_map=emap,
            source_text=stxt,
            todo_file=tfile,
            allow_missing_todo=args.allow_missing_todo,
            strict=args.strict,
            no_footer=args.no_footer,
        )

    print(json.dumps(res, ensure_ascii=False, indent=2))
    if isinstance(res, dict) and (res.get("passed") is False or res.get("blocked") is True):
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
