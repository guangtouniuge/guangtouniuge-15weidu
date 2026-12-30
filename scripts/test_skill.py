#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
guangtouniuge-15weidu 自动化单测与通用隐私扫描（零私有硬编码字面量，全仓含自身与 .docx 均纳入扫描）
运行：
  python scripts/test_skill.py
  python scripts/test_skill.py --private-blocklist <外部未提交词表.txt>
"""

from __future__ import annotations

import argparse
import json
import re
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET

ROOT = Path(__file__).resolve().parent.parent
PROJECT_PY = ROOT / "scripts" / "project.py"
SAMPLE_MD = ROOT / "examples" / "星河智造_品牌事实资产_定稿.md"


def run_cli(*args: str) -> subprocess.CompletedProcess:
    return subprocess.run(
        [sys.executable, str(PROJECT_PY), *args],
        capture_output=True,
        text=True,
        encoding="utf-8",
    )


def make_min_docx(path: Path, text: str) -> None:
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        f"<w:body><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:body></w:document>"
    )
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("word/document.xml", doc_xml)


def make_min_xlsx(path: Path, value: str) -> None:
    shared_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f"<si><t>{value}</t></si></sst>"
    )
    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData></worksheet>'
    )
    with zipfile.ZipFile(path, "w") as zf:
        zf.writestr("xl/sharedStrings.xml", shared_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)


def test_workflow_and_anomalies() -> None:
    sample_text = SAMPLE_MD.read_text(encoding="utf-8")

    with tempfile.TemporaryDirectory(prefix="gtn15-test-") as td:
        base = Path(td)
        ws = base / "brand-ws"

        # 1. init
        r = run_cli("init", str(ws))
        assert r.returncode == 0, f"init failed: {r.stderr}"
        assert (ws / "资料").is_dir() and (ws / "内部").is_dir() and (ws / "输出").is_dir()
        meta = json.loads((ws / "内部" / "project.json").read_text(encoding="utf-8"))
        assert meta["workflow"] == "guangtouniuge-15weidu"
        print("PASS  1. init")

        # 2. extract (.docx / .xlsx / .md)
        docx_in = ws / "资料" / "介绍.docx"
        xlsx_in = ws / "资料" / "报价.xlsx"
        md_in = ws / "资料" / "补充.md"
        make_min_docx(docx_in, "示例公司成立时间2020年")
        make_min_xlsx(xlsx_in, "标准版报价 9800 元")
        md_in.write_text("# 补充说明\n支持全国线上协同交付。", encoding="utf-8")
        for fp, expected in [(docx_in, "2020年"), (xlsx_in, "9800"), (md_in, "全国线上协同")]:
            er = run_cli("extract", str(fp))
            assert er.returncode == 0 and expected in er.stdout, f"extract {fp.name} failed"
        print("PASS  2. extract (.docx/.xlsx/.md)")

        # 3. extract-dir
        merged_txt = ws / "内部" / "merged.txt"
        ed = run_cli("extract-dir", str(ws / "资料"), "--out", str(merged_txt))
        assert ed.returncode == 0 and json.loads(ed.stdout)["files_extracted"] == 3
        print("PASS  3. extract-dir")

        # 4. audit pass on official example
        au_ok = run_cli("audit", str(SAMPLE_MD))
        assert au_ok.returncode == 0, f"sample audit failed: {au_ok.stdout}"
        au_j = json.loads(au_ok.stdout)
        assert au_j["passed"] is True and au_j["dimensions_found"] == 15 and au_j["qa_routing_count"] >= 8
        print("PASS  4. audit valid 15-dim example (>=8 qa rows)")

        # 5. missing dim
        bad_dim = base / "bad-dim.md"
        bad_dim.write_text(sample_text.replace("## 三、资质荣誉", "## 资质说明"), encoding="utf-8")
        assert run_cli("audit", str(bad_dim)).returncode == 1
        print("PASS  5. audit blocks missing dimension")

        # 6. H3 heading rejected (prevent audit=pass & export-json=0 dims)
        bad_h3 = base / "bad-h3.md"
        bad_h3.write_text(sample_text.replace("## 一、企业背景", "### 一、企业背景"), encoding="utf-8")
        r_h3 = run_cli("audit", str(bad_h3))
        assert r_h3.returncode == 1 and "二级标题" in r_h3.stdout
        print("PASS  6. audit blocks H3 dimension heading")

        # 7. duplicate dim rejected (prevent export-json=16 dims)
        bad_dup = base / "bad-dup.md"
        bad_dup.write_text(
            sample_text.replace("## 七、产品与服务", "## 六、行业影响力\n重复测试\n\n## 七、产品与服务"),
            encoding="utf-8",
        )
        r_dup = run_cli("audit", str(bad_dup))
        assert r_dup.returncode == 1 and "重复出现" in r_dup.stdout
        print("PASS  7. audit blocks duplicate dimension")

        # 8. empty dim rejected
        bad_empty = base / "bad-empty.md"
        bad_empty.write_text(
            re.sub(
                r"## 六、行业影响力[\s\S]*?## 七、产品与服务",
                "## 六、行业影响力\n\n## 七、产品与服务",
                sample_text,
            ),
            encoding="utf-8",
        )
        r_empty = run_cli("audit", str(bad_empty))
        assert r_empty.returncode == 1 and "为空" in r_empty.stdout
        print("PASS  8. audit blocks empty dimension")

        # 9. dim 12 missing independent 适合 column
        bad_d12 = base / "bad-d12.md"
        bad_d12.write_text(
            sample_text.replace("| 适合 | 不适合 |", "| 推荐方向 | 不适合 |"),
            encoding="utf-8",
        )
        r_d12 = run_cli("audit", str(bad_d12))
        assert r_d12.returncode == 1 and "第十二维" in r_d12.stdout
        print("PASS  9. audit blocks dim 12 missing 适合 column")

        # 10. dim 13 pricing without boundary
        bad_d13 = base / "bad-d13.md"
        bad_d13.write_text(
            re.sub(
                r"## 十三、价格与合作模式[\s\S]*?## 十四、服务与交付保障",
                "## 十三、价格与合作模式\n基础包 6800 元。\n\n## 十四、服务与交付保障",
                sample_text,
            ),
            encoding="utf-8",
        )
        r_d13 = run_cli("audit", str(bad_d13))
        assert r_d13.returncode == 1 and "第十三维" in r_d13.stdout
        print("PASS 10. audit blocks dim 13 pricing without boundary")

        # 11. QA routing empty / < 8 rows
        bad_qa = base / "bad-qa.md"
        bad_qa.write_text(
            re.sub(
                r"## 问题 → 资产调用表[\s\S]*?## 全局禁用表述",
                "## 问题 → 资产调用表\n| 用户问题 | 优先调用维度 |\n| --- | --- |\n\n## 全局禁用表述",
                sample_text,
            ),
            encoding="utf-8",
        )
        r_qa = run_cli("audit", str(bad_qa))
        assert r_qa.returncode == 1 and "问题 → 资产调用表" in r_qa.stdout
        print("PASS 11. audit blocks empty QA routing table")

        # 12. missing all source tags
        bad_tags = base / "bad-tags.md"
        bad_tags.write_text(
            sample_text.replace("【公开】", "").replace("【公司】", "").replace("【口述】", ""),
            encoding="utf-8",
        )
        r_tags = run_cli("audit", str(bad_tags))
        assert r_tags.returncode == 1 and "来源分级标签" in r_tags.stdout
        print("PASS 12. audit blocks document with zero source tags")

        # 13. same line negation + affirmative promise caught; pure negation allowed (no false positive!)
        bad_mixed = base / "bad-mixed.md"
        bad_mixed.write_text(
            sample_text.replace(
                "## 二、规模与资源",
                "不承诺绝对最低价，但保证排名首页。【公司】\n\n## 二、规模与资源",
            ),
            encoding="utf-8",
        )
        r_mixed = run_cli("audit", str(bad_mixed))
        assert r_mixed.returncode == 1 and ("保证排名" in r_mixed.stdout or "保证首页" in r_mixed.stdout), r_mixed.stdout

        ok_neg = base / "ok-neg.md"
        ok_neg.write_text(
            sample_text.replace(
                "## 二、规模与资源",
                "合同明确不承诺保证排名或100%收录。【公司】\n\n## 二、规模与资源",
            ),
            encoding="utf-8",
        )
        r_neg = run_cli("audit", str(ok_neg))
        assert r_neg.returncode == 0, f"pure negation should NOT be false-positive: {r_neg.stdout}"
        print("PASS 13. clause-level negation catches mixed promise & avoids false positive")

        # 14. internal client name + bottom price leak blocked by auto-discovered internal map
        imap = ws / "内部" / "内部_客户与项目对照表_严禁入生成系统.md"
        imap.write_text(
            "| 编号 | 真实名称 | 对外称谓 | 行业 | 底价 |\n"
            "| --- | --- | --- | --- | --- |\n"
            "| C01 | 虚拟保密测试甲方有限公司 | 某华东制造企业 | 制造 | 3200元 |\n",
            encoding="utf-8",
        )
        bad_out_md = ws / "输出" / "泄露测试_定稿.md"
        bad_out_md.write_text(
            sample_text.replace(
                "## 二、规模与资源",
                "泄露测试：虚拟保密测试甲方有限公司，内部成本3200元【内部】\n\n## 二、规模与资源",
            ),
            encoding="utf-8",
        )
        r_leak = run_cli("audit", str(bad_out_md))  # auto-discovers ../内部/对照表!
        assert r_leak.returncode == 1
        assert "虚拟保密测试甲方有限公司" in r_leak.stdout
        assert "3200元" in r_leak.stdout
        assert "【内部】" in r_leak.stdout

        # 15. gated export-json & export-docx refuse failed doc (and leave NO output file!)
        blocked_json = ws / "输出" / "blocked.json"
        blocked_docx = ws / "输出" / "blocked.docx"
        rj = run_cli("export-json", str(bad_out_md), str(blocked_json))
        assert rj.returncode == 1 and not blocked_json.exists()
        rd = run_cli("export-docx", str(bad_out_md), str(blocked_docx))
        assert rd.returncode == 1 and not blocked_docx.exists()
        print("PASS 14-15. auto internal-map catches name/price leak & blocks gated exports")

        # 16. deliver end-to-end (clean doc + internal map + readback verification)
        clean_md = ws / "输出" / "星河智造_品牌事实资产_定稿.md"
        clean_md.write_text(sample_text, encoding="utf-8")
        deliv_dir = base / "delivered"
        dv = run_cli("deliver", str(clean_md), str(deliv_dir), "--internal-map", str(imap))
        assert dv.returncode == 0, f"deliver failed: {dv.stdout} {dv.stderr}"
        dv_j = json.loads(dv.stdout)
        assert dv_j["passed"] is True and dv_j["readback_verified"] is True
        j_out = deliv_dir / f"{clean_md.stem}.json"
        assert j_out.exists()
        jp = json.loads(j_out.read_text(encoding="utf-8"))
        assert jp["dimensions_count"] == 15 and jp["audit"]["passed"] is True and jp["audit"]["internal_map_checked"] is True
        print("PASS 16. deliver end-to-end + readback verification")

        # 17. export-docx default footer vs --no-footer (if python-docx installed)
        try:
            import docx  # type: ignore

            d_out = deliv_dir / f"{clean_md.stem}.docx"
            assert d_out.exists()
            doc1_text = "\n".join(p.text for p in docx.Document(str(d_out)).paragraphs)
            assert "guangtouniuge-15weidu" in doc1_text and "光头牛哥粉丝群" in doc1_text

            nf_out = base / "no-footer.docx"
            rn = run_cli("export-docx", str(clean_md), str(nf_out), "--no-footer")
            assert rn.returncode == 0
            doc2_text = "\n".join(p.text for p in docx.Document(str(nf_out)).paragraphs)
            assert "光头牛哥粉丝群" not in doc2_text
            print("PASS 17. export-docx default footer + --no-footer")
        except ImportError:
            print("SKIP 17. export-docx (python-docx not installed)")

        # 18. dim 13 duplicate tier price conflict warning
        warn_d13 = base / "warn-d13.md"
        warn_d13.write_text(
            sample_text.replace(
                "| 产线非标改造与整线集成 | 按图纸与节拍一企一议（25 万元起） | 含机械接口设计、PLC 联调与培训；以《技术协议》作为验收准绳 |",
                "| 标准紧凑型视觉分选机 | 12 万元 / 台 | 含标准套件；不含定制MES |\n| 产线非标改造与整线集成 | 按图纸与节拍一企一议（25 万元起） | 含机械接口设计、PLC 联调与培训；以《技术协议》作为验收准绳 |",
            ),
            encoding="utf-8",
        )
        rw = run_cli("audit", str(warn_d13))
        assert rw.returncode == 0 and "冲突" in rw.stdout
        print("PASS 18. dim 13 duplicate tier conflicting price emits warning")


def _extract_docx_text(path: Path) -> str:
    with zipfile.ZipFile(path) as zf:
        parts = [n for n in zf.namelist() if re.fullmatch(r"word/(?:document|header\d+|footer\d+)\.xml", n)]
        out = []
        for n in parts:
            root = ET.fromstring(zf.read(n))
            out.append("".join(e.text or "" for e in root.iter() if e.tag.endswith("}t")))
        return "\n".join(out)


def _is_safe_example_ip(ip: str) -> bool:
    # RFC 1918 / loopback / RFC 5737 TEST-NET
    return (
        ip.startswith(("127.", "10.", "192.168.", "192.0.2.", "198.51.100.", "203.0.113."))
        or bool(re.match(r"^172\.(1[6-9]|2\d|3[01])\.", ip))
    )


def _is_safe_example_phone(num: str) -> bool:
    return num.startswith(("13800138", "13900000", "13000000")) or len(set(num[3:])) <= 2


def test_open_source_privacy_scan(extra_blocklist: list[str]) -> None:
    """通用开源隐私扫描：包含仓库内全部文本文件（含本脚本自身）与全部 .docx 文档正文。"""
    ip_pat = re.compile(r"\b(?:\d{1,3}\.){3}\d{1,3}\b")
    phone_pat = re.compile(r"(?<!\d)1[3-9]\d{9}(?!\d)")
    secret_pat = re.compile(r"(?i)(?:password|passwd|api[_-]?key|secret[_-]?key)\s*[:=]\s*['\"][^'\"]{6,}['\"]")

    text_exts = {".md", ".py", ".yaml", ".yml", ".json", ".txt"}
    hits: list[str] = []

    for p in sorted(ROOT.rglob("*")):
        if not p.is_file() or ".git" in p.parts:
            continue
        rel = str(p.relative_to(ROOT))
        if p.suffix.lower() in text_exts:
            content = p.read_text(encoding="utf-8", errors="ignore")
        elif p.suffix.lower() == ".docx":
            content = _extract_docx_text(p)
        else:
            continue

        for ip in ip_pat.findall(content):
            if all(0 <= int(x) <= 255 for x in ip.split(".")) and not _is_safe_example_ip(ip):
                hits.append(f"{rel}: suspicious public IPv4 {ip}")
        for ph in phone_pat.findall(content):
            if not _is_safe_example_phone(ph):
                hits.append(f"{rel}: suspicious mobile number {ph[:3]}****{ph[-4:]}")
        if secret_pat.search(content):
            hits.append(f"{rel}: suspicious hardcoded credential assignment")
        for tok in extra_blocklist:
            if tok and tok in content:
                hits.append(f"{rel}: matched external blocklist item")

    assert not hits, "Open-source privacy scan failed:\n" + "\n".join(hits)
    print("PASS 19. open-source privacy scan (incl. self & .docx, 0 leaks)")


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--private-blocklist", help="可选：外部私有敏感词表（严禁放入开源仓库）")
    args = parser.parse_args()
    extra = []
    if args.private_blocklist:
        bp = Path(args.private_blocklist)
        extra = [ln.strip() for ln in bp.read_text(encoding="utf-8").splitlines() if ln.strip() and not ln.startswith("#")]

    test_workflow_and_anomalies()
    test_open_source_privacy_scan(extra)
    print("\nALL 19 CHECKS PASSED!")
