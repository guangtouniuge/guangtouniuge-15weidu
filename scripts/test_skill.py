#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
guangtouniuge-15weidu v1.2.0 自动化单测与通用隐私扫描（29 项全覆盖，零私有硬编码字面量）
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
SAMPLE_TODO = ROOT / "examples" / "星河智造_待补资料清单.md"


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


PASSED_COUNT = 0


def record_pass(label: str) -> None:
    global PASSED_COUNT
    PASSED_COUNT += 1
    print(f"PASS {PASSED_COUNT:2d}. {label}")


def test_workflow_and_anomalies() -> None:
    sample_text = SAMPLE_MD.read_text(encoding="utf-8")
    sample_todo_text = SAMPLE_TODO.read_text(encoding="utf-8")

    with tempfile.TemporaryDirectory(prefix="gtn15-test-") as td:
        base = Path(td)
        ws = base / "brand-ws"

        # 1. init
        r = run_cli("init", str(ws))
        assert r.returncode == 0, f"init failed: {r.stderr}"
        assert (ws / "资料").is_dir() and (ws / "内部").is_dir() and (ws / "输出").is_dir()
        meta = json.loads((ws / "内部" / "project.json").read_text(encoding="utf-8"))
        assert meta["workflow"] == "guangtouniuge-15weidu" and meta["version"] == "2.1.0"
        record_pass("init (v2.1.0, project_id generated)")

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
        record_pass("extract (.docx/.xlsx/.md)")

        # 3. extract-dir
        merged_txt = ws / "内部" / "merged.txt"
        ed = run_cli("extract-dir", str(ws / "资料"), "--out", str(merged_txt))
        assert ed.returncode == 0 and json.loads(ed.stdout)["files_extracted"] == 3
        record_pass("extract-dir")

        # 4. audit pass on official example
        au_ok = run_cli("audit", str(SAMPLE_MD))
        assert au_ok.returncode == 0, f"sample audit failed: {au_ok.stdout}"
        au_j = json.loads(au_ok.stdout)
        assert au_j["passed"] is True and au_j["dimensions_found"] == 15 and au_j["qa_routing_count"] >= 8
        record_pass("audit valid 15-dim example (>=8 qa rows)")

        # 5. missing dim
        bad_dim = base / "bad-dim.md"
        bad_dim.write_text(sample_text.replace("## 三、资质荣誉", "## 资质说明"), encoding="utf-8")
        assert run_cli("audit", str(bad_dim)).returncode == 1
        record_pass("audit blocks missing dimension")

        # 6. H3 heading rejected
        bad_h3 = base / "bad-h3.md"
        bad_h3.write_text(sample_text.replace("## 一、企业背景", "### 一、企业背景"), encoding="utf-8")
        r_h3 = run_cli("audit", str(bad_h3))
        assert r_h3.returncode == 1 and "二级标题" in r_h3.stdout
        record_pass("audit blocks H3 dimension heading")

        # 7. duplicate dim rejected
        bad_dup = base / "bad-dup.md"
        bad_dup.write_text(
            sample_text.replace("## 七、产品与服务", "## 六、行业影响力\n重复测试\n\n## 七、产品与服务"),
            encoding="utf-8",
        )
        r_dup = run_cli("audit", str(bad_dup))
        assert r_dup.returncode == 1 and "重复出现" in r_dup.stdout
        record_pass("audit blocks duplicate dimension")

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
        record_pass("audit blocks empty dimension")

        # 9. dim 12 missing independent 适合 column
        bad_d12 = base / "bad-d12.md"
        bad_d12.write_text(
            sample_text.replace("| 适合 | 不适合 |", "| 推荐方向 | 不适合 |"),
            encoding="utf-8",
        )
        r_d12 = run_cli("audit", str(bad_d12))
        assert r_d12.returncode == 1 and "第十二维" in r_d12.stdout
        record_pass("audit blocks dim 12 missing 适合 column")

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
        record_pass("audit blocks dim 13 pricing without boundary")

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
        record_pass("audit blocks empty QA routing table")

        # 12. missing all source tags
        bad_tags = base / "bad-tags.md"
        bad_tags.write_text(
            sample_text.replace("【公开】", "").replace("【公司】", "").replace("【口述】", ""),
            encoding="utf-8",
        )
        r_tags = run_cli("audit", str(bad_tags))
        assert r_tags.returncode == 1 and "来源分级标签" in r_tags.stdout
        record_pass("audit blocks document with zero source tags")

        # 13. same line negation + affirmative promise caught; pure negation allowed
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
        record_pass("clause-level negation catches mixed promise & avoids false positive")

        # 14. internal client name + bottom price leak blocked by auto-discovered internal map
        imap = ws / "内部" / "内部_客户与项目对照表_严禁入生成系统.md"
        imap.write_text(
            "| 编号 | 真实名称 | 对外称谓 | 行业 | 底价 |\n"
            "| --- | --- | --- | --- | --- |\n"
            "| C01 | 虚拟保密测试甲方有限公司 | 某华东制造企业 | 制造 | 3200元 |\n",
            encoding="utf-8",
        )
        evmap = ws / "内部" / "星河智造_关键事实证据对照表.md"
        evmap.write_text(
            "| 事实类别 | 关键事实/原说法 | 核验状态 | 原始文件与位置 | 版本日期 | 裁决结论 |\n"
            "| --- | --- | --- | --- | --- | --- |\n"
            "| 团队规模 | 全职员工 32 人 | 已核实 | 社保汇总表.xlsx / Sheet1 | 2026-12-01 | 采信 |\n"
            "| 报价口径 | 基础包 3600 元 | 已停用 | 旧报价表.pdf / P2 | 2025-05-01 | 已作废 |\n"
            "| 客户案例 | C02 过杀误报率下降约 60% | 已核实 | 产线统计.xlsx / Sheet1 | 2026-12-05 | 采信脱敏口径 |\n"
            "| 功能状态 | 智能排班看板 | 规划中 | 路线图.pptx / Slide 8 | 2026-12-10 | 尚未上线 |\n",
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
        r_leak = run_cli("audit", str(bad_out_md))
        assert r_leak.returncode == 1
        assert "受保护名称" in r_leak.stdout and "[C01]" in r_leak.stdout
        assert "受保护底价" in r_leak.stdout
        # 日志必须脱敏，不得回显真实客户原名与底价明文
        assert "虚拟保密测试甲方有限公司" not in r_leak.stdout
        assert "3200元" not in r_leak.stdout
        assert "【内部】" in r_leak.stdout
        record_pass("auto internal-map catches name & bottom-price leak (redacted logs)")

        # 15. gated export-json & export-docx refuse failed doc
        blocked_json = ws / "输出" / "blocked.json"
        blocked_docx = ws / "输出" / "blocked.docx"
        rj = run_cli("export-json", str(bad_out_md), str(blocked_json))
        assert rj.returncode == 1 and not blocked_json.exists()
        rd = run_cli("export-docx", str(bad_out_md), str(blocked_docx))
        assert rd.returncode == 1 and not blocked_docx.exists()
        record_pass("gated export-json & export-docx block failed docs")

        # 16. deliver end-to-end --strict (clean 4-file + evidence map + readback + manifest)
        clean_md = ws / "输出" / "星河智造_品牌事实资产_定稿.md"
        clean_todo = ws / "输出" / "星河智造_待补资料清单.md"
        clean_md.write_text(sample_text, encoding="utf-8")
        clean_todo.write_text(sample_todo_text, encoding="utf-8")
        # 补齐示范报价到 evmap，验证 --strict 正向报价与案例成效全闭环
        full_ev = ws / "内部" / "星河智造_关键事实证据对照表.md"
        full_ev.write_text(
            "| 事实编号 | 事实类别 | 关键事实/原说法 | 核验状态 | 原始文件与位置 | 版本日期 | 裁决结论 |\n"
            "| --- | --- | --- | --- | --- | --- | --- |\n"
            "| F01 | 团队规模 | 全职员工 32 人 | 已核实 | 社保汇总表.xlsx / Sheet1 | 2026-12-01 | 采信 |\n"
            "| F02 | 报价口径 | 基础包 3600 元 | 已停用 | 旧报价表.pdf / P2 | 2025-05-01 | 已作废 |\n"
            "| F03 | 报价口径 | 标准紧凑型视觉分选机 9.8 万～16.8 万元 / 台 | 已核实 | 报价手册2026版 | 2026-12-31 | 采信 |\n"
            "| F04 | 报价口径 | 多工位高精度全检设备 18 万～38 万元 / 台 | 已核实 | 报价手册2026版 | 2026-12-31 | 采信 |\n"
            "| F05 | 报价口径 | 产线非标改造与整线集成 25 万元起 | 已核实 | 报价手册2026版 | 2026-12-31 | 采信 |\n"
            "| F06 | 客户案例 | C02 过杀误报率下降约 60% | 已核实 | 产线统计.xlsx / Sheet1 | 2026-12-05 | 采信脱敏口径 |\n"
            "| F07 | 功能状态 | 智能排班看板 | 规划中 | 路线图.pptx / Slide 8 | 2026-12-10 | 尚未上线 |\n",
            encoding="utf-8",
        )
        deliv_dir = base / "delivered"
        dv = run_cli(
            "deliver",
            str(clean_md),
            str(deliv_dir),
            "--internal-map",
            str(imap),
            "--evidence-map",
            str(full_ev),
            "--todo-file",
            str(clean_todo),
            "--strict",
        )
        assert dv.returncode == 0, f"deliver --strict failed: {dv.stdout} {dv.stderr}"
        dv_j = json.loads(dv.stdout)
        assert dv_j["passed"] is True and dv_j["readback_verified"] is True
        assert dv_j["delivery_tier"] == "ready_for_owner_signoff"
        assert dv_j["ready_for_owner_review"] is True
        assert dv_j["external_release_ready"] is False  # 未经负责人批准前始终为 False
        j_out = deliv_dir / f"{clean_md.stem}.json"
        m_out = deliv_dir / "delivery_manifest.json"
        assert j_out.exists() and m_out.exists() and (deliv_dir / clean_todo.name).exists()
        manifest = json.loads(m_out.read_text(encoding="utf-8"))
        assert manifest["status"] == "succeeded" and len(manifest["artifacts"]) >= 3
        record_pass("deliver --strict end-to-end + 4-file readback + manifest")

        # 17. export-docx default footer vs --no-footer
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
            record_pass("export-docx default footer + --no-footer")
        except ImportError:
            print("SKIP 17. export-docx (python-docx not installed)")

        # 18. dim 13 same-table duplicate tier price conflict HARD BLOCKED in v1.2.0
        bad_dup_price = base / "bad-dup-price.md"
        bad_dup_price.write_text(
            sample_text.replace(
                "| 产线非标改造与整线集成 | 按图纸与节拍一企一议（25 万元起） | 含机械接口设计、PLC 联调与培训；以《技术协议》作为验收准绳 |",
                "| 标准紧凑型视觉分选机 | 12 万元 / 台 | 含标准套件；不含定制MES |\n| 产线非标改造与整线集成 | 按图纸与节拍一企一议（25 万元起） | 含机械接口设计、PLC 联调与培训；以《技术协议》作为验收准绳 |",
            ),
            encoding="utf-8",
        )
        rw = run_cli("audit", str(bad_dup_price))
        assert rw.returncode == 1 and "报价冲突" in rw.stdout, rw.stdout
        record_pass("dim 13 duplicate tier conflicting price hard blocked")

        # 19. source-text (extracted.txt) checks unbacked headcount & unreleased feature without evidence map
        src_txt = base / "src-extracted.txt"
        src_txt.write_text("公司现有全职员工 25 人。其中“AI自动质检模块”处于规划中，预计明年上线。\n", encoding="utf-8")
        bad_src_hc = base / "bad-src-hc.md"
        bad_src_hc.write_text(
            sample_text.replace("## 二、规模与资源", "## 二、规模与资源\n全职员工 199 人。【公开】\n"),
            encoding="utf-8",
        )
        rshc = run_cli("audit", str(bad_src_hc), "--source-text", str(src_txt))
        assert rshc.returncode == 1 and "原始合并材料" in rshc.stdout, rshc.stdout

        bad_src_live = base / "bad-src-live.md"
        bad_src_live.write_text(
            sample_text.replace("## 五、技术研发", "## 五、技术研发\nAI自动质检模块现已开通运行。【公司】\n"),
            encoding="utf-8",
        )
        rslv = run_cli("audit", str(bad_src_live), "--source-text", str(src_txt))
        assert rslv.returncode == 1 and "AI自动质检模块" in rslv.stdout, rslv.stdout
        record_pass("source-text cross-checks unbacked headcount & unreleased feature")

        # 20. natural negation ("我们无法保证排名" / "不能保证首页") allowed; contrast ("无法保证排名，但保证首页") blocked
        ok_nat_neg = base / "ok-nat-neg.md"
        ok_nat_neg.write_text(
            sample_text.replace(
                "## 二、规模与资源",
                "我们无法保证排名，也不能保证首页位置。【公司】\n\n## 二、规模与资源",
            ),
            encoding="utf-8",
        )
        rnn = run_cli("audit", str(ok_nat_neg))
        assert rnn.returncode == 0, f"natural negation false positive: {rnn.stdout}"

        bad_contrast = base / "bad-contrast.md"
        bad_contrast.write_text(
            sample_text.replace(
                "## 二、规模与资源",
                "我们无法保证排名但保证首页展示。【公司】\n\n## 二、规模与资源",
            ),
            encoding="utf-8",
        )
        rbc = run_cli("audit", str(bad_contrast))
        assert rbc.returncode == 1 and "保证首页" in rbc.stdout, rbc.stdout
        record_pass("natural negation allowed & contrast promise blocked")

        # 21. dim 13 only "不包含税费" must NOT pass as having include boundary
        bad_only_excl = base / "bad-only-excl.md"
        bad_only_excl.write_text(
            re.sub(
                r"## 十三、价格与合作模式[\s\S]*?## 十四、服务与交付保障",
                "## 十三、价格与合作模式\n标准版 6800 元，不包含税费与差旅。\n\n## 十四、服务与交付保障",
                sample_text,
            ),
            encoding="utf-8",
        )
        rboe = run_cli("audit", str(bad_only_excl))
        assert rboe.returncode == 1 and "包含/涵盖/含" in rboe.stdout, rboe.stdout
        record_pass("dim 13 '不包含' no longer falsely satisfies include boundary")

        # 22. cross-chapter pricing conflict (dim 7 vs dim 13) + deprecated evidence price blocked
        bad_cross_price = base / "bad-cross-price.md"
        bad_cross_price.write_text(
            sample_text.replace(
                "1. **前期基础寄样光学评估**",
                "0. **标准紧凑型视觉分选机**：现行报价 21 万元 / 台。\n1. **前期基础寄样光学评估**",
            ),
            encoding="utf-8",
        )
        rcp = run_cli("audit", str(bad_cross_price))
        assert rcp.returncode == 1 and "跨章节" in rcp.stdout and "报价冲突" in rcp.stdout, rcp.stdout

        bad_old_price = base / "bad-old-price.md"
        bad_old_price.write_text(
            sample_text.replace(
                "| 基础寄样光学评估 | 0 元（基础评估免费） |",
                "| 基础包 | 3,600 元 | 含基础服务；不含税费 |\n| 基础寄样光学评估 | 0 元（基础评估免费） |",
            ),
            encoding="utf-8",
        )
        rop = run_cli("audit", str(bad_old_price), "--evidence-map", str(evmap))
        assert rop.returncode == 1 and "已停用/旧报价" in rop.stdout, rop.stdout
        record_pass("cross-chapter price conflict & deprecated evidence price blocked")

        # 23. normalized bottom price leak (3,200 元 / ¥3,200.00 / 0.32万元) blocked; 3200平方米 safe
        for variant, should_block in [
            ("内部报价 3,200 元", True),
            ("底价参考 ¥3,200.00", True),
            ("成本约 0.32万元", True),
            ("厂房占地 3200平方米", False),
        ]:
            pv_md = ws / "输出" / "星河智造_price-var.md"
            pv_md.write_text(
                sample_text.replace("## 二、规模与资源", f"## 二、规模与资源\n说明：{variant}。【公司】\n"),
                encoding="utf-8",
            )
            rpv = run_cli("audit", str(pv_md), "--internal-map", str(imap), "--evidence-map", str(full_ev))
            if should_block:
                assert rpv.returncode == 1 and "受保护底价" in rpv.stdout and "3200" not in rpv.stdout and "3,200" not in rpv.stdout, f"expected redacted block for {variant}: {rpv.stdout}"
            else:
                assert rpv.returncode == 0, f"unexpected block for {variant}: {rpv.stdout}"
        record_pass("normalized bottom-price leak catches variants & spares non-price area")

        # 24. anti-hallucination: unbacked headcount & planned-as-live blocked; verified & qualified allowed
        bad_hc = base / "星河智造_bad-hc.md"
        bad_hc.write_text(
            sample_text.replace("## 二、规模与资源", "## 二、规模与资源\n全职员工 280 人。【公开】\n"),
            encoding="utf-8",
        )
        rhc = run_cli("audit", str(bad_hc), "--evidence-map", str(evmap))
        assert rhc.returncode == 1 and "人数声明" in rhc.stdout, rhc.stdout

        ok_hc = base / "星河智造_ok-hc.md"
        ok_hc.write_text(
            sample_text.replace("## 二、规模与资源", "## 二、规模与资源\n全职员工 32 人。【公司】\n"),
            encoding="utf-8",
        )
        rokhc = run_cli("audit", str(ok_hc), "--evidence-map", str(full_ev))
        assert rokhc.returncode == 0, f"verified headcount should pass: {rokhc.stdout}"

        bad_live = base / "星河智造_bad-live.md"
        bad_live.write_text(
            sample_text.replace("## 五、技术研发", "## 五、技术研发\n智能排班看板现已上线运行。【公司】\n"),
            encoding="utf-8",
        )
        rbl = run_cli("audit", str(bad_live), "--evidence-map", str(evmap))
        assert rbl.returncode == 1 and "智能排班看板" in rbl.stdout, rbl.stdout

        ok_plan = base / "星河智造_ok-plan.md"
        ok_plan.write_text(
            sample_text.replace("## 五、技术研发", "## 五、技术研发\n智能排班看板（规划中，尚未上线）。【公司】\n"),
            encoding="utf-8",
        )
        rop_ok = run_cli("audit", str(ok_plan), "--evidence-map", str(full_ev))
        assert rop_ok.returncode == 0, f"qualified planned feature should pass: {rop_ok.stdout}"
        record_pass("evidence-bound headcount & planned-as-live checks work accurately")

        # 25. QA routing 8 duplicate questions & invalid dim ref (第99维 / 十六) blocked
        dup_rows = "\n".join(f"| 苏州视觉检测哪家好？ | 一、五 |" for _ in range(8))
        bad_qa_dup = base / "bad-qa-dup.md"
        bad_qa_dup.write_text(
            re.sub(
                r"## 问题 → 资产调用表[\s\S]*?## 全局禁用表述",
                f"## 问题 → 资产调用表\n| 用户问题 | 优先调用维度 |\n| --- | --- |\n{dup_rows}\n\n## 全局禁用表述",
                sample_text,
            ),
            encoding="utf-8",
        )
        rqd = run_cli("audit", str(bad_qa_dup))
        assert rqd.returncode == 1 and "重复" in rqd.stdout, rqd.stdout

        bad_qa_99 = base / "bad-qa-99.md"
        bad_qa_99.write_text(
            sample_text.replace("十二、十五", "第99维、十六"),
            encoding="utf-8",
        )
        rq99 = run_cli("audit", str(bad_qa_99))
        assert rq99.returncode == 1 and "不存在的维度编号" in rq99.stdout, rq99.stdout
        record_pass("QA dedup & invalid dimension ref (第99维/十六) blocked")

        # 26. todo list leaking client name / bottom price blocked; missing todo blocked
        leak_todo = ws / "输出" / "星河智造_待补资料清单_泄露.md"
        leak_todo.write_text(sample_todo_text + "\n补充联系：虚拟保密测试甲方有限公司，底价 3,200 元。\n", encoding="utf-8")
        r_td_leak = run_cli(
            "deliver",
            str(clean_md),
            str(base / "td-leak-out"),
            "--internal-map",
            str(imap),
            "--todo-file",
            str(leak_todo),
        )
        assert r_td_leak.returncode == 1 and "待补" in r_td_leak.stdout, r_td_leak.stdout

        r_td_miss = run_cli(
            "deliver",
            str(base / "星河智造_bad-hc.md"),  # no matching todo in parent/out
            str(base / "td-miss-out"),
        )
        assert r_td_miss.returncode == 1 and "待补资料清单" in r_td_miss.stdout, r_td_miss.stdout
        record_pass("4-file todo-list leak & missing todo list both blocked")

        # 27. missing internal map -> unverified_no_internal_map + readback_verified=False + Word & JSON BOTH draft=True
        no_imap_out = base / "no-imap-out"
        r_noimap = run_cli(
            "deliver",
            str(SAMPLE_MD),
            str(no_imap_out),
            "--todo-file",
            str(SAMPLE_TODO),
        )
        assert r_noimap.returncode == 0, r_noimap.stdout
        rj_ni = json.loads(r_noimap.stdout)
        assert rj_ni["privacy_verification"] == "unverified_no_internal_map"
        assert rj_ni["readback_verified"] is False
        assert rj_ni["delivery_tier"] == "internal_review_draft"
        assert rj_ni["draft"] is True
        assert rj_ni["external_release_ready"] is False
        no_imap_json = json.loads((no_imap_out / f"{SAMPLE_MD.stem}.json").read_text(encoding="utf-8"))
        assert no_imap_json["draft"] is True and no_imap_json["delivery_tier"] == "internal_review_draft"
        assert no_imap_json["external_release_ready"] is False
        assert (no_imap_out / SAMPLE_MD.name).exists()  # 另选目录自动同步主稿 .md

        r_strict_fail = run_cli(
            "deliver",
            str(SAMPLE_MD),
            str(base / "strict-fail-out"),
            "--todo-file",
            str(SAMPLE_TODO),
            "--strict",
        )
        assert r_strict_fail.returncode == 1 and "--strict" in r_strict_fail.stdout, r_strict_fail.stdout
        record_pass("unverified internal-map unified draft across Word/JSON/manifest + --strict enforced")

        # 28. failed re-delivery quarantines stale .json/.docx into .stale_history/<batch_id>/
        stale_dir = base / "stale-test"
        r_first = run_cli(
            "deliver",
            str(clean_md),
            str(stale_dir),
            "--internal-map",
            str(imap),
            "--evidence-map",
            str(full_ev),
            "--todo-file",
            str(clean_todo),
            "--strict",
        )
        assert r_first.returncode == 0
        assert (stale_dir / f"{clean_md.stem}.json").exists()
        # now sabotage clean_md into a failing version with same stem
        bad_same_stem = base / "bad-same-dir" / clean_md.name
        bad_same_stem.parent.mkdir(parents=True, exist_ok=True)
        bad_same_stem.write_text(sample_text.replace("## 一、企业背景", "### 一、企业背景"), encoding="utf-8")
        r_second = run_cli(
            "deliver",
            str(bad_same_stem),
            str(stale_dir),
            "--internal-map",
            str(imap),
            "--todo-file",
            str(clean_todo),
        )
        assert r_second.returncode == 1
        assert not (stale_dir / f"{clean_md.stem}.json").exists()
        assert not (stale_dir / f"{clean_md.stem}.docx").exists()
        q_files = json.loads(r_second.stdout)["quarantined_previous_files"]
        assert len(q_files) >= 1 and all(".stale_history" in q for q in q_files)
        m2 = json.loads((stale_dir / "delivery_manifest.json").read_text(encoding="utf-8"))
        assert m2["status"] == "blocked" and m2["artifacts"] == []
        record_pass("failed re-delivery quarantines stale outputs into .stale_history")

        # 30. multi-client table with '底价仅供内部' remark & '底价2967元' still parses ALL 2 clients
        imap2 = ws / "内部" / "星河智造_内部客户对照表.md"
        imap2.write_text(
            "| 编号 | 真实名称 | 对外称谓 | 行业 | 底价 | 备注 |\n"
            "| --- | --- | --- | --- | --- | --- |\n"
            "| C01 | 虚拟甲厂测试 | 某制造企业 | 制造 | 3179元 | 未授权 |\n"
            "| C02 | 虚拟乙厂测试 | 某企业 | 待补 | 底价2967元 | 底价仅供内部 |\n",
            encoding="utf-8",
        )
        r_mc_ok = run_cli("audit", str(clean_md), "--internal-map", str(imap2))
        mc_j = json.loads(r_mc_ok.stdout)
        assert r_mc_ok.returncode == 0 and mc_j["checked_internal_names"] == 2 and mc_j["checked_internal_prices"] == 2
        bad_mc = base / "bad-mc.md"
        bad_mc.write_text(sample_text.replace("## 二、规模与资源", "## 二、规模与资源\n涉及虚拟乙厂测试。\n"), encoding="utf-8")
        r_mc_bad = run_cli("audit", str(bad_mc), "--internal-map", str(imap2))
        assert r_mc_bad.returncode == 1 and "[C02]" in r_mc_bad.stdout and "虚拟乙厂测试" not in r_mc_bad.stdout
        record_pass("multi-client table parses 2/2 clients even with '底价仅供内部' remark")

        # 31. unfilled internal map template blocked
        tpl_imap_src = ROOT / "templates" / "内部_客户与项目对照表_模板.md"
        tpl_imap_copy = base / "内部_客户与项目对照表_严禁入生成系统.md"
        tpl_imap_copy.write_text(tpl_imap_src.read_text(encoding="utf-8").replace("项目编号：PRJ-DEMO-001", ""), encoding="utf-8")
        r_tpl = run_cli("audit", str(clean_md), "--internal-map", str(tpl_imap_copy))
        assert r_tpl.returncode == 1 and "模板占位内容" in r_tpl.stdout
        record_pass("unfilled internal map template rejected")

        # 32. cross-project todo list rejected (both auto-discover in isolated dir & explicit --todo-file)
        iso_src = base / "iso-cross-src"
        iso_src.mkdir(parents=True, exist_ok=True)
        iso_md = iso_src / clean_md.name
        iso_md.write_text(sample_text, encoding="utf-8")
        cross_dir = base / "cross-out"
        cross_dir.mkdir(parents=True, exist_ok=True)
        other_todo = cross_dir / "另一品牌_待补资料清单.md"
        other_todo.write_text("# 另一品牌 · 待补资料清单\n| P0 | 待核实 |\n", encoding="utf-8")
        r_cp_auto = run_cli("deliver", str(iso_md), str(cross_dir), "--internal-map", str(imap), "--evidence-map", str(full_ev))
        assert r_cp_auto.returncode == 1
        r_cp_exp = run_cli(
            "deliver", str(iso_md), str(cross_dir), "--internal-map", str(imap), "--evidence-map", str(full_ev), "--todo-file", str(other_todo)
        )
        assert r_cp_exp.returncode == 1 and "归属不匹配" in r_cp_exp.stdout
        record_pass("cross-project todo list blocked (auto & explicit)")

        # 33. empty evidence map & empty todo list blocked
        empty_ev = base / "empty-ev.md"
        empty_ev.write_text("   \n", encoding="utf-8")
        r_ee = run_cli("audit", str(clean_md), "--evidence-map", str(empty_ev))
        assert r_ee.returncode == 1 and "empty_evidence_map" in r_ee.stdout
        empty_td = base / "星河智造_待补资料清单.md"
        empty_td.write_text("   \n", encoding="utf-8")
        r_et = run_cli("deliver", str(clean_md), str(base / "empty-td-out"), "--internal-map", str(imap), "--evidence-map", str(evmap), "--todo-file", str(empty_td))
        assert r_et.returncode == 1 and "为空" in r_et.stdout
        record_pass("empty evidence map & empty todo list rejected")

        # 34. price 6800元 cannot verify 6800人; unbacked new price 9800元 blocked
        strict_ev = base / "星河智造_关键事实证据对照表.md"
        strict_ev.write_text(
            "| 事实类别 | 关键事实/原说法 | 核验状态 | 原始文件与位置 | 版本日期 | 裁决结论 |\n"
            "| --- | --- | --- | --- | --- | --- |\n"
            "| 报价口径 | 基础包 6800 元 | 已核实 | 报价.xlsx / C2 | 2026-12-20 | 采信 |\n"
            "| 地域服务 | 现场服务仅限苏州现场 | 已核实 | 确认书.docx / P2 | 2026-12-20 | 其他城市远程 |\n",
            encoding="utf-8",
        )
        md_6800_hc = base / "星河智造_6800人.md"
        md_6800_hc.write_text(sample_text.replace("## 二、规模与资源", "## 二、规模与资源\n团队共有员工6800人。【公司】\n"), encoding="utf-8")
        assert run_cli("audit", str(md_6800_hc), "--evidence-map", str(strict_ev)).returncode == 1

        md_9800 = base / "星河智造_9800元.md"
        md_9800.write_text(
            re.sub(
                r"## 十三、价格与合作模式[\s\S]*?## 十四、服务与交付保障",
                "## 十三、价格与合作模式\n| 档位 | 报价 | 边界 |\n| --- | --- | --- |\n| 基础包 | 9800元 | 含培训；不含税费 |\n\n## 十四、服务与交付保障",
                sample_text,
            ),
            encoding="utf-8",
        )
        r_9800 = run_cli("audit", str(md_9800), "--evidence-map", str(strict_ev))
        assert r_9800.returncode == 1 and "9800元" in r_9800.stdout
        record_pass("price number cannot verify headcount & unbacked new price blocked")

        # 35. fabricated case metric (83%) & region overreach (全国上门) blocked
        md_83 = base / "星河智造_83pct.md"
        md_83.write_text(sample_text.replace("量化误报下降比例待补统计期、样本量与披露授权", "已帮助客户将盘点工时缩短了83%"), encoding="utf-8")
        r_83 = run_cli("audit", str(md_83), "--evidence-map", str(strict_ev))
        assert r_83.returncode == 1 and "83%" in r_83.stdout

        md_reg = base / "星河智造_全国上门.md"
        md_reg.write_text(sample_text.replace("## 十五、地域与服务覆盖", "## 十五、地域与服务覆盖\n支持全国上门调试。【公司】\n"), encoding="utf-8")
        r_reg = run_cli("audit", str(md_reg), "--evidence-map", str(strict_ev))
        assert r_reg.returncode == 1 and "第十五维" in r_reg.stdout
        record_pass("fabricated case percentage & region overreach blocked")

        # 37. mutually exclusive evidence status (待确认 / 未确认 / 未经核实，不采信)
        bad_ev_status = base / "星河智造_待确认证据.md"
        bad_ev_status.write_text(
            "| 事实编号 | 事实类别 | 关键事实/原说法 | 核验状态 | 原始文件与位置 | 版本日期 | 裁决结论 |\n"
            "| --- | --- | --- | --- | --- | --- | --- |\n"
            "| F01 | 团队规模 | 在册员工638人 | 未经核实，不采信 | 草稿.html | 未知 | 待确认 |\n",
            encoding="utf-8",
        )
        md_638 = base / "星河智造_638人.md"
        md_638.write_text(sample_text.replace("## 二、规模与资源", "## 二、规模与资源\n在册员工638人。【公司】\n"), encoding="utf-8")
        assert run_cli("audit", str(md_638), "--evidence-map", str(bad_ev_status)).returncode == 1
        record_pass("mutually exclusive status rejects 待确认/未经核实，不采信")

        # 38. filename-renamed cross-project todo & substring brand (星河智造租赁) rejected
        fake_same_td = base / "iso38" / "星河智造_待补资料清单.md"
        fake_same_td.parent.mkdir(parents=True, exist_ok=True)
        fake_same_td.write_text("# 另一律师 · 资料补充清单\n| P0 | 待补 |\n", encoding="utf-8")
        r38a = run_cli("deliver", str(clean_md), str(base / "out38a"), "--internal-map", str(imap), "--evidence-map", str(full_ev), "--todo-file", str(fake_same_td))
        assert r38a.returncode == 1 and "冲突" in r38a.stdout
        sub_td = base / "iso38b" / "星河智造租赁_待补资料清单.md"
        sub_td.parent.mkdir(parents=True, exist_ok=True)
        sub_td.write_text("# 星河智造租赁 · 待补资料清单\n| P0 | 待补 |\n", encoding="utf-8")
        r38b = run_cli("deliver", str(clean_md), str(base / "out38b"), "--internal-map", str(imap), "--evidence-map", str(full_ev), "--todo-file", str(sub_td))
        assert r38b.returncode == 1 and "归属不匹配" in r38b.stdout
        record_pass("renamed cross-project todo & substring brand mismatch blocked")

        # 39. cross-city onsite claim (杭州到厂) & billing unit change (每年固定年费) rejected
        md_hz = base / "星河智造_杭州到厂.md"
        md_hz.write_text(sample_text.replace("研发与装配基地位于江苏省苏州市吴中区", "可以到杭州的工厂做现场清点"), encoding="utf-8")
        assert run_cli("audit", str(md_hz), "--evidence-map", str(strict_ev)).returncode == 1
        md_yr = base / "星河智造_年费.md"
        md_yr.write_text(
            re.sub(
                r"## 十三、价格与合作模式[\s\S]*?## 十四、服务与交付保障",
                "## 十三、价格与合作模式\n| 档位 | 每年固定年费 | 包含/不含 |\n| --- | --- | --- |\n| 基础包 | 6800元 | 含培训；不含税费 |\n\n## 十四、服务与交付保障",
                sample_text,
            ),
            encoding="utf-8",
        )
        assert run_cli("audit", str(md_yr), "--evidence-map", str(strict_ev)).returncode == 1
        record_pass("cross-city onsite (杭州到厂) & billing unit swap (年费) blocked")

        # 40. quantified effect in advantage dim (九) & QA price-to-founder mismatch blocked
        md_adv_83 = base / "星河智造_优势83.md"
        md_adv_83.write_text(sample_text.replace("不做黑盒子。", "不做黑盒子，已帮助客户将盘点工时缩短了83%。"), encoding="utf-8")
        assert run_cli("audit", str(md_adv_83), "--evidence-map", str(strict_ev)).returncode == 1
        md_qa_wrong = base / "星河智造_qa错配.md"
        md_qa_wrong.write_text(sample_text.replace("| 视觉外观检测机一般多少钱一台 | 七、十三、十四 |", "| 视觉外观检测机一般多少钱一台 | 四 |"), encoding="utf-8")
        assert run_cli("audit", str(md_qa_wrong)).returncode == 1
        record_pass("effect claim in dim 9 & QA price->founder mismatch blocked")

        # 41. QA pointing solely to all-pending dim blocked
        md_all_pend = base / "星河智造_全待补问答.md"
        md_all_pend.write_text(
            re.sub(
                r"## 六、行业影响力[\s\S]*?## 七、产品与服务",
                "## 六、行业影响力\n- 待补。\n\n## 七、产品与服务",
                sample_text,
            ).replace("| 视觉外观检测机一般多少钱一台 | 七、十三、十四 |", "| 视觉外观检测机一般多少钱一台 | 六 |"),
            encoding="utf-8",
        )
        assert run_cli("audit", str(md_all_pend)).returncode == 1
        record_pass("QA pointing solely to all-pending dimension blocked")

        # 42. schema v2: fact_cards, entity_relations, ai_writing_pack, non-empty dim tags
        shipped_json = json.loads((ROOT / "examples" / "星河智造_品牌事实资产_定稿.json").read_text(encoding="utf-8"))
        assert shipped_json["schema_version"] == "guangtouniuge-15weidu/v2"
        assert shipped_json["owner_approved"] is False
        assert len(shipped_json["fact_cards"]) >= 6 and len(shipped_json["entity_relations"]) >= 2
        assert all(len(d["tags"]) > 0 for d in shipped_json["dimensions"]), [d["dim_no"] for d in shipped_json["dimensions"] if not d["tags"]]
        assert len(shipped_json["ai_writing_pack"]["qa_answers"]) >= 8
        record_pass("schema v2 fact_cards / entity_relations / ai_writing_pack / 15-dim non-empty tags")

        # 43. Word fixed table layout gate (w:tblLayout fixed + dxa, zero noWrap)
        with zipfile.ZipFile(ROOT / "examples" / "星河智造_品牌事实资产_定稿.docx") as zf:
            dxml = zf.read("word/document.xml").decode("utf-8")
        assert 'w:tblLayout w:type="fixed"' in dxml and 'w:type="dxa"' in dxml and "w:noWrap" not in dxml
        record_pass("Word fixed table layout (dxa + no w:noWrap)")

        # 44. shipped full rerun demo folder passes --strict end-to-end
        demo_imap = ROOT / "examples" / "星河智造_完整复跑示范" / "内部" / "内部_客户与项目对照表_严禁入生成系统.md"
        demo_ev = ROOT / "examples" / "星河智造_完整复跑示范" / "内部" / "星河智造_关键事实证据对照表.md"
        r44 = run_cli(
            "deliver",
            str(SAMPLE_MD),
            str(base / "demo-strict-out"),
            "--internal-map",
            str(demo_imap),
            "--evidence-map",
            str(demo_ev),
            "--todo-file",
            str(SAMPLE_TODO),
            "--strict",
        )
        assert r44.returncode == 0 and json.loads(r44.stdout)["delivery_tier"] == "ready_for_owner_signoff", r44.stdout
        assert json.loads(r44.stdout)["external_release_ready"] is False
        record_pass("shipped 星河智造_完整复跑示范 passes --strict end-to-end")

        # v2.1.0 regression: wrong project_id on internal client map blocked
        pid_md = base / "星河智造_pid.md"
        pid_md.write_text(sample_text + "\n项目编号：PRJ-A\n", encoding="utf-8")
        pid_imap = base / "内部_客户与项目对照表_严禁入生成系统.md"
        pid_imap.write_text("项目编号：PRJ-B\n| 编号 | 真实名称 | 对外称谓 | 行业 | 底价 | 备注 |\n| --- | --- | --- | --- | --- | --- |\n| C01 | 虚拟乙厂 | 某企业 | 制造 | 3100元 | 未授权 |\n", encoding="utf-8")
        r_pid_im = run_cli("audit", str(pid_md), "--internal-map", str(pid_imap))
        assert r_pid_im.returncode == 1 and "project_mismatch_internal_map" in r_pid_im.stdout
        record_pass("internal client map with mismatched project_id blocked")

        # v2.1.0 regression: F99, dup fact id, F06b suffix, stale repriced QA, 48h arrival promise, QA 83%
        md_f99 = base / "星河智造_f99.md"
        md_f99.write_text(sample_text.replace("F01、F03、F04", "F01、F03、F99"), encoding="utf-8")
        assert run_cli("audit", str(md_f99), "--internal-map", str(demo_imap), "--evidence-map", str(demo_ev)).returncode == 1
        md_dup_fc = base / "星河智造_dup_fc.md"
        md_dup_fc.write_text(sample_text.replace("| F07 | 长三角", "| F06 | 长三角"), encoding="utf-8")
        assert run_cli("audit", str(md_dup_fc), "--internal-map", str(demo_imap), "--evidence-map", str(demo_ev)).returncode == 1
        md_f06b = base / "星河智造_f06b.md"
        md_f06b.write_text(sample_text.replace("| F06 | 现场调试", "| F06b | 现场调试").replace("| F06 | 编辑建议", "| F06b | 编辑建议"), encoding="utf-8")
        r_f06b = run_cli("export-json", str(md_f06b), str(base / "f06b.json"), "--internal-map", str(demo_imap), "--evidence-map", str(demo_ev))
        assert r_f06b.returncode == 0
        jf06b = json.loads((base / "f06b.json").read_text(encoding="utf-8"))
        assert "F06b" in jf06b["ai_writing_pack"]["qa_answers"][-1]["fact_ids"]
        a_part, b_part = sample_text.split("## 问题 → 资产调用表")
        md_reprice = base / "星河智造_reprice.md"
        md_reprice.write_text(a_part.replace("9.8 万", "10.8 万") + "## 问题 → 资产调用表" + b_part, encoding="utf-8")
        ev_reprice = base / "星河智造_ev_reprice.md"
        ev_reprice.write_text(demo_ev.read_text(encoding="utf-8").replace("9.8 万", "10.8 万"), encoding="utf-8")
        assert run_cli("audit", str(md_reprice), "--internal-map", str(demo_imap), "--evidence-map", str(ev_reprice)).returncode == 1
        md_arr = base / "星河智造_arr.md"
        md_arr.write_text(sample_text.replace("48 小时内安排现场支持。", "承诺48小时必到厂。"), encoding="utf-8")
        assert run_cli("audit", str(md_arr), "--internal-map", str(demo_imap), "--evidence-map", str(demo_ev)).returncode == 1
        record_pass("fact-QA joint audit (F99, dup id, F06b suffix, stale reprice, 48h promise)")

        # v2.1.0 regression: expired historical headcount, quarter/time billing, reversed region order
        exp_ev = base / "星河智造_过期证据.md"
        exp_ev.write_text(
            "| 事实编号 | 事实类别 | 关键事实/原说法 | 核验状态 | 原始文件与位置 | 版本日期 | 裁决结论 |\n"
            "| --- | --- | --- | --- | --- | --- | --- |\n"
            "| F01 | 团队规模 | 在册员工638人 | 已过期 | 历史数据.html | 2023-01-01 | 当年已核实，仅存档 |\n"
            "| F02 | 报价口径 | 基础包6800元/项目 | 已核实 | 报价表.xlsx | 2026-12-20 | 采信 |\n"
            "| F03 | 地域服务 | 现场服务仅限苏州 | 已核实 | 确认书.docx | 2026-12-20 | 远程协助 |\n",
            encoding="utf-8",
        )
        assert run_cli("audit", str(md_638), "--evidence-map", str(exp_ev)).returncode == 1
        md_qtr = base / "星河智造_季费.md"
        md_qtr.write_text(re.sub(r"## 十三、价格与合作模式[\s\S]*?## 十四、服务与交付保障", "## 十三、价格与合作模式\n| 档位 | 按季度收取 | 边界 |\n| --- | --- | --- |\n| 基础包 | 6800元 | 含台账；不含差旅 |\n\n## 十四、服务与交付保障", sample_text), encoding="utf-8")
        assert run_cli("audit", str(md_qtr), "--evidence-map", str(exp_ev)).returncode == 1
        md_tz = base / "星河智造_泰州.md"
        md_tz.write_text(sample_text.replace("研发与装配基地位于江苏省苏州市吴中区", "可以到泰州的工厂做现场清点"), encoding="utf-8")
        assert run_cli("audit", str(md_tz), "--evidence-map", str(exp_ev)).returncode == 1
        record_pass("expired headcount, quarter billing swap & reversed-order cross-city blocked")

        # v2.1.0: complete personal-brand lawyer demo passes --strict
        lw_md = ROOT / "examples" / "林致远律师_个人专业服务示范.md"
        lw_imap = ROOT / "examples" / "林致远律师_个人专业服务示范" / "内部" / "内部_客户与项目对照表_严禁入生成系统.md"
        lw_ev = ROOT / "examples" / "林致远律师_个人专业服务示范" / "内部" / "林致远律师_关键事实证据对照表.md"
        lw_td = ROOT / "examples" / "林致远律师_个人专业服务示范" / "林致远律师_待补资料清单.md"
        r_lw = run_cli("deliver", str(lw_md), str(base / "lawyer-strict-out"), "--internal-map", str(lw_imap), "--evidence-map", str(lw_ev), "--todo-file", str(lw_td), "--strict")
        assert r_lw.returncode == 0 and json.loads(r_lw.stdout)["external_release_ready"] is False, r_lw.stdout
        record_pass("shipped 林致远律师 personal-brand demo passes --strict end-to-end")

        # 45. privacy check verified separately below

        # 29. explicit missing todo list doesn't leak old cross-dir manifest
        m_cp = json.loads((cross_dir / "delivery_manifest.json").read_text(encoding="utf-8"))
        assert m_cp["status"] == "blocked" and m_cp["artifacts"] == []
        record_pass("blocked cross-project delivery leaves clean blocked manifest")


def _extract_docx_text(path: Path) -> str:
    with zipfile.ZipFile(path) as zf:
        parts = [n for n in zf.namelist() if re.fullmatch(r"word/(?:document|header\d+|footer\d+)\.xml", n)]
        out = []
        for n in parts:
            root = ET.fromstring(zf.read(n))
            out.append("".join(e.text or "" for e in root.iter() if e.tag.endswith("}t")))
        return "\n".join(out)


def _is_safe_example_ip(ip: str) -> bool:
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
    record_pass("open-source privacy scan (incl. self & .docx, 0 leaks)")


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
    print(f"\nALL {PASSED_COUNT} CHECKS PASSED!")
