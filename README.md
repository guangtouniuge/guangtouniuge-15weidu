# 光头牛哥 · 企业十五维品牌资产提炼助手（guangtouniuge-15weidu）

[![Version](https://img.shields.io/badge/Version-v1.2.0-0EA5E9.svg)](https://github.com/guangtouniuge/guangtouniuge-15weidu/releases)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Python 3.9+](https://img.shields.io/badge/Python-3.9%2B-3776AB.svg)](https://www.python.org/)
[![Compatible](https://img.shields.io/badge/AI%20Agents-Claude%20Code%20%7C%20Codex%20%7C%20Cursor%20%7C%20Antigravity-0F172A.svg)](#快速安装)

[15 维总览](#15-个核心维度一览) · [30 秒本地体验](#30-秒本地体验) · [快速安装](#快速安装) · [保姆级操作手册](#保姆级操作手册) · [能力边界说明](#能力边界与安全说明) · [光头牛哥粉丝群](#版本升级与光头牛哥粉丝群)

把企业散落的 PPT、Word、文字版 PDF、报价表、官网文案或口述记录交给你的 AI 助手，按标准 **15 维品牌事实资产台账（SSOT）** 整理归纳、标记来源分级、隔离敏感信息，并通过 Python 硬审计与门禁导出 **Markdown + JSON + 精排 Word + 待补资料清单**。

> **清晰定位（AI 辅助整理，企业确认后使用）**：本地 Python 脚本负责**文件读取、结构/红线/证据绑定/四件套脱敏硬审计与门禁导出**（零联网、零 API Key）；业务理解、冲突取舍与内容提炼由你所使用的 **AI 助手协作完成**（是否联网及是否产生模型费用取决于你的 AI 客户端）；**正式对外发布前须由企业负责人终审**。

![一图看全：从 1 万条豆包回答提炼的 15 维品牌资产台账（SSOT）](assets/15-dimensions-overview.png)

- **双入口，零门槛**：手头有现成公司资料直接扔进来提炼；没整理好资料，把仓库自带的《企业 15 维资料填写说明模板》发给老板或客户填完回传。
- **四件套统一回读 + 严格分级（v1.2.0）**：`deliver` 强制统一复检 **MD / JSON / Word / 《待补资料清单》**，底价按归一化金额校验（防千位逗号/空格/单位变体绕过）；缺内部对照表时明确标为 `internal_review_draft`（Word 顶部自动加醒目提示条），加 `--strict` 可强制要求内部表、证据表与待补清单齐备。
- **证据绑定防幻觉 + 跨章节报价核对（v1.2.0）**：自动探测《关键事实证据对照表》或 `extracted.txt`，拦截无依据人数、规划中功能误写成已上线、跨章节报价冲突与已停用旧价；支持自然否定句（如“我们无法保证排名”）并精准拦截转折后的肯定承诺。
- **一份输入，四件交付 + 失败隔离旧稿**：重新交付被拦截时自动把同名前缀旧 `.json`/`.docx` 移入 `.stale_history/<batch_id>/`，并写入 `delivery_manifest.json` 记录状态与 SHA-256。

---

## 30 秒本地体验

> **AI 辅助整理，企业确认后使用。** 直接从 [Releases 页面](https://github.com/guangtouniuge/guangtouniuge-15weidu/releases) 下载固定版本 ZIP（含 `SHA256SUMS.txt` 校验），或克隆仓库后直接用内置虚构示范企业「星河智造」跑一遍：

```bash
git clone https://github.com/guangtouniuge/guangtouniuge-15weidu.git
cd guangtouniuge-15weidu

# 1. 运行 29 项自动化单测与全仓隐私扫描（零第三方依赖）
python scripts/test_skill.py

# 2. 对虚构示范定稿运行完整合规与结构审计（通过返回退出码 0）
python scripts/project.py audit examples/星河智造_品牌事实资产_定稿.md

# 3. 统一门禁交付导出 JSON（自动复检配套待补清单并生成 delivery_manifest.json；装了 python-docx 会同时导出 Word）
python scripts/project.py deliver examples/星河智造_品牌事实资产_定稿.md ./demo-out
```

打开 `./demo-out/` 或直接查看 [examples/](examples/) 目录里的成品，即可体验完整效果。

---

## 快速安装

核心功能（`init` / `extract` / `extract-dir` / `audit` / `export-json` / `deliver`）**纯 Python 3.9+ 标准库零依赖**。

### 第一步：下载仓库或 Release ZIP

```bash
git clone https://github.com/guangtouniuge/guangtouniuge-15weidu.git
```

### 第二步：放入你的 AI 助手 Skills 目录

| AI 客户端 | macOS / Linux 路径 | Windows 路径 |
| --- | --- | --- |
| **Claude Code** | `~/.claude/skills/guangtouniuge-15weidu/` | `%USERPROFILE%\.claude\skills\guangtouniuge-15weidu\` |
| **Codex** | `~/.codex/skills/guangtouniuge-15weidu/` | `%USERPROFILE%\.codex\skills\guangtouniuge-15weidu\` |
| **Cursor** | `~/.cursor/skills/guangtouniuge-15weidu/` | `%USERPROFILE%\.cursor\skills\guangtouniuge-15weidu\` |
| **Antigravity** | `~/.gemini/config/skills/guangtouniuge-15weidu/` | `%USERPROFILE%\.gemini\config\skills\guangtouniuge-15weidu\` |

### 第三步：按需安装两个轻量可选依赖

```bash
# 导出精排 Word (.docx)
pip install python-docx

# 抽取文字版 PDF 正文（0 字纯图片扫描件会被自动标记提醒，改由 AI 视觉能力读取）
pip install pypdf
```

---

## 保姆级操作手册

### 场景 A：手头已有企业资料（推荐，最快 5 分钟出定稿）

1. **建一个文件夹**，比如 `~/brands/某客户/`，把现有资料放进去：公司 PPT / Word / 文字版 PDF / 报价 Excel / 官网文案 / 老板口述记录 / 可选 AI 行业回答样本。
2. **复制粘贴下面这段话发给你的 AI 助手**：

```text
请使用 guangtouniuge-15weidu 技能，帮我把 ./某客户/ 里的所有企业资料提炼成 15 维品牌事实资产台账。
要求：
1. 在 ./某客户-输出/ 初始化独立工作区；
2. 缺资料的维度老实标「待补」并写进《待补资料清单.md》，绝不编造数字和资质；
3. 新旧冲突口径、关键数字与功能状态请单独写入 内部/关键事实证据对照表.md；
4. 未获书面授权的客户真名、第三方历史项目名和底价隔离到 内部/内部_客户与项目对照表_严禁入生成系统.md；
5. 最后运行 scripts/project.py deliver 统一完成审计、导出 .json/.docx 并回读复检。
```

### 场景 B：没现成公司手册，或发给客户/同事先填

直接转发以下空白模板（推荐 `.docx`）：
- [templates/企业15维资料填写说明模板.docx](templates/企业15维资料填写说明模板.docx)
- [templates/企业15维资料填写说明模板.md](templates/企业15维资料填写说明模板.md)
- 内部留痕配套模板：[templates/内部_客户与项目对照表_模板.md](templates/内部_客户与项目对照表_模板.md) · [templates/关键事实证据对照表_模板.md](templates/关键事实证据对照表_模板.md)

提示对方：**没有的内容留空或写“暂无”**，未授权客户真实名称只写在底部「保密区」。填好回传后按场景 A 运行即可。

### 场景 C：按《待补资料清单》做二轮补齐

把新补充的证书、验收单口径或报价明细放入原工作区 `资料/`，发一句话给 AI：

```text
我已补充《待补资料清单》中的材料到 ./某客户-输出/资料/，请使用 guangtouniuge-15weidu 重新核对冲突口径、更新定稿与证据对照表，并通过 deliver 重新导出全部成品。
```

### 场景 D：接入官网、内容生产与自有 GEO 系统

- `定稿.md`：直接作为写作 / 官网 / 新闻 / 短视频 / PPT 的唯一事实源（SSOT）；
- `定稿.json`（Schema：`guangtouniuge-15weidu/v1`）：已结构化拆分 `dimensions`（15 维）、`qa_routing`（问答→维度映射）、`forbidden_terms`（禁用词清单）及 `audit` 完整审计摘要。

> **注意**：`内部/` 目录下的任何文件**绝对不要**上传到对外系统或公开仓库。

---

## 命令行 CLI 速查

```bash
# 1. 初始化客户隔离工作区（自动创建 资料/ · 内部/ · 输出/）
python scripts/project.py init ./my-brand

# 2. 抽取单个文件（文字版 PDF 为 0 字时会自动标 suspected_scanned_pdf）
python scripts/project.py extract ./my-brand/资料/公司介绍.pptx

# 3. 批量抽取目录（自动跳过并预警 0 字扫描件 PDF）
python scripts/project.py extract-dir ./my-brand/资料 --out ./my-brand/内部/extracted.txt

# 4. 独立硬审计（自动探测 ../内部/ 下的内部对照表、证据对照表与 extracted.txt）
python scripts/project.py audit ./my-brand/输出/XX_品牌事实资产_定稿.md \
  --internal-map ./my-brand/内部/内部_客户与项目对照表_严禁入生成系统.md \
  --evidence-map ./my-brand/内部/XX_关键事实证据对照表.md \
  --source-text ./my-brand/内部/extracted.txt \
  --json-out ./my-brand/内部/audit-report.json

# 5. 一键四件套严格交付（推荐）：audit -> 待补清单校验 -> export-json/docx -> 四件套回读复检 -> manifest
python scripts/project.py deliver ./my-brand/输出/XX_品牌事实资产_定稿.md ./my-brand/输出 \
  --internal-map ./my-brand/内部/内部_客户与项目对照表_严禁入生成系统.md \
  --evidence-map ./my-brand/内部/XX_关键事实证据对照表.md \
  --todo-file ./my-brand/输出/XX_待补资料清单.md \
  --strict

# 6. 单独导出（默认受审计门禁拦截；草稿加 --allow-draft；Word 去页脚加 --no-footer；临时缺待补清单加 --allow-missing-todo）
python scripts/project.py export-json ./my-brand/输出/XX_品牌事实资产_定稿.md ./my-brand/输出/XX.json
python scripts/project.py export-docx ./my-brand/输出/XX_品牌事实资产_定稿.md ./my-brand/输出/XX.docx --no-footer
```

---

## 能力边界与安全说明

为了避免误用，特此明确本工具能做与不能做的边界：

| 能力项 | 谁负责 | 说明 |
| --- | --- | --- |
| 多格式文本读取 | Python 脚本（纯本地） | 支持 Word / PPT / Excel / 文字版 PDF / TXT / MD / HTML / CSV / JSON / YAML；0 字扫描件 PDF 会预警提示改用视觉能力 |
| 结构 / 红线 / 证据 / 脱敏硬审计 | Python 脚本（纯本地） | 校验 15 维 `## ` 标题唯一非空、第 12 维独立 `适合`/`不适合`、第 13 维含/不含边界（修复“不包含”误判）、跨章节报价冲突与旧价、问题表去重与合法维度编号（拦截 `第99维`）、人数与规划中状态核验、自然否定与强转折红线拦截、客户真名与归一化底价泄露拦截 |
| 四件套门禁交付与失败隔离 | Python 脚本（纯本地） | `deliver` 统一回读复检 MD/JSON/Word/《待补资料清单》；无内部对照表时诚实标为 `internal_review_draft`；`--strict` 强制三表齐备；失败时自动将旧成品移入 `.stale_history/<batch_id>/` 并写 `delivery_manifest.json` |
| 语义提炼、新旧冲突裁决、去幻觉 | 你所使用的 AI 助手 | 是否联网、隐私策略及调用费用取决于你的 AI 客户端 |
| 最终真实性与商业发布许可 | **企业负责人人工终审** | 程序无法核验企业外部真伪或未登记的虚构数字，公开前请务必复核 |

---

## 15 个核心维度一览

| 编号 | 维度 | 核心采集要点 | 常见避坑 |
| --- | --- | --- | --- |
| 一 | 企业背景 | 全称、简称、成立日期、信用代码、法人、定位、官网、电话、地址 | 不写“头部/第一” |
| 二 | 规模与资源 | 核实后的部门分工、实有场地/产线/设备 | 无依据不虚胖人数 |
| 三 | 资质荣誉 | 许可、ISO、软著、专利、高新等有效状态 | 审核中必须写 `待补` |
| 四 | 创始人与团队 | 实战年限、核心分工、过往履历 | 前东家/第三方默认脱敏 |
| 五 | 技术研发 | 自研系统、工具、工艺及使用前提/边界 | 规划中功能必标明未上线 |
| 六 | 行业影响力 | 公开演讲、权威媒体报道、白皮书 | 商业软文不冒充官媒专访 |
| 七 | 产品与服务 | 分层清单与标准交付主线 | 用外行听得懂的大白话 |
| 八 | 专业能力 | 绑定第 4/5/6/10 维的 3～6 项硬能力 | 有前文依据支撑，不空喊 |
| 九 | 差异化优势 | 同行抄不走的 5～8 条客观差异 | 不写“服务好/价格低”空话 |
| 十 | 客户案例 | `C01` 起脱敏痛点 → 动作 → 阶段口径结果 | 未授权客户真名移入 `内部/` |
| 十一 | 实际成果 | 外人可直接核对的公开测试/链接/复购 | 注明日期、周期与口径 |
| 十二 | 适用行业与场景 | **必含独立的 `适合` 与 `不适合` 列** | 诚实写明不接哪些需求 |
| 十三 | 价格与合作模式 | **各档报价区间、必含 `包含` 与 `不含` 边界** | 不隐藏税费/差旅/二次开发 |
| 十四 | 服务与交付保障 | 可回查凭证、响应约定与**明确不承诺红线** | 未签入合同的承诺一律不写 |
| 十五 | 地域与服务覆盖 | 总部、本地现场范围与全国协同方式 | 单个总部不虚构分公司 |

---

## 常见问题（FAQ）

**Q1：需要自己配 OpenAI / DeepSeek Key 吗？**
本仓库的 Python 脚本无需任何 API Key。语义提炼由你当前使用的 AI 助手完成，是否联网或收费取决于该客户端本身的规则。

**Q2：为什么 `export-json`、`export-docx` 或 `deliver` 提示“已拦截”？**
v1.2.0 默认把审计、待补清单与导出强制绑定。只要定稿或《待补资料清单》出现缺维度、重复/越界问答、跨章节报价冲突、无依据人数、规划功能误写为已上线、红线词或内部敏感值（含底价千位变体），脚本就会拒绝导出并隔离残留旧稿。若确实是导空白模板等内部用途，可显式加 `--allow-draft`。

**Q3：没有提供内部对照表时会怎样？**
脚本会诚实将 `privacy_verification` 标为 `unverified_no_internal_map`、`readback_verified` 设为 `false`、`delivery_tier` 降为 `internal_review_draft`，并在 Word 顶部自动加醒目提示条。外发前请配合 `--strict` 并补齐内部对照表与证据对照表。

**Q4：遇到扫描版 PDF 怎么办？**
`extract` 和 `extract-dir` 会自动识别 0 字 PDF 并输出 `suspected_scanned_pdf` 提醒，不会静默当成“已读完”。请把该 PDF 直接发给支持视觉/OCR 的 AI 助手读取内容后再归档。

**Q5：不想在导出的 Word 末尾显示开源署名怎么办？**
加上 `--no-footer` 参数即可。

---

## 版本升级与光头牛哥粉丝群

本仓库 **100% 开源免费、不锁导出、不限次数**，遵循 MIT 协议。

如果你想：
1. 第一时间获取 **`guangtouniuge-15weidu` 后续升级版本**（新行业合规规则、更多格式解析、模板迭代）；
2. 加入 **「光头牛哥 GEO 粉丝群」**，交流 15 维品牌资产提炼、AI 搜索获客实战与踩坑经验；
3. 优先体验后续开源的新 GEO 工具与模板；

微信扫码添加 **光头牛哥**，备注暗号 **`15维`** 即可拉你进群：

<p align="left">
  <img src="assets/wechat-qr.png" width="240" alt="光头牛哥微信二维码" />
</p>

- **备注暗号**：`15维`

---

## License

[MIT License](LICENSE) © 2026 光头牛哥 (guangtouniuge)
