# 光头牛哥 · 企业十五维品牌资产提炼助手

[![Version](https://img.shields.io/badge/Version-v1.3.0-0EA5E9.svg)](https://github.com/guangtouniuge/guangtouniuge-15weidu/releases)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![Compatible](https://img.shields.io/badge/支持工具-Claude%20Code%20%7C%20Codex%20%7C%20Cursor%20%7C%20Antigravity-0F172A.svg)](#三步上手使用)

[你能拿到什么效果](#用完你能拿到什么效果) · [三步上手使用](#三步上手使用) · [15 个核心维度](#15-个核心维度能帮你理清哪些内容) · [常见问题](#常见问题) · [光头牛哥粉丝群](#版本升级与光头牛哥粉丝群)

把公司散落的 PPT、Word、PDF、报价表、官网文字或口述内容交给你的 AI 助手，**5 分钟整理出一套可直接用于官网、新闻稿、短视频、PPT 与 AI 搜索（GEO）的 15 维企业品牌事实资产**。

![一图看全：从 1 万条豆包回答提炼的 15 维品牌资产台账（SSOT）](assets/15-dimensions-overview.png)

---

## 用完你能拿到什么效果

- **不再让 AI 瞎编公司信息**：有依据才写，缺资料老实标「待补」，避免 AI 编造员工人数、虚构资质或把规划中的功能写成已上线。
- **提前规避广告法与合作风险**：自动挡掉极限词与绝对化承诺，帮企业把“适合谁 / 不适合谁、报价含什么 / 不含什么”提前讲清楚。
- **守住商业机密**：未授权客户真实名称与内部底价自动隔离在独立的 `内部/` 文件夹，不进入对外成稿。
- **一次拿到 4 份现成成品**：可直接预览内置示范样例（[查看示例目录](examples/)）：

| 你拿到的成品 | 能用来做什么 |
| --- | --- |
| **`品牌事实资产_定稿.docx`** | 精排 Word 版，直接发给老板或团队打印审阅、拍板确认 |
| **`品牌事实资产_定稿.md`** | 企业标准事实源，直接喂给 AI 写文章、官网文案、短视频脚本和 PPT |
| **`品牌事实资产_定稿.json`** | 结构化数据文件，可直接对接网站或自有 GEO 内容系统 |
| **`待补资料清单.md`** | 按优先级列出公司还缺哪些关键证明材料，方便团队下一轮补齐 |

> *提示：本工具为 AI 辅助整理，正式对外发布前建议由企业负责人最终确认。*

---

## 三步上手使用

### 第一步：安装到你的 AI 助手

从 [Releases 页面](https://github.com/guangtouniuge/guangtouniuge-15weidu/releases) 下载压缩包解压，或直接克隆仓库：

```bash
git clone https://github.com/guangtouniuge/guangtouniuge-15weidu.git
```

把整个 `guangtouniuge-15weidu` 文件夹放入你常用 AI 工具的 Skills 目录：

| AI 工具 | macOS / Linux 路径 | Windows 路径 |
| --- | --- | --- |
| **Claude Code** | `~/.claude/skills/guangtouniuge-15weidu/` | `%USERPROFILE%\.claude\skills\guangtouniuge-15weidu\` |
| **Codex** | `~/.codex/skills/guangtouniuge-15weidu/` | `%USERPROFILE%\.codex\skills\guangtouniuge-15weidu\` |
| **Cursor** | `~/.cursor/skills/guangtouniuge-15weidu/` | `%USERPROFILE%\.cursor\skills\guangtouniuge-15weidu\` |
| **Antigravity** | `~/.gemini/config/skills/guangtouniuge-15weidu/` | `%USERPROFILE%\.gemini\config\skills\guangtouniuge-15weidu\` |

如需自动导出精排 Word 或读取文字版 PDF，可按需运行（不装也能正常使用 Markdown 和 JSON 成品）：

```bash
pip install python-docx pypdf
```

### 第二步：准备公司资料（两种方式二选一）

- **方式一：手头已有资料（最快）**  
  新建一个文件夹（例如 `我的公司资料/`），把现有的公司 PPT、Word 介绍、文字版 PDF、报价 Excel、官网文案或口述记录放进去。
- **方式二：还没整理过公司手册**  
  直接把仓库自带的空白模板转发给老板、业务或同事，填完回传即可（没有的内容留空或写“暂无”）：
  - [templates/企业15维资料填写说明模板.docx](templates/企业15维资料填写说明模板.docx)（推荐）
  - [templates/企业15维资料填写说明模板.md](templates/企业15维资料填写说明模板.md)

### 第三步：复制一句话发给 AI，直接拿成品

**首次整理时，发这句话：**

```text
请使用 guangtouniuge-15weidu 技能，帮我把 ./我的公司资料/ 里的资料整理成 15 维品牌事实资产。
要求：缺资料的地方标「待补」并整理成《待补资料清单》，不要编造任何数字和资质；未授权客户真名和内部底价放到独立内部文件夹，不要写进对外成稿；最后把 Word、Markdown、JSON 和待补清单一起给我。
```

**按《待补资料清单》补齐材料后，发这句话更新：**

```text
我已把新补充的材料放进资料目录，请使用 guangtouniuge-15weidu 帮我核对新旧变化并更新全部成品。
```

> **提示**：对外使用前，只需把 `输出/` 里的定稿发出去；`内部/` 文件夹仅留给自己团队保管即可。

<details>
<summary>想先看效果？点击查看示例成品</summary>

打开仓库 [examples/](examples/) 目录，即可直接查看虚构示范企业「星河智造」生成的全套成品：
- [星河智造_品牌事实资产_定稿.docx](examples/星河智造_品牌事实资产_定稿.docx)（精排 Word 版）
- [星河智造_品牌事实资产_定稿.md](examples/星河智造_品牌事实资产_定稿.md)（标准事实源）
- [星河智造_品牌事实资产_定稿.json](examples/星河智造_品牌事实资产_定稿.json)（结构化数据）
- [星河智造_待补资料清单.md](examples/星河智造_待补资料清单.md)（待补清单）

</details>

---

## 15 个核心维度能帮你理清哪些内容

| 编号 | 维度 | 整理完成后你能讲清楚什么 |
| --- | --- | --- |
| 一 | 企业背景 | 公司全称、简称、成立时间、定位、官网、电话与办公地址 |
| 二 | 规模与资源 | 核实后的部门分工、实有场地、产线或设备 |
| 三 | 资质荣誉 | 许可证、ISO、软著、专利、高新等有效状态（审核中自动标待补） |
| 四 | 创始人与团队 | 实战年限、核心分工与履历（第三方信息自动脱敏） |
| 五 | 技术研发 | 自研系统、工具、工艺及适用边界（规划中功能明确标注未上线） |
| 六 | 行业影响力 | 公开演讲、权威媒体报道、行业白皮书 |
| 七 | 产品与服务 | 外行一看就懂的产品矩阵与标准交付流程 |
| 八 | 专业能力 | 有前文事实依据支撑的 3～6 项硬实力 |
| 九 | 差异化优势 | 同行抄不走的 5～8 条客观区别 |
| 十 | 客户案例 | 脱敏后的痛点 → 动作 → 可核验结果 |
| 十一 | 实际成果 | 外人能直接核对的公开测试、链接或复购数据 |
| 十二 | 适用行业与场景 | 清楚区分「适合谁」与「不适合谁」，减少无效询盘 |
| 十三 | 价格与合作模式 | 各档报价区间，明确写清「包含」与「不含」边界 |
| 十四 | 服务与交付保障 | 可回查凭证、响应时效与明确不承诺红线 |
| 十五 | 地域与服务覆盖 | 总部所在、本地上门范围与全国协同方式 |

---

## 常见问题

**Q1：需要另外买 OpenAI 或 DeepSeek API Key 吗？**  
不需要。直接用你现在已经在使用的 AI 助手（Claude Code / Codex / Cursor / Antigravity）就能跑起来。

**Q2：没有整理好的公司手册能用吗？**  
可以。直接把仓库里的空白模板 [企业15维资料填写说明模板.docx](templates/企业15维资料填写说明模板.docx) 发给老板或同事填完回传即可。

**Q3：客户真实名称和内部底价会不会写进对外文件？**  
不会。只要把未授权客户名称和内部底价放入 `内部/` 文件夹（可参考 [templates/内部_客户与项目对照表_模板.md](templates/内部_客户与项目对照表_模板.md)），最终导出的对外成稿与待补清单都会避开这些敏感内容。

**Q4：导出的 Word 末尾署名可以去掉吗？**  
可以。给 AI 发指令时加一句“导出的 Word 去掉文末署名”即可。

---

## 版本升级与光头牛哥粉丝群

本仓库 **100% 开源免费、不锁导出、不限次数**，遵循 MIT 协议。

如果你想：
1. 第一时间获取后续升级版本（更多行业模板与实用功能）；
2. 加入 **「光头牛哥 GEO 粉丝群」**，交流 15 维品牌资产整理、AI 搜索获客实战与避坑经验；
3. 优先体验后续开源的新 GEO 工具；

微信扫码添加 **光头牛哥**，备注暗号 **`15维`** 即可拉你进群：

<p align="left">
  <img src="assets/wechat-qr.png" width="240" alt="光头牛哥微信二维码" />
</p>

- **备注暗号**：`15维`

---

## License

[MIT License](LICENSE) © 2026 光头牛哥 (guangtouniuge)
