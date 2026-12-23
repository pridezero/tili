<div align="center">

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/wordmark-dark.png">
  <img src="docs/images/wordmark.png" width="480" alt="体例 tili">
</picture>

**给它一份 `.docx` 原稿，按 24 家人文社科期刊的投稿版式另存一份排版稿——原稿不动，正文一字不改，无需安装 Word。**

<sub>「体例」取各刊投稿规范里「来稿体例」「注释体例」之意。</sub>

[![Release](https://img.shields.io/github/v/release/pridezero/tili?color=9E2B25)](https://github.com/pridezero/tili/releases)
[![CI](https://github.com/pridezero/tili/actions/workflows/test.yml/badge.svg)](https://github.com/pridezero/tili/actions/workflows/test.yml)
[![PowerShell 5.1+](https://img.shields.io/badge/PowerShell-5.1%2B-5391FE.svg)](#快速开始)
[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)

[效果预览](#效果预览) · [快速开始](#快速开始) · [24 家期刊](#支持的-24-家期刊) · [引注提醒](#排版之外的引注提醒) · [参数出处](SOURCES.md) · [引注规范](references/citation-rules.md) · [English](#english)

</div>

## 效果预览

**排版前后对比**：同一份未排版的默认初稿，一条命令直接转换为《史林》投稿版式（原稿不动，正文与注释文字零改动）：

<img src="docs/images/compare-before-after.jpg" width="760" alt="排版前后对比：原稿到史林预设">

**四刊首页横向对比**：同一篇论文一键切换不同期刊——通用基线疏朗、《史林》紧凑密实、《文史哲》行距居中、《中国社会科学》脚注区明显偏大：

<img src="docs/images/compare-first-page.jpg" width="760" alt="四种版式首页对比">

**细节特写（独立引文 · 表题 · 标题层级 · 表格保留）**：左边是《文史哲》（独立引文左缩进 2 字、五号表题、黑体左对齐标题），右边是《史林》（小五宋体加粗居中表题、四号宋体加粗居中标题），下方表格内容原样保留：

<img src="docs/images/compare-details.png" width="760" alt="独立引文、表题与标题层级细节对比">

**脚注特写**：左边是通用版式的宋体 9 磅，右边是《中国社会科学》按官方投稿须知排的仿宋五号：

<img src="docs/images/compare-footnote.png" width="760" alt="脚注对比">

<sub>演示论文通篇虚构，专为展示排版效果而写，见 [`demo/`](demo/README.md)。</sub>

## 为什么用 tili

- **原稿安全**：只另存新文件，同名报错不覆盖；直接改写 OOXML 版面属性，正文文字、注号、表格、批注、修订一概不动。
- **出处透明**：有官方投稿须知的逐条溯源到原文与链接；没公开 Word 规格的诚实标注「项目基线」，不拿二手经验贴凑数。
- **引注提醒**：排版后顺手做一轮机械检查（注号位置、尾注、参考文献节、缺页码、并注、简体字），只报告、不改字。
- **零依赖**：纯 PowerShell，不装 Word、不装 Python、不联网；Windows 自带环境即开即用，macOS / Linux 装 PowerShell 7 即可。

## 快速开始

### 1. 获取项目

会用 Git 的话直接克隆：

```powershell
git clone https://github.com/pridezero/tili.git
cd tili
```

不会用 Git：点击页面右上角绿色 **`Code`** 按钮 → **`Download ZIP`**，解压到本地文件夹；在解压后的文件夹空白处右键，选择**「在终端中打开」**（或「在 PowerShell 中打开」）。

### 2. 一键排版

```powershell
# 通用论文版式
.\scripts\Format-Paper.ps1 -InputPath 'D:\论文\原稿.docx'

# 按《史林》的版式（传 '史林'、'《史林》' 或 'shilin' 效果一样）
.\scripts\Format-Paper.ps1 -InputPath 'D:\论文\原稿.docx' -Journal '史林'

# 指定输出路径
.\scripts\Format-Paper.ps1 -InputPath 'D:\论文\原稿.docx' -OutputPath 'D:\投稿\成稿.docx' -Journal 'wsz'

# 查看完整期刊代号名单
.\scripts\Format-Paper.ps1 -ListJournals
```

排版稿默认生成在原稿同目录（如 `原稿 - shilin 排版.docx`），已有同名文件时报错退出，绝不覆盖。

<details>
<summary>Windows 提示「在此系统上禁止运行脚本」？点此展开</summary>

Windows 默认的执行策略会拦截未签名的本地 `.ps1` 脚本。不改系统全局设置，直接加 `-ExecutionPolicy Bypass` 运行即可：

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\Format-Paper.ps1 -InputPath 'D:\论文\原稿.docx' -Journal '史林'
```

</details>

**平台**：Windows 用系统自带的 PowerShell 5.1 即可（装了 PowerShell 7 更好）；macOS 和 Linux 安装 [PowerShell 7](https://learn.microsoft.com/powershell/scripting/install/installing-powershell)（`brew install --cask powershell`）后用法完全一致。Windows（PS 5.1 / 7）、macOS 和 Linux 均已接入 GitHub Actions 自动化测试持续验证。

### 3. 配合 AI 助手使用（可选）

仓库根目录自带 [`SKILL.md`](SKILL.md)，兼容通用的 Agent Skills 规范。将整个仓库放到 AI 助手的 skills 目录（如 `.agents/skills/tili/`、`.claude/skills/tili/` 或 `.devin/skills/tili/`）即可用自然语言调用：

```text
你：按《文史哲》帮我排版 D:\论文\初稿.docx
AI：已生成 D:\论文\初稿 - wsz 排版.docx（正文五号宋体 1.15 倍行距，独立引文楷体左缩进 2 字）。
    引注核对提醒检测到 3 处注号位于标点之后（《文史哲》要求正文注号置于标点之前）。
    是否需要我按《文史哲》注释规范逐条审校脚注？我会先列出修改清单，经你确认后再动手。
```

排版脚本只管版面与机械提醒，AI 可以接着按 [`references/citation-rules.md`](references/citation-rules.md) 逐条审校脚注著录——但无论谁改，投稿前都要逐条亲自核对。

## 支持的 24 家期刊

`-Journal` 同时接受刊名、带书名号的刊名与代号。每条参数的官方原文、链接与核查日期见 [`SOURCES.md`](SOURCES.md)。

### 有明确官方版面或引文缩进要求的刊物（10 家）

| 期刊 | 代号 | 正文与页面（官方明确项） | 引文 / 脚注 / 图表题 | 自动提醒项 |
| --- | --- | --- | --- | --- |
| **史林** | `shilin` | 五号宋体、单倍行距；篇名二号、一级四号宋体加粗居中，二级五号左对齐 | 成段引文五号楷体（首行空四字、回行空二字、上下不空行）；图表题小五宋体加粗居中；脚注逐页重编 | 通用检查 |
| **文史哲** | `wsz` | 五号宋体、1.15 倍行距 | 独立引文五号楷体、左缩进 2 字；脚注逐页重编 | 注号在标点前（含独立引文例外提示） |
| **中国社会科学** | `zgshkx` | A4、小四宋体（不复刻 36×35 网格） | 脚注五号仿宋、逐页重编 | 注号在标点后 |
| **文史** | `wenshi` | A4（字号行距沿用投稿基线） | 独立引文首行空四字、回行空二字；当页脚注 | 注号在标点前、简体字（须标准繁体） |
| **古代文明** | `gdwm` | 单栏、五号字 | 脚注逐页重编 | 通用检查 |
| **史学月刊** | `sxyk` | A4、较宽行距（1.5 倍近似） | 脚注逐页重编 | 通用检查 |
| **历史教学** | `lsjx` | 单栏、小四（官方允许小四或五号） | 保留 Word 原生脚注 | 通用检查 |
| **中华文史论丛** | `zhwslc` | A4、疏朗行距（1.5 倍近似） | 当页圈码脚注、逐页重编 | 注号在标点后、禁并注、简体字（须标准繁体） |
| **中国历史地理论丛** | `zglsdl` | 正文宋体 | 引文楷体；圈码脚注逐页重编 | 明确不用尾注 |
| **清华大学学报（哲社版）** | `tsinghua` | 沿用投稿基线 | 图表题小五黑体（表内文字超出范围） | 通用检查 |

### 其余 14 家刊物（统一 A4 投稿基线）

下列刊物的公开投稿须知只规定了引文注释体例，或未公开 Word 字号行距要求。预设统一套用项目的 A4 投稿基线（A4、四边 25.4 mm、小四宋体 1.5 倍行距、独立引文楷体、脚注小五宋体带圈逐页重编），不把猜测冒充官方要求：

| 期刊 | 代号 | 说明与自动提醒 | 期刊 | 代号 | 说明与自动提醒 |
| --- | --- | --- | --- | --- | --- |
| 历史研究 | `lsyj` | 圈码脚注逐页重编；检测注号在标点后 | 复旦学报（社会科学版） | `fudan` | 公开材料无明确规格，采用项目基线 |
| 近代史研究 | `jdsyj` | 圈码脚注逐页重编；检测注号在标点后 | 北京师范大学学报（社会科学版） | `bnu` | 公开材料无明确规格，采用项目基线 |
| 史学集刊 | `sxjk` | 圈码脚注逐页重编；检测注号在标点后 | 南京大学学报（哲·人文·社科） | `nju` | 第三方转述冲突，采用项目基线 |
| 世界历史 | `sjls` | 圈码脚注逐页重编 | 中国史研究 | `zgs` | 官网未公开体例，采用项目基线 |
| 学术月刊 | `xsyk` | 圈码脚注（按 GB/T 7714-2025） | 中国经济史研究 | `zgjjs` | 官方要求「参见近期本刊」，采用项目基线 |
| 北京大学学报（哲社版） | `pku` | 检测文末「参考文献」（官方要求取消） | 安徽史学 | `ahsx` | 官方仅要求 Word 稿件，采用项目基线 |
| 中国社会经济史研究 | `zgsh` | **特例**：官网写「文后注」，保留原稿脚注编号不动，投前务必自查 | 史学史研究 | `sxsyj` | 稿约未公开，采用项目基线 |

## 排版之外的引注提醒

每次转换完成后，脚本会对原稿做一轮机械检测并打印提醒（**只报告、不改字**）：

```text
---- 引注核对提醒（只报告，未改动任何文字） ----
· 检测到 1 处尾注。文史类刊物普遍要求页下脚注，尾注无法机械转换，请逐条人工处理。
· 检测到 1 处注号出现在标点之后（※为注号位置）。文史要求正文注号置于标点之前：正文示例。※后续论述※，需要核对。
· 1 条脚注看似现代出版物引文却未检测到页码（第X页 或 p.X），请确认是否漏注：张三：《测试著作》，北京：测试出版社，2020年。
· 1 条脚注可能含多条文献（并注）；部分刊物禁止合并注号，请对照目标刊物确认：李四：《甲书》，北京：甲出版社，2020年，第3—5页；王五：《乙书》…
· 检测到约 12 处简体字。文史要求标准繁体字，且明确警示勿用简繁转换工具简单转换，请自行转换并逐字校对。
以上为机械检测，可能有误报或漏报；著录格式请对照 references/citation-rules.md 与该刊规范全文逐条人工核对。
```

目前覆盖六类高置信度检查：
1. **注号位置**：对照「标点后」（`lsyj`、`jdsyj`、`zgshkx`、`sxjk`、`zhwslc`）与「标点前」（`wenshi`、`wsz` 正文）两派规则逐一检查；
2. **尾注**：检测误用尾注（`zglsdl` 明确不用尾注）；
3. **文末参考文献**：提醒脚注体系刊物核对去留（`pku` 明确要求取消）；
4. **疑似缺页码**：含年份和书名号却缺少「第X页」/「p.X」的脚注；
5. **疑似并注**：单条脚注含多条文献（`zhwslc` 明确禁止合并注号）；
6. **简体字**：针对要求标准繁体字的刊物（`wenshi`、`zhwslc`）同时扫描正文与脚注。

著录顺序、再次出注省略、古籍版本等细则无法机械判断，24 刊能核验到的规范要点与官方全文链接已整理在 [`references/citation-rules.md`](references/citation-rules.md)。

## 自定义覆盖

刊物临时改了要求，或手上有编辑部模板？把要改的字段写进一个 JSON，通过 `-ProfilePath` 叠加覆盖：

```powershell
.\scripts\Format-Paper.ps1 -InputPath '原稿.docx' -Journal 'wsz' -ProfilePath '我的覆盖.json'
```

加载优先级：通用默认值 → 期刊投稿基线 → 期刊覆盖值 → 你的覆盖值。可用字段与限制见 [`references/profile.md`](references/profile.md)。

## 它做什么、不做什么

段落角色（题名、摘要、关键词、各级标题、独立引文、图表题）优先按 Word 样式与大纲级别识别；无样式文档按 `一、`、`（一）` 等常见编号和文本特征推断。想要稳定结果，建议在原稿里标好题名、作者与独立引文的样式。

会保留的东西：原生脚注、表格、图片、页眉页脚、批注、修订。不会动的东西：正文文字、注号位置、引文内容。

明确不做的：
- 不把括号引注改成脚注，也不在脚注和文后注之间转换
- 不做简体转繁体
- 不排表格内部、文本框、参考文献条目
- 不吃 `.doc`、PDF、Markdown，只认 `.docx`
- 不保证换机分页一致（分页取决于 Word 版本与本机字体）

## 补充更多期刊

欢迎提交 PR 补充你常投的期刊（不仅限于史学，法学、经济学、文学、社会学、教育学等人文社科刊物都欢迎）：

1. 在 [`profiles/journals.json`](profiles/journals.json) 中新增期刊预设（如无官方 Word 版面要求，留空 `format` 即沿用投稿基线）；
2. 在 [`SOURCES.md`](SOURCES.md) 中补充官方投稿须知链接、原文摘录与核查日期，并在 [`references/citation-rules.md`](references/citation-rules.md) 登记注释规范要点——**只采信官方原文，不采信未经核对的二手经验贴**；
3. 运行 `./tests/Test-FormatPaper.ps1` 确认全套测试通过。

## 文档

| 文件 | 内容 |
| --- | --- |
| [`SOURCES.md`](SOURCES.md) | 24 刊参数逐条溯源：官方原文、链接、核查日期、项目基线标注 |
| [`references/citation-rules.md`](references/citation-rules.md) | 各刊注释规范要点蒸馏，附官方全文链接 |
| [`references/profile.md`](references/profile.md) | 自定义覆盖配置的字段写法与限制 |
| [`SKILL.md`](SKILL.md) | Agent Skill 定义与 AI 审校协作流程 |
| [`demo/`](demo/README.md) | 虚构演示论文与四份排版成品（DOCX + PDF） |

## English

**tili (体例)** reformats Chinese humanities and social-science journal submissions (`.docx`) to the layout specifications of 24 journals — pure PowerShell, zero dependencies, no Microsoft Word required. It adjusts page geometry, fonts, spacing, headings, block quotes, and footnote styling without touching the body text, footnotes, tables, or tracked changes. After formatting, it runs a read-only citation linter for note-marker placement, endnotes, missing page numbers, merged notes, and simplified/traditional character requirements. Every parameter is traced in [SOURCES.md](SOURCES.md) with either an official source excerpt or an explicit "project baseline" label. Verified on Windows (PowerShell 5.1 & 7), macOS, and Linux via GitHub Actions. Issues and PRs for additional journals are welcome.

## 免责声明

本项目与任何期刊编辑部、出版社、高校均无关联，未获授权亦无背书，刊名仅用于指代投稿目标。预设并非官方模板；即使标注「官方明确」的参数，也仅反映核查当日公开投稿须知的内容，刊物随时可能调整。投稿前务必以编辑部当期要求为准。

## 许可证

[MIT](LICENSE) © 2026 tili contributors
