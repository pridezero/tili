<div align="center">

<img src="docs/images/wordmark.png" width="480" alt="体例 tili">

**给它一份 `.docx` 原稿，按目标期刊的投稿版式另存一份排版稿——原稿不动，正文一字不改。**

<sub>「体例」取各刊投稿规范里「来稿体例」「注释体例」之意。</sub>

[![License: MIT](https://img.shields.io/badge/License-MIT-blue.svg)](LICENSE)
[![CI](https://github.com/pridezero/tili/actions/workflows/test.yml/badge.svg)](https://github.com/pridezero/tili/actions/workflows/test.yml)
[![PowerShell 5.1+](https://img.shields.io/badge/PowerShell-5.1%2B-5391FE.svg)](#快速开始)
[![Platform: Windows · macOS · Linux](https://img.shields.io/badge/Platform-Windows%20%C2%B7%20macOS%20%C2%B7%20Linux-0078D6.svg)](#快速开始)
[![期刊预设 24 家](https://img.shields.io/badge/%E6%9C%9F%E5%88%8A%E9%A2%84%E8%AE%BE-24%20%E5%AE%B6-9E2B25.svg)](#期刊名单)
[![无需 Word](https://img.shields.io/badge/%E6%97%A0%E9%9C%80-Word-success.svg)](#功能特性)

[效果预览](#效果预览) · [功能特性](#功能特性) · [快速开始](#快速开始) · [期刊名单](#期刊名单) · [参数出处](SOURCES.md) · [引注规范](references/citation-rules.md) · [English](#english)

</div>

## 效果预览

同一篇演示论文，四种版式的首页对比——通用基线疏朗、《史林》紧凑密实、《文史哲》行距居中、《中国社会科学》脚注区明显偏大：

<img src="docs/images/compare-first-page.jpg" width="760" alt="四种版式首页对比">

脚注特写：左边是通用版式的宋体 9 磅，右边是《中国社会科学》按官方投稿须知排的仿宋五号：

<img src="docs/images/compare-footnote.png" width="760" alt="脚注对比">

演示论文通篇虚构，专为展示排版效果而写，见 [`demo/`](demo/README.md)。

## 功能特性

- **24 家期刊预设**——《历史研究》《中国社会科学》《史林》《文史哲》……刊名、带书名号、写代号都认
- **9 刊版式有官方出处**——逐条溯源到投稿须知原文；其余刊物诚实标注为项目基线，不冒充官方模板
- **引注核对提醒**——转换后机械检测注号位置、尾注、疑似缺页码、并注等六类问题，只报告、不改字
- **零依赖**——Windows 自带的 PowerShell 就能跑，不装 Word，不联网
- **原稿安全**——输出另存新文件，同名报错不覆盖；正文文字、注号位置、引文内容一概不动

它只管版面：纸张、页边距、字体字号、行距、缩进、标题、独立引文、脚注样式。引文内容对不对、该用脚注还是文后注，得你自己把关。

## 快速开始

```powershell
# 通用论文版式
.\scripts\Format-Paper.ps1 -InputPath 'D:\论文\原稿.docx'

# 按《史林》的版式（写代号 shilin 效果一样）
.\scripts\Format-Paper.ps1 -InputPath 'D:\论文\原稿.docx' -Journal '史林'

# 随时查看完整期刊名单
.\scripts\Format-Paper.ps1 -ListJournals
```

排版稿默认存在原稿旁边，文件名带"排版"字样；同名文件已存在时报错退出，不覆盖。指定输出位置加 `-OutputPath`。系统执行策略拦脚本的话，按自己的判断用 `powershell -ExecutionPolicy Bypass -File ...` 之类的方式跑。

**平台**：Windows 用系统自带的 PowerShell 5.1 就行，装了 PowerShell 7 更好；macOS 和 Linux 装一个 PowerShell 7（`brew install --cask powershell` 或[官网下载](https://learn.microsoft.com/powershell/scripting/install/installing-powershell)），用法完全一样。脚本是纯 .NET 的 zip/XML 操作，没有平台专有代码，Windows（PowerShell 5.1 / 7）、macOS 和 Linux 均已接入 GitHub Actions 自动化测试持续验证。

**配合 AI 助手（可选）**：仓库根目录自带 [`SKILL.md`](SKILL.md)，兼容通用的 Agent Skills 规范。把整个仓库放到 AI 助手的 skills 目录（如 `.agents/skills/tili/`、`.claude/skills/tili/` 或 `.devin/skills/tili/`），之后用大白话说「按《史林》帮我排版 xxx.docx」就行，不用记命令。排版完助手还能按 [`references/citation-rules.md`](references/citation-rules.md) 逐条审校脚注著录——改写引文内容脚本做不了，AI 做得动，但无论谁改，改完都要逐条亲自核对。

## 版式有据可查的刊物

下面这些刊物在官网、官方采编平台或刊内启事里**明确写了**投稿版面要求，预设按官方原文实现。每条参数的出处、原文摘录和核查日期见 [`SOURCES.md`](SOURCES.md)。

### 史林 `shilin`

官方《电子稿格式说明》（上海社科院历史所，2022-09-09）写得非常细，是全部预设里实现得最完整的一家：正文**五号宋体、单倍行距**；篇名**二号宋体加黑居中**；二级标题四号宋体加黑居中，三级标题五号宋体左对齐；成段引文五号楷体，上下不空行；图表题小五宋体加黑居中。

### 文史哲 `wsz`

按官方《文史哲》撰稿格式（山东大学，2021-03-01）：正文**宋体五号、1.15 倍行距**；独立引文楷体、整体缩进 2 格；脚注每页单独排序。注意"注号放标点前还是后"是文字层面的规则，工具管不着，得人工核对。

### 中国社会科学 `zgshkx`

按杂志社《投稿须知》（2025-10-31 发布，2026-01-01 起施行）：A4 纸；研究论文正文**宋体小四**；页下注每页单独编号，**注文五号仿宋**。官方还要求 36 字×35 行的版心网格，这个依赖 Word 文档网格和打印机度量，工具用 A4 加可读行距近似，没有逐字复刻。

### 古代文明 `gdwm`

按东北师范大学官网《征稿启事》：MS-Word 排版，**正文五号字**，通一栏，页下注每页另起。

### 史学月刊 `sxyk`

按河南大学《敬告作者和读者》（2018-11-06）：A4 纸打印，36 行×36 字，**用较宽行距**；页下注每页重新编号。

### 历史教学 `lsjx`

按刊内《投稿须知》（2024-06-01 起生效）：Word 标准版式即可，**无须分栏**，字号小四或五号为宜；注释用 Word 引用功能插入脚注。

### 中华文史论丛 `zhwslc`

按《中華文史論叢》來稿體例：A4 型纸单面打印，**行距保持疏朗**；当页脚注、每页另起编号。特别提醒：该刊要求**标准繁体字**投稿，本工具不做简繁转换，交稿前要自己转好。

### 中国历史地理论丛 `zglsdl`

按官方采编平台《投稿须知》：正文用宋体、引文用楷体，以方便浏览为准；脚注①②③每页重新编码，不用尾注。

### 清华大学学报 `tsinghua`

按官方采编平台《投稿须知》：**图题表题用小五黑体**，表内文字小五宋体。表格内部的排版超出本工具范围，图表题可以排。

## 其余刊物

《历史研究》《近代史研究》《世界历史》《文史》《史学集刊》《中国经济史研究》《中国史研究》《安徽史学》《史学史研究》《学术月刊》和北大、复旦、北师大、南大四家学报，公开投稿须知里只规定了引文注释体例，**没有写 Word 该用什么字号行距**。这些刊物统一套用项目的 A4 投稿基线（宋体小四、1.5 倍行距、脚注带圈逐页重编；其中《文史》另按官方撰写格式设定了独立引文缩进），SOURCES.md 里逐条标了「项目基线」，不会把猜测说成官方要求。

《中国社会经济史研究》`zgsh` 单独提一句：官网投稿须知写的是"文后注"，和外界对该刊的普遍认知有出入，所以它的预设**不动原稿的脚注编号**，投之前务必自己核实该刊当前的要求。

## 期刊名单

`-Journal` 接受刊名、带书名号的刊名和代号：

| 代号 | 期刊 | 代号 | 期刊 |
| --- | --- | --- | --- |
| `lsyj` | 历史研究 | `shilin` | 史林 |
| `zgs` | 中国史研究 | `zhwslc` | 中华文史论丛 |
| `jdsyj` | 近代史研究 | `ahsx` | 安徽史学 |
| `sjls` | 世界历史 | `sxsyj` | 史学史研究 |
| `wenshi` | 文史 | `gdwm` | 古代文明 |
| `sxyk` | 史学月刊 | `wsz` | 文史哲 |
| `zgsh` | 中国社会经济史研究 | `xsyk` | 学术月刊 |
| `lsjx` | 历史教学 | `pku` | 北京大学学报（哲学社会科学版） |
| `sxjk` | 史学集刊 | `fudan` | 复旦学报（社会科学版） |
| `zgjjs` | 中国经济史研究 | `bnu` | 北京师范大学学报（社会科学版） |
| `zglsdl` | 中国历史地理论丛 | `nju` | 南京大学学报（哲学·人文科学·社会科学） |
| `zgshkx` | 中国社会科学 | `tsinghua` | 清华大学学报（哲学社会科学版） |

## 排版之外的引注提醒

转换结束后，脚本对原稿做一轮机械检测并打印「引注核对提醒」。**只报告、不改字**，目前覆盖六类高置信度问题：

- 注号位置不对——已核实规则的刊物分「标点后」（历史研究、近代史研究、中国社会科学、史学集刊、中华文史论丛）和「标点前」（文史、文史哲正文）两派，逐一对照正文每个注号的前后字符；
- 用了尾注——这些刊物全是脚注体系，《中国历史地理论丛》明确不用尾注；
- 文末有「参考文献」节——脚注体系刊物一般不要，北大明确要求文末取消参考文献；
- 脚注疑似缺页码——含年份和书名号、看似现代出版物引文却找不到「第X页」；
- 疑似并注——一条脚注里塞了多条文献，《中华文史论丛》明确禁止合并注号；
- 简体字——《文史》《中华文史论丛》要求标准繁体字。

机械检测可能有误报，更有大量检测不到的东西：著录顺序、再次出注省略、版本对错，这些才是各刊注释规范的大头。24 刊能找到的规范全文已蒸馏成要点并附官方链接，收在 [`references/citation-rules.md`](references/citation-rules.md)——排版完成后照着它逐条核对脚注，是投稿前绕不开的一步。各刊规范差异比想象的大，换刊投稿脚注必须重新核对。

## 自定义覆盖

刊物临时改了要求，或者手上有编辑部给的模板？把要改的字段写进一个 JSON，用 `-ProfilePath` 传入：

```powershell
.\scripts\Format-Paper.ps1 -InputPath '原稿.docx' -Journal 'wsz' -ProfilePath '我的覆盖.json'
```

加载顺序：通用默认值 → 期刊投稿基线 → 期刊覆盖值 → 你的覆盖值。字段写法和限制见 [`references/profile.md`](references/profile.md)。

## 它做什么、不做什么

标题、摘要、关键词、独立引文这些段落，工具优先看 Word 样式和大纲级别来认；没样式的文档，就按 `一、`、`（一）` 这类常见编号和文本特征猜。想要稳定效果，最好在原稿里把题名、作者、独立引文的样式标好。

会保留的东西：原生脚注、表格、图片、页眉页脚、批注、修订。不会动的东西：正文文字、注号位置、引文内容。

明确不做的：

- 不把括号引注改成脚注，也不在脚注和文后注之间转换
- 不做简体转繁体
- 不排表格内部、文本框、参考文献条目
- 不吃 `.doc`、PDF、Markdown，只认 `.docx`
- 不保证换机分页一致，分页取决于 Word 版本和机器上装的字体

## 文档

| 文件 | 内容 |
| --- | --- |
| [`SOURCES.md`](SOURCES.md) | 24 刊参数逐条溯源：官方原文、链接、核查日期、项目基线标注 |
| [`references/citation-rules.md`](references/citation-rules.md) | 各刊注释规范要点蒸馏，附官方全文链接 |
| [`references/profile.md`](references/profile.md) | 覆盖配置的字段写法与限制 |
| [`demo/`](demo/README.md) | 虚构演示论文与四份排版成品（DOCX + PDF） |

## English

tili (体例) reformats Chinese humanities and social-science journal submissions (`.docx`) to the layout specifications of 24 journals — pure PowerShell, no Microsoft Word required. It adjusts page geometry, fonts, spacing, headings, block quotes and footnote styling, and never touches the text itself. After conversion it prints a citation checklist covering note-marker positions, endnotes, missing page numbers and similar mechanical issues. Every layout parameter is documented per journal in [SOURCES.md](SOURCES.md) with its official source or an honest "project baseline" label. Documentation is in Chinese; issues and pull requests are welcome.

## 免责声明

这个项目和任何期刊编辑部、出版社、高校都没有关系，没人授权也没人背书，刊名只是拿来指代投稿对象。预设不是官方模板；就算标了"官方明确"的参数，也只是核查那天公开投稿须知里的写法，刊物随时可能改。投稿之前，务必以编辑部当期的要求为准。

## 许可证

[MIT](LICENSE)。Copyright (c) 2026 tili contributors。
