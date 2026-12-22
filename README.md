# chinese-paper-format

`chinese-paper-format` 是一个纯 PowerShell 的本地命令行工具，用于把中文人文社科论文 `.docx` 原稿另存为统一、朴素的投稿排版稿。它直接修改 DOCX 包内的 OOXML 版式属性，不依赖 Microsoft Word、联网服务或额外 PowerShell 模块。

项目的重点是**版面整理**，不是写作或引文校对：工具不会改写正文，不会移动注释，也不会把一种参考文献制度转换成另一种。

## 功能概览

- 一键调整纸张、页边距、正文字体、字号、行距、缩进、对齐、标题层级、独立引文、图表题和脚注文本。
- 保留 Word 原生脚注，并可设置带圈数字逐页重编。
- 内置 24 个中文人文社科期刊的参考预设，可按刊名、带《》的刊名或代号切换。
- 支持用 JSON 文件局部覆盖任意版式参数。
- 原稿保持不变；输出文件已存在时命令会失败，不会覆盖。
- 不需要 Word 即可完成 `.docx` 转换。

## 运行环境

- Windows PowerShell 5.1 或 PowerShell 7+
- 输入必须是 `.docx`
- 转换本身不需要安装 Word
- 只有在你自行用 Word 导出 PDF 时才需要 Word；本项目不要求这一步

## 快速开始

下载或克隆本仓库后，在仓库根目录运行：

```powershell
# 通用论文版式
& '.\scripts\Format-Paper.ps1' -InputPath 'D:\论文\原稿.docx'

# 指定期刊预设
& '.\scripts\Format-Paper.ps1' -InputPath 'D:\论文\原稿.docx' -Journal '史林'

# 使用代号也可以
& '.\scripts\Format-Paper.ps1' -InputPath 'D:\论文\原稿.docx' -Journal 'shilin'

# 明确指定输出位置
& '.\scripts\Format-Paper.ps1' -InputPath 'D:\论文\原稿.docx' -OutputPath 'D:\论文\排版稿.docx'
```

不指定 `-OutputPath` 时，通用版式输出为 `原稿 - 排版.docx`；指定期刊时输出为 `原稿 - <代号> 排版.docx`。输出目录必须已经存在。命令不会覆盖原稿或已有输出。

如果 PowerShell 的执行策略阻止运行本地脚本，请在了解执行策略含义后，按自己的安全策略选择 `powershell -ExecutionPolicy Bypass -File ...` 或其他合适方式运行。

## 期刊预设

`-Journal` 接受表内刊名、代号，也接受带书名号的形式，例如 `-Journal '《历史研究》'`。学报的全称别名也可识别，例如 `北京大学学报（哲学社会科学版）` 会匹配 `pku`。

| 代号 | 期刊 |
| --- | --- |
| `wenshi` | 文史 |
| `zgs` | 中国史研究 |
| `sxyk` | 史学月刊 |
| `zgsh` | 中国社会经济史研究 |
| `lsjx` | 历史教学 |
| `sxjk` | 史学集刊 |
| `zgjjs` | 中国经济史研究 |
| `zglsdl` | 中国历史地理论丛 |
| `zgshkx` | 中国社会科学 |
| `lsyj` | 历史研究 |
| `jdsyj` | 近代史研究 |
| `sjls` | 世界历史 |
| `shilin` | 史林 |
| `zhwslc` | 中华文史论丛 |
| `ahsx` | 安徽史学 |
| `sxsyj` | 史学史研究 |
| `gdwm` | 古代文明 |
| `wsz` | 文史哲 |
| `xsyk` | 学术月刊 |
| `pku` | 北京大学学报（哲学社会科学版） |
| `fudan` | 复旦学报（社会科学版） |
| `bnu` | 北京师范大学学报（社会科学版） |
| `nju` | 南京大学学报（哲学·人文科学·社会科学） |
| `tsinghua` | 清华大学学报（哲学社会科学版） |

查看脚本实际识别的代号与简称：

```powershell
& '.\scripts\Format-Paper.ps1' -ListJournals
```

### 为什么有些输出完全相同

24 个预设都先应用同一个 A4 投稿基线。以下 17 个预设没有额外的刊别 OOXML 覆盖值，因此在同一工具版本下处理同一份输入时，生成的 `.docx` 会逐字节相同：

`wenshi`、`zgs`、`sxyk`、`sxjk`、`zgjjs`、`zglsdl`、`lsyj`、`jdsyj`、`sjls`、`zhwslc`、`ahsx`、`sxsyj`、`xsyk`、`pku`、`fudan`、`bnu`、`nju`

这并不是说这些期刊的投稿要求相同，也不是说它们没有各自的注释体例；它只是说明：在公开材料没有给出可核验的 Word 版面参数时，本项目诚实地使用同一个项目基线，而不把猜测包装成“官方模板”。各刊来源、采用项和未采用项逐条见 [`SOURCES.md`](SOURCES.md)。

其余 7 个预设至少有一个刊别差异：`zgshkx`、`wsz`、`shilin`、`gdwm`、`lsjx`、`tsinghua` 有特定覆盖值；`zgsh` 因官方材料与常见认知存在张力，选择保留原稿脚注编号设置。

## 自定义覆盖

用 `-ProfilePath` 指定一个 UTF-8 JSON 文件，只写需要覆盖的字段：

```powershell
& '.\scripts\Format-Paper.ps1' -InputPath 'D:\论文\原稿.docx' -Journal 'wsz' -ProfilePath 'D:\论文\my-profile.json'
```

加载顺序为：

1. `profiles/default.json` 通用默认值
2. `profiles/journals.json` 中的统一投稿基线（仅在指定 `-Journal` 时）
3. 期刊自身覆盖值
4. `-ProfilePath` 的用户覆盖值

字段、单位、可用角色和限制见 [`references/profile.md`](references/profile.md)。

## 默认识别规则与适用边界

工具优先根据已有 Word 段落样式和大纲级别识别标题、作者、独立引文和图表题；对无样式文档，也会识别摘要、关键词、`一、` 级标题、`（一）` 级标题等常见文本模式。为了获得稳定结果，建议：

- 论文题名使用 Word 的“标题/Title”或明确题名样式；
- 作者行使用作者类样式；
- 独立引文使用“引用/Quote”样式；
- 表格和图片本身可以保留，但工具不会重排表格内部。

工具会尽量保留：

- 原生脚注、脚注引用和脚注文字
- 表格、图片、页眉页脚
- 批注、修订、端注
- 未纳入排版范围的其他 DOCX 部件

工具不会做：

- 不改正文文字，不检查事实、引文内容、出处或页码
- 不把括号引注或参考文献条目转换成脚注
- 不把脚注转换成尾注或文后注
- 不执行《文史哲》“注号置于标点前/后”这类文字级规则
- 不进行简体到繁体转换
- 不排版表格单元格、文本框、内容控件或参考文献条目
- 不读取 `.doc`、PDF、Markdown 或其他非 `.docx` 输入
- 不保证分页在任何机器上都相同；分页受 Word 版本和实际安装字体影响

## 演示文件

[`demo/演示论文.docx`](demo/演示论文.docx) 是一篇完全虚构的演示论文，专门覆盖题名、作者、摘要、关键词、两级标题、正文、独立引文、原生脚注、图表题和小表格。[`demo/output/`](demo/output/) 收录 4 个代表性输出：通用基线、`shilin`、`wsz`、`zgshkx`，各含 DOCX 与 PDF。演示论文的作者、史实叙述、统计表和引文均为虚构，不能当作真实学术文献。详见 [`demo/README.md`](demo/README.md)。

## 参数来源与诚实标注

[`SOURCES.md`](SOURCES.md) 是本项目的核心文档之一。它按期刊列出：

- 官方来源 URL、文件日期或生效日期、关键原文；
- 哪些参数属于 `[官方明确]`；
- 哪些参数属于 `[项目基线]`；
- 哪些官方要求被刻意不采用或目前无法实现；
- 哪些刊物的公开材料不足、冲突或未能核验。

本项目不使用印刷成刊的开本、版心或印前网格来反推投稿要求。成刊版式是出版生产结果，不等于作者投稿时的 Word 版式要求。

## 重要免责声明

- 本项目与任何期刊编辑部、出版机构、学会或高校均无隶属、授权、赞助或背书关系。
- 期刊名称仅以指称事实性投稿对象的名义使用（nominative use）；相关名称的权利仍归各自权利人所有。
- 预设不是任何期刊发布的官方 Word 模板。即使标注为 `[官方明确]` 的参数，也可能因刊物更新、不同稿件类型或编辑部个案要求而变化。
- 投稿前务必查阅该刊当期、纸质刊物或编辑部直接提供的最新投稿须知，并人工核对题名、摘要、注释、参考文献、匿名评审和文件格式要求。
- 对材料冲突或无法核验的刊物，本项目宁可保留基线或原稿设置，也不会把第三方转述冒充官方规则。

## 仓库内容

```text
scripts/Format-Paper.ps1    主程序
profiles/default.json       通用默认版式
profiles/journals.json      24 个期刊预设及别名
references/profile.md       自定义 JSON 字段说明
tests/Test-FormatPaper.ps1  自动测试
demo/                       虚构演示论文与代表性输出
SKILL.md                    Devin 技能清单（不影响命令行独立使用）
SOURCES.md                  逐刊来源与参数标注
```

## 许可证

本项目以 [MIT License](LICENSE) 发布。Copyright (c) 2026 chinese-paper-format contributors。
