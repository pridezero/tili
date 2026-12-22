---
name: chinese-paper-format
description: 一键排版中文人文社科 Word 论文，按期刊名或代号切换排版预设，另存为新的 DOCX。
argument-hint: "[DOCX 路径] [可选：期刊名或代号]"
---

# 中文论文一键排版

用户要把中文论文 `.docx` 按统一版式或指定期刊排版时，用本技能。从请求里提取原稿路径和期刊名：没指定期刊就用通用版式，指定了就传 `-Journal`；刊名对不上名单时不要自己猜着换，先问用户。本技能目录下的 `scripts/Format-Paper.ps1` 是主程序，在本地跑，需要 Windows PowerShell 5.1 或 PowerShell 7，不需要 Word、联网或装模块。

假设用户把仓库放在了 `.devin/skills/chinese-paper-format/`，在项目根目录执行：

```powershell
& '.\.devin\skills\chinese-paper-format\scripts\Format-Paper.ps1' -InputPath 'D:\论文\原稿.docx'
& '.\.devin\skills\chinese-paper-format\scripts\Format-Paper.ps1' -InputPath 'D:\论文\原稿.docx' -Journal '北京大学学报'
```

如果实际安装路径不同，按实际路径调整。可以用 `-OutputPath` 指定输出位置；不指定时，通用版式在原稿旁生成 `原稿 - 排版.docx`，指定期刊时生成 `原稿 - <代号> 排版.docx`。不会覆盖原稿或已有输出。成功后把输出路径和实际用的版式告诉用户，提醒抽查标题识别、分页和脚注呈现。

## 期刊切换

内置 24 个期刊参考版式，`-Journal '历史研究'`、`-Journal '《历史研究》'`、`-Journal 'lsyj'` 等价。完整名单见 [`README.md`](README.md)，也可以跑：

```powershell
& '.\.devin\skills\chinese-paper-format\scripts\Format-Paper.ps1' -ListJournals
```

所有预设共用 A4 和四边 25.4 mm 的投稿基线，刊方明确写了的按刊方校准，没写的沿用基线。注意 24 家里有 17 家输出完全相同，用户惊讶的话如实解释：那些刊物的官方投稿须知没规定 Word 字号行距，不是工具出错了。[`SOURCES.md`](SOURCES.md) 逐刊区分「官方明确」和「项目基线」。用户有编辑部模板或最新投稿须知时，用 `-ProfilePath` 以用户的值覆盖。用户选《中国社会经济史研究》时提醒一句：该刊公开须知写的是文后注，工具不会转换注释载体，投前需自行核实。

## 默认版式

不传 `-Journal` 时的通用版式：A4，上下 25.4 mm、左右 31.75 mm；正标题黑体 18 磅居中，一级、二级小标题黑体 14、12 磅；摘要和独立引文楷体；正文宋体 12 磅、西文 Times New Roman、1.5 倍行距、首行缩进 2 字、两端对齐；脚注宋体 9 磅、固定行距 13 磅、带圈数字逐页重编。这是项目自定义的常见手稿样式，不是任何刊物的官方要求。

默认值见 [`profiles/default.json`](profiles/default.json)，覆盖字段写法见 [`references/profile.md`](references/profile.md)。做不到的规则（文字级注号位置、简转繁、引文著录）不要承诺，也不要替用户改写引用或参考文献。

## 保留与限制

- 排版主文段落和脚注文本；优先按 Word 样式和大纲级别认标题，没样式的按摘要、关键词、`一、`、`（一）` 等文本模式认。作者行和独立引文最好在原稿里标好样式。
- 不改正文文字、不动注号；表格、图片、页眉页脚、批注、修订、端注原样保留。不会往文档里加页脚、标识或属性，也不清原稿已有的元数据。
- 不排表格内部、文本框、内容控件、参考文献条目；不吃 `.doc`、PDF、Markdown。分页由 Word 和实际字体决定，换台机器可能不一样。
