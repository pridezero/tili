# 自定义论文版式

将下例保存为 UTF-8 JSON，只写需要覆盖的字段。加载顺序是通用默认值 → 统一投稿基线（仅在指定期刊时）→ 期刊覆盖值 → `-ProfilePath` 指定的覆盖值。`paragraph` 是所有角色共用的基线，其中同名字段仍可能被角色规则覆盖；要修改指定角色，请用 `roles` 按角色覆盖。支持的角色见 `profiles/default.json`。

```json
{
  "page": { "topMm": 30, "bottomMm": 25 },
  "paragraph": { "line": 1.75 },
  "roles": {
    "heading1": { "sizePt": 15 },
    "footnote": { "sizePt": 10, "lineRule": "exact", "line": 14 }
  },
  "footnoteNumbering": "preserve"
}
```

| 字段 | 含义 |
| --- | --- |
| `page.*Mm` | 纸张与页边距，单位 mm；保留原分节的纵向或横向和页眉页脚间距 |
| `page.singleColumn` | `true` 将分节统一为单栏；`false` 或未设置时保留原栏数 |
| `eastAsia` / `latin` | 中文 / 西文和数字字体 |
| `*Pt` | 字号、段前与段后，单位磅；Word 字号按半磅取整 |
| `alignment` | `left`、`center`、`right`、`both`（两端对齐） |
| `lineRule` / `line` | `auto` 时为倍数；`exact` 固定值、`atLeast` 最小值时为磅 |
| `*Chars` | 缩进，单位为该段字号的字宽；角色可设 `hangingChars` 实现悬挂缩进（如脚注编号与正文对齐） |
| `roles.*.bold` / `roles.*.widthScalePercent` | 指定角色的粗体（`true` / `false`）或字体宽度百分比 |
| `roles.footnote.markSizePt` | 脚注区内自动注号的字号，单位磅；不改正文注号字号 |
| `footnoteNumbering` | `preserve` 保持注号设定、`circled-each-page` 带圈逐页重编、`circled-continuous` 带圈全文连续、`decimal-continuous` 普通数字全文连续 |

未知字段会报错。脚注编号选项只修改 Word 内置自动编号，不转换自定义注号，也不把括号引注变成脚注。带圈数字在不同 Word 版本的字形可能有差异。命令不会检查引文内容、出处或页码是否正确。
