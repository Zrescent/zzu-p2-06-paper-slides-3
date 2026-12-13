# `plan.json` 字段规范

计划是代理阅读全文后的科学策划，不是脚本自动生成的论文摘要。所有字符串使用 UTF-8；页码为 PDF 文件页码，从 1 开始。以下骨架只说明字段，不能直接作为任何论文的答案。

## 顶层

| 字段 | 类型 | 要求 |
|---|---|---|
| `schema_version` | string | 固定 `paper-slides-plan/v1` |
| `paper_title` | string | 从论文首页核实 |
| `audience` | string | 来自 task/case，不自行更换 |
| `duration_minutes` | number | 正数；各页 `seconds` 总和不得超过时长 |
| `slide_count` | integer | 与 `slides` 长度一致 |
| `language` | string | 例如 `zh-CN` |
| `mode` | string | `create` 或 `edit`；edit 需要原稿 |
| `attribution_basis` | string | 区分本文贡献、已有工作和限制的原文依据 |
| `slides` | array | 页级计划，见下节 |
| `limitations` | array | 抽取、证据、材料和交付的已知限制 |
| `changes` | array | 本次适配或编辑的实际变更及理由 |
| `human_confirmations` | array | 仍需报告人确认的科学或材料问题 |

## 每页

| 字段 | 要求 |
|---|---|
| `id` | 稳定且唯一的 `S01` 等 ID；版本比较不靠数组位置猜测 |
| `title` | 页面主题，不夸大结论 |
| `layout` | 可选；必须与模板版式名完全匹配（忽略大小写） |
| `attribution` | `current_paper` / `prior_work` / `method` / `result` / `background` / `limitation` / `meta` |
| `claim` | 本页唯一核心主张 |
| `claim_strength` | `established` / `observation` / `inference` / `speculation` |
| `claim_evidence` | 非标题页必填；引用本页证据 ID |
| `bullets` | 0–7 个对象，每个含 `text` 和本页 `evidence` ID 列表 |
| `evidence` | 本页证据对象列表；非标题页至少一条 |
| `visual` | `none`、原图或原生重绘，见下节 |
| `speaker_notes` | 讲解逻辑、必要限定，不只是重复页面文字 |
| `transition` | 到下一页的叙事关系；末页写收束或问答边界 |
| `seconds` | 正数，建议讲解时长 |

证据对象：

```json
{
  "id": "E31",
  "source_id": "paper",
  "page": 3,
  "locator": "Results / Figure 2 caption",
  "quote": "从该 PDF 页提取文本中逐字复制的句子或图注"
}
```

`quote` 回查忽略空白和大小写，不允许改写、拼接不同页面或凭记忆补写。若 PDF 文本顺序混乱，应复制连续可回查的短句，并在 `locator` 指明版面位置；不要用省略号连接不连续文本。印刷页码可另加 `printed_page`，但不能替代 PDF `page`。

## 原图

```json
{
  "kind": "original_figure",
  "asset_id": "fig_p03_01",
  "figure_label": "Figure 2",
  "caption": "面向听众的简短图意说明",
  "evidence": ["E32"]
}
```

`asset_id` 来自 `source-map.json`；必须在 `asset-review.json` 设 `reviewed: true`。`figure_label` 与复核后的资产标签一致，图注证据必须来自相同 PDF 页。脚本插入原始剪辑 PNG，不把原图伪称为可编辑数据图。

## 原生重绘图

```json
{
  "kind": "redraw_chart",
  "chart_type": "column",
  "source_label": "Table 1 / E41",
  "caption": "依据本页证据重绘，非新增实验",
  "categories": ["方法A", "方法B"],
  "series": [{"name": "指标 (unit)", "values": [1.2, 1.4]}],
  "evidence": ["E41"]
}
```

`chart_type` 支持 `column`、`bar`、`line`。各类别必须有对应数值；每个数值必须出现在本页证据引文中。多系列数值长度一致。单位写入系列名或数据标签，非负柱/条形图纵轴从 0 开始。原生图表嵌入工作表数据，可在 PowerPoint 中编辑。

## 原生重绘表

```json
{
  "kind": "redraw_table",
  "source_label": "Table 1 / E51",
  "caption": "依据本页证据重绘，保留原始单位",
  "columns": ["方法", "指标 (unit)"],
  "rows": [["方法A", 1.2], ["方法B", 1.4]],
  "evidence": ["E51"]
}
```

最多 8 个数据行、6 列；每行与列数一致。数值回查规则与重绘图相同。较大表格应取舍或拆页，不应缩成不可读的小字。

## 无图页与限制页

无图页使用 `{"kind":"none"}`。至少一页 `attribution` 为 `limitation`；若论文明确说明未研究的条件、样本、指标或外部效度，应保留其范围，不把“未报告”写成“证明没有”。对合成或示例材料必须明确标记，不得当作真实研究证据。
