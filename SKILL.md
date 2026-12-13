---
name: paper-to-academic-slides
description: 从真实论文全文和指定模板生成页级证据可追溯、原生可编辑的学术 PPTX，并导出逐页备注、证据清单与真实 PDF/PNG 预览。适用于论文汇报、组会报告、论文答辩式解读及已有幻灯片的证据保持型改编；必须读取实际论文、task.md、case.json 与 output_contract，不可凭空补写结果。
---

# 论文转学术 PPT

## 目标与边界

把论文全文转化为围绕**问题—方法—关键结果—边界**的学术演示。每页绑定稳定页 ID、主张、贡献归属、证据强度、论文证据位置、图表来源、讲解备注、转场和建议时长。原图引用与可编辑重绘分开；使用真实模板母版和版式；交付原生可编辑 PPTX、逐页证据与备注、版本记录以及由实际 PPTX 导出的 PDF/PNG。

不得凭题名、领域标签或预设提纲补写实验、数值、图号、限制或结论。不得把已有工作写成本文贡献，不得删除原文的不利结果、适用范围和限定词。PDF 页码按文件从 1 计数；只有能核实印刷页码时才另记 `printed_page`。

## 运行目录与输入发现

评测安装根目录为 `/skills/weekly-skill`。所有路径相对于该目录解析，不依赖开发机路径。

1. 读取 `/input/case.json`、`/input/task.md`；若存在 `/input/environment/resources.yaml`，读取可用资源和工具约束。
2. 逐个解析 `case_id`、原始 `output_contract` 全字段、听众、时长、页数、语言、编辑范围、禁止改动项和目标格式。输出文件名由契约确定；契约未指定时使用默认名。
3. 检查实际材料。脚本优先识别 `paper`/`paper_pdf`/`pdf`、`template`/`template_pptx`、`source_deck`/`original_pptx` 字段；仅在根目录有唯一候选时自动选择 PDF/PPTX。多个候选且未明确指定时停止并报告，不猜测主论文或模板。
4. 在 `/app/work` 写中间文件，在 `/app/output` 写交付物。论文、模板和原稿只读；编辑任务从原稿副本开始，保留原稿哈希、变更和回退版本。
5. 单次运行预算为 64 次模型请求、900 秒、每次含推理最多 16384 tokens。先运行抽取并保存 `result.json`，再策划和构建；至少预留 2–3 分钟用于真实渲染和修复。

## 阶段一：全文抽取与核对

```bash
python /skills/weekly-skill/scripts/paper_slides.py extract \
  --case /input/case.json --task /input/task.md --input-root /input \
  --work /app/work --output /app/output --ocr auto --dpi 144
```

读取以下实际产物，而不是只看抽取报告：

- `/app/work/paper.md`：带 `PDF_PAGE` 标记的全文；逐页阅读，不以摘要代替全文。
- `/app/work/paper-text/page-NNN.txt`：证据回查所用页面文本。
- `/app/work/page-renders/page-NNN.png`：真实版面，用于核对图、表、图注、章节、页码、单位、双栏顺序和公式。
- `/app/work/source-map.json`：页面、图注、候选图和表格索引。
- `/app/work/assets/*.png`：候选图剪辑；候选不等于已确认图。
- `/app/work/extraction-report.json`：低文本页、OCR、未定位图和无图号候选。

低文本页在 `--ocr auto` 下尝试本机 Tesseract 英文 OCR；扫描件、公式、中文或复杂版面必须结合渲染人工阅读。OCR 不可用且任务要求 OCR 时，以 `--ocr required` 明确失败。不得把 OCR 猜测写成确定数值。

### 图表复核

在 `/app/work/asset-review.json` 记录人工判断，键为 `asset_id`：

```json
{
  "fig_p03_01": {
    "reviewed": true,
    "label": "Figure 2",
    "review_note": "已对照 PDF 第3页渲染，图号、图注、裁切和单位一致"
  }
}
```

可修正候选的 `label`、`caption` 和 `printed_page`，但必须保留复核说明。若图号与画面不符、图注不完整、图像跨页或自动裁切错误，不使用该资产；在计划的 `limitations` 和 `human_confirmations` 记录。禁止仅按图像列表顺序猜测 Figure 1/2。

## 阶段二：代理撰写页级计划

完整字段见 `references/plan-format.md`。将计划写为 `/app/work/plan.json`，顶层 `schema_version` 必须为 `paper-slides-plan/v1`。

每页必须明确：

- `attribution`：`current_paper`（本文贡献）、`prior_work`（已有工作）、`method`、`result`、`background`、`limitation` 或 `meta`。在 `attribution_basis` 写明区分依据。
- `claim` 与 `claim_strength`：分别使用 `established`、`observation`、`inference`、`speculation`。既定结果写为结果，推断写为推断；范围由原文的对象、条件和指标限定。
- `evidence`：每条含 `id`、`source_id: paper`、PDF `page`、`locator`（章节/图注/表注）和逐字 `quote`。引文可在该页忽略空白与大小写回查。页内主张、要点和图表用证据 ID 连接。
- `speaker_notes`、`transition`、`seconds`：备注解释证据与限定，转场说明下一页逻辑关系；逐页秒数总和不得超过指定时长。
- `visual`：`none`、`original_figure`、`redraw_chart` 或 `redraw_table`。原图必须有已复核 `asset_id`、匹配图号和同页图注证据；重绘必须提供原生数据、来源标签和证据，所有数值能在本页引文中出现，单位不可丢失。

至少一页为 `limitation`。若原文没有局限段，可写“原文未报告某方面限制”，但必须绑定能支持该判断的章节范围和证据；不得补造限制。短页数下可将限制与结论合并，不能省略边界。

围绕指定听众选择解释深度，围绕指定页数取舍材料。不要固定堆砌“背景/相关工作/方法/实验/总结”；每页只承担一个可证据化的核心主张。优先使用本文关键图表，不把整页论文截图当成幻灯片。

## 阶段三：真实模板与原生构建

```bash
python /skills/weekly-skill/scripts/paper_slides.py build \
  --case /input/case.json --task /input/task.md --input-root /input \
  --work /app/work --output /app/output --plan /app/work/plan.json
```

构建器执行硬门禁：计划页数/时长、证据逐字回查、证据 ID、限制页、资产复核、图号—页码一致性、重绘数值与来源、模板版式名称、PPTX 重开、原生文本、备注完整性和形状边界。数字未在引文逐项出现或含强结论措辞时写入警告，代理必须回原文判断，不得忽略。

- 创建任务以真实模板 PPTX 为底，保留其母版、版式、主题和页面尺寸；示例页会被移除，新增页继承所选版式。`layout` 可指定模板中真实存在的版式名。
- `mode: edit` 必须提供并读取 `source_deck`。脚本先保存原稿逐页文本和哈希，再从原稿副本生成版本；原稿不修改。独立模板与原稿同时存在且不同时，不静默合并母版，报告需人工统一。
- 标题、主张、要点、来源和备注均为原生文本；重绘表为原生表格，重绘图为带嵌入数据的 PowerPoint 图表。只有论文原图作为图片插入，并写替代文本与来源。
- 非负柱状图/条形图纵轴从 0 开始；单系列图显示含单位的系列名，避免截断轴夸大差异。

首版会立即保存到 `/app/output`，同时生成 `validation.json`、逐页证据、讲者备注和 `versions/vNNN`。再次构建生成新版本，不覆盖历史版本。

## 阶段四：真实渲染、逐页复核与定稿

```bash
python /skills/weekly-skill/scripts/paper_slides.py render \
  --case /input/case.json --task /input/task.md --input-root /input \
  --work /app/work --output /app/output --dpi 144
```

渲染仅使用 PATH 中的 LibreOffice (`soffice`/`libreoffice`)，通过隔离用户配置和 `impress_pdf_Export` 导出，适用于评测 Linux 环境。PDF 必须由当前 PPTX 经真实应用导出，PNG 必须逐页来自该 PDF；禁止用另一套排版生成“预览”。未找到 LibreOffice 时保留 PPTX 和证据，`result.json.status=partial`，不伪造 PDF/PNG，也不回退到 Windows 专用脚本。

逐页打开 `/app/output/previews/slide-NNN.png`，检查：

- 页数、母版继承、字体替换、缺字、溢出、遮挡、图像拉伸、小字号可读性；
- 标题和正文是否对应，图号、图注、页码、单位、表格行列和图表轴是否正确；
- 原图与重绘标识是否清楚，来源是否可读，限制是否被弱化；
- 备注中的主张、证据、讲解和转场是否与页面一致。

若需修改，更新计划或资产复核后重新 `build` 和 `render`。旧视觉复核会因 PDF/PNG 哈希变化失效，必须重新查看。复核通过后写 `/app/output/visual-review.json`：

```json
{
  "reviewed": true,
  "reviewer": "agent",
  "reviewed_at": "ISO-8601 时间",
  "verdict": "pass",
  "render_pdf_sha256": "复制 render-report.json 的 pdf_sha256",
  "preview_sha256": {"previews/slide-001.png": "复制当前逐页哈希"},
  "slides_reviewed": ["previews/slide-001.png"],
  "observations": ["逐页实际观察"],
  "limitations": []
}
```

`preview_sha256` 和 `slides_reviewed` 必须覆盖当前全部页面。发现问题时 `verdict` 不可用 `pass`；可修复则修复，不可修复则记录问题并保留 `partial`。最后运行：

```bash
python /skills/weekly-skill/scripts/paper_slides.py finalize \
  --case /input/case.json --task /input/task.md --input-root /input \
  --work /app/work --output /app/output
```

## 最小调用与预期状态

最小实际输入为 `case.json`、`task.md`、一篇论文 PDF 和一个模板 PPTX；计划由代理阅读全文后产生，包内不提供论文答案。完整一次调用为：

```bash
python /skills/weekly-skill/scripts/paper_slides.py run \
  --case /input/case.json --task /input/task.md --input-root /input \
  --work /app/work --output /app/output --plan /app/work/plan.json
```

预期依次产生 `awaiting_plan`（仅 extract）、`awaiting_render`（build 后）和 `awaiting_visual_review`（render 后）；逐页查看并写视觉复核后，`finalize` 产生 `completed` 或 `completed_with_limitations`。脚本不会替代理编造计划或视觉通过结论。

## 失败与部分完成分支

| 情形 | 行为 |
|---|---|
| 缺论文、多个候选未指定、缺 task.md | `failed`，说明缺材料，不生成内容 |
| 无计划、引文不能回查、证据 ID 未登记、缺限制页 | `failed`，在生成 PPTX 前阻断 |
| 图号错配、图页不一致、图像未视觉复核、重绘数值无来源 | `failed`，列出具体页和资产 |
| 指定版式不存在、页数/时长不符、PPTX 重开失败 | `failed`，不宣称完成 |
| 无真实模板 | 使用默认母版并记录明显局限，需人工确认 |
| 无 OCR 但页面必须 OCR | `failed`；非强制时记录低文本页和不确定性 |
| 无 LibreOffice (`soffice`/`libreoffice`) | 保留可编辑 PPTX，`partial`，不生成假预览，不调用其他平台脚本 |
| PDF 页数不符或真实应用导出失败 | `failed`，保留已有产物和错误 |
| 视觉复核缺失、过期或未通过 | `awaiting_visual_review` 或 `partial`，不得定稿 |

所有退出路径均尽量写 `/app/output/result.json`，保留原始 `case_id` 和 `output_contract` 全字段，并记录实际文件、来源、阶段状态、局限、变更、版本和人工确认事项。`failed`、`partial`、缺材料和无法判定不可混写为成功。

## 交付清单

- 契约指定的原生可编辑 PPTX；
- 由该 PPTX 真实导出的 PDF 和 `previews/slide-NNN.png`、联系表；
- `evidence/slide-evidence.json`、`.md`、`source-map.json`、`paper-text.md` 和实际资产复核；
- `notes/speaker-notes.md`，且 PPTX 每页内嵌同样备注；
- `validation.json`、`render-report.json`、当前 `visual-review.json`；
- `version-log.json` 与 `versions/vNNN/`；
- `result.json`，保留契约、来源、状态、局限、变更和版本。

## 依赖与复核责任

Python 3.10+；运行依赖见 `requirements.txt`。文本抽取和渲染使用 PyMuPDF，PPTX 使用 python-pptx，图像使用 Pillow。完整预览另需 LibreOffice；OCR 可选 Tesseract。运行时不需要 API 密钥或网络。结构检查、引文回查和真实渲染能够发现相应错误，但不能代替报告人对贡献归属、科学解释和受限材料的最终判断。
