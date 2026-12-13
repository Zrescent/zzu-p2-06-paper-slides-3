# paper-to-academic-slides

独立、无网络的论文转学术 PPT 运行包。代理负责阅读全文和科学策划；脚本负责可重复的 PDF 抽取、证据门禁、真实模板上的原生 PPTX 构建、版本保存、应用渲染与结构复核。

## 安装

需要 Python 3.10+：

```bash
python -m pip install -r /skills/weekly-skill/requirements.txt
```

依赖为 `python-pptx>=1.0,<2`、`PyMuPDF>=1.24,<3`、`Pillow>=10,<13`。本包在 Python 3.12.14、python-pptx 1.0.2、PyMuPDF 2.2、Pillow 12.3.0 上验证。

完整 PDF/PNG 预览需要真实 LibreOffice，命令为 `soffice` 或 `libreoffice`。该路径适用于评测 Linux 环境，使用隔离的 LibreOffice 用户配置和 `impress_pdf_Export`。本包不包含或调用 Windows 专用导出脚本；本机缺少 LibreOffice 时保留原生 PPTX、证据和 `result.json.status=partial`，不生成替代性假预览。

OCR 为可选能力：PATH 中存在 Tesseract 时，低文本页尝试英文 OCR。复杂扫描件和公式仍需人工对照页面渲染。运行不需要 API 密钥，不访问外部模型或仓库。

## 最小实际调用

准备 `/input/case.json`、`/input/task.md`、唯一主论文 PDF 和唯一模板 PPTX。`case.json` 至少包含：

```json
{
  "case_id": "example-case",
  "paper": "paper.pdf",
  "template": "template.pptx",
  "output_contract": {"pptx": "answer.pptx", "pdf": "answer.pdf"}
}
```

先抽取：

```bash
python /skills/weekly-skill/scripts/paper_slides.py extract \
  --case /input/case.json --task /input/task.md --input-root /input \
  --work /app/work --output /app/output
```

代理阅读 `/app/work/paper.md` 与页面渲染，按 `references/plan-format.md` 写 `/app/work/plan.json`，复核图像后写 `asset-review.json`。这不是可选的文本装饰：非标题页证据、限制页和原图复核均为构建门禁。

一次构建并渲染：

```bash
python /skills/weekly-skill/scripts/paper_slides.py run \
  --case /input/case.json --task /input/task.md --input-root /input \
  --work /app/work --output /app/output --plan /app/work/plan.json
```

预期输出包括 `answer.pptx`、`answer.pdf`、`previews/`、逐页证据、讲者备注、验证和版本文件，`result.json.status=awaiting_visual_review`。逐页打开 PNG 后，按 `SKILL.md` 写 `visual-review.json`，再执行：

```bash
python /skills/weekly-skill/scripts/paper_slides.py finalize \
  --case /input/case.json --task /input/task.md --input-root /input \
  --work /app/work --output /app/output
```

视觉复核通过时状态为 `completed`；无渲染器、证据失败或材料缺失均不会伪装为完成。完整执行顺序、编辑原稿规则和失败分支见 `SKILL.md`。

## 文件职责

- `scripts/paper_slides.py`：CLI、阶段状态和最终视觉验收门禁。
- `scripts/ps_common.py`：输入发现、契约文件名、哈希和结果原子写入。
- `scripts/extract_paper.py`：全文、页面渲染、OCR、图注与候选资产。
- `scripts/build_deck.py`：计划验证、模板继承、原生图表/表格、备注、证据和版本。
- `scripts/render_deck.py`：真实 PPTX→PDF→PNG 和渲染报告。
- `references/plan-format.md`：代理计划的完整数据格式。

开源方法调研与本地合成验证位于开发目录的同级 `checks/`，不属于运行时依赖，也不包含正式案例答案。
