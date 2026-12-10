# deck-edit-skill — 使用与方法说明

## 用途
把论文/科研材料生成学术汇报 PPT（可编辑 pptx + 页级证据映射 + 演讲备注 + PDF/PNG 渲染件），或对已有 deck 做 **source-preserving 定点编辑**（只改指令要求的页，母版与其余页保持不变），全程版本留痕、逐页 diff、可回退。

## 适用 / 不适用
- 适用：论文转学术汇报（组会/开题/答辩/评审）、按指令改某页内容、压缩/扩写/换受众/换语言、图表引用与数据重绘、真实模板母版适配（16:9 / 4:3 / A4）、多轮迭代带版本记录。
- 不适用：论文精读与文献综述、科研绘图的数据可视化算法、学术文字润色、PPT 软件开发。

## 依赖与安装
- Python 3.8+；`python-pptx`、`Pillow`、`PyMuPDF` 为增强项：
  - 缺 `python-pptx` → `pptx_build.py` 自动降级 stdlib 兜底 `pptx_minimal.py`（仍可编辑），但定点编辑与原生图表不可用（如实标 `partial`）；
  - 缺 `PyMuPDF` → 提取走 `pdftotext`；渲染无法做版面预览。
- 渲染优先级：LibreOffice（`soffice`）→ PDF；`pdftoppm` 或 PyMuPDF → PNG；**都没有时**用内置 `render_fallback.py` 生成版面近似预览（`status=layout_preview`, `is_office_render=false`）。
- 脚本位于本 Skill `scripts/`，调用方式 `python "$SKILL_DIR/scripts/<脚本> ..."`；无平台路径硬编码，输入输出路径全部由参数传入。

## 输入 / 输出
- 输入：`/input/case.json`（case_id、output_contract、材料路径、约束）+ `task.md` + 论文/材料文件（pdf/md/docx/txt）+（编辑任务）起点 pptx +（可选）模板 pptx。
- 输出（`/app/output`）：`result.json`（含 case_id、output_contract 全字段、每页标题/要点/备注/证据内嵌清单）、`deck.pptx`、`deck.vK.json` 快照、`evidence_map.jsonl`、`verify_report.json`、`evidence_check.json`、`layout_log.json`、`versions.jsonl`、`diff_v*.json`、`deck.pdf` + `previews/*.png`、`render_log.json`。

## 调用方式（概要）
按 SKILL.md 五步主流程执行：定位 Skill 目录 → 读契约（`result_init.py` 落骨架）→ 提取/盘点 → 页计划或编辑定位 → 构建+登记版本/定点编辑 → `run_case.py` 一条命令校验+渲染+回填 result.json。详细命令见 SKILL.md，无需额外配置文件。

## 最小调用示例（示意，非正式案例结果）
```bash
SKILL_DIR=/skills/weekly-skill
# 骨架：契约字段逐个原样复制，避免手抄漏字段导致整个 result.json 作废
python "$SKILL_DIR/scripts/result_init.py" --case /input/case.json --out /app/output/result.json
# → {"ok":true,"case_id":"...","contract_fields":["deck_file","evidence","summary"],...}
python "$SKILL_DIR/scripts/extract_pdf.py" /input/paper.pdf --outdir /app/work/extracted
# → {"ok":true,"tool":"pymupdf","pages":12,"figures":6,"page_renders":1,"text_file":".../paper_text.txt","scanned":false}
python "$SKILL_DIR/scripts/pptx_build.py" /app/work/deck.json /app/output/deck.pptx --master /input/template.pptx --log /app/output/layout_log.json
# → builder: python-pptx | warnings: 0
python "$SKILL_DIR/scripts/pptx_edit.py" /app/output/deck.pptx snapshot --label build --versions /app/output/versions.jsonl
# → {"ok":true,"op":"snapshot","version":"v0001","snapshot":"versions/v0001_snapshot_build.pptx"}
python "$SKILL_DIR/scripts/evidence_check.py" --paper /app/work/extracted/paper_text.txt --map /app/work/evidence_map.jsonl --expected-slides 10 --deck /app/work/deck.json --out /app/output/evidence_check.json
# → {"rows":16,"slides_covered":[1,...],"fail":0,"verdict":"pass"} / {"bound":9,"unbound":2,"invented":0}
python "$SKILL_DIR/scripts/pptx_edit.py" /app/output/deck.pptx replace-text --slide 3 --find "38.2" --text "41.7" --versions /app/output/versions.jsonl
# → {"ok": true, "op": "replace-text", "slide": 3, "version": "v0002", "versions_log": "..."}
python "$SKILL_DIR/scripts/pptx_edit.py" /app/output/deck.pptx rollback --to v0001 --reason "改错数字"
# → {"ok":true,"op":"rollback","restored_version":"v0001","sha256_after":"<与 v0001 一致>"}
python "$SKILL_DIR/scripts/pptx_snapshot.py" /app/output/deck.pptx --out /app/output/deck.v2.json
python "$SKILL_DIR/scripts/pptx_verify.py" diff /app/output/deck.v1.json /app/output/deck.v2.json --out /app/output/diff_v1_v2.json
# → diff: 1 ops across slides [3] -> /app/output/diff_v1_v2.json
# 一条命令跑完后处理链（省预算）；红门禁时 result 标 partial + limitations
python "$SKILL_DIR/scripts/run_case.py" --case /input/case.json --paper /input/paper.pdf \
    --plan /app/work/deck.json --evidence /app/work/evidence_map.jsonl --outdir /app/output --slide-cap 10
# → {"ok":true,"gates":{"build":true,"evidence":true,"verify":true,"render":true},"unfilled_contract_fields":[]}
```
result.json 中 `slides` 字段示意（真实运行时逐页完整填写）：
```json
{"slides": [{"no": 3, "role": "result", "title": "主结果", "bullets": ["准确率 41.7%（vs 基线 38.2%）"],
  "figure": {"path": "fig_p5.png", "caption": "Figure 3: ...", "locator": "Fig.3 p.5"},
  "notes": "承上：方法页指出…；强调：41.7 来自 §4.1 原文，未被取整；预判：为何不与 XX 比较→见备用页",
  "evidence": [{"type": "quote", "locator": "§4.1 p.5", "quote": "our method achieves 41.7% ..."}]}]}
```

## deck.json 字段参考（生成路径的页计划输入）
- `deck_meta`：title/audience/language/template/**slide_cap**/font_latin/font_ea。`slide_cap` 必填，`pptx_verify.py` 用它判页数超限。
- 每页：`no`（页号）、`role`（hook/problem/method/result/limitation/conclusion/backup）、`layout`（title|section|bullets|bullets+figure|figure|two-col|table|chart|closing）、`title`、`bullets`（≤5 条，每条 ≤40 字）、`figure`{path,caption,locator}、`chart`{type,categories,series,title,caption,source}、`table`{rows}、`columns`（two-col）、`notes`（40–600 字）、`evidence`（本页证据数组）。可选项 `title_size`/`body_size` 由版面预算回填。
- 版面预算只对 bullets/two-col 等正文版生效；title/closing/section/figure 版不参与字号收缩。
- `layout:"figure"` 带 `bullets` 时图自动进右栏（文字左栏），不带要点才是整页大图，避免文字压图。
- `chart` 由 `series[].values` 显式数值绘制**原生可编辑图表**，必须来自论文数据表并在 `source` 标注表号；禁止用它编造曲线。

## pptx_edit.py 操作与参数
| 操作 | 必需参数 | 说明 |
| --- | --- | --- |
| replace-text | --slide --find --text | 页内定点替换；保留 run/段落格式，跨段落匹配拒绝执行 |
| set-title | --slide --text | 优先写标题占位符；保留首 run 的主题字号/字重/颜色 |
| set-bullets | --slide --bullets-file | JSON 数组或 {"bullets":[...]}；沿用该页正文现有格式 |
| set-notes | --slide --text 或 --text-file | ≥40 字且不得与页面正文重复，否则拒绝写入 |
| set-figure | --slide --image [--caption] [--find] | 默认追加；--find 匹配现有图名/替代文本时才替换 |
| delete-shape | --slide --find | 删除匹配文本的形状 |
| add-slide | --spec [--after] | 从 JSON spec 建新页（title/bullets/notes）；优先复用"标题和内容"版式 |
| snapshot | [--label] | 把当前文件登记为一个版本（构建立即调用，得到 v0001） |
| rollback | --to vNNNN / last [--reason] | 从 `versions/` 快照**按字节还原**；恢复动作记为新版本，历史只增不改 |
| versions | — | 列出版本号/操作/摘要/快照路径/SHA-256 |

**版本与回退**：每次成功编辑同时做两件事——`versions.jsonl` 追加一行历史（ts/op/slide/summary/前后 SHA-256），并把结果文件整份复制到 `versions/vNNNN_<op>.pptx`。只有日志没有快照无法真正回退（重跑 build 还原不了手改页和模板派生页），所以快照是回退的实体。失败编辑不写历史、不留快照。回退后 SHA 与目标版本完全一致，且可再向前回退。

## 失败处理与自查
- 任何环节失败仍写 result.json（status=partial/failed + 原因）；材料缺失、无法判断、运行失败分开写。
- 提交前逐项过 SKILL.md §5 自查清单（字段完整性、证据 pass、版本记录齐、渲染一致、status 诚实）。

## 已知限制
- 定点编辑依赖 python-pptx；缺失时只能走 deck.json 重建路径并如实标注。
- 无 LibreOffice 时 `render_preview.py` 输出 `layout_preview`：这是从 pptx 形状重建的版面近似件（母版装饰、SmartArt、3D 等不可还原），用于检查溢出/压字/比例，**不能当作 Office 导出件**，也不代表主题保真已验收。
- 无法解析的矢量图整页渲染为 PNG 引用，不做数据还原；位图不得用来读数。
- 图表降级：`pptx_minimal` 兜底路径不画图表（会记 warning），此时应改用引用原图或表格。

## 安装与依赖（补充）

建议 Python 3.10–3.12。按需安装：

```bash
python -m pip install --upgrade pip
python -m pip install python-pptx Pillow PyMuPDF
# 可选：扫描 PDF OCR
python -m pip install pytesseract
# 系统还需安装 Tesseract OCR 可执行程序及目标语言数据（例如 chi_sim、eng）
# 预览导出推荐安装 LibreOffice；PNG 生成推荐 Poppler 的 pdftoppm
```

`pytesseract` Python 包本身不包含 Tesseract OCR 引擎。未安装引擎或语言包时，扫描件会在 `manifest.json` 中明确标记 OCR 不可用，不会伪造已提取文本。

## 校验与回归测试

- `pptx_verify.py`：备注缺失/过短、证据映射缺失、页数不符、**超页数上限**、图像缺失、**任意形状（含图片/图表）越界**、页角色缺失均进入 fail/warn 计数；`diff` 模式输出逐页字段级差异（文字、要点、图名称/位置/图注、备注）。
- `evidence_check.py`：空映射、非法 JSON、事实型记录缺少逐字引文、引文不在原文中、页级覆盖缺失均失败；`--deck` 额外做**数值绑定**：页面上的带单位/小数数字若在本页引文与原文中都找不到，判 `unverifiable_number` fail；只在原文出现但未绑到本页则 warn。
- `render_preview.py`：清除本次目标文件的旧预览；先做 ZIP 部件唯一性/结构检查（重复部件会判 invalid）；status 四档：`ok`（Office PDF + 逐页 PNG 且页数一致）、`pdf_only_no_png`、`layout_preview`（无 Office，结构渲染）、`no_renderer`。
- `pptx_edit.py`：replace-text/set-bullets/set-title 保留原 run 与段落格式，跨段落匹配拒绝整体重写；`set-figure` 默认插入而不删除其他图片；每次编辑记录前后 SHA-256 **并把结果整份存为 `versions/vNNNN_*.pptx`**；`rollback` 按字节还原并记为新版本；add-slide 复用 deck 版式并写入 notes。
- `result_init.py`：把 `output_contract` 的全部字段名**机械复制**进 result.json（值置 null），写 `case_id`/`status`/`start_ts`；已有终稿（complete/partial/failed）时拒绝覆盖，需显式 `--force`。避免手抄漏字段导致整份 JSON 作废。
- `run_case.py`：一条命令跑完 extract→骨架→build→快照→evidence→verify→render→回填 result.json，打印 `gates{build,evidence,verify,render}`；任一硬门禁红即把 status 写 `partial` 并在 `limitations` 说明（失败不冒充 complete），退出码 0/1/2 区分全通/有红门禁/致命。
- `pptx_build.py`：模板被当作母版/主题/版式来源，**示例页连同关系一起删除**（不留重复 ZIP 部件）；**占位符只写文本、不覆盖母版字体/配色/字号**；**几何按模板真实页面尺寸缩放**（4:3/A4 不塌版）；无模板时才应用内置样式与版面预算字号。若任务要求编辑已有完整演示稿，应使用局部编辑路径，不要把它作为纯母版传给生成器。

本地快速语法检查与回归：

```bash
python -m compileall -q scripts
python tests/test_regressions.py -v     # 23 项，含 P0 锁定项
```

回归项覆盖：空证据失败、缺备注失败、跨段落替换拒绝、纯 stdlib 兜底、4:3 模板不塌版、模板无重复 ZIP 部件、set-title 保留主题格式、未动页 slide XML 哈希不变、图表为原生可编辑且数值一致、无 Office 时 `layout_preview` 且页数一致、**快照回退后 SHA 完全还原**、**回退未知版本被拒且文件不变**、**result_init 逐字段复制契约且能过校验**、**终稿不被误覆盖**、**超页数上限时 status=partial 且 result 仍合法**。

`pptx_snapshot.py deck.pptx --out deck.v1.json` 可从真实 PPTX 提取页标题、文本、图片位置、备注和哈希，作为编辑前后 Diff 的输入；编辑后必须重新快照，不能重复复制旧的 deck.json 冒充新版本。

`result_validate.py --case /input/case.json --result /app/output/result.json` 检查 `case_id`、状态枚举及 `output_contract` 的全部原始字段是否保留。
