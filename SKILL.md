---
name: deck-edit-skill
description: 学术PPT生成与定点编辑技能：从论文/科研材料生成整稿，或对已有deck做source-preserving定点编辑（改文字/压缩/扩写/换受众/换语言/换图/改备注），支持真实模板母版与任意页面比例（16:9/4:3），全程页级证据映射、数值绑定校验、版本留痕、逐页diff、导出渲染校验与无Office时的版面预览。Use when the task asks to generate an academic slide deck from a paper AND/OR edit/revise slides across rounds (学术汇报PPT、改某页、换受众改写、图表替换、模板适配、版本回退、导出不塌版).
---

# deck-edit — 学术PPT生成 + 定点编辑 + 全程可核验

产出三件套，缺一不可：① 可编辑 deck.pptx；② 页级证据映射 evidence_map.jsonl；③ 渲染与版本记录（deck.pdf + previews/*.png + layout_log.json + verify_report.json + versions.jsonl + 逐页 diff）。

## 0. 强制执行协议（置顶，每案例必须最先做，顺序不可换）

0. **定位 Skill 目录（只做一次，此后全用绝对路径）**。不要在命令里依赖评测器的工作目录。
```bash
SKILL_DIR=""
for d in /skills/weekly-skill "$(dirname "$(find /skills /app/submission -maxdepth 3 -name SKILL.md 2>/dev/null | head -1 2>/dev/null)" 2>/dev/null)"; do
  if [ -f "$d/SKILL.md" ]; then SKILL_DIR="$d"; break; fi
done
[ -z "$SKILL_DIR" ] && SKILL_DIR="$(pwd)"
echo "SKILL_DIR=$SKILL_DIR"; ls "$SKILL_DIR/scripts" | head -20
```
后面所有脚本一律写成 `python "$SKILL_DIR/scripts/xxx.py"`；材料与成果路径一律用绝对路径（/input、/app/work、/app/output）。
1. **第 1 步**：`cat /input/case.json` + `cat /input/task.md`——`output_contract` 字段必须原样保留，`case_id` 必须一致；task.md 里的听众/时长/页数/编辑指令是任务事实源。
2. **第 2 步**：**用命令落契约骨架，不要手抄字段名**（漏一个 key 整个 result.json 就作废，这是最常见的整单失分）：
   ```bash
   python "$SKILL_DIR/scripts/result_init.py" --case /input/case.json --out /app/output/result.json
   ```
   它把 `output_contract` 的**全部字段逐个原样复制**（值置 null），并写入 `case_id`、`status="in_progress"`、`run_stats.start_ts`，同时回显 `contract_fields` 清单供你回填。此后每完成一步就填 value；终稿前重跑它不加 `--force` 可确认没有被误覆盖。**即使中途超时/失败，/app/output 里也必须有这个 result.json**。
3. **预算纪律（硬约束）**：评测预算 64 次模型请求 / 900 秒 / 单响应 16384 token。**后处理链一律用 `run_case.py` 一条命令跑完**（等于一次请求完成 extract→骨架→build→快照→证据→校验→渲染→汇总 7 步），不要逐步调用。三次案例的总请求里，规划与修错应占大头，机械步骤不占。
4. **广度优先**：先打通"提取→建deck→构建→校验→渲染→result.json"全链路，交出部分成果；再回头加深质量。禁止在单个环节（如某页措辞）反复打磨而全链路未通。
5. **自熔断**：**自设熔断线 48 请求 / 700 秒**——超线立即收尾：回填 result.json、停新动作。
6. **写盘自检**：每次写 result.json 前先 `python -c "import json;json.load(open('/app/output/result.json',encoding='utf-8'))"` 自检；JSON 非法会丢失全部评分，务必修好再交。
7. **状态四级诚实**：`in_progress`（未完成）/ `partial`（部分完成，写明缺什么为什么）/ `failed`（失败，写明原因，也要交 result.json）/ `complete`（全链路完成）。`run_case.py` 会自动按门禁判定：任一硬门禁红就写 `partial` 并在 `limitations` 说明，**不会把失败报成 complete**。不编造渲染状态、论文数据或软件状态。

## 1. 五步主流程（线性推进；机械步骤合并成一条命令，把预算留给规划与修错）

### Step 1 — 读契约与判断任务类型
```bash
ls -la /input/ && cat /input/case.json && echo "--- task.md ---" && cat /input/task.md
```
- 按 §0 第 1、2 步落契约与骨架；**task.md 里的听众/时长/页数/编辑指令是任务事实源，必须读**。
- 判定任务类型：case.json/task.md 给了**起点 pptx 或要求修改既有页** → 编辑路径（Step 2b、3b）；给论文/提纲**从零生成** → 生成路径（Step 2a、3a）。两条路径都走也允许（先生成后按指令编辑）。
- case.json 声明的页数上限、时长、受众、模板文件路径 → 记入 `/app/work/constraints.json`，并把 **`slide_cap` 写进 deck.json 的 `deck_meta`**（校验器据此判页数超限，缺了这项就没人拦）。
- 模板：`task.md` 说"使用给定模板/母版/版式"时，把模板路径记为 `--master`；**不要把一份已有完整演示稿当模板**（那会清掉它的页面）——编辑已有稿请走 Step 2b。

### Step 2a — 材料提取（生成路径）
```bash
python "$SKILL_DIR/scripts/extract_pdf.py" <材料.pdf> --outdir /app/work/extracted
head -30 /app/work/extracted/paper_text.txt     # 必须确认真实落盘，后续引文都靠它
python -c "import json;print(json.load(open('/app/work/extracted/manifest.json'))['pages'])"
```
- 得 `paper_text.txt`（`===== PAGE n =====` 锚点）+ `figures/fig_p*.png`；扫描件走 OCR，locator 用页码并写入 uncertainty。
- 正文提到的图多于嵌入图（`figure_callouts > figures_total`）时脚本会自动整页渲染 `figures/page_p{n}.png`；引用这类图必须标 `figure_mode:"page_render"`。**位图不能可靠取数**，页面上不得出现"从图中读出"的数字。
- 材料是 md/docx/txt → 直接读，locator 用章节标题。
- 提取失败（退出码 4）→ 如实写 uncertainty，改从题目给出的文本材料组织，不编造原文。

### Step 2b — 盘点起点 deck（编辑路径）
```bash
sha256sum <起点.pptx>   # 记录初始哈希
python "$SKILL_DIR/scripts/pptx_snapshot.py" <起点.pptx> --out /app/work/base_deck.json
```
- 快照读出每页标题/要点/备注/图位置与版式 → 这就是编辑前基线。
- 损坏打不开时如实记录，改走从源材料重建。
- 建初始 evidence_map：把起点页内容对应到论文图/表/章节；对不上的页在 uncertainty 标注，不编造。

### Step 3a — 页计划 + deck.json（生成路径）
- 主线四件套：问题 → 方法 → 结果 → 限制/结论；**按论文贡献排页序，不按章节搬运**。每页：`{"no","role"(hook/problem/method/result/limitation/conclusion/backup),"claim","layout","title","bullets","figure","chart","table","notes","evidence"}`。
- 一页一主张，要点 ≤5 条、每条 ≤40 字；页数超限先砍方法细节页，**不砍结果页与限制页**，取舍记 changelog。
- `layout` 取 `title|section|bullets|bullets+figure|figure|two-col|table|chart|closing`。`figure` 版有要点时图自动占右栏、文字占左栏；无要点才是整页大图。`chart` 是**从数据表重绘的可编辑图表**。
- 图表红线（决定"结果正确性"）：有原始数据表且页面需要 → 可用 `chart` 重绘，`chart.source` 写 `"Table n"`，数值逐字未取整未换算；论文已渲染的实验图/机制图 → 只能 `figure` 引用原图。**禁止假数据曲线、占位图、把示意图当实验结果。**
- `notes` 与页面文字分离（40-600 字）：①承上过渡 ②本页强调点与证据强度 ③一个可能被追问的问题及应对。
- 同时展开 `/app/work/evidence_map.jsonl`：每行 `{"slide_no","claim","type":"figure|table|section|quote","locator":"Fig.1 p.3 / §3.2 / Table 2","quote":"论文原文逐字","figure_mode":null}`。
- **数值绑定硬规则**：页面上出现的每一个带单位/百分号/小数的数字，都必须在该页自己的 evidence 行里有逐字 quote（不只是"论文里出现过"）。结论页复述结果数字时，也要把结果页的 quote 复制到结论页的 evidence 里，否则 `--deck` 校验会判 warn，虚构数字则直接判 fail。

### Step 3b — 编辑定位（编辑路径，source-preserving）
- 只改任务指令点名的页；**其余页与母版/版式保持字节不变**（用 `pptx_edit.py` 定点操作，不用整体重建）。
- 改数字前先核对 evidence_map 里该数字的 quote；改错数字 = 事故。改完把新数字的 quote 补进该页 evidence。
- 增/删页是唯一例外 → 走重建：改 deck.json → Step 4 重跑 build → 快照 v(K+1)。

### Step 4 — 构建 / 定点编辑
```bash
# 生成路径：构建完立刻登记 v0001，此后每次编辑都留有真实回退点
python "$SKILL_DIR/scripts/pptx_build.py" /app/work/deck.json /app/output/deck.pptx --master <模板.pptx> --log /app/output/layout_log.json
python "$SKILL_DIR/scripts/pptx_edit.py" /app/output/deck.pptx snapshot --label build --versions /app/output/versions.jsonl
cp /app/work/deck.json /app/output/deck.v1.json

# 编辑路径（每次成功编辑：versions.jsonl 追加一行 + versions/vNNNN_<op>.pptx 存完整快照）
python "$SKILL_DIR/scripts/pptx_snapshot.py" /app/output/deck.pptx --out /app/output/deck.v1.json
python "$SKILL_DIR/scripts/pptx_edit.py" /app/output/deck.pptx replace-text --slide 4 --find "38.2" --text "38.2（基线）" --versions /app/output/versions.jsonl
python "$SKILL_DIR/scripts/pptx_snapshot.py" /app/output/deck.pptx --out /app/output/deck.v2.json
python "$SKILL_DIR/scripts/pptx_verify.py" diff /app/output/deck.v1.json /app/output/deck.v2.json --out /app/output/diff_v1_v2.json
```
- build 内置版面预算（正文默认 22pt，按 22→20→18→16→14→12→11→10 阶梯收缩）；缩到 10 仍溢出 → **删内容，禁止硬塞**。python-pptx 缺失 → 自动降级 pptx_minimal（stdlib 兜底仍可编辑），layout_log 如实标 `builder: pptx_minimal(fallback)`。
- **模板模式**：传入模板且占位符可用时，标题/正文只写文本、**不覆盖母版的字体/配色/字号**，也不写 `• ` 前缀（母版 bodyStyle 自带项目符号）；几何按模板真实页面尺寸（4:3/16:9/A4）缩放，不假设 16:9。模板自带示例页会连同关系一起删除，**不留下重复 ZIP 部件**（否则 PowerPoint 提示修复）。页脚/页码由母版自带，不改母版。
- 编辑操作规范：

| 意图 | 做法 |
|---|---|
| 改文字/数字 | `replace-text`（先核 quote） |
| 改标题 | `set-title`（保留原 run 的主题字号/字重/颜色） |
| 压缩页 | 要点合并为 ≤40 字短语；单页仍 >700 字 → 删次要要点，不缩字号 |
| 扩写页 | 只能用 evidence_map 已有证据；新事实先补 quote |
| 换受众 | 见 §2 矩阵；术语符号不换 |
| 换语言 | 术语映射见 §2；数字/单位/图号永不翻译 |
| 换图 | `set-figure`；只插源材料真实图，示意标注"示意" |
| 改备注 | `set-notes`；至少 40 字，内置校验拒绝与页面正文高度雷同 |
| 插入新页 | `add-slide --spec x.json`；优先用 deck 自己的"标题和内容"版式，继承主题 |
| 回退到某版 | `pptx_edit.py <deck> rollback --to v0003 --reason "..."`——从 `versions/v0003_*.pptx` 快照**按字节还原**，并把恢复动作记为新版本（历史不删，可再向前回退）；`--to last` 退一步 |
| 查版本历史 | `pptx_edit.py <deck> versions`（版本号/操作/摘要/快照路径/SHA-256） |

### Step 5 — 校验、diff、渲染、result.json 终稿
**首选：一条命令跑完后处理链**（省预算，且失败也会留下合法 result.json）
```bash
python "$SKILL_DIR/scripts/run_case.py" --case /input/case.json --paper /input/<材料.pdf> \
    --plan /app/work/deck.json --evidence /app/work/evidence_map.jsonl \
    --outdir /app/output --slide-cap <N> --template /input/<模板.pptx> --title "<deck 一句话摘要>"
```
- 它依次做：`result_init` 骨架 → `extract_pdf` → `pptx_build` → `snapshot v0001` → `evidence_check --deck` → `pptx_verify`（含页数上限/gates）→ `render_preview` → 回填 `result.json`，最后打印 `gates{build,evidence,verify,render}` 与 `unfilled_contract_fields`。
- 退出码：`0` 全通；`1` 有红门禁（**result 已写盘且标 `partial` + `limitations`**）；`2` 致命。红门禁按 `next` 提示修：改 deck.json 或 `pptx_edit.py` 定点改，然后重跑本命令。
- **编辑轮不要重跑 run_case**（会重建 deck 覆盖你的定点编辑）：只跑下面的校验三件套。

诊断 / 编辑轮单独调用：
```bash
python "$SKILL_DIR/scripts/evidence_check.py" --paper /app/work/extracted/paper_text.txt \
    --map /app/work/evidence_map.jsonl --expected-slides <页数> --deck /app/work/deck.json \
    --out /app/output/evidence_check.json
python "$SKILL_DIR/scripts/pptx_verify.py" /app/output/deck.pptx /app/work/deck.json \
    --evidence /app/work/evidence_map.jsonl --out /app/output/verify_report.json
python "$SKILL_DIR/scripts/pptx_verify.py" diff /app/output/deck.v1.json /app/output/deck.v2.json --out /app/output/diff_v1_v2.json
python "$SKILL_DIR/scripts/render_preview.py" /app/output/deck.pptx --outdir /app/output/previews
python "$SKILL_DIR/scripts/result_validate.py" --case /input/case.json --result /app/output/result.json
```
- `evidence_check` 抓两类问题：引文不在原文（fail）、**页面数字在原文与引文中都找不到（fail）**、数字只在原文但没绑到本页（warn）。fail 必须修，warn 记 uncertainty。
- `verify` 抓：页数不符（fail）、**超页数上限（fail）**、备注缺失/雷同（fail）、计划图未嵌入（fail）、**任意形状越界（fail，含图片与图表，4:3 模板塌版就靠这条拦住）**、正文过密（warn）、页角色缺失（warn）。
- verify/evidence_check 的 fail 项必须修复重跑；warn 项列入 uncertainty。**evidence_check 不过不得交终稿**。
- 编辑轮的"逐页 diff" = `diff` 模式输出（改了哪页/哪个字段/前后值，含 figure 名称/位置/图注变化）+ versions.jsonl 行；两份证据都必须写盘。
- 渲染后抽查 1-2 张 PNG：乱码（换字体）、溢出（删内容）、变形（查图源）。
- `render.status` 四档如实写：`ok`（Office 真导出，PDF+逐页 PNG 且页数一致）/ `pdf_only_no_png` / `layout_preview`（**容器无 LibreOffice，用结构渲染器生成的版面近似预览**，必须同时写 `is_office_render=false`）/ `no_renderer`。**不得把 layout_preview 写成 ok 或声称已用 Office 导出。**
- 回填 result.json 终稿（结构见 §3，含 run_stats），写盘前按 §0 第 5 步自检。

## 2. 受众矩阵与图表红线

| 受众 | 保留 | 压缩 | 备注侧重 |
|---|---|---|---|
| 导师/组会 | 方法细节、进度、数据口径 | 背景铺垫 | 下一步计划与风险 |
| 评审/答辩 | 创新点、证据强度、限制 | 实现细节 | 预判追问+备用页 |
| 跨领域听众 | 直觉解释、类比、结论 | 公式与内部机制 | 术语白话解释 |
| 同行 | 与SOTA对比、消融 | 通识背景 | 可复现细节 |

改写红线：同一概念全稿同一个词；数字/单位/图号永不改写；结论强度与证据一致，不得为受众"加强"语气。

图表红线：①有原始数据表且页面需要 → 可重绘（`chart.source` 记 `"Table n"`，数值逐字一致）；②论文已渲染的实验图/机制图 → 必须引用原图不改写；③**位图/整页渲染只能看结构，禁止从中读数**；④禁止假数据曲线、占位图、把示意图当实验结果。图注用论文图注原文。

## 3. result.json 终稿结构（output_contract 原字段全部保留 + 以下扩展）

```json
{
  "case_id": "...",
  "...output_contract 原字段逐个填...": {},
  "deck": {"file": "deck.pptx", "slides": N, "builder": "python-pptx|pptx_minimal(fallback)",
            "page_plan_summary": "问题x页-方法x页-结果x页-限制x页", "versions": ["deck.v1.json","deck.v2.json"]},
  "slides": [
    {"no": 1, "role": "problem", "title": "...", "bullets": ["...", "..."],
     "figure": {"path": "fig_p3.png", "caption": "论文图注原文", "locator": "Fig.1 p.3"},
     "chart": {"type": "column", "source": "Table 1", "series": [{"name": "...", "values": []}]},
     "notes": "演讲备注全文",
     "evidence": [{"type": "quote", "locator": "§3.2 p.4", "quote": "原文逐字"}]}
  ],
  "evidence_map": ["evidence_map.jsonl 逐行内嵌"],
  "edit_log": {"versions": ["versions.jsonl 逐行内嵌"], "diffs": ["diff_v1_v2.json"],
                "preserved_slides": [1,2,4,5], "edited_slides": [3]},
  "render": {"pdf": "deck.pdf", "previews": "previews/", "status": "ok|pdf_only_no_png|layout_preview|no_renderer",
             "source": "libreoffice|pptx_layout_renderer", "is_office_render": true,
             "page_counts_match": true},
  "verification": {"layout_log": "layout_log.json", "verify_report": "verify_report.json",
                    "evidence_check": "evidence_check.json", "number_binding": {"bound": 9, "warn": 2, "invented": 0}},
  "run_stats": {"start_ts": 1733800000, "end_ts": 1733800900, "verify_rounds": 1,
                 "edit_ops": 0, "trimmed_slides": 0, "budget_notes": "任何真实的过程计数，不编造"},
  "status": "in_progress|partial|failed|complete",
  "uncertainty": ["未能核验/被砍掉的内容与原因"],
  "changelog": ["每轮取舍、编辑与修复记录"]
}
```
**`slides` 数组必须完整内嵌每页标题/要点/备注/证据**——评分器主要读 result.json，不得只给文件路径。失败/部分完成时 `slides` 写已完成页，缺的部分在 uncertainty 说明。

## 4. 异常处置

| 情形 | 处置 |
|---|---|
| 起点pptx损坏 | 如实记录 + 初始哈希；从 deck.vK.json 或源材料重建 |
| 编辑目标文本不存在 | 脚本报 `text not found`；先 verify 查该页实际文本再操作 |
| 改页数后图号错位 | 重跑 evidence_check；fail 行逐条修复 |
| 模板槽位不足 | 独立文本框替代，layout_log 记 `template_slot_insufficient`；不改母版 |
| 模板是 4:3/A4 | build 已按真实页面尺寸缩放；verify 的越界检查会把塌版判 fail，按提示减少图宽/文案 |
| 字体缺失/渲染乱码 | build 已用 fc-list 自动替换缺失 CJK 字体并记 layout_log；仍乱码则挑实际存在字体重建 |
| 备注与页面雷同 | set-notes 拒绝写入；按过渡/强调/预判三件套重写 |
| 版本文件缺失 | versions.jsonl 是唯一事实源；`versions/vNNNN_*.pptx` 是回退实体（缺失则该版不可回退，如实写 uncertainty，不伪造历史） |
| 要退回上一版 | `pptx_edit.py <deck> rollback --to v0003`（或 `--to last`）；回退也记一行新版本，历史只增不改 |
| 生成路径缺 deck.v2.json | 正常：逐页 diff 只对编辑路径强制；生成路径跳过并注明 |
| 页数超限 | verify 判 fail；先砍方法细节页与备用页，保留结果页与限制页；记 changelog |
| python-pptx 缺失 | build 走 pptx_minimal 兜底；定点编辑与图表不可用时如实报 `partial` 并说明 |
| 无 LibreOffice | render 返回 `layout_preview`（版面近似）+ `is_office_render=false`；pptx 仍是最终交付物，uncertainty 写明未做 Office 导出 |
| 导出失败 | render_log 记原因；交 pptx + 已完成部分，status=partial |
| 材料缺图缺数据 | 按现有材料组织；缺失列 uncertainty，不编造 |

## 5. 交付自查清单

- [ ] result.json 含 case_id 与 output_contract 全字段；`slides` 内嵌每页标题/要点/备注/证据
- [ ] 每页一主张；页数 ≤ 上限；要点 ≤5 条/页；每页有 role
- [ ] evidence_map 覆盖全部页；数值页有逐字 quote 且 evidence_check pass（含 --deck 数值绑定）
- [ ] 编辑轮：versions.jsonl 行 + `versions/vNNNN_*.pptx` 快照 + deck.vK 快照 + diff 文件齐；回退命令可执行（回退后 SHA 回到旧值）；preserved_slides 如实
- [ ] 定点编辑未动母版与其他页（抽查 2 页未动页的 slide XML 哈希未变）
- [ ] 图号-引用-图注一致；无占位图/假曲线；图注为原文；重绘图表标了 source
- [ ] notes 全覆盖且非页面复述
- [ ] deck.pdf/PNG 存在且与 pptx 页数一致；render.status 与 is_office_render 如实
- [ ] 模板模式下母版字体/配色/字号/页脚未被覆盖
- [ ] status 四级如实；失败也交了合法 result.json（JSON 自检通过）
