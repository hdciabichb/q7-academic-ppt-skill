# SUBMISSION — 学术 PPT 生成与编辑 Skill（deck-edit-skill）

作品仓库（公开，可匿名访问）：https://github.com/hdciabichb/q7-academic-ppt-skill
（本提交包根目录的 `GITHUB_URL.txt` 第一行给出同一链接；第二行指向本包内入口文件 `SKILL.md`。）

## 好任务

组会、开题、中期、答辩和项目评审里，学术演示稿的返工成本集中在三处：页序与信息取舍反复调整、数值/图注与原文对不上、局部修改误伤母版和其他页。基础 Agent 直接产 PPTX 的典型失败是：整段塞进文本框、凭印象取整、用占位图顶替真实图表、改一页把主题字体配色冲掉、导出后塌版，且事后无法复核改了什么。

本题要的不是"一次生成一份好看的 PPT"，而是在**版本可追踪、科学事实可核验**的前提下生成可编辑学术演示稿，并对既有稿做只影响目标页的定点编辑。这个边界是刻意收窄的：不做论文精读与综述、不做可视化算法本身、不做文字润色、不做 PPT 软件开发。

价值在于把"学术汇报的可信度"变成可执行检查：页面上的每个数字都要能指回原文逐字引文；模板母版的字体/配色/页脚不能被生成器覆盖；一次编辑只动一页，其余页字节不变；没有 Office 的容器里也要给出可看的版面件而不是空口宣称已导出。

## 好作品

入口 `SKILL.md`（frontmatter 含 `name`/`description`），安装到 `/skills/weekly-skill` 后由 Agent 按五步流程执行：

1. **定位与契约**：先解析 `SKILL_DIR`（不依赖评测器工作目录），读 `case.json` 的 `output_contract` 全字段 + `case_id` 与 `task.md` 的听众/时长/页数/编辑指令，用 `result_init.py` **命令式落骨架**（字段名机械复制，不靠手抄）——任何中断都保证输出目录有合法 JSON。
2. **提取或盘点**：生成路径用 `extract_pdf.py` 取 `paper_text.txt`（PAGE 锚点）+ 嵌入图，图多于嵌入时自动整页渲染；编辑路径用 `pptx_snapshot.py` 读出起点稿基线。
3. **页计划或编辑定位**：按贡献排页序（问题-方法-结果-限制），一页一主张；编辑只锁定指令点名的页。
4. **构建或定点编辑**：`pptx_build.py` 版面预算先行；构建后立即 `snapshot` 登记 v0001；`pptx_edit.py` run 级替换，保留格式。
5. **校验与交付**：`run_case.py` 一条命令跑完 evidence_check → verify → render → result.json 回填并打印四个门禁；编辑轮再用 diff + 单步校验复核。

关键方法（都可执行、可复跑）：

- **页级证据映射 + 数值绑定**：每页 `{slide_no,type,locator,quote}`；带数字/单位的事实必须逐字引文，去空白归一化后子串比对，fail-closed。V3 起再加一层**数值绑定**：直接读页面的标题/要点/图表数值，凡是带单位或小数的数字，必须出现在**本页**引文里；原文有但本页没绑 → warn；原文与本页都没有 → 判 `unverifiable_number` fail。这一层专门拦"引文对、页面数字错"的隐性失分。
- **模板不覆盖 + 比例自适应**：传入模板时只清示例页（连关系一起删，避免重复 ZIP 部件导致 PowerPoint 要求修复）、向占位符写纯文本（不写死字体/配色/字号，也不重复加 `•`），几何按模板真实页面尺寸缩放，4:3/A4 不塌版；页脚页码交给母版。
- **source-preserving 定点编辑 + 可执行回退**：`replace-text`/`set-bullets`/`set-title` 在 run 级改写并继承原格式（`set-title` 保留主题字号/字重/颜色），跨段落匹配拒绝整体重写；每次成功编辑追加 versions.jsonl（时间戳/操作/页/前后 SHA-256）**并把结果整份存为 `versions/vNNNN_*.pptx`**；`rollback --to vNNNN` 按字节还原（回退后 SHA 与目标版本一致），恢复动作记为新版本、历史只增不改，因此可再向前回退。只有日志没有快照等于没有恢复路径——重跑 build 还原不了手改页和模板派生页，这是本版专门补的缺口。
- **契约与预算护栏**：`result_init.py` 机械复制 `output_contract` 字段（漏一个 key 整个 result.json 作废，是整单失分的高频点），终稿状态下拒绝误覆盖；`run_case.py` 把后处理 7 步压成一条命令（评测预算 64 请求/900 秒，机械步骤不该占预算），并按门禁判定 `complete`/`partial`：任一硬门禁红就写 `partial` + `limitations`，**失败不冒充完成**。
- **图表数据绑定**：`chart` 用显式 `series[].values` 画**原生可编辑**图表，`source` 标表号，数值逐字；禁止拿它编假曲线；位图与整页渲染只能看结构，不能读数。
- **导出链三降级**：LibreOffice → PDF/PNG（`ok`）；有 PDF 无 PNG（`pdf_only_no_png`）；无 Office 时用结构渲染器生成版面近似件（`layout_preview`，同时写 `is_office_render=false`），绝不把近似件说成 Office 导出。
- **诚实状态**：`in_progress/partial/failed/complete` + uncertainty；材料缺失、OCR 不可用、渲染器缺失、图表降级都如实写。

输入：`/input/case.json`、`task.md`、论文/材料（pdf/md/docx/txt）、可选模板或起点 PPTX。
输出：`/app/output` 下 `deck.pptx`、`deck.vK.json`、`evidence_map.jsonl`、`evidence_check.json`、`verify_report.json`、`layout_log.json`、`versions.jsonl` + `versions/vNNNN_*.pptx` 快照、`diff_v*.json`、`deck.pdf` + `previews/*.png`，以及内嵌每页标题/要点/备注/证据与全部原始契约字段的 `result.json`。
依赖：Python 3.8+；python-pptx / PyMuPDF / Pillow 为可选增强（缺 python-pptx 走 stdlib 兜底构建，缺 PyMuPDF 走 pdftotext）；渲染优先 LibreOffice + Poppler，缺省走结构渲染器。脚本全部按参数取路径，无平台绝对路径硬编码。

## 好效果

**平台三个固定案例的基础 Agent / Skill Agent 对照尚未运行**，因此本文件不声称任何正式质量增益或效率增益；正式效果以平台轨迹、输出文件与对照评测为准。

可独立复跑的本地证据（2026-12-10，Windows + Python 3.13 + python-pptx 1.0.2，本机无 LibreOffice）：

- `python tests/test_regressions.py`：**23/23 通过**（含本轮新增 5 项：快照回退后 SHA 完全还原、回退未知版本被拒且文件不变、result_init 逐字段复制契约且能过校验、终稿不被误覆盖、超页数上限时 status=partial 且 result 仍合法）。
- `run_case.py` 单命令端到端：`gates{build:true,evidence:true,verify:true,render:true}`、`status=complete`、`unfilled_contract_fields=[]`；把 `--slide-cap` 压到 6（计划 7 页）后同一命令返回退出码 1、`status=partial`、`limitations=["gates not met: verify"]`，而 result.json 仍通过契约校验——验证"失败也要留合法结果"。
- 合成论文端到端：6 页 PDF（含 41.7%/38.2%/12.4ms 与嵌入图）→ 提取 `pages=6, scanned=false` → 7 页 deck → 构建 0 warning → `verify fail=0` → `evidence_check pass`（bound 13 / invented 0）→ 渲染 7 页 PDF+7 PNG（`layout_preview`，页数一致）→ `result_validate ok`。
- 模板适配：自建 4:3 模板（10×7.5in）构建 7 页，ZIP 部件无重复、`verify fail=0`；同一模板下 `add-slide` 复用"标题和内容"版式，坐标随页面比例换算。
- 版本与回退：`snapshot v0001` → 连改两页标题（v0002/v0003）→ `rollback --to v0001` 后文件 SHA 与 v0001 完全一致，被放弃的 v0003 快照仍留在 `versions/` 可复查；回退后继续编辑记为 v0005（历史只增不改）。
- 定点编辑：改 1 页标题/文字后，未涉及的 slide XML MD5 完全不变；`versions.jsonl` 记录前后 SHA-256；逐页 diff 抓到 bullets/notes/figure 差异。
- 本机 A/B（`bench/compare.py`，同论文、同工具链、同一批判定脚本；**自建 naive 基线，非平台官方 base Agent**）：naive（段落直灌、无备注、无证据、无页计划）`verify fail=6, notes 0/5, evidence fail`；本 Skill 计划路径 `verify fail=0, notes 7/7, evidence pass, invented=0`。该对照只证明"检查项能被同一脚本区分"，不等同于平台评分。

相对常见开源/商用方案的边界：LLM 直出 PPTX 不保证数字与原文一致，也不留版式证据；模板填充插件不解决定点编辑的连带破坏；商用美化工具不做页级证据映射。本 Skill 的差异点全部以脚本与测试呈现，而不是文档自述——数值绑定、越界门禁、重复部件检查、降级渲染都在失败时**明确报错**而不是静默放过。

本地测试日期：2026-12-10。
