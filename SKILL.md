---
name: academic-ppt-generate-edit
description: 从论文、数据和真实模板生成学术演示，或依据指令对已有 PPTX 做对象级局部编辑、压缩、换受众、图表数据替换及多轮修订；需要保留母版、术语、数值精度、图号、单位、备注和引用，并交付原生 PPTX、逐页证据、真实 PDF/PNG、差异与版本回滚时使用。普通论文写作、仅提出建议而不操作 PPTX、与演示无关的科研绘图不触发。
---

# 学术 PPT 生成与局部编辑

## 1. 输入与边界

将包含本文件的目录解析为 `SKILL_ROOT`（安装后通常为 `/skills/weekly-skill`），脚本调用均从该目录定位，不依赖当前工作目录。只读 `/input/case.json`、`/input/task.md` 及实际发现的材料；在 `/app/work` 写中间文件，在 `/app/output` 写交付物。不得假设论文、模板或原稿文件名，不得用题名或领域标签补造材料。

先读取并逐项记录：

- `case_id`、完整 `output_contract`、指定听众、时长、页数、语言、编辑指令及禁止改动项；
- 原稿/模板、论文全文、数据表、图片及其真实路径；
- 必需格式、文件名、预览和附加字段。

把检查表写入 `/app/work/constraints.json`。原始 `output_contract` 不作增删或改名，最终由 `finalize.py` 原样写入 `result.json`。尽早保存可打开的首版和首版 `result.json`，再迭代完善。

## 2. 材料到逐页方案

先读材料再设计页面。每页只承担一个可辨识角色和一个主要主张，记录证据路径、页码/表图/数据行列定位、听众相关性和预计讲述时间。证据不足时降低论断强度或标为待确认，不编造引用、结果、数值或来源。

逐页方案至少包含：页码、角色、标题、主张、证据定位、图号与单位、术语、备注、引用、对象清单和时长。总页数及各页时长必须满足任务；换受众时调整解释顺序、背景和详略，不改变已证实的科学含义。压缩优先删除冗余措辞和重复证据，不删除必要限定、单位或不利结果。

## 3. 两条执行路径

### 3.1 从材料生成

1. 复制并读取真实模板，核对母版、版式名称、占位符、页面尺寸和字体。不得用纯色矩形拼凑“模板”替代真实母版。
2. 按 `references/schemas.md` 编写 `deck_spec.json`。每页指定实际存在的 `layout`，图表提供真实分类、系列、数值和 `number_format`，证据填写实际文件与定位。
3. 运行：

   `python "$SKILL_ROOT/scripts/build_deck.py" --spec /app/work/deck_spec.json --output /app/output/presentation.pptx --manifest /app/work/build_manifest.json`

4. 生成的是原生文本框、表格、图表和占位符；只允许数据图或论文截图作为局部图片，禁止把整页压成图片。

### 3.2 基于已有 PPTX 局部编辑

1. 从真实原稿副本开始，原稿只读。先生成对象盘点：

   `python "$SKILL_ROOT/scripts/inspect_pptx.py" --input /input/<实际原稿>.pptx --output /app/work/baseline_inventory.json`

2. 逐页核对角色、稳定 `slide_id`、`shape_id`、名称、类型、位置、文本、图表系列与分类、备注、引用、版式和母版。仅凭渲染图定位对象不足以执行编辑。
3. 按编辑指令列出允许改变的页和对象，编写 `edit_plan.json`。每个操作必须有明确 `slide`、`shape_id`（页级备注除外）、`op` 和 `reason`；不支持按整页替换或无范围的全局替换。多轮修订以前一版为输入，记录父版本 SHA-256，不覆盖任一历史版本。
4. 压缩和换受众使用文本操作；图表替换使用 `replace_chart_data`，同时提交关联备注与引用操作。默认保留术语、数字写法、图号、单位和图表数字格式。确有数值变化时，在 `allow_token_changes` 中逐项声明原值、新值和理由。
5. 执行事务式编辑：

   `python "$SKILL_ROOT/scripts/edit_pptx.py" --input /app/output/<父版本>.pptx --plan /app/work/edit_plan.json --output /app/output/<新版本>.pptx --record /app/work/<新版本>_record.json`

   任一对象校验或保留项检查失败即不交付新版本。宏、OLE、SmartArt、动画及不支持的目标对象不得静默改写；若其在允许范围外则保持原样。

## 4. 对象级和渲染复核

每次编辑后重新盘点并比较：

`python "$SKILL_ROOT/scripts/compare_pptx.py" --before /app/work/baseline_inventory.json --after /app/work/current_inventory.json --allowed-slides 2 --plan /app/work/edit_plan.json --output /app/work/object_diff.json`

允许页之外的文本、对象 ID、位置、图表数据、备注、引用、版式或页序变化均为失败。允许页内的变化也必须能映射到计划中的操作。保留项检查失败时回到父版本并缩小计划，不以“视觉相近”代替对象级检查。

生成真实 PDF 和逐页 PNG：

`python "$SKILL_ROOT/scripts/render_pptx.py" --input /app/output/presentation.pptx --output-dir /app/output/preview --engine auto`

编辑前后均渲染，再运行：

`python "$SKILL_ROOT/scripts/compare_renders.py" --before /app/work/before_preview --after /app/output/preview --allowed-slides 2 --output /app/work/render_diff.json --diff-dir /app/work/render_diffs`

允许页之外出现像素差异时检查字体替换、母版变化及渲染器差异，不能用容差掩盖误改。预览只能从实际 PPTX 导出；没有 LibreOffice/soffice 时保留可编辑 PPTX 等部分结果，将 `preview_status` 标为 `unavailable`、交付状态标为 `partial`，不生成假预览。

最终检查页数、听众与时长、原生可编辑性、母版版式继承、文字溢出、字体替换、图号/单位/术语、图表与备注/引用联动、证据可定位性、文件可重开及路径可打开。自动检查不能证明科学内容正确；需要作者判断的项目列入 `human_review`。

## 5. 证据、版本与交付

每页证据写入 `/app/output/evidence.json`，至少含页码、主张、来源文件、精确定位、关联对象 ID、备注和引用。编辑记录写清基线/结果 SHA-256、允许范围、逐项理由、未改页和回滚文件。保留所有版本，不覆盖原稿。

完成时运行：

`python "$SKILL_ROOT/scripts/finalize.py" --case /input/case.json --output-dir /app/output --status success --primary presentation.pptx --file presentation.pptx --file evidence.json --file preview/presentation.pdf --file versions/manifest.json --result /app/output/result.json`

`--file` 可重复，且必须指向 `/app/output` 内实际文件。用 `--source`、`--version`、`--change`、`--limitation`、`--uncertainty` 和 `--human-review` 追加真实记录；详细 JSON 可先写入 `delivery.json` 并通过 `--metadata` 合并。状态区分 `success`、`partial`、`missing_input`、`failed`。部分完成必须列缺口，失败不得声称已生成预览或科学内容已核验。

## 6. 依赖与失败分支

Python 依赖见 `requirements.txt`。真实 PDF 导出仅使用 Linux 可调用的 LibreOffice/soffice；PyMuPDF 用于 PDF 转 PNG。缺 Python 依赖、缺材料、缺渲染器、模板版式不存在、对象 ID 不匹配、图表类型不兼容、保留项冲突、渲染失败分别报告，不通过安装来源不明脚本或伪造结果绕过。

完整字段格式和最小示例见 `references/schemas.md`。开源方法核验与采用边界见 `references/THIRD_PARTY_NOTICES.md`。
