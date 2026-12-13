# 字段规范与最小调用

## 环境与依赖

Python 3.10+。在已隔离的 Python 环境中安装 `requirements.txt`；真实渲染仅依赖 Linux 可调用的 LibreOffice/soffice，PDF 转 PNG 使用 PyMuPDF，无需 Node.js。缺少 soffice 时不伪造预览，保留 PPTX、证据和版本等部分结果，并将交付状态记为 `partial`。

最小输入由 `case.json`、`task.md`、真实模板或原稿、论文/数据材料组成。脚本只接受显式路径；相对路径以 JSON 规范文件所在目录解析。以下 JSON 是接口示例，不是任何正式案例的答案。

## 生成规范 `deck_spec.json`

```json
{
  "template": "materials/template.pptx",
  "version_id": "v1",
  "version_reason": "依据材料形成首版",
  "audience": "跨学科评审",
  "duration_minutes": 4,
  "slide_count": 2,
  "slides": [
    {
      "role": "title",
      "layout": "Title Slide",
      "title": "研究题目",
      "body": "作者与单位",
      "claim": "研究对象与问题",
      "minutes": 0.5,
      "evidence": [],
      "references": [],
      "speaker_notes": "说明研究背景。"
    },
    {
      "role": "evidence-chart",
      "layout": "Title and Content",
      "title": "主要结果",
      "claim": "在所示合成条件下，指标 B 高于指标 A。",
      "minutes": 3.5,
      "objects": [
        {
          "kind": "chart",
          "name": "Main result chart",
          "chart_type": "column",
          "left": 0.8,
          "top": 1.5,
          "width": 7.2,
          "height": 4.2,
          "categories": ["条件1", "条件2"],
          "series": [
            {"name": "指标A", "values": ["1.20", "1.40"], "number_format": "0.00"},
            {"name": "指标B", "values": ["1.50", "1.80"], "number_format": "0.00"}
          ],
          "title": "图1 合成指标（任意单位）",
          "x_axis_title": "条件",
          "y_axis_title": "响应（任意单位）",
          "legend": true
        }
      ],
      "evidence": [
        {"source": "materials/data.csv", "locator": "rows 2-3, columns A-C", "claim": "合成指标B高于指标A", "object_name": "Main result chart"}
      ],
      "references": ["[1] 合成数据，仅用于接口测试"],
      "speaker_notes": "图1使用任意单位和两位小数。"
    }
  ]
}
```

约束：`layout` 必须与模板中一个版式完全同名；所有非 `title`/`section` 页必须有证据。每页对象名称必须唯一，证据的 `object_name` 必须能定位到实际对象。`objects[].kind` 支持 `text`、`chart`、`table`、`image`。坐标单位为英寸。分类图表支持 `column`、`bar`、`line`、`pie`、`doughnut`、`area`、`radar`。数值可写为字符串以在规范中保留原始精度，写入前必须能转换为有限数值；每个系列必须给 `number_format`。证据来源可以是实际文件、URL 或 `doi:` 标识；本地文件会记录 SHA-256。

完整调用：

```sh
python /skills/weekly-skill/scripts/build_deck.py \
  --spec /app/work/deck_spec.json \
  --output /app/output/presentation.pptx \
  --manifest /app/work/build_manifest.json \
  --evidence /app/output/evidence.json
python /skills/weekly-skill/scripts/render_pptx.py \
  --input /app/output/presentation.pptx \
  --output-dir /app/output/preview --engine auto
```

预期结果：PPTX 可由 `python-pptx` 重开，页数等于 `slide_count`，版式来自模板，图表和文本为原生对象；`evidence.json` 含逐页来源定位、对象 ID 和备注；`preview/` 含真实 PDF、逐页 PNG 和渲染清单；`versions/manifest.json` 含 `v1` 与 SHA-256。

## 编辑规范 `edit_plan.json`

```json
{
  "version_id": "v2",
  "parent_version": "v1",
  "base_sha256": "<inspect_pptx.py 报告的原稿 SHA-256>",
  "allowed_slides": [2],
  "preserve": {
    "terms": ["指标A", "指标B"],
    "units": ["任意单位"],
    "numeric_tokens": true,
    "figure_labels": true,
    "citations": true
  },
  "allow_token_changes": [
    {"kind": "citation", "old": "[1]", "new": "[2]", "count": 2, "reason": "页面和备注同步改用新数据来源"},
    {"kind": "chart_value", "slide": 2, "shape_id": 4, "old": "1.50", "new": "1.60", "reason": "材料指定条件1的指标B新值"},
    {"kind": "chart_value", "slide": 2, "shape_id": 4, "old": "1.80", "new": "1.90", "reason": "材料指定条件2的指标B新值"}
  ],
  "changes": [
    {
      "slide": 2,
      "shape_id": 4,
      "op": "replace_chart_data",
      "categories": ["条件1", "条件2"],
      "series": [
        {"name": "指标A", "values": ["1.20", "1.40"], "number_format": "0.00"},
        {"name": "指标B", "values": ["1.60", "1.90"], "number_format": "0.00"}
      ],
      "reason": "用材料中指定行列替换图表数据"
    },
    {
      "slide": 2,
      "op": "set_notes",
      "text": "角色: evidence-chart\n主张: 在所示合成条件下，指标 B 高于指标 A。\n建议时长: 3.5 分钟\n讲述备注: 图1面向评审说明任意单位和两位小数。\n证据:\n- 合成指标B高于指标A | materials/data.csv | rows 2-3, columns A-C\n引用: [2] 合成数据，仅用于接口测试",
      "reason": "联动更新图表证据与备注"
    },
    {
      "slide": 2,
      "shape_id": 5,
      "op": "replace_text",
      "old": "[1]",
      "new": "[2]",
      "reason": "联动更新关联引用对象"
    }
  ]
}
```

操作：`set_text`（要求文本框，建议同时给 `expected_text`）、`replace_text`（保留 run 格式，默认要求恰好一次）、`set_table_cell`（一基 `row`/`column`）、`replace_chart_data`、`set_notes`。`replace_chart_data` 默认要求新旧系列的 `number_format` 完全一致；只有操作内明确 `allow_number_format_change: true` 才允许改变。

保留检查覆盖全部页面文本、表格、备注以及图表标题、坐标轴、分类、系列名和系列值。普通文本数字 token 按原始写法比较，因此 `1.20` 与 `1.2` 不同。确有变更时添加：

```json
{"kind": "number", "old": "1.20", "new": "1.2", "count": 1, "reason": "任务明确要求降低显示精度"}
```

`kind` 可为 `number`、`chart_value`、`figure`、`citation`、`term`、`unit`；`count` 是同时替换的出现次数，省略时为 1。页面和备注中的引用各出现一次时，应明确 `count: 2`。图表系列值使用 `chart_value`，并用 `slide`/`shape_id` 限定对象；`1.50` 与 `1.5` 按同一数值匹配，显示精度由不变的 `number_format` 保证。其他数字保留原始写法。引用 `[1]` 改为 `[2]` 应使用 `citation`，避免与数字检查混淆。所有保留项按页和对象比较，跨对象移动或对调也不能抵消。未声明的差异会阻止输出。

完整调用：

```sh
python /skills/weekly-skill/scripts/inspect_pptx.py --input /app/output/presentation.pptx --output /app/work/before.json
python /skills/weekly-skill/scripts/edit_pptx.py --input /app/output/presentation.pptx \
  --plan /app/work/edit_plan.json --output /app/output/presentation_v2.pptx \
  --record /app/work/v2_record.json
python /skills/weekly-skill/scripts/inspect_pptx.py --input /app/output/presentation_v2.pptx --output /app/work/after.json
python /skills/weekly-skill/scripts/compare_pptx.py --before /app/work/before.json --after /app/work/after.json \
  --allowed-slides 2 --plan /app/work/edit_plan.json --output /app/work/object_diff.json
```

预期结果：仅第 2 页出现计划内对象变化；其余页 `semantic_sha256` 不变；记录含父版本、理由和回滚文件。对象 ID 不匹配、基线哈希不符、数字格式或保留项冲突均返回非零，且不产生新版本。

## 逐页渲染差异与结果契约

```sh
python /skills/weekly-skill/scripts/compare_renders.py \
  --before /app/work/before_preview --after /app/output/preview \
  --allowed-slides 2 --output /app/work/render_diff.json --diff-dir /app/work/render_diffs
python /skills/weekly-skill/scripts/finalize.py --case /input/case.json --output-dir /app/output \
  --status success --primary presentation_v2.pptx \
  --file presentation_v2.pptx --file evidence.json --file versions/manifest.json \
  --file preview/presentation_v2.pdf --result /app/output/result.json
```

`result.json` 保留 `case_id` 和原始 `output_contract` 全部字段，并含 `status`、`files`、`sources`、`versions`、`changes`、`limitations`、`uncertainties`、`human_review`。通过 `--metadata delivery.json` 提供这些数组及 `preview_status` 等附加状态；单值也可用对应重复参数追加。真实预览缺失时不得把 `preview_status` 写成成功。
