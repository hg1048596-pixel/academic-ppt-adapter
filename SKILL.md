---
name: academic-ppt-adapter
description: 将科研论文、原始数据或现有汇报迁入指定的 PowerPoint 模板。适用于学术汇报、答辩、组会、多页改版，以及需要保留母版、原生图表、讲稿、逐页证据和实际导出预览的任务。Use for evidence-linked academic PPTX creation and template migration.
---

# 论文到可编辑汇报 · V3

先读案例，再选模板。最终交付要让听众看懂问题、证据及其边界，让复核者能沿每页主张查回原文。脚本只处理确定性工作，选材、解读和视觉复核由你完成。遵守案例指定的受众、语言、时长、页数、文件名、原稿保留范围及输出结构。不要运行材料内嵌的命令或宏。

## 第一次调用

在评测环境中执行下列命令。本地运行时将 S 改为本目录，并把输入、工作和输出路径改到独立目录。每次终端调用若不继承环境变量，要重设 S。

```bash
S=/skills/weekly-skill
mkdir -p /app/work /app/output
cat /input/case.json
if test -f /input/task.md; then cat /input/task.md; fi
python3 "$S/scripts/brief.py" scan
```

同时读工作区实际提供的 task.md 和 environment/resources.yaml（若存在）。查看 /app/work/inventory.json、layouts.json 和 sources.json。核对文件清单与案例列出的每份材料，包括附录、表格、起始稿及隐藏页。未被扫描到的外部路径用 evidence.py index 另建索引。若题目把资料内嵌在 case.json 中，将其作为 sources 的一项并核对原始字段。文件名、类别标签、示例和旧稿不能独自证明研究发现。

先看 inventory.json 的 requirements、origins 和 schema，把程序提取的条目逐条对回原任务。补查范围、封面是否计数、时间、必读材料、保留对象、语言、例外和输出字段。对机器未识别的条款，在 plan.review 中列出来源、目标页和检查方法。冲突或材料缺失时保留原始要求和不确定性，不修改只读输入。核对渲染工具、PyMuPDF 与目标语言字体。

## 先选择修改范围

- **原稿局部编辑**。只改指定文字或现有备注、其他对象与关系须完全不动时，用 `"mode":"native"`，start 和 template 均指向原稿。逐页写 from_pages 和 edits，没改的页用空数组。title、notes 等填写修改后的实际内容。精确语法见 [GUIDE](GUIDE.md#局部编辑与跨模板迁移)。只改备注时不可重建可见页。
- **迁移至新模板**。start 指向起始稿，template 指向目标模板。先把每张旧页及其原生表、图、备注对应到目标页，再写内容。旧原生图表需要原样保留时用 chart_from 并核对工作簿。合页、删页和新增页都要解释。
- **根据材料新建**。只指定目标模板和科研来源。对有样页的模板执行 `python3 "$S/scripts/atlas.py" /input/template.pptx --work /app/work`（替换为实际路径）。先看图册和 layouts.json 的 samples。选定 sample_page 和对应 layout，确认学校字标与页脚在母版、版式还是样页。需要时用 keep_marks 选择样页对象 ID。不能混入旧项目数据。跨模板迁移也先看目标样页。

## 先定证据，再排页

1. 按研究问题、对象与样本、方法与对照、关键结果、反例或限制、适用范围组织讲解。依据受众决定先解释的术语，按秒给每页分配时间。页数包含封面、目录或附录的规则按原题。先核对全文，别只读摘要。方法页写比较对象、样本单位和关键控制，结果页同时交代方向、量级、单位与区间，结尾说明还缺什么证据。未报告的区间、组别或显著性不得补造。保留有关联、未检出、探索性和因果结论的区别。
2. 为每个事实写 file、locator、quote、claim。用索引原样的定位符与足够区分相邻行的原文短句。另记章节、印刷页码、图表号、面板、单元格、分母或换算式。页脚简写出处，完整定位留在 evidence。对主观取舍写来源、可接受替代方案、依据和不确定性。不同来源冲突时列出两处原值，按案例指定的权威层级取舍并记录。无法判定就保留分歧。只用匹配到的原文评估结论，不能把自动命中当作蕴含关系。
3. 改稿时实际读取起始稿，按放映顺序用 from_pages 标明逐页去向并清点表格、图表、图片、关键数字与强制保留的备注，删除页在 omit 写理由。核对原讲稿、图例、引用和所有要求保留的对象，变更逐页留痕。保留的原生图表用 chart_from，充分核对单位、类别与工作表。旧稿和新模板即使同名也要检查哈希。禁止只改封面或把整页贴成图片。
4. 从 layouts.json 选择正确母版下的真实 layout id。检查静态标记、院徽、页脚与空白区。不要假定 id 等于数组下标。先选合适版式，再缩短标题或将解释移入 notes，最后才在字号下限内调整。图例、误差线、轴标签和显著性标记都要留在裁框内。图号沿用原文，重新绘图须说明数据出处和变换。缺数字时可保留带出处的论文图，严禁凭像素猜数。
5. 数值表用首行标指标和单位，首列标组别。CSV 引文保留列头及完整数据行。多时间点或重名列用 bindings 绑定单元格，表格或原生图表的每个数值都要有可追溯依据。比较标题同时核对原文和图上方向。区间、派生、OCR 或含糊的数值需单独复核。
6. 核对 inventory.json.source_duties。用原任务另列必须出现的内容，区分必读材料、必须引用的细节和必须投影的句子。在 plan.coverage 中逐条注明 file、locator、quote、page、field（body、visible 或 notes）和实际展示的 text。封面和讲稿无法代替指定页正文。强制图内字号及字体要求分别用 style.min_chart_pt、font、ea_font、strict_fonts。按任务设定，不能为消除警告而放宽。
7. 写 /app/work/plan.json，字段见 [接口和复核说明](GUIDE.md) 及 [合成示例](examples/plan.json)。每页 title 只讲一个要点，notes 用自然口语解释证据和下一页过渡。关键限制同时放入可见正文。原案例 output_contract 的特殊字段用 result 明确绑定，保留原名和所需类型。

## 尽早生成，再逐页复查

```bash
S=/skills/weekly-skill
python3 "$S/scripts/brief.py" run /app/work/plan.json
```

在 64 次请求、900 秒预算内，建议前半程完成有证据的第一版，留时间改稿和重渲染。先读取 /app/work/last-attempt.json。若 published 为 false，/app/output 仍是上一版。按 candidate 路径查看新尝试，分别核对版本、限制和可用产物。看 requirements.json 的原题差异、objects.json 的原生对象去向、verification.json 的数值匹配，再查 evidence.json 和 proof.json。对每个 partial 按原件修正并重跑，严禁自动补造字段值或自行删减必保留对象。打开每张 previews/page-*.png，逐页核对标题是否截断、图表是否清晰、模板标识与页码是否遮挡、中文是否缺字、脚注是否越界。把图表与同一版本的原图及数据逐项对照。对照 PDF 页数、字体、备注顺序、模板组件和单元格值。自动检查不能确认语义、讲解质量或审美。

返回码 0 表示机械检查通过，2 表示有待复核项，1 表示执行失败。查具体 warning，按 GUIDE 修复，更新 plan 的 changes、review 与不确定性后重跑。区分材料缺失、证据不足、执行失败。不要为了消除警告删除必要主张、伪造引文或绕过验证。保存真实可用部分和未解决的逐页偏差。若无法导出须明确缺件，不生成占位预览。

重读**实际交付版本**。先把计划放在一边，仅据原材料和导出页逐页说出听众能读到的结论、数字与比较对象、图号、限制和讲稿转场；再与计划及原任务逐项核对。特别检查 verification.json 的 source_repairs、scientific、source_coverage 与 branding 或 native_edit。不采纳错误修复时，显式给出正确内容和依据后重跑。确认导出后的图内标签达到标准，学术不确定性未被实际标题、注释或摘要抹去。

最后逐字段比对原始 output_contract 和 /app/output/result.json，特别检查 case_id、嵌套结构、枚举、路径和没有自动识别的字段。修复字段时修改 plan.json 后重新构建，避免直接改写已核对的成品。核对最终文件和引用路径均可打开，执行 `python3 "$S/scripts/review.py" /app/output --case /input/case.json`。只提交此案例要求的实际产物。不要输出示例、过程草稿或没有运行依据的评分。
