# 使用、验证与复跑

版本 3.0.0。入口为 SKILL.md，所有处理脚本均在 scripts/ 中，均为本作品源码。无需账号、联网服务或私有字体包。评测时让 Agent 根据真实输入写页级计划，程序负责排版、导出和机械检查。

## 环境与路径

使用 Python 3.9+，推荐 3.12。生成 OOXML 与读取普通文本、Office 格式只需标准库。优先使用已装的 lxml。要完成 PDF 字形边界、实测字号和局部背景检查，需要 PyMuPDF。Poppler 的 pdftotext、pdftoppm 可作文字与预览回退，测量缺项会标为待核验。真实导出需要 PATH 上有 soffice 或 libreoffice。Pillow 用于逐区空白检查、纵横比和额外位图格式。缺少它时不宣称做过像素检查。建议先查工具版本和目标语言字体。

```bash
python3 --version
soffice --version || libreoffice --version
fc-list :lang=zh family | head
fc-match 'Noto Sans CJK SC'
```

本地如需安装，可在隔离环境从 PyPI 用 `python3 -m pip install "lxml>=4.9" "Pillow>=10" "PyMuPDF>=1.24"`，Ubuntu 可从系统软件源安装 libreoffice-impress、poppler-utils、fontconfig、fonts-noto-cjk。仅在允许安装时执行。评测先用预置工具。离线缺依赖时保留能完成的部分。PDF 提取还可回退 pypdf 或 pdfplumber。字体匹配要看命令实际返回的家族，不能只看退出码。

PPTX/POTX 模板需为无宏、未加密、包含实际母版与版式的普通 Transitional OOXML。保留品牌图、页脚线和装饰在母版或版式中。单独清点示例页上的机构字标与图片。先检查模板示例页和母版的区别。必须保留的页级图片可从 sources.json 的 media 取出重放。起始稿用于提取与逐页迁移，动画、切换、审阅批注、公式对象、SmartArt 与链接视频不会自动迁移。若案例要求保留此类对象，另行在工作副本处理并复核，未完成要报告。

## 局部编辑与跨模板迁移

同一原稿仅局部改字时，计划顶层写 `"mode":"native"`，`start` 和 `template` 指向同一原稿，保留原页数和放映顺序。各页按下方常规计划写出编辑后应有的内容，`from_pages` 为只含自身原页码的数组。不动的页写 `"edits":[]`。要改的页可按如下方式标明原串和目标串。每项均以原稿为基准。

```json
{"from_pages":[2],"edits":[{"part":"slide","before":"Observed range","after":"Observed range in the pilot"},{"part":"notes","before":"Read the range.","after":"Read the range. The sample is small."}]}
```

只编辑同一段落内唯一匹配的普通文本或已有备注正文，必要时用 shape_id 指定对象。不能跨字段、换行、段落、表格或图表。多级组合、批注和动画要单独复核。遇重名、冲突或输入损坏会停止。没有可见来源时，保留页面原状，在 evidence 记出处。此模式不增补正文、不重排、不重建图表。核对 verification.json.native_edit 的 edited_parts 与 unchanged_parts，所有非目标部件应保持解压后字节相同。改多个样式段时核对首段样式。

新建或换模板省略 mode。可先执行 `python3 scripts/atlas.py TEMPLATE --work WORK`，按放映页号查看每张样页的缩略图。仅有版式的模板没有样页，直接查 layouts.json。每页可用 `sample_page`（从 1 起）选择真实示范页。省略 layout 时跟随该页版式。默认自动带入可辨认的机构字标和重复边角图，有歧义时查 samples[].objects，用 `keep_marks` 指定对象 ID 数组。空数组表示不迁入示范页图文。固定标记与课题标题要分开核实，只沿用确认需要的部件。可编辑字标、内嵌图片按原始几何保留，含外链、动作或占位符的复杂对象需另行检查。不能仅从图册判断完整性，最终看 PDF 和 verification.json.branding。

## 从原始要求追到成品

用 coverage 记录**指定位置**的关键语句。例如以下记录要求把原文的限制显示在末页正文，并在该页 evidence 引用原句。

```json
{"coverage":[{"file":"method.txt","locator":"L1-L4","quote":"We did not test other devices or report confidence intervals.","page":"last","field":"body","text":"The study did not test other devices."}]}
```

page 用页号或 last；field 可选 body、visible、notes。text 省略时检查原句。脚本对照引文、原件哈希、PPTX 中的相应文本及导出 PDF。转述仍要人工查语义。原案例的 required_statements 可接受同样格式。程序只识别部分中英文任务描述，不能替代读原文。正文在 PDF 有文本但被遮挡时仍可能命中，须实际查看预览。

自动修复有严格边界。精确单一来源中数值发生置换，或表格中同一类单位后缀误写，且复核可完全通过，才恢复原值；派生、换算、舍入等情况应在计划中指定 `"auto_values":false`，逐格提供依据。比较标题只处理两组、全系列同向、无歧义的简单句。图片归位要求同一 PDF 页，图号、原始图注和原文引文唯一对应，重裁产生完全相同的图像。可用 `"auto_science":false` 保持原题指定的标题与图序。遇明确的指定页原句要求，仅在短句有唯一高匹配候选时尝试补入，跨语言或需要转述时用 `"auto_quote":false` 并填写译文与定位。上述开关只禁用自动改写，复核仍运行。首先核对原文，再逐项检查 run.json.source_repairs 和 verification.json。

图内文字可由 style.chart_pt 指定目标、min_chart_pt 给出最小字号。保留的旧图表需按要求保持字节一致，无法同时满足时明确列出冲突。proof.json 的 pages[].charts[].labels 提供图内类别、图例与刻度的实测记录，font_audit 比较字体。禁止替换时给出 `"strict_fonts":true` 和所需字族，指定字体不可用时保留待核查状态，安装有权限使用的字体后重新导出。没有指定严格字体时记录回退并检查换行和字符缺失。

工作流参考 [Anthropic 的模板检查](https://github.com/anthropics/skills/blob/main/skills/pptx/SKILL.md)、[PPT Master 的编辑范围判断](https://github.com/hugohe3/ppt-master/blob/main/skills/ppt-master/workflows/routing.md)、[K-Dense 的科研叙事和逐页证据](https://github.com/K-Dense-AI/scientific-agent-skills/blob/main/docs/skill-guides/scientific-slides.md) 及 [Anthropic 的并列测试方法](https://github.com/anthropics/skills/blob/main/skills/skill-creator/SKILL.md)。独立实现，无需下载这些项目。

## 最小调用示例

以下为**合成接口示例**。自备任一含封面和正文的可编辑模板，设 TEMPLATE 为它的绝对路径。在 Skill 根目录运行。示例不作为真实任务成果，示例目录不含二进制文件。

```bash
D=$(mktemp -d)
mkdir -p "$D/input"
cp examples/* "$D/input/"
cp "$TEMPLATE" "$D/input/template.pptx"
python3 scripts/brief.py scan --case "$D/input/case.json" --work "$D/work" --out "$D/out"
python3 scripts/brief.py run "$D/input/plan.json" --case "$D/input/case.json" --work "$D/work" --out "$D/out"
python3 scripts/review.py "$D/out" --case "$D/input/case.json"
```

输入 [method.txt](examples/method.txt) 只涉及单台笔记本上的批次计时，任务约束在 [case.json](examples/case.json)。[plan.json](examples/plan.json) 展示如何从原文建立证据、时间与原生表格。核对示例的四页分别对应研究问题、配对方法、A 为 80 ms 且 B 为 65 ms 的中位数、外推限制。第 3 页 A、B 必须保持行序。示意输出节选如下，实际状态取决于模板和环境。

```json
{"case_id":"interface-example-only","status":"ok","artifacts":{"pptx":"presentation.pptx","pdf":"presentation.pdf"}}
```

可用 `python3 scripts/selftest.py "$TEMPLATE"` 在临时目录重跑示例、重复生成、图表迁移和故障注入。只用于本地检验，无需对正式案例运行。

## 输入和结果契约

`brief.py scan` 从 --case 所在目录递归找材料。--case、--work、--out 默认分别是 /input/case.json、/app/work、/app/output。输入只读，工作和输出分开。scan 不会替你决定哪个 PPTX 是模板。inventory.json 列文件哈希、原始 output_contract、字段、解析后的 schema，以及含来源记录的 requirements。layouts.json 列母版、主题字体、版式、静态标记与占位符的类型、idx、框和几何来源。sources.json 保留按物理页、幻灯片放映顺序或文本行块索引的原文。模板若只包含版式，可能没有可提取的示例页。

在工作目录写 JSON 计划。路径按计划文件目录、case.json 目录、工作目录的顺序查找，歧义时用绝对路径。每次运行以原输入重建，不在旧导出件上叠加改动。每个案例使用独立目录。work 与 out 互不包含。case、plan、原件与模板放在 out 外。先核对以下三类条件。

- 逐项检查原始 case.json 及同目录 task.md。脚本读取明确的页数或范围、时间上限、最小正文字号、模板、起始文件、必读来源及部分交付要求。requirements.json 记录来源、预期、成品页数和计划总秒数。未写明的例外和复杂语法须人工提取。受众及语言检查有限，时间按讲稿分配求和，实际语速需要试讲。
- 检查旧稿与原件。objects.json 列出起始稿、实际成品以及 mapping。用放映页码、类型和同类次序标识对象，均从 1 计，如 `3:table:1`。默认检查表格、图表、图片。原题可在 preserve_objects 中给具体 ID 数组，也可用明确文字限定保留范围。可检查 notes 和 numbers。正文数字按词元和单位比对，备注按原文。图片用源字节及裁框比对。表格可跨页拆并，须保留表头及每行单元格。图表检查类别、系列、值轴及数据。
- omit 只解释原页去向。仅当原题在 allow_object_changes 中明确授权、且未要求原样保留时，才可在计划相关页的 object_changes 声明 omit 或 replace，并写 reason。替换还要明确目标对象。例子为 `[{"source":"3:table:1","action":"replace","target":"2:table:1","reason":"依据勘误表校正单位"}]`。不要自行改写案例设置。无法自动判断的授权另记原文和检查结论。

| 计划字段 | 写法和用途 |
|---|---|
| template、sources | 目标模板路径、实读科学来源的路径数组。含论文、附件和原始数据。 |
| start、omit | 改稿时提供起始 PPTX，按一开始的页码记录删页原因，例如 `{"5":"与原第4页重复，数值和限定已在新第3页保留"}`。 |
| constraints | audience 为受众，count 为规定总页数，seconds 为总秒数。其他要求如语言、强制章节、保留标题、指定不确定性表达可原样附记并逐项核对。 |
| deck | 目标 PPTX 文件名，默认 presentation.pptx，PDF 使用同一主名。 |
| summary、uncertainty、source_policy | 主结论、全局限制数组、采用的原文版本与冲突处理。 |
| changes、review | 修改记录和实际检查记录。建议每条包含页码、原值、改后值、原因、定位及残余问题。未经目测不写已目测。 |
| slides | 按放映顺序排列的页对象。 |
| result | 对原 output_contract 的额外映射，可含嵌套字典或数组。支持下列完整字符串替换。 |

每页至少写 kind、title、source、notes、seconds、evidence、uncertainty。原稿局部编辑且原无页脚时可省略 source。正文用 body 字符串数组，副标题用 subtitle。kind 可用 cover、content、figure、table、conclusion。layout 为 layouts.json 的数字 id，省略时按展品类型、面板数、可用面积、预计行数和静态标识占用评分，硬性版式必须显式给出。from_pages 为起始页码数组，允许合并、拆页。可补充 claim、transition、change、rationale、acceptable_range、alternatives、review 等，原样进入 evidence.json。每项 evidence 用 file、locator、quote、claim，额外可写 section、panel、denominator、formula 和数值容差。未指定容差时对原值逐项核对，派生数另列算式及舍入差。封面、目录、总结同样标注依据。

例如原题要 deliverable、page_map、script、revisions，可用以下映射。内置变量还有 $case_id、$summary、$slides、$artifacts、$pdf、$previews、$sources、$uncertainty、$constraints、$render_log、$warnings。$slides 带逐页放置和复核结果，$evidence 是精简的逐页来源。相对路径的基准为输出目录。

```json
{"result":{"deliverable":"$pptx","page_map":"$evidence","script":"$notes","revisions":"$changes"}}
```

脚本支持字段列表、fields、required_fields、常见嵌套 json_schema、schema、result.json 及 result_schema。重新读取落盘结果，检查必填、类型、常量、枚举、数组长度和元素、禁止额外字段、局部引用与常见组合条件。严格对象会逐层移除不允许的附加字段。只有案例能提供缺失值的含义。若每页要求 claim_id，应在页计划中填写有依据的 ID。无法确定时保留缺项及警告。保留平台要求的 case_id。契约冲突、不支持的约束和外部引用均需复核。脚本不访问远程 schema。

状态由实际运行决定。状态枚举常用写法会映射到 success、incomplete、error 等。其他枚举在计划中用 `"status_map":{"ok":"ready","partial":"review","failed":"blocked"}` 指明对应值。实际未通过的尝试不能写成成功。直接修改 result.json 会使其与 run.json 的哈希不符。遇到自定义嵌套字段先调整 result 映射，再从原件重跑。

## 取证、图表和版面

```bash
python3 "$S/scripts/evidence.py" show /app/work/sources.json paper.pdf p.4 p.5
python3 "$S/scripts/evidence.py" index /app/work/extra /input/paper.pdf /input/start.pptx
python3 "$S/scripts/evidence.py" crop /input/paper.pdf 4 0.10 0.21 0.91 0.64 /app/work/fig.png --dpi 220
python3 "$S/scripts/evidence.py" verify /app/work/sources.json /app/work/plan.json
```

命令中的路径、页码和裁框仅示意。PDF p.1 从物理首页计，另记印刷页码。先看整页，再以左上为原点给出归一化左、上、右、下边界。PNG 旁会写入 .png.json，保留来源哈希、物理页、裁框、分辨率与图像哈希。保留它与原图，确认没有裁掉误差条或组别标签。扫描件可用 pdftoppm 逐页渲染，再用预置 OCR 按实际语言识别。对照像素复核符号、上下标和小数点，单独保存 OCR 文本及对应原页。原文不可检索时标为视觉复核，不能装作精确匹配。正文文件每 20 行分块，索引形如 L1-L4。表格索引按非空行分块，另记实际表名、单元格地址、原值和显示格式。起始稿用 slide 1 等。单位、负号、量纲、区间、百分比与百分点都要保留。

verification.json 的 fact_checks 将表格数据格和图点绑定至已命中的原文或源表。表格目标 `table:2:2` 指含表头在内的第 2 行第 2 列，图表目标 `chart:1:2` 指第 1 个系列第 2 个分类。页内 evidence 同样从 1 计。在同类行出现多次时可在页计划中填写下列二者之一。

```json
{"bindings":[{"target":"table:2:2","evidence":1,"cell":"B2"}]}
```

```json
{"bindings":[{"target":"chart:1:2","evidence":1,"row":"B","metric":"Median"}]}
```

列名、组别和原始指标仍须相符。写入表头和完整数据行，按列核对同名指标、时间点与物理页。对简单标量使用十进制换算，同量纲才比较，conversion 记录因子与基准值。direction_checks 覆盖部分双组比较。简单换算可自动判等，复杂计算、舍入、复合区间、别名、重复行、图像读数、OCR 和多重比较不能自动证明。记录原值、计算式、精度、容差与判断，保留未决项。只有数字在引文中出现不足以确认组别归属。

一页选择一组展品，允许配正文。下面每行是独立页对象的局部示例，数值均为合成数据。

```json
{"figure":{"path":"fig.png","caption":"原图号与面板，给出单位和方向","alt":"图的短描述"}}
{"figures":[{"path":"a.png","caption":"左图说明"},{"path":"b.png","caption":"右图说明"}]}
{"table":[["Routine","Median (ms)"],["A","80"],["B","65"]]}
{"chart":{"type":"column","unit":"ms","category":"Routine","categories":["A","B"],"series":[{"name":"Median","values":[80,65]}],"caption":"Median time per batch"}}
{"chart_from":{"file":"start.pptx","slide":3,"index":1,"caption":"Median time per batch"}}
```

- figure 和 figures 使用 PNG、JPEG 或可由 Pillow 解码的位图。多图为 2–4 张独立图片。对 SVG/EMF 优先保留原矢量来源和变换记录，必要时用可用的转换工具生成高分辨率 PNG 并逐图目检。若要求可编辑曲线而数据不可得，说明限制，不猜测点值。
- chart 支持 column、bar、line，数值使用显示单位，百分数 13% 写 13 且 unit 写 %，空测量用 null，按分类顺序逐列给值。核对 legend、系列、类别、轴、单位、有效样本及误差定义。数据、图表缓存、工作表三者须一致。复杂统计图不能丢掉误差线或分组语义来简化。优先保留原生对象或引用原图。
- chart_from 用放映页码和该页图表次序，均从 1 起算。复制自包含图表及嵌入工作簿。先确认工作簿没有不宜分发的其它表；外链、宏、特殊对象或图表缓存与工作表冲突时，根据可复核的原始数据重建或保留限制。图表缓存与工作簿按引用的 A1 行列逐点比对，普通单值轴分类图还会按最终缓存重新与引用的科研材料核对。公式、外链、命名区域、组合轴和多层分类需要人工复查。
- 默认继承主题字族和色彩。需要显式固定时，在全局或单页 style 设 font、ea_font、colors（按 title、body、caption、source、page 指定主题色或十六进制颜色）。采用能覆盖实际文字且与模板相容的字体。先排除缺字、字号层级和同底色文字，再检查投影和灰度。默认 cover_pt 36、title_pt 30、body_pt 21、table_pt 17、caption_pt 13、source_pt 10。min_title_pt 22、min_body_pt 16、min_table_pt 13 为默认缩小下限。严格模板按实测调整，固定字号时将目标与下限设成同一值。
- margin_pt、gap_pt、page_numbers 控制边距、段距和页码。若模板标识或自定义版式需要避让，以 pt 写 style.boxes，按 title、content、body、visual、caption、source、page 指定 [左,上,宽,高]，多图可细调 figure-1、caption-1 等。位置以真实版心为准。缩减重复解释、换版式或调整展品后再考虑分页。固定页数时把细节转入 notes，保留必要限定和图例。

## 重渲染和版本恢复

placement.selection 记录显式版式或候选比较，adjustments 记录避让标识和字号下限调整。proof.json 的 rendered_text 给出 PDF 实际文字边界、字号、前景和局部背景采样。字号换算允许 0.15 pt 浮动。默认对比度要求为 4.5，较大文字及来源、页码为 3，可用 style.min_contrast 指定。图片底、纹理、旋转、组形状、混合字形、图例和轴标签需人工检查。保留 visual_review 中的未决项。低对比、字号或位置问题可触发一次调整与全册重渲染。retries 记录前后样式、位置、检查结果和是否采用，仍有问题的页需修改计划。核对品牌色与题目要求，不能为了达到对比度擅自更换指定色。

每次 run 使用 work/candidates 下的独立目录。首次空目录在导出前保存可编辑草稿，run.status 为 rendering，此时不能宣称完成。首次完成允许保留 partial 的可核验部分。复核无异常后按文件替换，旧文件备份至 work/history。重跑失败或仍待复核时优先保留已有可用版本。工具会尝试回滚替换过程中的写入错误，未保证断电时多文件同时恢复。

查看 work/last-attempt.json 的 status、published、candidate、previous 和 error。退出码 0 表示机械检查通过，2 表示有未决问题，1 表示构建或交付失败。published 为 false 时查候选目录及其 failure.log 或工作目录的 failure-*.log。保留旧版的状态和限制，不能把它说成本次结果。可修正计划重跑或在全新目录生成独立版本。不要将工作目录、历史、草稿或测试记录混入交付包。

## 交付前排错

| 现象 | 查哪里，如何处置 |
|---|---|
| 材料缺失 | 在 inventory 与任务书比对原件和哈希。缺模板时报告 failed，保留可用页计划和索引，勿冒充已继承。缺图时保留可验证正文并报告 partial。 |
| 无法判定 | verification.json 中查证据原句、数字边界、图号和 chart_points。manual 表示要复查行列，不能断言支持。检查 OCR、附录和版本冲突。 |
| 内容截断、撞版或缺版式 | evidence.json 的 placement 含真实布局、框、字号、缩小和替代记录。proof.json 查相同版式锚点偏差、占位符、表格、备注和页边界。修正计划重跑。 |
| 字体或图像异常 | 逐一核对 proof 的 fonts、theme_fonts_not_seen、font_substitution_candidates、zero_glyphs、rgb_range、image_bounds_pt 和实际预览。别名可能误报，非纯色背景也会掩盖空字形。通过已安装字体与明确的替代记录修复。 |
| 转换失败 | 检查工具版本、PATH、权限和模板可打开性。单次转换有独立用户配置与超时。保留 PPTX、错误日志和已有核验项，缺失预览不可填成功。 |
| 重放结果不同 | 比较 run.json 的输入与脚本哈希、Python、渲染工具、字体和改动。用原输入和输出内 plan.json 在新目录重跑。换机器要重定位绝对路径并复核哈希。PDF 元数据可变化，逐页比对正文、图版和实际像素。 |

review.py 可通过 --case 指定原始案例。它重读案例、源文本、起始稿、PPTX、PDF 和最终 JSON，复核程序及产物哈希、对象迁移、逐页证据、渲染指标与字段。它不会重新生成缺失的产物。自动化检查不验证语义完整性、图注解释、因果推断和演讲节奏。最终必须核对来源、目测整册并按原案例作答。
