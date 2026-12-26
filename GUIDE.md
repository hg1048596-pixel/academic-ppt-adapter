# 使用、验证与复跑

版本 1.0.0。入口为 SKILL.md，所有处理脚本均在 scripts/ 中，均为本作品源码。无需账号、联网服务或私有字体包。评测时让 Agent 根据真实输入写页级计划，程序负责排版、导出和机械检查。

## 环境与路径

使用 Python 3.9+，推荐 3.12。生成 OOXML 与读取普通文本、Office 格式只需标准库。优先使用已装的 lxml。PDF 可用 Poppler 的 pdftotext、pdftoppm，也可用 PyMuPDF。真实导出需要 PATH 上有 soffice 或 libreoffice。Pillow 用于逐区空白检查、纵横比和额外位图格式。缺少它时不宣称做过像素检查。建议先查工具版本和目标语言字体。

```bash
python3 --version
soffice --version || libreoffice --version
fc-list :lang=zh family | head
fc-match 'Noto Sans CJK SC'
```

本地如需安装，可在隔离环境从 PyPI 用 `python3 -m pip install "lxml>=4.9" "Pillow>=10" "PyMuPDF>=1.24"`，Ubuntu 可从系统软件源安装 libreoffice-impress、poppler-utils、fontconfig、fonts-noto-cjk。仅在允许安装时执行。评测先用预置工具。离线缺依赖时保留能完成的部分。PDF 提取还可回退 pypdf 或 pdfplumber。字体匹配要看命令实际返回的家族，不能只看退出码。

PPTX/POTX 模板需为无宏、未加密、包含实际母版与版式的普通 Transitional OOXML。保留品牌图、页脚线和装饰在母版或版式中。只放在示例页上的装饰不会自动进入新演示。先检查模板示例页和母版的区别。必须保留的页级图片可从 sources.json 的 media 取出重放。起始稿用于提取与逐页迁移，动画、切换、审阅批注、公式对象、SmartArt 与链接视频不会自动迁移。若案例要求保留此类对象，另行在工作副本处理并复核，未完成要报告。

## 最小调用示例

以下为**合成接口示例**。自备任一含封面和正文的可编辑模板，设 TEMPLATE 为它的绝对路径。在 Skill 根目录运行。示例不作为真实任务成果，示例目录不含二进制文件。

```bash
D=$(mktemp -d)
mkdir -p "$D/input"
cp examples/* "$D/input/"
cp "$TEMPLATE" "$D/input/template.pptx"
python3 scripts/brief.py scan --case "$D/input/case.json" --work "$D/work" --out "$D/out"
python3 scripts/brief.py run "$D/input/plan.json" --case "$D/input/case.json" --work "$D/work" --out "$D/out"
python3 scripts/review.py "$D/out"
```

输入 [method.txt](examples/method.txt) 只涉及单台笔记本上的批次计时，任务约束在 [case.json](examples/case.json)。[plan.json](examples/plan.json) 展示如何从原文建立证据、时间与原生表格。核对示例的四页分别对应研究问题、配对方法、A 为 80 ms 且 B 为 65 ms 的中位数、外推限制。第 3 页 A、B 必须保持行序。示意输出节选如下，实际状态取决于模板和环境。

```json
{"case_id":"interface-example-only","status":"ok","artifacts":{"pptx":"presentation.pptx","pdf":"presentation.pdf"}}
```

可用 `python3 scripts/selftest.py "$TEMPLATE"` 在临时目录重跑示例、重复生成、图表迁移和故障注入。只用于本地检验，无需对正式案例运行。

## 输入和结果契约

`brief.py scan` 从 --case 所在目录递归找材料。--case、--work、--out 默认分别是 /input/case.json、/app/work、/app/output。输入只读，工作和输出分开。scan 不会替你决定哪个 PPTX 是模板。inventory.json 列文件哈希、原始 output_contract 及候选字段。layouts.json 列母版、主题字体、版式、静态标记与占位符的类型、idx、框和几何来源。sources.json 保留按物理页、幻灯片放映顺序或文本行块索引的原文。模板若只包含版式，可能没有可提取的示例页。

在工作目录写 JSON 计划。路径按计划文件目录、case.json 目录、工作目录的顺序查找，歧义时用绝对路径。每次运行以原输入重建，不在旧导出件上叠加改动。使用独立输出目录，同一目录再次运行会把上次有记录的产物移入 work/history。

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

每页至少写 kind、title、source、notes、seconds、evidence、uncertainty。正文用 body 字符串数组，副标题用 subtitle。kind 可用 cover、content、figure、table、conclusion。layout 为 layouts.json 的数字 id，省略时按占位符类型选，硬性版式必须显式给出。from_pages 为起始页码数组，允许合并、拆页。可补充 claim、transition、change、rationale、acceptable_range、alternatives、review 等，原样进入 evidence.json。每项 evidence 用 file、locator、quote、claim，额外可写 section、panel、denominator、formula 和数值容差。未指定容差时对原值逐项核对，派生数另列算式及舍入差。封面、目录、总结同样标注依据。

例如原题要 deliverable、page_map、script、revisions，可用以下映射。内置变量还有 $case_id、$summary、$slides、$artifacts、$pdf、$previews、$sources、$uncertainty、$constraints、$render_log、$warnings。$slides 带逐页放置和复核结果，$evidence 是精简的逐页来源。相对路径的基准为输出目录。

```json
{"result":{"deliverable":"$pptx","page_map":"$evidence","script":"$notes","revisions":"$changes"}}
```

脚本可识别字段名列表、常见 fields/required_fields 和简单 JSON Schema，检查部分类型、枚举和数组长度。若字段语义、嵌套、复合模式、限定值或额外文件要求与默认不同，按原契约显式赋值并最终检查。修改时优先在计划中填写 result 后重跑。直接改写 result.json 会触发哈希警告。如必须投影为特殊格式，另存转换脚本和前后摘要，复核前后差异并如实记录。代码不替你起草未知字段。未解析字段为 null 并告警。案例有严格 schema 时只向 result.json 写指定字段和 case_id，其余详录留在对应文件。无法获得的数据注明缺失依据，严禁用零替代。

## 取证、图表和版面

```bash
python3 "$S/scripts/evidence.py" show /app/work/sources.json paper.pdf p.4 p.5
python3 "$S/scripts/evidence.py" index /app/work/extra /input/paper.pdf /input/start.pptx
python3 "$S/scripts/evidence.py" crop /input/paper.pdf 4 0.10 0.21 0.91 0.64 /app/work/fig.png --dpi 220
python3 "$S/scripts/evidence.py" verify /app/work/sources.json /app/work/plan.json
```

命令中的路径、页码和裁框仅示意。PDF p.1 从物理首页计，另记印刷页码。先看整页，再以左上为原点给出归一化左、上、右、下边界。PNG 旁会写入 .png.json，保留来源哈希、物理页、裁框、分辨率与图像哈希。保留它与原图，确认没有裁掉误差条或组别标签。扫描件可用 pdftoppm 逐页渲染，再用预置 OCR 按实际语言识别。对照像素复核符号、上下标和小数点，单独保存 OCR 文本及对应原页。原文不可检索时标为视觉复核，不能装作精确匹配。正文文件每 20 行分块，索引形如 L1-L4。表格索引按非空行分块，另记实际表名、单元格地址、原值和显示格式。起始稿用 slide 1 等。单位、负号、量纲、区间、百分比与百分点都要保留。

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
- chart_from 用放映页码和该页图表次序，均从 1 起算。复制自包含图表及嵌入工作簿。先确认工作簿没有不宜分发的其它表；外链、宏、特殊对象或图表缓存与工作表冲突时，根据可复核的原始数据重建或保留限制。图表缓存只能佐证旧稿中出现的值。
- 默认继承主题字族和色彩。需要显式固定时，在全局或单页 style 设 font、ea_font、colors（按 title、body、caption、source、page 指定主题色或十六进制颜色）。采用能覆盖实际文字且与模板相容的字体。先排除缺字、字号层级和同底色文字，再检查投影和灰度。默认 cover_pt 36、title_pt 30、body_pt 21、table_pt 17、caption_pt 13、source_pt 10。min_title_pt 22、min_body_pt 16、min_table_pt 13 为默认缩小下限。严格模板按实测调整，固定字号时将目标与下限设成同一值。
- margin_pt、gap_pt、page_numbers 控制边距、段距和页码。若模板标识或自定义版式需要避让，以 pt 写 style.boxes，按 title、content、body、visual、caption、source、page 指定 [左,上,宽,高]，多图可细调 figure-1、caption-1 等。位置以真实版心为准。缩减重复解释、换版式或调整展品后再考虑分页。固定页数时把细节转入 notes，保留必要限定和图例。

## 交付前排错

| 现象 | 查哪里，如何处置 |
|---|---|
| 材料缺失 | 在 inventory 与任务书比对原件和哈希。缺模板时报告 failed，保留可用页计划和索引，勿冒充已继承。缺图时保留可验证正文并报告 partial。 |
| 无法判定 | verification.json 中查证据原句、数字边界、图号和 chart_points。manual 表示要复查行列，不能断言支持。检查 OCR、附录和版本冲突。 |
| 内容截断、撞版或缺版式 | evidence.json 的 placement 含真实布局、框、字号、缩小和替代记录。proof.json 查相同版式锚点偏差、占位符、表格、备注和页边界。修正计划重跑。 |
| 字体或图像异常 | 逐一核对 proof 的 fonts、theme_fonts_not_seen、font_substitution_candidates、zero_glyphs、rgb_range、image_bounds_pt 和实际预览。别名可能误报，非纯色背景也会掩盖空字形。通过已安装字体与明确的替代记录修复。 |
| 转换失败 | 检查工具版本、PATH、权限和模板可打开性。单次转换有独立用户配置与超时。保留 PPTX、错误日志和已有核验项，缺失预览不可填成功。 |
| 重放结果不同 | 比较 run.json 的输入与脚本哈希、Python、渲染工具、字体和改动。用原输入和输出内 plan.json 在新目录重跑。换机器要重定位绝对路径并复核哈希。PDF 元数据可变化，逐页比对正文、图版和实际像素。 |

review.py 独立重新打开 PPTX，核验源文件、程序、逐页证据、记录哈希和导出页数。它不会重新生成缺失的产物。自动化检查不验证语义完整性、图注解释、因果推断和演讲节奏。最终必须核对来源、目测整册并按原案例作答。
