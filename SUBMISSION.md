# 学术 PPT 模板与格式适配 · 参赛作品说明

**题目**：Agentic Science Playground `ppt-710fbc72`「学术 PPT 模板与格式适配」  
**作品名**：`slide-evidence-adapter`（证据优先的学术演示模板适配 Skill）  
**公开仓库**：<https://github.com/fuseroly/ppt-710fbc72-academic-template-adapter>  
**作品入口**：[`SKILL.md`](SKILL.md)（仓库根目录即提交包根目录）

> 本作品是**可被 Agent 调用的通用 Skill 与纯文本资源**，不包含任何预生成的正式案例答案、正式测试输出、二进制 PPTX/PDF/图片、账号凭证或 API Key。所有运行产物由 Agent 在正式案例的 `/app/output` 中现场生成。下文的验证数字均为**作者本地合成回归**，不是官方成绩，也不冒充平台三次对照结果。

## 一、好任务：为什么值得做

科研人员真正需要的不是“一页能看的 PPT”，而是把给定论文/材料迁移到指定模板后，仍然**能编辑、能讲解、能追溯证据、能复跑核对**的学术汇报。现有通用生成方式在真实模板上有五个高频断点：

1. **模板假套用**：只是换配色/贴背景图，母版、版式、占位符与主题继承关系并未真实发生；
2. **版式失控**：标题或正文挤出版心，靠把字号压到不可读硬塞，或只修前三页，其余页风格/页脚/页码漂移；
3. **证据断裂**：数字、图号、结论与源论文对不上，讲稿备注缺失或只重复标题；
4. **图表失真**：图片被非等比拉伸、裁掉坐标轴/图例，多个图并排时不可读；
5. **交付不可核验**：没有结构化结果、逐页来源、渲染记录；导出失败被隐藏或伪造。

本题要求在组织方冻结的论文、模板、起始稿、受众/时长/页数约束上真实运行，且比较加载 Skill 前后的质量与效率。它值得做，是因为把“模板适配”从一次性手工美化变成**可复用、可审计、可降级**的科研基础设施；同一套规则既服务学术汇报，也可用于组会、答辩、基金/项目汇报与教学。

## 二、好作品：方案、用法、输入输出与边界

### 2.1 一句话定位

`slide-evidence-adapter` 是**证据优先、模板原生、零第三方运行时依赖**的学术 PPT 模板与格式适配 Skill。它要求执行 Agent 先读真实输入，再审计模板与旧稿，围绕每页一个可核验主张组织叙事，最后通过纯标准库 OOXML 引擎写入**指定模板的真实版式**，并产出可编辑 PPTX、真实渲染 PDF/PNG、逐页证据映射与结构化运行记录。

### 2.2 Agent 实际怎么用

Skill 安装为 `/skills/weekly-skill` 后，执行 Agent 首先加载 [`SKILL.md`](SKILL.md)，按其中 runbook 工作；详细 schema、故障决策和 OOXML 契约分别在以下文件：

- [`references/deck-spec.md`](references/deck-spec.md)：页级 spec、占位符填充、图片/表格/卡片/备注/证据字段的完整接口；
- [`references/workflow-and-qa.md`](references/workflow-and-qa.md)：时间盒、叙事设计、字号/间距、linter 错误修复、视觉检查、失败处置；
- [`references/ooxml-contract.md`](references/ooxml-contract.md)：OOXML 继承与保留保证、依赖、兼容边界、已知限制；
- [`references/validation.md`](references/validation.md)：本地合成回归的原始指标、对照、复现范围与未验证项；
- [`examples/example_case.json`](examples/example_case.json)、[`examples/example_deck_spec.json`](examples/example_deck_spec.json)、[`examples/example_output_notes.md`](examples/example_output_notes.md)：明确标注为示例的最小输入/调用/示意输出，不冒充正式案例。

一次真实运行的命令链：

```bash
SKILL_DIR=/skills/weekly-skill
KIT="$SKILL_DIR/scripts/pptkit.py"
mkdir -p /app/work /app/output

python3 "$KIT" discover --input /input --out /app/work
python3 "$KIT" extract  --input /input --out /app/work
python3 "$KIT" inspect  --pptx /input/target_template.pptx --out /app/work/audit
# 阅读实际论文/图表与模板审计后，编写 /app/work/deck_spec.json
python3 "$KIT" build  --template /input/target_template.pptx --spec /app/work/deck_spec.json \
  --out /app/output/presentation.pptx --manifest /app/work/build_manifest.json \
  --asset-dir /app/work --asset-dir /input
python3 "$KIT" lint   --pptx /app/output/presentation.pptx --spec /app/work/deck_spec.json \
  --manifest /app/work/build_manifest.json --out /app/work/lint_report.json
python3 "$KIT" render --pptx /app/output/presentation.pptx --pdf /app/output/presentation.pdf \
  --png-dir /app/output/previews --manifest /app/work/render_manifest.json \
  --work-dir /app/work/render_work
python3 "$KIT" finalize --case /input/case.json --spec /app/work/deck_spec.json \
  --out /app/output --work /app/work --pptx /app/output/presentation.pptx \
  --pdf /app/output/presentation.pdf --png-dir /app/output/previews
```

**输入**：`/input/case.json`、实际 task 说明、真实论文/补充材料（PDF/OOXML/文本/数据/图片）、目标 `.pptx` 模板、存在时的旧 `.pptx` 起始稿。  
**运行时输出**（全部在 `/app/output`，不打包进 Skill 源仓库）：

| 输出 | 内容 |
|---|---|
| `presentation.pptx`（或合同指定名） | 可继续编辑的幻灯片；原生文本/表格/图片对象；真实版式/占位符/备注/主题 |
| `presentation.pdf` | 对最终 PPTX 的真实 Office 渲染 |
| `previews/slide-01.png …` | 由该 PDF 栅格化的逐页预览，用于视觉检查 |
| `result.json` | `case_id`、诚实 `status`、输入哈希、模板保留证据、逐页主张/讲稿/来源/图表/继承、渲染校验、QA、不确定性、限制、变更记录、产物哈希及原 `output_contract` 字段 |
| `evidence_map.json` / `evidence_map.csv` | 每页文本/数据/图表声明 → 源文件 + 精确 locator + 证据值/说明 + 基础类型 + 状态 |
| `qa_report.json` | 完整 lint 与渲染验证记录 |
| `change_log.md` | 逐页操作、模板保留结论、渲染来源、复现命令 |

Skill 接受任意符合 Runtime contract 的正式案例；**不依赖**本仓库示例中的文件名/内容/语言。文件角色先由 case/task 与真实审计确认；模板可由中文/英文等本地化 layout 名驱动，spec 使用审计得到的真实 layout/placeholder key。

### 2.3 关键流程与技术创新

**A. 模板原生、零第三方运行时依赖的 OOXML 适配层**  
核心仅用 Python 标准库 `zipfile`/`xml.etree.ElementTree`/关系解析等（目标 Python ≥3.10）。`build` 复制目标模板包，只移除旧 slides/notesSlides 并保留原始 masters/layouts/themes/notes-master 的字节；在真实 layout 上创建新 slide 部件、rels、content types、presentation sldIdLst 关系。文本占位符只写 `<p:ph>`、不写显式 `<a:xfrm>`，所以几何/样式继承是可查事实，不是换皮。模板没有 notes master 时使用随包提供的**完整 Office 验证骨架**和专用 notes theme part（作者实测不完整的精简骨架会被桌面 PowerPoint 拒绝，因此专门修复并回归）。这使最小化评测容器即使没有 `python-pptx`/`lxml`/`pip` 也能实际产出可编辑 deck。v1.1 进一步提供纯标准库 PNG 解码/裁切/白边修剪、草稿内嵌媒体导出与论文 PDF 逐页渲染命令，并审计草稿原生图表类型/系列/缓存值；真实修复了图片/表格占位符直接填充几何不匹配的 `KeyError`，新增专项回归覆盖 1 图 + 1 原生表格真实占位符填充。

**B. 证据→页面的映射模型，而非“文字转 PPT”**  
Spec 将每页分开记录：`layout`、`role`、`claim`、`time_seconds`、`notes`、`source_refs`、`uncertainty`、`edit_actions`，以及 `fill`/`shapes` 的排版对象。每页强制真实来源与 locator；引用数值保留 `quote`/`value`；图可带 `figure_ref`。`finalize` 生成 JSON+CSV 双格式证据映射，并把实际构建的 layout/master/placeholder id、图媒尺寸/裁切、说明写入 `result.json`。**v1.1 起证据会被真正核验**：解析 source 到输入清单、读取抽取文本、检查精确 quote 或结构化 value 标量叶值的规范化 token 包含（保留负号/小数/百分号/比较运算符，`−0.27≠0.27`、`p<0.05≠p>0.05`），并核对可解析的引用页；逐行输出 `verified_quote_on_cited_page`、`verified_quote_in_document`、`located_no_quote`、`source_unparsed`、`quote_mismatch`、`source_missing` 等透明状态。缺失/错误证据会阻止 `completed`，不再仅因 source/locator 非空就标 `mapped`。

**C. 可解释的版式约束与可编辑图表策略**  
- 继承占位符采用真实 `<p:ph>` 几何；主题字体/颜色不重写；支持显式字号/颜色/段落间距阶梯，有 10 pt 硬下限、正文/标题/表格可读性提醒。
- 图片默认 `contain` 等比放入容器；`cover` 用 `<a:srcRect>` 按比例裁切长边而非拉伸；禁止 `stretch`（降级为 `contain` 并告警）；记录相对长宽比误差、像素与放置盒。支持多图网格、原生可编辑表格、圆角强调卡与分隔线。
- 自动页脚/页码使用真实 `<a:fld type="slidenum">` 与模板 footer/number 占位符；封面默认不显示页码；全册由同一规则批处理。

**D. “结构—可读—证据—导出”四层自动 QA + 人工式视觉检查闭环**  
`lint` 检查包完整性、模板字节保留、页数、标题/讲稿/引用、时间总和、占位符继承、文本框/表格溢出估算、边界与重叠、图片长宽比、自定义填充对比度、图注定位、未替换 scaffold 标记。失败码给出可操作原因。`render` 尝试真实 LibreOffice→PDF 或 PowerPoint COM→PDF，再用可用 PDF 栅格器产出逐页 PNG；`verify` 必须取得真实 PDF 页数，检查页数/页面比例、归一化标题逐页命中、PDF 嵌入字体名、PNG 数量/分辨率/非空白启发式。`finalize` 重新审计最终文件，不信任陈旧 manifest，并把权威 `case.json` 的页数/时长/语言/模板 SHA 叠加到检查；`completed` 需要零 lint 错误、`verified_pptx_pdf_png`、匹配构建 manifest 与模板约束、证据索引可用且无硬问题，以及渲染 manifest 的 PPTX/PDF/PNG SHA-256 与最终文件完全一致（`render_provenance_bound=true`）。若 PDF/PNG 来自 harness 工具，须用 `register-render` 哈希绑定并透明标记 `external_declared`。任何重建后陈旧导出、篡改预览、缺失 manifest 或证据错配都会标 `partial` 并写具体限制。Skill 同时要求实际查看 PNG 修复溢出/遮挡/裁切，记录字体替代与渲染器日志。

### 2.4 可靠体验与异常处理

| 真实问题 | Skill 行为 |
|---|---|
| 指定 layout 名不存在 | 审计全部真实 layout，按结构/角色选最接近的现有 layout 并记录 `layout_fallback`；不伪造母版/版式 |
| 占位符/类型缺失 | 安全兜底到显式可编辑文本框/表格或合法 placeholder，记录 `placeholder_missing`/`placeholder_type_mismatch`；表格占位符类型不匹配时明确转为独立原生表格 |
| 文本/表格溢出风险 | 估算并给 ERROR/WARN；要求改短措辞、重分配版面或页数允许内拆分，不靠压小字号/裁切/隐藏内容；必要时标记部分完成 |
| 模板字体缺失 | 保留主题与母版不改；`zh-CN`/`en-US` 等语言相关字体检查；记录本地探针/渲染器替代风险；明确不嵌入字体 |
| 图源失效/损坏/非位图 | 不崩溃；保留可编辑红框 “Figure unavailable” 占位并记录错误；要求用真实素材或渲染原 PDF 页为 PNG；仍无法修复则诚实 partial，绝不拉伸/伪造图 |
| PDF 扫描件/无文本层 | 标记空文本/可能扫描页；要求 OCR/渲染页视觉读取，不靠标签猜内容；不确定值记录 |
| LibreOffice/PowerPoint/PDF rasterizer 不可用 | 记录尝试命令、退出码和日志；改用 harness 的 office-renderer/pdf-render-tool；仍不可用就是未验证/partial，绝不虚构 PDF/PNG |
| 旧稿有内容和旧样式 | `inspect` 审计旧稿，保留有用内容/叙事，逐条对源核验；在目标模板上重建，不继承旧模板错误 |
| 合同字段/文件名不同 | `result.json` 保留原 `output_contract`；作者把额外字段放 `result_extras`，按合同命名最终文件并重跑 `finalize`，检查 `contract_check` 缺失项 |
| PPTX 重建后 PDF/PNG 陈旧或被篡改 | render manifest 的 input/PDF/PNG 哈希与最终文件不一致 → `render_provenance_bound=false` → `partial`；必须重新 render 或 register-render 后再 finalize |
| 引文/数字被误写或无来源 | EvidenceVerifier 保留符号与比较运算符核验；`quote_mismatch`/`source_missing` 等硬问题 → `partial`；多栏抽取导致 token 全在但顺序不连续时标 `quote_reordered_or_noncontiguous` 要求目视复核，不冒充已验证 |
| 编写成本/字段名容易出错 | `scaffold` 自动生成合法版式、精确 key、页数与时间骨架，全部内容为 `[[TODO...]]` 且 lint 拒绝未替换标记；纯 `self-test` 可用任意真实模板复跑正负门禁 |

### 2.5 适用条件与诚实边界

适用于标准 OOXML `.pptx` 模板、可读 PDF/OOXML/文本来源、真实位图图表与有 Office/PDF 渲染工具的运行环境；适合中英文及有相应主题字体的其他语言。不替代科学事实核查；不会生成新的原生数据图表/SmartArt/动画或嵌入字体；加密/旧式 `.ppt/.doc/.xls`、SVG/PDF/EMF 矢量图片需先由 harness 转换/栅格化；启发式 lint 与标题文本抽取不能替代真实渲染视觉复核。详见 [`references/ooxml-contract.md`](references/ooxml-contract.md)。

## 三、好效果：本地可复核证据、对照与限制

> 以下全部来自作者本地合成夹具；不是正式三案例结果、不是官方分数、不是人类受试计时。下载包未提供可下载正式案例或 `environment/resources.yaml`，故不伪造平台分数或白板对比。

### 3.1 主合成案例（英文 4:3 主题模板 + 备注母版兜底）

输入是合成的模板、旧稿、文本/DOCX 来源与多张图；spec 5 页 / 4 分钟（25+45+55+55+60=240 s）。最终 `result.json`：`status=completed`。

| 验证项 | 实际结果 |
|---|---|
| 可编辑内容 | 5 页；20 个有文字的原生文本对象、1 个原生可编辑表格、3 张独立嵌入图片；**17 个继承几何的占位符形状**、0 个显式 xfrm 文本占位符 |
| 讲稿与证据 | 5/5 页有真实 notesSlide 讲稿；6 条文本/数据 ref + 3 条图 ref = **9 条已映射 evidence rows**，0 unsupported |
| 模板真实套用 | **25/25** 原始 master/layout/theme 相关部件逐字节保持；使用真实 `Title Slide` / `Title and Content` / `Title Only` |
| 图表适配 | 3/3 图片相对长宽比误差 **0.0**；`contain` 放置；原生表格与主题强调卡 |
| Lint | **0 errors**；2 条本地字体探针警告（主题 `Aptos` 未在注册表/fontconfig 探测到；实际 PDF 嵌入 Aptos/ArialMT，PNG 目视无缺字） |
| 真实导出 | Microsoft PowerPoint 16.0 COM 导出 PDF **5/5 页**，页面/幻灯片比例一致，归一化标题逐页命中 **5/5**；pypdfium2 栅格化 **5/5** 张 120 dpi 1200×900 PNG；逐页目视检查通过 |
| 终态 | `verified_pptx_pdf_png`；干净合成源上重复 build 得到相同 PPTX SHA-256（同 Python 3.12 运行时） |

### 3.2 原生中文 16:9 模板回归

用本机 Microsoft PowerPoint 16 现场创建并保存的原生宽屏中文模板（720×405 pt，中文 layout 名，DengXian 主题字体）验证，不是只测默认库模板。3 页 / 100 s 合成中文 spec：

- `status=completed`；3/3 讲稿；**10 个继承占位符**；1 张等比图；3 条文本 ref + 1 条图 ref = 4 条映射行；
- **25/25** 原生模板部件保持；`zh-CN` 语言感知 lint **0 errors / 0 warnings**；
- PowerPoint 16 COM → PDF 3/3 页、标题命中 3/3；pypdfium2 → 3/3 张 1200×675 PNG；PDF 嵌入 DengXian/DengXian-Bold/DengXian-Light/ArialMT；
- 全部 PNG 已实际查看，中文字形正常、版式/页脚一致。首稿窄卡片出现单字孤行，视觉检查发现后缩短文案、重建、重渲染并复核通过——说明交付包含真实的检查—修复闭环。

### 3.3 与朴素脚本基线的本地对照（非正式 base Agent 对照）

为避免只凭自述，作者实现了一个**朴素脚本基线**：用不相关默认 `python-pptx` 主题从零生成相同合成中文标题/要点，把宽图强行设为 4.8×3.0 in（比例 1.6，原图 2.222），不加讲稿/证据。两套输出均由同一 PowerPoint 16 环境打开导出/栅格化并检查。它只作下界对照，**不是**平台固定 base Agent 或官方质量分。

| 可观察指标 | 朴素脚本基线 | 加载本 Skill（原生目标模板） | 改善 |
|---|---:|---:|---|
| 目标模板受保护部件逐字节保持 | **0/25**；stock Calibri/不同配色 | **25/25**；原生 DengXian/主题保留 | 真实模板继承 |
| 输出画幅 | 默认 **4:3** 10×7.5 in | 原生 **16:9** 10×5.625 in | 跟随模板 |
| 使用的版式 | 默认英文库存版式，不匹配目标原生名 | 真实 `标题幻灯片`/`标题和内容`/`仅标题` | 正确选版式 |
| 讲稿 | **0/3** | **3/3** | 可讲解 |
| 来源/证据映射行 | 0 | **4** | 证据可追溯 |
| 图片失真页 | **1/1 被标记** | **0/1**，误差 0.0 | 图表不失真 |
| Lint | 缺讲稿、图片变形等结构问题（非交付） | **0 errors / 0 warnings**，`verified_pptx_pdf_png` | 可复核交付 |

目视对照也一致：基线封面/标题使用不匹配大字号出现尴尬折行、灰色副标题对比偏弱、图被横向拉伸且页面大面积空；guided 版保留原生主题色/中文字体，强调卡对比清晰，图像不变形，页脚/页码一致。

**效率增益的诚实口径**：未进行计时真人实验，因此不宣称“节省了 X% 人工工时”。可以确认的是流程自动化：一个 spec 生成 PPTX、build/lint manifest、真实 PDF/PNG、证据映射和结果记录，无需手改 OOXML 关系；5 页合成案例本地 render+PNG 阶段 8.646 s；负向回归自动定位图片/版式/占位符/溢出/讲稿等错误。最终增益以平台固定三案例的配对结果为准。

### 3.4 纯标准库与异常路径证据

- **纯标准库实跑**：在 `python-pptx`、`lxml`、`pypdf`、`fitz`、`pypdfium2` 均不存在的系统 Python 3.15.2 中，`build` 产生有效 5 页可编辑 deck，`lint` 0 errors。与 Python 3.12 构建的 62 个 ZIP 成员 payload/CRC 全部一致（仅运行时 zlib 压缩字节不同）。
- **负向回归**：故意缺失 layout/placeholder、坏/缺失图片、缺标题、标题溢出、`stretch` 请求、JPEG cover 裁切等组合，产生 7 个预期 lint errors 与可读告警；坏图留在明示占位框中；JPEG cover 以 `srcRect` 各裁 25% 保持比例，审计误差 0.0；未静默成功。
- **旧稿清理**：对原有 slides+notes 的模板重建 5 页，原 master/layout/theme/notes-master 28/28 部件保留，旧稿不残留。
- **v1.1 自测**：`python -S pptkit.py self-test --template <真实模板> --render` 在作者环境 **7/7** 检查通过（25/25 部件保持、lint 0 errors、3/3 引文验证、伪造引文被拒 `partial`、正确运行 `completed` 且 provenance 哈希绑定）；纯 `python -S` 无 site packages 的无渲染模式同样 7/7 通过并诚实返回 `partial`。
- **v1.1 完成门禁**：八组机器回归中，未篡改基线 `completed`；翻转 1 个 PNG 字节、重建不重渲染、删除 build manifest、改坏 1 条引文、case 页数冲突、模板文件不匹配均正确 `partial`；用 `register-render` 绑定真实外部渲染文件后 `completed` 且明确记录 `external_declared`。详见 [`validation/`](validation/) 与 [`references/validation.md`](references/validation.md)。
- **v1.1 纯标准库源图链**：stdlib PNG 解码与 Pillow 在 4 张真实 PNG 上逐像素完全一致；在无法导入 Pillow 的 `python -S` 下完成 1500×1125 论文页图到 745×408 清洁图裁切（记录坐标/哈希）；`pdf-pages` 输出 5 页 150 dpi；`assets` 导出草稿嵌入图并关联使用页；原生图表审计恢复 2 系列×3 缓存值。 

完整数字、环境、目视记录和未验证项见 [`references/validation.md`](references/validation.md)。

## 四、竞赛亮点与合规要点

- **实际效果**：真实模板 bytes 保留 + 可查占位符继承；真实 PDF/PNG + 逐页文字/图像/备注/证据/变更记录；全中文、宽屏、多种图/表与原生可编辑表格均实际渲染核对；草稿图片占位符、表格占位符直接填充经真实模板回归。
- **使用增益**：同一 spec→deck→exports→evidence/result 链，全册批处理；`scaffold` 降低 layout/key/时间编写成本，`assets`/`pdf-pages`/`crop-image` 无需额外库即可把真实图片证据带入指定模板；结构问题由 lint 提前定位；质量对照有可复现数据和目视证据，且明确不夸大效率结论。
- **创新增益**：缺 pip 也可运行的纯 stdlib OOXML 适配层与 PNG 编解码/源图 provenance；证据→页面 schema 且实际核验 quote/value/页号；几何/字体/图表比例/对比度/时间/合同联合 QA；构建、渲染与最终字节 SHA-256 三方绑定；失败可见且诚实终态。
- **可靠体验**：清晰触发描述、一条龙 runbook、完整字段参考、异常降级表、安装零第三方依赖、视觉检查闭环、可迁移至不同模板/语言/页数；随包可运行 `self-test` 与机器生成报告。
- **生态贡献**：规范方法文档、可复用脚本/检查器、示例 spec/输入/输出、负向测试、`validation/` 自测命令/原始机器报告与本地验证记录；后续可扩展更多模板/语言/渲染后端。
- **合规**：提交包全为 UTF-8 文本，且提交暂存排除了版本控制用的 `.gitignore`；Skill 资源统一使用保守文本扩展名（`.md`/`.py`/`.json`/`.txt`，其中 notes master 骨架与 PowerShell 渲染助手也以 `.txt` 保存，运行时才物化临时脚本）。无 symlink、密码、Token、API Key、本地数据或个人隐私；无二进制 PPTX/PDF/PNG 或预制正式答案；不伪造平台分数；运行产物在 `/app/output` 动态生成。GitHub 公开仓库根即作品根目录，`GITHUB_URL.txt` 第一行指向仓库，第二行指定 `SKILL.md`。详见仓库 [`README.md`](README.md) / [`README.zh-CN.md`](README.zh-CN.md)。
