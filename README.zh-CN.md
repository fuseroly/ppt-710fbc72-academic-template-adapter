# slide-evidence-adapter

[English](README.md) | **简体中文**

> 面向 Agentic Science Playground 题目 `ppt-710fbc72`「学术 PPT 模板与格式适配」的**证据优先学术演示模板适配 Skill**。  
> **状态**：v1.1.0 开源 Skill 与本地合成回归验证已完成；尚不在此声称任何官方分数，最终以平台冻结三案例的正式评测为准。

## 项目定位

`slide-evidence-adapter` 把**真实提供的论文/材料、目标模板和可选起始稿**适配成一份可编辑、可讲解、可追溯、可复跑的学术演示。它是可被 Agent 调用的通用 Skill，而不是预先写好的 PPT 或针对隐藏案例的固定答案。

真实运行时，Agent 读取 `/input/case.json`、任务书、论文/补充材料/图表、目标 `.pptx` 模板与旧稿，先审计模板、提取证据、规划页级主张，再写 JSON deck spec，由确定性工具链完成：可编辑 PPTX、真实渲染 PDF/PNG、逐页证据映射、QA 记录和 `result.json`，全部写入 `/app/output`。

重点解决五类常见失败：

1. **模板假套用**：只换配色，母版/版式/主题继承关系并未真实发生；
2. **版式失控**：文本溢出靠压小字号、裁切或隐藏硬塞；
3. **证据断裂**：数字、图号、声明与源论文对不上，讲稿缺失；
4. **图表失真**：图片被拉伸，坐标轴/图例不可读，多图排布混乱；
5. **交付不可核验**：没有结构化结果和渲染记录，失败被隐藏甚至伪造。

## 核心能力

- **零第三方运行时依赖的模板原生 OOXML 层**：核心只用 Python 标准库（`zipfile`、`xml.etree.ElementTree` 等，Python ≥3.10）。复制目标模板包，原 master/layout/theme 部件逐字节保留；新 slide 具备真实 OOXML 部件、关系、content type 和 presentation 关系。
- **可查的继承**：文本占位符写 `<p:ph>` 且不写显式 `<a:xfrm>`，几何/样式由 layout/master 解析继承；审计器解析 layout/master 几何、样式层级、主题色/字体与 notes。
- **真正可编辑的对象**：段落/run/项目符号、主题色、原生表格、独立图片、圆角强调卡、分隔线、真实 notesSlide 讲稿、页脚和 `<a:field type="slidenum">` 页码，不是整页截图。
- **证据到页面的映射**：每页记录 `claim`、`role`、`time_seconds`、`notes`、`source_refs`（source + 精确 locator + quote/value + basis）、`uncertainty`、图 `figure_ref`。最终生成 JSON/CSV 证据映射与含 `case_id` 的结构化 `result.json`。
- **证据不只声明，而是实际核验**：finalize 将每个来源解析到真实输入清单/抽取文本，检查 `quote`/`value` 的规范化 token 包含关系（保留正负号、小数、百分号、比较运算符；结构化 value 只检查标量叶值，不把 JSON 键当证据），能解析页码时核对引用页，并记录透明状态。缺失/错配引文、来源不存在、ref 不完整或证据索引缺失都会阻止 `completed`。
- **版式/媒体规则**：`contain` 完整等比显示科学图；`cover` 用 `<a:srcRect>` 等比裁切；拒绝 `stretch`。支持多图网格、原生表格；lint 检查页数、时长、可读字号下限、文本/表格溢出估算、越界/重叠、图片长宽比、对比度、讲稿/证据/合同。
- **零依赖的源图准备工作**：`pptkit assets` 导出草稿内嵌媒体并记录来源部件、哈希、尺寸及使用它的页/形状；`pptkit pdf-pages` 用可用真实光栅器把论文 PDF 渲染为逐页 PNG；`pptkit crop-image` 精确裁切图片区域并按需去除外围白边，普通 PNG 用纯标准库编解码（与 Pillow 像素逐一比对），JPEG 等可选 Pillow；草稿中的原生图表也会审计类型、系列名及缓存分类/数值。
- **真实导出与诚实状态**：Linux 优先 LibreOffice headless，Windows 尝试 PowerPoint COM，将最终 PPTX 真实导出 PDF，再用可用栅格器生成 `slide-XX.png`；`verify` 必须取得真实页数，检查页数、页面比例、归一化标题逐页命中、PDF 字体名、PNG 数量/尺寸/非空白。完整通过为 `verified_pptx_pdf_png`，否则总体为 `partial`/`failed` 并记录原因。
- **哈希绑定 provenance 与合同感知完成判定**：最终 `completed` 需要构建 manifest 匹配、权威 case 约束（页数/时长/语言/模板 SHA）匹配、机器核验证据通过，以及渲染 manifest 中的 PPTX/PDF/PNG SHA-256 与最终文件完全一致。harness 生成的导出件可用 `register-render` 绑定哈希，并透明标记为外部声明。重建/篡改/陈旧导出都会降级 `partial`。
- **降低编写成本**：`scaffold` 根据模板审计和案例约束生成合法 layout/key/时间骨架，所有内容槽为 `[[TODO...]]`，lint 会拒绝未替换标记；`self-test` 可用任意真实模板运行纯合成、含负向门禁的冒烟测试。
- **跨模板/语言复用**：已用定制 4:3 主题模板（无 notes master）与 Microsoft PowerPoint 16 原生中文 16:9 模板（DengXian 字体）实测；实际模板名由审计动态读取，不硬编码。

## 仓库结构

```text
.
├── SKILL.md                         # Agent 主入口：触发条件、硬规则、runbook
├── SUBMISSION.md                    # 中文作品说明：好任务/好作品/好效果
├── README.md / README.zh-CN.md      # 英文主 README + 中文版
├── GITHUB_URL.txt                   # 公开仓库及作品入口
├── LICENSE.txt                      # MIT 许可（文本资源）
├── references/
│   ├── deck-spec.md                 # deck spec 完整字段参考
│   ├── workflow-and-qa.md           # 叙事/排版/错误修复/渲染视觉检查手册
│   ├── ooxml-contract.md            # 结构保证、依赖、限制与来源
│   └── validation.md                # 本地合成回归证据与边界
├── examples/
│   ├── example_case.json            # 仅示例输入
│   ├── example_deck_spec.json       # 仅示意 spec
│   └── example_output_notes.md      # 调用方式与示意输出
├── validation/
│   ├── README.md                    # 可运行纯标准库自测说明
│   ├── selftest_report.json         # 作者本地机器生成合成报告
│   └── gate_results.json            # provenance/证据/合同负向门禁结果
└── scripts/
    ├── pptkit.py                    # CLI 入口
    ├── pptkit_core.py               # 标准库 OPC/XML/颜色/图片/字体工具
    ├── pptkit_audit.py              # 模板/旧稿/最终件审计
    ├── pptkit_ingest.py             # 输入发现与证据文本抽取
    ├── pptkit_imageops.py           # 纯标准库 PNG 裁切/修剪 + 草稿媒体导出
    ├── pptkit_scaffold.py           # 模板/案例感知的 TODO 标记骨架生成器
    ├── pptkit_selftest.py           # 可运行合成冒烟与负向门禁测试
    ├── pptkit_build.py              # 可编辑 PPTX 构建器
    ├── pptkit_lint.py               # 结构、版式与内容约束检查
    ├── pptkit_render.py             # 真实导出与渲染 provenance
    ├── pptkit_verify.py             # PPTX↔PDF/PNG 一致性验证
    ├── pptkit_finalize.py           # result.json、证据映射、QA、变更记录
    ├── notes_master_fallback.xml.txt  # 完整且经 Office 验证的 notes master 文本骨架
    └── render_com_pdf.ps1.txt         # Windows PowerPoint COM 导出助手（运行时才物化为临时 .ps1）
```

仓库内全部为 UTF-8 文本/代码；运行产物不提交到仓库。

## 环境要求

- **审计/构建/lint/discover/finalize 核心**：Python **≥3.10**，仅标准库；**不需要** `pip install`、`python-pptx`、`lxml` 或 `PyYAML`。
- **可选 PDF 文本抽取**：已安装的 PyMuPDF、pypdf/PyPDF2 或 Poppler `pdftotext`；不可用时改用评测 harness 提供的 pdf-text/OCR/vision 工具。
- **渲染**：Linux 的 LibreOffice/`soffice`，或 Windows 的 Microsoft PowerPoint COM；如果系统工具不同，可使用 harness `office-renderer`。
- **PDF→PNG**：PyMuPDF、pypdfium2、`pdftoppm`、`mutool` 或 Ghostscript 任一；也可使用 harness `pdf-render-tool`。

Skill 不需要任何账号、Token 或 API Key。

## 快速使用

平台会把 Skill 安装到 `/skills/weekly-skill`。手动运行时将本目录放在该路径，或设置正确的 `SKILL_DIR`。

```bash
SKILL_DIR=/skills/weekly-skill
KIT="$SKILL_DIR/scripts/pptkit.py"
mkdir -p /app/work /app/output

python3 "$KIT" discover --input /input --out /app/work
python3 "$KIT" extract  --input /input --out /app/work
python3 "$KIT" inspect  --pptx /input/target_template.pptx --out /app/work/audit

# 可选：生成合法 layout/key/时间骨架，随后替换所有 [[TODO...]]
python3 "$KIT" scaffold --template /input/target_template.pptx \
  --case /input/case.json --out /app/work/deck_spec.json

# 阅读真实来源与审计后，由 Agent 编写 /app/work/deck_spec.json
python3 "$KIT" build --template /input/target_template.pptx \
  --spec /app/work/deck_spec.json --out /app/output/presentation.pptx \
  --manifest /app/work/build_manifest.json --asset-dir /app/work --asset-dir /input

python3 "$KIT" lint --pptx /app/output/presentation.pptx \
  --spec /app/work/deck_spec.json --manifest /app/work/build_manifest.json \
  --out /app/work/lint_report.json

python3 "$KIT" render --pptx /app/output/presentation.pptx \
  --pdf /app/output/presentation.pdf --png-dir /app/output/previews \
  --manifest /app/work/render_manifest.json --work-dir /app/work/render_work

python3 "$KIT" verify --pptx /app/output/presentation.pptx \
  --pdf /app/output/presentation.pdf --png-dir /app/output/previews \
  --out /app/work/render_verification.json --language zh-CN

# 零 lint 错误并完成逐页 PNG 目视检查后：
python3 "$KIT" finalize --case /input/case.json --spec /app/work/deck_spec.json \
  --out /app/output --work /app/work --pptx /app/output/presentation.pptx \
  --pdf /app/output/presentation.pdf --png-dir /app/output/previews
```

如案例合同规定了不同文件名或额外 `result.json` 字段：把额外字段写入 spec 的 `result_extras`，在 `/app/output` 按合同生成对应文件，并把真实路径传给 `finalize`。

若 PDF/PNG 由 harness 工具而非 `pptkit render` 生成，先绑定文件哈希：

```bash
python3 "$KIT" register-render --pptx /app/output/presentation.pptx \
  --pdf /app/output/presentation.pdf --png-dir /app/output/previews \
  --manifest /app/work/render_manifest.json --backend harness-office-renderer
```

### 最小 spec 形状

```json
{
  "schema": "slide-evidence-adapter/deck-spec-v1",
  "language": "zh-CN",
  "expected_slide_count": 2,
  "expected_duration_seconds": 90,
  "slides": [
    {
      "layout": "标题幻灯片",
      "role": "cover",
      "time_seconds": 20,
      "fill": {"ctrTitle": {"paragraphs": ["经核验的论文标题"], "size": 32},
               "1": {"paragraphs": ["论文中的作者与会议信息"], "size": 18}},
      "notes": "基于标题页的口头开场。",
      "source_refs": [{"source": "paper.pdf", "locator": "第 1 页标题页", "basis": "direct"}],
      "uncertainty": []
    }
  ]
}
```

以上仅示意结构；真实运行必须使用审计得到的精确 layout 名/placeholder key 与真实证据。完整字段、图片/网格、原生表格、强调卡、段落格式和证据对象见 [`references/deck-spec.md`](references/deck-spec.md)；标注为示例的输入/调用/输出见 [`examples/`](examples/)。

## 运行时输出

| 文件 | 作用 |
|---|---|
| `presentation.pptx` | 可继续编辑的模板原生 PPTX（或合同指定名） |
| `presentation.pdf` | 对最终 PPTX 的真实 Office 渲染 |
| `previews/slide-01.png …` | 从该 PDF 栅格化的逐页预览 |
| `result.json` | `case_id`、诚实状态、逐页主张/讲稿/来源/图表/继承、渲染与 QA、不确定性、限制、变更、哈希及原 `output_contract` 字段 |
| `evidence_map.json/.csv` | 每页 → 源文件/定位/证据值/图表 的映射 |
| `qa_report.json` | 完整 lint、渲染验证及 provenance |
| `change_log.md` | 逐页操作、模板保留结论与复现命令 |

## 本地验证结果（合成回归，不是官方成绩）

CLI 下载包未提供可下载的正式案例，故验证均使用作者合成夹具，在 Windows PowerPoint 16 + pypdfium2/pypdf 环境完成，另做 Python 3.15 纯标准库构建检查。详细数字、环境与未验证项见 [`references/validation.md`](references/validation.md)。

| 合成回归 | 实测结果 |
|---|---|
| 英文 4:3 定制主题模板，5 页/4 分钟，notes master 兜底，宽图+强调卡+双图网格+原生表格 | `completed`；**25/25** 模板部件字节保持；5/5 讲稿；**17 个继承占位符**；3 张等比图；1 个原生可编辑表格；9 条映射证据行；lint 0 errors（2 条本地字体探针保守告警）；PDF 5/5、归一化标题命中 5/5、PNG 5/5（1200×900）；逐页目视通过 |
| 原生 Microsoft PowerPoint 16:9 中文模板，3 页/100 秒 | `completed`；**25/25** 原生部件保持；10 个继承占位符；3/3 讲稿；`zh-CN` 语言模式 lint **0 errors / 0 warnings**；PDF 3/3、标题命中 3/3、PNG 3/3（1200×675）；嵌入 DengXian；发现窄卡片单字孤行后修改重建并目视复核通过 |
| 独立纯标准库检查 | 系统 Python 3.15 中无 `pptx/lxml/pypdf/fitz/pypdfium2`，build+lint 仍通过；62 个 ZIP 成员 payload/CRC 与 Python 3.12 构建完全一致 |
| v1.1 源图流水线 | `assets` 导出草稿 PNG 并关联使用页；`pdf-pages` 以 150 dpi 渲染 5 页真实 PDF；`crop-image` 在禁用 site packages 的 `python -S` 中运行，stdlib PNG 解码与 Pillow 在 4 张 PNG 上像素完全一致，输出 745×408 清洁图片并记录裁切几何/哈希；原生图表审计恢复 2 系列×3 缓存值 |
| 负向测试 | 缺 layout/placeholder、坏/缺图片、缺标题、溢出与 `stretch` 请求均产生明确告警/错误；JPEG cover 裁切误差 0.0；旧稿清理保留 28/28 受保护部件 |
| 朴素脚本基线对照（合成，不是平台 base Agent） | 目标受保护部件 **0/25 vs 25/25**；画幅 **4:3 vs 原生 16:9**；讲稿 **0/3 vs 3/3**；证据行 **0 vs 4**；图片失真 **1 vs 0**；基线目视可见不匹配主题/版式与拉伸图片 |
| v1.1 最终自测与负向门禁 | `python -S pptkit.py self-test --template ... --render`：7/7 项通过；25/25 模板部件保留、lint 0 errors、3/3 证据引文核验；伪造引文被拒为 `partial`，正确运行 `completed` 且 provenance 哈希绑定。篡改 PNG、陈旧导出、缺 manifest、案例页数冲突、模板不匹配均正确降级 `partial`。 |

**不虚报效率百分比**：未做计时真人实验。可确认的是流程自动化消除了手改 OOXML 关系并重复执行确定性检查；实际使用增益以平台三案例受控对照为准。Skill 对失败保持可见、诚实，不伪造 PDF/PNG 或分数。

## 适用条件与已知限制

适用于标准 OOXML `.pptx` 模板、可读 PDF/OOXML/文本来源、真实位图图表以及存在 Office/PDF 渲染工具的环境。它保留模板现有母版/版式，不会伪造缺失版式，也不会从零生成原生数据图表/SmartArt/动画或嵌入字体；PDF/SVG/EMF 矢量图与旧式/加密文件需先用合适工具转换；溢出/重叠是启发式估计，必须目视检查实际 PNG。Linux LibreOffice 转换分支未在 Windows 作者机实跑；若本地后端缺失可使用 harness 工具或诚实 `partial`。详见 [`references/ooxml-contract.md`](references/ooxml-contract.md)。

## 竞赛与合规要点

- 题目：`ppt-710fbc72`「学术 PPT 模板与格式适配」。
- 交付物：**仅 Skill 源码与文本资源**；无二进制 PPTX/PDF/PNG、无预制正式答案、无符号链接、无账号凭证/API Key；文件数与体积远低于 50 个/每个 500KB/总计 2MB 上限。
- 任务价值、作品设计、创新点与本地合成证据汇总见 [`SUBMISSION.md`](SUBMISSION.md)。
- 作品为本题原创；未使用隐藏评分资料、其他参赛者答案或私有材料。随包的通用 notes-master 文本骨架仅用于兼容性兜底，不含任何案例数据。

## 许可

MIT，见 [`LICENSE.txt`](LICENSE.txt)。
