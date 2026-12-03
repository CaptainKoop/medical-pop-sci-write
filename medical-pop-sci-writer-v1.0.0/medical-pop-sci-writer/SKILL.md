---
name: medical-pop-sci-writer
description: 医药科普文章撰写 Skill。当用户给出药品、疾病或药物治疗相关主题，要求按中国药房网络版 / 中国药业公众号体例产出 1500 字左右、附真实参考文献与配图、并交付精确排版 Word 文档时使用。中文触发词：医药科普、写科普文章、药品科普、疾病科普、用药科普、科普推文、科普文稿、中国药房、中国药业、药学科普、医学科普、医疗科普。英文触发词：medical popular science article, patient education article, drug explainer, health science article, CN pharmacy style.
display_name: 医药科普撰写
display_name_en: Medical Popular Science Article Writer
description_zh: 按中国药房网络版 / 中国药业公众号体例撰写 1500 字左右医药科普文章，附已引用的真实参考文献、配套图表及精确排版 Word 文档（中文宋体小四、英文数字 Times New Roman、标题黑体三号加粗）。
description_en: Write a ~1500-character Chinese medical popular-science article in CN pharmacy magazine style, with verified real references, matched figures/tables and a precisely typeset DOCX (SimSun for Chinese, Times New Roman for Latin and digits).
version: 1.0.0
author: XIANG GUIYUAN
agent_created: true
---

# 医药科普撰写（Medical Popular Science Article Writer）

面向患者、家属与普通公众撰写中文医药类科普文章，体例参考《中国药房》网络版与《中国药业》公众号，终稿为精确排版的 Word 文档。

---

## 0. 优先级声明（必须最先阅读）

本 Skill 自带 `scripts/build_docx.py`，通过 python-docx 直接操作 OOXML `w:rFonts`，实现「中文宋体小四 + 英文与数字 Times New Roman + 标题黑体三号加粗 + 小标题加粗」。

**生成 Word 终稿时一律直接执行 `scripts/build_docx.py`，不得交由宿主通用 DOCX 生成链处理。** 原因：

1. HTML→DOCX 转换器只把 `font-family` 第一项映射为 `w:eastAsia`，没有 `w:ascii` / `w:hAnsi` 分离入口，无法让中文与英文用不同字体。
2. editor_sdk 的 `doc_update_text_property.font_family` 原始 schema 说明为「会同时应用到中、西文字体」，同样无法分离。
3. `workbuddy-office-routing` / `workbuddy-docx` / `tdoc-orchestrator` 均把「用户给出具体字体、字号值」判为编辑族，明确排除在生成链之外。

因此本 Skill 的精确排版脚本**优先于**宿主 `workbuddy-office-routing` 的通用 DOCX 路由。仅当用户明确要求「生成后在编辑器里继续改稿」时，才在保存并校验完成后调用 editor_sdk 打开文档。

证据与实现细节见 `references/typography-and-docx-font-spec.md`。

---

## 1. 用途与触发场景

- 输入：一个药品（通用名）、一个疾病，或一个药物治疗相关主题。
- 输出：1500 字左右、2000 字以内的中文科普文章 + 配套图片与表格 + Word 终稿，输出到工作目录。
- 体例：疑问式 / 口语化标题（可带破折号副标题）、3~5 个口语化设问小标题、有数据有案例、顺序编码制真实参考文献。
- 内容顺序（严格固定）：标题 → 作者信息（姓名　作者单位）→ 正文 → 免责和就医提醒 → 参考文献。

---

## 2. 能力边界与合规红线

**能做**：检索并核对权威来源、撰写通俗准确的科普文字、生成配图与表格、按指定字体规格排版 Word、自检字数与格式。

**不能做**（与科普写作专家能力边界一致）：

- ❌ 原创科研：不产生新结论、不替代同行评议。
- ❌ 医疗建议：不给个体化剂量、不替代医师诊断与处方。
- ❌ 保证科学事实最新性：文中信息基于检索时的公开共识，可能随新证据更新。

**合规红线**：

- 统一使用药品通用名（INN / 中文通用名），**不使用商品名**。
- 不整段复制药品说明书、指南原文或期刊受版权保护的段落；只摘录关键数据并标注来源。
- 不出现厂家宣传语、购买链接、二维码、带货内容。
- 不使用「治愈 / 根治 / 保证 / 绝对安全 / 最新 / 首选」等绝对化表述。
- 不虚构患者、病例、机构、作者、期刊、卷期页码、DOI、URL、引用日期、指南版本号、发生率数值。
- 查重 ≤15% 与三审三校由用户自行送检 / 人工终审，本 Skill 不谎称已完成。

---

## 3. 依赖与环境探测

**请在技能根目录下执行以下命令，或使用绝对路径（通过动态探测获取）**

使用相对于技能根目录的相对路径

```bash
scripts/probe_env.py
```

或者运行WorkBuddy 支持的变量

```bash
{skill_dir}
```

读取输出的 `branch` 字段决定配图路径（见第 5、7 节），并读取 `recommended_python` 字段：**后续所有 `python <script>` 命令一律改用该解释器执行**。探测脚本会扫描候选解释器并按可用依赖数打分，避免「默认 python 缺 matplotlib / python-pptx / PyYAML」导致脚本中途失败；分发到其他机器时同理，无需写死本机路径。可用环境变量 `MPSW_PYTHON_CANDIDATES`（冒号或分号分隔）追加候选解释器。

探测脚本只读、不安装任何东西、退出码恒为 0。

| 类别      | 能力                                                                          | 说明                                                                      |
| ------- | --------------------------------------------------------------------------- | ----------------------------------------------------------------------- |
| 宿主检索    | `WebSearch`（明确支持微信公众号内容作为搜索源）、`WebFetch`、`domain_search`、`knowledge_search` | **主检索通道**，开箱可用                                                          |
| 宿主绘图    | `ImageGen`（需先经 ToolSearch 载入）、`ViewImage`（图片二次复核）                           | AI 卡通示意图主通道                                                             |
| 推荐解释器已装 | Python 3.13、python-docx 1.2.0、matplotlib、openpyxl 3.1.5、pillow、python-pptx  | 数据图表 / Word 原生表格 / 精确排版；以 `probe_env.py` 的 `recommended_python_libs` 为准 |
| 本机未装    | R、`bsk`（browser-skill CLI）、`mcporter` CLI                                   | 不要假设可用；需要时按 `references/ai-figure-guidelines.md` 降级                     |

**不要**在 SKILL.md 中写死本机路径以外的绝对依赖；脚本通过 `probe_env.py` 的能力矩阵自适应。

---

## 4. 输入与配置

| 项    | 默认值                               | 说明                                                          |
| ---- | --------------------------------- | ----------------------------------------------------------- |
| 主题   | 必填                                | 药品 / 疾病 / 药物治疗主题；缺失时只问这一个问题，不扩写                             |
| 作者姓名 | `XXX`                             | 字面占位符，**运行时必须询问是否覆盖**，禁止编造真实身份                              |
| 作者单位 | `YYY`                             | 同上；作者行格式为 `XXX　YYY`（中间为全角空格 U+3000）                         |
| 字数口径 | `body`                            | **正文口径**：仅标题 / 作者 / 正文计字，目标 1500±200，硬上限 2000；免责、参考文献、图注不计入 |
| 输出目录 | 工作目录 `--outdir`                   | 可用 `--outdir` 覆盖                                            |
| 配置样例 | `assets/docx_config.example.json` | 页边距、行距、字体覆盖值                                                |

如用户指定了目标读者、指南版本、期刊栏目或投稿用途，写入 `metadata` 并在框架阶段体现。

---

## 5. 工作流（8 阶段，按顺序执行）

### 阶段 1 · 输入澄清

确认主题类型、目标读者、是否指定指南版本、作者信息是否覆盖 `XXX` / `YYY`、输出文件名。默认是/否类问题合并成一次询问，避免反复打断。

### 阶段 2 · 检索取证

按 `references/source-tiers-and-query-terms.md` 的 T1/T2/T3 分级，用 `WebSearch`（含公众号源）广撒网 → `WebFetch` 抓 T1/T2 原文 → `domain_search` 做多源综合 → `knowledge_search` 补内部知识。

每条证据必须留痕：`ref_id / source_tier / title / author_org / publish_date / url_or_doi / access_date / quoted_text / used_in_section`（模板见 `assets/evidence_table_template.md`）。

**硬规则**：T3（企业公众号 / 行业媒体）仅作线索，必须回溯到 T1/T2 原文才能进入参考文献；失效链接必须替换或删除该条引用。

### 阶段 3 · 框架与字数预算

用 `assets/article_outline_template.md` 生成疑问式标题（可带破折号副标题）+ 3~5 个口语化设问小标题，按**正文口径**分配字数：引言约 200、每个小标题 280~320、案例约 150、小结约 100。同时把 1~2 张图表位置预留到具体段落。

### 阶段 4 · 正文撰写

要求「有数据、有案例」。所有数字（剂量、发生率、样本量、OR/RR、随访时间）逐条挂 `ref_id`；正文使用顺序编码 `[1][2]`；统一通用名；不写绝对化表述。

案例只用公开文献已发表的去标识化案例并标 `[n]`；若用户未提供真实案例，改写为「典型场景（示意）」并明确标注，不冒充真实病例。

### 阶段 5 · 配图与表格（**AI 图优先**）

默认以 AI 生成的卡通示意图作为主配图，数据型内容按需补充 Python 图表与 Word 原生表格。

1. 先按 `references/ai-figure-guidelines.md` 的 **C5/C6** 从 T1/T2 原文构造事实底座：把该段对应的解剖、机制、流程描述填入 `assets/figure_prompt_template.md` 的 `facts` 字段；涉及人体或生理结构时写入器官位置、左右关系、血流/信号方向、层次比例约束，并附至少 1 条 `[n]` 来源。
2. 用 `ImageGen`（先 ToolSearch 载入）生成卡通示意图；提示词必须包含「科普卡通示意图、非真实解剖结构、不出现商品名 / 厂家 / 剂量数字」，**图内不放中文文字**（防 AI 生成乱码），所有标签放到 Word 图注。
3. **C7 二次检查**：生成后用 `ViewImage` 打开 PNG，逐项复核解剖位置与左右、箭头 / 流程方向、标签无乱码、无商品名与厂家标识、无绝对化表述、与所属段落事实一致、无残缺肢体或错误连接。
4. **C8 处置**：不通过 → 重生成（最多 2 次）→ 仍不通过则把图标注改为「示意图，非真实解剖结构」并移除可疑结构，或降级为 Word 原生表格 + 文字说明。
5. 数据图表按需调用 `scripts/make_charts.py`；对比型数据优先用 `build_docx.py` 的 Word 原生表格（可编辑、字体可控）。
6. 所有图片与表格都必须有 caption，含「示意图」或「数据图」标识、来源 `[n]`、以及「示意图，非真实解剖结构」声明。

### 阶段 6 · Word 生成

把内容整理为 `article.json`（契约见 `references/article-json-schema.md` ），然后直接执行（`python` 均指第 3 步输出的 `recommended_python` ）：

```bash
python scripts/build_docx.py --input "article.json" --figures "figures_manifest.json" --outdir "./" --author "XXX" --affiliation "YYY" --strict
```

```python
python
```

脚本按固定顺序写入：标题 → 作者信息 → 正文 → 免责和就医提醒 → 参考文献，并输出 `build_report.json`。

请优先使用 `probe_env.py` 探测出的 `recommended_python` 路径替代 `python` 命令。如果探测失败，请根据当前操作系统自行判断使用 `python` 或 `python3`。

### 阶段 7 · 校验

```bash
python scripts/check_article.py --input "article.json" --docx "<生成的.docx>" --scope body --target 1500 --min 1300 --max 2000 --strict-order --check-refs --check-placeholders --json --strict
```

脚本校验字数、章节顺序、参考文献连续性与集合一致、占位符白名单、禁用词、图注表注、免责关键句，并回读 docx 的 OOXML 断言字体 / 字号 / 缩进 / 图表数。**任一失败必须回到对应阶段修正，不得带着错误交付。**

### 阶段 8 · 交付

Word 终稿输出到工作目录，附 `build_report.json`、`check_report.json`、`figures_manifest.json`、证据台账。用一段话说明：本 Skill 已本地安装、上架材料已备齐、正式发布需用户本人完成；并提示「Skill 在宿主会话启动时枚举，新装后需重启宿主才会出现在技能列表」。

---

## 6. 硬约束落点表

| 约束                            | 负责文件                                                                                                               |
| ----------------------------- | ------------------------------------------------------------------------------------------------------------------ |
| 正文 1500±200、≤2000（正文口径）       | `scripts/check_article.py --scope body`；`build_report.json` 同时输出全文口径供参考                                            |
| 中文宋体小四 / 英文数字 Times New Roman | `scripts/build_docx.py` `set_run_font()` + `references/typography-and-docx-font-spec.md`                           |
| 标题黑体三号加粗、小标题加粗                | `build_docx.py` 的 `Title` / `SubHeading` 样式                                                                        |
| 严格章节顺序                        | `build_docx.py` 固定写入序列 + `assert_order()`；`check_article.py --strict-order`                                        |
| 真实参考文献不得编造                    | `references/fact-check-and-antihallucination.md` + 检索留痕 + `check_article.py --check-refs`（脚本只保证字段不可留空，真实性靠留痕与人工终审） |
| 作者 `XXX　YYY`                  | `assets/docx_config.example.json` + 运行时询问 + 占位符白名单                                                                 |
| AI 图科学性与二次检查                  | `references/ai-figure-guidelines.md` C1~C8 + `ViewImage`                                                           |
| 免责和就医提醒固定小节                   | `references/disclaimer-and-author-templates.md`                                                                    |

---

## 7. 错误处理与降级矩阵

| 情形                                                                          | 分支              | 处置                                                 |
| --------------------------------------------------------------------------- | --------------- | -------------------------------------------------- |
| `probe_env.py` → `branch=charts`                                            | L0              | AI 图仍为主配图；数据型内容补充 matplotlib 图表 + Word 原生表格        |
| Python / matplotlib / openpyxl / python-docx 任一缺失，且 R / bsk / mcporter 均不可用 | L2 `ai_figures` | 全部配图走 AI 卡通示意图，严格 C5~C8；在交付说明中记录降级原因               |
| 仅部分库缺失（如有 python-docx 无 matplotlib）                                         | L1              | 用 openpyxl / python-pptx 生成中间图表，或直接以 Word 原生表格承载数据 |
| `ImageGen` 不可用                                                              | L3 `text_only`  | 降级到 Python 图表 / Word 表格，并明确告知用户「本次未生成 AI 示意图」      |
| 检索不到 T1 来源                                                                  | —               | 如实告知证据不足，降低表述强度或停止该段撰写；禁止用 T3 二手摘要冒充               |
| 链接失效                                                                        | —               | 替换或删除该条引用，不得保留死链                                   |
| 字数超限                                                                        | —               | 回到阶段 3 压缩框架与段落，不靠删参考文献凑数                           |
| 字体断言失败                                                                      | —               | 检查是否漏设表格单元格 run 的 `set_run_font()`，修正后重跑           |
| `ViewImage` 复核不通过                                                           | —               | 按 C8 重生成 / 改标注 / 降级表格                              |
| 参考文献跳号                                                                      | —               | 回到阶段 4 重排 `[n]` 并同步文末条目                            |

**C1~C8 检查清单**（完整版见 `references/ai-figure-guidelines.md`）：C1 探测环境 → C2 读 branch → C3 判定整体能力不足 → C4 部分缺失降级 → C5 事实底座 → C6 解剖约束 → C7 ViewImage 二次复核 → C8 不通过处置。

---

## 8. 脚本与参考文件索引（渐进式披露）

脚本（使用相对路径调用）：

- `scripts/probe_env.py`：环境探测脚本
- `scripts/build_docx.py`：Word 文档生成脚本

| 文件                    | 调用时机       |
| --------------------- | ---------- |
| `probe_env.py`        | 每次运行第一步    |
| `make_charts.py`      | 需要数据图表时    |
| `build_docx.py`       | 阶段 6，必调    |
| `check_article.py`    | 阶段 7，必调    |
| `make_release_zip.py` | 打包分发 / 发布时 |

参考文档（`references/`，按需读取，不要一次全载入）：

| 文件                                    | 何时读                    |
| ------------------------------------- | ---------------------- |
| `journal-style-and-gbt7714.md`        | 拟标题、写参考文献时             |
| `source-tiers-and-query-terms.md`     | 阶段 2 检索前               |
| `fact-check-and-antihallucination.md` | 阶段 4 写数字 / 案例前         |
| `disclaimer-and-author-templates.md`  | 阶段 4 写免责段、阶段 6 作者行     |
| `typography-and-docx-font-spec.md`    | 阶段 6 排版或字体断言失败时        |
| `ai-figure-guidelines.md`             | 阶段 5 配图                |
| `article-json-schema.md`              | 阶段 6 构造 article.json 前 |

模板与配置（`assets/`）：`article_outline_template.md`、`evidence_table_template.md`、`figure_prompt_template.md`、`docx_config.example.json`。

---

## 9. 交付物清单

- Word 终稿：`<当前工作目录>/<主题>-医药科普.docx`

- `build_report.json`：字数双口径、字体断言、顺序断言、图片 / 表格数、branch、工具版本

- `check_report.json`：校验明细

- `figures_manifest.json`：图片 id / 路径 / caption / 来源 / 是否示意图

- 证据台账：逐条来源留痕
