# article.json / figures_manifest.json 数据契约

本文件供阶段 6 构造 `article.json` 前读取。`build_docx.py` 与 `check_article.py` 都以此为准。

## 1. article.json 顶层字段

| 字段 | 类型 | 必填 | 默认 | 说明 |
|---|---|---|---|---|
| `title` | string | ✅ | — | 疑问式 / 口语化标题，可带破折号副标题 |
| `author` | string | ✅ | `XXX` | 字面占位符，运行时可覆盖 |
| `affiliation` | string | ✅ | `YYY` | 字面占位符 |
| `word_count_scope` | enum | ✅ | `body` | `body`（正文口径）或 `full`（全文口径）；判定用 `body` |
| `metadata` | object | ❌ | `{}` | `topic` / `generated_at` / `probe_branch` / `tool_versions` / `output_filename` |
| `sections` | array | ✅ | — | 正文各段，见 §2 |
| `tables` | array | ❌ | `[]` | Word 原生表格，见 §3 |
| `figure_captions` | array | ❌ | `[]` | 图注元数据（**不含图片路径**），见 §4 |
| `disclaimer` | object | ✅ | — | 免责和就医提醒，见 §5 |
| `references` | array | ✅ | — | GB/T 7714 条目，见 §6 |

## 2. sections[]

```json
{
  "heading": "集采药物的低价是否意味着效果不佳",
  "paragraphs": ["第一段……[1]", "第二段……[2]"],
  "figure_ids": ["F01"],
  "table_id": "T01"
}
```

| 字段 | 必填 | 说明 |
|---|---|---|
| `heading` | ❌ | 口语化设问小标题；为空则该节为导语 / 无标题段落 |
| `paragraphs` | ✅ | 非空字符串数组；每个数字 / 结论挂 `[n]` |
| `figure_ids` | ❌ | 引用 `figure_captions[].id`；图片插在该节段落后 |
| `table_id` | ❌ | 引用 `tables[].id`；表格插在该节段落后 |

约束：3~5 个小标题（含空导语在内共 3~6 个 section）；`figure_ids` 与 `table_id` 引用的 id 必须存在。

## 3. tables[]

```json
{
  "id": "T01",
  "caption": "表 1　原研药与仿制药关键指标对比（原创对比表；数据来源：[1][2]）",
  "header": ["对比维度", "原研药", "仿制药"],
  "rows": [["审批路径", "……", "……"], ["价格区间", "……", "……"]],
  "source_refs": [1, 2],
  "note": "表中数据据 [1][2] 整理，单位与人群限定条件与原文一致。"
}
```

`source_refs` 中的每个编号必须存在于 `references`。`check_article.py` 会校验表格 caption 含来源标识。

## 4. figure_captions[] 与 figures_manifest.json

`article.json` 的 `figure_captions[]` 只放元数据：

```json
{
  "id": "F01",
  "caption": "图 1　药物在体内的吸收与代谢路径（示意图；据 [1] 绘制；非真实解剖结构）",
  "source_refs": [1],
  "is_schematic": true,
  "review": "passed"
}
```

**图片文件路径不放这里**，由 `make_charts.py` / AI 绘图阶段产出的 `figures_manifest.json` 提供：

```json
{
  "figures": [
    {
      "id": "F01",
      "path": "C:/.../figure_01.png",
      "caption": "图 1　药物在体内的吸收与代谢路径（示意图；据 [1] 绘制；非真实解剖结构）",
      "source_refs": [1],
      "is_schematic": true,
      "font_family": "Times New Roman / SimSun",
      "dpi": 300,
      "review": "passed"
    }
  ]
}
```

`build_docx.py --figures <manifest>` 按 `id` 把两者关联；`path` 必须指向实际存在的 PNG。`review` 取值 `passed` / `regenerated` / `downgraded`，对应 AI 图 C7/C8 的复核结论；`--strict` 下缺 `review` 或值为 `failed` 会报错。

## 5. disclaimer

```json
{
  "heading": "免责和就医提醒",
  "paragraphs": [
    "本文为健康科普内容，仅供读者及专业人士普及健康知识使用，不能替代医师的诊断、处方与个体化用药建议。若遇相关疾病或不适，请及时就医……",
    "本文引用的相关药品与图片仅为阅读参考使用……无任何经济利益或宣传行为……",
    "科普内容基于撰稿时可获得的公开共识与文献……据《中国药业》「敬告读者」改编。"
  ]
}
```

`heading` 必须为「免责和就医提醒」；`paragraphs` 合并后必须含 5 个关键句（见 `disclaimer-and-author-templates.md`）。

## 6. references[]

```json
{
  "id": 1,
  "citation_gb7714": "戚锖毅，乐嘉宜，陈正奕，等. 原研和仿制苯磺酸氨氯地平片治疗社区高血压的有效性分析[J]. 世界临床药物，2021，42（5）：365-368.",
  "url_or_doi": "https://...",
  "access_date": "2026-12-03",
  "publish_date": "2021-05-01",
  "source_tier": "T2",
  "quoted_text": "……原文摘录的关键句或数字……"
}
```

| 字段 | 必填 | 说明 |
|---|---|---|
| `id` | ✅ | 从 1 连续、无跳号 |
| `citation_gb7714` | ✅ | 含文献类型标识 `[J]` / `[D]` / `[M]` / `[S]` / `[EB/OL]`；`[EB/OL]` 必含 URL 与引用日期 |
| `url_or_doi` | ✅ | 可访问链接或 DOI |
| `access_date` | ✅ | 引用日期 |
| `publish_date` | ❌ | 发布日期 / 指南版本年份 |
| `source_tier` | ✅ | `T1` / `T2` / `T3`；`T3` 不得单独作为最终依据 |
| `quoted_text` | ✅ | 从原文摘录的关键句 / 数字；**不得留空** |

`check_article.py --check-refs` 校验：id 连续、正文 `[n]` 集合 == 文末 id 集合、字段非空、类型标识存在、`[EB/OL]` 含 URL 与日期、>3 作者含「，等」或「, et al」。

## 7. 校验规则汇总

1. `references[].id` 从 1 连续。
2. `sections[].figure_ids` ⊆ `figure_captions[].id` ⊆ `figures_manifest.figures[].id`。
3. `sections[].table_id` ⊆ `tables[].id`。
4. `tables[].source_refs` 与 `figure_captions[].source_refs` ⊆ `references[].id`。
5. 正文口径字数：1500±200 且 ≤2000（标题 + 作者 + sections 的可视文字）。
6. 章节顺序：标题 → 作者 → sections → 免责 → 参考文献（由 `build_docx.py` 固定写入，不由 JSON 排序决定）。
7. 占位符 `XXX` / `YYY` 仅允许出现在作者行。

## 8. 最小可运行示例

`examples/sample_article.json`（仓库内，`make_release_zip.py` 会排除 examples 目录，不进提交包）。示例仅用于本地验证脚本，其中的文献与数据为**演示用虚构内容**，不得当作真实科普文章发布。

## 9. 与 .md 草稿的兼容

`check_article.py --input` 同时接受 `.json` 与 `.md`：

- `.json`：按上述契约做完整结构化校验。
- `.md`：按 `## ` 小标题、`[n]` 编号、关键句做正则级校验（不校验 `url_or_doi` / `quoted_text` 等结构化字段），适合在阶段 4 草稿期提前发现问题。

最终交付前**必须**用 `.json` + `--docx` 跑完整校验。
