# Changelog

All notable changes to this project are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [1.0.0] - 2026-12-03

### Added

- `medical-pop-sci-writer/SKILL.md`：通用规范版入口，含第 0 节 DOCX 路由优先级声明与 8 阶段工作流。
- `scripts/build_docx.py`：直接操作 OOXML `w:rFonts`，实现「中文宋体小四 + 英文数字 Times New Roman + 标题黑体三号加粗 + 小标题加粗」的精确排版，固定章节顺序，输出 `build_report.json`。
- `scripts/check_article.py`：正文口径字数、章节顺序、参考文献连续性与字段、占位符白名单、禁用词、图注表注、免责关键句，以及 `--docx` 的 OOXML 回读断言。
- `scripts/probe_env.py`：只读环境探测，扫描候选 Python 解释器并输出 `recommended_python`、能力矩阵与 `branch` 降级分支。
- `scripts/make_charts.py`：matplotlib 无头生成数据图与 `figures_manifest.json`。
- `scripts/make_release_zip.py`：生成保留顶层目录、符合 SkillHub 后缀白名单的预打包 ZIP。
- 7 份 `references/`：期刊体例与 GB/T 7714—2015、来源分级与检索式、反幻觉规则、免责与作者模板、字体字号规范、AI 图 C1~C8 二次检查清单、article.json 数据契约。
- 4 份 `assets/`：框架模板、证据台账、AI 绘图提示词模板、运行配置样例。
- `marketplace/`：平台扩展版 frontmatter、`skillhub.json`、开放平台与 SkillHub CLI 两份逐步提交清单。
- `dist/medical-pop-sci-writer-v1.0.0.zip`：供网络用户直接下载导入的预打包 ZIP。
- GitHub-ready 根文件：`README.md`、`LICENSE.txt`、`.gitignore`、`.github/workflows/validate.yml`、`examples/sample_article.json`。

### Changed

- 配图策略按用户确认为 **AI 图优先**：每篇以 AI 卡通示意图为主配图，数据图表按需补充；环境探测结果改为决定「数据图表能否用 Python 生成」以及「AI 不可用时的兜底」。
- 字数口径按用户确认为 **正文口径**：仅标题 / 作者 / 正文计入 1500±200 与 ≤2000 判定，免责、参考文献、图注表注不计入。
- 文章作者默认字面占位符 `XXX　YYY`（全角空格 U+3000），运行时询问覆盖，禁止编造真实身份。
- 中文名「医药科普撰写」作为市场展示名 `display_name`；内部 `name` 与目录名保持 kebab-case `medical-pop-sci-writer`（Agent Skills 规范硬约束）。

### Fixed

- 规避宿主 HTML→DOCX 转换器与 editor_sdk 无法分离中西文字体的问题：改用自带 `build_docx.py`。
- 规避 GitHub 自动 ZIP 多一层 `<repo>-main/` 导致导入失败：提供 `dist/` 预打包 ZIP 并在 README 明示。
- 规避 SkillHub 上传器后缀白名单限制：模板与台账只用 `.md` / `.json` / `.txt` / `.py`，`LICENSE.txt` 带扩展名，打包排除 `__pycache__` / `tests` / `.github` / `staging`。

### Known Limitations

- **不代提交市场**：开放平台入驻 / 资质认证、SkillHub 实名认证 / API Token、平台审核与上架均需用户本人完成。
- **不保证科学事实最新性**：文中信息基于检索时公开共识；查重 ≤15% 与三审三校需用户自行送检 / 人工终审。
- **不提供医疗建议**：不产生个体化剂量建议，不替代医师诊断与处方。
- 参考文献真实性由证据留痕与人工终审保证；`check_article.py` 只能校验字段存在与编号连续，不能替代人工打开原文核对。
- `examples/sample_article.json` 的文献与数据均为演示占位，仅用于验证脚本，**不得作为真实科普文章发布**。
- 宿主的 `workbuddy-office-routing` 是否允许 Skill 覆盖通用 DOCX 路由，需在重启宿主后实机触发验证。

[1.0.0]: https://github.com/YOUR_GITHUB_ACCOUNT/medical-pop-sci-writer/releases/tag/v1.0.0
