# 医药科普撰写 · Medical Popular Science Article Writer

> 一个Agent Skills 技能包：给一个药品、疾病或药物治疗主题，自动检索权威来源、写出医药期刊/医疗机构公众号体例的中文科普文章，配上图表，并交付**精确排版**的 Word 文档。

| 项     | 值                                                       |
| ----- | ------------------------------------------------------- |
| 内部标识  | `medical-pop-sci-writer`                                |
| 市场展示名 | **医药科普撰写**                                              |
| 版本    | 1.0.0                                                   |
| 许可证   | MIT                                                     |
| 运行环境  | Python 3.10+（推荐 3.13）、WorkBuddy /或 兼容 Agent Skills 的智能体 |
| 输出    | `.docx`（中文宋体小四、英文数字 Times New Roman、标题黑体三号加粗、小标题加粗）     |

---

## 1. 它能做什么

- 输入一个**药品通用名**、**疾病**，或**药物治疗相关主题**。
- 用联网检索（诊疗指南、专家共识、学术论文、药品说明书、政府部门网站、医院与科研院所官网、专业机构公众号、医药数据库）取证并留痕。
- 写出 1500 字左右（**正文口径**，上限 2000 字）的科普文章：疑问式标题、3~5 个口语化设问小标题、有数据有案例、顺序编码制**真实参考文献**。
- 按段落配图：**AI 卡通示意图为主**，数据图表与 Word 原生表格按需补充；AI 图须以专业书籍 / 期刊 / 指南为事实底座，并在生成后做二次复核。
- 交付 Word 终稿，章节顺序固定为：**标题 → 作者信息（姓名　作者单位）→ 正文 → 免责和就医提醒 → 参考文献**。

## 2. 它不能做什么

- ❌ 原创科研、不替代同行评议
- ❌ 医疗建议、个体化剂量、替代医师诊断与处方
- ❌ 保证科学事实最新性（文中信息基于检索时的公开共识）
- ❌ 代查重（≤15%）、代三审三校：这些需用户自行送检 / 人工终审

---

## 3. 安装方式

### 方式 A · 下载预打包 ZIP

下载仓库 `dist/medical-pop-sci-writer-v1.0.0.zip`，在智能体客户端中选择「导入 / 添加技能」→ 上传该 ZIP。ZIP 内第一层即 `medical-pop-sci-writer/SKILL.md`，客户端会自动识别。

### 方式 B · 手动复制文件夹

```bash
# WorkBuddy
cp -R medical-pop-sci-writer/ ~/.workbuddy/skills/medical-pop-sci-writer/

# Claude Code
cp -R medical-pop-sci-writer/ ~/.claude/skills/medical-pop-sci-writer/

# Codex
cp -R medical-pop-sci-writer/ ~/.agents/skills/medical-pop-sci-writer/
```

复制**整个文件夹**（含 `references/`、`scripts/`、`assets/`），不要只复制 `SKILL.md`。

### 方式 C · 从 GitHub 仓库安装

`git clone` 后取仓库内 `medical-pop-sci-writer/` 这一层，按方式 B 复制。

> ⚠️ **GitHub ZIP 陷阱**：GitHub 页面「Download ZIP」生成的包会多一层 `<repo>-main/`，直接导入可能找不到 `SKILL.md`。请下载 `dist/` 里的预打包 ZIP，或解压后取 `medical-pop-sci-writer/` 这一层再导入。
>
> ⚠️ **重启生效**：Skill 在宿主**会话启动时**枚举，新安装后需重启 / 刷新会话才会出现在技能列表。

---

## 4. 触发词

**中文**：医药科普、写科普文章、药品科普、医药科普、医学科普、疾病科普、用药科普、科普推文、科普文稿、中国药房、中国药业、医药科普 Word。

**English**: medical popular science article, patient education article, drug explainer, health science article, CN pharmacy style, medical science writing, typeset DOCX.

示例提问：

> 用医药科普写一篇关于肥胖患者使用二甲双胍注意事项的科普文章，要求宋体小四、Times New Roman，输出 Word 到工作目录。

---



## 5. 版本与变更

见 `CHANGELOG.md`。当前 `1.0.0`。


