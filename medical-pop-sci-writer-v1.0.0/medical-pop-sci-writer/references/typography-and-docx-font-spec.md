# 字体字号规范与 python-docx 实现

本文件供阶段 6（排版）与字体断言失败时读取。这是本 Skill **自带 `build_docx.py` 而跳过宿主通用 DOCX 路由**的技术依据。

## 1. 字号映射（半磅值）

OpenXML `w:sz` 以**半磅**为单位，`Pt(n)` 写入后为 `val = 2n`。

| 中文字号 | pt | `w:sz` | 用途 |
|---|---|---|---|
| 三号 | 16 | 32 | 标题（黑体加粗） |
| 小三 | 15 | 30 | — |
| 四号 | 14 | 28 | 可选二级标题 |
| **小四** | **12** | **24** | **正文、作者行、小标题、参考文献** |
| 五号 | 10.5 | 21 | 图注、表注 |
| 小五 | 9 | 18 | 脚注（可选） |

## 2. 为什么要分离字体

Word 的 `w:rFonts` 有不同属性分管不同字符范围：

| 属性 | 管辖范围 |
|---|---|
| `w:eastAsia` | 汉字、日文假名、韩文等东亚字符 |
| `w:ascii` | ASCII 字符（英文、数字、半角标点） |
| `w:hAnsi` | 高位 ANSI 字符（英文、数字） |
| `w:cs` | 复杂文种（可选） |

用户要求「中文宋体小四、英文与数字 Times New Roman」，即 `w:eastAsia=宋体` 且 `w:ascii/w:hAnsi=Times New Roman`。python-docx 的 `run.font.name = "Times New Roman"` **只会写 ascii/hAnsi，从不写 eastAsia**，中文会回退到样式默认字体。必须手动补 `w:eastAsia`。

## 3. 标准实现（必须照抄）

```python
from docx import Document
from docx.shared import Pt
from docx.oxml.ns import qn

def set_run_font(run_or_style, east='宋体', latin='Times New Roman',
                 size=Pt(12), bold=False):
    f = run_or_style.font
    f.name = latin                 # 自动写 w:ascii / w:hAnsi
    f.size = size
    f.bold = bold
    rPr = run_or_style._element.get_or_add_rPr()      # 幂等
    rFonts = rPr.get_or_add_rFonts()                  # 幂等
    rFonts.set(qn('w:eastAsia'), east)
    rFonts.set(qn('w:ascii'), latin)
    rFonts.set(qn('w:hAnsi'), latin)
    return rFonts
```

### 三个关键注意点

1. **必须用 `get_or_add_rPr()` 与 `get_or_add_rFonts()`**。常见错误写法 `run._element.rPr.rFonts.set(...)` 依赖上一行 `font.name` 恰好创建了节点，代码顺序一换就抛 `AttributeError: 'NoneType' object has no attribute 'rFonts'`；手写插入多个 `w:rFonts` 节点还会让 Word 报「文档需要修复」。
2. **`qn()` 参数必须是 `'w:eastAsia'` 这类带命名空间前缀的完整名**，不要写 `qn('eastAsia')`。
3. **样式层与 run 层双设**：同时改 `doc.styles['Normal']` / `Title` / `SubHeading`，并且**每一个写入的 run 都调用 `set_run_font()`**。表格单元格内的 run 最易漏，必须同样处理。样式优先级为 `run 直接格式 > 字符样式 > 段落样式 > 文档默认`。

字体名可用中文（`'宋体'`、`'黑体'`）或英文（`SimSun`、`SimHei`）。本 Skill 使用中文名以匹配用户要求；目标机器需已安装对应字体，否则 Word 会回退。

## 4. 首行缩进

```python
pPr = paragraph._p.get_or_add_pPr()
ind = pPr.get_or_add_ind()
ind.set(qn('w:firstLineChars'), '200')   # 百分之一字符为单位，200 = 2 字符
```

**不要用 `Pt(24)`**：`Pt(24)` 只在 12pt 正文字号下近似等于 2 字符，若字号改为 14pt 就会缩进不足。标题、作者行、小标题、图注、表注、参考文献条目不缩进。

## 5. 两条失败路径（本 Skill 存在的原因）

### 路径 A：HTML → DOCX 转换器

`workbuddy-docx` 的 `agents/references/html_rules.md` §2 规定：`font-family` 的**第一项**必须是真实中文字体名，因为转换器取第一项作为 Word 的 `w:eastAsia` 字体。**它没有提供 `w:ascii` / `w:hAnsi` 的分离入口**，因此无法做到「中文宋体 + 英文 Times New Roman」。此外该链路还有正文强制 12pt 下限、2em 缩进、块级 CSS 不继承、禁 grid/flex 等大量约束。

### 路径 B：editor_sdk

`workbuddy-local-office-edit` 的 `doc_update_text_property.font_family` schema 原文：

> 「字体名，如 'Arial'、'宋体'、'Microsoft YaHei'；**会同时应用到中、西文字体**」

即一次调用只能给中西文同一个字体名，同样无法分离。

### 路由冲突

`workbuddy-office-routing` 第 105 行要求「从零新建 DOCX 严格使用 workbuddy-docx 插件」；但 `workbuddy-docx` 第 84 行、`tdoc-orchestrator` 第 114 行、`workbuddy-office-routing` 第 128 行又都把「用户给出具体字体 / 字号值」判为编辑族并排除在生成链外。因此本 Skill 在 `SKILL.md` 第 0 节显式声明优先级：精确字体需求走自带 `build_docx.py`，跳过宿主通用路由。

## 6. 页面与段落规格

| 项 | 值 |
|---|---|
| 纸张 | A4 |
| 上下页边距 | 25 mm |
| 左右页边距 | 20 mm |
| 正文行距 | 1.5 倍 |
| 正文首行缩进 | `w:firstLineChars="200"` |
| 图片宽度 | `Inches(5.5)`，居中 |
| 表格样式 | `Table Grid`，表头加粗 |

## 7. 图内字体（与正文不同）

`make_charts.py` 用 matplotlib 生成数据图。Nature 风格绘图规范（`nature-figure__skillhub`）使用 Arial，与正文 Times New Roman 不同；本 Skill 图内中文优先用 `C:\Windows\Fonts\simsun.ttc`（宋体）、英文用 Times New Roman。若沿用 Arial，必须在图注显式声明「图中字体 Arial，为绘图规范」。R 分支在本机不可用，**禁止调用**。

## 8. 可复现性

`build_report.json` 记录 `python-docx` 版本、`branch`、字体断言结果、字数双口径、图片 / 表格数，便于论文或质核查证。本 Skill 的排版完全离线、不依赖 editor_sdk 服务或 HTML 转换器。
