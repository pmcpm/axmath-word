# AxMath Word

面向 **Codex** 和 **Antigravity** 的 Word 公式技能与命令行工具。在 `.docx` 中插入、替换和编号原生 AxMath 公式，并将已有公式导出为可审阅的 LaTeX。

## 为什么做这个工具

- **生成 Word 文档时，已有的 AxMath 编辑习惯很难延续。** 常见自动化流程可以写入 LaTeX 源码、Office Math（OMML）或公式图片。需要在 AxMath 中继续双击编辑时，Word 文档里必须嵌入原生 AxMath 对象。这个工具让代理从公式库复用对象，并在指定位置插入或替换它。
- **公式编号需要跟着文档结构和版心走。** 论文里的行间公式需要居中，编号靠右。固定制表位随着页边距变化容易错位，手动输入的编号也不会随插入或分节更新。工具保留 Word 编号域，并为编号公式使用随正文宽度变化的布局。
- **复制出的 TeX 有时会丢失原版式。** 例如，AxMath 可能把等号对齐的推导导出为左对齐的 `matrix` 加行首 `\=`。工具识别这种结构，将它转换为可编译的 `amsmath` 对齐环境，并保留原始导出文本供核对。

## 功能

| 命令 | 用途 |
| --- | --- |
| `list` | 列出正文中的 AxMath 公式、索引、上下文和可识别的编号。 |
| `apply` | 在新副本中插入或替换行内、行间、带编号的公式。支持 AxMath 公式分节、三种编号格式、编号字体和自适应对齐。 |
| `export-tex` | 导出原生 AxMath 对象的 LaTeX。可导出指定索引或全文，JSON 报告包含原始 TeX、修复结果、告警和 Word 编号。 |
| `normalize-tex` | 修复已经复制出来的 TeX。支持典型的等号对齐、冗余定界符以及可明确判断的操作数分组。 |

## 安装

推荐在 Windows 上使用 Python 3.10+。基础文件操作依赖 `lxml`。原生对象导出还需要本机安装并注册 AxMath，以及 `pywin32`。

~~~powershell
py -m pip install lxml
# 需要 export-tex 时再安装
py -m pip install pywin32
~~~

### Codex

从本仓库根目录将技能文件夹复制到用户级技能目录。只想在一个项目使用时，可放到那个项目的 `.agents/skills/`。在 Codex 中用 `$axmath-word` 调用技能。 [Codex 技能文档](https://learn.chatgpt.com/docs/build-skills)

~~~powershell
$skillsDir = Join-Path $env:USERPROFILE '.agents\skills'
New-Item -ItemType Directory -Force -Path $skillsDir | Out-Null
Copy-Item -LiteralPath '.\codex\axmath-word' -Destination $skillsDir -Recurse
~~~

### Antigravity

从本仓库根目录安装本地插件。安装后可在插件管理中查看 `AxMath Word`，或在对话中使用 `/axmath-word`。 [Antigravity 插件文档](https://antigravity.google/docs/plugins/)

~~~powershell
$pluginDir = (Resolve-Path -LiteralPath '.\agy\axmath-word').Path
agy plugin install $pluginDir
agy plugin list
~~~

## 快速使用

以下命令在本仓库根目录运行。使用 agy 版时，将 `$tool` 指向 `agy/axmath-word/skills/axmath-word/scripts/axmath_docx.py`。

~~~powershell
$tool = '.\codex\axmath-word\scripts\axmath_docx.py'
py $tool list .\input.docx
py $tool list .\formula-bank.docx
py $tool apply .\input.docx --plan .\plan.json --output .\output.docx
~~~

下面的 `plan.json` 在 `[[AX_SECTION]]` 处插入 AxMath 分节标记，把公式库的第 2 条公式复制到 `[[AX_EQ]]`。把两个标记各放在一个独立的正文段落。`donor` 的相对路径以计划文件所在目录为准。公式索引从 1 开始。

~~~json
{
  "operations": [
    {"section_break": "[[AX_SECTION]]"},
    {"marker": "[[AX_EQ]]", "kind": "numbered", "donor": "formula-bank.docx", "equation": 2}
  ],
  "numbering": {
    "format": "section-dot",
    "font": "Times New Roman",
    "layout": "responsive"
  }
}
~~~

编号格式可选 `section-dot`（`(3.1)`）、`section-dash`（`(3-1)`）或 `continuous`（`(1)`、`(2)`、`(3)`）。将插入操作的 `kind` 改为 `inline` 或 `display`，可插入行内公式或无编号行间公式。替换原文档的第 3 条 AxMath 公式时，使用 `{"replace": 3, "donor": "formula-bank.docx", "equation": 2}`。

导出第 2、4 条公式时，在输入文件后给出索引。省略索引即可导出全部已识别对象。

~~~powershell
py $tool export-tex .\input.docx 2 4 --output .\equations.tex --report .\equations.json
py $tool normalize-tex .\pasted.tex --kind display --output .\cleaned.tex
~~~

例如，等号对齐的推导可以清理为下面的 LaTeX。`align*` 直接作为行间环境使用。 [amsmath 用户指南](https://tug.ctan.org/info/amslatex/english/amsldoc.pdf)

~~~latex
\begin{align*}
(a+b)^2 &= (a+b)(a+b) \\
        &= a^2+2ab+b^2
\end{align*}
~~~

## 仓库结构

~~~text
axmath-word/
├── README.md
├── codex/
│   └── axmath-word/
│       ├── SKILL.md
│       └── scripts/
│           ├── axmath_docx.py
│           ├── axmath_ole.py
│           └── axmath_tex.py
└── agy/
    └── axmath-word/
        ├── plugin.json
        └── skills/
            └── axmath-word/
                ├── SKILL.md
                └── scripts/
                    ├── axmath_docx.py
                    ├── axmath_ole.py
                    └── axmath_tex.py
~~~

两个版本内置同一套 Python 脚本，可独立安装。Codex 版通过 `SKILL.md` 提供工作流，agy 版还带有插件清单和示例提示词。

## 实现方式

1. **DOCX 对象编辑。** `axmath_docx.py` 直接处理 OOXML 包，复制 `Equation.AxMath` 的 OLE 嵌入数据和配套预览，重新建立文档关系。替换时保留公式所在位置及其编号域。
2. **编号与版式。** AxMath 的 `SEQ` 域负责更新公式编号和分节，自适应版式使用横跨正文区的无边框表格。两侧列等宽，公式在中间列居中，编号贴右侧列的右边界。
3. **对象导出。** `axmath_ole.py` 在独立的后台 Windows 桌面调用本机 AxMath 的 OLE 导出接口，短暂读取系统剪贴板。正常完成后恢复剪贴板并清理本次启动的 AxMath 进程。导出期间无需启动 Word。
4. **TeX 修复。** `axmath_tex.py` 按花括号层级和 TeX 环境识别换行、对齐符和矩阵。明确的推导结构可以改写为 `align*` 或 `aligned`，有歧义的结构标记在报告里，供对照原式检查。

## 使用范围

- 插入新公式时需要已有的 AxMath 公式作为来源。可在 Word 中用 AxMath 建立一个公式库，再跨文档复用。
- 工具面向正文中可识别的 `Equation.AxMath` 对象。带书签的公式在重新编号或搬移编号域之前需要检查交叉引用。自适应布局仍受正文宽度约束，长公式须能放入中间列。
- 目前已用含行内、行间和编号公式的 DOCX 验证插入、替换、分节、编号转换及导出。用 Word 检查了左右页边距调整后的居中和靠右效果。用 `amsmath` 编译验证了等号对齐的示例。
