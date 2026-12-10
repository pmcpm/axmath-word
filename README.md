# AxMath Word

面向 **Codex** 和 **Antigravity** 的 Word 公式技能与命令行工具。在 `.docx` 中插入、替换和编号原生 AxMath 公式，并将已有公式导出为可审阅的 LaTeX。

## 为什么做这个工具

- **生成 Word 文档时，已有的 AxMath 编辑习惯很难延续。** 常见自动化流程可以写入 LaTeX 源码、Office Math（OMML）或公式图片。需要在 AxMath 中继续双击编辑时，Word 文档里必须嵌入原生 AxMath 对象。代理可以从 TeX 后台生成新对象，也可以从公式库复用已有对象，再插入或替换指定位置的公式。
- **公式版式与行距需要契合论文规范。** 单栏正文用相对页边距定位的 Word 制表符来居中公式、靠右放置编号。章节分隔符使用 AxMath 原生红色隐藏样式（`AMEquationSection`）。行内公式默认沿用正文行距，高分式超出固定行高时会放宽行高以免裁切。
- **复制出的 TeX 有时会丢失原版式。** 例如，AxMath 可能把等号对齐的推导导出为左对齐的 `matrix` 加行首 `\=`。工具识别这种结构，将它转换为可编译的 `amsmath` 对齐环境，并保留原始导出文本供核对。

## 功能

| 命令 | 用途 |
| --- | --- |
| `list` | 列出正文中的 AxMath 公式、索引、上下文和可识别的编号。 |
| `apply` | 从 TeX 生成或复用原生 AxMath 对象，并在新副本中插入或替换公式。支持隐藏分节标记、三种编号格式、编号字体、单栏公式随页边距对齐及行内公式行距保护。 |
| `export-tex` | 导出指定或全部原生 AxMath 公式。支持 AxMath OLE 原生导出和无 AxMath 的离线重建。 |
| `extract-previews` | 提取所选公式的内嵌预览，供人工转写或复核。 |
| `normalize-tex` | 修复已经复制出来的 TeX。支持典型的等号对齐、冗余定界符以及可明确判断的操作数分组。 |

## 安装

推荐在 Windows 上使用 Python 3.10+。基础文件操作依赖 `lxml`。从 TeX 生成全新对象需要 Windows 上的 Word、AxMath 和 `pywin32`。使用 AxMath OLE 导出需要本机已注册的 AxMath 和 `pywin32`。无 AxMath 的离线重建使用 `olefile`。

~~~powershell
py -m pip install lxml
# 使用 AxMath OLE 导出时安装
py -m pip install pywin32
# 无 AxMath 的离线重建时安装
py -m pip install olefile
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
    "layout": "tabs"
  },
  "inline_spacing": "preserve",
  "hide_section_breaks": true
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

### 未安装 AxMath 时导出

~~~powershell
py $tool export-tex .\input.docx --backend offline --output .\equations.tex --report .\equations.json
py $tool extract-previews .\input.docx 4 --output-dir .\formula-previews
~~~

离线重建直接读取 AxMath 嵌入对象中的公式结构，无需 Word、AxMath、剪贴板或 OCR。它覆盖已验证的存储布局及常见结构，包括分式、根式、上下标、积分、求和和支持的矩阵布局。生成的 TeX 对应公式的数学结构，原有 LaTeX 命令、空格和字体写法可能不同。遇到未识别的记录，报告会保留公式索引和错误信息并将 `tex` 设为 `null`。可提取该条的内嵌预览供转写。已验证的结构还包括上横线、箭头、绝对值和区间括号。

### 从 TeX 直接生成全新 AxMath 公式

在 `apply` 的插入或替换操作中填写 `tex`，工具会在后台生成原生 AxMath 对象并回读核对，然后写入新的 Word 副本。已有对象仍可通过 `donor` 和 `equation` 复用。同段多个行内标记可一次处理。

~~~json
{
  "operations": [
    {"marker": "[[AX_SYMBOL]]", "kind": "inline", "tex": "G_{i}", "font_pt": 12},
    {"marker": "[[AX_EQ]]", "kind": "numbered", "tex": "\\int_{0}^{1}{x^{2}}\\,\\mathrm{d}x=\\frac{1}{3}"}
  ],
  "numbering": {"format": "section-dash", "layout": "tabs"}
}
~~~

生成发生在私有后台桌面的临时文档中。回读不一致时工具会报告对应操作并保留原文件，Agent 可修正 TeX 后重试。单栏正文修改页边距时，Word 会重新定位公式和编号。已有公式可用 `numbering.layout: tabs` 迁移到该布局。

## 仓库结构

~~~text
axmath-word/
├── README.md
├── codex/
│   └── axmath-word/
│       ├── SKILL.md
│       └── scripts/
│           ├── axmath_docx.py
│           ├── axmath_native.py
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
                    ├── axmath_native.py
                    ├── axmath_ole.py
                    └── axmath_tex.py
~~~

两个版本内置同一套 Python 脚本，可独立安装。Codex 版通过 `SKILL.md` 提供工作流，agy 版还带有插件清单和示例提示词。

## 实现方式

1. **DOCX 对象编辑与生成。** `axmath_docx.py` 直接处理 OOXML 包，复制 `Equation.AxMath` 的 OLE 嵌入数据和配套预览，重新建立文档关系。替换时保留公式所在位置及其编号域。新公式由后台 Word 和 AxMath 生成，临时对象回读通过后才能写入目标副本。
2. **编号、分节与版式。** AxMath 的 `SEQ` 域负责更新公式编号和分节，分节标记使用原生隐藏红色 `AMEquationSection` 字符样式（`<w:vanish/><w:color w:val="FF0000"/>`），并自动将独立分节段落折叠到后续正文段首或收拢空行、同时修复残余可见分节符；单栏正文中的行间公式通过相对页边距定位的制表符保持居中，编号随右页边距移动。多栏排版按栏宽计算固定制表位（`AMDisplayEquation`，默认段前 0 行、段后 0 行，可通过可选 `display_spacing` 覆写），兼容 `tabs`（及兼容旧计划的 `responsive` 别名）并可将旧版三列表格编号公式自动还原为原生制表位段落；行内公式段落默认关闭 `snapToGrid` 并按正文网格或倍数行距锁定安全 `exact` 行距，确保行距一致且不裁切高分式。
3. **对象导出。** `axmath_ole.py` 在独立的后台 Windows 桌面调用本机 AxMath 的 OLE 导出接口，短暂读取系统剪贴板。正常完成后恢复剪贴板并清理本次启动的 AxMath 进程。导出期间无需启动 Word。
4. **无 AxMath 导出。** `axmath_native.py` 读取 OLE 复合文件中的 `Contents`，检查布局后解析公式节点和子表达式，并重建 TeX。
5. **TeX 修复。** `axmath_tex.py` 按花括号层级和 TeX 环境识别换行、对齐符和矩阵。明确的推导结构可以改写为 `align*` 或 `aligned`，有歧义的结构标记在报告里，供对照原式检查。

## 使用范围

- 已有对象可以跨文档复用。全新公式可直接由 TeX 生成，执行转换的机器需要 Windows、Word 和 AxMath。
- 工具面向正文中可识别的 `Equation.AxMath` 对象。带书签的公式在重新编号或搬移编号域之前需要检查交叉引用。长公式及其编号需要在可用正文宽度内排下。
- 目前已用含行内、行间和编号公式的 DOCX 验证插入、替换、分节、编号转换及导出。用 Word 检查了左右页边距调整后的居中和靠右效果。用 `amsmath` 编译验证了等号对齐的示例。
