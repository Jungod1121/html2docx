# html2docx — 学术 HTML 报告转标准 DOCX 课程/论文文档

将含 LaTeX 公式、图片、表格的学术 HTML 报告转换为符合中国高校规范的 Word 文档。

## 触发条件

当用户需要将以下内容转为 DOCX 时调用：
- HTML 格式的课程大作业/实验报告
- 含 LaTeX 数学公式的学术网页
- 需要保持章节结构 + 公式可编辑的文档

关键词：`HTML转docx`、`报告导出`、`课程大作业`、`公式转Word`

## 核心能力

| 能力 | 方案 |
|------|------|
| 章节标题 | HTML `<h2>/<h3>/<h4>` → Word Heading 1/2/3 样式（导航窗格可识别） |
| LaTeX 公式 | `\(...\)` / `\[...\]` → latex2mathml → 自研 mml2omml → Word 原生 OMML |
| 封面 | 自制表格对齐封面，含课程名称/编号/姓名/学号等信息 |
| 表格 | HTML `<table>` → Word 表格，表头深蓝底白字 |
| 图片 | `<img>` → Word 内联图片 |
| 页码 | 目录罗马数字 + 正文阿拉伯数字，分节独立 |
| 列表/提示框 | `<ul>/<ol>` → 缩进段落；`div.note/info` → 提示框 |

## 格式规范（中国高校通用）

```
论文题目：黑体三号(16pt)加粗，居中，段前段后留白
一级标题：黑体三号(16pt)加粗，左对齐，段前段后间距  → Word Heading 1
二级标题：黑体四号(14pt)加粗，左对齐               → Word Heading 2
三级标题：黑体小四(12pt)加粗，左对齐               → Word Heading 3
正文内容：宋体小四(12pt)，1.5倍行距，首行缩进2字符
表格内容：宋体小五(9pt)，表头黑体加粗深蓝底
参考文献：标题黑体三号加粗，内容宋体小五，1.5倍行距
页码：目录罗马数字，正文阿拉伯数字，页脚居中
```

**重要约束**：文档始终使用默认黑色字体，不设彩色文字（表头深蓝底白字属于表格样式，不属于文字颜色）。

## 工作流

### 1. 确认输入
- 用户是否已有 HTML 文件？
- 需要哪些封面信息（姓名、学号、班级、专业、日期）？
- HTML 中公式用 `\(...\)` / `\[...\]` 定界符？（standard MathJax）

### 2. 复制脚本到工作目录
将技能目录下的 `generate_docx.py` 和 `mml2omml.py` 复制到 HTML 所在目录：
```bash
cp /Users/jungod/.claude/skills/html2docx/generate_docx.py <目标目录>/
cp /Users/jungod/.claude/skills/html2docx/mml2omml.py <目标目录>/
```

### 3. 配置参数
编辑 `generate_docx.py` 顶部的路径和封面信息：
```python
HTML_PATH   = Path("<html文件路径>")
OUTPUT_PATH  = Path("<输出docx路径>")
FIGURES_DIR  = Path("<图片目录>")

# 封面信息（在 _build_cover_page 函数中）
info_items = [
    ("姓　　名", "XXX"),
    ("学　　号", "XXXXXXXXXX"),
    ("班　　级", "XXXXXXXX"),
    ...
]
```

### 4. 运行生成
```bash
python3 generate_docx.py
```

### 5. 验证
- 在 WPS/Word 中打开，Ctrl+A → F9 刷新页码
- 检查导航窗格章节结构
- 右键目录 → 更新域 → 更新整个目录
- 双击任意公式确认可编辑
- 检查封面表格对齐

## 依赖

```bash
pip3 install python-docx beautifulsoup4 lxml latex2mathml pillow numpy
```

## 公式转换原理

```
HTML中LaTeX \(...\) \[...\]
    ↓ latex2mathml.convert()
      MathML (含 bmatrix/frac/sqrt/int/subsup 等)
    ↓ mml2omml.py（自研转换器，2026-06 版 8 项排版修复）
      OMML XML（Word原生公式格式）
    ↓ 直接插入 w:p 段落
      Word/WPS 中可双击编辑的公式
```

### mml2omml 支持的 LaTeX 结构

- 上下标：`x^2`, `a_i`, `\phi_{\mathrm{cmd}}`
- 分式：`\frac{}{}`（显式 fPr + type=bar）
- 根号：`\sqrt{}`
- 积分：`\int`（有上下限时用 `\int_a^b`）
- 矩阵：`\begin{bmatrix}...\end{bmatrix}`（列居中 + 括号 auto-grow）
- 重音符号：`\dot{}`, `\ddot{}`, `\hat{}`, `\tilde{}`, `\vec{}`, `\bar{}`
- 希腊字母/运算符：全量支持
- 字体命令：`\mathbf`, `\mathrm`, `\mathsf`, `\boldsymbol` → OMML sty/nor
- underbrace：`\underbrace{}_{}` → limLow
- 通用括号：`\left(...\right)` 自适应高度
- 三角函数名 upright 渲染：`\sin`, `\cos`, `\tan`, `\arctan`, `\arcsin` 全部

### 2026-06 OMML 排版修复清单

| 修复 | 缺陷 | 方案 |
|------|------|------|
| 三角函数 upright | `\sin` 显示为斜体 *sin* | `mi` handler 检测函数名 → `<m:nor/>` |
| 重音符号 | `\dot{}`, `\tilde{}` 丢失 | `mover` handler 按字符内容判重音（不依赖缺失的 `accent` 属性） |
| 粗体/无衬线 | `\mathbf{v}` 不粗 | Unicode 数学字母 → ASCII + `<m:sty m:val="b"/>` |
| 矩阵对齐 | 列偏斜、括号不匹配高度 | `mcJc=center` + `baseJc` + `<m:d>` + `<m:grow/>` |
| 分式间距 | 分数拥挤 | 显式 `fPr` + `type=bar` + `ctrlPr` |
| 定界符 | `\left(...\right)` 括号不缩放 | `mrow` 通用括号检测 + `grow` |

### 已知限制

- `\begin{array}` 会被降级处理
- `\overbrace` 支持有限
- 极其复杂的嵌套结构可能回退为纯文本
- `\operatorname{diag}` 等自定义函数名需手动加 `\mathrm` 前缀

## 常见问题

### 公式显示异常
- 检查 latex2mathml 是否正确安装：`python3 -c "from latex2mathml.converter import convert; print(convert(r'\alpha'))"`
- 复杂公式可先在 HTML 中简化为 mathtext 兼容形式
- 查看终端输出的 `[WARN]` 定位失败公式
- 三角函数应显示为直立（非斜体），重音符号应在字符上方——如不是，说明 mml2omml.py 版本过旧，需从技能目录重新复制

### 标题不在导航窗格显示
- 确认使用了 `doc.add_heading(text, level=N)` 而非手动 mkp()
- Heading 1/2/3 样式需在 `_configure_heading_styles` 中配置

### 封面不对齐
- 封面使用无边框表格：左列右对齐 + 右列左对齐
- 行列需逐个设置 `tcBorders w:val="none"`

### 页码不显示 / 目录不更新
- Word 中按 Ctrl+A → F9 刷新域代码
- 目录：右键目录区域 → 更新域 → 更新整个目录
- 确认分节符正确：目录节和正文节独立
- 目录节 footer：`PAGE \* ROMAN`
- 正文节 footer：`PAGE`

## 文件结构

```
html2docx/
├── CLAUDE.md          # 本文件，技能说明
├── generate_docx.py   # 主生成脚本（可参数化复用）
└── mml2omml.py        # MathML→OMML 转换引擎（2026-06 版，8项修复）
```
