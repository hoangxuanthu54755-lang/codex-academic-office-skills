# Codex Academic Office Skills

这个仓库分享两个可复用的 Codex skills，用于在本地 Microsoft Office 软件中制作中文学术图表和汇报材料。

- `visio-mechanism-diagram-zh`：用 Microsoft Visio 明着绘制中文机制图、技术路线图、研究框架图。
- `pptx-visible-academic-deck-zh`：用 Microsoft PowerPoint 明着制作中文学术 PPT，支持模板复用、逐页可见编辑、备注演讲稿、公式变量 LaTeX PNG、PDF 图表抽取。

## 适用场景

### Visio 机制图

适合让 Codex 在本地 Visio 中直接打开窗口绘图，用户可以看到编辑过程。默认强调：

- 三列正交机制图布局；
- 框线、箭头、跨列对齐和留白控制；
- 避免重叠、斜箭头、样式不一致、分页虚线残留；
- 自动发现本机 `VISIO.EXE` 和 Visio COM 能力。

### PowerPoint 学术 PPT

适合让 Codex 在本地 PowerPoint 中直接逐页制作 PPT，用户可以看到切页和编辑过程。默认强调：

- 用户指定模板时按模板风格制作；
- 用户未指定模板时使用内置中文学术汇报风格；
- 每页写入演讲者备注；
- 遇到数学变量、英文变量、下标、帽子、`\ln`、箭头组合时，优先用 LaTeX 渲染为 PNG 公式资产；
- PDF 论文输入时，可先高清渲染 PDF 页面，再裁剪图表插入 PPT；
- 自动发现本机 `POWERPNT.EXE` 和 PowerPoint COM 能力。

## 下载方式

打开仓库页面：

```text
https://github.com/hoangxuanthu54755-lang/codex-academic-office-skills
```

任选一种方式下载：

1. 点 GitHub 页面右上方绿色 `Code` 按钮，选择 `Download ZIP`，下载后解压。
2. 或使用 Git：

```bash
git clone https://github.com/hoangxuanthu54755-lang/codex-academic-office-skills.git
```

## 安装方式

把需要的 skill 文件夹复制到自己的 Codex skills 目录。

Windows 默认位置通常是：

```text
C:\Users\你的用户名\.codex\skills\
```

复制后目录结构应类似：

```text
C:\Users\你的用户名\.codex\skills\visio-mechanism-diagram-zh
C:\Users\你的用户名\.codex\skills\pptx-visible-academic-deck-zh
```

每个 skill 文件夹必须整体复制，不能只复制 `SKILL.md`。例如 PPT skill 至少应包含：

```text
pptx-visible-academic-deck-zh\
  SKILL.md
  agents\openai.yaml
  scripts\discover_powerpoint.py
  scripts\extract_pdf_assets.py
```

Visio skill 至少应包含：

```text
visio-mechanism-diagram-zh\
  SKILL.md
  agents\openai.yaml
  scripts\discover_visio.py
```

## 使用示例

### 让 Codex 用 Visio 画机制图

可以这样说：

```text
请使用 visio-mechanism-diagram-zh skill，打开本地 Visio，明着帮我画一个竖版机制图。
主题是……
要求：三列布局，箭头正交，不要重叠，导出 vsdx 和 png。
```

### 让 Codex 用 PowerPoint 做 PPT

如果有模板：

```text
请使用 pptx-visible-academic-deck-zh skill，打开 PowerPoint 明着制作 PPT。
模板路径是：D:\template\forum_template.pptx
论文路径是：D:\paper\paper.pdf
请按模板风格制作 12 页中文学术汇报，并写入每页演讲者备注。
```

如果没有模板：

```text
请使用 pptx-visible-academic-deck-zh skill，打开 PowerPoint 明着制作 PPT。
我没有指定模板，请使用默认中文学术汇报风格。
材料路径是：D:\paper\paper.pdf
请制作 10 页中文汇报，公式变量用 LaTeX PNG，PDF 里的关键图表需要裁剪后插入。
```

## 环境要求

Visio skill：

- Windows；
- Microsoft Visio；
- Python；
- 可用的 Visio COM 自动化环境。

PPT skill：

- Windows；
- Microsoft PowerPoint；
- Python；
- 可用的 PowerPoint COM 自动化环境；
- 如果需要 PDF 图表抽取，建议安装 Python 包 `PyMuPDF` 和 `Pillow`；
- 如果需要 LaTeX 公式 PNG，建议安装可用的 LaTeX/XeLaTeX 和 Poppler 工具。

两个 skill 都包含环境发现脚本，会优先查找用户电脑里的 Office 安装位置，不硬编码某一台电脑的路径。

## 注意事项

- 这两个 skill 是给 Codex 使用的工作流说明和辅助脚本，不是单独双击运行的软件。
- 用户要求“明着操作”时，Codex 应打开 Visio 或 PowerPoint 窗口，并让用户看到编辑过程。
- 分享或二次发布时，请保留完整文件夹结构。
- 不要把 `__pycache__`、`*.pyc`、`*.uploading.cfg`、`.env` 等临时或隐私文件提交进来。
