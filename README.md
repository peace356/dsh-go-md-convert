# md 转档 · dsh-go 插件

把 dsh-go 工作区里的 Markdown 转成排版好的 **PDF / Word**，并直接在 App 里预览。全程在本机完成，不联网，也不调用模型。

> A local [dsh-go](https://github.com/ccch1mneyyy/dsh-go) plugin that converts Markdown files into nicely styled PDF and DOCX documents, with in-app previews. No network, no model calls.

![示例输出](docs/preview.png)

## 功能

- 列出工作区根目录的 `.md` 文件，选择单个文件或全部转换
- 输出格式可选：仅 PDF、仅 Word、PDF + Word
- PDF：A4、中文排版、标题层级、表格、引用、列表、代码块、页码
- Word：标题层级、表格、列表、代码块、页脚页码
- 预览：PDF 逐页渲染成图片；Word 抽取文字预览
- 复制 md 路径、把转换结果交付到对话后分享

## 安装

先在 dsh-go 里执行（需要 Python 3）：

```sh
python3 -m pip install python-docx reportlab pymupdf
```

然后把仓库放到 dsh-go 的插件目录并注册：

```sh
git clone https://github.com/peace356/dsh-go-md-convert.git \
  "$DSH_HOME/dsh-go/plugins/dsh-go-md-convert"
dsh plugin --profile web add "$DSH_HOME/dsh-go/plugins/dsh-go-md-convert"
```

装好后重启 dsh-go 引擎即可在 App 里看到入口。

## 使用

1. 在对话详情页的 **「插件」** 页签或 **「全部功能」** 里打开 **md 转 PDF/Word**。
2. 选一个 `.md` 文件（只列出工作区根目录，不递归子目录）。
3. 选输出格式，点 **转换所选** 或 **全部转换**。
4. 点 **查看所选**：
   - PDF 会逐页渲染成图，可上一页 / 下一页；
   - Word 会显示抽取的文字（复杂排版请用电脑 Word 打开）。
5. 点 **复制链接** 可以复制该 md 的路径；在预览页点 **分享 → 交付到对话**，发送后点文件卡片即可分享。

## 支持的 Markdown

支持：标题（`#`）、段落、`**加粗**`、无序 / 有序列表、表格、引用（`>`）、围栏代码块（```）、分隔线（`---`）。

暂不支持：图片、内联链接的渲染（会按原文显示）、HTML、数学公式、嵌套列表、脚注。

## 依赖

| 用途 | 依赖 |
| --- | --- |
| Word 输出 | `python-docx` |
| PDF 输出 | `reportlab` |
| PDF 预览 | `PyMuPDF`（`pymupdf`） |
| 中文字体 | 优先找系统里的文泉驿 / DroidSansFallback；找不到时 PDF 回退到 reportlab 自带的 `STSong-Light` |

PDF 预览图会写进插件的 `assets/` 目录（已加进 `.gitignore`），不会提交到仓库。

## 隐私

转换完全在本机进行：插件不联网、不上传文档、不调用任何模型 API。

## 目录结构

```
.
├── package.json        # dsh-go 插件清单
├── cordis.patch.yml    # 插件注册
├── lib/index.js        # 面板、动作、预览
├── convert_docs.py     # Markdown → DOCX / PDF
├── preview.py          # PDF 页面渲染 / DOCX 文本提取
├── examples/demo.md    # 示例文档
└── docs/preview.png    # 示例输出截图
```

## 许可

[MIT](LICENSE)
