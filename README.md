# docfmt · 论文格式检查与一键修正

给 Word 文档做**格式体检**和**一键修正**：页边距、正文字体字号、行距、首行缩进、
标题层级、页码，逐条给出「当前值 → 应该是什么」，并给出位置（第几段、哪句话）。

不碰内容，不碰学术诚信——只改排版。

## 三条命令

```powershell
# 1) 只体检，不改文件
python docfmt.py check 论文.docx

# 2) 一键修正，另存为「论文-已修正.docx」
python docfmt.py fix 论文.docx --preset 毕业论文

# 3) 修正 + 补页码 + 统一表格 + 图片收进版心
python docfmt.py fix 论文.docx --preset 毕业论文 --page-number --tables --images
```

修完会自动复查一遍，直接告诉你「剩余 0 处需改」还是「还剩 3 处」。

## 输出长什么样

```
预设：毕业论文
段落统计：一级标题 4 · 二级 3 · 三级 0 · 正文 14 · 封面 9（跳过）

发现 25 处问题（25 处需改）：

  ✗ 页面设置 · 上边距：当前 1.50 cm → 应为 2.54 cm
  ✗ 第32段「一、苦难不是标签...」 · 字号：当前 14.0pt → 应为 16pt
  ✗ 第33段「1840年6月...」 · 行距：当前 固定 22.0pt → 应为 1.5 倍
```

`✓` 是必须改的，`·` 是建议（比如没显式设置但继承正确）。

## 内置预设

| 预设 | 正文 | 行距 | 页边距（上/下/左/右） |
|---|---|---|---|
| `毕业论文` | 12pt 宋体 | 固定 22pt | 2.54 / 2.54 / 3.17 / 2.54 |
| `课程论文` | 12pt 宋体 | 1.5 倍 | 2.54 / 2.54 / 2.8 / 2.6 |
| `实验报告` | 12pt 宋体 | 1.25 倍 | 2.54 / 2.54 / 3.0 / 2.54 |

`python docfmt.py presets` 可以随时看。

## 换成你们学校的规范

打开 `presets.json`，加一段自己的：

```json
"我们学校": {
  "page": { "top": 2.5, "bottom": 2.5, "left": 3.0, "right": 2.5 },
  "body": { "size": 12, "eastAsia": "宋体", "ascii": "Times New Roman",
            "lineSpacing": 20, "lineSpacingMode": "exact",
            "firstLineIndentChars": 2, "align": "justify" },
  "h1": { "size": 16, "eastAsia": "黑体", "bold": true, "align": "center" },
  "h2": { "size": 14, "eastAsia": "黑体", "bold": true, "align": "left" },
  "pageNumber": { "position": "footer", "align": "center", "size": 10.5 }
}
```

- `lineSpacingMode`：`exact` = 固定值（写磅数），`multiple` = 倍数（写 1.5）
- `firstLineIndentChars`：首行缩进的字符数（中文论文一般 2）

然后 `python docfmt.py check 论文.docx --preset 我们学校`。

## 能做什么 / 不能做什么

| ✅ 会做 | ❌ 不做 |
|---|---|
| 页边距、页眉页脚距离 | 不会自动生成目录（需要在 Word 里按 F9 更新域） |
| 表格内文字的字号/字体（`--tables`） | 不改表格边框、列宽、合并方式 |
| 图片超宽收进版心、所在段落居中（`--images`） | 不放大图片、不改文字环绕方式 |
| 正文字体、字号、行距、首行缩进 | 不改内容、不代写 |
| 一级/二级/三级标题的字体字号对齐 | 不改图片的环绕/浮于文字上方这类版式 |
| 页脚页码（可选） | 不处理参考文献的引文格式（GB/T 7714 另说） |
| 跨段落一致性问题 | 不修复内容错位、错别字 |

## 环境

```powershell
pip install python-docx
```

只用 `python-docx`，没有别的依赖。

## 给别人用之前

1. **先跑 `check` 看它认得对不对**——`段落统计` 那一行如果「正文」数量明显不对，
   说明标题识别规则要调（看 `classify()` 里的 `H1_PAT` / `H2_PAT`）
2. **永远先备份**：`fix` 默认另存新文件，但客户给你的原始文件别动
3. **别承诺"包过"**：你的工具只能保证它检查过的项，学校还可能查内容规范