# exam-paper-docx

中文试卷 `.docx` 排版技能（WorkBuddy Skill）。把考试 / 复习试卷收敛为规范 A4 卷面：卷头与分值、六大题标题、正文字体字号与固定行距、单选选项三档排法、页脚自动页码、评分表、程序题代码框与答题留白，并在改后做结构化回读验收。

## 特性

- **A4 规范版面**：页边距、二号黑体标题、四号黑体大题（下框线）、小四宋体正文、宋体五号说明、小五页脚；正文数字/英文 Times New Roman，中文宋体，代码表等宽。
- **卷头与分值**：闭卷/开卷、考试时间、满分；各大题“每题 X 分，共 XX 分”，自动核对合计 = 满分。
- **单选选项三档排法**（按可用宽度自动分档）：
  - 一行四个：制表位 122 / 238 / 354pt；
  - 两行两个：A/B 与 C/D 各一行，制表位 238pt；
  - 一行一个：放不下前两档时使用。
- **间距与行距**：固定行距 20 磅；题干段前 12pt / 段后 2pt、选项段后 2pt、题间 14pt、题型间 24pt；题型不强制造分页。
- **答题留白**：简答题段后 120pt；程序阅读/填空题每张代码表后 72pt 空段。
- **评分表**：2×8 总评分表拉齐版心 16.6cm，宋体小四、表头加粗、浅灰底。
- **页脚**：`第 X 页 / 共 Y 页`，使用 PAGE / NUMPAGES 域（非手写数字）。
- **只读审计脚本**：一键检查页面、标题分值合计、字体样式分布、表格规格、分页符、页脚域、单选选项分档。

## 安装

将本仓库放到 WorkBuddy 的用户技能目录：

```bash
# Windows (Git Bash)
git clone https://github.com/chenhuilin2/exam-paper-docx.git \
  ~/.workbuddy/skills/exam-paper-docx

# macOS / Linux
git clone https://github.com/chenhuilin2/exam-paper-docx.git \
  ~/.workbuddy/skills/exam-paper-docx
```

或下载 ZIP 解压到 `~/.workbuddy/skills/exam-paper-docx/`（保证 `SKILL.md` 位于该目录顶层）。

## 使用

安装后，在 WorkBuddy 里说“按试卷技能排版这份 docx”“帮我规范这份试卷格式”“给单选选项分三档排版”等即可自动触发；也可以显式指定 `exam-paper-docx`。

技能内的前置约定：本地 Word 文档先经 `workbuddy-office-routing` → `workbuddy-docx`，通过 **tencent-docx** 通道编辑（环境变量 `$TENCENT_DOCX_PYTHON` 指向已装 `tencent_docx` 的 Python），支持 `.docx/.doc/.wps`。

只读检查一份试卷：

```bash
"$TENCENT_DOCX_PYTHON" scripts/audit_paper.py path/to/试卷.docx
```

输出示例（节选）：

```
21.0 x 29.7 cm; margins L/R/T/B = 2.2 / 2.2 / 2.2 / 2.0 cm; text width = 470.6 pt
Headings:
  - 一、单项选择题（共 20 题，每题 2 分，共 40 分） | breakBefore=None before=304800 after=50800
Score total parsed from headings: 100
pageBreakBefore: 0 | br-page: 0
footer PAGE: True | NUMPAGES: True
== SINGLE CHOICE ==
questions: 20; tiers: {'4-per-line': 16, '2-per-line': 4}
```

## 目录结构

```
exam-paper-docx/
├── SKILL.md                          # 技能主文件：工作流、三档规则、易错点、验收
├── references/
│   ├── format-spec.md                # 多校通行试卷规范汇总 + 默认基线参数表 + 检查清单
│   └── tencent-docx-recipes.md       # 可复制的 tencent-docx 实现片段（9 组）
├── scripts/
│   └── audit_paper.py                # 只读审计脚本
└── LICENSE
```

## 默认基线（节选）

| 元素 | 参数 |
|---|---|
| 页面 | A4 21×29.7cm；页边距 上 2.2 / 下 2.0 / 左 2.2 / 右 2.2cm（版心 470.6pt = 16.6cm） |
| 主标题 | 黑体 22pt（二号）加粗居中；副标题宋体 12pt 居中 |
| 大题 | Heading 1：黑体 14pt（四号）加粗、下框线 0.75pt，段前 24pt / 段后 4pt，无段前分页 |
| 题型说明 | 宋体五号 10.5pt 黑色，段后 4pt |
| 题干 | 宋体小四 12pt（编号加粗），段前 12pt / 段后 2pt，固定行距 20pt |
| 选项 | 宋体 12pt，左缩进 24pt（2 字符），段前 0 / 段后 2pt，制表位对齐 |
| 程序题代码表 | 1×1、宽 16.6cm、0.5pt 边框、F5F5F5 底纹、等宽字体；表后留 72pt 空段 |
| 页脚 | 宋体小五 9pt 黑色居中，`第 X 页 / 共 Y 页`，PAGE + NUMPAGES 域 |
| 默认卷头 | 闭卷、90 分钟、满分 100（未指定时采用并明确说明） |

详见 `references/format-spec.md`。

## 依赖

- WorkBuddy（支持 Skills）及内置 `workbuddy-office-routing` / `workbuddy-docx` 路由；
- `tencent-docx`（由 WorkBuddy 宿主注入 `TENCENT_DOCX_PYTHON`，本仓库不捆绑该库）。

## License

MIT
