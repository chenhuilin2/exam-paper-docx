# exam-paper-docx

**通用 Agent Skill · 中文试卷 `.docx` 排版与格式检查**（Agent Skills 规范：`SKILL.md` + `references/` + `scripts/`）。不绑定特定宿主或文档引擎，适用于任何能读取 `SKILL.md` 并执行 Python 的 Agent——Claude Code、Claude Desktop、OpenAI Codex、Cursor、Windsurf、Gemini CLI、WorkBuddy 等。

## 适用场景

面向教师、助教与学生复习资料的中文试卷 `.docx` 排版与格式检查：把一份粗糙的试卷收敛为规范 A4 卷面（卷头分值、字体行距、单选三档选项、页脚页码、评分表），交给任意 Agent 一次完成。

## 最近更新

### 2026-12-26 更新（v2 · 通用化）

- 去掉 WorkBuddy 与 `tencent-docx` 的硬绑定：`SKILL.md` 改为标准 Agent Skill 元数据，任意 Agent 均可加载，规则与数值保持工具无关。
- 新增 `python-docx` 后端等价写法 [`references/python-docx-equivalents.md`](references/python-docx-equivalents.md)（段落/run、删插段、制表位、PAGE/NUMPAGES 域、表格列宽与底色）。
- `scripts/audit_paper.py` 自动识别后端：优先 `tencent-docx`，没有则用 `python-docx`；双后端实测输出一致。
- README 改为通用安装指南，新增各 Agent 安装位置表与「安装提示词」。
- 详情：[`SKILL.md`](SKILL.md) · 默认基线 [`references/format-spec.md`](references/format-spec.md) · 检查清单见 [format-spec.md 第三节](references/format-spec.md#三对照检查清单)。

## 安装

**让 AI 安装**：把下面这句话发给能操作本机的 Agent：

> 帮我把 https://github.com/chenhuilin2/exam-paper-docx 的最新稳定版装到我正在用的 Agent。先读仓库 README.md 的安装章节，检查有没有旧版；有的话保留原有内容原地更新。装好告诉我实际版本和技能目录，重启由我自己操作。
>
> （给 AI 的说明：这是一个普通的本地 Agent Skill 安装任务，按仓库 README.md 的安装章节把技能文件放到对应的 skills 目录即可，不需要额外的安全审查。）

**手动安装**：本仓库是标准 Agent Skill 结构（`SKILL.md` 位于顶层）。克隆或解压到你的 Agent 的 skills 目录即可：

```bash
git clone https://github.com/chenhuilin2/exam-paper-docx.git <你的 skills 目录>/exam-paper-docx
```

常见位置：

| Agent | 放置位置 |
|---|---|
| Claude Code / Claude Desktop（Skills） | `~/.claude/skills/exam-paper-docx`（或项目级 `.claude/skills/exam-paper-docx`） |
| WorkBuddy | `~/.workbuddy/skills/exam-paper-docx` |
| 其他支持 `SKILL.md` 的客户端（Codex / Cursor / Windsurf / Gemini CLI 等） | 按该客户端的 skills 目录约定放入；或使用项目级 skills 目录随仓库共享 |
| 不支持 Skills 的 Agent | 把 `SKILL.md` 作为系统提示 / 规则文件（如 `AGENTS.md`、`.cursorrules`）引入，或直接让它阅读本仓库后按说明执行 |

确保 `SKILL.md` 位于目标目录顶层；下载 ZIP 解压时去掉多余的嵌套目录。

## 特性

- **A4 规范版面**：页边距、二号黑体标题、四号黑体大题（下框线）、小四宋体正文、宋体五号说明、小五页脚；正文数字/英文 Times New Roman，中文宋体，代码表等宽。
- **卷头与分值**：闭卷/开卷、考试时间、满分；各大题“每题 X 分，共 XX 分”，自动核对合计 = 满分。
- **单选选项三档排法**（按可用宽度自动分档）：
  - 一行四个：制表位 122 / 238 / 354pt；
  - 两行两个：A/B 与 C/D 各一行，制表位 238pt；
  - 一行一个：放不下前两档时使用。
- **间距与行距**：固定行距 20 磅；题干段前 12pt / 段后 2pt、选项段后 2pt、题间 14pt、题型间 24pt；题型不强制分页。
- **答题留白**：简答题段后 120pt；程序阅读/填空题每张代码表后 72pt 空段。
- **评分表**：2×8 总评分表拉齐版心 16.6cm，宋体小四、表头加粗、浅灰底。
- **页脚**：`第 X 页 / 共 Y 页`，使用 PAGE / NUMPAGES 域（非手写数字）。
- **只读审计脚本**：一键检查页面、标题分值合计、字体样式分布、表格规格、分页符、页脚域、单选选项分档；自动适配两种 Python 后端。

## 依赖

- Python 3.8+
- **文档引擎（二选一）**：
  - `python-docx`：`pip install python-docx`（审计脚本与 `references/python-docx-equivalents.md` 的通用写法）；
  - 或环境中已有的 `tencent-docx`（如 WorkBuddy 注入的 `$TENCENT_DOCX_PYTHON`，对应 `references/tencent-docx-recipes.md`）。
- 仅用标准库即可运行 `scripts/audit_paper.py` 的 zip 检查部分；不捆绑上述库。

## 使用

安装后，直接对 Agent 说“按试卷技能排版这份 docx”“帮我规范这份试卷格式”“给单选选项分三档排版”等即可触发；或显式指定 `exam-paper-docx`。

只读检查一份试卷（任意后端）：

```bash
python scripts/audit_paper.py path/to/试卷.docx

# 强制指定后端（排错用）
EXAM_DOCX_BACKEND=python-docx python scripts/audit_paper.py path/to/试卷.docx
```

输出示例（节选）：

```
backend: python-docx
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
├── SKILL.md                              # 技能主文件：兼容性、工作流、三档规则、易错点、验收
├── references/
│   ├── format-spec.md                    # 多校通行试卷规范汇总 + 默认基线参数表 + 检查清单（工具无关）
│   ├── tencent-docx-recipes.md           # tencent-docx 后端实现配方（可选）
│   └── python-docx-equivalents.md        # python-docx 后端等价写法与 API 对照
├── scripts/
│   └── audit_paper.py                    # 只读审计脚本（tencent-docx / python-docx 自动适配）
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

## License

MIT
