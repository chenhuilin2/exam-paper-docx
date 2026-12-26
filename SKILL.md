---
name: exam-paper-docx
description: 排版、修订与规范检查中文 .docx 试卷（A4 规范卷面），通用 Agent Skill，不绑定特定宿主或文档引擎。适用于“试卷排版 / 规范试卷格式 / 补选项 / 调整选项排法 / 统一字体字号行距 / 卷头分值 / 页脚页码 / 评分表 / 题型改名 / 试卷格式检查”等请求（exam paper formatting, test paper layout, docx 试卷）。只处理版式与卷面结构，不负责出题内容创作。
license: MIT
---

# 试卷 .docx 排版技能（exam-paper-docx）

## 作用

把一份中文考试/复习试卷的 `.docx` 收敛为规范卷面：A4 页设、卷头信息与分值、六大题标题与间距、正文字体字号、固定行距、单选选项三档排法（一行四个 / 两行两个 / 一行一个）、页脚自动页码、评分表、程序题代码框与答题留白，并在修改后做结构化回读验收。

## 兼容性（任意 Agent）

本技能是纯 Markdown 说明 + Python 脚本，**不依赖特定 Agent 框架**：

- **支持 SKILL.md 的 Agent**（Claude Code / Claude Desktop、OpenAI Codex、Cursor、Windsurf、Gemini CLI、WorkBuddy 等）：把本目录放到它的 skills 目录（见 README），命中描述时自动加载。
- **不支持 Skills 的 Agent**：把 `SKILL.md` 作为系统提示 / 项目规则（如 `AGENTS.md`、`.cursorrules`）引入，或直接让 Agent 阅读本仓库后按说明执行。
- **文档处理引擎**：任选环境中已有的一种即可——
  - `tencent-docx`：若宿主提供（如 WorkBuddy 的 `$TENCENT_DOCX_PYTHON`），API 见 `references/tencent-docx-recipes.md`；
  - `python-docx`（`pip install python-docx`）：通用等价写法见 `references/python-docx-equivalents.md`；
  - 其他工具（LibreOffice / Word COM / docx-js 等）：按 `references/format-spec.md` 的数值与规则设置，宽度/分档公式照用。
- **审计脚本** `scripts/audit_paper.py` 自动识别后端：优先 `tencent-docx`，没有则用 `python-docx`；两者都没有时提示 `pip install python-docx`。

## 执行约束（通用）

1. 先只读审计（`audit_paper.py`），再决定改什么；**先改文字与结构，再统一刷格式，最后改字体**。
2. 若文档引擎把每次格式设置都当一次往返（如在线编辑器桥），上百个 run 要分批并在批次间保存，避免超时丢进度。
3. 只通过文档库 API 修改，不手写/手改 OOXML；编辑前向用户说明将原位修改，改后回读验证，不凭“命令成功”推断结果。
4. 工具无关的核心是**数值规则**（下方第 2、4、5 节与 `format-spec.md`）；不同引擎只是把同一规则落到 API 上。

## 工作流

### 1. 读现状（只读）
运行 `python scripts/audit_paper.py <docx>`（或按 recipes 的读取片段）输出：页面/页边距、每个标题、各类段落字体字号间距、表格规格、页脚、分页符、单选各题选项行数。
记下：卷头有没有满分/考试时间/闭卷、各大题是否标分值、说明文字字体颜色、是否每个题型强制分页、选项是几行、行距是倍数还是固定值。

### 2. 定规范（先对齐参数）
按 `references/format-spec.md` 的默认基线执行；特别先确认或使用默认值声明：
- 满分（默认 100）、考试时间（默认 90 分钟）、开卷/闭卷（默认闭卷）、各大题分值分配（合计必须 = 满分；常见：单选 20×2、填空 5×1、判断 10×2、简答 3×5、程序阅读 2×5、程序填空 2×5 = 100）。
- 用户没给数值时：用默认值直接落盘，并在回复里明确写“按默认值设定，可改”。

### 3. 先改文字与结构
一批提交所有文字改动：标题改名、补分值、删多余提示语、选项合并/拆分、插答题留白段。
- 每次替换校验原文（expected text）防错位；改完先保存。
- 生成选项不要逐条插 4 行再删：先按第 5 节判定档位，再一次性合并成 1 段（一行四个）或 2 段（两行两个），其余选项段删除。见 recipes「选项三档」。
- `tencent-docx` 用 `apply_edit_plan`（原子批，`"@N"` 锚定本批新段）；`python-docx` 用等价写法（`references/python-docx-equivalents.md`）。

### 4. 批量刷段落格式
- 固定行距 20 磅（精确值 `20pt`，不是倍数）。
- 段前段后：题干 `before=12pt / after=2pt`；选项 `before=0 / after=2pt`；子问 `2pt/2pt`；题型说明 `0/4pt`；大题标题 `24pt/4pt`（1.3 倍行距）。
- 题型说明：宋体五号 10.5pt、黑色 000000；页脚：宋体小五 9pt、黑色；评分表：宋体小四 12pt（表头加粗）。
- 取消分页：六大题标题 `page_break_before=False/None`；不要每个题型单独一页，靠段前 24pt 分隔。
- 评分表拉齐版心（16.6cm ≈ 9410 dxa，列宽 2.6 / 1.9×6 / 2.6cm）。

### 5. 单选选项三档排法（核心）
版心宽 = 页宽 − 左右边距（A4 21cm、边距 2.2cm 时 470.6pt）。选项左缩进 24pt（2 字符）。估算宽度：中文/全角 12pt、ASCII 约 0.5em、`A. ` 约 14pt。

- **一档（四个一行）**：制表位在 `122 / 238 / 354 pt`（相对左页边距；Word 制表位以页边距为基准）。约束：A ≤ 98pt、B ≤ 116pt、C ≤ 116pt、D ≤ 116.6pt；末列至少留 5pt 余量（例：“D. 世界人工智能大会”≈109.8pt 可入，留 ~6.8pt，再加长就降档）。
- **二档（两行两个）**：排成两段：`A…\tB…` 与 `C…\tD…`，每段一个制表位在 `238 pt`。约束：A/C ≤ 214pt（留 ≥8pt 余量，例 205.8pt 可入）、B/D ≤ 232.6pt。
- **三档（一行一个）**：放不下前两档时用四段各一项，缩进 24pt。
- 合并方法：把 A 段文字改为 `A. …\tB. …\tC. …\tD. …`（或对 A、C 两段各合入 B、D），再删除被并入的段；文字合入同一段时沿用段首的字体设置（西文 TNR / 中文宋体）。
- 制表位：先清空原有 tab stops，再在 122/238/354pt 或 238pt 处添加左对齐制表位（`tab_stops.add_tab_stop(Pt(238), LEFT)`）。
- 禁止用连续全角空格排选项：换机或字体回退就错列。

### 6. 西文/数字字体
- 中文保持宋体（eastAsia），仅把含 ASCII 字母/数字的 run 的西文字体设为 Times New Roman（不影响中文字体）。
- 跳过标题（保持黑体）与代码表格（保持等宽字体）。
- 顺序：结构 → 段落格式 → 字体。

### 7. 回读验收（必做）
- 重跑 `audit_paper.py`：标题文字与分值、段落数、选项行数分布（如 16 题一行四个 + 4 题两行两个）、制表位、行距 `254000`（20pt）、说明 10.5pt 黑、页脚 9pt 黑且 PAGE/NUMPAGES 域存在、`pageBreakBefore` 与 `w:br type="page"` 为 0、分值合计 100、评分表列宽合计 16.6cm。
- 抽查 run：题干粗体编号保留；合并后的选项 run 西文 TNR + 中文宋体。
- 宽度估算留 ≥5pt 余量；临界题（如 434/446）宁可降档。

## 易错点清单

- 题干句末 `：________。`（8 个下划线）在满行时单独折到下一行，看起来“留白一行”：单选/填空短空改 4 个下划线（`____。`），题干 `after` 从 19pt 收到 2pt，否则题干与选项之间像空一行。
- 题与题分隔 = 上一题末选项 `after=2pt` + 下一题干 `before=12pt`（总 14pt）；题型之间靠大题标题 `before=24pt`。
- 大题标题不要段前分页。
- 简答题保留 120pt 留白（约 6 行）；程序阅读/填空每题后加空段 `line_spacing=72pt` 固定值作答题区（空段 before/after=0）。
- 评分表表头/单元格统一宋体小四（表头加粗），列宽拉齐版心。
- 判断题删“请填写：________。”整串后保留句末“。”；说明文字可保留。
- 页脚必须是 `第 X 页 / 共 Y 页` + PAGE/NUMPAGES 域，不是手写数字。
- 原位修改前先在回复里说明；改完回读确认。

## 资源

- `references/format-spec.md`：多校试卷规范汇总、默认基线参数表、对照检查清单（工具无关）。
- `references/tencent-docx-recipes.md`：tencent-docx 后端的实现配方（读现状、批量改字、三档选项、制表位、字体、表格、页脚检查）。
- `references/python-docx-equivalents.md`：python-docx 后端的等价写法与 API 对照。
- `scripts/audit_paper.py`：只读审计脚本，`python scripts/audit_paper.py <docx>`（自动选后端）。
