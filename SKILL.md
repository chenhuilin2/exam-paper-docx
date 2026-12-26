---
name: exam-paper-docx
description: 排版、修订与规范检查中文 .docx 试卷（A4 规范卷面），基于 tencent-docx 在本地 Word 文档上原位修改。适用于“试卷排版 / 规范试卷格式 / 补选项 / 调整选项排法 / 统一字体字号行距 / 卷头分值 / 页脚页码 / 评分表 / 题型改名 / 试卷格式检查”等请求（exam paper formatting, test paper layout, docx 试卷）。只处理版式与卷面结构，不负责出题内容创作。
agent_created: true
---

# 试卷 .docx 排版技能（exam-paper-docx）

## 作用

把一份中文考试/复习试卷的 `.docx` 收敛为规范卷面：A4 页设、卷头信息与分值、六大题标题与间距、正文字体字号、固定行距、单选选项三档排法（一行四个 / 两行两个 / 一行一个）、页脚自动页码、评分表、程序题代码框与答题留白，并在修改后做结构化回读验收。

## 前置与通道

1. 本地 Word 文档（`.docx` / `.doc` / `.wps`）内容工作先按 `workbuddy-office-routing` 走 `workbuddy-docx`，读取/编辑统一用 **tencent-docx** 通道：`"$TENCENT_DOCX_PYTHON"` + heredoc 执行 Python，`from tencent_docx import Document`，原地 `doc.save()`。
2. 只用库接口（`apply_edit_plan`、`format_paragraphs`、`call_tool("doc_update_text_property"/"doc_set_table_properties"/...)`、`paragraph_format.tab_stops`），不手改 OOXML、不 `pip install`。
3. 上下文已注入的活动文档用 `Document(file_id=...)`；否则 `Document(path)`。保存后若文档未在预览中打开，用 `present_files` 呈现；已注入 `file_id` 的不重复呈现。
4. 每个 setter 是一次引擎往返（约 0.25s）：**先读现状、先改文字结构，后统一刷格式**；上百个 run 的逐项设置单独成步并中途 `save()`，避免超时丢进度。

## 工作流

### 1. 读现状（只读）
- 用 `references/tencent-docx-recipes.md` 的「读取脚本」或 `scripts/audit_paper.py` 输出：页面/页边距、每个标题、各类段落字体字号间距、表格规格、页脚、分页符、单选各题选项行数。
- 记下：卷头有没有满分/考试时间/闭卷、各大题是否标分值、说明文字字体颜色、是否每个题型强制分页、选项是几行、行距是倍数还是固定值。

### 2. 定规范（先对齐参数）
按 `references/format-spec.md` 的默认基线执行；特别先确认或使用默认值声明：
- 满分（默认 100）、考试时间（默认 90 分钟）、开卷/闭卷（默认闭卷）、各大题分值分配（合计必须 = 满分；常见：单选 20×2、填空 5×1、判断 10×2、简答 3×5、程序阅读 2×5、程序填空 2×5 = 100）。
- 用户没给数值时：用默认值直接落盘，并在回复里明确写“按默认值设定，可改”。

### 3. 先改文字与结构（一个 `apply_edit_plan` 原子提交）
全部文字改动放一批：标题改名、补分值、删多余提示语、选项合并/拆分、插答题留白段。要点：
- 每个 `replace_paragraph` 都带 `expected_text` 校验原文；改完先 `doc.save()`。
- 连续 `insert_paragraph` 用 `"@N"` 锚在本批前一个 op 的新段上。
- 生成选项不要逐条插 4 行再删：先确定三档布局，再一次性合并成 1 段（一行四个）或 2 段（两行两个），其余选项段删除。见 recipes「选项三档」。

### 4. 批量刷段落格式
- 固定行距 20 磅：`doc.format_paragraphs(body, line_spacing=Pt(20))`（长度值=固定值，回读 `line_spacing == 254000`）。
- 段前段后：题干 `before=12pt / after=2pt`；选项 `before=0 / after=2pt`；子问 `2pt/2pt`；题型说明 `0/4pt`；大题标题 `24pt/4pt`（1.3 倍行距）。
- 题型说明、页脚、评分表用 `doc.call_tool("doc_update_text_property", paragraph_ids=[...], font_family="宋体", font_size=..., color="000000", bold=...)` 一次改一批。
- 取消分页：`format_paragraphs(headings, page_break_before=None)`；不要每个题型单独一页，靠段前 24pt 分隔。
- 表格：`doc.call_tool("doc_set_table_properties", table_id=..., mode="manual", col_widths_dxa=[...], width={"type":"dxa","value":...}, alignment="center")`；评分表拉齐版心（16.6cm ≈ 9410 dxa）。

### 5. 单选选项三档排法（核心）
版心宽 = 页宽 − 左右边距（A4 21cm、边距 2.2cm 时 470.6pt）。选项左缩进 24pt（2 字符）。估算宽度：中文/全角 12pt、ASCII 约 0.5em、`A. ` 约 14pt。

- **一档（四个一行）**：制表位在 `122 / 238 / 354 pt`（相对左页边距；Word 制表位以页边距为基准）。约束：A ≤ 98pt、B ≤ 116pt、C ≤ 116pt、D ≤ 116.6pt；末列至少留 5pt 余量（例：“D. 世界人工智能大会”≈109.8pt 可入，留 ~6.8pt，再加长就降档）。
- **二档（两行两个）**：排成两段：`A…\tB…` 与 `C…\tD…`，每段一个制表位在 `238 pt`。约束：A/C ≤ 214pt（留 ≥8pt 余量，例 205.8pt 可入）、B/D ≤ 232.6pt。
- **三档（一行一个）**：放不下前两档时用四段各一项，缩进 24pt。
- 合并方法：把 A 段文字 `replace_paragraph` 为 `A. …\tB. …\tC. …\tD. …`（或对 A、C 两段各合入 B、D），再 `delete_paragraph` 掉被并入的段。字体格式会保留（段首 run 的 ascii/东亚字体不变）。
- 制表位 API：`ts = p.paragraph_format.tab_stops; ts.clear_all(); ts.add_tab_stop(Pt(122), 0, 0)`。回读 `p._raw().get("tabs")`，pos 单位 twip（122pt→2440）。
- 禁止用连续全角空格排选项：换机或字体回退就错列。

### 6. 西文/数字字体
- 中文保持宋体（`east_asia_name`），仅把含 ASCII 字母/数字的 run 的西文字体设为 Times New Roman：`r.font.name = "Times New Roman"`（不影响 eastAsia）。
- 跳过标题（保持黑体）与代码表格（保持等宽字体）。每个 run 约 0.25s，100 个 run ≈ 25s；拆步或调大超时。
- 顺序：结构 → 段落格式 → 字体。

### 7. 回读验收（必做）
- `audit_paper.py` 重跑：标题文字与分值、段落数、选项行数分布、制表位读数、行距 254000、说明 10.5pt 黑、页脚 9pt 黑且 PAGE/NUMPAGES 域存在、`pageBreakBefore` 与 `w:br type="page"` 为 0、分值合计 100、评分表列宽合计 16.6cm。
- 抽查 run：题干粗体编号保留；合并后的选项 run 西文 TNR + 中文 SimSun。
- 宽度估算留 ≥5pt 余量；临界题（如 434/446）宁可降档。

## 易错点清单

- 题干句末 `：________。`（8 个下划线）在满行时单独折到下一行，看起来“留白一行”：单选/填空短空改 4 个下划线（`____。`），题干 `after` 从 19pt 收到 2pt，否则题干与选项之间像空一行。
- 题与题分隔 = 上一题末选项 `after=2pt` + 下一题干 `before=12pt`（总 14pt）；题型之间靠大题标题 `before=24pt`。
- 大题标题不要 `page_break_before`。
- 简答题保留 120pt 留白（约 6 行）；程序阅读/填空每题后加空段 `line_spacing=Pt(72)` 作答题区（空段 before/after=0）。
- 评分表表头/单元格统一宋体小四（表头加粗），列宽拉齐版心。
- 判断题删“请填写：________。”整串后保留句末“。”；说明文字可保留。
- 页脚必须是 `第 X 页 / 共 Y 页` + PAGE/NUMPAGES 域，不是手写数字。
- 原位修改前先在回复里说明；改完回读确认，不凭“命令成功”推断成功。

## 资源

- `references/format-spec.md`：中文试卷通行规范汇总、默认基线参数表、对照检查清单。
- `references/tencent-docx-recipes.md`：可复制的 tencent-docx 脚本片段（读现状、批量改字、三档选项、制表位、字体、表格、页脚检查）。
- `scripts/audit_paper.py`：只读审计脚本，`"$TENCENT_DOCX_PYTHON" scripts/audit_paper.py <docx>`。
