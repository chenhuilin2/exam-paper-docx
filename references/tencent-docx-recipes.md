# tencent-docx 后端实现配方（可选后端，已在真实试卷上验证）

> 本文件是 **tencent-docx** 引擎上的实现片段，不是技能的前置条件。没有该库时用 `python-docx-equivalents.md` 的等价写法，规则与数值完全相同；`audit_paper.py` 两种后端都能跑。

运行方式：用装有 `tencent_docx` 的 Python 执行（WorkBuddy 中为 `"$TENCENT_DOCX_PYTHON" - <<'EOF' ... EOF`；其他环境用你自己的 `python`）。
统一约定：`from tencent_docx import Document`；`from tencent_docx.shared import Pt`；改完 `d.save()`。
文档在预览中打开过就用 `Document(file_id="<注入的 id>")`，否则 `Document(r"绝对路径")`。

## 1. 读取审计（只读，不保存）

```python
from tencent_docx import Document
d = Document(path)
ps = d.paragraphs
print('paras', len(ps), 'tables', len(d.tables))
for i, p in enumerate(ps):
    pf = p.paragraph_format
    r = p.runs[0] if p.runs else None
    print(i, f"[{p.style.name if p.style else '∅'} al={pf.alignment} ls={pf.line_spacing} "
          f"bef={pf.space_before} aft={pf.space_after} ind={pf.left_indent}]",
          (r.font.name, r.font.east_asia_name, r.font.size, r.bold) if r else None,
          p.text[:50])
# 页面
s = d.sections[0]
print('page cm', round(s.page_width/360000,1), round(s.page_height/360000,1),
      'margins', [round(x/360000,2) for x in (s.left_margin, s.right_margin, s.top_margin, s.bottom_margin)])
print('footer', [p.text for p in s.footer.paragraphs])
# 表格
for i, t in enumerate(d.tables):
    sp = t.spec()
    print('table', i, len(t.rows), 'x', len(t.columns), 'widths', sp.get('column_widths_cm'),
          'shade', sp.get('cell_shading', [])[:1])
    c = t.rows[0].cells[0]; r = c.paragraphs[0].runs[0] if c.paragraphs[0].runs else None
    print('  first cell font', r and (r.font.name, r.font.size, r.bold))
```

检查分页与页脚域（只读 zip 检查）：
```python
import zipfile, re
z = zipfile.ZipFile(path)
xml = z.read('word/document.xml').decode('utf-8')
print('pageBreakBefore', xml.count('<w:pageBreakBefore'), 'br-page', len(re.findall(r'<w:br[^>]*type="page"', xml)))
ftr = z.read('word/footer1.xml').decode('utf-8')
print('PAGE', 'PAGE' in ftr, 'NUMPAGES', 'NUMPAGES' in ftr)
```

## 2. 批量改字 + 改名 + 删句尾提示（apply_edit_plan）

```python
d = Document(path)
ops = []
for p in d.paragraphs:
    t = p.text.strip()
    if t.startswith("二、知识巩固"):
        ops.append({"op": "replace_paragraph", "target_para_id": p._id, "expected_text": p.text,
                    "text": p.text.replace("知识巩固", "填空题")})
    elif "请填写：________。" in p.text:
        ops.append({"op": "replace_paragraph", "target_para_id": p._id, "expected_text": p.text,
                    "text": p.text.replace("请填写：________。", "")})
res = d.apply_edit_plan(ops)   # 原子：任一 op 失败整批不落盘
d.save()
```

要点：`replace_paragraph` 必带 `expected_text`；`insert_paragraph` 缺省 `inherit_from="previous"` 会继承前段格式（含段后 19pt 这种大间距，要记得事后改）；连续插段用 `"@N"`（本批第 N 个 op 产出的段，从 0 数）串起来。

## 3. 给单选补选项并合成一行/两行

思路：先由题干+候选项估算宽度决定档位；直接把 A 段改写成合并文字，再删多余段（不新增 4 张空段）。

```python
import re
i0 = next(i for i, p in enumerate(ps) if p.text.strip().startswith("一、"))
i1 = next(i for i, p in enumerate(ps) if p.text.strip().startswith("二、"))
```
定位每题 4 个选项段（`A. ` `B. ` `C. ` `D. ` 开头），然后：
```python
tier1_new = {1, 3, 15}          # 改前是 4 段、应合成一行的题号
tier2 = {11, 17, 19, 20}        # 合成两行两个的题号
ops = []
for qi, opts in enumerate(groups, 1):
    txt = [o.text.strip() for o in opts]
    if qi in tier1_new:
        ops.append({"op": "replace_paragraph", "target_para_id": opts[0]._id,
                    "expected_text": opts[0].text, "text": "\t".join(txt)})
        ops += [{"op": "delete_paragraph", "target_para_id": o._id} for o in opts[1:]]
    elif qi in tier2:
        ops.append({"op": "replace_paragraph", "target_para_id": opts[0]._id,
                    "expected_text": opts[0].text, "text": txt[0] + "\t" + txt[1]})
        ops.append({"op": "delete_paragraph", "target_para_id": opts[1]._id})
        ops.append({"op": "replace_paragraph", "target_para_id": opts[2]._id,
                    "expected_text": opts[2].text, "text": txt[2] + "\t" + txt[3]})
        ops.append({"op": "delete_paragraph", "target_para_id": opts[3]._id})
res = d.apply_edit_plan(ops)
d.save()
```

制表位（先 clear 再设；位置相对左页边距）：

```python
from tencent_docx.shared import Pt
for p in opt_paras:                       # 仅限单选区的选项段
    n = p.text.count("\t")
    ts = p.paragraph_format.tab_stops
    ts.clear_all()
    if n == 3:                            # 一行四个
        for x in (122, 238, 354): ts.add_tab_stop(Pt(x), 0, 0)
    elif n == 1:                          # 两行两个
        ts.add_tab_stop(Pt(238), 0, 0)
d.save()
# 回读 p._raw().get("tabs") -> {'tab':[{'pos':2440,...},{'pos':4760}, {'pos':7080}]}，pos 单位 twip（pt×20）
```

宽度判断（可用手算，也可以写进脚本）：
```python
def w(s, pt=12):
    return sum(pt if ord(c) >= 0x2000 else pt * 0.5 for c in s)
# 可用宽度 = 版心宽 - 24pt（缩进）；一档列宽上限约 [98,116,116,116.6]，二档 A/C ≤214、B/D ≤232.6
```
实际基准：一档制表位 122/238/354pt 时四列可用宽分别为 98 / 116 / 116 / 116.6pt；二档制表位 238pt 时两列宽 214 / 232.6pt。临界（差 <6pt）宁降一档。

## 4. 统一字体、行距、段距（批量）

```python
from tencent_docx.shared import Pt
# 说明/页脚/评分表：按段落 id 一次改一批（font_family 同时设中西文）
d.call_tool("doc_update_text_property", paragraph_ids=instr_ids,
            font_family="宋体", font_size=10.5, color="000000")
d.call_tool("doc_update_text_property", paragraph_ids=[footer_p._id],
            font_family="宋体", font_size=9, color="000000")
d.call_tool("doc_update_text_property", paragraph_ids=header_cell_para_ids,
            font_family="宋体", font_size=12, bold=True)

# 固定行距 20 磅：传 Length 才是固定值（回读 line_spacing == 254000）
d.format_paragraphs(body_paras, line_spacing=Pt(20))
# 段前段后
d.format_paragraphs(stem_paras, space_before=Pt(12), space_after=Pt(2))
d.format_paragraphs(opt_paras, space_before=Pt(0), space_after=Pt(2), left_indent=Pt(24))
d.format_paragraphs(sub_paras, space_before=Pt(2), space_after=Pt(2))
d.format_paragraphs(instr_paras, space_before=Pt(0), space_after=Pt(4))
d.format_paragraphs(headings, page_break_before=None, space_before=Pt(24), space_after=Pt(4))
d.format_paragraphs(short_answer_stems, space_before=Pt(12), space_after=Pt(120))
# 答题留白空段：固定行高 72pt
d.format_paragraphs(spacer_ids, line_spacing=Pt(72), space_before=Pt(0), space_after=Pt(0))
d.save()
```

## 5. 西文/数字改 Times New Roman（保留中文宋体）

```python
import re, time
headings_ids = {p._id for p in ps if p.style and p.style.name == 'Heading 1'}
title_id = ps[0]._id
n = 0
for p in ps:
    if p._id in headings_ids or p._id == title_id: continue   # 标题保持黑体
    for r in p.runs:
        if re.search(r'[A-Za-z0-9]', r.text) and r.font.name != "Times New Roman":
            r.font.name = "Times New Roman"; n += 1          # 只改 ascii/hAnsi，不动 eastAsia
print('changed', n)
d.save()
```
约 100 个 run ≈ 25 秒（每个约 0.25s）；脚本超时给足（≥180s）。代码表格（monospace）与页脚不参与。

## 6. 评分表拉齐版心 & 表格文字

```python
t0 = d.tables[0]
d.call_tool("doc_set_table_properties", table_id=t0.table_id, mode="manual",
            col_widths_dxa=[1474,1077,1077,1077,1077,1077,1077,1474],   # 2.6+1.9×6+2.6cm
            width={"type":"dxa","value":9410}, alignment="center")
```
单元格段落 id 可喂给 `doc_update_text_property(paragraph_ids=...)`；`d.tables[i].spec()` 可核对 `column_widths_cm`、`cell_shading`。

## 7. 代码块后的答题留白段

插在代码表后面的目标段落之前：`insert_paragraph(target_para_id=anchor, insert_before=True, text="", inherit_from="previous")`，随后对该新段 `line_spacing=Pt(72), space_before=0, space_after=0`。`apply_edit_plan` 返回列表里与 op 对齐的 Paragraph 对象取 `._id`。

## 8. 页脚页码域
已有 `footer.paragraphs[0]` 文本为 `第 X 页 / 共 Y 页` 时，先只读检查 zip 的 `footer1.xml` 含 `PAGE` 与 `NUMPAGES`（不是手打数字），然后只改字体字号颜色。没有域时用库的页脚/页码接口补，不要手写数字。

## 9. 收尾验收
重跑 `scripts/audit_paper.py <docx>`，或按第 1 节读取脚本核对：
- 标题/分值合计 = 满分；段落数；选项行数分布；
- tabs 三档位置；`line_spacing == 254000`；说明 10.5pt 黑色；页脚 9pt 黑色；
- `pageBreakBefore == 0`、`br-page == 0`；评分表列宽 [2.6,1.9×6,2.6]；`PAGE/NUMPAGES` True。
