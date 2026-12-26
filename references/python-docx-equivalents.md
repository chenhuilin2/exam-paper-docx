# python-docx 等价写法（任意 Agent 可用）

没有 `tencent-docx` 时，用标准 `python-docx`（`pip install python-docx`，1.1+ 推荐）完成同一套规则。规则和数值见 `format-spec.md`，这里只列 API 对照。

```python
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
```

## 1. 只读审计
`scripts/audit_paper.py` 自动回退到 `python-docx`，无需改写即可运行。

## 2. 段落与 run

| 操作 | python-docx |
|---|---|
| 遍历段落 / run | `for p in doc.paragraphs: for r in p.runs:` |
| 段前/段后/行距 | `p.paragraph_format.space_before = Pt(12)`；`space_after = Pt(2)`；`line_spacing = Pt(20)`（传 Length 即固定值） |
| 左缩进 | `p.paragraph_format.left_indent = Pt(24)` |
| 分页 | `p.paragraph_format.page_break_before = False` |
| 对齐 | `p.alignment = WD_ALIGN_PARAGRAPH.CENTER` |
| run 字体/字号/粗体/颜色 | `r.font.name = "Times New Roman"`；`r.font.size = Pt(12)`；`r.bold = True`；`r.font.color.rgb = RGBColor(0, 0, 0)` |
| 中文字体（eastAsia） | `r._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")`（黑体写 `SimHei` / `黑体`） |
| 同时设中西文 | ascii/hAnsi 与 eastAsia 都设：`rFonts.set(qn("w:ascii"), "宋体")`、`hAnsi`、`eastAsia` |

注意：`r.font.name` 只改西文字体；中文保持宋体时要单独设 `w:eastAsia`。

## 3. 改文字 / 删段 / 插段

```python
def set_text_keep_fmt(p, text):
    """替换整段文本，保留首个 run 的字符格式。"""
    if not p.runs:
        p.add_run(text)
        return
    p.runs[0].text = text
    for r in p.runs[1:]:
        r._element.getparent().remove(r._element)

def delete_para(p):
    p._element.getparent().remove(p._element)

def insert_para_before(anchor):
    """在 anchor 前插入一个空段落（继承 anchor 的 pPr 可另拷）。"""
    from docx.text.paragraph import Paragraph
    new_p = OxmlElement("w:p")
    anchor._p.addprevious(new_p)
    return Paragraph(new_p, anchor._parent)

def insert_para_after(anchor):
    from docx.text.paragraph import Paragraph
    new_p = OxmlElement("w:p")
    anchor._p.addnext(new_p)
    return Paragraph(new_p, anchor._parent)
```

合并选项示例（一行四个）：

```python
opts = [p for p in opt_paras]           # A/B/C/D 四段
set_text_keep_fmt(opts[0], "\t".join(o.text.strip() for o in opts))
for o in opts[1:]:
    delete_para(o)
```

## 4. 制表位（对齐选项列）

```python
ts = p.paragraph_format.tab_stops
ts.clear_all()
for pos in (122, 238, 354):             # 两行两个只用 (238,)
    ts.add_tab_stop(Pt(pos), WD_TAB_ALIGNMENT.LEFT)
```

`p.paragraph_format.tab_stops` 在 python-docx 与 tencent-docx 中用法一致；Word 制表位位置相对左页边距。

## 5. 页脚页码域（PAGE / NUMPAGES）

python-docx 没有域封装，直接插 OOXML 域：

```python
def add_field(paragraph, instr):
    run = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar"); fld_begin.set(qn("w:fldCharType"), "begin")
    instr_el = OxmlElement("w:instrText"); instr_el.set(qn("xml:space"), "preserve"); instr_el.text = f" {instr} "
    fld_sep = OxmlElement("w:fldChar"); fld_sep.set(qn("w:fldCharType"), "separate")
    txt = OxmlElement("w:t"); txt.text = "1"
    fld_end = OxmlElement("w:fldChar"); fld_end.set(qn("w:fldCharType"), "end")
    for el in (fld_begin, instr_el, fld_sep, txt, fld_end):
        run._r.append(el)

fp = doc.sections[0].footer.paragraphs[0]
fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
r = fp.add_run("第 "); r.font.size = Pt(9); r.font.name = "宋体"; ...
add_field(fp, "PAGE")
fp.add_run(" 页 / 共 ")
add_field(fp, "NUMPAGES")
fp.add_run(" 页")
```

若页脚已有域，只改 `run.font` 即可，不要重建。

## 6. 表格

```python
t = doc.tables[0]
# 列宽（cm → dxa 换算：1cm = 567 dxa；16.6cm ≈ 9410 dxa）
widths_cm = [2.6, 1.9, 1.9, 1.9, 1.9, 1.9, 1.9, 2.6]
for row in t.rows:
    for cell, w in zip(row.cells, widths_cm):
        cell.width = Cm(w)
# 文字字体：遍历 cell.paragraphs / runs 设置
# 表头底色（浅灰 F5F5F5）：
for cell in t.rows[0].cells:
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd"); shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), "F5F5F5")
    tcPr.append(shd)
```

## 7. 校验

```bash
python scripts/audit_paper.py exam.docx
# 强制指定后端（排错用）
EXAM_DOCX_BACKEND=python-docx python scripts/audit_paper.py exam.docx
```

也可直接读 zip 检查页脚域与分页符（不依赖任何 docx 库）：

```python
import zipfile, re
z = zipfile.ZipFile("exam.docx")
xml = z.read("word/document.xml").decode("utf-8")
assert xml.count("<w:pageBreakBefore") == 0
ftr = z.read("word/footer1.xml").decode("utf-8")
assert "PAGE" in ftr and "NUMPAGES" in ftr
```
