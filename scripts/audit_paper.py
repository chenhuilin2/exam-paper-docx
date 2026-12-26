"""Read-only audit for a Chinese exam paper .docx.

Usage:
    "$TENCENT_DOCX_PYTHON" audit_paper.py <path-to-docx>
"""

import re
import sys
import zipfile
from collections import Counter

from tencent_docx import Document


def cm(v):
    return round(v / 360000, 2)


def main(path: str) -> int:
    d = Document(path)
    s = d.sections[0]
    print("== PAGE ==")
    print(
        f"{cm(s.page_width)} x {cm(s.page_height)} cm; margins L/R/T/B = "
        f"{cm(s.left_margin)} / {cm(s.right_margin)} / {cm(s.top_margin)} / {cm(s.bottom_margin)} cm; "
        f"text width = {round((s.page_width - s.left_margin - s.right_margin) / 12700, 1)} pt"
    )

    ps = d.paragraphs
    print(f"\n== PARAGRAPHS {len(ps)} / TABLES {len(d.tables)} ==")
    heads = []
    for p in ps:
        t = p.text.strip()
        if p.style and p.style.name.lower().startswith("heading") or re.match(r"^[一二三四五六七八九十]+、", t):
            pf = p.paragraph_format
            heads.append((t, pf.page_break_before, pf.space_before, pf.space_after))
    print("Headings:")
    total = 0
    for t, pbb, sb, sa in heads:
        print(f"  - {t[:60]} | breakBefore={pbb} before={sb} after={sa}")
        m = re.search(r"共\s*(\d+)\s*分", t)
        if m:
            total += int(m.group(1))
    print(f"Score total parsed from headings: {total}")

    print("\n== FOOTER ==")
    fp = s.footer.paragraphs
    print("text:", [p.text for p in fp])
    if fp and fp[0].runs:
        r = fp[0].runs[0]
        rgb = r.font.color.rgb if r.font.color and r.font.color.rgb else None
        print("first run:", r.font.name, r.font.size, rgb)

    print("\n== PAGE BREAKS / FIELDS ==")
    z = zipfile.ZipFile(path)
    doc_xml = z.read("word/document.xml").decode("utf-8")
    print(
        "pageBreakBefore:", doc_xml.count("<w:pageBreakBefore"),
        "| br-page:", len(re.findall(r'<w:br[^>]*type="page"', doc_xml)),
    )
    try:
        ftr = z.read("word/footer1.xml").decode("utf-8")
        print("footer PAGE:", "PAGE" in ftr, "| NUMPAGES:", "NUMPAGES" in ftr)
    except KeyError:
        print("footer1.xml missing")

    print("\n== STYLE PROFILE ==")
    prof = Counter()
    for p in ps:
        if not p.text.strip():
            continue
        r = p.runs[0] if p.runs else None
        pf = p.paragraph_format
        prof[(p.style.name if p.style else None, r.font.name if r else None,
              r.font.east_asia_name if r else None, r.font.size if r else None,
              pf.line_spacing, pf.space_before, pf.space_after)] += 1
    for k, n in prof.most_common(12):
        print(f"  {n:3d} x {k}")

    print("\n== TABLES ==")
    for i, t in enumerate(d.tables):
        sp = t.spec()
        w = sp.get("column_widths_cm")
        shade = (sp.get("cell_shading") or [{}])[0].get("fill")
        c = t.rows[0].cells[0]
        r = c.paragraphs[0].runs[0] if c.paragraphs[0].runs else None
        print(f"  #{i}: {len(t.rows)}x{len(t.columns)} widths={w} shade={shade} "
              f"firstFont={(r.font.name, r.font.size, r.bold) if r else None}")

    # 单选区选项行数分布
    starts = [i for i, p in enumerate(ps) if p.text.strip().startswith("一、")]
    ends = [i for i, p in enumerate(ps) if p.text.strip().startswith("二、")]
    if starts and ends:
        i0, i1 = starts[0], ends[0]
        tiers = Counter()
        detail = []
        q = 0
        i = i0 + 1
        while i < i1:
            t = ps[i].text.strip()
            if re.match(r"^\d+\.\s", t):
                q += 1
                opts = []
                j = i + 1
                while j < i1 and ps[j].text.strip().startswith(("A. ", "B. ", "C. ", "D. ")):
                    opts.append(ps[j].text.strip())
                    j += 1
                tabs = sum(o.count("\t") for o in opts)
                if len(opts) == 1 and opts[0].count("\t") == 3:
                    tier = "4-per-line"
                elif len(opts) == 2 and all(o.count("\t") == 1 for o in opts):
                    tier = "2-per-line"
                elif len(opts) == 4 and all("\t" not in o for o in opts):
                    tier = "1-per-line"
                else:
                    tier = f"other({len(opts)} paras)"
                tiers[tier] += 1
                detail.append((q, len(opts), tier, tabs))
                i = j
            else:
                i += 1
        print("\n== SINGLE CHOICE ==")
        print(f"questions: {q}; tiers: {dict(tiers)}")
        for qno, n, tier, tabs in detail:
            print(f"  Q{qno}: paragraphs={n} tier={tier} tabs={tabs}")

    return 0


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("usage: audit_paper.py <docx>")
        sys.exit(2)
    sys.exit(main(sys.argv[1]))
