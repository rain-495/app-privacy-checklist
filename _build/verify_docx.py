# -*- coding: utf-8 -*-
from pathlib import Path
from docx import Document
from docx.oxml.ns import qn

base = Path(__file__).resolve().parent.parent
p = base / "APP隐私合规_官方文件汇编与检查表.docx"
doc = Document(p)
print("exists:", p.exists(), "size:", p.stat().st_size)
print("paragraphs:", len(doc.paragraphs), "tables:", len(doc.tables))
print("first paras:", [x.text for x in doc.paragraphs[:12] if x.text.strip()])
print("table shapes:", [(len(t.rows), len(t.columns)) for t in doc.tables])
# hyperlinks
rels = doc.part.rels
links = [r.target_ref for r in rels.values() if "hyperlink" in r.reltype]
print("hyperlinks:", len(links))
# check some text
full = "\n".join(p.text for p in doc.paragraphs)
for needle in ["数据安全法", "个人信息保护法", "GB/T 22239-2019", "App违法违规收集使用个人信息行为认定方法", "个人信息保护合规审计管理办法", "75 项"]:
    print(needle, "->", needle in full or any(needle in c.text for t in doc.tables for row in t.rows for c in row.cells))
# count headings
heads = [(x.style.name, x.text) for x in doc.paragraphs if x.style.name.startswith("Heading")]
print("headings:", len(heads))
print("top headings:", [h[1] for h in heads if h[0] == "Heading 1"])
# footer
print("footer:", doc.sections[0].footer.paragraphs[0].text)
