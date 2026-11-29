# -*- coding: utf-8 -*-
"""验证批注：数量、锚定段落、结构完整性。"""
import re
import sys
import zipfile
from lxml import etree

path = sys.argv[1] if len(sys.argv) > 1 else r"examples\样例-批注版.docx"
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
z = zipfile.ZipFile(path)
x = z.read("word/comments.xml").decode("utf-8")
d = z.read("word/document.xml").decode("utf-8")
print("comments:", x.count("<w:comment "), "| start:", d.count("<w:commentRangeStart"),
      "| end:", d.count("<w:commentRangeEnd"), "| ref:", d.count("commentReference"))
root = etree.fromstring(z.read("word/document.xml"))
cmap = {}
for c in etree.fromstring(z.read("word/comments.xml")).iter(W + "comment"):
    txt = " ".join(t.text or "" for t in c.iter(W + "t"))
    cmap[c.get(W + "id")] = txt.split("依据")[0]
rows = []
for pid in root.iter(W + "p"):
    ptext = "".join(t.text or "" for t in pid.iter(W + "t")).strip()
    for cs in pid.iter(W + "commentRangeStart"):
        rows.append((cs.get(W + "id"), ptext[:36], cmap.get(cs.get(W + "id"), "")[:40]))
for cid, ptext, snip in sorted(rows, key=lambda r: int(r[0]))[:14]:
    print(f"{cid:>3}  {ptext:<38} {snip}")
from docx import Document
doc = Document(path)
print("reopen ok; comments via API:", len(doc.comments))
