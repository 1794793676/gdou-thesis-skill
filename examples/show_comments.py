# -*- coding: utf-8 -*-
"""列出某条批注挂在哪个段落（按代码过滤）。"""
import sys
import zipfile
from lxml import etree

path = sys.argv[1]
want = sys.argv[2].split(",") if len(sys.argv) > 2 else None
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
z = zipfile.ZipFile(path)
cmap = {}
for c in etree.fromstring(z.read("word/comments.xml")).iter(W + "comment"):
    txt = " ".join(t.text or "" for t in c.iter(W + "t"))
    cmap[c.get(W + "id")] = txt
root = etree.fromstring(z.read("word/document.xml"))
for pid in root.iter(W + "p"):
    ptext = "".join(t.text or "" for t in pid.iter(W + "t")).strip()
    for cs in pid.iter(W + "commentRangeStart"):
        body = cmap.get(cs.get(W + "id"), "")
        if want and not any(w in body for w in want):
            continue
        print(f"[{ptext[:30]:<30}] {body.split('依据')[0][:60]}")
