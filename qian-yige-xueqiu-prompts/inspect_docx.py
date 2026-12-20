import sys
from docx import Document

path = r"D:\豆包产物\短剧项目\欠一个雪球\03_分镜\分镜视频提示词汇总.docx"
doc = Document(path)
print("total paragraphs:", len(doc.paragraphs))
print("tables:", len(doc.tables))
print("sections:", len(doc.sections))
for i, p in enumerate(doc.paragraphs):
    t = p.text.strip()
    print(i, "|", p.style.name, "|", len(t), "|", t[:40])
