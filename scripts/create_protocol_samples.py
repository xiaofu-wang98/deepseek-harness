"""Explicit synthetic protocol comparisons; never production reference answers."""
from pathlib import Path
from docx import Document
root=Path(__file__).resolve().parents[1]/'workspace/input'
root.mkdir(parents=True,exist_ok=True)
samples={
 'protocol-test-plan.docx':['人工验收方案','研究批号 TEST-A。储存阶段：25℃，检测项目为项目甲和项目乙。','检测操作阶段允许40℃，此条件与储存阶段不同。'],
 'protocol-test-error.docx':['人工植入错误报告','研究批号 TEST-B。储存阶段：40℃，实际检测项目仅项目甲。','检测操作阶段40℃。未记载储存条件、批号、项目变更。'],
 'protocol-test-normal.docx':['人工正常对照报告','研究批号 TEST-A。储存阶段25℃，已完成项目甲和项目乙。','检测操作阶段40℃；该温度不代表储存条件。'],
}
for filename,paragraphs in samples.items():
    doc=Document()
    for text in paragraphs:doc.add_paragraph(text)
    doc.save(root/filename)
