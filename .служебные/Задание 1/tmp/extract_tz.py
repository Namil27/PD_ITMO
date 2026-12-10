from docx import Document
from docx.oxml.ns import qn
from docx.enum.text import WD_ALIGN_PARAGRAPH
from copy import deepcopy
import re
from pathlib import Path
src=Path('output/ТЗ_команды_оформленное.docx')
d=Document(src)
body=d._element.body
start=None;refstart=None;refs=[]
for i,e in enumerate(body):
 txt=''.join(n.text or '' for n in e.iter(qn('w:t')))
 if txt.startswith('СПИСОК ИСПОЛЬЗОВАННЫХ ИСТОЧНИКОВ'):refstart=i
 if txt.startswith('ПРИЛОЖЕНИЕ А'):
  start=i;break
assert start is not None
refs=[deepcopy(body[i]) for i in range(refstart+1,start)]
for e in list(body)[:start]:body.remove(e)
p=d.paragraphs[0]
for r in p.runs:r.text=r.text.replace('ПРИЛОЖЕНИЕ А','ТЕХНИЧЕСКОЕ ЗАДАНИЕ').replace('Техническое задание на создание','на создание')
p.paragraph_format.page_break_before=False
# Convert appendix numbering into standalone section and table numbering.
for p in d.paragraphs:
 for r in p.runs:r.text=re.sub(r'А\.(?=\d)', '',r.text)
 if p.style.name.startswith('Heading') and p!=d.paragraphs[0]:
  n=int(p.style.name.split()[-1]);p.style=d.styles['Heading '+str(max(1,n-1))]
# Put the full bibliography back into the Sources section.
source_head=next(p for p in d.paragraphs if p.text.startswith('9 Источники разработки'))
node=source_head._p.getnext()
while node is not None and node.tag!=qn('w:sectPr'):
 nxt=node.getnext();body.remove(node);node=nxt
for e in refs:body.insert(len(body)-1,e)
for s in d.sections:
 s.different_first_page_header_footer=False
 # Reset any inherited page start.
 pg=s._sectPr.find(qn('w:pgNumType'))
 if pg is not None:s._sectPr.remove(pg)
for p in d.paragraphs:
 m=re.match(r'^(\d+(?:\.\d+)*)\s+[А-Я]',p.text)
 if m:
  depth=m.group(1).count('.')+1
  p.style=d.styles['Heading '+str(depth)]
  p.paragraph_format.page_break_before=(depth==1 and m.group(1)!='1')
  p.paragraph_format.keep_with_next=True
  for r in p.runs:r.bold=depth<=2;r.italic=False
d.core_properties.title='Техническое задание на создание системы аналитики интернет-СМИ'
d.save('output/ТЗ_отдельно.docx')
