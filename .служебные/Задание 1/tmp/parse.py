from pathlib import Path
import re,json

def clean(s):
 return re.sub(r'\s+',' ',s.replace('\u200b','').replace('\u2060','').replace('\u00ad','')).strip()
def parse(file,start,end):
 pages=Path(file).read_text().split('\f')[start:end]
 out=[]; buf=''
 def flush():
  nonlocal buf
  if buf.strip():out.append(clean(buf))
  buf=''
 for page in pages:
  lines=page.splitlines()
  # remove footer
  while lines and not lines[-1].strip():lines.pop()
  if lines and re.fullmatch(r'\s*\d+\s*',lines[-1]):lines.pop()
  for line in lines:
   s=clean(line)
   if not s:
    flush();continue
   indent=len(line)-len(line.lstrip())
   if re.match(r'^(\d+[.)]|[–—])\s',s) or (indent>=4 and buf and not re.search(r' {3,}',line.strip()) and buf.endswith(('.',':',';','?'))):flush()
   if buf.endswith('-') and s[0].islower():buf=buf[:-1]+s
   else:buf+=(' ' if buf else '')+s
  # merge across pages later
  flush()
 return out
for name,fn,start,end in [('report',next(Path('tmp/pdfs').glob('Практика*.txt')),2,20),('team',next(Path('tmp/pdfs').glob('ПР7*.txt')),3,27)]:
 data=parse(fn,start,end)
 Path('tmp/'+name+'.json').write_text(json.dumps(data,ensure_ascii=False,indent=2))
 for i,s in enumerate(data):print(name,i,s[:150])
