import fitz
from pathlib import Path
from PIL import Image,ImageOps,ImageDraw
for fi,f in enumerate(Path('output').glob('*.pdf')):
 d=fitz.open(f);print(f.name,len(d))
 for i,p in enumerate(d):
  txt=p.get_text();print(i+1,txt[:85].replace('\n',' | '),len(txt))
  pix=p.get_pixmap(matrix=fitz.Matrix(1,1));pix.save(f'tmp/pdfs/check-{fi}-{i+1:02}.png')
 for start in range(0,len(d),8):
  sheet=Image.new('RGB',(1200,1700),'#ccc')
  for j in range(start,min(start+8,len(d))):
   im=Image.open(f'tmp/pdfs/check-{fi}-{j+1:02}.png');im.thumbnail((295,820));x=(j-start)%4*300;y=(j-start)//4*850;sheet.paste(im,(x,y+20));ImageDraw.Draw(sheet).text((x+10,y),str(j+1),fill='black')
  sheet.save(f'tmp/pdfs/sheet-{fi}-{start//8}.jpg')
