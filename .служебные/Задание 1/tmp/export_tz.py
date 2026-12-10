import sys,time
sys.path.append('/usr/lib/libreoffice/program')
import uno
from pathlib import Path
from com.sun.star.beans import PropertyValue

def prop(n,v):p=PropertyValue();p.Name=n;p.Value=v;return p
local=uno.getComponentContext();res=local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver',local)
ctx=res.resolve('uno:socket,host=localhost,port=2011;urp;StarOffice.ComponentContext');desktop=ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop',ctx)
for file in [Path('output/ТЗ_отдельно.docx')]:
 doc=desktop.loadComponentFromURL(uno.systemPathToFileUrl(str(file.resolve())),'_blank',0,(prop('Hidden',True),))
 search=doc.createSearchDescriptor();search.SearchString='[[TOC]]'
 found=doc.findFirst(search)
 if found:
  found.String=''
  index=doc.createInstance('com.sun.star.text.ContentIndex')
  index.CreateFromOutline=True;index.Level=3;index.Title=''
  doc.Text.insertTextContent(found,index,False)
  index.update()
 indexes=doc.getDocumentIndexes()
 for n in range(indexes.Count):indexes.getByIndex(n).update()
 styles=doc.StyleFamilies.getByName('ParagraphStyles')
 for name in styles.ElementNames:
  if name.startswith('Contents'):
   st=styles.getByName(name);st.CharFontName='Times New Roman';st.CharHeight=14
   st.ParaTopMargin=0;st.ParaBottomMargin=0
   ls=uno.createUnoStruct('com.sun.star.style.LineSpacing');ls.Mode=0;ls.Height=150;st.ParaLineSpacing=ls
 doc.refresh()
 for n in range(indexes.Count):indexes.getByIndex(n).update()
 doc.store()
 doc.storeToURL(uno.systemPathToFileUrl(str(file.with_suffix('.pdf').resolve())),(prop('FilterName','writer_pdf_Export'),))
 print(file.name,'indexes',indexes.Count,'pages',doc.CurrentController.PageCount)
 doc.close(True)
