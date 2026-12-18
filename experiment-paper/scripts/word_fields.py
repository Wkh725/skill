"""Append Word SEQ and REF fields to python-docx paragraphs."""
from docx.shared import Pt
from docx.oxml import OxmlElement as el
from docx.oxml.ns import qn
def run(p,t='',sup=False,size=10.5):
 r=p.add_run(t);r.font.name='Times New Roman';r.font.size=Pt(size);r._r.rPr.rFonts.set(qn('w:eastAsia'),'宋体')
 if sup:r.font.superscript=True
 return r
def fld(p,ins,n,sup=False,size=10.5):
 for tp in ['begin','separate','end']:
  z=el('w:fldChar');z.set(qn('w:fldCharType'),tp);run(p,'',sup,size)._r.append(z)
  if tp=='begin':
   z=el('w:instrText');z.set(qn('xml:space'),'preserve');z.text=' '+ins+' ';run(p,'',sup,size)._r.append(z)
  if tp=='separate':run(p,str(n),sup,size)

def number(p,key,n,size=10.5):
    if key not in ('Eq','Lit') or not isinstance(n,int) or n<1:
        raise ValueError('Expected Eq or Lit and a positive index')
    root=p._p.getroottree().getroot()
    starts=list(root.iter(qn('w:bookmarkStart')))
    name=key+str(n)
    if any(x.get(qn('w:name'),'').lower()==name.lower() for x in starts):
        raise ValueError('Duplicate bookmark '+name)
    ident=str(1+max([int(x.get(qn('w:id'))) for x in starts]+[0]))
    start=el('w:bookmarkStart')
    start.set(qn('w:id'),ident)
    start.set(qn('w:name'),name)
    p._p.append(start)
    fld(p,'SEQ '+key,n,False,size)
    end=el('w:bookmarkEnd')
    end.set(qn('w:id'),ident)
    p._p.append(end)

def cite(p,key,n,size=10.5):
    if key not in ('Eq','Lit') or not isinstance(n,int) or n<1:
        raise ValueError('Expected Eq or Lit and a positive index')
    sup=key=='Lit'
    run(p,'[' if sup else '式(',sup,size)
    fld(p,'REF '+key+str(n)+r' \h \* CHARFORMAT',n,sup,size)
    run(p,']' if sup else ')',sup,size)
