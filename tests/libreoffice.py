import zipfile,collections,glob,os
import xml.etree.ElementTree as ET
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
def view(p):
    d=ET.fromstring(zipfile.ZipFile(p).read('word/document.xml')); c=collections.Counter()
    def walk(e,i,x):
        for k in e:
            t=k.tag.replace(W,'')
            if t=='ins': walk(k,k.get(W+'author'),x)
            elif t=='del': walk(k,i,k.get(W+'author'))
            elif t in('t','delText'):
                for ch in k.text or '': c[(ch,i,x)]+=1
            elif t not in('pPr','rPr','sectPr'): walk(k,i,x)
    walk(d,None,None); return c
for a,b in (('cin','cout'),('in','odt')):
    n=lost=other=0; ex=[]
    for f in glob.glob(a+'/*.docx'):
        x,y=view(f),view(b+'/'+os.path.basename(f)); n+=1; own=collections.Counter()
        for (ch,i,d),k in list(x.items()):
            if i and i==d: own[ch]+=k-y[(ch,i,d)]; lost+=k-y[(ch,i,d)]; x[(ch,None,None)]+=k-y[(ch,i,d)]; x[(ch,i,d)]=y[(ch,i,d)]
        q={k:(x[k],y[k]) for k in set(x)|set(y) if x[k]!=y[k]}
        if q: other+=1; ex.append((f,list(q.items())[:3]))
    print(a,'files',n,'| inserted and deleted by the same person, shown by LibreOffice as normal text:',lost,'letters | files with any other difference:',other,ex[:3])
