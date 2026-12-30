"""80 reviewed copies of a document with a table; every reviewer comments in 4 table cells and adds text in 2: python3 tests/many.py make DIR ; node tests/batch.mjs DIR ; python3 tests/many.py check DIR"""
import json, os, random, re, sys, zipfile
D=sys.argv[2]; W='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'; R=random.Random(80); ROWS=40
CT='<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>%s</Types>'
RE='<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">%s</Relationships>'; O='http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
def doc(name, who=None):
    com=[]; n=[100]
    mine=set(R.sample(range(ROWS*3),4)) if who else set(); ed=set(R.sample(sorted(set(range(ROWS*3))-mine),2)) if who else set()
    def cell(k):
        t=f'Cell {k} text to be reviewed'; r=f'<w:r><w:t xml:space="preserve">{t}</w:t></w:r>'
        if k in mine:
            i=len(com); com.append(f'<w:comment w:id="{i}" w:author="{who}" w:date="2026-12-01T10:{k%60:02d}:00Z"><w:p><w:r><w:t>{who} on cell {k}</w:t></w:r></w:p></w:comment>'); r=f'<w:commentRangeStart w:id="{i}"/>{r}<w:commentRangeEnd w:id="{i}"/><w:r><w:commentReference w:id="{i}"/></w:r>'
        if k in ed: n[0]+=1; r+=f'<w:ins w:id="{n[0]}" w:author="{who}" w:date="2026-12-01T11:00:00Z"><w:r><w:t xml:space="preserve"> plus {who.replace(" ","")}x{k}</w:t></w:r></w:ins>'
        return f'<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p>{r}</w:p></w:tc>'
    x=f'<?xml version="1.0" encoding="UTF-8"?><w:document {W}><w:body><w:p><w:r><w:t>Review table</w:t></w:r></w:p><w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>'+''.join('<w:tr>'+''.join(cell(i*3+j) for j in range(3))+'</w:tr>' for i in range(ROWS))+'</w:tbl><w:p/><w:sectPr/></w:body></w:document>'
    with zipfile.ZipFile(name,'w',zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml',CT%('<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>' if com else '')); z.writestr('_rels/.rels',RE%f'<Relationship Id="rId1" Type="{O}officeDocument" Target="word/document.xml"/>')
        z.writestr('word/document.xml',x); z.writestr('word/_rels/document.xml.rels',RE%(f'<Relationship Id="rId1" Type="{O}comments" Target="comments.xml"/>' if com else ''))
        if com: z.writestr('word/comments.xml',f'<?xml version="1.0" encoding="UTF-8"?><w:comments {W}>{"".join(com)}</w:comments>')
    return [f'{who} on cell {k}' for k in mine],[f'plus {who.replace(" ","")}x{k}' for k in ed] if who else []
if sys.argv[1] == 'make':
    os.makedirs(D+'/0'); doc(D+'/0/base.docx'); C=[];E=[]
    for i in range(80): a,b=doc(f'{D}/0/copy{i:02d}.docx',f'Reviewer {i+1}'); C+=a;E+=b
    json.dump([C,E],open(D+'/want.json','w'))
else:
    z=zipfile.ZipFile(D+'/0/result.docx'); d=z.read('word/document.xml').decode(); c=z.read('word/comments.xml').decode(); C,E=json.load(open(D+'/want.json'))
    t=lambda b: ''.join(re.findall(r'<w:t[^>]*>([^<]*)',b)); cs={re.search(r'w:id="(\d+)"',b)[1]:t(b) for b in re.findall(r'<w:comment .*?</w:comment>',c,re.S)}; wrong=0
    for cell in re.findall(r'<w:tc>.*?</w:tc>',d,re.S):
        k=re.search(r'Cell (\d+) ',cell)[1]; wrong+=sum(not cs[i].endswith(f'on cell {k}') for i in re.findall(r'commentReference [^>]*w:id="(\d+)"',cell))+sum(e!=k for e in re.findall(r'plus \w+x(\d+)',cell))
    ok=sorted(cs.values())==sorted(C) and all(d.count(e+'<')==1 for e in E) and not wrong and not json.load(open(D+'/notes.json'))['0']['notes']
    print('80 copies:', len(cs), 'comments in table cells,', len(E), 'insertions:', 'ok' if ok else 'WRONG'); sys.exit(not ok)
