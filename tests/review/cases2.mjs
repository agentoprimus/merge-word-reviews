// Small cases found by the outside review. Run them with: node tests/cases.mjs
import { zipSync, strToU8 } from 'fflate';
const NS='xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"';
const R='http://schemas.openxmlformats.org/officeDocument/2006/relationships',CT='application/vnd.openxmlformats-officedocument.wordprocessingml.';
export function doc(body,{comments=[],header,foot,num,links}={}){
 const f={}; let types='',rel=`<Relationship Id="rId1" Type="${R}/styles" Target="styles.xml"/>`; const add=(n,ct,ty,x)=>{f['word/'+n]=x;types+=`<Override PartName="/word/${n}" ContentType="${ct}"/>`;rel+=`<Relationship Id="r${n}" Type="${ty}" Target="${n}"/>`};
 if(comments.length){add('comments.xml',CT+'comments+xml',R+'/comments',`<w:comments ${NS}>`+comments.map(c=>`<w:comment w:id="${c.id}" w:author="${c.a}"${c.d?` w:date="${c.d}"`:''} w:initials="X"><w:p w14:paraId="${c.p||'2000000'+c.id}"><w:r><w:t>${c.t}</w:t></w:r></w:p></w:comment>`).join('')+'</w:comments>');
 add('commentsExtended.xml',CT+'commentsExtended+xml','http://schemas.microsoft.com/office/2011/relationships/commentsExtended',`<w15:commentsEx xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml">`+comments.map(c=>`<w15:commentEx w15:paraId="${c.p||'2000000'+c.id}"${c.par!=null?` w15:paraIdParent="2000000${c.par}"`:''} w15:done="${c.done?1:0}"/>`).join('')+'</w15:commentsEx>')}
 if(header)add('header1.xml',CT+'header+xml',R+'/header',`<w:hdr ${NS}><w:p><w:r><w:t>${header}</w:t></w:r></w:p></w:hdr>`);
 if(foot)add('footnotes.xml',CT+'footnotes+xml',R+'/footnotes',`<w:footnotes ${NS}><w:footnote w:id="1"><w:p><w:r><w:t>${foot}</w:t></w:r></w:p></w:footnote></w:footnotes>`);
 if(num)add('numbering.xml',CT+'numbering+xml',R+'/numbering',`<w:numbering ${NS}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`);
 if(links)rel+=`<Relationship Id="rL" Type="${R}/hyperlink" Target="http://x.example" TargetMode="External"/>`;
 f['word/styles.xml']=`<w:styles ${NS}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>`;
 f['[Content_Types].xml']=`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="${CT}document.main+xml"/><Override PartName="/word/styles.xml" ContentType="${CT}styles+xml"/>${types}</Types>`;
 f['_rels/.rels']=`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`;
 f['word/_rels/document.xml.rels']=`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel}</Relationships>`;
 f['word/document.xml']=`<w:document ${NS}><w:body>${body}<w:sectPr/></w:body></w:document>`;
 return zipSync(Object.fromEntries(Object.entries(f).map(([k,v])=>[k,strToU8(v)])));}
export const D1='2026-12-01T10:00:00Z',D2='2026-12-02T11:00:00Z'; let id=900;
export const t=s=>`<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`, dt=s=>`<w:r><w:delText xml:space="preserve">${s}</w:delText></w:r>`;
const at=(a,d)=>` w:id="${id++}" w:author="${a}"${d?` w:date="${d}"`:''}`;
export const ins=(a,s,d=D1)=>`<w:ins${at(a,d)}>${s[0]==='<'?s:t(s)}</w:ins>`, del=(a,s,d=D1)=>`<w:del${at(a,d)}>${s[0]==='<'?s:dt(s)}</w:del>`;
export const mk=(k,a,d=D1)=>`<w:rPr><w:${k}${at(a,d)}/></w:rPr>`, p=(x,pr='')=>`<w:p>${pr?`<w:pPr>${pr}</w:pPr>`:''}${x}</w:p>`;
export const cm=(i,x)=>`<w:commentRangeStart w:id="${i}"/>${x}<w:commentRangeEnd w:id="${i}"/><w:r><w:commentReference w:id="${i}"/></w:r>`;
export const tbl=(...rows)=>`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid>${rows.map(r=>`<w:tr>${r}</w:tr>`).join('')}</w:tbl>`, tc=x=>`<w:tc><w:tcPr/>${x}</w:tc>`;
const A=`<w:trPr><w:ins${at('Anna',D1)}/></w:trPr>`, G='<w:tblGrid><w:gridCol w:w="100"/></w:tblGrid>';
const fld=(c,x)=>`<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${c} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${x}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const sdt=x=>`<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent>${x}</w:sdtContent></w:sdt>`;
const two=[p(t('One'))+p(t('Two'))];
const C={
 'inserted-paragraph-at-end-of-cell':[[tbl(tc(p(t('a')))+tc(p(t('b'))))+p(t('End'))],[tbl(tc(p(t('a'))+p(ins('Anna','new'),mk('ins','Anna')))+tc(p(t('b'))))+p(t('End'))]],
 'inserted-paragraph-at-end-of-body':[two,[two[0]+p(ins('Anna','new last'),mk('ins','Anna'))]],
 'inserted-table-between':[two,[p(t('One'))+`<w:tbl><w:tblPr/>${G}<w:tr>${A}${tc(p(ins('Anna','cell'),mk('ins','Anna')))}</w:tr></w:tbl>`+p('',mk('ins','Anna'))+p(t('Two'))]],
 'comment-in-inserted-row':[[tbl(tc(p(t('a'))))+p(t('End'))],[`<w:tbl><w:tblPr/>${G}<w:tr>${tc(p(t('a')))}</w:tr><w:tr>${A}${tc(p(cm(0,ins('Anna','cell'))))}</w:tr></w:tbl>`+p(t('End')),{comments:[{id:0,a:'Bert',d:D2,t:'in row'}]}]],
 'moved-paragraph':[[p(t('One'))+p(t('Two'))+p(t('Three'))],[p(`<w:moveFromRangeStart w:id="50" w:author="Anna" w:date="${D1}" w:name="m1"/><w:moveFrom${at('Anna',D1)}>${t('One')}</w:moveFrom>`,mk('moveFrom','Anna'))+'<w:moveFromRangeEnd w:id="50"/>'+p(t('Two'))+`<w:moveToRangeStart w:id="51" w:author="Anna" w:date="${D1}" w:name="m1"/>`+p(`<w:moveTo${at('Anna',D1)}>${t('One')}</w:moveTo>`,mk('moveTo','Anna'))+'<w:moveToRangeEnd w:id="51"/>'+p(t('Three'))]],
 'inline-sdt-insert-inside-and-break':[[p(t('X ')+sdt(t('field text'))+t(' Y'))],[p(t('X ')+sdt(t('field')+ins('Anna',' MORE')+t(' text')+ins('Anna',' ATEND'))+t(' Y'))]],
 'inserted-content-control':[[p(t('X'))],[p(t('X')+sdt(ins('Anna','controlled')))]],
 'insert-ref-field':[[p(t('X'))],[p(t('X')+ins('Anna',fld('REF a',t('3'))))]],
 'untracked-field-update':[[p(t('Page ')+fld('PAGEREF x',t('3'))+t(' here'))],[p(t('Page ')+fld('PAGEREF x',t('4'))+t(' here')+ins('Anna',' add'))]],
 'delete-whole-link-field':[[p(t('See ')+fld('HYPERLINK "http://x"',t('site'))+t(' now'))],[p(t('See ')+del('Anna',`<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:delInstrText> HYPERLINK "http://x" </w:delInstrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${dt('site')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`)+t(' now'))]],
 'same-comment-on-copy-resolved-later':[two,[p(cm(0,t('One')))+p(t('Two')),{comments:[{id:0,a:'Anna',d:D1,t:'q'}]}],[p(cm(0,t('One')))+p(t('Two')),{comments:[{id:0,a:'Anna',d:D1,t:'q',done:1}]}]],
 'one-comment-whole-paragraph-inserted':[two,[p(t('One'))+p(cm(0,ins('Anna','mid')),mk('ins','Anna'))+p(t('Two')),{comments:[{id:0,a:'Anna',d:D1,t:'q'}]}]],
 'text-box-insert':[[p(t('X')+'<w:r><w:pict><w:txbxContent>'+p(t('box'))+'</w:txbxContent></w:pict></w:r>')],[p(t('X')+'<w:r><w:pict><w:txbxContent>'+p(t('box')+ins('Anna',' more'))+'</w:txbxContent></w:pict></w:r>'+ins('Anna',' after'))]],
 'last-paragraph-section-delete-mark':[[p(t('One'),'<w:sectPr/>')+p(t('Two'))],[p(del('Anna','One'),mk('del','Anna')+'<w:sectPr/>')+p(t('Two'))]],
 'base-identical-comments-ids-collide':[[p(cm(5,t('One')))+p(cm(3,t('Two'))),{comments:[{id:5,a:'B',d:D1,t:'OK'},{id:3,a:'B',d:D1,t:'OK'}]}],[p(cm(5,t('One')))+p(cm(3,t('Two'))+ins('Anna','x')),{comments:[{id:5,a:'B',d:D1,t:'OK'},{id:3,a:'B',d:D1,t:'OK'}]}],[p(cm(5,cm(6,t('One'))))+p(cm(3,cm(7,t('Two')))),{comments:[{id:5,a:'B',d:D1,t:'OK'},{id:3,a:'B',d:D1,t:'OK'},{id:6,a:'A',d:D1,t:'n1'},{id:7,a:'A',d:D1,t:'n2'}]}]],
};
export { C as cases };
