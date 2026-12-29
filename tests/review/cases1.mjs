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
const C={
 'same-comment-twice-in-one-copy':[[p(t('One'))+p(t('Two'))],[p(cm(0,t('One')))+p(cm(1,t('Two'))),{comments:[{id:0,a:'Anna',d:D1,t:'OK'},{id:1,a:'Anna',d:D1,t:'OK'}]}]],
 'anonymous-undated-comments-two-people':[[p(t('One'))+p(t('Two'))],[p(cm(0,t('One')))+p(t('Two')),{comments:[{id:0,a:'Author',t:'Delete this'}]}],[p(t('One'))+p(cm(0,t('Two'))),{comments:[{id:0,a:'Author',t:'Delete this'}]}]],
 'reply-to-second-of-identical':[[p(t('One'))+p(t('Two'))],[p(cm(0,t('One')))+p(cm(1,cm(2,t('Two')))),{comments:[{id:0,a:'Anna',d:D1,t:'OK'},{id:1,a:'Anna',d:D1,t:'OK'},{id:2,a:'Bert',d:D2,t:'why?',par:1}]}]],
 'original-comment-resolved-in-copy':[[p(cm(0,t('One'))),{comments:[{id:0,a:'Boss',d:D1,t:'check'}]}],[p(cm(0,t('One'))),{comments:[{id:0,a:'Boss',d:D1,t:'check',done:1}]}]],
 'original-comment-deleted-in-copy':[[p(cm(0,t('One'))),{comments:[{id:0,a:'Boss',d:D1,t:'check'}]}],[p(t('One'))]],
 'original-comment-edited-in-copy':[[p(cm(0,t('One'))),{comments:[{id:0,a:'Boss',d:D1,t:'check'}]}],[p(cm(0,t('One'))),{comments:[{id:0,a:'Boss',d:D1,t:'check it'}]}]],
 'B-deletes-As-insertion':[[p(t('One two'))],[p(t('One ')+ins('Anna','big ')+t('two'))],[p(t('One ')+`<w:ins${at('Anna',D1)}>${del('Bert','big ',D2)}</w:ins>`+t('two'))]],
 'B-deletes-part-of-As-insertion':[[p(t('One two'))],[p(t('One ')+ins('Anna','big red ')+t('two'))],[p(t('One ')+ins('Anna','big ')+`<w:ins${at('Anna',D1)}>${del('Bert','red ',D2)}</w:ins>`+t('two'))]],
 'B-inserts-inside-As-insertion':[[p(t('One two'))],[p(t('One ')+ins('Anna','big red ')+t('two'))],[p(t('One ')+ins('Anna','big ')+ins('Bert','dark ',D2)+ins('Anna','red ')+t('two'))]],
 'B-inserts-before-As-insertion':[[p(t('One two'))],[p(t('One ')+ins('Anna','big ')+t('two'))],[p(t('One ')+ins('Bert','very ',D2)+ins('Anna','big ')+t('two'))]],
 'chain-of-three':[[p(t('One two'))],[p(t('One ')+ins('Anna','a ')+t('two'))],[p(t('One ')+ins('Anna','a ')+ins('Bert','b ',D2)+t('two'))],[p(t('One ')+ins('Anna','a ')+ins('Bert','b ',D2)+ins('Cleo','c ',D2)+t('two'))]],
 'B-on-A-undated':[[p(t('One two'))],[p(t('One ')+ins('Author','big ','')+t('two'))],[p(t('One ')+ins('Author','big ','')+t('two')+ins('Author',' end',''))]],
 'later-version-same-minute':[[p(t('One two'))],[p(t('One ')+ins('Anna','big ')+t('two'))],[p(t('One ')+ins('Anna','big and red ')+t('two'))]],
 'later-version-same-minute-masked':[[p(t('One two'))+p(t('X'))],[p(t('One ')+ins('Anna','big ')+t('two'))+p(t('X')+ins('Anna','12345678901234567890'))],[p(t('One ')+ins('Anna','big and red ')+t('two'))+p(t('X'))]],
 'inserted-paragraph-before-table':[[p(t('One'))+tbl(tc(p(t('cell'))))+p(t('End'))],[p(t('One'))+p(ins('Anna','New paragraph'),mk('ins','Anna'))+tbl(tc(p(t('cell'))))+p(t('End'))]],
 'deletion-by-B-in-row-inserted-by-A':[[p(t('One'))+tbl(tc(p(t('cell'))))+p(t('End'))],[p(t('One'))+`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="100"/></w:tblGrid><w:tr>${tc(p(t('cell')))}</w:tr><w:tr><w:trPr><w:ins${at('Anna',D1)}/></w:trPr>${tc(p(ins('Anna','keep ')+`<w:ins${at('Anna',D1)}>${del('Bert','drop',D2)}</w:ins>`+ins('Bert',' bert text',D2)))}</w:tr></w:tbl>`+p(t('End'))]],
 'inserted-hyperlink':[[p(t('One'))],[p(t('One')+`<w:hyperlink r:id="rL">${ins('Anna',' link')}</w:hyperlink>`),{links:1}]],
 'inserted-section-break':[[p(t('One'))+p(t('Two'))],[p(t('One'))+p('',`${mk('ins','Anna')}<w:sectPr><w:pgSz w:w="100" w:h="50" w:orient="landscape"/></w:sectPr>`)+p(t('Two'))]],
 'inserted-numbered-paragraph':[[p(t('One'))+p(t('Two'))],[p(t('One'))+p(ins('Anna','Item'),`<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>${mk('ins','Anna')}`)+p(t('Two')),{num:1}]],
 'untracked-header-and-footnote':[[p(t('One')+'<w:r><w:footnoteReference w:id="1"/></w:r>'),{header:'Draft',foot:'old note'}],[p(t('One')+'<w:r><w:footnoteReference w:id="1"/></w:r>'+ins('Anna',' x')),{header:'FINAL',foot:'new note'}]],
 'comment-over-table-and-paragraphs':[[p(t('One'))+tbl(tc(p(t('cell'))))+p(t('End'))],[p(`<w:commentRangeStart w:id="0"/>`+t('One'))+tbl(tc(p(t('cell'))))+p(t('End')+`<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>`),{comments:[{id:0,a:'Anna',d:D1,t:'all'}]}]],
 'repeated-paragraphs-untracked':[[p(t('Yes'))+p(t('Yes'))+p(t('Yes'))+p(t('End'))],[p(t('Yes'))+p(t('YES!'))+p(cm(0,t('Yes')))+p(t('End')),{comments:[{id:0,a:'Anna',d:D1,t:'third'}]}]],
 'reply-to-original-comment':[[p(cm(0,t('One'))),{comments:[{id:0,a:'Boss',d:D1,t:'check'}]}],[p(cm(0,cm(1,t('One')))),{comments:[{id:0,a:'Boss',d:D1,t:'check'},{id:1,a:'Anna',d:D2,t:'done',par:0}]}]],
 'both-delete-same':[[p(t('One two'))],[p(t('One')+del('Anna',' two'))],[p(t('One')+del('Bert',' two',D2))]],
};
export { C as cases };
