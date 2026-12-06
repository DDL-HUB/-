"""Replace chapter two while preserving every other DOCX part and body element."""
import copy
import hashlib
import io
import zipfile
from lxml import etree

W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS={'w':W}
START='二、重点态势分析'
END='三、外（台）机舰活动情况'

def _bounds(root):
    body=root.find('w:body',NS)
    if body is None:raise ValueError('missing document body')
    labels=[''.join(e.itertext()) if False else ''.join(e.xpath('.//w:t/text()',namespaces=NS)) for e in body]
    if labels.count(START)!=1 or labels.count(END)!=1:raise ValueError('ambiguous/missing chapter boundaries')
    a,b=labels.index(START),labels.index(END)
    if a>=b or any(e.tag!='{'+W+'}p' for e in list(body)[a+1:b]):raise ValueError('unsupported analysis body structure')
    return body,a,b

def protected_digest(raw):
    with zipfile.ZipFile(io.BytesIO(raw)) as z:
        root=etree.fromstring(z.read('word/document.xml'))
        body,a,b=_bounds(root)
        for child in list(body)[a+1:b]:body.remove(child)
        h=hashlib.sha256(etree.tostring(root,method='c14n'))
        for name in sorted(z.namelist()):
            if name!='word/document.xml':h.update(name.encode());h.update(z.read(name))
        return h.hexdigest()

def patch_analysis(raw,paragraphs):
    if not paragraphs or any(not isinstance(p,str) or not p.strip() for p in paragraphs):raise ValueError('empty/malformed analysis')
    with zipfile.ZipFile(io.BytesIO(raw)) as source:
        root=etree.fromstring(source.read('word/document.xml'))
        body,a,b=_bounds(root)
        old=list(body)[a+1:b]
        prototype=old[0] if old else body[a]
        ppr=prototype.find('w:pPr',NS)
        rpr=prototype.find('w:r/w:rPr',NS)
        for child in old:body.remove(child)
        for i,text in enumerate(paragraphs,a+1):
            p=etree.Element('{'+W+'}p')
            if ppr is not None:p.append(copy.deepcopy(ppr))
            r=etree.SubElement(p,'{'+W+'}r')
            if rpr is not None:r.append(copy.deepcopy(rpr))
            t=etree.SubElement(r,'{'+W+'}t');t.text=text
            body.insert(i,p)
        payload=etree.tostring(root,encoding='UTF-8',xml_declaration=True,standalone=True)
        out=io.BytesIO()
        with zipfile.ZipFile(out,'w') as target:
            for info in source.infolist():target.writestr(info,payload if info.filename=='word/document.xml' else source.read(info.filename))
    result=out.getvalue()
    if protected_digest(raw)!=protected_digest(result):raise ValueError('content outside chapter two changed')
    return result
