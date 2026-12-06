"""V11 submission base + verified V19 analysis + correctly sourced opinion notes."""
import copy
import hashlib
import io
import json
from pathlib import Path
import re
import sys
import zipfile
from lxml import etree
from docx import Document
from openpyxl import load_workbook
from PIL import Image
from document_patch import patch_analysis,protected_digest

ROOT=Path(__file__).resolve().parent
V19=ROOT.parent/'V19_最终工作区'
BASE=Path('E:/RIVER/V11_三源核验终验版.zip')
OUT=ROOT.parent/'V20_V11融合最终提交版.zip'
NODES=['2025.5.10','2025.5.18','2025.5.30','2025.6.9','2025.6.17','2025.6.29','2025.7.9','2025.7.17']
X='http://schemas.openxmlformats.org/spreadsheetml/2006/main'

def opinion_note(event,texts):
    """Use a title and medium from one actually linked opinion document."""
    for name in event.get('source_links',{}).get('opinion',[]):
        raw=texts.get(name,'')
        title=re.search(r'标题[:：]([^\r\n]+)',raw)
        body=re.search(r'正文[:：]([\s\S]*?)(?:主题词[:：]|$)',raw)
        if not title or not body:continue
        media=re.search(r'据([^，,。；;\r\n]{2,30}?)(?:报道|消息|表示|称)',body[1])
        label='编队关联舆情' if event.get('fleet') else '关联舆情'
        return f"{label}：{media[1].strip() if media else '媒体未注明'}；{title[1].strip()}；证据{event['id']}"
    return f"{'编队成员独立舆情' if event.get('fleet') else '关联舆情'}未确认；证据{event['id']}"

def _rows(raw):
    w=load_workbook(io.BytesIO(raw),data_only=True,read_only=True)
    result={s:list(w[s].values) for s in w.sheetnames};w.close();return result

def patch_notes(raw,notes):
    result=io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(raw)) as old,zipfile.ZipFile(result,'w') as new:
        for info in old.infolist():
            payload=old.read(info.filename)
            if info.filename in notes:
                xml=etree.fromstring(payload)
                cells={c.get('r'):c for c in xml.findall('.//{'+X+'}c')}
                for address,value in notes[info.filename].items():
                    cell=cells[address]
                    for child in list(cell):cell.remove(child)
                    cell.set('t','inlineStr')
                    text=etree.SubElement(etree.SubElement(cell,'{'+X+'}is'),'{'+X+'}t')
                    text.text=value
                payload=etree.tostring(xml,encoding='UTF-8')
            new.writestr(info,payload)
    return result.getvalue()

def run():
    history=json.loads((V19/'artifacts/v19_run/history.json').read_text('utf-8'))
    by_id={e['id']:e for e in history}
    checks=[];modified_notes=0;core_compared=0;updated={}
    with zipfile.ZipFile(BASE) as old:
        files=[i for i in old.infolist() if not i.is_dir()]
        if len(files)!=48 or old.testzip():raise ValueError('invalid V11 archive')
        for stamp in NODES:
            iso='-'.join([stamp.split('.')[0]]+[v.zfill(2) for v in stamp.split('.')[1:]])
            analysis=json.loads((V19/'artifacts/v19_run/analysis'/f'{iso}.json').read_text('utf-8'))
            if analysis['node']!=iso or any(e['date']>iso for e in analysis['events']+analysis['background_events']):raise ValueError('future evidence')
            docname=stamp+'/'+stamp+'日报.docx'
            revised=patch_analysis(old.read(docname),analysis['paragraphs'])
            if protected_digest(old.read(docname))!=protected_digest(revised):raise ValueError('non-analysis DOCX mutation')
            doc=Document(io.BytesIO(revised))
            if len(doc.inline_shapes)!=4 or len(doc.tables)!=2:raise ValueError('DOCX figures/tables')
            updated[docname]=revised
            name=stamp+'/'+stamp+'机舰活动明细.xlsx'
            raw=old.read(name);rows=_rows(raw);notes={};context_count=0
            for si,(sheet,kind,col) in enumerate([('飞机','air','P'),('舰艇','ship','K')],1):
                if sheet not in rows:raise ValueError('sheet missing')
                mapping={}
                for ri,row in enumerate(rows[sheet][1:],2):
                    batch=str(row[4 if kind=='air' else 3]);event=by_id[iso+':'+batch]
                    # Notes may change; batch, count, task, country and all other
                    # values must be untouched and match the shared fact history.
                    identity=(row[2],row[3],row[6],row[11],row[12],row[14]) if kind=='air' else (row[1],row[2],row[4],row[6],row[7],row[8])
                    expected=tuple(event[f] for f in ('country','platform','count','direction','area','task'))
                    if identity!=expected:raise ValueError((iso,batch,identity,expected))
                    ref=event
                    if event.get('fleet') and not event['source_links'].get('opinion'):
                        lead=next((e for e in history if e['date']==iso and not e.get('fleet') and e.get('mil_title')==event.get('mil_title')
                                   and all(e.get(f)==event.get(f) for f in ('country','area','start','end','base')) and e['source_links'].get('opinion')),None)
                        if lead:
                            ref=dict(event,source_links=lead['source_links']);context_count+=1
                    texts={}
                    daypath=V19/'task2/数据'/stamp/'网上舆论'
                    for filename in ref['source_links'].get('opinion',[]):
                        texts[filename]=(daypath/filename).read_text('utf-8-sig')
                    mapping[col+str(ri)]=opinion_note(ref,texts)
                notes[f'xl/worksheets/sheet{si}.xml']=mapping
            revised_book=patch_notes(raw,notes)
            final_rows=_rows(revised_book)
            if list(final_rows)!=['飞机','舰艇']:raise ValueError('extra sheets')
            for sheet in rows:
                if len(rows[sheet])!=len(final_rows[sheet]):raise ValueError('row count changed')
                for ri,(a,b) in enumerate(zip(rows[sheet],final_rows[sheet])):
                    if len(a)!=len(b):raise ValueError('columns changed')
                    for ci,(x,y) in enumerate(zip(a,b)):
                        if ri and ci==len(a)-1:
                            modified_notes+=x!=y
                        else:
                            core_compared+=1
                            if x!=y:raise ValueError('field other than note changed')
            # Protect workbook styling, drawings, settings and every other part.
            with zipfile.ZipFile(io.BytesIO(raw)) as b,zipfile.ZipFile(io.BytesIO(revised_book)) as n:
                for member in b.namelist():
                    if member not in notes and b.read(member)!=n.read(member):raise ValueError('workbook formatting changed')
            updated[name]=revised_book
            checks.append({'node':stamp,'stages':len(analysis['stages']),'non_analysis_docx_unchanged':True,
                           'xlsx_only_notes_changed':True,'fleet_context_notes':context_count})
        with zipfile.ZipFile(OUT,'w') as target:
            for info in files:
                payload=updated.get(info.filename,old.read(info.filename))
                target.writestr(info,payload)
                file=ROOT/'artifacts/日报'/info.filename;file.parent.mkdir(parents=True,exist_ok=True);file.write_bytes(payload)
    with zipfile.ZipFile(BASE) as old,zipfile.ZipFile(OUT) as final:
        if final.testzip() or len(final.namelist())!=48 or {n.split('/')[0] for n in final.namelist()}!=set(NODES):raise ValueError('invalid final ZIP')
        for name in final.namelist():
            if name.endswith('.png'):
                if old.read(name)!=final.read(name):raise ValueError('PNG changed')
                with Image.open(io.BytesIO(final.read(name))) as image:image.verify()
    summary={'version':'V20_V11_base_with_verified_analysis','base':str(BASE),'base_sha256':hashlib.sha256(BASE.read_bytes()).hexdigest(),
             'package':str(OUT),'sha256':hashlib.sha256(OUT.read_bytes()).hexdigest(),'bytes':OUT.stat().st_size,
             'files':48,'unchanged_png':32,'notes_corrected':modified_notes,'unchanged_non_note_cells_checked':core_compared,
             'nodes':checks,'official_score':None,'analysis_source':'V19 reviewed, complete background and substantive phase analysis'}
    (ROOT/'artifacts/summary.json').write_text(json.dumps(summary,ensure_ascii=False,indent=2),encoding='utf-8')
    (ROOT.parent/'V20_融合核验结果.json').write_text(json.dumps(summary,ensure_ascii=False,indent=2),encoding='utf-8')
    print(json.dumps(summary,ensure_ascii=False),flush=True)
    return summary

if __name__=='__main__':run()
