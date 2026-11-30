#!/usr/bin/env python3
"""Build a DOCX from explicit report data and a compatible DOTX. No Word required."""
import argparse
import hashlib
import io
import json
import re
import sys
import tempfile
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from urllib.parse import urlsplit

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Emu
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from lxml import etree

ROOT = Path(__file__).resolve().parents[1]
DEFAULT = ROOT / 'assets' / 'default.dotx'
STYLES = {'normal':'a1','h1':'1','h2':'21','h3':'31','heading':'ReportUnnumberedHeading','image':'ReportFigure','fig':'ReportFigureCaption','tab':'ReportTableCaption','cell':'ReportTableText','eq':'ReportEquation','bib':'ReportBibliography','cite':'ReportCitation','table':'ReportTable','header':'a5'}
TOKEN = re.compile(r'\[\[(cite|fig|tab|eq|sec):([A-Za-z][A-Za-z0-9_-]{0,79})\]\]')
CITE_GROUP = re.compile(r'\[\[cite:[A-Za-z][A-Za-z0-9_-]{0,79}\]\](?:[ \t]*\[\[cite:[A-Za-z][A-Za-z0-9_-]{0,79}\]\])+')
KEY = re.compile(r'[A-Za-z][A-Za-z0-9_-]{0,79}\Z')
NS = {'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
LABELS = {'fig':'图 ', 'tab':'表 ', 'eq':'式 ', 'sec':'第 '}
SEQ = {'fig':'Figure','tab':'Table','eq':'Equation'}

def need(condition, message):
    if not condition:
        raise ValueError(message)

def read_json(path):
    return json.loads(Path(path).read_text(encoding='utf-8-sig'))

def valid_text(v, where, allow_empty=False):
    need(isinstance(v,str) and (allow_empty or v.strip()), f'{where}: expected text')
    need(not any(ord(c)<32 and c not in '\n\t' for c in v), f'{where}: invalid control character')
    return v

def keys(obj, required, optional, where):
    need(isinstance(obj,dict), f'{where}: expected object')
    need(set(required)<=obj.keys() and obj.keys()<=set(required)|set(optional), f'{where}: unexpected or missing keys: {set(obj)^set(required)}')

def check_key(k):
    need(isinstance(k,str) and KEY.fullmatch(k), f'Invalid ID: {k!r}')

def bookmark(kind,k):
    return 'wr_'+kind+'_'+hashlib.sha256(k.encode()).hexdigest()[:24]

def tokens(text):
    valid_text(text,'content',True)
    remainder=TOKEN.sub('',text)
    need('[[' not in remainder and ']]' not in remainder, f'Malformed reference token: {text}')
    # Numeric square brackets are reserved in prose; use explicit IDs.
    need(not re.search(r'\[\s*\d+(?:\s*[,，;；–—-]\s*\d+)*\s*(?:[，,][^\]]*)?\]',remainder), f'Static citation in content: {text}')
    return [(m.group(1),m.group(2)) for m in TOKEN.finditer(text)]

def sorted_citations(text, targets):
    """Sort only a contiguous cluster, never references separated by prose or punctuation."""
    def sort_group(m):
        ids=[k for _,k in tokens(m.group())]
        ids=sorted(ids,key=lambda k:int(targets['cite',k][1:-1]))
        return ''.join('[[cite:'+k+']]' for k in ids)
    return CITE_GROUP.sub(sort_group,text)

def inline_texts(data):
    for b in data['blocks']:
        t=b['type']
        if t in ('paragraph','unnumbered'): yield b['text']
        elif t in ('figure','table'):
            yield b['caption']
            if t=='table':
                for row in b['rows']: yield from row

def math_check(x, depth=0):
    need(depth<20,'Equation nesting too deep')
    if isinstance(x,str):
        valid_text(x,'math text'); need(not any(c in x for c in '\t\n'),'Math text cannot contain tabs or newlines'); return
    if isinstance(x,list):
        need(bool(x),'Empty math sequence')
        for y in x: math_check(y,depth+1)
        return
    need(isinstance(x,dict) and len(x)==1,'Expected math text, sequence or single operator')
    op,args=next(iter(x.items()))
    need(op in {'frac','sup','sub','sqrt'},f'Unsupported math operator: {op}')
    if op=='sqrt': math_check(args,depth+1)
    else:
        need(isinstance(args,list) and len(args)==2,f'{op}: expected two operands')
        for y in args: math_check(y,depth+1)

def plan(data, base):
    """Resolve all IDs, order citations, reject invalid inputs before writing."""
    keys(data,['blocks'],['title','toc','header','references'],'report')
    for k in ('title','header'):
        if k in data:
            valid_text(data[k],k,True); need(not tokens(data[k]),f'{k}: references not supported')
    need(type(data.get('toc',True)) is bool,'toc must be boolean')
    refs=data.get('references',{}); need(isinstance(refs,dict),'references must be an object')
    for k,v in refs.items():
        check_key(k); keys(v,['text'],['url'],f'reference {k}'); valid_text(v['text'],k)
        need(not re.match(r'^\s*\[\d+\]',v['text']),'Reference text must omit its number')
        if 'url' in v:
            valid_text(v['url'],'url'); u=urlsplit(v['url']); need(u.scheme in ('http','https') and u.netloc,'Only HTTP(S) reference links allowed')
    need(isinstance(data['blocks'],list) and data['blocks'],'blocks must be a nonempty list')
    targets={}; order=[]; uses=[]; counters={'fig':0,'tab':0,'eq':0}; h=[0,0,0]; last=0
    def target(kind,k,value):
        check_key(k); need((kind,k) not in targets,f'Duplicate ID: {kind}:{k}'); targets[kind,k]=value
    def scan(t):
        for kind,k in tokens(t):
            uses.append((kind,k))
            if kind=='cite' and k not in order: order.append(k)
    for i,b in enumerate(data['blocks']):
        need(isinstance(b,dict),f'Block {i}: expected object'); t=b.get('type'); where=f'block {i} ({t})'
        if t=='heading':
            keys(b,['type','level','id','text'],[],where); lev=b['level']; need(type(lev) is int and 1<=lev<=3 and lev<=last+1,f'{where}: invalid/skipped heading level'); last=lev
            h[lev-1]+=1; h[lev:]=[0]*(3-lev); target('sec',b['id'],'.'.join(map(str,h[:lev]))); valid_text(b['text'],where); need(not tokens(b['text']), 'Heading references unsupported'); need(not re.match(r'^\s*\d+(?:\.\d+)*\s+',b['text']),'Do not type heading numbers')
        elif t in ('paragraph','unnumbered'):
            keys(b,['type','text'],[],where); valid_text(b['text'],where); scan(b['text'])
        elif t=='figure':
            keys(b,['type','id','path','caption'],['width_cm','alt'],where); valid_text(b['path'],where); valid_text(b['caption'],where); need(not re.match(r'^\s*图\s*\d+',b['caption']),'Do not type figure numbers')
            rel=Path(b['path']); need(not rel.is_absolute(),'Figure path must be relative to input JSON'); path=(base/rel).resolve(); need(path.is_relative_to(base.resolve()) and path.is_file() and path.suffix.lower() in ('.png','.jpg','.jpeg'),f'Invalid or missing image: {path}')
            width=b.get('width_cm',12); need(type(width) in (float,int) and 0<width<=30,'Invalid image width'); counters['fig']+=1; target('fig',b['id'],str(counters['fig'])); scan(b['caption'])
        elif t=='table':
            keys(b,['type','id','caption','rows'],[],where); valid_text(b['caption'],where); need(not re.match(r'^\s*表\s*\d+',b['caption']),'Do not type table numbers'); counters['tab']+=1; target('tab',b['id'],str(counters['tab'])); scan(b['caption'])
            rows=b['rows']; need(isinstance(rows,list) and len(rows)>=2 and isinstance(rows[0],list) and 1<=len(rows[0])<=20,'Table requires header and at least one data row (1–20 columns)')
            for row in rows:
                need(isinstance(row,list) and len(row)==len(rows[0]),'Nonrectangular table')
                for cell in row: scan(cell)
        elif t=='equation':
            keys(b,['type','id','math'],[],where); math_check(b['math']); counters['eq']+=1; target('eq',b['id'],str(counters['eq']))
        else: raise ValueError(f'{where}: unsupported block type')
    for i,k in enumerate(order,1):
        need(k in refs,f'Unknown reference: {k}'); target('cite',k,f'[{i}]')
    need(set(refs)==set(order),f'Uncited bibliography entries: {sorted(set(refs)-set(order))}')
    for kind,k in uses: need((kind,k) in targets,f'Unknown target: {kind}:{k}')
    need(not data.get('toc',True) or any(k[0]=='sec' for k in targets),'TOC requires numbered headings')
    return targets,order,[u for text in inline_texts(data) for u in tokens(sorted_citations(text,targets))]

def template_bytes(path):
    # DOTX and DOCX differ in package main-part content type. Keep every other
    # part; correct the integer lexical representation of half-point sizes.
    out=io.BytesIO()
    with ZipFile(path) as src, ZipFile(out,'w',ZIP_DEFLATED) as dst:
        for name in src.namelist():
            content=src.read(name)
            if name=='[Content_Types].xml':
                content=content.replace(b'application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml',b'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml')
            if name=='word/styles.xml':
                content=re.sub(rb'(<w:sz(?:Cs)? w:val="\d+)\.0"',rb'\1"',content)
            dst.writestr(name,content)
    out.seek(0); return out

def elem(tag, **attrs):
    node=OxmlElement(tag)
    for key,value in attrs.items(): node.set(qn(key.replace('_',':',1)),str(value))
    return node

def text_run(p,text,citation=False):
    r=p.add_run(text)
    if citation: r.style=next(s for s in p.part.document.styles if s.style_id==STYLES['cite']); r.font.superscript=True
    return r

def field(p, code, result, citation=False):
    # Complex field, not a plain hyperlink or a static number. Cached values
    # are initialized independently of a pagination engine.
    for node in [elem('w:fldChar',w_fldCharType='begin'),elem('w:instrText'),elem('w:fldChar',w_fldCharType='separate'),elem('w:t'),elem('w:fldChar',w_fldCharType='end')]:
        r=text_run(p,'',citation)
        if node.tag==qn('w:instrText'):
            node.text=' '+code+' '; node.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
        elif node.tag==qn('w:t'): node.text=result
        r._r.append(node)

def add_inline(p,text,targets):
    text=sorted_citations(text,targets)
    at=0
    for m in TOKEN.finditer(text):
        text_run(p,text[at:m.start()]); kind,k=m.groups(); value=targets[kind,k]; bm=bookmark(kind,k)
        if kind=='cite': field(p,f'REF {bm} \\n \\h \\* CHARFORMAT',value,True)
        elif kind=='sec':
            text_run(p,'第 '); field(p,f'REF {bm} \\w \\h',value); text_run(p,' 节')
        else:
            if kind=='eq': text_run(p,'式 ')
            field(p,f'REF {bm} \\h',('('+value+')') if kind=='eq' else LABELS[kind]+value)
        at=m.end()
    text_run(p,text[at:])

class Builder:
    def __init__(self, data, base, template):
        self.data=data; self.base=base; self.targets,self.order,self.uses=plan(data,base)
        self.doc=Document(template_bytes(template)); self.i=0
        # Template is an interface; fail rather than silently synthesize styles.
        for sid in STYLES.values(): need(any(s.style_id==sid for s in self.doc.styles),f'Missing template style ID {sid}')
        for s in ['TOC1','TOC2','TOC3']: need(any(x.style_id==s for x in self.doc.styles),f'Missing template style {s}')
        body=self.doc._element.body
        for child in list(body):
            if child.tag!=qn('w:sectPr'): body.remove(child)
    def style(self,key): return next(s for s in self.doc.styles if s.style_id==STYLES[key])
    def p(self,style): return self.doc.add_paragraph(style=self.style(style))
    def begin(self,p,kind,k):
        self.i+=1; p._p.append(elem('w:bookmarkStart',w_id=self.i,w_name=bookmark(kind,k))); return self.i
    def end(self,p,i): p._p.append(elem('w:bookmarkEnd',w_id=i))
    def caption(self,kind,b):
        p=self.p(kind); i=self.begin(p,kind,b['id']); text_run(p,LABELS[kind]); field(p,f'SEQ {SEQ[kind]} \\* ARABIC',self.targets[kind,b['id']]); self.end(p,i); text_run(p,' '); add_inline(p,b['caption'],self.targets); return p
    def build(self):
        d=self.data
        if d.get('header'):
            p=self.doc.sections[0].header.paragraphs[0]; p.clear(); p.style=self.style('header'); p.add_run(d['header'])
        if d.get('title'): self.p('heading').add_run(d['title'])
        if d.get('toc',True):
            self.p('heading').add_run('目录'); p=self.p('heading'); field(p,'TOC \\o "1-2" \\h \\z \\u','请在 Word 中更新整个目录。'); p.paragraph_format.keep_with_next=False
        for b in d['blocks']:
            t=b['type']
            if t=='heading':
                p=self.p('h'+str(b['level'])); i=self.begin(p,'sec',b['id']); p.add_run(b['text']); self.end(p,i)
            elif t in ('paragraph','unnumbered'):
                add_inline(self.p('normal' if t=='paragraph' else 'heading'),b['text'],self.targets)
            elif t=='figure':
                p=self.p('image'); section=self.doc.sections[0]; width=section.page_width-section.left_margin-section.right_margin
                shape=p.add_run().add_picture(str((self.base/b['path']).resolve()),width=min(Cm(b.get('width_cm',12)),width)); maxheight=section.page_height-section.top_margin-section.bottom_margin-Cm(3)
                if shape.height>maxheight:
                    shape.width=Emu(int(shape.width*maxheight/shape.height)); shape.height=Emu(maxheight)
                shape._inline.docPr.set('descr',b.get('alt',b['caption'])); self.caption('fig',b)
            elif t=='table':
                self.caption('tab',b); tbl=self.doc.add_table(rows=len(b['rows']),cols=len(b['rows'][0])); tbl.style=self.style('table'); tbl.alignment=WD_TABLE_ALIGNMENT.CENTER; tbl.autofit=False
                for i,row in enumerate(tbl.rows):
                    trpr=row._tr.get_or_add_trPr(); trpr.append(elem('w:cantSplit'))
                    if i==0: trpr.append(elem('w:tblHeader'))
                    for j,cell in enumerate(row.cells):
                        cell.vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER; p=cell.paragraphs[0]; p.style=self.style('cell'); add_inline(p,b['rows'][i][j],self.targets)
                        if i==0: p.paragraph_format.keep_with_next=True
            elif t=='equation':
                p=self.p('eq'); p.add_run('\t'); om=elem('m:oMath'); math_emit(om,b['math']); p._p.append(om); p.add_run('\t'); i=self.begin(p,'eq',b['id']); p.add_run('('); field(p,'SEQ Equation \\* ARABIC',self.targets['eq',b['id']]); p.add_run(')'); self.end(p,i)
        if self.order:
            self.p('heading').add_run('参考文献')
            for k in self.order:
                p=self.p('bib'); i=self.begin(p,'cite',k); ref=d['references'][k]; p.add_run(ref['text']);
                if 'url' in ref:
                    p.add_run(' '); h=elem('w:hyperlink',r_id=p.part.relate_to(ref['url'],RT.HYPERLINK,is_external=True)); r=elem('w:r'); txt=elem('w:t'); txt.text='原文链接'; r.append(txt); h.append(r); p._p.append(h)
                self.end(p,i)
        return self.doc

def math_emit(parent,x):
    if isinstance(x,str):
        r=elem('m:r'); rp=elem('m:rPr'); rp.append(elem('m:sty',m_val='p')); r.append(rp); wp=elem('w:rPr'); wp.append(elem('w:rFonts',w_ascii='Times New Roman',w_hAnsi='Times New Roman',w_eastAsia='宋体',w_cs='Times New Roman')); wp.append(elem('w:b',w_val='0')); wp.append(elem('w:bCs',w_val='0')); r.append(wp); t=elem('m:t'); t.text=x; t.set('{http://www.w3.org/XML/1998/namespace}space','preserve'); r.append(t); parent.append(r)
    elif isinstance(x,list):
        for y in x: math_emit(parent,y)
    else:
        op,args=next(iter(x.items())); tag,children={'frac':('m:f',('m:num','m:den')),'sup':('m:sSup',('m:e','m:sup')),'sub':('m:sSub',('m:e','m:sub')),'sqrt':('m:rad',('m:e',))}[op]; node=elem(tag)
        if op=='sqrt':
            pr=elem('m:radPr'); pr.append(elem('m:degHide',m_val='1')); node.append(pr); node.append(elem('m:deg')); args=[args]
        for tag,y in zip(children,args):
            child=elem(tag); math_emit(child,y); node.append(child)
        parent.append(node)

def generate(source, output, template=DEFAULT):
    source=Path(source).resolve(); output=Path(output).resolve(); template=Path(template).resolve()
    need(output.suffix.lower()=='.docx','Output must be .docx'); need(not output.exists(),'Output already exists; choose a new file')
    data=read_json(source); builder=Builder(data,source.parent,template); doc=builder.build()
    output.parent.mkdir(parents=True,exist_ok=True)
    # Validate temporary result before publishing; never overwrite user inputs.
    from validate import validate
    with tempfile.TemporaryDirectory(dir=output.parent) as tmp:
        candidate=Path(tmp)/'report.docx'; doc.save(candidate); result=validate(candidate,source,template)
        need(not result['errors'],'Validation failed: '+'; '.join(result['errors']))
        with output.open('xb') as f: f.write(candidate.read_bytes())
    return result

def main():
    if hasattr(sys.stdout, "reconfigure"): sys.stdout.reconfigure(encoding="utf-8")
    if hasattr(sys.stderr, "reconfigure"): sys.stderr.reconfigure(encoding="utf-8")
    ap=argparse.ArgumentParser(description=__doc__); ap.add_argument('input',type=Path); ap.add_argument('output',type=Path); ap.add_argument('--template',type=Path,default=DEFAULT); a=ap.parse_args()
    try: print(json.dumps(generate(a.input,a.output,a.template),ensure_ascii=False,indent=2))
    except Exception as e: print(f'ERROR: {e}',file=sys.stderr); return 1
    return 0
if __name__=='__main__': raise SystemExit(main())
