#!/usr/bin/env python3
"""Independent read-back checks of a generated DOCX against its source and template."""
import argparse
import json
import re
import sys
from pathlib import Path
from zipfile import ZipFile
from lxml import etree as E
from generate import (DEFAULT, STYLES, TOKEN, bookmark, plan, read_json, template_bytes, sorted_citations)

W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS={'w':W,'m':'http://schemas.openxmlformats.org/officeDocument/2006/math','wp':'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'}
def q(k): return '{'+W+'}'+k

def style_id(p):
    s=p.find('w:pPr/w:pStyle',NS); return s.get(q('val')) if s is not None else STYLES['normal']

def normalized(node):
    return (node.tag,sorted(node.attrib.items()),(node.text or '').strip(),[normalized(c) for c in node])

def validate(path, source, template=DEFAULT):
    source=Path(source).resolve(); data=read_json(source); targets,order,uses=plan(data,source.parent)
    errors=[]; warnings=['目录页码及域更新需要 Word 等兼容排版引擎；本检查仅验证文件结构。']
    def ck(ok,msg):
        if not ok: errors.append(msg)
    with ZipFile(path) as z, ZipFile(template_bytes(template)) as t:
        ck(z.testzip() is None,'Corrupt package'); root=E.fromstring(z.read('word/document.xml'))
        for part in ('word/styles.xml','word/numbering.xml'):
            ck(normalized(E.fromstring(z.read(part)))==normalized(E.fromstring(t.read(part))),f'Template definitions changed: {part}')
        ct=z.read('[Content_Types].xml'); ck(b'wordprocessingml.document.main+xml' in ct,'Not a DOCX main part')
        body=root.find('w:body',NS); ck(normalized(body.find('w:sectPr',NS))==normalized(E.fromstring(t.read('word/document.xml')).find('w:body/w:sectPr',NS)),'Section layout changed')
        expected={bookmark(*k): (k[0],v) for k,v in targets.items()}; starts={}; ends={}
        for p in body.xpath('.//w:p',namespaces=NS):
            for x in p.findall('w:bookmarkStart',NS):
                name=x.get(q('name')); ident=x.get(q('id')); ck(name not in starts,f'Duplicate bookmark {name}'); starts[name]=(p,ident,x)
            for x in p.findall('w:bookmarkEnd',NS):
                ident=x.get(q('id')); ck(ident not in ends,f'Duplicate bookmark end {ident}'); ends[ident]=(p,x)
        ck(set(starts)==set(expected),'Bookmark set differs from source')
        ck(len({ident for _,ident,_ in starts.values()})==len(starts),'Duplicate bookmark IDs')
        ck(set(ends)=={ident for _,ident,_ in starts.values()},'Unmatched bookmark end IDs')
        for name,(kind,val) in expected.items():
            if name not in starts: continue
            p,ident,x=starts[name]; e=ends.get(ident); ck(e is not None and e[0] is p and p.index(e[1])>p.index(x),f'Invalid bookmark range: {name}')
            want={'cite':STYLES['bib'],'fig':STYLES['fig'],'tab':STYLES['tab'],'eq':STYLES['eq'],'sec':STYLES['h'+str(val.count('.')+1)]}[kind]
            ck(style_id(p)==want,f'Incorrect bookmark paragraph style: {name}')
        # Compare source order with actual bookmark order, including bibliography.
        expected_bms=[bookmark({'heading':'sec','figure':'fig','table':'tab','equation':'eq'}[b['type']],b['id']) for b in data['blocks'] if b['type'] in ('heading','figure','table','equation')]+[bookmark('cite',k) for k in order]
        ck(list(starts)==expected_bms,'Bookmark order differs from source')
        # Parse complex fields by their real start / instruction / separator / end.
        fields=[]
        for p in body.xpath('.//w:p',namespaces=NS):
            active=None
            for r in p.findall('w:r',NS):
                fc=r.find('w:fldChar',NS); inst=r.find('w:instrText',NS); text=''.join(r.xpath('w:t/text()',namespaces=NS))
                if fc is not None and fc.get(q('fldCharType'))=='begin':
                    ck(active is None,'Unexpected nested field'); active={'code':'','result':'','runs':[],'p':p,'state':'code'}
                if active is not None:
                    active['runs'].append(r)
                    if inst is not None: active['code']+=inst.text or ''
                    if active['state']=='result': active['result']+=text
                    if fc is not None and fc.get(q('fldCharType'))=='separate': active['state']='result'
                    if fc is not None and fc.get(q('fldCharType'))=='end':
                        ck(active['state']=='result','Field missing separator'); fields.append(active); active=None
                elif text:
                    ck(not re.search(r'\[\s*\d+(?:[\d,，;；–—\- ]*)\]',text) or style_id(p)==STYLES['bib'],'Static numeric citation outside field')
            ck(active is None,'Unclosed field')
            # A generated heading must have no direct paragraph formatting.
            if style_id(p) in [STYLES['h1'],STYLES['h2'],STYLES['h3'],STYLES['bib']]:
                ck(not p.xpath('w:pPr/*[not(self::w:pStyle)]',namespaces=NS),'Direct formatting on numbered paragraph')
        refs=[]; seqs=[]; tocs=[]
        for f in fields:
            code=f['code'].strip(); parts=code.split()
            if not parts: errors.append('Empty field instruction'); continue
            if parts[0]=='REF':
                ck(len(parts)>1,'Missing REF target'); name=parts[1] if len(parts)>1 else ''; refs.append(name); ck(name in expected and name in starts,'Unresolved REF: '+name); ck('\\h' in parts,'Missing REF hyperlink switch')
                if name in expected:
                    kind,val=expected[name]; want={'cite':val,'fig':'图 '+val,'tab':'表 '+val,'eq':'('+val+')','sec':val}[kind]
                    ck(f['result']==want,f'Incorrect REF cache: {name}')
                    if kind=='cite':
                        ck('\\n' in parts,'Bibliography REF not linked to paragraph number')
                        for r in f['runs']:
                            ck(bool(r.xpath('w:rPr/w:rStyle[@w:val="ReportCitation"]',namespaces=NS)) and bool(r.xpath('w:rPr/w:vertAlign[@w:val="superscript"]',namespaces=NS)),'Citation not superscript')
                    elif kind=='sec': ck('\\w' in parts,'Heading REF not using full number')
            elif parts[0]=='SEQ': seqs.append((parts[1],f['result']))
            elif parts[0]=='TOC': tocs.append(code); ck('\\o "1-2"' in code,'TOC range not 1–2')
            else: errors.append('Unexpected field: '+code)
        ck(refs==[bookmark(*u) for u in uses],'REF order/count differs from source')
        seq_want=[({'fig':'Figure','tab':'Table','eq':'Equation'}[kind],val) for (kind,k),val in targets.items() if kind in ('fig','tab','eq')]
        ck(seqs==seq_want,'SEQ order/count/cache differs from source'); ck(len(tocs)==int(data.get('toc',True)),'TOC count incorrect')
        # Verify the structural counts and style use separately from the fields.
        for kind,style in [('figure','image'),('equation','eq'),('table','tab')]:
            ck(sum(style_id(p)==STYLES[style] for p in body.xpath('w:p',namespaces=NS))==sum(b['type']==kind for b in data['blocks']),f'{kind} count incorrect')
        tables=body.findall('w:tbl',NS); tb=[b for b in data['blocks'] if b['type']=='table']; ck(len(tables)==len(tb),'Table count incorrect')
        for table,b in zip(tables,tb):
            ck(bool(table.xpath('w:tblPr/w:tblStyle[@w:val="ReportTable"]',namespaces=NS)),'Incorrect table style'); ck(bool(table.xpath('w:tr[1]/w:trPr/w:tblHeader',namespaces=NS)),'Table header does not repeat')
            ck([len(r.findall('w:tc',NS)) for r in table.findall('w:tr',NS)]==[len(r) for r in b['rows']],'Table dimensions differ')
            ck(all(style_id(p)==STYLES['cell'] for p in table.xpath('.//w:p',namespaces=NS)),'Table cell style incorrect')
            ck(not table.xpath('w:tblPr/w:tblBorders|.//w:tcPr/w:shd|.//w:tcPr/w:tcBorders',namespaces=NS),'Direct table border or shading override')
        ck(len(body.xpath('.//w:drawing',namespaces=NS))==sum(b['type']=='figure' for b in data['blocks']),'Image count incorrect')
        ck(len(body.xpath('.//m:oMath',namespaces=NS))==sum(b['type']=='equation' for b in data['blocks']),'Editable equation count incorrect')
        ck(not body.xpath('.//w:rPr/w:b[not(@w:val="0")]|.//w:rPr/w:bCs[not(@w:val="0")]',namespaces=NS),'Direct bold formatting detected')
        ck(not body.xpath('.//w:rPr/w:rFonts[not(ancestor::m:oMath)]',namespaces=NS),'Unexpected direct run font')
        # Check content at its actual location, not just total field counts.
        def display(text):
            def sub(m):
                kind,k=m.groups(); v=targets[kind,k]
                return {'cite':v,'fig':'图 '+v,'tab':'表 '+v,'eq':'式 ('+v+')','sec':'第 '+v+' 节'}[kind]
            return TOKEN.sub(sub,sorted_citations(text,targets))
        def visible(p):
            chunks=[]
            for n in p.xpath('.//w:t|.//w:tab|.//w:br',namespaces=NS):
                if n.tag==q('t'): chunks.append(n.text or '')
                elif n.tag==q('tab') and n.getparent().tag==q('r'): chunks.append('\t')
                elif n.tag==q('br'): chunks.append('\n')
            return ''.join(chunks)
        expected_body=[]
        def paragraph(style,text): expected_body.append((STYLES[style],text))
        if data.get('title'): paragraph('heading',data['title'])
        if data.get('toc',True):
            paragraph('heading','目录'); paragraph('heading','请在 Word 中更新整个目录。')
        for b in data['blocks']:
            typ=b['type']
            if typ=='heading': paragraph('h'+str(b['level']),b['text'])
            elif typ in ('paragraph','unnumbered'): paragraph('normal' if typ=='paragraph' else 'heading',display(b['text']))
            elif typ=='figure':
                paragraph('image',''); paragraph('fig','图 '+targets['fig',b['id']]+' '+display(b['caption']))
            elif typ=='table':
                paragraph('tab','表 '+targets['tab',b['id']]+' '+display(b['caption'])); expected_body.append(('table',[[display(c) for c in row] for row in b['rows']]))
            elif typ=='equation': paragraph('eq','\t\t('+targets['eq',b['id']]+')')
        if order:
            paragraph('heading','参考文献')
            for k in order:
                entry=data['references'][k]; paragraph('bib',entry['text']+(' 原文链接' if 'url' in entry else ''))
        actual_body=[]
        for n in body:
            if n.tag==q('p'): actual_body.append((style_id(n),visible(n)))
            elif n.tag==q('tbl'): actual_body.append(('table',[[ ''.join(visible(p) for p in c.findall('w:p',NS)) for c in r.findall('w:tc',NS)] for r in n.findall('w:tr',NS)]))
        ck(actual_body==expected_body,'Body text or semantic block order differs from input')
        ck(not TOKEN.search(''.join(body.xpath('.//w:t/text()',namespaces=NS))),'Unconverted reference token')
    return {'status':'PASS_STRUCTURE' if not errors else 'FAIL','errors':errors,'warnings':warnings,'counts':{'references':len(order),'cross_references':len(refs),'captions_and_equations':len(seqs),'headings':sum(k[0]=='sec' for k in targets)},'word_layout_verified':False}

def main():
    if hasattr(sys.stdout, "reconfigure"): sys.stdout.reconfigure(encoding="utf-8")
    if hasattr(sys.stderr, "reconfigure"): sys.stderr.reconfigure(encoding="utf-8")
    p=argparse.ArgumentParser(description=__doc__);p.add_argument('docx',type=Path);p.add_argument('source',type=Path);p.add_argument('--template',type=Path,default=DEFAULT);a=p.parse_args()
    try: result=validate(a.docx,a.source,a.template); print(json.dumps(result,ensure_ascii=False,indent=2)); return int(bool(result['errors']))
    except Exception as e: print(f'ERROR: {e}',file=sys.stderr); return 1
if __name__=='__main__': raise SystemExit(main())
