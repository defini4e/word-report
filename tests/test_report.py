import copy
import hashlib
import json
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree as E
ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT/'scripts'))
from generate import generate, plan, read_json, DEFAULT, bookmark
from validate import validate, NS, q
from revise import inspect, apply

class ReportTests(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory(); self.addCleanup(self.temp.cleanup); self.root=Path(self.temp.name)
        shutil.copy(ROOT/'examples/trend.png',self.root/'trend.png'); self.data=read_json(ROOT/'examples/report.json')
    def source(self,d=None):
        path=self.root/'report.json'; path.write_text(json.dumps(self.data if d is None else d,ensure_ascii=False),encoding='utf-8'); return path
    def generated(self,d=None):
        source=self.source(d); output=self.root/'report.docx'; result=generate(source,output); self.assertEqual(result['status'],'PASS_STRUCTURE'); return source,output
    def patch(self,source,output,fn,part='word/document.xml'):
        with ZipFile(source) as a, ZipFile(output,'w',ZIP_DEFLATED) as b:
            for name in a.namelist():
                raw=a.read(name)
                if name==part:
                    node=E.fromstring(raw); fn(node); raw=E.tostring(node,encoding='UTF-8',xml_declaration=True)
                b.writestr(name,raw)
    def assert_bad(self,fn,part='word/document.xml'):
        s,o=self.generated(); bad=self.root/'bad.docx'; self.patch(o,bad,fn,part); self.assertEqual(validate(bad,s)['status'],'FAIL')
    def test_demo(self):
        s,o=self.generated(); r=validate(o,s); self.assertEqual(r['counts'],{'references':2,'cross_references':11,'captions_and_equations':3,'headings':6}); self.assertFalse(r['word_layout_verified'])
    def test_template_unchanged(self):
        before=hashlib.sha256(DEFAULT.read_bytes()).digest(); self.generated(); self.assertEqual(before,hashlib.sha256(DEFAULT.read_bytes()).digest())
    def test_missing_target(self):
        self.data['blocks'][1]['text']='[[fig:absent]]'; self.assertRaises(ValueError,plan,self.data,self.root)
    def test_static_reference(self):
        self.data['blocks'][1]['text']='错误的静态引用[1]'; self.assertRaises(ValueError,plan,self.data,self.root)
    def test_malformed_token(self):
        self.data['blocks'][1]['text']='[[figure:test]]'; self.assertRaises(ValueError,plan,self.data,self.root)
    def test_duplicate_id(self):
        self.data['blocks'][2]['id']='intro'; self.assertRaises(ValueError,plan,self.data,self.root)
    def test_heading_skip(self):
        self.data['blocks'][2]['level']=3; self.assertRaises(ValueError,plan,self.data,self.root)
    def test_unreferenced_bibliography(self):
        self.data['references']['unused']={'text':'Unused'}; self.assertRaises(ValueError,plan,self.data,self.root)
    def test_image_path_escape(self):
        self.data['blocks'][5]['path']='../not-allowed.png'; self.assertRaises(ValueError,plan,self.data,self.root)
    def test_nonrectangular_table(self):
        self.data['blocks'][6]['rows'][1]=['only one']; self.assertRaises(ValueError,plan,self.data,self.root)
    def test_order_and_forward_refs(self):
        self.data['blocks'][1]['text']='[[cite:demo-a]][[cite:demo-b]] [[fig:second]] [[fig:trend]]'; self.data['blocks'].insert(5,{'type':'figure','id':'second','path':'trend.png','caption':'第二个对象实际先出现'})
        t,o,u=plan(self.data,self.root); self.assertEqual(o,['demo-a','demo-b']); self.assertEqual(t['fig','second'],'1'); self.assertEqual(t['fig','trend'],'2'); self.assertEqual(t['sec','limits'],'2.1.1'); self.generated()
    def test_two_level_toc_and_indent(self):
        s,o=self.generated()
        with ZipFile(o) as z:
            doc=E.fromstring(z.read('word/document.xml')); styles=E.fromstring(z.read('word/styles.xml'))
            self.assertTrue(any('TOC \\o "1-2"' in x for x in doc.xpath('.//w:instrText/text()',namespaces=NS)))
            self.assertEqual(len(doc.xpath('.//w:pPr/w:pStyle[@w:val="31"]',namespaces=NS)),2)
            for sid,start in [('TOC1',0),('TOC2',283)]:
                x=styles.xpath(f'//w:style[@w:styleId="{sid}"]/w:pPr/w:ind',namespaces=NS)[0]
                self.assertEqual(int(x.get(q('left')))-int(x.get(q('hanging'))),start)
    def test_chapter_space_before_is_template_style_only(self):
        s,o=self.generated()
        with ZipFile(o) as z:
            styles=E.fromstring(z.read('word/styles.xml'))
            document=E.fromstring(z.read('word/document.xml'))
        for sid, before in [('1','300'),('21','0'),('31','0'),('a1','0')]:
            spacing=styles.xpath(f'./w:style[@w:styleId="{sid}"]/w:pPr/w:spacing',namespaces=NS)[0]
            self.assertEqual(spacing.get(q('before')),before)
            self.assertEqual(spacing.get(q('after')),'0')
        chapters=document.xpath('./w:body/w:p[w:pPr/w:pStyle/@w:val="1"]',namespaces=NS)
        self.assertEqual(len(chapters),2)
        for chapter in chapters:
            self.assertIsNone(chapter.find('w:pPr/w:spacing',NS))
            previous=chapter.getprevious()
            if previous is not None and previous.tag==q('p'):
                self.assertTrue(previous.xpath('./w:r/w:t | ./w:r/w:drawing | ./w:r/w:fldChar',namespaces=NS))
    def test_citation_group_order(self):
        s,o=self.generated()
        with ZipFile(o) as z:
            r=E.fromstring(z.read('word/document.xml'))
            fields=[x.text.strip() for x in r.xpath('.//w:instrText',namespaces=NS) if x.text and 'REF wr_cite_' in x.text]
            self.assertEqual([x.split()[1] for x in fields],[bookmark('cite','demo-b'),bookmark('cite','demo-b'),bookmark('cite','demo-a'),bookmark('cite','demo-b')])
    def test_citation_numeric_not_lexicographic(self):
        from generate import sorted_citations
        t={('cite','a'):'[10]',('cite','b'):'[2]',('cite','c'):'[1]'}
        self.assertEqual(sorted_citations('[[cite:a]] [[cite:b]][[cite:c]]',t),'[[cite:c]][[cite:b]][[cite:a]]')
        self.assertEqual(sorted_citations('[[cite:a]]；另见[[cite:b]]',t),'[[cite:a]]；另见[[cite:b]]')
    def patch_source(self, edits, section='method', extra=None):
        source=self.source(); view=inspect(source,section); p={'base_sha256':view['base_sha256'],'section':section,'edits':edits}; p.update(extra or {})
        path=self.root/'patch.json'; path.write_text(json.dumps(p,ensure_ascii=False),encoding='utf-8'); return source,path,self.root/'next.json'
    def test_local_patch_preserves_other_blocks(self):
        b=copy.deepcopy(self.data['blocks'][4]); b['text']+='补充验证。'; s,p,o=self.patch_source([{'start':4,'stop':5,'blocks':[b]}]); result=apply(s,p,o); d=read_json(o)
        self.assertEqual(result['status'],'PASS_PATCH'); self.assertEqual(d['blocks'][:4],self.data['blocks'][:4]); self.assertEqual(d['blocks'][5:],self.data['blocks'][5:]); self.assertEqual(d['references'],self.data['references']); self.assertEqual(read_json(s),self.data); self.assertEqual(generate(o,self.root/'next.docx')['status'],'PASS_STRUCTURE')
    def test_patch_rejects_outside_scope(self):
        s,p,o=self.patch_source([{'start':1,'stop':2,'blocks':[]}]); self.assertRaises(ValueError,apply,s,p,o); self.assertFalse(o.exists())
    def test_patch_rejects_stale(self):
        s,p,o=self.patch_source([{'start':4,'stop':5,'blocks':[]}]); s.write_text(s.read_text(encoding='utf-8')+' ',encoding='utf-8'); self.assertRaises(ValueError,apply,s,p,o)
    def test_patch_rejects_dangling_reference(self):
        s,p,o=self.patch_source([{'start':5,'stop':6,'blocks':[]}]); self.assertRaises(ValueError,apply,s,p,o)
    def test_patch_removes_only_unused_bibliography(self):
        b=copy.deepcopy(self.data['blocks'][4]); b['text']=b['text'].replace('[[cite:demo-a]]',''); s,p,o=self.patch_source([{'start':4,'stop':5,'blocks':[b]}]); r=apply(s,p,o); self.assertEqual(r['removed_unreferenced_ids'],['demo-a']); self.assertEqual(set(read_json(o)['references']),{'demo-b'})
    def test_patch_new_reference_and_renumber(self):
        b=copy.deepcopy(self.data['blocks'][1]); b['text']='新证据[[cite:new]]。'+b['text']; s,p,o=self.patch_source([{'start':1,'stop':2,'blocks':[b]}], 'intro',{'references':{'new':{'text':'New fictional reference'}}}); apply(s,p,o); t,order,_=plan(read_json(o),o.parent); self.assertEqual(order,['new','demo-b','demo-a']); self.assertEqual(t['cite','demo-b'],'[2]'); self.assertEqual(generate(o,self.root/'next.docx')['status'],'PASS_STRUCTURE')
    def test_patch_rejects_scope_boundary(self):
        s,p,o=self.patch_source([{'start':3,'stop':3,'blocks':[{'type':'paragraph','text':'Before heading'}]}]); self.assertRaises(ValueError,apply,s,p,o)
    def test_patch_rejects_shared_metadata_rewrite(self):
        s,p,o=self.patch_source([{'start':4,'stop':5,'blocks':[self.data['blocks'][4]]}],extra={'references':{'demo-b':{'text':'changed'}}}); self.assertRaises(ValueError,apply,s,p,o)
    def test_bad_bookmark(self):
        def f(root):
            x=root.xpath('.//w:bookmarkStart',namespaces=NS)[0]; x.set(q('name'),'missing')
        self.assert_bad(f)
    def test_bad_ref_cache(self):
        def f(root):
            x=root.xpath('.//w:r[w:instrText[contains(.,"REF ")]]',namespaces=NS)[0]; x.getnext().getnext().find('w:t',NS).text='[99]'
        self.assert_bad(f)
    def test_bad_upper_script(self):
        def f(root):
            x=root.xpath('.//w:rPr/w:vertAlign[@w:val="superscript"]',namespaces=NS)[0]; x.set(q('val'),'baseline')
        self.assert_bad(f)
    def test_bad_numbering(self):
        def f(root):
            x=root.xpath('.//w:lvl[@w:ilvl="1"]/w:pPr/w:ind',namespaces=NS)[0]; x.set(q('hanging'),'0')
        self.assert_bad(f,'word/numbering.xml')
    def test_content_loss(self):
        def f(root):
            x=root.xpath('.//w:t[contains(.,"本文仅用于")]',namespaces=NS)[0]; x.text='Lost content'
        self.assert_bad(f)
    def test_overwrite_blocked(self):
        s,o=self.generated(); self.assertRaises(ValueError,generate,s,o)
    def test_portable_package(self):
        relocated=self.root/'different path 中文'/'word-report'; shutil.copytree(ROOT,relocated,ignore=shutil.ignore_patterns('__pycache__','.git'))
        result=subprocess.run([sys.executable,str(relocated/'scripts/generate.py'),str(relocated/'examples/report.json'),str(self.root/'portable.docx')],cwd=self.root,capture_output=True,text=True,encoding='utf-8'); self.assertEqual(result.returncode,0,result.stderr)

if __name__=='__main__': unittest.main()
