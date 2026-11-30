#!/usr/bin/env python3
"""Read a small report scope and apply guarded, local block edits to a new source version."""
import argparse
import hashlib
import json
import sys
from pathlib import Path
from generate import read_json, plan, need, keys, inline_texts, tokens


def fingerprint(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()


def sections(data):
    blocks=data['blocks']; result={}
    for i,b in enumerate(blocks):
        if b['type']!='heading': continue
        end=next((j for j in range(i+1,len(blocks)) if blocks[j]['type']=='heading' and blocks[j]['level']<=b['level']),len(blocks))
        result[b['id']]={'id':b['id'],'level':b['level'],'text':b['text'],'start':i,'stop':end}
    return result


def inspect(source, section=None):
    raw=Path(source).read_bytes(); digest=hashlib.sha256(raw).hexdigest(); data=json.loads(raw.decode('utf-8-sig')); sec=sections(data)
    result={'base_sha256':digest}
    if section is None:
        result['sections']=list(sec.values()); result['block_count']=len(data['blocks']); return result
    need(section in sec,'Unknown section ID'); scope=sec[section]
    result['scope']=scope; result['blocks']=[{'index':i,'block':data['blocks'][i]} for i in range(scope['start'],scope['stop'])]
    ids={k for x in inline_texts({'blocks':[x['block'] for x in result['blocks']]}) for kind,k in tokens(x) if kind=='cite'}
    result['references']={k:v for k,v in data.get('references',{}).items() if k in ids}; return result


def apply(source, patch, output):
    source=Path(source).resolve(); output=Path(output).resolve(); need(output.parent==source.parent,'New source must be in same directory (relative assets)'); need(output.suffix.lower()=='.json','Output must be JSON'); need(not output.exists(),'Output already exists')
    raw=source.read_bytes(); data=json.loads(raw.decode('utf-8-sig')); plan(data,source.parent); p=read_json(patch)
    keys(p,['base_sha256','section','edits'],['references'],'patch'); need(p['base_sha256']==hashlib.sha256(raw).hexdigest(),'Stale patch: source changed; inspect again')
    sec=sections(data); need(p['section'] in sec,'Unknown section ID'); scope=sec[p['section']]; edits=p['edits']; need(isinstance(edits,list) and edits,'No edits')
    prev=scope['start']; old=data['blocks']; new=[]; at=0; changes=[]
    for e in edits:
        keys(e,['start','stop','blocks'],[],'edit'); a,b=e['start'],e['stop']; replacement=e['blocks']
        need(type(a) is int and type(b) is int and prev<=a<=b<=scope['stop'],'Edit outside scope or overlapping; use ascending original indices'); need(isinstance(replacement,list),'blocks must be a list'); need(a!=b or replacement,'Empty edit')
        if a==scope['start']:
            need(b>a and replacement and replacement[0].get('type')=='heading' and replacement[0].get('id')==scope['id'] and replacement[0].get('level')==scope['level'],'The selected heading must remain the first block of its section')
        # Do not allow a local edit to insert an equal/higher level heading that escapes its section.
        for x in replacement:
            need(isinstance(x,dict),'Invalid replacement block')
            if x.get('type')=='heading' and x.get('level',0)<=scope['level']:
                need(a==scope['start'] and x.get('id')==scope['id'] and x.get('level')==scope['level'] and x is replacement[0],'Cannot introduce a heading outside the selected scope')
        new.extend(old[at:a]); new.extend(replacement); changes.append({'start':a,'stop':b,'replacement_count':len(replacement)}); at=b; prev=b
    new.extend(old[at:]); data['blocks']=new
    # Preserve scope heading identity. Section deletion/reparenting is a structural edit, not a local revision.
    need(p['section'] in sections(data) and sections(data)[p['section']]['level']==scope['level'],'Scope heading removed or changed level')
    refs=data.get('references',{}); supplied=p.get('references',{}); need(isinstance(supplied,dict),'references must be object')
    # New sources only; shared bibliography metadata edits require separate explicit full-source editing.
    for k,v in supplied.items():
        need(k not in refs or refs[k]==v,f'Cannot overwrite shared reference metadata: {k}'); refs[k]=v
    used={k for x in inline_texts(data) for kind,k in tokens(x) if kind=='cite'}
    need(set(supplied)<=used,'New reference is unused'); removed=sorted(set(refs)-used)
    data['references']={k:v for k,v in refs.items() if k in used}; plan(data,source.parent)
    need(fingerprint(source)==p['base_sha256'],'Source changed during patch; inspect again')
    with output.open('x',encoding='utf-8') as f: json.dump(data,f,ensure_ascii=False,indent=2); f.write('\n')
    return {'status':'PASS_PATCH','section':scope['id'],'edits':changes,'removed_unreferenced_ids':removed,'output':str(output),'new_sha256':fingerprint(output)}


def main():
    for stream in (sys.stdout,sys.stderr):
        if hasattr(stream,'reconfigure'): stream.reconfigure(encoding='utf-8')
    ap=argparse.ArgumentParser(description=__doc__); sub=ap.add_subparsers(dest='command',required=True)
    a=sub.add_parser('inspect'); a.add_argument('source'); a.add_argument('--section')
    a=sub.add_parser('apply'); a.add_argument('source'); a.add_argument('patch'); a.add_argument('output')
    args=ap.parse_args()
    try:
        result=inspect(args.source,args.section) if args.command=='inspect' else apply(args.source,args.patch,args.output)
        print(json.dumps(result,ensure_ascii=False,indent=2))
    except Exception as e: print(f'ERROR: {e}',file=sys.stderr); return 1
    return 0

if __name__=='__main__': raise SystemExit(main())
