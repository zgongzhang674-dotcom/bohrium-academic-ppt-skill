#!/usr/bin/env python3
"""Source extraction, plan checks, input inventory and original-contract checks."""
import argparse
import hashlib
import json
import re
import shutil
import subprocess
import sys
from decimal import Decimal
from pathlib import Path

def dump(path,obj):
    path=Path(path); path.parent.mkdir(parents=True,exist_ok=True)
    path.write_text(json.dumps(obj,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')

def norm(text):
    from evidence import normal
    return normal(text)

def extract(path):
    path=Path(path)
    if path.suffix.lower()=='.pdf':
        exe=shutil.which('pdftotext')
        if not exe:
            try:
                import fitz
                with fitz.open(str(path)) as doc:
                    pages=[p.get_text() for p in doc]
            except ImportError:
                from pypdf import PdfReader
                pages=[p.extract_text() or '' for p in PdfReader(str(path)).pages]
            return [dict(page=i+1,text=t,empty=not t.strip()) for i,t in enumerate(pages)]
        p=subprocess.run([exe,'-layout','-enc','UTF-8',str(path),'-'],capture_output=True,timeout=90)
        if p.returncode: raise RuntimeError(p.stderr.decode('utf-8','replace'))
        pages=p.stdout.decode('utf-8','replace').split('\f')
        if pages and not pages[-1].strip(): pages.pop()
        return [dict(page=i+1,text=text,empty=not text.strip()) for i,text in enumerate(pages)]
    if path.suffix.lower()=='.pptx':
        from deck import Package,inspect
        return [dict(page=s['index'],text='\n'.join(x['text'] for x in s['shapes'])+'\n'+'\n'.join(s['notes'])) for s in inspect(Package(path))['slides']]
    return [dict(page=1,text=path.read_text(encoding='utf-8-sig'))]

def check_plan(plan,base):
    errors=[]; warnings=[]; checked=[]; base=Path(base)
    required=['case_id','mode','base','total_slides','sources','slides']
    for key in required:
        if key not in plan: errors.append('missing plan key: '+key)
    if errors: return dict(errors=errors,warnings=warnings,source_checks=checked)
    if plan['mode'] not in ('create','edit','adapt'): errors.append('mode must be create, edit or adapt')
    if not (base/plan['base']).is_file(): errors.append('base PPTX missing')
    if not isinstance(plan['total_slides'],int) or plan['total_slides']<=0: errors.append('invalid total_slides')
    if plan['mode']!='edit' and len(plan['slides'])!=plan['total_slides']: errors.append('planned count differs from requested total')
    ids=[s.get('id') for s in plan['slides']]
    if None in ids or len(ids)!=len(set(ids)): errors.append('slide IDs must be present and unique')
    source_ids=[s.get('id') for s in plan['sources']]
    if None in source_ids or len(set(source_ids))!=len(source_ids): errors.append('source IDs must be present and unique')
    sources={s.get('id'):s for s in plan['sources']}; extracted={}
    for sid,s in sources.items():
        if 'path' not in s: errors.append(f'{sid}: missing source path'); continue
        path=(base/s['path']).resolve()
        if not path.is_file(): errors.append(f'{sid}: missing original source {path}'); continue
        digest=hashlib.sha256(path.read_bytes()).hexdigest()
        if s.get('sha256') and s['sha256']!=digest: errors.append(f'{sid}: source hash changed')
        checked.append(dict(source_id=sid,path=str(path),sha256=digest))
    if plan['mode']=='edit':
        selected=[s.get('slide') for s in plan['slides']]
        if None in selected or len(set(selected))!=len(selected): errors.append('edit requires unique 1-based slide indices')
        if any(not isinstance(s,int) or s<1 or s>plan['total_slides'] for s in selected): errors.append('edit index outside deck')
    if plan['mode']=='adapt':
        if not plan.get('starting_deck') or not (base/plan.get('starting_deck','')).is_file(): errors.append('adapt needs actual starting_deck')
        elif not plan.get('coverage'): errors.append('adapt needs original-to-output coverage map')
        else:
            from deck import Package
            oldcount=len(Package(base/plan['starting_deck']).slides())
            covered={r.get('source_slide') for r in plan['coverage']}
            if covered!=set(range(1,oldcount+1)): errors.append('coverage must account for every original slide')
            for row in plan['coverage']:
                if not row.get('destinations') and not row.get('authorized_omission'): errors.append('unjustified omitted source slide')
                if any(t not in ids and t not in range(1,len(ids)+1) for t in row.get('destinations',[])): errors.append('unknown destination slide')
    for slide in plan['slides']:
        sid=slide.get('id','?')
        if plan['mode']!='edit':
            if not str(slide.get('notes') or '').strip(): errors.append(f'{sid}: empty speaker notes')
            for key in ('layout','clone_slide'):
                if key in slide and (type(slide[key]) is not int or slide[key]<1): errors.append(f'{sid}: {key} requires 1-based index')
        if not slide.get('claim') or not slide.get('role'): errors.append(f'{sid}: empty role or main claim')
        for key in ('role','claim','evidence'):
            if key not in slide: errors.append(f'{sid}: missing {key}')
        if plan['mode']!='edit' and 'notes' not in slide: errors.append(f'{sid}: native speaking notes required')
        if plan['mode']!='edit' and not ('layout' in slide or 'clone_slide' in slide): errors.append(f'{sid}: choose a real layout or reference slide')
        if not slide.get('evidence') and slide.get('role') not in ('cover','navigation','closing'):
            errors.append(f'{sid}: factual slide has no evidence')
        for ev in slide.get('evidence',[]):
            source=ev.get('source_id'); locator=ev.get('locator')
            if source not in sources: errors.append(f'{sid}: unknown source {source}'); continue
            if not locator: errors.append(f'{sid}: evidence has no locator')
            if ev.get('quote'):
                try:
                    if source not in extracted: extracted[source]=extract(base/sources[source]['path'])
                    pages=extracted[source]
                    if 'page' in ev: pages=[p for p in pages if p['page']==ev['page']]
                    if not pages or norm(ev['quote']) not in norm('\n'.join(p['text'] for p in pages)):
                        errors.append(f'{sid}: quotation not found at selected source/page: {ev["quote"]}')
                except Exception as ex: errors.append(f'{sid}: source extraction failed: {ex}')
            elif ev.get('kind') not in ('figure','image','equation','table','native_object'):
                warnings.append(f'{sid}: locator-only evidence needs manual verification')
        for op in slide.get('ops',[]):
            if op.get('op') in ('text','replace','remove','cell','chart_value') and sum(k in op for k in ('placeholder_idx','name','shape_id'))!=1: errors.append(f'{sid}: supply exactly one selector')
            if op.get('op') in ('cell','chart_value') and not op.get('source_note'): errors.append(f'{sid}: correction requires source_note')
            if op.get('op') in ('table','chart','image') and not op.get('source_note'): errors.append(f'{sid}: exhibit needs source_note')
            if op.get('op')=='image' and not (base/op.get('path','')).is_file(): errors.append(f'{sid}: source figure missing')
            if 'box' in op and (len(op['box'])!=4 or any(not isinstance(n,(int,float)) for n in op['box'])): errors.append(f'{sid}: invalid box')
        for calc in slide.get('calculations',[]):
            try:
                a,b=map(Decimal,calc['operands']); kind=calc['kind']
                if kind=='difference': value=a-b
                elif kind=='relative_percent': value=(a-b)/b*100
                elif kind=='ratio': value=a/b
                else: raise ValueError('supported calculations: difference, relative_percent, ratio')
                if abs(value-Decimal(calc['result']))>Decimal(calc.get('tolerance','0')): errors.append(f'{sid}: incorrect derived number')
            except Exception as ex: errors.append(f'{sid}: invalid calculation: {ex}')
    if 'duration_seconds' in plan and plan.get('timings') and plan['mode']=='edit':
        if len(plan['timings'])!=plan['total_slides'] or any(x<=0 for x in plan['timings']) or abs(sum(plan['timings'])-plan['duration_seconds'])>.1: errors.append('invalid full edit timing')
    elif 'duration_seconds' in plan:
        if any('seconds' not in s for s in plan['slides']): errors.append('duration requires per-slide seconds')
        elif any(not isinstance(s['seconds'],(int,float)) or not s['seconds']>0 for s in plan['slides']): errors.append('nonpositive speaking time')
        elif abs(sum(s['seconds'] for s in plan['slides'])-plan['duration_seconds'])>0.1: errors.append('speaking times do not sum to duration')
    return dict(status='failed' if errors else 'passed_mechanical_plan_checks',errors=errors,warnings=warnings,source_checks=checked,semantic_entailment='requires_agent_review')

def required_fields(contract):
    if isinstance(contract,list): return [x if isinstance(x,str) else x.get('name') for x in contract]
    if isinstance(contract,dict):
        if isinstance(contract.get('required'),list): return contract['required']
        if isinstance(contract.get('fields'),dict): return list(contract['fields'])
        if isinstance(contract.get('fields'),list): return required_fields(contract['fields'])
        if isinstance(contract.get('properties'),dict): return list(contract['properties'])
        return list(contract)
    return []

def check_result(casepath,resultpath):
    case=json.loads(Path(casepath).read_text(encoding='utf-8')); resultpath=Path(resultpath)
    result=json.loads(resultpath.read_text(encoding='utf-8')); errors=[]; warnings=[]
    contract=case.get('output_contract',[]); required=required_fields(contract)
    if not required: warnings.append('unrecognized or missing contract; read original work order manually')
    for k in dict.fromkeys(required+['case_id','status']):
        if k not in result: errors.append('missing original output key: '+str(k))
    if result.get('case_id')!=case.get('case_id'): errors.append('case_id mismatch')
    if isinstance(contract,dict) and 'properties' in contract:
        try:
            import jsonschema
            jsonschema.validate(result,contract)
        except ImportError: warnings.append('jsonschema unavailable; original field types need manual check')
        except Exception as ex: errors.append('original JSON schema: '+str(ex))
    def visit(v,key=''):
        if isinstance(v,dict):
            for k,x in v.items():
                if k not in ('quote','locator','source_note','text','claim','notes','message','speaker_notes','reason','description'): visit(x,k)
        elif isinstance(v,list):
            for x in v: visit(x,key)
        elif isinstance(v,str) and not re.match(r'^https?://',v):
            if re.search(r'\.(pptx|pdf|png|json|csv|txt|xlsx)$',v,re.I) and '\n' not in v and len(v)<400:
                p=Path(v) if Path(v).is_absolute() else resultpath.parent/v
                if not p.is_file(): errors.append('referenced artifact missing: '+v)
    visit({k:v for k,v in result.items() if k not in ('sources','exceptions','uncertainty','input')})
    if result.get('status') in ('success','completed','complete'):
        for key in ('editable_source','export_artifact'):
            if key in required and not result.get(key): errors.append('success without '+key)
    return dict(errors=errors,warnings=warnings,required_fields=required)

def main():
    ap=argparse.ArgumentParser(description=__doc__); commands=ap.add_subparsers(dest='cmd',required=True)
    p=commands.add_parser('inventory'); p.add_argument('--input',required=True); p.add_argument('--out',required=True)
    p=commands.add_parser('extract'); p.add_argument('source'); p.add_argument('--out',required=True)
    p=commands.add_parser('check-plan'); p.add_argument('plan'); p.add_argument('--out',required=True)
    p=commands.add_parser('check-result'); p.add_argument('--case',required=True); p.add_argument('--result',required=True); p.add_argument('--out')
    args=ap.parse_args()
    if args.cmd=='inventory':
        root=Path(args.input); result=dict(files=[dict(path=str(p),bytes=p.stat().st_size,sha256=hashlib.sha256(p.read_bytes()).hexdigest()) for p in sorted(root.rglob('*')) if p.is_file()],tools={x:shutil.which(x) for x in ('python3','libreoffice','soffice','pdftotext','pdftoppm','pdfinfo','fc-match','tesseract')})
    elif args.cmd=='extract': result=dict(source=str(Path(args.source).resolve()),pages=extract(args.source))
    elif args.cmd=='check-plan':
        path=Path(args.plan).resolve(); result=check_plan(json.loads(path.read_text(encoding='utf-8')),path.parent)
    else: result=check_result(args.case,args.result)
    if args.out: dump(args.out,result)
    print(json.dumps(result if args.cmd in ('check-plan','check-result') else dict(output=args.out),ensure_ascii=False))
    if result.get('errors'): sys.exit(2)

if __name__=='__main__': main()
