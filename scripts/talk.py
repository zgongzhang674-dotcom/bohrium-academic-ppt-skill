#!/usr/bin/env python3
"""One entry point. Inspect original files, compile an evidence outline, render and verify a case."""
import argparse, json, sys, math, time, shutil, re, traceback, hashlib, copy
from pathlib import Path
from deck import Package, build, inspect, sha, write_json, part_diff, slide_diff
from native import describe, note_text, inherited, phinfo, shapes, part_size
from evidence import region
from workflow import extract, required_fields, check_result, check_plan
from render import render

def read(p): return json.loads(Path(p).read_text('utf-8-sig'))
def filehash(p): return sha(Path(p).read_bytes())
def save(p,obj):
    p=Path(p); p.parent.mkdir(parents=True,exist_ok=True)
    tmp=p.with_suffix(p.suffix+'.tmp')
    write_json(tmp,obj); tmp.replace(p)
def missing_info(case):
    contract=case.get('output_contract',[])
    props=contract.get('properties',contract.get('fields',contract)) if isinstance(contract,dict) else {}
    fields=required_fields(contract)
    result={}
    for k in fields:
        if not isinstance(k,str): continue
        d=props.get(k) if isinstance(props,dict) else None
        t=d.get('type') if isinstance(d,dict) else d
        result[k]={'object':{},'array':[],'string':''}.get(str(t))
    result.update(case_id=case['case_id'],status='partial')
    if 'exceptions' in result: result['exceptions']=['Initial checkpoint. Source and output review pending.']
    return result

def prep(args,case):
    root=args.case.parent; work=args.work; out=args.out
    work.mkdir(parents=True,exist_ok=True); out.mkdir(parents=True,exist_ok=True)
    if not (out/'result.json').exists(): save(out/'result.json',missing_info(case))
    records=[]; compact=[]
    for i,p in enumerate(sorted(root.rglob('*')),1):
        if not p.is_file() or out in p.parents or work in p.parents: continue
        row=dict(path=str(p),sha256=filehash(p),bytes=p.stat().st_size); records.append(row)
        suffix=p.suffix.lower(); label=str(i)+'-'+p.stem
        try:
            if suffix=='.pptx':
                data=describe(Package(p))
                path=work/(label+'.json'); save(path,data)
                row.update(inventory=str(path),slides=len(data['slides']),inches=data['inches'])
                for l in data['layouts']:
                    compact.append([p.name,l['index'],l['name'],[(x['idx'],x['type'],x['box']) for x in l['objects'] if x['idx'] is not None]])
            if suffix in ('.pdf','.pptx','.txt','.md','.csv','.tsv','.json'):
                pages=extract(p); path=work/(label+'.pages.txt')
                path.write_text('\n'.join(f"p{q['page']} L{j}  {line}" for q in pages for j,line in enumerate(q['text'].splitlines(),1) if line.strip()),encoding='utf-8')
                row.update(pages=len(pages),text=str(path),empty_pages=[q['page'] for q in pages if not q['text'].strip()])
        except Exception as ex: row.update(extraction_error=str(ex))
    tools={k:shutil.which(k) for k in ('soffice','libreoffice','pdftoppm','pdftotext','pdfinfo','fc-match')}
    save(work/'inventory.json',dict(case_id=case['case_id'],files=records,layouts=compact,tools=tools,contract=case.get('output_contract')))
    print(json.dumps(dict(case_id=case['case_id'],inventory=str(work/'inventory.json'),files=[x['path'] for x in records],layouts=compact[:12],tools=tools),ensure_ascii=False)[:5000])

def compile_plan(path,case,out):
    p=read(path); root=path.parent
    if p.get('case_id',case['case_id'])!=case['case_id']: raise ValueError('incorrect case_id')
    p['case_id']=case['case_id']
    if p['mode']=='generate': p['mode']='create'
    for k in ['base','starting_deck']:
        if k in p: p[k]=str((root/p[k]).resolve())
    if isinstance(p['sources'],dict): p['sources']=[dict(id=k,path=v) for k,v in p['sources'].items()]
    sources={}
    for src in p['sources']:
        f=(root/src['path']).resolve(); src['path']=str(f)
        if not f.is_file(): raise FileNotFoundError('missing original '+str(f))
        src.setdefault('sha256',filehash(f)); sources[src['id']]=f
    if 'previous_map' in p: p['previous_map']=str((root/p['previous_map']).resolve())
    pkg=Package(p['base']); w,h=part_size(pkg)
    origin=Package(p['starting_deck']) if p['mode']=='adapt' else None
    if origin and any('take' in s or 'from_slide' in s for s in p['slides']):
        p.setdefault('strict_transfer',True)
    for i,s in enumerate(p['slides'],1):
        s.setdefault('id','s'+str(s.get('slide',i)))
        if 'claim' not in s: s['claim']=s.get('title','')
        if 'from_slide' in s: s['take']=[dict(slide=s.pop('from_slide'))]
        if s.get('take'):
            if not origin: raise ValueError('take needs adapt mode')
            prior=[note_text(origin,origin.slides()[t['slide']-1]) for t in s['take']]
            s['notes']='\n\n'.join(dict.fromkeys(x for x in prior+[s.get('notes')] if x))
        ev=[]
        for v in s.get('evidence',[]):
            if isinstance(v,dict): ev.append(v); continue
            sid,page,loc,*q=v
            ev.append(dict(source_id=sid,page=page,locator=loc,**(dict(quote=q[0]) if q and q[0] else {})))
        s['evidence']=ev
        cite=' · '.join(dict.fromkeys(f"{e['source_id']} {e['locator']}" for e in ev))
        ops=[]
        if p['mode']!='edit' and 'clone_slide' not in s: s.setdefault('layout',p.get('layout',1))
        if any(k in s for k in ('title','points','exhibit','caption')):
            if p['mode']=='edit': raise ValueError('for edits use scoped ops only')
            part=pkg.layouts()[s['layout']-1] if 'layout' in s else pkg.slides()[s['clone_slide']-1]
            slots={phinfo(o)[0]:(phinfo(o)[1],inherited(pkg,part,o)) for o in shapes(pkg.root(part)) if phinfo(o)[0] is not None}
            def find(types): return next((k for k,(t,b) in slots.items() if t in types),None)
            ti=s.get('title_idx',find(('title','ctrTitle')))
            bi=s.get('body_idx',find(('body','obj','subTitle','pic','chart','tbl')))
            style={**p.get('style',{}),**s.get('style',{})}
            font=style.get('font'); color=style.get('ink','152F43'); teal=style.get('accent','006C70')
            def box(name,rect,text,sz,clr,bold=False):
                if rect[2]<=0 or rect[3]<=0: raise ValueError('insufficient space for '+name)
                ops.append(dict(op='textbox',box=[round(v,4) for v in rect],name=name,text=text,font=font,font_size=sz,color=clr,bold=bold))
            if 'title' in s:
                if ti is not None: ops.append(dict(op='text',placeholder_idx=ti,text=s['title']))
                else: box('Main claim',s.get('title_box',[w*.055,h*.05,w*.89,h*.125]),s['title'],style.get('title_size',28),color,True)
            rect=s.get('area') or slots.get(bi,(None,None))[1] or [w*.055,h*.215,w*.89,h*.64]
            x,y,bw,bh=rect
            if x<0 or y<0 or x+bw>w+.02 or y+bh>h+.02: raise ValueError('content area outside slide')
            if 'caption' in s:
                cap=style.get('caption_size',14); ch=cap*1.6/72
                box('Figure caption',[x,y+bh-ch,bw,ch],s['caption'],cap,style.get('muted','465F72'))
                bh-=ch+.13
            exhibit=s.get('exhibit'); points=s.get('points',[])
            if isinstance(points,str): points=[points]
            if exhibit:
                ew=bw*s.get('share',.60) if points else bw
                if ew<=0 or ew>bw: raise ValueError('invalid exhibit share')
                exhibit.setdefault('box',[x,y,ew,bh])
                if exhibit['op'] in ('table','chart'):
                    if font: exhibit.setdefault('font',font)
                    if exhibit['op']=='chart':
                        exhibit.setdefault('colors',[teal,style.get('second','C15A23')])
                        exhibit.setdefault('label_font_size',16)
                        exhibit.setdefault('axis_font_size',14)
                    if exhibit['op']=='table':
                        if 'right_cols' not in exhibit:
                            def numeric(v):
                                return (isinstance(v,dict) and 'ref' in v) or re.fullmatch(r'[-+−]?[0-9.,]+[%％]?',str(v).strip())
                            exhibit['right_cols']=[c+1 for c,col in enumerate(zip(*exhibit['rows'])) if len(col)>1 and all(numeric(v) for v in col[1:])]
                ops.append(exhibit)
                x+=ew+.33; bw-=ew+.33
            if points:
                if not exhibit and bi is not None and 'area' not in s and 'caption' not in s and all(isinstance(q,str) for q in points) and slots[bi][0] in ('body','obj','subTitle'):
                    ops.append(dict(op='text',placeholder_idx=bi,text='\n'.join(points)))
                else:
                    step=bh/len(points)
                    for k,item in enumerate(points):
                        label,detail=item if isinstance(item,list) else ('',item)
                        top=y+k*step; dh=0
                        if label:
                            size=style.get('point_size',21); dh=size*1.65/72
                            pointcolors=s.get('point_colors') or [teal]
                            box(f'Point {k+1}',[x,top,bw,dh],label,size,pointcolors[k%len(pointcolors)],True)
                        box(f'Explanation {k+1}',[x,top+dh,bw,step-dh-.05],detail,style.get('body_size',18),color)
        ops+=s.get('ops',[])
        for j,op in enumerate(ops,1):
            if op['op'] in ('image','chart','table','cell','chart_value'): op.setdefault('source_note',cite)
            if op['op']=='image':
                if 'crop' in op:
                    sid,page,rect=op['crop']; dest=out/'figures'/f'p{i}-figure{j}.png'
                    if not any(e['source_id']==sid and e.get('page')==page for e in ev): raise ValueError('cite original figure page for crop')
                    op['pixel_file_sha256']=region(sources[sid],page,rect,dest); op['path']=str(dest)
                else: op['path']=str((root/op['path']).resolve())
        s['ops']=ops
        s.pop('exhibit',None)
    if p['mode']=='edit' and 'timings' in p:
        if len(p['timings'])!=len(pkg.slides()) or any(not isinstance(x,(int,float)) or x<=0 for x in p['timings']): raise ValueError('one positive timing per original slide')
        if 'duration_seconds' in p and abs(sum(p['timings'])-p['duration_seconds'])>.1: raise ValueError('whole-deck edit timings do not sum')
        for s in p['slides']: s['seconds']=p['timings'][s['slide']-1]
    if origin and p.get('strict_transfer'):
        p['coverage']=[dict(source_slide=j,destinations=[s['id'] for s in p['slides'] if any(t['slide']==j for t in s.get('take',[]))]) for j in range(1,len(origin.slides())+1)]
    return p

def evidence_review(out,plan):
    data=read(out/'content-map.json')
    structure=read(out/'structure-checks.json')
    result=[]
    for row in data['slides']:
        i=row['slide']; alerts=[]; items=row['native_objects']
        if not row['speaker_notes'].strip(): alerts.append('No spoken notes. Check whether edits are allowed.')
        if not row.get('evidence'): alerts.append('No primary evidence entry. Verify that this is a framing slide.')
        for j,a in enumerate(items):
            if a['type']=='cxnSp' or not a['box']: continue
            x,y,w,h=a['box']
            for b in items[:j]:
                if b['type']=='cxnSp' or not b['box']: continue
                X,Y,W,H=b['box']; area=max(0,min(x+w,X+W)-max(x,X))*max(0,min(y+h,Y+H)-max(y,Y))
                if area>.12*min(w*h,W*H) and (a['text'].strip() or b['text'].strip()): alerts.append(f"Check overlap of {a['id']} and {b['id']}")
        result.append(dict(slide=i,id=row['id'],role=row['role'],claim=row['claim'],seconds=row.get('seconds'),
                           layout=row['layout_part'],sources=row.get('evidence'),notes=row['speaker_notes'],risks=alerts))
    save(out/'page-checks.json',result)
    return dict(slides=len(result),notes=structure['slides_with_notes'],template_unchanged=structure['template_unchanged'],
                structural_errors=structure['errors'],structural_warnings=structure['warnings'],review_flags={r['slide']:r['risks'] for r in result if r['risks']},
                bound_value_count=len(data['bound_values']),transferred_objects=len(data['object_transfers']))

def execute(args,case):
    out=args.out; out.mkdir(exist_ok=True,parents=True); dest=out/'presentation.pptx'; result=out/'result.json'
    start=time.monotonic()
    if result.exists() and read(result).get('case_id')!=case['case_id']: raise ValueError('different case in output folder')
    if args.plan.resolve() in [out/'slide-plan.json',dest,result]: raise ValueError('keep input brief separate from generated output files')
    if dest.exists():
        v=out/'versions'/filehash(dest)[:16]
        if not v.exists():
            v.mkdir(parents=True)
            for f in out.iterdir():
                if f.is_file() and f.suffix in ('.json','.pptx'): shutil.copyfile(f,v/f.name)
                if f.name in ['figures','preview'] and f.is_dir(): shutil.copytree(f,v/f.name)
    if not result.exists(): save(result,missing_info(case))
    # Build and validate off to the side, retaining an earlier usable draft on an error.
    import tempfile
    with tempfile.TemporaryDirectory(dir=out,prefix='draft-') as folder:
        stage=Path(folder); p=compile_plan(args.plan,case,stage)
        plan=stage/'slide-plan.json'; save(plan,p)
        build(plan,stage/dest.name)
        for r in p['slides']:
            for op in r['ops']:
                if 'crop' in op: op['path']=str(out/'figures'/Path(op['path']).name)
        save(plan,p)
        for f in stage.iterdir():
            if f.is_dir(): shutil.copytree(f,out/f.name,dirs_exist_ok=True)
            else: f.replace(out/f.name)
    report=evidence_review(out,p)
    draft=missing_info(case)
    draft.update(editable_source=dest.name,content_map='content-map.json',compliance_checks=report,
                 exceptions=['Draft built. Export and inspection outstanding.'])
    save(result,draft)
    if dest.exists() and 'v' in locals() and (v/dest.name).exists():
        before,after=Package(v/dest.name),Package(dest)
        save(out/'iteration-diff.json',dict(previous=str(v.relative_to(out)),parts=part_diff(before.parts,after.parts),slides=slide_diff(inspect(before),inspect(after))))
    preview=out/'preview'
    if preview.exists():
        if preview.is_symlink(): raise ValueError('unsafe preview directory')
        for f in preview.glob('slide-*.png'):
            if re.fullmatch(r'slide-\d+\.png',f.name): f.unlink()
        for name in ('presentation.pdf','exported-text.txt','render-report.json'):
            (preview/name).unlink(missing_ok=True)
    rr=render(dest,preview,args.dpi,args.timeout)
    ok=rr['status']!='failed'
    report.update(render=rr['status'],export_warnings=rr['warnings'],text_probes_missing=rr.get('text_probes_missing',[]),
                  elapsed_seconds=round(time.monotonic()-start,3),presentation_sha256=filehash(dest))
    paths=[Path(q) for q in rr.get('previews',[])]
    checks=[dict(slide=i,path=str(f.relative_to(out)),sha256=filehash(f),visual='not_inspected',science='not_verified',observation='') for i,f in enumerate(paths,1)]
    save(out/'visual-review.json',dict(presentation_sha256=filehash(dest),pages=checks))
    save(out/'run.json',dict(case_id=case['case_id'],mode=p['mode'],original_contract=case.get('output_contract'),checks=report,
                              page_checks='page-checks.json',changes='change-log.json',preview_count=len(paths),render_report='preview/render-report.json'))
    draft.update(compliance_checks=report,exceptions=['Review each page and verify primary sources before marking complete.'] if ok else ['Export failed. '+str(rr.get('error'))])
    if ok: draft['export_artifact']='preview/presentation.pdf'
    save(result,draft)
    print(json.dumps(dict(output=str(out),render=rr['status'],pages=len(paths),review_flags=report['review_flags'],probes=len(report['text_probes_missing']),seconds=report['elapsed_seconds']),ensure_ascii=False))
    if not ok: raise RuntimeError(rr.get('error','render failed'))

def finish(args,case):
    out=args.out; review=read(out/'visual-review.json'); rr=read(out/'preview/render-report.json')
    draft=read(out/'result.json'); run=read(out/'run.json')
    digest=filehash(out/'presentation.pptx'); problems=[]
    if not digest==review['presentation_sha256']==rr['source_sha256']==run['checks']['presentation_sha256']: problems.append('deck changed after export')
    if not rr.get('pdf_sha256') or filehash(out/'preview/presentation.pdf')!=rr['pdf_sha256']: problems.append('PDF unavailable or stale')
    pages=review['pages']
    if len(pages)!=run['checks']['slides'] or [p['slide'] for p in pages]!=list(range(1,len(pages)+1)): problems.append('incomplete review list')
    for i,page in enumerate(pages):
        if (out/page['path']).resolve()!=Path(rr['previews'][i]).resolve() or filehash(out/page['path'])!=page['sha256']: problems.append('incorrect or stale rendering')
        if page['visual']!='inspected' or page['science']!='verified' or not page['observation'].strip(): problems.append(f"review outstanding page {i+1}")
    if problems: raise ValueError('; '.join(problems))
    src=read(out/'content-map.json')
    for entry in src['source_checks']:
        if filehash(entry['path'])!=entry['sha256']: raise ValueError('source changed since build')
    draft.update(status=args.status,exceptions=review.get('exceptions',[]))
    if isinstance(draft.get('compliance_checks'),dict):draft['compliance_checks'].update(visual_review='visual-review.json',page_checks='page-checks.json',change_record='change-log.json',plan='slide-plan.json')
    if args.fields: draft.update(read(args.fields))
    if draft.get('case_id')!=case['case_id']: raise ValueError('original case id required')
    if draft.get('status') in ['success','completed','complete'] and review.get('unresolved'): raise ValueError('unresolved issues require partial status')
    test=out/'.result-review.json'; save(test,draft)
    report=check_result(args.case,test); save(out/'contract-check.json',report)
    if report['errors']:
        test.unlink(missing_ok=True); raise ValueError(str(report['errors']))
    test.replace(out/'result.json')
    print(json.dumps(dict(status=draft['status'],pages=len(pages),warnings=report['warnings'],result=str(out/'result.json')),ensure_ascii=False))

def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('action',choices=['prep','run','finish'])
    ap.add_argument('--case',type=Path,default=Path('/input/case.json'))
    ap.add_argument('--work',type=Path,default=Path('/app/work'))
    ap.add_argument('--out',type=Path,default=Path('/app/output'))
    ap.add_argument('--plan',type=Path); ap.add_argument('--fields',type=Path)
    ap.add_argument('--dpi',type=int,default=110); ap.add_argument('--timeout',type=int,default=120)
    ap.add_argument('--status',default='success')
    a=ap.parse_args()
    for k in ['case','work','out','plan','fields']:
        if getattr(a,k): setattr(a,k,getattr(a,k).resolve())
    if a.out in [a.case.parent,a.work] or a.out in a.case.parents: ap.error('use a separate output directory')
    try:
        case=read(a.case)
        if a.action=='prep': prep(a,case)
        elif a.action=='run':
            if not a.plan: ap.error('run requires --plan')
            execute(a,case)
        else: finish(a,case)
    except Exception as ex:
        log=dict(stage=a.action,error=type(ex).__name__,detail=str(ex),stack=traceback.format_exc(limit=4))
        save(a.work/'last-error.json',log)
        print(json.dumps(log,ensure_ascii=False),file=sys.stderr);sys.exit(2)
if __name__=='__main__': main()
