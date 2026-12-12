"""Resolve actual inherited geometry and transplant a source object graph onto a target layout."""
from deck import (Package, NS, xp, tag, shape_id, shape_name, shape_record, shapes, texts,
                  relpath, resolve, el, sub, sha, xml, set_text, EMU, next_id)
from evidence import series_info
import posixpath, copy
from pathlib import Path

def phinfo(obj):
    ph=xp(obj,'./*/p:nvPr/p:ph')
    return (int(ph[0].get('idx','0')),ph[0].get('type','obj')) if ph else (None,None)

def part_size(pkg):
    sz=xp(pkg.root('ppt/presentation.xml'),'./p:sldSz')[0]
    return [int(sz.get(k))/EMU for k in ('cx','cy')]

def inherited(pkg,part,obj):
    rec=shape_record(obj)
    if rec['box_inches']: return rec['box_inches']
    idx,kind=phinfo(obj)
    if idx is None: return None
    for rel in ['slideLayout','slideMaster']:
        parent=pkg.related(part,rel)
        if not parent: continue
        part=parent[0]
        for x in shapes(pkg.root(part)):
            i,k=phinfo(x)
            match=i==idx if rel=='slideLayout' else k==({'ctrTitle':'title','subTitle':'body','obj':'body','pic':'body','tbl':'body','chart':'body'}.get(kind,kind))
            if match:
                rec=shape_record(x)
                if rec['box_inches']: return rec['box_inches']
                kind=k
    return None

def note_text(pkg,part):
    return '\n'.join(''.join(xp(p,'.//a:t/text()')) for n in pkg.related(part,'notesSlide')
                     for obj in shapes(pkg.root(n)) if phinfo(obj)[1]=='body' for p in xp(obj,'./p:txBody/a:p'))

def object_record(pkg,part,obj):
    i,t=phinfo(obj)
    out=dict(id=shape_id(obj),name=shape_name(obj),type=t or shape_record(obj)['kind'],idx=i,box=inherited(pkg,part,obj),text=texts(obj))
    if xp(obj,'.//c:chart'): out['series']=series_info(pkg,part,obj)
    if xp(obj,'.//a:tbl'): out['rows']=[[''.join(xp(cell,'.//a:t/text()')) for cell in xp(r,'./a:tc')] for r in xp(obj,'.//a:tbl/a:tr')]
    if xp(obj,'.//a:blip'): out['image_refs']=xp(obj,'.//a:blip/@r:embed')
    return out

def describe(pkg):
    def describe_part(i,part):
        root=pkg.root(part)
        return dict(index=i,part=part,name=xp(root,'./p:cSld/@name'),objects=[object_record(pkg,part,o) for o in shapes(root)],notes=note_text(pkg,part))
    return dict(inches=part_size(pkg),layouts=[describe_part(i,n) for i,n in enumerate(pkg.layouts(),1)],
                slides=[describe_part(i,n) for i,n in enumerate(pkg.slides(),1)])

def link(src,dst,owner,new_owner,rel,memo):
    kind=rel.get('Type').split('/')[-1]
    if rel.get('TargetMode')=='External' or kind in ('slide','oleObject','control','vbaProject','externalLink','hyperlink'):
        raise ValueError('source relationship requires explicit native review: '+kind)
    old=resolve(owner,rel.get('Target'))
    if old not in memo:
        if kind not in ('chart','image','package','chartStyle','chartColorStyle','themeOverride','diagramData','diagramDrawing','diagramLayout','diagramQuickStyle','diagramColors'):
            raise ValueError('unsupported source dependency: '+kind)
        dest=dst.unique(posixpath.dirname(old),'import_',Path(old).suffix)
        dst.parts[dest]=src.parts[old]; memo[old]=dest
        types=src.root('[Content_Types].xml')
        mime=next((x.get('ContentType') for x in types if x.get('PartName')=='/'+old),None)
        mime=mime or next((x.get('ContentType') for x in types if x.get('Extension','').lower()==Path(old).suffix[1:].lower()),None)
        if not mime: raise ValueError('unknown part type '+old)
        dst.content_type(dest,mime)
        rs=src.rels(old)
        # Inside each copied part relationship IDs stay stable. Only their targets change.
        for r in rs:
            d=link(src,dst,old,dest,r,memo)
            r.set('Target',posixpath.relpath(d,posixpath.dirname(dest)))
        if len(rs): dst.put(relpath(dest),rs)
    return memo[old]

def content(obj):
    _,kind=phinfo(obj)
    if kind in ('dt','sldNum','ftr','hdr'): return False
    if kind and obj.tag==tag('p:sp') and not texts(obj).strip() and not xp(obj,'.//*[local-name()="oMath"]'): return False
    return True

def place(obj,b):
    tr=xp(obj,'./p:spPr/a:xfrm | ./p:xfrm | ./p:grpSpPr/a:xfrm')
    if not tr:
        pr=xp(obj,'./p:spPr')
        if not pr: raise ValueError('object lacks transform')
        node=el('a:xfrm'); pr[0].insert(0,node); sub(node,'a:off'); sub(node,'a:ext')
    else: node=tr[0]
    x,y,w,h=b
    if min(w,h)<0: raise ValueError('invalid object extent')
    for kind,keys,vals in [('off',('x','y'),(x,y)),('ext',('cx','cy'),(w,h))]:
        a=xp(node,'./a:'+kind)[0]
        for k,v in zip(keys,vals): a.set(k,str(round(v*EMU)))

def copy_objects(src,dst,part,spec,root,rows):
    tree=xp(root,'./p:cSld/p:spTree')[0]
    sw,sh=part_size(src); w,h=part_size(dst)
    for take in spec.get('take',[]):
        ix=take['slide']
        if not 1<=ix<=len(src.slides()): raise ValueError('invalid source slide')
        owner=src.slides()[ix-1]; source=src.root(owner)
        if xp(source,'./p:cSld/p:spTree/*[local-name()="AlternateContent"]'): raise ValueError('alternate slide objects require native transfer')
        selected={str(k) for k in take.get('ids',[])}
        objects=[o for o in shapes(source) if content(o) and ('ids' not in take or shape_id(o) in selected)]
        if 'ids' in take and {shape_id(o) for o in objects}!=selected: raise ValueError('invalid or empty source object in take.ids')
        x,y,ww,hh=take.get('region',[0,0,w,h])
        if ww<=0 or hh<=0 or x<0 or y<0 or x+ww>w+.01 or y+hh>h+.01: raise ValueError('target region outside slide')
        scale=min(ww/sw,hh/sh)
        ids={}; memo={}; fresh=next_id(root)
        for o in objects:
            for v in xp(o,'.//p:cNvPr/@id'):
                ids[v]=str(fresh); fresh+=1
        for o in objects:
            obj=copy.deepcopy(o); old_id=shape_id(o); idx,kind=phinfo(o)
            entry=dict(source_slide=ix,source_shape=old_id,source_name=shape_name(o),destination=spec['id'],destination_part=part)
            title=kind in ('title','ctrTitle') and not take.get('region') and take.get('use_title',True)
            target=[a for a in shapes(root) if phinfo(a)[1] in ('title','ctrTitle') and not texts(a).strip()]
            body=kind in ('obj','body','subTitle') and o.tag==tag('p:sp') and not take.get('region') and old_id not in take.get('boxes',{}) and take.get('use_body',True)
            if body: target=[a for a in shapes(root) if phinfo(a)==(idx,kind) and not texts(a).strip()]
            simple=not xp(o,'.//a:fld | .//a:hlinkClick | .//*[local-name()="oMath"] | .//a:rPr[@baseline] | .//a:br | .//a:p[a:r[2]] | .//a:pPr[@lvl>0]')
            if (title or body) and target and simple:
                set_text(target[0],'\n'.join(''.join(xp(p,'.//a:t/text()')) for p in xp(o,'./p:txBody/a:p')))
                entry.update(destination_shape=shape_id(target[0]),method='target title placeholder' if title else 'target body placeholder')
            else:
                b=inherited(src,owner,o)
                if b is None: raise ValueError(f'cannot resolve original geometry on {ix}/{old_id}')
                box=[x+(ww-sw*scale)/2+b[0]*scale,y+(hh-sh*scale)/2+b[1]*scale,b[2]*scale,b[3]*scale]
                place(obj,take.get('boxes',{}).get(old_id,box))
                for ph in xp(obj,'./*/p:nvPr/p:ph'): ph.getparent().remove(ph)
                for nv in xp(obj,'.//p:cNvPr'): nv.set('id',ids[nv.get('id')])
                for c in xp(obj,'.//a:stCxn | .//a:endCxn'):
                    if c.get('id') not in ids: raise ValueError('transfer connected objects as a unit')
                    c.set('id',ids[c.get('id')])
                for node in obj.iter():
                    for key,rid in list(node.attrib.items()):
                        if not key.startswith('{'+NS['r']+'}'): continue
                        r=next(r for r in src.rels(owner) if r.get('Id')==rid)
                        dest=link(src,dst,owner,part,r,memo)
                        newid=dst.relation(part,dest,r.get('Type').split('/')[-1])
                        rs=dst.rels(part); next(k for k in rs if k.get('Id')==newid).set('Type',r.get('Type'));dst.put(relpath(part),rs)
                        node.set(key,newid)
                tree.append(obj)
                entry.update(destination_shape=shape_id(obj),method='native copy')
            rows.append(entry)

def complete_map(pkg,plan,generated,src,transfers):
    planned=dict(generated)
    result=[]; previous={}
    if plan.get('previous_map'):
        import json
        previous=json.loads(Path(plan['previous_map']).read_text('utf-8-sig'))
        if len(previous['slides'])!=len(pkg.slides()): raise ValueError('previous mapping count differs')
        if plan['mode']!='edit': raise ValueError('previous_map is for scoped edits')
        for rec,part in zip(previous['slides'],pkg.slides()):
            if rec.get('sha256')!=sha(pkg.original[part]): raise ValueError('stale previous mapping for '+part)
    for i,n in enumerate(pkg.slides(),1):
        spec=planned.get(n)
        if spec is None:
            raw=[texts(o) for o in shapes(pkg.root(n)) if content(o) and texts(o).strip()]
            spec=dict(id='unchanged-'+str(i),role='unchanged',claim=raw[0] if raw else '',evidence=[dict(source_id='starting-deck',locator=f'original slide {i}',page=i,kind='native_object')])
        if previous:
            prev=previous['slides'][i-1]
            if n not in planned:
                spec={k:v for k,v in prev.items() if k in ('id','role','claim','evidence','calculations','seconds','uncertainty','qualification')}
            else:
                spec=dict(spec,previous_claim=prev.get('claim'),previous_evidence=prev.get('evidence'))
        if plan.get('timings'):spec['seconds']=plan['timings'][i-1]
        items=[object_record(pkg,n,o) for o in shapes(pkg.root(n)) if content(o)]
        row={k:v for k,v in spec.items() if k!='ops'}
        row.update(slide=i,part=n,native_objects=items,layout_part=pkg.related(n,'slideLayout')[0],
                   speaker_notes=note_text(pkg,n),sha256=sha(pkg.parts[n]))
        result.append(row)
    sources=list(plan['sources'])
    for s in previous.get('sources',[]):
        if not any(s['id']==x['id'] for x in sources): sources.append(s)
    if plan['mode']=='edit' and not any(s['id']=='starting-deck' for s in sources):
        sources.append(dict(id='starting-deck',path=plan['base']))
    coverage=plan.get('coverage',[])
    if src and plan.get('strict_transfer'):
        expected={(i,shape_id(o)) for i,n in enumerate(src.slides(),1) for o in shapes(src.root(n)) if content(o)}
        got=set()
        for row in transfers:
            pair=(row['source_slide'],row['source_shape'])
            exists=[o for o in shapes(pkg.root(row['destination_part'])) if shape_id(o)==row['destination_shape']]
            if not exists: raise ValueError('transferred object subsequently removed')
            got.add(pair)
        if expected!=got: raise ValueError('unaccounted source objects: '+str(sorted(expected-got)))
        for i,n in enumerate(src.slides(),1):
            text=note_text(src,n).strip()
            dest=[x for x in result if any(t['slide']==i for t in x.get('take',[]))]
            if not dest or (text and not any(text in x['speaker_notes'] for x in dest)):
                raise ValueError(f'missing original page or speaker notes: {i}')
        coverage=[dict(source_slide=i,destinations=[x['id'] for x in result if any(t['slide']==i for t in x.get('take',[]))]) for i in range(1,len(src.slides())+1)]
    return dict(case_id=plan['case_id'],sources=sources,slides=result,coverage=coverage,object_transfers=transfers)
