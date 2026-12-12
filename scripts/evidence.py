"""Line-locked values, cited PDF regions and narrow chart/table corrections."""
import io, re, zipfile, math, unicodedata, subprocess
from decimal import Decimal
from pathlib import Path
from deck import Package, NS, xp, tag, parse, xml, resolve, sha, relpath, select, replace_text, shape_id

def normal(x):
    return ' '.join(unicodedata.normalize('NFKC',str(x)).replace('−','-').replace('\x01',' ').split())

def bind(spec, op, ledger):
    """A reference E.N is the Nth decimal token in checked quotation E. One-based."""
    def val(ref,where):
        if not re.fullmatch(r'[1-9]\d*\.[1-9]\d*',str(ref)):
            raise ValueError('reference must be a string like "1.2"')
        e,n=map(int,ref.split('.'))
        cite=spec['evidence'][e-1]
        q=normal(cite.get('quote',''))
        if not q: raise ValueError('numeric binding needs a verified quote')
        tokens=re.findall(r'[-+]?(?:\d+(?:\.\d+)?|\.\d+)(?:[Ee][-+]?\d+)?',q)
        if n>len(tokens): raise ValueError(f"{spec['id']} {ref}: only {len(tokens)} number tokens")
        v=tokens[n-1]
        ledger.append(dict(slide_id=spec['id'],target=where,source_id=cite['source_id'],locator=cite['locator'],
                           page=cite.get('page'),quote=q,ref=ref,raw=v))
        return v
    def numbers(refs,original,key):
        out=[float(val(r,f'{key}/point-{j}')) for j,r in enumerate(refs,1)]
        if original is not None and list(map(Decimal,map(str,original)))!=list(map(Decimal,map(str,out))):
            raise ValueError(f'{key}: manual value conflicts with primary source')
        return out
    for i,series in enumerate(op.get('series',[]) if isinstance(op.get('series'),list) else [],1):
        if 'refs' in series:
            series['values']=numbers(series['refs'],series.get('values'),f'{op.get("name","chart")}/series-{i}')
    for i,row in enumerate(op.get('rows',[]),1):
        for j,cell in enumerate(row,1):
            if isinstance(cell,dict) and 'ref' in cell:
                row[j-1]=val(cell['ref'],f'table/{i}/{j}')+cell.get('suffix','')
    if 'ref' in op and op['op'] in ('chart_value','cell'):
        got=val(op['ref'],op['op']+'/'+str(op.get('shape_id',op.get('name'))))
        if 'after' in op and Decimal(str(op['after']))!=Decimal(got): raise ValueError('correction conflicts with cited value')
        op['after']=got

def region(path, page, rect, dest):
    """PDF points, top-left. Never reconstruct missing pixels."""
    from PIL import Image
    if int(page)<1 or len(rect)!=4: raise ValueError('PDF crop needs page>=1 and [left,top,right,bottom] in points')
    x,y,r,b=map(float,rect)
    dest=Path(dest); dest.parent.mkdir(parents=True,exist_ok=True)
    import shutil
    if not shutil.which('pdftoppm'):
        import fitz
        with fitz.open(str(path)) as doc:
            pg=doc[int(page)-1]
            if not (0<=x<r<=pg.rect.width and 0<=y<b<=pg.rect.height): raise ValueError('PDF crop outside page')
            pg.get_pixmap(matrix=fitz.Matrix(3,3),clip=fitz.Rect(x,y,r,b),alpha=False).save(str(dest))
        return sha(dest.read_bytes())
    data=subprocess.run(['pdftoppm','-png','-singlefile','-f',str(page),'-l',str(page),'-r','216',str(path)],capture_output=True,check=True,timeout=45).stdout
    with Image.open(io.BytesIO(data)) as im:
        if not (0<=x<r<=im.width/3 and 0<=y<b<=im.height/3): raise ValueError('PDF figure region outside actual page')
        im.crop(tuple(round(z*3) for z in (x,y,r,b))).save(dest)
    return sha(dest.read_bytes())

def chart_parts(pkg,part,obj):
    ids=xp(obj,'.//c:chart/@r:id')
    if len(ids)!=1: raise ValueError('expected one native chart')
    relation=next(r for r in pkg.rels(part) if r.get('Id')==ids[0])
    name=resolve(part,relation.get('Target'))
    return relation,name

def series_info(pkg,part,obj):
    _,n=chart_parts(pkg,part,obj)
    def values(a,k):
        return xp(a,'./c:'+k+'//c:pt/c:v/text()') or xp(a,'./c:'+k+'/c:v/text()')
    return [dict(name=values(a,'tx'),categories=values(a,'cat'),values=values(a,'val')) for a in xp(pkg.root(n),'.//c:ser')]

def sheet_data(data):
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        strs=[''.join(xp(t,'.//s:t/text()')) for t in xp(parse(z.read('xl/sharedStrings.xml')),'.//s:si')] if 'xl/sharedStrings.xml' in z.namelist() else []
        names=xp(parse(z.read('xl/workbook.xml')),'.//s:sheet/@name')
        if len(names)!=1: raise ValueError('multi-sheet workbook requires manual range check')
        root=parse(z.read('xl/worksheets/sheet1.xml'))
        def value(c):
            v=''.join(xp(c,'./s:v/text() | ./s:is//s:t/text()'))
            return strs[int(v)] if c.get('t')=='s' else v
        return names[0],root,{c.get('r'):value(c) for c in xp(root,'.//s:c')}

def correct(pkg,part,root,op):
    obj=select(root,op)
    if op['op']=='cell':
        row,col=op['row'],op['column']
        if min(row,col)<1: raise ValueError('1-based table row/column')
        tc=xp(obj,'.//a:tbl/a:tr')[row-1].findall(tag('a:tc'))[col-1]
        if ''.join(xp(tc,'.//a:t/text()'))!=str(op['before']): raise ValueError('table before value differs')
        replace_text(tc,str(op['before']),str(op['after'])); return
    relation,n=chart_parts(pkg,part,obj)
    ser,idx=op['series'],op['point']
    if min(ser,idx)<1: raise ValueError('1-based series and point')
    # Change only the chart and workbook when private. Fork shared dependencies.
    original_books=pkg.related(n,'package')
    if len(original_books)!=1: raise ValueError('requires one embedded data workbook')
    chart_users=sum(pkg.related(p,'chart').count(n) for p in pkg.slides())
    book_users=sum(pkg.related(p,'package').count(original_books[0]) for p in pkg.parts if p.startswith('ppt/charts/') and p.endswith('.xml'))
    new=pkg.clone(n) if chart_users>1 or book_users>1 else n
    rs=pkg.rels(part)
    import posixpath
    next(r for r in rs if r.get('Id')==relation.get('Id')).set('Target',posixpath.relpath(new,posixpath.dirname(part)))
    if len(xp(root,'.//c:chart[@r:id="'+relation.get('Id')+'"]'))>1: raise ValueError('shared chart ID on one slide')
    if new!=n: pkg.put(relpath(part),rs)
    books=pkg.related(new,'package')
    if len(books)!=1: raise ValueError('requires one embedded data workbook')
    bk=books[0]; raw=pkg.parts[bk]
    sheet,ws,cells=sheet_data(raw)
    chart=pkg.root(new)
    ref=xp(chart,'.//c:ser')[ser-1].find('c:val/c:numRef',NS)
    if ref is None: raise ValueError('supports numeric category-series charts')
    formula=xp(ref,'./c:f/text()')[0].replace('$','')
    m=re.fullmatch(r"(.+)!([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?",formula)
    if not m or m[1].strip("'")!=sheet or (m[4] and m[2]!=m[4]) or idx>int(m[5] or m[3])-int(m[3])+1:
        raise ValueError('requires simple vertical category range on first sheet')
    key=m[2]+str(int(m[3])+idx-1)
    pt=xp(ref,f'./c:numCache/c:pt[@idx="{idx-1}"]/c:v')[0]
    cell=xp(ws,f'.//s:c[@r="{key}"]')[0]
    if xp(cell,'./s:f') or cell.get('t','n')!='n': raise ValueError('will not replace a formula or non-numeric cell')
    if not (Decimal(pt.text)==Decimal(cells[key])==Decimal(str(op['before']))): raise ValueError('chart cache / workbook / before mismatch')
    v=Decimal(str(op['after']))
    if not v.is_finite(): raise ValueError('not finite')
    pt.text=format(v,'f'); xp(cell,'./s:v')[0].text=pt.text
    buff=io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(raw)) as src, zipfile.ZipFile(buff,'w') as dst:
        for z in src.infolist():
            dst.writestr(z,xml(ws) if z.filename=='xl/worksheets/sheet1.xml' else src.read(z.filename))
    pkg.parts[bk]=buff.getvalue(); pkg.put(new,chart)
