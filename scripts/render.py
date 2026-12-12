#!/usr/bin/env python3
"""Render the actual PPTX using LibreOffice; retain honest failure records."""
import argparse
import hashlib
import json
import re
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path
from deck import Package, inspect, write_json, xp

def run(cmd,timeout=120):
    p=subprocess.run(cmd,capture_output=True,text=True,encoding='utf-8',errors='replace',timeout=timeout)
    return dict(command=cmd,returncode=p.returncode,stdout=p.stdout[-6000:],stderr=p.stderr[-3000:])

def render(source,out,dpi=110,timeout=120):
    source=Path(source).resolve(); out=Path(out).resolve(); out.mkdir(parents=True,exist_ok=True)
    started=time.monotonic(); report=dict(source=str(source),source_sha256=hashlib.sha256(source.read_bytes()).hexdigest(),status='failed',steps=[],warnings=[],previews=[],visual_inspection='not_performed_by_script')
    try:
        office=shutil.which('libreoffice') or shutil.which('soffice')
        if not office: raise RuntimeError('actual Office renderer unavailable; no mock preview produced')
        poppler=all(shutil.which(tool) for tool in ('pdftoppm','pdftotext','pdfinfo'))
        report['office_version']=run([office,'--version'],15)['stdout'].strip()
        with tempfile.TemporaryDirectory(prefix='evidence-slides-') as temp:
            temp=Path(temp); export=temp/'export'; export.mkdir(); profile=temp/'profile'
            command=[office,'-env:UserInstallation='+profile.as_uri(),'--headless','--convert-to','pdf:impress_pdf_Export','--outdir',str(export),str(source)]
            step=run(command,timeout); report['steps'].append(step); fresh=export/(source.stem+'.pdf')
            if step['returncode'] or not fresh.is_file() or fresh.stat().st_size<100: raise RuntimeError('LibreOffice did not create a fresh PDF; see renderer log')
            pdf=out/(source.stem+'.pdf'); shutil.copyfile(fresh,pdf)
        pkg=Package(source); inv=inspect(pkg)
        if poppler:
            info=run(['pdfinfo',str(pdf)],20); report['steps'].append(info)
            page_match=re.search(r'^Pages:\s+(\d+)',info['stdout'],re.M)
            if not page_match: raise RuntimeError('cannot establish real PDF page count')
            report['pdf_page_count']=int(page_match.group(1)); report['pptx_slide_count']=len(inv['slides'])
            if report['pdf_page_count']!=len(inv['slides']): raise RuntimeError('PDF/PPTX page count mismatch')
            prefix=out/'slide'; p=run(['pdftoppm','-png','-r',str(dpi),str(pdf),str(prefix)],timeout); report['steps'].append(p)
            previews=sorted(out.glob('slide-*.png'))
            if p['returncode'] or len(previews)!=report['pdf_page_count']: raise RuntimeError('not every actual PDF page produced a PNG; use a fresh preview directory')
            full=subprocess.run(['pdftotext','-layout','-enc','UTF-8',str(pdf),'-'],capture_output=True,check=True,timeout=30).stdout.decode('utf-8','replace')
            (out/'exported-text.txt').write_text(full,encoding='utf-8'); pages=full.split('\f')
            linear=subprocess.run(['pdftotext','-raw','-enc','UTF-8',str(pdf),'-'],capture_output=True,timeout=30).stdout.decode('utf-8','replace').split('\f')
        else:
            import fitz
            previews=[];pages=[];linear=[]
            with fitz.open(str(pdf)) as doc:
                report.update(pdf_page_count=len(doc),pptx_slide_count=len(inv['slides']),rasterizer='PyMuPDF')
                if len(doc)!=len(inv['slides']): raise RuntimeError('PDF/PPTX page count mismatch')
                for i,pg in enumerate(doc,1):
                    page=out/f'slide-{i:0{len(str(len(doc)))}d}.png'
                    pg.get_pixmap(matrix=fitz.Matrix(dpi/72,dpi/72),alpha=False).save(str(page))
                    previews.append(page); pages.append(pg.get_text(sort=True));linear.append(pg.get_text())
            (out/'exported-text.txt').write_text('\f'.join(pages),encoding='utf-8')
        missing=[]; cross_checked=[]
        for i,s in enumerate(inv['slides']):
            actual=re.sub(r'\s+','',pages[i]) if i<len(pages) else ''
            for obj in s['shapes']:
                # A text probe is diagnostic, not an exact font/layout oracle.
                expected=[re.sub(r'\s+','',line) for line in obj['text'].split('\n') if line.strip()]
                absent=[line for line in expected if line not in actual]
                raw=re.sub(r'\s+','',linear[i]) if i<len(linear) else ''
                if absent and all(line in raw for line in absent):
                    cross_checked.append(dict(slide=i+1,shape_id=obj['id'],method='raw order'))
                absent=[line for line in absent if line not in raw]
                if (obj.get('placeholder') or {}).get('type')=='sldNum' and absent==['‹#›'] and re.search(r'(?<!\d)'+str(i+1)+r'(?!\d)',pages[i]):
                    cross_checked.append(dict(slide=i+1,shape_id=obj['id'],method='possible resolved slide field, verify footer'))
                    absent=[]
                if absent: missing.append(dict(slide=i+1,shape_id=obj['id'],expected=absent[:8]))
        report['text_probes_missing']=missing; report['confirmed_in_alternate_order']=cross_checked
        if missing: report['warnings'].append('some native text was not found verbatim on its PDF page; inspect for clipping, substitution or extraction order')
        fonts=set()
        for n in pkg.parts:
            if n.endswith('.xml'):
                try: fonts.update(xp(pkg.root(n),'.//a:latin/@typeface | .//a:ea/@typeface'))
                except Exception: pass
        matches=[]
        if shutil.which('fc-match'):
            for font in sorted(f for f in fonts if f and not f.startswith('+')):
                actual=run(['fc-match','--format','%{family}',font],10)['stdout'].strip()
                substituted=font.lower() not in [x.strip().lower() for x in actual.split(',')]
                matches.append(dict(requested=font,resolved=actual,possible_substitution=substituted))
            if any(f['possible_substitution'] for f in matches): report['warnings'].append('font substitutions detected; compare required fonts and inspect real export')
        else: report['warnings'].append('font discovery unavailable')
        report.update(status='rendered_requires_visual_review',pdf=str(pdf),pdf_sha256=hashlib.sha256(pdf.read_bytes()).hexdigest(),previews=[str(p) for p in previews],fonts=matches)
    except Exception as ex: report['error']=str(ex)
    report['elapsed_seconds']=round(time.monotonic()-started,3); write_json(out/'render-report.json',report); return report

def main():
    ap=argparse.ArgumentParser(description=__doc__); ap.add_argument('source'); ap.add_argument('--out-dir',required=True); ap.add_argument('--dpi',type=int,default=110); ap.add_argument('--timeout',type=int,default=120); args=ap.parse_args()
    result=render(args.source,args.out_dir,args.dpi,args.timeout)
    print(json.dumps({k:result[k] for k in ('status','error','pdf','warnings') if k in result},ensure_ascii=False))
    if result['status']=='failed': sys.exit(2)

if __name__=='__main__': main()
