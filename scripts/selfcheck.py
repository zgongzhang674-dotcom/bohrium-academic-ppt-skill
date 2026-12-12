#!/usr/bin/env python3
"""Reproducible synthetic behavior checks, never official benchmark scores."""
import argparse
import copy
import importlib.util
import json
import os
import sys
import time
from pathlib import Path
from deck import Package,inspect,audit,build,write_json,xp,sha,sub,texts,replace_text,parse,xml
from workflow import check_plan,check_result

def checks(out):
    out=Path(out).resolve(); out.mkdir(parents=True,exist_ok=True); started=time.monotonic(); results=[]
    spec=importlib.util.spec_from_file_location('demo',Path(__file__).resolve().parents[1]/'examples/demo.py'); demo=importlib.util.module_from_spec(spec); spec.loader.exec_module(demo)
    demo.demo(out/'create',True); root=out/'create'; plan=json.loads((root/'slide-plan.json').read_text()); pkg=Package(root/'presentation.pptx'); inv=inspect(pkg)
    def test(name,ok,detail=None):
        results.append(dict(test=name,passed=bool(ok),detail=detail))
    test('create_exact_total_count',len(inv['slides'])==4)
    test('native_notes_on_every_slide',all(s['notes'] and s['notes'][0].strip() for s in inv['slides']))
    test('native_chart_cache_matches_embedded_workbook',audit(pkg)['charts'][0].get('cache_workbook_mismatches')==[])
    native_tables=[xp(pkg.root(s),'.//a:tbl') for s in pkg.slides()]
    test('native_editable_table',sum(map(len,native_tables))==1)
    original=inspect(Package(root/'target-template.pptx'))
    test('original_master_layout_theme_bytes_preserved',original['template_parts']==inv['template_parts'])
    rr=json.loads((root/'preview/render-report.json').read_text())
    test('actual_pdf_and_all_png_pages',rr['status']!='failed' and rr.get('pdf_page_count')==4 and len(rr.get('previews',[]))==4)
    test('all_native_visible_text_found_in_pdf',rr.get('text_probes_missing')==[],rr.get('text_probes_missing'))
    test('specified_example_font_available',not any(f['possible_substitution'] for f in rr.get('fonts',[])))
    chartpart=pkg.related(pkg.slides()[2],'chart')[0]; chartroot=pkg.root(chartpart)
    test('column_labels_use_native_series_values',xp(chartroot,'.//c:ser/c:dLbls/c:showVal/@val')==['1','1'] and not xp(chartroot,'.//c:dLbls//c:tx'))
    exported=(root/'preview/exported-text.txt').read_text(encoding='utf-8').split('\f')[2]
    test('four_exact_values_are_visible_in_result_pdf',all(v in exported for v in ['0.71','0.76','0.68','0.73']))
    build(root/'slide-plan.json',out/'repeat/presentation.pptx')
    test('deterministic_pptx_repeat',sha((root/'presentation.pptx').read_bytes())==sha((out/'repeat/presentation.pptx').read_bytes()))
    # Local edit is deliberately confined to one title; notes, other slides and shared objects must survive.
    edit=dict(case_id='SYNTHETIC-EDIT',mode='edit',base=str(root/'presentation.pptx'),total_slides=4,sources=[dict(id='S1',path=str(root/'source.txt'))],slides=[dict(id='s3',slide=3,role='result',claim='Terminology clarification only',evidence=plan['slides'][2]['evidence'],ops=[dict(op='replace',placeholder_idx=0,before='illustrative',after='synthetic',expected=1)])],change_reason='Synthetic local edit: clarify terminology')
    write_json(out/'edit-plan.json',edit); build(out/'edit-plan.json',out/'edit/presentation.pptx'); edited=Package(out/'edit/presentation.pptx')
    changed=[n for n in pkg.parts if pkg.parts[n]!=edited.parts.get(n)]
    test('local_edit_only_one_slide_part_changed',changed==[pkg.slides()[2]],changed)
    test('local_edit_preserves_all_other_parts',all(pkg.parts[n]==edited.parts[n] for n in pkg.parts if n!=pkg.slides()[2]))
    from render import render
    er=render(out/'edit/presentation.pptx',out/'edit/preview'); test('local_edit_real_export',er['status']!='failed')
    single=copy.deepcopy(plan); single['case_id']='SYNTHETIC-SINGLE-SERIES'; single['total_slides']=1; single.pop('duration_seconds')
    single['base']=str(root/'target-template.pptx'); single['sources'][0]['path']=str(root/'source.txt'); single['slides']=[copy.deepcopy(plan['slides'][2])]
    chartop=next(o for o in single['slides'][0]['ops'] if o['op']=='chart')
    chartop['series']=chartop['series'][1:]
    write_json(out/'single-plan.json',single); build(out/'single-plan.json',out/'single/presentation.pptx')
    singlepkg=Package(out/'single/presentation.pptx'); singlechart=singlepkg.root(singlepkg.related(singlepkg.slides()[0],'chart')[0])
    test('single_series_has_no_redundant_legend',not xp(singlechart,'.//c:legend'))
    sr=render(out/'single/presentation.pptx',out/'single/preview'); visible=(out/'single/preview/exported-text.txt').read_text(encoding='utf-8')
    test('labels_follow_rebuilt_selected_series',sr['status']!='failed' and all(v in visible for v in ['0.76','0.73']) and all(v not in visible for v in ['0.71','0.68']))
    # Reference-slide cloning must isolate chart/workbook and preserve content.
    clone=dict(case_id='SYNTHETIC-CLONE',mode='create',base=str(root/'presentation.pptx'),total_slides=2,sources=[dict(id='S1',path=str(root/'source.txt'))],slides=[])
    for i in range(2):
        s=copy.deepcopy(plan['slides'][2]); s.pop('layout'); s['clone_slide']=3; s['id']=f'clone{i+1}'; s['ops']=[]; clone['slides'].append(s)
    write_json(out/'clone-plan.json',clone); build(out/'clone-plan.json',out/'clone/presentation.pptx'); cp=Package(out/'clone/presentation.pptx')
    chartparts=[cp.related(s,'chart')[0] for s in cp.slides()]; books=[cp.related(c,'package')[0] for c in chartparts]
    test('clones_isolate_mutable_chart_and_workbook',len(set(chartparts))==2 and len(set(books))==2)
    test('clones_have_valid_relationships',not audit(cp)['errors'])
    # Adaptation uses an actual starting deck and maps every source page into the destination template.
    adapt=copy.deepcopy(plan); adapt['case_id']='SYNTHETIC-ADAPT'; adapt['mode']='adapt'; adapt['base']=str(root/'target-template.pptx'); adapt['starting_deck']=str(root/'presentation.pptx'); adapt['sources'][0]['path']=str(root/'source.txt')
    adapt['coverage']=[dict(source_slide=i,destinations=[f's{i}'],objects='all required synthetic content and original notes preserved') for i in range(1,5)]
    write_json(out/'adapt-plan.json',adapt); build(out/'adapt-plan.json',out/'adapt/presentation.pptx'); ap=Package(out/'adapt/presentation.pptx')
    test('adaptation_preserves_all_source_slide_text',[[s['text'] for s in x['shapes']] for x in inv['slides']]==[[s['text'] for s in x['shapes']] for x in inspect(ap)['slides']])
    test('adaptation_target_template_bytes_preserved',original['template_parts']==inspect(ap)['template_parts'])
    ar=render(out/'adapt/presentation.pptx',out/'adapt/preview'); test('adaptation_real_export',ar['status']!='failed')
    # Negative cases verify actual rejected mistakes, not preferred wording.
    bad=copy.deepcopy(plan); bad['slides'][2]['evidence'][0]['quote']='baseline 0.91'
    test('reject_wrong_source_number',bool(check_plan(bad,root)['errors']))
    bad=copy.deepcopy(plan); bad['slides'][2]['calculations'][0]['result']='0.5'
    test('reject_wrong_arithmetic',bool(check_plan(bad,root)['errors']))
    bad=copy.deepcopy(plan); bad['slides'][2]['evidence'][0]['source_id']='DOES-NOT-EXIST'
    test('reject_unknown_source',bool(check_plan(bad,root)['errors']))
    bad=copy.deepcopy(plan); bad['total_slides']=5
    test('reject_wrong_slide_count',bool(check_plan(bad,root)['errors']))
    bad=copy.deepcopy(plan); bad['duration_seconds']=181
    test('reject_wrong_time_sum',bool(check_plan(bad,root)['errors']))
    bad=copy.deepcopy(adapt); bad['coverage']=bad['coverage'][:-1]
    test('reject_unaccounted_source_slide',bool(check_plan(bad,out)['errors']))
    bad=copy.deepcopy(edit); bad['slides'][0]['ops'][0]['before']='absent words'
    write_json(out/'bad-selector.json',bad)
    rejected=False
    try: build(out/'bad-selector.json',out/'should-not-exist.pptx')
    except ValueError: rejected=True
    test('reject_wrong_selector_without_writing',rejected and not (out/'should-not-exist.pptx').exists())
    corrupt=Package(root/'presentation.pptx'); chart=corrupt.related(corrupt.slides()[2],'chart')[0]; cr=corrupt.root(chart); xp(cr,'.//c:numCache/c:pt/c:v')[0].text='0.99'; corrupt.put(chart,cr)
    test('detect_chart_cache_workbook_drift',bool(audit(corrupt)['errors']))
    # Phrase crossing two rich runs: surrounding text and bold run must survive.
    rrshape=parse(b'<p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr b="1"/><a:t>alpha 0.</a:t></a:r><a:r><a:rPr i="1"/><a:t>71 units</a:t></a:r></a:p></p:txBody></p:sp>')
    replace_text(rrshape,'0.71','0.710'); test('cross_run_replacement_retains_surrounding_styles',''.join(xp(rrshape,'.//a:t/text()'))=='alpha 0.710 units' and xp(rrshape,'.//a:rPr/@b')==['1'] and xp(rrshape,'.//a:rPr/@i')==['1'])
    # Actual source image: fit original pixels, keep a native caption and text in another language.
    from PIL import Image,ImageDraw
    im=Image.new('RGB',(400,160),'white'); draw=ImageDraw.Draw(im); draw.rectangle((4,4,395,155),outline='navy',width=8); im.save(out/'synthetic-source.png')
    pic=copy.deepcopy(clone); pic['case_id']='SYNTHETIC-IMAGE'; pic['total_slides']=1; pic['slides']=pic['slides'][:1]
    pic['sources'].append(dict(id='S2',path=str(out/'synthetic-source.png')))
    pic['slides'][0].update(clone_slide=2,claim='Source image and Chinese caption remain visible',notes='Synthetic image insertion example, not a research figure.',evidence=[dict(source_id='S2',locator='entire original synthetic bitmap',kind='image')],ops=[dict(op='text',placeholder_idx=0,text='真实图片与可编辑中文图注'),dict(op='text',placeholder_idx=1,text=''),dict(op='image',path=str(out/'synthetic-source.png'),box=[9.5,4.8,2.5,1.1],source_note='self-authored synthetic image',alt='Complete navy rectangle with all four borders'),dict(op='textbox',name='Chinese caption',box=[.8,5.9,11,.6],text='示例数据用于验证软件，不代表科研结论。',font='Noto Sans CJK SC',font_size=22)])
    write_json(out/'image-plan.json',pic); build(out/'image-plan.json',out/'image/presentation.pptx'); ip=Package(out/'image/presentation.pptx')
    test('embedded_source_pixels_unchanged',any(data==(out/'synthetic-source.png').read_bytes() for n,data in ip.parts.items() if n.startswith('ppt/media/')))
    ir=render(out/'image/presentation.pptx',out/'image/preview'); test('chinese_image_real_export',ir['status']!='failed' and not ir.get('text_probes_missing'))
    test('original_contract_success',not check_result(root/'case.json',root/'result.json')['errors'])
    result=json.loads((root/'result.json').read_text()); result.pop('content_map'); write_json(out/'bad-result.json',result)
    test('reject_missing_original_contract_field',bool(check_result(root/'case.json',out/'bad-result.json')['errors']))
    report=dict(label='SYNTHETIC LOCAL BEHAVIOR CHECKS; NOT OFFICIAL CASES OR BASE-AGENT COMPARISON',passed=sum(t['passed'] for t in results),total=len(results),elapsed_seconds=round(time.monotonic()-started,3),checks=results,visual_review='must be performed separately on actual rendered PNGs')
    write_json(out/'selfcheck-report.json',report); return report

if __name__=='__main__':
    p=argparse.ArgumentParser(description=__doc__); p.add_argument('--out',required=True); args=p.parse_args(); result=checks(args.out); print(json.dumps(result,ensure_ascii=False)); sys.exit(0 if result['passed']==result['total'] else 2)
