"""Synthetic chart and adversarial checks. Run in a new folder, never on a formal case."""
from pathlib import Path
import argparse, json, sys, subprocess, copy
import demo
from deck import write_json, Package, sha, build, inspect
from workflow import check_plan
from talk import compile_plan

def run(dest):
    dest=dest.resolve(); dest.mkdir(parents=True,exist_ok=True)
    source=dest/'input';source.mkdir(exist_ok=True)
    work=dest/'work';work.mkdir(exist_ok=True)
    methods=Path(__file__).resolve().parents[1]/'scripts'
    demo.template(source/'template.pptx')
    (source/'lab.txt').write_text('Synthetic timings, same machine, one run per option.\nBefore 15.40 ms\nAfter 12.20 ms\nNo repeated measurements.\n')
    contract=['case_id','status','editable_source','export_artifact','content_map','compliance_checks','exceptions']
    case=dict(case_id='illustration',output_contract=contract); write_json(source/'case.json',case)
    evidence=[['lab',1,'line 2','Before 15.40 ms'],['lab',1,'line 3','After 12.20 ms'],['lab',1,'line 4','No repeated measurements.']]
    footer=dict(op='text',placeholder_idx=11,text='Synthetic demonstration    /    lab.txt, lines 1–4')
    plan=dict(mode='create',base=str(source/'template.pptx'),total_slides=2,duration_seconds=60,layout=2,
              sources={'lab':str(source/'lab.txt')},style={'font':'Noto Sans CJK SC'},slides=[
        dict(role='result',seconds=35,title='The second run took 3.20 ms less',evidence=evidence,
             notes='Compare the two measurements on the same machine. The difference is descriptive.',
             points=[['Same machine','One observation per option.'],['Open question','Will the gap persist across runs?']],
             exhibit=dict(op='chart',name='Latency',categories=['Before','After'],series=[dict(name='Time in ms',refs=['1.1','2.1'])],number_format='0.00'),
             calculations=[dict(kind='difference',operands=['15.40','12.20'],result='3.20')],caption='Elapsed time (ms), synthetic example. Lower is faster.',ops=[footer]),
        dict(role='limitation',seconds=25,title='The experiment needs replication',points=['Each option ran once.','Repeat both tests under matched load.'],
             notes='The observations cannot establish a stable advantage. Repeat both conditions before choosing.',
             evidence=[evidence[-1]],ops=[footer])])
    tests={}
    def execute(mode,p):
        f=work/(mode+'.json');write_json(f,p)
        cmd=[sys.executable,str(methods/'talk.py'),'run','--plan',str(f),'--case',str(source/'case.json'),'--out',str(dest/mode),'--work',str(work)]
        subprocess.run(cmd,check=True)
        return json.loads((dest/mode/'content-map.json').read_text())
    cmap=execute('create',plan); src=dest/'create/presentation.pptx'
    tests['two_bound_values']=[b['raw'] for b in cmap['bound_values']]==['15.40','12.20']
    edit=dict(mode='edit',base=str(src),total_slides=2,duration_seconds=60,timings=[35,25],previous_map=str(dest/'create/content-map.json'),sources=plan['sources'],
              change_reason='Shorten closing title',slides=[dict(slide=2,role='limitation',claim='Replication is needed',evidence=[evidence[-1]],
                  ops=[dict(op='replace',placeholder_idx=0,before='The experiment needs replication',after='Replication is needed')])])
    emap=execute('edit',edit)
    source_pkg=Package(src);edited=Package(dest/'edit/presentation.pptx')
    tests['all_pages_mapped_after_local_edit']=len(emap['slides'])==2 and emap['slides'][0]['claim']==cmap['slides'][0]['claim']
    tests['unchanged_chart_slide']=all(edited.parts.get(k)==v for k,v in source_pkg.parts.items() if k!=source_pkg.slides()[1])
    adapt=dict(mode='adapt',base=plan['base'],starting_deck=str(src),total_slides=2,duration_seconds=60,sources=plan['sources'],layout=2,
               slides=[dict(from_slide=i,role=s['role'],claim=s['claim'],seconds=s['seconds'],evidence=s['evidence'],ops=[footer],exact_notes=True)
                       for i,s in enumerate(cmap['slides'],1)])
    amap=execute('adapt',adapt)
    tests['all_objects_copied']=len(amap['object_transfers'])==sum(len(x['native_objects']) for x in cmap['slides'])
    tests['original_spoken_notes']=[s['speaker_notes'] for s in amap['slides']]==[s['speaker_notes'] for s in cmap['slides']]
    tests['native_roundtrip_renders']=all((dest/'create/preview'/f'slide-{i}.png').read_bytes()==(dest/'adapt/preview'/f'slide-{i}.png').read_bytes() for i in (1,2))
    def reject(key,p,part):
        f=work/(key+'.json');write_json(f,p); invalid=work/(key+'.pptx')
        try:
            q=compile_plan(f,case,work);write_json(f,q);build(f,invalid)
        except (ValueError,FileNotFoundError) as e:
            tests[key]=part in str(e) and not invalid.exists();return
        tests[key]=False
    p=copy.deepcopy(plan);p['slides'][0]['exhibit']['series'][0]['values']=[15.04,12.2]; reject('wrong_manual_value',p,'conflicts')
    p=copy.deepcopy(plan);p['slides'][0]['evidence'][1][1]=2;reject('wrong_page',p,'quotation not found')
    p=copy.deepcopy(plan);p['duration_seconds']=55;reject('wrong_time',p,'sum')
    p=copy.deepcopy(adapt);p['slides'][0].pop('from_slide');p['slides'][0]['take']=[{'slide':1,'ids':['2']}];reject('silently_dropped_chart',p,'unaccounted source objects')
    p=copy.deepcopy(edit);p['slides'][0]['ops'][0]['name']='Title';reject('ambiguous_selector',p,'one selector')
    p=copy.deepcopy(plan);p['slides'][0]['layout']=0;reject('zero_layout',p,'1-based')
    p=copy.deepcopy(plan);p['slides'][0]['exhibit']=dict(op='image',path='missing.png');reject('missing_figure',p,'figure missing')
    write_json(dest/'roundtrip-checks.json',tests)
    print(json.dumps(tests,indent=2))
    if not all(tests.values()): raise SystemExit(1)
if __name__=='__main__':
    parser=argparse.ArgumentParser(description=__doc__);parser.add_argument('--out',required=True,type=Path)
    run(parser.parse_args().out)
