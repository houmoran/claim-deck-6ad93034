from selftest import *
from run import validate,build
from time import perf_counter
from copy import deepcopy
root=Path(sys.argv[1]).resolve()
demo(root/'wide',True);demo(root/'standard')
plan=load(root/'wide/plan.json');plan.update(start=str(root/'wide/out/talk.pptx'),template=str(root/'standard/template.pptx'))
for i,s in enumerate(plan['slides'],1):
    s.update(origin=i,change='16:9 to 4:3')
    for k in ['image','chart','table']:s.pop(k,None)
for mode in ['text','native']:
    for i,s in enumerate(plan['slides'],1):s['import_media']=mode=='native' and 2<=i<=4
    f=root/(mode+'.json');save(f,plan);out=root/mode;t=perf_counter();run(Namespace(scan=None,case=root/'wide/case.json',plan=f,out=out,pdf=None));elapsed=perf_counter()-t
    a=load(out/'audit.json');pages=a['pages'];count=sum(len(p[k]) for p in pages for k in ['charts','images','tables']);print(mode,count,round(elapsed,2),a['warnings']);assert count==(3 if mode=='native' else 0) and a['pdf_pages']==5
    if mode=='native':assert pages[2]['charts'][0]['series'][0]['values']==[18,21] and all(p['inherited'] for p in pages)
bad=deepcopy(plan);bad['slides'][0].update(master=99,image='invalid.png');log=build(bad,root/'bad.pptx');assert len(log[0]['warnings'])>=2 and not log[1]['warnings']
assert validate({'properties':{'rows':{'type':'array','items':{'required':['id']}}}},{'rows':[{}]})==['$.rows[0].id']
