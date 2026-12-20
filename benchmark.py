from run import Presentation,build,audit,load,save,export,Path,sys
from copy import deepcopy
from pypdf import PdfReader
from time import perf_counter

def test(root):
    gold=load(root/'plan.json');rows=[]
    for fault in ('clean','chart','table','notes','image','title','overflow','missing-page'):
        spec=deepcopy(gold);s=spec['slides']
        if fault=='chart':s[2]['chart']['series']['水温 (°C)'][1]=23
        if fault=='table':s[1]['table'][2][1]='上午'
        if fault=='notes':s[2]['notes']=''
        if fault=='image':del s[3]['image']
        if fault=='title':s[4]['title']='长期趋势'
        if fault=='overflow':s[2]['boxes']={'points':[.85,.38,.33,.46]}
        if fault=='missing-page':s.pop()
        folder=root/fault;folder.mkdir(exist_ok=True);deck=folder/'talk.pptx';pdf=deck.with_suffix('.pdf');build(spec,deck);export(deck)
        t=perf_counter();baseline=len(Presentation(deck).slides)!=5 or len(PdfReader(pdf).pages)!=5;mid=perf_counter();report=audit(deck,pdf,gold);end=perf_counter()
        rows.append(dict(fault=fault,baseline=baseline,audit=bool(report['warnings']),warnings=report['warnings'],ms=[round(1000*(mid-t)),round(1000*(end-mid))]));print(rows[-1]);save(root/'benchmark.json',rows)
if __name__=='__main__':test(Path(sys.argv[1]).resolve())
