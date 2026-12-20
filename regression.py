from selftest import *
from revise import revise,export
from run import sha
root=Path(sys.argv[1]).resolve();demo(root,True)
p=load(root/'plan.json');next(iter(p['slides'][2]['chart']['series'].values())).reverse();save(root/'swap.json',p)
run(Namespace(case=root/'case.json',plan=root/'swap.json',out=root/'swap',scan=None,pdf=None))
assert len([x for x in load(root/'swap/result.json')['uncertainty'] if 'verify binding' in x])==2
src=root/'out/talk.pptx';h=sha(src);title=Presentation(src).slides[4].shapes.title
edits=[dict(page=5,id=title.shape_id,old=title.text,new='单日观测的边界',source='L5',reason='明确时长')]
dest=revise(src,edits,root/'revision');assert sha(src)==h and Presentation(dest).slides[4].shapes.title.text==edits[0]['new']
try:revise(dest,edits,root/'stale')
except ValueError:print('stale rejected')
else:raise AssertionError()
print(export(dest),load(root/'revision/revision.json')['changed_parts'])
