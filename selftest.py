import sys
from pathlib import Path
from argparse import Namespace
from run import Presentation,run,save,load
from PIL import Image,ImageDraw

def demo(root,wide=False):
    root.mkdir(exist_ok=True,parents=True)
    d=Presentation()
    if wide:d.slide_width=int(d.slide_height*16/9)
    d.save(root/'template.pptx');sl=d.slides.add_slide(d.slide_layouts[1]);sl.shapes.title.text='使用同一支探头';sl.placeholders[1].text='方法：同一支探头，先后采样。';d.save(root/'old.pptx')
    im=Image.new('RGB',(560,210),'white');pen=ImageDraw.Draw(im);pen.rectangle((10,40,270,180),fill='#17435d');pen.rectangle((290,40,550,180),fill='#528e86');im.save(root/'sample.png')
    rows=['同一地点的两次水温记录','方法：同一支探头，先后采样。','表 1：上午 18 °C，下午 21 °C。','图 1：两个采样时段的示意色块。','仅观测一天，不能推断季节趋势。']
    f=root/'source.txt';f.write_text('\n'.join(rows),encoding='utf8');slides=[]
    for i,(title,text) in enumerate(zip(['水温在一天内如何变化？','使用同一支探头','下午读数高出 3 °C','采样时段示意','一次观察的边界'],rows),1):
        slides.append(dict(title=title,claim=text,source=f'模拟观测记录 L{i}',seconds=20,points=[],notes=['先明确这只是一次观测。','保持仪器一致，接下来比较两次读数。','差值为 21 减 18，不作显著性推断。','色块只标示时段，不代表温度大小。','需要跨季节复测。'][i-1],refs=[dict(file=str(f),index=i,quote=text)]))
    slides[1].update(origin=1,change='明确测量顺序',table=[['顺序','时段'],['1','上午'],['2','下午']],caption='采样顺序，见记录 L3',refs=slides[1]['refs']+slides[2]['refs'])
    slides[2].update(chart=dict(categories=['上午','下午'],series={'水温 (°C)':[18,21]}),caption='表 1 重绘 | 水温 (°C)',points=['差值 = 21 − 18','单位：°C'])
    slides[2]['bindings']={'水温 (°C)':[[1,'上午 18 °C','°C'],[1,'下午 21 °C','°C']]}
    for s,role in zip(slides,['问题','方法','比较','读图','边界']):s['role']=role
    slides[3].update(image=str(root/'sample.png'),caption='图 1 | 左：上午，右：下午')
    plan=dict(template=str(root/'template.pptx'),start=str(root/'old.pptx'),slides=slides,count=5,seconds=100)
    save(root/'plan.json',plan);save(root/'case.json',dict(case_id='demo',output_contract=['evidence','main_result','rendering','sources','uncertainty']))
    run(Namespace(case=root/'case.json',plan=root/'plan.json',out=root/'out',scan=None,pdf=None))
    pages=load(root/'out/audit.json')['pages'];assert len(pages)==5 and all(p['inherited'] for p in pages)
    assert pages[2]['charts'][0]['series'][0]['values']==[18,21] and pages[1]['tables'] and pages[3]['images']
if __name__=='__main__': demo(Path(sys.argv[1]).resolve(),'--wide' in sys.argv)
