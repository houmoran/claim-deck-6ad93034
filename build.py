import math,unicodedata
from pptx import Presentation
from pptx.util import Pt
from pptx.enum.text import MSO_ANCHOR,MSO_AUTO_SIZE,PP_ALIGN
from pptx.enum.dml import MSO_THEME_COLOR as Color
from pptx.enum.chart import XL_CHART_TYPE,XL_LEGEND_POSITION
from pptx.chart.data import CategoryChartData
from pptx.oxml.xmlchemy import OxmlElement
from PIL import Image

def build(plan,dest):
    d=Presentation(plan['template']);old=Presentation(plan['start']) if plan.get('start') else None
    for item in list(d.slides._sldIdLst):
        d.part.drop_rel(item.rId);d.slides._sldIdLst.remove(item)
    W,H=d.slide_width.pt,d.slide_height.pt
    def box(x,y,w,h):return tuple(Pt(v) for v in (x*W,y*H,w*W,h*H))
    logs=[]
    for i,s in enumerate(plan['slides'],1):
        warn=[]
        media=next((k for k in ('table','chart','image') if s.get(k)),None)
        if media=='image':
            try:
                with Image.open(s['image']) as pic:pic.verify()
            except Exception as e:warn.append('image unavailable: '+str(e));media=None
        mi=s.get('master',0)
        if not 0<=mi<len(d.slide_masters):warn.append('master unavailable');mi=0
        layouts=d.slide_masters[mi].slide_layouts
        ln=s.get('layout',0 if i==1 else 1)
        if not 0<=ln<len(layouts):warn.append('layout unavailable');ln=0
        slide=d.slides.add_slide(layouts[ln]);title=slide.shapes.title
        body=next((p for p in slide.placeholders if p.placeholder_format.type in (2,4,7) and p.has_text_frame),None)
        rec={'page':i,'layout':layouts[ln].name,'master':str(layouts[ln].slide_master.part.partname),'warnings':warn,'mapping':{}};logs.append(rec)
        if old and s.get('origin'):
            src=old.slides[s['origin']-1];rec['before']=[x.text for x in src.shapes if x.has_text_frame];rec['origin']=s['origin'];rec['change']=s.get('change','reflow')
            if s.get('reuse'):s['points']=[v for v in rec['before'] if v and v!=getattr(src.shapes.title,'text',None)]
        for p in list(slide.placeholders):
            if p not in [title,body]:p._element.getparent().remove(p._element)
        def bounds(p):
            return [float(v or 0)/dim for v,dim in zip((p.left,p.top,p.width,p.height),(d.slide_width,d.slide_height)*2)]
        area=None
        if body is not None and title is not None and i>1:
            x,y,w,h=bounds(body);tx,ty,tw,th=bounds(title)
            if .55<=w<=1-x+.001 and .45<=h<=1-y+.01 and 0<=x and .10<=y<=.4 and ty+th<=y+.005 and tw>.4:
                area=(x,y,w,min(h,.90-y));rec['content_frame']=area;rec['title_frame']=[tx,ty,tw,th]
        def fit(key,r):
            if key in s.get('boxes',{}):return s['boxes'][key]
            if area and key=='title':return rec['title_frame']
            if area and key not in ('source','folio'):
                a,b,c,e=r;x,y,w,h=area
                return x+(a-.06)*w/.88,y+(b-.19)*h/.70,c*w/.88,e*h/.70
            return r
        def write(key,lines,rect,size,target=None,bold=False,color=Color.TEXT_1):
            rect=box(*fit(key,rect));obj=target if target is not None else slide.shapes.add_textbox(*rect)
            obj.left,obj.top,obj.width,obj.height=rect;obj.name=key
            rec['mapping'][key]=obj.placeholder_format.idx if obj.is_placeholder else 'textbox'
            tf=obj.text_frame;tf.clear();tf.auto_size=MSO_AUTO_SIZE.NONE;tf.word_wrap=True;tf.vertical_anchor=MSO_ANCHOR.MIDDLE if key in ('title','claim') else MSO_ANCHOR.TOP
            tf.margin_top=tf.margin_bottom=tf.margin_left=tf.margin_right=0
            size=plan.get('sizes',{}).get(key,size);rows=0
            for j,text in enumerate(lines):
                p=tf.add_paragraph() if j else tf.paragraphs[0];p.text=text;p.alignment=PP_ALIGN.LEFT;p.space_before=Pt(0);p.space_after=Pt(9 if key=='points' else 0);p.line_spacing=1.06
                pp=p._p.get_or_add_pPr();pp.set('marL','0');pp.set('indent','0');pp.append(OxmlElement('a:buNone'))
                for r in p.runs:
                    r.font.size=Pt(size);r.font.bold=bold;r.font.color.theme_color=color
                    if plan.get('font'):
                        r.font.name=plan['font'];ea=OxmlElement('a:ea');ea.set('typeface',plan['font']);r._r.get_or_add_rPr().append(ea)
                for line in text.splitlines():rows+=math.ceil(sum(1 if unicodedata.east_asian_width(c) in 'WF' else .55 for c in line)*size/obj.width.pt)
            if rows*1.23*size+max(0,len(lines)-1)*9>obj.height.pt:warn.append(key+' may overflow; shorten or change boxes')
        cover=i==1 and not media and not s.get('points')
        write('title',[s['title']],(.06,.28 if cover else .04,.88,.19 if cover else .14),34 if cover else 29,title,True)
        write('claim',[s['claim']],(.06,.5 if cover else .19,.88,.15),22 if cover else 20,body,True,Color.ACCENT_1)
        if s.get('points'):write('points',s['points'],(.06,.38,.33 if media else .85,.46),18)
        if media:
            x=.43 if s.get('points') else .06
            l,t,w,h=box(*fit('media',(x,.36,.94-x,.42)))
            if media=='image':
                with Image.open(s['image']) as im:a,b=im.size
                scale=min(w/a,h/b);pw,ph=int(a*scale),int(b*scale);slide.shapes.add_picture(s['image'],l+(w-pw)//2,t+(h-ph)//2,pw,ph)
            if media=='table':
                data=s['table'];tbl=slide.shapes.add_table(len(data),len(data[0]),l,t,w,h).table
                for y,row in enumerate(data):
                    for z,v in enumerate(row):
                        c=tbl.cell(y,z);c.text=str(v);c.vertical_anchor=MSO_ANCHOR.MIDDLE
                        for p in c.text_frame.paragraphs:p.font.size=Pt(15);p.font.bold=y==0
            if media=='chart':
                data=CategoryChartData();data.categories=s['chart']['categories']
                for name,vals in s['chart']['series'].items():
                    if len(vals)!=len(data.categories):raise ValueError('category/value length mismatch')
                    data.add_series(name,vals)
                chart=slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED,l,t,w,h,data).chart;chart.has_legend=True;chart.legend.position=XL_LEGEND_POSITION.BOTTOM;chart.font.size=Pt(13)
            write('caption',[s.get('caption','')],(x,.80,.94-x,.09),13)
        write('source',[s['source']],(.06,.92,.80,.07),12)
        write('folio',[f'{i:02d}'],(.89,.92,.09,.06),12,None,True,Color.ACCENT_1)
        slide.notes_slide.notes_text_frame.text=s['notes']+'\n'+s['source']
    d.save(dest);return logs
