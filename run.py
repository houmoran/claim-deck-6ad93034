import argparse, hashlib, json, os, re, shutil, subprocess, tempfile, sys
from pathlib import Path
from pptx import Presentation
from build import build
from audit import audit
from migrate import migrate

def load(path): return json.loads(Path(path).read_text('utf-8-sig'))
def save(path,data):
    tmp=path.with_suffix('.tmp'); tmp.write_text(json.dumps(data,ensure_ascii=False,indent=2),encoding='utf-8'); tmp.replace(path)
def sha(path): return hashlib.sha256(Path(path).read_bytes()).hexdigest()
def extract(p):
    if p.suffix.lower()=='.pdf':
        from pypdf import PdfReader
        return [x.extract_text() or '' for x in PdfReader(p).pages]
    if p.suffix.lower()=='.pptx':
        return ['\n'.join(s.text if s.has_text_frame else str([[c.text for c in r.cells] for r in s.table.rows]) if s.has_table else s.name for s in sl.shapes) for sl in Presentation(p).slides]
    if p.suffix.lower()=='.docx':
        from docx import Document
        d=Document(p); return [x.text for x in d.paragraphs]+[' | '.join(c.text for c in r.cells) for t in d.tables for r in t.rows]
    return p.read_text('utf-8-sig').splitlines()

def scan(root,out):
    info=[]
    for p in sorted(root.rglob('*')):
        if not p.is_file() or p.is_symlink(): continue
        row={'path':str(p),'sha256':sha(p)}; info.append(row)
        try:
            if p.suffix.lower()=='.pptx':
                d=Presentation(p); row['size']=[d.slide_width,d.slide_height];row['masters']=[[[l.name,[(s.placeholder_format.idx,s.name) for s in l.placeholders]] for l in m.slide_layouts] for m in d.slide_masters]
            if p.suffix.lower() in ('.pdf','.pptx','.txt','.md','.docx','.csv','.json'):
                f=out/f'source-{len(info)}.txt'; row['index']=str(f)
                f.write_text('\n'.join(f'[{i}] {x}' for i,x in enumerate(extract(p),1)),encoding='utf-8')
        except Exception as e: row['error']=str(e)
    save(out/'inventory.json',info)

def export(deck):
    with tempfile.TemporaryDirectory() as td:
        root=Path(td).resolve(); pdf=root/'talk.pdf'; exe=shutil.which('soffice') or shutil.which('libreoffice')
        if exe:
            engine='LibreOffice';cmd=[exe,'-env:UserInstallation='+(root/'profile').as_uri(),'--headless','--convert-to','pdf','--outdir',str(root),str(deck)]
        elif os.name=='nt':
            engine='PowerPoint';cmd=['powershell','-NoProfile','-NonInteractive','-Command',"$ErrorActionPreference='Stop';$a=New-Object -ComObject PowerPoint.Application;$p=$a.Presentations.Open($env:FOLIO_IN,-1,0,0);try{$p.SaveAs($env:FOLIO_OUT,32);foreach($s in $p.Slides){$s.Export((Join-Path $env:FOLIO_ROOT ($s.SlideIndex.ToString()+'.png')),'PNG',1280)}}finally{$p.Close()}"]
        else: raise RuntimeError('No soffice; use installed renderer and --pdf')
        env=dict(os.environ,FOLIO_IN=str(deck),FOLIO_OUT=str(pdf),FOLIO_ROOT=str(root))
        try:subprocess.run(cmd,check=True,timeout=120,env=env)
        except subprocess.CalledProcessError:
            if engine!='PowerPoint' or pdf.exists():raise
            print('PowerPoint failed before PDF creation; retry once',file=sys.stderr)
            subprocess.run(cmd,check=True,timeout=120,env=env)
        shutil.copyfile(pdf,deck.with_suffix('.pdf'))
        for f in root.glob('*.png'): shutil.copyfile(f,deck.parent/f.name)
        return engine

def fields(c):
    if isinstance(c,dict):
        for k in ('required','required_fields','fields','properties','outputs'):
            if isinstance(c.get(k),(dict,list)):return fields(c[k])
        return list(c)
    if isinstance(c,list): return [x if isinstance(x,str) else x.get('name',x.get('field',x.get('key','?'))) for x in c if isinstance(x,(dict,str))]
    return re.findall(r'`([A-Za-z_][\w]*)`',str(c))

def validate(schema,value,path='$'):
    if not isinstance(schema,dict):return []
    types={'object':dict,'array':list,'number':(int,float),'integer':int,'string':str,'boolean':bool}
    t=schema.get('type');errors=[]
    if isinstance(t,str) and t in types and (not isinstance(value,types[t]) or (isinstance(value,bool) and t in ('integer','number'))):return [path+' expected '+t]
    if isinstance(value,dict):
        for k in schema.get('required',schema.get('required_fields',[])):
            if isinstance(k,str) and k not in value:errors.append(path+'.'+k)
        for k,child in schema.get('properties',{}).items():
            if k in value:errors.extend(validate(child,value[k],path+'.'+k))
    if isinstance(value,list):
        for j,obj in enumerate(value):errors.extend(validate(schema.get('items'),obj,f'{path}[{j}]'))
    return errors

def bind(s,checks):
    from decimal import Decimal
    chart=s['chart']; rows=[]
    for key,values in chart['series'].items():
        for j,label in enumerate(chart['categories']):
            row=dict(series=key,category=label,verified=False); rows.append(row)
            try:
                idx,snip,unit=s['bindings'][key][j];row.update(ref=idx,snippet=snip,unit=unit,value=values[j])
                if idx<1 or not checks[idx-1].get('quote_found'):continue
                norm=lambda x:''.join(x.split()).replace('−','-')
                if norm(snip) not in norm(checks[idx-1]['reference']['quote']):continue
                if unit and unit not in key+' '+s.get('caption',''):continue
                m=re.fullmatch(re.escape(norm(str(label)))+r'[:：=,，|]?([+-]?(?:\d+\.?\d*|\.\d+)(?:[Ee][+-]?\d+)?)'+re.escape(norm(unit)),norm(snip))
                if m and values[j] is not None:row['verified']=Decimal(m[1])==Decimal(str(values[j]))
            except (KeyError,IndexError,TypeError,ValueError,ArithmeticError):pass
    return rows

def run(a):
    out=a.out.resolve();out.mkdir(exist_ok=True,parents=True)
    if a.scan:return scan(a.scan.resolve(),out)
    c=load(a.case); required=fields(c.get('output_contract',{})); issues=[]; log=[]; evidence=[]
    r={'case_id':c.get('case_id'),'status':'partial','sources':{},'uncertainty':issues,'change_log':log,'evidence':evidence,'main_result':{},'provenance':{'case':sha(a.case),'version':'1.0','python':sys.version.split()[0]}}
    r['provenance']['version']='2.0'
    def checkpoint():
        missing=[k for k in required if k not in r or r[k] is None]+validate(c.get('output_contract'),r)
        r['contract_coverage']={'required':required,'missing':missing,'all_present':bool(required) and not missing}
        save(out/'result.json',r)
    checkpoint()
    try:
        plan=load(a.plan);slides=plan['slides'];save(out/'input-plan.json',plan)
        if plan.get('start'):
            issues.extend(migrate(plan,out));r['migration']='migration.json'
        save(out/'plan.json',plan)
        if not required: issues.append('Review output_contract manually')
        if len(slides)!=plan.get('count',len(slides)): issues.append('slide count mismatch')
        if 'seconds' in plan and sum(s.get('seconds',0) for s in slides)!=plan['seconds']:issues.append('timing mismatch')
        cache={}
        for path in [plan.get('template'),plan.get('start')]+[s.get('image') for s in slides]:
            if path and Path(path).is_file():r['sources'][path]=sha(path)
        for n,s in enumerate(slides,1):
            item=dict(s,page=n,checks=[]);evidence.append(item)
            if not all(s.get(k) for k in ('source','notes','claim','refs')):issues.append(f'{n}: incomplete evidence/notes')
            for ref in s.get('refs',[]):
                path=ref['file']; check={'reference':ref}; item['checks'].append(check)
                try:
                    if path not in cache: r['sources'][path]=sha(path);cache[path]=extract(Path(path))
                    idx=int(ref['index']); assert idx>0
                    unit=cache[path][idx-1];compact=lambda t:''.join(t.split()).casefold()
                    check['quote_found']=bool(compact(ref['quote'])) and compact(ref['quote']) in compact(unit)
                    if not check['quote_found']:issues.append(f'{n}: verify quote at {path}:{idx}')
                except Exception as e:check['error']=str(e);issues.append(f'{n}: missing or unreadable source {path}')
            if s.get('chart'):
                item['point_checks']=bind(s,item['checks'])
                for row in item['point_checks']:
                    if not row['verified']:issues.append(f"{n}: verify binding {row['series']} / {row['category']}")
                quotes=' '.join(x['reference']['quote'] for x in item['checks'] if x.get('quote_found'))
                numbers={float(v) for v in re.findall(r'[-+]?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?',quotes.replace('−','-'))}
                item['unmatched_values']=[v for values in s['chart']['series'].values() for v in values if v is not None and float(v) not in numbers]
                if item['unmatched_values']:issues.append(f'{n}: chart numbers not located in verified quotes; check units and derivation')
            if s.get('uncertainty'):issues.append(f"{n}: {s['uncertainty']}")
        checkpoint();deck=out/'talk.pptx'; pdf=out/'talk.pdf';log.extend(build(plan,deck));r['main_result']={'pptx':deck.name,'slides':len(slides),'plan':'plan.json'};checkpoint()
        for i,x in enumerate(log,1):
            for w in x.get('warnings',[]):issues.append(f'{i}: {w}')
        engine=None
        try:
            if a.pdf: shutil.copyfile(a.pdf,pdf);engine='external'
            else:engine=export(deck)
        except Exception as e:issues.append('export failed: '+str(e))
        previews=[]
        if engine:
            r['main_result']['pdf']=pdf.name;previews=[pdf.name]
            if shutil.which('pdftoppm'):
                try:subprocess.run(['pdftoppm','-scale-to','1280','-png',str(pdf),str(out/'page')],timeout=60,check=True)
                except Exception as e: issues.append('PNG: '+str(e))
            previews.extend(sorted(p.name for p in out.glob('*.png')))
        r['rendering']={'backend':engine,'previews':previews,'ok':bool(engine),'status':'ok' if engine else 'failed'}; checkpoint()
        report=audit(deck,pdf if engine else out/'not-rendered.pdf',plan); save(out/'audit.json',report);r['audit']='audit.json';issues.extend(report['warnings'])
        for k,v in plan.get('outputs',{}).items():
            if k not in r:r[k]=r.get(v[1:]) if isinstance(v,str) and v.startswith('@') else v
        checkpoint()
        if not issues and r['contract_coverage']['all_present'] and r['case_id']:r['status']='ok'
    except Exception as e:
        issues.append(type(e).__name__+': '+str(e));checkpoint();raise
    checkpoint();print(r['status'],r['contract_coverage'],issues[:10])
if __name__=='__main__':
    p=argparse.ArgumentParser();p.add_argument('--scan',type=Path);p.add_argument('--case',type=Path,default=Path('/input/case.json'));p.add_argument('--plan',type=Path,default=Path('/app/work/plan.json'));p.add_argument('--out',type=Path,default=Path('/app/output'));p.add_argument('--pdf',type=Path);run(p.parse_args())
