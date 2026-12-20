from run import Path, Presentation, save, load, sha, export, sys
from zipfile import ZipFile
from lxml import etree as ET

def revise(src, edits, out):
    deck=Presentation(src); changes={}; out.mkdir(parents=True,exist_ok=False)
    for e in edits:
        if e['page']<1 or not e['reason'] or not e['old'] or not e['source']:raise ValueError(e)
        slide=deck.slides[e['page']-1]; name=str(slide.part.partname)[1:]
        root=changes.setdefault(name,slide._element)
        hits=[x for x in root.xpath('.//p:sp') if x.xpath('./p:nvSpPr/p:cNvPr/@id')==[str(e['id'])]]
        runs=[t for x in hits for t in x.xpath('./p:txBody/a:p/a:r/a:t') if t.text==e['old']]
        if len(runs)!=1:raise ValueError('ambiguous or stale text: '+str(e))
        runs[0].text=e['new']
    dest=out/'talk.pptx'
    with ZipFile(src) as z:
        with ZipFile(dest,'x') as w:
            for f in z.namelist():w.writestr(f,ET.tostring(changes[f],encoding='UTF-8',xml_declaration=True) if f in changes else z.read(f),compress_type=8)
        with ZipFile(dest) as w:
            diff=[f for f in z.namelist() if z.read(f)!=w.read(f)]
            if set(diff)!=set(changes):raise ValueError('unintended change or no-op')
    if len(Presentation(dest).slides)!=len(deck.slides):raise ValueError('page count')
    report=dict(original=sha(src),revision=sha(dest),changed_parts=diff,changes=edits)
    save(out/'revision.json',report);return dest

if __name__=='__main__':
    src,patch,out=map(Path,sys.argv[1:]);print(export(revise(src.resolve(),load(patch),out.resolve())))
