"""Read-only checks on the saved PPTX and, independently, its PDF export."""
import hashlib
import math
import re
import unicodedata
from pathlib import Path

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT


def _norm(value):
    return ''.join(unicodedata.normalize('NFKC', str(value)).split())


def _signature(layout):
    master = layout.slide_master
    theme = master.part.part_related_by(RT.THEME)
    return tuple(hashlib.sha256(p.blob).hexdigest() for p in (layout.part, master.part, theme))


def _geometry(shapes, width, height, warnings):
    # Compare content boxes, not intentional decoration behind them. Units: points.
    boxes = []
    for s in shapes:
        dims = (s.left, s.top, s.width, s.height)
        if None in dims:
            warnings.append(f'{s.name} 无法确定边界')
            continue
        x, y, w, h = [v / 12700 for v in dims]
        angle = math.radians(s.rotation)
        c, t = abs(math.cos(angle)), abs(math.sin(angle))
        dx, dy = (w*c + h*t)/2, (h*c + w*t)/2
        l, r = x+w/2-dx, x+w/2+dx
        top, b = y+h/2-dy, y+h/2+dy
        if min(l, top, width-r, height-b) < -0.5:
            warnings.append(f'{s.name} 越界')
        if not (s.has_chart or s.has_table or (s.has_text_frame and s.text.strip())
                or s.shape_type in (MSO_SHAPE_TYPE.PICTURE, MSO_SHAPE_TYPE.GROUP)):
            continue
        if s.shape_type == MSO_SHAPE_TYPE.PICTURE and w*h >= .95*width*height:
            continue
        for name, x1, y1, x2, y2 in boxes:
            a = min(r, x2)-max(l, x1)
            d = min(b, y2)-max(top, y1)
            if min(a, d) > 1 and a*d > .05*min((r-l)*(b-top), (x2-x1)*(y2-y1)):
                warnings.append(f'{name} 与 {s.name} 边框疑似重叠')
        boxes.append((s.name, l, top, r, b))


def _leaves(shapes):
    for s in shapes:
        if s.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from _leaves(s.shapes)
        else:
            yield s


def _contents(slide, warnings):
    texts, images, charts, tables = [], [], [], []
    fonts, sizes = set(), set()
    for s in _leaves(slide.shapes):
        roots = [s.element]
        if s.has_text_frame and s.text.strip():
            texts.append(s.text)
        if s.shape_type == MSO_SHAPE_TYPE.PICTURE:
            try:
                image = s.image
                images.append({'name': s.name, 'pixels': list(image.size),
                               'sha256': hashlib.sha256(image.blob).hexdigest()})
            except Exception as exc:
                warnings.append(f'{s.name} 无法读取图像：{exc}')
        if s.has_table:
            rows = [[cell.text for cell in row.cells] for row in s.table.rows]
            tables.append(rows)
            texts.extend(v for row in rows for v in row if v.strip())
        if s.has_chart:
            try:
                chart = s.chart
                roots.append(chart._chartSpace)
                charts.append({'categories': [str(x.label) for x in chart.plots[0].categories],
                               'series': [{'name': st.name, 'values': list(st.values)}
                                          for st in chart.series]})
            except Exception as exc:
                warnings.append(f'{s.name} 图表读取失败：{exc}')
        for root in roots:
            fonts.update(root.xpath('.//a:latin/@typeface | .//a:ea/@typeface | .//a:cs/@typeface'))
            sizes.update(int(v)/100 for v in root.xpath('.//a:rPr/@sz | .//a:defRPr/@sz'))
    notes = slide.notes_slide.notes_text_frame if slide.has_notes_slide else None
    return dict(text='\n'.join(texts), images=images, charts=charts, tables=tables,
                notes=notes.text if notes else '', fonts=sorted(fonts), font_sizes=sorted(sizes))


def _check_data(spec, page, warnings):
    table = spec.get('table')
    if table:
        rows = table
        if isinstance(table, dict):
            headers = table.get('headers') or table.get('columns') or table.get('header')
            rows = ([headers] if headers else []) + list(table.get('rows', []))
        if not rows or not any([list(map(_norm, r)) for r in rows] ==
                               [list(map(_norm, r)) for r in data] for data in page['tables']):
            warnings.append('表格缺失或表头、数据与计划不一致')
    chart = spec.get('chart')
    if not chart:
        return
    if not page['charts']:
        warnings.append('缺少可核对的原生图表')
        return
    actual = page['charts'][0]
    labels = chart.get('categories', chart.get('labels'))
    if labels and list(map(_norm, labels)) != list(map(_norm, actual['categories'])):
        warnings.append('图表分类与计划不一致')
    series = chart.get('series') or [chart]
    if isinstance(series, dict):
        series = [{'name': k, 'values': v} for k, v in series.items()]
    if len(series) != len(actual['series']):
        warnings.append('图表系列数与计划不一致')
    for i, (wanted, saved) in enumerate(zip(series, actual['series']), 1):
        if isinstance(wanted, dict):
            if wanted.get('name') and _norm(wanted['name']) != _norm(saved['name']):
                warnings.append(f'图表系列 {i} 名称不一致')
            wanted = wanted.get('values', wanted.get('data'))
        values = saved['values']
        if not wanted or len(wanted) != len(values) or any(
                a != b and (a is None or b is None or not math.isclose(float(a), float(b)))
                for a, b in zip(wanted, values)):
            warnings.append(f'图表系列 {i} 数据与计划不一致')


def _export(page, actual, warnings):
    fonts = set()

    def visit(text, cm, tm, font, size):
        if text.strip() and font:
            fonts.add(re.sub(r'^/?(?:[A-Z]{6}\+)?', '', str(font.get('/BaseFont', ''))))

    text = page.extract_text(visitor_text=visit) or ''
    count = len(page.images)
    if actual['images'] and not count:
        warnings.append('PDF 未检测到位图')
    if actual['text'] and not fonts:
        warnings.append('PDF 未识别文字字体')
    if '\ufffd' in text or '\x00' in text:
        warnings.append('PDF 文字存在替换字符或空字符')
    normalized = _norm(text)
    missing = [v for v in actual['text'].splitlines() if v.strip() and _norm(v) not in normalized]
    if missing:
        warnings.append(f'PDF 未完整提取 {len(missing)} 项文本，首项：{missing[0][:60]}')
    return dict(text=text, images=count, fonts=sorted(fonts), missing=missing)


def audit(deck, pdf, plan):
    """Return JSON-safe evidence; geometry is a heuristic, not a visual sign-off."""
    prs = Presentation(deck)
    specs = plan['slides']
    warnings, pages = [], []
    width, height = prs.slide_width.pt, prs.slide_height.pt
    if len(specs) != len(prs.slides):
        warnings.append(f'计划 {len(specs)} 页，PPTX {len(prs.slides)} 页')
    signatures = None
    if plan.get('template'):
        try:
            template = Presentation(Path(plan['template']))
            signatures = {_signature(lay) for m in template.slide_masters for lay in m.slide_layouts}
            if (template.slide_width, template.slide_height) != (prs.slide_width, prs.slide_height):
                warnings.append('页面尺寸与模板不一致')
        except Exception as exc:
            warnings.append(f'无法核对模板：{exc}')
    exported = None
    if pdf and pdf.is_file():
        try:
            from pypdf import PdfReader
            exported = list(PdfReader(pdf).pages)
            if len(exported) != len(prs.slides):
                warnings.append(f'PDF {len(exported)} 页，PPTX {len(prs.slides)} 页')
        except Exception as exc:
            warnings.append(f'PDF 读取失败：{exc}')
    else:
        warnings.append('未找到 PDF，未检查导出结果')
    for i, slide in enumerate(prs.slides):
        spec = specs[i] if i < len(specs) else {}
        issues = []
        page = _contents(slide, issues)
        layout = slide.slide_layout
        page.update(page=i+1, title=spec.get('title', ''), warnings=issues, pdf=None,
                    layout=layout.name, master=str(layout.slide_master.part.partname), inherited=None)
        if signatures is not None:
            try:
                page['inherited'] = _signature(layout) in signatures
                if not page['inherited']:
                    issues.append('版式、母版或主题与模板不一致')
            except Exception as exc:
                issues.append(f'无法核对继承：{exc}')
        _geometry(slide.shapes, width, height, issues)
        body, notes = _norm(page['text']), _norm(page['notes'])
        for key in ('title', 'claim', 'caption'):
            if spec.get(key) and _norm(spec[key]) not in body:
                issues.append(f'正文未找到计划中的 {key}')
        for j, point in enumerate(spec.get('points') or [], 1):
            if _norm(point) not in body:
                issues.append(f'正文未找到要点 {j}')
        if not notes or (spec.get('notes') and _norm(spec['notes']) not in notes):
            issues.append('备注缺失或与计划不一致')
        if spec.get('source') and _norm(spec['source']) not in body+notes:
            issues.append('正文及备注未找到计划来源')
        if spec.get('image') and not page['images']:
            issues.append('缺少计划图片')
        try:
            _check_data(spec, page, issues)
        except (TypeError, ValueError, AttributeError) as exc:
            issues.append(f'计划数据无法比对：{exc}')
        if exported is not None:
            if i >= len(exported):
                issues.append('PDF 缺页')
            else:
                try:
                    page['pdf'] = _export(exported[i], page, issues)
                except Exception as exc:
                    issues.append(f'PDF 页面解析失败：{exc}')
        pages.append(page)
        warnings.extend(f'第 {i+1} 页：{msg}' for msg in issues)
    return dict(pages=pages, warnings=warnings, size_pt=[width, height],
                pdf_pages=None if exported is None else len(exported))
