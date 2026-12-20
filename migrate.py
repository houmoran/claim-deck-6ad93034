"""Recover editable slide media without copying old layouts or executing links."""
import hashlib
import json
import math
from io import BytesIO
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.enum.chart import XL_CHART_TYPE as CT
from pptx.enum.shapes import MSO_SHAPE_TYPE as ST


MEDIA = ('table', 'chart', 'image')


def _kind(shape):
    if shape.has_table:
        return 'table'
    if shape.has_chart:
        return 'chart'
    if shape._element.tag.endswith('}pic') and shape.shape_type != ST.MEDIA:
        return 'image'
    if shape.shape_type == ST.GROUP:
        return 'group'
    if shape.has_text_frame and shape.text.strip():
        return 'text'
    if shape.is_placeholder and shape.has_text_frame:
        return 'empty placeholder'
    return 'other'


def _extract(shape, kind, out, risks):
    if kind == 'table':
        table = shape.table
        if any(c.is_merge_origin for c in table.iter_cells()):
            risks.append('merged cells flattened; verify header alignment')
        return [[c.text for c in row.cells] for row in table.rows]
    if kind == 'chart':
        chart = shape.chart
        if len(chart.plots) != 1 or chart.chart_type not in (CT.COLUMN_CLUSTERED, CT.BAR_CLUSTERED):
            raise ValueError('only single-plot clustered columns/bars supported')
        if chart.chart_type == CT.BAR_CLUSTERED:
            risks.append('horizontal bars redrawn as columns')
        cats = chart.plots[0].categories
        if cats.depth != 1 or not cats:
            raise ValueError('missing or hierarchical categories')
        labels = [c.label for c in cats]
        if any(not label for label in labels):
            raise ValueError('incomplete category labels')
        data = {}
        for series in chart.series:
            name, values = series.name, list(series.values)
            if not name or name in data:
                raise ValueError('missing or duplicate series name')
            if len(values) != len(labels) or not any(v is not None for v in values):
                raise ValueError('incomplete chart cache')
            if any(v is not None and not math.isfinite(v) for v in values):
                raise ValueError('non-finite chart value')
            data[name] = values
        if not data:
            raise ValueError('no chart series')
        return {'categories': labels, 'series': data}
    if any(float(v) for rect in shape._element.xpath('.//a:srcRect') for v in rect.attrib.values()):
        raise ValueError('cropped image; supply a flattened visible-only export')
    blob = shape.image.blob
    with Image.open(BytesIO(blob)) as image:
        ext = {'JPEG': 'jpg', 'PNG': 'png', 'GIF': 'gif', 'BMP': 'bmp', 'TIFF': 'tif'}.get(image.format)
        if not ext:
            raise ValueError('unsupported picture format')
        image.verify()
    folder = out / 'media'
    folder.mkdir(exist_ok=True)
    dest = folder / (hashlib.sha256(blob).hexdigest() + '.' + ext)
    dest.write_bytes(blob)
    return str(dest)


def migrate(plan, out):
    """Update plan in place; return actionable warnings and inventory every old page."""
    targets = {}
    warnings = []
    start = plan.get('start')
    old = Presentation(start) if start else None
    for n, slide in enumerate(plan['slides'], 1):
        origin = slide.get('origin')
        if origin is None and not slide.get('import_media'):
            continue
        if not old or type(origin) is not int or not 1 <= origin <= len(old.slides):
            warnings.append(f'{n}: missing start or invalid origin {origin!r}; migration skipped')
            slide.pop('origin', None)  # prevent negative indexing in build
            continue
        targets.setdefault(origin, []).append((n, slide))
    if not old:
        return warnings
    out = Path(out).resolve()
    out.mkdir(parents=True, exist_ok=True)
    pages = []
    for origin, src in enumerate(old.slides, 1):
        mapped = targets.get(origin, [])
        objects, risks, candidates = [], [], []
        pages.append(dict(origin=origin, targets=[n for n, _ in mapped], objects=objects, warnings=risks))
        if not mapped:
            risks.append('no destination page')

        def inventory(shapes, parent=None):
            for shape in shapes:
                kind = _kind(shape)
                rec = dict(id=shape.shape_id, name=shape.name, kind=kind, parent=parent, targets=[])
                objects.append(rec)
                if kind in MEDIA:
                    rec['status'] = 'not imported'
                    candidates.append((rec, shape))
                elif kind == 'group':
                    rec['status'] = 'children inventoried separately'
                    inventory(shape.shapes, shape.shape_id)
                elif kind == 'text':
                    rec['status'] = 'manual text review'
                    for n, slide in mapped:
                        fields = [slide.get(k) for k in ('title', 'claim', 'source', 'caption')]
                        if not slide.get('reuse'):
                            fields.extend(slide.get('points') or [])
                            fields.append('\n'.join(slide.get('points') or []))
                        elif parent is None and shape.text != getattr(src.shapes.title, 'text', None):
                            fields.append(shape.text)
                        if shape.name=='folio' and shape.text==f'{n:02d}':
                            fields.append(shape.text)
                        if shape.text in fields:
                            rec['targets'].append(n)
                            rec['status'] = 'text matched'
                else:
                    rec['status'] = 'ignored' if kind == 'empty placeholder' else 'unsupported'

        inventory(src.shapes)
        # Reserve explicitly selected objects before assigning remaining shapes in z-order.
        for n, slide in sorted(mapped, key=lambda row: 'media_id' not in row[1]):
            if slide.get('import_media') is not True:
                continue
            if any(slide.get(key) for key in MEDIA):
                risks.append(f'target {n}: explicit media retained; automatic import skipped')
                continue
            for rec, shape in candidates:
                if 'media_id' in slide:
                    if slide['media_id'] != rec['id']:
                        continue
                elif rec['targets']:
                    continue
                if 'error' in rec:
                    continue
                try:
                    slide[rec['kind']] = _extract(shape, rec['kind'], out, risks)
                except Exception as exc:
                    rec['error'] = f'{type(exc).__name__}: {exc}'
                    continue
                rec['targets'].append(n)
                rec['status'] = 'imported'
                break
            else:
                risks.append(f'target {n}: no suitable media for requested import')
        for rec in objects:
            if rec['status'] in ('not imported', 'unsupported', 'manual text review'):
                risks.append(f"{rec['kind']} #{rec['id']}: {rec.get('error', rec['status'])}")
        warnings.extend(f'origin {origin}: {risk}' for risk in risks)
    report = {'start': str(start), 'pages': pages, 'warnings': warnings}
    (out / 'migration.json').write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    return warnings
