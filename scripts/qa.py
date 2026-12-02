"""Check PPTX package integrity, bounds, native charts and external dependencies."""
import argparse
import json
from pathlib import Path
import posixpath
import zipfile
from lxml import etree as E
from pptx import Presentation

NS = {'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart',
      'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}


def inspect(path, allow_external=False):
    errors, warnings = [], []
    with zipfile.ZipFile(path) as z:
        names = set(z.namelist())
        bad = z.testzip()
        if bad:
            errors.append('CRC error: '+bad)
        charts = []
        tables = 0
        for name in names:
            if name.endswith('.xml') or name.endswith('.rels'):
                try:
                    root = E.fromstring(z.read(name))
                except E.XMLSyntaxError as exc:
                    errors.append(f'{name}: {exc}')
                    continue
                if name.endswith('.rels'):
                    base = '' if name == '_rels/.rels' else posixpath.dirname(posixpath.dirname(name))
                    for r in root:
                        target = r.get('Target')
                        if r.get('TargetMode') == 'External':
                            (warnings if allow_external else errors).append(f'External dependency in {name}: {target}')
                        else:
                            dest = target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join(base, target))
                            if dest not in names:
                                errors.append(f'Missing relationship target {dest} in {name}')
                if name.startswith('ppt/slides/slide'):
                    tables += len(root.findall('.//a:tbl', NS))
                if name.startswith('ppt/charts/chart'):
                    plot = root.find('.//c:plotArea', NS)
                    if plot is None:
                        continue
                    declared = {x.get('val') for ax in list(plot) if E.QName(ax).localname.endswith('Ax') for x in ax.findall('c:axId', NS)}
                    referenced = {x.get('val') for plotkind in list(plot) if E.QName(plotkind).localname.endswith('Chart') for x in plotkind.findall('c:axId', NS)}
                    for axis in referenced-declared:
                        errors.append(f'{name}: undeclared axis {axis}')
                    charts.append({'part': name, 'plots': [E.QName(x).localname for x in plot if E.QName(x).localname.endswith('Chart')], 'series': len(root.findall('.//c:ser', NS))})
    pres = Presentation(path)
    tolerance = 914400*.04
    for i, slide in enumerate(pres.slides, 1):
        for shape in slide.shapes:
            # Rotated source artwork and group-coordinate transforms need visual review.
            if shape.rotation or shape.shape_type == 6:
                continue
            if shape.left < -tolerance or shape.top < -tolerance or shape.left+shape.width > pres.slide_width+tolerance or shape.top+shape.height > pres.slide_height+tolerance:
                warnings.append(f'Slide {i}, shape {shape.shape_id} ({shape.name}): extends outside canvas')
    return {'file': str(path), 'slide_count': len(pres.slides), 'native_tables': tables,
            'native_charts': charts, 'errors': errors, 'warnings': warnings,
            'passed': not errors}


if __name__ == '__main__':
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('deck', type=Path)
    ap.add_argument('--report', type=Path)
    ap.add_argument('--allow-external', action='store_true')
    args = ap.parse_args()
    report = inspect(args.deck, args.allow_external)
    if args.report:
        args.report.parent.mkdir(parents=True, exist_ok=True)
        args.report.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    print(json.dumps(report, ensure_ascii=False, indent=2))
    raise SystemExit(0 if report['passed'] else 1)
