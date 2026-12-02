"""Inventory every OOXML slide, style, relationship and embedded asset locally."""
import argparse
from collections import Counter
import hashlib
import json
from pathlib import Path
import posixpath
import shutil
import zipfile

from lxml import etree as ET

NS = {'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
      'p': 'http://schemas.openxmlformats.org/presentationml/2006/main',
      'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}


def analyze(source, output):
    output.mkdir(parents=True, exist_ok=True)
    colors, fonts, sizes, layouts = Counter(), Counter(), Counter(), Counter()
    report = {'source': source.name, 'sha256': hashlib.sha256(source.read_bytes()).hexdigest(), 'slides': []}
    with zipfile.ZipFile(source) as z:
        names = z.namelist()
        def xml(name):
            return ET.fromstring(z.read(name))
        def rels(name):
            rp = posixpath.join(posixpath.dirname(name), '_rels', posixpath.basename(name) + '.rels')
            if rp not in names:
                return {}
            return {e.get('Id'): {'type': e.get('Type').rsplit('/', 1)[-1],
                    'target': e.get('Target') if e.get('TargetMode') == 'External' else posixpath.normpath(posixpath.join(posixpath.dirname(name), e.get('Target'))),
                    'external': e.get('TargetMode') == 'External'} for e in xml(rp)}
        pres = xml('ppt/presentation.xml')
        dim = pres.find('p:sldSz', NS)
        report['canvas'] = {k: int(dim.get(k)) for k in ('cx', 'cy')}
        report['canvas_inches'] = {k: round(v / 914400, 5) for k, v in report['canvas'].items()}
        pr = rels('ppt/presentation.xml')
        report['themes'] = {}
        for name in names:
            if name.startswith('ppt/theme/') and name.endswith('.xml'):
                root = xml(name)
                report['themes'][name] = {'colors': {ET.QName(c).localname: [dict(v.attrib) for v in c] for c in root.findall('.//a:clrScheme/*', NS)},
                    'fonts': [dict(x.attrib) for x in root.findall('.//a:fontScheme//*', NS) if x.get('typeface')]}
        for index, sid in enumerate(pres.findall('p:sldIdLst/p:sldId', NS), 1):
            part = pr[sid.get('{%s}id' % NS['r'])]['target']
            root = xml(part)
            sr = rels(part)
            layout = next((v['target'] for v in sr.values() if v['type'] == 'slideLayout'), '')
            layouts[layout] += 1
            slide = {'number': index, 'part': part, 'hidden': root.get('show') == '0', 'layout': layout,
                     'relationships': sr, 'shapes': [], 'text': [], 'tables': [], 'charts': [], 'notes': ''}
            for shape in root.xpath('//p:spTree/*[not(self::p:nvGrpSpPr or self::p:grpSpPr)]', namespaces=NS):
                node = shape.find('.//p:cNvPr', NS)
                paras = [''.join(p.xpath('.//a:t/text()', namespaces=NS)) for p in shape.findall('.//a:p', NS)]
                texts = [t for t in paras if t]
                props = []
                for rp in shape.xpath('.//a:rPr | .//a:defRPr | .//a:endParaRPr', namespaces=NS):
                    props.append({'attributes': dict(rp.attrib), 'children': [ET.tostring(c, encoding='unicode') for c in rp]})
                transforms = [ET.tostring(x, encoding='unicode') for x in shape.xpath('.//a:xfrm | .//p:xfrm', namespaces=NS)]
                shape_info = {'id': node.get('id') if node is not None else None,
                              'name': node.get('name') if node is not None else None,
                              'type': ET.QName(shape).localname, 'text': texts, 'transforms': transforms,
                              'run_properties': props,
                              'xml': ET.tostring(shape, encoding='unicode')}
                slide['shapes'].append(shape_info)
                slide['text'].extend(texts)
            for table in root.findall('.//a:tbl', NS):
                slide['tables'].append({'columns_emu': [int(c.get('w')) for c in table.findall('a:tblGrid/a:gridCol', NS)],
                    'rows': [[{'text': '\n'.join(tc.xpath('.//a:t/text()', namespaces=NS)), 'properties': dict(tc.attrib)} for tc in row.findall('a:tc', NS)] for row in table.findall('a:tr', NS)],
                    'row_heights_emu': [int(r.get('h')) for r in table.findall('a:tr', NS)]})
            for relation in sr.values():
                if relation['type'] == 'notesSlide':
                    slide['notes'] = '\n'.join(xml(relation['target']).xpath('//a:t/text()', namespaces=NS))
                if relation['type'] == 'chart':
                    cr = xml(relation['target'])
                    slide['charts'].append({'part': relation['target'], 'xml': ET.tostring(cr, encoding='unicode'), 'relationships': rels(relation['target'])})
            for c in root.findall('.//a:srgbClr', NS):
                colors[c.get('val')] += 1
            for c in root.findall('.//a:schemeClr', NS):
                colors['theme:' + c.get('val')] += 1
            for c in root.xpath('//*[@typeface]'):
                fonts[c.get('typeface')] += 1
            for c in root.xpath('//a:rPr[@sz] | //a:defRPr[@sz] | //a:endParaRPr[@sz]', namespaces=NS):
                sizes[c.get('sz')] += 1
            report['slides'].append(slide)
        report['parts'] = {kind: [n for n in names if n.startswith(prefix) and not n.endswith('/')] for kind, prefix in
                           [('media', 'ppt/media/'), ('embeddings', 'ppt/embeddings/'), ('masters', 'ppt/slideMasters/'), ('layouts', 'ppt/slideLayouts/')]}
        report['archive_bytes'] = source.stat().st_size
        report['style_counts'] = {'colors': colors.most_common(), 'fonts': fonts.most_common(), 'sizes_hundredth_pt': sizes.most_common(), 'layouts': layouts.most_common()}
        report['external_relationships'] = []
        for name in names:
            if name.endswith('.rels'):
                for r in xml(name):
                    if r.get('TargetMode') == 'External':
                        report['external_relationships'].append({'part': name, **dict(r.attrib)})
        for part in report['parts']['media']:
            dest = output / 'media' / Path(part).name
            dest.parent.mkdir(parents=True, exist_ok=True)
            dest.write_bytes(z.read(part))
        if 'docProps/thumbnail.jpeg' in names:
            (output / 'source-thumbnail.jpeg').write_bytes(z.read('docProps/thumbnail.jpeg'))
    (output / 'inventory.json').write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    lines = ['# Source Slide Inventory', '', 'Local/private source material. Do not reuse business facts as new facts.', '', f"Canvas: {report['canvas_inches']}", '', '## Style Counts', '', '```json', json.dumps(report['style_counts'], ensure_ascii=False, indent=2), '```']
    for s in report['slides']:
        lines += ['', f"## Slide {s['number']}", '', f"Part: {s['part']} | Hidden: {s['hidden']} | Shapes: {len(s['shapes'])} | Tables: {len(s['tables'])} | Charts: {len(s['charts'])}", '', *s['text']]
        if s['notes']:
            lines += ['', 'Notes:', s['notes']]
    (output / 'slide-inventory.md').write_text('\n'.join(lines), encoding='utf-8')
    print(json.dumps({'slides': len(report['slides']), 'canvas': report['canvas_inches'], 'styles': report['style_counts'], 'parts': {k: len(v) for k, v in report['parts'].items()}, 'external_links': len(report['external_relationships'])}, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('source', type=Path)
    ap.add_argument('output', type=Path)
    args = ap.parse_args()
    analyze(args.source.resolve(), args.output.resolve())
