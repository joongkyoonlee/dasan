"""Select/reorder original slides without redrawing; embed linked chart caches.

Private same-company reuse only: original names, figures and notes remain.
Cached values are snapshots, not refreshed external workbook data.
"""
import argparse
from copy import deepcopy
from io import BytesIO
from pathlib import Path
import posixpath
import zipfile

from lxml import etree as E
import xlsxwriter

R = 'http://schemas.openxmlformats.org/package/2006/relationships'
O = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
T = 'http://schemas.openxmlformats.org/package/2006/content-types'
NS = {'c': C, 'p': P, 'r': O}


def dump(root):
    return E.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)


def relpart(part):
    return posixpath.join(posixpath.dirname(part), '_rels', posixpath.basename(part)+'.rels') if part else '_rels/.rels'


def resolve(part, target):
    return target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join(posixpath.dirname(part), target))


def cached(ref):
    cache = ref.find('c:strCache', NS)
    if cache is None:
        cache = ref.find('c:numCache', NS)
    if cache is None:
        raise ValueError('Linked chart lacks cached values; cannot safely reconstruct its workbook')
    count = cache.find('c:ptCount', NS)
    length = int(count.get('val')) if count is not None else 0
    result = [None] * length
    for point in cache.findall('c:pt', NS):
        index = int(point.get('idx'))
        while len(result) <= index:
            result.append(None)
        value = point.find('c:v', NS)
        result[index] = None if value is None else value.text
    return result


def internalize(parts, chartpart, content_types):
    rp = relpart(chartpart)
    if rp not in parts:
        return False
    rels = E.fromstring(parts[rp])
    root = E.fromstring(parts[chartpart])
    external = root.find('c:externalData', NS)
    if external is None:
        return False
    rid = external.get('{'+O+'}id')
    rel = next((r for r in rels if r.get('Id') == rid), None)
    if rel is None or rel.get('TargetMode') != 'External':
        return False
    buffer = BytesIO()
    wb = xlsxwriter.Workbook(buffer, {'in_memory': True})
    # Disable formula/URL interpretation: cached strings are data, never instructions.
    ws = wb.add_worksheet('ChartData')
    column = 0
    for series in root.findall('.//c:ser', NS):
        for tag in ('tx', 'cat', 'val', 'xVal', 'yVal', 'bubbleSize'):
            container = series.find('c:'+tag, NS)
            if container is None:
                continue
            for kind in ('strRef', 'numRef'):
                ref = container.find('c:'+kind, NS)
                if ref is None:
                    continue
                values = cached(ref)
                col = xlsxwriter.utility.xl_col_to_name(column)
                first_row = 0 if tag == 'tx' else 1
                for row, value in enumerate(values, first_row):
                    if value is None:
                        continue
                    if kind == 'numRef':
                        ws.write_number(row, column, float(value))
                    else:
                        ws.write_string(row, column, value)
                f = ref.find('c:f', NS)
                if f is None:
                    raise ValueError('A chart reference has no formula')
                first = first_row+1
                last = max(first, first_row+len(values))
                f.text = f"'ChartData'!${col}${first}" + (f':${col}${last}' if last != first else '')
                column += 1
    if not column:
        wb.close()
        raise ValueError('Linked chart has no reconstructable series')
    wb.close()
    filename = 'cached-'+Path(chartpart).stem+'.xlsx'
    target = 'ppt/embeddings/'+filename
    parts[target] = buffer.getvalue()
    rel.set('Target', '../embeddings/'+filename)
    rel.attrib.pop('TargetMode', None)
    rel.set('Type', O+'/package')
    auto = external.find('c:autoUpdate', NS)
    if auto is not None:
        auto.set('val', '0')
    if not any(c.get('PartName') == '/'+target for c in content_types):
        E.SubElement(content_types, '{'+T+'}Override', PartName='/'+target,
                     ContentType='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    parts[rp], parts[chartpart] = dump(rels), dump(root)
    return True


def reuse(source, output, selected):
    if source.resolve() == output.resolve():
        raise ValueError('Never overwrite the original/reference file')
    if len(set(selected)) != len(selected) or not selected:
        raise ValueError('Select a non-empty list of unique slide numbers; duplicate later in PowerPoint')
    with zipfile.ZipFile(source) as z:
        parts = {n: z.read(n) for n in z.namelist() if not n.endswith('/')}
    pres = E.fromstring(parts['ppt/presentation.xml'])
    ids = pres.find('p:sldIdLst', NS)
    original = list(ids)
    if min(selected) < 1 or max(selected) > len(original):
        raise ValueError(f'Slide numbers must be within 1..{len(original)}')
    ids[:] = [deepcopy(original[i-1]) for i in selected]
    kept_ids = {e.get('{'+O+'}id') for e in ids}
    rp = 'ppt/_rels/presentation.xml.rels'
    rels = E.fromstring(parts[rp])
    for rel in list(rels):
        if rel.get('Type', '').endswith('/slide') and rel.get('Id') not in kept_ids:
            rels.remove(rel)
    # A previous application's thumbnail can expose an omitted source slide.
    rootrels = E.fromstring(parts['_rels/.rels'])
    for rel in list(rootrels):
        if rel.get('Type', '').endswith('/thumbnail'):
            rootrels.remove(rel)
    parts['_rels/.rels'] = dump(rootrels)
    parts['ppt/presentation.xml'], parts[rp] = dump(pres), dump(rels)
    ct = E.fromstring(parts['[Content_Types].xml'])
    count = 0
    for part in list(parts):
        if part.startswith('ppt/charts/chart') and part.endswith('.xml'):
            count += internalize(parts, part, ct)
    # Traverse actual package relationships; discard unselected slides and dead data.
    reachable = set()
    queue = ['']
    while queue:
        part = queue.pop()
        if part:
            if part in reachable:
                continue
            if part not in parts:
                raise ValueError('Missing package target: '+part)
            reachable.add(part)
        rp = relpart(part)
        if rp not in parts:
            continue
        reachable.add(rp)
        for rel in E.fromstring(parts[rp]):
            if rel.get('TargetMode') != 'External':
                queue.append(resolve(part, rel.get('Target')))
    for entry in list(ct):
        if entry.tag == '{'+T+'}Override' and entry.get('PartName').lstrip('/') not in reachable:
            ct.remove(entry)
    parts['[Content_Types].xml'] = dump(ct)
    reachable.add('[Content_Types].xml')
    output.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(output, 'w', zipfile.ZIP_DEFLATED) as z:
        for name in sorted(reachable):
            z.writestr(name, parts[name])
    print(f'Selected slides {selected}: {output}')
    print(f'Embedded {count} linked chart snapshots across source package before pruning.')
    print('PRIVATE: Original names, business figures, manual labels and notes remain. Verify before sharing.')


if __name__ == '__main__':
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('source', type=Path)
    ap.add_argument('output', type=Path)
    ap.add_argument('--slides', required=True, help='Comma-separated original slide numbers in output order')
    args = ap.parse_args()
    reuse(args.source, args.output, [int(x.strip()) for x in args.slides.split(',')])
