"""Build editable, source-informed green sales-meeting PowerPoint decks from JSON.

No network access; no source business data imported. python-pptx >= 1.0 required.
"""
import argparse
from copy import deepcopy
import json
import math
from pathlib import Path

from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

W, H = 13.333333, 7.5
C = {'green': '00703C', 'sage': '6B9971', 'lime': '8BC53F',
     'ink': '111827', 'body': '374151', 'gray': '7F7F7F', 'line': 'E5E7EB',
     'pale': 'F3F4F6', 'white': 'FFFFFF', 'blue': '2563EB', 'lightblue': 'A6CAEC',
     'teal': '156082', 'orange': 'E97132', 'cyan': '44ACD0', 'yellow': 'E9B713',
     'good': 'CBF7C5', 'warn': 'FBE2D5', 'red': 'D92D20'}
SERIES = ['4472C4', 'ED7D31', 'A5A5A5', '1D6E2D', '156082', 'FFC000']


def rgb(value):
    return RGBColor.from_string(C.get(value, value))


def numeric(value, label):
    if isinstance(value, bool) or not isinstance(value, (int, float)) or not math.isfinite(value):
        raise ValueError(f'{label}: expected a finite number, got {value!r}')
    return value


def number(value, decimals=1):
    return '' if value is None else f'{value:,.{decimals}f}'


def percent(actual, target):
    return '' if actual is None or not target else f'{actual / target:.0%}'


def rect(slide, x, y, w, h, fill='white', line=None, radius=False):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE,
                                  Inches(x), Inches(y), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(fill)
    if line:
        shape.line.color.rgb = rgb(line)
        shape.line.width = Pt(.6)
    else:
        shape.line.fill.background()
    if radius:
        shape.adjustments[0] = .10
    shape._element.spPr.append(OxmlElement('a:effectLst'))
    return shape


def text(slide, x, y, w, h, value, size=11, color='body', bold=False,
         align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP, margin=.015):
    shape = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(margin)
    tf.margin_top = tf.margin_bottom = Inches(margin)
    tf.vertical_anchor = valign
    lines = str(value).split('\n')
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.space_before = Pt(0)
        p.space_after = Pt(2)
        p.line_spacing = 1.06
        r = p.add_run()
        r.text = line
        r.font.name = slide._skill_font
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.color.rgb = rgb(color)
        rp = r._r.get_or_add_rPr()
        for tag in ('a:ea', 'a:cs'):
            el = OxmlElement(tag)
            el.set('typeface', slide._skill_font)
            rp.append(el)
    return shape


def line(slide, x, y, w, color='sage', height=.025):
    return rect(slide, x, y, w, height, color)


def shadow(shape):
    sp = shape._element.spPr
    existing = sp.find('{http://schemas.openxmlformats.org/drawingml/2006/main}effectLst')
    if existing is not None:
        sp.remove(existing)
    effects = OxmlElement('a:effectLst')
    shade = OxmlElement('a:outerShdw')
    for key, value in {'blurRad': '100000', 'dist': '35000', 'dir': '5400000', 'algn': 'ctr', 'rotWithShape': '0'}.items():
        shade.set(key, value)
    color = OxmlElement('a:srgbClr')
    color.set('val', '000000')
    alpha = OxmlElement('a:alpha')
    alpha.set('val', '11000')
    color.append(alpha)
    shade.append(color)
    effects.append(shade)
    sp.append(effects)


def header(slide, item, page, brand):
    rect(slide, .36, .28, .49, .48, 'sage')
    text(slide, .37, .33, .46, .36, item.get('section', ''), 19, 'white', align=PP_ALIGN.CENTER)
    text(slide, .95, .30, 10.65, .43, item['title'], 20, 'ink', True)
    line(slide, .36, .74, 12.61, height=.027)
    if brand.get('logo'):
        from PIL import Image
        with Image.open(brand['logo']) as image:
            width, height = image.size
        max_w, max_h = 1.05, .41
        scale = min(max_w / width, max_h / height)
        w, h = width * scale, height * scale
        slide.shapes.add_picture(str(brand['logo']), Inches(12.97-w), Inches(.27), width=Inches(w), height=Inches(h))
    elif brand.get('name'):
        text(slide, 11.83, .32, 1.12, .32, brand['name'], 11, 'green', True, PP_ALIGN.RIGHT)
    text(slide, 12.66, 7.12, .28, .20, page, 8, 'gray', align=PP_ALIGN.RIGHT)


def table(slide, x, y, w, h, rows, widths=None, size=10, head='green', row_fills=None, bold_rows=(), aligns=None):
    if not rows or not rows[0] or any(len(row) != len(rows[0]) for row in rows):
        raise ValueError('Table must be a non-empty rectangular matrix')
    if h / len(rows) < size / 72 * 1.25:
        raise ValueError(f'Table has too many rows ({len(rows)}) for {h:.2f} inches at {size}pt; split it')
    frame = slide.shapes.add_table(len(rows), len(rows[0]), Inches(x), Inches(y), Inches(w), Inches(h))
    tbl = frame.table
    if widths:
        total = sum(widths)
        for col, part in zip(tbl.columns, widths):
            col.width = Inches(w * part / total)
    for ri, row in enumerate(rows):
        tbl.rows[ri].height = Inches(h / len(rows))
        for ci, value in enumerate(row):
            cell = tbl.cell(ri, ci)
            cell.margin_left = cell.margin_right = Inches(.035)
            cell.margin_top = cell.margin_bottom = Inches(.012)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(head if ri == 0 else (row_fills or {}).get(ri, 'white' if ri % 2 else 'F9FAFB'))
            tf = cell.text_frame
            tf.clear()
            tf.word_wrap = True
            for pi, paragraph in enumerate(str(value).split('\n')):
                p = tf.paragraphs[0] if pi == 0 else tf.add_paragraph()
                p.alignment = (aligns[ci] if aligns else PP_ALIGN.CENTER)
                p.space_before = p.space_after = Pt(0)
                r = p.add_run()
                r.text = paragraph
                r.font.name = slide._skill_font
                r.font.size = Pt(size)
                r.font.bold = ri == 0 or ri in bold_rows
                r.font.color.rgb = rgb('white' if ri == 0 else 'body')
                ea = OxmlElement('a:ea')
                ea.set('typeface', slide._skill_font)
                r._r.get_or_add_rPr().append(ea)
            tcpr = cell._tc.get_or_add_tcPr()
            for edge in ('lnL', 'lnR', 'lnT', 'lnB'):
                border = OxmlElement('a:' + edge)
                border.set('w', '3500')
                fill = OxmlElement('a:solidFill')
                color = OxmlElement('a:srgbClr')
                color.set('val', C['line'])
                fill.append(color)
                border.append(fill)
                tcpr.append(border)
    return tbl


def label(slide, x, y, w, value, size=11):
    text(slide, x, y, w, .30, value, size, 'ink', True)


def cover(slide, item, brand):
    rect(slide, 0, 0, .26, H, 'sage')
    rect(slide, 0, 6.05, .26, 1.45, 'CBF7C5')
    if brand.get('logo'):
        slide.shapes.add_picture(str(brand['logo']), Inches(1.3), Inches(2.5), width=Inches(2.2))
        x, w = 4.0, 8.0
    else:
        x, w = 1.3, 10.7
        if brand.get('name'):
            text(slide, x, 1.9, w, .5, brand['name'], 25, 'green', True)
    text(slide, x, 2.65, w, .9, item['title'], 40, '2F5D37', True)
    text(slide, x, 3.75, w, .4, item.get('date', ''), 17, 'gray', align=PP_ALIGN.CENTER)
    text(slide, x, 5.25, w, .5, item.get('organization', ''), 20, 'body', True, PP_ALIGN.CENTER)


def combo_chart(slide, x, y, w, h, months):
    data = CategoryChartData()
    data.categories = [m['label'] for m in months]
    data.add_series('목표', [m['target'] for m in months])
    data.add_series('실적', [m.get('actual') for m in months])
    data.add_series('달성률', [None if m.get('actual') is None or not m['target'] else m['actual'] / m['target'] for m in months])
    chart = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(x), Inches(y), Inches(w), Inches(h), data).chart
    chart.has_legend = True
    chart.has_title = False
    chart.legend.position = XL_LEGEND_POSITION.LEFT
    chart.legend.font.name = slide._skill_font
    chart.legend.font.size = Pt(8)
    chart.legend.include_in_layout = False
    chart.chart_style = 2
    for idx, color in enumerate(['BFBFBF', '3D7F25']):
        series = chart.series[idx]
        series.format.fill.solid()
        series.format.fill.fore_color.rgb = rgb(color)
        series.format.line.fill.background()
    plot = chart.plots[0]
    plot.has_data_labels = True
    plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
    plot.data_labels.font.size = Pt(7)
    plot.data_labels.number_format = '0.0'
    plot.data_labels.show_value = True
    plot.data_labels.show_category_name = False
    plot.data_labels.show_series_name = False
    plot.data_labels.show_legend_key = False
    plot.gap_width = 80
    chart.category_axis.tick_labels.font.size = Pt(8)
    chart.value_axis.tick_labels.font.size = Pt(7)
    chart.value_axis.has_major_gridlines = False
    chart.value_axis.minimum_scale = 0
    # Move the third native series to a line plot with a real secondary axis pair.
    ns = {'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart'}
    area = chart._chartSpace.find('.//c:plotArea', ns)
    bar = area.find('c:barChart', ns)
    series = bar.findall('c:ser', ns)[2]
    bar.remove(series)
    for dl in series.findall('c:dLbls', ns):
        series.remove(dl)
    lineplot = OxmlElement('c:lineChart')
    grouping = OxmlElement('c:grouping'); grouping.set('val', 'standard'); lineplot.append(grouping)
    # A column's inherited solid fill is irrelevant; give the line its yellow stroke.
    sp = series.find('c:spPr', ns)
    if sp is not None:
        series.remove(sp)
    sp = OxmlElement('c:spPr')
    stroke = OxmlElement('a:ln'); stroke.set('w', '20000')
    fill = OxmlElement('a:solidFill'); color = OxmlElement('a:srgbClr'); color.set('val', C['yellow'])
    fill.append(color); stroke.append(fill); sp.append(stroke)
    series.insert(2, sp)
    lineplot.append(series)
    labels = OxmlElement('c:dLbls')
    tx = OxmlElement('c:txPr')
    tx.append(OxmlElement('a:bodyPr')); tx.append(OxmlElement('a:lstStyle'))
    paragraph = OxmlElement('a:p'); pp = OxmlElement('a:pPr'); rp = OxmlElement('a:defRPr'); rp.set('sz', '800')
    pp.append(rp); paragraph.append(pp); tx.append(paragraph)
    fmt = OxmlElement('c:numFmt'); fmt.set('formatCode', '0%'); fmt.set('sourceLinked', '0'); labels.append(fmt)
    labels.append(tx)
    pos = OxmlElement('c:dLblPos'); pos.set('val', 't'); labels.append(pos)
    for key, value in [('showLegendKey', '0'), ('showVal', '1'), ('showCatName', '0'), ('showSerName', '0'), ('showPercent', '0'), ('showBubbleSize', '0')]:
        show = OxmlElement('c:'+key); show.set('val', value); labels.append(show)
    lineplot.append(labels)
    sec_cat, sec_val = '90000001', '90000002'
    for value in (sec_cat, sec_val):
        el = OxmlElement('c:axId'); el.set('val', value); lineplot.append(el)
    area.insert(list(area).index(bar) + 1, lineplot)
    for source_tag, own, cross, posval in [('catAx', sec_cat, sec_val, 'b'), ('valAx', sec_val, sec_cat, 'r')]:
        axis = deepcopy(area.find('c:' + source_tag, ns))
        axis.find('c:axId', ns).set('val', own)
        axis.find('c:crossAx', ns).set('val', cross)
        axis.find('c:axPos', ns).set('val', posval)
        for gl in axis.findall('c:majorGridlines', ns):
            axis.remove(gl)
        delete = axis.find('c:delete', ns)
        if delete is None:
            delete = OxmlElement('c:delete'); axis.insert(2, delete)
        delete.set('val', '1' if source_tag == 'catAx' else '0')
        if source_tag == 'catAx':
            crosses = axis.find('c:crosses', ns)
            if crosses is not None:
                crosses.set('val', 'max')
        if source_tag == 'valAx':
            nf = axis.find('c:numFmt', ns)
            if nf is None:
                nf = OxmlElement('c:numFmt'); axis.insert(4, nf)
            nf.set('formatCode', '0%'); nf.set('sourceLinked', '0')
        area.append(axis)
    return chart


def summary(slide, item):
    months = item['months']
    if not 1 <= len(months) <= 12:
        raise ValueError('summary.months must contain 1..12 months')
    for m in months:
        numeric(m['target'], 'monthly target')
        if m['target'] < 0:
            raise ValueError('Monthly target cannot be negative')
        if m.get('actual') is not None:
            numeric(m['actual'], 'monthly actual')
    annual = item.get('annual_target', sum(m['target'] for m in months))
    numeric(annual, 'annual_target')
    if annual < 0:
        raise ValueError('annual_target cannot be negative')
    actuals = [m['actual'] for m in months if m.get('actual') is not None]
    cumulative = sum(actuals)
    current = actuals[-1] if actuals else None
    unit = item.get('unit', '')
    kpis = [(item.get('target_label', '연간 목표'), number(annual), 'gray'),
            ('당월 실적', number(current), 'blue'), ('누적 실적', number(cumulative), '60A5FA'),
            ('연간 달성률', percent(cumulative, annual), 'green')]
    for i, (name, value, color) in enumerate(kpis):
        x = .42 + i * 3.14
        rect(slide, x, 1.03, 3.0, .97, 'white', 'line', True)
        line(slide, x, 1.05, .023, color, .91)
        text(slide, x+.13, 1.13, 2.72, .22, name, 10, color)
        text(slide, x+.13, 1.39, 2.72, .44, value + ((' ' + unit) if i < 3 and value else ''), 24, color)
    labels, targets, actual, rates = [], [], [], []
    for i, m in enumerate(months):
        labels.append(m['label']); targets.append(number(m['target'])); actual.append(number(m.get('actual')))
        rates.append(percent(m.get('actual'), m['target']))
        if item.get('quarter_totals', True) and len(months) == 12 and i % 3 == 2:
            group = months[i-2:i+1]
            t = sum(g['target'] for g in group)
            a = [g['actual'] for g in group if g.get('actual') is not None]
            labels.append(f'{i // 3 + 1}분기'); targets.append(number(t)); actual.append(number(sum(a)) if a else '')
            rates.append(percent(sum(a), t) if a else '')
    labels.append('총 합계'); targets.append(number(annual)); actual.append(number(cumulative)); rates.append(percent(cumulative, annual))
    tbl = table(slide, .42, 2.18, 12.48, 1.22, [['구분']+labels, ['목표']+targets, ['실적']+actual, ['달성률']+rates], size=8.4)
    for ci, value in enumerate(rates, 1):
        if value:
            tbl.cell(3, ci).fill.fore_color.rgb = rgb('good' if float(value[:-1]) >= 100 else 'warn')
    combo_chart(slide, .42, 3.61, 12.45, 3.33, months)


def strategy(slide, item):
    cols = item['columns']
    if len(cols) != 3:
        raise ValueError('strategy requires exactly 3 columns')
    rect(slide, .81, 1.07, 11.70, .73, 'green', radius=True)
    text(slide, 1.05, 1.24, 11.15, .39, item.get('goal', ''), 17, 'white', True)
    for i, col in enumerate(cols):
        x = .81 + i * 3.94
        card = rect(slide, x, 1.98, 3.82, 5.07, 'white', radius=True)
        shadow(card)
        accent = 'orange' if i == 1 else 'teal'
        line(slide, x, 1.98, 3.82, accent, .018)
        text(slide, x+.10, 2.07, 2.82, .33, col['heading'], 14, 'ink', True)
        text(slide, x+.12, 2.43, 2.7, .50, col.get('target', ''), 21, 'ink', True)
        circle = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x+3.0), Inches(2.18), Inches(.57), Inches(.57))
        circle.fill.solid(); circle.fill.fore_color.rgb = rgb(accent); circle.line.fill.background()
        text(slide, x+3.02, 2.25, .52, .39, i+1, 20, 'white', align=PP_ALIGN.CENTER)
        rect(slide, x+.29, 3.0, 3.25, 1.36, 'white', 'D1D5DB', True)
        text(slide, x+.40, 3.17, 3.03, .25, 'Target Goal', 11, 'body', align=PP_ALIGN.CENTER)
        text(slide, x+.40, 3.54, 3.03, .66, col['goal'], 17, 'ink', True, PP_ALIGN.CENTER, MSO_ANCHOR.MIDDLE)
        bullets = col.get('items', [])
        if not 1 <= len(bullets) <= 4:
            raise ValueError('Each strategy column requires 1..4 substantive items')
        y = 4.54
        band = 2.30 / len(bullets)
        for bullet in bullets:
            heading = bullet if isinstance(bullet, str) else bullet['heading']
            detail = '' if isinstance(bullet, str) else bullet.get('detail', '')
            text(slide, x+.20, y, .14, .24, '-', 11, accent, True)
            text(slide, x+.45, y, 3.10, .35 if detail else band-.05, heading, 11, 'body', True)
            if detail:
                text(slide, x+.45, y+.37, 3.10, band-.40, detail, 10, 'gray')
            y += band


def roadmap(slide, item):
    rows = item['rows']
    if not 1 <= len(rows) <= 4:
        raise ValueError('roadmap requires 1..4 strategy rows')
    label(slide, .84, 1.08, 10, item.get('subtitle', '[분기별 실행 로드맵]'), 14)
    panel = rect(slide, .81, 1.56, 11.70, 5.15, 'white', radius=True); shadow(panel)
    lx, gridx, gridw = .98, 3.20, 9.10
    text(slide, lx, 1.76, 2.0, .3, '핵심 전략', 12, 'gray', align=PP_ALIGN.CENTER)
    for q in range(4):
        text(slide, gridx+q*gridw/4, 1.76, gridw/4, .30, f'{q+1}분기', 12, 'gray', align=PP_ALIGN.CENTER)
    line(slide, .97, 2.12, 11.35, 'line', .012)
    rowh = 4.35 / len(rows)
    for q in range(5):
        line(slide, gridx+q*gridw/4, 1.73, .008, 'line', 4.82)
    for ri, row in enumerate(rows):
        y = 2.18 + ri*rowh
        color = ['teal', 'orange', 'cyan', 'sage'][ri]
        text(slide, lx+.05, y+.12, 2.0, .60, row['label'], 13, 'ink', True, PP_ALIGN.CENTER)
        text(slide, lx+.05, y+.76, 2.0, max(.25, rowh-.88), row.get('detail', ''), 9, 'gray', align=PP_ALIGN.CENTER)
        tasks = row['tasks']
        if not 1 <= len(tasks) <= 3:
            raise ValueError('Each roadmap row requires 1..3 tasks')
        for ti, task in enumerate(tasks):
            start, end = task['start'], task['end']
            if not 1 <= start <= end <= 4:
                raise ValueError('Roadmap start/end must be within 1..4 and start <= end')
            bx = gridx + (start-1)*gridw/4+.03
            bw = (end-start+1)*gridw/4-.06
            bh = min(.46, (rowh-.20)/len(tasks)-.06)
            by = y+.08+ti*(bh+.08)
            rect(slide, bx, by, bw, bh, color, radius=True)
            text(slide, bx+.04, by+.025, bw-.08, bh-.04, task['text'], 9.5, 'white', align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
        if ri < len(rows)-1:
            line(slide, .97, y+rowh-.02, 11.35, 'line', .01)


def pie(slide, x, y, w, h, rows, palette):
    if any(r['actual'] < 0 for r in rows):
        raise ValueError('Pie values cannot be negative; use a non-pie layout for returns')
    if sum(r['actual'] for r in rows) <= 0:
        text(slide, x, y+h/2-.2, w, .4, '구성비 산출 불가: 합계 0', 12, 'gray', align=PP_ALIGN.CENTER)
        return
    data = CategoryChartData()
    data.categories = [r['label'] for r in rows]
    data.add_series('구성', [r['actual'] for r in rows])
    chart = slide.shapes.add_chart(XL_CHART_TYPE.PIE, Inches(x), Inches(y), Inches(w), Inches(h), data).chart
    chart.has_legend = False
    chart.has_title = False
    plot = chart.plots[0]
    plot.has_data_labels = True
    plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
    plot.data_labels.show_category_name = True
    plot.data_labels.show_percentage = True
    plot.data_labels.show_value = False
    plot.data_labels.number_format = '0%'
    plot.data_labels.font.size = Pt(9)
    for i, point in enumerate(chart.series[0].points):
        point.format.fill.solid(); point.format.fill.fore_color.rgb = rgb(palette[i % len(palette)])
        point.format.line.color.rgb = rgb('white')


def compare(slide, item):
    categories = list(dict.fromkeys(r['label'] for key in ('current', 'forecast') for r in item[key]['rows']))
    palette = item.get('palette', SERIES)
    if not palette:
        raise ValueError('palette cannot be empty')
    category_colors = {name: palette[i % len(palette)] for i, name in enumerate(categories)}
    for side, key in enumerate(('current', 'forecast')):
        panel = item[key]
        rows = panel['rows']
        if not 1 <= len(rows) <= 7:
            raise ValueError('compare panel requires 1..7 categories')
        for row in rows:
            numeric(row['actual'], key+'.actual'); numeric(row['target'], key+'.target')
            if row['target'] < 0:
                raise ValueError('Targets cannot be negative')
        x = .48 + side*6.35
        pie(slide, x+.4, 1.02, 5.10, 2.48, rows, [category_colors[r['label']] for r in rows])
        text(slide, x, 3.54, 5.98, .30, panel['title']+' 매출 구성', 11, 'body', align=PP_ALIGN.CENTER)
        label(slide, x, 4.00, 5.98, panel['title'], 12)
        actual, target = sum(r['actual'] for r in rows), sum(r['target'] for r in rows)
        data = [['구분', '목표', '실적' if key == 'current' else '예상', '달성률', '비고'],
                ['합계', number(target), number(actual), percent(actual, target), '']]
        data += [[r['label'], number(r['target']), number(r['actual']), percent(r['actual'], r['target']), r.get('note', '')] for r in rows]
        tbl = table(slide, x, 4.38, 5.98, 2.35, data, [1.0,.85,.85,.85,2.55], 9.5,
                    'green' if side == 0 else 'blue', {1: 'good' if side == 0 else 'lightblue'}, (1,))
        # A category has the same color in both charts because both use one shared palette.
    if item.get('unit'):
        text(slide, 11.1, 6.85, 1.76, .22, '단위: '+item['unit'], 9, 'gray', align=PP_ALIGN.RIGHT)


def review(slide, item):
    for i, (key, title, marker) in enumerate([('achievements', '목표 달성 및 주요 성과', '+'), ('risks', '개선 및 리스크 이슈', '!')]):
        x = .85 + i*6.0
        panel = rect(slide, x, 1.25, 5.63, 2.58, 'white', 'line', True); shadow(panel)
        label(slide, x+.25, 1.51, 5.1, title, 15)
        lines = item[key]
        if not 1 <= len(lines) <= 4:
            raise ValueError('Review achievements/risks each require 1..4 entries')
        band = 1.73/len(lines)
        for j, content in enumerate(lines):
            yy = 2.0+j*band
            text(slide, x+.23, yy, .22, .24, marker, 12, 'green' if i == 0 else 'orange', True)
            text(slide, x+.58, yy, 4.76, band-.045, content, 10.5, 'body')
    label(slide, .85, 4.16, 11.3, item.get('subtitle', '[분석 결과 및 실행 계획]'), 14)
    text(slide, .85, 4.62, 5.2, .27, 'Insight', 11, 'body')
    text(slide, 7.0, 4.62, 5.2, .27, 'Action Plan', 11, 'body')
    pairs = item['actions']
    if not 1 <= len(pairs) <= 3:
        raise ValueError('Review actions require 1..3 insight/action pairs')
    band = 1.87 / len(pairs)
    for i, pair in enumerate(pairs):
        y = 5.02+i*band
        text(slide, .86, y, 5.08, band-.10, pair['insight'], 11, 'gray')
        text(slide, 6.23, y+.01, .45, .35, '>', 17, 'ink', True, PP_ALIGN.CENTER)
        text(slide, 7.0, y, 5.1, band-.10, pair['action'], 11, 'body')


def products(slide, item):
    rows = item['rows']
    if not 1 <= len(rows) <= 21:
        raise ValueError('products supports 1..21 rows per page; split longer lists')
    text(slide, 10.36, .97, 2.52, .25, '단위: '+item.get('unit', ''), 9, 'gray', align=PP_ALIGN.RIGHT)
    data = [['구분', '세부 구분', '품명', '연간 목표', '비중', '당월 실적', '누적 실적', '달성률', '비고']]
    total_target = sum(numeric(r['target'], 'product.target') for r in rows)
    total_current = sum(numeric(r['current'], 'product.current') for r in rows)
    total_actual = sum(numeric(r['actual'], 'product.actual') for r in rows)
    if any(r['target'] < 0 for r in rows):
        raise ValueError('Product targets cannot be negative')
    for r in rows:
        data.append([r.get('group', ''), r.get('category', ''), r['name'], number(r['target'], 0), percent(r['target'], total_target),
                     number(r['current'], 0), number(r['actual'], 0), percent(r['actual'], r['target']), r.get('note', '')])
    data.append(['총 합계', '', '', number(total_target, 0), '100%' if total_target else '', number(total_current, 0), number(total_actual, 0), percent(total_actual, total_target), ''])
    row_fills = {len(data)-1: 'pale'}
    tbl = table(slide, .46, 1.28, 12.42, 5.64, data, [.9,1,3.1,1.1,.65,1.1,1.1,.8,1.0],
                8.5 if len(rows)>15 else 10, '4B9F5B', row_fills, (len(data)-1,),
                [PP_ALIGN.CENTER, PP_ALIGN.CENTER, PP_ALIGN.LEFT]+[PP_ALIGN.RIGHT]*5+[PP_ALIGN.LEFT])
    # Merge repeated category labels vertically, never flatten the editable table to an image.
    for col in (0, 1):
        start = 1
        while start <= len(rows):
            end = start
            while end < len(rows) and data[end+1][col] == data[start][col] and data[start][col] and (col == 0 or data[end+1][0] == data[start][0]):
                end += 1
            if end > start:
                value = data[start][col]
                cell = tbl.cell(start, col)
                cell.merge(tbl.cell(end, col))
                cell.text = str(value)
                cell.fill.fore_color.rgb = rgb('EAF1DD' if col == 0 else 'white')
                for p in cell.text_frame.paragraphs:
                    p.alignment = PP_ALIGN.CENTER
                    for r in p.runs:
                        r.font.name = slide._skill_font; r.font.size = Pt(9)
            start = end+1


BUILDERS = {'cover': cover, 'summary': summary, 'strategy': strategy, 'roadmap': roadmap,
            'compare': compare, 'review': review, 'products': products}


def build(spec, output, base=Path('.')):
    if not isinstance(spec.get('slides'), list) or not spec['slides']:
        raise ValueError('slides must be a non-empty list')
    pres = Presentation()
    pres.slide_width, pres.slide_height = Inches(W), Inches(H)
    pres.core_properties.title = spec.get('title', '')
    pres.core_properties.author = spec.get('author', '')
    pres.core_properties.subject = 'Generated from user-supplied data; no original sales facts imported.'
    pres.core_properties.keywords = 'pharma-sales-ppt'
    brand = dict(spec.get('brand', {}))
    if brand.get('logo'):
        brand['logo'] = (base / brand['logo']).resolve()
        if not brand['logo'].is_file():
            raise ValueError(f"Logo does not exist: {brand['logo']}")
    for page, item in enumerate(spec['slides'], 1):
        kind = item['kind']
        if kind not in BUILDERS:
            raise ValueError(f'Unknown layout {kind!r}; choices: {list(BUILDERS)}')
        slide = pres.slides.add_slide(pres.slide_layouts[6])
        slide._skill_font = spec.get('font', '맑은 고딕')
        slide.background.fill.solid(); slide.background.fill.fore_color.rgb = rgb('white')
        if kind == 'cover':
            cover(slide, item, brand)
        else:
            header(slide, item, page, brand)
            BUILDERS[kind](slide, item)
        if item.get('notes'):
            slide.notes_slide.notes_text_frame.text = item['notes']
    output.parent.mkdir(parents=True, exist_ok=True)
    pres.save(output)
    print(f'Created {len(pres.slides)} editable slides: {output}')


if __name__ == '__main__':
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('content', type=Path)
    ap.add_argument('output', type=Path)
    args = ap.parse_args()
    if args.content.resolve() == args.output.resolve():
        ap.error('Input and output must differ')
    build(json.loads(args.content.read_text(encoding='utf-8')), args.output.resolve(), args.content.resolve().parent)
