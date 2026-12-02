"""Convertit les feuilles imprimables du classeur en modèles JSON fidèles (mise en page Excel)."""
import json, sys, base64, colorsys, re, warnings
import openpyxl
from openpyxl.utils import get_column_letter, column_index_from_string, range_boundaries
warnings.filterwarnings('ignore')

SRC = sys.argv[1]
OUT = sys.argv[2]

wb = openpyxl.load_workbook(SRC)
wbr = openpyxl.load_workbook(SRC, rich_text=True)
from openpyxl.cell.rich_text import CellRichText
import html as H

THEME = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72']
INDEXED = openpyxl.styles.colors.COLOR_INDEX


def tint(hexc, t):
    r, g, b = (int(hexc[i:i + 2], 16) / 255 for i in (0, 2, 4))
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    l = l * (1 + t) if t < 0 else l * (1 - t) + t
    r, g, b = colorsys.hls_to_rgb(h, l, s)
    return '%02X%02X%02X' % (round(r * 255), round(g * 255), round(b * 255))


def color(c, default=None):
    if c is None:
        return default
    try:
        if c.type == 'rgb' and isinstance(c.rgb, str):
            v = c.rgb[-6:]
            if c.rgb in ('00000000',):
                return default
            return '#' + v
        if c.type == 'theme':
            base = THEME[c.theme] if c.theme < len(THEME) else '000000'
            return '#' + (tint(base, c.tint) if c.tint else base)
        if c.type == 'indexed':
            if c.indexed in (64, 65):
                return default
            return '#' + INDEXED[c.indexed][-6:]
    except Exception:
        pass
    return default


BW = {'thin': '1px solid', 'hair': '1px solid', 'medium': '2px solid', 'thick': '3px solid',
      'dashed': '1px dashed', 'dotted': '1px dotted', 'double': '3px double',
      'mediumDashed': '2px dashed', 'dashDot': '1px dashed', 'mediumDashDot': '2px dashed',
      'dashDotDot': '1px dotted', 'mediumDashDotDot': '2px dotted', 'slantDashDot': '2px dashed'}


def bcss(side):
    if side is None or side.style is None:
        return None
    return '%s %s' % (BW.get(side.style, '1px solid'), color(side.color, '#000000'))


def col_px(w):
    return int(round(w * 7 + 5)) if w else 0


def cell_css(cell, right=None, bottom=None):
    s = []
    f = cell.font
    if f:
        if f.name:
            s.append("font-family:'%s',Carlito,Calibri,Arial,sans-serif" % f.name)
        if f.sz:
            s.append('font-size:%spt' % f.sz)
        if f.b:
            s.append('font-weight:bold')
        if f.i:
            s.append('font-style:italic')
        if f.u:
            s.append('text-decoration:underline')
        c = color(f.color)
        if c and c != '#000000':
            s.append('color:' + c)
    fill = cell.fill
    if fill is not None and fill.fill_type == 'solid':
        c = color(fill.fgColor)
        if c:
            s.append('background:' + c)
    al = cell.alignment
    h = al.horizontal
    if h in ('center', 'centerContinuous'):
        s.append('text-align:center')
    elif h == 'right':
        s.append('text-align:right')
    elif h in ('left', 'fill', 'justify', 'distributed'):
        s.append('text-align:left')
    elif isinstance(cell.value, (int, float)) and not isinstance(cell.value, bool):
        s.append('text-align:right')
    v = al.vertical
    s.append('vertical-align:' + ({'top': 'top', 'center': 'middle', 'justify': 'middle', 'distributed': 'middle'}.get(v, 'bottom')))
    if al.wrap_text:
        s.append('white-space:pre-wrap')
    if al.indent:
        s.append('padding-left:%dpx' % (int(al.indent) * 9 + 2))
    b = cell.border
    rb = right.border if right is not None else b
    bb = bottom.border if bottom is not None else b
    for name, side in (('top', b.top), ('left', b.left), ('right', rb.right), ('bottom', bb.bottom)):
        x = bcss(side)
        if x:
            s.append('border-%s:%s' % (name, x))
    return ';'.join(s)


def rich_html(sheet, cell):
    v = wbr[sheet][cell.coordinate].value
    if not isinstance(v, CellRichText):
        return None
    out = []
    for b in v:
        if isinstance(b, str):
            out.append(H.escape(b))
            continue
        f = b.font; st = []
        if f is not None:
            if f.b: st.append('font-weight:bold')
            elif f.b is False: st.append('font-weight:normal')
            if f.i: st.append('font-style:italic')
            if f.sz: st.append('font-size:%spt' % f.sz)
            if f.rFont: st.append("font-family:'%s',Carlito,Calibri,Arial,sans-serif" % f.rFont)
            c = color(f.color)
            if c: st.append('color:' + c)
        out.append('<span style="%s">%s</span>' % (';'.join(st), H.escape(b.text)))
    return ''.join(out)


def fmt_static(cell):
    v = cell.value
    if v is None:
        return ''
    if hasattr(v, 'text') or (isinstance(v, str) and v.startswith('=')):
        return None  # formule -> remplie par l'appli
    if hasattr(v, 'strftime'):
        return v.strftime('%d/%m/%Y')
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v)


def build(sheet, rng, data_rows=None, logo=True, keep_static_in_data=('A',)):
    ws = wb[sheet]
    c1, r1, c2, r2 = range_boundaries(rng)
    # colonnes visibles
    widths = {}
    default_w = ws.sheet_format.defaultColWidth or 8.43
    for cd in ws.column_dimensions.values():
        if cd.min is None:
            continue
        for ci in range(cd.min, min(cd.max, c2) + 1):
            widths[ci] = (0 if cd.hidden else (cd.width if cd.width is not None else default_w))
    cols = []
    colx = {}
    x = 0
    for ci in range(c1, c2 + 1):
        w = widths.get(ci, default_w)
        px = col_px(w) if w else 0
        colx[ci] = x
        if px > 0:
            cols.append({'c': get_column_letter(ci), 'w': px})
        x += px
    vis_cols = [column_index_from_string(c['c']) for c in cols]
    default_h = ws.sheet_format.defaultRowHeight or 15
    rowy = {}
    rows_vis = []
    y = 0
    for ri in range(r1, r2 + 1):
        rd = ws.row_dimensions[ri]
        h = 0 if rd.hidden else (rd.height if rd.height is not None else default_h)
        rowy[ri] = y
        px = round(h * 96 / 72)
        if px > 0:
            rows_vis.append(ri)
        y += px
    # fusions
    merges = {}
    covered = set()
    for m in ws.merged_cells.ranges:
        mc1, mr1, mc2, mr2 = m.min_col, m.min_row, m.max_col, m.max_row
        if mr2 < r1 or mr1 > r2 or mc2 < c1 or mc1 > c2:
            continue
        vc = [c for c in vis_cols if mc1 <= c <= mc2]
        vr = [r for r in rows_vis if mr1 <= r <= mr2]
        if not vc or not vr:
            continue
        merges[(vr[0], vc[0])] = (len(vr), len(vc), (mr1, mc1), (mr2, mc2))
        for r in vr:
            for c in vc:
                if (r, c) != (vr[0], vc[0]):
                    covered.add((r, c))
    styles = {}
    rows = []
    for ri in rows_vis:
        rd = ws.row_dimensions[ri]
        h = rd.height if rd.height is not None else default_h
        cells = []
        for ci in vis_cols:
            if (ri, ci) in covered:
                continue
            rs = cs = 1
            src = ws.cell(ri, ci)
            right = bottom = None
            if (ri, ci) in merges:
                rs, cs, (mr1, mc1), (mr2, mc2) = merges[(ri, ci)]
                src = ws.cell(mr1, mc1)
                right = ws.cell(mr1, mc2)
                bottom = ws.cell(mr2, mc1)
                # bordures du bord droit / bas de la fusion
                right = ws.cell(mr1, mc2)
                bottom = ws.cell(mr2, mc1)
            css = cell_css(src, right, bottom)
            cls = styles.setdefault(css, 's%d' % len(styles))
            letter = get_column_letter(src.column)
            txt = fmt_static(src)
            in_data = data_rows and data_rows[0] <= ri <= data_rows[1]
            if in_data and letter not in keep_static_in_data:
                txt = ''
            cell = {'c': letter, 'k': cls}
            if rs > 1:
                cell['rs'] = rs
            if cs > 1:
                cell['cs'] = cs
            if txt:
                cell['t'] = txt
                rh = rich_html(sheet, src)
                if rh:
                    cell['html'] = rh
            fmtn = src.number_format
            if fmtn and fmtn != 'General':
                cell['f'] = fmtn
            cells.append(cell)
        rows.append({'r': ri, 'h': round(h * 96 / 72, 2), 'cells': cells})
    imgs = []
    if logo:
        for im in ws._images:
            a = im.anchor
            fr = a._from
            ix = colx.get(fr.col + 1, 0) + fr.colOff / 9525
            iy = rowy.get(fr.row + 1, 0) + fr.rowOff / 9525
            if type(a).__name__ == 'OneCellAnchor':
                iw, ih = a.ext.width / 9525, a.ext.height / 9525
            else:
                to = a.to
                iw = colx.get(to.col + 1, 0) + to.colOff / 9525 - ix
                ih = rowy.get(to.row + 1, 0) + to.rowOff / 9525 - iy
            data = im._data()
            imgs.append({'x': round(ix), 'y': round(iy), 'w': round(iw), 'h': round(ih),
                         'src': 'data:image/png;base64,' + base64.b64encode(data).decode()})
    pm = ws.page_margins
    ps = ws.page_setup
    fit = bool(ws.sheet_properties.pageSetUpPr and ws.sheet_properties.pageSetUpPr.fitToPage)
    footer = {}
    for part in ('left', 'center', 'right'):
        t = getattr(ws.oddFooter, part).text
        if t:
            footer[part] = re.sub(r'&[A-Z"0-9,\-]+', '', t)
    return {'sheet': sheet, 'cols': cols, 'rows': rows, 'imgs': imgs,
            'css': {v: k for k, v in styles.items()},
            'page': {'orientation': ps.orientation or 'portrait',
                     'margins': [pm.top, pm.right, pm.bottom, pm.left],
                     'scale': ps.scale or 100, 'fit': fit},
            'footer': footer, 'data': data_rows}


T = {
    'entree': build('Reception', 'A1:N80', data_rows=(9, 72)),
    'sortie': build('Sortie', 'A1:T90', data_rows=(8, 82)),
    'colisage': build('Colisage', 'A1:Q83', data_rows=(5, 56)),
    'fiche': build('Fiche Stock', 'A3:G187', data_rows=(16, 184), keep_static_in_data=()),
    'inventaire': build('Inventaire', 'A1:K11', data_rows=(11, 11), keep_static_in_data=()),
}
json.dump(T, open(OUT, 'w'), ensure_ascii=False)
for k, v in T.items():
    print(k, 'cols', [(c['c'], c['w']) for c in v['cols']], 'rows', len(v['rows']), 'styles', len(v['css']), 'imgs', [(i['x'], i['y'], i['w'], i['h']) for i in v['imgs']], v['page'], v['footer'])
