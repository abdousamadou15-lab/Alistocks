"""Exporte les données (articles, mouvements, listes) du classeur vers data.json pour l'appli."""
import json, sys, warnings, datetime
import openpyxl
warnings.filterwarnings('ignore')
wb = openpyxl.load_workbook(sys.argv[1], data_only=True, read_only=True)


def d(v):
    if isinstance(v, datetime.datetime):
        return v.strftime('%Y-%m-%d')
    return v


def num(v):
    try:
        return float(v) if v not in (None, '') else 0
    except Exception:
        return 0


def s(v):
    if v is None:
        return ''
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


ws = wb['Stock']
top = {r[0].coordinate: r for r in []}
mission = s(ws['O3'].value) if not hasattr(ws, 'iter_rows') else None
cells = {}
for row in ws.iter_rows(min_row=3, max_row=5, min_col=15, max_col=15):
    for c in row:
        cells[c.coordinate] = c.value
arts = []
for row in ws.iter_rows(min_row=8, max_col=17, values_only=True):
    if not row[2]:
        continue
    ref = s(row[1]) or (s(row[2]) + '-' + s(row[3]))
    arts.append({'date': d(row[0]), 'ref': ref, 'des': s(row[2]), 'bail': s(row[3]), 'cond': s(row[4]),
                 'unit': s(row[5]), 'cat': s(row[6]), 'pu': num(row[7]), 'init': num(row[8]),
                 'min': num(row[9]), 'max': num(row[10]), 'fiche': s(row[16])})
ws = wb['Mouvement']
mv = []
for row in ws.iter_rows(min_row=8, max_col=23, values_only=True):
    if not row[2]:
        continue
    mv.append({'date': d(row[0]), 'ref': s(row[2]), 'type': s(row[10]), 'qte': num(row[11]), 'pu': num(row[12]),
               'ri': s(row[15]), 'dem': s(row[16]), 'colis': s(row[17]), 'wb': s(row[18]), 'per': d(row[21]) or ''})
ws = wb['Data']
bail, dem, cat, uni = [], [], [], []
for row in ws.iter_rows(min_row=3, max_row=40, max_col=9, values_only=True):
    if row[1] and len(bail) < 11 and row[1] not in ('FR', 'Oui', 'Non', 'N/A'):
        bail.append({'code': s(row[1]), 'nom': s(row[2])})
    if row[4]:
        dem.append(s(row[4]))
    if row[6] and s(row[6]):
        cat.append(s(row[6]))
for row in ws.iter_rows(min_row=11, max_row=28, min_col=9, max_col=9, values_only=True):
    if row[0]:
        uni.append(s(row[0]))
data = {'settings': {'mission': s(cells.get('O3')), 'projet': s(cells.get('O4')), 'annee': s(cells.get('O5'))},
        'bailleurs': bail, 'demandeurs': dem, 'categories': cat, 'unites': sorted(set(uni), key=uni.index),
        'articles': arts, 'mvts': mv, 'inv': {}}
json.dump(data, open(sys.argv[2], 'w'), ensure_ascii=False)
print(len(arts), 'articles', len(mv), 'mouvements', data['settings'], bail, dem, cat)
