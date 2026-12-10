"""Cotejo celda por celda: cada celda con contenido de las tablas anteriores debe estar en el libro único.
Uso: python3 cotejo.py <ruta_cerebro> <liverpool.json> <libro.xlsx> <salida.json>
"""
import sys, json, re, hashlib, datetime
import openpyxl

CER, LIVJ, NEW, OUTJ = sys.argv[1:5]
F = CER + '/fuentes/'
SRC = {
    'concentrado': 'concentrado/19013131d8dd_Concentrado_de_Expedientes_2026-11-17_ID12.xlsx',
    'archivo_muerto': 'archivo_muerto/8305a4b41f43_Catalogo_Archivo_Muerto.xlsx',
    'no_laborales_tfja': 'no_laborales_tfja/a52c4946e09d_No_laborales_TFJA_hoja4_de_Control_de_expedientes_Junta_Especial_2_C_1_.xlsx',
    'cotejo_acuses_indep': 'cotejo_acuses_indep/d1c7da599e51_Cotejo_acuses_INDEP_2026-10-15.xlsx',
    'cotejo_liverpool': 'cotejo_liverpool/531091b888bb_Cotejo_Grupo_Liverpool.numbers',
}
nw = openpyxl.load_workbook(NEW)
nv = openpyxl.load_workbook(NEW, data_only=True)
rep = {'libro': NEW.split('/')[-1], 'sha256_libro': hashlib.sha256(open(NEW, 'rb').read()).hexdigest(),
       'fuentes': {k: hashlib.sha256(open(F + v, 'rb').read()).hexdigest() for k, v in SRC.items()},
       'controles': {}, 'diferencias': []}


def ctl(name, ok, n, note=''):
    rep['controles'].setdefault(name, {'celdas_comparadas': 0, 'iguales': 0, 'nota': note})
    rep['controles'][name]['celdas_comparadas'] += n
    rep['controles'][name]['iguales'] += ok


def diff(name, where, a, b):
    rep['diferencias'].append({'control': name, 'donde': where, 'anterior': str(a)[:200], 'nuevo': str(b)[:200]})


def header_row(ws):
    for r in range(1, 12):
        if ws.cell(r, 1).value == 'ID':
            return r


def texts(ws):
    return ' \n '.join(str(c.value) for row in ws.iter_rows() for c in row if c.value is not None)


def eq(name, where, a, b):
    if a == b:
        ctl(name, 1, 1)
    else:
        ctl(name, 0, 1); diff(name, where, a, b)


def contains(name, where, needle, hay):
    ok = needle is None or str(needle).strip() in hay
    ctl(name, int(ok), 1)
    if not ok:
        diff(name, where, needle, '(no encontrado)')


def block(name, src_ws, r0, r1, ncol, dst_ws, dst_r0, dst_c0=11, extra=None):
    """Compara filas r0..r1 (columnas 1..ncol) con el bloque destino desde dst_r0, columna dst_c0."""
    k = 0
    for sr in range(r0, r1 + 1):
        vals = [src_ws.cell(sr, c).value for c in range(1, ncol + 1)]
        if all(v is None for v in vals):
            continue
        for c, v in enumerate(vals):
            eq(name, '{}!{}{}'.format(src_ws.title, openpyxl.utils.get_column_letter(c + 1), sr), v, dst_ws.cell(dst_r0 + k, dst_c0 + c).value)
        if extra:
            eq(name, '{} fila {} hoja de origen'.format(src_ws.title, sr), extra, dst_ws.cell(dst_r0 + k, dst_c0 + ncol).value)
        k += 1
    return k

# Concentrado
cw = openpyxl.load_workbook(F + SRC['concentrado'])
cv = openpyxl.load_workbook(F + SRC['concentrado'], data_only=True)
D = nw['Concentrado']; hr = header_row(D); T = texts(D)
block('concentrado_principal', cw['Principal'], 6, 32, 14, D, hr)
for a in ('B2', 'A4', 'A5'):
    contains('concentrado_principal', 'Principal!' + a, cw['Principal'][a].value, T)
V = nw['Concentrado · Visitas']
vis = {}
for r in range(5, V.max_row + 1):
    vis[(V.cell(r, 1).value, V.cell(r, 5).value)] = r
formulas_vistas = 0
for name in cw.sheetnames[1:-1]:
    s = cw[name]; sede = s['B2'].value
    vr = next(r for (sd, i), r in vis.items() if sd == sede)
    eq('concentrado_vistas', name + '!A4', s['A4'].value, V.cell(vr, 2).value)
    eq('concentrado_vistas', name + '!A5', s['A5'].value, V.cell(vr, 3).value)
    eq('concentrado_vistas', name + '!H2', s['H2'].value, V.cell(vr, 4).value)
    vhead = ' | '.join(str(V.cell(4, c).value) for c in range(1, 13))
    for c in (1, 3, 4, 5):
        contains('concentrado_vistas', name + '!{}6 (encabezado)'.format('ABCDE'[c - 1]), s.cell(6, c).value, vhead)
    for sr in range(7, s.max_row + 1):
        idv = s.cell(sr, 1).value
        if idv is None:
            continue
        r = vis.get((sede, idv))
        if r is None:
            ctl('concentrado_vistas', 0, 1); diff('concentrado_vistas', name + ' ID {}'.format(idv), idv, '(fila ausente)'); continue
        for c_src, c_dst in ((1, 5), (3, 7), (4, 8), (5, 9)):
            eq('concentrado_vistas', '{}!{}{}'.format(name, 'ACDE'[[1, 3, 4, 5].index(c_src)], sr), s.cell(sr, c_src).value, V.cell(r, c_dst).value)
        for c in (2, 6, 7, 8, 9):
            f = str(s.cell(sr, c).value)
            m = re.search(r'Principal!\$([A-N])\$7:\$\1\$32', f)
            ok = bool(m) and f.startswith('=IF(INDEX(Principal!')
            formulas_vistas += 1
            # la fórmula solo lee Principal por ID: su valor ya está en las columnas propias del Concentrado
            col = m.group(1) if m else None
            pr = cv['Principal']
            src_val = cv[name].cell(sr, c).value
            row_p = next(rr for rr in range(7, 33) if pr.cell(rr, 1).value == idv)
            ref = pr['{}{}'.format(col, row_p)].value if col else None
            if ref is None:
                ref = ''
            same = (src_val == ref) or (src_val in (None, '') and ref in (None, ''))
            ctl('concentrado_vistas_formulas', int(ok and same), 1,
                'Fórmulas INDEX/MATCH de las vistas: se comprobó que su valor guardado es igual a la celda de Principal que leen; ese valor está en las columnas propias del Concentrado.')
            if not (ok and same):
                diff('concentrado_vistas_formulas', '{}!{}{}'.format(name, openpyxl.utils.get_column_letter(c), sr), src_val, ref)
rep['controles']['concentrado_vistas']['filas_destino'] = V.max_row - 4
S = cw['Fuentes y cotejo']; W = nw['Concentrado · Fuentes']
for row in S.iter_rows():
    for c in row:
        if c.value is not None:
            eq('concentrado_fuentes', 'Fuentes y cotejo!' + c.coordinate, c.value, W[c.coordinate].value)

# No laborales
s = openpyxl.load_workbook(F + SRC['no_laborales_tfja'])['No laborales (TFJA)']
D = nw['No laborales (TFJA)']; hr = header_row(D); T = texts(D)
block('no_laborales_tfja', s, 4, 6, 10, D, hr)
for a in ('A2', 'A3'):
    contains('no_laborales_tfja', a, s[a].value, T)

# Liverpool
L = json.load(open(LIVJ))
D = nw['Cotejo Liverpool']; hr = header_row(D); T = texts(D)
rows = L['Cotejo 2']['rows']
contains('cotejo_liverpool', 'Cotejo 2!A1', rows[0][0], T)
for k, v in enumerate(rows[1:]):
    for c, x in enumerate(v):
        eq('cotejo_liverpool', 'Cotejo 2 fila {} col {}'.format(k + 2, c + 1), x, D.cell(hr + k, 11 + c).value)
for view, col in (('VIVOS', 2), ('GANADOS', 3), ('PERDIDOS', 4)):
    vr = L[view]['rows']
    contains('cotejo_liverpool_vistas', view + '!A1', vr[0][0], T)
    lista = [(x[0], x[1]) for x in vr[2:]]
    esperado = [(x[0], x[1]) for x in rows[2:] if x[col]]
    ok = sorted(lista) == sorted(esperado)
    ctl('cotejo_liverpool_vistas', int(ok), 1, 'Cada vista coincide con las filas marcadas con X en «Cotejo 2» (filtro por Estado).')
    if not ok:
        diff('cotejo_liverpool_vistas', view, lista, esperado)
    rep['controles']['cotejo_liverpool_vistas'][view] = len(lista)

# Cotejo acuses
aw = openpyxl.load_workbook(F + SRC['cotejo_acuses_indep'])
D = nw['Cotejo acuses INDEP']; hr = header_row(D); T = texts(D)
k = block('cotejo_acuses_indep', aw['Partes distintas'], 7, aw['Partes distintas'].max_row, 10, D, hr + 1, extra='Partes distintas')
block('cotejo_acuses_indep', aw['Observaciones'], 7, aw['Observaciones'].max_row, 10, D, hr + 1 + k, extra='Observaciones')
for sh in ('Partes distintas', 'Observaciones'):
    for c in range(1, 11):
        contains('cotejo_acuses_indep', sh + '!encabezado', aw[sh].cell(6, c).value, T)
    for a in ('A2', 'A3', 'A4', 'A5'):
        contains('cotejo_acuses_indep', sh + '!' + a, aw[sh][a].value, T)

# Archivo muerto
mw = openpyxl.load_workbook(F + SRC['archivo_muerto'])
mv = openpyxl.load_workbook(F + SRC['archivo_muerto'], data_only=True)
D = nw['Archivo muerto']; hr = header_row(D); T = texts(D)
block('archivo_muerto', mw['Catálogo'], 4, 82, 10, D, hr)
contains('archivo_muerto', 'Catálogo!A1', mw['Catálogo']['A1'].value, T)
contains('archivo_muerto', 'Catálogo!A2', mw['Catálogo']['A2'].value.strip(), T)
R = nv['Resumen']; TR = texts(nw['Resumen'])
rc = mv['Resumen por caja']
for a in ('A1', 'A3', 'B3', 'C3', 'D3', 'A11', 'A13'):
    contains('archivo_muerto_resumen', 'Resumen por caja!' + a, rc[a].value, TR)
for k in range(8):
    for c in range(1, 5):
        a = rc.cell(4 + k, c).value
        b = R.cell(22 + k, c).value
        if a is None:
            ctl('archivo_muerto_resumen', 0, 1); diff('archivo_muerto_resumen', 'Resumen por caja!{}{} sin valor guardado'.format('ABCD'[c - 1], 4 + k), a, b)
        else:
            eq('archivo_muerto_resumen', 'Resumen por caja!{}{} (valor calculado)'.format('ABCD'[c - 1], 4 + k), a, b)
pe = mw['Pendientes']
for rr in (1, 3, 4, 5, 6, 7):
    contains('archivo_muerto_pendientes', 'Pendientes!A{}'.format(rr), pe.cell(rr, 1).value, TR)

tot = sum(v['celdas_comparadas'] for v in rep['controles'].values())
ok = sum(v['iguales'] for v in rep['controles'].values())
rep['resumen'] = {'celdas_comparadas': tot, 'iguales': ok, 'diferencias': len(rep['diferencias']), 'resultado': 'CORRECTO' if tot == ok else 'CON DIFERENCIAS'}
rep['generado'] = datetime.datetime.now(datetime.timezone(datetime.timedelta(hours=-6))).isoformat(timespec='seconds')
json.dump(rep, open(OUTJ, 'w'), ensure_ascii=False, indent=1)
print(json.dumps(rep['resumen'], ensure_ascii=False))
for d in rep['diferencias'][:15]:
    print(d)
