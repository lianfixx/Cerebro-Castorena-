import openpyxl, json, sys, hashlib
src, dst, bj, out = sys.argv[1:5]
a = openpyxl.load_workbook(src); n = openpyxl.load_workbook(dst)
av = openpyxl.load_workbook(src, data_only=True); nv = openpyxl.load_workbook(dst, data_only=True)
assert a.sheetnames == n.sheetnames, (a.sheetnames, n.sheetnames)
comp = 0; diffs = []; fdiff = []
for name in a.sheetnames:
    sa, sn = a[name], n[name]
    mr = max(sa.max_row, sn.max_row); mc = max(sa.max_column, sn.max_column)
    for r in range(1, mr + 1):
        for c in range(1, mc + 1):
            x = sa.cell(r, c).value; y = sn.cell(r, c).value
            if x is None and y is None: continue
            comp += 1
            if x != y: diffs.append([name, sn.cell(r, c).coordinate])
            # formula cached values
            if sn.cell(r, c).data_type == 'f':
                ov = av[name].cell(r, c).value; nw = nv[name].cell(r, c).value
                if ov != nw: fdiff.append([name, sn.cell(r, c).coordinate, ov, nw])
    # structure
    assert sorted(map(str, sa.merged_cells.ranges)) == sorted(map(str, sn.merged_cells.ranges)), name
    assert sa.auto_filter.ref == sn.auto_filter.ref or name == "Concentrado", name
    assert {k: v.width for k, v in sa.column_dimensions.items()} == {k: v.width for k, v in sn.column_dimensions.items()}, name
    assert sa.freeze_panes == sn.freeze_panes, name
print('celdas comparadas', comp, 'diferencias', len(diffs))
from collections import Counter
print(Counter(d[0] for d in diffs))
print('fórmulas con valor distinto:')
for d in fdiff: print('  ', d[0], d[1], repr(d[2])[:70], '->', repr(d[3])[:70])
# own arithmetic
R = nv['Resumen']; B = n['Bitácora']; C = n['Concentrado']
pairs = {}
for r in range(5, B.max_row + 1):
    fam = B.cell(r, 2).value; idv = B.cell(r, 3).value
    if fam and str(idv) != '—': pairs.setdefault(fam, set()).add(str(idv) if idv is not None else '')
exp = {'D6': len(pairs.get('concentrado', ())), 'D7': len(pairs.get('no_laborales_tfja', ())), 'D8': len(pairs.get('cotejo_liverpool', ())),
       'D9': len(pairs.get('cotejo_acuses_indep', ())), 'D10': len(pairs.get('archivo_muerto', ())), 'D11': len(pairs.get('altas', ())),
       'C6': sum(1 for r in range(8, 35) if C.cell(r, 1).value is not None),
       'E6': sum(1 for r in range(8, 35) if isinstance(C.cell(r, 8).value, str) and len(C.cell(r, 8).value) >= 1)}
ok = True
for k, v in exp.items():
    got = R[k].value
    flag = 'OK' if (got is not None and abs(float(got) - v) < 1e-9) else 'FALLA'
    if flag != 'OK': ok = False
    print(k, 'esperado', v, 'obtenido', got, flag)
for k in ['C7', 'C8', 'C9', 'C10', 'C11', 'C12', 'D11', 'C16', 'C17', 'C18']:
    print(k, R[k].value, '(antes', av['Resumen'][k].value, ')')
# Visitas formulas for changed IDs
V = nv['Concentrado · Visitas']; Vf = n['Concentrado · Visitas']
print('fórmula J9:', Vf['J9'].value)
for row in (9, 10, 11, 13, 14, 15):
    idv = V.cell(row, 5).value
    crow = next(r for r in range(8, 35) if str(C.cell(r, 1).value) == str(idv))
    e = C.cell(crow, 5).value; g = C.cell(crow, 7).value; 
    print(row, 'ID', idv, 'J==Estado', V.cell(row, 10).value == e, 'K==Próximo paso', V.cell(row, 11).value == g, '| L:', repr(V.cell(row, 12).value)[:60])
# errors / None in formula cells
bad = []
for name in n.sheetnames:
    for rowc in n[name].iter_rows():
        for c in rowc:
            if c.data_type == 'f':
                val = nv[name][c.coordinate].value
                if val is None or (isinstance(val, str) and val.startswith('#')): bad.append([name, c.coordinate, val, c.value[:60]])
print('fórmulas vacías o con error:', len(bad)); print(bad[:10])
json.dump({"celdas_comparadas": comp, "diferencias": len(diffs), "celdas": diffs}, open(out, 'w'), ensure_ascii=False, indent=1)
print('sha', hashlib.sha256(open(dst, 'rb').read()).hexdigest(), len(open(dst, 'rb').read()))
