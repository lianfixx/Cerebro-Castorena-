import openpyxl, json, sys
from openpyxl.utils import get_column_letter as L
a=openpyxl.load_workbook('../tfca_v6/Expedientes TFCA y San Lázaro.xlsx'); b=openpyxl.load_workbook('Expedientes TFCA y San Lázaro.xlsx')
assert a.sheetnames==b.sheetnames
ch=json.load(open('cambios.json'))
dif=set(); est=[]; nuevas=set()
for n in a.sheetnames:
    x,y=a[n],b[n]; sh=1 if n in ('Estado por expediente','Hoy · pendientes') else 0
    for r in range(1,max(x.max_row,y.max_row)+1):
        for c in range(1,max(x.max_column,y.max_column)+1):
            q=y.cell(r,c)
            if sh and r>=4:
                if c==1:
                    if r>4: nuevas.add((n,q.coordinate))
                    continue
                p=x.cell(r,c-1)
            else: p=x.cell(r,c)
            if p.value!=q.value: dif.add((n,q.coordinate))
            elif (p.font.b,p.number_format,p.alignment.wrap_text,p.border.left.style,p.fill.fgColor.rgb)!=(q.font.b,q.number_format,q.alignment.wrap_text,q.border.left.style,q.fill.fgColor.rgb): est.append((n,q.coordinate,p.fill.fgColor.rgb,q.fill.fgColor.rgb))
    if sh:
        for c in range(1,x.max_column+1):
            assert x.column_dimensions[L(c)].width==y.column_dimensions[L(c+1)].width,(n,c)
        assert y.cell(4,1).value=='N.º'
reg_cells={(c['hoja'],c['celda']) for c in ch if c['de_v6']!='(nueva)'}
reg_new={(c['hoja'],c['celda']) for c in ch if c['de_v6']=='(nueva)'}
bit_new={(n,c) for (n,c) in reg_new if n=='Bitácora de visitas'}
print('celdas cambiadas',len(dif),'| sin registro',dif-bit_new-reg_cells,'| registradas sin cambio',reg_cells-dif)
print('nuevas N.º',len(nuevas),'registradas',len(reg_new-bit_new), nuevas==(reg_new-bit_new),'| bitácora nuevas',len(bit_new))
print('estilo (solo rellenos de «Apersonado» esperados):',est)
for n in ('Estado por expediente','Hoy · pendientes','Bitácora de visitas'):
    ws=b[n]; print(n,ws.freeze_panes,ws.auto_filter.ref,ws.merged_cells.ranges,ws.oddHeader.right.text)
print('Expedientes/San Lázaro iguales:', all(a[n].cell(r,c).value==b[n].cell(r,c).value for n in ('Expedientes','San Lázaro') for r in range(1,a[n].max_row+1) for c in range(1,a[n].max_column+1)))
es=b['Estado por expediente']
for r in range(5,19): print(es.cell(r,1).value,es.cell(r,2).value,'|',es.cell(r,10).value[:42],'|',es.cell(r,10).fill.fgColor.rgb,'|',(es.cell(r,16).hyperlink.target[-10:] if es.cell(r,16).hyperlink else None))
ho=b['Hoy · pendientes']; print([(ho.cell(r,1).value,ho.cell(r,3).value) for r in range(5,22)])
txt=' '.join(str(c.value) for ws in b for row in ws.iter_rows() for c in row if c.value)
for s in ('recoger la copia certificada','no consta si ya se recogió','(v6)','Corte de la v6'): print(repr(s),txt.count(s))
