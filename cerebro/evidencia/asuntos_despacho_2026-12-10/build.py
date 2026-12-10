"""Versión del 10/12/2026: ID 10 (D.A. 564/2026, SISE) e ID 11 (memorándum entregado). Agente: Claude Code."""
import openpyxl, copy, sys, json
src, dst = sys.argv[1], sys.argv[2]
wb = openpyxl.load_workbook(src)
ws = wb['Concentrado']; v = wb['Concentrado · Visitas']; f = wb['Concentrado · Fuentes']; b = wb['Bitácora']; r = wb['Resumen']
cambios = []
def put(sh, ref, new, fam, id_, campo, fecha, fuente, nivel, nota=None):
    old = sh[ref].value
    sh[ref].value = new
    cambios.append([ "10/12/2026", fam, id_, campo, old, new, fecha, fuente, nivel, nota ])
SISE = "SISE, 21.º Colegiado Administrativo, D.A. 564/2026: autos del 17/11/2026 (publicado 18/11) y 25/11/2026 (publicado 26/11). Capturas de Emi del 10/12/2026 (cerebro/evidencia/asuntos_despacho_2026-12-10/)."
NIV = "Documento leído (síntesis del acuerdo en SISE, captura de Emi)"
# ID 10, fila 16
put(ws,'E16',"Amparo directo en estado de resolución; turnado al magistrado presidente como ponente (art. 183 Ley de Amparo) el 25/11/2026",'concentrado',10,'Estado','25/11/2026',SISE,NIV)
put(ws,'F16',"25/11/2026 (publicado 26/11): el asunto está en estado de resolución y se turna al magistrado presidente (art. 183 Ley de Amparo). Antes, 17/11/2026 (publicado 18/11): se tienen por formulados los alegatos de la tercero interesada (Subdirección Divisional de la Administración Tributaria en San Antonio, Tesorería CDMX, por la Procuraduría Fiscal); no se le reconocen autorizados; el testimonio del fallo se le remitirá por oficio.",'concentrado',10,'Último movimiento y fecha','25/11/2026',SISE,NIV)
put(ws,'G16',"Esperar el listado para sesión del 21.º Colegiado y revisar el SISE cada semana o dos. El auto de turno hace las veces de citación para sentencia; no hay plazo ni promoción pendiente de nuestra parte. Confirmar con la demanda de amparo quién es el quejoso y qué resolución se reclama (por los acuerdos, la tercero interesada es la Tesorería, lo que indica que promovió Alamillo; no consta). Origen TJ/V-108513/2025 y R.A.J. 33808/2026.",'concentrado',10,'Próximo paso','10/12/2026',SISE,"Deducción del agente sobre los acuerdos leídos; el quejoso no consta")
put(ws,'I16',"SISE (capturas de Emi del 10/12/2026); antes Concentrado 19013131d8dd, Principal fila 15",'concentrado',10,'Fuente','10/12/2026',SISE,NIV)
put(v,'I20',"Turnado al magistrado presidente el 25/11/2026 (art. 183). Preguntar en la Mesa 4 si ya hay proyecto y para qué sesión se lista.",'concentrado',10,'Visitas · qué pedir (21.º Colegiado)','25/11/2026',SISE,NIV)
# ID 11, fila 17
put(ws,'G17',"Acuerdo de 06/03/2026, Ponencia Cinco: las autoridades ya contestaron la ampliación; se concedieron cinco días para alegatos y, vencidos, quedó cerrada la instrucción y pendiente la sentencia. Magistrado Instructor: Mtro. Francisco Javier Barba Lozano. Secretario de Acuerdos: Mtro. Luis Alberto Nieto Estefes. Memorándum con fecha 11/11/2026 entregado (Emi, 10/12/2026; fecha de entrega no indicada). Preguntar en la ponencia (55 5002 0100, ext. 1138) si ya hay proyecto o sentencia y, en su caso, fecha de notificación. No consta en lo revisado si se presentaron alegatos. Expediente fotografiado en Drive, carpeta FARMACIAS MOGA.",'concentrado',11,'Próximo paso','No consta',"Emi en sesión de Claude, 10/12/2026 11:25: «Sí se entregó el memorándum fechado 11/11».","Confirmación de Emi")
put(v,'I13',"Memorándum ya entregado (Emi, 10/12/2026). Con el Mtro. Luis Alberto Nieto Estefes: preguntar si ya hay proyecto o sentencia y, en su caso, fecha de notificación.",'concentrado',11,'Visitas · qué pedir (Ponencia Cinco)','No consta',"Emi en sesión de Claude, 10/12/2026 11:25.","Confirmación de Emi")
# Fuentes
base = f.max_row
rows = [["10","JUAN ALAMILLO AYALA","SISE","D.A. 564/2026, 21.º Colegiado Administrativo. Auto 17/11/2026 (publ. 18/11): alegatos de la tercero interesada (Tesorería CDMX, Administración Tributaria San Antonio, por la Procuraduría Fiscal); sin autorizados; testimonio del fallo por oficio. Auto 25/11/2026 (publ. 26/11): estado de resolución, turno al magistrado presidente (art. 183 Ley de Amparo).","Capturas de SISE enviadas por Emi en sesión de Claude, 10/12/2026","2026-11-25",None],
        ["11","FARMACIAS MOGA","Confirmación de Emi","Memorándum con fecha 11/11/2026 entregado en la Ponencia Cinco; fecha de entrega no indicada.","Emi en sesión de Claude, 10/12/2026 11:25","2026-12-10",None]]
import datetime
for i,row in enumerate(rows,1):
    for j,val in enumerate(row,1):
        c=f.cell(base+i,j); c._style=copy.copy(f.cell(base,j)._style)
        if j==6: val=datetime.datetime.strptime(val,'%Y-%m-%d')
        c.value=val
# Bitácora
last=b.max_row
for k,row in enumerate(cambios,1):
    for j,val in enumerate(row,1):
        c=b.cell(last+k,j); c._style=copy.copy(b.cell(last,j)._style)
        c.value = None if val is None else str(val) if j==3 else val
newlast=last+len(cambios)
for row in r.iter_rows():
    for c in row:
        if isinstance(c.value,str) and '$B$27' in c.value:
            c.value=c.value.replace('$B$27',f'$B${newlast}').replace('$C$27',f'$C${newlast}')
# nota en A3 del Resumen si existe estado
for row in r.iter_rows(max_row=3):
    for c in row:
        if isinstance(c.value,str) and c.value.startswith('Estado al 09/12/2026'):
            c.value=c.value.replace('Estado al 09/12/2026','Estado al 10/12/2026 (novedades del día en ID 10 y 11; ver Bitácora)',1)
wb.save(dst)
json.dump({"cambios":cambios,"filas_fuentes":[base+1,base+2],"filas_bitacora":[last+1,newlast]},open(sys.argv[3],'w'),ensure_ascii=False,indent=2,default=str)
print(len(cambios),newlast)
