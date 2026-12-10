"""10/12/2026 13:35: ID 14 (amparo 1143/2024-I), lista de acuerdos del SISE. Agente: Claude Code."""
import openpyxl, copy, sys, json, datetime
src,dst,out=sys.argv[1:4]
wb=openpyxl.load_workbook(src); ws=wb['Concentrado']; v=wb['Concentrado · Visitas']; f=wb['Concentrado · Fuentes']; b=wb['Bitácora']; r=wb['Resumen']
FU="SISE, Juzgado 12.º de Distrito en Materia Administrativa CDMX, amparo indirecto 1143/2024: acuerdos 49 a 61 (28/05 a 03/12/2026), síntesis de los autos del 09/09 y 03/12/2026 y listado de resoluciones (sentencia, ingreso 28/11/2024, tema ISAI). Capturas de Emi del 10/12/2026 (evidencia/asuntos_despacho_2026-12-10_v6/)."
NIV="Documento leído (síntesis y lista de acuerdos del SISE, capturas de Emi)"
cambios=[]
def put(sh,ref,new,campo,fecha,niv=NIV):
    cambios.append(["10/12/2026","concentrado",14,campo,sh[ref].value,new,fecha,FU,niv,None]); sh[ref].value=new
put(ws,'E20',"Cumplimiento de la sentencia de amparo (tarifa progresiva del ISAI). 03/12/2026: el Juzgado requiere de nuevo a la autoridad vinculada y a su superior jerárquico, previo a imponer multa, con apercibimiento.","Estado","03/12/2026")
put(ws,'F20',"03/12/2026 (publicado 04/12): se requiere nuevamente, previo a imponer multa, a la autoridad vinculada y a su superior jerárquico el cumplimiento del fallo protector, apercibidas. Antes: 09/09/2026 se tienen por hechas manifestaciones de la autoridad sobre el requerimiento; 19/08/2026 el órgano revisor declaró infundados los recursos de queja y no se requirió por estar corriendo la prórroga concedida a la autoridad; 18/08/2026 manifestaciones de las autoridades y reiteración de la quejosa; junio 2026, queja de la autoridad contra el auto del 27/05/2026 admitida por el 18.º TCC.","Último movimiento y fecha","03/12/2026")
put(ws,'G20',"Ya no presentar el proyecto de nuevo requerimiento: el Juzgado requirió el 03/12/2026. Revisar en el SISE si la autoridad responde dentro del plazo. Si no cumple, pedir que se haga efectivo el apercibimiento (multa) y que se remita el expediente al Tribunal Colegiado para el trámite de inejecución (arts. 192 y 193 Ley de Amparo); ajustar con el Licenciado el proyecto de incidente del 19/10. Leer el acuerdo 58 (18/08/2026), que menciona la solicitud reiterada de la quejosa, y el auto del 27/05/2026.","Próximo paso","10/12/2026","Análisis del agente sobre los acuerdos leídos")
put(ws,'I20',"SISE 1143/2024 (capturas de Emi del 10/12/2026); antes Concentrado 19013131d8dd, Principal fila 19, y visita del 28/10/2026","Fuente","10/12/2026")
put(v,'I19',"Ya hay nuevo requerimiento con apercibimiento de multa (03/12/2026). Preguntar si la autoridad respondió y cuándo vence el plazo; pedir copia del acuerdo del 18/08/2026.","Visitas · qué pedir (Juzgado 12.º)","03/12/2026")
base=f.max_row
row=["14","JULIO CÉSAR LÓPEZ MORALES / ROCÍO TIRZO MEDINA","SISE · acuerdos 49 a 61","Amparo indirecto 1143/2024, Juzgado 12.º Administrativo. Sentencia en el listado de resoluciones (ingreso 28/11/2024; tema: tarifa progresiva del ISAI). 28/05/2026 gestiones de cumplimiento del Director de Atención y Procesos Referentes a Servicios Tributarios. 09/06 y 10/06 recurso interpuesto y remisión al Colegiado en turno. 18/06 y 22/06 el 18.º TCC admite la queja de la autoridad contra el auto del 27/05/2026. 08/07 y 10/07 gestiones de cumplimiento del Subtesorero y del Director. 18/08 manifestaciones de las autoridades; la quejosa reiteró su solicitud. 19/08 el órgano revisor declara infundados los recursos de queja; no se requiere por la prórroga concedida a la autoridad. 09/09 manifestaciones de la autoridad tenidas por hechas. 03/12/2026 nuevo requerimiento previo a multa a la autoridad vinculada y a su superior.","Capturas del SISE de Emi, 10/12/2026",datetime.datetime(2026,12,3),None]
for j,val in enumerate(row,1):
    c=f.cell(base+1,j); c._style=copy.copy(f.cell(base,j)._style); c.value=val
last=b.max_row
for k,rw in enumerate(cambios,1):
    for j,val in enumerate(rw,1):
        c=b.cell(last+k,j); c._style=copy.copy(b.cell(last,j)._style); c.value=None if val is None else (str(val) if j==3 else val)
nl=last+len(cambios)
for rr in r.iter_rows():
    for c in rr:
        if isinstance(c.value,str) and f'$B${last}' in c.value: c.value=c.value.replace(f'$B${last}',f'$B${nl}').replace(f'$C${last}',f'$C${nl}')
        if isinstance(c.value,str) and c.value.startswith('Estado al 10/12/2026'): c.value=c.value.replace('ID 3, 6, 9, 10, 11 y 13','ID 3, 6, 9, 10, 11, 13 y 14',1)
wb.save(dst); json.dump({"cambios":cambios},open(out,'w'),ensure_ascii=False,indent=2,default=str); print(len(cambios),nl)
