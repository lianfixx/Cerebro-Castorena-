"""10/12/2026 12:55: ID 9 (amparo indirecto 1189/2026), lista completa de acuerdos del SISE. Agente: Claude Code."""
import openpyxl, copy, sys, json, datetime
src,dst,out=sys.argv[1:4]
wb=openpyxl.load_workbook(src); ws=wb['Concentrado']; v=wb['Concentrado · Visitas']; f=wb['Concentrado · Fuentes']; b=wb['Bitácora']; r=wb['Resumen']
FU="SISE, Juzgado 2.º de Distrito en Materia Administrativa CDMX, amparo indirecto 1189/2026: lista completa de 20 acuerdos (19/06 a 08/12/2026) y síntesis de los autos 05/08, 19/08, 08/09 y 08/12/2026; sin sentencias. Capturas de Emi del 10/12/2026 (evidencia/asuntos_despacho_2026-12-10_v4/)."
NIV="Documento leído (síntesis y lista de acuerdos del SISE, capturas de Emi)"
cambios=[]
def put(sh,ref,new,campo,fecha,niv=NIV):
    cambios.append(["10/12/2026","concentrado",9,campo,sh[ref].value,new,fecha,FU,niv,None]); sh[ref].value=new
put(ws,'B15',"1189/2026 · Queja Q.A. (I-B) 316/2026 (4.º TCC Administrativo) · Revisión contra la suspensión definitiva: número por identificar","Expediente","05/08/2026")
put(ws,'D15',"Origen: Juzgado 2.º de Distrito en Materia Administrativa, CDMX · Remitido el 08/12/2026 a los Juzgados de Distrito del Centro Auxiliar de la Primera Región (AG-POAJ-032/2026), juzgado por identificar · Recursos: 4.º TCC Administrativo, Primer Circuito (queja); revisión incidental, Colegiado por confirmar","Órgano / Sede","08/12/2026")
put(ws,'E15',"Amparo indirecto en trámite, sin sentencia. Audiencia constitucional no celebrada el 13/11/2026 (no hay acuerdo de esa fecha). Suspensión definitiva negada el 14/07/2026; revisión interpuesta el 05/08/2026. Expediente remitido el 08/12/2026 al Centro Auxiliar de la Primera Región por versar sobre la Ley de Turismo de la CDMX.","Estado","08/12/2026")
put(ws,'F15',"08/12/2026 (publicado 09/12): por el AG-POAJ-032/2026, el Juzgado 2.º remite el expediente y el cuaderno incidental a la Oficina de Correspondencia Común de los Juzgados del Centro Auxiliar de la Primera Región, que turnará al juzgado que dictará sentencia; las promociones se dirigen al juzgado auxiliar; expediente electrónico; notificación electrónica a la quejosa. Antes: 08/09/2026 difirió la audiencia al 13/11/2026 09:59 (informe justificado de Turismo sin los 8 días); no consta acuerdo posterior hasta el 08/12.","Último movimiento y fecha","08/12/2026")
put(ws,'G15',"1) Identificar el juzgado auxiliar y el número nuevo: revisar el SISE del 1189/2026 (acuerdo que reciba el acuse del auxiliar), el Portal de Servicios en Línea con e.firma o preguntar en el Juzgado 2.º por el oficio de remisión. No presentar promociones en el Juzgado 2.º. 2) Leer el acuerdo 4 (01/07/2026, incidental): testimonio del 4.º TCC en la queja Q.A. (I-B) 316/2026; el sentido no consta. 3) Identificar número y resultado de la revisión contra la suspensión definitiva (por la nota del juzgado, probablemente en el 4.º TCC; por confirmar). 4) Pedir al auxiliar nueva fecha de audiencia constitucional si no la fija.","Próximo paso","10/12/2026","Análisis del agente sobre los acuerdos leídos; lo marcado como probable o por confirmar no consta")
put(ws,'I15',"SISE 1189/2026, lista completa y síntesis (capturas de Emi del 10/12/2026); antes Concentrado 19013131d8dd, Principal fila 14","Fuente","10/12/2026")
put(v,'I18',"Asunto remitido el 08/12/2026 al Centro Auxiliar de la Primera Región. Preguntar por el oficio de remisión, su fecha y a qué juzgado auxiliar se turnó. No presentar promociones aquí.","Visitas · qué pedir (Juzgado 2.º)","08/12/2026")
base=f.max_row
rows=[["9","LUIS FELIPE DE LA VEGA KEEVER","SISE · lista de acuerdos","Amparo indirecto 1189/2026, Juzgado 2.º de Distrito en Materia Administrativa CDMX (quejosos, en plural). 19/06/2026 admite la demanda y forma el incidente. 25/06 escrito de Guillermo Castorena Álvarez, autorizado. 01/07 oficio del 4.º TCC Administrativo con testimonio (queja Q.A. (I-B) 316/2026; sentido no leído). 14/07 niega la suspensión definitiva. Informes justificados de Consejería Jurídica, ADIP, Turismo, Planeación y Desarrollo Económico (julio-agosto). 05/08 revisión contra la suspensión definitiva (arts. 81-I-a, 86-89); el juzgado informa la queja previa Q.A. (I-B) 316/2026 del 4.º TCC. 19/08 informe previo de Turismo en el incidente. 25/08 vista con el informe justificado de Turismo. 08/09 difiere la audiencia al 13/11/2026 09:59. Sin acuerdos entre el 08/09 y el 08/12. 08/12 remisión al Centro Auxiliar (AG-POAJ-032/2026). Sin sentencias.","Capturas del SISE de Emi, 10/12/2026",datetime.datetime(2026,12,8),None]]
for i,row in enumerate(rows,1):
    for j,val in enumerate(row,1):
        c=f.cell(base+i,j); c._style=copy.copy(f.cell(base,j)._style); c.value=val
last=b.max_row
for k,rw in enumerate(cambios,1):
    for j,val in enumerate(rw,1):
        c=b.cell(last+k,j); c._style=copy.copy(b.cell(last,j)._style); c.value=None if val is None else (str(val) if j==3 else val)
nl=last+len(cambios)
for rr in r.iter_rows():
    for c in rr:
        if isinstance(c.value,str) and f'$B${last}' in c.value: c.value=c.value.replace(f'$B${last}',f'$B${nl}').replace(f'$C${last}',f'$C${nl}')
        if isinstance(c.value,str) and c.value.startswith('Estado al 10/12/2026'): c.value=c.value.replace('ID 3, 6, 10 y 11','ID 3, 6, 9, 10 y 11',1)
wb.save(dst); json.dump({"cambios":cambios},open(out,'w'),ensure_ascii=False,indent=2,default=str); print(len(cambios),nl)
