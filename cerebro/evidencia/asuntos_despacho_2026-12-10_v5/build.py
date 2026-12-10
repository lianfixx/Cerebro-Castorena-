"""10/12/2026 13:05: ID 13 (Grupo Editorial FA-C), Boletín Jurisdiccional del TFJA. Agente: Claude Code."""
import openpyxl, copy, sys, json, datetime
src,dst,out=sys.argv[1:4]
wb=openpyxl.load_workbook(src); ws=wb['Concentrado']; v=wb['Concentrado · Visitas']; f=wb['Concentrado · Fuentes']; b=wb['Bitácora']; r=wb['Resumen']
FU="Boletín Jurisdiccional del TFJA consultado por Claude el 10/12/2026 por los expedientes 4805/23-17-01-1 y 2503/24-17-03-6 (texto guardado en evidencia/asuntos_despacho_2026-12-10_v5/). Síntesis de la sentencia truncada en el Boletín."
NIV="Documento leído (Boletín Jurisdiccional, síntesis publicadas)"
cambios=[]
def put(sh,ref,new,campo,fecha,niv=NIV):
    cambios.append(["10/12/2026","concentrado",13,campo,sh[ref].value,new,fecha,FU,niv,None]); sh[ref].value=new
put(ws,'D19',"Juicio atrayente: Primera Sala Regional Metropolitana (CDMX), TFJA; magistrada Elva Marcela Vivar Rodríguez, secretaria Laura Elena Pineda Torres · Acumulado: 2503/24-17-03-6, Tercera Sala Regional Metropolitana · Sede: TFJA Insurgentes 881","Órgano / Sede","30/04/2025")
put(ws,'E19',"Concluido con sentencia firme. Sentencia definitiva del 30/04/2025 (publicada 19/05/2025): sobresee respecto del oficio SAT 500-71-07-01-01-2021 del 10/06/2021 y declara la nulidad de la resolución impugnada en el juicio atrayente (la actora acreditó parcialmente su pretensión). Firme el 13/06/2025; firmeza declarada (publicada 11/07/2025).","Estado","13/06/2025")
put(ws,'F19',"11/07/2025: se certifica y declara la firmeza de la sentencia del 30/04/2025; la reclamación de la actora se declara sin materia; se informa a una autoridad que su pretensión se resolvió por interlocutoria del 28/02/2025 y que el juicio quedó resuelto. Sin publicaciones posteriores en el Boletín al 10/12/2026. Acumulación: 2503/24-17-03-6 (demanda contra la Subadministradora Desconcentrada de Recaudación 3 del SAT, admitida el 26/02/2024) se acumuló al 4805/23 (aviso publicado 05/07/2024).","Último movimiento y fecha","11/07/2025")
put(ws,'G19',"Revisar con el Licenciado si la autoridad de la CDMX (Dirección Ejecutiva de Crédito y Cobro) cumplió la nulidad y si hay algo que cobrar o devolver. Leer la sentencia completa para conocer los efectos (el Boletín la trunca) y confirmar a qué demanda corresponde el oficio SAT sobreseído (probablemente la del acumulado; no consta). Si no hay cumplimiento pendiente, archivar como concluido.","Próximo paso","10/12/2026","Análisis del agente; lo marcado como probable no consta")
put(ws,'I19',"Boletín Jurisdiccional TFJA (consulta del 10/12/2026); antes Concentrado 19013131d8dd, Principal fila 18","Fuente","10/12/2026")
put(ws,'B19',"4805/23-17-01-1 (atrayente) / acumulado 2503/24-17-03-6","Expediente","05/07/2024")
cambios.append(["10/12/2026","concentrado",13,"Visitas · qué pedir (Sala 1)",v['I5'].value,"Sentencia firme desde el 13/06/2025. Pedir la sentencia del 30/04/2025 (efectos) y preguntar si la autoridad informó el cumplimiento.","13/06/2025",FU,NIV,None]); v['I5'].value=cambios[-1][5]
base=f.max_row
row=["13","GRUPO EDITORIAL FAC","Boletín TFJA","4805/23-17-01-1, Primera Sala Regional Metropolitana. Demandadas: Dirección Ejecutiva de Crédito y Cobro (SAF CDMX) y Subadministradora Desconcentrada de Recaudación 3 del SAT. 11/12/2024 acuerdo confirmado por reclamación infundada de la autoridad (publ. 31/03/2025); incidente de nulidad de notificaciones de la demandada desechado (31/03/2025); interlocutoria de reclamación 28/02/2025; sentencia 30/04/2025 (publ. 19/05/2025): sobresee respecto del oficio SAT 500-71-07-01-01-2021 de 10/06/2021 y anula la resolución del juicio atrayente; firme 13/06/2025 (publ. 11/07/2025). Acumulado 2503/24-17-03-6 (Tercera Sala): admitido 26/02/2024; aviso de acumulación publicado 05/07/2024.","Consulta del Boletín Jurisdiccional por Claude, 10/12/2026",datetime.datetime(2025,7,11),'=HYPERLINK("https://www.tfja.gob.mx/boletin/jurisdiccional/","Abrir Boletín")']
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
        if isinstance(c.value,str) and c.value.startswith('Estado al 10/12/2026'): c.value=c.value.replace('ID 3, 6, 9, 10 y 11','ID 3, 6, 9, 10, 11 y 13',1)
wb.save(dst); json.dump({"cambios":cambios},open(out,'w'),ensure_ascii=False,indent=2,default=str); print(len(cambios),nl)
