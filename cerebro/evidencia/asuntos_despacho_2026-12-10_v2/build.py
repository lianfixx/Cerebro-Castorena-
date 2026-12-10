"""Versión del 10/12/2026 12:05: ID 3 (ADR 6989/2026 desechado). Agente: Claude Code."""
import openpyxl, copy, sys, json, datetime
src, dst, out = sys.argv[1:4]
wb = openpyxl.load_workbook(src)
ws = wb['Concentrado']; v = wb['Concentrado · Visitas']; f = wb['Concentrado · Fuentes']; b = wb['Bitácora']; r = wb['Resumen']
cambios=[]
FU="Acuerdo de la Presidencia de la SCJN del 11/09/2026 en el ADR 6989/2026 (firmado el 13/10/2026; PDF de Emi, 10/12/2026) y consulta pública de la SCJN (detalle 373780: desechamiento notificado el 14/10/2026). evidencia/asuntos_despacho_2026-12-10_v2/"
NIV="Documento leído (acuerdo completo con firma electrónica)"
def put(sh,ref,new,campo,fecha):
    cambios.append(["10/12/2026","concentrado",3,campo,sh[ref].value,new,fecha,FU,NIV,None]); sh[ref].value=new
put(ws,'B9',"D.A. 156/2026 · ADR 6989/2026 (registro 68197-MINTER) · R.A.J. 10705/2025 y acumulado R.A.J. 13302/2025","Expediente","11/09/2026")
put(ws,'D9',"Origen: Primera Sala Ordinaria, TJACDMX; apelación ante el Pleno Jurisdiccional de la Sala Superior (R.A.J. 10705/2025 y acumulado 13302/2025) · Amparo: 24.º TCC Administrativo, Primer Circuito · Revisión: SCJN (concluida)","Órgano / Sede","11/09/2026")
put(ws,'E9',"Concluido. ADR 6989/2026 desechado por improcedente (sin cuestión propiamente constitucional); sin medio de impugnación; causa estado. Queda firme la negativa del amparo (D.A. 156/2026) y la validez de la negativa de devolución del ISAI.","Estado","14/10/2026")
put(ws,'F9',"11/09/2026, firmado el 13/10 y notificado por lista el 14/10/2026: la Presidencia de la SCJN desecha el ADR 6989/2026 contra la sentencia del 24.º Colegiado del 26/06/2026 (D.A. 156/2026). Motivo: la demanda de amparo no planteó inconstitucionalidad de normas ni interpretación directa de la Constitución; los agravios son de legalidad (aplicación de las jurisprudencias PC.I.A. J/18 A y PR.A.C.CN. J/17 A; arts. 217 Ley de Amparo y 49, párrafo noveno, CFCDMX) o novedosos. Ordena archivar el toca.","Último movimiento y fecha","14/10/2026")
put(ws,'G9',"Asunto concluido en esta vía. Informar al Licenciado con el acuerdo. Pedir a la SCJN la devolución de originales si se aportaron (plazo de 30 días naturales tras concluir; probablemente vencido). Archivar el expediente físico. Cualquier otra vía (nueva solicitud, contradicción de criterios) la decide el Licenciado.","Próximo paso","10/12/2026")
put(ws,'I9',"Acuerdo SCJN ADR 6989/2026 (PDF) y consulta pública SCJN; antes Concentrado 19013131d8dd, Principal fila 8","Fuente","10/12/2026")
cambios.append(["10/12/2026","concentrado",3,"Visitas · qué pedir (SCJN)",v['I25'].value,"Asunto concluido: ADR 6989/2026 desechado (notificado 14/10/2026). Solo acudir si hay originales que recuperar.","14/10/2026",FU,NIV,None])
v['I25'].value=cambios[-1][5]
base=f.max_row
row=["3","GUILLERMO CASTORENA ÁLVAREZ","SCJN · desechamiento","ADR 6989/2026 (registro 68197-MINTER, recibido 13/08/2026). Acuerdo de Presidencia del 11/09/2026: desecha la revisión contra la sentencia del 24.º Colegiado del 26/06/2026 en el D.A. 156/2026 por ausencia de cuestión propiamente constitucional; sin medio de impugnación; archívese. Acto reclamado: sentencia del 15/12/2025 en R.A.J. 10705/2025 y acumulado 13302/2025. Resolución de origen: oficio SAF/TCDMX/SAT/AT/SJE/2157/2024 del 29/07/2024 (negativa de devolución de ISAI pagado el 16/02/2022).","PDF del acuerdo (firma electrónica 13/10/2026) enviado por Emi el 10/12/2026; consulta pública SCJN detalle 373780",datetime.datetime(2026,10,14),'=HYPERLINK("https://www2.scjn.gob.mx/ConsultasTematica/detalle/373780","Abrir fuente")']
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
        if isinstance(c.value,str) and c.value.startswith('Estado al 10/12/2026'): c.value=c.value.replace('ID 10 y 11','ID 3, 10 y 11',1)
wb.save(dst); json.dump({"cambios":cambios,"fila_fuentes":base+1,"filas_bitacora":[last+1,nl]},open(out,'w'),ensure_ascii=False,indent=2,default=str); print(len(cambios),last,nl)
