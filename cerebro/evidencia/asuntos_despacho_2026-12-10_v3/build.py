"""10/12/2026 12:25: ID 6, acuse del escrito de firmeza a la Sala 11 (30/11/2026). Agente: Claude Code."""
import openpyxl, copy, sys, json, datetime
src,dst,out=sys.argv[1:4]
wb=openpyxl.load_workbook(src); ws=wb['Concentrado']; v=wb['Concentrado · Visitas']; f=wb['Concentrado · Fuentes']; b=wb['Bitácora']; r=wb['Resumen']
ACUSE="https://drive.google.com/file/d/1Pe1wwequT0K5Adq5mQ0QU8ZygmhpCDcJ/view"
FU="Acuse (pág. 1, fotografía de Emi del 10/12/2026): escrito de Guillermo Castorena Álvarez, autorizado de la actora, a la Décimo Primera Sala Regional en la CDMX (TFJA), sello de Oficialía de Partes 2026 NOV 30 PM 12:32; solicita acuerdo de firmeza con base en el art. 53, fr. II y último párrafo, LFPCA. Drive "+ACUSE+". Boletín Jurisdiccional TFJA consultado el 10/12/2026: última publicación 20/11/2026."
cambios=[]
def put(sh,ref,new,campo,fecha,niv="Documento leído (acuse fotografiado, solo pág. 1)"):
    cambios.append(["10/12/2026","concentrado",6,campo,sh[ref].value,new,fecha,FU,niv,None]); sh[ref].value=new
put(ws,'F12',"30/11/2026 12:32: presentado en Oficialía de Partes de la Sala 11 (TFJA) el escrito que pide acordar que la sentencia del 05/01/2026 quedó firme y causó ejecutoria (art. 53, fr. II y último párrafo, LFPCA). Sin acuerdo publicado al 10/12/2026 (último en el Boletín: 20/11/2026). La promoción al Sexto Colegiado (copias certificadas) no se ha presentado (Emi, 10/12/2026).","Último movimiento y fecha","30/11/2026")
put(ws,'G12',"Revisar el Boletín Jurisdiccional del TFJA (expediente 4865/24-17-11-5) hasta que se acuerde el escrito del 30/11. Presentar la promoción al Sexto Colegiado (copias certificadas de la ejecutoria del 04/12/2025 y de los acuerdos del 28/01 y 26/02/2026). Después, copias certificadas y gestión de cobro.","Próximo paso","10/12/2026","Relato de Emi y consulta del Boletín")
put(ws,'I12',"Acuse del 30/11/2026 (Drive) y Boletín Jurisdiccional TFJA al 10/12/2026; antes Concentrado 19013131d8dd, Principal fila 11, y sesión del 23/11/2026.","Fuente","10/12/2026")
put(ws,'J12',ACUSE,"Enlace","30/11/2026")
base=f.max_row
row=["6","VISION COMERCIAL DEPORTIVA","Acuse · Sala 11","Escrito a la Décimo Primera Sala Regional en la CDMX del TFJA, presentado el 30/11/2026 a las 12:32 (sello de Oficialía de Partes). Pide acordar la firmeza de la sentencia del 05/01/2026 (art. 53, fr. II y último párrafo, LFPCA). Fotografía solo de la primera página. Carpeta del asunto: https://drive.google.com/drive/folders/1Htvv6g0rfSJYY4RkySWnbxD8kMB4S37P","Fotografía de Emi, 10/12/2026",datetime.datetime(2026,11,30),f'=HYPERLINK("{ACUSE}","Abrir acuse")']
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
        if isinstance(c.value,str) and c.value.startswith('Estado al 10/12/2026'): c.value=c.value.replace('ID 3, 10 y 11','ID 3, 6, 10 y 11',1)
wb.save(dst); json.dump({"cambios":cambios},open(out,'w'),ensure_ascii=False,indent=2,default=str); print(len(cambios),nl)
