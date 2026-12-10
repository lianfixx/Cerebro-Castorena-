"""10/12/2026 14:20: ID 16, síntesis completas de los acuerdos 8 a 11 del D.A. 229/2024. Agente: Claude Code."""
import openpyxl, copy, sys, json, datetime
src,dst,out=sys.argv[1:4]
wb=openpyxl.load_workbook(src); ws=wb['Concentrado']; f=wb['Concentrado · Fuentes']; b=wb['Bitácora']; r=wb['Resumen']
FU="SISE, D.A. 229/2024: síntesis completas de los acuerdos 8 (10/03/2025), 9 (14/04/2025), 10 (23/09/2025) y 11 (11/12/2025). Capturas de Emi del 10/12/2026 (evidencia/asuntos_despacho_2026-12-10_v9/)."
NIV="Documento leído (síntesis completas del SISE)"
cambios=[]
def put(ref,new,campo,fecha,niv=NIV):
    cambios.append(["10/12/2026","concentrado",16,campo,ws[ref].value,new,fecha,FU,niv,None]); ws[ref].value=new
put('D22',"Origen: Primera Sala Regional de Oriente, TFJA (Puebla); magistrada Erika Elizabeth Ramm González · Amparo: 3.er TCC en Materia Administrativa del Sexto Circuito (San Andrés Cholula), D.A. 229/2024, ponencia de la secretaria en funciones de magistrada María del Rosario Hernández García; integración desde el 15/09/2025: Israel Flores Rodríguez (presidente), Luis Ramón Marín Barrera y Hernández García; secretario de acuerdos José Manuel Torres Durán","Órgano / Sede","23/09/2025")
put('E22',"Amparo directo en estado de sentencia: turnado el 10/03/2025 a la ponencia de María del Rosario Hernández García con efectos de citación para sentencia (art. 183 Ley de Amparo). Sin proyecto ni sesión 21 meses después; sin acuerdos en 2026.","Estado","10/03/2025")
put('F22',"11/12/2025 (publicado 12/12): se ordena tramitar el acceso de nuestro autorizado al expediente electrónico en el Portal de Servicios en Línea del PJF (AG 12/2020); el asunto sigue turnado a Hernández García. 23/09/2025: nueva integración desde el 15/09/2025 (Flores Rodríguez, Marín Barrera, Hernández García); sigue turnado. 14/04/2025: integración desde el 16/04/2025 (Ramírez González, Hernández García, Rojas Trujillo); sigue turnado. 10/03/2025: TÚRNESE a Hernández García para el proyecto, con efectos de citación para sentencia; integración desde el 01/10/2024: Ramírez González, Soto Morales, Hernández García.","Último movimiento y fecha","11/12/2025")
put('G22',"1) Entrar al expediente electrónico del D.A. 229/2024 en el Portal de Servicios en Línea con el usuario del autorizado (acceso ordenado el 11/12/2025) y revisar constancias y si ya hay proyecto. 2) Con el Licenciado, presentar una promoción que pida se formule el proyecto y se liste para sesión, porque el plazo de 90 días del art. 183 de la Ley de Amparo venció hace más de un año. 3) Revisar el SISE cada semana por el listado.","Próximo paso","10/12/2026","Análisis del agente")
put('I22',"SISE D.A. 229/2024 (lista y síntesis 8 a 11, capturas de Emi del 10/12/2026) y Boletín TFJA del 1173/22-12-01-7","Fuente","10/12/2026")
base=f.max_row
row=["16","PREFERENCIA EN DEPORTES","SISE · síntesis 8 a 11","Turno a la ponencia de María del Rosario Hernández García el 10/03/2025 con efectos de citación para sentencia (art. 183 LA); cambios de integración del 16/04/2025 y del 15/09/2025 sin cambiar la ponencia; 11/12/2025 acceso al expediente electrónico ordenado para el autorizado de la quejosa.","Capturas del SISE de Emi, 10/12/2026",datetime.datetime(2025,12,11),None]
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
wb.save(dst); json.dump({"cambios":cambios},open(out,'w'),ensure_ascii=False,indent=2,default=str); print(len(cambios),nl)
