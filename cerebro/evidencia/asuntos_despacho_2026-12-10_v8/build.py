"""10/12/2026 14:10: ID 16, lista de acuerdos del D.A. 229/2024 en el SISE. Agente: Claude Code."""
import openpyxl, copy, sys, json, datetime
src,dst,out=sys.argv[1:4]
wb=openpyxl.load_workbook(src); ws=wb['Concentrado']; f=wb['Concentrado · Fuentes']; b=wb['Bitácora']; r=wb['Resumen']
FU="SISE, 3.er TCC en Materia Administrativa del Sexto Circuito, D.A. 229/2024: lista completa de 11 acuerdos (04/07/2024 a 11/12/2025) y listado de resoluciones vacío. Captura de Emi del 10/12/2026 (evidencia/asuntos_despacho_2026-12-10_v8/)."
NIV="Documento leído (lista de acuerdos del SISE, resúmenes truncados)"
cambios=[]
def put(ref,new,campo,fecha,niv=NIV):
    cambios.append(["10/12/2026","concentrado",16,campo,ws[ref].value,new,fecha,FU,niv,None]); ws[ref].value=new
put('E22',"Amparo directo D.A. 229/2024 sin sentencia y sin acuerdos desde el 11/12/2025 (casi un año). Último acuerdo: solicitud de nuestro autorizado de acceso al expediente electrónico.","Estado","11/12/2025")
put('F22',"SISE D.A. 229/2024 (11 acuerdos): 04/07/2024 se recibe la demanda remitida por la Sala; 11/07 y 05/11/2024 la Sala cumple requerimientos; 12/08/2024 oficio de la Dirección General de Asuntos Contenciosos y Procedimientos; 16/08/2024 oficio a la Dirección General de Fiscalización (Edomex); 16/01/2025 oficio de la Procuraduría Fiscal (Naucalpan); 10/03/2025 certificación del Secretario de Acuerdos con fundamento en el art. 24, fr. II; 14/04/2025 aviso a las partes por oficio de la Comisión de Adscripción; 23/09/2025 aviso por Acuerdo General del Órgano de Administración Judicial; 11/12/2025 (publicado 12/12) escrito del autorizado de la quejosa sobre acceso al expediente electrónico. Sin sentencia; nada en 2026.","Último movimiento y fecha","11/12/2025")
put('G22',"Leer las síntesis completas de los acuerdos 8 (10/03/2025), 9 (14/04/2025), 10 (23/09/2025) y 11 (11/12/2025) para saber si está turnado, a qué ponencia y si se concedió el acceso electrónico. Con el Licenciado, valorar una promoción que pida se dicte sentencia (art. 183 Ley de Amparo: 90 días para el proyecto). Consultar las listas de sesión del Colegiado en el portal del PJF.","Próximo paso","10/12/2026","Análisis del agente")
put('I22',"SISE D.A. 229/2024 (captura de Emi del 10/12/2026) y Boletín TFJA del 1173/22-12-01-7; antes Concentrado 19013131d8dd y CLSR","Fuente","10/12/2026")
base=f.max_row
row=["16","PREFERENCIA EN DEPORTES","SISE · D.A. 229/2024","11 acuerdos del 04/07/2024 al 11/12/2025 (ver Último movimiento). Listado de resoluciones: «No existen sentencias asociadas para este expediente». Sin acuerdos en 2026.","Captura del SISE de Emi, 10/12/2026",datetime.datetime(2025,12,11),None]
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
