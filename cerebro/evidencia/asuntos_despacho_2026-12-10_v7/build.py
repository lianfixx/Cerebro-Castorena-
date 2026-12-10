"""10/12/2026 14:00: ID 16 (Preferencia en Deportes), Boletín Jurisdiccional TFJA. ID 15: sin resultados. Agente: Claude Code."""
import openpyxl, copy, sys, json, datetime
src,dst,out=sys.argv[1:4]
wb=openpyxl.load_workbook(src); ws=wb['Concentrado']; f=wb['Concentrado · Fuentes']; b=wb['Bitácora']; r=wb['Resumen']
FU="Boletín Jurisdiccional del TFJA consultado por Claude el 10/12/2026 por 1173/22-12-01-7 (primeros 40,000 de 118,255 caracteres; texto en evidencia/asuntos_despacho_2026-12-10_v7/)."
NIV="Documento leído (Boletín Jurisdiccional, síntesis publicadas)"
cambios=[]
def put(ref,new,campo,fecha,id_=16,niv=NIV,fu=FU):
    cambios.append(["10/12/2026","concentrado",id_,campo,ws[ref].value,new,fecha,fu,niv,None]); ws[ref].value=new
put('D22',"Origen: Primera Sala Regional de Oriente, TFJA (Puebla); magistrada Erika Elizabeth Ramm González, secretaria Saraí Villanueva Méndez · Seguimiento: 3.º TCC Administrativo, Sexto Circuito (D.A. 229/2024) · Sede: Puebla Colegiados 82","Órgano / Sede","13/09/2024")
put('E22',"Amparo directo D.A. 229/2024 (3.º TCC Administrativo del Sexto Circuito) contra la sentencia de la Sala, aclarada el 09/07/2024 a petición de la autoridad. Estado actual del amparo por confirmar en el SISE.","Estado","13/09/2024")
put('F22',"Boletín TFJA (última publicación 13/09/2024): la Sala remitió al Colegiado constancias de notificación que éste requería con apercibimiento (julio-septiembre de 2024; el Servicio Postal Mexicano cumplió un requerimiento). Antes: 27/06/2024 se tramita la demanda de amparo y se emplaza a terceros; 02/07/2024 la sentencia ordenó tramitar un incidente cuando quede firme; 09/07/2024 aclaración de la sentencia «de 20 de mayo de 2024» (la instrucción se cerró el 04/06/2024: fecha por verificar). CLSR: amparo admitido el 04/07/2024; acuerdo de 23/09/2025 sobre el turno (magistrada María del Rosario Hernández García).","Último movimiento y fecha","13/09/2024")
put('G22',"Revisar en el SISE el D.A. 229/2024 (Tercer Tribunal Colegiado en Materia Administrativa del Sexto Circuito): último acuerdo, ponencia, si está listado para sesión o si ya hay sentencia. Para las listas de sesión, la página del Colegiado en el portal del PJF. Confirmar la fecha real de la sentencia de la Sala y qué incidente ordenó tramitar.","Próximo paso","10/12/2026","Análisis del agente")
put('I22',"Boletín Jurisdiccional TFJA (consulta del 10/12/2026); antes Concentrado 19013131d8dd, Principal fila 21, y CLSR","Fuente","10/12/2026")
FU15="Boletín Jurisdiccional y Boletín de Juicio en Línea V2 del TFJA consultados por Claude el 10/12/2026 con 17949/24-17-03-4 y 17949/24-17-03-4-OT: sin resultados."
cambios.append(["10/12/2026","concentrado",15,"Último movimiento y fecha",ws['F21'].value,"Sin resultados en el Boletín Jurisdiccional ni en el de Juicio en Línea V2 del TFJA al 10/12/2026 (probado también con «-OT»): el número probablemente está mal capturado. Fuente anterior: 13/10/2026.","10/12/2026",FU15,"Consulta sin resultados",None]); ws['F21'].value=cambios[-1][5]
cambios.append(["10/12/2026","concentrado",15,"Próximo paso",ws['G21'].value,"Conseguir el número correcto (expediente físico, acuse de la demanda, correo, Licenciado o Lic. Antonio). Con él, buscar en el Boletín del TFJA y, si hubo amparo, en el SISE. Si no aparece, preguntar en la Tercera Sala (Torre O) por los juicios de Visión Comercial Deportiva de 2024. Se retira la asociación con revisión 137/2025 y queja 300: corresponde a Julio César. No asignar Colegiado ni número de recurso sin constancia.","10/12/2026",FU15,"Análisis del agente",None]); ws['G21'].value=cambios[-1][5]
base=f.max_row
rows=[["16","PREFERENCIA EN DEPORTES","Boletín TFJA","1173/22-12-01-7, Primera Sala Regional de Oriente. Demandada: Dirección General de Fiscalización de la Secretaría de Finanzas del Gobierno del Estado de México, por conducto del Procurador Fiscal (así publicado); tercero interesado Roberto Rosas Muñoz. 04/06/2024 cierre de instrucción. Sentencia (aclarada como «de 20 de mayo de 2024»). 27/06/2024 trámite de la demanda de amparo directo. 02/07/2024 incidente ordenado en la sentencia, a tramitar cuando quede firme. 09/07/2024 aclaración de sentencia fundada (autoridad). Julio-septiembre de 2024: el 3.º TCC requiere constancias de notificación con apercibimiento; última publicación 13/09/2024.","Consulta del Boletín por Claude, 10/12/2026",datetime.datetime(2024,9,13),'=HYPERLINK("https://www.tfja.gob.mx/boletin/jurisdiccional/","Abrir Boletín")'],
      ["15","VISION COMERCIAL DEPORTIVA","Boletín TFJA · sin resultados","17949/24-17-03-4 y 17949/24-17-03-4-OT: sin resultados en el Boletín Jurisdiccional ni en el de Juicio en Línea V2 al 10/12/2026.","Consulta del Boletín por Claude, 10/12/2026",datetime.datetime(2026,12,10),None]]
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
        if isinstance(c.value,str) and c.value.startswith('Estado al 10/12/2026'): c.value=c.value.replace('ID 3, 6, 9, 10, 11, 13 y 14','ID 3, 6, 9, 10, 11, 13, 14, 15 y 16',1)
wb.save(dst); json.dump({"cambios":cambios},open(out,'w'),ensure_ascii=False,indent=2,default=str); print(len(cambios),nl)
