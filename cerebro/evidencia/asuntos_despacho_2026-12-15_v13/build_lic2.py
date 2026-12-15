# Excel del Licenciado, segunda versión del 15/12/2026: lo confirmado en el SISE y en el Boletín del TFJA ese día.
# Uso: python3 build_lic2.py <excel vigente> <excel nuevo> <cambios.json>
import openpyxl, sys, json
src, dst, out = sys.argv[1:4]
wb = openpyxl.load_workbook(src); ws = wb['Concentrado']
cam = []
def S(ref, new):
    old = ws[ref].value; assert old != new, ref
    cam.append([ref, old, new]); ws[ref].value = new
def fila(i):
    return next(c.row for c in ws['A'] if str(c.value) == str(i))
def X(i, col, new):
    S(f'{col}{fila(i)}', new)
def K_add(i, txt):
    r = fila(i); S(f'K{r}', ws[f'K{r}'].value + " " + txt)

# ID 2
X(2, 'G', "Sentencia que confirma la validez. Amparo turnado a ponencia")
X(2, 'K', "El D.A. 506/2026 se admitió el 25/09/2026 y el 30/10/2026 (publicado el 03/11) se turnó a la Ponencia 1, del magistrado José "
          "Sebastián Gómez Sámano. En el mismo acuerdo se agregó el oficio de la Subadministradora Desconcentrada Jurídica de México «2», que "
          "representa a las autoridades. Antes se acudió a la Décima Sala el 29/09/2026 y al Colegiado el 28/10/2026.")
X(2, 'L', "Esperar a que se liste para sesión y revisar el SISE cada semana o dos. Si hace falta, preguntar en la Ponencia 1 qué secretario lleva el proyecto.")
X(2, 'M', "30/10/2026")
# ID 3
K_add(3, "El 15/10/2026 (publicado el 16/10) el 24.º Colegiado recibió lo resuelto por la Corte y ordenó archivar el amparo.")
X(3, 'M', "15/10/2026")
# ID 4
X(4, 'G', "En trámite, sin sentencia")
X(4, 'K', "Se admitió el 09/10/2025; la demandada es Sofimex, Institución de Garantías. El 04/12/2026 (publicado el 07/12) Sofimex desahogó el "
          "requerimiento del 24/11/2026. El 09/12/2026 (publicado el 10/12) el apoderado de la actora pidió dejar de llamar a juicio a la fiada y "
          "seguir con el procedimiento.")
X(4, 'L', "Leer el acuerdo del 09/12/2026 y el requerimiento del 24/11/2026 en el expediente electrónico y revisar el SISE cada semana o dos.")
X(4, 'M', "09/12/2026")
# ID 7
X(7, 'G', "En pruebas, sin sentencia")
X(7, 'K', "Se admitió el 05/12/2025. El 10/11/2026 se desahogó la confesional; el 11/11/2026 la actora objetó documentos de la demandada y la "
          "demandada desahogó vistas el 24/11 y el 14/12/2026 (publicado el 15/12).")
X(7, 'L', "Lo lleva Jane, abogado del equipo Leyva. Revisar el SISE cada semana o dos.")
X(7, 'M', "14/12/2026")
# ID 8
X(8, 'G', "Sentencia absolutoria (30/01/2026). Apelación de la actora en trámite")
X(8, 'I', "Segundo Tribunal Colegiado de Apelación en Materias Civil, Administrativa y Especializado en Competencia Económica, Radiodifusión y "
          "Telecomunicaciones del Primer Circuito")
X(8, 'K', "El 30/01/2026 (publicado el 03/02) se dictó sentencia: la actora no probó su acción y se absolvió a la demandada. La actora promovió "
          "incidente de nulidad de la notificación de la sentencia, que se declaró infundado el 11/05/2026. Apeló esa interlocutoria y el "
          "Colegiado de Apelación acusó recibo del expediente en el toca 536/2026 el 13/07/2026. La confesional del 18 de noviembre que "
          "mencionaba la base fue en 2025.")
X(8, 'L', "Consultar el toca 536/2026 para saber si ya se resolvió la apelación. Lo lleva Jane, abogado del equipo Leyva.")
X(8, 'M', "15/07/2026")
# ID 9
r9 = fila(9); k = ws[f'K{r9}'].value
a, b = "el 05/08/2026 se interpuso revisión", "La audiencia del 13/11/2026 no se celebró."
assert a in k and b in k
S(f'K{r9}', k.replace(a, "el 04/08/2026 se interpuso revisión").replace(
    b, "El SISE anota el 13/11/2026 como fecha de la audiencia constitucional, pero no hay acuerdo de ese día ni sentencia."))
# ID 10
X(10, 'G', "Amparo negado («No ampara»), sesión del 14/12/2026")
X(10, 'K', "El D.A. 564/2026 se admitió el 19/10/2026 y el 25/11/2026 se turnó a la Ponencia 3, del magistrado Benjamín Ciprián Hernández. "
           "Se listó el 07/12/2026 y en la sesión del 14/12/2026 se aprobó por unanimidad con sentido «No ampara». Se reclamó la sentencia "
           "del 08/07/2026 del Pleno Jurisdiccional del TJACDMX (R.A.J. 33808/2026), que confirmó la negativa de devolución.")
X(10, 'L', "Informar al Licenciado. Esperar el engrose y la notificación y descargar la sentencia cuando se publique.")
X(10, 'M', "14/12/2026")
# ID 12
K_add(12, "El 10 y el 11/12/2026 las Subdirecciones de Administración Tributaria en San Jerónimo y en San Antonio presentaron manifestaciones "
          "sobre los cálculos de la ejecutoria.")
X(12, 'L', "Descargar la ejecutoria y los dos escritos de las autoridades, cotejar sus cálculos y estar al pendiente de la vista.")
X(12, 'M', "11/12/2026")
# ID 18
X(18, 'G', "Concluido. Sentencia firme y cumplida")
X(18, 'H', "Amparo directo · revisión de la autoridad")
X(18, 'I', "3.er Tribunal Colegiado en Materia Administrativa del Segundo Circuito")
X(18, 'J', "D.A. 397/2024 · revisión 122/2024 (desechada)")
X(18, 'K', "La revisión 122/2024 de la autoridad se desechó (auto del 12/08/2024). Con la ejecutoria del 03/04/2025 del D.A. 397/2024, la Sala "
           "dictó sentencia el 15/05/2025: nulidad lisa y llana y devolución de $15,760.00 actualizada. Nadie la impugnó y quedó firme; la "
           "Sala la tuvo por cumplida (publicación del 13/02/2026). La demandada es la Delegada de Fiscalización de Ecatepec.")
X(18, 'L', "Confirmar si ya se recibió la devolución y archivar.")
X(18, 'M', "13/02/2026")
# ID 24
X(24, 'G', "Nulidad lisa y llana en cumplimiento. Revisión fiscal de la autoridad turnada a ponencia")
X(24, 'K', "Se impugnaron los oficios SPF-CGENyASF-DR-SRF\"1\"-7632/2021 y SPF-PF-DAFL-(64)-2405/2022. La Sala declaró la nulidad el "
           "13/02/2024. Con el amparo D.F. 91/2024 (antes # 25, que se unió a este el 15/12/2026) se dictó sentencia de cumplimiento con "
           "nulidad lisa y llana el 12/05/2026; el Colegiado la tuvo por cumplida el 17/06/2026 y archivó el amparo. La autoridad interpuso "
           "la R.F. 115/2026, admitida el 02/10/2026 y turnada el 14/12/2026 a la Ponencia 2, de la magistrada Alondra Álvarez Amaral.")
X(24, 'L', "Revisar el SISE de la R.F. 115/2026 hasta que se liste y leer la sentencia de cumplimiento para conocer sus efectos.")
X(24, 'M', "14/12/2026")
K_add(25, "El Colegiado tuvo por cumplida la ejecutoria el 17/06/2026 y archivó el amparo el 10/08/2026.")
# ID 26
X(26, 'G', "Concluido en contra. Sentencia firme")
X(26, 'K', "La sentencia, publicada el 13/03/2026, no sobreseyó, declaró que la actora no probó su acción y reconoció la validez del "
           "mandamiento de ejecución del 31/07/2024; también resolvió que el crédito no prescribió. Quedó firme (publicación del 29/05/2026). "
           "La demandada es la Administración Desconcentrada de Recaudación de Yucatán «1». En el Boletín no aparece desistimiento.")
X(26, 'L', "Informar al Licenciado, preguntar por el pago en parcialidades y archivar.")
X(26, 'M', "29/05/2026")
# ID 29
X(29, 'G', "Amparo directo admitido y turnado a ponencia")
X(29, 'I', "16.º Tribunal Colegiado en Materia Administrativa del Primer Circuito")
X(29, 'K', "Se reclama la sentencia del 31/10/2025 de la Quinta Sala (créditos fiscales). El amparo se admitió el 24/04/2026 y se turnó el "
           "27/05/2026 a la Ponencia 3, de la magistrada Inés Xóchitl Arias Blanco. La revisión fiscal R.F. 178/2026 (# 30) es del mismo juicio "
           "y está en la misma ponencia.")
X(29, 'L', "Revisar el SISE hasta que se liste para sesión, junto con la R.F. 178/2026.")
X(29, 'M', "27/05/2026")
# ID 30
X(30, 'B', "GUILLERMO ALBERTO CASTORENA ARELLANO (por el juicio de origen; el SISE muestra «… Arellano»)")
X(30, 'E', "17945/18-17-05-6")
X(30, 'G', "Revisión fiscal de la autoridad admitida y turnada a ponencia")
X(30, 'I', "16.º Tribunal Colegiado en Materia Administrativa del Primer Circuito")
X(30, 'K', "Es la revisión fiscal de la autoridad contra la sentencia del 31/10/2025 del mismo juicio del # 29. Se admitió el 24/04/2026, con "
           "«… Arellano» como opositor (el SISE muestra el nombre incompleto), y se turnó el 27/05/2026 a la Ponencia 3.")
X(30, 'L', "Revisar el SISE junto con el D.A. 228/2026 (# 29).")
X(30, 'M', "24/04/2026")
wb.save(dst); json.dump(cam, open(out, 'w'), ensure_ascii=False, indent=1); print(len(cam), 'celdas')
