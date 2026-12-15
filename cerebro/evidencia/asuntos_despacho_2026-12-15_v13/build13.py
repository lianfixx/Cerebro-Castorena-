# Libro único, versión del 15/12/2026 (segunda del día): auditoría contra fuentes oficiales.
# Aplica lo confirmado en el SISE del PJF y en el Boletín Jurisdiccional del TFJA (consultas del 15/12/2026).
# Uso: python3 build13.py <libro vigente> <libro nuevo> <bitacora.json>
import openpyxl, copy, sys, json, datetime
from openpyxl.styles import PatternFill

src, dst, out = sys.argv[1:4]
wb = openpyxl.load_workbook(src)
ws = wb['Concentrado']; f = wb['Concentrado · Fuentes']; b = wb['Bitácora']; r = wb['Resumen']

CAP = "15/12/2026"
ANA = "Análisis del agente"
SISE_N = "Documento leído (datos generales y lista de acuerdos del SISE, consulta directa)"
BOL_N = "Documento leído (Boletín Jurisdiccional, síntesis publicadas)"
SISE = "SISE del PJF, consulta del 15/12/2026"
BOL = "Boletín Jurisdiccional del TFJA, consulta del 15/12/2026"
SHADE = PatternFill(fill_type='solid', fgColor='00F2F2F2')

cambios = []
def put(sheet, ref, new, fam, ident, campo, fecha, fuente, nivel, nota=None):
    old = sheet[ref].value
    assert old != new, ref
    cambios.append([CAP, fam, ident, campo, old, new, fecha, fuente, nivel, nota])
    sheet[ref].value = new
CAMPO = {'B': "Expediente", 'C': "Partes", 'D': "Órgano / Sede", 'E': "Estado", 'F': "Último movimiento y fecha",
         'G': "Próximo paso", 'H': "Pendiente", 'I': "Fuente"}
def fila(ident):
    return next(c.row for c in ws['A'] if c.value == ident)
def shade(row):
    for col in range(1, 25):
        ws.cell(row, col).fill = copy.copy(SHADE)
def A(ident, col, new, fecha, fuente, nivel, nota=None):
    row = fila(ident)
    put(ws, f'{col}{row}', new, "concentrado", ident, CAMPO[col], fecha, fuente, nivel, nota)
    shade(row)
def old(ident, col):
    return ws[f'{col}{fila(ident)}'].value
def addh(ident, texto, fecha, fuente, nivel, nota=None):
    o = old(ident, 'H')
    A(ident, 'H', (o + "\n" if o else "") + texto, fecha, fuente, nivel, nota)
def srcI(ident, pref):
    A(ident, 'I', pref + "; antes " + old(ident, 'I'), CAP, pref, ANA)

# ---------- ID 2 · D.A. 506/2026 (19.º TCC) ----------
S = SISE + " (D.A. 506/2026, 19.º TCC Administrativo del Primer Circuito)"
A(2, 'E', "Turnado a ponencia el 30/10/2026: Ponencia 1, magistrado José Sebastián Gómez Sámano. En espera de listado para sesión.",
  "30/10/2026", S, SISE_N, "Antes: «Turno anunciado; realización y ponencia por confirmar».")
A(2, 'F', "30/10/2026 (publicado 03/11/2026) · 19.º Colegiado: turna el asunto a la Ponencia 1 (José Sebastián Gómez Sámano) y agrega el oficio "
          "de la Subadministradora Desconcentrada Jurídica de México «2», que representa a las autoridades. Admitido el 25/09/2026; acto "
          "reclamado: sentencia del 15/06/2026 de la Décima Sala, que reconoce la validez. Antes: 28/10/2026 y 29/09/2026, visitas.",
  "30/10/2026", S, SISE_N)
A(2, 'G', "Esperar el listado para sesión del 19.º Colegiado y revisar el SISE cada semana o dos. Falta saber qué secretario lleva el proyecto: "
          "el SISE no lo muestra; preguntarlo en la Ponencia 1 si hace falta.", CAP, S, ANA)
addh(2, "Turno confirmado en el SISE el 15/12/2026 (Ponencia 1, 30/10/2026). Sin nombre de secretario en el SISE.", CAP, S, SISE_N)
srcI(2, "SISE (consulta del 15/12/2026)")

# ---------- ID 3 · D.A. 156/2026 ----------
S = SISE + " (D.A. 156/2026, 24.º TCC Administrativo del Primer Circuito)"
A(3, 'F', "15/10/2026 (publicado 16/10/2026) · 24.º Colegiado: recibe lo resuelto por la SCJN en el ADR 6989/2026 (desechado) y ordena archivar "
          "(«ARCHÍVESE. DESTRUCCIÓN»). Antes: " + old(3, 'F'), "15/10/2026", S, SISE_N)

# ---------- ID 4 · 12808/2025 ----------
S = SISE + " (12808/2025, Juzgado 3.º de Distrito en Materia Civil)"
A(4, 'E', "Juicio en trámite contra Sofimex, Institución de Garantías (demandada), sin sentencia. Admitido el 09/10/2025. El 09/12/2026 la "
          "actora pidió dejar de llamar a juicio a la fiada y seguir con el procedimiento.", "09/12/2026", S, SISE_N)
A(4, 'F', "09/12/2026 (publicado 10/12/2026) · el apoderado de la actora pide que se deje de llamar a juicio a la fiada y se continúe con el "
          "procedimiento. Antes: 04/12/2026 (publicado 07/12), Sofimex desahoga el requerimiento del 24/11/2026; 24/11/2026 (publicado 25/11), "
          "escrito del autorizado de la actora; 01/10/2026 (publicado 02/10), la CFE informa lo que encontró en la búsqueda ordenada el 21/08/2026.",
  "09/12/2026", S, SISE_N)
A(4, 'G', "Leer en el expediente electrónico el acuerdo del 09/12/2026 (qué resolvió el juzgado sobre la fiada) y el requerimiento del "
          "24/11/2026. Revisar el SISE cada semana o dos.", CAP, S, ANA)
addh(4, "SISE del 15/12/2026: 22 acuerdos, sin sentencia. Qué parte es nuestro cliente no consta en la síntesis.", CAP, S, SISE_N)
srcI(4, "SISE (consulta del 15/12/2026)")

# ---------- ID 7 · 13691/2025 ----------
S = SISE + " (13691/2025, Juzgado 4.º de Distrito en Materia Civil)"
A(7, 'E', "Juicio en trámite, sin sentencia, en etapa de pruebas. Admitido el 05/12/2025. El 10/11/2026 se desahogó la confesional.",
  "14/12/2026", S, SISE_N, "Antes: «Admisión referida en CLSR; etapa actual por consultar».")
A(7, 'F', "14/12/2026 (publicado 15/12/2026) · se tiene al apoderado de la demandada desahogando la vista del auto del 24/11/2026. Antes: "
          "24/11/2026 (publicado 25/11), la demandada desahoga la vista del 10/11; 11/11/2026 (publicado 12/11), la actora objeta documentos de la "
          "demandada; 10/11/2026 (publicado 11/11), audiencia de desahogo de la confesional.", "14/12/2026", S, SISE_N)
A(7, 'G', "Lo lleva Jane, del equipo Leyva: pasarle estas novedades si las pide. Revisar el SISE cada semana o dos; el siguiente paso del juzgado "
          "no consta en la síntesis.", CAP, S, ANA)
addh(7, "SISE del 15/12/2026: la admisión es del 05/12/2025 (CLSR decía «8 de diciembre», sin año).", CAP, S, SISE_N)
srcI(7, "SISE (consulta del 15/12/2026)")

# ---------- ID 8 · 5855/2025 y toca 536/2026 ----------
S = SISE + " (5855/2025, Juzgado 6.º de Distrito en Materia Civil)"
A(8, 'D', "Origen: Juzgado 6.º de Distrito en Materia Civil, CDMX · Apelación: Segundo Tribunal Colegiado de Apelación en Materias Civil, "
          "Administrativa y Especializado en Competencia Económica, Radiodifusión y Telecomunicaciones del Primer Circuito, toca 536/2026 · "
          "Sede: San Lazaro Civil / Apelacion Revolucion 366", "15/07/2026", S, SISE_N, "El SISE confirma la radicación del toca 536/2026.")
A(8, 'E', "Sentencia del 30/01/2026: absolutoria (la actora no probó su acción y se absolvió a la demandada). La actora promovió incidente de "
          "nulidad de la notificación de la sentencia; la interlocutoria del 11/05/2026 lo declaró infundado. La actora apeló (tramitación "
          "inmediata, efecto devolutivo) y el Colegiado de Apelación lo tramita en el toca 536/2026.", "15/07/2026", S, SISE_N,
  "Antes: «Desahogo de pruebas referido; confirmar audiencia y toca».")
A(8, 'F', "15/07/2026 (publicado 03/08/2026) · el Juzgado recibe el oficio del Colegiado de Apelación que, por proveído del 13/07/2026 en el "
          "toca 536/2026, acusa recibo del expediente original. Antes: 06/07/2026, oficios del Colegiado; 22/05/2026 (publicado 25/05), se admite "
          "la apelación de la actora contra la interlocutoria del 11/05/2026; 11/05/2026 (publicado 12/05), interlocutoria del incidente; "
          "30/01/2026 (publicado 03/02), sentencia; 18/11/2025, confesional a cargo de la actora.", "15/07/2026", S, SISE_N)
A(8, 'G', "Lo lleva Jane, del equipo Leyva. Consultar el toca 536/2026 (no se pudo abrir el 15/12/2026) para saber si ya se resolvió la "
          "apelación y qué efecto tiene en la notificación de la sentencia. La confesional del «18 de noviembre» que traía la base fue en 2025; "
          "ya no está pendiente.", CAP, S, ANA)
addh(8, "Qué parte es nuestro cliente no consta en la síntesis del SISE.", CAP, S, SISE_N)
srcI(8, "SISE (consulta del 15/12/2026)")

# ---------- ID 9 · 1189/2026 ----------
S = SISE + " (1189/2026, Juzgado 2.º de Distrito en Materia Administrativa)"
e = old(9, 'E')
f1 = "Audiencia constitucional no celebrada el 13/11/2026 (no hay acuerdo de esa fecha)."
f2 = "revisión interpuesta el 05/08/2026."
assert f1 in e and f2 in e
A(9, 'E', e.replace(f1, "El SISE anota el 13/11/2026 como fecha de celebración de la audiencia constitucional, pero no hay acuerdo de esa fecha "
                        "ni sentencia; por confirmar con el juzgado auxiliar.").replace(f2, "revisión interpuesta el 04/08/2026 (fecha del SISE)."),
  CAP, S, SISE_N)
addh(9, "SISE del 15/12/2026: interposición de la revisión contra la suspensión definitiva, 04/08/2026 (antes se anotó 05/08/2026). "
        "El último acuerdo sigue siendo el del 08/12/2026.", CAP, S, SISE_N)
srcI(9, "SISE (consulta del 15/12/2026)")

# ---------- ID 10 · D.A. 564/2026 (21.º TCC) ----------
S = SISE + " (D.A. 564/2026, 21.º TCC Administrativo del Primer Circuito)"
A(10, 'D', old(10, 'D').replace("Origen: Quinta Sala Ordinaria, TJACDMX, Ponencia 13 ·",
                                "Origen: Quinta Sala Ordinaria, TJACDMX, Ponencia 13; apelación R.A.J. 33808/2026 en el Pleno Jurisdiccional del TJACDMX ·"),
  CAP, S, SISE_N)
A(10, 'E', "Resuelto: el 21.º Colegiado negó el amparo («No ampara») en la sesión del 14/12/2026, por unanimidad. Ponente: Benjamín Ciprián "
           "Hernández (Ponencia 3).", "14/12/2026", S, SISE_N)
A(10, 'F', "14/12/2026 · sesión del 21.º Colegiado: proyecto aprobado por unanimidad, sentido «No ampara» (listado el 07/12/2026). Acto "
           "reclamado: sentencia del 08/07/2026 del Pleno Jurisdiccional del TJACDMX en el R.A.J. 33808/2026, que confirmó la resolución "
           "impugnada (devolución de pago de impuesto). Antes: 25/11/2026 (publicado 26/11), turno a la Ponencia 3; 17/11/2026 (publicado "
           "18/11), alegatos de la tercero interesada.", "14/12/2026", S, SISE_N)
A(10, 'G', "Informar al Licenciado que se negó el amparo. Esperar el engrose y la notificación de la sentencia y descargarla del expediente "
           "electrónico cuando se publique. Cualquier otra vía la decide el Licenciado.", CAP, S, ANA)
addh(10, "SISE del 15/12/2026: el 25/11/2026 se turnó a la Ponencia 3, del magistrado Benjamín Ciprián Hernández, que es el ponente. La nota del 10/12/2026 decía «al magistrado presidente»; si él preside el Colegiado no consta.", CAP, S, SISE_N)
srcI(10, "SISE (consulta del 15/12/2026)")

# ---------- ID 12 · 131/2025 ----------
S = SISE + " (131/2025, Juzgado 17.º de Distrito en Materia Administrativa)"
A(12, 'F', "11/12/2026 (publicado 14/12/2026) · el Juzgado 17.º agrega el documento del Subdirector Divisional de Administración Tributaria en "
           "San Antonio con manifestaciones sobre los cálculos de la ejecutoria. Antes: 10/12/2026 (publicado 11/12), lo mismo de la Subdirección "
           "en San Jerónimo; 25/11/2026 (publicado 26/11), recibe el testimonio de la ejecutoria y requiere el cumplimiento.",
  "11/12/2026", S, SISE_N)
A(12, 'G', "Descargar la ejecutoria (el último considerando fija los efectos y el monto) y los dos documentos de las autoridades del 10 y "
           "11/12/2026; cotejar sus cálculos con la ejecutoria y estar al pendiente de la vista.", CAP, S, ANA)
srcI(12, "SISE (consulta del 15/12/2026)")

# ---------- ID 18 · 325/24-11-01-2 ----------
B18 = BOL + " (325/24-11-01-2) y " + SISE + " (D.A. 397/2024, 3.er TCC Administrativo del Segundo Circuito)"
A(18, 'B', "325/24-11-01-2 · D.A. 397/2024 (concluido) · revisión 122/2024 de la autoridad (desechada)", CAP, B18, BOL_N)
A(18, 'E', "Concluido. Sentencia del 15/05/2025, dictada tras la ejecutoria del D.A. 397/2024: nulidad lisa y llana y devolución de $15,760.00 "
           "actualizada. Quedó firme (nadie la impugnó) y la Sala tuvo por cumplida la sentencia (publicación del 13/02/2026).",
  "13/02/2026 (publicación)", B18, BOL_N, "Antes: «Antecedente de ejecutoria y devolución; estado posterior por verificar».")
A(18, 'F', "13/02/2026 (publicación en el Boletín del TFJA) · se tiene por cumplida la sentencia definitiva. Antes: 01/09 y 09/09/2025, acuerdos "
           "sobre el cumplimiento; 06/08/2025 (publicación), la sentencia del 15/05/2025 queda firme; 21/05/2025 (publicación), sentencia; "
           "13/05/2025 (publicación), se reciben los autos y la ejecutoria del 03/04/2025 del D.A. 397/2024; 28/08/2024 (publicación), se "
           "desecha la revisión 122/2024 de la autoridad (auto del 12/08/2024).", "13/02/2026 (publicación)", B18, BOL_N)
A(18, 'G', "Informar al Licenciado que el juicio concluyó y la sentencia está cumplida. Confirmar con él si ya se recibió la devolución y, si es "
           "así, pasar el expediente a archivo. Separado del embargo INFONAVIT, ID 34.", CAP, B18, ANA)
addh(18, "Respuesta a la pregunta del 11/11: el D.A. 397/2024 lo resolvió el 3.er TCC Administrativo del Segundo Circuito (ponente David Cortés "
         "Martínez); se archivó el 12/09/2025. La demandada es la Delegada de Fiscalización de Ecatepec (Secretaría de Finanzas del Estado de "
         "México). Si esos son «los de Altavista» no consta.", CAP, B18, SISE_N)
srcI(18, "Boletín Jurisdiccional del TFJA y SISE (consulta del 15/12/2026)")

# ---------- ID 24 (con el 25 unido) ----------
S = SISE + " (D.F. 91/2024 y R.F. 115/2026, 1.er TCC Administrativo del Sexto Circuito)"
A(24, 'D', "Origen: Tercera Sala Regional en Puebla y Auxiliar, TFJA · Seguimiento: D.F. 91/2024 (concluido) y R.F. 115/2026, ambos en el "
           "1.er TCC Administrativo del Sexto Circuito · Sede: Puebla TFJA 84 / Puebla Colegiados 82", CAP, S, SISE_N)
A(24, 'E', "Nulidad lisa y llana dictada el 12/05/2026 en cumplimiento de la ejecutoria del 11/03/2026 del D.F. 91/2024, que amparó al actor; "
           "publicada el 26/05/2026. El Colegiado tuvo por cumplida la ejecutoria el 17/06/2026 y archivó el amparo el 10/08/2026. Las "
           "autoridades interpusieron revisión fiscal contra esa sentencia: R.F. 115/2026, admitida el 02/10/2026 y turnada el 14/12/2026 a la "
           "Ponencia 2 (Alondra Álvarez Amaral).", "14/12/2026", S, SISE_N)
A(24, 'F', "14/12/2026 (publicado 15/12/2026) · R.F. 115/2026: turno a la Ponencia 2 y acuerdo que da cuenta del oficio SEADS/2444/2026 sobre "
           "readscripción temporal. Antes: 16/10/2026 (publicación en el Boletín del TFJA), admisión de la R.F. 115/2026 del 02/10/2026; "
           "10/08/2026 (publicado 11/08), se archiva el D.F. 91/2024 porque nadie recurrió el auto que tuvo por cumplida la ejecutoria; "
           "17/06/2026 (publicado 18/06), se tiene por cumplida la ejecutoria; 26/05/2026 (publicación), sentencia de cumplimiento; 08/05/2026 "
           "(publicación), oficio 3438/2026 con la ejecutoria del 11/03/2026; 26/03/2024 (publicación), demanda de amparo contra la sentencia del "
           "13/02/2024, que había declarado la nulidad del oficio SPF-PF-DAFL-(64)-2405/2022 (crédito fiscal de $736,323.17 y reparto de "
           "utilidades de $168,176.80, cifras de la síntesis).", "14/12/2026", S, SISE_N)
A(24, 'G', "Esperar el listado para sesión de la R.F. 115/2026 y revisar el SISE cada semana o dos. Leer la sentencia de cumplimiento del "
           "12/05/2026 para conocer sus efectos.", CAP, S, ANA, "El SISE ya confirma que la ejecutoria se tuvo por cumplida.")
srcI(24, "SISE (consulta del 15/12/2026)")
A(25, 'F', "10/08/2026 (publicado 11/08/2026) · el D.F. 91/2024 se archiva; el 17/06/2026 se había tenido por cumplida la ejecutoria (el "
           "seguimiento está en el ID 24). Antes: " + old(25, 'F'), "10/08/2026", S, SISE_N)

# ---------- ID 26 · 340/25-50-20-2 ----------
B26 = BOL + " (340/25-50-20-2)"
A(26, 'C', "COMERCIALIZADORA GADOL, S.A. DE C.V. (actora) vs. Administración Desconcentrada de Recaudación de Yucatán «1» (demandada, según el "
           "Boletín)", CAP, B26, BOL_N)
A(26, 'E', "Concluido en contra y firme. Sentencia publicada el 13/03/2026: no se sobresee, la actora no probó su acción y se reconoce la "
           "validez del mandamiento de ejecución (oficio 400-70-00-03-01-2024-PAE-1508, del 31/07/2024); el crédito (oficio "
           "500-36-07-04-03-2023-950, del 17/01/2023) no prescribió. Causó ejecutoria (publicación del 29/05/2026).",
  "29/05/2026 (publicación)", B26, BOL_N, "Antes: «Desistimiento y pagos en parcialidades por verificar».")
A(26, 'F', "29/05/2026 (publicación en el Boletín del TFJA) · la sentencia queda firme y causa ejecutoria. Antes: 13/03/2026 (publicación), "
           "sentencia que reconoce la validez del mandamiento de ejecución.", "29/05/2026 (publicación)", B26, BOL_N)
A(26, 'G', "Informar al Licenciado que el juicio terminó en contra y está firme. Preguntarle qué pasó con el desistimiento y el pago en "
           "parcialidades que mencionaba CLSR (el Boletín no los registra) y si el crédito se está pagando. Después, archivar.", CAP, B26, ANA)
addh(26, "Consulta del Boletín del 15/12/2026: no aparece ningún desistimiento.", CAP, B26, BOL_N)
srcI(26, "Boletín Jurisdiccional del TFJA (consulta del 15/12/2026)")

# ---------- ID 29 · D.A. 228/2026 (16.º TCC) ----------
S = SISE + " (D.A. 228/2026 y R.F. 178/2026, 16.º TCC Administrativo del Primer Circuito)"
A(29, 'D', "Origen: Quinta Sala Regional en CDMX, TFJA · Seguimiento: 16.º TCC Administrativo, Primer Circuito, Ponencia 3 · Sede: "
           "Colegiados 2321 / TFJA Insurgentes 881 (apoyo)", CAP, S, SISE_N)
A(29, 'E', "Amparo directo admitido el 24/04/2026 y turnado el 27/05/2026 a la Ponencia 3 (Inés Xóchitl Arias Blanco); en espera de listado.",
  "27/05/2026", S, SISE_N, "Antes: «Seguimiento en 16.º Colegiado según visita; cotejar radicación».")
A(29, 'F', "Último acuerdo en el SISE: 12/05/2026 (publicado 13/05/2026); turno a la Ponencia 3 el 27/05/2026. Acto reclamado: sentencia del "
           "31/10/2025 de la Quinta Sala Regional en el 17945/18-17-05-6 (créditos fiscales). Antes: 28/10/2026, visita.", "27/05/2026", S, SISE_N)
A(29, 'G', "Esperar el listado para sesión y revisar el SISE cada semana o dos. La R.F. 178/2026 (ID 30) viene del mismo juicio y está en la "
           "misma ponencia: seguirlos juntos.", CAP, S, ANA)
A(29, 'H', "El 15/12/2026 el SISE confirmó que la R.F. 178/2026 (ID 30) es del mismo juicio de origen, 17945/18-17-05-6. La negativa ficta / "
           "predial (ID 33) es otro asunto.", CAP, S, SISE_N)
srcI(29, "SISE (consulta del 15/12/2026)")

# ---------- ID 30 · R.F. 178/2026 ----------
A(30, 'B', "17945/18-17-05-6 (el mismo juicio del ID 29) · R.F. 178/2026", CAP, S, SISE_N)
A(30, 'C', "Recurrente: la autoridad demandada · Opositor: el actor del 17945/18-17-05-6, que en el ID 29 es GUILLERMO ALBERTO CASTORENA "
           "ARELLANO (el SISE muestra el nombre truncado, «… Arellano»)", CAP, S, SISE_N)
A(30, 'D', "Origen: Quinta Sala Regional en CDMX, TFJA · Seguimiento: 16.º TCC Administrativo, Primer Circuito, Ponencia 3 · Sede: "
           "Colegiados 2321 / TFJA Insurgentes 881 (apoyo)", CAP, S, SISE_N)
A(30, 'E', "Revisión fiscal de la autoridad contra la sentencia del 31/10/2025 (créditos fiscales), admitida el 24/04/2026 y turnada el "
           "27/05/2026 a la Ponencia 3 (Inés Xóchitl Arias Blanco), la misma del D.A. 228/2026 (ID 29).", "27/05/2026", S, SISE_N)
A(30, 'F', "24/04/2026 (publicado 27/04/2026) · se admite la revisión fiscal y se tiene como opositor a «… Arellano». Turno a ponencia: "
           "27/05/2026. No hay acuerdos posteriores en el SISE.", "24/04/2026", S, SISE_N)
A(30, 'G', "Esperar el listado y revisar el SISE junto con el D.A. 228/2026 (ID 29).", CAP, S, ANA)
A(30, 'H', "El 15/12/2026 el SISE confirmó el juicio de origen, el Colegiado y la ponencia. La nota anterior pedía no asignarlo a Castorena "
           "Arellano sin constancia; el número de origen ya lo liga al ID 29.", CAP, S, SISE_N)
srcI(30, "SISE (consulta del 15/12/2026)")

# ---------- Encabezados ----------
put(ws, 'A6', "Columnas comunes (actualizadas al 15/12/2026)", "concentrado", "—", "Encabezado", CAP, "Esta misma hoja", ANA)

# ---------- Fuentes ----------
SISE_URL = '=HYPERLINK("https://www.dgej.cjf.gob.mx/siseinternet/","Abrir fuente")'
BOL_URL = '=HYPERLINK("https://www.tfja.gob.mx/boletin/jurisdiccional/","Abrir fuente")'
D = datetime.datetime
nuevas = [
    ["2", "GEA PROCESS ENGINEERING", "SISE", "D.A. 506/2026 (19.º TCC): turno 30/10/2026 a la Ponencia 1; oficio de la Subadministradora Desconcentrada Jurídica de México «2».", D(2026, 10, 30), SISE_URL],
    ["3", "GUILLERMO CASTORENA ÁLVAREZ", "SISE", "D.A. 156/2026: acuerdo del 15/10/2026, ADR 6989/2026 desechado; archivo.", D(2026, 10, 15), SISE_URL],
    ["4", "THE REAL WINGS", "SISE", "12808/2025: acuerdos del 24/11, 04/12 y 09/12/2026; sin sentencia.", D(2026, 12, 9), SISE_URL],
    ["7", "PLAYAHOTELOPS", "SISE", "13691/2025: admisión 05/12/2025; confesional 10/11/2026; último acuerdo 14/12/2026.", D(2026, 12, 14), SISE_URL],
    ["8", "PLAYAHOTELOPS", "SISE", "5855/2025: sentencia absolutoria 30/01/2026; interlocutoria 11/05/2026; apelación, toca 536/2026 (13/07/2026).", D(2026, 7, 15), SISE_URL],
    ["9", "LUIS FELIPE DE LA VEGA KEEVER Y GEORGINA KEEVER AVENDAÑO", "SISE", "1189/2026: último acuerdo 08/12/2026; revisión contra la suspensión definitiva interpuesta el 04/08/2026.", D(2026, 12, 8), SISE_URL],
    ["10", "JUAN ALAMILLO AYALA", "SISE", "D.A. 564/2026 (21.º TCC): sesión 14/12/2026, unanimidad, «No ampara»; ponente Benjamín Ciprián Hernández.", D(2026, 12, 14), SISE_URL],
    ["12", "ALEJANDRA ROMO CÓRDOBA", "SISE", "131/2025: manifestaciones de las autoridades sobre los cálculos, acuerdos del 10 y 11/12/2026.", D(2026, 12, 11), SISE_URL],
    ["18", "INOVACIONES DEPORTIVAS VLG, S.A. DE C.V.", "Boletín TFJA", "325/24-11-01-2: sentencia del 15/05/2025 (nulidad lisa y llana, devolución de $15,760.00), firme; cumplida (publicación del 13/02/2026).", D(2026, 2, 13), BOL_URL],
    ["18", "INOVACIONES DEPORTIVAS VLG, S.A. DE C.V.", "SISE", "D.A. 397/2024 (3.er TCC Administrativo del Segundo Circuito): ejecutoria del 03/04/2025; archivo 12/09/2025.", D(2025, 9, 12), SISE_URL],
    ["24", "SERGIO REYNOSO", "SISE", "R.F. 115/2026: turno 14/12/2026 a la Ponencia 2. D.F. 91/2024: ejecutoria cumplida 17/06/2026; archivo 10/08/2026.", D(2026, 12, 14), SISE_URL],
    ["26", "COMERCIALIZADORA GADOL, S.A. DE C.V.", "Boletín TFJA", "340/25-50-20-2: sentencia publicada el 13/03/2026 (validez); firme, publicación del 29/05/2026.", D(2026, 5, 29), BOL_URL],
    ["29", "GUILLERMO ALBERTO CASTORENA ARELLANO — ISR", "SISE", "D.A. 228/2026 (16.º TCC): admisión 24/04/2026; turno 27/05/2026 a la Ponencia 3; origen 17945/18-17-05-6.", D(2026, 5, 27), SISE_URL],
    ["30", "GUILLERMO ALBERTO CASTORENA ARELLANO — ISR", "SISE", "R.F. 178/2026 (16.º TCC): admisión 24/04/2026; turno 27/05/2026 a la Ponencia 3; origen 17945/18-17-05-6.", D(2026, 5, 27), SISE_URL],
]
base = f.max_row
for k, (i, cli, tipo, cont, fecha, url) in enumerate(nuevas, 1):
    ref = ("Consulta del SISE por Claude, 15/12/2026" if tipo == "SISE" else "Consulta del Boletín por Claude, 15/12/2026")
    for j, val in enumerate([i, cli, tipo, cont, ref, fecha, url], 1):
        c = f.cell(base + k, j); c._style = copy.copy(f.cell(base, j)._style); c.value = val
    if f.row_dimensions[base].height:
        f.row_dimensions[base + k].height = f.row_dimensions[base].height

# ---------- Resumen ----------
resumen = {
    'A2': "Estado al 15/12/2026 (respuestas de Emi del 15/12 y consulta del SISE y del Boletín del TFJA del mismo día: el ID 10 se resolvió el "
          "14/12/2026 sin amparar; los ID 18 y 26 están concluidos; ver Bitácora). Un solo libro para las cinco tablas del despacho que no son "
          "INDEP ni TFCA. INDEP y Expedientes TFCA siguen en sus propios libros.",
    'A37': "• Concentrado ID 12: descargar la ejecutoria (efectos y monto) y cotejar los cálculos que presentaron las autoridades el 10 y 11/12/2026.",
    'A38': "• Concentrado ID 24 a 35: se da seguimiento a todos (decisión del 14/12/2026). El ID 25 se unió al ID 24 el 15/12/2026 y queda como "
           "referencia; en el ID 24 sigue la R.F. 115/2026 de las autoridades, turnada el 14/12/2026.",
}
res_cambios = []
for ref, new in resumen.items():
    assert r[ref].value != new, ref
    res_cambios.append([ref, r[ref].value, new]); r[ref].value = new

# ---------- Bitácora ----------
last = b.max_row
for k, rw in enumerate(cambios, 1):
    for j, val in enumerate(rw, 1):
        c = b.cell(last + k, j); c._style = copy.copy(b.cell(last, j)._style)
        c.value = None if val is None else (str(val) if j == 3 else val)
    if b.row_dimensions[last].height:
        b.row_dimensions[last + k].height = b.row_dimensions[last].height
nl = last + len(cambios)
form = 0
for rr in r.iter_rows():
    for c in rr:
        if isinstance(c.value, str) and f'$B${last}' in c.value:
            c.value = (c.value.replace(f'$B${last}', f'$B${nl}').replace(f'$C${last}', f'$C${nl}')); form += 1

wb.save(dst)
json.dump({"cambios": cambios, "resumen": res_cambios, "fuentes_nuevas": [[str(x) for x in n] for n in nuevas]},
          open(out, 'w'), ensure_ascii=False, indent=2, default=str)
print(len(cambios), "cambios; Bitácora hasta fila", nl, "; fórmulas Resumen:", form, "; Fuentes hasta fila", base + len(nuevas))
