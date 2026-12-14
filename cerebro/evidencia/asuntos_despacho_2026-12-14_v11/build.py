# Versión nueva del libro único (14/12/2026): respuestas de Emi a las 18 dudas y decisiones razonadas.
# Uso: python3 build.py <libro vigente> <libro nuevo> <bitacora.json>
import openpyxl, copy, sys, json, datetime
from openpyxl.styles import PatternFill

src, dst, out = sys.argv[1:4]
wb = openpyxl.load_workbook(src)
ws = wb['Concentrado']; vis = wb['Concentrado · Visitas']; f = wb['Concentrado · Fuentes']
b = wb['Bitácora']; r = wb['Resumen']; nl_ = wb['No laborales (TFJA)']; al = wb['Altas por confirmar']

CAP = "14/12/2026"
EMI = "Confirmación de Emi"
ANA = "Análisis del agente"
BOL = "Documento leído (Boletín Jurisdiccional, síntesis publicadas)"
R14 = "Respuestas de Emi del 14/12/2026 a las dudas del 10/12/2026"
FB16 = "Boletín Jurisdiccional del TFJA, búsqueda por número 1173/22-12-01-7, consulta de Claude del 14/12/2026. SISE del D.A. 229/2024 (captura en el Cerebro)."
FB24 = "Boletín Jurisdiccional del TFJA, búsqueda por número 3027/22-12-03-2, consulta de Claude del 14/12/2026."
FS3 = "Acuerdo de la Presidencia de la SCJN del 11/09/2026 en el ADR 6989/2026 (PDF en el Cerebro) y detalle público del asunto en la SCJN, consulta del 14/12/2026."
FF33 = ("Carpeta de Drive «FICTA 2.0» (escaneos y subcarpeta «FICTA 2.0 - Juegos para imprimir», 23/11/2026); sesiones de Claude del "
        "28/10/2026 y del 23/11/2026; documento de Emi del 10/12/2026.")
FIN = ("Matriz_Operativa_v3_INDEP.xlsx (Drive, 08/10/2026) y árbol del Drive de trabajo del 08/12/2026: carpetas «06 - 82702» y "
       "«07 - 82701» dentro de «02 Asuntos Asignados Indep», con kits y carátula del contrato INDEP-084-2026.")
SHADE = PatternFill(fill_type='solid', fgColor='00F2F2F2')

cambios = []
def put(sheet, ref, new, fam, ident, campo, fecha, fuente, nivel, nota=None):
    old = sheet[ref].value
    assert old != new, ref
    cambios.append([CAP, fam, ident, campo, old, new, fecha, fuente, nivel, nota])
    sheet[ref].value = new
def C(ref, new, ident, campo, fecha, fuente, nivel, nota=None):
    put(ws, ref, new, "concentrado", ident, campo, fecha, fuente, nivel, nota)
def shade(row):
    for col in range(1, 25):
        ws.cell(row, col).fill = copy.copy(SHADE)

# ---------- ID 2 (fila 8) ----------
C('F8', "Sin movimiento nuevo en las fuentes revisadas al 09/12/2026. Fuente anterior: 28/10/2026. Antes: 29/09/2026, visita a la "
        "Décima Sala Regional Metropolitana; preguntamos por el turno y nos dijeron que volviéramos en 15 días.",
  2, "Último movimiento y fecha", "29/09/2026", R14 + " (pregunta 10: «2026 y sí»).", EMI,
  "Año de la visita y Sala confirmados por Emi.")
shade(8)
# ---------- ID 3 (fila 9) ----------
C('H9', "Indicaciones del 11/11/2026 (lista de Emi): Revisar en SCJN su admisión con número de registro 6989/2026.\n"
        "El R.A.J. 13302/2025 es la apelación de nuestro cliente: el acuerdo de la SCJN del 11/09/2026 dice que la Sala Superior "
        "«dejó sin materia el diverso recurso interpuesto por el quejoso» y que omitió estudiar «los agravios de su recurso de apelación "
        "RAJ.13302/2025». La sentencia reclamada en el amparo es del 15/12/2025 y el oficio impugnado en el juicio, el "
        "SAF/TCDMX/SAT/AT/SJE/2157/2024 de 29/07/2024. Que el R.A.J. 10705/2025 sea la apelación de la autoridad es inferencia. "
        "Número del juicio de origen en la Primera Sala Ordinaria: No consta.",
  3, "Pendiente", "11/09/2026", FS3, "Documento leído (acuerdo de la SCJN)", "Emi pidió razonarlo (pregunta 9).")
shade(9)
# ---------- ID 5 (fila 11) ----------
old_g = ws['G11'].value
C('G11', "En pausa por indicación de Emi («No seguir por ahorita», confirmada el 14/12/2026). Cuando se retome: " + old_g,
  5, "Próximo paso", "14/12/2026", R14 + " (pregunta 2).", EMI)
C('H11', "Indicaciones del 11/11/2026 (lista de Emi): No seguir por ahorita. Emi lo confirmó el 14/12/2026.\n"
         "No consta: el resultado de la visita del 02/12/2026; acuerdo sobre el avalúo o la suspensión en el Boletín (6 registros al "
         "10/12/2026); la fecha en que se presentó la contestación (el Boletín publica «@fcPromo» en lugar de la fecha); la fecha del "
         "acuerdo; ni con qué carácter se notificó a Juan Alberto García Farias. Número: 11752/26-17-07-9, como lo publica el Boletín "
         "(17 es la región de la Ciudad de México y 07 la Séptima Sala, igual que en los demás juicios del despacho ante el TFJA); la "
         "forma «11752/26-17-9» del documento del 10/12/2026 y del nombre de la carpeta de Drive omite el número de Sala.",
  5, "Pendiente", "14/12/2026", R14 + " (preguntas 1 y 2). Boletín TFJA y estudio del juicio en Drive (Reporte_Estudio_Juicio_Nulidad_11752_26-17-07-9.pdf).",
  ANA, "Emi pidió decidir el número con razones (pregunta 1).")
# ---------- ID 7 (fila 13) ----------
C('C13', "PLAYAHOTELOPS", 7, "Partes", "14/12/2026", R14 + " (pregunta 11).", EMI, "Se escribe junto, como en el ID 8.")
shade(13)
# ---------- ID 9 (fila 15) ----------
C('C15', "LUIS FELIPE DE LA VEGA KEEVER Y GEORGINA KEEVER AVENDAÑO", 9, "Partes", "14/12/2026", R14 + " (pregunta 5: «Ambos»).", EMI,
  "Los dos son quejosos.")
shade(15)
# ---------- ID 13 (fila 19) ----------
C('C19', "GRUPO EDITORIAL FA-C, S.A. DE C.V.", 13, "Partes", "14/12/2026", R14 + " (pregunta 8: «Como en el documento»).", EMI)
shade(19)
# ---------- ID 14 (fila 20) ----------
C('H20', ws['H20'].value + "\nAl 14/12/2026 no se ha presentado ninguna promoción (Emi). El documento «Proyecto Promoción 1143/2024» de "
         "Drive es solo un proyecto.",
  14, "Pendiente", "14/12/2026", R14 + " (pregunta 3).", EMI)
shade(20)
# ---------- ID 16 (fila 22) ----------
C('H22', ws['H22'].value + "\nSentencia de la Sala: 20/05/2024, fecha que solo consta en la aclaración («SE ACLARA LA SENTENCIA DE 20 de "
         "mayo de 2024»). El Boletín publicó la sentencia y el cierre de instrucción el 30/05/2024 y el 04/06/2024; por eso el 04/06/2024 "
         "es fecha de publicación y no contradice la sentencia. La fecha propia del cierre de instrucción no consta. La autoridad pidió "
         "aclaración (oficio recibido el 21/06/2024) y la Sala la declaró fundada (publicada el 09/07 y el 12/07/2024). Demanda de amparo: "
         "el emplazamiento a terceros se publicó el 27/06/2024 y el Colegiado recibió el oficio de remisión 12-1-1-26837/24 por auto del "
         "04/07/2024; la fecha de presentación no consta.\nSentido por confirmar: la tabla del Licenciado anota que la sentencia "
         "confirmó la validez, pero la síntesis del Boletín dice «SE DECLARA LA NULIDAD DE LAS RESOLUCIONES IMPUGNADAS… PARA LOS EFECTOS "
         "SEÑALADOS EN EL CONSIDERANDO SÉPTIMO». Leer la sentencia y la aclaración.",
  16, "Pendiente", "20/05/2024", FB16, BOL, "Emi pidió investigarlo (pregunta 7).")
shade(22)
# ---------- ID 24 (fila 27) ----------
C('C27', "SERGIO REYNOSO (actor) vs. Procurador Fiscal de la Secretaría de Planeación y Finanzas del Gobierno del Estado de Puebla "
         "(demandada, según el Boletín). El Jefe del SAT aparece como parte notificada.",
  24, "Partes", "16/10/2026 (publicación)", FB24, BOL, "Emi pidió decidirlo (pregunta 12). La fuente CLSR decía «VS SERVICIO DE ADMINISTRACIÓN TRIBUTARIA».")
C('E27', "Nulidad lisa y llana dictada en cumplimiento de la ejecutoria del D.F. 91/2024 (ID 25), publicada el 26/05/2026. Las autoridades "
         "interpusieron revisión fiscal, R.F. 115/2026, admitida el 02/10/2026 por el 1.er TCC del Sexto Circuito.",
  24, "Estado", "16/10/2026 (publicación)", FB24, BOL)
C('F27', "16/10/2026 (publicación en el Boletín del TFJA) · R.F. 115/2026 del 1.er TCC del Sexto Circuito, «interpuesto por las autoridades "
         "demandadas», admitido el 02/10/2026 (también publicado el 04/09/2026 su trámite). Antes: 26/05/2026 (publicación), sentencia de "
         "cumplimiento que declara la nulidad lisa y llana; 08/05/2026 (publicación), oficio 3438/2026 con la ejecutoria del 11/03/2026 del "
         "D.F. 91/2024, que ampara al actor; 26/03/2024 (publicación), el actor interpone amparo directo (escrito del 20/03/2024) contra la "
         "sentencia del 13/02/2024; 29/02/2024 y 21/03/2024 (publicaciones), sentencia del 13/02/2024 que declaró la nulidad del oficio "
         "SPF-PF-DAFL-(64)-2405/2022 (crédito fiscal de $736,323.17 y reparto de utilidades de $168,176.80, cifras de la síntesis).",
  24, "Último movimiento y fecha", "16/10/2026 (publicación)", FB24, BOL)
C('G27', "Seguir la R.F. 115/2026 en el SISE del 1.er TCC del Sexto Circuito (turno, listado y sentencia). Leer la sentencia de cumplimiento "
         "para conocer sus efectos. El ID 25 es el amparo de este mismo juicio.",
  24, "Próximo paso", "14/12/2026", FB24, ANA)
C('H27', "La fecha 21/03/2024 que traía esta fila es de publicación; la sentencia es del 13/02/2024. Que el SAT figure como parte notificada "
         "por tratarse de facultades federales coordinadas es análisis, no consta en la síntesis.",
  24, "Pendiente", "14/12/2026", FB24, ANA)
C('I27', "Boletín Jurisdiccional del TFJA (consulta del 14/12/2026); antes Concentrado 19013131d8dd, Principal fila 26",
  24, "Fuente", "14/12/2026", FB24, BOL)
shade(27)
# ---------- ID 25 (fila 28) ----------
C('B28', "3027/22-12-03-2 (ID 24) · D.F. 91/2024", 25, "Expediente", "08/05/2026 (publicación)", FB24, BOL,
  "Vinculado con el ID 24; se conservan los dos ID.")
C('E28', "Amparo concedido: la ejecutoria del 11/03/2026 ampara al actor y la Sala dictó sentencia de cumplimiento (nulidad lisa y llana, "
         "publicada el 26/05/2026). La revisión fiscal de las autoridades se sigue en el ID 24.",
  25, "Estado", "26/05/2026 (publicación)", FB24, BOL)
C('F28', "08/05/2026 (publicación en el Boletín del TFJA) · Oficio 3438/2026 con la ejecutoria del 11/03/2026 «dictada en el amparo directo "
         "D.F.-91/2024… ampara y protege al quejoso». Antes: 26/03/2024 (publicación), el actor interpone la demanda de amparo (escrito del "
         "20/03/2024) contra la sentencia del 13/02/2024.",
  25, "Último movimiento y fecha", "08/05/2026 (publicación)", FB24, BOL)
C('G28', "Confirmar en el SISE del D.F. 91/2024 si el Colegiado tuvo por cumplida la ejecutoria. El seguimiento del juicio está en el ID 24.",
  25, "Próximo paso", "14/12/2026", FB24, ANA)
C('H28', "Vinculado con el ID 24 el 14/12/2026: el Boletín del 3027/22-12-03-2 registra la demanda de amparo contra su sentencia del "
         "13/02/2024 y la ejecutoria del D.F. 91/2024. La nota anterior pedía mantenerlos separados porque la fecha 21/03/2024 no coincidía; "
         "esa fecha era de publicación.",
  25, "Pendiente", "14/12/2026", FB24, ANA)
C('I28', "Boletín Jurisdiccional del TFJA (consulta del 14/12/2026); antes Concentrado 19013131d8dd, Principal fila 27",
  25, "Fuente", "14/12/2026", FB24, BOL)
shade(28)
# ---------- ID 33 (fila 32) ----------
C('G32', "Reunir lo que falta: completar el testimonio de la escritura (páginas 4 y 5 y anexos A3, D, F y G; los juegos para imprimir están "
         "en la carpeta «FICTA 2.0» de Drive), comprobantes de pago del predial, escrito de petición del 26/03/2026 y resolución de la "
         "reclamación. Cotejar la versión final contra los anexos físicos, incluida la identificación (INE o pasaporte) que enumera el "
         "proyecto. Recabar la firma en los seis tantos y presentar en la Oficialía de Partes del TJACDMX (Insurgentes Sur 825). Registrar "
         "acuse, Sala y número solo al presentar. Separado del juicio ISR / D.A. 228/2026.",
  33, "Próximo paso", "14/12/2026", FF33, ANA)
C('H32', "Decidido el 14/12/2026 a petición de Emi: 1) Tantos: seis, que son el original, cuatro traslados y el acuse (documento de Emi del "
         "10/12/2026; las sesiones del 28/10/2026 ya hablaban de «seis tantos»); los «cinco tantos» de la versión anterior de esta fila "
         "eran un error. 2) Autoridades demandadas: las tres del documento de Emi del 10/12/2026, que es la fuente más reciente; una sesión "
         "del 28/10/2026 hablaba de dos. La versión final de la demanda no se localizó en Drive para cotejarlo. 3) La carpeta «FICTA 2.0» "
         "corresponde a este asunto (análisis): contiene el testimonio de la escritura 163006, en el que el actor aparece como comprador, "
         "es decir, las escrituras del inmueble que faltaban; ningún documento de la carpeta menciona la demanda. 4) Fecha prevista de "
         "presentación: no consta.",
  33, "Pendiente", "14/12/2026", FF33, ANA, "Emi pidió decidirlo (pregunta 4).")
shade(32)

# ---------- ID 35 nuevo (fila 34), desde Altas A1 ----------
for col in range(1, 25):
    c = ws.cell(34, col); c._style = copy.copy(ws.cell(33, col)._style)
if ws.row_dimensions[33].height: ws.row_dimensions[34].height = ws.row_dimensions[33].height
nuevo35 = {
    'A': 35, 'B': "0134-2024-02-C-09-12-01-02-L (juicio en línea)",
    'C': "Actor persona física (nombre en el reporte). Autoridad demandada: No consta.",
    'D': "Décimo Segunda Sala Regional Metropolitana, TFJA · Sede: TFJA Insurgentes 881 (Torre O, piso 8)",
    'E': "En espera de que la Sala lo saque a sesión; según la secretaria, antes de fin de año (relato del Licenciado transmitido por Emi el 30/11/2026).",
    'F': "30/11/2026 · El Licenciado pidió dar seguimiento; la auxiliar indicó volver el 04/12/2026 para ver si ya estaba listo para sesión. El resultado del 04/12/2026 no consta.",
    'G': "Consultar el juicio en el Sistema de Justicia en Línea o en la Sala: etapa, fecha de sesión, autoridad demandada y nombre de la secretaria. Preguntar al Licenciado qué pasó el 04/12/2026.",
    'H': "Alta del 14/12/2026 desde «Altas por confirmar» (A1): lo pidió el Licenciado, por eso se sigue como asunto del despacho. Emi no tiene más datos (14/12/2026).",
    'I': "Sesión de Claude con Emi del 30/11/2026 (mensaje del Licenciado relatado por Emi). Altas por confirmar, A1.",
    'K': 35, 'O': "0134-2024-02-C-09-12-01-02-L", 'P': "Décimo Segunda Sala Regional Metropolitana, TFJA",
    'R': "Juicio en línea", 'W': "TFJA Insurgentes 881",
}
for col in [chr(x) for x in range(ord('A'), ord('X') + 1)]:
    ws[f'{col}34'].value = nuevo35.get(col)
cambios.append([CAP, "concentrado", 35, "Alta", None, "Fila nueva (ID 35) con los datos de Altas por confirmar A1", "30/11/2026",
                R14 + " (pregunta 14: «Ese no sé nada la vdd») y sesión de Claude del 30/11/2026.", ANA,
                "Emi pidió decidirlo; el Licenciado pidió el seguimiento."])
shade(34)
ws.auto_filter.ref = "A7:X34"
C('A2', ws['A2'].value.replace("26 registros", "27 registros").replace(
        "Las filas sombreadas tienen novedades con fuente al 09/12/2026",
        "Las filas sombreadas tienen novedades con fuente del 09/12/2026 al 14/12/2026"),
  "—", "Encabezado", "14/12/2026", "Esta misma hoja", ANA)

# ---------- No laborales ----------
for row, folio in ((7, "82701"), (8, "82702")):
    old = nl_[f'H{row}'].value
    new = old.replace("Vigencia y quién lo lleva por confirmar.",
        "Es un folio SIJ del portal jurídico del INDEP, asignado al despacho por el INDEP con el contrato INDEP-084-2026; su carpeta está en "
        "«02 Asuntos Asignados Indep», en el Drive del Lic. Castorena. Vigencia y quién lo lleva dentro del despacho: no consta (Emi no lo sabe, 14/12/2026).")
    put(nl_, f'H{row}', new, "no_laborales_tfja", folio, "Pendiente", "08/10/2026", FIN, "Documento leído (nombres y metadatos de Drive)",
        "Emi preguntó de quién son (pregunta 15). No se pudo abrir el extracto del contrato.")

# ---------- Altas por confirmar ----------
altas = {
    6: ("A1", "Resuelto el 14/12/2026: pasa al Concentrado como ID 35, porque el seguimiento lo pidió el Licenciado. Resultado del 04/12/2026 no consta."),
    7: ("A2", "Decidido el 14/12/2026: es asunto de Liverpool y el Concentrado se lleva sin Liverpool; queda aquí para quien lleve Liverpool en el despacho (no confirmado quién). Emi no tiene datos. Fecha del requerimiento y plazo no constan."),
    8: ("A3", "Decidido el 14/12/2026: igual que A2, asunto de Liverpool fuera del Concentrado; quién lo lleva no consta. Emi no tiene datos. Fue el ID 23 del Concentrado del 13/10/2026; no consta el motivo de su retiro."),
    9: ("A4", "Resuelto el 14/12/2026: es el anexo de escrituras del ID 33 (testimonio de la escritura 163006; el actor aparece como comprador)."),
}
for row, (aid, txt) in altas.items():
    put(al, f'H{row}', txt, "altas", aid, "Pendiente", "14/12/2026", R14 + " (preguntas 4 y 14).", ANA)

# ---------- Fuentes: filas nuevas ----------
BOLL = '=HYPERLINK("https://www.tfja.gob.mx/boletin/jurisdiccional/","Abrir Boletín")'
nuevas = [
    ["16", "PREFERENCIA EN DEPORTES", "Boletín TFJA",
     "1173/22-12-01-7: sentencia y cierre de instrucción publicados el 30/05/2024 y el 04/06/2024; la aclaración dice «SE ACLARA LA SENTENCIA DE "
     "20 de mayo de 2024»; síntesis: «SE DECLARA LA NULIDAD DE LAS RESOLUCIONES IMPUGNADAS… PARA LOS EFECTOS SEÑALADOS EN EL CONSIDERANDO "
     "SÉPTIMO»; aclaración pedida por la autoridad (oficio recibido el 21/06/2024), fundada (publicada 09/07 y 12/07/2024); emplazamiento con la "
     "demanda de amparo publicado el 27/06/2024. SISE del D.A. 229/2024: auto del 04/07/2024 que agrega el oficio 12-1-1-26837/24.",
     "Consulta del Boletín por Claude, 14/12/2026", datetime.datetime(2024, 7, 12), BOLL],
    ["24", "SERGIO REYNOSO", "Boletín TFJA",
     "3027/22-12-03-2: demandada «PROCURADOR FISCAL DE LA SECRETARÍA DE PLANEACIÓN Y FINANZAS DEL GOBIERNO DEL ESTADO DE PUEBLA»; el Jefe del SAT "
     "como parte notificada. Sentencia del 13/02/2024 (publicada 29/02 y 21/03/2024) que declara la nulidad del oficio SPF-PF-DAFL-(64)-2405/2022. "
     "Amparo del actor (escrito del 20/03/2024); ejecutoria del D.F. 91/2024 del 11/03/2026 que ampara (oficio 3438/2026, publicado 08/05/2026); "
     "sentencia de cumplimiento de nulidad lisa y llana (publicada 26/05/2026); R.F. 115/2026 de las autoridades, admitido el 02/10/2026 "
     "(publicado 16/10/2026).",
     "Consulta del Boletín por Claude, 14/12/2026", datetime.datetime(2026, 10, 16), BOLL],
    ["3", "GUILLERMO CASTORENA ÁLVAREZ", "Acuerdo SCJN",
     "ADR 6989/2026, acuerdo del 11/09/2026: «Inconformes las partes interpusieron recursos de apelación… declaró fundados los agravios expuestos "
     "por la autoridad apelante… y, en otra, dejó sin materia el diverso recurso interpuesto por el quejoso»; «la responsable omitió estudiar los "
     "agravios de su recurso de apelación RAJ.13302/2025». Detalle SCJN: sentencia reclamada del 15/12/2025 en el RAJ.10705/2025 y su acumulado "
     "RAJ.13302/2025; oficio SAF/TCDMX/SAT/AT/SJE/2157/2024 de 29/07/2024.",
     "PDF del acuerdo en el Cerebro y consulta pública de la SCJN, 14/12/2026", datetime.datetime(2026, 9, 11), None],
    ["33", "GUILLERMO ALBERTO CASTORENA ARELLANO — NEGATIVA FICTA / PREDIAL", "Carpeta de Drive",
     "«FICTA 2.0» (23/11/2026): escaneos y doce juegos para imprimir del testimonio de la escritura 163006 y documentos del inmueble; el actor "
     "aparece como comprador. Una sesión de Claude del 23/11/2026 señala que faltan las páginas 4 y 5 del testimonio y los anexos A3, D, F y G. "
     "Ningún documento de la carpeta menciona la demanda.",
     "Lectura de la carpeta por Claude, 14/12/2026", datetime.datetime(2026, 11, 23),
     '=HYPERLINK("https://drive.google.com/drive/folders/1XfLLS6CS_sqH_BelgnCrxStNgwtyNdK3","Abrir carpeta")'],
    ["—", "Varios", "Respuestas de Emi",
     "Respuestas del 14/12/2026 a las 18 dudas del 10/12/2026: ID 5 «No seguir por ahorita»; ID 14 sin promoción presentada; ID 9 quejosos "
     "«Ambos»; ID 13 «Como en el documento»; ID 2 «2026 y sí»; ID 7 y 8 «si»; anexo del cotejo de acuses INDEP «Se queda»; pidió decidir con "
     "razones el número del ID 5, el ID 33, el R.A.J. 13302/2025, la demandada del ID 24, los ID 24 a 34, las altas y los folios 82701 y 82702.",
     "Mensaje de Emi del 14/12/2026", datetime.datetime(2026, 12, 14), None],
]
base = f.max_row
for k, row in enumerate(nuevas, 1):
    for j, val in enumerate(row, 1):
        c = f.cell(base + k, j); c._style = copy.copy(f.cell(base, j)._style); c.value = val
    if f.row_dimensions[base].height:
        f.row_dimensions[base + k].height = f.row_dimensions[base].height
for k in (1, 2, 4):
    f.cell(base + k, 7)._style = copy.copy(f.cell(114, 7)._style)

# ---------- Visitas: rangos al ID 35 ----------
nvis = 0
for rr in vis.iter_rows():
    for c in rr:
        if isinstance(c.value, str) and c.value.startswith('=') and 'Concentrado!' in c.value:
            nv = c.value
            for col in 'ACEGX':
                nv = nv.replace(f'Concentrado!${col}$8:${col}$33', f'Concentrado!${col}$8:${col}$34')
            if nv != c.value: c.value = nv; nvis += 1

# ---------- Resumen ----------
resumen = {
    'A2': "Estado al 14/12/2026 (respuestas de Emi a las dudas del 10/12 y novedades en ID 2, 3, 5, 7, 9, 13, 14, 16, 24, 25 y 33, más el alta del "
          "ID 35; ver Bitácora). Un solo libro para las cinco tablas del despacho que no son INDEP ni TFCA. INDEP y Expedientes TFCA siguen en sus "
          "propios libros.",
    'D5': "Con novedades al 14/12/2026",
    'A33': "• Concentrado ID 5: en pausa («No seguir por ahorita», confirmado por Emi el 14/12/2026). Hay contestación de demanda y vista a la "
           "actora (Boletín del 03/12 y 08/12/2026).",
    'A38': "• Concentrado ID 24 a 35: se da seguimiento a todos (decisión del 14/12/2026). El ID 25 es el amparo del juicio del ID 24, donde "
           "sigue pendiente la R.F. 115/2026 de las autoridades.",
    'A39': "• No laborales (TFJA): los folios 82701 y 82702 los asignó el INDEP (contrato INDEP-084-2026); falta confirmar quién los lleva.",
    'A41': "• Altas por confirmar: A1 pasó al ID 35 y A4 al ID 33; A2 y A3 son de Liverpool y quedan fuera del Concentrado; A5 sigue por decidir.",
}
res_cambios = []
for ref, new in resumen.items():
    res_cambios.append([ref, r[ref].value, new]); r[ref].value = new
for ref in ('C6', 'E6'):
    old = r[ref].value
    r[ref].value = old.replace("$A$8:$A$33", "$A$8:$A$34").replace("$H$8:$H$33", "$H$8:$H$34")
    res_cambios.append([ref, old, r[ref].value])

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
            c.value = c.value.replace(f'$B${last}', f'$B${nl}').replace(f'$C${last}', f'$C${nl}'); form += 1

wb.save(dst)
json.dump({"cambios": cambios, "resumen": res_cambios, "fuentes_nuevas": [[str(x) for x in row] for row in nuevas]},
          open(out, 'w'), ensure_ascii=False, indent=2, default=str)
print(len(cambios), "cambios; Bitácora hasta fila", nl, "; fórmulas Resumen:", form, "; Visitas:", nvis, "; Fuentes hasta fila", base + len(nuevas))
