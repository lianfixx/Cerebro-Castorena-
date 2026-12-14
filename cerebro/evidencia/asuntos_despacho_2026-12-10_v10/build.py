# Versión nueva del libro único (10/12/2026): ID 5, 6, 11, 12 y 33.
# Uso: python3 build.py <libro vigente> <libro nuevo> <bitacora.json>
import openpyxl, copy, sys, json, datetime

src, dst, out = sys.argv[1:4]
wb = openpyxl.load_workbook(src)
ws = wb['Concentrado']; vis = wb['Concentrado · Visitas']
f = wb['Concentrado · Fuentes']; b = wb['Bitácora']; r = wb['Resumen']

CAP = "10/12/2026"
FU5 = ("Boletín Jurisdiccional del TFJA, búsqueda por número 11752/26-17-07-9, consulta de Claude del 10/12/2026 "
       "(6 registros; evidencia/asuntos_despacho_2026-12-10_v10/). Documento de Emi del 10/12/2026.")
NIV_BOL = "Documento leído (Boletín Jurisdiccional, síntesis publicadas)"
FU33 = ("Documento de Emi del 10/12/2026 (apartado «Demanda de Nulidad por Negativa Ficta») y su respuesta del mismo día "
        "en sesión de Claude («Sigue pendiente»).")
FU11 = ("Documento de Emi del 10/12/2026 (apartado TJ/II-116305/2025). Sesión de Claude «Memorándum expediente FARMACIAS MOGA» "
        "(17/11/2026). Carpeta de Drive «FARMACIAS MOGA» (nombres de archivo).")
FU6 = "Celdas E12, F12, G12 e I12 de esta misma hoja (acuse del 30/11/2026 y confirmación de Emi del 10/12/2026)."
FU12 = "Celdas E18, F18 y G18 de esta misma hoja (SISE, acuerdo del 25/11/2026 publicado el 26/11/2026)."
ANA = "Análisis del agente"
EMI = "Confirmación de Emi"
REL = "Relato de Emi (documento del 10/12/2026)"

cambios = []

def put(sheet, ref, new, ident, campo, fecha, fuente, nivel, nota=None):
    old = sheet[ref].value
    assert old != new, ref
    cambios.append([CAP, "concentrado", ident, campo, old, new, fecha, fuente, nivel, nota])
    sheet[ref].value = new

# ---------- ID 5 · 11752/26-17-07-9 (fila 11) ----------
put(ws, 'D11',
    "Origen: Séptima Sala Regional en CDMX, TFJA; magistrado Miguel Toledo Jimeno, secretario José Hermes Mata Castellanos "
    "(según el Boletín) · Seguimiento: Séptima Sala Regional en CDMX, TFJA · Sede: TFJA Insurgentes 881",
    5, "Órgano / Sede", "08/12/2026 (publicación)", FU5, NIV_BOL,
    "El Boletín publica los nombres en mayúsculas y sin acentos.")
put(ws, 'E11',
    "Nulidad con suspensión. Demanda admitida (Boletín del 31/08/2026) y contestada: la Sala tuvo por contestada la demanda, "
    "admitió las pruebas de la autoridad y ordenó dar vista a la actora (Boletín del 03/12/2026 y del 08/12/2026). "
    "Sigue sin constar el acuerdo sobre el avalúo ofrecido en garantía.",
    5, "Estado", "08/12/2026 (publicación)", FU5, NIV_BOL)
put(ws, 'F11',
    "08/12/2026 (fecha de publicación en el Boletín Jurisdiccional del TFJA; la fecha del acuerdo no consta) · Se da cuenta con el "
    "oficio de la autoridad demandada y se tiene por contestada la demanda; se admiten sus pruebas, se tienen por señalados su "
    "domicilio y correo y por designados sus delegados, y se ordena dar vista a la parte actora «para los efectos legales "
    "correspondientes». Publicado el 08/12/2026 con el Subadministrador Desconcentrado Jurídico del SAT y el Secretario de Hacienda "
    "y Crédito Público como partes notificadas, y el 03/12/2026 con Juan Alberto García Farias. Antes: 31/08/2026, se admite la "
    "demanda y se ordena emplazar (se tuvo por cumplido el requerimiento con la promoción del 05/06/2026); 03/07/2026, se requiere "
    "a la promovente. 30/11/2026, visita a la Sala (relato de Emi): el secretario indicó regresar el 02/12/2026 a las 12:00 por el "
    "acuerdo del avalúo.",
    5, "Último movimiento y fecha", "08/12/2026 (publicación)", FU5, NIV_BOL,
    "Las fechas del Boletín son de publicación. La síntesis publica «@fcPromo» en lugar de la fecha del oficio de contestación.")
put(ws, 'G11',
    "1) Informar al Licenciado que la demanda ya se tuvo por contestada y que hay vista a la actora, y definir con él qué se presenta "
    "(aquí no se calcula ningún plazo). 2) En la Séptima Sala (Torre O, piso 6), leer la contestación y anotar fecha de presentación, "
    "causales de improcedencia, pruebas y anexos; anotar también la fecha del acuerdo y de su notificación a la actora. 3) Preguntar "
    "por el acuerdo sobre el avalúo y la suspensión, y qué pasó en la cita del 02/12/2026. 4) Preguntar quién es Juan Alberto García "
    "Farias en el juicio. 5) Si hay acuerdo firmado sin notificar, notificarse personalmente (indicación del Licenciado transmitida "
    "por Emi el 30/11/2026).",
    5, "Próximo paso", "10/12/2026", FU5, ANA, "No se calcula ningún plazo.")
put(ws, 'H11',
    "Indicaciones del 11/11/2026 (lista de Emi): No seguir por ahorita.\n"
    "No consta: el resultado de la visita del 02/12/2026; acuerdo sobre el avalúo o la suspensión en el Boletín (6 registros al "
    "10/12/2026); la fecha en que se presentó la contestación (el Boletín publica «@fcPromo» en lugar de la fecha); la fecha del "
    "acuerdo; ni con qué carácter se notificó a Juan Alberto García Farias. El documento de Emi del 10/12/2026 escribe el número como "
    "11752/26-17-9; el Boletín y el libro, 11752/26-17-07-9. La indicación «No seguir por ahorita» parece superada por la petición "
    "del Licenciado del 30/11/2026 y por la vista: confirmar.",
    5, "Pendiente", "10/12/2026", FU5, ANA)
put(ws, 'I11',
    "Boletín Jurisdiccional del TFJA, búsqueda por número, consulta de Claude del 10/12/2026 (6 registros). Documento de Emi del "
    "10/12/2026. Concentrado 19013131d8dd, Principal fila 10. Sesiones de Claude con Emi del 23/11/2026 y 30/11/2026 (relato de "
    "visitas y escrito del juicio leído en sesión). Carpeta de Drive del juicio (14 escaneos, no leídos por su tamaño).",
    5, "Fuente", "10/12/2026", FU5, NIV_BOL)
put(vis, 'I9',
    "Demanda contestada y vista a la actora (Boletín del 03/12 y del 08/12/2026). Pedir el expediente para leer la contestación y "
    "anotar fecha de presentación, causales, pruebas y anexos, y la fecha del acuerdo y de su notificación. Preguntar por el acuerdo "
    "del avalúo y la suspensión, y quién es Juan Alberto García Farias en el juicio.",
    5, "Visitas · qué pedir (Sala 7)", "10/12/2026", FU5, ANA)

# ---------- ID 33 · negativa ficta / predial (fila 32) ----------
put(ws, 'E32',
    "Demanda sin presentar al 10/12/2026 (confirmado por Emi). Versión final remitida el 28/10/2026; faltan documentos por reunir.",
    33, "Estado", "10/12/2026", FU33, EMI)
put(ws, 'F32',
    "10/12/2026 · Emi confirma que la demanda sigue pendiente de presentación. Su documento de ese día anota: escrito original, "
    "4 traslados y acuse; 3 autoridades demandadas (Tesorería de la Ciudad de México adscrita a la Secretaría de Administración y "
    "Finanzas de la Ciudad de México; Subtesorería de Catastro y Padrón Territorial de la Tesorería de la Ciudad de México; "
    "Secretaría de Administración y Finanzas de la Ciudad de México); y como faltantes: escrituras del inmueble, comprobantes de pago "
    "del predial, escrito de petición del 26/03/2026 y resolución de la reclamación. Fuente anterior: 28/10/2026, versión final "
    "remitida.",
    33, "Último movimiento y fecha", "10/12/2026", FU33, REL)
put(ws, 'G32',
    "Reunir lo que falta (escrituras del inmueble, comprobantes de pago del predial, escrito de petición del 26/03/2026 y resolución "
    "de la reclamación). Cotejar la versión final contra los anexos físicos, incluida la identificación (INE o pasaporte) que enumera "
    "el proyecto. Recabar la firma y presentar en la Oficialía de Partes del TJACDMX (Insurgentes Sur 825). Registrar acuse, Sala y "
    "número solo al presentar. Separado del juicio ISR / D.A. 228/2026.",
    33, "Próximo paso", "10/12/2026", FU33, ANA)
put(ws, 'H32',
    "Por aclarar con Emi: 1) el número de tantos (la versión anterior de esta fila decía cinco; el documento de Emi del 10/12/2026 "
    "dice original, 4 traslados y acuse); 2) si la versión final demanda a tres autoridades, como dice su documento, o a dos (una "
    "sesión anterior de Claude solo nombraba a la Subtesorería y a la Tesorería); la versión final no se localizó en Drive el "
    "10/12/2026; 3) si la carpeta «FICTA 2.0» (Alta A4) es de este asunto; 4) fecha prevista de presentación: no consta. La consulta "
    "del 06/11/2026 (dónde presentar una demanda ante el TJACDMX) no corresponde a la presentación de este asunto, que sigue "
    "pendiente (Emi, 10/12/2026); coincide en fecha con la demanda del Alta A2 (inferencia, no cotejada).",
    33, "Pendiente", "10/12/2026", FU33, ANA)
put(ws, 'I32',
    "Documento de Emi del 10/12/2026 (apartado «Demanda de Nulidad por Negativa Ficta») y su respuesta del mismo día en sesión de "
    "Claude («Sigue pendiente»). Antes: Concentrado 19013131d8dd, Principal fila 31.",
    33, "Fuente", "10/12/2026", FU33, EMI)
put(vis, 'I11',
    "Demanda aún sin presentar (Emi, 10/12/2026). Antes de ir: reunir escrituras, comprobantes de predial, petición del 26/03/2026 y "
    "resolución de la reclamación; llevar el escrito original, los traslados y el acuse firmados. Al ingresar, obtener acuse sellado "
    "y datos de turno. Aún no hay Sala ni número.",
    33, "Visitas · qué pedir (Oficialía de Partes TJACDMX)", "10/12/2026", FU33, ANA)

# ---------- ID 11 · Farmacias Moga (fila 17) ----------
put(ws, 'H17',
    "Indicaciones del 11/11/2026 (lista de Emi): Memorándum.\n"
    "El documento de Emi del 10/12/2026 anota que se impugnan 22 multas de la STyFE por $206,283.00. La autoridad coincide con las "
    "fuentes (CLSR y carpeta de Drive) y el monto con la cuantía registrada. Una sesión de Claude del 17/11/2026 sobre el memorándum "
    "desglosa 18 multas de 50 UMA y 4 de 250 UMA, que suman ese monto; el número no se cotejó aquí contra la demanda ni contra el "
    "memorándum. No consta la fecha en que se entregó el memorándum.",
    11, "Pendiente", "10/12/2026", FU11, REL, "Sin cotejo documental del número de multas.")

# ---------- ID 6 · 4865/24-17-11-5 · D.A. 525/2025 (fila 12): coherencia con E12, F12 y G12 ----------
put(ws, 'H12',
    "Indicaciones del 11/11/2026 (lista de Emi): Realizar promoción a la Sala solicitando acuerdo de firmeza del expediente y otra "
    "promoción al Colegiado:\n- Copia certificada.\n- Acuerdo de firmeza.\n"
    "La promoción a la Sala se presentó el 30/11/2026 (acuse en Drive); no consta acuerdo que le recaiga al 10/12/2026. La promoción "
    "al Sexto Colegiado no se ha presentado (Emi, 10/12/2026).",
    6, "Pendiente", "10/12/2026", FU6, ANA, "Se pone al día con lo que ya dicen Estado, Último movimiento y Próximo paso.")
put(vis, 'I10',
    "Sentencia de cumplimiento del 05/01/2026. Escrito de firmeza presentado el 30/11/2026 a las 12:32. Preguntar si ya se acordó y "
    "anotar la fecha del acuerdo y de su notificación.",
    6, "Visitas · qué pedir (Sala 11)", "10/12/2026", FU6, ANA)
put(vis, 'I14',
    "El Colegiado tuvo por cumplida la ejecutoria (28/01/2026) y declaró su firmeza (26/02/2026). La promoción que pide copias "
    "certificadas de la ejecutoria del 04/12/2025 y de esos acuerdos no se ha presentado (Emi, 10/12/2026). Al presentarla, anotar "
    "fecha y folio del acuse.",
    6, "Visitas · qué pedir (Sexto Colegiado)", "10/12/2026", FU6, ANA)

# ---------- ID 12 · 131/2025 · A.R. 411/2025 (fila 18): coherencia con E18, F18 y G18 ----------
put(vis, 'I15',
    "Con Carlos Bahena Meza: el asunto se resolvió en la sesión del 13/11/2026 (asunto 7; modifica y mantiene el amparo) y el "
    "Juzgado 17.º ya recibió la ejecutoria (acuerdo del 25/11/2026). Solo acudir si la ejecutoria no se puede descargar del "
    "expediente electrónico: consultarla y anotar los efectos y el monto a devolver.",
    12, "Visitas · qué pedir (Décimo Colegiado)", "10/12/2026", FU12, ANA)

# ---------- Fuentes: filas nuevas ----------
BOL = '=HYPERLINK("https://www.tfja.gob.mx/boletin/jurisdiccional/","Abrir Boletín")'
nuevas = [
    ["5", "VISION COMERCIAL DEPORTIVA", "Boletín TFJA",
     "11752/26-17-07-9, Séptima Sala Regional en la Ciudad de México; magistrado Miguel Toledo Jimeno, secretario José Hermes Mata "
     "Castellanos (publicados en mayúsculas y sin acentos). Actora: Visión Comercial Deportiva, S.A. de C.V.; demandada: "
     "Subadministrador Desconcentrado Jurídico de la Administración Desconcentrada Jurídica del Distrito Federal 1 (SAT). Seis "
     "registros por fecha de publicación: 03/07/2026 se requiere a la promovente; 31/08/2026 (actora y SAT) se tiene por cumplido el "
     "requerimiento con la promoción del 05/06/2026, se admite la demanda y sus pruebas y se ordena emplazar; 03/12/2026 (Juan "
     "Alberto García Farias) y 08/12/2026 (SAT y Secretario de Hacienda y Crédito Público) se tiene por contestada la demanda, se "
     "admiten las pruebas de la autoridad y se ordena dar vista a la actora. La síntesis publica «@fcPromo» en lugar de la fecha del "
     "oficio de contestación. Sin registros sobre el avalúo o la suspensión.",
     "Consulta del Boletín por Claude, 10/12/2026", datetime.datetime(2026, 12, 8), BOL],
    ["33", "GUILLERMO ALBERTO CASTORENA ARELLANO — NEGATIVA FICTA / PREDIAL", "Documento de Emi",
     "Apartado «Demanda de Nulidad por Negativa Ficta»: escrito original, 4 traslados y acuse; 3 autoridades demandadas (Tesorería de "
     "la Ciudad de México adscrita a la Secretaría de Administración y Finanzas de la Ciudad de México; Subtesorería de Catastro y "
     "Padrón Territorial de la Tesorería de la Ciudad de México; Secretaría de Administración y Finanzas de la Ciudad de México). "
     "Falta: escrituras del inmueble, comprobantes de pago del predial, escrito de petición del 26 de marzo de 2026 y resolución de "
     "la reclamación. El mismo día Emi confirmó en sesión de Claude que la demanda sigue pendiente de presentación.",
     "Documento de Emi del 10/12/2026 y sesión de Claude del 10/12/2026", datetime.datetime(2026, 12, 10), None],
    ["11", "FARMACIAS MOGA", "Documento de Emi",
     "Apartado TJ/II-116305/2025: Segunda Sala Ordinaria del TJACDMX, Ponencia Cinco; se impugnan 22 multas de la STyFE por "
     "$206,283.00; la instrucción está cerrada desde marzo y el asunto pendiente de sentencia; se entregó el memorándum fechado "
     "11/11; pendiente revisar si ya hay proyecto o fecha de sentencia. Una sesión de Claude del 17/11/2026 sobre el memorándum "
     "desglosa 18 multas de 50 UMA y 4 de 250 UMA. El número de multas no se cotejó contra la demanda ni contra el memorándum.",
     "Documento de Emi del 10/12/2026 y sesión de Claude del 17/11/2026", datetime.datetime(2026, 12, 10), None],
]
base = f.max_row
for k, row in enumerate(nuevas, 1):
    for j, val in enumerate(row, 1):
        c = f.cell(base + k, j); c._style = copy.copy(f.cell(base, j)._style); c.value = val
    if f.row_dimensions[base].height:
        f.row_dimensions[base + k].height = f.row_dimensions[base].height
# el enlace de la fila base (117) es vacío: tomar el estilo de enlace de la fila 114 para la celda con HYPERLINK
f.cell(base + 1, 7)._style = copy.copy(f.cell(114, 7)._style)

# ---------- Resumen (texto; se registra en el cotejo y en CHANGELOG) ----------
resumen = {
    'A2': "Estado al 10/12/2026 (novedades del día en ID 3, 5, 6, 9, 10, 11, 12, 13, 14, 15, 16 y 33; ver Bitácora). Un solo libro "
          "para las cinco tablas del despacho que no son INDEP ni TFCA. INDEP y Expedientes TFCA siguen en sus propios libros.",
    'D5': "Con novedades al 10/12/2026",
    'A33': "• Concentrado ID 5: demanda contestada y vista a la actora (Boletín del 03/12 y 08/12/2026); definir con el Licenciado "
           "qué se presenta y confirmar qué pasó con el acuerdo del avalúo (visita del 02/12/2026).",
    'A34': "• Concentrado ID 6: revisar en el Boletín si ya se acordó el escrito de firmeza del 30/11/2026 y presentar la promoción "
           "de copias certificadas al Sexto Colegiado.",
}
res_cambios = []
for ref, new in resumen.items():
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
            c.value = c.value.replace(f'$B${last}', f'$B${nl}').replace(f'$C${last}', f'$C${nl}'); form += 1

wb.save(dst)
json.dump({"cambios": cambios, "resumen": res_cambios, "fuentes_nuevas": [[str(x) for x in row] for row in nuevas]},
          open(out, 'w'), ensure_ascii=False, indent=2, default=str)
print(len(cambios), "cambios; Bitácora hasta fila", nl, "; fórmulas de Resumen extendidas:", form, "; Fuentes hasta fila", base + len(nuevas))
