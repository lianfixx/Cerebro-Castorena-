"""Construye «Castorena · Asuntos del despacho (sin INDEP).xlsx» a partir de las tablas vigentes.
Uso: python3 build.py <ruta_cerebro> <liverpool.json> <salida.xlsx>
Las columnas propias de cada tabla anterior se copian literalmente al final de cada hoja.
"""
import sys, json, re, datetime
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

CER, LIVJ, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
F = CER + '/fuentes/'
SRC = {
    'concentrado': F + 'concentrado/19013131d8dd_Concentrado_de_Expedientes_2026-11-17_ID12.xlsx',
    'archivo_muerto': F + 'archivo_muerto/8305a4b41f43_Catalogo_Archivo_Muerto.xlsx',
    'no_laborales_tfja': F + 'no_laborales_tfja/a52c4946e09d_No_laborales_TFJA_hoja4_de_Control_de_expedientes_Junta_Especial_2_C_1_.xlsx',
    'cotejo_acuses_indep': F + 'cotejo_acuses_indep/d1c7da599e51_Cotejo_acuses_INDEP_2026-10-15.xlsx',
    'indep_v40': F + 'indep/6562a9d5f2cc_Control_de_expedientes_Junta_Especial_2-4.xlsx',
}
DRIVE = {
    'concentrado': 'https://drive.google.com/file/d/1k6qUKiZqZG9_RWY_s4DHiLBvNbh0W7N0/view',
    'archivo_muerto': 'https://drive.google.com/file/d/1ZHsaXeVr4o7Wg-K1yXure0MIvcXfRkjv/view',
    'no_laborales_tfja': 'https://drive.google.com/file/d/1DfP6Y6Uj6pguicn4mgVPWiU2BYbOVm9p/view',
    'cotejo_liverpool': 'https://drive.google.com/file/d/1H2iBvrk6KP_8rBJe2ean8dFH2JQy4I69/view',
    'cotejo_acuses_indep': 'https://drive.google.com/file/d/13gaD7AQb9CgYcbA3EZVUs8WVA5yHidx1/view',
}
HOY = '09/12/2026'
H = ['ID', 'Expediente', 'Partes', 'Órgano / Sede', 'Estado', 'Último movimiento y fecha',
     'Próximo paso', 'Pendiente', 'Fuente', 'Enlace']

ARIAL = 'Arial'
f_title = Font(name=ARIAL, size=14, bold=True)
f_note = Font(name=ARIAL, size=9, italic=True, color='555555')
f_head = Font(name=ARIAL, size=10, bold=True, color='FFFFFF')
f_group = Font(name=ARIAL, size=9, bold=True, color='333333')
f_body = Font(name=ARIAL, size=10)
f_link = Font(name=ARIAL, size=10, color='1F4E79', underline='single')
fill_head = PatternFill('solid', fgColor='262626')
fill_orig = PatternFill('solid', fgColor='595959')
fill_upd = PatternFill('solid', fgColor='F2F2F2')
thin = Side(style='thin', color='D9D9D9')
border = Border(bottom=thin)
wrap = Alignment(wrap_text=True, vertical='top')


def fecha(v):
    if isinstance(v, datetime.datetime):
        return v.strftime('%d/%m/%Y')
    return '' if v is None else str(v)


def put(ws, r, c, v, font=f_body):
    cell = ws.cell(r, c, v)
    cell.font = font
    cell.alignment = wrap
    return cell


def sheet_frame(ws, title, notes, orig_headers, widths_h, widths_o):
    put(ws, 1, 1, title, f_title)
    for i, n in enumerate(notes):
        put(ws, 2 + i, 1, n, f_note)
        ws.merge_cells(start_row=2 + i, start_column=1, end_row=2 + i, end_column=10)
    hr = 3 + len(notes) + 1
    gr = hr - 1
    put(ws, gr, 1, 'Columnas comunes (actualizadas al ' + HOY + ')', f_group)
    if orig_headers:
        put(ws, gr, 11, 'Columnas propias de la tabla anterior (copiadas sin cambios)', f_group)
    for i, h in enumerate(H + list(orig_headers)):
        c = put(ws, hr, i + 1, h, f_head)
        c.fill = fill_head if i < 10 else fill_orig
        c.alignment = Alignment(wrap_text=True, vertical='center')
    for i, w in enumerate(list(widths_h) + list(widths_o)):
        ws.column_dimensions[get_column_letter(i + 1)].width = w
    ws.freeze_panes = ws.cell(hr + 1, 2)
    return hr


def write_row(ws, r, vals, orig, updated=False):
    allv = list(vals) + list(orig)
    for i, v in enumerate(allv):
        if isinstance(v, str) and v.startswith('http'):
            c = put(ws, r, i + 1, v, f_link)
            c.hyperlink = v
        else:
            c = put(ws, r, i + 1, v)
        c.border = border
        if updated and i < 10:
            c.fill = fill_upd


wb = openpyxl.Workbook()
ws_res = wb.active
ws_res.title = 'Resumen'
BIT = []  # filas de bitácora


def bit(fam, idv, campo, antes, despues, fecha_hecho, fuente, nivel, nota=''):
    BIT.append([HOY, fam, idv, campo, antes, despues, fecha_hecho, fuente, nivel, nota])

# ---------------------------------------------------------------- Concentrado
cw = openpyxl.load_workbook(SRC['concentrado'])
P = cw['Principal']
orig_h = [P.cell(6, c).value for c in range(1, 15)]
ws = wb.create_sheet('Concentrado')
hr = sheet_frame(ws, 'Concentrado de expedientes', [
    'Control del despacho (26 registros; se conservan los ID y sus saltos). Base: Concentrado 19013131d8dd (17/11/2026). '
    'Fecha de fuente no equivale a último acuerdo judicial. Las filas sombreadas tienen novedades con fuente al ' + HOY + '; el detalle está en «Bitácora».',
    P['A4'].value, P['A5'].value], orig_h,
    [6, 22, 26, 28, 34, 36, 40, 32, 34, 22], [6, 20, 9, 12, 18, 22, 26, 16, 22, 18, 40, 11, 16, 26])

UPD = {
    5: dict(
        estado='Nulidad con suspensión. Pendiente que la Sala publique o notifique el acuerdo sobre el avalúo ofrecido en garantía.',
        ult='30/11/2026 · Visita a la Séptima Sala (Torre O, piso 6). Según el relato de Emi, el acuerdo se había anunciado para fechas anteriores y no se había publicado; '
            'el secretario de acuerdos indicó regresar el miércoles 02/12/2026 a las 12:00 y que se omitiría notificar antes al tercero interesado para agilizar.',
        prox='Confirmar el resultado de la visita del 02/12/2026. Si el acuerdo ya está firmado, notificarse personalmente (indicación del Licenciado transmitida por Emi el 30/11/2026). '
             'Preguntar nombre del magistrado instructor y del secretario de acuerdos, y si consta recibido el avalúo ante la Sala.',
        pend='El resultado del 02/12/2026 no consta en las fuentes revisadas. La indicación del 11/11/2026 de la lista de Emi («No seguir por ahorita») parece superada por la petición del Licenciado del 30/11/2026: confirmar.',
        partes='Visión Comercial Deportiva, S.A. de C.V. (actora) vs. Subadministrador Desconcentrado Jurídico de la Administración Desconcentrada Jurídica del Distrito Federal «1» del SAT (oficio 600-71-00-03-00-2026-5790, de 21/05/2026). Tercero interesado no identificado.',
        fuente='Concentrado 19013131d8dd, Principal fila 10. Sesiones de Claude con Emi del 23/11/2026 y 30/11/2026 (relato de visitas y escrito del juicio leído en sesión). Carpeta de Drive del juicio (14 escaneos, no leídos por su tamaño).',
        enlace='https://drive.google.com/drive/folders/1AJpwBIcigZgAXUzuheR6ywSJV-aQzjAL',
        nivel='Relato de Emi en sesión (visitas) y documento leído (escrito del juicio).', fh='30/11/2026'),
    6: dict(
        estado='Sentencia de cumplimiento de 05/01/2026. El Sexto Colegiado tuvo por cumplida la ejecutoria (28/01/2026) y declaró su firmeza (26/02/2026). '
               'El SAT promovió revisión fiscal R.F. 138/2026 (desechada el 31/03/2026) y reclamación 63/2026 (también desechada). '
               'Por acuerdo de 10/11/2026, notificado el 17/11/2026, la Sala respondió que la sentencia quedará firme el día en que surta efectos la notificación de ese acuerdo.',
        ult='23/11/2026 · Promociones preparadas y revisadas por el Lic. Antonio Nazar: a la Décimo Primera Sala (declaratoria de firmeza y copia certificada del acuerdo de 10/11/2026) '
            'y al Sexto Colegiado (copias certificadas de la ejecutoria de 04/12/2025 y de los acuerdos de 28/01/2026 y 26/02/2026). Ese día se redactaron los correos para pasarlas a firma; no consta su envío ni la presentación.',
        prox='Confirmar envío, firma y presentación de las dos promociones, obtener los acuses y el acuerdo que declare la firmeza; después, reunir las copias certificadas para la gestión de cobro.',
        pend='No consta el envío de los correos, la firma ni la presentación de las promociones, ni acuerdo posterior al 10/11/2026.',
        partes=None,
        fuente='Concentrado 19013131d8dd, Principal fila 11. Acuerdos de la Sala de 10/11/2026 y fotografías del expediente leídos en la sesión de Claude con Emi del 23/11/2026; correo del Lic. Antonio Nazar transcrito por Emi ese día.',
        enlace='https://drive.google.com/drive/folders/1Htvv6g0rfSJYY4RkySWnbxD8kMB4S37P',
        nivel='Documento leído (acuerdos y fotografías) y anotación de tercero (correo del Lic. Nazar).', fh='10/11/2026; 17/11/2026; 23/11/2026'),
    12: dict(
        estado='Ejecutoria del A.R. 411/2025 recibida por el Juzgado 17.º en el amparo 131/2025. El Colegiado modificó la sentencia únicamente en cuanto a los efectos del amparo y amparó contra el '
               'artículo 113 del Código Fiscal de la Ciudad de México vigente desde el 01/01/2024. El Juzgado requirió a las autoridades el cumplimiento total.',
        ult='25/11/2026 (publicado el 26/11/2026) · Juzgado 17.º de Distrito en Materia Administrativa: recibe el testimonio de la ejecutoria y requiere el cumplimiento.',
        prox='Descargar la ejecutoria del expediente electrónico (el último considerando fija los efectos y el monto). Estar al pendiente del informe de cumplimiento de las autoridades para revisar el cálculo cuando se dé vista.',
        pend='El monto a devolver no está confirmado: depende del último considerando, que no aparece en la síntesis de SISE.',
        partes=None,
        fuente='Concentrado 19013131d8dd, Principal fila 17. Captura de SISE del acuerdo de 25/11/2026 leída en la sesión de Claude con Emi del 30/11/2026; aviso de Emi al Licenciado del 30/11/2026 (Gmail personal, enviado a sí mismo).',
        enlace=None,
        nivel='Documento leído (síntesis del acuerdo en SISE).', fh='25/11/2026'),
}
crow = {}
r = hr + 1
for sr in range(7, 33):
    v = [P.cell(sr, c).value for c in range(1, 15)]
    idv = v[0]
    exp = v[4] if v[9] in (None, 'No identificado', 'Por identificar') else '{} · {}'.format(v[4], v[9])
    org = 'Origen: {} · Seguimiento: {} · Sede: {}'.format(v[5], v[8], v[12])
    estado, prox = v[6], v[10]
    ult = 'Sin movimiento nuevo en las fuentes revisadas al {}. Fuente anterior: {}.'.format(HOY, fecha(v[11]) or 'sin fecha')
    pend = ('Indicaciones del 11/11/2026 (lista de Emi): ' + v[13]) if v[13] else ''
    partes = v[1]
    fuente = 'Concentrado 19013131d8dd, Principal fila {}'.format(sr)
    enlace = DRIVE['concentrado']
    upd = UPD.get(idv)
    if upd:
        bit('concentrado', idv, 'Estado', estado, upd['estado'], upd['fh'], upd['fuente'], upd['nivel'])
        bit('concentrado', idv, 'Último movimiento y fecha', ult, upd['ult'], upd['fh'], upd['fuente'], upd['nivel'])
        bit('concentrado', idv, 'Próximo paso', prox, upd['prox'], upd['fh'], upd['fuente'], upd['nivel'])
        estado, ult, prox = upd['estado'], upd['ult'], upd['prox']
        pend = (pend + '\n' if pend else '') + upd['pend']
        if upd['partes']:
            bit('concentrado', idv, 'Partes', partes, upd['partes'], upd['fh'], upd['fuente'], upd['nivel'])
            partes = upd['partes']
        fuente = upd['fuente']
        if upd['enlace']:
            enlace = upd['enlace']
    write_row(ws, r, [idv, exp, partes, org, estado, ult, prox, pend, fuente, enlace], v, bool(upd))
    crow[idv] = r
    r += 1
ws.auto_filter.ref = 'A{}:{}{}'.format(hr, get_column_letter(24), r - 1)
conc_first, conc_last = hr + 1, r - 1

# ---------------------------------------------------------------- Concentrado · Visitas (13 vistas en una)
wv = wb.create_sheet('Concentrado · Visitas')
put(wv, 1, 1, 'Concentrado · guía de visitas por sede', f_title)
put(wv, 2, 1, 'Sustituye las 13 pestañas por sede del Concentrado anterior: una fila por asunto y sede. Filtrar por «Sede». '
    'Cliente, estado y próximo paso se leen del Concentrado por ID; el resto se copió literal de cada pestaña.', f_note)
wv.merge_cells('A2:L2')
vh = ['Sede', 'Dirección', 'Nota de la sede', 'Mapa', 'ID', 'Cliente / parte', 'Expediente para consulta', 'Ubicación interna',
      'Qué decir / qué confirmar', 'Estado (Concentrado)', 'Próximo paso (Concentrado)', 'Indicaciones del 11/11/2026 (lista de Emi)']
for i, h in enumerate(vh):
    c = put(wv, 4, i + 1, h, f_head)
    c.fill = fill_head
for i, w in enumerate([24, 30, 34, 10, 6, 26, 20, 26, 44, 40, 40, 30]):
    wv.column_dimensions[get_column_letter(i + 1)].width = w
r = 5
VIEWS = cw.sheetnames[1:-1]
for name in VIEWS:
    s = cw[name]
    for sr in range(7, s.max_row + 1):
        idv = s.cell(sr, 1).value
        if idv is None:
            continue
        cr = crow[idv]
        vals = [s['B2'].value, s['A4'].value, s['A5'].value, s['H2'].value, idv,
                "=INDEX(Concentrado!$C${0}:$C${1},MATCH($E{2},Concentrado!$A${0}:$A${1},0))".format(conc_first, conc_last, r),
                s.cell(sr, 3).value, s.cell(sr, 4).value, s.cell(sr, 5).value,
                "=INDEX(Concentrado!$E${0}:$E${1},MATCH($E{2},Concentrado!$A${0}:$A${1},0))".format(conc_first, conc_last, r),
                "=INDEX(Concentrado!$G${0}:$G${1},MATCH($E{2},Concentrado!$A${0}:$A${1},0))".format(conc_first, conc_last, r),
                "=IF(INDEX(Concentrado!$X${0}:$X${1},MATCH($E{2},Concentrado!$A${0}:$A${1},0))=\"\",\"\",INDEX(Concentrado!$X${0}:$X${1},MATCH($E{2},Concentrado!$A${0}:$A${1},0)))".format(conc_first, conc_last, r)]
        for i, x in enumerate(vals):
            c = put(wv, r, i + 1, x, f_link if i == 3 else f_body)
            c.border = border
        r += 1
wv.auto_filter.ref = 'A4:L{}'.format(r - 1)
wv.freeze_panes = 'F5'

# ---------------------------------------------------------------- Concentrado · Fuentes (copia literal)
wf = wb.create_sheet('Concentrado · Fuentes')
S = cw['Fuentes y cotejo']
for row in S.iter_rows():
    for c in row:
        if c.value is not None:
            cell = put(wf, c.row, c.column, c.value, f_title if (c.row == 2) else (f_head if c.row == 6 else f_body))
            if c.row == 6:
                cell.fill = fill_head
for i, w in enumerate([6, 26, 20, 60, 30, 12, 24]):
    wf.column_dimensions[get_column_letter(i + 1)].width = w
put(wf, 3, 1, 'Copia literal de la hoja «Fuentes y cotejo» del Concentrado 19013131d8dd. Las novedades posteriores están en «Bitácora».', f_note)
wf.freeze_panes = 'B7'

# ---------------------------------------------------------------- No laborales (TFJA)
nw = openpyxl.load_workbook(SRC['no_laborales_tfja'])['No laborales (TFJA)']
nh = [nw.cell(4, c).value for c in range(1, 11)]
ws = wb.create_sheet('No laborales (TFJA)')
hr = sheet_frame(ws, 'No laborales (TFJA)', [nw['A2'].value + '. ' + nw['A3'].value,
    'Fuente: hoja «No laborales (TFJA)» del control del 05/10/2026 (a52c4946e09d). Las columnas comunes completan número, Sala y partes con las altas ID 21 y 22 del Concentrado del 13/10/2026 '
    '(4a810a1f82e3), tomadas de los escritos fotografiados, y con lo que registra el reporte INDEP (asignados_nuevos.json, lianfixx/INDEP); la vigencia y quién los lleva siguen por confirmar.'],
    nh, [8, 22, 34, 34, 36, 34, 40, 36, 36, 22], [8, 8, 18, 30, 26, 14, 18, 14, 10, 30])
SRC_INDEP = 'Reporte INDEP, reporte/datos/asignados_nuevos.json (lianfixx/INDEP, commit 115a1af)'
NL = {
    82701: dict(exp='2373/25-EPI-01-10',
                partes='Tauroplaza México, S.A. de C.V. (actora) vs. Instituto Mexicano de la Propiedad Industrial (autoridad indicada en la carátula). INDEP comparece como tercero interesado.',
                org='Sala Especializada en Materia de Propiedad Intelectual, TFJA',
                estado='Sentencia de la Sala del 09/11/2026; el PDF está en la carpeta del asunto y no se ha leído.',
                ult='09/11/2026 · Sentencia de la Sala (sin leer). Antes: 20/10/2026, alegatos del INDEP (sello de esa fecha); 10/09/2026, escrito de manifestaciones del INDEP como tercero interesado (fecha del escrito).',
                prox='Leer la sentencia y decirle al licenciado su sentido. Lo que sigue depende del sentido de la sentencia; no consta.',
                pend='Sentencia sin leer. Vigencia y quién lo lleva por confirmar. No actualizar con boletines laborales.',
                fuente='Hoja No laborales (TFJA) fila 5 (a52c4946e09d). Concentrado del 13/10/2026 (4a810a1f82e3), alta ID 22, tomada de fotografías del folder. ' + SRC_INDEP + ', asunto «nuevo-2373-25», que cita el hilo de correo 1a1d13ac25847370 y los archivos PENDIENTES_2373 y «2373 Sentencia de la Sala».',
                enlace='https://drive.google.com/drive/folders/197FdDXjP8Yl5hQ6doRr7KmXJ_0Za0yMO',
                nota='La tabla anterior escribe «TAURO PLAZA MÉXICO» y el reporte INDEP «Tauro Plaza México, S.A. de C.V.»; el escrito fotografiado dice «Tauroplaza México, S.A. de C.V.». Se conserva el valor original al final.',
                cambios=[('Expediente', '13/10/2026 (captura)'), ('Partes', '13/10/2026 (captura)'), ('Órgano / Sede', '13/10/2026 (captura)'), ('Estado', '09/11/2026'), ('Último movimiento y fecha', '20/10/2026; 09/11/2026'), ('Próximo paso', 'No consta')]),
    82702: dict(exp='17432/26-17-09-3 (antes CE-40/25-00031)',
                partes='INDEP (actora) vs. Instituto Mexicano del Seguro Social (Consejo Consultivo Delegacional del IMSS y Subdelegación 8 San Ángel, según el reporte INDEP).',
                org='Novena Sala Regional en la Ciudad de México, TFJA',
                estado='Juicio de nulidad sobre la prima de riesgo de trabajo, con incidente de suspensión. En la carpeta hay una sentencia del recurso del IMSS y el recurso de inconformidad 1121/2026, sin leer.',
                ult='08/09/2026 · Suspensión provisional condicionada a garantía; se promovió reclamación (archivo PENDIENTES_17432-26). El Concentrado del 13/10/2026 la refiere concedida respecto de seis cédulas (aclaración recibida el 25/09/2026). Los dos PDF de la carpeta no tienen fecha registrada.',
                prox='Leer los dos PDF pendientes y confirmar con el licenciado si el asunto sigue vigente.',
                pend='Dos PDF sin leer. Vigencia y quién lo lleva por confirmar. Resolución incidental posterior por cotejar. No actualizar con boletines laborales.',
                fuente='Hoja No laborales (TFJA) fila 6 (a52c4946e09d). Concentrado del 13/10/2026 (4a810a1f82e3), alta ID 21; coincide por número (17432/26), actora (INDEP) y contraparte (IMSS). ' + SRC_INDEP + ', asunto «nuevo-17432-26», que cita el archivo PENDIENTES_17432-26.',
                enlace='https://drive.google.com/drive/folders/19rGvKZBHnrqsOmTYStz2CEmHZctE6NAS',
                nota='La tabla anterior anota «17432/26» y «Sala por confirmar»; el número completo y la Sala salen del escrito fotografiado; el número anterior CE-40/25-00031, del reporte INDEP, que anota la Sala «según el archivo de pendientes».',
                cambios=[('Expediente', '13/10/2026 (captura)'), ('Partes', '13/10/2026 (captura)'), ('Órgano / Sede', '13/10/2026 (captura)'), ('Estado', 'No consta'), ('Último movimiento y fecha', '08/09/2026'), ('Próximo paso', 'No consta')]),
}
r = hr + 1
for sr in (5, 6):
    v = [nw.cell(sr, c).value for c in range(1, 11)]
    d = NL[int(v[0])]
    antes = {'Expediente': v[2], 'Partes': ' vs. '.join(x for x in (v[4], v[5]) if x), 'Órgano / Sede': v[3], 'Estado': '', 'Último movimiento y fecha': '', 'Próximo paso': ''}
    desp = {'Expediente': d['exp'], 'Partes': d['partes'], 'Órgano / Sede': d['org'], 'Estado': d['estado'], 'Último movimiento y fecha': d['ult'], 'Próximo paso': d['prox']}
    for campo, fh in d['cambios']:
        bit('no_laborales_tfja', v[0], campo, antes[campo], desp[campo], fh, d['fuente'],
            'Documento leído (escrito fotografiado, Concentrado del 13/10/2026) y registro del reporte INDEP (sus PDF no se han leído).',
            d['nota'] if campo in ('Partes', 'Expediente') else '')
    write_row(ws, r, [v[0], d['exp'], d['partes'], d['org'], d['estado'], d['ult'], d['prox'], d['pend'], d['fuente'], d['enlace']], v, True)
    r += 1
ws.auto_filter.ref = 'A{}:T{}'.format(hr, r - 1)
nl_first, nl_last = hr + 1, r - 1

# ---------------------------------------------------------------- Cotejo Liverpool
L = json.load(open(LIVJ))
lrows = L['Cotejo 2']['rows']
lh = lrows[1]
ws = wb.create_sheet('Cotejo Liverpool')
hr = sheet_frame(ws, 'Cotejo Grupo Liverpool', [
    lrows[0][0] + ' (título literal de la hoja «Cotejo 2»). Cotejo físico al 22/10/2026 de expedientes de empresas del Grupo Liverpool, clasificados en vivos, ganados y perdidos. '
    'No suma al Concentrado ni a INDEP. Las hojas «' + L['VIVOS']['rows'][0][0] + '», «' + L['GANADOS']['rows'][0][0] + '» y «' + L['PERDIDOS']['rows'][0][0] + '» se sustituyen por el filtro de «Estado».',
    'Fuente: Cotejo Grupo Liverpool 531091b888bb (Numbers). El cotejo no registra órgano, último acuerdo ni fecha por asunto; esas columnas quedan como «No consta en el cotejo».'],
    lh, [6, 24, 40, 22, 22, 30, 34, 36, 30, 22], [24, 40, 9, 10, 11])
NOTA27969 = 'Marcado como vivo y como perdido en el cotejo físico. Por instrucción de Emi (09/11/2026) se conserva en VIVOS y en PERDIDOS hasta confirmar su estado.'
r = hr + 1
for i, v in enumerate(lrows[2:], start=1):
    marks = [n for n, x in zip(('VIVO', 'GANADO', 'PERDIDO'), v[2:5]) if x]
    estado = ' y '.join(marks)
    pend = NOTA27969 if len(marks) > 1 else ''
    write_row(ws, r, ['L{:02d}'.format(i), v[0], v[1], 'No consta en el cotejo', estado, 'No consta en el cotejo (cotejo físico al 22/10/2026)',
                      'Confirmar estado con quien lleva Liverpool en el despacho' if pend else '', pend,
                      'Cotejo Grupo Liverpool 531091b888bb, hoja «Cotejo 2», fila {}'.format(i + 2), DRIVE['cotejo_liverpool']], v)
    r += 1
ws.auto_filter.ref = 'A{}:O{}'.format(hr, r - 1)
lv_first, lv_last = hr + 1, r - 1

# ---------------------------------------------------------------- Cotejo acuses INDEP
aw = openpyxl.load_workbook(SRC['cotejo_acuses_indep'])
iv = openpyxl.load_workbook(SRC['indep_v40'])['Junta Especial 2']
folios = {}; apers = {}
for rr in range(5, iv.max_row + 1):
    if iv.cell(rr, 2).value:
        k = str(iv.cell(rr, 2).value).strip()
        folios.setdefault(k, []).append(str(iv.cell(rr, 1).value))
        det = str(iv.cell(rr, 5).value or '').split('\n')[0]
        apers[k] = det.split('): ', 1)[1] if det.startswith('Apersonamiento al 08/12/2026') else ''
vistos = {}
ah = [aw['Partes distintas'].cell(6, c).value for c in range(1, 11)] + ['Hoja de origen']
ws = wb.create_sheet('Cotejo acuses INDEP')
hr = sheet_frame(ws, 'Cotejo acuses INDEP', [
    'Evidencia auxiliar del control INDEP (hoja Junta Especial 2): no suma asuntos ni corrige el maestro. «Estado» copia el apersonamiento al 08/12/2026 del maestro INDEP v40. ' + aw['Partes distintas']['A4'].value + ' ' + aw['Partes distintas']['A5'].value,
    aw['Partes distintas']['A2'].value + ': ' + aw['Partes distintas']['A3'].value + ' ' + aw['Observaciones']['A2'].value + ': ' + aw['Observaciones']['A3'].value],
    ah, [8, 16, 36, 30, 24, 30, 36, 34, 34, 22], [8, 14, 24, 30, 10, 16, 30, 34, 30, 34, 14])
r = hr + 1
for sh in ('Partes distintas', 'Observaciones'):
    s = aw[sh]
    for sr in range(7, s.max_row + 1):
        v = [s.cell(sr, c).value for c in range(1, 11)]
        if v[0] is None:
            continue
        exp = str(v[1]).strip()
        fol = folios.get(exp, [])
        ap = apers.get(exp, '')
        estado = ap or 'No consta en el maestro INDEP v40'
        if ap.startswith('Sello en otro expediente'):
            prox = 'Confirmar que el escrito llegó al expediente o volver a presentarlo.'
        elif ap.startswith('Acordado, falta el poder'):
            prox = 'Confirmar la devolución de la copia certificada del poder.'
        elif ap.startswith('Presentado sin acuerdo'):
            prox = 'Confirmar si ya se acordó el apersonamiento.'
        else:
            prox = 'Confirmar el estado del apersonamiento.'
        pend = 'Correspondencia del sello con el escrito pendiente de confirmar.' if 'pendiente de confir' in str(v[9]) else ''
        vistos[exp] = vistos.get(exp, 0) + 1
        idv = 'Orden {} · folio {}'.format(v[0], '/'.join(fol)) if fol else 'Orden {} · folio no localizado por número'.format(v[0])
        if exp == '1303/2016':
            idv += ' · sello {}'.format(v[4])
        write_row(ws, r, [idv, v[1], '{} vs. {}'.format(v[2], v[3]), 'JFCA, Oficialía de Partes Común; destino Junta Especial No. 02',
                          estado, '{} · Escrito de apersonamiento recibido con sello {} ({})'.format(v[5].strftime('%d/%m/%Y %H:%M') if isinstance(v[5], datetime.datetime) else v[5], v[4], 'partes distintas en el sello' if sh == 'Partes distintas' else 'con observaciones en el sello'),
                          prox, pend,
                          'Cotejo acuses INDEP d1c7da599e51, hoja «{}», fila {}. Folio y estado del apersonamiento al 08/12/2026 por número de expediente en el maestro INDEP v40 (6562a9d5f2cc); coincide con reporte/APERSONAMIENTOS_0812.md de lianfixx/INDEP.'.format(sh, sr),
                          DRIVE['cotejo_acuses_indep']], v + [sh])
        r += 1
ws.auto_filter.ref = 'A{}:U{}'.format(hr, r - 1)
ac_first, ac_last = hr + 1, r - 1

# ---------------------------------------------------------------- Archivo muerto
mw = openpyxl.load_workbook(SRC['archivo_muerto'])
M = mw['Catálogo']
mh = [M.cell(4, c).value for c in range(1, 11)]
ws = wb.create_sheet('Archivo muerto')
hr = sheet_frame(ws, 'Archivo muerto', [
    (M['A1'].value or '') + ' · ' + (M['A2'].value or '').strip() + '. Inventario físico por caja y número: no es cartera activa ni universo de juicios únicos.',
    'Fuente: Catálogo 8305a4b41f43. ID = caja-número. Sin fuentes nuevas desde el 28/09/2026; nada se activó ni se unificó.'],
    mh, [8, 22, 30, 30, 14, 24, 30, 30, 26, 22], [6, 6, 30, 20, 30, 20, 10, 34, 14, 30])
r = hr + 1
for sr in range(5, 83):
    v = [M.cell(sr, c).value for c in range(1, 11)]
    if v[0] is None and v[2] is None:
        continue
    write_row(ws, r, ['{}-{}'.format(v[0], v[1]), v[5] or '', v[2] or '', v[4] or '', v[8] or '',
                      'Inventario dictado el 28/09/2026 · ' + (v[7] or 'sin descripción'),
                      ('Confirmar: ' + v[9]) if v[9] else '', v[9] or '',
                      'Catálogo Archivo muerto 8305a4b41f43, fila {}'.format(sr), DRIVE['archivo_muerto']], v)
    r += 1
ws.auto_filter.ref = 'A{}:T{}'.format(hr, r - 1)
am_first, am_last = hr + 1, r - 1

# ---------------------------------------------------------------- Altas por confirmar
ws = wb.create_sheet('Altas por confirmar')
hr = sheet_frame(ws, 'Altas por confirmar', [
    'Asuntos que aparecieron en fuentes posteriores y no están en ninguna tabla. No se incorporan hasta que Emi decida en qué familia van y con qué datos. '
    'Los nombres de personas físicas nuevas solo constan en el reporte de Drive.'],
    ['Familia propuesta', 'Decisión que se pide a Emi'], [6, 26, 30, 30, 34, 44, 40, 36, 40, 14], [20, 40])
ALTAS = [
    ['A1', '0134-2024-02-C-09-12-01-02-L (juicio en línea)', 'Actor persona física (nombre en el reporte de Drive). Autoridad demandada por identificar.',
     'Décimo Segunda Sala Regional Metropolitana, TFJA (Torre O, piso 8)', 'En espera de que la Sala lo saque a sesión; la secretaria dijo al Licenciado que lo sacaría antes de fin de año (relato).',
     '30/11/2026 · El Licenciado pidió seguimiento; la auxiliar indicó volver el 04/12/2026 para ver si ya está listo para sesionar.',
     'Confirmar el resultado del 04/12/2026, nombre de la secretaria, etapa, fecha de presentación y autoridad demandada.',
     'No está en ninguna tabla, Drive ni correo revisados. Resultado del 04/12/2026 no consta.',
     'Sesión de Claude con Emi del 30/11/2026 (mensaje del Licenciado relatado por Emi).', '', 'Concentrado', '¿Se da de alta en el Concentrado con un ID nuevo?'],
    ['A2', 'TJ/I-113803/2026', 'Distribuidora Liverpool, S.A. de C.V. (actora).', 'TJACDMX', 'Requerimiento para acreditar la personalidad de quien firmó la demanda.',
     '06/11/2026 · Demanda presentada por Emi (según el mensaje recibido el 30/11/2026); el acuse revisado en la sesión confirma la firma de la apoderada.',
     'Desahogar el requerimiento con el acuse y el poder, conforme indique quien lleva Liverpool.', 'Fecha del requerimiento y plazo no constan; no se calculan.',
     'Sesión de Claude con Emi del 30/11/2026 (mensaje transcrito y acuse leído).', '', 'Cotejo Liverpool o Concentrado', 'Es posterior al cotejo físico del 22/10/2026 y el Concentrado se lleva sin Liverpool: ¿dónde se registra?'],
    ['A3', 'COPRED/CAyE/Q-79-2026', 'Queja contra Distribuidora Liverpool, S.A. de C.V. (quejosa registrada en el Concentrado del 13/10/2026).',
     'Consejo para Prevenir y Eliminar la Discriminación de la Ciudad de México (COPRED)', 'Investigación; situación actual por verificar.',
     '10/09/2026 · Informe recibido que refiere apertura de investigación por acuerdo de 28/08/2026.', 'Confirmar si el despacho lo sigue llevando y en qué tabla.',
     'Fue el ID 23 del Concentrado del 13/10/2026 y se retiró después; no consta el motivo.', 'Concentrado 4a810a1f82e3, alta ID 23.', '', 'Cotejo Liverpool o Concentrado', '¿Se reincorpora y dónde?'],
    ['A4', 'Carpeta «FICTA 2.0» (Drive)', 'Testimonio de escritura y anexos revisados el 23/11/2026.', 'Por confirmar', 'Por confirmar',
     '23/11/2026 · Juegos para imprimir y lista de faltantes preparados para el Licenciado.', 'Confirmar si corresponde al ID 33 (negativa ficta / predial).',
     'La relación con el ID 33 es una posibilidad, no un hecho.', 'Sesión de Claude con Emi del 23/11/2026.', '', 'Concentrado (ID 33)', '¿Es el mismo asunto?'],
    ['A5', 'STATUS_LIVERPOOL_21_septiembre_2026.xlsx', 'Tabla de estado de juicios de Liverpool del despacho (21/09/2026).', 'No aplica', 'Fuente candidata, no importada.',
     '30/11/2026 · Emi la adjuntó en una sesión de Claude para buscar un asunto.', 'Decidir si se incorpora como fuente del Cotejo Liverpool.',
     'Es anterior al cotejo físico del 22/10/2026; no se mezcló.', 'Sesión de Claude con Emi del 30/11/2026.', '', 'Cotejo Liverpool', '¿Se incorpora como fuente?'],
]
r = hr + 1
for a in ALTAS:
    write_row(ws, r, a[:10], a[10:])
    r += 1
alt_first, alt_last = hr + 1, r - 1

# ---------------------------------------------------------------- Bitácora
ws = wb.create_sheet('Bitácora')
put(ws, 1, 1, 'Bitácora de cambios', f_title)
put(ws, 2, 1, 'Cada novedad con su valor anterior, su fuente, la fecha del hecho y su nivel de evidencia. Las columnas propias de las tablas anteriores no se modificaron.', f_note)
ws.merge_cells('A2:J2')
bh = ['Fecha de captura', 'Familia', 'ID', 'Campo', 'Valor anterior', 'Valor nuevo', 'Fecha del hecho', 'Fuente', 'Nivel de evidencia', 'Nota']
for i, h in enumerate(bh):
    c = put(ws, 4, i + 1, h, f_head)
    c.fill = fill_head
for i, w in enumerate([12, 18, 8, 18, 44, 50, 16, 44, 30, 36]):
    ws.column_dimensions[get_column_letter(i + 1)].width = w
BIT.insert(0, [HOY, 'estructura', '—', 'Libro', 'Cinco libros separados (Concentrado, No laborales, Cotejo Liverpool, Cotejo acuses INDEP, Archivo muerto)',
               'Libro único con hojas por familia, columnas comunes y columnas propias al final; las 13 vistas por sede pasan a «Concentrado · Visitas».',
               HOY, 'Encargo de Emi del 09/12/2026 19:27 («simplificarlas, porque es muy tedioso tener varios libros»).', 'Confirmación de Emi', 'Cotejo celda por celda en el Cerebro.'])
for i, b in enumerate(BIT):
    for j, x in enumerate(b):
        c = put(ws, 5 + i, j + 1, x)
        c.border = border
ws.auto_filter.ref = 'A4:J{}'.format(4 + len(BIT))
ws.freeze_panes = 'A5'
bit_last = 4 + len(BIT)

# ---------------------------------------------------------------- Resumen
R = ws_res
put(R, 1, 1, 'Castorena · Asuntos del despacho (sin INDEP)', f_title)
put(R, 2, 1, 'Estado al ' + HOY + '. Un solo libro para las cinco tablas del despacho que no son INDEP ni TFCA. INDEP y Expedientes TFCA siguen en sus propios libros.', f_note)
put(R, 3, 1, 'Cómo usarlo: cada hoja empieza con las mismas diez columnas (ID, Expediente, Partes, Órgano / Sede, Estado, Último movimiento y fecha, Próximo paso, Pendiente, Fuente, Enlace). '
    'A la derecha, en gris, van sin cambios las columnas de la tabla anterior. Las filas sombreadas tienen novedades; cada una está en «Bitácora». Ningún plazo se calcula aquí.', f_note)
R.merge_cells('A2:F2'); R.merge_cells('A3:F3')
for i, h in enumerate(['Familia', 'Hoja', 'Registros', 'Con novedades al ' + HOY, 'Con pendiente anotado', 'Tabla anterior (SHA-256 corto)']):
    c = put(R, 5, i + 1, h, f_head)
    c.fill = fill_head
fams = [('Concentrado de expedientes', 'Concentrado', conc_first, conc_last, 'concentrado', '19013131d8dd'),
        ('No laborales (TFJA)', 'No laborales (TFJA)', nl_first, nl_last, 'no_laborales_tfja', 'a52c4946e09d'),
        ('Cotejo Grupo Liverpool', 'Cotejo Liverpool', lv_first, lv_last, 'cotejo_liverpool', '531091b888bb'),
        ('Cotejo acuses INDEP', 'Cotejo acuses INDEP', ac_first, ac_last, 'cotejo_acuses_indep', 'd1c7da599e51'),
        ('Archivo muerto', 'Archivo muerto', am_first, am_last, 'archivo_muerto', '8305a4b41f43'),
        ('Altas por confirmar', 'Altas por confirmar', alt_first, alt_last, '—', '—')]
for i, (fam, sh, a, b, fid, sha) in enumerate(fams):
    rr = 6 + i
    q = "'{}'".format(sh)
    put(R, rr, 1, fam); put(R, rr, 2, sh)
    put(R, rr, 3, '=COUNTA({0}!$A${1}:$A${2})'.format(q, a, b))
    put(R, rr, 4, '=SUMPRODUCT((Bitácora!$B$5:$B${0}="{1}")/COUNTIFS(Bitácora!$B$5:$B${0},Bitácora!$B$5:$B${0}&"",Bitácora!$C$5:$C${0},Bitácora!$C$5:$C${0}&""))'.format(bit_last, fid) if fid != '—' else '=0')
    put(R, rr, 5, '=COUNTIF({0}!$H${1}:$H${2},"?*")'.format(q, a, b))
    put(R, rr, 6, sha)
put(R, 12, 1, 'Total', Font(name=ARIAL, bold=True))
for col in 'CDE':
    put(R, 12, ' CDE'.index(col) + 2, '=SUM({0}6:{0}11)'.format(col), Font(name=ARIAL, bold=True))
put(R, 13, 1, 'El Cotejo Liverpool tiene 50 filas; por estado suman 51 porque el 27969/22-17-02-5 está marcado como vivo y como perdido.', f_note)
R.merge_cells('A13:F13')
# Liverpool por estado
put(R, 15, 1, 'Cotejo Liverpool por estado', Font(name=ARIAL, bold=True))
for i, (lab, col) in enumerate((('Vivos', 'M'), ('Ganados', 'N'), ('Perdidos', 'O'))):
    put(R, 16 + i, 1, lab)
    put(R, 16 + i, 3, "=COUNTIF('Cotejo Liverpool'!${0}${1}:${0}${2},\"X\")".format(col, lv_first, lv_last))
# Archivo muerto por caja (recreado de «Resumen por caja»)
rc = mw['Resumen por caja']
put(R, 20, 1, rc['A1'].value, Font(name=ARIAL, bold=True))
for i, h in enumerate([rc['A3'].value, rc['B3'].value, rc['C3'].value, rc['D3'].value]):
    c = put(R, 21, i + 1, h, f_head); c.fill = fill_head
for k, caja in enumerate(range(1, 8)):
    rr = 22 + k
    put(R, rr, 1, caja)
    put(R, rr, 2, "=COUNTIF('Archivo muerto'!$K${0}:$K${1},A{2})".format(am_first, am_last, rr))
    put(R, rr, 3, "=COUNTIFS('Archivo muerto'!$K${0}:$K${1},A{2},'Archivo muerto'!$T${0}:$T${1},\"<>\")".format(am_first, am_last, rr))
    put(R, rr, 4, "=COUNTIFS('Archivo muerto'!$K${0}:$K${1},A{2},'Archivo muerto'!$S${0}:$S${1},\"POSIBLE ACTIVO\")".format(am_first, am_last, rr))
put(R, 29, 1, rc['A11'].value, Font(name=ARIAL, bold=True))
for col in 'BCD':
    put(R, 29, 'ABCD'.index(col) + 1, '=SUM({0}22:{0}28)'.format(col), Font(name=ARIAL, bold=True))
put(R, 30, 1, rc['A13'].value, f_note)
# Pendientes generales
pend = mw['Pendientes']
put(R, 32, 1, 'Pendientes generales', Font(name=ARIAL, bold=True))
PEND = [
    'Concentrado ID 5: resultado de la visita del 02/12/2026 a la Séptima Sala (acuerdo sobre el avalúo).',
    'Concentrado ID 6: confirmar envío, firma y presentación de las promociones de firmeza y copias certificadas.',
    'No laborales (TFJA): leer la sentencia del 2373/25-EPI-01-10 (09/11/2026) y los dos PDF del 17432/26.',
    'Cotejo acuses INDEP: diez acuses con sello en otro expediente; confirmar que llegaron o volver a presentar.',
    'Concentrado ID 12: descargar la ejecutoria (efectos y monto) y vigilar el informe de cumplimiento.',
    'Concentrado: decidir el destino de los ID 24, 25, 26, 29, 30, 33 y 34 (pendiente desde el 17/11/2026).',
    'No laborales (TFJA): confirmar si los folios 82701 y 82702 siguen vigentes y quién los lleva.',
    'Cotejo Liverpool: confirmar si el 27969/22-17-02-5 es vivo o perdido.',
    'Altas por confirmar: cinco decisiones (hoja «Altas por confirmar»).',
    'Correo y Drive del despacho no conectados en esta revisión: las novedades que solo consten ahí no están incorporadas.',
]
k = 33
for p in PEND:
    put(R, k, 1, '• ' + p); R.merge_cells(start_row=k, start_column=1, end_row=k, end_column=6); k += 1
put(R, k + 1, 1, pend['A1'].value + ' (Archivo muerto, catálogo del 28/09/2026)', Font(name=ARIAL, bold=True)); k += 2
for rr in range(3, 8):
    put(R, k, 1, pend.cell(rr, 1).value); R.merge_cells(start_row=k, start_column=1, end_row=k, end_column=6); k += 1
for i, w in enumerate([34, 24, 12, 18, 18, 22]):
    R.column_dimensions[get_column_letter(i + 1)].width = w

for s in wb.worksheets:
    s.sheet_view.showGridLines = False
wb.save(OUT)
json.dump({'bitacora': BIT, 'altas': ALTAS, 'rows': {'concentrado': [conc_first, conc_last], 'no_laborales_tfja': [nl_first, nl_last],
           'cotejo_liverpool': [lv_first, lv_last], 'cotejo_acuses_indep': [ac_first, ac_last], 'archivo_muerto': [am_first, am_last]}},
          open(OUT + '.meta.json', 'w'), ensure_ascii=False, indent=1, default=str)
print('ok', OUT)
