#!/usr/bin/env python3
"""Construye «Expedientes TFCA y San Lázaro» v5 (08/12/2026) a partir de la v4 (bf90cf2ccc6d).

Uso: python3 construir_v5.py <v4.xlsx> <salida.xlsx> <mapa.json>
El mapa registra, por cada celda de la v5, de qué celda de la v4 viene y, si cambió, la fuente del cambio.
"""
import copy
import datetime
import json
import sys

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.hyperlink import Hyperlink

V4, SALIDA, MAPA = sys.argv[1:4]
wb = openpyxl.load_workbook(V4)
E4, B4, A4, T4, C4, F4 = (wb[n] for n in ("Estado al 02-12-2026", "Bitácora de visitas", "Amparos",
                                         "Boletín TFCA", "Cobertura del Boletín", "Fuera de la tabla"))

# ---------- estilos (los mismos de la v4) ----------
ARIAL = Font(name="Arial", size=10)
NEGRA = Font(name="Arial", size=10, bold=True)
TITULO = Font(name="Arial", size=14, bold=True)
ENCAB = Font(name="Arial", size=10, bold=True, color="FFFFFF")
ENLACE = Font(name="Arial", size=10, color="0563C1", underline="single")
LADO = Side(style="thin", color="BFBFBF")
BORDE = Border(left=LADO, right=LADO, top=LADO, bottom=LADO)
AZUL = PatternFill("solid", fgColor="1F3A5F")
AMARILLO = PatternFill("solid", fgColor="FFF2CC")
VERDE = PatternFill("solid", fgColor="E2EFDA")
ROJO = PatternFill("solid", fgColor="FCE4D6")
ARRIBA = Alignment(vertical="top", wrap_text=True)
CENTRO = Alignment(vertical="center", wrap_text=True)
FECHA = "dd/mm/yyyy"

mapa = []  # {hoja, celda, de, cambio, fuente, antes}


def fecha(txt):
    d, m, a = txt.split("/")
    return datetime.date(int(a), int(m), int(d))


def hoja(nombre, titulo, nota, encabezados, anchos, despues_de=None, alto_nota=48):
    ws = wb.create_sheet(nombre)
    ws["A1"] = titulo
    ws["A1"].font = TITULO
    ws["A2"] = nota
    ws["A2"].font = ARIAL
    ws["A2"].alignment = ARRIBA
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(encabezados))
    ws.row_dimensions[2].height = alto_nota
    for i, (h, w) in enumerate(zip(encabezados, anchos), 1):
        c = ws.cell(4, i, h)
        c.font, c.fill, c.border, c.alignment = ENCAB, AZUL, BORDE, CENTRO
        ws.column_dimensions[L(i)].width = w
    ws.row_dimensions[4].height = 30
    ws.freeze_panes = "B5"
    ws.sheet_view.zoomScale = 90
    return ws


def pon(ws, fila, col, valor, de=None, fuente=None, antes=None, enlace=None, relleno=None):
    c = ws.cell(fila, col, valor)
    c.font, c.border, c.alignment = ARIAL, BORDE, ARRIBA
    if isinstance(valor, datetime.date):
        c.number_format = FECHA
    if isinstance(valor, str) and "[EN BLANCO" in valor:
        c.fill = AMARILLO
    if relleno:
        c.fill = relleno
    if enlace:
        c.hyperlink = enlace
        c.font = ENLACE
    reg = {"hoja": ws.title, "celda": c.coordinate, "de": de}
    if antes is not None or (de is None and valor not in (None, "")):
        reg.update(cambio=True, fuente=fuente, antes=antes)
        assert fuente, "cambio sin fuente en %s!%s" % (ws.title, c.coordinate)
    mapa.append(reg)
    return c


def cierra(ws, ncols, ultima):
    ws.auto_filter.ref = "A4:%s%d" % (L(ncols), ultima)
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = "4:4"
    ws.page_margins.left = ws.page_margins.right = 0.4
    ws.page_margins.top = ws.page_margins.bottom = 0.5


# ---------- fuentes citadas ----------
CP = "Control del licenciado (revisado el 07/12/2026)"
R03 = "Reporte de Emi de la visita del 03/12/2026"
VAC = "dicho en la Sexta Sala el 19/11/2026"
BOL = "Boletín TFCA 7824 a 7827 (02 al 07/12/2026), leídos completos: sin publicaciones de los 14 asuntos"
F1026 = "Fotos del expediente del 20/10/2026 (187), ordenadas e inventariadas el 07/12/2026"
F1156 = "Fotos del expediente del 20/10/2026 (84), ordenadas e inventariadas el 07/12/2026"
F929 = "Fotos del cuaderno 50286/26 del 02/12/2026 (112), ordenadas e inventariadas el 07/12/2026"
F1023 = "Fotos del expediente 1023/15 en el DT 1110/2026, del 03/12/2026 (89); PDF de 203 págs."
F927 = "Fotos del 03/12/2026 (47): sentencia del DT 1131/2025, constancia SISE y oficio C.565/2026"
INF = "Informe del folio 74933 (despacho, creado el 04/12/2026)"
DIC = "Dictamen del despacho del 01/12/2026 (DT 473/2025)"
AUD = "Auditoría de la carpeta maestra de Drive «INDEP · Expedientes Castorena» (08/12/2026)"
DIAG = "Diagnóstico de la v4 (reestructura, sin dato nuevo)"
EMI = "Emi, 07/12/2026"
DRIVE = "https://drive.google.com/drive/folders/"

SALAS = {  # expediente: (Sala y piso, orden)
    "1026/15": "1.ª Sala · piso 3", "4903/14": "1.ª Sala · piso 3", "1601/16": "1.ª Sala · piso 3",
    "4801/04": "2.ª Sala · piso 4", "4862/04": "2.ª Sala · piso 4", "1156/14": "2.ª Sala · piso 4",
    "1028/15": "3.ª Sala · piso 5", "927/17": "3.ª Sala · piso 5", "929/17": "5.ª Sala · piso 7",
    "1023/15": "6.ª Sala · piso 8", "1024/15": "7.ª Sala · piso 9", "1033/15": "8.ª Sala · piso 10",
    "256/17": "8.ª Sala · piso 10", "2638/16": "8.ª Sala · piso 10",
}
ORDEN = list(SALAS)
CARPETA = {
    "1026/15": ("1UxOCc4OpZWZ6lL1o-XQmecwPMAepfGrd", "Carpeta en Drive: carátula y PDF ordenado (157 págs., en 3 partes; fotos del 20/10/2026)."),
    "4903/14": ("1aPXFaAnd-P93BHzzHxxH6qHDO0luAw1P", "Carpeta en Drive: solo carátula. Sin fotos del expediente."),
    "1601/16": ("1ke7OjHwhgbWLwk8n9h7WotGk1OkSQpab", "Carpeta en Drive: solo carátula. Sin fotos del expediente."),
    "4801/04": ("1PzG_Q_4sZJPZLtvrEblZGYbB6CS_f3iz", "Carpeta en Drive: solo carátula. Sin fotos del expediente."),
    "4862/04": ("1JafWigpteBtiMJ9EoIC8rZD33KQM5SN_", "Carpeta en Drive: solo carátula. Sin fotos del expediente."),
    "1156/14": ("1J4QJGdQhfS9j2R1-w-LTZ7B4XuhHkFJ8", "Carpeta en Drive: carátula y PDF ordenado (78 págs.; fotos del 20/10/2026)."),
    "1028/15": ("1vP1hL6nhd_6K6c8yNa64sHFEymf6ZzR6", "Carpeta en Drive: solo carátula. Sin fotos del expediente."),
    "927/17": ("1fYZ9fd_0b3YJhrqEGzf8KYEOtmkz1fE5", "Carpeta en Drive: carátula y PDF de la sentencia del DT 1131/2025, la constancia SISE y el oficio C.565/2026 (47 págs.; fotos del 03/12/2026). Faltan demanda, contestación y laudo de 20/05/2025."),
    "929/17": ("1EPuroK24gNq8opKWmLNwcT7nL_lwaT3e", "Carpeta en Drive: carátula y PDF del cuaderno de amparo 50286/26 (111 págs.; fotos del 02/12/2026)."),
    "1023/15": ("1eQXbWnfDgE2eIEtrFDXV8OC808ItcSJ4", "Carpeta en Drive: carátula y PDF del expediente laboral consultado en el DT 1110/2026 (203 págs., en 3 partes; fotos del 03/12/2026). El cuaderno 60982/26 (102 págs.) está en la carpeta de Emi «1024/15 CUADERNILLO INDEP»."),
    "1024/15": ("1U_Igk1qsfAbjVOxUDhL2Hh-JOEcQQiaD", "Carpeta en Drive: solo carátula. Sin fotos del expediente."),
    "1033/15": ("1zkeTwX-b7cekvLuuZ7ZCKPfS02r6wulr", "Carpeta en Drive: carátula y PDF ordenado (82 págs.; fotos del 27/11/2026). Falta el laudo de 07/07/2021."),
    "256/17": ("1UrHMxrFCFEpalpyNouIVv7RqyGPAkrO0", "Carpeta en Drive: carátula y PDF ordenado (275 págs., fojas 784 a 1011; fotos del 27/11/2026)."),
    "2638/16": ("1yoUvqp76tXmNK4gA1WhGGIHAqVN4XBe2", "Carpeta en Drive: solo carátula. Sin fotos del expediente."),
}

# =====================================================================
# 1. ESTADO POR EXPEDIENTE
# =====================================================================
fila4 = {E4.cell(r, 1).value: r for r in range(6, 26) if E4.cell(r, 2).value}
assert sorted(fila4) == sorted(ORDEN), fila4
g = lambda exp, col: E4["%s%d" % (col, fila4[exp])].value
SINPUB = "Sin publicaciones del 01/09 al 01/12/2026."
SINPUB5 = "Sin publicaciones del 01/09 al 07/12/2026."

# campo: (texto nuevo, fuente del cambio). Lo que no aparece aquí se copia de la v4.
OV = {
 "1026/15": {
  "donde": ("Primera Sala, Secretaría General Auxiliar. El cuaderno de amparo 11020/2026 probablemente sigue en la Sala (al 02/12/2026 no aparecía en SISE); por confirmar.", DIAG),
  "estado": ("Instrucción cerrada el 29/10/2019. Laudo de 25/11/2024, absolutorio. Amparo directo DT 473/2025 (9.º TCC del Trabajo, sesión de 14/01/2026): concedió para reconocer la antigüedad del 16/09/1985 al 30/06/2003 y los proporcionales de enero y febrero de 2014. Laudos en cumplimiento de 10/04/2026 y 10/08/2026; el de 10/08/2026 absuelve de la pensión y condena al reconocimiento de antigüedad y al pago de aguinaldo, vacaciones y prima vacacional, y se tuvo por cumplido el 04/09/2026. Nuevo amparo del actor contra el laudo de 10/08/2026, presentado en la Sala el 08/09/2026 (cuaderno 11020/2026), con un solo concepto sobre el salario base del cálculo; la Sala lo tramitó el 29/09/2026.", F1026 + "; " + DIC),
  "apersonado": ("Por confirmar · escrito sellado el 14/10/2026, sin acuerdo conocido", DIAG),
  "apers": ("Escrito sellado el 14/10/2026. El 20/10 dijeron «checar el viernes si ya fue acordado». No consta en las fotos del 20/10 ni hay publicación en el Boletín que lo acuerde (revisado 01/09 al 07/12/2026). El licenciado espera esta semana la notificación del acuerdo de personalidad (07/12). Hay otro apersonamiento fechado el 01/12/2026; su presentación no consta. Copia certificada del poder: No aplica todavía.", CP + "; " + BOL),
  "amparo": ("Cuaderno TFCA 11020/2026: amparo directo del actor contra el laudo de 10/08/2026. Boletín 7782 (30/09/2026): «se admite demanda de amparo» (acuerdo de la Sala de 29/09). Boletín 7806 (05/11/2026): «se notifica demanda de amparo al tercero interesado» FOPESIBAN. El INDEP no figura. Búsqueda en SISE del 02/12/2026: no aparece en ningún Tribunal Colegiado del Trabajo del Primer Circuito (17 tribunales, amparos directos 880 a 1259 de 2026). Lo más probable es que el cuaderno siga en la Sala. Colegiado y número DT: [EN BLANCO — falta conseguirlo]; el licenciado lo ubica en el 9.º TCC, sin confirmar. Antecedente concluido: DT 473/2025 del 9.º TCC (cuaderno 10260/2025).", F1026 + "; " + CP),
  "volver": ("Visita pendiente: al 01/12 Emi aún no iba a la Primera Sala y no hay registro posterior. Las Salas salen de vacaciones el 15/12/2026 (" + VAC + ").", DIAG),
  "pendiente": ("Preguntar en la Primera Sala si el cuaderno 11020/2026 ya se remitió al Colegiado, a cuál y con qué número; si ya se acordó el escrito del 14/10. Pedir la constancia de notificación a FOPESIBAN y las fojas 1000 a 1018 y 1024 a 1046, que no están en las fotos. En la Oficina de Correspondencia Común de los Colegiados o en SISE: ubicar el amparo y su número DT.", F1026 + "; " + CP),
  "fuentes": ("Informe del licenciado al INDEP (30/11/2026); mensajes del licenciado 26/11 y 01/12; tabla de visitas 20/10; Boletín TFCA. " + F1026 + "; " + DIC + "; " + CP + ".", DIAG),
 },
 "4903/14": {
  "donde": ("Expediente en el Tercer Tribunal Colegiado en Materia de Trabajo (San Lázaro), DT 1151/2025, ponencia B. Lo tiene el Lic. Enrique, secretario proyectista (dicho el 03/12/2026). En la Sala: Secretaría General Auxiliar.", R03 + "; " + CP),
  "trata": ("Nivelación de pensión (materia del laudo de 11/02/2025, según la ficha SISE del DT 1151/2025). Prestaciones y hechos: [EN BLANCO — falta conseguirlo]", "Ficha SISE del DT 1151/2025 (02/12/2026), ya citada en la v4 en «Amparo relacionado»"),
  "estado": (None, R03),  # se arma abajo: v4 + frase
  "apersonado": ("Por confirmar · presentado el 07/12/2026 en el Colegiado, sin acuerdo conocido", CP),
  "apers": ("En el Colegiado (DT 1151/2025): apersonamiento del INDEP presentado el 07/12/2026, según el control del licenciado; el acuse está por agregar y el acuerdo, por confirmar. Antes, el licenciado pidió (26/11) firmar el escrito pendiente y tratar de comparecer por vía electrónica; el escrito lo firma él. En la Sala: sin dato.", CP),
  "volver": ("San Lázaro: tercera semana de enero de 2027, con el Lic. Enrique, para ver si ya se listó (dicho el 03/12/2026). La indicación anterior, del 21/10, era la segunda semana de diciembre.", R03 + "; " + CP),
  "pendiente": ("En San Lázaro: si ya se listó y si se acordó el apersonamiento del 07/12. Revisar en el portal las partes del amparo (encargo del licenciado, 07/12). Falta conseguir: el laudo de 11/02/2025, de qué trata el juicio y quién presentó el escrito que se glosó por extemporáneo en 2025.", R03 + "; " + CP),
  "fuentes": ("Tabla de visitas 20 y 21/10; tabla del licenciado; SISE (02/12/2026). " + R03 + "; " + CP + ".", DIAG),
 },
 "1601/16": {
  "donde": ("Archivo de Concentración (dicho en la Primera Sala el 20/10/2026). El licenciado lo confirma en archivo (07/12).", CP),
  "apersonado": ("Por confirmar · sin dato", DIAG),
  "pendiente": ("Causa de conclusión y última actuación: pedir copia de la última actuación. El licenciado no marca acción procesal; documentar la causa si el INDEP la pide (07/12).", CP),
  "fuentes": ("Tabla de visitas 20/10. " + CP + ".", DIAG),
 },
 "4801/04": {
  "donde": ("Segunda Sala. Nunca se ha visitado; área y mesa: no constan.", DIAG),
  "apersonado": ("Por confirmar · presentado el 07/12/2026, sin acuerdo conocido", CP),
  "apers": ("Apersonamiento presentado el 07/12/2026, según el control del licenciado (preparado el 01/12, versión para firma autógrafa). Acuerdo: por confirmar. En el SIJ el folio 81652 aparece como 6049/20, con tres homónimos: confirmar que el escrito quedó en el 4801/04. Nunca se ha visitado en la Sala.", CP),
  "volver": ("Visita pendiente (Segunda Sala). Las Salas salen de vacaciones el 15/12/2026 (" + VAC + ").", DIAG),
  "pendiente": ("Nueva resolución de liquidación dictada en cumplimiento (posterior a junio de 2024), su monto y su notificación al INDEP; si hay requerimiento de pago; si ya se pagó. Confirmar que el apersonamiento del 07/12 quedó en el 4801/04.", CP),
  "fuentes": ("SISE (fichas y sentencias leídas completas el 02/12/2026); informe del licenciado (30/11/2026). " + CP + ".", DIAG),
 },
 "4862/04": {
  "donde": ("Segunda Sala, Unidad Técnica; «está en proyecto» (20/10/2026).", DIAG),
  "apersonado": ("Por confirmar · presentado, no acordado al 19/11/2026", DIAG),
 },
 "1156/14": {
  "donde": ("Segunda Sala, Archivo de Sala (expediente fotografiado ahí el 20/10/2026).", DIAG),
  "trata": ("Jubilación conforme a las Condiciones Generales de Trabajo del sistema Banrural y otras prestaciones (demanda de 21/02/2014).", F1156),
  "estado": ("Laudo de 19/06/2018, absolutorio y firme: el incidente de nulidad del actor fue infundado (21/02/2019) y nadie promovió amparo directo. Expediente enviado al archivo (acuerdos de 19/03/2019 y 03/03/2021). Último asiento fotografiado: 20/01/2023. Después hubo acuerdo de 26/10/2026 («ténganse por hechas las manifestaciones»), sin leer.", F1156),
  "apersonado": ("Por confirmar · no aparece apersonado en las fotos del 20/10/2026", F1156),
  "apers": ("El INDEP no aparece apersonado en las fotos del 20/10/2026 (último asiento: 20/01/2023). El acuerdo de 26/10/2026 («ténganse por hechas las manifestaciones») es posterior a las fotos; no se sabe quién presentó las manifestaciones ni si es nuestro escrito.", F1156),
  "amparo": ("Amparo indirecto 812/2018 (cuaderno 20323/2018), promovido por Banrural por la omisión de dictar laudo: concedido el 29/05/2018 y cumplido con el laudo. Concluido. Ninguno vivo conocido.", F1156),
  "volver": ("Visita pendiente (Segunda Sala). Las Salas salen de vacaciones el 15/12/2026 (" + VAC + ").", DIAG),
  "pendiente": ("Acuerdo de 26/10/2026 completo: quién promovió, qué determinó, si da vista o término. Fecha de la última promoción de parte (encargo del licenciado, 07/12). Actuaciones posteriores a enero de 2023.", F1156 + "; " + CP),
  "fuentes": ("Tabla de visitas 20/10; Boletín TFCA. " + F1156 + "; " + CP + ".", DIAG),
 },
 "1028/15": {
  "donde": ("Tercera Sala, Archivo de Sala (20/10/2026). Audiencias en la mesa de la Lic. Alejandra Ortiz Castro (Boletín 7814).", DIAG),
  "apersonado": ("Por confirmar · presentado, no acordado al 19/11/2026", DIAG),
  "apers": ("20/10: «se solicitará para que se turne acuerdo; 4 semanas para acordar». 19/11: pasar en semana y media para ver si ya fue acordado. Hay otro apersonamiento preparado el 01/12/2026; su presentación está por confirmar.", CP),
  "pendiente": ("Acta de la audiencia de 19/11/2026; si se presentó la testigo; si se declaró desierta alguna prueba; nueva fecha; actuaciones posteriores al 08/07/2024; si ya se acordó el escrito. El licenciado pidió el acuerdo en la Sala (07/12).", CP),
  "fuentes": ("Informe del licenciado (30/11/2026); tabla de visitas 20/10; apuntes 19/11; Boletín TFCA. " + CP + ".", DIAG),
 },
 "927/17": {
  "donde": ("Tercera Sala (Secretaría General Auxiliar). La Sala recibió el 18/11/2026 la ejecutoria y el expediente en dos cuadernos (oficio C.565/2026). El nuevo laudo está «en proyecto» (dicho en la Sala el 03/12/2026).", F927 + "; " + R03),
  "estado": (None, F927 + "; " + R03),
  "apersonado": ("Sí en el Colegiado (acuerdo de 27/10/2026) · por confirmar en la Sala", DIAG),
  "amparo": ("DT 1131/2025, 8.º TCC Trabajo, ponencia C: resuelto el 29/10/2026, ampara para efectos; en cumplimiento ante la Tercera Sala. Referencia TFCA 30736/2025.", "Sentencia y ficha SISE, ya citadas en la v4 en «Estado procesal»"),
  "volver": ("Tercera Sala: preguntar si ya se firmó el nuevo laudo. Vigilar el Boletín y SISE.", R03),
  "pendiente": ("En la Tercera Sala: si ya se firmó el nuevo laudo; si el INDEP está apersonado en el expediente laboral y con qué domicilio (encargo del licenciado, 07/12). Vigilar que el nuevo laudo resuelva aguinaldo e indemnización del art. 117 de las CGT. Confirmar el folio: un documento dice 76955; el control, 76995.", R03 + "; " + CP),
  "fuentes": ("Sentencia DT 1131/2025 leída completa (49 págs.) y ficha SISE (02/12/2026); tabla de visitas 20 y 21/10; tabla del licenciado. " + F927 + "; " + R03 + "; " + CP + ".", DIAG),
 },
 "929/17": {
  "actor": ("Galán Gaspariano Pedro Félix (la carátula del cuaderno 50286/26 y el Boletín 7822 escriben «Gasparino»)", F929),
  "demandado": ("Banrural, S.N.C. (en liquidación), a través del SAE, hoy INDEP", F929),
  "donde": ("Quinta Sala, Secretaría General Auxiliar: ahí está el cuaderno de amparo 50286/26 (fotografiado el 02/12/2026). El expediente está en el Primer Tribunal Colegiado en Materia de Trabajo (DT 346/2026): la Sala reservó acordar otros escritos hasta que el Colegiado lo devuelva (acuerdo de 20/04/2026).", F929),
  "trata": ("Reinstalación por despido que el actor ubica el 28/12/2016, antigüedad desde el 27/10/1988, jubilación conforme a las Condiciones Generales de Trabajo del sistema Banrural y otras prestaciones (demanda de 24/02/2017).", F929),
  "estado": ("Laudo de 09/02/2026 de la Quinta Sala, por unanimidad: el actor no acreditó su acción y se absuelve de todas las prestaciones (resolutivos PRIMERO y SEGUNDO). Amparo directo del actor DT 346/2026 del Primer TCC del Trabajo: demanda presentada en la Sala el 09/03/2026 (SISE registra 25/03/2026), admitido el 30/03/2026 (oficio 2681/2026), turnado el 12/05/2026 a la ponencia de la Mgda. Susana Casado García; sin sentencia.", F929),
  "apersonado": ("Sí en la Sala (acuerdo de 26/11/2026) · por confirmar en el Colegiado", F929),
  "apers": ("Escrito del Lic. Castorena de 13/10/2026, recibido el 14/10/2026 (promoción 111229). Acuerdo de 26/11/2026, notificado por estrados el 30/11/2026: reconoce su personalidad como apoderado del INDEP, tiene por autorizados a los profesionistas y ordena devolver las copias certificadas previo acuse. Es el asiento «apoderados titular demandado» del Boletín del 30/11/2026. Copia certificada del poder: no consta si ya se recogió. En el Colegiado: por confirmar si el INDEP está reconocido como tercero interesado.", F929),
  "amparo": ("DT 346/2026, 1.er TCC Trabajo (confirmado en SISE el 02/12/2026 y con el oficio 2681/2026 del cuaderno; el 3046/2026 no existe). Cuaderno TFCA 50286/26. Quejoso: el actor.", F929),
  "pendiente": ("En San Lázaro, en enero: fecha de sesión y si el INDEP está reconocido como tercero interesado. En la Quinta Sala: fecha en que se notificó al tercero la admisión del amparo. Nota: el control INDEP conserva «Tercera» como Sala de origen y desde su versión 30 (08/12/2026) anota que el expediente está en la Quinta Sala, como dicen el laudo, el cuaderno, SISE y el Boletín.", F929 + "; control INDEP v30 (entrega 68, 08/12/2026)"),
  "fuentes": ("Tabla de visitas 20 y 21/10; Boletín TFCA; SISE (02/12/2026). " + F929 + "; " + CP + ".", DIAG),
 },
 "1023/15": {
  "actor": ("Faustinos Ramírez Rogelio Alfonso (el Boletín también escribe «Alonso»; la carátula de Drive y el dictamen lo escriben «Alfonso Rogelio»: orden por confirmar contra la demanda)", "Cruce con el Drive del trabajo (08/12/2026)"),
  "donde": ("Expediente laboral en el Tercer Tribunal Colegiado en Materia de Trabajo (DT 1110/2026); ahí lo fotografió Emi el 03/12/2026. El cuaderno de amparo 60982/26 está en la Sexta Sala, Mesa 6 de amparos.", F1023),
  "estado": (None, INF + "; " + CP + "; " + EMI),
  "apersonado": ("Sí en el Colegiado (reconocido el 02/12/2026) · por confirmar en la Sala", INF),
  "apers": ("En el Colegiado (DT 1110/2026): el INDEP se apersonó el 01/12/2026; el Tribunal reconoció su personalidad y le dio acceso electrónico el 02/12/2026. En la Sala: escrito del 14/10/2026 sin acuerdo conocido. 20/10: «volver en 3 semanas para ver si se acordó». 19/11: pasar la 1.ª semana de diciembre para ver si ya fue acordado.", INF),
  "amparo": (None, F1023 + "; " + R03),
  "volver": ("El plazo que el licenciado fijó para el viernes 04/12/2026 ya pasó: los alegatos y el amparo adhesivo del INDEP se presentaron (03/12 según el control del licenciado, acuse 13668424/2026; 04/12 en la Oficialía General y 05/12 en el Tribunal Colegiado, en línea, según Emi; fecha por confirmar con el acuse). Sigue el turno a ponencia: la carátula del Colegiado trae la nota «turnar 8/dic/26». El amparo directo propio del INDEP está en la hoja «Amparos».", CP + "; " + EMI + "; " + F1023),
  "pendiente": ("En el Colegiado o en SISE: el acuerdo que recae a los alegatos y al adhesivo, si reconoce al licenciado y si ya se turnó a ponencia. En la Sexta Sala: el acuerdo del escrito del 14/10. Foto nítida de la p. 36 del laudo. Encargo del licenciado (07/12): revisar las actas de 2023 y 2024 por un posible cambio de domicilio.", CP),
  "fuentes": (None, DIAG),
 },
 "1024/15": {
  "donde": ("Séptima Sala, Unidad Técnica.", DIAG),
  "apersonado": ("Por confirmar · sin dato", DIAG),
  "pendiente": ("Qué se sobreseyó el 18/11/2026 y a petición de quién; qué resolvió la revocación de poder del 07/10/2026; estado de la ejecución de la liquidación de 22/11/2023 (monto, requerimiento de pago). El licenciado pidió los acuerdos en la Sala (07/12). Del 1024/15 no hay fotos: la carpeta de Drive «1024/15 CUADERNILLO INDEP» contiene el cuaderno del 1023/15.", CP + "; cruce con el Drive del trabajo (08/12/2026)"),
  "fuentes": ("Sentencia AI 203/2024 y ejecutoria QT 102/2024 (leídas completas el 30/11); SISE; Boletín TFCA; apuntes 19/11. " + CP + ".", DIAG),
 },
 "1033/15": {
  "actor": ("Davidovich Hernández Alexis (la Sala escribe «Alexi»)", "Fotos del expediente del 27/11/2026 (carátula), inventariadas el 07/12/2026"),
  "donde": ("Octava Sala, Archivo de Sala. Asunto concluido.", DIAG),
  "apersonado": ("Sí (acuerdo de 13/11/2026, foja 724)", DIAG),
  "apers": (None, "Contradicción interna de la v4 («Estado» I23 contra «Bitácora» fila 40); no resuelta"),
  "pendiente": ("Fotografiar o pedir copia del laudo de 07/07/2021 (resolutivos: si absolvió o condenó) y del proveído de 21/09/2021 que mandó archivar; con eso se cierra el asunto en el SIJ. El licenciado pidió el acuerdo «autorizan apoderados» (07/12). Confirmar que se recogió la copia certificada del poder.", CP),
  "fuentes": (None, DIAG),
 },
 "256/17": {
  "donde": ("Octava Sala, Archivo de Sala. Asunto concluido.", DIAG),
  "apersonado": ("Sí (acuerdo de 23/10/2026, foja 1011)", DIAG),
  "apers": (None, "Contradicción interna de la v4 («Estado» I24 contra «Bitácora» fila 40); no resuelta"),
  "pendiente": (None, CP),
  "fuentes": (None, DIAG),
 },
 "2638/16": {
  "donde": ("Octava Sala, Mesa 8 de amparos (referencia de 10/10/2022). En digitalización (dicho el 19/11/2026).", DIAG),
  "apersonado": ("Por confirmar · sin dato", DIAG),
  "pendiente": ("¿Ya salió de digitalización? Última actuación; si se acordó el escrito. Número del amparo terminado en 2021 y materia del juicio.", "Reporte maestro del 08/12/2026 (guion de visita)"),
 },
}
# textos que parten de la v4 y solo agregan o sustituyen una parte
t = g("4903/14", "F")
OV["4903/14"]["estado"] = (t + " El 03/12/2026 seguía en la ponencia, sin listar.", OV["4903/14"]["estado"][1])
t = g("927/17", "F")
viejo = "Requerimiento de cumplimiento a la Sala de 17/11/2026. Recepción de la ejecutoria y proyecto del nuevo laudo: [EN BLANCO — falta conseguirlo]"
assert viejo in t
OV["927/17"]["estado"] = (t.replace(viejo, "Requerimiento de cumplimiento a la Sala de 17/11/2026 (oficio C.565/2026), que la Sala recibió el 18/11/2026 con el expediente en dos cuadernos. El 03/12/2026 dijeron en la Sala que el nuevo laudo está en proyecto."), OV["927/17"]["estado"][1])
t = g("1023/15", "F")
viejo = "sin sentencia. El INDEP no figura como parte en el amparo."
assert t.endswith(viejo)
OV["1023/15"]["estado"] = (t[:-len(viejo)] + "sin sentencia. El INDEP no figuraba como parte: se apersonó el 01/12/2026 y el Colegiado reconoció su personalidad el 02/12/2026. Alegatos y amparo adhesivo del INDEP presentados: el control del licenciado dice 03/12/2026 (acuse 13668424/2026); Emi dijo que fue el 04/12 en la Oficialía General y el 05/12 en el Tribunal Colegiado, en línea. La fecha queda por confirmar con el acuse. La carátula del Colegiado trae la nota «turnar 8/dic/26».", OV["1023/15"]["estado"][1])
OV["1023/15"]["amparo"] = (g("1023/15", "J") + " Otros, del expediente: AI 1559/2026 del Juzgado Cuarto de Distrito (del actor, por la omisión de dictar laudo; cumplido con el laudo) y AI 1629/2024 (del IMSS, contra una multa de la Sala).", OV["1023/15"]["amparo"][1])
OV["1023/15"]["fuentes"] = (g("1023/15", "N") + " " + F1023 + "; " + INF + "; " + CP + ".", DIAG)
COPIA = " Copia certificada del poder: la v4 la daba por recogida el 01/12/2026 («%s»), pero la bitácora registra que ese día no se entregó y que había que volver el jueves 03/12. Por confirmar si ya se recogió."
OV["1033/15"]["apers"] = (g("1033/15", "H") + COPIA % g("1033/15", "I"), OV["1033/15"]["apers"][1])
OV["256/17"]["apers"] = (g("256/17", "H") + COPIA % g("256/17", "I"), OV["256/17"]["apers"][1])
OV["256/17"]["pendiente"] = (g("256/17", "M") + " El licenciado pidió el acuerdo «devuélvase copia certificada» (07/12). Confirmar que se recogió la copia certificada del poder.", CP)
F27 = "Fotos del expediente del 27/11/2026, reordenadas e inventariadas el 07/12/2026"
OV["1033/15"]["fuentes"] = (g("1033/15", "N") + " " + F27 + " (PDF nuevo de 82 págs. en la carpeta maestra); " + CP + ".", DIAG)
OV["256/17"]["fuentes"] = (g("256/17", "N") + " " + F27 + " (PDF nuevo de 275 págs. en la carpeta maestra); " + CP + ".", DIAG)

CAMPOS = [  # (clave, encabezado, ancho, columna v4)
    ("exp", "Expediente", 11, "A"), ("sala", "Sala y piso", 13, None), ("folio", "Folio SIJ / Turno", 13, "B"),
    ("actor", "Actor", 20, "C"), ("demandado", "Demandado", 20, "D"), ("donde", "Dónde está y con quién", 30, None),
    ("trata", "De qué trata", 32, "E"), ("estado", "Estado procesal acreditado", 46, "F"),
    ("apersonado", "Apersonado", 20, "G"), ("apers", "Apersonamiento: detalle, fecha y fuente (incluye copia certificada del poder)", 40, "H"),
    ("amparo", "Amparo relacionado", 36, "J"), ("boletin", "Última publicación en el Boletín TFCA", 36, "K"),
    ("volver", "Volver / recordatorio", 28, "L"), ("pendiente", "Pendiente: qué pedir", 42, "M"),
    ("digital", "Expediente digital (Drive)", 26, None), ("fuentes", "Fuentes", 34, "N"),
]
ES = hoja("Estado por expediente", "TFCA · Estado por expediente al 8 de diciembre de 2026",
          "Una fila por expediente (14 asuntos), en el orden del edificio: de la Primera Sala (piso 3) a la Octava (piso 10). "
          "«Apersonado»: verde, hay acuerdo que reconoce al licenciado; rojo claro, por confirmar. Amarillo: dato que falta conseguir. "
          "Las Salas salen de vacaciones el 15/12/2026 (dicho en la Sexta Sala el 19/11; no hay acuerdo publicado). "
          "Ninguna fecha de esta hoja es un plazo calculado: son fechas de actuaciones o las que dijo la Sala, el Colegiado o el licenciado. "
          "Corte del 08/12/2026: visitas del 02 y 03/12, fotos ordenadas el 07/12, control del licenciado del 07/12 y Boletín TFCA hasta el 07/12.",
          [c[1] for c in CAMPOS], [c[2] for c in CAMPOS], alto_nota=62)
for i, exp in enumerate(ORDEN):
    f = 5 + i
    r4 = fila4[exp]
    for j, (clave, _h, _w, col4) in enumerate(CAMPOS, 1):
        de = "Estado al 02-12-2026!%s%d" % (col4, r4) if col4 else None
        v4 = E4["%s%d" % (col4, r4)].value if col4 else None
        ov = OV.get(exp, {}).get(clave)
        relleno = enlace = None
        if clave == "sala":
            valor, fuente = SALAS[exp], "Banda de la hoja «Estado» de la v4 (fila de sección), convertida en columna"
        elif clave == "digital":
            valor, fuente, enlace = CARPETA[exp][1], AUD, DRIVE + CARPETA[exp][0]
        elif clave == "boletin" and v4.startswith(SINPUB):
            valor, fuente = v4.replace(SINPUB, SINPUB5), BOL
        elif clave == "apers" and not ov:
            valor, fuente = v4, None
            if clave == "apers" and g(exp, "I") not in ("No aplica",):
                raise AssertionError(exp)
        elif ov:
            valor, fuente = ov
        else:
            valor, fuente = v4, None
        if clave == "apersonado":
            relleno = VERDE if valor.startswith("Sí") else ROJO
        antes = v4 if (col4 and valor != v4) else None
        pon(ES, f, j, valor, de=de, fuente=fuente, antes=antes, enlace=enlace, relleno=relleno)
        if clave == "apers":  # la columna I de la v4 (copia certificada) se integra aquí
            mapa.append({"hoja": ES.title, "celda": ES.cell(f, j).coordinate, "de": "Estado al 02-12-2026!I%d" % r4,
                         "integrada": True, "antes": g(exp, "I")})
cierra(ES, len(CAMPOS), 4 + len(ORDEN))

# =====================================================================
# 2. BITÁCORA DE VISITAS
# =====================================================================
ENB = "Lo dicho en ventanilla: [EN BLANCO — Emi: anota qué te dijeron]"
filas = []
for r in range(5, B4.max_row + 1):
    if B4.cell(r, 2).value is None:
        continue  # banda de fecha
    vals = [B4.cell(r, c).value for c in range(1, 8)]
    lugar = vals[1]
    sede = "San Lázaro" if "TCC" in lugar else ("SISE (en línea)" if lugar.startswith("SISE") else "TFCA")
    filas.append({"fecha": fecha(vals[0]), "sede": sede, "v": vals, "r4": r})
assert len(filas) == 34
nuevas = [
 ("02/12/2026", "TFCA", "Quinta Sala · Sec. Gral. Auxiliar", "929/17",
  "Emi fotografió completo el cuaderno de amparo 50286/26: 112 fotos entre las 12:40 y las 12:53 h (demanda de amparo, laudo de 09/02/2026, cédulas, informe justificado, oficio 2681/2026 del Colegiado, escrito de apersonamiento y acuerdo de 26/11/2026). " + ENB,
  "Confirmados la Quinta Sala, el DT 346/2026, el laudo absolutorio y el apersonamiento del INDEP (acuerdo de 26/11/2026).",
  "Fecha en que se notificó al tercero la admisión del amparo.", F929 + "; PDF de 111 págs."),
 ("03/12/2026", "San Lázaro", "3.er TCC Trabajo, 1.er Circuito", "1023/15",
  "Emi consultó y fotografió el expediente laboral 1023/15 dentro del DT 1110/2026: 89 fotos entre las 12:07 y las 12:29 h (demanda inicial, actas de 2017, escrito de 23/10/2019 que señala Calle Alba 70, cédula 469 de 18/03/2021, AI 1559/2026 y constancia del amparo directo). La carátula trae la nota «turnar 8/dic/26». " + ENB,
  "Expediente fotografiado; PDF de 203 págs. con lo recibido después.",
  "Turno a ponencia; acuerdo de los alegatos y del adhesivo.", F1023),
 ("03/12/2026", "San Lázaro", "3.er TCC Trabajo, 1.er Circuito", "4903/14",
  "DT 1151/2025: sigue en la ponencia B; lo tiene el Lic. Enrique, secretario proyectista. Indicaron volver la tercera semana de enero.",
  "Sin listar.", "Tercera semana de enero de 2027.", R03 + "; " + CP),
 ("03/12/2026", "San Lázaro", "8.º TCC Trabajo, 1.er Circuito (lugar de las fotos por confirmar)", "927/17",
  "Fotos de la sentencia del DT 1131/2025 (fojas 50 a 72), de la constancia de captura en el SISE (foja 74) y del oficio C.565/2026 a la Tercera Sala: 47 fotos entre las 13:22 y las 13:26 h. " + ENB,
  "Sentencia completa con firmas; oficio de requerimiento de cumplimiento, recibido por la Sala el 18/11/2026.",
  "—", F927),
 ("03/12/2026", "TFCA", "Tercera Sala", "927/17",
  "Dijeron que el nuevo laudo, en cumplimiento del DT 1131/2025, está en proyecto.",
  "Cumplimiento en proyecto.", "Preguntar si ya se firmó el nuevo laudo.", R03 + "; " + CP),
]
for n in nuevas:
    filas.append({"fecha": fecha(n[0]), "sede": n[1], "v": [n[0]] + list(n[2:]), "r4": None})
filas.sort(key=lambda x: x["fecha"])  # estable: dentro del día se conserva el orden de registro
ENC_B = ["Fecha", "Sede", "Lugar", "Expediente", "Qué se hizo o qué dijeron (literal cuando hay apunte)", "Resultado",
         "Quedó pendiente / volver", "Fuente del registro"]
BI = hoja("Bitácora", "Bitácora de visitas · TFCA y San Lázaro",
          "Una fila por visita, en orden cronológico; dentro del mismo día, en el orden en que se registró. Los textos entre comillas son apuntes literales. "
          "Amarillo: falta que Emi anote lo que le dijeron. Las filas nuevas se agregan al final. Ninguna fila se borra.",
          ENC_B, [11, 12, 24, 16, 60, 34, 34, 32])
wb.remove(B4)
BI.title = "Bitácora de visitas"
NOTA40 = " Nota del 08/12: la v4 fecha esta fila el 01/12 (martes), pero «mañana jueves» apunta a que la visita fue el miércoles 02/12; fecha por confirmar. No hay registro de si la copia se recogió el 03/12."
for i, x in enumerate(filas):
    f = 5 + i
    v, r4 = x["v"], x["r4"]
    cols = [x["fecha"], x["sede"], v[1], v[2], v[3], v[4], v[5], v[6]]
    origen = ["A", None, "B", "C", "D", "E", "F", "G"]
    for j, (valor, col4) in enumerate(zip(cols, origen), 1):
        de = "Bitácora de visitas!%s%d" % (col4, r4) if (r4 and col4) else None
        antes = fuente = None
        if r4 is None:
            fuente = v[6]
        elif col4 is None:
            fuente = "Banda de fecha de la v4, convertida en columna"
        elif r4 == 40 and col4 == "F":
            antes, valor, fuente = valor, valor + NOTA40, "Contradicción interna de la v4 (diagnóstico, puntos 20 y 21)"
        elif col4 == "A":
            assert valor.strftime("%d/%m/%Y") == v[0]
        pon(BI, f, j, valor, de=de, fuente=fuente, antes=antes)
cierra(BI, 8, 4 + len(filas))

# =====================================================================
# 3. AMPAROS
# =====================================================================
SIT = {5: "Vivo", 11: "Sin identificar", 13: "Concluido"}
# fila v4: (órgano, número) separados a mano; el texto junto es el de la columna E de la v4
OYN = {
 6: ("Tercer Tribunal Colegiado en Materia de Trabajo del Primer Circuito", "DT 1110/2026"),
 7: ("[EN BLANCO — Colegiado] El licenciado lo ubica en el 9.º TCC, sin confirmar.", "[EN BLANCO — número DT]"),
 8: ("Octavo Tribunal Colegiado en Materia de Trabajo del Primer Circuito, ponencia C", "DT 1131/2025"),
 9: ("Tercer Tribunal Colegiado en Materia de Trabajo del Primer Circuito, ponencia B", "DT 1151/2025"),
 10: ("Primer Tribunal Colegiado en Materia de Trabajo del Primer Circuito, ponencia de la Mgda. Susana Casado García", "DT 346/2026"),
 12: ("[EN BLANCO]", "[EN BLANCO]"),
 14: ("Juzgado Séptimo de Distrito en Materia de Trabajo en la CDMX", "AI 1042/2022"),
 15: ("Octavo Tribunal Colegiado en Materia de Trabajo del Primer Circuito", "QT 65/2022"),
 16: ("Octavo Tribunal Colegiado en Materia de Trabajo del Primer Circuito", "RT 46/2023"),
 17: ("Juzgado Sexto de Distrito en Materia de Trabajo en la CDMX", "AI 1721/2023-I (con 1731/2023-I concentrado)"),
 18: ("Juzgado Tercero de Distrito en Materia de Trabajo en la CDMX", "AI 203/2024-III"),
 19: ("Décimo Primer Tribunal Colegiado en Materia de Trabajo del Primer Circuito", "QT 102/2024"),
 20: ("Juzgado Tercero de Distrito en Materia de Trabajo en la CDMX (Juez Gabriel Domínguez Barrios)", "AI 3298/2023-VIII"),
 21: ("Juzgado Sexto de Distrito en Materia de Trabajo en la CDMX", "AI 1431/2022-I"),
 22: ("Octavo Tribunal Colegiado en Materia de Trabajo del Primer Circuito", "DT 1134/2023"),
 23: ("Juzgado Séptimo de Distrito en Materia de Trabajo en la CDMX", "AI 165/2022"),
 25: ("Octavo Tribunal Colegiado en Materia de Trabajo del Primer Circuito", "DT 17/2024"),
 26: ("Juzgado Sexto de Distrito en Materia de Trabajo en la CDMX", "AI 693/2024-III y AI 701/2024-I"),
 27: ("[EN BLANCO]", "[EN BLANCO]"),
}
a = lambda r, col: A4["%s%d" % (col, r)].value
# cambios de contenido por fila v4: columna v4 -> (texto, fuente)
OA = {
 6: {
  "H": ("Admitido el 10/11/2026 (lista de 11/11/2026). El INDEP se apersonó el 01/12/2026 y el Colegiado reconoció su personalidad el 02/12/2026. Alegatos y amparo adhesivo del INDEP presentados (acuse 13668424/2026): el 03/12 según el control del licenciado; el 04/12 en la Oficialía General y el 05/12 en el Tribunal Colegiado, en línea, según Emi; fecha por confirmar con el acuse. Sin turno a ponencia al 02/12/2026; la carátula trae la nota «turnar 8/dic/26».", INF + "; " + CP + "; " + EMI + "; " + F1023),
  "I": (a(6, "I") + " 01/12: apersonamiento del INDEP. 02/12: el Colegiado reconoce su personalidad.", INF),
  "J": ("Valoración de la v4, anterior a los escritos: MUY ALTO. El plazo de alegatos o amparo adhesivo que el licenciado fijó para el viernes 04/12/2026 (art. 181 LA) ya pasó y ambos se presentaron (fecha por confirmar). El INDEP ya es parte reconocida. Por oportunidad, la demanda del actor parece en tiempo (último día) si se toma el 07/08/2026.", INF + "; " + CP),
  "K": ("Turno a ponencia. Confirmar el acuerdo que recae a los alegatos y al adhesivo y si reconoce al licenciado.", CP),
  "M": (a(6, "M") + "; " + INF + "; " + CP, DIAG),
 },
 7: {
  "G": ("Laudo en cumplimiento de 10/08/2026 (carátula del cuaderno; notificado al actor el 18/08/2026 según su demanda). Un solo concepto de violación, sobre el salario base del cálculo.", F1026),
  "H": ("Presentado en la Sala el 08/09/2026; la Sala lo tramitó el 29/09/2026 y ordenó correr traslado a FOPESIBAN. Probablemente todavía en la Sala: al 02/12/2026 no aparecía en SISE (amparos directos 880 a 1259/2026 de los 17 Colegiados del Trabajo).", F1026),
  "I": ("08/09/2026: demanda. " + a(7, "I"), F1026),
  "M": (a(7, "M") + "; " + F1026, DIAG),
 },
 8: {
  "H": (a(8, "H") + " El 03/12/2026 dijeron en la Sala que el nuevo laudo está en proyecto.", R03),
  "I": (a(8, "I")[:-1] + " (oficio C.565/2026), recibido por la Sala el 18/11/2026.", F927),
  "K": ("Tercera Sala: nuevo laudo en cumplimiento; preguntar si ya se firmó. El licenciado estima el informe de cumplimiento de la Sala hacia el 24/12/2026 o el 12/01/2027 (plazo de la autoridad; cómputo por verificar, no calculado aquí). Preparar defensa de fondo (retiro voluntario 2003, baja de 2014).", R03 + "; " + CP),
  "M": (a(8, "M") + "; " + F927 + "; " + R03, DIAG),
 },
 9: {
  "F": ("La actora (quejosa)", "Corrección: la actora es Julieta del Villar Pereyra (columna Actor de la misma fila)"),
  "H": (a(9, "H") + " El 03/12/2026 seguía en ponencia, sin listar; lo tiene el Lic. Enrique, secretario proyectista. Apersonamiento del INDEP presentado el 07/12/2026 según el control del licenciado (acuse por agregar).", R03 + "; " + CP),
  "J": ("MEDIO (valoración de la v4, cuando el escrito estaba pendiente de firma). El apersonamiento se presentó el 07/12/2026 según el control del licenciado.", CP),
  "K": ("San Lázaro, tercera semana de enero de 2027: ver si ya se listó y si se acordó el apersonamiento. Revisar en el portal las partes del amparo.", R03 + "; " + CP),
  "M": ("Hoja «San Lázaro»; SISE (02/12/2026); " + R03 + "; " + CP, DIAG),
 },
 10: {
  "F": ("El actor", F929),
  "G": ("Laudo absolutorio de 09/02/2026 de la Quinta Sala", F929),
  "H": (a(10, "H") + " En la Sala, el INDEP está apersonado (acuerdo de 26/11/2026).", F929),
  "I": ("Demanda presentada en la Sala el 09/03/2026; admitido el 30/03/2026 (oficio 2681/2026); turnado el 12/05/2026. 26/11/2026: la Quinta Sala reconoce la personalidad del licenciado (estrados del 30/11; es el asiento «apoderados titular demandado» del Boletín 7822).", F929),
  "K": ("San Lázaro, enero de 2027: fecha de sesión y si el INDEP está reconocido como tercero interesado. La Tabla Maestra del licenciado anota «se va a estudiar en enero» (texto truncado, sin fuente oficial). Quinta Sala: fecha en que se notificó al tercero la admisión.", F929 + "; " + CP),
  "M": (a(10, "M") + "; " + F929, DIAG),
 },
 14: {
  "I": (a(14, "I") + " Según el relato del propio Fideicomiso en su demanda (fotos IMG_3702 a 3704; lectura de años por confirmar): desechamiento 23/03/2022, sobreseimiento 31/03/2023 y revisión resuelta «el 6 de diciembre». Pidió que se repusiera el procedimiento para ser llamado al juicio; se sobreseyó porque no fue demandado en el origen.", "Fila 24 de «Amparos» de la v4 (mismo amparo, repetido): su texto se integra aquí"),
  "M": (a(14, "M") + "; fotos IMG_3702 a 3704 del expediente", "Fila 24 de «Amparos» de la v4"),
 },
}
ORDSIT = {"Vivo": 0, "Por presentar": 1, "Sin identificar": 2, "Concluido": 3}
amp, sit = [], None
for r in range(5, A4.max_row + 1):
    if A4.cell(r, 2).value is None:
        sit = SIT[r]
        continue
    if r == 24:
        continue  # repetida: se integra en la fila 14
    amp.append({"r4": r, "sit": sit, "exp": a(r, "A")})
# filas nuevas: (situación, exp, actor, tipo, cuaderno, órgano, número, quejoso, acto, estado, fechas, riesgo, siguiente, dónde, fuente)
NUEVOS = [
 ("Por presentar", "1023/15", "Faustinos Ramírez Rogelio Alfonso", "Amparo directo (propio del INDEP)", "—", "Se presentaría por conducto de la Sexta Sala", "Sin número (no presentado)",
  "El INDEP", "Condena subsidiaria del laudo de 23/06/2026 (resolutivo TERCERO)", "Borrador listo. No consta presentado.",
  "Fechas que da la fuente, no calculadas aquí: el informe al INDEP pide que el Instituto decida antes del 09/12 y propone presentar antes del 11/12; el licenciado fija su meta el 17/12 y estima el vencimiento el 22/12/2026, con el calendario del TFCA por verificar.",
  "El informe señala como riesgo principal la extemporaneidad: el laudo se notificó a Banrural el 30/09/2026 en Calle Alba 70.",
  "Decisión del INDEP y del licenciado; presentación por la Sexta Sala.", "Sexta Sala", CP + "; " + INF),
 ("Concluido", "1026/15", "Rojas Sahagún Roberto", "Amparo directo", "10260/2025", "Noveno Tribunal Colegiado en Materia de Trabajo del Primer Circuito", "DT 473/2025",
  "El actor", "Laudo absolutorio de 25/11/2024",
  "Concedido para reconocer la antigüedad del 16/09/1985 al 30/06/2003 y condenar a los proporcionales de enero y febrero de 2014. El laudo de 10/04/2026 se declaró incumplido; el de 10/08/2026 se tuvo por cumplido el 04/09/2026. Archivo el 30/10/2026.",
  "Demanda 24/02/2025; sesión 14/01/2026; engrose 22/01/2026.", "Ninguno. De su cumplimiento nace el amparo del cuaderno 11020/2026.", "—", "—", F1026 + "; " + DIC),
 ("Concluido", "1156/14", "Carrillo Ortiz Jorge", "Amparo indirecto", "20323/2018", "Juzgado Segundo de Distrito en Materia de Trabajo en la CDMX", "AI 812/2018",
  "Banrural", "Omisión de la Segunda Sala de dictar laudo", "Concedido el 29/05/2018 para que se dictara el laudo; cumplido con el laudo de 19/06/2018.",
  "Demanda 27/04/2018; admisión 02/05/2018; sentencia 29/05/2018.", "Ninguno.", "—", "—", F1156),
 ("Concluido", "1023/15", "Faustinos Ramírez Rogelio Alfonso", "Amparo indirecto", "—", "Juzgado Cuarto de Distrito en Materia de Trabajo en la CDMX", "AI 1559/2026",
  "El actor", "Omisión de dictar laudo", "Amparó el 20/05/2026; cumplido el 14/08/2026 con el laudo de 23/06/2026. El AI 1263/2026 del Juzgado Séptimo se returnó al Cuarto.",
  "Sentencia 20/05/2026; ejecutoria y requerimiento 09/06/2026; nuevo requerimiento 13/07/2026.", "Ninguno.", "—", "SISE", F1023 + "; " + CP),
 ("Concluido", "1023/15", "Faustinos Ramírez Rogelio Alfonso", "Amparo indirecto (del IMSS)", "—", "No consta", "AI 1629/2024",
  "El IMSS", "Multa impuesta por la Sala", "Suspensión definitiva de 30/05/2024. El estado final no consta; no es un amparo del actor ni del INDEP.",
  "Acta de 10/07/2024: la audiencia se suspendió por este amparo.", "Ninguno conocido.", "—", "—", F1023 + "; " + R03),
]
for n in NUEVOS:
    amp.append({"r4": None, "sit": n[0], "exp": n[1], "n": n})
amp.sort(key=lambda x: (ORDSIT[x["sit"]], ORDEN.index(x["exp"])))
ENC_A = ["Expediente TFCA", "Situación", "Sala", "Actor", "Tipo", "Cuaderno en la Sala", "Órgano", "Número", "Quejoso (quién lo promovió)",
         "Acto reclamado", "Estado", "Fechas clave", "Riesgo / plazo para el INDEP (dicho por la fuente)", "Siguiente paso", "Dónde se revisa", "Fuente"]
AM = hoja("Amparos v5", "Amparos de los asuntos del TFCA",
          "Cada amparo ligado a su expediente laboral. Orden: vivos, por presentar, sin identificar y concluidos; dentro de cada grupo, por Sala. "
          "Ningún plazo se computa sin constancia de notificación: las fechas de vencimiento que aparecen son las que dio la fuente citada, no un cálculo de esta tabla. "
          "El número que la Sala da al cuaderno de amparo no es el del Colegiado. Actualizado el 08/12/2026.",
          ENC_A, [11, 13, 13, 20, 16, 14, 30, 18, 24, 30, 42, 36, 36, 36, 20, 30], alto_nota=50)
ORI_A = ["A", None, None, "B", "C", "D", "E", "E", "F", "G", "H", "I", "J", "K", "L", "M"]
for i, x in enumerate(amp):
    f = 5 + i
    r4 = x["r4"]
    if r4 is None:
        n = x["n"]
        cols = [n[1], n[0], SALAS[n[1]]] + list(n[2:])
        for j, valor in enumerate(cols, 1):
            pon(AM, f, j, valor, fuente=n[14])
        continue
    for j, col4 in enumerate(ORI_A, 1):
        de = "Amparos!%s%d" % (col4, r4) if col4 else None
        antes = fuente = None
        if j == 2:
            valor, fuente = x["sit"], "Banda de la hoja «Amparos» de la v4, convertida en columna"
            if r4 == 27:
                valor = "Concluido (dicho en ventanilla)"
        elif j == 3:
            valor, fuente = SALAS[x["exp"]], "Hoja «Estado» (Sala del expediente laboral)"
        elif j in (7, 8):
            valor = OYN[r4][j - 7]
            de += " (parte %d de 2)" % (j - 6)
            fuente = "Columna E de la v4 dividida en Órgano y Número" + ("; " + CP if r4 == 7 and j == 7 else "")
            antes = a(r4, "E")
        else:
            valor = a(r4, col4)
            if r4 in OA and col4 in OA[r4]:
                antes = valor
                valor, fuente = OA[r4][col4]
        pon(AM, f, j, valor, de=de, fuente=fuente, antes=antes)
    if r4 == 14:
        for col4 in "ABCDEFGHIJKLM":
            mapa.append({"hoja": "Amparos", "celda": "L%d" % f, "de": "Amparos!%s24" % col4, "integrada": True, "antes": a(24, col4)})
cierra(AM, 16, 4 + len(amp))
wb.remove(A4)
AM.title = "Amparos"
for m in mapa:
    if m["hoja"] == "Amparos v5":
        m["hoja"] = "Amparos"

# =====================================================================
# 4. BOLETÍN TFCA, COBERTURA Y FUERA DE LA TABLA (se editan en su lugar)
# =====================================================================
def retoca(ws, cambios, cols_fecha, col_url, ncols, nota, fuente_nota, anchos=None):
    """Convierte fechas, hace tocables los enlaces y aplica los cambios {celda: (texto, fuente)}."""
    for r in range(5, ws.max_row + 1):
        for c in range(1, ncols + 1):
            cel = ws.cell(r, c)
            if cel.value is None and ws.cell(r, 2).value is None:
                continue
            reg = {"hoja": ws.title, "celda": cel.coordinate, "de": "%s!%s" % (ws.title, cel.coordinate)}
            if c in cols_fecha and isinstance(cel.value, str):
                cel.value = fecha(cel.value)
                cel.number_format = FECHA
            if c == col_url and isinstance(cel.value, str) and cel.value.startswith("http"):
                cel.hyperlink = cel.value
                cel.font = ENLACE
            if cel.coordinate in cambios:
                reg.update(cambio=True, antes=cel.value, fuente=cambios[cel.coordinate][1])
                cel.value = cambios[cel.coordinate][0]
            mapa.append(reg)
    mapa.append({"hoja": ws.title, "celda": "A2", "de": "%s!A2" % ws.title, "cambio": True, "antes": ws["A2"].value, "fuente": fuente_nota})
    ws["A2"] = nota
    ws.freeze_panes = "B5"
    if anchos:
        for i, w in enumerate(anchos, 1):
            ws.column_dimensions[L(i)].width = w


retoca(T4, {
    "G11": ("Es el acuerdo de 23/10/2026 que reconoce la personalidad del licenciado y ordena devolver la copia certificada (confirmado con las fotos). Por confirmar si la copia ya se recogió.", "Contradicción interna de la v4 (diagnóstico, punto 20)"),
    "G16": ("Es el acuerdo de 26/11/2026 del cuaderno de amparo 50286/26 que reconoce la personalidad del licenciado como apoderado del INDEP (confirmado con las fotos del 02/12). Confirma que el asunto está en la Quinta Sala.", F929),
}, {1}, 8, 8,
    "Cotejo de los boletines publicados del 01/09 al 07/12/2026 (núm. 7764 a 7827), leídos del PDF oficial y buscados por número de expediente, por cuaderno de amparo y por actor. "
    "Del 02 al 07/12/2026 no hubo publicaciones de los 14 asuntos. Sin publicaciones en todo el periodo: 4903/14, 1601/16, 4801/04, 4862/04, 927/17 y 2638/16. "
    "«Sin publicación» no significa sin actividad. El sitio advierte que la consulta en línea es informativa y no oficial.", BOL,
    anchos=[11, 8, 6, 22, 11, 60, 46, 40])
cierra(T4, 8, T4.max_row)

# cobertura: cuatro boletines nuevos
NB = [("02/12/2026", "7824", "30", "5a166451ae23", "https://trifeca.mx/boletin_laboral/boletin/2026/12/boletin_2026-12-02.pdf", "De la huella solo constan 12 caracteres."),
      ("03/12/2026", "7825", "25", "7b23bc208c415a66", "https://trifeca.mx/boletin_laboral/boletin/2026/12/boletin_2026-12-03.pdf", None),
      ("04/12/2026", "7826", "17", "a7cc806b0bf0845b", "https://trifeca.mx/boletin_laboral/boletin/2026/12/boletin_2026-12-04.pdf", None),
      ("07/12/2026", "7827", "21", "c9e0aa5f738b1e8c", "https://trifeca.mx/boletin_laboral/boletin/2026/12/boletin_2026-12-07_1.pdf", None)]
ult = C4.max_row
retoca(C4, {}, {1}, 6, 7,
       "Lista de todos los boletines publicados en trifeca.mx/boletin_laboral del 01/09 al 07/12/2026. Numeración consecutiva 7764–7827, sin huecos. "
       "La huella sirve para comprobar que el PDF no cambió.", BOL, anchos=[11, 8, 9, 28, 20, 50, 34])
FCOB = "Cobertura del Boletín TFCA del 07/09 al 07/12/2026 (lectura del 07/12/2026) y reportes diarios del 03, 04 y 07/12/2026"
for k, (fe, num, pag, huella, url, nota) in enumerate(NB, 1):
    f = ult + k
    for j, valor in enumerate([fecha(fe), num, pag, "Leído completo (texto del PDF)", huella, url, nota], 1):
        c = pon(C4, f, j, valor, fuente=FCOB if valor is not None else None, enlace=url if j == 6 else None)
        for attr in ("font", "border", "alignment"):
            if j != 6 or attr != "font":
                setattr(c, attr, copy.copy(getattr(C4.cell(ult, j), attr)))
cierra(C4, 7, C4.max_row)

retoca(F4, {}, {4, 5}, None, 8,
       F4["A2"].value.rstrip() + " Esta hoja no se actualizó en la v5: su corte sigue siendo el 01/12/2026.",
       "Aviso de corte (la hoja no se rehízo)", anchos=None)
cierra(F4, 8, F4.max_row)

# =====================================================================
# 5. HOY · PENDIENTES
# =====================================================================
SL = "San Lázaro"
HOY = [  # (dónde, expediente, actor, qué pedir o hacer, cuándo, fuente)
 ("1.ª Sala · piso 3 · Sec. Gral. Auxiliar", "1026/15", "Rojas Sahagún",
  "¿El cuaderno de amparo 11020/2026 ya se remitió al Colegiado? ¿A cuál y con qué número? ¿Ya se acordó el apersonamiento sellado el 14/10? Pedir la constancia de notificación a FOPESIBAN y las fojas 1000 a 1018 y 1024 a 1046.",
  "Antes del 15/12. El licenciado espera esta semana la notificación del acuerdo de personalidad.", CP + "; fotos del 20/10 ordenadas el 07/12"),
 ("1.ª Sala · piso 3 · Archivo de Concentración", "1601/16", "Aguilar Monroy",
  "Pedir copia de la última actuación para conocer la causa de conclusión.", "Sin fecha.", "Visita del 20/10; " + CP),
 ("2.ª Sala · piso 4", "4801/04", "Morales Sarmiento y otros",
  "Primera visita. ¿Hay liquidación posterior a junio de 2024, de cuánto y cuándo se notificó al INDEP? ¿Hay requerimiento de pago o ya se pagó? Confirmar que el apersonamiento del 07/12 quedó en el 4801/04 (en el SIJ el folio aparece como 6049/20).",
  "Antes del 15/12.", "SISE (02/12); " + CP),
 ("2.ª Sala · piso 4 · Unidad Técnica", "4862/04", "Pérez de las Heras Pratt",
  "¿Ya se acordó el apersonamiento? ¿Sigue en proyecto? ¿De qué trata el juicio?",
  "1.ª o 2.ª semana de diciembre, antes del 15/12 (dicho en la Sala el 19/11).", "Visitas del 20/10 y 19/11"),
 ("2.ª Sala · piso 4 · Archivo de Sala", "1156/14", "Carrillo Ortiz",
  "Leer el acuerdo de 26/10/2026 («ténganse por hechas las manifestaciones»): quién las hizo y qué determinó. Pedir la fecha de la última promoción de parte.",
  "Antes del 15/12.", "Boletín 7802; " + CP),
 ("3.ª Sala · piso 5 · Archivo de Sala", "1028/15", "Lira García",
  "Pedir el acta de la audiencia del 19/11/2026: si se presentó la testigo y cuál es la nueva fecha. ¿Ya se acordó el apersonamiento?",
  "La «semana y media» dicha el 19/11 ya pasó.", "Visita del 19/11; Boletín 7814 y 7816; " + CP),
 ("3.ª Sala · piso 5 · Sec. Gral. Auxiliar", "927/17", "Rosales Parra",
  "¿Ya se firmó el nuevo laudo? ¿Está apersonado el INDEP en el expediente laboral y con qué domicilio?",
  "El 03/12 dijeron que está en proyecto.", R03 + "; " + CP),
 ("5.ª Sala · piso 7 · Sec. Gral. Auxiliar", "929/17", "Galán Gaspariano",
  "Pedir la fecha en que se notificó al tercero interesado la admisión del amparo (DT 346/2026). Preguntar si ya se puede recoger la copia certificada del poder (acuerdo de 26/11/2026).",
  "Sin fecha.", F929),
 ("6.ª Sala · piso 8 · Mesa 6 de amparos", "1023/15", "Faustinos Ramírez",
  "Pedir el acuerdo sobre el escrito del 14/10/2026. Foto nítida de la página 36 del laudo.",
  "La 1.ª semana de diciembre dicha el 19/11 ya pasó.", "Visita del 19/11; " + CP),
 ("7.ª Sala · piso 9 · Unidad Técnica", "1024/15", "Martínez Coria",
  "Leer el acuerdo «sobresee» del 18/11/2026 y la «revocación de poder» del 07/10/2026: quién, qué y en qué juicio. Preguntar el estado del pago de la liquidación.",
  "Sin fecha.", "Boletín 7801 y 7815; " + CP),
 ("8.ª Sala · piso 10 · Archivo de Sala", "1033/15", "Davidovich Hernández",
  "Fotografiar los resolutivos del laudo de 07/07/2021 (no están en las fotos). Pedir el acuerdo publicado el 23/11. Confirmar que se recogió la copia certificada del poder.",
  "Sin fecha; asunto concluido.", "Fotos del 27/11; " + CP),
 ("8.ª Sala · piso 10 · Archivo de Sala", "256/17", "Cuéllar Muruato",
  "Pedir el acuerdo publicado el 10/11. Confirmar que se recogió la copia certificada del poder.",
  "Sin fecha; asunto concluido.", "Fotos del 27/11; " + CP),
 ("8.ª Sala · piso 10 · Mesa 8 de amparos", "2638/16", "Ahedo Parreti",
  "¿Ya salió de digitalización? Última actuación. Número del amparo terminado en 2021 y materia del juicio.",
  "Antes de la 2.ª semana de diciembre (dicho el 19/11).", "Visita del 19/11"),
 (SL + " · 3.er TCC Trabajo · ponencia B", "4903/14", "Del Villar Pereyra",
  "DT 1151/2025. Con el Lic. Enrique, secretario proyectista: si ya se listó y si se acordó el apersonamiento presentado el 07/12.",
  "Tercera semana de enero de 2027 (dicho el 03/12).", R03 + "; " + CP),
 (SL + " · 3.er TCC Trabajo", "1023/15", "Faustinos Ramírez",
  "DT 1110/2026. Acuerdo que recae a los alegatos y al amparo adhesivo, si reconoce al licenciado y si ya se turnó a ponencia.",
  "La carátula trae la nota «turnar 8/dic/26».", "Fotos del 03/12; " + CP),
 (SL + " · 1.er TCC Trabajo", "929/17", "Galán Gaspariano",
  "DT 346/2026. Fecha de sesión y si el INDEP está reconocido como tercero interesado.",
  "Enero de 2027 (regreso indicado el 21/10).", "Visita del 21/10; " + F929),
 (SL + " · Correspondencia Común o SISE", "1026/15", "Rojas Sahagún",
  "Ubicar el amparo directo del cuaderno 11020/2026: Colegiado y número DT.",
  "En cuanto se pueda.", "SISE (02/12); " + CP),
]
HO = hoja("Hoy · pendientes", "TFCA y San Lázaro · qué pedir en la próxima visita (al 8 de diciembre de 2026)",
          "Guía corta para el recorrido, en el orden del edificio (piso 3 al 10) y después San Lázaro. El detalle de cada asunto está en «Estado por expediente»; "
          "lo ya visitado, en «Bitácora de visitas»; los amparos, en «Amparos». Las Salas salen de vacaciones el 15/12/2026 (dicho en la Sexta Sala el 19/11; no hay acuerdo publicado). "
          "Las fechas de la columna «Cuándo» son las que dijo la Sala, el Colegiado o el licenciado: ninguna es un plazo calculado. "
          "Las hojas «Expedientes» y «San Lázaro», al final, son la guía original de las visitas del 20 y 21/10/2026 y se conservan sin cambios.",
          ["Dónde (Sala · piso · área)", "Expediente", "Actor", "Qué pedir o hacer", "Cuándo (dicho por la fuente)", "Fuente"],
          [24, 11, 18, 58, 30, 30], alto_nota=62)
for i, fila in enumerate(HOY):
    for j, valor in enumerate(fila, 1):
        pon(HO, 5 + i, j, valor, fuente=fila[5] + " · detalle en «Estado por expediente» y «Amparos»")
cierra(HO, 6, 4 + len(HOY))

# ---------- orden final de hojas ----------
wb.remove(E4)
orden = ["Hoy · pendientes", "Estado por expediente", "Bitácora de visitas", "Amparos", "Boletín TFCA",
         "Cobertura del Boletín", "Fuera de la tabla", "Expedientes", "San Lázaro"]
wb._sheets = [wb[n] for n in orden]
wb.active = 0
for ws in wb:
    ws.sheet_view.tabSelected = ws.title == orden[0]
wb.properties.title = "Expedientes TFCA y San Lázaro (v5, 08/12/2026)"
wb.properties.creator = "Claude (Fable 5.2), sesión con Emi"
wb.properties.created = wb.properties.modified = datetime.datetime(2026, 12, 8, 16, 0, 0)
wb.save(SALIDA)
json.dump(mapa, open(MAPA, "w"), ensure_ascii=False, indent=0, default=str)
print("hojas:", wb.sheetnames, "| registros del mapa:", len(mapa))
