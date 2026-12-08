#!/usr/bin/env python3
"""v6 de «Expedientes TFCA y San Lázaro» (08/12/2026) a partir de la v5 (f1c446a7ccf2).

Solo agrega o actualiza celdas; misma estructura, hojas y estilos.
Fuentes: /home/claude/indep/reporte/APERSONAMIENTOS_0812.md y /home/claude/indep/tfca/vigilados.json.
Uso: python3 construir_v6.py <v5.xlsx> <v6.xlsx> <cambios.json>
"""
import copy
import datetime
import json
import sys

import openpyxl
from openpyxl.styles import PatternFill

V5, V6, SAL = sys.argv[1:4]
wb = openpyxl.load_workbook(V5)
VERDE = PatternFill("solid", fgColor="E2EFDA")
ROJO = PatternFill("solid", fgColor="FCE4D6")
AP = "Compilación de apersonamientos del 08/12/2026 (APERSONAMIENTOS_0812.md)"
AC48 = "Acuse del apersonamiento en el 4801/2004, Oficialía de Partes del TFCA, 07/12/2026 12:15 (PDF que subió Emi el 08/12)"
EMI = "Emi, 08/12/2026"
cambios = []


def fila(ws, col, valor, col2=None, valor2=None):
    rs = [r for r in range(5, ws.max_row + 1) if ws.cell(r, col).value == valor and
          (col2 is None or valor2 in str(ws.cell(r, col2).value))]
    assert len(rs) == 1, (ws.title, valor, valor2, rs)
    return rs[0]


def pon(ws, r, c, nuevo, fuente, viejo=None):
    cel = ws.cell(r, c)
    antes = cel.value
    if viejo is not None:  # sustitución parcial: el texto viejo debe estar
        assert viejo in str(antes), (ws.title, cel.coordinate, viejo)
        nuevo = str(antes).replace(viejo, nuevo)
    if nuevo == antes:
        return
    cel.value = nuevo
    cambios.append({"hoja": ws.title, "celda": cel.coordinate, "fila_de": ws.cell(r, 1).value if ws.title != "Bitácora de visitas" else ws.cell(r, 4).value,
                    "columna": ws.cell(4, c).value, "antes": antes, "despues": nuevo, "fuente": fuente})


def agrega(ws, r, c, texto, fuente):
    pon(ws, r, c, str(ws.cell(r, c).value) + texto, fuente)


# ================= Estado por expediente =================
ES = wb["Estado por expediente"]
COL = {ES.cell(4, c).value: c for c in range(1, ES.max_column + 1)}
cA, cJ, cF, cM, cN, cP, cK = (COL["Apersonado"], COL["Apersonamiento: detalle, fecha y fuente (incluye copia certificada del poder)"],
                             COL["Estado procesal acreditado"], COL["Volver / recordatorio"], COL["Pendiente: qué pedir"], COL["Fuentes"], COL["Amparo relacionado"])
R = {ES.cell(r, 1).value: r for r in range(5, ES.max_row + 1)}
APERS = {
    "1026/15": "Presentado sin acuerdo · escrito sellado el 14/10/2026",
    "4903/14": "Presentado sin acuerdo · 07/12/2026 en el Colegiado (DT 1151/2025), según el licenciado; sin acuse en nuestro poder",
    "1601/16": "Sin dato",
    "4801/04": "Presentado sin acuerdo · 07/12/2026, 12:15, con acuse",
    "4862/04": "Presentado sin acuerdo · no acordado al 19/11/2026",
    "1156/14": "No · no aparece apersonado en las fotos del 20/10/2026; expediente archivado",
    "1028/15": "Presentado sin acuerdo · escrito del 14/10/2026; el licenciado preparó otro el 01/12/2026",
    "927/17": "Reconocido en el Colegiado (DT 1131/2025, acuerdo de 27/10/2026) · Sala por confirmar",
    "929/17": "Reconocido en la Sala (acuerdo de 26/11/2026, estrados 30/11/2026; foja no legible) · Colegiado (DT 346/2026) por confirmar",
    "1023/15": "Reconocido en el Colegiado (DT 1110/2026, 02/12/2026) · Sala por confirmar",
    "1024/15": "Sin dato",
    "1033/15": "Reconocido · acuerdo de 13/11/2026, foja 724",
    "256/17": "Reconocido · acuerdo de 23/10/2026, foja 1011",
    "2638/16": "Sin dato",
}
assert sorted(APERS) == sorted(R)
for exp, v in APERS.items():
    pon(ES, R[exp], cA, v, AP)
    ES.cell(R[exp], cA).fill = copy.copy(VERDE if v.startswith("Reconocido") else ROJO)
pon(ES, 2, 1, "«Apersonado»: verde, consta acuerdo que reconoce al licenciado (en la Sala o en el Colegiado; el resto de la celda dice qué falta); rojo claro, presentado sin acuerdo, no apersonado o sin dato.",
    AP, viejo="«Apersonado»: verde, hay acuerdo que reconoce al licenciado; rojo claro, por confirmar.")
pon(ES, 2, 1, "Corte del 08/12/2026 (v6): visitas del 02, 03 y 08/12, fotos ordenadas el 07/12, control del licenciado del 07/12, compilación de apersonamientos del 08/12 y Boletín TFCA hasta el 07/12.",
    AP, viejo="Corte del 08/12/2026: visitas del 02 y 03/12, fotos ordenadas el 07/12, control del licenciado del 07/12 y Boletín TFCA hasta el 07/12.")

# 4801/04
r = R["4801/04"]
pon(ES, r, cJ, "Apersonamiento del Lic. Castorena presentado el 07/12/2026 a las 12:15 en la Oficialía de Partes del TFCA, dirigido a la Segunda Sala, exp. 4801/2004, con el original del testimonio notarial certificado, una copia y dos fotos (acuse sellado). Pide copia de la resolución dictada en cumplimiento de la ejecutoria del amparo indirecto 693/2024-III del Juzgado Sexto de Distrito en Materia de Trabajo. Sin acuerdo conocido.",
    AC48, viejo="Apersonamiento presentado el 07/12/2026, según el control del licenciado (preparado el 01/12, versión para firma autógrafa). Acuerdo: por confirmar.")
pon(ES, r, cJ, "En el SIJ el folio 81652 aparece como 6049/20, con tres homónimos; el escrito del 07/12 va dirigido al 4801/2004.",
    AC48, viejo="En el SIJ el folio 81652 aparece como 6049/20, con tres homónimos: confirmar que el escrito quedó en el 4801/04.")
agrega(ES, r, cK, " El escrito del INDEP del 07/12/2026 confirma la relación del 4801/04 con el AI 693/2024-III.", AC48)
pon(ES, r, cN, "Pedir que se acuerde el apersonamiento del 07/12 (dirigido al exp. 4801/2004).", AP,
    viejo="Confirmar que el apersonamiento del 07/12 quedó en el 4801/04.")
agrega(ES, r, cP, " " + AC48 + ".", AC48)
# 4903/14
r = R["4903/14"]
pon(ES, r, cJ, "según el control del licenciado; no tenemos el acuse y no se conoce acuerdo.", AP,
    viejo="según el control del licenciado; el acuse está por agregar y el acuerdo, por confirmar.")
# 1023/15
r = R["1023/15"]
pon(ES, r, cJ, "En la Sala: escrito del 14/10/2026 reservado porque el expediente está en el Colegiado; sin acuerdo que lo resuelva.", AP,
    viejo="En la Sala: escrito del 14/10/2026 sin acuerdo conocido.")
pon(ES, r, cF, "Emi precisó el 08/12/2026 que se presentaron en línea el jueves 03/12 en la Oficialía General y el viernes 04/12 en el Tribunal Colegiado, lo que coincide con el acuse 13668424/2026.", EMI,
    viejo="Emi dijo que fue el 04/12 en la Oficialía General y el 05/12 en el Tribunal Colegiado, en línea. La fecha queda por confirmar con el acuse.")
pon(ES, r, cM, "jueves 03/12 en la Oficialía General y viernes 04/12 en el Tribunal Colegiado, en línea, según precisó Emi el 08/12; coincide con el acuse)", EMI,
    viejo="04/12 en la Oficialía General y 05/12 en el Tribunal Colegiado, en línea, según Emi; fecha por confirmar con el acuse)")
agrega(ES, r, cP, " Emi, 08/12/2026 (fechas del adhesivo); " + AP + ".", EMI)
# 927/17
r = R["927/17"]
agrega(ES, r, cJ, " Copia certificada del poder: Emi la recogió en la Tercera Sala el 08/12/2026.", EMI)
agrega(ES, r, cP, " Emi, 08/12/2026 (copia certificada; lugar de las fotos del 03/12); " + AP + ".", EMI)
# 1033/15 y 256/17
VIEJA = ("Copia certificada del poder: la v4 la daba por recogida el 01/12/2026 («Recogida (Emi, 01/12/2026). %s»), pero la bitácora registra que ese día no se entregó y que había que volver el jueves 03/12. Por confirmar si ya se recogió.")
for exp, extra in (("1033/15", "El acuerdo de 13/11 fotografiado no menciona expresamente la devolución."), ("256/17", "Ordenada en el acuerdo de 23/10/2026.")):
    r = R[exp]
    pon(ES, r, cJ, "Copia certificada del poder: Emi la recogió en la Octava Sala el 08/12/2026.", EMI, viejo=VIEJA % extra)
    pon(ES, r, cN, "", EMI, viejo=" Confirmar que se recogió la copia certificada del poder.")
    agrega(ES, r, cP, " Emi, 08/12/2026 (copia certificada recogida).", EMI)





# ================= Hoy · pendientes =================
HO = wb["Hoy · pendientes"]
PIDE = "Pedir que se acuerde el apersonamiento presentado sin acuerdo"
NOTA_LIC = "Control del licenciado del 07/12, fila 4 («usar los escritos de 03/12 para pedir que se acuerden»)"
r = fila(HO, 2, "1026/15", 1, "1.ª Sala")
pon(HO, r, 4, PIDE + " (escrito sellado el 14/10/2026). ¿El cuaderno", AP, viejo="¿El cuaderno")
pon(HO, r, 4, "", AP, viejo=" ¿Ya se acordó el apersonamiento sellado el 14/10?")
agrega(HO, r, 6, "; " + NOTA_LIC, AP)
r = fila(HO, 2, "4801/04")
pon(HO, r, 4, PIDE + " el 07/12/2026 a las 12:15 (con acuse; dirigido al exp. 4801/2004). Primera visita.", AC48, viejo="Primera visita.")
pon(HO, r, 4, "", AC48, viejo=" Confirmar que el apersonamiento del 07/12 quedó en el 4801/04 (en el SIJ el folio aparece como 6049/20).")
agrega(HO, r, 6, "; " + AC48, AC48)
r = fila(HO, 2, "4862/04")
pon(HO, r, 4, PIDE + " (no acordado al 19/11/2026).", AP, viejo="¿Ya se acordó el apersonamiento?")
r = fila(HO, 2, "1028/15")
pon(HO, r, 4, PIDE + " (escrito del 14/10/2026; el licenciado preparó otro el 01/12).", AP, viejo="¿Ya se acordó el apersonamiento?")
r = fila(HO, 2, "927/17")
pon(HO, r, 4, "Confirmar el apersonamiento en la Sala (en el Colegiado está reconocido desde el 27/10/2026): si está acordado y con qué domicilio. ¿Ya se firmó el nuevo laudo?", AP,
    viejo="¿Ya se firmó el nuevo laudo? ¿Está apersonado el INDEP en el expediente laboral y con qué domicilio?")
r = fila(HO, 2, "1023/15", 1, "6.ª Sala")
pon(HO, r, 4, "Confirmar el apersonamiento en la Sala: el escrito del 14/10/2026 se reservó porque el expediente está en el Colegiado; pedir el acuerdo.", AP,
    viejo="Pedir el acuerdo sobre el escrito del 14/10/2026.")
r = fila(HO, 2, "1033/15")
pon(HO, r, 4, "", EMI, viejo=" Confirmar que se recogió la copia certificada del poder.")
r = fila(HO, 2, "256/17")
pon(HO, r, 4, "", EMI, viejo=" Confirmar que se recogió la copia certificada del poder.")
r = fila(HO, 2, "4903/14")
pon(HO, r, 4, "si ya se listó. Pedir que se acuerde el apersonamiento presentado el 07/12 (dicho del licenciado; no tenemos el acuse).", AP,
    viejo="si ya se listó y si se acordó el apersonamiento presentado el 07/12.")

r = fila(HO, 2, "929/17", 1, "San Lázaro")
pon(HO, r, 4, "DT 346/2026. Confirmar el apersonamiento en el Colegiado: si el INDEP está reconocido como tercero interesado (en la Sala ya lo está, acuerdo de 26/11/2026). Fecha de sesión.", AP,
    viejo="DT 346/2026. Fecha de sesión y si el INDEP está reconocido como tercero interesado.")
agrega(HO, 2, 1, " Corte de la v6: 08/12/2026, con la compilación de apersonamientos de ese día.", AP)

# ================= Bitácora =================
BI = wb["Bitácora de visitas"]
r = fila(BI, 4, "927/17", 3, "8.º TCC")
pon(BI, r, 2, "TFCA", EMI + " («según recuerda Emi»)")
pon(BI, r, 3, "Tercera Sala (según recuerda Emi; antes anotado como 8.º TCC, lugar por confirmar)", EMI + " («según recuerda Emi»)")
agrega(BI, r, 8, "; lugar: Emi, 08/12/2026 (lo recuerda, no es dato firme)", EMI)
ult = BI.max_row
NUEVAS = [
    (datetime.datetime(2026, 12, 8), "TFCA", "Octava Sala", "1033/15 · 256/17", "Emi recogió las copias certificadas del poder de los dos expedientes.",
     "Copias certificadas del poder recogidas.", "—", "Emi, 08/12/2026 (chat); " + AP),
    (datetime.datetime(2026, 12, 8), "TFCA", "Tercera Sala", "927/17", "Emi recogió la copia certificada del poder.",
     "Copia certificada del poder recogida.", "Confirmar si en la Sala hay acuerdo sobre el apersonamiento del INDEP.", "Emi, 08/12/2026 (chat); " + AP),
]
for k, vals in enumerate(NUEVAS, 1):
    rr = ult + k
    for c, v in enumerate(vals, 1):
        cel = BI.cell(rr, c, v)
        mod = BI.cell(ult, c)
        cel.font, cel.border, cel.alignment, cel.number_format = (copy.copy(mod.font), copy.copy(mod.border), copy.copy(mod.alignment), mod.number_format)
        cambios.append({"hoja": BI.title, "celda": cel.coordinate, "fila_de": vals[3], "columna": BI.cell(4, c).value, "antes": None,
                        "despues": v.strftime("%d/%m/%Y") if isinstance(v, datetime.datetime) else v, "fuente": vals[7]})
BI.auto_filter.ref = "A4:H%d" % BI.max_row

# ================= Amparos =================
AM = wb["Amparos"]
CA = {AM.cell(4, c).value: c for c in range(1, AM.max_column + 1)}
r = fila(AM, CA["Número"], "DT 1110/2026")
pon(AM, r, CA["Estado"], "el 03/12 según el control del licenciado; Emi precisó el 08/12 que fue el jueves 03/12 en la Oficialía General y el viernes 04/12 en el Tribunal Colegiado, en línea, lo que coincide con el acuse.", EMI,
    viejo="el 03/12 según el control del licenciado; el 04/12 en la Oficialía General y el 05/12 en el Tribunal Colegiado, en línea, según Emi; fecha por confirmar con el acuse.")
agrega(AM, r, CA["Fuente"], "; Emi, 08/12/2026", EMI)
r = fila(AM, CA["Número"], "AI 693/2024-III y AI 701/2024-I")
agrega(AM, r, CA["Estado"], " Relación con el 4801/04 confirmada por el escrito de apersonamiento del INDEP del 07/12/2026, que pide copia de la resolución dictada en cumplimiento de la ejecutoria del AI 693/2024-III.",
    AC48)
pon(AM, r, CA["Siguiente paso"], "Nueva liquidación dictada en cumplimiento y su notificación (Segunda Sala); el INDEP la pidió en su escrito del 07/12/2026.", AC48,
    viejo="Nueva liquidación y su notificación (Segunda Sala).")
pon(AM, r, CA["Fuente"], "Sentencia y fichas SISE leídas completas (02/12/2026); " + AC48, AC48, viejo="Sentencia y fichas SISE leídas completas (02/12/2026)")

# ================= versión en el encabezado y el pie =================
for ws in wb:
    ws.oddHeader.right.text = "v6, 08/12/2026"
    ws.oddFooter.left.text = "Expedientes TFCA y San Lázaro · v6, 08/12/2026"
    ws.oddFooter.right.text = "Página &P de &N"
wb.properties.title = "Expedientes TFCA y San Lázaro (v6, 08/12/2026)"
wb.save(V6)
json.dump(cambios, open(SAL, "w"), ensure_ascii=False, indent=1)
print(len(cambios), "celdas cambiadas o nuevas")
