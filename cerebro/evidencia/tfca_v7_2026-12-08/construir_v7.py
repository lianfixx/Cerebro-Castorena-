#!/usr/bin/env python3
"""v7 de «Expedientes TFCA y San Lázaro» (08/12/2026) a partir de la v6 (b994f964ed46).

Misma estructura, estilo y orden de hojas. Cambios: columna «Apersonado» con la definición de Emi
(«ya nos acordaron y devolvieron el poder»), columna «N.º» del reporte maestro en «Estado por expediente»
y en «Hoy · pendientes», 929/17 con copia del poder, 927/17 acuerdo «por verse», fila de bitácora y versión v7.
Fuentes: /home/claude/indep/reporte/APERSONAMIENTOS_0812.md y /home/claude/indep/tfca/vigilados.json.
Uso: python3 construir_v7.py <v6.xlsx> <v7.xlsx> <cambios.json>
"""
import copy
import datetime
import json
import sys

import openpyxl
from openpyxl.styles import PatternFill

V6, V7, SAL = sys.argv[1:4]
wb = openpyxl.load_workbook(V6)
VERDE = PatternFill("solid", fgColor="E2EFDA")
AMBAR = PatternFill("solid", fgColor="FFE699")
ROJO = PatternFill("solid", fgColor="FCE4D6")
AP = "Compilación de apersonamientos del 08/12/2026, versión actualizada (APERSONAMIENTOS_0812.md)"
EMI = "Emi, 08/12/2026 11:23"
DEF = "Definición de Emi (08/12/2026): «con apersonados me refiero a que ya nos acordaron y devolvieron el poder»"
NUM = "Reporte maestro: número del expediente, en el orden del control del licenciado (Salas TFCA por folio del control INDEP; 4801/04 en Poder Judicial)"
cambios = []


def reg(ws, cel, antes, fuente, de=None):
    cambios.append({"hoja": ws.title, "celda": cel.coordinate, "de_v6": de or cel.coordinate, "antes": antes,
                    "despues": cel.value.strftime("%d/%m/%Y") if isinstance(cel.value, datetime.datetime) else cel.value, "fuente": fuente})


def pon(ws, coord, nuevo, fuente, viejo=None, de=None):
    cel = ws[coord]
    antes = cel.value
    if viejo is not None:
        assert str(antes).count(viejo) == 1, (ws.title, coord, viejo)
        nuevo = str(antes).replace(viejo, nuevo)
    if nuevo != antes:
        cel.value = nuevo
        reg(ws, cel, antes, fuente, de)


def agrega_columna(ws, encabezado, ancho, valores, freeze):
    """Corre una columna a la derecha las filas 4 en adelante y pone «N.º» en la A. El título (A1) y la nota (A2) no se mueven."""
    ultima = ws.max_column
    nota = [str(r) for r in ws.merged_cells.ranges]
    assert nota == ["A2:%s2" % openpyxl.utils.get_column_letter(ultima)], nota
    ws.unmerge_cells(nota[0])
    anchos = {i: ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width for i in range(1, ultima + 1)}
    enlaces = {}
    for fila in ws.iter_rows(min_row=4):
        for c in fila:
            if c.hyperlink:
                enlaces[(c.row, c.column)] = c.hyperlink.target
                c.hyperlink = None
    ws.move_range("A4:%s%d" % (openpyxl.utils.get_column_letter(ultima), ws.max_row), cols=1)
    for (r, c), t in enlaces.items():
        ws.cell(r, c + 1).hyperlink = t
    for i, w in anchos.items():
        ws.column_dimensions[openpyxl.utils.get_column_letter(i + 1)].width = w
    ws.column_dimensions["A"].width = ancho
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ultima + 1)
    for r in range(4, ws.max_row + 1):
        modelo = ws.cell(r, 2)
        c = ws.cell(r, 1)
        c.font, c.border, c.alignment, c.fill = (copy.copy(modelo.font), copy.copy(modelo.border),
                                                  copy.copy(modelo.alignment), copy.copy(modelo.fill))
        c.value = encabezado if r == 4 else valores[ws.cell(r, 3 if ws.title == "Hoy · pendientes" else 2).value]
        if r > 4:
            reg(ws, c, None, NUM, de="(nueva)")
    ws.freeze_panes = freeze
    ws.auto_filter.ref = "A4:%s%d" % (openpyxl.utils.get_column_letter(ultima + 1), ws.max_row)


N = {"1156/14": 30, "4903/14": 31, "1033/15": 32, "1026/15": 33, "1023/15": 34, "1024/15": 35, "1028/15": 36,
     "4862/04": 37, "2638/16": 38, "1601/16": 39, "927/17": 40, "929/17": 41, "256/17": 42, "4801/04": 44}

# ============ Estado por expediente (primero los textos, con las columnas de la v6) ============
ES = wb["Estado por expediente"]
R = {ES.cell(r, 1).value: r for r in range(5, ES.max_row + 1)}
assert sorted(R) == sorted(N)
APERS = {
    "1033/15": "Apersonado · acuerdo de 13/11/2026 (foja 724); poder recogido por Emi el 08/12/2026",
    "256/17": "Apersonado · acuerdo de 23/10/2026 (foja 1011); poder recogido por Emi el 08/12/2026",
    "929/17": "Apersonado en la Sala · acuerdo de 26/11/2026 (estrados 30/11) y poder en manos de Emi (08/12/2026); Colegiado (DT 346/2026) por confirmar",
    "927/17": "Poder devuelto, acuerdo por confirmar · poder recogido en la Tercera Sala el 08/12/2026; el acuerdo «está por verse» (Emi). En el Colegiado, personalidad reconocida el 27/10/2026",
    "1023/15": "Acordado en el Colegiado, falta el poder · DT 1110/2026, personalidad reconocida el 02/12/2026; no consta devolución del poder",
    "4801/04": "Presentado sin acuerdo · 07/12/2026, 12:15, con acuse",
    "4903/14": "Presentado sin acuerdo · 07/12/2026 en el Colegiado (DT 1151/2025), según el licenciado; sin acuse en nuestro poder",
    "1026/15": "Presentado sin acuerdo · escrito sellado el 14/10/2026",
    "4862/04": "Presentado sin acuerdo · no acordado al 19/11/2026",
    "1028/15": "Presentado sin acuerdo · escrito del 14/10/2026; el licenciado preparó otro el 01/12/2026",
    "1156/14": "No apersonado · no aparece en las fotos del 20/10/2026; expediente archivado",
    "1601/16": "Sin dato",
    "1024/15": "Sin dato",
    "2638/16": "Sin dato",
}
for exp, v in APERS.items():
    coord = "I%d" % R[exp]
    pon(ES, coord, v, AP + "; " + DEF)
    ES[coord].fill = copy.copy(VERDE if v.startswith("Apersonado") else AMBAR if v.startswith(("Poder devuelto", "Acordado")) else ROJO)
pon(ES, "A2", "«Apersonado» quiere decir que ya acordaron el apersonamiento y devolvieron el poder (definición de Emi del 08/12/2026). "
    "Verde, apersonado; ámbar, acordado o poder devuelto pero falta lo otro; rojo claro, presentado sin acuerdo, no apersonado o sin dato. "
    "«N.º» es el número del expediente en el reporte maestro, para cruzarlo con el reporte impreso.", DEF,
    viejo="«Apersonado»: verde, consta acuerdo que reconoce al licenciado (en la Sala o en el Colegiado; el resto de la celda dice qué falta); rojo claro, presentado sin acuerdo, no apersonado o sin dato.")
pon(ES, "A2", "(v7)", AP, viejo="(v6)")
r = R["929/17"]
pon(ES, "J%d" % r, "Copia certificada del poder: Emi ya la tiene (dicho de Emi, 08/12/2026; fecha de entrega no precisada).", EMI,
    viejo="Copia certificada del poder: no consta si ya se recogió.")
pon(ES, "P%d" % r, str(ES["P%d" % r].value) + " Emi, 08/12/2026 (copia certificada del poder).", EMI)
r = R["927/17"]
pon(ES, "J%d" % r, "Copia certificada del poder: Emi la recogió en la Tercera Sala el 08/12/2026. Si la Sala ya acordó el apersonamiento «está por verse» (Emi, 08/12/2026).", EMI,
    viejo="Copia certificada del poder: Emi la recogió en la Tercera Sala el 08/12/2026.")
r = R["1023/15"]
pon(ES, "J%d" % r, "personalidad y le dio acceso electrónico el 02/12/2026; no consta que haya devuelto el poder.", AP,
    viejo="personalidad y le dio acceso electrónico el 02/12/2026.")

# ============ Hoy · pendientes ============
HO = wb["Hoy · pendientes"]
F = {(HO.cell(r, 1).value[:9], HO.cell(r, 2).value): r for r in range(5, HO.max_row + 1)}
pon(HO, "D%d" % F[("5.ª Sala ", "929/17")], "", EMI, viejo=" Preguntar si ya se puede recoger la copia certificada del poder (acuerdo de 26/11/2026).")
pon(HO, "D%d" % F[("San Lázar", "929/17")], "Confirmar apersonamiento en el Colegiado (DT 346/2026). Fecha de sesión.", AP,
    viejo="DT 346/2026. Confirmar el apersonamiento en el Colegiado: si el INDEP está reconocido como tercero interesado (en la Sala ya lo está, acuerdo de 26/11/2026). Fecha de sesión.")
pon(HO, "D%d" % F[("3.ª Sala ", "927/17")], "Ver si la Tercera Sala ya acordó el apersonamiento (el poder ya se devolvió el 08/12; en el Colegiado está reconocido desde el 27/10/2026) y con qué domicilio. ¿Ya se firmó el nuevo laudo?", EMI,
    viejo="Confirmar el apersonamiento en la Sala (en el Colegiado está reconocido desde el 27/10/2026): si está acordado y con qué domicilio. ¿Ya se firmó el nuevo laudo?")
pon(HO, "D%d" % F[("San Lázar", "1023/15")], "DT 1110/2026. Confirmar si se devolvió el poder en el Colegiado. Acuerdo", AP,
    viejo="DT 1110/2026. Acuerdo")
pon(HO, "A2", "Corte de la v7: 08/12/2026, con la compilación de apersonamientos actualizada ese día. «N.º» es el número del expediente en el reporte maestro.", AP,
    viejo="Corte de la v6: 08/12/2026, con la compilación de apersonamientos de ese día.")

# ============ Bitácora ============
BI = wb["Bitácora de visitas"]
ult = BI.max_row
vals = (datetime.datetime(2026, 12, 8), "TFCA (sede sin precisar)", "Quinta Sala o sede sin precisar", "929/17",
        "Emi ya tiene la copia certificada del poder. Fecha de entrega no precisada; dicho de Emi 08/12.",
        "Copia certificada del poder en manos de Emi; con el acuerdo de 26/11/2026, apersonado en la Sala.",
        "Confirmar el apersonamiento en el Colegiado (DT 346/2026).", "Emi, 08/12/2026 11:23 (chat); " + AP)
for c, v in enumerate(vals, 1):
    cel = BI.cell(ult + 1, c, v)
    m = BI.cell(ult, c)
    cel.font, cel.border, cel.alignment, cel.number_format = copy.copy(m.font), copy.copy(m.border), copy.copy(m.alignment), m.number_format
    reg(BI, cel, None, vals[7], de="(nueva)")
BI.auto_filter.ref = "A4:H%d" % BI.max_row

# ============ columna N.º (al final, para no confundir las referencias de la v6) ============
antes_es = {(r, c): ES.cell(r, c).value for r in range(4, ES.max_row + 1) for c in range(1, ES.max_column + 1)}
agrega_columna(ES, "N.º", 6, N, "C5")
agrega_columna(HO, "N.º", 6, N, "C5")
for ch in cambios:  # las celdas cambiadas antes de mover quedan una columna a la derecha
    if ch["hoja"] in ("Estado por expediente", "Hoy · pendientes") and ch["de_v6"] != "(nueva)" and not ch["celda"].startswith("A2"):
        if ch["celda"] != "A2":
            col = openpyxl.utils.cell.coordinate_from_string(ch["celda"])
            ch["celda"] = "%s%d" % (openpyxl.utils.get_column_letter(openpyxl.utils.column_index_from_string(col[0]) + 1), col[1])

for ws in wb:
    ws.oddHeader.right.text = "v7, 08/12/2026"
    ws.oddFooter.left.text = "Expedientes TFCA y San Lázaro · v7, 08/12/2026"
    ws.oddFooter.right.text = "Página &P de &N"
wb.properties.title = "Expedientes TFCA y San Lázaro (v7, 08/12/2026)"
wb.save(V7)
json.dump(cambios, open(SAL, "w"), ensure_ascii=False, indent=1)
print(len(cambios), "registros")
