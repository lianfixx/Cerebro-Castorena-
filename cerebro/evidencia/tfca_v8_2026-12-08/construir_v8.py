#!/usr/bin/env python3
"""v8 de «Expedientes TFCA y San Lázaro» (08/12/2026) desde la v7 (0f0ec0009541), con la auditoría independiente.

Misma estructura. Fuentes: /home/claude/indep/reporte/APERSONAMIENTOS_0812.md (versión corregida) y el encargo
del agente principal con los hallazgos de la auditoría. Uso: python3 construir_v8.py <v7.xlsx> <v8.xlsx> <cambios.json>
"""
import copy
import json
import sys

import openpyxl
from openpyxl.styles import PatternFill

V7, V8, SAL = sys.argv[1:4]
wb = openpyxl.load_workbook(V7)
AMBAR = PatternFill("solid", fgColor="FFE699")
AUD = "Auditoría independiente de la v7 (08/12/2026), transmitida por el agente principal"
AP = "APERSONAMIENTOS_0812.md, versión corregida del 08/12/2026"
CTRL = "Historial del control del licenciado (apersonamiento electrónico del 01/12/2026, 12:25, acuse 18209158/2026), según APERSONAMIENTOS_0812.md"
cambios = []
LUGAR = "lugar no precisado (Tercera Sala o Colegiado); pregunta abierta a Emi"
CHAT = "informado por Emi en el chat el 08/12; no es visita"


def pon(hoja, coord, nuevo, fuente, viejo=None):
    ws = wb[hoja]
    cel = ws[coord]
    antes = cel.value
    if viejo is not None:
        assert str(antes).count(viejo) == 1, (hoja, coord, viejo)
        nuevo = str(antes).replace(viejo, nuevo)
    assert nuevo != antes, (hoja, coord)
    cel.value = nuevo
    cambios.append({"hoja": hoja, "celda": coord, "antes": antes, "despues": nuevo, "fuente": fuente})


ES, HO, BI, AM, BO = "Estado por expediente", "Hoy · pendientes", "Bitácora de visitas", "Amparos", "Boletín TFCA"
assert wb[ES]["B12"].value == "927/17" and wb[ES]["B14"].value == "1023/15" and wb[ES]["B8"].value == "4801/04"
assert wb[HO]["C11"].value == "927/17" and wb[HO]["C19"].value == "1023/15"
assert wb[AM]["A9"].value == "1023/15" and wb[AM]["H9"].value == "DT 1110/2026" and wb[AM]["H7"].value == "DT 1131/2025" and wb[AM]["H8"].value == "DT 346/2026"

# 1. 927/17: sin lugar ni fecha de la recogida
pon(ES, "J12", "Poder devuelto, acuerdo por confirmar · copia certificada recogida por Emi, " + LUGAR + "; fecha no precisada (lo informó el 08/12/2026). El acuerdo de la Sala «está por verse» (Emi). En el Colegiado, personalidad reconocida el 27/10/2026; si la copia la devolvió el Colegiado, en el amparo ya cumpliría la definición",
    AP + "; " + AUD)
pon(ES, "K12", "Copia certificada del poder: Emi la recogió; " + LUGAR + "; fecha no precisada (lo informó el 08/12/2026).", AP + "; " + AUD,
    viejo="Copia certificada del poder: Emi la recogió en la Tercera Sala (fecha no precisada; lo informó el 08/12/2026).")
pon(ES, "O12", "si la Sala ya acordó el apersonamiento del INDEP en el expediente laboral y con qué domicilio", AUD + " (punto 6: «apersonado» solo con acuerdo y poder devuelto)",
    viejo="si el INDEP está apersonado en el expediente laboral y con qué domicilio")
pon(HO, "E11", "Ver si la Tercera Sala ya acordó el apersonamiento (en el Colegiado la personalidad está reconocida desde el 27/10/2026) y con qué domicilio. Preguntar a Emi dónde recogió la copia certificada del poder (Tercera Sala o Colegiado). ¿Ya se firmó el nuevo laudo?",
    AP + "; " + AUD,
    viejo="Ver si la Tercera Sala ya acordó el apersonamiento (el poder ya se devolvió el 08/12; en el Colegiado está reconocido desde el 27/10/2026) y con qué domicilio. ¿Ya se firmó el nuevo laudo?")
pon(BI, "B45", "Sin precisar · " + CHAT, AP + "; " + AUD)
pon(BI, "C45", LUGAR[0].upper() + LUGAR[1:], AP + "; " + AUD)
pon(BI, "G45", str(wb[BI]["G45"].value) + " Preguntar a Emi dónde recogió la copia.", AUD)

# 2. 08/12 fue informe por chat, no visita
pon(ES, "A2", "visitas del 02 y 03/12, lo que Emi informó por chat el 08/12", AUD, viejo="visitas del 02, 03 y 08/12")
pon(ES, "A2", "Verde, apersonado; ámbar, acordado o poder devuelto pero falta lo otro, o apersonamiento electrónico sin poder físico que devolver (pregunta abierta a Emi); rojo claro, presentado sin acuerdo, no apersonado o sin dato.",
    AUD, viejo="Verde, apersonado; ámbar, acordado o poder devuelto pero falta lo otro; rojo claro, presentado sin acuerdo, no apersonado o sin dato.")
pon(ES, "A2", "(v8)", AUD, viejo="(v7)")
pon(BI, "B44", "TFCA · " + CHAT, AUD)
pon(BI, "B46", "TFCA (sede sin precisar) · " + CHAT, AUD)
pon(BI, "E44", "Emi recogió las dos copias certificadas del poder de la Octava Sala; que correspondan al 1033/15 y al 256/17 es inferencia (son los dos asuntos de esa Sala con devolución pendiente). Fecha de recogida no precisada; lo informó Emi el 08/12/2026 (la fila va con esa fecha).",
    AP, viejo="Emi recogió las copias certificadas del poder de los dos expedientes. Fecha de recogida no precisada; lo informó Emi el 08/12/2026 (la fila va con esa fecha).")
pon(BI, "A2", str(wb[BI]["A2"].value) + " Las filas del 08/12/2026 son lo que Emi informó por chat ese día, no visitas.", AUD)

# 3. 1023/15: apersonamiento electrónico
pon(ES, "J14", "Acordado en el Colegiado; apersonamiento electrónico, sin poder físico que devolver (pregunta abierta a Emi) · DT 1110/2026: presentado el 01/12/2026 a las 12:25 (acuse 18209158/2026); personalidad reconocida el 02/12/2026",
    CTRL + "; " + AUD)
wb[ES]["J14"].fill = copy.copy(AMBAR)
pon(ES, "I14", "presentó su apersonamiento electrónico el 01/12/2026", CTRL, viejo="se apersonó el 01/12/2026")
pon(ES, "K14", "el INDEP presentó su apersonamiento electrónico el 01/12/2026 a las 12:25 (acuse 18209158/2026, según el historial del control del licenciado)", CTRL,
    viejo="el INDEP se apersonó el 01/12/2026")
pon(ES, "K14", "; al ser electrónico no hay poder físico que devolver (pregunta abierta a Emi sobre cómo contarlo).", CTRL,
    viejo="; no consta que haya devuelto el poder.")
pon(AM, "K9", "El INDEP presentó su apersonamiento electrónico el 01/12/2026", CTRL, viejo="El INDEP se apersonó el 01/12/2026")
pon(AM, "L9", "01/12: apersonamiento electrónico del INDEP (12:25, acuse 18209158/2026).", CTRL, viejo="01/12: apersonamiento del INDEP.")
pon(HO, "E19", "Esperar respuesta de Emi sobre cómo contar el apersonamiento electrónico (01/12/2026, acuse 18209158/2026).", AUD,
    viejo="Confirmar si se devolvió el poder en el Colegiado.")

# 4. contradicciones internas
pon(BI, "F32", "Copias certificadas del poder recuperadas (contradice la fila 35; la recogida la informó Emi el 08/12).", AUD,
    viejo="Copias certificadas del poder recuperadas.")
pon(BO, "G11", "Recogida por Emi (fecha no precisada; lo informó el 08/12/2026).", AP + "; " + AUD, viejo="Por confirmar si la copia ya se recogió.")

# 5. 4801/04
pon(ES, "K8", "Sin acuerdo conocido. Ojo: el escrito pide agregar a autos la copia certificada del poder, no su devolución; con la definición de Emi no llegará a apersonado si no se pide que la devuelvan.",
    AP + "; " + AUD, viejo="Sin acuerdo conocido.")

# 6. «apersonado» donde no se cumple la definición
pon(AM, "L7", "personalidad del INDEP reconocida en el Colegiado 27/10/2026", AUD + " (punto 6)", viejo="INDEP apersonado 27/10/2026")
pon(AM, "K8", "En la Sala, el INDEP está apersonado (acuerdo de 26/11/2026 y Emi ya tiene la copia certificada del poder).", AUD + " (punto 6); " + AP,
    viejo="En la Sala, el INDEP está apersonado (acuerdo de 26/11/2026).")

# versión
pon(HO, "A2", "Corte de la v8", AUD, viejo="Corte de la v7")
for ws in wb:
    ws.oddHeader.right.text = "v8, 08/12/2026"
    ws.oddFooter.left.text = "Expedientes TFCA y San Lázaro · v8, 08/12/2026"
    ws.oddFooter.right.text = "Página &P de &N"
wb.properties.title = "Expedientes TFCA y San Lázaro (v8, 08/12/2026)"
wb.save(V8)
json.dump(cambios, open(SAL, "w"), ensure_ascii=False, indent=1)
print(len(cambios), "registros")
