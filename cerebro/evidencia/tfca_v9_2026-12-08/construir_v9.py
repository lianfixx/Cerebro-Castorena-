#!/usr/bin/env python3
"""v9 desde la v8 (859450fb5895): respuestas de Emi de las 11:54 del 08/12/2026.
Uso: python3 construir_v9.py <v8.xlsx> <v9.xlsx> <cambios.json>"""
import copy, json, sys
import openpyxl
from openpyxl.styles import PatternFill
V8, V9, SAL = sys.argv[1:4]
wb = openpyxl.load_workbook(V8)
VERDE = PatternFill("solid", fgColor="E2EFDA")
R1 = "Emi, 08/12/2026 11:54: «Sí, cuéntalo por favor» (apersonamiento electrónico acordado = apersonado); APERSONAMIENTOS_0812.md"
R2 = "Emi, 08/12/2026 11:54: «El poder se recogió en las Salas y es en la quinta sala»; APERSONAMIENTOS_0812.md"
LIT = "Sobre el lugar, Emi dijo el 08/12/2026 a las 11:54: «El poder se recogió en las Salas y es en la quinta sala». El 927/17 es de la Tercera Sala; queda la pregunta abierta de si esa copia era del 929/17 (Quinta Sala)"
cambios = []
def pon(h, c, nuevo, fuente, viejo=None):
    cel = wb[h][c]; antes = cel.value
    if viejo is not None:
        assert str(antes).count(viejo) == 1, (h, c, viejo); nuevo = str(antes).replace(viejo, nuevo)
    assert nuevo != antes, (h, c)
    cel.value = nuevo
    cambios.append({"hoja": h, "celda": c, "antes": antes, "despues": nuevo, "fuente": fuente})
ES, HO, BI = "Estado por expediente", "Hoy · pendientes", "Bitácora de visitas"
assert wb[ES]["B12"].value == "927/17" and wb[ES]["B14"].value == "1023/15" and wb[HO]["C11"].value == "927/17" and wb[HO]["C19"].value == "1023/15" and wb[BI]["D45"].value == "927/17"
# 1. 1023/15
pon(ES, "J14", "Apersonado en el Colegiado (electrónico) · apersonamiento del 01/12/2026, 12:25, acuse 18209158/2026; personalidad reconocida el 02/12/2026; Emi decidió el 08/12 que cuenta como apersonado", R1)
wb[ES]["J14"].fill = copy.copy(VERDE)
pon(ES, "K14", "; es electrónico, sin poder físico que devolver, y Emi decidió el 08/12/2026 (11:54) que cuenta como apersonado («Sí, cuéntalo por favor»).", R1,
    viejo="; al ser electrónico no hay poder físico que devolver (pregunta abierta a Emi sobre cómo contarlo).")
pon(HO, "E19", "DT 1110/2026. Acuerdo", R1, viejo="DT 1110/2026. Esperar respuesta de Emi sobre cómo contar el apersonamiento electrónico (01/12/2026, acuse 18209158/2026). Acuerdo")
pon(ES, "A2", "«Apersonado» quiere decir que ya acordaron el apersonamiento y devolvieron el poder (definición de Emi del 08/12/2026); si el apersonamiento es electrónico y está acordado, también cuenta (Emi, 08/12/2026 11:54). Verde, apersonado; ámbar, acordado o poder devuelto pero falta lo otro; rojo claro, presentado sin acuerdo, no apersonado o sin dato.", R1,
    viejo="«Apersonado» quiere decir que ya acordaron el apersonamiento y devolvieron el poder (definición de Emi del 08/12/2026). Verde, apersonado; ámbar, acordado o poder devuelto pero falta lo otro, o apersonamiento electrónico sin poder físico que devolver (pregunta abierta a Emi); rojo claro, presentado sin acuerdo, no apersonado o sin dato.")
pon(ES, "A2", "(v9)", R1, viejo="(v8)")
# 2. 927/17
pon(ES, "J12", "Poder devuelto, acuerdo por confirmar · copia certificada recogida por Emi; fecha no precisada (lo informó el 08/12/2026). " + LIT + ". El acuerdo de la Tercera Sala «está por verse» (Emi). En el Colegiado, personalidad reconocida el 27/10/2026", R2)
pon(ES, "K12", "Copia certificada del poder: Emi la recogió; fecha no precisada (lo informó el 08/12/2026). " + LIT + ".", R2,
    viejo="Copia certificada del poder: Emi la recogió; lugar no precisado (Tercera Sala o Colegiado); pregunta abierta a Emi; fecha no precisada (lo informó el 08/12/2026).")
pon(HO, "E11", "Preguntar a Emi si la copia certificada que recogió en la Quinta Sala («El poder se recogió en las Salas y es en la quinta sala») era del 929/17; el 927/17 es de la Tercera Sala.", R2,
    viejo="Preguntar a Emi dónde recogió la copia certificada del poder (Tercera Sala o Colegiado).")
pon(BI, "B45", "Salas del TFCA (Quinta Sala, según Emi) · informado por Emi en el chat el 08/12; no es visita", R2)
pon(BI, "C45", "Quinta Sala, según Emi: «El poder se recogió en las Salas y es en la quinta sala» (el 927/17 es de la Tercera Sala)", R2)
pon(BI, "G45", "Preguntar a Emi si esa copia era del 929/17 (Quinta Sala).", R2, viejo="Preguntar a Emi dónde recogió la copia.")
pon(HO, "A2", "Corte de la v9", R1, viejo="Corte de la v8")
for ws in wb:
    ws.oddHeader.right.text = "v9, 08/12/2026"
    ws.oddFooter.left.text = "Expedientes TFCA y San Lázaro · v9, 08/12/2026"
    ws.oddFooter.right.text = "Página &P de &N"
wb.properties.title = "Expedientes TFCA y San Lázaro (v9, 08/12/2026)"
wb.save(V9)
json.dump(cambios, open(SAL, "w"), ensure_ascii=False, indent=1)
print(len(cambios))
