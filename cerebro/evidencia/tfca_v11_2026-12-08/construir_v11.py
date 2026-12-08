#!/usr/bin/env python3
"""v11 desde la v10 (ec63d5725547): restos que encontró la segunda auditoría (08/12/2026).
Uso: python3 construir_v11.py <v10.xlsx> <v11.xlsx> <cambios.json>"""
import json, sys
import openpyxl
V10, V11, SAL = sys.argv[1:4]
wb = openpyxl.load_workbook(V10)
AUD = "Segunda auditoría de la v10 (08/12/2026), transmitida por el agente principal"
DICH = "FUENTE_dichos_Emi_2026-12-08_v4.md (entrega 73 de INDEP): cita literal"
cambios = []
def pon(h, c, nuevo, fuente, viejo=None):
    cel = wb[h][c]; antes = cel.value
    if viejo is not None:
        assert str(antes).count(viejo) == 1, (h, c, viejo); nuevo = str(antes).replace(viejo, nuevo)
    assert nuevo != antes, (h, c)
    cel.value = nuevo
    cambios.append({"hoja": h, "celda": c, "antes": antes, "despues": nuevo, "fuente": fuente})
ES, HO, BI, AM = "Estado por expediente", "Hoy · pendientes", "Bitácora de visitas", "Amparos"
assert wb[AM]["H7"].value == "DT 1131/2025" and wb[AM]["H9"].value == "DT 1110/2026" and wb[AM]["H6"].value == "DT 1151/2025"
assert wb[HO]["C15"].value == "1033/15" and wb[HO]["C16"].value == "256/17" and wb[BI]["D45"].value == "927/17" and wb[BI]["D46"].value == "929/17"
assert wb[ES]["B6"].value == "4903/14" and wb[ES]["B12"].value == "927/17" and wb[ES]["B14"].value == "1023/15"
# 1. sin fechas estimadas del cumplimiento
pon(AM, "N7", "Informe de cumplimiento de la Sala: plazo de la autoridad, pendiente de verificar (el licenciado lo marca por verificar).", AUD,
    viejo="El licenciado estima el informe de cumplimiento de la Sala hacia el 24/12/2026 o el 12/01/2027 (plazo de la autoridad; cómputo por verificar, no calculado aquí).")
# 2. DT 1110/2026
pon(AM, "I9", "El INDEP no figuraba; personalidad reconocida el 02/12/2026.", AUD, viejo="El INDEP no figura.")
pon(AM, "K9", "Sin turno a ponencia al 02/12/2026 (SISE); la carátula trae la nota «turnar 8/dic/26», por verificar.", AUD,
    viejo="Sin turno a ponencia al 02/12/2026; la carátula trae la nota «turnar 8/dic/26».")
# 3. Hoy: el acuerdo ya está en las fotos
AV = "El acuerdo que pidió el licenciado ya está en las fotos del 27/11 (foja %s); avisarle."
pon(HO, "E15", AV % "724 en el 1033/15", AUD, viejo="Pedir el acuerdo publicado el 23/11.")
pon(HO, "E16", AV % "1011 en el 256/17", AUD, viejo="Pedir el acuerdo publicado el 10/11.")
# 4. Bitácora
pon(BI, "E45", "Sin efecto para el 927/17 (la copia era del 929/17, Quinta Sala; corrección de Emi de las 12:09). " + str(wb[BI]["E45"].value), AUD)
pon(BI, "D45", "927/17 (sin efecto) · 929/17", AUD)
pon(BI, "B46", "TFCA · informado por Emi en el chat el 08/12; no es visita", AUD)
pon(BI, "C46", "Quinta Sala (según Emi, 12:09)", AUD)
pon(BI, "G31", str(wb[BI]["G31"].value) + " (resuelto: Emi informó el 08/12 que ya las recogió)", AUD)
# 5. citas literales
pon(BI, "C45", "«El poder se recogió el las Salas y es en la quinta sala» (sic)", DICH, viejo="«El poder se recogió en las Salas y es en la quinta sala»")
pon(ES, "K14", "«Si cuéntalo por favor» (sic)", DICH, viejo="«Sí, cuéntalo por favor»")
# 6. hipótesis del control
pon(AM, "F7", "30736/2025 (según el control del licenciado, por verificar)", AUD)
pon(ES, "L12", "Referencia TFCA 30736/2025 (según el control del licenciado, por verificar).", AUD, viejo="Referencia TFCA 30736/2025.")
pon(ES, "L6", "ponencia B (Mgdo. Gustavo Sánchez Fierros, según el control, por verificar)", AUD, viejo="ponencia B (Mgdo. Gustavo Sánchez Fierros)")
pon(AM, "K6", "ponencia B (Mgdo. Gustavo Sánchez Fierros, según el control, por verificar)", AUD, viejo="ponencia B (Mgdo. Gustavo Sánchez Fierros)")
# 7. versión
pon(ES, "A2", "(v11)", AUD, viejo="(v10)")
pon(HO, "A2", "Corte de la v11", AUD, viejo="Corte de la v10")
for ws in wb:
    ws.oddHeader.right.text = "v11, 08/12/2026"
    ws.oddFooter.left.text = "Expedientes TFCA y San Lázaro · v11, 08/12/2026"
    ws.oddFooter.right.text = "Página &P de &N"
wb.properties.title = "Expedientes TFCA y San Lázaro (v11, 08/12/2026)"
wb.save(V11)
json.dump(cambios, open(SAL, "w"), ensure_ascii=False, indent=1)
print(len(cambios))
