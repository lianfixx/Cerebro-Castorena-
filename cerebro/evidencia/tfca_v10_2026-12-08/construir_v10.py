#!/usr/bin/env python3
"""v10 desde la v9 (8e68f71c52ad): corrección de Emi de las 12:09 del 08/12/2026 («Me confundí justo, recogí la copia del que está en la quinta sala»).
Uso: python3 construir_v10.py <v9.xlsx> <v10.xlsx> <cambios.json>"""
import copy, json, sys
import openpyxl
from openpyxl.styles import PatternFill
V9, V10, SAL = sys.argv[1:4]
wb = openpyxl.load_workbook(V9)
AMBAR = PatternFill("solid", fgColor="FFE699")
F = "Emi, 08/12/2026 12:09: «Me confundí justo, recogí la copia del que está en la quinta sala»; APERSONAMIENTOS_0812.md"
LIT = "Corrección de Emi (08/12/2026, 12:09): «Me confundí justo, recogí la copia del que está en la quinta sala»; la copia que se atribuyó al 927/17 era del 929/17 (Quinta Sala)"
cambios = []
def pon(h, c, nuevo, fuente, viejo=None):
    cel = wb[h][c]; antes = cel.value
    if viejo is not None:
        assert str(antes).count(viejo) == 1, (h, c, viejo); nuevo = str(antes).replace(viejo, nuevo)
    assert nuevo != antes, (h, c)
    cel.value = nuevo
    cambios.append({"hoja": h, "celda": c, "antes": antes, "despues": nuevo, "fuente": fuente})
ES, HO, BI = "Estado por expediente", "Hoy · pendientes", "Bitácora de visitas"
assert wb[ES]["B12"].value == "927/17" and wb[ES]["B13"].value == "929/17" and wb[HO]["C11"].value == "927/17" and wb[BI]["D45"].value == "927/17" and wb[BI]["D46"].value == "929/17"
pon(ES, "J12", "Acordado, falta el poder · en el Colegiado (DT 1131/2025) se reconoció la personalidad el 27/10/2026; no consta que se devolviera el poder ni que el apersonamiento fuera electrónico. En la Tercera Sala no hay acuerdo conocido («eso está por verse», Emi). " + LIT, F)
wb[ES]["J12"].fill = copy.copy(AMBAR)
pon(ES, "K12", "No consta que se haya devuelto el poder ni que el apersonamiento en el Colegiado fuera electrónico. " + LIT + ". Si la Sala ya acordó el apersonamiento «está por verse» (Emi, 08/12/2026).", F,
    viejo="Copia certificada del poder: Emi la recogió; fecha no precisada (lo informó el 08/12/2026). Sobre el lugar, Emi dijo el 08/12/2026 a las 11:54: «El poder se recogió en las Salas y es en la quinta sala». El 927/17 es de la Tercera Sala; queda la pregunta abierta de si esa copia era del 929/17 (Quinta Sala). Si la Sala ya acordó el apersonamiento «está por verse» (Emi, 08/12/2026).")
pon(ES, "Q12", "Emi, 08/12/2026 (lugar de las fotos del 03/12; la copia certificada que se le atribuyó era del 929/17, corrección de las 12:09)", F,
    viejo="Emi, 08/12/2026 (copia certificada; lugar de las fotos del 03/12)")
pon(ES, "K13", "Copia certificada del poder: Emi ya la tiene; la recogió en la Quinta Sala (aclaración de Emi, 08/12/2026, 12:09: «Me confundí justo, recogí la copia del que está en la quinta sala»; fecha de entrega no precisada).", F,
    viejo="Copia certificada del poder: Emi ya la tiene (dicho de Emi, 08/12/2026; fecha de entrega no precisada).")
pon(HO, "E11", "Ver si la Tercera Sala acordó el apersonamiento y con qué domicilio. Confirmar si el apersonamiento en el Colegiado (DT 1131/2025, personalidad reconocida el 27/10/2026) fue electrónico o si hay poder por recoger. ¿Ya se firmó el nuevo laudo?", F,
    viejo="Ver si la Tercera Sala ya acordó el apersonamiento (en el Colegiado la personalidad está reconocida desde el 27/10/2026) y con qué domicilio. Preguntar a Emi si la copia certificada que recogió en la Quinta Sala («El poder se recogió en las Salas y es en la quinta sala») era del 929/17; el 927/17 es de la Tercera Sala. ¿Ya se firmó el nuevo laudo?")
pon(BI, "E45", str(wb[BI]["E45"].value) + " Corrección de Emi (12:09): la copia era del 929/17, de la Quinta Sala, no del 927/17 («Me confundí justo, recogí la copia del que está en la quinta sala»).", F)
pon(BI, "F45", "Sin efecto para el 927/17: la copia recogida era del 929/17 (corrección de Emi, 12:09). Se conserva la fila como registro.", F)
pon(BI, "G45", "Confirmar si en la Tercera Sala hay acuerdo sobre el apersonamiento del INDEP.", F)
pon(BI, "E46", str(wb[BI]["E46"].value) + " Emi aclaró a las 12:09 que la recogió en la Quinta Sala; es la misma copia que la fila anterior atribuyó por error al 927/17.", F)
pon(BI, "H46", str(wb[BI]["H46"].value) + "; corrección de Emi de las 12:09", F)
pon(ES, "A2", "(v10)", F, viejo="(v9)")
pon(HO, "A2", "Corte de la v10", F, viejo="Corte de la v9")
for ws in wb:
    ws.oddHeader.right.text = "v10, 08/12/2026"
    ws.oddFooter.left.text = "Expedientes TFCA y San Lázaro · v10, 08/12/2026"
    ws.oddFooter.right.text = "Página &P de &N"
wb.properties.title = "Expedientes TFCA y San Lázaro (v10, 08/12/2026)"
wb.save(V10)
json.dump(cambios, open(SAL, "w"), ensure_ascii=False, indent=1)
print(len(cambios))
