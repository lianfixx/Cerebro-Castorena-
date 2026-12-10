#!/usr/bin/env python3
"""v13 desde la v12 (cd6060f3ca95): aclaraciones de Emi del 09/12/2026 (19:09) sobre el 1028/15 y el 2638/16.
Uso: python3 construir_v13.py <v12.xlsx> <v13.xlsx> <cambios.json>"""
import copy, datetime, json, sys
import openpyxl
V12, V13, SAL = sys.argv[1:4]
wb = openpyxl.load_workbook(V12)
A = "FUENTE_dichos_Emi_2026-12-09_v2.md (entrega 79 de INDEP): aclaraciones de Emi del 09/12/2026, 19:09, cita literal; maestro INDEP v40"
CAL = "Encargo del agente principal (09/12/2026): evento en el calendario de Emi el 11/01/2027, fecha elegida por Claude"
V = "Versión de la tabla (v13, 09/12/2026)"
cambios = []
def pon(h, c, nuevo, fuente, viejo=None):
    cel = wb[h][c]; antes = cel.value
    if viejo is not None:
        assert str(antes).count(viejo) == 1, (h, c, viejo); nuevo = str(antes).replace(viejo, nuevo)
    assert nuevo != antes, (h, c)
    cel.value = nuevo
    cambios.append({"hoja": h, "celda": c, "antes": antes, "despues": nuevo, "fuente": fuente})
def mas(h, c, texto, fuente): pon(h, c, str(wb[h][c].value) + texto, fuente)
ES, HO, BI = "Estado por expediente", "Hoy · pendientes", "Bitácora de visitas"
e, ho, bi = wb[ES], wb[HO], wb[BI]
assert (e["B11"].value, e["B18"].value, ho["C10"].value, ho["C17"].value, bi.max_row) == ("1028/15", "2638/16", "1028/15", "2638/16", 50)

# 1028/15
pon(ES, "G11", "la promoción pendiente, que es nuestro escrito de apersonamiento (aclaración de Emi, 19:09: «La de nuestro escrito de "
    "apersonamiento»), está en la Mesa 5 de Audiencias (Emi: «El 2do cuaderno lo tiene el área de amparos / La promoción lo tiene la Mesa 5 "
    "de Audiencias»). El escrito presentado que consta es el del 14/10/2026.", A,
    viejo="la promoción pendiente está en la Mesa 5 de Audiencias (Emi: «El 2do cuaderno lo tiene el área de amparos / La promoción lo tiene la Mesa 5 de Audiencias»; no dijo cuál promoción).")
mas(ES, "K11", " El 09/12/2026 el escrito de apersonamiento estaba en la Mesa 5 de Audiencias, sin acuerdo conocido (aclaración de Emi, 19:09); el "
    "presentado que consta es el del 14/10/2026 y el preparado el 01/12/2026 no consta presentado.", A)
pon(ES, "O11", "En la Mesa 5 de Audiencias: pedir el acuerdo de nuestro escrito de apersonamiento. En el área de amparos: por qué tiene el 2.º "
    "cuaderno (motivo desconocido).", A, viejo="En la Mesa 5 de Audiencias: cuál es la promoción pendiente y si ya se acordó. En el área de amparos: por qué tiene el 2.º cuaderno.")
mas(ES, "Q11", " Aclaración de Emi del 09/12/2026, 19:09.", A)
pon(HO, "E10", "Mesa 5 de Audiencias: pedir el acuerdo de nuestro escrito de apersonamiento (el presentado que consta es el del 14/10/2026). Área de "
    "amparos: preguntar por qué tiene el 2.º cuaderno. Pedir el acta de la audiencia del 19/11/2026: si se presentó la testigo y cuál es la nueva fecha.", A,
    viejo="Mesa 5 de Audiencias: pedir el acuerdo de la promoción pendiente (Emi no dijo cuál). Área de amparos: preguntar por qué tiene el 2.º cuaderno. "
    "Pedir el acta de la audiencia del 19/11/2026: si se presentó la testigo y cuál es la nueva fecha. Pedir que se acuerde el apersonamiento presentado "
    "sin acuerdo (escrito del 14/10/2026; el licenciado preparó otro el 01/12).")
mas(HO, "G10", " (aclaración de las 19:09)", A)

# 2638/16
R2638 = ("se asienta en el 2638/16 por razonamiento: es el único 2638 de la cartera y ya estaba en digitalización desde el 19/11/2026; el "
         "2638/15 de la Octava Sala (Granados Lince contra Nacional Financiera) es ajeno. Emi lo confirmará después («Preguntaré después», 09/12/2026, 19:09).")
V2638 = ("se asienta en el 2638/16 por ser el que estaba en digitalización, pero en la Octava Sala existe un 2638/15 ajeno (Granados Lince "
         "contra Nacional Financiera): confirmar con Emi.")
pon(ES, "O18", R2638, A, viejo=V2638)
pon(HO, "E17", R2638, A, viejo=V2638)
mas(ES, "N18", " Evento en el calendario de Emi para volver el 11/01/2027: fecha elegida por Claude, no dicha por la Sala.", CAL)
pon(HO, "F17", "Enero de 2027, sin día (dicho el 09/12). Evento en el calendario de Emi el 11/01/2027 (fecha elegida por Claude).", CAL)
mas(ES, "Q18", " Aclaración de Emi del 09/12/2026, 19:09.", A)
mas(HO, "G17", " (aclaración de las 19:09)", A)

# Bitácora: dos filas de lo informado por chat (no son visitas)
dia = datetime.datetime(2026, 12, 9)
S = "TFCA · informado por Emi en el chat el 09/12 (19:09); no es visita"
filas = [
    (dia, S, "Tercera Sala", "1028/15", "Emi aclaró cuál es la promoción que está en la Mesa 5 de Audiencias: «La de nuestro escrito de apersonamiento».",
     "Es nuestro escrito de apersonamiento; el presentado que consta es el del 14/10/2026.", "Pedir su acuerdo en la Mesa 5; por qué el 2.º cuaderno está en el área de amparos.", A),
    (dia, S, "Octava Sala", "2638/16 (Emi anotó «2638/15»)", "Sobre el número: «Preguntaré después, pero razona tú cuál es y no alucines.»",
     "Se asienta en el 2638/16: único 2638 de la cartera, ya en digitalización desde el 19/11/2026.",
     "Emi lo confirmará. Volver en enero de 2027; evento en su calendario el 11/01/2027 (fecha elegida por Claude).", A),
]
ult = bi.max_row
for i, vals in enumerate(filas, 1):
    for c, v in enumerate(vals, 1):
        cel = bi.cell(ult + i, c, v); m = bi.cell(ult, c)
        cel.font, cel.border, cel.alignment, cel.number_format = copy.copy(m.font), copy.copy(m.border), copy.copy(m.alignment), m.number_format
        cambios.append({"hoja": BI, "celda": cel.coordinate, "antes": None, "despues": v if not isinstance(v, datetime.datetime) else v.strftime("%d/%m/%Y"), "fuente": vals[7]})
bi.auto_filter.ref = "A4:H%d" % bi.max_row

# versión
pon(ES, "A2", "Corte del 09/12/2026 (v13): visitas del 02, 03 y 09/12, aclaraciones de Emi del 09/12 (19:09), ", V,
    viejo="Corte del 09/12/2026 (v12): visitas del 02, 03 y 09/12, ")
pon(HO, "A2", "Corte de la v13: 09/12/2026, con la visita de ese día, las aclaraciones de Emi de las 19:09 y", V, viejo="Corte de la v12: 09/12/2026, con la visita de ese día y")
for ws in wb:
    ws.oddHeader.right.text = "v13, 09/12/2026"
    ws.oddFooter.left.text = "Expedientes TFCA y San Lázaro · v13, 09/12/2026"
    ws.oddFooter.right.text = "Página &P de &N"
wb.properties.title = "Expedientes TFCA y San Lázaro (v13, 09/12/2026)"
wb.save(V13)
json.dump({"celdas": cambios, "estilos": []}, open(SAL, "w"), ensure_ascii=False, indent=1, default=str)
print(len(cambios), "celdas")
