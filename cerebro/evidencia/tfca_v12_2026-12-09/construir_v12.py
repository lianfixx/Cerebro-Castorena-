#!/usr/bin/env python3
"""v12 desde la v11 (f86f69a92369): visita del 09/12/2026 y lectura íntegra del DT 1151/2025 (4903/14).
Uso: python3 construir_v12.py <v11.xlsx> <v12.xlsx> <cambios.json>"""
import copy, datetime, json, sys
import openpyxl
from openpyxl.styles import PatternFill
V11, V12, SAL = sys.argv[1:4]
wb = openpyxl.load_workbook(V11)
D = "FUENTE_dichos_Emi_2026-12-09.md (entrega 77 de INDEP): visita del 09/12/2026, cita literal"
C = ("Cuaderno del DT 1151/2025 (fojas 2 a 32) y demanda laboral inicial del 4903/14, fotos de Emi del 09/12/2026 "
     "leídas íntegras (PDF en la entrega 77 de INDEP); maestro INDEP v39 (entrega 78, correcciones de la auditoría), Salas TFCA fila 74734")
V = "Versión de la tabla (v12, 09/12/2026)"
cambios = []
def pon(h, c, nuevo, fuente, viejo=None):
    cel = wb[h][c]; antes = cel.value
    if viejo is not None:
        assert str(antes).count(viejo) == 1, (h, c, viejo); nuevo = str(antes).replace(viejo, nuevo)
    assert nuevo != antes, (h, c)
    cel.value = nuevo
    cambios.append({"hoja": h, "celda": c, "antes": antes, "despues": nuevo, "fuente": fuente})
def rep(h, c, pares, fuente):
    t = str(wb[h][c].value)
    for viejo, nuevo in pares:
        assert t.count(viejo) == 1, (h, c, viejo); t = t.replace(viejo, nuevo)
    pon(h, c, t, fuente)
def mas(h, c, texto, fuente):
    pon(h, c, str(wb[h][c].value) + texto, fuente)
SIN = PatternFill(fill_type=None)
estilos = []
def sin_amarillo(h, c):
    cel = wb[h][c]; assert cel.fill.fgColor.rgb == "00FFF2CC"
    cel.fill = copy.copy(SIN); estilos.append({"hoja": h, "celda": c, "antes": "relleno amarillo FFF2CC (dato faltante)", "despues": "sin relleno (dato conseguido)"})
ES, HO, BI, AM = "Estado por expediente", "Hoy · pendientes", "Bitácora de visitas", "Amparos"
e, ho, am, bi = wb[ES], wb[HO], wb[AM], wb[BI]
assert (e["B6"].value, e["B11"].value, e["B13"].value, e["B18"].value) == ("4903/14", "1028/15", "929/17", "2638/16")
assert (ho["C10"].value, ho["C17"].value, ho["C18"].value, ho["C20"].value) == ("1028/15", "2638/16", "4903/14", "929/17")
assert (am["H6"].value, am["H8"].value) == ("DT 1151/2025", "DT 346/2026") and bi.max_row == 46

# ===== 4903/14 · DT 1151/2025 =====
rep(ES, "G6", [("DT 1151/2025, ponencia B.", "DT 1151/2025 (magistrado presidente Omar Clemente Delgado García, según el cuaderno), ponencia B (según el control y SISE)."),
               ("En la Sala: Secretaría General Auxiliar.", "En la Sala: Secretaría General Auxiliar; cuaderno de amparo 10970/2025.")], C)
pon(ES, "H6", "Pensión vitalicia de retiro del art. 52, fracción III, de las Condiciones Generales de Trabajo de Banrural, aumento de un nivel "
    "(art. 53) y diferencias de prestaciones (demanda de 14/02/2014 contra Banrural en liquidación, como patrón sustituto); la actora calcula "
    "la pensión en $10,971.15 mensuales. La ficha SISE del DT 1151/2025 lo resume como «nivelación de pensión».", C)
sin_amarillo(ES, "H6")
pon(ES, "I6", "Laudo absolutorio de la Primera Sala de 11/02/2025, notificado a la actora el 23/06/2025. Amparo directo de la actora presentado "
    "el 14/07/2025 y admitido el 21/10/2025: DT 1151/2025", C, viejo="En Tribunal Colegiado desde 2025. DT 1151/2025")
mas(ES, "K6", " Antecedente en el cuaderno: el 26/11/2025 el Colegiado reconoció la personalidad del Lic. Juan Antonio Arroyo Estrada por el "
    "INDEP (poder 73035) y glosó por extemporáneos sus alegatos del 25/11/2025 (promoción 4517); el domicilio registrado del INDEP en el DT "
    "es Vito Alessio Robles 147, del Lic. Arroyo.", C)
rep(ES, "L6", [("reclama el laudo de 11/02/2025 (nivelación de pensión); admitido 21/10/2025;",
                "reclama el laudo absolutorio de 11/02/2025 (SISE dice «nivelación de pensión»; la demanda es por pensión vitalicia de retiro); "
                "presentado 14/07/2025; admitido 21/10/2025 y notificado al INDEP por oficio 7840/2025, vía correo electrónico, el 24/10/2025;"),
               ("(Mgdo. Gustavo Sánchez Fierros, según el control, por verificar)",
                "(ponente: Mgdo. Gustavo Sánchez Fierros, según el control, por verificar; magistrado presidente: Omar Clemente Delgado García, según el cuaderno)"),
               ("26/11/2025 el apoderado del tercero interesado se apersonó y sus manifestaciones solo se glosaron por extemporáneas;",
                "25/11/2025 alegatos del INDEP (Lic. Arroyo Estrada), glosados por extemporáneos el 26/11/2025; en las fojas 2 a 32 "
                "fotografiadas no hay amparo adhesivo, y el oficio 2326/2025 de la Sala informa que el INDEP no promovió amparo propio;")], C)
pon(ES, "O6", "Falta conseguir el laudo de 11/02/2025 completo. Ver si el apersonamiento del 07/12 trae el domicilio y los "
    "autorizados del despacho (el registrado es el del Lic. Arroyo).", C,
    viejo="Falta conseguir: el laudo de 11/02/2025, de qué trata el juicio y quién presentó el escrito que se glosó por extemporáneo en 2025.")
pon(ES, "P6", "Carpeta en Drive: carátula; PDF del cuaderno del DT 1151/2025 (43 págs.) y de la demanda laboral inicial (33 págs.), fotos de Emi del 09/12/2026.", C)
mas(ES, "Q6", " Fotos del cuaderno del DT 1151/2025 y de la demanda laboral inicial (09/12/2026), leídas íntegras; maestro INDEP v38 (entrega 77).", C)

pon(AM, "F6", "10970/2025 (la Sala notificó la demanda de amparo al INDEP el 13/08/2025 con la cédula 9693/2025 de este amparo)", C)
sin_amarillo(AM, "F6")
pon(AM, "G6", "Tercer Tribunal Colegiado en Materia de Trabajo del Primer Circuito (magistrado presidente Omar Clemente Delgado García), ponencia B (según el control y SISE)", C)
pon(AM, "J6", "Laudo absolutorio de 11/02/2025 de la Primera Sala, notificado a la actora el 23/06/2025. La demanda (14/02/2014) reclama la "
    "pensión vitalicia de retiro del art. 52, fr. III, de las Condiciones Generales de Trabajo de Banrural; SISE lo resume como «nivelación de pensión».", C)
rep(AM, "K6", [("(Mgdo. Gustavo Sánchez Fierros, según el control, por verificar)",
                "(ponente: Mgdo. Gustavo Sánchez Fierros, según el control, por verificar; magistrado presidente: Omar Clemente Delgado García, según el cuaderno)")], C)
pon(AM, "L6", "14/07/2025: demanda de amparo de la actora. 13/08/2025: la Primera Sala la notifica al INDEP en Insurgentes 1931 (cédula "
    "9693/2025 del amparo 10970/25; recibió la Lic. Cinthia Aidé López Gutiérrez). 21/10/2025: admitido; notificado al INDEP por oficio 7840/2025, vía correo electrónico, el 24/10/2025; plazo para alegatos "
    "o amparo adhesivo del 27/10 al 18/11/2025, según el cuaderno. 25/11/2025: alegatos del INDEP (Lic. Juan Antonio Arroyo Estrada, poder "
    "73035), turnado a ponencia el mismo día (SISE). 26/11/2025: se reconoce la personalidad del Lic. Arroyo y los alegatos se glosan por "
    "extemporáneos (promoción 4517). En las fojas 2 a 32 fotografiadas no hay amparo adhesivo; el oficio 2326/2025 de la Sala informa "
    "que el INDEP no promovió amparo propio.", C)
mas(AM, "M6", " Según el cuaderno, los alegatos del INDEP fueron extemporáneos y en las fojas 2 a 32 fotografiadas no hay adhesivo; el "
    "auto admisorio advierte que la falta de promoción hará que precluya el derecho de quien obtuvo sentencia favorable para alegar "
    "posteriormente las violaciones procesales cometidas en su contra, siempre que haya estado en posibilidad de hacerlas valer.", C)
mas(AM, "P6", "; Fotos del cuaderno del DT 1151/2025 y de la demanda laboral inicial (09/12/2026), leídas íntegras", C)
mas(HO, "G18", "; Fotos del cuaderno del DT 1151/2025 (09/12/2026)", C)

# ===== 929/17 · DT 346/2026 =====
T41 = " Emi informó el 09/12/2026 que faltan 41 asuntos antes de listarlo («41 asuntos más antes de listarlo.»; no dijo quién se lo informó)."
mas(ES, "I13", T41, D)
mas(ES, "Q13", " Emi, visita del 09/12/2026 (DT 346/2026).", D)
mas(AM, "K8", T41, D)
mas(AM, "P8", "; Emi, visita del 09/12/2026", D)
mas(HO, "E20", " Según Emi (09/12), faltan 41 asuntos antes de listarlo; no dijo quién se lo informó.", D)
mas(HO, "G20", "; Emi, 09/12/2026", D)

# ===== 1028/15 =====
pon(ES, "G11", "Tercera Sala. El 09/12/2026 el 2.º cuaderno lo tiene el área de amparos y la promoción pendiente está en la Mesa 5 de "
    "Audiencias (Emi: «El 2do cuaderno lo tiene el área de amparos / La promoción lo tiene la Mesa 5 de Audiencias»; no dijo cuál promoción). "
    "Antes, Archivo de Sala (20/10/2026).", D, viejo="Tercera Sala, Archivo de Sala (20/10/2026).")
pon(ES, "I11", "Sin laudo y sin amparo conocido (el 09/12/2026 el 2.º cuaderno estaba en el área de amparos; el motivo, sin dato).", D, viejo="Sin laudo y sin amparo.")
pon(ES, "L11", "Ninguno conocido. El 09/12/2026 el 2.º cuaderno estaba en el área de amparos de la Tercera Sala; el motivo, sin dato.", D)
pon(ES, "N11", "Visitado el 09/12/2026 (Tercera Sala); no se dijo nueva fecha.", D)
pon(ES, "O11", "En la Mesa 5 de Audiencias: cuál es la promoción pendiente y si ya se acordó. En el área de amparos: por qué tiene el 2.º "
    "cuaderno. Acta de la audiencia", D, viejo="Acta de la audiencia")
mas(ES, "Q11", " Emi, visita del 09/12/2026.", D)
pon(HO, "B10", "3.ª Sala · piso 5 · Mesa 5 de Audiencias y área de amparos", D)
pon(HO, "E10", "Mesa 5 de Audiencias: pedir el acuerdo de la promoción pendiente (Emi no dijo cuál). Área de amparos: preguntar por qué tiene "
    "el 2.º cuaderno. Pedir el acta", D, viejo="Pedir el acta")
pon(HO, "F10", "Visitado el 09/12; no se dijo nueva fecha.", D)
mas(HO, "G10", "; Emi, 09/12/2026", D)

# ===== 2638/16 =====
N2638 = ("Emi lo anotó como «2638/15» (sic); se asienta en el 2638/16 por ser el que estaba en digitalización, pero en la Octava Sala "
         "existe un 2638/15 ajeno (Granados Lince contra Nacional Financiera): confirmar con Emi.")
pon(ES, "G18", "Octava Sala, en digitalización (19/11 y 09/12/2026); el 09/12/2026 Emi dejó sus datos. Antes, Mesa 8 de amparos "
    "(referencia de 10/10/2022).", D)
pon(ES, "I18", "(19/11 y 09/12/2026)", D, viejo="(19/11/2026)")
pon(ES, "N18", "Enero de 2027, sin día (Emi, 09/12: «Sigue en digitalización, dejé mis datos y volver en Enero.»). La indicación anterior, "
    "del 19/11, era antes de la 2.ª semana de diciembre.", D)
mas(ES, "O18", " " + N2638, D)
mas(ES, "Q18", " Emi, visita del 09/12/2026 (anotado «2638/15»).", D)
mas(HO, "E17", " " + N2638, D)
pon(HO, "F17", "Enero de 2027, sin día (dicho el 09/12).", D)
mas(HO, "G17", "; Emi, 09/12/2026", D)

# ===== Bitácora =====
dia = datetime.datetime(2026, 12, 9)
filas = [
    (dia, "TFCA", "Tercera Sala", "1028/15",
     "Emi preguntó por el expediente: «El 2do cuaderno lo tiene el área de amparos / La promoción lo tiene la Mesa 5 de Audiencias».",
     "2.º cuaderno en el área de amparos; promoción pendiente en la Mesa 5 de Audiencias (no dijo cuál).",
     "Acuerdo de la promoción en la Mesa 5; por qué el 2.º cuaderno está en el área de amparos.", D),
    (dia, "TFCA", "Octava Sala", "2638/16 (Emi anotó «2638/15»)",
     "«Sigue en digitalización, dejé mis datos y volver en Enero.»", "Sigue en digitalización; Emi dejó sus datos.",
     "Volver en enero de 2027 (sin día). Confirmar con Emi que es el 2638/16.", D),
    (dia, "San Lázaro", "1.er TCC Trabajo, 1.er Circuito", "929/17", "DT 346/2026: «41 asuntos más antes de listarlo.»",
     "Sin listar; según Emi, 41 asuntos antes (no dijo quién se lo informó).", "Fecha de sesión; si el INDEP está reconocido como tercero interesado.", D),
    (dia, "San Lázaro", "3.er TCC Trabajo, 1.er Circuito", "4903/14",
     "Emi fotografió el cuaderno del DT 1151/2025 (fojas 2 a 32, 43 fotos) y la demanda laboral inicial (33 fotos); leídos íntegros el 09/12/2026.",
     "Laudo absolutorio de 11/02/2025; alegatos del INDEP de 2025 extemporáneos; sin adhesivo en las fojas fotografiadas y sin amparo propio (oficio 2326/2025). Detalle en «Amparos».",
     "Si ya se listó y si se acordó el apersonamiento del 07/12 (tercera semana de enero de 2027).",
     "Fotos de Emi del 09/12/2026 (PDF en la entrega 77 de INDEP); " + D),
]
ult = bi.max_row
for i, vals in enumerate(filas, 1):
    for c, v in enumerate(vals, 1):
        cel = bi.cell(ult + i, c, v); m = bi.cell(ult, c)
        cel.font, cel.border, cel.alignment, cel.number_format = copy.copy(m.font), copy.copy(m.border), copy.copy(m.alignment), m.number_format
        cambios.append({"hoja": BI, "celda": cel.coordinate, "antes": None, "despues": v if not isinstance(v, datetime.datetime) else v.strftime("%d/%m/%Y"), "fuente": vals[7]})
bi.auto_filter.ref = "A4:H%d" % bi.max_row

# ===== versión =====
rep(ES, "A2", [("(v11)", "(v12)"), ("Corte del 08/12/2026 (v12): visitas del 02 y 03/12, ",
                                      "Corte del 09/12/2026 (v12): visitas del 02, 03 y 09/12, fotos del cuaderno del DT 1151/2025 y de la demanda del 4903/14 (09/12), ")], V)
pon(HO, "A2", "Corte de la v12: 09/12/2026, con la visita de ese día y la compilación de apersonamientos del 08/12.", V,
    viejo="Corte de la v11: 08/12/2026, con la compilación de apersonamientos actualizada ese día.")
pon(AM, "A2", "Actualizado el 09/12/2026.", V, viejo="Actualizado el 08/12/2026.")
for ws in wb:
    ws.oddHeader.right.text = "v12, 09/12/2026"
    ws.oddFooter.left.text = "Expedientes TFCA y San Lázaro · v12, 09/12/2026"
    ws.oddFooter.right.text = "Página &P de &N"
wb.properties.title = "Expedientes TFCA y San Lázaro (v12, 09/12/2026)"
wb.save(V12)
json.dump({"celdas": cambios, "estilos": estilos}, open(SAL, "w"), ensure_ascii=False, indent=1, default=str)
print(len(cambios), "celdas;", len(estilos), "estilos")
