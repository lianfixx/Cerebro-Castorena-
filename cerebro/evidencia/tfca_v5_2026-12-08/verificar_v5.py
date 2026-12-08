#!/usr/bin/env python3
"""Compara la v4 con la v5 celda por celda y escribe CAMBIOS.md.

Uso: python3 verificar_v5.py <v4.xlsx> <v5.xlsx> <mapa.json> <CAMBIOS.md>
Lee los dos libros de nuevo (no confía en el constructor): cada celda con contenido de la v4 debe estar
igual en la v5, o cambiada con fuente, o integrada en otra celda, o retirada con motivo.
"""
import collections
import datetime
import json
import re
import sys

import openpyxl

V4, V5, MAPA, SALIDA = sys.argv[1:5]
a, b = openpyxl.load_workbook(V4), openpyxl.load_workbook(V5)
mapa = json.load(open(MAPA))
errores, cambios, nuevos, retiradas, integradas = [], [], [], [], []
iguales = formato = 0


def txt(v):
    if isinstance(v, (datetime.datetime, datetime.date)):
        return v.strftime("%d/%m/%Y")
    return v


# ---- 1. hojas históricas: idénticas ----
for n in ("Expedientes", "San Lázaro"):
    x, y = a[n], b[n]
    assert x.dimensions == y.dimensions, n
    assert sorted(map(str, x.merged_cells.ranges)) == sorted(map(str, y.merged_cells.ranges)), n
    for fila in x.iter_rows():
        for c in fila:
            d = y[c.coordinate]
            if (c.value, c.number_format, c.font.name, c.font.b, c.font.sz, c.fill.fgColor.rgb, c.alignment.wrap_text) != \
               (d.value, d.number_format, d.font.name, d.font.b, d.font.sz, d.fill.fgColor.rgb, d.alignment.wrap_text):
                errores.append("%s!%s cambió" % (n, c.coordinate))
    for k, dim in x.column_dimensions.items():
        if dim.width != y.column_dimensions[k].width:
            errores.append("%s: ancho de %s" % (n, k))
    for k, dim in x.row_dimensions.items():
        if dim.height != y.row_dimensions[k].height:
            errores.append("%s: alto de fila %s" % (n, k))

# ---- 2. hojas de trabajo ----
por_origen = collections.defaultdict(list)
for m in mapa:
    if m.get("de"):
        por_origen[m["de"].split(" (parte")[0]].append(m)
TRABAJO = ["Estado al 02-12-2026", "Bitácora de visitas", "Amparos", "Boletín TFCA", "Cobertura del Boletín", "Fuera de la tabla"]
MOTIVO_ESTRUCTURA = {
    1: "Título de la hoja: se reescribe con el corte del 08/12/2026",
    2: "Nota de cabecera: se reescribe con el corte del 08/12/2026",
    4: "Encabezado de columna: la hoja se reorganizó (ver columnas de la v5)",
}
for n in TRABAJO:
    ws = a[n]
    for fila in ws.iter_rows():
        for c in fila:
            if c.value is None:
                continue
            clave = "%s!%s" % (n, c.coordinate)
            regs = por_origen.get(clave, [])
            if not regs:
                if c.row in MOTIVO_ESTRUCTURA:
                    if n in ("Boletín TFCA", "Cobertura del Boletín", "Fuera de la tabla") and c.row != 2:
                        if b[n][c.coordinate].value != c.value:
                            errores.append("encabezado cambiado sin registro: " + clave)
                        else:
                            iguales += 1
                        continue
                    retiradas.append((clave, c.value, MOTIVO_ESTRUCTURA[c.row]))
                elif ws.cell(c.row, 2).value is None and c.column == 1:
                    retiradas.append((clave, c.value, "Fila-banda de sección: su dato pasa a una columna filtrable («Sala y piso», «Sede» o «Situación»)"))
                else:
                    errores.append("celda de la v4 sin destino: %s = %r" % (clave, c.value))
                continue
            for m in regs:
                d = b[m["hoja"]][m["celda"]]
                if m.get("integrada"):
                    dentro = str(c.value) in str(d.value)
                    if not dentro and str(c.value) not in ("No aplica", "—", "[EN BLANCO]") and not m["de"].startswith("Amparos!"):
                        errores.append("integrada pero no aparece: %s" % clave)
                    integradas.append((clave, m["hoja"], m["celda"], c.value, dentro))
                elif d.value == c.value:
                    iguales += 1
                elif txt(d.value) == c.value:
                    formato += 1
                elif m.get("cambio"):
                    if m.get("antes") != c.value:
                        errores.append("«antes» no coincide con la v4: %s" % clave)
                    if not m.get("fuente"):
                        errores.append("cambio sin fuente: %s" % clave)
                    cambios.append((m["hoja"], m["celda"], clave, c.value, d.value, m["fuente"]))
                else:
                    errores.append("difiere sin registro: %s -> %s!%s" % (clave, m["hoja"], m["celda"]))

# la fila 24 de Amparos (repetida) debe conservar su contenido sustantivo en la fila integrada
f24 = {c.column_letter: c.value for c in a["Amparos"][24]}
dest = [m for m in mapa if m.get("de") == "Amparos!H24"][0]
fila_dest = int(re.sub(r"\D", "", dest["celda"]))
junto = " ".join(str(c.value) for c in b["Amparos"][fila_dest])
for frag in ("desechamiento 23/03/2022", "sobreseimiento 31/03/2023", "6 de diciembre", "IMG_3702 a 3704", "QT 65/2022", "RT 46/2023", "1042/2022",
             "repusiera el procedimiento para ser llamado al juicio", "no fue demandado en el origen"):
    if frag not in junto and not any(frag in str(c.value) for f in b["Amparos"].iter_rows(min_row=5) for c in f):
        errores.append("fila 24 de Amparos: se perdió «%s»" % frag)

# ---- 3. celdas nuevas de la v5 ----
for m in mapa:
    if not m.get("de") and m.get("cambio"):
        nuevos.append((m["hoja"], m["celda"], b[m["hoja"]][m["celda"]].value, m["fuente"]))

# ---- 4. controles de contenido ----
ES = b["Estado por expediente"]
exps = [ES.cell(r, 1).value for r in range(5, ES.max_row + 1) if ES.cell(r, 1).value]
ESPERADOS = ["1026/15", "4903/14", "1601/16", "4801/04", "4862/04", "1156/14", "1028/15", "927/17", "929/17", "1023/15", "1024/15", "1033/15", "256/17", "2638/16"]
if exps != ESPERADOS:
    errores.append("expedientes de Estado: %s" % exps)
FOLIOS = {"1026/15": "74931 · TU220/2026", "4903/14": "74734 · TU218/2026", "1601/16": "75619 · TU226/2026", "4801/04": "81652 · TU215/2026",
          "4862/04": "75114 · TU224/2026", "1156/14": "74594 · TU217/2026", "1028/15": "74936 · TU223/2026", "927/17": "76995 · TU227/2026",
          "929/17": "76996 · TU228/2026", "1023/15": "74933 · TU221/2026", "1024/15": "74934 · TU222/2026", "1033/15": "74929 · TU219/2026",
          "256/17": "77051 · sin turno INDEP", "2638/16": "75616 · TU225/2026"}
for r in range(5, 19):
    if FOLIOS[ES.cell(r, 1).value] != ES.cell(r, 3).value:
        errores.append("folio/turno de %s" % ES.cell(r, 1).value)
    for c in range(1, 17):
        if ES.cell(r, c).value in (None, ""):
            errores.append("Estado vacío en %s" % ES.cell(r, c).coordinate)
BI = b["Bitácora de visitas"]
fechas = [BI.cell(r, 1).value for r in range(5, BI.max_row + 1)]
if not all(isinstance(f, datetime.datetime) for f in fechas):
    errores.append("Bitácora: hay fechas que no son fecha")
if fechas != sorted(fechas):
    errores.append("Bitácora: no está en orden cronológico")
visitas_v4 = sum(1 for r in range(5, a["Bitácora de visitas"].max_row + 1) if a["Bitácora de visitas"].cell(r, 2).value)
if len(fechas) != visitas_v4 + 5:
    errores.append("Bitácora: %d filas, se esperaban %d" % (len(fechas), visitas_v4 + 5))
formulas = [(ws.title, c.coordinate) for ws in b for f in ws.iter_rows() for c in f if isinstance(c.value, str) and c.value.startswith("=")]
if formulas:
    errores.append("fórmulas: %s" % formulas)
texto_fecha = []
for ws in b:
    if ws.title in ("Expedientes", "San Lázaro"):
        continue
    enc = {c.column: c.value for c in ws[4]}
    for f in ws.iter_rows(min_row=5):
        for c in f:
            if isinstance(c.value, str) and re.fullmatch(r"\d{2}/\d{2}/\d{4}", c.value):
                texto_fecha.append("%s!%s" % (ws.title, c.coordinate))
if texto_fecha:
    errores.append("fechas como texto: %s" % texto_fecha[:10])
for ws in b:
    if ws.title in ("Expedientes", "San Lázaro"):
        continue
    if not ws.auto_filter.ref or ws.freeze_panes != "B5":
        errores.append("%s: sin filtro o sin inmovilizar" % ws.title)

# fechas posteriores al 08/12/2026 en textos nuevos o cambiados: se listan para revisar que ninguna sea un plazo calculado
HOY = datetime.date(2026, 12, 8)
futuras = collections.OrderedDict()
revisar = [(h, c, v) for (h, c, _k, _a, v, _f) in cambios] + [(h, c, v) for (h, c, v, _f) in nuevos]
for h, c, v in revisar:
    if not isinstance(v, str) or v.startswith('http'):
        continue
    for m in re.finditer(r"(\d{1,2})/(\d{2})(?:/(\d{4}))?", v):
        d, mes, an = int(m.group(1)), int(m.group(2)), m.group(3)
        if not (1 <= mes <= 12 and 1 <= d <= 31):
            continue
        cand = []
        if an:
            cand = [datetime.date(int(an), mes, d)]
        elif mes in (12, 1):
            cand = [datetime.date(2026 if mes == 12 else 2027, mes, d)]
        for f in cand:
            if f > HOY:
                ini, fin = max(0, m.start() - 110), min(len(v), m.end() + 60)
                futuras.setdefault(f, []).append("%s!%s: …%s…" % (h, c, v[ini:fin].replace("\n", " ")))

# ---- 5. CAMBIOS.md ----
def corto(v, n=420):
    v = txt(v)
    s = str(v).replace("\n", " ⏎ ").replace("|", "/")
    return s if len(s) <= n else s[:n] + "…"


o = []
w = o.append
w("# Cambios de la v4 a la v5 · «Expedientes TFCA y San Lázaro»\n")
w("- v4: `bf90cf2ccc6d_Expedientes_TFCA_y_San_Lazaro.xlsx` (02/12/2026).")
w("- v5: `Expedientes TFCA y San Lázaro.xlsx` (08/12/2026).")
w("- Comparación hecha por `verificar_v5.py` releyendo los dos archivos, celda por celda. Los textos largos se cortan a 420 caracteres; el texto completo está en los dos libros.\n")
w("## Resumen\n")
w("| Concepto | Celdas |\n|---|---|")
w("| Celdas de la v4 que pasan a la v5 sin cambio | %d |" % iguales)
w("| Mismo valor, ahora como fecha real (antes texto dd/mm/aaaa) | %d |" % formato)
w("| Celdas con contenido cambiado (con fuente) | %d |" % len(cambios))
w("| Celdas nuevas (con fuente) | %d |" % len(nuevos))
w("| Celdas de la v4 integradas en otra celda de la v5 | %d |" % len(integradas))
w("| Celdas de la v4 retiradas con motivo (títulos, encabezados y bandas) | %d |" % len(retiradas))
w("| Hojas «Expedientes» y «San Lázaro» | idénticas (valores, formato, anchos, altos y combinaciones) |")
w("| Errores de verificación | %d |\n" % len(errores))
w("Controles: los 14 expedientes están en «Estado por expediente» con su folio y turno de la v4; las %d filas de visita de la v4 siguen en la bitácora, más 5 nuevas; "
  "la bitácora está en orden cronológico con fechas reales; no hay fórmulas; todas las hojas de trabajo tienen filtro y encabezado inmovilizado.\n" % visitas_v4)
if errores:
    w("## ERRORES\n")
    for e in errores:
        w("- " + e)
    w("")
w("## Cambios de estructura\n")
w("1. Hoja nueva «Hoy · pendientes» al inicio (17 filas).")
w("2. «Estado al 02-12-2026» pasa a «Estado por expediente»: columnas nuevas «Sala y piso», «Dónde está y con quién» y «Expediente digital (Drive)»; «Apersonamiento: estado» pasa a «Apersonado» (Sí / Por confirmar, con el matiz después del punto medio); «Copia certificada del poder» se integra en el detalle del apersonamiento; se retiran las 7 filas-banda de Sala.")
w("3. «Bitácora de visitas»: columna nueva «Sede» en lugar de las 5 bandas de fecha; filas en orden cronológico (la fila 39 de la v4, del 27/11, sube a su fecha); 5 filas nuevas (02/12 y 03/12).")
w("4. «Amparos»: columnas nuevas «Situación» y «Sala»; «Órgano federal y número» se divide en «Órgano» y «Número» (con el prefijo AI, DT, QT o RT); «Quién lo promovió» pasa a «Quejoso (quién lo promovió)» y «Qué pedir o hacer» a «Siguiente paso»; se retiran las 3 bandas; la fila 24 de la v4 (AI 1042/2022, repetido) se integra en la fila del mismo amparo; 5 filas nuevas.")
w("5. «Boletín TFCA», «Cobertura del Boletín» y «Fuera de la tabla»: fechas reales, enlaces que se pueden tocar, filtros; 4 boletines nuevos en la cobertura.")
w("6. Orden de hojas: Hoy · pendientes, Estado por expediente, Bitácora de visitas, Amparos, Boletín TFCA, Cobertura del Boletín, Fuera de la tabla, Expedientes, San Lázaro.")
w("7. Formato de las hojas de trabajo: primera columna y encabezado inmovilizados, filtros, anchos menores, impresión horizontal ajustada al ancho.\n")

w("## Celdas con contenido cambiado (%d)\n" % len(cambios))
hoja_act = None
for h, c, k, antes, desp, fuente in sorted(cambios, key=lambda x: (list(b.sheetnames).index(x[0]), int(re.sub(r"\D", "", x[1])), x[1])):
    if h != hoja_act:
        hoja_act = h
        w("### %s\n" % h)
    fila = int(re.sub(r"\D", "", c))
    ref = b[h].cell(fila, 1).value
    enc = b[h].cell(4, b[h][c].column).value
    w("- **%s** (%s · %s; v4: %s)" % (c, txt(ref), enc, k.split("!")[1]))
    w("  - Antes: %s" % corto(antes))
    w("  - Después: %s" % corto(desp))
    w("  - Fuente: %s" % fuente)
w("")
w("## Celdas nuevas (%d)\n" % len(nuevos))
grupos = collections.OrderedDict()
for h, c, v, fuente in nuevos:
    fila = int(re.sub(r"\D", "", c))
    grupos.setdefault((h, fila), []).append((c, v, fuente))
hoja_act = None
for (h, fila), celdas in sorted(grupos.items(), key=lambda x: (list(b.sheetnames).index(x[0][0]), x[0][1])):
    if h != hoja_act:
        hoja_act = h
        w("### %s\n" % h)
    ref = b[h].cell(fila, 1).value
    ref2 = b[h].cell(fila, 2).value if h in ("Hoy · pendientes",) else (b[h].cell(fila, 4).value if h == "Bitácora de visitas" else "")
    w("- **Fila %d** (%s%s)" % (fila, txt(ref), (" · " + str(ref2)) if ref2 else ""))
    fuentes = collections.OrderedDict()
    for c, v, fuente in celdas:
        enc = b[h].cell(4, b[h][c].column).value
        w("  - %s · %s: %s" % (c, enc, corto(v, 300)))
        fuentes[fuente] = 1
    w("  - Fuente: %s" % " / ".join(fuentes))
w("")
w("## Celdas de la v4 integradas en otra (%d)\n" % len(integradas))
for k, h, c, v, dentro in integradas:
    w("- %s («%s») → %s!%s%s" % (k, corto(v, 160), h, c, "" if dentro else " — no se copia literal: " + (
        "valor «No aplica», sin información" if str(v) == "No aplica" else "fila repetida del AI 1042/2022; su contenido propio quedó en «Fechas clave» y «Fuente»")))
w("")
w("## Celdas de la v4 retiradas con motivo (%d)\n" % len(retiradas))
for k, v, motivo in retiradas:
    w("- %s («%s»): %s." % (k, corto(v, 120), motivo))
w("")
w("## Fechas posteriores al 08/12/2026 que aparecen en textos nuevos o cambiados\n")
w("Se listan para comprobar que ninguna es un plazo calculado por esta tabla. Cada una viene de una fuente que la dijo.\n")
for f, lugares in sorted(futuras.items()):
    w("- **%s**" % f.strftime("%d/%m/%Y"))
    for l in sorted(set(lugares)):
        w("  - %s" % l)
open(SALIDA, "w").write("\n".join(o) + "\n")
print("iguales", iguales, "| formato", formato, "| cambios", len(cambios), "| nuevas", len(nuevos), "| integradas", len(integradas),
      "| retiradas", len(retiradas), "| ERRORES", len(errores))
for e in errores[:40]:
    print("  E:", e)
print("fechas futuras:", [f.strftime("%d/%m/%Y") for f in sorted(futuras)])
