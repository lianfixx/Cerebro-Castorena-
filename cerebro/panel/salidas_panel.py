#!/usr/bin/env python3
"""Genera «Panel · asuntos del despacho (sin INDEP).json» a partir del libro único.

Uso: python3 salidas_panel.py LIBRO.xlsx DRIVE_FILE_ID ESTADO_AL(AAAA-MM-DD) SALIDA.json [GENERADO_ISO]

Lee solo el libro (valores guardados). El Panel no edita datos: se corrige el libro y
se vuelve a generar este archivo. Esquema: cerebro/panel/asuntos_despacho.schema.json.
"""
from __future__ import annotations
import datetime as dt, hashlib, json, sys
import openpyxl

FAMILIAS = [
    ("concentrado", "Concentrado de expedientes", "Concentrado"),
    ("no_laborales_tfja", "No laborales (TFJA)", "No laborales (TFJA)"),
    ("cotejo_liverpool", "Cotejo Grupo Liverpool", "Cotejo Liverpool"),
    ("cotejo_acuses_indep", "Cotejo acuses INDEP", "Cotejo acuses INDEP"),
    ("archivo_muerto", "Archivo muerto", "Archivo muerto"),
]
COMUNES = ["id", "expediente", "partes", "organo_sede", "estado", "ultimo_movimiento",
           "proximo_paso", "pendiente", "fuente", "enlace"]
BITACORA = ["fecha_captura", "familia", "id", "campo", "valor_anterior", "valor_nuevo",
            "fecha_hecho", "fuente", "nivel_evidencia", "nota"]
REGLAS = ["No calcular plazos.", "Fecha de fuente no equivale a último acuerdo judicial.",
          "Solo lectura: se edita el libro, no el panel."]


def valor(v, vacio=""):
    if v is None:
        return vacio
    if isinstance(v, (dt.datetime, dt.date)):
        return v.isoformat()
    if isinstance(v, float) and v.is_integer():
        return int(v)
    return v


def ident(v):
    v = valor(v)
    if isinstance(v, str) and v.strip().isdigit():
        return int(v.strip())
    return v


def tabla(ws):
    filas = list(ws.iter_rows())
    for i, fila in enumerate(filas):
        if fila[0].value == "ID" and len(fila) > 1 and fila[1].value == "Expediente":
            enc = [c.value for c in fila]
            datos = []
            for f in filas[i + 1:]:
                if f[0].value in (None, ""):
                    break
                datos.append(f)
            return enc, datos
    raise ValueError(f"sin encabezado en {ws.title}")


def asunto(enc, fila, familia, con_bitacora):
    a = {}
    if familia != "altas":
        a["familia"] = familia
    for k, c in zip(COMUNES, fila[:10]):
        a[k] = ident(c.value) if k == "id" else valor(c.value)
    a["propias"] = {str(h): (ident(c.value) if str(h) == "ID" else valor(c.value))
                    for h, c in zip(enc[10:], fila[10:]) if h is not None}
    # «actualizado»: el asunto tiene novedades registradas en la Bitácora (esquema).
    a["actualizado"] = str(a["id"]) in con_bitacora.get(familia, set())
    return a


def main(libro, drive_id, estado_al, salida, generado=None):
    sha = hashlib.sha256(open(libro, "rb").read()).hexdigest()
    wb = openpyxl.load_workbook(libro, data_only=True)
    ws = wb["Bitácora"]
    filas = list(ws.iter_rows(values_only=True))
    ini = next(i for i, r in enumerate(filas) if r[0] == "Fecha de captura") + 1
    bit = []
    for r in filas[ini:]:
        if all(v is None for v in r):
            continue
        b = {k: valor(v, None) for k, v in zip(BITACORA, r)}
        b["id"] = ident(b["id"]) if b["id"] is not None else None
        bit.append(b)
    con_bitacora = {}
    for b in bit:
        if b["familia"] and b["id"] is not None:
            con_bitacora.setdefault(b["familia"], set()).add(str(b["id"]))
    familias, asuntos = [], []
    for fid, titulo, hoja in FAMILIAS:
        enc, datos = tabla(wb[hoja])
        xs = [asunto(enc, f, fid, con_bitacora) for f in datos]
        asuntos += xs
        familias.append({"id": fid, "titulo": titulo, "hoja": hoja, "registros": len(xs),
                         "con_novedades": sum(x["actualizado"] for x in xs),
                         "con_pendiente": sum(1 for x in xs if x["pendiente"] not in ("", None))})
    enc, datos = tabla(wb["Altas por confirmar"])
    altas = [asunto(enc, f, "altas", con_bitacora) for f in datos]
    familias.append({"id": "altas", "titulo": "Altas por confirmar", "hoja": "Altas por confirmar",
                     "registros": len(altas), "con_novedades": sum(x["actualizado"] for x in altas),
                     "con_pendiente": sum(1 for x in altas if x["pendiente"] not in ("", None))})
    out = {"esquema": "castorena-asuntos-despacho-panel-v1", "estado_al": estado_al,
           "generado": generado or dt.datetime.now(dt.timezone(dt.timedelta(hours=-6))).isoformat(timespec="seconds"),
           "fuente": {"libro": "Castorena · Asuntos del despacho (sin INDEP).xlsx", "sha256": sha,
                      "drive_file_id": drive_id, "drive_url": f"https://drive.google.com/file/d/{drive_id}/view"},
           "familias": familias, "asuntos": asuntos, "altas_por_confirmar": altas,
           "bitacora": bit, "reglas": REGLAS}
    with open(salida, "w", encoding="utf-8") as fh:
        json.dump(out, fh, ensure_ascii=False, indent=1)
        fh.write("\n")
    return out


if __name__ == "__main__":
    main(*sys.argv[1:])
