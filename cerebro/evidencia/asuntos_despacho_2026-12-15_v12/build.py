# Versión nueva del libro único (15/12/2026): respuestas de Emi del 15/12/2026 (ID 24 y 25 unidos en el 24; ID 7, 8 y 11).
# Uso: python3 build.py <libro vigente> <libro nuevo> <bitacora.json>
import openpyxl, copy, sys, json, datetime
from openpyxl.styles import PatternFill

src, dst, out = sys.argv[1:4]
wb = openpyxl.load_workbook(src)
ws = wb['Concentrado']; f = wb['Concentrado · Fuentes']; b = wb['Bitácora']; r = wb['Resumen']

CAP = "15/12/2026"
EMI = "Confirmación de Emi"
ANA = "Análisis del agente"
R15 = "Respuestas de Emi del 15/12/2026 («2.- Sí 3.- No me acuerdo del día y lo pidió el Licenciado Castorena 4.- Jane es un abogado del equipo Leyva que lleva esos expedientes»)"
SHADE = PatternFill(fill_type='solid', fgColor='00F2F2F2')

cambios = []
def put(sheet, ref, new, fam, ident, campo, fecha, fuente, nivel, nota=None):
    old = sheet[ref].value
    assert old != new, ref
    cambios.append([CAP, fam, ident, campo, old, new, fecha, fuente, nivel, nota])
    sheet[ref].value = new
def C(ref, new, ident, campo, fecha, fuente, nivel, nota=None):
    put(ws, ref, new, "concentrado", ident, campo, fecha, fuente, nivel, nota)
def shade(row):
    for col in range(1, 25):
        ws.cell(row, col).fill = copy.copy(SHADE)
def fila(ident):
    return next(c.row for c in ws['A'] if c.value == ident)

# ---------- ID 7 y 8: quién los lleva ----------
for ident in (7, 8):
    row = fila(ident)
    old = ws[f'H{row}'].value
    C(f'H{row}', old + "\nJane, abogado del equipo Leyva, lleva este expediente (Emi, 15/12/2026).",
      ident, "Pendiente", "15/12/2026", R15 + ", respuesta 4.", EMI, "Indicación del 11/11/2026: «Revisar con JANE».")
    shade(row)

# ---------- ID 11: memorándum ----------
row = fila(11)
g = ws[f'G{row}'].value
frag = "Memorándum con fecha 11/11/2026 entregado (Emi, 10/12/2026; fecha de entrega no indicada)."
assert frag in g
C(f'G{row}', g.replace(frag, "Memorándum con fecha 11/11/2026, pedido por el Lic. Castorena, entregado (Emi, 10/12/2026); la fecha de entrega no consta (Emi no la recuerda, 15/12/2026)."),
  11, "Próximo paso", "15/12/2026", R15 + ", respuesta 3.", EMI)
h = ws[f'H{row}'].value
frag = "No consta la fecha en que se entregó el memorándum."
assert frag in h
C(f'H{row}', h.replace(frag, "El memorándum lo pidió el Lic. Castorena (Emi, 15/12/2026). No consta la fecha en que se entregó: Emi no la recuerda."),
  11, "Pendiente", "15/12/2026", R15 + ", respuesta 3.", EMI)
shade(row)

# ---------- ID 24 y 25: unidos en el 24 ----------
r24, r25 = fila(24), fila(25)
FU = R15 + ", respuesta 2 (unir los ID 24 y 25 en el 24 y dejar el 25 como referencia)."
C(f'B{r24}', "3027/22-12-03-2 · D.F. 91/2024", 24, "Expediente", "15/12/2026", FU, EMI, "El amparo del ID 25 pasa a este ID.")
C(f'D{r24}', "Origen: Tercera Sala Regional en Puebla y Auxiliar, TFJA · Seguimiento: D.F. 91/2024 en el 1.º TCC Administrativo del Sexto Circuito y "
             "R.F. 115/2026 en el 1.er TCC del Sexto Circuito · Sede: Puebla TFJA 84 / Puebla Colegiados 82",
  24, "Órgano / Sede", "15/12/2026", FU, EMI, "Datos de seguimiento y sede que traía el ID 25.")
C(f'E{r24}', "Nulidad lisa y llana dictada en cumplimiento de la ejecutoria del 11/03/2026 del D.F. 91/2024, que amparó al actor; publicada el "
             "26/05/2026. Las autoridades interpusieron revisión fiscal, R.F. 115/2026, admitida el 02/10/2026 por el 1.er TCC del Sexto Circuito.",
  24, "Estado", "16/10/2026 (publicación)", FU, EMI)
C(f'G{r24}', "Seguir la R.F. 115/2026 en el SISE del 1.er TCC del Sexto Circuito (turno, listado y sentencia). Confirmar en el SISE del D.F. 91/2024 "
             "si el Colegiado tuvo por cumplida la ejecutoria. Leer la sentencia de cumplimiento para conocer sus efectos.",
  24, "Próximo paso", "15/12/2026", FU, ANA, "Une los próximos pasos que traían los ID 24 y 25.")
C(f'H{r24}', "Unido con el ID 25 el 15/12/2026 por decisión de Emi: el amparo D.F. 91/2024 se sigue aquí y el ID 25 queda como referencia.\n"
             + ws[f'H{r24}'].value,
  24, "Pendiente", "15/12/2026", FU, EMI)
shade(r24)
C(f'E{r25}', "Unido al ID 24 el 15/12/2026 por decisión de Emi; se conserva como referencia. Amparo concedido: la ejecutoria del 11/03/2026 "
             "ampara al actor y la Sala dictó sentencia de cumplimiento (nulidad lisa y llana, publicada el 26/05/2026).",
  25, "Estado", "15/12/2026", FU, EMI)
C(f'G{r25}', "Ninguno aquí: el seguimiento del amparo y de la revisión fiscal está en el ID 24.", 25, "Próximo paso", "15/12/2026", FU, EMI)
C(f'H{r25}', "Unido al ID 24 el 15/12/2026 por decisión de Emi; este ID queda como referencia.\n" + ws[f'H{r25}'].value,
  25, "Pendiente", "15/12/2026", FU, EMI)
shade(r25)

# ---------- Encabezado de la hoja ----------
C('A2', ws['A2'].value.replace("del 09/12/2026 al 14/12/2026", "del 09/12/2026 al 15/12/2026"),
  "—", "Encabezado", "15/12/2026", "Esta misma hoja", ANA)

# ---------- Corrección de la Bitácora (fila 68: el ID quedó con el nivel de evidencia) ----------
assert b['C68'].value == "Análisis del agente" and "D.A. 229/2024" in b['E68'].value
put(b, 'C68', "16", "concentrado", 16, "Bitácora, fila 68, columna ID", "10/12/2026",
    "La misma fila: habla del D.A. 229/2024 (ID 16) y su nivel de evidencia está en la columna I.", ANA,
    "Error de captura del 10/12/2026: en la columna ID quedó «Análisis del agente».")

# ---------- Fuentes ----------
nueva = ["—", "Varios", "Respuestas de Emi",
         "Respuestas del 15/12/2026: «2.- Sí» (unir los ID 24 y 25 en el 24 y dejar el 25 como referencia); «3.- No me acuerdo del día y lo "
         "pidió el Licenciado Castorena» (memorándum del ID 11); «4.- Jane es un abogado del equipo Leyva que lleva esos expedientes» (ID 7 y 8).",
         "Mensaje de Emi del 15/12/2026", datetime.datetime(2026, 12, 15), None]
base = f.max_row
for j, val in enumerate(nueva, 1):
    c = f.cell(base + 1, j); c._style = copy.copy(f.cell(base, j)._style); c.value = val
if f.row_dimensions[base].height:
    f.row_dimensions[base + 1].height = f.row_dimensions[base].height

# ---------- Resumen ----------
resumen = {
    'A2': "Estado al 15/12/2026 (respuestas de Emi del 15/12: los ID 24 y 25 se unen en el 24; quién pidió el memorándum del ID 11; quién lleva "
          "los ID 7 y 8; ver Bitácora). Un solo libro para las cinco tablas del despacho que no son INDEP ni TFCA. INDEP y Expedientes TFCA siguen "
          "en sus propios libros.",
    'D5': "Con novedades al 15/12/2026",
    'A38': "• Concentrado ID 24 a 35: se da seguimiento a todos (decisión del 14/12/2026). El ID 25 se unió al ID 24 el 15/12/2026 y queda como "
           "referencia; en el ID 24 sigue pendiente la R.F. 115/2026 de las autoridades.",
}
res_cambios = []
for ref, new in resumen.items():
    assert r[ref].value != new, ref
    res_cambios.append([ref, r[ref].value, new]); r[ref].value = new

# ---------- Bitácora ----------
last = b.max_row
for k, rw in enumerate(cambios, 1):
    for j, val in enumerate(rw, 1):
        c = b.cell(last + k, j); c._style = copy.copy(b.cell(last, j)._style)
        c.value = None if val is None else (str(val) if j == 3 else val)
    if b.row_dimensions[last].height:
        b.row_dimensions[last + k].height = b.row_dimensions[last].height
nl = last + len(cambios)
form = 0
for rr in r.iter_rows():
    for c in rr:
        if isinstance(c.value, str) and f'$B${last}' in c.value:
            c.value = c.value.replace(f'$B${last}', f'$B${nl}').replace(f'$C${last}', f'$C${nl}'); form += 1

# ---------- Resumen: «Con novedades» cuenta solo asuntos con ID ----------
fams = {'D6': 'concentrado', 'D7': 'no_laborales_tfja', 'D8': 'cotejo_liverpool', 'D9': 'cotejo_acuses_indep',
        'D10': 'archivo_muerto', 'D11': 'altas'}
N = nl + 1
for ref, fam in fams.items():
    old = r[ref].value
    r[ref].value = (f'=SUMPRODUCT((Bitácora!$B$5:$B${N}="{fam}")*(Bitácora!$C$5:$C${N}<>"—")'
                    f'/COUNTIFS(Bitácora!$B$5:$B${N},Bitácora!$B$5:$B${N}&"",Bitácora!$C$5:$C${N},Bitácora!$C$5:$C${N}&""))')
    res_cambios.append([ref, old, r[ref].value])
fila = [CAP, "estructura", "—", "Resumen, columna «Con novedades»",
        "Contaba también las filas generales de la Bitácora (ID «—») y en «Altas por confirmar» era 0 fijo.",
        "Cuenta solo asuntos con ID: Concentrado 18 (antes 19) y Altas por confirmar 4 (antes 0).",
        CAP, "Auditoría del cierre del 15/12/2026: el Panel y la Bitácora dan 18 asuntos del Concentrado y 4 altas con novedades.",
        "Análisis del agente", None]
for j, val in enumerate(fila, 1):
    c = b.cell(N, j); c._style = copy.copy(b.cell(nl, j)._style); c.value = val
if b.row_dimensions[nl].height:
    b.row_dimensions[N].height = b.row_dimensions[nl].height
cambios.append(fila); nl = N

wb.save(dst)
json.dump({"cambios": cambios, "resumen": res_cambios, "fuentes_nuevas": [[str(x) for x in nueva]]},
          open(out, 'w'), ensure_ascii=False, indent=2, default=str)
print(len(cambios), "cambios; Bitácora hasta fila", nl, "; fórmulas Resumen:", form, "; Fuentes hasta fila", base + 1)
