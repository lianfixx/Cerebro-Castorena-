# Sección «Asuntos del despacho» del Panel

Especificación para importar al Panel (decisión de Emi del 09/12/2026: el Panel se publica en Cloudflare). Esquema de datos: `asuntos_despacho.schema.json`. El libro «Castorena · Asuntos del despacho (sin INDEP).xlsx», con los nombres de las partes, sí está en `cerebro/fuentes/asuntos_despacho/` por la autorización de Emi del 04/11/2026 para copiar las versiones de las tablas. El archivo «Panel · asuntos del despacho (sin INDEP).json» es un derivado de ese libro: está en Drive, carpeta «Castorena · Tablas vigentes», y no se copió aquí porque se regenera del libro y no se pidió publicarlo.

## Vistas

1. **Resumen.** Una tarjeta por familia con registros, con novedades y con pendiente (`familias`). Debajo, la lista de pendientes con más prioridad: asuntos con `actualizado = true` y `altas_por_confirmar`.
2. **Asuntos.** Tabla con las diez columnas comunes, en este orden: ID, Expediente, Partes, Órgano / Sede, Estado, Último movimiento y fecha, Próximo paso, Pendiente, Fuente, Enlace. Al abrir un asunto, ficha con esos campos y, plegadas, sus `propias` con el encabezado literal.
3. **Visitas.** Concentrado agrupado por sede (texto de `organo_sede` y `propias["SEDE DE SEGUIMIENTO"]`), para preparar el recorrido.
4. **Altas por confirmar.** Lista con la decisión que se pide a Emi (`propias["Decisión que se pide a Emi"]`).
5. **Bitácora.** Cambios con valor anterior, nuevo, fuente, fecha del hecho y nivel de evidencia.

## Filtros

Familia; con novedades; con pendiente; sede o texto en `organo_sede`; búsqueda libre por expediente, partes o ID. En Cotejo Liverpool, estado (vivo, ganado, perdido). En Archivo muerto, caja (primer número del ID).

## Reglas

- Solo lectura: se corrige el libro y se regenera el JSON; el Panel no edita datos.
- Expedientes y folios como texto. Sin cálculo de plazos ni alertas de vencimiento; «Último movimiento» no es plazo.
- El Panel es de acceso privado (sesión y permisos en servidor). El JSON trae los mismos datos que el libro; quién puede verlo en el Panel lo decide Emi.
- Mostrar la fecha `estado_al` y el SHA-256 corto del libro en el pie, para saber de qué versión vienen los datos.
