# Diagnóstico de «Expedientes TFCA y San Lázaro» v4 (02/12/2026)

Archivo revisado: `cerebro/fuentes/tfca/bf90cf2ccc6d_Expedientes_TFCA_y_San_Lazaro.xlsx` (SHA-256 bf90cf2ccc6d50d11b8c9f31562c471851c33a99bfc8a6f44e43aae9e59bd6c4, 58 447 bytes). Leído completo con openpyxl (8 hojas, todas las celdas) y convertido a PDF con LibreOffice (92 páginas) para verlo como se imprime. Revisión del 08/12/2026.

## Para qué sirve cada hoja

| # | Hoja (v4) | Función | Filas de datos |
|---|---|---|---|
| 1 | Expedientes | Guía original de la visita al TFCA del 20/10/2026: asunto, cómo pedirlo y lo que anotó Emi ese día. Histórica. | 13 expedientes |
| 2 | San Lázaro | Guía original de la visita a los Colegiados del 21/10/2026 (boletas). Histórica. | 3 amparos |
| 3 | Estado al 02-12-2026 | La hoja de trabajo: una fila por expediente con estado, apersonamiento, amparo, último boletín, cuándo volver y qué pedir. | 14 expedientes |
| 4 | Bitácora de visitas | Trazabilidad: una fila por visita. | 34 visitas |
| 5 | Amparos | Amparos de los 14 asuntos, vivos y concluidos. | 22 |
| 6 | Boletín TFCA | Asientos del Boletín del TFCA de los 14 asuntos. | 12 |
| 7 | Cobertura del Boletín | Qué boletines se leyeron (prueba de cobertura). | 60 |
| 8 | Fuera de la tabla | Asuntos ajenos con INDEP, SAE, FOPESIBAN o Banrural, para que Emi marque si alguno es del despacho. | 173 |

## Lo que funciona

- Los 14 expedientes están, con folio y turno correctos contra el control INDEP.
- Los datos traen fuente y lo que falta está marcado en amarillo.
- Las hojas 1 y 2 conservan íntegra la guía de octubre.

## Problemas encontrados

### Estructura y orden
1. **No hay una hoja para salir a la calle.** Lo que hay que pedir hoy está repartido entre la columna M de «Estado» y la columna K de «Amparos». Las dos primeras hojas que se abren son las de octubre, que ya no describen la situación actual (todavía dicen «DT 3046/2026 / 346/2026 por confirmar», «visita pendiente» en la Octava Sala, etcétera).
2. **La Sala y el piso no son un dato filtrable.** En «Estado» van en filas-banda combinadas («PRIMERA SALA — piso 3…»). No se puede filtrar ni ordenar por Sala y la banda rompe la tabla.
3. **«Bitácora» no está en orden cronológico.** La fila 39 (27/11) quedó después de las del 01/12, y las fechas son texto, así que tampoco se pueden ordenar. Las bandas de fecha repiten la columna Fecha.
4. **«Amparos» mezcla tres bloques con bandas** (vivos, sin identificar, concluidos) y junta órgano y número en una sola celda; no hay columna de Sala para ligarlo al recorrido.
5. **Sin filtros en ninguna hoja**, y solo la fila de encabezado inmovilizada (la columna del expediente se pierde al desplazarse a la derecha en el teléfono).
6. **Impresión rota.** Sin orientación ni ajuste de ancho: el PDF sale en 92 páginas verticales con las columnas partidas entre hojas.

### Columnas que sobran o se repiten
7. «Estado», **«Copia certificada del poder»** (col. I): 11 de 14 filas dicen «No aplica». Solo informa en 1033/15 y 256/17. Cabe en el detalle del apersonamiento.
8. «Estado», **«Apersonamiento: estado»** (col. G) usa siete textos distintos («Sin dato», «Sin confirmar», «Presentado; acuerdo sin confirmar», «Presentado; no acordado al 19/11», «Indicio de acuerdo…», «ACORDADO»). No responde de un vistazo si el INDEP está apersonado.
9. «Amparos», 256/17: el **AI 1042/2022 aparece dos veces** (fila 14, con la sentencia leída en SISE, y fila 24, «antecedente», con fechas tomadas del relato del Fideicomiso y marcadas «por confirmar»). La queja QT 65/2022 y la revisión RT 46/2023 también están en filas propias (15 y 16) y repetidas dentro de la fila 24.
10. «Estado» no dice **dónde está físicamente el expediente ni con quién**; hay que deducirlo de la banda y del texto.
11. No hay enlace al **expediente digital** (los PDF ordenados de Drive), salvo dos enlaces dentro del texto de «Fuentes».

### Desactualizado (corte 02/12; hoy es 08/12)
12. 1023/15: sigue diciendo «VENCE EL VIERNES 04/12/2026» y «el INDEP no figura como parte». Ya hubo apersonamiento (01/12), reconocimiento (02/12), alegatos y adhesivo.
13. 927/17: «recepción de la ejecutoria y proyecto del nuevo laudo: en blanco». Ya se sabe: recibida el 18/11 (oficio C.565/2026) y nuevo laudo «en proyecto» (03/12).
14. 4903/14: «volver la segunda semana de diciembre». El 03/12 dijeron tercera semana de enero; lo tiene el Lic. Enrique.
15. 929/17: «indicio de acuerdo… falta ver el acuerdo» y sentido del laudo en blanco. Las fotos del 02/12 confirman el acuerdo de 26/11/2026 y que el laudo es absolutorio.
16. 1156/14 y 1026/15: «de qué trata», laudos y amparos anteriores en blanco o como «dato del licenciado». Las fotos del 20/10, ordenadas el 07/12, lo resuelven.
17. 4801/04 y 4903/14: no constan los apersonamientos del 07/12 (control del licenciado).
18. Boletín: cobertura hasta el 01/12 (núm. 7823). Ya están leídos 7824 a 7827 (02 al 07/12), sin publicaciones de los 14.
19. Bitácora: faltan la visita del 02/12 a la Quinta Sala (fotos del cuaderno 50286/26) y la del 03/12 a San Lázaro y a la Tercera Sala.

### Contradicciones internas de la v4
20. **Copia certificada del poder (1033/15 y 256/17).** «Estado» dice «Recogida (Emi, 01/12/2026)»; la bitácora dice, en otra fila fechada el 01/12, «no se entregó; volver el jueves 03/12». No se puede resolver con las fuentes: queda «por confirmar».
21. Esa misma fila de bitácora está fechada el 01/12 (martes) pero dice «le dijeron que volviera mañana jueves», lo que apunta al miércoles 02/12. Se conserva la fecha y se anota la duda.
22. 1024/15: «Emi informó que ya hay fotos del cuadernillo en Drive, pero no aparecen». La carpeta «1024/15 CUADERNILLO INDEP» contiene el cuaderno del 1023/15; del 1024/15 no hay fotos.
23. «Amparos», 4903/14: «Quién lo promovió: el actor». La quejosa es la actora.

### Formato
24. Todas las fechas de las hojas de trabajo son texto (dd/mm/aaaa), no fechas.
25. Los enlaces (boletines, Drive) son texto, no se pueden tocar.
26. Sin fórmulas en el libro (nada que romper).

## Qué orden tiene y cuál debería tener

- **Orden de hojas hoy:** Expedientes (oct) → San Lázaro (oct) → Estado → Bitácora → Amparos → Boletín → Cobertura → Fuera de la tabla.
- **Orden propuesto:** Hoy · pendientes → Estado por expediente → Bitácora de visitas → Amparos → Boletín TFCA → Cobertura del Boletín → Fuera de la tabla → Expedientes (guía del 20/10) → San Lázaro (guía del 21/10). Primero lo que se usa en la visita, al final lo histórico.
- **Dentro de «Estado» y de «Hoy»:** por Sala y piso, en el orden del edificio (Primera, piso 3, a Octava, piso 10) y después San Lázaro. Ya era el orden de la v4; ahora queda además como columna.
- **Bitácora:** por fecha ascendente; dentro del día, en el orden en que se registró.
- **Amparos:** vivos primero, luego por presentar, sin identificar y concluidos; dentro de cada grupo, por Sala.

## Cambios que el diagnóstico justifica (aplicados en la v5)

1. Hoja inicial «Hoy · pendientes», corta, por Sala y piso, con qué pedir, cuándo y fuente.
2. «Estado por expediente»: columnas nuevas «Sala y piso», «Dónde está y con quién», «Apersonado» (Sí / Por confirmar, con color) y «Expediente digital (Drive)»; «Copia certificada del poder» se integra al detalle del apersonamiento; fuera las filas-banda.
3. «Bitácora»: fecha real, orden cronológico, columna «Sede» en lugar de las bandas, filas nuevas del 02/12 y 03/12. Ninguna fila de visita se borra.
4. «Amparos»: columnas «Situación», «Sala», «Órgano» y «Número» separados, «Quejoso» y «Siguiente paso»; la fila duplicada del AI 1042/2022 se funde en la que tiene la sentencia leída, conservando su texto; amparos que faltaban (DT 473/2025, AI 812/2018, AI 1559/2026, AI 1629/2024 y el amparo propio por presentar).
5. Boletín y Cobertura: fechas reales, enlaces que se pueden tocar, cobertura al 07/12.
6. En todas las hojas de trabajo: encabezado y primera columna inmovilizados, filtros, ajuste de texto, anchos para teléfono e impresión horizontal ajustada al ancho.
7. Las hojas «Expedientes» y «San Lázaro» no se tocan.
