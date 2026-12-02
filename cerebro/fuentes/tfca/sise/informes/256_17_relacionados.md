# Juicio laboral 256/2017 (Octava Sala TFCA): asuntos federales relacionados

Auditoría de solo lectura sobre los archivos oficiales del SISE (CJF) en `/tmp/sise/`. Se leyeron completos los cuatro PDF (AI 1042/2022, 19 pp.; QT 65/2022, 86 pp.; RT 46/2023, 78 pp.; AI 165/2022, 11 pp.) y las cuatro fichas `_SISE.txt`, además de la ficha del DT 1134/2023. Del PDF del DT 1134/2023 (189 pp.) se leyeron solo las partes necesarias para enlazarlo (pp. 1-4, 90-100, 131, 144, 166-168 y 178-189). Las páginas con poco texto se rasterizaron y se revisaron como imagen: QT pp. 2, 53, 55 y 57; RT p. 2; AI 165 p. 2.

**Cómo se cita.** «p.» es la página del PDF, no el folio impreso. En la QT y el RT el folio impreso equivale aproximadamente a la página del PDF menos 2. «Ficha» es el `_SISE.txt` del asunto. Lo que es inferencia se marca como tal.

---

## 0. Conclusión sobre la correspondencia

| Asunto | ¿Corresponde al laboral 256/2017 de la Octava Sala? | Fundamento |
|---|---|---|
| AI 1042/2022 (Juzgado 7.º de Distrito en Materia de Trabajo, CDMX) | **Sí** | Ficha: «Número de expediente de origen 256/2017». La sentencia señala como responsable a la Octava Sala del TFCA (p. 1) y un juicio laboral promovido el 16/01/2017 (pp. 3-4). |
| QT 65/2022 (8.º TCC Trabajo, 1er Circuito) | **Sí** | Es la queja contra el desechamiento del AI 1042/2022 (ficha QT, «Número origen 1042/2022»; QT pp. 3-4). |
| RT 46/2023 (8.º TCC Trabajo) | **Sí** | Es la revisión contra la sentencia del AI 1042/2022. La ficha (acuerdo 8) acusa recibo de «un tomo de pruebas en copia certificada del juicio laboral 256/017». |
| DT 1134/2023 (8.º TCC Trabajo) | **Sí** | Ficha: «Número origen 256/2017. Octava Sala del TFCA», laudo del 28/04/2023. |
| **AI 165/2022 descargado (Juzgado 1.º de Distrito en Materia de Trabajo, órgano SISE 527)** | **No. Es otro asunto con el mismo número** | Es un amparo de un particular por propio derecho contra la **Junta Especial 15 de la Local de Conciliación y Arbitraje de la CDMX**, laboral 2013/2020, por fecha lejana de audiencia (AI 165 pp. 4-6; ficha AI 165). No menciona al TFCA, al Banrural, al SAE/INDEP ni al FOPESIBAN. |

**El «165/2022» que sí es relevante es otro.** La ficha del AI 1042/2022 lo registra como asunto relacionado «dentro del propio órgano jurisdiccional», es decir, el **AI 165/2022 del Juzgado 7.º** (órgano SISE 1425), no el del Juzgado 1.º (órgano 527). **Inferencia no verificada:** por las fechas, parece ser el amparo indirecto que promovió el actor del 256/2017 por la «omisión de dictar el laudo» (RT p. 39), admitido el 9 de febrero de 2022 (QT p. 62). En ese amparo se emplazó como terceros interesados al Banrural en liquidación «por conducto del Liquidador Servicio de Administración y Enajenación de Bienes (ahora Instituto para Devolver el Pueblo lo robado INDEP)» y al FOPESIBAN (RT pp. 38-39). Las sentencias testan su número. Hay que descargarlo con `organismo=1425&expediente=165/2022`.

**Partes del laboral 256/2017, según las sentencias:**
- **Actor:** persona física (nombre testado). Demandó el 16/01/2017 el «otorgamiento del derecho a una pensión jubilatoria» (RT p. 8; DT p. 4).
- **Demandado según el escrito inicial:** Banco de Crédito Rural del Centro Norte, S.N.C., «ahora en liquidación», con notificación y emplazamiento a través del SAE como liquidador (RT p. 6).
- **Aclaración del 23/01/2017:** se tiene como demandado al **Banco Nacional de Crédito Rural, S.N.C. (en liquidación), sociedad fusionante y subsistente** del Banco de Crédito Rural del Centro Norte, «por conducto del SAE en su carácter de liquidador». El emplazamiento se ordenó por auto del 22/02/2017 (RT pp. 18-19; DT pp. 92-94). **Esta es la posición que hoy corresponde al INDEP.**
- **FOPESIBAN** (Nacional Financiera, S.N.C., I.B.D., fiduciaria del Fideicomiso Fondo de Pensiones del Sistema Banrural, fideicomiso 80320, según el membrete de la imagen de la demanda en QT p. 53) **no fue demandado**. Promovió el AI 1042/2022 como tercero extraño.

**Indicio del actor:** las sentencias testan el nombre con el patrón `***** ******* *******` (5-7-7 caracteres: RT pp. 6, 8 y 38; DT p. 1) y, en un pasaje, `******* ******* *****` (7-7-5: RT p. 59). Coincide con «Mario Cuéllar Muruato» / «Cuéllar Muruato Mario», que es el actor registrado para el 256/17 (folio 77051, Octava Sala) en `tfca/vigilados.json` del repositorio INDEP. Es solo un indicio de longitud; la identidad no consta en las versiones públicas.

---

## 1. AI 1042/2022, Juzgado Séptimo de Distrito en Materia de Trabajo en la Ciudad de México

### 1.1 Identificación
- **NEUN:** 29734226. Órgano SISE 1425 (ficha).
- **Quejoso:** Nacional Financiera, S.N.C., I.B.D., en su carácter de fiduciaria del Fideicomiso «Fondo de Pensiones del Sistema Banrural» (FOPESIBAN), por conducto de su apoderado. El nombre está testado en el PDF del AI (p. 1), pero aparece sin testar en la transcripción del RT (RT pp. 11-12) y en la QT (QT pp. 3 y 6).
- **Autoridad responsable:** Octava Sala del Tribunal Federal de Conciliación y Arbitraje. Tras la prevención, el quejoso precisó que era la única responsable y no señaló al Actuario (p. 2).
- **Terceros interesados:** la sentencia solo dice que «se ordenó el emplazamiento de la parte tercera interesada» (p. 3), sin nombrarlos. El RT revela que el **actor** del laboral, como tercero interesado y por conducto de su apoderado, denunció la improcedencia mediante el escrito con folio 9210 (RT p. 59). La ficha (acuerdo 10, 27/07/2022) tiene por formulados los alegatos del «apoderado del tercero interesado». **No consta** si el Banrural en liquidación/INDEP fue emplazado o intervino en este amparo.
- **Acto reclamado:** «todas y cada una de las actuaciones realizadas en el juicio laboral número [testado] (sic) y la falta de emplazamiento» (p. 1). Fijado como «la falta de emplazamiento a la aquí quejosa por considerarse tercera extraña a juicio por equiparación, y por consecuencia, todo lo actuado» (p. 6).
- **Juicio de origen:** laboral 256/2017 (ficha) de la Octava Sala del TFCA, promovido el 16/01/2017 (pp. 3-4).
- **Juzgadores:**
  - El desechamiento del 23/03/2022 lo firmó Andrés Dávila Ruiz de Chávez, secretario en funciones de juez (QT p. 27).
  - La sentencia la firmó Rogelio Samuel Escartín Morales, secretario en funciones de Juez Séptimo (oficio SEADS/723/2023), con el secretario Marco Antonio Morales Hernández (pp. 15-16).
  - Ficha, acuerdos 12 y 13: una jueza interina adscrita desde el 16/12/2022 (oficios SEADS/995/2022 y SEADS/1209/2022) y un juzgador interino desde el 27/02/2023 (SEADS/723/2023).
- **Fechas clave:**
  - Presentación: 01/03/2022, en el Buzón Judicial de la OCC (p. 1; ficha). Remitida el 11/03/2022 al Juzgado 9.º (p. 1).
  - El Juzgado 9.º la radicó el 14/03/2022 con un número testado y la devolvió por conocimiento previo (p. 2). Ingreso al 7.º: 22/03/2022 (ficha).
  - Radicación y **desechamiento de plano**: 23/03/2022 (p. 2; ficha).
  - Queja: interpuesta el 03/05/2022 y remitida el 09/05/2022. La QT 65/2022 se declaró fundada el 09/06/2022 y la resolución se recibió el 23/06/2022 (ficha; p. 2).
  - Prevención (art. 108): auto del 24/06/2022, notificada el 28/06/2022 y desahogada el 05/07/2022 (ficha; p. 2).
  - **Admisión:** 06/07/2022 (p. 3; ficha).
  - Suspensión provisional: el 06/07/2022 se negó en parte y se concedió en parte. **Suspensión definitiva negada** el 14/07/2022 a las 11:50 y notificada el 15/07/2022 (ficha).
  - **Audiencia constitucional:** 05/08/2022 a las 10:05 (ficha).
  - **Sentencia:** dictada en la audiencia del 05/08/2022 y engrosada hasta el 31/03/2023 (RT p. 3; AI p. 16). Firma electrónica del 31/03/2023 (pp. 17-18). Publicación/notificación en la ficha: 03/04/2023.
  - Revisión: interpuesta el 21/04/2023 y remitida el 25/05/2023 (RT 46/2023). **Ejecutoria del 11/01/2024: confirma y sobresee.** Devolución: 25/01/2024 (ficha).
  - **Archivo:** auto del 25/01/2024 (expediente «DESTRUIBLE»), remisión al archivo el 23/02/2024. Incidente de suspensión: archivo el 25/01/2024 y remisión física del cuaderno ordenada el 21/02/2024, también «destruible» (ficha).
  - Fojas: 205 (ficha).

### 1.2 Cronología de la ficha SISE (todos los acuerdos que trae)
La ficha no trae los acuerdos n.º 1, 4 y 11 (el número salta). Por la sentencia, el 1 sería probablemente el desechamiento del 23/03/2022 y el 4 la prevención del 24/06/2022; es una inferencia, porque no constan en la ficha.

| # | Auto / publicación | Contenido (resumen fiel) |
|---|---|---|
| 2 | 04/05/2022 / 09/05/2022 | Se tiene a la promovente interponiendo queja contra el desechamiento. Se ordena rendir informe al Colegiado «en el sentido de que es cierto el acto reclamado» y remitir a la superioridad. |
| 3 | 18/05/2022 / 19/05/2022 | Oficio del Actuario del 8.º TCC: por proveído del 13/05/2022, en la QT 65/2022, se admitió la queja. Se toma conocimiento. |
| 5 | 06/07/2022 / 07/07/2022 | «DA CUMPLIMIENTO. SE ADMITE la demanda». Se tramita el incidente de suspensión y se cita a audiencia constitucional el 05/08/2022 a las 10:05. Por ahora no se considera necesaria la videoconferencia, y se dan 3 días para pedirla o para pedir la audiencia presencial. Los diferimientos se consultarán en internet. Se pide informe justificado con copia certificada de las constancias, con apercibimiento de multa, y se requiere a las partes que informen de causas de sobreseimiento (multa de 30 UMA). Se requiere a [testado] para que en 3 días remita constancias relacionadas. Se da vista al MPF. |
| 6 | 06/07/2022 / 07/07/2022 | Incidente de suspensión por duplicado y audiencia incidental. Se pide informe previo con copia certificada del laboral en 48 h. Según la síntesis, se reclama «el emplazamiento y todo lo actuado, en el juicio laboral […] de la Octava Sala del TFCA, **incluido el laudo dictado en éste, y su ejecución**». **Se niega la suspensión provisional** respecto de la ejecución del laudo por la cantidad «$ $… necesario para no poner a la parte tercera interesada en peligro de poder subsistir». **Se concede** para que las cosas se mantengan en el estado actual «y no se entregue cantidad alguna asegurada», sujeta a garantía (monto testado) dentro de 5 días, con reglas para el billete de depósito (Banco del Bienestar; AG 17/2007). Se notifica a la tercera interesada. *(Ver contradicción en §7.)* |
| 7 | 12/07/2022 / 13/07/2022 | Se tiene por rendido el informe previo (art. 140). La copia certificada del sumario laboral se forma como tomo de pruebas por cuerda separada. |
| 8 | 13/07/2022 / 14/07/2022 | Se tiene por rendido el informe justificado (art. 117) y se da vista a las partes. La copia certificada del sumario laboral se integra como tomo de pruebas por cuerda separada. La autoridad comunica que **el número correcto del juicio laboral es [testado]**. |
| 9 | 14/07/2022 / 15/07/2022 | «ÚNICO. Se niega la suspensión definitiva». |
| 10 | 27/07/2022 / 28/07/2022 | Escrito firmado electrónicamente por el **apoderado del tercero interesado**: se tienen por formulados sus alegatos, se señala domicilio y autorizados, y se autoriza la consulta electrónica (marca «M-2»). |
| 12 | 05/01/2023 / 06/01/2023 | Los autos fueron turnados para sentencia tras la audiencia. Se forma cuaderno consecutivo. La juzgadora está adscrita interinamente desde el 16/12/2022 (SEADS/995/2022 y SEADS/1209/2022). |
| 13 | 28/02/2023 / 01/03/2023 | El juzgador está adscrito interinamente desde el 27/02/2023 (SEADS/723/2023). |
| 14 | 31/03/2023 / 03/04/2023 | **SENTENCIA: «ÚNICO. Se sobresee»**. Se notifica personalmente y se firma «hasta hoy treinta y uno de marzo de dos mil veintitrés». |
| 15 | 24/04/2023 / 25/04/2023 | Recurso de revisión: se forma cuaderno de antecedentes, se distribuyen copias de agravios y se remite. Notificación personal al tercero interesado y por oficio a las responsables y al MPF. |
| 16 | 05/06/2023 / 06/06/2023 | El Colegiado admite la revisión; se vincula el expediente electrónico. |
| 17 | 25/01/2024 / 26/01/2024 | Valoración documental: el expediente es DESTRUIBLE y se remite como concluido al archivo. |
| 18 | 25/01/2024 / 26/01/2024 | Testimonio del 8.º TCC del 11/01/2024: «PRIMERO. Se confirma la sentencia recurrida. SEGUNDO. Se SOBRESEE». |

### 1.3 Sentido, razonamiento y efectos de la sentencia
- **Sentido:** se sobresee con base en el art. 63, fracción IV, de la Ley de Amparo, por **inexistencia del acto reclamado**. La sentencia no estudia los conceptos de violación (pp. 10 y 13). Resolutivo: «ÚNICO. Se sobresee en el presente juicio de amparo» (p. 15).
- **Oportunidad:** el quejoso conoció el acto el 11/02/2022, así que el plazo corrió del 14/02 al 04/03/2022 y la demanda presentada el 01/03/2022 fue oportuna (p. 5).
- **Razonamiento central:**
  - La Sala negó el acto. Según su informe, por la aclaración del 23/01/2017 el actor demandó al Banco Nacional de Crédito Rural, S.N.C. como fusionante, a través del SAE como liquidador, y el 22/02/2017 se ordenó emplazarlo (pp. 6-7; texto completo sin testar en RT pp. 18-19).
  - Por tanto, «no se ordenó el emplazamiento de la aquí quejosa, toda vez que no fue demandada en el juicio de origen, ni ha sido enderezada la demanda en su contra, por lo que no existía obligación de la Octava Sala […] de llamarla» (p. 7).
  - Hechos del laboral que cita: el 13/02/2020 la Sala remitió los autos a la Unidad de Proyectistas (foja 643 vuelta del tomo de pruebas). El 14/02/2022 advirtió que había pruebas pendientes, **regularizó el procedimiento** y fijó audiencia (foja 645 vuelta) (p. 7).
  - Como «aún no ha sido dictado laudo», la quejosa «puede hacer valer sus derechos directamente ante la autoridad responsable» (2a./J. 198/2008) (p. 8).
  - No hay elemento que acredite un nexo previo que dé lugar a litisconsorcio pasivo necesario (2a./J. 121/2006) (pp. 13-15).
- **Efectos:** ninguno sobre el laboral. El juicio siguió su curso.

---

## 2. QT 65/2022, Octavo Tribunal Colegiado en Materia de Trabajo del Primer Circuito

### 2.1 Identificación
- **NEUN:** 30030442. Órgano SISE 69. Número de control OCC: 20220807045700989/2022 (ficha).
- **Recurrente:** FIDEICOMISO FONDO DE PENSIONES DEL SISTEMA BANRURAL, por conducto de su fiduciaria NACIONAL FINANCIERA, S.N.C., I.B.D. (QT p. 1). El apoderado está testado. Su personalidad se reconoció con el instrumento notarial 221,030 de la notaría 151 de la CDMX, del 24/06/2019 (QT pp. 7-8).
- **Resolución recurrida:** acuerdo del 23/03/2022 que **desechó de plano** la demanda del AI 1042/2022 por el art. 61, fracción XVIII (definitividad: debía agotarse el incidente de nulidad, arts. 752 y 762 LFT y 141 LFTSE). Lo firmó Andrés Dávila Ruiz de Chávez, secretario en funciones de Juez 7.º (QT pp. 5-27).
- **Integración y ponencia:** ponente la Magistrada Rebeca Patricia Ortiz Alfie; secretario Gabino Hernández Cruz (QT p. 1). El tribunal se integraba con Martín Ubaldo Mariscal Rojas (presidente en funciones), Rebeca Patricia Ortiz Alfie y Carlos Rafael Durán Suárez, secretario en funciones de magistrado (QT p. 79).
- **Fechas clave:**
  - El recurrente fue notificado del desechamiento el 27/04/2022, con efectos el 28/04/2022 (QT p. 5).
  - Escrito de queja: 03/05/2022 (QT pp. 3-5). Presentación ante el TCC el 10/05/2022 e ingreso el 11/05/2022 (ficha).
  - Admisión por Presidencia: 13/05/2022. Turno: 19/05/2022 (QT p. 4; ficha).
  - Listado: 03/06/2022. **Sesión: 09/06/2022, por unanimidad, «procedente y fundado»** (QT p. 1).
  - Engrose: 21/06/2022 (QT p. 79). Notificación: 22/06/2022 (ficha).
  - **Archivo:** 28/06/2022, remitido el 29/06/2022. Depuración: 27/02/2026 (ficha).

### 2.2 Cronología de la ficha SISE
La ficha salta del acuerdo 3 al 12; los acuerdos 4 a 11 no están.

| # | Auto / publicación | Contenido |
|---|---|---|
| 1 | 13/05/2022 / 16/05/2022 | Se admite la queja; domicilio y autorizados; notificación por lista al MPF y por oficio al juez; consulta física con cita; aviso sobre supresión de datos personales. |
| 2 | 19/05/2022 / 20/05/2022 | Turno a la Magistrada titular de la Ponencia «B». |
| 3 | 06/06/2022 / 07/06/2022 | Licencia médica de la Magistrada Edna Lorena Hernández Granados; Carlos Rafael Durán Suárez es secretario en funciones de magistrado desde el 25/04/2022. Integración: Mariscal Rojas (presidente en funciones), Ortiz Alfie y Durán Suárez. |
| 12 | 09/06/2022 / 22/06/2022 | «ÚNICO.- Es PROCEDENTE y FUNDADO el recurso de queja». |
| 13 | 28/06/2022 / 29/06/2022 | Oficio del Juzgado 7.º que acusa recibo del testimonio y de la copia certificada del AI. Se ordena el archivo como concluido y la depuración. |

### 2.3 Sentido, razonamiento y efectos
- **Sentido:** la queja es procedente y fundada (QT pp. 77-78). Los agravios sobre violación de garantías por el juez se declararon inoperantes (QT pp. 43-46). Los demás resultaron esencialmente fundados (QT pp. 46-50).
- **Razonamiento central:**
  - El fideicomiso se ostentó como **tercero extraño en estricto sentido**, no por equiparación. No es parte del laboral, en el que se demandó al Banco de Crédito Rural del Centro Norte una pensión jubilatoria. Alega ser litisconsorte pasivo necesario por ser el ente que paga las pensiones de los jubilados del extinto Sistema Banrural (QT pp. 50 y 60).
  - Al tercero extraño no se le exige definitividad (3a./J. 44/90) (QT pp. 63-65).
  - El juez erró, incluso al hablar de «notificar el laudo a la parte demandada, aquí promovente» (QT p. 62).
  - El estado del laboral, regularizado el 14/02/2022, solo podría importar para el **art. 61, fracción XII (interés jurídico)**. Esa es una cuestión de fondo, propia de la sentencia y no del auto inicial (QT pp. 68-69 y 73-74).
  - Que el emplazamiento como tercero interesado en el otro amparo (admitido el 09/02/2022) se haya ordenado a FOPESIBAN «no constituye un motivo suficiente que permita considerar que […] haya sido señalada como demandada» (QT pp. 62-63).
- **Efectos (cita):** se ordena «dejar insubsistente el auto recurrido, y de no encontrar motivo de prevención o causa de improcedencia diversa a la que inicialmente consideró, provea lo conducente sobre la admisión de la demanda» (QT p. 74).
- **Hechos relevantes del texto:**
  - El fideicomiso conoció el laboral al ser emplazado como tercero interesado en el amparo que promovió el actor ante el mismo Juzgado 7.º (QT pp. 29-30 y 47).
  - Las imágenes de la demanda (QT pp. 53, 55 y 57) reproducen el art. 15.º transitorio de la Ley Orgánica de la Financiera Rural (DOF 26/12/2002), el contrato de fideicomiso del 30/06/2003 y su cláusula tercera, y los arts. 689 y 690 LFT y 14 y 16 constitucionales. Las pp. 52, 54, 56, 58, 59 y 60 suprimen otras fojas de la demanda porque contienen el nombre del actor y el número del laboral.

---

## 3. RT 46/2023, Octavo Tribunal Colegiado en Materia de Trabajo del Primer Circuito

### 3.1 Identificación
- **NEUN:** 32709274. Número de control OCC: 20230807010600606/2023 (ficha).
- **Recurrente:** FOPESIBAN, por conducto de Nacional Financiera, S.N.C., I.B.D., y de su apoderado (testado) (RT pp. 1 y 3).
- **Resolución recurrida:** sentencia dictada en la audiencia del 05/08/2022 y engrosada el 31/03/2023 en el AI 1042/2022 (RT p. 3).
- **Tercero interesado:** el actor del laboral, que denunció la improcedencia por el art. 61, fracción XII, mediante el escrito con folio 9210 (RT p. 59).
- **Integración al resolver:** Fernando Issac Ibarra Gómez (presidente), Rebeca Patricia Ortiz Alfie (ponente) y Edna Lorena Hernández Granados. Secretario de acuerdos: Jonathan Ortega Pelaez (RT p. 71).
- **Fechas clave:**
  - Notificación de la sentencia al recurrente: 04/04/2023. Según el RT, «surtió efectos al día diez siguiente»; el plazo corrió del 11 al 24/04/2023 y los agravios se presentaron el 21/04/2023 (RT p. 28).
  - Presentación ante el TCC: 25/05/2023; ingreso: 26/05/2023 (ficha).
  - Admisión: 31/05/2023 (RT p. 27). Turno: 19/06/2023 (RT p. 27). Returno: 29/11/2023, a Arturo Santiago Ceballos (RT p. 28).
  - El asunto se listó para el 06/12/2023 y se dio vista por art. 64, segundo párrafo, el 08/12/2023. El recurrente no manifestó nada; el plazo corrió del 13 al 15/12/2023 (RT p. 29). Devolución a la ponencia: 02/01/2024.
  - Listado: 05/01/2024. **Sesión: 11/01/2024, por unanimidad** (RT p. 1). Engrose: 23/01/2024 (RT p. 71). Notificación: 24/01/2024 (ficha).
  - **Archivo:** 29/01/2024, remitido el 30/01/2024. «Conservable íntegramente» (ficha).

### 3.2 Cronología de la ficha SISE

| # | Auto / publicación | Contenido |
|---|---|---|
| 1 | 31/05/2023 / 01/06/2023 | Se admite la revisión; domicilio, autorizados y consulta electrónica; vista al MPF. La parte con resolución favorable tiene 5 días para adherirse. Aviso sobre originales y versión pública. |
| 2 | 19/06/2023 / 20/06/2023 | Turno a la Magistrada Ortiz Alfie (Ponencia «B»). Integración desde el 03/04/2023: Ortiz Alfie (presidenta), Hernández Granados y Verónica Díaz Madrigal (secretaria en funciones de magistrada). |
| 3 | 03/10/2023 / 04/10/2023 | Por el oficio SEADS/2120/2023 llega Fernando Issac Ibarra Gómez en lugar de Martín Ubaldo Mariscal Rojas, desde el 01/10/2023. Nueva integración: Ortiz Alfie, Hernández Granados e Ibarra Gómez. |
| 4 | 29/11/2023 / 30/11/2023 | Por el oficio SEADS/2535/2023, Arturo Santiago Ceballos es secretario en funciones de magistrado en sustitución de Ortiz Alfie desde el 17/11/2023. Se le **returna** el asunto. Integración: Ibarra Gómez (presidente en funciones), Hernández Granados y Santiago Ceballos. |
| 5 | 08/12/2023 / 11/12/2023 | El RT.-46/2023 se listó el 29/11/2023 para la sesión del 06/12/2023. El Pleno advirtió la causa del **art. 61, fracción XII, en relación con el art. 5, fracción I** y da vista de 3 días al recurrente. Después se devuelve a la Ponencia «B». |
| 6 | 02/01/2024 / 03/01/2024 | El plazo transcurrió sin manifestaciones; se devuelve a la Magistrada Ortiz Alfie. |
| 7 | 11/01/2024 / 24/01/2024 | «PRIMERO. Se confirma la sentencia recurrida. SEGUNDO. Se SOBRESEE en el juicio de amparo 1042/2022». |
| 8 | 29/01/2024 / 30/01/2024 | Acuse del testimonio, de los autos originales del AI 1042/2022 y de un tomo de pruebas en copia certificada del **juicio laboral 256/017**. Archivo como concluido; conservación tras 3 años. |

### 3.3 Sentido, razonamiento y efectos
- **Sentido:** se confirma la sentencia y se sobresee, **por motivo distinto**: art. 63, fracción V, en relación con el 61, fracción XII, y el 5, fracción I (RT pp. 68 y 70).
- **Razonamiento central:**
  - El agravio es fundado contra la inexistencia: fue incongruente sobreseer por no haber sido demandado ni emplazado, cuando eso era justamente lo que el quejoso reclamaba (RT pp. 56-58).
  - El Tribunal asume jurisdicción (art. 93, fracción V) y advierte de oficio, «al igual que la parte tercera interesada», la falta de interés jurídico (RT pp. 58-61).
  - No hay afectación actual, inmediata y directa, porque «no existe constancia en el expediente laboral, y tampoco se allegó prueba al sumario, que evidenciara la emisión de un laudo en el que fuera impuesta condena vinculada con el pago de la pensión jubilatoria» (RT pp. 65-66).
  - Cita: «no se advierte la existencia de condena alguna, como consecuencia de la emisión de un laudo […] caso en el cual, estará en oportunidad de hacer valer lo que a su derecho convenga» (RT p. 66).
  - Reitera lo anunciado en la QT 65/2022 (RT pp. 66-67). Cita P./J. 7/2019 sobre la denuncia del juicio a terceros (RT pp. 68-69).
- **Efectos:** el AI 1042/2022 queda sobreseído en definitiva. La pretensión del FOPESIBAN de reponer el laboral para ser llamado como litisconsorte no prosperó.
- **Dato clave para el INDEP:** el agravio transcribe la demanda del amparo del actor. En ella se señaló como tercero interesado al «BANCO NACIONAL DE CRÉDITO RURAL DEL CENTRO NORTE, S.N.C., EN LIQUIDACIÓN POR CONDUCTO DEL LIQUIDADOR SERVICIO DE ADMINISTRACIÓN Y ENAJENACIÓN DE BIENES (AHORA INSTITUTO PARA DEVOLVER AL PUEBLO LO ROBADO INDEP)», con domicilio en Av. Insurgentes Sur 1931, Col. Guadalupe Inn, Álvaro Obregón. El Juzgado 7.º ordenó emplazarlo junto con el FOPESIBAN (RT pp. 38-39).

---

## 4. AI 165/2022, Juzgado Primero de Distrito en Materia de Trabajo en la Ciudad de México (NO RELACIONADO)

### 4.1 Identificación
- **NEUN:** 29425694. Órgano SISE 527. Número de control OCC: 2022001416/2022 (ficha).
- **Quejoso:** persona física por propio derecho, con nombre testado `******** **** *******` (AI 165 p. 4).
- **Autoridad responsable:** Junta Especial Número Quince de la Local de Conciliación y Arbitraje de la CDMX (p. 4).
- **Tercero interesado:** no se ordenó notificarlo porque aún no estaba emplazado (p. 5).
- **Acto reclamado:** el acuerdo del 23/09/2021 que fijó la audiencia de demanda y excepciones para el 02/05/2022 (pp. 5-6).
- **Laboral de origen:** número testado en la sentencia; 2013/2020 según la ficha.
- **Juez:** Luis Antonio Hernández Berrios, con la secretaria Cecilia Hidalgo Pichardo (p. 3).
- **Fechas:**
  - Demanda: 15/12/2021 (p. 3). La ficha registra la presentación el 26/01/2022.
  - Admisión: 27/01/2022 (p. 5).
  - Audiencia y sentencia: 11/02/2022 a las 10:30 (p. 3). Notificación por lista: 14/02/2022 (p. 8).
  - Ejecutoria: 03/03/2022. Cumplimiento declarado: 19/04/2022.
  - Archivo: 24/05/2022. Depuración y destrucción: 31/08/2025 (ficha).

### 4.2 Cronología de la ficha SISE

| # | Auto / publicación | Contenido |
|---|---|---|
| 1 | 27/01/2022 / 28/01/2022 | Se admite. Exhorto al juicio en línea; audiencia el 11/02/2022 a las 10:30; notificaciones vía interconexión. |
| 2 | 08/02/2022 / 09/02/2022 | Informe justificado de la Presidenta de la JE 15 con copias del laboral 2013/2020; vista a las partes. Desahogado el requerimiento sobre otros amparos. |
| 3 | 11/02/2022 / 14/02/2022 | «LA JUSTICIA DE LA UNIÓN AMPARA Y PROTEGE…». |
| 4 | 03/03/2022 / 04/03/2022 | No se interpuso revisión: causa ejecutoria y se requiere a la Junta. |
| 5 | 01/04/2022 / 04/04/2022 | Oficio de cumplimiento; vista de 3 días a la quejosa. |
| 6 | 19/04/2022 / 20/04/2022 | Sin manifestaciones; **se declara cumplida** la ejecutoria. |
| 7 | 24/05/2022 / 25/05/2022 | Sin inconformidad, causa estado. Archivo como totalmente concluido. |

### 4.3 Sentido
- **Ampara para efectos.** Hubo violación del art. 873 LFT (audiencia dentro de 15 días). Por proximidad y mayor beneficio no se anula la nueva fecha, el 28/03/2022, fijada por el proveído del 01/02/2022.
- La Junta debía informar dentro de 3 días si se celebró la audiencia o, si no, fijar otra fecha dentro del plazo legal (pp. 6-8).
- **Sin relación con el 256/2017 ni con el INDEP.**

---

## 5. Cómo se encadenan los asuntos (incluido el DT 1134/2023)

```
Laboral 2668/1997 (antecedente; Tercera Sala TFCA, según inferencia) ── cosa juzgada ─┐
                                                                                         ▼
Laboral 256/2017 Octava Sala TFCA (demanda 16/01/2017; actor vs Banrural fusionante en liquidación vía SAE/INDEP)
   │
   ├─ AI [165/2022 del Juzgado 7.º, probable] del actor por omisión de dictar laudo
   │     (admisión 09/02/2022; FOPESIBAN e INDEP emplazados como terceros; FOPESIBAN el 11/02/2022)
   │        └─ por ese emplazamiento FOPESIBAN conoce el laboral
   │
   ├─ AI [número testado] del Juzgado 9.º (14/03/2022) ─ returno por conocimiento previo ─► AI 1042/2022 Juzgado 7.º
   │        AI 1042/2022: desechado el 23/03/2022
   │           └─ QT 65/2022 (8.º TCC) fundada el 09/06/2022 → admisión el 06/07/2022
   │        AI 1042/2022: sobreseído (inexistencia); audiencia 05/08/2022, engrose 31/03/2023
   │           └─ RT 46/2023 (8.º TCC), 11/01/2024: confirma y sobresee (falta de interés jurídico) → archivo
   │
   ├─ Laudo del 28/04/2023: ABSUELVE al demandado (prescripción y cosa juzgada) (DT p. 131)
   │     ├─ DT 17/2024 (8.º TCC, «vinculado»): demanda de FOPESIBAN desechada el 09/01/2024, firme el 19/01/2024
   │     │     (ficha DT, acuerdo 5; DT p. 97)
   │     └─ DT 1134/2023 (8.º TCC), del actor: NIEGA el amparo el 27/06/2024 (engrose 11/07/2024)
   │           → devuelve los laborales 256/2017 y 2668/1997 (acuse 12/08/2024) → archivo 27/11/2024
```

**Puntos de enlace documentados:**
- QT pp. 3-4 y AI 1042 p. 2: la queja es contra el desechamiento del AI 1042.
- RT p. 3 y ficha RT: la revisión es contra la sentencia del AI 1042.
- La ficha del AI 1042 enlaza la QT 65/2022 y el RT 46/2023.
- Ficha RT, acuerdo 8: «juicio laboral 256/017».
- Ficha DT: origen 256/2017 de la Octava Sala.

El DT 1134/2023 no cita los números AI 1042, QT 65 ni RT 46; la búsqueda en todo el texto extraído no encontró ninguna mención. Comparte con ellos el laboral, la Sala, la ponente Ortiz Alfie y el FOPESIBAN.

**Datos del DT útiles para la cadena:**
- La Sala admitió la demanda el 18/01/2017 y tuvo como demandado al «SAE (Banco Nacional de Crédito Rural del Centro Norte, S.N.C., en Liquidación fusionante y subsistente)» (DT p. 92).
- Contestó el Banrural en liquidación el 09/03/2017 (DT p. 94).
- La Sala informó al TCC que, «si bien compareció a juicio como demandado el Banco Nacional de Crédito Rural del Centro Norte», FOPESIBAN «tiene el carácter de tercero interesado **al haber concluido la existencia de la primera**» (DT p. 97; ficha DT, acuerdo 6).
- El resolutivo identifica el juicio como «seguido por el quejoso en contra del Banco de Crédito Rural del Centro Norte S.N.C., a través del SAE; **actualmente Nacional Financiera […] fiduciaria del FOPESIBAN**» (DT pp. 181-182).

---

## 6. Situación actual para el INDEP y pendientes

1. **AI 1042/2022, QT 65/2022 y RT 46/2023: concluidos y archivados.**
   - El AI se archivó el 25/01/2024 y se remitió el 23/02/2024; es «destruible».
   - La QT se archivó el 28/06/2022; depuración el 27/02/2026.
   - El RT se archivó el 29/01/2024; es conservable.
   - Fuentes: fichas.
   - **El INDEP no fue parte formal en ninguno según lo que consta.** El quejoso fue el FOPESIBAN, la responsable la Octava Sala y el tercero interesado identificado el actor (RT p. 59). No queda nada pendiente en esa cadena.
   - Resultado útil para el INDEP: el intento del FOPESIBAN de reponer el laboral no prosperó, y el laudo no quedó anulado por ese motivo.
2. **El laboral 256/2017 tiene laudo absolutorio del 28/04/2023** (DT p. 131).
   - El amparo directo del actor (DT 1134/2023) se negó el 27/06/2024 (ficha DT; DT p. 181).
   - La demanda de amparo del FOPESIBAN (DT 17/2024) se desechó, y el desechamiento quedó firme el 19/01/2024 (ficha DT).
   - Por lo que consta en los documentos federales, **el laudo absolutorio está firme**. No consta ningún recurso posterior; la ficha del DT termina con el archivo del 27/11/2024.
3. **Pendientes y acciones sugeridas (no son plazos procesales):**
   - Descargar el **AI 165/2022 del Juzgado 7.º** (`organismo=1425`). Es el relacionado auténtico y probablemente el amparo del actor en el que se emplazó al INDEP.
   - Consultar el **DT 17/2024** del 8.º TCC (amparo directo del FOPESIBAN contra el laudo, desechado).
   - Localizar el **número del AI del Juzgado 9.º** (radicado el 14/03/2022; testado).
   - En el TFCA (Octava Sala, 256/2017), verificar si se ordenó el archivo definitivo después de recibir los autos devueltos el 12/08/2024.
   - Verificar con qué carácter actúa hoy el INDEP, dado que la Sala informó que el Banrural «concluyó su existencia» y tiene al FOPESIBAN como tercero (DT p. 97).
   - Dato del repositorio INDEP, no de estas fuentes: `tfca/vigilados.json` registra «laudo absolutorio firme» y «Apersonamiento del INDEP acordado el 23/10/2026», y el reporte del 01/12/2026 menciona un asiento del 10/11/2026, «DEVUELVASE COPIA CERTIFICADA». Conviene cotejarlo con el expediente físico.

---

## 7. Lista de expedientes y números mencionados

| Número | Órgano | Año / fecha | Estado o nota | Fuente |
|---|---|---|---|---|
| Laboral **256/2017** | Octava Sala TFCA | Demanda del 16/01/2017 | Laudo absolutorio del 28/04/2023 | Fichas AI 1042 y DT; DT pp. 3 y 131 |
| Laboral **2668/1997** | Probablemente Tercera Sala TFCA (venía de la JE 42 de la JFCA en Torreón; escrito del 30/06/1997) | 1997 | Antecedente de la cosa juzgada. **El vínculo del número con la Tercera Sala es inferencia** | Ficha DT, acuerdos 1, 3 y 10; DT pp. 144 y 167 |
| **AI 1042/2022** | Juzgado 7.º de Distrito en Materia de Trabajo CDMX (NEUN 29734226) | 2022 | Sobreseído y archivado | Ficha; PDF |
| AI [testado] | Juzgado 9.º de Distrito en Materia de Trabajo CDMX | Radicado el 14/03/2022 | Devuelto por conocimiento previo | AI 1042 p. 2; QT p. 6 nota 4; RT p. 10 nota 6 |
| **AI 165/2022 (Juzgado 7.º)** | Juzgado 7.º, órgano 1425 | 2022 | Relacionado según la ficha del AI 1042; probablemente el amparo del actor por omisión de laudo, admitido el 09/02/2022. **Por descargar** | Ficha AI 1042; QT p. 62; RT pp. 38-39 |
| **QT 65/2022** | 8.º TCC Trabajo, 1er Circuito (NEUN 30030442) | 2022 | Fundada; archivada | Ficha; PDF |
| **RT 46/2023** | 8.º TCC Trabajo (NEUN 32709274) | 2023-2024 | Confirma y sobresee; archivado | Ficha; PDF |
| **DT 1134/2023** | 8.º TCC Trabajo (NEUN 34066698) | 2023-2024 | Niega amparo el 27/06/2024; archivado el 27/11/2024 | Ficha DT; DT pp. 1 y 181 |
| **DT 17/2024** | 8.º TCC Trabajo | 2024 | Demanda del FOPESIBAN desechada el 09/01/2024, firme el 19/01/2024 | Ficha DT, acuerdo 5; DT p. 97 |
| AI 165/2022 (Juzgado 1.º) | Juzgado 1.º de Distrito en Materia de Trabajo CDMX (NEUN 29425694) | 2022 | **No relacionado**. Ampara para efectos; destruido el 31/08/2025 | Ficha; PDF |
| AI 1499/2021 | Juzgado 1.º de Distrito en Materia de Trabajo CDMX | 2021 | Relacionado con el AI 165/2022 del 1.º; **no relacionado** con el 256/17 | Ficha AI 165 |
| Laboral 2013/2020 | JE 15 de la Local de Conciliación y Arbitraje CDMX | 2020 | **No relacionado** | Ficha AI 165 |

Otros datos útiles:
- Números de control OCC: AI 165 (1.º), 2022001416/2022; QT, 20220807045700989/2022; RT, 20230807010600606/2023; DT, 20230807031816139/2023.
- Fideicomiso Nafin **80320** (QT p. 53, imagen).
- Instrumento notarial **221,030**, notaría 151 CDMX, 24/06/2019 (QT p. 8).
- Escrito con folio **9210** del tercero interesado (RT p. 59).
- Oficios del CJF: SEADS/995/2022, SEADS/1209/2022, SEADS/723/2023, SEADS/2120/2023, SEADS/2535/2023, SEADS/2552/2024, CCJ/ST/240/2022 y CCJ/ST/1014/2022.
- Oficio 3787 del AI 165 (1.º).

---

## 8. Datos dudosos, testados o contradicciones

1. **El AI 165/2022 descargado es de otro órgano.** La relación del AI 1042 apunta al 165/2022 del mismo Juzgado 7.º, no del 1.º. La descarga actual (órgano 527) es un falso positivo.
2. **El laudo aparece en la síntesis del acuerdo 6 del AI 1042 (06/07/2022).** Dice «incluido el laudo dictado en éste, y su ejecución» y niega la suspensión «respecto de la ejecución del laudo por la cantidad…». Pero la propia sentencia (pp. 7-8 y 14) y la QT (p. 10) dicen que en esa época **aún no se dictaba el laudo**, que se dictó el 28/04/2023 (DT p. 95). La síntesis parece un formato no adaptado o recoger lo que alegó el quejoso. Hay que cotejarla con el auto completo.
3. **Calificación del quejoso.** La QT resolvió que el FOPESIBAN se ostentó como tercero extraño **en estricto sentido** (QT pp. 50 y 60). Aun así, la sentencia del AI lo trató como tercero extraño **por equiparación** (AI pp. 6 y 8), y el RT lo calificó de incongruente (RT pp. 56-57).
4. **El RT ignoró el laudo ya dictado.** Al resolver el 11/01/2024 dijo que no había laudo con condena «ni certeza del rumbo» del laboral (RT pp. 65-67). Para entonces el laudo del 28/04/2023 ya existía y el mismo Tribunal había admitido el DT 1134/2023 el 03/01/2024. Se explica porque el art. 93, fracción VII, solo permite considerar las pruebas rendidas ante el juez (RT p. 66), pero es una disonancia de hecho.
5. **Fecha del desahogo de la prevención.** El AI (p. 2), el RT al transcribir la sentencia (p. 14) y la ficha dicen 05/07/2022; el RT, en su resultando, dice «promoción de cuatro de julio de dos mil veintidós» (RT p. 11).
6. **Cómputo de la revisión.** La notificación fue el 04/04/2023 y, según el RT, «surtió efectos al día diez siguiente» (RT p. 28). No se explican los días intermedios; posiblemente se descontaron días inhábiles de Semana Santa, pero **no consta**. La ficha registra la notificación el 03/04/2023 (publicación).
7. **Ubicación.** La ficha del RT registra Venustiano Carranza; la del AI 1042 y la del DT, Cuauhtémoc. El domicilio de la Sala está en la Alcaldía Cuauhtémoc (RT p. 4).
8. **Número del laboral mal citado.** El quejoso citó un número equivocado, de 9 caracteres testados, en lugar del correcto, de 8 (QT p. 22). La Sala también comunicó «el número correcto del juicio laboral» (ficha AI 1042, acuerdo 8). «256/2017» tiene 8 caracteres, lo que es compatible; es un indicio, no una prueba.
9. **Fecha de la demanda laboral.** El quejoso dijo que la demanda estaba «fechada el 10 de enero de 2017» (RT pp. 6 y 8). Las sentencias dan como fecha de presentación el 16/01/2017 (AI p. 4; DT p. 4). No es contradicción: una es la fecha del escrito y otra la de su presentación.
10. **Denominación del demandado.** Varía entre «Banco de Crédito Rural del Centro Norte, S.N.C.», «Banco Nacional de Crédito Rural, S.N.C. (fusionante)» y, en el amparo del actor, «Banco Nacional de Crédito Rural **del Centro Norte**» (RT p. 38). La aclaración del 23/01/2017 fija al Banco Nacional de Crédito Rural, S.N.C., en liquidación, como fusionante (RT pp. 18-19; DT pp. 92-94).
11. **Extinción del Banrural.** La Sala informó que la demandada «concluyó su existencia» (DT p. 97), y el DT identifica a FOPESIBAN como «actualmente» la parte demandada (DT pp. 181-182). Esto incide en la legitimación del INDEP como liquidador. **No consta** cuándo ni por qué acto concluyó la existencia.
12. **Contradicciones internas del AI 165 (1.º).**
    - Fecha del acto reclamado: la ficha dice 15/12/2020; la sentencia, auto del 23/09/2021 (p. 6). El 15/12/2021 es la fecha de la demanda (p. 3).
    - Fecha de presentación: la ficha dice 26/01/2022; la sentencia, 15/12/2021.
    - La certificación final dice que «no existe información clasificada» (p. 11), aunque el nombre del quejoso y el número del laboral están testados (pp. 1 y 4).
13. **Datos testados que no se pueden recuperar de las versiones públicas:**
    - nombre del actor y de los apoderados;
    - números del AI del Juzgado 9.º, del amparo del actor y del laboral (en las sentencias; el 256/2017 se acredita solo por las fichas);
    - montos de la garantía y de la suspensión (ficha AI 1042, acuerdo 6);
    - fojas de la demanda suprimidas (QT pp. 52-60).
14. **Acuerdos ausentes en las fichas.** Faltan los acuerdos 1, 4 y 11 del AI 1042, del 4 al 11 de la QT y el 2 del DT. Las fichas no son exhaustivas.
15. **Fechas de los sellos de firma de las versiones públicas:** 09/09/23 en el AI 1042; 22/04/24 en la QT y el RT; 08/09/22 en el AI 165; 15/05/26 en el DT. Son fechas de elaboración de la versión pública, no del fallo. Las firmas de los fallos: AI 1042, 31/03/2023 (pp. 17-18); QT, 21/06/2022 (pp. 82-85); RT, 23/01/2024 (pp. 74-77).
