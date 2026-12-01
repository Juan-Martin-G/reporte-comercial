# Reporte Comercial GEMCO — panel HTML

Migración del Reporte Comercial semanal (Power BI) a un panel HTML estático publicado en GitHub Pages.
Debe mostrar todo lo que muestra hoy el Power BI, igual o mejor, y funcionar bien en teléfono y computador.

## Principio central

**El Excel es la fuente de verdad.** Juan Martín cataloga, ordena y actualiza los Excel a mano cada semana.
El panel NO recalcula la lógica de negocio: lee las mismas tablas de Excel que hoy lee Power BI
(valores ya calculados por las fórmulas) y las muestra. Cualquier cifra del panel debe poder rastrearse
a una tabla y fila del Excel.

## Estructura del repo

```
reporte-comercial/
├── CLAUDE.md
├── README.md                 # cómo actualizar cada semana
├── .gitignore
├── data/raw/                 # NO SE SUBE. AAAAMMDD Facturacion.xlsx y AAAAMMDD Visitas.xlsx
│   └── old/                  # versiones anteriores (se mueven a mano)
├── referencia/               # NO SE SUBE. Reporte Comercial.pbix, PDF exportado del PBI, analisis-reporte-pbi.md
├── laminas/                  # SÍ se sube. Imágenes listas que entrega Juan Martín
│   ├── pipeline/             # NN-titulo.png  (ej. 01-equipos-esterilizacion.png)
│   └── inventario/           # NN-titulo.png
├── scripts/
│   ├── build.py              # Excel → docs/data/*.json + validaciones
│   └── requirements.txt      # pandas, openpyxl
└── docs/                     # raíz de GitHub Pages (Settings → Pages → main /docs)
    ├── index.html
    ├── assets/ (css, js, logos)
    ├── data/  (json generados)
    └── laminas/ (copiadas por build.py)
```

`.gitignore` mínimo:
```
data/raw/
referencia/
*.xlsx
*.xlsm
*.pbix
__pycache__/
```

## Reglas de datos y seguridad

Criterio vigente desde el 12-11-2026 (decisión de Juan Martín).

- El panel es de uso exclusivo de GEMCO. **Los datos se muestran tal como vienen del Excel: no se enmascara, anonimiza ni oculta información.** `Nombre Cliente` y `Nombre Producto` (incluidas las glosas de factura y las líneas sin monto) se exportan sin modificar. No agregar reglas de omisión ni chequeos que detengan el build por RUT, correos u otros datos personales.
- **Nunca** commitear Excel, .pbix, .pptx ni nada de `data/raw/` o `referencia/`. Si algo se sube por error, avisar: queda en el historial de git aunque se borre.
- **Seguridad definida (decisión de Juan Martín, 01-12-2026, opción "a"):** repositorio **público** con los JSON de `docs/data/` **en claro**, y como única barrera la validación de correo + código por EmailJS en JS (`docs/assets/js/acceso.js`). Juan Martín conoce el alcance: el acceso es solo una barrera visual; cualquiera puede descargar los JSON (clientes, glosas con datos personales, márgenes, TecService) desde el repositorio o desde la URL de Pages sin pasar por el login, y lo publicado queda en el historial de git. Con esta definición **se puede hacer push**.
- **Mejora futura (opción "b", como el repo de Existencias):** cifrar los datos con AES-256-GCM (clave por PBKDF2 desde una frase secreta que llega en el correo de EmailJS) y publicar un solo `.enc` en vez de los JSON. Es la única forma de proteger los datos con un repo público.
- `build.py` exporta **solo las columnas que el panel usa**; no agregar columnas extra. Por no usarse en el panel siguen fuera: Rut, Correo_Clie, Nombre del contacto, Descripción de casos, Titular, Cod. SalesForce.
- No se migran y no se leen: hoja `Reporte Comisiones` (sueldos), tabla `Vendedores` (EBITDA por vendedor, página oculta en PBI), hojas `BASE Guillermo (Junio)`, `QUERY SAP (...)`, `Validación`, `Hoja1`.
- **Excluir** las partidas de PPTO `PPTO / Privado /2025` y `PPTO / Público /2025` (son números aleatorios). El resto de las partidas de `Real_PPTO` sí se usan.
- Acceso (`docs/assets/js/acceso.js`, adaptado de `login.js` de Cumplimiento de proveedores): correo autorizado → código de 6 dígitos por EmailJS (mismo servicio y plantilla) → el panel arranca recién validado el código (`<html class="sin-acceso">` oculta todo; `Panel.iniciar()` lo llama acceso.js). Sesión en `sessionStorage` con claves propias `rc_*` (dura hasta cerrar la pestaña); botón "Cerrar sesión" en la cabecera. Correos autorizados en `ACCESO.autorizados` (y dominios completos en `ACCESO.dominios`). Es una barrera visual, no seguridad real; no prometer más que eso.

## Fuentes: tablas de Excel (ListObjects) a leer

Leer siempre el archivo más reciente de `data/raw/` según el prefijo AAAAMMDD.
Los rangos de cada tabla están en `xl/tables/tableN.xml` dentro del .xlsx (atributos `displayName` y `ref`);
leerlos de ahí y luego leer valores con `openpyxl.load_workbook(read_only=True, data_only=True)`.
No hardcodear rangos: crecen cada semana.

### Facturacion.xlsx
| Tabla Excel | Hoja | Uso en el panel |
|---|---|---|
| `Tabla1` | Facturacion a Fecha | Explorador de clientes, marcas, productos; facturación por empresa. Montos en CLP. Filas `Tipo = "Provisión"` no tienen fecha (Año=1900): tratarlas aparte. |
| `Real_PPTO` | Real_PPTO | Real vs PPTO vs año anterior y detalle PPTO. Formato ancho (Enero..Diciembre) → despivotear como hace el PBI. En MM$. |
| `Ingresos_Rec_NoRec_Prv_Pb` | Real_PPTO | Tabla YTD por línea de negocio (Ingresos, Provisión, GD, Total YTD, PPTO acum., deltas, AA, PPTO anual), abierta por Público/Privado y Empresa. En MM$. Filas de subtotal "Ingresos Recurrentes"/"Ingresos No Recurrentes" ya vienen calculadas: no sumarlas dos veces. |
| `Ingresos_Por_Semana` | Real_PPTO | Facturación semanal del mes actual (S1..S5) y comparaciones vs PPTO, mes anterior, mismo mes AA. |
| `PRV_PB_242526` | Real_PPTO | Público vs Privado por línea y año 2024–2026. |
| `Ts_Seguimiento_de_Casos` | TecService | Casos abiertos. |
| `Ts_Casos_Historicos` | TecService | Casos históricos. |
| `Ts_Oportunidades` | TecService | Pipeline TecService. |
| `Ts_Brecha_Oportunidades_Por_Fact` | TecService | Oportunidades por facturar del mes. |
| `Ts_Oportunidaes_Mes` (sic) | TecService | Oportunidades facturadas del mes. |
| `Ts_Oportunidades_a_la_fecha` | TecService | Oportunidades facturadas a la fecha. |
| `Ts_Ejecución_Contratos` | TecService | Ejecución de contratos. |
| `Ts_Resumen_Fact_Contratos_Por_Mes` | TecService | Facturación de contratos del mes. |

`Ts_Brecha_Sin_Stock` no se exporta: ningún visual visible del PBI la usa (el "sin stock" de P38 sale de `Ts_Oportunidades` con Etapa = "En espera de Repuestos").

### Visitas.xlsx
| Tabla | Hoja | Uso |
|---|---|---|
| `Visitas_Total` | Tabla General | Visitas por ejecutivo, mes, semana; días efectivos; meta. Ojo: la hoja tiene ~1M filas de rango usado; leer solo el `ref` de la tabla. |

Única transformación de valores en el build: la columna `Mes` de `Visitas_Total` se pasa a minúsculas (en el Excel el mismo mes viene como "Noviembre" y "noviembre"). Queda anotada en `manifest.json` → `notas`.

### Medidas del PBI a replicar (en JS, sobre los JSON)
- Ingresos = Σ Total Linea Venta; Costos = Σ Total Costo Linea; Margen = Ingresos − Costos; Margen % = Margen / Ingresos.
- Ingresos YTD = Σ Total Linea Venta con Tipo="Factura"; Descuento por Provisión = Σ con Tipo="Provisión"; Ingreso Total = suma de ambas.
- Vs % (vs 2026) = (Valor 2026 − Valor partida) / Valor partida, en blanco para la partida 2026.
- KPI Visitas por Día = Σ Total / Σ Días Efectivos para realizar Visitas.
- Color KPI visitas = escala por cumplimiento (KPI Visitas Diarias / Meta): <0,20 #D9534F; <0,35 #E57373; <0,50 #F4A261; <0,65 #F7C873; <0,80 #FFE08A; <0,90 #CDE7B0; <1,00 #A8D08D; <1,15 #7BC67B; resto #4CAF50.
- % Público / % Privado = parte / TOTAL.

Las definiciones exactas de cada visual (campos, filtros de visual y de página, Top N, orden)
están en `referencia/Reporte Comercial.pbix` (es un zip en formato PBIR):
`Report/definition/pages/<id>/visuals/<id>/visual.json`. Leerlas cuando haya duda sobre un filtro.
Los logos están en `Report/StaticResources/RegisteredResources/` (Gemco, MMQ, Incardia): copiarlos a `docs/assets/`.

## Validaciones en build.py

Imprimir un reporte al final. Un error detiene el build; una advertencia no.

1. ERROR: tabla esperada no encontrada o columnas faltantes.
2. ERROR: en `Tabla1`, filas con Fecha válida donde Mes ≠ MONTH(Fecha), Año ≠ YEAR(Fecha) o Semana ≠ bucket del día. Este error ya ocurrió por fórmulas desplazadas; listar las filas.
3. ERROR: `Real_PPTO` real del año en curso por línea y mes ≠ Σ `Tabla1` (Tipo=Factura) por Catalogo y mes de Fecha / 1e6. Tolerancia 0,001.
4. ADVERTENCIA: filas con Catalogo = "Sin Catalogar", Tipo Cliente = #N/A o "Revisar", o Empresa 3 vacía. Mostrar cantidad y monto.
5. Fecha de corte (desde el 01-12-2026): la fija Juan Martín en `Real_PPTO!J142`; I142, I105, G105 y J163 la usan en vez de TODAY(). K163 ("Fecha de Hoy") sigue con TODAY() pero ninguna fórmula la usa: no se lee. ERROR si J142 no es una fecha. ADVERTENCIA si J142 ≠ max(Fecha) de las facturas de `Tabla1` (indica si cae dentro o fuera de esa semana) o si G105 ≠ WEEKNUM(J142;2). El panel toma la fecha de corte de J142; el "mes actual" de la validación 8 es el de J142.
6. Escribir `docs/data/manifest.json` con: archivo fuente y su fecha, fecha de corte (J142) y última factura, semana del año (G105), filas por tabla, totales de control (Σ ingresos por año y tipo) y lista de advertencias. El panel muestra fecha de corte y fuente en el encabezado, y la advertencia de la validación 5 en forma visible.
7. ERROR: la columna "Propietario de oportunidad" de cualquier tabla exportada contiene fechas (encabezados corridos respecto de los datos; ocurrió en `Ts_Brecha_Oportunidades_Por_Fact`). Se corrige en el Excel.
8. ERROR (desde el 01-12-2026, `MISMO_MES_AA_ES_ERROR = True`): en `Ingresos_Por_Semana`, "$ (vs Mismo Mes AA)" ≠ Σ `Tabla1` (Tipo=Factura) del mismo período del año anterior, tolerancia 0,001 MM$. Mes actual = mes de la fecha de corte (J142); período según `MISMO_MES_AA_PERIODO` ("mes_completo" o "hasta_corte" = del día 1 al día de la fecha de corte). Líneas contra su Catalogo; subtotales contra la suma de sus líneas (Recurrentes/No Recurrentes por Empresa y por la columna Linea de Negocio de Tabla1; "Ingresos Totales (X)" por Empresa X).
9. ADVERTENCIA: en `Ingresos_Por_Semana`, alguna columna "Delta (%)" no tiene la misma fórmula en todas las filas (se comparan las fórmulas con las filas relativas normalizadas). Lista las filas que difieren de la mayoría.
10. ADVERTENCIA: valores de `Catalogo` de las facturas de `Tabla1` que no son línea de `Real_PPTO` (variantes de escritura, p. ej. "INCARDIA"). "Sin Catalogar" queda en la validación 4.
11. ERROR: una celda numérica de cualquier tabla exportada o de `Real_PPTO` trae texto (el Excel la ignora al sumar). Lista las celdas (Hoja!A1). Los valores de error de Excel (#N/A, #DIV/0!…) en columnas numéricas y los valores que no calzan en columnas de fecha siguen como ADVERTENCIA.
12. ERROR: una celda con valor (no fórmula) de cualquier hoja del libro de Facturación tiene un número dañado por reemplazo: dígitos con comillas en medio, como `283""11267674` (pasó el 01-12-2026 por un Ctrl+H que cambió ",0" por ""). Solo textos que parecen números, para no marcar glosas con pulgadas. Lista las celdas. Las hojas que no se leen (Reporte Comisiones, BASE Guillermo, QUERY SAP, Validación, Hoja1) quedan fuera.
13. ERROR en `Visitas_Total`: un ejecutivo aparece dos veces en el mismo mes y año, o un mes es idéntico a otro (todos los ejecutivos en común, al menos 3 con visitas, con las mismas visitas por semana: bloque copiado sin actualizar). Los ejecutivos que dejan de aparecer de un mes a otro van solo como nota informativa, con nombre y último mes registrado: es esperado, porque dejaron la empresa (p. ej. Mauricio Muñoz, último mes septiembre 2026).

## Panel (docs/index.html)

- HTML + CSS + JS sin paso de compilación. `build.py` agrega `?v=<hash>` a los .js/.css en `index.html` para que el navegador no use código viejo tras una actualización. Gráficos con ECharts desde cdnjs o jsdelivr. Datos por `fetch` de `docs/data/*.json`.
- Diseño primero para teléfono; también para escritorio. Navegación por secciones (menú inferior o lateral colapsable). Tablas con scroll horizontal y primera columna fija. Filtros como selects o chips, persistentes al cambiar de sección.
- Formato chileno: `Intl.NumberFormat('es-CL')`, miles con punto y decimales con coma. Unidades explícitas en cada título (CLP o MM$).
- Encabezado: "Reporte Comercial | <rango de la semana de corte>", fecha de corte, y leyenda "DASHBOARD CONFIDENCIAL PROPIEDAD DE GEMCO S.A."
- Los textos narrativos del PBI que tienen cifras (ej. "históricamente se tiene registro de N casos con una media de X días") se generan desde los datos, no se escriben a mano.

### Secciones (equivalencia con páginas del PBI)
1. **Resumen**: tarjetas con Total YTD del año en curso vs PPTO acumulado y vs año anterior; donuts por empresa y por línea. Nueva, no existe en el PBI.
2. **Real vs PPTO vs AA** (P04, P15, gráfico de P02): columnas por mes por partida; filtros Empresa, Línea, Meses, Partida; tabla CLP MM y Vs % vs 2026; detalle del PPTO por línea.
3. **Líneas de negocio YTD** (P05): tabla de `Ingresos_Rec_NoRec_Prv_Pb` con filtros Año, Empresa, Tipo de cliente; donuts por empresa y por línea. Notas al pie: solo montos hasta la semana actual; provisiones + descuentos a la fecha de actualización; "Año anterior acumulado hasta la semana N del año (corte por número de semana, Real_PPTO!G105)" con N y la fecha calculadas de los datos (el Excel corta en DATE(año−1;1;1) + G105·7 − 1).
4. **Público / Privado** (P06): `PRV_PB_242526` con filtro Año; tabla con % y donuts.
5. **Facturación por empresa** (P03): desde `Tabla1` (Tipo=Factura), por Empresa 3 × Año × Mes; filtro Tipo cliente. Nota: solo ingresos por factura, sin provisiones.
6. **Semanal** (P08): `Ingresos_Por_Semana`, filtro Empresa; tabla y gráfico S1..S5 por línea.
7. **Clientes, marcas y productos** (P10–P14): explorador sobre `Tabla1` con filtros Año, Línea (Catalogo), Tipo cliente, Marca. Pestañas Clientes / Marcas / Productos con Ingresos, Costos, Margen, Margen %; ingresos, costos y margen por año; margen % por año.
8. **Visitas** (P28): `Visitas_Total` con filtros Año y Mes; tabla por ejecutivo S1..S5, Total, días efectivos, KPI/día con color, meta; gráfico de cobertura.
9. **TecService** (P34–P40): casos abiertos (cantidad, media de días abiertos, días desde última gestión por propietario, tabla por cliente); casos históricos (cantidad, media de días, propietario con menor y mayor media, por unidad de negocio, top 10 clientes; filtros Año, Mes, Propietario); oportunidades (pipeline por etapa y línea, brecha sin stock, pipeline en ejecución); brechas por ejecutivo (facturado mes, facturado a la fecha, por facturar del mes); contratos (contratos a ejecutar, $ a facturar, por coordinador y vendedor técnico).
10. **Pipeline** (P16–P27) y **Inventario** (P29–P32): galería de las imágenes de `laminas/<seccion>/`, ordenadas por prefijo NN, título derivado del nombre del archivo, con zoom táctil en móvil. `build.py` las copia a `docs/laminas/` y las lista en el manifest.

Casos abiertos (decisión de Juan Martín, 24-11-2026): se cuentan como abiertos los casos de `Ts_Seguimiento_de_Casos` con Estado distinto de "Cerrado" y Propietario del caso distinto de "Gestión de Casos" y "Arquitectura Seidor" (la exclusión de propietarios es la del gráfico de P34). Diferencia con el PBI: el .pbix del 20-11-2026 no filtra por Estado en P34 (ni a nivel de informe, página o visual); su tarjeta cuenta todas las filas con cliente no vacío (806 de 807, 799 cerradas). Con el criterio del panel, en el corte del 20-11-2026 el panel cuenta 8 casos. Los casos sin cliente se incluyen y se muestran como "(sin cliente)" (00004153; decisión de Juan Martín, 24-11-2026), aunque la tarjeta del PBI los deja fuera.

Decisiones de diseño aceptadas (24-11-2026): MM$ con un decimal; color fijo por línea de negocio (8 tonos de la paleta validada; REAS, Trazabilidad y Otros en gris); los donuts del Resumen usan Total YTD y lo dicen en el título ("Total YTD = facturación + provisiones + guías"); "Facturación por empresa" lleva un bloque "Total empresas" que el PBI no tiene.

Decisiones de la fase 3 (25-11-2026):
- Sección 7: no se eliminan datos. Interruptor "Todo / Vista PBI" en el detalle; la Vista PBI aplica las exclusiones de los visuales del PBI de cada pestaña (Clientes: nombre contiene "gemco"; Marcas: "- Ningún fabricante -", GASTOS ADICIONALES y GEMCO; Productos: sin nombre y producto × año con costo total 0) y muestra cuánto deja fuera cada una. En "Todo", los clientes "gemco" se marcan "Intercompañía" y quedan fuera del ranking salvo que se pida incluirlos. Productos sin nombre = "(sin nombre)". Indicadores y gráfico por año no se ven afectados.
- Margen % principal = líneas con costo > 0 (medidores del PBI), con "% de ingresos sin costo registrado" y su monto al lado. El margen sobre el total solo va en las tablas, rotulado.
- Precio de venta = Σ Total Linea Venta / Σ Cantidad (el PBI promedia la columna Precio Venta). `Precio Venta` ya no se exporta.
- TecService, casos históricos: los clientes "Gemco" y "GEMCO S.A." (filtro de página de P35–P36) se tratan como intercompañía: fuera por defecto, con opción de incluirlos y el conteo excluido a la vista.
- Los filtros de visual de P39 (N° de factura > 39486 / 39290 y OC de garantía) no se aplican; el panel informa cuánto dejarían fuera (hoy, nada).

Fase 5 (01-12-2026):
- Pipeline e Inventario son dos secciones (10 y 11) en `docs/assets/js/laminas.js`. Sin imágenes muestran "Sin láminas cargadas" con las instrucciones; no se generan imágenes de relleno. Visor a pantalla completa: pellizcar o doble toque para acercar, arrastrar para mover, deslizar para cambiar, botones − / + / 1:1, enlace para abrir la imagen sola; en escritorio, rueda, flechas, + / − / 0 y Esc. El manifest trae `version` (hash) por lámina y el panel la agrega como `?v=` para que una lámina reemplazada con el mismo nombre no salga del caché.
- Móvil (< 640 px): en las barras horizontales el nombre va sobre la barra, a todo el ancho; las tablas muestran un degradado en el borde derecho mientras quedan columnas por ver; columnas de texto (Marca, Cliente, Propietario, Estado) alineadas a la izquierda con ancho acotado y texto completo en el `title`; texto mínimo de 12 px en encabezados de tabla, pie y escala de colores.

Visitas (01-12-2026):
- La sección muestra la fecha de los datos de Visitas = último día con visitas registradas, aparte de la fecha de corte de Facturación. `build.py` la toma del registro de visitas del libro de Visitas (hoja "Cobertura - TODOS", tabla `Tabla1`), leyendo **solo** la columna Fecha (las demás traen clientes, contactos y comentarios y no se leen ni se exportan); queda en `manifest.json → visitas_datos`. ADVERTENCIA si el mes de esa fecha no es el último mes con visitas de `Visitas_Total`.
- Mes por defecto = último mes con visitas > 0 (no el último bloque del archivo). Los meses en 0 (p. ej. diciembre ya creado) se pueden elegir y muestran "Sin visitas registradas". "Mes en curso" = mes de la última visita.

Láminas (01-12-2026):
- **Pipeline:** cada semana Juan Martín deja el PPT en `laminas/pipeline/` con la fecha AAAAMMDD en el nombre (ej. "20261104 Pipeline GEMCO.pptx"). `build.py` toma el más reciente y lo exporta con PowerPoint (COM, `scripts/exportar_pptx.ps1`, solo lectura) a PNG de 1920 px, una lámina por diapositiva visible, en su orden. Los títulos salen del título de cada diapositiva (sin el prefijo "PIPELINE COMERCIAL"; si un título se repite se le agrega el subtítulo), así que la cantidad de láminas se adapta sola (p. ej. Endoscopía 1/2 y 2/2). Si el build no tiene errores: borra los PNG anteriores, escribe `laminas/pipeline/indice.json` (fecha, PPT de origen, títulos) y mueve el PPT a `referencia/`. Si hay errores en otra validación, no toca nada y el PPT se convierte en el próximo build. ERROR si el nombre no trae fecha o si no se puede convertir (sin PowerPoint), con instrucciones para exportar a mano.
- **Inventario:** imágenes que deja Juan Martín, ordenadas por prefijo NN (P29–P32); título desde el nombre del archivo.
- Cada galería muestra la fecha de sus láminas (Pipeline: fecha del PPT; Inventario: última modificación de las imágenes), separada de la fecha de corte de Facturación. Quedan en `manifest.json → laminas.<sección>.fecha`.

## Pendiente

1. **Correos autorizados:** confirmar la lista de `ACCESO.autorizados` en `docs/assets/js/acceso.js` (hoy, copia provisoria de los 6 correos de Cumplimiento de proveedores).
2. **Primer push:** crear el repo público `reporte-comercial`, push de `main` y GitHub Pages desde `main /docs`; probar el ingreso con un correo real (las pruebas locales interceptan EmailJS y no envían correos).
3. **Comparación con un PDF nuevo del PBI** exportado al mismo corte: repetir el contraste de las secciones 1 a 9 y reportar diferencias con su causa.
4. Mejora futura: datos cifrados (opción "b", ver Reglas de datos y seguridad).

## Flujo semanal (README)

El paso a paso, con qué hacer ante cada error y advertencia, está en `README.md`. En resumen:
1. Actualizar los Excel; escribir la fecha de corte en `Real_PPTO!J142`; guardar y cerrar desde Excel (para que las fórmulas queden recalculadas).
2. Copiarlos a `data/raw/` con prefijo AAAAMMDD; mover los anteriores a `data/raw/old/`.
3. Dejar el PPT de Pipeline de la semana en `laminas/pipeline/` (con fecha AAAAMMDD en el nombre) y, si cambiaron, las imágenes de `laminas/inventario/`.
4. `python scripts/build.py` y revisar errores y advertencias (convierte el PPT y lo mueve a `referencia/`).
5. Revisar en local: `python -m http.server -d docs` (pide el ingreso con correo y código).
6. Commit solo de `docs/` y `laminas/`, y push.

## Forma de trabajo

- Avanzar por fases y mostrar resultados antes de seguir: (1) build.py + validaciones + JSON, (2) estructura del panel + secciones 1–6, (3) sección 7, (4) Visitas y TecService, (5) láminas y pulido móvil.
- Antes de cerrar una sección, comparar sus cifras con el PDF exportado del PBI en `referencia/` y reportar diferencias con su causa. No ajustar números para que cuadren.
- Juan Martín prefiere implementar y decidir él: proponer, explicar el porqué y esperar confirmación en decisiones de diseño o de datos.
