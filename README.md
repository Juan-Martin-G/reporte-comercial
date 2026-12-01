# Reporte Comercial GEMCO — panel HTML

Panel estático (HTML + JS, sin compilación) que reemplaza al Reporte Comercial semanal de Power BI.
El Excel es la fuente de verdad: `scripts/build.py` lee las tablas del Excel, las valida y escribe
los JSON de `docs/data/`; el panel (`docs/index.html`) solo los muestra.

Uso exclusivo de GEMCO. El ingreso es con correo autorizado y un código de 6 dígitos que llega por
correo (ver "Seguridad y acceso" más abajo).

## Preparación (una sola vez)

```
pip install -r scripts/requirements.txt
```

Requiere Python 3.10 o superior. Para ver el panel hace falta un navegador; los gráficos se cargan
desde cdnjs, así que la revisión local necesita internet.

## Flujo semanal

1. **Actualizar el Excel de Facturación** como siempre (facturas, provisiones, TecService, etc.).
2. **Fecha de corte:** escribir la fecha de corte de la semana en `Real_PPTO!J142` (por ejemplo,
   20-11-2026). Las tablas resumen (semanal, YTD, PPTO acumulado, año anterior) se calculan con esa
   fecha y no con la de hoy. `K163` ("Fecha de Hoy") no se usa.
3. **Actualizar el Excel de Visitas.**
4. **Guardar y cerrar los dos Excel** desde Excel. Guardar recalcula las fórmulas, y el build lee
   los valores guardados. Si el archivo queda abierto, el build falla con `PermissionError`.
5. **Copiarlos a `data/raw/`** con el prefijo de la fecha de corte:
   `AAAAMMDD Facturacion.xlsx` y `AAAAMMDD Visitas.xlsx` (por ejemplo `20261127 Facturacion.xlsx`).
   Mover los de la semana anterior a `data/raw/old/`. El build toma, para cada uno, el archivo con
   el prefijo más reciente.
6. **Láminas:**
   - **Pipeline:** dejar el PPT de la semana en `laminas/pipeline/` con la fecha AAAAMMDD en el
     nombre, por ejemplo `20261127 Pipeline GEMCO.pptx`. No hace falta exportar nada: el build toma
     el PPT más reciente, lo convierte con PowerPoint (una lámina por diapositiva visible, en su
     orden, con el título de cada diapositiva), borra las láminas anteriores y mueve el PPT a
     `referencia/`. Si el PPT trae más o menos diapositivas (por ejemplo Endoscopía 1/2 y 2/2), la
     galería se adapta sola. Si no hay PPT nuevo, se mantienen las láminas de la semana anterior.
     El panel muestra la fecha del PPT.
   - **Inventario:** reemplazar las imágenes de `laminas/inventario/` (PNG, JPG o WEBP) con nombre
     `NN-titulo`, en el orden del PBI (P29–P32). Por ejemplo, `01-stock-valorizado-grupo.png` se
     muestra primero con el título "Stock valorizado grupo". El panel muestra la fecha en que se
     modificaron las imágenes.
7. **Correr el build:**
   ```
   python scripts/build.py
   ```
   El reporte termina con `RESULTADO: N errores, M advertencias`:
   - Si hay un **ERROR**, el build se detiene y no escribe nada: el panel sigue con los datos de la
     semana anterior. Hay que corregir el Excel y volver a empezar desde el paso 4.
   - Las **advertencias** no detienen el build. Revisarlas (tabla de abajo); el panel las muestra en
     Resumen → "Datos y validaciones".
8. **Revisar en local:**
   ```
   python -m http.server -d docs
   ```
   y abrir <http://localhost:8000> (pide el ingreso con correo y código). Mirar el encabezado (semana
   y fecha de corte), el Resumen y cualquier aviso amarillo bajo el encabezado.
9. **Commit y push** solo de `docs/` y `laminas/`. Nunca de `data/raw/`, `referencia/`, Excel, .pbix
   ni .pptx (`.gitignore` los excluye; si algo se sube por error queda en el historial aunque se borre):
   ```
   git add docs laminas
   git commit -m "Datos al AAAA-MM-DD"
   git push
   ```
   GitHub Pages publica el cambio en uno o dos minutos.

## Seguridad y acceso

- **Ingreso:** correo autorizado → código de 6 dígitos enviado con EmailJS → el panel se abre. La
  sesión dura hasta cerrar la pestaña; "Cerrar sesión" está en la cabecera.
- **Lista de correos autorizados:** está en `docs/assets/js/acceso.js`, en `ACCESO.autorizados`
  (cerca del inicio del archivo; un correo por línea, entre comillas y con coma al final). Para un
  dominio completo se puede usar `ACCESO.dominios`, por ejemplo `['gemco.cl']`. Los correos se comparan
  sin distinguir mayúsculas y sin espacios. Después de editar: `git add docs`, `git commit` y
  `git push`; el cambio queda en línea en 1–2 minutos. La lista es visible en el repositorio público.
- **Alcance (decisión de Juan Martín, 01-12-2026):** el repositorio es **público** y los datos de
  `docs/data/*.json` van **en claro**. El ingreso es solo una barrera visual: cualquiera puede
  descargar esos archivos desde GitHub o desde la URL de Pages sin pasar por el ingreso, y lo
  publicado queda en el historial de git.
- **Mejora futura:** cifrar los datos como en el repo de Existencias (AES-256-GCM con una frase
  secreta que llega en el correo del código) y publicar un solo archivo `.enc` en vez de los JSON.

## Errores (detienen el build)

| Mensaje | Qué pasa | Qué hacer |
|---|---|---|
| `no hay ningún 'AAAAMMDD Facturacion.xlsx'` | No hay archivo con prefijo en `data/raw/`. | Copiarlo con el nombre del paso 5. |
| `PermissionError` | El Excel está abierto. | Cerrarlo en Excel y volver a correr. |
| 1 · tabla o columnas faltantes | Se renombró una tabla o una columna del Excel. | Devolverle el nombre que tenía (lo indica el mensaje). |
| 2 · Mes/Año/Semana distinto al de su Fecha | En `Tabla1`, fórmulas desplazadas o pegadas como valor. | Rearrastrar las fórmulas de Mes, Año y Semana en las filas listadas. |
| 3 · Real_PPTO ≠ Σ Tabla1 | El real del año en curso de `Real_PPTO` no cuadra con las facturas. | Revisar las fórmulas de `Real_PPTO` de la línea y el mes listados, y el Catalogo de las facturas de ese mes. |
| 5 · `Real_PPTO!J142 no contiene una fecha` | Falta la fecha de corte o quedó como texto. | Escribir la fecha en J142, guardar y cerrar. |
| 7 · 'Propietario de oportunidad' trae fechas | Encabezados corridos en una tabla de TecService. | Realinear encabezados y datos en la tabla indicada. |
| 8 · '$ (vs Mismo Mes AA)' no coincide | La columna R de la tabla semanal no suma el mismo período del año anterior. | Revisar la fórmula de la columna R: del día 1 al día de corte del mismo mes del año anterior. |
| 11 · celdas numéricas que traen texto | Un número quedó como texto en una tabla o en Real_PPTO; el Excel lo ignora al sumar. | Escribir el número en cada celda listada. |
| 12 · número dañado (dígitos con comillas en medio) | Un reemplazo (Ctrl+H) dejó textos como `283""11267674` en celdas con valor. | Escribir el número correcto en cada celda listada. Antes de reemplazar en todo el libro, acotar el rango o revisar la lista de cambios. |
| Pipeline: el nombre del PPT debe traer la fecha | El PPT de `laminas/pipeline/` no tiene AAAAMMDD en el nombre. | Renombrarlo, por ejemplo `20261127 Pipeline GEMCO.pptx`. |
| Pipeline: no se pudo convertir el PPT | No hay PowerPoint en el equipo, o el archivo está dañado o abierto. | Cerrar el PPT y reintentar. Si sigue: exportarlas a mano desde PowerPoint (Archivo → Exportar → PNG → Todas las diapositivas), dejarlas en `laminas/pipeline/` como `01-titulo.png`, `02-…`, borrar `laminas/pipeline/indice.json`, mover el PPT a `referencia/` y correr el build. |
| 13 · ejecutivo repetido en un mes, o mes idéntico a otro | En Visitas, un bloque de mes copiado sin actualizar. | Corregir el mes o el bloque indicado en Visitas_Total. |

## Advertencias (no detienen el build)

| Mensaje | Qué hacer |
|---|---|
| 4 · facturas "Sin Catalogar", Tipo Cliente #N/A o "Revisar", Empresa 3 vacía | Catalogar esas filas en el Excel. Si el monto es 0 puede esperar. |
| `valor(es) de 'X' no tienen el tipo esperado y se exportan vacíos` | Un valor de error de Excel (#N/A, #DIV/0!…) en una columna numérica, o un valor que no es fecha en una columna de fecha. Revisar la celda indicada. |
| Nota: ejecutivos que dejan de aparecer | Solo informativa: es esperado cuando alguien deja la empresa. Revisar solo si el nombre no corresponde. |
| Tabla1: filas sin Fecha con monto, o Tipo distinto de Factura/Provisión | No se exportan. Completar la Fecha o el Tipo. |
| 5 · fecha de corte distinta de la última factura | J142 no coincide con la factura más reciente. Si la diferencia no es esperada, actualizar J142 o cargar las facturas que faltan. |
| 5 · `G105` distinta de la semana de J142 | Revisar que G105 siga siendo `=WEEKNUM(J142;2)`. |
| 9 · la fórmula de 'Delta (%)' no es igual en todas las filas | Copiar la fórmula de la mayoría a las filas listadas en la tabla semanal. |
| 10 · Catalogo que no es línea de Real_PPTO | Escritura distinta de una línea (ej.: "INCARDIA" en vez de "Incardia"). Corregir la fórmula o el valor de Catalogo. |
| Real_PPTO: no se encontraron las partidas a excluir | Cambió el nombre de `PPTO / Privado /2025` o `PPTO / Público /2025`. Avisar para actualizar `PARTIDAS_EXCLUIDAS` en build.py. |
| Prefijo del archivo ≠ fecha de corte, o prefijos distintos entre Facturación y Visitas | Revisar que se copió el archivo de la semana correcta. |
| `laminas/<sección>/ no tiene imágenes` / imágenes sin prefijo NN | Cargar las láminas o renombrarlas con `NN-`. |

## Estructura

```
data/raw/        Excel de la semana (no se sube)   data/raw/old/  semanas anteriores
referencia/      .pbix, PDF del PBI (no se sube)
laminas/         imágenes de Pipeline e Inventario (se suben)
scripts/         build.py y requirements.txt
docs/            panel publicado: index.html, assets/, data/ (JSON generados), laminas/ (copia)
```

Las reglas de datos, las validaciones y las decisiones de diseño están en `CLAUDE.md`.
