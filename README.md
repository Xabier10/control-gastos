# Control de Gastos

App para anotar gastos e ingresos de Xabier (Dinamarca, moneda base el euro) y seguir el mismo Excel de siempre. Es una PWA estática: HTML, CSS y JavaScript en la raíz del repositorio, sin compilación. GitHub Pages la sirve desde `main` en [https://xabier10.github.io/control-gastos/](https://xabier10.github.io/control-gastos/).

## Qué hace

- **Importar** el `.xlsx` (hoja Registro) la primera vez. Los movimientos y el archivo original se guardan en IndexedDB, en el propio iPhone.
- **Añadir** fecha, concepto, importe y moneda (DKK o €; el DKK pasa a euros dividiendo entre 7,433, igual que la fórmula del Excel). Arriba hay botones con los conceptos más usados de los últimos 90 días; al elegir un concepto conocido se proponen su categoría y su último importe. Debajo están el resumen del mes en curso (gasto frente a la media de los 12 meses anteriores y presupuestos) y los cambios hechos en la app (movimientos nuevos, corregidos y borrados).
- **Gasto rápido** (⚡): una ventana mínima con importe, concepto (los habituales a un toque) y Guardar. La categoría se propone sola y la fecha es hoy, aunque se pueden cambiar. Aparece al abrir la app y al volver a ella tras 10 minutos; se desactiva en Ajustes. iOS no permite widgets en webs instaladas en la pantalla de inicio: esto es lo más parecido.
- **Gastos fijos**: plantillas (concepto, importe, moneda, categoría y día del mes). A partir de ese día, la app propone apuntarlos u omitirlos ese mes.
- **Movimientos**: buscador de todo el historial por concepto, categoría y fechas, con totales del resultado. Cualquier movimiento, también los del Excel, se puede editar o borrar ahí mismo (con «Deshacer»). Al exportar, la fila original del Excel se vacía y se escribe la versión corregida; mientras no exportes, «Volver al original del Excel» o «Recuperar» deshacen el cambio.
- **Semanas** ISO (lunes a domingo), de la más reciente a la más antigua, incluidas las semanas sin movimientos, con total gastado, desglose por categoría, ingresos y neto. La media semanal cuenta todas las semanas transcurridas del año.
- **Meses** con el mismo criterio: gasto por categoría, total, Salary, Otros ingresos, ingresos, neto y tasa de ahorro (neto / ingresos), y comparación con el mismo periodo del año anterior. Las medias dividen entre los meses transcurridos (en el año en curso, hasta el mes actual). Tocar un mes abre sus movimientos.
- **Años** compara un año con otro con las mismas columnas que Meses, más el gasto medio por mes y la variación frente al año anterior (por gasto medio mensual, para que un primer año incompleto no parezca más barato; el año en curso se compara con el mismo periodo del anterior). Debajo, el total y la media anual. Tocar un año abre sus movimientos.
- **Gráficos** dibujados en el dispositivo y ajustados al ancho de la pantalla: gasto e ingresos de 24 meses, reparto por categoría, ahorro acumulado y gasto de las últimas 26 semanas. Al tocar una barra se ven sus cifras; al tocarla otra vez, sus movimientos.
- **Exportar Excel** reescribe las entradas de la app sobre una copia del archivo original (el original guardado no se modifica) y lo ofrece con la hoja de compartir de iOS para guardarlo en iCloud Drive. El nombre es `Gastos_AAAA-MM-DD.xlsx`. En la hoja Registro, cada entrada nueva o corregida se coloca por fecha: va justo después del último movimiento con fecha igual o anterior. Si ahí no hay una fila libre, bajan una fila los movimientos posteriores, hasta el siguiente hueco. Lo apuntado con fecha reciente se añade al final sin mover nada, y las filas borradas se quedan vacías en su sitio. Las entradas solo se marcan como exportadas cuando confirmas que lo has guardado.
- **Sincronizar** (⇅) entre dispositivos (iPhone, iPad, Mac) con un archivo en iCloud Drive. Ver abajo.
- **Ajustes** (⚙︎): sincronización, copia de seguridad, presupuestos, gastos fijos y volver a importar.

La categoría automática mira, en este orden, el concepto ya visto (el más frecuente y, si empatan, el más reciente), las reglas de palabras del Excel, un voto por palabras del historial y, si nada encaja, Puntuales (resto). Una corrección manual enseña ese concepto para la próxima vez.

## Privacidad

Los movimientos y el Excel no salen del iPhone. No hay servidor, cuentas ni analítica, y la app no hace peticiones a otros sitios. Este repositorio solo contiene el código. No subas el `.xlsx` real: `*.xlsx` está en `.gitignore`.

## Usar la app en varios dispositivos

Safari no deja que una web lea o escriba sola en iCloud Drive: solo puede guardar mediante la hoja de compartir y abrir los archivos que eliges tú. Por eso la sincronización usa un archivo, `Gastos_datos.json`, que guardas en iCloud Drive:

1. **Exportar** comparte a la vez el Excel y `Gastos_datos.json`. En la hoja de compartir elige *Guardar en Archivos* y la misma carpeta de iCloud Drive de siempre. Si ya estaba el archivo, elige sustituirlo. También se puede guardar solo el archivo de datos desde Ajustes → *Guardar datos en iCloud*.
2. En el otro dispositivo, pulsa **⇅** y elige `Gastos_datos.json`. La app **combina** los datos, no los sustituye:
   - Las entradas creadas en cualquiera de los dispositivos se juntan sin duplicarse, porque cada una lleva un identificador propio.
   - Si una entrada se editó en los dos, gana la edición más reciente.
   - Lo borrado en un dispositivo se borra también en el otro.
   - Se usa el Excel importado más recientemente en cualquiera de los dos. Las entradas que ya están en él dejan de contar como entradas de la app.
   - Presupuestos y gastos fijos: gana la versión cambiada más recientemente.
3. Si el dispositivo tenía cambios que el archivo no, la app lo avisa y ofrece **Guardar en iCloud** para que el otro también los reciba.

En un dispositivo nuevo no hace falta el Excel: en la pantalla inicial, *Abrir Gastos_datos.json*.

Para no perder nada, sincroniza (⇅) antes de empezar a apuntar en un dispositivo y guarda el archivo (Exportar o *Guardar datos en iCloud*) al terminar.

## Copia de seguridad

Los datos solo viven en el navegador del iPhone. La app pide al navegador almacenamiento persistente, pero conviene tener copia:

1. En **Ajustes**, pulsa **Crear copia de seguridad**. Se genera `Gastos_copia_AAAA-MM-DD.json` con todos los movimientos, los ajustes y el Excel original. Guárdalo en iCloud Drive.
2. Para recuperarla, **Restaurar copia** sustituye todo lo del dispositivo por el contenido del archivo.

Ajustes avisa si la última copia tiene más de 30 días, y «Cambios hechos en la app» avisa si hay entradas sin exportar desde hace más de una semana.

## Importar y exportar

1. Abre la app y pulsa **Importar Excel**. Elige el libro con la hoja Registro.
2. Apunta los movimientos nuevos en **Añadir**.
3. Pulsa **Exportar**. En el iPhone se abre la hoja de compartir: elige Guardar en Archivos y la carpeta de iCloud Drive. Si el navegador no puede compartir archivos, se descarga el `.xlsx`. Después, confirma «Sí, guardado» para marcar las entradas como exportadas.
4. Volver a exportar no duplica filas: parte otra vez del Excel original guardado y vuelve a escribir todas las entradas creadas en la app. Las que ya exportaste quedan marcadas.
5. **Volver a importar** (en Ajustes) sustituye los movimientos por los del Excel elegido, pero conserva los ajustes y las entradas de la app que no estén en ese Excel. Pide confirmación.

Deporte no tiene fórmula en el Excel: si eliges esa categoría, la exportación escribe un 1 a mano, igual que en la hoja. Si la categoría no es la que darían las fórmulas de la fila, se escribe un 1 en su columna y un 0 en las que entrarían en conflicto.

## Instalar en el iPhone

1. Abre [https://xabier10.github.io/control-gastos/](https://xabier10.github.io/control-gastos/) en Safari.
2. Pulsa el botón Compartir.
3. Elige **Añadir a pantalla de inicio**.
4. Ábrela desde el icono Gastos. Funciona sin red después de la primera visita.

Con conexión, la app carga siempre la última versión publicada; sin conexión, usa la guardada. Cuando hay una versión nueva y la app ya estaba abierta, aparece «Hay una versión nueva» con un botón para actualizar. Al publicar cambios, sube `VERSION` en `sw.js` para que salga ese aviso.

## Pruebas

Hace falta Node 22.

```bash
npm install
npx playwright install chromium
npm test
```

GitHub Actions las pasa en cada push (`.github/workflows/test.yml`). Sin el Excel real corren:

- `tests/stats.test.js`: cálculos (medias, presupuestos, gastos fijos, búsqueda).
- `tests/sync.test.js`: combinar datos de dos dispositivos y el archivo de datos.
- `tests/synthetic.test.js`: importar y exportar con un libro sintético que imita la hoja Registro (`tests/fixtures/workbook.js`).
- `tests/e2e.test.js`: recorre la app en Chromium a tamaño de iPhone, sin red incluida, y sincroniza dos dispositivos. Con `SCREENSHOTS_DIR=/ruta` guarda capturas.

Las pruebas con el Excel real necesitan además LibreOffice. El archivo no está en el repositorio; indícalo con `SAMPLE_XLSX`:

```bash
SAMPLE_XLSX=/ruta/muestra.xlsx node --test tests/workbook.test.js
```

El test comprueba que, al exportar, el resto del paquete no cambia salvo la hoja Registro, el ajuste de recálculo y la eliminación de `calcChain`; que las filas nuevas son correctas; y que LibreOffice recalcula los resúmenes.
