# Control de Gastos

App para anotar gastos e ingresos de Xabier (Dinamarca, moneda base el euro) y seguir el mismo Excel de siempre. Es una PWA estática: HTML, CSS y JavaScript en la raíz del repositorio, sin compilación. GitHub Pages la sirve desde `main` en [https://xabier10.github.io/control-gastos/](https://xabier10.github.io/control-gastos/).

## Qué hace

- **Importar** el `.xlsx` (hoja Registro) la primera vez. Los movimientos y el archivo original se guardan en IndexedDB, en el propio iPhone.
- **Añadir** fecha, concepto, importe y moneda (DKK o €; el DKK pasa a euros dividiendo entre 7,433). La categoría se propone sola y se puede corregir. Abajo quedan los movimientos creados en la app, con editar y borrar.
- **Semanas** ISO (lunes a domingo), de la más reciente a la más antigua, con total gastado, desglose por categoría, ingresos y neto. Hay selector de año, totales y media.
- **Meses** con el mismo criterio: gasto por categoría, total, Salary, Otros ingresos, ingresos, neto y tasa de ahorro (neto / ingresos). Cada año tiene filas Total y Media.
- **Gráficos** dibujados en el dispositivo: gasto e ingresos de 24 meses, reparto por categoría, ahorro acumulado y gasto de las últimas 26 semanas.
- **Exportar Excel** reescribe las entradas de la app sobre una copia del archivo original (el original guardado no se modifica) y lo ofrece con la hoja de compartir de iOS para guardarlo en iCloud Drive. El nombre es `Gastos_AAAA-MM-DD.xlsx`.

La categoría automática mira, en este orden, el concepto ya visto (el más frecuente y, si empatan, el más reciente), las reglas de palabras del Excel, un voto por palabras del historial y, si nada encaja, Puntuales (resto). Una corrección manual enseña ese concepto para la próxima vez.

## Privacidad

Los movimientos y el Excel no salen del iPhone. No hay servidor, cuentas ni analítica, y la app no hace peticiones a otros sitios. Este repositorio solo contiene el código. No subas el `.xlsx` real: `*.xlsx` está en `.gitignore`.

## Importar y exportar

1. Abre la app y pulsa **Importar Excel**. Elige el libro con la hoja Registro.
2. Apunta los movimientos nuevos en **Añadir**.
3. Pulsa **Exportar**. En el iPhone se abre la hoja de compartir: elige Guardar en Archivos y la carpeta de iCloud Drive. Si el navegador no puede compartir archivos, se descarga el `.xlsx`.
4. Volver a exportar no duplica filas: parte otra vez del Excel original guardado y vuelve a escribir todas las entradas creadas en la app. Las que ya exportaste quedan marcadas.
5. **Volver a importar** sustituye todo lo guardado en el dispositivo (pide confirmación).

Deporte no tiene fórmula en el Excel: si eliges esa categoría, la exportación escribe un 1 a mano, igual que en la hoja. Si la categoría no es la que darían las fórmulas de la fila, se escribe un 1 en su columna y un 0 en las que entrarían en conflicto.

## Instalar en el iPhone

1. Abre [https://xabier10.github.io/control-gastos/](https://xabier10.github.io/control-gastos/) en Safari.
2. Pulsa el botón Compartir.
3. Elige **Añadir a pantalla de inicio**.
4. Ábrela desde el icono Gastos. Funciona sin red después de la primera visita.

## Pruebas

Hace falta Node 22 y, para el recálculo, LibreOffice. El Excel de ejemplo no está en el repositorio; indícalo con `SAMPLE_XLSX`:

```bash
SAMPLE_XLSX=/ruta/muestra.xlsx node --test tests/workbook.test.js
```

El test comprueba que, al exportar, el resto del paquete no cambia salvo la hoja Registro, el ajuste de recálculo y la eliminación de `calcChain`; que las filas nuevas son correctas; y que LibreOffice recalcula los resúmenes.
