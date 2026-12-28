# Instrucciones para Claude

## Publicar cambios

El dueño del repositorio autoriza de forma permanente lo siguiente: cuando termines un cambio que él haya pedido y pasen las pruebas (`npm test`), sube la rama de trabajo, abre la pull request hacia `main` y fusiónala sin pedir confirmación. Después comprueba que los flujos «Pruebas» y «pages build and deployment» terminan bien en `main` y avisa de que ya está en la web (https://xabier10.github.io/control-gastos/).

Pregunta antes de fusionar solo si el cambio puede afectar a los datos guardados del usuario (IndexedDB, archivo de sincronización) o al formato del Excel que se exporta, o si alguna prueba falla.

## Convenciones

- Responde al usuario en el idioma en que te escriba (español o inglés).
- Sube `VERSION` en `sw.js` en cada cambio publicado, para que la app avise de la actualización.
- No subas nunca archivos `.xlsx` reales: contienen datos personales.
- Pruebas: `npm test` (Node + Playwright con Chromium). Las capturas se guardan si se define `SCREENSHOTS_DIR`.
