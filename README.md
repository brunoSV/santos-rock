# Santos Rock: formulario de opinión

Página web con 5 preguntas para el público del festival. Es anónima.

- `index.html`: la página completa. GitHub Pages la publica desde la rama `main`.
- `apps-script/Codigo.gs`: el programa que recibe las respuestas y las guarda en una hoja de cálculo de Google.

## Conectar la hoja

1. En la hoja de cálculo: Extensiones > Apps Script, pegar `Codigo.gs` y ejecutar `preparar` una vez.
2. Implementar > Nueva implementación > Aplicación web. Ejecutar como: yo. Acceso: cualquier persona.
3. Copiar la dirección que termina en `/exec` en la constante `DESTINO` de `index.html`.

Mientras `DESTINO` esté vacía, la página muestra el aviso "Vista previa" y no guarda nada.
