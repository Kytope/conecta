# Melón Conecta – Demo

Demo en línea de **Melón Conecta** («Planificamos juntos. Construimos mejor.»), una aplicación para planificar despachos de hormigón entre Melón y sus clientes.

La aplicación real funciona sobre Google Apps Script + Google Sheets. En esta demo, todo corre en el navegador: Sheets y los servicios de Apps Script están simulados y los datos se guardan solo en el `localStorage` de quien la abre.

## Accesos de prueba

| Perfil  | Código   | Contraseña  |
|---------|----------|-------------|
| Melón   | —        | `melon2026` |
| Cliente | `DEMO01` | `demo2026`  |

El botón **Reiniciar demo** borra los datos locales y vuelve al estado inicial.

## Estructura

```
index.html            Marcado de la página
css/styles.css        Estilos (los colores corporativos están en :root)
js/gas-simulado.js    Simulación de SpreadsheetApp, CacheService, Utilities, etc.
js/servidor.js        Código del servidor (Code.gs) sin cambios
js/demo.js            Carga los datos de demo y simula google.script.run
js/app.js             Interfaz del cliente
```

Los scripts se cargan en ese orden y comparten el ámbito global, igual que en Apps Script.

## Publicar en GitHub Pages

1. Sube el repositorio a GitHub.
2. En **Settings → Pages**, elige *Deploy from a branch*, rama `main`, carpeta `/ (root)`.
3. La demo quedará en `https://<usuario>.github.io/<repositorio>/`.
