# Complemento «Gestión de Publicaciones» 2.0

Archivos para el Static Web App (misma carpeta que la 1.1):

| Archivo | Qué hace |
|---|---|
| `taskpane.html` / `taskpane.css` | Panel. |
| `taskpane.js` | Sesión (Office SSO), reconocimiento del archivo y llamadas a ATCore (`v2/contexto`, `v2/accion`). |
| `caratula.js` | Carátula y aceptar el control de cambios al publicar (el pintado es el de la 1.1). |
| `demo.js` | Modo demo sin cuenta (validación de Microsoft, capacitación). `taskpane.html?demo=1` lo abre directo. |
| `manifest.xml` | Versión 2.0.0.0; se quitó el dominio de la Azure Function. |

Configurar: `CONFIG.API_BASE` en `taskpane.js`; `TU-ATCORE` y `CLIENT_ID_DE_LA_APP` en `manifest.xml` (los mismos valores de la 1.1; Entra ID no cambia).
Para probar contra una revisión puntual: `taskpane.html?clave=R123` (igual exige que tu cuenta tenga acceso).
Los archivos llevan `?v=2.0.0` en el HTML para que Office no use los de la 1.1 en caché; súbelo al cambiar de versión.
