# Organizador · Gestión Comercial

Aplicación web para la Gerencia de Gestión Comercial: reuniones, tareas por subgerencia, reportes, comunicación interna y puente con Excel. Es una sola página (`index.html`) sin servidor propio.

## Estado actual

- Los datos se guardan en el navegador de cada usuario. Todavía no se comparten entre personas.
- La conexión con Supabase (datos compartidos, usuarios reales, recordatorios) es el siguiente paso.
- Contraseña inicial de cada usuario: `CRE-usuario-2026!` (por ejemplo `CRE-gcs-2026!`). Cámbialas antes de un uso real.

## Estructura

| Archivo | Para qué sirve |
| --- | --- |
| `index.html` | La aplicación lista para publicar. Es lo único que sirve Vercel. |
| `src/app.js` | Pantallas y lógica de la aplicación. |
| `src/core.js` | Lectura y escritura de Excel. |
| `src/template.html` | Estructura y estilos. |
| `src/datos-iniciales.json` | Subgerencias y usuarios iniciales. |
| `src/logo.txt` | Logo en formato de texto (base64). |
| `build.py` | Une los archivos de `src/` en `index.html`. |

## Cambiar la aplicación

1. Edita los archivos de `src/`.
2. Ejecuta `python3 build.py` para regenerar `index.html`.
3. Sube los cambios a GitHub. Vercel publica solo la nueva versión.

## Publicar en Vercel

1. En vercel.com pulsa **Add New…** y elige **Project**.
2. En la lista de repositorios, junto a **Organizador**, pulsa **Import**.
3. En **Framework Preset** elige **Other**. No cambies **Build Command** ni **Output Directory**.
4. Pulsa **Deploy**.
