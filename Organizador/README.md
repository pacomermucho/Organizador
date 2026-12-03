# Organizador · Gestión Comercial

Aplicación web para la Gerencia de Gestión Comercial: reuniones, tareas por subgerencia, reportes, comunicación interna y puente con Excel. Es una sola página (`index.html`) sin servidor propio.

## Estado actual

- Los datos se guardan en Supabase (proyecto `vbcpjucwoaovboymlsti`) y se comparten entre todos los usuarios. Los cambios de otros aparecen solos.
- Cada persona crea su cuenta con su propio correo. La primera cuenta queda como gerente; las demás esperan aprobación en **Configuración**, bloque **Solicitudes de acceso**. Un correo autorizado antes en **Correos autorizados** entra directo.
- La página usa solo la clave publicable de Supabase. La seguridad la dan las reglas por fila de la base (ver `supabase/migrations`).

## Preparar la base de datos (una sola vez)

En Supabase, menú **SQL Editor**, ejecuta en este orden el contenido de:

1. `supabase/migrations/20261203000000_esquema_inicial.sql`
2. `supabase/migrations/20261203010000_solo_correos_autorizados.sql`
3. `supabase/migrations/20261203020000_solicitar_acceso.sql`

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
