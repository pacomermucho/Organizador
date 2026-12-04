# Gestión Comercial · Reuniones y seguimiento de tareas

Aplicación web para una Gerencia de Gestión Comercial y sus subgerencias. Sirve para reuniones, tareas por subgerencia con historial de avances y evidencias, tableros, calendario, reportes, comunicación interna (anuncios con confirmación), recordatorios, e importación y exportación de Excel.

Este archivo es la guía para quien continúe el proyecto.

## Índice

1. Cómo está hecha
2. Archivos
3. Base de datos
4. Roles y permisos
5. Poner la aplicación en marcha desde cero
6. Cambiar la aplicación
7. Pendientes y límites conocidos
8. Glosario

## 1. Cómo está hecha

- **Página:** una sola página web (`index.html`), sin servidor propio. Está escrita en HTML, CSS y JavaScript sin frameworks.
- **Datos:** se guardan en **Supabase**. Ahí están la base de datos PostgreSQL, las cuentas de usuario, el almacenamiento de evidencias y los avisos en tiempo real. La página se conecta con la librería `@supabase/supabase-js`.
- **Publicación:** la hace **Vercel** directamente desde el repositorio de GitHub. Cada cambio en la rama `main` se publica solo.
- **Librerías externas:** se cargan desde jsDelivr al usarse.
  - ExcelJS 4.4.0, para Excel.
  - jsPDF 2.5.1, para PDF.
  - supabase-js 2.118.0, para la conexión.
- **Seguridad:** la página solo lleva la clave **publicable** de Supabase. Quién puede ver o cambiar qué lo deciden las reglas por fila (RLS) de la base de datos.

## 2. Archivos

| Archivo | Para qué sirve |
| --- | --- |
| `index.html` | La aplicación armada y lista para publicar. No se edita a mano: la genera `build.py`. |
| `build.py` | Une los archivos de `src/` en `index.html`. |
| `src/config.json` | Dirección y clave publicable del proyecto de Supabase. **Es lo primero que se cambia** al usar otro proyecto. |
| `src/app.js` | Pantallas, permisos, conexión y sincronización con Supabase, inicio de sesión. |
| `src/core.js` | Lectura inteligente de Excel, importación (con fusión sin duplicar) y exportación (con hoja de Dashboard). |
| `src/template.html` | Estructura de la página y estilos (colores, tipografía, diseño). |
| `src/datos-iniciales.json` | Siglas y nombres de las subgerencias, en el orden en que se muestran. |
| `src/logo.txt` | Logo en formato de texto (base64). |
| `supabase/migrations/*.sql` | Los tres scripts de la base de datos, en orden. |
| `vercel.json` | Configuración de Vercel. |

## 3. Base de datos

Las tablas se crean con los scripts de `supabase/migrations`.

| Tabla | Qué guarda |
| --- | --- |
| `subgerencias` | Sigla y nombre de cada subgerencia. |
| `usuarios_iniciales` | Correos autorizados con su rol. En la app se ve como **Configuración**, bloque **Correos autorizados**. |
| `perfiles` | Una fila por cuenta: nombre, rol, subgerencia y estado (`activo` o `pendiente`). |
| `permisos` | Interruptores generales de lo que pueden hacer las subgerencias. |
| `tableros` | Tableros de tareas, incluidos los que vienen de hojas de Excel. |
| `tareas` | Tareas: responsable, fechas, avance, origen (Gerencia o subgerencia), datos de Excel. |
| `avances` | Historial de avances de cada tarea, con la evidencia adjunta. |
| `reuniones` | Reuniones con agenda, fecha y subgerencias convocadas. |
| `anuncios` y `respuestas` | Comunicación interna y respuestas de las subgerencias. |
| `preferencias` | Personalización de cada usuario (gráficos, bloques, recordatorios). |

Las evidencias se guardan en el almacenamiento `evidencias` de Supabase, con un límite de 1 MB por archivo. Cada una va en una carpeta con el id de su tarea.

## 4. Roles y permisos

- **Gerente:**
  - Ve todo y controla todo.
  - Aprueba o rechaza las solicitudes de acceso.
  - Autoriza correos y cambia roles.
- **Subgerente:**
  - Ve las tareas de su subgerencia y las transversales.
  - Crea tareas, registra avances y modifica las suyas.
  - En las tareas que asignó Gerencia, solo puede registrar avances, no cambiar el resto.
- **Cuenta en espera:** no ve ningún dato hasta que un gerente la aprueba.
- **Primera cuenta:** la primera que se crea en un proyecto nuevo queda como gerente.
- **Reglas de seguridad:**
  - Siempre debe quedar al menos un gerente.
  - Nadie puede cambiar su propio rol.
  - Las reglas están en los scripts SQL y las cumple la base, no la página.

## 5. Poner la aplicación en marcha desde cero

1. **Crear el proyecto en Supabase.**
   - En supabase.com pulsa **New project**.
   - Ponle un nombre, una contraseña de base de datos y elige región (São Paulo es la más cercana a Bolivia).
2. **Crear la base de datos.**
   - En el menú **SQL Editor** pulsa **New query**.
   - Pega el contenido de cada script y pulsa **Run**, en este orden:
     1. `20261203000000_esquema_inicial.sql`
     2. `20261203010000_solo_correos_autorizados.sql`
     3. `20261203020000_solicitar_acceso.sql`
3. **Copiar los datos de conexión.**
   - En **Project Settings** → **Data API**, copia la **Project URL**.
   - En **Project Settings** → **API Keys**, copia la **Publishable key**.
   - Pega las dos en `src/config.json` y ejecuta `python3 build.py`.
   - Nunca pongas la clave secreta (`secret` / `service_role`).
4. **Publicar.** Sube el repositorio a GitHub. Luego, en vercel.com:
   1. Pulsa **Add New…** → **Project** y, junto al repositorio, pulsa **Import**.
   2. Si el código está dentro de una carpeta, en **Root Directory** elige esa carpeta.
   3. En **Framework Preset** elige **Other** y pulsa **Deploy**.
5. **Enlazar la dirección.**
   - En Supabase, en **Authentication** → **URL Configuration**, pega la dirección de Vercel en **Site URL**.
   - Pega la misma dirección también en **Redirect URLs** con **Add URL**.
6. **Primera cuenta.** Abre la app y pulsa **Crear mi cuenta**. Esa cuenta queda como gerente. Después comparte el enlace con los demás.

## 6. Cambiar la aplicación

1. Edita los archivos de `src/`.
2. Ejecuta `python3 build.py` para regenerar `index.html`.
3. Sube los cambios a la rama `main`. Vercel publica solo la nueva versión.

**Cambios en la base de datos:** van en un script nuevo dentro de `supabase/migrations`, con la fecha al inicio del nombre. Se ejecutan en el **SQL Editor** y nunca se editan los scripts que ya se ejecutaron. Se pueden probar en local con PGlite (`@electric-sql/pglite`).

**Cómo guarda la app:** compara el estado actual con lo último guardado y envía solo las filas que cambiaron (funciones `toRows`, `doSync` y `reloadAll` en `src/app.js`). Si la base rechaza un cambio, avisa y vuelve a cargar lo guardado.

## 7. Pendientes y límites conocidos

- **Avisos por correo:** el usuario puede elegirlos, pero todavía no se envían. Falta una función programada en Supabase (Edge Function con cron) que mande los recordatorios.
- **WhatsApp y chatbot:** aparecen como "Próximamente".
- **Correos de confirmación de cuenta:** con el servidor de correo incluido en el plan gratis de Supabase solo salen unos pocos por hora. Para uso real conviene configurar un servidor de correo propio en **Authentication** → **Emails** → **SMTP Settings**.
- **Plan gratis de Supabase:** pausa el proyecto tras una semana sin uso y tiene límites de almacenamiento. Para uso diario conviene el plan Pro.
- **Plantilla de Excel:** la plantilla importada para exportar con el mismo formato se guarda en el navegador de quien la importó, no en la base.

## 8. Glosario

- **Supabase:** servicio que guarda la base de datos, las cuentas y los archivos.
- **Vercel:** servicio que publica la página web desde GitHub.
- **Script SQL o migración:** instrucciones que crean o cambian tablas y reglas de la base.
- **RLS (reglas por fila):** reglas que deciden qué filas puede ver o cambiar cada persona.
- **Clave publicable:** clave de Supabase que puede ir en la página. No da permisos por sí sola.
- **Trigger:** acción automática de la base cuando pasa algo, por ejemplo crear el perfil al crear una cuenta.
