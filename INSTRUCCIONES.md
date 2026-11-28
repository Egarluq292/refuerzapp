# Refuerzapp · Puesta en marcha

## 1. Publicar la app (GitHub Pages)
1. Crea el repositorio público `refuerzapp` en GitHub.
2. Sube estos archivos: `index.html`, `sw.js`, `manifest.webmanifest`, `icon.svg`, `icon-192.png` e `icon-512.png`.
3. Ve a Settings → Pages → Branch: `main` / carpeta `(root)` → Save.
4. La app quedará en `https://TU-USUARIO.github.io/refuerzapp/`.

## 2. Hoja de Google y documentos (en la cuenta de ella, mejor la de educaand)
1. Crea una hoja de cálculo nueva llamada «Refuerzapp – datos».
2. Ve a Extensiones → Apps Script, borra lo que haya y pega el contenido de `Code.gs`.
3. Cambia `CLAVE` (línea 12) por una clave propia y guarda.
4. Ve a Implementar → Nueva implementación → tipo «Aplicación web».
   - Ejecutar como: **Yo**
   - Quién tiene acceso: **Cualquier usuario**
5. Autoriza los permisos (Hojas, Docs y Drive) y copia la URL que termina en `/exec`.
6. Opcional: en el editor, elige la función `instalarResumenAutomatico` y pulsa Ejecutar. Desde ese momento, cada día a las 15:00 se crea solo el resumen diario si hay sesiones registradas.

Los documentos se guardan en Drive, en la carpeta `Refuerzapp/Resúmenes diarios` y `Refuerzapp/Informes trimestrales`.

## 3. En el móvil
1. Abre la dirección de GitHub Pages en Chrome → menú ⋮ → «Añadir a pantalla de inicio» (o «Instalar aplicación»).
2. Ajustes → Conexión con Google: pega la URL `/exec` y la clave → Probar → Guardar.
3. Ajustes → Datos para los informes: nombre y centro.
4. Ajustes → Grupos, Alumnado (se puede pegar la lista, un nombre por línea) y Horario del trimestre.
5. Revisa las fechas de los trimestres (vienen aproximadas para el curso 2026-2027).

## Uso diario
- **Hoy**: las cinco franjas con el grupo del horario. Se toca una franja y se registra la sesión.
- **Pendiente**: lo que se marca como «Pendiente» aparece arriba en la siguiente sesión de ese grupo, para marcarlo como conseguido, pendiente aún o descartado.
- **Informes**: resumen diario e informe trimestral en Google Docs.
- Cada trimestre, en Horario, «Copiar el horario del trimestre anterior» y ajustar lo que cambie.
- Si cambias `Code.gs`: Implementar → Gestionar implementaciones → editar → Versión: nueva. Así se mantiene la misma URL.
