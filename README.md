# Navaja & Corte — Página Web y Agenda de Citas

Sitio web de producción para **Navaja & Corte**, listo para publicarse en GitHub Pages y conectarse con **Google Calendar**, **Google Sheets** y **Gmail**.

## Estructura de archivos

- `index.html`: Página web completa (catálogo de servicios, barberos, disponibilidad en tiempo real, reservación de citas, panel de citas, galería, ubicación y políticas).
- `assets/`: Imágenes optimizadas fuera del HTML (`hero-barberia.jpg`, `corte-fade.jpg`, `barba-herramientas.jpg`).
- `google-apps-script/Code.gs`: Script para conectar tu agenda con Google Calendar, Google Sheets y notificaciones por correo de Gmail.

## Conectar Google Calendar y Gmail

1. Crea una hoja de cálculo en Google Sheets con una pestaña llamada **`Citas`**.
2. En el menú de la hoja, abre **Extensiones → Apps Script**.
3. Reemplaza el contenido con el código de `google-apps-script/Code.gs`.
4. Ajusta `OWNER_EMAIL` y, si cada barbero maneja su propio calendario, coloca sus IDs en `CALENDAR_IDS` (de lo contrario deja `'primary'`).
5. Haz clic en **Implementar → Nueva implementación → Aplicación web**:
   - **Ejecutar como:** Yo
   - **Quién tiene acceso:** Cualquier persona
6. Copia la URL `/exec` generada y pégala en `CONFIG.APPS_SCRIPT_URL` dentro de `index.html`.

## Datos configurables en `index.html`

Todo se edita directamente en el objeto `CONFIG` (y en `SERVICES` / `BARBERS`) al inicio del `<script>` de `index.html`:

- `shopName`: Nombre de la barbería
- `address`: Dirección
- `phoneDisplay` / `whatsappNumber`: Teléfono visible y número de WhatsApp (sin `+` ni espacios)
- `email`: Correo vinculado a Google Calendar
- `APPS_SCRIPT_URL`: URL del Web App de Google Apps Script

## Publicar en GitHub Pages

1. Sube `index.html` y la carpeta `assets/` a tu repositorio de GitHub.
2. Ve a **Settings → Pages → Build and deployment** y selecciona la rama `main` (carpeta `/root`).
3. Tu sitio quedará activo en `https://<tu-usuario>.github.io/<tu-repositorio>/`.
