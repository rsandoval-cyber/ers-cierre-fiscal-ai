# Guia de instalacion - ERS Cierre Fiscal AI

## Requisitos del hosting

- cPanel con PHP 8.1 o superior
- MySQL 5.7 o superior (MariaDB 10.3+)
- Modulo cURL habilitado (curl_exec)
- Modulo OpenSSL habilitado

Verifica en cPanel > Software > PHP Selector o MultiPHP Manager.

---

## Paso 1: Crear el subdominio

1. En cPanel ve a **Dominios > Subdominios**
2. Subdomain: `app`
3. Domain: `ersglobalconsulting.com`
4. Document Root: `public_html/app` (cPanel lo sugiere automaticamente)
5. Haz clic en **Crear**

---

## Paso 2: Crear la base de datos

1. En cPanel ve a **Bases de datos MySQL**
2. Crea una base de datos: `ers_cierre_fiscal`
3. Crea un usuario: `ers_app`
4. Genera una contrasena fuerte y guardala
5. Agrega el usuario a la base de datos con **Todos los privilegios**

---

## Paso 3: Subir los archivos con FileZilla

1. Abre FileZilla y conectate con las credenciales de FTP de cPanel
2. En el panel derecho navega a `public_html/app/`
3. Desde tu computador arrastra el contenido de la carpeta `webapp/` a `public_html/app/`
4. NO subas los archivos `.env`, `config/api_keys.php` si existen

La estructura en el servidor debe quedar:
```
public_html/app/
  .htaccess
  index.php
  dashboard.php
  analizar.php
  cliente.php
  reporte.php
  log.php
  setup.php
  setup_admin.php
  oauth_callback.php
  logout.php
  cliente_nuevo.php
  assets/css/style.css
  assets/js/app.js
  config/config.php
  includes/db.php
  includes/auth.php
  includes/audit.php
  includes/drive.php
  includes/claude.php
  includes/nav.php
  database/schema.sql
```

---

## Paso 4: Configurar config.php

Edita `config/config.php` con los datos reales:

```php
define('DB_HOST', 'localhost');
define('DB_NAME', 'nombreusuariocpanel_ers_cierre_fiscal');
define('DB_USER', 'nombreusuariocpanel_ers_app');
define('DB_PASS', 'TU_CONTRASENA_MYSQL');

define('CLAUDE_API_KEY', 'sk-ant-api03-...');

define('GOOGLE_CLIENT_ID',     'TU_CLIENT_ID.apps.googleusercontent.com');
define('GOOGLE_CLIENT_SECRET', 'TU_CLIENT_SECRET');
define('GOOGLE_REDIRECT_URI',  'https://app.ersglobalconsulting.com/oauth_callback.php');
```

NOTA: En cPanel los nombres de BD y usuario llevan el prefijo del nombre de usuario de cPanel.
Por ejemplo si tu usuario de cPanel es `ersglobal` la BD seria `ersglobal_ers_cierre_fiscal`.

---

## Paso 5: Crear las tablas

1. En cPanel ve a **phpMyAdmin**
2. Selecciona la base de datos `ers_cierre_fiscal`
3. Haz clic en la pestana **SQL**
4. Copia y pega el contenido completo de `database/schema.sql`
5. Haz clic en **Ejecutar**

---

## Paso 6: Crear el primer usuario administrador

1. Abre en el navegador:
   `https://app.ersglobalconsulting.com/setup_admin.php?token=ers-setup-2024`
2. Llena el formulario con nombre, correo y contrasena
3. Haz clic en **Crear administrador**

IMPORTANTE: despues de crear el admin, elimina `setup_admin.php` del servidor.

---

## Paso 7: Configurar Google Drive

Para que la app lea las carpetas de las Unidades Compartidas de Google Workspace:

### A. Crear credenciales OAuth en Google Cloud Console

1. Ve a [console.cloud.google.com](https://console.cloud.google.com)
2. Crea un proyecto nuevo: "ERS Cierre Fiscal"
3. En el menu lateral: APIs y servicios > Habilitar APIs
4. Busca y habilita: **Google Drive API**
5. Ve a: APIs y servicios > Credenciales > Crear credenciales > ID de cliente OAuth
6. Tipo de aplicacion: **Aplicacion web**
7. Nombre: "ERS Cierre Fiscal AI"
8. URI de redireccionamiento autorizado: `https://app.ersglobalconsulting.com/oauth_callback.php`
9. Descarga el JSON y copia el Client ID y Client Secret a `config.php`

### B. Configurar la pantalla de consentimiento

1. En Google Cloud: APIs y servicios > Pantalla de consentimiento OAuth
2. Tipo de usuario: **Interno** (solo cuentas de tu organizacion)
3. Nombre de la app: "ERS Cierre Fiscal AI"
4. Correo de soporte: tu correo de ERS

### C. Autorizar desde la app

1. Inicia sesion en `https://app.ersglobalconsulting.com` con el admin
2. Ve a **Configuracion** (engranaje en el sidebar)
3. Haz clic en **Conectar con Google Drive**
4. Acepta los permisos con la cuenta de Google Workspace que tiene acceso a las Unidades Compartidas
5. Una vez conectado, haz clic en **Sincronizar clientes ahora**

---

## Paso 8: Verificar

1. Ve a `https://app.ersglobalconsulting.com`
2. Inicia sesion
3. Deberias ver el dashboard con los clientes sincronizados desde Drive
4. Haz clic en **Analizar** en un cliente y selecciona sus archivos
5. El diagnostico de pre-cierre debe generarse en 30-90 segundos

---

## Crear usuarios adicionales

Como administrador, ve a **Configuracion > Usuarios > + Agregar** e ingresa nombre, correo y contrasena de cada asistente.

---

## Soporte

Repositorio: https://github.com/rsandoval-cyber/ers-cierre-fiscal-ai
