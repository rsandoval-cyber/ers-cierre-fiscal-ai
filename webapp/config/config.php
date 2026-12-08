<?php
// ERS Cierre Fiscal AI - Configuracion principal
// IMPORTANTE: Este archivo se instala en el servidor. NO subir a git con datos reales.
// Copiar config.ejemplo.php a config.php y rellenar los valores.

define('APP_NAME', 'ERS Cierre Fiscal AI');
define('APP_VERSION', '1.0.0');
define('APP_URL', 'https://app.ersglobalconsulting.com');
define('APP_ENV', 'production'); // production | development

// Base de datos MySQL (cPanel)
define('DB_HOST', 'localhost');
define('DB_NAME', 'ersglo_cierre_fiscal');
define('DB_USER', 'ersglo_cierreai');   // usuario de BD en cPanel
define('DB_PASS', 'CAMBIAR_PASSWORD_BD');
define('DB_CHARSET', 'utf8mb4');

// Claude API (Anthropic)
define('CLAUDE_API_KEY', 'CAMBIAR_API_KEY_CLAUDE');
define('CLAUDE_MODEL', 'claude-sonnet-4-5');
define('CLAUDE_MAX_TOKENS', 4096);

// Google Drive API
define('GOOGLE_CLIENT_ID', 'CAMBIAR_CLIENT_ID');
define('GOOGLE_CLIENT_SECRET', 'CAMBIAR_CLIENT_SECRET');
define('GOOGLE_REDIRECT_URI', APP_URL . '/oauth_callback.php');
define('GOOGLE_SHARED_DRIVE_ID', '');  // ID de la unidad compartida principal (opcional)

// Sesion
define('SESSION_LIFETIME', 28800);  // 8 horas en segundos
define('SESSION_NAME', 'ers_cierre_session');

// Seguridad
define('BCRYPT_COST', 12);

// Zona horaria Colombia
date_default_timezone_set('America/Bogota');

// Mostrar errores solo en desarrollo
if (APP_ENV === 'development') {
    ini_set('display_errors', 1);
    error_reporting(E_ALL);
} else {
    ini_set('display_errors', 0);
    error_reporting(0);
}
