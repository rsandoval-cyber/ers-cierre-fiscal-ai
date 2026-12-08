<?php
require_once __DIR__ . '/config/config.php';
require_once __DIR__ . '/includes/db.php';
require_once __DIR__ . '/includes/auth.php';
require_once __DIR__ . '/includes/audit.php';

iniciarSesion();
requireAdmin();

if ($_SERVER['REQUEST_METHOD'] === 'POST') {
    execute("DELETE FROM config WHERE clave IN ('google_refresh_token','google_access_token','google_token_expiry')");
    $usuario = usuarioActual();
    auditLog('DRIVE_DESCONECTADO', 0, 'Sistema', ['admin' => $usuario['nombre']]);
}
header('Location: /setup.php');
exit;
