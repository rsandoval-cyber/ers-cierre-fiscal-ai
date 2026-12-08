<?php
require_once __DIR__ . '/config/config.php';
require_once __DIR__ . '/includes/db.php';
require_once __DIR__ . '/includes/auth.php';
require_once __DIR__ . '/includes/drive.php';
require_once __DIR__ . '/includes/audit.php';

iniciarSesion();
requireAdmin();

$code = $_GET['code'] ?? '';
if (!$code) {
    header('Location: /setup.php?error=no_code');
    exit;
}

$ok = driveExchangeCode($code);

if ($ok) {
    $usuario = usuarioActual();
    auditLog('DRIVE_CONECTADO', 0, 'Sistema', ['admin' => $usuario['nombre']]);
    header('Location: /setup.php?synced=1');
} else {
    header('Location: /setup.php?error=exchange_failed');
}
exit;
