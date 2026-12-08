<?php
/**
 * Script de configuracion inicial (uso unico).
 * Crea el primer usuario administrador.
 * ELIMINA ESTE ARCHIVO despues de crear el admin.
 */

define('SETUP_TOKEN', 'ers-setup-2024'); // Cambia esto antes de subir

require_once __DIR__ . '/config/config.php';
require_once __DIR__ . '/includes/db.php';
require_once __DIR__ . '/includes/auth.php';

// Proteger con token
if (($_GET['token'] ?? '') !== SETUP_TOKEN) {
    http_response_code(403);
    die('Acceso denegado. Pasa ?token=TU_TOKEN');
}

$msg = '';
$ok  = false;

if ($_SERVER['REQUEST_METHOD'] === 'POST') {
    $nombre   = trim($_POST['nombre']   ?? '');
    $email    = trim($_POST['email']    ?? '');
    $password = trim($_POST['password'] ?? '');

    if (!$nombre || !$email || !$password) {
        $msg = 'Todos los campos son obligatorios.';
    } elseif (strlen($password) < 8) {
        $msg = 'La contrasena debe tener al menos 8 caracteres.';
    } elseif (queryOne('SELECT id FROM usuarios WHERE email = ?', [$email])) {
        $msg = 'Ya existe un usuario con ese correo.';
    } else {
        crearUsuario($nombre, $email, $password, 'admin');
        $msg = "Usuario administrador creado: {$email}. ELIMINA este archivo ahora.";
        $ok  = true;
    }
}
?>
<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<title>Setup inicial - ERS Cierre Fiscal AI</title>
<style>
body { font-family: sans-serif; max-width: 400px; margin: 60px auto; padding: 20px; }
input { width:100%; padding:8px; margin:6px 0 14px; border:1px solid #ddd; border-radius:6px; }
button { background:#1a56db; color:#fff; padding:10px 20px; border:none; border-radius:6px; cursor:pointer; width:100%; }
.ok  { background:#d1fae5; color:#065f46; padding:12px; border-radius:6px; margin-bottom:14px; }
.err { background:#fee2e2; color:#991b1b; padding:12px; border-radius:6px; margin-bottom:14px; }
</style>
</head>
<body>
<h2>Crear administrador</h2>

<?php if ($msg): ?>
<div class="<?= $ok ? 'ok' : 'err' ?>"><?= htmlspecialchars($msg) ?></div>
<?php endif; ?>

<?php if (!$ok): ?>
<form method="POST">
    <label>Nombre completo</label>
    <input type="text" name="nombre" required value="<?= htmlspecialchars($_POST['nombre'] ?? '') ?>">
    <label>Correo electronico</label>
    <input type="email" name="email" required value="<?= htmlspecialchars($_POST['email'] ?? '') ?>">
    <label>Contrasena (min 8 caracteres)</label>
    <input type="password" name="password" required>
    <button type="submit">Crear administrador</button>
</form>
<?php endif; ?>
</body>
</html>
