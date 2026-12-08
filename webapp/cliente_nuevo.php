<?php
require_once __DIR__ . '/config/config.php';
require_once __DIR__ . '/includes/db.php';
require_once __DIR__ . '/includes/auth.php';
require_once __DIR__ . '/includes/audit.php';

iniciarSesion();
requireAdmin();

$clienteId = (int) ($_GET['id'] ?? 0);
$cliente   = $clienteId ? queryOne('SELECT * FROM clientes WHERE id = ?', [$clienteId]) : null;
$error     = '';

if ($_SERVER['REQUEST_METHOD'] === 'POST') {
    $nombre   = trim($_POST['nombre'] ?? '');
    $nit      = trim($_POST['nit'] ?? '');
    $folderId = trim($_POST['drive_folder_id'] ?? '');
    $marco    = $_POST['marco_normativo'] ?? 'niif_pymes';

    if (!$nombre || !$folderId) {
        $error = 'El nombre y la carpeta de Drive son obligatorios.';
    } else {
        if ($clienteId) {
            execute(
                'UPDATE clientes SET nombre=?, nit=?, drive_folder_id=?, marco_normativo=? WHERE id=?',
                [$nombre, $nit ?: null, $folderId, $marco, $clienteId]
            );
            auditLog('EDITAR_CLIENTE', $clienteId, $nombre, []);
        } else {
            $nuevo = execute(
                'INSERT INTO clientes (nombre, nit, drive_folder_id, drive_folder_path, marco_normativo) VALUES (?,?,?,?,?)',
                [$nombre, $nit ?: null, $folderId, $nombre, $marco]
            );
            auditLog('CREAR_CLIENTE', $nuevo, $nombre, []);
            $clienteId = $nuevo;
        }
        header("Location: /cliente.php?id={$clienteId}");
        exit;
    }
}

$marcos = ['niif_pymes' => 'NIIF Pymes (Grupo 2)', 'niif_plenas' => 'NIIF Plenas (Grupo 1)', 'simplificado' => 'Simplificado (Grupo 3)'];
?>
<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title><?= $cliente ? 'Editar' : 'Nuevo' ?> cliente - ERS Cierre Fiscal AI</title>
<link rel="stylesheet" href="/assets/css/style.css">
</head>
<body>

<?php
$usuarioNav = usuarioActual();
include __DIR__ . '/includes/nav.php';
?>

<main class="main-content">
    <div class="page-header">
        <div>
            <h1><?= $cliente ? 'Editar cliente' : 'Nuevo cliente' ?></h1>
        </div>
        <a href="/dashboard.php" class="btn btn-outline">Cancelar</a>
    </div>

    <?php if ($error): ?>
    <div class="alert alert-danger"><?= htmlspecialchars($error) ?></div>
    <?php endif; ?>

    <div class="card">
        <form method="POST" class="form-ficha">
            <div class="form-group">
                <label for="nombre">Razon social <span class="req">*</span></label>
                <input type="text" id="nombre" name="nombre" required
                       value="<?= htmlspecialchars($cliente['nombre'] ?? $_POST['nombre'] ?? '') ?>">
            </div>
            <div class="form-group">
                <label for="nit">NIT (sin digito de verificacion)</label>
                <input type="text" id="nit" name="nit" placeholder="900123456"
                       value="<?= htmlspecialchars($cliente['nit'] ?? $_POST['nit'] ?? '') ?>">
            </div>
            <div class="form-group">
                <label for="drive_folder_id">ID de carpeta en Google Drive <span class="req">*</span></label>
                <input type="text" id="drive_folder_id" name="drive_folder_id" required
                       placeholder="1AbCdEfGhIjKlMnOpQrStUv..."
                       value="<?= htmlspecialchars($cliente['drive_folder_id'] ?? $_POST['drive_folder_id'] ?? '') ?>">
                <small class="form-hint">Abre la carpeta del cliente en Google Drive. El ID esta en la URL: drive.google.com/drive/folders/<strong>ESTE_ES_EL_ID</strong></small>
            </div>
            <div class="form-group">
                <label for="marco_normativo">Marco normativo</label>
                <select id="marco_normativo" name="marco_normativo">
                    <?php foreach ($marcos as $val => $label): ?>
                    <option value="<?= $val ?>" <?= ($cliente['marco_normativo'] ?? 'niif_pymes') === $val ? 'selected' : '' ?>>
                        <?= $label ?>
                    </option>
                    <?php endforeach; ?>
                </select>
            </div>
            <div class="form-actions">
                <button type="submit" class="btn btn-primary"><?= $cliente ? 'Guardar cambios' : 'Crear cliente' ?></button>
            </div>
        </form>
    </div>
</main>

<script src="/assets/js/app.js"></script>
</body>
</html>
