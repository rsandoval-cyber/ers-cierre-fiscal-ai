<?php
require_once __DIR__ . '/config/config.php';
require_once __DIR__ . '/includes/db.php';
require_once __DIR__ . '/includes/auth.php';

iniciarSesion();

// Si ya esta autenticado, ir al dashboard
if (usuarioActual()) {
    header('Location: /dashboard.php');
    exit;
}

$error = '';
if ($_SERVER['REQUEST_METHOD'] === 'POST') {
    $email    = trim($_POST['email'] ?? '');
    $password = $_POST['password'] ?? '';
    if (login($email, $password)) {
        header('Location: /dashboard.php');
        exit;
    }
    $error = 'Correo o contrasena incorrectos.';
}

$sesionExpirada = isset($_GET['sesion']) && $_GET['sesion'] === 'expirada';
?>
<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>ERS Cierre Fiscal AI - Acceso</title>
<link rel="stylesheet" href="/assets/css/style.css">
</head>
<body class="login-page">

<div class="login-container">
    <div class="login-logo">
        <div class="logo-mark">ERS</div>
        <div class="logo-text">
            <span class="logo-main">Cierre Fiscal</span>
            <span class="logo-ai">AI</span>
        </div>
    </div>

    <p class="login-desc">Sistema de diagnostico contable y fiscal con inteligencia artificial</p>

    <?php if ($sesionExpirada): ?>
    <div class="alert alert-warning">Tu sesion expiro. Vuelve a iniciar sesion.</div>
    <?php endif; ?>

    <?php if ($error): ?>
    <div class="alert alert-danger"><?= htmlspecialchars($error) ?></div>
    <?php endif; ?>

    <form method="POST" class="login-form">
        <div class="form-group">
            <label for="email">Correo electronico</label>
            <input type="email" id="email" name="email" required autofocus
                   value="<?= htmlspecialchars($_POST['email'] ?? '') ?>">
        </div>
        <div class="form-group">
            <label for="password">Contrasena</label>
            <input type="password" id="password" name="password" required>
        </div>
        <button type="submit" class="btn btn-primary btn-block">Ingresar</button>
    </form>

    <p class="login-footer">ERS Global Consulting &copy; <?= date('Y') ?></p>
</div>

</body>
</html>
