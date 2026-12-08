<?php
require_once __DIR__ . '/db.php';
require_once __DIR__ . '/audit.php';

function iniciarSesion(): void {
    if (session_status() === PHP_SESSION_NONE) {
        session_name(SESSION_NAME);
        session_set_cookie_params([
            'lifetime' => SESSION_LIFETIME,
            'path'     => '/',
            'secure'   => true,
            'httponly' => true,
            'samesite' => 'Strict',
        ]);
        session_start();
    }
}

function login(string $email, string $password): bool {
    $usuario = queryOne(
        'SELECT id, nombre, email, password_hash, rol, activo FROM usuarios WHERE email = ?',
        [$email]
    );

    if (!$usuario || !$usuario['activo']) return false;
    if (!password_verify($password, $usuario['password_hash'])) return false;

    $_SESSION['user_id']    = $usuario['id'];
    $_SESSION['user_nombre'] = $usuario['nombre'];
    $_SESSION['user_email'] = $usuario['email'];
    $_SESSION['user_rol']   = $usuario['rol'];
    $_SESSION['login_time'] = time();

    execute('UPDATE usuarios SET ultimo_acceso = NOW() WHERE id = ?', [$usuario['id']]);
    auditLog('LOGIN', null, null, ['email' => $email]);

    return true;
}

function logout(): void {
    iniciarSesion();
    auditLog('LOGOUT', null, null, []);
    session_destroy();
    setcookie(SESSION_NAME, '', time() - 3600, '/');
}

function usuarioActual(): ?array {
    iniciarSesion();
    if (empty($_SESSION['user_id'])) return null;
    if (time() - ($_SESSION['login_time'] ?? 0) > SESSION_LIFETIME) {
        logout();
        return null;
    }
    return [
        'id'     => $_SESSION['user_id'],
        'nombre' => $_SESSION['user_nombre'],
        'email'  => $_SESSION['user_email'],
        'rol'    => $_SESSION['user_rol'],
    ];
}

function requireAuth(): array {
    $usuario = usuarioActual();
    if (!$usuario) {
        header('Location: /index.php?sesion=expirada');
        exit;
    }
    return $usuario;
}

function requireAdmin(): array {
    $usuario = requireAuth();
    if ($usuario['rol'] !== 'admin') {
        header('Location: /dashboard.php?error=sin_permiso');
        exit;
    }
    return $usuario;
}

function crearUsuario(string $nombre, string $email, string $password, string $rol = 'asistente'): int {
    $hash = password_hash($password, PASSWORD_BCRYPT, ['cost' => BCRYPT_COST]);
    return execute(
        'INSERT INTO usuarios (nombre, email, password_hash, rol) VALUES (?, ?, ?, ?)',
        [$nombre, $email, $hash, $rol]
    );
}
