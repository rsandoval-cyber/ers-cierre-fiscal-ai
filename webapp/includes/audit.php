<?php
require_once __DIR__ . '/db.php';

function auditLog(string $accion, ?int $clienteId, ?string $clienteNombre, array $detalle = []): void {
    $userId   = $_SESSION['user_id'] ?? null;
    $userName = $_SESSION['user_nombre'] ?? 'sistema';
    $ip       = $_SERVER['HTTP_X_FORWARDED_FOR'] ?? $_SERVER['REMOTE_ADDR'] ?? '';
    $ua       = $_SERVER['HTTP_USER_AGENT'] ?? '';

    try {
        execute(
            'INSERT INTO audit_log (usuario_id, usuario_nombre, cliente_id, cliente_nombre, accion, detalle, ip, user_agent)
             VALUES (?, ?, ?, ?, ?, ?, ?, ?)',
            [
                $userId,
                $userName,
                $clienteId,
                $clienteNombre,
                $accion,
                json_encode($detalle, JSON_UNESCAPED_UNICODE),
                substr($ip, 0, 45),
                substr($ua, 0, 255),
            ]
        );
    } catch (Exception $e) {
        // El log nunca debe romper el flujo principal
        error_log('AuditLog error: ' . $e->getMessage());
    }
}

function getLog(int $limit = 100, ?int $clienteId = null, ?int $usuarioId = null): array {
    $where = [];
    $params = [];

    if ($clienteId !== null) {
        $where[] = 'cliente_id = ?';
        $params[] = $clienteId;
    }
    if ($usuarioId !== null) {
        $where[] = 'usuario_id = ?';
        $params[] = $usuarioId;
    }

    $sql = 'SELECT * FROM audit_log';
    if ($where) $sql .= ' WHERE ' . implode(' AND ', $where);
    $sql .= ' ORDER BY created_at DESC LIMIT ?';
    $params[] = $limit;

    return query($sql, $params);
}
