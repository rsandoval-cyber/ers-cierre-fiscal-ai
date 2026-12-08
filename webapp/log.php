<?php
require_once __DIR__ . '/config/config.php';
require_once __DIR__ . '/includes/db.php';
require_once __DIR__ . '/includes/auth.php';
require_once __DIR__ . '/includes/audit.php';

iniciarSesion();
requireAdmin();

$pagina   = max(1, (int) ($_GET['pag'] ?? 1));
$limite   = 50;
$offset   = ($pagina - 1) * $limite;
$cliente  = (int) ($_GET['cliente'] ?? 0);
$usuario  = (int) ($_GET['usuario'] ?? 0);

$where = '1=1';
$params = [];
if ($cliente) { $where .= ' AND al.cliente_id = ?'; $params[] = $cliente; }
if ($usuario) { $where .= ' AND al.usuario_id = ?'; $params[] = $usuario; }

$total = queryOne("SELECT COUNT(*) AS n FROM audit_log al WHERE $where", $params)['n'];
$logs  = query(
    "SELECT al.*, u.email AS email_usuario
     FROM audit_log al
     LEFT JOIN usuarios u ON u.id = al.usuario_id
     WHERE $where
     ORDER BY al.created_at DESC
     LIMIT $limite OFFSET $offset",
    $params
);

$clientes  = query('SELECT id, nombre FROM clientes WHERE activo = 1 ORDER BY nombre');
$usuarios  = query('SELECT id, nombre FROM usuarios WHERE activo = 1 ORDER BY nombre');
$totalPags = ceil($total / $limite);

$acciones = [
    'LOGIN' => 'Inicio de sesion',
    'LOGOUT' => 'Cierre de sesion',
    'VER_CLIENTE' => 'Ver cliente',
    'VER_REPORTE' => 'Ver reporte',
    'ANALISIS_INICIADO' => 'Analisis iniciado',
    'ANALISIS_COMPLETADO' => 'Analisis completado',
];
?>
<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Auditoria - ERS Cierre Fiscal AI</title>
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
            <h1>Registro de auditoria</h1>
            <p class="page-subtitle"><?= number_format($total) ?> eventos en total</p>
        </div>
    </div>

    <!-- Filtros -->
    <form method="GET" class="filtros-form card">
        <div class="filtros-row">
            <div class="form-group">
                <label>Cliente</label>
                <select name="cliente">
                    <option value="">Todos los clientes</option>
                    <?php foreach ($clientes as $c): ?>
                    <option value="<?= $c['id'] ?>" <?= $cliente == $c['id'] ? 'selected' : '' ?>>
                        <?= htmlspecialchars($c['nombre']) ?>
                    </option>
                    <?php endforeach; ?>
                </select>
            </div>
            <div class="form-group">
                <label>Usuario</label>
                <select name="usuario">
                    <option value="">Todos los usuarios</option>
                    <?php foreach ($usuarios as $u): ?>
                    <option value="<?= $u['id'] ?>" <?= $usuario == $u['id'] ? 'selected' : '' ?>>
                        <?= htmlspecialchars($u['nombre']) ?>
                    </option>
                    <?php endforeach; ?>
                </select>
            </div>
            <div class="form-group-btn">
                <button type="submit" class="btn btn-primary">Filtrar</button>
                <a href="/log.php" class="btn btn-outline">Limpiar</a>
            </div>
        </div>
    </form>

    <div class="card">
        <table class="tabla tabla-log">
            <thead>
                <tr>
                    <th>Fecha y hora</th>
                    <th>Usuario</th>
                    <th>Accion</th>
                    <th>Cliente</th>
                    <th>IP</th>
                    <th>Detalle</th>
                </tr>
            </thead>
            <tbody>
            <?php foreach ($logs as $log): ?>
            <tr>
                <td class="nowrap"><?= date('d/m/Y H:i:s', strtotime($log['created_at'])) ?></td>
                <td>
                    <div><?= htmlspecialchars($log['usuario_nombre'] ?? '-') ?></div>
                    <div class="text-muted text-xs"><?= htmlspecialchars($log['email_usuario'] ?? '') ?></div>
                </td>
                <td>
                    <span class="accion-badge accion-<?= strtolower($log['accion']) ?>">
                        <?= $acciones[$log['accion']] ?? htmlspecialchars($log['accion']) ?>
                    </span>
                </td>
                <td><?= htmlspecialchars($log['cliente_nombre'] ?? '-') ?></td>
                <td class="nowrap text-muted"><?= htmlspecialchars($log['ip'] ?? '') ?></td>
                <td>
                    <?php $det = json_decode($log['detalle'] ?? '{}', true); ?>
                    <?php if (!empty($det)): ?>
                    <button class="btn btn-xs" onclick="toggleDetalle(this)">Ver</button>
                    <pre class="detalle-json oculto"><?= htmlspecialchars(json_encode($det, JSON_PRETTY_PRINT | JSON_UNESCAPED_UNICODE)) ?></pre>
                    <?php endif; ?>
                </td>
            </tr>
            <?php endforeach; ?>
            <?php if (empty($logs)): ?>
            <tr><td colspan="6" class="text-center text-muted">Sin registros para los filtros seleccionados.</td></tr>
            <?php endif; ?>
            </tbody>
        </table>
    </div>

    <!-- Paginacion -->
    <?php if ($totalPags > 1): ?>
    <div class="paginacion">
        <?php for ($p = 1; $p <= $totalPags; $p++): ?>
        <a href="?pag=<?= $p ?>&cliente=<?= $cliente ?>&usuario=<?= $usuario ?>"
           class="btn btn-sm <?= $p == $pagina ? 'btn-primary' : 'btn-outline' ?>"><?= $p ?></a>
        <?php endfor; ?>
    </div>
    <?php endif; ?>
</main>

<script src="/assets/js/app.js"></script>
<script>
function toggleDetalle(btn) {
    const pre = btn.nextElementSibling;
    pre.classList.toggle('oculto');
    btn.textContent = pre.classList.contains('oculto') ? 'Ver' : 'Ocultar';
}
</script>
</body>
</html>
