<?php
require_once __DIR__ . '/config/config.php';
require_once __DIR__ . '/includes/db.php';
require_once __DIR__ . '/includes/auth.php';
require_once __DIR__ . '/includes/drive.php';

iniciarSesion();
$usuario = requireAuth();

// Sincronizar clientes desde Drive si se solicita
if (isset($_GET['sync'])) {
    $carpetas = driveListarCarpetasCliente();
    foreach ($carpetas as $c) {
        $existe = queryOne('SELECT id FROM clientes WHERE drive_folder_id = ?', [$c['id']]);
        if (!$existe) {
            execute(
                'INSERT INTO clientes (nombre, drive_folder_id, drive_folder_path) VALUES (?, ?, ?)',
                [$c['name'], $c['id'], $c['name']]
            );
        }
    }
    header('Location: /dashboard.php?synced=1');
    exit;
}

$clientes = query('SELECT * FROM clientes WHERE activo = 1 ORDER BY nombre');

// Estadisticas
$total    = count($clientes);
$rojos    = count(array_filter($clientes, fn($c) => $c['semaforo'] === 'rojo'));
$amarillos = count(array_filter($clientes, fn($c) => $c['semaforo'] === 'amarillo'));
$verdes   = count(array_filter($clientes, fn($c) => $c['semaforo'] === 'verde'));
$sinAnalisis = count(array_filter($clientes, fn($c) => $c['semaforo'] === 'sin_analisis'));

$driveConectado = driveIsConnected();
?>
<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Dashboard - ERS Cierre Fiscal AI</title>
<link rel="stylesheet" href="/assets/css/style.css">
</head>
<body>

<?php include __DIR__ . '/includes/nav.php'; ?>

<main class="main-content">
    <div class="page-header">
        <div>
            <h1>Dashboard de clientes</h1>
            <p class="page-subtitle">Estado de pre-cierre contable y fiscal</p>
        </div>
        <div class="page-actions">
            <?php if ($driveConectado): ?>
            <a href="?sync=1" class="btn btn-outline">Sincronizar Drive</a>
            <?php else: ?>
            <a href="/setup.php" class="btn btn-warning">Conectar Google Drive</a>
            <?php endif; ?>
            <?php if ($usuario['rol'] === 'admin'): ?>
            <a href="/cliente_nuevo.php" class="btn btn-primary">+ Cliente</a>
            <?php endif; ?>
        </div>
    </div>

    <?php if (!$driveConectado): ?>
    <div class="alert alert-warning">
        Google Drive no esta conectado. <a href="/setup.php">Conecta tu cuenta</a> para sincronizar las carpetas de clientes.
    </div>
    <?php endif; ?>

    <!-- Resumen -->
    <div class="stats-row">
        <div class="stat-card">
            <div class="stat-number"><?= $total ?></div>
            <div class="stat-label">Clientes totales</div>
        </div>
        <div class="stat-card stat-rojo">
            <div class="stat-number"><?= $rojos ?></div>
            <div class="stat-label">Criticos</div>
        </div>
        <div class="stat-card stat-amarillo">
            <div class="stat-number"><?= $amarillos ?></div>
            <div class="stat-label">Con alertas</div>
        </div>
        <div class="stat-card stat-verde">
            <div class="stat-number"><?= $verdes ?></div>
            <div class="stat-label">Al dia</div>
        </div>
        <div class="stat-card stat-gris">
            <div class="stat-number"><?= $sinAnalisis ?></div>
            <div class="stat-label">Sin analisis</div>
        </div>
    </div>

    <!-- Tabla de clientes -->
    <div class="card">
        <div class="card-header">
            <h2>Clientes</h2>
            <input type="text" id="buscar" placeholder="Buscar cliente..." class="input-buscar">
        </div>
        <table class="tabla" id="tablaClientes">
            <thead>
                <tr>
                    <th>Estado</th>
                    <th>Cliente</th>
                    <th>NIT</th>
                    <th>Marco</th>
                    <th>Ultimo analisis</th>
                    <th>Acciones</th>
                </tr>
            </thead>
            <tbody>
            <?php foreach ($clientes as $c): ?>
            <tr class="fila-cliente" data-nombre="<?= htmlspecialchars(strtolower($c['nombre'])) ?>">
                <td>
                    <span class="semaforo semaforo-<?= $c['semaforo'] ?>"
                          title="<?= htmlspecialchars(ucfirst(str_replace('_', ' ', $c['semaforo']))) ?>">
                    </span>
                </td>
                <td><strong><?= htmlspecialchars($c['nombre']) ?></strong></td>
                <td><?= htmlspecialchars($c['nit'] ?? '-') ?></td>
                <td>
                    <?php $marcos = ['niif_pymes'=>'NIIF Pymes','niif_plenas'=>'NIIF Plenas','simplificado'=>'Simplificado']; ?>
                    <span class="badge"><?= $marcos[$c['marco_normativo']] ?? $c['marco_normativo'] ?></span>
                </td>
                <td>
                    <?= $c['ultimo_analisis']
                        ? date('d/m/Y H:i', strtotime($c['ultimo_analisis']))
                        : '<em>Nunca</em>' ?>
                </td>
                <td class="acciones">
                    <a href="/cliente.php?id=<?= $c['id'] ?>" class="btn btn-sm">Ver</a>
                    <a href="/analizar.php?id=<?= $c['id'] ?>" class="btn btn-sm btn-primary">Analizar</a>
                </td>
            </tr>
            <?php endforeach; ?>
            <?php if (empty($clientes)): ?>
            <tr><td colspan="6" class="text-center">
                Sin clientes. <?= $driveConectado ? '<a href="?sync=1">Sincroniza Google Drive</a>' : 'Conecta Google Drive para comenzar.' ?>
            </td></tr>
            <?php endif; ?>
            </tbody>
        </table>
    </div>
</main>

<script src="/assets/js/app.js"></script>
<script>
document.getElementById('buscar').addEventListener('input', function() {
    const q = this.value.toLowerCase();
    document.querySelectorAll('.fila-cliente').forEach(function(fila) {
        fila.style.display = fila.dataset.nombre.includes(q) ? '' : 'none';
    });
});
</script>
</body>
</html>
