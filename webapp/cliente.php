<?php
require_once __DIR__ . '/config/config.php';
require_once __DIR__ . '/includes/db.php';
require_once __DIR__ . '/includes/auth.php';
require_once __DIR__ . '/includes/drive.php';
require_once __DIR__ . '/includes/audit.php';

iniciarSesion();
$usuario = requireAuth();

$clienteId = (int) ($_GET['id'] ?? 0);
$cliente = queryOne('SELECT * FROM clientes WHERE id = ? AND activo = 1', [$clienteId]);
if (!$cliente) { header('Location: /dashboard.php'); exit; }

$analisis = query(
    'SELECT a.*, u.nombre AS analista FROM analisis a
     LEFT JOIN usuarios u ON u.id = a.usuario_id
     WHERE a.cliente_id = ?
     ORDER BY a.created_at DESC LIMIT 20',
    [$clienteId]
);

$archivos = driveIsConnected() ? driveListarArchivos($cliente['drive_folder_id']) : [];

auditLog('VER_CLIENTE', $clienteId, $cliente['nombre'], []);

$marcos = ['niif_pymes' => 'NIIF Pymes (Grupo 2)', 'niif_plenas' => 'NIIF Plenas (Grupo 1)', 'simplificado' => 'Simplificado (Grupo 3)'];
?>
<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title><?= htmlspecialchars($cliente['nombre']) ?> - ERS Cierre Fiscal AI</title>
<link rel="stylesheet" href="/assets/css/style.css">
</head>
<body>

<?php include __DIR__ . '/includes/nav.php'; ?>

<main class="main-content">
    <div class="page-header">
        <div>
            <h1>
                <span class="semaforo semaforo-<?= $cliente['semaforo'] ?>"></span>
                <?= htmlspecialchars($cliente['nombre']) ?>
            </h1>
            <p class="page-subtitle">NIT: <?= htmlspecialchars($cliente['nit'] ?? 'No registrado') ?> &nbsp;|&nbsp; <?= $marcos[$cliente['marco_normativo']] ?? $cliente['marco_normativo'] ?></p>
        </div>
        <div class="page-actions">
            <a href="/analizar.php?id=<?= $clienteId ?>" class="btn btn-primary">Generar diagnostico</a>
            <?php if ($usuario['rol'] === 'admin'): ?>
            <a href="/cliente_nuevo.php?id=<?= $clienteId ?>" class="btn btn-outline">Editar</a>
            <?php endif; ?>
            <a href="/dashboard.php" class="btn btn-outline">Volver</a>
        </div>
    </div>

    <div class="dos-columnas">
        <!-- Archivos en Drive -->
        <div class="card">
            <div class="card-header">
                <h2>Archivos en Google Drive</h2>
                <span class="badge"><?= count($archivos) ?> archivos</span>
            </div>
            <?php if (empty($archivos)): ?>
            <p class="text-muted text-center p-16">No se encontraron archivos o Drive no esta conectado.</p>
            <?php else: ?>
            <ul class="lista-archivos">
                <?php foreach ($archivos as $f):
                    $tipo = clasificarArchivo($f);
                    $iconos = ['balance'=>'B','renta'=>'R','iva'=>'I','banco'=>'BA','nomina'=>'N','otro'=>'O'];
                ?>
                <li class="archivo-row">
                    <span class="archivo-icon tipo-<?= $tipo ?>"><?= $iconos[$tipo] ?? 'O' ?></span>
                    <div class="archivo-data">
                        <span class="archivo-nombre-row"><?= htmlspecialchars($f['name']) ?></span>
                        <span class="archivo-fecha"><?= date('d/m/Y', strtotime($f['modifiedTime'])) ?></span>
                    </div>
                </li>
                <?php endforeach; ?>
            </ul>
            <?php endif; ?>
        </div>

        <!-- Historial de analisis -->
        <div class="card">
            <div class="card-header">
                <h2>Historial de diagnosticos</h2>
            </div>
            <?php if (empty($analisis)): ?>
            <p class="text-muted text-center p-16">Sin diagnosticos. <a href="/analizar.php?id=<?= $clienteId ?>">Genera el primero.</a></p>
            <?php else: ?>
            <ul class="lista-analisis">
                <?php foreach ($analisis as $a): ?>
                <li class="analisis-row">
                    <div class="analisis-info">
                        <span class="semaforo semaforo-<?= $a['semaforo'] ?? 'sin_analisis' ?>"></span>
                        <div>
                            <div class="analisis-fecha"><?= date('d/m/Y H:i', strtotime($a['created_at'])) ?></div>
                            <div class="analisis-meta">
                                <?= htmlspecialchars($a['analista'] ?? 'Sin datos') ?>
                                &nbsp;|&nbsp;
                                <?= $a['hallazgos_count'] ?? 0 ?> hallazgos
                                <?php if ($a['estado'] === 'error'): ?>
                                &nbsp;| <span class="text-rojo">Error</span>
                                <?php endif; ?>
                            </div>
                        </div>
                    </div>
                    <?php if ($a['estado'] === 'completado'): ?>
                    <a href="/reporte.php?id=<?= $a['id'] ?>" class="btn btn-sm">Ver reporte</a>
                    <?php else: ?>
                    <span class="badge badge-gris"><?= ucfirst($a['estado']) ?></span>
                    <?php endif; ?>
                </li>
                <?php endforeach; ?>
            </ul>
            <?php endif; ?>
        </div>
    </div>
</main>

<script src="/assets/js/app.js"></script>
</body>
</html>
