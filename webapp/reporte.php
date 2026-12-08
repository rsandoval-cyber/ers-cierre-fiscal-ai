<?php
require_once __DIR__ . '/config/config.php';
require_once __DIR__ . '/includes/db.php';
require_once __DIR__ . '/includes/auth.php';
require_once __DIR__ . '/includes/audit.php';

iniciarSesion();
$usuario = requireAuth();

$analisisId = (int) ($_GET['id'] ?? 0);
$analisis = queryOne(
    'SELECT a.*, c.nombre AS cliente_nombre, c.nit, c.marco_normativo,
            u.nombre AS analista
     FROM analisis a
     LEFT JOIN clientes c ON c.id = a.cliente_id
     LEFT JOIN usuarios u ON u.id = a.usuario_id
     WHERE a.id = ?',
    [$analisisId]
);
if (!$analisis || $analisis['estado'] !== 'completado') {
    header('Location: /dashboard.php');
    exit;
}

$hallazgos = json_decode($analisis['hallazgos'] ?? '[]', true) ?: [];
$recs      = json_decode($analisis['recomendaciones'] ?? '{}', true) ?: [];

$recsGenerales = $recs['generales'] ?? [];
$advertencias  = $recs['advertencias'] ?? [];

auditLog('VER_REPORTE', $analisis['cliente_id'], $analisis['cliente_nombre'], ['analisis_id' => $analisisId]);

$prioridadClase = ['Alta' => 'prioridad-alta', 'Media' => 'prioridad-media', 'Baja' => 'prioridad-baja', 'Sin definir' => 'prioridad-nd'];
?>
<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Reporte - <?= htmlspecialchars($analisis['cliente_nombre']) ?></title>
<link rel="stylesheet" href="/assets/css/style.css">
</head>
<body>

<?php include __DIR__ . '/includes/nav.php'; ?>

<main class="main-content">

    <!-- Cabecera del reporte -->
    <div class="reporte-header semaforo-bg-<?= $analisis['semaforo'] ?>">
        <div>
            <h1><?= htmlspecialchars($analisis['cliente_nombre']) ?></h1>
            <p class="page-subtitle">NIT: <?= htmlspecialchars($analisis['nit'] ?? '-') ?> &nbsp;|&nbsp; <?= date('d/m/Y H:i', strtotime($analisis['created_at'])) ?> &nbsp;|&nbsp; <?= htmlspecialchars($analisis['analista'] ?? '-') ?></p>
        </div>
        <div class="reporte-semaforo-grande">
            <div class="semaforo-label semaforo-<?= $analisis['semaforo'] ?>">
                <?= strtoupper(str_replace('_', ' ', $analisis['semaforo'])) ?>
            </div>
            <div class="reporte-stats">
                <span><?= count($hallazgos) ?> hallazgos</span>
                <span><?= number_format($analisis['tokens_usados'] ?? 0) ?> tokens</span>
            </div>
        </div>
    </div>

    <!-- Resumen ejecutivo -->
    <div class="card">
        <div class="card-header"><h2>Resumen ejecutivo</h2></div>
        <p class="resumen-texto"><?= nl2br(htmlspecialchars($analisis['resumen_ejecutivo'] ?? '')) ?></p>
    </div>

    <!-- Hallazgos -->
    <?php if (!empty($hallazgos)): ?>
    <div class="card">
        <div class="card-header">
            <h2>Hallazgos</h2>
            <div class="filtros-hallazgos">
                <button class="filtro-btn activo" data-filtro="todos">Todos</button>
                <button class="filtro-btn" data-filtro="Alta">Alta</button>
                <button class="filtro-btn" data-filtro="Media">Media</button>
                <button class="filtro-btn" data-filtro="Baja">Baja</button>
            </div>
        </div>
        <div class="hallazgos-lista" id="hallazgosLista">
            <?php foreach ($hallazgos as $h): ?>
            <div class="hallazgo-item" data-prioridad="<?= htmlspecialchars($h['prioridad'] ?? '') ?>">
                <div class="hallazgo-cabecera">
                    <span class="hallazgo-id"><?= htmlspecialchars($h['id'] ?? '') ?></span>
                    <span class="badge <?= $prioridadClase[$h['prioridad'] ?? 'Sin definir'] ?? '' ?>"><?= htmlspecialchars($h['prioridad'] ?? 'Sin definir') ?></span>
                    <span class="hallazgo-area"><?= htmlspecialchars(ucfirst($h['area'] ?? '')) ?></span>
                    <?php if (!empty($h['cuenta'])): ?>
                    <span class="hallazgo-cuenta"><?= htmlspecialchars($h['cuenta']) ?></span>
                    <?php endif; ?>
                </div>
                <p class="hallazgo-desc"><?= htmlspecialchars($h['descripcion'] ?? '') ?></p>
                <?php if (!empty($h['valor'])): ?>
                <div class="hallazgo-valor">$ <?= number_format((float)$h['valor'], 0, ',', '.') ?></div>
                <?php endif; ?>
                <?php if (!empty($h['norma']) && $h['norma'] !== '[POR VERIFICAR]'): ?>
                <div class="hallazgo-norma"><strong>Norma:</strong> <?= htmlspecialchars($h['norma']) ?></div>
                <?php elseif (($h['norma'] ?? '') === '[POR VERIFICAR]'): ?>
                <div class="hallazgo-norma text-warning"><strong>Norma:</strong> Por verificar</div>
                <?php endif; ?>
                <?php if (!empty($h['recomendacion'])): ?>
                <div class="hallazgo-rec"><strong>Recomendacion:</strong> <?= htmlspecialchars($h['recomendacion']) ?></div>
                <?php endif; ?>
                <?php if (!empty($h['asiento_propuesto']) && $h['asiento_propuesto'] !== 'null'): ?>
                <div class="hallazgo-asiento"><strong>Asiento propuesto:</strong> <?= htmlspecialchars($h['asiento_propuesto']) ?></div>
                <?php endif; ?>
            </div>
            <?php endforeach; ?>
        </div>
    </div>
    <?php endif; ?>

    <!-- Recomendaciones generales -->
    <?php if (!empty($recsGenerales)): ?>
    <div class="card">
        <div class="card-header"><h2>Recomendaciones generales</h2></div>
        <ol class="lista-recs">
            <?php foreach ($recsGenerales as $r): ?>
            <li><?= htmlspecialchars($r) ?></li>
            <?php endforeach; ?>
        </ol>
    </div>
    <?php endif; ?>

    <!-- Advertencias -->
    <?php if (!empty($advertencias)): ?>
    <div class="card card-warning">
        <div class="card-header"><h2>Advertencias para el contador</h2></div>
        <ul class="lista-advertencias">
            <?php foreach ($advertencias as $adv): ?>
            <li><?= htmlspecialchars($adv) ?></li>
            <?php endforeach; ?>
        </ul>
    </div>
    <?php endif; ?>

    <div class="aviso-ia">
        Preparado con asistencia de inteligencia artificial. Requiere revision y aprobacion del Contador Publico.
    </div>

    <div class="page-actions mt-16">
        <a href="/cliente.php?id=<?= $analisis['cliente_id'] ?>" class="btn btn-outline">Volver al cliente</a>
        <button onclick="window.print()" class="btn btn-outline">Imprimir / PDF</button>
        <a href="/analizar.php?id=<?= $analisis['cliente_id'] ?>" class="btn btn-primary">Nuevo diagnostico</a>
    </div>

</main>

<script src="/assets/js/app.js"></script>
<script>
document.querySelectorAll('.filtro-btn').forEach(function(btn) {
    btn.addEventListener('click', function() {
        document.querySelectorAll('.filtro-btn').forEach(b => b.classList.remove('activo'));
        this.classList.add('activo');
        const filtro = this.dataset.filtro;
        document.querySelectorAll('.hallazgo-item').forEach(function(item) {
            if (filtro === 'todos' || item.dataset.prioridad === filtro) {
                item.style.display = '';
            } else {
                item.style.display = 'none';
            }
        });
    });
});
</script>
</body>
</html>
