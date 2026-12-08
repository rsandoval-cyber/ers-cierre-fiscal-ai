<?php
require_once __DIR__ . '/config/config.php';
require_once __DIR__ . '/includes/db.php';
require_once __DIR__ . '/includes/auth.php';
require_once __DIR__ . '/includes/drive.php';
require_once __DIR__ . '/includes/claude.php';
require_once __DIR__ . '/includes/audit.php';

iniciarSesion();
$usuario = requireAuth();

$clienteId = (int) ($_GET['id'] ?? 0);
$cliente = queryOne('SELECT * FROM clientes WHERE id = ? AND activo = 1', [$clienteId]);
if (!$cliente) { header('Location: /dashboard.php'); exit; }

// Listar archivos disponibles en Drive
$archivosDisponibles = driveListarArchivos($cliente['drive_folder_id']);

// Clasificar archivos
$porTipo = [];
foreach ($archivosDisponibles as $f) {
    $tipo = clasificarArchivo($f);
    $f['tipo_contable'] = $tipo;
    $porTipo[$tipo][] = $f;
}

// POST: ejecutar analisis
$error = '';
if ($_SERVER['REQUEST_METHOD'] === 'POST') {
    $seleccionados = $_POST['archivos'] ?? [];
    if (empty($seleccionados)) {
        $error = 'Selecciona al menos un archivo para analizar.';
    } else {
        // Crear registro de analisis
        $analisisId = execute(
            'INSERT INTO analisis (cliente_id, usuario_id, estado) VALUES (?, ?, ?)',
            [$clienteId, $usuario['id'], 'en_proceso']
        );

        auditLog('ANALISIS_INICIADO', $clienteId, $cliente['nombre'], [
            'analisis_id' => $analisisId,
            'archivos'    => $seleccionados,
        ]);

        // Descargar y leer archivos seleccionados
        $archivosParaAnalizar = [];
        foreach ($seleccionados as $fileId) {
            $fileMeta = null;
            foreach ($archivosDisponibles as $f) {
                if ($f['id'] === $fileId) { $fileMeta = $f; break; }
            }
            if (!$fileMeta) continue;

            $contenido = driveDescargarArchivo($fileId, $fileMeta['mimeType']);
            if ($contenido) {
                $archivosParaAnalizar[] = [
                    'nombre'   => $fileMeta['name'],
                    'tipo'     => $fileMeta['tipo_contable'] ?? clasificarArchivo($fileMeta),
                    'contenido' => $contenido,
                ];
            }
        }

        // Llamar a Claude
        analizarConClaude($analisisId, $clienteId, $cliente['nombre'], $archivosParaAnalizar);

        auditLog('ANALISIS_COMPLETADO', $clienteId, $cliente['nombre'], ['analisis_id' => $analisisId]);

        header("Location: /reporte.php?id={$analisisId}");
        exit;
    }
}
?>
<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Analizar - <?= htmlspecialchars($cliente['nombre']) ?></title>
<link rel="stylesheet" href="/assets/css/style.css">
</head>
<body>

<?php include __DIR__ . '/includes/nav.php'; ?>

<main class="main-content">
    <div class="page-header">
        <div>
            <h1><?= htmlspecialchars($cliente['nombre']) ?></h1>
            <p class="page-subtitle">Selecciona los archivos para el diagnostico de pre-cierre</p>
        </div>
        <a href="/cliente.php?id=<?= $clienteId ?>" class="btn btn-outline">Volver</a>
    </div>

    <?php if ($error): ?>
    <div class="alert alert-danger"><?= htmlspecialchars($error) ?></div>
    <?php endif; ?>

    <?php if (empty($archivosDisponibles)): ?>
    <div class="alert alert-warning">
        No se encontraron archivos en la carpeta de Drive de este cliente.
        Verifica que la carpeta este sincronizada y tenga documentos.
    </div>
    <?php else: ?>

    <form method="POST" id="formAnalizar">
        <div class="card">
            <div class="card-header">
                <h2>Archivos disponibles en Google Drive</h2>
                <div>
                    <button type="button" onclick="seleccionarTodo()" class="btn btn-sm btn-outline">Seleccionar todo</button>
                    <button type="button" onclick="seleccionarRecomendados()" class="btn btn-sm">Recomendados</button>
                </div>
            </div>

            <?php
            $etiquetas = [
                'balance'  => ['Balances de prueba', 'Requerido para el analisis', true],
                'renta'    => ['Declaraciones de renta', 'Recomendado', false],
                'iva'      => ['Declaraciones de IVA', 'Recomendado', false],
                'banco'    => ['Extractos bancarios', 'Opcional', false],
                'nomina'   => ['Nomina / PILA', 'Opcional', false],
                'otro'     => ['Otros documentos', 'Opcional', false],
            ];
            foreach ($etiquetas as $tipo => [$label, $nota, $recomendado]):
                if (empty($porTipo[$tipo])) continue;
            ?>
            <div class="archivo-grupo">
                <div class="archivo-grupo-header">
                    <h3><?= $label ?></h3>
                    <span class="badge <?= $recomendado ? 'badge-primary' : 'badge-gris' ?>"><?= $nota ?></span>
                </div>
                <?php foreach ($porTipo[$tipo] as $f): ?>
                <label class="archivo-item <?= $recomendado ? 'recomendado' : '' ?>">
                    <input type="checkbox" name="archivos[]" value="<?= htmlspecialchars($f['id']) ?>"
                           <?= $recomendado ? 'checked' : '' ?> class="checkbox-archivo" data-tipo="<?= $tipo ?>">
                    <div class="archivo-info">
                        <span class="archivo-nombre"><?= htmlspecialchars($f['name']) ?></span>
                        <span class="archivo-meta">
                            <?= date('d/m/Y', strtotime($f['modifiedTime'])) ?>
                            <?= isset($f['size']) ? ' - ' . round($f['size'] / 1024, 1) . ' KB' : '' ?>
                        </span>
                    </div>
                </label>
                <?php endforeach; ?>
            </div>
            <?php endforeach; ?>
        </div>

        <div class="form-actions">
            <div class="analisis-nota">
                El analisis puede tomar entre 30 y 90 segundos segun la cantidad de archivos.
                No cierres la ventana mientras procesa.
            </div>
            <button type="submit" class="btn btn-primary btn-lg" id="btnAnalizar">
                Generar diagnostico de pre-cierre
            </button>
        </div>
    </form>
    <?php endif; ?>
</main>

<script src="/assets/js/app.js"></script>
<script>
function seleccionarTodo() {
    document.querySelectorAll('.checkbox-archivo').forEach(c => c.checked = true);
}
function seleccionarRecomendados() {
    document.querySelectorAll('.checkbox-archivo').forEach(c => {
        c.checked = c.closest('.archivo-item').classList.contains('recomendado');
    });
}
document.getElementById('formAnalizar').addEventListener('submit', function() {
    const btn = document.getElementById('btnAnalizar');
    btn.disabled = true;
    btn.textContent = 'Analizando con IA... espera un momento';
    btn.classList.add('btn-cargando');
});
</script>
</body>
</html>
