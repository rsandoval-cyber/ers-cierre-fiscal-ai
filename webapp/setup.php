<?php
require_once __DIR__ . '/config/config.php';
require_once __DIR__ . '/includes/db.php';
require_once __DIR__ . '/includes/auth.php';
require_once __DIR__ . '/includes/drive.php';
require_once __DIR__ . '/includes/audit.php';

iniciarSesion();
requireAdmin();

$driveConectado = driveIsConnected();
$authUrl        = driveGetAuthUrl();
$msg            = '';

if (isset($_GET['synced'])) $msg = 'Drive sincronizado correctamente.';
if (isset($_GET['error']))  $msg = 'Error al conectar con Google Drive. Verifica las credenciales en config.php.';
?>
<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>Configuracion - ERS Cierre Fiscal AI</title>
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
            <h1>Configuracion</h1>
            <p class="page-subtitle">Conexion con Google Drive y parametros del sistema</p>
        </div>
    </div>

    <?php if ($msg): ?>
    <div class="alert alert-success"><?= htmlspecialchars($msg) ?></div>
    <?php endif; ?>

    <!-- Estado Google Drive -->
    <div class="card">
        <div class="card-header">
            <h2>Google Drive</h2>
            <span class="badge <?= $driveConectado ? 'badge-verde' : 'badge-rojo' ?>">
                <?= $driveConectado ? 'Conectado' : 'No conectado' ?>
            </span>
        </div>

        <?php if ($driveConectado): ?>
        <div class="setup-ok">
            <p>Google Drive esta conectado. Las carpetas de clientes se leen directamente desde las Unidades Compartidas.</p>
            <div class="setup-acciones">
                <a href="/dashboard.php?sync=1" class="btn btn-primary">Sincronizar clientes ahora</a>
                <form method="POST" action="/setup_desconectar.php" style="display:inline;">
                    <button type="submit" class="btn btn-outline btn-danger" onclick="return confirm('Desconectar eliminara el token de Google Drive. Deberás reconectar para que la app funcione.')">
                        Desconectar Drive
                    </button>
                </form>
            </div>
        </div>
        <?php else: ?>
        <div class="setup-pasos">
            <h3>Pasos para conectar Google Drive</h3>
            <ol>
                <li>
                    <strong>Configura las credenciales OAuth</strong> en <code>webapp/config/config.php</code>:
                    <pre>define('GOOGLE_CLIENT_ID',     'tu-client-id.apps.googleusercontent.com');
define('GOOGLE_CLIENT_SECRET', 'tu-client-secret');
define('GOOGLE_REDIRECT_URI',  'https://app.ersglobalconsulting.com/oauth_callback.php');</pre>
                    <p>Obten estas credenciales en <strong>Google Cloud Console</strong> creando un proyecto con la Drive API habilitada y una credencial OAuth 2.0 de tipo "Aplicacion web".</p>
                </li>
                <li>
                    <strong>Autoriza el acceso</strong> haciendo clic en el boton:
                    <br><br>
                    <a href="<?= htmlspecialchars($authUrl) ?>" class="btn btn-primary">Conectar con Google Drive</a>
                </li>
            </ol>

            <div class="alert alert-warning mt-16">
                El administrador autoriza una vez. Todos los usuarios de la app usan ese mismo acceso
                para leer las Unidades Compartidas.
            </div>
        </div>
        <?php endif; ?>
    </div>

    <!-- Usuarios -->
    <?php $usuariosLista = query('SELECT id, nombre, email, rol, activo, ultimo_acceso FROM usuarios ORDER BY nombre'); ?>
    <div class="card">
        <div class="card-header">
            <h2>Usuarios</h2>
            <a href="/usuario_nuevo.php" class="btn btn-sm btn-primary">+ Agregar</a>
        </div>
        <table class="tabla">
            <thead>
                <tr><th>Nombre</th><th>Correo</th><th>Rol</th><th>Ultimo acceso</th><th>Estado</th></tr>
            </thead>
            <tbody>
            <?php foreach ($usuariosLista as $u): ?>
            <tr>
                <td><?= htmlspecialchars($u['nombre']) ?></td>
                <td><?= htmlspecialchars($u['email']) ?></td>
                <td><span class="badge"><?= ucfirst($u['rol']) ?></span></td>
                <td><?= $u['ultimo_acceso'] ? date('d/m/Y H:i', strtotime($u['ultimo_acceso'])) : '<em>Nunca</em>' ?></td>
                <td><span class="badge <?= $u['activo'] ? 'badge-verde' : 'badge-gris' ?>"><?= $u['activo'] ? 'Activo' : 'Inactivo' ?></span></td>
            </tr>
            <?php endforeach; ?>
            </tbody>
        </table>
    </div>

    <!-- API Key Claude -->
    <div class="card">
        <div class="card-header"><h2>API de Claude (Anthropic)</h2></div>
        <p>
            Modelo configurado: <strong><?= CLAUDE_MODEL ?></strong><br>
            Max tokens por solicitud: <strong><?= CLAUDE_MAX_TOKENS ?></strong>
        </p>
        <p class="text-muted">La clave de API se configura en <code>webapp/config/config.php</code> (variable CLAUDE_API_KEY). No se muestra aqui por seguridad.</p>
    </div>
</main>

<script src="/assets/js/app.js"></script>
</body>
</html>
