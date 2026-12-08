<?php $usuarioNav = usuarioActual(); $paginaActual = basename($_SERVER['PHP_SELF']); ?>
<nav class="sidebar">
    <div class="sidebar-logo">
        <div class="logo-mark">ERS</div>
        <div class="logo-text">
            <span class="logo-main">Cierre</span>
            <span class="logo-ai">Fiscal AI</span>
        </div>
    </div>

    <ul class="nav-menu">
        <li class="<?= $paginaActual === 'dashboard.php' ? 'activo' : '' ?>">
            <a href="/dashboard.php">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="3" width="7" height="7"/><rect x="14" y="3" width="7" height="7"/><rect x="14" y="14" width="7" height="7"/><rect x="3" y="14" width="7" height="7"/></svg>
                Dashboard
            </a>
        </li>
        <?php if ($usuarioNav && $usuarioNav['rol'] === 'admin'): ?>
        <li class="<?= in_array($paginaActual, ['log.php']) ? 'activo' : '' ?>">
            <a href="/log.php">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><line x1="16" y1="13" x2="8" y2="13"/><line x1="16" y1="17" x2="8" y2="17"/></svg>
                Auditoria
            </a>
        </li>
        <li class="<?= $paginaActual === 'setup.php' ? 'activo' : '' ?>">
            <a href="/setup.php">
                <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="3"/><path d="M19.07 4.93l-1.41 1.41M4.93 4.93l1.41 1.41M19.07 19.07l-1.41-1.41M4.93 19.07l1.41-1.41M12 2v2M12 20v2M2 12h2M20 12h2"/></svg>
                Configuracion
            </a>
        </li>
        <?php endif; ?>
    </ul>

    <div class="sidebar-footer">
        <?php if ($usuarioNav): ?>
        <div class="usuario-info">
            <div class="usuario-nombre"><?= htmlspecialchars($usuarioNav['nombre']) ?></div>
            <div class="usuario-rol"><?= ucfirst($usuarioNav['rol']) ?></div>
        </div>
        <a href="/logout.php" class="btn-logout" title="Cerrar sesion">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M9 21H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h4"/><polyline points="16 17 21 12 16 7"/><line x1="21" y1="12" x2="9" y2="12"/></svg>
        </a>
        <?php endif; ?>
    </div>
</nav>
