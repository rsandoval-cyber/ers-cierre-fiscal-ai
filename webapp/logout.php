<?php
require_once __DIR__ . '/config/config.php';
require_once __DIR__ . '/includes/db.php';
require_once __DIR__ . '/includes/auth.php';
iniciarSesion();
logout();
header('Location: /index.php?sesion=expirada');
exit;
