-- ERS Cierre Fiscal AI - Esquema MySQL
-- Crear esta base de datos en cPanel antes de instalar

CREATE DATABASE IF NOT EXISTS ersglo_cierre_fiscal CHARACTER SET utf8mb4 COLLATE utf8mb4_unicode_ci;
USE ersglo_cierre_fiscal;

-- Usuarios del sistema
CREATE TABLE usuarios (
    id INT AUTO_INCREMENT PRIMARY KEY,
    nombre VARCHAR(100) NOT NULL,
    email VARCHAR(150) NOT NULL UNIQUE,
    password_hash VARCHAR(255) NOT NULL,
    rol ENUM('admin', 'asistente') NOT NULL DEFAULT 'asistente',
    activo TINYINT(1) NOT NULL DEFAULT 1,
    ultimo_acceso TIMESTAMP NULL,
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
);

-- Clientes (se sincronizan desde Google Drive)
CREATE TABLE clientes (
    id INT AUTO_INCREMENT PRIMARY KEY,
    nombre VARCHAR(200) NOT NULL,
    nit VARCHAR(20),
    drive_folder_id VARCHAR(200) NOT NULL UNIQUE,
    drive_folder_path VARCHAR(500),
    marco_normativo ENUM('niif_pymes', 'niif_plenas', 'simplificado') DEFAULT 'niif_pymes',
    semaforo ENUM('verde', 'amarillo', 'rojo', 'sin_analisis') DEFAULT 'sin_analisis',
    ultimo_analisis TIMESTAMP NULL,
    activo TINYINT(1) DEFAULT 1,
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP
);

-- Analisis realizados
CREATE TABLE analisis (
    id INT AUTO_INCREMENT PRIMARY KEY,
    cliente_id INT NOT NULL,
    usuario_id INT NOT NULL,
    archivos_procesados JSON,
    estado ENUM('en_proceso', 'completado', 'error') NOT NULL DEFAULT 'en_proceso',
    resumen_ejecutivo TEXT,
    hallazgos JSON,
    recomendaciones JSON,
    semaforo ENUM('verde', 'amarillo', 'rojo') DEFAULT 'amarillo',
    hallazgos_count INT DEFAULT 0,
    tokens_usados INT DEFAULT 0,
    error_mensaje TEXT,
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    completed_at TIMESTAMP NULL,
    FOREIGN KEY (cliente_id) REFERENCES clientes(id),
    FOREIGN KEY (usuario_id) REFERENCES usuarios(id)
);

-- Log de auditoria (inmutable: solo INSERT, nunca UPDATE ni DELETE)
CREATE TABLE audit_log (
    id INT AUTO_INCREMENT PRIMARY KEY,
    usuario_id INT,
    usuario_nombre VARCHAR(100),
    cliente_id INT,
    cliente_nombre VARCHAR(200),
    accion VARCHAR(100) NOT NULL,
    detalle JSON,
    ip VARCHAR(45),
    user_agent VARCHAR(255),
    created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP,
    FOREIGN KEY (usuario_id) REFERENCES usuarios(id) ON DELETE SET NULL,
    FOREIGN KEY (cliente_id) REFERENCES clientes(id) ON DELETE SET NULL
);

-- Configuracion del sistema (tokens Google, etc.)
CREATE TABLE config (
    clave VARCHAR(100) PRIMARY KEY,
    valor TEXT,
    updated_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP ON UPDATE CURRENT_TIMESTAMP
);

-- Indices para rendimiento
CREATE INDEX idx_analisis_cliente ON analisis(cliente_id);
CREATE INDEX idx_analisis_estado ON analisis(estado);
CREATE INDEX idx_audit_usuario ON audit_log(usuario_id);
CREATE INDEX idx_audit_cliente ON audit_log(cliente_id);
CREATE INDEX idx_audit_fecha ON audit_log(created_at);
