-- ============================================================
-- AS-BUILT · CONSORCIO
-- Script seguro para ejecutar varias veces.
-- Solo agrega lo que todavía no existe.
-- ============================================================

SET @dbname = DATABASE();

-- ============================================================
-- 1. TABLA CONSORCIO
-- ============================================================

CREATE TABLE IF NOT EXISTS consorcio (
    id INT NOT NULL AUTO_INCREMENT,
    nombre VARCHAR(200) NOT NULL,
    nit VARCHAR(50) NULL,
    direccion VARCHAR(255) NULL,
    ciudad VARCHAR(120) NULL,
    telefono VARCHAR(50) NULL,
    email VARCHAR(150) NULL,
    logo_path VARCHAR(500) NULL,
    logo_nombre VARCHAR(255) NULL,
    activo TINYINT(1) NOT NULL DEFAULT 1,
    created_at DATETIME NULL,
    updated_at DATETIME NULL,
    PRIMARY KEY (id),
    UNIQUE KEY uq_consorcio_nombre (nombre)
);

-- ============================================================
-- 2. COLUMNA tanqueos.consorcio_id
-- ============================================================

SET @sql = (
    SELECT IF(
        (
            SELECT COUNT(*)
            FROM information_schema.COLUMNS
            WHERE TABLE_SCHEMA = @dbname
              AND TABLE_NAME = 'tanqueos'
              AND COLUMN_NAME = 'consorcio_id'
        ) = 0,
        'ALTER TABLE tanqueos ADD COLUMN consorcio_id INT NULL',
        'SELECT ''tanqueos.consorcio_id ya existe'' AS mensaje'
    )
);

PREPARE stmt FROM @sql;
EXECUTE stmt;
DEALLOCATE PREPARE stmt;

-- ============================================================
-- 3. ÍNDICE tanqueos.consorcio_id
-- ============================================================

SET @sql = (
    SELECT IF(
        (
            SELECT COUNT(*)
            FROM information_schema.STATISTICS
            WHERE TABLE_SCHEMA = @dbname
              AND TABLE_NAME = 'tanqueos'
              AND INDEX_NAME = 'ix_tanqueos_consorcio_id'
        ) = 0,
        'CREATE INDEX ix_tanqueos_consorcio_id ON tanqueos (consorcio_id)',
        'SELECT ''índice ix_tanqueos_consorcio_id ya existe'' AS mensaje'
    )
);

PREPARE stmt FROM @sql;
EXECUTE stmt;
DEALLOCATE PREPARE stmt;

-- ============================================================
-- 4. LLAVE FORÁNEA tanqueos.consorcio_id
-- ============================================================

SET @sql = (
    SELECT IF(
        (
            SELECT COUNT(*)
            FROM information_schema.TABLE_CONSTRAINTS
            WHERE CONSTRAINT_SCHEMA = @dbname
              AND TABLE_NAME = 'tanqueos'
              AND CONSTRAINT_NAME = 'fk_tanqueos_consorcio'
              AND CONSTRAINT_TYPE = 'FOREIGN KEY'
        ) = 0,
        'ALTER TABLE tanqueos ADD CONSTRAINT fk_tanqueos_consorcio FOREIGN KEY (consorcio_id) REFERENCES consorcio (id) ON DELETE SET NULL',
        'SELECT ''llave fk_tanqueos_consorcio ya existe'' AS mensaje'
    )
);

PREPARE stmt FROM @sql;
EXECUTE stmt;
DEALLOCATE PREPARE stmt;

-- ============================================================
-- 5. COLUMNA inspecciones.consorcio_id
-- ============================================================

SET @sql = (
    SELECT IF(
        (
            SELECT COUNT(*)
            FROM information_schema.COLUMNS
            WHERE TABLE_SCHEMA = @dbname
              AND TABLE_NAME = 'inspecciones'
              AND COLUMN_NAME = 'consorcio_id'
        ) = 0,
        'ALTER TABLE inspecciones ADD COLUMN consorcio_id INT NULL',
        'SELECT ''inspecciones.consorcio_id ya existe'' AS mensaje'
    )
);

PREPARE stmt FROM @sql;
EXECUTE stmt;
DEALLOCATE PREPARE stmt;

-- ============================================================
-- 6. ÍNDICE inspecciones.consorcio_id
-- ============================================================

SET @sql = (
    SELECT IF(
        (
            SELECT COUNT(*)
            FROM information_schema.STATISTICS
            WHERE TABLE_SCHEMA = @dbname
              AND TABLE_NAME = 'inspecciones'
              AND INDEX_NAME = 'ix_inspecciones_consorcio_id'
        ) = 0,
        'CREATE INDEX ix_inspecciones_consorcio_id ON inspecciones (consorcio_id)',
        'SELECT ''índice ix_inspecciones_consorcio_id ya existe'' AS mensaje'
    )
);

PREPARE stmt FROM @sql;
EXECUTE stmt;
DEALLOCATE PREPARE stmt;

-- ============================================================
-- 7. LLAVE FORÁNEA inspecciones.consorcio_id
-- ============================================================

SET @sql = (
    SELECT IF(
        (
            SELECT COUNT(*)
            FROM information_schema.TABLE_CONSTRAINTS
            WHERE CONSTRAINT_SCHEMA = @dbname
              AND TABLE_NAME = 'inspecciones'
              AND CONSTRAINT_NAME = 'fk_inspecciones_consorcio'
              AND CONSTRAINT_TYPE = 'FOREIGN KEY'
        ) = 0,
        'ALTER TABLE inspecciones ADD CONSTRAINT fk_inspecciones_consorcio FOREIGN KEY (consorcio_id) REFERENCES consorcio (id) ON DELETE SET NULL',
        'SELECT ''llave fk_inspecciones_consorcio ya existe'' AS mensaje'
    )
);

PREPARE stmt FROM @sql;
EXECUTE stmt;
DEALLOCATE PREPARE stmt;

-- ============================================================
-- FIN
-- ============================================================
