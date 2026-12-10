-- ============================================================
-- AS-BUILT · TABLA CONSORCIO
-- Ejecutar UNA sola vez sobre la base de datos de producción.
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
-- ASOCIACIÓN CON TANQUEOS
-- ============================================================

ALTER TABLE tanqueos
    ADD COLUMN consorcio_id INT NULL;

CREATE INDEX ix_tanqueos_consorcio_id
    ON tanqueos (consorcio_id);

ALTER TABLE tanqueos
    ADD CONSTRAINT fk_tanqueos_consorcio
    FOREIGN KEY (consorcio_id)
    REFERENCES consorcio (id)
    ON DELETE SET NULL;

-- ============================================================
-- ASOCIACIÓN CON PREOPERACIONALES
-- ============================================================

ALTER TABLE inspecciones
    ADD COLUMN consorcio_id INT NULL;

CREATE INDEX ix_inspecciones_consorcio_id
    ON inspecciones (consorcio_id);

ALTER TABLE inspecciones
    ADD CONSTRAINT fk_inspecciones_consorcio
    FOREIGN KEY (consorcio_id)
    REFERENCES consorcio (id)
    ON DELETE SET NULL;
