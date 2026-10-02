-- Crear la base de datos con:
-- sqlite3 familias_afectadas.db < database.sql

PRAGMA foreign_keys = ON;

CREATE TABLE IF NOT EXISTS familias_afectadas (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    numero_identificacion TEXT NOT NULL UNIQUE,
    nombre_completo TEXT NOT NULL,
    numero_telefono TEXT NOT NULL,
    direccion_vivienda TEXT NOT NULL,
    estado_bien TEXT NOT NULL
        CHECK (estado_bien IN ('destruido', 'no_habitable', 'averiado')),
    ubicacion_vivienda TEXT NOT NULL
        CHECK (ubicacion_vivienda IN ('urbana', 'rural')),
    tipo_ayuda TEXT NOT NULL
        CHECK (tipo_ayuda IN ('vivienda_nueva', 'materiales_construccion', 'otra_ayuda', 'no_necesita')),
    ayuda_entregada INTEGER NOT NULL DEFAULT 0
        CHECK (ayuda_entregada IN (0, 1)),
    ayuda_entregada_en TEXT,
    imagen_path TEXT,
    latitud REAL,
    longitud REAL,
    creado_en TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
    CHECK (
        (latitud IS NULL AND longitud IS NULL)
        OR (latitud BETWEEN -90 AND 90 AND longitud BETWEEN -180 AND 180)
    )
);