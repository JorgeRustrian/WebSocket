-- ============================================================
-- Proyecto Final: Real-time DB Notifications
-- Tabla: my_friends
-- ============================================================
-- Base de datos. creada en pgadmin 
CREATE DATABASE "proyectoFinal"
    WITH
    OWNER = postgres
    ENCODING = 'UTF8'
    LC_COLLATE = 'Spanish_Guatemala.utf8'
    LC_CTYPE = 'Spanish_Guatemala.utf8'
    LOCALE_PROVIDER = 'libc'
    TABLESPACE = pg_default
    CONNECTION LIMIT = -1
    IS_TEMPLATE = False;
-- 1. Crear la tabla
CREATE TABLE IF NOT EXISTS my_friends (
    id     SERIAL PRIMARY KEY,
    name   VARCHAR(100) NOT NULL,
    gender VARCHAR(20)  NOT NULL
);

-- 2. Datos de ejemplo
INSERT INTO my_friends (name, gender) VALUES
    ('Rigoberto', 'Masculino'),
    ('María',     'Femenino'),
    ('Carlos',    'Masculino'),
    ('Lucía',     'Femenino'),
    ('Andrés',    'Masculino');

-- ============================================================
-- 3. Función que emite el evento con pg_notify
--    Canal: 'table_changes'
--    Payload JSON: tabla, operación, columna, valor anterior, valor nuevo
-- ============================================================
CREATE OR REPLACE FUNCTION notify_table_change()
RETURNS TRIGGER AS $$
DECLARE
    payload JSON;
    old_name TEXT;
    new_name TEXT;
    old_gender TEXT;
    new_gender TEXT;
BEGIN
    -- Capturar valores según la operación
    IF TG_OP = 'DELETE' THEN
        old_name   := OLD.name;
        old_gender := OLD.gender;
        new_name   := NULL;
        new_gender := NULL;
    ELSIF TG_OP = 'INSERT' THEN
        old_name   := NULL;
        old_gender := NULL;
        new_name   := NEW.name;
        new_gender := NEW.gender;
    ELSE -- UPDATE
        old_name   := OLD.name;
        old_gender := OLD.gender;
        new_name   := NEW.name;
        new_gender := NEW.gender;
    END IF;

    payload := json_build_object(
        'table',     TG_TABLE_NAME,
        'operation', TG_OP,
        'id',        COALESCE(NEW.id, OLD.id),
        'changes', json_build_object(
            'name',   json_build_object('old', old_name,   'new', new_name),
            'gender', json_build_object('old', old_gender, 'new', new_gender)
        )
    );

    PERFORM pg_notify('table_changes', payload::TEXT);

    -- Retornar la fila correcta según la operación
    IF TG_OP = 'DELETE' THEN
        RETURN OLD;
    END IF;
    RETURN NEW;
END;
$$ LANGUAGE plpgsql;

-- ============================================================
-- 4. Trigger: dispara la función en INSERT, UPDATE y DELETE
-- ============================================================
DROP TRIGGER IF EXISTS trg_my_friends_changes ON my_friends;

CREATE TRIGGER trg_my_friends_changes
AFTER INSERT OR UPDATE OR DELETE
ON my_friends
FOR EACH ROW
EXECUTE FUNCTION notify_table_change();

-- ============================================================
-- Verificación rápida
-- ============================================================
SELECT * FROM my_friends;
