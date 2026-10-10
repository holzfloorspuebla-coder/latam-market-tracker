-- ============================================================
-- LATAM MARKET TRACKER — Datos semilla
-- Ejecutar DESPUÉS de 01_schema.sql
-- ============================================================

-- ── Países de la región Latam ─────────────────────────────────────────────
INSERT INTO countries (code, name, region, is_island) VALUES
  ('MEX', 'México',              'north_america',   false),
  ('GTM', 'Guatemala',           'central_america', false),
  ('BLZ', 'Belice',              'central_america', false),
  ('HND', 'Honduras',            'central_america', false),
  ('SLV', 'El Salvador',         'central_america', false),
  ('NIC', 'Nicaragua',           'central_america', false),
  ('CRI', 'Costa Rica',          'central_america', false),
  ('PAN', 'Panamá',              'central_america', false),
  ('CUB', 'Cuba',                'caribbean',       true),
  ('JAM', 'Jamaica',             'caribbean',       true),
  ('HTI', 'Haití',               'caribbean',       true),
  ('DOM', 'República Dominicana','caribbean',       true),
  ('PRI', 'Puerto Rico',         'caribbean',       true),
  ('TTO', 'Trinidad y Tobago',   'caribbean',       true),
  ('BRB', 'Barbados',            'caribbean',       true),
  ('GUY', 'Guyana',              'south_america',   false),
  ('SUR', 'Surinam',             'south_america',   false),
  ('COL', 'Colombia',            'south_america',   false),
  ('VEN', 'Venezuela',           'south_america',   false),
  ('ECU', 'Ecuador',             'south_america',   false),
  ('PER', 'Perú',                'south_america',   false),
  ('BOL', 'Bolivia',             'south_america',   false),
  ('BRA', 'Brasil',              'south_america',   false),
  ('PRY', 'Paraguay',            'south_america',   false),
  ('URY', 'Uruguay',             'south_america',   false),
  ('ARG', 'Argentina',           'south_america',   false),
  ('CHL', 'Chile',               'south_america',   false)
ON CONFLICT (code) DO NOTHING;

-- ── Usuario admin por defecto ─────────────────────────────────────────────
-- Contraseña: Admin1234! (bcrypt, 12 rounds)
-- CAMBIA ESTO INMEDIATAMENTE después del primer login.
INSERT INTO users (username, password, role, name) VALUES
  (
    'admin',
    '$2b$12$K7RjL2q6q8gCbN2Qn0MuTe3mZ4gR1pYo5vX9sA0fBhW2dJkLmNcOu',
    'admin',
    'Administrador'
  )
ON CONFLICT (username) DO NOTHING;

-- ── Nota: la contraseña real se genera con ───────────────────────────────
-- node -e "const b=require('bcrypt'); b.hash('Admin1234!',12).then(console.log)"
-- Pega el hash resultante y actualiza el registro:
-- UPDATE users SET password='<nuevo_hash>' WHERE username='admin';
