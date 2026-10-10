-- ============================================================
-- MIGRACIÓN: Importar CSVs en el Supabase NUEVO
-- ============================================================
-- Prerrequisito: haber ejecutado 01_schema.sql y 02_seed.sql
-- Ejecutar con psql conectado al NUEVO Supabase:
--   psql "postgresql://postgres.XXXX:[PW]@aws-1-us-east-1.pooler.supabase.com:6543/postgres"
-- ============================================================

-- ── 1. Países (sólo los que no estén ya del seed) ────────────────────────
\copy countries (code, name, region, is_island)
FROM 'export_countries.csv' WITH CSV HEADER;
-- Si hay conflicto de PK (ya existen del seed), usar:
-- \copy countries_tmp FROM 'export_countries.csv' WITH CSV HEADER;
-- INSERT INTO countries SELECT * FROM countries_tmp ON CONFLICT DO NOTHING;

-- ── 2. Datos por país ─────────────────────────────────────────────────────
\copy country_data (country_code, snapshot_date, population, gdp_usd, notes)
FROM 'export_country_data.csv' WITH CSV HEADER;

-- ── 3. Competidores ───────────────────────────────────────────────────────
-- Insertar con los IDs originales para mantener las FK
\copy competitors (id, name, notes)
FROM 'export_competitors.csv' WITH CSV HEADER;
-- Sincronizar la secuencia después:
SELECT setval('competitors_id_seq', (SELECT MAX(id) FROM competitors));

-- ── 4. Presencia competidores ─────────────────────────────────────────────
\copy competitor_presence (competitor_id, country_code, snapshot_date,
      direct_presence, seller_factory, through_dealers, stock_in_country, notes)
FROM 'export_competitor_presence.csv' WITH CSV HEADER;

-- ── 5. Clientes ───────────────────────────────────────────────────────────
\copy clients (id, name, country_code, client_type,
      contact_name, contact_email, contact_phone, notes, created_at)
FROM 'export_clients.csv' WITH CSV HEADER;
SELECT setval('clients_id_seq', (SELECT MAX(id) FROM clients));

-- ── 6. Snapshots de clientes ──────────────────────────────────────────────
\copy client_snapshots (client_id, snapshot_date, has_stock, num_salespeople, active, notes)
FROM 'export_client_snapshots.csv' WITH CSV HEADER;

-- ── 7. Proyectos ──────────────────────────────────────────────────────────
\copy projects (id, name, country_code, client_id, description, start_date, created_at)
FROM 'export_projects.csv' WITH CSV HEADER;
SELECT setval('projects_id_seq', (SELECT MAX(id) FROM projects));

-- ── 8. Snapshots de proyectos ─────────────────────────────────────────────
\copy project_snapshots (project_id, snapshot_date, phase, notes)
FROM 'export_project_snapshots.csv' WITH CSV HEADER;

-- ── 9. Segmentos ──────────────────────────────────────────────────────────
\copy segment_snapshots (country_code, snapshot_date,
      industry, home, retail, hospitality, data_center, health, notes)
FROM 'export_segment_snapshots.csv' WITH CSV HEADER;

-- ── Verificación final ────────────────────────────────────────────────────
SELECT 'countries'          AS tabla, COUNT(*) FROM countries
UNION ALL
SELECT 'country_data',         COUNT(*) FROM country_data
UNION ALL
SELECT 'competitors',          COUNT(*) FROM competitors
UNION ALL
SELECT 'competitor_presence',  COUNT(*) FROM competitor_presence
UNION ALL
SELECT 'clients',              COUNT(*) FROM clients
UNION ALL
SELECT 'client_snapshots',     COUNT(*) FROM client_snapshots
UNION ALL
SELECT 'projects',             COUNT(*) FROM projects
UNION ALL
SELECT 'project_snapshots',    COUNT(*) FROM project_snapshots
UNION ALL
SELECT 'segment_snapshots',    COUNT(*) FROM segment_snapshots
ORDER BY tabla;
