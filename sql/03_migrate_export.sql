-- ============================================================
-- MIGRACIÓN: Exportar datos desde el Supabase ANTIGUO (RegionMap)
-- ============================================================
-- Ejecutar en Supabase antiguo → SQL Editor
-- Resultado: descargar cada CSV desde "Results" → Download CSV
-- O usar psql:
--   psql "postgresql://postgres.XXXX:[PW]@aws-1-us-east-1.pooler.supabase.com:6543/postgres"
--   \copy (SELECT ...) TO '/ruta/tabla.csv' WITH CSV HEADER
-- ============================================================

-- ── 1. Exportar países personalizados (si tienes datos propios) ───────────
\copy (
  SELECT code, name, region, is_island
  FROM countries
  ORDER BY code
) TO 'export_countries.csv' WITH CSV HEADER;

-- ── 2. Exportar country_data ──────────────────────────────────────────────
\copy (
  SELECT country_code, snapshot_date, population, gdp_usd, notes
  FROM country_data
  ORDER BY country_code, snapshot_date
) TO 'export_country_data.csv' WITH CSV HEADER;

-- ── 3. Exportar competidores ──────────────────────────────────────────────
\copy (
  SELECT id, name, notes
  FROM competitors
  ORDER BY id
) TO 'export_competitors.csv' WITH CSV HEADER;

-- ── 4. Exportar presencia competidores ───────────────────────────────────
\copy (
  SELECT competitor_id, country_code, snapshot_date,
         direct_presence, seller_factory, through_dealers, stock_in_country, notes
  FROM competitor_presence
  ORDER BY country_code, snapshot_date
) TO 'export_competitor_presence.csv' WITH CSV HEADER;

-- ── 5. Exportar clientes ──────────────────────────────────────────────────
\copy (
  SELECT id, name, country_code, client_type,
         contact_name, contact_email, contact_phone,
         notes, created_at
  FROM clients
  ORDER BY id
) TO 'export_clients.csv' WITH CSV HEADER;

-- ── 6. Exportar snapshots de clientes ────────────────────────────────────
\copy (
  SELECT client_id, snapshot_date, has_stock, num_salespeople, active, notes
  FROM client_snapshots
  ORDER BY client_id, snapshot_date
) TO 'export_client_snapshots.csv' WITH CSV HEADER;

-- ── 7. Exportar proyectos ─────────────────────────────────────────────────
\copy (
  SELECT id, name, country_code, client_id, description, start_date, created_at
  FROM projects
  ORDER BY id
) TO 'export_projects.csv' WITH CSV HEADER;

-- ── 8. Exportar snapshots de proyectos ───────────────────────────────────
\copy (
  SELECT project_id, snapshot_date, phase, notes
  FROM project_snapshots
  ORDER BY project_id, snapshot_date
) TO 'export_project_snapshots.csv' WITH CSV HEADER;

-- ── 9. Exportar segmentos ─────────────────────────────────────────────────
\copy (
  SELECT country_code, snapshot_date,
         industry, home, retail, hospitality, data_center, health, notes
  FROM segment_snapshots
  ORDER BY country_code, snapshot_date
) TO 'export_segment_snapshots.csv' WITH CSV HEADER;

-- ── ALTERNATIVA: si no tienes psql, usar Supabase Table Editor ───────────
-- En Supabase → Table Editor → selecciona tabla → exportar CSV (botón en la esquina)
