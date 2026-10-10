-- ============================================================
-- LATAM MARKET TRACKER — Schema completo
-- Ejecutar en Supabase → SQL Editor → New query
-- ============================================================

-- ── Usuarios ─────────────────────────────────────────────────────────────
CREATE TABLE IF NOT EXISTS users (
  id         SERIAL PRIMARY KEY,
  username   TEXT UNIQUE NOT NULL,
  password   TEXT NOT NULL,
  role       TEXT NOT NULL DEFAULT 'viewer',  -- admin | editor | viewer
  name       TEXT,
  created_at TIMESTAMPTZ DEFAULT now()
);

-- ── Países master ─────────────────────────────────────────────────────────
CREATE TABLE IF NOT EXISTS countries (
  code      TEXT PRIMARY KEY,   -- MEX, GTM, DOM…
  name      TEXT NOT NULL,
  region    TEXT,               -- central_america | caribbean | south_america
  is_island BOOLEAN DEFAULT false
);

-- ── Datos por país (snapshots) ────────────────────────────────────────────
CREATE TABLE IF NOT EXISTS country_data (
  id             SERIAL PRIMARY KEY,
  country_code   TEXT    NOT NULL REFERENCES countries(code),
  snapshot_date  TEXT    NOT NULL,          -- YYYY-MM
  population     BIGINT,
  gdp_usd        NUMERIC(14,2),             -- millones USD
  status         TEXT    DEFAULT 'prospect', -- prospect | active | inactive
  potential_score INT    DEFAULT 0,          -- 0-100
  notes          TEXT,
  recorded_by    INTEGER REFERENCES users(id),
  created_at     TIMESTAMPTZ DEFAULT now()
);
CREATE INDEX IF NOT EXISTS idx_cdata ON country_data(country_code, snapshot_date);

-- ── Competidores master ───────────────────────────────────────────────────
CREATE TABLE IF NOT EXISTS competitors (
  id    SERIAL PRIMARY KEY,
  name  TEXT NOT NULL,
  notes TEXT
);

-- ── Presencia competidores por país (snapshots) ───────────────────────────
CREATE TABLE IF NOT EXISTS competitor_presence (
  id               SERIAL PRIMARY KEY,
  competitor_id    INTEGER NOT NULL REFERENCES competitors(id),
  country_code     TEXT    NOT NULL REFERENCES countries(code),
  snapshot_date    TEXT    NOT NULL,
  direct_presence  BOOLEAN DEFAULT false,
  seller_factory   BOOLEAN DEFAULT false,
  through_dealers  BOOLEAN DEFAULT false,
  stock_in_country BOOLEAN DEFAULT false,
  notes            TEXT,
  recorded_by      INTEGER REFERENCES users(id),
  created_at       TIMESTAMPTZ DEFAULT now()
);
CREATE INDEX IF NOT EXISTS idx_comp ON competitor_presence(country_code, snapshot_date);

-- ── Clientes ──────────────────────────────────────────────────────────────
CREATE TABLE IF NOT EXISTS clients (
  id              SERIAL PRIMARY KEY,
  name            TEXT NOT NULL,
  country_code    TEXT NOT NULL REFERENCES countries(code),
  client_type     TEXT NOT NULL,  -- dealer | specialized_chain | project_manager | developer | importer | installer
  contact_name    TEXT,
  contact_email   TEXT,
  contact_phone   TEXT,
  pipeline_stage  TEXT,           -- prospecto | primer_contacto | propuesta | negociacion | cerrado
  sales_ytd       NUMERIC(12,2) DEFAULT 0,
  containers_ytd  INT DEFAULT 0,
  visit_count     INT DEFAULT 0,
  external_id     TEXT UNIQUE,    -- para sync con CRM externo (opcional)
  synced_at       TIMESTAMPTZ,
  notes           TEXT,
  created_at      TIMESTAMPTZ DEFAULT now(),
  created_by      INTEGER REFERENCES users(id)
);

-- ── Snapshots de clientes (atributos mensuales) ───────────────────────────
CREATE TABLE IF NOT EXISTS client_snapshots (
  id              SERIAL PRIMARY KEY,
  client_id       INTEGER NOT NULL REFERENCES clients(id) ON DELETE CASCADE,
  snapshot_date   TEXT    NOT NULL,
  has_stock       BOOLEAN DEFAULT false,
  num_salespeople INTEGER DEFAULT 0,
  active          BOOLEAN DEFAULT true,
  notes           TEXT,
  recorded_by     INTEGER REFERENCES users(id),
  created_at      TIMESTAMPTZ DEFAULT now()
);
CREATE INDEX IF NOT EXISTS idx_client_snap ON client_snapshots(client_id, snapshot_date);

-- ── Actividades / visitas por cliente ─────────────────────────────────────
CREATE TABLE IF NOT EXISTS client_activities (
  id            SERIAL PRIMARY KEY,
  client_id     INTEGER NOT NULL REFERENCES clients(id) ON DELETE CASCADE,
  activity_date DATE    NOT NULL,
  activity_type TEXT    NOT NULL DEFAULT 'visit',  -- visit | call | email | meeting
  notes         TEXT,
  visit_count   INT DEFAULT 1,
  created_by    INTEGER REFERENCES users(id),
  created_at    TIMESTAMPTZ DEFAULT now()
);
CREATE INDEX IF NOT EXISTS idx_act ON client_activities(client_id, activity_date);

-- ── Segmentos por país (snapshots) ────────────────────────────────────────
CREATE TABLE IF NOT EXISTS segment_snapshots (
  id            SERIAL PRIMARY KEY,
  country_code  TEXT NOT NULL REFERENCES countries(code),
  snapshot_date TEXT NOT NULL,
  industry      BOOLEAN DEFAULT false,
  home          BOOLEAN DEFAULT false,
  retail        BOOLEAN DEFAULT false,
  hospitality   BOOLEAN DEFAULT false,
  data_center   BOOLEAN DEFAULT false,
  health        BOOLEAN DEFAULT false,
  notes         TEXT,
  recorded_by   INTEGER REFERENCES users(id),
  created_at    TIMESTAMPTZ DEFAULT now()
);
CREATE INDEX IF NOT EXISTS idx_seg ON segment_snapshots(country_code, snapshot_date);

-- ── Proyectos ─────────────────────────────────────────────────────────────
CREATE TABLE IF NOT EXISTS projects (
  id              SERIAL PRIMARY KEY,
  name            TEXT NOT NULL,
  country_code    TEXT NOT NULL REFERENCES countries(code),
  client_id       INTEGER REFERENCES clients(id),
  description     TEXT,
  value_usd       NUMERIC(14,2),
  expected_close  TEXT,          -- YYYY-MM
  start_date      DATE,
  created_at      TIMESTAMPTZ DEFAULT now(),
  created_by      INTEGER REFERENCES users(id)
);

-- ── Snapshots de fase de proyectos ────────────────────────────────────────
CREATE TABLE IF NOT EXISTS project_snapshots (
  id            SERIAL PRIMARY KEY,
  project_id    INTEGER NOT NULL REFERENCES projects(id) ON DELETE CASCADE,
  snapshot_date TEXT    NOT NULL,
  phase         TEXT    NOT NULL,  -- pending | contacted | won | mature
  notes         TEXT,
  recorded_by   INTEGER REFERENCES users(id),
  created_at    TIMESTAMPTZ DEFAULT now()
);
CREATE INDEX IF NOT EXISTS idx_proj_snap ON project_snapshots(project_id, snapshot_date);

-- ── Objetivos: registro mensual de ventas ────────────────────────────────
CREATE TABLE IF NOT EXISTS objectives_sales (
  id            SERIAL PRIMARY KEY,
  snapshot_date TEXT    NOT NULL,    -- YYYY-MM
  country_code  TEXT,                -- NULL = global
  sales_usd     NUMERIC(12,2) DEFAULT 0,
  containers    INT           DEFAULT 0,
  notes         TEXT,
  created_by    INTEGER REFERENCES users(id),
  created_at    TIMESTAMPTZ DEFAULT now(),
  updated_at    TIMESTAMPTZ DEFAULT now(),
  UNIQUE (snapshot_date, COALESCE(country_code, '__global__'))
);

-- ── Audit log ─────────────────────────────────────────────────────────────
CREATE TABLE IF NOT EXISTS audit_log (
  id         SERIAL PRIMARY KEY,
  user_id    INTEGER REFERENCES users(id),
  action     TEXT NOT NULL,
  entity     TEXT NOT NULL,
  entity_id  INTEGER,
  payload    JSONB,
  created_at TIMESTAMPTZ DEFAULT now()
);
