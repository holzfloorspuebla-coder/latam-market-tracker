-- ============================================================
-- BBL Reports — 3 tablas nuevas
-- Ejecutar en Supabase → SQL Editor → New query
-- ============================================================

-- ── Oportunidades comerciales semanales ──────────────────────────────────
CREATE TABLE IF NOT EXISTS opportunities (
  id            SERIAL PRIMARY KEY,
  week          TEXT NOT NULL,            -- '2026-W49'
  customer_name TEXT NOT NULL,
  country_code  TEXT REFERENCES countries(code),
  category      TEXT,                     -- SPC | WPC | LVT | Laminate | SAC | Accessories
  product_lead  TEXT,
  opp_level     TEXT DEFAULT 'OPP',       -- OPP | MPP | HPP
  stage         INTEGER DEFAULT 1,        -- 1=10% | 2=25% | 3=50% | 4=75% | 5=100%
  qty_20gp      INTEGER DEFAULT 1,
  value_usd     NUMERIC(14,2),
  contact_name  TEXT,
  contact_role  TEXT,
  thickness     TEXT,
  product_line  TEXT,
  notes         TEXT,
  next_action   TEXT,
  priority      TEXT DEFAULT 'Medium',    -- High | Medium | Low
  status        TEXT DEFAULT 'Ongoing',   -- Ongoing | Won | Lost | Hold
  sales         TEXT,
  created_by    INTEGER REFERENCES users(id),
  created_at    TIMESTAMPTZ DEFAULT now(),
  updated_at    TIMESTAMPTZ DEFAULT now()
);
CREATE INDEX IF NOT EXISTS idx_opp_week ON opportunities(week);
CREATE INDEX IF NOT EXISTS idx_opp_customer ON opportunities(customer_name);

-- ── Fichas de cliente (Customer Background Survey) ───────────────────────
CREATE TABLE IF NOT EXISTS customer_profiles (
  id                    SERIAL PRIMARY KEY,
  client_id             INTEGER REFERENCES clients(id) ON DELETE SET NULL,
  -- I. Empresa
  company_full_name     TEXT,
  company_short_name    TEXT,
  country_region        TEXT,
  business_type         TEXT,             -- dealer | distributor | retailer | manufacturer | other
  company_type          TEXT,
  established_date      TEXT,
  website               TEXT,
  registered_address    TEXT,
  contact_info          TEXT,             -- nombre / cargo / tel / email
  industry_products     TEXT,
  business_scope        TEXT,
  -- II. Escala
  num_employees         TEXT,
  annual_output         TEXT,
  revenue_profit        TEXT,
  core_competitiveness  TEXT,
  industries_served     TEXT,
  end_customers         TEXT,
  -- III. Roles
  decision_maker        TEXT,
  influencer            TEXT,
  buyer                 TEXT,
  end_user              TEXT,
  founders_background   TEXT,
  key_staff             TEXT,
  -- IV. Cultura
  religion              TEXT,
  major_holidays        TEXT,
  local_customs         TEXT,
  preferred_comm        TEXT,
  payment_terms         TEXT,
  procurement_req       TEXT,
  product_criteria      TEXT,
  delay_tolerance       TEXT,
  -- V. Compras
  procurement_model     TEXT,
  products_cooperated   TEXT,
  current_suppliers     TEXT,
  avg_order_value       TEXT,
  annual_purchase_freq  TEXT,
  purchase_cycle        TEXT,
  -- VI. Reputación
  industry_recognition  TEXT,
  brand_positioning     TEXT,
  special_licenses      TEXT,
  -- VII. Dolor
  objections            TEXT,
  pain_points           TEXT,
  solutions             TEXT,
  remarks               TEXT,
  -- Meta
  file_no               TEXT,
  prepared_by           TEXT,
  prepared_date         DATE DEFAULT now(),
  created_by            INTEGER REFERENCES users(id),
  created_at            TIMESTAMPTZ DEFAULT now(),
  updated_at            TIMESTAMPTZ DEFAULT now()
);
CREATE INDEX IF NOT EXISTS idx_cprofile_client ON customer_profiles(client_id);

-- ── Actas de reunión (Meeting Minutes) ───────────────────────────────────
CREATE TABLE IF NOT EXISTS meeting_minutes (
  id                  SERIAL PRIMARY KEY,
  client_id           INTEGER REFERENCES clients(id) ON DELETE SET NULL,
  customer_profile_id INTEGER REFERENCES customer_profiles(id) ON DELETE SET NULL,
  meeting_no          TEXT,
  meeting_date        DATE NOT NULL,
  meeting_time        TEXT,
  subject             TEXT,
  format              TEXT,               -- presencial | video | telefónica | otra
  venue               TEXT,
  recorder            TEXT,
  our_attendees       TEXT,
  customer_attendees  TEXT,
  -- I. Agenda (JSONB array: [{item, our_view, customer_feedback, conclusions}])
  agenda_items        JSONB DEFAULT '[]',
  -- II. Conclusiones
  conclusions         TEXT,
  -- III. Pendientes (JSONB array: [{item, owner, due_date, status, remarks}])
  action_items        JSONB DEFAULT '[]',
  completion_summary  TEXT,
  -- IV. Nuevos insights
  new_insights        TEXT,
  -- V. Próxima reunión
  next_meeting        TEXT,
  -- VI. Firmas
  our_signature       TEXT,
  customer_signature  TEXT,
  sign_date           DATE,
  reviewed_by         TEXT,
  -- Meta
  created_by          INTEGER REFERENCES users(id),
  created_at          TIMESTAMPTZ DEFAULT now(),
  updated_at          TIMESTAMPTZ DEFAULT now()
);
CREATE INDEX IF NOT EXISTS idx_meeting_client ON meeting_minutes(client_id);
CREATE INDEX IF NOT EXISTS idx_meeting_date ON meeting_minutes(meeting_date);
