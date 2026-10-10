// db.js — PostgreSQL connection pool (Supabase Transaction Pooler)
// DATABASE_URL debe apuntar al pooler de Supabase (puerto 6543)
// Render no tiene IPv6 nativo; el pooler de Supabase resuelve esto.
const { Pool } = require('pg');

const pool = new Pool({
  connectionString: process.env.DATABASE_URL,
  ssl: { rejectUnauthorized: false },  // requerido por Supabase
  max: 10,
  idleTimeoutMillis: 30000,
});

// Helpers
pool.q  = (text, params) => pool.query(text, params).then(r => r.rows);
pool.q1 = (text, params) => pool.query(text, params).then(r => r.rows[0] || null);

module.exports = pool;
