// routes/objectives.js  — annual targets + monthly sales log
const express = require('express');
const router  = express.Router();
const { pool } = require('../db');
const { requireAuth } = require('../middleware/auth');

// Annual targets (static, from PDF)
const ANNUAL_TARGETS = {
  2026: { target_usd: 0,       label: 'Transición' },
  2027: { target_usd: 900000,  label: 'Crecimiento' },
  2028: { target_usd: 1750000, label: 'Consolidación' },
};

// GET /api/objectives/summary?year=2027
router.get('/summary', requireAuth, async (req, res) => {
  const year = parseInt(req.query.year) || new Date().getFullYear();
  try {
    // Total sales for the year
    const salesRes = await pool.query(
      `SELECT
         COALESCE(SUM(sales_usd),0)::numeric   AS total_sales,
         COALESCE(SUM(containers),0)::int       AS total_containers
       FROM objectives_sales
       WHERE EXTRACT(YEAR FROM snapshot_date::date) = $1`,
      [year]
    );

    // Won projects for the year
    const projRes = await pool.query(
      `SELECT COUNT(*)::int AS won_projects
       FROM projects
       WHERE (phase = 'won' OR phase = 'mature')
         AND EXTRACT(YEAR FROM snapshot_date::date) = $1`,
      [year]
    );

    // New clients added during the year
    const clientRes = await pool.query(
      `SELECT COUNT(DISTINCT id)::int AS new_clients
       FROM clients
       WHERE EXTRACT(YEAR FROM created_at) = $1`,
      [year]
    );

    // Bonus KPIs — stored separately or derived
    const visitRes = await pool.query(
      `SELECT COALESCE(SUM(visit_count),0)::int AS total_visits
       FROM client_activities
       WHERE EXTRACT(YEAR FROM activity_date) = $1`,
      [year]
    );

    const row     = salesRes.rows[0];
    const target  = ANNUAL_TARGETS[year] || { target_usd: 0 };

    res.json({
      year,
      target_usd:       target.target_usd,
      total_sales:      parseFloat(row.total_sales),
      total_containers: row.total_containers,
      won_projects:     projRes.rows[0].won_projects,
      new_clients:      clientRes.rows[0].new_clients,
      total_visits:     visitRes.rows[0]?.total_visits || 0,
      // Bonus KPI placeholders (extend as needed)
      new_products: 0,
      new_dealers:  0,
    });
  } catch (err) {
    console.error('objectives summary:', err);
    res.status(500).json({ error: err.message });
  }
});

// POST /api/objectives/sales — log a monthly/quarterly sales entry
// Body: { snapshot_date, country_code?, sales_usd, containers, notes }
router.post('/sales', requireAuth, async (req, res) => {
  const { snapshot_date, country_code, sales_usd, containers, notes } = req.body;
  if (!snapshot_date) return res.status(400).json({ error: 'snapshot_date required (YYYY-MM)' });
  try {
    const r = await pool.query(
      `INSERT INTO objectives_sales (snapshot_date, country_code, sales_usd, containers, notes, created_by)
       VALUES ($1, $2, $3, $4, $5, $6)
       ON CONFLICT (snapshot_date, COALESCE(country_code,'__global__'))
       DO UPDATE SET sales_usd = EXCLUDED.sales_usd,
                     containers = EXCLUDED.containers,
                     notes = EXCLUDED.notes,
                     updated_at = NOW()
       RETURNING *`,
      [snapshot_date, country_code || null, sales_usd || 0, containers || 0, notes || null, req.user.id]
    );
    res.status(201).json(r.rows[0]);
  } catch (err) {
    console.error('objectives sales insert:', err);
    res.status(500).json({ error: err.message });
  }
});

// GET /api/objectives/sales?year=2027  — list entries for a year
router.get('/sales', requireAuth, async (req, res) => {
  const year = parseInt(req.query.year) || new Date().getFullYear();
  try {
    const r = await pool.query(
      `SELECT * FROM objectives_sales
       WHERE EXTRACT(YEAR FROM snapshot_date::date) = $1
       ORDER BY snapshot_date`,
      [year]
    );
    res.json(r.rows);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

module.exports = router;
