// routes/objectives.js  — annual targets + monthly sales log
const express = require('express');
const router  = express.Router();
const db      = require('../db');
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
    const salesRow = await db.q1(
      `SELECT
         COALESCE(SUM(sales_usd),0)::numeric   AS total_sales,
         COALESCE(SUM(containers),0)::int       AS total_containers
       FROM objectives_sales
       WHERE EXTRACT(YEAR FROM snapshot_date::date) = $1`,
      [year]
    );

    const projRow = await db.q1(
      `SELECT COUNT(*)::int AS won_projects
       FROM projects
       WHERE (phase = 'won' OR phase = 'mature')
         AND EXTRACT(YEAR FROM snapshot_date::date) = $1`,
      [year]
    );

    const clientRow = await db.q1(
      `SELECT COUNT(DISTINCT id)::int AS new_clients
       FROM clients
       WHERE EXTRACT(YEAR FROM created_at) = $1`,
      [year]
    );

    const visitRow = await db.q1(
      `SELECT COALESCE(SUM(visit_count),0)::int AS total_visits
       FROM client_activities
       WHERE EXTRACT(YEAR FROM activity_date) = $1`,
      [year]
    );

    const target = ANNUAL_TARGETS[year] || { target_usd: 0 };

    res.json({
      year,
      target_usd:       target.target_usd,
      total_sales:      parseFloat(salesRow?.total_sales || 0),
      total_containers: salesRow?.total_containers || 0,
      won_projects:     projRow?.won_projects || 0,
      new_clients:      clientRow?.new_clients || 0,
      total_visits:     visitRow?.total_visits || 0,
      new_products: 0,
      new_dealers:  0,
    });
  } catch (err) {
    console.error('objectives summary:', err);
    res.status(500).json({ error: err.message });
  }
});

// POST /api/objectives/sales — log a monthly/quarterly sales entry
router.post('/sales', requireAuth, async (req, res) => {
  const { snapshot_date, country_code, sales_usd, containers, notes } = req.body;
  if (!snapshot_date) return res.status(400).json({ error: 'snapshot_date required (YYYY-MM)' });
  try {
    const row = await db.q1(
      `INSERT INTO objectives_sales (snapshot_date, country_code, sales_usd, containers, notes, created_by)
       VALUES ($1, $2, $3, $4, $5, $6)
       ON CONFLICT (snapshot_date, COALESCE(country_code,'__global__'))
       DO UPDATE SET sales_usd  = EXCLUDED.sales_usd,
                     containers = EXCLUDED.containers,
                     notes      = EXCLUDED.notes,
                     updated_at = NOW()
       RETURNING *`,
      [snapshot_date, country_code || null, sales_usd || 0, containers || 0, notes || null, req.user.id]
    );
    res.status(201).json(row);
  } catch (err) {
    console.error('objectives sales insert:', err);
    res.status(500).json({ error: err.message });
  }
});

// GET /api/objectives/sales?year=2027
router.get('/sales', requireAuth, async (req, res) => {
  const year = parseInt(req.query.year) || new Date().getFullYear();
  try {
    const rows = await db.q(
      `SELECT * FROM objectives_sales
       WHERE EXTRACT(YEAR FROM snapshot_date::date) = $1
       ORDER BY snapshot_date`,
      [year]
    );
    res.json(rows);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

module.exports = router;
