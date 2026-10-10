// routes/activities.js  — client visit / activity log
const express = require('express');
const router  = express.Router();
const { pool } = require('../db');
const { requireAuth } = require('../middleware/auth');

// GET /api/activities?client_id=&year=  — list activities
router.get('/', requireAuth, async (req, res) => {
  const { client_id, year } = req.query;
  const params = [], conds = [];
  if (client_id) { params.push(client_id); conds.push(`client_id = $${params.length}`); }
  if (year)      { params.push(year);       conds.push(`EXTRACT(YEAR FROM activity_date) = $${params.length}`); }
  const where = conds.length ? 'WHERE ' + conds.join(' AND ') : '';
  try {
    const r = await pool.query(
      `SELECT a.*, c.name AS client_name, c.country_code
       FROM client_activities a
       LEFT JOIN clients c ON c.id = a.client_id
       ${where}
       ORDER BY activity_date DESC`,
      params
    );
    res.json(r.rows);
  } catch (err) {
    res.status(500).json({ error: err.message });
  }
});

// POST /api/activities  — log a visit or activity
// Body: { client_id, activity_date, activity_type, notes, visit_count? }
router.post('/', requireAuth, async (req, res) => {
  const { client_id, activity_date, activity_type, notes, visit_count } = req.body;
  if (!client_id || !activity_date) return res.status(400).json({ error: 'client_id and activity_date required' });
  try {
    const r = await pool.query(
      `INSERT INTO client_activities (client_id, activity_date, activity_type, notes, visit_count, created_by)
       VALUES ($1, $2, $3, $4, $5, $6) RETURNING *`,
      [client_id, activity_date, activity_type || 'visit', notes || null, visit_count || 1, req.user.id]
    );
    // Also update visit_count on clients snapshot for the period
    const period = activity_date.slice(0, 7);
    await pool.query(
      `UPDATE clients SET visit_count = COALESCE(visit_count,0) + $1
       WHERE id = $2 AND snapshot_date = $3`,
      [visit_count || 1, client_id, period]
    );
    res.status(201).json(r.rows[0]);
  } catch (err) {
    console.error('activities insert:', err);
    res.status(500).json({ error: err.message });
  }
});

module.exports = router;
