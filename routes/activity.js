// routes/activity.js
const express    = require('express');
const router     = express.Router();
const db         = require('../db');
const { requireAuth } = require('../middleware/auth');

// GET /api/activity/weekly
// Devuelve resumen de los últimos 7 días agrupado por tipo y acción
router.get('/weekly', requireAuth, async (req, res) => {
  try {
    const rows = await db.q(`
      SELECT
        entity_type,
        entity_id,
        entity_name,
        action,
        old_value,
        new_value,
        created_at
      FROM activity_log
      WHERE created_at >= NOW() - INTERVAL '7 days'
      ORDER BY created_at DESC
      LIMIT 200
    `);

    // Agrupar por tipo
    const summary = {
      stage_changes:        [],
      new_companies:        [],
      new_projects:         [],
      updated_opportunities:[],
      new_opportunities:    [],
      new_meetings:         [],
    };

    for (const r of rows) {
      if (r.action === 'stage_changed') {
        summary.stage_changes.push(r);
      } else if (r.action === 'created' && r.entity_type === 'company') {
        summary.new_companies.push(r);
      } else if (r.action === 'created' && r.entity_type === 'project') {
        summary.new_projects.push(r);
      } else if (r.entity_type === 'opportunity' && r.action === 'created') {
        summary.new_opportunities.push(r);
      } else if (r.entity_type === 'opportunity' && r.action === 'updated') {
        summary.updated_opportunities.push(r);
      } else if (r.action === 'created' && r.entity_type === 'meeting') {
        summary.new_meetings.push(r);
      }
    }

    res.json({ ok: true, summary, total: rows.length });
  } catch (err) {
    console.error(err);
    res.status(500).json({ ok: false, error: err.message });
  }
});

module.exports = router;
