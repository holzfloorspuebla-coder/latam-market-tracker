// routes/survey.js — Encuesta de antecedentes por empresa + Excel BBL (encuesta + actas + resumen)
const express = require('express');
const router  = express.Router();
const db      = require('../db');
const { requireAuth } = require('../middleware/auth');
const { buildBblExcel, loadSurvey, d10, blank, SURVEY_FIELDS, META_FIELDS } = require('../lib/bbl-excel');

router.use(requireAuth);

const EDITABLE = [...META_FIELDS, ...SURVEY_FIELDS, 'key_points'];

// ── GET /api/survey/company/:id ──────────────────────────────────────────────
router.get('/company/:id', async (req, res) => {
  try {
    const s = await loadSurvey(db, req.params.id);
    if (!s) return res.status(404).json({ error: 'Empresa no encontrada' });
    res.json({
      merged: s.merged, defaults: s.defaults, key_points: s.key_points,
      filled: s.filled, total: s.total, has_profile: !!s.profile,
      updated_at: s.profile ? s.profile.updated_at : null,
    });
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── PUT /api/survey/company/:id — crea o actualiza (los valores iguales al dato del CRM no se duplican)
router.put('/company/:id', async (req, res) => {
  try {
    const s = await loadSurvey(db, req.params.id);
    if (!s) return res.status(404).json({ error: 'Empresa no encontrada' });
    const f = req.body || {};
    const vals = EDITABLE.map(k => {
      let v = f[k];
      if (blank(v)) return null;
      v = String(v).trim();
      if (s.defaults[k] !== undefined && v === String(s.defaults[k]).trim()) return null;   // sigue al CRM
      return v;
    });
    const companyId = Number(req.params.id);
    const exists = await db.q1('SELECT id FROM customer_profiles WHERE company_id=$1', [companyId]);
    let row;
    if (exists) {
      const sets = EDITABLE.map((k, i) => `${k}=$${i + 1}`).join(',');
      row = await db.q1(`UPDATE customer_profiles SET ${sets}, updated_at=now() WHERE company_id=$${EDITABLE.length + 1} RETURNING id`,
        [...vals, companyId]);
    } else {
      const ph = EDITABLE.map((_, i) => `$${i + 2}`).join(',');
      row = await db.q1(`INSERT INTO customer_profiles (company_id, ${EDITABLE.join(',')}, created_by) VALUES ($1,${ph},$${EDITABLE.length + 2}) RETURNING id`,
        [companyId, ...vals, (req.user && req.user.id) || null]);
    }
    const s2 = await loadSurvey(db, companyId);
    res.json({ ok: true, id: row.id, filled: s2.filled, total: s2.total });
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── GET /api/survey/company/:id/export — Excel BBL: encuesta + TODAS las actas + resumen ──
router.get('/company/:id/export', async (req, res) => {
  try {
    const s = await loadSurvey(db, req.params.id);
    if (!s) return res.status(404).json({ error: 'Empresa no encontrada' });
    const meetings = await db.q(
      'SELECT * FROM meeting_minutes WHERE company_id=$1 ORDER BY meeting_date DESC, id DESC', [req.params.id]);
    const buf = await buildBblExcel({ survey: s, meetings });
    const slug = (s.company.name || 'empresa').replace(/[^a-zA-Z0-9]/g, '_').slice(0, 24);
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="BBL_Customer_${slug}_${d10(new Date())}.xlsx"`);
    res.setHeader('Content-Length', buf.length);
    res.end(buf);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

module.exports = router;
