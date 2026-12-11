// routes/meetings.js — Actas de reunión por empresa (exporta con la plantilla de BBL)
const express  = require('express');
const router   = express.Router();
const db       = require('../db');
const { requireAuth } = require('../middleware/auth');
const { buildBblExcel, loadSurvey, d10, arr } = require('../lib/bbl-excel');

router.use(requireAuth);


// ── número de reunión automático: AEI-20261211-1 ────────────────────────────
async function nextMeetingNo(companyId, date) {
  const c = await db.q1('SELECT name FROM companies WHERE id=$1', [companyId]);
  const code = ((c && c.name ? c.name : 'ACTA').normalize('NFD').replace(/[̀-ͯ]/g, '')
    .split(/\s+/)[0].replace(/[^A-Za-z0-9]/g, '').toUpperCase().slice(0, 6)) || 'ACTA';
  const day = d10(date).replace(/-/g, '');
  const n = await db.q1('SELECT COUNT(*)::int AS n FROM meeting_minutes WHERE company_id=$1 AND meeting_date=$2', [companyId, date]);
  return `${code}-${day}-${(n ? n.n : 0) + 1}`;
}

// columnas editables (orden fijo para INSERT / UPDATE)
const FIELDS = [
  'meeting_date', 'location', 'conclusions', 'new_info', 'next_meeting_date', 'next_meeting_loc',
  'prepared_by', 'prepared_title', 'meeting_no', 'meeting_time', 'subject', 'meeting_format',
  'our_attendees', 'customer_attendees', 'completion_summary', 'next_meeting_topics',
  'customer_signature', 'sign_date', 'reviewed_by',
];
const valuesOf = f => FIELDS.map(k => (f[k] === '' || f[k] === undefined ? null : f[k]));

// ── GET /api/meetings?company_id=X ──────────────────────────────────────────
router.get('/', async (req, res) => {
  try {
    const { company_id } = req.query;
    if (!company_id) return res.status(400).json({ error: 'company_id required' });
    const rows = await db.q(
      `SELECT m.*, c.name AS company_name
       FROM meeting_minutes m
       JOIN companies c ON c.id = m.company_id
       WHERE m.company_id = $1
       ORDER BY m.meeting_date DESC`,
      [company_id]
    );
    res.json(rows);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── GET /api/meetings/:id ────────────────────────────────────────────────────
router.get('/:id', async (req, res) => {
  try {
    const row = await db.q1(
      `SELECT m.*, c.name AS company_name
       FROM meeting_minutes m
       JOIN companies c ON c.id = m.company_id
       WHERE m.id = $1`,
      [req.params.id]
    );
    if (!row) return res.status(404).json({ error: 'Not found' });
    res.json(row);
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ── POST /api/meetings ───────────────────────────────────────────────────────
router.post('/', async (req, res) => {
  try {
    const f = req.body;
    if (!f.company_id || !f.meeting_date) return res.status(400).json({ error: 'company_id y meeting_date requeridos' });
    if (!f.meeting_no) f.meeting_no = await nextMeetingNo(f.company_id, f.meeting_date);
    const cols = ['company_id', 'agenda', 'action_items', ...FIELDS];
    const vals = [f.company_id, JSON.stringify(f.agenda || []), JSON.stringify(f.action_items || []), ...valuesOf(f)];
    const ph = vals.map((_, i) => `$${i + 1}`).join(',');
    const row = await db.q1(`INSERT INTO meeting_minutes (${cols.join(',')}) VALUES (${ph}) RETURNING *`, vals);
    res.status(201).json(row);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── PUT /api/meetings/:id ────────────────────────────────────────────────────
router.put('/:id', async (req, res) => {
  try {
    const f = req.body;
    const cols = ['agenda', 'action_items', ...FIELDS];
    const vals = [JSON.stringify(f.agenda || []), JSON.stringify(f.action_items || []), ...valuesOf(f)];
    const sets = cols.map((c, i) => `${c}=$${i + 1}`).join(',');
    vals.push(req.params.id);
    const row = await db.q1(`UPDATE meeting_minutes SET ${sets} WHERE id=$${vals.length} RETURNING *`, vals);
    if (!row) return res.status(404).json({ error: 'Not found' });
    res.json(row);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── DELETE /api/meetings/:id ─────────────────────────────────────────────────
router.delete('/:id', async (req, res) => {
  try {
    await db.q('DELETE FROM meeting_minutes WHERE id=$1', [req.params.id]);
    res.json({ ok: true });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ── GET /api/meetings/:id/export — Excel BBL de 3 hojas con ESTA acta ────────
// (encuesta de la empresa + esta acta + resumen). El historial completo se baja desde la ficha de la empresa.
router.get('/:id/export', async (req, res) => {
  try {
    const m = await db.q1('SELECT * FROM meeting_minutes WHERE id = $1', [req.params.id]);
    if (!m) return res.status(404).json({ error: 'Not found' });
    const survey = await loadSurvey(db, m.company_id);
    if (!survey) return res.status(404).json({ error: 'Empresa no encontrada' });
    const buf = await buildBblExcel({ survey, meetings: [m] });
    const slug = (survey.company.name || 'empresa').replace(/[^a-zA-Z0-9]/g, '_').slice(0, 20);
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="BBL_MeetingMinutes_${slug}_${d10(m.meeting_date) || 'acta'}.xlsx"`);
    res.setHeader('Content-Length', buf.length);
    res.end(buf);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

module.exports = router;
