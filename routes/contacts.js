// routes/contacts.js — CRUD para contacts
const express = require('express');
const router  = express.Router();
const db      = require('../db');
const { requireAuth, requireRole } = require('../middleware/auth');

router.use(requireAuth);

// ── GET /api/contacts — lista global (opcional: filtrar por company_id) ───────
router.get('/', async (req, res) => {
  try {
    const { company_id, q, limit = 300, offset = 0 } = req.query;
    const conditions = [];
    const params     = [];
    let   p          = 1;

    if (company_id) { conditions.push(`ct.company_id=$${p++}`); params.push(Number(company_id)); }
    if (q) {
      conditions.push(`(ct.name ILIKE $${p} OR ct.email ILIKE $${p} OR ct.title ILIKE $${p} OR c.name ILIKE $${p})`);
      params.push(`%${q}%`); p++;
    }

    const where = conditions.length ? `WHERE ${conditions.join(' AND ')}` : '';
    params.push(Number(limit), Number(offset));

    const rows = await db.q(
      `SELECT ct.*, c.name AS company_name, c.country AS company_country
       FROM contacts ct
       JOIN companies c ON c.id = ct.company_id
       ${where}
       ORDER BY ct.name
       LIMIT $${p} OFFSET $${p+1}`,
      params
    );
    res.json(rows);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── GET /api/contacts/:id ────────────────────────────────────────────────────
router.get('/:id', async (req, res) => {
  try {
    const row = await db.q1(
      `SELECT ct.*, c.name AS company_name
       FROM contacts ct JOIN companies c ON c.id = ct.company_id
       WHERE ct.id=$1`,
      [req.params.id]
    );
    if (!row) return res.status(404).json({ error: 'Not found' });
    res.json(row);
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ── POST /api/contacts ───────────────────────────────────────────────────────
router.post('/', requireRole('editor'), async (req, res) => {
  try {
    const f = req.body;
    if (!f.company_id) return res.status(400).json({ error: 'company_id requerido' });
    const row = await db.q1(
      `INSERT INTO contacts (company_id, name, title, phone, email, notes)
       VALUES ($1,$2,$3,$4,$5,$6) RETURNING *`,
      [f.company_id, f.name, f.title, f.phone, f.email, f.notes]
    );
    res.status(201).json(row);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── PUT /api/contacts/:id ────────────────────────────────────────────────────
router.put('/:id', requireRole('editor'), async (req, res) => {
  try {
    const f = req.body;
    const row = await db.q1(
      `UPDATE contacts SET name=$1, title=$2, phone=$3, email=$4, notes=$5
       WHERE id=$6 RETURNING *`,
      [f.name, f.title, f.phone, f.email, f.notes, req.params.id]
    );
    if (!row) return res.status(404).json({ error: 'Not found' });
    res.json(row);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── DELETE /api/contacts/:id ─────────────────────────────────────────────────
router.delete('/:id', requireRole('admin'), async (req, res) => {
  try {
    await db.q('DELETE FROM contacts WHERE id=$1', [req.params.id]);
    res.json({ ok: true });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

module.exports = router;
