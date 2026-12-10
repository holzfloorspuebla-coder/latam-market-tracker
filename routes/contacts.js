// routes/contacts.js — CRUD para contacts (con contacto principal por empresa)
const express = require('express');
const router  = express.Router();
const db      = require('../db');
const { requireAuth } = require('../middleware/auth');

router.use(requireAuth);

// Ejecuta fn(client) dentro de una transacción
async function withTx(fn) {
  const client = await db.connect();
  try {
    await client.query('BEGIN');
    const out = await fn(client);
    await client.query('COMMIT');
    return out;
  } catch (e) {
    try { await client.query('ROLLBACK'); } catch (_) { /* ignorar */ }
    throw e;
  } finally {
    client.release();
  }
}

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
      `SELECT ct.*, c.name AS company_name, c.country AS company_country
       FROM contacts ct JOIN companies c ON c.id = ct.company_id
       WHERE ct.id=$1`,
      [req.params.id]
    );
    if (!row) return res.status(404).json({ error: 'Not found' });
    res.json(row);
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ── POST /api/contacts ───────────────────────────────────────────────────────
// is_primary: true → este pasa a ser el principal y el anterior queda como contacto normal
router.post('/', async (req, res) => {
  try {
    const f = req.body;
    if (!f.company_id) return res.status(400).json({ error: 'company_id requerido' });
    const makePrimary = f.is_primary === true;

    const row = await withTx(async (c) => {
      if (makePrimary) {
        await c.query('UPDATE contacts SET is_primary=false WHERE company_id=$1 AND is_primary', [f.company_id]);
      }
      const r = await c.query(
        `INSERT INTO contacts
           (company_id, name, title, phone, email, linkedin, instagram, whatsapp, notes, is_primary)
         VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10) RETURNING *`,
        [f.company_id, f.name, f.title, f.phone, f.email,
         f.linkedin, f.instagram, f.whatsapp, f.notes, makePrimary]
      );
      return r.rows[0];
    });
    res.status(201).json(row);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── PUT /api/contacts/:id ────────────────────────────────────────────────────
// Actualiza los datos del contacto. is_primary solo se respeta cuando es true
// (para quitar la marca de principal se designa a otro contacto como principal).
// Si llega company_id distinto al actual, el contacto se mueve a esa empresa
// (y pierde la marca de principal, salvo que se pida is_primary=true).
router.put('/:id', async (req, res) => {
  try {
    const f  = req.body;
    const id = Number(req.params.id);
    const makePrimary = f.is_primary === true;

    const row = await withTx(async (c) => {
      const cur = await c.query('SELECT company_id FROM contacts WHERE id=$1 FOR UPDATE', [id]);
      if (!cur.rows[0]) return null;
      const target = f.company_id ? Number(f.company_id) : cur.rows[0].company_id;
      if (!Number.isInteger(target)) return 'BAD_COMPANY';
      const moved = target !== cur.rows[0].company_id;
      if (moved) {
        const ok = await c.query('SELECT 1 FROM companies WHERE id=$1', [target]);
        if (!ok.rows[0]) return 'BAD_COMPANY';
      }
      if (makePrimary) {
        await c.query(
          'UPDATE contacts SET is_primary=false WHERE company_id=$1 AND id<>$2 AND is_primary',
          [target, id]
        );
      }
      const r = await c.query(
        `UPDATE contacts SET
           name=$1, title=$2, phone=$3, email=$4,
           linkedin=$5, instagram=$6, whatsapp=$7, notes=$8,
           company_id=$11,
           is_primary = CASE WHEN $9::boolean THEN true WHEN $12::boolean THEN false ELSE is_primary END
         WHERE id=$10 RETURNING *`,
        [f.name, f.title, f.phone, f.email,
         f.linkedin, f.instagram, f.whatsapp, f.notes,
         makePrimary, id, target, moved]
      );
      return r.rows[0];
    });
    if (row === 'BAD_COMPANY') return res.status(400).json({ error: 'Empresa no válida' });
    if (!row) return res.status(404).json({ error: 'Not found' });
    res.json(row);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── PATCH /api/contacts/:id/primary — convertir en contacto principal ────────
router.patch('/:id/primary', async (req, res) => {
  try {
    const id = Number(req.params.id);
    if (!Number.isInteger(id)) return res.status(400).json({ error: 'ID no válido' });

    const row = await withTx(async (c) => {
      const cur = await c.query('SELECT company_id FROM contacts WHERE id=$1 FOR UPDATE', [id]);
      if (!cur.rows[0]) return null;
      await c.query(
        'UPDATE contacts SET is_primary=false WHERE company_id=$1 AND id<>$2 AND is_primary',
        [cur.rows[0].company_id, id]
      );
      const r = await c.query('UPDATE contacts SET is_primary=true WHERE id=$1 RETURNING *', [id]);
      return r.rows[0];
    });
    if (!row) return res.status(404).json({ error: 'Not found' });
    res.json(row);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── DELETE /api/contacts/:id ─────────────────────────────────────────────────
router.delete('/:id', async (req, res) => {
  try {
    await db.q('DELETE FROM contacts WHERE id=$1', [req.params.id]);
    res.json({ ok: true });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

module.exports = router;
