// routes/companies.js — CRUD para companies + contactos asociados
const express = require('express');
const router  = express.Router();
const db      = require('../db');
const { requireAuth, requireRole } = require('../middleware/auth');

router.use(requireAuth);

// ── GET /api/companies — lista con filtros ───────────────────────────────────
router.get('/', async (req, res) => {
  try {
    const { country, channel, q, limit = 200, offset = 0 } = req.query;
    const conditions = [];
    const params     = [];
    let   p          = 1;

    if (country) { conditions.push(`country ILIKE $${p++}`); params.push(country); }
    if (channel) { conditions.push(`sales_channels ILIKE $${p++}`); params.push(`%${channel}%`); }
    if (q)       {
      conditions.push(`(name ILIKE $${p} OR brands ILIKE $${p} OR city ILIKE $${p})`);
      params.push(`%${q}%`); p++;
    }

    const where = conditions.length ? `WHERE ${conditions.join(' AND ')}` : '';
    params.push(Number(limit), Number(offset));

    const rows = await db.q(
      `SELECT c.*,
              (SELECT COUNT(*) FROM contacts ct WHERE ct.company_id = c.id) AS contact_count
       FROM companies c ${where}
       ORDER BY c.name
       LIMIT $${p} OFFSET $${p+1}`,
      params
    );
    res.json(rows);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── GET /api/companies/:id — ficha completa ──────────────────────────────────
router.get('/:id', async (req, res) => {
  try {
    const company = await db.q1('SELECT * FROM companies WHERE id=$1', [req.params.id]);
    if (!company) return res.status(404).json({ error: 'Not found' });
    const contacts = await db.q('SELECT * FROM contacts WHERE company_id=$1 ORDER BY name', [req.params.id]);
    res.json({ ...company, contacts });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ── POST /api/companies ──────────────────────────────────────────────────────
router.post('/', requireRole('editor'), async (req, res) => {
  try {
    const f = req.body;
    const row = await db.q1(
      `INSERT INTO companies
         (name, phone, country, city, state_region, postal_code, address1, multi_site,
          brands, website, sales_channels, supplier,
          annual_vol_m2, turnover_usd, last_contact,
          todo_list, current_progress, notes)
       VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11,$12,$13,$14,$15,$16,$17,$18)
       RETURNING *`,
      [f.name, f.phone, f.country, f.city, f.state_region, f.postal_code, f.address1, f.multi_site,
       f.brands, f.website, f.sales_channels, f.supplier,
       f.annual_vol_m2, f.turnover_usd, f.last_contact||null,
       f.todo_list, f.current_progress, f.notes]
    );
    res.status(201).json(row);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── PUT /api/companies/:id ───────────────────────────────────────────────────
router.put('/:id', requireRole('editor'), async (req, res) => {
  try {
    const f = req.body;
    const row = await db.q1(
      `UPDATE companies SET
         name=$1, phone=$2, country=$3, city=$4, state_region=$5, postal_code=$6,
         address1=$7, multi_site=$8, brands=$9, website=$10, sales_channels=$11,
         supplier=$12, annual_vol_m2=$13, turnover_usd=$14, last_contact=$15,
         todo_list=$16, current_progress=$17, notes=$18
       WHERE id=$19 RETURNING *`,
      [f.name, f.phone, f.country, f.city, f.state_region, f.postal_code,
       f.address1, f.multi_site, f.brands, f.website, f.sales_channels,
       f.supplier, f.annual_vol_m2, f.turnover_usd, f.last_contact||null,
       f.todo_list, f.current_progress, f.notes,
       req.params.id]
    );
    if (!row) return res.status(404).json({ error: 'Not found' });
    res.json(row);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── DELETE /api/companies/:id ────────────────────────────────────────────────
router.delete('/:id', requireRole('admin'), async (req, res) => {
  try {
    await db.q('DELETE FROM companies WHERE id=$1', [req.params.id]);
    res.json({ ok: true });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

module.exports = router;
