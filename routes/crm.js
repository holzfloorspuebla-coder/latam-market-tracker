// routes/crm.js — CRUD para top_customers
const express = require('express');
const router  = express.Router();
const db      = require('../db');
const { requireAuth, requireRole } = require('../middleware/auth');

// Todos los endpoints requieren auth
router.use(requireAuth);

// ── GET /api/crm  — lista (con filtros opcionales) ──────────────────────────
router.get('/', async (req, res) => {
  try {
    const { country, channel, q, limit = 200, offset = 0 } = req.query;
    const conditions = [];
    const params     = [];
    let   p          = 1;

    if (country) { conditions.push(`country ILIKE $${p++}`); params.push(country); }
    if (channel) { conditions.push(`sales_channels ILIKE $${p++}`); params.push(`%${channel}%`); }
    if (q)       { conditions.push(
      `(company_name ILIKE $${p} OR contact_name ILIKE $${p} OR contact_email ILIKE $${p} OR brands ILIKE $${p})`
    ); params.push(`%${q}%`); p++; }

    const where = conditions.length ? `WHERE ${conditions.join(' AND ')}` : '';
    params.push(Number(limit), Number(offset));

    const rows = await db.q(
      `SELECT * FROM top_customers ${where}
       ORDER BY company_name
       LIMIT $${p} OFFSET $${p+1}`,
      params
    );
    res.json(rows);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── GET /api/crm/:id ─────────────────────────────────────────────────────────
router.get('/:id', async (req, res) => {
  try {
    const row = await db.q1('SELECT * FROM top_customers WHERE id=$1', [req.params.id]);
    if (!row) return res.status(404).json({ error: 'Not found' });
    res.json(row);
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ── POST /api/crm ─────────────────────────────────────────────────────────────
router.post('/', requireRole('editor'), async (req, res) => {
  try {
    const f = req.body;
    const row = await db.q1(
      `INSERT INTO top_customers
         (company_name, phone, last_contact, country, city, state_region, postal_code,
          address1, address2, multi_site,
          contact_name, contact_title, contact_phone, contact_email,
          brands, website, sales_channels, supplier,
          annual_vol_m2, turnover_usd, todo_list, current_progress, notes)
       VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11,$12,$13,$14,$15,$16,$17,$18,$19,$20,$21,$22,$23)
       RETURNING *`,
      [f.company_name, f.phone, f.last_contact||null, f.country, f.city, f.state_region,
       f.postal_code, f.address1, f.address2, f.multi_site,
       f.contact_name, f.contact_title, f.contact_phone, f.contact_email,
       f.brands, f.website, f.sales_channels, f.supplier,
       f.annual_vol_m2, f.turnover_usd, f.todo_list, f.current_progress, f.notes]
    );
    res.status(201).json(row);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── PUT /api/crm/:id ──────────────────────────────────────────────────────────
router.put('/:id', requireRole('editor'), async (req, res) => {
  try {
    const f = req.body;
    const row = await db.q1(
      `UPDATE top_customers SET
         company_name=$1, phone=$2, last_contact=$3, country=$4, city=$5,
         state_region=$6, postal_code=$7, address1=$8, address2=$9, multi_site=$10,
         contact_name=$11, contact_title=$12, contact_phone=$13, contact_email=$14,
         brands=$15, website=$16, sales_channels=$17, supplier=$18,
         annual_vol_m2=$19, turnover_usd=$20, todo_list=$21, current_progress=$22, notes=$23
       WHERE id=$24
       RETURNING *`,
      [f.company_name, f.phone, f.last_contact||null, f.country, f.city,
       f.state_region, f.postal_code, f.address1, f.address2, f.multi_site,
       f.contact_name, f.contact_title, f.contact_phone, f.contact_email,
       f.brands, f.website, f.sales_channels, f.supplier,
       f.annual_vol_m2, f.turnover_usd, f.todo_list, f.current_progress, f.notes,
       req.params.id]
    );
    if (!row) return res.status(404).json({ error: 'Not found' });
    res.json(row);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── DELETE /api/crm/:id ───────────────────────────────────────────────────────
router.delete('/:id', requireRole('admin'), async (req, res) => {
  try {
    await db.q('DELETE FROM top_customers WHERE id=$1', [req.params.id]);
    res.json({ ok: true });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

module.exports = router;
