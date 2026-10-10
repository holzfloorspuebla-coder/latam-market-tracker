// routes/market.js
const router = require('express').Router();
const db     = require('../db');
const { requireAuth, requireRole } = require('../middleware/auth');

// GET /api/market/categories
router.get('/categories', requireAuth, async (req, res) => {
  try {
    res.json(await db.q('SELECT * FROM product_categories ORDER BY sort_order'));
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// GET /api/market?country=&year=&segment=
router.get('/', requireAuth, async (req, res) => {
  try {
    const { country, year, segment } = req.query;
    const params = [];
    const where  = [];
    if (country) { params.push(country);  where.push(`m.country_code = $${params.length}`); }
    if (year)    { params.push(+year);    where.push(`m.year = $${params.length}`); }
    if (segment) { params.push(segment);  where.push(`m.segment = $${params.length}`); }

    const rows = await db.q(
      `SELECT m.*, pc.name AS category_name, co.name AS country_name
       FROM market_data m
       JOIN product_categories pc ON pc.code = m.product_category
       JOIN countries co ON co.code = m.country_code
       ${where.length ? 'WHERE ' + where.join(' AND ') : ''}
       ORDER BY m.country_code, m.year, pc.sort_order`,
      params
    );
    res.json(rows);
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// GET /api/market/summary?year=
// Totales por país y categoría para el mapa
router.get('/summary', requireAuth, async (req, res) => {
  try {
    const year = req.query.year || new Date().getFullYear();
    const rows = await db.q(
      `SELECT m.country_code, m.product_category, pc.name AS category_name,
         SUM(m.volume_m2) AS total_m2,
         SUM(m.value_usd) AS total_usd
       FROM market_data m
       JOIN product_categories pc ON pc.code = m.product_category
       WHERE m.year = $1
       GROUP BY m.country_code, m.product_category, pc.name
       ORDER BY m.country_code, pc.sort_order`,
      [+year]
    );
    // Agrupar por país
    const out = {};
    for (const r of rows) {
      const cc = r.country_code;
      if (!out[cc]) out[cc] = { total_m2: 0, total_usd: 0, categories: {} };
      out[cc].categories[r.product_category] = {
        name:      r.category_name,
        volume_m2: Number(r.total_m2 || 0),
        value_usd: Number(r.total_usd || 0)
      };
      out[cc].total_m2  += Number(r.total_m2  || 0);
      out[cc].total_usd += Number(r.total_usd || 0);
    }
    res.json(out);
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// GET /api/market/history?country=&category=
// Evolución histórica de un país/categoría
router.get('/history', requireAuth, async (req, res) => {
  try {
    const { country, category } = req.query;
    if (!country) return res.status(400).json({ error: 'country requerido' });
    const params = [country];
    let extra = '';
    if (category) { params.push(category); extra = `AND m.product_category = $${params.length}`; }

    const rows = await db.q(
      `SELECT m.year, m.product_category, pc.name AS category_name,
         SUM(m.volume_m2) AS volume_m2,
         SUM(m.value_usd) AS value_usd
       FROM market_data m
       JOIN product_categories pc ON pc.code = m.product_category
       WHERE m.country_code = $1 ${extra}
       GROUP BY m.year, m.product_category, pc.name
       ORDER BY m.year, pc.sort_order`,
      params
    );
    res.json(rows);
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// POST /api/market
router.post('/', requireAuth, requireRole('admin','editor'), async (req, res) => {
  try {
    const { country_code, product_category, year, volume_m2, value_usd, segment, source, notes } = req.body;
    const row = await db.q1(
      `INSERT INTO market_data
         (country_code, product_category, year, volume_m2, value_usd, segment, source, notes, created_by)
       VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9)
       ON CONFLICT ON CONSTRAINT idx_market_data_unique
       DO UPDATE SET
         volume_m2=EXCLUDED.volume_m2, value_usd=EXCLUDED.value_usd,
         source=EXCLUDED.source, notes=EXCLUDED.notes, updated_at=now()
       RETURNING id`,
      [country_code, product_category, +year, volume_m2||null, value_usd||null,
       segment||null, source||null, notes||null, req.user.id]
    );
    res.json({ id: row.id });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// PUT /api/market/:id
router.put('/:id', requireAuth, requireRole('admin','editor'), async (req, res) => {
  try {
    const { volume_m2, value_usd, segment, source, notes } = req.body;
    await db.q(
      `UPDATE market_data SET volume_m2=$1, value_usd=$2, segment=$3, source=$4, notes=$5, updated_at=now()
       WHERE id=$6`,
      [volume_m2||null, value_usd||null, segment||null, source||null, notes||null, +req.params.id]
    );
    res.json({ ok: true });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// DELETE /api/market/:id
router.delete('/:id', requireAuth, requireRole('admin','editor'), async (req, res) => {
  try {
    await db.q('DELETE FROM market_data WHERE id = $1', [+req.params.id]);
    res.json({ ok: true });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

module.exports = router;
