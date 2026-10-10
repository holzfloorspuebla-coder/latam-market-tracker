// routes/competitors.js
const router = require('express').Router();
const db     = require('../db');
const { requireAuth, requireRole } = require('../middleware/auth');

async function audit(userId, action, entity, entityId, payload) {
  await db.q(
    'INSERT INTO audit_log (user_id,action,entity,entity_id,payload) VALUES ($1,$2,$3,$4,$5)',
    [userId, action, entity, entityId, JSON.stringify(payload)]
  );
}

// GET /api/competitors
router.get('/', requireAuth, async (req, res) => {
  try {
    const rows = await db.q(
      `SELECT c.*,
         COALESCE(
           json_agg(DISTINCT jsonb_build_object(
             'country_code', cp.country_code,
             'presence_type', cp.presence_type,
             'direct_presence', cp.direct_presence,
             'through_dealers', cp.through_dealers,
             'stock_in_country', cp.stock_in_country,
             'market_share', cp.market_share,
             'known_clients', cp.known_clients
           )) FILTER (WHERE cp.country_code IS NOT NULL), '[]'
         ) AS presence,
         COALESCE(
           json_agg(DISTINCT jsonb_build_object(
             'id', cpr.id,
             'product_category', cpr.product_category,
             'brand_name', cpr.brand_name,
             'price_usd_min', cpr.price_usd_min,
             'price_usd_max', cpr.price_usd_max,
             'notes', cpr.notes
           )) FILTER (WHERE cpr.id IS NOT NULL), '[]'
         ) AS products
       FROM competitors c
       LEFT JOIN competitor_presence cp ON cp.competitor_id = c.id
       LEFT JOIN competitor_products  cpr ON cpr.competitor_id = c.id
       WHERE ($1::boolean IS NULL OR c.active = $1)
       GROUP BY c.id
       ORDER BY c.name`,
      [req.query.active !== undefined ? req.query.active === 'true' : null]
    );
    res.json(rows);
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// GET /api/competitors/:id
router.get('/:id', requireAuth, async (req, res) => {
  try {
    const comp = await db.q1('SELECT * FROM competitors WHERE id = $1', [+req.params.id]);
    if (!comp) return res.status(404).json({ error: 'No encontrado' });
    const presence = await db.q('SELECT * FROM competitor_presence WHERE competitor_id = $1', [+req.params.id]);
    const products = await db.q('SELECT * FROM competitor_products  WHERE competitor_id = $1 ORDER BY product_category', [+req.params.id]);
    const projects = await db.q('SELECT * FROM competitor_projects  WHERE competitor_id = $1 ORDER BY year DESC', [+req.params.id]);
    res.json({ ...comp, presence, products, projects });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// POST /api/competitors
router.post('/', requireAuth, requireRole('admin','editor'), async (req, res) => {
  try {
    const { name, website, category, origin, notes } = req.body;
    const row = await db.q1(
      `INSERT INTO competitors (name, website, category, origin, notes)
       VALUES ($1,$2,$3,$4,$5) RETURNING id`,
      [name, website||null, category||null, origin||null, notes||null]
    );
    await audit(req.user.id, 'INSERT', 'competitors', row.id, req.body);
    res.json({ id: row.id });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// PUT /api/competitors/:id
router.put('/:id', requireAuth, requireRole('admin','editor'), async (req, res) => {
  try {
    const { name, website, category, origin, notes, active } = req.body;
    await db.q(
      `UPDATE competitors SET name=$1, website=$2, category=$3, origin=$4, notes=$5, active=$6
       WHERE id=$7`,
      [name, website||null, category||null, origin||null, notes||null, active !== false, +req.params.id]
    );
    await audit(req.user.id, 'UPDATE', 'competitors', +req.params.id, req.body);
    res.json({ ok: true });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// DELETE /api/competitors/:id
router.delete('/:id', requireAuth, requireRole('admin'), async (req, res) => {
  try {
    await db.q('DELETE FROM competitors WHERE id = $1', [+req.params.id]);
    await audit(req.user.id, 'DELETE', 'competitors', +req.params.id, {});
    res.json({ ok: true });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ── Presencia ─────────────────────────────────────────────────

// PUT /api/competitors/:id/presence/:country
router.put('/:id/presence/:country', requireAuth, requireRole('admin','editor'), async (req, res) => {
  try {
    const { presence_type, direct_presence, through_dealers, stock_in_country, market_share, known_clients, notes, snapshot_date } = req.body;
    const date = snapshot_date || new Date().toISOString().slice(0,7);
    await db.q(
      `INSERT INTO competitor_presence
         (competitor_id, country_code, snapshot_date, presence_type, direct_presence,
          through_dealers, stock_in_country, market_share, known_clients, notes)
       VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10)
       ON CONFLICT (competitor_id, country_code, snapshot_date)
       DO UPDATE SET
         presence_type=EXCLUDED.presence_type,
         direct_presence=EXCLUDED.direct_presence,
         through_dealers=EXCLUDED.through_dealers,
         stock_in_country=EXCLUDED.stock_in_country,
         market_share=EXCLUDED.market_share,
         known_clients=EXCLUDED.known_clients,
         notes=EXCLUDED.notes`,
      [+req.params.id, req.params.country, date, presence_type||null,
       direct_presence||false, through_dealers||false, stock_in_country||false,
       market_share||null, known_clients||null, notes||null]
    );
    res.json({ ok: true });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ── Productos ─────────────────────────────────────────────────

// POST /api/competitors/:id/products
router.post('/:id/products', requireAuth, requireRole('admin','editor'), async (req, res) => {
  try {
    const { product_category, brand_name, price_usd_min, price_usd_max, notes } = req.body;
    const row = await db.q1(
      `INSERT INTO competitor_products (competitor_id, product_category, brand_name, price_usd_min, price_usd_max, notes)
       VALUES ($1,$2,$3,$4,$5,$6) RETURNING id`,
      [+req.params.id, product_category, brand_name||null, price_usd_min||null, price_usd_max||null, notes||null]
    );
    res.json({ id: row.id });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// PUT /api/competitors/:id/products/:pid
router.put('/:id/products/:pid', requireAuth, requireRole('admin','editor'), async (req, res) => {
  try {
    const { product_category, brand_name, price_usd_min, price_usd_max, notes } = req.body;
    await db.q(
      `UPDATE competitor_products SET product_category=$1, brand_name=$2,
       price_usd_min=$3, price_usd_max=$4, notes=$5, updated_at=now()
       WHERE id=$6 AND competitor_id=$7`,
      [product_category, brand_name||null, price_usd_min||null, price_usd_max||null, notes||null, +req.params.pid, +req.params.id]
    );
    res.json({ ok: true });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// DELETE /api/competitors/:id/products/:pid
router.delete('/:id/products/:pid', requireAuth, requireRole('admin','editor'), async (req, res) => {
  try {
    await db.q('DELETE FROM competitor_products WHERE id=$1 AND competitor_id=$2', [+req.params.pid, +req.params.id]);
    res.json({ ok: true });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ── Proyectos ganados ─────────────────────────────────────────

// POST /api/competitors/:id/projects
router.post('/:id/projects', requireAuth, requireRole('admin','editor'), async (req, res) => {
  try {
    const { country_code, client_name, project_name, product_category, value_usd, area_m2, year, notes } = req.body;
    const row = await db.q1(
      `INSERT INTO competitor_projects
         (competitor_id, country_code, client_name, project_name, product_category, value_usd, area_m2, year, notes)
       VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9) RETURNING id`,
      [+req.params.id, country_code||null, client_name||null, project_name||null,
       product_category||null, value_usd||null, area_m2||null, year||null, notes||null]
    );
    res.json({ id: row.id });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// DELETE /api/competitors/:id/projects/:pid
router.delete('/:id/projects/:pid', requireAuth, requireRole('admin','editor'), async (req, res) => {
  try {
    await db.q('DELETE FROM competitor_projects WHERE id=$1 AND competitor_id=$2', [+req.params.pid, +req.params.id]);
    res.json({ ok: true });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

module.exports = router;
