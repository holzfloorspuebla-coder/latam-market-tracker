// routes/pipeline.js — cambia SOLO la fase del pipeline (Kanban)
// PATCH /api/pipeline/company/:id   { pipeline_stage }
// PATCH /api/pipeline/project/:id   { pipeline_stage }
const router = require('express').Router();
const db     = require('../db');
const { requireAuth } = require('../middleware/auth');

router.use(requireAuth);

const STAGES = ['Prospect', 'Contact', 'Meeting', 'Proposal', 'Negotiation', 'Won', 'Lost'];
// Lista blanca: el nombre de tabla nunca viene del cliente
const TABLES = { company: 'companies', project: 'projects' };

router.patch('/:entity/:id', async (req, res) => {
  try {
    const table = TABLES[req.params.entity];
    if (!table) return res.status(400).json({ error: 'Entidad no válida' });

    const stage = req.body && req.body.pipeline_stage;
    if (!STAGES.includes(stage)) return res.status(400).json({ error: 'Fase no válida' });

    const id = Number(req.params.id);
    if (!Number.isInteger(id)) return res.status(400).json({ error: 'ID no válido' });

    const row = await db.q1(
      `UPDATE ${table} SET pipeline_stage = $1 WHERE id = $2 RETURNING id, pipeline_stage`,
      [stage, id]
    );
    if (!row) return res.status(404).json({ error: 'No encontrado' });
    res.json(row);
  } catch (e) {
    console.error(e);
    res.status(500).json({ error: e.message });
  }
});

module.exports = router;
