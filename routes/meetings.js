// routes/meetings.js — Actas de reunión por empresa (exporta con la plantilla de BBL)
const express  = require('express');
const path     = require('path');
const router   = express.Router();
const db       = require('../db');
const ExcelJS  = require('exceljs');
const { requireAuth } = require('../middleware/auth');

router.use(requireAuth);

const TEMPLATE = path.join(__dirname, '..', 'templates', 'BBL_Templates.xlsx');
const SHEET_MEETING = 'Customer Meeting Minutes (EN)';

// pg devuelve las columnas DATE como objetos Date (hora local del servidor)
const d10 = v => {
  if (!v) return '';
  if (v instanceof Date) {
    const p = n => String(n).padStart(2, '0');
    return `${v.getFullYear()}-${p(v.getMonth() + 1)}-${p(v.getDate())}`;
  }
  return String(v).slice(0, 10);
};
const arr = v => (Array.isArray(v) ? v : JSON.parse(v || '[]'));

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

// ── helpers de plantilla ─────────────────────────────────────────────────────
function fitHeight(texts) {                  // altura aproximada según el texto
  const lines = texts.reduce((mx, [text, chars]) => {
    const l = String(text == null ? '' : text).split('\n')
      .reduce((a, seg) => a + Math.max(1, Math.ceil(seg.length / chars)), 0);
    return Math.max(mx, l);
  }, 1);
  return Math.max(15, lines * 14 + 6);
}

const STATUS_LIST = '"Not Started,In Progress,Completed,Delayed,Cancelled"';
const FORMAT_LIST = '"Online,On-site,Phone,Video,Other"';

// ── GET /api/meetings/:id/export — hoja nueva con el diseño exacto de la plantilla ──
// Se copian estilos, anchos, alturas y celdas combinadas de la plantilla a un libro NUEVO
// (no se reescribe el archivo de la plantilla, para que Excel lo abra sin reparaciones).
router.get('/:id/export', async (req, res) => {
  try {
    const m = await db.q1(
      `SELECT m.*, c.name AS company_name, c.country, c.city
       FROM meeting_minutes m JOIN companies c ON c.id = m.company_id
       WHERE m.id = $1`, [req.params.id]);
    if (!m) return res.status(404).json({ error: 'Not found' });
    const agenda  = arr(m.agenda);
    const actions = arr(m.action_items);

    const tpl = new ExcelJS.Workbook();
    try { await tpl.xlsx.readFile(TEMPLATE); }
    catch (e) { return res.status(500).json({ error: 'No encuentro la plantilla templates/BBL_Templates.xlsx en el servidor' }); }
    const src = tpl.getWorksheet(SHEET_MEETING);
    if (!src) return res.status(500).json({ error: `La plantilla no tiene la hoja "${SHEET_MEETING}"` });

    const wb = new ExcelJS.Workbook();
    wb.creator = 'BBL Floor LATAM';
    const ws = wb.addWorksheet(SHEET_MEETING, {
      views: [{ showGridLines: false, zoomScale: 85 }],
      pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
    });
    for (let c = 1; c <= 8; c++) ws.getColumn(c).width = src.getColumn(c).width || 9;

    // merges de la plantilla agrupados por fila (todos son de una sola fila)
    const mergesByRow = {};
    Object.keys(src._merges || {}).forEach(k => {
      const rg = src._merges[k].range || k;
      const mm = rg.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
      if (mm && mm[2] === mm[4]) (mergesByRow[+mm[2]] = mergesByRow[+mm[2]] || []).push([mm[1], mm[3]]);
    });

    let dr = 0;                                       // fila destino actual
    const copyRow = (tr) => {                         // copia una fila de la plantilla a la siguiente fila destino
      dr += 1;
      const sRow = src.getRow(tr);
      for (let c = 1; c <= 8; c++) {
        const sc = sRow.getCell(c), dc = ws.getCell(dr, c);
        const v = sc.value;
        dc.value = (v && typeof v === 'object' && !(v instanceof Date)) ? (v.richText ? v.richText.map(t => t.text).join('') : (v.result != null ? v.result : '')) : v;
        dc.style = JSON.parse(JSON.stringify(sc.style || {}));
      }
      (mergesByRow[tr] || []).forEach(([a, b]) => ws.mergeCells(`${a}${dr}:${b}${dr}`));
      ws.getRow(dr).height = sRow.height || 15;
      return dr;
    };
    const setv = (r, col, value, texts) => {
      const c = ws.getCell(`${col}${r}`);
      c.value = value == null ? '' : value;
      c.alignment = Object.assign({}, c.alignment || {}, { wrapText: true, vertical: 'top' });
    };
    const grow = (r, texts) => { const h = fitHeight(texts); if (h > (ws.getRow(r).height || 15)) ws.getRow(r).height = h; };

    // Encabezado (filas 1-8 de la plantilla)
    for (let tr = 1; tr <= 8; tr++) copyRow(tr);
    setv(2, 'B', m.meeting_no); setv(2, 'D', d10(m.meeting_date)); setv(2, 'F', m.meeting_time);
    const subj = m.subject ? `${m.company_name} — ${m.subject}` : m.company_name;
    setv(3, 'B', subj); setv(3, 'F', m.meeting_format);
    setv(4, 'B', [m.location, [m.city, m.country].filter(Boolean).join(', ')].filter(Boolean).join(' · '));
    setv(4, 'F', m.prepared_by);
    setv(5, 'B', m.our_attendees); setv(6, 'B', m.customer_attendees);
    grow(3, [[subj, 55]]); grow(5, [[m.our_attendees, 110]]); grow(6, [[m.customer_attendees, 110]]);
    ws.getCell('F3').dataValidation = { type: 'list', allowBlank: true, formulae: [FORMAT_LIST] };

    // I. Agenda
    const nA = Math.max(5, agenda.length);
    for (let i = 0; i < nA; i++) {
      const r = copyRow(9 + Math.min(i, 4));
      const a = agenda[i];
      setv(r, 'A', a ? i + 1 : i + 1);
      if (a) {
        setv(r, 'B', a.topic); setv(r, 'C', a.discussion); setv(r, 'D', a.customer); setv(r, 'E', a.conclusion);
        grow(r, [[a.topic, 14], [a.discussion, 20], [a.customer, 22], [a.conclusion, 64]]);
      }
    }
    // II. Conclusiones
    copyRow(14); const rc = copyRow(15);
    setv(rc, 'B', m.conclusions); grow(rc, [[m.conclusions, 120]]);
    // III. Acciones
    copyRow(16); copyRow(17);
    const nB = Math.max(5, actions.length);
    const firstAct = dr + 1;
    for (let i = 0; i < nB; i++) {
      const r = copyRow(18 + Math.min(i, 4));
      const a = actions[i];
      setv(r, 'A', i + 1);
      if (a) {
        setv(r, 'B', a.action); setv(r, 'D', a.responsible); setv(r, 'E', d10(a.due_date));
        setv(r, 'F', a.status); setv(r, 'G', a.remarks);
        grow(r, [[a.action, 40], [a.responsible, 26], [a.remarks, 32]]);
      }
      ws.getCell(`F${r}`).dataValidation = { type: 'list', allowBlank: true, formulae: [STATUS_LIST] };
    }
    const lastAct = dr;
    ws.addConditionalFormatting({
      ref: `F${firstAct}:F${lastAct}`,
      rules: [
        { type: 'cellIs', operator: 'equal', formulae: ['"Completed"'], priority: 1,
          style: { font: { color: { argb: 'FF006100' } }, fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFC6EFCE' } } } },
        { type: 'cellIs', operator: 'equal', formulae: ['"Delayed"'], priority: 2,
          style: { font: { color: { argb: 'FF9C6500' } }, fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFEB9C' } } } },
      ],
    });
    const rs = copyRow(23); setv(rs, 'B', m.completion_summary); grow(rs, [[m.completion_summary, 120]]);
    // IV. Nueva información
    copyRow(24); const rn = copyRow(25); setv(rn, 'B', m.new_info); grow(rn, [[m.new_info, 120]]);
    // V. Próxima reunión
    copyRow(26); const rx = copyRow(27);
    const next = [d10(m.next_meeting_date), m.next_meeting_loc, m.next_meeting_topics].filter(Boolean).join(' · ');
    setv(rx, 'B', next); grow(rx, [[next, 120]]);
    // VI. Firmas
    copyRow(28); const r1 = copyRow(29); const r2 = copyRow(30);
    setv(r1, 'B', [m.prepared_by, m.prepared_title].filter(Boolean).join(', ')); setv(r1, 'F', m.customer_signature);
    setv(r2, 'B', d10(m.sign_date)); setv(r2, 'F', m.reviewed_by);
    ws.pageSetup.printArea = `A1:H${dr}`;

    const slug = (m.company_name || 'empresa').replace(/[^a-zA-Z0-9]/g, '_').slice(0, 20);
    const buf  = await wb.xlsx.writeBuffer();           // se genera completo antes de responder
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="BBL_MeetingMinutes_${slug}_${d10(m.meeting_date) || 'acta'}.xlsx"`);
    res.setHeader('Content-Length', buf.length);
    res.end(Buffer.from(buf));
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

module.exports = router;
