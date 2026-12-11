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

const d10 = v => (v ? String(v).slice(0, 10) : '');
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
// Inserta n filas vacías después de afterRow, copiando estilo y celdas combinadas de styleRow.
function insertRows(ws, afterRow, n, styleRow, mergedCols) {
  if (n <= 0) return;
  const heights = {};
  ws.eachRow({ includeEmpty: true }, (row, num) => { if (row.height) heights[num] = row.height; });
  const merges = Object.keys(ws._merges || {}).map(k => ws._merges[k].range || k);
  const below = merges.filter(m => parseInt(m.match(/\d+/)[0], 10) > afterRow);
  below.forEach(m => ws.unMergeCells(m));
  const styleSnap = [];
  ws.getRow(styleRow).eachCell({ includeEmpty: true }, (c, col) => styleSnap.push([col, JSON.parse(JSON.stringify(c.style || {}))]));
  ws.spliceRows(afterRow + 1, 0, ...Array.from({ length: n }, () => []));
  below.forEach(m => {
    const mm = m.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
    ws.mergeCells(`${mm[1]}${+mm[2] + n}:${mm[3]}${+mm[4] + n}`);
  });
  Object.keys(heights).forEach(k => { const num = +k; if (num > afterRow) ws.getRow(num + n).height = heights[k]; });
  for (let i = 1; i <= n; i++) {
    const r = afterRow + i;
    styleSnap.forEach(([col, st]) => { ws.getCell(r, col).style = st; });
    mergedCols.forEach(([a, b]) => ws.mergeCells(`${a}${r}:${b}${r}`));
    ws.getRow(r).height = heights[styleRow] || 15;
  }
}

function fit(ws, rowNum, texts) {            // altura aproximada según el texto
  let lines = 1;
  texts.forEach(([text, chars]) => {
    String(text || '').split('\n').forEach(seg => { lines += 0; });
    const l = String(text || '').split('\n').reduce((a, seg) => a + Math.max(1, Math.ceil(seg.length / chars)), 0);
    lines = Math.max(lines, l);
  });
  const h = Math.max(15, lines * 14 + 6);
  const cur = ws.getRow(rowNum).height || 15;
  if (h > cur) ws.getRow(rowNum).height = h;
}

function put(ws, addr, value) {
  const c = ws.getCell(addr);
  c.value = value == null ? '' : value;
  c.alignment = Object.assign({}, c.alignment, { wrapText: true, vertical: 'top' });
}

// ── GET /api/meetings/:id/export — rellena la plantilla de BBL ───────────────
router.get('/:id/export', async (req, res) => {
  try {
    const m = await db.q1(
      `SELECT m.*, c.name AS company_name, c.country, c.city
       FROM meeting_minutes m JOIN companies c ON c.id = m.company_id
       WHERE m.id = $1`, [req.params.id]);
    if (!m) return res.status(404).json({ error: 'Not found' });
    const agenda  = arr(m.agenda);
    const actions = arr(m.action_items);

    const wb = new ExcelJS.Workbook();
    try { await wb.xlsx.readFile(TEMPLATE); }
    catch (e) { return res.status(500).json({ error: 'No encuentro la plantilla templates/BBL_Templates.xlsx en el servidor' }); }
    wb.worksheets.slice().forEach(s => { if (s.name !== SHEET_MEETING) wb.removeWorksheet(s.id); });
    const ws = wb.getWorksheet(SHEET_MEETING);
    if (!ws) return res.status(500).json({ error: `La plantilla no tiene la hoja "${SHEET_MEETING}"` });

    // filas extra si hay más de 5 temas / acciones (plantilla: filas 9-13 y 18-22)
    const extraA = Math.max(0, agenda.length - 5);
    insertRows(ws, 13, extraA, 13, [['E', 'H']]);
    const extraB = Math.max(0, actions.length - 5);
    insertRows(ws, 22 + extraA, extraB, 22 + extraA, [['B', 'C'], ['G', 'H']]);
    const s = extraA, t = extraA + extraB;          // desplazamientos de filas

    // Encabezado
    put(ws, 'B2', m.meeting_no);  put(ws, 'D2', d10(m.meeting_date));  put(ws, 'F2', m.meeting_time);
    put(ws, 'B3', m.subject ? `${m.company_name} — ${m.subject}` : m.company_name);
    put(ws, 'F3', m.meeting_format);
    put(ws, 'B4', [m.location, [m.city, m.country].filter(Boolean).join(', ')].filter(Boolean).join(' · '));
    put(ws, 'F4', m.prepared_by);
    put(ws, 'B5', m.our_attendees);  put(ws, 'B6', m.customer_attendees);
    fit(ws, 5, [[m.our_attendees, 110]]); fit(ws, 6, [[m.customer_attendees, 110]]); fit(ws, 3, [[ws.getCell('B3').value, 55]]);

    // I. Agenda (filas 9..)
    agenda.forEach((a, i) => {
      const r = 9 + i;
      put(ws, `A${r}`, i + 1); put(ws, `B${r}`, a.topic); put(ws, `C${r}`, a.discussion);
      put(ws, `D${r}`, a.customer); put(ws, `E${r}`, a.conclusion);
      fit(ws, r, [[a.topic, 14], [a.discussion, 20], [a.customer, 22], [a.conclusion, 64]]);
    });
    // II. Conclusiones
    put(ws, `B${15 + s}`, m.conclusions); fit(ws, 15 + s, [[m.conclusions, 120]]);
    // III. Acciones (filas 18+s ..)
    actions.forEach((a, i) => {
      const r = 18 + s + i;
      put(ws, `A${r}`, i + 1); put(ws, `B${r}`, a.action); put(ws, `D${r}`, a.responsible);
      put(ws, `E${r}`, d10(a.due_date)); put(ws, `F${r}`, a.status); put(ws, `G${r}`, a.remarks);
      fit(ws, r, [[a.action, 40], [a.responsible, 26], [a.remarks, 32]]);
    });
    put(ws, `B${23 + t}`, m.completion_summary); fit(ws, 23 + t, [[m.completion_summary, 120]]);
    // IV. Nueva información
    put(ws, `B${25 + t}`, m.new_info); fit(ws, 25 + t, [[m.new_info, 120]]);
    // V. Próxima reunión
    const next = [d10(m.next_meeting_date), m.next_meeting_loc, m.next_meeting_topics].filter(Boolean).join(' · ');
    put(ws, `B${27 + t}`, next); fit(ws, 27 + t, [[next, 120]]);
    // VI. Firmas
    put(ws, `B${29 + t}`, [m.prepared_by, m.prepared_title].filter(Boolean).join(', '));
    put(ws, `F${29 + t}`, m.customer_signature);
    put(ws, `B${30 + t}`, d10(m.sign_date));
    put(ws, `F${30 + t}`, m.reviewed_by);
    if (ws.pageSetup && ws.pageSetup.printArea) ws.pageSetup.printArea = `A1:H${31 + t}`;

    const slug = (m.company_name || 'empresa').replace(/[^a-zA-Z0-9]/g, '_').slice(0, 20);
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="BBL_MeetingMinutes_${slug}_${d10(m.meeting_date) || 'acta'}.xlsx"`);
    await wb.xlsx.write(res);
    res.end();
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

module.exports = router;
