// routes/excel-sync.js — Exportar / importar el CRM en formato "Leads-Latin.xlsx"
const express = require('express');
const crypto  = require('crypto');
const ExcelJS = require('exceljs');
const db      = require('../db');
const { requireAuth } = require('../middleware/auth');

const router = express.Router();
router.use(requireAuth);

const STAGES = ['Prospect', 'Contact', 'Meeting', 'Proposal', 'Negotiation', 'Won', 'Lost'];
const HEADERS = ['Company Name', 'First Name', 'Last Name', 'Email', 'Mailing Country', 'City', 'State',
                 'Mobile Phone', 'Phone', 'WEBSITE', 'Notes', 'Status'];

// ── helpers ──────────────────────────────────────────────────────────────────
const norm = s => String(s == null ? '' : s).normalize('NFD').replace(/[̀-ͯ]/g, '')
  .toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
const digits = s => String(s == null ? '' : s).replace(/\D+/g, '');
const clean  = s => (s == null ? '' : String(s)).trim();

function cellText(v) {
  if (v == null) return '';
  if (typeof v === 'object') {
    if (v instanceof Date) return v.toISOString().slice(0, 10);
    if (v.text != null) return clean(v.text);                       // hyperlink
    if (v.richText) return clean(v.richText.map(t => t.text).join(''));
    if (v.result != null) return clean(v.result);                   // fórmula
    if (v.hyperlink) return clean(v.hyperlink);
    return '';
  }
  return clean(v);
}

function dice(a, b) {
  a = norm(a); b = norm(b);
  if (!a || !b) return 0;
  if (a === b) return 1;
  const bi = s => { const m = new Map(); for (let i = 0; i < s.length - 1; i++) { const g = s.substr(i, 2); m.set(g, (m.get(g) || 0) + 1); } return m; };
  const A = bi(a), B = bi(b); let inter = 0, tot = 0;
  A.forEach((n, g) => { tot += n; if (B.has(g)) inter += Math.min(n, B.get(g)); });
  B.forEach(n => { tot += n; });
  return tot ? (2 * inter) / tot : 0;
}

function sameVal(key, a, b) {
  if (key === 'phone' || key === 'cphone') return digits(a) === digits(b);
  if (key === 'website') return norm(String(a).replace(/^https?:\/\/(www\.)?/i, '')) === norm(String(b).replace(/^https?:\/\/(www\.)?/i, ''));
  return norm(a) === norm(b);
}

function stageOf(s) {
  const n = norm(s);
  return STAGES.find(x => norm(x) === n) || null;
}

// ── GET /api/excel/export ────────────────────────────────────────────────────
router.get('/export', async (req, res) => {
  try {
    const rows = await db.q(
      `SELECT c.id, c.name AS cname, c.country, c.city, c.state_region, c.phone AS cphone, c.website,
              c.notes AS cnotes, c.pipeline_stage,
              ct.name AS ctname, ct.email, ct.phone AS ctphone
         FROM companies c
         LEFT JOIN contacts ct ON ct.company_id = c.id
        ORDER BY c.name, ct.is_primary DESC NULLS LAST, ct.name`);
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Sheet1');
    ws.addRow(HEADERS);
    ws.getRow(1).font = { bold: true, name: 'Calibri' };
    ws.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD6E4F0' } };
    ws.columns = [32, 18, 18, 32, 16, 18, 18, 16, 16, 28, 40, 14].map(width => ({ width }));
    ws.views = [{ state: 'frozen', ySplit: 1 }];
    let lastId = null;
    for (const r of rows) {
      const parts = clean(r.ctname).split(/\s+/).filter(Boolean);
      const last  = parts.length > 1 ? parts.pop() : '';
      const first = parts.join(' ');
      const firstRowOfCompany = r.id !== lastId; lastId = r.id;
      ws.addRow([r.cname, first, last, r.email || '', r.country || '', r.city || '', r.state_region || '',
                 r.ctphone || '', r.cphone || '', r.website || '',
                 firstRowOfCompany ? (r.cnotes || '') : '', r.pipeline_stage || 'Prospect']);
    }
    ws.autoFilter = { from: 'A1', to: 'L1' };
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="Leads-Latin_${new Date().toISOString().slice(0, 10)}.xlsx"`);
    await wb.xlsx.write(res);
    res.end();
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── GET /api/excel/backup — respaldo completo + estatus por empresa ─────────
const cellVal = v => {
  if (v == null) return '';
  if (v instanceof Date) return isNaN(v) ? '' : v.toISOString().slice(0, 10);
  if (typeof v === 'object') return JSON.stringify(v);
  return v;
};
function sheetFromRows(wb, name, rows, firstCols) {
  const ws = wb.addWorksheet(name);
  const keys = [];
  rows.forEach(r => Object.keys(r).forEach(k => { if (!keys.includes(k)) keys.push(k); }));
  const first = (firstCols || []).filter(k => keys.includes(k));
  const cols = first.concat(keys.filter(k => !first.includes(k)));
  if (!cols.length) { ws.addRow(['(sin datos)']); return ws; }
  ws.addRow(cols);
  ws.getRow(1).font = { bold: true, name: 'Calibri' };
  ws.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD6E4F0' } };
  rows.forEach(r => ws.addRow(cols.map(k => {
    const v = cellVal(r[k]);
    return typeof v === 'string' && v.length > 32000 ? v.slice(0, 32000) : v;
  })));
  ws.columns = cols.map(k => ({ width: Math.min(40, Math.max(12, String(k).length + 4)) }));
  ws.views = [{ state: 'frozen', ySplit: 1 }];
  ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: cols.length } };
  return ws;
}
async function tableRows(table, order) {
  const ex = await db.q1('SELECT to_regclass($1) AS t', ['public.' + table]);
  if (!ex || !ex.t) return null;
  return db.q(`SELECT * FROM ${table}${order ? ' ORDER BY ' + order : ''}`);
}
const STAGE_COLORS = { Prospect: 'FFEDEDED', Contact: 'FFDDEBF7', Meeting: 'FFFFF2CC', Proposal: 'FFFCE4D6',
                       Negotiation: 'FFE4DFEC', Won: 'FFC6EFCE', Lost: 'FFFFC7CE' };

router.get('/backup', async (req, res) => {
  try {
    const wb = new ExcelJS.Workbook();
    const companies = (await tableRows('companies', 'name')) || [];
    const contacts  = (await tableRows('contacts', 'company_id, is_primary DESC NULLS LAST, name')) || [];
    const meetings  = (await tableRows('meeting_minutes', 'company_id, meeting_date DESC')) || [];
    const profiles  = await tableRows('customer_profiles', 'company_id');
    const projects  = await tableRows('projects', 'company_id');
    const activity  = await tableRows('activity_log', '1');

    // Hoja Empresas: todos los campos de la empresa + resumen de seguimiento
    const byCo = {}; const add = (m, id, v) => { (m[id] = m[id] || []).push(v); };
    const cts = {}, mts = {};
    contacts.forEach(c => add(cts, c.company_id, c));
    meetings.forEach(m => add(mts, m.company_id, m));
    const emp = companies.map(c => {
      const ct = cts[c.id] || [], mt = mts[c.id] || [];
      const prim = ct.find(x => x.is_primary) || ct[0];
      let pend = 0;
      mt.forEach(m => { try { pend += arr2(m.action_items).filter(a => a && a.status !== 'Completed').length; } catch (e) {} });
      const last = mt.length ? mt.map(m => cellVal(m.meeting_date)).sort().pop() : '';
      return Object.assign({
        empresa: c.name, fase_kanban: c.pipeline_stage || 'Prospect', pais: c.country || '',
        contacto_principal: prim ? prim.name : '', num_contactos: ct.length,
        num_actas: mt.length, ultima_reunion: last, acciones_pendientes: pend,
      }, c);
    });
    const wsE = sheetFromRows(wb, 'Empresas', emp, ['empresa', 'fase_kanban', 'pais', 'contacto_principal',
      'num_contactos', 'num_actas', 'ultima_reunion', 'acciones_pendientes']);
    wsE.getColumn(1).width = 34;
    wsE.eachRow((row, n) => {
      if (n === 1) return;
      const f = STAGE_COLORS[row.getCell(2).value];
      if (f) row.getCell(2).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: f } };
    });

    const nameOf = {}; companies.forEach(c => { nameOf[c.id] = c.name; });
    const withCo = rows => rows.map(r => Object.assign({ empresa: nameOf[r.company_id] || '' }, r));
    sheetFromRows(wb, 'Contactos', withCo(contacts), ['empresa', 'name']);
    if (projects)  sheetFromRows(wb, 'Proyectos', withCo(projects), ['empresa']);
    sheetFromRows(wb, 'Actas', withCo(meetings), ['empresa', 'meeting_no', 'meeting_date']);
    if (profiles)  sheetFromRows(wb, 'Encuestas', withCo(profiles), ['empresa']);
    if (activity)  sheetFromRows(wb, 'Actividad', activity, []);

    // Hoja Leads-Latin: mismo formato que "Exportar CRM"
    const rows = await db.q(
      `SELECT c.id, c.name AS cname, c.country, c.city, c.state_region, c.phone AS cphone, c.website,
              c.notes AS cnotes, c.pipeline_stage, ct.name AS ctname, ct.email, ct.phone AS ctphone
         FROM companies c LEFT JOIN contacts ct ON ct.company_id = c.id
        ORDER BY c.name, ct.is_primary DESC NULLS LAST, ct.name`);
    const wsL = wb.addWorksheet('Leads-Latin');
    wsL.addRow(HEADERS);
    wsL.getRow(1).font = { bold: true, name: 'Calibri' };
    wsL.getRow(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD6E4F0' } };
    wsL.columns = [32, 18, 18, 32, 16, 18, 18, 16, 16, 28, 40, 14].map(width => ({ width }));
    wsL.views = [{ state: 'frozen', ySplit: 1 }];
    let lastId = null;
    for (const r of rows) {
      const parts = clean(r.ctname).split(/\s+/).filter(Boolean);
      const last = parts.length > 1 ? parts.pop() : '';
      const first = parts.join(' ');
      const f1 = r.id !== lastId; lastId = r.id;
      wsL.addRow([r.cname, first, last, r.email || '', r.country || '', r.city || '', r.state_region || '',
                  r.ctphone || '', r.cphone || '', r.website || '', f1 ? (r.cnotes || '') : '', r.pipeline_stage || 'Prospect']);
    }
    wsL.autoFilter = { from: 'A1', to: 'L1' };

    const buf = await wb.xlsx.writeBuffer();
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="Respaldo_CRM_${new Date().toISOString().slice(0, 10)}.xlsx"`);
    res.end(Buffer.from(buf));
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});
function arr2(v) { return Array.isArray(v) ? v : JSON.parse(v || '[]'); }

// ── Importación: plan en memoria (30 min) ────────────────────────────────────
const PLANS = new Map();
setInterval(() => { const t = Date.now(); PLANS.forEach((p, k) => { if (t - p.at > 30 * 60 * 1000) PLANS.delete(k); }); }, 5 * 60 * 1000).unref();

const COMPANY_FIELDS = [
  ['phone', 'Teléfono (empresa)'], ['country', 'País'], ['city', 'Ciudad'],
  ['state_region', 'Estado'], ['website', 'Website'], ['pipeline_stage', 'Status'],
];
const CONTACT_FIELDS = [['email', 'Email'], ['phone', 'Móvil']];

// POST /api/excel/import/preview  (cuerpo = archivo .xlsx en binario)
router.post('/import/preview', express.raw({ type: '*/*', limit: '10mb' }), async (req, res) => {
  try {
    if (!Buffer.isBuffer(req.body) || !req.body.length) return res.status(400).json({ error: 'No llegó ningún archivo' });
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.load(req.body);
    const ws = wb.worksheets[0];
    if (!ws) return res.status(400).json({ error: 'El Excel no tiene hojas' });

    const col = {};
    ws.getRow(1).eachCell((cell, n) => { col[norm(cellText(cell.value))] = n; });
    if (!col['company name']) return res.status(400).json({ error: 'No encuentro la columna "Company Name" en la fila 1' });
    const get = (row, h) => col[norm(h)] ? cellText(row.getCell(col[norm(h)]).value) : '';

    // 1) agrupar filas por empresa (nombre normalizado)
    const groups = new Map(); const warnings = [];
    ws.eachRow((row, n) => {
      if (n === 1) return;
      const name = get(row, 'Company Name');
      if (!name) return;
      const key = norm(name);
      if (!groups.has(key)) groups.set(key, { name, c: {}, contacts: [], notes: [], rows: [] });
      const g = groups.get(key);
      g.rows.push(n);
      const set = (f, v) => { if (v && !g.c[f]) g.c[f] = v; };
      set('country', get(row, 'Mailing Country')); set('city', get(row, 'City'));
      set('state_region', get(row, 'State')); set('phone', get(row, 'Phone')); set('website', get(row, 'WEBSITE'));
      const st = get(row, 'Status');
      if (st) { const s = stageOf(st); if (s) { if (!g.c.pipeline_stage) g.c.pipeline_stage = s; } else warnings.push(`Fila ${n}: Status "${st}" no es una fase válida (se ignora)`); }
      const note = get(row, 'Notes');
      if (note && !g.notes.some(x => norm(x) === norm(note))) g.notes.push(note);
      const cname = [get(row, 'First Name'), get(row, 'Last Name')].filter(Boolean).join(' ');
      const email = get(row, 'Email'), phone = get(row, 'Mobile Phone');
      if (cname || email || phone) g.contacts.push({ name: cname, email, phone });
    });

    // 2) comparar con el CRM
    const companies = await db.q(`SELECT id, name, phone, country, city, state_region, website, notes, pipeline_stage FROM companies`);
    const contactsDb = await db.q(`SELECT id, company_id, name, email, phone FROM contacts`);
    const byCompany = {}; contactsDb.forEach(c => (byCompany[c.company_id] = byCompany[c.company_id] || []).push(c));

    const plan = []; let i = 0;
    for (const g of groups.values()) {
      let best = null, bestScore = 0;
      for (const c of companies) { const s = dice(g.name, c.name); if (s > bestScore) { bestScore = s; best = c; } }
      const item = { i: i++, name: g.name, rows: g.rows, excel: g.c, notes: g.notes, contacts: g.contacts, kind: 'new', score: 0,
                     fills: [], conflicts: [], newContacts: [], noteNew: false, crmName: null, companyId: null };
      if (best && bestScore >= 0.7) {
        item.score = Math.round(bestScore * 100) / 100; item.crmName = best.name; item.companyId = best.id;
        for (const [f, label] of COMPANY_FIELDS) {
          const ev = g.c[f]; if (!ev) continue;
          let cv = clean(best[f]);
          if (f === 'pipeline_stage' && cv === 'Prospect') cv = '';           // 'Prospect' es el valor por defecto
          if (!cv) item.fills.push({ key: f, label, excel: ev });
          else if (!sameVal(f, cv, ev)) item.conflicts.push({ key: f, label, crm: clean(best[f]), excel: ev });
        }
        const existing = byCompany[best.id] || [];
        g.contacts.forEach((ct, ci) => {
          const m = existing.find(x => (ct.email && norm(x.email) === norm(ct.email)) || (ct.name && norm(x.name) === norm(ct.name)));
          if (!m) { item.newContacts.push({ ci, name: ct.name || ct.email || ct.phone, email: ct.email, phone: ct.phone }); return; }
          for (const [f, label] of CONTACT_FIELDS) {
            const ev = ct[f]; if (!ev) continue; const cv = clean(m[f]);
            const lab = `${label} — ${m.name}`;
            if (!cv) item.fills.push({ key: `ct:${m.id}:${f}`, label: lab, excel: ev, contactId: m.id, field: f });
            else if (!sameVal(f, cv, ev)) item.conflicts.push({ key: `ct:${m.id}:${f}`, label: lab, crm: cv, excel: ev, contactId: m.id, field: f });
          }
        });
        const crmNotes = norm(best.notes);
        item.noteNew = g.notes.some(n => !crmNotes.includes(norm(n)));
        const hasWork = item.fills.length || item.newContacts.length || item.noteNew || item.conflicts.length;
        item.kind = (item.score < 1 || item.conflicts.length) ? 'ask' : (hasWork ? 'fill' : 'same');
      } else {
        item.newContacts = g.contacts.map((ct, ci) => ({ ci, name: ct.name || ct.email || ct.phone, email: ct.email, phone: ct.phone }));
      }
      plan.push(item);
    }

    const planId = crypto.randomBytes(12).toString('hex');
    PLANS.set(planId, { at: Date.now(), plan });
    const count = k => plan.filter(p => p.kind === k).length;
    res.json({
      planId, totalRows: ws.rowCount - 1, warnings,
      summary: { new: count('new'), fill: count('fill'), ask: count('ask'), same: count('same') },
      items: plan.filter(p => p.kind !== 'same'),
    });
  } catch (e) { console.error(e); res.status(500).json({ error: 'No pude leer el Excel: ' + e.message }); }
});

// POST /api/excel/import/apply  { planId, matches:{i:'same'|'different'}, fields:{"i|key":'crm'|'excel'} }
router.post('/import/apply', async (req, res) => {
  const stored = PLANS.get(req.body && req.body.planId);
  if (!stored) return res.status(410).json({ error: 'La vista previa expiró. Vuelve a subir el archivo.' });
  const matches = req.body.matches || {}, fields = req.body.fields || {};
  const today = new Date().toISOString().slice(0, 10);
  const out = { created: 0, updated: 0, contactsCreated: 0, notesAdded: 0 };
  const client = await db.connect();
  try {
    await client.query('BEGIN');

    const addNotes = async (id, notes) => {
      const cur = (await client.query('SELECT notes FROM companies WHERE id=$1', [id])).rows[0];
      let txt = cur && cur.notes ? cur.notes : ''; const have = norm(txt); let added = false;
      for (const n of notes) {
        if (have.includes(norm(n))) continue;
        txt = (txt ? txt + '\n\n' : '') + `[Importado ${today}] ${n}`; added = true;
      }
      if (added) { await client.query('UPDATE companies SET notes=$1 WHERE id=$2', [txt, id]); out.notesAdded++; }
    };
    const insContacts = async (companyId, list, makeFirstPrimary) => {
      let first = makeFirstPrimary;
      for (const ct of list) {
        await client.query(
          `INSERT INTO contacts (company_id, name, email, phone, is_primary) VALUES ($1,$2,$3,$4,$5)`,
          [companyId, ct.name || ct.email || ct.phone || '(sin nombre)', ct.email || null, ct.phone || null, first]);
        first = false; out.contactsCreated++;
      }
    };
    const createCompany = async (it) => {
      const e = it.excel;
      const r = (await client.query(
        `INSERT INTO companies (name, phone, country, city, state_region, website, pipeline_stage)
         VALUES ($1,$2,$3,$4,$5,$6,$7) RETURNING id`,
        [it.name, e.phone || null, e.country || null, e.city || null, e.state_region || null, e.website || null, e.pipeline_stage || 'Prospect'])).rows[0];
      await insContacts(r.id, it.contacts, true);
      if (it.notes.length) await addNotes(r.id, it.notes);
      out.created++;
    };

    for (const it of stored.plan) {
      if (it.kind === 'same') continue;
      if (it.kind === 'new') { await createCompany(it); continue; }
      if (it.kind === 'ask' && matches[it.i] === 'different') { await createCompany(it); continue; }

      // misma empresa → rellenar vacíos + conflictos elegidos "excel"
      let touched = false;
      const upd = async (table, id, field, value) => {
        await client.query(`UPDATE ${table} SET ${field}=$1 WHERE id=$2`, [value, id]); touched = true;
      };
      const chosen = [...it.fills, ...it.conflicts.filter(c => fields[`${it.i}|${c.key}`] === 'excel')];
      for (const f of chosen) {
        if (f.contactId) { if (['email', 'phone'].includes(f.field)) await upd('contacts', f.contactId, f.field, f.excel); }
        else if (COMPANY_FIELDS.some(x => x[0] === f.key)) await upd('companies', it.companyId, f.key, f.excel);
      }
      if (it.newContacts.length) await insContacts(it.companyId, it.newContacts.map(nc => it.contacts[nc.ci]), false), touched = true;
      if (it.noteNew) await addNotes(it.companyId, it.notes);
      if (touched) out.updated++;
    }
    await client.query('COMMIT');
    PLANS.delete(req.body.planId);
    res.json({ ok: true, ...out });
  } catch (e) {
    await client.query('ROLLBACK').catch(() => {});
    console.error(e); res.status(500).json({ error: 'Error al importar (no se guardó nada): ' + e.message });
  } finally { client.release(); }
});

module.exports = router;
