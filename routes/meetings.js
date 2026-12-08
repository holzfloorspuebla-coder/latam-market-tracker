// routes/meetings.js — Actas de reunión por empresa
const express  = require('express');
const router   = express.Router();
const db       = require('../db');
const ExcelJS  = require('exceljs');
const { requireAuth } = require('../middleware/auth');

router.use(requireAuth);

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
    const row = await db.q1(
      `INSERT INTO meeting_minutes
         (company_id, meeting_date, location, agenda, conclusions,
          action_items, new_info, next_meeting_date, next_meeting_loc,
          prepared_by, prepared_title)
       VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11)
       RETURNING *`,
      [
        f.company_id,
        f.meeting_date,
        f.location     || null,
        JSON.stringify(f.agenda       || []),
        f.conclusions  || null,
        JSON.stringify(f.action_items || []),
        f.new_info     || null,
        f.next_meeting_date || null,
        f.next_meeting_loc  || null,
        f.prepared_by  || null,
        f.prepared_title || null,
      ]
    );
    res.status(201).json(row);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── PUT /api/meetings/:id ────────────────────────────────────────────────────
router.put('/:id', async (req, res) => {
  try {
    const f = req.body;
    const row = await db.q1(
      `UPDATE meeting_minutes SET
         meeting_date=$1, location=$2, agenda=$3, conclusions=$4,
         action_items=$5, new_info=$6, next_meeting_date=$7,
         next_meeting_loc=$8, prepared_by=$9, prepared_title=$10
       WHERE id=$11 RETURNING *`,
      [
        f.meeting_date,
        f.location     || null,
        JSON.stringify(f.agenda       || []),
        f.conclusions  || null,
        JSON.stringify(f.action_items || []),
        f.new_info     || null,
        f.next_meeting_date || null,
        f.next_meeting_loc  || null,
        f.prepared_by  || null,
        f.prepared_title || null,
        req.params.id,
      ]
    );
    if (!row) return res.status(404).json({ error: 'Not found' });
    res.json(row);
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ── DELETE /api/meetings/:id ─────────────────────────────────────────────────
router.delete('/:id', async (req, res) => {
  try {
    await db.q('DELETE FROM meeting_minutes WHERE id=$1', [req.params.id]);
    res.json({ ok: true });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ── GET /api/meetings/:id/export — Excel bilingüe EN + CN ───────────────────
router.get('/:id/export', async (req, res) => {
  try {
    const m = await db.q1(
      `SELECT m.*, c.name AS company_name, c.country, c.city
       FROM meeting_minutes m
       JOIN companies c ON c.id = m.company_id
       WHERE m.id = $1`,
      [req.params.id]
    );
    if (!m) return res.status(404).json({ error: 'Not found' });

    const agenda      = Array.isArray(m.agenda)       ? m.agenda       : JSON.parse(m.agenda       || '[]');
    const actionItems = Array.isArray(m.action_items) ? m.action_items : JSON.parse(m.action_items || '[]');

    const wb = new ExcelJS.Workbook();
    wb.creator = 'BBL Floor LATAM';
    wb.created  = new Date();

    // ── Paleta ──────────────────────────────────────────────────────────────
    const C = {
      header:    '1F3864',   // azul marino BBL
      subheader: '2F5496',
      accent:    'BDD7EE',   // azul claro
      label:     'D6E4F0',
      white:     'FFFFFF',
      gray:      'F2F2F2',
      border:    '8EA9C1',
      text:      '1A1A2E',
    };

    function applyBorder(cell) {
      cell.border = {
        top:    { style:'thin', color:{ argb: C.border } },
        bottom: { style:'thin', color:{ argb: C.border } },
        left:   { style:'thin', color:{ argb: C.border } },
        right:  { style:'thin', color:{ argb: C.border } },
      };
    }

    function headerCell(cell, value, opts = {}) {
      cell.value = value;
      cell.font  = { name:'Calibri', bold:true, color:{ argb: C.white }, size: opts.size||11 };
      cell.fill  = { type:'pattern', pattern:'solid', fgColor:{ argb: opts.bg || C.header } };
      cell.alignment = { horizontal: opts.h||'center', vertical:'middle', wrapText:true };
      applyBorder(cell);
    }

    function labelCell(cell, value) {
      cell.value = value;
      cell.font  = { name:'Calibri', bold:true, color:{ argb: C.text }, size:10 };
      cell.fill  = { type:'pattern', pattern:'solid', fgColor:{ argb: C.label } };
      cell.alignment = { horizontal:'left', vertical:'middle', wrapText:true };
      applyBorder(cell);
    }

    function dataCell(cell, value) {
      cell.value = value || '';
      cell.font  = { name:'Calibri', size:10, color:{ argb: C.text } };
      cell.fill  = { type:'pattern', pattern:'solid', fgColor:{ argb: C.white } };
      cell.alignment = { horizontal:'left', vertical:'middle', wrapText:true };
      applyBorder(cell);
    }

    // ════════════════════════════════════════════════════════════════════════
    // Función para construir una hoja (EN o CN)
    // ════════════════════════════════════════════════════════════════════════
    function buildSheet(sheetName, L) {
      const ws = wb.addWorksheet(sheetName, { views:[{ state:'frozen', ySplit:5 }] });
      ws.properties.defaultRowHeight = 20;

      // Columnas
      ws.columns = [
        { key:'A', width:5  },
        { key:'B', width:40 },
        { key:'C', width:55 },
      ];

      // ── Fila 1: Título principal ─────────────────────────────────────────
      ws.mergeCells('A1:C1');
      headerCell(ws.getCell('A1'), L.title, { size:14 });
      ws.getRow(1).height = 30;

      // ── Fila 2: Empresa y fecha ──────────────────────────────────────────
      ws.mergeCells('A2:B2');
      labelCell(ws.getCell('A2'), L.company + ': ' + m.company_name);
      dataCell(ws.getCell('C2'), m.company_name);
      ws.getRow(2).height = 22;

      ws.mergeCells('A3:B3');
      labelCell(ws.getCell('A3'), L.meeting_date + ': ' + (m.meeting_date ? String(m.meeting_date).slice(0,10) : ''));
      dataCell(ws.getCell('C3'), L.location + ': ' + (m.location || '—'));
      ws.getRow(3).height = 22;

      ws.mergeCells('A4:C4');
      labelCell(ws.getCell('A4'), L.location_country + ': ' + [m.city, m.country].filter(Boolean).join(', '));
      ws.getRow(4).height = 20;

      let r = 5;

      // ── Agenda y discusión ───────────────────────────────────────────────
      ws.mergeCells(`A${r}:C${r}`);
      headerCell(ws.getCell(`A${r}`), L.agenda_title, { bg: C.subheader });
      ws.getRow(r).height = 22; r++;

      // Header de columnas
      headerCell(ws.getCell(`A${r}`), '#',         { bg: C.accent, h:'center' });
      ws.getCell(`A${r}`).font = { name:'Calibri', bold:true, color:{ argb: C.text }, size:10 };
      headerCell(ws.getCell(`B${r}`), L.topic,     { bg: C.accent, h:'left'   });
      ws.getCell(`B${r}`).font = { name:'Calibri', bold:true, color:{ argb: C.text }, size:10 };
      headerCell(ws.getCell(`C${r}`), L.discussion,{ bg: C.accent, h:'left'   });
      ws.getCell(`C${r}`).font = { name:'Calibri', bold:true, color:{ argb: C.text }, size:10 };
      ws.getRow(r).height = 20; r++;

      (agenda.length ? agenda : [{ topic:'', discussion:'' }]).forEach((a, i) => {
        dataCell(ws.getCell(`A${r}`), i + 1);
        ws.getCell(`A${r}`).alignment = { horizontal:'center', vertical:'middle' };
        dataCell(ws.getCell(`B${r}`), a.topic      || '');
        dataCell(ws.getCell(`C${r}`), a.discussion || '');
        ws.getRow(r).height = 36; r++;
      });

      // ── Conclusiones ─────────────────────────────────────────────────────
      ws.mergeCells(`A${r}:C${r}`);
      headerCell(ws.getCell(`A${r}`), L.conclusions_title, { bg: C.subheader });
      ws.getRow(r).height = 22; r++;

      ws.mergeCells(`A${r}:C${r}`);
      dataCell(ws.getCell(`A${r}`), m.conclusions || '');
      ws.getRow(r).height = 54; r++;

      // ── Puntos de acción ─────────────────────────────────────────────────
      ws.mergeCells(`A${r}:C${r}`);
      headerCell(ws.getCell(`A${r}`), L.action_title, { bg: C.subheader });
      ws.getRow(r).height = 22; r++;

      // Header columnas acción
      ws.mergeCells(`A${r}:B${r}`);
      headerCell(ws.getCell(`A${r}`), L.action_col,      { bg: C.accent, h:'left' });
      ws.getCell(`A${r}`).font = { name:'Calibri', bold:true, color:{ argb: C.text }, size:10 };
      headerCell(ws.getCell(`C${r}`), L.responsible_col, { bg: C.accent, h:'left' });
      ws.getCell(`C${r}`).font = { name:'Calibri', bold:true, color:{ argb: C.text }, size:10 };
      ws.getRow(r).height = 20; r++;

      (actionItems.length ? actionItems : [{ action:'', responsible:'', due_date:'' }]).forEach(a => {
        ws.mergeCells(`A${r}:B${r}`);
        dataCell(ws.getCell(`A${r}`), a.action || '');
        dataCell(ws.getCell(`C${r}`), [a.responsible, a.due_date ? String(a.due_date).slice(0,10) : ''].filter(Boolean).join(' · ') || '');
        ws.getRow(r).height = 28; r++;
      });

      // ── Nueva información ─────────────────────────────────────────────────
      ws.mergeCells(`A${r}:C${r}`);
      headerCell(ws.getCell(`A${r}`), L.new_info_title, { bg: C.subheader });
      ws.getRow(r).height = 22; r++;

      ws.mergeCells(`A${r}:C${r}`);
      dataCell(ws.getCell(`A${r}`), m.new_info || '');
      ws.getRow(r).height = 54; r++;

      // ── Próxima reunión ──────────────────────────────────────────────────
      ws.mergeCells(`A${r}:C${r}`);
      headerCell(ws.getCell(`A${r}`), L.next_meeting_title, { bg: C.subheader });
      ws.getRow(r).height = 22; r++;

      ws.mergeCells(`A${r}:B${r}`);
      labelCell(ws.getCell(`A${r}`), L.next_date + ': ' + (m.next_meeting_date ? String(m.next_meeting_date).slice(0,10) : '—'));
      dataCell(ws.getCell(`C${r}`), L.next_location + ': ' + (m.next_meeting_loc || '—'));
      ws.getRow(r).height = 22; r++;

      // ── Firma ─────────────────────────────────────────────────────────────
      r++;
      ws.mergeCells(`A${r}:C${r}`);
      headerCell(ws.getCell(`A${r}`), L.sign_title, { bg: C.subheader });
      ws.getRow(r).height = 22; r++;

      ws.mergeCells(`A${r}:B${r}`);
      labelCell(ws.getCell(`A${r}`), L.prepared_by + ': ' + (m.prepared_by    || ''));
      dataCell(ws.getCell(`C${r}`), L.prepared_title_lbl + ': ' + (m.prepared_title || ''));
      ws.getRow(r).height = 22;

      return ws;
    }

    // ── Labels EN ────────────────────────────────────────────────────────────
    const EN = {
      title:            'BBL Floor — Customer Meeting Minutes',
      company:          'Company',
      meeting_date:     'Meeting Date',
      location:         'Location',
      location_country: 'City / Country',
      agenda_title:     'AGENDA & DISCUSSION',
      topic:            'Topic',
      discussion:       'Discussion / Notes',
      conclusions_title:'CONCLUSIONS',
      action_title:     'ACTION ITEMS',
      action_col:       'Action',
      responsible_col:  'Responsible · Due Date',
      new_info_title:   'NEW INFORMATION',
      next_meeting_title:'NEXT MEETING',
      next_date:        'Tentative Date',
      next_location:    'Location',
      sign_title:       'SIGN-OFF',
      prepared_by:      'Prepared by',
      prepared_title_lbl:'Title',
    };

    // ── Labels CN ────────────────────────────────────────────────────────────
    const CN = {
      title:            'BBL地板 — 客户会议纪要',
      company:          '公司',
      meeting_date:     '会议日期',
      location:         '地点',
      location_country: '城市 / 国家',
      agenda_title:     '议程与讨论',
      topic:            '主题',
      discussion:       '讨论 / 备注',
      conclusions_title:'结论',
      action_title:     '行动计划',
      action_col:       '行动',
      responsible_col:  '负责人 · 截止日期',
      new_info_title:   '新信息',
      next_meeting_title:'下次会议',
      next_date:        '初步日期',
      next_location:    '地点',
      sign_title:       '签字确认',
      prepared_by:      '准备人',
      prepared_title_lbl:'职位',
    };

    buildSheet('EN', EN);
    buildSheet('CN', CN);

    // ── Enviar archivo ────────────────────────────────────────────────────────
    const dateStr   = m.meeting_date ? String(m.meeting_date).slice(0,10) : 'acta';
    const compSlug  = (m.company_name || 'empresa').replace(/[^a-zA-Z0-9]/g, '_').slice(0,20);
    const filename  = `BBL_MeetingMinutes_${compSlug}_${dateStr}.xlsx`;

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
    await wb.xlsx.write(res);
    res.end();
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

module.exports = router;
