// routes/meetings.js — CRUD + export Excel para Meeting Minutes
const express = require('express');
const router  = express.Router();
const db      = require('../db');
const ExcelJS = require('exceljs');
const { requireAuth } = require('../middleware/auth');

router.use(requireAuth);

// ── GET /api/meetings?client_id=X ────────────────────────────────────────
router.get('/', async (req, res) => {
  try {
    const { client_id } = req.query;
    const rows = client_id
      ? await db.q(
          `SELECT mm.*, c.name AS client_name
           FROM meeting_minutes mm LEFT JOIN clients c ON c.id=mm.client_id
           WHERE mm.client_id=$1 ORDER BY mm.meeting_date DESC`, [client_id])
      : await db.q(
          `SELECT mm.*, c.name AS client_name
           FROM meeting_minutes mm LEFT JOIN clients c ON c.id=mm.client_id
           ORDER BY mm.meeting_date DESC LIMIT 200`);
    res.json(rows);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── GET /api/meetings/:id ─────────────────────────────────────────────────
router.get('/:id', async (req, res) => {
  try {
    const row = await db.q1('SELECT * FROM meeting_minutes WHERE id=$1', [req.params.id]);
    if (!row) return res.status(404).json({ error: 'Not found' });
    res.json(row);
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ── POST /api/meetings ────────────────────────────────────────────────────
router.post('/', async (req, res) => {
  try {
    const f = req.body;
    const row = await db.q1(
      `INSERT INTO meeting_minutes
         (client_id, customer_profile_id, meeting_no, meeting_date, meeting_time,
          subject, format, venue, recorder, our_attendees, customer_attendees,
          agenda_items, conclusions, action_items, completion_summary,
          new_insights, next_meeting, our_signature, customer_signature,
          sign_date, reviewed_by, created_by)
       VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11,$12,$13,$14,$15,$16,$17,$18,$19,$20,$21,$22)
       RETURNING *`,
      [f.client_id || null, f.customer_profile_id || null,
       f.meeting_no, f.meeting_date, f.meeting_time,
       f.subject, f.format, f.venue, f.recorder,
       f.our_attendees, f.customer_attendees,
       JSON.stringify(f.agenda_items || []),
       f.conclusions,
       JSON.stringify(f.action_items || []),
       f.completion_summary, f.new_insights, f.next_meeting,
       f.our_signature, f.customer_signature,
       f.sign_date || null, f.reviewed_by,
       req.user?.id || null]
    );
    res.status(201).json(row);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── PUT /api/meetings/:id ─────────────────────────────────────────────────
router.put('/:id', async (req, res) => {
  try {
    const f = req.body;
    const row = await db.q1(
      `UPDATE meeting_minutes SET
         client_id=$1, customer_profile_id=$2, meeting_no=$3, meeting_date=$4,
         meeting_time=$5, subject=$6, format=$7, venue=$8, recorder=$9,
         our_attendees=$10, customer_attendees=$11,
         agenda_items=$12, conclusions=$13, action_items=$14,
         completion_summary=$15, new_insights=$16, next_meeting=$17,
         our_signature=$18, customer_signature=$19, sign_date=$20, reviewed_by=$21,
         updated_at=now()
       WHERE id=$22 RETURNING *`,
      [f.client_id || null, f.customer_profile_id || null,
       f.meeting_no, f.meeting_date, f.meeting_time,
       f.subject, f.format, f.venue, f.recorder,
       f.our_attendees, f.customer_attendees,
       JSON.stringify(f.agenda_items || []),
       f.conclusions,
       JSON.stringify(f.action_items || []),
       f.completion_summary, f.new_insights, f.next_meeting,
       f.our_signature, f.customer_signature,
       f.sign_date || null, f.reviewed_by,
       req.params.id]
    );
    if (!row) return res.status(404).json({ error: 'Not found' });
    res.json(row);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── DELETE /api/meetings/:id ──────────────────────────────────────────────
router.delete('/:id', async (req, res) => {
  try {
    await db.q('DELETE FROM meeting_minutes WHERE id=$1', [req.params.id]);
    res.json({ ok: true });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ── GET /api/meetings/:id/export — Meeting Minutes Excel ─────────────────
router.get('/:id/export', async (req, res) => {
  try {
    const m = await db.q1(
      `SELECT mm.*, c.name AS client_name
       FROM meeting_minutes mm LEFT JOIN clients c ON c.id=mm.client_id
       WHERE mm.id=$1`, [req.params.id]);
    if (!m) return res.status(404).json({ error: 'Not found' });

    const agenda  = Array.isArray(m.agenda_items)  ? m.agenda_items  : JSON.parse(m.agenda_items  || '[]');
    const actions = Array.isArray(m.action_items)   ? m.action_items  : JSON.parse(m.action_items  || '[]');

    const wb = new ExcelJS.Workbook();

    function addMinutesSheet(ws, lang) {
      const isEN = lang === 'en';
      const titleFill   = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E79' } };
      const sectionFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFBDD7EE' } };
      const hdrFill     = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD6E4F0' } };
      const labelFont   = { name: 'Arial', size: 10, bold: true };
      const valFont     = { name: 'Arial', size: 10 };

      ws.getColumn(1).width = 5;
      ws.getColumn(2).width = 25;
      ws.getColumn(3).width = 30;
      ws.getColumn(4).width = 30;
      ws.getColumn(5).width = 25;

      function addTitle(text) {
        const r = ws.addRow([text]);
        r.getCell(1).font = { name: 'Arial', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
        r.getCell(1).fill = titleFill;
        r.getCell(1).alignment = { horizontal: 'center' };
        ws.mergeCells(`A${r.number}:E${r.number}`);
        r.height = 28;
      }

      function addMeta(label, value) {
        const r = ws.addRow([label, value || '']);
        r.getCell(1).font = labelFont;
        r.getCell(1).fill = hdrFill;
        ws.mergeCells(`B${r.number}:E${r.number}`);
        r.getCell(1).border = { right: { style: 'thin' }, bottom: { style: 'thin' } };
        r.getCell(2).border = { bottom: { style: 'thin' } };
      }

      function addSection(text) {
        const r = ws.addRow([text]);
        r.getCell(1).font = { name: 'Arial', size: 11, bold: true, color: { argb: 'FF1F4E79' } };
        r.getCell(1).fill = sectionFill;
        ws.mergeCells(`A${r.number}:E${r.number}`);
        r.height = 20;
      }

      function addField(label, value) {
        const r = ws.addRow([label, value || '']);
        r.getCell(1).font = labelFont;
        r.getCell(1).fill = hdrFill;
        r.getCell(2).font = valFont;
        r.getCell(2).alignment = { wrapText: true };
        ws.mergeCells(`B${r.number}:E${r.number}`);
        r.getCell(1).border = { right: { style: 'thin' }, bottom: { style: 'thin' } };
        r.getCell(2).border = { bottom: { style: 'thin' } };
        r.height = 18;
      }

      if (isEN) {
        addTitle('Customer Meeting Minutes');
        addMeta('Meeting No.', m.meeting_no);
        addMeta('Date', m.meeting_date);
        addMeta('Time', m.meeting_time);
        addMeta('Subject', m.subject);
        addMeta('Format', m.format);
        addMeta('Venue', m.venue);
        addMeta('Recorder', m.recorder);
        addField('Our Attendees', m.our_attendees);
        addField('Customer Attendees', m.customer_attendees);

        addSection('I. Agenda & Discussion');
        const agendaHdr = ws.addRow(['No.', 'Agenda Item', 'Our Presentation / Views', 'Customer Feedback / Concerns', 'Conclusions / Action Items']);
        agendaHdr.eachCell(c => { c.font = labelFont; c.fill = hdrFill; c.border = { bottom: { style: 'thin' }, right: { style: 'thin' } }; });
        for (let i = 0; i < 5; i++) {
          const a = agenda[i] || {};
          const r = ws.addRow([i + 1, a.item || '', a.our_view || '', a.customer_feedback || '', a.conclusions || '']);
          r.eachCell(c => { c.font = valFont; c.alignment = { wrapText: true }; c.border = { bottom: { style: 'thin' }, right: { style: 'thin' } }; });
          r.height = 30;
        }

        addSection('II. Conclusions & Decisions');
        addField('Conclusions / Decisions', m.conclusions);

        addSection('III. Action Item Tracking');
        const actHdr = ws.addRow(['No.', 'Action Item', 'Owner', 'Due Date', 'Status']);
        actHdr.eachCell(c => { c.font = labelFont; c.fill = hdrFill; c.border = { bottom: { style: 'thin' }, right: { style: 'thin' } }; });
        for (let i = 0; i < 5; i++) {
          const a = actions[i] || {};
          const r = ws.addRow([i + 1, a.item || '', a.owner || '', a.due_date || '', a.status || '']);
          r.eachCell(c => { c.font = valFont; c.alignment = { wrapText: true }; c.border = { bottom: { style: 'thin' }, right: { style: 'thin' } }; });
          r.height = 25;
        }
        addField('Completion Summary', m.completion_summary);

        addSection('IV. New Customer Information & Insights');
        addField('New Information / Insights', m.new_insights);

        addSection('V. Next Meeting');
        addField('Date / Format / Agenda', m.next_meeting);

        addSection('VI. Sign-off');
        addField('Our Signature', m.our_signature);
        addField('Customer Signature', m.customer_signature);
        addField('Date', m.sign_date);
        addField('Reviewed by', m.reviewed_by);
      } else {
        addTitle('客户沟通会议纪要');
        addMeta('会议编号', m.meeting_no);
        addMeta('会议日期', m.meeting_date);
        addMeta('会议时间', m.meeting_time);
        addMeta('会议主题', m.subject);
        addMeta('会议形式', m.format);
        addMeta('会议地点', m.venue);
        addMeta('记录人', m.recorder);
        addField('我方参会人员', m.our_attendees);
        addField('客户方参会人员', m.customer_attendees);

        addSection('一、会议议题与讨论记录');
        const agendaHdrCN = ws.addRow(['序号', '会议议题', '我方介绍 / 观点', '客户反馈 / 关注点', '结论 / 待办事项']);
        agendaHdrCN.eachCell(c => { c.font = labelFont; c.fill = hdrFill; c.border = { bottom: { style: 'thin' }, right: { style: 'thin' } }; });
        for (let i = 0; i < 5; i++) {
          const a = agenda[i] || {};
          const r = ws.addRow([i + 1, a.item || '', a.our_view || '', a.customer_feedback || '', a.conclusions || '']);
          r.eachCell(c => { c.font = valFont; c.alignment = { wrapText: true }; c.border = { bottom: { style: 'thin' }, right: { style: 'thin' } }; });
          r.height = 30;
        }

        addSection('二、会议结论与决议');
        addField('结论 / 决议', m.conclusions);

        addSection('三、待办事项跟踪');
        const actHdrCN = ws.addRow(['序号', '待办事项', '负责人', '截止时间', '状态']);
        actHdrCN.eachCell(c => { c.font = labelFont; c.fill = hdrFill; c.border = { bottom: { style: 'thin' }, right: { style: 'thin' } }; });
        for (let i = 0; i < 5; i++) {
          const a = actions[i] || {};
          const r = ws.addRow([i + 1, a.item || '', a.owner || '', a.due_date || '', a.status || '']);
          r.eachCell(c => { c.font = valFont; c.alignment = { wrapText: true }; c.border = { bottom: { style: 'thin' }, right: { style: 'thin' } }; });
          r.height = 25;
        }
        addField('完成情况小结', m.completion_summary);

        addSection('四、客户新信息与洞察');
        addField('新信息 / 洞察', m.new_insights);

        addSection('五、下次会议安排');
        addField('下次会议时间 / 形式 / 议题', m.next_meeting);

        addSection('六、签字确认');
        addField('我方代表签字', m.our_signature);
        addField('客户方代表签字', m.customer_signature);
        addField('签字日期', m.sign_date);
        addField('纪要审核人', m.reviewed_by);
      }
    }

    addMinutesSheet(wb.addWorksheet('Customer Meeting Minutes (EN)'), 'en');
    addMinutesSheet(wb.addWorksheet('客户沟通会议纪要'), 'cn');

    const clientName = (m.client_name || `meeting-${m.id}`).replace(/[^a-z0-9]/gi, '_');
    const dateStr = m.meeting_date ? String(m.meeting_date).slice(0, 10) : 'undated';
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="Meeting_Minutes_${clientName}_${dateStr}.xlsx"`);
    await wb.xlsx.write(res);
    res.end();
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

module.exports = router;
