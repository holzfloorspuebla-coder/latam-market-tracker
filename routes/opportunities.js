// routes/opportunities.js — CRUD + descarga Excel para BBL Reports
const express  = require('express');
const router   = express.Router();
const db       = require('../db');
const ExcelJS  = require('exceljs');
const { requireAuth } = require('../middleware/auth');

router.use(requireAuth);

// ── helpers ───────────────────────────────────────────────────────────────
function isoWeek(date = new Date()) {
  const d = new Date(date);
  d.setHours(0, 0, 0, 0);
  d.setDate(d.getDate() + 4 - (d.getDay() || 7));
  const y = d.getFullYear();
  const w = Math.ceil(((d - new Date(y, 0, 1)) / 86400000 + 1) / 7);
  return `${y}-W${String(w).padStart(2, '0')}`;
}

// ── GET /api/opportunities?week=2026-W49 ─────────────────────────────────
router.get('/', async (req, res) => {
  try {
    const { week } = req.query;
    const rows = week
      ? await db.q('SELECT * FROM opportunities WHERE week=$1 ORDER BY created_at', [week])
      : await db.q('SELECT * FROM opportunities ORDER BY week DESC, created_at DESC LIMIT 500');
    res.json(rows);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── GET /api/opportunities/weeks — lista de semanas disponibles ──────────
router.get('/weeks', async (req, res) => {
  try {
    const rows = await db.q('SELECT DISTINCT week FROM opportunities ORDER BY week DESC');
    res.json(rows.map(r => r.week));
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ── GET /api/opportunities/:id ───────────────────────────────────────────
router.get('/:id', async (req, res) => {
  try {
    const row = await db.q1('SELECT * FROM opportunities WHERE id=$1', [req.params.id]);
    if (!row) return res.status(404).json({ error: 'Not found' });
    res.json(row);
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ── POST /api/opportunities ──────────────────────────────────────────────
router.post('/', async (req, res) => {
  try {
    const f = req.body;
    const row = await db.q1(
      `INSERT INTO opportunities
         (week, customer_name, country_code, category, product_lead, opp_level,
          stage, qty_20gp, value_usd, contact_name, contact_role, thickness,
          product_line, notes, next_action, priority, status, sales, created_by)
       VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11,$12,$13,$14,$15,$16,$17,$18,$19)
       RETURNING *`,
      [f.week || isoWeek(), f.customer_name, f.country_code || null,
       f.category, f.product_lead, f.opp_level || 'OPP',
       f.stage || 1, f.qty_20gp || 1, f.value_usd || null,
       f.contact_name, f.contact_role, f.thickness,
       f.product_line, f.notes, f.next_action,
       f.priority || 'Medium', f.status || 'Ongoing',
       f.sales, req.user?.id || null]
    );
    res.status(201).json(row);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── PUT /api/opportunities/:id ───────────────────────────────────────────
router.put('/:id', async (req, res) => {
  try {
    const f = req.body;
    const row = await db.q1(
      `UPDATE opportunities SET
         week=$1, customer_name=$2, country_code=$3, category=$4, product_lead=$5,
         opp_level=$6, stage=$7, qty_20gp=$8, value_usd=$9, contact_name=$10,
         contact_role=$11, thickness=$12, product_line=$13, notes=$14,
         next_action=$15, priority=$16, status=$17, sales=$18,
         updated_at=now()
       WHERE id=$19 RETURNING *`,
      [f.week, f.customer_name, f.country_code || null, f.category, f.product_lead,
       f.opp_level, f.stage, f.qty_20gp, f.value_usd || null,
       f.contact_name, f.contact_role, f.thickness, f.product_line,
       f.notes, f.next_action, f.priority, f.status, f.sales,
       req.params.id]
    );
    if (!row) return res.status(404).json({ error: 'Not found' });
    res.json(row);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── DELETE /api/opportunities/:id ────────────────────────────────────────
router.delete('/:id', async (req, res) => {
  try {
    await db.q('DELETE FROM opportunities WHERE id=$1', [req.params.id]);
    res.json({ ok: true });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ── GET /api/opportunities/export/weekly?week=2026-W49 ───────────────────
// Genera el Excel en formato BBL (Weekly Sales Chances)
router.get('/export/weekly', async (req, res) => {
  try {
    const week = req.query.week || isoWeek();
    const rows = await db.q(
      'SELECT * FROM opportunities WHERE week=$1 ORDER BY created_at', [week]
    );

    const wb = new ExcelJS.Workbook();

    // ── Hoja EN ───────────────────────────────────────────────────────────
    const wsEN = wb.addWorksheet('Opportunity Tracker (EN)');
    const headersEN = [
      'Date/Item','Meeting date','Meeting Time','Customer Name','27 budget','26 YTD',
      'Increment / Stock','OPP/MPP/HPP','20GP/Year-Ecah series','Sales','Category',
      '#','Product leads','SKU','S1 10%','S2 25%','S3 50%','S4 75%','S5 100%',
      'Total winning rate','Landing time','Delivery Time',`Week${week.replace('-','')}-Comments`,
      'Opportunity ID','Country/Market','Contact & Role','Opp. Value (USD)','Est. Qty (20GP)',
      'Competitor/Current Supplier','Customer Need / Pain','Win Strategy',
      'Required Resources','Resource Owner','Resource Status','Next Action',
      'Action Owner','Action Due','Blocker / Risk','Priority','Stage Status',
      'Next Follow-up','Lead Source','Customer Type','Target Market',
      'Product Line','Product Series','Specification','Thickness',
      'Color / Design','Surface Finish'
    ];

    // Header row styling
    const headerRow = wsEN.addRow(headersEN);
    headerRow.eachCell(cell => {
      cell.font = { name: 'Arial', bold: true, size: 10, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E79' } };
      cell.alignment = { wrapText: true, vertical: 'middle' };
      cell.border = {
        top: { style: 'thin' }, bottom: { style: 'thin' },
        left: { style: 'thin' }, right: { style: 'thin' }
      };
    });
    wsEN.getRow(1).height = 40;

    const stageWinRate = { 1: 0.1, 2: 0.25, 3: 0.5, 4: 0.75, 5: 1.0 };

    rows.forEach((r, i) => {
      const oppId = `OPP-${week.replace('-W', '-MX-W')}${String(i + 1).padStart(2, '0')}`;
      const wr = stageWinRate[r.stage] || 0.1;
      const s1 = r.stage >= 1 ? r.qty_20gp || 1 : '';
      const s2 = r.stage >= 2 ? r.qty_20gp || 1 : '';
      const s3 = r.stage >= 3 ? r.qty_20gp || 1 : '';
      const s4 = r.stage >= 4 ? r.qty_20gp || 1 : '';
      const s5 = r.stage >= 5 ? r.qty_20gp || 1 : '';

      const dataRow = wsEN.addRow([
        r.created_at ? new Date(r.created_at).toLocaleDateString('en-CA') : '',
        '', '', r.customer_name,
        '', '', '',
        r.opp_level, '', r.sales, r.category,
        1, r.product_lead, '',
        s1, s2, s3, s4, s5, wr, '', '',
        r.notes || '',
        oppId, r.country_code || 'MEX',
        r.contact_name ? `${r.contact_name}${r.contact_role ? ' / ' + r.contact_role : ''}` : '',
        r.value_usd || '', r.qty_20gp || 1,
        '', r.notes || '', '',
        '', '', '', r.next_action || '',
        r.sales || '', '', '',
        r.priority || 'Medium', r.status || 'Ongoing',
        '', '', '', r.country_code || 'MEX',
        r.product_line || r.category, '',
        '', r.thickness || '',
        '', ''
      ]);

      dataRow.eachCell(cell => {
        cell.font = { name: 'Arial', size: 10 };
        cell.alignment = { wrapText: true, vertical: 'top' };
        cell.border = {
          top: { style: 'thin' }, bottom: { style: 'thin' },
          left: { style: 'thin' }, right: { style: 'thin' }
        };
      });

      // Color fila alternada
      if (i % 2 === 1) {
        dataRow.eachCell(cell => {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F2F2' } };
        });
      }
    });

    // Fila Total
    const totalRow = wsEN.addRow(Array(headersEN.length).fill(''));
    totalRow.getCell(1).value = 'Total';
    totalRow.getCell(12).value = rows.length;
    const totalWR = rows.reduce((s, r) => s + (stageWinRate[r.stage] || 0.1), 0) / (rows.length || 1);
    totalRow.getCell(20).value = Math.round(totalWR * 100) / 100;
    totalRow.eachCell(cell => {
      cell.font = { name: 'Arial', bold: true, size: 10 };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCE6F1' } };
      cell.border = { top: { style: 'medium' }, bottom: { style: 'medium' }, left: { style: 'thin' }, right: { style: 'thin' } };
    });

    // Anchos de columna
    wsEN.columns.forEach((col, i) => {
      col.width = i < 3 ? 12 : i === 3 ? 20 : i === 22 ? 40 : 15;
    });

    // ── Hoja CN (espejo simplificado) ─────────────────────────────────────
    const wsCN = wb.addWorksheet('商机管控主表');
    const headersCN = [
      '日期/项目 Date/Item','会议日期 Meeting date','会议时间 Meeting Time',
      '客户名称 Customer Name','27年预算 27 budget','26年至今 26 YTD',
      '机会等级 OPP/MPP/HPP','20GP/年-Ecah系列 20GP/Year-Ecah series',
      '销售 Sales','类别 Category','数量 #','产品线索 Product leads','SKU数 SKU',
      '阶段1 10% S1 10%','阶段2 25% S2 25%','阶段3 50% S3 50%',
      '阶段4 75% S4 75%','阶段5 100% S5 100%','总赢单率 Total winning rate',
      '落地时间 Landing time','交付时间 Delivery Time',`周备注 Week${week}-Comments`,
      '商机编号 Opportunity ID','国家/市场 Country/Market',
      '联系人/角色 Contact & Role','商机金额(USD) Opp. Value (USD)',
      '预计柜量 Est. Qty (20GP)','客户需求/痛点 Customer Need / Pain',
      '下一步行动 Next Action','优先级 Priority','商机状态 Stage Status'
    ];

    const cnHeader = wsCN.addRow(headersCN);
    cnHeader.eachCell(cell => {
      cell.font = { name: 'Arial', bold: true, size: 10, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E79' } };
      cell.alignment = { wrapText: true, vertical: 'middle' };
      cell.border = { top: { style: 'thin' }, bottom: { style: 'thin' }, left: { style: 'thin' }, right: { style: 'thin' } };
    });
    wsCN.getRow(1).height = 40;

    rows.forEach((r, i) => {
      const oppId = `OPP-${week.replace('-W', '-MX-W')}${String(i + 1).padStart(2, '0')}`;
      const wr = stageWinRate[r.stage] || 0.1;
      const dataRow = wsCN.addRow([
        r.created_at ? new Date(r.created_at).toLocaleDateString('en-CA') : '',
        '', '', r.customer_name,
        '', '', r.opp_level, '',
        r.sales, r.category, 1, r.product_lead, '',
        r.stage >= 1 ? r.qty_20gp : '', r.stage >= 2 ? r.qty_20gp : '',
        r.stage >= 3 ? r.qty_20gp : '', r.stage >= 4 ? r.qty_20gp : '',
        r.stage >= 5 ? r.qty_20gp : '', wr,
        '', '', r.notes || '',
        oppId, r.country_code || 'MEX',
        r.contact_name || '', r.value_usd || '', r.qty_20gp || 1,
        r.notes || '', r.next_action || '',
        r.priority || 'Medium', r.status || 'Ongoing'
      ]);
      dataRow.eachCell(cell => {
        cell.font = { name: 'Arial', size: 10 };
        cell.alignment = { wrapText: true, vertical: 'top' };
        cell.border = { top: { style: 'thin' }, bottom: { style: 'thin' }, left: { style: 'thin' }, right: { style: 'thin' } };
        if (i % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F2F2' } };
      });
    });

    wsCN.columns.forEach((col, i) => { col.width = i === 3 ? 20 : i === 21 ? 40 : 14; });

    // ── Enviar ────────────────────────────────────────────────────────────
    const filename = `Weekly_Report_${week}_BBL.xlsx`;
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
    await wb.xlsx.write(res);
    res.end();
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

module.exports = router;
