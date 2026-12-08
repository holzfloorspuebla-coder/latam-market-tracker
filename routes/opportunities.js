// routes/opportunities.js — CRUD + Weekly Report Export BBL W49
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

// ── GET /api/opportunities/export/weekly?week=2026-W49 ───────────────────
// Genera Excel en formato BBL W49 — 5 hojas bilingüe
router.get('/export/weekly', async (req, res) => {
  try {
    const week = req.query.week || isoWeek();
    const rows = await db.q(
      'SELECT * FROM opportunities WHERE week=$1 ORDER BY created_at', [week]
    );

    const wb = new ExcelJS.Workbook();
    wb.creator = 'BBL Floor LATAM';
    wb.created  = new Date();

    // ── Paleta BBL ────────────────────────────────────────────────────────
    const C = {
      header:    '1F4E79',   // azul marino BBL
      subheader: '2E75B6',
      accent:    'BDD7EE',
      row_alt:   'F2F2F2',
      white:     'FFFFFF',
      text:      '1A1A2E',
      total_bg:  'DCE6F1',
    };

    const borderThin = {
      top: { style: 'thin' }, bottom: { style: 'thin' },
      left: { style: 'thin' }, right: { style: 'thin' }
    };
    const borderMedTop = { ...borderThin, top: { style: 'medium' } };

    function hdr(cell, val, bgArg) {
      cell.value = val;
      cell.font  = { name: 'Arial', bold: true, size: 10, color: { argb: 'FF' + C.white } };
      cell.fill  = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + (bgArg || C.header) } };
      cell.alignment = { wrapText: true, vertical: 'middle', horizontal: 'center' };
      cell.border = borderThin;
    }
    function subHdr(cell, val) { hdr(cell, val, C.subheader); }
    function accentHdr(cell, val) {
      cell.value = val;
      cell.font  = { name: 'Arial', bold: true, size: 10, color: { argb: 'FF' + C.text } };
      cell.fill  = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + C.accent } };
      cell.alignment = { wrapText: true, vertical: 'middle', horizontal: 'left' };
      cell.border = borderThin;
    }
    function dat(cell, val, altRow) {
      cell.value = val === null || val === undefined ? '' : val;
      cell.font  = { name: 'Arial', size: 10, color: { argb: 'FF' + C.text } };
      cell.fill  = { type: 'pattern', pattern: 'solid', fgColor: { argb: altRow ? 'FF' + C.row_alt : 'FF' + C.white } };
      cell.alignment = { wrapText: true, vertical: 'top' };
      cell.border = borderThin;
    }

    const stageWinRate = { 1: '10%', 2: '25%', 3: '50%', 4: '75%', 5: '100%' };
    const stageNum     = { 1: 0.1,   2: 0.25,  3: 0.5,   4: 0.75,  5: 1.0   };

    // ══════════════════════════════════════════════════════════════════════
    // Helper: construcción de fila de datos para tablas principales
    // ══════════════════════════════════════════════════════════════════════
    function buildMainRow(r, i) {
      const oppId  = `OPP-${week.replace('-W', '-MX-W')}${String(i + 1).padStart(2, '0')}`;
      const wr     = stageNum[r.stage]    || 0.1;
      const wrStr  = stageWinRate[r.stage] || '10%';
      const qty    = r.qty_20gp || 1;
      const dateStr = r.created_at ? new Date(r.created_at).toISOString().slice(0, 10) : '';
      return [
        dateStr,                                           // A Date/Item
        '',                                                // B Meeting date
        '',                                                // C Meeting Time
        r.customer_name || '',                             // D Customer Name
        '',                                                // E 27 budget
        '',                                                // F 26 YTD
        '',                                                // G Increment/Stock
        r.opp_level || 'OPP',                             // H OPP/MPP/HPP
        qty,                                               // I 20GP/Year
        r.sales || '',                                     // J Sales
        r.category || '',                                  // K Category
        i + 1,                                             // L #
        r.product_lead || '',                              // M Product leads
        r.product_series || '',                            // N SKU/Series
        r.stage >= 1 ? qty : '',                           // O S1 10%
        r.stage >= 2 ? qty : '',                           // P S2 25%
        r.stage >= 3 ? qty : '',                           // Q S3 50%
        r.stage >= 4 ? qty : '',                           // R S4 75%
        r.stage >= 5 ? qty : '',                           // S S5 100%
        wrStr,                                             // T Total winning rate
        '',                                                // U Landing time
        '',                                                // V Delivery Time
        r.notes || '',                                     // W Week Comments
        oppId,                                             // X Opportunity ID
        r.country_code || '',                              // Y Country/Market
        r.contact_name
          ? `${r.contact_name}${r.contact_role ? ' / ' + r.contact_role : ''}`
          : '',                                            // Z Contact & Role
        r.value_usd || '',                                 // AA Opp. Value (USD)
        qty,                                               // AB Est. Qty (20GP)
        r.competitor || '',                                // AC Competitor
        r.notes || '',                                     // AD Customer Need
        r.win_strategy || '',                              // AE Win Strategy
        '',                                                // AF Required Resources
        '',                                                // AG Resource Owner
        '',                                                // AH Resource Status
        r.next_action || '',                               // AI Next Action
        r.sales || '',                                     // AJ Action Owner
        r.next_followup || '',                             // AK Action Due
        r.blocker || '',                                   // AL Blocker/Risk
        r.priority || 'Medium',                            // AM Priority
        r.status || 'Ongoing',                             // AN Stage Status
        r.next_followup || '',                             // AO Next Follow-up
        r.lead_source || '',                               // AP Lead Source
        r.customer_type || '',                             // AQ Customer Type
        r.country_code || '',                              // AR Target Market
        r.product_lead || r.category || '',                // AS Product Line
        r.product_series || '',                            // AT Product Series
        '',                                                // AU Specification
        r.thickness || '',                                 // AV Thickness
        '',                                                // AW Color/Design
        '',                                                // AX Surface Finish
      ];
    }

    // ══════════════════════════════════════════════════════════════════════
    // Hoja EN — Opportunity Tracker (EN)
    // ══════════════════════════════════════════════════════════════════════
    const wsEN = wb.addWorksheet('Opportunity Tracker (EN)', { views: [{ state: 'frozen', ySplit: 1 }] });

    const colsEN = [
      'Date/Item','Meeting date','Meeting Time','Customer Name','27 budget','26 YTD',
      'Increment / Stock','OPP/MPP/HPP','20GP/Year-Each series','Sales','Category','#',
      'Product leads','SKU / Series',
      'S1 10%','S2 25%','S3 50%','S4 75%','S5 100%',
      'Total winning rate','Landing time','Delivery Time',`W${week}-Comments`,
      'Opportunity ID','Country/Market','Contact & Role','Opp. Value (USD)','Est. Qty (20GP)',
      'Competitor / Current Supplier','Customer Need / Pain','Win Strategy',
      'Required Resources','Resource Owner','Resource Status','Next Action',
      'Action Owner','Action Due','Blocker / Risk','Priority','Stage Status',
      'Next Follow-up','Lead Source','Customer Type','Target Market',
      'Product Line','Product Series','Specification','Thickness',
      'Color / Design','Surface Finish'
    ];

    const headerRowEN = wsEN.addRow(colsEN);
    headerRowEN.height = 42;
    headerRowEN.eachCell(cell => hdr(cell, cell.value));

    rows.forEach((r, i) => {
      const dataRow = wsEN.addRow(buildMainRow(r, i));
      const alt = i % 2 === 1;
      dataRow.eachCell(cell => { dat(cell, cell.value, alt); });
      dataRow.height = 20;
    });

    // Fila total
    if (rows.length > 0) {
      const totalData = Array(colsEN.length).fill('');
      totalData[0]  = 'TOTAL';
      totalData[11] = rows.length;
      totalData[14] = rows.reduce((s, r) => s + (r.stage >= 1 ? (r.qty_20gp || 1) : 0), 0);
      totalData[15] = rows.reduce((s, r) => s + (r.stage >= 2 ? (r.qty_20gp || 1) : 0), 0);
      totalData[16] = rows.reduce((s, r) => s + (r.stage >= 3 ? (r.qty_20gp || 1) : 0), 0);
      totalData[17] = rows.reduce((s, r) => s + (r.stage >= 4 ? (r.qty_20gp || 1) : 0), 0);
      totalData[18] = rows.reduce((s, r) => s + (r.stage >= 5 ? (r.qty_20gp || 1) : 0), 0);
      const totalRow = wsEN.addRow(totalData);
      totalRow.height = 20;
      totalRow.eachCell(cell => {
        cell.font   = { name: 'Arial', bold: true, size: 10 };
        cell.fill   = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + C.total_bg } };
        cell.border = borderMedTop;
        cell.alignment = { vertical: 'middle' };
      });
    }

    // Anchos EN
    const widthsEN = [12,12,10,22,10,10,14,10,16,14,10,5,22,16,8,8,8,8,8,12,10,10,36,16,12,22,14,10,20,30,30,20,16,14,30,14,12,20,10,12,12,14,14,12,20,16,16,10,16,16];
    wsEN.columns.forEach((col, i) => { col.width = widthsEN[i] || 12; });

    // ══════════════════════════════════════════════════════════════════════
    // Hoja CN — 商机管控主表
    // ══════════════════════════════════════════════════════════════════════
    const wsCN = wb.addWorksheet('商机管控主表', { views: [{ state: 'frozen', ySplit: 1 }] });

    const colsCN = [
      '日期 Date','会议日期 Meeting date','会议时间 Meeting Time',
      '客户名称 Customer Name','27年预算 27 budget','26年至今 26 YTD',
      '增量/库存 Increment/Stock','等级 OPP/MPP/HPP','20GP/年-各系列',
      '销售 Sales','类别 Category','序号 #','产品线索 Product leads','系列/SKU',
      'S1 10%','S2 25%','S3 50%','S4 75%','S5 100%',
      '赢单率 Winning rate','落地时间 Landing time','交付时间 Delivery Time',`W${week}-备注`,
      '商机编号 OPP ID','国家/市场 Country','联系人/角色 Contact','金额(USD) Value','柜量 Qty(20GP)',
      '竞争对手 Competitor','客户需求 Customer Need','赢单策略 Win Strategy',
      '所需资源 Resources','资源负责人','资源状态',
      '下一步行动 Next Action','行动负责人','行动截止 Due Date',
      '障碍/风险 Blocker','优先级 Priority','状态 Status',
      '下次跟进 Follow-up','线索来源 Lead Source','客户类型 Customer Type','目标市场',
      '产品线 Product Line','产品系列 Product Series','规格 Spec','厚度 Thickness',
      '颜色/花色 Color','表面处理 Surface'
    ];

    const headerRowCN = wsCN.addRow(colsCN);
    headerRowCN.height = 42;
    headerRowCN.eachCell(cell => hdr(cell, cell.value));

    rows.forEach((r, i) => {
      const dataRow = wsCN.addRow(buildMainRow(r, i));
      const alt = i % 2 === 1;
      dataRow.eachCell(cell => { dat(cell, cell.value, alt); });
      dataRow.height = 20;
    });

    if (rows.length > 0) {
      const totalData = Array(colsCN.length).fill('');
      totalData[0]  = '合计 TOTAL';
      totalData[11] = rows.length;
      const totalRow = wsCN.addRow(totalData);
      totalRow.height = 20;
      totalRow.eachCell(cell => {
        cell.font   = { name: 'Arial', bold: true, size: 10 };
        cell.fill   = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + C.total_bg } };
        cell.border = borderMedTop;
        cell.alignment = { vertical: 'middle' };
      });
    }

    wsCN.columns.forEach((col, i) => { col.width = widthsEN[i] || 12; });

    // ══════════════════════════════════════════════════════════════════════
    // Hoja Resources EN — Resource Requests (EN)
    // ══════════════════════════════════════════════════════════════════════
    const wsResEN = wb.addWorksheet('Resource Requests (EN)', { views: [{ state: 'frozen', ySplit: 1 }] });
    const resColsEN = ['OPP ID','Customer','Country','Category','Resource Type','Description','Owner','Status','Due Date','Notes'];
    const resHdrEN = wsResEN.addRow(resColsEN);
    resHdrEN.height = 32;
    resHdrEN.eachCell(cell => subHdr(cell, cell.value));

    rows.forEach((r, i) => {
      const oppId = `OPP-${week.replace('-W', '-MX-W')}${String(i + 1).padStart(2, '0')}`;
      const dataRow = wsResEN.addRow([oppId, r.customer_name, r.country_code, r.category, '', '', r.sales || '', '', r.next_followup || '', '']);
      const alt = i % 2 === 1;
      dataRow.eachCell(cell => { dat(cell, cell.value, alt); });
      dataRow.height = 18;
    });
    wsResEN.columns = resColsEN.map((_, i) => ({ width: i === 1 ? 22 : i === 8 ? 16 : 14 }));

    // ══════════════════════════════════════════════════════════════════════
    // Hoja Resources CN — 资源需求清单
    // ══════════════════════════════════════════════════════════════════════
    const wsResCN = wb.addWorksheet('资源需求清单', { views: [{ state: 'frozen', ySplit: 1 }] });
    const resColsCN = ['商机编号 OPP ID','客户 Customer','国家 Country','类别 Category','资源类型 Resource Type','描述 Description','负责人 Owner','状态 Status','截止日期 Due','备注 Notes'];
    const resHdrCN = wsResCN.addRow(resColsCN);
    resHdrCN.height = 32;
    resHdrCN.eachCell(cell => subHdr(cell, cell.value));

    rows.forEach((r, i) => {
      const oppId = `OPP-${week.replace('-W', '-MX-W')}${String(i + 1).padStart(2, '0')}`;
      const dataRow = wsResCN.addRow([oppId, r.customer_name, r.country_code, r.category, '', '', r.sales || '', '', r.next_followup || '', '']);
      const alt = i % 2 === 1;
      dataRow.eachCell(cell => { dat(cell, cell.value, alt); });
      dataRow.height = 18;
    });
    wsResCN.columns = resColsCN.map((_, i) => ({ width: i === 1 ? 22 : i === 8 ? 16 : 14 }));

    // ══════════════════════════════════════════════════════════════════════
    // Hoja Diccionario bilingüe — 字段中英对照
    // ══════════════════════════════════════════════════════════════════════
    const wsDic = wb.addWorksheet('字段中英对照');
    const dicHdr = wsDic.addRow(['中文字段 Chinese Field', '英文字段 English Field', '说明 / Description']);
    dicHdr.height = 28;
    dicHdr.eachCell(cell => hdr(cell, cell.value));

    const dicData = [
      ['日期/项目','Date/Item','Fecha del registro / ítem'],
      ['会议日期','Meeting date','Fecha de reunión con el cliente'],
      ['会议时间','Meeting Time','Hora de reunión'],
      ['客户名称','Customer Name','Nombre del cliente'],
      ['27年预算','27 budget','Presupuesto estimado 2027 (20GP)'],
      ['26年至今','26 YTD','Acumulado año 2026 (20GP)'],
      ['等级','OPP/MPP/HPP','Nivel de oportunidad: OPP=10-25%, MPP=50%, HPP=75-100%'],
      ['20GP/年-各系列','20GP/Year-Each series','Contenedores anuales estimados por serie'],
      ['销售','Sales','Responsable de ventas BBL'],
      ['类别','Category','Categoría de producto (SPC, WPC, LVT, Laminate, SAC)'],
      ['序号','#','Número de ítem en la semana'],
      ['产品线索','Product leads','Producto / lead de producto'],
      ['系列/SKU','SKU / Series','Serie o SKU específico del producto'],
      ['S1 10%','S1 10%','Etapa 1 — probabilidad 10%'],
      ['S2 25%','S2 25%','Etapa 2 — probabilidad 25%'],
      ['S3 50%','S3 50%','Etapa 3 — probabilidad 50%'],
      ['S4 75%','S4 75%','Etapa 4 — probabilidad 75%'],
      ['S5 100%','S5 100%','Etapa 5 — probabilidad 100% / ganada'],
      ['赢单率','Total winning rate','Tasa de cierre estimada'],
      ['落地时间','Landing time','Fecha estimada de inicio de proyecto'],
      ['交付时间','Delivery Time','Fecha estimada de entrega'],
      ['备注','Week Comments','Notas de seguimiento de la semana'],
      ['商机编号','Opportunity ID','ID único de la oportunidad (auto-generado)'],
      ['国家/市场','Country/Market','País o mercado objetivo'],
      ['联系人/角色','Contact & Role','Nombre y cargo del contacto en el cliente'],
      ['金额(USD)','Opp. Value (USD)','Valor estimado en USD'],
      ['柜量','Est. Qty (20GP)','Cantidad estimada en contenedores 20GP'],
      ['竞争对手','Competitor / Current Supplier','Competidor actual o proveedor que se reemplaza'],
      ['客户需求','Customer Need / Pain','Necesidad o dolor principal del cliente'],
      ['赢单策略','Win Strategy','Estrategia para ganar la oportunidad'],
      ['所需资源','Required Resources','Recursos requeridos (muestras, visitas, cotizaciones)'],
      ['资源负责人','Resource Owner','Responsable de proveer el recurso'],
      ['资源状态','Resource Status','Estado del recurso solicitado'],
      ['下一步行动','Next Action','Siguiente acción concreta a tomar'],
      ['行动负责人','Action Owner','Responsable de ejecutar la acción'],
      ['行动截止','Action Due','Fecha límite de la acción'],
      ['障碍/风险','Blocker / Risk','Principal obstáculo o riesgo de la oportunidad'],
      ['优先级','Priority','Prioridad: High / Medium / Low'],
      ['状态','Stage Status','Estado: Ongoing / Won / Lost / Hold'],
      ['下次跟进','Next Follow-up','Fecha del próximo seguimiento'],
      ['线索来源','Lead Source','Origen del lead (visita directa, feria, referido, etc.)'],
      ['客户类型','Customer Type','Tipo de cliente (distribuidor, proyecto, retail, etc.)'],
      ['目标市场','Target Market','Mercado objetivo (país o segmento)'],
      ['产品线','Product Line','Línea de producto (BBL Pro, Aqua+, etc.)'],
      ['产品系列','Product Series','Serie específica dentro de la línea'],
      ['规格','Specification','Especificación técnica del producto'],
      ['厚度','Thickness','Grosor del producto (ej. 6.5mm, 8mm, 12mm)'],
      ['颜色/花色','Color / Design','Color o diseño del producto'],
      ['表面处理','Surface Finish','Acabado superficial (matt, emboss, etc.)'],
    ];

    dicData.forEach((row, i) => {
      const dRow = wsDic.addRow(row);
      dRow.height = 18;
      const alt = i % 2 === 1;
      dRow.eachCell(cell => { dat(cell, cell.value, alt); });
    });
    wsDic.columns = [{ width: 28 }, { width: 28 }, { width: 50 }];

    // ── Enviar archivo ────────────────────────────────────────────────────
    const filename = `BBL_WeeklyReport_${week}.xlsx`;
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
    await wb.xlsx.write(res);
    res.end();
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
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
          product_line, notes, next_action, priority, status, sales,
          win_strategy, blocker, product_series, sample_status,
          lead_source, customer_type, competitor, next_followup,
          created_by)
       VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11,$12,$13,$14,$15,$16,$17,$18,
               $19,$20,$21,$22,$23,$24,$25,$26,$27)
       RETURNING *`,
      [f.week || isoWeek(), f.customer_name, f.country_code || null,
       f.category, f.product_lead, f.opp_level || 'OPP',
       f.stage || 1, f.qty_20gp || 1, f.value_usd || null,
       f.contact_name || null, f.contact_role || null, f.thickness || null,
       f.product_line || null, f.notes || null, f.next_action || null,
       f.priority || 'Medium', f.status || 'Ongoing', f.sales || null,
       f.win_strategy || null, f.blocker || null, f.product_series || null,
       f.sample_status || null, f.lead_source || null, f.customer_type || null,
       f.competitor || null, f.next_followup || null,
       req.user?.id || null]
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
         win_strategy=$19, blocker=$20, product_series=$21, sample_status=$22,
         lead_source=$23, customer_type=$24, competitor=$25, next_followup=$26,
         updated_at=now()
       WHERE id=$27 RETURNING *`,
      [f.week, f.customer_name, f.country_code || null, f.category, f.product_lead,
       f.opp_level, f.stage, f.qty_20gp, f.value_usd || null,
       f.contact_name || null, f.contact_role || null, f.thickness || null,
       f.product_line || null, f.notes || null, f.next_action || null,
       f.priority, f.status, f.sales || null,
       f.win_strategy || null, f.blocker || null, f.product_series || null,
       f.sample_status || null, f.lead_source || null, f.customer_type || null,
       f.competitor || null, f.next_followup || null,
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

module.exports = router;
