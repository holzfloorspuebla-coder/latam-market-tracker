// routes/companies.js — CRUD para companies + contactos asociados
const express = require('express');
const router  = express.Router();
const db      = require('../db');
const ExcelJS = require('exceljs');
const { requireAuth } = require('../middleware/auth');

router.use(requireAuth);

// ── GET /api/companies — lista con filtros ───────────────────────────────────
router.get('/', async (req, res) => {
  try {
    const { country, channel, q, limit = 200, offset = 0 } = req.query;
    const conditions = [];
    const params     = [];
    let   p          = 1;

    if (country) { conditions.push(`country ILIKE $${p++}`); params.push(country); }
    if (channel) { conditions.push(`sales_channels ILIKE $${p++}`); params.push(`%${channel}%`); }
    if (q)       {
      conditions.push(`(name ILIKE $${p} OR brands ILIKE $${p} OR city ILIKE $${p})`);
      params.push(`%${q}%`); p++;
    }

    const where = conditions.length ? `WHERE ${conditions.join(' AND ')}` : '';
    params.push(Number(limit), Number(offset));

    const rows = await db.q(
      `SELECT c.*,
              (SELECT COUNT(*) FROM contacts ct WHERE ct.company_id = c.id) AS contact_count
       FROM companies c ${where}
       ORDER BY c.name
       LIMIT $${p} OFFSET $${p+1}`,
      params
    );
    res.json(rows);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── GET /api/companies/:id — ficha completa ──────────────────────────────────
router.get('/:id', async (req, res) => {
  try {
    const company = await db.q1('SELECT * FROM companies WHERE id=$1', [req.params.id]);
    if (!company) return res.status(404).json({ error: 'Not found' });
    const contacts = await db.q('SELECT * FROM contacts WHERE company_id=$1 ORDER BY name', [req.params.id]);
    res.json({ ...company, contacts });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ── GET /api/companies/:id/export — Ficha Excel bilingüe EN + CN ─────────────
router.get('/:id/export', async (req, res) => {
  try {
    const company = await db.q1('SELECT * FROM companies WHERE id=$1', [req.params.id]);
    if (!company) return res.status(404).json({ error: 'Not found' });
    const contacts = await db.q(
      'SELECT * FROM contacts WHERE company_id=$1 ORDER BY name',
      [req.params.id]
    );

    const wb = new ExcelJS.Workbook();
    wb.creator = 'BBL Floor LATAM';
    wb.created  = new Date();

    // ── Paleta ──────────────────────────────────────────────────────────────
    const C = {
      header:    '1F3864',
      subheader: '2F5496',
      accent:    'BDD7EE',
      label:     'D6E4F0',
      white:     'FFFFFF',
      border:    '8EA9C1',
      text:      '1A1A2E',
    };

    function applyBorder(cell) {
      cell.border = {
        top:    { style: 'thin', color: { argb: C.border } },
        bottom: { style: 'thin', color: { argb: C.border } },
        left:   { style: 'thin', color: { argb: C.border } },
        right:  { style: 'thin', color: { argb: C.border } },
      };
    }

    function hCell(cell, value, opts = {}) {
      cell.value = value;
      cell.font  = { name: 'Calibri', bold: true, color: { argb: opts.fg || C.white }, size: opts.size || 11 };
      cell.fill  = { type: 'pattern', pattern: 'solid', fgColor: { argb: opts.bg || C.header } };
      cell.alignment = { horizontal: opts.h || 'center', vertical: 'middle', wrapText: true };
      applyBorder(cell);
    }

    function lCell(cell, value) {
      cell.value = value;
      cell.font  = { name: 'Calibri', bold: true, color: { argb: C.text }, size: 10 };
      cell.fill  = { type: 'pattern', pattern: 'solid', fgColor: { argb: C.label } };
      cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
      applyBorder(cell);
    }

    function dCell(cell, value) {
      cell.value = value || '';
      cell.font  = { name: 'Calibri', size: 10, color: { argb: C.text } };
      cell.fill  = { type: 'pattern', pattern: 'solid', fgColor: { argb: C.white } };
      cell.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
      applyBorder(cell);
    }

    // ── Función que construye una hoja (EN o CN) ─────────────────────────────
    function buildSheet(sheetName, L) {
      const ws = wb.addWorksheet(sheetName, { views: [{ state: 'frozen', ySplit: 3 }] });
      ws.properties.defaultRowHeight = 20;
      ws.columns = [
        { key: 'A', width: 28 },
        { key: 'B', width: 42 },
        { key: 'C', width: 28 },
        { key: 'D', width: 42 },
      ];

      // Fila 1 — título
      ws.mergeCells('A1:D1');
      hCell(ws.getCell('A1'), L.title, { size: 14 });
      ws.getRow(1).height = 32;

      // Fila 2 — nombre empresa + país/ciudad
      ws.mergeCells('A2:B2');
      hCell(ws.getCell('A2'), company.name, { size: 13, bg: C.subheader, h: 'left' });
      ws.mergeCells('C2:D2');
      hCell(ws.getCell('C2'), [company.city, company.state_region, company.country].filter(Boolean).join(', '), { bg: C.subheader, h: 'left' });
      ws.getRow(2).height = 26;

      let r = 3;

      // ── SECCIÓN: Datos de empresa ────────────────────────────────────────
      ws.mergeCells(`A${r}:D${r}`);
      hCell(ws.getCell(`A${r}`), L.section_company, { bg: C.subheader });
      ws.getRow(r).height = 22; r++;

      const compRows = [
        [L.phone,       company.phone,            L.website,     company.website],
        [L.address,     [company.address1, company.postal_code].filter(Boolean).join(' '), L.multi_site, company.multi_site],
        [L.linkedin,    company.linkedin,          L.instagram,   company.instagram],
        [L.whatsapp,    company.whatsapp,          L.last_contact,company.last_contact ? String(company.last_contact).slice(0,10) : null],
      ];

      for (const [la, va, lb, vb] of compRows) {
        lCell(ws.getCell(`A${r}`), la);
        dCell(ws.getCell(`B${r}`), va);
        lCell(ws.getCell(`C${r}`), lb);
        dCell(ws.getCell(`D${r}`), vb);
        ws.getRow(r).height = 20; r++;
      }

      // ── SECCIÓN: Perfil comercial ────────────────────────────────────────
      ws.mergeCells(`A${r}:D${r}`);
      hCell(ws.getCell(`A${r}`), L.section_commercial, { bg: C.subheader });
      ws.getRow(r).height = 22; r++;

      const commRows = [
        [L.brands,      company.brands,            L.channels,    company.sales_channels],
        [L.supplier,    company.supplier,          L.vol_m2,      company.annual_vol_m2],
        [L.turnover,    company.turnover_usd,      '',            ''],
      ];

      for (const [la, va, lb, vb] of commRows) {
        lCell(ws.getCell(`A${r}`), la);
        dCell(ws.getCell(`B${r}`), va);
        lCell(ws.getCell(`C${r}`), lb);
        dCell(ws.getCell(`D${r}`), vb);
        ws.getRow(r).height = 20; r++;
      }

      // ── SECCIÓN: Seguimiento ─────────────────────────────────────────────
      ws.mergeCells(`A${r}:D${r}`);
      hCell(ws.getCell(`A${r}`), L.section_followup, { bg: C.subheader });
      ws.getRow(r).height = 22; r++;

      const followRows = [
        { label: L.todo,     val: company.todo_list },
        { label: L.progress, val: company.current_progress },
        { label: L.notes,    val: company.notes },
      ];

      for (const { label, val } of followRows) {
        ws.mergeCells(`A${r}:A${r}`);
        lCell(ws.getCell(`A${r}`), label);
        ws.mergeCells(`B${r}:D${r}`);
        dCell(ws.getCell(`B${r}`), val);
        ws.getRow(r).height = 36; r++;
      }

      // ── SECCIÓN: Contactos ───────────────────────────────────────────────
      r++;
      ws.mergeCells(`A${r}:D${r}`);
      hCell(ws.getCell(`A${r}`), L.section_contacts, { bg: C.subheader });
      ws.getRow(r).height = 22; r++;

      // Cabecera de tabla
      hCell(ws.getCell(`A${r}`), L.c_name,     { bg: C.accent, fg: C.text, h: 'left' });
      hCell(ws.getCell(`B${r}`), L.c_title,    { bg: C.accent, fg: C.text, h: 'left' });
      hCell(ws.getCell(`C${r}`), L.c_email,    { bg: C.accent, fg: C.text, h: 'left' });
      hCell(ws.getCell(`D${r}`), L.c_phone,    { bg: C.accent, fg: C.text, h: 'left' });
      ws.getRow(r).height = 20; r++;

      if (contacts.length === 0) {
        ws.mergeCells(`A${r}:D${r}`);
        dCell(ws.getCell(`A${r}`), L.no_contacts);
        ws.getRow(r).height = 20; r++;
      } else {
        for (const c of contacts) {
          dCell(ws.getCell(`A${r}`), c.name);
          dCell(ws.getCell(`B${r}`), c.title);
          dCell(ws.getCell(`C${r}`), c.email);
          dCell(ws.getCell(`D${r}`), [c.phone, c.whatsapp].filter(Boolean).join(' / '));
          ws.getRow(r).height = 20; r++;
          // Fila de redes sociales si existen
          if (c.linkedin || c.instagram || c.notes) {
            lCell(ws.getCell(`A${r}`), 'LinkedIn / Instagram');
            dCell(ws.getCell(`B${r}`), [c.linkedin, c.instagram].filter(Boolean).join('  ·  '));
            lCell(ws.getCell(`C${r}`), L.c_notes);
            dCell(ws.getCell(`D${r}`), c.notes);
            ws.getRow(r).height = 20; r++;
          }
        }
      }

      // Pie — fecha de exportación
      r++;
      ws.mergeCells(`A${r}:D${r}`);
      const footCell = ws.getCell(`A${r}`);
      footCell.value = `${L.exported}: ${new Date().toISOString().slice(0,10)}`;
      footCell.font  = { name: 'Calibri', size: 9, italic: true, color: { argb: '888888' } };
      footCell.alignment = { horizontal: 'right' };

      return ws;
    }

    // ── Labels EN ────────────────────────────────────────────────────────────
    const EN = {
      title:              'BBL Floor — Customer Profile',
      section_company:    'COMPANY INFORMATION',
      phone:              'Phone',
      website:            'Website',
      address:            'Address',
      multi_site:         'Multi-site',
      linkedin:           'LinkedIn',
      instagram:          'Instagram',
      whatsapp:           'WhatsApp',
      last_contact:       'Last Contact',
      section_commercial: 'COMMERCIAL PROFILE',
      brands:             'Brands / Products',
      channels:           'Sales Channels',
      supplier:           'Current Supplier',
      vol_m2:             'Annual Volume (m²)',
      turnover:           'Turnover (USD)',
      section_followup:   'FOLLOW-UP',
      todo:               'To-Do / Next Steps',
      progress:           'Current Progress',
      notes:              'Notes',
      section_contacts:   'CONTACTS',
      c_name:             'Name',
      c_title:            'Title',
      c_email:            'Email',
      c_phone:            'Phone / WhatsApp',
      c_notes:            'Notes',
      no_contacts:        'No contacts registered',
      exported:           'Exported',
    };

    // ── Labels CN ────────────────────────────────────────────────────────────
    const CN = {
      title:              'BBL地板 — 客户档案',
      section_company:    '公司信息',
      phone:              '电话',
      website:            '网站',
      address:            '地址',
      multi_site:         '多门店',
      linkedin:           'LinkedIn',
      instagram:          'Instagram',
      whatsapp:           'WhatsApp',
      last_contact:       '最近联系',
      section_commercial: '商业档案',
      brands:             '品牌 / 产品',
      channels:           '销售渠道',
      supplier:           '当前供应商',
      vol_m2:             '年销量 (m²)',
      turnover:           '营业额 (USD)',
      section_followup:   '跟进情况',
      todo:               '待办 / 下一步',
      progress:           '当前进展',
      notes:              '备注',
      section_contacts:   '联系人',
      c_name:             '姓名',
      c_title:            '职位',
      c_email:            '邮箱',
      c_phone:            '电话 / WhatsApp',
      c_notes:            '备注',
      no_contacts:        '暂无联系人',
      exported:           '导出日期',
    };

    buildSheet('EN', EN);
    buildSheet('CN', CN);

    const slug     = (company.name || 'empresa').replace(/[^a-zA-Z0-9]/g, '_').slice(0, 24);
    const filename = `BBL_CustomerProfile_${slug}.xlsx`;

    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
    await wb.xlsx.write(res);
    res.end();
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── POST /api/companies ──────────────────────────────────────────────────────
router.post('/', async (req, res) => {
  try {
    const f = req.body;
    const row = await db.q1(
      `INSERT INTO companies
         (name, phone, country, city, state_region, postal_code, address1, multi_site,
          brands, website, sales_channels, supplier,
          annual_vol_m2, turnover_usd, last_contact,
          todo_list, current_progress, notes)
       VALUES ($1,$2,$3,$4,$5,$6,$7,$8,$9,$10,$11,$12,$13,$14,$15,$16,$17,$18)
       RETURNING *`,
      [f.name, f.phone, f.country, f.city, f.state_region, f.postal_code, f.address1, f.multi_site,
       f.brands, f.website, f.sales_channels, f.supplier,
       f.annual_vol_m2, f.turnover_usd, f.last_contact||null,
       f.todo_list, f.current_progress, f.notes]
    );
    res.status(201).json(row);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── PUT /api/companies/:id ───────────────────────────────────────────────────
router.put('/:id', async (req, res) => {
  try {
    const f = req.body;
    const row = await db.q1(
      `UPDATE companies SET
         name=$1, phone=$2, country=$3, city=$4, state_region=$5, postal_code=$6,
         address1=$7, multi_site=$8, brands=$9, website=$10, sales_channels=$11,
         supplier=$12, annual_vol_m2=$13, turnover_usd=$14, last_contact=$15,
         todo_list=$16, current_progress=$17, notes=$18
       WHERE id=$19 RETURNING *`,
      [f.name, f.phone, f.country, f.city, f.state_region, f.postal_code,
       f.address1, f.multi_site, f.brands, f.website, f.sales_channels,
       f.supplier, f.annual_vol_m2, f.turnover_usd, f.last_contact||null,
       f.todo_list, f.current_progress, f.notes,
       req.params.id]
    );
    if (!row) return res.status(404).json({ error: 'Not found' });
    res.json(row);
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ── DELETE /api/companies/:id ────────────────────────────────────────────────
router.delete('/:id', async (req, res) => {
  try {
    await db.q('DELETE FROM companies WHERE id=$1', [req.params.id]);
    res.json({ ok: true });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

module.exports = router;
