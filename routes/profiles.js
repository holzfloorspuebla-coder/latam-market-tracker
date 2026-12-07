// routes/profiles.js — CRUD + export Excel para Customer Background Survey
const express = require('express');
const router  = express.Router();
const db      = require('../db');
const ExcelJS = require('exceljs');
const { requireAuth } = require('../middleware/auth');

router.use(requireAuth);

// ── GET /api/profiles?client_id=X ────────────────────────────────────────
router.get('/', async (req, res) => {
  try {
    const { client_id } = req.query;
    const rows = client_id
      ? await db.q('SELECT * FROM customer_profiles WHERE client_id=$1 ORDER BY created_at DESC', [client_id])
      : await db.q('SELECT cp.*, c.name AS client_name FROM customer_profiles cp LEFT JOIN clients c ON c.id=cp.client_id ORDER BY cp.created_at DESC LIMIT 200');
    res.json(rows);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── GET /api/profiles/:id ─────────────────────────────────────────────────
router.get('/:id', async (req, res) => {
  try {
    const row = await db.q1('SELECT * FROM customer_profiles WHERE id=$1', [req.params.id]);
    if (!row) return res.status(404).json({ error: 'Not found' });
    res.json(row);
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ── POST /api/profiles ────────────────────────────────────────────────────
router.post('/', async (req, res) => {
  try {
    const f = req.body;
    const fields = [
      'client_id','company_full_name','company_short_name','country_region',
      'business_type','company_type','established_date','website','registered_address',
      'contact_info','industry_products','business_scope','num_employees',
      'annual_output','revenue_profit','core_competitiveness','industries_served',
      'end_customers','decision_maker','influencer','buyer','end_user',
      'founders_background','key_staff','religion','major_holidays','local_customs',
      'preferred_comm','payment_terms','procurement_req','product_criteria',
      'delay_tolerance','procurement_model','products_cooperated','current_suppliers',
      'avg_order_value','annual_purchase_freq','purchase_cycle','industry_recognition',
      'brand_positioning','special_licenses','objections','pain_points','solutions',
      'remarks','file_no','prepared_by','prepared_date'
    ];
    const vals = fields.map(f2 => f[f2] ?? null);
    vals.push(req.user?.id || null);
    const placeholders = fields.map((_, i) => `$${i + 1}`).join(',');
    const row = await db.q1(
      `INSERT INTO customer_profiles (${fields.join(',')},created_by)
       VALUES (${placeholders},$${fields.length + 1}) RETURNING *`,
      vals
    );
    res.status(201).json(row);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── PUT /api/profiles/:id ─────────────────────────────────────────────────
router.put('/:id', async (req, res) => {
  try {
    const f = req.body;
    const fields = [
      'client_id','company_full_name','company_short_name','country_region',
      'business_type','company_type','established_date','website','registered_address',
      'contact_info','industry_products','business_scope','num_employees',
      'annual_output','revenue_profit','core_competitiveness','industries_served',
      'end_customers','decision_maker','influencer','buyer','end_user',
      'founders_background','key_staff','religion','major_holidays','local_customs',
      'preferred_comm','payment_terms','procurement_req','product_criteria',
      'delay_tolerance','procurement_model','products_cooperated','current_suppliers',
      'avg_order_value','annual_purchase_freq','purchase_cycle','industry_recognition',
      'brand_positioning','special_licenses','objections','pain_points','solutions',
      'remarks','file_no','prepared_by','prepared_date'
    ];
    const sets = fields.map((f2, i) => `${f2}=$${i + 1}`).join(',');
    const vals = fields.map(f2 => f[f2] ?? null);
    vals.push(req.params.id);
    const row = await db.q1(
      `UPDATE customer_profiles SET ${sets}, updated_at=now() WHERE id=$${fields.length + 1} RETURNING *`,
      vals
    );
    if (!row) return res.status(404).json({ error: 'Not found' });
    res.json(row);
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

// ── DELETE /api/profiles/:id ──────────────────────────────────────────────
router.delete('/:id', async (req, res) => {
  try {
    await db.q('DELETE FROM customer_profiles WHERE id=$1', [req.params.id]);
    res.json({ ok: true });
  } catch (e) { res.status(500).json({ error: e.message }); }
});

// ── GET /api/profiles/:id/export — Customer Background Survey Excel ───────
router.get('/:id/export', async (req, res) => {
  try {
    const p = await db.q1('SELECT * FROM customer_profiles WHERE id=$1', [req.params.id]);
    if (!p) return res.status(404).json({ error: 'Not found' });

    const wb = new ExcelJS.Workbook();

    function addSurveySheet(ws, lang) {
      const isEN = lang === 'en';
      const hdrFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD6E4F0' } };
      const titleFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E79' } };
      const sectionFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFBDD7EE' } };
      const labelFont = { name: 'Arial', size: 10, bold: true };
      const valFont   = { name: 'Arial', size: 10 };

      ws.getColumn(1).width = 35;
      ws.getColumn(2).width = 60;

      function addTitle(text) {
        const r = ws.addRow([text]);
        r.getCell(1).font = { name: 'Arial', size: 13, bold: true, color: { argb: 'FFFFFFFF' } };
        r.getCell(1).fill = titleFill;
        r.getCell(1).alignment = { horizontal: 'center' };
        ws.mergeCells(`A${r.number}:B${r.number}`);
        r.height = 28;
      }

      function addSection(text) {
        const r = ws.addRow([text]);
        r.getCell(1).font = { name: 'Arial', size: 11, bold: true, color: { argb: 'FF1F4E79' } };
        r.getCell(1).fill = sectionFill;
        ws.mergeCells(`A${r.number}:B${r.number}`);
        r.height = 20;
      }

      function addField(label, value) {
        const r = ws.addRow([label, value || '']);
        r.getCell(1).font = labelFont;
        r.getCell(1).fill = hdrFill;
        r.getCell(1).alignment = { wrapText: true, vertical: 'top' };
        r.getCell(2).font = valFont;
        r.getCell(2).alignment = { wrapText: true, vertical: 'top' };
        r.getCell(1).border = { right: { style: 'thin' }, bottom: { style: 'thin' } };
        r.getCell(2).border = { bottom: { style: 'thin' } };
        r.height = 20;
      }

      if (isEN) {
        addTitle('Customer Background Survey (Overseas Sales)');
        addField('File No.', p.file_no);
        addField('Prepared by', p.prepared_by);
        addField('Date', p.prepared_date);
        addField('Customer', p.company_full_name);

        addSection('I. Company Basic Information');
        addField('Country / Region', p.country_region);
        addField('Business Type', p.business_type);
        addField('* Company Full Name', p.company_full_name);
        addField('Short Name', p.company_short_name);
        addField('Date of Establishment', p.established_date);
        addField('Company Type', p.company_type);
        addField('Website', p.website);
        addField('Registered Address', p.registered_address);
        addField('Contact - Name / Title / Phone / Email', p.contact_info);
        addField('Industry & Products', p.industry_products);
        addField('Business Scope & Status', p.business_scope);

        addSection('II. Scale & Performance');
        addField('No. of Employees', p.num_employees);
        addField('Annual Output Value', p.annual_output);
        addField('Revenue / Net Profit', p.revenue_profit);
        addField('Core Competitiveness', p.core_competitiveness);
        addField('Industries Served', p.industries_served);
        addField('End Customers', p.end_customers);

        addSection('III. Buyer Roles & Key Personnel');
        addField('Decision Maker - Title / Pain Points', p.decision_maker);
        addField('Influencer - Title / Pain Points', p.influencer);
        addField('Buyer - Title / Pain Points', p.buyer);
        addField('User - Title / Pain Points', p.end_user);
        addField('Founder / CEO - Names & Background', p.founders_background);
        addField('Key Technical / Business Staff', p.key_staff);

        addSection('IV. Business Culture & Communication');
        addField('Religion', p.religion);
        addField('Major Holidays', p.major_holidays);
        addField('Local Customs', p.local_customs);
        addField('Preferred Communication', p.preferred_comm);
        addField('Preferred Payment Terms', p.payment_terms);
        addField('Procurement Requirements', p.procurement_req);
        addField('Key Product Selection Criteria', p.product_criteria);
        addField('Attitude Toward Delays', p.delay_tolerance);

        addSection('V. Procurement');
        addField('Procurement Model', p.procurement_model);
        addField('Products Cooperated', p.products_cooperated);
        addField('Current Suppliers / Sources', p.current_suppliers);
        addField('Avg. Order Value / Volume', p.avg_order_value);
        addField('Annual Purchase Frequency', p.annual_purchase_freq);
        addField('Purchase Cycle & Process', p.purchase_cycle);

        addSection('VI. Reputation & Compliance');
        addField('Industry Recognition / Awards / Certifications', p.industry_recognition);
        addField('Brand Positioning / Reputation', p.brand_positioning);
        addField('Special Licenses or Regulatory Requirements', p.special_licenses);

        addSection('VII. Pain Points & Solutions');
        addField('Objections to Overcome', p.objections);
        addField('Pain Points', p.pain_points);
        addField('Solutions', p.solutions);
        addField('Remarks', p.remarks);
      } else {
        addTitle('客户背景调查表（海外销售）');
        addField('档案编号', p.file_no);
        addField('建档人', p.prepared_by);
        addField('建档日期', p.prepared_date);
        addField('客户名称', p.company_full_name);

        addSection('一、企业基本信息');
        addField('国别 / 地区', p.country_region);
        addField('客户经营类型', p.business_type);
        addField('* 公司名称 - 全称', p.company_full_name);
        addField('公司简称', p.company_short_name);
        addField('成立日期', p.established_date);
        addField('公司类型', p.company_type);
        addField('公司网址', p.website);
        addField('注册地址', p.registered_address);
        addField('联系人 - 姓名 / 职位 / 电话 / 邮箱', p.contact_info);
        addField('行业与产品', p.industry_products);
        addField('业务范围与经营状况', p.business_scope);

        addSection('二、经营规模与业绩');
        addField('员工人数', p.num_employees);
        addField('年产值', p.annual_output);
        addField('营业收入 / 净利润', p.revenue_profit);
        addField('核心竞争力', p.core_competitiveness);
        addField('客户服务的行业', p.industries_served);
        addField('客户的客户', p.end_customers);

        addSection('三、买家角色与关键人员');
        addField('决策者 - 岗位 / 痛点需求', p.decision_maker);
        addField('影响者 - 岗位 / 痛点需求', p.influencer);
        addField('购买者 - 岗位 / 痛点需求', p.buyer);
        addField('使用者 - 岗位 / 痛点需求', p.end_user);
        addField('创始人/董事长、总经理/CEO', p.founders_background);
        addField('主要技术/业务骨干', p.key_staff);

        addSection('四、商务文化与沟通偏好');
        addField('宗教', p.religion);
        addField('主要假期', p.major_holidays);
        addField('风俗习惯', p.local_customs);
        addField('常用沟通方式', p.preferred_comm);
        addField('习惯付款方式', p.payment_terms);
        addField('货购要求', p.procurement_req);
        addField('看重产品的哪些要素', p.product_criteria);
        addField('对拖延的接受程度', p.delay_tolerance);

        addSection('五、采购情况');
        addField('采购模式', p.procurement_model);
        addField('合作产品', p.products_cooperated);
        addField('现有供应商 / 采购来源', p.current_suppliers);
        addField('平均单笔订单金额/量', p.avg_order_value);
        addField('年采购次数', p.annual_purchase_freq);
        addField('采购周期 & 购买流程', p.purchase_cycle);

        addSection('六、声誉与合规');
        addField('行业知名度 / 奖项 / 资质认证', p.industry_recognition);
        addField('品牌定位 / 口碑评价', p.brand_positioning);
        addField('特殊行业许可或监管要求', p.special_licenses);

        addSection('七、痛点与解决方案');
        addField('需要克服的反对意见', p.objections);
        addField('痛点', p.pain_points);
        addField('解决方案', p.solutions);
        addField('备注', p.remarks);
      }
    }

    addSurveySheet(wb.addWorksheet('Customer Background Survey (EN)'), 'en');
    addSurveySheet(wb.addWorksheet('客户背景调查表'), 'cn');

    const name = (p.company_short_name || p.company_full_name || `profile-${p.id}`).replace(/[^a-z0-9]/gi, '_');
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', `attachment; filename="Customer_Background_${name}.xlsx"`);
    await wb.xlsx.write(res);
    res.end();
  } catch (e) { console.error(e); res.status(500).json({ error: e.message }); }
});

module.exports = router;
