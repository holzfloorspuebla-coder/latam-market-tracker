// lib/bbl-excel.js — Excel de BBL con 3 hojas: Survey + Meeting Minutes (varias actas) + Key Points
// Se copian estilos/medidas de templates/BBL_Templates.xlsx a un libro NUEVO (no se reescribe la plantilla).
const path    = require('path');
const ExcelJS = require('exceljs');

const TEMPLATE      = path.join(__dirname, '..', 'templates', 'BBL_Templates.xlsx');
const SHEET_SURVEY  = 'Customer Background Survey (EN)';
const SHEET_MEETING = 'Customer Meeting Minutes (EN)';
const SHEET_SUMMARY = 'Key Points Summary';

// pg devuelve DATE como objeto Date (hora local del servidor)
const d10 = v => {
  if (!v) return '';
  if (v instanceof Date) {
    const p = n => String(n).padStart(2, '0');
    return `${v.getFullYear()}-${p(v.getMonth() + 1)}-${p(v.getDate())}`;
  }
  return String(v).slice(0, 10);
};
const arr = v => (Array.isArray(v) ? v : JSON.parse(v || '[]'));

// Campos de la encuesta (en orden de secciones). Los 3 primeros de "meta" no cuentan para el avance.
const META_FIELDS = ['file_no', 'prepared_by', 'prepared_date'];
const SURVEY_FIELDS = [
  'country_region', 'business_type', 'company_full_name', 'company_short_name', 'company_type',
  'established_date', 'website', 'registered_address', 'contact_info', 'industry_products', 'business_scope',
  'num_employees', 'annual_output', 'revenue_profit', 'core_competitiveness', 'industries_served', 'end_customers',
  'decision_maker', 'influencer', 'buyer', 'end_user', 'founders_background', 'key_staff',
  'religion', 'major_holidays', 'local_customs', 'preferred_comm', 'payment_terms', 'procurement_req',
  'product_criteria', 'delay_tolerance',
  'procurement_model', 'products_cooperated', 'current_suppliers', 'avg_order_value', 'annual_purchase_freq', 'purchase_cycle',
  'industry_recognition', 'brand_positioning', 'special_licenses',
  'objections', 'pain_points', 'solutions', 'remarks',
];

const blank = v => v == null || String(v).trim() === '';

// ── Datos de la encuesta: lo capturado + lo que el CRM ya sabe ───────────────
async function loadSurvey(db, companyId) {
  const company = await db.q1('SELECT * FROM companies WHERE id=$1', [companyId]);
  if (!company) return null;
  const primary = await db.q1(
    `SELECT name, title, phone, email FROM contacts WHERE company_id=$1
      ORDER BY is_primary DESC NULLS LAST, id LIMIT 1`, [companyId]);
  const profile = await db.q1('SELECT * FROM customer_profiles WHERE company_id=$1', [companyId]);
  const defaults = {
    company_full_name:  company.name,
    country_region:     company.country,
    website:            company.website,
    registered_address: [company.address1, company.city, company.state_region, company.postal_code, company.country].filter(Boolean).join(', '),
    contact_info:       primary ? [primary.name, primary.title, primary.phone, primary.email].filter(Boolean).join(' / ') : '',
    prepared_by:        'Luis Castromán',
    prepared_date:      d10(new Date()),
  };
  const merged = {};
  [...META_FIELDS, ...SURVEY_FIELDS].forEach(k => {
    const own = profile ? profile[k] : null;
    merged[k] = !blank(own) ? (k === 'prepared_date' ? d10(own) : own) : (defaults[k] || '');
  });
  const filled = SURVEY_FIELDS.filter(k => profile && !blank(profile[k])).length;
  return {
    company, profile, defaults, merged, filled, total: SURVEY_FIELDS.length,
    key_points: profile ? (profile.key_points || '') : '',
  };
}

// ── helpers de copia de plantilla ────────────────────────────────────────────
function mergesOf(src) {
  const by = {};
  Object.keys(src._merges || {}).forEach(k => {
    const rg = src._merges[k].range || k;
    const mm = rg.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/);
    if (mm && mm[2] === mm[4]) (by[+mm[2]] = by[+mm[2]] || []).push([mm[1], mm[3]]);
  });
  return by;
}
function plain(v) {
  if (v && typeof v === 'object' && !(v instanceof Date)) {
    if (v.richText) return v.richText.map(t => t.text).join('');
    return v.result != null ? v.result : '';
  }
  return v;
}
function copyRow(src, ws, merges, tr, dr) {
  const sRow = src.getRow(tr);
  for (let c = 1; c <= 8; c++) {
    const sc = sRow.getCell(c), dc = ws.getCell(dr, c);
    dc.value = plain(sc.value);
    dc.style = JSON.parse(JSON.stringify(sc.style || {}));
  }
  (merges[tr] || []).forEach(([a, b]) => ws.mergeCells(`${a}${dr}:${b}${dr}`));
  ws.getRow(dr).height = sRow.height || 15;
}
function fitHeight(texts) {
  const lines = texts.reduce((mx, [text, chars]) => {
    const l = String(text == null ? '' : text).split('\n')
      .reduce((a, seg) => a + Math.max(1, Math.ceil(seg.length / chars)), 0);
    return Math.max(mx, l);
  }, 1);
  return Math.max(15, lines * 14 + 6);
}
function setv(ws, r, col, value) {
  const c = ws.getCell(`${col}${r}`);
  c.value = value == null ? '' : value;
  c.alignment = Object.assign({}, c.alignment || {}, { wrapText: true, vertical: 'top' });
}
function grow(ws, r, texts) { const h = fitHeight(texts); if (h > (ws.getRow(r).height || 15)) ws.getRow(r).height = h; }

const STATUS_LIST = '"Not Started,In Progress,Completed,Delayed,Cancelled"';
const FORMAT_LIST = '"Online,On-site,Phone,Video,Other"';

// ── Hoja 1: Customer Background Survey ───────────────────────────────────────
function writeSurvey(wb, tplSheet, survey) {
  const ws = wb.addWorksheet(SHEET_SURVEY, {
    views: [{ showGridLines: false, zoomScale: 85 }],
    pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });
  for (let c = 1; c <= 8; c++) ws.getColumn(c).width = tplSheet.getColumn(c).width || 9;
  const merges = mergesOf(tplSheet);
  const lastRow = 42;
  for (let r = 1; r <= lastRow; r++) copyRow(tplSheet, ws, merges, r, r);

  const M = survey.merged;
  const map = {
    B2: 'file_no', D2: 'prepared_by', F2: 'prepared_date', H2: 'company_full_name',
    B4: 'country_region', F4: 'business_type', B5: 'company_full_name', B6: 'company_short_name',
    F6: 'established_date', B7: 'company_type', F7: 'website', B8: 'registered_address', B9: 'contact_info',
    B10: 'industry_products', B11: 'business_scope',
    B13: 'num_employees', F13: 'annual_output', B14: 'revenue_profit', B15: 'core_competitiveness',
    B16: 'industries_served', F16: 'end_customers',
    B18: 'decision_maker', F18: 'influencer', B19: 'buyer', F19: 'end_user', B20: 'founders_background', B21: 'key_staff',
    B23: 'religion', F23: 'major_holidays', B24: 'local_customs', F24: 'preferred_comm',
    B25: 'payment_terms', F25: 'procurement_req', B26: 'product_criteria', F26: 'delay_tolerance',
    B28: 'procurement_model', F28: 'products_cooperated', B29: 'current_suppliers',
    B30: 'avg_order_value', F30: 'annual_purchase_freq', B31: 'purchase_cycle',
    B33: 'industry_recognition', B34: 'brand_positioning', B35: 'special_licenses',
    B37: 'objections', B38: 'pain_points', B39: 'solutions', B40: 'remarks',
  };
  // textos de ayuda (sustituyen a "See Filling Guide", hoja que ya no existe)
  const hints = {
    B13: 'Large: over 1,000 · Medium: 100-1,000 · Small: 10-100 · Micro: under 10',
    F13: 'Large: over USD 1B · Medium: USD 100M-1B · Small: USD 5M-10M',
    B31: 'A = fewer than 12 times a year · B = weekly or more · C = monthly',
  };
  Object.keys(map).forEach(addr => {
    const col = addr[0], row = +addr.slice(1), v = M[map[addr]];
    const c = ws.getCell(addr);
    if (!blank(v)) setv(ws, row, col, v);
    else if (hints[addr]) { c.value = hints[addr]; }
    const hasPair = col === 'B' && !!map[`F${row}`];
    const half = col === 'F' ? 36 : (hasPair ? 40 : 100);
    if (!blank(v)) grow(ws, row, [[v, half]]);
  });
  ws.getCell('A31').value = 'Purchase Cycle (A/B/C) & Process';
  ws.getCell('A42').value = 'Note: * = required; light blue = field labels, white = input area.';
  ws.pageSetup.printArea = `A1:H${lastRow}`;
  return ws;
}

// ── Hoja 2: actas (más reciente arriba) ──────────────────────────────────────
function writeMeetings(wb, tplSheet, meetings, company) {
  const ws = wb.addWorksheet(SHEET_MEETING, {
    views: [{ showGridLines: false, zoomScale: 85 }],
    pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });
  for (let c = 1; c <= 8; c++) ws.getColumn(c).width = tplSheet.getColumn(c).width || 9;
  const merges = mergesOf(tplSheet);
  let dr = 0;
  const cp = tr => { dr += 1; copyRow(tplSheet, ws, merges, tr, dr); return dr; };

  const list = meetings.length ? meetings : [null];
  list.forEach((m, idx) => {
    if (idx > 0) dr += 2;                                    // 2 filas en blanco entre actas
    const agenda  = m ? arr(m.agenda) : [];
    const actions = m ? arr(m.action_items) : [];
    const mm = m || {};
    const base = dr;                                         // filas 1-8 del bloque
    for (let tr = 1; tr <= 8; tr++) cp(tr);
    const R = n => base + n;
    setv(ws, R(2), 'B', mm.meeting_no); setv(ws, R(2), 'D', d10(mm.meeting_date)); setv(ws, R(2), 'F', mm.meeting_time);
    const subj = mm.subject ? `${company.name} — ${mm.subject}` : company.name;
    setv(ws, R(3), 'B', subj); setv(ws, R(3), 'F', mm.meeting_format);
    setv(ws, R(4), 'B', [mm.location, [company.city, company.country].filter(Boolean).join(', ')].filter(Boolean).join(' · '));
    setv(ws, R(4), 'F', mm.prepared_by);
    setv(ws, R(5), 'B', mm.our_attendees); setv(ws, R(6), 'B', mm.customer_attendees);
    grow(ws, R(3), [[subj, 55]]); grow(ws, R(5), [[mm.our_attendees, 110]]); grow(ws, R(6), [[mm.customer_attendees, 110]]);
    ws.getCell(`F${R(3)}`).dataValidation = { type: 'list', allowBlank: true, formulae: [FORMAT_LIST] };

    const nA = Math.max(5, agenda.length);
    for (let i = 0; i < nA; i++) {
      const r = cp(9 + Math.min(i, 4)); const a = agenda[i];
      setv(ws, r, 'A', i + 1);
      if (a) {
        setv(ws, r, 'B', a.topic); setv(ws, r, 'C', a.discussion); setv(ws, r, 'D', a.customer); setv(ws, r, 'E', a.conclusion);
        grow(ws, r, [[a.topic, 14], [a.discussion, 20], [a.customer, 22], [a.conclusion, 64]]);
      }
    }
    cp(14); const rc = cp(15); setv(ws, rc, 'B', mm.conclusions); grow(ws, rc, [[mm.conclusions, 120]]);
    cp(16); cp(17);
    const nB = Math.max(5, actions.length); const firstAct = dr + 1;
    for (let i = 0; i < nB; i++) {
      const r = cp(18 + Math.min(i, 4)); const a = actions[i];
      setv(ws, r, 'A', i + 1);
      if (a) {
        setv(ws, r, 'B', a.action); setv(ws, r, 'D', a.responsible); setv(ws, r, 'E', d10(a.due_date));
        setv(ws, r, 'F', a.status); setv(ws, r, 'G', a.remarks);
        grow(ws, r, [[a.action, 40], [a.responsible, 26], [a.remarks, 32]]);
      }
      ws.getCell(`F${r}`).dataValidation = { type: 'list', allowBlank: true, formulae: [STATUS_LIST] };
    }
    ws.addConditionalFormatting({
      ref: `F${firstAct}:F${dr}`,
      rules: [
        { type: 'cellIs', operator: 'equal', formulae: ['"Completed"'], priority: 1,
          style: { font: { color: { argb: 'FF006100' } }, fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFC6EFCE' } } } },
        { type: 'cellIs', operator: 'equal', formulae: ['"Delayed"'], priority: 2,
          style: { font: { color: { argb: 'FF9C6500' } }, fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFEB9C' } } } },
      ],
    });
    const rs = cp(23); setv(ws, rs, 'B', mm.completion_summary); grow(ws, rs, [[mm.completion_summary, 120]]);
    cp(24); const rn = cp(25); setv(ws, rn, 'B', mm.new_info); grow(ws, rn, [[mm.new_info, 120]]);
    cp(26); const rx = cp(27);
    const next = [d10(mm.next_meeting_date), mm.next_meeting_loc, mm.next_meeting_topics].filter(Boolean).join(' · ');
    setv(ws, rx, 'B', next); grow(ws, rx, [[next, 120]]);
    cp(28); const r1 = cp(29); const r2 = cp(30);
    setv(ws, r1, 'B', [mm.prepared_by, mm.prepared_title].filter(Boolean).join(', ')); setv(ws, r1, 'F', mm.customer_signature);
    setv(ws, r2, 'B', d10(mm.sign_date)); setv(ws, r2, 'F', mm.reviewed_by);
  });
  ws.pageSetup.printArea = `A1:H${dr}`;
  return ws;
}

// ── Hoja 3: resumen con puntos clave ─────────────────────────────────────────
function writeSummary(wb, company, meetings, keyPoints) {
  const FONT = '微软雅黑';
  const ws = wb.addWorksheet(SHEET_SUMMARY, {
    views: [{ showGridLines: false, zoomScale: 100 }],
    pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });
  ws.getColumn(1).width = 26; ws.getColumn(2).width = 110;
  const thin = { style: 'thin', color: { argb: 'FFBFBFBF' } };
  const border = { top: thin, bottom: thin, left: thin, right: thin };
  const fill = argb => ({ type: 'pattern', pattern: 'solid', fgColor: { argb } });
  const title = (r, text, bg, size) => {
    ws.mergeCells(`A${r}:B${r}`);
    const c = ws.getCell(`A${r}`);
    c.value = text; c.font = { name: FONT, bold: true, size, color: { argb: 'FFFFFFFF' } };
    c.fill = fill(bg); c.alignment = { horizontal: r === 1 ? 'center' : 'left', vertical: 'middle' };
    ws.getRow(r).height = r === 1 ? 32 : 22;
  };
  const row = (r, label, value) => {
    const a = ws.getCell(`A${r}`), b = ws.getCell(`B${r}`);
    a.value = label; a.font = { name: FONT, bold: true, size: 10 }; a.fill = fill('FFD9E2F3'); a.border = border;
    a.alignment = { vertical: 'top', wrapText: true };
    b.value = value == null ? '' : value; b.font = { name: FONT, size: 10 }; b.fill = fill('FFFFFFFF'); b.border = border;
    b.alignment = { vertical: 'top', wrapText: true };
  };
  title(1, 'Customer Key Points Summary', 'FF2F5597', 15);
  row(2, 'Customer', company.name);
  row(3, 'Country', [company.city, company.country].filter(Boolean).join(', '));
  row(4, 'Meetings on file', String(meetings.length));
  row(5, 'Latest meeting', meetings.length ? d10(meetings[0].meeting_date) : '—');
  title(6, 'Key Points', 'FF4472C4', 11);
  ws.mergeCells('A7:B7');
  const k = ws.getCell('A7');
  k.value = blank(keyPoints) ? '(No key points yet.)' : String(keyPoints);
  k.font = { name: FONT, size: 10, italic: blank(keyPoints) }; k.fill = fill('FFFFFFFF'); k.border = border;
  k.alignment = { vertical: 'top', wrapText: true };
  ws.getRow(7).height = Math.min(409, fitHeight([[k.value, 125]]) + 10);
  ws.getCell('A9').value = `Generated: ${d10(new Date())}`;
  ws.getCell('A9').font = { name: FONT, size: 9, italic: true, color: { argb: 'FF888888' } };
  ws.pageSetup.printArea = 'A1:B9';
  return ws;
}

// ── API principal ────────────────────────────────────────────────────────────
// meetings: ya ordenadas de más reciente a más antigua (cada una con campos de meeting_minutes)
async function buildBblExcel({ survey, meetings }) {
  const tpl = new ExcelJS.Workbook();
  await tpl.xlsx.readFile(TEMPLATE);
  const tS = tpl.getWorksheet(SHEET_SURVEY), tM = tpl.getWorksheet(SHEET_MEETING);
  if (!tS || !tM) throw new Error('La plantilla templates/BBL_Templates.xlsx no tiene las hojas esperadas');
  const wb = new ExcelJS.Workbook();
  wb.creator = 'BBL Floor LATAM';
  writeSurvey(wb, tS, survey);
  writeMeetings(wb, tM, meetings, survey.company);
  writeSummary(wb, survey.company, meetings, survey.key_points);
  return Buffer.from(await wb.xlsx.writeBuffer());
}

module.exports = { buildBblExcel, loadSurvey, d10, arr, blank, SURVEY_FIELDS, META_FIELDS };
