'use strict';
// Excel + PDF generation for feedback responses (used for both respondent receipts and admin views).
const path = require('path');
const ExcelJS = require('exceljs');
const PDFDocument = require('pdfkit');

const FONT_DIR = path.join(__dirname, 'fonts');
const TZ = 'Asia/Kolkata';
const ist = (iso) => new Date(iso).toLocaleString('en-GB', { timeZone: TZ, day: '2-digit', month: 'short', year: 'numeric', hour: '2-digit', minute: '2-digit', hour12: false });
const istDate = (iso) => new Date(iso).toLocaleDateString('en-GB', { timeZone: TZ, day: '2-digit', month: 'short', year: 'numeric' });

// ---------------------------------------------------------------- Excel
function buildWorkbook(responses, FORMS, FORM_IDS) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Demonstration Feedback Portal';

  const styleHeader = (ws, height) => {
    const hdr = ws.getRow(1);
    hdr.height = height;
    hdr.eachCell((c) => {
      c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E79' } };
      c.alignment = { wrapText: true, vertical: 'middle', horizontal: 'center' };
    });
    ws.eachRow((row, n) => { if (n > 1) row.eachCell((c) => { c.alignment = { wrapText: true, vertical: 'top' }; }); });
    ws.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: ws.columns.length } };
  };

  // One sheet per form: one row per respondent per company.
  for (const fid of FORM_IDS) {
    const form = FORMS[fid];
    // Personal downloads should contain only forms actually submitted; admin exports keep all form tabs.
    const hasFormData = responses.some((r) => form.companies.some((company) => {
      const a = (r.forms && r.forms[fid] || {})[company];
      return a && Object.values(a).some((v) => Array.isArray(v) ? v.some((x) => String(x || '').trim()) : String(v ?? '').trim() !== '');
    }));
    if (!hasFormData) continue;
    const ws = wb.addWorksheet(form.label + ' Feedback', { views: [{ state: 'frozen', ySplit: 1, xSplit: 2 }] });
    const cols = [
      { header: 'Date', key: 'date', width: 14 }, { header: 'Name', key: 'name', width: 24 },
      { header: 'Designation', key: 'designation', width: 22 }, { header: 'Email Id', key: 'email', width: 32 },
      { header: 'Branch / Department', key: 'branch', width: 24 }, { header: 'Product Name', key: 'product', width: 16 },
      { header: 'Company Name', key: 'company', width: 28 },
    ];
    form.questions.forEach((q) => {
      if (q.type === 'benefits') [1, 2, 3].forEach((i) => cols.push({ header: `${q.label || q.no}. ${q.title} – Benefit ${i}`, key: `${q.key}_${i}`, width: 34 }));
      else cols.push({ header: `${q.label || q.no}. ${q.title}`, key: q.key, width: q.type === 'text' ? 40 : q.type === 'likert' ? 16 : 18 });
    });
    cols.push({ header: 'Submitted At (IST)', key: 'submittedAt', width: 20 });
    ws.columns = cols;
    responses.forEach((r) => {
      form.companies.forEach((company) => {
        const a = (r.forms && r.forms[fid] || {})[company];
        if (!a || !Object.values(a).some((v) => Array.isArray(v) ? v.some((x) => String(x || '').trim()) : String(v ?? '').trim() !== '')) return; // skip forms/companies not answered
        const row = { date: istDate(r.submittedAt), name: r.name, designation: r.designation, email: r.email, branch: r.branch, product: form.product, company, submittedAt: ist(r.submittedAt) };
        form.questions.forEach((q) => {
          if (q.type === 'benefits') [1, 2, 3].forEach((i) => { row[`${q.key}_${i}`] = (a[q.key] || [])[i - 1] || ''; });
          else if (q.type === 'multichoice') row[q.key] = (a[q.key] || []).join('; ');
          else if (q.type === 'likert') row[q.key] = /^[1-5]$/.test(a[q.key]) ? Number(a[q.key]) : (a[q.key] || '');
          else row[q.key] = a[q.key] || '';
        });
        ws.addRow(row);
      });
    });
    styleHeader(ws, form.questions.some((q) => q.type === 'likert') ? 120 : 62);
  }

  const rs = wb.addWorksheet('Respondents', { views: [{ state: 'frozen', ySplit: 1 }] });
  rs.columns = [
    { header: 'Name', key: 'name', width: 24 }, { header: 'Designation', key: 'designation', width: 22 },
    { header: 'Email Id', key: 'email', width: 32 }, { header: 'Branch / Department', key: 'branch', width: 24 },
    { header: 'Submitted At (IST)', key: 'submittedAt', width: 20 },
  ];
  responses.forEach((r) => rs.addRow({ ...r, submittedAt: ist(r.submittedAt) }));
  styleHeader(rs, 30);
  return wb;
}

// ---------------------------------------------------------------- PDF
// Latin text uses Noto Sans; Devanagari (Marathi / Hindi) runs switch to Noto Sans Devanagari.
const DEVA = /([\u0900-\u097F\u1CD0-\u1CFF\uA8E0-\uA8FF\u200C\u200D]+)/;
const isDeva = (s) => DEVA.test(s) && /^[\u0900-\u097F\u1CD0-\u1CFF\uA8E0-\uA8FF\u200C\u200D]+$/.test(s);
const clean = (s) => String(s == null ? '' : s).replace(/[\u0000-\u0008\u000B-\u001F\u007F]/g, '').replace(/\r\n?/g, '\n');

const C = { pri: '#1F4E79', ink: '#1c2b3a', mut: '#5f7183', line: '#d5dde6', band: '#eef3f9' };

function setupDoc(doc) {
  doc.registerFont('L', path.join(FONT_DIR, 'NotoSans-Regular.ttf'));
  doc.registerFont('LB', path.join(FONT_DIR, 'NotoSans-Bold.ttf'));
  doc.registerFont('D', path.join(FONT_DIR, 'NotoSansDevanagari-Regular.ttf'));
  doc.registerFont('DB', path.join(FONT_DIR, 'NotoSansDevanagari-Bold.ttf'));
}

// Write text that may mix Latin and Devanagari. Pass x/y for the first call; later calls flow from doc.y.
function put(doc, text, o = {}) {
  const { bold = false, size = 10, color = C.ink, x, y, width, align, indent, lineGap = 1.5, lineBreak } = o;
  const t = clean(text);
  const parts = t.split(DEVA).filter((p) => p !== '');
  doc.fontSize(size).fillColor(color);
  if (!parts.length) parts.push(' ');
  parts.forEach((p, i) => {
    doc.font(isDeva(p) ? (bold ? 'DB' : 'D') : (bold ? 'LB' : 'L'));
    const opt = { width, align, indent, lineGap, continued: i < parts.length - 1 };
    if (lineBreak === false) opt.lineBreak = false;
    if (i === 0 && x !== undefined) doc.text(p, x, y, opt); else doc.text(p, opt);
  });
}
function height(doc, text, o = {}) {
  const { bold = false, size = 10, width, lineGap = 1.5 } = o;
  doc.font(bold ? 'LB' : 'L').fontSize(size);
  return doc.heightOfString(clean(text) || ' ', { width, lineGap });
}
function ensure(doc, h) {
  if (doc.y + h > doc.page.height - doc.page.margins.bottom - 8) doc.addPage();
}

function renderResponse(doc, r, FORMS, FORM_IDS) {
  const L = doc.page.margins.left, W = doc.page.width - L - doc.page.margins.right;

  // Title bar
  const top = doc.y;
  doc.rect(L, top, W, 46).fill(C.pri);
  put(doc, 'Demonstration Feedback', { x: L + 14, y: top + 8, size: 16, bold: true, color: '#ffffff', width: W - 28 });
  put(doc, 'Janaseva Sahakari Bank (Borivli) Ltd.', { size: 9, color: '#dbe7f3', width: W - 28 });
  doc.y = top + 58;

  // Respondent details
  const rows = [['Name', r.name], ['Designation', r.designation], ['Email Id', r.email], ['Branch / Department', r.branch], ['Submitted on (IST)', ist(r.submittedAt)]];
  rows.forEach(([k, v]) => {
    const h = Math.max(height(doc, v, { width: W - 150 }), 13);
    ensure(doc, h + 6);
    const y = doc.y;
    put(doc, k, { x: L, y, size: 9.5, bold: true, color: C.mut, width: 140 });
    put(doc, v, { x: L + 150, y, size: 10, width: W - 150 });
    doc.y = y + h + 5;
  });
  doc.moveDown(0.4);

  for (const fid of FORM_IDS) {
    const form = FORMS[fid];
    form.companies.forEach((company) => {
      const a = (r.forms && r.forms[fid] || {})[company];
      if (!a || !Object.values(a).some((v) => Array.isArray(v) ? v.some((x) => String(x || '').trim()) : String(v ?? '').trim() !== '')) return; // no answers for this form/company
      const legend = {}; (form.scaleLegend || []).forEach(([v, l]) => { legend[v] = l; });
      ensure(doc, 110);
      doc.moveDown(0.5);
      const y0 = doc.y;
      doc.rect(L, y0, W, 38).fill(C.band);
      doc.rect(L, y0, 4, 38).fill(C.pri);
      put(doc, `${form.label} – ${company}`, { x: L + 14, y: y0 + 6, size: 11.5, bold: true, color: C.pri, width: W - 24 });
      put(doc, `Product Name: ${form.product}     Company Name: ${company}     Date: ${istDate(r.submittedAt)}`, { size: 8.5, color: C.mut, width: W - 24 });
      doc.y = y0 + 46;

      let lastSection = null;
      form.questions.forEach((q) => {
        const lbl = q.label || String(q.no);
        if (q.section && q.section !== lastSection) {
          ensure(doc, 60);
          doc.moveDown(0.3);
          put(doc, q.section, { x: L, y: doc.y, size: 10.5, bold: true, color: C.pri, width: W });
          doc.moveTo(L, doc.y + 1).lineTo(L + W, doc.y + 1).lineWidth(0.6).strokeColor(C.line).stroke();
          doc.y += 6;
        }
        lastSection = q.section || null;

        if (q.type === 'likert') { // compact one-line row: statement on the left, answer on the right
          const v = a[q.key] || '';
          const shown = v ? (v === 'N/A' ? 'N/A' : `${v} – ${legend[v] || ''}`) : '—';
          const h = Math.max(height(doc, `${lbl}  ${q.title}`, { size: 9, width: W - 135 }), 12);
          ensure(doc, h + 6);
          const y = doc.y;
          put(doc, `${lbl}`, { x: L, y, size: 9, bold: true, color: C.mut, width: 34 });
          put(doc, q.title, { x: L + 34, y, size: 9, width: W - 170 });
          put(doc, shown, { x: L + W - 130, y, size: 9.5, bold: true, width: 130, align: 'right' });
          doc.y = y + h + 4;
          return;
        }

        const ans = q.type === 'benefits'
          ? (a[q.key] || []).map((b, i) => `${i + 1}. ${b}`).join('\n')
          : q.type === 'multichoice' ? (a[q.key] || []).join(', ')
          : (a[q.key] || '');
        const shown = ans || '—';
        const h = height(doc, `${lbl}. ${q.title}`, { bold: true, size: 9.5, width: W }) + (q.text ? height(doc, q.text, { size: 8.5, width: W }) : 0) + height(doc, shown, { size: 10, width: W - 12 }) + 10;
        ensure(doc, Math.min(h, 120));
        put(doc, `${lbl}. ${q.title}`, { x: L, y: doc.y, size: 9.5, bold: true, width: W });
        if (q.text) put(doc, q.text, { size: 8.5, color: C.mut, width: W });
        doc.moveDown(0.15);
        put(doc, shown, { size: 10, color: C.ink, x: L + 12, y: doc.y, width: W - 12 });
        doc.moveDown(0.55);
      });
    });
  }
}

// Streams a PDF for one or many responses into `out` (an http response or any writable).
function streamPdf(out, responses, FORMS, FORM_IDS, { title = 'Demonstration Feedback', footer } = {}) {
  const doc = new PDFDocument({ size: 'A4', margins: { top: 40, bottom: 48, left: 40, right: 40 }, bufferPages: true, info: { Title: title, Author: 'Demonstration Feedback Portal' } });
  setupDoc(doc);
  doc.pipe(out);
  if (!responses.length) {
    put(doc, 'No responses have been submitted yet.', { size: 12, color: C.mut });
  }
  responses.forEach((r, i) => {
    if (i > 0) doc.addPage();
    renderResponse(doc, r, FORMS, FORM_IDS);
  });
  const range = doc.bufferedPageRange();
  for (let i = 0; i < range.count; i++) {
    doc.switchToPage(range.start + i);
    const bm = doc.page.margins.bottom;
    doc.page.margins.bottom = 0; // allow drawing in the footer area without triggering a new page
    put(doc, `${footer || 'Demonstration Feedback'}  |  Page ${i + 1} of ${range.count}`, { x: doc.page.margins.left, y: doc.page.height - 30, size: 8, color: C.mut, width: doc.page.width - doc.page.margins.left - doc.page.margins.right, align: 'center', lineBreak: false });
    doc.page.margins.bottom = bm;
  }
  doc.end();
  return doc;
}

module.exports = { buildWorkbook, streamPdf, ist, istDate };
