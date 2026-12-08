'use strict';
// Admin-only analytics for the feedback portal: averages per company, comparison across vendors, charts data.
// Mounted from server.js with:  require('./analytics').mount(app, { requireAdmin, isAdmin, readResponses, FORMS, FORM_IDS });
const path = require('path');
const ExcelJS = require('exceljs');

const norm = (v) => String(v == null ? '' : v).trim().toLowerCase().replace(/\s+/g, ' ');
const r2 = (x) => (x == null ? null : Math.round(x * 100) / 100);
const mean = (a) => (a.length ? a.reduce((s, x) => s + x, 0) / a.length : null);

// Scoring: every score is on a 1-5 scale, 5 = best.
//  - likert statements: the number picked (1-5); "N/A" is left out of all averages
//  - choice questions list their options best -> worst (or give `scoreOrder`); with n options the best scores 5 and
//    the worst scores 1, the ones in between are spread evenly (3 options -> 5, 3, 1).
//  - questions marked scored:false (profile / priority questions), multi-choice and text answers are not scored.
function qScore(q, v) {
  if (q.type === 'likert') { const n = Number(v); return /^[1-5]$/.test(String(v)) ? n : null; }
  if (q.type === 'choice' && q.scored !== false) {
    const order = q.scoreOrder || q.options, i = order.indexOf(v), n = order.length;
    if (i < 0) return null;
    return n === 1 ? 5 : 1 + (4 * (n - 1 - i)) / (n - 1);
  }
  return null;
}
const isScored = (q) => q.type === 'likert' || (q.type === 'choice' && q.scored !== false);
const bucketOf = (score) => Math.max(0, Math.min(4, Math.round(5 - score))); // 0 = best ... 4 = lowest
const isRecommend = (q) => q.type === 'choice' && q.options[0] === 'Definitely Yes';
const isSatisfaction = (q) => /overall satisfaction/i.test(q.title);

function compute(allResponses, FORMS, FORM_IDS, branchFilter) {
  const responses = branchFilter ? allResponses.filter((r) => norm(r.branch) === norm(branchFilter)) : allResponses;

  // branch list (for the filter + participation chart) always comes from ALL responses
  const bmap = new Map();
  allResponses.forEach((r) => {
    const k = norm(r.branch); if (!k) return;
    if (!bmap.has(k)) bmap.set(k, { name: String(r.branch).trim(), count: 0 });
    bmap.get(k).count++;
  });
  const branches = [...bmap.values()].sort((a, b) => b.count - a.count || a.name.localeCompare(b.name));

  const vendors = [];
  const forms = FORM_IDS.map((fid) => {
    const form = FORMS[fid];
    const ratingQs = form.questions.filter(isScored);
    const profileQs = form.questions.filter((q) => (q.type === 'choice' && q.scored === false) || q.type === 'multichoice');
    const textQs = form.questions.filter((q) => q.type === 'text' || q.type === 'benefits');
    const sectionNames = [...new Set(ratingQs.map((q) => q.section).filter(Boolean))];

    const companies = form.companies.map((company) => {
      // only responses that actually contain this form (older responses may predate a newly added form)
      const rs = responses.filter((r) => r.forms && r.forms[fid] && r.forms[fid][company]);
      const ans = (r) => r.forms[fid][company];
      const all = [], bySection = {};
      const questions = ratingQs.map((q) => {
        const scores = [], dist = [0, 0, 0, 0, 0]; let na = 0;
        rs.forEach((r) => {
          const v = ans(r)[q.key], sc = qScore(q, v);
          if (sc != null) { scores.push(sc); all.push(sc); dist[bucketOf(sc)]++; if (q.section) (bySection[q.section] = bySection[q.section] || []).push(sc); }
          else if (v === 'N/A') na++;
        });
        return { no: q.no, label: q.label || String(q.no), title: q.title, text: q.text, section: q.section || null, n: scores.length, na, avg: r2(mean(scores)), dist };
      });

      const agg = [0, 0, 0, 0, 0];
      questions.forEach((q) => q.dist.forEach((c, i) => { agg[i] += c; }));

      const satIdx = ratingQs.findIndex(isSatisfaction);
      const recIdx = ratingQs.findIndex(isRecommend);
      const rec = recIdx >= 0 ? questions[recIdx] : null;
      const ovIdx = ratingQs.findIndex((q) => q.isOverall);
      const rating = ovIdx >= 0 ? questions[ovIdx].avg : null; // average of the respondents' own 1-5 "Overall Rating"
      const recN = rec ? rec.dist.reduce((s, x) => s + x, 0) : 0;

      const profile = profileQs.map((q) => {
        const opts = q.options.map((o) => ({ option: o, count: 0 }));
        rs.forEach((r) => {
          const v = ans(r)[q.key];
          (Array.isArray(v) ? v : [v]).forEach((x) => { const hit = opts.find((o) => o.option === x); if (hit) hit.count++; });
        });
        return { no: q.no, label: q.label || String(q.no), title: q.title, multi: q.type === 'multichoice', options: opts };
      });

      const comments = textQs.map((q) => ({
        no: q.no, label: q.label || String(q.no), title: q.title,
        items: rs.map((r) => {
          const a = ans(r);
          const v = q.type === 'benefits' ? (a[q.key] || []).filter(Boolean).join('  •  ') : String(a[q.key] || '').trim();
          return v ? { name: r.name, branch: r.branch, text: v } : null;
        }).filter(Boolean),
      }));

      const c = {
        company, n: rs.length, overall: r2(mean(all)), rating, questions, dist: agg,
        sections: sectionNames.map((name) => ({ name, avg: r2(mean(bySection[name] || [])), n: (bySection[name] || []).length })),
        satisfaction: satIdx >= 0 ? questions[satIdx].avg : null,
        recommendPct: rec && recN ? r2(((rec.dist[0] + rec.dist[1]) / recN) * 100) : null,
        recommendTitle: rec ? rec.title : null,
        profile, comments,
      };
      vendors.push({ form: fid, formLabel: form.label, company, label: `${company} (${form.label})`, n: c.n, overall: c.overall, rating: c.rating, satisfaction: c.satisfaction, recommendPct: c.recommendPct });
      return c;
    });
    return { id: fid, label: form.label, product: form.product, questions: ratingQs.map((q) => ({ no: q.no, label: q.label || String(q.no), title: q.title, section: q.section || null })), companies };
  });

  vendors.sort((a, b) => (b.overall ?? -1) - (a.overall ?? -1));
  vendors.forEach((v, i) => { // equal scores share a rank (1, 1, 3 ...)
    v.rank = v.overall == null ? null : (i > 0 && vendors[i - 1].overall === v.overall ? vendors[i - 1].rank : i + 1);
  });

  return { respondents: responses.length, totalRespondents: allResponses.length, branchFilter: branchFilter || '', branches, forms, vendors, generatedAt: new Date().toISOString() };
}

function buildAnalyticsWorkbook(data) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Demonstration Feedback Portal';
  const head = (ws) => {
    ws.getRow(1).eachCell((c) => {
      c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E79' } };
      c.alignment = { wrapText: true, vertical: 'middle', horizontal: 'center' };
    });
    ws.getRow(1).height = 32;
  };
  const shade = (cell, v) => {
    if (v == null) return;
    const t = Math.max(0, Math.min(1, (v - 1) / 4));
    const r = Math.round(248 - t * (248 - 198)), g = Math.round(203 + t * (239 - 203)), b = Math.round(173 + t * (206 - 173));
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF' + [r, g, b].map((x) => x.toString(16).padStart(2, '0')).join('').toUpperCase() } };
  };

  // Vendor ranking
  const rs = wb.addWorksheet('Vendor Ranking', { views: [{ state: 'frozen', ySplit: 1 }] });
  rs.columns = [
    { header: 'Rank', key: 'rank', width: 8 }, { header: 'Vendor', key: 'company', width: 32 }, { header: 'Form', key: 'formLabel', width: 14 },
    { header: 'Respondents', key: 'n', width: 13 }, { header: 'Overall average (1-5)', key: 'overall', width: 20 }, { header: 'Overall Rating given (1-5)', key: 'rating', width: 22 },
    { header: 'Overall satisfaction (1-5)', key: 'satisfaction', width: 24 }, { header: 'Would recommend (%)', key: 'recommendPct', width: 20 },
  ];
  data.vendors.forEach((v) => { const row = rs.addRow(v); shade(row.getCell('overall'), v.overall); shade(row.getCell('rating'), v.rating); shade(row.getCell('satisfaction'), v.satisfaction); });
  head(rs);
  rs.addRow([]);
  rs.addRow([`Scores: best option = 5 … lowest option = 1. Respondents counted: ${data.respondents}${data.branchFilter ? ` (filtered to ${data.branchFilter})` : ''}.`]);

  // Question-wise averages per form (section header rows carry the section average)
  data.forms.forEach((f) => {
    const ws = wb.addWorksheet(`${f.label} - Averages`, { views: [{ state: 'frozen', ySplit: 1, xSplit: 1 }] });
    ws.columns = [{ header: 'Question', key: 'q', width: 62 }, ...f.companies.map((c, i) => ({ header: c.company, key: 'c' + i, width: 26 }))];
    let last = null;
    f.questions.forEach((q, qi) => {
      if (q.section && q.section !== last) {
        const sr = ws.addRow({ q: q.section });
        sr.font = { bold: true, color: { argb: 'FF1F4E79' } };
        f.companies.forEach((c, i) => { const sec = c.sections.find((x) => x.name === q.section); const cell = sr.getCell('c' + i); cell.value = sec ? sec.avg : null; cell.numFmt = '0.00'; shade(cell, sec ? sec.avg : null); });
        sr.getCell('q').fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEEF3F9' } };
      }
      last = q.section || null;
      const row = ws.addRow({ q: `${q.label}. ${q.title}` });
      f.companies.forEach((c, i) => { const v = c.questions[qi].avg; row.getCell('c' + i).value = v; shade(row.getCell('c' + i), v); row.getCell('c' + i).numFmt = '0.00'; });
    });
    const tot = ws.addRow({ q: 'OVERALL AVERAGE' }); tot.font = { bold: true };
    f.companies.forEach((c, i) => { tot.getCell('c' + i).value = c.overall; tot.getCell('c' + i).numFmt = '0.00'; shade(tot.getCell('c' + i), c.overall); });
    head(ws);
    ws.eachRow((row, n) => { if (n > 1) row.getCell('q').alignment = { wrapText: true, vertical: 'top' }; });
  });

  // Respondent profile / priority answers (unscored single- and multi-choice questions)
  const ps = wb.addWorksheet('Respondent Profile', { views: [{ state: 'frozen', ySplit: 1 }] });
  ps.columns = [{ header: 'Form', key: 'form', width: 12 }, { header: 'Company', key: 'company', width: 28 }, { header: 'Question', key: 'q', width: 44 }, { header: 'Option', key: 'o', width: 36 }, { header: 'Respondents', key: 'n', width: 14 }];
  data.forms.forEach((f) => f.companies.forEach((c) => c.profile.forEach((p) => p.options.forEach((o) => ps.addRow({ form: f.label, company: c.company, q: `${p.label}. ${p.title}`, o: o.option, n: o.count })))));
  head(ps);

  // Written comments
  const cs = wb.addWorksheet('Comments', { views: [{ state: 'frozen', ySplit: 1 }] });
  cs.columns = [
    { header: 'Form', key: 'form', width: 12 }, { header: 'Company', key: 'company', width: 28 }, { header: 'Question', key: 'q', width: 36 },
    { header: 'Respondent', key: 'name', width: 22 }, { header: 'Branch / Department', key: 'branch', width: 22 }, { header: 'Response', key: 'text', width: 80 },
  ];
  data.forms.forEach((f) => f.companies.forEach((c) => c.comments.forEach((q) => q.items.forEach((it) =>
    cs.addRow({ form: f.label, company: c.company, q: `${q.label}. ${q.title}`, name: it.name, branch: it.branch, text: it.text })))));
  head(cs);
  cs.eachRow((row, n) => { if (n > 1) row.eachCell((c) => { c.alignment = { wrapText: true, vertical: 'top' }; }); });
  return wb;
}

function mount(app, { requireAdmin, isAdmin, readResponses, FORMS, FORM_IDS }) {
  // The page itself is only served to a logged-in admin; everyone else is sent to the admin login.
  app.get('/admin/analytics', (req, res) => {
    if (!isAdmin(req)) return res.redirect('/admin');
    res.sendFile(path.join(__dirname, 'views', 'analytics.html'));
  });
  app.get('/api/admin/analytics', requireAdmin, async (req, res) => {
    try { res.json(compute(await readResponses(), FORMS, FORM_IDS, String(req.query.branch || '').trim())); }
    catch (e) { console.error(e); res.status(500).json({ error: e.message || 'Could not build analytics' }); }
  });
  app.get('/api/admin/analytics.xlsx', requireAdmin, async (req, res) => {
    try {
      const wb = buildAnalyticsWorkbook(compute(await readResponses(), FORMS, FORM_IDS, String(req.query.branch || '').trim()));
      res.set({
        'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        'Content-Disposition': `attachment; filename="Demo_Feedback_Analytics_${new Date().toISOString().slice(0, 10)}.xlsx"`,
      });
      await wb.xlsx.write(res); res.end();
    } catch (e) { console.error(e); if (!res.headersSent) res.status(500).json({ error: e.message || 'Could not build analytics' }); }
  });
}

module.exports = { mount, compute };
