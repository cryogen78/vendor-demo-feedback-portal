'use strict';
const express = require('express');
const path = require('path');
const fs = require('fs');
const crypto = require('crypto');
const { buildWorkbook, streamPdf } = require('./reports');

const PORT = 3003;
const DATA_DIR = path.join(__dirname, 'data');
fs.mkdirSync(DATA_DIR, { recursive: true });
const DB_FILE = path.join(DATA_DIR, 'feedback-responses.json');

// ---------- Forms (from FEEDBACK_FORM_LOS.docx and FEEDBACK_FORM_Audit_Risk.docx) ----------
const RATE = ['Excellent', 'Very Good', 'Good', 'Average', 'Poor'];
const EASE = ['Very Easy', 'Easy', 'Moderate', 'Difficult', 'Very Difficult'];
const SAT = ['Very Satisfied', 'Satisfied', 'Neutral', 'Dissatisfied', 'Very Dissatisfied'];
const REC = ['Definitely Yes', 'Yes', 'May Be', 'No', 'Definitely No'];

// `no` is the unique position of a question inside its form (answers are saved under q<no>);
// `label` is what people see (1, 2, 3 ... or C1, D2.3 ...); `section` groups questions under a heading.
const choice = (no, title, text, options, extra) => ({ no, key: 'q' + no, label: String(no), title, text, type: 'choice', options, required: true, ...extra });
const benefits = (no, title, text) => ({ no, key: 'q' + no, label: String(no), title, text, type: 'benefits', required: true, max: 300 });
const longText = (no, title, text, required, hint, extra) => ({ no, key: 'q' + no, label: String(no), title, text, type: 'text', required, max: 1000, hint, ...extra });
const NONE_HINT = 'If not applicable, write "None".';
const OVERALL_LEGEND = '1 = Worst, 2 = Poor, 3 = Average, 4 = Good, 5 = Best';
// Overall rating of a company (1 = worst ... 5 = best). Options are shown 1..5; scoreOrder tells analytics that 5 is best.
const overallRating = (no, label) => ({ no, key: 'q' + no, label, title: 'Overall Rating', text: 'Considering everything you saw in this demonstration, please give an overall rating to this company (1 = Worst, 5 = Best).', type: 'choice', options: ['1', '2', '3', '4', '5'], scoreOrder: ['5', '4', '3', '2', '1'], required: true, hint: OVERALL_LEGEND, isOverall: true });

const FORMS = {
  LOS: {
    id: 'LOS',
    label: 'LOS',
    product: 'LOS',
    companies: ['goFIN Technologies Pvt Ltd.', 'KredPool Solutions Pvt Ltd', 'Fineza', 'NetWin'],
    questions: [
      choice(1, 'Overall Demonstration', 'How would you rate the overall demonstration of the LOS?', RATE),
      choice(2, 'Understanding of the System', 'How well did the demonstration explain the features and workflow of the LOS?', RATE),
      choice(3, 'Ease of Use', 'How easy and user-friendly does the LOS appear to be?', EASE),
      choice(4, 'Process & Workflow', 'How effectively does the LOS support the loan processing workflow?', RATE),
      choice(5, 'Features & Functionality', 'How satisfied are you with the features demonstrated?', SAT),
      choice(6, 'Documentation & Data Entry', 'How convenient does the system appear for customer data entry, document upload and verification?', RATE),
      choice(7, 'Reports & Monitoring', 'How useful do you find the reporting, tracking and monitoring features?', RATE),
      choice(8, 'Integration & Automation', 'How useful are the demonstrated automation and integration features?', RATE),
      choice(9, 'Overall Satisfaction', 'How satisfied are you with the LOS demonstrated?', SAT),
      benefits(10, 'Key Benefits Observed', 'Please mention the top three benefits you see in implementing the LOS:'),
      longText(11, 'Suggestions / Improvements', 'What improvements or additional features would you recommend?', true, NONE_HINT),
      choice(12, 'Implementation Readiness', 'Based on the demonstration, would you recommend considering this LOS for implementation?', REC),
      longText(13, 'Additional Comments', 'Any other comments (optional).', false),
      overallRating(14, '14'),
    ],
  },
  AUDIT_RISK: {
    id: 'AUDIT_RISK',
    label: 'Audit Risk',
    product: 'Audit RiskBase',
    companies: ['KredPool Solutions Pvt Ltd', 'Moringa', 'Techowl Infosec'],
    questions: [
      choice(1, 'Overall Demonstration', 'How would you rate the overall demonstration of Audit RiskBase?', RATE),
      choice(2, 'Understanding of Audit Processes', 'How effectively did the demonstration explain the audit processes and workflow?', RATE),
      choice(3, 'Ease of Use', 'How user-friendly and easy to navigate does the system appear to be?', EASE),
      choice(4, 'Risk Assessment', "How useful do you find the system's risk assessment and risk-rating features?", RATE),
      choice(5, 'Audit Planning & Scheduling', 'How effectively does the system support audit planning, scheduling and allocation of audit assignments?', RATE),
      choice(6, 'Audit Execution & Working Papers', 'How useful are the features demonstrated for conducting audits, recording observations and maintaining audit working papers?', RATE),
      choice(7, 'Audit Observations & Findings', 'How effectively does the system capture, track and monitor audit observations/findings?', RATE),
      choice(8, 'Risk-Based Audit Approach', 'How effectively does Audit RiskBase support a risk-based approach to audit planning and execution?', RATE),
      choice(9, 'Tracking & Follow-up', 'How useful are the features for tracking pending observations, corrective actions and audit follow-ups?', RATE),
      choice(10, 'MIS & Reporting', 'How useful and comprehensive are the MIS, dashboards and reporting features demonstrated?', RATE),
      choice(11, 'Automation', 'How effectively does the system reduce manual work and improve the efficiency of the audit process?', RATE),
      benefits(12, 'Overall Benefits', 'What are the key benefits you expect from implementing Audit RiskBase? (Please give three)'),
      longText(13, 'Areas Requiring Improvement', 'Please mention any features or processes that require improvement:', true, NONE_HINT),
      longText(14, 'Additional Features Required', 'Are there any additional features/reports/dashboards that you would like to see?', true, NONE_HINT),
      choice(15, 'Overall Satisfaction', 'How satisfied are you with the Audit RiskBase solution demonstrated?', SAT),
      choice(16, 'Recommendation', 'Based on the demonstration, would you recommend proceeding with further evaluation/implementation of Audit RiskBase?', REC),
      longText(17, 'Additional Comments', 'Any other comments (optional).', false),
      overallRating(18, '18'),
    ],
  },
};

// ---- CBS form (FEEDBACK_FORM_CBS.docx): every question is mandatory; rating statements allow "N/A" ----
const LIKERT = ['1', '2', '3', '4', '5', 'N/A'];
const LIKERT_LEGEND = [['1', 'Strongly Disagree'], ['2', 'Disagree'], ['3', 'Neutral'], ['4', 'Agree'], ['5', 'Strongly Agree'], ['N/A', 'Not Applicable']];
const CBS_QUESTIONS = (() => {
  const qs = []; let n = 0;
  const base = (label, section, o) => { n++; qs.push({ no: n, key: 'q' + n, label, section, required: true, ...o }); };
  const statements = (prefix, section, list) => list.forEach((t, i) => base(`${prefix}${i + 1}`, section, { title: t, text: '', type: 'likert' }));
  const ABC = 'Section A: Respondent Information';

  base('A1', ABC, { title: 'Department', text: 'Department (tick every department you work in)', type: 'multichoice', scored: false,
    options: ['IT (Information Technology)', 'LOS (Loan Origination System)', 'Audit', 'Recovery', 'Investment', 'Clearing', 'Admin (Administration)'] });
  base('A2', ABC, { title: 'Years of Experience', text: 'Years of Experience', type: 'choice', scored: false, options: ['Less than 1 year', '1–5 years', '6–10 years', 'More than 10 years'] });
  base('A3', ABC, { title: 'Frequency of CBS Application Usage', text: 'Frequency of CBS Application Usage', type: 'choice', scored: false, options: ['Daily', 'Several times a week', 'Occasionally'] });

  statements('C', 'Section C: Common Features and Functionalities', [
    'The CBS application is user-friendly and easy to navigate.',
    'The application provides the required features for my department.',
    'Information displayed in the application is accurate and up to date.',
    'Search, filter, and data retrieval facilities are effective.',
    'Reports can be generated easily and efficiently.',
    'The application provides appropriate role-based access and authorization.',
    'The application maintains adequate transaction records and audit trails.',
    'The application integrates effectively with other relevant systems.',
    'The system provides satisfactory response time and availability.',
    'Error messages and notifications are clear and useful.']);
  const dept = (k, name, list) => statements(`D${k}.`, `Section D.${k}: ${name}`, list);
  dept(1, 'IT – Information Technology', [
    'System performance and application availability are satisfactory.',
    'Error logs and monitoring facilities help resolve technical issues.',
    'User access, permissions, and security controls are effective.',
    'Backup, restoration, and disaster recovery facilities are adequate.',
    'System integration and technical support are satisfactory.']);
  dept(2, 'LOS – Loan Origination System', [
    'Loan application entry and processing are efficient.',
    'Document collection and verification facilities are effective.',
    'Loan approval workflows and authorization processes are clear.',
    'Loan application status can be tracked easily.',
    'Integration with CBS reduces duplicate data entry and processing time.']);
  dept(3, 'Audit', [
    'Audit trails and transaction history are readily accessible.',
    'Audit and exception reports are accurate and easy to generate.',
    'User activities and transaction modifications can be traced effectively.',
    'The system helps identify discrepancies and irregular transactions.',
    'Audit-related records and supporting documents are easily retrievable.']);
  dept(4, 'Recovery', [
    'Overdue accounts and outstanding loan balances are displayed accurately.',
    'Interest, overdue amounts, and repayment details are readily available.',
    'Recovery notices and follow-up reports can be generated efficiently.',
    'Recovery performance and collection targets can be monitored effectively.',
    'Recovery-related information supports timely follow-up and decision-making.']);
  dept(5, 'Investment', [
    'Investment transactions can be recorded and processed efficiently.',
    'Investment balances, interest details, and maturity dates are accurate.',
    'Investment portfolio and maturity reports are adequate.',
    'Investment renewal and maturity monitoring processes are effective.',
    'Investment transactions and accounting entries can be reconciled easily.']);
  dept(6, 'Clearing', [
    'Inward and outward clearing transactions are processed efficiently.',
    'Clearing transaction status can be tracked easily.',
    'Clearing returns and exception handling are managed effectively.',
    'Clearing reconciliation reports are accurate and timely.',
    'The system reduces manual errors and delays in clearing operations.']);
  dept(7, 'Admin – Administration', [
    'User creation, modification, and deactivation processes are efficient.',
    'Role assignment and access permission management are convenient.',
    'Department, branch, and employee-related master data can be maintained easily.',
    'Administrative approvals and workflow management are effective.',
    'Administrative reports and user activity reports are readily available.',
    'The application supports timely communication of system updates and notices.']);
  statements('E', 'Section E: Benefits of the CBS Application', [
    'CBS reduces manual work and repetitive activities.',
    'CBS improves operational efficiency and staff productivity.',
    'CBS reduces data entry errors and duplication of effort.',
    'CBS improves the accuracy and consistency of information.',
    'CBS enables faster processing and completion of departmental tasks.',
    'CBS improves coordination and information sharing between departments.',
    'CBS supports compliance, monitoring, and internal controls.',
    'CBS improves reporting and management decision-making.',
    'CBS improves transparency and accountability in operations.',
    'CBS contributes to better service quality and overall organizational performance.']);

  const F = 'Section F: System Performance and User Satisfaction';
  const YNP = { options: ['Yes', 'No', 'Partially'], scoreOrder: ['Yes', 'Partially', 'No'] };
  base('F1', F, { title: 'Overall performance', text: 'How would you rate the overall performance of the CBS application?', type: 'choice', options: ['Excellent', 'Good', 'Average', 'Poor', 'Very Poor'] });
  base('F2', F, { title: 'Frequency of technical issues', text: 'How frequently do you experience technical issues?', type: 'choice', options: ['Never', 'Rarely', 'Sometimes', 'Frequently', 'Very Frequently'] });
  base('F3', F, { title: 'Availability and accuracy of reports', text: 'How satisfied are you with the availability and accuracy of reports?', type: 'choice', options: SAT });
  base('F4', F, { title: 'Training and technical support', text: 'Is adequate training and technical support available?', type: 'choice', ...YNP });
  base('F5', F, { title: 'Meets department requirements', text: "Does the CBS application meet your department's requirements?", type: 'choice', options: ['Fully', 'Partially', 'No'] });
  base('F6', F, { title: 'Features sufficient for daily activities', text: 'Are the existing features sufficient to perform your daily activities?', type: 'choice', ...YNP });

  const G = 'Section G: Issues, Challenges, and Suggestions';
  const txt = (label, section, title, text) => base(label, section, { title, text, type: 'text', max: 1000, hint: NONE_HINT });
  txt('G1', G, 'Major challenges', 'What are the major challenges faced while using the CBS application?');
  txt('G2', G, 'Features needing immediate improvement', 'Which features or functionalities require immediate improvement?');
  txt('G3', G, 'Additional reports, dashboards or automation', 'What additional reports, dashboards, or automation features are required?');
  txt('G4', G, 'Improvements in speed, integration, security or usability', 'What improvements are required in system speed, integration, security, or usability?');
  txt('G5', G, 'Department-specific suggestions', 'Please provide any department-specific suggestions for improving CBS.');

  const H = 'Section H: Overall Assessment';
  base('H1', H, { title: 'Overall satisfaction with the CBS application', text: 'Overall satisfaction with the CBS application', type: 'choice', options: SAT });
  base('H2', H, { title: 'Overall effectiveness', text: "Overall effectiveness of CBS in supporting departmental objectives", type: 'choice', options: ['Very Effective', 'Effective', 'Moderately Effective', 'Ineffective'] });
  base('H3', H, { title: 'Priority level for further improvements', text: 'Priority level for further improvements', type: 'choice', scored: false, options: ['High', 'Medium', 'Low'] });
  base('H4', H, { title: 'Further enhancement of CBS', text: 'Would you recommend further enhancement of the CBS application?', type: 'choice', scored: false, options: ['Yes', 'No', 'Maybe'] });
  base('H5', H, { title: 'Additional comments', text: 'Any additional comments:', type: 'text', max: 1000, hint: NONE_HINT });
  base('H6', H, { title: 'Overall Rating', text: 'Considering everything you saw in this demonstration, please give an overall rating to this company (1 = Worst, 5 = Best).', type: 'choice', options: ['1', '2', '3', '4', '5'], scoreOrder: ['5', '4', '3', '2', '1'], hint: OVERALL_LEGEND, isOverall: true });
  return qs;
})();

FORMS.CBS = {
  id: 'CBS',
  label: 'CBS',
  product: 'CBS',
  companies: ['IDSSPL Technologies Pvt Ltd.'],
  objective: 'To assess the effectiveness, usability, performance, features, functionalities, and operational benefits of the Core Banking System (CBS) application across various departments and identify areas requiring improvement.',
  scaleLegend: LIKERT_LEGEND,
  questions: CBS_QUESTIONS,
};
const FORM_IDS = Object.keys(FORMS);

const DETAIL_FIELDS = [
  { key: 'name', label: 'Name', max: 100 },
  { key: 'designation', label: 'Designation', max: 100 },
  { key: 'email', label: 'Email Id', max: 120 },
  { key: 'branch', label: 'Branch / Department', max: 100 },
];
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
const str = (v) => (v === undefined || v === null ? '' : String(v).trim());
const hashToken = (t) => crypto.createHash('sha256').update(String(t)).digest('hex');
const norm = (v) => str(v).toLowerCase().replace(/\s+/g, ' ');

function validateDetails(d) {
  const errors = [], clean = {};
  d = d && typeof d === 'object' ? d : {};
  for (const f of DETAIL_FIELDS) {
    const v = str(d[f.key]);
    clean[f.key] = v;
    if (!v) errors.push({ scope: 'details', field: f.key, message: `${f.label} is required` });
    else if (v.length > f.max) errors.push({ scope: 'details', field: f.key, message: `${f.label} is too long (max ${f.max})` });
    else if (f.key === 'email' && !EMAIL_RE.test(v)) errors.push({ scope: 'details', field: f.key, message: 'Enter a valid email address' });
  }
  return { clean, errors };
}

// Returns { clean, errors } for one company's answers of one form.
function validateAnswers(form, company, a) {
  const errors = [], clean = {};
  a = a && typeof a === 'object' ? a : {};
  const add = (q, message) => errors.push({ scope: 'form', form: form.id, company, no: q.no, label: q.label, message });
  for (const q of form.questions) {
    const raw = a[q.key];
    const tag = `Question ${q.label}`;
    if (q.type === 'choice' || q.type === 'likert') {
      const v = str(raw);
      const allowed = q.type === 'likert' ? LIKERT : q.options;
      clean[q.key] = v;
      if (!v) add(q, `${tag} is required`);
      else if (!allowed.includes(v)) add(q, `${tag}: choose a valid option`);
    } else if (q.type === 'multichoice') {
      const given = Array.isArray(raw) ? raw.map(str) : [];
      const picked = q.options.filter((o) => given.includes(o)); // keeps form order, drops duplicates / unknown values
      clean[q.key] = picked;
      if (!picked.length) add(q, `${tag}: select at least one`);
      else if (given.some((g) => !q.options.includes(g))) add(q, `${tag}: choose valid options`);
    } else if (q.type === 'benefits') {
      const arr = Array.isArray(raw) ? raw.slice(0, 3).map(str) : [];
      while (arr.length < 3) arr.push('');
      clean[q.key] = arr;
      if (arr.some((x) => !x)) add(q, `${tag}: please enter all three benefits`);
      else if (arr.some((x) => x.length > q.max)) add(q, `${tag}: too long (max ${q.max} characters each)`);
    } else { // text, shorttext
      const v = str(raw);
      clean[q.key] = v;
      if (!v && q.required) add(q, `${tag} is required`);
      else if (v.length > q.max) add(q, `${tag}: too long (max ${q.max} characters)`);
    }
  }
  return { clean, errors };
}

// ---------- Storage (JSON file, atomic writes, serialized) ----------
function readDb() {
  if (!fs.existsSync(DB_FILE)) return { responses: [] };
  const raw = fs.readFileSync(DB_FILE, 'utf8').replace(/^\uFEFF/, '');
  if (!raw.trim()) return { responses: [] }; // an empty file just means "no responses yet"
  let db;
  try { db = JSON.parse(raw); }
  catch (e) {
    // Never silently replace a damaged file with an empty one: that would destroy the responses.
    throw new Error(`data/feedback-responses.json is damaged (${e.message}). Restore it from a backup, or rename it to start fresh.`);
  }
  if (!db || !Array.isArray(db.responses)) db = { responses: [] };
  return db;
}

// Cross-process lock so PM2 cluster mode (several workers) cannot overwrite each other's saves.
const LOCK_FILE = DB_FILE + '.lock';
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
async function acquireLock() {
  for (let i = 0; i < 400; i++) {
    try { fs.closeSync(fs.openSync(LOCK_FILE, 'wx')); return; }
    catch (e) {
      if (e.code !== 'EEXIST') throw e;
      try { if (Date.now() - fs.statSync(LOCK_FILE).mtimeMs > 15000) fs.unlinkSync(LOCK_FILE); } catch {} // stale lock from a crashed worker
      await sleep(25);
    }
  }
  throw new Error('Database is busy, please try again.');
}
const releaseLock = () => { try { fs.unlinkSync(LOCK_FILE); } catch {} };
async function atomicWrite(text) {
  const tmp = `${DB_FILE}.${process.pid}.tmp`;
  fs.writeFileSync(tmp, text);
  for (let i = 0; ; i++) {
    try { fs.renameSync(tmp, DB_FILE); return; }
    catch (e) { // Windows can briefly refuse the rename (antivirus / indexer holding the file)
      if (i >= 8 || !['EPERM', 'EBUSY', 'EACCES'].includes(e.code)) { try { fs.unlinkSync(tmp); } catch {} throw e; }
      await sleep(40 * (i + 1));
    }
  }
}
let dbChain = Promise.resolve();
// Run fn(db) exclusively. If fn returns an object with save:true the db is written back atomically.
function withDb(fn) {
  const run = dbChain.then(async () => {
    await acquireLock();
    try {
      const db = readDb();
      const result = fn(db);
      if (result && result.save) await atomicWrite(JSON.stringify(db, null, 2));
      return result;
    } finally { releaseLock(); }
  });
  dbChain = run.catch(() => {});
  return run;
}

// ---------- Admin auth (stateless signed cookie) ----------
function loadOrCreate(file, make) {
  const p = path.join(DATA_DIR, file);
  for (let i = 0; i < 5; i++) {
    try {
      const v = fs.readFileSync(p, 'utf8').trim();
      if (v) return v;
      fs.unlinkSync(p); // an empty secret file is useless (and an empty admin password would be unsafe): recreate it
    } catch {}
    try { fs.writeFileSync(p, make(), { mode: 0o600, flag: 'wx' }); } catch (e) { if (e.code !== 'EEXIST') throw e; }
  }
  return fs.readFileSync(p, 'utf8').trim();
}
const SECRET = loadOrCreate('session.key', () => crypto.randomBytes(32).toString('hex'));
let ADMIN_PASSWORD = process.env.ADMIN_PASSWORD;
let generated = false;
if (!ADMIN_PASSWORD) {
  const existed = fs.existsSync(path.join(DATA_DIR, 'admin-password.txt'));
  ADMIN_PASSWORD = loadOrCreate('admin-password.txt', () => crypto.randomBytes(6).toString('base64url'));
  generated = !existed;
}
const sign = (s) => crypto.createHmac('sha256', SECRET).update(s).digest('base64url');
const safeEq = (a, b) => { const x = Buffer.from(a), y = Buffer.from(b); return x.length === y.length && crypto.timingSafeEqual(x, y); };
function makeToken() { const exp = String(Date.now() + 8 * 3600 * 1000); return exp + '.' + sign(exp); }
function isAdmin(req) {
  const m = /(?:^|;\s*)adm=([^;]+)/.exec(req.headers.cookie || '');
  if (!m) return false;
  const [exp, sig] = m[1].split('.');
  return !!exp && !!sig && safeEq(sig, sign(exp)) && Number(exp) > Date.now();
}
const requireAdmin = (req, res, next) => (isAdmin(req) ? next() : res.status(401).json({ error: 'Admin login required' }));

const attempts = new Map(); // ip -> {n, t}
function loginAllowed(ip) {
  const a = attempts.get(ip);
  if (!a || Date.now() - a.t > 15 * 60 * 1000) { attempts.set(ip, { n: 0, t: Date.now() }); return true; }
  return a.n < 5;
}

// ---------- App ----------
const app = express();
app.disable('x-powered-by');
app.use((req, res, next) => {
  res.set({ 'X-Content-Type-Options': 'nosniff', 'X-Frame-Options': 'DENY', 'Cache-Control': 'no-store' });
  next();
});
app.use(express.json({ limit: '500kb' }));
app.get('/admin', (req, res) => res.sendFile(path.join(__dirname, 'public', 'admin.html')));
app.use(express.static(path.join(__dirname, 'public'), { index: 'index.html' }));

app.get('/api/config', (req, res) => {
  res.json({ forms: FORM_IDS.map((id) => FORMS[id]) });
});

app.post('/api/submit', async (req, res) => {
  const body = req.body || {};
  const { clean: details, errors } = validateDetails(body.details);
  const forms = body.forms && typeof body.forms === 'object' ? body.forms : {};
  const cleanForms = {};
  let selectedCount = 0;
  const hasAnyAnswer = (a) => a && typeof a === 'object' && Object.values(a).some((v) =>
    Array.isArray(v) ? v.some((x) => str(x) !== '') : str(v) !== ''
  );
  for (const fid of FORM_IDS) {
    const form = FORMS[fid];
    const given = forms[fid] && typeof forms[fid] === 'object' ? forms[fid] : {};
    for (const company of form.companies) {
      const submittedAnswers = given[company];
      // A form/company is included only if the respondent actually answered something in it.
      if (!hasAnyAnswer(submittedAnswers)) continue;
      selectedCount++;
      const r = validateAnswers(form, company, submittedAnswers);
      if (!cleanForms[fid]) cleanForms[fid] = {};
      cleanForms[fid][company] = r.clean;
      errors.push(...r.errors);
    }
  }
  if (!selectedCount) return res.status(422).json({ error: 'Please answer at least one question in a form/company you want to submit. Other forms and companies may be skipped.' });
  if (errors.length) return res.status(422).json({ error: 'Please complete the mandatory questions in the form(s) you started. You may skip other forms and companies.', errors });

  let receiptToken = null;
  try {
    const result = await withDb((db) => {
      // The respondent gets a random receipt token (only its hash is stored) so they can download their own copy.
      receiptToken = crypto.randomBytes(24).toString('base64url');
      db.responses.push({ id: crypto.randomUUID(), submittedAt: new Date().toISOString(), ...details, receipt: hashToken(receiptToken), forms: cleanForms });
      return { save: true };
    });
    res.json({ ok: true, token: receiptToken });
  } catch (e) {
    console.error('Save failed:', e);
    res.status(500).json({ error: 'Could not save your response. Please try again or contact the administrator.' });
  }
});

// ---------- Admin API ----------
app.post('/api/admin/login', (req, res) => {
  const ip = req.ip;
  if (!loginAllowed(ip)) return res.status(429).json({ error: 'Too many attempts. Try again in 15 minutes.' });
  const pw = String((req.body || {}).password || '');
  if (!pw || !ADMIN_PASSWORD || !safeEq(pw, ADMIN_PASSWORD)) {
    attempts.get(ip).n++;
    return res.status(401).json({ error: 'Incorrect password' });
  }
  attempts.delete(ip);
  res.set('Set-Cookie', `adm=${makeToken()}; HttpOnly; SameSite=Strict; Path=/; Max-Age=28800`);
  res.json({ ok: true });
});

app.post('/api/admin/logout', (req, res) => {
  res.set('Set-Cookie', 'adm=; HttpOnly; SameSite=Strict; Path=/; Max-Age=0');
  res.json({ ok: true });
});

app.get('/api/admin/session', (req, res) => res.json({ admin: isAdmin(req) }));

app.get('/api/admin/responses', requireAdmin, async (req, res) => {
  try {
    const db = await withDb((d) => d);
    res.json({
      total: db.responses.length,
      responses: db.responses.map(({ id, submittedAt, name, designation, email, branch }) => ({ id, submittedAt, name, designation, email, branch })).reverse(),
    });
  } catch (e) { console.error(e); res.status(500).json({ error: e.message || 'Could not read responses' }); }
});

app.delete('/api/admin/responses/:id', requireAdmin, async (req, res) => {
  try {
    const r = await withDb((db) => {
      const i = db.responses.findIndex((x) => x.id === req.params.id);
      if (i < 0) return { missing: true };
      db.responses.splice(i, 1);
      return { save: true };
    });
    if (r.missing) return res.status(404).json({ error: 'Response not found' });
    res.json({ ok: true });
  } catch { res.status(500).json({ error: 'Could not delete response' }); }
});

const stamp = () => new Date().toISOString().slice(0, 10);
const slug = (v) => String(v || 'response').replace(/[^A-Za-z0-9]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 40) || 'response';

async function sendXlsx(res, responses, filename) {
  const wb = buildWorkbook(responses, FORMS, FORM_IDS);
  res.set({
    'Content-Type': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    'Content-Disposition': `attachment; filename="${filename}"`,
  });
  await wb.xlsx.write(res);
  res.end();
}
function sendPdf(res, responses, filename, disposition, title, footer) {
  res.set({ 'Content-Type': 'application/pdf', 'Content-Disposition': `${disposition}; filename="${filename}"` });
  streamPdf(res, responses, FORMS, FORM_IDS, { title, footer });
}
async function readResponses() { return (await withDb((d) => d)).responses; }

// ---- Respondent: download own copy using the receipt token returned at submission ----
app.get('/api/receipt/:token/:fmt(pdf|xlsx)', async (req, res) => {
  try {
    const h = hashToken(req.params.token);
    const r = (await readResponses()).find((x) => x.receipt && x.receipt === h);
    if (!r) return res.status(404).json({ error: 'Receipt not found' });
    const base = `Feedback_${slug(r.name)}`;
    if (req.params.fmt === 'pdf') sendPdf(res, [r], `${base}.pdf`, 'attachment', `Demonstration Feedback - ${r.name}`, `Demonstration Feedback - ${r.email}`);
    else await sendXlsx(res, [r], `${base}.xlsx`);
  } catch (e) { console.error(e); if (!res.headersSent) res.status(500).json({ error: 'Could not generate the file' }); }
});

// ---- Admin: all responses ----
app.get('/api/admin/download', requireAdmin, async (req, res) => {
  try { await sendXlsx(res, await readResponses(), `Demo_Feedback_Responses_${stamp()}.xlsx`); }
  catch (e) { console.error(e); if (!res.headersSent) res.status(500).json({ error: 'Could not generate the file' }); }
});
app.get('/api/admin/download-pdf', requireAdmin, async (req, res) => {
  try { sendPdf(res, await readResponses(), `Demo_Feedback_Responses_${stamp()}.pdf`, 'inline', 'Demonstration Feedback - All Responses', 'Demonstration Feedback - All Responses'); }
  catch (e) { console.error(e); if (!res.headersSent) res.status(500).json({ error: 'Could not generate the file' }); }
});
// ---- Admin: one response ----
app.get('/api/admin/responses/:id/:fmt(pdf|xlsx)', requireAdmin, async (req, res) => {
  try {
    const r = (await readResponses()).find((x) => x.id === req.params.id);
    if (!r) return res.status(404).json({ error: 'Response not found' });
    const base = `Feedback_${slug(r.name)}`;
    if (req.params.fmt === 'pdf') sendPdf(res, [r], `${base}.pdf`, 'inline', `Demonstration Feedback - ${r.name}`, `Demonstration Feedback - ${r.email}`);
    else await sendXlsx(res, [r], `${base}.xlsx`);
  } catch (e) { console.error(e); if (!res.headersSent) res.status(500).json({ error: 'Could not generate the file' }); }
});

// Admin analytics (averages per company, vendor comparison, charts)
require('./analytics').mount(app, { requireAdmin, isAdmin, readResponses, FORMS, FORM_IDS });

app.listen(PORT, () => {
  console.log(`Demonstration Feedback portal running on http://localhost:${PORT}`);
  if (generated) console.log(`Admin password (also saved in data/admin-password.txt): ${ADMIN_PASSWORD}`);
  else if (!process.env.ADMIN_PASSWORD) console.log('Admin password is stored in data/admin-password.txt');
});
