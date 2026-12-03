require('dotenv').config();

const express = require('express');
const path = require('path');
const multer = require('multer');
const session = require('express-session');
const ExcelJS = require('exceljs');
const { createClient } = require('@supabase/supabase-js');
const PgSession = require('connect-pg-simple')(session);
const { Pool } = require('pg');

const app = express();
const PORT = Number(process.env.PORT || 3000);
const VERSION = '2.0.0';
const BUCKET = process.env.SUPABASE_STORAGE_BUCKET || 'ga1-certificates';
const ROLE_TABLE = process.env.SUPABASE_ROLE_TABLE || 'app_users';
const PREFIX = (process.env.SUPABASE_STORAGE_PREFIX || 'uploads').replace(/^\/+|\/+$/g, '');

const requiredEnv = ['SUPABASE_URL', 'SUPABASE_PUBLISHABLE_KEY', 'SUPABASE_SECRET_KEY', 'SESSION_SECRET', 'DATABASE_URL'];
const missingEnv = requiredEnv.filter((key) => !process.env[key]);
if (missingEnv.length) {
  console.error(`Missing required environment variables: ${missingEnv.join(', ')}`);
  process.exit(1);
}

const supabase = createClient(process.env.SUPABASE_URL, process.env.SUPABASE_SECRET_KEY, {
  auth: { autoRefreshToken: false, persistSession: false }
});
const pool = new Pool({
  connectionString: process.env.DATABASE_URL,
  ssl: process.env.DATABASE_SSL === 'false' ? false : { rejectUnauthorized: false }
});

app.set('trust proxy', 1);
app.set('views', path.join(__dirname, 'views'));
app.set('view engine', 'ejs');
app.use(express.urlencoded({ extended: true }));
app.use(express.json({ limit: '1mb' }));
app.use('/css', express.static(path.join(__dirname, 'public/css')));
app.use(session({
  store: new PgSession({ pool, tableName: 'user_sessions', createTableIfMissing: true }),
  name: 'ga1.sid',
  secret: process.env.SESSION_SECRET,
  resave: false,
  saveUninitialized: false,
  cookie: { httpOnly: true, sameSite: 'lax', secure: process.env.NODE_ENV === 'production', maxAge: 8 * 60 * 60 * 1000 }
}));

const upload = multer({
  storage: multer.memoryStorage(),
  limits: { fileSize: 15 * 1024 * 1024, files: 1 },
  fileFilter: (req, file, cb) => {
    const allowed = new Set(['application/pdf', 'image/png', 'image/jpeg']);
    cb(allowed.has(file.mimetype) ? null : new Error('Certificates must be PDF, PNG, or JPEG files.'), allowed.has(file.mimetype));
  }
});

function renderError(res, status, message) {
  return res.status(status).render('message', { title: 'GA1 Certificates', message, user: res.locals.user, version: VERSION });
}

async function getProfile(userId) {
  const { data, error } = await supabase.from(ROLE_TABLE)
    .select('user_id,email,role').eq('user_id', userId).maybeSingle();
  if (error) throw error;
  return data;
}

// Store role values in lowercase to match the app_users_role_check constraint;
// use title case in the UI/session for readable labels.
function displayRole(role) {
  const normalized = String(role || '').toLowerCase();
  return ({ admin: 'Admin', editor: 'Editor', viewer: 'Viewer' })[normalized] || null;
}

async function requireAuth(req, res, next) {
  if (!req.session.user) return res.redirect('/login');
  try {
    const profile = await getProfile(req.session.user.id);
    const role = displayRole(profile?.role);
    if (!profile || !role) {
      req.session.destroy(() => {});
      return res.redirect('/login?error=access');
    }
    req.session.user = { id: req.session.user.id, email: profile.email || req.session.user.email, role };
    res.locals.user = req.session.user;
    return next();
  } catch (error) {
    console.error('Unable to load account role:', error.message);
    return renderError(res, 503, 'Could not verify your account role. Please try again shortly.');
  }
}

function requireEditor(req, res, next) {
  if (req.session.user?.role === 'Admin' || req.session.user?.role === 'Editor') return next();
  return renderError(res, 403, 'Your Viewer account cannot change records.');
}

function requireAdmin(req, res, next) {
  if (req.session.user?.role === 'Admin') return next();
  return renderError(res, 403, 'Only Admin accounts can manage users.');
}

const asyncRoute = (handler) => (req, res, next) => Promise.resolve(handler(req, res, next)).catch(next);

function dateInfo(value) {
  const parsed = new Date(`${String(value || '').slice(0, 10)}T00:00:00`);
  if (Number.isNaN(parsed.getTime())) return { display: '', alert: 'black', diff: Infinity };
  const diff = Math.ceil((parsed.getTime() - new Date().setHours(0, 0, 0, 0)) / 86400000);
  return {
    display: `${String(parsed.getDate()).padStart(2, '0')}/${String(parsed.getMonth() + 1).padStart(2, '0')}/${parsed.getFullYear()}`,
    alert: diff < 0 ? 'red' : diff <= 30 ? 'orange' : 'black',
    diff
  };
}

async function loadMachines() {
  const { data, error } = await supabase.from('machines').select('*').order('order_index', { ascending: true }).order('id', { ascending: true });
  if (error) throw error;
  const machines = data || [];
  await Promise.all(machines.map(async (machine) => {
    const info = dateInfo(machine.expiry_date);
    machine.expiry_display = info.display;
    machine.alert = info.alert;
    machine.certificate_url = '';
    if (machine.certificate_path) {
      const { data: signed, error: signedError } = await supabase.storage.from(BUCKET).createSignedUrl(machine.certificate_path, 60 * 10);
      if (!signedError) machine.certificate_url = signed.signedUrl;
    }
  }));
  return machines;
}

function safeFileName(originalName) {
  const ext = path.extname(originalName).toLowerCase();
  const base = path.basename(originalName, ext).normalize('NFKD').replace(/[^a-zA-Z0-9_-]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 60) || 'certificate';
  return `${Date.now()}-${require('crypto').randomUUID()}-${base}${ext}`;
}

async function saveCertificate(file) {
  if (!file) return null;
  const objectPath = `${PREFIX}/${safeFileName(file.originalname)}`;
  const { error } = await supabase.storage.from(BUCKET).upload(objectPath, file.buffer, {
    contentType: file.mimetype,
    upsert: false
  });
  if (error) throw error;
  return objectPath;
}

function machineValues(body) {
  return {
    machine_id: String(body.machine_id || '').trim(),
    type: String(body.type || '').trim(),
    location: String(body.location || '').trim(),
    operator: String(body.operator || '').trim(),
    expiry_date: String(body.expiry_date || '').slice(0, 10)
  };
}

app.get('/', (req, res) => res.redirect(req.session.user ? '/dashboard' : '/login'));
app.get('/login', (req, res) => res.render('login', {
  version: VERSION,
  error: req.query.error || '',
  acceptInvite: req.query.accept === '1',
  supabaseUrl: process.env.SUPABASE_URL,
  publishableKey: process.env.SUPABASE_PUBLISHABLE_KEY
}));

app.post('/login', asyncRoute(async (req, res) => {
  const email = String(req.body.email || '').trim().toLowerCase();
  const password = String(req.body.password || '');
  const { data, error } = await supabase.auth.signInWithPassword({ email, password });
  if (error || !data.user) return res.status(401).render('login', { version: VERSION, error: 'Email or password is incorrect.', acceptInvite: false });
  const profile = await getProfile(data.user.id);
  const role = displayRole(profile?.role);
  if (!profile || !role) {
    return res.status(403).render('login', { version: VERSION, error: 'This account has not been assigned a portal role. Ask an Admin for access.', acceptInvite: false });
  }
  req.session.regenerate((sessionError) => {
    if (sessionError) return res.status(500).render('login', { version: VERSION, error: 'Could not start a secure session. Please try again.', acceptInvite: false });
    req.session.user = { id: data.user.id, email: profile.email || email, role };
    req.session.save((saveError) => saveError ? res.status(500).render('login', { version: VERSION, error: 'Could not save your session. Please try again.', acceptInvite: false }) : res.redirect('/dashboard'));
  });
}));

app.post('/logout', (req, res) => req.session.destroy(() => res.redirect('/login')));
app.get('/logout', (req, res) => req.session.destroy(() => res.redirect('/login')));

app.get('/dashboard', requireAuth, asyncRoute(async (req, res) => {
  const machines = await loadMachines();
  res.render('dashboard', { machines, version: VERSION });
}));

app.get('/add-machine', requireAuth, requireEditor, (req, res) => res.render('addMachine', { version: VERSION, error: '' }));
app.post('/add-machine', requireAuth, requireEditor, upload.single('certificate'), asyncRoute(async (req, res) => {
  const values = machineValues(req.body);
  const { data: maxRow, error: maxError } = await supabase.from('machines').select('order_index').order('order_index', { ascending: false }).limit(1).maybeSingle();
  if (maxError) throw maxError;
  const certificate_path = await saveCertificate(req.file);
  const { error } = await supabase.from('machines').insert({ ...values, certificate_path, order_index: Number(maxRow?.order_index || 0) + 1 });
  if (error) throw error;
  res.redirect('/dashboard');
}));

app.get('/edit-machine/:id', requireAuth, requireEditor, asyncRoute(async (req, res) => {
  const { data: machine, error } = await supabase.from('machines').select('*').eq('id', req.params.id).maybeSingle();
  if (error) throw error;
  if (!machine) return renderError(res, 404, 'Certificate record not found.');
  res.render('editMachine', { machine, version: VERSION, error: '' });
}));
app.post('/edit-machine/:id', requireAuth, requireEditor, upload.single('certificate'), asyncRoute(async (req, res) => {
  const values = machineValues(req.body);
  const patch = { ...values };
  if (req.file) patch.certificate_path = await saveCertificate(req.file);
  const { data, error } = await supabase.from('machines').update(patch).eq('id', req.params.id).select('id').maybeSingle();
  if (error) throw error;
  if (!data) return renderError(res, 404, 'Certificate record not found.');
  res.redirect('/dashboard');
}));

app.post('/delete-machine/:id', requireAuth, requireEditor, asyncRoute(async (req, res) => {
  const { error } = await supabase.from('machines').delete().eq('id', req.params.id);
  if (error) throw error;
  res.redirect('/dashboard');
}));

app.post('/update-machine-order', requireAuth, requireEditor, asyncRoute(async (req, res) => {
  const order = req.body.order;
  if (!Array.isArray(order) || order.length > 10000 || order.some((item) => !item?.id || !Number.isInteger(Number(item.order_index)))) return res.sendStatus(400);
  for (const item of order) {
    const { error } = await supabase.from('machines').update({ order_index: Number(item.order_index) }).eq('id', item.id);
    if (error) throw error;
  }
  res.sendStatus(200);
}));

async function sendWorkbook(res, machines, expiringOnly) {
  const today = new Date();
  const rows = expiringOnly ? machines.filter((machine) => dateInfo(machine.expiry_date).diff <= 30) : machines;
  if (expiringOnly && !rows.length) return res.redirect('/dashboard');
  const workbook = new ExcelJS.Workbook();
  const sheet = workbook.addWorksheet(expiringOnly ? 'Certificates to Expire' : 'GA1 Certificates');
  sheet.columns = [
    { header: 'Plant S/N', key: 'machine_id', width: 20 },
    { header: 'Plant', key: 'type', width: 20 },
    { header: 'Location', key: 'location', width: 24 },
    { header: 'Operator', key: 'operator', width: 20 },
    { header: 'Expiry Date', key: 'expiry', width: 16 }
  ];
  rows.forEach((machine) => {
    const info = dateInfo(machine.expiry_date);
    const row = sheet.addRow({ machine_id: machine.machine_id, type: machine.type, location: machine.location, operator: machine.operator, expiry: info.display });
    const color = info.alert === 'red' ? 'FFDC3545' : info.alert === 'orange' ? 'FFFFA500' : null;
    if (color) row.getCell('expiry').font = { color: { argb: color }, bold: true };
  });
  res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.setHeader('Content-Disposition', `attachment; filename="${expiringOnly ? 'Certificates_to_Expire' : 'GA1_Certificates'}.xlsx"`);
  await workbook.xlsx.write(res);
  res.end();
}

app.get('/export', requireAuth, requireEditor, asyncRoute(async (req, res) => sendWorkbook(res, await loadMachines(), false)));
app.get('/download-expiring', requireAuth, requireEditor, asyncRoute(async (req, res) => sendWorkbook(res, await loadMachines(), true)));

app.get('/admin/users', requireAuth, requireAdmin, asyncRoute(async (req, res) => {
  const { data, error } = await supabase.from(ROLE_TABLE).select('user_id,email,role').order('email');
  if (error) throw error;
  res.render('adminUsers', { users: (data || []).map((account) => ({ ...account, role: displayRole(account.role) || account.role })), version: VERSION, error: '', notice: req.query.notice || '' });
}));

app.post('/admin/users/invite', requireAuth, requireAdmin, asyncRoute(async (req, res) => {
  const email = String(req.body.email || '').trim().toLowerCase();
  const role = String(req.body.role || '');
  if (!email || !['Admin', 'Editor', 'Viewer'].includes(role)) return res.redirect('/admin/users?notice=invalid');
  const { data, error } = await supabase.auth.admin.inviteUserByEmail(email, { redirectTo: process.env.AUTH_REDIRECT_URL || undefined });
  if (error || !data.user) {
    console.error('Invite failed:', error?.message);
    return res.status(400).render('adminUsers', { users: await listUsers(), version: VERSION, error: 'Invitation failed. Check Supabase Auth email/SMTP settings and whether this email already has an account.', notice: '' });
  }
  const { error: roleError } = await supabase.from(ROLE_TABLE).upsert({ user_id: data.user.id, email, role: role.toLowerCase() }, { onConflict: 'user_id' });
  if (roleError) throw roleError;
  res.redirect('/admin/users?notice=invited');
}));

async function listUsers() {
  const { data, error } = await supabase.from(ROLE_TABLE).select('user_id,email,role').order('email');
  if (error) throw error;
  return (data || []).map((account) => ({ ...account, role: displayRole(account.role) || account.role }));
}

app.post('/admin/users/:id/role', requireAuth, requireAdmin, asyncRoute(async (req, res) => {
  const role = String(req.body.role || '');
  if (!['Admin', 'Editor', 'Viewer'].includes(role)) return res.sendStatus(400);
  if (req.params.id === req.session.user.id && role !== 'Admin') return renderError(res, 400, 'You cannot remove your own Admin role.');
  const { error } = await supabase.from(ROLE_TABLE).update({ role: role.toLowerCase() }).eq('user_id', req.params.id);
  if (error) throw error;
  res.redirect('/admin/users?notice=updated');
}));

app.post('/admin/users/:id/remove', requireAuth, requireAdmin, asyncRoute(async (req, res) => {
  if (req.params.id === req.session.user.id) return renderError(res, 400, 'You cannot remove your own account.');
  const { count, error: countError } = await supabase.from(ROLE_TABLE).select('user_id', { count: 'exact', head: true }).eq('role', 'admin');
  if (countError) throw countError;
  const { data: target, error: targetError } = await supabase.from(ROLE_TABLE).select('role').eq('user_id', req.params.id).maybeSingle();
  if (targetError) throw targetError;
  if (displayRole(target?.role) === 'Admin' && count <= 1) return renderError(res, 400, 'The last Admin account cannot be removed.');
  const { error: deleteAuthError } = await supabase.auth.admin.deleteUser(req.params.id);
  if (deleteAuthError) throw deleteAuthError;
  const { error: deleteProfileError } = await supabase.from(ROLE_TABLE).delete().eq('user_id', req.params.id);
  if (deleteProfileError) throw deleteProfileError;
  res.redirect('/admin/users?notice=removed');
}));

app.use((err, req, res, next) => {
  console.error(err.stack || err.message || err);
  if (res.headersSent) return next(err);
  const status = err instanceof multer.MulterError ? 400 : 500;
  const message = err instanceof multer.MulterError ? 'The uploaded file is too large or could not be processed.' : 'The request could not be completed. Please try again or contact an Admin.';
  return renderError(res, status, message);
});

app.listen(PORT, () => console.log(`GA1 Portal ${VERSION} listening on port ${PORT}`));
