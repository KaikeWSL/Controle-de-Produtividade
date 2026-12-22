require('dotenv').config({ path: require('path').join(__dirname, '.env') });

const path = require('path');
const compression = require('compression');
const express = require('express');
const { loadConfig, listSelections, findSelection, getPublicConfig } = require('./lib/config');
const { createGraphClient } = require('./lib/graph');
const { publishSummaryImage } = require('./lib/snapshot');
const { createStore } = require('./lib/store');
const { createUserDirectory } = require('./lib/users');
const Metrics = require('./public/metrics');

const numberFromEnv = (name, fallback, minimum) => Math.max(minimum, Number(process.env[name]) || fallback);
const log = (event, details = {}) => console.log(JSON.stringify({ event, ...details }));

const config = loadConfig();
const selections = listSelections(config);
const graph = createGraphClient(config);
const users = createUserDirectory(graph);
const store = createStore({
  graph,
  selections,
  log,
  directory: path.resolve(__dirname, process.env.CACHE_DIRECTORY || '.cache'),
  ttlMs: numberFromEnv('CACHE_TTL_SECONDS', 300, 30) * 1000,
  maxItems: numberFromEnv('CACHE_MAX_ITEMS', 100000, 1000)
});

const app = express();
app.set('trust proxy', 1); // o Render fica atrás de um proxy; sem isso todos os usuários teriam o mesmo IP
app.disable('x-powered-by');

/* ---------- Segurança e infraestrutura ---------- */

app.use((req, res, next) => {
  res.set({
    'X-Content-Type-Options': 'nosniff',
    'X-Frame-Options': 'SAMEORIGIN',
    'Referrer-Policy': 'no-referrer',
    'Permissions-Policy': 'geolocation=(), microphone=(), camera=()',
    'Content-Security-Policy': [
      "default-src 'self'",
      "script-src 'self' https://cdn.jsdelivr.net",
      "style-src 'self' 'unsafe-inline' https://fonts.googleapis.com",
      "font-src 'self' https://fonts.gstatic.com",
      "img-src 'self' data: blob:",
      "connect-src 'self' https://controle-7cfq.onrender.com http://localhost:3000",
      "object-src 'none'",
      "base-uri 'self'"
    ].join('; ')
  });
  next();
});

const allowedOrigins = new Set((process.env.ALLOWED_ORIGINS || 'http://localhost:3000,http://localhost:8000')
  .split(',').map((origin) => origin.trim().replace(/\/$/, '')).filter(Boolean));

app.use('/api', (req, res, next) => {
  const { origin } = req.headers;
  res.vary('Origin');
  if (origin && allowedOrigins.has(origin)) {
    res.set({
      'Access-Control-Allow-Origin': origin,
      'Access-Control-Allow-Methods': 'GET, POST, OPTIONS',
      'Access-Control-Allow-Headers': 'Content-Type, Authorization, X-User-Token',
      'Access-Control-Max-Age': '600'
    });
  }
  if (req.method === 'OPTIONS') return res.sendStatus(204);
  res.set('Cache-Control', 'no-store');
  return next();
});

app.use(compression({ threshold: 1024 }));

const RATE_WINDOW_MS = 60000;
const rateLimit = numberFromEnv('RATE_LIMIT_MAX_REQUESTS', 120, 10);
const buckets = new Map();
setInterval(() => {
  const limit = Date.now() - RATE_WINDOW_MS;
  for (const [key, bucket] of buckets) if (bucket.startedAt < limit) buckets.delete(key);
}, RATE_WINDOW_MS).unref();

function hit(key, limit) {
  const now = Date.now();
  let bucket = buckets.get(key);
  if (!bucket || now - bucket.startedAt >= RATE_WINDOW_MS) buckets.set(key, (bucket = { startedAt: now, count: 0 }));
  bucket.count += 1;
  return bucket.count > limit ? Math.ceil((bucket.startedAt + RATE_WINDOW_MS - now) / 1000) : 0;
}

function readToken(req) {
  return String(req.get('x-user-token') || req.get('authorization')?.replace(/^Bearer\s+/i, '') || req.query.token || '').trim();
}

// Limite por usuário, com um teto maior por IP: a rede da empresa sai toda pelo mesmo endereço.
app.use('/api', (req, res, next) => {
  const wait = hit(`ip:${req.ip}`, rateLimit * 10) || hit(`user:${req.ip}:${readToken(req)}`, rateLimit);
  if (!wait) return next();
  res.set('Retry-After', String(wait));
  return res.status(429).json({ message: `Muitas consultas seguidas. Tente de novo em ${wait} segundos.` });
});

const asyncRoute = (handler) => (req, res, next) => Promise.resolve(handler(req, res, next)).catch(next);

const requireUser = asyncRoute(async (req, res, next) => {
  const token = readToken(req);
  if (!token) return res.status(401).json({ message: 'Abra o dashboard pelo Power Apps para entrar.' });
  req.user = await users.findByToken(token);
  if (!req.user) return res.status(401).json({ message: 'Seu acesso não foi reconhecido.' });
  return next();
});

function requireAdmin(req, res, next) {
  if (req.user.perfil === 'ADMIN') return next();
  return res.status(403).json({ message: 'Somente administradores podem fazer isso.' });
}

/* ---------- Filtros ---------- */

const FILTERS = ['projetista', 'uf', 'cidade', 'mes', 'ano'];
const ALLOWED_QUERY = new Set(['site', 'activity', 'subactivity', 'refresh', 'page', 'pageSize', 'token', ...FILTERS]);

function readFilters(req, res, next) {
  const { query } = req;
  const invalid = Object.entries(query).some(([key, value]) => !ALLOWED_QUERY.has(key) || typeof value !== 'string' || (key !== 'token' && value.length > 120))
    || (query.mes && !/^(?:[1-9]|1[0-2])$/.test(query.mes))
    || (query.ano && !/^\d{4}$/.test(query.ano))
    || (query.page && !/^\d+$/.test(query.page))
    || (query.pageSize && !/^\d+$/.test(query.pageSize));
  if (invalid) return res.status(400).json({ message: 'Parâmetros de filtro inválidos.' });

  req.filters = Object.fromEntries(FILTERS.map((name) => [name, query[name] || '']));
  // Quem não é administrador só enxerga a própria produção, qualquer que seja o filtro pedido.
  if (req.user.perfil !== 'ADMIN') req.filters.projetista = req.user.nome;
  return next();
}

/* ---------- Rotas ---------- */

app.use(express.static(path.join(__dirname, 'public'), { maxAge: '5m' }));

const health = (req, res) => res.json({ ok: true, status: 'ok', service: 'sharepoint-dashboard', timestamp: new Date().toISOString() });
app.get('/health', health);
app.get('/api/health', health);

app.get('/api/auth/user', requireUser, (req, res) => res.json(req.user));
app.get('/api/auth/users', requireUser, requireAdmin, asyncRoute(async (req, res) => res.json({ users: await users.list() })));
app.get('/api/config', requireUser, (req, res) => res.json(getPublicConfig(config)));

app.get('/api/dashboard', requireUser, readFilters, asyncRoute(async (req, res) => {
  const { query, filters } = req;
  const selection = findSelection(selections, query.site, query.activity, query.subactivity);
  if (!selection) return res.status(500).json({ message: 'Nenhuma lista foi configurada no config.json.' });

  const force = ['true', '1'].includes(query.refresh);
  const { items, warnings, updatedAt } = await store.getItems(selection, { force });
  const includeUploadVisium = Boolean(selection.fields.uploadVisium);
  // Itens que o usuário pode ver; os filtros de tela são aplicados sobre eles.
  const visible = req.user.perfil === 'ADMIN' ? items : Metrics.filterItems(items, { projetista: filters.projetista });
  const filtered = Metrics.filterItems(visible, filters);
  const payload = {
    site: { name: selection.site, activityName: selection.activity, subActivityName: selection.subactivity },
    filters,
    user: req.user,
    includeUploadVisium,
    updatedAt: new Date(updatedAt).toISOString(),
    warnings,
    ...Metrics.buildReport(visible, filters, { includeUploadVisium }),
    ...Metrics.buildFilterOptions(visible, filters),
    items: filtered
  };

  if (query.page || query.pageSize) {
    const pageSize = Math.min(1000, Math.max(1, Number(query.pageSize) || 100));
    const totalPages = Math.max(1, Math.ceil(filtered.length / pageSize));
    const page = Math.min(totalPages, Math.max(1, Number(query.page) || 1));
    Object.assign(payload, { page, pageSize, totalPages, totalRecords: filtered.length, items: filtered.slice((page - 1) * pageSize, page * pageSize) });
  }
  return res.json(payload);
}));

// Resumo de todas as atividades em uma única consulta.
app.get('/api/summary', requireUser, readFilters, asyncRoute(async (req, res) => {
  const { filters } = req;
  const force = ['true', '1'].includes(req.query.refresh);
  const years = new Set();
  let oldest = Infinity;

  const activities = await Promise.all(selections.map(async (selection) => {
    const base = { site: selection.site, activity: selection.activity, subactivity: selection.subactivity, name: selection.subactivity || selection.activity };
    try {
      const { items, updatedAt, warnings } = await store.getItems(selection, { force });
      const report = Metrics.buildReport(items, filters);
      for (const item of items) if (item.date) years.add(Number(item.date.slice(0, 4)));
      oldest = Math.min(oldest, updatedAt);
      return { ...base, total: report.summary.done, weekTotal: report.analytics.period.weekTotal, monthTotal: report.analytics.period.monthTotal, warnings };
    } catch (error) {
      log('summary_error', { activity: base.name, message: error.message });
      return { ...base, total: 0, weekTotal: 0, monthTotal: 0, warnings: [], failed: true };
    }
  }));

  res.json({
    filters,
    referenceDate: Metrics.resolveReferenceDay(filters),
    updatedAt: Number.isFinite(oldest) ? new Date(oldest).toISOString() : null,
    years: Array.from(years).sort((a, b) => a - b),
    activities
  });
}));

app.post('/api/reports/summary-snapshot', requireUser, requireAdmin, express.json({ limit: '9mb' }), asyncRoute(async (req, res) => {
  const match = String(req.body?.pngDataUrl || '').match(/^data:image\/png;base64,([A-Za-z0-9+/=]+)$/);
  const png = match && Buffer.from(match[1], 'base64');
  if (!png || png.length > 6 * 1024 * 1024 || png.readUInt32BE(0) !== 0x89504e47) {
    return res.status(400).json({ message: 'O resumo precisa ser uma imagem PNG de até 6 MB.' });
  }
  const itemId = await publishSummaryImage(graph, png);
  log('summary_published', { user: req.user.nome });
  return res.status(201).json({ ok: true, itemId });
}));

app.get('/api/cache/stats', requireUser, requireAdmin, (req, res) => res.json(store.stats()));
app.post('/api/cache/clear', requireUser, requireAdmin, asyncRoute(async (req, res) => {
  const persistent = req.query.persistent === 'true';
  await store.clear(persistent);
  res.json({ ok: true, persistentCleared: persistent });
}));
app.post('/api/cache/refresh', requireUser, requireAdmin, express.json(), asyncRoute(async (req, res) => {
  const selection = findSelection(selections, req.body?.site, req.body?.activity, req.body?.subactivity);
  const { items } = await store.getItems(selection, { force: true });
  res.json({ ok: true, list: selection.listName, records: items.length });
}));

app.use('/api', (req, res) => res.status(404).json({ message: 'Endereço não encontrado.' }));

app.use((error, req, res, next) => {
  if (res.headersSent) return next(error);
  if (error.type === 'entity.too.large') return res.status(413).json({ message: 'A imagem enviada é grande demais.' });
  if (error.type === 'entity.parse.failed') return res.status(400).json({ message: 'O conteúdo enviado não é um JSON válido.' });
  log('request_error', { method: req.method, path: req.path, message: error.message });
  return res.status(502).json({ message: 'O SharePoint não respondeu como esperado. Tente de novo em instantes.' });
});

if (require.main === module) {
  const port = process.env.PORT || 3000;
  app.listen(port, () => {
    log('server_started', { port, activities: selections.length });
    if (process.env.CACHE_WARMUP_ENABLED !== 'false') store.warmup();
  });
}

module.exports = { app };
