import express from 'express';
import { fileURLToPath } from 'url';
import { dirname, join } from 'path';
import { neon } from '@neondatabase/serverless';
import ExcelJS from 'exceljs';

const __dirname = dirname(fileURLToPath(import.meta.url));
const app = express();
const sql = neon(process.env.DATABASE_URL);

function jsn(res, code, body) {
  res.status(code).json(body);
}

// --- Static files ---
app.use(express.static(join(__dirname, 'public')));

// --- /api/stats ---
app.get('/api/stats', async (req, res) => {
  const [tot] = await sql`SELECT count(*)::int n FROM creators`;
  const status = await sql`SELECT status, count(*)::int n FROM creators GROUP BY status`;
  const tiers = await sql`SELECT tier, count(*)::int n FROM creators WHERE tier IS NOT NULL GROUP BY tier`;
  const [g] = await sql`SELECT count(*)::int n FROM creators WHERE status = 'graded'`;
  const recent = await sql`SELECT kind, ok, failed, detail, at FROM runlog ORDER BY id DESC LIMIT 8`;
  const [ctrl] = await sql`SELECT fetch_enabled, grade_enabled, note FROM control WHERE id = 1`;
  const [rate] = await sql`SELECT COALESCE(sum(ok),0)::int fetched, 0 g FROM runlog WHERE kind='fetch' AND at > now() - interval '1 hour'`;
  const [grate] = await sql`SELECT COALESCE(sum(ok),0)::int graded FROM runlog WHERE kind='grade' AND at > now() - interval '1 hour'`;
  const smap = Object.fromEntries(status.map(s => [s.status, s.n]));
  jsn(res, 200, {
    total: tot.n, graded: g.n, status: smap,
    tiers: Object.fromEntries(tiers.map(t => [t.tier, t.n])),
    control: ctrl || { fetch_enabled: true, grade_enabled: true },
    recent,
    perHour: { fetched: rate.fetched, graded: grate.graded },
  });
});

// --- /api/control ---
app.post('/api/control', express.json(), async (req, res) => {
  const b = req.body || {};
  const [cur] = await sql`SELECT fetch_enabled, grade_enabled FROM control WHERE id = 1`;
  const fe = typeof b.fetch_enabled === 'boolean' ? b.fetch_enabled : cur.fetch_enabled;
  const ge = typeof b.grade_enabled === 'boolean' ? b.grade_enabled : cur.grade_enabled;
  const note = b.note != null ? String(b.note).slice(0, 200) : null;
  await sql`UPDATE control SET fetch_enabled = ${fe}, grade_enabled = ${ge},
            note = COALESCE(${note}, note), updated_at = now() WHERE id = 1`;
  jsn(res, 200, { fetch_enabled: fe, grade_enabled: ge });
});

// --- /api/creators ---
app.get('/api/creators', async (req, res) => {
  const p = req.query;
  const limit = Math.min(200, Math.max(1, +p.limit || 50));
  const page = Math.max(0, +p.page || 0);
  const where = [], vals = [];
  const add = (frag, v) => { vals.push(v); return frag.replace('?', '$' + vals.length); };
  if (p.tier)   where.push(add('tier = ?', p.tier));
  if (p.niche)  where.push(add('niche ILIKE ?', '%' + p.niche + '%'));
  if (p.city)   where.push(add('city ILIKE ?', '%' + p.city + '%'));
  if (p.status) where.push(add('status = ?', p.status));
  if ((p.q || '').trim()) {
    const v = '%' + p.q.trim() + '%';
    vals.push(v);
    where.push(`(username ILIKE $${vals.length} OR full_name ILIKE $${vals.length})`);
  }
  const clause = where.length ? 'WHERE ' + where.join(' AND ') : '';
  const rows = await sql(
    `SELECT username, full_name, followers, niche, city, phone, email,
            status, tier, confidence, profile->>'biography' AS bio
       FROM creators ${clause}
      ORDER BY (tier IS NULL), confidence DESC NULLS LAST, followers DESC NULLS LAST
      LIMIT ${limit} OFFSET ${page * limit}`, vals);
  const [cnt] = await sql(`SELECT count(*)::int n FROM creators ${clause}`, vals);
  jsn(res, 200, { rows, total: cnt.n, page, limit });
});

// --- /api/export-xlsx ---
const FILL = { MAGENTA: 'FFC026A6', GREEN: 'FF2E9E5B', YELLOW: 'FFC98A00', CYAN: 'FF1565C0', WHITE: 'FF6B7280' };
const COLS = [
  ['username', 'Username', 22], ['full_name', 'Full Name', 24], ['followers', 'Followers', 11],
  ['follower_band', 'Band', 9], ['niche', 'Niche', 16], ['sub_niche', 'Sub-Niche', 18],
  ['city', 'City', 14], ['state', 'State', 14], ['country', 'Country', 12],
  ['phone', 'Phone', 14], ['email', 'Email', 26],
  ['tier', 'QC Colour', 12], ['confidence', 'Confidence', 11],
  ['status', 'Status', 10], ['profile_url', 'Profile URL', 40],
];

app.get('/api/export-xlsx', async (req, res) => {
  const p = req.query;
  const where = [], vals = [];
  const add = (frag, v) => { vals.push(v); return frag.replace('?', '$' + vals.length); };
  if (p.tier)  where.push(add('tier = ?', p.tier));
  if (p.niche) where.push(add('niche ILIKE ?', '%' + p.niche + '%'));
  if (p.city)  where.push(add('city ILIKE ?', '%' + p.city + '%'));
  where.push(p.status ? add('status = ?', p.status) : "tier IS NOT NULL");
  const clause = 'WHERE ' + where.join(' AND ');
  const rows = await sql(
    `SELECT ${COLS.map(c => c[0]).join(',')} FROM creators ${clause}
     ORDER BY tier, confidence DESC NULLS LAST LIMIT 200000`, vals);
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('QC Creators', { views: [{ state: 'frozen', ySplit: 1 }] });
  ws.columns = COLS.map(([key, header, width]) => ({ key, header, width }));
  ws.getRow(1).eachCell(c => {
    c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1A1D24' } };
    c.alignment = { vertical: 'middle' };
  });
  for (const r of rows) {
    const row = ws.addRow({ ...r, confidence: r.confidence == null ? '' : +r.confidence });
    const argb = FILL[r.tier];
    if (argb) {
      const cell = row.getCell(12);
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb } };
      cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      cell.alignment = { horizontal: 'center' };
    }
    const conf = row.getCell(13);
    if (typeof conf.value === 'number') conf.numFmt = '0%';
  }
  ws.autoFilter = { from: 'A1', to: { row: 1, column: COLS.length } };
  const buf = await wb.xlsx.writeBuffer();
  res.set('content-type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  res.set('content-disposition', `attachment; filename="qc_creators_${Date.now()}.xlsx"`);
  res.send(Buffer.from(buf));
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`Dashboard running on port ${PORT}`));
