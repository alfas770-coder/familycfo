import type { FastifyInstance } from 'fastify';
import type { DB } from '../../db/connection.js';
import { runPipeline } from '../../pipeline.js';
import { IMPORT_BANKS, parseStatement, resolveAccount, saveStatement, type Mapping } from '../../import/statement.js';

/** The upload's content type: the raw file is the body, everything else is in the query string. */
export const STATEMENT_CONTENT_TYPE = 'application/x-bank-statement';
const MAX_STATEMENT = 20 * 1024 * 1024;
const FIELDS = ['date', 'valueDate', 'description', 'amount', 'debit', 'credit', 'balance', 'reference', 'memo'];

function mappingOf(raw: unknown): Mapping | undefined {
  if (typeof raw !== 'string' || !raw) return undefined;
  let parsed: unknown;
  try { parsed = JSON.parse(raw); } catch { throw Object.assign(new Error('invalid mapping'), { statusCode: 400 }); }
  const out: Mapping = {};
  for (const [k, v] of Object.entries(parsed as Record<string, unknown>)) {
    if (FIELDS.includes(k) && Number.isInteger(v) && (v as number) >= 0) out[k as keyof Mapping] = v as number;
  }
  return out;
}

function fileOf(req: { body: unknown; query: unknown }) {
  const body = req.body;
  if (!Buffer.isBuffer(body) || !body.length) throw Object.assign(new Error('הקובץ ריק'), { statusCode: 400 });
  const q = req.query as Record<string, string | undefined>;
  return { buf: body, name: String(q.name ?? 'statement'), mapping: mappingOf(q.mapping), q };
}

/** Bank statement files (Excel / CSV) downloaded from the bank's site — see src/import/statement.ts. */
export function statementImportRoutes(app: FastifyInstance, db: DB): void {
  app.addContentTypeParser(STATEMENT_CONTENT_TYPE, { parseAs: 'buffer', bodyLimit: MAX_STATEMENT }, (_req, body, done) => done(null, body));

  app.get('/api/import/banks', async () => Object.entries(IMPORT_BANKS).map(([id, name]) => ({ id, name })));

  // read the file and show what would be imported; nothing is saved
  app.post('/api/import/statement/preview', async req => {
    const { buf, name, mapping } = fileOf(req);
    const s = await parseStatement(name, buf, mapping);
    return {
      headers: s.headers, headerRow: s.headerRow, sheet: s.sheet, mapping: s.mapping, count: s.rows.length, skipped: s.skipped,
      from: s.from, to: s.to, balance: s.balance, bankGuess: s.bankGuess, accountNumberGuess: s.accountNumberGuess,
      warnings: s.warnings, sample: s.rows.slice(0, 8),
      income: Math.round(s.rows.filter(r => r.amount > 0).reduce((a, r) => a + r.amount, 0) * 100) / 100,
      spend: Math.round(s.rows.filter(r => r.amount < 0).reduce((a, r) => a - r.amount, 0) * 100) / 100,
    };
  });

  app.post('/api/import/statement', async (req, reply) => {
    const { buf, name, mapping, q } = fileOf(req);
    const s = await parseStatement(name, buf, mapping);
    if (!s.rows.length) return reply.code(400).send({ error: s.warnings[0] ?? 'לא נמצאו תנועות בקובץ' });
    const accountId = resolveAccount(db, { accountId: q.accountId, company: q.company, accountNumber: q.accountNumber, displayName: q.displayName });
    const result = saveStatement(db, accountId, s);
    const categoryApiUrl = db.prepare(`SELECT value FROM settings WHERE key = 'category_api_url'`).pluck().get() as string | undefined;
    // the same processing as after a scrape: categories, transfers, recurring payments, alerts
    await runPipeline(db, { txIds: [...result.insertedIds, ...result.updatedIds], categoryApiUrl: categoryApiUrl || undefined, fetchRates: false });
    return { accountId, inserted: result.insertedIds.length, updated: result.updated, from: s.from, to: s.to, balance: s.balance };
  });
}
