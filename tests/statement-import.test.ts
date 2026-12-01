import { describe, expect, it } from 'vitest';
import Fastify from 'fastify';
import { readFileSync } from 'node:fs';
import { detectMapping, israelMidnightIso, parseAmount, parseDate, parseStatement } from '../src/import/statement.js';
import { STATEMENT_CONTENT_TYPE, statementImportRoutes } from '../src/server/routes/statementImport.js';
import { loadTransactions } from '../src/analytics/common.js';
import { bankBalances } from '../src/analytics/forecast.js';
import { saveTransactions } from '../src/db/ingestRepo.js';
import { normalizeTransactions, type ScrapedTransaction } from '../src/ingest/normalize.js';
import { testDb } from './helpers.js';

const leumiXlsx = readFileSync(new URL('./fixtures/leumi-statement.xlsx', import.meta.url));

// One Zero-style CSV: one signed amount column, day-first dates, UTF-8 with BOM, oldest first
const oneZeroCsv = Buffer.from('﻿' + [
  'תאריך,תיאור,סכום,יתרה',
  '01/11/2026,העברה מחשבון לאומי,"5,000.00","5,000.00"',
  '03/11/2026,נטפליקס,-54.90,"4,945.10"',
  '03/11/2026,נטפליקס,-54.90,"4,890.20"',
  '',
].join('\r\n'));

// The "Excel" several banks export is an HTML table; amounts as text, a summary row at the end
const htmlXls = Buffer.from(`<html><body><table>
  <tr><td colspan="4">פירוט תנועות &nbsp;חשבון 12-345-678</td></tr>
  <tr><th>תאריך</th><th>תיאור הפעולה</th><th>חובה</th><th>זכות</th></tr>
  <tr><td>05.10.26</td><td>חברת חשמל &amp; מים</td><td>1,234.50</td><td></td></tr>
  <tr><td>06.10.26</td><td>החזר</td><td></td><td>100</td></tr>
  <tr><td></td><td>סה"כ</td><td>1,234.50</td><td>100</td></tr>
</table></body></html>`, 'utf8');

function setup() {
  const db = testDb();
  const app = Fastify();
  statementImportRoutes(app, db);
  const post = (url: string, body: Buffer, query: Record<string, string> = {}) =>
    app.inject({ method: 'POST', url: `${url}?${new URLSearchParams(query)}`, headers: { 'content-type': STATEMENT_CONTENT_TYPE }, payload: body });
  return { db, app, post };
}

describe('statement values', () => {
  it('reads Israeli dates and amounts', () => {
    expect(parseDate('31/12/2026')).toBe('2026-12-31');
    expect(parseDate('5.1.26')).toBe('2026-01-05');
    expect(parseDate('2026-02-30')).toBeNull();
    expect(parseDate(new Date(Date.UTC(2026, 10, 3)))).toBe('2026-11-03');
    expect(parseDate(46329)).toBe('2026-11-03');
    expect(parseDate('סה"כ')).toBeNull();
    expect(parseAmount('₪ 1,234.50')).toBe(1234.5);
    expect(parseAmount('1,234.50-')).toBe(-1234.5);
    expect(parseAmount('(12)')).toBe(-12);
    expect(parseAmount('‎-54.90')).toBe(-54.9);
    expect(parseAmount('12a')).toBeNull();
    expect(parseAmount('')).toBeNull();
  });

  it('maps Hebrew headers, value date and debit/credit included', () => {
    expect(detectMapping(['תאריך', 'תאריך ערך', 'תיאור', 'אסמכתא', 'בחובה', 'בזכות', 'היתרה בש"ח']))
      .toEqual({ date: 0, valueDate: 1, description: 2, reference: 3, debit: 4, credit: 5, balance: 6 });
    expect(detectMapping(['Date', 'Description', 'Amount'])).toEqual({ date: 0, description: 1, amount: 2 });
  });

  it('stores dates as Israel midnight, like the scrapers', () => {
    expect(israelMidnightIso('2026-07-01')).toBe('2026-06-30T21:00:00.000Z');
    expect(israelMidnightIso('2026-12-01')).toBe('2026-11-30T22:00:00.000Z');
  });
});

describe('statement files', () => {
  it('reads a Leumi-style xlsx below its title rows, skipping the totals row', async () => {
    const s = await parseStatement('תנועות בחשבון.xlsx', leumiXlsx);
    expect(s.headerRow).toBe(4);
    expect(s.bankGuess).toBe('leumi');
    expect(s.accountNumberGuess).toBe('123-45678/90');
    expect(s.rows.map(r => [r.date, r.description, r.amount, r.reference])).toEqual([
      ['2026-11-20', 'שופרסל דיל', -245.9, '8812'],
      ['2026-11-15', 'ויזה', -3120, '5521'],
      ['2026-11-10', 'משכורת', 13620, '1001'],
    ]);
    expect(s.skipped).toBe(1);
    // newest first: the balance is the first row's
    expect(s.balance).toBe(10254.1);
    expect([s.from, s.to]).toEqual(['2026-11-10', '2026-11-20']);
  });

  it('reads a CSV with one signed amount column, oldest first', async () => {
    const s = await parseStatement('onezero.csv', oneZeroCsv);
    expect(s.rows.map(r => r.amount)).toEqual([5000, -54.9, -54.9]);
    expect(s.balance).toBe(4890.2);
  });

  it('reads an HTML table saved as .xls and decodes Windows-1255 text', async () => {
    const s = await parseStatement('statement.xls', htmlXls);
    expect(s.rows.map(r => [r.date, r.description, r.amount])).toEqual([['2026-10-05', 'חברת חשמל & מים', -1234.5], ['2026-10-06', 'החזר', 100]]);
    expect(s.accountNumberGuess).toBe('12-345-678');
    const hebrew1255 = Buffer.from([0xfa, 0xe0, 0xf8, 0xe9, 0xea, 0x2c, 0xf1, 0xeb, 0xe5, 0xed, 0x0a]); // "תאריך,סכום"
    const csv = Buffer.concat([hebrew1255, Buffer.from('01/02/2026,-10\n')]);
    expect((await parseStatement('a.csv', csv)).rows).toHaveLength(1);
  });

  it('asks for the columns when it cannot find them, and uses a mapping it is given', async () => {
    const csv = Buffer.from('יום,מה,כמה\n01/02/2026,קפה,-12\n');
    const s = await parseStatement('a.csv', csv);
    expect(s.rows).toEqual([]);
    expect(s.warnings[0]).toMatch(/לא זיהיתי/);
    expect(s.headers).toEqual(['יום', 'מה', 'כמה']);
    const mapped = await parseStatement('a.csv', csv, { date: 0, description: 1, amount: 2 });
    expect(mapped.rows).toMatchObject([{ date: '2026-02-01', description: 'קפה', amount: -12 }]);
  });

  it('refuses old binary xls and PDF with an explanation', async () => {
    await expect(parseStatement('a.xls', Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0, 0, 0, 0]))).rejects.toThrow(/xlsx או כ-CSV/);
    await expect(parseStatement('a.pdf', Buffer.from('%PDF-1.7 ...'))).rejects.toThrow(/PDF/);
  });
});

describe('importing', () => {
  it('previews without saving, then imports into a new bank account with its balance', async () => {
    const { db, post } = setup();
    const preview = await post('/api/import/statement/preview', leumiXlsx, { name: 'leumi.xlsx' });
    expect(preview.statusCode).toBe(200);
    expect(preview.json()).toMatchObject({ count: 3, spend: 3365.9, income: 13620, bankGuess: 'leumi', balance: 10254.1 });
    expect(db.prepare(`SELECT COUNT(*) FROM transactions`).pluck().get()).toBe(0);

    const res = await post('/api/import/statement', leumiXlsx, { name: 'leumi.xlsx', company: 'leumi', accountNumber: '123-45678/90' });
    expect(res.statusCode).toBe(200);
    expect(res.json()).toMatchObject({ accountId: 'leumi:123-45678/90', inserted: 3, updated: 0 });
    const account = db.prepare(`SELECT kind, display_name FROM accounts WHERE id = 'leumi:123-45678/90'`).get();
    expect(account).toEqual({ kind: 'bank', display_name: 'לאומי ···7890' });
    const txs = loadTransactions(db, { includeExcluded: true });
    expect(txs.map(t => [t.date, t.amount]).sort()).toEqual([['2026-11-10', 13620], ['2026-11-15', -3120], ['2026-11-20', -245.9]]);
    expect(bankBalances(db).find(b => b.id === 'leumi:123-45678/90')?.balance).toBe(10254.1);
  });

  it('re-importing the same or an overlapping file does not duplicate rows', async () => {
    const { db, post } = setup();
    const q = { name: 'onezero.csv', company: 'oneZero', accountNumber: '' };
    expect((await post('/api/import/statement', oneZeroCsv, q)).json()).toMatchObject({ accountId: 'oneZero:file', inserted: 3 });
    expect((await post('/api/import/statement', oneZeroCsv, q)).json()).toMatchObject({ inserted: 0, updated: 3 });
    // the two identical Netflix rows on the same day stay two rows
    expect(db.prepare(`SELECT COUNT(*) FROM transactions`).pluck().get()).toBe(3);
  });

  it('imports into an existing scraped account and later matches the scraped copy of the same row', async () => {
    const { db, post } = setup();
    db.prepare(`INSERT INTO accounts (id, company, kind, display_name) VALUES ('leumi:999', 'leumi', 'bank', 'לאומי')`).run();
    await post('/api/import/statement', oneZeroCsv, { name: 'x.csv', accountId: 'leumi:999' });
    const scraped = [{ type: 'normal', status: 'completed', date: '2026-11-02T22:00:00.000Z', description: 'נטפליקס',
      originalAmount: -54.9, originalCurrency: 'ILS', chargedAmount: -54.9 }] as unknown as ScrapedTransaction[];
    const result = saveTransactions(db, normalizeTransactions('leumi:999', scraped));
    expect(result.insertedIds).toEqual([]);
    expect(db.prepare(`SELECT COUNT(*) FROM transactions`).pluck().get()).toBe(3);
  });

  it('an older file never replaces a newer balance', async () => {
    const { db, post } = setup();
    db.prepare(`INSERT INTO accounts (id, company, kind, display_name) VALUES ('leumi:1', 'leumi', 'bank', 'לאומי')`).run();
    db.prepare(`INSERT INTO balances (account_id, balance, timestamp) VALUES ('leumi:1', 777, '2026-11-30 08:00:00')`).run();
    await post('/api/import/statement', leumiXlsx, { name: 'x.xlsx', accountId: 'leumi:1' });
    expect(bankBalances(db).find(b => b.id === 'leumi:1')?.balance).toBe(777);
  });

  it('rejects an unknown account or bank and an empty file', async () => {
    const { post } = setup();
    expect((await post('/api/import/statement', oneZeroCsv, { accountId: 'nope:1' })).statusCode).toBe(400);
    expect((await post('/api/import/statement', oneZeroCsv, { company: 'evil' })).statusCode).toBe(400);
    expect((await post('/api/import/statement/preview', Buffer.alloc(0))).statusCode).toBe(400);
  });
});
