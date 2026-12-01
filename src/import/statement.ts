/**
 * Import a bank statement file (Excel / CSV) that the user downloaded from the bank's site — an alternative to
 * scraping that needs no stored bank password.
 *
 * Banks export different layouts, so nothing is hard-coded per bank: the header row is found by its Hebrew (or
 * English) column names, and the user can correct the column mapping in the UI. Supported files:
 * - .xlsx (read-excel-file);
 * - .csv / .txt (UTF-8, or Windows-1255 as older Israeli exports use);
 * - .xls / .html that are really an HTML table (several Israeli banks export "Excel" this way).
 * A real binary .xls (Excel 97) can't be read — the user re-saves it as .xlsx or .csv.
 */
import readXlsxFile from 'read-excel-file/node';
import type { DB } from '../db/connection.js';
import { BANK_COMPANIES, friendlyAccountName } from '../db/migrations.js';
import { normalizeTransactions, type ScrapedTransaction } from '../ingest/normalize.js';
import { saveTransactions, type SaveResult } from '../db/ingestRepo.js';

export type Cell = string | number | boolean | Date | null;
export type Field = 'date' | 'description' | 'amount' | 'debit' | 'credit' | 'balance' | 'reference' | 'memo' | 'valueDate';
export type Mapping = Partial<Record<Field, number>>;

export interface StatementRow {
  date: string; // YYYY-MM-DD
  valueDate: string | null;
  description: string;
  amount: number; // negative = money out
  balance: number | null;
  reference: string | null;
  memo: string | null;
}

export interface ParsedStatement {
  sheet: string | null;
  headerRow: number;
  headers: string[];
  mapping: Mapping;
  rows: StatementRow[];
  skipped: number;
  /** the balance after the most recent row, when the file has a balance column */
  balance: number | null;
  from: string | null;
  to: string | null;
  bankGuess: string | null;
  accountNumberGuess: string | null;
  warnings: string[];
}

/** Banks offered for a new imported account (company id → name). Any scraper company id works too. */
export const IMPORT_BANKS: Record<string, string> = {
  leumi: 'לאומי', oneZero: 'וואן זירו', pepper: 'פפר', hapoalim: 'הפועלים', discount: 'דיסקונט', mizrahi: 'מזרחי טפחות',
  beinleumi: 'הבינלאומי', mercantile: 'מרכנתיל', yahav: 'יהב', otsarHahayal: 'אוצר החייל', massad: 'מסד', union: 'איגוד',
  pagi: 'פאגי', other: 'בנק אחר',
};

const err = (message: string, statusCode = 400) => Object.assign(new Error(message), { statusCode });

// ---- reading the file into a grid -----------------------------------------------------------------------------

function decodeText(buf: Buffer): string {
  if (buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf) return buf.subarray(3).toString('utf8');
  if (buf[0] === 0xff && buf[1] === 0xfe) return new TextDecoder('utf-16le').decode(buf.subarray(2));
  if (buf[0] === 0xfe && buf[1] === 0xff) return new TextDecoder('utf-16be').decode(buf.subarray(2));
  try { return new TextDecoder('utf-8', { fatal: true }).decode(buf); }
  catch { return new TextDecoder('windows-1255').decode(buf); }
}

/** RFC 4180-ish CSV with an auto-detected delimiter (comma, semicolon or tab). */
export function parseCsv(text: string): string[][] {
  const firstLines = text.split(/\r?\n/).slice(0, 30).join('\n');
  const delimiter = [',', ';', '\t'].map(d => ({ d, n: firstLines.split(d).length })).sort((a, b) => b.n - a.n)[0].d;
  const rows: string[][] = [];
  let row: string[] = [], cell = '', quoted = false;
  for (let i = 0; i < text.length; i++) {
    const c = text[i];
    if (quoted) {
      if (c === '"' && text[i + 1] === '"') { cell += '"'; i++; }
      else if (c === '"') quoted = false;
      else cell += c;
    } else if (c === '"' && cell === '') quoted = true;
    else if (c === delimiter) { row.push(cell); cell = ''; }
    else if (c === '\n' || c === '\r') {
      if (c === '\r' && text[i + 1] === '\n') i++;
      row.push(cell); rows.push(row); row = []; cell = '';
    } else cell += c;
  }
  if (cell !== '' || row.length) { row.push(cell); rows.push(row); }
  return rows;
}

const ENTITIES: Record<string, string> = { nbsp: ' ', amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", '#39': "'" };
const decodeEntities = (s: string) => s.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/gi, (m, e: string) => {
  if (e[0] === '#') return String.fromCodePoint(e[1] === 'x' || e[1] === 'X' ? parseInt(e.slice(2), 16) : Number(e.slice(1)));
  return ENTITIES[e.toLowerCase()] ?? m;
});

/** Every <tr> of an HTML document as a row of cell texts (nested tables are flattened). */
export function parseHtmlTable(html: string): string[][] {
  const rows: string[][] = [];
  for (const tr of html.matchAll(/<tr\b[^>]*>([\s\S]*?)<\/tr>/gi)) {
    const cells = [...tr[1].matchAll(/<t[dh]\b[^>]*>([\s\S]*?)<\/t[dh]>/gi)]
      .map(td => decodeEntities(td[1].replace(/<br\s*\/?>/gi, ' ').replace(/<[^>]+>/g, '')).replace(/\s+/g, ' ').trim());
    if (cells.length) rows.push(cells);
  }
  return rows;
}

export async function readGrids(fileName: string, buf: Buffer): Promise<{ sheet: string | null; grid: Cell[][] }[]> {
  if (!buf.length) throw err('הקובץ ריק');
  const zip = buf[0] === 0x50 && buf[1] === 0x4b; // PK — xlsx
  const ole = buf.readUInt32BE(0) === 0xd0cf11e0; // Excel 97–2003 binary
  if (zip) {
    try {
      const sheets = await readXlsxFile(buf);
      return sheets.map(s => ({ sheet: s.sheet, grid: s.data as Cell[][] }));
    } catch { throw err('לא הצלחתי לקרוא את קובץ ה-Excel. נסו לשמור אותו מחדש כ-xlsx או כ-CSV.'); }
  }
  if (ole) throw err('זה קובץ Excel בפורמט ישן (xls). פתחו אותו ב-Numbers או ב-Excel ושמרו/ייצאו כ-xlsx או כ-CSV, ואז ייבאו שוב.');
  const text = decodeText(buf);
  if (/<table[\s>]/i.test(text)) return [{ sheet: null, grid: parseHtmlTable(text) }];
  if (/\.(pdf)$/i.test(fileName) || text.startsWith('%PDF')) throw err('קובצי PDF לא נתמכים. הורידו מהבנק קובץ Excel או CSV.');
  return [{ sheet: null, grid: parseCsv(text) }];
}

// ---- values ----------------------------------------------------------------------------------------------------

const pad = (n: number) => String(n).padStart(2, '0');
const validYmd = (y: number, m: number, d: number) => {
  const t = new Date(Date.UTC(y, m - 1, d));
  return t.getUTCFullYear() === y && t.getUTCMonth() === m - 1 && t.getUTCDate() === d && y >= 1990 && y <= 2100;
};

/** A cell as YYYY-MM-DD, or null. Israeli files use day-first dates (31/12/2026). */
export function parseDate(v: Cell): string | null {
  if (v == null || v === '') return null;
  if (v instanceof Date) return isNaN(v.getTime()) ? null : `${v.getUTCFullYear()}-${pad(v.getUTCMonth() + 1)}-${pad(v.getUTCDate())}`;
  if (typeof v === 'number') {
    // an Excel serial date that wasn't formatted as a date
    if (v < 30000 || v > 80000) return null;
    const t = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 86400_000);
    return `${t.getUTCFullYear()}-${pad(t.getUTCMonth() + 1)}-${pad(t.getUTCDate())}`;
  }
  const s = String(v).trim();
  let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T\s].*)?$/);
  if (m) return validYmd(+m[1], +m[2], +m[3]) ? `${m[1]}-${pad(+m[2])}-${pad(+m[3])}` : null;
  m = s.match(/^(\d{1,2})[/.-](\d{1,2})[/.-](\d{2}|\d{4})(?:\s.*)?$/);
  if (m) {
    const y = m[3].length === 2 ? 2000 + Number(m[3]) : Number(m[3]);
    return validYmd(y, +m[2], +m[1]) ? `${y}-${pad(+m[2])}-${pad(+m[1])}` : null;
  }
  return null;
}

/** "1,234.50", "₪ -1,234.50", "1,234.50-", "(1,234.50)" → number; empty or not a number → null. */
export function parseAmount(v: Cell): number | null {
  if (v == null || v === '' || typeof v === 'boolean' || v instanceof Date) return null;
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  let s = String(v).replace(/[‎‏‪-‮\s]/g, '').replace(/[₪$€£]|ש"ח|ש״ח|ILS|NIS/gi, '').replace(/[−–]/g, '-');
  if (!s) return null;
  let negative = false;
  if (/^\(.*\)$/.test(s)) { negative = true; s = s.slice(1, -1); }
  if (s.endsWith('-')) { negative = !negative; s = s.slice(0, -1); }
  if (s.startsWith('-')) { negative = !negative; s = s.slice(1); }
  else if (s.startsWith('+')) s = s.slice(1);
  if (!/^\d{1,3}(,\d{3})*(\.\d+)?$|^\d+(\.\d+)?$/.test(s)) return null;
  const n = Number(s.replace(/,/g, ''));
  return negative ? -n : n;
}

const cellText = (v: Cell) => (v == null ? '' : v instanceof Date ? (parseDate(v) ?? '') : String(v).replace(/\s+/g, ' ').trim());

// ---- finding the columns ---------------------------------------------------------------------------------------

/** Header names per field, most specific first. Compared after normalizeHeader(). */
const HEADERS: Record<Field, string[]> = {
  valueDate: ['תאריך ערך', 'value date'],
  date: ['תאריך פעולה', 'תאריך עסקה', 'תאריך התנועה', 'תאריך תנועה', 'תאריך רישום', 'תאריך ביצוע', 'תאריך', 'date', 'transaction date'],
  description: ['תיאור פעולה', 'תיאור התנועה', 'תיאור תנועה', 'תאור פעולה', 'שם בית העסק', 'שם בית עסק', 'בית עסק', 'תיאור', 'תאור', 'הפעולה', 'פעולה', 'פרטים', 'description', 'details'],
  debit: ['סכום חובה', 'בחובה', 'חובה', 'חיוב', 'משיכה', 'משיכות', 'יציאה', 'יציאות', 'debit', 'withdrawal'],
  credit: ['סכום זכות', 'בזכות', 'זכות', 'זיכוי', 'הפקדה', 'הפקדות', 'כניסה', 'כניסות', 'credit', 'deposit'],
  amount: ['סכום פעולה', 'סכום התנועה', 'סכום בשח', 'סכום בש"ח', 'סכום', 'amount'],
  balance: ['יתרה בשח', 'היתרה בשח', 'יתרה בש"ח', 'היתרה בש"ח', 'יתרה', 'היתרה', 'balance'],
  reference: ['מספר אסמכתא', 'אסמכתא', 'אסמכתה', 'אסמ', 'reference'],
  memo: ['פרטים נוספים', 'תיאור מורחב', 'הערות', 'הערה', 'לטובת', 'עבור', 'memo', 'notes'],
};
const FIELD_ORDER: Field[] = ['valueDate', 'date', 'debit', 'credit', 'balance', 'amount', 'reference', 'description', 'memo'];

const normalizeHeader = (s: string) => s.toLowerCase().replace(/[״"'׳`]/g, '').replace(/[()₪:.*]/g, ' ').replace(/\s+/g, ' ').trim();

/** Match a header row to fields: exact names first, then a header that starts with a known name. */
export function detectMapping(headers: string[]): Mapping {
  const norm = headers.map(h => normalizeHeader(h));
  const mapping: Mapping = {};
  const used = new Set<number>();
  for (const pass of ['exact', 'prefix'] as const) {
    for (const field of FIELD_ORDER) {
      if (mapping[field] != null) continue;
      for (const name of HEADERS[field].map(normalizeHeader)) {
        const i = norm.findIndex((h, idx) => !used.has(idx) && h !== '' && (pass === 'exact' ? h === name : h.startsWith(name + ' ') || h.startsWith(name)));
        if (i >= 0) { mapping[field] = i; used.add(i); break; }
      }
    }
  }
  return mapping;
}

const usable = (m: Mapping) => m.date != null && (m.amount != null || m.debit != null || m.credit != null);
const score = (m: Mapping) => Object.keys(m).length + (usable(m) ? 10 : 0) + (m.description != null ? 3 : 0);

function findHeader(grid: Cell[][]): { row: number; mapping: Mapping } | null {
  let best: { row: number; mapping: Mapping } | null = null;
  for (let r = 0; r < Math.min(grid.length, 60); r++) {
    const mapping = detectMapping(grid[r].map(cellText));
    if (usable(mapping) && (!best || score(mapping) > score(best.mapping))) best = { row: r, mapping };
  }
  return best;
}

const BANK_HINTS: [RegExp, string][] = [
  [/וואן\s*זירו|one\s*zero|onezero/i, 'oneZero'], [/פפר|pepper/i, 'pepper'], [/לאומי|leumi/i, 'leumi'],
  [/פועלים|hapoalim/i, 'hapoalim'], [/דיסקונט|discount/i, 'discount'], [/מזרחי|mizrahi/i, 'mizrahi'],
  [/הבינלאומי|beinleumi|fibi/i, 'beinleumi'], [/מרכנתיל|mercantile/i, 'mercantile'], [/יהב|yahav/i, 'yahav'],
];

function guessBank(fileName: string, text: string): string | null {
  // Pepper is a Leumi brand, so check it before Leumi
  for (const [re, id] of BANK_HINTS) if (re.test(fileName) || re.test(text)) return id;
  return null;
}

function guessAccountNumber(lines: string[]): string | null {
  for (const line of lines) {
    const m = line.match(/(?:חשבון|ח-ן|ח"ן|account)[^\d]{0,20}(\d(?:[\d/-]|\s(?=\d)){3,24}\d)/i);
    if (m) return m[1].replace(/\s/g, '-');
  }
  return null;
}

// ---- the statement -----------------------------------------------------------------------------------------------

export async function parseStatement(fileName: string, buf: Buffer, override?: Mapping): Promise<ParsedStatement> {
  const grids = (await readGrids(fileName, buf)).filter(g => g.grid.length);
  if (!grids.length) throw err('לא נמצאו נתונים בקובץ');
  const found = grids.map(g => ({ ...g, header: findHeader(g.grid) }));
  const chosen = found.find(g => g.header) ?? found[0];
  const { grid, sheet } = chosen;
  const headerRow = chosen.header?.row ?? 0;
  const headers = (grid[headerRow] ?? []).map(cellText);
  const mapping: Mapping = override && Object.keys(override).length ? override : chosen.header?.mapping ?? {};
  const warnings: string[] = [];
  const preamble = grid.slice(0, headerRow).map(r => r.map(cellText).filter(Boolean).join(' '));

  const base = {
    sheet, headerRow, headers, mapping, bankGuess: guessBank(fileName, preamble.join(' ')),
    accountNumberGuess: guessAccountNumber(preamble), warnings,
  };
  if (!usable(mapping)) {
    warnings.push('לא זיהיתי את העמודות. בחרו איזו עמודה היא התאריך ואיזו הסכום.');
    return { ...base, rows: [], skipped: 0, balance: null, from: null, to: null };
  }

  const at = (row: Cell[], f: Field) => (mapping[f] == null ? null : row[mapping[f]!] ?? null);
  const rows: StatementRow[] = [];
  let skipped = 0;
  for (const row of grid.slice(headerRow + 1)) {
    if (!row.some(c => cellText(c) !== '')) continue;
    const date = parseDate(at(row, 'date'));
    let amount: number | null;
    if (mapping.amount != null) amount = parseAmount(at(row, 'amount'));
    else {
      const debit = parseAmount(at(row, 'debit')), credit = parseAmount(at(row, 'credit'));
      amount = debit == null && credit == null ? null : (credit ?? 0) - Math.abs(debit ?? 0);
    }
    if (!date || amount == null || amount === 0) { skipped++; continue; }
    const description = cellText(at(row, 'description')) || cellText(at(row, 'memo')) || 'ללא תיאור';
    rows.push({
      date, valueDate: parseDate(at(row, 'valueDate')), description, amount: Math.round(amount * 100) / 100,
      balance: parseAmount(at(row, 'balance')), reference: cellText(at(row, 'reference')) || null,
      memo: mapping.memo != null && cellText(at(row, 'memo')) !== description ? cellText(at(row, 'memo')) || null : null,
    });
  }
  if (!rows.length) warnings.push('לא נמצאו תנועות עם תאריך וסכום. בדקו את בחירת העמודות.');

  const dates = rows.map(r => r.date).sort();
  // newest row's balance: files are sorted either way, so look at which end holds the latest date
  let balance: number | null = null;
  if (mapping.balance != null && rows.length) {
    const newestFirst = rows[0].date > rows[rows.length - 1].date;
    const ordered = newestFirst ? rows : [...rows].reverse();
    balance = ordered.find(r => r.balance != null)?.balance ?? null;
  }
  return { ...base, rows, skipped, balance, from: dates[0] ?? null, to: dates[dates.length - 1] ?? null };
}

/** Local midnight in Israel as an ISO instant — the same form the scrapers store, so later scrapes match these rows. */
export function israelMidnightIso(ymd: string): string {
  const noon = new Date(`${ymd}T12:00:00Z`);
  const offsetHours = Number(new Intl.DateTimeFormat('en-US', { timeZone: 'Asia/Jerusalem', hour: 'numeric', hourCycle: 'h23' }).format(noon)) - 12;
  return new Date(Date.parse(`${ymd}T00:00:00Z`) - offsetHours * 3600_000).toISOString();
}

export interface ImportTarget {
  /** an existing bank account, e.g. one that is also scraped */
  accountId?: string;
  /** or a new one */
  company?: string;
  accountNumber?: string;
  displayName?: string;
}

export function resolveAccount(db: DB, target: ImportTarget): string {
  if (target.accountId) {
    const kind = db.prepare(`SELECT kind FROM accounts WHERE id = ?`).pluck().get(target.accountId);
    if (kind !== 'bank') throw err('החשבון שנבחר לא נמצא');
    return target.accountId;
  }
  const company = String(target.company ?? '');
  if (!IMPORT_BANKS[company] && !BANK_COMPANIES.has(company)) throw err('בחרו בנק');
  const number = String(target.accountNumber ?? '').trim().replace(/\s+/g, '-').replace(/[^\w\-/]/g, '') || 'file';
  const id = `${company}:${number}`;
  const existing = db.prepare(`SELECT kind FROM accounts WHERE id = ?`).pluck().get(id);
  if (existing && existing !== 'bank') throw err('קיים כבר חשבון אחר באותו מספר');
  if (!existing) {
    const name = String(target.displayName ?? '').trim()
      || (company === 'other' ? `חשבון ···${number.replace(/\D/g, '').slice(-4) || 'מקובץ'}` : friendlyAccountName(id).replace('···file', '(מקובץ)'));
    db.prepare(`INSERT INTO accounts (id, company, kind, display_name, currency) VALUES (?, ?, 'bank', ?, 'ILS')`).run(id, company, name);
  }
  return id;
}

/** Save the statement's rows on the account. Re-importing the same (or an overlapping) file updates, never duplicates. */
export function saveStatement(db: DB, accountId: string, statement: ParsedStatement): SaveResult {
  const txns = statement.rows.map(r => ({
    type: 'normal', status: 'completed', date: israelMidnightIso(r.date),
    processedDate: israelMidnightIso(r.valueDate ?? r.date), description: r.description, memo: r.memo ?? undefined,
    originalAmount: r.amount, originalCurrency: 'ILS', chargedAmount: r.amount, chargedCurrency: 'ILS',
    identifier: r.reference ?? undefined,
  })) as unknown as ScrapedTransaction[];
  return db.transaction(() => {
    const result = saveTransactions(db, normalizeTransactions(accountId, txns));
    // the balance is as of the statement's last day; an older file never replaces a newer balance
    if (statement.balance != null && statement.to) {
      const asOf = `${statement.to} 23:59:59`;
      const latest = db.prepare(`SELECT MAX(timestamp) FROM balances WHERE account_id = ?`).pluck().get(accountId) as string | null;
      if (!latest || latest < asOf) db.prepare(`INSERT INTO balances (account_id, balance, timestamp) VALUES (?, ?, ?)`).run(accountId, statement.balance, asOf);
    }
    db.prepare(`UPDATE accounts SET last_scraped_at = CURRENT_TIMESTAMP, active = 1 WHERE id = ?`).run(accountId);
    return result;
  })();
}
