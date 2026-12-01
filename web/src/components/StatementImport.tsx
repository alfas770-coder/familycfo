import { useRef, useState } from 'react';
import { useMutation, useQuery } from '@tanstack/react-query';
import { CheckCircle2, FileSpreadsheet, Landmark, Plus } from 'lucide-react';
import { api } from '../api';
import { useLookups } from '../state';
import { day, money } from '../format';
import { Field, Modal, Picker } from './ui';

type Field_ = 'date' | 'description' | 'amount' | 'debit' | 'credit' | 'balance';
type Mapping = Partial<Record<Field_ | 'valueDate' | 'reference' | 'memo', number>>;
interface Preview {
  headers: string[]; mapping: Mapping; count: number; skipped: number; from: string | null; to: string | null;
  balance: number | null; bankGuess: string | null; accountNumberGuess: string | null; warnings: string[];
  income: number; spend: number;
  sample: { date: string; description: string; amount: number; balance: number | null }[];
}
interface Result { accountId: string; inserted: number; updated: number; from: string; to: string }

const NEW = 'new';
const COLUMNS: { field: Field_; label: string }[] = [
  { field: 'date', label: 'תאריך' }, { field: 'description', label: 'תיאור' }, { field: 'amount', label: 'סכום (עם סימן)' },
  { field: 'debit', label: 'חובה (יציאה)' }, { field: 'credit', label: 'זכות (כניסה)' }, { field: 'balance', label: 'יתרה' },
];

async function upload<T>(path: string, file: File, query: Record<string, string | undefined>): Promise<T> {
  const params = new URLSearchParams(Object.entries(query).filter((e): e is [string, string] => e[1] != null && e[1] !== ''));
  const res = await fetch(`/api${path}?${params}`, { method: 'POST', headers: { 'content-type': 'application/x-bank-statement' }, body: file });
  if (!res.ok) throw new Error((await res.json().catch(() => null))?.error ?? res.statusText);
  return res.json() as Promise<T>;
}

/**
 * Import a statement file (Excel / CSV) downloaded from the bank's site: pick the file, check what was read
 * (and fix the columns if needed), choose the account, import. Nothing is saved before the last step.
 */
export function StatementImport({ onClose, onImported }: { onClose: () => void; onImported: () => void }) {
  const { meta } = useLookups();
  const input = useRef<HTMLInputElement>(null);
  const [file, setFile] = useState<File | null>(null);
  const [mapping, setMapping] = useState<Mapping | null>(null);
  const [showColumns, setShowColumns] = useState(false);
  const [account, setAccount] = useState<string>(NEW);
  const [company, setCompany] = useState<string | null>(null);
  const [accountNumber, setAccountNumber] = useState('');
  const banks = useQuery({ queryKey: ['import-banks'], queryFn: () => api.get<{ id: string; name: string }[]>('/import/banks') });
  const bankAccounts = (meta?.accounts ?? []).filter(a => a.kind === 'bank');

  const preview = useMutation({
    mutationFn: ({ f, m }: { f: File; m: Mapping | null }) =>
      upload<Preview>('/import/statement/preview', f, { name: f.name, mapping: m ? JSON.stringify(m) : undefined }),
    onSuccess: p => {
      if (!mapping) {
        setMapping(p.mapping);
        if (p.warnings.length) setShowColumns(true);
        setCompany(c => c ?? p.bankGuess);
        setAccountNumber(n => n || p.accountNumberGuess || '');
      }
    },
  });
  const save = useMutation({
    mutationFn: () => upload<Result>('/import/statement', file!, {
      name: file!.name, mapping: mapping ? JSON.stringify(mapping) : undefined,
      ...(account === NEW ? { company: company ?? undefined, accountNumber } : { accountId: account }),
    }),
    onSuccess: onImported,
  });

  const pick = (f: File) => { setFile(f); setMapping(null); save.reset(); preview.mutate({ f, m: null }); };
  const remap = (field: Field_, value: string | null) => {
    const next: Mapping = { ...mapping };
    if (value == null || value === '') delete next[field]; else next[field] = Number(value);
    // one signed amount column, or separate debit / credit columns
    if (field === 'amount' && value) { delete next.debit; delete next.credit; }
    if ((field === 'debit' || field === 'credit') && value) delete next.amount;
    setMapping(next);
    if (file) preview.mutate({ f: file, m: next });
  };

  const p = preview.data;
  const columnOptions = [{ value: '', label: '— אין —' }, ...(p?.headers ?? []).map((h, i) => ({ value: String(i), label: h || `עמודה ${i + 1}` }))];
  const accountOptions = [
    { value: NEW, label: 'חשבון חדש', icon: <Plus /> },
    ...bankAccounts.map(a => ({ value: a.id, label: a.displayName ?? a.id, icon: <Landmark /> })),
  ];
  const canSave = !!file && !!p?.count && (account !== NEW || !!company) && !save.isPending && !preview.isPending;
  const done = save.data;

  return (
    <Modal title="ייבוא תנועות מקובץ של הבנק" onClose={onClose} wide footer={done ? (
      <button className="btn btn-primary" onClick={onClose}>סגירה</button>
    ) : <>
      <button className="btn" onClick={onClose}>ביטול</button>
      <button className="btn btn-primary" disabled={!canSave} onClick={() => save.mutate()}>
        {save.isPending ? 'מייבא…' : p?.count ? `ייבוא ${p.count} תנועות` : 'ייבוא'}
      </button>
    </>}>
      {done ? (
        <div className="flex flex-col items-center gap-2 py-6 text-center">
          <CheckCircle2 className="h-10 w-10 text-positive" />
          <div className="text-lg font-semibold">יובאו {done.inserted} תנועות חדשות</div>
          <div className="text-sm text-muted-foreground">
            {done.updated > 0 && <>{done.updated} כבר היו קיימות ועודכנו · </>}{day(done.from)} – {day(done.to)}
          </div>
          <div className="text-sm text-muted-foreground">הקטגוריות סווגו אוטומטית. את מה שלא סווג אפשר לתקן בדף התנועות.</div>
        </div>
      ) : <>
        <div className="flex flex-col items-center gap-2 rounded-xl border border-dashed px-4 py-5 text-center text-sm text-fg-subtle"
          onDragOver={e => e.preventDefault()} onDrop={e => { e.preventDefault(); const f = e.dataTransfer.files[0]; if (f) pick(f); }}>
          <FileSpreadsheet className="h-6 w-6" />
          {file ? <span className="font-medium text-foreground">{file.name}</span> : <span>הורידו מאתר הבנק את פירוט התנועות כקובץ Excel או CSV</span>}
          <button type="button" className="btn btn-sm" onClick={() => input.current?.click()} disabled={preview.isPending}>
            {preview.isPending ? 'קורא…' : file ? 'קובץ אחר' : 'בחירת קובץ'}
          </button>
          <input ref={input} type="file" hidden accept=".xlsx,.xls,.csv,.txt,.html,.htm,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel,text/csv"
            onChange={e => { const f = e.target.files?.[0]; if (f) pick(f); e.target.value = ''; }} />
          <span className="text-xs">הקובץ עצמו לא נשמר, רק התנועות שבו.</span>
        </div>

        {preview.error && <div role="alert" className="text-sm text-negative">{(preview.error as Error).message}</div>}

        {p && <>
          {p.warnings.map(w => <div key={w} role="alert" className="text-sm text-negative">{w}</div>)}
          {p.count > 0 && (
            <div className="grid grid-cols-2 gap-2 text-sm sm:grid-cols-4">
              <div className="rounded-lg bg-muted/60 p-2"><div className="text-xs text-muted-foreground">תנועות</div><b className="num">{p.count}</b></div>
              <div className="rounded-lg bg-muted/60 p-2"><div className="text-xs text-muted-foreground">תקופה</div><b>{day(p.from)} – {day(p.to)}</b></div>
              <div className="rounded-lg bg-muted/60 p-2"><div className="text-xs text-muted-foreground">כניסות / יציאות</div><b className="num">{money(p.income)} / {money(p.spend)}</b></div>
              <div className="rounded-lg bg-muted/60 p-2"><div className="text-xs text-muted-foreground">יתרה בסוף</div><b className="num">{money(p.balance)}</b></div>
            </div>
          )}

          {p.sample.length > 0 && (
            <div className="overflow-x-auto rounded-lg border">
              <table className="w-full text-sm">
                <thead className="bg-muted/60 text-xs text-muted-foreground"><tr><th className="p-2 text-start">תאריך</th><th className="p-2 text-start">תיאור</th><th className="p-2 text-start">סכום</th></tr></thead>
                <tbody>{p.sample.map((r, i) => (
                  <tr key={i} className="border-t"><td className="whitespace-nowrap p-2">{day(r.date)}</td><td className="p-2">{r.description}</td>
                    <td className={`num whitespace-nowrap p-2 ${r.amount > 0 ? 'text-positive' : ''}`}>{money(r.amount, true)}</td></tr>
                ))}</tbody>
              </table>
              {p.count > p.sample.length && <div className="border-t p-2 text-xs text-muted-foreground">ועוד {p.count - p.sample.length} תנועות{p.skipped ? ` · ${p.skipped} שורות בלי תאריך או סכום דולגו (למשל שורת סיכום)` : ''}</div>}
            </div>
          )}

          <button type="button" className="text-sm text-primary underline-offset-4 hover:underline" onClick={() => setShowColumns(s => !s)}>
            {showColumns ? 'הסתרת בחירת העמודות' : 'משהו לא נראה נכון? בחירת עמודות'}
          </button>
          {showColumns && (
            <div className="grid grid-cols-2 gap-3 sm:grid-cols-3">
              {COLUMNS.map(c => (
                <Field key={c.field} label={c.label}>
                  <Picker value={mapping?.[c.field] != null ? String(mapping[c.field]) : ''} options={columnOptions} searchable={false}
                    onChange={v => remap(c.field, v)} />
                </Field>
              ))}
            </div>
          )}

          {p.count > 0 && (
            <div className="grid gap-3 sm:grid-cols-3">
              <Field label="לאיזה חשבון">
                <Picker value={account} options={accountOptions} searchable={false} onChange={v => setAccount(v ?? NEW)} />
              </Field>
              {account === NEW && <>
                <Field label="בנק">
                  <Picker value={company} placeholder="בחרו בנק" searchable={false} onChange={setCompany}
                    options={(banks.data ?? []).map(b => ({ value: b.id, label: b.name }))} />
                </Field>
                <Field label="מספר חשבון (לא חובה)">
                  <input className="input" dir="ltr" value={accountNumber} onChange={e => setAccountNumber(e.target.value)} placeholder="123-456789" />
                </Field>
              </>}
            </div>
          )}
          <p className="text-xs leading-relaxed text-muted-foreground">
            אפשר לייבא שוב קובץ שחופף לקודם: תנועות שכבר קיימות לא יוכפלו. כל חשבון בנק מייבאים בנפרד, לכל אחד קובץ משלו.
          </p>
        </>}
        {save.error && <div role="alert" className="text-sm text-negative">{(save.error as Error).message}</div>}
      </>}
    </Modal>
  );
}
