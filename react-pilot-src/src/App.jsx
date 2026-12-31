import { Suspense, lazy, useEffect, useMemo, useRef, useState } from 'react';
import { motion, AnimatePresence, useReducedMotion } from 'motion/react';
import NumberFlow from '@number-flow/react';
import {
  useReactTable, getCoreRowModel, getSortedRowModel, flexRender,
} from '@tanstack/react-table';
import Dexie from 'dexie';
import {
  BUCKETS, balanceCents, bucketOf, daysBetween, fmt, fromCents,
  invoiceSchema, mapImportRows, sampleInvoices, summarize, toCents,
} from './logic.js';

const ChartPanel = lazy(() => import('./ChartPanel.jsx'));

const db = new Dexie('ahmed-supplier-react-pilot');
db.version(1).stores({ invoices: 'id, supplier, dueDate' });

const today = () => new Date().toISOString().slice(0, 10);
const bucketLabel = (k) => BUCKETS.find((b) => b.key === k)?.label || k;

export default function App() {
  const reduce = useReducedMotion();
  const [invoices, setInvoices] = useState([]);
  const [loaded, setLoaded] = useState(false);
  const [asOf, setAsOf] = useState(today());
  const [search, setSearch] = useState('');
  const [bucketFilter, setBucketFilter] = useState('all');
  const [sorting, setSorting] = useState([{ id: 'dueDate', desc: false }]);
  const [form, setForm] = useState({ supplier: '', number: '', issueDate: today(), dueDate: today(), amount: '', paid: '0' });
  const [formError, setFormError] = useState('');
  const [notice, setNotice] = useState('');
  const [importPreview, setImportPreview] = useState(null);
  const [wipeText, setWipeText] = useState('');
  const fileRef = useRef(null);
  const backupRef = useRef(null);

  useEffect(() => {
    db.invoices.toArray().then((rows) => { setInvoices(rows); setLoaded(true); })
      .catch(() => setLoaded(true));
  }, []);

  const persist = async (rows) => {
    setInvoices(rows);
    await db.invoices.clear();
    if (rows.length) await db.invoices.bulkPut(rows);
  };

  const summary = useMemo(() => summarize(invoices, asOf), [invoices, asOf]);

  const visible = useMemo(() => invoices.filter((inv) => {
    const q = search.trim();
    const matchQ = !q || inv.supplier.includes(q) || inv.number.toLowerCase().includes(q.toLowerCase());
    const matchB = bucketFilter === 'all' || (balanceCents(inv) > 0 && bucketOf(inv, asOf) === bucketFilter);
    return matchQ && matchB;
  }), [invoices, search, bucketFilter, asOf]);

  const columns = useMemo(() => [
    { accessorKey: 'supplier', header: 'المورد' },
    { accessorKey: 'number', header: 'الفاتورة' },
    { accessorKey: 'issueDate', header: 'الاصدار' },
    { accessorKey: 'dueDate', header: 'الاستحقاق' },
    { id: 'amount', header: 'المبلغ', accessorFn: (r) => r.amountCents, cell: (c) => fmt(c.getValue()) },
    { id: 'paid', header: 'المدفوع', accessorFn: (r) => r.paidCents, cell: (c) => fmt(c.getValue()) },
    {
      id: 'balance', header: 'المتبقي', accessorFn: (r) => balanceCents(r),
      cell: (c) => <strong>{fmt(c.getValue())}</strong>,
    },
    {
      id: 'status', header: 'الحالة',
      accessorFn: (r) => (balanceCents(r) <= 0 ? 'مسددة' : bucketLabel(bucketOf(r, asOf))),
      cell: (c) => <span className={'pill ' + (c.getValue() === 'مسددة' ? 'ok' : daysBetween(c.row.original.dueDate, asOf) > 0 ? 'late' : 'soon')}>{c.getValue()}</span>,
    },
    {
      id: 'actions', header: '',
      cell: (c) => (
        <button className="ghost danger" onClick={() => persist(invoices.filter((i) => i.id !== c.row.original.id))}>حذف</button>
      ),
    },
  ], [invoices, asOf]);

  const table = useReactTable({
    data: visible, columns, state: { sorting }, onSortingChange: setSorting,
    getCoreRowModel: getCoreRowModel(), getSortedRowModel: getSortedRowModel(),
  });

  const addInvoice = async (e) => {
    e.preventDefault();
    const parsed = invoiceSchema.safeParse(form);
    if (!parsed.success) { setFormError(parsed.error.issues.map((i) => i.message).join('، ')); return; }
    const d = parsed.data;
    setFormError('');
    await persist([...invoices, {
      id: 'inv-' + Date.now(), supplier: d.supplier, number: d.number,
      issueDate: d.issueDate, dueDate: d.dueDate,
      amountCents: toCents(d.amount), paidCents: toCents(d.paid),
    }]);
    setForm({ ...form, supplier: '', number: '', amount: '', paid: '0' });
    setNotice('اتضافت الفاتورة واتحفظت محليا');
  };

  const onImportFile = async (file) => {
    if (!file) return;
    try {
      let rows;
      if (/\.csv$/i.test(file.name)) {
        const text = await file.text();
        const Papa = (await import('papaparse')).default;
        rows = Papa.parse(text, { skipEmptyLines: true }).data;
      } else {
        const readXlsxFile = (await import('read-excel-file/browser')).default;
        rows = await readXlsxFile(file);
      }
      setImportPreview(mapImportRows(rows));
    } catch {
      setImportPreview({ invoices: [], errors: ['ما قدرناش نقرا الملف، اتاكد انه CSV او XLSX سليم'] });
    }
  };

  const exportXlsx = async () => {
    const writeXlsxFile = (await import('write-excel-file/browser')).default;
    const header = ['المورد', 'رقم الفاتورة', 'تاريخ الاصدار', 'تاريخ الاستحقاق', 'المبلغ', 'المدفوع', 'المتبقي', 'الحالة']
      .map((v) => ({ value: v, fontWeight: 'bold', backgroundColor: '#123F48', textColor: '#FFFFFF' }));
    const data = [header, ...invoices.map((inv) => [
      inv.supplier, inv.number, inv.issueDate, inv.dueDate,
      fromCents(inv.amountCents), fromCents(inv.paidCents), fromCents(balanceCents(inv)),
      balanceCents(inv) <= 0 ? 'مسددة' : bucketLabel(bucketOf(inv, asOf)),
    ])];
    await writeXlsxFile(data, {
      columns: [{ width: 24 }, { width: 16 }, { width: 14 }, { width: 14 }, { width: 14 }, { width: 14 }, { width: 14 }, { width: 20 }],
      sheet: 'Supplier Payables',
    }).toFile('supplier-payables-react-pilot.xlsx');
  };

  const exportCsv = async () => {
    const Papa = (await import('papaparse')).default;
    const csv = Papa.unparse(invoices.map((inv) => ({
      supplier: inv.supplier, number: inv.number, issueDate: inv.issueDate, dueDate: inv.dueDate,
      amount: fromCents(inv.amountCents), paid: fromCents(inv.paidCents),
    })));
    download(new Blob(['\ufeff' + csv], { type: 'text/csv;charset=utf-8' }), 'supplier-payables.csv');
  };

  const download = (blob, name) => {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = name; a.click();
    URL.revokeObjectURL(a.href);
  };

  const backup = () => download(
    new Blob([JSON.stringify({ app: 'supplier-payables-react-pilot', version: 1, invoices }, null, 2)], { type: 'application/json' }),
    'supplier-payables-backup.json',
  );

  const restore = async (file) => {
    if (!file) return;
    try {
      const data = JSON.parse(await file.text());
      if (data.app !== 'supplier-payables-react-pilot' || !Array.isArray(data.invoices)) throw new Error();
      await persist(data.invoices);
      setNotice('اتسترجعت النسخة الاحتياطية');
    } catch { setNotice('ملف النسخة الاحتياطية غير صالح'); }
  };

  const chartData = {
    labels: BUCKETS.map((b) => b.label),
    datasets: [{
      label: 'المتبقي بالجنيه',
      data: BUCKETS.map((b) => fromCents(summary.buckets[b.key])),
      backgroundColor: BUCKETS.map((b) => b.color),
      borderRadius: 8,
    }],
  };

  const panel = (i) => ({
    initial: reduce ? false : { opacity: 0, y: 18 },
    animate: { opacity: 1, y: 0 },
    transition: { delay: i * 0.07, duration: 0.45, ease: [0.22, 1, 0.36, 1] },
  });

  const kpis = [
    { label: 'اجمالي المستحق', value: fromCents(summary.total), hint: summary.openCount + ' فاتورة مفتوحة' },
    { label: 'متاخر عن الاستحقاق', value: fromCents(summary.overdue), hint: 'محتاج متابعة سداد' },
    { label: 'يستحق خلال 7 ايام', value: fromCents(summary.due7), hint: 'جهز السيولة من دلوقتي' },
    { label: 'موردين ليهم مستحقات', value: summary.suppliers, hint: 'عدد الموردين المفتوحين', plain: true },
  ];

  return (
    <div className="page">
      <header className="hero">
        <div>
          <p className="eyebrow">تجربة React منفصلة للمقارنة، الاصلي زي ما هو</p>
          <h1>مستحقات الموردين واعمار الديون</h1>
          <p className="sub">احمد عزت احمد، محاسب، القاهرة وريموت. البيانات اللي هنا توضيحية او من ادخالك، وبتتحفظ في متصفحك بس.</p>
        </div>
        <label className="asof">حتى تاريخ
          <input type="date" value={asOf} onChange={(e) => setAsOf(e.target.value)} />
        </label>
      </header>

      <AnimatePresence>
        {notice && (
          <motion.p className="notice" initial={{ opacity: 0 }} animate={{ opacity: 1 }} exit={{ opacity: 0 }}
            onAnimationComplete={() => setTimeout(() => setNotice(''), 3500)}>{notice}</motion.p>
        )}
      </AnimatePresence>

      <section className="kpis">
        {kpis.map((k, i) => (
          <motion.article key={k.label} className="card kpi" {...panel(i)}>
            <span>{k.label}</span>
            <strong>
              <NumberFlow value={k.value} locales="en-US"
                format={k.plain ? { maximumFractionDigits: 0 } : { minimumFractionDigits: 2, maximumFractionDigits: 2 }} />
              {!k.plain && <small> جنيه</small>}
            </strong>
            <em>{k.hint}</em>
          </motion.article>
        ))}
      </section>

      <div className="grid">
        <motion.section className="card" {...panel(1)}>
          <h2>اعمار الديون</h2>
          <div className="chart">
            <Suspense fallback={<p>بنجهز الرسم...</p>}><ChartPanel data={chartData} /></Suspense>
          </div>
          <p className={summary.checkDiff === 0 ? 'check ok' : 'check bad'}>
            فحص المطابقة: اجمالي المستحق ناقص مجموع الاعمار = {fmt(summary.checkDiff)} جنيه
          </p>
          <div className="buckets">
            {BUCKETS.map((b) => (
              <button key={b.key} className={bucketFilter === b.key ? 'chip active' : 'chip'}
                onClick={() => setBucketFilter(bucketFilter === b.key ? 'all' : b.key)}>
                <i style={{ background: b.color }} />{b.label}: {fmt(summary.buckets[b.key])}
              </button>
            ))}
          </div>
        </motion.section>

        <motion.section className="card" {...panel(2)}>
          <h2>اضافة فاتورة</h2>
          <form onSubmit={addInvoice} className="form">
            <label>المورد<input value={form.supplier} onChange={(e) => setForm({ ...form, supplier: e.target.value })} placeholder="اسم المورد" /></label>
            <label>رقم الفاتورة<input value={form.number} onChange={(e) => setForm({ ...form, number: e.target.value })} placeholder="INV-1011" /></label>
            <label>تاريخ الاصدار<input type="date" value={form.issueDate} onChange={(e) => setForm({ ...form, issueDate: e.target.value })} /></label>
            <label>تاريخ الاستحقاق<input type="date" value={form.dueDate} onChange={(e) => setForm({ ...form, dueDate: e.target.value })} /></label>
            <label>المبلغ بالجنيه<input type="number" step="0.01" min="0" value={form.amount} onChange={(e) => setForm({ ...form, amount: e.target.value })} /></label>
            <label>المدفوع بالجنيه<input type="number" step="0.01" min="0" value={form.paid} onChange={(e) => setForm({ ...form, paid: e.target.value })} /></label>
            {formError && <p className="error">{formError}</p>}
            <button className="primary" type="submit">اضافة وحفظ</button>
          </form>
        </motion.section>
      </div>

      <motion.section className="card" {...panel(3)}>
        <div className="toolbar">
          <h2>الفواتير</h2>
          <input className="search" value={search} onChange={(e) => setSearch(e.target.value)} placeholder="ابحث بمورد او رقم فاتورة" />
          <div className="actions">
            <button onClick={() => persist(sampleInvoices(today()))}>بيانات توضيحية</button>
            <button onClick={() => fileRef.current.click()}>استيراد Excel او CSV</button>
            <button onClick={exportXlsx}>تصدير Excel</button>
            <button onClick={exportCsv}>تصدير CSV</button>
            <button onClick={backup}>نسخة احتياطية</button>
            <button onClick={() => backupRef.current.click()}>استرجاع</button>
            <button onClick={() => window.print()}>طباعة</button>
            <input ref={fileRef} type="file" accept=".csv,.xlsx,.xls" hidden onChange={(e) => onImportFile(e.target.files[0])} />
            <input ref={backupRef} type="file" accept=".json" hidden onChange={(e) => restore(e.target.files[0])} />
          </div>
        </div>

        {importPreview && (
          <div className="preview">
            <strong>معاينة الاستيراد:</strong> {importPreview.invoices.length} فاتورة سليمة
            {importPreview.errors.length > 0 && <ul>{importPreview.errors.slice(0, 8).map((e) => <li key={e}>{e}</li>)}</ul>}
            <div className="actions">
              <button className="primary" disabled={!importPreview.invoices.length}
                onClick={async () => { await persist([...invoices, ...importPreview.invoices]); setImportPreview(null); setNotice('تم الاستيراد'); }}>
                تاكيد الاستيراد
              </button>
              <button onClick={() => setImportPreview(null)}>الغاء</button>
            </div>
            <p className="hint">الاعمدة المطلوبة: supplier, number, issueDate, dueDate, amount, paid او ما يقابلها بالعربي.</p>
          </div>
        )}

        {!loaded ? <p>بنحمل البيانات المحفوظة...</p>
          : visible.length === 0 ? (
            <div className="empty">
              <p>مفيش فواتير لسه. ابدا فاضي وضيف فاتورة، او حمل بيانات توضيحية عشان تجرب.</p>
              <button className="primary" onClick={() => persist(sampleInvoices(today()))}>تحميل بيانات توضيحية</button>
            </div>
          ) : (
            <div className="tableWrap">
              <table>
                <thead>
                  {table.getHeaderGroups().map((hg) => (
                    <tr key={hg.id}>{hg.headers.map((h) => (
                      <th key={h.id} onClick={h.column.getToggleSortingHandler()} className={h.column.getCanSort() ? 'sortable' : ''}>
                        {flexRender(h.column.columnDef.header, h.getContext())}
                        {{ asc: ' ↑', desc: ' ↓' }[h.column.getIsSorted()] || ''}
                      </th>
                    ))}</tr>
                  ))}
                </thead>
                <tbody>
                  {table.getRowModel().rows.map((row) => (
                    <tr key={row.id}>{row.getVisibleCells().map((cell) => (
                      <td key={cell.id}>{flexRender(cell.column.columnDef.cell, cell.getContext())}</td>
                    ))}</tr>
                  ))}
                </tbody>
              </table>
            </div>
          )}
      </motion.section>

      <motion.section className="card guide" {...panel(4)}>
        <h2>دليل سريع</h2>
        <ol>
          <li>ضيف الفواتير او استوردها من Excel او CSV، وراجع المعاينة قبل التاكيد.</li>
          <li>غير تاريخ حتى تاريخ عشان الاعمار تتحسب في اي يوم تختاره.</li>
          <li>دوس على شريحة عمر عشان تصفي الجدول، ودوس على عنوان عمود عشان ترتب.</li>
          <li>البيانات بتتحفظ في متصفحك بس ومش مضمونة، خد نسخة احتياطية JSON بانتظام.</li>
        </ol>
        <div className="wipe">
          <label>مسح كل البيانات: اكتب مسح للتاكيد
            <input value={wipeText} onChange={(e) => setWipeText(e.target.value)} placeholder="مسح" />
          </label>
          <button className="dangerBtn" disabled={wipeText.trim() !== 'مسح'}
            onClick={async () => { await persist([]); setWipeText(''); setNotice('اتمسحت كل البيانات'); }}>
            مسح الكل
          </button>
        </div>
      </motion.section>

      <footer>
        تجربة React منفصلة من احمد عزت احمد للمقارنة مع النسخة الحالية، والنسخة الحالية شغالة زي ما هي.
        {' '}<a href="https://ahmedezzat72.github.io/supplier-payables-aging-tracker/">النسخة الحالية</a>
        {' '}· <a href="https://ahmedezzat72.github.io/">البورتفوليو</a>
      </footer>
    </div>
  );
}
