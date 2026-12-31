import { z } from 'zod';

export const toCents = (v) => Math.round(Number(v || 0) * 100);
export const fromCents = (c) => (c || 0) / 100;
export const fmt = (c) =>
  fromCents(c).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });

export const invoiceSchema = z
  .object({
    supplier: z.string().trim().min(2, 'اسم المورد مطلوب'),
    number: z.string().trim().min(1, 'رقم الفاتورة مطلوب'),
    issueDate: z.string().regex(/^\d{4}-\d{2}-\d{2}$/, 'تاريخ الاصدار غير صحيح'),
    dueDate: z.string().regex(/^\d{4}-\d{2}-\d{2}$/, 'تاريخ الاستحقاق غير صحيح'),
    amount: z.coerce.number().positive('المبلغ لازم يكون اكبر من صفر'),
    paid: z.coerce.number().min(0, 'المدفوع لا يقل عن صفر').default(0),
  })
  .refine((d) => d.dueDate >= d.issueDate, { message: 'الاستحقاق قبل الاصدار', path: ['dueDate'] })
  .refine((d) => d.paid <= d.amount, { message: 'المدفوع اكبر من مبلغ الفاتورة', path: ['paid'] });

export const balanceCents = (inv) => inv.amountCents - inv.paidCents;

export function daysBetween(a, b) {
  return Math.round((new Date(b + 'T00:00:00') - new Date(a + 'T00:00:00')) / 86400000);
}

export function bucketOf(inv, asOf) {
  const overdue = daysBetween(inv.dueDate, asOf);
  if (overdue <= 0) return 'notDue';
  if (overdue <= 30) return 'd30';
  if (overdue <= 60) return 'd60';
  if (overdue <= 90) return 'd90';
  return 'over90';
}

export const BUCKETS = [
  { key: 'notDue', label: 'لسه ما استحقش', color: '#2e9e8b' },
  { key: 'd30', label: 'متاخر 1 الى 30', color: '#7fb069' },
  { key: 'd60', label: 'متاخر 31 الى 60', color: '#e9c46a' },
  { key: 'd90', label: 'متاخر 61 الى 90', color: '#f08c4a' },
  { key: 'over90', label: 'متاخر فوق 90', color: '#d9534f' },
];

export function summarize(invoices, asOf) {
  const open = invoices.filter((i) => balanceCents(i) > 0);
  const buckets = Object.fromEntries(BUCKETS.map((b) => [b.key, 0]));
  let total = 0, overdue = 0, due7 = 0;
  for (const inv of open) {
    const bal = balanceCents(inv);
    total += bal;
    buckets[bucketOf(inv, asOf)] += bal;
    const d = daysBetween(asOf, inv.dueDate);
    if (d < 0) overdue += bal;
    if (d >= 0 && d <= 7) due7 += bal;
  }
  const bucketSum = Object.values(buckets).reduce((s, v) => s + v, 0);
  return {
    total, overdue, due7, buckets,
    suppliers: new Set(open.map((i) => i.supplier)).size,
    openCount: open.length,
    checkDiff: total - bucketSum,
  };
}

const shift = (base, days) => {
  const d = new Date(base + 'T00:00:00');
  d.setDate(d.getDate() + days);
  return d.toISOString().slice(0, 10);
};

export function sampleInvoices(today) {
  const rows = [
    ['مورد الالبان', 'INV-1001', -70, -40, 48250, 20000],
    ['شركة التغليف', 'INV-1002', -55, -25, 31780.5, 0],
    ['موزع المشروبات', 'INV-1003', -40, -10, 62900, 62900],
    ['مورد اللحوم', 'INV-1004', -95, -65, 91400, 30000],
    ['مخزن الخضار', 'INV-1005', -20, 5, 12340.75, 0],
    ['شركة المنظفات', 'INV-1006', -130, -100, 28750, 5000],
    ['مورد الزيوت', 'INV-1007', -15, 15, 53960, 10000],
    ['مطبعة المنيو', 'INV-1008', -35, -5, 8600, 8600],
    ['مورد البن', 'INV-1009', -8, 22, 19420.25, 0],
    ['شركة الصيانة', 'INV-1010', -60, -30, 15700, 7000],
  ];
  return rows.map(([supplier, number, iss, due, amount, paid], idx) => ({
    id: 'sample-' + (idx + 1),
    supplier, number,
    issueDate: shift(today, iss), dueDate: shift(today, due),
    amountCents: toCents(amount), paidCents: toCents(paid),
  }));
}

const HEADER_MAP = {
  supplier: ['supplier', 'المورد', 'اسم المورد'],
  number: ['number', 'invoice', 'invoice number', 'رقم الفاتورة', 'الفاتورة'],
  issueDate: ['issue date', 'issuedate', 'date', 'تاريخ الاصدار', 'التاريخ'],
  dueDate: ['due date', 'duedate', 'due', 'تاريخ الاستحقاق', 'الاستحقاق'],
  amount: ['amount', 'total', 'المبلغ', 'الاجمالي', 'قيمة الفاتورة'],
  paid: ['paid', 'المدفوع', 'المسدد'],
};

export function mapImportRows(rows) {
  if (!rows.length) return { invoices: [], errors: ['الملف فاضي'] };
  const headers = rows[0].map((h) => String(h ?? '').trim().toLowerCase());
  const col = {};
  for (const [field, names] of Object.entries(HEADER_MAP)) {
    col[field] = headers.findIndex((h) => names.includes(h));
  }
  const missing = ['supplier', 'number', 'issueDate', 'dueDate', 'amount'].filter((f) => col[f] < 0);
  if (missing.length) return { invoices: [], errors: ['اعمدة ناقصة: ' + missing.join('، ')] };
  const invoices = [], errors = [];
  rows.slice(1).forEach((row, i) => {
    if (row.every((c) => c === null || c === undefined || c === '')) return;
    const cellDate = (v) => {
      if (v instanceof Date) return v.toISOString().slice(0, 10);
      return String(v ?? '').trim().slice(0, 10);
    };
    const raw = {
      supplier: String(row[col.supplier] ?? ''),
      number: String(row[col.number] ?? ''),
      issueDate: cellDate(row[col.issueDate]),
      dueDate: cellDate(row[col.dueDate]),
      amount: row[col.amount],
      paid: col.paid >= 0 ? row[col.paid] ?? 0 : 0,
    };
    const parsed = invoiceSchema.safeParse(raw);
    if (!parsed.success) {
      errors.push('سطر ' + (i + 2) + ': ' + parsed.error.issues.map((e) => e.message).join('، '));
      return;
    }
    const d = parsed.data;
    invoices.push({
      id: 'imp-' + Date.now() + '-' + i,
      supplier: d.supplier, number: d.number,
      issueDate: d.issueDate, dueDate: d.dueDate,
      amountCents: toCents(d.amount), paidCents: toCents(d.paid),
    });
  });
  return { invoices, errors };
}
