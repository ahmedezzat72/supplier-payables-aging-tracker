import assert from 'node:assert';
import { bucketOf, mapImportRows, sampleInvoices, summarize, toCents } from '../src/logic.js';

const today = '2026-12-31';
const sample = sampleInvoices(today);
const s = summarize(sample, today);
assert.equal(s.checkDiff, 0, 'aging buckets must equal total');
assert.ok(s.total > 0 && s.overdue > 0 && s.suppliers >= 5);
assert.equal(bucketOf({ dueDate: '2026-12-31' }, today), 'notDue');
assert.equal(bucketOf({ dueDate: '2026-12-01' }, today), 'd30');
assert.equal(bucketOf({ dueDate: '2026-09-01' }, today), 'over90');
assert.equal(toCents(10.005), 1001);

const good = mapImportRows([
  ['supplier', 'number', 'issueDate', 'dueDate', 'amount', 'paid'],
  ['مورد تجريبي', 'A1', '2026-12-01', '2026-12-20', 1000.5, 250],
  ['مورد خاطئ', 'A2', '2026-12-10', '2026-12-01', 500, 0],
]);
assert.equal(good.invoices.length, 1);
assert.equal(good.invoices[0].amountCents, 100050);
assert.equal(good.errors.length, 1);
assert.ok(good.errors[0].includes('سطر 3'));

const arabic = mapImportRows([
  ['المورد', 'رقم الفاتورة', 'تاريخ الاصدار', 'تاريخ الاستحقاق', 'المبلغ', 'المدفوع'],
  ['مورد عربي', 'B1', '2026-12-01', '2027-01-15', 2000, 0],
]);
assert.equal(arabic.invoices.length, 1);
assert.equal(arabic.errors.length, 0);

console.log('logic tests passed:', { total: s.total / 100, overdue: s.overdue / 100, suppliers: s.suppliers });
