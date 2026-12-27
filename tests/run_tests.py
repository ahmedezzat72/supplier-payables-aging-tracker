#!/usr/bin/env python3
"""Runnable tests for the Supplier Payables Aging Tracker.

Usage: python3 tests/run_tests.py
Checks required files, JS syntax + calculation logic (via Node if available),
the Excel workbook builder (openpyxl), CSV shape, and forbidden-claim words.
"""
from __future__ import annotations

import csv
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
FAILURES: list[str] = []


def check(name: str, condition: bool, detail: str = "") -> None:
    status = "PASS" if condition else "FAIL"
    print(f"[{status}] {name}" + (f" — {detail}" if detail and not condition else ""))
    if not condition:
        FAILURES.append(name)


def main() -> int:
    # ---- required files ----
    for rel in ("index.html", "README.md", "sample-data.csv", "build_workbook.py",
                "preview.png", "tests/run_tests.py"):
        check(f"exists: {rel}", (ROOT / rel).is_file())

    html = (ROOT / "index.html").read_text(encoding="utf-8")
    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    builder_src = (ROOT / "build_workbook.py").read_text(encoding="utf-8")

    # ---- HTML structure / features ----
    check("html is Arabic RTL", 'lang="ar"' in html and 'dir="rtl"' in html)
    check("no external deps except ExcelJS CDN ( CDN/scripts", not re.search(
        r'<script[^>]+src=|<link[^>]+href=["\']https?://', html))
    for marker in ("kpiTotal", "kpiOverdue", "kpiDue7", "kpiOpen",
                   "bucketChart", "priorityDonut", "supplierChart",
                   "search", "bucketFilter", "priorityFilter", "statusFilter",
                   "exportBtn", "importBtn", "restoreBtn", "clearBtn", "kpiHeld", "kpiRun",
                   "holdFilter", "fHold", "fPlanned", "stmtSupplier", "stmtBalance",
                   "snapshotBtn", "paymentRun", "statementReconciliation", "agingSnapshot",
                   "exportExcelBtn", "backupBtn", "restoreJsonBtn", "guideBtn", "guidePanel",
                   "importPreview", "printReport", "rowsToInvoices", "validateBackup",
                   "buildExcelXml", "الإصدار 4", "kpiAdv", "kpiDisc", "kpiProp", "allocAutoBtn", "propAddBtn", "applyAdvanceAllocation", "executeProposal", "يبدأ فارغًا", "اكتب: مسح",
                   "localStorage", "@media print", "overflow-x:auto", "SAMPLE"):
        check(f"html contains: {marker}", marker in html)

    # ---- forbidden claim words (honest positioning) ----
    forbidden = [r"\bPOS\b", r"\bOdoo\b", r"\bSAP\b", r"\bQuickBooks\b", r"\bXero\b",
                 r"Power\s*BI", r"\bfluent\b", r"tax\s+filing",
                 r"full\s+month-end\s+closing"]
    for label, text in (("index.html", html), ("README.md", readme),
                        ("build_workbook.py", builder_src)):
        hits = [p for p in forbidden if re.search(p, text, re.IGNORECASE)]
        check(f"no forbidden claims in {label}", not hits, f"found {hits}")
    check("README names Ahmed honestly",
          "Ahmed Ezzat Ahmed" in readme and "SAMPLE" in readme)

    # ---- CSV shape ----
    with (ROOT / "sample-data.csv").open(newline="", encoding="utf-8") as fh:
        rows = list(csv.DictReader(fh))
    check("csv headers", rows and list(rows[0].keys()) == [
        "supplier", "invoice_no", "invoice_date", "due_date", "amount",
        "paid_amount", "withholding_rate_percent", "notes",
        "hold_reason", "planned_date", "discount_rate_percent", "discount_date", "discount_taken"])
    check("csv has 9 SAMPLE rows", len(rows) == 9 and
          all("SAMPLE" in r["notes"] for r in rows))

    # ---- JS syntax + logic via Node ----
    scripts = re.findall(r"<script>(.*?)</script>", html, re.DOTALL)
    check("single inline script, no CDN", len(scripts) == 1 and "cdn" not in html.lower())
    node = shutil.which("node")
    if node and scripts:
        with tempfile.TemporaryDirectory() as tmp:
            app_js = Path(tmp) / "app.js"
            app_js.write_text(scripts[0], encoding="utf-8")
            proc = subprocess.run([node, "--check", str(app_js)],
                                  capture_output=True, text=True)
            check("node --check passes", proc.returncode == 0, proc.stderr.strip())

            runner = Path(tmp) / "runner.js"
            runner.write_text(r"""
const assert = require("assert");
const m = require(process.argv[2]);
// withholding + net due
assert.strictEqual(m.withholdingValue(85000, 1), 850);
assert.strictEqual(m.withholdingValue(12000, 5), 600);
assert.strictEqual(m.netDue({amount:85000, paid:20000, withholdingRate:1}), 64150);
assert.strictEqual(m.netDue({amount:20000, paid:19000, withholdingRate:5}), 0);
// days overdue (signed) + buckets at boundaries
const asOf = "2026-12-26";
const inv = (due, amount=10000, paid=0, rate=0) =>
  ({supplier:"S (SAMPLE)", invoiceNo:"T", invoiceDate:"2026-01-01", dueDate:due,
    amount, paid, withholdingRate:rate, notes:"SAMPLE"});
assert.strictEqual(m.daysOverdue(inv("2026-12-20"), asOf), 6);
assert.strictEqual(m.daysOverdue(inv("2027-01-05"), asOf), -10);
assert.strictEqual(m.agingBucket(inv("2027-01-05"), asOf), "not-due");
assert.strictEqual(m.agingBucket(inv("2026-12-26"), asOf), "not-due");
assert.strictEqual(m.agingBucket(inv("2026-11-26"), asOf), "1-30");   // 30 days
assert.strictEqual(m.agingBucket(inv("2026-11-25"), asOf), "31-60");  // 31 days
assert.strictEqual(m.agingBucket(inv("2026-10-27"), asOf), "31-60");  // 60 days
assert.strictEqual(m.agingBucket(inv("2026-10-26"), asOf), "61-90");  // 61 days
assert.strictEqual(m.agingBucket(inv("2026-09-27"), asOf), "61-90");  // 90 days
assert.strictEqual(m.agingBucket(inv("2026-09-26"), asOf), "90+");    // 91 days
assert.strictEqual(m.agingBucket(inv("2026-01-01", 10000, 10000), asOf), "paid");
// priority rule
assert.strictEqual(m.paymentPriority(inv("2026-11-20"), asOf), "urgent");        // >30 overdue
assert.strictEqual(m.paymentPriority(inv("2026-12-29", 64000, 0, 1), asOf), "urgent"); // due<=3d, net>=50k
assert.strictEqual(m.paymentPriority(inv("2026-12-29", 10000), asOf), "medium"); // due<=3d, small
assert.strictEqual(m.paymentPriority(inv("2026-12-20"), asOf), "medium");        // 1-30 overdue
assert.strictEqual(m.paymentPriority(inv("2027-01-02"), asOf), "medium");        // due in 7d
assert.strictEqual(m.paymentPriority(inv("2027-01-20"), asOf), "normal");
assert.strictEqual(m.paymentPriority(inv("2026-01-01", 10000, 10000), asOf), "none");
// status
assert.strictEqual(m.invoiceStatus(inv("2026-01-01", 10000, 10000), asOf), "مسددة كلياً");
assert.strictEqual(m.invoiceStatus(inv("2026-12-20"), asOf), "متأخرة");
assert.strictEqual(m.invoiceStatus(inv("2027-01-20", 10000, 4000), asOf), "مسددة جزئياً");
// SAMPLE seed + KPIs + chart totals reconcile
const seed = m.sampleInvoices(new Date(2026, 11, 26));
assert.strictEqual(seed.length, 9);
const k = m.computeKpis(seed, asOf);
assert.deepStrictEqual(k, {totalNet:296969, overdueAmount:182090, dueNext7:82110, openCount:8,
  heldAmount:106540, heldCount:3, paymentRun7:146260, paymentRunCount:3});
assert.strictEqual(m.isHeld(seed[1]), true); assert.strictEqual(m.isHeld(seed[0]), false);
assert.deepStrictEqual(m.heldTotals(seed), {amount:106540, count:3});
const run=m.paymentRun(seed, asOf, 7);
assert.strictEqual(run.amount,146260); assert.strictEqual(run.count,3);
assert.deepStrictEqual(run.items.map(x=>x.invoiceNo), ["SMP-1001","SMP-1005","SMP-1006"]);
const rec=m.statementReconciliation(seed, seed[0].supplier, 127510);
assert.strictEqual(rec.appNet,127510); assert.strictEqual(rec.matched,true); assert.strictEqual(rec.difference,0);
const rec2=m.statementReconciliation(seed, seed[0].supplier, 130000);
assert.strictEqual(rec2.difference,2490); assert.strictEqual(rec2.matched,false);
const snap=m.agingSnapshot(seed, asOf);
assert.strictEqual(snap.totalNet,296969); assert.strictEqual(snap.heldAmount,106540);
assert.strictEqual(snap.buckets["61-90"],64150);
assert.deepStrictEqual(m.snapshotDelta(snap,{totalNet:290000,overdueAmount:180000,heldAmount:100000,openCount:9}),
  {totalNet:6969,overdueAmount:2090,heldAmount:6540,openCount:-1});
const bt = m.bucketTotals(seed, asOf);
assert.strictEqual(bt["not-due"]+bt["1-30"]+bt["31-60"]+bt["61-90"]+bt["90+"], k.totalNet);
const pt = m.priorityTotals(seed, asOf);
assert.strictEqual(pt.urgent+pt.medium+pt.normal, k.totalNet);
assert.strictEqual(m.supplierTotals(seed)[0].total, 127510);
// CSV round-trip incl. quoted commas
const csv = m.invoicesToCsv(seed);
const back = m.csvToInvoices(csv);
assert.strictEqual(back.length, 9);
assert.strictEqual(back[0].invoiceNo, "SMP-1001");
assert.strictEqual(back[0].amount, 85000);
assert.strictEqual(back[1].holdReason, "docs"); assert.ok(back[0].plannedDate);
const legacy=m.csvToInvoices('supplier,invoice_no,invoice_date,due_date,amount,paid_amount,withholding_rate_percent,notes\nLegacy (SAMPLE),L-1,2026-12-01,2026-12-31,1000,0,1,SAMPLE\n');
assert.strictEqual(legacy[0].holdReason,"none"); assert.strictEqual(legacy[0].plannedDate,"");
const quoted = m.csvToInvoices('supplier,invoice_no,invoice_date,due_date,amount,paid_amount,withholding_rate_percent,notes\n"Acme, Ltd (SAMPLE)",X-1,2026-12-01,2026-12-31,1000,0,1,"note, with comma"\n');
assert.strictEqual(quoted[0].supplier, "Acme, Ltd (SAMPLE)");

// v3 real-use: Arabic headers, numbered errors, duplicates, validation
const ar = m.csvToInvoicesV3("المورد,رقم الفاتورة,تاريخ الفاتورة,تاريخ الاستحقاق,المبلغ,المسدد,نسبة الاستقطاع,ملاحظات,سبب الحجز,تاريخ السداد المخطط\nمورد أ,A-1,01/12/2026,31/12/2026,\"١٠٬٠٠٠\",1000,1,تجربة,فرق سعر,28/12/2026\nمورد أ,A-1,2026-12-01,2026-12-31,5000,0,0,مكررة,,\nمورد ب,B-1,2026-12-10,2026-12-01,-5,0,0,خاطئة,,\n");
assert.strictEqual(ar.invoices.length,1);
assert.strictEqual(ar.invoices[0].amount,10000);
assert.strictEqual(ar.invoices[0].holdReason,"price");
assert.strictEqual(ar.invoices[0].dueDate,"2026-12-31");
assert.strictEqual(ar.errors.length,2);
assert.ok(ar.errors[0].startsWith("صف 3:") && ar.errors[0].includes("مكررة"));
assert.ok(ar.errors[1].startsWith("صف 4:"));
assert.strictEqual(m.parseDateLoose(46023),"2026-01-01"); // Excel serial
assert.ok(m.validateInvoice({supplier:"X",invoiceNo:"1",invoiceDate:"2026-01-01",dueDate:"2026-01-31",amount:1000,paid:2000,withholdingRate:0},[],null).length>0);
assert.strictEqual(m.validateInvoice(seed[0],seed,seed[0].id).length,0);
// v3 JSON backup round-trip + rejection
const backup=m.makeBackup(seed,[snap]);
const restored=m.validateBackup(JSON.parse(JSON.stringify(backup)));
assert.strictEqual(restored.ok,true); assert.strictEqual(restored.invoices.length,9);
assert.strictEqual(m.validateBackup({app:"other",invoices:[]}).ok,false);
assert.strictEqual(m.validateBackup({app:"supplier-payables-aging-tracker",invoices:[{supplier:""}]}).ok,false);
// v3 formatted Excel export (SpreadsheetML, 4 sheets, totals present)
const xml=m.buildExcelXml(seed,asOf);
assert.ok(xml.includes('ss:Name="ملخص"')&&xml.includes('ss:Name="الفواتير"'));
assert.ok(xml.includes('ss:Name="الموردون"')&&xml.includes('ss:Name="شرائح الأعمار"'));
assert.ok(xml.includes("296969")&&xml.includes("SMP-1001"));
// v4 advances allocation approval discount
const adv=m.sampleAdvances(new Date(2026,11,26))[0];
assert.strictEqual(m.advanceUnallocated(adv),10000);
let plan=m.planAllocation(seed,adv.supplier,70000);
assert.deepStrictEqual(plan.lines.map(x=>x.invoiceNo),["SMP-1001","SMP-1005"]);
assert.strictEqual(plan.allocated,70000); assert.strictEqual(plan.remainder,0);
let seed2=JSON.parse(JSON.stringify(seed)); let adv2=JSON.parse(JSON.stringify(adv));
let ares=m.applyAdvanceAllocation(seed2,adv2,"s1",10000,asOf);
assert.strictEqual(ares.ok,true); assert.strictEqual(m.netDue(seed2[0]),54150); assert.strictEqual(m.advanceUnallocated(adv2),0);
assert.strictEqual(m.applyAdvanceAllocation(seed2,adv2,"s5",1,asOf).ok,false);
assert.strictEqual(m.applyAdvanceAllocation(seed,JSON.parse(JSON.stringify(adv)),"s2",100,asOf).ok,false);
assert.strictEqual(m.earlyDiscountPotential(seed[5],asOf),375);
assert.deepStrictEqual(m.discountSummary(seed,asOf),{amount:375,count:1,expiring7:375});
let prop={supplier:seed[5].supplier,date:asOf,amount:18375,discount:375,method:"تحويل",reference:"T",preparedBy:"Ahmed",status:"draft",lines:[]};
assert.strictEqual(m.validateProposal(seed,prop).length,0);
assert.strictEqual(m.executeProposal(seed,prop).ok,false);
assert.strictEqual(m.approveProposal(prop,"Ahmed").ok,false);
assert.strictEqual(m.approveProposal(prop,"Manager").ok,true);
let seed3=JSON.parse(JSON.stringify(seed)); let prop2=JSON.parse(JSON.stringify(prop));
assert.strictEqual(m.executeProposal(seed3,prop2).ok,true);
assert.strictEqual(m.netDue(seed3[5]),0); assert.strictEqual(seed3[5].paid,18375); assert.strictEqual(seed3[5].discountTaken,375);
let prop3={supplier:seed[0].supplier,date:asOf,amount:1000,discount:0,preparedBy:"A",status:"draft"};
assert.strictEqual(m.rejectProposal(prop3,"B","").ok,false);
assert.strictEqual(m.rejectProposal(prop3,"B","نقص مستند").ok,true);
const backup4=m.makeBackup(seed,[snap],[adv],[prop3],[]);
const restored4=m.validateBackup(JSON.parse(JSON.stringify(backup4)));
assert.strictEqual(restored4.ok,true); assert.strictEqual(restored4.advances.length,1); assert.strictEqual(restored4.proposals.length,1);
const xml4=m.buildExcelXml(seed,asOf,[adv],[prop3]);
assert.ok(xml4.includes('ss:Name="دفعات واعتماد"'));
console.log("JS logic assertions passed");
""", encoding="utf-8")
            proc = subprocess.run([node, str(runner), str(app_js)],
                                  capture_output=True, text=True)
            check("JS calculation logic assertions", proc.returncode == 0,
                  (proc.stdout + proc.stderr).strip()[-500:])
    else:
        print("[SKIP] node not available — JS checks skipped")

    # ---- workbook builder ----
    try:
        from openpyxl import load_workbook
    except ImportError:
        check("openpyxl available", False, "pip install openpyxl")
        load_workbook = None
    if load_workbook:
        with tempfile.TemporaryDirectory() as tmp:
            out = Path(tmp) / "wb.xlsx"
            proc = subprocess.run(
                [sys.executable, str(ROOT / "build_workbook.py"), str(out)],
                capture_output=True, text=True)
            check("workbook builder runs", proc.returncode == 0 and out.is_file(),
                  (proc.stdout + proc.stderr).strip()[-500:])
            if out.is_file():
                wb = load_workbook(out)
                check("workbook sheets", wb.sheetnames ==
                      ["Home", "لوحة المؤشرات", "إدخال", "دفعات واعتماد", "تقرير", "فحوصات", "شرح"],
                      str(wb.sheetnames))
                inp, rep, chk, dash = (wb["إدخال"], wb["تقرير"],
                                       wb["فحوصات"], wb["لوحة المؤشرات"])
                check("input sheet RTL", inp.sheet_view.rightToLeft is True)
                check("input freeze + filter",
                      inp.freeze_panes == "A4" and bool(inp.auto_filter.ref))
                check("input print setup", inp.page_setup.orientation == "landscape"
                      and inp.print_title_rows.replace("$", "") == "1:3")
                check("sample supplier present", "SAMPLE" in str(inp["A4"].value))
                check("withholding formula", str(inp["H4"].value).startswith("=IF")
                      and "ROUND(E4*G4,2)" in str(inp["H4"].value))
                check("net due formula", "E4-H4-F4" in str(inp["I4"].value))
                check("bucket formula", "61-90" in str(inp["K4"].value))
                check("priority formula", "عاجلة" in str(inp["L4"].value)
                      and "50000" in str(inp["L4"].value))
                check("yellow input / blue formula fills",
                      inp["A4"].fill.fgColor.rgb.endswith("FFF3B0")
                      and inp["H4"].fill.fgColor.rgb.endswith("DCEEFF"))
                check("v2 hold/planned/run columns", inp["O3"].value == "سبب الحجز / النزاع"
                      and inp["P3"].value == "تاريخ السداد المخطط"
                      and "P4>=$B$2" in str(inp["Q4"].value)
                      and inp["O5"].value == "مستندات ناقصة")
                check("v2 report held/run KPIs", "SUMIFS" in str(rep["B7"].value)
                      and str(rep["B8"].value).startswith("=SUM("))
                check("report KPI formulas use SUMIF/SUMIFS",
                      "SUMIF" in str(rep["B3"].value)
                      and "SUMIFS" in str(rep["B4"].value))
                check("dashboard KPI links + charts",
                      str(dash["A5"].value).startswith("=")
                      and len(dash._charts) >= 2)
                check("checks are zero-difference formulas",
                      all(str(chk.cell(row=r, column=3).value).startswith("=IF(ABS")
                          for r in range(3, 13)))

    print()
    if FAILURES:
        print(f"FAILED: {len(FAILURES)} check(s): {', '.join(FAILURES)}")
        return 1
    print("ALL TESTS PASSED")
    return 0




if __name__ == "__main__":
    raise SystemExit(main())
