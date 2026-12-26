#!/usr/bin/env python3
"""Tests for مِعمار MI'MAR construction job costing (SAMPLE project).

Covers: JS logic under Node (retention/advance/WIP/over-under/forecast,
all earned-revenue methods, aging), CSV round-trip + sample-data.csv parity,
workbook structure/formulas/print setup, LibreOffice recalculation when
available, responsive static checks, and a forbidden-claims scan.
"""
import re
import shutil
import subprocess
import sys
import tempfile
import xml.etree.ElementTree as ET
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
PASS = []


def check(name, cond, detail=""):
    if cond:
        PASS.append(name)
        print(f"  ok  {name}")
    else:
        print(f"FAIL  {name} {detail}")
        sys.exit(1)


NODE_HARNESS = r"""
const fs = require('fs');
const assert = require('assert');
const m = require(process.argv[2]);
const approx = (a, b, msg) => assert(Math.abs(a - b) < 0.005, `${msg}: ${a} != ${b}`);

// --- seed totals (BOQ method) ---
const seed = m.seedData();
assert.strictEqual(seed.projects.length, 6);
assert.strictEqual(seed.boq.length, 22);
assert.strictEqual(seed.certs.length, 16);
assert.strictEqual(seed.costs.length, 31);
const today = new Date().toISOString().slice(0, 10);
const r = m.computeAll(seed, 'boq', today);
const t = r.totals;
approx(t.contract, 187250000, 'contract');
approx(t.boqValue, 187250000, 'boqValue');
approx(t.budgetCost, 161751000, 'budgetCost');
approx(t.earned, 89330050, 'earned boq');
approx(t.billed, 83100000, 'billed');
approx(t.wip, 7065800, 'wip');
approx(t.overBilling, 835750, 'overBilling');
approx(t.retentionHeld, 4665000, 'retention');
approx(t.advanceReceived, 21925000, 'advance received');
approx(t.recovered, 10200000, 'advance recovered');
approx(t.advanceBalance, 11725000, 'advance balance');
approx(t.netCertified, 68045000, 'net certified');
approx(t.collected, 52135000, 'collected');
approx(t.receivable, 15910000, 'receivable');
approx(t.committed, 85550000, 'committed');
approx(t.actual, 76820000, 'actual');
approx(t.committedRemaining, 8730000, 'committed remaining');
approx(t.forecastFinal, 165420000, 'forecast final');
approx(t.forecastMargin, 21830000, 'forecast margin');
approx(t.earnedMargin, 12510050, 'earned margin');
approx(t.byCat['مواد'].actual, 38330000, 'materials actual');
approx(t.byCat['مقاولو باطن'].committed, 14000000, 'subcontractor committed');
r.checks.forEach(c => approx(c.diff, 0, 'zero check: ' + c.label));
// aging buckets sum to receivable (all seed receivables positive)
approx(Object.values(t.aging).reduce((a, b) => a + b, 0), t.receivable, 'aging sum');

// per-project over/under: only PRJ-03 overbilled, PRJ-05 exact
const byCode = {};
r.rows.forEach(x => byCode[x.project.code] = x);
approx(byCode['PRJ-03'].overBilling, 835750, 'PRJ-03 over');
approx(byCode['PRJ-03'].wip, 0, 'PRJ-03 wip');
approx(byCode['PRJ-01'].wip, 4728000, 'PRJ-01 wip');
approx(byCode['PRJ-05'].wip + byCode['PRJ-05'].overBilling, 0, 'PRJ-05 exact');
approx(byCode['PRJ-06'].forecastMargin, -20000, 'PRJ-06 negative forecast margin');
approx(byCode['PRJ-05'].advanceBalance, 0, 'PRJ-05 advance fully recovered');
approx(byCode['PRJ-05'].retentionHeld, 620000, 'PRJ-05 retention held after completion');

// --- earned-revenue methods ---
const rc = m.computeAll(seed, 'certs', today);
approx(rc.totals.earned, rc.totals.billed, 'certs method earned=billed');
approx(rc.totals.wip + rc.totals.overBilling, 0, 'certs method no wip/over');
rc.checks.forEach(c => approx(c.diff, 0, 'certs zero check'));
const rk = m.computeAll(seed, 'cost', today);
assert(rk.totals.earned > 0 && rk.totals.earned < t.contract, 'cost method earned in range');
rk.checks.forEach(c => approx(c.diff, 0, 'cost zero check'));
// cost-to-cost per project: contract * actual/forecast
const p1 = byCode['PRJ-01'];
const p1cost = rk.rows.find(x => x.project.code === 'PRJ-01');
approx(p1cost.earned, Math.min(p1.contract, p1.contract * p1.actual / p1.forecastFinal), 'cost-to-cost PRJ-01');

// --- certificate math: retention %, advance recovery, deductions, receivable ---
const proj = { retentionPct: 10, contractValue: 1000000, advanceReceived: 200000 };
const cm = m.certMath({ gross: 300000, advanceRecovery: 60000, deductions: 5000, collected: 100000 }, proj);
approx(cm.retention, 30000, 'retention 10%');
approx(cm.net, 205000, 'net = gross-ret-rec-ded');
approx(cm.receivable, 105000, 'receivable = net-collected');
approx(cm.expectedRecovery, 60000, 'expected recovery = gross*advance/contract');
const cm0 = m.certMath({ gross: 100000, advanceRecovery: 0, deductions: 0, collected: 95000 },
                       { retentionPct: 5, contractValue: 0, advanceReceived: 0 });
approx(cm0.retention, 5000, 'retention 5%');
approx(cm0.receivable, 0, 'fully collected');

// --- BOQ math ---
const bm = m.boqMath({ qty: 100, rate: 500, costRate: 420, pctComplete: 40 });
approx(bm.value, 50000, 'boq value');
approx(bm.budget, 42000, 'boq budget');
approx(bm.earned, 20000, 'boq earned');

// --- synthetic over/under + advance balance + forecast ---
const synth = {
  projects: [{ id: 'x', code: 'X', name: 'X SAMPLE', client: '', location: '', status: 'جارٍ',
               contractValue: 1000000, start: '', end: '', retentionPct: 5,
               advanceReceived: 100000, forecastETC: 300000 }],
  boq: [{ id: 'b', projectId: 'x', code: '1', description: '', unit: 'مقطوعية',
          qty: 1, rate: 1000000, costRate: 850000, pctComplete: 50 }],
  certs: [{ id: 'c', projectId: 'x', code: 'م1', date: '2026-01-01', gross: 600000,
            advanceRecovery: 60000, deductions: 0, collected: 510000, dueDate: '2026-02-01' }],
  costs: [{ id: 'k', projectId: 'x', date: '2026-01-15', category: 'مواد', description: '',
            supplier: '', committed: 500000, actual: 450000 }]
};
const sx = m.computeAll(synth, 'boq', '2026-03-15').rows[0];
approx(sx.earned, 500000, 'synth earned');
approx(sx.overBilling, 100000, 'synth overbilling');
approx(sx.wip, 0, 'synth wip');
approx(sx.retentionHeld, 30000, 'synth retention');
approx(sx.netCertified, 510000, 'synth net');
approx(sx.receivable, 0, 'synth receivable');
approx(sx.advanceBalance, 40000, 'synth advance balance');
approx(sx.forecastFinal, 750000, 'synth forecast');
approx(sx.forecastMargin, 250000, 'synth forecast margin');
approx(sx.committedRemaining, 50000, 'synth committed remaining');

// --- aging buckets ---
assert.strictEqual(m.agingBucket('2026-12-31', '2026-12-26'), 'غير مستحق');
assert.strictEqual(m.agingBucket('2026-12-01', '2026-12-26'), '1–30');
assert.strictEqual(m.agingBucket('2026-11-10', '2026-12-26'), '31–60');
assert.strictEqual(m.agingBucket('2026-10-15', '2026-12-26'), '61–90');
assert.strictEqual(m.agingBucket('2026-08-01', '2026-12-26'), 'أكثر من 90');

// --- CSV round-trip: seed -> csv -> parse -> same totals ---
const csv = m.toCSV(seed);
const back = m.parseCSV(csv);
const rb = m.computeAll(back, 'boq', today);
approx(rb.totals.contract, t.contract, 'roundtrip contract');
approx(rb.totals.earned, t.earned, 'roundtrip earned');
approx(rb.totals.receivable, t.receivable, 'roundtrip receivable');
approx(rb.totals.retentionHeld, t.retentionHeld, 'roundtrip retention');
assert.strictEqual(back.projects.length, 6);
assert.strictEqual(back.boq.length, 22);
assert.strictEqual(back.certs.length, 16);
assert.strictEqual(back.costs.length, 31);
// quoted cells with commas survive
const tricky = JSON.parse(JSON.stringify(seed));
tricky.projects[0].name = 'برج "أ", SAMPLE';
const back2 = m.parseCSV(m.toCSV(tricky));
assert.strictEqual(back2.projects[0].name, 'برج "أ", SAMPLE');

// --- sample-data.csv parity with seed amounts ---
const sampleCsv = fs.readFileSync(process.argv[3], 'utf8');
const fromFile = m.parseCSV(sampleCsv);
const rf = m.computeAll(fromFile, 'boq', '2026-12-26');
approx(rf.totals.contract, t.contract, 'sample csv contract');
approx(rf.totals.earned, t.earned, 'sample csv earned');
approx(rf.totals.billed, t.billed, 'sample csv billed');
approx(rf.totals.receivable, t.receivable, 'sample csv receivable');
approx(rf.totals.advanceBalance, t.advanceBalance, 'sample csv advance balance');
approx(rf.totals.forecastMargin, t.forecastMargin, 'sample csv forecast margin');
rf.checks.forEach(c => approx(c.diff, 0, 'sample csv zero check'));

console.log('NODE-OK');
"""


def main():
    html = (ROOT / "index.html").read_text(encoding="utf-8")
    readme = (ROOT / "README.md").read_text(encoding="utf-8")

    print("== JS logic (Node) ==")
    node = shutil.which("node")
    check("node available", bool(node))
    m = re.search(r"<script>(.*)</script>", html, re.S)
    check("inline script found", bool(m))
    with tempfile.TemporaryDirectory() as td:
        js = Path(td) / "app.js"
        js.write_text(m.group(1), encoding="utf-8")
        harness = Path(td) / "harness.js"
        harness.write_text(NODE_HARNESS, encoding="utf-8")
        out = subprocess.run([node, str(harness), str(js), str(ROOT / "sample-data.csv")],
                             capture_output=True, text=True, timeout=60)
        check("node harness: calculations/CSV/aging/methods", "NODE-OK" in out.stdout,
              out.stdout + out.stderr)

    print("== Responsive / static ==")
    for name, needle in [
        ("arabic rtl", '<html lang="ar" dir="rtl">'),
        ("viewport-fit cover", "viewport-fit=cover"),
        ("safe-area insets", "env(safe-area-inset-bottom)"),
        ("no page horizontal overflow", "overflow-x:clip"),
        ("tables internal scroll", ".tablewrap{overflow-x:auto"),
        ("touch targets >=44px", "min-height:44px"),
        ("inputs 16px small screens", "@media (max-width:820px)"),
        ("inputs 16px coarse pointer", "@media (pointer:coarse)"),
        ("small phone breakpoint", "@media (max-width:430px)"),
        ("fluid grids minmax min(100%", "minmax(min(100%,"),
        ("charts fluid bars", ".track{height:20px"),
        ("print A4 landscape", "size:A4 landscape"),
        ("localStorage persistence", "localStorage"),
        ("csv import/export", "toCSV(state)"),
        ("reset SAMPLE", "btnReset"),
        ("earned method selector", "methodSel"),
        ("SAMPLE labelled", "بيانات SAMPLE خيالية"),
        ("no external resources", None),
    ]:
        if needle is None:
            ext = re.findall(r'(?:src|href)\s*=\s*"https?://', html)
            check(name, not ext, str(ext))
        else:
            check(name, needle in html)
    check("16px input rule present", html.count("font-size:16px") >= 2)
    check("preview.svg valid xml", ET.parse(ROOT / "preview.svg") is not None)
    check("readme homepage", "https://ahmedezzat72.github.io/construction-job-costing/" in readme)
    check("readme SAMPLE honesty", "SAMPLE" in readme and "خيالية" in readme)

    print("== Workbook ==")
    from openpyxl import load_workbook
    with tempfile.TemporaryDirectory() as td:
        out_xlsx = Path(td) / "rebuilt.xlsx"
        proc = subprocess.run([sys.executable, str(ROOT / "build_workbook.py"), str(out_xlsx)],
                              capture_output=True, text=True, timeout=120)
        check("build_workbook.py runs", proc.returncode == 0, proc.stdout + proc.stderr)
        wb = load_workbook(out_xlsx)
        expect = ["شرح", "مشاريع-عقود", "مقايسة-BOQ", "مستخلصات",
                  "تكاليف-التزامات", "لوحة-مؤشرات", "ذمم-واحتفاظ"]
        check("7 arabic sheets", wb.sheetnames == expect, str(wb.sheetnames))
        check("all sheets RTL", all(ws.sheet_view.rightToLeft for ws in wb.worksheets))
        check("no external links", not getattr(wb, "_external_links", []))
        formulas = yellow = blue = 0
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for c in row:
                    if isinstance(c.value, str) and c.value.startswith("="):
                        formulas += 1
                    fg = (c.fill.fgColor.rgb or "") if c.fill and c.fill.fgColor else ""
                    if fg.endswith("FFF2CC"):
                        yellow += 1
                    if fg.endswith("DDEBF7"):
                        blue += 1
        check(f"live formulas ({formulas})", formulas > 900)
        check(f"yellow inputs ({yellow}) / blue formulas ({blue})", yellow > 300 and blue > 900)
        dash = wb["لوحة-مؤشرات"]
        check("dashboard charts", len(dash._charts) >= 2)
        check("method input cell", dash["B3"].value == "نسبة إنجاز BOQ")
        check("validations present",
              sum(len(ws.data_validations.dataValidation) for ws in wb.worksheets) >= 4)
        for name in expect[1:]:
            ws = wb[name]
            check(f"print setup {name}",
                  ws.page_setup.orientation == "landscape"
                  and ws.sheet_properties.pageSetUpPr.fitToPage
                  and ws.page_setup.fitToWidth == 1)
        check("freeze panes", wb["مشاريع-عقود"].freeze_panes == "A5")
        check("shipped xlsx exists", (ROOT / "construction-job-costing.xlsx").exists())

        print("== LibreOffice recalculation ==")
        soffice = shutil.which("soffice") or shutil.which("libreoffice")
        if not soffice:
            print("  skip LibreOffice not available")
        else:
            lo_dir = Path(td) / "lo"
            lo_dir.mkdir()
            proc = subprocess.run(
                [soffice, "--headless", "--calc", "--convert-to", "xlsx",
                 "--outdir", str(lo_dir), str(out_xlsx)],
                capture_output=True, text=True, timeout=180)
            converted = lo_dir / out_xlsx.name
            check("libreoffice converts", converted.exists(), proc.stdout + proc.stderr)
            wb2 = load_workbook(converted, data_only=True)
            d = wb2["لوحة-مؤشرات"]
            expected = {6: 187250000, 9: 89330050, 10: 83100000, 11: 7065800,
                        12: 835750, 15: 15910000, 16: 4665000, 19: 11725000,
                        21: 76820000, 23: 165420000, 25: 21830000}
            for row, val in expected.items():
                got = d.cell(row=row, column=2).value
                check(f"LO KPI row {row} = {val}", got is not None and abs(got - val) < 0.01,
                      f"got {got}")
            for row in range(6, 13):
                got = d.cell(row=row, column=4).value
                check(f"LO zero check row {row}", got is not None and abs(got) < 0.005, f"got {got}")
            ar = wb2["ذمم-واحتفاظ"]
            aging_diff = ar["E23"].value
            check("LO aging check zero",
                  aging_diff is not None and abs(aging_diff) < 0.005, f"got {aging_diff}")
            errs = [(ws.title, c.coordinate, c.value) for ws in wb2.worksheets
                    for row in ws.iter_rows() for c in row
                    if isinstance(c.value, str) and c.value.startswith("#")]
            check("LO no formula errors", not errs, str(errs[:5]))

    print("== Forbidden-claims scan ==")
    forbidden = re.compile(r"\b(POS|Odoo|SAP|QuickBooks|Xero|Power\s?BI)\b", re.I)
    for fname in ["index.html", "README.md", "build_workbook.py", "preview.svg", "sample-data.csv"]:
        text = (ROOT / fname).read_text(encoding="utf-8")
        hits = forbidden.findall(text)
        check(f"no forbidden claims in {fname}", not hits, str(hits))
    check("no legal-advice offering",
          "لا يقدّم استشارة قانونية" in html or "لا يقدم استشارة قانونية" in readme)

    print(f"\nALL {len(PASS)} CHECKS PASSED")


if __name__ == "__main__":
    main()
