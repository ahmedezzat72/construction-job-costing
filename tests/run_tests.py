#!/usr/bin/env python3
"""Tests for معمار MI'MAR v4 construction job costing (SAMPLE project).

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


// --- v2: empty, migration, lifecycle pipeline ---
assert.strictEqual(m.emptyState().projects.length, 0);
assert.strictEqual(m.emptyState().mode, 'empty');
const legacy = JSON.parse(JSON.stringify(seed));
delete legacy.mode; legacy.projects.forEach(x=>{delete x.variations;delete x.retentionReleased;});
legacy.certs.forEach(c=>delete c.status);
const mig = m.normalizeState(legacy);
assert.strictEqual(mig.mode, 'sample');
assert.strictEqual(mig.certs[0].status, 'مصدق');
approx(m.computeAll(mig,'boq',today).totals.billed, t.billed, 'migration preserves billed');
const pipe = JSON.parse(JSON.stringify(seed));
pipe.certs[0].status='مسودة'; pipe.certs[0].collected=0;
pipe.certs[1].status='مقدم'; pipe.certs[1].collected=0;
const rp = m.computeAll(pipe,'boq',today);
approx(rp.totals.pipelineGross, 14300000, 'pipeline gross');
approx(rp.totals.billed, t.billed-14300000, 'pipeline excluded from billed');
rp.checks.forEach(c=>approx(c.diff,0,'pipeline zero check'));
assert.strictEqual(m.canTransition('مسودة','معتمد'), true);
assert.strictEqual(m.canTransition('مصدق','مقدم'), false);
const vr = JSON.parse(JSON.stringify(seed));
vr.projects[0].variations=2000000; vr.projects[0].retentionReleased=100000;
const rv = m.computeAll(vr,'boq',today);
approx(rv.totals.contract, t.contract+2000000, 'variations in contract');
approx(rv.totals.retentionHeld, t.retentionHeld-100000, 'retention released');
approx(Object.values(rv.totals.retentionAging).reduce((a,b)=>a+b,0), rv.totals.retentionHeld, 'retention aging sum');
rv.checks.forEach(c=>approx(c.diff,0,'variations zero check'));
const sched = m.advanceSchedule(seed,'p1');
assert.strictEqual(sched.length, 3);
approx(sched[2].cumulative, 2050000, 'advance cumulative p1');
approx(sched[2].balance, 4800000-2050000, 'advance balance p1');
const vs = JSON.parse(JSON.stringify(seed));
assert(m.validateEntity(vs,'projects',{...vs.projects[0],id:'new'},null).length>0,'duplicate project code');
assert(m.validateEntity(vs,'projects',{...vs.projects[0],id:'new',code:'NEW',retentionPct:150},null).length>0,'retention pct');
assert(m.validateEntity(vs,'certs',{...vs.certs[0],id:'new',code:'مستخلص 99',collected:99999999},null).length>0,'over collection');
assert(m.validateEntity(vs,'certs',{...vs.certs[0],id:'new',code:'مستخلص 98',advanceRecovery:99999999,collected:0},null).length>0,'advance recovery cap');
assert(m.validateEntity(vs,'costs',{...vs.costs[0],id:'new',actual:-5},null).length>0,'negative cost');
const warn = m.certWarnings(vs,{...vs.certs[0],id:'new',code:'مستخلص 97',gross:99999999},null);
assert(warn.length===1,'cumulative over contract warning');
const locked = JSON.parse(JSON.stringify(seed)); locked.lockedMonths=[locked.certs[0].date.slice(0,7)];
assert(m.validateEntity(locked,'certs',{...locked.certs[0]},locked.certs[0].id).length>0,'month lock blocks cert');
assert(m.validateEntity(locked,'costs',{...locked.costs[0],date:locked.certs[0].date},locked.costs[0].id).length>0,'month lock blocks cost');
const imp = m.importSheets([
 [['كود المشروع','اسم المشروع','العميل','الموقع','الحالة','قيمة العقد','تاريخ البدء','تاريخ الانتهاء','نسبة الاحتفاظ','الدفعة المقدمة','التكلفة المتبقية'],
  ['PRJ-99','مشروع استيراد','عميل','موقع','جارٍ','1000000','2026-01-01','2027-01-01','5','100000','600000'],
  ['PRJ-99','مكرر','عميل','موقع','جارٍ','100','2026-01-01','2027-01-01','5','0','0']],
 [['المشروع','رقم المستخلص','حالة المستخلص','التاريخ','تاريخ الاستحقاق','اجمالي المستخلص','استرداد المقدم','خصومات','المحصل'],
  ['PRJ-99','مستخلص 1','مصدق','2026-02-01','2026-03-01','400000','40000','0','300000'],
  ['PRJ-99','مستخلص 2','مسودة','2026-02-15','2026-03-15','50000','0','0','0'],
  ['PRJ-99','مستخلص 3','مصدق','2026-02-20','2026-03-20','800000','0','0','0']]
],[],null);
assert.strictEqual(imp.projects.length,1,'arabic import projects');
assert.strictEqual(imp.certs.length,3,'arabic import certs');
assert(imp.errors.some(e=>e.includes('صف 3')),'numbered import error');
assert(imp.warnings.length>=1,'import cumulative warning');
const impLegacy = m.importSheets([m.parseCSVRows(csv)],[],null);
assert.strictEqual(impLegacy.projects.length,6,'legacy import projects');
assert.strictEqual(impLegacy.certs.length,16,'legacy import certs');
const bk = m.makeBackup(seed);
const restored = m.validateBackup(JSON.parse(JSON.stringify(bk)));
assert.strictEqual(restored.ok,true,'backup ok');
approx(m.computeAll(restored.state,'boq',today).totals.billed,t.billed,'backup totals');
assert.strictEqual(m.validateBackup({app:'other',projects:[]}).ok,false,'foreign backup rejected');
assert.strictEqual(m.validateBackup({app:'construction-job-costing',projects:[{id:'x'}],boq:[],certs:[],costs:[]}).ok,false,'corrupt backup rejected');
const xml = m.buildExcelXml(seed,'boq',today);
assert.strictEqual((xml.match(/Worksheet ss:Name/g)||[]).length,13,'excel xml 13 sheets incl import sheet');
assert(xml.includes('جدول القيم')&&xml.includes('فحص التحصيل'),'excel sov sheets');
assert(xml.includes('جدول استرداد الدفعة المقدمة'),'excel advance sheet');


// --- v3 schedule of values + collected/due/retention check ---
approx(t.storedMaterials, 250000*5+120000*4, 'stored materials seed');
approx(t.sovVariance, 0, 'sov equals contract seed');
approx(t.sovBalanceToFinish, t.boqValue-89330050, 'sov balance seed');
approx(t.collectCheckDiff, 0, 'collect check seed');
const sov1=m.scheduleOfValues(seed,'p1');
approx(sov1.scheduled, byCode['PRJ-01'].boqValue, 'sov p1 scheduled');
approx(sov1.balanceToFinish, sov1.scheduled-sov1.earned, 'sov p1 balance');
approx(sov1.variance, sov1.scheduled-sov1.contract, 'sov p1 variance');
const cc1=m.collectionCheck(seed,'p1');
approx(cc1.diff,0,'collection check p1');
approx(cc1.gross, cc1.collected+cc1.due+cc1.retentionTotal+cc1.recovery+cc1.deductions,'collection equation p1');
seed.projects.forEach(pr=>approx(m.collectionCheck(seed,pr.id).diff,0,'collection check '+pr.code));
const sovVar=JSON.parse(JSON.stringify(seed)); sovVar.projects[0].variations=1000000;
approx(m.scheduleOfValues(sovVar,'p1').variance,-1000000,'sov variance after variation');
assert(m.validateEntity(seed,'boq',{...seed.boq[0],id:'new',code:'NEW',storedMaterials:999999999},null).length>0,'stored cap');
assert(m.validateEntity(seed,'boq',{...seed.boq[0],id:'new',code:'NEW2',storedMaterials:-1},null).length>0,'stored negative');
approx(back.boq.reduce((a,b)=>a+(b.storedMaterials||0),0), t.storedMaterials,'csv stored roundtrip');
approx(rf.totals.storedMaterials, t.storedMaterials,'sample csv stored');
const impSov=m.importSheets([[['المشروع','كود البند','وصف البند','الوحدة','الكمية','سعر العقد','تكلفة الوحدة','نسبة الانجاز','مواد مخزنة بالموقع'],['PRJ-01','SOV-1','بند جدول قيم','مقطوعية','1','100000','80000','25','10000']]],[],seed);
assert.strictEqual(impSov.boq.length,1,'sov arabic import');
approx(impSov.boq[0].storedMaterials,10000,'sov stored import');

// --- v4 subcontract register ---
assert.strictEqual(seed.version,4);
assert.strictEqual(seed.subcontracts.length,6);
assert.strictEqual(seed.forecasts.length,30);
approx(t.subContract,14000000,'sub contract total');
approx(t.subApproved,10870000,'sub approved = subcontract cost actual');
approx(t.subClaimed,11330000,'sub claimed');
approx(t.subClaimGap,460000,'sub claim gap');
approx(t.subRetentionTotal,727000,'sub retention total');
approx(t.subRetentionHeld,627000,'sub retention held');
approx(t.subAdvancePaid,1400000,'sub advance paid');
approx(t.subAdvanceRecovered,1112000,'sub advance recovered');
approx(t.subBackTotal,127000,'sub backcharges');
approx(t.subPaid,8440000,'sub paid');
approx(t.subNetCumulative,8904000,'sub net cumulative');
approx(t.subDueNow,464000,'sub due now');
approx(t.subRemaining,3130000,'sub remaining');
approx(t.subCheckDiff,0,'sub zero check');
assert.strictEqual(r.checks.length,13,'13 zero checks v4');
const s2=m.subMath(seed.subcontracts[1]);
approx(s2.retentionRaw,137500,'retention before cap');
approx(s2.retentionTotal,100000,'retention cap binds');
approx(s2.dueNow,145000,'cap contract due now');
const s3=m.subMath(seed.subcontracts[2]);
approx(s3.retentionTotal,172000,'no cap retention');
approx(s3.claimGap,180000,'claim gap s3');
seed.subcontracts.forEach(x=>approx(m.subMath(x).checkDiff,0,'sub check '+x.code));
const overSub={...seed.subcontracts[0],id:'sx',code:'SUB-X',approvedCumulative:9999999,claimedCumulative:12000000};
assert(m.subFlags(overSub,today).some(f=>f.includes('فوق قيمة العقد')),'approved over contract flag');
assert(m.subFlags(seed.subcontracts[0],today).some(f=>f.includes('فجوة مطالبة')),'claim gap flag');
assert(m.subFlags(seed.subcontracts[0],today).some(f=>f.includes('إفراج محتجز قريب')),'release soon flag');
assert(m.subFlags(seed.subcontracts[2],today).some(f=>f.includes('مستحق منذ')),'release overdue flag');
assert(m.subFlags(seed.subcontracts[5],today).some(f=>f.includes('مقدم لم يسترد')),'advance lag flag');
assert(m.validateEntity(seed,'subcontracts',{...seed.subcontracts[0],id:'new'},null).length>0,'duplicate sub code');
assert(m.validateEntity(seed,'subcontracts',{...seed.subcontracts[0],id:'new',code:'SUB-99',retentionReleased:99999999},null).length>0,'released over retention');
assert(m.validateEntity(seed,'subcontracts',{...seed.subcontracts[0],id:'new',code:'SUB-98',advanceRecovered:99999999},null).length>0,'recovered over advance');
assert(m.validateEntity(seed,'subcontracts',{...seed.subcontracts[0],id:'new',code:'SUB-97',backcharges:[{description:'',amount:-5,type:'مجهول'}]},null).length>=3,'backcharge validation');
const bc=m.parseBackcharges('خامات | 1000 | خامات\nغرامة | 500 | غرامة');
assert.strictEqual(bc.length,2); approx(bc[0].amount+bc[1].amount,1500,'backcharge parse');
assert.strictEqual(m.parseBackcharges(JSON.stringify(bc))[1].type,'غرامة');
// --- v4 category forecast ---
approx(t.fcBudget,161751000,'forecast budget = BOQ budget');
approx(t.fcEtc,88600000,'forecast etc = project ETC total');
approx(t.fcEac,165420000,'forecast EAC = forecast final');
approx(t.fcVariance,-3669000,'forecast variance signed');
approx(t.fcDiff,0,'forecast declared diff zero on SAMPLE');
const fc=m.categoryForecast(seed,today);
assert.strictEqual(fc.rows.length,30);
fc.summary.forEach(x=>{assert.strictEqual(x.count,5);approx(x.diff,0,'fc summary diff '+x.project.code);
  approx(x.catBudget,x.boqBudget,'fc budget ties BOQ '+x.project.code);});
const fcStale=fc.rows.find(x=>x.project.code==='PRJ-04'&&x.category==='معدات');
assert(fcStale.flags.some(f=>f.includes('قديم')),'stale forecast flag');
const fcP5=fc.rows.filter(x=>x.project.code==='PRJ-05');
assert(fcP5.every(x=>x.flags.some(f=>f.includes('أقل من الالتزام المفتوح'))),'etc below open commitment flags');
assert(fcP5.some(x=>x.flags.some(f=>f.includes('فوق الموازنة'))),'committed above budget flag');
const fcPartial=JSON.parse(JSON.stringify(seed));
fcPartial.forecasts=fcPartial.forecasts.filter(x=>!(x.projectId==='p1'&&x.category==='مواد'));
const fcPart=m.categoryForecast(fcPartial,today);
assert(Math.abs(fcPart.totals.diff)>0,'partial forecast diff declared not hidden');
approx(fcPart.summary[0].diff,-(11900000+9500000),'partial diff amount');
assert(m.validateEntity(seed,'forecasts',{...seed.forecasts[0],id:'new'},null).length>0,'duplicate forecast category');
assert(m.validateEntity(seed,'forecasts',{...seed.forecasts[0],id:'new',category:'مواد',budget:-1},null).length>0,'forecast negative budget');
const fcNoOwner=m.categoryForecast({...seed,forecasts:[{...seed.forecasts[0],owner:'',reason:'',updated:''}]},today);
assert(fcNoOwner.rows[0].flags.length>=2,'missing owner/reason/date flags');
// --- v4 migration + backup + import ---
const v3state=JSON.parse(JSON.stringify(seed));
delete v3state.subcontracts; delete v3state.forecasts; v3state.version=3;
const mig4=m.normalizeState(v3state);
assert.strictEqual(mig4.version,4);
assert.strictEqual(mig4.subcontracts.length,0);
assert.strictEqual(mig4.forecasts.length,0);
approx(m.computeAll(mig4,'boq',today).totals.billed,t.billed,'v3 migration preserves totals');
approx(m.computeAll(mig4,'boq',today).totals.fcDiff,0,'no forecast records diff zero');
const bk4=m.makeBackup(seed);
assert.strictEqual(bk4.version,4);
const restored4=m.validateBackup(JSON.parse(JSON.stringify(bk4)));
assert.strictEqual(restored4.ok,true,'backup v4 ok');
assert.strictEqual(restored4.state.subcontracts.length,6);
assert.strictEqual(restored4.state.forecasts.length,30);
const bk3=m.validateBackup({app:'construction-job-costing',version:3,mode:'sample',
  projects:seed.projects,boq:seed.boq,certs:seed.certs,costs:seed.costs,lockedMonths:[]});
assert.strictEqual(bk3.ok,true,'backup v3 accepted');
assert.strictEqual(bk3.state.subcontracts.length,0);
const impSub=m.importSheets([
 [['المشروع','كود عقد الباطن','مقاول باطن','نطاق الأعمال','الحالة','قيمة عقد الباطن','أعمال معتمدة تراكمية','مطالبة المقاول','نسبة المحتجز','سقف المحتجز','محتجز مفرج عنه','تاريخ إفراج المحتجز','مقدم مدفوع','مسترد المقدم','خصومات على الحساب','المدفوع'],
  ['PRJ-01','SUB-IMP','مقاول استيراد','نطاق','جارٍ','1000000','600000','700000','10','50000','0','2027-01-31','100000','60000','خامات | 5000 | خامات','400000'],
  ['PRJ-01','SUB-BAD','مقاول خطأ','نطاق','جارٍ','100','50','50','10','','999999','','0','0','','0']],
 [['المشروع','فئة التكلفة','موازنة الفئة','تكلفة الإتمام','مالك التوقع','سبب التغيير','تاريخ التحديث'],
  ['PRJ-02','مواد','5000000','2000000','محاسب','سبب','2026-12-20']]
],[],seed);
assert.strictEqual(impSub.subcontracts.length,1,'arabic subcontract import');
approx(m.subMath(impSub.subcontracts[0]).retentionTotal,50000,'imported cap retention');
approx(m.subMath(impSub.subcontracts[0]).backTotal,5000,'imported backcharges');
assert(impSub.errors.some(e=>e.includes('صف 3')),'subcontract numbered import error');
assert.strictEqual(impSub.forecasts.length,1,'arabic forecast import');
approx(impSub.forecasts[0].budget,5000000,'forecast import budget');
const impEn=m.importSheets([[['record_type','id','project_id','code','subcontractor','scope','status','contract_value','approved_cumulative','claimed_cumulative','retention_pct','advance_paid','advance_recovered','paid'],
 ['subcontract','sx1','p1','SUB-EN','Sub EN','Scope','جارٍ','500000','200000','200000','5','50000','20000','150000']]],[],seed);
assert.strictEqual(impEn.subcontracts.length,1,'english subcontract import');
// csv + excel roundtrip v4
assert.strictEqual(back.subcontracts.length,6,'csv sub roundtrip');
assert.strictEqual(back.forecasts.length,30,'csv forecast roundtrip');
approx(m.computeAll(back,'boq',today).totals.subDueNow,t.subDueNow,'csv sub due preserved');
approx(m.computeAll(fromFile,'boq','2026-12-30').totals.subDueNow,464000,'sample csv sub due');
approx(m.computeAll(fromFile,'boq','2026-12-30').totals.fcEac,165420000,'sample csv fc eac');
assert(xml.includes('عقود الباطن')&&xml.includes('توقع الفئات'),'excel v4 sheets');
console.log('NODE-OK');
"""


def main():
    html = (ROOT / "index.html").read_text(encoding="utf-8")
    readme = (ROOT / "README.md").read_text(encoding="utf-8")

    print("== JS logic (Node) ==")
    node = shutil.which("node")
    check("node available", bool(node))
    m = re.search(r"<script>(.*?)</script>", html, re.S)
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
        ("tables internal scroll", ".tablewrap{overflow:auto;max-height:72vh"),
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
        ("v4 version note", "الإصدار v4 بتاريخ 30/12/2026"),
        ("subcontract section", "tblSubcontracts"),
        ("forecast section", "tblForecast"),
        ("dark theme toggle", "btnTheme"),
        ("dark theme css", 'html[data-theme="dark"]'),
        ("sticky table headers", "th{position:sticky"),
        ("focus visible", ":focus-visible{outline:3px"),
        ("tabular numbers", "font-variant-numeric:tabular-nums"),
        ("sov section", "tblSov"),
        ("collect check section", "tblCollectCheck"),
        ("empty start", "if(!state)state=emptyState()"),
        ("wipe type confirm", "typed.trim()!=='مسح'"),
        ("guide panel", "guidePanel"),
        ("month lock", "btnLock"),
        ("cert status filter", "fCertStatus"),
        ("advance schedule section", "tblAdvance"),
        ("retention aging section", "tblRetentionAging"),
        ("committed section", "tblCommitted"),
        ("import preview", "showImportPreview"),
        ("backup restore", "validateBackup"),
        ("print reports", "data-report"),
        ("earned method selector", "methodSel"),
        ("SAMPLE labelled", "البيانات التجريبية (SAMPLE) اختيارية ومعلنة"),
        ("no external resources", None),
    ]:
        if needle is None:
            ext = re.findall(r'(?:src|href)\s*=\s*"https?://', html)
            check(name, len(ext) == 0, str(ext))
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
        expect = ["Home", "مشاريع-عقود", "مقايسة-BOQ", "مستخلصات",
                  "تكاليف-التزامات", "لوحة-مؤشرات", "ذمم-واحتفاظ", "جدول-استرداد-الدفعة-المقدمة",
                  "جدول-القيم-وفحص", "Subcontracts", "Category-Forecast", "Guide"]
        check("12 sheets Home first Guide last", wb.sheetnames == expect, str(wb.sheetnames))
        check("arabic sheets RTL, english sheets LTR",
              all(wb[n].sheet_view.rightToLeft for n in expect[1:9] + ["Guide"])
              and not wb["Home"].sheet_view.rightToLeft
              and not wb["Subcontracts"].sheet_view.rightToLeft
              and not wb["Category-Forecast"].sheet_view.rightToLeft)
        check("home links to sheets",
              wb["Home"]["C5"].hyperlink is not None
              and "مشاريع-عقود" in str(wb["Home"]["C5"].hyperlink.location or wb["Home"]["C5"].hyperlink.target or ""))
        check("back to home links",
              all(wb[n]["A3"].value == "← Home" for n in
                  ["مشاريع-عقود", "Subcontracts", "Category-Forecast", "Guide"]))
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
        check(f"live formulas ({formulas})", formulas > 1200)
        check(f"yellow inputs ({yellow}) / blue formulas ({blue})", yellow > 500 and blue > 1200)
        dash = wb["لوحة-مؤشرات"]
        check("dashboard charts", len(dash._charts) >= 2)
        check("method input cell", dash["B3"].value == "حسب نسبة إنجاز بنود المقايسة (BOQ)")
        check("validations present",
              sum(len(ws.data_validations.dataValidation) for ws in wb.worksheets) >= 4)
        for name in expect[1:-1]:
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
            for row in range(6, 19):
                got = d.cell(row=row, column=4).value
                check(f"LO zero check row {row}", got is not None and abs(got) < 0.005, f"got {got}")
            ar = wb2["ذمم-واحتفاظ"]
            aging_diff = ar["E23"].value
            check("LO aging check zero",
                  aging_diff is not None and abs(aging_diff) < 0.005, f"got {aging_diff}")
            errs = [(ws.title, c.coordinate, c.value) for ws in wb2.worksheets
                    for row in ws.iter_rows() for c in row
                    if isinstance(c.value, str) and c.value.startswith("#")]
            sovws = wb2["جدول-القيم-وفحص"]
            check("LO sov diff zero", sovws["N21"].value is not None and abs(sovws["N21"].value) < 0.005, f"got {sovws['N21'].value}")
            check("LO sov variance zero", sovws["E21"].value is not None and abs(sovws["E21"].value) < 0.005, f"got {sovws['E21'].value}")
            check("LO stored total", sovws["G21"].value is not None and abs(sovws["G21"].value - 1730000) < 0.01, f"got {sovws['G21'].value}")
            sub = wb2["Subcontracts"]
            check("LO subcontract due now total", abs(sub["Y21"].value - 464000) < 0.01, f"got {sub['Y21'].value}")
            check("LO subcontract held total", abs(sub["N21"].value - 627000) < 0.01, f"got {sub['N21'].value}")
            check("LO subcontract claim gap total", abs(sub["I21"].value - 460000) < 0.01, f"got {sub['I21'].value}")
            check("LO subcontract zero check", abs(sub["AA21"].value) < 0.005, f"got {sub['AA21'].value}")
            check("LO subcontract cap row", abs(sub["L6"].value - 100000) < 0.01, f"got {sub['L6'].value}")
            fcs = wb2["Category-Forecast"]
            check("LO forecast EAC total", abs(fcs["H45"].value - 165420000) < 0.01, f"got {fcs['H45'].value}")
            check("LO forecast variance total", abs(fcs["I45"].value + 3669000) < 0.01, f"got {fcs['I45'].value}")
            check("LO forecast declared diff zero", abs(fcs["D64"].value) < 0.005, f"got {fcs['D64'].value}")
            check("LO forecast budget total", abs(fcs["C45"].value - 161751000) < 0.01, f"got {fcs['C45'].value}")
            home = wb2["Home"]
            check("LO home subcontract due", abs(home["B22"].value - 464000) < 0.01, f"got {home['B22'].value}")
            check("LO no formula errors", not errs, str(errs[:5]))

    print("== Forbidden-claims scan ==")
    forbidden = re.compile(r"\b(POS|Odoo|SAP|QuickBooks|Xero|Power\s?BI)\b", re.I)
    for fname in ["index.html", "README.md", "build_workbook.py", "preview.svg", "sample-data.csv"]:
        text = (ROOT / fname).read_text(encoding="utf-8")
        hits = forbidden.findall(text)
        check(f"no forbidden claims in {fname}", not hits, str(hits))
    check("no legal-advice offering",
          "لا يقدّم استشارة قانونية" in html or "لا يقدم استشارة قانونية" in readme)

    # --- dates + Excel/CSV import-export round trip (DD/MM/YYYY) ---
    if node:
        import json as _json
        _core = re.search(r'<script>(.*?)</script>', html, re.S).group(1).split('/* ===== Browser app ===== */')[0]
        _js = _core + '\nfunction unesc(s){return s.replace(/&lt;/g,\'<\').replace(/&gt;/g,\'>\').replace(/&quot;/g,\'"\').replace(/&amp;/g,\'&\');}\nfunction serialOf(iso){return Math.round((new Date(iso+\'T00:00:00Z\')-Date.UTC(1899,11,30))/86400000);}\nfunction parseML(xml){const sheets=[];const wsRe=/<Worksheet ss:Name="([^"]*)">([\\s\\S]*?)<\\/Worksheet>/g;let m;\n  while((m=wsRe.exec(xml))){const rows=[];const rowRe=/<Row[^>]*>([\\s\\S]*?)<\\/Row>/g;let r;\n    while((r=rowRe.exec(m[2]))){const cells=[];const cellRe=/<Cell([^>]*)>(?:<Data ss:Type="([^"]*)">([\\s\\S]*?)<\\/Data>)?<\\/Cell>/g;let c;\n      while((c=cellRe.exec(r[1]))){const im=/ss:Index="(\\d+)"/.exec(c[1]);\n        if(im){while(cells.length<+im[1]-1)cells.push(\'\');}\n        let v=c[3]==null?\'\':unesc(c[3]);\n        if(c[2]===\'DateTime\')v=serialOf(v.slice(0,10));else if(c[2]===\'Number\')v=Number(v);\n        cells.push(v);}\n      rows.push(cells);}\n    sheets.push({name:unesc(m[1]),rows});}\n  return sheets;}\n\nconst out={};\nout.fmt=[fmtDate(\'2026-12-29\'),fmtMonth(\'2026-12\')];\nout.parse=[parseDateLoose(\'29/12/2026\'),parseDateLoose(\'2026-12-29\'),\n  parseDateLoose(serialOf(\'2026-12-29\')),parseDateLoose(\'31/02/2026\')||\'rejected\',\n  parseDateLoose(\'٢٩/١٢/٢٠٢٦\')];\nconst st=seedData(new Date(\'2026-12-26T00:00:00Z\'));\nconst pick=t=>[t.contract,t.earned,t.billed,t.receivable,t.retentionHeld,\n  t.advanceBalance,t.committed,t.actual,t.forecastMargin];\nout.before=pick(computeAll(st,\'boq\',\'2026-12-26\').totals);\nconst rt=parseCSV(toCSV(st));\nout.csvAfter=pick(computeAll(rt.state||rt,\'boq\',\'2026-12-26\').totals);\nconst xml=buildExcelXml(st,\'boq\',\'2026-12-26\');\nout.xmlMeta=[(xml.match(/ss:Type="DateTime"/g)||[]).length>50,\n  (xml.match(/ss:Type="Number"/g)||[]).length>100,xml.includes(\'dd/mm/yyyy\'),\n  xml.includes(\'بيانات للاستيراد\')];\nconst imp=importSheets(parseML(xml).map(s=>s.rows),[]);\nout.excelAfter=pick(computeAll(imp.state||imp,\'boq\',\'2026-12-26\').totals);\nout.excelErrors=imp.errors.length;\nconst ar=importSheets([[[\'نوع البيانات\',\'الكود\',\'اسم المشروع\',\'العميل\',\'الحالة\',\'قيمة العقد\',\'تاريخ البدء\',\'تاريخ الانتهاء المتوقع\',\'نسبة الاحتفاظ\',\'الدفعة المقدمة المستلمة\',\'التكلفة المتبقية المتوقعة لإتمام العمل\'],\n  [\'مشروع\',\'PRJ-1\',\'مشروع أ\',\'عميل أ\',\'جارٍ\',\'1,000,000\',\'01/01/2026\',\'31/12/2027\',\'5\',\'100000\',\'600000\']]],[]);\nconst en=importSheets([[[\'record_type\',\'code\',\'name\',\'client\',\'status\',\'contract_value\',\'start_date\',\'end_date\',\'retention_pct\',\'advance_received\',\'forecast_etc\'],\n  [\'project\',\'PRJ-2\',\'Project B\',\'Client B\',\'جارٍ\',2000000,\'2026-01-01\',\'31/12/2027\',5,200000,1200000]]],[]);\nout.headers=[ar.projects.length,ar.projects[0].start,en.projects.length,en.projects[0].end];\nconst bad=importSheets([[[\'نوع البيانات\',\'الكود\',\'اسم المشروع\',\'العميل\',\'الحالة\',\'قيمة العقد\',\'تاريخ البدء\'],\n  [\'مشروع\',\'PRJ-3\',\'مشروع ج\',\'عميل ج\',\'جارٍ\',\'xyz\',\'31/02/2026\']]],[]);\nout.badError=bad.errors.join(\' \');\nconsole.log(JSON.stringify(out));\n'
        with tempfile.TemporaryDirectory() as _td:
            _p = Path(_td) / 'roundtrip.js'; _p.write_text(_js, encoding='utf-8')
            _r = subprocess.run([node, str(_p)], capture_output=True, text=True)
        _o = _json.loads(_r.stdout) if _r.returncode == 0 else {}
        check('dates display DD/MM/YYYY and MM/YYYY', _o.get('fmt') == ['29/12/2026', '12/2026'], str(_o.get('fmt')))
        check('date import accepts DD/MM/YYYY, ISO, Excel serial, Arabic digits; rejects 31/02',
              _o.get('parse') == ['2026-12-29'] * 3 + ['rejected', '2026-12-29'], str(_o.get('parse')))
        check('Excel export has real DateTime cells, numeric cells, dd/mm/yyyy format',
              _o.get('xmlMeta') == [True, True, True, True], str(_o.get('xmlMeta')))
        check('Arabic and English import headers both accepted',
              len(_o.get('headers') or []) == 4 and _o['headers'][0] == 1 and _o['headers'][2] == 1, str(_o.get('headers')))
        check('bad date gives clear Arabic error with example',
              'تاريخ غير مفهوم' in (_o.get('badError') or '') and '29/12/2026' in (_o.get('badError') or ''), str(_o.get('badError')))
        check('CSV export re-imports with totals preserved', _o.get('csvAfter') == _o.get('before'), str(_o))
        check('Excel export re-imports with totals preserved and no errors',
              _o.get('excelAfter') == _o.get('before') and _o.get('excelErrors') == 0, str(_o))
    check('no shadda in app, README, workbook builder, preview',
          '\u0651' not in (html + readme + (ROOT / 'build_workbook.py').read_text(encoding='utf-8')
                            + (ROOT / 'preview.svg').read_text(encoding='utf-8')))
    print(f"\nALL {len(PASS)} CHECKS PASSED")




if __name__ == "__main__":
    main()
