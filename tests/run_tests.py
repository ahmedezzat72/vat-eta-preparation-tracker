#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Tests for VAT/ETA Preparation Tracker (SAMPLE): JS pure logic via node
extraction, CSV consistency, workbook structure/formulas via openpyxl, and
LibreOffice headless recalc (zero checks, no formula errors) when available.
Prints PASS/FAIL counts; exits non-zero on any failure.
"""
import csv
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PASS = 0
FAIL = 0
FAILURES = []


def check(name, cond, detail=""):
    global PASS, FAIL
    if cond:
        PASS += 1
        print(f"PASS  {name}")
    else:
        FAIL += 1
        FAILURES.append(name)
        print(f"FAIL  {name}  {detail}")


def approx(a, b, tol=0.005):
    return a is not None and abs(float(a) - float(b)) <= tol


EXPECTED = {
    "salesNet": 1012600.50, "outputVat": 140789.07, "salesGross": 1153389.57,
    "purchasesNet": 318650.75, "inputVatAll": 40411.11,
    "inputVatDeductible": 38423.11, "inputVatNonDeductible": 1988.00,
    "netPosition": 98165.96, "outputAdjustment": -2800.0,
    "inputAdjustment": 1400.0, "adjustedOutput": 137989.07, "adjustedInput": 39823.11, "acceptedVat": 116471.00,
    "whtTotal": 9350.00, "whtByUs": 4050.00, "whtFromUs": 5300.00,
    "whtGoods": 6215.00, "whtServices": 3135.00,
    "readiness": 33.33, "acceptanceRate": 50.0,
}

# --------------------------------------------------------------- files exist
for rel in ["index.html", "README.md", "preview.svg", "sample-data.csv",
            "build_workbook.py", "vat-eta-preparation-tracker.xlsx"]:
    check(f"exists {rel}", os.path.isfile(os.path.join(ROOT, rel)))

html = open(os.path.join(ROOT, "index.html"), encoding="utf-8").read()
readme = open(os.path.join(ROOT, "README.md"), encoding="utf-8").read()
svg = open(os.path.join(ROOT, "preview.svg"), encoding="utf-8").read()

check("html: Arabic RTL", 'lang="ar" dir="rtl"' in html)
check("html: zero external deps (no http src/href, no CDN)",
      len(re.findall(r'(src|href)\s*=\s*"https?://', html)) == 0
      and "cdn" not in html.lower() and "exceljs" not in html.lower())
check("html: SAMPLE marked", html.count("SAMPLE") >= 15)
check("html: preparation-only disclaimer",
      "تجهيز بيانات فقط" in html and "لا تقدم إقرارات ضريبية" in html
      and "المكتب الخارجي" in html and "افتراضات قابلة للتعديل" in html)
check("html: no forbidden claims",
      not re.search(r"Odoo|SAP|QuickBooks|Xero|Power BI|IFRS|\bPOS\b", html))
check("html: no tax-filing/advice claim",
      "نقدّم الإقرار" not in html and "استشارة ضريبية متخصصة" not in html)
check("html: localStorage + CSV + print + handoff hooks",
      all(k in html for k in ["localStorage", "btn-export-data", "file-import",
                              "btn-print-handoff", "@media print", "btn-copy-handoff",
                              "btn-restore", "btn-clear"]))
check("html v4: empty start, SAMPLE opt-in, wipe type مسح, guide",
      all(k in html for k in ["v4.1 للاستخدام الحقيقي — 31/12/2026", "emptyState", "sampleState",
                              "إعادة تهيئة / مسح كل البيانات", "اكتب كلمة مسح بالضبط",
                              "دليل الاستخدام", "استخدام بيانات SAMPLE التجريبية الاختيارية"]))
check("html v2: import preview/errors, Excel local, JSON, month lock",
      all(k in html for k in ["importPreview", "أخطاء مرقمة برقم الصف", "buildSpreadsheetML",
                              "btn-export-excel", "makeBackup", "restoreBackup",
                              "lockedMonths", "قفل شهر الفترة", "فك القفل الموثق"]))
check("html v2: lifecycle, missing docs, withholding separate, deadline guidance",
      all(k in html for k in ["إشعار دائن", "ملغاة", "سبب الرفض", "الخطوة التالية",
                              "موعد داخلي", "ليس موعدا ضريبيا رسميا",
                              "منفصلة تماما عن رقم القيمة المضافة"]))
check("html: responsive standard",
      all(k in html for k in ["viewport-fit=cover", "safe-area-inset", "overflow-x:hidden",
                              "min-height:44px", "font-size:16px", ".table-scroll"]))
check("readme: live demo + v4 real-use note",
      "https://ahmedezzat72.github.io/vat-eta-preparation-tracker/" in readme
      and "الإصدار v4.1 للاستخدام الحقيقي — 31/12/2026" in readme and "مسح" in readme)
check("html v4: apportionment wht-cross credit-chain escalation waterfall",
      all(k in html for k in ["inputApportionment", "withholdingCrossCheck", "creditChain",
                              "etaEscalation", "waterfall", "مذكرة توزيع ضريبة المدخلات",
                              "قائمة التجهيز الربعية", "سلسلة الإشعارات الدائنة",
                              "مهلة داخلية", "ليست مهلة رسمية", "شلال الرقم الجاهز"]))
check("html v3: adjustments gate gl rates trend sequence dark",
      all(k in html for k in ["تسويات الفترة الموثقة", "فحص الجاهزية قبل التسليم", "readinessGate",
                              "glReconciliation", "rateBreakdown", "monthlyTrend",
                              "sequenceGaps", "checklistTemplate", "btn-theme",
                              'data-theme="dark"', "تصنيف سبب الرفض", "حالة كود الصنف",
                              "سبب عدم حساب ضريبة المدخلات"]))
check("html: no shadda", "\u0651" not in html and "\u0651" not in readme)
check("readme: portfolio + github links",
      "https://ahmedezzat72.github.io/" in readme
      and "https://github.com/ahmedezzat72" in readme)
check("readme: illustration-not-screenshot note",
      "رسم توضيحي" in readme and "ليست لقطة شاشة" in readme)
check("readme: disclaimer Arabic + English",
      "تجهيز بيانات فقط" in readme and "does not file tax returns" in readme)
check("readme: no forbidden claims",
      not re.search(r"Odoo|SAP|QuickBooks|Xero|Power BI|IFRS|\bPOS\b", readme))
check("preview.svg: SAMPLE watermark + illustration label",
      "SAMPLE" in svg and "رسم توضيحي" in svg)

# ------------------------------------------------------------- CSV consistency
with open(os.path.join(ROOT, "sample-data.csv"), encoding="utf-8-sig") as fh:
    rows = list(csv.DictReader(fh))
check("csv: 38 SAMPLE rows", len(rows) == 38, f"got {len(rows)}")
check("csv: Arabic headers + DD/MM/YYYY dates",
      list(rows[0].keys())[0] == "نوع المستند"
      and all(re.fullmatch(r"\d\d/\d\d/\d\d\d\d", r["التاريخ"]) for r in rows))
check("csv: all parties/items marked SAMPLE or internal owner",
      all("SAMPLE" in r["الطرف أو البند"] or r["نوع المستند"] in
          ("مستند ناقص", "بند تسليم للمكتب") for r in rows))


def vat(r):
    return round(float(r["الصافي أو الأساس"]) * float(r["النسبة %"]) / 100, 2)


sales = [r for r in rows if r["نوع المستند"] == "فاتورة مبيعات"]
purs = [r for r in rows if r["نوع المستند"] == "فاتورة مشتريات"]
whts = [r for r in rows if r["نوع المستند"] == "إيصال خصم"]
check("csv: counts 10/8/6", (len(sales), len(purs), len(whts)) == (10, 8, 6))
check("csv: output VAT matches expected",
      approx(sum(vat(r) for r in sales), EXPECTED["outputVat"]))
check("csv: deductible input VAT matches expected",
      approx(sum(vat(r) for r in purs
                 if r["تفاصيل إضافية"] == "نعم"),
             EXPECTED["inputVatDeductible"]))
check("csv: withholding total matches expected",
      approx(sum(vat(r) for r in whts), EXPECTED["whtTotal"]))
check("csv: all six e-invoice statuses present",
      {r["الحالة"] for r in sales} ==
      {"مسودة", "جاهزة للرفع", "مرفوعة", "مقبولة", "مرفوضة", "تحتاج إلى إصلاح"})

# ------------------------------------------------------------- JS pure logic
node = shutil.which("node")
check("node available", node is not None)
if node:
    script = r"""
const fs = require('fs');
const html = fs.readFileSync(process.argv[1], 'utf8');
const js = html.match(/<script>([\s\S]*?)<\/script>/)[1];
new Function(js); // syntax check of the whole inline script
const pure = js.slice(js.indexOf('/*PURE-BEGIN*/'), js.indexOf('/*PURE-END*/'));
const seedJs = js.slice(js.indexOf('var SEED'), js.indexOf('/* ===== App state'));
const csvText = fs.readFileSync(process.argv[2], 'utf8');
eval(pure + '\n' + seedJs + `
const s = summarize(SEED);
const z = zeroChecks(SEED);
const rt = summarize(parseCSV(stateToCSV(SEED)));
const fromCsv = summarize(parseCSV(csvText));
const fAcc = summarize(filterState(SEED, '', '', 'accepted'));
const fSearch = summarize(filterState(SEED, 'النور', '', ''));
const empty = summarize({sales:[],purchases:[],withholding:[],checks:[]});
const refund = summarize({sales:[{net:1000,rate:14,status:'accepted'}],
  purchases:[{net:5000,rate:14,extra:'yes'}],withholding:[],checks:[]});
const emptySt = emptyState('2026-03-15');
const sampleSt = sampleState(SEED);
const migrated = migrateState(JSON.parse(JSON.stringify(SEED)), SEED);
const credit = summarize({sales:[{net:1000,rate:14,status:'accepted'},{net:200,rate:14,status:'credit'},{net:500,rate:14,status:'cancelled'}],purchases:[],withholding:[],checks:[]});
const impRows=[['entity','date','ref','party','tax_id','net_or_base','rate','status','extra','notes'],
 ['sale','2026-02-01','INV-2001','عميل اختبار','111',10000,14,'accepted','ETA-1',''],
 ['sale','2026-02-01','INV-2001','عميل اختبار','111',10000,14,'accepted','ETA-1','dup'],
 ['purchase','bad','PUR-9','مورد','222','x',14,'received','yes',''],
 ['withholding','2026-02-03','WHT-9','مورد','222',20000,1,'pending','goods:by-us','']];
const imp = importPreview(sampleSt, impRows, 'auto');
const impAr = importPreview(emptySt, [['النوع','التاريخ','رقم الفاتورة','العميل','الصافي','النسبة','الحالة','مرجع الرفع'],
 ['مبيعات','01/02/2026','INV-AR','عميل عربي','١٠٠٠٠','١٤','مقبولة','ETA-AR']], 'auto');
const lockedImp = importPreview(Object.assign({}, sampleSt, {lockedMonths:['2026-02']}), impRows, 'auto');
const backupRt = restoreBackup(makeBackup(sampleSt), SEED);
let backupBad=''; try{ restoreBackup({app:'other',state:sampleSt}, SEED); }catch(e){ backupBad=e.message; }
const dl = deadlineInfo({deadline:'2026-02-06',reminderDays:5}, '2026-02-04');
const dlLate = deadlineInfo({deadline:'2026-02-06',reminderDays:5}, '2026-02-09');
const sheets = exportSheets(sampleSt);
const xml = buildSpreadsheetML(sampleSt);
const valErr = validateRow('sale',{date:'2026-02-01',ref:'X',party:'Y',net:-5,rate:140,status:'rejected'},sampleSt,null);
const gateSample = readinessGate(sampleSt,'2026-02-01');
const gateReady = readinessGate({period:{glOutput:1400,glInput:0,glSales:10000,varianceNote:''},sales:[{date:'2026-01-01',ref:'INV-1',party:'A',net:10000,rate:14,status:'accepted',extra:'ETA-1'}],purchases:[],withholding:[],checks:[{date:'2026-02-01',ref:'handoff',party:'pack',status:'done',extra:'acc'}],adjustments:[]},'2026-01-15');
const gl = glReconciliation(sampleSt);
const rates = rateBreakdown(sampleSt);
const trend = monthlyTrend(sampleSt);
const gaps = sequenceGaps([{ref:'INV-1'},{ref:'INV-2'},{ref:'INV-4'}]);
const tmpl = checklistTemplate(sampleSt.checks,'2026-02-06');
const v2backup = restoreBackup({app:'vat-eta-preparation-tracker',version:2,state:{version:2,mode:'real',period:{company:'x',month:'2026-01'},sales:[],purchases:[],withholding:[],checks:[]}},SEED);
const xlRows = rowsFromSpreadsheetML(xml);
const xlPrev = importPreview(emptySt, xlRows, 'auto');
const xlState = emptyState('2026-01-31');
xlPrev.accepted.forEach(function(x){ xlState[x.entity==='sale'?'sales':x.entity==='purchase'?'purchases':x.entity==='withholding'?'withholding':x.entity==='check'?'checks':'adjustments'].push(x.row); });
const xlSum = summarize(xlState);
const dateFmts = [fmtDate('2026-01-03'), fmtMonth('2026-01'),
  excelDateToISO('03/01/2026'), excelDateToISO('2026-01-03'),
  excelDateToISO('46025'), excelDateToISO('٠٣/٠١/٢٠٢٦')];
const xmlTypes = [xml.includes('ss:Type="DateTime"'), xml.includes('dd/mm/yyyy'),
  xml.includes('ss:Type="Number"'), xml.includes('بيانات للاستيراد')];
const appSample = inputApportionment(sampleSt);
const whtCross = withholdingCrossCheck(sampleSt,'2026-02-01');
const escSample = etaEscalation(sampleSt,'2026-02-01');
const wfSample = waterfall(sampleSt);
const syn = {period:{slaDays:3,taxableSupplies:800,exemptSupplies:200},sales:[{date:'2026-01-01',ref:'INV-1',party:'A',net:1000,rate:14,status:'accepted',extra:'E1'},{date:'2026-01-10',ref:'CN-1',party:'A',net:1200,rate:10,status:'credit',linkedRef:'INV-1'},{date:'2026-01-11',ref:'CN-2',party:'B',net:100,rate:14,status:'credit'}],purchases:[{date:'2026-01-02',ref:'P1',party:'S',net:500,rate:14,status:'received',extra:'yes',attribution:'residual'}],withholding:[{date:'2026-04-05',ref:'W1',party:'Unknown',net:9999,rate:1,status:'pending',extra:'goods:by-us'}],checks:[],adjustments:[]};
const synApp = inputApportionment(syn), synCc = creditChain(syn,'2026-08-01'), synWht = withholdingCrossCheck(syn,'2026-08-01');
const v3backup = restoreBackup({app:'vat-eta-preparation-tracker',version:3,state:{version:3,mode:'real',period:{company:'x',month:'2026-01'},sales:[],purchases:[],withholding:[],checks:[],adjustments:[]}},SEED);
const impAdj = importPreview(emptySt,[['entity','date','ref','party','net_or_base','status','extra','notes'],['adjustment','2026-02-01','ADJ-9','تسوية اختبار','-500','output','اعتماد','سبب موثق']],'auto');
console.log(JSON.stringify({s, z, rt, fromCsv, fAcc, fSearch, empty, refund, emptySt, sampleMode:sampleSt.mode,
 migratedMode:migrated.mode, credit, impAccepted:imp.accepted.length, impRejected:imp.rejected,
 impArAccepted:impAr.accepted.length, lockedRejected:lockedImp.rejected.length,
 backupMode:backupRt.mode, backupBad, dl, dlLate, sheetNames:sheets.map(x=>x.name),
 xmlHasSheets:xml.includes('مبيعات ودورة الفاتورة')&&xml.includes('خصم وتحصيل منفصل')&&xml.includes('تسويات فترة')&&xml.includes('فحص الجاهزية والمطابقة'), valErr, gateSample, gateReady, gl, rates, trend, gaps, tmplCount:tmpl.length, v2backupVersion:v2backup.version, v2adj:v2backup.adjustments.length, impAdjAccepted:impAdj.accepted.length, appSample, whtCross, escSample, wfSample, synApp, synCc, synWht, v3backupVersion:v3backup.version, xlAccepted:xlPrev.accepted.length, xlRejected:xlPrev.rejected.length, xlSum, dateFmts, xmlTypes}));
`);
"""
    out = subprocess.run([node, "-e", script,
                          os.path.join(ROOT, "index.html"),
                          os.path.join(ROOT, "sample-data.csv")],
                         capture_output=True, text=True, timeout=60)
    check("js: runs without error", out.returncode == 0, out.stderr[:400])
    if out.returncode == 0:
        res = json.loads(out.stdout.strip().splitlines()[-1])
        s = res["s"]
        for key, val in EXPECTED.items():
            check(f"js seed KPI {key}={val}", approx(s[key], val, 0.01),
                  f"got {s[key]}")
        check("js seed counts 10/8/6/12",
              (s["salesCount"], s["purchasesCount"], s["whtCount"], s["checksCount"])
              == (10, 8, 6, 12))
        check("js seed status counts",
              s["statusCounts"] == {"draft": 1, "ready": 1, "uploaded": 1,
                                    "accepted": 5, "rejected": 1, "fix": 1,
                                    "credit": 0, "cancelled": 0})
        check("js seed needsAttention=3, missingDocs=6, whtPending=3",
              s["needsAttention"] == 3 and s["missingDocs"] == 6
              and s["whtPending"] == 3)
        check("js: 17 zero checks all zero",
              len(res["z"]) == 17 and all(abs(c["diff"]) < 0.005 for c in res["z"]),
              json.dumps(res["z"], ensure_ascii=False))
        check("js: dates DD/MM/YYYY + import accepts DD/MM, ISO, serial, arabic digits",
              res["dateFmts"] == ["03/01/2026", "01/2026", "2026-01-03",
                                  "2026-01-03", "2026-01-03", "2026-01-03"],
              str(res["dateFmts"]))
        check("js: Excel export real date/number cells + import sheet",
              all(res["xmlTypes"]), str(res["xmlTypes"]))
        check("js: own Excel export re-imports 38, totals preserved",
              res["xlAccepted"] == 38 and res["xlRejected"] == 0
              and approx(res["xlSum"]["netPosition"], EXPECTED["netPosition"])
              and approx(res["xlSum"]["adjustedOutput"], EXPECTED["adjustedOutput"])
              and approx(res["xlSum"]["adjustedInput"], EXPECTED["adjustedInput"])
              and approx(res["xlSum"]["whtByUs"], EXPECTED["whtByUs"])
              and approx(res["xlSum"]["whtFromUs"], EXPECTED["whtFromUs"]),
              str(res["xlSum"]))
        check("js: CSV round-trip preserves KPIs",
              approx(res["rt"]["netPosition"], EXPECTED["netPosition"])
              and res["rt"]["salesCount"] == 10 and res["rt"]["checksCount"] == 12)
        check("js: sample-data.csv parses to same KPIs",
              approx(res["fromCsv"]["outputVat"], EXPECTED["outputVat"])
              and approx(res["fromCsv"]["whtTotal"], EXPECTED["whtTotal"]))
        check("js: status filter accepted -> 5 sales, VAT=acceptedVat",
              res["fAcc"]["salesCount"] == 5
              and approx(res["fAcc"]["outputVat"], EXPECTED["acceptedVat"]))
        check("js: search filter narrows sales",
              0 < res["fSearch"]["salesCount"] < 10)
        check("js: empty state safe (zeros, no NaN)",
              res["empty"]["netPosition"] == 0 and res["empty"]["readiness"] == 0)
        check("js v2: empty start + sample opt-in + migration preserves sample",
              res["emptySt"]["mode"] == "empty" and res["emptySt"]["sales"] == []
              and res["sampleMode"] == "sample" and res["migratedMode"] == "sample")
        check("js v2: credit note lowers output VAT, cancelled excluded",
              approx(res["credit"]["outputVat"], 112.0)
              and approx(res["credit"]["salesNet"], 800.0)
              and res["credit"]["cancelledCount"] == 1)
        check("js v2: import preview accepts valid, numbered errors for dup/bad",
              res["impAccepted"] == 2 and len(res["impRejected"]) == 2
              and res["impRejected"][0]["row"] == 3)
        check("js v2: Arabic headers/digits import",
              res["impArAccepted"] == 1)
        check("js v2: locked month import rejected",
              res["lockedRejected"] >= 3)
        check("js v2: JSON backup round-trip + foreign backup rejected",
              res["backupMode"] == "sample" and "تطبيق آخر" in res["backupBad"])
        check("js v2: internal deadline guidance, not official tax deadline",
              res["dl"]["daysLeft"] == 2 and "ليس موعدا ضريبيا رسميا" in res["dl"]["label"]
              and res["dlLate"]["daysLeft"] == -3)
        check("js v2: formatted Excel sheets local incl handoff/withholding separate",
              len(res["sheetNames"]) == 11 and "تحليلات v4" in res["sheetNames"] and res["xmlHasSheets"])
        check("js v2: validation catches negative/rate/rejection reason",
              len(res["valErr"]) >= 3)
        check("js v3: gate blocked on SAMPLE with explicit blockers",
              res["gateSample"]["ready"] is False and res["gateSample"]["blockerCount"] >= 10)
        check("js v3: gate ready when clean and GL ties",
              res["gateReady"]["ready"] is True)
        check("js v3: GL reconciliation diffs zero on SAMPLE",
              all(abs(x["diff"]) < 0.005 for x in res["gl"]))
        check("js v3: rate breakdown has 14/13/0 and trend net ties",
              {r["rate"] for r in res["rates"]} == {14, 13, 0}
              and approx(sum(r["netPosition"] for r in res["trend"]), EXPECTED["netPosition"]))
        check("js v3: sequence gap detected",
              res["gaps"] and res["gaps"][0]["missing"] == ["INV-3"])
        check("js v3: checklist template adds only missing, v2 backup migrates, adjustment import",
              res["tmplCount"] >= 1 and res["v2backupVersion"] == 4 and res["v3backupVersion"] == 4
              and res["v2adj"] == 0 and res["impAdjAccepted"] == 1)
        check("js v4: apportionment SAMPLE memo 88.88% recoverable 38022.22 diff -400.89",
              approx(res["appSample"]["ratioPct"], 88.88) and approx(res["appSample"]["recoverable"], 38022.22)
              and approx(res["appSample"]["diff"], -400.89) and approx(res["appSample"]["residualVat"], 3605.11)
              and res["appSample"]["explicitCount"] == 8, str(res["appSample"]))
        check("js v4: withholding cross-check SAMPLE all matched, quarters tie 9350",
              res["whtCross"]["flagged"] == 0 and len(res["whtCross"]["quarters"]) == 6
              and approx(sum(q["withheld"] for q in res["whtCross"]["quarters"]), 9350.0)
              and len(res["whtCross"]["pendingAging"]) == 3)
        check("js v4: escalation SAMPLE 5 escalated oldest INV-1003, waterfall ties net",
              res["escSample"]["escalated"] == 5 and res["escSample"]["queue"][0]["ref"] == "INV-1003"
              and approx(res["wfSample"][-1]["cumulative"], EXPECTED["netPosition"]))
        check("js v4: synthetic apportionment 80% and credit chain flags over/rate/unlinked",
              approx(res["synApp"]["recoverable"], 56.0) and res["synCc"]["flagged"] == 3
              and res["synCc"]["overCount"] == 1 and res["synCc"]["credits"][0]["bucket"] == "أكثر من 180 يوم")
        check("js v4: synthetic withholding unmatched + missing tax id + Q2 list",
              res["synWht"]["unmatched"] == 1 and res["synWht"]["quarters"][0]["quarter"] == "2026-Q2"
              and len(res["synWht"]["rows"][0]["flags"]) == 2)
        check("js: refundable/carried position labelled, negative",
              res["refund"]["netPosition"] < 0
              and "فائض" in res["refund"]["positionLabel"])

# ------------------------------------------------------------- workbook
from openpyxl import load_workbook

xlsx = os.path.join(ROOT, "vat-eta-preparation-tracker.xlsx")
wb = load_workbook(xlsx)
check("xlsx: 12 sheets v4 Home first detail before Summary Guide last", len(wb.sheetnames) == 12
      and wb.sheetnames[0] == "Home" and wb.sheetnames[-1] == "Guide"
      and wb.sheetnames.index("Sales") < wb.sheetnames.index("Summary")
      and "V4-Analysis" in wb.sheetnames,
      str(wb.sheetnames))
check("xlsx: all sheets RTL",
      all(wb[n].sheet_view.rightToLeft for n in wb.sheetnames))
check("xlsx: print A4 fit-to-width on all sheets",
      all(str(wb[n].page_setup.paperSize) == str(wb[n].PAPERSIZE_A4)
          and wb[n].page_setup.fitToWidth == 1 for n in wb.sheetnames))
formulas = []
for n in wb.sheetnames:
    for row in wb[n].iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                formulas.append(c.value)
check("xlsx: live formulas present (>200)", len(formulas) > 200,
      f"got {len(formulas)}")
check("xlsx: no external links",
      not any("[" in f or "http" in f for f in formulas))
check("xlsx: SUMIFS used for deductible/status/direction",
      sum(1 for f in formulas if "SUMIFS" in f) >= 6)
ws = wb["Sales"]
check("xlsx: sales VAT formula live", str(ws["G5"].value).startswith("=IF"))
check("xlsx: sales spare rows have formulas (row 44)",
      str(ws["G44"].value).startswith("=IF"))
check("xlsx: yellow input / blue formula fills",
      ws["E5"].fill.fgColor.rgb.endswith("FFF3B0")
      and ws["G5"].fill.fgColor.rgb.endswith("D6EAF8"))
check("xlsx: data validations present",
      sum(len(wb[n].data_validations.dataValidation) for n in wb.sheetnames) >= 8)
settings_text = " ".join(str(c.value) for row in wb["Guide"].iter_rows()
                         for c in row if c.value)
check("xlsx: disclaimer + editable-assumption note in settings",
      "تجهيز بيانات فقط" in settings_text and "افتراضات قابلة للتعديل" in settings_text)

# ------------------------------------------------- LibreOffice recalculation
soffice = shutil.which("soffice") or shutil.which("libreoffice")
check("libreoffice available", soffice is not None)
if soffice:
    with tempfile.TemporaryDirectory() as tmp:
        out = subprocess.run(
            [soffice, "--headless", "--calc", "--convert-to", "xlsx",
             "--outdir", tmp, xlsx],
            capture_output=True, text=True, timeout=180)
        converted = os.path.join(tmp, os.path.basename(xlsx))
        check("libreoffice: recalc conversion ok",
              out.returncode == 0 and os.path.isfile(converted),
              (out.stdout + out.stderr)[:300])
        if os.path.isfile(converted):
            wb2 = load_workbook(converted, data_only=True)
            errors = []
            for n in wb2.sheetnames:
                for row in wb2[n].iter_rows():
                    for c in row:
                        if isinstance(c.value, str) and c.value.startswith("#"):
                            errors.append(f"{n}!{c.coordinate}={c.value}")
            check("libreoffice: zero formula errors", not errors, "; ".join(errors[:5]))
            summ = wb2["Summary"]
            check("libreoffice: output VAT KPI",
                  approx(summ["B5"].value, EXPECTED["outputVat"]),
                  f"got {summ['B5'].value}")
            check("libreoffice: deductible input VAT KPI",
                  approx(summ["B11"].value, EXPECTED["inputVatDeductible"]),
                  f"got {summ['B11'].value}")
            check("libreoffice: prepared net position KPI",
                  approx(summ["B15"].value, EXPECTED["netPosition"]),
                  f"got {summ['B15'].value}")
            check("libreoffice: position label prepared-for-review",
                  "جاهز لمراجعة المكتب" in str(summ["B16"].value))
            dash = wb2["Dashboard-Checks"]
            diffs = []
            for row in dash.iter_rows(min_col=1, max_col=3):
                label = str(row[0].value or "")
                if "−" in label and isinstance(row[1].value, (int, float)):
                    diffs.append(row[1].value)
            v4 = wb2["V4-Analysis"]
            check("libreoffice v4: apportionment recoverable 38022.22 diff -400.89 zero checks",
                  approx(v4["B12"].value, 38022.22) and approx(v4["B14"].value, -400.89)
                  and abs(v4["B15"].value) < 0.005 and abs(v4["B21"].value) < 0.005
                  and abs(v4["B28"].value) < 0.005,
                  f"B12={v4['B12'].value} B14={v4['B14'].value} B15={v4['B15'].value} B21={v4['B21'].value} B28={v4['B28'].value}")
            check("libreoffice: 9 workbook zero checks all zero",
                  len(diffs) == 9 and all(abs(d) < 0.005 for d in diffs),
                  f"got {diffs}")

print(f"\n{PASS} passed, {FAIL} failed")
if FAILURES:
    print("Failures:", "; ".join(FAILURES))
sys.exit(1 if FAIL else 0)

