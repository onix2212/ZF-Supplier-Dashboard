"""Export recalculated values from the ZF supplier workbook (.xlsx) to data.json for the dashboard.
Usage:  python export.py <workbook.xlsx> <data.json>
Needs:  Python 3 and openpyxl (pip install openpyxl).
Reads cached values only (data_only=True), so open and save the workbook in Excel first so the formulas are calculated.
It never modifies the workbook. If someone deletes or inserts rows at the top of a sheet, the script finds the
header row again (see HEADERS below), so those edits are tolerated. Do not rename sheets or move columns."""
import openpyxl, json, datetime, sys, os

SRC = sys.argv[1] if len(sys.argv) > 1 else "ZF_Supplier_Database.xlsx"
OUT = sys.argv[2] if len(sys.argv) > 2 else "data.json"
wb = openpyxl.load_workbook(SRC, data_only=True, read_only=True)

# Row layout. The code below was written for the original layout (header row 6 on most sheets). HEADERS gives, per sheet,
# the header text and the row where it sat originally; SH[sheet] = how many rows it has moved since (0 = unchanged, -1 = one row deleted above).
HEADERS = {
    "Products": ("Product ID", 6), "Categories": ("L1 code", 6), "Suppliers": ("Supplier ID", 6),
    "Kraljic Classification": ("Supplier ID", 6), "Supply Risk": ("Supplier ID", 6), "KPI Inputs": ("Supplier ID", 6),
    "Supplier Scorecard": ("Supplier ID", 6), "KPI Catalogue": ("#", 6), "Supply Lines": ("Line ID", 6),
    "Deliveries": ("Month", 6), "Quality Incidents": ("Incident ID", 6), "Product Line KPIs": ("Line ID", 6),
    "Market Indices": ("Index ID", 6), "Soft Factors": ("Supplier ID", 6), "Eligibility & Triggers": ("Supplier ID", 6),
    "Category Strategy": ("L2 code", 6), "Spend Analysis": ("L2 code", 6), "Action Plan": ("Action ID", 6),
    "Risk Actions": ("Risk driver", 6), "Settings": ("1 \u00b7 General settings", 5),
    "Process Integration": ("1 \u00b7 Purchasing process steps (brief 11a) with accountable owner (brief 11d)", 5),
    "Executive Summary": ("Objective and approach", 4), "Dashboard": ("Total annual spend", 4),
}
SH = {}
for _n, (_t, _r) in HEADERS.items():
    SH[_n] = 0
    for _i, _row in enumerate(wb[_n].iter_rows(min_row=1, max_row=14, values_only=True), 1):
        if any(isinstance(_x, str) and _x.strip() == _t for _x in _row[:4]):
            SH[_n] = _i - _r
            break


def rows(sheet, first=7, ncol=None, key_col=1):
    out = []
    for r in wb[sheet].iter_rows(min_row=first + SH.get(sheet, 0), values_only=True):
        r = list(r[:ncol]) if ncol else list(r)
        if r[key_col - 1] in (None, ""):
            continue
        out.append(r)
    return out


def v(x, nd=None):
    if isinstance(x, datetime.datetime):
        return x.strftime("%Y-%m-%d")
    if isinstance(x, float):
        if nd is not None:
            return round(x, nd)
        return round(x, 6)
    return x


def clean(r, nd=None):
    return [v(x, nd) for x in r]


D = {}

# ---- Products (A..R)
prods = []
for r in rows("Products", ncol=18):
    if not str(r[0]).startswith("P"):
        continue
    prods.append(dict(id=r[0], country=r[1], name=r[2], family=r[3], area=r[4], rm=r[5], rmcat=r[6],
                      teamKraljic=r[11], units=v(r[12]), spend=v(r[13], 2), costUnit=v(r[14], 2),
                      lines=r[15], stratLines=r[16], ssLines=r[17]))
D["products"] = prods

# ---- Categories (A..O)
cats = {}
for r in rows("Categories", ncol=15, key_col=5):
    if not str(r[4])[:1] in "DI" or "." not in str(r[4]):
        continue
    cats[r[4]] = dict(code=r[4], di=r[0], area=r[1], l1code=r[2], l1=r[3], name=r[5], scope=r[6], unit=r[7],
                      idx=r[8], idxName=r[9], rmShare=v(r[10]), budget=v(r[11], 2), volume=v(r[12], 2),
                      nSup=r[13], priceUnit=r[14])
# Spend Analysis rows 7-41
for r in wb["Spend Analysis"].iter_rows(min_row=7 + SH["Spend Analysis"], max_row=41 + SH["Spend Analysis"], values_only=True):
    c = cats.get(r[2])
    if not c:
        continue
    c.update(spend=v(r[5], 2), variance=v(r[6], 2), varPct=v(r[7]), share=v(r[12]), paretoRank=r[13],
             abc=r[15], swing=v(r[17]), exposure=v(r[19], 2), frozen=v(r[20], 2))
# Category Strategy A..T
for r in rows("Category Strategy", ncol=20):
    c = cats.get(r[0])
    if not c:
        continue
    c.update(spendScore=r[5], costImpact=r[6], qsImpact=r[7], pi=v(r[8], 2), nQual=r[9], availScore=r[10],
             switching=r[11], volScore=r[12], countryRisk=v(r[13], 2), complexity=r[14], sr=v(r[15], 2),
             quadrant=r[16], why=r[17], strategy=r[18], rationale=r[19])
D["categories"] = list(cats.values())

# ---- Suppliers (A..AH)
sups = {}
for r in rows("Suppliers", ncol=36):
    if not str(r[0]).startswith("S"):
        continue
    sups[r[0]] = dict(id=r[0], name=r[1], country=r[2], region=r[3], countryRisk=r[4], parent=r[5], l2=r[6],
                      l2name=r[7], l1=r[8], di=r[9], scope=r[10], price=v(r[11], 2), priceUnit=r[12],
                      nProd=r[13], volume=v(r[14], 2), spend=v(r[15], 2), share=v(r[16]), rank=r[17],
                      cum=v(r[18]), abc=r[19], iatf=r[20], iso9001=r[21], iso14001=r[22], iso45001=r[23],
                      ssShare=v(r[24]), sourcing=r[25], contract=v(r[26]), contractDays=r[27],
                      kraljic=r[28], approach=r[29], owner=r[30], teamClass=r[31], riskIdx=r[32],
                      riskLevel=r[33])
# Kraljic Classification A..U
for r in rows("Kraljic Classification", ncol=21):
    s = sups.get(r[0])
    if not s:
        continue
    s.update(spendScore=r[5], costImpact=r[6], qsImpact=r[7], pi=v(r[8], 2), availScore=r[10],
             switching=r[11], volScore=r[12], cRiskScore=v(r[13], 2), complexity=r[14], sr=v(r[15], 2),
             catQuadrant=r[17], sameAsCat=r[18], modelVsTeam=r[20])
# Supply Risk A..AO
RD = ["Financial", "Geopolitical", "Technical dependency", "Capacity", "Logistics", "Raw material price",
      "Cybersecurity", "ESG"]
for r in rows("Supply Risk", ncol=41):
    s = sups.get(r[0])
    if not s:
        continue
    s.update(riskCat=r[5], zfSystem=r[6],
             riskPI=[[r[7 + 2 * i], r[8 + 2 * i]] for i in range(8)],
             riskScores=[r[23 + i] for i in range(8)], riskWeighted=v(r[31], 2), riskMax=r[34],
             riskHigh=r[35], riskAlert=r[36], topDriver=r[37], riskRank=r[38], mitigation=r[39],
             riskBasis=r[40])
# KPI Inputs A..S
for r in rows("KPI Inputs", ncol=19):
    s = sups.get(r[0])
    if not s:
        continue
    s.update(ppapSub=r[4], ppapOk=r[5], priceChg=v(r[6]), savingsPct=v(r[7]), vaveProp=r[8], vaveImpl=r[9],
             apqpN=r[10], iatfExpiry=v(r[11]), imds=r[12], cmrt=r[13], coc=r[14], co2=r[15], nqc=r[16],
             greenEl=r[17], ethics=r[18])
# Supplier Scorecard
KEYS = ["ppm", "cr", "sir", "inc", "d8", "ppap", "pt", "otd", "otif", "lt", "pf", "dpmi", "pvi", "sav", "inv", "vave", "apqp", "iatf", "docs", "nqc", "sus", "risk"]  # KPI keys, same order as the KPI Catalogue rows
for r in rows("Supplier Scorecard", ncol=74):
    s = sups.get(r[0])
    if not s:
        continue
    vals = [v(r[5 + i], 3) for i in range(22)]
    scores = [r[27 + i] for i in range(22)]
    areas = [v(r[49 + i], 3) for i in range(6)]
    s.update(kpiVals=vals, kpiScores=scores, areas=areas, weighted=v(r[55], 3), spi=r[56], knockout=r[57],
             tier=r[58], zfClass=r[59], weakKpi=r[61], weakArea=r[62], spiChg=v(r[63], 1), ppmAbove=r[64],
             otdOct=v(r[65], 1), iatfDays=r[66], nAlerts=r[67], alertSummary=r[68], rankInQuad=r[72])
D["suppliers"] = list(sups.values())

# ---- KPI catalogue rows 7-28
kpis = []
for i, r in enumerate(wb["KPI Catalogue"].iter_rows(min_row=7 + SH["KPI Catalogue"], max_row=28 + SH["KPI Catalogue"], values_only=True)):
    kpis.append(dict(key=KEYS[i], n=r[0], name=r[1], area=r[2], applies=r[3], what=r[4], formula=r[5],
                     source=r[6], freq=r[7], target=v(r[8]), better=r[9], thr=[v(x) for x in r[10:14]],
                     thrSource=r[14], zfRef=r[15]))
D["kpis"] = kpis
# Soft factors (KPI Catalogue rows 120-146)
_kc = wb["KPI Catalogue"]
_sf = []; _blk = None
for r in _kc.iter_rows(min_row=120 + SH["KPI Catalogue"], max_row=135 + SH["KPI Catalogue"], values_only=True):
    if r[1] and r[4] and str(r[4]).startswith("Block weight"):
        _blk = str(r[1]); continue
    if r[1] and _blk and r[2]:
        _sf.append(dict(block=_blk, n=str(r[1]), q=r[2], plain=r[3], zfw=r[4]))
D["softFactors"] = _sf
D["softCriteria"] = [dict(name=r[1], asks=r[2], link=r[3]) for r in _kc.iter_rows(min_row=144 + SH["KPI Catalogue"], max_row=146 + SH["KPI Catalogue"], values_only=True)]

# Soft Factors sheet: proxy ratings per supplier
_sfw = wb["Soft Factors"]
_basis = [_sfw.cell(5 + SH["Soft Factors"], c).value for c in range(4, 17)]
for r in _sfw.iter_rows(min_row=7 + SH["Soft Factors"], max_row=146 + SH["Soft Factors"], values_only=True):
    _s = sups.get(r[0])
    if _s: _s["soft"] = list(r[3:16]); _s["softN"] = r[16]
for _i, _q in enumerate(D["softFactors"]): _q["basis"] = _basis[_i]

D["areaNames"] = ["Quality", "Delivery", "Cost", "Innovation", "Compliance & ESG", "Risk"]
W = {}
for r in wb["KPI Catalogue"].iter_rows(min_row=49 + SH["KPI Catalogue"], max_row=54 + SH["KPI Catalogue"], values_only=True):
    W[r[1]] = [float(x) for x in r[2:6]]
D["areaWeights"] = dict(quadrants=["Strategic", "Leverage", "Bottleneck", "Non-critical"], weights=W)
D["savingsTarget"] = {r[1]: float(r[2]) for r in wb["KPI Catalogue"].iter_rows(min_row=59 + SH["KPI Catalogue"], max_row=62 + SH["KPI Catalogue"], values_only=True)}

# ---- Supply lines A..S
lines = []
for r in rows("Supply Lines", ncol=19):
    if not str(r[0]).startswith("L"):
        continue
    lines.append(dict(id=r[0], sup=r[1], prod=r[3], plant=r[5], l2=r[6], di=r[7], pn=r[8], qty=v(r[9], 5),
                      share=v(r[10], 3), volume=v(r[13], 2), unit=r[14], price=v(r[15], 2), spend=v(r[16], 2),
                      single=r[17]))
D["lines"] = lines

# ---- Deliveries (monthly)
dl = []
for r in rows("Deliveries", ncol=30, key_col=2):
    if not str(r[1]).startswith("S"):
        continue
    dl.append([v(r[0])[:7], r[1], r[3], r[4], r[5], r[6], r[7], r[8], r[9], r[10], r[11], r[12], r[15],
               v(r[13], 2), v(r[14], 2), v(r[16], 1), v(r[27], 2), v(r[28], 2)])
D["deliveriesCols"] = ["month", "sup", "deliveries", "onTime", "inFull", "otif", "ltOk", "pf", "pfCost", "units",
                       "invoices", "invOk", "defects", "otd", "otifPct", "ppm", "q3m", "d3m"]
D["deliveries"] = dl

# ---- Incidents
inc = []
for r in rows("Quality Incidents", ncol=16):
    if not str(r[0]).startswith("Q"):
        continue
    inc.append(dict(id=r[0], date=v(r[1]), month=v(r[2])[:7], sup=r[3], prod=r[5], defect=r[6], units=r[7],
                    impact=r[8], severity=r[9], safety=r[10], d8req=r[11], d8open=v(r[12]), d8due=v(r[13]),
                    d8closed=v(r[14]), d8onTime=r[15]))
D["incidents"] = inc

# ---- Product line KPIs
plk = []
for r in rows("Product Line KPIs", ncol=16):
    if not str(r[0]).startswith("L"):
        continue
    plk.append(dict(line=r[0], family=r[1], prod=r[2], sup=r[3], l2=r[5], k1=r[7], v1=v(r[8], 2), s1=r[9],
                    k2=r[10], v2=v(r[11], 2), s2=r[12], score=v(r[13], 2)))
D["productLineKpis"] = plk

# ---- Risk actions table 1
ra = []
for r in wb["Risk Actions"].iter_rows(min_row=7 + SH["Risk Actions"], max_row=14 + SH["Risk Actions"], values_only=True):
    ra.append(dict(driver=r[1], short=r[2], detail=r[3], trigger=r[4], target=r[5], horizon=r[6]))
D["riskActions"] = ra
D["riskDrivers"] = RD
D["riskWeights"] = [float(r[2]) for r in wb["Settings"].iter_rows(min_row=94 + SH["Settings"], max_row=101 + SH["Settings"], values_only=True)]

# ---- Market indices
mi = []
for r in rows("Market Indices", ncol=13):
    if not str(r[0]).startswith("IDX"):
        continue
    mi.append(dict(id=r[0], rm=r[1], name=r[2], unit=r[3], source=r[4], p0=v(r[5]), p1=v(r[6]), chg=v(r[9]),
                   swing=v(r[10])))
D["indices"] = mi

# ---- Countries (Settings table 5)
ctry = {}
for r in wb["Settings"].iter_rows(min_row=40 + SH["Settings"], max_row=91 + SH["Settings"], values_only=True):
    if r[1] and isinstance(r[3], (int, float)) and r[4] in ("Yes", "No"):
        ctry[r[1]] = dict(region=r[2], risk=r[3], plant=r[4], reason=r[5])
D["countries"] = ctry

# ---- Notes open points
notes = []
for r in wb["Notes & Glossary"].iter_rows(min_row=15, max_row=80, values_only=True):
    if not (isinstance(r[1], str) and r[1][:1].isdigit() and ". " in r[1][:4]): break
    notes.append(dict(point=r[1], detail=r[2], where=r[3], action=r[4]))
D["openPoints"] = notes


# ---- Section 9: classification actions, priority matrix, review cadence, action log
ta = wb["Classification Actions"]; tiers9, matrix9, review9, seen = [], {}, [], set()
for r in ta.iter_rows(min_row=1, max_row=60, values_only=True):
    b, c = r[1], r[2]
    if b in ("A", "B", "C", "D") and isinstance(r[4], str) and b not in seen:
        seen.add(b); tiers9.append(dict(tier=b, name=c, range=r[3], action=r[4], owner=r[7], days=r[8], minReview=r[9], newBiz=r[10], n=v(r[12]), spend=v(r[13], 0)))
    elif b in ("A", "B", "C", "D") and c in ("P1", "P2", "P3", "P4"):
        matrix9[b] = list(r[2:6])
    elif c in ("Strategic", "Leverage", "Bottleneck", "Non-critical") and isinstance(r[4], (int, float)):
        review9.append(dict(quad=c, freq=r[3], months=r[4], forum=r[5]))
D["tierActions"] = tiers9; D["priorityMatrix"] = dict(quads=["Strategic", "Bottleneck", "Leverage", "Non-critical"], rows=matrix9); D["reviewFreq"] = review9
log = []
for r in wb["Action Plan"].iter_rows(min_row=7 + SH["Action Plan"], values_only=True):
    if not r[0] or not str(r[0]).startswith("AP-"):
        continue
    log.append(dict(id=r[0], type=r[1], sup=r[2], kraljic=r[4], tier=r[5], prio=r[6], action=r[7], focus=r[8], owner=r[9], start=v(r[10]), due=v(r[11]),
                    cadence=r[12], next=v(r[13]), status=r[14], dueStatus=r[15], target=r[16], gap=v(r[17], 1), impact=r[18], spend=v(r[19], 0), inc=r[20], notes=r[21], area=r[22]))
D["actionLog"] = log


# ---- Section 10: governance
G = {"internal": [], "external": [], "raci": [], "roles": [], "matrix": [], "owners": [], "forums": [], "escalation": []}
sec = None
for r in wb["Governance"].iter_rows(min_row=1, values_only=True):
    b = r[1]
    if isinstance(b, str) and b[:3] in ("1 ·", "2 ·", "3 ·", "4 ·", "5 ·", "6 ·", "7 ·") and (sec != "E" or b[:3] == "7 ·"): sec = b[0]; continue
    if isinstance(b, str) and b.startswith("Escalation path"): sec = "E"; continue
    if isinstance(b, str) and b.startswith("Live view"): sec = "L"; continue
    if b in (None, "") or b in ("Stakeholder", "Decision", "Item", "Forum", "Step"):
        if b == "Decision" and sec == "3": G["roles"] = [x for x in r[2:12]]
        continue
    if sec == "1": G["internal"].append(dict(name=b, role=r[2], decisions=r[7], view=r[11]))
    elif sec == "2": G["external"].append(dict(name=b, what=r[2], link=r[7]))
    elif sec == "3" and r[12] in ("OK", "Check"): G["raci"].append(dict(decision=b, codes=[x for x in r[2:12]], check=r[12]))
    elif sec == "4": G["owners"].append(dict(item=b, owner=r[2], freq=r[5], basis=r[7]))
    elif sec == "5": G["matrix"].append(dict(decision=b, cells=[r[2], r[5], r[8], r[11]]))
    elif sec == "6": G["forums"].append(dict(name=b, freq=r[2], chair=r[3], who=r[5], decides=r[8]))
    elif sec == "E": G["escalation"].append(dict(step=b, trigger=r[2], owner=r[5], forum=r[7], limit=r[9], zf=r[12]))
G["assumptions"] = [x[1][3:] for x in wb["Governance"].iter_rows(min_row=1, values_only=True) if isinstance(x[1], str) and x[1].startswith("•  ")]
D["governance"] = G


# ---- Section 11: process integration
pi = wb["Process Integration"]; prow = {i + 1 - SH["Process Integration"]: r for i, r in enumerate(pi.iter_rows(min_row=1, max_row=65, values_only=True))}
D["process"] = dict(
    steps=[dict(step=prow[r][1], how=prow[r][2], rule=prow[r][5], owner=prow[r][7], resp=prow[r][8], raci=prow[r][10], live=prow[r][11]) for r in range(7, 13)],
    quads=[dict(quad=prow[r][1], saving=v(prow[r][2], 4), contract=prow[r][3], lever=prow[r][8]) for r in range(15, 19)],
    fields=[dict(field=prow[r][1], source=prow[r][2], stored=prow[r][5], shared=prow[r][8], refresh=prow[r][11], owner=prow[r][12]) for r in range(22, 29)],
    triggers=[dict(name=prow[r][1], th=prow[r][2], val=v(prow[r][3], 4), rule=prow[r][4], data=prow[r][8], flagged=prow[r][11]) for r in range(37, 42)],
    reclassNow=prow[43][2], assumptions=[prow[r][1][3:] for r in range(46, 52) if prow[r].__getitem__(1)])
D["eligibility"] = [dict(id=r[0], eligible=r[8], riskCheck=r[9], nomination=r[10], early=r[11], contract=r[12], daysExpiry=v(r[13]), trRenewal=r[14], priorTier=r[15], trTier=r[16], trRisk=r[17], reclass=r[19], reason=r[20])
                    for r in wb["Eligibility & Triggers"].iter_rows(min_row=7 + SH["Eligibility & Triggers"], values_only=True) if r[0] and str(r[0]).startswith("S")]


# ---- Section 12: roadmap
RM = dict(phases=[], milestones=[], resources=[], totals={}, benefits=[], pilot=[], risks=[], assumptions=[]); sec = None
for r in wb["Roadmap"].iter_rows(min_row=1, values_only=True):
    b = r[1]
    if isinstance(b, str) and len(b) > 3 and b[0] in "12345678" and b[1:3] == " ·" and b[3] == " " and any(b.startswith(f"{k} · ") for k in "12345678") and r[2] is None and r[5] is None:
        sec = b[0]; continue
    if b in (None, "") or b in ("Phase", "Milestone", "Role", "Level 2 category", "Risk", "Decision gates"): continue
    if sec == "1" and r[5] is not None: RM["phases"].append(dict(phase=b, timing=r[2], start=r[5], end=r[6], activities=r[7], gate=r[17], by=r[22]))
    elif sec == "3" and b != "Milestones" and isinstance(r[10], (int, float)): RM["milestones"].append(dict(milestone=b, phase=r[2], owner=r[4], start=r[10], end=r[11], evidence=r[12], status=r[22]))
    elif sec == "4":
        if b in ("People to assign (whole people)", "Months in the phase", "Person-months (people x dedication x months)"): RM["totals"][b] = [r[2], r[5], r[8], r[11]]
        elif isinstance(r[2], (int, float)): RM["resources"].append(dict(role=b, fte=[r[2], r[5], r[8], r[11]], ded=[r[3], r[6], r[9], r[12]], task=r[14]))
    elif sec == "5": RM["benefits"].append(dict(phase=b, benefit=r[2], measure=r[12], baseline=r[18]))
    elif sec == "6":
        if b == "Pilot plant / region": RM["plant"] = r[2]
        elif isinstance(r[2], str) and r[2][:1] == "D" and r[2][1:2].isdigit(): RM["pilot"].append(dict(name=b, code=r[2], quad=r[4], spend=v(r[8], 0), lines=r[12], nsup=r[15], pilot=r[18], role=r[20]))
        elif b == "Pilot scope": RM["scope"] = dict(n=r[4], spend=v(r[8], 0), lines=r[12], share=r[15])
    elif sec == "7" and isinstance(r[4], (int, float)): RM["risks"].append(dict(risk=b, phase=r[2], p=r[4], i=r[5], score=r[6], level=r[7], mitigation=r[9], owner=r[19]))
    elif sec == "8" and b.startswith("•"): RM["assumptions"].append(b[3:])
RM["personMonths123"] = None
D["roadmap"] = RM


# ---- Section 13: results
RS = dict(baseline=[], benefits=[], findings=[], recs=[], steps=[], limits=[]); sec = None
for r in wb["Results"].iter_rows(min_row=1, values_only=True):
    b = r[1]
    if isinstance(b, str) and b[:3] in ("1 ·", "2 ·", "3 ·", "4 ·", "5 ·"): sec = b[0]; continue
    if isinstance(b, str) and b.startswith("Next steps"): sec = "N"; continue
    if b in (None, "") or b in ("Measure", "Benefit", "Recommendation", "Limitation"): continue
    if sec == "1": RS["baseline"].append(dict(label=b, value=v(r[2], 4), source=r[3]))
    elif sec == "2" and r[2] is not None or (sec == "2" and r[3] is not None): RS["benefits"].append(dict(label=b, base=v(r[2], 4), low=v(r[3], 4), mid=v(r[4], 4), high=v(r[5], 4), note=r[6]))
    elif sec == "3": RS["findings"].append(b)
    elif sec == "4": RS["recs"].append(dict(rec=b, evidence=r[2], owner=r[7], phase=r[9], decision=r[10]))
    elif sec == "N" and b.startswith("•"): RS["steps"].append(b[3:])
    elif sec == "5": RS["limits"].append(dict(limit=b, impact=r[2], address=r[7]))
D["results"] = RS
es = {}
for i, r in enumerate(wb["Executive Summary"].iter_rows(min_row=1, max_row=45, values_only=True)): es[i + 1 - SH["Executive Summary"]] = r
D["execSummary"] = dict(objective=es[5][1], glance=[dict(label=es[8][c], value=es[9][c]) for c in (1, 3, 5, 7)],
                        data=[es[r][1] for r in range(12, 16)], benefits=[dict(area=es[r][1], text=es[r][2]) for r in range(18, 22)],
                        recs=[es[r][1] for r in range(24, 30)], decisions=es[32][1], limits=es[35][1])

# ---- Dashboard headline (for cross-check)
dash = list(wb["Dashboard"].iter_rows(min_row=5 + SH["Dashboard"], max_row=5 + SH["Dashboard"], values_only=True))[0]
D["meta"] = dict(asOf="2026-10-31", baseline="Nov-2025 to Oct-2026", source=os.path.basename(SRC),
                 exportedAt=datetime.date.today().isoformat(),
                 check=dict(totalSpend=v(dash[0], 2), spendVsBudget=v(dash[2], 2), suppliers=dash[4]))

json.dump(D, open(OUT, "w"), separators=(",", ":"), ensure_ascii=False)
print("suppliers", len(D["suppliers"]), "products", len(prods), "cats", len(D["categories"]), "lines", len(lines),
      "deliv", len(dl), "inc", len(inc), "plk", len(plk), "countries", len(ctry))
print(round(os.path.getsize(OUT) / 1024), "KB")
