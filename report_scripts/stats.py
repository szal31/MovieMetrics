"""Rebuilds the Power Query cleaning in plain Python and prints every figure Chapter 5 needs."""
import csv, statistics as st, re
from collections import defaultdict

TEXT = ["Movie", "Director", "Actor 1", "Actor 2", "Actor 3", "Genre"]
NUM = {"Running time": int, "Budget": float, "Box Office": float, "Actors Box Office %": float,
       "Director Box Office %": float, "Earnings": float, "Oscar and Golden Globes nominations": int,
       "Oscar and Golden Globes awards": int, "Release year": int, "IMDb score": float}

def clean(s): return re.sub(r"[\x00-\x1f\x7f]", "", s).strip()
def num(t, v):
    v = v.strip()
    if v == "": return None
    try: return t(float(v)) if t is int else float(v)
    except ValueError: return None

rows = []
with open(r"C:\DSC651\MovieMetrics\movies_data.csv", encoding="cp1252", errors="replace", newline="") as f:
    for r in csv.DictReader(f):
        r = {k.strip(): v for k, v in r.items()}
        for c in TEXT: r[c] = clean(r[c] or "")
        for c, t in NUM.items(): r[c] = num(t, r[c] or "")
        if not r["Actor 3"]: r["Actor 3"] = "Unknown"
        if r["Oscar and Golden Globes awards"] is None: r["Oscar and Golden Globes awards"] = 0
        rows.append(r)
raw = len(rows)
seen, uniq = set(), []
for r in rows:
    k = tuple(r[c] for c in list(TEXT) + list(NUM)) ; k = tuple(sorted(r.items()))
    if k not in seen: seen.add(k); uniq.append(r)
key = lambda v: (v is None, -(v or 0))
uniq.sort(key=lambda r: (key(r["Box Office"]), key(r["Oscar and Golden Globes awards"]), key(r["Oscar and Golden Globes nominations"])))
seen, D = set(), []
for r in uniq:
    k = (r["Movie"], r["Release year"], r["Director"])
    if k not in seen: seen.add(k); D.append(r)
for r in D:
    if r["Actors Box Office %"] is not None and r["Actors Box Office %"] > 100: r["Actors Box Office %"] = None
assert raw == 3974 and len(D) == 3907, (raw, len(D))

for r in D:
    b, e = r["Budget"], r["Earnings"]
    r["ROI"] = e / b * 100 if b else None
    r["PS"] = "Profit" if e > 0 else "Loss" if e < 0 else "Break-even"
    r["BC"] = "Low" if b < 20e6 else "Medium" if b <= 80e6 else "High"
    r["IC"] = "High" if r["IMDb score"] >= 7 else "Medium" if r["IMDb score"] >= 5 else "Low"
    r["AW"] = "Award winner" if r["Oscar and Golden Globes awards"] > 0 else "No award"
    r["DEC"] = f'{r["Release year"] // 10 * 10}s'

def summ(g):
    n = len(g); roi = [x["ROI"] for x in g if x["ROI"] is not None]
    return dict(n=n, bo=sum(x["Box Office"] for x in g), earn=sum(x["Earnings"] for x in g),
                loss=sum(x["PS"] == "Loss" for x in g) / n, roi=st.median(roi) if roi else None,
                bud=st.median(x["Budget"] for x in g), med_earn=st.median(x["Earnings"] for x in g),
                med_bo=st.median(x["Box Office"] for x in g))
def group(f):
    g = defaultdict(list)
    for r in D: g[f(r)].append(r)
    return g
def show(title, g, order=None):
    print(f"\n== {title}")
    for k in order or sorted(g, key=lambda k: -summ(g[k])["bo"]):
        s = summ(g[k])
        print(f"{k:14} n={s['n']:5} BO=${s['bo']/1e9:7.1f}bn earn=${s['earn']/1e9:7.1f}bn loss={s['loss']*100:5.2f}% "
              f"medROI={s['roi']:8.1f}% medBud=${s['bud']/1e6:6.1f}M medEarn=${s['med_earn']/1e6:7.2f}M medBO=${s['med_bo']/1e6:7.1f}M")

print("ALL", summ(D)["n"], {k: len(v) for k, v in group(lambda r: r["PS"]).items()})
show("Genre", group(lambda r: r["Genre"]))
show("Budget", group(lambda r: r["BC"]), ["Low", "Medium", "High"])
show("IMDb", group(lambda r: r["IC"]), ["High", "Medium", "Low"])
show("Award", group(lambda r: r["AW"]), ["Award winner", "No award"])
show("Decade", group(lambda r: r["DEC"]), sorted(group(lambda r: r["DEC"])))
print("\n== Budget x IMDb (loss%, medROI, n)")
for ic in ["High", "Medium", "Low"]:
    print(ic, [(bc, round(summ(g)["loss"]*100, 1), round(summ(g)["roi"], 1), len(g))
               for bc in ["Low", "Medium", "High"] for g in [[r for r in D if r["BC"] == bc and r["IC"] == ic]]])
print("\n== Loss sums and typical loss by budget")
for bc in ["Low", "Medium", "High"]:
    L = [r["Earnings"] for r in D if r["BC"] == bc and r["PS"] == "Loss"]
    print(bc, len(L), f"sum={sum(L)/1e9:.2f}bn median={st.median(L)/1e6:.1f}M")
print("break-even x2.5:", round(sum(r["Box Office"] < 2.5 * r["Budget"] for r in D) / len(D) * 100, 1))
print("High-budget earliest year:", min(r["Release year"] for r in D if r["BC"] == "High"))
print("Messenger:", [(r["Movie"], r["Release year"], r["Budget"]) for r in D if "Messenger" in r["Movie"]])
import math
def corr(x, y):
    mx, my = st.mean(x), st.mean(y); sx = math.sqrt(sum((a-mx)**2 for a in x)); sy = math.sqrt(sum((b-my)**2 for b in y))
    return sum((a-mx)*(b-my) for a, b in zip(x, y)) / (sx*sy)
print("corr budget-box office:", round(corr([r["Budget"] for r in D], [r["Box Office"] for r in D]), 3))
print("corr IMDb-ROI rank? IMDb-BO:", round(corr([r["IMDb score"] for r in D], [r["Box Office"] for r in D]), 3))
print("awards share of films:", round(sum(r["AW"] == "Award winner" for r in D) / len(D) * 100, 1))
aw = [r for r in D if r["AW"] == "Award winner"]
print("award winners by IMDb:", {k: sum(r["IC"] == k for r in aw) for k in ["High", "Medium", "Low"]})
print("award winners median budget M:", st.median(r["Budget"] for r in aw)/1e6, "no award:", st.median(r["Budget"] for r in D if r["AW"] == "No award")/1e6)
print("award winners median ROI:", round(st.median(r["ROI"] for r in aw), 1), "no award:", round(st.median(r["ROI"] for r in D if r["AW"] == "No award"), 1))
print("award x budget loss%:", [(bc, round(sum(r['PS']=='Loss' for r in g)/len(g)*100,1), len(g)) for bc in ["Low","Medium","High"] for g in [[r for r in aw if r["BC"]==bc]]])

print("\n== Top directors by BO")
dg = group(lambda r: r["Director"])
top = sorted(dg, key=lambda k: -sum(x["Box Office"] for x in dg[k]))[:10]
for k in top:
    g = dg[k]; print(f"{k:22} films={len(g):3} BO=${sum(x['Box Office'] for x in g)/1e9:5.1f}bn avgBO/film=${sum(x['Box Office'] for x in g)/len(g)/1e6:6.0f}M medROI={st.median(x['ROI'] for x in g):6.1f}% loss={sum(x['PS']=='Loss' for x in g)}/{len(g)}")
print("directors total:", len(dg), "with 1 film:", sum(len(v) == 1 for v in dg.values()))
ag = group(lambda r: r["Actor 1"])
print("\n== Top lead actors by BO")
for k in sorted(ag, key=lambda k: -sum(x["Box Office"] for x in ag[k]))[:10]:
    g = ag[k]; print(f"{k:22} films={len(g):3} BO=${sum(x['Box Office'] for x in g)/1e9:5.1f}bn avgBO/film=${sum(x['Box Office'] for x in g)/len(g)/1e6:6.0f}M medROI={st.median(x['ROI'] for x in g):6.1f}% medBud=${st.median(x['Budget'] for x in g)/1e6:5.0f}M")
print("\n== Top lead actors by median ROI (5+ films)")
el = {k: v for k, v in ag.items() if len(v) >= 5}
for k in sorted(el, key=lambda k: -st.median(x["ROI"] for x in el[k]))[:10]:
    g = el[k]; print(f"{k:22} films={len(g):3} medROI={st.median(x['ROI'] for x in g):6.1f}% medBud=${st.median(x['Budget'] for x in g)/1e6:5.1f}M genres={sorted(set(x['Genre'] for x in g))}")
print("eligible actors:", len(el), "top-10 BO share of all BO:",
      round(sum(sum(x['Box Office'] for x in dg[k]) for k in top) / summ(D)['bo'] * 100, 1))

print("\n== Box Office % (talent)")
def m(v): v=[x for x in v if x is not None]; return round(st.mean(v),1) if v else None
for k in top: print("D", k, m(r["Director Box Office %"] for r in dg[k]))
for k in sorted(ag, key=lambda k: -sum(x["Box Office"] for x in ag[k]))[:10]: print("A", k, m(r["Actors Box Office %"] for r in ag[k]))
print("all films mean DirBO%", m(r["Director Box Office %"] for r in D), "ActBO%", m(r["Actors Box Office %"] for r in D))
tot=summ(D)["bo"]
for dec in ["1990s","2000s","2010s"]:
    g=[r for r in D if r["DEC"]==dec]; print(dec, "share films", round(len(g)/len(D)*100,1), "share BO", round(sum(x["Box Office"] for x in g)/tot*100,1),
      "high-budget films", sum(x["BC"]=="High" for x in g), "medBO/film", st.median(x["Box Office"] for x in g)/1e6)
print("films 1990+ share", round(sum(r["Release year"]>=1990 for r in D)/len(D)*100,1))
print("pre-1960 films", sum(r["Release year"]<1960 for r in D))
for y in [2014,2015,2016]: print(y, sum(r["Release year"]==y for r in D))
