"""Adds Loss % by Genre to Chapter 4 (new Figure 4.3), renumbers later figures, swaps updated chart images."""
import copy, re, sys
import docx
from docx.shared import Inches
from docx.text.paragraph import Paragraph

FIG = sys.argv[1]
F = r"C:\DSC651\MovieMetrics\Chapter 4 Dashboard Design and Implementation (MovieMetrics).docx"
d = docx.Document(F)
P = d.paragraphs
assert not any("Loss % by Genre" in p.text for p in P), "already patched"

def cap(prefix):
    m = [p for p in d.paragraphs if p.text.startswith(prefix)]; assert len(m) == 1, prefix; return m[0]
def swap(caption_prefix, img, width):
    c = cap(caption_prefix); pic = Paragraph(c._p.getprevious(), c._parent)
    for r in list(pic.runs): r._r.getparent().remove(r._r)
    pic.add_run().add_picture(f"{FIG}\\{img}", width=Inches(width))

# 1) swap images of charts that changed (before renumbering, using current numbers)
swap("Figure 4.1:", "bo_genre.png", 3.6)
swap("Figure 4.2:", "roi_genre.png", 3.6)
swap("Figure 4.6:", "profit_award.png", 3.4)
swap("Figure 4.7:", "scatter.png", 5.6)
swap("Figure 4.19:", "financial_full.png", 6.0)
swap("Figure 4.20:", "overview_full.png", 6.0)

# 2) renumber Figure 4.3+ -> +1, highest first, in paragraphs and table cells
def renum(text):
    return re.sub(r"((?:Figures? |to |–))4\.(\d+)(?!\.)", lambda m: m.group(1) + f"4.{int(m.group(2)) + 1}" if int(m.group(2)) >= 3 else m.group(0), text)
for p in d.paragraphs:
    for r in p.runs:
        if "4." in r.text: r.text = renum(r.text)
t42 = d.tables[1]
assert t42.rows[0].cells[0].text == "Figure"
for row in list(t42.rows)[1:]:
    c = row.cells[0]; n = c.text.strip()
    if re.fullmatch(r"4\.\d+", n) and int(n.split(".")[1]) >= 3:
        c.paragraphs[0].runs[0].text = f"4.{int(n.split('.')[1]) + 1}"
        for r in c.paragraphs[0].runs[1:]: r.text = ""
for row in t42.rows:
    for c in row.cells[3:]:
        for p in c.paragraphs:
            for r in p.runs: r.text = renum(r.text)

# 3) new Figure 4.3 after the Figure 4.2 paragraph
c42 = cap("Figure 4.2:"); body42 = Paragraph(c42._p.getnext(), c42._parent)
assert body42.text.startswith("Figure 4.2 is a clustered bar chart")
pic = copy.deepcopy(c42._p.getprevious()); capn = copy.deepcopy(c42._p); txt = copy.deepcopy(body42._p)
body42._p.addnext(pic); pic.addnext(capn); capn.addnext(txt)
Pp, Pc, Pt = (Paragraph(x, body42._parent) for x in (pic, capn, txt))
for r in list(Pp.runs): r._r.getparent().remove(r._r)
Pp.add_run().add_picture(f"{FIG}\\loss_genre.png", width=Inches(3.6))
Pc.runs[0].text = "Figure 4.3: Clustered Bar Chart of Loss % by Genre"
for r in Pc.runs[1:]: r.text = ""
Pt.runs[0].text = ("Figure 4.3 completes the genre comparison with a clustered bar chart of the loss percentage for each genre, "
    "which is the share of films in that genre whose box office revenue was lower than their budget. The Genre attribute is on "
    "the Y-axis and the Loss % measure on the X-axis, and the bars are sorted from the highest to the lowest loss rate. This "
    "measure was added because total revenue and median ROI describe how much a genre earns, but not how often its films fail, "
    "which is the risk an investor takes. A sorted horizontal bar chart was used for the same reasons as Figures 4.1 and 4.2, so "
    "the three genre charts can be read side by side. The bars are orange because this chart measures loss, the one meaning "
    "that orange carries across the dashboard. Romance does not appear because none of its four films made a loss.")
for r in Pt.runs[1:]: r.text = ""

# 4) Table 4.2 row for the new figure, after the 4.2 row
r42 = [r for r in t42.rows if r.cells[0].text.strip() == "4.2"][0]
new = copy.deepcopy(r42._tr); r42._tr.addnext(new)
from docx.table import _Row
nr = _Row(new, t42)
for c, v in zip(nr.cells, ["4.3", "Clustered bar", "Genre; Loss % (share of films that lost money)",
                           "Shows how often each genre's films fail, the risk side of the genre comparison"]):
    c.paragraphs[0].runs[0].text = v
    for r in c.paragraphs[0].runs[1:]: r.text = ""

# 5) text that describes the Overview layout and the use of orange
def edit(prefix, a, b):
    p = cap(prefix)
    for r in p.runs:
        if a in r.text: r.text = r.text.replace(a, b); return
    raise AssertionError((prefix, a))
edit("A logical layout has been implemented", "the two \"\n  \"genre charts", "x") if False else None
REPL = [
    ("the KPI cards are at the top, the two genre charts are in the middle row", "the KPI cards are at the top, the three genre charts are in the middle row"),
    ("The only other data colour is orange, which marks loss-making films in the profit status charts, so it immediately signals risk.",
     "The only other data colour is orange, which marks loss-making films in the profit status charts and the Loss % by Genre chart, so it immediately signals risk."),
    ("In the 100% stacked charts, the orange segment therefore stands out immediately as the risk,",
     "In the 100% stacked charts and the Loss % by Genre chart, orange therefore stands out immediately as the risk,"),
    ("already shows only low-budget films, as shown in Figure 4.14.", "already shows only low-budget films, as shown in Figure 4.15."),
    ("decade charts are in the bottom row, as shown in Figure 4.20.", "decade charts are in the bottom row, as shown in Figure 4.21."),
    ("Web Content Accessibility Guidelines (WCAG 2.1) for normal text", "Web Content Accessibility Guidelines (WCAG 2.1) for normal text (World Wide Web Consortium, 2018)"),
]
for p in d.paragraphs:
    for r in p.runs:
        new = r.text
        for x, y in REPL: new = new.replace(x, y)
        if new != r.text: r.text = new  # only touch changed runs: setting .text on a picture run deletes the picture

d.save(F)
caps = [p.text.split(":")[0] for p in d.paragraphs if re.match(r"Figure 4\.\d+:", p.text)]
print(len(caps), caps)
print([r.cells[0].text for r in t42.rows])
txt = " ".join(p.text for p in d.paragraphs)
for k in ["three genre charts", "and the Loss % by Genre chart, so", "100% stacked charts and the Loss % by Genre chart"]:
    print(k, k in txt)
