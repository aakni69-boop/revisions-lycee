#!/usr/bin/env python3
"""Génère, pour UNE séquence décrite dans un fichier de données (DATA = {...}) :
l'appli de révision (index.html), la fiche de 3 pages (PDF + Word), le fichier d'import Kahoot (xlsx)
et le QR code.

Usage :
  python3 build_sequence.py chemin/vers/donnees.py --out DOSSIER_SORTIE [--base-url URL] [--check-only]

--base-url : adresse publique où l'appli sera en ligne (le QR code y renvoie). Le slug est ajouté à la fin.
--check-only : vérifie seulement le fichier de données (champs, longueurs Kahoot), sans rien générer.
Dépendances : pip install segno python-docx openpyxl pypdf ; node + playwright (PDF) ; LibreOffice (contrôle Word)."""
import base64, glob, html, io, json, os, re, shutil, subprocess, sys
import segno
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from pypdf import PdfReader

import argparse, tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
ASSETS = os.path.join(os.path.dirname(HERE), "assets")
BASE_URL = "https://aakni69-boop.github.io/revisions-lycee/"
SCRATCH = os.environ.get("SCRATCH") or tempfile.mkdtemp(prefix="seq-build-")
os.makedirs(SCRATCH, exist_ok=True)


def load(path):
    ns = {}
    exec(open(path, encoding="utf-8").read(), ns)
    return ns["DATA"]


def strip(s):
    return html.unescape(re.sub(r"<[^>]+>", "", str(s)))


def qr_png(url, dark):
    buf = io.BytesIO()
    segno.make(url, error="h").save(buf, kind="png", scale=12, border=2, dark=dark)
    return buf.getvalue()


# ------------------------------------------------------------------ appli
def build_app(d, out):
    eng = open(os.path.join(ASSETS, "engine.html"), encoding="utf-8").read()
    js = json.dumps(d, ensure_ascii=False).replace("</", "<\\/")
    eng = eng.replace("/*DATA*/null", js).replace("__TITRE__", html.escape(d["titre"]))
    open(os.path.join(out, "index.html"), "w", encoding="utf-8").write(eng)
    if d.get("carte"):
        shutil.copy(os.path.join(ASSETS, "world-land.png"), os.path.join(out, "world-land.png"))


# ------------------------------------------------------------------ fiche HTML -> PDF
FICHE_CSS = """
@page{size:A4;margin:11mm 12mm 11mm 12mm}
*{box-sizing:border-box}
body{font-family:'Atkinson Hyperlegible',Arial,sans-serif;font-size:%(fs)spt;line-height:1.32;color:#1d1d1f;margin:0}
h1,h2,h3{font-family:Archivo,Arial,sans-serif;margin:0}
.head{background:%(c)s;color:#fff;border-radius:8px;padding:8px 12px;display:flex;gap:12px;align-items:center}
.head .k{font-size:.82em;text-transform:uppercase;letter-spacing:.06em;opacity:.9}
.head h1{font-size:1.75em;line-height:1.1;margin:2px 0}
.head .q{font-style:italic}
.head img{width:23mm;height:23mm;background:#fff;border-radius:4px}
h2{font-size:1.18em;color:%(c)s;border-bottom:2px solid %(a)s;margin:9px 0 5px;padding-bottom:1px}
.eval{border:2px solid %(a)s;background:#fffbea;border-radius:6px;padding:5px 8px;margin-top:7px}
.ess{display:grid;grid-template-columns:1fr 1fr;gap:5px 10px}
.ess div{break-inside:avoid;border-left:3px solid %(c)s;padding:1px 0 1px 7px}
.ess b.t{display:block;color:%(c)s;font-family:Archivo,Arial,sans-serif}
.rep{display:grid;grid-template-columns:auto 1fr;gap:2px 8px}
.rep b.d{color:%(c)s;font-family:Archivo,Arial,sans-serif;white-space:nowrap}
table{border-collapse:collapse;width:100%%}
td,th{border:1px solid #cfc8b8;padding:3px 5px;vertical-align:top;text-align:left}
th{background:%(c)s;color:#fff;font-family:Archivo,Arial,sans-serif;font-weight:600}
td.m{font-weight:700;color:%(c)s;width:24%%}
.cols{display:grid;grid-template-columns:1fr 1fr;gap:10px}
ul{margin:2px 0;padding-left:16px}li{margin:1px 0}
.weak{background:#fbe3e0;border-radius:5px;padding:4px 7px;margin:3px 0}
.strong{background:#dff3e6;border-radius:5px;padding:4px 7px;margin:3px 0}
.box{border:1.5px solid #cfc8b8;border-radius:6px;padding:5px 8px}
.chk div{margin:2px 0}.chk div:before{content:'☐ ';font-size:1.15em}
.at div{margin:2px 0}
.rep-at{font-size:.88em;color:#444;border-top:1px dashed #999;margin-top:5px;padding-top:3px}
.pb{break-before:page}
.foot{margin-top:6px;font-size:.8em;color:#666;display:flex;gap:10px;align-items:center}
.foot img{width:20mm;height:20mm}
"""


def fiche_html(d, qr_b64, fs):
    e = html.escape
    url = BASE_URL + d["slug"] + "/"
    h = ["<!DOCTYPE html><html lang='fr'><head><meta charset='utf-8'>",
         "<link rel='stylesheet' href='https://fonts.googleapis.com/css2?family=Archivo:wght@600;800&family=Atkinson+Hyperlegible:wght@400;700&display=swap'>",
         "<style>" + FICHE_CSS % {"fs": fs, "c": d["couleur"], "a": d.get("accent", "#ffcf3f")} + "</style></head><body>"]
    h.append(f"<div class='head'><div style='flex:1'><div class='k'>{e(d['classe'])} · {e(d['matiere'])} · {e(d['sequence'])} · Fiche de révision</div>"
             f"<h1>{e(d['titre'])}</h1><div class='q'>« {e(d['question'])} »</div></div>"
             f"<img src='data:image/png;base64,{qr_b64}' alt='QR code'></div>")
    h.append(f"<div class='eval'><b>📝 Mon évaluation :</b> {d['evaluation']}</div>")
    h.append(f"<h2>1. L'essentiel à retenir</h2><div class='ess'>")
    for i, b in enumerate(d["essentiel"]):
        h.append(f"<div><b class='t'>{i+1}. {b['titre']}</b>{b['texte']}</div>")
    h.append("</div>")
    h.append(f"<h2>2. {d.get('reperesTitre', 'Les repères')}</h2><div class='rep'>")
    for r in d["reperes"]:
        h.append(f"<b class='d'>{r['date']}</b><span>{r['texte']}</span>")
    h.append("</div>")
    h.append("<h2>3. Les mots à savoir définir (définition + exemple)</h2><table><tr><th>Mot</th><th>Définition</th><th>Exemple</th></tr>")
    for n in d["notions"]:
        h.append(f"<tr><td class='m'>{n['mot']}</td><td>{n['def']}</td><td>{n.get('ex', '')}</td></tr>")
    h.append("</table>")
    if d.get("citations"):
        h.append(f"<h2>4. {d.get('citationsTitre', 'Les citations-preuves')}</h2><table>")
        for c in d["citations"]:
            h.append(f"<tr><td class='m' style='width:38%'>{c['c']}</td><td>{c['s']}</td></tr>")
        h.append("</table>")
    h.append("<h2>⚠️ Les pièges à éviter</h2><ul>" + "".join(f"<li>{p}</li>" for p in d["pieges"]) + "</ul>")
    m = d["methode"]
    h.append(f"<h2>5. {m['titre']}</h2><div class='box'><b>Sujet type :</b> {m['sujet']}</div>")
    h.append("<ol style='margin:4px 0;padding-left:18px'>" + "".join(f"<li>{x}</li>" for x in m["etapes"]) + "</ol>")
    h.append(f"<div class='weak'><b>✘ Trop faible :</b> {m['faible']} <i>→ {m['pourquoiFaible']}</i></div>")
    h.append(f"<div class='strong'><b>✔ Réponse réussie :</b> {m['fort']}</div>")
    if m.get("bareme"):
        h.append(f"<div style='margin-top:3px'><b>Barème :</b> {m['bareme']}</div>")
    h.append("<div class='cols' style='margin-top:4px'><div><h2>6. Je me teste</h2><div class='at'>")
    for i, a in enumerate(d["autotest"]):
        h.append(f"<div>{i+1}. {a['q']}</div>")
    h.append("<div class='rep-at'><b>Réponses :</b> " + " · ".join(f"{i+1}) {a['r']}" for i, a in enumerate(d["autotest"])) + "</div></div></div>")
    h.append("<div><h2>7. Je suis prêt(e) si…</h2><div class='chk'>" + "".join(f"<div>{c}</div>" for c in d["checklist"]) + "</div></div></div>")
    h.append(f"<div class='foot'><img src='data:image/png;base64,{qr_b64}'><div>📱 <b>Appli de révision</b> (cartes, quiz chrono, film animé, prof de révision) : flashe le QR code ou va sur <b>{e(url)}</b>. Gratuit, sans compte.</div></div>")
    h.append("</body></html>")
    return "".join(h)


def html_to_pdf(html_path, pdf_path):
    js = f"""const {{chromium}}=require('playwright');(async()=>{{const b=await chromium.launch();const p=await b.newPage();
await p.goto('file://{html_path}',{{waitUntil:'networkidle'}});await p.evaluate(()=>document.fonts.ready);
await p.pdf({{path:'{pdf_path}',format:'A4',printBackground:true,preferCSSPageSize:true}});await b.close()}})();"""
    sp = os.path.join(SCRATCH, "pdf.js")
    open(sp, "w").write(js)
    subprocess.run(["node", sp], check=True, cwd=SCRATCH)


def build_fiche_pdf(d, out, qr_b64):
    for fs in (10.2, 9.8, 9.4, 9.0, 8.6, 8.2):
        hp = os.path.join(SCRATCH, d["slug"] + "-fiche.html")
        open(hp, "w", encoding="utf-8").write(fiche_html(d, qr_b64, fs))
        pdf = os.path.join(out, d["slug"] + "-fiche.pdf")
        html_to_pdf(hp, pdf)
        n = len(PdfReader(pdf).pages)
        if n <= 3:
            return n, fs
    raise SystemExit(f"{d['slug']}: fiche PDF trop longue ({n} pages)")


# ------------------------------------------------------------------ fiche Word
def runs(p, text, bold=False, color=None, size=None, italic=False):
    parts = re.split(r"(<b>.*?</b>)", str(text))
    for part in parts:
        if not part:
            continue
        b = bold or part.startswith("<b>")
        r = p.add_run(strip(part))
        r.bold = b
        r.italic = italic
        if color:
            r.font.color.rgb = color
        if size:
            r.font.size = size


def shade(cell, hexcol):
    tcPr = cell._tc.get_or_add_tcPr()
    s = OxmlElement("w:shd")
    s.set(qn("w:val"), "clear"); s.set(qn("w:color"), "auto"); s.set(qn("w:fill"), hexcol.lstrip("#"))
    tcPr.append(s)


def build_docx(d, path, qr_bytes, fs):
    C = RGBColor.from_string(d["couleur"].lstrip("#").upper())
    doc = Document()
    sec = doc.sections[0]
    sec.page_height, sec.page_width = Cm(29.7), Cm(21)
    sec.top_margin = sec.bottom_margin = Cm(1.1)
    sec.left_margin = sec.right_margin = Cm(1.3)
    st = doc.styles["Normal"]
    st.font.name = "Arial"; st.font.size = Pt(fs)
    st.paragraph_format.space_after = Pt(1.5); st.paragraph_format.space_before = Pt(0)
    st.paragraph_format.line_spacing = 1.0

    def h2(t):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(5); p.paragraph_format.space_after = Pt(2)
        runs(p, t, bold=True, color=C, size=Pt(fs + 2.5))

    t = doc.add_table(rows=1, cols=2)
    t.autofit = False
    c0, c1 = t.rows[0].cells
    c0.width, c1.width = Cm(15.2), Cm(3.2)
    shade(c0, d["couleur"])
    p = c0.paragraphs[0]
    runs(p, f"{d['classe']} · {d['matiere']} · {d['sequence']} · Fiche de révision", color=RGBColor(255, 255, 255), size=Pt(fs - 1))
    p = c0.add_paragraph(); runs(p, d["titre"], bold=True, color=RGBColor(255, 255, 255), size=Pt(fs + 7))
    p = c0.add_paragraph(); runs(p, "« " + d["question"] + " »", italic=True, color=RGBColor(255, 255, 255))
    c1.paragraphs[0].add_run().add_picture(io.BytesIO(qr_bytes), width=Cm(2.8))
    p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(4)
    runs(p, "Mon évaluation : ", bold=True); runs(p, d["evaluation"])

    h2("1. L'essentiel à retenir")
    for i, b in enumerate(d["essentiel"]):
        p = doc.add_paragraph()
        runs(p, f"{i+1}. {strip(b['titre'])} : ", bold=True, color=C); runs(p, b["texte"])
    h2("2. " + d.get("reperesTitre", "Les repères"))
    for r in d["reperes"]:
        p = doc.add_paragraph(); runs(p, strip(r["date"]) + " — ", bold=True, color=C); runs(p, r["texte"])

    h2("3. Les mots à savoir définir (définition + exemple)")
    tb = doc.add_table(rows=1, cols=3); tb.style = "Table Grid"
    for c, txt in zip(tb.rows[0].cells, ("Mot", "Définition", "Exemple")):
        shade(c, d["couleur"]); runs(c.paragraphs[0], txt, bold=True, color=RGBColor(255, 255, 255))
    for n in d["notions"]:
        r = tb.add_row().cells
        runs(r[0].paragraphs[0], n["mot"], bold=True, color=C); runs(r[1].paragraphs[0], n["def"]); runs(r[2].paragraphs[0], n.get("ex", ""))
    for row in tb.rows:
        for c, w in zip(row.cells, (Cm(3.8), Cm(8), Cm(6.6))):
            c.width = w
    if d.get("citations"):
        h2("4. " + d.get("citationsTitre", "Les citations-preuves"))
        for c in d["citations"]:
            p = doc.add_paragraph(); runs(p, strip(c["c"]) + " → ", bold=True, color=C); runs(p, c["s"])
    h2("Les pièges à éviter")
    for x in d["pieges"]:
        p = doc.add_paragraph(); runs(p, "• "); runs(p, x)

    m = d["methode"]
    h2("5. " + m["titre"])
    p = doc.add_paragraph(); runs(p, "Sujet type : ", bold=True); runs(p, m["sujet"])
    for i, x in enumerate(m["etapes"]):
        p = doc.add_paragraph(); runs(p, f"{i+1}. "); runs(p, x)
    p = doc.add_paragraph(); runs(p, "✘ Trop faible : ", bold=True, color=RGBColor(0xC0, 0x39, 0x2B)); runs(p, m["faible"]); runs(p, " → " + m["pourquoiFaible"], italic=True)
    p = doc.add_paragraph(); runs(p, "✔ Réponse réussie : ", bold=True, color=RGBColor(0x1F, 0x8A, 0x4C)); runs(p, m["fort"])
    if m.get("bareme"):
        p = doc.add_paragraph(); runs(p, "Barème : ", bold=True); runs(p, m["bareme"])
    h2("6. Je me teste")
    for i, a in enumerate(d["autotest"]):
        p = doc.add_paragraph(); runs(p, f"{i+1}. {strip(a['q'])}")
    p = doc.add_paragraph(); runs(p, "Réponses : ", bold=True, size=Pt(fs - 1)); runs(p, " · ".join(f"{i+1}) {strip(a['r'])}" for i, a in enumerate(d["autotest"])), size=Pt(fs - 1))
    h2("7. Je suis prêt(e) si…")
    for c in d["checklist"]:
        p = doc.add_paragraph(); runs(p, "☐ " + strip(c))
    p = doc.add_paragraph(); p.paragraph_format.space_before = Pt(4)
    runs(p, "Appli de révision (cartes, quiz chrono, film animé, prof de révision) : " + BASE_URL + d["slug"] + "/", size=Pt(fs - 1))
    doc.save(path)


def docx_pages(path):
    outdir = os.path.join(SCRATCH, "docx2pdf")
    os.makedirs(outdir, exist_ok=True)
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", outdir, path], check=True,
                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    return len(PdfReader(os.path.join(outdir, os.path.basename(path)[:-5] + ".pdf")).pages)


def build_fiche_docx(d, out, qr_bytes):
    path = os.path.join(out, d["slug"] + "-fiche.docx")
    for fs in (9.5, 9, 8.5, 8):
        build_docx(d, path, qr_bytes, fs)
        n = docx_pages(path)
        if n <= 3:
            return n, fs
    raise SystemExit(f"{d['slug']}: fiche Word trop longue ({n} pages)")


# ------------------------------------------------------------------ Kahoot
def build_kahoot(d, path):
    wb = Workbook(); ws = wb.active; ws.title = "Kahoot"
    ws["B2"] = "Quiz : " + d["titre"] + " (" + d["classe"] + ")"
    ws["B2"].font = Font(bold=True, size=14)
    ws["B3"] = "Mise en forme du modèle d'import Kahoot (kahoot.com > Créer > Importer depuis un tableur)."
    ws["B4"] = "Si l'import refuse le fichier : téléchargez le modèle officiel sur kahoot.com et copiez-collez les lignes 9 et suivantes."
    heads = ["Question - max 120 characters", "Answer 1 - max 75 characters", "Answer 2 - max 75 characters",
             "Answer 3 - max 75 characters", "Answer 4 - max 75 characters",
             "Time limit (sec) – 5, 10, 20, 30, 60, 90, 120, or 240 secs", "Correct answer(s) - choose at least one"]
    for j, t in enumerate(heads):
        c = ws.cell(row=8, column=2 + j, value=t)
        c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="46178F")
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, q in enumerate(d["quiz"]):
        ch = [strip(x) for x in q["c"]]
        good = ch[q["a"]]
        others = [x for k, x in enumerate(ch) if k != q["a"]]
        pos = i % len(ch)
        ordered = others[:pos] + [good] + others[pos:]
        r = 9 + i
        qq = strip(q["q"])
        assert len(qq) <= 120, (d["slug"], qq)
        for x in ordered:
            assert len(x) <= 75, (d["slug"], x)
        ws.cell(row=r, column=1, value=i + 1)
        ws.cell(row=r, column=2, value=qq)
        for k, x in enumerate(ordered):
            ws.cell(row=r, column=3 + k, value=x)
        ws.cell(row=r, column=7, value=q.get("t", 20))
        ws.cell(row=r, column=8, value=str(pos + 1))
    for col, w in zip("ABCDEFGH", (4, 60, 34, 34, 34, 34, 14, 16)):
        ws.column_dimensions[col].width = w
    ws.row_dimensions[8].height = 45
    wb.save(path)


# ------------------------------------------------------------------ contrôle des données
REQUIRED = ["slug", "classe", "niveau", "matiere", "sequence", "titre", "question", "couleur", "examen",
            "evaluation", "essentiel", "reperes", "notions", "pieges", "quiz", "film", "methode",
            "checklist", "autotest"]


def check(d):
    errs, warns = [], []
    for k in REQUIRED:
        if k not in d:
            errs.append(f"champ obligatoire manquant : {k}")
    if errs:
        return errs, warns
    if not re.fullmatch(r"[a-z0-9]+(-[a-z0-9]+)*", d["slug"]):
        errs.append("slug : minuscules sans accents, mots séparés par des tirets")
    if not re.fullmatch(r"#[0-9a-fA-F]{6}", d["couleur"]):
        errs.append("couleur : format #rrggbb attendu")
    for i, q in enumerate(d["quiz"]):
        qq = strip(q["q"])
        if len(qq) > 120:
            errs.append(f"quiz {i+1} : question de {len(qq)} caractères (Kahoot : 120 max) → « {qq[:60]}… »")
        if not 2 <= len(q["c"]) <= 4:
            errs.append(f"quiz {i+1} : il faut 2 à 4 réponses")
        if not 0 <= q.get("a", -1) < len(q["c"]):
            errs.append(f"quiz {i+1} : index de bonne réponse 'a' invalide")
        for x in q["c"]:
            if len(strip(x)) > 75:
                errs.append(f"quiz {i+1} : réponse de {len(strip(x))} caractères (Kahoot : 75 max) → « {strip(x)[:50]}… »")
        if q.get("t", 20) not in (5, 10, 20, 30, 60, 90, 120, 240):
            errs.append(f"quiz {i+1} : temps 't' doit valoir 5, 10, 20, 30, 60, 90, 120 ou 240")
    m = d["methode"]
    for k in ("titre", "sujet", "etapes", "faible", "pourquoiFaible", "fort"):
        if k not in m:
            errs.append(f"methode.{k} manquant")
    if not any("qcm" in e for e in d["film"].get("etapes", [])):
        warns.append("film : aucune étape 'qcm' (questions pendant le film) — conseillé : 2 ou 3")
    for k, lo in (("quiz", 12), ("notions", 8), ("essentiel", 4), ("autotest", 5), ("checklist", 5)):
        if len(d[k]) < lo:
            warns.append(f"{k} : seulement {len(d[k])} éléments (habituellement ≥ {lo})")
    if not d.get("kb"):
        warns.append("kb absent : le « prof de révision » n'aura que les notions et repères")
    if d.get("film", {}).get("etapes") and any("pt" in e for e in d["film"]["etapes"]) and not d.get("carte"):
        errs.append("film : des étapes ont 'pt' mais il n'y a pas de 'carte'")
    return errs, warns


def main():
    global BASE_URL
    ap = argparse.ArgumentParser()
    ap.add_argument("data")
    ap.add_argument("--out", required=False)
    ap.add_argument("--base-url", default=BASE_URL)
    ap.add_argument("--check-only", action="store_true")
    a = ap.parse_args()
    BASE_URL = a.base_url if a.base_url.endswith("/") else a.base_url + "/"
    d = load(a.data)
    errs, warns = check(d)
    for w in warns:
        print("⚠️ ", w)
    if errs:
        for e in errs:
            print("❌", e)
        sys.exit(1)
    print("✔ données valides")
    if a.check_only:
        return
    if not a.out:
        sys.exit("--out est obligatoire pour générer")
    out = a.out
    os.makedirs(out, exist_ok=True)
    build_app(d, out)
    url = BASE_URL + d["slug"] + "/"
    qb = qr_png(url, d["couleur"])
    open(os.path.join(out, "qr-" + d["slug"] + ".png"), "wb").write(qb)
    b64 = base64.b64encode(qb).decode()
    n, fs = build_fiche_pdf(d, out, b64)
    try:
        nw, fw = build_fiche_docx(d, out, qb)
        word = f"Word {nw} p ({fw} pt)"
    except FileNotFoundError:
        build_docx(d, os.path.join(out, d["slug"] + "-fiche.docx"), qb, 8.5)
        word = "Word généré (LibreOffice absent : nombre de pages non vérifié)"
    build_kahoot(d, os.path.join(out, d["slug"] + "-kahoot.xlsx"))
    print(f"{d['slug']}: PDF {n} p ({fs} pt) · {word} · quiz {len(d['quiz'])} q · "
          f"cartes {len(d['notions']) + len(d.get('cartes', []))} · QR → {url}")


if __name__ == "__main__":
    main()
