#!/usr/bin/env python3
"""Génère un site statique (HTML/CSS/JS purs) à partir du livret PowerPoint."""
import hashlib, html, json, os, re, shutil, sys
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR

_DEFAULT_SRC = "/mnt/vibefs/uploads/4d845356-4609-43ab-8819-d8f7e0e48ab5/zm5wI1y3-150722 livret broderie sans bords def.pptx"
SRC = sys.argv[1] if len(sys.argv) > 1 else os.environ.get("PPTX_SRC", _DEFAULT_SRC)
OUT = sys.argv[2] if len(sys.argv) > 2 else os.environ.get("SITE_OUT", "/workspace/site")
IMG = os.path.join(OUT, "images")

PAGE_PT = 612.4  # largeur de page en points (8.505 in)

CHAPTERS = [
    (7,  "Préface & Introduction"),
    (9,  "Les premiers pas"),
    (15, "L'innovation"),
    (19, "Les intervenants avant 1914"),
    (20, "La belle époque"),
    (23, "1909, l'exposition internationale de Nancy"),
    (26, "Sainte Cécile, patronne des brodeurs"),
    (28, "La mode avant la Grande Guerre"),
    (29, "Les villages du Lunévillois"),
    (33, "Le long du LBB"),
    (39, "La vallée de la Meurthe"),
    (45, "La vallée du Sânon"),
    (49, "Le Saintois"),
    (53, "La Grande Guerre"),
    (59, "Les années « folles »"),
    (61, "L'école d'apprentissage (1924)"),
    (63, "Le LBB favorise l'essor de la broderie"),
    (67, "L'après Seconde Guerre mondiale"),
    (71, "Histoire de brodeuses"),
    (77, "Vuillaume à Diarville"),
    (81, "Françoise Goniche, Meilleur Ouvrier de France"),
    (84, "Le Lycée Paul Lapie"),
    (86, "Le conservatoire des broderies"),
    (88, "Jean Scherbeck & Gilles Fabre"),
    (90, "Véronique Fabre, une broderie créative"),
    (94, "Fournitures de rêve"),
    (96, "Les trésors d'une vieille armoire lorraine"),
    (99, "Souvenirs, souvenirs !"),
    (102,"Les dernières brodeuses d'Einville"),
    (104,"Bibliographie"),
]

HOOKS = {
    7:   "Tout le monde connaît les stars. Mais qui connaît le nom des brodeuses ?",
    9:   "L'histoire commence en Égypte et à Rome… et arrive à Lunéville au XVIIe siècle.",
    15:  "Une idée de génie : poser les perles au crochet. Ferry devient la première entreprise de la ville.",
    19:  "Le « cosson » ? En lorrain, c'est le ramasseur d'œufs… qui collecte aussi les broderies !",
    20:  "700 ouvrières en atelier, des milliers à domicile : Lunéville brode pour toute l'Europe.",
    23:  "Une médaille d'or à l'exposition de Nancy… et une faillite deux ans plus tard.",
    26:  "La patronne des brodeurs ne brode pas des perles : elle brode de la musique !",
    28:  "Sur scène, la star Arlette Dorgère fait rêver Paris… en perles de Lunéville.",
    29:  "Personne n'a signé leurs broderies. Mais les cartes postales ont gardé leurs visages.",
    33:  "Le petit train siffle, et dans les villages du LBB, les métiers sortent devant les maisons.",
    39:  "Trois métiers alignés près de la fontaine — et tout le village en habits du dimanche.",
    45:  "Les frères Carabin surprennent les brodeuses partout : devant les bûches, dans la rue, à l'atelier.",
    49:  "À Diarville, on choisit : perles ou dentelle ?",
    53:  "« Je brodais des perles… j'entends du bruit dans la rue, je sors vite… »",
    59:  "200 fabricants dans le département, 60 à Lunéville : même les taxes américaines ne les arrêtent pas.",
    61:  "Les entreprises réclament des brodeuses habiles. Alors un industriel finance une école.",
    63:  "Alfred pose les voies, Germaine est chef de gare : le Tacot fait vivre les villages.",
    67:  "La broderie blanche s'éteint… mais la broderie perlée relève la tête.",
    71:  "La Lucette court chez sa sœur Gaby, le « dépôt Bacus » du village.",
    77:  "Constant vend du vin ET de la broderie : le même chariot livrait les deux !",
    81:  "À 20 ans, elle crée sa maison… qui devient la concurrente de son ancien patron !",
    84:  "1947 : tout s'est arrêté, mais une seule formation repart — la broderie perlée.",
    86:  "L'activité qui faisait vivre toute une région risquait de disparaître. Le château des Lumières l'a rattrapée.",
    88:  "Les « mâmiches » de Scherbeck, perleuses devenues dessins puis tableaux.",
    90:  "Sans emploi, elle apprend la broderie… et Bacus l'engage sur-le-champ.",
    94:  "Jais en 1879, paillette en 1891, opaline en 1905 : trois trouvailles qui ont changé les robes.",
    96:  "Une armoire oubliée dans un grenier… et des tiroirs pleins de perles.",
    99:  "Elles racontent : la guerre, les ateliers, la robe perlée de leur grande sœur.",
    102: "« J'ai commencé à 14 ans. Au début, j'ai détesté ce métier ! »",
    104: "Des listes de recensements de 1836 à 1936 : c'est là que les brodeuses retrouvent leur nom.",
}

os.makedirs(IMG, exist_ok=True)

# --- textes simplifiés (réécriture "lisible par un enfant") -----------------
THRESHOLD = 100
USE_SIMPLIFIED = True
REPL = {}
if USE_SIMPLIFIED:
    for _fn in ("simplified_A.json", "simplified_B.json", "simplified_C.json", "simplified_D.json"):
        _p = os.path.join(os.path.dirname(os.path.abspath(__file__)), _fn)
        if os.path.exists(_p):
            for _pg, _lst in json.load(open(_p)).items():
                REPL.setdefault(_pg, []).extend(_lst)
CUR_PAGE = [None]
warn_missing, warn_leftover = [], []

prs = Presentation(SRC)
W, H = prs.slide_width, prs.slide_height

media = {}   # sha1 -> filename

def save_image(pic):
    """Enregistre l'image (dédupliquée, redimensionnée et recompressée)."""
    from io import BytesIO
    from PIL import Image
    try:
        blob = pic.image.blob
        im = Image.open(BytesIO(blob))
        im.load()
    except Exception:
        return None
    h = hashlib.sha1(blob).hexdigest()[:12]
    fn = f"img-{h}.jpg"
    path = os.path.join(IMG, fn)
    if not os.path.exists(path):
        if im.mode != "RGB":
            im = im.convert("RGB")
        max_side = 1100
        scale = min(1.0, max_side / max(im.size))
        if scale < 1.0:
            im = im.resize((round(im.width * scale), round(im.height * scale)), Image.LANCZOS)
        im.save(path, "JPEG", quality=82, optimize=True, progressive=True)
    return fn

FONT_MAP = {
    "Times New Roman": "'Times New Roman',Times,serif",
    "Arial": "Arial,Helvetica,sans-serif",
    "Calibri": "Calibri,'Segoe UI',Arial,sans-serif",
    "Book Antiqua": "'Book Antiqua','Palatino Linotype',Palatino,Georgia,serif",
}

def font_family(name):
    if not name or name == "Wingdings 3":
        return None
    return FONT_MAP.get(name, "'" + name.replace("'", "") + "',sans-serif")

def run_css(run):
    f = run.font
    styles = []
    fam = font_family(f.name)
    if fam:
        styles.append(f"font-family:{fam}")
    if f.size:
        styles.append(f"font-size:{f.size.pt / PAGE_PT * 100:.2f}cqw")
    if f.bold:
        styles.append("font-weight:700")
    if f.italic:
        styles.append("font-style:italic")
    try:
        if f.color and f.color.type is not None and str(f.color.type) == "MSO_COLOR_TYPE.RGB (1)":
            styles.append(f"color:#{f.color.rgb}")
    except Exception:
        pass
    return ";".join(styles)

def esc(t):
    return html.escape(t, quote=False).replace("\x0b", "<br>")

def text_html(tf):
    out = []
    for para in tf.paragraphs:
        align = None
        try:
            if para.alignment is not None:
                a = str(para.alignment)
                if "CENTER" in a: align = "center"
                elif "RIGHT" in a: align = "right"
                elif "JUSTIFY" in a: align = "justify"
        except Exception:
            pass
        sizes = [r.font.size.pt for r in para.runs if r.font.size]
        default_sz = max(sizes) if sizes else 11
        style = ""
        if align:
            style += f"text-align:{align};"
        style += f"font-size:{default_sz / PAGE_PT * 100:.2f}cqw;"
        para_fam = font_family(para.font.name) or next(
            (font_family(r.font.name) for r in para.runs if r.font.name), None)
        if para_fam:
            style += f"font-family:{para_fam};"
        full = "".join(r.text for r in para.runs)
        if len(full) > THRESHOLD:
            queue = REPL.get(CUR_PAGE[0])
            if queue:
                rep = queue.pop(0)
                out.append(f'<p style="{style}">{esc(rep)}</p>')
                continue
            warn_missing.append((CUR_PAGE[0], full[:60]))
            inner = ""
            for r in para.runs:
                inner += f'<span style="{run_css(r)}">{esc(r.text)}</span>'
            out.append(f'<p style="{style}">{inner}</p>')
            continue
        inner = ""
        for r in para.runs:
            inner += f'<span style="{run_css(r)}">{esc(r.text)}</span>'
        if not inner:
            inner = "&nbsp;"
        out.append(f'<p style="{style}">{inner}</p>')
    return "".join(out)

def walk(shapes, ox, oy, sx, sy, acc):
    """ox,oy : origine (EMU) ; sx,sy : échelles à appliquer."""
    for sh in shapes:
        st = sh.shape_type
        if st == MSO_SHAPE_TYPE.GROUP:
            el = sh._element
            xfrm = el.find(".//{http://schemas.openxmlformats.org/drawingml/2006/main}xfrm")
            choff = xfrm.find("{http://schemas.openxmlformats.org/drawingml/2006/main}chOff")
            chext = xfrm.find("{http://schemas.openxmlformats.org/drawingml/2006/main}chExt")
            gx, gy, gw, gh = sh.left, sh.top, sh.width, sh.height
            nsx = gw / int(chext.get("cx")) * sx
            nsy = gh / int(chext.get("cy")) * sy
            nox = ox + (gx - ox) / sx - int(choff.get("x")) * (nsx / sx) * 0  # simplifié ci-dessous
            nox = gx - int(choff.get("x")) * nsx
            noy = gy - int(choff.get("y")) * nsy
            walk(sh.shapes, nox, noy, nsx, nsy, acc)
            continue
        try:
            l = ox + sh.left * sx
            t = oy + sh.top * sy
            w = sh.width * sx
            h = sh.height * sy
        except Exception:
            continue
        if l is None:
            continue
        if st == MSO_SHAPE_TYPE.PICTURE:
            fn = save_image(sh)
            if not fn:
                continue
            rot = sh.rotation or 0
            tr = f" transform:rotate({rot}deg);" if rot else ""
            acc.append(
                f'<div class="el" style="left:{l/W*100:.3f}%;top:{t/H*100:.3f}%;'
                f'width:{w/W*100:.3f}%;height:{h/H*100:.3f}%;{tr}">'
                f'<img src="images/{fn}" alt="" loading="lazy" decoding="async"></div>'
            )
        elif getattr(sh, "has_text_frame", False) and sh.text_frame.text.strip():
            va = ""
            try:
                if sh.text_frame.vertical_anchor == MSO_ANCHOR.MIDDLE:
                    va = "display:flex;flex-direction:column;justify-content:center;"
            except Exception:
                pass
            rot = sh.rotation or 0
            tr = f"transform:rotate({rot}deg);" if rot else ""
            acc.append(
                f'<div class="el txt" style="left:{l/W*100:.3f}%;top:{t/H*100:.3f}%;'
                f'width:{w/W*100:.3f}%;height:{h/H*100:.3f}%;{va}{tr}">{text_html(sh.text_frame)}</div>'
            )

pages = []
for i, slide in enumerate(prs.slides, 1):
    CUR_PAGE[0] = str(i)
    acc = []
    walk(slide.shapes, 0, 0, 1.0, 1.0, acc)
    pages.append({"n": i, "html": "\n".join(acc)})

EXCLUDE_PAGES = {1, 2, 3, 4, 6}  # pages blanches (1-2), titre (3), copyright (4) et remerciements (6) retirées
_renum = {}
_n = 0
for _p in pages:
    if _p["n"] not in EXCLUDE_PAGES:
        _n += 1
        _renum[_p["n"]] = _n

if USE_SIMPLIFIED:
    for pg, queue in REPL.items():
        if queue:
            warn_leftover.append((pg, len(queue)))
    _base = os.path.dirname(os.path.abspath(__file__))
    planned = 0
    for f in ("simplified_A.json", "simplified_B.json", "simplified_C.json", "simplified_D.json"):
        _p = os.path.join(_base, f)
        if os.path.exists(_p):
            planned += sum(len(v) for v in json.load(open(_p)).values())
    consumed = planned - sum(n for _, n in warn_leftover)
    print(f"Textes simplifiés : {consumed}/{planned} remplacements appliqués.")
    if warn_missing:
        print("ATTENTION paragraphes longs sans remplacement :")
        for pg, t in warn_missing:
            print(f"  page {pg}: {t}...")
    if warn_leftover:
        print("ATTENTION remplacements non consommés :")
        for pg, n in warn_leftover:
            print(f"  page {pg}: {n} restant(s)")
    if not warn_missing and not warn_leftover:
        print("Tous les remplacements ont été appliqués.")
else:
    print("Textes originaux (simplification désactivée).")

ch_by_page = {n: t for n, t in CHAPTERS}
def chapter_for(n):
    cur = None
    for cn, ct in CHAPTERS:
        if cn <= n:
            cur = (cn, ct)
    return cur

# ---------------------------------------------------------------- CSS
CSS = r"""
:root{
  --lin:#ebe1cb; --papier:#fdfaf3; --encre:#26313d;
  --or:#96762c; --perle:#c2a04a; --ligne:#dcd1b8; --sourd:#6f6656;
}
*{box-sizing:border-box;margin:0;padding:0}
html{scroll-behavior:smooth}
body{
  font-family:Georgia,'Times New Roman',serif;
  background:var(--lin);color:var(--encre);
  background-image:radial-gradient(circle at 15% 8%,rgba(255,255,255,.5) 0%,transparent 45%),
                   radial-gradient(circle at 88% 92%,rgba(150,118,44,.10) 0%,transparent 45%);
  min-height:100vh;
}
a{color:var(--or)}
a:focus-visible{outline:2px solid var(--or);outline-offset:2px;border-radius:2px}
::selection{background:var(--perle);color:#fff}
@media (prefers-reduced-motion:reduce){html{scroll-behavior:auto}}

/* ---------- fil de perles ---------- */
.perles{
  width:min(56vw,300px);height:14px;margin:1.4rem auto;
  background-image:linear-gradient(var(--ligne),var(--ligne)),
    radial-gradient(circle 3px at 50% 50%,var(--perle) 88%,transparent 96%);
  background-size:100% 1px,18px 14px;
  background-position:0 center,0 center;
  background-repeat:no-repeat,repeat-x;
}

/* ---------- accueil ---------- */
.hero{max-width:900px;margin:0 auto;padding:3.6rem 1.2rem .6rem;text-align:center}
.hero h1{font-size:clamp(2rem,5vw,3.3rem);font-weight:500;font-variant:small-caps;
  letter-spacing:.03em;line-height:1.14}
.hero .sub{color:var(--sourd);font-style:italic;margin:.9rem 0 0;font-size:1.12rem}
.hero p.lead{max-width:43rem;margin:0 auto;line-height:1.7;font-size:1.04rem;text-align:left}
.cta{display:inline-block;margin-top:1.6rem;background:var(--or);color:#fff;text-decoration:none;
  padding:.75rem 2.2rem;border-radius:2rem;letter-spacing:.04em;font-size:1.03rem}
.cta:hover{background:#7c6123}
.toc{max-width:800px;margin:2.6rem auto 3.6rem;padding:0 1.2rem}
.toc h2{font-weight:500;font-variant:small-caps;letter-spacing:.14em;text-align:center;
  color:var(--or);font-size:1.32rem;margin-bottom:0}
.toc .perles{width:130px;margin:.3rem auto 1.5rem}
.toc ol{list-style:none;columns:2;column-gap:2.8rem}
@media(max-width:640px){.toc ol{columns:1}}
.toc li{padding:.55rem .1rem;break-inside:avoid;border-bottom:1px dotted var(--ligne)}
.toc a{text-decoration:none;display:flex;justify-content:space-between;gap:1rem;align-items:baseline}
.toc .t{color:var(--encre)}
.toc a:hover .t{color:var(--or);text-decoration:underline}
.toc .p{color:var(--or);font-size:.85rem;font-variant:small-caps;letter-spacing:.05em;white-space:nowrap}
.toc .hook{font-size:.86rem;font-style:italic;color:var(--sourd);margin-top:.2rem;line-height:1.45}

/* ---------- pages du livret ---------- */
.stage{display:flex;flex-direction:column;align-items:center;padding:1rem 1rem 4rem}
.sheet{display:flex;flex-direction:column;align-items:center;margin:2.4rem 0}
.page{
  position:relative;width:min(94vw,760px);aspect-ratio:1/1;
  background:var(--papier);border:1px solid var(--ligne);border-radius:3px;
  box-shadow:0 1px 2px rgba(38,49,61,.08),0 16px 36px rgba(38,49,61,.13);
  container-type:inline-size;overflow:hidden;
}
.page .el{position:absolute;overflow:hidden}
.page .el img{width:100%;height:100%;object-fit:fill;display:block}
.page .txt{padding:.4cqw;line-height:1.22;overflow:visible;
  font-family:'Book Antiqua','Palatino Linotype',Palatino,Georgia,serif;
  hyphens:auto;-webkit-hyphens:auto}
.page .txt p{margin:0}
.pagenum{
  text-align:center;color:var(--sourd);font-size:.88rem;margin-top:.75rem;
  font-variant:small-caps;letter-spacing:.1em;
}
.pagenum a{color:var(--sourd);text-decoration:none;font-size:.78rem;margin-left:.5rem}
.pagenum a:hover{color:var(--or)}
.chapter-tag{
  display:inline-block;margin:0 auto .9rem;color:var(--or);
  border-bottom:1px solid var(--perle);padding:0 .4rem .15rem;
  font-variant:small-caps;letter-spacing:.12em;font-size:.98rem;
}
footer{max-width:880px;margin:0 auto;padding:1.6rem 1.2rem 3rem;text-align:center;color:var(--sourd);font-size:.9rem}
footer .perles{width:140px;margin:0 auto 1.3rem}
"""

# ---------------------------------------------------------------- HTML : accueil
toc_items = "\n".join(
    f'<li><a href="#page-{_renum[n]}"><span class="t">{html.escape(t)}</span>'
    f'<span class="p">p. {_renum[n]}</span></a>'
    f'<div class="hook">{html.escape(HOOKS[n])}</div></li>'
    for n, t in CHAPTERS if n in HOOKS
)
index_html = f"""<!DOCTYPE html>
<html lang="fr">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<title>La broderie perlée dans le Lunévillois et le Saintois — Marc Gabriel</title>
<meta name="description" content="Site de présentation du livret « La broderie perlée dans le Lunévillois et le Saintois » de Marc Gabriel (2015).">
<style>/*__CSS__*/</style>
</head>
<body>
<header class="hero" id="sommaire">
  <h1>La broderie perlée<br>dans le Lunévillois et le Saintois</h1>
  <p class="sub">Marc Gabriel — préface de Jean-Pierre Carciofi — 2015</p>
  <div class="perles" aria-hidden="true"></div>
  <p class="lead">Il y a un siècle, dans les villages autour de Lunéville, des générations de femmes
  ont brodé des perles sur la soie et le tulle. Leurs robes habillaient les élégantes de Paris,
  d'Angleterre et bien plus loin.<br>
  Mais presque aucun de ces vêtements ne portait leur nom&nbsp;: les brodeuses restaient invisibles.
  Alors Marc Gabriel est parti à leur recherche. Dans ces pages, on croise les ateliers qui ont fait
  la fortune de la ville, la guerre de 1914 où il a fallu chercher dans l'armée les hommes qui
  savaient dessiner, le petit train qui reliait les villages, puis les dernières brodeuses — celles
  qui racontent.<br>
  Ce qu'il reste de ces femmes&nbsp;? Des boîtes de perles, des robes de bal… et ce livre.</p>
  <a class="cta" href="#page-1">Lire le livret</a>
</header>
<nav class="toc" aria-label="Sommaire">
  <h2>Sommaire</h2>
  <ol>
{toc_items}
  </ol>
</nav>
<footer>
  <div class="perles" aria-hidden="true"></div>
  © Marc Gabriel, 2015 — ISBN 978-2-9537068-6-4.<br>
  Textes simplifiés pour les jeunes lecteurs — version originale © Marc Gabriel.<br>
  Site réalisé en HTML/CSS statiques d'après le livret original.
</footer>
</body>
</html>""".replace("/*__CSS__*/", CSS)

# ---------------------------------------------------------------- HTML : pages en continu
EXCLUDE_PAGES = {1, 2, 3, 4, 6}  # pages blanches (1-2), titre (3), copyright (4) et remerciements (6) retirées
sheets = []
for p in pages:
    if p["n"] in EXCLUDE_PAGES:
        continue
    nn = _renum[p["n"]]
    ch = chapter_for(p["n"])
    tag = f'<div class="chapter-tag">{html.escape(ch[1])}</div>' if ch and ch[0] == p["n"] else ""
    sheets.append(
        f'<div class="sheet" id="page-{nn}">\n'
        f'{tag}<section class="page" aria-label="Page {nn}">\n{p["html"]}\n</section>\n'
        f'<div class="pagenum">— {nn} — <a href="#sommaire">↑ sommaire</a></div>\n</div>'
    )

index_html = index_html.replace(
    "</nav>\n<footer>",
    "</nav>\n<main class=\"stage\">\n" + "\n".join(sheets) + "\n</main>\n<footer>"
)

os.makedirs(OUT, exist_ok=True)
with open(os.path.join(OUT, "index.html"), "w") as f: f.write(index_html)
print("Site généré dans", OUT, "-", len(pages), "pages en une seule page HTML continue,", len(os.listdir(IMG)), "images")
