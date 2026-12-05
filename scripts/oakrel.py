"""Funções comuns dos relatórios mensais da OAK (template = relatório da Braga)."""
import copy, re
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.text.text import _Paragraph
from pptx.oxml.ns import qn
from PIL import Image

BLUE, GRAY, INK = "1B6FEA", "6B7285", "0B0F1A"
MANUAL = "PREENCHER MANUALMENTE OU APAGAR ESTE TÓPICO"


def num(v, d=0):
    return f"{v:,.{d}f}".replace(",", "X").replace(".", ",").replace("X", ".")
# moeda do relatório (a da loja do cliente; Pacifiq = EUR). set_currency() no começo do montador.
CUR = {"code": "BRL", "sym": "R$"}
SYMBOLS = {"BRL": "R$", "EUR": "€", "USD": "US$", "GBP": "£"}
def set_currency(code):
    code = (code or "BRL").upper(); CUR.update(code=code, sym=SYMBOLS.get(code, code))
def brl(v): return CUR["sym"] + " " + num(v, 2)
def pct(v, d=2): return num(v, d) + "%"


def _font(size):
    from PIL import ImageFont
    for f in ("C:/Windows/Fonts/segoeui.ttf", "C:/Windows/Fonts/arial.ttf", "/System/Library/Fonts/Supplemental/Arial.ttf",
              "/Library/Fonts/Arial.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"):
        try: return ImageFont.truetype(f, size)
        except OSError: pass
    return ImageFont.load_default(size=size)


_EMOJI = re.compile("[🀀-🫿☀-➿️‍]")  # a fonte não tem emoji: sairia um quadrado


def _wrap2(d, text, font, maxw):
    """Quebra o rótulo em até 2 linhas que cabem em maxw; corta com "…" o que sobrar."""
    words, lines, cur = str(text).split(), [], ""
    for wd in words:
        t = (cur + " " + wd).strip()
        if d.textlength(t, font=font) <= maxw or not cur: cur = t
        else:
            lines.append(cur); cur = wd
            if len(lines) == 2: break
    if len(lines) < 2 and cur: lines.append(cur)
    rest = len(" ".join(lines)) < len(" ".join(words))
    last = lines[-1] if lines else ""
    if rest or d.textlength(last, font=font) > maxw:
        while (d.textlength(last + "…", font=font) > maxw) and len(last) > 1: last = last[:-1].rstrip()
        last += "…"
    lines[-1:] = [last]
    for i, ln in enumerate(lines[:-1]):
        while d.textlength(ln, font=font) > maxw and len(ln) > 1: ln = ln[:-1]
        lines[i] = ln
    return lines[:2]


def bar_chart(path, labels, values, fmt, w=1640, h=1005):
    """Barras horizontais (rótulo, barra azul, valor) num PNG branco, para os slides que eram print.
    Passe w e h na proporção da caixa do slide: put_image corta o que não couber."""
    from PIL import Image, ImageDraw
    img = Image.new("RGB", (w, h), "white"); d = ImageDraw.Draw(img)
    n = max(len(labels), 1)
    rowh = (h - 20) / n
    font = _font(max(18, min(36, int(rowh * 0.30))))
    lh = font.size * 1.15
    labw, pad = int(w * 0.40), 20
    valw = int(max([d.textlength(fmt(v), font=font) for v in values] or [0])) + 30
    maxv = max(values) if values and max(values) > 0 else 1
    for i, (lb, v) in enumerate(zip(labels, values)):
        cy = 10 + i * rowh + rowh / 2
        lines = _wrap2(d, _EMOJI.sub("", str(lb)).strip() or str(lb), font, labw - pad - 12)
        y0 = cy - lh * (len(lines) - 1) / 2
        for k, ln in enumerate(lines):
            d.text((12, y0 + k * lh), ln, fill="#0B0F1A", font=font, anchor="lm")
        bw = max(6, (w - labw - valw - pad) * v / maxv)
        bh = min(rowh * 0.2, 22)
        d.rounded_rectangle([labw, cy - bh, labw + bw, cy + bh], radius=8, fill="#1B6FEA")
        d.text((labw + bw + 14, cy), fmt(v), fill="#0B0F1A", font=font, anchor="lm")
    img.save(path)
    return path


class Deck:
    def __init__(self, prs):
        self.prs = prs
        self.slides = list(prs.slides)

    def S(self, n): return self.slides[n - 1]

    @staticmethod
    def shp(slide, sid):
        for sh in slide.shapes:
            if sh.shape_id == sid: return sh
        raise KeyError(sid)

    def set_text(self, slide, sid, text, color=None):
        sh = self.shp(slide, sid); tf = sh.text_frame
        parts = text if isinstance(text, tuple) else (text,)
        p0 = tf.paragraphs[0]
        for p in tf.paragraphs[1:]: p._p.getparent().remove(p._p)
        runs = p0.runs
        if len(parts) > 1:
            for r, t in zip(runs, parts): r.text = t
            for r in runs[len(parts):]: r._r.getparent().remove(r._r)
        else:
            lines = parts[0].split("\n")
            runs[0].text = lines[0]
            for r in runs[1:]: r._r.getparent().remove(r._r)
            for ln in lines[1:]:
                np_ = copy.deepcopy(p0._p); tf._txBody.append(np_); _Paragraph(np_, tf).runs[0].text = ln
        if color:
            for p in tf.paragraphs:
                for r in p.runs: r.font.color.rgb = RGBColor.from_string(color)
        return sh

    def replace_exact(self, slide, old, new):
        """Troca o texto de toda forma cujo texto é exatamente `old`."""
        for sh in slide.shapes:
            if sh.has_text_frame and sh.text_frame.text.strip() == old:
                self.set_text(slide, sh.shape_id, new)

    def blank_values(self, slide, keep=()):
        """Troca números (R$, %, contagens) por '—'; mantém rótulos como 18-24 e 65+."""
        val = re.compile(r"^[+−\-]?\s*(R\$\s*)?[\d.,]+\s*(%|p\.p\.)?(\s*\([\d.,]+%\))?$|^\d+\s+[\d.,]+%$")
        for sh in list(slide.shapes):
            if sh.shape_id in keep or not sh.has_text_frame: continue
            t = sh.text_frame.text.strip()
            if re.fullmatch(r"\d+-\d+|\d+\+", t): continue  # faixas de idade
            if val.match(t):
                self.set_text(slide, sh.shape_id, "R$ —" if t.startswith("R$") else "—")

    def widen_right(self, slide, sid, w):
        sh = self.shp(slide, sid); right = sh.left + sh.width; sh.left = Emu(right - w); sh.width = Emu(w)

    def center_full(self, slide, sid, left=1000000, width=10192000):
        sh = self.shp(slide, sid); sh.left, sh.width = Emu(left), Emu(width)
        for p in sh.text_frame.paragraphs: p.alignment = PP_ALIGN.CENTER

    def fit_to(self, slide, sid, card_sid):
        sh, c = self.shp(slide, sid), self.shp(slide, card_sid); sh.left, sh.width = c.left, c.width
        for p in sh.text_frame.paragraphs: p.alignment = PP_ALIGN.CENTER

    def clone(self, slide, sid):
        """Cópia de uma forma no mesmo slide (id novo), para repetir um card do template."""
        el = copy.deepcopy(self.shp(slide, sid)._element)
        nid = max(sh.shape_id for sh in slide.shapes) + 1
        el.find(".//" + qn("p:cNvPr")).set("id", str(nid))
        slide.shapes._spTree.append(el)
        return self.shp(slide, nid)

    def delete(self, slide, *sids):
        for sid in sids:
            el = self.shp(slide, sid)._element; el.getparent().remove(el)

    def chips(self, slide, items, center=6096000, gap=107950, start=None):
        ws = [(98000 if t.isupper() else 78000) * len(t) + 300000 for _, t in items]
        x = start if start is not None else center - (sum(ws) + gap * (len(items) - 1)) // 2
        for (sid, t), w in zip(items, ws):
            self.set_text(slide, sid, t); sh = self.shp(slide, sid); sh.left, sh.width = Emu(x), Emu(w); x += w + gap

    def put_image(self, slide, sid, path):
        pic = self.shp(slide, sid); _, rId = pic.part.get_or_add_image_part(path)
        pic._element.blipFill.blip.rEmbed = rId
        w, h = Image.open(path).size; box, r = pic.width / pic.height, w / h
        pic.crop_left = pic.crop_right = pic.crop_top = pic.crop_bottom = 0
        if r > box: pic.crop_left = pic.crop_right = (1 - box / r) / 2
        else: pic.crop_top = pic.crop_bottom = (1 - r / box) / 2
        return pic

    def tag(self, slide, text=MANUAL, x=1900000, y=318000):
        """Etiqueta azul no topo do slide: o que o time precisa preencher."""
        w = 70000 * len(text) + 420000
        s = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Emu(x), Emu(y), Emu(w), Emu(262000))
        s.adjustments[0] = 0.5
        s.fill.solid(); s.fill.fore_color.rgb = RGBColor.from_string(BLUE); s.line.fill.background()
        s.shadow.inherit = False
        tf = s.text_frame; tf.margin_left = tf.margin_right = Emu(110000); tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE; tf.word_wrap = False
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = text
        r.font.size = Pt(8); r.font.bold = True; r.font.name = "Figtree"; r.font.color.rgb = RGBColor.from_string("FFFFFF")
        return s

    def note(self, slide, x, y, w, h, text, size=12, color=GRAY):
        tb = slide.shapes.add_textbox(Emu(x), Emu(y), Emu(w), Emu(h))
        tf = tb.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER
        r = p.add_run(); r.text = text; r.font.size = Pt(size); r.font.name = "Figtree"
        r.font.color.rgb = RGBColor.from_string(color)
        return tb

    def duplicate(self, src):
        prs = self.prs
        new = prs.slides.add_slide(src.slide_layout)
        for sh in list(new.shapes): sh._element.getparent().remove(sh._element)
        rmap = {}
        for rId, rel in src.part.rels.items():
            if rel.reltype.endswith("/slideLayout") or rel.reltype.endswith("/notesSlide"): continue
            rmap[rId] = (new.part.relate_to(rel.target_ref, rel.reltype, is_external=True) if rel.is_external
                         else new.part.relate_to(rel._target, rel.reltype))
        tree = new.shapes._spTree
        for el in list(src.shapes._spTree)[2:]:
            el2 = copy.deepcopy(el)
            for node in el2.iter():
                for attr in (qn("r:embed"), qn("r:link"), qn("r:id")):
                    if node.get(attr) in rmap: node.set(attr, rmap[node.get(attr)])
            tree.append(el2)
        return new

    def order(self, slides_in_order):
        prs = self.prs; lst = prs.slides._sldIdLst; ids = list(lst)
        by = {id(sl): el for sl, el in zip(prs.slides, ids)}
        keep = [by[id(x)] for x in slides_in_order]
        for el in ids: lst.remove(el)
        for el in keep: lst.append(el)
        for el in ids:
            if el not in keep: prs.part.drop_rel(el.rId)


# ---------- legenda dos criativos (módulo meta_place) ----------
PLATFORM = {"instagram": "Instagram", "facebook": "Facebook", "messenger": "Messenger",
            "audience_network": "Audience Network", "threads": "Threads"}
def _position(p):
    p = p.lower()
    if "reels" in p: return "Reels"
    if "stor" in p: return "Stories"
    if p in ("feed", "facebook_profile_feed", "instagram_profile_feed"): return "Feed"
    if "explore" in p: return "Explorar"
    if "video" in p: return "Vídeo"
    if p == "marketplace": return "Marketplace"
    if "search" in p: return "Busca"
    return None

def _join(items):
    return items[0] if len(items) == 1 else ", ".join(items[:-1]) + " e " + items[-1]

def placement_label(rows, result_key):
    """rows: [{platform, position, result, impressions}] de um anúncio no mês.
    Usa os posicionamentos que tiveram resultado; sem resultado, os com 15%+ das impressões."""
    used = [r for r in rows if (r.get(result_key) or 0) > 0]
    if not used:
        tot = sum(r.get("impressions") or 0 for r in rows) or 1
        used = [r for r in rows if (r.get("impressions") or 0) / tot >= 0.15]
    plat, pos = {}, {}
    for r in used:
        w = (r.get(result_key) or 0) * 1e6 + (r.get("impressions") or 0)
        p = PLATFORM.get(r["platform"], r["platform"].title()); plat[p] = plat.get(p, 0) + w
        q = _position(r["position"])
        if q: pos[q] = pos.get(q, 0) + w
    order = lambda d: [k for k, _ in sorted(d.items(), key=lambda kv: -kv[1])]
    return f"{_join(order(plat))} · {_join(order(pos))}" if plat and pos else ""


# ---------- tabela do comparativo (slide 5 do template) com N linhas ----------
COMP_LABELS = [132, 137, 142, 147, 152, 157, 162, 167]  # rótulo de cada linha; a linha da linha é rótulo-1
COMP_TOP0, COMP_STEP, COMP_BOTTOM = 2171452, 476250, 6450000

def comparison_rows(deck, slide, n):
    """Deixa o slide de comparativo com n linhas (1..11) e devolve os ids dos rótulos.
    Cada linha = divisória (L-1), rótulo (L), mês anterior (L+1), mês (L+2), variação (L+3)."""
    n = max(1, min(11, n))
    tree = slide.shapes._spTree
    labels = list(COMP_LABELS)
    if n > len(labels):
        src = [deck.shp(slide, sid)._element for sid in range(166, 171)]
        next_id = max(sh.shape_id for sh in slide.shapes) + 1
        for _ in range(n - len(labels)):
            base = next_id
            for k, el in enumerate(src):
                el2 = copy.deepcopy(el)
                el2.find(".//" + qn("p:cNvPr")).set("id", str(base + k))
                tree.append(el2)
            labels.append(base + 1)
            next_id += 5
    for lab in labels[n:]:
        deck.delete(slide, lab - 1, lab, lab + 1, lab + 2, lab + 3)
    labels = labels[:n]
    step = min(COMP_STEP, (COMP_BOTTOM - COMP_TOP0) // n)
    ref = {k: deck.shp(slide, 132 + k).top - COMP_TOP0 for k in range(-1, 4)}  # deslocamento de cada peça
    for i, lab in enumerate(labels):
        for k in range(-1, 4):
            deck.shp(slide, lab + k).top = Emu(COMP_TOP0 + i * step + ref[k])
    return labels
