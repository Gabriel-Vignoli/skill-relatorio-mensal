"""Montador único do relatório mensal da OAK.

Uso:
  python relatorio.py <slug do cliente> [AAAA-MM] [--saida pasta] [--json arquivo]

Busca os dados em https://dash.oakagencia.com.br/api/report com a chave pessoal (~/.oak/report-key.txt,
variável OAK_REPORT_KEY ou arquivo em OAK_REPORT_KEY_FILE) e monta o .pptx no design da Braga, com o
perfil do cliente que vem do dash (campo "profile"): modelo "ecommerce" ou "local". O template também
vem do dash (/api/report/template, guardado em ~/.oak/cache/). O que o cliente tem mas o
dash não traz vira slide com a etiqueta "PREENCHER MANUALMENTE". Saída: o .pptx e um
<arquivo>.pendencias.json com a lista do que falta preencher.
"""
import argparse, copy, json, os, re, subprocess, sys, tempfile, urllib.error, urllib.request
from pathlib import Path

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Emu, Pt
from pptx.enum.text import PP_ALIGN

import oakrel
from oakrel import BLUE, GRAY, INK, MANUAL, Deck, bar_chart, brl, comparison_rows, num, pct, placement_label

HERE = Path(__file__).resolve().parent
# na pasta do projeto (perfis.json e template/ ao lado) usa os arquivos locais; na skill pública, o
# perfil e o template vêm do dash
ROOT = HERE if (HERE / "perfis.json").exists() else HERE.parent
LOCAL_TEMPLATE = next((p for p in (ROOT / "assets" / "oak-relatorio-template.pptx",
                                   ROOT / "template" / "oak-relatorio-braga-template.pptx") if p.exists()), None)
DEFAULT_KEY_FILE = Path.home() / ".oak" / "report-key.txt"
CACHE = Path.home() / ".oak" / "cache"
API = os.environ.get("OAK_REPORT_URL", "https://dash.oakagencia.com.br/api/report")
MESES = ["janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto", "setembro",
         "outubro", "novembro", "dezembro"]
PAID = {"Paid Social", "Paid Search", "Cross-network", "Paid Shopping", "Paid Video", "Display", "Paid Other"}
RESULTS = ["actions_lead", "actions_onsite_conversion_messaging_conversation_started_7d", "actions_omni_purchase"]
# nome da conversão nos criativos (plural, singular)
UNITS = {"actions_lead": ("leads", "lead"), "actions_onsite_conversion_messaging_conversation_started_7d": ("conversas", "conversa"),
         "actions_omni_purchase": ("compras", "compra"), "actions_landing_page_view": ("visitas ao site", "visita ao site"),
         "clicks": ("cliques", "clique")}


# ---------------------------------------------------------------- dados
def load_key():
    key = os.environ.get("OAK_REPORT_KEY", "").strip()
    f = Path(os.environ.get("OAK_REPORT_KEY_FILE", "").strip() or DEFAULT_KEY_FILE)
    if not key and f.exists():
        key = f.read_text(encoding="utf-8").strip()
    if not key:
        sys.exit(f"Falta a chave de relatório: salve-a em {DEFAULT_KEY_FILE} "
                 "(ou defina OAK_REPORT_KEY / OAK_REPORT_KEY_FILE).")
    return key


def api_get(url, extra=None, not_found="não encontrado"):
    headers = {"Authorization": "Bearer " + load_key(), "User-Agent": "oak-relatorio/1", **(extra or {})}
    try:
        return urllib.request.urlopen(urllib.request.Request(url, headers=headers), timeout=60)
    except urllib.error.HTTPError as e:
        if e.code == 304:
            return None
        msg = {401: "chave inválida ou revogada (gere outra na página Skills do dash)", 404: not_found,
               429: "muitas tentativas com chave errada; espere 15 minutos"}.get(e.code, e.read().decode("utf-8", "ignore"))
        sys.exit(f"Erro {e.code} da API: {msg}")
    except urllib.error.URLError as e:
        sys.exit(f"Sem acesso ao dash ({e.reason}). Confira a internet e tente de novo.")


def fetch(slug, month):
    url = f"{API}?client={slug}" + (f"&month={month}" if month else "")
    with api_get(url, not_found=f"cliente '{slug}' não existe no dash") as r:
        return json.load(r)


def template_path():
    """Template do dash, guardado em ~/.oak/cache/ e baixado de novo só quando muda (ETag)."""
    if LOCAL_TEMPLATE and not os.environ.get("OAK_REMOTE_TEMPLATE"):
        return LOCAL_TEMPLATE
    CACHE.mkdir(parents=True, exist_ok=True)
    f, tag = CACHE / "oak-relatorio-template.pptx", CACHE / "oak-relatorio-template.etag"
    extra = {"If-None-Match": tag.read_text().strip()} if f.exists() and tag.exists() else {}
    r = api_get(API + "/template", extra)
    if r is not None:
        with r:
            tmp = f.with_suffix(".tmp"); tmp.write_bytes(r.read()); tmp.replace(f)
            tag.write_text(r.headers.get("ETag", ""))
    return f


def profile(slug, data):
    if data.get("profile"):  # perfil do dash (clients.report_profile + padrão do modelo)
        p = copy.deepcopy(data["profile"])
        p.setdefault("manual", [])
        return p
    perfis = json.loads((ROOT / "perfis.json").read_text(encoding="utf-8"))  # JSON antigo, sem perfil
    own = perfis.get(slug, {})
    modelo = own.get("modelo") or ("ecommerce" if data["client"]["type"] == "ecommerce" and data["available"]["ga4"] else "local")
    p = copy.deepcopy(perfis["_padrao_" + modelo])
    p.update(own)
    p["modelo"] = modelo
    p.setdefault("manual", [])
    return p


def download(url, dest):
    if not url: return None
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=60) as r: Path(dest).write_bytes(r.read())
        return dest
    except Exception:
        return None


def creative_image(ad, work, i):
    """Imagem do criativo; vídeo (.mp4) vira um frame do segundo 2 (precisa do imageio-ffmpeg)."""
    c = ad.get("creative") or {}
    img, thumb = c.get("img"), c.get("thumb")
    if img and (".mp4" in img.split("?")[0] or (c.get("type") or "").upper() == "VIDEO"):
        mp4 = download(img, work / f"v{i}.mp4")
        if mp4:
            try:
                import imageio_ffmpeg
                out = work / f"c{i}.jpg"
                subprocess.run([imageio_ffmpeg.get_ffmpeg_exe(), "-y", "-ss", "2", "-i", str(mp4), "-frames:v", "1",
                                "-q:v", "2", str(out)], capture_output=True, timeout=60)
                if out.exists(): return out
            except Exception:
                pass
        img = thumb
    return download(img, work / f"c{i}.jpg")


# ---------------------------------------------------------------- textos e helpers
class Ctx:
    def __init__(self, data, prof):
        self.d, self.p = data, prof
        per = data["period"]
        y, m = int(per["month"][:4]), int(per["month"][5:])
        self.mes, self.ano = MESES[m - 1], y
        self.mes_ant = MESES[int(per["prevMonth"][5:]) - 1]
        self.mes_seg = MESES[m % 12]
        self.ano_ant_curto = per["prevMonth"][2:4]
        self.pend = []  # o que fica para preencher à mão
        self.sem_variacao = {}  # fonte -> DD/MM de início, quando a variação saiu do slide

    def manual(self, onde, o_que, motivo=""):
        self.pend.append(f"{onde}: {o_que}" + (f". Por quê: {motivo}" if motivo else ""))

    def aviso(self, texto):
        self.pend.insert(0, "Atenção: " + texto)

    def first(self, mod):
        f = (self.d.get("coverage") or {}).get(mod, {}).get("first")
        return "/".join(reversed(f.split("-"))) if f else None

    def inicio(self, mod):
        """DD/MM em que a fonte começou, quando começou depois do 1º dia do mês anterior (comparação injusta)."""
        per = self.d["period"]
        f = (self.d.get("coverage") or {}).get(mod, {}).get("first")
        if not f or not (per["prevFrom"] < f <= per["to"]): return None
        return f"{f[8:10]}/{f[5:7]}"


def ga4_mes(ctx, side):
    """(carregado, orgânico) do mês do relatório ("month") ou do anterior ("prev").
    A sync do GA4 grava todos os blocos do mês juntos (totais, orgânico, regiões, produtos, idade e
    gênero, ano anterior). Se o orgânico ou as regiões do mês vieram, o mês foi carregado e um bloco
    vazio é o GA4 sem dado, não falta de carga."""
    ga = ctx.d.get("ga4") or {}
    key = ctx.d["period"]["month" if side == "month" else "prevMonth"]
    org = next((o.get("metrics") for o in ga.get("organic") or [] if o.get("month") == key), None)
    return bool(org or (ga.get("geo") or {}).get(side)), org or {}


GA4_NAO_CARREGADO = "o dash ainda não carregou {mes} do GA4 (usar Sincronizar no GA4 do cliente, em Conexões, e gerar de novo)"


def juntar_motivos(motivos):
    """[(modelo com {mes}, mês)] -> uma frase por motivo, com os meses juntos ("outubro e novembro")."""
    grupos = {}
    for modelo, mes in motivos: grupos.setdefault(modelo, []).append(mes)
    return "; ".join(m.format(mes=" e ".join(ms)) for m, ms in grupos.items())


def var_txt(a, b, f, up):
    if a is None or b is None: return "—", GRAY
    if f is pct:
        v = b - a; txt = ("+" if v >= 0 else "−") + num(abs(v), 2) + " p.p."
    else:
        if not a: return "—", GRAY
        v = (b - a) / a * 100; txt = ("+" if v >= 0 else "−") + num(abs(v), 1) + "%"
    return txt, (BLUE if (v >= 0) == up else GRAY)


def fmt(v, f):
    if v is None: return oakrel.CUR["sym"] + " —" if f is brl else "—"
    return f(v)


def fill_comparison(D, s, ctx, eyebrow, title, rows, fonte=None):
    """rows: [(rótulo, mês anterior, mês, formato, sobe_é_bom)]; None = preencher à mão.
    fonte: módulo do dash (meta, google); se ela começou depois do 1º dia do mês anterior, a variação sai do slide."""
    inicio = ctx.inicio(fonte) if fonte else None
    if inicio: ctx.sem_variacao[fonte] = inicio
    D.set_text(s, 123, eyebrow); D.set_text(s, 125, title)
    D.set_text(s, 126, f"Campanha iniciada em {inicio}" if inicio else
               f"{ctx.mes_ant[:3].capitalize()} {ctx.ano_ant_curto} – {ctx.mes[:3].capitalize()} {str(ctx.ano)[2:]}")
    if inicio: D.widen_right(s, 126, 3000000)  # cabe numa linha
    D.set_text(s, 128, ctx.mes_ant.upper()); D.set_text(s, 129, ctx.mes.upper())
    if len(title) > 24:  # título longo numa linha só, até encostar na data
        t, dt = D.shp(s, 125), D.shp(s, 126)
        t.width = Emu(max(t.width, dt.left - t.left - 150000))
    labels = comparison_rows(D, s, len(rows))
    faltam = []
    for lab, (name, a, b, f, up) in zip(labels, rows):
        D.set_text(s, lab, name)
        D.set_text(s, lab + 1, fmt(a, f)); D.widen_right(s, lab + 1, 1800000)
        D.set_text(s, lab + 2, fmt(b, f))
        txt, color = ("—", GRAY) if inicio else var_txt(a, b, f, up)
        D.set_text(s, lab + 3, txt, color)
        if b is None: faltam.append(name.lower())
    if faltam:
        txt = "PREENCHER MANUALMENTE: " + ", ".join(faltam).upper()
        D.tag(s, txt if len(txt) <= 70 else MANUAL)
        ctx.manual(title, ", ".join(faltam), getattr(ctx, "faltam_motivo", None)
                   or "o dash não tem esse dado para o mês (fonte não conectada ou sem dados no período)")


def opener(D, s, ids, number, title, sub, chips):
    nid, tid, subid, chip_ids = ids
    D.set_text(s, nid, number); D.set_text(s, tid, title); D.center_full(s, tid); D.set_text(s, subid, sub)
    for cid in chip_ids[len(chips):]: D.delete(s, cid)
    D.chips(s, list(zip(chip_ids, chips)))


OPENERS = {3: (62, 63, 64, [65, 66, 67, 68]), 10: (362, 363, 364, [365, 366]), 13: (432, 433, 434, [435, 436, 437, 438])}


def cover_index_close(D, ctx, subtitle, chips_line, sections):
    d, s1 = ctx.d, D.S(1)
    D.set_text(s1, 20, d["client"]["name"].upper())
    D.set_text(s1, 21, f"{ctx.mes.capitalize()} de {ctx.ano}.")
    D.set_text(s1, 22, subtitle)
    D.set_text(s1, 23, chips_line); D.center_full(s1, 23)
    if d["client"]["slug"] != "braga-camisaria":  # o template já tem o logo da Braga
        logo = download(d["client"].get("logoUrl"), ctx.work / "logo.jpg")
        if logo:
            lg = D.shp(s1, 24); lg.width = lg.height = Emu(720000); lg.left = Emu(6096000 - 360000); lg.top = Emu(4760000)
            D.put_image(s1, 24, str(logo))
        else:
            D.delete(s1, 24)
    s2 = D.S(2)
    D.set_text(s2, 33, f"{len(sections)} partes · relatório de {ctx.mes} de {ctx.ano}")
    rows = [(36, 37, 38, 39, 35), (41, 42, 43, 44, 40), (46, 47, 48, 49, 45), (51, 52, 53, 54, 50)]
    for i, r in enumerate(rows):
        if i < len(sections):
            D.set_text(s2, r[0], f"0{i + 1}"); D.set_text(s2, r[1], sections[i][0]); D.set_text(s2, r[2], sections[i][1])
        else:
            D.delete(s2, *r)
    D.set_text(D.S(23), 831, f"● RELATÓRIO MENSAL · {ctx.mes.upper()} {ctx.ano}")


def alignment(D, ctx, number):
    s = D.S(22)
    D.set_text(s, 797, number)
    D.set_text(s, 799, f"Próximos passos para {ctx.mes_seg}")
    (t1, d1), (t2, d2) = (ctx.p.get("proximos_passos") or [["", ""], ["", ""]])[:2]
    D.set_text(s, 805, t1.replace("próximo mês", ctx.mes_seg)); D.set_text(s, 806, d1)
    D.set_text(s, 814, t2); D.set_text(s, 815, d2)
    # o card 02 do template é um link: copia o estilo do texto do card 01
    from pptx.oxml.ns import qn
    ref = D.shp(s, 806).text_frame.paragraphs[0].runs[0]._r.find(qn("a:rPr"))
    for r in D.shp(s, 815).text_frame.paragraphs[0].runs:
        r._r.replace(r._r.find(qn("a:rPr")), copy.deepcopy(ref))
    ctx.manual("Alinhamento", "revisar os próximos passos com o time", "é texto do time, não existe fonte de dados (vem um rascunho)")


def clean_ad_name(name):
    """'Ad01 - [catalogo] Todos produtos' -> 'Catalogo · Todos produtos' (legenda sem posicionamentos)."""
    n = re.sub(r"^\s*ad\s*\d+\s*-\s*", "", name, flags=re.I)
    parts = [x.strip() for x in re.split(r"[\[\]]", n) if x.strip()]
    out = " · ".join(parts) or name
    return out[:1].upper() + out[1:]


def creatives_slide(D, ctx, result_key, unit):
    s = D.S(7)
    ads = [a for a in (ctx.d.get("meta") or {}).get("ads", [])]
    if result_key == "auto":  # cada anúncio conta o seu resultado (leads, conversas ou compras)
        for a in ads:
            k = max(RESULTS, key=lambda x: a["metrics"].get(x) or 0)
            a["metrics"]["_res"], a["_reskey"] = a["metrics"].get(k) or 0, k
        result_key = "_res"
    if ads and not any(a["metrics"].get(result_key) for a in ads):
        result_key, unit = "clicks", "cliques"  # campanha sem conversão (ex.: engajamento)
    ads.sort(key=lambda a: (-(a["metrics"].get(result_key) or 0), (a["metrics"].get("spend") or 0)))
    top = ads[:3]
    D.set_text(s, 219, f"Por {unit} na Meta em {ctx.mes}"); D.widen_right(s, 219, 3000000)
    slots = [(221, 222, 223, 220), (225, 226, 227, 224), (229, 230, 231, 228)]
    for i, (pic, t1, t2, card) in enumerate(slots):
        if i >= len(top):
            D.delete(s, pic, t1, t2, card); continue
        ad = top[i]
        img = creative_image(ad, ctx.work, i)
        if img: D.put_image(s, pic, str(img))
        else: ctx.manual("Melhores criativos", f"imagem do anúncio {ad['name']}", "a Meta não devolveu a imagem do criativo (anúncio apagado ou link expirado)")
        n = int(ad["metrics"].get(result_key) or 0)
        sing = next((u[1] for u in UNITS.values() if u[0] == unit), unit.rstrip("s"))
        D.set_text(s, t1, f"{n} {unit if n != 1 else sing}")
        rk = ad.get("_reskey", result_key) if result_key == "_res" else result_key
        rows = [{"platform": p["platform"], "position": p["position"], "res": p["metrics"].get(rk) or 0,
                 "impressions": p["metrics"].get("impressions") or 0} for p in ad.get("placements", [])]
        label = placement_label(rows, "res") if rows else ""
        D.set_text(s, t2, label or clean_ad_name(ad["name"]))
    if not top: D.tag(s); ctx.manual("Melhores criativos", "os 3 melhores anúncios", "não há anúncios da Meta no dash neste mês (Meta não conectada ou sem veiculação)")


# ---------------------------------------------------------------- modelo e-commerce (Braga)
# blocos do modelo e-commerce (perfil.blocos; sem o campo = todos menos "canais", o relatório da Braga)
BLOCOS = ["metricas", "comparativo", "canais", "ano_anterior", "criativos", "produtos", "regioes", "email",
          "seo_conversao", "seo_engajamento", "seo_paginas", "seo_geografia", "seo_produtos", "seo_publico", "palavras_chave"]
BLOCOS_PADRAO = [b for b in BLOCOS if b != "canais"]
COMP_LINHAS = ["sessoes", "custo_sessao", "vendas", "custo_conv", "captado", "faturado", "ticket", "conversao", "investimento"]
COMP_PADRAO = [x for x in COMP_LINHAS if x != "custo_conv"]
GOOGLE_CHANNELS = {"Paid Search", "Cross-network", "Paid Shopping", "Paid Video", "Display"}


def channel_rows(ctx, plataforma):
    """Comparativo de um canal pago: sessões do GA4 (Paid Social ou canais do Google) e vendas, faturamento
    captado e investimento da própria plataforma."""
    d = ctx.d
    ch = (d.get("ga4") or {}).get("channels") or {"month": {}, "prev": {}}
    def side(k):
        if plataforma == "meta":
            m = ((d.get("meta") or {}).get("daily") or {}).get(k, {})
            sess = (ch.get(k) or {}).get("Paid Social") if ch.get(k) else None
            buy, rev, spend = m.get(COMPRA), m.get(COMPRA_VALOR), m.get("spend")
        else:
            m = ((d.get("google") or {}).get("totals") or {}).get(k, {})
            sess = sum(v for n, v in ch[k].items() if n in GOOGLE_CHANNELS) if ch.get(k) else None
            buy, rev, spend = m.get("conversions"), m.get("conversionvalue"), m.get("spend")
        if getattr(ctx, "ga4_gap", None) and k == "month": sess = None
        return dict(sessions=sess, cps=(spend / sess) if spend is not None and sess else None, purchases=buy,
                    custo_conv=(spend / buy) if spend is not None and buy else None, revenue=rev,
                    ticket=(rev / buy) if rev and buy else None, conv=(buy / sess * 100) if buy is not None and sess else None,
                    invest=spend)
    a, b = side("prev"), side("month")
    return [("Sessões", a["sessions"], b["sessions"], num, True), ("Custo por sessão", a["cps"], b["cps"], brl, False),
            ("Vendas", a["purchases"], b["purchases"], num, True), ("Custo/Conv.", a["custo_conv"], b["custo_conv"], brl, False),
            ("Faturamento captado", a["revenue"], b["revenue"], brl, True), ("Ticket médio", a["ticket"], b["ticket"], brl, True),
            ("Taxa de conversão", a["conv"], b["conv"], pct, True), ("Investimento", a["invest"], b["invest"], brl, True)]


def build_ecommerce(D, ctx):
    d, p = ctx.d, ctx.p
    S, st = D.S, D.set_text
    ga = (d.get("ga4") or {}).get("totals") or {"month": {}, "prev": {}}
    ch = (d.get("ga4") or {}).get("channels") or {"month": {}, "prev": {}}
    meta_d = (d.get("meta") or {}).get("daily") or {"month": {}, "prev": {}}
    goo = (d.get("google") or {}).get("totals") or {"month": {}, "prev": {}}
    store = d.get("store") if "loja" not in p["manual"] else None
    loja = p.get("loja_fora_do_dash") or (store or {}).get("kind", "loja").title()

    def side(k):
        g, m, go, c, stv = ga[k], meta_d[k], goo[k], ch[k], (store or {}).get("totals", {}).get(k, {})
        invest = (m.get("spend") or 0) + (go.get("spend") or 0)
        sess, buy, rev = g.get("sessions"), g.get("purchases"), g.get("revenue")
        ga_rev = rev
        if store and stv.get("orders"):  # a loja é a fonte certa de pedidos e receita; o GA4 só capta
            buy, rev = stv.get("orders"), stv.get("revenue")
        midia = sum(v for n, v in c.items() if n in PAID) if c else None
        return dict(invest=invest, sessions=sess, purchases=buy, revenue=rev, ga_revenue=ga_rev, midia=midia,
                    organico=(sess - midia) if sess is not None and midia is not None else None,
                    ticket=(rev / buy) if rev and buy else None, conv=(buy / sess * 100) if buy and sess else None,
                    cps=(invest / sess) if sess else None,
                    faturado=stv.get("paid_revenue") if store else None,
                    itens=(stv["items"] / stv["orders"]) if store and stv.get("orders") else None,
                    preco=(stv["revenue"] / stv["items"]) if store and stv.get("items") else None,
                    email_sessions=c.get("Email") if c else None)
    a, b = side("prev"), side("month")
    gap = ga4_gap(ctx)
    if gap:  # GA4 sem visitas em parte do mês: tudo que depende de sessão fica em branco
        for k in ("sessions", "midia", "organico", "cps", "conv", "ga_revenue", "email_sessions"): b[k] = None
        ctx.ga4_gap = gap
        ctx.faltam_motivo = f"o GA4 quase não registrou visitas em {len(gap)} dias de {ctx.mes} ({dias_txt(gap)})"
        ctx.aviso(f"o GA4 quase não registrou visitas em {len(gap)} dias de {ctx.mes} ({dias_txt(gap)}). Não é falha do dash: "
                  "o GA4 deixou de receber dados nesses dias (tag do Google fora do ar ou removida). Sessões, conversão, mídia, "
                  "orgânico, custo por sessão e faturamento captado ficaram em branco; receita e pedidos vêm da loja e estão certos.")
    if not d["available"]["ga4"]: ctx.manual("Métricas gerais", "receita, pedidos e sessões", "o GA4 não está conectado no dash")

    blocos = set(p.get("blocos") or BLOCOS_PADRAO)
    tem = blocos.__contains__
    seo_b = [b for b in ("seo_conversao", "seo_engajamento", "seo_paginas", "seo_geografia", "seo_produtos", "seo_publico", "palavras_chave") if tem(b)]
    sub = [x for x, b in (("Comparativos", tem("comparativo") or tem("ano_anterior") or tem("canais")), ("Melhores criativos", tem("criativos")),
                          ("Produtos", tem("produtos")), ("Demográfico", tem("regioes"))) if b]
    sections = [("Métricas gerais", " · ".join(sub))]
    has_email = bool(d.get("edrone")) and tem("email")
    if has_email: sections.append(("CRM", f"E-mail ({email_label(d)})"))
    seo_sub = [x for x, b in (("Resultados", tem("seo_conversao") or tem("seo_engajamento")), ("Páginas", tem("seo_paginas")),
                              ("Público", tem("seo_geografia") or tem("seo_produtos") or tem("seo_publico")), ("Palavras-chave", tem("palavras_chave"))) if b]
    if seo_b: sections.append(("SEO", " · ".join(seo_sub)))
    sections.append(("Alinhamento", "Próximos passos"))
    areas = ["mídia paga"] + (["CRM"] if has_email else []) + (["SEO"] if seo_b else [])
    cover_index_close(D, ctx, f"Os resultados do mês em {', '.join(areas[:-1]) + ' e ' + areas[-1] if len(areas) > 1 else areas[0]}, "
                      f"comparados com {ctx.mes_ant} de {ctx.ano if ctx.mes != 'janeiro' else ctx.ano - 1}"
                      + (f" e com {ctx.mes} de {ctx.ano - 1}." if tem("ano_anterior") else "."),
                      " · ".join(x[0] for x in sections), sections)
    pages, kw = D.duplicate(S(8)), D.duplicate(S(9))

    # 01 abertura
    opener(D, S(3), OPENERS[3], "01", "Métricas gerais", f"Receita, pedidos, tráfego e investimento de {ctx.mes}.",
           [x.upper().replace("MELHORES ", "") for x in sub])
    comp_limpo = D.duplicate(S(5)) if tem("canais") else None
    # métricas gerais (árvore)
    s = S(4); st(s, 80, f"{ctx.mes.capitalize()} de {ctx.ano}")
    vals = {84: fmt(b["revenue"], brl), 87: fmt(b["purchases"], num), 90: fmt(b["ticket"], brl), 93: fmt(b["conv"], pct),
            96: fmt(b["sessions"], num), 99: fmt(b["itens"], lambda v: num(v, 2)), 102: fmt(b["preco"], brl),
            105: fmt(b["midia"], num), 108: fmt(b["organico"], num), 111: brl(b["invest"]), 114: fmt(b["cps"], brl)}
    for sid, v in vals.items():
        st(s, sid, v); D.fit_to(s, sid, sid - 2); D.fit_to(s, sid - 1, sid - 2)
    if not tem("metricas"): pass
    elif gap:
        D.tag(s, f"PREENCHER MANUALMENTE: SESSÕES, CONVERSÃO, MÍDIA, ORGÂNICO E CPS (GA4 SEM DADOS {dias_txt(gap).upper()})")
        ctx.manual("Métricas gerais", "sessões, taxa de conversão, mídia, orgânico e custo por sessão", ctx.faltam_motivo)
    elif b["itens"] is None:
        D.tag(s, f"PREENCHER MANUALMENTE: ITENS/PEDIDO E PREÇO MÉDIO ({loja.upper()})")
        ctx.manual("Métricas gerais", f"itens/pedido e preço médio ({loja})", f"a {loja} não está conectada no dash")
    # comparativo
    cc = lambda x: (x["invest"] / x["purchases"]) if x["invest"] is not None and x["purchases"] else None
    comp = {"sessoes": ("Sessões", a["sessions"], b["sessions"], num, True),
            "custo_sessao": ("Custo por sessão", a["cps"], b["cps"], brl, False),
            "vendas": ("Vendas", a["purchases"], b["purchases"], num, True),
            "custo_conv": ("Custo/Conv.", cc(a), cc(b), brl, False),
            "captado": ("Faturamento captado (GA4)", a["ga_revenue"], b["ga_revenue"], brl, True),
            "faturado": ("Faturamento faturado", a["faturado"], b["faturado"], brl, True),
            "ticket": ("Ticket médio", a["ticket"], b["ticket"], brl, True),
            "conversao": ("Taxa de conversão", a["conv"], b["conv"], pct, True),
            "investimento": ("Investimento", a["invest"], b["invest"], brl, True)}
    if tem("comparativo"):
        fill_comparison(D, S(5), ctx, "● COMPARATIVOS", f"{ctx.mes_ant.capitalize()} × {ctx.mes}" + (" · geral" if tem("canais") else ""),
                        [comp[k] for k in (p.get("comparativo_linhas") or COMP_PADRAO) if k in comp])
    canais = []
    if tem("canais"):
        for plat, nome in (("meta", "Meta Ads"), ("google", "Google Ads")):
            if not d["available"].get(plat): continue
            sc = D.duplicate(comp_limpo); canais.append(sc)
            fill_comparison(D, sc, ctx, "● COMPARATIVOS", f"{ctx.mes_ant.capitalize()} × {ctx.mes} · {nome}", channel_rows(ctx, plat), fonte=plat)
    # ano anterior (manual)
    s = S(6)
    st(s, 181, f"{ctx.mes[:3].upper()} {str(ctx.ano - 1)[2:]} – {ctx.mes[:3].upper()} {str(ctx.ano)[2:]}")
    st(s, 182, f"{ctx.mes.capitalize()} contra {ctx.mes}"); st(s, 183, "—%")
    st(s, 184, f"de crescimento no faturamento em relação a {ctx.mes} de {ctx.ano - 1}.")
    st(s, 187, f"{ctx.mes[:3].upper()} {ctx.ano - 1}"); st(s, 188, f"{ctx.mes[:3].upper()} {ctx.ano}")
    D.blank_values(s, keep=(183,))
    if tem("ano_anterior"): year_ago_slide(D, ctx, s, store, loja, gap)
    # criativos
    res = p.get("resultado", "actions_omni_purchase")
    if tem("criativos"): creatives_slide(D, ctx, res, UNITS.get(res, ("conversões",))[0])
    # produtos e demográfico (a API ainda não traz: manual)
    nao_mensal = (f"a {loja} não está conectada no dash" if not store else
                  "a API do dash ainda não manda os produtos e as regiões do mês" if "products" not in store else
                  f"o dash ainda não carregou os produtos e os estados de {ctx.mes} da {loja} (a sync grava cada mês fechado)"
                  if store.get("notLoaded") else
                  f"a {loja} não guarda os pedidos no dash, só os totais por dia" if store.get("products") is None else
                  f"não houve pedidos na {loja} em {ctx.mes}")
    if tem("produtos"): products_slide(D, ctx, S(8), (store or {}).get("products"), (store or {}).get("totals", {}).get("month", {}), loja, nao_mensal)
    if tem("regioes"): regions_slide(D, ctx, S(9), (store or {}).get("regions"), (store or {}).get("totals", {}).get("month", {}), loja, nao_mensal)

    order = [S(1), S(2), S(3)] + [x for x, b in ((S(4), "metricas"), (S(5), "comparativo")) if tem(b)] + canais
    order += [x for x, b in ((S(6), "ano_anterior"), (S(7), "criativos"), (S(8), "produtos"), (S(9), "regioes")) if tem(b)]
    n = 2
    if has_email:
        opener(D, S(10), OPENERS[10], f"0{n}", "CRM", "Resultados de e-mail marketing no mês.", [f"E-MAIL · {email_label(d).upper()}"])
        email_slide(D, ctx, b["email_sessions"])
        order += [S(10), S(11)]; n += 1
    if seo_b:
        opener(D, S(13), OPENERS[13], f"0{n}", "SEO", "Resultados orgânicos dos últimos seis meses, páginas, público e palavras-chave.",
               [x.upper() for x in seo_sub])
        seo_manual(D, ctx, pages, kw, blocos)
        order += [S(13)] + [x for x, b in ((S(14), "seo_conversao"), (S(15), "seo_engajamento"), (pages, "seo_paginas"),
                                           (S(17), "seo_geografia"), (S(18), "seo_produtos"), (S(19), "seo_publico"), (kw, "palavras_chave")) if tem(b)]
        n += 1
    alignment(D, ctx, f"0{n}")
    order += [S(22), S(23)]
    D.order(order)


def blank_rows(D, s, rows, n_shapes, first, step):
    """Esvazia as linhas de tabela que sobraram (menos de 10 itens)."""
    for i in range(rows, 10):
        for k in range(n_shapes): D.set_text(s, first + i * step + k, "")


def products_slide(D, ctx, s, products, tot, loja, motivo):
    st, sym = D.set_text, oakrel.CUR["sym"]
    if not products:
        st(s, 243, f"— itens · {sym} — no mês")
        for i in range(10):
            base = 249 + i * 5; nm = st(s, base + 1, "—"); ref = D.shp(s, base); nm.top, nm.height = ref.top, ref.height
            st(s, base + 2, "—"); st(s, base + 3, f"{sym} —")
        D.tag(s); ctx.manual("Produtos mais vendidos", f"os 10 do mês ({loja})", motivo)
        return
    st(s, 243, f"{num(tot.get('items') or 0)} itens · {brl(tot.get('revenue') or 0)} no mês"); D.widen_right(s, 243, 3400000)
    D.replace_exact(s, "RECEITA", "RECEITA BRUTA")
    for i, p in enumerate(products[:10]):
        base = 249 + i * 5; nm = st(s, base + 1, p["name"]); ref = D.shp(s, base); nm.top, nm.height = ref.top, ref.height
        st(s, base + 2, num(p["quantity"])); st(s, base + 3, brl(p["revenue"]))
    blank_rows(D, s, len(products[:10]), 4, 249, 5)


def regions_slide(D, ctx, s, regions, tot, loja, motivo):
    st = D.set_text
    st(s, 309, f"{ctx.mes.capitalize()} de {ctx.ano}")
    regiao = "estado" if oakrel.CUR["code"] == "BRL" else "região"
    D.replace_exact(s, "Distribuição por estado", f"Distribuição por {regiao}")
    D.replace_exact(s, "Receita por estado", f"Receita por {regiao}")
    if not regions:
        for i in range(10):
            base = 312 + i * 4; st(s, base, "—"); D.shp(s, base + 1).width = Emu(57150); st(s, base + 2, "—")
        D.delete(s, 353); st(s, 354, f"Colar o print do gráfico de receita por {regiao}, {ctx.mes} de {ctx.ano}.")
        D.tag(s); ctx.manual("Demográfico", f"vendas por {regiao} ({loja})", motivo)
        return
    total = tot.get("orders") or sum(r["orders"] for r in regions) or 1
    top = max(r["orders"] for r in regions) or 1
    for i, r in enumerate(regions[:10]):
        base = 312 + i * 4; st(s, base, r["name"])
        D.shp(s, base + 1).width = Emu(max(57150, int(1905000 * r["orders"] / top)))
        st(s, base + 2, f"{num(r['orders'])} {pct(r['orders'] / total * 100)}"); D.widen_right(s, base + 2, 1000000)
    for i in range(len(regions[:10]), 10):
        base = 312 + i * 4; st(s, base, ""); st(s, base + 2, ""); D.shp(s, base + 1).width = Emu(0)
    rs = sorted(regions[:10], key=lambda r: -r["revenue"])
    D.put_image(s, 353, bar_chart(str(ctx.work / "regioes.png"), [r["name"] for r in rs], [r["revenue"] for r in rs], brl))
    st(s, 354, f"Receita líquida por {regiao} em {ctx.mes} de {ctx.ano}, dos pedidos da {loja}.")


def mmss(sec):
    sec = int(round(sec or 0)); return f"{sec // 60}:{sec % 60:02d}"


def seo_six_months(D, ctx, meses6):
    """Conversão e engajamento do orgânico (GA4) e impressões (Search Console) dos 6 meses até o do relatório."""
    st, ga, gsc = D.set_text, (ctx.d.get("ga4") or {}), (ctx.d.get("gsc") or {})
    org, imp = ga.get("organic") or [], gsc.get("months") or []
    conv_rows = {460: "revenue", 468: "purchases", 476: "conv", 484: "users", 492: "impressions", 500: "ticket"}
    eng_rows = {527: "time", 535: "pages", 543: "new_users", 551: "bounce"}
    falta = []
    for i in range(6):
        m = (org[i]["metrics"] if i < len(org) else None)
        g = (imp[i]["metrics"] if i < len(imp) else None)
        if not m: falta.append(meses6[i].lower())
        sess, buy, rev = (m or {}).get("sessions"), (m or {}).get("purchases"), (m or {}).get("revenue")
        vals = {"revenue": brl(rev) if m else None, "purchases": num(buy) if m else None,
                "conv": pct(buy / sess * 100) if m and sess else None, "users": num(m["users"]) if m else None,
                "impressions": num(g["impressions"]) if g else None, "ticket": brl(rev / buy) if m and buy else None,
                "time": mmss(m.get("avg_session_duration")) if m else None,
                "pages": num(m.get("pages_per_session") or 0, 2) if m else None,
                "new_users": num(m.get("new_users") or 0) if m else None,
                "bounce": pct((m.get("bounce_rate") or 0) * 100, 1) if m else None}
        for base, k in conv_rows.items(): st(D.S(14), base + i, vals[k] or "—")
        for base, k in eng_rows.items(): st(D.S(15), base + i, vals[k] or "—")
    if falta:
        for n in (14, 15): D.tag(D.S(n), "PREENCHER MANUALMENTE: " + ", ".join(falta).upper())
        motivo = ("o dash ainda não carregou esses meses do GA4 (a sync do GA4 grava cada mês fechado; pedir para carregar 6 meses)"
                  if not org else "o GA4 não tem dados do orgânico nesses meses (propriedade nova ou tag fora do ar)")
        ctx.manual("SEO", f"conversão e engajamento orgânicos de {', '.join(falta)}", motivo)


def age_gender_slide(D, ctx, s, demo):
    st = D.set_text
    D.replace_exact(s, "NOVEMBRO", ctx.mes_ant.upper()); D.replace_exact(s, "DEZEMBRO", ctx.mes.upper())
    st(s, 625, f"Usuários orgânicos · {ctx.mes_ant} → {ctx.mes}"); D.blank_values(s)
    ages = ["18-24", "25-34", "35-44", "45-54", "55-64", "65+"]
    tables = {"prev": ([634, 639, 644, 649, 654, 659], 663), "month": ([675, 680, 685, 690, 695, 700], 705)}
    falta, motivos = [], []
    for side, (rows, total_id) in tables.items():
        data = (demo or {}).get(side) or []
        if not data:
            mes = ctx.mes_ant if side == "prev" else ctx.mes
            falta.append(mes)
            motivos.append(("o GA4 não devolveu idade e gênero de {mes} (só mostra com os sinais do Google ligados e um "
                            "mínimo de usuários orgânicos)" if ga4_mes(ctx, side)[0] else GA4_NAO_CARREGADO, mes))
            continue
        tm = tf = tt = 0
        for age, base in zip(ages, rows):
            m = sum(x["users"] for x in data if x["age"] == age and x["gender"] == "male")
            f = sum(x["users"] for x in data if x["age"] == age and x["gender"] == "female")
            t = sum(x["users"] for x in data if x["age"] == age)
            st(s, base, num(m)); st(s, base + 1, num(f)); st(s, base + 2, num(t))
            tm, tf, tt = tm + m, tf + f, tt + t
        st(s, total_id, num(tm)); st(s, total_id + 1, num(tf)); st(s, total_id + 2, num(tt))
    if falta:
        D.tag(s)
        ctx.manual("SEO", f"idade e gênero (GA4): {' e '.join(falta)}", juntar_motivos(motivos))


def year_ago_slide(D, ctx, s, store, loja, gap):
    """Mesmo mês do ano anterior: pela loja (se ela já tinha pedidos) ou pelo GA4 (site todo)."""
    st, d = D.set_text, ctx.d
    ga = d.get("ga4") or {}
    ya_store, ya_ga = (store or {}).get("yearAgo"), (ga.get("yearAgo") or {}).get("metrics")
    cur_store = (store or {}).get("totals", {}).get("month", {})
    cur_ga = (ga.get("totals") or {}).get("month", {})
    titulo = f"{ctx.mes.capitalize()} de {ctx.ano - 1} contra {ctx.mes} de {ctx.ano}"
    if ya_store and cur_store.get("orders"):
        fonte, a_rev, b_rev, a_n, b_n = loja, ya_store["revenue"], cur_store.get("revenue"), ya_store["orders"], cur_store.get("orders")
    elif ya_ga and cur_ga.get("purchases") is not None and not gap:
        fonte, a_rev, b_rev, a_n, b_n = "GA4", ya_ga.get("revenue"), cur_ga.get("revenue"), ya_ga.get("purchases"), cur_ga.get("purchases")
    else:
        D.tag(s)
        firsts = [f"{n} desde {ctx.first(m)}" for m, n in (((store or {}).get("kind"), loja), ("ga4", "GA4")) if m and ctx.first(m)]
        motivo = ("o GA4 deste mês está incompleto, então a comparação com o ano anterior ficaria errada" if gap and ya_ga else
                  (f"o GA4 não tem dado de {ctx.mes} de {ctx.ano - 1} (a propriedade ainda não coletava nessa época)"
                   if ga4_mes(ctx, "month")[0] else GA4_NAO_CARREGADO.format(mes=ctx.mes))
                  if not ya_ga else "o dash só guarda " + (", ".join(firsts) if firsts else "os meses recentes"))
        ctx.manual(titulo, "faturamento, aprovação, conversão e vendas do ano anterior", motivo)
        return
    st(s, 190, "Faturamento" if fonte != "GA4" else "Faturamento (GA4)")
    st(s, 191, brl(a_rev or 0)); st(s, 193, brl(b_rev or 0))
    st(s, 205, num(a_n or 0)); st(s, 207, num(b_n or 0))
    st(s, 183, ("+" if (b_rev or 0) >= (a_rev or 0) else "−") + num(abs((b_rev - a_rev) / a_rev * 100), 2) + "%" if a_rev else "—%")
    if b_rev is not None and a_rev and b_rev < a_rev:
        st(s, 184, f"de queda no faturamento em relação a {ctx.mes} de {ctx.ano - 1}.")
    # conversão: GA4 nos dois anos
    if ya_ga and ya_ga.get("sessions") and cur_ga.get("sessions") and not gap:
        st(s, 201, pct(ya_ga.get("purchases", 0) / ya_ga["sessions"] * 100)); st(s, 203, pct(cur_ga.get("purchases", 0) / cur_ga["sessions"] * 100))
    # aprovação: pedidos pagos sobre pedidos, só com a loja nos dois anos
    falta = []
    if ya_store and ya_store.get("orders") and cur_store.get("orders"):
        st(s, 196, pct(ya_store["paid"] / ya_store["orders"] * 100)); st(s, 198, pct(cur_store.get("paid_orders", 0) / cur_store["orders"] * 100))
    else:
        falta.append("taxa de aprovação")
    if not (ya_ga and ya_ga.get("sessions") and cur_ga.get("sessions") and not gap):
        falta.append("taxa de conversão")
    if falta:
        D.tag(s, "PREENCHER MANUALMENTE: " + ", ".join(falta).upper())
        ctx.manual(titulo, ", ".join(falta), (f"a {loja} não tem pedidos de {ctx.mes} de {ctx.ano - 1} no dash" if "taxa de aprovação" in falta else "")
                   + ("; " if len(falta) > 1 else "") + ("o GA4 não tem esse dado nos dois anos" if "taxa de conversão" in falta else ""))


def page_label(url):
    import urllib.parse as up
    path = up.unquote(up.urlparse(url).path or "/")
    return "Página inicial" if path in ("", "/") else path


def email_label(d):
    e = d.get("edrone") or {}
    return "Klaviyo" if e.get("source") == "klaviyo" or d["available"].get("email") == "klaviyo" else "edrone"


def klaviyo_month(e, per):
    """Campanhas da Klaviyo enviadas no mês (o sync guarda 12 meses de campanhas com a data de envio)."""
    import datetime as dt
    out = []
    for c in e.get("campaigns", []):
        ts = c.get("ts") or 0
        if not ts: continue
        day = dt.datetime.fromtimestamp(ts / 1000 if ts > 1e12 else ts, dt.timezone(dt.timedelta(hours=-3))).date().isoformat()
        if per["from"] <= day <= per["to"]: out.append(c)
    deliv = sum(c.get("delivered") or 0 for c in out)
    kpis = {"sent": sum(c.get("sends") or 0 for c in out), "revenue": sum(c.get("rev") or 0 for c in out),
            "openRate": (sum(c.get("uOpens") or 0 for c in out) / deliv * 100) if deliv else None,
            "convRate": (sum(c.get("orders") or 0 for c in out) / deliv * 100) if deliv else None}
    return out, kpis


def email_slide(D, ctx, sessions):
    e, s, st = ctx.d["edrone"], D.S(11), D.set_text
    k, per = e.get("kpis", {}), e.get("period", {})
    camps, flows = e.get("campaigns", []), e.get("flows", [])
    fr = lambda x: "/".join(reversed(x.split("-"))) if x else "—"
    label = email_label(ctx.d)
    if label == "Klaviyo":  # KPIs do mês somando as campanhas enviadas no mês
        camps, k = klaviyo_month(e, ctx.d["period"])
        per = {"from": ctx.d["period"]["from"], "to": ctx.d["period"]["to"]}
    st(s, 377, f"E-mail ({label})"); st(s, 378, f"{fr(per.get('from'))[:5]} a {fr(per.get('to'))}"); D.widen_right(s, 378, 2000000)
    st(s, 381, f"{len(camps)} + {len(flows)}"); st(s, 384, fmt(sessions, num)); st(s, 387, fmt(k.get("sent"), num))
    st(s, 389, "PEDIDOS (CAMPANHAS)"); st(s, 390, num(sum(c.get("orders") or 0 for c in camps)))
    st(s, 393, fmt(k.get("revenue"), brl)); st(s, 395, "TAXA DE ABERTURA"); st(s, 396, fmt(k.get("openRate"), pct))
    st(s, 399, fmt(k.get("convRate"), pct))
    st(s, 402, "\n".join(flow_names(flows)[:3]) or "—")
    # campanhas agrupadas pelo tema ("75 - Começou | Black Friday [Todos]" -> "Black Friday")
    groups = {}
    for c in camps:
        nm = re.sub(r"^(NOCA\s+)?\d+\s*-\s*", "", c.get("n", ""))
        nm = (nm.split("|")[1] if "|" in nm else nm).split("[")[0].strip()
        if nm: groups[nm] = groups.get(nm, 0) + 1
    texts = [f"{k} ({v})" if v > 1 else k for k, v in sorted(groups.items(), key=lambda kv: -kv[1])]
    ids, chips, x = [405, 406, 407, 408, 409, 410], [], 0
    for t in texts:  # mesma largura do D.chips; a faixa tem ~7,0 M EMU
        w = 78000 * len(t) + 300000 + 107950
        if len(chips) == len(ids) or x + w > 7000000: break
        chips.append((ids[len(chips)], t)); x += w
    for sid in ids[len(chips):]: D.delete(s, sid)
    if chips: D.chips(s, chips, start=3508375)
    if label == "Klaviyo" and flows:
        ctx.manual("E-mail (Klaviyo)", "conferir as automações", "a Klaviyo manda as automações somadas dos últimos 90 dias, não por mês; os números do slide são só das campanhas do mês")
    elif (per.get("from") or "") > ctx.d["period"]["from"] or (per.get("to") or "") < ctx.d["period"]["to"]:
        ctx.manual("E-mail (edrone)", "conferir os números do mês", f"a carga da edrone no dash cobre {fr(per.get('from'))} a {fr(per.get('to'))}, não o mês inteiro")


FLOWS = {"abandoned carts": "Carrinho abandonado", "advanced restore customers": "Recuperação de clientes",
         "abandoned browse": "Navegação abandonada", "welcome": "Boas-vindas", "post purchase": "Pós-compra"}


def flow_names(flows):
    """Automações da edrone com nome em português; as de boas-vindas viram uma linha só."""
    out, welcome = [], 0
    for f in flows:
        n = (f.get("n") or "").strip()
        if re.match(r"boas[_ -]?vindas", n, re.I):
            welcome += 1; continue
        out.append(FLOWS.get(n.lower(), n.replace("_", " ")))
    if welcome: out.append("Boas-vindas" + (f" ({welcome})" if welcome > 1 else ""))
    return out


def seo_manual(D, ctx, pages, kw, blocos=None):
    st = D.set_text
    meses6 = []
    y, m = ctx.ano, MESES.index(ctx.mes) + 1
    for i in range(5, -1, -1):
        mm, yy = m - i, y
        while mm <= 0: mm += 12; yy -= 1
        meses6.append(MESES[mm - 1][:3].upper())
    for n, sub in ((14, 450), (15, 517)):
        s = D.S(n)
        for old, new in zip(["JUL", "AGO", "SET", "OUT", "NOV", "DEZ"], meses6):
            for sh in list(s.shapes):
                if sh.has_text_frame and sh.text_frame.text.strip() == old:
                    st(s, sh.shape_id, new)
                    if sh.width < 600000: D.widen_right(s, sh.shape_id, 700000)
        st(s, sub, f"{MESES[MESES.index(ctx.mes) - 5].capitalize()} a {ctx.mes} de {ctx.ano}")
        D.blank_values(s)
        for sh in list(s.shapes):
            if sh.has_text_frame and ":" in sh.text_frame.text and len(sh.text_frame.text) <= 5: st(s, sh.shape_id, "—")
    tem = (lambda b: True) if blocos is None else blocos.__contains__
    n_pend = len(ctx.pend)
    seo_six_months(D, ctx, meses6)
    if not (tem("seo_conversao") or tem("seo_engajamento")): del ctx.pend[n_pend:]
    gsc = ctx.d.get("gsc") or {}
    sem_gsc = ("o Search Console não está conectado no dash" if not gsc else
               f"o dash ainda não tem as páginas e as buscas de {ctx.mes} (a sync do Search Console grava cada mês fechado; "
               "pedir para carregar o mês)")
    if gsc.get("pages"):
        s = pages; rows = gsc["pages"][:10]
        st(s, 240, "● SEO"); st(s, 242, "Páginas mais acessadas"); st(s, 243, f"Orgânico · {ctx.mes} de {ctx.ano}")
        D.widen_right(s, 243, 3400000); st(s, 245, "PÁGINA"); st(s, 246, "CLIQUES"); st(s, 247, "IMPRESSÕES")
        for i, r in enumerate(rows):
            base = 249 + i * 5; nm = st(s, base + 1, page_label(r["key"])); ref = D.shp(s, base); nm.top, nm.height = ref.top, ref.height
            st(s, base + 2, num(r["clicks"])); st(s, base + 3, num(r["impressions"]))
        blank_rows(D, s, len(rows), 4, 249, 5)
    if gsc.get("queries"):
        s = kw; rows = gsc["queries"][:10]
        st(s, 306, "● PALAVRAS-CHAVE"); st(s, 308, "Palavras-chave"); st(s, 309, f"{ctx.mes.capitalize()} de {ctx.ano}")
        st(s, 310, "Buscas que mais trouxeram cliques")
        top = max(r["clicks"] for r in rows) or 1
        for i, r in enumerate(rows):
            base = 312 + i * 4; st(s, base, r["key"])
            D.shp(s, base + 1).width = Emu(max(57150, int(1905000 * r["clicks"] / top)))
            st(s, base + 2, num(r["clicks"]))
        for i in range(len(rows), 10):
            base = 312 + i * 4; st(s, base, ""); st(s, base + 2, ""); D.shp(s, base + 1).width = Emu(0)
        st(s, 351, "Posição média no Google")
        D.put_image(s, 353, bar_chart(str(ctx.work / "posicoes.png"), [r["key"] for r in rows],
                                      [r["position"] or 0 for r in rows], lambda v: num(v, 1) + "º"))
        st(s, 354, "Posição média de cada busca no mês (1º = primeiro resultado; quanto menor, melhor).")
    # páginas e palavras-chave sem dado do mês: tabelas vazias para preencher
    for s, kind in ((pages, "páginas"), (kw, "palavras-chave")):
        if (kind == "páginas" and gsc.get("pages")) or (kind == "palavras-chave" and gsc.get("queries")): continue
        if not tem("seo_paginas" if kind == "páginas" else "palavras_chave"): continue
        if kind == "páginas":
            st(s, 240, "● SEO"); st(s, 242, "Páginas mais acessadas"); st(s, 243, f"Orgânico · {ctx.mes} de {ctx.ano}")
            D.widen_right(s, 243, 3400000); st(s, 245, "PÁGINA"); st(s, 246, "CLIQUES"); st(s, 247, "IMPRESSÕES")
            for i in range(10):
                base = 249 + i * 5; nm = st(s, base + 1, "—"); ref = D.shp(s, base); nm.top, nm.height = ref.top, ref.height
                st(s, base + 2, "—"); st(s, base + 3, "—")
        else:
            st(s, 306, "● PALAVRAS-CHAVE"); st(s, 308, "Palavras-chave"); st(s, 309, f"{ctx.mes.capitalize()} de {ctx.ano}")
            st(s, 310, "Buscas que mais trouxeram cliques")
            for i in range(10):
                base = 312 + i * 4; st(s, base, "—"); D.shp(s, base + 1).width = Emu(57150); st(s, base + 2, "—")
            D.delete(s, 353); st(s, 351, "Posição das buscas"); st(s, 354, "Colar o print do Search Console.")
        D.tag(s); ctx.manual("SEO", kind + " do mês (Search Console)", sem_gsc)
    ga = ctx.d.get("ga4") or {}
    def sem_dado(key, side):  # modelo com {mes}
        ok, org = ga4_mes(ctx, side)
        if not ok: return GA4_NAO_CARREGADO
        if key == "geo": return "o GA4 não devolveu regiões do orgânico em {mes}"
        if not org.get("purchases"): return "não houve venda pelo orgânico em {mes} (o GA4 só lista produto vendido)"
        return ("o GA4 não devolveu os produtos vendidos pelo orgânico em {mes} "
                "(conferir se a loja manda os itens no evento de compra)")
    charts = {17: ("geo", "informações geográficas do orgânico (GA4)", lambda r: r["users"], lambda v: num(v) + " usuários"),
              18: ("items", "produtos no orgânico (GA4)", lambda r: r["revenue"], brl)}
    for n, pics in ((17, (590, 594)), (18, (609, 613))):
        if not tem("seo_geografia" if n == 17 else "seo_produtos"): continue
        s = D.S(n)
        key, what, val, fmt_v = charts[n]
        D.replace_exact(s, "NOVEMBRO", ctx.mes_ant.upper()); D.replace_exact(s, "DEZEMBRO", ctx.mes.upper())
        D.replace_exact(s, "Novembro → dezembro", f"{ctx.mes_ant.capitalize()} → {ctx.mes}")
        data, falta, motivos = ga.get(key) or {}, [], []
        for pid, side, mes in zip(pics, ("prev", "month"), (ctx.mes_ant, ctx.mes)):
            rows = sorted(data.get(side) or [], key=lambda r: -val(r))[:10]
            if rows:
                ph = D.shp(s, pid); cw = 1600; ch = int(cw * ph.height / ph.width)  # mesma proporção da caixa: nada é cortado
                D.put_image(s, pid, bar_chart(str(ctx.work / f"{key}-{side}.png"), [r["name"] for r in rows], [val(r) for r in rows], fmt_v, cw, ch))
            else:
                ph = D.shp(s, pid); D.note(s, ph.left, ph.top, ph.width, ph.height, f"Colar o print de {mes}"); D.delete(s, pid)
                falta.append(mes); motivos.append((sem_dado(key, side), mes))
        if falta:
            D.tag(s); ctx.manual("SEO", f"{what}: {' e '.join(falta)}", juntar_motivos(motivos))
    if tem("seo_publico"): age_gender_slide(D, ctx, D.S(19), ga.get("demo"))


# ---------------------------------------------------------------- modelo local (Casa Faria)
LOCAL_ROWS = {  # chave: (rótulo, formato, sobe_é_bom)
    "alcance": ("Alcance", num, True), "impressoes": ("Impressões", num, True), "investimento": ("Investimento", brl, True),
    "conversoes": ("Conversões", num, True), "custo_conv": ("Custo/Conv.", brl, False), "ctr": ("CTR todos", pct, True),
    "cliques": ("Cliques", num, True), "engajamento": ("Engajamento com as publicações", num, True),
    "taxa_engajamento": ("Taxa de engajamento", pct, True), "custo_engajamento": ("Custo de engajamento", brl, False),
    "visitas_perfil": ("Visitas ao perfil", num, True), "custo_visita": ("Custo/Visita", brl, False),
    "novos_seguidores": ("Novos seguidores", num, True), "conversas": ("Conversas", num, True),
    "mensagens": ("Mensagens", num, True), "compras": ("Compras", num, True), "custo_compra": ("Custo/Compra", brl, False),
    "total_conv": ("Total conv.", num, True), "custo_total_conv": ("Custo/Conv.", brl, False),
    "faturamento": ("Faturamento", brl, True), "roas": ("ROAS", lambda v: num(v, 2), True),
    "video_p25": ("Visualização 25%", num, True), "video_p50": ("Visualização 50%", num, True),
    "video_p75": ("Visualização 75%", num, True), "video_p95": ("Visualização 95%", num, True),
}
GOOGLE_ROWS = {"impressoes": ("Impressões", num, True), "cliques": ("Cliques", num, True), "ctr": ("CTR", pct, True),
               "conversoes": ("Conversões", num, True), "custo_conv": ("Custo/Conv.", brl, False),
               "investimento": ("Investimento", brl, True)}
GOOGLE_PADRAO = [{"titulo": "Google Ads", "filtro": "", "linhas": list(GOOGLE_ROWS)}]
COMPRA, COMPRA_VALOR = "actions_omni_purchase", "action_values_omni_purchase"
CONVERSA = "actions_onsite_conversion_messaging_conversation_started_7d"
BASE_KEYS = {"alcance", "impressoes", "investimento", "conversoes", "custo_conv", "ctr", "cliques", "engajamento",
             "taxa_engajamento", "custo_engajamento", "visitas_perfil", "custo_visita", "novos_seguidores", "conversas", "mensagens"}


def pick_result(pref, *metric_dicts):
    if pref and pref != "auto": return pref
    best, val = "actions_lead", -1
    for k in RESULTS:
        v = max((m.get(k) or 0) for m in metric_dicts) if metric_dicts else 0
        if v > val: best, val = k, v
    return best


def meta_block(d, filtro, side):
    """Métricas da Meta de um lado (month/prev): do meta_month (alcance real) e, para o que faltar, das
    somas diárias. filtro = trecho do nome da campanha ('' = conta inteira)."""
    meta = d.get("meta") or {}
    mm, f = meta.get("metaMonth") or {}, filtro.lower()
    if f:
        rows = [c[side] for c in mm.get("campaigns", []) if c.get(side) and f in c["name"].lower()]
        month = {}
        for r in rows:
            for k, v in r.items(): month[k] = month.get(k, 0) + v
        month = month or None
        daily = {}
        for c in meta.get("campaigns", []):
            if f in c["name"].lower():
                for k, v in c[side].items(): daily[k] = daily.get(k, 0) + v
    else:
        month = mm.get(side)
        daily = (meta.get("daily") or {}).get(side, {})
    return month, daily


def local_table_rows(d, tabela, result_pref):
    out = []
    sides = {}
    for side in ("prev", "month"):
        mm, daily = meta_block(d, tabela.get("filtro", ""), side)
        sides[side] = (mm, daily)
    pref = tabela.get("resultado") or result_pref
    res = pick_result(pref, *(x for s in sides.values() for x in s if x))
    if pref == "auto": res = "auto"  # conversão = resultado do objetivo de cada campanha

    def per_campaign(side):
        """Soma, campanha a campanha, o maior entre leads, conversas e compras (o 'resultado' do
        Gerenciador: campanha de WhatsApp conta conversas, de formulário conta leads)."""
        meta, f = d.get("meta") or {}, tabela.get("filtro", "").lower()
        src = [c[side] for c in (meta.get("metaMonth") or {}).get("campaigns", []) if c.get(side) and f in c["name"].lower()]
        if not src: src = [c[side] for c in meta.get("campaigns", []) if c.get(side) and f in c["name"].lower()]
        return sum(max((m.get(k) or 0) for k in RESULTS) for m in src) if src else None

    def g(side, key):
        if key == "auto": return per_campaign(side)
        mm, daily = sides[side]
        if key == "reach": return mm.get("reach") if mm else None
        if mm and key in mm: return mm[key]
        if key in daily: return daily[key]
        if mm and key.startswith(("actions_", "video_")): return 0
        return daily.get(key, 0) if daily else None

    def val(side, k):
        imp, spend = g(side, "impressions"), g(side, "spend")
        r = g(side, res); eng = g(side, "actions_post_engagement"); clk = g(side, "clicks")
        return {
            "alcance": g(side, "reach"), "impressoes": imp, "investimento": spend, "conversoes": r,
            "custo_conv": (spend / r) if spend is not None and r else None,
            "ctr": (clk / imp * 100) if clk is not None and imp else None, "cliques": clk,
            "engajamento": eng, "taxa_engajamento": (eng / imp * 100) if eng is not None and imp else None,
            "custo_engajamento": (spend / eng) if spend is not None and eng else None,
            "visitas_perfil": None, "custo_visita": None, "novos_seguidores": None,
            "conversas": g(side, CONVERSA), "mensagens": g(side, CONVERSA),
        }[k] if k in BASE_KEYS else extra(side, k, spend)

    def extra(side, k, spend):
        buy, value, msg = g(side, COMPRA), g(side, COMPRA_VALOR), g(side, CONVERSA)
        tot = (buy or 0) + (msg or 0) if buy is not None or msg is not None else None
        if k.startswith("video_"): return g(side, k)
        return {"compras": buy, "custo_compra": (spend / buy) if spend is not None and buy else None,
                "total_conv": tot, "custo_total_conv": (spend / tot) if spend is not None and tot else None,
                "faturamento": value, "roas": (value / spend) if value is not None and spend else None}[k]
    for k in tabela["linhas"]:
        label, f, up = LOCAL_ROWS[k]
        out.append((label, val("prev", k), val("month", k), f, up))
    return out, res


def google_table_rows(d, tabela):
    """Linhas de uma tabela do Google Ads: conta inteira (filtro vazio) ou as campanhas cujo nome contém o filtro."""
    g, f = d.get("google") or {}, (tabela.get("filtro") or "").lower()
    def side(k):
        if not f: return (g.get("totals") or {}).get(k) or {}
        out = {}
        for c in g.get("campaigns", []):
            if f in c["name"].lower():
                for m, v in (c.get(k) or {}).items(): out[m] = out.get(m, 0) + (v or 0)
        return out
    def val(m, k):
        imp, clk, conv, spend = m.get("impressions"), m.get("clicks"), m.get("conversions"), m.get("spend")
        return {"impressoes": imp, "cliques": clk, "ctr": (clk / imp * 100) if clk is not None and imp else None,
                "conversoes": conv, "custo_conv": (spend / conv) if spend is not None and conv else None,
                "investimento": spend}[k]
    a, b = side("prev"), side("month")
    return [(GOOGLE_ROWS[k][0], val(a, k), val(b, k), GOOGLE_ROWS[k][1], GOOGLE_ROWS[k][2]) for k in tabela["linhas"]]


def funnel_steps(ctx):
    """Etapas do funil do perfil: Leads gerenciador → Leads recebidos → etapas do CRM → vendas → faturamento."""
    p = ctx.p
    etapas = p.get("funil_etapas") or [p.get("funil_meio") or {"rotulo": "NEGOCIAÇÕES", "etapas": ["Negociação", "Proposta"]}]
    return etapas, p.get("funil_vendas", True), p.get("funil_faturamento", True)


PERDA = re.compile(r"perd|desist|cancel|descart", re.I)


def crm_counts(ctx, side):
    """Leads recebidos, cada etapa do funil e vendas do CRM num lado (month/prev); None sem CRM."""
    d, p = ctx.d, ctx.p
    if not (d["available"]["crm"] and d.get("crm") and "funil" not in p["manual"]): return None
    c = d["crm"].get(side) or {}
    etapas, _, _ = funnel_steps(ctx)
    by = c.get("byStage") or {}
    # funil acumulado: quem está na etapa ou já passou dela (na ordem das etapas do CRM), sem as perdas
    ordem = [x for x in (d["crm"].get("stages") or []) if not PERDA.search(x)]
    pos = lambda nome: next((i for i, x in enumerate(ordem) if x.lower() == nome.lower()), None)
    def acum(et):
        idx = [i for i, x in enumerate(ordem) if any(e.lower() in x.lower() for e in et["etapas"])]
        if not idx: return sum(v for k, v in by.items() if any(e.lower() in k.lower() for e in et["etapas"]))
        return sum(v for k, v in by.items() if pos(k) is not None and pos(k) >= min(idx))
    return {"leads": c.get("leads"), "mids": [acum(et) for et in etapas], "sales": c.get("sales"), "value": c.get("salesValue")}


def funnel_slide(D, ctx, meta_leads):
    """Slide 'Resultado geral' do modelo local: só os cards do funil do cliente, em linha, com a taxa entre as etapas."""
    d, p, s, st = ctx.d, ctx.p, D.S(4), D.set_text
    etapas, com_vendas, com_fat = funnel_steps(ctx)
    goo = ((d.get("google") or {}).get("totals") or {}).get("month", {})
    gerenciador = (meta_leads or 0) + (goo.get("conversions") or 0)
    c = crm_counts(ctx, "month")
    steps = [("LEADS GERENCIADOR", gerenciador), ("LEADS RECEBIDOS", c["leads"] if c else None)]
    steps += [(et["rotulo"], c["mids"][i] if c else None) for i, et in enumerate(etapas)]
    if com_vendas: steps.append((p.get("rotulo_vendas", "VENDAS"), c["sales"] if c else None))
    st(s, 77, "● RESULTADO GERAL"); st(s, 79, p.get("funil_titulo") or "Funil de leads")
    st(s, 80, f"{ctx.mes.capitalize()} de {ctx.ano}")
    # o template é a árvore das métricas gerais: tira as linhas (imagem) e usa um card como molde
    D.delete(s, 81)
    molde = (94, 95, 96)
    sobra = [i for i in range(82, 115) if i not in molde]
    D.delete(s, *sobra)
    n = len(steps)
    IN = 914400
    left, width, top, h, gap = 1630000, 8940000, int(2.45 * IN), int(1.45 * IN), int(0.62 * IN)
    w = (width - gap * (n - 1)) // n

    def card(x, cw, y, lab, txt, last=False):
        bx, t, val = (D.shp(s, k) for k in molde) if last else (D.clone(s, k) for k in molde)
        bx.left, bx.top, bx.width, bx.height = Emu(x), Emu(y), Emu(cw), Emu(h)
        for sh, yy, hh, size in ((t, y + int(0.17 * IN), int(0.42 * IN), 10), (val, y + int(0.68 * IN), int(0.55 * IN), 26)):
            sh.left, sh.width, sh.top, sh.height = Emu(x + 60000), Emu(cw - 120000), Emu(yy), Emu(hh)
            sh.text_frame.word_wrap = True
        st(s, t.shape_id, lab); st(s, val.shape_id, txt)
        for sh, size in ((t, 10), (val, 26)):
            for para in sh.text_frame.paragraphs:
                para.alignment = PP_ALIGN.CENTER
                for r in para.runs: r.font.size = Pt(size)

    fat_card = com_fat
    for i, (lab, v) in enumerate(steps):
        x = left + i * (w + gap)
        card(x, w, top, lab, num(v) if v is not None else "—", last=(i == n - 1 and not fat_card))
        if i:  # seta com a taxa da etapa anterior para esta (a partir dos leads recebidos)
            prev = steps[i - 1][1]
            taxa = pct(v / prev * 100, 0) if i >= 2 and v is not None and prev else ("" if i == 1 else "—%")
            D.note(s, x - gap, top + int(0.35 * IN), gap, int(0.3 * IN), "→", size=16)
            if taxa: D.note(s, x - gap, top + int(0.75 * IN), gap, int(0.3 * IN), taxa, size=11, color=BLUE)
    if fat_card:
        fat = c["value"] if c else None
        fw = int(2.9 * IN)
        card(left + (width - fw) // 2, fw, top + h + int(0.55 * IN), "FATURAMENTO", brl(fat) if fat is not None else "R$ —", last=True)
    und = (d.get("crm") or {}).get("undated") or 0
    if c and und:
        ctx.manual("Resultado geral", f"conferir {und} leads sem data na planilha",
                   f"a planilha de leads tem {und} linhas sem data de entrada, que ficam fora de {ctx.mes}" +
                   (" (por isso o funil saiu zerado)" if not c["leads"] else ""))
    if not c:
        nomes = ", ".join(x[0].lower() for x in steps[1:]) + (" e faturamento" if com_fat else "")
        D.tag(s, "PREENCHER MANUALMENTE: " + nomes.upper())
        ctx.manual("Resultado geral", f"funil ({nomes})",
                   "o CRM ou a planilha de leads do cliente não está conectada no dash (ou está com erro)")


def crm_comparison(D, ctx, s, titulo, a_side, b_side):
    """Comparativo do CRM (leads, etapas e vendas) entre dois lados; sem dado = '—' para preencher."""
    etapas, com_vendas, _ = funnel_steps(ctx)
    a, b = (crm_counts(ctx, a_side) if a_side else None), crm_counts(ctx, b_side)
    labels = ["Leads"] + [et["rotulo"].capitalize() for et in etapas] + ([ctx.p.get("rotulo_vendas", "VENDAS").capitalize()] if com_vendas else [])
    def vals(c): return ([c["leads"]] + c["mids"] + ([c["sales"]] if com_vendas else [])) if c else [None] * len(labels)
    rows = [(lab, x, y, num, True) for lab, x, y in zip(labels, vals(a), vals(b))]
    fill_comparison(D, s, ctx, "● RESULTADO GERAL", titulo, rows)
    return a is not None and b is not None


def extra_slide(D, ctx, ex):
    """Slide que o dash não tem (perfil.slides_extras): tabela para preencher ou moldura para o print."""
    titulo = ex.get("titulo", "").replace("{mes}", ctx.mes).replace("{mes_ant}", ctx.mes_ant)
    if ex.get("tipo") == "tabela":
        s = D.duplicate(ctx.comp_limpo); rows, auto = [], False
        for ln in ex.get("linhas", []):
            if isinstance(ln, dict) and ln.get("meta") in LOCAL_ROWS:
                r, _ = local_table_rows(ctx.d, {"filtro": ln.get("filtro", ""), "linhas": [ln["meta"]]}, ctx.p.get("resultado", "auto"))
                lab, x, y, f, up = r[0]; rows.append((ln.get("rotulo") or lab, x, y, f, up)); auto = True
            else:
                rows.append((ln.get("rotulo") if isinstance(ln, dict) else ln, None, None, num, True))
        ctx.faltam_motivo = ex.get("motivo") or "não existe fonte desse dado no dash"
        fill_comparison(D, s, ctx, f"● {ex.get('secao', 'RESULTADO GERAL').upper()}", titulo, rows)
        del ctx.faltam_motivo
        return s
    s = D.duplicate(D.S(12)); st = D.set_text
    st(s, 419, f"● {ex.get('secao', 'RESULTADO GERAL').upper()}"); st(s, 421, titulo)
    D.shp(s, 421).width = Emu(5600000)
    st(s, 422, ex.get("subtitulo") or f"{ctx.mes.capitalize()} de {ctx.ano}"); D.widen_right(s, 422, 3400000)
    ph = D.shp(s, 424); D.note(s, ph.left, ph.top, ph.width, ph.height, ex.get("dica") or f"Colar o print de {ctx.mes}")
    D.delete(s, 424); D.tag(s)
    ctx.manual(titulo, ex.get("dica") or "colar o print", ex.get("motivo") or "não existe fonte desse dado no dash")
    return s


def build_local(D, ctx):
    d, p = ctx.d, ctx.p
    S, st = D.S, D.set_text
    has_google = d["available"]["google"]
    # sem nenhuma mídia no dash, o padrão continua: tabela da Meta e criativos para preencher à mão
    has_meta = bool(d["available"].get("meta")) or not has_google
    funil = not p.get("sem_funil")
    extras = p.get("slides_extras") or []
    def ex_titles(where): return [e["titulo"].split(" (")[0] for e in extras if e.get("apos", "resultado") == where and e.get("tipo") == "tabela"]
    tables = (p.get("tabelas_meta") or []) if has_meta else []
    gtables = (p.get("tabelas_google") or GOOGLE_PADRAO) if has_google else []
    plats = (["Meta Ads"] if tables else []) + (["Google Ads"] if gtables else [])
    sub1 = " · ".join(plats + ex_titles("metricas"))
    sections = [("Métricas Ads", sub1)]
    if has_meta: sections.append(("Melhores criativos", "Os anúncios com mais conversões"))
    if funil: sections.append(("Resultado geral", "Leads · Funil de vendas"))
    sections.append(("Alinhamento", "Próximos passos"))
    cover_index_close(D, ctx, f"Os resultados do mês em {' e '.join(plats) or 'mídia paga'}, "
                      f"comparados com {ctx.mes_ant} de {ctx.ano if ctx.mes != 'janeiro' else ctx.ano - 1}.",
                      " · ".join(x[0] for x in sections), sections)
    l0 = (tables[0]["linhas"] if tables else gtables[0]["linhas"] if gtables else [])
    sub_m = ("Alcance, impressões, investimento e conversões" if "alcance" in l0 else
             "Impressões, cliques, investimento e conversões" if "cliques" in l0 else "Investimento e resultados")
    opener(D, S(3), OPENERS[3], "01", "Métricas Ads", f"{sub_m} de {ctx.mes}.",
           [x.upper() for x in plats])

    ctx.comp_limpo = D.duplicate(S(5))  # molde para tabelas extras e comparativos do CRM (fica fora do relatório)
    n_tab = len(tables) + len(gtables)
    slides = [S(5)] + [D.duplicate(S(5)) for _ in range(max(n_tab, 1) - 1)]
    main_res, meta_total = None, {"prev": 0, "month": 0}
    for i, t in enumerate(tables):
        rows, res = local_table_rows(d, t, p.get("resultado", "auto"))
        main_res = main_res or res
        fill_comparison(D, slides[i], ctx, "● META ADS", t["titulo"], rows, fonte="meta")
        for side, idx in (("prev", 1), ("month", 2)):
            conv = next((r[idx] for r in rows if r[0] in ("Conversões", "Total conv.")), None)
            if conv: meta_total[side] += conv
    for j, t in enumerate(gtables):
        fill_comparison(D, slides[len(tables) + j], ctx, "● GOOGLE ADS", t["titulo"], google_table_rows(d, t), fonte="google")
    if not n_tab:
        D.tag(slides[0]); ctx.manual("Métricas Ads", "tabela de mídia", "nem a Meta nem o Google Ads estão conectados no dash")

    order = [S(1), S(2), S(3)] + slides + [extra_slide(D, ctx, e) for e in extras if e.get("apos") == "metricas"]
    n = 2
    if has_meta:
        opener(D, S(10), OPENERS[10], f"0{n}", "Melhores criativos", "Os anúncios da Meta que mais trouxeram conversões no mês.", ["META ADS"])
        creatives_slide(D, ctx, main_res or "actions_lead", "conversões")
        order += [S(10), S(7)] + [extra_slide(D, ctx, e) for e in extras if e.get("apos") == "criativos"]
        n += 1
    if funil:
        opener(D, S(13), OPENERS[13], f"0{n}", "Resultado geral", "Leads do mês e o funil até a venda.", ["LEADS", "FUNIL DE VENDAS"])
        funnel_slide(D, ctx, meta_total["month"])
        order += [S(13), S(4)]
        if p.get("funil_comparativo"):
            sem_crm = "o CRM ou a planilha de leads do cliente não está conectada no dash (ou está com erro)"
            s1 = D.duplicate(ctx.comp_limpo)
            ctx.faltam_motivo = sem_crm
            crm_comparison(D, ctx, s1, f"{ctx.mes_ant.capitalize()} × {ctx.mes}", "prev", "month")
            s2 = D.duplicate(ctx.comp_limpo)
            ok = crm_comparison(D, ctx, s2, f"{ctx.mes.capitalize()} de {ctx.ano - 1} × {ctx.ano}", None, "month")
            del ctx.faltam_motivo
            st(s2, 126, f"{ctx.mes[:3].capitalize()} {str(ctx.ano - 1)[2:]} – {ctx.mes[:3].capitalize()} {str(ctx.ano)[2:]}")
            st(s2, 128, f"{ctx.mes[:3].upper()} {ctx.ano - 1}"); st(s2, 129, f"{ctx.mes[:3].upper()} {ctx.ano}")
            if crm_counts(ctx, "month"):
                D.tag(s2, "PREENCHER MANUALMENTE: " + f"{ctx.mes} de {ctx.ano - 1}".upper())
            ctx.manual("Comparativo do CRM", f"leads e etapas de {ctx.mes} de {ctx.ano - 1}", "o dash não guarda o CRM do ano anterior")
            order += [s1, s2]
        n += 1
    order += [extra_slide(D, ctx, e) for e in extras if e.get("apos", "resultado") == "resultado"]
    if "revisao_planejamento" in p["manual"]:
        ctx.manual("Revisão do planejamento", "texto do slide", "é texto do time, não existe fonte de dados")
    alignment(D, ctx, f"0{n}")
    order += [S(22), S(23)]
    D.order(order)


def replace_everywhere(prs, old, new):
    """Troca um texto em todos os slides (caixas, grupos e tabelas), mantendo a formatação."""
    def frames(shapes):
        for sh in shapes:
            if sh.shape_type == 6: yield from frames(sh.shapes)  # grupo
            if sh.has_text_frame: yield sh.text_frame
            if getattr(sh, "has_table", False) and sh.has_table:
                for row in sh.table.rows:
                    for cell in row.cells: yield cell.text_frame
    for slide in prs.slides:
        for tf in frames(slide.shapes):
            for p in tf.paragraphs:
                for r in p.runs:
                    if old in r.text: r.text = r.text.replace(old, new)


def ga4_gap(ctx):
    """Dias do mês em que o GA4 quase não registrou visitas (< 5% de um dia normal). None se forem menos de 3."""
    import datetime as dt
    g = ctx.d.get("ga4") or {}
    if "days" not in g: return None
    by = {x["date"]: x["sessions"] or 0 for x in g["days"]}
    f, t = (dt.date.fromisoformat(ctx.d["period"][k]) for k in ("from", "to"))
    todos = [(f + dt.timedelta(i)).isoformat() for i in range((t - f).days + 1)]
    vals = sorted(v for v in by.values() if v > 0)
    if not vals: return todos
    normal = vals[len(vals) * 3 // 4]  # percentil 75: robusto quando metade do mês está zerada
    mortos = [d for d in todos if by.get(d, 0) < normal * 0.05]
    return mortos if len(mortos) >= 3 else None


def dias_txt(dias):
    """['2026-11-18', ..., '2026-11-30'] -> 'de 18/11 a 30/11' (intervalos seguidos)."""
    import datetime as dt
    ds = sorted(dt.date.fromisoformat(x) for x in dias)
    blocos, ini, ant = [], ds[0], ds[0]
    for x in ds[1:] + [None]:
        if x is not None and (x - ant).days == 1: ant = x; continue
        blocos.append(ini.strftime("%d/%m") if ini == ant else f"{ini.strftime('%d/%m')} a {ant.strftime('%d/%m')}")
        if x is not None: ini = ant = x
    return ("de " if "a" in blocos[0] else "em ") + ", ".join(blocos)


SOURCE_LABELS = {"meta": "Meta Ads", "google": "Google Ads", "ga4": "GA4", "gsc": "Search Console",
                 "shopify": "Shopify", "nuvemshop": "Nuvemshop", "tray": "Tray"}


def coverage_check(ctx):
    """Avisa quando o dash não tem todos os dias do mês (ou do anterior) de uma fonte usada."""
    d, cov = ctx.d, ctx.d.get("coverage") or {}
    used = [k for k, on in (("meta", d["available"].get("meta")), ("google", d["available"].get("google")),
                            ("ga4", d["available"].get("ga4")), ("gsc", d["available"].get("gsc"))) if on]
    if d.get("store"): used.append(d["store"]["kind"])
    avisos = []
    for m in used:
        c, label = cov.get(m), SOURCE_LABELS.get(m, m)
        if not c: continue
        traffic = m in ("ga4", "gsc")  # têm linha todo dia; anúncios e lojas só nos dias com gasto ou pedido
        if m in SOURCE_LABELS and m not in ("meta", "google", "ga4", "gsc"): continue  # loja: dia sem pedido é normal
        if m == "ga4" and getattr(ctx, "ga4_gap", None): pass  # já avisado com os dias
        elif traffic and d["period"]["complete"] and c["month"] < c["monthDays"]:
            avisos.append(f"{label} tem dados de só {c['month']} dos {c['monthDays']} dias de {ctx.mes} no dash (a plataforma não "
                          f"registrou nada nesses dias ou a sincronização falhou): os números de {label} deste mês ficam abaixo do real. "
                          "Conferir na plataforma.")
        if (c["prev"] < c["prevDays"]) if traffic else (c.get("first", "") > d["period"]["prevFrom"]):
            desde = ctx.first(m)
            if m in ctx.sem_variacao:
                avisos.append(f"{label} só tem dados desde {desde}, então {ctx.mes_ant} está incompleto ({c['prev']} de "
                              f"{c['prevDays']} dias). A variação já saiu do slide, que mostra \"Campanha iniciada em "
                              f"{ctx.sem_variacao[m]}\"; os números de {ctx.mes_ant} continuam lá. Conferir se faz sentido.")
            elif desde:
                avisos.append(f"{label} só tem dados desde {desde} (antes disso a conta não tinha dado: o cliente "
                              f"começou depois ou a fonte foi ligada ao dash com histórico curto), então {ctx.mes_ant} "
                              f"está incompleto ({c['prev']} de {c['prevDays']} dias) e a comparação com {ctx.mes_ant} "
                              "não é justa. Tirar a variação do slide ou explicar ao cliente.")
            else:
                avisos.append(f"{label} tem só {c['prev']} dos {c['prevDays']} dias de {ctx.mes_ant} no dash: a "
                              f"comparação com {ctx.mes_ant} não é justa. Tirar a variação do slide ou explicar ao cliente.")
    for a in reversed(avisos): ctx.aviso(a)


# ---------------------------------------------------------------- principal
def main():
    ap = argparse.ArgumentParser(description="Relatório mensal da OAK a partir do dash")
    ap.add_argument("cliente", nargs="?", default=""); ap.add_argument("mes", nargs="?", default="")
    ap.add_argument("--saida", default=str(Path.cwd() / "relatorios")); ap.add_argument("--json", help="usar um JSON salvo (sem API)")
    ap.add_argument("--listar", action="store_true", help="lista os clientes do dash (slug, nome, modelo, status)")
    args = ap.parse_args()
    if args.listar or not args.cliente:
        with api_get(API + "/clients") as r:
            for c in json.load(r)["clients"]:
                print(f"{c['slug']}\t{c['name']}\t{c['modelo']}\t{c['status']}")
        return
    data = json.loads(Path(args.json).read_text(encoding="utf-8")) if args.json else fetch(args.cliente, args.mes)
    prof = profile(data["client"]["slug"], data)
    oakrel.set_currency(data["client"].get("currency"))
    ctx = Ctx(data, prof)
    out_dir = Path(args.saida); out_dir.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory() as tmp:
        ctx.work = Path(tmp)
        D = Deck(Presentation(str(template_path())))
        (build_ecommerce if prof["modelo"] == "ecommerce" else build_local)(D, ctx)
        if oakrel.CUR["code"] != "BRL":  # textos fixos do template ("R$ —", rótulos)
            replace_everywhere(D.prs, "R$", oakrel.CUR["sym"])
        coverage_check(ctx)
        name = f"{data['client']['slug']}-{data['period']['month']}"
        out = out_dir / f"{name}.pptx"
        D.prs.save(str(out))
        (out_dir / f"{name}.dados.json").write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    if not data["period"]["complete"]:
        ctx.pend.insert(0, f"Atenção: {ctx.mes} ainda não acabou (dados até {data['period']['to']})")
    title = f"OAK - Relatório mensal - {data['client']['name']} - {ctx.mes.capitalize()} {ctx.ano} -dash"
    # onde salvar no Drive: <pasta do cliente>/<ano>/Relatórios/<MM - Mês> (pasta do cliente vem do perfil)
    mm = MESES.index(ctx.mes) + 1
    drive = {"pasta_cliente": prof.get("pasta_drive") or None,
             "caminho": [str(ctx.ano), "Relatórios", f"{mm:02d} - {ctx.mes.capitalize()}"]}
    result = {"titulo": title, "arquivo": str(out), "modelo": prof["modelo"], "drive": drive, "pendencias": ctx.pend}
    (out_dir / f"{name}.pendencias.json").write_text(json.dumps(result, ensure_ascii=False, indent=2), encoding="utf-8")
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
