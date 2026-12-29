#!/usr/bin/env python3
"""Gera uma página estática por anúncio publicado (/imovel/<numero>-<slug>/) e atualiza o sitemap.
Lê a mesma lista pública que o site usa (action=listPublic). Se a leitura falhar ou vier vazia,
não mexe em nada (nunca apaga páginas por causa de uma falha de rede)."""
import json, os, re, shutil, sys, unicodedata, urllib.request, datetime
from html import escape

API = "https://script.google.com/macros/s/AKfycbx0psS6MZFW7E6o_aimSzdgbwhBSNT70tvFtQtxEGCKDC-Qt8y4GpbSCJKNj2DY_QeUaw/exec?action=listPublic"
SITE = "https://www.aliancajfcnegocios.com.br"
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

def slugify(s):
    s = unicodedata.normalize("NFD", str(s or ""))
    s = "".join(c for c in s if unicodedata.category(c) != "Mn").lower()
    s = re.sub(r"[^a-z0-9]+", "-", s).strip("-")[:80]
    return s or "imovel"

def caminho(l):
    partes = " ".join(str(x) for x in [l.get("tipoImovel"), l.get("bairro"), l.get("cidade")] if x)
    return f"{l.get('numero') or '0'}-{slugify(partes)}"

def brl(v):
    return "R$ " + f"{float(v):,.0f}".replace(",", ".")

def preco(l):
    fin = (l.get("finalidade") or "").lower()
    so_loc = "loca" in fin and "venda" not in fin
    pv = l.get("valorLocacao") if so_loc and float(l.get("valorLocacao") or 0) > 0 else l.get("valor")
    try:
        if not pv or float(pv) <= 0: return None, so_loc
        return float(pv), so_loc
    except Exception:
        return None, so_loc

def fotos(l):
    saida = []
    for u in str(l.get("fotoUrl") or "").split(";"):
        u = u.strip().split("#amb=")[0]
        if not u: continue
        m = re.search(r"drive\.google\.com/(?:uc\?[^#]*?\bid=|file/d/)([\w-]+)", u)
        saida.append(f"https://drive.google.com/thumbnail?id={m.group(1)}&sz=w1200" if m else u)
    return saida

def num(l, k):
    try:
        v = float(l.get(k) or 0)
        return int(v) if v == int(v) else v
    except Exception:
        return 0

def pagina(l):
    tipo = l.get("tipoImovel") or "Imóvel"
    bairro, cidade = l.get("bairro") or "", l.get("cidade") or ""
    local = ", ".join(x for x in [bairro, cidade] if x)
    fin = (l.get("finalidade") or "").lower()
    acao = "para alugar" if ("loca" in fin and "venda" not in fin) else "à venda"
    p, so_loc = preco(l)
    preco_txt = (brl(p) + ("/mês" if so_loc else "")) if p else "Consulte"
    titulo = f"{tipo} {acao} em {local} — Aliança JFC Negócios"[:110]
    desc_txt = re.sub(r"\s+", " ", str(l.get("descricao") or "")).strip()
    meta = (f"{tipo} {acao} em {local}. {preco_txt}. " + desc_txt)[:158].rstrip()
    url = f"{SITE}/imovel/{caminho(l)}/"
    fts = fotos(l)
    img = fts[0] if fts else f"{SITE}/assets/logo-mark.png"
    dados = []
    for rot, k, suf in [("Área construída", "areaConstruida", " m²"), ("Área do terreno", "areaTerreno", " m²"),
                        ("Dormitórios", "dormitorios", ""), ("Suítes", "suites", ""),
                        ("Banheiros", "banheiros", ""), ("Vagas", "vagas", "")]:
        v = num(l, k)
        if v: dados.append(f"<li><strong>{rot}:</strong> {v}{suf}</li>")
    comod = str(l.get("comodidades") or "").replace(";", ",").strip()
    ld = {"@context": "https://schema.org", "@type": "RealEstateListing", "name": titulo, "url": url,
          "description": meta, "image": fts[:6] or [img],
          "datePosted": datetime.date.today().isoformat(),
          "provider": {"@type": "RealEstateAgent", "name": "Aliança JFC Negócios", "url": SITE + "/", "telephone": "+55-11-98455-6597"}}
    if p:
        ld["offers"] = {"@type": "Offer", "price": int(p), "priceCurrency": "BRL", "url": url}
    wa = "https://wa.me/5511984556597?text=" + urllib.request.quote(f"Olá! Tenho interesse no imóvel código {l.get('numero')} ({tipo} em {local}).")
    gal = "".join(f'<img src="{escape(f)}" alt="{escape(tipo)} em {escape(local)} — foto {i+1}" loading="{"eager" if i==0 else "lazy"}">' for i, f in enumerate(fts[:12]))
    desc_html = "".join(f"<p>{escape(x)}</p>" for x in str(l.get("descricao") or "").split("\n") if x.strip())
    return f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{escape(titulo)}</title>
<meta name="description" content="{escape(meta)}">
<link rel="canonical" href="{url}">
<meta name="robots" content="index,follow,max-image-preview:large">
<meta property="og:type" content="website">
<meta property="og:locale" content="pt_BR">
<meta property="og:site_name" content="Aliança JFC Negócios">
<meta property="og:title" content="{escape(titulo)}">
<meta property="og:description" content="{escape(meta)}">
<meta property="og:url" content="{url}">
<meta property="og:image" content="{escape(img)}">
<script type="application/ld+json">{json.dumps(ld, ensure_ascii=False).replace("</", "<\\/")}</script>
<style>
body{{margin:0;font-family:Poppins,Arial,sans-serif;background:#FAF9F5;color:#16211C;line-height:1.6}}
header{{background:#123F32;color:#fff;padding:14px 20px}}header a{{color:#fff;text-decoration:none;font-weight:700}}
main{{max-width:900px;margin:0 auto;padding:24px 18px 60px}}
.gal{{display:grid;grid-template-columns:repeat(auto-fill,minmax(260px,1fr));gap:10px;margin:18px 0}}
.gal img{{width:100%;height:200px;object-fit:cover;border-radius:10px}}
.preco{{font-size:28px;font-weight:700;color:#1B5E4A}}
ul{{padding-left:18px}}
.btn{{display:inline-block;background:#2E9A52;color:#fff;padding:12px 22px;border-radius:999px;text-decoration:none;font-weight:600;margin:6px 8px 6px 0}}
.btn.alt{{background:#1B5E4A}}
small{{color:#5b6b63}}
</style>
</head>
<body>
<header><a href="/">Aliança JFC Negócios</a> · CRECI 50.130J</header>
<main>
<nav><small><a href="/">Início</a> › <a href="/#imoveis">Anúncios</a> › Código {escape(str(l.get("numero") or ""))}</small></nav>
<h1>{escape(tipo)} {acao} em {escape(local)}</h1>
<p class="preco">{escape(preco_txt)}</p>
<div class="gal">{gal}</div>
<ul>{"".join(dados)}</ul>
{f"<p><strong>Comodidades:</strong> {escape(comod)}</p>" if comod else ""}
{desc_html}
<p><a class="btn" href="{wa}" target="_blank" rel="noopener">Falar no WhatsApp</a><a class="btn alt" href="/#imoveis">Ver todos os anúncios</a></p>
<p><small>Aliança JFC Negócios — consultoria imobiliária. CRECI 50.130J. Código do anúncio: {escape(str(l.get("numero") or ""))}.</small></p>
</main>
</body>
</html>
"""

# ---------------- GALPÕES: páginas por cidade, região e índice ----------------
def rs(v):
    return "R$ " + f"{float(v):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

def lista_galpoes():
    try:
        req = urllib.request.Request(API.replace("listPublic", "listGalpoesPublic"), headers={"User-Agent": "Mozilla/5.0"})
        d = json.load(urllib.request.urlopen(req, timeout=60))
        if d.get("ok") and d.get("data"):
            return d["data"]
    except Exception as e:
        print("Galpões do painel indisponíveis, usando galpoes.json:", e)
    try:
        return json.load(open(os.path.join(ROOT, "galpoes.json"), encoding="utf-8"))
    except Exception:
        return []

CSS_G = """body{margin:0;font-family:Poppins,Arial,sans-serif;background:#FAF9F5;color:#16211C;line-height:1.6}
header{background:#123F32;color:#fff;padding:14px 20px}header a{color:#fff;text-decoration:none;font-weight:700}
main{max-width:980px;margin:0 auto;padding:24px 18px 60px}
table{width:100%;border-collapse:collapse;margin:16px 0;font-size:14px;background:#fff}
th,td{border:1px solid #dfe5e1;padding:8px 10px;text-align:left}th{background:#e8efe9}
.btn{display:inline-block;background:#2E9A52;color:#fff;padding:12px 22px;border-radius:999px;text-decoration:none;font-weight:600;margin:6px 8px 6px 0}
.btn.alt{background:#1B5E4A}small{color:#5b6b63}ul.links{columns:2;padding-left:18px}"""

def cab(titulo, meta, url, h1, corpo, ld=None):
    ldx = f'<script type="application/ld+json">{json.dumps(ld, ensure_ascii=False).replace("</", "<\\/")}</script>' if ld else ""
    return f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{escape(titulo)}</title>
<meta name="description" content="{escape(meta)}">
<link rel="canonical" href="{url}">
<meta name="robots" content="index,follow">
<meta property="og:type" content="website">
<meta property="og:locale" content="pt_BR">
<meta property="og:site_name" content="Aliança JFC Negócios">
<meta property="og:title" content="{escape(titulo)}">
<meta property="og:description" content="{escape(meta)}">
<meta property="og:url" content="{url}">
<meta property="og:image" content="{SITE}/assets/logo-mark.png">
{ldx}
<style>{CSS_G}</style>
</head>
<body>
<header><a href="/">Aliança JFC Negócios</a> · CRECI 50.130J</header>
<main>
<nav><small><a href="/">Início</a> › <a href="/galpoes/">Galpões</a></small></nav>
<h1>{escape(h1)}</h1>
{corpo}
<p><a class="btn" href="https://wa.me/5511984556597?text={urllib.request.quote('Olá! Quero saber mais sobre galpões: ' + h1)}" target="_blank" rel="noopener">Falar no WhatsApp</a><a class="btn alt" href="/galpoes.html">Ver todos os galpões</a></p>
<p><small>Valores de referência por m² ao mês, sujeitos a confirmação. Aliança JFC Negócios, CRECI 50.130J.</small></p>
</main>
</body>
</html>
"""

def tabela(gs):
    linhas = []
    for g in gs:
        try:
            custo = g["aluguel"] + g["cond"] + g["iptu"] if g.get("aluguel") and g.get("cond") is not None and g.get("iptu") is not None else None
        except Exception:
            custo = None
        linhas.append("<tr>" + "".join(f"<td>{escape(str(x))}</td>" for x in [
            g.get("ref", ""), f'{g.get("cidade","")}/{g.get("uf","")}', g.get("eixo", ""),
            f'{int(g.get("abl") or 0):,}'.replace(",", ".") + " m²", g.get("modulos", ""),
            f'{g.get("pd","")} m', g.get("docas", ""),
            rs(g["aluguel"]) if g.get("aluguel") else "Sob consulta",
            rs(custo) if custo else "—", g.get("quando", "")]) + "</tr>")
    cab_t = "".join(f"<th>{c}</th>" for c in ["Ref.", "Cidade", "Região", "Área disponível", "Módulos", "Pé-direito", "Docas", "Aluguel/m²", "Custo total/m²", "Disponibilidade"])
    return f'<div style="overflow-x:auto"><table><tr>{cab_t}</tr>{"".join(linhas)}</table></div>'

def gerar_galpoes():
    gs = [g for g in lista_galpoes() if g.get("cidade")]
    if not gs:
        return []
    base = os.path.join(ROOT, "galpoes")
    if os.path.isdir(base): shutil.rmtree(base)
    por_cidade, por_regiao = {}, {}
    for g in gs:
        por_cidade.setdefault((g["cidade"], g.get("uf", "")), []).append(g)
        if g.get("regiao"): por_regiao.setdefault(g["regiao"], []).append(g)
    urls = [f"{SITE}/galpoes/"]
    def escrever(slug, html):
        d = os.path.join(base, slug) if slug else base
        os.makedirs(d, exist_ok=True)
        open(os.path.join(d, "index.html"), "w", encoding="utf-8").write(html)
    links_c, links_r = [], []
    for (cid, uf), lst in sorted(por_cidade.items()):
        slug = slugify(f"{cid} {uf}"); url = f"{SITE}/galpoes/{slug}/"
        h1 = f"Galpão para alugar em {cid}/{uf}"
        tot = sum(int(x.get("abl") or 0) for x in lst)
        meta = f"Galpão para alugar em {cid}/{uf}: {len(lst)} opção(ões) de galpão logístico e industrial para locação, com {tot:,} m² disponíveis. Ficha técnica, docas, pé-direito e custo total por m².".replace(",", ".")
        corpo = f"<p>Galpão para alugar em {escape(cid)}/{escape(uf)}: galpões logísticos e industriais disponíveis para locação, com ficha técnica e custo total por m² já calculado (aluguel + condomínio + IPTU).</p>" + tabela(lst)
        ld = {"@context": "https://schema.org", "@type": "ItemList", "name": h1, "url": url,
              "numberOfItems": len(lst), "itemListElement": [{"@type": "ListItem", "position": i + 1, "name": f'Galpão {x.get("ref","")} — {cid}/{uf}'} for i, x in enumerate(lst)]}
        escrever(slug, cab(f"{h1} — galpão logístico e industrial | Aliança JFC", meta, url, h1, corpo, ld))
        urls.append(url); links_c.append((f"{cid}/{uf}", f"/galpoes/{slug}/", len(lst)))
    for reg, lst in sorted(por_regiao.items()):
        slug = "regiao-" + slugify(reg); url = f"{SITE}/galpoes/{slug}/"
        h1 = f"Galpão para alugar — {reg}"
        meta = f"Galpão para alugar em {reg}: {len(lst)} galpões logísticos e industriais para locação. Ficha técnica, docas, pé-direito e custo total por m²."
        corpo = f"<p>Galpão para alugar na região {escape(reg)}: galpões logísticos e industriais para locação.</p>" + tabela(lst)
        escrever(slug, cab(f"{h1} — galpão logístico e industrial | Aliança JFC", meta, url, h1, corpo))
        urls.append(url); links_r.append((reg, f"/galpoes/{slug}/", len(lst)))
    h1 = "Galpão para alugar no Brasil: galpões logísticos e industriais"
    corpo = ("<p>Galpão para alugar e galpão para locação (logístico e industrial) em São Paulo, Minas Gerais, Sul, Nordeste e demais regiões, com ficha técnica e custo total por m².</p>"
             "<h2>Por região</h2><ul class='links'>" + "".join(f"<li><a href='{u}'>{escape(n)}</a> ({c})</li>" for n, u, c in links_r) + "</ul>"
             "<h2>Por cidade</h2><ul class='links'>" + "".join(f"<li><a href='{u}'>{escape(n)}</a> ({c})</li>" for n, u, c in links_c) + "</ul>")
    escrever("", cab(f"Galpão para alugar no Brasil — locação de galpão industrial e logístico | Aliança JFC", f"Galpão para alugar em {len(links_c)} cidades do Brasil: {len(gs)} galpões logísticos e industriais para locação, com ficha técnica e custo total por m².", f"{SITE}/galpoes/", h1, corpo))
    # bloco de links rastreáveis no rodapé de galpoes.html
    arq = os.path.join(ROOT, "galpoes.html")
    h = open(arq, encoding="utf-8").read()
    bloco = ("<!--GALPOES-LINKS--><nav class='wrap' style='padding:18px 0;font-size:14px'><strong>Galpões por cidade:</strong> " +
             " · ".join(f"<a href='{u}'>{escape(n)}</a>" for n, u, c in links_c) + " · <a href='/galpoes/'>Ver todas</a></nav><!--/GALPOES-LINKS-->")
    if "<!--GALPOES-LINKS-->" in h:
        h = re.sub(r"<!--GALPOES-LINKS-->.*?<!--/GALPOES-LINKS-->", lambda m: bloco, h, flags=re.S)
    else:
        h = h.replace("<footer>", bloco + "\n<footer>", 1)
    open(arq, "w", encoding="utf-8").write(h)
    return urls

def main():
    arq = sys.argv[1] if len(sys.argv) > 1 else None
    try:
        if arq:
            dados = json.load(open(arq, encoding="utf-8"))
        else:
            req = urllib.request.Request(API, headers={"User-Agent": "Mozilla/5.0"})
            dados = json.load(urllib.request.urlopen(req, timeout=60))
        lista = dados.get("data") if isinstance(dados, dict) else dados
    except Exception as e:
        print("Falha ao ler anúncios; nada alterado:", e); return 0
    lista = [l for l in (lista or []) if not l.get("galpao") and l.get("numero")]
    if not lista:
        print("Lista vazia; nada alterado."); return 0
    destino = os.path.join(ROOT, "imovel")
    if os.path.isdir(destino): shutil.rmtree(destino)
    urls = []
    for l in lista:
        pasta = os.path.join(destino, caminho(l)); os.makedirs(pasta, exist_ok=True)
        open(os.path.join(pasta, "index.html"), "w", encoding="utf-8").write(pagina(l))
        urls.append(f"{SITE}/imovel/{caminho(l)}/")
    urls_g = gerar_galpoes()
    hoje = datetime.date.today().isoformat()
    fixas = [(SITE + "/", "daily", "1.0"), (SITE + "/galpoes.html", "weekly", "0.9"), (SITE + "/loteamentos/", "monthly", "0.8")]
    linhas = [f"  <url><loc>{u}</loc><lastmod>{hoje}</lastmod><changefreq>{c}</changefreq><priority>{pr}</priority></url>" for u, c, pr in fixas]
    linhas += [f"  <url><loc>{escape(u)}</loc><lastmod>{hoje}</lastmod><changefreq>weekly</changefreq><priority>0.8</priority></url>" for u in urls_g]
    linhas += [f"  <url><loc>{escape(u)}</loc><lastmod>{hoje}</lastmod><changefreq>weekly</changefreq><priority>0.7</priority></url>" for u in urls]
    open(os.path.join(ROOT, "sitemap.xml"), "w", encoding="utf-8").write(
        '<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n' + "\n".join(linhas) + "\n</urlset>\n")
    print(f"{len(urls)} páginas geradas.")
    return 0

if __name__ == "__main__":
    sys.exit(main())
