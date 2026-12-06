#!/usr/bin/env python3
"""
Radar de informações · mandioca, banana, abacaxi, mamão, citros e maracujá.

Coleta notícias dos FEEDS RSS dos próprios veículos (canal geral e, quando o site
oferece, a busca por cultura em RSS), classifica por cultura e tema com palavras-chave
e grava radar.json no formato lido pela aba "📡 Radar" do painel.

Por que RSS: é o canal que os sites publicam para distribuição automática. A versão
anterior usava a busca do Google Notícias, que recusa acesso automatizado.

Uso:
    python radar_scraper.py                      # coleta do dia (1 página por feed)
    python radar_scraper.py --paginas 5          # carga inicial: até 5 páginas por busca (≈ 50 notícias por termo e site)
    python radar_scraper.py --saida radar.json --manter-dias 730

Somente biblioteca padrão do Python (3.9+). Boas práticas: consulta o robots.txt de cada
site, respeita o Crawl-delay, identifica-se no User-Agent e espera entre requisições.
Itens já existentes no radar.json marcados como curados (sem "auto": true) são preservados.
Uma fonte que falha (rede, bloqueio, feed fora do ar) é registrada em "erros" e não
interrompe a coleta das demais.
"""
import argparse, datetime as dt, email.utils, html, json, os, re, sys, time, unicodedata
import urllib.parse, urllib.request, urllib.robotparser
import xml.etree.ElementTree as ET

UA = "PainelProducaoAgricola-Radar/2.0 (+uso institucional de pesquisa)"
PAUSA = 2.0

# veículo -> feeds gerais e, se houver, modelo da busca por cultura em RSS ({q} = termo)
FONTES = [
    {"veiculo": "Canal Rural", "feeds": ["https://www.canalrural.com.br/feed/"], "busca": "https://www.canalrural.com.br/?s={q}&feed=rss2"},
    {"veiculo": "Campo Vivo", "feeds": ["https://campovivo.com.br/feed/"], "busca": "https://campovivo.com.br/?s={q}&feed=rss2"},
    {"veiculo": "Folha Agrícola", "feeds": ["https://folhaagricola.com.br/feed/"], "busca": "https://folhaagricola.com.br/?s={q}&feed=rss2"},
    {"veiculo": "Revista Campo & Negócios", "feeds": ["https://campoenegocios.com/feed/"], "busca": "https://campoenegocios.com/?feed=rss2&s={q}"},
    {"veiculo": "Portal do Agronegócio", "feeds": ["https://portaldoagronegocio.com.br/feed"], "busca": None},
    {"veiculo": "Fundecitrus", "feeds": ["https://www.fundecitrus.com.br/feed/"], "busca": None},
    {"veiculo": "Abrafrutas", "feeds": ["https://abrafrutas.org/feed/"], "busca": "https://abrafrutas.org/?s={q}&feed=rss2"},
    {"veiculo": "Agência Brasil", "feeds": ["https://agenciabrasil.ebc.com.br/rss/economia/feed.xml"], "busca": None},
    # tentativa: recusaram acesso automatizado no teste de 29/11/2026; se falharem, ficam só registrados em "erros"
    {"veiculo": "Conab", "feeds": ["https://www.gov.br/conab/pt-br/assuntos/noticias/RSS"], "busca": None},
    {"veiculo": "MAPA", "feeds": ["https://www.gov.br/agricultura/pt-br/assuntos/noticias/RSS"], "busca": None},
    # incluídos em 06/12/2026
    {"veiculo": "Globo Rural", "feeds": ["https://globorural.globo.com/rss/globorural/"], "busca": None},
    {"veiculo": "ND+", "feeds": ["https://ndmais.com.br/economia/agronegocios/feed/"], "busca": "https://ndmais.com.br/?s={q}&feed=rss2"},
    {"veiculo": "Agroportal (Portugal)", "feeds": ["https://www.agroportal.pt/feed/"], "busca": "https://www.agroportal.pt/?s={q}&feed=rss2"},
    {"veiculo": "Compre Rural", "feeds": ["https://www.comprerural.com/feed/"], "busca": "https://www.comprerural.com/?s={q}&feed=rss2"},
]
CULTURAS = {  # cultura -> (termos de busca, regex de classificação sobre texto sem acento)
    "Mandioca": (["mandioca", "fécula", "aipim", "macaxeira"], r"mandioc|fecula|macaxeira|aipim|farinha de mandioca"),
    "Banana": (["banana"], r"\bbanan"),
    "Abacaxi": (["abacaxi"], r"abacaxi|\bananas\b"),
    "Mamão": (["mamão"], r"\bmamao|\bmamoes\b|papaya"),
    "Citros": (["laranja", "citros", "limão", "tangerina", "greening"], r"laranj|\bcitro|citric|greening|\bhlb\b|\blimao|\blimoes\b|tangerin|suco de laranja"),
    "Maracujá": (["maracujá"], r"maracuja"),
}
TEMAS = {
    "Preços": r"preco|cotac|indicador|r\$ ?\d|valoriz|desvaloriz|recua|sobe|cai\b|alta de|queda de",
    "Mercado": r"export|import|demanda|consumo|tarifa|mercado|comercializ|embarque|varejo|atacado|ceasa",
    "Produção": r"safra|produc|colheita|area plantada|area colhida|produtividade|estimativa|plantio",
    "P&D": r"pesquis|cultivar|variedade|embrapa|estudo|melhoramento|genetic|inovac|lancament|tecnologia",
    "Agricultura digital": r"digital|drone|sensor|inteligencia artificial|\bia\b|aplicativo|satelit|sensoriamento|software|agtech|startup|robo|machine learning",
    "Clima": r"chuva|seca|clima|el nino|la nina|geada|calor|estiagem|temperatura|hidric|inmet",
    "Sanidade": r"praga|doenc|greening|fusari|antracnose|virus|fungo|psilideo|cochonilha|mosca|sanitari|fitossanit",
    "Políticas": r"mapa\b|ministerio|governo|\blei\b|programa|credito|plano safra|zoneamento|zarc|portaria|politica|pronaf",
}
# "laranja" como cor (alertas meteorológicos, campanhas de saúde) não é citricultura
FALSO_LARANJA = r"\b(alerta|aviso|bandeira|faixa|nivel|cor|tom|onda|camisa|dezembro|novembro|outubro|setembro|agosto|julho|junho|maio|abril|marco|fevereiro|janeiro) laranja\b"
NS = {"atom": "http://www.w3.org/2005/Atom", "dc": "http://purl.org/dc/elements/1.1/"}


def norm(s):
    return unicodedata.normalize("NFD", s or "").encode("ascii", "ignore").decode().lower()


def limpa(txt):
    txt = re.sub(r"<[^>]+>", " ", html.unescape(txt or ""))
    return re.sub(r"\s+", " ", txt).strip()


def chave(titulo):
    return norm(re.sub(r"\W+", " ", titulo))[:120]


# ---------------- acesso com robots.txt e Crawl-delay ----------------
_robots, _ultimo = {}, {}


def robots(url):
    base = "{0.scheme}://{0.netloc}".format(urllib.parse.urlparse(url))
    if base not in _robots:
        rp = urllib.robotparser.RobotFileParser()
        try:
            req = urllib.request.Request(base + "/robots.txt", headers={"User-Agent": UA})
            with urllib.request.urlopen(req, timeout=20) as r:
                rp.parse(r.read().decode("utf-8", "ignore").splitlines())
        except urllib.error.HTTPError as e:
            rp = None if e.code in (404, 410) else "erro"   # sem robots.txt = liberado; outro erro = não arrisca
        except Exception:
            rp = "erro"
        _robots[base] = rp
    return base, _robots[base]


def baixar(url):
    base, rp = robots(url)
    if rp == "erro":
        raise PermissionError("robots.txt inacessível (o site pode estar bloqueando robôs)")
    if rp is not None and not rp.can_fetch(UA, url):
        raise PermissionError("robots.txt não permite")
    espera = max(PAUSA, float((rp.crawl_delay(UA) if rp is not None else None) or 0))
    dt_ = time.time() - _ultimo.get(base, 0)
    if dt_ < espera:
        time.sleep(espera - dt_)
    req = urllib.request.Request(url, headers={"User-Agent": UA, "Accept": "application/rss+xml, application/xml;q=0.9, */*;q=0.5"})
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            dado = r.read()
    finally:
        _ultimo[base] = time.time()
    return dado


# ---------------- leitura de RSS 2.0 e Atom ----------------
def data_iso(s):
    if not s:
        return None
    try:
        return email.utils.parsedate_to_datetime(s).date().isoformat()
    except Exception:
        m = re.match(r"(\d{4}-\d{2}-\d{2})", s.strip())
        return m.group(1) if m else None


def le_feed(xml):
    root = ET.fromstring(xml)
    if root.tag.lower().endswith("html"):
        raise ValueError("a URL devolveu uma página HTML, não um feed")
    itens = []
    for it in root.iter("item"):
        itens.append({"titulo": limpa(it.findtext("title")), "url": (it.findtext("link") or "").strip(),
                      "data": data_iso(it.findtext("pubDate") or it.findtext("dc:date", namespaces=NS)),
                      "resumo": limpa(it.findtext("description"))})
    for it in root.iter("{http://www.w3.org/2005/Atom}entry"):
        ln = it.find("atom:link", NS)
        itens.append({"titulo": limpa(it.findtext("atom:title", namespaces=NS)), "url": ln.get("href") if ln is not None else "",
                      "data": data_iso(it.findtext("atom:updated", namespaces=NS) or it.findtext("atom:published", namespaces=NS)),
                      "resumo": limpa(it.findtext("atom:summary", namespaces=NS))})
    return itens


# ---------------- classificação ----------------
def classifica(item, cult_busca=None):
    """Culturas pelo título; pelo início do resumo só quando o item veio da busca daquela cultura."""
    t, r = norm(item["titulo"]), norm(item["resumo"])[:250]
    t = re.sub(FALSO_LARANJA, " ", t); r = re.sub(FALSO_LARANJA, " ", r)
    culturas = [c for c, (_, rx) in CULTURAS.items() if re.search(rx, t)]
    if not culturas and cult_busca and re.search(CULTURAS[cult_busca][1], r):
        culturas = [cult_busca]
    if not culturas:
        return None
    texto = t + " " + r
    temas = [k for k, rx in TEMAS.items() if re.search(rx, texto)] or ["Mercado"]
    return culturas, temas


def coleta(paginas, desde):
    novos, erros, vistos = [], [], set()

    def junta(lista, veiculo, cult_busca=None):
        n = 0
        for x in lista:
            if not x["titulo"] or not x["url"] or not x["data"] or x["data"] < desde:
                continue
            c = classifica(x, cult_busca)
            if not c:
                continue
            k = chave(x["titulo"])
            if k in vistos:
                continue
            vistos.add(k)
            resumo = x["resumo"]
            if resumo.startswith(x["titulo"]):
                resumo = resumo[len(x["titulo"]):].strip()
            resumo = re.sub(r"\s*(The post|O post|Leia mais|Continue lendo).*$", "", resumo)
            novos.append({"data": x["data"], "titulo": x["titulo"], "veiculo": veiculo, "orgao": "", "culturas": c[0], "temas": c[1],
                          "resumo": (resumo[:280].rsplit(" ", 1)[0] + "…") if len(resumo) > 280 else resumo, "url": x["url"], "auto": True})
            n += 1
        return n

    for f in FONTES:
        v = f["veiculo"]
        for url in f["feeds"]:
            try:
                n = junta(le_feed(baixar(url)), v)
                print(f"ok   {v} · feed geral: {n} notícias das culturas")
            except Exception as e:
                erros.append(f"{v} (feed geral): {e}"); print(f"ERRO {v} · feed geral: {e}", file=sys.stderr)
        if not f["busca"]:
            continue
        for cult, (termos, _) in CULTURAS.items():
            for termo in termos:
                for pg in range(1, paginas + 1):
                    url = f["busca"].format(q=urllib.parse.quote(termo)) + (f"&paged={pg}" if pg > 1 else "")
                    try:
                        itens = le_feed(baixar(url))
                    except Exception as e:
                        if pg == 1:
                            erros.append(f"{v} (busca “{termo}”): {e}"); print(f"ERRO {v} · busca {termo}: {e}", file=sys.stderr)
                        break
                    n = junta(itens, v, cult)
                    print(f"ok   {v} · busca “{termo}” p.{pg}: {n}")
                    if not itens or min((x["data"] or "9999") for x in itens) < desde:
                        break
    return novos, erros


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--saida", default="radar.json")
    ap.add_argument("--paginas", type=int, default=1, help="páginas por busca (use 5 a 10 na carga inicial)")
    ap.add_argument("--manter-dias", type=int, default=730, help="descarta notícias automáticas mais antigas que isso")
    a = ap.parse_args()
    antigo = {"itens": []}
    if os.path.exists(a.saida):
        with open(a.saida, encoding="utf-8") as fh:
            antigo = json.load(fh)
    corte = (dt.date.today() - dt.timedelta(days=a.manter_dias)).isoformat()
    novos, erros = coleta(a.paginas, corte)
    curados = [x for x in antigo.get("itens", []) if not x.get("auto")]
    auto_antigos = [x for x in antigo.get("itens", []) if x.get("auto")]
    todos, vistos = list(curados), {chave(x["titulo"]) for x in curados}
    for x in novos + auto_antigos:            # o novo substitui o antigo de mesmo título
        k = chave(x["titulo"])
        if k not in vistos:
            vistos.add(k); todos.append(x)
    todos = sorted([x for x in todos if not x.get("auto") or x["data"] >= corte], key=lambda x: x["data"], reverse=True)
    saida = {"atualizado": dt.date.today().isoformat(),
             "metodo": "Curadoria manual + coleta automática diária nos feeds RSS dos veículos (canal geral e busca por cultura); cultura e tema por palavras-chave no título e no resumo.",
             "fontes": [f["veiculo"] for f in FONTES], "erros": erros, "itens": todos}
    if antigo.get("sinteses"):
        saida["sinteses"] = antigo["sinteses"]
    with open(a.saida, "w", encoding="utf-8") as fh:
        json.dump(saida, fh, ensure_ascii=False, indent=1)
    print(f"{len(novos)} coletadas agora · {len(todos)} no radar · {len(erros)} fontes com falha · gravado em {a.saida}")


if __name__ == "__main__":
    main()
