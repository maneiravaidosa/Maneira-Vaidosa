"""
Gera o catálogo em PDF, em dois formatos:

    catalogo pdf/Catálogo Verão 2027 - livrete A3.pdf     → para imprimir em A3 frente e verso, dobrar ao meio e agrafar
    catalogo pdf/Catálogo Verão 2027 - A4 páginas.pdf     → as mesmas páginas, seguidas (para ver no computador)
    catalogo pdf/Catálogo Verão 2027 - telemóvel.pdf      → páginas ao formato do ecrã do telemóvel

Uso (na pasta do projeto):
    python ferramentas/catalogo/gerar_catalogo.py

Precisa de Python com openpyxl e pypdf, e de Node com o Playwright (Chromium) para passar as páginas a PDF.
Lê o verao2027.xlsx, a "Distribuiçao de Numeracoes.xlsx", as fotos de png/ e png/fotos.json.
"""
import html
import json
import math
import re
import subprocess
import sys
import unicodedata
from pathlib import Path

import openpyxl
from PIL import Image
from pypdf import PageObject, PdfReader, PdfWriter, Transformation

AQUI = Path(__file__).resolve().parent
RAIZ = AQUI.parent.parent
SAIDA = RAIZ / "catalogo pdf"
OBRA = AQUI / "_obra"  # HTML intermédio
COLECAO = "Verão 2027"
EMPRESA = {
    "nome": "Maneira Vaidosa",
    "telefone": "256 812 118",
    "morada": ["Travessa do Emigrante, Nº 120", "3700-475 Arrifana", "Portugal"],
}
MESMAS_FOTOS = {"3521C": "3521", "2703 Homem": "3521"}
ORDEM_SEXO = ["Mulher", "Homem", "Criança"]
ORDEM_CATEGORIA = ["Chinelo", "Sandália", "Soca", "Sabrina"]
CORES = {
    "branco": "#ffffff", "platina": "#d9bf7a", "taupe": "#9a8a78", "castanho": "#6e4a2e", "camel": "#c39a6b",
    "marino": "#1f2b45", "preto": "#1c1a18", "verde": "#6f7a52", "bege": "#e3d3b8", "nude": "#e2bfa3",
}

esc = html.escape
sem_acentos = lambda t: unicodedata.normalize("NFD", str(t)).encode("ascii", "ignore").decode()
capitalizar = lambda s: re.sub(r"(^|\s)(\S)", lambda m: m.group(1) + m.group(2).upper(), str(s).strip().lower())
plural = lambda s: s if s.endswith("s") else s + "s"


def ler_folha(caminho):
    ws = openpyxl.load_workbook(caminho, data_only=True).active
    linhas = list(ws.iter_rows(values_only=True))
    cab = [re.sub(r"[^a-z0-9]", "", sem_acentos(c or "").lower()) for c in linhas[0]]
    return [dict(zip(cab, l)) for l in linhas[1:] if any(v is not None for v in l)]


def preco(v):
    try:
        return float(str(v).replace("€", "").replace(",", ".").strip()) if v not in (None, "") else 0.0
    except ValueError:
        return 0.0


def codigo_preco(p):  # 7.50 → 007500 (como no site)
    return "0" + str(round(p * 100)).zfill(4) + "0"


def carregar():
    fotos = json.loads((RAIZ / "png" / "fotos.json").read_text(encoding="utf-8"))
    modelos = {}
    for l in ler_folha(RAIZ / "verao2027.xlsx"):
        ref = str(l.get("referencia") or "").strip()
        if not ref:
            continue
        forn = str(l.get("fornecedor") or "0").strip()
        sexo = capitalizar(l["sexo"]) if l.get("sexo") else ""
        m = modelos.setdefault((forn, ref, sexo), {
            "ref": ref, "codigo": f"{forn}-{ref}", "fornecedor": forn, "sexo": sexo,
            "categoria": capitalizar(l.get("categoria") or "Outros"), "preco": preco(l.get("preco")),
            "series": [], "cores": [],
        })
        for s in (l.get("numeracao"), l.get("numeracao2")):
            if s and str(s).strip() not in m["series"]:
                m["series"].append(str(s).strip())
        cor = capitalizar(l.get("cor") or "")
        if cor and cor not in m["cores"]:
            m["cores"].append(cor)
    lista = []
    for m in modelos.values():
        outra = MESMAS_FOTOS.get(f"{m['ref']} {m['sexo']}") or MESMAS_FOTOS.get(m["ref"])
        refs = [m["ref"]] + ([outra] if outra else [])

        def foto(cor):
            for r in refs:
                if cor.lower() in fotos.get(r, []):
                    return RAIZ / "png" / r / f"{r} {cor.lower()}.png"
            return None

        m["fotos"] = {c: foto(c) for c in m["cores"]}
        m["principal"] = next((c for c in m["cores"] if m["fotos"][c]), None)
        lista.append(m)
    num = lambda s: int(re.sub(r"\D", "", s) or 0)
    pos = lambda v, ordem: ordem.index(v) if v in ordem else 99
    lista.sort(key=lambda m: (pos(m["sexo"], ORDEM_SEXO), pos(m["categoria"], ORDEM_CATEGORIA),
                              m["fornecedor"], num(m["ref"]), m["ref"]))
    return lista


def distribuicoes():
    out = []
    for l in ler_folha(RAIZ / "Distribuiçao de Numeracoes.xlsx"):
        serie, d = str(l.get("numeracao") or "").strip(), str(l.get("distribuicao") or "").split()
        m = re.match(r"(\d+)\s*-\s*(\d+)", serie)
        if m and d:
            nums = list(range(int(m.group(1)), int(m.group(2)) + 1))
            out.append((serie, list(zip(nums, [int(x) for x in d]))))
    return out


def seccoes(modelos):
    """[(sexo, categoria, [modelos])] pela ordem do catálogo."""
    out = []
    for m in modelos:
        if out and out[-1][0] == m["sexo"] and out[-1][1] == m["categoria"]:
            out[-1][2].append(m)
        else:
            out.append((m["sexo"], m["categoria"], [m]))
    return out


def paginar(secs, por_linha, linhas):
    """Distribui os modelos por páginas; secções pequenas podem partilhar a página com a seguinte."""
    paginas, atual, usadas = [], [], 0
    for sexo, cat, ms in secs:
        for i in range(0, len(ms), por_linha * linhas):
            bloco = ms[i:i + por_linha * linhas]
            precisa = math.ceil(len(bloco) / por_linha) + (0.35 if atual else 0)
            if atual and usadas + precisa > linhas:
                paginas.append(atual)
                atual, usadas = [], 0
            if not atual:
                precisa = math.ceil(len(bloco) / por_linha)
            atual.append((sexo, cat, bloco, i > 0))
            usadas += precisa
            if usadas >= linhas:
                paginas.append(atual)
                atual, usadas = [], 0
    if atual:
        paginas.append(atual)
    return paginas


AREIA = (246, 240, 227)


def jpeg(png, lado):
    """Foto reduzida, em JPEG sobre o fundo areia das caixas (PDF leve)."""
    destino = OBRA / "fotos" / f"{png.parent.name}-{png.stem}-{lado}.jpg"
    if not destino.exists() or destino.stat().st_mtime < png.stat().st_mtime:
        destino.parent.mkdir(parents=True, exist_ok=True)
        im = Image.open(png).convert("RGBA")
        im.thumbnail((lado, lado), Image.LANCZOS)
        fundo = Image.new("RGB", im.size, AREIA)
        fundo.paste(im, (0, 0), im)
        fundo.save(destino, quality=84, optimize=True, progressive=True)
    return destino.as_uri()


def cor_css(c):
    k = sem_acentos(c).lower()
    return CORES.get(k, "#b8a58c")


def html_modelo(m, grande):
    principal = m["principal"]
    img = (f'<img src="{jpeg(m["fotos"][principal], 560)}" alt="">' if principal else '<span class="sem">Foto brevemente</span>')
    chips = []
    for c in m["cores"]:
        f = m["fotos"][c]
        dentro = f'<img src="{jpeg(f, 200)}" alt="">' if f else f'<span class="bola" style="background:{cor_css(c)}"></span>'
        chips.append(f'<figure class="chip{" ativo" if c == principal else ""}"><span class="chip__foto">{dentro}</span>'
                     f'<figcaption>{esc(c)}</figcaption></figure>')
    return f'''<article class="modelo{" modelo--grande" if grande else ""}">
      <div class="modelo__foto">{img}</div>
      <div class="modelo__linha"><span class="modelo__ref">{esc(m["codigo"])}</span><span class="modelo__preco">{codigo_preco(m["preco"])}</span></div>
      <div class="modelo__num">{esc(" · ".join(m["series"]))}</div>
      <div class="chips">{"".join(chips)}</div>
    </article>'''


def nome_seccao(sexo, cat):
    return plural(cat), sexo


def pagina_modelos(pag, n, grande):
    blocos = []
    for i, (sexo, cat, ms, cont) in enumerate(pag):
        titulo, sub = nome_seccao(sexo, cat)
        cls = "sec__titulo" if i == 0 else "sec__titulo sec__titulo--sub"
        blocos.append(f'''<section class="sec">
          <header class="{cls}"><span class="sec__eyebrow">{esc(sub)}</span><h2>{esc(titulo)}{' <em>(cont.)</em>' if cont else ''}</h2></header>
          <div class="grelha">{"".join(html_modelo(m, grande) for m in ms)}</div>
        </section>''')
    return f'''<div class="pagina pagina--modelos">
      <div class="topo"><span>{esc(EMPRESA["nome"])}</span><span>Catálogo {esc(COLECAO)}</span></div>
      {"".join(blocos)}
      <div class="rodape"><span>Preços em código · referência fornecedor-modelo</span><span>{n}</span></div>
    </div>'''


def capa(modelos):
    # 5 fotos de capa, de categorias diferentes
    escolhidos, vistos = [], set()
    for m in modelos:
        if m["principal"] and (m["sexo"], m["categoria"]) not in vistos and len(escolhidos) < 5:
            escolhidos.append(m)
            vistos.add((m["sexo"], m["categoria"]))
    for m in modelos[::7]:
        if len(escolhidos) >= 5:
            break
        if m["principal"] and m not in escolhidos:
            escolhidos.append(m)
    bolas = "".join(f'<span class="bola-capa b{i + 1}"><img src="{jpeg(m["fotos"][m["principal"]], 700)}" alt=""></span>'
                    for i, m in enumerate(escolhidos))
    return f'''<div class="pagina capa">
      <div class="capa__mancha"></div>
      <div class="capa__fotos">{bolas}</div>
      <div class="capa__texto">
        <p class="eyebrow"><span class="linha"></span>Catálogo</p>
        <h1><span>Maneira</span><em>Vaidosa</em></h1>
        <p class="capa__colecao">Coleção {esc(COLECAO)}</p>
      </div>
      <div class="capa__logo">MV</div>
    </div>'''


def abertura(indice, total_modelos):
    linhas = "".join(f'<li><span>{esc(t)} <small>{esc(s)}</small></span><i></i><b>{p}</b></li>' for t, s, p in indice)
    return f'''<div class="pagina abertura">
      <p class="eyebrow"><span class="linha"></span>{esc(COLECAO)}</p>
      <h2 class="grande">Conheça a<br><em>nova coleção</em></h2>
      <p class="lead">{total_modelos} modelos de calçado para o verão — chinelos, sandálias, socas e sabrinas, em pele,
      pensados para o dia a dia e com várias cores em cada modelo.</p>
      <h3>Índice</h3>
      <ul class="indice">{linhas}</ul>
      <div class="legenda">
        <div><b>1-20</b><span>Referência<br>(fornecedor-modelo)</span></div>
        <div><b>007500</b><span>Preço<br>em código</span></div>
        <div><b>35-40 · 36-41</b><span>Séries<br>disponíveis</span></div>
      </div>
    </div>'''


def pagina_series(n):
    linhas = []
    for serie, pares in distribuicoes():
        total = sum(q for _, q in pares)
        celulas = "".join(f'<span class="cel"><small>{t}</small><b>{q}</b></span>' for t, q in pares)
        linhas.append(f'<div class="serie"><span class="serie__nome">{esc(serie)}</span>'
                      f'<span class="serie__nums">{celulas}</span><span class="serie__tot">{total} pares</span></div>')
    return f'''<div class="pagina info">
      <p class="eyebrow"><span class="linha"></span>Encomendas</p>
      <h2 class="grande">Séries e<br><em>como encomendar</em></h2>
      <p class="lead">Cada cor pode ser encomendada em <b>séries</b> (pares de cada número já distribuídos)
      ou em <b>números personalizados</b>, com a quantidade de cada número.</p>
      <h3>Pares por série</h3>
      <div class="series">{"".join(linhas)}</div>
      <h3>Como encomendar</h3>
      <ol class="passos">
        <li><span><b>Escolha</b> os modelos e as cores neste catálogo ou no nosso site / app.</span></li>
        <li><span><b>Indique</b> a referência (ex.: 1-20), a cor e as séries ou os números de cada cor.</span></li>
        <li><span><b>Envie</b> a encomenda pelo carrinho do site, ou contacte-nos pelo {esc(EMPRESA["telefone"])}.</span></li>
      </ol>
      <div class="rodape"><span></span><span>{n}</span></div>
    </div>'''


def pagina_notas(n):
    return f'''<div class="pagina notas">
      <p class="eyebrow"><span class="linha"></span>{esc(EMPRESA["nome"])}</p>
      <h2 class="grande"><em>Notas</em></h2>
      <div class="linhas">{"<span></span>" * 22}</div>
      <div class="rodape"><span></span><span>{n}</span></div>
    </div>'''


def contracapa():
    return f'''<div class="pagina contracapa">
      <div class="contracapa__logo">MV</div>
      <h2><span>Maneira</span> <em>Vaidosa</em></h2>
      <p class="contracapa__colecao">Coleção {esc(COLECAO)}</p>
      <div class="contactos">
        <div><span>Telefone</span><b>{esc(EMPRESA["telefone"])}</b></div>
        <div><span>Morada</span><b>{"<br>".join(esc(l) for l in EMPRESA["morada"])}</b></div>
      </div>
    </div>'''


def documento(paginas_html, formato):
    fontes = (AQUI / "fontes").as_uri()
    css = (AQUI / "catalogo.css").read_text(encoding="utf-8").replace("FONTES/", fontes + "/")
    return f'''<!doctype html><html lang="pt"><head><meta charset="utf-8"><title>Catálogo {esc(COLECAO)}</title>
    <style>{css}</style></head><body class="{formato}">{"".join(paginas_html)}</body></html>'''


def montar(modelos, formato):
    """formato: 'a4' (livrete) ou 'tele' (telemóvel)."""
    por_linha, linhas, grande = (2, 3, False) if formato == "a4" else (1, 2, True)
    pags = paginar(seccoes(modelos), por_linha, linhas)
    inicio = 3  # 1 capa, 2 abertura
    indice, vistos = [], set()
    for i, pag in enumerate(pags):
        for sexo, cat, ms, cont in pag:
            if (sexo, cat) not in vistos:
                vistos.add((sexo, cat))
                indice.append((plural(cat), sexo, inicio + i))
    corpo = [capa(modelos), abertura(indice, len(modelos))]
    corpo += [pagina_modelos(p, inicio + i, grande) for i, p in enumerate(pags)]
    n = inicio + len(pags)
    corpo.append(pagina_series(n))
    n += 1
    if formato == "a4":  # o livrete precisa de um nº de páginas múltiplo de 4
        while n % 4:
            corpo.append(pagina_notas(n))
            n += 1
    corpo.append(contracapa())
    return documento(corpo, formato), len(corpo)


def imprimir(html_path, pdf_path, largura, altura):
    subprocess.run(["node", str(AQUI / "imprimir.js"), html_path.as_uri(), str(pdf_path), largura, altura], check=True)


def livrete_a3(pdf_a4, pdf_a3):
    """Impõe as páginas A4 em folhas A3 (2 por face) pela ordem do livrete agrafado ao meio."""
    paginas = PdfReader(str(pdf_a4)).pages
    n = len(paginas)
    w, h = float(paginas[0].mediabox.width), float(paginas[0].mediabox.height)
    out = PdfWriter()
    for i in range(n // 4):
        for esq, dir_ in ((n - 1 - 2 * i, 2 * i), (2 * i + 1, n - 2 - 2 * i)):
            folha = PageObject.create_blank_page(width=2 * w, height=h)
            folha.merge_transformed_page(paginas[esq], Transformation())
            folha.merge_transformed_page(paginas[dir_], Transformation().translate(w, 0))
            out.add_page(folha)
    with open(pdf_a3, "wb") as f:
        out.write(f)


def main():
    OBRA.mkdir(exist_ok=True)
    SAIDA.mkdir(exist_ok=True)
    modelos = carregar()
    nome = f"Catálogo {COLECAO}"
    for formato, larg, alt in (("a4", "210mm", "297mm"), ("tele", "108mm", "192mm")):
        doc, paginas = montar(modelos, formato)
        h = OBRA / f"catalogo-{formato}.html"
        h.write_text(doc, encoding="utf-8")
        destino = SAIDA / (f"{nome} - A4 páginas.pdf" if formato == "a4" else f"{nome} - telemóvel.pdf")
        imprimir(h, destino, larg, alt)
        print(f"✓ {destino.relative_to(RAIZ)} ({paginas} páginas)")
        if formato == "a4":
            a3 = SAIDA / f"{nome} - livrete A3.pdf"
            livrete_a3(destino, a3)
            print(f"✓ {a3.relative_to(RAIZ)} ({paginas // 4} folhas A3, frente e verso)")


if __name__ == "__main__":
    sys.exit(main())
