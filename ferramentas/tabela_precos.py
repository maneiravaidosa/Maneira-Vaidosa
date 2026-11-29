"""
Gera as tabelas de preços em PDF, uma secção (páginas novas) por fornecedor:

    tabelas de precos/Tabela de Preços (com fotos).pdf   → Referência · Foto · Categoria · Cores · Preço
    tabelas de precos/Tabela de Preços.pdf               → Referência · Categoria · Preço
    tabelas de precos/Fornecedores.pdf                   → Nº do fornecedor · Nome

Uso (na pasta do projeto):
    python ferramentas/tabela_precos.py

Lê o verao2027.xlsx, o fornecedores.xlsx (ID, Nome) e as fotos da pasta png/.
Volte a correr sempre que mudar preços, modelos ou fotos.
"""
import io
import json
import re
import unicodedata
from datetime import date
from pathlib import Path

import openpyxl
from PIL import Image
from reportlab.lib import colors
from reportlab.lib.enums import TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (BaseDocTemplate, Frame, Image as RLImage, NextPageTemplate, PageBreak,
                                PageTemplate, Paragraph, Table, TableStyle)
from reportlab.platypus.flowables import Flowable

RAIZ = Path(__file__).resolve().parent.parent
SAIDA = RAIZ / "tabelas de precos"
COLECAO = "Verão 2027"
# Mesmo sapato com outra referência (ver CONFIG.mesmasFotos em app.js)
MESMAS_FOTOS = {"3521C": "3521", "2703 Homem": "3521"}

ESCURO = colors.HexColor("#664b32")
CASTANHO = colors.HexColor("#8f6946")
AREIA = colors.HexColor("#f6f0e3")
LINHA = colors.HexColor("#e4d9c8")
SUAVE = colors.HexColor("#8a7766")


def capitalizar(s):
    return re.sub(r"(^|\s)(\S)", lambda m: m.group(1) + m.group(2).upper(), str(s).strip().lower())


def euros(v):
    return f"{v:.2f}".replace(".", ",") + " €"


def ler_folha(caminho):
    ws = openpyxl.load_workbook(caminho, data_only=True).active
    linhas = list(ws.iter_rows(values_only=True))
    sem_acentos = lambda t: unicodedata.normalize("NFD", t).encode("ascii", "ignore").decode()
    cab = [re.sub(r"[^a-z0-9]", "", sem_acentos(str(c or "")).lower()) for c in linhas[0]]
    return [dict(zip(cab, l)) for l in linhas[1:] if any(v is not None for v in l)]


def preco(v):
    if v in (None, ""):
        return 0.0
    try:
        return float(str(v).replace("€", "").replace(",", ".").strip())
    except ValueError:
        return 0.0


def carregar():
    nomes = {str(l["id"]).strip(): str(l["nome"]).strip() for l in ler_folha(RAIZ / "fornecedores.xlsx") if l.get("id")}
    fotos = json.loads((RAIZ / "png" / "fotos.json").read_text(encoding="utf-8")) if (RAIZ / "png" / "fotos.json").exists() else {}
    modelos = {}
    for l in ler_folha(RAIZ / "verao2027.xlsx"):
        ref = str(l.get("referencia") or "").strip()
        if not ref:
            continue
        forn = str(l.get("fornecedor") or "0").strip()
        sexo = capitalizar(l.get("sexo") or "") if l.get("sexo") else ""
        chave = (forn, ref, sexo)
        m = modelos.setdefault(chave, {
            "ref": ref, "fornecedor": forn, "codigo": f"{forn}-{ref}", "sexo": sexo,
            "categoria": capitalizar(l.get("categoria") or "Outros"), "preco": preco(l.get("preco")), "cores": [],
        })
        cor = capitalizar(l.get("cor") or "")
        if cor and cor not in m["cores"]:
            m["cores"].append(cor)
    for m in modelos.values():
        outra = MESMAS_FOTOS.get(f"{m['ref']} {m['sexo']}") or MESMAS_FOTOS.get(m["ref"])
        m["foto"] = None
        for cor in m["cores"]:
            for r in [m["ref"]] + ([outra] if outra else []):
                if cor.lower() in fotos.get(r, []) or (not fotos and (RAIZ / "png" / r / f"{r} {cor.lower()}.png").exists()):
                    m["foto"] = RAIZ / "png" / r / f"{r} {cor.lower()}.png"
                    break
            if m["foto"]:
                break
    por_forn = {}
    for m in modelos.values():
        por_forn.setdefault(m["fornecedor"], []).append(m)
    num = lambda s: (0, int(s)) if s.isdigit() else (1, s)
    for lista in por_forn.values():
        lista.sort(key=lambda m: (num(re.sub(r"\D", "", m["ref"]) or "0"), m["ref"], m["sexo"]))
    return [(f, nomes.get(f, f"Fornecedor {f}"), por_forn[f]) for f in sorted(por_forn, key=num)]


def miniatura(caminho, largura_mm, altura_mm):
    """Foto sem fundo, reduzida e em JPEG sobre branco (PDF leve)."""
    im = Image.open(caminho).convert("RGBA")
    im.thumbnail((320, 320), Image.LANCZOS)
    fundo = Image.new("RGB", im.size, (255, 255, 255))
    fundo.paste(im, (0, 0), im)
    buf = io.BytesIO()
    fundo.save(buf, format="JPEG", quality=82, optimize=True)
    buf.seek(0)
    w, h = im.size
    esc = min(largura_mm * mm / w, altura_mm * mm / h)
    return RLImage(buf, width=w * esc, height=h * esc)


class Fornecedor(Flowable):
    """Marca invisível: indica a que fornecedor pertence a página (para o título)."""

    def __init__(self, titulo):
        super().__init__()
        self.titulo = titulo
        self.width = self.height = 0

    def draw(self):
        self.canv._titulo_fornecedor = self.titulo


def gerar(caminho, com_fotos):
    dados = carregar()
    hoje = date.today().strftime("%d/%m/%Y")
    margem = 16 * mm
    larg, alt = A4

    def cabecalho(canv, doc):
        titulo = getattr(canv, "_titulo_fornecedor", "")
        canv.saveState()
        canv.setFillColor(ESCURO)
        canv.setFont("Times-Roman", 22)
        canv.drawString(margem, alt - margem - 4 * mm, titulo)
        canv.setFont("Helvetica", 8.5)
        canv.setFillColor(SUAVE)
        canv.drawRightString(larg - margem, alt - margem - 3 * mm, f"Maneira Vaidosa · {COLECAO}")
        canv.setStrokeColor(LINHA)
        canv.setLineWidth(0.8)
        canv.line(margem, alt - margem - 8 * mm, larg - margem, alt - margem - 8 * mm)
        canv.drawString(margem, margem - 6 * mm, f"Atualizada a {hoje}")
        canv.drawRightString(larg - margem, margem - 6 * mm, f"Página {doc.page}")
        canv.restoreState()

    doc = BaseDocTemplate(str(caminho), pagesize=A4, leftMargin=margem, rightMargin=margem,
                          topMargin=margem + 13 * mm, bottomMargin=margem,
                          title="Tabela de Preços — Maneira Vaidosa", author="Maneira Vaidosa")
    frame = Frame(margem, margem, larg - 2 * margem, alt - 2 * margem - 13 * mm, id="f", leftPadding=0, rightPadding=0,
                  topPadding=0, bottomPadding=0)
    doc.addPageTemplates([PageTemplate(id="p", frames=[frame], onPageEnd=cabecalho)])

    est_cab = ParagraphStyle("cab", fontName="Helvetica-Bold", fontSize=8, textColor=SUAVE, leading=10)
    est_cab_d = ParagraphStyle("cabd", parent=est_cab, alignment=TA_RIGHT)
    est_ref = ParagraphStyle("ref", fontName="Times-Roman", fontSize=15, textColor=ESCURO, leading=17)
    est_txt = ParagraphStyle("txt", fontName="Helvetica", fontSize=9.5, textColor=colors.HexColor("#2f2318"), leading=12.5)
    est_preco = ParagraphStyle("preco", fontName="Helvetica-Bold", fontSize=10.5, textColor=CASTANHO, leading=13, alignment=TA_RIGHT)

    util = larg - 2 * margem
    if com_fotos:
        cols = [26 * mm, 34 * mm, 34 * mm, None, 24 * mm]
        cols[3] = util - sum(c for c in cols if c)
        cab = ["REFERÊNCIA", "FOTO", "CATEGORIA", "CORES", "PREÇO"]
    else:
        cols = [40 * mm, None, 30 * mm]
        cols[1] = util - cols[0] - cols[2]
        cab = ["REFERÊNCIA", "CATEGORIA", "PREÇO"]

    story = []
    for i, (num, nome, modelos) in enumerate(dados):
        if i:
            story.append(PageBreak())
        story.append(Fornecedor(f"Tabela de Preços – {num}"))
        linhas = [[Paragraph(c, est_cab_d if c == "PREÇO" else est_cab) for c in cab]]
        for m in modelos:
            categoria = f"{m['categoria']} · {m['sexo']}" if m["sexo"] else m["categoria"]
            valor = euros(m["preco"]) if m["preco"] else "—"
            if com_fotos:
                foto = miniatura(m["foto"], 30, 20) if m["foto"] else Paragraph("Sem foto", est_txt)
                linhas.append([Paragraph(m["codigo"], est_ref), foto, Paragraph(categoria, est_txt),
                               Paragraph(", ".join(m["cores"]), est_txt), Paragraph(valor, est_preco)])
            else:
                linhas.append([Paragraph(m["codigo"], est_ref), Paragraph(categoria, est_txt), Paragraph(valor, est_preco)])
        t = Table(linhas, colWidths=cols, repeatRows=1)
        estilo = [
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LINEBELOW", (0, 0), (-1, 0), 0.9, ESCURO),
            ("LINEBELOW", (0, 1), (-1, -1), 0.4, LINHA),
            ("TOPPADDING", (0, 0), (-1, -1), 5 if com_fotos else 6),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5 if com_fotos else 6),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
        ]
        if com_fotos:
            estilo.append(("ALIGN", (1, 1), (1, -1), "CENTER"))
        if not com_fotos:  # faixas alternadas só na tabela sem fotos (as fotos têm fundo branco)
            for r in range(2, len(linhas), 2):
                estilo.append(("BACKGROUND", (0, r), (-1, r), AREIA))
        t.setStyle(TableStyle(estilo))
        story.append(t)
    doc.build(story)


def gerar_fornecedores(caminho):
    """Tabela com o número e o nome de cada fornecedor (fornecedores.xlsx)."""
    dados = carregar()
    nomes = {str(l["id"]).strip(): str(l["nome"]).strip() for l in ler_folha(RAIZ / "fornecedores.xlsx") if l.get("id")}
    modelos = {num: len(ms) for num, _, ms in dados}
    margem = 22 * mm
    larg, alt = A4
    doc = BaseDocTemplate(str(caminho), pagesize=A4, leftMargin=margem, rightMargin=margem, topMargin=margem,
                          bottomMargin=margem, title="Fornecedores — Maneira Vaidosa", author="Maneira Vaidosa")
    doc.addPageTemplates([PageTemplate(id="p", frames=[Frame(margem, margem, larg - 2 * margem, alt - 2 * margem,
                                                             leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)])])
    titulo = ParagraphStyle("t", fontName="Times-Roman", fontSize=30, leading=34, textColor=ESCURO, spaceAfter=3 * mm)
    sub = ParagraphStyle("s", fontName="Helvetica", fontSize=9, textColor=SUAVE, spaceAfter=10 * mm)
    cab = ParagraphStyle("c", fontName="Helvetica-Bold", fontSize=8, textColor=SUAVE, leading=10)
    cab_d = ParagraphStyle("cd", parent=cab, alignment=TA_RIGHT)
    num_e = ParagraphStyle("n", fontName="Times-Roman", fontSize=22, leading=24, textColor=ESCURO)
    nome_e = ParagraphStyle("nm", fontName="Helvetica", fontSize=13, leading=16, textColor=colors.HexColor("#2f2318"))
    qtd_e = ParagraphStyle("q", fontName="Helvetica", fontSize=9.5, leading=12, textColor=SUAVE, alignment=TA_RIGHT)
    num_ord = lambda s: (0, int(s)) if s.isdigit() else (1, s)
    ids = sorted(set(nomes) | set(modelos), key=num_ord)
    linhas = [[Paragraph("Nº", cab), Paragraph("FORNECEDOR", cab), Paragraph("MODELOS", cab_d)]]
    for i in ids:
        n = modelos.get(i, 0)
        linhas.append([Paragraph(i, num_e), Paragraph(esc_xml(nomes.get(i, "—")), nome_e),
                       Paragraph(f"{n} modelo{'s' if n != 1 else ''}" if n else "—", qtd_e)])
    t = Table(linhas, colWidths=[22 * mm, None, 35 * mm], repeatRows=1)
    t.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LINEBELOW", (0, 0), (-1, 0), 0.9, ESCURO),
        ("LINEBELOW", (0, 1), (-1, -1), 0.4, LINHA),
        ("TOPPADDING", (0, 0), (-1, -1), 7), ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
        ("LEFTPADDING", (0, 0), (-1, -1), 4), ("RIGHTPADDING", (0, 0), (-1, -1), 4),
    ]))
    doc.build([Paragraph("Fornecedores", titulo),
               Paragraph(f"Maneira Vaidosa · {COLECAO} · número usado na referência (ex.: 4-2060) e nas tabelas de preços", sub),
               t])


def esc_xml(t):
    return str(t).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def main():
    SAIDA.mkdir(exist_ok=True)
    gerar(SAIDA / "Tabela de Preços (com fotos).pdf", com_fotos=True)
    gerar(SAIDA / "Tabela de Preços.pdf", com_fotos=False)
    print(f"✓ {SAIDA.relative_to(RAIZ)}/Tabela de Preços (com fotos).pdf")
    print(f"✓ {SAIDA.relative_to(RAIZ)}/Tabela de Preços.pdf")
    gerar_fornecedores(SAIDA / "Fornecedores.pdf")
    print(f"✓ {SAIDA.relative_to(RAIZ)}/Fornecedores.pdf")


if __name__ == "__main__":
    main()
