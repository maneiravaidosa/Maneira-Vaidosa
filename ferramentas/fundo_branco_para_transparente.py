"""
Tira o fundo BRANCO de uma foto a que o fundo já foi removido à mão (mas que ficou guardada com fundo branco
em vez de transparente) e guarda-a na pasta "fotos prontas", pronta para o conversor.

Uso (na pasta do projeto):
    python ferramentas/fundo_branco_para_transparente.py foto.webp 2093_branco

Só sai o branco puro: o que toca nas bordas da imagem e as zonas grandes fechadas dentro do sapato
(ex.: dentro da argola da correia). A pele branca do sapato não é branco puro, por isso fica.
Depois de correr, converta essa foto: python ferramentas/converter_fotos.py 2093_branco.jpg
"""
import sys
from collections import deque
from pathlib import Path

from PIL import Image, ImageChops, ImageFilter

RAIZ = Path(__file__).resolve().parent.parent
PRONTAS = RAIZ / "fotos prontas"


def tirar_fundo_branco(im: Image.Image, area_min=0.002) -> Image.Image:
    im = im.convert("RGB")
    w, h = im.size
    r, g, b = im.split()
    mais_escuro = ImageChops.darker(ImageChops.darker(r, g), b)
    branco = mais_escuro.point(lambda v: 255 if v >= 244 else 0)
    px = branco.load()
    vistos = bytearray(w * h)
    fundo = Image.new("L", (w, h), 0)
    fp = fundo.load()
    limite = area_min * w * h
    for y0 in range(h):
        for x0 in range(w):
            if not px[x0, y0] or vistos[y0 * w + x0]:
                continue
            zona, fila = [], deque([(x0, y0)])
            vistos[y0 * w + x0] = 1
            while fila:
                x, y = fila.popleft()
                zona.append((x, y))
                for nx, ny in ((x + 1, y), (x - 1, y), (x, y + 1), (x, y - 1)):
                    if 0 <= nx < w and 0 <= ny < h and px[nx, ny] and not vistos[ny * w + nx]:
                        vistos[ny * w + nx] = 1
                        fila.append((nx, ny))
            toca_borda = any(x in (0, w - 1) or y in (0, h - 1) for x, y in zona)
            if toca_borda or len(zona) >= limite:
                for x, y in zona:
                    fp[x, y] = 255
    alfa = ImageChops.invert(fundo.filter(ImageFilter.MaxFilter(3))).filter(ImageFilter.GaussianBlur(0.7))
    resultado = im.convert("RGBA")
    resultado.putalpha(alfa)
    return resultado


def main():
    if len(sys.argv) != 3:
        print(__doc__)
        sys.exit(1)
    origem, nome = Path(sys.argv[1]), sys.argv[2]
    PRONTAS.mkdir(exist_ok=True)
    saida = PRONTAS / f"{nome}.png"
    tirar_fundo_branco(Image.open(origem)).save(saida, optimize=True)
    print(f"✓ {saida.relative_to(RAIZ)}")


if __name__ == "__main__":
    main()
