"""Caixa registradora em 3D (isométrica), desenhada com Pillow, para animar no topo da página do DRE.

quadros(largura, altura) devolve a lista de imagens da animação:
teclas sendo digitadas -> visor conta -> gaveta abre (com notas e uma moeda saltando) -> gaveta fecha.
"""
import math
import os
import sys

from PIL import Image, ImageDraw, ImageFont

FUNDO = (33, 25, 21)          # preto da marca (#211915)
OURO = (203, 176, 78)         # dourado da marca (#CBB04E)


def _asset(nome):
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    if nome.startswith("Inter-"):                       # as fontes ficam na pasta "fontes"
        p = os.path.join(base, "fontes", nome)
        if os.path.exists(p):
            return p
    return os.path.join(base, "assets", nome)


def _mistura(c, f):
    return tuple(max(0, min(255, int(v * f))) for v in c)


class _Cena:
    def __init__(self, esc, ox, oy):
        self.esc, self.ox, self.oy = esc, ox, oy
        self.c30, self.s30 = math.cos(math.radians(30)), math.sin(math.radians(30))

    def p(self, x, y, z):
        """Projeção isométrica: x para a direita-baixo, y para a esquerda-baixo (frente), z para cima."""
        return (self.ox + (x - y) * self.c30 * self.esc, self.oy + ((x + y) * self.s30 - z) * self.esc)

    def caixa(self, d, x0, y0, z0, dx, dy, dz, cor, contorno=None):
        """Desenha um bloco: topo (claro), frente y=y1 (médio) e lado x=x1 (escuro)."""
        x1, y1, z1 = x0 + dx, y0 + dy, z0 + dz
        p = self.p
        topo = [p(x0, y0, z1), p(x1, y0, z1), p(x1, y1, z1), p(x0, y1, z1)]
        frente = [p(x0, y1, z0), p(x1, y1, z0), p(x1, y1, z1), p(x0, y1, z1)]
        lado = [p(x1, y0, z0), p(x1, y1, z0), p(x1, y1, z1), p(x1, y0, z1)]
        lw = max(1, int(self.esc * 0.6))
        for face, f in ((lado, 0.62), (frente, 0.82), (topo, 1.0)):
            d.polygon(face, fill=_mistura(cor, f), outline=contorno, width=lw if contorno else 0)


def _ease(t):
    return 1 - (1 - t) ** 3


def quadros(largura=150, altura=128, n=40, valor_final=13868):
    S = 3                                    # desenha 3x maior e reduz (bordas suaves)
    W, H = largura * S, altura * S
    esc = W / 150.0 * 1.0
    try:
        fonte = ImageFont.truetype(_asset("Inter-Bold.ttf"), int(6.2 * esc))
    except OSError:
        fonte = ImageFont.load_default()
    corpo, creme, escuro = (214, 190, 110), (245, 239, 217), (58, 48, 42)
    teclas = [(i, j) for j in range(3) for i in range(4)]
    seq = [5, 2, 9, 0, 7, 11, 3]             # ordem das teclas "digitadas"
    imgs = []
    for f in range(n):
        t = f / (n - 1)
        # tempo: 0-0.35 digita, 0.35-0.55 abre, 0.55-0.8 aberta, 0.8-1 fecha
        if t < 0.35:
            abre = 0.0
        elif t < 0.55:
            abre = _ease((t - 0.35) / 0.2)
        elif t < 0.8:
            abre = 1.0
        else:
            abre = 1 - _ease((t - 0.8) / 0.2)
        apertada = seq[int(t / 0.35 * len(seq))] if t < 0.35 else None
        valor = int(min(1.0, t / 0.35) * abs(valor_final))

        im = Image.new("RGBA", (W, H), FUNDO + (255,))
        d = ImageDraw.Draw(im)
        c = _Cena(esc, W * 0.47, H * 0.36)
        # sombra no chão
        sx, sy = c.p(50, 45, 0)
        d.ellipse([sx - 62 * esc, sy - 12 * esc, sx + 62 * esc, sy + 22 * esc], fill=(24, 18, 15, 255))
        # base com a gaveta
        c.caixa(d, 0, 0, 0, 90, 70, 20, corpo, contorno=_mistura(corpo, 0.55))
        # fenda da gaveta na frente
        a, b = c.p(8, 70, 4), c.p(82, 70, 4)
        a2, b2 = c.p(8, 70, 16), c.p(82, 70, 16)
        d.polygon([a, b, b2, a2], fill=_mistura(corpo, 0.7), outline=_mistura(corpo, 0.5))
        # gaveta saindo para a frente (+y)
        sai = 30 * abre
        if sai > 0.5:
            c.caixa(d, 8, 70, 4, 74, sai, 12, creme, contorno=_mistura(creme, 0.6))
            # dinheiro dentro (aparece no topo da gaveta)
            for k, x in enumerate((12, 30, 48, 64)):
                if sai > 6:
                    c.caixa(d, x, 72, 16, 14, min(sai - 4, 22), 1.2, OURO if k % 2 else (233, 222, 190))
            # puxador
            px, py = c.p(45, 70 + sai, 10)
            d.ellipse([px - 3 * esc, py - 2 * esc, px + 3 * esc, py + 2 * esc], fill=escuro)
        # corpo de cima, com teclado inclinado (degraus)
        c.caixa(d, 4, 4, 20, 82, 34, 26, corpo, contorno=_mistura(corpo, 0.55))
        c.caixa(d, 4, 38, 20, 82, 26, 8, corpo, contorno=_mistura(corpo, 0.55))
        # teclas
        for idx, (i, j) in enumerate(teclas):
            x, y = 12 + i * 17, 41 + j * 7.5
            baixa = idx == apertada
            cor_t = OURO if baixa else creme
            c.caixa(d, x, y, 28 - (1.5 if baixa else 0), 12, 5, 2.5 if not baixa else 1, cor_t, contorno=_mistura(cor_t, 0.55))
        # visor (torre)
        c.caixa(d, 40, 8, 46, 44, 10, 20, escuro, contorno=(20, 15, 12))
        tela = [c.p(42, 18, 49), c.p(82, 18, 49), c.p(82, 18, 64), c.p(42, 18, 64)]
        d.polygon(tela, fill=(18, 14, 12))
        tx, ty = c.p(62, 18, 56.5)
        txt = "R$ " + f"{valor:,}".replace(",", ".")
        d.text((tx, ty), txt, font=fonte, fill=OURO, anchor="mm")
        # "ding" quando a gaveta abre
        if 0.35 <= t < 0.6:
            cx, cy = c.p(88, 8, 72)
            for r_ in (8, 13):
                d.arc([cx - r_ * esc, cy - r_ * esc, cx + r_ * esc, cy + r_ * esc], 200, 340, fill=OURO, width=int(esc * 1.3))
        # moeda saltando da gaveta
        if 0.45 <= t < 0.8:
            u = (t - 0.45) / 0.35
            mx, my = c.p(30, 82, 18 + 40 * math.sin(u * math.pi))
            rx, ry = 6 * esc, 6 * esc * abs(math.cos(u * 3 * math.pi)) + 1.2 * esc
            d.ellipse([mx - rx, my - ry, mx + rx, my + ry], fill=OURO, outline=_mistura(OURO, 0.6), width=int(esc))
        imgs.append(im.resize((largura, altura), Image.LANCZOS))
    return imgs


if __name__ == "__main__":
    q = quadros()
    q[0].save("/tmp/caixa.gif", save_all=True, append_images=q[1:], duration=33, loop=0)
    q[25].save("/tmp/caixa_aberta.png")
