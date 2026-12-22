"""DRE do Escritório – Ricardo Scharff Assessoria Contábil (CRC/RS 069487)

Anexe o extrato do mês (PDF ou OFX) e o programa classifica os lançamentos
pelas regras, confere com o saldo do banco e gera o DRE em tela, PDF e Excel.
"""
import importlib.util
import json
import os
import re
import subprocess
import sys
import tkinter as tk
from copy import deepcopy
from tkinter import filedialog, font as tkfont, messagebox, ttk

import atualizador as atu
import login
import nuvem
from sincronia import Sincronia
import backup as bk
import banco
import threading
import time
from versao import VERSAO
import nucleo as n
import relatorio as rel

# paleta
PRETO, DOURADO, BRANCO = "#211915", "#CBB04E", "#FFFFFF"
CLARO, CAMPO, ZEBRA = "#F5EFD9", "#F3F0EA", "#FAF8F4"
MUDO, HOVER_ESCURO, SELEC = "#7A6F68", "#3A2F2A", "#EEE3BE"
CURTOS = {"Guias de clientes repassadas": "Guias de clientes", "Impostos e taxas do escritório": "Impostos e taxas",
          "Despesas administrativas": "Administrativas", "Funcionários": "Funcionários",
          "Resultado líquido do mês": "Resultado líquido"}
FUNDO = "#F2F0EC"          # fundo do app (cinza quente bem claro), cartões em branco
GRUPOS = list(n.CATS.values())          # grupos fixos do DRE
GRUPO_POR_NOME = {v: k for k, v in n.CATS.items()}
NOVA_CAT = "+ Nova categoria..."
SINAIS = {"Ambos": "", "C (entradas)": "C", "D (saídas)": "D"}
SINAL_NOME = {v: k for k, v in SINAIS.items()}
ORIGENS = {"Qualquer": "", "Conta PJ (CNPJ)": "PJ", "Conta PF (CPF)": "PF"}
ORIGEM_NOME = {"": "Qualquer", "PJ": "PJ", "PF": "PF"}


# ---------------------------------------------------------------- ambiente
def carregar_fontes():
    """Carrega a Inter só para este programa (sem instalar no Windows)."""
    if sys.platform != "win32":
        return
    try:
        import ctypes, shutil
        # O Windows trava o arquivo da fonte enquanto o app está aberto. Carrega uma cópia guardada em
        # %LOCALAPPDATA%\DRE-RS\fontes, para a pasta do app ficar livre e a atualização poder trocar os arquivos.
        cache = os.path.join(os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), "DRE-RS", "fontes")
        os.makedirs(cache, exist_ok=True)
        for peso in ("Regular", "Medium", "SemiBold", "Bold"):
            orig = rel.asset(f"Inter-{peso}.ttf")
            copia = os.path.join(cache, f"Inter-{peso}.ttf")
            try:
                if not os.path.exists(copia) or os.path.getsize(copia) != os.path.getsize(orig):
                    shutil.copy2(orig, copia)
            except OSError:
                copia = orig if not os.path.exists(copia) else copia
            ctypes.windll.gdi32.AddFontResourceExW(copia, 0x10, 0)
    except Exception:
        pass


def verificar_dependencias(raiz):
    """Se faltar biblioteca (rodando pelo Python), oferece instalar na hora."""
    if getattr(sys, "frozen", False):
        return
    faltam = [p for p, m in (("pdfplumber", "pdfplumber"), ("reportlab", "reportlab"), ("openpyxl", "openpyxl"), ("pillow", "PIL"))
              if importlib.util.find_spec(m) is None]
    if not faltam:
        return
    if not messagebox.askyesno("Componentes", "Faltam componentes para ler PDF e gerar relatórios:\n\n" + ", ".join(faltam) +
                               "\n\nInstalar agora? (precisa de internet, leva menos de 1 minuto)", parent=raiz):
        return
    raiz.configure(cursor="watch")
    raiz.update()
    r = subprocess.run([sys.executable, "-m", "pip", "install", "--user", *faltam], capture_output=True, text=True)
    raiz.configure(cursor="")
    if r.returncode == 0:
        import site
        importlib.invalidate_caches()
        try:
            sys.path.append(site.getusersitepackages())
        except Exception:
            pass
        messagebox.showinfo("Componentes", "Componentes instalados. Pode anexar o extrato.", parent=raiz)
    else:
        messagebox.showerror("Componentes", "Não consegui instalar. Rode no prompt:\n\n"
                             f"\"{sys.executable}\" -m pip install {' '.join(faltam)}\n\n{r.stderr[-400:]}", parent=raiz)


# ---------------------------------------------------------------- componentes
def rrect(cv, x1, y1, x2, y2, r, **kw):
    """Retângulo de cantos arredondados num Canvas."""
    r = max(0, min(r, (x2 - x1) / 2, (y2 - y1) / 2))
    p = [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2, x2 - r, y2,
         x1 + r, y2, x1, y2, x1, y2 - r, x1, y1 + r, x1, y1]
    return cv.create_polygon(p, smooth=True, **kw)


class Botao(tk.Canvas):
    """Botão com cantos arredondados. Tipos:
    ouro / claro  -> sem fundo, só contorno (cabeçalho preto)
    preto         -> preenchido (ação principal nos cartões)
    contorno      -> sem fundo, contorno cinza (ações secundárias)
    texto         -> só o texto"""
    TIPOS = {  # fundo, contorno, texto, fundo no hover, texto no hover
        "ouro": (None, DOURADO, DOURADO, DOURADO, PRETO),
        "claro": (None, "#6E625C", BRANCO, HOVER_ESCURO, BRANCO),
        "ouro_sem": (None, None, DOURADO, HOVER_ESCURO, DOURADO),   # sem borda (cabeçalho)
        "claro_sem": (None, None, BRANCO, HOVER_ESCURO, BRANCO),
        "preto": (PRETO, PRETO, BRANCO, HOVER_ESCURO, BRANCO),
        "contorno": (None, "#D3CDC5", PRETO, CAMPO, PRETO),
        "texto": (None, None, MUDO, CAMPO, PRETO),
    }
    APELIDOS = {"primario": "preto", "suave": "contorno", "escuro": "claro"}

    def __init__(self, pai, texto, comando, tipo="contorno", fonte=None, raio=12, padx=20, pady=9, icone=False):
        tipo = self.APELIDOS.get(tipo, tipo)
        self.bgpai = pai.cget("bg")
        self.fill, self.borda, self.fg, self.hv_fill, self.hv_fg = self.TIPOS[tipo]
        self.fonte = tkfont.Font(font=fonte) if fonte else tkfont.nametofont("TkDefaultFont")
        self.texto_, self.raio, self.padx, self.pady, self.icone = texto, raio, padx, pady, icone
        super().__init__(pai, bg=self.bgpai, highlightthickness=0, bd=0, cursor="hand2")
        self.comando, self.ativo, self.hover = comando, True, False
        self._medir()
        self.bind("<Enter>", lambda e: self._estado(True))
        self.bind("<Leave>", lambda e: self._estado(False))
        self.bind("<Button-1>", lambda e: self.ativo and self.comando())

    def _medir(self):
        extra = 26 if self.icone else 0
        self.w = self.fonte.measure(self.texto_) + 2 * self.padx + extra
        self.h = self.fonte.metrics("linespace") + 2 * self.pady
        self.configure(width=self.w, height=self.h)
        self._desenhar()

    def _desenhar(self):
        self.delete("all")
        on = self.hover and self.ativo
        fill = self.hv_fill if on else (self.fill or self.bgpai)
        fg = self.hv_fg if on else self.fg
        borda = self.borda
        if not self.ativo:
            fg, borda = "#9C928B", ("#5A504A" if self.bgpai == PRETO else "#E2DDD6") if self.borda else None
        rrect(self, 1, 1, self.w - 2, self.h - 2, self.raio, fill=fill, outline=borda or fill, width=1.4)
        x = self.padx
        if self.icone:  # três linhas (menu)
            cy = self.h / 2
            for dy in (-5, 0, 5):
                self.create_line(x, cy + dy, x + 14, cy + dy, fill=fg, width=2, capstyle="round")
            x += 26
        self.create_text(x, self.h / 2, text=self.texto_, fill=fg, font=self.fonte, anchor="w")

    def _estado(self, h):
        self.hover = h
        self._desenhar()

    def texto(self, t):
        self.texto_ = t
        self._medir()

    def habilitar(self, sim):
        self.ativo = sim
        self.configure(cursor="hand2" if sim else "arrow")
        self._desenhar()


class MenuPaginas(Botao):
    """Botão de menu no canto: mostra a página atual e abre a lista de páginas."""

    def __init__(self, pai, fonte, ao_trocar):
        self.ao_trocar, self.paginas, self.atual = ao_trocar, {}, None
        super().__init__(pai, "Menu", self._abrir, "claro", fonte, icone=True)
        self.menu = tk.Menu(self, tearoff=0, font=fonte, bg=BRANCO, fg=PRETO, activebackground=SELEC,
                            activeforeground=PRETO, bd=0, relief="flat", activeborderwidth=0)
        self.var = tk.StringVar()

    def add(self, chave, texto):
        self.paginas[chave] = texto
        self.menu.add_radiobutton(label=texto, value=chave, variable=self.var, selectcolor=DOURADO,
                                  command=lambda c=chave: self.selecionar(c))

    def texto(self, chave, texto):
        self.paginas[chave] = texto
        self.menu.entryconfigure(list(self.paginas).index(chave), label=texto)

    def selecionar(self, chave):
        self.atual = chave
        self.var.set(chave)
        Botao.texto(self, self.paginas[chave].split(" (")[0] + "  ⌄")
        self.ao_trocar(chave)

    def _abrir(self):
        self.menu.tk_popup(self.winfo_rootx(), self.winfo_rooty() + self.h + 4)


class NavPaginas(tk.Frame):
    """Telas no cabeçalho. A tela ativa fica numa pílula de "vidro" (cantos arredondados, estilo Apple)."""
    TXT, TXT_ATIVO = "#B8AEA6", BRANCO
    VIDRO, VIDRO_TOPO, VIDRO_BORDA, HOVER = "#38302B", "#463C36", "#62564F", "#2B2420"

    MAIS = "__mais__"

    def __init__(self, pai, fonte, fonte_sel, ao_trocar):
        super().__init__(pai, bg=PRETO)
        self.fonte, self.fonte_sel, self.ao_trocar = tkfont.Font(font=fonte), tkfont.Font(font=fonte_sel), ao_trocar
        self.f_base, self.fs_base = self.fonte.cget("size"), self.fonte_sel.cget("size")
        self.itens, self.textos, self.atual, self.hover = {}, {}, None, None
        self.folga, self.ocultas, self._larg = 28, [], 0
        # pílula "Mais ▾" para as telas que não cabem na largura da janela
        self.mais = tk.Canvas(self, bg=PRETO, highlightthickness=0, bd=0, cursor="hand2")
        self.mais.bind("<Button-1>", self._menu_mais)
        self.mais.bind("<Enter>", lambda e: self._hover(self.MAIS))
        self.mais.bind("<Leave>", lambda e: self._hover(None))

    def add(self, chave, texto):
        c = tk.Canvas(self, bg=PRETO, highlightthickness=0, bd=0, cursor="hand2")
        c.pack(side="left", padx=2)
        c.bind("<Button-1>", lambda e: self.selecionar(chave))
        c.bind("<Enter>", lambda e: self._hover(chave))
        c.bind("<Leave>", lambda e: self._hover(None))
        self.itens[chave], self.textos[chave] = c, texto
        self._desenhar(chave)

    def _desenhar(self, chave):
        if chave == self.MAIS:
            c = self.mais
            ativo = self.atual in self.ocultas
            t = (self.textos[self.atual] + " ▾") if ativo else "Mais ▾"
        else:
            c, t = self.itens[chave], self.textos[chave]
            ativo = chave == self.atual
        f = self.fonte_sel if ativo else self.fonte
        w, h = f.measure(t) + self.folga, f.metrics("linespace") + 14
        c.configure(width=w, height=h)
        c.delete("all")
        if ativo and Image is not None:  # vidro de verdade (Pillow)
            c._img = imagem_vidro(int(w), int(h))
            c.create_image(0, 0, image=c._img, anchor="nw")
        elif ativo:
            rrect(c, 1, 1, w - 2, h - 2, h / 2, fill=self.VIDRO, outline=self.VIDRO_BORDA, width=1)
            rrect(c, 3, 3, w - 4, h / 2, (h / 2) - 3, fill=self.VIDRO_TOPO, outline=self.VIDRO_TOPO)
        elif chave == self.hover:
            rrect(c, 1, 1, w - 2, h - 2, h / 2, fill=self.HOVER, outline=self.HOVER)
        c.create_text(w / 2, h / 2, text=t, font=f, fill=self.TXT_ATIVO if ativo else self.TXT)

    def _hover(self, chave):
        antigo, self.hover = self.hover, chave
        for k in {antigo, chave} - {None}:
            self._desenhar(k)

    def texto(self, chave, texto):
        self.textos[chave] = texto
        self._desenhar(chave)
        self.ajustar(self._larg, forcar=True)

    def selecionar(self, chave):
        self.atual = chave
        for k in self.itens:
            self._desenhar(k)
        if self.ocultas:
            self._desenhar(self.MAIS)
        self.ao_trocar(chave)

    def _menu_mais(self, e=None):
        m = tk.Menu(self, tearoff=0, bg=PRETO, fg=BRANCO, activebackground=self.VIDRO_TOPO, activeforeground=BRANCO,
                    bd=0, font=self.fonte)
        for k in self.ocultas:
            m.add_command(label=("•  " if k == self.atual else "    ") + self.textos[k], command=lambda k=k: self.selecionar(k))
        m.tk_popup(self.mais.winfo_rootx(), self.mais.winfo_rooty() + self.mais.winfo_height())

    def _medida(self, folga):
        return sum((self.fonte_sel if k == self.atual else self.fonte).measure(t) + folga + 4 for k, t in self.textos.items())

    def ajustar(self, largura, forcar=False):
        """Cabeçalho responsivo: aperta o espaço entre as telas, depois a letra; o que ainda não couber vai para "Mais ▾"."""
        if largura < 50 or (largura == self._larg and not forcar):
            return
        self._larg = largura
        modo = None
        for folga, menos in ((28, 0), (20, 0), (14, 0), (12, 1)):
            self.fonte.configure(size=self.f_base - menos)
            self.fonte_sel.configure(size=self.fs_base - menos)
            if self._medida(folga) <= largura:
                modo = folga
                break
        self.folga = modo or 12
        ocultas = []
        if modo is None:                      # nem apertado cabe: as últimas telas vão para "Mais ▾"
            chaves = list(self.textos)
            larg_mais = self.fonte_sel.measure("Livro Caixa ▾") + self.folga + 4
            usado = larg_mais
            visiveis = []
            for k in chaves:
                w = (self.fonte_sel if k == self.atual else self.fonte).measure(self.textos[k]) + self.folga + 4
                if usado + w <= largura and not ocultas:
                    visiveis.append(k)
                    usado += w
                else:
                    ocultas.append(k)
        self.ocultas = ocultas
        for c in list(self.itens.values()) + [self.mais]:
            c.pack_forget()
        for k, c in self.itens.items():
            self._desenhar(k)
            if k not in ocultas:
                c.pack(side="left", padx=2)
        if ocultas:
            self._desenhar(self.MAIS)
            self.mais.pack(side="left", padx=2)


# ---------------------------------------------------------------- desenho com Pillow (sombra e vidro)
try:
    from PIL import Image, ImageDraw, ImageFilter, ImageTk
except ImportError:  # sem Pillow: cantos simples, sem sombra
    Image = None

_CACHE_IMG = {}


def _rgb(c):
    c = c.lstrip("#")
    return tuple(int(c[i:i + 2], 16) for i in (0, 2, 4))


def _mascara_arredondada(w, h, r, escala=3):
    m = Image.new("L", (w * escala, h * escala), 0)
    ImageDraw.Draw(m).rounded_rectangle((0, 0, w * escala - 1, h * escala - 1), r * escala, fill=255)
    return m.resize((w, h), Image.LANCZOS)


def imagem_cartao(w, h, cor, raio, fundo, borda, caixa):
    """Fundo do cartão: sombra projetada suave (desfocada) + cartão de cantos lisos."""
    chave = (w, h, cor, raio, fundo, borda, caixa)
    if chave in _CACHE_IMG:
        return _CACHE_IMG[chave]
    x1, y1, x2, y2 = caixa
    img = Image.new("RGBA", (w, h), _rgb(fundo) + (255,))
    claro = sum(_rgb(fundo)) > 600
    # sombra: duas camadas (uma curta e firme, outra larga e suave), como no macOS/iOS
    for dy, blur, alfa in ((2, 2, 28 if claro else 60), (5, 7, 34 if claro else 80)):
        sombra = Image.new("RGBA", (w, h), (0, 0, 0, 0))
        ImageDraw.Draw(sombra).rounded_rectangle((x1, y1 + dy, x2, y2 + dy), raio, fill=(20, 12, 8, alfa))
        img.alpha_composite(sombra.filter(ImageFilter.GaussianBlur(blur)))
    cw, ch = x2 - x1, y2 - y1
    corpo = Image.new("RGBA", (cw, ch), _rgb(cor) + (255,))
    if borda:
        bd = Image.new("RGBA", (cw, ch), _rgb(borda) + (255,))
        interno = _mascara_arredondada(cw - 2, ch - 2, max(1, raio - 1))
        bd.paste(corpo.crop((0, 0, cw - 2, ch - 2)), (1, 1), interno)
        corpo = bd
    img.paste(corpo, (x1, y1), _mascara_arredondada(cw, ch, raio))
    foto = ImageTk.PhotoImage(img)
    if len(_CACHE_IMG) > 400:
        _CACHE_IMG.clear()
    _CACHE_IMG[chave] = foto
    return foto


def imagem_vidro(w, h, fundo=PRETO):
    """Pílula de vidro: translúcida, reflexo em cima, brilho dourado embaixo, borda clara e sombra."""
    chave = ("vidro", w, h, fundo)
    if chave in _CACHE_IMG:
        return _CACHE_IMG[chave]
    m = 3  # margem para a sombra
    pw, ph = w - 2 * m, h - 2 * m
    r = ph // 2
    img = Image.new("RGBA", (w, h), _rgb(fundo) + (255,))
    sombra = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    ImageDraw.Draw(sombra).rounded_rectangle((m, m + 2, m + pw, m + ph + 2), r, fill=(0, 0, 0, 150))
    img.alpha_composite(sombra.filter(ImageFilter.GaussianBlur(3)))
    mascara = _mascara_arredondada(pw, ph, r)
    vidro = Image.new("RGBA", (pw, ph), (255, 255, 255, 0))
    px = vidro.load()
    for y in range(ph):
        t = y / max(1, ph - 1)
        branco = 95 * max(0.0, 1 - t / 0.55) ** 1.6 + 34          # reflexo forte em cima, base translúcida
        ouro = 70 * max(0.0, (t - 0.55) / 0.45) ** 1.5             # brilho quente embaixo
        a = branco + ouro
        cr = (255 * branco + 203 * ouro) / max(a, 1)
        cg = (255 * branco + 176 * ouro) / max(a, 1)
        cb = (255 * branco + 78 * ouro) / max(a, 1)
        for x in range(pw):
            px[x, y] = (int(cr), int(cg), int(cb), int(min(255, a)))
    camada = Image.new("RGBA", (pw, ph), (0, 0, 0, 0))
    camada.paste(vidro, (0, 0), mascara)
    # borda: clara em cima, mais apagada embaixo
    borda = Image.new("RGBA", (pw * 3, ph * 3), (0, 0, 0, 0))
    ImageDraw.Draw(borda).rounded_rectangle((1, 1, pw * 3 - 2, ph * 3 - 2), r * 3, outline=(255, 255, 255, 120), width=3)
    borda = borda.resize((pw, ph), Image.LANCZOS)
    fade = Image.linear_gradient("L").resize((pw, ph)).point(lambda v: 255 - int(v * 0.7))
    borda.putalpha(Image.composite(borda.getchannel("A"), Image.new("L", (pw, ph), 0), fade))
    camada.alpha_composite(borda)
    img.alpha_composite(camada, (m, m))
    foto = ImageTk.PhotoImage(img)
    _CACHE_IMG[chave] = foto
    return foto


class VidroResultado(tk.Canvas):
    """Faixa do resultado líquido em glassmorphism: vidro fosco sobre luzes douradas desfocadas,
    véu translúcido, borda clara e brilho no topo (desenhado com o Pillow, o Tk não tem desfoque)."""
    ALTURA = 52

    def __init__(self, pai, titulo, valor_txt, fonte_tit, fonte_val, ao_clicar):
        super().__init__(pai, height=self.ALTURA, bg=FUNDO, highlightthickness=0, bd=0, cursor="hand2")
        self.titulo, self.valor_txt, self.ft, self.fv, self.ao_clicar = titulo, valor_txt, fonte_tit, fonte_val, ao_clicar
        self._foto, self._larg, self._alt, self._sobre = None, 0, 0, False
        self.bind("<Configure>", lambda e: self._desenhar(e.width, e.height))
        self.bind("<Button-1>", lambda e: self.ao_clicar())
        self.bind("<Enter>", lambda e: self._hover(True))
        self.bind("<Leave>", lambda e: self._hover(False))

    def _hover(self, sim):
        self._sobre = sim
        self._desenhar(self._larg, self._alt, forcar=True)

    def _imagem(self, w, h):
        from PIL import Image, ImageDraw, ImageFilter
        e = 2                                   # desenha em dobro e reduz: cantos lisos
        W, H, r, m = w * e, h * e, 14 * e, 2 * e
        hexa = lambda c: tuple(int(c[i:i + 2], 16) for i in (1, 3, 5))
        # cena atrás do vidro: fundo da marca com luzes douradas e quentes desfocadas
        cena = Image.new("RGB", (W, H), hexa(PRETO))
        luz = Image.new("RGB", (W, H), (0, 0, 0))
        d = ImageDraw.Draw(luz)
        d.ellipse((int(W * 0.30), int(-H * 1.1), int(W * 0.62), int(H * 1.2)), fill=hexa(DOURADO))
        d.ellipse((int(-W * 0.10), int(H * 0.30), int(W * 0.22), int(H * 2.0)), fill=(122, 86, 52))
        d.ellipse((int(W * 0.80), int(-H * 0.8), int(W * 1.10), int(H * 0.60)), fill=(96, 74, 60))
        luz = luz.filter(ImageFilter.GaussianBlur(H * 0.55))
        cena = Image.blend(cena, luz, 0.55 if self._sobre else 0.45)
        # véu de vidro fosco por cima (branco translúcido) e brilho no terço de cima
        veu = Image.new("RGBA", (W, H), (255, 255, 255, 30 if self._sobre else 22))
        brilho = Image.new("L", (1, H))
        for y in range(H):
            brilho.putpixel((0, y), int(max(0, 1 - y / (H * 0.55)) * 46))
        veu.paste((255, 255, 255), (0, 0, W, H), brilho.resize((W, H)))
        cena = Image.alpha_composite(cena.convert("RGBA"), veu)
        # recorte arredondado, borda clara do vidro e fundo da página nos cantos
        mascara = Image.new("L", (W, H), 0)
        ImageDraw.Draw(mascara).rounded_rectangle((m, m, W - 1 - m, H - 1 - m), r, fill=255)
        final = Image.new("RGBA", (W, H), hexa(FUNDO) + (255,))
        sombra = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        ImageDraw.Draw(sombra).rounded_rectangle((m, m + e * 2, W - 1 - m, H - 1), r, fill=(33, 25, 21, 70))
        final = Image.alpha_composite(final, sombra.filter(ImageFilter.GaussianBlur(e * 2)))
        final.paste(cena, (0, 0), mascara)
        borda = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        bd = ImageDraw.Draw(borda)
        bd.rounded_rectangle((m, m, W - 1 - m, H - 1 - m), r, outline=(255, 255, 255, 70), width=e)
        bd.rounded_rectangle((m + e, m + e, W - 1 - m - e, H - 1 - m - e), r - e, outline=(255, 255, 255, 18), width=e)
        final = Image.alpha_composite(final, borda)
        return final.resize((w, h), Image.LANCZOS)

    def _desenhar(self, w, h, forcar=False):
        if w < 40 or h < 20 or ((w, h) == (self._larg, self._alt) and not forcar):
            return
        from PIL import ImageTk
        self._larg, self._alt = w, h          # usa a altura que sobrou na tela (pode ser menor que ALTURA)
        self._foto = ImageTk.PhotoImage(self._imagem(w, h))
        self.delete("all")
        self.create_image(0, 0, image=self._foto, anchor="nw")
        meio = h // 2
        self.create_text(22, meio, text=self.titulo, fill=BRANCO, font=self.ft, anchor="w")
        self.create_text(w - 20, meio, text="›", fill="#E9DFC2", font=self.ft, anchor="e")
        self.create_text(w - 40, meio, text=self.valor_txt, fill="#E2C766" if self._sobre else DOURADO, font=self.fv, anchor="e")


class Cartao(tk.Canvas):
    """Cartão de cantos arredondados com sombra projetada ("flutuante"). Use .inner para o conteúdo.
    ajustar=True: a altura acompanha o conteúdo."""
    ML, MT, MB = 8, 2, 13   # espaço em volta do cartão para a sombra

    def __init__(self, pai, cor=BRANCO, raio=18, pad=18, ajustar=False, borda=None, sombra=True, **kw):
        super().__init__(pai, bg=pai.cget("bg"), highlightthickness=0, bd=0, **kw)
        self.cor, self.raio, self.pad, self.ajustar, self.borda = cor, raio, pad, ajustar, borda
        self.sombra = sombra and Image is not None
        self.ml, self.mt, self.mb = (self.ML, self.MT, self.MB) if self.sombra else (0, 0, 0)
        self.inner = tk.Frame(self, bg=cor)
        self.win = self.create_window(pad + self.ml, pad + self.mt, window=self.inner, anchor="nw")
        self.bind("<Configure>", self._redesenhar)
        if ajustar:
            self.inner.bind("<Configure>", lambda e: self.configure(
                height=self.inner.winfo_reqheight() + 2 * pad + self.mt + self.mb))

    def clicavel(self, comando):
        """Torna o cartão inteiro clicável (inclusive os textos dentro dele)."""
        def ligar(w):
            w.bind("<Button-1>", lambda e: comando(), add="+")
            w.configure(cursor="hand2")
            for c in w.winfo_children():
                ligar(c)
        ligar(self)

    def _redesenhar(self, e):
        self.delete("fundo")
        w, h = e.width, e.height
        caixa = (self.ml, self.mt, w - self.ml, h - self.mb)
        if self.sombra and w > 2 * self.ml + 4 and h > self.mt + self.mb + 4:
            self._img = imagem_cartao(w, h, self.cor, self.raio, self.cget("bg"), self.borda, caixa)
            self.create_image(0, 0, image=self._img, anchor="nw", tags="fundo")
        else:
            rrect(self, caixa[0] + 1, caixa[1] + 1, caixa[2] - 2, caixa[3] - 2, self.raio, fill=self.cor,
                  outline=self.borda or self.cor, tags="fundo")
        self.tag_lower("fundo")
        largura = max(1, w - 2 * self.pad - 2 * self.ml)
        if self.ajustar:
            self.itemconfigure(self.win, width=largura)
        else:
            self.itemconfigure(self.win, width=largura, height=max(1, h - 2 * self.pad - self.mt - self.mb))


class EditorCelulas:
    """Edição direto na tabela.
    - Colunas de lista (categoria, sinal): um clique abre um menu com as opções.
    - Colunas de texto: duplo clique (ou Enter/F2) abre o campo; Enter ou Tab confirma, Esc cancela.
    A rolagem do mouse continua funcionando normalmente."""

    def __init__(self, tv, colunas, ao_salvar, fonte, novo=None):
        # colunas: {indice: ("entry"|"menu", opcoes|função que devolve opcoes|None)}
        # novo: {indice: função(iid, ci)} acrescenta "+ Nova categoria..." no menu daquela coluna
        self.tv, self.colunas, self.ao_salvar, self.fonte, self.novo = tv, colunas, ao_salvar, fonte, novo or {}
        self.w, self.pend, self.menu = None, None, None
        tv.bind("<Double-1>", self._duplo, add="+")
        tv.bind("<ButtonRelease-1>", self._clique, add="+")
        tv.bind("<Return>", lambda e: self.abrir_linha(), add="+")
        tv.bind("<F2>", lambda e: self.abrir_linha(), add="+")
        for ev in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            tv.bind(ev, lambda e: self.confirmar(), add="+")  # sem "break": a rolagem segue normal
        tv.bind("<Configure>", lambda e: self.confirmar(), add="+")

    def _celula(self, e):
        if self.tv.identify_region(e.x, e.y) != "cell":
            return None, None
        iid, col = self.tv.identify_row(e.y), self.tv.identify_column(e.x)
        return (iid, int(col[1:]) - 1) if iid and col else (None, None)

    def _clique(self, e):
        iid, ci = self._celula(e)
        if iid is not None and self.colunas.get(ci, ("",))[0] == "menu":
            self.abrir(iid, ci, x_root=e.x_root, y_root=e.y_root)

    def _duplo(self, e):
        iid, ci = self._celula(e)
        if iid is not None and self.colunas.get(ci, ("",))[0] == "entry":
            self.abrir(iid, ci)
            return "break"

    def abrir_linha(self):
        sel = self.tv.selection()
        if sel:
            self.abrir(sel[0], min(self.colunas))
        return "break"

    def abrir(self, iid, ci, x_root=None, y_root=None):
        self.confirmar()
        if ci not in self.colunas:
            ci = min(self.colunas)
        self.tv.see(iid)
        self.tv.update_idletasks()
        caixa = self.tv.bbox(iid, f"#{ci + 1}")
        if not caixa:
            return
        x, y, w, h = caixa
        tipo, opcoes = self.colunas[ci]
        atual = self.tv.set(iid, self.tv["columns"][ci])
        if tipo == "menu":
            self.menu_opcoes(iid, ci, opcoes, atual).tk_popup(
                x_root if x_root is not None else self.tv.winfo_rootx() + x,
                y_root if y_root is not None else self.tv.winfo_rooty() + y + h)
            return
        var = tk.StringVar(value=atual)
        wid = tk.Entry(self.tv, textvariable=var, font=self.fonte, bd=0, relief="flat", bg=SELEC, fg=PRETO,
                       insertbackground=PRETO, highlightthickness=0)
        wid.select_range(0, "end")
        wid.bind("<Return>", lambda e: self._ok(iid, ci, var.get(), proxima=False))
        wid.bind("<Tab>", lambda e: self._ok(iid, ci, var.get(), proxima=True))
        wid.bind("<Escape>", lambda e: self.cancelar())
        wid.bind("<FocusOut>", lambda e: self.confirmar())
        wid.place(x=x, y=y, width=w, height=h)
        wid.focus_set()
        wid.icursor("end")
        self.w, self.pend = wid, (iid, ci, var)

    def menu_opcoes(self, iid, ci, opcoes, atual):
        if self.menu is not None:
            self.menu.destroy()
        m = tk.Menu(self.tv, tearoff=0, font=self.fonte, bg=BRANCO, fg=PRETO, activebackground=SELEC,
                    activeforeground=PRETO, bd=0, relief="flat", activeborderwidth=0)
        var = tk.StringVar(value=atual)
        for op in (opcoes() if callable(opcoes) else opcoes):
            m.add_radiobutton(label=op, value=op, variable=var, selectcolor=DOURADO,
                              command=lambda op=op: self.ao_salvar(iid, ci, op) if op != atual else None)
        if ci in self.novo:
            m.add_separator()
            fn, rot = self.novo[ci] if isinstance(self.novo[ci], tuple) else (self.novo[ci], NOVA_CAT)
            m.add_command(label=rot, command=lambda: fn(iid, ci))
        m._var = var  # mantém a variável viva enquanto o menu existir
        self.menu = m
        return m

    def confirmar(self):
        """Salva o campo de texto aberto (se houver) e fecha."""
        if self.w is None:
            return
        iid, ci, var = self.pend
        valor = var.get()
        self.cancelar()
        if self.tv.exists(iid) and valor != self.tv.set(iid, self.tv["columns"][ci]):
            self.ao_salvar(iid, ci, valor)

    def cancelar(self):
        if self.w is not None:
            w, self.w, self.pend = self.w, None, None
            w.destroy()
        return "break"

    fechar = cancelar

    def _ok(self, iid, ci, valor, proxima):
        self.cancelar()
        novo_iid = self.ao_salvar(iid, ci, valor)
        alvo = novo_iid if novo_iid is not None else iid
        if not self.tv.exists(alvo):
            return "break"
        self.tv.selection_set(alvo)
        self.tv.focus(alvo)
        prox = [c for c in sorted(self.colunas) if c > ci and self.colunas[c][0] == "entry"]
        if proxima and prox:
            self.tv.after(10, lambda: self.abrir(alvo, prox[0]))
        else:
            self.tv.focus_set()
        return "break"


class PlanilhaGrade(tk.Frame):
    """Tabela que funciona como planilha: cada célula já é um campo para digitar.
    - Enter desce para a linha de baixo, Tab vai para a próxima célula, setas sobem/descem.
    - Sempre sobram linhas em branco no fim; apagar o conteúdo de uma linha tira ela da lista.
    colunas: [(titulo, tipo, largura)] com tipo "texto", "valor" ou "tipo" (lista de opções, ex.: Cheque/Outro).
    opcoes: as opções da coluna "tipo"; padrao: a que uma linha nova recebe."""

    LINHA = "#E6E0D6"

    def __init__(self, pai, app, colunas, ao_mudar, sobra=6, opcoes=("Cheque", "Outro"), padrao="Outro"):
        self.opcoes, self.padrao = tuple(opcoes), padrao
        super().__init__(pai, bg=BRANCO)
        self.app, self.colunas, self.ao_mudar, self.sobra = app, colunas, ao_mudar, sobra
        cab = tk.Frame(self, bg=PRETO)
        cab.pack(fill="x")
        for c, (tit, tipo, larg) in enumerate(colunas):
            cab.columnconfigure(c, weight=larg, uniform="c")
            tk.Label(cab, text=tit, bg=PRETO, fg=BRANCO, font=app.f_semi, anchor="e" if tipo == "valor" else "w",
                     padx=6, pady=4).grid(row=0, column=c, sticky="ew")
        corpo = tk.Frame(self, bg=BRANCO)
        corpo.pack(fill="both", expand=True)
        self.cv = tk.Canvas(corpo, bg=BRANCO, highlightthickness=0, bd=0)
        self.sb = ttk.Scrollbar(corpo, orient="vertical", command=self.cv.yview, style="Fina.Vertical.TScrollbar")
        self.cv.pack(side="left", fill="both", expand=True)
        self.dentro = tk.Frame(self.cv, bg=self.LINHA)
        self.jan = self.cv.create_window(0, 0, window=self.dentro, anchor="nw")
        for c, (_, _, larg) in enumerate(colunas):
            self.dentro.columnconfigure(c, weight=larg, uniform="c")
        self.cv.bind("<Configure>", self._ajustar)
        self.dentro.bind("<Configure>", lambda e: self._rolagem())
        for w in (self.cv, self.dentro):
            w.bind("<MouseWheel>", self._roda)
            w.bind("<Button-4>", lambda e: self.cv.yview_scroll(-2, "units"))
            w.bind("<Button-5>", lambda e: self.cv.yview_scroll(2, "units"))
        self.cels = []      # [[(widget, var), ...], ...]
        self._carregando = False

    def _ajustar(self, e):
        """A grade ocupa a altura toda do quadro: acrescenta linhas em branco até o fim."""
        self.cv.itemconfigure(self.jan, width=e.width)
        self._preencher(e.height)

    def _preencher(self, altura=None):
        altura = altura or self.cv.winfo_height()
        self.update_idletasks()
        while self.dentro.winfo_reqheight() < altura:
            antes = self.dentro.winfo_reqheight()
            self._nova_linha()
            self.dentro.update_idletasks()
            if self.dentro.winfo_reqheight() <= antes:
                break

    def _rolagem(self):
        """Barra de rolagem só quando as linhas preenchidas passam da altura do quadro."""
        self.cv.configure(scrollregion=self.cv.bbox("all"))
        if not self.cels:
            return
        alt_linha = self.dentro.winfo_reqheight() / len(self.cels)
        usadas = 1 + max([i for i, l in enumerate(self.cels) if any(v.get().strip() for _, v in l)], default=-1)
        if (usadas + 1) * alt_linha <= self.cv.winfo_height():
            self.sb.pack_forget()
        elif not self.sb.winfo_ismapped():
            self.sb.pack(side="right", fill="y")

    def _roda(self, e):
        if self.sb.winfo_ismapped():
            self.cv.yview_scroll(int(-e.delta / 120) * 2, "units")

    def _nova_linha(self):
        r = len(self.cels)
        fundo = BRANCO if r % 2 == 0 else ZEBRA
        linha = []
        for c, (_, tipo, _) in enumerate(self.colunas):
            v = tk.StringVar()
            if tipo == "tipo":
                w = tk.Label(self.dentro, textvariable=v, bg=fundo, fg=PRETO, font=self.app.f_txt, anchor="w", padx=6, cursor="hand2")
                w.bind("<Button-1>", lambda e, r=r: self._menu_tipo(r, e))
            else:
                w = tk.Entry(self.dentro, textvariable=v, font=self.app.f_txt, bd=0, relief="flat", bg=fundo, fg=PRETO,
                             highlightthickness=1, highlightbackground=fundo, highlightcolor=DOURADO, insertbackground=PRETO,
                             justify="right" if tipo == "valor" else "left")
                w.bind("<Return>", lambda e, r=r, c=c: self._ir(r + 1, c))
                w.bind("<Down>", lambda e, r=r, c=c: self._ir(r + 1, c))
                w.bind("<Up>", lambda e, r=r, c=c: self._ir(r - 1, c))
                w.bind("<FocusOut>", lambda e, r=r, c=c: self._saiu(r, c))
                w.bind("<FocusIn>", lambda e, r=r, c=c: self._entrou(r, c))
            w.grid(row=r, column=c, sticky="nsew", padx=(0 if c == 0 else 1, 0), pady=(0, 1), ipady=1)
            for ev, f in (("<MouseWheel>", self._roda), ("<Button-4>", lambda e: self.cv.yview_scroll(-2, "units")),
                          ("<Button-5>", lambda e: self.cv.yview_scroll(2, "units"))):
                w.bind(ev, f, add="+")
            linha.append((w, v))
        self.cels.append(linha)

    def _ir(self, r, c):
        if r < 0:
            return "break"
        while r >= len(self.cels):
            self._nova_linha()
        w = self.cels[r][c][0]
        w.focus_set()
        w.icursor("end")
        self.update_idletasks()
        y = w.winfo_y() / max(1, self.dentro.winfo_height())
        a, b = self.cv.yview()
        if not (a <= y <= b - 0.05):
            self.cv.yview_moveto(max(0, y - 0.3))
        return "break"

    def _entrou(self, r, c):
        if self.colunas[c][1] == "valor":       # para editar, mostra o número sem "R$"
            v = self.cels[r][c][1]
            v.set(v.get().replace("R$", "").strip())
            self.cels[r][c][0].select_range(0, "end")

    def _saiu(self, r, c):
        if self._carregando:
            return
        if self.colunas[c][1] == "valor":
            v = self.cels[r][c][1]
            try:
                n_ = self.app._valor(v.get().replace("R$", ""))
                v.set(n.brl(n_, False) if v.get().strip() else "")
            except ValueError:
                messagebox.showwarning("Valor", "Valor inválido. Use o formato 1.044,42.", parent=self)
                v.set("")
        tp = [i for i, (_, t, _) in enumerate(self.colunas) if t == "tipo"]
        if tp:   # linha nova com descrição ganha o tipo "Outro"
            linha = self.cels[r]
            tem = any(linha[i][1].get().strip() for i in range(len(linha)) if i not in tp)
            if tem and not linha[tp[0]][1].get():
                linha[tp[0]][1].set(self.padrao)
        self._mudou()

    def _col_tipo(self):
        return [i for i, (_, t, _) in enumerate(self.colunas) if t == "tipo"][0]

    def _menu_tipo(self, r, e):
        """Clique na célula da lista: abre as opções da coluna (vale também para linha nova)."""
        m = tk.Menu(self, tearoff=0, font=self.app.f_txt, bg=BRANCO, fg=PRETO, activebackground=SELEC,
                    activeforeground=PRETO, bd=0)
        for t in self.opcoes:
            m.add_command(label=t, command=lambda t=t: self._definir_tipo(r, t))
        m.tk_popup(e.x_root, e.y_root)
        return "break"

    def _definir_tipo(self, r, t):
        self.cels[r][self._col_tipo()][1].set(t)
        if any(x[1].get().strip() for i, x in enumerate(self.cels[r]) if i != self._col_tipo()):
            self._mudou()
        else:      # linha ainda vazia: já deixa o cursor na descrição
            nxt = next(i for i, (_, tp, _) in enumerate(self.colunas) if tp == "texto")
            self.cels[r][nxt][0].focus_set()

    def _alternar_tipo(self, r):
        v = self.cels[r][self._col_tipo()][1]
        i = self.opcoes.index(v.get()) if v.get() in self.opcoes else -1
        self._definir_tipo(r, self.opcoes[(i + 1) % len(self.opcoes)])

    def linhas(self):
        out = []
        for linha in self.cels:
            vals = [v.get().strip() for _, v in linha]
            if not any(vals[i] for i, (_, t, _) in enumerate(self.colunas) if t != "tipo"):
                continue
            out.append(vals)
        return out

    def _mudou(self):
        self.ao_mudar(self.linhas())
        self.after_idle(self._rolagem)
        usadas = max([i for i, l in enumerate(self.cels) if any(v.get().strip() for _, v in l)], default=-1)
        while len(self.cels) < usadas + 1 + self.sobra:
            self._nova_linha()

    def carregar(self, linhas):
        """linhas: lista de listas de textos, na ordem das colunas."""
        self._carregando = True
        foco = self.focus_get()
        if foco is not None and str(foco).startswith(str(self)):
            self.focus_set()
        while len(self.cels) < len(linhas) + self.sobra:
            self._nova_linha()
        for r, linha in enumerate(self.cels):
            for c, (_, v) in enumerate(linha):
                v.set(linhas[r][c] if r < len(linhas) else "")
        self._carregando = False
        self._preencher()
        self.cv.yview_moveto(0)
        self.after_idle(self._rolagem)


class RelatorioFuncionario(tk.Toplevel):
    """Relatório de gastos com um funcionário: mês aberto (banco + cartão) e histórico dos meses salvos."""

    def __init__(self, app, nome):
        super().__init__(app)
        self.app = app
        self.title(f"Relatório – {nome}")
        self.configure(bg=FUNDO)
        self.transient(app)
        L, A = 980, 640
        x = app.winfo_rootx() + max(0, (app.winfo_width() - L) // 2)
        y = app.winfo_rooty() + max(0, (app.winfo_height() - A) // 2)
        self.geometry(f"{L}x{A}+{x}+{y}")
        dados = app.gastos_funcionario(nome)
        mes = dados["mes"]
        total = sum(t["valor"] for t in mes)
        banco_ = sum(t["valor"] for t in mes if t.get("origem") != "cartão")
        cartao = sum(t["valor"] for t in mes if t.get("origem") == "cartão")
        tot_pes = app.d["g"]["pes"]["tot"] if app.extratos else 0
        hist = dados["hist"]
        media = sum(v for _, _, v in hist) / len(hist) if hist else 0
        _, nome_mes = n.mes_dos_extratos(app.extratos) if app.extratos else (None, "")

        f = tk.Frame(self, bg=FUNDO, padx=18, pady=14)
        f.pack(fill="both", expand=True)
        # cabeçalho
        cab = Cartao(f, cor=PRETO, raio=20, pad=14, ajustar=True)
        cab.pack(fill="x")
        h = cab.inner
        esq = tk.Frame(h, bg=PRETO)
        esq.pack(side="left", padx=(8, 0))
        tk.Label(esq, text=f"Funcionários · {nome_mes or 'sem mês aberto'}", bg=PRETO, fg=DOURADO, font=app.f_med).pack(anchor="w")
        tk.Label(esq, text=nome, bg=PRETO, fg=BRANCO, font=(app.fam, 24, "bold")).pack(anchor="w")
        dir_ = tk.Frame(h, bg=PRETO)
        dir_.pack(side="right", padx=(0, 8))
        tk.Label(dir_, text="Total no mês", bg=PRETO, fg="#9C918A", font=app.f_pq).pack(anchor="e")
        tk.Label(dir_, text=f"R$ {n.brl(abs(total), False)}", bg=PRETO, fg=DOURADO, font=(app.fam, 24, "bold")).pack(anchor="e")

        # indicadores
        kp = tk.Frame(f, bg=FUNDO)
        kp.pack(fill="x", pady=(12, 0))
        part = f"{abs(total) / abs(tot_pes) * 100:.1f}%".replace(".", ",") if tot_pes else "–"
        for i, (rot, val) in enumerate((("Pago pelo banco", f"R$ {n.brl(abs(banco_), False)}"),
                                        ("Gastos no cartão", f"R$ {n.brl(abs(cartao), False)}"),
                                        ("Parte do total de funcionários", part),
                                        (f"Média mensal ({len(hist)} {'mês' if len(hist) == 1 else 'meses'})",
                                         f"R$ {n.brl(abs(media), False)}"))):
            kp.columnconfigure(i, weight=1, uniform="k")
            c = Cartao(kp, cor=BRANCO, raio=16, pad=12, ajustar=True)
            c.grid(row=0, column=i, sticky="ew", padx=(0 if i == 0 else 10, 0))
            tk.Label(c.inner, text=rot, bg=BRANCO, fg=MUDO, font=app.f_pq).pack(anchor="w")
            tk.Label(c.inner, text=val, bg=BRANCO, fg=PRETO, font=(app.fam, 15, "bold")).pack(anchor="w")

        # corpo: lançamentos do mês + histórico
        corpo = tk.Frame(f, bg=FUNDO)
        corpo.pack(fill="both", expand=True, pady=(12, 0))
        corpo.columnconfigure(0, weight=11, uniform="c")
        corpo.columnconfigure(1, weight=9, uniform="c")
        corpo.rowconfigure(0, weight=1)
        c1 = Cartao(corpo, cor=BRANCO, raio=16, pad=14)
        c1.grid(row=0, column=0, sticky="nsew")
        tk.Label(c1.inner, text="Lançamentos do mês", bg=BRANCO, fg=DOURADO, font=app.f_semi).pack(anchor="w", pady=(0, 6))
        fr, tv = app._tree(c1.inner, ("Data", "Descrição", "Origem", "Valor"), (60, 250, 70, 100), num=("Valor",))
        fr.pack(fill="both", expand=True)
        for i, t in enumerate(sorted(mes, key=lambda t: n._data_ord(t["data"]))):
            desc = re.sub(r"^Cartão – ", "", t["desc"])
            tv.insert("", "end", values=(t["data"][:5], desc, "Cartão" if t.get("origem") == "cartão" else "Banco",
                                         n.brl(t["valor"])), tags=("par",) if i % 2 else ())
        if not mes:
            tv.insert("", "end", values=("", "Nenhum lançamento no mês aberto", "", ""))
        else:
            tv.insert("", "end", values=("", "Total", "", n.brl(total)), tags=("tot",))
        c2 = Cartao(corpo, cor=BRANCO, raio=16, pad=14)
        c2.grid(row=0, column=1, sticky="nsew", padx=(12, 0))
        tk.Label(c2.inner, text="Histórico mensal", bg=BRANCO, fg=DOURADO, font=app.f_semi).pack(anchor="w")
        tk.Label(c2.inner, text="Meses salvos no app + o mês aberto", bg=BRANCO, fg=MUDO, font=app.f_pq).pack(anchor="w")
        self.cv = tk.Canvas(c2.inner, bg=BRANCO, highlightthickness=0)
        self.cv.pack(fill="both", expand=True, pady=(6, 0))
        self.hist, self.atual = hist, dados["atual"]
        self.cv.bind("<Configure>", lambda e: self._grafico())
        rod = tk.Frame(f, bg=FUNDO)
        rod.pack(fill="x", pady=(10, 0))
        Botao(rod, "Fechar", self.destroy, "preto", app.f_semi).pack(side="right")
        self.bind("<Escape>", lambda e: self.destroy())

    def _grafico(self):
        cv, app = self.cv, self.app
        cv.delete("all")
        W, H = cv.winfo_width(), cv.winfo_height()
        if not self.hist:
            cv.create_text(W / 2, H / 2, text="Sem meses salvos ainda", fill=MUDO, font=app.f_txt)
            return
        vals = [abs(v) for _, _, v in self.hist]
        mx = max(vals) or 1
        base, topo = H - 26, 22
        k = len(vals)
        passo = W / k
        larg = min(42, passo * 0.6)
        cv.create_line(0, base, W, base, fill="#E6E0D6")
        for i, ((ch, rot, _), v) in enumerate(zip(self.hist, vals)):
            cx = passo * (i + 0.5)
            alt = (base - topo) * v / mx
            cor = PRETO if ch == self.atual else DOURADO
            y0 = base - alt
            cv.create_rectangle(cx - larg / 2, y0, cx + larg / 2, base, fill=cor, outline="")
            cv.create_oval(cx - larg / 2, y0 - 3, cx + larg / 2, y0 + 3, fill=cor, outline="")
            txt = f"{v / 1000:.1f} mil".replace(".", ",") if v >= 1000 else n.brl(v, False)
            cv.create_text(cx, y0 - 10, text=txt, fill=PRETO, font=app.f_pq)
            cv.create_text(cx, base + 13, text=rot, fill=MUDO, font=app.f_pq)


class NovoRelatorioPag(tk.Toplevel):
    """Novo relatório da aba Pagamentos: data e, se quiser, espelhar clientes/pagamentos de um relatório já feito."""

    def __init__(self, app):
        super().__init__(app)
        self.app, self.resultado = app, None
        self.title("Novo relatório")
        self.configure(bg=BRANCO, padx=24, pady=20)
        self.resizable(False, False)
        self.transient(app)
        tk.Label(self, text="Novo relatório", bg=BRANCO, fg=PRETO, font=app.f_h2).pack(anchor="w")
        lin = tk.Frame(self, bg=BRANCO)
        lin.pack(anchor="w", pady=(12, 4))
        tk.Label(lin, text="Data do pagamento", bg=BRANCO, fg=MUDO, font=app.f_pq).pack(side="left")
        import datetime
        self.v_data = tk.StringVar(value=datetime.date.today().strftime("%d/%m/%Y"))
        e = tk.Entry(lin, textvariable=self.v_data, width=11, font=app.f_semi, bd=0, bg=CAMPO, highlightthickness=0,
                     insertbackground=PRETO, justify="center")
        e.pack(side="left", padx=10, ipady=6)
        app.mascara_data(e, self.v_data)
        tk.Label(self, text="Espelhar de um relatório já feito (opcional)", bg=BRANCO, fg=DOURADO, font=app.f_semi).pack(anchor="w", pady=(12, 4))
        fr, self.tv = app._tree(self, ("Data", "Clientes", "Total Guias", "Total Pagamentos"), (100, 80, 130, 140),
                                num=("Clientes", "Total Guias", "Total Pagamentos"))
        self.tv.configure(height=7)
        fr.pack(fill="x")
        self.tv.insert("", "end", iid="__branco__", values=("Em branco", "", "", ""))
        for i, k in enumerate(sorted(app.pagamentos(), reverse=True)):
            q, g, p = app._resumo_folha(app.pagamentos()[k])
            self.tv.insert("", "end", iid=k, values=(app._pg_data(k), q, n.brl(g, False), n.brl(p, False)),
                           tags=("par",) if i % 2 == 0 else ())
        self.tv.selection_set(sorted(app.pagamentos(), reverse=True)[0] if app.pagamentos() else "__branco__")
        op = tk.Frame(self, bg=BRANCO)
        op.pack(anchor="w", pady=(10, 0))
        tk.Label(op, text="Copiar:", bg=BRANCO, fg=MUDO, font=app.f_pq).pack(side="left", padx=(0, 8))
        self.v_cli, self.v_val, self.v_pag = tk.BooleanVar(value=True), tk.BooleanVar(value=False), tk.BooleanVar(value=False)
        for txt, v in (("Clientes", self.v_cli), ("Valores das guias", self.v_val), ("Pagamentos (notas, cheques e outros)", self.v_pag)):
            tk.Checkbutton(op, text=txt, variable=v, bg=BRANCO, fg=PRETO, activebackground=BRANCO, selectcolor=BRANCO,
                           font=app.f_txt, bd=0, highlightthickness=0).pack(side="left", padx=(0, 12))
        fb = tk.Frame(self, bg=BRANCO)
        fb.pack(fill="x", pady=(16, 0))
        Botao(fb, "Criar relatório", self._ok, "primario", app.f_semi).pack(side="right")
        Botao(fb, "Cancelar", self.destroy, "texto", app.f_med).pack(side="right", padx=8)
        self.bind("<Escape>", lambda ev: self.destroy())
        self.bind("<Return>", lambda ev: self._ok())
        self.grab_set()
        e.focus_set()
        self.wait_window()

    def _ok(self):
        data = self.v_data.get()
        if not re.fullmatch(r"\d{2}/\d{2}/\d{4}", data):
            messagebox.showwarning("Novo relatório", "Data inválida.", parent=self)
            return
        sel = self.tv.selection()
        origem = sel[0] if sel and sel[0] != "__branco__" else None
        self.resultado = {"data": data, "origem": origem, "clientes": self.v_cli.get() or self.v_val.get(),
                          "valores": self.v_val.get(), "pagamentos": self.v_pag.get()}
        self.destroy()


class AbrirRelatoriosPag(tk.Toplevel):
    """Lista dos relatórios da aba Pagamentos, pela data: abrir ou excluir."""

    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.title("Relatórios de pagamentos")
        self.configure(bg=BRANCO, padx=24, pady=20)
        self.transient(app)
        self.geometry(f"700x500+{app.winfo_rootx() + 160}+{app.winfo_rooty() + 100}")
        tk.Label(self, text="Relatórios de pagamentos", bg=BRANCO, fg=PRETO, font=app.f_h2).pack(anchor="w")
        tk.Label(self, text="Duplo clique para abrir.", bg=BRANCO, fg=MUDO, font=app.f_pq).pack(anchor="w", pady=(0, 8))
        fr, self.tv = app._tree(self, ("Data", "Clientes", "Total Guias", "Total Pagamentos", "Diferença"), (150, 70, 130, 140, 120),
                                num=("Clientes", "Total Guias", "Total Pagamentos", "Diferença"))
        fr.pack(fill="both", expand=True)
        self.tv.bind("<Double-1>", lambda e: self.abrir())
        fb = tk.Frame(self, bg=BRANCO)
        fb.pack(fill="x", pady=(12, 0))
        Botao(fb, "Abrir", self.abrir, "primario", app.f_semi).pack(side="right")
        Botao(fb, "Excluir", self.excluir, "texto", app.f_med).pack(side="left")
        self.bind("<Return>", lambda e: self.abrir())
        self.bind("<Escape>", lambda e: self.destroy())
        self.desenhar()
        self.grab_set()

    def desenhar(self):
        self.tv.delete(*self.tv.get_children())
        aberto = self.app._pg_chave(self.app.v_pg_data.get()) if self.app.v_pg_data.get() else None
        for i, k in enumerate(sorted(self.app.pagamentos(), reverse=True)):
            q, g, p = self.app._resumo_folha(self.app.pagamentos()[k])
            rot = self.app._pg_data(k) + ("  (aberto)" if k == aberto else "")
            self.tv.insert("", "end", iid=k, values=(rot, q, n.brl(g, False), n.brl(p, False), ("- " if g - p < -0.004 else "") + n.brl(abs(g - p), False)),
                           tags=("par",) if i % 2 else ())
        if aberto in self.app.pagamentos():
            self.tv.selection_set(aberto)
            self.tv.see(aberto)

    def abrir(self):
        sel = self.tv.selection()
        if sel:
            self.app.abrir_relatorio_pag(self.app._pg_data(sel[0]))
            self.destroy()

    def excluir(self):
        sel = self.tv.selection()
        if not sel:
            return
        data = self.app._pg_data(sel[0])
        if messagebox.askyesno("Excluir", f"Excluir o relatório de {data}? (Fica guardado no histórico e nos backups.)", parent=self):
            self.app.pagamentos().pop(sel[0], None)
            if self.app.v_pg_data.get() == data:
                self.app.v_pg_data.set("")
            self.app.salvar()
            self.app.desenhar_pag()
            self.desenhar()


class Dialogo(tk.Toplevel):
    """Formulário simples: campos = [(rotulo, chave, tipo, valor, opcoes)]."""

    def __init__(self, app, titulo, campos, botoes=("Salvar",)):
        super().__init__(app)
        self.title(titulo)
        self.configure(bg=BRANCO, padx=24, pady=20)
        self.resizable(False, False)
        self.transient(app)
        self.resultado, self.botao, self.vars = None, None, {}
        tk.Label(self, text=titulo, bg=BRANCO, fg=PRETO, font=app.f_h2).grid(row=0, column=0, columnspan=2, sticky="w", pady=(0, 12))
        for i, (rot, chave, tipo, valor, opcoes) in enumerate(campos, start=1):
            tk.Label(self, text=rot, bg=BRANCO, fg=MUDO, font=app.f_pq).grid(row=i, column=0, sticky="nw", pady=7, padx=(0, 14))
            v = tk.StringVar(value=valor)
            if tipo == "combo":
                w = ttk.Combobox(self, textvariable=v, values=opcoes, state="readonly", width=44, font=app.f_txt)
            elif tipo == "texto":
                w = tk.Label(self, textvariable=v, bg=BRANCO, fg=PRETO, font=app.f_txt, wraplength=440, justify="left")
            elif tipo == "senha":
                w = tk.Entry(self, textvariable=v, width=46, font=app.f_txt, bd=0, relief="flat", bg=CAMPO, show="•",
                             highlightthickness=0, insertbackground=PRETO)
            else:
                w = tk.Entry(self, textvariable=v, width=46, font=app.f_txt, bd=0, relief="flat", bg=CAMPO,
                             highlightthickness=0, insertbackground=PRETO)
            w.grid(row=i, column=1, sticky="we", pady=7, ipady=6 if tipo in ("entry", "senha") else 0)
            self.vars[chave] = v
        fb = tk.Frame(self, bg=BRANCO)
        fb.grid(row=len(campos) + 1, column=0, columnspan=2, sticky="e", pady=(16, 0))
        Botao(fb, "Cancelar", self.destroy, "texto", app.f_med).pack(side="right", padx=(8, 0))
        for i, b in enumerate(reversed(botoes)):
            Botao(fb, b, lambda b=b: self._ok(b), "primario" if i == 0 else "suave", app.f_med).pack(side="right", padx=(8, 0))
        self.bind("<Escape>", lambda e: self.destroy())
        self.bind("<Return>", lambda e: self._ok(botoes[-1]))
        self.grab_set()
        self.wait_window()

    def _ok(self, botao):
        self.resultado = {k: v.get() for k, v in self.vars.items()}
        self.botao = botao
        self.destroy()


class DialogoConfronto(tk.Toplevel):
    """Explica um pagamento: divide o valor em partes (descrição, categoria, valor). Só salva se fechar o total."""

    def __init__(self, app, t, partes):
        super().__init__(app)
        self.app, self.t, self.partes = app, t, None
        self.title("Confrontamento de honorários")
        self.configure(bg=BRANCO, padx=24, pady=20)
        self.resizable(False, False)
        self.transient(app)
        tk.Label(self, text=f"{t['_cliente']}  ·  {t['data']}", bg=BRANCO, fg=MUDO, font=app.f_med).pack(anchor="w")
        tk.Label(self, text=f"R$ {n.brl(t['valor'])}", bg=BRANCO, fg=PRETO, font=(app.fam, 22, "bold")).pack(anchor="w")
        tk.Label(self, text="Explique o valor: quanto é honorário e quanto é outra coisa (reembolso de guias, certificado, etc.).",
                 bg=BRANCO, fg=MUDO, font=app.f_pq).pack(anchor="w", pady=(2, 10))
        cab = tk.Frame(self, bg=BRANCO)
        cab.pack(fill="x")
        for txt, w in (("Descrição", 26), ("Categoria", 28), ("Valor", 12)):
            tk.Label(cab, text=txt, bg=BRANCO, fg=MUDO, font=app.f_pq, width=w, anchor="w").pack(side="left", padx=(0, 6))
        self.box = tk.Frame(self, bg=BRANCO)
        self.box.pack(fill="x")
        self.linhas = []
        self.cats = app.cat_nomes()
        mapa = n.mapa_categorias(app.cfg["categorias"])
        if partes:
            for p in partes:
                self._linha(p.get("d", ""), (mapa.get(p["c"]) or mapa["rec"])["nome"], n.brl(float(p["v"]), False))
        else:
            self._linha("Honorários", mapa["rec"]["nome"], "")
            self._linha("Reembolso de guias", app.cat_nome("c_reembolso_guias") or mapa["rep"]["nome"], "")
        Botao(self, "+ Adicionar linha", lambda: self._linha("", mapa["rec"]["nome"], ""), "texto", app.f_med, padx=8, pady=4).pack(anchor="w", pady=(4, 0))
        self.lbl = tk.Label(self, text="", bg=BRANCO, font=app.f_semi)
        self.lbl.pack(anchor="e", pady=(8, 0))
        fb = tk.Frame(self, bg=BRANCO)
        fb.pack(anchor="e", pady=(12, 0))
        Botao(fb, "Cancelar", self.destroy, "texto", app.f_med).pack(side="right", padx=(8, 0))
        Botao(fb, "Salvar confrontamento", self._ok, "preto", app.f_semi).pack(side="right")
        self._conta()
        self.bind("<Escape>", lambda e: self.destroy())
        self.grab_set()
        self.wait_window()

    def _linha(self, d, cat, v):
        app = self.app
        f = tk.Frame(self.box, bg=BRANCO)
        f.pack(fill="x", pady=2)
        vd, vc, vv = tk.StringVar(value=d), tk.StringVar(value=cat), tk.StringVar(value=v)
        tk.Entry(f, textvariable=vd, width=26, font=app.f_txt, bd=0, bg=CAMPO, highlightthickness=0).pack(side="left", padx=(0, 6), ipady=5)
        ttk.Combobox(f, textvariable=vc, values=self.cats, state="readonly", width=26, font=app.f_txt).pack(side="left", padx=(0, 6))
        e = tk.Entry(f, textvariable=vv, width=12, font=app.f_txt, bd=0, bg=CAMPO, highlightthickness=0, justify="right",
                     validate="key", validatecommand=(self.register(app._so_numeros), "%P"))
        e.pack(side="left", padx=(0, 6), ipady=5)
        x = tk.Label(f, text="×", bg=BRANCO, fg=MUDO, font=app.f_h2, cursor="hand2")
        x.pack(side="left")
        item = (f, vd, vc, vv)
        x.bind("<Button-1>", lambda ev: self._remover(item))
        vv.trace_add("write", lambda *a: self._conta())
        self.linhas.append(item)

    def _remover(self, item):
        if len(self.linhas) > 1:
            item[0].destroy()
            self.linhas.remove(item)
            self._conta()

    def _soma(self):
        tot = 0.0
        for _, _, _, vv in self.linhas:
            try:
                tot += self.app._valor(vv.get())
            except ValueError:
                pass
        return round(tot, 2)

    def _conta(self):
        falta = round(self.t["valor"] - self._soma(), 2)
        if abs(falta) < 0.005:
            self.lbl.configure(text=f"Explicado R$ {n.brl(self._soma(), False)}  ·  confere", fg="#2E7D32")
        else:
            self.lbl.configure(text=f"Explicado R$ {n.brl(self._soma(), False)}  ·  {'falta' if falta > 0 else 'passou'} "
                                    f"R$ {n.brl(abs(falta), False)}", fg="#B3261E")

    def _ok(self):
        falta = round(self.t["valor"] - self._soma(), 2)
        if abs(falta) >= 0.005:
            messagebox.showwarning("Confrontamento", "A soma das partes precisa ser igual ao valor recebido.", parent=self)
            return
        partes = []
        for _, vd, vc, vv in self.linhas:
            v = self.app._valor(vv.get()) if vv.get().strip() else 0
            if v:
                partes.append({"d": vd.get().strip(), "c": self.app.cat_id(vc.get()) or "rec", "v": v})
        self.partes = partes
        self.destroy()


# ---------------------------------------------------------------- app
class App(tk.Tk):
    # A aba de pagamentos existe em dois modos (Pag. Lotérica e Pag. Banco), cada um com os seus dados e widgets.
    _PG_ATRIBUTOS = ("v_pg_data", "v_pg_campo", "e_pg_data", "lbl_pg_vazio", "lbl_pg_res", "lbl_pg_tot", "grade_pg",
                     "pg_qtd", "pg_val", "lbl_pg_chq", "_pg_carregando")
    PG_MODOS = {"lot": {"chave": "pagamentos", "ref": "pag", "nome": "lotérica"},
                "bco": {"chave": "pagamentos_banco", "ref": "pagb", "nome": "banco"}}

    for _nome in _PG_ATRIBUTOS:
        locals()[_nome] = property(
            lambda self, n=_nome: self.__dict__.setdefault("_pgw", {}).setdefault(self.__dict__.get("_pg_modo", "lot"), {})[n],
            lambda self, v, n=_nome: self.__dict__.setdefault("_pgw", {}).setdefault(self.__dict__.get("_pg_modo", "lot"), {}).__setitem__(n, v))
    del _nome

    def _em_modo(self, modo, fn, *a, **k):
        """Roda uma ação da aba de pagamentos no modo dela (lotérica ou banco)."""
        self._pg_modo = modo
        return fn(*a, **k)

    def __init__(self):
        super().__init__()
        try:
            atu.aplicar_pendentes()       # arquivos que estavam em uso na última atualização
        except Exception:
            pass
        carregar_fontes()
        self.title("DRE do Escritório – Ricardo Scharff Assessoria Contábil")
        self.geometry("1340x840")
        self.minsize(1040, 660)
        self.configure(bg=FUNDO)
        try:
            if sys.platform == "win32":
                self.iconbitmap(default=rel.asset("icone.ico"))
            else:
                self.iconphoto(True, tk.PhotoImage(file=rel.asset("icone.png")))
        except Exception:
            pass
        self.cfg = n.carregar_config()
        self.extratos, self.txs, self.d = [], [], None
        self.mes_atual, self.alterado = None, False   # mês salvo aberto (dados do arquivo) e se mudou desde então
        self.checks_manuais = set()                   # itens do checklist marcados à mão (ou pelo relatório de honorários)
        self._fontes()
        self._estilos()
        self._montar()
        self.recalcular()
        if not self.restaurar_rascunho():          # o que estava aberto na última vez (mesmo pela metade)
            meses = n.listar_meses()
            if meses:  # senão, abre o último mês salvo
                self.abrir_mes(meses[0]["chave"], perguntar=False)
        self.bind_all("<Control-s>", lambda e: self.salvar_tudo())
        self.bind_all("<Control-S>", lambda e: self.salvar_tudo())
        self.after(120000, self._autosalvar)
        if sys.platform == "win32":
            try:
                self.state("zoomed")
            except tk.TclError:
                pass
        self.after(300, lambda: verificar_dependencias(self))
        self._bk_id = None
        self.protocol("WM_DELETE_WINDOW", self.ao_fechar)
        self.after(2500, self._backup_inicial)
        self.nova_versao, self._instalar_ao_fechar = None, False
        if atu.ativo():
            self.after(8000, self._checar_versao)

    # ------------------------------------------------------------ visual
    def _fontes(self):
        fams = {f.lower(): f for f in tkfont.families(self)}
        base = "Inter" if "inter" in fams else ("Segoe UI" if "segoe ui" in fams else "Helvetica")
        med = "Inter Medium" if "inter medium" in fams else base
        semi = "Inter SemiBold" if "inter semibold" in fams else base
        semi_peso = "normal" if semi != base else "bold"
        self.fam = base
        self.f_txt = (base, 10)
        self.f_pq = (base, 9)
        self.f_med = (med, 10)
        self.f_semi = (semi, 10, semi_peso)
        self.f_h2 = (semi, 13, semi_peso)
        self.f_tit = (base, 22, "bold")
        self.f_kpi = (base, 19, "bold")
        self.f_heroi = (base, 28, "bold")
        self.f_quad = (base, 17, "bold")
        self.f_tile = (base, 15, "bold")

    def _estilos(self):
        s = ttk.Style(self)
        s.theme_use("clam")
        s.configure(".", font=self.f_txt, background=BRANCO, foreground=PRETO, bordercolor=BRANCO,
                    lightcolor=BRANCO, darkcolor=BRANCO, focuscolor=BRANCO, borderwidth=0)
        # tabela sem bordas
        s.layout("Flat.Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
        s.configure("Flat.Treeview", background=BRANCO, fieldbackground=BRANCO, foreground=PRETO, rowheight=28,
                    font=self.f_txt, borderwidth=0, relief="flat")
        s.map("Flat.Treeview", background=[("selected", SELEC)], foreground=[("selected", PRETO)])
        s.configure("Flat.Treeview.Heading", background=BRANCO, foreground=MUDO, font=self.f_semi, relief="flat",
                    borderwidth=0, padding=(8, 8), bordercolor=BRANCO, lightcolor=BRANCO, darkcolor=BRANCO)
        s.map("Flat.Treeview.Heading", background=[("active", BRANCO)], relief=[("active", "flat")])
        s.configure("Treeview.Item", padding=(4, 0))
        s.layout("Comp.Treeview", [("Treeview.treearea", {"sticky": "nswe"})])
        s.configure("Comp.Treeview", background=BRANCO, fieldbackground=BRANCO, foreground=PRETO, rowheight=22, font=self.f_txt, borderwidth=0)
        s.map("Comp.Treeview", background=[("selected", SELEC)], foreground=[("selected", PRETO)])
        # barra de rolagem fina, sem setas
        s.layout("Fina.Vertical.TScrollbar", [("Vertical.Scrollbar.trough", {"sticky": "ns", "children": [
            ("Vertical.Scrollbar.thumb", {"expand": "1", "sticky": "nswe"})]})])
        s.configure("Fina.Vertical.TScrollbar", troughcolor=BRANCO, background="#DDD7CF", bordercolor=BRANCO,
                    lightcolor="#DDD7CF", darkcolor="#DDD7CF", arrowsize=8, width=8, gripcount=0, relief="flat")
        s.map("Fina.Vertical.TScrollbar", background=[("active", "#C9C1B6")])
        # campos planos
        for st in ("TCombobox", "Cel.TCombobox"):
            s.configure(st, fieldbackground=CAMPO if st == "TCombobox" else SELEC, background=CAMPO if st == "TCombobox" else SELEC,
                        foreground=PRETO, arrowcolor=MUDO, bordercolor=CAMPO, lightcolor=CAMPO, darkcolor=CAMPO,
                        padding=(8, 6), relief="flat", borderwidth=0, selectbackground=CAMPO, selectforeground=PRETO)
            s.map(st, fieldbackground=[("readonly", CAMPO if st == "TCombobox" else SELEC)],
                  selectbackground=[("readonly", CAMPO if st == "TCombobox" else SELEC)],
                  selectforeground=[("readonly", PRETO)], foreground=[("readonly", PRETO)], bordercolor=[("focus", CAMPO)],
                  lightcolor=[("focus", CAMPO)], darkcolor=[("focus", CAMPO)])
        for ev in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            self.bind_class("TCombobox", ev, lambda e: "break")
        self.option_add("*TCombobox*Listbox.font", self.f_txt)
        self.option_add("*TCombobox*Listbox.selectBackground", SELEC)
        self.option_add("*TCombobox*Listbox.selectForeground", PRETO)
        self.option_add("*TCombobox*Listbox.borderWidth", 0)
        s.configure("TCheckbutton", background=BRANCO, foreground=PRETO, indicatorcolor=CAMPO, indicatorrelief="flat",
                    indicatormargin=4, focuscolor=BRANCO)
        s.map("TCheckbutton", indicatorcolor=[("selected", DOURADO)], background=[("active", BRANCO)])

    def _montar(self):
        # barra flutuante de cantos arredondados (estilo Apple)
        barra = Cartao(self, cor=PRETO, raio=22, pad=8, ajustar=True)
        barra.pack(fill="x", padx=16, pady=(10, 0))
        head = barra.inner
        try:
            self.logo = tk.PhotoImage(file=rel.asset("logo-barra.png"))
            tk.Label(head, image=self.logo, bg=PRETO).pack(side="left", padx=(8, 0))
        except Exception:
            tk.Label(head, text="Ricardo Scharff", bg=PRETO, fg=DOURADO, font=self.f_h2).pack(side="left", padx=(8, 0))
        lado = tk.Frame(head, bg=PRETO)
        lado.pack(side="left", fill="both", expand=True)
        bts = tk.Frame(lado, bg=PRETO)          # linha de cima: ações
        bts.pack(anchor="e")
        Botao(bts, "Anexar extratos", self.anexar, "ouro_sem", self.f_semi, padx=9, raio=14).pack(side="left", padx=1)
        Botao(bts, "Salvar", self.salvar_tudo, "claro_sem", self.f_semi, padx=9, raio=14).pack(side="left", padx=1)
        self.bt_salvar = Botao(bts, "Salvar mês", self.salvar_mes, "claro_sem", self.f_med, padx=9, raio=14)
        self.bt_salvar.pack(side="left", padx=1)
        Botao(bts, "Limpar", self.limpar, "claro_sem", self.f_med, padx=9, raio=14).pack(side="left", padx=1)
        self.bt_pdf = Botao(bts, "Gerar PDF", self.exportar_pdf, "claro_sem", self.f_med, padx=9, raio=14)
        self.bt_pdf.pack(side="left", padx=1)
        self.bt_xls = Botao(bts, "Exportar Excel", self.exportar_excel, "claro_sem", self.f_med, padx=9, raio=14)
        self.bt_xls.pack(side="left", padx=1)
        Botao(bts, "Backup", lambda: self.abas.selecionar("bkp"), "claro_sem", self.f_med, padx=9, raio=14).pack(side="left", padx=1)
        Botao(bts, "Atualizar", self.procurar_atualizacao, "claro_sem", self.f_med, padx=9, raio=14).pack(side="left", padx=1)
        self.bt_acoes_mais = Botao(bts, "Mais ▾", self._menu_acoes, "claro_sem", self.f_med, padx=9, raio=14)
        self._acoes = [b for b in bts.winfo_children() if b is not self.bt_acoes_mais]
        # ordem em que as ações vão para o "Mais ▾" quando falta espaço (Anexar extratos e Salvar ficam sempre)
        self._acoes_some = [self.bt_xls, self.bt_pdf, self._acoes[3], self.bt_salvar]
        self._acoes_ocultas = []
        self.abas = NavPaginas(lado, self.f_pq, (self.f_semi[0], 9) + tuple(self.f_semi[2:]), self._trocar)
        self.abas.pack(pady=(2, 0))             # linha de baixo: telas, centralizadas
        self._cab_lado, self._cab_logo = lado, head.winfo_children()[0]
        # largura disponível = janela - margens da barra - logo (a área do cabeçalho cresce com o conteúdo)
        self.bind("<Configure>", lambda e: e.widget is self and self._cabecalho_responsivo(
            e.width - 2 * 16 - 2 * 8 - self._cab_logo.winfo_reqwidth() - 8 - 12), add="+")

        rodape = tk.Frame(self, bg=FUNDO)
        rodape.pack(side="bottom", fill="x", padx=26, pady=(0, 8))
        self.lbl_arq = tk.Label(rodape, text="", bg=FUNDO, fg=MUDO, font=self.f_pq, anchor="w", justify="left", width=1)
        self.status = tk.Label(rodape, text="", bg=FUNDO, fg=MUDO, font=self.f_pq, anchor="e")  # mensagens internas (não exibidas)
        self.lbl_versao = tk.Label(rodape, text=f"Versão {VERSAO}", bg=FUNDO, fg=MUDO, font=self.f_pq, anchor="e")
        self.lbl_versao.pack(side="right")
        self.usuario = None
        self.box_usuario = tk.Frame(rodape, bg=FUNDO)          # "Ricardo · Usuários · Trocar senha · Sair"
        self.box_usuario.pack(side="right", padx=(0, 18))
        self.lbl_nuvem = tk.Label(rodape, text="", bg=FUNDO, fg=MUDO, font=self.f_pq, cursor="hand2")
        self.lbl_nuvem.pack(side="right", padx=(0, 18))
        self.lbl_nuvem.bind("<Button-1>", lambda e: self.sincronizar_agora())
        self.sinc = Sincronia(self)
        self.lbl_arq.pack(side="left", fill="x", expand=True)        # ocupa só o espaço que sobra (o resto fica visível)
        self.lbl_atu = tk.Label(rodape, text="", bg=FUNDO, fg=DOURADO, font=self.f_semi, cursor="hand2")
        self.lbl_atu.bind("<Button-1>", lambda e: self.atualizar_agora())

        self.area = tk.Frame(self, bg=FUNDO)
        self.area.pack(fill="both", expand=True, padx=16, pady=(4, 2))
        self.paginas = {}
        for chave, texto, montar in (("dre", "DRE", self._aba_dre), ("mes", "Meses salvos", self._aba_mes),
                                     ("lan", "Lançamentos", self._aba_lan), ("cnf", "Confrontamento", self._aba_confronto),
                                     ("aju", "Ajustes", self._aba_aju), ("reg", "Regras", self._aba_reg),
                                     ("cat", "Categorias", self._aba_cat), ("pag", "Pagamentos", lambda f: self._aba_pag(f, "lot")),
                                     ("pgb", "Pag. Banco", lambda f: self._aba_pag(f, "bco")),
                                     ("car", "Cartão", self._aba_cartao),
                                     ("cxa", "Livro Caixa", self._aba_caixa), ("his", "Histórico", self._aba_historico),
                                     ("bkp", "Backup", self._aba_backup)):
            if chave != "bkp":                      # Backup abre pelo botão da linha de cima
                self.abas.add(chave, texto)
            f = tk.Frame(self.area, bg=FUNDO)
            if chave == "dre":
                montar(f)
            else:
                card = Cartao(f, pad=22)
                card.pack(fill="both", expand=True)
                montar(card.inner)
            self.paginas[chave] = f
        self.abas.selecionar("dre")

    def _cabecalho_responsivo(self, largura):
        """Ajusta o cabeçalho à largura da janela (telas e botões de ação)."""
        if getattr(self, "_cab_job", None):
            self.after_cancel(self._cab_job)
        self._cab_job = self.after(60, lambda: self._aplicar_cabecalho(largura))

    def _aplicar_cabecalho(self, largura):
        self._cab_job = None
        self.abas.ajustar(largura - 8)
        # ações: esconde as menos usadas no "Mais ▾" até caber
        for b in self._acoes + [self.bt_acoes_mais]:
            b.pack_forget()
        ocultas = []
        precisa = lambda: sum(b.winfo_reqwidth() + 2 for b in self._acoes if b not in ocultas) + \
            (self.bt_acoes_mais.winfo_reqwidth() + 2 if ocultas else 0)
        for b in self._acoes_some:
            if precisa() <= largura - 8:
                break
            ocultas.append(b)
        self._acoes_ocultas = ocultas
        for b in self._acoes:
            if b not in ocultas:
                b.pack(side="left", padx=1)
        if ocultas:
            self.bt_acoes_mais.pack(side="left", padx=1)

    def _menu_acoes(self):
        b = self.bt_acoes_mais
        m = tk.Menu(self, tearoff=0, bg=PRETO, fg=BRANCO, activebackground="#463C36", activeforeground=BRANCO,
                    disabledforeground="#6E625B", bd=0, font=self.f_med)
        for x in self._acoes:
            if x in self._acoes_ocultas:
                m.add_command(label=getattr(x, "texto_", ""), command=x.comando,
                              state="normal" if x.ativo else "disabled")
        m.tk_popup(b.winfo_rootx(), b.winfo_rooty() + b.winfo_height())

    def _trocar(self, chave):
        for k, f in self.paginas.items():
            f.pack_forget()
        self.paginas[chave].pack(fill="both", expand=True)
        if chave == "cxa" and hasattr(self, "tv_caixa"):
            self.after(30, self._pintar_saidas)
        if chave == "bkp":
            self.desenhar_backup()
        if chave == "his":
            self.carregar_historico()
        if chave == "dre":
            self.after(150, self.animar_caixa)
        if chave in ("pag", "pgb"):
            self._pg_modo = "lot" if chave == "pag" else "bco"

    def _tree(self, pai, cols, larg, arvore=False, num=("R$", "% hon.", "Valor")):
        fr = tk.Frame(pai, bg=BRANCO)
        tv = ttk.Treeview(fr, columns=cols, show="tree headings" if arvore else "headings", style="Flat.Treeview")
        sb = ttk.Scrollbar(fr, orient="vertical", command=tv.yview, style="Fina.Vertical.TScrollbar")
        def rolar(a, b, sb=sb):  # barra só aparece quando há o que rolar
            if float(a) <= 0 and float(b) >= 1:
                sb.pack_forget()
            elif not sb.winfo_ismapped():
                sb.pack(side="right", fill="y", padx=(6, 0))
            sb.set(a, b)
        tv.configure(yscrollcommand=rolar)
        for c, w in zip(cols, larg):
            direita = c in num
            tv.heading(c, text=c, anchor="e" if direita else "w")
            tv.column(c, width=w, minwidth=40, anchor="e" if direita else "w", stretch=not direita)
        tv.tag_configure("tot", background=CLARO, font=self.f_semi)
        tv.tag_configure("fim", background=DOURADO, font=(self.fam, 11, "bold"))
        tv.tag_configure("sub", foreground=MUDO)
        tv.tag_configure("subcat", foreground=PRETO)
        tv.tag_configure("par", background=ZEBRA)
        tv.tag_configure("sem", foreground="#9A6B00")
        tv.pack(side="left", fill="both", expand=True)
        return fr, tv

    def _dica(self, pai, texto):
        tk.Label(pai, text=texto, bg=BRANCO, fg=MUDO, font=self.f_pq, justify="left", anchor="w", wraplength=1150).pack(fill="x", pady=(0, 10))

    def _barra(self, pai):
        b = tk.Frame(pai, bg=BRANCO)
        b.pack(fill="x", pady=(0, 12))
        return b

    # ------------------------------------------------------------ abas
    def _aba_dre(self, f):
        # vazio
        self.vazio = Cartao(f, pad=40)
        v = tk.Frame(self.vazio.inner, bg=BRANCO)
        v.place(relx=0.5, rely=0.45, anchor="center")
        tk.Label(v, text="Anexe o extrato do mês", bg=BRANCO, fg=PRETO, font=(self.fam, 20, "bold")).pack()
        tk.Label(v, text="PDF do Sicredi e da maioria dos bancos, ou OFX.", bg=BRANCO, fg=MUDO, font=self.f_txt).pack(pady=(6, 18))
        Botao(v, "Anexar extratos", self.anexar, "preto", self.f_semi).pack()
        self.vazio.pack(fill="both", expand=True)

        self.box = tk.Frame(f, bg=FUNDO)
        # destaque: saldo final no banco
        heroi = Cartao(self.box, cor=PRETO, raio=22, pad=10, ajustar=True)
        heroi.pack(fill="x")
        h = heroi.inner
        self.lbl_registradora = tk.Label(h, bg=PRETO, bd=0)         # caixa registradora 3D animada
        self.lbl_registradora.place(x=70, rely=0.5, anchor="w")
        self._caixa_quadros, self._caixa_job = {}, None
        self.lbl_heroi = tk.Label(h, text="Saldo final no banco", bg=PRETO, fg=DOURADO, font=self.f_med)
        self.lbl_heroi.pack()
        linha = tk.Frame(h, bg=PRETO)
        linha.pack()
        self.lbl_saldo = tk.Label(linha, text="", bg=PRETO, fg=BRANCO, font=self.f_heroi, padx=0, bd=0)
        self.lbl_saldo.pack(side="left")
        self.lbl_cent = tk.Label(linha, text="", bg=PRETO, fg="#857A73", font=self.f_heroi, padx=0, bd=0)
        self.lbl_cent.pack(side="left")
        stats = tk.Frame(h, bg=PRETO)
        stats.pack(pady=(2, 0))
        self.kpis = []
        for i in range(3):
            c = tk.Frame(stats, bg=PRETO, padx=34)
            c.pack(side="left")
            v_ = tk.Label(c, text="", bg=PRETO, fg="#EDE7DA", font=self.f_semi)
            v_.pack()
            l_ = tk.Label(c, text="", bg=PRETO, fg="#9C918A", font=self.f_pq)
            l_.pack()
            self.kpis.append((v_, l_))

        self.chk = tk.Frame(self.box, bg=FUNDO)      # checklist de contas do mês
        self.chk.pack(fill="x", pady=(2, 2))
        corpo = tk.Frame(self.box, bg=FUNDO)
        corpo.pack(fill="both", expand=True, pady=(0, 0))
        # coluna da direita: quadrados + caixa
        dir_ = tk.Frame(corpo, bg=FUNDO, width=440)
        dir_.pack(side="right", fill="y", padx=(16, 0))
        quad = tk.Frame(dir_, bg=FUNDO)
        quad.pack(fill="x")
        quad.columnconfigure(0, weight=1)
        self.quads = []
        for i in range(1):  # só "A classificar no mês"
            q = Cartao(quad, pad=10, ajustar=True, width=432, raio=16)
            q.grid(row=i // 2, column=i % 2, sticky="nsew", padx=(0 if i % 2 == 0 else 8, 0), pady=(0, 8))
            l_ = tk.Label(q.inner, text="", bg=BRANCO, fg=MUDO, font=self.f_pq, anchor="w", justify="left")
            l_.pack(anchor="w")
            v_ = tk.Label(q.inner, text="", bg=BRANCO, fg=PRETO, font=self.f_quad, anchor="w")
            v_.pack(anchor="w", pady=(2, 0))
            self.quads.append((v_, l_))
        cx = Cartao(dir_, pad=12, ajustar=True)
        cx.pack(fill="x")
        tk.Label(cx.inner, text="Do resultado ao caixa", bg=BRANCO, fg=PRETO, font=self.f_h2).pack(anchor="w", pady=(0, 4))
        fr, self.tv_cx = self._tree(cx.inner, ("Movimento", "R$"), (250, 100))
        self.tv_cx.configure(height=6, show="tree", style="Comp.Treeview")
        self.tv_cx.column("#0", width=0, stretch=False)
        fr.pack(fill="x")
        self.res_box = tk.Frame(dir_, bg=FUNDO)   # resultado líquido do mês, embaixo do caixa
        self.res_box.pack(fill="x", pady=(0, 0))
        self.res_box.columnconfigure(0, weight=1)
        # DRE: quadrados (grade) e, ao clicar, a lista do grupo
        esq = Cartao(corpo, pad=16)
        esq.pack(side="left", fill="both", expand=True)
        self.v_grade = tk.Frame(esq.inner, bg=BRANCO)
        self.grade = tk.Frame(self.v_grade, bg=BRANCO)
        self.grade.pack(fill="both", expand=True)

        self.v_lista = tk.Frame(esq.inner, bg=BRANCO)
        barra = tk.Frame(self.v_lista, bg=BRANCO)
        barra.pack(fill="x", pady=(0, 8))
        Botao(barra, "‹  Voltar", self.mostrar_grade, "contorno", self.f_med, padx=14, pady=6).pack(side="left")
        self.lbl_lista = tk.Label(barra, text="", bg=BRANCO, fg=PRETO, font=self.f_h2)
        self.lbl_lista.pack(side="left", padx=14)
        self.lbl_lista_v = tk.Label(barra, text="", bg=BRANCO, fg=PRETO, font=self.f_h2)
        self.lbl_lista_v.pack(side="right")
        self.bt_classificar = Botao(barra, "Editar", self.classificar_acl, "preto", self.f_semi, padx=14, pady=6)
        fr, self.tv_dre = self._tree(self.v_lista, ("R$", "% hon."), (140, 80), arvore=True)
        self.tv_dre.bind("<Double-1>", lambda e: self.classificar_acl() if self.lista_atual == "acl" else None, add="+")
        self.tv_dre.bind("<ButtonRelease-1>", self._clique_lista_dre, add="+")
        self.tv_dre.heading("#0", text="Conta", anchor="w")
        self.tv_dre.column("#0", width=400, stretch=True)
        fr.pack(fill="both", expand=True)
        self.lista_atual = None  # None = quadrados; "tudo" = DRE completo; código do grupo
        self.v_grade.pack(fill="both", expand=True)

    def _aba_mes(self, f):
        self._dica(f, "Cada mês salvo guarda os extratos anexados. Ao abrir, o DRE é refeito com as regras e categorias atuais. "
                      "Duplo clique (ou \"Abrir\") para carregar o mês.")
        bar = self._barra(f)
        Botao(bar, "Abrir", lambda: self.abrir_mes(self._sel_mes()), "preto", self.f_semi).pack(side="left")
        Botao(bar, "Excluir", self.excluir_mes, "contorno", self.f_med).pack(side="left", padx=8)
        fr, self.tv_mes = self._tree(f, ("Mês", "Receita de honorários", "Resultado líquido", "Saldo final", "Extratos", "Salvo em"),
                                     (220, 190, 190, 170, 200, 150), num=("Receita de honorários", "Resultado líquido", "Saldo final"))
        fr.pack(fill="both", expand=True)
        self.tv_mes.bind("<Double-1>", lambda e: self.abrir_mes(self._sel_mes()))
        self.tv_mes.bind("<Delete>", lambda e: self.excluir_mes())

    def _sel_mes(self):
        s_ = self.tv_mes.selection()
        return s_[0] if s_ else None

    def desenhar_meses(self):
        topo = self.tv_mes.yview()[0]
        self.tv_mes.delete(*self.tv_mes.get_children())
        for k, m in enumerate(n.listar_meses()):
            r = m.get("resumo", {})
            aberto = self.mes_atual and self.mes_atual["chave"] == m["chave"]
            self.tv_mes.insert("", "end", iid=m["chave"], values=(
                m["nome"] + ("  (aberto)" if aberto else ""), "R$ " + n.brl(r.get("hon", 0)), "R$ " + n.brl(r.get("liq", 0)),
                "R$ " + n.brl(r.get("saldo", 0)), r.get("contas", ""), m.get("salvo_em", "")),
                tags=("tot",) if aberto else (("par",) if k % 2 else ()))
        self.tv_mes.yview_moveto(topo)

    CHECKLIST = [("CRESOL", "Cresol"), ("UNIPRIME", "Uniprime"), ("BANRISUL", "Banrisul"), ("SICREDI", "Sicredi"),
                 ("HONORARIOS", "Relatório de honorários")]

    def checks_auto(self):
        bancos = {(e.get("banco") or "").upper() for e in self.extratos}
        return {k for k, _ in self.CHECKLIST if k in bancos}

    def desenhar_checklist(self):
        for w in self.chk.winfo_children():
            w.destroy()
        feitos = self.checks_auto() | self.checks_manuais
        linha = tk.Frame(self.chk, bg=FUNDO)
        linha.pack()
        normal = tkfont.Font(font=self.f_med)
        riscado = tkfont.Font(font=self.f_med)
        riscado.configure(overstrike=1)
        for chave, nome in self.CHECKLIST:
            ok = chave in feitos
            tk.Label(linha, text=nome, bg=FUNDO, fg=MUDO if ok else PRETO, font=riscado if ok else normal,
                     padx=12, pady=3).pack(side="left")   # só marca com arquivo anexado (sem clique)
        todos = self.pagamentos_confronto()
        if todos:
            pend = [t for t in todos if not t["_ok"]]
            if pend:
                l = tk.Label(linha, text=f"Confrontamento ({len(pend)} pendente{'s' if len(pend) > 1 else ''})", bg=FUNDO,
                             fg="#B3261E", font=normal, padx=12, pady=3, cursor="hand2")
                l.bind("<Button-1>", lambda e: self.abas.selecionar("cnf"))
            else:
                l = tk.Label(linha, text="Confrontamento", bg=FUNDO, fg=MUDO, font=riscado, padx=12, pady=3)
            l.pack(side="left")

    def alternar_check(self, chave, auto):
        if auto:
            messagebox.showinfo("Checklist", "Esse item foi marcado sozinho porque o extrato desse banco já foi anexado.", parent=self)
            return
        self.checks_manuais ^= {chave}
        self.alterado = True
        self.desenhar_checklist()

    def salvar_mes(self):
        if not self.extratos:
            messagebox.showinfo("Salvar mês", "Anexe os extratos do mês primeiro.", parent=self)
            return
        if not self.confronto_ok("Salvar mês"):
            return
        if not self.caixa_ok("Salvar mês"):
            return
        chave, nome = n.mes_dos_extratos(self.extratos)
        if not chave:
            return
        existe = any(m["chave"] == chave for m in n.listar_meses())
        mesmo = self.mes_atual and self.mes_atual["chave"] == chave
        if existe and not mesmo and not messagebox.askyesno(
                "Salvar mês", f"{nome} já está salvo. Substituir pelos extratos que estão abertos agora?", parent=self):
            return
        saldo = n.saldo_final_total(self.extratos)
        resumo = {"hon": self.d["hon"], "liq": self.d["liq"], "rb": self.d["rb"], "saldo": saldo,
                  "contas": ", ".join(f"{e['banco']} {e['conta']}" for e in self.extratos), "lancamentos": len(self.txs)}
        try:
            self.mes_atual = n.salvar_mes(chave, nome, self.extratos, resumo, sorted(self.checks_manuais))
        except OSError as e:
            messagebox.showerror("Salvar mês", f"Não consegui salvar: {e}", parent=self)
            return
        self.alterado = False
        self.recalcular()
        self.gravar_rascunho()
        self.registrar("salvou o mês", nome, {"resultado líquido": round(self.d.get("liq", 0), 2),
                                              "receita bruta": round(self.d.get("rb", 0), 2),
                                              "contas": [e.get("conta") for e in self.extratos]})
        self.sinc.agendar(500)
        self._backup_auto()
        messagebox.showinfo("Salvar mês", f"{nome} salvo no app.", parent=self)

    def abrir_mes(self, chave, perguntar=True):
        if not chave:
            return
        if perguntar and self.alterado and self.extratos and not messagebox.askyesno(
                "Abrir mês", "Os extratos abertos agora não foram salvos. Abrir outro mês mesmo assim?", parent=self):
            return
        try:
            m = n.carregar_mes(chave)
        except (OSError, ValueError) as e:
            messagebox.showerror("Abrir mês", f"Não consegui abrir: {e}", parent=self)
            return
        self.extratos, self.mes_atual, self.alterado = m["extratos"], m, False
        self.checks_manuais = set(m.get("checks", []))
        self.lista_atual = None
        self.mostrar_grade()
        self.recalcular()
        self.after(200, self.animar_caixa)
        self.abas.selecionar("dre")

    def excluir_mes(self):
        chave = self._sel_mes()
        if not chave:
            return
        nome = self.tv_mes.set(chave, "Mês").replace("  (aberto)", "")
        if not messagebox.askyesno("Excluir mês", f"Excluir {nome} dos meses salvos? Os extratos originais no seu computador não são apagados.", parent=self):
            return
        n.excluir_mes(chave)
        if self.mes_atual and self.mes_atual["chave"] == chave:
            self.mes_atual, self.alterado = None, bool(self.extratos)
        self.recalcular()
        self.registrar("excluiu o mês", nome, None)
        self.sinc.agendar(500)
        self._backup_auto()

    # ------------------------------------------------------------ backup
    def _aba_backup(self, f):
        self._dica(f, "Tudo o que você lança fica gravado num banco de dados, com histórico de cada versão (até mês excluído pode ser recuperado). "
                      "O backup é feito sozinho: ao abrir o app (1 vez por dia), ao salvar ou excluir um mês, 1,5 min depois de cada alteração e ao fechar. "
                      "Cada backup gera um banco de dados (.db) e uma planilha Excel completa (.xlsx). Para ter cópia fora do computador, "
                      "escolha como pasta de backup uma pasta do OneDrive, Google Drive ou um pendrive.")
        info = tk.Frame(f, bg=CLARO, padx=18, pady=12)
        info.pack(fill="x", pady=(0, 12))
        self.lbl_bk = {}
        for i, (k, t) in enumerate((("db", "Banco de dados"), ("sit", "Situação"), ("pasta", "Pasta de backup"), ("ult", "Último backup"), ("ver", "Versão do app"))):
            tk.Label(info, text=t, bg=CLARO, fg=MUDO, font=self.f_pq, anchor="w").grid(row=i, column=0, sticky="w", pady=2)
            self.lbl_bk[k] = tk.Label(info, text="", bg=CLARO, fg=PRETO, font=self.f_med, anchor="w", justify="left")
            self.lbl_bk[k].grid(row=i, column=1, sticky="w", padx=(16, 0), pady=2)
        bar = self._barra(f)
        Botao(bar, "Fazer backup agora", self.backup_agora, "primario", self.f_semi).pack(side="left")
        Botao(bar, "Restaurar de um backup", self.restaurar_backup, "suave", self.f_med).pack(side="left", padx=(8, 0))
        Botao(bar, "Recuperar mês excluído", self.recuperar_mes, "suave", self.f_med).pack(side="left", padx=(8, 0))
        Botao(bar, "Procurar atualização", self.procurar_atualizacao, "suave", self.f_med).pack(side="left", padx=(8, 0))
        for txt, cmd in (("Abrir pasta", self.abrir_pasta_backup), ("Alterar pasta", self.alterar_pasta_backup)):
            Botao(bar, txt, cmd, "texto", self.f_med).pack(side="right", padx=(4, 0))
        fr, self.tv_bk = self._tree(f, ("Data", "Tipo", "Tamanho", "Pasta"), (120, 160, 100, 600), num=("Tamanho",))
        fr.pack(fill="both", expand=True)
        self.tv_bk.bind("<Double-1>", lambda e: self.restaurar_backup())

    def desenhar_backup(self):
        if not hasattr(self, "tv_bk"):
            return
        try:
            r = banco.resumo()
            ok = banco.integro()
            self.lbl_bk["db"].configure(text=f"{banco.arquivo()}   ·   {r['meses']} mês(es) salvo(s)   ·   {r['versoes']} versão(ões) guardada(s)")
            self.lbl_bk["sit"].configure(text="Íntegro, gravando normalmente" if ok else "ATENÇÃO: o banco apresentou erro. Restaure um backup.",
                                         fg=PRETO if ok else "#B3261E")
        except Exception as e:
            self.lbl_bk["sit"].configure(text=f"Erro ao ler o banco: {e}", fg="#B3261E")
        self.lbl_bk["pasta"].configure(text=bk.pasta_backup())
        self.lbl_bk["ver"].configure(text=VERSAO + (f"  ·  {self.atu_status}" if getattr(self, "atu_status", "") else ""))
        ult = bk.ajustes().get("ultimo")
        self.lbl_bk["ult"].configure(text=ult or "ainda não feito")
        self.tv_bk.delete(*self.tv_bk.get_children())
        for i, (data, cam, tipo, kb, pasta) in enumerate(bk.listar_backups()):
            self.tv_bk.insert("", "end", iid=cam, values=(data, tipo, f"{kb} KB", pasta), tags=("par",) if i % 2 else ())

    def _backup_inicial(self):
        if n.BANCO_DANIFICADO:
            messagebox.showwarning("Banco de dados", "O banco de dados estava danificado e foi separado (não foi apagado):\n"
                                   f"{n.BANCO_DANIFICADO}\n\nO app remontou os dados a partir das cópias em texto. "
                                   "Se faltar algo, use Backup > Restaurar de um backup.", parent=self)
        if not bk.backup_do_dia_feito():
            self._backup_auto()

    def _backup_auto(self):
        self._bk_id = None
        try:
            res = bk.fazer_backup()
            if not res["arquivos"]:
                self.status.configure(text="Backup não pôde ser feito: " + "; ".join(res["erros"]))
        except Exception as e:
            self.status.configure(text=f"Backup não pôde ser feito: {e}")
        self.desenhar_backup()

    def backup_agora(self):
        try:
            n.salvar_config(self.cfg)
            res = bk.fazer_backup()
        except Exception as e:
            messagebox.showerror("Backup", f"Não consegui fazer o backup: {e}", parent=self)
            return
        self.desenhar_backup()
        if res["erros"] and res["arquivos"]:
            messagebox.showwarning("Backup", "Backup feito, mas uma das pastas deu erro:\n" + "\n".join(res["erros"]), parent=self)
        elif res["erros"]:
            messagebox.showerror("Backup", "Não consegui fazer o backup:\n" + "\n".join(res["erros"]), parent=self)
        else:
            messagebox.showinfo("Backup", f"Backup feito em {res['quando']}.\n\nPasta: {bk.pasta_backup()}", parent=self)

    def alterar_pasta_backup(self):
        p = filedialog.askdirectory(title="Escolha a pasta de backup (de preferência no OneDrive, Google Drive ou pendrive)",
                                    initialdir=bk.pasta_backup(), parent=self)
        if not p:
            return
        try:
            os.makedirs(p, exist_ok=True)
            teste = os.path.join(p, ".teste-dre-rs")
            open(teste, "w").close()
            os.remove(teste)
        except OSError as e:
            messagebox.showerror("Backup", f"Não consigo gravar nessa pasta: {e}", parent=self)
            return
        bk.definir_pasta(p)
        self.backup_agora()

    def abrir_pasta_backup(self):
        p = bk.pasta_backup()
        os.makedirs(p, exist_ok=True)
        try:
            if sys.platform == "win32":
                os.startfile(p)
            else:
                subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", p])
        except Exception:
            pass

    def restaurar_backup(self):
        sel = self.tv_bk.selection() if hasattr(self, "tv_bk") else ()
        arq = sel[0] if sel else filedialog.askopenfilename(
            title="Escolha o backup", initialdir=bk.pasta_backup(), parent=self,
            filetypes=[("Backup do app", "*.db *.xlsx"), ("Banco de dados", "*.db"), ("Planilha Excel", "*.xlsx")])
        if not arq:
            return
        if not messagebox.askyesno("Restaurar backup", f"Restaurar as informações deste backup?\n\n{os.path.basename(arq)}\n\n"
                                   "Antes, o app guarda uma cópia do estado atual, então nada se perde.", parent=self):
            return
        try:
            qtd = bk.restaurar(arq)
        except Exception as e:
            messagebox.showerror("Restaurar backup", f"Não consegui restaurar: {e}", parent=self)
            return
        self._recarregar_tudo()
        self.registrar("restaurou um backup", os.path.basename(arq), {"itens": qtd})
        self.sinc.agendar(500)
        messagebox.showinfo("Restaurar backup", f"Pronto: {qtd} item(ns) restaurado(s).", parent=self)

    def recuperar_mes(self):
        lst = banco.excluidos("mes:")
        if not lst:
            messagebox.showinfo("Recuperar mês", "Nenhum mês excluído para recuperar.", parent=self)
            return
        m = tk.Menu(self, tearoff=0, font=self.f_txt, bg=BRANCO, fg=PRETO, activebackground=SELEC, activeforeground=PRETO, bd=0)
        for chave, quando, dados in lst:
            nome = dados.get("nome") or chave[4:]
            m.add_command(label=f"{nome}   (excluído em {quando[8:10]}/{quando[5:7]}/{quando[:4]})",
                          command=lambda c=chave, d=dados: self._voltar_mes(c, d))
        m.tk_popup(self.winfo_pointerx(), self.winfo_pointery())

    def _voltar_mes(self, chave, dados):
        banco.gravar(chave, dados)
        try:
            n._gravar_json(os.path.join(n.pasta_meses(), f"{chave[4:]}.json"), dados)
        except OSError:
            pass
        self.recalcular()
        self.desenhar_backup()
        self.registrar("recuperou mês excluído", dados.get("nome") or chave[4:], None)
        self.sinc.agendar(500)
        messagebox.showinfo("Recuperar mês", f"{dados.get('nome') or chave[4:]} voltou para os meses salvos.", parent=self)

    def _recarregar_tudo(self):
        self.cfg = n.carregar_config()
        self.extratos, self.txs, self.mes_atual, self.alterado = [], [], None, False
        self.checks_manuais = set()
        self.recalcular()
        meses = n.listar_meses()
        if meses:
            self.abrir_mes(meses[0]["chave"], perguntar=False)
        self.desenhar_backup()
        self.abas.selecionar("bkp")

    # ------------------------------------------------------------ atualização automática
    def _checar_versao(self, manual=False):
        res = {}
        def tarefa():
            try:
                res["v"] = atu.checar()
                atu.registrar(f"verificou: {'nova versão ' + res['v']['versao'] if res['v'] else 'já está na mais nova'}")
                if res["v"] and getattr(self, "_pacote", (None, None))[0] != res["v"]["versao"]:
                    try:                       # já deixa baixado: o "Atualizar" fica instantâneo
                        self._pacote = (res["v"]["versao"], atu.baixar(res["v"]))
                    except Exception as e:
                        atu.registrar(f"pré-download falhou (tenta de novo ao atualizar): {e}")
            except Exception as e:
                res["v"], res["erro"] = None, f"{type(e).__name__}: {e}"
                atu.registrar(f"ERRO ao verificar: {res['erro']}")
        th = threading.Thread(target=tarefa, daemon=True)
        th.start()
        def esperar():
            if th.is_alive():
                self.after(500, esperar)
                return
            agora = __import__("datetime").datetime.now().strftime("%d/%m/%Y %H:%M")
            if res.get("erro"):
                self.atu_status = f"Não consegui verificar em {agora}: {res['erro'][:160]}"
            elif res.get("v"):
                self.atu_status = f"Verificado em {agora}: versão {res['v']['versao']} disponível"
            else:
                self.atu_status = f"Verificado em {agora}: você já tem a versão mais nova"
            self.desenhar_backup()
            if res.get("v") and (not self.nova_versao or manual):
                self.nova_versao = res["v"]
                self.lbl_atu.configure(text=f"Nova versão {self.nova_versao['versao']} disponível – Atualizar")
                self.lbl_atu.pack(side="right", padx=(0, 16))
                self.after(300, self._perguntar_versao)
            elif manual:
                if res.get("erro"):
                    messagebox.showerror("Atualização", f"Não consegui falar com o GitHub:\n\n{res['erro']}\n\n"
                                         "Confira a internet, o antivírus ou o firewall deste computador.", parent=self)
                else:
                    messagebox.showinfo("Atualização", f"Você já tem a versão mais nova ({VERSAO}).", parent=self)
            if not manual:
                self.after(10 * 60 * 1000, self._checar_versao)    # confere de novo a cada 10 min
        esperar()

    def procurar_atualizacao(self):
        if not atu.ativo():
            messagebox.showinfo("Atualização", "A atualização automática funciona no app instalado pelo instalador "
                                "(Instalar-DRE-do-Escritorio.bat). Aqui o app está rodando direto do código.", parent=self)
            return
        self._checar_versao(manual=True)

    def _perguntar_versao(self):
        v = self.nova_versao
        if not v:
            return
        notas = f"\n\nNovidades:\n{v['notas'][:600]}" if v.get("notas") else ""
        if messagebox.askyesno("Nova versão", f"A versão {v['versao']} do app está disponível.{notas}\n\n"
                               "Atualizar agora? O app salva tudo, faz backup, fecha e abre de novo já atualizado (menos de 1 minuto).\n\n"
                               "Se escolher Não, a atualização é instalada quando você fechar o app.", parent=self):
            self.atualizar_agora()
        else:
            self._instalar_ao_fechar = True

    def atualizar_agora(self):
        if not self.nova_versao or getattr(self, "_atualizando", False):
            return
        self._atualizando = True
        v = self.nova_versao
        jan = tk.Toplevel(self, bg=BRANCO)
        jan.overrideredirect(True)
        jan.transient(self)
        tk.Frame(jan, bg=DOURADO, height=3).pack(fill="x")
        tk.Label(jan, text=f"Atualizando para a versão {v['versao']}", bg=BRANCO, fg=PRETO, font=self.f_semi).pack(padx=28, pady=(18, 4))
        passo = tk.Label(jan, text="Salvando...", bg=BRANCO, fg=MUDO, font=self.f_pq)
        passo.pack(padx=28, pady=(0, 20))
        jan.update_idletasks()
        jan.geometry(f"+{self.winfo_rootx() + (self.winfo_width() - jan.winfo_width()) // 2}"
                     f"+{self.winfo_rooty() + (self.winfo_height() - jan.winfo_height()) // 2}")
        self.configure(cursor="watch")
        self.lbl_atu.configure(text="Atualizando...")
        t0 = time.time()
        marca = lambda etapa: atu.registrar(f"{etapa} ({time.time() - t0:.1f}s)")
        try:
            self.salvar_tudo(aviso=False)
            n.salvar_config(self.cfg)
            bk.fazer_backup(excel=False)          # só o banco (instantâneo); o Excel sai no backup normal
            marca("salvou e fez backup")
        except Exception as e:
            atu.registrar(f"aviso antes de atualizar: {e}")
        passo.configure(text="Enviando para a nuvem e preparando os arquivos...")
        res = {}

        def tarefa():
            try:
                try:
                    self.sinc.envio_final()
                except Exception:
                    pass
                marca("enviou para a nuvem")
                pac = getattr(self, "_pacote", (None, None))
                raiz = pac[1] if pac[0] == v["versao"] and pac[1] and os.path.isdir(pac[1]) else atu.baixar(v)
                marca("pacote pronto")
                atu.instalar(raiz, reabrir=True)
                marca("instalou e mandou abrir de novo")
            except Exception as e:
                res["erro"] = e
        if self.usuario:
            login.deixar_passe(self.usuario)        # ao reabrir, entra direto (sem pedir a senha de novo)
        th = threading.Thread(target=tarefa, daemon=True)
        th.start()

        def esperar():
            if th.is_alive():
                self.after(200, esperar)
                return
            if res.get("erro"):
                login.apagar_passe()
                atu.registrar(f"ERRO ao atualizar: {type(res['erro']).__name__}: {res['erro']}")
                jan.destroy()
                self.configure(cursor="")
                self._atualizando = False
                self.lbl_atu.configure(text=f"Nova versão {v['versao']} disponível – Atualizar")
                messagebox.showerror("Atualizar", f"Não consegui atualizar: {res['erro']}\n\nO app continua na versão atual. "
                                     "Tente de novo mais tarde.", parent=self)
                return
            passo.configure(text="Pronto! Abrindo o app de novo...")
            jan.update()
            self.after(300, self.destroy)
        esperar()

    def ao_fechar(self):
        self.salvar_tudo(aviso=False)            # fechou sem querer? tudo fica guardado para a próxima vez
        try:
            self.sinc.envio_final()
        except Exception:
            pass
        try:
            n.salvar_config(self.cfg)
            bk.fazer_backup()
        except Exception:
            pass
        if self.nova_versao and self._instalar_ao_fechar:
            try:
                pac = getattr(self, "_pacote", (None, None))
                raiz = pac[1] if pac[0] == self.nova_versao["versao"] and pac[1] and os.path.isdir(pac[1]) else atu.baixar(self.nova_versao)
                atu.instalar(raiz, reabrir=False)
            except Exception:
                pass
        self.destroy()

    # ------------------------------------------------------------ pagamentos (guias por vencimento)
    NOTAS_PAG = (2, 5, 10, 20, 50, 100, 200)

    def _aba_pag(self, f, modo="lot"):
        self._pg_modo = modo
        M = lambda fn: (lambda *a, **k: self._em_modo(modo, fn, *a, **k))
        vval = (self.register(self._so_numeros), "%P")
        vnum = (self.register(lambda v: re.fullmatch(r"\d*", v) is not None), "%P")
        # data do pagamento (campo só para a data) + botões dos relatórios
        bar = tk.Frame(f, bg=BRANCO)
        bar.pack(fill="x", pady=(0, 8))
        tk.Label(bar, text="Data", bg=BRANCO, fg=MUDO, font=self.f_pq).pack(side="left")
        self.v_pg_data = tk.StringVar()                       # data do relatório aberto
        self.v_pg_campo = tk.StringVar()                      # o que está digitado no campo
        self.e_pg_data = tk.Entry(bar, textvariable=self.v_pg_campo, width=11, font=self.f_semi, bd=0, relief="flat", bg=CAMPO,
                                  highlightthickness=0, insertbackground=PRETO, justify="center")
        self.e_pg_data.pack(side="left", padx=(6, 8), ipady=6)
        self.mascara_data(self.e_pg_data, self.v_pg_campo)
        self.e_pg_data.bind("<Return>", M(lambda e: self._mudou_data_pag()))
        self.e_pg_data.bind("<FocusOut>", M(lambda e: self._mudou_data_pag()), add="+")
        Botao(bar, "Abrir relatórios", M(self.abrir_relatorios_pag), "suave", self.f_med).pack(side="left")
        Botao(bar, "Novo relatório", M(self.novo_relatorio_pag), "primario", self.f_semi).pack(side="left", padx=(6, 0))
        Botao(bar, "Gerar PDF", M(self.pdf_pagamentos), "suave", self.f_med).pack(side="left", padx=(6, 0))
        Botao(bar, "Excluir", M(self.excluir_data_pag), "texto", self.f_med).pack(side="left", padx=(2, 0))
        self.lbl_pg_vazio = tk.Label(bar, text="", bg=BRANCO, fg=MUDO, font=self.f_pq)
        self.lbl_pg_vazio.pack(side="left", padx=6)
        res = tk.Frame(bar, bg=CLARO, padx=10, pady=6)        # Total Guias · Total Pagamentos · Diferença
        res.pack(side="right")
        self.lbl_pg_res = {}
        for k, t in (("g", "Total Guias"), ("p", "Total Pagamentos"), ("d", "Diferença")):
            tk.Label(res, text=t, bg=CLARO, fg=MUDO, font=self.f_pq).pack(side="left", padx=(10 if k != "g" else 0, 4))
            self.lbl_pg_res[k] = tk.Label(res, text="R$ 0,00", bg=CLARO, fg=PRETO, font=self.f_semi)
            self.lbl_pg_res[k].pack(side="left")

        corpo = tk.Frame(f, bg=BRANCO)
        corpo.pack(fill="both", expand=True)
        for c, w in ((0, 10), (1, 10), (2, 11)):
            corpo.columnconfigure(c, weight=w, uniform="pg")
        corpo.rowconfigure(0, weight=1)
        # duas listas de guias (Cliente | Guias), cada uma com o total em cima, como na planilha
        self.lbl_pg_tot, self.grade_pg = {}, {}
        for col, lst in ((0, "l1"), (1, "l2")):
            box = tk.Frame(corpo, bg=BRANCO)
            box.grid(row=0, column=col, sticky="nsew", padx=(0, 14))
            tot = tk.Frame(box, bg=CLARO, padx=10, pady=6)
            tot.pack(fill="x")
            tk.Label(tot, text="Total (Ricardo):" if lst == "l1" else "Total", bg=CLARO, fg=PRETO, font=self.f_semi).pack(side="left")
            self.lbl_pg_tot[lst] = tk.Label(tot, text="R$ 0,00", bg=CLARO, fg=PRETO, font=self.f_semi)
            self.lbl_pg_tot[lst].pack(side="right")
            g_ = PlanilhaGrade(box, self, [("Cliente", "texto", 62), ("Guias", "valor", 38)],
                               M(lambda linhas, l=lst: self._grade_pag_mudou(l, linhas)), sobra=8)
            g_.pack(fill="both", expand=True, pady=(2, 0))
            self.grade_pg[lst] = g_

        # pagamentos: dinheiro (por nota) e outros
        dir_ = tk.Frame(corpo, bg=BRANCO)
        dir_.grid(row=0, column=2, sticky="nsew")
        tk.Label(dir_, text="Pagamentos", bg=BRANCO, fg=DOURADO, font=self.f_semi).pack(anchor="w")
        g = tk.Frame(dir_, bg=BRANCO)
        g.pack(fill="x", pady=(2, 0))
        for c_, t_ in enumerate(("Dinheiro", "Nota", "Qtd", "Valores")):
            tk.Label(g, text=t_, bg=BRANCO, fg=MUDO, font=self.f_pq, anchor="e" if c_ else "w").grid(row=0, column=c_, sticky="e" if c_ else "w", padx=4)
        g.columnconfigure(0, weight=1)
        self.pg_qtd, self.pg_val = {}, {}
        for r, nota in enumerate(self.NOTAS_PAG, start=1):
            tk.Label(g, text="Dinheiro", bg=BRANCO, fg=PRETO, font=self.f_txt).grid(row=r, column=0, sticky="w", padx=4)
            tk.Label(g, text=f"R$ {nota},00", bg=BRANCO, fg=PRETO, font=self.f_txt).grid(row=r, column=1, sticky="e", padx=4)
            v = tk.StringVar()
            tk.Entry(g, textvariable=v, width=6, font=self.f_txt, bd=0, bg=CAMPO, highlightthickness=0, justify="center",
                     insertbackground=PRETO, validate="key", validatecommand=vnum).grid(row=r, column=2, padx=4, pady=1, ipady=1)
            v.trace_add("write", M(lambda *a, k=nota: self._mudou_nota_pag(k)))
            self.pg_qtd[nota] = v
            lv = tk.Label(g, text="–", bg=BRANCO, fg=PRETO, font=self.f_txt, width=11, anchor="e")
            lv.grid(row=r, column=3, sticky="e", padx=4)
            self.pg_val[nota] = lv
        linha_out = tk.Frame(dir_, bg=BRANCO)
        linha_out.pack(fill="x", pady=(8, 2))
        tk.Label(linha_out, text="Cheques e outros pagamentos", bg=BRANCO, fg=MUDO, font=self.f_pq).pack(side="left")
        self.lbl_pg_chq = tk.Label(linha_out, text="", bg=BRANCO, fg=MUDO, font=self.f_pq)
        self.lbl_pg_chq.pack(side="right")
        g_ = PlanilhaGrade(dir_, self, [("Tipo", "tipo", 20), ("Pagamentos", "texto", 48), ("Valores", "valor", 32)],
                           M(lambda linhas: self._grade_pag_mudou("out", linhas)), sobra=4)
        g_.pack(fill="both", expand=True)
        self.grade_pg["out"] = g_
        self._pg_carregando = False

    # dados: cfg["pagamentos"][AAAA-MM-DD] = {"l1": [{"c","v"}], "l2": [...], "notas": {"20": 21}, "out": [{"c","v"}]}
    def pagamentos(self):
        return self.cfg.setdefault(self.PG_MODOS[getattr(self, "_pg_modo", "lot")]["chave"], {})

    @staticmethod
    def _pg_chave(data):
        d, m, a = data.split("/")
        return f"{a}-{m}-{d}"

    @staticmethod
    def _pg_data(chave):
        return f"{chave[8:10]}/{chave[5:7]}/{chave[:4]}"

    def pg_folha(self):
        data = self.v_pg_data.get()
        if not data:
            return None
        f = self.pagamentos().setdefault(self._pg_chave(data), {})
        for k in ("l1", "l2", "out"):
            f.setdefault(k, [])
        f.setdefault("notas", {})
        return f

    def _resumo_folha(self, f):
        guias = sum(float(x.get("v") or 0) for x in f.get("l2", []))     # sem o Total (Ricardo)
        pag = sum(nt * int(f.get("notas", {}).get(str(nt)) or 0) for nt in self.NOTAS_PAG)
        pag += sum(float(x.get("v") or 0) for x in f.get("out", []))
        return len(f.get("l1", [])) + len(f.get("l2", [])), guias, pag

    def abrir_relatorio_pag(self, data):
        self.v_pg_data.set(data)
        self.desenhar_pag(so_este=True)

    def _mudou_data_pag(self):
        """Data digitada no campo: troca a data do relatório aberto (ou abre o que já existe naquela data)."""
        nova, atual = self.v_pg_campo.get(), self.v_pg_data.get()
        if not re.fullmatch(r"\d{2}/\d{2}/\d{4}", nova) or nova == atual:
            return
        P = self.pagamentos()
        ch = self._pg_chave(nova)
        if ch in P:
            if messagebox.askyesno("Data do pagamento", f"Já existe um relatório de {nova}. Abrir esse relatório?", parent=self):
                self.abrir_relatorio_pag(nova)
            else:
                self.v_pg_campo.set(atual)
            return
        if not atual:
            P[ch] = {"l1": [], "l2": [], "notas": {}, "out": []}
        else:
            P[ch] = P.pop(self._pg_chave(atual))
            modo = self.PG_MODOS[getattr(self, "_pg_modo", "lot")]
            for x in self.caixa():                 # o desconto no Livro Caixa acompanha a nova data
                if x.get("ref") == f"{modo['ref']}:{self._pg_chave(atual)}":
                    x["ref"] = f"{modo['ref']}:{ch}"
                    x["desc"] = f"Pagamento de guias ({modo['nome']}) – venc. {nova}"
        self.salvar()
        self.abrir_relatorio_pag(nova)

    def novo_relatorio_pag(self):
        d = NovoRelatorioPag(self)
        r = d.resultado
        if not r:
            return
        P = self.pagamentos()
        ch = self._pg_chave(r["data"])
        if ch in P:
            if not messagebox.askyesno("Novo relatório", f"Já existe um relatório de {r['data']}. Abrir esse relatório?", parent=self):
                return
            self.abrir_relatorio_pag(r["data"])
            return
        novo = {"l1": [], "l2": [], "notas": {}, "out": []}
        base = P.get(r["origem"]) if r.get("origem") else None
        if base:
            for k in ("l1", "l2"):
                if r["clientes"]:
                    novo[k] = [{"c": x.get("c", ""), "v": float(x.get("v") or 0) if r["valores"] else 0.0} for x in base.get(k, [])]
            if r["pagamentos"]:
                novo["notas"] = dict(base.get("notas", {}))
                novo["out"] = [dict(x) for x in base.get("out", [])]
        P[ch] = novo
        self.salvar()
        self.abrir_relatorio_pag(r["data"])

    def abrir_relatorios_pag(self):
        if not self.pagamentos():
            messagebox.showinfo("Abrir relatórios", "Ainda não há relatórios. Clique em Novo relatório.", parent=self)
            return
        AbrirRelatoriosPag(self)

    def pdf_pagamentos(self):
        f, data = self.pg_folha(), self.v_pg_data.get()
        if f is None:
            messagebox.showinfo("Gerar PDF", "Abra ou crie um relatório primeiro.", parent=self)
            return
        banco_ = getattr(self, "_pg_modo", "lot") == "bco"
        arq = filedialog.asksaveasfilename(title="Salvar folha das guias em PDF", defaultextension=".pdf",
                                           initialfile=f"Guias {'banco' if banco_ else 'loterica'} {data.replace('/', '-')}.pdf",
                                           filetypes=[("PDF", "*.pdf")])
        if not arq:
            return
        try:
            rel.gerar_pdf_pagamentos(arq, data, f, self.NOTAS_PAG,
                                     titulo=f"Guias pagas {'no banco' if banco_ else 'na lotérica'} – vencimento em {data}")
            lanc = self.descontar_pagamentos_caixa(data, f)
            q, g_, p_ = self._resumo_folha(f)
            self.registrar(f"gerou o PDF das guias ({'banco' if banco_ else 'lotérica'})", f"Pagamentos (guias) {data}",
                           {"total guias": round(g_, 2), "total pagamentos": round(p_, 2), "descontado no Livro Caixa": lanc})
        except PermissionError:
            messagebox.showerror("Gerar PDF", "O arquivo está aberto em outro programa. Feche e tente de novo.", parent=self)
            return
        except Exception as e:
            messagebox.showerror("Gerar PDF", f"Não consegui gerar o PDF: {e}", parent=self)
            return
        aviso = (f"\n\nLivro Caixa: saída de R$ {n.brl(lanc, False)} lançada (\"Pagamento de guias – venc. {data}\")."
                 if lanc else "")
        if messagebox.askyesno("Pronto", f"PDF salvo.{aviso}\n\nQuer abrir o PDF agora para imprimir?", parent=self):
            try:
                if sys.platform == "win32":
                    os.startfile(arq)
                else:
                    subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", arq])
            except Exception:
                pass

    def descontar_pagamentos_caixa(self, data, f):
        """Ao gerar o PDF da folha, lança no Livro Caixa a saída do Total Pagamentos (dinheiro + cheques + outros).
        Se o PDF daquela data for gerado de novo, o mesmo lançamento é atualizado (não duplica)."""
        import datetime
        total = sum(nt * int(f.get("notas", {}).get(str(nt)) or 0) for nt in self.NOTAS_PAG)
        total += sum(float(x.get("v") or 0) for x in f.get("out", []))
        total = round(total, 2)
        modo = self.PG_MODOS[getattr(self, "_pg_modo", "lot")]
        ref = f"{modo['ref']}:{self._pg_chave(data)}"
        desc = f"Pagamento de guias ({modo['nome']}) – venc. {data}"
        lst = self.caixa()
        existente = next((x for x in lst if x.get("ref") == ref), None)
        if existente:
            if total:
                existente.update(sai=total, ent=0.0, desc=desc)
            else:
                lst.remove(existente)
        elif total:
            lst.append({"data": datetime.date.today().strftime("%d/%m/%Y"), "desc": desc,
                        "ent": 0.0, "sai": total, "ref": ref})
        self.salvar()
        self.desenhar_caixa()
        return total

    def excluir_data_pag(self):
        data = self.v_pg_data.get()
        if not data or not messagebox.askyesno("Excluir data", f"Excluir a folha de {data}? (Fica guardada no histórico e nos backups.)",
                                               parent=self):
            return
        self.pagamentos().pop(self._pg_chave(data), None)
        self.salvar()
        self.v_pg_data.set("")
        self.desenhar_pag(so_este=True)

    def _grade_pag_mudou(self, lst, linhas):
        """Grava o que foi digitado na grade (só as linhas preenchidas)."""
        f = self.pg_folha()
        if f is None:
            if not linhas:
                return
            import datetime
            hoje = datetime.date.today().strftime("%d/%m/%Y")
            self.pagamentos().setdefault(self._pg_chave(hoje), {"l1": [], "l2": [], "notas": {}, "out": []})
            self.v_pg_data.set(hoje)
            self.v_pg_campo.set(hoje)
            self.lbl_pg_vazio.configure(text="")
            f = self.pg_folha()
        novo = []
        for vals in linhas:
            if lst == "out":
                t, c, v = vals
                novo.append({"t": "cheque" if t == "Cheque" else "outro", "c": c, "v": self._valor(v) if v else 0.0})
            else:
                c, v = vals
                novo.append({"c": c, "v": self._valor(v) if v else 0.0})
        if novo != f[lst]:
            f[lst] = novo
            self.salvar()
        self._totais_pag()

    def _mudou_nota_pag(self, nota):
        if self._pg_carregando:
            return
        f = self.pg_folha()
        if f is None:
            return
        q = self.pg_qtd[nota].get()
        if q and int(q):
            f["notas"][str(nota)] = int(q)
        else:
            f["notas"].pop(str(nota), None)
        self.salvar()
        self._totais_pag()

    def _totais_pag(self):
        f = self.pg_folha() or {"l1": [], "l2": [], "notas": {}, "out": []}
        tg = 0.0
        for lst in ("l1", "l2"):
            t = sum(float(x.get("v") or 0) for x in f[lst])
            self.lbl_pg_tot[lst].configure(text=f"R$ {n.brl(t, False)}")
            if lst == "l2":            # o Total (Ricardo) não se mistura com o total normal
                tg += t
        tp = 0.0
        for nota in self.NOTAS_PAG:
            v = nota * int(f["notas"].get(str(nota)) or 0)
            self.pg_val[nota].configure(text=f"R$ {n.brl(v, False)}" if v else "–")
            tp += v
        chq = sum(float(x.get("v") or 0) for x in f["out"] if x.get("t") == "cheque")
        outros = sum(float(x.get("v") or 0) for x in f["out"] if x.get("t") != "cheque")
        tp += chq + outros
        self.lbl_pg_chq.configure(text=f"Cheques R$ {n.brl(chq, False)} · Outros R$ {n.brl(outros, False)}" if f["out"] else "")
        self.lbl_pg_res["g"].configure(text=f"R$ {n.brl(tg, False)}")
        self.lbl_pg_res["p"].configure(text=f"R$ {n.brl(tp, False)}")
        dif = round(tg - tp, 2)
        self.lbl_pg_res["d"].configure(text=("- " if dif < 0 else "") + f"R$ {n.brl(abs(dif), False)}")

    def desenhar_pag(self, so_este=False):
        """Redesenha a aba de pagamentos. Chamado de fora (nuvem, outras telas): redesenha as duas abas."""
        if not so_este:
            atual = getattr(self, "_pg_modo", "lot")
            for modo in list(self.__dict__.get("_pgw", {})):
                self._em_modo(modo, self.desenhar_pag, True)
            self._pg_modo = atual
            return
        if "e_pg_data" not in self.__dict__.get("_pgw", {}).get(getattr(self, "_pg_modo", "lot"), {}):
            return
        datas = [self._pg_data(k) for k in sorted(self.pagamentos(), reverse=True)]
        if self.v_pg_data.get() not in datas:
            self.v_pg_data.set(datas[0] if datas else "")
        self.v_pg_campo.set(self.v_pg_data.get() or self.MOLDE_DATA)
        self.lbl_pg_vazio.configure(text="" if datas else "Clique em Novo relatório.")
        f = self.pg_folha()
        for lst, g_ in self.grade_pg.items():
            linhas = []
            for x in (f or {}).get(lst, []):
                v = float(x.get("v") or 0)
                vt = n.brl(v, False) if v else ""
                linhas.append([("Cheque" if x.get("t") == "cheque" else "Outro"), x.get("c", ""), vt] if lst == "out" else [x.get("c", ""), vt])
            g_.carregar(linhas)
        self._pg_carregando = True
        for nota in self.NOTAS_PAG:
            q = (f or {}).get("notas", {}).get(str(nota))
            self.pg_qtd[nota].set(str(q) if q else "")
        self._pg_carregando = False
        self._totais_pag()

    LIVROS = {"car": ("Cartão", "Lançamentos do cartão de crédito do escritório no mês (o que foi comprado em cada fatura)."),
              "cxa": ("Caixa", "Livro caixa do dinheiro em espécie do escritório no mês. Valor positivo = entrada, negativo = saída.")}

    def _aba_livro(self, f, tipo):
        nome, dica = self.LIVROS[tipo]
        self._dica(f, dica + " Duplo clique na Data, Descrição ou Valor para digitar; clique na Categoria para escolher. "
                             "Esses lançamentos ficam guardados por mês e não entram no DRE do extrato.")
        bar = self._barra(f)
        Botao(bar, "Novo lançamento", lambda: self.novo_livro(tipo), "preto", self.f_semi).pack(side="left")
        Botao(bar, "Excluir", lambda: self.excluir_livro(tipo), "contorno", self.f_med).pack(side="left", padx=8)
        if not hasattr(self, "lbl_livro"):
            self.lbl_livro, self.tv_livro, self.ed_livro = {}, {}, {}
        self.lbl_livro[tipo] = tk.Label(bar, text="", bg=BRANCO, fg=PRETO, font=self.f_h2)
        self.lbl_livro[tipo].pack(side="right")
        fr, tv = self._tree(f, ("Data", "Descrição", "Categoria", "Valor"), (110, 520, 280, 140))
        fr.pack(fill="both", expand=True)
        self.tv_livro[tipo] = tv
        self.ed_livro[tipo] = EditorCelulas(tv, {0: ("entry", None), 1: ("entry", None), 2: ("menu", self.cat_nomes),
                                                 3: ("entry", None)}, lambda i, c, v, t=tipo: self._salvar_livro(t, i, c, v), self.f_txt)
        tv.bind("<Delete>", lambda e, t=tipo: self.excluir_livro(t))

    # ------------------------------------------------------------ caixa (dinheiro em espécie)
    @staticmethod
    def _so_numeros(novo):
        """Validação dos campos de valor: só números, vírgula e ponto."""
        return re.fullmatch(r"[\d.,]*", novo) is not None

    @staticmethod
    def _valor(txt):
        txt = (txt or "").strip()
        if not txt:
            return 0.0
        return abs(n.num_br(txt) if "," in txt else float(txt.replace(".", "") if txt.count(".") > 1 else txt))

    def _mes_anterior(self, chave):
        a, m = int(chave[:4]), int(chave[5:])
        a, m = (a - 1, 12) if m == 1 else (a, m - 1)
        return f"{a}-{m:02d}"

    def caixa(self, chave=None):
        """Lançamentos do caixa do mês. O 1º é SEMPRE o SALDO (inicial), trazido do fim do mês anterior."""
        chave = chave or self.chave_mes()
        livros = self.cfg.setdefault("livros", {}).setdefault("cxa", {})
        lst = livros.setdefault(chave, [])
        if lst and "tipo" not in lst[0]:   # formato antigo (valor único) -> entrada/saída
            lst[:] = [{"data": x.get("data", ""), "desc": x.get("desc", ""), "ent": max(float(x.get("v") or 0), 0),
                       "sai": -min(float(x.get("v") or 0), 0)} for x in lst]
        ant = livros.get(self._mes_anterior(chave))
        inicial = self.saldo_caixa(ant)[-1] if ant else 0.0
        if not lst or lst[0].get("tipo") != "saldo":
            lst.insert(0, {"tipo": "saldo", "data": f"01/{chave[5:]}/{chave[:4]}", "desc": "SALDO", "saldo": inicial, "auto": True})
        elif lst[0].get("auto"):      # saldo ainda não conferido à mão: acompanha o fim do mês anterior
            lst[0]["saldo"] = inicial
        if any(x.get("tipo") == "saldo" for x in lst[1:]):   # SALDO repetido (vindo de dois PCs): fica só o 1º
            lst[1:] = [x for x in lst[1:] if x.get("tipo") != "saldo"]
        return lst

    @staticmethod
    def saldo_caixa(lst):
        """Saldo linha a linha: parte do SALDO e soma entradas / subtrai saídas."""
        saldos, s_ = [], 0.0
        for x in lst:
            if x.get("tipo") == "saldo":
                s_ = float(x.get("saldo") or 0)
            else:
                s_ += float(x.get("ent") or 0) - float(x.get("sai") or 0)
            saldos.append(round(s_, 2))
        return saldos or [0.0]

    def _aba_caixa(self, f):
        corpo = tk.Frame(f, bg=BRANCO)
        corpo.pack(fill="both", expand=True)
        chq = tk.Frame(corpo, bg=BRANCO, width=212)          # coluna dos cheques, à direita, na altura toda
        chq.pack(side="right", fill="y", padx=(18, 0))
        chq.pack_propagate(False)
        dir_ = tk.Frame(corpo, bg=BRANCO, width=350)
        dir_.pack(side="right", fill="y", padx=(18, 0))
        dir_.pack_propagate(False)
        self._painel_contagem(dir_, chq)
        f = tk.Frame(corpo, bg=BRANCO)
        f.pack(side="left", fill="both", expand=True)
        form = tk.Frame(f, bg=CAMPO, padx=14, pady=10)
        form.pack(fill="x", pady=(0, 12))
        vnum = (self.register(self._so_numeros), "%P")
        self.cx_vars = {}
        for i, (rot, k, larg, num) in enumerate((("Data", "data", 11, False), ("Discriminativo", "desc", 26, False),
                                                 ("Valor de entrada", "ent", 12, True), ("Valor de saída", "sai", 12, True))):
            tk.Label(form, text=rot, bg=CAMPO, fg=MUDO, font=self.f_pq).grid(row=0, column=i, sticky="w", padx=(0, 10))
            v = tk.StringVar()
            e = tk.Entry(form, textvariable=v, width=larg, font=self.f_txt, bd=0, relief="flat", bg=BRANCO,
                         highlightthickness=0, insertbackground=PRETO, justify="right" if num else "left")
            if num:
                e.configure(validate="key", validatecommand=vnum)
            e.grid(row=1, column=i, sticky="we", padx=(0, 10), ipady=7)
            e.bind("<Return>", lambda ev: self.lancar_caixa())
            self.cx_vars[k] = v
            if k == "data":
                self.cx_data = e
                self.mascara_data(e, v)
            if k == "desc":
                self.cx_desc = e
        Botao(form, "Lançar", self.lancar_caixa, "preto", self.f_semi).grid(row=1, column=4, sticky="w")
        form.columnconfigure(1, weight=1)
        bar = self._barra(f)
        Botao(bar, "Excluir lançamento", self.excluir_caixa, "contorno", self.f_med).pack(side="left")
        self.lbl_caixa = tk.Label(bar, text="", bg=BRANCO, fg=PRETO, font=self.f_semi)
        self.lbl_caixa.pack(side="right")
        fr, self.tv_caixa = self._tree(f, ("Data", "Discriminativo", "Entrada", "Saída", "Saldo"), (92, 180, 95, 95, 105),
                                       num=("Entrada", "Saída", "Saldo"))
        fr.pack(fill="both", expand=True)
        self.tv_caixa.tag_configure("saldo", background=CLARO, font=self.f_semi)
        self.ed_caixa = EditorCelulas(self.tv_caixa, {0: ("entry", None), 1: ("entry", None), 2: ("entry", None),
                                                      3: ("entry", None), 4: ("entry", None)}, self._salvar_caixa, self.f_txt)
        self.tv_caixa.bind("<Delete>", lambda e: self.excluir_caixa())
        # valores de saída em vermelho (a tabela não colore uma célula só: pinta por cima da coluna Saída)
        self._saidas_lbl = []
        for ev in ("<Configure>", "<<TreeviewSelect>>", "<ButtonRelease-1>", "<KeyRelease>"):
            self.tv_caixa.bind(ev, lambda e: self.after_idle(self._pintar_saidas), add="+")
        for ev in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            self.tv_caixa.bind(ev, lambda e: self.after(15, self._pintar_saidas), add="+")

    CEDULAS = (2, 5, 10, 20, 50, 100, 200)

    def contagem(self):
        c = self.cfg.setdefault("contagem", {}).setdefault(self.chave_mes(), {})
        c.setdefault("cedulas", {})
        c.setdefault("cheques", [])
        return c

    def _painel_contagem(self, p, pc=None):
        vnum = (self.register(lambda v: re.fullmatch(r"\d*", v) is not None), "%P")   # quantidade: só números inteiros
        vval = (self.register(self._so_numeros), "%P")
        # ---- cédulas ----
        tk.Label(p, text="Contagem de cédulas", bg=BRANCO, fg=DOURADO, font=self.f_semi).pack(anchor="w")
        g = tk.Frame(p, bg=BRANCO)
        g.pack(fill="x", pady=(4, 0))
        for c_, t_ in enumerate(("Cédula", "Quantidade", "Total")):
            tk.Label(g, text=t_, bg=BRANCO, fg=MUDO, font=self.f_pq, anchor="e" if c_ else "w").grid(row=0, column=c_, sticky="we", padx=4)
        g.columnconfigure((0, 1, 2), weight=1)
        self.ced_vars, self.ced_tot = {}, {}
        for r, ced in enumerate(self.CEDULAS, start=1):
            tk.Label(g, text=f"R$ {ced},00", bg=BRANCO, fg=PRETO, font=self.f_txt, anchor="w").grid(row=r, column=0, sticky="w", padx=4, pady=1)
            v = tk.StringVar()
            q = tk.Frame(g, bg=BRANCO)                     # [-] quantidade [+]
            q.grid(row=r, column=1, sticky="e", padx=4, pady=1)
            for lado, sinal in (("left", -1), ("right", 1)):
                b = tk.Label(q, text="−" if sinal < 0 else "+", bg=BRANCO, fg=PRETO, font=self.f_semi, width=2, cursor="hand2")
                b.pack(side=lado)
                b.bind("<Button-1>", lambda ev, k=ced, sg=sinal, w=b: self.escolher_notas(k, sg, w))
                b.bind("<Enter>", lambda ev, w=b: w.configure(fg=DOURADO))
                b.bind("<Leave>", lambda ev, w=b: w.configure(fg=PRETO))
            e = tk.Entry(q, textvariable=v, width=6, font=self.f_txt, bd=0, relief="flat", bg=CAMPO, highlightthickness=0,
                         insertbackground=PRETO, justify="center", validate="key", validatecommand=vnum)
            e.pack(side="left", padx=2, ipady=1)
            v.trace_add("write", lambda *a, k=ced: self._mudou_cedula(k))
            self.ced_vars[ced] = v
            lt = tk.Label(g, text="", bg=BRANCO, fg=PRETO, font=self.f_txt, anchor="e")
            lt.grid(row=r, column=2, sticky="e", padx=4)
            self.ced_tot[ced] = lt
        res = tk.Frame(p, bg=CLARO, padx=10, pady=6)
        res.pack(fill="x", pady=(6, 0))
        res.columnconfigure(1, weight=1)
        self.lbl_notas, self.lbl_livro_cx, self.lbl_dif = (tk.Label(res, bg=CLARO, font=f, anchor="e")
                                                           for f in (self.f_semi, self.f_txt, self.f_semi))
        for r, (rot, lb) in enumerate((("Total em notas + cheques", self.lbl_notas), ("Saldo do livro caixa", self.lbl_livro_cx),
                                       ("Diferença", self.lbl_dif))):
            tk.Label(res, text=rot, bg=CLARO, fg=PRETO, font=self.f_semi if r != 1 else self.f_txt).grid(row=r, column=0, sticky="w")
            lb.grid(row=r, column=1, sticky="e")
        # ---- cheques (coluna própria) ----
        pc = pc or p
        tk.Label(pc, text="Cheques", bg=BRANCO, fg=DOURADO, font=self.f_semi).pack(anchor="w")
        fc = tk.Frame(pc, bg=BRANCO)
        fc.pack(fill="x", pady=(4, 0))
        self.chq_data, self.chq_valor = tk.StringVar(), tk.StringVar()
        for c_, (rot, var, val) in enumerate((("Data", self.chq_data, None), ("Valor", self.chq_valor, vval))):
            fc.columnconfigure(c_, weight=1, uniform="ch")
            tk.Label(fc, text=rot, bg=BRANCO, fg=MUDO, font=self.f_pq).grid(row=0, column=c_, sticky="w", padx=(0 if c_ == 0 else 6, 0))
            e = tk.Entry(fc, textvariable=var, width=10, font=self.f_txt, bd=0, relief="flat", bg=CAMPO,
                         highlightthickness=0, insertbackground=PRETO, justify="right" if val else "left")
            if val:
                e.configure(validate="key", validatecommand=val)
            e.grid(row=1, column=c_, sticky="we", padx=(0 if c_ == 0 else 6, 0), ipady=4)
            e.bind("<Return>", lambda ev: self.adicionar_cheque())
            if var is self.chq_data:
                self.mascara_data(e, var)
        bts = tk.Frame(pc, bg=BRANCO)
        bts.pack(fill="x", pady=(6, 0))
        Botao(bts, "Adicionar", self.adicionar_cheque, "preto", self.f_semi, padx=12, pady=6).pack(side="left")
        Botao(bts, "Excluir", self.excluir_cheque, "texto", self.f_med, padx=8, pady=6).pack(side="left")
        tc = tk.Frame(pc, bg=CLARO, padx=10, pady=6)
        tc.pack(side="bottom", fill="x", pady=(6, 0))
        tk.Label(tc, text="Total de cheques", bg=CLARO, fg=PRETO, font=self.f_semi).pack(anchor="w")
        self.lbl_chq = tk.Label(tc, text="", bg=CLARO, fg=PRETO, font=self.f_semi)
        self.lbl_chq.pack(anchor="e")
        fr, self.tv_chq = self._tree(pc, ("Data", "Valor"), (100, 100), num=("Valor",))
        self.tv_chq.configure(style="Comp.Treeview", show="tree")
        self.tv_chq.column("#0", width=0, stretch=False)
        fr.pack(fill="both", expand=True, pady=(8, 0))
        self.tv_chq.bind("<Delete>", lambda e: self.excluir_cheque())
        self._carregando_contagem = False

    def escolher_notas(self, ced, sinal, widget):
        """Popup (sem janela do Windows) para escolher quantas notas somar (+) ou tirar (−) daquela cédula."""
        if getattr(self, "_pop_notas", None) is not None and self._pop_notas.winfo_exists():
            self._pop_notas.destroy()
        atual = int(self.ced_vars[ced].get() or 0)
        top = tk.Toplevel(self)
        self._pop_notas = top
        top.overrideredirect(True)
        top.configure(bg="#D9D4CF")                       # contorno fino
        corpo = tk.Frame(top, bg=BRANCO, padx=22, pady=16)
        corpo.pack(padx=1, pady=1)
        cab = tk.Frame(corpo, bg=BRANCO)
        cab.pack(fill="x")
        tk.Label(cab, text=f"{'Adicionar' if sinal > 0 else 'Tirar'} notas de R$ {ced},00", bg=BRANCO, fg=PRETO,
                 font=self.f_semi).pack(side="left")
        tk.Label(corpo, text=f"Agora: {atual} nota(s)", bg=BRANCO, fg=MUDO, font=self.f_pq).pack(anchor="w", pady=(0, 8))

        def aplicar(k):
            try:
                k = int(k or 0)
            except ValueError:
                k = 0
            if k:
                self.ced_vars[ced].set(str(max(0, atual + sinal * k)))
            top.destroy()

        linha = tk.Frame(corpo, bg=BRANCO)
        linha.pack(anchor="w", pady=(4, 0))
        tk.Label(linha, text="Quantidade:", bg=BRANCO, fg=MUDO, font=self.f_pq).pack(side="left")
        qtd = tk.StringVar()
        e = tk.Entry(linha, textvariable=qtd, width=6, font=self.f_txt, bd=0, bg=CAMPO, highlightthickness=0, justify="center",
                     validate="key", validatecommand=(self.register(lambda v: re.fullmatch(r"\d*", v) is not None), "%P"))
        e.pack(side="left", padx=8, ipady=4)
        Botao(linha, "OK", lambda: aplicar(qtd.get()), "preto", self.f_semi, padx=14, pady=4).pack(side="left")
        top.update_idletasks()   # abre bem no meio da janela do app
        x = self.winfo_rootx() + (self.winfo_width() - top.winfo_reqwidth()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - top.winfo_reqheight()) // 2
        top.geometry(f"+{x}+{y}")
        top.lift()
        e.focus_force()
        top.bind("<Return>", lambda ev: aplicar(qtd.get()))
        top.bind("<Escape>", lambda ev: top.destroy())

        def fora(ev):                                     # clicar fora fecha o popup
            if not top.winfo_exists():
                return
            if not (top.winfo_rootx() <= ev.x_root <= top.winfo_rootx() + top.winfo_width()
                    and top.winfo_rooty() <= ev.y_root <= top.winfo_rooty() + top.winfo_height()):
                top.destroy()
        top.bind("<Button-1>", fora, add="+")
        try:
            top.grab_set()
        except tk.TclError:
            pass

    def _mudou_cedula(self, ced):
        if self._carregando_contagem:
            return
        q = self.ced_vars[ced].get()
        self.contagem()["cedulas"][str(ced)] = int(q) if q else 0
        self.salvar()
        self._totais_contagem()

    def _totais_contagem(self):
        c = self.contagem()
        notas = 0.0
        for ced in self.CEDULAS:
            q = int(c["cedulas"].get(str(ced)) or 0)
            notas += q * ced
            self.ced_tot[ced].configure(text=f"R$ {n.brl(q * ced, False)}" if q else "–")
        notas += sum(float(ch["v"]) for ch in c["cheques"])     # cheques somam com as notas
        livro = self.saldo_caixa(self.caixa())[-1]
        dif = round(notas - livro, 2)
        self.lbl_notas.configure(text=f"R$ {n.brl(notas, False)}", fg=PRETO)
        self.lbl_livro_cx.configure(text=f"R$ {n.brl(livro)}", fg=PRETO)
        if abs(dif) < 0.005:
            self.lbl_dif.configure(text="R$ 0,00  ·  confere", fg="#2E7D32")
        else:
            self.lbl_dif.configure(text=f"R$ {n.brl(dif)}  ·  {'sobra' if dif > 0 else 'falta'}", fg="#B3261E")

    def desenhar_contagem(self):
        c = self.contagem()
        self._carregando_contagem = True
        for ced, v in self.ced_vars.items():
            q = c["cedulas"].get(str(ced)) or 0
            v.set(str(q) if q else "")
        self._carregando_contagem = False
        self._totais_contagem()
        self.tv_chq.delete(*self.tv_chq.get_children())
        c["cheques"].sort(key=lambda ch: n._data_ord(ch.get("data", "")))
        tot = 0.0
        for i, ch in enumerate(c["cheques"]):
            tot += float(ch["v"])
            self.tv_chq.insert("", "end", iid=str(i), values=(ch["data"], n.brl(float(ch["v"]), False)),
                               tags=("par",) if i % 2 else ())
        self.lbl_chq.configure(text=f"R$ {n.brl(tot, False)}  ·  {len(c['cheques'])} cheque(s)")

    MOLDE_DATA = "__/__/____"

    def mascara_data(self, e, var):
        """Campo de data com as barras fixas e o ano do computador já preenchido.
        Digite só dia e mês (0511 -> 05/11/2026). Para outro ano, continue digitando (05112025)."""
        import datetime
        pos = (0, 1, 3, 4, 6, 7, 8, 9)
        est = {"d": re.sub(r"\D", "", var.get())[:8]}      # números digitados pelo usuário

        def mostrar():
            d = est["d"]
            txt = list(self.MOLDE_DATA)
            for i, ch in enumerate(d[:4]):
                txt[pos[i]] = ch
            ano = d[4:] + "_" * (4 - len(d[4:])) if len(d) > 4 else str(datetime.date.today().year)
            txt[6:10] = list(ano)
            var.set("".join(txt))
            e.icursor(pos[len(d)] if len(d) < 8 else 10)

        def sincronizar(*_):         # data colocada pelo app (ex.: hoje) vira o estado do campo
            dg = re.sub(r"\D", "", var.get())
            if est.get("editando"):
                return
            if re.fullmatch(r"\d{2}/\d{2}/\d{4}", var.get()):
                est["d"] = dg
            elif not dg:
                est["d"] = ""

        def tecla(ev):
            d = est["d"]
            est["editando"] = True
            try:
                if ev.keysym == "BackSpace":
                    est["d"] = d[:-1]
                elif ev.keysym == "Delete":
                    est["d"] = ""
                elif ev.char and ev.char.isdigit():
                    completa = len(d) == 8 or (len(d) == 4 and est.get("novo"))
                    est["d"] = ("" if completa else d) + ev.char     # voltou ao campo com data completa: começa outra
                    est["novo"] = False
                elif ev.keysym in ("Tab", "ISO_Left_Tab", "Left", "Right", "Home", "End", "Shift_L", "Shift_R"):
                    return None
                else:
                    return "break"                                   # barras e letras não entram
                mostrar()
            finally:
                est["editando"] = False
            return "break"

        var.trace_add("write", sincronizar)
        e.bind("<Key>", tecla)
        def entrou(ev):
            est["novo"] = True
            e.after_idle(lambda: e.icursor(pos[len(est["d"])] if len(est["d"]) < 8 else 10))
        e.bind("<FocusIn>", entrou, add="+")
        if not re.fullmatch(r"\d{2}/\d{2}/\d{4}", var.get() or ""):
            mostrar()

    def adicionar_cheque(self):
        data, valor = self.chq_data.get().strip(), self.chq_valor.get().strip()
        if not re.fullmatch(r"\d{2}/\d{2}/\d{4}", data):
            messagebox.showwarning("Cheques", "Data inválida. Use dd/mm/aaaa.", parent=self)
            return
        try:
            v = self._valor(valor)
        except ValueError:
            v = 0
        if not v:
            messagebox.showwarning("Cheques", "Informe o valor do cheque (só números, ex.: 1.250,00).", parent=self)
            return
        self.contagem()["cheques"].append({"data": data, "v": v})
        self.chq_valor.set("")
        self.salvar()
        self.desenhar_contagem()

    def excluir_cheque(self):
        s_ = self.tv_chq.selection()
        if s_:
            del self.contagem()["cheques"][int(s_[0])]
            self.salvar()
            self.desenhar_contagem()

    def desenhar_caixa(self):
        import datetime
        self._ordenar_caixa(self.caixa())
        self.ed_caixa.fechar()
        lst = self.caixa()
        saldos = self.saldo_caixa(lst)
        topo = self.tv_caixa.yview()[0]
        self.tv_caixa.delete(*self.tv_caixa.get_children())
        ent = sai = 0.0
        for i, (x, sd) in enumerate(zip(lst, saldos)):
            if x.get("tipo") == "saldo":
                vals, tags = (x["data"], "SALDO", "", "", n.brl(sd)), ("saldo",)
            else:
                e_, s_ = float(x.get("ent") or 0), float(x.get("sai") or 0)
                ent, sai = ent + e_, sai + s_
                vals = (x["data"], x["desc"], n.brl(e_, False) if e_ else "", n.brl(s_, False) if s_ else "", n.brl(sd))
                tags = ("par",) if i % 2 == 0 else ()
            self.tv_caixa.insert("", "end", iid=str(i), values=vals, tags=tags)
        _, mes = n.mes_dos_extratos(self.extratos)
        self.lbl_caixa.configure(text=f"Entradas R$ {n.brl(ent, False)}  ·  saídas R$ {n.brl(sai, False)}  ·  "
                                      f"saldo R$ {n.brl(saldos[-1])}")
        self.desenhar_contagem()
        if not re.sub(r"\D", "", self.cx_vars["data"].get()):
            self.cx_vars["data"].set(datetime.date.today().strftime("%d/%m/%Y"))
        self.tv_caixa.yview_moveto(topo)
        self.after_idle(self._pintar_saidas)

    def _pintar_saidas(self):
        tv = self.tv_caixa
        for l in self._saidas_lbl:
            l.destroy()
        self._saidas_lbl = []
        if not tv.winfo_ismapped():
            return
        sel = set(tv.selection())
        for iid in tv.get_children():
            v = tv.set(iid, "Saída")
            caixa = tv.bbox(iid, "Saída") if v else None
            if not caixa:
                continue
            x, y, w, h = caixa
            tags = tv.item(iid, "tags")
            fundo = SELEC if iid in sel else (CLARO if "saldo" in tags else (ZEBRA if "par" in tags else BRANCO))
            l = tk.Label(tv, text=v, fg="#C62828", bg=fundo, font=self.f_txt, anchor="e", padx=6, bd=0)
            l.place(x=x, y=y + 1, width=w, height=h - 2)
            l.bind("<Button-1>", lambda e, i=iid: (tv.selection_set(i), tv.focus(i), self.after_idle(self._pintar_saidas)))
            l.bind("<Double-1>", lambda e, i=iid: self.ed_caixa.abrir(i, 3))
            for ev in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
                l.bind(ev, lambda e: (tv.yview_scroll(-1 if (getattr(e, "delta", 0) > 0 or e.num == 4) else 1, "units"),
                                      self.after(15, self._pintar_saidas)))
            self._saidas_lbl.append(l)

    def lancar_caixa(self):
        v = {k: var.get().strip() for k, var in self.cx_vars.items()}
        try:
            ent, sai = self._valor(v["ent"]), self._valor(v["sai"])
        except ValueError:
            messagebox.showwarning("Caixa", "Valor inválido. Use só números, ex.: 1.250,00", parent=self)
            return
        if not v["desc"]:
            messagebox.showwarning("Caixa", "Preencha o discriminativo.", parent=self)
            self.cx_desc.focus_set()
            return
        if not ent and not sai:
            messagebox.showwarning("Caixa", "Informe o valor de entrada ou de saída.", parent=self)
            return
        if not re.fullmatch(r"\d{2}/\d{2}/\d{4}", v["data"]):
            messagebox.showwarning("Caixa", "Data inválida. Use dd/mm/aaaa.", parent=self)
            return
        self.caixa().append({"data": v["data"], "desc": v["desc"], "ent": ent, "sai": sai})
        for k in ("desc", "ent", "sai"):
            self.cx_vars[k].set("")
        self.salvar()
        self.desenhar_caixa()
        self.tv_caixa.yview_moveto(1.0)
        self.cx_desc.focus_set()

    @staticmethod
    def _ordenar_caixa(lst):
        """SALDO sempre primeiro; os demais em ordem crescente de data (mesma data: ordem em que foram lançados)."""
        if not lst:
            return
        cab = [x for x in lst[:1] if x.get("tipo") == "saldo"]
        resto = sorted(lst[len(cab):], key=lambda x: n._data_ord(x.get("data", "")))
        lst[:] = cab + resto

    def excluir_caixa(self):
        s_ = self.tv_caixa.selection()
        if not s_:
            return
        i = int(s_[0])
        if i == 0:
            messagebox.showinfo("Caixa", "O SALDO é o primeiro lançamento obrigatório do mês e não pode ser excluído. "
                                         "Dê duplo clique no valor para corrigir.", parent=self)
            return
        del self.caixa()[i]
        self.salvar()
        self.desenhar_caixa()

    def _salvar_caixa(self, iid, ci, valor):
        self.after_idle(self._pintar_saidas)
        i = int(iid)
        x = self.caixa()[i]
        if x.get("tipo") == "saldo":
            if ci == 0 and re.fullmatch(r"\d{2}/\d{2}/\d{4}", valor.strip()):
                x["data"] = valor.strip()
            elif ci == 4:
                txt = valor.replace("R$", "").replace("(", "-").replace(")", "").strip()
                neg = txt.startswith("-")
                try:
                    x["saldo"] = -self._valor(txt.lstrip("-")) if neg else self._valor(txt)
                    x["auto"] = False
                except ValueError:
                    messagebox.showwarning("Caixa", "Saldo inválido.", parent=self)
            else:
                messagebox.showinfo("Caixa", "Na linha do SALDO só dá para alterar a data e o valor do saldo.", parent=self)
                return iid
        else:
            if ci == 0:
                if not re.fullmatch(r"\d{2}/\d{2}/\d{4}", valor.strip()):
                    messagebox.showwarning("Caixa", "Data inválida. Use dd/mm/aaaa.", parent=self)
                    return iid
                x["data"] = valor.strip()
            elif ci == 1:
                x["desc"] = valor.strip() or x["desc"]
            elif ci in (2, 3):
                if not self._so_numeros(valor.strip()):
                    messagebox.showwarning("Caixa", "Use só números, ex.: 1.250,00", parent=self)
                    return iid
                x["ent" if ci == 2 else "sai"] = self._valor(valor)
            else:
                messagebox.showinfo("Caixa", "O saldo é calculado sozinho a partir do último saldo.", parent=self)
                return iid
        self.salvar()
        self.desenhar_caixa()
        return iid

    def chave_mes(self):
        chave, _ = n.mes_dos_extratos(self.extratos)
        if chave:
            return chave
        import datetime
        return datetime.date.today().strftime("%Y-%m")

    def livro(self, tipo):
        return self.cfg.setdefault("livros", {}).setdefault(tipo, {}).setdefault(self.chave_mes(), [])

    def desenhar_livro(self, tipo):
        tv = self.tv_livro[tipo]
        self.ed_livro[tipo].fechar()
        topo = tv.yview()[0]
        tv.delete(*tv.get_children())
        ent = sai = 0.0
        for i, x in enumerate(self.livro(tipo)):
            v = float(x.get("v") or 0)
            ent, sai = ent + max(v, 0), sai + min(v, 0)
            tv.insert("", "end", iid=str(i), values=(x.get("data", ""), x.get("desc", ""), self.cat_nome(x.get("cat", "adm")),
                                                     n.brl(v)), tags=("par",) if i % 2 else ())
        _, mes = n.mes_dos_extratos(self.extratos)
        mes = mes or self.chave_mes()
        if tipo == "cxa":
            self.lbl_livro[tipo].configure(text=f"{mes}  ·  entradas R$ {n.brl(ent)}  ·  saídas R$ {n.brl(-sai)}  ·  saldo R$ {n.brl(ent + sai)}")
        else:
            self.lbl_livro[tipo].configure(text=f"{mes}  ·  total R$ {n.brl(ent + sai)}")
        tv.yview_moveto(topo)

    def novo_livro(self, tipo):
        import datetime
        self.livro(tipo).append({"data": datetime.date.today().strftime("%d/%m/%Y"), "desc": "", "cat": "adm",
                                 "v": -0.0 if tipo == "car" else 0.0})
        self.salvar()
        self.desenhar_livro(tipo)
        iid = str(len(self.livro(tipo)) - 1)
        self.tv_livro[tipo].selection_set(iid)
        self.after(50, lambda: self.ed_livro[tipo].abrir(iid, 1))

    def excluir_livro(self, tipo):
        s_ = self.tv_livro[tipo].selection()
        if s_:
            del self.livro(tipo)[int(s_[0])]
            self.salvar()
            self.desenhar_livro(tipo)

    def _salvar_livro(self, tipo, iid, ci, valor):
        x = self.livro(tipo)[int(iid)]
        if ci == 0:
            x["data"] = valor.strip()
        elif ci == 1:
            x["desc"] = valor.strip()
        elif ci == 2:
            x["cat"] = self.cat_id(valor) or x.get("cat", "adm")
        else:
            try:
                v = n.num_br(valor) if "," in valor else float(valor or 0)
            except ValueError:
                messagebox.showwarning(self.LIVROS[tipo][0], "Valor inválido. Use o formato 1.234,56 (negativo para saída).", parent=self)
                return iid
            if tipo == "car" and v > 0:
                v = -v  # cartão é sempre gasto
            x["v"] = v
        self.salvar()
        self.desenhar_livro(tipo)
        return iid

    # ------------------------------------------------------------ cartão de crédito
    def cartao_mes(self):
        return self.cfg.setdefault("cartao", {}).get(self.chave_mes())

    def cartao_cats(self):
        return self.cfg.setdefault("cartao_cats", list(n.CARTAO_CATS_PADRAO))

    SEM_FUNC = "—"

    def funcionarios(self):
        """Nomes dos funcionários: os das regras de Funcionários + os criados no Cartão."""
        nomes = []
        for r in self.cfg.get("regras", []):
            c = n.mapa_categorias(self.cfg["categorias"]).get(r.get("c"))
            if c and c["g"] == "pes" and r.get("n") and r["n"] not in nomes:
                nomes.append(r["n"])
        for x in self.cfg.get("funcionarios_extra", []):
            if x not in nomes:
                nomes.append(x)
        return nomes

    def _destino_cartao(self, item):
        """(grupo do DRE, linha) de um gasto do cartão."""
        if item.get("func"):
            return "pes", item["func"]
        return n.grupo_cartao(item["cat"]), item["cat"]

    def _aplicar_cartao(self):
        """Com a fatura anexada, cada gasto do cartão entra no DRE na sua categoria (ex.: Material de escritório em
        Despesas administrativas) ou, se tiver funcionário, em Funcionários no nome dele. O débito da fatura no banco
        vira contrapartida, para o caixa continuar batendo com o saldo."""
        fat = self.cartao_mes()
        if not fat or not fat.get("itens") or not self.extratos:
            return
        total = round(sum(i["v"] for i in fat["itens"]), 2)
        for t in self.txs:
            if t["cat"] == "crt":
                t.update(cat="neu", catid="neu", catnome=n.CATS["neu"], sub="Pagamento da fatura (detalhado em Cartão)")
        datas = sorted((t["data"] for t in self.txs), key=n._data_ord)
        data = datas[-1] if datas else ""
        base = {"saldo": None, "origem": "cartão"}
        for i, x in enumerate(fat["itens"]):
            g, linha = self._destino_cartao(x)
            self.txs.append(dict(base, data=x.get("data") or data, desc=f"Cartão – {x['desc']}", valor=x["v"], k=f"cartao|{i}",
                                 cat=g, catid=g, catnome=self.cat_nome(g), sub=linha))
        self.txs.append(dict(base, data=data, desc="Fatura do cartão (contrapartida dos gastos lançados no DRE)", valor=-total,
                             k="cartao|contra", cat="neu", catid="neu", catnome=n.CATS["neu"], sub="Fatura do cartão"))

    def _aba_cartao(self, f):
        self._dica(f, "Anexe o extrato (fatura) do cartão do mês. Cada gasto entra no DRE na sua categoria (ex.: Material de escritório "
                      "vai para Despesas administrativas). Clique na Categoria para trocar: o app aprende para os próximos meses. "
                      "Opcional: em Funcionário, escolha a pessoa e o gasto vai para Funcionários, no nome dela.")
        bar = self._barra(f)
        Botao(bar, "Anexar extrato do cartão", self.anexar_cartao, "preto", self.f_semi).pack(side="left")
        Botao(bar, "Excluir gasto", self.excluir_gasto_cartao, "contorno", self.f_med).pack(side="left", padx=8)
        Botao(bar, "Remover fatura do mês", self.remover_fatura, "texto", self.f_med).pack(side="left")
        self.lbl_cartao = tk.Label(bar, text="", bg=BRANCO, fg=PRETO, font=self.f_h2)
        self.lbl_cartao.pack(side="right")
        corpo = tk.Frame(f, bg=BRANCO)
        corpo.pack(fill="both", expand=True)
        dir_ = tk.Frame(corpo, bg=BRANCO, width=350)
        dir_.pack(side="right", fill="y", padx=(18, 0))
        tk.Label(dir_, text="Como entra no DRE", bg=BRANCO, fg=DOURADO, font=self.f_semi).pack(anchor="w", pady=(0, 4))
        fr, self.tv_cart_res = self._tree(dir_, ("Linha do DRE", "R$"), (220, 100))
        fr.pack(fill="both", expand=True)
        fr, self.tv_cart = self._tree(corpo, ("Data", "Descrição", "Categoria", "Funcionário", "Valor"), (70, 300, 180, 130, 100))
        fr.pack(side="left", fill="both", expand=True)
        self.ed_cart = EditorCelulas(self.tv_cart, {2: ("menu", self.cartao_cats),
                                                    3: ("menu", lambda: [self.SEM_FUNC] + self.funcionarios())},
                                     self._salvar_cat_cartao, self.f_txt,
                                     novo={2: self._nova_cat_cartao, 3: (self._novo_func_cartao, "+ Novo funcionário...")})
        self.tv_cart.bind("<Delete>", lambda e: self.excluir_gasto_cartao())

    def anexar_cartao(self):
        arq = filedialog.askopenfilename(title="Extrato (fatura) do cartão do mês",
                                         filetypes=[("Fatura do cartão", "*.pdf *.ofx *.PDF *.OFX"), ("Todos", "*.*")])
        if not arq:
            return
        try:
            itens = n.ler_cartao(arq)
        except n.DependenciaFaltando:
            verificar_dependencias(self)
            return
        except Exception as e:
            messagebox.showerror("Cartão", f"Não consegui ler o arquivo: {e}", parent=self)
            return
        if not itens:
            messagebox.showwarning("Cartão", "Não encontrei gastos nesse arquivo. Use o PDF ou OFX baixado do banco.", parent=self)
            return
        aprendidas = self.cfg.setdefault("cartao_aprendidas", {})
        for i in itens:
            i["cat"] = n.categorizar_cartao(i, aprendidas)
        chave = self.chave_mes()
        if self.cfg.setdefault("cartao", {}).get(chave) and not messagebox.askyesno(
                "Cartão", "Já existe uma fatura neste mês. Substituir pela nova?", parent=self):
            return
        self.cfg["cartao"][chave] = {"arquivo": os.path.basename(arq), "itens": itens}
        self.alterado = True
        self.salvar()
        self.recalcular()

    def remover_fatura(self):
        chave = self.chave_mes()
        if self.cfg.get("cartao", {}).get(chave) and messagebox.askyesno(
                "Cartão", "Remover a fatura do cartão deste mês? O DRE volta a usar o débito da fatura no banco.", parent=self):
            del self.cfg["cartao"][chave]
            self.salvar()
            self.recalcular()

    def excluir_gasto_cartao(self):
        s_ = self.tv_cart.selection()
        fat = self.cartao_mes()
        if s_ and fat:
            del fat["itens"][int(s_[0])]
            self.salvar()
            self.recalcular()

    def _salvar_cat_cartao(self, iid, ci, valor):
        fat = self.cartao_mes()
        item = fat["itens"][int(iid)]
        if ci == 3:                                                     # funcionário: só este gasto
            if valor == self.SEM_FUNC:
                item.pop("func", None)
            else:
                item["func"] = valor
            self.alterado = True
            self.salvar()
            self.recalcular()
            return iid
        k = n.chave_cartao(item["desc"])
        self.cfg.setdefault("cartao_aprendidas", {})[k] = valor        # aprende para os próximos meses
        for i in fat["itens"]:                                          # e aplica aos iguais desta fatura
            if n.chave_cartao(i["desc"]) == k:
                i["cat"] = valor
        self.alterado = True
        self.salvar()
        self.recalcular()
        return iid

    def _novo_func_cartao(self, iid, ci):
        dlg = Dialogo(self, "Novo funcionário", [("Nome", "nome", "entry", "", None)], botoes=("Criar",))
        nome = (dlg.resultado or {}).get("nome", "").strip()
        if not nome:
            return
        if nome not in self.funcionarios():
            self.cfg.setdefault("funcionarios_extra", []).append(nome)
        self._salvar_cat_cartao(iid, 3, nome)

    def _nova_cat_cartao(self, iid, ci):
        dlg = Dialogo(self, "Nova categoria do cartão", [("Nome", "nome", "entry", "", None)], botoes=("Criar",))
        nome = (dlg.resultado or {}).get("nome", "").strip()
        if not nome:
            return
        if nome not in self.cartao_cats():
            self.cartao_cats().append(nome)
        self._salvar_cat_cartao(iid, ci, nome)

    def desenhar_cartao(self):
        self.ed_cart.fechar()
        topo = self.tv_cart.yview()[0]
        self.tv_cart.delete(*self.tv_cart.get_children())
        self.tv_cart_res.delete(*self.tv_cart_res.get_children())
        fat = self.cartao_mes()
        if not fat or not fat.get("itens"):
            self.lbl_cartao.configure(text="Nenhuma fatura anexada neste mês")
            return
        res = {}
        for i, x in enumerate(fat["itens"]):
            g, linha = self._destino_cartao(x)
            rot = f"Funcionários – {linha}" if g == "pes" else linha
            res[rot] = res.get(rot, 0.0) + x["v"]
            self.tv_cart.insert("", "end", iid=str(i), values=(x["data"][:5], x["desc"], x["cat"], x.get("func") or self.SEM_FUNC,
                                                               n.brl(x["v"])), tags=("par",) if i % 2 else ())
        for k, (c, v) in enumerate(sorted(res.items(), key=lambda z: z[1])):
            self.tv_cart_res.insert("", "end", values=(c, n.brl(v)), tags=("par",) if k % 2 else ())
        total = sum(res.values())
        self.tv_cart_res.insert("", "end", values=("Total da fatura", n.brl(total)), tags=("tot",))
        self.lbl_cartao.configure(text=f"{len(fat['itens'])} gastos  ·  total R$ {n.brl(-total)}")
        self.tv_cart.yview_moveto(topo)

    # ------------------------------------------------------------ confrontamento de honorários
    def clientes_confronto(self):
        return self.cfg.setdefault("confronto_clientes", [dict(c) for c in n.CONFRONTO_PADRAO])

    def confrontos(self):
        return self.cfg.setdefault("confrontos", {})

    def _cliente_do(self, desc):
        return next((c for c in self.clientes_confronto() if n.confronto_combina(c["id"], desc)), None)

    def _confronto_valido(self, t):
        partes = self.confrontos().get(t["k"])
        return bool(partes) and abs(sum(float(p["v"]) for p in partes) - t["valor"]) < 0.005

    def _aplicar_confrontos(self):
        """Troca cada PIX confrontado pelas partes explicadas (honorários, reembolso de guias, etc.)."""
        mapa = n.mapa_categorias(self.cfg["categorias"])
        self._orig = {t["k"]: t for t in self.txs}
        novos = []
        for t in self.txs:
            if t["valor"] > 0 and self._confronto_valido(t):
                for i, p in enumerate(self.confrontos()[t["k"]]):
                    c = mapa.get(p["c"]) or mapa["rec"]
                    novos.append(dict(t, valor=float(p["v"]), k=f"{t['k']}#{i}", orig_k=t["k"], cat=c["g"], catid=c["id"],
                                      catnome=c["nome"], sub=p.get("d") or c["nome"], origem="confronto"))
            else:
                novos.append(t)
        self.txs = novos

    def pagamentos_confronto(self):
        """Entradas do mês dos clientes de confrontamento (cada uma com _ok = já explicada)."""
        vistos, out = set(), []
        for t in self.txs:
            k = t.get("orig_k", t["k"])
            if t["valor"] <= 0 or k in vistos or t["cat"] in ("tra", "neu"):
                continue
            cli = self._cliente_do(t["desc"])
            if not cli:
                continue
            vistos.add(k)
            orig = getattr(self, "_orig", {}).get(k, t)
            out.append(dict(orig, _cliente=cli["nome"], _ok=self._confronto_valido(orig)))
        return out

    def _txs_originais(self):
        todos = [dict(t, conta=e["conta"]) for e in self.extratos for t in e["txs"]]
        return n.classificar(todos, self.cfg["regras"], self.cfg["correcoes"], self.cfg["categorias"])

    def confronto_ok(self, acao):
        pend = [t for t in self.pagamentos_confronto() if not t["_ok"]]
        if not pend:
            return True
        lista = "\n".join(f"- {t['data']}  {t['_cliente']}  R$ {n.brl(t['valor'])}" for t in pend[:8])
        messagebox.showwarning(acao, "Não é possível continuar sem o confrontamento de honorários destes pagamentos:\n\n"
                               + lista + ("\n..." if len(pend) > 8 else "") +
                               "\n\nAbra a aba Confrontamento e explique cada valor.", parent=self)
        self.abas.selecionar("cnf")
        return False

    def _aba_confronto(self, f):
        self._dica(f, "Clientes que pagam mais de uma coisa no mesmo PIX. Cada pagamento deles precisa ser explicado "
                      "(quanto é honorário e quanto é outra coisa) antes de salvar o mês ou gerar o PDF.")
        corpo = tk.Frame(f, bg=BRANCO)
        corpo.pack(fill="both", expand=True)
        dir_ = tk.Frame(corpo, bg=BRANCO, width=420)
        dir_.pack(side="right", fill="y", padx=(20, 0))
        dir_.pack_propagate(False)
        tk.Label(dir_, text="Clientes de confrontamento", bg=BRANCO, fg=DOURADO, font=self.f_semi).pack(anchor="w")
        tk.Label(dir_, text="Identificação = nome, CPF ou CNPJ como aparece no extrato (use | para mais de um).",
                 bg=BRANCO, fg=MUDO, font=self.f_pq, wraplength=400, justify="left").pack(anchor="w", pady=(2, 6))
        b = tk.Frame(dir_, bg=BRANCO)
        b.pack(fill="x", pady=(0, 6))
        Botao(b, "Novo cliente", self.novo_cliente_confronto, "preto", self.f_semi, padx=12, pady=6).pack(side="left")
        Botao(b, "Excluir", self.excluir_cliente_confronto, "contorno", self.f_med, padx=12, pady=6).pack(side="left", padx=8)
        fr, self.tv_cli_cnf = self._tree(dir_, ("Cliente", "Identificação"), (190, 200))
        fr.pack(fill="both", expand=True)
        self.ed_cli_cnf = EditorCelulas(self.tv_cli_cnf, {0: ("entry", None), 1: ("entry", None)}, self._salvar_cliente_confronto, self.f_txt)
        esq = tk.Frame(corpo, bg=BRANCO)
        esq.pack(side="left", fill="both", expand=True)
        bar = tk.Frame(esq, bg=BRANCO)
        bar.pack(fill="x", pady=(0, 8))
        Botao(bar, "Confrontar", self.confrontar, "preto", self.f_semi).pack(side="left")
        Botao(bar, "Desfazer", self.desfazer_confronto, "contorno", self.f_med).pack(side="left", padx=8)
        self.lbl_cnf = tk.Label(bar, text="", bg=BRANCO, fg=PRETO, font=self.f_semi)
        self.lbl_cnf.pack(side="right")
        fr, self.tv_cnf = self._tree(esq, ("Data", "Cliente", "Valor recebido", "Situação"), (90, 260, 140, 200), num=("Valor recebido",))
        fr.pack(fill="both", expand=True)
        self.tv_cnf.tag_configure("pend", foreground="#B3261E")
        self.tv_cnf.tag_configure("ok", foreground="#2E7D32")
        self.tv_cnf.bind("<Double-1>", lambda e: self.confrontar())

    def desenhar_confronto(self):
        self.ed_cli_cnf.fechar()
        self.tv_cli_cnf.delete(*self.tv_cli_cnf.get_children())
        for i, c in enumerate(self.clientes_confronto()):
            self.tv_cli_cnf.insert("", "end", iid=str(i), values=(c["nome"], c["id"]), tags=("par",) if i % 2 else ())
        self.tv_cnf.delete(*self.tv_cnf.get_children())
        lst = self.pagamentos_confronto()
        mapa = n.mapa_categorias(self.cfg["categorias"])
        for t in lst:
            if t["_ok"]:
                partes = self.confrontos()[t["k"]]
                sit = "Confrontado: " + ", ".join(f"{(mapa.get(p['c']) or mapa['rec'])['nome']} {n.brl(float(p['v']), False)}"
                                                  for p in partes)
            else:
                sit = "Pendente"
            self.tv_cnf.insert("", "end", iid=t["k"], values=(t["data"][:5], t["_cliente"], n.brl(t["valor"]), sit),
                               tags=("ok",) if t["_ok"] else ("pend",))
        pend = sum(1 for t in lst if not t["_ok"])
        self.lbl_cnf.configure(text=(f"{pend} pendente(s) de {len(lst)}" if pend else
                                     (f"Tudo confrontado ({len(lst)})" if lst else "Nenhum pagamento desses clientes no mês")),
                               fg="#B3261E" if pend else "#2E7D32")
        self.abas.texto("cnf", f"Confrontamento ({pend})" if pend else "Confrontamento")

    def novo_cliente_confronto(self):
        self.clientes_confronto().append({"nome": "Novo cliente", "id": ""})
        self.salvar()
        self.desenhar_confronto()
        i = str(len(self.clientes_confronto()) - 1)
        self.tv_cli_cnf.selection_set(i)
        self.after(50, lambda: self.ed_cli_cnf.abrir(i, 0))

    def excluir_cliente_confronto(self):
        s_ = self.tv_cli_cnf.selection()
        if s_ and messagebox.askyesno("Confrontamento", f"Tirar \"{self.clientes_confronto()[int(s_[0])]['nome']}\" da lista?", parent=self):
            del self.clientes_confronto()[int(s_[0])]
            self.salvar()
            self.recalcular()

    def _salvar_cliente_confronto(self, iid, ci, valor):
        c = self.clientes_confronto()[int(iid)]
        c["nome" if ci == 0 else "id"] = valor.strip().upper() if ci == 1 else valor.strip()
        if ci == 0 and not c["id"]:
            c["id"] = valor.strip().upper()
        self.salvar()
        self.recalcular()
        return iid

    def desfazer_confronto(self):
        s_ = self.tv_cnf.selection()
        if s_ and s_[0] in self.confrontos() and messagebox.askyesno("Confrontamento", "Desfazer o confrontamento deste pagamento?", parent=self):
            del self.confrontos()[s_[0]]
            self.alterado = True
            self.salvar()
            self.recalcular()

    def confrontar(self):
        s_ = self.tv_cnf.selection()
        if not s_:
            messagebox.showinfo("Confrontamento", "Selecione um pagamento da lista.", parent=self)
            return
        t = next((x for x in self.pagamentos_confronto() if x["k"] == s_[0]), None)
        if not t:
            return
        dlg = DialogoConfronto(self, t, self.confrontos().get(t["k"]))
        if dlg.partes:
            self.confrontos()[t["k"]] = dlg.partes
            self.alterado = True
            self.salvar()
            self.recalcular()

    def _aba_lan(self, f):
        bar = self._barra(f)
        self.v_busca, self.v_cat, self.v_sem = tk.StringVar(), tk.StringVar(value="Todas as categorias"), tk.BooleanVar()
        tk.Label(bar, text="Buscar", bg=BRANCO, fg=MUDO, font=self.f_pq).pack(side="left", padx=(0, 6))
        e = tk.Entry(bar, textvariable=self.v_busca, width=36, font=self.f_txt, bd=0, relief="flat", bg=CAMPO,
                     highlightthickness=0, insertbackground=PRETO)
        e.pack(side="left", ipady=8, padx=(0, 10))
        self.cb_cat = cb = ttk.Combobox(bar, textvariable=self.v_cat, values=["Todas as categorias"], state="readonly", width=36, font=self.f_txt)
        cb.pack(side="left", padx=(0, 14))
        ttk.Checkbutton(bar, text="Só sem regra", variable=self.v_sem, command=self.desenhar_lan).pack(side="left")
        Botao(bar, "Criar regra do selecionado", self.regra_do_lan, "primario", self.f_semi).pack(side="right")
        self.v_busca.trace_add("write", lambda *a: self.desenhar_lan())
        cb.bind("<<ComboboxSelected>>", lambda e: self.desenhar_lan())
        fr, self.tv_lan = self._tree(f, ("Data", "Descrição", "Valor", "Categoria", "Linha no DRE", "Origem"), (96, 470, 120, 260, 200, 90))
        fr.pack(fill="both", expand=True)
        self.ed_lan = EditorCelulas(self.tv_lan, {3: ("menu", self.cat_nomes), 4: ("entry", None)}, self._salvar_lan, self.f_txt,
                                    novo={3: self._nova_cat_na_celula})
        self._dica(f, "Clique na Categoria para escolher outra, ou duplo clique na Linha para renomear (vale só para aquele lançamento). "
                      "Para valer nos próximos meses, selecione e clique em \"Criar regra do selecionado\".")

    def _aba_aju(self, f):
        self._dica(f, "Separe valores que entram em bloco. Ex.: um lote da lotérica tinha R$ 4.624,70 da Thomson: lance "
                      "\"Thomson (lotérica)\", 4.624,70, saindo de \"Guias de clientes\" e indo para \"Despesas administrativas\". "
                      "Os ajustes ficam guardados por período. Clique em \"Sai de\"/\"Vai para\" para escolher; duplo clique na descrição ou no valor para digitar.")
        bar = self._barra(f)
        Botao(bar, "Novo ajuste", self.novo_aju, "primario", self.f_semi).pack(side="left")
        Botao(bar, "Excluir", self.excluir_aju, "suave", self.f_med).pack(side="left", padx=8)
        fr, self.tv_aju = self._tree(f, ("Descrição", "Valor", "Sai de", "Vai para"), (380, 140, 300, 300))
        fr.pack(fill="both", expand=True)
        self.ed_aju = EditorCelulas(self.tv_aju, {0: ("entry", None), 1: ("entry", None), 2: ("menu", self.cat_nomes), 3: ("menu", self.cat_nomes)},
                                    self._salvar_aju, self.f_txt, novo={2: self._nova_cat_na_celula, 3: self._nova_cat_na_celula})
        self.tv_aju.bind("<Delete>", lambda e: self.excluir_aju())

    def _aba_reg(self, f):
        self._dica(f, "Edite direto na tabela: clique na Categoria ou no Sinal para escolher numa lista; duplo clique no Texto ou na Linha para digitar (Enter confirma, Tab vai para a próxima, Esc cancela). "
                      "A primeira regra que combinar vale. Texto = trecho da descrição (use | para várias opções). Valor exato e Origem (conta PJ ou PF) são opcionais.")
        bar = self._barra(f)
        Botao(bar, "Nova regra", self.nova_reg, "primario", self.f_semi).pack(side="left")
        for txt, cmd in (("Subir", lambda: self.mover_reg(-1)), ("Descer", lambda: self.mover_reg(1)), ("Excluir", self.excluir_reg)):
            Botao(bar, txt, cmd, "suave", self.f_med).pack(side="left", padx=(8, 0))
        for txt, cmd in (("Restaurar padrão", self.restaurar_reg), ("Importar", self.importar_reg), ("Exportar", self.exportar_reg)):
            Botao(bar, txt, cmd, "texto", self.f_med).pack(side="right", padx=(4, 0))
        self.v_busca_reg = tk.StringVar()
        e = tk.Entry(bar, textvariable=self.v_busca_reg, width=24, font=self.f_txt, bd=0, relief="flat", bg=CAMPO,
                     highlightthickness=0, insertbackground=PRETO)
        e.pack(side="right", ipady=8, padx=(0, 12))
        tk.Label(bar, text="Buscar regra", bg=BRANCO, fg=MUDO, font=self.f_pq).pack(side="right", padx=(0, 6))
        self.v_busca_reg.trace_add("write", lambda *a: self.desenhar_reg())
        fr, self.tv_reg = self._tree(f, ("Nº", "Texto", "Categoria", "Sinal", "Valor exato", "Origem", "Linha no DRE"),
                                     (50, 260, 240, 110, 110, 100, 240), num=("Nº", "Valor exato"))
        fr.pack(fill="both", expand=True)
        self.ed_reg = EditorCelulas(self.tv_reg, {1: ("entry", None), 2: ("menu", self.cat_nomes), 3: ("menu", list(SINAIS)),
                                                  4: ("entry", None), 5: ("menu", list(ORIGENS)), 6: ("entry", None)},
                                    self._salvar_reg, self.f_txt, novo={2: self._nova_cat_na_celula})
        self.tv_reg.bind("<Delete>", lambda e: self.excluir_reg())

    def _aba_cat(self, f):
        self._dica(f, "Crie suas próprias categorias (ex.: Aluguel, Software, Marketing) e diga em que grupo do DRE cada uma entra. "
                      "Clique no Grupo para trocar; duplo clique no nome para renomear. As 14 categorias de base não podem ser excluídas, "
                      "mas podem ser renomeadas. Ao excluir uma categoria, as regras dela passam para a categoria de base do mesmo grupo.")
        bar = self._barra(f)
        Botao(bar, "Nova categoria", lambda: self.nova_categoria(), "primario", self.f_semi).pack(side="left")
        Botao(bar, "Excluir", self.excluir_cat, "suave", self.f_med).pack(side="left", padx=8)
        fr, self.tv_cat = self._tree(f, ("Categoria", "Grupo no DRE", "Regras", "No mês", "Tipo"),
                                     (330, 330, 90, 160, 120), num=("Regras", "No mês"))
        fr.pack(fill="both", expand=True)
        self.ed_cat = EditorCelulas(self.tv_cat, {0: ("entry", None), 1: ("menu", GRUPOS)}, self._salvar_cat, self.f_txt)
        self.tv_cat.bind("<Delete>", lambda e: self.excluir_cat())

    # ------------------------------------------------------------ categorias
    def cats(self):
        ordem = list(n.CATS)
        return sorted(self.cfg["categorias"], key=lambda c: (ordem.index(c["g"]), c["id"] != c["g"], c["nome"].lower()))

    def cat_nomes(self):
        return [c["nome"] for c in self.cats()]

    def cat_id(self, nome):
        return next((c["id"] for c in self.cfg["categorias"] if c["nome"] == nome), None)

    def cat_nome(self, cid):
        c = n.mapa_categorias(self.cfg["categorias"]).get(cid)
        return c["nome"] if c else ""

    def nova_categoria(self, grupo_sugerido="adm"):
        dlg = Dialogo(self, "Nova categoria", [
            ("Nome", "nome", "entry", "", None),
            ("Grupo no DRE", "g", "combo", n.CATS.get(grupo_sugerido, GRUPOS[4]), GRUPOS),
        ], botoes=("Criar categoria",))
        if not dlg.resultado:
            return None
        nome = dlg.resultado["nome"].strip()
        if not nome:
            return None
        if any(c["nome"].lower() == nome.lower() for c in self.cfg["categorias"]):
            messagebox.showwarning("Categorias", f"Já existe a categoria \"{nome}\".", parent=self)
            return self.cat_id(nome)
        cid = n.novo_id_categoria(nome, self.cfg["categorias"])
        self.cfg["categorias"].append({"id": cid, "nome": nome, "g": GRUPO_POR_NOME[dlg.resultado["g"]]})
        self.salvar()
        self.recalcular()
        return cid

    def _nova_cat_na_celula(self, iid, ci):
        grupo = "adm"
        try:
            if self.paginas["lan"].winfo_ismapped():
                grupo = self.txs[int(iid)]["cat"]
            elif self.paginas["reg"].winfo_ismapped():
                grupo = n.mapa_categorias(self.cfg["categorias"]).get(self.cfg["regras"][int(iid)]["c"], {"g": "adm"})["g"]
        except Exception:
            pass
        cid = self.nova_categoria(grupo)
        if not cid:
            return
        nome = self.cat_nome(cid)
        if self.paginas["reg"].winfo_ismapped():
            self._salvar_reg(iid, ci, nome)
        elif self.paginas["lan"].winfo_ismapped():
            self._salvar_lan(iid, ci, nome)
        elif self.paginas["aju"].winfo_ismapped():
            self._salvar_aju(iid, ci, nome)

    def _uso_cat(self, cid):
        regras = sum(1 for r in self.cfg["regras"] if r["c"] == cid)
        lan = sum(1 for t in self.txs if t.get("catid") == cid)
        return regras, lan

    def _salvar_cat(self, iid, ci, valor):
        c = next(x for x in self.cfg["categorias"] if x["id"] == iid)
        if ci == 0:
            nome = valor.strip()
            if not nome or any(x["nome"].lower() == nome.lower() and x is not c for x in self.cfg["categorias"]):
                messagebox.showwarning("Categorias", "Nome vazio ou já usado por outra categoria.", parent=self)
                return iid
            c["nome"] = nome
        else:
            if c["id"] == c["g"]:
                messagebox.showinfo("Categorias", "As categorias de base ficam sempre no próprio grupo. "
                                    "Crie uma categoria nova para usar outro grupo.", parent=self)
                return iid
            c["g"] = GRUPO_POR_NOME.get(valor, c["g"])
        self.salvar()
        self.recalcular()
        return iid

    def excluir_cat(self):
        s = self.tv_cat.selection()
        if not s:
            return
        c = next(x for x in self.cfg["categorias"] if x["id"] == s[0])
        if c["id"] == c["g"]:
            messagebox.showinfo("Categorias", "Categorias de base não podem ser excluídas (só renomeadas).", parent=self)
            return
        regras, lan = self._uso_cat(c["id"])
        base = n.CATS[c["g"]]
        msg = f"Excluir a categoria \"{c['nome']}\"?"
        if regras or lan:
            msg += f"\n\nEla está em {regras} regra(s). Elas passam para \"{self.cat_nome(c['g'])}\"."
        if not messagebox.askyesno("Categorias", msg, parent=self):
            return
        for r in self.cfg["regras"]:
            if r["c"] == c["id"]:
                r["c"] = c["g"]
        for cor in self.cfg["correcoes"].values():
            if cor.get("c") == c["id"]:
                cor["c"] = c["g"]
        for lista in self.cfg["ajustes"].values():
            for a in lista:
                for k in ("de", "para"):
                    if a.get(k) == c["id"]:
                        a[k] = c["g"]
        self.cfg["categorias"] = [x for x in self.cfg["categorias"] if x is not c]
        self.salvar()
        self.recalcular()

    def desenhar_cat(self):
        self.ed_cat.fechar()
        topo, sel_ant = self.tv_cat.yview()[0], self.tv_cat.selection()
        self.tv_cat.delete(*self.tv_cat.get_children())
        for k, c in enumerate(self.cats()):
            regras, lan = self._uso_cat(c["id"])
            self.tv_cat.insert("", "end", iid=c["id"], values=(c["nome"], n.CATS[c["g"]], regras, lan if self.extratos else "",
                                                               "base" if c["id"] == c["g"] else "sua"),
                               tags=("par",) if k % 2 else ())
        self._restaurar(self.tv_cat, topo, sel_ant)

    # ------------------------------------------------------------ dados
    def periodo(self):
        return next((e["periodo"] for e in self.extratos if e["periodo"]), "sem período")

    def ajustes_mes(self):
        return self.cfg["ajustes"].setdefault(self.periodo(), [])

    def salvar(self):
        try:
            n.salvar_config(self.cfg)
            self.status.configure(text="Salvo no banco de dados")
        except OSError as e:
            messagebox.showerror("Salvar", f"Não consegui gravar as informações: {e}", parent=self)
        if getattr(self, "sinc", None):              # envia para a nuvem em poucos segundos
            self.sinc.agendar()
        if getattr(self, "_bk_id", None):           # backup automático 1,5 min depois da última alteração
            self.after_cancel(self._bk_id)
        self._bk_id = self.after(90000, self._backup_auto)

    def anexar(self):
        arqs = filedialog.askopenfilenames(title="Escolha os extratos do mês",
                                           filetypes=[("Extratos", "*.pdf *.ofx *.PDF *.OFX"), ("Todos", "*.*")])
        if not arqs:
            return
        self.configure(cursor="watch")
        self.update()
        erros = []
        for a in arqs:
            try:
                ex = n.ler_arquivo(a)
                if not ex["txs"] and ex.get("tipo") == "honorarios":
                    self.checks_manuais.add("HONORARIOS")   # relatório de honorários (relação de recebimentos)
                    continue
                if not ex["txs"]:
                    erros.append(f"{os.path.basename(a)}: não encontrei lançamentos (o PDF pode ser imagem escaneada; use o PDF ou OFX baixado do banco)")
                    continue
                self.extratos = [e for e in self.extratos if not (e["conta"] == ex["conta"] and e["periodo"] == ex["periodo"])]
                self.extratos.append(ex)
            except n.DependenciaFaltando:
                erros.append(f"{os.path.basename(a)}: falta o componente de leitura de PDF")
                self.after(100, lambda: verificar_dependencias(self))
            except Exception as e:
                erros.append(f"{os.path.basename(a)}: {e}")
        self.configure(cursor="")
        self.alterado = True
        if erros:
            messagebox.showwarning("Extratos", "Não consegui ler:\n\n" + "\n".join(erros), parent=self)
        self.recalcular()
        self.registrar("anexou extratos", None, {"arquivos": [os.path.basename(a) for a in arqs],
                                                 "contas": [f"{e.get('conta')} {e.get('periodo')}" for e in self.extratos]})
        self.after(200, self.animar_caixa)

    def limpar(self):
        if self.alterado and self.extratos and not messagebox.askyesno(
                "Limpar", "Os extratos abertos não foram salvos. Limpar mesmo assim?", parent=self):
            return
        self.mes_atual, self.alterado = None, False
        self.extratos = []
        self.checks_manuais = set()
        self.recalcular()
        self.gravar_rascunho()
        self.registrar("limpou os extratos abertos", None, None)

    # ------------------------------------------------------------ salvar o trabalho (inclusive pela metade)
    def diferenca_caixa(self):
        """(diferença, contou) do Livro Caixa do mês: notas contadas + cheques – saldo do livro."""
        try:
            c = self.contagem()
            notas = sum(int(c["cedulas"].get(str(ced)) or 0) * ced for ced in self.CEDULAS)
            notas += sum(float(ch["v"]) for ch in c["cheques"])
            livro = self.saldo_caixa(self.caixa())[-1]
        except Exception:
            return 0.0, False
        return round(notas - livro, 2), notas > 0

    def caixa_ok(self, titulo):
        dif, contou = self.diferenca_caixa()
        if contou and abs(dif) >= 0.005:
            messagebox.showwarning(titulo, "Não é possível salvar: o Livro Caixa tem diferença de "
                                   f"R$ {n.brl(abs(dif), False)} ({'sobra' if dif > 0 else 'falta'}).\n\n"
                                   "Confira a contagem das cédulas e os lançamentos do Livro Caixa e salve de novo.", parent=self)
            return False
        return True

    def gravar_rascunho(self):
        """Guarda no banco o que está aberto agora (extratos, mês, marcações), para continuar depois."""
        try:
            banco.gravar("rascunho", {"extratos": self.extratos, "mes": self.mes_atual["chave"] if self.mes_atual else None,
                                      "alterado": self.alterado, "checks": sorted(self.checks_manuais)})
        except Exception:
            pass

    def restaurar_rascunho(self):
        try:
            r = banco.ler("rascunho")
        except Exception:
            r = None
        if not r or not r.get("extratos"):
            return False
        self.extratos = [n.Extrato(e) for e in r["extratos"]]
        self.mes_atual = None
        if r.get("mes"):
            try:
                self.mes_atual = n.carregar_mes(r["mes"])
            except (OSError, ValueError):
                self.mes_atual = None
        self.alterado = bool(r.get("alterado")) or not self.mes_atual
        self.checks_manuais = set(r.get("checks", []))
        self.recalcular()
        self.after(200, self.animar_caixa)
        return True

    def salvar_tudo(self, aviso=True):
        """Botão Salvar (vale para todas as páginas): grava tudo o que foi feito, mesmo pela metade."""
        try:
            self.focus_set()                 # termina a edição de uma célula que esteja aberta
            self.update_idletasks()
        except tk.TclError:
            pass
        if aviso and not self.caixa_ok("Salvar"):
            return False
        try:
            n.salvar_config(self.cfg)
            self.gravar_rascunho()
        except Exception as e:
            if aviso:
                messagebox.showerror("Salvar", f"Não consegui salvar: {e}", parent=self)
            return False
        if aviso:
            import datetime
            self._aviso(f"Tudo salvo às {datetime.datetime.now():%H:%M}")
        return True

    def _autosalvar(self):
        """A cada 2 minutos guarda tudo sozinho (proteção contra queda de luz ou travamento)."""
        self.salvar_tudo(aviso=False)
        self.after(120000, self._autosalvar)

    def _aviso(self, texto):
        lb = tk.Label(self, text=texto, bg=PRETO, fg=DOURADO, font=self.f_semi, padx=18, pady=8)
        lb.place(relx=0.5, rely=1.0, y=-44, anchor="s")
        self.after(2500, lb.destroy)

    def recalcular(self):
        todos, vistos = [], set()
        for e in self.extratos:  # o mesmo lançamento em dois PDFs da mesma conta entra uma vez só
            for t in e["txs"]:
                k = (e["conta"], t["data"], t["desc"], round(t["valor"], 2), t.get("saldo"))
                if t.get("saldo") is not None and k in vistos:
                    continue
                vistos.add(k)
                todos.append(dict(t, conta=e["conta"]))
        self.txs = n.classificar(todos, self.cfg["regras"], self.cfg["correcoes"], self.cfg["categorias"])
        self._aplicar_confrontos()
        self._aplicar_cartao()
        self.d = n.calcular(self.txs, self.ajustes_mes() if self.extratos else [], self.cfg["categorias"])
        self.cb_cat.configure(values=["Todas as categorias"] + self.cat_nomes())
        if self.v_cat.get() not in self.cb_cat["values"]:
            self.v_cat.set("Todas as categorias")
        if self.extratos:
            partes = []
            for e in self.extratos:
                c = n.confere(e)
                ok = "confere com o saldo do banco" if c else ("sem saldo para conferir" if c is None else "NÃO fecha com o saldo: confira o arquivo")
                partes.append(f"{e['banco']} {e['conta']} · {e['periodo']} · {len(e['txs'])} lançamentos · {ok}")
            _, nome = n.mes_dos_extratos(self.extratos)
            if self.mes_atual and not self.alterado:
                situ = f"{self.mes_atual['nome']} · salvo em {self.mes_atual.get('salvo_em', '')}"
            else:
                situ = f"{nome or 'Mês'} · não salvo (clique em Salvar mês)"
            self.lbl_arq.configure(text=situ + "   |   " + "   |   ".join(partes), fg=MUDO if all(n.confere(e) is not False for e in self.extratos) else "#B3261E")
        else:
            self.lbl_arq.configure(text="Nenhum extrato anexado.", fg=MUDO)
        self.bt_salvar.habilitar(bool(self.extratos))
        self.bt_pdf.habilitar(bool(self.extratos))
        self.bt_xls.habilitar(bool(self.extratos))
        self.desenhar_dre()
        self.desenhar_lan()
        self.desenhar_aju()
        self.desenhar_reg()
        self.desenhar_cat()
        self.desenhar_meses()
        self.desenhar_pag()
        self.desenhar_cartao()
        self.desenhar_caixa()
        self.desenhar_checklist()
        self.desenhar_confronto()

    # ------------------------------------------------------------ desenho
    def desenhar_dre(self):
        if not self.extratos:
            self.box.pack_forget()
            self.vazio.pack(fill="both", expand=True)
            return
        self.vazio.pack_forget()
        self.box.pack(fill="both", expand=True)
        d = self.d
        vals = [(f"R$ {n.brl(d['hon'], False)}", "Receita de honorários"),
                (("- " if d["liq"] < 0 else "") + f"R$ {n.brl(d['liq'], False)}", "Resultado líquido"),
                (n.pct(d["liq"], d["hon"]), "Margem líquida")]
        for (v, l), (lv, ll) in zip(vals, self.kpis):
            lv.configure(text=v)
            ll.configure(text=l)
        self.valores_tiles = {}
        self.desenhar_grade()
        if self.lista_atual is not None:
            self.mostrar_lista(self.lista_atual)
        else:
            self.ctx = None
        self._atualizar_heroi(animar=False)
        self.tv_cx.delete(*self.tv_cx.get_children())
        for txt, v, tipo in n.linhas_caixa(d):
            self.tv_cx.insert("", "end", values=(txt, n.brl(v)), tags=("tot",) if tipo == "t" else ())
        self.tv_cx.configure(height=len(self.tv_cx.get_children()))
        g = d["g"]
        ret = -(g["ret"]["tot"] + g["apo"]["tot"])
        quads = [("R$ " + n.brl(-g["acl"]["tot"], False) if abs(g["acl"]["tot"]) > 0.004 else "R$ 0", "A classificar no mês")]
        for (v, l), (lv, ll) in zip(quads, self.quads):
            lv.configure(text=v)
            ll.configure(text=l)
        sem = sum(1 for t in self.txs if t["origem"] == "sem regra")
        self.abas.texto("lan", "Lançamentos")

    def _resumo(self, subs, limite=3):
        """Texto curto do que tem dentro do quadrado (as maiores linhas)."""
        nomes = [x[0] for x in sorted(subs, key=lambda x: -abs(x[1]))]
        if not nomes:
            return "sem lançamentos no mês"
        txt = ", ".join(nomes[:limite])
        return txt + (f" +{len(nomes) - limite}" if len(nomes) > limite else "")

    def _quadrado(self, pai, linha, col, nome, v, sub, alvo, tipo="g", colspan=1, lado="rec", valor_txt=None):
        estilos = {"t": (CLARO, PRETO, MUDO), "f": (PRETO, DOURADO, "#B9ADA5"), "g": ("#F6F4F0", PRETO, MUDO)}
        fundo, cor_v, cor_l = estilos[tipo]
        borda = None
        if tipo != "f":
            fundo = CLARO if lado == "rec" else BRANCO   # receitas em amarelo claro, despesas em branco
            borda = None if lado == "rec" else "#E6E1D9"
        if tipo == "f":  # resultado: faixa única em vidro (glassmorphism)
            try:
                q = VidroResultado(pai, nome, "R$ " + n.brl(v), self.f_semi, self.f_tile,
                                   lambda a=alvo, nm=nome: self.abrir_quadrado(nm, a))
                q.grid(row=linha, column=col, columnspan=colspan, sticky="nsew")
                self.valores_tiles[nome] = v
                return
            except Exception:
                pass                      # sem Pillow: cai na faixa simples abaixo
            q = Cartao(pai, cor=fundo, raio=14, pad=12, height=58)
            q.grid(row=linha, column=col, columnspan=colspan, sticky="nsew")
            tk.Label(q.inner, text=nome, bg=fundo, fg=BRANCO, font=self.f_semi).pack(side="left")
            tk.Label(q.inner, text=sub, bg=fundo, fg=cor_l, font=self.f_pq).pack(side="left", padx=12)
            tk.Label(q.inner, text="›", bg=fundo, fg=cor_l, font=self.f_semi).pack(side="right")
            tk.Frame(q.inner, bg=fundo, width=12).pack(side="right")
            tk.Label(q.inner, text="R$ " + n.brl(v), bg=fundo, fg=cor_v, font=self.f_tile).pack(side="right")
            self.valores_tiles[nome] = v
            q.clicavel(lambda a=alvo, nm=nome: self.abrir_quadrado(nm, a))
            return
        q = Cartao(pai, cor=fundo, raio=14, pad=4, height=96, width=160, borda=borda)
        q.grid(row=linha, column=col, columnspan=colspan, sticky="nsew")
        caixa = tk.Frame(q.inner, bg=fundo)            # nome pequeno em cima, valor em destaque, tudo centralizado
        caixa.place(relx=0.5, rely=0.5, anchor="center")
        tk.Label(caixa, text=nome, bg=fundo, fg=cor_l, font=self.f_pq, pady=0).pack()
        tk.Label(caixa, text=valor_txt or ("R$ " + n.brl(v)), bg=fundo, fg=cor_v, font=self.f_tile, pady=0).pack()
        self.valores_tiles[nome] = v
        q.clicavel(lambda a=alvo, nm=nome: self.abrir_quadrado(nm, a))

    DESPESAS = ("pes", "adm", "imp", "rep", "acl", "tar", "fin")

    def desenhar_grade(self):
        for w in self.grade.winfo_children():
            w.destroy()
        d, g = self.d, self.d["g"]
        subs = {x[3]: x[4] for x in n.linhas_dre(d) if x[3]}
        S = lambda c: subs.get(c, [])
        desp = ("pes", "adm", "crt", "acl", "tar", "fin")
        desp_tot = sum(g[c]["tot"] for c in desp)

        self.grade.columnconfigure(0, weight=1, uniform="lado")
        self.grade.columnconfigure(1, weight=0, minsize=18)
        self.grade.columnconfigure(2, weight=1, uniform="lado")
        lados = {}
        for col, titulo, valor in ((0, "Receitas", d["rl"]), (2, "Despesas", desp_tot)):
            f = tk.Frame(self.grade, bg=BRANCO)
            f.grid(row=0, column=col, sticky="nsew")
            cab = tk.Frame(f, bg=BRANCO)
            cab.pack(fill="x", pady=(0, 6))
            tk.Label(cab, text=titulo, bg=BRANCO, fg=DOURADO, font=self.f_semi).pack(side="left")
            tk.Label(cab, text="R$ " + n.brl(valor), bg=BRANCO, fg=MUDO, font=self.f_pq).pack(side="right")
            corpo = tk.Frame(f, bg=BRANCO)
            corpo.pack(fill="both", expand=True)
            corpo.columnconfigure((0, 1), weight=1, uniform="q")
            for r in range(4):
                corpo.rowconfigure(r, weight=1, uniform="r")
            lados[col] = corpo
        self.grade.rowconfigure(0, weight=1)

        R = lados[0]
        extras = [c for c in self.cats() if c["g"] == "rec" and c["id"] != "rec"]
        qtd = lambda cid: sum(1 for t in self.txs if t["catid"] == cid)
        quad_R = [("Receita bruta", d["rb"], self._resumo(S("rec")), "rec", "t"),
                  ("Guias de clientes (sai)", g["rep"]["tot"], self._resumo(S("rep")), "rep", "g"),
                  ("Honorários", d["hon"], "clique para ver os clientes que pagaram", "clientes", "t"),
                  ("Impostos e taxas (sai)", g["imp"]["tot"], self._resumo(S("imp")), "imp", "g")]
        for c in extras:
            v = g["rec"]["sub"].get(c["nome"], 0.0)
            quad_R.append((c["nome"], v, f"{qtd(c['id'])} recebimento(s) no mês", "cat:" + c["id"], "g"))
        quad_R.append(("Receita líquida", d["rl"], "receitas menos guias e impostos", "tudo", "t"))
        for i, (nome, v, sub, alvo, tipo) in enumerate(quad_R):
            ultimo_sozinho = i == len(quad_R) - 1 and i % 2 == 0
            self._quadrado(R, i // 2, i % 2, nome, v, sub, alvo, tipo, colspan=2 if ultimo_sozinho else 1)
        linhas_R = (len(quad_R) + 1) // 2
        for r in range(max(4, linhas_R)):
            R.rowconfigure(r, weight=1, uniform="r")

        D = lados[2]
        itens = [("Funcionários", "pes"), ("Administrativas", "adm"), ("Fatura do cartão", "fatura"),
                 ("A classificar", "acl"), ("Tarifas bancárias", "tar"), ("Juros e IOF", "fin")]
        fat = self.cartao_mes()
        for i, (nome, c) in enumerate(itens):
            if c == "fatura":      # total da fatura anexada (os gastos já estão distribuídos nas categorias)
                v = round(sum(x["v"] for x in fat["itens"]), 2) if fat and fat.get("itens") else g["crt"]["tot"]
            else:
                v = g[c]["tot"]
            self._quadrado(D, i // 2, i % 2, nome, v, "", c, lado="desp")
        self._quadrado(D, 3, 0, "Total das despesas", desp_tot, "", "desp", "t", lado="desp", colspan=2)
        for r in range(max(4, linhas_R)):
            D.rowconfigure(r, weight=1, uniform="r")

        for w in self.res_box.winfo_children():
            w.destroy()
        self._quadrado(self.res_box, 0, 0, "Resultado líquido do mês", d["liq"], "", "tudo", "f")

    def abrir_quadrado(self, nome, alvo):
        """Drill-down: abre a lista do quadrado e põe o valor dele em destaque no topo."""
        if alvo == "fatura":
            fat = self.cartao_mes()
            if fat and fat.get("itens"):
                self.abas.selecionar("car")     # a fatura detalhada está na aba Cartão
                return
            alvo = "crt"
        self.ctx = nome
        self.mostrar_lista(alvo)
        self._atualizar_heroi()

    def animar_caixa(self):
        """Toca a animação da caixa registradora (o visor conta até o saldo final do banco)."""
        if not hasattr(self, "lbl_registradora") or not self.extratos:
            return
        try:
            alvo = int(abs(n.saldo_final_total(self.extratos) or 0))
        except Exception:
            alvo = 0
        if alvo not in self._caixa_quadros:
            import caixa3d
            from PIL import ImageTk
            self._caixa_quadros = {alvo: [ImageTk.PhotoImage(q) for q in caixa3d.quadros(132, 112, 40, alvo)]}
        qs = self._caixa_quadros[alvo]
        if self._caixa_job:
            self.after_cancel(self._caixa_job)

        def passo(i):
            self.lbl_registradora.configure(image=qs[i])
            self._caixa_job = self.after(33, lambda: passo(i + 1)) if i + 1 < len(qs) else None
        passo(0)

    def _atualizar_heroi(self, animar=True):
        if getattr(self, "ctx", None) and self.ctx in getattr(self, "valores_tiles", {}):
            rotulo, alvo = self.ctx, self.valores_tiles[self.ctx]
        else:
            rotulo, alvo = "Saldo final no banco", n.saldo_final_total(self.extratos)
        self.lbl_heroi.configure(text=rotulo)
        inicio = getattr(self, "_heroi_v", alvo)
        if getattr(self, "_heroi_job", None):
            self.after_cancel(self._heroi_job)
            self._heroi_job = None
        passos = 14 if animar and abs(alvo - inicio) > 0.004 else 1

        def quadro(i=1):
            v = alvo if i >= passos else inicio + (alvo - inicio) * (1 - (1 - i / passos) ** 3)
            txt = ("- " if v < 0 else "") + "R$ " + n.brl(v, False)
            self.lbl_saldo.configure(text=txt[:-3])
            self.lbl_cent.configure(text=txt[-3:])
            if i < passos:
                self._heroi_job = self.after(16, lambda: quadro(i + 1))
            else:
                self._heroi_job = None
        self._heroi_v = alvo
        quadro()

    def classificar_acl(self):
        """Classificar um gasto de "A classificar" com um nome livre (vira categoria) e o grupo do DRE."""
        sel = [i for i in self.tv_dre.selection() if i.startswith("tx")]
        if not sel:
            messagebox.showinfo("Editar", "Selecione um lançamento da lista.", parent=self)
            return
        t = self.txs[int(sel[0][2:])]
        grupos = [g for k, g in n.CATS.items() if k not in ("rec", "rep", "acl", "neu")]
        vale = ["Só este lançamento", "Este e os próximos iguais (cria regra)"]
        dlg = Dialogo(self, "Editar classificação", [
            ("Lançamento", "x", "texto", f"{t['data']}  ·  {t['desc']}  ·  R$ {n.brl(t['valor'])}", None),
            ("Classificar como", "nome", "entry", "", None),
            ("Grupo no DRE", "g", "combo", n.CATS["adm"], grupos),
            ("Vale para", "vale", "combo", vale[1], vale),
        ], botoes=("Salvar",))
        r = dlg.resultado
        if not r or not r["nome"].strip():
            return
        nome, grupo = r["nome"].strip(), GRUPO_POR_NOME.get(r["g"], "adm")
        cid = next((c["id"] for c in self.cfg["categorias"] if c["nome"].lower() == nome.lower()), None)
        if not cid:  # o texto digitado vira uma categoria nova, no grupo escolhido
            cid = n.novo_id_categoria(nome, self.cfg["categorias"])
            self.cfg["categorias"].append({"id": cid, "nome": nome, "g": grupo})
        if r["vale"] == vale[1]:
            pista = (re.search(r"\d{11,14}", t["desc"]) or [None])[0] or " ".join(
                re.sub(r"^(PAGAMENTO PIX|RECEBIMENTO PIX|TRANSF ENTRE CONTAS|LIQUIDACAO BOLETO( SICREDI)?|DEBITO CONVENIOS|PAGAMENTO)\s*",
                       "", t["desc"], flags=re.I).split()[:3])
            # tira as regras antigas que mandavam esse gasto para "A classificar"
            self.cfg["regras"] = [x for x in self.cfg["regras"] if not (x["c"] == "acl" and x["t"] and x["t"].upper() in t["desc"].upper())]
            self.cfg["regras"].insert(0, {"t": pista, "c": cid, "s": "C" if t["valor"] > 0 else "D", "n": nome})
            self.cfg["correcoes"].pop(t["k"], None)
        else:
            self.cfg["correcoes"][t["k"]] = {"c": cid, "n": nome}
        self.salvar()
        self.recalcular()

    def mostrar_grade(self):
        if getattr(self, "ctx", None):
            self.ctx = None
            self._atualizar_heroi()
        self.lista_atual = None
        self.v_lista.pack_forget()
        self.v_grade.pack(fill="both", expand=True)

    def _clique_lista_dre(self, e):
        """Dentro de Funcionários: clicar no nome abre o relatório daquele funcionário."""
        if self.lista_atual != "pes":
            return
        it = self.tv_dre.identify_row(e.y)
        if not it or self.tv_dre.parent(it):
            return
        nome = self.tv_dre.item(it, "text")
        if nome and nome != "Total":
            RelatorioFuncionario(self, nome)

    def gastos_funcionario(self, nome):
        """{"mes": [lançamentos do mês aberto], "hist": [(chave, rótulo, total)]} de um funcionário."""
        mes = [t for t in self.txs if t["cat"] == "pes" and t.get("sub") == nome]
        hist = {}
        atual = self.chave_mes() if self.extratos else None
        for m in n.listar_meses():
            ch = m["chave"]
            if ch == atual:
                continue
            try:
                ext = n.carregar_mes(ch)["extratos"]
            except (OSError, ValueError):
                continue
            todos = [dict(t, conta=e["conta"]) for e in ext for t in e["txs"]]
            cl = n.classificar(todos, self.cfg["regras"], self.cfg["correcoes"], self.cfg["categorias"])
            fat = self.cfg.get("cartao", {}).get(ch) or {}
            if fat.get("itens"):     # com fatura, o débito do cartão no banco não conta (vem pelos itens)
                cl = [t for t in cl if t["cat"] != "crt"]
            tot = sum(t["valor"] for t in cl if t["cat"] == "pes" and t.get("sub") == nome)
            tot += sum(x["v"] for x in fat.get("itens", []) if x.get("func") == nome)
            hist[ch] = tot
        if atual:
            hist[atual] = sum(t["valor"] for t in mes)
        rot = lambda ch: f"{n.MESES_PT[int(ch[5:7]) - 1][:3]}/{ch[2:4]}"
        return {"mes": mes, "hist": [(ch, rot(ch), hist[ch]) for ch in sorted(hist)][-12:], "atual": atual}

    def mostrar_lista(self, alvo):
        """alvo: código do grupo (ex.: 'pes') ou 'tudo' para o DRE completo."""
        self.lista_atual = alvo
        d = self.d
        self.tv_dre.delete(*self.tv_dre.get_children())
        self.tv_dre.heading("#0", text="Conta")
        self.tv_dre.heading("% hon.", text="% hon.")
        linhas = n.linhas_dre(d)
        fat = self.cartao_mes()
        if alvo == "acl":
            self.bt_classificar.pack(side="right", padx=(0, 14))
        else:
            self.bt_classificar.pack_forget()
        if alvo == "acl":
            lst = [(i, t) for i, t in enumerate(self.txs) if t["cat"] == "acl"]
            self.lbl_lista.configure(text="A classificar")
            self.lbl_lista_v.configure(text="R$ " + n.brl(sum(t["valor"] for _, t in lst)))
            self.tv_dre.heading("#0", text="Lançamento  (selecione e clique em Editar, ou dê duplo clique)")
            self.tv_dre.heading("% hon.", text="Data")
            for i, t in lst:
                self.tv_dre.insert("", "end", iid=f"tx{i}", text=f"{t['desc']}   ·   {t['sub']}",
                                   values=(n.brl(t["valor"]), t["data"][:5]))
            if not lst:
                self.tv_dre.insert("", "end", text="Nada a classificar neste mês", values=("", ""), tags=("sub",))
        elif alvo.startswith("cat:"):
            cid = alvo[4:]
            lst = [t for t in self.txs if t["catid"] == cid]
            self.lbl_lista.configure(text=self.cat_nome(cid))
            self.lbl_lista_v.configure(text="R$ " + n.brl(sum(t["valor"] for t in lst)))
            self.tv_dre.heading("#0", text="Lançamento")
            self.tv_dre.heading("% hon.", text="Data")
            for t in lst:
                k, nome, doc = n.cliente_de(t)
                self.tv_dre.insert("", "end", text=f"{nome}   ·   {doc}" if doc else t["desc"],
                                   values=(n.brl(t["valor"]), t["data"][:5]))
            if not lst:
                self.tv_dre.insert("", "end", text="Nenhum lançamento neste mês", values=("", ""), tags=("sub",))
        elif alvo == "clientes":
            cl = n.receitas_por_cliente(self.txs)
            self.lbl_lista.configure(text="Honorários · clientes que pagaram")
            self.lbl_lista_v.configure(text="R$ " + n.brl(sum(c["total"] for c in cl)))
            self.tv_dre.heading("#0", text="Cliente")
            self.tv_dre.heading("% hon.", text="Qtde")
            for c in cl:
                nome = c["nome"] + (f"   ·   {c['doc']}" if c["doc"] else "")
                self.tv_dre.insert("", "end", text=nome, values=(n.brl(c["total"]), c["qtd"]),
                                   tags=("sub",) if not c["doc"] else ())
        elif alvo == "tudo":
            self.lbl_lista.configure(text="DRE completo")
            self.lbl_lista_v.configure(text="Resultado  R$ " + n.brl(d["liq"]))
            for txt, v, tipo, cat, subs in linhas:
                tag = {"t": "tot", "f": "fim"}.get(tipo, "")
                it = self.tv_dre.insert("", "end", text=txt, values=(n.brl(v), n.pct(v, d["hon"])), tags=(tag,))
                for s_, sv, filhos in subs:
                    sub = self.tv_dre.insert(it, "end", text=s_, values=(n.brl(sv), n.pct(sv, d["hon"])),
                                             tags=("subcat",) if filhos else ("sub",))
                    for l, lv in filhos:
                        self.tv_dre.insert(sub, "end", text=l, values=(n.brl(lv), n.pct(lv, d["hon"])), tags=("sub",))
        elif alvo == "desp":
            g = d["g"]
            tot = sum(g[c]["tot"] for c in ("pes", "adm", "crt", "acl", "tar", "fin"))
            self.lbl_lista.configure(text="Despesas")
            self.lbl_lista_v.configure(text="R$ " + n.brl(tot))
            for txt, v, tipo, cat, subs in linhas:
                if cat not in ("pes", "adm", "crt", "acl", "tar", "fin"):
                    continue
                it = self.tv_dre.insert("", "end", text=re.sub(r"^\(-\)\s*", "", txt), values=(n.brl(v), n.pct(v, d["hon"])), tags=("tot",))
                for s_, sv, filhos in subs:
                    sub = self.tv_dre.insert(it, "end", text=s_, values=(n.brl(sv), n.pct(sv, d["hon"])),
                                             tags=("subcat",) if filhos else ("sub",))
                    for l, lv in filhos:
                        self.tv_dre.insert(sub, "end", text=l, values=(n.brl(lv), n.pct(lv, d["hon"])), tags=("sub",))
            self.tv_dre.insert("", "end", text="Total", values=(n.brl(tot), n.pct(tot, d["hon"])), tags=("fim",))
        else:
            item = next((x for x in linhas if x[3] == alvo), None)
            if item is None:
                self.lbl_lista.configure(text=n.CATS.get(alvo, ""))
                self.lbl_lista_v.configure(text="R$ 0,00")
                self.tv_dre.insert("", "end", text="Sem lançamentos neste mês", values=("", ""), tags=("sub",))
                self.v_grade.pack_forget()
                self.v_lista.pack(fill="both", expand=True)
                return
            txt, v, tipo, cat, subs = item
            self.lbl_lista.configure(text=re.sub(r"^(\(-\)|=)\s*", "", txt))
            self.lbl_lista_v.configure(text="R$ " + n.brl(v))
            for s_, sv, filhos in subs:
                it = self.tv_dre.insert("", "end", text=s_, values=(n.brl(sv), n.pct(sv, d["hon"])),
                                        tags=("tot",) if filhos else (), open=True)
                for l, lv in filhos:
                    self.tv_dre.insert(it, "end", text=l, values=(n.brl(lv), n.pct(lv, d["hon"])), tags=("sub",))
            self.tv_dre.insert("", "end", text="Total", values=(n.brl(v), n.pct(v, d["hon"])), tags=("fim",))
        self.v_grade.pack_forget()
        self.v_lista.pack(fill="both", expand=True)

    def desenhar_lan(self):
        self.ed_lan.fechar()
        b = self.v_busca.get().upper()
        c = self.cat_id(self.v_cat.get())
        topo, sel_ant = self.tv_lan.yview()[0], self.tv_lan.selection()
        self.tv_lan.delete(*self.tv_lan.get_children())
        k = 0
        for i, t in enumerate(self.txs):
            if (b and b not in t["desc"].upper()) or (c and t["catid"] != c) or (self.v_sem.get() and t["origem"] != "sem regra"):
                continue
            tags = ["par"] if k % 2 else []
            k += 1
            if t["origem"] == "sem regra":
                tags.append("sem")
            self.tv_lan.insert("", "end", iid=str(i), values=(t["data"], t["desc"], n.brl(t["valor"]), t["catnome"], t["sub"], t["origem"]), tags=tags)
        self._restaurar(self.tv_lan, topo, sel_ant)

    def desenhar_aju(self):
        self.ed_aju.fechar()
        topo, sel_ant = self.tv_aju.yview()[0], self.tv_aju.selection()
        self.tv_aju.delete(*self.tv_aju.get_children())
        if not self.extratos:
            return
        for i, a in enumerate(self.ajustes_mes()):
            self.tv_aju.insert("", "end", iid=str(i), values=(a.get("d", ""), n.brl(float(a.get("v") or 0), False),
                                                             self.cat_nome(a.get("de")), self.cat_nome(a.get("para"))),
                               tags=("par",) if i % 2 else ())
        self._restaurar(self.tv_aju, topo, sel_ant)

    def desenhar_reg(self):
        self.ed_reg.fechar()
        busca = self.v_busca_reg.get().upper()
        topo, sel_ant = self.tv_reg.yview()[0], self.tv_reg.selection()
        self.tv_reg.delete(*self.tv_reg.get_children())
        k = 0
        for i, r in enumerate(self.cfg["regras"]):
            if busca and busca not in (r["t"] + " " + r["n"] + " " + self.cat_nome(r["c"])).upper():
                continue
            self.tv_reg.insert("", "end", iid=str(i), values=(i + 1, r["t"], self.cat_nome(r["c"]), SINAL_NOME.get(r["s"] or "", "Ambos"),
                                                                     n.brl(float(r["v"]), False) if r.get("v") else "",
                                                                     ORIGEM_NOME.get(r.get("o") or "", "Qualquer"), r["n"]),
                               tags=("par",) if k % 2 else ())
            k += 1
        self._restaurar(self.tv_reg, topo, sel_ant)

    @staticmethod
    def _restaurar(tv, topo, sel):
        sel = [i for i in sel if tv.exists(i)]
        if sel:
            tv.selection_set(sel)
        tv.update_idletasks()
        tv.yview_moveto(topo)

    # ------------------------------------------------------------ edição na tabela

    def _salvar_reg(self, iid, ci, valor):
        r = self.cfg["regras"][int(iid)]
        if ci == 1:
            r["t"] = valor.strip()
        elif ci == 2:
            r["c"] = self.cat_id(valor) or r["c"]
        elif ci == 3:
            r["s"] = SINAIS.get(valor, r["s"])
        elif ci == 4:
            try:
                v = n.num_br(valor) if "," in valor else float(valor or 0)
            except ValueError:
                messagebox.showwarning("Regras", "Valor inválido. Use o formato 1.200,00 (ou deixe vazio).", parent=self)
                return iid
            r["v"] = abs(v) or None
        elif ci == 5:
            r["o"] = ORIGENS.get(valor, "")
        elif ci == 6:
            r["n"] = valor.strip()
        self.salvar()
        self.recalcular()
        return iid

    def _salvar_lan(self, iid, ci, valor):
        t = self.txs[int(iid)]
        cor = dict(self.cfg["correcoes"].get(t["k"], {"c": t["catid"], "n": t["sub"]}))
        if ci == 3:
            cor["c"] = self.cat_id(valor) or t["catid"]
        else:
            cor["n"] = valor.strip() or self.cat_nome(cor["c"])
        self.cfg["correcoes"][t["k"]] = cor
        self.salvar()
        self.recalcular()
        return iid

    def _salvar_aju(self, iid, ci, valor):
        a = self.ajustes_mes()[int(iid)]
        if ci == 0:
            a["d"] = valor.strip()
        elif ci == 1:
            try:
                a["v"] = abs(n.num_br(valor) if "," in valor else float(valor or 0))
            except ValueError:
                messagebox.showwarning("Ajuste", "Valor inválido. Use o formato 4.624,70.", parent=self)
        elif ci == 2:
            a["de"] = self.cat_id(valor) or a["de"]
        else:
            a["para"] = self.cat_id(valor) or a["para"]
        self.salvar()
        self.recalcular()
        return iid

    # ------------------------------------------------------------ ações
    @staticmethod
    def _sel(tv):
        s = tv.selection()
        return int(s[0]) if s else None

    def regra_do_lan(self):
        i = self._sel(self.tv_lan)
        if i is None:
            messagebox.showinfo("Lançamentos", "Selecione um lançamento na lista.", parent=self)
            return
        t = self.txs[i]
        pista = (re.search(r"\d{11,14}", t["desc"]) or [None])[0] or " ".join(
            re.sub(r"^(PAGAMENTO PIX|RECEBIMENTO PIX|TRANSF ENTRE CONTAS|LIQUIDACAO BOLETO( SICREDI)?|DEBITO CONVENIOS)\s*", "", t["desc"], flags=re.I).split()[:2])
        dlg = Dialogo(self, "Criar regra", [
            ("Lançamento", "x", "texto", f"{t['data']}  ·  {t['desc']}  ·  R$ {n.brl(t['valor'])}", None),
            ("Texto da regra", "t", "entry", pista, None),
            ("Categoria", "c", "combo", t["catnome"], self.cat_nomes()),
            ("Linha no DRE", "n", "entry", t["sub"], None),
        ], botoes=("Criar regra",))
        if not dlg.resultado or not dlg.resultado["t"].strip():
            return
        r = dlg.resultado
        self.cfg["regras"].insert(0, {"t": r["t"].strip(), "c": self.cat_id(r["c"]) or t["catid"], "s": "C" if t["valor"] > 0 else "D", "n": r["n"].strip()})
        self.cfg["correcoes"].pop(t["k"], None)
        self.salvar()
        self.recalcular()
        self.status.configure(text="Regra criada no topo da aba Regras.")

    def nova_reg(self):
        self.v_busca_reg.set("")
        self.cfg["regras"].insert(0, {"t": "", "c": "adm", "s": "D", "n": ""})
        self.desenhar_reg()
        self.tv_reg.selection_set("0")
        self.tv_reg.see("0")
        self.after(50, lambda: self.ed_reg.abrir("0", 1))

    def excluir_reg(self):
        i = self._sel(self.tv_reg)
        if i is None:
            return
        nome = self.cfg["regras"][i]["t"] or "(sem texto)"
        if messagebox.askyesno("Regras", f"Excluir a regra \"{nome}\"?", parent=self):
            del self.cfg["regras"][i]
            self.salvar()
            self.recalcular()

    def mover_reg(self, passo):
        i = self._sel(self.tv_reg)
        R = self.cfg["regras"]
        if i is None or not (0 <= i + passo < len(R)):
            return
        R[i], R[i + passo] = R[i + passo], R[i]
        self.salvar()
        self.recalcular()
        self.tv_reg.selection_set(str(i + passo))
        self.tv_reg.see(str(i + passo))

    def restaurar_reg(self):
        if messagebox.askyesno("Regras", "Voltar às regras padrão do escritório? As regras atuais serão substituídas.", parent=self):
            self.cfg["regras"] = deepcopy(n.REGRAS_PADRAO)
            self.salvar()
            self.recalcular()

    def exportar_reg(self):
        arq = filedialog.asksaveasfilename(title="Salvar regras", defaultextension=".json", initialfile="regras-dre-rs.json",
                                           filetypes=[("JSON", "*.json")])
        if arq:
            with open(arq, "w", encoding="utf-8") as f:
                json.dump(self.cfg, f, ensure_ascii=False, indent=1)
            self.status.configure(text=f"Regras exportadas para {arq}")

    def importar_reg(self):
        arq = filedialog.askopenfilename(title="Importar regras", filetypes=[("JSON", "*.json")])
        if not arq:
            return
        try:
            with open(arq, encoding="utf-8") as f:
                c = json.load(f)
            if not isinstance(c.get("regras"), list):
                raise ValueError("arquivo sem regras")
            self.cfg.update(regras=c["regras"], correcoes=c.get("correcoes", {}), ajustes=c.get("ajustes", {}))
            if isinstance(c.get("categorias"), list):
                self.cfg["categorias"] = list(n.mapa_categorias(c["categorias"]).values())
            self.salvar()
            self.recalcular()
        except Exception as e:
            messagebox.showerror("Importar regras", f"Arquivo inválido: {e}", parent=self)

    def novo_aju(self):
        if not self.extratos:
            messagebox.showinfo("Ajustes", "Anexe o extrato primeiro: os ajustes ficam guardados por período.", parent=self)
            return
        self.ajustes_mes().append({"d": "", "v": 0, "de": "rep", "para": "adm"})
        self.salvar()
        self.recalcular()
        iid = str(len(self.ajustes_mes()) - 1)
        self.tv_aju.selection_set(iid)
        self.after(50, lambda: self.ed_aju.abrir(iid, 0))

    def excluir_aju(self):
        i = self._sel(self.tv_aju)
        if i is not None:
            del self.ajustes_mes()[i]
            self.salvar()
            self.recalcular()

    def _nome_saida(self, ext):
        m = n.mes_ref(self.periodo()).replace("/", "-") or "periodo"
        return f"DRE-{m}-RS-Assessoria.{ext}"

    def exportar_pdf(self):
        if not self.confronto_ok("Gerar PDF"):
            return
        arq = filedialog.asksaveasfilename(title="Salvar DRE em PDF", defaultextension=".pdf", initialfile=self._nome_saida("pdf"),
                                           filetypes=[("PDF", "*.pdf")])
        if arq:
            self._gerar(rel.gerar_pdf, arq)

    def exportar_excel(self):
        arq = filedialog.asksaveasfilename(title="Salvar DRE em Excel", defaultextension=".xlsx", initialfile=self._nome_saida("xlsx"),
                                           filetypes=[("Excel", "*.xlsx")])
        if arq:
            self._gerar(rel.gerar_excel, arq)

    def _gerar(self, fn, arq):
        try:
            fn(arq, self.extratos, self.txs, self.d, self.ajustes_mes())
            self.registrar("gerou " + ("o PDF do DRE" if arq.lower().endswith(".pdf") else "o Excel do DRE"),
                           n.mes_dos_extratos(self.extratos)[1] if self.extratos else None, {"arquivo": os.path.basename(arq)})
        except PermissionError:
            messagebox.showerror("Salvar", "O arquivo está aberto em outro programa. Feche e tente de novo.", parent=self)
            return
        except ImportError:
            verificar_dependencias(self)
            return
        except Exception as e:
            messagebox.showerror("Salvar", f"Não consegui gerar o arquivo: {e}", parent=self)
            return
        self.status.configure(text=f"Arquivo salvo: {arq}")
        if messagebox.askyesno("Pronto", "Arquivo salvo. Quer abrir agora?", parent=self):
            try:
                if sys.platform == "win32":
                    os.startfile(arq)
                else:
                    subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", arq])
            except Exception:
                pass


    # ------------------------------------------------------------ nuvem
    def registrar(self, acao, parte=None, detalhe=None):
        """Registra uma ação do usuário (vai para o Histórico na nuvem; sem internet, fica guardada para enviar)."""
        if not getattr(self, "usuario", None):
            return
        try:
            nuvem.enfileirar_acao(acao, parte, detalhe)
        except Exception:
            pass
        if getattr(self, "sinc", None):
            self.sinc.agendar(4000)

    def atualizar_status_nuvem(self):
        if not hasattr(self, "lbl_nuvem"):
            return
        s = self.sinc.situacao
        cor = MUDO if s.startswith(("sincronizado", "sincronizando", "conectando", "enviando")) else "#B3261E"
        curto = ("Nuvem ok · " + s[-5:] if s.startswith("sincronizado") else
                 "Nuvem: sem internet" if s.startswith("sem internet") else
                 "Nuvem: entre de novo" if s.startswith("sessão") else
                 "Nuvem: envio pendente" if "pendente" in s else
                 "Nuvem: " + s if len(s) < 22 else "Nuvem: erro")
        self.lbl_nuvem.configure(text=curto if nuvem.ativa() else "", fg=cor)
        self.status_nuvem_completo = s

    def sincronizar_agora(self):
        if not nuvem.ativa() or not self.usuario:
            return
        if not self.usuario.get("token"):
            messagebox.showinfo("Nuvem", "Você entrou sem internet. Clique em Sair e entre de novo quando a internet voltar.",
                                parent=self)
            return
        if self.sinc.pausada:
            self.sinc.iniciar(self.usuario["token"])
        else:
            self.sinc.ciclo()

    def recarregar_da_nuvem(self, chaves):
        """Depois de receber dados do outro gestor: atualiza o que está na tela."""
        if self.mes_atual and f"mes|{self.mes_atual['chave']}" in chaves and not self.alterado:
            try:
                self.abrir_mes(self.mes_atual["chave"], perguntar=False)
            except Exception:
                pass
        self.recalcular()
        for f in ("desenhar_caixa", "desenhar_contagem", "desenhar_pag"):
            try:
                getattr(self, f)()
            except Exception:
                pass

    # ------------------------------------------------------------ histórico de ações
    def _aba_historico(self, f):
        self._dica(f, "Tudo o que cada usuário faz fica registrado aqui, com data, hora e os dados da ação. "
                      "Duplo clique numa linha mostra os detalhes.")
        bar = self._barra(f)
        tk.Label(bar, text="Usuário", bg=BRANCO, fg=MUDO, font=self.f_pq).pack(side="left")
        self.v_his_user = tk.StringVar(value="Todos")
        self.cb_his_user = ttk.Combobox(bar, textvariable=self.v_his_user, state="readonly", width=16, values=["Todos"])
        self.cb_his_user.pack(side="left", padx=(6, 14))
        tk.Label(bar, text="Período", bg=BRANCO, fg=MUDO, font=self.f_pq).pack(side="left")
        self.v_his_per = tk.StringVar(value="Últimos 7 dias")
        ttk.Combobox(bar, textvariable=self.v_his_per, state="readonly", width=16,
                     values=["Hoje", "Últimos 7 dias", "Últimos 30 dias", "Tudo"]).pack(side="left", padx=(6, 14))
        for cb in bar.winfo_children():
            if isinstance(cb, ttk.Combobox):
                cb.bind("<<ComboboxSelected>>", lambda e: self.carregar_historico())
        Botao(bar, "Atualizar", self.carregar_historico, "suave", self.f_med).pack(side="left")
        self.lbl_his = tk.Label(bar, text="", bg=BRANCO, fg=MUDO, font=self.f_pq)
        self.lbl_his.pack(side="right")
        fr, self.tv_his = self._tree(f, ("Quando", "Usuário", "Ação", "Onde", "Detalhes"), (130, 110, 230, 230, 420))
        fr.pack(fill="both", expand=True)
        self.tv_his.bind("<Double-1>", lambda e: self._detalhe_historico())
        self._his_dados = {}

    def carregar_historico(self):
        if not hasattr(self, "tv_his"):
            return
        tok = (self.usuario or {}).get("token")
        if not nuvem.ativa() or not tok:
            self.lbl_his.configure(text="O histórico fica na nuvem: entre com internet para ver.")
            return
        import datetime
        per = self.v_his_per.get()
        agora = datetime.datetime.now(datetime.timezone.utc)
        desde = {"Hoje": agora.astimezone().replace(hour=0, minute=0, second=0, microsecond=0),
                 "Últimos 7 dias": agora - datetime.timedelta(days=7),
                 "Últimos 30 dias": agora - datetime.timedelta(days=30)}.get(per)
        quem = None if self.v_his_user.get() == "Todos" else self.v_his_user.get()
        self.lbl_his.configure(text="carregando...")

        def buscar():
            return nuvem.rpc("dre_acoes", p_token=tok, p_limite=1000, p_usuario=quem,
                             p_desde=desde.isoformat() if desde else None) or []

        def mostrar(lst, erro):
            if erro:
                self.lbl_his.configure(text=f"Não consegui carregar: {erro}")
                return
            self.tv_his.delete(*self.tv_his.get_children())
            self._his_dados = {}
            nomes = set()
            for i, a in enumerate(lst):
                q = nuvem.data_iso(a["quando"]).astimezone()
                det = a.get("detalhe")
                resumo = ""
                if isinstance(det, dict):
                    pedacos = []
                    for k, v in det.items():
                        if isinstance(v, list):
                            pedacos.append(f"{k}: {'; '.join(str(x) for x in v[:3])}{' …' if len(v) > 3 else ''}")
                        elif isinstance(v, dict):
                            pedacos.append(f"{k}: {len(v)} campo(s)")
                        else:
                            pedacos.append(f"{k}: {v}")
                    resumo = " · ".join(pedacos)
                iid = str(i)
                self._his_dados[iid] = a
                nomes.add(a.get("usuario_nome") or "")
                self.tv_his.insert("", "end", iid=iid, values=(q.strftime("%d/%m/%Y %H:%M"), a.get("usuario_nome") or "",
                                                               a["acao"], a.get("parte") or "", resumo[:300]),
                                   tags=("par",) if i % 2 else ())
            vals = ["Todos"] + sorted(nomes | set(self.cb_his_user.cget("values")) - {"Todos", ""})
            self.cb_his_user.configure(values=vals)
            self.lbl_his.configure(text=f"{len(lst)} ação(ões)")
        self.sinc._em_segundo_plano(buscar, mostrar)

    def _detalhe_historico(self):
        sel = self.tv_his.selection()
        if not sel:
            return
        a = self._his_dados.get(sel[0])
        if not a:
            return
        import datetime
        top = tk.Toplevel(self)
        top.title("Detalhes da ação")
        top.configure(bg=BRANCO, padx=20, pady=16)
        top.transient(self)
        top.geometry(f"640x460+{self.winfo_rootx() + 200}+{self.winfo_rooty() + 120}")
        q = nuvem.data_iso(a["quando"]).astimezone()
        tk.Label(top, text=a["acao"].capitalize(), bg=BRANCO, fg=PRETO, font=self.f_h2).pack(anchor="w")
        tk.Label(top, text=f"{a.get('usuario_nome') or ''} · {q:%d/%m/%Y %H:%M:%S}" + (f" · {a['parte']}" if a.get("parte") else ""),
                 bg=BRANCO, fg=DOURADO, font=self.f_med).pack(anchor="w", pady=(0, 10))
        txt = tk.Text(top, font=self.f_txt, bd=0, bg=CAMPO, wrap="word", padx=10, pady=8)
        txt.pack(fill="both", expand=True)
        txt.insert("1.0", json.dumps(a.get("detalhe"), ensure_ascii=False, indent=2) if a.get("detalhe") else "Sem detalhes.")
        txt.configure(state="disabled")
        top.bind("<Escape>", lambda e: top.destroy())

    # ------------------------------------------------------------ login
    def entrou(self, u):
        self.usuario = u
        for w in self.box_usuario.winfo_children():
            w.destroy()
        tk.Label(self.box_usuario, text=u["nome"], bg=FUNDO, fg=PRETO, font=self.f_semi).pack(side="left")
        links = ([("Usuários", lambda: login.GerenciarUsuarios(self))] if u["admin"] else []) + \
                [("Trocar senha", self.trocar_minha_senha), ("Sair", self.sair)]
        for txt, cmd in links:
            tk.Label(self.box_usuario, text="·", bg=FUNDO, fg=MUDO, font=self.f_pq).pack(side="left", padx=6)
            l_ = tk.Label(self.box_usuario, text=txt, bg=FUNDO, fg=MUDO, font=self.f_pq, cursor="hand2")
            l_.pack(side="left")
            l_.bind("<Button-1>", lambda e=None, c=cmd: c())
            l_.bind("<Enter>", lambda e=None, w=l_: w.configure(fg=PRETO))
            l_.bind("<Leave>", lambda e=None, w=l_: w.configure(fg=MUDO))
        self.deiconify()
        self.lift()
        self.focus_force()
        self.after(300, self.animar_caixa)
        if nuvem.ativa():
            self.sinc.estado = nuvem.ler_estado()
            self.sinc.iniciar(u.get("token"))
            self.atualizar_status_nuvem()

    def trocar_minha_senha(self):
        d = Dialogo(self, "Trocar minha senha", [("Senha atual", "atual", "senha", "", None), ("Nova senha", "nova", "senha", "", None),
                                                 ("Confirmar", "conf", "senha", "", None)], ("Salvar",))
        r = d.resultado
        if not r:
            return
        if r["nova"] != r["conf"]:
            messagebox.showwarning("Trocar senha", "As senhas novas não são iguais.", parent=self)
            return
        tok = self.usuario.get("token")
        try:
            if nuvem.ativa():
                if not tok:
                    messagebox.showwarning("Trocar senha", "Para trocar a senha é preciso estar com internet.", parent=self)
                    return
                nuvem.rpc("dre_trocar_senha", p_token=tok, p_atual=r["atual"], p_nova=r["nova"])
                login.guardar_cache(self.usuario, r["nova"])
            else:
                if not login.conferir(self.usuario["usuario"], r["atual"]):
                    messagebox.showwarning("Trocar senha", "A senha atual não confere.", parent=self)
                    return
                login.trocar_senha(self.usuario["usuario"], r["nova"])
        except (nuvem.ErroNuvem, ValueError) as e:
            messagebox.showwarning("Trocar senha", str(e), parent=self)
            return
        messagebox.showinfo("Trocar senha", "Senha alterada.", parent=self)

    def sair(self):
        self.salvar_tudo(aviso=False)
        try:
            self.sinc.envio_final()
        except Exception:
            pass
        tok = (self.usuario or {}).get("token")
        if tok and nuvem.ativa():
            try:
                nuvem.enviar_acoes(tok)
                nuvem.rpc("dre_sair", timeout=8, p_token=tok)
            except nuvem.ErroNuvem:
                pass
            nuvem.esquecer_token(self.usuario["usuario"])
        self.sinc.parar()
        self.usuario = None
        self.withdraw()
        login.TelaLogin(self, self.entrou, self.ao_fechar)


if __name__ == "__main__":
    app = App()
    app.withdraw()                                   # o app só aparece depois do login
    passe = login.usar_passe()                       # reaberto por uma atualização: entra direto
    if passe:
        app.after(100, lambda: app.entrou(passe))
    else:
        login.TelaLogin(app, app.entrou, app.ao_fechar)
    app.mainloop()
