# -*- coding: utf-8 -*-
"""Componentes visuais com cantos arredondados (tkinter puro, sem dependências) para o Cadastro Terrenos."""
import tkinter as tk
from tkinter import font as tkfont


def rrect(cv, x1, y1, x2, y2, r, **kw):
    """Retângulo de cantos arredondados desenhado como polígono suavizado."""
    r = max(0, min(r, (x2 - x1) / 2, (y2 - y1) / 2))
    pts = [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2, x2 - r, y2,
           x1 + r, y2, x1, y2, x1, y2 - r, x1, y1 + r, x1, y1]
    return cv.create_polygon(pts, smooth=True, **kw)


class Botao(tk.Canvas):
    """Botão arredondado. cores: bg, fg, hover, borda (opcional), dis_bg, dis_fg."""

    def __init__(self, pai, texto, comando, cores, fonte, fundo, px=20, py=10, largura=None, raio=12):
        self._f = tkfont.Font(font=fonte)
        self.texto, self.comando, self.cores, self.fonte, self.raio = texto, comando, cores, fonte, raio
        self.px, self.py, self.largura_min = px, py, largura or 0
        self._estado, self._hover = "normal", False
        super().__init__(pai, bg=fundo, highlightthickness=0, bd=0, cursor="hand2")
        self._medir()
        self.bind("<Enter>", lambda e: self._set_hover(True))
        self.bind("<Leave>", lambda e: self._set_hover(False))
        self.bind("<Button-1>", self._clicou)
        self.bind("<Configure>", lambda e: self._desenhar())

    def _medir(self):
        w = max(self._f.measure(self.texto) + 2 * self.px, self.largura_min)
        h = self._f.metrics("linespace") + 2 * self.py
        super().configure(width=w, height=h)

    def configure(self, cnf=None, **kw):
        if "state" in kw:
            self._estado = kw.pop("state")
            super().configure(cursor="hand2" if self._estado == "normal" else "arrow")
        if "text" in kw:
            self.texto = kw.pop("text")
            self._medir()
        if kw or cnf:
            super().configure(cnf, **kw)
        self._desenhar()
    config = configure

    def _set_hover(self, v):
        self._hover = v
        self._desenhar()

    def _clicou(self, _):
        if self._estado == "normal" and self.comando:
            self.comando()

    def _desenhar(self):
        self.delete("all")
        w, h, c = int(self["width"]), int(self["height"]), self.cores
        if self._estado != "normal":
            bg, fg, borda = c.get("dis_bg", c["bg"]), c.get("dis_fg", c["fg"]), c.get("borda")
        else:
            bg, fg, borda = (c["hover"] if self._hover else c["bg"]), c["fg"], c.get("borda")
        rrect(self, 1, 1, w - 1, h - 1, self.raio, fill=bg, outline=borda or bg, width=1)
        self.create_text(w / 2, h / 2, text=self.texto, fill=fg, font=self.fonte)


class Cartao(tk.Canvas):
    """Painel de fundo arredondado; o conteúdo vai em .interno."""

    def __init__(self, pai, fundo, preenchimento, borda, raio=16, pad=8):
        super().__init__(pai, bg=fundo, highlightthickness=0, bd=0, height=40, width=10)
        self.preench, self.borda, self.raio, self.pad = preenchimento, borda, raio, pad
        self.interno = tk.Frame(self, bg=preenchimento)
        self._janela = self.create_window(pad, pad, window=self.interno, anchor="nw")
        self.bind("<Configure>", self._no_canvas)
        self.interno.bind("<Configure>", self._no_interno)

    def _no_interno(self, _):
        h = self.interno.winfo_reqheight() + 2 * self.pad
        if int(self["height"]) != h:
            super().configure(height=h)

    def _no_canvas(self, e):
        self.itemconfigure(self._janela, width=max(e.width - 2 * self.pad, 10))
        self.delete("fundo")
        rrect(self, 1, 1, e.width - 1, e.height - 1, self.raio, fill=self.preench, outline=self.borda, width=1, tags="fundo")
        self.tag_lower("fundo")


class Pilula(tk.Canvas):
    """Etiqueta arredondada (chip)."""

    def __init__(self, pai, texto, bg, fg, fundo, fonte, px=12, py=5):
        f = tkfont.Font(font=fonte)
        w, h = f.measure(texto) + 2 * px, f.metrics("linespace") + 2 * py
        super().__init__(pai, width=w, height=h, bg=fundo, highlightthickness=0, bd=0)
        rrect(self, 1, 1, w - 1, h - 1, h / 2, fill=bg, outline=bg)
        self.create_text(w / 2, h / 2, text=texto, fill=fg, font=fonte)


class Segmentado(tk.Canvas):
    """Chave de duas ou mais opções, com a escolhida em destaque."""

    def __init__(self, pai, opcoes, atual, comando, cor, fundo):
        super().__init__(pai, height=44, bg=fundo, highlightthickness=0, bd=0, cursor="hand2")
        self.opcoes, self.atual, self.comando, self.cor = opcoes, atual, comando, cor
        self.bind("<Configure>", lambda e: self._desenhar())
        self.bind("<Button-1>", self._clicou)

    def _clicou(self, e):
        n = len(self.opcoes)
        i = min(max(int((e.x - 4) / max((self.winfo_width() - 8) / n, 1)), 0), n - 1)
        self.comando(self.opcoes[i][0])

    def _desenhar(self):
        self.delete("all")
        w, h, c, n = self.winfo_width(), 44, self.cor, len(self.opcoes)
        rrect(self, 1, 1, w - 1, h - 1, 14, fill=c("bg"), outline=c("linha"))
        seg = (w - 8) / n
        for i, (valor, rotulo) in enumerate(self.opcoes):
            ativo = valor == self.atual
            x1 = 4 + i * seg
            if ativo:
                rrect(self, x1, 4, x1 + seg, h - 4, 11, fill=c("acento"), outline=c("acento"))
            self.create_text(x1 + seg / 2, h / 2, text=rotulo, fill="#ffffff" if ativo else c("fraco"),
                             font=("Segoe UI", 10, "bold" if ativo else "normal"))


class Marca(tk.Canvas):
    """Caixa de marcar arredondada com texto."""

    def __init__(self, pai, texto, var, cor, fundo, comando=None, fonte=("Segoe UI", 10)):
        self._f = tkfont.Font(font=fonte)
        self.texto, self.var, self.cor, self.comando, self.fonte = texto, var, cor, comando, fonte
        super().__init__(pai, bg=fundo, highlightthickness=0, bd=0, cursor="hand2",
                         width=self._f.measure(texto) + 34, height=26)
        self.bind("<Button-1>", self._alternar)
        var.trace_add("write", lambda *a: self.winfo_exists() and self._desenhar())
        self._desenhar()

    def _alternar(self, _):
        self.var.set(not self.var.get())
        if self.comando:
            self.comando()

    def _desenhar(self):
        self.delete("all")
        c, on = self.cor, self.var.get()
        rrect(self, 2, 4, 20, 22, 5, fill=c("acento") if on else c("sup"), outline=c("acento") if on else c("fraco"), width=2)
        if on:
            self.create_line(6, 13, 10, 17, 16, 8, fill="#ffffff", width=2, capstyle="round", joinstyle="round")
        self.create_text(30, 13, text=self.texto, anchor="w", fill=c("txt"), font=self.fonte)


class Barra(tk.Canvas):
    """Barra de progresso arredondada (determinada ou indeterminada)."""

    def __init__(self, pai, cor, fundo):
        super().__init__(pai, height=10, bg=fundo, highlightthickness=0, bd=0)
        self.cor, self.modo, self.maximo, self.valor, self._anim, self._pos = cor, "determinate", 100, 0, None, 0
        self.bind("<Configure>", lambda e: self._desenhar())

    def configure(self, cnf=None, **kw):
        self.modo = kw.pop("mode", self.modo)
        self.maximo = kw.pop("maximum", self.maximo)
        self.valor = kw.pop("value", self.valor)
        if kw or cnf:
            super().configure(cnf, **kw)
        self._desenhar()
    config = configure

    def start(self, ms=12):
        self.stop()
        self._passo()

    def _passo(self):
        self._pos = (self._pos + 0.012) % 1.3
        self._desenhar()
        self._anim = self.after(16, self._passo)

    def stop(self):
        if self._anim:
            self.after_cancel(self._anim)
            self._anim = None
        self._pos = 0
        self._desenhar()

    def _desenhar(self):
        self.delete("all")
        w, h, c = max(self.winfo_width(), 20), 10, self.cor
        rrect(self, 0, 1, w, h - 1, 4, fill=c("linha"), outline=c("linha"))
        if self._anim:
            ini = max(self._pos - 0.3, 0) * w
            fim = min(self._pos, 1) * w
            if fim - ini > 6:
                rrect(self, ini, 1, fim, h - 1, 4, fill=c("acento"), outline=c("acento"))
        elif self.valor and self.maximo:
            fim = max(w * min(self.valor / self.maximo, 1), 8)
            rrect(self, 0, 1, fim, h - 1, 4, fill=c("acento"), outline=c("acento"))
