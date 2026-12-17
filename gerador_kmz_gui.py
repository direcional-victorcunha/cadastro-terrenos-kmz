# -*- coding: utf-8 -*-
"""Gerador de KMZ do Cadastro de Terrenos - janela standalone (visual no padrão do Raio-X)."""
import datetime as dt
import json
import os
import sys
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import atualizacao_programa as ap
import gerar_kmz_cadastro as g
import icone_dados
import monday_api as m
import visual as v
from tkinterdnd2 import DND_FILES, TkinterDnD
from versao import VERSAO

EXTENSOES = (".xlsx", ".xlsm", ".csv")

try:  # janela nítida em telas com escala > 100%
    import ctypes
    ctypes.windll.shcore.SetProcessDpiAwareness(1)
except Exception:
    pass

TEMAS = {
    "claro": {
        "bg": "#e9ecea", "sup": "#ffffff", "linha": "#d5dcd9", "hover": "#eef1ef", "txt": "#17201d",
        "fraco": "#55635e", "acento": "#f06a28", "acento_forte": "#c2410c", "acento_s": "#fde7dc",
        "acento_txt": "#a33f0b", "ok": "#1f7a4d", "ok_s": "#dcf3e6", "alerta": "#8a5a00", "alerta_s": "#fff4d6",
        "perigo": "#b42318", "perigo_s": "#fde8e8",
    },
    "escuro": {
        "bg": "#0f1316", "sup": "#192024", "linha": "#2c3438", "hover": "#222a2e", "txt": "#e6e9ea",
        "fraco": "#97a3a8", "acento": "#f06a28", "acento_forte": "#c2410c", "acento_s": "#3b2012",
        "acento_txt": "#ff9a62", "ok": "#5fd39a", "ok_s": "#123324", "alerta": "#e0a526", "alerta_s": "#382a0e",
        "perigo": "#f87171", "perigo_s": "#3b1818",
    },
}
FONTE = "Segoe UI"
# Página "My access tokens" da conta Direcional no Monday (Developers → My access tokens).
URL_PAGINA_TOKEN = "https://direcional-team.monday.com/apps/manage/tokens"
GRUPOS = (
    ("DESCARTADO", "Descartado", "visível apenas de perto"),
    ("ANÁLISE", "Em análise", "zoom intermediário"),
    ("OUTROS", "Demais status", "visível de longe"),
)


def pasta_desktop():
    """Área de Trabalho do usuário (mesmo quando o OneDrive a redireciona)."""
    try:
        import ctypes
        import uuid
        fid = (ctypes.c_ubyte * 16).from_buffer_copy(uuid.UUID("B4BFCC3A-DB2C-424C-B029-7FE99A87C641").bytes_le)
        buf = ctypes.c_wchar_p()
        if ctypes.windll.shell32.SHGetKnownFolderPath(ctypes.byref(fid), 0, None, ctypes.byref(buf)) == 0 and buf.value:
            return buf.value
    except Exception:
        pass
    return os.path.join(os.path.expanduser("~"), "Desktop")


def recurso(nome):
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, nome)


def arq_config():
    pasta = m.pasta_dados_usuario()
    os.makedirs(pasta, exist_ok=True)
    novo = os.path.join(pasta, "config.json")
    if not os.path.isfile(novo):
        legado = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "GeradorKMZ", "config.json")
        if os.path.isfile(legado):
            return legado
    return novo


def _salvar_arq_config():
    pasta = m.pasta_dados_usuario()
    os.makedirs(pasta, exist_ok=True)
    return os.path.join(pasta, "config.json")


def descricao_nivel(v):
    return "de longe" if v <= 3 else "médio" if v <= 6 else "de perto" if v <= 8 else "bem de perto"


class Slider(tk.Canvas):
    """Controle deslizante de 1 a 10 (trilho, parte preenchida e bolinha), no tom do tema."""

    def __init__(self, pai, var, cor, comando, **kw):
        super().__init__(pai, height=30, bg=cor("sup"), highlightthickness=0, bd=0, cursor="hand2", **kw)
        self.var, self.cor, self.comando, self.ativo = var, cor, comando, True
        self.bind("<Configure>", lambda e: self.desenhar())
        self.bind("<Button-1>", self.mover)
        self.bind("<B1-Motion>", self.mover)

    def x_de(self, v):
        w = max(self.winfo_width(), 60)
        return 12 + (w - 24) * (v - 1) / 9

    def mover(self, e):
        if not self.ativo:
            return
        w = max(self.winfo_width(), 60)
        v = round(1 + 9 * min(max((e.x - 12) / (w - 24), 0), 1))
        if v != self.var.get():
            self.var.set(v)
            self.comando(v)
            self.desenhar()

    def definir_ativo(self, ativo):
        self.ativo = ativo
        self.configure(cursor="hand2" if ativo else "arrow")
        self.desenhar()

    def desenhar(self):
        self.delete("all")
        c, y = self.cor, 15
        x = self.x_de(self.var.get())
        w = max(self.winfo_width(), 60)
        cor_ativa = c("acento") if self.ativo else c("linha")
        self.create_line(12, y, w - 12, y, fill=c("linha"), width=5, capstyle="round")
        self.create_line(12, y, x, y, fill=cor_ativa, width=5, capstyle="round")
        for i in range(1, 11):  # marcas
            xi = self.x_de(i)
            self.create_oval(xi - 1.5, y - 1.5, xi + 1.5, y + 1.5, fill=c("sup"), outline="")
        self.create_oval(x - 9, y - 9, x + 9, y + 9, fill=c("sup"), outline=cor_ativa, width=3)


class App(TkinterDnD.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"Cadastro de Terrenos · v{VERSAO}")
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w = min(700, max(600, int(sw * 0.86)))
        h = min(740, max(500, int(sh * 0.84)))
        x = max((sw - w) // 2, 0)
        y = max((sh - h) // 2 - 15, 0)
        self.geometry(f"{w}x{h}+{x}+{y}")
        self.minsize(min(600, sw - 40), min(460, sh - 80))
        try:  # ícone embutido no código: aparece em qualquer .exe, sem arquivos ao lado
            self._icone = tk.PhotoImage(data=icone_dados.ICONE_JANELA)
            self.iconphoto(True, self._icone)
        except Exception:
            pass
        self.arrastando = False
        self.drop_target_register(DND_FILES)
        self.dnd_bind("<<Drop>>", self.soltou)
        self.dnd_bind("<<DropEnter>>", lambda e: self.hover_drop(True))
        self.dnd_bind("<<DropLeave>>", lambda e: self.hover_drop(False))
        cfg = {}
        try:
            with open(arq_config(), encoding="utf-8") as f_cfg:
                cfg = json.load(f_cfg)
        except (OSError, ValueError):
            pass
        self.tema = cfg.get("tema", "claro")
        self.xlsx = tk.StringVar(value=cfg.get("xlsx", ""))
        self.pasta = tk.StringVar(value=pasta_desktop())  # sempre começa na Área de Trabalho
        self.leve = tk.BooleanVar(value=True)
        self.fonte = tk.StringVar(value=cfg.get("fonte", "monday"))
        self.teste = tk.BooleanVar(value=False)
        self.opcoes = tk.BooleanVar(value=False)
        self.trava = None  # última leitura da trava (dict) ou None
        self.trava_msg = "Consultando cota da API…"
        self.consultando = False
        self.niveis = {k: tk.IntVar(value=g.ZOOM_PADRAO[k]) for k, _, _ in GRUPOS}
        self.saida = ""
        self.ocupado = False
        self.msgs = []
        self.resumo = None
        self._atualizacao = None
        self._atualizada_de = ""  # versão anterior, quando esta abertura é logo depois de atualizar
        self.situacao_versao = tk.StringVar(value="conferindo atualização…")
        self.acesso_txt = tk.StringVar(value="")
        self._portao_tela = None
        self._portao_ultimo = None
        self._area_miolo = None
        self._pronta = None
        self.montar()
        self._ao_abrir()  # antes do portão: ele precisa saber se há versão pronta para perguntar depois
        self._portao()
        threading.Thread(target=self._checar_atualizacao, daemon=True).start()

    # ------------------------------------------------------------------ estrutura
    def cor(self, k):
        return TEMAS[self.tema][k]

    def salvar_cfg(self):
        try:
            with open(_salvar_arq_config(), "w", encoding="utf-8") as f_cfg:
                json.dump(
                    {"tema": self.tema, "xlsx": self.xlsx.get(), "pasta": self.pasta.get(), "fonte": self.fonte.get()},
                    f_cfg,
                )
        except OSError:
            pass

    def montar(self):
        for w in self.winfo_children():
            w.destroy()
        c = self.cor
        self.configure(bg=c("bg"))
        # faixa de cima, com filete laranja embaixo
        topo = tk.Frame(self, bg=c("sup"))
        topo.pack(fill="x")
        self._filete_topo = tk.Frame(self, bg=c("acento"), height=3)
        self._filete_topo.pack(fill="x")
        self.faixa_atualizacao = tk.Frame(self, bg=c("ok_s"))
        if self._atualizacao is not None:
            self._preencher_faixa_atualizacao(*self._atualizacao)
        try:
            self._logo = tk.PhotoImage(data=icone_dados.ICONE_LOGO)
            tk.Label(topo, image=self._logo, bg=c("sup")).pack(side="left", padx=(20, 10), pady=6)
        except Exception:
            pass
        bloco = tk.Frame(topo, bg=c("sup"))
        bloco.pack(side="left", pady=5)
        tk.Label(bloco, text="Cadastro de Terrenos", bg=c("sup"), fg=c("txt"), font=(FONTE, 12, "bold")).pack(anchor="w")
        tk.Label(bloco, text="Monday  →  Excel (.xlsx)  →  Google Earth (.kmz)", bg=c("sup"), fg=c("fraco"),
                 font=(FONTE, 8)).pack(anchor="w")
        self.botao(topo, "☾" if self.tema == "claro" else "☀", self.alternar_tema, estilo="icone", largura=36
                   ).pack(side="right", padx=18)

        rodape = tk.Frame(self, bg=c("sup"), highlightthickness=1, highlightbackground=c("linha"))
        rodape.pack(side="bottom", fill="x")
        tk.Label(rodape, text=f"Versão {VERSAO}", bg=c("sup"), fg=c("txt"), font=(FONTE, 8, "bold")
                 ).pack(side="left", padx=(16, 0), pady=5)
        tk.Label(rodape, textvariable=self.situacao_versao, bg=c("sup"), fg=c("fraco"), font=(FONTE, 8)
                 ).pack(side="left", padx=(6, 0), pady=5)
        tk.Label(rodape, textvariable=self.acesso_txt, bg=c("sup"), fg=c("ok"), font=(FONTE, 8, "bold")
                 ).pack(side="right", padx=(0, 16), pady=5)

        # área rolável para nunca cortar conteúdo em telas menores ou com opções abertas
        area_scroll = tk.Frame(self, bg=c("bg"))
        area_scroll.pack(fill="both", expand=True)
        self._area_miolo = area_scroll
        cv = tk.Canvas(area_scroll, bg=c("bg"), highlightthickness=0, bd=0)
        sb = ttk.Scrollbar(area_scroll, orient="vertical", command=cv.yview)
        cv.configure(yscrollcommand=sb.set)
        cv.pack(side="left", fill="both", expand=True)

        corpo = tk.Frame(cv, bg=c("bg"))
        win_id = cv.create_window((0, 0), window=corpo, anchor="n")

        def _ajustar_scroll(_=None):
            cw, ch = max(cv.winfo_width(), 1), max(cv.winfo_height(), 1)
            rh = corpo.winfo_reqheight()
            cv.configure(scrollregion=(0, 0, cw, max(rh, ch)))
            cv.xview_moveto(0)
            precisa = rh > ch
            if precisa and not sb.winfo_ismapped():
                sb.pack(side="right", fill="y")
            elif not precisa and sb.winfo_ismapped():
                sb.pack_forget()

        def _centralizar(largura_cv):
            if not cv.winfo_exists():
                return
            w = max(largura_cv, 1)
            cv.itemconfigure(win_id, width=min(w, 780))
            cv.coords(win_id, w / 2, 0)
            _ajustar_scroll()

        corpo.bind("<Configure>", _ajustar_scroll)
        cv.bind("<Configure>", lambda e: _centralizar(e.width))
        self.after_idle(lambda: cv.winfo_exists() and _centralizar(cv.winfo_width()))

        def _rolar(e):
            if corpo.winfo_reqheight() > cv.winfo_height():
                cv.yview_scroll(int(-1 * (e.delta / 120)), "units")
        self.bind_all("<MouseWheel>", _rolar)

        pad_corpo = tk.Frame(corpo, bg=c("bg"))
        pad_corpo.pack(fill="both", expand=True, padx=20, pady=(6, 6))
        corpo = pad_corpo

        self.cartao(corpo, "1", "Origem dos dados", "Monday via API ou planilha local",
                    lambda f: self.conteudo_origem(f))
        self.cartao(corpo, "2", "Pasta de saída", "onde salvar a planilha e o KMZ",
                    lambda f: self.linha_arquivo(f, self.pasta, self.esc_pasta, "Escolher pasta"))

        lk = tk.Label(corpo, text=("▾  Ocultar opções de visualização" if self.opcoes.get() else "▸  Opções de visualização (zoom no Google Earth)"),
                      bg=c("bg"), fg=c("acento_txt"), font=(FONTE, 8, "bold"), cursor="hand2")
        lk.pack(anchor="w", pady=(0, 6), padx=4)
        lk.bind("<Button-1>", lambda e: self.alternar_opcoes())

        def conteudo_altura(f):
            v.Marca(f, "Modo leve: exibir pontos conforme o zoom (recomendado)", self.leve, self.cor, c("sup"),
                    comando=self.atualiza_altura).pack(anchor="w", pady=(0, 6))
            self.linhas_altura = []
            for chave, nome, dica in GRUPOS:
                self.linha_nivel(f, chave, nome, dica)
            self.atualiza_altura()
        if self.opcoes.get():
            self.cartao(corpo, "3", "Zoom no Google Earth",
                        "1 = longe  ·  10 = perto", conteudo_altura)
        else:
            self.linhas_altura = []

        acao = tk.Frame(corpo, bg=c("bg"))
        acao.pack(fill="x", pady=(0, 6))
        self.btn = self.botao(acao, self.texto_botao(), self.iniciar, estilo="primario", largura=220)
        self.btn.pack(side="left")
        if self._atualizacao and self._atualizacao[0].get("critica"):
            self.btn.configure(state="disabled", text="Atualização obrigatória")
        self.btn_pasta = self.botao(acao, "Abrir pasta", self.abrir_pasta, estilo="secundario", largura=105)
        self.btn_pasta.pack(side="left", padx=10)
        if not self.saida:
            self.btn_pasta.configure(state="disabled")
        self.barra = v.Barra(corpo, self.cor, c("bg"))
        self.barra.pack(fill="x", pady=(0, 6))

        self.quadro_resumo = tk.Frame(corpo, bg=c("bg"))
        self.quadro_resumo.pack(fill="x")
        reg = tk.Frame(corpo, bg=c("bg"))
        reg.pack(fill="both", expand=True, pady=(4, 0))
        cx = v.Cartao(reg, c("bg"), c("sup"), c("linha"), raio=12, pad=4)
        cx.pack(fill="both", expand=True)
        self.log = tk.Text(cx.interno, height=2, bg=c("sup"), fg=c("fraco"), relief="flat", font=(FONTE, 8),
                           padx=8, pady=3, state="disabled", wrap="word", bd=0, highlightthickness=0)
        self.log.pack(fill="both", expand=True)
        if not self.msgs:
            self.escrever("Pronto para gerar.", guardar=False)
        for m in self.msgs:
            self.escrever(m, guardar=False)
        if self.resumo:
            self.mostrar_resumo(self.resumo)
        if self.fonte.get() == "monday" and self.trava is None and not self.consultando:
            self.after(400, self.atualizar_trava)
        if self._portao_ultimo is not None:
            self._tela_portao(*self._portao_ultimo)

    # ------------------------------------------------------------------ componentes
    def botao(self, pai, texto, comando, estilo="secundario", largura=None):
        c = self.cor
        fundo_pai = c("bg")
        try:
            fundo_pai = pai.cget("bg")
        except Exception:
            pass
        if estilo == "primario":
            cores = dict(bg=c("acento"), fg="#ffffff", hover=c("acento_forte"), dis_bg=c("linha"), dis_fg=c("fraco"))
            return v.Botao(pai, texto, comando, cores, (FONTE, 10, "bold"), fundo_pai, px=14, py=10, largura=largura, raio=12)
        if estilo == "icone":
            cores = dict(bg=c("sup"), fg=c("fraco"), hover=c("hover"))
            return v.Botao(pai, texto, comando, cores, (FONTE, 12), fundo_pai, px=6, py=4, largura=largura, raio=10)
        if estilo == "fantasma":
            cores = dict(bg=c("sup"), fg=c("fraco"), hover=c("hover"))
            return v.Botao(pai, texto, comando, cores, (FONTE, 8, "bold"), fundo_pai, px=8, py=6, largura=largura, raio=10)
        if estilo == "perigo":
            cores = dict(bg=c("sup"), fg=c("perigo"), hover=c("hover"), borda=c("perigo"), dis_bg=c("sup"), dis_fg=c("fraco"))
            return v.Botao(pai, texto, comando, cores, (FONTE, 8, "bold"), fundo_pai, py=8, largura=largura, raio=10)
        if estilo == "perigo_cheio":
            cores = dict(bg=c("perigo"), fg="#ffffff", hover=c("perigo"), dis_bg=c("linha"), dis_fg=c("fraco"))
            return v.Botao(pai, texto, comando, cores, (FONTE, 8, "bold"), fundo_pai, py=8, largura=largura, raio=10)
        cores = dict(bg=c("sup"), fg=c("txt"), hover=c("hover"), borda=c("linha"), dis_bg=c("sup"), dis_fg=c("fraco"))
        return v.Botao(pai, texto, comando, cores, (FONTE, 8, "bold"), fundo_pai, px=12, py=8, largura=largura, raio=10)

    def cartao(self, pai, numero, titulo, subtitulo, conteudo):
        c = self.cor
        card = v.Cartao(pai, c("bg"), c("sup"), c("linha"), raio=14, pad=6)
        card.pack(fill="x", pady=(0, 6))
        i = card.interno
        cab = tk.Frame(i, bg=c("sup"))
        cab.pack(fill="x", padx=8, pady=(2, 4))
        bola = tk.Canvas(cab, width=24, height=24, bg=c("sup"), highlightthickness=0, bd=0)
        bola.create_oval(1, 1, 23, 23, fill=c("acento_s"), outline=c("acento_s"))
        bola.create_text(12, 12, text=numero, fill=c("acento_txt"), font=(FONTE, 8, "bold"))
        bola.pack(side="left")
        tk.Label(cab, text=titulo, bg=c("sup"), fg=c("txt"), font=(FONTE, 9, "bold")).pack(side="left", padx=(8, 8))
        lbl_sub = tk.Label(cab, text=subtitulo, bg=c("sup"), fg=c("fraco"), font=(FONTE, 8), anchor="w", justify="left")
        lbl_sub.pack(side="left", fill="x", expand=True)
        cab.bind("<Configure>", lambda e, l=lbl_sub: l.configure(wraplength=max(e.width - 170, 140)))
        interno = tk.Frame(i, bg=c("sup"))
        interno.pack(fill="x", padx=8, pady=(0, 6))
        conteudo(interno)

    # ------------------------------------------------------------------ origem (Monday / planilha)
    def texto_botao(self):
        if self.fonte.get() != "monday":
            return "Gerar KMZ"
        if self.trava:
            return f"Baixar e gerar KMZ  ·  ~{self.trava['chamadas']:,} chamadas".replace(",", ".")
        return "Baixar e gerar KMZ"

    def conteudo_origem(self, pai):
        c = self.cor
        v.Segmentado(pai, (("monday", "Baixar do Monday"), ("planilha", "Planilha local")), self.fonte.get(),
                     self.trocar_fonte, self.cor, c("sup")).pack(fill="x", pady=(0, 8))
        if self.fonte.get() == "planilha":
            self.area_soltar(pai)
        else:
            self.painel_monday(pai)

    def alternar_opcoes(self):
        self.opcoes.set(not self.opcoes.get())
        self.montar()

    def trocar_fonte(self, v):
        if v != self.fonte.get():
            self.fonte.set(v)
            self.salvar_cfg()
            self.montar()

    def painel_monday(self, pai):
        c = self.cor
        tok = m.carregar_token()
        linha = tk.Frame(pai, bg=c("sup"))
        linha.pack(fill="x", pady=(0, 6))
        if tok:
            v.Pilula(linha, "✓  Token salvo",
                     c("ok_s"), c("ok"), c("sup"), (FONTE, 8, "bold"), px=10, py=4).pack(side="left")
            self.botao(linha, "Trocar", self.trocar_token, estilo="fantasma").pack(side="left", padx=(4, 0))
            self.botao(linha, "↻ Atualizar", self.atualizar_trava, estilo="fantasma").pack(side="right")
            v.Marca(linha, "Modo teste (250 itens)", self.teste, self.cor, c("sup"), comando=self.atualizar_trava,
                    fonte=(FONTE, 8)).pack(side="right", padx=(0, 10))
        else:
            tk.Label(linha, text="Informe seu token do Monday:", bg=c("sup"), fg=c("txt"), font=(FONTE, 8)).pack(anchor="w")
            l2 = tk.Frame(pai, bg=c("sup"))
            l2.pack(fill="x", pady=(0, 8))
            self.var_token = tk.StringVar()
            self.campo(l2, self.var_token, show="∙", compacto=True).pack(side="left", fill="x", expand=True)
            self.botao(l2, "Salvar token", self.salvar_token_ui).pack(side="left", padx=(10, 0))
            l3 = tk.Frame(pai, bg=c("sup"))
            l3.pack(fill="x", pady=(0, 8))
            self.botao(l3, "Abrir página de tokens no Monday", self.abrir_pagina_token).pack(side="left")
            tk.Label(l3, text="copie e cole acima", bg=c("sup"), fg=c("fraco"), font=(FONTE, 8)
                     ).pack(side="left", padx=(10, 0))
            v.Marca(pai, "Modo teste (250 itens)", self.teste, self.cor, c("sup"), comando=self.atualizar_trava,
                    fonte=(FONTE, 8)).pack(anchor="w", pady=(0, 6))

        self.quadro_numeros = v.Cartao(pai, c("sup"), c("bg"), c("linha"), raio=12, pad=4)
        self.quadro_numeros.pack(fill="x")

        self.barra_trava = tk.Canvas(pai, height=34, bg=c("sup"), highlightthickness=0, bd=0)
        self.barra_trava.pack(fill="x", pady=(4, 2))
        self.barra_trava.bind("<Configure>", lambda e: self.desenhar_trava())

        self.banner_trava = tk.Frame(pai, bg=c("sup"), padx=2, pady=2)
        self.banner_trava.pack(fill="x", pady=(2, 0))
        self.lbl_trava = tk.Label(self.banner_trava, text=self.trava_msg, bg=c("sup"), fg=c("fraco"),
                                  font=(FONTE, 8), anchor="w", justify="left")
        self.lbl_trava.pack(fill="x")
        self.banner_trava.bind("<Configure>", lambda e: self.lbl_trava.configure(wraplength=max(e.width - 22, 200)))

        self.area_forcar = tk.Frame(pai, bg=c("sup"))
        self.area_forcar.pack(fill="x")
        self.mostrar_trava()

    def abrir_pagina_token(self):
        import webbrowser
        webbrowser.open(URL_PAGINA_TOKEN)

    def trocar_token(self):
        if not messagebox.askyesno("Trocar token", "Deseja remover o token salvo e informar outro?"):
            return
        m.remover_token()
        self.trava = None
        self.acesso_txt.set("")
        self._portao()

    def salvar_token_ui(self):
        t = self.var_token.get().strip()
        if len(t) < 20:
            return messagebox.showwarning("Token", "Cole o token completo do Monday (Developers → My access tokens).")
        m.salvar_token(t)
        self.trava = None
        self.montar()

    def desenhar_trava(self):
        z = getattr(self, "barra_trava", None)
        if z is None or not z.winfo_exists():
            return
        c = self.cor
        z.delete("all")
        w, h = max(z.winfo_width(), 120), 34
        y1, y2, r = 4, 15, 5
        v.rrect(z, 0, y1, w, y2, r, fill=c("linha"), outline="")
        t = self.trava
        if t:
            esc = lambda val: max(0, min(w, w * val / m.LIMITE_DIARIO))
            x_uso = esc(t["uso"])
            x_fim = esc(t["uso"] + t["estimado"])
            x_teto = esc(t["teto"])
            if w - x_teto > 4:
                v.rrect(z, x_teto, y1, w, y2, r, fill=c("alerta_s"), outline="")
            if x_uso > 4:
                v.rrect(z, 0, y1, max(x_uso, 10), y2, r, fill=c("acento"), outline="")
            if x_fim - x_uso > 2:
                cor_pux = c("ok") if t["ok"] else c("perigo")
                v.rrect(z, max(x_uso - 4, 0), y1, max(x_fim, x_uso + 8), y2, r, fill=cor_pux, outline="")
            z.create_line(x_teto, 1, x_teto, y2 + 3, fill=c("alerta"), width=2)
            # legenda limpa embaixo da barra (largura medida para nunca encavalar)
            from tkinter import font as tkfont
            f_leg = tkfont.Font(font=(FONTE, 8))
            leg = [("acento", "Usado"), ("ok" if t["ok"] else "perigo", "Esta consulta"), ("alerta", f"Teto {m.LIMITE_DIARIO - m.RESERVA:,}".replace(",", "."))]
            x = 2
            for cor_k, txt in leg:
                z.create_oval(x, 22, x + 7, 29, fill=c(cor_k), outline="")
                z.create_text(x + 11, 25, text=txt, anchor="w", fill=c("fraco"), font=(FONTE, 8))
                x += 11 + f_leg.measure(txt) + 16
        z.create_text(w, 25, text=f"Limite: {m.LIMITE_DIARIO:,}/dia".replace(",", "."), anchor="e", fill=c("fraco"), font=(FONTE, 8))

    def atualizar_trava(self):
        tok = m.carregar_token()
        if self.consultando or not tok:
            return
        self.consultando = True
        self.trava_msg = "Consultando cota da API…"
        if getattr(self, "lbl_trava", None) is not None and self.lbl_trava.winfo_exists():
            self.banner_trava.configure(bg=self.cor("sup"))
            self.lbl_trava.config(text=self.trava_msg, bg=self.cor("sup"), fg=self.cor("fraco"))
        limite = 250 if self.teste.get() else None

        def tarefa():
            try:
                t = m.previa_trava(tok, limite)
                fmt = lambda n: f"{n:,}".replace(",", ".")
                if t["ok"]:
                    msg = f"✓ Liberado · {fmt(t['alvo'])} terrenos (~{fmt(t['chamadas'])} chamadas · reserva {fmt(m.RESERVA)}/dia)."
                else:
                    msg = (f"✗ Limite atingido: uso atual ({fmt(t['uso'])}) + reserva ({fmt(t['estimado'])}) "
                           f"excede o teto de {fmt(t['teto'])}. Aguarde a renovação diária.")
                self.trava, self.trava_msg = t, msg
            except Exception as e:
                self.trava, self.trava_msg = None, f"Falha ao consultar a API: {e}"
            self.consultando = False
            self.after(0, self.mostrar_trava)
        threading.Thread(target=tarefa, daemon=True).start()

    def mostrar_trava(self):
        qn = getattr(self, "quadro_numeros", None)
        if qn is None or not qn.winfo_exists():
            return
        c, t = self.cor, self.trava
        ok = bool(t and t["ok"])
        fmt = lambda n: f"{n:,}".replace(",", ".")
        interno = qn.interno
        for w in interno.winfo_children():
            w.destroy()
        for w in self.area_forcar.winfo_children():
            w.destroy()
        if t:
            sobra = t["teto"] - t["uso"] - t["estimado"]
            blocos = [("CONSUMO HOJE", fmt(t["uso"]), f"de {fmt(m.LIMITE_DIARIO)}/dia", c("txt")),
                      ("ESTA CONSULTA", "~" + fmt(t["chamadas"]), f"chamadas · margem {fmt(t['estimado'])}", c("acento_txt")),
                      ("SALDO DISPONÍVEL", fmt(sobra) if sobra >= 0 else "−" + fmt(-sobra), f"teto {fmt(t['teto'])}",
                       c("ok") if ok else c("perigo"))]
        else:
            blocos = [("CONSUMO HOJE", "—", "consultando…", c("fraco")),
                      ("ESTA CONSULTA", "—", "chamadas", c("fraco")),
                      ("SALDO DISPONÍVEL", "—", "teto diário", c("fraco"))]
        for i, (rot, grande, pequeno, cor_g) in enumerate(blocos):
            col = i * 2
            interno.grid_columnconfigure(col, weight=1, uniform="n")
            cel = tk.Frame(interno, bg=c("bg"), padx=10, pady=6)
            cel.grid(row=0, column=col, sticky="nsew")
            tk.Label(cel, text=rot, bg=c("bg"), fg=c("fraco"), font=(FONTE, 8, "bold")).pack(anchor="w")
            tk.Label(cel, text=grande, bg=c("bg"), fg=cor_g, font=(FONTE, 13, "bold")).pack(anchor="w", pady=(1, 0))
            tk.Label(cel, text=pequeno, bg=c("bg"), fg=c("fraco"), font=(FONTE, 8)).pack(anchor="w")
            if i < 2:
                tk.Frame(interno, bg=c("linha"), width=1).grid(row=0, column=col + 1, sticky="ns", pady=6)
        bg_b = c("sup")
        fg_b = c("ok") if ok else (c("perigo") if t else c("fraco"))
        self.banner_trava.configure(bg=bg_b)
        self.lbl_trava.configure(text=self.trava_msg, bg=bg_b, fg=fg_b)
        if t and not ok:
            self.botao(self.area_forcar, "⚠  Forçar extração…", self.pedir_forcar, estilo="perigo").pack(anchor="w", pady=(8, 0))
        if getattr(self, "btn", None) is not None and self.btn.winfo_exists() and not self.ocupado:
            self.btn.configure(text=self.texto_botao())
        self.desenhar_trava()

    def pedir_forcar(self):
        """Confirmação forte: só libera a extração forçada depois de digitar FORÇAR."""
        t = self.trava
        if not t or self.ocupado:
            return
        c = self.cor
        fmt = lambda n: f"{n:,}".replace(",", ".")
        d = tk.Toplevel(self)
        d.title("Confirmar extração forçada")
        d.configure(bg=c("sup"))
        d.transient(self)
        d.resizable(False, False)
        corpo = tk.Frame(d, bg=c("sup"))
        corpo.pack(padx=28, pady=22)
        tk.Label(corpo, text="⚠  Extração forçada", bg=c("sup"), fg=c("perigo"), font=(FONTE, 12, "bold")).pack(anchor="w")
        tk.Label(corpo, text="Esta operação ultrapassa o teto diário de segurança da API.",
                 bg=c("sup"), fg=c("txt"), font=(FONTE, 8), wraplength=440, justify="left").pack(anchor="w", pady=(6, 10))
        for rot, val in (("Consumo hoje", f"{fmt(t['uso'])} de {fmt(m.LIMITE_DIARIO)}"),
                         ("Esta consulta", f"~{fmt(t['chamadas'])} chamadas (margem {fmt(t['estimado'])})"),
                         ("Teto de segurança", f"{fmt(t['teto'])}  (reserva {fmt(m.RESERVA)}/dia)")):
            l = tk.Frame(corpo, bg=c("sup"))
            l.pack(fill="x", pady=1)
            tk.Label(l, text=rot, bg=c("sup"), fg=c("fraco"), font=(FONTE, 8), width=18, anchor="w").pack(side="left")
            tk.Label(l, text=val, bg=c("sup"), fg=c("txt"), font=(FONTE, 8, "bold")).pack(side="left")
        tk.Label(corpo, text="Estourar o limite diário bloqueia a API do Monday até o dia seguinte e interrompe "
                 "outras automações (webhooks e painéis). Continue apenas se for urgente.",
                 bg=c("alerta_s"), fg=c("alerta"), font=(FONTE, 8), wraplength=440, justify="left", padx=12, pady=10
                 ).pack(fill="x", pady=(10, 10))
        tk.Label(corpo, text="Digite FORÇAR para confirmar:", bg=c("sup"), fg=c("txt"),
                 font=(FONTE, 8)).pack(anchor="w")
        var = tk.StringVar()
        self.campo(corpo, var, compacto=True).pack(fill="x", pady=(4, 12))
        botoes = tk.Frame(corpo, bg=c("sup"))
        botoes.pack(fill="x")

        def confirmar():
            d.destroy()
            self.iniciar(forcar=True)
        ok_btn = self.botao(botoes, "Forçar extração", confirmar, estilo="perigo_cheio", largura=155)
        ok_btn.pack(side="right")
        ok_btn.configure(state="disabled")
        self.botao(botoes, "Cancelar", d.destroy, estilo="secundario", largura=120).pack(side="right", padx=10)
        var.trace_add("write", lambda *a: ok_btn.configure(
            state="normal" if var.get().strip().upper() in ("FORÇAR", "FORCAR") else "disabled"))
        d.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - d.winfo_width()) // 2
        y = self.winfo_rooty() + max((self.winfo_height() - d.winfo_height()) // 3, 20)
        d.geometry(f"+{x}+{y}")
        d.grab_set()

    def area_soltar(self, pai):
        """Caixa tracejada: arraste o arquivo para cá ou clique para escolher."""
        c = self.cor
        self.zona = tk.Canvas(pai, height=76, bg=c("sup"), highlightthickness=0, bd=0, cursor="hand2")
        self.zona.pack(fill="x")
        self.zona.bind("<Configure>", lambda e: self.desenhar_zona())
        self.zona.bind("<Button-1>", lambda e: self.esc_xlsx())
        self.xlsx.trace_add("write", lambda *a: self.zona.winfo_exists() and self.desenhar_zona())

    def hover_drop(self, ligado):
        self.arrastando = ligado
        if getattr(self, "zona", None) is not None and self.zona.winfo_exists():
            self.desenhar_zona()

    def desenhar_zona(self):
        z, c = self.zona, self.cor
        z.delete("all")
        w, h = max(z.winfo_width(), 100), 76
        escolhido = self.xlsx.get() and os.path.isfile(self.xlsx.get())
        borda = c("acento") if self.arrastando else (c("ok") if escolhido else c("linha"))
        fundo = c("acento_s") if self.arrastando else (c("ok_s") if escolhido else c("bg"))
        v.rrect(z, 2, 2, w - 2, h - 2, 14, fill=fundo, outline=borda, width=2, dash=(6, 4))
        if escolhido:
            z.create_text(w / 2, 24, text="✓  " + os.path.basename(self.xlsx.get()), fill=c("ok"), font=(FONTE, 9, "bold"))
            z.create_text(w / 2, 46, text=self.xlsx.get(), fill=c("fraco"), font=(FONTE, 8))
            z.create_text(w / 2, 62, text="arraste outro arquivo ou clique para trocar", fill=c("fraco"), font=(FONTE, 8))
        else:
            z.create_text(w / 2, 28, text="Arraste a planilha aqui" if not self.arrastando else "Solte para carregar",
                          fill=c("acento_txt") if self.arrastando else c("txt"), font=(FONTE, 9, "bold"))
            z.create_text(w / 2, 50, text=".xlsx ou .csv  ·  ou clique para selecionar", fill=c("fraco"), font=(FONTE, 8))

    def soltou(self, evento):
        self.hover_drop(False)
        for caminho in self.tk.splitlist(evento.data):
            if caminho.lower().endswith(EXTENSOES) and os.path.isfile(caminho):
                self.definir_planilha(caminho)
                return evento.action
        messagebox.showwarning("Arquivo não aceito", "Solte um arquivo Excel (.xlsx) ou CSV (.csv).")
        return evento.action

    def definir_planilha(self, caminho):
        self.xlsx.set(caminho)
        self.salvar_cfg()

    def campo(self, pai, var, show=None, compacto=False):
        c = self.cor
        pad = 4 if compacto else 6
        ipady = 2 if compacto else 4
        cx = v.Cartao(pai, c("sup"), c("bg"), c("linha"), raio=10 if compacto else 12, pad=pad)
        e = tk.Entry(cx.interno, textvariable=var, bg=c("bg"), fg=c("txt"), relief="flat", font=(FONTE, 8),
                     insertbackground=c("txt"), highlightthickness=0, bd=0, show=show or "")
        e.pack(fill="x", padx=6, pady=2 if compacto else 3, ipady=ipady)
        return cx

    def linha_arquivo(self, pai, var, comando, rotulo):
        c = self.cor
        linha = tk.Frame(pai, bg=c("sup"))
        linha.pack(fill="x")
        self.campo(linha, var, compacto=True).pack(side="left", fill="x", expand=True)
        self.botao(linha, rotulo, comando, estilo="secundario").pack(side="left", padx=(10, 0))

    def linha_nivel(self, pai, chave, nome, dica):
        c = self.cor
        var = self.niveis[chave]
        linha = tk.Frame(pai, bg=c("sup"))
        linha.pack(fill="x", pady=2)
        rot = tk.Frame(linha, bg=c("sup"), width=175, height=42)
        rot.pack(side="left")
        rot.pack_propagate(False)
        tk.Label(rot, text=nome, bg=c("sup"), fg=c("txt"), font=(FONTE, 8, "bold")).pack(anchor="w")
        tk.Label(rot, text=dica, bg=c("sup"), fg=c("fraco"), font=(FONTE, 8)).pack(anchor="w")
        pill = tk.Canvas(linha, width=116, height=26, bg=c("sup"), highlightthickness=0, bd=0)
        pill.pack(side="right")

        def desenhar_pill():
            pill.delete("all")
            v.rrect(pill, 1, 1, 115, 25, 12, fill=c("acento_s"), outline=c("acento_s"))
            pill.create_text(58, 13, text=f"{var.get()} · {descricao_nivel(var.get())}",
                             fill=c("acento_txt"), font=(FONTE, 8, "bold"))

        escala = Slider(linha, var, self.cor, lambda _v: desenhar_pill())
        desenhar_pill()
        escala.pack(side="left", fill="x", expand=True, padx=12)
        self.linhas_altura.append((escala, pill))

    def atualiza_altura(self):
        for escala, pill in self.linhas_altura:
            escala.definir_ativo(self.leve.get())

    def mostrar_resumo(self, r):
        for w in self.quadro_resumo.winfo_children():
            w.destroy()
        c = self.cor
        itens = [(f"{r['no_kmz']:,}".replace(",", ".") + " terrenos no KMZ", "ok"),
                 (f"{r['sem_coord']} sem coordenada", "alerta"), (f"{r['sem_status']} sem status", "alerta"),
                 (f"{r.get('fora_brasil', 0)} fora do Brasil", "alerta")]
        if r.get("monday"):
            mo = r["monday"]
            itens.insert(1, (f"{mo['chamadas']} chamadas à API  ·  painel {mo['uso_antes']:,} → {mo['uso_depois']:,}".replace(",", "."), "ok"))
        pilulas = [v.Pilula(self.quadro_resumo, texto, c(tipo + "_s"), c(tipo), c("bg"), (FONTE, 8, "bold"))
                   for texto, tipo in itens]

        def _organizar(_=None):
            if not self.quadro_resumo.winfo_exists():
                return
            larg_disp = max(self.quadro_resumo.winfo_width(), 400)
            for p in pilulas:
                p.pack_forget()
            for w in self.quadro_resumo.winfo_children():
                if isinstance(w, tk.Frame):
                    w.destroy()
            x, linha_f = 0, None
            for p in pilulas:
                pw = p.winfo_reqwidth() + 8
                if linha_f is None or (x > 0 and x + pw > larg_disp):
                    linha_f = tk.Frame(self.quadro_resumo, bg=c("bg"))
                    linha_f.pack(fill="x", pady=(0, 4))
                    x = 0
                p.pack(in_=linha_f, side="left", padx=(0, 8))
                x += pw

        self.quadro_resumo.bind("<Configure>", lambda e: _organizar())
        _organizar()

    def escrever(self, msg, guardar=True):
        def _w():
            self.log.configure(state="normal")
            self.log.insert("end", msg + "\n")
            self.log.see("end")
            self.log.configure(state="disabled")
        if guardar:
            self.msgs.append(msg)
        if threading.current_thread() is threading.main_thread():
            _w()  # direto: evita escrever duas vezes se a janela for remontada (troca de tema)
        else:
            self.after(0, _w)

    # ------------------------------------------------------------------ ações
    def alternar_tema(self):
        self.tema = "escuro" if self.tema == "claro" else "claro"
        self.salvar_cfg()
        self.montar()

    def esc_xlsx(self):
        f = filedialog.askopenfilename(title="Planilha do Cadastro", filetypes=[
            ("Excel ou CSV", "*.xlsx *.xlsm *.csv"), ("Excel", "*.xlsx *.xlsm"), ("CSV", "*.csv")])
        if f:
            self.definir_planilha(f)

    def esc_pasta(self):
        d = filedialog.askdirectory(title="Pasta de saída")
        if d:
            self.pasta.set(d)

    def abrir_pasta(self):
        if self.saida:
            os.startfile(os.path.dirname(self.saida))

    def iniciar(self, forcar=False):
        if self.ocupado:
            return
        monday = self.fonte.get() == "monday"
        if monday:
            if not m.carregar_token():
                return messagebox.showwarning("Atenção", "Cole e salve o token do Monday primeiro.")
            if self.trava is not None and not self.trava["ok"] and not forcar:
                return messagebox.showwarning("Trava de segurança", self.trava_msg)
        elif not os.path.isfile(self.xlsx.get()):
            return messagebox.showwarning("Atenção", "Arraste ou escolha a planilha (.xlsx ou .csv).")
        if not os.path.isdir(self.pasta.get()):
            return messagebox.showwarning("Atenção", "Escolha a pasta de saída.")
        self.salvar_cfg()
        hoje = dt.date.today().strftime("%d.%m.%Y")
        saida = os.path.join(self.pasta.get(), f"Cadastro Terrenos {hoje}.kmz")
        self.ocupado = True
        self.msgs = []
        self.resumo = None
        for w in self.quadro_resumo.winfo_children():
            w.destroy()
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")
        self.btn.configure(state="disabled", text="Processando…")
        self.barra.configure(mode="indeterminate")
        self.barra.start(12)
        zoom = {k: v.get() for k, v in self.niveis.items()}
        if monday:
            xlsx = os.path.join(self.pasta.get(), f"Cadastro Monday {hoje}.xlsx")
            threading.Thread(target=self.rodar_monday, args=(xlsx, saida, self.leve.get(), zoom,
                                                             250 if self.teste.get() else None, forcar), daemon=True).start()
        else:
            threading.Thread(target=self.rodar, args=(self.xlsx.get(), saida, self.leve.get(), zoom), daemon=True).start()

    def progresso(self, lidos, total):
        def _p():
            self.barra.stop()
            self.barra.configure(mode="determinate", maximum=max(total, 1), value=lidos)
        self.after(0, _p)

    def rodar_monday(self, xlsx, saida, leve, zoom, limite, forcar=False):
        try:
            self.escrever("EXTRAÇÃO FORÇADA: limite de segurança ignorado." if forcar else
                          "Consultando dados no Monday…")
            p = m.puxar_e_salvar(m.carregar_token(), xlsx, limite=limite, log=self.escrever, progresso=self.progresso,
                                 forcar=forcar)
            self.escrever(f"Planilha salva: {xlsx}")
            self.after(0, lambda: (self.barra.configure(mode="indeterminate"), self.barra.start(12)))
            r = g.gerar(xlsx, saida, self.escrever, leve=leve, zoom=zoom)
            r["monday"] = p
            self.saida, self.resumo = saida, r
            self.escrever(f"\nPRONTO!\nPlanilha: {xlsx}\nKMZ: {saida}")
            self.trava = None
            self.after(0, lambda: (self.mostrar_resumo(r), self.btn_pasta.configure(state="normal"), self.atualizar_trava()))
            os.startfile(os.path.dirname(saida))
        except Exception as e:
            self.escrever(f"\nERRO: {e}")
            self.after(0, lambda: messagebox.showerror("Erro", str(e)))
        finally:
            self.ocupado = False
            self.after(0, lambda: (self.barra.stop(), self.barra.configure(mode="determinate", value=0),
                                   self.btn.configure(state="normal", text=self.texto_botao())))

    def rodar(self, xlsx, saida, leve, zoom):
        try:
            r = g.gerar(xlsx, saida, self.escrever, leve=leve, zoom=zoom)
            self.saida = saida
            self.resumo = r
            self.escrever(f"\nPRONTO! Arquivo salvo em:\n{saida}")
            self.after(0, lambda: (self.mostrar_resumo(r), self.btn_pasta.configure(state="normal")))
            os.startfile(os.path.dirname(saida))
        except Exception as e:
            self.escrever(f"\nERRO: {e}")
            self.after(0, lambda: messagebox.showerror("Erro", str(e)))
        finally:
            self.ocupado = False
            self.after(0, lambda: (self.barra.stop(), self.barra.configure(mode="determinate", value=0), self.btn.configure(state="normal", text=self.texto_botao())))

    # ------------------------------------------------------------------ atualização automática
    def _checar_atualizacao(self):
        info = ap.verificar()
        if not info or not info.get("confere"):
            if not self._atualizada_de:
                self.after(0, lambda: self.situacao_versao.set("em dia"))
            return
        self.after(0, lambda: self.situacao_versao.set(f"versão {info['versao']} disponível"))
        if not info.get("pode_trocar"):
            self.after(0, lambda: self._exibir_atualizacao(info, None))
            return
        try:
            nova = ap.baixar(info)
        except Exception as e:
            self.after(0, lambda: self.situacao_versao.set(f"versão {info['versao']} disponível · falha ao baixar: {e}"))
            return
        self.after(0, lambda: self._exibir_atualizacao(info, nova))

    # ------------------------------------------------------------------ portão de acesso
    def _portao(self):
        """Toda abertura: confere no Monday (token da própria pessoa) antes de liberar qualquer modo."""
        tok = m.carregar_token()
        if not tok:
            self._tela_portao("🔑", "Conecte sua conta do Monday",
                              "Cole seu token pessoal de acesso (salvo apenas neste computador).\n"
                              "Monday → Foto do perfil → Developers → My access tokens.", campo=True)
            return
        self._tela_portao(None, "Validando acesso…",
                          "Verificando usuário e permissão no quadro Cadastro de Terrenos.")

        def tarefa():
            r = m.conferir_acesso(tok)
            self.after(0, lambda: self._resultado_acesso(r))
        threading.Thread(target=tarefa, daemon=True).start()

    def _resultado_acesso(self, r):
        if r["situacao"] == "liberado":
            nome_curto = str(r["nome"]).split("@")[0]
            self.acesso_txt.set(f"✓ {nome_curto} · {dt.datetime.now():%H:%M}")
            self._portao_ultimo = None
            if self._portao_tela is not None:
                self._portao_tela.destroy()
                self._portao_tela = None
            self.montar()  # o painel do Monday passa a mostrar "Token salvo"
        elif r["situacao"] == "sem_rede":
            self._tela_portao("📡", "Sem conexão com o Monday",
                              f"Verifique sua conexão com a internet e tente novamente.\n\n{r['motivo']}",
                              tentar=True)
        else:
            self._tela_portao("🔒", "Acesso não autorizado",
                              f"{r['motivo']}\n\nSolicite acesso ao quadro ou informe outro token abaixo.", campo=True)

    def _tela_portao(self, icone, titulo, texto, campo=False, tentar=False):
        """Cobre só o miolo: topo, faixa de atualização e rodapé continuam visíveis e clicáveis."""
        c = self.cor
        self._portao_ultimo = (icone, titulo, texto, campo, tentar)
        if self._portao_tela is not None:
            self._portao_tela.destroy()
        veu = tk.Frame(self._area_miolo or self, bg=c("bg"))
        veu.place(x=0, y=0, relwidth=1, relheight=1)
        veu.lift()
        self._portao_tela = veu
        caixa = v.Cartao(veu, c("bg"), c("sup"), c("linha"), raio=14, pad=10)
        caixa.place(relx=0.5, rely=0.45, anchor="center", width=460)
        dentro = tk.Frame(caixa.interno, bg=c("sup"))
        dentro.pack(fill="both", expand=True, padx=14, pady=12)
        if icone:
            tk.Label(dentro, text=icone, bg=c("sup"), font=(FONTE, 18)).pack(anchor="w")
        tk.Label(dentro, text=titulo, bg=c("sup"), fg=c("txt"), font=(FONTE, 11, "bold")).pack(anchor="w")
        tk.Label(dentro, text=texto, bg=c("sup"), fg=c("fraco"), font=(FONTE, 8), wraplength=410,
                 justify="left").pack(anchor="w", pady=(6, 0))
        acoes = tk.Frame(dentro, bg=c("sup"))
        if campo:
            self.var_token_portao = tk.StringVar()
            self.campo(dentro, self.var_token_portao, show="∙", compacto=True).pack(fill="x", pady=(12, 0))
            lk = tk.Label(dentro, text="Abrir página de tokens no Monday ↗", bg=c("sup"), fg=c("acento_txt"),
                          font=(FONTE, 8, "bold"), cursor="hand2")
            lk.pack(anchor="w", pady=(6, 0))
            lk.bind("<Button-1>", lambda e: self.abrir_pagina_token())
            self.botao(acoes, "Salvar e validar", self._salvar_token_portao, estilo="primario", largura=145).pack(side="right")
        if tentar:
            self.botao(acoes, "Tentar novamente", self._portao, largura=135).pack(side="right")
        if campo or tentar:
            self.botao(acoes, "Fechar", self.destroy, estilo="fantasma", largura=80).pack(side="right", padx=(0, 8))
        acoes.pack(anchor="e", pady=(16, 0))

    def _salvar_token_portao(self):
        t = self.var_token_portao.get().strip()
        if len(t) < 20:
            return messagebox.showwarning("Token", "Cole o token completo do Monday (Developers → My access tokens).")
        m.salvar_token(t)
        self._portao()

    def _ao_abrir(self):
        """Avisa o script da troca que abriu; mostra se acabou de atualizar e pergunta se há versão baixada."""
        antes = ap.marcar_que_abriu()
        if antes and ap.e_mais_nova(VERSAO, antes):
            self._atualizada_de = antes
            self.situacao_versao.set(f"atualizada agora (antes: {antes})")
        self._pronta = ap.pronta_para_instalar()
        if self._pronta is not None:
            self.after(60, lambda: self._perguntar_instalar(*self._pronta))

    def _perguntar_instalar(self, nova, versao, notas):
        """Pergunta antes de instalar a versão já baixada. "Agora não" segue nesta versão e pergunta na próxima abertura."""
        c = self.cor
        dlg = tk.Toplevel(self, bg=c("sup"))
        dlg.title("Atualização disponível")
        dlg.transient(self)
        dlg.resizable(False, False)
        caixa = tk.Frame(dlg, bg=c("sup"))
        caixa.pack(padx=24, pady=20)
        tk.Label(caixa, text=f"Atualização pronta: v{versao}", bg=c("sup"), fg=c("txt"), font=(FONTE, 10, "bold")
                 ).pack(anchor="w")
        tk.Label(caixa, text=f"Versão atual: {VERSAO}. A versão {versao} já foi baixada e verificada.", bg=c("sup"), fg=c("txt"),
                 font=(FONTE, 8)).pack(anchor="w", pady=(6, 0))
        if notas:
            tk.Label(caixa, text=f"Novidades: {notas}", bg=c("sup"), fg=c("txt"), font=(FONTE, 8),
                     wraplength=390, justify="left").pack(anchor="w", pady=(6, 0))
        tk.Label(caixa, text=f"Reinicia em ~15 s (restaura a v{VERSAO} em caso de falha).",
                 bg=c("sup"), fg=c("fraco"), font=(FONTE, 8),
                 wraplength=390, justify="left").pack(anchor="w", pady=(6, 0))
        acoes = tk.Frame(caixa, bg=c("sup"))
        acoes.pack(anchor="e", pady=(16, 0))
        self.botao(acoes, "Agora não", dlg.destroy, estilo="fantasma", largura=100).pack(side="left", padx=(0, 8))
        self.botao(acoes, "Instalar e reabrir", lambda: self._reiniciar_e_atualizar(nova), largura=160).pack(side="left")
        dlg.update_idletasks()
        x = self.winfo_rootx() + (self.winfo_width() - dlg.winfo_width()) // 2
        y = self.winfo_rooty() + (self.winfo_height() - dlg.winfo_height()) // 3
        dlg.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        dlg.grab_set()

    def _exibir_atualizacao(self, info, nova):
        self._atualizacao = (info, nova)
        self._preencher_faixa_atualizacao(info, nova)

    def _preencher_faixa_atualizacao(self, info, nova):
        c = self.cor
        for w in self.faixa_atualizacao.winfo_children():
            w.destroy()
        critica = bool(info.get("critica"))
        fundo = c("alerta_s") if critica else c("ok_s")
        cor_txt = c("alerta") if critica else c("ok")
        self.faixa_atualizacao.configure(bg=fundo)
        msg = f"Versão {info['versao']} pronta para instalar" if nova is not None else f"Versão {info['versao']} disponível"
        if info.get("notas"):
            msg += f" — {info['notas']}"
        if critica and info.get("motivo"):
            msg = f"Atualização obrigatória ({info['versao']}): {info['motivo']}"
        tk.Label(self.faixa_atualizacao, text=msg, bg=fundo, fg=cor_txt,
                 font=(FONTE, 8, "bold"), anchor="w", justify="left").pack(
            side="left", fill="x", expand=True, padx=(16, 8), pady=8
        )
        if not critica:
            self.botao(self.faixa_atualizacao, "Agora não", self.faixa_atualizacao.pack_forget,
                       estilo="fantasma", largura=90).pack(side="right", padx=(0, 12), pady=6)
        if nova is not None:
            self.botao(self.faixa_atualizacao, "Instalar e reabrir",
                       lambda: self._reiniciar_e_atualizar(nova),
                       largura=160).pack(side="right", padx=6, pady=6)
        else:
            import webbrowser
            self.botao(self.faixa_atualizacao, "Abrir download",
                       lambda: webbrowser.open(info["pagina"]),
                       largura=140).pack(side="right", padx=12, pady=6)
        if not self.faixa_atualizacao.winfo_ismapped():
            self.faixa_atualizacao.pack(fill="x", after=self._filete_topo)
        if critica and hasattr(self, "btn"):
            self.btn.configure(state="disabled", text="Atualização obrigatória")

    def _reiniciar_e_atualizar(self, nova):
        ap.instalar(nova)
        self.destroy()


def modo_teste(planilha, saida):
    """Uso interno: gera sem janela (confere se o .exe funciona). Grava o resultado ao lado do KMZ."""
    linhas = []
    try:
        r = g.gerar(planilha, saida, linhas.append)
        linhas.append("OK %s" % r["no_kmz"])
    except BaseException as e:  # noqa
        linhas.append("ERRO: %r" % (e,))
    open(saida + ".log.txt", "w", encoding="utf-8").write(" | ".join(linhas))


if __name__ == "__main__":
    if len(sys.argv) >= 4 and sys.argv[1] == "--gerar":
        modo_teste(sys.argv[2], sys.argv[3])
    elif not ap.trocando_agora():  # outra abertura está no meio de uma troca: esta só sai
        App().mainloop()
