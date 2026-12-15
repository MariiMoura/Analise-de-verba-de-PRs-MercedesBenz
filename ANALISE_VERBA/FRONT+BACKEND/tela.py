"""
Tela da Análise de PRs em Tkinter — roda no próprio Windows, sem navegador e sem Node.js.

Abrir: dois cliques em "abrir-tela.bat" (ou: pythonw tela.py).
Deixe o SAP GUI aberto e logado antes de clicar em "Rodar análise".

O analise_pr.py continua igual: a tela só troca VERSAO_PLANO, ARQUIVO_EXCEL e
DOWNLOADS pelo que foi escolhido e chama processar().
"""

import contextlib
import importlib
import io
import json
import logging
import queue
import sys
import threading
import traceback
from datetime import datetime
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox
from tkinter import font as tkfont

try:
    Image = importlib.import_module("PIL.Image")
    ImageTk = importlib.import_module("PIL.ImageTk")
except ImportError:  # opcional: se Pillow estiver instalado, redimensiona a foto do topo ao maximizar
    Image = None
    ImageTk = None

from planos import OPCOES_PLANO, ano_atual, codigo_sap, normalizar_config_plano, validar_ano

PASTA = Path(__file__).resolve().parent
ARQUIVO_CONFIG = PASTA / "tela_config.json"  # lembra as últimas escolhas
ARQUIVO_LOG = PASTA / "tela.log"


def caminho_recurso(relativo) -> Path:
    """Resolve arquivos externos tanto rodando em Python quanto no executável (PyInstaller)."""
    base = Path(getattr(sys, "_MEIPASS", PASTA.parent))
    return base / relativo


def _localizar_imagem_cabecalho() -> Path:
    candidatos = (
        caminho_recurso(Path("IMG") / "cabecalho.png"),
        caminho_recurso("cabecalho.png"),
        PASTA / "cabecalho.png",
    )
    for c in candidatos:
        if c.is_file():
            return c
    return candidatos[-1]


IMAGEM_CABECALHO = _localizar_imagem_cabecalho()
EXTENSOES_EXCEL = (".xlsx", ".xlsm", ".xls")

# Paleta Daimler Truck
COR = {
    "fundo": "#eef1f2",
    "cartao": "#fbfcfc",
    "borda": "#d3d7d9",
    "texto": "#0b1f28",
    "texto2": "#565e64",
    "suave": "#a3aaae",
    "painel": "#0b1f28",
    "painel2": "#27323c",
    "painel3": "#333f46",
    "campo": "#f1f3f4",
    "aviso_fundo": "#f6e4bd",
    "aviso_texto": "#c62828",
    "ok": "#2e9d6a",
    "erro": "#b23b33",
    "branco": "#ffffff",
}

sys.path.insert(0, str(PASTA))

# Com pythonw não existe terminal: o que iria para ele vai para tela.log.
if sys.stdout is None or sys.stderr is None:
    _saida_arquivo = open(ARQUIVO_LOG, "a", encoding="utf-8", buffering=1)
    sys.stdout = sys.stdout or _saida_arquivo
    sys.stderr = sys.stderr or _saida_arquivo


# =====================================================
# REGRAS DO FORMULÁRIO (as mesmas da versão web)
# =====================================================

def validar(tipo_plano: str, ano_plano: str, arquivo: str, pasta: str) -> dict[str, str]:
    erros: dict[str, str] = {}
    if tipo_plano not in OPCOES_PLANO:
        erros["tipo_plano"] = "Escolha o tipo de plano."
    else:
        try:
            validar_ano(ano_plano)
        except ValueError as erro:
            erros["tipo_plano"] = str(erro)
    if not arquivo:
        erros["arquivo"] = "Escolha o Excel das PRs."
    elif not arquivo.lower().endswith(EXTENSOES_EXCEL):
        erros["arquivo"] = "O arquivo de leitura precisa ser um Excel (.xlsx)."
    elif not Path(arquivo).is_file():
        erros["arquivo"] = "Arquivo não encontrado."
    if not pasta:
        erros["pasta"] = "Escolha a pasta dos TXTs."
    elif not Path(pasta).is_dir():
        erros["pasta"] = "Pasta não encontrada."
    return erros


# =====================================================
# EXECUÇÃO EM SEGUNDO PLANO (a tela não trava)
# =====================================================

class _SaidaParaFila(io.TextIOBase):
    """Manda os print() do script para a tela e continua gravando no terminal/log."""

    def __init__(self, fila: queue.Queue, original):
        self.fila = fila
        self.original = original
        self.resto = ""

    def write(self, texto: str) -> int:
        if self.original:
            try:
                self.original.write(texto)
            except Exception:
                pass
        self.resto += texto
        while "\n" in self.resto:
            linha, self.resto = self.resto.split("\n", 1)
            if linha.strip():
                self.fila.put(("log", linha.rstrip()))
        return len(texto)

    def flush(self) -> None:
        if self.original:
            with contextlib.suppress(Exception):
                self.original.flush()


class _HandlerParaFila(logging.Handler):
    def __init__(self, fila: queue.Queue):
        super().__init__()
        self.fila = fila

    def emit(self, record: logging.LogRecord) -> None:
        self.fila.put(("log", self.format(record)))


def rodar_analise(
    fila: queue.Queue,
    rotulo_botao: str,
    versao_sap: str,
    ano_plano: str,
    arquivo: str,
    pasta: str,
) -> None:
    handler = _HandlerParaFila(fila)
    handler.setFormatter(logging.Formatter("%(asctime)s | %(levelname)s | %(message)s", "%H:%M:%S"))
    com_iniciado = False
    try:
        try:  # o SAP GUI é acessado via COM; cada thread precisa inicializar o COM
            import pythoncom

            pythoncom.CoInitialize()
            com_iniciado = True
        except ImportError:
            pass

        with contextlib.redirect_stdout(_SaidaParaFila(fila, sys.stdout)):
            import analise_pr

            analise_pr = importlib.reload(analise_pr)  # começa sempre do zero
            logger = logging.getLogger("ANALISE_PR")
            logger.addHandler(handler)
            if logger.getEffectiveLevel() > logging.INFO:
                logger.setLevel(logging.INFO)

            analise_pr.VERSAO_PLANO = versao_sap
            analise_pr.ANO_PLANO = ano_plano
            analise_pr.ARQUIVO_EXCEL = str(Path(arquivo))
            analise_pr.DOWNLOADS = Path(pasta)

            print("=" * 60)
            print(f"INICIANDO AUTOMAÇÃO | plano {rotulo_botao} ({versao_sap}) | ano {ano_plano}")
            print(f"VERSAO_PLANO  = {analise_pr.VERSAO_PLANO}")
            print(f"ANO_PLANO     = {analise_pr.ANO_PLANO}")
            print(f"ARQUIVO_EXCEL = {analise_pr.ARQUIVO_EXCEL}")
            print(f"DOWNLOADS     = {analise_pr.DOWNLOADS}")
            print("=" * 60)
            analise_pr.processar()
            print("=" * 60)
            print("AUTOMAÇÃO FINALIZADA")
            print("=" * 60)
        fila.put(("fim", None))
    except Exception as erro:
        for linha in traceback.format_exc().splitlines():
            fila.put(("log", linha))
        fila.put(("erro", str(erro) or erro.__class__.__name__))
    finally:
        logging.getLogger("ANALISE_PR").removeHandler(handler)
        if com_iniciado:
            import pythoncom

            pythoncom.CoUninitialize()


# =====================================================
# PEÇAS DA TELA
# =====================================================

class Botao(tk.Label):
    """Botão feito com Label para as cores ficarem iguais em qualquer Windows."""

    def __init__(self, pai, texto, comando, estilo="claro", **kw):
        self.estilo = estilo
        self.comando = comando
        self.ativo = True
        kw.setdefault("padx", 16)
        kw.setdefault("pady", 7)
        super().__init__(pai, text=texto, cursor="hand2", **kw)
        self._pintar(False)
        self.bind("<Button-1>", lambda _e: self.ativo and self.comando())
        self.bind("<Enter>", lambda _e: self._pintar(True))
        self.bind("<Leave>", lambda _e: self._pintar(False))

    def _pintar(self, sobre: bool):
        if self.estilo == "escuro":
            fundo = COR["painel3"] if sobre and self.ativo else COR["painel"]
            if not self.ativo:
                fundo = COR["suave"]
            self.configure(bg=fundo, fg=COR["branco"], highlightthickness=0)
        else:
            fundo = COR["campo"] if sobre and self.ativo else COR["cartao"]
            self.configure(
                bg=fundo,
                fg=COR["texto"] if self.ativo else COR["suave"],
                highlightthickness=1,
                highlightbackground=COR["suave"],
            )

    def habilitar(self, ativo: bool):
        self.ativo = ativo
        self.configure(cursor="hand2" if ativo else "arrow")
        self._pintar(False)


class Tela(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("PR Analysis — Daimler Truck - C/C Budget")
        self.configure(bg=COR["fundo"])
        tela_w = self.winfo_screenwidth()
        tela_h = self.winfo_screenheight()
        largura = min(980, max(680, int(tela_w * 0.78)))
        altura = min(880, max(560, int(tela_h * 0.86)))
        pos_x = max(0, (tela_w - largura) // 2)
        pos_y = max(0, (tela_h - altura) // 2 - 20)
        self.geometry(f"{largura}x{altura}+{pos_x}+{pos_y}")
        self.minsize(min(640, max(480, tela_w - 40)), min(480, max(400, tela_h - 80)))
        self.resizable(True, True)
        self._altura_cab = 180 if tela_h < 800 else 210
        self._largura_img_cab = 0
        self._pil_img = None
        if Image is not None and IMAGEM_CABECALHO.is_file():
            with contextlib.suppress(Exception):
                self._pil_img = Image.open(IMAGEM_CABECALHO)

        self._fontes()
        self.tipo_plano = tk.StringVar()
        self.ano_plano = tk.StringVar(value=ano_atual())
        self.arquivo = tk.StringVar()
        self.pasta = tk.StringVar()
        self.tentou_rodar = False
        self.rodando = False
        self.fila: queue.Queue = queue.Queue()

        self._carregar_config()
        self._cabecalho()
        self._area_rolavel()
        self._formulario()
        self._andamento()
        self._atualizar()

        for var in (self.tipo_plano, self.ano_plano, self.arquivo, self.pasta):
            var.trace_add("write", lambda *_: self._atualizar())
        self.protocol("WM_DELETE_WINDOW", self._fechar)
        self.after(150, self._ler_fila)

    # ---------- aparência ----------
    def _fontes(self):
        familias = set(tkfont.families(self))
        corpo = next(
            (f for f in ("Corporate A", "CorporateA", "Source Serif 4", "Georgia") if f in familias),
            "TkDefaultFont",
        )
        mono = next((f for f in ("Consolas", "IBM Plex Mono", "DejaVu Sans Mono") if f in familias), "TkFixedFont")
        self.f = {
            "sobre": (corpo, 9, "bold"),
            "titulo": (corpo, 28, "bold"),
            "sub": (corpo, 11),
            "rotulo": (corpo, 12, "bold"),
            "texto": (corpo, 10),
            "botao": (corpo, 10, "bold"),
            "plano": (mono, 18, "bold"),
            "num": (mono, 10),
            "log": (mono, 9),
        }

    def _cabecalho(self):
        altura = self._altura_cab
        c = tk.Canvas(self, height=altura, bg=COR["painel"], highlightthickness=0)
        c.pack(fill="x")
        self._img_item = None
        if self._pil_img is None and IMAGEM_CABECALHO.is_file():
            self._img = tk.PhotoImage(file=str(IMAGEM_CABECALHO))
            self._img_item = c.create_image(0, 0, image=self._img, anchor="nw")
        elif self._pil_img is not None:
            self._img_item = c.create_image(0, 0, anchor="nw")
        x = 48
        y_base = altura - 22
        self._cab_sobre = c.create_text(
            x, y_base - 64, anchor="w", fill=COR["suave"], font=self.f["sobre"],
            text="D A I M L E R   T R U C K   ·   C / C   B U D G E T",
        )
        self._cab_titulo = c.create_text(
            x, y_base - 32, anchor="w", fill=COR["branco"], font=self.f["titulo"], text="PR Analysis",
        )
        self._cab_sub = c.create_text(
            x, y_base, anchor="w", fill=COR["suave"], font=self.f["sub"],
            text="Preencha as variáveis necessárias para a análise do budget.",
        )
        # selo de status
        self._selo_ponto = c.create_oval(0, y_base - 5, 10, y_base + 5, fill=COR["ok"], outline="")
        self._selo_texto = c.create_text(0, y_base, anchor="w", fill=COR["branco"],
                                         font=self.f["texto"], text="Pronto")
        self._canvas = c
        c.bind("<Configure>", self._redimensionar_cabecalho)

    def _redimensionar_cabecalho(self, event):
        w = max(event.width, 320)
        h = self._altura_cab
        y_base = h - 22
        x = max(24, min(64, int(w * 0.05)))
        c = self._canvas
        if self._pil_img is not None and ImageTk is not None and abs(w - self._largura_img_cab) >= 4:
            iw, ih = self._pil_img.size
            escala = max(w / iw, h / ih)
            nw, nh = max(1, int(iw * escala)), max(1, int(ih * escala))
            redim = self._pil_img.resize((nw, nh), Image.LANCZOS)
            esq = max(0, (nw - w) // 2)
            # Mantém o gradiente escuro da base sempre atrás do título ao maximizar
            topo = max(0, nh - h)
            recorte = redim.crop((esq, topo, esq + w, topo + h))
            self._img = ImageTk.PhotoImage(recorte)
            c.itemconfigure(self._img_item, image=self._img)
            c.coords(self._img_item, 0, 0)
            self._largura_img_cab = w
        elif self._img_item is not None and hasattr(self, "_img"):
            c.coords(self._img_item, max(0, (w - self._img.width()) // 2), 0)
        c.coords(self._cab_sobre, x, y_base - 64)
        c.coords(self._cab_titulo, x, y_base - 32)
        c.coords(self._cab_sub, x, y_base)
        c.coords(self._selo_ponto, w - 168, y_base - 5, w - 158, y_base + 5)
        c.coords(self._selo_texto, w - 150, y_base)

    def _area_rolavel(self):
        """Permite preencher 100% da janela ao maximizar e rolar em telas menores."""
        container = tk.Frame(self, bg=COR["fundo"])
        container.pack(fill="both", expand=True)
        self._scroll_canvas = tk.Canvas(container, bg=COR["fundo"], highlightthickness=0)
        self._scroll_barra = tk.Scrollbar(container, orient="vertical", command=self._scroll_canvas.yview)
        self._scroll_canvas.configure(yscrollcommand=self._scroll_barra.set)
        self._scroll_barra.pack(side="right", fill="y")
        self._scroll_canvas.pack(side="left", fill="both", expand=True)

        self._conteudo = tk.Frame(self._scroll_canvas, bg=COR["fundo"])
        self._janela_conteudo = self._scroll_canvas.create_window(
            (0, 0), window=self._conteudo, anchor="nw"
        )
        self._conteudo.bind("<Configure>", lambda _e: self._ajustar_layout())
        self._scroll_canvas.bind("<Configure>", lambda _e: self._ajustar_layout())
        self.bind_all("<MouseWheel>", self._rolar_mouse)
        self.bind_all("<Button-4>", lambda _e: self._scroll_canvas.yview_scroll(-1, "units"))
        self.bind_all("<Button-5>", lambda _e: self._scroll_canvas.yview_scroll(1, "units"))

    def _rolar_mouse(self, event):
        # Se o ponteiro estiver sobre a caixa de log, deixa o log rolar sozinho
        if event.widget == getattr(self, "log", None):
            return
        if self._scroll_canvas.bbox("all"):
            self._scroll_canvas.yview_scroll(int(-1 * (event.delta / 120)), "units")

    def _ajustar_layout(self):
        w = self._scroll_canvas.winfo_width()
        h = self._scroll_canvas.winfo_height()
        if w <= 1:
            return
        margem = max(16, min(96, int(w * 0.06)))
        if hasattr(self, "_form_externo"):
            self._form_externo.pack_configure(padx=margem)
        if hasattr(self, "_andamento_externo"):
            self._andamento_externo.pack_configure(padx=margem)
        if hasattr(self, "_aviso_label"):
            self._aviso_label.configure(wraplength=max(240, w - 2 * margem - 130))
        self._scroll_canvas.itemconfigure(self._janela_conteudo, width=w)
        req_h = self._conteudo.winfo_reqheight()
        self._scroll_canvas.itemconfigure(self._janela_conteudo, height=max(req_h, h))
        self._scroll_canvas.configure(scrollregion=(0, 0, w, max(req_h, h)))

    def _secao(self, pai, numero, titulo):
        linha = tk.Frame(pai, bg=COR["cartao"])
        linha.pack(fill="x")
        tk.Label(linha, text=numero, font=self.f["num"], fg=COR["texto2"], bg=COR["cartao"],
                 width=4, anchor="nw").pack(side="left", anchor="n", padx=(20, 8), pady=(16, 0))
        corpo = tk.Frame(linha, bg=COR["cartao"])
        corpo.pack(side="left", fill="x", expand=True, padx=(0, 20), pady=(14, 14))
        tk.Label(corpo, text=titulo, font=self.f["rotulo"], fg=COR["texto"], bg=COR["cartao"],
                 anchor="w").pack(fill="x")
        return corpo

    def _divisor(self, pai):
        tk.Frame(pai, bg=COR["borda"], height=1).pack(fill="x")

    def _campo_caminho(self, pai, var, vazio, texto_botao, comando):
        linha = tk.Frame(pai, bg=COR["cartao"])
        linha.pack(fill="x", pady=(10, 0))
        valor = tk.Label(linha, font=self.f["texto"], bg=COR["campo"], anchor="w", padx=12, pady=8,
                         highlightthickness=1, highlightbackground=COR["borda"])
        valor.pack(side="left", fill="x", expand=True)
        botao = Botao(linha, texto_botao, comando, font=self.f["botao"])
        botao.pack(side="left", padx=(8, 0))

        def mostrar(*_):
            caminho = var.get()
            valor.configure(text=caminho or vazio, fg=COR["texto"] if caminho else COR["texto2"])

        var.trace_add("write", mostrar)
        mostrar()
        erro = tk.Label(pai, font=self.f["texto"], fg=COR["erro"], bg=COR["cartao"], anchor="w")
        erro.depois_de = linha  # só aparece quando há erro
        return botao, erro

    def _formulario(self):
        externo = tk.Frame(self._conteudo, bg=COR["fundo"])
        externo.pack(fill="x", padx=48, pady=(20, 0))
        self._form_externo = externo
        cartao = tk.Frame(externo, bg=COR["cartao"], highlightthickness=1, highlightbackground=COR["borda"])
        cartao.pack(fill="x")

        # 01 tipo de plano
        s1 = self._secao(cartao, "01", "Tipo de plano")
        grade = tk.Frame(s1, bg=COR["cartao"])
        grade.pack(fill="x", pady=(8, 0))
        self.grade_planos = grade
        self.botoes_plano = {}
        for i, opcao in enumerate(OPCOES_PLANO):
            b = tk.Label(grade, text=opcao, font=self.f["plano"], pady=10, cursor="hand2",
                         highlightthickness=2)
            b.grid(row=0, column=i, sticky="ew",
                   padx=(0 if i == 0 else 3, 0 if i == len(OPCOES_PLANO) - 1 else 3))
            b.bind("<Button-1>", lambda _e, o=opcao: not self.rodando and self.tipo_plano.set(o))
            self.botoes_plano[opcao] = b
        for i in range(len(OPCOES_PLANO)):
            grade.columnconfigure(i, weight=1, uniform="p")

        # Campo de ano (aparece ao escolher FC, EA ou BP)
        self.frame_ano = tk.Frame(s1, bg=COR["cartao"])
        self.rotulo_ano = tk.Label(
            self.frame_ano, text="Ano (ex.: 2027):", font=self.f["texto"],
            bg=COR["cartao"], fg=COR["texto"],
        )
        self.rotulo_ano.pack(side="left", padx=(0, 8))
        self.entry_ano = tk.Entry(
            self.frame_ano, textvariable=self.ano_plano, font=self.f["num"], width=8,
            justify="center", bg=COR["campo"], fg=COR["texto"],
            relief="flat", highlightthickness=1, highlightbackground=COR["suave"],
        )
        self.entry_ano.pack(side="left", ipady=4)
        self.preview_sap = tk.Label(
            self.frame_ano, text="", font=self.f["num"], bg=COR["cartao"], fg=COR["texto2"],
        )
        self.preview_sap.pack(side="left", padx=(12, 0))

        self.erro_plano = tk.Label(s1, font=self.f["texto"], fg=COR["erro"], bg=COR["cartao"], anchor="w")
        self.erro_plano.depois_de = grade
        self._divisor(cartao)

        # 02 excel
        s2 = self._secao(cartao, "02", "Excel das PRs (arquivo de leitura)")
        self._aviso_label = tk.Label(
            s2,
            text="⚠ ATENÇÃO: Faça backup do arquivo. Ele será sobrescrito com os resultados da análise.",
            font=self.f["texto"], bg=COR["aviso_fundo"], fg=COR["aviso_texto"],
            padx=8, pady=3, justify="left", anchor="w",
        )
        self._aviso_label.pack(anchor="w", fill="x", pady=(6, 0))
        self.botao_arquivo, self.erro_arquivo = self._campo_caminho(
            s2, self.arquivo, "Nenhum arquivo escolhido", "Procurar arquivo", self._escolher_arquivo)
        self._divisor(cartao)

        # 03 pasta
        s3 = self._secao(cartao, "03", "Pasta dos TXTs de análise das PRs")
        self.botao_pasta, self.erro_pasta = self._campo_caminho(
            s3, self.pasta, "Nenhuma pasta escolhida", "Procurar pasta", self._escolher_pasta)
        self._divisor(cartao)

        rodape = tk.Frame(cartao, bg=COR["cartao"])
        rodape.pack(fill="x", padx=20, pady=16)
        self.botao_rodar = Botao(rodape, "▶  Rodar análise", self._rodar, estilo="escuro",
                                 font=self.f["botao"], pady=10)
        self.botao_rodar.pack(fill="x")

    def _andamento(self):
        externo = tk.Frame(self._conteudo, bg=COR["fundo"])
        externo.pack(fill="both", expand=True, padx=48, pady=(16, 20))
        self._andamento_externo = externo
        topo = tk.Frame(externo, bg=COR["fundo"])
        topo.pack(fill="x")
        tk.Label(topo, text="ANDAMENTO", font=self.f["num"], fg=COR["texto2"], bg=COR["fundo"]).pack(side="left")
        self.estado = tk.Label(topo, text="Nenhuma análise rodando.", font=self.f["texto"],
                               fg=COR["texto2"], bg=COR["fundo"])
        self.estado.pack(side="right")
        caixa = tk.Frame(externo, bg=COR["painel"])
        caixa.pack(fill="both", expand=True, pady=(6, 0))
        barra = tk.Scrollbar(caixa)
        barra.pack(side="right", fill="y")
        self.log = tk.Text(caixa, height=8, font=self.f["log"], bg=COR["painel"], fg="#dfe4e6",
                           insertbackground=COR["branco"], relief="flat", padx=12, pady=10,
                           wrap="word", yscrollcommand=barra.set, state="disabled")
        self.log.pack(side="left", fill="both", expand=True)
        barra.configure(command=self.log.yview)
        self.log.tag_configure("erro", foreground="#f0a29c")
        self._escrever("O andamento da análise aparece aqui.")

    # ---------- ações ----------
    def _escolher_arquivo(self):
        atual = Path(self.arquivo.get()) if self.arquivo.get() else None
        caminho = filedialog.askopenfilename(
            parent=self, title="Escolher o Excel das PRs",
            initialdir=str(atual.parent) if atual and atual.parent.is_dir() else str(Path.home() / "Downloads"),
            filetypes=[("Excel", "*.xlsx *.xlsm *.xls")],
        )
        if caminho:
            self.arquivo.set(str(Path(caminho)))

    def _escolher_pasta(self):
        atual = self.pasta.get()
        caminho = filedialog.askdirectory(
            parent=self, title="Escolher a pasta dos TXTs",
            initialdir=atual if atual and Path(atual).is_dir() else str(Path.home() / "Downloads"),
        )
        if caminho:
            self.pasta.set(str(Path(caminho)))

    def _rodar(self):
        self.tentou_rodar = True
        erros = validar(self.tipo_plano.get(), self.ano_plano.get(), self.arquivo.get(), self.pasta.get())
        self._atualizar()
        if erros or self.rodando:
            return
        opcao = self.tipo_plano.get()
        ano = validar_ano(self.ano_plano.get())
        versao_sap = codigo_sap(opcao, ano)
        ok = messagebox.askyesno(
            "Rodar análise",
            f"Plano {opcao} (SAP: {versao_sap}) · Ano {ano}.\n\n"
            f"O arquivo abaixo será SOBRESCRITO com os resultados:\n"
            f"{self.arquivo.get()}\n\nO SAP está aberto e logado? Deseja continuar?",
            parent=self,
        )
        if not ok:
            return
        self._salvar_config()
        self.rodando = True
        self.inicio = datetime.now()
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")
        self._status("Rodando…", COR["aviso_fundo"])
        self._atualizar()
        threading.Thread(
            target=rodar_analise,
            args=(self.fila, opcao, versao_sap, ano, self.arquivo.get(), self.pasta.get()),
            daemon=True,
        ).start()

    def _ler_fila(self):
        try:
            while True:
                tipo, valor = self.fila.get_nowait()
                if tipo == "log":
                    self._escrever(valor)
                elif tipo == "fim":
                    self._terminar(None)
                elif tipo == "erro":
                    self._terminar(valor)
        except queue.Empty:
            pass
        self.after(150, self._ler_fila)

    def _terminar(self, erro):
        self.rodando = False
        duracao = datetime.now() - self.inicio
        minutos, segundos = divmod(int(duracao.total_seconds()), 60)
        if erro:
            self._status("Erro", COR["erro"])
            self.estado.configure(text=f"Parou com erro: {erro}", fg=COR["erro"])
            messagebox.showerror("Análise interrompida", f"A análise parou com erro:\n\n{erro}", parent=self)
        else:
            self._status("Concluído", COR["ok"])
            self.estado.configure(text=f"Concluída em {minutos} min {segundos:02d} s.", fg=COR["ok"])
            messagebox.showinfo("Análise concluída",
                                f"Pronto! Resultados salvos em:\n{self.arquivo.get()}", parent=self)
        self._atualizar(manter_estado=True)

    # ---------- estado da tela ----------
    def _status(self, texto, cor):
        self._canvas.itemconfigure(self._selo_texto, text=texto)
        self._canvas.itemconfigure(self._selo_ponto, fill=cor)

    def _escrever(self, linha):
        self.log.configure(state="normal")
        tag = ("erro",) if ("ERROR" in linha or "Traceback" in linha or "Error" in linha) else ()
        self.log.insert("end", linha + "\n", tag)
        self.log.see("end")
        self.log.configure(state="disabled")

    def _atualizar(self, manter_estado=False):
        opcao = self.tipo_plano.get()
        for tipo, b in self.botoes_plano.items():
            if opcao == tipo:
                b.configure(bg=COR["painel"], fg=COR["branco"], highlightbackground=COR["painel"])
            else:
                b.configure(bg=COR["campo"], fg=COR["texto"], highlightbackground=COR["suave"])

        if opcao in OPCOES_PLANO:
            self.rotulo_ano.configure(text=f"Ano do plano {opcao} (ex.: 2027):")
            try:
                ano = validar_ano(self.ano_plano.get())
                sap = codigo_sap(opcao, ano)
                self.preview_sap.configure(text=f"→ SAP: {sap} · {ano}", fg=COR["texto2"])
            except ValueError:
                self.preview_sap.configure(text="Digite 4 dígitos (ex.: 2027)", fg=COR["erro"])
            self.frame_ano.pack(fill="x", pady=(10, 0), after=self.grade_planos)
            self.erro_plano.depois_de = self.frame_ano
        else:
            self.frame_ano.pack_forget()
            self.erro_plano.depois_de = self.grade_planos

        erros = (
            validar(opcao, self.ano_plano.get(), self.arquivo.get(), self.pasta.get())
            if self.tentou_rodar
            else {}
        )
        for rotulo, chave in ((self.erro_plano, "tipo_plano"), (self.erro_arquivo, "arquivo"),
                              (self.erro_pasta, "pasta")):
            texto = erros.get(chave, "")
            rotulo.configure(text=texto)
            if texto:
                rotulo.pack(fill="x", pady=(4, 0), after=rotulo.depois_de)
            else:
                rotulo.pack_forget()
        self.entry_ano.configure(state="disabled" if self.rodando else "normal")
        for w in (self.botao_arquivo, self.botao_pasta):
            w.habilitar(not self.rodando)
        self.botao_rodar.habilitar(not self.rodando)
        self.botao_rodar.configure(text="Rodando…" if self.rodando else "▶  Rodar análise")
        if self.rodando:
            self.estado.configure(text="Rodando no SAP… não feche esta janela.", fg=COR["texto"])
        self.after_idle(self._ajustar_layout)

    # ---------- memória das escolhas ----------
    def _carregar_config(self):
        try:
            dados = json.loads(ARQUIVO_CONFIG.read_text(encoding="utf-8"))
        except Exception:
            return
        opcao, ano = normalizar_config_plano(
            dados.get("tipo_plano"),
            dados.get("ano_plano") or dados.get("ano_bp"),
        )
        if opcao:
            self.tipo_plano.set(opcao)
        self.ano_plano.set(ano)
        self.arquivo.set(dados.get("arquivo_leitura", ""))
        self.pasta.set(dados.get("pasta_saida_txt", ""))

    def _salvar_config(self):
        with contextlib.suppress(Exception):
            ARQUIVO_CONFIG.write_text(json.dumps({
                "tipo_plano": self.tipo_plano.get(),
                "ano_plano": self.ano_plano.get().strip(),
                "arquivo_leitura": self.arquivo.get(),
                "pasta_saida_txt": self.pasta.get(),
            }, ensure_ascii=False, indent=2), encoding="utf-8")

    def _fechar(self):
        if self.rodando and not messagebox.askyesno(
            "Fechar", "A análise ainda está rodando. Fechar mesmo assim?", parent=self
        ):
            return
        self.destroy()


if __name__ == "__main__":
    Tela().mainloop()
