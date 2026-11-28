import os
import customtkinter as ctk
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter import font as tkfont
from datetime import datetime, timedelta


ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")


# Janela padrão do período: a data inicial sugerida é "última data do AFD - N dias".
# Isso evita ter que ajustar a data a cada novo AFD.
DIAS_JANELA_INICIAL = 30


# ══════════════════════════════════════════════════════════════════
# PALETA SONOVA OFC
# ══════════════════════════════════════════════════════════════════
C = {
    "primary": "#0083CA", "primary_hover": "#006BA7", "dark": "#003C64", "teal": "#005A64",
    "light": "#6EB4DC", "light_hover": "#4FA1D1", "wine": "#7D0041", "rust": "#8C321E",
    "text": "#333333", "muted": "#646464",
    "bg": "#FFFFFF", "input": "#F5F5F5", "border": "#CCCCCC",
    "green": "#1E8E5A", "green_hover": "#177548",
    "grey": "#8A8F94", "grey_hover": "#70757A",
    "red": "#B3261E", "red_hover": "#8F1E18",
    "track": "#EEF3F7", "thumb": "#B9CBD8",
}


def calcular_periodo_padrao(datas, dias=DIAS_JANELA_INICIAL):
    """
    Período sugerido para o filtro:
      - data final   = última data encontrada no AFD;
      - data inicial = data final - `dias` dias.
    Se a data inicial calculada ficar ANTES da primeira data do arquivo
    (AFD com menos de `dias` dias de registros), usa a primeira data do arquivo.
    Retorna (data_inicial, data_final, avisos).
    """
    menor, maior = min(datas), max(datas)
    inicial = maior - timedelta(days=dias)
    avisos = []

    if inicial < menor:
        avisos.append(
            f"O AFD tem menos de {dias} dias de registros. "
            f"Usada a primeira data do arquivo ({menor.strftime('%d/%m/%Y')})."
        )
        inicial = menor

    return inicial, maior, avisos


class AutoScrollbar(ttk.Scrollbar):
    """Scrollbar que se esconde sozinha quando não há o que rolar (usar com grid)."""

    def set(self, lo, hi):
        if float(lo) <= 0.0 and float(hi) >= 1.0:
            self.grid_remove()
        else:
            self.grid()
        super().set(lo, hi)


class ScrollPage(ctk.CTkFrame):
    """Página com canvas rolável: expande quando há espaço e rola quando falta (telas menores)."""

    def __init__(self, master, min_height=860):
        super().__init__(master, fg_color=C["bg"], corner_radius=0)
        self.min_height = min_height
        self.grid_rowconfigure(0, weight=1)
        self.grid_columnconfigure(0, weight=1)

        self.canvas = tk.Canvas(self, highlightthickness=0, bd=0, bg=C["bg"])
        self.vsb = AutoScrollbar(self, orient="vertical", style="Sonova.Vertical.TScrollbar",
                                 command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=self.vsb.set)
        self.canvas.grid(row=0, column=0, sticky="nsew")
        self.vsb.grid(row=0, column=1, sticky="ns")

        self.body = ctk.CTkFrame(self.canvas, fg_color=C["bg"], corner_radius=0)
        self._win = self.canvas.create_window(0, 0, anchor="nw", window=self.body)
        self.canvas.bind("<Configure>", self._on_cfg)

        # CTkFrame proíbe bind_all; o canvas é um tk.Canvas puro, então o bind global é feito por ele.
        self.canvas.bind_all("<MouseWheel>", self._wheel, add="+")
        self.canvas.bind_all("<Button-4>", self._wheel, add="+")
        self.canvas.bind_all("<Button-5>", self._wheel, add="+")

    def _on_cfg(self, e):
        h = max(e.height, self.min_height)
        self.canvas.itemconfigure(self._win, width=e.width, height=h)
        self.canvas.configure(scrollregion=(0, 0, e.width, h))

    def _wheel(self, e):
        try:
            if not self.canvas.winfo_ismapped():
                return

            if e.widget.winfo_class() in ("Text", "Treeview", "Listbox", "TCombobox"):
                return

            if self.vsb.winfo_ismapped():
                if getattr(e, "num", 0) == 4:
                    d = -1
                elif getattr(e, "num", 0) == 5:
                    d = 1
                else:
                    d = -1 * int(e.delta / 120) if e.delta else 0

                self.canvas.yview_scroll(d * 2, "units")
        except Exception:
            pass


class CustomerThinkerAFDRemover(ctk.CTk):
    def __init__(self):
        super().__init__()

        self.title("CustomerThinker | Tratamento de AFD")

        # Tamanho adaptável: cabe em telas menores (o conteúdo rola quando falta espaço).
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w, h = min(920, max(900, sw - 80)), min(820, max(560, sh - 120))
        self.geometry(f"{w}x{h}")
        self.minsize(900, 560)
        self.configure(fg_color=C["bg"])

        fams = set(tkfont.families(self))
        self.FH = "Rufina" if "Rufina" in fams else "Georgia"
        self.FB = "Roboto Light" if "Roboto Light" in fams else "Segoe UI"
        self.FBB = "Roboto" if "Roboto" in fams else "Segoe UI Semibold"

        self.arquivo_entrada = ""
        self.arquivo_saida = ""

        self._configurar_estilos()
        self._montar_interface()

    # ── estilo das barras de rolagem (11px, sem setas) ──────────────
    def _configurar_estilos(self):
        st = ttk.Style(self)

        try:
            st.theme_use("clam")
        except Exception:
            pass

        for orient, name in (("Vertical", "Sonova.Vertical.TScrollbar"),
                             ("Horizontal", "Sonova.Horizontal.TScrollbar")):
            st.layout(name, [(f"{orient}.Scrollbar.trough", {
                "sticky": "nswe" if orient == "Horizontal" else "ns",
                "children": [(f"{orient}.Scrollbar.thumb", {"expand": "1", "sticky": "nswe"})]})])
            st.configure(name, troughcolor=C["track"], background=C["thumb"], bordercolor=C["track"],
                         lightcolor=C["thumb"], darkcolor=C["thumb"], relief="flat", gripcount=0,
                         width=11, arrowsize=11)
            st.map(name, background=[("active", C["primary"]), ("pressed", C["primary"])],
                   lightcolor=[("active", C["primary"]), ("pressed", C["primary"])],
                   darkcolor=[("active", C["primary"]), ("pressed", C["primary"])])

    # ── fábrica de widgets (verde=avançar, azul=primário, azul-claro=secundário, cinza=auxiliar) ──
    def _fonte(self, size, bold=False, head=False):
        familia = self.FH if head else (self.FBB if bold else self.FB)
        return ctk.CTkFont(family=familia, size=size)

    def _card(self, parent):
        return ctk.CTkFrame(
            parent,
            fg_color=C["bg"],
            corner_radius=8,
            border_width=1,
            border_color=C["border"]
        )

    def _entry(self, parent, placeholder):
        return ctk.CTkEntry(
            parent,
            placeholder_text=placeholder,
            height=40,
            font=self._fonte(14),
            fg_color=C["input"],
            border_color=C["border"],
            text_color=C["text"],
            placeholder_text_color=C["muted"],
            corner_radius=6
        )

    def _botao(self, parent, texto, comando, tipo="primary", width=None, height=40, bold=False):
        paleta = {
            "green": (C["green"], C["green_hover"]),
            "primary": (C["primary"], C["primary_hover"]),
            "secondary": (C["light"], C["light_hover"]),
            "grey": (C["grey"], C["grey_hover"]),
            "red": (C["red"], C["red_hover"]),
        }[tipo]

        kwargs = dict(
            text=texto,
            height=height,
            fg_color=paleta[0],
            hover_color=paleta[1],
            text_color="#FFFFFF",
            text_color_disabled="#E6E6E6",
            font=self._fonte(15 if bold else 13, bold=True),
            corner_radius=6,
            command=comando
        )

        if width:
            kwargs["width"] = width

        return ctk.CTkButton(parent, **kwargs)

    def _montar_interface(self):
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        topo = ctk.CTkFrame(self, fg_color=C["primary"], corner_radius=0, height=82)
        topo.grid(row=0, column=0, sticky="ew")
        topo.grid_columnconfigure(0, weight=1)

        titulo = ctk.CTkLabel(
            topo,
            text="CustomerThinker | Tratamento de AFD",
            font=self._fonte(24, head=True),
            text_color="#FFFFFF"
        )
        titulo.grid(row=0, column=0, padx=20, pady=(14, 2), sticky="w")

        subtitulo = ctk.CTkLabel(
            topo,
            text=(
                "Filtro por período, remoção dos 4 últimos caracteres, "
                "preservação do cabeçalho e retirada das 3 linhas finais do relógio"
            ),
            font=self._fonte(13),
            text_color="#FFFFFF"
        )
        subtitulo.grid(row=1, column=0, padx=20, pady=(0, 12), sticky="w")

        # Conteúdo rolável
        self.page = ScrollPage(self, min_height=820)
        self.page.grid(row=1, column=0, sticky="nsew")

        corpo = self.page.body
        corpo.grid_columnconfigure(0, weight=1)
        corpo.grid_rowconfigure(4, weight=1)

        # ── Arquivo de entrada ──
        card_entrada = self._card(corpo)
        card_entrada.grid(row=0, column=0, sticky="ew", padx=20, pady=(20, 15))
        card_entrada.grid_columnconfigure(0, weight=1)

        lbl_entrada = ctk.CTkLabel(
            card_entrada,
            text="Arquivo de entrada",
            font=self._fonte(16, head=True),
            text_color=C["dark"]
        )
        lbl_entrada.grid(row=0, column=0, padx=20, pady=(18, 8), sticky="w")

        self.entry_entrada = self._entry(card_entrada, "Selecione o arquivo AFD .txt")
        self.entry_entrada.grid(
            row=1,
            column=0,
            padx=(20, 220),
            pady=(0, 18),
            sticky="ew"
        )

        btn_entrada = self._botao(
            card_entrada,
            "Selecionar arquivo",
            self.selecionar_arquivo_entrada,
            tipo="primary",
            width=180
        )
        btn_entrada.grid(
            row=1,
            column=0,
            padx=(0, 20),
            pady=(0, 18),
            sticky="e"
        )

        # ── Arquivo de saída ──
        card_saida = self._card(corpo)
        card_saida.grid(row=1, column=0, sticky="ew", padx=20, pady=(0, 15))
        card_saida.grid_columnconfigure(0, weight=1)

        lbl_saida = ctk.CTkLabel(
            card_saida,
            text="Arquivo de saída",
            font=self._fonte(16, head=True),
            text_color=C["dark"]
        )
        lbl_saida.grid(row=0, column=0, padx=20, pady=(18, 8), sticky="w")

        self.entry_saida = self._entry(card_saida, "Escolha onde salvar o arquivo tratado")
        self.entry_saida.grid(
            row=1,
            column=0,
            padx=(20, 220),
            pady=(0, 18),
            sticky="ew"
        )

        btn_saida = self._botao(
            card_saida,
            "Escolher destino",
            self.selecionar_arquivo_saida,
            tipo="primary",
            width=180
        )
        btn_saida.grid(
            row=1,
            column=0,
            padx=(0, 20),
            pady=(0, 18),
            sticky="e"
        )

        # ── Período ──
        card_periodo = self._card(corpo)
        card_periodo.grid(row=2, column=0, sticky="ew", padx=20, pady=(0, 15))
        card_periodo.grid_columnconfigure((0, 1), weight=1)

        lbl_periodo = ctk.CTkLabel(
            card_periodo,
            text="Período que deverá permanecer no AFD",
            font=self._fonte(16, head=True),
            text_color=C["dark"]
        )
        lbl_periodo.grid(
            row=0,
            column=0,
            columnspan=2,
            padx=20,
            pady=(18, 4),
            sticky="w"
        )

        lbl_obs = ctk.CTkLabel(
            card_periodo,
            text=(
                "O cabeçalho será mantido. Somente os registros com data "
                "entre o início e o fim permanecerão no arquivo. "
                f"Ao selecionar o AFD, a data inicial sugerida é a última data do arquivo - {DIAS_JANELA_INICIAL} dias."
            ),
            font=self._fonte(12),
            text_color=C["muted"],
            justify="left",
            wraplength=780,
            anchor="w"
        )
        lbl_obs.grid(
            row=1,
            column=0,
            columnspan=2,
            padx=20,
            pady=(0, 12),
            sticky="w"
        )

        lbl_data_inicial = ctk.CTkLabel(
            card_periodo,
            text="Data inicial",
            font=self._fonte(13, bold=True),
            text_color=C["text"]
        )
        lbl_data_inicial.grid(
            row=2,
            column=0,
            padx=(20, 10),
            pady=(0, 5),
            sticky="w"
        )

        lbl_data_final = ctk.CTkLabel(
            card_periodo,
            text="Data final",
            font=self._fonte(13, bold=True),
            text_color=C["text"]
        )
        lbl_data_final.grid(
            row=2,
            column=1,
            padx=(10, 20),
            pady=(0, 5),
            sticky="w"
        )

        self.entry_data_inicial = self._entry(card_periodo, "DD/MM/AAAA")
        self.entry_data_inicial.grid(
            row=3,
            column=0,
            padx=(20, 10),
            pady=(0, 18),
            sticky="ew"
        )

        self.entry_data_final = self._entry(card_periodo, "DD/MM/AAAA")
        self.entry_data_final.grid(
            row=3,
            column=1,
            padx=(10, 20),
            pady=(0, 18),
            sticky="ew"
        )

        # ── Ações ──
        card_acoes = self._card(corpo)
        card_acoes.grid(row=3, column=0, sticky="ew", padx=20, pady=(0, 15))
        card_acoes.grid_columnconfigure((0, 1, 2), weight=1)

        self.btn_processar = self._botao(
            card_acoes,
            "Tratar AFD por período",
            self.processar_arquivo,
            tipo="green",
            height=45,
            bold=True
        )
        self.btn_processar.grid(
            row=0,
            column=0,
            padx=20,
            pady=20,
            sticky="ew"
        )

        btn_limpar = self._botao(
            card_acoes,
            "Limpar campos",
            self.limpar_campos,
            tipo="grey",
            height=45,
            bold=True
        )
        btn_limpar.grid(
            row=0,
            column=1,
            padx=(0, 20),
            pady=20,
            sticky="ew"
        )

        btn_sugerir = self._botao(
            card_acoes,
            "Sugerir nome de saída",
            self.sugerir_saida,
            tipo="secondary",
            height=45,
            bold=True
        )
        btn_sugerir.grid(
            row=0,
            column=2,
            padx=(0, 20),
            pady=20,
            sticky="ew"
        )

        # ── Log ──
        card_log = self._card(corpo)
        card_log.grid(row=4, column=0, sticky="nsew", padx=20, pady=(0, 20))
        card_log.grid_columnconfigure(0, weight=1)
        card_log.grid_rowconfigure(1, weight=1)

        lbl_log = ctk.CTkLabel(
            card_log,
            text="Log de execução",
            font=self._fonte(16, head=True),
            text_color=C["dark"]
        )
        lbl_log.grid(row=0, column=0, padx=20, pady=(18, 10), sticky="w")

        self.txt_log = ctk.CTkTextbox(
            card_log,
            height=250,
            font=("Consolas", 12),
            fg_color=C["input"],
            text_color=C["text"],
            border_width=1,
            border_color=C["border"],
            corner_radius=6
        )
        self.txt_log.grid(
            row=1,
            column=0,
            padx=20,
            pady=(0, 20),
            sticky="nsew"
        )

        self.log("Sistema iniciado.")
        self.log("Selecione um arquivo AFD e informe o período desejado.")
        self.log(f"Ao selecionar o arquivo, a data inicial sugerida é a última data do AFD - {DIAS_JANELA_INICIAL} dias.")
        self.log("O cabeçalho será sempre mantido.")
        self.log("As 3 últimas linhas originais geradas pelo relógio serão retiradas.")
        self.log("Nos registros mantidos, serão removidos os 4 últimos caracteres.")
        self.log("Ao final, será gerado o trailer tratado como na versão anterior.")

        # ── Rodapé ──
        rodape = ctk.CTkFrame(
            self,
            fg_color="#F0F0F0",
            corner_radius=0,
            height=34
        )
        rodape.grid(row=2, column=0, sticky="ew")
        rodape.grid_columnconfigure(0, weight=1)

        lbl_rodape = ctk.CTkLabel(
            rodape,
            text="Anderson Souza",
            font=self._fonte(12),
            text_color=C["muted"]
        )
        lbl_rodape.grid(row=0, column=0, padx=15, pady=7, sticky="e")

    def log(self, mensagem):
        self.txt_log.insert("end", mensagem + "\n")
        self.txt_log.see("end")
        self.update_idletasks()

    def selecionar_arquivo_entrada(self):
        caminho = filedialog.askopenfilename(
            title="Selecione o arquivo AFD",
            filetypes=[
                ("Arquivos TXT", "*.txt"),
                ("Todos os arquivos", "*.*")
            ]
        )

        if caminho:
            self.arquivo_entrada = caminho
            self.entry_entrada.delete(0, "end")
            self.entry_entrada.insert(0, caminho)
            self.log(f"Arquivo de entrada selecionado: {caminho}")

            self.preencher_periodo_disponivel(caminho)

            if not self.entry_saida.get().strip():
                self.sugerir_saida()

    def selecionar_arquivo_saida(self):
        caminho = filedialog.asksaveasfilename(
            title="Salvar arquivo tratado",
            defaultextension=".txt",
            filetypes=[
                ("Arquivos TXT", "*.txt"),
                ("Todos os arquivos", "*.*")
            ],
            initialfile="afd_tratado.txt"
        )

        if caminho:
            self.arquivo_saida = caminho
            self.entry_saida.delete(0, "end")
            self.entry_saida.insert(0, caminho)
            self.log(f"Arquivo de saída definido: {caminho}")

    def sugerir_saida(self):
        entrada = self.entry_entrada.get().strip()

        if not entrada:
            self.log("Nenhum arquivo de entrada selecionado para sugerir saída.")
            return

        pasta = os.path.dirname(entrada)
        nome = os.path.basename(entrada)
        nome_sem_ext, ext = os.path.splitext(nome)

        data_ini = self.entry_data_inicial.get().strip().replace("/", "")
        data_fim = self.entry_data_final.get().strip().replace("/", "")

        if data_ini and data_fim:
            sugestao = os.path.join(
                pasta,
                f"{nome_sem_ext}_sem_crc_{data_ini}_a_{data_fim}{ext}"
            )
        else:
            sugestao = os.path.join(
                pasta,
                f"{nome_sem_ext}_sem_crc_filtrado{ext}"
            )

        self.arquivo_saida = sugestao
        self.entry_saida.delete(0, "end")
        self.entry_saida.insert(0, sugestao)
        self.log(f"Nome de saída sugerido: {sugestao}")

    def limpar_campos(self):
        self.arquivo_entrada = ""
        self.arquivo_saida = ""

        self.entry_entrada.delete(0, "end")
        self.entry_saida.delete(0, "end")
        self.entry_data_inicial.delete(0, "end")
        self.entry_data_final.delete(0, "end")

        self.txt_log.delete("1.0", "end")
        self.log("Campos limpos.")
        self.log("Pronto para nova execução.")

    def gerar_linha_trailer(self, contagem):
        bloco1 = "999999999"
        bloco2 = "000000000"
        bloco3 = f"{contagem:09d}"
        bloco4 = "000000000"
        bloco5 = "000000000"
        return bloco1 + bloco2 + bloco3 + bloco4 + bloco5

    @staticmethod
    def extrair_data_linha(linha):
        texto = linha.rstrip("\n").rstrip("\r")

        if len(texto) < 18:
            return None

        if not texto[:9].isdigit():
            return None

        data_txt = texto[10:18]

        if len(data_txt) != 8 or not data_txt.isdigit():
            return None

        try:
            return datetime.strptime(data_txt, "%d%m%Y").date()
        except ValueError:
            return None

    def preencher_periodo_disponivel(self, caminho):
        try:
            with open(caminho, "r", encoding="latin-1") as f:
                linhas = f.readlines()

            if len(linhas) < 5:
                return

            corpo = linhas[1:-3]
            datas = []

            for linha in corpo:
                data = self.extrair_data_linha(linha)
                if data is not None:
                    datas.append(data)

            if not datas:
                self.log("Não foi possível identificar datas válidas no AFD.")
                return

            menor = min(datas)
            maior = max(datas)

            # Data final = última data do AFD; data inicial = data final - 30 dias.
            inicial, final, avisos = calcular_periodo_padrao(datas)

            self.entry_data_inicial.delete(0, "end")
            self.entry_data_inicial.insert(0, inicial.strftime("%d/%m/%Y"))

            self.entry_data_final.delete(0, "end")
            self.entry_data_final.insert(0, final.strftime("%d/%m/%Y"))

            self.log(
                f"Período disponível no AFD: "
                f"{menor.strftime('%d/%m/%Y')} até {maior.strftime('%d/%m/%Y')}"
            )
            self.log(
                f"Período sugerido (inicial = última data - {DIAS_JANELA_INICIAL} dias): "
                f"{inicial.strftime('%d/%m/%Y')} até {final.strftime('%d/%m/%Y')}"
            )

            for aviso in avisos:
                self.log(f"Atenção: {aviso}")

        except Exception as e:
            self.log(f"Não foi possível identificar o período automaticamente: {e}")

    @staticmethod
    def converter_data(valor, nome_campo):
        valor = valor.strip()

        if not valor:
            raise ValueError(f"Informe a {nome_campo}.")

        try:
            return datetime.strptime(valor, "%d/%m/%Y").date()
        except ValueError:
            raise ValueError(
                f"{nome_campo.capitalize()} inválida. Use DD/MM/AAAA."
            )

    def analisar_estrutura_afd(self, linhas):
        total_linhas = len(linhas)
        possui_header = total_linhas >= 1
        header = (
            linhas[0].rstrip("\n").rstrip("\r")
            if possui_header
            else ""
        )

        return {
            "total_linhas": total_linhas,
            "possui_header": possui_header,
            "header": header,
        }

    def tratar_afd_por_periodo(
        self,
        arquivo_entrada,
        arquivo_saida,
        data_inicial,
        data_final
    ):
        with open(arquivo_entrada, "r", encoding="latin-1") as f:
            linhas = f.readlines()

        if len(linhas) < 4:
            raise ValueError(
                "O arquivo possui menos de 4 linhas e não permite "
                "a retirada segura das 3 últimas linhas."
            )

        analise = self.analisar_estrutura_afd(linhas)

        header_original = linhas[0].rstrip("\n").rstrip("\r")

        tres_linhas_finais = [
            linha.rstrip("\n").rstrip("\r")
            for linha in linhas[-3:]
        ]

        corpo_original = linhas[1:-3]

        registros_periodo = []
        linhas_sem_data_valida = 0
        linhas_fora_periodo = 0

        for linha in corpo_original:
            data_linha = self.extrair_data_linha(linha)

            if data_linha is None:
                linhas_sem_data_valida += 1
                continue

            if data_inicial <= data_linha <= data_final:
                registros_periodo.append(
                    linha.rstrip("\n").rstrip("\r")
                )
            else:
                linhas_fora_periodo += 1

        novas_linhas = []
        linhas_tratadas = 0

        # Cabeçalho sempre mantido.
        # Mantém o tratamento anterior: remove os 4 caracteres finais também dele.
        linhas_para_tratar = [header_original] + registros_periodo

        for linha_limpa in linhas_para_tratar:
            if len(linha_limpa) > 4:
                linha_tratada = linha_limpa[:-4]
                linhas_tratadas += 1
            else:
                linha_tratada = linha_limpa

            novas_linhas.append(linha_tratada + "\n")

        # Mantém o trailer gerado pelo seu tratamento.
        contagem_trailer = len(registros_periodo)
        linha_trailer = self.gerar_linha_trailer(contagem_trailer)
        novas_linhas.append(linha_trailer + "\n")

        with open(arquivo_saida, "w", encoding="latin-1", newline="") as f:
            f.writelines(novas_linhas)

        analise.update({
            "data_inicial": data_inicial,
            "data_final": data_final,
            "linhas_corpo_original": len(corpo_original),
            "linhas_periodo": len(registros_periodo),
            "linhas_fora_periodo": linhas_fora_periodo,
            "linhas_sem_data_valida": linhas_sem_data_valida,
            "linhas_tratadas": linhas_tratadas,
            "linhas_finais_removidas": tres_linhas_finais,
            "contagem_trailer": contagem_trailer,
            "linha_trailer": linha_trailer,
            "total_saida": len(novas_linhas),
        })

        return analise

    def processar_arquivo(self):
        arquivo_entrada = self.entry_entrada.get().strip()
        arquivo_saida = self.entry_saida.get().strip()

        if not arquivo_entrada:
            messagebox.showwarning(
                "Atenção",
                "Selecione o arquivo de entrada."
            )
            self.log(
                "Processo interrompido: arquivo de entrada não informado."
            )
            return

        if not os.path.exists(arquivo_entrada):
            messagebox.showerror(
                "Erro",
                "O arquivo de entrada não existe."
            )
            self.log(
                "Erro: o arquivo de entrada informado não existe."
            )
            return

        if not arquivo_saida:
            messagebox.showwarning(
                "Atenção",
                "Informe o arquivo de saída."
            )
            self.log(
                "Processo interrompido: arquivo de saída não informado."
            )
            return

        try:
            data_inicial = self.converter_data(
                self.entry_data_inicial.get(),
                "data inicial"
            )
            data_final = self.converter_data(
                self.entry_data_final.get(),
                "data final"
            )

            if data_inicial > data_final:
                raise ValueError(
                    "A data inicial não pode ser maior que a data final."
                )

            pasta_saida = os.path.dirname(arquivo_saida)

            if pasta_saida and not os.path.exists(pasta_saida):
                os.makedirs(pasta_saida, exist_ok=True)
                self.log(
                    f"Pasta de saída criada: {pasta_saida}"
                )

            self.btn_processar.configure(
                state="disabled",
                text="Processando..."
            )

            self.log("")
            self.log("Iniciando tratamento do arquivo...")
            self.log(
                f"Período solicitado: "
                f"{data_inicial.strftime('%d/%m/%Y')} até "
                f"{data_final.strftime('%d/%m/%Y')}"
            )

            analise = self.tratar_afd_por_periodo(
                arquivo_entrada,
                arquivo_saida,
                data_inicial,
                data_final
            )

            self.log("")
            self.log("═══════════════════════════════════════════")
            self.log("  Resumo estrutural do AFD")
            self.log("═══════════════════════════════════════════")
            self.log(
                f"  Total de linhas do arquivo original: "
                f"{analise['total_linhas']}"
            )
            self.log("  Cabeçalho mantido: SIM")
            self.log("  Linhas finais originais removidas: 3")
            self.log(
                f"  Registros após retirar header e 3 finais: "
                f"{analise['linhas_corpo_original']}"
            )
            self.log(
                f"  Registros mantidos no período: "
                f"{analise['linhas_periodo']}"
            )
            self.log(
                f"  Registros fora do período: "
                f"{analise['linhas_fora_periodo']}"
            )
            self.log(
                f"  Linhas sem data válida retiradas: "
                f"{analise['linhas_sem_data_valida']}"
            )
            self.log(
                f"  Linhas tratadas com remoção dos 4 últimos caracteres: "
                f"{analise['linhas_tratadas']}"
            )
            self.log("───────────────────────────────────────────")
            self.log("  3 linhas finais retiradas do arquivo original:")

            for i, linha in enumerate(
                analise["linhas_finais_removidas"],
                start=1
            ):
                previa = linha[:100]
                if len(linha) > 100:
                    previa += "..."
                self.log(f"    {i}: {previa}")

            self.log("───────────────────────────────────────────")
            self.log("  Trailer tratado gerado automaticamente:")
            self.log(
                f"  Contagem no trailer: "
                f"{analise['contagem_trailer']}"
            )
            self.log(
                f"  Linha trailer: "
                f"{analise['linha_trailer']}"
            )
            self.log(
                f"  Total de linhas no arquivo tratado: "
                f"{analise['total_saida']}"
            )
            self.log("═══════════════════════════════════════════")
            self.log(
                f"Arquivo gerado com sucesso: {arquivo_saida}"
            )

            self.btn_processar.configure(
                state="normal",
                text="Tratar AFD por período"
            )

            messagebox.showinfo(
                "Sucesso",
                "Arquivo gerado com sucesso.\n\n"
                f"{arquivo_saida}\n\n"
                f"Período: "
                f"{data_inicial.strftime('%d/%m/%Y')} até "
                f"{data_final.strftime('%d/%m/%Y')}\n"
                f"Cabeçalho mantido: SIM\n"
                f"3 linhas finais do relógio removidas: SIM\n"
                f"Registros mantidos: {analise['linhas_periodo']}\n"
                f"Contagem no trailer: {analise['contagem_trailer']}"
            )

        except Exception as e:
            self.btn_processar.configure(
                state="normal",
                text="Tratar AFD por período"
            )
            self.log(
                f"Erro durante o processamento: {str(e)}"
            )
            messagebox.showerror(
                "Erro",
                "Ocorreu um erro ao processar o arquivo.\n\n"
                f"{str(e)}"
            )


if __name__ == "__main__":
    app = CustomerThinkerAFDRemover()
    app.mainloop()


# Freeze (padrão Anderson):
# & 'C:\Users\99andsouza\AppData\Local\Programs\Python\Python310\python.exe' -m cx_Freeze 'C:\_RPA\aAppEnvios PDF\afd_freeze_periodo_v2.1.py' --base-name Win32GUI --target-dir "C:\_RPA\aAppEnvios PDF\build\afd_freeze_periodo_v2.1_$(Get-Date -Format 'yyyyMMdd_HHmmss')" --target-name 'afd_freeze_periodo_v2.1.exe' --include-msvcr
