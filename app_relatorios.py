# -*- coding: utf-8 -*-
"""
Relatório Funil - interface.

Janela para escolher a rotina, acompanhar o log e ver qual arquivo de
Produção Diária foi localizado. A lógica fica em funil.py.

    pip install -r requirements.txt
    python app_relatorios.py

Credenciais e pastas vêm do .env (veja .env.example).
"""

import os
import queue
import threading
import datetime

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

from PIL import Image, ImageTk

from config import CAMINHO_LOGO, PASTA_PADRAO_SAIDA
from funil import RelatorioWorker
from queries import QUERIES

# Paleta neutra
COR_PRIMARIA = "#1F4E79"
COR_PRIMARIA_ESCURA = "#163A5C"
COR_PRIMARIA_HOVER = "#2E75B6"
COR_CINZA_FUNDO = "#F5F5F5"
COR_BRANCO = "#FFFFFF"
COR_TEXTO = "#2B2B2B"


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Automação Relatório Funil")
        self.geometry("760x580")
        self.resizable(True, True)
        self.configure(bg=COR_BRANCO)

        self.log_queue = queue.Queue()
        self.stop_event = threading.Event()
        self.cancel_event = threading.Event()
        self.worker = None

        self._finalizado = True
        self._logo_frames = []
        self._logo_durations = []
        self._logo_frame_atual = 0
        self.lbl_logo = None

        self._configurar_estilo()
        self._montar_interface()
        self._poll_log_queue()

    def _configurar_estilo(self):
        style = ttk.Style(self)
        # 'clam' permite customizar cores de fundo de botões em qualquer SO
        style.theme_use("clam")

        style.configure("TFrame", background=COR_BRANCO)
        style.configure("Header.TFrame", background=COR_BRANCO)

        style.configure(
            "TLabelframe",
            background=COR_BRANCO,
            bordercolor=COR_PRIMARIA,
            relief="solid",
        )
        style.configure(
            "TLabelframe.Label",
            background=COR_BRANCO,
            foreground=COR_PRIMARIA_ESCURA,
            font=("Segoe UI", 10, "bold"),
        )

        style.configure("TLabel", background=COR_BRANCO, foreground=COR_TEXTO)

        style.configure(
            "Titulo.TLabel",
            background=COR_BRANCO,
            foreground=COR_PRIMARIA_ESCURA,
            font=("Segoe UI", 14, "bold"),
        )

        # Botão principal (Iniciar) - cor sólida
        style.configure(
            "Principal.TButton",
            background=COR_PRIMARIA,
            foreground=COR_BRANCO,
            font=("Segoe UI", 10, "bold"),
            padding=8,
            borderwidth=0,
        )
        style.map(
            "Principal.TButton",
            background=[("active", COR_PRIMARIA_HOVER), ("disabled", "#A9BCD0")],
            foreground=[("disabled", COR_BRANCO)],
        )

        # Botões secundários (Parar / Cancelar) - contorno
        style.configure(
            "Secundario.TButton",
            background=COR_BRANCO,
            foreground=COR_PRIMARIA_ESCURA,
            font=("Segoe UI", 10, "bold"),
            padding=8,
            borderwidth=1,
        )
        style.map(
            "Secundario.TButton",
            background=[("active", "#E8EEF5"), ("disabled", COR_BRANCO)],
            foreground=[("disabled", "#A9BCD0")],
        )

        style.configure(
            "TCombobox",
            fieldbackground=COR_BRANCO,
            background=COR_BRANCO,
            arrowcolor=COR_PRIMARIA,
        )

    def _montar_interface(self):
        padding = {"padx": 10, "pady": 6}

        # --- Cabeçalho com logo ---
        frame_header = ttk.Frame(self, style="Header.TFrame")
        frame_header.pack(fill="x", padx=10, pady=(10, 0))

        if os.path.exists(CAMINHO_LOGO):
            self._carregar_frames_logo(largura_alvo=180)
            self.lbl_logo = ttk.Label(frame_header, image=self._logo_frames[0], background=COR_BRANCO)
            self.lbl_logo.pack(side="left")
            self._animar_logo()
        else:
            ttk.Label(
                frame_header,
                text="",
                background=COR_BRANCO,
            ).pack(side="left")

        ttk.Label(
            frame_header,
            text="Automação Relatório Funil",
            style="Titulo.TLabel",
        ).pack(side="left", padx=15)

        separador = tk.Frame(self, bg=COR_PRIMARIA, height=3)
        separador.pack(fill="x", padx=10, pady=(8, 0))

        # --- Seleção da rotina ---
        frame_rotina = ttk.LabelFrame(self, text="Rotina")
        frame_rotina.pack(fill="x", **padding)

        self.combo_rotina = ttk.Combobox(
            frame_rotina, values=list(QUERIES.keys()), state="readonly"
        )
        self.combo_rotina.current(0)
        self.combo_rotina.pack(fill="x", padx=10, pady=10)

        # --- Destino do arquivo ---
        frame_destino = ttk.LabelFrame(self, text="Destino do relatório")
        frame_destino.pack(fill="x", **padding)

        self.var_destino = tk.StringVar(value=self._sugerir_caminho_padrao())
        entry_destino = ttk.Entry(frame_destino, textvariable=self.var_destino)
        entry_destino.pack(side="left", fill="x", expand=True, padx=(10, 5), pady=10)

        btn_procurar = ttk.Button(frame_destino, text="Procurar...", command=self._escolher_destino)
        btn_procurar.pack(side="left", padx=(0, 10), pady=10)

        # --- Status da busca da Produção Diária (mais recente localizada) ---
        frame_producao_diaria = ttk.LabelFrame(self, text="Produção Diária - arquivo mais recente")
        frame_producao_diaria.pack(fill="x", **padding)

        self.var_producao_diaria = tk.StringVar(value="Ainda não pesquisado.")
        self.lbl_producao_diaria = ttk.Label(
            frame_producao_diaria,
            textvariable=self.var_producao_diaria,
            wraplength=700,
            justify="left",
        )
        self.lbl_producao_diaria.pack(fill="x", padx=10, pady=10, anchor="w")

        # --- Botões de controle ---
        frame_botoes = ttk.Frame(self)
        frame_botoes.pack(fill="x", **padding)

        self.btn_iniciar = ttk.Button(
            frame_botoes, text="Iniciar", command=self._iniciar, style="Principal.TButton"
        )
        self.btn_iniciar.pack(side="left", padx=5)

        self.btn_parar = ttk.Button(
            frame_botoes, text="Parar", command=self._parar, state="disabled", style="Secundario.TButton"
        )
        self.btn_parar.pack(side="left", padx=5)

        self.btn_cancelar = ttk.Button(
            frame_botoes, text="Cancelar", command=self._cancelar, state="disabled", style="Secundario.TButton"
        )
        self.btn_cancelar.pack(side="left", padx=5)

        self.status_var = tk.StringVar(value="Pronto.")
        ttk.Label(frame_botoes, textvariable=self.status_var).pack(side="right", padx=5)

        # --- Log ---
        frame_log = ttk.LabelFrame(self, text="Log")
        frame_log.pack(fill="both", expand=True, **padding)

        self.txt_log = scrolledtext.ScrolledText(frame_log, state="disabled", wrap="word")
        self.txt_log.pack(fill="both", expand=True, padx=10, pady=10)

    def _carregar_frames_logo(self, largura_alvo=180):
        """Extrai todos os frames do GIF e converte para PhotoImage, já redimensionados."""
        gif = Image.open(CAMINHO_LOGO)
        proporcao = largura_alvo / gif.width
        altura_alvo = int(gif.height * proporcao)

        for i in range(getattr(gif, "n_frames", 1)):   # GIF animado ou imagem estática
            gif.seek(i)
            frame = gif.convert("RGBA").resize((largura_alvo, altura_alvo), Image.LANCZOS)
            self._logo_frames.append(ImageTk.PhotoImage(frame))
            self._logo_durations.append(gif.info.get("duration", 40))

    def _animar_logo(self):
        if not self._logo_frames or self.lbl_logo is None:
            return
        self._logo_frame_atual = (self._logo_frame_atual + 1) % len(self._logo_frames)
        self.lbl_logo.configure(image=self._logo_frames[self._logo_frame_atual])
        duracao = self._logo_durations[self._logo_frame_atual]
        self.after(duracao, self._animar_logo)

    def _sugerir_caminho_padrao(self):
        nome_arquivo = f"Funil_{datetime.date.today().isoformat()}.xlsx"
        return os.path.join(PASTA_PADRAO_SAIDA, nome_arquivo)

    def _escolher_destino(self):
        pasta_atual = os.path.dirname(self.var_destino.get()) or PASTA_PADRAO_SAIDA
        if not os.path.isdir(pasta_atual):
            pasta_atual = PASTA_PADRAO_SAIDA if os.path.isdir(PASTA_PADRAO_SAIDA) else os.path.expanduser("~")

        caminho = filedialog.asksaveasfilename(
            title="Salvar relatório como",
            initialdir=pasta_atual,
            initialfile=os.path.basename(self.var_destino.get()) or "",
            defaultextension=".xlsx",
            filetypes=[("Excel", "*.xlsx"), ("CSV", "*.csv")],
        )
        if caminho:
            self.var_destino.set(caminho)

    def _escrever_log(self, texto):
        self.txt_log.configure(state="normal")
        self.txt_log.insert("end", texto + "\n")
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")

    def _atualizar_status_producao_diaria(self, caminho=None, pasta=None, sucesso=False):
        """Atualiza o painel visual (fora do log) com o resultado da busca da Produção Diária."""
        if sucesso:
            nome_arquivo = os.path.basename(caminho)
            self.var_producao_diaria.set(f"✔ Arquivo mais recente: {nome_arquivo}\nCaminho: {caminho}")
            self.lbl_producao_diaria.configure(foreground="#1E7A1E")
        else:
            self.var_producao_diaria.set(f"✖ Nenhum arquivo encontrado em:\n{pasta}")
            self.lbl_producao_diaria.configure(foreground=COR_PRIMARIA_ESCURA)

    def _iniciar(self):
        rotina_selecionada = self.combo_rotina.get()
        sql = QUERIES.get(rotina_selecionada)

        if not sql:
            messagebox.showwarning(
                "Rotina indisponível",
                f"A rotina '{rotina_selecionada}' ainda não foi cadastrada.\n"
                "Adicione o SQL correspondente em queries.py.",
            )
            return

        caminho_saida = self.var_destino.get().strip()
        if not caminho_saida:
            messagebox.showwarning("Destino não informado", "Escolha onde o relatório será salvo.")
            return

        pasta = os.path.dirname(caminho_saida)
        if pasta and not os.path.isdir(pasta):
            messagebox.showerror("Pasta inválida", "A pasta escolhida para salvar o relatório não existe.")
            return

        self.stop_event.clear()
        self.cancel_event.clear()
        self._finalizado = False

        self._escrever_log(f"--- Iniciando rotina: {rotina_selecionada} ---")
        self.var_producao_diaria.set("Pesquisando arquivo mais recente...")
        self.lbl_producao_diaria.configure(foreground=COR_TEXTO)
        self.status_var.set("Executando...")
        self.btn_iniciar.configure(state="disabled")
        self.btn_parar.configure(state="normal")
        self.btn_cancelar.configure(state="normal")
        self.combo_rotina.configure(state="disabled")

        self.worker = RelatorioWorker(
            sql=sql,
            caminho_saida=caminho_saida,
            log_queue=self.log_queue,
            stop_event=self.stop_event,
            cancel_event=self.cancel_event,
            nome_rotina=rotina_selecionada,
        )
        self.worker.start()

    def _parar(self):
        self._escrever_log("Solicitação de parada enviada. Aguardando etapa segura...")
        self.stop_event.set()
        self.status_var.set("Parando...")

    def _cancelar(self):
        self._escrever_log("Cancelando execução imediatamente...")
        if self.worker is not None:
            self.worker.forcar_cancelamento()
        self.status_var.set("Cancelando...")

    def _finalizar_execucao(self, status_final, sucesso=False):
        self._finalizado = True
        self.btn_iniciar.configure(state="normal")
        self.btn_parar.configure(state="disabled")
        self.btn_cancelar.configure(state="disabled")
        self.combo_rotina.configure(state="readonly")
        self.status_var.set(status_final)

    def _poll_log_queue(self):
        try:
            while True:
                item = self.log_queue.get_nowait()
                if item == "__SUCESSO__":
                    self._finalizar_execucao("Concluído com sucesso.", sucesso=True)
                elif item == "__ERRO__":
                    self._finalizar_execucao("Finalizado com erro.")
                elif item == "__FIM__":
                    # Parar/Cancelar entre etapas encerra o worker só com __FIM__,
                    # sem __SUCESSO__ nem __ERRO__. Sem isto os botões ficavam
                    # travados em "Parando..." até fechar o app.
                    if not self._finalizado:
                        self._finalizar_execucao("Interrompido.")
                elif item.startswith("__PRODUCAO_DIARIA_OK__:"):
                    caminho = item[len("__PRODUCAO_DIARIA_OK__:"):]
                    self._atualizar_status_producao_diaria(caminho=caminho, sucesso=True)
                elif item.startswith("__PRODUCAO_DIARIA_ERRO__:"):
                    pasta = item[len("__PRODUCAO_DIARIA_ERRO__:"):]
                    self._atualizar_status_producao_diaria(pasta=pasta, sucesso=False)
                else:
                    self._escrever_log(item)
        except queue.Empty:
            pass
        finally:
            self.after(150, self._poll_log_queue)


if __name__ == "__main__":
    app = App()
    app.mainloop()