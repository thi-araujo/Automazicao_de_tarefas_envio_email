"""Relatório de Vendas por E-mail: lê a planilha de vendas, calcula os indicadores
e envia o resumo por e-mail.

Interface gráfica:
    python relatorio_email.py

Automático (para o Agendador de Tarefas do Windows ou o cron), usando a
configuração salva pela interface e a senha da variável EMAIL_SENHA_APP:
    python relatorio_email.py --planilha "Vendas - Dez.xlsx" --enviar
    python relatorio_email.py --planilha vendas.xlsx --eml relatorio.eml --ultimo-dia
"""

from __future__ import annotations

import argparse
import os
import platform
import queue
import sys
import tempfile
import threading
from pathlib import Path

import envio as ev
import vendas as vd

CORES = {
    "fundo": "#0f172a",
    "painel": "#1e293b",
    "borda": "#334155",
    "texto": "#e2e8f0",
    "texto_suave": "#94a3b8",
    "destaque": "#38bdf8",
    "verde": "#22c55e",
    "vermelho": "#ef4444",
    "ambar": "#f59e0b",
}
WINDOWS = platform.system() == "Windows"
FONTE = "Segoe UI" if WINDOWS else "Helvetica"
FONTE_MONO = "Consolas" if WINDOWS else "DejaVu Sans Mono"
CAMPOS_MODELO = "{periodo} {faturamento} {quantidade} {vendas} {ticket_medio} {top_produtos} {top_lojas} {assinatura}"


def preparar(planilha: Path, config: ev.Configuracao) -> tuple[vd.Indicadores, list[Path]]:
    """Lê a planilha, calcula os indicadores e prepara os anexos escolhidos."""
    lista = vd.ler_vendas(planilha)
    if config.somente_ultimo_dia:
        lista = vd.filtrar_ultimo_dia(lista)
    indicadores = vd.calcular(lista)
    anexos = []
    if config.anexar_resumo:
        pasta = Path(tempfile.mkdtemp(prefix="relatorio_"))
        nome = f"Resumo de vendas - {indicadores.periodo.replace('/', '-')}.xlsx"
        anexos.append(ev.gerar_resumo_xlsx(indicadores, pasta / nome))
    if config.anexar_planilha:
        anexos.append(planilha)
    return indicadores, anexos


# --------------------------------------------------------------------------
# Linha de comando
# --------------------------------------------------------------------------

def linha_de_comando(argumentos: list[str]) -> int:
    parser = argparse.ArgumentParser(description="Envia o relatório de vendas por e-mail.")
    parser.add_argument("--planilha", required=True, type=Path, help="planilha de vendas (.xlsx ou .csv)")
    acao = parser.add_mutually_exclusive_group(required=True)
    acao.add_argument("--enviar", action="store_true", help="envia por SMTP (senha em EMAIL_SENHA_APP)")
    acao.add_argument("--eml", type=Path, help="salva a mensagem neste arquivo .eml em vez de enviar")
    parser.add_argument("--ultimo-dia", action="store_true", help="considera só o dia mais recente da planilha")
    opcoes = parser.parse_args(argumentos)

    config = ev.Configuracao.carregar()
    if opcoes.ultimo_dia:
        config.somente_ultimo_dia = True
    try:
        indicadores, anexos = preparar(opcoes.planilha, config)
        mensagem = ev.montar_mensagem(config, indicadores, anexos)
        if opcoes.eml:
            ev.salvar_eml(mensagem, opcoes.eml)
            print(f"Mensagem salva em {opcoes.eml}")
        else:
            ev.enviar(mensagem, config, os.environ.get("EMAIL_SENHA_APP", ""))
            print(f"Relatório de {indicadores.periodo} enviado para {mensagem['To']}")
    except (vd.ErroPlanilha, ev.ErroEnvio) as erro:
        print(f"Erro: {erro}", file=sys.stderr)
        return 1
    return 0


# --------------------------------------------------------------------------
# Interface gráfica
# --------------------------------------------------------------------------

def abrir_interface() -> None:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    def configurar_estilo(raiz):
        estilo = ttk.Style(raiz)
        estilo.theme_use("clam")
        estilo.configure(".", background=CORES["fundo"], foreground=CORES["texto"], font=(FONTE, 10))
        estilo.configure("Painel.TFrame", background=CORES["painel"])
        estilo.configure("Painel.TLabel", background=CORES["painel"])
        estilo.configure("PainelSuave.TLabel", background=CORES["painel"], foreground=CORES["texto_suave"])
        estilo.configure("Titulo.TLabel", background=CORES["painel"], foreground=CORES["destaque"],
                         font=(FONTE, 11, "bold"))
        estilo.configure("Suave.TLabel", foreground=CORES["texto_suave"])
        estilo.configure("TButton", background=CORES["borda"], foreground=CORES["texto"], borderwidth=0,
                         padding=(12, 6), font=(FONTE, 10, "bold"))
        estilo.map("TButton", background=[("disabled", CORES["painel"]), ("active", "#475569")],
                   foreground=[("disabled", CORES["texto_suave"])])
        estilo.configure("Destaque.TButton", background=CORES["destaque"], foreground=CORES["fundo"])
        estilo.map("Destaque.TButton", background=[("disabled", CORES["painel"]), ("active", "#0ea5e9")])
        estilo.configure("Verde.TButton", background=CORES["verde"], foreground="#052e16")
        estilo.map("Verde.TButton", background=[("disabled", CORES["painel"]), ("active", "#16a34a")])
        estilo.configure("TCheckbutton", background=CORES["painel"], foreground=CORES["texto"])
        estilo.map("TCheckbutton", background=[("active", CORES["painel"])],
                   indicatorcolor=[("selected", CORES["destaque"]), ("!selected", CORES["fundo"])])
        campo = dict(fieldbackground=CORES["fundo"], foreground=CORES["texto"], insertcolor=CORES["texto"],
                     bordercolor=CORES["borda"], lightcolor=CORES["fundo"], darkcolor=CORES["fundo"])
        estilo.configure("TEntry", **campo)
        estilo.configure("TCombobox", arrowcolor=CORES["texto"], background=CORES["borda"], **campo)
        estilo.map("TCombobox", fieldbackground=[("readonly", CORES["fundo"])],
                   foreground=[("readonly", CORES["texto"])], selectbackground=[("readonly", CORES["fundo"])],
                   selectforeground=[("readonly", CORES["texto"])])
        raiz.option_add("*TCombobox*Listbox.background", CORES["painel"])
        raiz.option_add("*TCombobox*Listbox.foreground", CORES["texto"])

    class Aplicativo(tk.Tk):
        def __init__(self) -> None:
            super().__init__()
            self.title("Relatório de Vendas por E-mail")
            self.geometry("1120x720")
            self.minsize(1040, 680)
            self.configure(bg=CORES["fundo"])
            configurar_estilo(self)
            self.config_app = ev.Configuracao.carregar()
            self.planilha: Path | None = None
            self.indicadores: vd.Indicadores | None = None
            self.respostas: queue.Queue = queue.Queue()
            self._montar()
            self.protocol("WM_DELETE_WINDOW", self._fechar)

        # -------------------------------------------------------------- tela

        def _montar(self) -> None:
            c = self.config_app
            esquerda = ttk.Frame(self, style="Painel.TFrame", padding=16, width=400)
            esquerda.pack(side="left", fill="y", padx=(16, 8), pady=16)
            esquerda.pack_propagate(False)
            ttk.Label(esquerda, text="Planilha de vendas", style="Titulo.TLabel").pack(anchor="w")
            linha = ttk.Frame(esquerda, style="Painel.TFrame")
            linha.pack(fill="x", pady=(8, 4))
            ttk.Button(linha, text="Abrir planilha...", style="Destaque.TButton", command=self.abrir).pack(side="left")
            ttk.Button(linha, text="Usar exemplo", command=self.usar_exemplo).pack(side="left", padx=8)
            self.lbl_planilha = ttk.Label(esquerda, text="Nenhuma planilha aberta", style="PainelSuave.TLabel",
                                          wraplength=360)
            self.lbl_planilha.pack(anchor="w")
            self.var_ultimo_dia = tk.BooleanVar(value=c.somente_ultimo_dia)
            ttk.Checkbutton(esquerda, text="Só o último dia da planilha (relatório diário)",
                            variable=self.var_ultimo_dia, command=self.recalcular).pack(anchor="w", pady=(8, 12))

            self.lbl_periodo = ttk.Label(esquerda, text="", style="PainelSuave.TLabel")
            self.lbl_periodo.pack(anchor="w")
            cartoes = tk.Frame(esquerda, bg=CORES["painel"])
            cartoes.pack(fill="x", pady=(6, 10))
            self.cartoes = {}
            for i, (chave, rotulo) in enumerate((("faturamento", "Faturamento"), ("quantidade", "Produtos vendidos"),
                                                 ("vendas", "Vendas"), ("ticket_medio", "Ticket médio"))):
                cartao = tk.Frame(cartoes, bg=CORES["fundo"], padx=12, pady=8)
                cartao.grid(row=i // 2, column=i % 2, sticky="nsew", padx=3, pady=3)
                cartoes.columnconfigure(i % 2, weight=1)
                tk.Label(cartao, text=rotulo, bg=CORES["fundo"], fg=CORES["texto_suave"], font=(FONTE, 9)).pack(anchor="w")
                valor = tk.Label(cartao, text="—", bg=CORES["fundo"], fg=CORES["texto"], font=(FONTE, 15, "bold"))
                valor.pack(anchor="w")
                self.cartoes[chave] = valor
            ttk.Label(esquerda, text="Produtos com maior faturamento", style="PainelSuave.TLabel").pack(anchor="w",
                                                                                                    pady=(6, 4))
            self.txt_top = tk.Text(esquerda, height=7, bg=CORES["fundo"], fg=CORES["texto"], relief="flat",
                                   font=(FONTE_MONO, 9), padx=8, pady=6, highlightthickness=0, state="disabled")
            self.txt_top.pack(fill="x")

            direita = ttk.Frame(self, style="Painel.TFrame", padding=16)
            direita.pack(side="left", fill="both", expand=True, padx=(8, 16), pady=16)
            ttk.Label(direita, text="E-mail", style="Titulo.TLabel").grid(row=0, column=0, sticky="w")
            direita.columnconfigure(1, weight=1)

            self.var_provedor = tk.StringVar(value=c.provedor)
            self.var_servidor = tk.StringVar(value=c.servidor)
            self.var_porta = tk.StringVar(value=str(c.porta))
            self.var_remetente = tk.StringVar(value=c.remetente)
            self.var_senha = tk.StringVar(value=os.environ.get("EMAIL_SENHA_APP", ""))
            self.var_destinatarios = tk.StringVar(value=c.destinatarios)
            self.var_assunto = tk.StringVar(value=c.assunto)
            self.var_assinatura = tk.StringVar(value=c.assinatura)

            def rotulo(texto, linha_grid):
                ttk.Label(direita, text=texto, style="PainelSuave.TLabel").grid(row=linha_grid, column=0, sticky="w",
                                                                              pady=3, padx=(0, 10))

            rotulo("Provedor", 1)
            servidor = ttk.Frame(direita, style="Painel.TFrame")
            servidor.grid(row=1, column=1, sticky="ew", pady=3)
            provedor = ttk.Combobox(servidor, textvariable=self.var_provedor, values=list(ev.PROVEDORES),
                                    state="readonly", width=22)
            provedor.pack(side="left")
            provedor.bind("<<ComboboxSelected>>", lambda _e: self._trocar_provedor())
            ttk.Entry(servidor, textvariable=self.var_servidor, width=24).pack(side="left", padx=8, ipady=2)
            ttk.Label(servidor, text="porta", style="PainelSuave.TLabel").pack(side="left")
            ttk.Entry(servidor, textvariable=self.var_porta, width=6).pack(side="left", padx=4, ipady=2)
            campos = (("Remetente", self.var_remetente, ""), ("Senha de app", self.var_senha, "•"),
                      ("Para (vírgula)", self.var_destinatarios, ""), ("Assunto", self.var_assunto, ""),
                      ("Assinatura", self.var_assinatura, ""))
            for i, (texto, variavel, oculto) in enumerate(campos, start=2):
                rotulo(texto, i)
                ttk.Entry(direita, textvariable=variavel, show=oculto).grid(row=i, column=1, sticky="ew", pady=3, ipady=2)
            ttk.Label(direita, text="A senha não é salva. Use uma senha de app do provedor (veja o README).",
                      style="PainelSuave.TLabel", font=(FONTE, 8)).grid(row=7, column=1, sticky="w")

            rotulo("Mensagem", 8)
            self.txt_modelo = tk.Text(direita, height=12, bg=CORES["fundo"], fg=CORES["texto"], relief="flat",
                                      insertbackground=CORES["texto"], font=(FONTE_MONO, 10), padx=10, pady=8,
                                      highlightthickness=1, highlightbackground=CORES["borda"], wrap="word", undo=True)
            self.txt_modelo.grid(row=8, column=1, sticky="nsew", pady=3)
            self.txt_modelo.insert("1.0", c.modelo)
            direita.rowconfigure(8, weight=1)
            ttk.Label(direita, text=f"Campos: {CAMPOS_MODELO}", style="PainelSuave.TLabel", font=(FONTE, 8),
                      wraplength=560).grid(row=9, column=1, sticky="w")

            anexos = ttk.Frame(direita, style="Painel.TFrame")
            anexos.grid(row=10, column=1, sticky="w", pady=(8, 0))
            self.var_anexar_resumo = tk.BooleanVar(value=c.anexar_resumo)
            self.var_anexar_planilha = tk.BooleanVar(value=c.anexar_planilha)
            ttk.Checkbutton(anexos, text="Anexar resumo (.xlsx)", variable=self.var_anexar_resumo).pack(side="left")
            ttk.Checkbutton(anexos, text="Anexar a planilha original",
                            variable=self.var_anexar_planilha).pack(side="left", padx=16)

            botoes = ttk.Frame(direita, style="Painel.TFrame")
            botoes.grid(row=11, column=0, columnspan=2, sticky="ew", pady=(14, 0))
            self.btn_enviar = ttk.Button(botoes, text="Enviar", style="Verde.TButton", command=self.enviar)
            self.btn_enviar.pack(side="right")
            ttk.Button(botoes, text="Salvar .eml (abrir no Outlook)", command=self.salvar_eml).pack(side="right", padx=8)
            ttk.Button(botoes, text="Pré-visualizar", command=self.previsualizar).pack(side="right")
            ttk.Button(botoes, text="Restaurar modelo", command=self._restaurar_modelo).pack(side="left")

            self.lbl_status = ttk.Label(self, text="", style="Suave.TLabel")
            self.lbl_status.place(relx=0, rely=1, x=16, y=-4, anchor="sw")

        def status(self, texto: str, cor: str = "texto_suave") -> None:
            self.lbl_status.configure(text=texto, foreground=CORES[cor])

        def _trocar_provedor(self) -> None:
            servidor, porta = ev.PROVEDORES[self.var_provedor.get()]
            self.var_servidor.set(servidor)
            self.var_porta.set(str(porta))

        def _restaurar_modelo(self) -> None:
            self.txt_modelo.delete("1.0", "end")
            self.txt_modelo.insert("1.0", ev.MODELO_PADRAO)

        def _ler_config(self) -> ev.Configuracao:
            c = self.config_app
            c.provedor, c.servidor = self.var_provedor.get(), self.var_servidor.get().strip()
            try:
                c.porta = int(self.var_porta.get())
            except ValueError:
                c.porta = 587
            c.remetente, c.destinatarios = self.var_remetente.get().strip(), self.var_destinatarios.get().strip()
            c.assunto, c.assinatura = self.var_assunto.get(), self.var_assinatura.get()
            c.modelo = self.txt_modelo.get("1.0", "end-1c")
            c.anexar_resumo, c.anexar_planilha = self.var_anexar_resumo.get(), self.var_anexar_planilha.get()
            c.somente_ultimo_dia = self.var_ultimo_dia.get()
            try:
                c.salvar()
            except OSError:
                pass
            return c

        # -------------------------------------------------------------- planilha

        def abrir(self) -> None:
            caminho = filedialog.askopenfilename(parent=self, title="Planilha de vendas",
                                                 filetypes=[("Planilhas", "*.xlsx *.xlsm *.csv")])
            if caminho:
                self.planilha = Path(caminho)
                self.recalcular()

        def usar_exemplo(self) -> None:
            pasta = Path(tempfile.mkdtemp(prefix="vendas_exemplo_"))
            self.planilha = vd.gerar_exemplo(pasta / "Vendas - Dez (FICTÍCIO).xlsx")
            self.recalcular()

        def recalcular(self) -> None:
            if not self.planilha:
                return
            try:
                lista = vd.ler_vendas(self.planilha)
            except vd.ErroPlanilha as erro:
                messagebox.showerror("Planilha", str(erro), parent=self)
                return
            total_linhas = len(lista)
            if self.var_ultimo_dia.get():
                lista = vd.filtrar_ultimo_dia(lista)
            ind = self.indicadores = vd.calcular(lista)
            self.lbl_planilha.configure(text=f"{self.planilha.name} · {total_linhas} linhas")
            self.lbl_periodo.configure(text=f"Período: {ind.periodo}")
            textos = {"faturamento": vd.reais(ind.faturamento), "quantidade": vd.inteiro(ind.quantidade),
                      "vendas": vd.inteiro(ind.vendas), "ticket_medio": vd.reais(ind.ticket_medio)}
            for chave, texto in textos.items():
                self.cartoes[chave].configure(text=texto)
            self.txt_top.configure(state="normal")
            self.txt_top.delete("1.0", "end")
            for i, (nome, valor) in enumerate(ind.top_produtos, 1):
                self.txt_top.insert("end", f"{i}. {nome[:22]:<22} {vd.reais(valor):>14}\n")
            if not ind.top_produtos:
                self.txt_top.insert("end", "(a planilha não tem a coluna Produto)")
            self.txt_top.configure(state="disabled")
            self.status(f"Indicadores calculados para {ind.periodo}.", "verde")

        # -------------------------------------------------------------- e-mail

        def _mensagem(self):
            if not self.planilha:
                raise ev.ErroEnvio("abra a planilha de vendas primeiro")
            config = self._ler_config()
            try:
                indicadores, anexos = preparar(self.planilha, config)
            except vd.ErroPlanilha as erro:
                raise ev.ErroEnvio(str(erro)) from None
            return config, ev.montar_mensagem(config, indicadores, anexos)

        def previsualizar(self) -> None:
            try:
                _, mensagem = self._mensagem()
            except ev.ErroEnvio as erro:
                self.status(str(erro).capitalize(), "ambar")
                return
            janela = tk.Toplevel(self, bg=CORES["painel"], padx=16, pady=14)
            janela.title("Pré-visualização")
            janela.transient(self)
            janela.geometry(f"+{self.winfo_rootx() + 240}+{self.winfo_rooty() + 60}")
            anexos = ", ".join(p.get_filename() for p in mensagem.iter_attachments()) or "nenhum"
            cabecalho = (f"De: {mensagem['From'] or '(remetente não informado)'}\nPara: {mensagem['To']}\n"
                         f"Assunto: {mensagem['Subject']}\nAnexos: {anexos}")
            tk.Label(janela, text=cabecalho, justify="left", anchor="w", bg=CORES["painel"], fg=CORES["texto_suave"],
                     font=(FONTE, 10)).pack(fill="x")
            texto = tk.Text(janela, width=72, height=22, bg=CORES["fundo"], fg=CORES["texto"], relief="flat",
                            font=(FONTE, 10), padx=12, pady=10, wrap="word", highlightthickness=0)
            texto.insert("1.0", mensagem.get_body(("plain",)).get_content())
            texto.configure(state="disabled")
            texto.pack(fill="both", expand=True, pady=(10, 0))

        def salvar_eml(self) -> None:
            try:
                _, mensagem = self._mensagem()
            except ev.ErroEnvio as erro:
                self.status(str(erro).capitalize(), "ambar")
                return
            destino = filedialog.asksaveasfilename(parent=self, title="Salvar mensagem", defaultextension=".eml",
                                                   initialfile="Relatorio de vendas.eml",
                                                   filetypes=[("Mensagem de e-mail", "*.eml")])
            if destino:
                ev.salvar_eml(mensagem, destino)
                self.status(f"Mensagem salva em {destino}. Abra no Outlook/Thunderbird para enviar.", "verde")

        def enviar(self) -> None:
            try:
                config, mensagem = self._mensagem()
            except ev.ErroEnvio as erro:
                self.status(str(erro).capitalize(), "ambar")
                return
            if not messagebox.askyesno("Enviar", f"Enviar \"{mensagem['Subject']}\" para:\n{mensagem['To']}?",
                                       parent=self):
                return
            senha = self.var_senha.get()
            self.btn_enviar.state(["disabled"])
            self.status(f"Enviando por {config.servidor}...", "destaque")

            def tarefa():
                try:
                    ev.enviar(mensagem, config, senha)
                    self.respostas.put(None)
                except ev.ErroEnvio as erro:
                    self.respostas.put(erro)

            threading.Thread(target=tarefa, daemon=True).start()
            self.after(100, lambda: self._aguardar_envio(mensagem))

        def _aguardar_envio(self, mensagem) -> None:
            try:
                resultado = self.respostas.get_nowait()
            except queue.Empty:
                self.after(100, lambda: self._aguardar_envio(mensagem))
                return
            self.btn_enviar.state(["!disabled"])
            if resultado is None:
                self.status(f"Relatório enviado para {mensagem['To']}.", "verde")
            else:
                self.status(str(resultado).capitalize(), "vermelho")

        def _fechar(self) -> None:
            self._ler_config()
            self.destroy()

    Aplicativo().mainloop()


def main() -> None:
    if len(sys.argv) > 1:
        sys.exit(linha_de_comando(sys.argv[1:]))
    abrir_interface()


if __name__ == "__main__":
    main()
