"""Montagem e envio do e-mail do relatório.

O envio usa SMTP (smtplib), o protocolo padrão de e-mail. Não depende de
clicar na tela, como a versão antiga com pyautogui. Também é possível salvar
a mensagem como .eml, que abre no Outlook, Thunderbird ou Apple Mail para
revisar e enviar, sem informar senha nenhuma ao programa.

A senha nunca é gravada em disco: é digitada na hora ou lida da variável de
ambiente EMAIL_SENHA_APP. Use sempre uma "senha de app" do provedor.
"""

from __future__ import annotations

import html
import json
import mimetypes
import re
import smtplib
import ssl
from dataclasses import asdict, dataclass, field
from email.message import EmailMessage
from email.utils import formatdate, make_msgid
from pathlib import Path
from typing import Callable

from vendas import Indicadores, inteiro, reais

ARQUIVO_CONFIG = Path.home() / ".relatorio_vendas_email.json"
TEMPO_LIMITE = 30

PROVEDORES = {
    "Gmail": ("smtp.gmail.com", 587),
    "Outlook / Hotmail": ("smtp-mail.outlook.com", 587),
    "Microsoft 365 (empresa)": ("smtp.office365.com", 587),
    "Yahoo": ("smtp.mail.yahoo.com", 465),
    "Outro": ("", 587),
}

MODELO_PADRAO = """Prezados, bom dia.

Segue o resumo de vendas de {periodo}:

• Faturamento: {faturamento}
• Produtos vendidos: {quantidade}
• Número de vendas: {vendas}
• Ticket médio: {ticket_medio}

Produtos com maior faturamento:
{top_produtos}

Atenciosamente,
{assinatura}"""

_EMAIL = re.compile(r"^[^@\s<>,;]+@[^@\s<>,;]+\.[a-zA-Z]{2,}$")


class ErroEnvio(Exception):
    pass


@dataclass
class Configuracao:
    provedor: str = "Gmail"
    servidor: str = "smtp.gmail.com"
    porta: int = 587
    remetente: str = ""
    destinatarios: str = ""
    assunto: str = "Relatório de Vendas - {periodo}"
    modelo: str = MODELO_PADRAO
    assinatura: str = ""
    anexar_resumo: bool = True
    anexar_planilha: bool = False
    somente_ultimo_dia: bool = False

    def salvar(self, caminho: Path = ARQUIVO_CONFIG) -> None:
        caminho.write_text(json.dumps(asdict(self), indent=2, ensure_ascii=False), encoding="utf-8")

    @classmethod
    def carregar(cls, caminho: Path = ARQUIVO_CONFIG) -> "Configuracao":
        try:
            dados = json.loads(caminho.read_text(encoding="utf-8"))
            padrao = asdict(cls())
            config = cls(**{k: type(v)(dados.get(k, v)) for k, v in padrao.items()})
            return config
        except (OSError, ValueError, TypeError):
            return cls()


def separar_emails(texto: str) -> list[str]:
    return [e.strip() for e in re.split(r"[,;\n]", texto or "") if e.strip()]


def validar_emails(enderecos: list[str]) -> list[str]:
    """Devolve os endereços inválidos."""
    return [e for e in enderecos if not _EMAIL.match(e)]


class _Seguro(dict):
    """Na hora de preencher o modelo, deixa {desconhecido} como está em vez de dar erro."""

    def __missing__(self, chave):
        return "{" + chave + "}"


def valores_do_modelo(ind: Indicadores, assinatura: str = "") -> dict[str, str]:
    top = "\n".join(f"  {i}. {nome}: {reais(valor)}" for i, (nome, valor) in enumerate(ind.top_produtos, 1))
    lojas = "\n".join(f"  {i}. {nome}: {reais(valor)}" for i, (nome, valor) in enumerate(ind.top_lojas, 1))
    return {
        "periodo": ind.periodo, "faturamento": reais(ind.faturamento), "quantidade": inteiro(ind.quantidade),
        "vendas": inteiro(ind.vendas), "ticket_medio": reais(ind.ticket_medio),
        "top_produtos": top or "  (a planilha não tem a coluna Produto)",
        "top_lojas": lojas or "  (a planilha não tem a coluna Loja)", "assinatura": assinatura,
    }


def preencher(modelo: str, valores: dict[str, str]) -> str:
    try:
        return modelo.format_map(_Seguro(valores))
    except (ValueError, IndexError) as erro:
        raise ErroEnvio(f"modelo com chaves {{ }} mal formadas: {erro}") from None


def _html(corpo: str, ind: Indicadores) -> str:
    """Versão HTML simples: o texto do modelo e uma tabelinha com os indicadores."""
    linhas = "".join(
        f"<tr><td style='padding:4px 12px 4px 0;color:#555'>{html.escape(rotulo)}</td>"
        f"<td style='padding:4px 0;font-weight:bold'>{html.escape(valor)}</td></tr>"
        for rotulo, valor in (("Faturamento", reais(ind.faturamento)), ("Produtos vendidos", inteiro(ind.quantidade)),
                              ("Número de vendas", inteiro(ind.vendas)), ("Ticket médio", reais(ind.ticket_medio))))
    texto = html.escape(corpo).replace("\n", "<br>")
    return (f"<div style='font-family:Segoe UI,Arial,sans-serif;font-size:14px;color:#222'>{texto}"
            f"<table style='margin-top:16px;border-top:2px solid #1e293b'>{linhas}</table></div>")


def montar_mensagem(config: Configuracao, ind: Indicadores, anexos: list[Path] = ()) -> EmailMessage:
    destinatarios = separar_emails(config.destinatarios)
    if not destinatarios:
        raise ErroEnvio("informe pelo menos um destinatário")
    invalidos = validar_emails(destinatarios + ([config.remetente] if config.remetente else []))
    if invalidos:
        raise ErroEnvio(f"e-mail inválido: {', '.join(invalidos)}")
    valores = valores_do_modelo(ind, config.assinatura)
    corpo = preencher(config.modelo, valores)
    mensagem = EmailMessage()
    mensagem["Subject"] = preencher(config.assunto, valores)
    if config.remetente:
        mensagem["From"] = config.remetente
    mensagem["To"] = ", ".join(destinatarios)
    mensagem["Date"] = formatdate(localtime=True)
    mensagem["Message-ID"] = make_msgid(domain=(config.remetente.split("@")[-1] if config.remetente else None))
    mensagem.set_content(corpo)
    mensagem.add_alternative(_html(corpo, ind), subtype="html")
    for anexo in anexos:
        tipo, _ = mimetypes.guess_type(anexo.name)
        principal, secundario = (tipo or "application/octet-stream").split("/", 1)
        mensagem.add_attachment(anexo.read_bytes(), maintype=principal, subtype=secundario, filename=anexo.name)
    return mensagem


def salvar_eml(mensagem: EmailMessage, destino: str | Path) -> None:
    """Salva a mensagem para abrir no programa de e-mail.

    O cabeçalho X-Unsent faz o Outlook abrir o arquivo como rascunho pronto
    para enviar, em vez de mensagem recebida.
    """
    Path(destino).write_bytes(b"X-Unsent: 1\r\n" + bytes(mensagem))


def enviar(mensagem: EmailMessage, config: Configuracao, senha: str,
           fabrica_smtp: Callable[..., smtplib.SMTP] | None = None,
           fabrica_smtp_ssl: Callable[..., smtplib.SMTP_SSL] | None = None) -> None:
    """Envia pela conexão SMTP. Porta 465 usa SSL direto; as outras, STARTTLS quando o servidor oferece."""
    if not config.servidor:
        raise ErroEnvio("informe o servidor SMTP")
    if not config.remetente:
        raise ErroEnvio("informe o e-mail do remetente")
    contexto = ssl.create_default_context()
    try:
        if int(config.porta) == 465:
            conexao = (fabrica_smtp_ssl or smtplib.SMTP_SSL)(config.servidor, 465, timeout=TEMPO_LIMITE,
                                                             context=contexto)
        else:
            conexao = (fabrica_smtp or smtplib.SMTP)(config.servidor, int(config.porta), timeout=TEMPO_LIMITE)
        with conexao:
            conexao.ehlo()
            if conexao.has_extn("starttls"):
                conexao.starttls(context=contexto)
                conexao.ehlo()
            elif int(config.porta) != 465 and senha:
                raise ErroEnvio("o servidor não oferece conexão segura (STARTTLS); a senha não será enviada")
            if senha:
                conexao.login(config.remetente, senha)
            conexao.send_message(mensagem)
    except smtplib.SMTPAuthenticationError:
        raise ErroEnvio("usuário ou senha recusados. Use uma senha de app (veja o README).") from None
    except smtplib.SMTPRecipientsRefused as erro:
        raise ErroEnvio(f"destinatário recusado pelo servidor: {', '.join(erro.recipients)}") from None
    except (smtplib.SMTPException, OSError) as erro:
        raise ErroEnvio(f"falha ao enviar: {erro}") from None


def gerar_resumo_xlsx(ind: Indicadores, destino: str | Path) -> Path:
    """Planilha curta com os indicadores, para anexar ao e-mail."""
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    livro = Workbook()
    aba = livro.active
    aba.title = "Resumo"
    titulo = Font(bold=True, color="FFFFFF")
    fundo = PatternFill("solid", fgColor="1E293B")
    aba.append(["Relatório de Vendas", ind.periodo])
    aba.append([])
    aba.append(["Indicador", "Valor"])
    for linha in (("Faturamento", float(ind.faturamento)), ("Produtos vendidos", ind.quantidade),
                  ("Número de vendas", ind.vendas), ("Ticket médio", float(ind.ticket_medio))):
        aba.append(list(linha))
    for nome_secao, itens in (("Produto", ind.top_produtos), ("Loja", ind.top_lojas)):
        if itens:
            aba.append([])
            aba.append([nome_secao, "Faturamento"])
            for nome, valor in itens:
                aba.append([nome, float(valor)])
    for linha in aba.iter_rows():
        if linha[0].value in ("Indicador", "Produto", "Loja") and linha[1].value in ("Valor", "Faturamento"):
            for celula in linha[:2]:
                celula.font, celula.fill = titulo, fundo
        elif isinstance(linha[1].value, float):
            linha[1].number_format = '"R$" #,##0.00'
    aba["A1"].font = Font(bold=True, size=13)
    aba.column_dimensions["A"].width = 30
    aba.column_dimensions["B"].width = 22
    destino = Path(destino)
    livro.save(destino)
    return destino
