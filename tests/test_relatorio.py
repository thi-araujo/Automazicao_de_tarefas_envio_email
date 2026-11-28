import email
import socket
import sys
import tempfile
import time
import unittest
from datetime import date
from decimal import Decimal
from email import policy
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import envio as ev  # noqa: E402
import vendas as vd  # noqa: E402

try:
    from aiosmtpd.controller import Controller
except ImportError:  # o teste com servidor SMTP local é pulado sem aiosmtpd
    Controller = None


def vendas_simples():
    return [
        vd.Venda(2, Decimal("100.00"), date(2026, 12, 1), "Loja A", "Camiseta"),
        vd.Venda(1, Decimal("300.00"), date(2026, 12, 2), "Loja B", "Tênis"),
        vd.Venda(3, Decimal("150.00"), date(2026, 12, 2), "Loja A", "Camiseta"),
    ]


class TestVendas(unittest.TestCase):
    def test_indicadores(self):
        ind = vd.calcular(vendas_simples())
        self.assertEqual(ind.faturamento, Decimal("550.00"))
        self.assertEqual(ind.quantidade, 6)
        self.assertEqual(ind.vendas, 3)
        self.assertEqual(ind.ticket_medio, Decimal("183.33"))
        self.assertEqual(ind.top_produtos, [("Tênis", Decimal("300.00")), ("Camiseta", Decimal("250.00"))])
        self.assertEqual(ind.top_lojas[0], ("Loja B", Decimal("300.00")))
        self.assertEqual(ind.periodo, "01/12/2026 a 02/12/2026")

    def test_ultimo_dia(self):
        ind = vd.calcular(vd.filtrar_ultimo_dia(vendas_simples()))
        self.assertEqual(ind.faturamento, Decimal("450.00"))
        self.assertEqual(ind.periodo, "02/12/2026")

    def test_formatacao(self):
        self.assertEqual(vd.reais(Decimal("1234567.8")), "R$ 1.234.567,80")
        self.assertEqual(vd.inteiro(1234567), "1.234.567")

    def test_planilha_de_exemplo(self):
        with tempfile.TemporaryDirectory() as pasta:
            caminho = vd.gerar_exemplo(Path(pasta) / "vendas.xlsx", dias=5)
            vendas = vd.ler_vendas(caminho)
            self.assertGreater(len(vendas), 80)
            self.assertTrue(all(v.data and v.loja and v.produto for v in vendas))
            soma = sum((v.valor for v in vendas), Decimal("0"))
            self.assertEqual(vd.calcular(vendas).faturamento, soma)

    def test_csv_com_nomes_diferentes(self):
        with tempfile.TemporaryDirectory() as pasta:
            arquivo = Path(pasta) / "vendas.csv"
            arquivo.write_text("Dia;Filial;Item;Qtd;Valor Total\n05/12/2026;Centro;Boné;2;79,80\n"
                               "06/12/2026;Centro;Meia;1;14,90\n", encoding="cp1252")
            vendas = vd.ler_vendas(arquivo)
            self.assertEqual([v.valor for v in vendas], [Decimal("79.80"), Decimal("14.90")])
            self.assertEqual(vendas[0].data, date(2026, 12, 5))
            self.assertEqual(vendas[0].produto, "Boné")

    def test_erros_da_planilha(self):
        with tempfile.TemporaryDirectory() as pasta:
            sem_coluna = Path(pasta) / "a.csv"
            sem_coluna.write_text("Produto;Quantidade\nX;1\n", encoding="utf-8")
            with self.assertRaises(vd.ErroPlanilha) as contexto:
                vd.ler_vendas(sem_coluna)
            self.assertIn("Valor Final", str(contexto.exception))
            valor_ruim = Path(pasta) / "b.csv"
            valor_ruim.write_text("Quantidade;Valor Final\n1;abc\n", encoding="utf-8")
            with self.assertRaises(vd.ErroPlanilha) as contexto:
                vd.ler_vendas(valor_ruim)
            self.assertIn("linha 2", str(contexto.exception))
            with self.assertRaises(vd.ErroPlanilha):
                vd.ler_vendas(Path(pasta) / "c.txt")


class TestMensagem(unittest.TestCase):
    def setUp(self):
        self.ind = vd.calcular(vendas_simples())
        self.config = ev.Configuracao(remetente="relatorios@exemplo.com.br",
                                      destinatarios="ana@exemplo.com.br; bia@exemplo.com.br", assinatura="Equipe")

    def test_modelo_preenchido(self):
        mensagem = ev.montar_mensagem(self.config, self.ind)
        self.assertEqual(mensagem["Subject"], "Relatório de Vendas - 01/12/2026 a 02/12/2026")
        self.assertEqual(mensagem["To"], "ana@exemplo.com.br, bia@exemplo.com.br")
        texto = mensagem.get_body(("plain",)).get_content()
        self.assertIn("Faturamento: R$ 550,00", texto)
        self.assertIn("1. Tênis: R$ 300,00", texto)
        self.assertIn("Equipe", texto)
        self.assertIn("<table", mensagem.get_body(("html",)).get_content())

    def test_campo_desconhecido_fica_como_esta(self):
        self.assertEqual(ev.preencher("Olá {nome}, total {faturamento}", {"faturamento": "R$ 1"}),
                         "Olá {nome}, total R$ 1")
        with self.assertRaises(ev.ErroEnvio):
            ev.preencher("chave aberta {", {})

    def test_html_escapa_texto(self):
        self.config.modelo = "<script>alert(1)</script> {faturamento}"
        html = ev.montar_mensagem(self.config, self.ind).get_body(("html",)).get_content()
        self.assertNotIn("<script>", html)
        self.assertIn("&lt;script&gt;", html)

    def test_emails_invalidos(self):
        self.config.destinatarios = "ana@exemplo.com.br, isso-nao-e-email"
        with self.assertRaises(ev.ErroEnvio) as contexto:
            ev.montar_mensagem(self.config, self.ind)
        self.assertIn("isso-nao-e-email", str(contexto.exception))
        self.config.destinatarios = ""
        with self.assertRaises(ev.ErroEnvio):
            ev.montar_mensagem(self.config, self.ind)

    def test_anexos_e_eml(self):
        with tempfile.TemporaryDirectory() as pasta:
            resumo = ev.gerar_resumo_xlsx(self.ind, Path(pasta) / "resumo.xlsx")
            mensagem = ev.montar_mensagem(self.config, self.ind, [resumo])
            nomes = [parte.get_filename() for parte in mensagem.iter_attachments()]
            self.assertEqual(nomes, ["resumo.xlsx"])
            eml = Path(pasta) / "relatorio.eml"
            ev.salvar_eml(mensagem, eml)
            lida = email.message_from_bytes(eml.read_bytes(), policy=policy.default)
            self.assertEqual(lida["X-Unsent"], "1")
            self.assertEqual(lida["Subject"], mensagem["Subject"])

    def test_resumo_xlsx(self):
        from openpyxl import load_workbook
        with tempfile.TemporaryDirectory() as pasta:
            caminho = ev.gerar_resumo_xlsx(self.ind, Path(pasta) / "resumo.xlsx")
            aba = load_workbook(caminho).active
            valores = {aba.cell(l, 1).value: aba.cell(l, 2).value for l in range(1, aba.max_row + 1)}
            self.assertEqual(valores["Faturamento"], 550.0)
            self.assertEqual(valores["Tênis"], 300.0)

    def test_configuracao(self):
        with tempfile.TemporaryDirectory() as pasta:
            arquivo = Path(pasta) / "config.json"
            self.config.salvar(arquivo)
            self.assertEqual(ev.Configuracao.carregar(arquivo), self.config)
            self.assertNotIn("senha", arquivo.read_text(encoding="utf-8").lower())


class SMTPFalso:
    """Imita smtplib.SMTP e guarda o que aconteceu."""

    def __init__(self, servidor, porta, timeout=None, context=None, starttls=True, recusar_login=False):
        self.servidor, self.porta = servidor, porta
        self.oferece_starttls, self.recusar_login = starttls, recusar_login
        self.eventos = []

    def __enter__(self):
        return self

    def __exit__(self, *args):
        self.eventos.append("quit")

    def ehlo(self):
        self.eventos.append("ehlo")

    def has_extn(self, nome):
        return nome == "starttls" and self.oferece_starttls

    def starttls(self, context=None):
        self.eventos.append("starttls")

    def login(self, usuario, senha):
        if self.recusar_login:
            import smtplib
            raise smtplib.SMTPAuthenticationError(535, b"bad credentials")
        self.eventos.append(f"login:{usuario}")

    def send_message(self, mensagem):
        self.eventos.append(f"send:{mensagem['To']}")


class TestEnvio(unittest.TestCase):
    def setUp(self):
        self.config = ev.Configuracao(servidor="smtp.exemplo.com", porta=587, remetente="eu@exemplo.com",
                                      destinatarios="voce@exemplo.com")
        self.mensagem = ev.montar_mensagem(self.config, vd.calcular(vendas_simples()))

    def enviar(self, **opcoes):
        criados = []

        def fabrica(*args, **kwargs):
            criados.append(SMTPFalso(*args, **kwargs, **opcoes))
            return criados[-1]

        ev.enviar(self.mensagem, self.config, "senha-de-app", fabrica_smtp=fabrica, fabrica_smtp_ssl=fabrica)
        return criados[0]

    def test_starttls_login_e_envio(self):
        smtp = self.enviar()
        self.assertEqual(smtp.eventos, ["ehlo", "starttls", "ehlo", "login:eu@exemplo.com", "send:voce@exemplo.com",
                                        "quit"])

    def test_porta_465_usa_ssl(self):
        self.config.porta = 465
        smtp = self.enviar(starttls=False)
        self.assertEqual(smtp.porta, 465)
        self.assertIn("login:eu@exemplo.com", smtp.eventos)

    def test_nao_manda_senha_sem_criptografia(self):
        with self.assertRaises(ev.ErroEnvio) as contexto:
            self.enviar(starttls=False)
        self.assertIn("STARTTLS", str(contexto.exception))

    def test_senha_recusada(self):
        with self.assertRaises(ev.ErroEnvio) as contexto:
            self.enviar(recusar_login=True)
        self.assertIn("senha de app", str(contexto.exception))

    def test_campos_obrigatorios(self):
        self.config.servidor = ""
        with self.assertRaises(ev.ErroEnvio):
            ev.enviar(self.mensagem, self.config, "x")


@unittest.skipUnless(Controller, "aiosmtpd não instalado")
class TestServidorLocal(unittest.TestCase):
    """Envio de verdade, por rede, para um servidor SMTP local (sem login, como um relay interno)."""

    def test_entrega(self):
        recebidas = []

        class Manipulador:
            async def handle_DATA(self, servidor, sessao, envelope):
                recebidas.append(envelope)
                return "250 OK"

        with socket.socket() as s:
            s.bind(("127.0.0.1", 0))
            porta = s.getsockname()[1]
        controlador = Controller(Manipulador(), hostname="127.0.0.1", port=porta)
        controlador.start()
        try:
            config = ev.Configuracao(servidor="127.0.0.1", porta=porta, remetente="relatorio@exemplo.com",
                                     destinatarios="gerencia@exemplo.com")
            with tempfile.TemporaryDirectory() as pasta:
                resumo = ev.gerar_resumo_xlsx(vd.calcular(vendas_simples()), Path(pasta) / "resumo.xlsx")
                mensagem = ev.montar_mensagem(config, vd.calcular(vendas_simples()), [resumo])
                ev.enviar(mensagem, config, senha="")
            for _ in range(50):
                if recebidas:
                    break
                time.sleep(0.05)
        finally:
            controlador.stop()
        self.assertEqual(len(recebidas), 1)
        self.assertEqual(recebidas[0].rcpt_tos, ["gerencia@exemplo.com"])
        recebida = email.message_from_bytes(recebidas[0].content, policy=policy.default)
        self.assertIn("R$ 550,00", recebida.get_body(("plain",)).get_content())
        self.assertEqual([p.get_filename() for p in recebida.iter_attachments()], ["resumo.xlsx"])


if __name__ == "__main__":
    unittest.main()
