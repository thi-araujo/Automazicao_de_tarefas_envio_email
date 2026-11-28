"""Leitura da planilha de vendas e cálculo dos indicadores do relatório.

A planilha (.xlsx ou .csv) precisa das colunas de quantidade e valor final.
Data, loja e produto são opcionais, mas enriquecem o relatório. Os nomes
aceitos seguem o relatório original ("Vendas - Dez.xlsx") e variações comuns:

    Código Venda | Data | ID Loja | Produto | Quantidade | Valor Unitário | Valor Final
"""

from __future__ import annotations

import csv
import random
import re
import unicodedata
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from decimal import Decimal, InvalidOperation
from pathlib import Path

APELIDOS = {
    "quantidade": {"quantidade", "qtde", "qtd", "quant"},
    "valor_final": {"valorfinal", "valortotal", "total", "faturamento", "valor"},
    "data": {"data", "datavenda", "dia"},
    "loja": {"idloja", "loja", "filial"},
    "produto": {"produto", "item", "descricao"},
}


class ErroPlanilha(Exception):
    pass


@dataclass
class Venda:
    quantidade: int
    valor: Decimal
    data: date | None = None
    loja: str = ""
    produto: str = ""


@dataclass
class Indicadores:
    faturamento: Decimal
    quantidade: int
    vendas: int
    ticket_medio: Decimal
    inicio: date | None
    fim: date | None
    top_produtos: list[tuple[str, Decimal]] = field(default_factory=list)
    top_lojas: list[tuple[str, Decimal]] = field(default_factory=list)

    @property
    def periodo(self) -> str:
        if not self.inicio:
            return "todo o período da planilha"
        if self.inicio == self.fim:
            return self.inicio.strftime("%d/%m/%Y")
        return f"{self.inicio:%d/%m/%Y} a {self.fim:%d/%m/%Y}"


def _simplificar(texto) -> str:
    sem_acento = unicodedata.normalize("NFKD", str(texto or "")).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]", "", sem_acento.lower())


def _numero(valor) -> Decimal:
    if isinstance(valor, (int, float, Decimal)) and not isinstance(valor, bool):
        return Decimal(str(valor))
    texto = re.sub(r"[^\d,.\-]", "", str(valor or ""))
    if "," in texto:
        texto = texto.replace(".", "").replace(",", ".")
    try:
        return Decimal(texto)
    except InvalidOperation:
        raise ValueError(f"número inválido: {valor!r}") from None


def _data(valor) -> date | None:
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    texto = str(valor or "").strip()
    for formato in ("%d/%m/%Y", "%Y-%m-%d", "%d/%m/%y", "%Y-%m-%d %H:%M:%S"):
        try:
            return datetime.strptime(texto, formato).date()
        except ValueError:
            continue
    return None


def _linhas(caminho: Path) -> list[list]:
    sufixo = caminho.suffix.lower()
    if sufixo in (".xlsx", ".xlsm"):
        from openpyxl import load_workbook

        livro = load_workbook(caminho, read_only=True, data_only=True)
        try:
            return [list(l) for l in livro.active.iter_rows(values_only=True)]
        finally:
            livro.close()
    if sufixo == ".csv":
        texto = None
        for codificacao in ("utf-8-sig", "cp1252"):
            try:
                texto = caminho.read_text(encoding=codificacao)
                break
            except UnicodeDecodeError:
                continue
        if texto is None:
            raise ErroPlanilha("codificação do CSV não reconhecida")
        primeira = texto.splitlines()[0] if texto else ""
        separador = ";" if primeira.count(";") >= primeira.count(",") else ","
        return list(csv.reader(texto.splitlines(), delimiter=separador))
    raise ErroPlanilha(f"formato não suportado: {sufixo or 'sem extensão'} (use .xlsx ou .csv)")


def ler_vendas(caminho: str | Path) -> list[Venda]:
    caminho = Path(caminho)
    try:
        linhas = [l for l in _linhas(caminho) if any(c not in (None, "") for c in l)]
    except OSError as erro:
        raise ErroPlanilha(f"não foi possível abrir {caminho.name}: {erro}") from erro
    if not linhas:
        raise ErroPlanilha("a planilha está vazia")
    cabecalho = [_simplificar(c) for c in linhas[0]]
    indices = {}
    for campo, apelidos in APELIDOS.items():
        for i, nome in enumerate(cabecalho):
            if nome in apelidos and i not in indices.values():
                indices[campo] = i
                break
    faltando = [c for c in ("quantidade", "valor_final") if c not in indices]
    if faltando:
        nomes = {"quantidade": "Quantidade", "valor_final": "Valor Final"}
        raise ErroPlanilha("coluna(s) não encontrada(s): " + ", ".join(nomes[c] for c in faltando))

    vendas, erros = [], []
    for numero, linha in enumerate(linhas[1:], start=2):
        def celula(campo):
            i = indices.get(campo)
            return linha[i] if i is not None and i < len(linha) else None
        try:
            vendas.append(Venda(
                quantidade=int(_numero(celula("quantidade"))), valor=_numero(celula("valor_final")),
                data=_data(celula("data")), loja=str(celula("loja") or "").strip(),
                produto=str(celula("produto") or "").strip(),
            ))
        except ValueError as erro:
            erros.append(f"linha {numero}: {erro}")
    if erros:
        raise ErroPlanilha("dados inválidos:\n" + "\n".join(erros[:10]))
    if not vendas:
        raise ErroPlanilha("nenhuma venda encontrada")
    return vendas


def filtrar_ultimo_dia(vendas: list[Venda]) -> list[Venda]:
    """Só as vendas do dia mais recente da planilha (o "faturamento de ontem" do relatório original)."""
    datas = [v.data for v in vendas if v.data]
    if not datas:
        return vendas
    ultimo = max(datas)
    return [v for v in vendas if v.data == ultimo]


def calcular(vendas: list[Venda], top: int = 5) -> Indicadores:
    faturamento = sum((v.valor for v in vendas), Decimal("0"))
    quantidade = sum(v.quantidade for v in vendas)
    por_produto: dict[str, Decimal] = defaultdict(Decimal)
    por_loja: dict[str, Decimal] = defaultdict(Decimal)
    for v in vendas:
        if v.produto:
            por_produto[v.produto] += v.valor
        if v.loja:
            por_loja[v.loja] += v.valor
    datas = [v.data for v in vendas if v.data]
    ordenar = lambda d: sorted(d.items(), key=lambda par: (-par[1], par[0]))[:top]  # noqa: E731
    return Indicadores(
        faturamento=faturamento, quantidade=quantidade, vendas=len(vendas),
        ticket_medio=(faturamento / len(vendas)).quantize(Decimal("0.01")) if vendas else Decimal("0"),
        inicio=min(datas) if datas else None, fim=max(datas) if datas else None,
        top_produtos=ordenar(por_produto), top_lojas=ordenar(por_loja),
    )


def reais(valor: Decimal) -> str:
    texto = f"{valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {texto}"


def inteiro(valor: int) -> str:
    return f"{valor:,}".replace(",", ".")


def gerar_exemplo(destino: str | Path, dias: int = 31, semente: int = 12) -> Path:
    """Cria uma planilha de vendas FICTÍCIA no formato do relatório original."""
    from openpyxl import Workbook
    from openpyxl.styles import Font

    rng = random.Random(semente)
    produtos = {"Camiseta": 49.90, "Calça Jeans": 159.90, "Tênis": 289.90, "Boné": 39.90, "Jaqueta": 249.90,
                "Meia (par)": 14.90, "Mochila": 129.90, "Óculos de sol": 89.90}
    lojas = ["Loja Centro (FICTÍCIA)", "Loja Shopping (FICTÍCIA)", "Loja Online (FICTÍCIA)"]
    livro = Workbook()
    aba = livro.active
    aba.title = "Vendas"
    aba.append(["Código Venda", "Data", "ID Loja", "Produto", "Quantidade", "Valor Unitário", "Valor Final"])
    inicio = date(2026, 12, 1)
    codigo = 1000
    for dia in range(dias):
        for _ in range(rng.randint(18, 34)):
            produto = rng.choice(list(produtos))
            quantidade = rng.choices([1, 2, 3, 4], weights=[60, 25, 10, 5])[0]
            unitario = produtos[produto]
            codigo += 1
            aba.append([codigo, inicio + timedelta(days=dia), rng.choice(lojas), produto, quantidade, unitario,
                        round(unitario * quantidade, 2)])
    for celula in aba[1]:
        celula.font = Font(bold=True)
    for linha in aba.iter_rows(min_row=2, min_col=2, max_col=2):
        linha[0].number_format = "DD/MM/YYYY"
    for letra, largura in zip("ABCDEFG", (14, 12, 26, 16, 12, 15, 13)):
        aba.column_dimensions[letra].width = largura
    destino = Path(destino)
    livro.save(destino)
    return destino
