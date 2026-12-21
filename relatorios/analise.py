"""Consolidação dos dados: totais por mês, produto e vendedor."""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass
from decimal import Decimal

from .leitura import Venda


@dataclass
class Resumo:
    faturamento: Decimal
    pedidos: int
    itens: int
    ticket_medio: Decimal
    por_mes: list[tuple[str, Decimal]]
    por_produto: list[tuple[str, int, Decimal]]
    por_vendedor: list[tuple[str, int, Decimal]]
    periodo: tuple[str, str]


def _ranking(vendas: list[Venda], chave) -> list[tuple[str, int, Decimal]]:
    qtd: dict[str, int] = defaultdict(int)
    total: dict[str, Decimal] = defaultdict(Decimal)
    for v in vendas:
        qtd[chave(v)] += v.quantidade
        total[chave(v)] += v.total
    return sorted(((k, qtd[k], total[k]) for k in total), key=lambda x: x[2], reverse=True)


def resumir(vendas: list[Venda]) -> Resumo:
    if not vendas:
        raise ValueError("nenhuma venda válida para resumir")

    faturamento = sum((v.total for v in vendas), Decimal(0))
    por_mes: dict[str, Decimal] = defaultdict(Decimal)
    for v in vendas:
        por_mes[v.data.strftime("%Y-%m")] += v.total

    datas = sorted(v.data for v in vendas)
    return Resumo(
        faturamento=faturamento,
        pedidos=len(vendas),
        itens=sum(v.quantidade for v in vendas),
        ticket_medio=(faturamento / len(vendas)).quantize(Decimal("0.01")),
        por_mes=sorted(por_mes.items()),
        por_produto=_ranking(vendas, lambda v: v.produto),
        por_vendedor=_ranking(vendas, lambda v: v.vendedor),
        periodo=(datas[0].strftime("%d/%m/%Y"), datas[-1].strftime("%d/%m/%Y")),
    )


def moeda(valor: Decimal) -> str:
    """Formata no padrão brasileiro: R$ 1.234,56."""
    texto = f"{valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {texto}"
