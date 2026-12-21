"""Gera o relatório em Excel (com gráficos) e em HTML."""

from __future__ import annotations

import html
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from .analise import Resumo, moeda

AZUL = "112639"
PETROLEO = "00798C"
FORMATO_MOEDA = '"R$" #,##0.00'


def _cabecalho(aba, titulos: list[str]) -> None:
    aba.append(titulos)
    aba.row_dimensions[aba.max_row].height = 22
    for celula in aba[aba.max_row]:
        celula.font = Font(bold=True, color="FFFFFF")
        celula.fill = PatternFill("solid", fgColor=AZUL)
        celula.alignment = Alignment(horizontal="center", vertical="center")


def _larguras(aba) -> None:
    for coluna in aba.columns:
        maior = max(len(str(c.value or "")) for c in coluna)
        aba.column_dimensions[get_column_letter(coluna[0].column)].width = max(20, maior + 4)


def gerar_excel(resumo: Resumo, erros: list[str], destino: Path) -> Path:
    wb = Workbook()

    aba = wb.active
    aba.title = "Resumo"
    aba.append(["Relatório de vendas"])
    aba["A1"].font = Font(bold=True, size=16, color=AZUL)
    aba.append([f"Período: {resumo.periodo[0]} a {resumo.periodo[1]}"])
    aba.append([f"Gerado em {datetime.now():%d/%m/%Y %H:%M}"])
    aba.append([])
    _cabecalho(aba, ["Indicador", "Valor"])
    for nome, valor, formato in (
        ("Faturamento", resumo.faturamento, FORMATO_MOEDA),
        ("Pedidos", resumo.pedidos, "0"),
        ("Itens vendidos", resumo.itens, "0"),
        ("Ticket médio", resumo.ticket_medio, FORMATO_MOEDA),
        ("Linhas ignoradas", len(erros), "0"),
    ):
        aba.append([nome, valor])
        aba.cell(aba.max_row, 2).number_format = formato
    _larguras(aba)

    mes = wb.create_sheet("Por mês")
    _cabecalho(mes, ["Mês", "Faturamento"])
    for m, total in resumo.por_mes:
        mes.append([m, total])
        mes.cell(mes.max_row, 2).number_format = FORMATO_MOEDA
    _larguras(mes)
    grafico = LineChart()
    grafico.title = "Faturamento por mês"
    grafico.add_data(Reference(mes, min_col=2, min_row=1, max_row=mes.max_row), titles_from_data=True)
    grafico.legend = None
    grafico.series[0].graphicalProperties.line.solidFill = PETROLEO
    grafico.set_categories(Reference(mes, min_col=1, min_row=2, max_row=mes.max_row))
    grafico.height, grafico.width = 8, 16
    mes.add_chart(grafico, "D2")

    for titulo, dados in (("Por produto", resumo.por_produto), ("Por vendedor", resumo.por_vendedor)):
        a = wb.create_sheet(titulo)
        _cabecalho(a, [titulo.split()[-1].capitalize(), "Quantidade", "Faturamento"])
        for nome, qtd, total in dados:
            a.append([nome, qtd, total])
            a.cell(a.max_row, 3).number_format = FORMATO_MOEDA
        _larguras(a)
        barras = BarChart()
        barras.type = "bar"
        barras.title = f"Faturamento {titulo.lower()}"
        barras.legend = None
        barras.add_data(Reference(a, min_col=3, min_row=1, max_row=a.max_row), titles_from_data=True)
        barras.series[0].graphicalProperties.solidFill = PETROLEO
        barras.set_categories(Reference(a, min_col=1, min_row=2, max_row=a.max_row))
        barras.height, barras.width = 8, 16
        a.add_chart(barras, "E2")

    if erros:
        e = wb.create_sheet("Linhas ignoradas")
        _cabecalho(e, ["Problema encontrado"])
        for erro in erros:
            e.append([erro])
        _larguras(e)

    destino.parent.mkdir(parents=True, exist_ok=True)
    wb.save(destino)
    return destino


ESTILO = """
* { box-sizing:border-box }
body { margin:0; background:#edf2f6; color:#112639; font:15px/1.5 Inter, "Segoe UI", sans-serif; font-variant-numeric:tabular-nums }
main { max-width:994px; margin:24px auto; background:white }
header, article { padding:24px 36px }
header { background:#112639; color:white; border-top:4px solid #26d3e9 }
.titulo, footer { display:flex; align-items:center; justify-content:space-between; gap:8px; flex-wrap:wrap }
.titulo span { color:#a5dbe6 }
h1, h2, dl, dd, ul { margin:0 }
h1 { font-size:26px; letter-spacing:-.7px }
h2 { font-size:18px; margin-bottom:12px; letter-spacing:-.4px }
dl { display:grid; grid-template-columns:1.5fr 1fr 1fr 1fr; gap:16px; margin-top:18px; padding-top:18px; border-top:1px solid #314b60 }
dt { font-size:14px; color:#c9d7e1 }
dd { font-size:24px; font-weight:650; letter-spacing:-.5px; overflow-wrap:anywhere }
dl div:first-child dd { color:#57e6f8 }
.mes { display:grid; grid-template-columns:76px 1fr 134px; gap:14px; align-items:center; margin-top:8px }
.mes b { text-align:right }
.trilho { background:#ecf2f5 }
.trilho i { display:block; height:13px; background:#00798c }
.tabelas { display:grid; grid-template-columns:1fr 1fr; gap:36px; margin-top:28px }
table { border-collapse:collapse; width:100%; font-size:14px }
th, td { border-bottom:1px solid #dbe4eb; padding:7px 4px; text-align:right; overflow-wrap:anywhere }
th { font-weight:550; color:#466377; background:#eff5f7 }
th:first-child, td:first-child { text-align:left; padding-left:9px }
th:last-child, td:last-child { padding-right:9px }
aside { margin-top:24px; padding:12px 16px; border-left:3px solid #ce8217; color:#714208; background:#fff7e9; font-size:14px; overflow-wrap:anywhere }
ul { list-style:none; padding:4px 0 0 }
footer { border-top:1px solid #dbe4eb; padding:14px 36px; font-size:13px; color:#50677a }
@media (max-width:800px) {
  main { margin:0 }
  header, article, footer { padding:20px }
  dl { grid-template-columns:1.35fr 1fr }
  dd { font-size:clamp(16px,4.6vw,24px) }
  .tabelas { grid-template-columns:1fr; gap:24px }
}
@media (max-width:480px) {
  .mes { grid-template-columns:auto 1fr; gap:4px; margin-top:12px }
  .trilho { grid-column:1/-1; grid-row:2 }
  .trilho i { height:8px }
  table { font-size:13px }
  th:first-child, td:first-child { padding-left:3px }
  th:last-child, td:last-child { padding-right:3px }
}
@media print {
  main { margin:0 }
  header, .trilho { print-color-adjust:exact }
  tr, aside { break-inside:avoid }
}
"""


def _tabela(titulo, coluna, dados):
    linhas = "".join(
        f"<tr><td>{html.escape(nome)}</td><td>{quantidade}</td><td>{moeda(total)}</td></tr>" for nome, quantidade, total in dados
    )
    return f"""<section>
<h2>{titulo}</h2>
<table>
  <thead><tr><th>{coluna}</th><th>Itens</th><th>Faturamento</th></tr></thead>
  <tbody>{linhas}</tbody>
</table>
</section>"""


def _pendencias(erros: list[str]) -> str:
    if not erros:
        return ""
    titulo = "1 linha ficou fora dos totais" if len(erros) == 1 else f"{len(erros)} linhas ficaram fora dos totais"
    exemplos = "".join(f"<li>{html.escape(erro)}</li>" for erro in erros[:3])
    return f"<aside><strong>{titulo}</strong> · Veja a aba “Linhas ignoradas” no Excel.<ul>{exemplos}</ul></aside>"


def gerar_html(resumo: Resumo, erros: list[str], destino: Path) -> Path:
    meses = ("Jan", "Fev", "Mar", "Abr", "Mai", "Jun", "Jul", "Ago", "Set", "Out", "Nov", "Dez")
    maior_mes = max(total for _, total in resumo.por_mes)
    barras = []
    for mes, total in resumo.por_mes:
        ano, numero = mes.split("-")
        largura = total * 100 / maior_mes if maior_mes else 0
        barras.append(
            f'<div class="mes"><span>{meses[int(numero) - 1]}/{ano}</span>'
            f'<span class="trilho"><i style="width:{largura:.1f}%"></i></span><b>{moeda(total)}</b></div>'
        )

    produtos = "Produtos" if len(resumo.por_produto) <= 10 else "10 produtos de maior faturamento"
    pagina = f"""<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Relatório de vendas</title>
<style>{ESTILO}</style>
</head>
<body>
<main>
<header>
  <div class="titulo"><h1>Relatório de vendas</h1><span>{resumo.periodo[0]} a {resumo.periodo[1]}</span></div>
  <dl>
    <div><dt>Faturamento</dt><dd>{moeda(resumo.faturamento)}</dd></div>
    <div><dt>Pedidos</dt><dd>{resumo.pedidos}</dd></div>
    <div><dt>Itens vendidos</dt><dd>{resumo.itens}</dd></div>
    <div><dt>Ticket médio</dt><dd>{moeda(resumo.ticket_medio)}</dd></div>
  </dl>
</header>
<article>
  <section><h2>Faturamento por mês</h2>{"".join(barras)}</section>
  <div class="tabelas">
    {_tabela(produtos, "Produto", resumo.por_produto[:10])}
    {_tabela("Vendedores", "Vendedor", resumo.por_vendedor)}
  </div>
  {_pendencias(erros)}
</article>
<footer><span>Automação de Gustavo Bortolotti</span><span>Gerado em {datetime.now():%d/%m/%Y às %H:%M}</span></footer>
</main>
</body>
</html>"""
    destino.parent.mkdir(parents=True, exist_ok=True)
    destino.write_text(pagina, encoding="utf-8")
    return destino
