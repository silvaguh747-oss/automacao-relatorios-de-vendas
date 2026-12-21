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

AZUL = "1F4E79"
FORMATO_MOEDA = '"R$" #,##0.00'


def _cabecalho(aba, titulos: list[str]) -> None:
    aba.append(titulos)
    for celula in aba[aba.max_row]:
        celula.font = Font(bold=True, color="FFFFFF")
        celula.fill = PatternFill("solid", fgColor=AZUL)
        celula.alignment = Alignment(horizontal="center")


def _larguras(aba) -> None:
    for coluna in aba.columns:
        maior = max(len(str(c.value or "")) for c in coluna)
        aba.column_dimensions[get_column_letter(coluna[0].column)].width = max(12, maior + 4)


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


def gerar_html(resumo: Resumo, erros: list[str], destino: Path) -> Path:
    def tabela(titulo, colunas, linhas):
        cab = "".join(f"<th>{html.escape(c)}</th>" for c in colunas)
        corpo = "".join("<tr>" + "".join(f"<td>{html.escape(str(c))}</td>" for c in linha) + "</tr>" for linha in linhas)
        return f"<section><h2>{titulo}</h2><table><thead><tr>{cab}</tr></thead><tbody>{corpo}</tbody></table></section>"

    maior_mes = max(t for _, t in resumo.por_mes)
    barras = "".join(
        f'<div class="bar"><span>{m}</span><i style="width:{float(t / maior_mes) * 100:.1f}%"></i><b>{moeda(t)}</b></div>'
        for m, t in resumo.por_mes
    )
    cards = "".join(
        f'<div class="card"><small>{n}</small><strong>{v}</strong></div>'
        for n, v in (
            ("Faturamento", moeda(resumo.faturamento)),
            ("Pedidos", resumo.pedidos),
            ("Itens vendidos", resumo.itens),
            ("Ticket médio", moeda(resumo.ticket_medio)),
        )
    )
    aviso = (
        f'<p class="aviso">{len(erros)} linha(s) com problema foram ignoradas. Veja a aba "Linhas ignoradas" no Excel.</p>' if erros else ""
    )

    pagina = f"""<!DOCTYPE html>
<html lang="pt-BR"><head><meta charset="utf-8"><title>Relatório de vendas</title>
<style>
body{{font-family:Inter,Segoe UI,Arial,sans-serif;background:#f4f6f9;color:#1b2430;margin:0;padding:32px}}
main{{max-width:900px;margin:auto}} h1{{margin:0;color:#{AZUL}}} .sub{{color:#5b6675;margin:4px 0 24px}}
.cards{{display:grid;grid-template-columns:repeat(4,1fr);gap:12px;margin-bottom:24px}}
.card{{background:#fff;border-radius:12px;padding:16px;box-shadow:0 1px 3px #0001}} .card small{{color:#5b6675}} .card strong{{display:block;font-size:22px;margin-top:6px}}
section{{background:#fff;border-radius:12px;padding:16px 20px;margin-bottom:16px;box-shadow:0 1px 3px #0001}} h2{{font-size:16px;margin:0 0 12px}}
table{{width:100%;border-collapse:collapse;font-size:14px}} th{{text-align:left;background:#{AZUL};color:#fff;padding:8px}} td{{padding:7px 8px;border-bottom:1px solid #e6e9ee}}
.bar{{display:grid;grid-template-columns:80px 1fr 130px;align-items:center;gap:10px;font-size:14px;margin:6px 0}} .bar i{{display:block;height:14px;border-radius:7px;background:linear-gradient(90deg,#22d3ee,#3b82f6)}} .bar b{{text-align:right;font-weight:600}}
.aviso{{background:#fff7e0;border:1px solid #f0d58a;border-radius:8px;padding:10px 14px;font-size:14px}}
</style></head><body><main>
<h1>Relatório de vendas</h1><p class="sub">Período: {resumo.periodo[0]} a {resumo.periodo[1]} · gerado automaticamente em {datetime.now():%d/%m/%Y %H:%M}</p>
<div class="cards">{cards}</div>{aviso}
<section><h2>Faturamento por mês</h2>{barras}</section>
{tabela("Top produtos", ["Produto", "Qtd.", "Faturamento"], [(p, q, moeda(t)) for p, q, t in resumo.por_produto[:10]])}
{tabela("Vendedores", ["Vendedor", "Qtd.", "Faturamento"], [(p, q, moeda(t)) for p, q, t in resumo.por_vendedor])}
</main></body></html>"""
    destino.parent.mkdir(parents=True, exist_ok=True)
    destino.write_text(pagina, encoding="utf-8")
    return destino
