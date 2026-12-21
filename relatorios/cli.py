"""Linha de comando: python -m relatorios PASTA_DAS_PLANILHAS [opções]."""

from __future__ import annotations

import argparse
import logging
import sys
from datetime import date
from pathlib import Path

from . import email
from .analise import moeda, resumir
from .leitura import ler_pasta
from .saida import gerar_excel, gerar_html

log = logging.getLogger("relatorios")


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        prog="relatorios",
        description="Lê planilhas de vendas (.csv/.xlsx), consolida e gera relatório em Excel e HTML.",
    )
    parser.add_argument("entrada", type=Path, help="pasta com as planilhas de vendas")
    parser.add_argument("-s", "--saida", type=Path, default=Path("saida"), help="pasta onde os relatórios serão salvos (padrão: saida)")
    parser.add_argument("--email", nargs="+", metavar="DESTINATARIO", help="envia o relatório por e-mail (configure SMTP_* no ambiente)")
    parser.add_argument("-v", "--verbose", action="store_true", help="mostra mais detalhes no log")
    args = parser.parse_args(argv)

    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.INFO,
        format="%(asctime)s %(levelname)-7s %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    try:
        dados = ler_pasta(args.entrada)
        resumo = resumir(dados.vendas)
    except (FileNotFoundError, NotADirectoryError, ValueError) as erro:
        log.error("%s", erro)
        return 1

    nome = f"relatorio-vendas-{date.today():%Y-%m-%d}"
    excel = gerar_excel(resumo, dados.erros, args.saida / f"{nome}.xlsx")
    pagina = gerar_html(resumo, dados.erros, args.saida / f"{nome}.html")

    log.info("Vendas válidas: %d | linhas ignoradas: %d", resumo.pedidos, len(dados.erros))
    log.info("Faturamento: %s | ticket médio: %s", moeda(resumo.faturamento), moeda(resumo.ticket_medio))
    log.info("Relatórios: %s e %s", excel, pagina)

    if args.email:
        try:
            email.enviar(resumo, [excel, pagina], args.email)
            log.info("E-mail enviado para %s", ", ".join(args.email))
        except email.ConfiguracaoAusente as erro:
            log.error("E-mail não enviado: %s", erro)
            return 2
    return 0


if __name__ == "__main__":
    sys.exit(main())
