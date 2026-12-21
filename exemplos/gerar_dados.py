"""Gera planilhas de vendas fictícias para testar a automação.

Uso: python exemplos/gerar_dados.py [PASTA]   (padrão: exemplos/vendas)
"""

import csv
import random
import sys
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook

PRODUTOS = {"Notebook": 3899.90, "Monitor 24": 899.00, "Teclado": 149.90, "Mouse": 79.90, "Headset": 249.00, "Webcam": 199.90}
VENDEDORES = ["Ana", "Bruno", "Carla", "Diego"]


def linhas(mes: int, n: int, rnd: random.Random):
    for _ in range(n):
        produto = rnd.choice(list(PRODUTOS))
        dia = date(2026, mes, 1) + timedelta(days=rnd.randrange(28))
        yield [dia.isoformat(), rnd.choice(VENDEDORES), produto, rnd.randint(1, 5), f"{PRODUTOS[produto]:.2f}"]


def main(pasta: Path) -> None:
    rnd = random.Random(42)
    pasta.mkdir(parents=True, exist_ok=True)
    cabecalho = ["data", "vendedor", "produto", "quantidade", "valor_unitario"]

    for mes in (9, 10):  # dois meses em CSV
        with open(pasta / f"vendas-2026-{mes:02d}.csv", "w", newline="", encoding="utf-8") as f:
            w = csv.writer(f)
            w.writerow(cabecalho)
            w.writerows(linhas(mes, 40, rnd))

    wb = Workbook()  # um mês em Excel, com duas linhas propositalmente erradas
    ws = wb.active
    ws.append(cabecalho)
    for linha in linhas(11, 40, rnd):
        ws.append(linha)
    ws.append(["2026-11-31", "Ana", "Mouse", 1, "79.90"])
    ws.append(["2026-11-10", "Bruno", "Teclado", "", "149.90"])
    wb.save(pasta / "vendas-2026-11.xlsx")
    print(f"Planilhas de exemplo criadas em {pasta}")


if __name__ == "__main__":
    main(Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).parent / "vendas")
