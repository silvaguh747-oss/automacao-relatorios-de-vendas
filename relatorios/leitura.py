"""Leitura e validação das planilhas de vendas (CSV ou XLSX)."""

from __future__ import annotations

import csv
import logging
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

from openpyxl import load_workbook

log = logging.getLogger(__name__)

COLUNAS = ("data", "vendedor", "produto", "quantidade", "valor_unitario")


@dataclass(frozen=True)
class Venda:
    data: date
    vendedor: str
    produto: str
    quantidade: int
    valor_unitario: Decimal

    @property
    def total(self) -> Decimal:
        return self.valor_unitario * self.quantidade


@dataclass
class Resultado:
    vendas: list[Venda] = field(default_factory=list)
    erros: list[str] = field(default_factory=list)


def _data(valor) -> date:
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    texto = str(valor).strip()
    for formato in ("%Y-%m-%d", "%d/%m/%Y"):
        try:
            return datetime.strptime(texto, formato).date()
        except ValueError:
            pass
    raise ValueError(f"data inválida: {texto!r}")


def _decimal(valor) -> Decimal:
    texto = str(valor).strip().replace("R$", "").replace(" ", "")
    if "," in texto:  # formato brasileiro: 1.234,56
        texto = texto.replace(".", "").replace(",", ".")
    try:
        numero = Decimal(texto)
    except InvalidOperation:
        raise ValueError(f"valor inválido: {valor!r}") from None
    if numero < 0:
        raise ValueError(f"valor negativo: {valor!r}")
    return numero


def _inteiro(valor) -> int:
    numero = _decimal(valor)
    if numero != numero.to_integral_value() or numero == 0:
        raise ValueError(f"quantidade inválida: {valor!r}")
    return int(numero)


def converter_linha(linha: dict) -> Venda:
    faltando = [c for c in COLUNAS if linha.get(c) in (None, "")]
    if faltando:
        raise ValueError(f"campos vazios: {', '.join(faltando)}")
    return Venda(
        data=_data(linha["data"]),
        vendedor=str(linha["vendedor"]).strip().title(),
        produto=str(linha["produto"]).strip(),
        quantidade=_inteiro(linha["quantidade"]),
        valor_unitario=_decimal(linha["valor_unitario"]),
    )


def _linhas_csv(caminho: Path):
    with open(caminho, newline="", encoding="utf-8-sig") as f:
        amostra = f.read(2048)
        f.seek(0)
        separador = ";" if amostra.count(";") > amostra.count(",") else ","
        leitor = csv.DictReader(f, delimiter=separador)
        for linha in leitor:
            yield leitor.line_num, {(k or "").strip().lower(): v for k, v in linha.items()}


def _linhas_xlsx(caminho: Path):
    planilha = load_workbook(caminho, read_only=True, data_only=True).active
    linhas = planilha.iter_rows(values_only=True)
    cabecalho = [str(c or "").strip().lower() for c in next(linhas, [])]
    for numero, valores in enumerate(linhas, start=2):
        if any(v not in (None, "") for v in valores):
            yield numero, dict(zip(cabecalho, valores, strict=False))


def ler_arquivo(caminho: Path, resultado: Resultado) -> None:
    leitor = _linhas_xlsx if caminho.suffix.lower() == ".xlsx" else _linhas_csv
    for numero, linha in leitor(caminho):
        try:
            resultado.vendas.append(converter_linha(linha))
        except ValueError as erro:
            mensagem = f"{caminho.name}, linha {numero}: {erro}"
            resultado.erros.append(mensagem)
            log.warning("Linha ignorada: %s", mensagem)


def ler_pasta(pasta: Path) -> Resultado:
    """Lê todos os .csv e .xlsx da pasta. Linhas com problema são ignoradas e registradas."""
    resultado = Resultado()
    arquivos = sorted(p for p in Path(pasta).iterdir() if p.suffix.lower() in (".csv", ".xlsx") and not p.name.startswith("~$"))
    if not arquivos:
        raise FileNotFoundError(f"nenhuma planilha .csv ou .xlsx em {pasta}")
    for arquivo in arquivos:
        log.info("Lendo %s", arquivo.name)
        ler_arquivo(arquivo, resultado)
    return resultado
