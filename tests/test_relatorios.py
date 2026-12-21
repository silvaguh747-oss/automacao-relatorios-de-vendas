from decimal import Decimal

import pytest
from openpyxl import Workbook, load_workbook

from relatorios.analise import moeda, resumir
from relatorios.cli import main
from relatorios.email import montar_mensagem
from relatorios.leitura import converter_linha, ler_pasta

CAB = "data,vendedor,produto,quantidade,valor_unitario\n"


def linha(**extra):
    base = {"data": "2026-11-05", "vendedor": "ana", "produto": "Mouse", "quantidade": "2", "valor_unitario": "79.90"}
    base.update(extra)
    return base


def test_converte_linha_valida():
    v = converter_linha(linha())
    assert v.vendedor == "Ana"
    assert v.total == Decimal("159.80")


@pytest.mark.parametrize("valor,esperado", [("1.234,56", "1234.56"), ("R$ 10,00", "10.00"), ("99.9", "99.9")])
def test_aceita_formatos_de_valor(valor, esperado):
    assert converter_linha(linha(valor_unitario=valor)).valor_unitario == Decimal(esperado)


def test_aceita_data_brasileira():
    assert converter_linha(linha(data="05/11/2026")).data.isoformat() == "2026-11-05"


@pytest.mark.parametrize(
    "campo,valor", [("data", "2026-02-30"), ("quantidade", "0"), ("quantidade", "1.5"), ("valor_unitario", "-3"), ("produto", "")]
)
def test_rejeita_linhas_invalidas(campo, valor):
    with pytest.raises(ValueError):
        converter_linha(linha(**{campo: valor}))


def test_le_csv_com_ponto_e_virgula_e_registra_erros(tmp_path):
    (tmp_path / "a.csv").write_text(
        CAB.replace(",", ";") + "2026-11-01;ana;Mouse;1;79,90\n2026-11-02;bruno;Teclado;x;10\n", encoding="utf-8"
    )
    r = ler_pasta(tmp_path)
    assert len(r.vendas) == 1
    assert "linha 3" in r.erros[0]


def test_le_xlsx(tmp_path):
    wb = Workbook()
    wb.active.append(["Data", "Vendedor", "Produto", "Quantidade", "Valor_Unitario"])
    wb.active.append(["2026-11-01", "carla", "Webcam", 3, 199.9])
    wb.save(tmp_path / "v.xlsx")
    r = ler_pasta(tmp_path)
    assert r.vendas[0].quantidade == 3 and not r.erros


def test_pasta_sem_planilhas(tmp_path):
    with pytest.raises(FileNotFoundError):
        ler_pasta(tmp_path)


def test_resumo_e_rankings():
    vendas = [
        converter_linha(linha()),
        converter_linha(linha(produto="Notebook", valor_unitario="3000", quantidade="1", data="2026-10-01")),
    ]
    r = resumir(vendas)
    assert r.faturamento == Decimal("3159.80")
    assert r.por_produto[0][0] == "Notebook"
    assert [m for m, _ in r.por_mes] == ["2026-10", "2026-11"]
    assert r.ticket_medio == Decimal("1579.90")


def test_moeda_formato_brasileiro():
    assert moeda(Decimal("1234567.8")) == "R$ 1.234.567,80"


def test_mensagem_de_email_com_anexo(tmp_path):
    anexo = tmp_path / "r.html"
    anexo.write_text("<p>ok</p>", encoding="utf-8")
    msg = montar_mensagem(resumir([converter_linha(linha())]), [anexo], ["a@exemplo.com"], "robo@exemplo.com")
    assert "Relatório de vendas" in msg["Subject"]
    assert [p.get_filename() for p in msg.iter_attachments()] == ["r.html"]


def test_fluxo_completo(tmp_path):
    entrada = tmp_path / "entrada"
    entrada.mkdir()
    (entrada / "v.csv").write_text(CAB + "2026-11-01,ana,Mouse,2,79.90\n2026-11-31,ana,Mouse,2,79.90\n", encoding="utf-8")
    assert main([str(entrada), "--saida", str(tmp_path / "saida")]) == 0
    excel = next((tmp_path / "saida").glob("*.xlsx"))
    wb = load_workbook(excel)
    assert {"Resumo", "Por mês", "Por produto", "Por vendedor", "Linhas ignoradas"} <= set(wb.sheetnames)
    pagina = next((tmp_path / "saida").glob("*.html")).read_text(encoding="utf-8")
    assert "R$ 159,80" in pagina
    assert "1 linha ficou fora dos totais" in pagina
    assert "v.csv, linha 3" in pagina


def test_email_sem_configuracao_retorna_erro(tmp_path, monkeypatch):
    for var in ("SMTP_HOST", "SMTP_USUARIO", "SMTP_SENHA"):
        monkeypatch.delenv(var, raising=False)
    (tmp_path / "v.csv").write_text(CAB + "2026-11-01,ana,Mouse,2,79.90\n", encoding="utf-8")
    assert main([str(tmp_path), "--saida", str(tmp_path / "s"), "--email", "a@exemplo.com"]) == 2
