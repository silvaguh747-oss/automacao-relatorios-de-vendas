# Automação de relatórios de vendas

![testes](https://github.com/silvaguh747-oss/automacao-relatorios-de-vendas/actions/workflows/testes.yml/badge.svg)
![python](https://img.shields.io/badge/python-3.10%2B-3776AB)

Automação em Python que **lê planilhas de vendas (CSV e Excel), valida os dados, consolida tudo e gera um relatório pronto** em Excel (com gráficos) e em HTML. Opcionalmente, envia o relatório por e-mail. Pode rodar sozinha todo mês por agendamento.

![Relatório HTML gerado automaticamente](docs/relatorio-html.png)

## Problema

Em muitas empresas, alguém passa horas todo mês juntando planilhas de vendas, corrigindo linhas com erro, montando tabelas dinâmicas e mandando o resultado por e-mail. É um processo manual, repetitivo e sujeito a erro, ou seja, um bom candidato para automação.

## O que a automação faz

| Etapa | Detalhe |
|---|---|
| **Leitura** | Junta todos os `.csv` e `.xlsx` de uma pasta. Detecta separador `,` ou `;` e cabeçalhos em maiúsculas ou minúsculas |
| **Validação** | Aceita datas `2026-11-05` ou `05/11/2026` e valores `1.234,56`, `R$ 10,00` ou `99.90`. Linhas com data inválida, campo vazio ou quantidade errada são **ignoradas e registradas**, sem derrubar o processo |
| **Consolidação** | Faturamento, pedidos, itens, ticket médio, totais por mês, ranking de produtos e de vendedores |
| **Relatório Excel** | Abas `Resumo`, `Por mês`, `Por produto`, `Por vendedor` e `Linhas ignoradas`, com formatação de moeda e gráficos |
| **Relatório HTML** | Página com indicadores, gráfico e tabelas, pronta para abrir no navegador ou anexar |
| **E-mail (opcional)** | Envia os dois arquivos via SMTP. As credenciais ficam em variáveis de ambiente, nunca no código |
| **Log** | Cada etapa e cada linha ignorada aparecem no log com data e hora |

## Como executar

```bash
git clone https://github.com/silvaguh747-oss/automacao-relatorios-de-vendas
cd automacao-relatorios-de-vendas
python -m venv .venv && source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -e .

python exemplos/gerar_dados.py                       # cria planilhas fictícias de exemplo
python -m relatorios exemplos/vendas --saida saida   # gera o relatório
```

Saída:

```
2026-12-21 13:14:17 INFO    Lendo vendas-2026-09.csv
2026-12-21 13:14:17 INFO    Lendo vendas-2026-10.csv
2026-12-21 13:14:17 INFO    Lendo vendas-2026-11.xlsx
2026-12-21 13:14:17 WARNING Linha ignorada: vendas-2026-11.xlsx, linha 42: data inválida: '2026-11-31'
2026-12-21 13:14:17 WARNING Linha ignorada: vendas-2026-11.xlsx, linha 43: campos vazios: quantidade
2026-12-21 13:14:17 INFO    Vendas válidas: 120 | linhas ignoradas: 2
2026-12-21 13:14:17 INFO    Faturamento: R$ 343.679,10 | ticket médio: R$ 2.863,99
2026-12-21 13:14:17 INFO    Relatórios: saida/relatorio-vendas-2026-12-21.xlsx e saida/relatorio-vendas-2026-12-21.html
```

### Formato das planilhas

Colunas obrigatórias (a ordem não importa):

| data | vendedor | produto | quantidade | valor_unitario |
|---|---|---|---|---|
| 2026-11-05 | Ana | Mouse | 2 | 79,90 |

### Enviando por e-mail

```bash
export SMTP_HOST=smtp.gmail.com SMTP_USUARIO=seu@email.com SMTP_SENHA=senha_de_app
python -m relatorios exemplos/vendas --email gestor@empresa.com financeiro@empresa.com
```

No Gmail, use uma **senha de app**, não a senha normal da conta.

### Agendando

**Linux (cron)**, todo dia 1º às 8h:

```
0 8 1 * * cd /caminho/automacao-relatorios-de-vendas && .venv/bin/python -m relatorios /dados/vendas --email gestor@empresa.com
```

**Windows:** Agendador de Tarefas → Mensalmente → programa `C:\caminho\.venv\Scripts\python.exe`, argumentos `-m relatorios C:\dados\vendas`.

## Qualidade

- **18 testes automatizados** (`pytest`): conversão de formatos, linhas inválidas, leitura de CSV e Excel, cálculos, montagem do e-mail e o fluxo completo de ponta a ponta.
- **GitHub Actions**: a cada push roda lint (`ruff`), checagem de formatação e testes no **Linux e Windows**, com Python 3.10 e 3.13. Também gera o relatório de exemplo e o publica como artefato do workflow.
- Valores monetários com `Decimal`, sem erros de arredondamento de `float`.

```bash
pip install -e ".[dev]"
pytest -v
ruff check . && ruff format --check .
```

## Estrutura

```
relatorios/
  leitura.py   # leitura e validação de CSV/XLSX
  analise.py   # consolidação e indicadores
  saida.py     # relatório Excel (com gráficos) e HTML
  email.py     # envio por SMTP
  cli.py       # linha de comando
exemplos/gerar_dados.py   # gera dados fictícios
tests/                    # testes automatizados
.github/workflows/        # CI
```

## Sobre este projeto

Projeto de portfólio de **automação de processos com Python**, construído com ajuda de IA. Os dados de exemplo são fictícios.

## Próximas melhorias

- [ ] Comparar com o mês anterior (crescimento em %)
- [ ] Ler as planilhas direto de uma pasta do Google Drive ou OneDrive
- [ ] Gerar também um PDF
- [ ] Imagem Docker para rodar em servidor
