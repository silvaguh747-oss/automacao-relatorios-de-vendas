# Relatórios de vendas em Python

[![Testes](https://github.com/silvaguh747-oss/automacao-relatorios-de-vendas/actions/workflows/testes.yml/badge.svg)](https://github.com/silvaguh747-oss/automacao-relatorios-de-vendas/actions/workflows/testes.yml)

Coloquei uma venda no dia **31 de novembro** de propósito. Também deixei uma venda de teclado sem quantidade. Quando junto as três planilhas, quero saber quanto deu o total e quais linhas preciso corrigir pra fechar a conta.

O script lê CSV e Excel e gera dois arquivos. No HTML dá pra conferir o resultado pelo celular. No Excel ficam os gráficos, os totais por mês, produto e vendedor e, quando tem erro, a aba **Linhas ignoradas**.

![Relatório com as vendas de setembro a novembro e as duas linhas que precisam de correção](docs/relatorio-html.png)

## Rodando o exemplo

Com Python 3.10 ou mais recente, abra o terminal na pasta deste projeto. Para usar um ambiente virtual, rode `python -m venv .venv` e ative com `.\.venv\Scripts\Activate.ps1` no PowerShell ou `source .venv/bin/activate` no Linux e no macOS.

```bash
python -m pip install -e .
python exemplos/gerar_dados.py
python -m relatorios exemplos/vendas --saida saida
```

O primeiro script cria dois CSV e um Excel com vendas fictícias de equipamentos de informática. O segundo grava os relatórios na pasta `saida`. Rodar de novo no mesmo dia substitui os relatórios desse dia.

Pra conferir se deu certo, abra o HTML. São **120 pedidos**, **347 itens** e **R$ 343.679,10** de faturamento. As linhas 42 e 43 de `vendas-2026-11.xlsx` ficaram de fora. Se você trocar a data para 30 de novembro e preencher a quantidade do teclado com 1, rode só o último comando. O total passa pra **R$ 343.908,90** em 122 pedidos.

## Como cheguei nesses números

- Cada linha válida conta como um pedido. Os arquivos não têm um código de pedido, então se a mesma venda aparecer duas vezes, o script vai somar as duas.
- Multiplico a quantidade pelo preço unitário, somo as vendas e divido pelo número de pedidos pra calcular o ticket médio. Usei `Decimal` pra fazer as contas em reais.
- Ordenei os produtos pelo faturamento. Dá pra ver a diferença no exemplo. Monitor e teclado empataram em quantidade, com 72 de cada, mas os 62 notebooks renderam mais que os dois juntos.

## Usando outras planilhas

Aponte o comando para a pasta dos arquivos e mantenha a saída em outra pasta.

```bash
python -m relatorios "C:\dados\vendas" --saida "C:\dados\relatorios"
```

O script lê os arquivos `.csv` em UTF-8 com vírgula ou ponto e vírgula e a aba ativa de cada `.xlsx`. A primeira linha precisa ter estes cinco campos, em qualquer ordem.

| data | vendedor | produto | quantidade | valor_unitario |
|---|---|---|---:|---:|
| 05/11/2026 | Ana | Mouse | 2 | 79,90 |

Também aceita datas como `2026-11-05` e valores como `1.234,56`, `R$ 10,00` e `99.90`. A quantidade precisa ser inteira e maior que zero. Se nenhuma venda for válida, o programa avisa no terminal e encerra sem gerar o relatório.

## Envio e agendamento

Para enviar o Excel e o HTML juntos, configure `SMTP_HOST`, `SMTP_USUARIO` e `SMTP_SENHA` nas variáveis de ambiente. A porta padrão é 587. Dá pra trocar com `SMTP_PORT` e definir o remetente com `EMAIL_REMETENTE`.

```bash
python -m relatorios exemplos/vendas --saida saida --email gestor@example.com
```

No Agendador de Tarefas do Windows, escolha a frequência mensal, indique o caminho completo de `.venv\Scripts\python.exe` como programa e use `-m relatorios "C:\dados\vendas" --saida "C:\dados\relatorios"` nos argumentos.

No Linux, esta entrada no `cron` roda no primeiro dia de cada mês às 8h.

```cron
0 8 1 * * /caminho/do/projeto/.venv/bin/python -m relatorios /dados/vendas --saida /dados/relatorios
```

O agendamento define quando o script roda. Ele sempre soma todos os arquivos da pasta, inclusive os de meses anteriores.

## Código e testes

Separei a leitura das planilhas em [leitura.py](relatorios/leitura.py), as contas em [analise.py](relatorios/analise.py) e a montagem dos relatórios em [saida.py](relatorios/saida.py). Assim dá pra testar o cálculo do ticket médio sem precisar abrir uma planilha.

```bash
python -m pip install -e ".[dev]"
python -m pytest -q
ruff check .
ruff format --check .
```

O [fluxo do GitHub Actions](.github/workflows/testes.yml) roda no Linux e no Windows e gera os relatórios de exemplo.

Fiz este projeto para o meu portfólio, com auxílio de IA. As vendas de exemplo são inventadas.

Gustavo Bortolotti · [Portfólio](https://silvaguh747-oss.github.io)
