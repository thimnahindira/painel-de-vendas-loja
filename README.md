# Painel de vendas de uma loja

Da planilha bagunçada ao painel pronto, que abre no celular ou no computador.

> **Projeto de demonstração.** O Empório Girassol não existe. A loja, os produtos e todas as vendas foram inventados para este exemplo, que não é trabalho feito para cliente.

![Antes, a planilha bagunçada. Depois, o painel pronto](docs/img/capa.png)

**[Abrir o painel](https://thimnahindira.github.io/painel-de-vendas-loja/)** · **[Baixar a planilha original](dados/vendas_baguncadas.xlsx)**

## Antes

Seis meses de vendas em seis abas, cada uma preenchida de um jeito: "Vela aromática", "VELA AROM." e "vela aromatica" como se fossem produtos diferentes, valores como `R$ 49,90` e `49.9`, vendas lançadas duas vezes, canceladas misturadas e totais no meio da lista.

![Parte da planilha original](docs/img/antes.png)

## Depois

Um painel com filtro por mês e por categoria, que responde às perguntas do dia a dia:

- Quanto a loja faturou, e se foi mais ou menos que no mês passado
- Quais produtos trazem mais dinheiro
- Quais dias da semana são mais fortes
- Como as pessoas preferem pagar

![O painel pronto](docs/img/painel.png)

## O que foi arrumado

| Na planilha | Quantidade |
|---|---|
| Linhas de venda lidas | 766 |
| Vendas lançadas duas vezes, retiradas | 18 |
| Vendas canceladas, retiradas | 11 |
| Vendas sem valor, separadas para conferir | 10 |
| **Vendas certas no painel** | **727** |

Quando falta uma informação, o programa não inventa: separa a linha em `dados/para_revisar.csv` para uma pessoa conferir.

## Para quem quer rodar

Precisa de Python 3.10 ou mais novo.

```bash
pip install -r requirements.txt
python montar_painel.py              # limpa a planilha e atualiza o painel
python -m unittest discover testes   # confere se a limpeza está certa
```

| Arquivo | Para que serve |
|---|---|
| `dados/vendas_baguncadas.xlsx` | A planilha original |
| `montar_painel.py` | Limpa os dados e monta o painel |
| `dados/vendas_limpas.csv` | As vendas já organizadas |
| `docs/index.html` | O painel pronto |
| `gerar_dados_ficticios.py` | Cria os dados inventados |

Feito por [Thimná Hindira](https://github.com/thimnahindira) com Python, openpyxl e JavaScript.
