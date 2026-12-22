"""Cria a planilha bagunçada do exemplo. Todos os dados são inventados.

A bagunça imita o que acontece numa loja de verdade: cada mês numa aba com
colunas diferentes, datas e valores escritos de vários jeitos, produtos com
nomes repetidos de formas diferentes, linhas duplicadas e totais no meio.
"""
import csv
import random
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook

PASTA = Path(__file__).parent
MESES = {6: "Junho", 7: "julho 26", 8: "AGOSTO", 9: "set", 10: "Outubro (novo)", 11: "nov 2026"}

# produto: (categoria, preço, peso nas vendas, jeitos errados de escrever)
PRODUTOS = {
    "Vela aromática": ("Decoração", 49.90, 16, ["vela aromatica", "VELA AROM.", "Vela  aromática "]),
    "Caneca artesanal": ("Cozinha", 59.00, 15, ["caneca", "CANECA ARTESANAL", "caneca artezanal"]),
    "Vaso de cerâmica": ("Decoração", 119.00, 9, ["vaso ceramica", "Vaso de ceramica", "VASO CERÂMICA"]),
    "Kit presente": ("Presentes", 159.00, 9, ["kit presente ", "KIT PRESENTE", "kit p/ presente"]),
    "Quadro decorativo": ("Decoração", 189.00, 6, ["quadro", "Quadro decor.", "QUADRO DECORATIVO"]),
    "Caderno ilustrado": ("Papelaria", 42.00, 11, ["caderno", "Caderno Ilustrado", "caderno ilust."]),
    "Planner 2027": ("Papelaria", 89.00, 5, ["planner", "PLANNER 2027", "Planer 2027"]),
    "Jogo de pratos": ("Cozinha", 279.00, 3, ["jogo pratos", "Jogo de Pratos", "JOGO DE PRATOS"]),
    "Tábua de madeira": ("Cozinha", 98.00, 7, ["tabua madeira", "Tabua de madeira", "TÁBUA MADEIRA"]),
    "Cesta de café da manhã": ("Presentes", 229.00, 4, ["cesta cafe", "Cesta café da manhã", "CESTA CAFE DA MANHA"]),
    "Mesa lateral": ("Decoração", 1290.00, 0.6, ["mesa lat.", "MESA LATERAL", "mesa lateral "]),
}
PAGAMENTOS = {
    "Pix": (45, ["pix", "PIX", "Pix "]),
    "Cartão de crédito": (33, ["cartao credito", "Crédito", "CARTÃO CRÉDITO", "cred"]),
    "Cartão de débito": (14, ["débito", "debito", "CARTAO DEBITO"]),
    "Dinheiro": (8, ["dinheiro", "DINHEIRO", "din."]),
}
# cada mês alguém montou a aba de um jeito: (coluna, título usado)
ABAS = {
    6: [("n", "Nº"), ("data", "Data"), ("produto", "Produto"), ("qtd", "Qtd"), ("valor", "Valor total"), ("pag", "Pagamento"), ("obs", "Obs")],
    7: [("data", "DATA"), ("n", "pedido"), ("produto", "item"), ("qtd", "quant."), ("valor", "R$"), ("pag", "forma pgto"), ("obs", "observação")],
    8: [("n", "PEDIDO"), ("data", "DIA"), ("produto", "PRODUTO"), ("valor", "VALOR"), ("qtd", "QTD"), ("pag", "PAGTO"), ("obs", "OBS")],
    9: [("data", "dia"), ("produto", "produto "), ("qtd", "qtde"), ("valor", "total"), ("pag", "pagamento"), ("n", "n pedido"), ("obs", "obs")],
    10: [("n", "Nº"), ("data", "Data venda"), ("produto", "Produto"), ("qtd", "Qtd"), ("valor", "Valor (R$)"), ("pag", "Pagamento"), ("obs", "Obs")],
    11: [("n", "nº"), ("data", "data"), ("produto", "Produto"), ("qtd", "Qtd."), ("valor", "Valor"), ("pag", "Pgto"), ("obs", "Obs.")],
}


def escreve_data(d):
    return random.choices(
        [d, d.strftime("%d/%m/%Y"), d.strftime("%d/%m"), d.strftime("%d-%m-%y")], [50, 25, 15, 10])[0]


def escreve_valor(v):
    br = f"{v:,.2f}".replace(",", "_").replace(".", ",").replace("_", ".")
    return random.choices([v, "R$ " + br, br, f"R${br} "], [50, 25, 15, 10])[0]


def baguncar(certo, variacoes, chance=0.45):
    return random.choice(variacoes) if random.random() < chance else certo


def main():
    random.seed(2026)
    livro = Workbook()
    livro.remove(livro.active)
    gabarito, pedido = [], 1000

    for mes, nome_aba in MESES.items():
        aba = livro.create_sheet(nome_aba)
        colunas = ABAS[mes]
        if mes in (7, 10):
            aba.append(["VENDAS DO MÊS - atualizar todo dia!!"])
            aba.append([])
        aba.append([titulo for _, titulo in colunas])

        dia, linhas, soma = date(2026, mes, 1), [], 0
        while dia.month == mes:
            if dia.weekday() != 6:  # fecha aos domingos
                ritmo = {0: 2.6, 1: 3, 2: 3.4, 3: 4, 4: 5.4, 5: 7.6}[dia.weekday()]
                ritmo *= {6: 1.0, 7: 0.94, 8: 1.06, 9: 1.02, 10: 1.16, 11: 1.38}[mes]
                for _ in range(max(1, round(random.gauss(ritmo, 1.1)))):
                    pedido += 1
                    pesos = [p[2] * (3 if nome == "Planner 2027" and mes >= 10 else 1) for nome, p in PRODUTOS.items()]
                    produto = random.choices(list(PRODUTOS), pesos)[0]
                    categoria, preco, _, erros = PRODUTOS[produto]
                    qtd = 1 if preco > 200 else random.choices([1, 2, 3, 4], [66, 23, 7, 4])[0]
                    pag = random.choices(list(PAGAMENTOS), [p[0] for p in PAGAMENTOS.values()])[0]
                    total = round(preco * qtd, 2)
                    sorte = random.random()
                    linha = {"n": pedido, "data": escreve_data(dia), "produto": baguncar(produto, erros),
                             "qtd": qtd, "valor": escreve_valor(total),
                             "pag": baguncar(pag, PAGAMENTOS[pag][1]), "obs": None}
                    if sorte < 0.02:
                        linha["obs"] = random.choice(["CANCELADO", "cancelada pela cliente", "Cancelou"])
                    elif sorte < 0.03:
                        linha["valor"] = None  # alguém esqueceu de preencher
                    else:
                        soma += total
                        gabarito.append([pedido, dia.isoformat(), produto, categoria, qtd, f"{total:.2f}", pag])
                    linhas.append(linha)
                    if random.random() < 0.03:
                        linhas.append(dict(linha))  # lançada duas vezes
                if dia.weekday() == 5 and random.random() < 0.5:
                    linhas.append(None)
            dia += timedelta(days=1)

        for i, linha in enumerate(linhas):
            aba.append([linha[c] if linha else None for c, _ in colunas])
            if i == len(linhas) // 2:
                aba.append(["TOTAL PARCIAL" if c == "produto" else round(soma / 2, 2) if c == "valor" else None
                            for c, _ in colunas])
        aba.append(["TOTAL" if c == "produto" else round(soma, 2) if c == "valor" else None for c, _ in colunas])
        for linha in aba.iter_rows():
            for celula in linha:
                if hasattr(celula.value, "year"):
                    celula.number_format = "dd/mm/yyyy"
        for letra in "ABCDEFG":
            aba.column_dimensions[letra].width = 20

    (PASTA / "dados").mkdir(exist_ok=True)
    livro.save(PASTA / "dados" / "vendas_baguncadas.xlsx")
    with open(PASTA / "testes" / "gabarito.csv", "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["pedido", "data", "produto", "categoria", "quantidade", "valor", "pagamento"])
        w.writerows(gabarito)
    print(f"Planilha bagunçada criada com {len(livro.sheetnames)} abas.")


if __name__ == "__main__":
    main()
