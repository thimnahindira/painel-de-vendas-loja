"""Lê a planilha bagunçada, arruma os dados e monta o painel de vendas.

Uso: python montar_painel.py
Entrada: dados/vendas_baguncadas.xlsx
Saída:   dados/vendas_limpas.csv, dados/para_revisar.csv e docs/index.html
"""
import csv
import json
import re
import unicodedata
from datetime import date, datetime
from pathlib import Path

from openpyxl import load_workbook

PASTA = Path(__file__).parent
ANO = 2026

COLUNAS = {
    "pedido": ["no", "n", "pedido", "n pedido"],
    "data": ["data", "dia", "data venda"],
    "produto": ["produto", "item"],
    "quantidade": ["qtd", "quant", "qtde"],
    "valor": ["valor total", "r$", "valor", "total", "valor (r$)"],
    "pagamento": ["pagamento", "forma pgto", "pagto", "pgto"],
    "obs": ["obs", "observacao"],
}
PRODUTOS = {
    "Vela aromática": ("Decoração", ["vela arom"]),
    "Caneca artesanal": ("Cozinha", ["caneca", "caneca artezanal"]),
    "Vaso de cerâmica": ("Decoração", ["vaso ceramica"]),
    "Kit presente": ("Presentes", ["kit p/ presente"]),
    "Quadro decorativo": ("Decoração", ["quadro", "quadro decor"]),
    "Caderno ilustrado": ("Papelaria", ["caderno", "caderno ilust"]),
    "Planner 2027": ("Papelaria", ["planner", "planer 2027"]),
    "Jogo de pratos": ("Cozinha", ["jogo pratos"]),
    "Tábua de madeira": ("Cozinha", ["tabua madeira"]),
    "Cesta de café da manhã": ("Presentes", ["cesta cafe", "cesta cafe da manha"]),
    "Mesa lateral": ("Decoração", ["mesa lat"]),
}
PAGAMENTOS = {
    "Pix": [],
    "Cartão de crédito": ["cartao credito", "credito", "cred"],
    "Cartão de débito": ["cartao debito", "debito"],
    "Dinheiro": ["din"],
}


def simplificar(texto):
    """'  VELA  Arom. ' -> 'vela arom': sem acento, maiúscula, ponto final ou espaço sobrando."""
    texto = str(texto if texto is not None else "").replace("º", "o")
    texto = unicodedata.normalize("NFD", texto).encode("ascii", "ignore").decode()
    return re.sub(r"\s+", " ", texto).strip().lower().rstrip(".")


def indice(opcoes):
    """Liga cada jeito de escrever ao nome certo."""
    return {simplificar(jeito): certo for certo, jeitos in opcoes.items() for jeito in [certo, *jeitos]}


NOME_COLUNA = indice(COLUNAS)
NOME_PRODUTO = indice({p: jeitos for p, (_, jeitos) in PRODUTOS.items()})
NOME_PAGAMENTO = indice(PAGAMENTOS)


def ler_data(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    partes = re.findall(r"\d+", str(v or ""))
    if len(partes) not in (2, 3):
        return None
    ano = int(partes[2]) if len(partes) == 3 else ANO
    try:
        return date(ano + 2000 if ano < 100 else ano, int(partes[1]), int(partes[0]))
    except ValueError:
        return None


def ler_valor(v):
    """Entende 1290, 'R$ 1.290,00', '1290,5' e '89.90'."""
    if isinstance(v, (int, float)):
        return round(float(v), 2)
    texto = re.sub(r"[^\d,.]", "", str(v or ""))
    if "," in texto or re.fullmatch(r"\d{1,3}(\.\d{3})+", texto):
        texto = texto.replace(".", "").replace(",", ".")
    try:
        return round(float(texto), 2)
    except ValueError:
        return None


def limpar(caminho):
    """Devolve (vendas, linhas para revisar, resumo do que foi arrumado)."""
    vendas, revisar, vistos = [], [], set()
    resumo = {"linhas": 0, "duplicadas": 0, "canceladas": 0, "totais": 0, "abas": 0}

    for aba in load_workbook(caminho, data_only=True):
        resumo["abas"] += 1
        titulos = None
        for linha in aba.iter_rows(values_only=True):
            if all(c is None for c in linha):
                continue
            if titulos is None:
                nomes = [NOME_COLUNA.get(simplificar(c)) for c in linha]
                if {"pedido", "data", "produto", "valor"} <= set(nomes):
                    titulos = nomes
                continue
            r = {nome: valor for nome, valor in zip(titulos, linha) if nome}
            if simplificar(r["produto"]).startswith("total"):
                resumo["totais"] += 1
                continue
            resumo["linhas"] += 1
            if r["pedido"] is not None and r["pedido"] in vistos:
                resumo["duplicadas"] += 1
                continue
            vistos.add(r["pedido"])
            if "cancel" in simplificar(r.get("obs")):
                resumo["canceladas"] += 1
                continue

            produto = NOME_PRODUTO.get(simplificar(r["produto"]))
            pagamento = NOME_PAGAMENTO.get(simplificar(r["pagamento"]))
            dia, valor = ler_data(r["data"]), ler_valor(r["valor"])
            faltando = [n for n, v in [("pedido", r["pedido"]), ("data", dia), ("produto", produto),
                                       ("valor", valor), ("pagamento", pagamento)] if v is None]
            if faltando:  # na dúvida não inventa: separa para uma pessoa conferir
                revisar.append({"aba": aba.title, "pedido": r["pedido"],
                                "data": dia.strftime("%d/%m/%Y") if dia else r["data"],
                                "produto": r["produto"], "motivo": "conferir " + ", ".join(faltando)})
                continue
            vendas.append({"pedido": r["pedido"], "data": dia.isoformat(), "produto": produto,
                           "categoria": PRODUTOS[produto][0], "quantidade": int(r["quantidade"] or 1),
                           "valor": valor, "pagamento": pagamento})
        if titulos is None:
            raise SystemExit(f"Não encontrei os títulos das colunas na aba '{aba.title}'.")

    resumo["revisar"] = len(revisar)
    resumo["vendas"] = len(vendas)
    return vendas, revisar, resumo


def amostra(caminho):
    """Um pedaço de três abas, do jeitinho que estão, para mostrar o 'antes'."""
    livro, abas = load_workbook(caminho, data_only=True), []
    for nome in livro.sheetnames[1:4]:
        linhas = [["" if c is None else c.strftime("%d/%m/%Y") if hasattr(c, "strftime") else str(c) for c in linha]
                  for linha in livro[nome].iter_rows(max_row=13, max_col=7, values_only=True)]
        abas.append({"nome": nome, "linhas": linhas})
    return abas


def salvar_csv(caminho, linhas, colunas):
    with open(caminho, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, colunas, delimiter=";")
        w.writeheader()
        w.writerows(linhas)


def main():
    entrada = PASTA / "dados" / "vendas_baguncadas.xlsx"
    vendas, revisar, resumo = limpar(entrada)
    salvar_csv(PASTA / "dados" / "vendas_limpas.csv", vendas, list(vendas[0]))
    salvar_csv(PASTA / "dados" / "para_revisar.csv", revisar, ["aba", "pedido", "data", "produto", "motivo"])

    dados = json.dumps({"vendas": vendas, "resumo": resumo, "antes": amostra(entrada)}, ensure_ascii=False)
    modelo = (PASTA / "modelo_painel.html").read_text(encoding="utf-8")
    pagina = modelo.replace("/*DADOS*/null", dados.replace("</", "<\\/"))
    (PASTA / "docs" / "index.html").write_text(pagina, encoding="utf-8")

    print(f"{resumo['linhas']} linhas lidas em {resumo['abas']} abas")
    print(f"{resumo['duplicadas']} repetidas e {resumo['canceladas']} canceladas ficaram de fora")
    print(f"{resumo['revisar']} linhas incompletas separadas em dados/para_revisar.csv")
    print(f"{resumo['vendas']} vendas no painel: abra docs/index.html")


if __name__ == "__main__":
    main()
