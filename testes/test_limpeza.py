"""Confere se a limpeza chega exatamente às vendas certas. Uso: python -m unittest discover testes"""
import csv
import sys
import unittest
from pathlib import Path

RAIZ = Path(__file__).parent.parent
sys.path.insert(0, str(RAIZ))
from montar_painel import ler_data, ler_valor, limpar  # noqa: E402


class TestLimpeza(unittest.TestCase):
    def test_bate_com_o_gabarito(self):
        vendas, _, _ = limpar(RAIZ / "dados" / "vendas_baguncadas.xlsx")
        with open(RAIZ / "testes" / "gabarito.csv", encoding="utf-8") as f:
            certo = [(int(r["pedido"]), r["data"], r["produto"], r["categoria"], int(r["quantidade"]),
                      float(r["valor"]), r["pagamento"]) for r in csv.DictReader(f)]
        self.assertEqual([tuple(v.values()) for v in vendas], certo)

    def test_valores(self):
        for texto, numero in [("R$ 1.290,00", 1290), ("1.290", 1290), ("89.90", 89.9), ("59,5", 59.5), (None, None)]:
            self.assertEqual(ler_valor(texto), numero)

    def test_datas(self):
        for texto in ["03/07/2026", "03/07", "03-07-26"]:
            self.assertEqual(ler_data(texto).isoformat(), "2026-07-03")
        self.assertIsNone(ler_data("31/02"))


if __name__ == "__main__":
    unittest.main()
