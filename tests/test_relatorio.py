"""Testes automáticos. Rode com:  python -m unittest discover -s tests -v"""

import io
import sys
import unittest
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

from openpyxl import Workbook, load_workbook

from relatorio import PlanilhaInvalida, analisar, gerar_excel, ler_vendas, para_data, para_numero

EXEMPLOS = Path(__file__).parent.parent / "exemplos"

CSV_SIMPLES = (
    "produto,quantidade,preco_unitario,data,pagamento\n"
    "Coxinha,3,6.00,2026-11-02,Pix\n"      # segunda
    "Coxinha,2,6.00,2026-11-03,cartão\n"   # terça
    "Suco,1,7.00,2026-11-09,Pix\n"         # segunda
).encode()


class TestLeitura(unittest.TestCase):
    def test_numeros_brasileiros(self):
        self.assertEqual(para_numero("39,90"), 39.9)
        self.assertEqual(para_numero("R$ 1.234,50"), 1234.5)
        self.assertEqual(para_numero(12), 12.0)
        self.assertIsNone(para_numero("dois"))
        self.assertIsNone(para_numero(""))

    def test_datas(self):
        self.assertEqual(para_data("25/11/2026"), date(2026, 11, 25))
        self.assertEqual(para_data("2026-11-25"), date(2026, 11, 25))
        self.assertIsNone(para_data("ontem"))

    def test_csv_simples(self):
        vendas, avisos = ler_vendas(CSV_SIMPLES, "x.csv")
        self.assertEqual(len(vendas), 3)
        self.assertEqual(avisos, [])
        self.assertEqual(vendas[1].pagamento, "Cartão")

    def test_colunas_com_nomes_diferentes_e_ponto_e_virgula(self):
        csv = "Item;Qtd;Valor unitário (R$)\nBoné;2;29,90\n".encode()
        vendas, _ = ler_vendas(csv, "x.csv")
        self.assertAlmostEqual(vendas[0].total, 59.8)

    def test_linhas_ruins_sao_ignoradas_e_avisadas(self):
        csv = "produto,quantidade,preco\nA,1,2\n,,\nB,dois,3\nC,-1,3\nD,1,5\n".encode()
        vendas, avisos = ler_vendas(csv, "x.csv")
        self.assertEqual([v.produto for v in vendas], ["A", "D"])
        self.assertIn("2 linha(s) ignorada(s)", avisos[0])

    def test_coluna_obrigatoria_faltando(self):
        with self.assertRaises(PlanilhaInvalida) as erro:
            ler_vendas(b"a,b\n1,2\n", "x.csv")
        self.assertIn("produto", str(erro.exception))

    def test_planilha_vazia(self):
        with self.assertRaises(PlanilhaInvalida):
            ler_vendas(b"produto,quantidade,preco\n", "x.csv")

    def test_excel_xlsx(self):
        wb = Workbook()
        wb.active.append(["Produto", "Qtd", "Preço", "Data"])
        wb.active.append(["Pão", 10, 0.8, date(2026, 11, 2)])
        arquivo = io.BytesIO()
        wb.save(arquivo)
        vendas, _ = ler_vendas(arquivo.getvalue(), "vendas.xlsx")
        self.assertEqual(vendas[0].produto, "Pão")
        self.assertEqual(vendas[0].data, date(2026, 11, 2))


class TestAnalise(unittest.TestCase):
    def setUp(self):
        self.analise = analisar(ler_vendas(CSV_SIMPLES, "x.csv")[0])

    def test_totais(self):
        r = self.analise["resumo"]
        self.assertAlmostEqual(r["faturamento"], 37.0)   # 3*6 + 2*6 + 1*7
        self.assertEqual(r["unidades"], 6)
        self.assertEqual(r["vendas"], 3)
        self.assertEqual((r["inicio"], r["fim"]), ("2026-11-02", "2026-11-09"))

    def test_ranking_ordenado_por_faturamento(self):
        self.assertEqual([p["produto"] for p in self.analise["produtos"]], ["Coxinha", "Suco"])
        self.assertAlmostEqual(sum(p["participacao"] for p in self.analise["produtos"]), 1.0)

    def test_media_por_dia_da_semana(self):
        segunda = self.analise["dias_semana"][0]
        self.assertEqual(segunda["vendas"], 2)
        self.assertAlmostEqual(segunda["media_por_dia"], (18 + 7) / 2)   # duas segundas diferentes

    def test_pagamentos(self):
        self.assertEqual(self.analise["pagamentos"][0]["forma"], "Pix")

    def test_sem_data_nem_pagamento(self):
        analise = analisar(ler_vendas(b"produto,quantidade,preco\nA,1,2\n", "x.csv")[0])
        self.assertEqual(analise["dias_semana"], [])
        self.assertEqual(analise["pagamentos"], [])
        self.assertTrue(analise["insights"])


class TestExemplosEExcel(unittest.TestCase):
    def test_exemplos_do_projeto(self):
        for nome, esperado in [("vendas_padaria.csv", 45), ("vendas_loja_roupas.csv", 60)]:
            vendas, _ = ler_vendas((EXEMPLOS / nome).read_bytes(), nome)
            self.assertEqual(len(vendas), esperado, nome)

    def test_excel_gerado_abre_e_tem_as_abas(self):
        vendas, _ = ler_vendas((EXEMPLOS / "vendas_padaria.csv").read_bytes(), "p.csv")
        wb = load_workbook(io.BytesIO(gerar_excel(analisar(vendas))))
        self.assertEqual(wb.sheetnames, ["Ranking", "Dia da semana", "Pagamento", "O que isso significa"])
        self.assertEqual(wb["Ranking"]["B2"].value, "Bolo de cenoura")


if __name__ == "__main__":
    unittest.main()
