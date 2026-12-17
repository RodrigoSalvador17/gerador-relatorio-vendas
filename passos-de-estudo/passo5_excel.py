# Passo 5: gerar um Excel (.xlsx) de verdade, com formatação, gráfico e uma aba "O que isso significa".

import csv
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill

with open("vendas_padaria.csv", encoding="utf-8-sig") as arquivo:
    vendas = list(csv.DictReader(arquivo))

unidades, valor = {}, {}
for venda in vendas:
    p = venda["produto"]
    qtd = int(venda["quantidade"])
    unidades[p] = unidades.get(p, 0) + qtd
    valor[p] = valor.get(p, 0) + qtd * float(venda["preco_unitario"])

ranking = sorted(unidades, key=unidades.get, reverse=True)
total_valor = sum(valor.values())

# ---------- Aba 1: Ranking ----------
wb = Workbook()
aba = wb.active
aba.title = "Ranking"
aba.append(["Posição", "Produto", "Unidades vendidas", "Faturamento (R$)", "% do faturamento"])

for pos, p in enumerate(ranking, start=1):
    linha = pos + 1
    # Fórmulas do Excel (começam com "="): se alguém mudar um número, o resto recalcula sozinho.
    aba.append([pos, p, unidades[p], round(valor[p], 2), f"=D{linha}/D${len(ranking) + 2}"])

ultima = len(ranking) + 2
aba.append(["", "TOTAL", f"=SUM(C2:C{ultima - 1})", f"=SUM(D2:D{ultima - 1})", f"=SUM(E2:E{ultima - 1})"])

# Visual: cabeçalho colorido, dinheiro em R$, porcentagem em %, larguras das colunas.
for celula in aba[1]:
    celula.font = Font(bold=True, color="FFFFFF")
    celula.fill = PatternFill("solid", fgColor="8B4513")
    celula.alignment = Alignment(horizontal="center")
for celula in aba[ultima]:
    celula.font = Font(bold=True)
for linha in range(2, ultima + 1):
    aba[f"D{linha}"].number_format = '"R$" #,##0.00'
    aba[f"E{linha}"].number_format = "0.0%"
for coluna, largura in zip("ABCDE", [10, 20, 20, 20, 18]):
    aba.column_dimensions[coluna].width = largura

# Gráfico de barras do faturamento por produto.
grafico = BarChart()
grafico.title = "Faturamento por produto (R$)"
grafico.legend = None
grafico.add_data(Reference(aba, min_col=4, min_row=1, max_row=ultima - 1), titles_from_data=True)
grafico.set_categories(Reference(aba, min_col=2, min_row=2, max_row=ultima - 1))
grafico.width, grafico.height = 16, 8
aba.add_chart(grafico, "G2")

# ---------- Aba 2: leitura em português claro ----------
mais_vendido = ranking[0]
mais_rende = max(valor, key=valor.get)
menos_rende = min(valor, key=valor.get)
mais_caro_por_un = max(valor, key=lambda p: valor[p] / unidades[p])

leitura = wb.create_sheet("O que isso significa")
linhas = [
    "O QUE ESTE RELATÓRIO MOSTRA (novembro/2026)",
    "",
    f"• A padaria faturou R$ {total_valor:.2f} e vendeu {sum(unidades.values())} itens no mês.",
    f"• Vende mais em quantidade: {mais_vendido} ({unidades[mais_vendido]} unidades).",
    f"• Mas quem mais traz dinheiro é: {mais_rende} (R$ {valor[mais_rende]:.2f}, "
    f"{valor[mais_rende] / total_valor:.0%} do total) com só {unidades[mais_rende]} unidades.",
    f"• Quem menos traz dinheiro: {menos_rende} (R$ {valor[menos_rende]:.2f}), apesar de "
    f"vender {unidades[menos_rende]} unidades.",
    "",
    "COMO USAR ISSO NO DIA A DIA",
    f"• Produtos como {mais_rende} merecem destaque: vitrine, placa, promoção.",
    f"• {menos_rende} vende bastante mas rende pouco: atrai o cliente; "
    "vale vender junto com algo de maior valor (combo).",
    "• Produto que vende pouco e rende pouco: avaliar se compensa manter.",
    "",
    "Obs.: os dados são fictícios, usados para treino.",
]
for texto in linhas:
    leitura.append([texto])
leitura["A1"].font = Font(bold=True, size=13)
leitura["A8"].font = Font(bold=True, size=13)
leitura.column_dimensions["A"].width = 110

wb.save("relatorio_padaria.xlsx")
print("Excel salvo em relatorio_padaria.xlsx")
