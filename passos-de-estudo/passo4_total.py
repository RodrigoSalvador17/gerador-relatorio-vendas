# Passo 4: relatório mais útil: total geral, % de cada produto e linha de TOTAL no arquivo.

import csv

with open("vendas_padaria.csv", encoding="utf-8-sig") as arquivo:
    vendas = list(csv.DictReader(arquivo))

unidades = {}
valor = {}

for venda in vendas:
    produto = venda["produto"]
    qtd = int(venda["quantidade"])
    preco = float(venda["preco_unitario"])
    unidades[produto] = unidades.get(produto, 0) + qtd
    valor[produto] = valor.get(produto, 0) + qtd * preco

ranking = sorted(unidades, key=unidades.get, reverse=True)

# sum() soma todos os valores de um dicionário de uma vez.
total_unidades = sum(unidades.values())
total_valor = sum(valor.values())


def br(numero):
    """Escreve número no padrão brasileiro: 1234.5 -> 1.234,50"""
    texto = f"{numero:,.2f}"                       # 1,234.50
    return texto.replace(",", "X").replace(".", ",").replace("X", ".")


with open("relatorio_padaria.csv", "w", encoding="utf-8-sig", newline="") as saida:
    escritor = csv.writer(saida, delimiter=";")
    escritor.writerow(["posicao", "produto", "unidades", "valor_total_reais", "parte_do_faturamento_%"])
    for posicao, produto in enumerate(ranking, start=1):
        # % = (quanto este produto rendeu ÷ quanto a padaria faturou) × 100
        parte = valor[produto] / total_valor * 100
        escritor.writerow([posicao, produto, unidades[produto], br(valor[produto]), br(parte)])
    escritor.writerow(["", "TOTAL", total_unidades, br(total_valor), "100,00"])

print("Relatório salvo em relatorio_padaria.csv")
print(f"Total: {total_unidades} unidades, R$ {br(total_valor)}")
