# Passo 3: fazer o ranking e SALVAR o relatório num arquivo CSV (abre no Excel).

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

# Abre (cria) o arquivo para ESCREVER ("w" = write).
# utf-8-sig e sep ";" fazem o Excel em português abrir com acentos e colunas certas.
with open("relatorio_padaria.csv", "w", encoding="utf-8-sig", newline="") as saida:
    escritor = csv.writer(saida, delimiter=";")
    escritor.writerow(["posicao", "produto", "unidades", "valor_total_reais"])
    for posicao, produto in enumerate(ranking, start=1):
        # troca o ponto pela vírgula no dinheiro (padrão brasileiro)
        valor_br = f"{valor[produto]:.2f}".replace(".", ",")
        escritor.writerow([posicao, produto, unidades[produto], valor_br])

print("Relatório salvo em relatorio_padaria.csv")
