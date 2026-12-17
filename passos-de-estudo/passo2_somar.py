# Passo 2: somar unidades e valor (R$) por produto, e ordenar do mais vendido ao menos vendido.

import csv

with open("vendas_padaria.csv", encoding="utf-8-sig") as arquivo:
    vendas = list(csv.DictReader(arquivo))

# Dois "baldes" vazios: um para contar unidades, outro para somar dinheiro.
# A chave é o nome do produto; o valor é o total até agora.
unidades = {}
valor = {}

for venda in vendas:
    produto = venda["produto"]
    qtd = int(venda["quantidade"])           # converte o texto '3' no número 3
    preco = float(venda["preco_unitario"])   # converte o texto '6.00' no número 6.0

    # .get(produto, 0) = "o que já tem no balde, ou 0 se for a primeira vez"
    unidades[produto] = unidades.get(produto, 0) + qtd
    valor[produto] = valor.get(produto, 0) + qtd * preco

# Ordena os produtos pelas unidades, do maior para o menor.
ranking = sorted(unidades, key=unidades.get, reverse=True)

print("RANKING DE PRODUTOS (do mais vendido ao menos vendido)")
for posicao, produto in enumerate(ranking, start=1):
    print(f"{posicao}. {produto}: {unidades[produto]} unidades, R$ {valor[produto]:.2f}")
