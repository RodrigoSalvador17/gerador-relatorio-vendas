# Passo 1: ler a planilha e mostrar as primeiras linhas.

import csv  # "csv" é uma ferramenta do Python para ler planilhas CSV

# Abre o arquivo. utf-8-sig garante que acentos (pão, café) apareçam certos.
with open("vendas_padaria.csv", encoding="utf-8-sig") as arquivo:
    leitor = csv.DictReader(arquivo)  # cada linha vira um "dicionário": coluna -> valor
    vendas = list(leitor)             # guarda todas as linhas numa lista

print("Total de vendas lidas:", len(vendas))
print("Primeiras 3 linhas:")
for venda in vendas[:3]:
    print(venda)
