# 📊 Gerador de Relatório de Vendas

Aplicativo web que transforma uma planilha de vendas (CSV ou Excel) em um relatório claro para o dono de um pequeno comércio: o que mais vende, o que mais rende, em que dia se vende mais e como os clientes pagam, com frases de recomendação em português.

**🔗 Demonstração online: https://gerador-relatorio-vendas.onrender.com/?exemplo=vendas_loja_roupas.csv**

_(plano gratuito: se ninguém acessou há um tempo, o primeiro carregamento pode levar cerca de 1 minuto)_

> Projeto de estudo criado passo a passo, do zero, com dados fictícios (uma padaria e uma loja de roupas).

![Tela do aplicativo mostrando indicadores, ranking de produtos, dias da semana e formas de pagamento](docs/tela.png)

## O que ele faz

- **Aceita planilhas bagunçadas:** reconhece as colunas por apelidos (`Item`, `Qtd`, `Valor unitário (R$)`...), detecta `,` ou `;` como separador, entende números e datas no formato brasileiro, pula linhas inválidas e avisa quais foram.
- **Lê CSV e Excel (.xlsx).**
- **Analisa:** faturamento, ticket médio, ranking por R$ ou por unidades, média por dia da semana, formas de pagamento e concentração de vendas.
- **Explica em português:** gera frases como "Bolo de cenoura vende pouco, mas é quem mais traz dinheiro".
- **Baixa o relatório em Excel**, com fórmulas, formatação e gráficos.

## Como rodar

Precisa de Python 3.10 ou mais novo.

```bash
pip install -r requirements.txt
python app.py
```

Abra http://localhost:8000 e use um dos botões de exemplo ou envie sua planilha. (Link direto para uma demonstração: http://localhost:8000/?exemplo=vendas_padaria.csv)

Pela linha de comando, sem o navegador:

```bash
python relatorio.py exemplos/vendas_padaria.csv
```

## Formato da planilha

| Coluna | Obrigatória | Apelidos aceitos |
|---|---|---|
| produto | sim | produto, item, descrição, mercadoria, serviço |
| quantidade | sim | quantidade, qtd, qtde, unidades |
| preço | sim | preco_unitario, preço, valor unitário |
| data | não (liga a análise por dia da semana) | data, data da venda, dia |
| pagamento | não (liga a análise por pagamento) | pagamento, forma de pagamento |

## Hospedagem

O arquivo `render.yaml` configura o deploy gratuito no [Render](https://render.com): `New +` → `Blueprint` → escolher este repositório.

## Testes

```bash
python -m unittest discover -s tests -v
```

## Como o projeto é organizado

```
app.py            servidor web (biblioteca padrão do Python)
relatorio.py      motor: leitura, análise e geração do Excel
pagina.html       tela (HTML + CSS + JavaScript, sem bibliotecas externas)
exemplos/         planilhas fictícias para testar
tests/            testes automáticos
passos-de-estudo/ os scripts de cada etapa da construção (do mais simples ao completo)
```

## Decisões técnicas

- **Sem framework:** o servidor usa só a biblioteca padrão; a única dependência é `openpyxl` (Excel).
- **Segurança básica:** limite de 5 MB por arquivo, só duas planilhas de exemplo liberadas, e a página nunca insere dados da planilha como HTML (evita injeção de código).
- **Média por dia, não soma:** "melhor dia da semana" usa a média por dia, para não distorcer quando um dia da semana aparece mais vezes no período.

## Próximos passos

- Filtro por período e comparação entre meses.
- Detectar produtos com queda de vendas.
