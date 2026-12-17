"""Motor de análise de vendas.

Lê uma planilha de vendas (CSV ou Excel), descobre sozinho quais colunas são quais,
calcula os números que importam para o dono do negócio e gera um relatório em Excel.

Uso pela linha de comando:
    python relatorio.py exemplos/vendas_padaria.csv
"""

import csv
import io
import sys
import unicodedata
from dataclasses import dataclass
from datetime import date, datetime
from statistics import median

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill

# Cada coluna que o programa entende tem vários "apelidos" possíveis nas planilhas dos clientes.
APELIDOS = {
    "produto": ["produto", "item", "descricao", "mercadoria", "servico"],
    "quantidade": ["quantidade", "qtd", "qtde", "unidades"],
    "preco": ["preco_unitario", "preco", "valor_unitario", "valor_unit", "preco_unit"],
    "data": ["data", "data_da_venda", "data_venda", "dia"],
    "pagamento": ["pagamento", "forma_de_pagamento", "forma_pagamento", "forma_pagto", "meio_de_pagamento"],
}
OBRIGATORIAS = ("produto", "quantidade", "preco")
DIAS_SEMANA = ["Segunda", "Terça", "Quarta", "Quinta", "Sexta", "Sábado", "Domingo"]
FORMATOS_DATA = ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y")
LIMITE_LINHAS = 100_000


class PlanilhaInvalida(ValueError):
    """A planilha não pôde ser entendida (mensagem pensada para ser mostrada ao usuário)."""


@dataclass
class Venda:
    produto: str
    quantidade: float
    preco: float
    data: date | None = None
    pagamento: str | None = None

    @property
    def total(self):
        return self.quantidade * self.preco


# ---------------------------------------------------------------- leitura


def limpar(nome):
    """'Valor unitário (R$)' -> 'valor_unitario' (sem acento, minúsculo, sem símbolos)."""
    sem_acento = unicodedata.normalize("NFD", str(nome)).encode("ascii", "ignore").decode()
    texto = "".join(letra if letra.isalnum() else "_" for letra in sem_acento.lower())
    return "_".join(parte for parte in texto.split("_") if parte and parte != "r")


def para_numero(valor):
    """'39,90' -> 39.9 ; '1.234,50' -> 1234.5 ; 12 -> 12.0 ; texto sem sentido -> None."""
    if isinstance(valor, (int, float)):
        return float(valor)
    texto = str(valor or "").strip().replace("R$", "").replace(" ", "")
    if "," in texto:
        texto = texto.replace(".", "").replace(",", ".")
    try:
        return float(texto)
    except ValueError:
        return None


def para_data(valor):
    """Entende '25/11/2026', '2026-11-25' ou uma data do Excel. Se não entender, devolve None."""
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    for formato in FORMATOS_DATA:
        try:
            return datetime.strptime(str(valor or "").strip(), formato).date()
        except ValueError:
            continue
    return None


def linhas_da_planilha(conteudo, nome):
    """Transforma o arquivo (bytes) numa lista de linhas, seja CSV ou Excel."""
    if nome.lower().endswith((".xlsx", ".xlsm")):
        try:
            planilha = load_workbook(io.BytesIO(conteudo), read_only=True, data_only=True)
            return [list(linha) for linha in planilha.active.iter_rows(values_only=True)]
        except Exception as erro:
            raise PlanilhaInvalida("Não consegui abrir esse arquivo Excel.") from erro

    try:
        texto = conteudo.decode("utf-8-sig")
    except UnicodeDecodeError:
        texto = conteudo.decode("latin-1")  # planilhas antigas do Excel em português
    try:
        separador = csv.Sniffer().sniff(texto[:2000], delimiters=",;\t").delimiter
    except csv.Error:
        separador = ","
    return list(csv.reader(io.StringIO(texto, newline=""), delimiter=separador))


def ler_vendas(conteudo, nome="planilha.csv"):
    """Lê a planilha e devolve (vendas, avisos). Linhas ruins são puladas e avisadas."""
    linhas = linhas_da_planilha(conteudo, nome)
    if len(linhas) > LIMITE_LINHAS:
        raise PlanilhaInvalida(f"Planilha grande demais (limite: {LIMITE_LINHAS} linhas).")
    linhas = [linha for linha in linhas if any(str(c or "").strip() for c in linha)]
    if len(linhas) < 2:
        raise PlanilhaInvalida("A planilha está vazia ou só tem o cabeçalho.")

    cabecalho = [str(c or "") for c in linhas[0]]
    limpos = [limpar(c) for c in cabecalho]
    posicao = {}
    for chave, apelidos in APELIDOS.items():
        for apelido in apelidos:
            if apelido in limpos:
                posicao[chave] = limpos.index(apelido)
                break

    faltando = [c for c in OBRIGATORIAS if c not in posicao]
    if faltando:
        raise PlanilhaInvalida(
            f"Não encontrei a(s) coluna(s): {', '.join(faltando)}. "
            f"Colunas da planilha: {', '.join(c for c in cabecalho if c)}."
        )

    def pegar(linha, chave):
        i = posicao.get(chave)
        return linha[i] if i is not None and i < len(linha) else None

    vendas, ignoradas = [], []
    for numero, linha in enumerate(linhas[1:], start=2):
        produto = str(pegar(linha, "produto") or "").strip()
        qtd = para_numero(pegar(linha, "quantidade"))
        preco = para_numero(pegar(linha, "preco"))
        if not produto or qtd is None or preco is None or qtd <= 0 or preco < 0:
            ignoradas.append(numero)
            continue
        pagamento = str(pegar(linha, "pagamento") or "").strip().capitalize() or None
        vendas.append(Venda(produto, qtd, preco, para_data(pegar(linha, "data")), pagamento))

    if not vendas:
        raise PlanilhaInvalida("Não achei nenhuma venda válida nessa planilha.")
    avisos = []
    if ignoradas:
        mostradas = ", ".join(map(str, ignoradas[:10])) + ("..." if len(ignoradas) > 10 else "")
        avisos.append(f"{len(ignoradas)} linha(s) ignorada(s) por dados incompletos ou inválidos (linhas: {mostradas}).")
    return vendas, avisos


# ---------------------------------------------------------------- análise


def moeda(valor):
    """1234.5 -> 'R$ 1.234,50'"""
    texto = f"{valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    return f"R$ {texto}"


def analisar(vendas):
    """Calcula todos os números do relatório. O resultado só tem tipos simples (vira JSON fácil)."""
    faturamento = sum(v.total for v in vendas)
    unidades = sum(v.quantidade for v in vendas)

    por_produto = {}
    for v in vendas:
        item = por_produto.setdefault(v.produto, {"produto": v.produto, "unidades": 0, "faturamento": 0.0})
        item["unidades"] += v.quantidade
        item["faturamento"] += v.total
    produtos = sorted(por_produto.values(), key=lambda p: p["faturamento"], reverse=True)
    for p in produtos:
        p["participacao"] = p["faturamento"] / faturamento if faturamento else 0

    datas = [v.data for v in vendas if v.data]
    dias_semana = []
    if datas:
        for indice, nome in enumerate(DIAS_SEMANA):
            do_dia = [v for v in vendas if v.data and v.data.weekday() == indice]
            datas_distintas = {v.data for v in do_dia}
            total = sum(v.total for v in do_dia)
            dias_semana.append({
                "dia": nome,
                "vendas": len(do_dia),
                "faturamento": total,
                # média por dia de verdade: evita achar que "sábado é melhor" só porque apareceu 5 vezes
                "media_por_dia": total / len(datas_distintas) if datas_distintas else None,
            })

    pagamentos = {}
    for v in vendas:
        if v.pagamento:
            item = pagamentos.setdefault(v.pagamento, {"forma": v.pagamento, "vendas": 0, "faturamento": 0.0})
            item["vendas"] += 1
            item["faturamento"] += v.total
    formas = sorted(pagamentos.values(), key=lambda p: p["faturamento"], reverse=True)
    com_pagamento = sum(p["faturamento"] for p in formas)
    for p in formas:
        p["participacao"] = p["faturamento"] / com_pagamento if com_pagamento else 0

    resultado = {
        "resumo": {
            "faturamento": faturamento,
            "unidades": unidades,
            "vendas": len(vendas),
            "ticket_medio": faturamento / len(vendas),
            "inicio": min(datas).isoformat() if datas else None,
            "fim": max(datas).isoformat() if datas else None,
        },
        "produtos": produtos,
        "dias_semana": dias_semana,
        "pagamentos": formas,
    }
    resultado["insights"] = gerar_insights(resultado)
    return resultado


def gerar_insights(analise):
    """Transforma números em frases que o dono do negócio entende e pode usar."""
    produtos = analise["produtos"]
    total = analise["resumo"]["faturamento"]
    frases = []

    campeao = produtos[0]
    frases.append(
        f"{campeao['produto']} é quem mais traz dinheiro: {moeda(campeao['faturamento'])} "
        f"({campeao['participacao']:.0%} do faturamento)."
    )

    mais_vendido = max(produtos, key=lambda p: p["unidades"])
    if mais_vendido is not campeao:
        frases.append(
            f"{mais_vendido['produto']} vende mais unidades ({mais_vendido['unidades']:.0f}), "
            f"mas {campeao['produto']} rende mais dinheiro. Quantidade não é o mesmo que faturamento."
        )

    if len(produtos) >= 4:
        mediana = median(p["unidades"] for p in produtos)
        iscas = [p for p in produtos if p["unidades"] >= mediana and p["faturamento"] <= produtos[-1]["faturamento"] * 1.5]
        if iscas:
            isca = iscas[-1]
            frases.append(
                f"{isca['produto']} vende bastante ({isca['unidades']:.0f} un.) mas rende pouco "
                f"({moeda(isca['faturamento'])}): bom para atrair clientes e vender em combo com algo de maior valor."
            )

    acumulado, quantos = 0, 0
    for p in produtos:
        acumulado += p["participacao"]
        quantos += 1
        if acumulado >= 0.8:
            break
    if len(produtos) >= 5:
        frases.append(
            f"{quantos} de {len(produtos)} produtos concentram 80% do faturamento: "
            "são os que mais merecem atenção (estoque, vitrine, preço)."
        )

    dias = [d for d in analise["dias_semana"] if d["media_por_dia"] is not None]
    if len(dias) >= 2:
        melhor = max(dias, key=lambda d: d["media_por_dia"])
        pior = min(dias, key=lambda d: d["media_por_dia"])
        frases.append(
            f"Melhor dia: {melhor['dia']} (média de {moeda(melhor['media_por_dia'])} por dia). "
            f"Dia mais fraco: {pior['dia']} ({moeda(pior['media_por_dia'])}): "
            "uma promoção nesse dia pode ajudar."
        )

    formas = analise["pagamentos"]
    if formas:
        frases.append(
            f"{formas[0]['forma']} é a forma de pagamento mais usada: "
            f"{formas[0]['participacao']:.0%} do faturamento."
        )
    return frases


# ---------------------------------------------------------------- Excel


def _cabecalho(aba, cor="2F4F6F"):
    for celula in aba[1]:
        celula.font = Font(bold=True, color="FFFFFF")
        celula.fill = PatternFill("solid", fgColor=cor)
        celula.alignment = Alignment(horizontal="center")


def _grafico(aba, titulo, coluna_valor, ultima_linha, ancora):
    grafico = BarChart()
    grafico.title = titulo
    grafico.legend = None
    grafico.add_data(Reference(aba, min_col=coluna_valor, min_row=1, max_row=ultima_linha), titles_from_data=True)
    grafico.set_categories(Reference(aba, min_col=2 if aba.title == "Ranking" else 1, min_row=2, max_row=ultima_linha))
    grafico.width, grafico.height = 16, 8
    aba.add_chart(grafico, ancora)


def gerar_excel(analise):
    """Monta o relatório em Excel e devolve os bytes do arquivo."""
    wb = Workbook()
    resumo = analise["resumo"]

    # Aba 1: ranking de produtos (com fórmulas de verdade)
    aba = wb.active
    aba.title = "Ranking"
    aba.append(["Posição", "Produto", "Unidades vendidas", "Faturamento (R$)", "% do faturamento"])
    produtos = analise["produtos"]
    fim = len(produtos) + 2
    for pos, p in enumerate(produtos, start=1):
        aba.append([pos, p["produto"], p["unidades"], round(p["faturamento"], 2), f"=D{pos + 1}/D${fim}"])
    aba.append(["", "TOTAL", f"=SUM(C2:C{fim - 1})", f"=SUM(D2:D{fim - 1})", f"=SUM(E2:E{fim - 1})"])
    _cabecalho(aba)
    for celula in aba[fim]:
        celula.font = Font(bold=True)
    for linha in range(2, fim + 1):
        aba[f"D{linha}"].number_format = '"R$" #,##0.00'
        aba[f"E{linha}"].number_format = "0.0%"
    for coluna, largura in zip("ABCDE", [10, 26, 20, 20, 18]):
        aba.column_dimensions[coluna].width = largura
    _grafico(aba, "Faturamento por produto (R$)", 4, fim - 1, "G2")

    # Aba 2: dias da semana (só se a planilha tinha datas)
    if analise["dias_semana"]:
        aba = wb.create_sheet("Dia da semana")
        aba.append(["Dia", "Vendas", "Faturamento (R$)", "Média por dia (R$)"])
        for d in analise["dias_semana"]:
            aba.append([d["dia"], d["vendas"], round(d["faturamento"], 2),
                        round(d["media_por_dia"], 2) if d["media_por_dia"] is not None else None])
        _cabecalho(aba)
        for linha in range(2, 9):
            aba[f"C{linha}"].number_format = aba[f"D{linha}"].number_format = '"R$" #,##0.00'
        for coluna in "ABCD":
            aba.column_dimensions[coluna].width = 20
        _grafico(aba, "Média de faturamento por dia da semana (R$)", 4, 8, "F2")

    # Aba 3: formas de pagamento (só se a planilha tinha essa coluna)
    if analise["pagamentos"]:
        aba = wb.create_sheet("Pagamento")
        aba.append(["Forma de pagamento", "Vendas", "Faturamento (R$)", "% do faturamento"])
        for p in analise["pagamentos"]:
            aba.append([p["forma"], p["vendas"], round(p["faturamento"], 2), p["participacao"]])
        _cabecalho(aba)
        for linha in range(2, len(analise["pagamentos"]) + 2):
            aba[f"C{linha}"].number_format = '"R$" #,##0.00'
            aba[f"D{linha}"].number_format = "0.0%"
        for coluna in "ABCD":
            aba.column_dimensions[coluna].width = 22
        _grafico(aba, "Faturamento por forma de pagamento (R$)", 3, len(analise["pagamentos"]) + 1, "F2")

    # Aba 4: explicação em português
    aba = wb.create_sheet("O que isso significa")
    aba.append(["O QUE ESTE RELATÓRIO MOSTRA"])
    aba.append([])
    periodo = f" ({resumo['inicio']} a {resumo['fim']})" if resumo["inicio"] else ""
    aba.append([f"• Faturamento total{periodo}: {moeda(resumo['faturamento'])}, "
                f"{resumo['vendas']} vendas, ticket médio de {moeda(resumo['ticket_medio'])}."])
    for frase in analise["insights"]:
        aba.append([f"• {frase}"])
    aba.append([])
    aba.append(["Relatório gerado automaticamente a partir da planilha enviada."])
    aba["A1"].font = Font(bold=True, size=13)
    aba.column_dimensions["A"].width = 130

    arquivo = io.BytesIO()
    wb.save(arquivo)
    return arquivo.getvalue()


# ---------------------------------------------------------------- linha de comando


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit("Uso: python relatorio.py <planilha.csv ou .xlsx>")
    caminho = sys.argv[1]
    try:
        with open(caminho, "rb") as f:
            vendas, avisos = ler_vendas(f.read(), caminho)
    except (OSError, PlanilhaInvalida) as erro:
        sys.exit(f"Erro: {erro}")
    analise = analisar(vendas)
    saida = "relatorio_" + caminho.replace("\\", "/").rsplit("/", 1)[-1].rsplit(".", 1)[0] + ".xlsx"
    with open(saida, "wb") as f:
        f.write(gerar_excel(analise))
    for aviso in avisos:
        print("Aviso:", aviso)
    print(f"{len(vendas)} vendas analisadas. Relatório salvo em {saida}")
