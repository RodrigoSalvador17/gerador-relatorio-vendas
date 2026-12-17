"""Servidor web do Gerador de Relatório de Vendas (só biblioteca padrão do Python + openpyxl).

    python app.py          ->  abra http://localhost:8000

Rotas:
    GET  /                      a página
    GET  /exemplos/<arquivo>    planilhas de exemplo
    POST /analisar?nome=x.csv   recebe a planilha, devolve a análise em JSON
    POST /excel?nome=x.csv      recebe a planilha, devolve o relatório em Excel
"""

import json
import os
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, urlparse

from relatorio import PlanilhaInvalida, analisar, gerar_excel, ler_vendas

PASTA = Path(__file__).parent
# Em hospedagem (que define PORT) escuta em todas as interfaces; no seu computador, só em localhost.
HOST = os.environ.get("HOST", "0.0.0.0" if "PORT" in os.environ else "127.0.0.1")
PORTA = int(os.environ.get("PORT", "8000"))
LIMITE_BYTES = 5 * 1024 * 1024  # 5 MB
EXEMPLOS = {"vendas_padaria.csv", "vendas_loja_roupas.csv"}  # lista fixa: ninguém acessa outros arquivos
TIPO_XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


class Servidor(BaseHTTPRequestHandler):
    def do_GET(self):
        caminho = urlparse(self.path).path
        if caminho == "/":
            self.enviar(200, "text/html; charset=utf-8", (PASTA / "pagina.html").read_bytes())
        elif caminho.startswith("/exemplos/") and caminho.split("/")[-1] in EXEMPLOS:
            arquivo = PASTA / "exemplos" / caminho.split("/")[-1]
            self.enviar(200, "text/csv; charset=utf-8", arquivo.read_bytes())
        else:
            self.enviar_erro(404, "Página não encontrada.")

    def do_POST(self):
        url = urlparse(self.path)
        if url.path not in ("/analisar", "/excel"):
            return self.enviar_erro(404, "Página não encontrada.")

        tamanho = int(self.headers.get("Content-Length") or 0)
        if tamanho <= 0 or tamanho > LIMITE_BYTES:
            return self.enviar_erro(413, "Arquivo vazio ou maior que 5 MB.")
        nome = parse_qs(url.query).get("nome", ["planilha.csv"])[0]

        try:
            vendas, avisos = ler_vendas(self.rfile.read(tamanho), nome)
            analise = analisar(vendas)
            analise["avisos"] = avisos
        except PlanilhaInvalida as erro:
            return self.enviar_erro(400, str(erro))

        if url.path == "/analisar":
            corpo = json.dumps(analise, ensure_ascii=False).encode("utf-8")
            self.enviar(200, "application/json; charset=utf-8", corpo)
        else:
            self.enviar(200, TIPO_XLSX, gerar_excel(analise))

    def enviar(self, codigo, tipo, conteudo):
        self.send_response(codigo)
        self.send_header("Content-Type", tipo)
        self.send_header("Content-Length", str(len(conteudo)))
        self.end_headers()
        self.wfile.write(conteudo)

    def enviar_erro(self, codigo, mensagem):
        corpo = json.dumps({"erro": mensagem}, ensure_ascii=False).encode("utf-8")
        self.enviar(codigo, "application/json; charset=utf-8", corpo)


if __name__ == "__main__":
    print(f"Aplicativo no ar: http://localhost:{PORTA}  (Ctrl+C para parar)")
    ThreadingHTTPServer((HOST, PORTA), Servidor).serve_forever()
