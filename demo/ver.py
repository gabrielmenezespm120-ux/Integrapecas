"""Abre o site com o estoque de exemplo e IA de mentira, para ver a tela sem chave e sem gastar: http://localhost:5696
Qualquer pedido dá sempre o mesmo resultado, com um item de cada tipo."""
import re
import sys
from http.server import ThreadingHTTPServer
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import app

ITENS = [("FLT-1001", "FILTRO DE OLEO", 4, ""), ("", "FILTRO DE AR", 2, ""), ("", "OLEO MOTOR 15W40", 1, "GALAO 20 L"),
         ("PST-3399", "PASTILHA DE FREIO DIANTEIRA", 1, ""), ("", "CORREIA POLY-V", 1, ""), ("", "TAPETE DE BORRACHA", 1, "")]
ESCOLHAS = {2: (["FILTRO DE AR PRIMARIO", "FILTRO DE AR SECUNDARIO (SEGURANCA)"], "Primário ou secundário?"),
            3: (["OLEO MOTOR 15W40 CI-4 (LITRO)"], "O cadastro é por litro. São 20 litros?"),
            4: (["PASTILHA DE FREIO DIANTEIRA (JOGO)"], ""), 5: (["CORREIA POLY-V DO MOTOR"], "")}


def escolher(texto):
    do_item = lambda n: texto.split(f"Item {n}: ")[1].split("\nItem ")[0]
    return [{"item": n, "duvida": duvida, "opcoes": [int(o) for p in produtos for o in re.findall(rf"^(\d+)\) {re.escape(p)}$", do_item(n), re.M)]}
            for n, (produtos, duvida) in ESCOLHAS.items()]


app.extrair_itens = lambda blocos: {"observacao": "", "itens": [dict(codigo=c, descricao=d, busca="", quantidade=q, unidade=u) for c, d, q, u in ITENS]}
app.escolher = escolher
app.Servidor._logado = lambda self: "demonstracao"  # sem senha: por isso só atende este computador
print("Site de demonstração: http://localhost:5696")
ThreadingHTTPServer(("127.0.0.1", 5696), app.Servidor).serve_forever()
