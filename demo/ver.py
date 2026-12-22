"""Abre o site com uma loja de construção de exemplo e IA de mentira, para ver as telas sem chave e sem gastar: http://localhost:5696
A entrada é a apresentação; o botão Entrar leva à tela do orçamento, aqui sem senha.
Qualquer pedido dá o mesmo resultado, com um item de cada tipo. Baixe a planilha e mande outro pedido para ver o que ele aprendeu."""
import re
import sys
from http.server import ThreadingHTTPServer
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import app

app.CFG["estoque_csv"] = "demo/loja.csv"
ITENS = [("DJ-1020", "DISJUNTOR 20A", "", 3, ""), ("", "CANO DE 50", "TUBO", 4, "BARRA"), ("", "CABO FLEXIVEL 2,5MM AZUL", "", 100, "M"),
         ("TRM-3344", "TRENA 5M", "", 1, ""), ("", "CIMENTO 50KG", "", 10, "SACO"), ("", "TELHA TRANSPARENTE", "", 2, "")]
ESCOLHAS = {2: (["TUBO ESGOTO 50MM 6M", "TUBO SOLD AGUA FRIA 50MM 6M"], "Esgoto ou água fria?"),
            3: (["CABO FLEX 2,5MM AZUL ROLO 100M"], "O cadastro é rolo de 100 m. É 1 rolo?"),
            4: (["TRENA EMBORRACHADA 5M"], ""), 5: (["CIMENTO CP II 50KG"], "")}


def escolher(texto):
    do_item = lambda n: texto.split(f"Item {n}: ")[1].split("\nItem ")[0]
    return [{"item": n, "duvida": duvida, "opcoes": [int(o) for p in produtos for o in re.findall(rf"^(\d+)\) {re.escape(p)}$", do_item(n), re.M)]}
            for n, (produtos, duvida) in ESCOLHAS.items() if f"Item {n}: " in texto]


app.extrair_itens = lambda blocos: {"observacao": "", "itens": [dict(codigo=c, descricao=d, busca=b, quantidade=q, unidade=u) for c, d, b, q, u in ITENS]}
app.escolher = escolher
app.Servidor._logado = lambda self: "demonstracao"  # sem senha: por isso só atende este computador
app.arquivo_escolhas().unlink(missing_ok=True)  # cada vez que abre, começa sem lembrar de nada
print("Site de demonstração: http://localhost:5696")
ThreadingHTTPServer(("127.0.0.1", 5696), app.Servidor).serve_forever()
