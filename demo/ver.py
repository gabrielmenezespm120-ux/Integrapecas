"""Abre o site com IA e pagamento de mentira, para ver as telas sem chave e sem gastar: http://localhost:5696
Entrar: já vem com o login do gerente de uma loja de construção de exemplo. Os pedidos do WhatsApp são de clientes inventados:
três já esperam na lista e um chega meio minuto depois, com a tela aberta. Qualquer pedido posto no site dá o mesmo resultado,
com um item de cada tipo. Baixe a planilha e mande outro pedido para ver o que ele aprendeu.
Criar conta: passa pela cobrança como o cliente vai passar; o link de pagar só confirma o pagamento aqui mesmo."""
import os
import re
import shutil
import sys
import threading
from http.server import ThreadingHTTPServer
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
import app
import assinar
import contas

SITE = "http://localhost:5696"
EMAIL, SENHA = "gerente@example.com", "demonstracao"
ITENS = [("DJ-1020", "DISJUNTOR 20A", "", 3, ""), ("", "CANO DE 50", "TUBO", 4, "BARRA"), ("", "CABO FLEXIVEL 2,5MM AZUL", "", 100, "M"),
         ("TRM-3344", "TRENA 5M", "", 1, ""), ("", "CIMENTO 50KG", "", 10, "SACO"), ("", "TELHA TRANSPARENTE", "", 2, "")]
ESCOLHAS = {2: (["TUBO ESGOTO 50MM 6M", "TUBO SOLD AGUA FRIA 50MM 6M"], "Esgoto ou água fria?"),
            3: (["CABO FLEX 2,5MM AZUL ROLO 100M"], "O cadastro é rolo de 100 m. É 1 rolo?"),
            4: (["TRENA EMBORRACHADA 5M"], ""), 5: (["CIMENTO CP II 50KG"], "")}
# o que cada cliente mandou no WhatsApp → o que a IA leu; vazio: não deu para ler
CLIENTES = [("Construtora Alvorada", "5541900000001", "Bom dia! Me passa 3 disjuntor DJ-1020, 5 fita FI-0020 e 2 luva LV-0010",
             [("DJ-1020", "DISJUNTOR 20A", 3), ("FI-0020", "FITA ISOLANTE", 5), ("LV-0010", "LUVA DE RASPA", 2)]),
            ("Marina Reformas", "5541900000002", "Oi, preciso de 4 cano de 50 e 1 trena TR-0050", [("TR-0050", "TRENA 5M", 1), ("", "CANO DE 50", 4)]),
            ("", "5541900000003", "(foto que não abriu)", []),
            ("Seu Osvaldo", "5541900000004", "Tem 10 fita isolante FI-0020?", [("FI-0020", "FITA ISOLANTE", 10)])]


def ler(blocos):
    for _, _, pedido, lidos in CLIENTES:
        if blocos[0].get("text") == pedido:
            if not lidos:
                raise RuntimeError("foto que não abriu, de propósito")
            return {"observacao": "", "itens": [dict(codigo=c, descricao=d, busca="TUBO" if "CANO" in d else "", quantidade=q, unidade="") for c, d, q in lidos]}
    return {"observacao": "", "itens": [dict(codigo=c, descricao=d, busca=b, quantidade=q, unidade=u) for c, d, b, q, u in ITENS]}


def escolher(texto):
    do_item = lambda n: texto.split(f"Item {n}: ")[1].split("\nItem ")[0]
    return [{"item": n, "duvida": duvida, "opcoes": [int(o) for p in produtos for o in re.findall(rf"^(\d+)\) {re.escape(p)}$", do_item(n), re.M)]}
            for n, (produtos, duvida) in ESCOLHAS.items() if f"Item {n}: " in texto]


def chegar(nome, numero, texto, _):
    app.receber_do_cliente(LOJA, {"id": numero, "de": numero, "numero": numero, "nome": nome, "tipo": "text", "texto": texto,
                                  "media_id": None, "mime": "", "arquivo": ""})


cobrancas = {}  # o que o Asaas de mentira criou


def asaas(chave, caminho, dados=None):
    if caminho == "subscriptions":
        sub = f"sub_{len(cobrancas) + 1}"
        cobrancas[sub] = {"id": "pay_1", "subscription": sub, "status": "PENDING", "dueDate": dados["nextDueDate"], "value": dados["value"],
                          "invoiceUrl": f"{SITE}/pagar/{sub}"}
        return {"id": sub}
    if caminho.endswith("/payments"):
        return {"data": [cobrancas[caminho.split("/")[1]]]}
    return {"id": "cus_1", "data": []}


class Demonstracao(app.Servidor):
    def do_GET(self):
        cobranca = cobrancas.get(self.path.removeprefix("/pagar/"))
        if not cobranca:
            return super().do_GET()
        app.anotar_pagamento({**cobranca, "status": "RECEIVED"})  # de verdade, é o Asaas que avisa o servidor
        self._responder(200, app.moldura("""<main class="wrap conta-nova"><h1>Pagamento de mentira confirmado</h1>
  <p>Volte para a outra aba: em até 15 segundos ela abre sozinha.</p></main>"""), app.HTML)


def tela_de_conta(qual, de_verdade=app.tela_de_conta):
    html = de_verdade(qual)
    if qual == "entrar":  # só aqui o login já vem preenchido
        html = html.replace('name="email"', f'name="email" value="{EMAIL}"').replace('name="senha"', f'name="senha" value="{SENHA}"')
    return html


app.extrair_itens, app.escolher, app.PAUSA, app.tela_de_conta, assinar.asaas = ler, escolher, 0.5, tela_de_conta, asaas
os.environ["ASAAS_CHAVE"] = "de mentira"
contas.DADOS = Path(__file__).resolve().parent / "dados"
shutil.rmtree(contas.DADOS, ignore_errors=True)  # cada vez que abre, começa do zero
LOJA = contas.criar("Casa Exemplo", "11222333000181", "Paula", EMAIL, SENHA, plano="Profissional", cortesia=True)
for vendedor in ("João", "Ana"):
    contas.por_vendedor(LOJA, vendedor, f"{app._chave(vendedor)}@example.com", SENHA, None)
shutil.copy(Path(__file__).with_name("loja.csv"), contas.DADOS / LOJA / "estoque.csv")
for cliente in CLIENTES[:-1]:
    chegar(*cliente)
threading.Timer(30, chegar, CLIENTES[-1]).start()
print(f"Site de demonstração: {SITE}", flush=True)
ThreadingHTTPServer(("127.0.0.1", 5696), Demonstracao).serve_forever()
