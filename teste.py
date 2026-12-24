"""Teste local sem WhatsApp e sem gastar API: o Claude é trocado por um extrator falso."""
import contextlib, hashlib, hmac, io, json, os, re, shutil, tempfile, threading, time, urllib.error, urllib.parse, urllib.request
from concurrent.futures import ThreadPoolExecutor
from datetime import date, timedelta
from pathlib import Path
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

os.environ.update(DRY_RUN="1", WHATSAPP_APP_SECRET="segredo", WHATSAPP_VERIFY_TOKEN="verif")
import app, contas
from openpyxl import load_workbook

# numa cópia do estoque de exemplo: o que a demonstração aprendeu não muda o teste, nem o contrário
pasta = tempfile.mkdtemp()
app.CFG["estoque_csv"] = shutil.copy(app.BASE / app.CFG["estoque_csv"], pasta)
contas.DADOS = Path(pasta) / "dados"

# 1. normalização e cruzamento com estoque
assert app.normalizar(" flt-1001 ") == "FLT1001"
assert app.num("1.234,50") == 1234.5 and app.num("") is None

def item(codigo, descricao, quantidade=1, busca="", unidade=""):
    return {"codigo": codigo, "descricao": descricao, "busca": busca, "quantidade": quantidade, "unidade": unidade}

def conferir(itens, avisos):
    """A lista de conferir como vai no WhatsApp."""
    return app.em_texto(itens) + avisos

itens = [item("flt 1001", "filtro oleo", 2), item("", "PARAFUSO M8", 10)]
cotados, avisos = app.cotar(itens)
caminho = app.planilha(cotados, "5511999990000")
ws = load_workbook(caminho).active
assert ws["B9"].value == "flt 1001" and ws["C9"].value == "FILTRO DE OLEO MOTOR"
assert ws["E9"].value == 48.9 and ws["F9"].value == 12 and ws["G9"].value == "=D9*E9"
assert ws["C10"].value == "PARAFUSO M8" and ws["E10"].value is None
assert conferir(cotados, avisos) == ["PARAFUSO M8: não achei no estoque"], (cotados, avisos)
caminho.unlink()

# o mesmo orçamento em texto, para o vendedor colar na conversa do cliente
assert app.texto_para_colar(cotados) == """*Orçamento*

• 2 × flt 1001 FILTRO DE OLEO MOTOR: R$ 48,90 = R$ 97,80
• 10 × PARAFUSO M8: preço a confirmar

*Total: R$ 97,80* (sem os itens a confirmar)""", app.texto_para_colar(cotados)
um = {**cotados[0], "codigo": "", "quantidade": 1}                 # pediu pelo nome: não mostra o código interno da loja
assert app.texto_para_colar([um, {**um, "quantidade": 2.5}]).split("\n")[2:] == [
    "• 1 × FILTRO DE OLEO MOTOR: R$ 48,90", "• 2,5 × FILTRO DE OLEO MOTOR: R$ 48,90 = R$ 122,25", "", "*Total: R$ 171,15*"]
assert "Total" not in app.texto_para_colar(cotados[1:])             # nada com preço: não diz que o total é zero
assert (app.reais(8.325), app.reais(1234.5)) == ("R$ 8,33", "R$ 1.234,50")  # meio centavo para cima, como na tela e no Excel
try:
    app.texto_para_colar([])
    assert False, "copiou um orçamento vazio"
except ValueError as e:
    assert "vazio" in str(e), e

# 1b. sem código, acha pelo nome: a IA (falsa aqui) só escolhe entre os parecidos e o preço vem sempre do estoque
demo, tmp = app.CFG["estoque_csv"], Path(tempfile.mkdtemp())
(tmp / "loja.csv").write_text("""codigo;descricao;preco;estoque
1010;TUBO PVC SOLD 50MM 6M;89,90;12
1020;TUBO PVC ESG 50MM 6M;62,90;30
1021;TUBO PVC ESG 100MM 6M;98,00;8
2001;CIMENTO CP II 50KG VOTORAN;38,90;200
2002;CIMENTO CP IV 50KG CAUE;36,50;90
3001;CONTATOR 9A 220V LC1D09M7;189,00;5
3002;CABO FLEX 2,5MM AZUL ROLO 100M;219,00;7
3003;CABO FLEX 25MM AZUL ROLO 100M;980,00;1
4001;FILTRO DE OLEO MOTOR;48,90;12
5001;GRAMPEADOR 26/6;31,00;9
5002;PAPEL A4 75G;29,90;40
6001;CX DAGUA 1000L;449,00;3
6002;AGUA SANIT 1000ML;5,90;60
6003;LA DE ACO 8UN;3,20;80
6005;PAPEL HIG FD 64X30M;89,00;20
7001;;15,00;4
""", encoding="utf-8")
app.CFG["estoque_csv"] = str(tmp / "loja.csv")
enviado, escolher = [], app.escolher

def ia(plano):
    """IA falsa. plano = {nº do item: ([produtos escolhidos], dúvida)}."""
    def escolher(texto):
        enviado.append(texto)
        do_item = lambda n: texto.split(f"Item {n}: ")[1].split("\nItem ")[0]
        return [{"item": n, "duvida": duvida, "opcoes": [int(re.search(r"(\d+)\) " + re.escape(d), do_item(n))[1]) for d in nomes]}
                for n, (nomes, duvida) in plano.items()]
    return escolher

def preencher(itens):
    caminho = app.planilha(itens, "teste")
    ws = load_workbook(caminho).active
    caminho.unlink()
    return [tuple(ws[f"{c}{9 + n}"].value for c in "BCDEF") for n in range(len(itens))]

def orcar(*pedido):
    itens, avisos = app.cotar(list(pedido))
    return preencher(itens), conferir(itens, avisos)

est = app.carregar_estoque()
achar = lambda texto: [c["codigo"] for c in app.parecidos(app.termos_do_pedido(item("", texto)), est, app.indice(est))]
assert achar("tubo soldável 50 mm")[0] == "1010"          # acento, abreviação e medida separada
assert achar("cabos flexíveis 2.5 azuis")[0] == "3002"    # plural e ponto no lugar da vírgula
assert achar("papel higiênico")[0] == "6005"              # abreviação de 3 letras
assert achar("caixa d'água de 1000 litros")[0] == "6001"
assert achar("pvc 220")[0] == "3001"                      # palavra rara no estoque vale mais que palavra comum
assert achar("cimento")[0] == "2002"                      # empate: o nome com menos coisa a mais
assert achar("porta de madeira") == []                    # "de" não conta como palavra do nome

# uma opção e nenhuma dúvida: preenche com o código, o nome e o preço do estoque
app.escolher = ia({1: (["TUBO PVC ESG 50MM 6M"], "")})
linhas, avisos = orcar(item("", "CANO DE ESGOTO 50MM", 3, "TUBO PVC ESGOTO"))
assert linhas == [("1020", "TUBO PVC ESG 50MM 6M", 3, 62.9, 30)], linhas
assert len(avisos) == 1 and "CANO DE ESGOTO 50MM" in avisos[0] and "pelo nome" in avisos[0] and "1020" in avisos[0], avisos

# dúvida: preço em branco, a pergunta e as opções com preço; o que falta resolver vem antes do que foi achado
app.escolher = ia({1: (["TUBO PVC ESG 50MM 6M"], ""), 2: (["CIMENTO CP II 50KG VOTORAN", "CIMENTO CP IV 50KG CAUE"], "CP II ou CP IV?")})
linhas, avisos = orcar(item("", "CANO DE ESGOTO 50MM", 3, "TUBO PVC ESGOTO"), item("", "CIMENTO 50KG", 10))
assert linhas[1] == (None, "CIMENTO 50KG", 10, None, None), linhas
assert avisos == ["CIMENTO 50KG: sem preço. CP II ou CP IV?"
                  "\n• CIMENTO CP II 50KG VOTORAN (cód. 2001, R$ 38,90, estoque 200)"
                  "\n• CIMENTO CP IV 50KG CAUE (cód. 2002, R$ 36,50, estoque 90)",
                  "Achei pelo nome, confira:\n• CANO DE ESGOTO 50MM → TUBO PVC ESG 50MM 6M (cód. 1020, R$ 62,90, estoque 30)"], avisos
# uma opção só, mas com dúvida: continua em branco
app.escolher = ia({1: (["CABO FLEX 2,5MM AZUL ROLO 100M"], "vende por metro?")})
linhas, avisos = orcar(item("", "CABO FLEXIVEL 2,5MM AZUL", 30, unidade="M"))
assert linhas[0][3] is None and "vende por metro?" in avisos[0] and "219,00" in avisos[0], (linhas, avisos)
# no máximo 4 opções por item, senão a lista de conferir vira outro estoque
app.escolher = lambda texto: [{"item": 1, "opcoes": [1, 2, 3, 4, 5, 6], "duvida": "qual?"}]
assert orcar(item("", "TUBO 50MM"))[1][0].count("cód.") == 4
# a IA esqueceu de dizer a dúvida, mas deu duas opções: continua sendo dúvida
app.escolher = ia({1: (["CIMENTO CP II 50KG VOTORAN", "CIMENTO CP IV 50KG CAUE"], "")})
assert orcar(item("", "CIMENTO 50KG", 10))[0] == [(None, "CIMENTO 50KG", 10, None, None)]

# código que não está no estoque nunca vira preço de outra peça, mesmo com a IA sem dúvida; só aparece como parecido
app.escolher = ia({1: (["FILTRO DE OLEO MOTOR"], "")})
linhas, avisos = orcar(item("FLT-9999", "FILTRO DE OLEO MOTOR", 2))
assert linhas == [("FLT-9999", "FILTRO DE OLEO MOTOR", 2, None, None)], linhas
assert avisos == ["FLT-9999: não achei no estoque. Seria este?\n• FILTRO DE OLEO MOTOR (cód. 4001, R$ 48,90, estoque 12)"], avisos
# a não ser que o código pedido esteja escrito no nome do produto (loja com código interno próprio)
app.escolher = ia({1: (["CONTATOR 9A 220V LC1D09M7"], "")})
linhas, avisos = orcar(item("LC1D09", "CONTATOR 9A", 10))
assert linhas == [("LC1D09", "CONTATOR 9A 220V LC1D09M7", 10, 189, 5)] and "3001" in avisos[0], (linhas, avisos)

# resposta inválida da IA (número que não existe ou que é de outro item) não vira preço
app.escolher = lambda texto: [{"item": 1, "opcoes": [999], "duvida": ""}, {"item": 2, "opcoes": [1], "duvida": ""}, {"item": 77, "opcoes": [1], "duvida": ""}]
linhas, avisos = orcar(item("", "CIMENTO 50KG"), item("", "CONTATOR 9A"))
assert [l[3] for l in linhas] == [None, None] and avisos == ["CIMENTO 50KG: não achei no estoque", "CONTATOR 9A: não achei no estoque"], avisos

# código igual com nome de outra coisa pode ser o número interno do cliente: não põe o preço, a IA confere junto com os parecidos
app.escolher = ia({1: (["PAPEL A4 75G"], "")})
linhas, avisos = orcar(item("5001", "PAPEL A4", 10))
assert linhas == [("5001", "PAPEL A4", 10, None, None)], linhas
assert avisos == ["5001: o código bate, mas o nome não. Qual destes?\n• PAPEL A4 75G (cód. 5002, R$ 29,90, estoque 40)"
                  "\n• GRAMPEADOR 26/6 (cód. 5001, R$ 31,00, estoque 9)"], avisos
app.escolher = ia({1: (["PAPEL A4 75G", "GRAMPEADOR 26/6"], "qual?")})
assert [o["codigo"] for o in app.cotar([item("5001", "PAPEL A4")])[0][0]["opcoes"]] == ["5002", "5001"]  # sem repetir opção
app.escolher = lambda texto: [{"item": 1, "opcoes": [1, 1], "duvida": ""}]                               # nem se a IA repetir
assert orcar(item("", "CONTATOR 9A"))[0][0][3] == 189
app.escolher = ia({})
linhas, avisos = orcar(item("1020", "MANGUEIRA 50MM"))
assert linhas[0][3] is None  # ter só a medida igual não basta
assert avisos == ["1020: o código bate, mas o nome não. Seria este?\n• TUBO PVC ESG 50MM 6M (cód. 1020, R$ 62,90, estoque 30)"], avisos
assert enviado[-1].count("TUBO PVC ESG 50MM 6M") == 1          # produto do código e parecido ao mesmo tempo: vai uma vez só
app.escolher = ia({1: (["LA DE ACO 8UN"], "")})                # nome bem diferente, mas a IA confirma o produto do código
assert orcar(item("6003", "BOMBRIL", 2))[0] == [("6003", "LA DE ACO 8UN", 2, 3.2, 80)]

# no site, a dúvida vai com as opções separadas e o vendedor toca na certa
app.escolher = ia({2: (["CIMENTO CP II 50KG VOTORAN", "CIMENTO CP IV 50KG CAUE"], "CP II ou CP IV?"), 3: (["FILTRO DE OLEO MOTOR"], "")})
cotados, avisos = app.cotar([item("1020", "CANO DE ESGOTO", 3), item("", "CIMENTO 50KG", 10), item("FLT-9999", "FILTRO DE OLEO MOTOR", 2), item("", "PARAFUSO M8")])
assert avisos == [] and [i["produto"] for i in cotados] == ["1020", None, None, None], (cotados, avisos)
assert [i["duvida"] for i in cotados] == ["", "CP II ou CP IV?", "não achei no estoque. Seria este?", "não achei no estoque"], cotados
assert [[(o["codigo"], o["valor"]) for o in i["opcoes"]] for i in cotados] == [[], [("2001", 38.9), ("2002", 36.5)], [("4001", 48.9)], []], cotados
# a tabela da tela mostra o pedido inteiro: o que foi achado pelo código não tem opções, mas também vai com nome, preço e estoque
assert [i["cadastro"] and [i["cadastro"][k] for k in ("codigo", "descricao", "valor", "saldo")] for i in cotados] == [["1020", "TUBO PVC ESG 50MM 6M", 62.9, 30], None, None, None], cotados
assert [o["saldo"] for o in cotados[1]["opcoes"]] == [200, 90], cotados

def tocar(produtos, **mais):
    """O pedido vai ao navegador e volta com o que o vendedor tocou: {posição do item: código do produto}."""
    itens = json.loads(json.dumps(cotados))
    for n, codigo in produtos.items():
        itens[n].update(produto=codigo, **mais)
    return preencher(itens)

assert tocar({}) == [("1020", "TUBO PVC ESG 50MM 6M", 3, 62.9, 30), (None, "CIMENTO 50KG", 10, None, None),
                     ("FLT-9999", "FILTRO DE OLEO MOTOR", 2, None, None), (None, "PARAFUSO M8", 1, None, None)]  # sem tocar: em branco
linhas = tocar({1: "2002", 2: "4001"})
assert linhas[1] == ("2002", "CIMENTO CP IV 50KG CAUE", 10, 36.5, 90), linhas
assert linhas[2] == ("4001", "FILTRO DE OLEO MOTOR", 2, 48.9, 12), linhas  # o código da planilha é o do produto vendido, não o que não existe
assert tocar({1: "2001"}, quantidade="2.5")[1][2] == 2.5                    # pediu metro, vende rolo: a quantidade é corrigida na tela
mentira = [{"codigo": "2001", "descricao": "X", "preco": "1,00", "estoque": "1", "valor": 1}]
assert tocar({1: "2001"}, opcoes=mentira)[1] == ("2001", "CIMENTO CP II 50KG VOTORAN", 10, 38.9, 200)  # preço do navegador não vale
try:
    tocar({1: "8888"})
    assert False, "produto que saiu do estoque virou linha sem preço, sem ninguém saber"
except ValueError as e:
    assert "8888" in str(e), e

# achado pelo nome: já vem com o produto, e o vendedor pode trocar por um parecido com o mesmo toque
app.escolher = ia({1: (["TUBO PVC ESG 50MM 6M"], "")})
cotados, avisos = app.cotar([item("", "CANO DE ESGOTO 50MM", 3, "TUBO PVC ESGOTO"), item("", "TUBO 50MM")])
assert (cotados[0]["produto"], cotados[0]["duvida"], avisos) == ("1020", "", []), (cotados, avisos)  # no site é um cartão, não um aviso
assert [o["codigo"] for o in cotados[0]["opcoes"]] == ["1020", "1021", "1010"], cotados  # o achado primeiro; igual só na medida (CIMENTO 50KG) não entra
assert tocar({})[0] == ("1020", "TUBO PVC ESG 50MM 6M", 3, 62.9, 30)
assert tocar({0: "1010"}, quantidade=2)[0] == ("1010", "TUBO PVC SOLD 50MM 6M", 2, 89.9, 12)
assert tocar({0: None})[0] == (None, "CANO DE ESGOTO 50MM", 3, None, None)
# a IA respondeu duas vezes o mesmo item: vale a primeira certeza, sem misturar as opções
app.escolher = lambda texto: [{"item": 1, "opcoes": [2], "duvida": ""}, {"item": 1, "opcoes": [1], "duvida": "qual?"}]
repetido = app.cotar([item("", "CIMENTO 50KG")])[0][0]
assert (repetido["produto"], repetido["duvida"], repetido["opcoes"][0]["codigo"]) == ("2001", "", "2001"), repetido

# o que o vendedor escolhe vale para o próximo pedido igual
def pedir(*itens, correcoes={}, toques={}, quantidades={}):
    """Um pedido pelo site. Devolve os itens como chegaram à tela; depois o vendedor corrige {posição: texto}, toca em {posição: produto} e baixa."""
    na_tela = app.cotar(list(itens))[0]
    volta = json.loads(json.dumps(na_tela))
    for n, texto in correcoes.items():
        volta[n].update(app.corrigir(texto))
    for n, codigo in toques.items():
        volta[n].update(produto=codigo, tocado=True)
    for n, quantidade in quantidades.items():
        volta[n]["quantidade"] = quantidade
    app.lembrar(volta)
    return na_tela

def veio(i):
    return i["produto"], i["lembrado"], i["duvida"]

def cano(texto="CANO DE ESGOTO 50MM", quantidade=3, unidade=""):
    return item("", texto, quantidade, "TUBO PVC ESGOTO", unidade)

codigos = lambda i: [o["codigo"] for o in i["opcoes"]]

# achado pelo nome e trocado: da próxima vez já vem trocado, sem gastar a segunda pergunta à IA
app.escolher = ia({1: (["TUBO PVC ESG 50MM 6M"], "")})
pedir(cano())
assert veio(pedir(cano(), toques={0: "1010"})[0]) == ("1020", None, "")          # só baixar, sem trocar, não ensina nada
enviado.clear()
de_novo = pedir(cano("Cano esgoto 50 mm", 7))[0]                                 # escrito de outro jeito, é o mesmo pedido
assert veio(de_novo) == ("1010", "1010", "") and enviado == [], (de_novo, enviado)
assert codigos(de_novo) == ["1010", "1020", "1021"], de_novo                     # e continua dando para trocar
assert app.em_texto([de_novo]) == ["Achei pelo nome, confira:\n• Cano esgoto 50 mm → TUBO PVC SOLD 50MM 6M (cód. 1010, R$ 89,90, estoque 12), escolhido da última vez"]
pedir(cano(), toques={0: "1021"})
assert veio(pedir(cano())[0]) == ("1021", "1021", "")                            # trocou de novo: vale a última
pedir(cano(), toques={0: None})
assert veio(pedir(cano())[0]) == ("1020", None, "")                              # deixou sem preço: esquece
# o mesmo pedido baixado mais de uma vez: vale o que ficou por último, inclusive voltar ao que tinha vindo
volta = json.loads(json.dumps(app.cotar([cano("CANO 50MM")])[0]))
for codigo in ("1010", "1021", "1020"):
    volta[0].update(produto=codigo, tocado=True)
    app.lembrar(volta)
assert veio(pedir(cano("CANO 50MM"))[0]) == ("1020", "1020", "")
# só vai para a IA o que ela ainda precisa responder
app.escolher = ia({2: (["CONTATOR 9A 220V LC1D09M7"], "")})
enviado.clear()
assert [i["produto"] for i in pedir(cano("CANO 50MM"), item("", "CONTATOR 9A"))] == ["1020", "3001"]
assert len(enviado) == 1 and "Item 2: " in enviado[0] and "Item 1: " not in enviado[0], enviado

# a resposta de um cliente não vale para o outro: a pergunta é feita de novo, sem preço, com a última escolha em primeiro
cimento, pergunta = item("", "CIMENTO 50KG", 10), "CP II ou CP IV?"
app.escolher = ia({1: (["CIMENTO CP II 50KG VOTORAN", "CIMENTO CP IV 50KG CAUE"], pergunta)})
assert veio(pedir(cimento, toques={0: "2002"})[0]) == (None, None, pergunta)
de_novo = pedir(cimento)[0]
assert veio(de_novo) == (None, "2002", pergunta) and codigos(de_novo) == ["2002", "2001"], de_novo
assert app.em_texto([de_novo]) == ["CIMENTO 50KG: sem preço. CP II ou CP IV?\n• CIMENTO CP IV 50KG CAUE (cód. 2002, R$ 36,50, estoque 90), escolhido da última vez"
                                   "\n• CIMENTO CP II 50KG VOTORAN (cód. 2001, R$ 38,90, estoque 200)"]
app.escolher = ia({1: (["CIMENTO CP II 50KG VOTORAN"], "")})                      # desta vez a IA tem certeza, mas de outro: pergunta
de_novo = pedir(cimento)[0]
assert veio(de_novo) == (None, "2002", "Qual destes?") and codigos(de_novo) == ["2002", "2001"], de_novo
app.escolher = ia({1: (["CIMENTO CP IV 50KG CAUE"], "")})                         # certeza do mesmo: vem pronto...
assert veio(pedir(cimento, toques={0: "2002"})[0]) == ("2002", "2002", "")
app.escolher = ia({1: ([], "")})                                                  # ...mas só desta vez, e se ela não achar nada a última continua à mão
assert veio(pedir(cimento)[0]) == (None, "2002", "Seria este?")
assert veio(pedir(cimento, toques={0: None})[0])[1] == "2002" and veio(pedir(cimento)[0])[1] is None

# código que não está no cadastro: confirmado uma vez, o mesmo código com o mesmo nome já vem com o produto
app.escolher = ia({1: (["FILTRO DE OLEO MOTOR"], "")})
assert veio(pedir(item("FLT-9999", "FILTRO DE OLEO"), toques={0: "4001"})[0]) == (None, None, "não achei no estoque. Seria este?")
enviado.clear()
assert veio(pedir(item("flt 9999", "FILTRO OLEO"))[0]) == ("4001", "4001", "") and enviado == [], enviado
assert veio(pedir(item("FLT-9999", "FILTRO DE AR"))[0])[:2] == (None, None)      # o número interno de outro cliente pode ser outra peça
app.escolher = ia({1: (["FILTRO DE OLEO MOTOR"], "Longo ou curto?")})             # com código também, se a IA perguntou, pergunta de novo
pedir(item("FLT-7777", "FILTRO DE OLEO"), toques={0: "4001"})
assert veio(pedir(item("FLT-7777", "FILTRO DE OLEO"))[0]) == (None, "4001", "não achei no estoque. Longo ou curto?")

# quantidade corrigida é sinal de outra unidade (galão, litro) e a conta muda a cada pedido: o produto não vem pronto
app.escolher = ia({1: (["TUBO PVC ESG 50MM 6M"], "")})
pedir(cano("CANO PRETO 50MM"), toques={0: "1010"}, quantidades={0: 18})
assert veio(pedir(cano("CANO PRETO 50MM"), toques={0: "1010"})[0]) == ("1020", None, "")
assert veio(pedir(cano("CANO PRETO 50MM"), quantidades={0: 18})[0]) == ("1010", "1010", "")
assert veio(pedir(cano("CANO PRETO 50MM"))[0]) == ("1020", None, "")
app.escolher = ia({1: (["CIMENTO CP II 50KG VOTORAN"], "São 20 sacos?")})         # com pergunta pode lembrar, porque ela é feita de novo
pedir(item("", "CIMENTO", 1, "", "PALETE"), toques={0: "2001"}, quantidades={0: 20})
assert veio(pedir(item("", "CIMENTO", 1, "", "PALETE"))[0]) == (None, "2001", "São 20 sacos?")
# pedido por barra não responde o pedido por metro
app.escolher = ia({1: (["TUBO PVC ESG 50MM 6M"], "")})
barra = cano("CANO BRANCO 50MM", unidade="BARRA")
pedir(barra, toques={0: "1010"})
assert [veio(pedir({**barra, "unidade": u})[0])[0] for u in ("BARRA", "M", "")] == ["1010", "1020", "1020"]

# preço sempre do estoque de hoje; produto que saiu, código que passou para outro produto ou arquivo estragado: pergunta de novo
loja, linha = (tmp / "loja.csv").read_text(encoding="utf-8"), "1010;TUBO PVC SOLD 50MM 6M;89,90;12\n"
for nova, produto in ((linha.replace("89,90", "95,00"), "1010"), ("", "1020"), ("1010;REGISTRO ESFERA 50MM;89,90;12\n", "1020")):
    (tmp / "loja.csv").write_text(loja.replace(linha, nova), encoding="utf-8")
    de_novo = pedir(barra)[0]
    assert de_novo["produto"] == produto and de_novo["opcoes"][0]["valor"] == {"1010": 95.0, "1020": 62.9}[produto], (nova, de_novo)
(tmp / "loja.csv").write_text(loja, encoding="utf-8")
assert veio(pedir(barra)[0]) == ("1010", "1010", "")
app.arquivo_escolhas().write_text('{"cano', encoding="utf-8")
assert veio(pedir(barra)[0]) == ("1020", None, "")
app.arquivo_escolhas().unlink()

# pedidos que só parecem iguais
igual = lambda a, b: app.chave_escolha(item("", a)) == app.chave_escolha(item("", b))
assert igual("FILTRO DE ÓLEO", "filtro oleo") and igual("CORREIA POLY-V", "Correia Poly V") and igual("JOELHO ½", "JOELHO 1/2")
assert not igual("JOELHO ½", "JOELHO 12") and not igual("CURVA 90 50MM", "CURVA 50 90MM") and not igual("TORNEIRA COM BICO", "TORNEIRA SEM BICO")
assert igual("CABO 2,5MM", "cabo 2.5 mm") and not igual("SOQUETE E10", "SOQUETE 10") and not igual("LENTE +2,00", "LENTE -2,00")
assert app.termos("SOQUETE E10 +2") == {"soquete", "soqu*", "10", "2"}            # na busca por parecidos, "e" e sinal continuam de fora
app.escolher = ia({1: (["FILTRO DE OLEO MOTOR"], "")})
pedir(item("", "滤清器", 1, "FILTRO DE OLEO"), toques={0: "4001"})                 # nome que o programa não sabe ler: não guarda
assert pedir(item("", "机油", 1, "FILTRO DE OLEO"))[0]["lembrado"] is None        # senão valeria para qualquer outro nome desses

# corrigir na tela: o vendedor digita o código ou o nome, e quem escolhe o produto é ele, sem gastar IA
app.escolher, escolhido = None, lambda c: (c["produto"], c["tocado"], c["duvida"])
certo = app.corrigir(" 10-20 ")
assert escolhido(certo) == ("1020", True, "") and codigos(certo)[0] == "1020" and certo["opcoes"][0]["valor"] == 62.9, certo
achou = app.corrigir("tubo esgoto 100")
assert escolhido(achou) == (None, False, "É algum destes?") and codigos(achou)[0] == "1021", achou
assert codigos(app.corrigir("26/6")) == ["5001"]                                  # número que está no nome também acha
assert app.corrigir("porta")["opcoes"] == [] and app.corrigir("porta")["duvida"] == "não achei no estoque"

def corrigido(texto, **mais):
    """Um item lido errado ("LC1D09 CANO PRETO") que volta da tela corrigido."""
    app.escolher = ia({})
    return {**json.loads(json.dumps(app.cotar([item("LC1D09", "CANO PRETO", 2)])[0][0])), **app.corrigir(texto), **mais}

assert preencher([corrigido("1020"), corrigido("tubo esgoto", produto="1021", tocado=True), corrigido("porta de madeira")]) == [
    ("1020", "TUBO PVC ESG 50MM 6M", 2, 62.9, 30), ("1021", "TUBO PVC ESG 100MM 6M", 2, 98, 8),
    (None, "porta de madeira", 2, None, None)]                                    # sem produto, vai o que ele digitou; o código era do que foi lido errado
# o que foi corrigido é lembrado, mas só como pergunta: pode ter sido a leitura que errou, e não o nome que a loja usa
durepox = item("", "DUREPOX")
pedir(durepox, correcoes={0: "la de aço"}, toques={0: "6003"})
assert veio(pedir(durepox)[0]) == (None, "6003", "Seria este?")
app.escolher = ia({1: (["TUBO PVC ESG 50MM 6M"], "")})
assert veio(pedir(cano("CANO CINZA 50MM"), correcoes={0: "1021"})[0]) == ("1020", None, "")
assert veio(pedir(cano("CANO CINZA 50MM"))[0]) == (None, "1021", "Qual destes?")  # nem com a IA certa de outro: pergunta
# item acrescentado na tela: sem o que o cliente escreveu, não há o que lembrar
app.lembrar([{**item("", "", 1), "pedida": 1, **app.corrigir("1020")}])
assert "|" not in app.carregar_escolhas() and "" not in app.carregar_escolhas()
app.arquivo_escolhas().unlink()
# acrescentou mais do que cabe no modelo: avisa, em vez de deixar o último de fora sem ninguém saber
try:
    preencher([corrigido("1020")] * 33)
    assert False, "o item 33 ficou fora da planilha sem aviso"
except ValueError as e:
    assert "32" in str(e) and "33" in str(e), e

# texto do cliente que começa com "=" não vira fórmula no Excel do vendedor
app.escolher = ia({})
caminho = app.planilha(app.cotar([item("=1+1", "=HYPERLINK(1)")])[0], "teste")
ws = load_workbook(caminho).active
caminho.unlink()
assert (ws["B9"].value, ws["B9"].data_type, ws["C9"].data_type) == ("=1+1", "s", "s"), (ws["B9"].data_type, ws["C9"].data_type)

# tudo achado pelo código: não gasta a segunda consulta
enviado.clear()
linhas, avisos = orcar(item("2001", "CIMENTO CP II", 5), item("1020", "CANO DE ESGOTO", 3), item("7001", "MANGUEIRA"), item("5001", ""))
assert [l[3] for l in linhas] == [38.9, 62.9, 15, 31] and avisos == enviado == [], (linhas, avisos, enviado)

# a IA recebe o pedido, a unidade e só os itens que cabem no modelo; sem preço, para não influenciar a escolha
app.escolher = ia({})
orcar(item("2001", "CIMENTO CP II"), item("", "CABO FLEXIVEL 2,5MM AZUL", 30, unidade="M"), *[item("", f"CABO {n}") for n in range(40)])
assert "CABO FLEXIVEL 2,5MM AZUL" in enviado[0] and "30 M" in enviado[0] and "CABO 29" in enviado[0] and "CABO 30" not in enviado[0], enviado[0][-300:]
assert "219" not in enviado[0] and "CIMENTO CP II\n" not in enviado[0]

# a segunda consulta falhou: o orçamento sai assim mesmo e o vendedor fica sabendo
for erro in (ValueError("resposta cortada"), app.anthropic.AnthropicError("sem internet")):
    def fora_do_ar(texto):
        raise erro
    app.escolher = fora_do_ar
    linhas, avisos = orcar(item("2001", "CIMENTO CP II", 5), item("", "CONTATOR 9A"))
    assert linhas[0][3] == 38.9 and linhas[1][3] is None and "não consegui procurar pelo nome" in " ".join(avisos), avisos
app.CFG["estoque_csv"] = demo
shutil.rmtree(tmp)

# 1c. as duas perguntas ao Claude, pela biblioteca de verdade, respondidas por um servidor falso neste PC
class ClaudeFalso(BaseHTTPRequestHandler):
    perguntas = []
    def do_POST(self):
        self.perguntas.append(json.loads(self.rfile.read(int(self.headers["Content-Length"]))))
        corpo = json.dumps({"id": "m", "type": "message", "role": "assistant", "model": "claude-opus-5-5", "stop_reason": self.fim,
                            "stop_sequence": None, "content": [{"type": "text", "text": json.dumps(self.resposta)}],
                            "usage": {"input_tokens": 1, "output_tokens": 1}}).encode()
        self.send_response(200)
        self.send_header("Content-Type", "application/json")
        self.send_header("Content-Length", str(len(corpo)))
        self.end_headers()
        self.wfile.write(corpo)
    def log_message(self, *a):
        pass

falso = ThreadingHTTPServer(("127.0.0.1", 0), ClaudeFalso)
threading.Thread(target=falso.serve_forever, daemon=True).start()
os.environ.update(ANTHROPIC_API_KEY="teste", ANTHROPIC_BASE_URL=f"http://127.0.0.1:{falso.server_port}")
ClaudeFalso.fim, ClaudeFalso.resposta = "end_turn", {"itens": itens, "observacao": ""}
assert app.extrair_itens([{"type": "text", "text": "2 filtros"}])["itens"] == itens
ClaudeFalso.resposta = {"escolhas": [{"item": 1, "opcoes": [1], "duvida": ""}]}
assert escolher("Item 1: CANO") == [{"item": 1, "opcoes": [1], "duvida": ""}]
ler, nome = ClaudeFalso.perguntas
assert ler["system"] == app.PROMPT and "busca" in json.dumps(ler["output_config"]) and "2 filtros" in json.dumps(ler["messages"])
assert nome["system"] == app.PROMPT_ESCOLHA and "opcoes" in json.dumps(nome["output_config"]) and "Item 1: CANO" in json.dumps(nome["messages"])
ClaudeFalso.fim = "max_tokens"                            # resposta cortada: melhor avisar do que orçar pela metade
try:
    app.extrair_itens([{"type": "text", "text": "lista enorme"}])
    assert False, "aceitou resposta cortada"
except ValueError as e:
    assert "em partes" in str(e), e
falso.shutdown()
del os.environ["ANTHROPIC_API_KEY"], os.environ["ANTHROPIC_BASE_URL"]

# 1d. WhatsApp: a conversa com a Meta (falsa aqui: guarda o que recebe e responde como a documentação deles, lida em 24/12/2026)
class MetaFalsa(BaseHTTPRequestHandler):
    mensagens, arquivos, recusa = [], [], None
    def _responder(self, status, corpo):
        self.send_response(status); self.end_headers(); self.wfile.write(corpo)
    def _pedido(self):
        """O caminho depois da versão; None se a Meta recusaria."""
        if self.headers["Authorization"] == "Bearer token-meta" and not self.recusa:
            return self.path.split("/", 2)[2]
        self._responder(400, json.dumps({"error": self.recusa or {"message": "Invalid OAuth access token.", "code": 190}}).encode())
    def do_GET(self):                                     # arquivo do vendedor: primeiro o endereço, depois o arquivo
        caminho = self._pedido()
        if caminho == "audio1":
            self._responder(200, json.dumps({"id": "audio1", "url": f"http://127.0.0.1:{self.server.server_port}/baixar/arquivo"}).encode())
        elif caminho == "arquivo":
            self._responder(200, b"ogg")
    def do_POST(self):
        corpo, caminho = self.rfile.read(int(self.headers["Content-Length"])), self._pedido()
        if caminho == "106540352242922/media":
            self.arquivos.append(corpo); self._responder(200, b'{"id": "midia1"}')
        elif caminho == "106540352242922/messages":
            self.mensagens.append(json.loads(corpo)); self._responder(200, b'{"messages": [{"id": "wamid.1"}]}')
    def log_message(self, *a):
        pass

meta = ThreadingHTTPServer(("127.0.0.1", 0), MetaFalsa)
threading.Thread(target=meta.serve_forever, daemon=True).start()
app.GRAPH = app.GRAPH.replace("https://graph.facebook.com", f"http://127.0.0.1:{meta.server_port}")
os.environ.update(WHATSAPP_TOKEN="token-meta", WHATSAPP_PHONE_ID="106540352242922")
del os.environ["DRY_RUN"]
mandadas, OCULTO = MetaFalsa.mensagens, "BR.13491208655302741918"

# aviso comprido vai em mais de uma mensagem (a Meta recusa texto com mais de 4096 letras)
comprido = "Conferir:\n- " + "\n- ".join(f"ITEM {n}: " + "opção " * 30 for n in range(60))
app.enviar_texto("5511999990000", comprido)
app.enviar_texto("5511999990000", "curto")
textos = [m["text"]["body"] for m in mandadas]
assert len(textos) > 2 and max(map(len, textos)) <= 4096 and textos[-1] == "curto", [len(t) for t in textos]
assert "".join(textos[:-1]).split() == comprido.split()  # nada se perde

# telefone vai com o + (sem ele a Meta pode pôr outro 55 na frente); quem esconde o telefone tem um código no lugar, em outro campo
planilha_falsa = Path(pasta) / "Orcamento.xlsx"
planilha_falsa.write_bytes(b"conteudo da planilha")
for para, endereco in ("5511999990000", {"to": "+5511999990000"}), (OCULTO, {"recipient": OCULTO}):
    app.enviar_texto(para, "oi")
    assert mandadas[-1] == {"messaging_product": "whatsapp", **endereco, "type": "text", "text": {"body": "oi"}}, mandadas[-1]
    app.enviar_documento(para, planilha_falsa, "2 itens.")
    assert mandadas[-1] == {"messaging_product": "whatsapp", **endereco, "type": "document",
                            "document": {"id": "midia1", "filename": "Orcamento.xlsx", "caption": "2 itens."}}, mandadas[-1]
assert b"conteudo da planilha" in MetaFalsa.arquivos[-1] and b'name="messaging_product"\r\n\r\nwhatsapp\r\n' in MetaFalsa.arquivos[-1]
assert app.baixar_midia("audio1") == b"ogg"

# a Meta recusou: o motivo dela aparece no erro (token vencido, número fora da lista de teste...)
MetaFalsa.recusa = {"message": "(#131030) Recipient phone number not in allowed list", "type": "OAuthException", "code": 131030}
try:
    app.enviar_texto("5511999990000", "oi")
    motivo = "não deu erro"
except Exception as e:
    motivo = str(e)
assert "not in allowed list" in motivo, motivo
MetaFalsa.recusa = None
os.environ["DRY_RUN"] = "1"

# a loja de teste: maria é a gerente e joao, o vendedor. "cortesia" é a conta que usa sem pagar
LOJA = contas.criar("Loja do João", "11222333000181", "maria", "maria@loja.com", "senha-da-maria", cortesia=True)
contas.por_vendedor(LOJA, "joao", "joao@loja.com", "senha-do-joao", 3)
da_loja = contas.DADOS / LOJA
shutil.copy(app.CFG["estoque_csv"], da_loja / "estoque.csv")

def celular(**numeros):
    """Os números de onde cada um encaminha pedidos."""
    contas.mudar(LOJA, lambda conta: [conta["usuarios"][f"{nome}@loja.com"].update(celular=n) for nome, n in numeros.items()])

def processar(msg, nome="joao"):
    app.processar(msg, *contas.achar(f"{nome}@loja.com"))

celular(joao="5511999990000")
contas.atender(contas.achar("joao@loja.com")[0])                   # daqui em diante, o que for chamado direto é desta loja

# 2. webhook: verificação, assinatura, número autorizado
app.extrair_itens = lambda blocos: {"itens": itens[:1], "observacao": ""}
srv = ThreadingHTTPServer(("127.0.0.1", 0), app.Servidor)
threading.Thread(target=srv.serve_forever, daemon=True).start()
url = f"http://127.0.0.1:{srv.server_port}/"

def post(payload, segredo="segredo"):
    corpo = json.dumps(payload).encode()
    sig = "sha256=" + hmac.new(segredo.encode(), corpo, hashlib.sha256).hexdigest()
    req = urllib.request.Request(url, data=corpo, headers={"X-Hub-Signature-256": sig})
    try:
        return urllib.request.urlopen(req).status
    except urllib.error.HTTPError as e:
        return e.code

assert urllib.request.urlopen(url + "?hub.mode=subscribe&hub.verify_token=verif&hub.challenge=42").read() == b"42"
try:
    urllib.request.urlopen(url + "?hub.mode=subscribe&hub.verify_token=errado&hub.challenge=42")
    raise AssertionError("aceitou verify_token errado")
except urllib.error.HTTPError as e:
    assert e.code == 403

def mensagem(de, mid, codigo="BR.1", texto="2 filtro FLT-1001", **perfil):
    """de vazio: quem tem nome de usuário no WhatsApp pode vir sem o telefone, só com o código."""
    return {"entry": [{"changes": [{"value": {"contacts": [{"profile": perfil, "user_id": codigo, **({"wa_id": de} if de else {})}], "messages": [
        {"id": mid, **({"from": de} if de else {}), "from_user_id": codigo, "type": "text", "text": {"body": texto}}]}}]}]}

saida = da_loja / "saida"
antes = set()
assert post(mensagem("5511999990000", "a1"), segredo="falso") == 403
assert post(mensagem("5500000000000", "a2")) == 200          # número não autorizado: ignora
assert post(mensagem("5511999990000", "a3")) == 200
assert post(mensagem("5511999990000", "a3")) == 200          # reenvio da Meta: não duplica
time.sleep(1)
novos = set(saida.glob("*.xlsx")) - antes
assert len(novos) == 1, novos

# o caminho inteiro, com a Meta falsa: a mensagem entra e a planilha volta para quem mandou
def esperar(pronto):
    """O servidor responde à Meta antes de trabalhar."""
    fim = time.time() + 5
    while not pronto() and time.time() < fim:
        time.sleep(0.02)
    return pronto()

def voltou_para(**endereco):
    return esperar(lambda: any(m["type"] == "document" and endereco.items() <= m.items() for m in mandadas))

def registro(payload, trecho):
    """O que o servidor escreveu no registro ao receber o aviso."""
    with contextlib.redirect_stdout(io.StringIO()) as saiu:
        assert post(payload) == 200
        esperar(lambda: trecho in saiu.getvalue())
    return saiu.getvalue()

del os.environ["DRY_RUN"]
mandadas.clear()
assert OCULTO in registro(mensagem("", "b1", OCULTO), OCULTO) and not mandadas  # não é de nenhuma loja: não responde, mas diz o que pôr na conta
celular(joao=OCULTO)
assert post(mensagem("", "b2", OCULTO)) == 200 and voltou_para(recipient=OCULTO), mandadas
celular(joao="5541988887777", maria="551133334444")
assert post(mensagem("554188887777", "b3")) == 200 and voltou_para(to="+5541988887777"), mandadas  # o WhatsApp pode mandar o celular sem o 9
assert post(mensagem("551133334444", "b4")) == 200 and voltou_para(to="+551133334444"), mandadas   # telefone fixo não ganha 9
def situacao(status, **extra):
    return {"entry": [{"changes": [{"value": {"statuses": [{"id": "wamid.1", "status": status, "recipient_id": "5511999990000", **extra}]}}]}]}
sem_cartao = [{"code": 131042, "title": "Business eligibility payment issue"}]
assert "131042" in registro(situacao("failed", errors=sem_cartao), "131042")  # aceita e não entregue: o motivo fica no registro
meta.shutdown(); meta.server_close()
os.environ["DRY_RUN"] = "1"

# 2b. site: apresentação aberta, login, página, orçamento por texto, estoque só para gerente
sessoes = {nome: f"sessao={contas.entrar(f'{nome}@loja.com', senha)}" for nome, senha in (("joao", "senha-do-joao"), ("maria", "senha-da-maria"))}

def site(rota, corpo=None, login="joao", tipo="text/plain; charset=utf-8"):
    """login: o nome de quem está com a sessão aberta, ou o cookie dela."""
    h = {"Content-Type": tipo}
    if login:
        h["Cookie"] = "outro=1; " + sessoes.get(login, login)
    req = urllib.request.Request(url.rstrip("/") + rota, data=corpo, headers=h)
    try:
        r = urllib.request.urlopen(req)
        return r.status, r.headers, r.read()
    except urllib.error.HTTPError as e:
        return e.code, e.headers, e.read()

st, _, html = site("/", login=None)                                # quem visita vê a apresentação, com o botão para o vendedor entrar
assert st == 200 and "O orçamento sai pronto".encode() in html and b'href="/entrar"' in html, st
ramos = [re.findall(r, html.decode(), re.M) for r in (r'name="ramo" value="(\w+)"', r'data-ramo="(\w+)"', r"^ +(\w+): \[\[")]
assert len(ramos[0]) == 7 and ramos[0] == ramos[1] == ramos[2], ramos  # cada ramo da entrada tem o botão, a mensagem do cliente e o orçamento de exemplo
st, h, logo = site("/marca/logo.svg", login=None)
assert st == 200 and h["Content-Type"] == "image/svg+xml" and logo.startswith(b"<svg"), st
for rota in ("/config.json", "/app.py", "/pagina.html", "/demo/estoque.csv", "/layouts/b-documento.html", "/marca/../../config.json", "/marca/"):
    assert site(rota, login=None)[0] == site(rota)[0] == 404, rota  # o resto da pasta não sai nem com senha
st, _, html = site("/entrar", login=None)
assert st == 401 and b'type="password"' in html and "Gerar orçamento".encode() not in html, st  # sem sessão, a tela de entrar
st, _, html = site("/entrar")
assert st == 200 and "Gerar orçamento".encode() in html
antes = set(saida.glob("*.xlsx"))
st, _, corpo = site("/orcamento", "2 filtro FLT-1001".encode())
pedido = json.loads(corpo)
assert st == 200 and pedido["avisos"] == [] and [i["produto"] for i in pedido["itens"]] == ["FLT-1001"], (st, pedido)
assert not set(saida.glob("*.xlsx")) - antes                       # a planilha só sai quando o vendedor pede
st, h, xlsx = site("/planilha", json.dumps(pedido["itens"]).encode(), tipo="application/json")
assert st == 200 and xlsx[:2] == b"PK" and "_joao_" in h["Content-Disposition"], (st, xlsx[:200])
assert load_workbook(io.BytesIO(xlsx)).active["E9"].value == 48.9
# o que foi escolhido na tela já vale no pedido seguinte; e se não der para guardar, a planilha sai assim mesmo
ler, app.extrair_itens = app.extrair_itens, lambda blocos: {"itens": [item("", "CORREIA POLY-V")], "observacao": ""}
app.escolher = ia({1: (["CORREIA POLY-V DO MOTOR"], "")})
chegou = lambda: json.loads(site("/orcamento", b"correia")[2])["itens"]
trocado = json.dumps([{**chegou()[0], "produto": "CRR-2040", "tocado": True}]).encode()
lembrar, app.lembrar = app.lembrar, lambda itens: open(app.BASE)   # erro de disco
st, _, xlsx = site("/planilha", trocado)
assert st == 200 and xlsx[:2] == b"PK" and chegou()[0]["produto"] == "TRK-0110", (st, xlsx[:200])
app.lembrar = lembrar
for rota in "/planilha", "/texto":                                 # baixar ou copiar: os dois ensinam
    assert site(rota, trocado)[0] == 200 and veio(chegou()[0]) == ("CRR-2040", "CRR-2040", ""), rota
    app.arquivo_escolhas().unlink()
app.extrair_itens = ler
assert site("/planilha", b"[]", login=None)[0] == site("/corrigir", b"filtro", login=None)[0] == 401
st, _, corpo = site("/corrigir", "correia poly-v".encode())         # corrigir um item: os produtos parecidos, na hora
assert st == 200 and codigos(json.loads(corpo))[0] == "TRK-0110", (st, corpo)
assert site("/corrigir", b"\xff\xfe")[0] == 422
st, _, msg = site("/planilha", json.dumps([{**pedido["itens"][0], "produto": "SUMIU"}]).encode())
assert st == 422 and "SUMIU" in msg.decode(), msg
assert site("/planilha", b"isto nao e um pedido")[0] == 422
ler, app.extrair_itens = app.extrair_itens, lambda blocos: {"itens": [], "observacao": "só um bom dia"}
st, _, msg = site("/orcamento", b"bom dia")
assert st == 422 and "só um bom dia" in msg.decode(), msg
app.extrair_itens = ler
assert site("/orcamento", b"", tipo="image/png")[0] == 422       # nada enviado
st, _, msg = site("/orcamento", b"%PDF", tipo="application/zip")
assert st == 422 and "não suportado" in msg.decode(), msg
assert site("/estoque", b"x", tipo="text/csv")[0] == 403          # joao não é gerente

# 2b2. o WhatsApp que a loja usa com os clientes: a mensagem entra e o orçamento aparece pronto na tela. O programa não responde nada
def fila():
    return json.loads(site("/pedidos")[2])

def abrir(resumo):
    return json.loads(site(f"/pedidos?pedido={resumo['id']}")[2])

lidos, respondidas = [], []
def ler_de_mentira(blocos):
    lidos.append([b["text"] for b in blocos])
    if "caiu" in str(blocos):
        raise RuntimeError("sem internet")
    return {"itens": itens[:1] if "FLT" in str(blocos) else [], "observacao": ""}

guardado = app.extrair_itens, app.enviar_texto, app.enviar_documento
app.extrair_itens, app.PAUSA = ler_de_mentira, 0.3
app.enviar_texto = app.enviar_documento = lambda *a: respondidas.append(a)
def do_cliente(payload, conta=None):
    """O aviso como a Gupshup repassa: sem assinatura, com a senha da loja no fim do endereço."""
    senha = (conta or contas.atual())["whatsapp"]
    return urllib.request.urlopen(urllib.request.Request(f"{url}whatsapp/{senha}", json.dumps(payload).encode())).status

assert site("/pedidos", login=None)[0] == 401 and fila() == []
for mid, texto in ("c1", "Oi, tudo bem? Preciso de"), ("c2", "2 filtro FLT-1001"):
    assert do_cliente(mensagem("554177776666", mid, texto=texto, name="João")) == 200
assert do_cliente(mensagem("5541966665555", "c3", texto="Bom dia! Tudo bem? 👍")) == 200
assert do_cliente(mensagem("5541955554444", "c4", texto="Vocês entregam em Campinas?")) == 200
assert esperar(lambda: fila() and len(lidos) == 2), (fila(), lidos)
time.sleep(0.4)
# mensagens seguidas viram um pedido só; cumprimento nem vai para a IA; conversa sem pedido não aparece
assert sorted(lidos) == [["Oi, tudo bem? Preciso de", "2 filtro FLT-1001"], ["Vocês entregam em Campinas?"]], lidos
p, = fila()                                                         # a lista é só o resumo; os itens vêm quando o vendedor abre
assert (p["nome"], p["numero"], p["feito"], p["itens"], p["duvidas"]) == ("João", "5541977776666", "", 1, 0), p
p = abrir(p)
assert [i["produto"] for i in p["itens"]] == ["FLT-1001"] and p["avisos"] == [], p
assert site("/pedidos?pedido=outro")[0] == 404
st, _, texto = site(f"/texto?pedido={p['id']}", json.dumps([{**p["itens"][0], "quantidade": 3}]).encode())
assert st == 200 and "• 3 × flt 1001 FILTRO DE OLEO MOTOR: R$ 48,90 = R$ 146,70" in texto.decode(), texto.decode()
assert fila()[0]["feito"] == "joao" and abrir(p)["itens"][0]["quantidade"] == 3  # os outros vendedores veem que já foi, e como ficou
assert do_cliente(mensagem("", "c5", OCULTO, texto="caiu", username="maria.obra")) == 200 and esperar(lambda: len(fila()) == 2), fila()
p = abrir(fila()[0])                                                # a IA falhou: aparece assim mesmo, para o pedido não se perder
assert (p["numero"], p["itens"]) == ("@maria.obra", []) and "Não consegui ler" in p["avisos"][0], p
assert site(f"/pedidos?pedido={p['id']}", b"", "maria")[0] == 200 and fila()[0]["feito"] == "maria"  # resolvido por fora: sai da vez
guardados = app.carregar_pedidos()
def passam(dias):
    app.arquivo_pedidos().write_text(json.dumps([{**q, "hora": q["hora"] - dias * 86400} for q in app.carregar_pedidos()]), encoding="utf-8")
    return [q["id"] for q in fila()]
assert passam(0.9) == [q["id"] for q in guardados] and passam(0.2) == []  # o resolvido sai no dia seguinte
contas.gravar(app.arquivo_pedidos(), [{**q, "feito": ""} for q in guardados])
assert len(passam(6)) == 2 and passam(2) == []                      # o que ninguém fez espera uma semana
assert app.arquivo_pedidos().read_text(encoding="utf-8") == "[]"    # e some do disco também: é dado de cliente
assert not respondidas, respondidas                                 # o cliente nunca recebe nada do programa

# a Gupshup repassa o aviso da Meta sem assinar: vale a senha no fim do endereço
def pelo_endereco(rota):
    try:
        return urllib.request.urlopen(urllib.request.Request(url + rota, data=b"{}")).status
    except urllib.error.HTTPError as e:
        return e.code

# no mesmo endereço chegam as conversas antigas (até 6 meses), o que a própria loja escreve e o teste do painel: nada disso é pedido
lista_antes, dela = fila(), {"id": "h1", "from": "5541966665555", "type": "text", "text": {"body": "3 FLT-1001"}, "timestamp": "1"}
for campo, valor in (("history", {"history": [{"threads": [{"id": "5541966665555", "messages": [dela]}]}]}), ("smb_message_echoes", {"message_echoes": [{**dela, "id": "h2"}]})):
    assert do_cliente({"object": "whatsapp_business_account", "entry": [{"changes": [{"field": campo, "value": valor}]}]}) == 200
assert do_cliente({"app": "Loja", "version": 2, "type": "user-event", "payload": {"phone": "callbackSetPhone", "type": "sandbox-start"}}) == 200
time.sleep(app.PAUSA + 0.3)
assert not app._chegando and fila() == lista_antes, fila()
assert urllib.request.urlopen(f"{url}whatsapp/{contas.atual()['whatsapp']}", b"{}").read() == b""  # a Gupshup pede resposta sem texto
assert pelo_endereco("whatsapp/errada") == pelo_endereco("whatsapp/") == pelo_endereco("whatsapp/verif") == 403
app.arquivo_pedidos().unlink()
app.extrair_itens, app.enviar_texto, app.enviar_documento = guardado

# 2c. pagamento: o acesso só abre quando a mensalidade cai, e fecha se a seguinte não cair
contas.mudar(LOJA, lambda conta: conta.update(cortesia=False, assinatura="sub_loja"))
os.environ["ASAAS_TOKEN"] = "token-do-asaas"
rotas = ("/orcamento", "/corrigir", "/planilha", "/texto", "/pedidos", "/estoque")

def asaas(status="", dias=0, cobranca="pay_1", token="token-do-asaas", **mais):
    """Manda o aviso como o Asaas manda. dias: vencimento contado de hoje; sem status, um aviso que não é de cobrança."""
    aviso = {"id": "evt_1", "event": "PAYMENT_UPDATED", "campo_novo": 1}
    if status:
        aviso["payment"] = {"id": cobranca, "customer": "cus_1", "subscription": "sub_loja", "description": "FastQuote Essencial", "value": 490,
                            "dueDate": str(date.today() + timedelta(days=dias)), "status": status, "deleted": False,
                            "invoiceUrl": f"https://www.asaas.com/i/{cobranca}", **mais}
    try:
        return urllib.request.urlopen(urllib.request.Request(url + "pagamento", json.dumps(aviso).encode(), {"asaas-access-token": token})).status
    except urllib.error.HTTPError as e:
        return e.code

def tela(login="maria"):
    st, _, html = site("/entrar", login=login)
    assert ("Gerar orçamento" in html.decode()) == (st == 200), st
    return st, html.decode()

ler, app.extrair_itens = app.extrair_itens, lambda blocos: 1 / 0    # suspenso não gasta IA
assert tela()[0] == 402 and "asaas.com" not in tela()[1]            # nunca pagou, e o Asaas ainda não avisou de nenhuma cobrança
assert [site(r, b"[]", "maria")[0] for r in rotas] == [402] * len(rotas)
assert do_cliente(mensagem("5541977776666", "c6")) == 200           # mensagem de cliente também não gasta IA
time.sleep(0.6)
assert site("/pedidos")[0] == 402 and app.carregar_pedidos() == [], app.carregar_pedidos()
assert site("/", login=None)[0] == 200 and site("/entrar", login=None)[0] == 401
assert asaas("RECEIVED", token="outro") == asaas("RECEIVED", token="") == 403 and tela()[0] == 402
del os.environ["ASAAS_TOKEN"]
assert asaas("RECEIVED", token="") == 403                           # cópia que não recebe avisos: token vazio não abre
os.environ["ASAAS_TOKEN"] = "token-do-asaas"
assert asaas("PENDING", 3) == 200                                   # cobrança criada: continua suspenso, com o link para o gerente pagar
st, html = tela()
assert st == 402 and 'href="https://www.asaas.com/i/pay_1"' in html and "R$ 490,00" in html, html[-900:]
assert (date.today() + timedelta(days=3)).strftime("%d/%m/%Y") in html
st, html = tela("joao")                                      # vendedor não vê quanto a empresa paga
assert st == 402 and "asaas.com" not in html and "490" not in html
assert asaas("RECEIVED", 3, "pay_2", subscription=None) == asaas("RECEIVED", 3, "pay_3", subscription="sub_outra") == asaas() == 200
assert tela()[0] == 402                                             # implantação (avulsa), outro cliente e aviso sem cobrança não liberam
app.enviar_texto, enviar, mandados = lambda para, texto: mandados.append(texto), app.enviar_texto, []
processar({"id": "p1", "de": "5511999990000", "tipo": "text", "texto": "2 filtros", "media_id": None, "mime": "", "arquivo": ""})
assert len(mandados) == 1 and "mensalidade" in mandados[0], mandados  # no WhatsApp também
app.enviar_texto, app.extrair_itens = enviar, ler
for pago in ("RECEIVED", "CONFIRMED", "RECEIVED_IN_CASH", "DUNNING_RECEIVED"):  # Pix; cartão e boleto; baixa à mão; negativado que pagou
    assert asaas(pago, 3) == asaas(pago, 3) == 200                  # aviso repetido não muda nada
    assert tela()[0] == tela("joao")[0] == site("/orcamento", b"2 filtro FLT-1001")[0] == 200, pago
    assert asaas("REFUNDED", 3) == 200 and tela()[0] == 402, pago   # estornou: fecha
asaas("RECEIVED", -36)                                              # um mês e 5 dias de tolerância
asaas("OVERDUE", -5, "pay_4")
assert tela()[0] == 200
asaas("RECEIVED", -37)
st, html = tela()
assert st == 402 and "/i/pay_4" in html and "/i/pay_1" not in html  # passou da tolerância: mostra a que falta pagar
asaas("OVERDUE", -5, "pay_4", deleted=True)
assert tela()[0] == 402 and "asaas.com" not in tela()[1]            # cobrança apagada no Asaas não fica na tela
asaas("RECEIVED", -5, "pay_5")
assert tela()[0] == 200 and set(json.loads((contas.DADOS / "pagamentos.json").read_text(encoding="utf-8"))) == {"sub_loja", "sub_outra"}

# 2d. a mensalidade no Asaas (falso aqui: guarda o que recebe e responde como a documentação deles)
import assinar
clientes, assinaturas, pedidos = [], [], []
chaves = {"teste": "$aact_hmlg_abc", "verdade": "$aact_prod_abc"}

class AsaasFalso(BaseHTTPRequestHandler):
    def _responder(self, status, corpo=b""):
        self.send_response(status); self.end_headers(); self.wfile.write(corpo)
    def _pedido(self):
        """Conta, caminho e busca; None se a chave não for desta conta."""
        _, conta, caminho = self.path.split("/", 2)
        pedidos.append(f"{self.command} {conta}")
        if self.headers["access_token"] == chaves[conta]:
            caminho, _, busca = caminho.partition("?")
            return caminho, dict(urllib.parse.parse_qsl(busca))
        self._responder(401)                                        # sem corpo: foi o que a conta de teste devolveu em 24/12/2026
    def do_GET(self):
        if not (p := self._pedido()): return
        caminho, busca = p
        if caminho == "customers":
            lista = [c for c in clientes if busca.get("cpfCnpj") in (None, c["cpfCnpj"])]
        elif caminho == "subscriptions":
            lista = [a for a in assinaturas if a["customer"] == busca["customer"] and not a["deleted"]]
        else:                                                       # subscriptions/sub_1/payments: a mais nova vem antes
            sub = caminho.split("/")[1]
            lista = [{"object": "payment", "id": f"pay_{n}", "subscription": sub, "status": status, "dueDate": dia, "deleted": False,
                      "description": "FastQuote", "value": 490, "invoiceUrl": f"https://sandbox.asaas.com/i/{sub}_{n}"}
                     for n, status, dia in ((3, "PENDING", "2027-03-10"), (2, "PENDING", "2027-02-10"), (1, "PENDING", "2027-01-10"))]
        self._responder(200, json.dumps({"object": "list", "hasMore": False, "totalCount": len(lista), "limit": 10, "offset": 0, "data": lista}).encode())
    def do_POST(self):
        dados = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
        if not (p := self._pedido()): return
        if dados.get("cpfCnpj") == "11111111111":
            return self._responder(400, json.dumps({"errors": [{"code": "invalid_object", "description": "O CPF/CNPJ informado é inválido."}]}).encode())
        tipo, lista = ("cus", clientes) if p[0] == "customers" else ("sub", assinaturas)
        lista.append({"id": f"{tipo}_{len(lista) + 1}", "status": "ACTIVE", "deleted": False, **dados})
        self._responder(200, json.dumps(lista[-1]).encode())
    def log_message(self, *args): pass

falso = ThreadingHTTPServer(("127.0.0.1", 0), AsaasFalso)
threading.Thread(target=falso.serve_forever, daemon=True).start()
assinar.ENDERECOS = {"$aact_hmlg_": f"http://127.0.0.1:{falso.server_port}/teste", "$aact_prod_": f"http://127.0.0.1:{falso.server_port}/verdade"}

def recusa(erro, *args):
    try:
        assinar.criar(*args)
    except erro as e:
        return str(e)
    raise AssertionError("era para recusar")

loja = ("Loja do João", "12ABC34501DE35", "joao@loja.com", "", "FastQuote Essencial", 490.5, date(2027, 1, 10))
sub, cobrancas = assinar.criar(chaves["teste"], *loja)
assert sub == "sub_1" and [c["id"] for c in cobrancas] == ["pay_3", "pay_2", "pay_1"], (sub, cobrancas)
assert {**clientes[0], "name": "Loja do João", "cpfCnpj": "12ABC34501DE35", "email": "joao@loja.com"} == clientes[0], clientes
assert "mobilePhone" not in clientes[0]                             # celular em branco não vai
assert {**assinaturas[0], "customer": "cus_1", "value": 490.5, "nextDueDate": "2027-01-10", "cycle": "MONTHLY", "billingType": "UNDEFINED",
        "description": "FastQuote Essencial"} == assinaturas[0], assinaturas
assert assinar.criar(chaves["teste"], *loja)[0] == "sub_1" and len(assinaturas) == 1  # tentou de novo: não cobra duas vezes
assert "já tem" in recusa(ValueError, chaves["teste"], *loja[:2], "outro@golpe.com", *loja[3:])  # quem só sabe o CNPJ não pega a mensalidade do outro
assinaturas[0]["deleted"] = True
assert assinar.criar(chaves["teste"], *loja)[0] == "sub_2" and len(clientes) == 1     # cliente que voltou: não repete o cadastro
assert not any("verdade" in p for p in pedidos)                     # chave de teste nunca chega na conta de verdade
pedidos.clear()
assinar.criar(chaves["verdade"], "Outra Loja", "52998224725", *loja[2:])
assert pedidos and not any("teste" in p for p in pedidos)
pedidos.clear()
assert "chave" in recusa(RuntimeError, "sk-ant-abc", *loja) and not pedidos  # chave de outro serviço não sai do servidor
assert "chave" in recusa(RuntimeError, "$aact_hmlg_outra", *loja) and "POST teste" not in pedidos
antes_erro = len(clientes), len(assinaturas)
assert "O CPF/CNPJ informado é inválido." in recusa(ValueError, chaves["teste"], "Loja", "11111111111", *loja[2:])
assert (len(clientes), len(assinaturas)) == antes_erro

# 2e. o cliente cria a conta no site: a cobrança nasce presa a ela, e ele só usa depois de pagar
def ficha(rota, dados, ip="203.0.113.1", login=""):
    """Manda o formulário como a página manda. Devolve o código, o texto e o cookie da sessão."""
    req = urllib.request.Request(url.rstrip("/") + rota, json.dumps(dados).encode(), {"X-Forwarded-For": ip, "Cookie": sessoes.get(login, login)})
    try:
        r = urllib.request.urlopen(req)
    except urllib.error.HTTPError as e:
        r = e
    return r.getcode(), r.read().decode(), r.headers.get("Set-Cookie", "")

html = site("/criar-conta", login=None)[2].decode()
entrada = site("/", login=None)[2].decode()
for nome, plano in app.CFG["planos"].items():                      # a entrada, a criação da conta e a cobrança falam o mesmo preço
    assert f'value="{nome}"' in html and app.reais(plano["valor"]) in html and f"até {plano['vendedores']} vendedores" in html, nome
    assert re.search(rf"<h3>{nome}</h3><div class=\"preco\">{re.escape(app.reais(plano['valor'])[:-3])}<.*?<b>Até {plano['vendedores']}</b>.*?/criar-conta\?plano={nome}\"", entrada), nome
nova = {"empresa": "Mercado Sol", "documento": "98.abc.765/01de-10", "nome": "Sol", "email": " Sol@Mercado.com ", "celular": "(11) 99999-0000",
        "plano": "Essencial", "senha": "girassol-2027"}
antes_dela = len(clientes), len(assinaturas), len(contas.carregar())
st, texto, _ = ficha("/criar-conta", nova)
assert st == 500 and "Tente de novo" in texto, (st, texto)          # sem a chave do Asaas no servidor: não cria conta sem cobrança
os.environ["ASAAS_CHAVE"] = chaves["teste"]
for errado, motivo in (({"senha": "curta"}, "8 caracteres"), ({"email": "sol.mercado"}, "e-mail"), ({"documento": "123"}, "CNPJ"), ({"empresa": " "}, "empresa"),
                       ({"plano": "Grátis"}, "plano"), ({"documento": "11222333000181"}, "já existe"), ({"email": "JOAO@loja.com"}, "já existe")):
    st, texto, cookie = ficha("/criar-conta", {**nova, **errado})
    assert st == 422 and motivo in texto and not cookie, (errado, st, texto)
assert (len(clientes), len(assinaturas), len(contas.carregar())) == antes_dela  # nada disso chegou ao Asaas nem virou conta
st, texto, _ = ficha("/criar-conta", {**nova, "documento": "111.111.111-11"})
assert st == 422 and "O CPF/CNPJ informado é inválido." in texto and len(contas.carregar()) == antes_dela[2], (st, texto)
st, texto, sol = ficha("/criar-conta", nova)
assert st == 200 and all(parte in sol for parte in ("sessao=", "HttpOnly", "Secure", "SameSite=Lax", "Path=/")), (st, texto, sol)
sol = sol.split(";")[0]
assert (clientes[-1]["cpfCnpj"], clientes[-1]["email"], clientes[-1]["mobilePhone"]) == ("98ABC76501DE10", "sol@mercado.com", "11999990000")
assert (assinaturas[-1]["value"], assinaturas[-1]["description"]) == (app.CFG["planos"]["Essencial"]["valor"], "FastQuote Essencial")
assert "girassol" not in (contas.DADOS / "contas.json").read_text(encoding="utf-8")  # a senha não fica guardada
conta_sol = contas.achar("sol@mercado.com")[0]
st, html = tela(sol)                                                # entrou e já vê a cobrança em aberto, sem esperar o aviso do Asaas
assert st == 402 and f"/i/{conta_sol['assinatura']}_1" in html, (st, html[-900:])
assert ficha("/criar-conta", {**nova, "documento": "52998224725"})[0] == 422 == ficha("/criar-conta", {**nova, "email": "x@y.com"})[0]  # uma conta por empresa e por e-mail
asaas("RECEIVED", 3, "pay_sol", subscription=conta_sol["assinatura"])
assert tela(sol)[0] == 200                                          # pagou: abriu

# cada loja só vê o que é dela
st, _, texto = site("/orcamento", b"2 filtro FLT-1001", sol)
assert st == 422 and "relatório de estoque" in texto.decode(), texto.decode()  # conta nova ainda não tem produto: diz o que falta
assert site("/estoque", "codigo;descricao;preco;estoque\nFLT-1001;FILTRO DA SOL;5,00;1\n".encode(), sol)[0] == 200
preco = lambda quem: [i["cadastro"]["preco"] for i in json.loads(site("/orcamento", b"2 filtro FLT-1001", quem)[2])["itens"]]
assert (preco(sol), preco("joao")) == (["5,00"], ["48,90"]), (preco(sol), preco("joao"))
xlsx = site("/planilha", json.dumps(json.loads(site("/orcamento", b"x", sol)[2])["itens"]).encode(), sol)[2]
assert load_workbook(io.BytesIO(xlsx)).active["B1"].value == "Mercado Sol"  # o modelo padrão sai com o nome da empresa
shutil.copy(app.BASE / "demo/modelo.xlsx", contas.DADOS / conta_sol["id"] / "o-dela.xlsx")  # planilha da própria loja: na pasta dela
contas.mudar(conta_sol["id"], lambda conta: conta.update(config={"modelo_xlsx": "o-dela.xlsx", "celula_empresa": "", "linha_inicial": 12}))
folha = load_workbook(io.BytesIO(site("/planilha", json.dumps(json.loads(site("/orcamento", b"x", sol)[2])["itens"]).encode(), sol)[2])).active
assert folha["B1"].value == "DISTRIBUIDORA EXEMPLO LTDA" and not folha["B9"].value and folha["B12"].value, [folha[c].value for c in ("B1", "B9", "B12")]
app.PAUSA = 0.2
assert do_cliente(mensagem("5541912345678", "s1", name="Cliente da Sol"), conta_sol) == 200
assert esperar(lambda: json.loads(site("/pedidos", None, sol)[2]))[0]["nome"] == "Cliente da Sol" and fila() == [], fila()

# entrar com e-mail e senha; quem erra demais espera
assert ficha("/entrar", {"email": "sol@mercado.com", "senha": "girassol-2027"})[0] == 200
erros = {ficha("/entrar", {"email": e, "senha": "errada-errada"})[:2] for e in ("sol@mercado.com", "ninguem@mercado.com")}
assert len(erros) == 1 and erros.pop()[0] == 401                    # a resposta não entrega quem é cliente
assert [ficha("/entrar", {"email": "sol@mercado.com", "senha": f"errada-{n}"}, "203.0.113.9")[0] for n in range(11)] == [401] * 10 + [429]
assert ficha("/entrar", {"email": "sol@mercado.com", "senha": "girassol-2027"}, "203.0.113.9")[0] == 429  # nem acertando
assert ficha("/entrar", {"email": "sol@mercado.com", "senha": "girassol-2027"})[0] == 200  # de outro lugar, a pessoa certa entra
with ThreadPoolExecutor(30) as juntos:                              # trinta tentativas ao mesmo tempo também não passam de dez
    respostas = list(juntos.map(lambda n: ficha("/entrar", {"email": "ana@mercado.com", "senha": f"errada-{n}"}, "203.0.113.10")[0], range(30)))
assert sorted(respostas) == [401] * 10 + [429] * 20, respostas
assert [ficha("/entrar", {"email": "sol@mercado.com", "senha": "girassol-2027"}, "203.0.113.11")[0] for _ in range(12)] == [200] * 12  # quem acerta não gasta tentativa
assert site("/entrar", login=sol)[1]["Cache-Control"] == "no-store"  # depois de sair, o "voltar" do navegador não mostra os pedidos
vencida, contas.MES = contas.MES, -1
velho = "sessao=" + contas.entrar("sol@mercado.com", "girassol-2027")
contas.MES = vencida
de_joao = sol.replace("sol%40mercado.com", "joao%40loja.com")
assert de_joao != sol and [site("/entrar", login=c)[0] for c in (velho, de_joao, sol[:-1] + "x", "sessao=", "sessao=a|b", "sessao=\xe7|\xb2|\xe7")] == [401] * 6
st, _, saiu = ficha("/sair", {}, login=sol)
assert st == 200 and saiu.startswith("sessao=;") and "Max-Age=0" in saiu, saiu

# o gerente cuida dos vendedores dele, até o limite do plano
equipe = lambda quem: json.loads(site("/equipe", None, quem)[2])
assert (equipe("joao")["gerente"], equipe("joao")["vendedores"]) == (False, []) and [v["nome"] for v in equipe("maria")["vendedores"]] == ["joao"]
assert "senha" not in str(equipe("maria"))
ana = {"nome": "Ana", "email": "Ana@mercado.com", "senha": "senha-da-ana"}
assert site("/equipe", json.dumps(ana).encode(), "joao")[0] == 403   # vendedor não mexe na equipe
assert site("/equipe", json.dumps(ana).encode(), sol)[0] == 200
dela = "sessao=" + contas.entrar("ana@mercado.com", "senha-da-ana")
assert site("/entrar", login=dela)[0] == 200 and site("/estoque", b"x", dela)[0] == 403
assert site("/equipe", json.dumps(ana).encode(), "maria")[0] == 422  # e-mail de outra loja: não toma o lugar dela
assert site("/equipe", json.dumps({**ana, "email": "sol@mercado.com", "tirar": True}).encode(), sol)[0] == 422  # o gerente não se tira
for n, esperado in enumerate((200, 200, 422)):                      # Essencial: 3 vendedores, e a Ana já é uma
    assert site("/equipe", json.dumps({**ana, "email": f"v{n}@mercado.com"}).encode(), sol)[0] == esperado, n
assert site("/equipe", json.dumps({"email": "ana@mercado.com", "tirar": True}).encode(), "maria")[0] == 422  # de outra loja: não tira
assert site("/equipe", json.dumps({"email": "ana@mercado.com", "tirar": True}).encode(), sol)[0] == 200
assert site("/entrar", login=dela)[0] == 401                        # saiu da loja: a sessão aberta cai na hora

# à mão, no servidor: senha nova para quem esqueceu e conta sem cobrança para piloto
def comando(*args):
    with contextlib.redirect_stdout(io.StringIO()) as saiu:
        contas.main(args)
    return saiu.getvalue()
senha = comando("senha", "sol@mercado.com").split()[-1]
assert contas.entrar("sol@mercado.com", "girassol-2027") is None and contas.entrar("sol@mercado.com", senha) and site("/entrar", login=sol)[0] == 401
senha = comando("cortesia", "Piloto", "60.701.190/0001-04", "dono@piloto.com").split()[-1]
assert tela("sessao=" + contas.entrar("dono@piloto.com", senha))[0] == 200 and "dono@piloto.com" not in str(clientes)
falso.shutdown(); falso.server_close()
assert "não respondeu" in recusa(RuntimeError, chaves["teste"], *loja)  # Asaas fora do ar
srv.shutdown()
contas.mudar(LOJA, lambda conta: conta.update(cortesia=True))
contas.atender(contas.achar("joao@loja.com")[0])

# 3. áudio: baixa, transcreve e manda a transcrição ao extrator (whisper e Meta trocados por falsos)
recebido = []
app.baixar_midia = lambda media_id: b"ogg"
app.transcrever = lambda dados: "duas unidades do filtro FLT 1001"
app.extrair_itens = lambda blocos: recebido.extend(blocos) or {"itens": itens[:1], "observacao": ""}
processar({"id": "a4", "de": "5511999990000", "tipo": "audio", "texto": "",
               "media_id": "m1", "mime": "audio/ogg; codecs=opus", "arquivo": ""})
assert "duas unidades do filtro FLT 1001" in recebido[0]["text"], recebido
mandados, enviar = [], app.enviar_texto                            # o que ficou sem preço vai em texto, depois da planilha
app.enviar_texto = lambda para, texto: mandados.append(texto)
app.extrair_itens = lambda blocos: {"itens": itens, "observacao": "letra ruim no 2º item"}
processar({"id": "a5", "de": "5511999990000", "tipo": "text", "texto": "2 filtros", "media_id": None, "mime": "", "arquivo": ""})
assert mandados == ["Conferir:\n- PARAFUSO M8: não achei no estoque\n- letra ruim no 2º item"], mandados
app.enviar_texto = enviar

# 4. atualização de estoque pelo WhatsApp, com os nomes de coluna que o sistema da loja usa
from openpyxl import Workbook
contas.mudar(LOJA, lambda conta: conta.update(config={"cabecalhos_estoque": {"codigo": "Código", "preco": "Preço Venda"}}))
contas.atender(contas.achar("joao@loja.com")[0])
respostas = []
app.enviar_texto = lambda para, texto: respostas.append(texto)

def doc(quem, nome, dados, legenda="estoque"):
    app.baixar_midia = lambda media_id: dados
    processar({"id": "e", "de": "5511999990000", "tipo": "document", "texto": legenda, "media_id": "m", "mime": "", "arquivo": nome}, quem)

doc("joao", "e.csv", b"x")                                  # vendedor comum: recusado
assert "não pode" in respostas[-1]
doc("maria", "e.csv", b"Codigo;Descricao\nA1;X\n")  # faltam colunas: mantém o antigo
assert "NÃO atualizado" in respostas[-1] and "preco" in respostas[-1]
assert "FLT1001" in app.carregar_estoque()
wb = Workbook(); ws = wb.active
ws.append(["Código", "Descrição", "Preço Venda", "Estoque"])
ws.append(["NOV-1", "PECA NOVA", 1234.5, 3]); ws.append([None, "linha sem código", 1.0, 1])
buf = io.BytesIO(); wb.save(buf)
doc("maria", "estoque.xlsx", buf.getvalue())
assert respostas[-1].startswith("Estoque atualizado: 1 produtos"), respostas[-1]
est = app.carregar_estoque()
assert list(est) == ["NOV1"] and app.num(est["NOV1"]["preco"]) == 1234.5
assert (da_loja / "estoque.anterior.csv").exists()
shutil.rmtree(pasta)
print("OK: todos os testes passaram")
