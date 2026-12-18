"""Passa os pedidos de teste pelo FastQuote com a IA de verdade (leitura e escolha) e confere item por item.
Antes, ligue a janela da chave (chave.py) e cole a chave nela. Uma rodada deve custar perto de US$ 1 (estimativa). Rodar com o Python da .venv do projeto.

  rodar.py              IA de verdade, pela ponte da chave      rodar.py --ensaio    resposta perfeita inventada, para conferir este programa
  --so=obra,painel      só esses pedidos                         --vezes=2            repete cada pedido"""
import csv, difflib, json, os, random, re, sys, threading, time, urllib.request
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
AQUI = Path(__file__).resolve().parent; ENSAIO = "--ensaio" in sys.argv
os.environ.update(ANTHROPIC_BASE_URL="http://127.0.0.1:5695", ANTHROPIC_API_KEY="a-ponte-poe-a-chave")
sys.path[:0] = [str(AQUI.parent), str(AQUI)]; sys.stdout.reconfigure(encoding="utf-8")
import app
from cadastro import CADASTRO
from pedidos import PEDIDOS, texto
arg = lambda nome, padrao="": next((a.split("=", 1)[1] for a in sys.argv if a.startswith(f"--{nome}=")), padrao)

sorteio = random.Random(3); RODADAS = AQUI / "rodadas"; RODADAS.mkdir(exist_ok=True); LOJA = RODADAS / "loja.csv"
with LOJA.open("w", encoding="utf-8", newline="") as f:
    w = csv.writer(f, delimiter=";"); w.writerow(["codigo", "descricao", "preco", "estoque"])
    for i, d in enumerate(CADASTRO): w.writerow([1001 + i, d, f"{sorteio.uniform(3, 300):.2f}".replace(".", ","), sorteio.randint(1, 90)])
app.CFG["estoque_csv"] = str(LOJA); ESTOQUE = app.carregar_estoque()

visto, perguntar = threading.local(), app.perguntar
def gravar(prompt, schema, blocos):  # guarda o que a IA recebeu e respondeu em cada pergunta
    r = (perfeita if ENSAIO else perguntar)(prompt, schema, blocos); visto.passos.append((blocos, r)); return r
app.perguntar = gravar
def perfeita(prompt, schema, blocos):
    p = visto.pedido
    if schema is app.SCHEMA:
        nome = lambda i: re.sub(r"^[-\s]*\d*\s*", "", i[0].split("|")[-3 if "|" in i[0] and len(p["colunas"]) > 2 else 0])
        return {"itens": [dict(codigo="", descricao=nome(i), busca=next((d for d in CADASTRO if i[2] and re.search(i[2], d)), ""), quantidade=i[1], unidade="") for i in p["itens"]], "observacao": ""}
    esc, item = [], None
    for l in blocos[0]["text"].split("\n"):
        if m := re.match(r"Item (\d+):", l): item = (p["itens"] + [("", 0, None, "N")] * 9)[int(m[1]) - 1]; esc.append(dict(item=int(m[1]), opcoes=[], duvida=""))
        elif (m := re.match(r"(\d+)\) (.*)", l)) and item[2] and re.search(item[2], m[2]): esc[-1]["opcoes"].append(int(m[1])); esc[-1]["duvida"] = "qual?" if item[3] == "D" else ""
    return {"escolhas": esc}

def blocos(p):
    if "arquivo" not in p: return app.blocos_de(None, "", "", texto(p))
    return app.blocos_de((AQUI / "arquivos" / p["arquivo"]).read_bytes(), "", p["arquivo"])

def parear(itens, lidos):
    """Cada item esperado com o item lido; com a mesma quantidade de itens, vale a ordem."""
    if len(itens) == len(lidos): return list(range(len(itens)))
    nota = [[difflib.SequenceMatcher(None, app._chave(i[0]), app._chave(f"{l['quantidade']:g} {l['codigo']} {l['descricao']}")).ratio() - .35 for l in lidos] for i in itens]
    a, b = len(itens), len(lidos); m = [[0.0] * (b + 1) for _ in range(a + 1)]  # melhor soma a partir de (item, lido), sem trocar a ordem
    for x in range(a - 1, -1, -1):
        for y in range(b - 1, -1, -1): m[x][y] = max(m[x + 1][y], m[x][y + 1], nota[x][y] + m[x + 1][y + 1])
    par, x, y = [None] * a, 0, 0
    while x < a and y < b:
        if m[x][y] == m[x + 1][y]: x += 1
        elif m[x][y] == m[x][y + 1]: y += 1
        else: par[x] = y; x += 1; y += 1
    return par

def conferir(p, lidos, achados, perguntas):
    saida = []
    for (linha, qtd, certo, esperado), n in zip(p["itens"], parear(p["itens"], lidos)):
        if n is None: saida.append(("ERRO não leu o item", linha, "")); continue
        i, cad, perg = lidos[n], achados[n], perguntas.get(n, "")
        leu = f"{i['quantidade']:g} {i['unidade']} | {i['codigo'] + ' | ' if i['codigo'] else ''}{i['descricao']} | busca: {i['busca']}"
        tem_opcao = bool(certo and re.search(certo, perg))
        if cad: r = ("PREÇO ERRADO" if not certo or not re.search(certo, cad["descricao"]) else "PÔS PREÇO, devia perguntar" if esperado == "D" else "ok preço"); fim = cad["descricao"]
        else: r = "BRANCO sem precisar" if esperado == "P" else "ok branco" if esperado == "N" or tem_opcao else "PERGUNTA sem o produto certo"; fim = perg.replace("\n", " ")
        if i["quantidade"] != qtd: r += f", QUANTIDADE {i['quantidade']:g} e era {qtd}"
        saida.append((r, linha, f"{leu}\n           → {fim}"))
    sobra = len(lidos) - len([1 for x in parear(p["itens"], lidos) if x is not None])
    return saida + ([("ITEM A MAIS", "", str([i["descricao"] for i in lidos]))] if sobra else [])

def rodar(p):
    visto.pedido, visto.passos, t = p, [], time.time(); erro, achados, avisos, lido = "", [], [], {"itens": [], "observacao": ""}
    try:
        b = blocos(p); t = time.time()  # o tempo da transcrição do áudio fica fora
        lido = app.extrair_itens(b)
        achados, avisos = app.localizar(lido["itens"], ESTOQUE)
    except Exception as e: erro = repr(e)[:300]; achados = [None] * len(lido["itens"])
    seg = time.time() - t; perguntas = {}
    nomes = [i["codigo"] or i["descricao"] for i in lido["itens"]]
    for a in avisos:
        for n, nome in enumerate(nomes):
            if not achados[n] and n not in perguntas and a.startswith(nome + ":"): perguntas[n] = a; break
    return dict(nome=p["nome"], segundos=seg, erro=erro, lido=lido, avisos=avisos, passos=[x[1] for x in visto.passos], lista=[x[0][0].get("text", "")[:6000] for x in visto.passos[1:]], conferido=conferir(p, lido["itens"], achados, perguntas))

if __name__ == "__main__":
    so = [x for x in arg("so").split(",") if x]; escolhidos = [p for p in PEDIDOS if not so or any(s in p["nome"] for s in so)] * int(arg("vezes", "1"))
    estado = lambda: {"gasto": 0} if ENSAIO else json.load(urllib.request.urlopen("http://127.0.0.1:5695/estado"))
    antes, t0 = estado(), time.time()
    with ThreadPoolExecutor(1 if ENSAIO else 4) as ex: tudo = list(ex.map(rodar, escolhidos))
    conta = {}
    for r in tudo:
        print(f"\n## {r['nome']}  ({r['segundos']:.1f} s, {len(r['lido']['itens'])} itens lidos)" + (f"\n  FALHOU: {r['erro']}" if r["erro"] else ""))
        for res, linha, det in r["conferido"]:
            conta[res.split(",")[0]] = conta.get(res.split(",")[0], 0) + 1; conta["quantidade errada"] = conta.get("quantidade errada", 0) + ("QUANTIDADE" in res)
            if not res.startswith("ok") or "QUANTIDADE" in res or "-v" in sys.argv: print(f"  [{res}] {linha}\n           {det}")
        if r["lido"]["observacao"]: print("  obs:", r["lido"]["observacao"])
    seg = sorted(r["segundos"] for r in tudo); gasto = estado()["gasto"] - antes["gasto"]
    print(f"\n{len(tudo)} pedidos, {sum(len(r['conferido']) for r in tudo)} itens em {time.time() - t0:.0f} s | tempo por pedido: meio {seg[len(seg) // 2]:.1f} s, pior {seg[-1]:.1f} s | gasto US$ {gasto:.3f}, US$ {gasto / len(tudo):.4f} por pedido\n" + "\n".join(f"  {v:>4}  {k}" for k, v in sorted(conta.items(), key=lambda x: -x[1]) if v))
    if not ENSAIO:
        arq = RODADAS / f"{time.strftime('%H%M%S')}{'_' + '-'.join(so) if so else ''}.json".replace(" ", ""); arq.write_text(json.dumps(tudo, ensure_ascii=False, indent=1), "utf-8"); print("guardado em", arq.name)
