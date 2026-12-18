"""Confere a janela da chave e o conferidor dos pedidos, com IA de mentira: não usa chave nem gasta.
  ..\\.venv\\Scripts\\python.exe -X utf8 conferir.py"""
import json, os, subprocess, sys, tempfile, threading, time, urllib.request, urllib.error
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
visto = []
class Falsa(BaseHTTPRequestHandler):
    def do_POST(self):
        corpo = json.loads(self.rfile.read(int(self.headers["Content-Length"]))); k = self.headers["x-api-key"]; visto.append((self.path, k, self.headers["anthropic-beta"], corpo["model"]))
        st, r = {"sk-ant-sem-credito": (400, "Your credit balance is too low to access the Anthropic API."), "sk-ant-organizacao": (400, "This API key is not scoped to a workspace, so this request must include"), "sk-ant-errada": (401, "invalid x-api-key")}.get(k, (200, ""))
        d = json.dumps({"type": "error", "error": {"type": "x", "message": r}} if r else {"model": corpo["model"], "stop_reason": "end_turn", "content": [{"type": "text", "text": "ok"}], "usage": {"input_tokens": 1_000_000, "output_tokens": 100_000}}).encode()
        self.send_response(st); self.send_header("Content-Type", "application/json"); self.send_header("Content-Length", str(len(d))); self.end_headers(); self.wfile.write(d)
    def log_message(self, *_): pass
z = ThreadingHTTPServer(("127.0.0.1", 0), Falsa); threading.Thread(target=z.serve_forever, daemon=True).start()
reg = Path(tempfile.mkdtemp()) / "c.jsonl"; P = 5697
p = subprocess.Popen([sys.executable, "-X", "utf8", str(Path(__file__).with_name("chave.py"))], env={**os.environ, "PORTA": str(P), "LIMITE": "5", "DESTINO": f"http://127.0.0.1:{z.server_port}", "REGISTRO": str(reg)}, stdout=subprocess.PIPE, stderr=subprocess.STDOUT)
def ir(rota, corpo=None, **cab):
    try:
        with urllib.request.urlopen(urllib.request.Request(f"http://127.0.0.1:{P}{rota}", corpo, cab), timeout=10) as r: return r.status, r.read().decode()
    except urllib.error.HTTPError as e: return e.code, e.read().decode()
try:
    for _ in range(50):
        try: ir("/estado"); break
        except OSError: time.sleep(0.1)
    M = json.dumps({"model": "claude-opus-5-5"}).encode()
    assert ir("/v1/messages", M)[0] == 400, "sem chave não pode repassar"
    for k, trecho in (("minha senha", "não parece a chave"), ("sk-ant-sem-credito", "sem crédito"), ("sk-ant-organizacao", "escolha o workspace Default"), ("sk-ant-errada", "não aceitou")):
        assert trecho in json.loads(ir("/chave", k.encode())[1])["erro"], k
        assert json.loads(ir("/estado")[1])["chave"] is False
    assert ir("/chave", b"sk-ant-boa", Origin="https://outro-site.com")[0] == 403
    assert json.loads(ir("/chave", b" sk-ant-boa\n")[1])["erro"] == "" and json.loads(ir("/estado")[1])["chave"] is True
    antes = json.loads(ir("/estado")[1])["gasto"]
    assert ir("/v1/messages?beta=true", M, **{"anthropic-beta": "x-1", "x-api-key": "qualquer"})[0] == 200
    assert visto[-1] == ("/v1/messages?beta=true", "sk-ant-boa", "x-1", "claude-opus-5-5"), visto[-1]
    assert abs(json.loads(ir("/estado")[1])["gasto"] - antes - 6) < 1e-6, "1 milhão de entrada (US$ 4) + 100 mil de saída (US$ 2)"
    st, r = ir("/v1/messages", M); assert st == 400 and "limite de gasto" in r, "passou do limite e continuou"
    assert ir("/v1/messages", M, Origin="https://outro-site.com")[0] == 403
    assert "sk-ant" not in reg.read_text("utf-8"), "a chave foi parar no registro"
    print("OK: janela da chave,", len(reg.read_text("utf-8").splitlines()), "chamadas anotadas, chave fora do registro")
finally: p.kill()
saida = p.stdout.read().decode("utf-8", "replace"); assert "sk-ant" not in saida and "Traceback" not in saida, saida

# O conferidor acusa cada tipo de erro? Estraga a resposta perfeita de propósito e vê o que ele diz.
sys.argv += ["--ensaio"]
import rodar as r, app, copy
P = {p["nome"]: p for p in r.PEDIDOS}; boa = r.perfeita
def com(nome, leitura=None, escolha=None):
    def ruim(prompt, schema, blocos):
        x = copy.deepcopy(boa(prompt, schema, blocos))
        if schema is app.SCHEMA and leitura: leitura(x["itens"])
        if schema is not app.SCHEMA and escolha: escolha(x["escolhas"], blocos[0]["text"])
        return x
    r.perfeita = ruim; saida = [c[0] for c in r.rodar(P[nome])["conferido"]]; r.perfeita = boa; return saida
def trocar(esc, texto):  # aponta o primeiro produto da lista do item 2, que não é o certo
    ls = texto.split("\n"); i = next(n for n, l in enumerate(ls) if l.startswith("Item 2:")); certo = esc[1]["opcoes"]; esc[1]["opcoes"] = [next(int(l.split(")")[0]) for l in ls[i + 1:] if int(l.split(")")[0]) not in certo)]
assert com("obra") == ["ok preço"] * 5 + ["ok branco", "ok preço", "ok branco"]
assert com("obra", escolha=trocar)[1] == "PREÇO ERRADO"
assert com("obra", escolha=lambda e, _: e[5].update(opcoes=e[5]["opcoes"][:1], duvida=""))[5] == "PÔS PREÇO, devia perguntar"
assert com("obra", escolha=lambda e, _: e[0].update(duvida="tem certeza?"))[0] == "BRANCO sem precisar"
assert com("obra", escolha=lambda e, _: e[5].update(opcoes=[]))[5] == "PERGUNTA sem o produto certo"
assert "QUANTIDADE 99" in com("obra", leitura=lambda i: i[3].update(quantidade=99))[3]
assert com("obra", leitura=lambda i: i.pop(2))[2] == "ERRO não leu o item"
assert com("obra", leitura=lambda i: i.append(dict(i[0], descricao="RUA B 200")))[-1] == "ITEM A MAIS"
assert com("sem pedido nenhum") == [] and com("sem pedido nenhum", leitura=lambda i: i.append(dict(codigo="", descricao="SABADO", busca="", quantidade=1, unidade=""))) == ["ITEM A MAIS"]
print("OK: o conferidor acusa preço errado, falta de pergunta, branco à toa, quantidade errada, item perdido e item a mais")
