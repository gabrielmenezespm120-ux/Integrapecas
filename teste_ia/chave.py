"""Janela para colar a chave do teste e ponte até a Claude.
A chave fica só na memória deste programa e some quando ele fecha: não vai para a conversa, para arquivo nem para registro.
Os testes chamam http://127.0.0.1:5695 sem chave; a ponte põe a chave, repassa, soma o gasto e para no limite.

  python -X utf8 chave.py     abre http://localhost:5695 para colar a chave"""
import json, os, threading, time, urllib.error, urllib.request
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path

PORTA, LIMITE = int(os.environ.get("PORTA", 5695)), float(os.environ.get("LIMITE", 5))  # limite em dólar
DESTINO = os.environ.get("DESTINO", "https://api.anthropic.com")
PRECO = {"claude-opus-5-5": (4, 20), "claude-sonnet-5-5": (2, 10), "claude-haiku-5-5": (0.1, 0.5)}  # dólar por milhão de tokens: entrada e saída
REGISTRO = Path(os.environ.get("REGISTRO", Path(__file__).with_name("rodadas") / "chamadas.jsonl"))
chave, gasto, chamadas, trava = "", 0.0, 0, threading.Lock()

def chamar(caminho, corpo, cabecalhos, com):
    req = urllib.request.Request(DESTINO + caminho, corpo, {**cabecalhos, "x-api-key": com})
    try:
        with urllib.request.urlopen(req, timeout=600) as r: status, cab, dados = r.status, r.headers, r.read()
    except urllib.error.HTTPError as e: status, cab, dados = e.code, e.headers, e.read()
    return status, {k: cab[k] for k in ("Content-Type", "retry-after", "request-id") if cab[k]}, dados

def anotar(corpo, status, dados, segundos):
    """Soma o gasto e grava só números: modelo, tokens, custo, tempo. Nada do pedido nem da chave."""
    global gasto, chamadas
    try: r = json.loads(dados)
    except ValueError: r = {}
    uso, modelo = r.get("usage") or {}, r.get("model", "")
    entrada, saida = PRECO.get(modelo, (10, 50))
    custo = (uso.get("input_tokens", 0) * entrada + uso.get("output_tokens", 0) * saida) / 1e6
    with trava:
        gasto += custo; chamadas += 1
        with REGISTRO.open("a", encoding="utf-8") as f:
            f.write(json.dumps({"hora": time.strftime("%H:%M:%S"), "modelo": modelo, "status": status, "entrada": uso.get("input_tokens"), "saida": uso.get("output_tokens"), "parou": r.get("stop_reason"),
                                "dolar": round(custo, 6), "segundos": round(segundos, 1), "erro": (r.get("error") or {}).get("message", "")[:200]}, ensure_ascii=False) + "\n")

def conferir(nova):
    """Faz uma pergunta minúscula com a chave. Devolve "" se funcionou, ou o que ele precisa fazer."""
    if not nova.startswith("sk-ant-") or " " in nova or not nova.isascii(): return "Isso não parece a chave. Ela começa com sk-ant- e não tem espaços. Copie de novo e cole aqui."
    corpo = json.dumps({"model": "claude-haiku-5-5", "max_tokens": 200, "output_config": {"effort": "low"}, "messages": [{"role": "user", "content": "Responda só: ok"}]}).encode()
    try:
        t = time.time(); status, _, dados = chamar("/v1/messages", corpo, {"content-type": "application/json", "anthropic-version": "2023-06-01"}, nova); anotar(corpo, status, dados, time.time() - t)
    except OSError: return "Não consegui falar com a Claude. Confira a internet e clique de novo."
    texto = dados.decode("utf-8", "replace")
    if status in (200, 429, 529): return ""
    if "credit balance" in texto: return "A chave está certa, mas a conta está sem crédito. Compre o crédito (passo 1) e clique de novo."
    if "scoped to a workspace" in texto: return "Essa chave vale para a organização inteira. Crie outra e, em Scope, escolha o workspace Default."
    if status == 401: return "A Claude não aceitou essa chave. Copie de novo ou crie outra."
    try: return f"A Claude respondeu com erro {status}: {json.loads(texto)['error']['message'][:200]}"
    except (ValueError, KeyError): return f"A Claude respondeu com erro {status}. Clique de novo em um minuto."

PAGINA = """<!DOCTYPE html><html lang="pt-BR"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Chave do teste</title>
<style>
 body{margin:0;background:#f4f5f2;color:#1d2420;font:17px/1.5 "Segoe UI",system-ui,sans-serif} main{max-width:640px;margin:0 auto;padding:28px 20px 40px}
 h1{font-size:26px;margin:0 0 6px} p{margin:0 0 14px} ol{padding-left:22px;margin:18px 0} li{margin-bottom:16px} li::marker{font-weight:700;color:#1f6b45}
 a{color:#1f6b45;font-weight:600} table{border-collapse:collapse;margin:8px 0} td{padding:3px 14px 3px 0;vertical-align:top} td:first-child{color:#55605a}
 label{display:block;font-weight:600;margin-bottom:6px} input{width:100%;box-sizing:border-box;font:inherit;padding:12px;border:2px solid #9aa59e;border-radius:8px;background:#fff;color:inherit}
 button{margin-top:12px;font:inherit;font-weight:700;padding:12px 22px;border:0;border-radius:8px;background:#1f6b45;color:#fff;cursor:pointer} button:disabled{opacity:.6;cursor:wait}
 input:focus-visible,button:focus-visible,a:focus-visible{outline:3px solid #e0a82e;outline-offset:2px} #aviso{margin:16px 0 0;padding:12px 14px;border-radius:8px} #aviso:empty{display:none}
 .ruim{background:#fdeceb;color:#8a1f17} .bom{background:#e3f3e9;color:#14522f;font-weight:600} .nota{color:#55605a;font-size:15px;margin-top:22px}
</style><main>
<h1>Chave do teste</h1><p>Faça os passos no seu navegador de sempre e cole a chave aqui no fim.</p>
<ol>
<li><b>Crédito.</b> Abra <a href="https://platform.claude.com/spending/billing" target="_blank" rel="noopener">platform.claude.com/spending/billing</a>, entre com a sua conta e compre US$ 5. Deixe a recarga automática (auto-reload) desligada. Se já tiver saldo, pule este passo.</li>
<li><b>Chave.</b> Abra <a href="https://platform.claude.com/keys/api-keys" target="_blank" rel="noopener">platform.claude.com/keys/api-keys</a> e clique em <b>Create key</b>. Se aparecerem outras formas de conectar, clique em <b>Somewhere else</b>. Preencha:
<table><tr><td>Nome</td><td>teste</td></tr><tr><td>Expires</td><td><b>1 day</b> (ela morre sozinha amanhã)</td></tr><tr><td>Linked account</td><td>o seu nome, marcado com (you)</td></tr><tr><td>Scope</td><td>o workspace <b>Default</b>, e não Organization</td></tr></table></li>
<li><b>Cole aqui.</b> A chave aparece uma vez só: copie e cole embaixo.</li></ol>
<form><label for="c">Chave (começa com sk-ant-)</label><input id="c" type="password" autocomplete="off" spellcheck="false" required autofocus><button>Usar esta chave</button></form>
<p id="aviso" role="status"></p>
<p class="nota">A chave fica só na memória deste computador enquanto o teste roda. Ela não vai para a conversa nem para nenhum arquivo. O teste para sozinho se o gasto chegar a US$ LIMITE.</p>
</main><script>
const f=document.querySelector("form"),c=document.querySelector("#c"),b=document.querySelector("button"),a=document.querySelector("#aviso");
function pronto(){f.hidden=true;document.querySelector("ol").hidden=true;a.className="bom";a.textContent="Pronto, a chave funciona. Pode voltar para a conversa: o teste começa sozinho."}
f.onsubmit=async e=>{e.preventDefault();b.disabled=true;a.className="";a.textContent="Testando a chave…";
 try{const r=await(await fetch("/chave",{method:"POST",body:c.value})).json(); if(r.erro){a.className="ruim";a.textContent=r.erro}else{c.value="";pronto()}}
 catch{a.className="ruim";a.textContent="Esta janela perdeu a ligação com o teste. Avise na conversa."} b.disabled=false}
fetch("/estado").then(r=>r.json()).then(e=>e.chave&&pronto());
</script></html>""".replace("US$ LIMITE", f"US$ {LIMITE:g}")

class Ponte(BaseHTTPRequestHandler):
    def responder(self, status, corpo, tipo="application/json", extra={}):
        dados = corpo if isinstance(corpo, bytes) else corpo.encode() if isinstance(corpo, str) else json.dumps(corpo, ensure_ascii=False).encode()
        self.send_response(status)
        for k, v in {"Content-Type": tipo, "Content-Length": str(len(dados)), "Cache-Control": "no-store", **extra}.items(): self.send_header(k, v)
        self.end_headers(); self.wfile.write(dados)
    def do_GET(self):
        if self.path == "/estado": self.responder(200, {"chave": bool(chave), "gasto": round(gasto, 4), "limite": LIMITE, "chamadas": chamadas})
        else: self.responder(200, PAGINA, "text/html; charset=utf-8") if self.path == "/" else self.responder(404, {})
    def do_POST(self):
        global chave
        corpo = self.rfile.read(int(self.headers.get("Content-Length", 0)))
        if self.headers.get("Origin") not in (None, f"http://localhost:{PORTA}", f"http://127.0.0.1:{PORTA}"): return self.responder(403, {})  # outro site aberto no navegador
        if self.path == "/chave":
            nova = corpo.decode("utf-8", "replace").strip(); erro = conferir(nova)
            if not erro: chave = nova
            return self.responder(200, {"erro": erro})
        recusa = "a chave ainda não foi colada" if not chave else "o teste chegou ao limite de gasto" if gasto >= LIMITE else ""
        if recusa: return self.responder(400, {"type": "error", "error": {"type": "invalid_request_error", "message": recusa}})
        t = time.time()
        try: status, cab, dados = chamar(self.path, corpo, {k: self.headers[k] for k in ("content-type", "anthropic-version", "anthropic-beta") if self.headers[k]}, chave)
        except OSError as e: status, cab, dados = 502, {}, json.dumps({"type": "error", "error": {"type": "api_error", "message": f"rede: {type(e).__name__}"}}).encode()
        anotar(corpo, status, dados, time.time() - t)
        self.responder(status, dados, cab.pop("Content-Type", "application/json"), cab)
    def log_message(self, *_): pass

if __name__ == "__main__":
    ThreadingHTTPServer.allow_reuse_address = False; REGISTRO.parent.mkdir(exist_ok=True)
    print(f"janela da chave em http://localhost:{PORTA}", flush=True); ThreadingHTTPServer(("127.0.0.1", PORTA), Ponte).serve_forever()
