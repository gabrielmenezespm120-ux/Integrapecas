"""Orçamento automático: site (principal) e WhatsApp oficial (opcional).

O pedido do cliente (texto, foto, PDF, planilha ou áudio) entra de três jeitos: o vendedor
põe no site, o servidor lê sozinho o WhatsApp da loja, ou o vendedor encaminha para um número
à parte. O servidor lê os itens com o Claude, cruza com o estoque e devolve o orçamento em
texto, para colar na conversa, e em .xlsx, no modelo da empresa.

Um servidor atende todas as lojas. Cada uma cria a conta dela no site, só entra com a mensalidade paga e tem a pasta dela,
com o estoque, as escolhas e os pedidos (contas.py).

Variáveis de ambiente (nunca no código):
  ANTHROPIC_API_KEY       chave da API do Claude
  ASAAS_CHAVE             chave da API do Asaas, que cria a mensalidade de cada conta nova ($aact_hmlg_... é a de teste)
  ASAAS_TOKEN             o token do webhook do Asaas, que avisa quando um pagamento cai (não é a chave da API)
  --- só para o número à parte, em que o vendedor encaminha o pedido. O WhatsApp da própria loja não usa nada disto ---
  WHATSAPP_VERIFY_TOKEN   texto qualquer, igual ao cadastrado no webhook da Meta
  WHATSAPP_TOKEN          token permanente do app na Meta
  WHATSAPP_PHONE_ID       Phone number ID do número
  WHATSAPP_APP_SECRET     App Secret (valida a assinatura de cada chamada da Meta)
  GRAPH_VERSION           versão da Graph API (padrão v27.0, de 04/11/2026; cada uma vale uns 2 anos)
  WHISPER_MODELO          modelo de transcrição de áudio (padrão small; base é mais leve e erra mais)
  DRY_RUN=1              não envia nada ao WhatsApp, só grava o .xlsx (teste local)
  PORTA                   porta HTTP (padrão 8080)
"""
import base64
import csv
import hashlib
import hmac
import io
import json
import math
import mimetypes
import os
import re
import textwrap
import threading
import time
import unicodedata
import urllib.error
import urllib.request
import uuid
from collections import Counter, defaultdict
from datetime import date, timedelta
from decimal import ROUND_HALF_UP, Decimal
from html import escape
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, unquote, urlparse

import anthropic
from openpyxl import load_workbook

import assinar
import contas

BASE = Path(__file__).parent
CFG = json.loads((BASE / "config.json").read_text(encoding="utf-8"))
GRAPH = f"https://graph.facebook.com/{os.environ.get('GRAPH_VERSION', 'v27.0')}"
_whisper, _whisper_lock = None, threading.Lock()
_escolhas_lock = threading.Lock()
_processadas = set()  # shortcut: dedup só em memória; se rodar em mais de um processo, gravar em disco/banco
_processadas_lock = threading.Lock()

PROMPT = """Você recebe um pedido que um cliente mandou a uma loja ou distribuidora (texto, foto, print, PDF ou planilha).
Liste cada item pedido. Regras:
- codigo: o part number/código do produto exatamente como escrito; "" se não houver. Número de controle interno do cliente não é código do produto.
- descricao: o nome do produto, curto, em maiúsculas, com a medida, a cor, a marca e a aplicação (veículo, máquina) que o pedido disser; sem repetir o código e sem completar o que o pedido não diz.
- busca: outros nomes com que a loja pode ter cadastrado o mesmo produto (CANO: "TUBO PVC"; DUREX: "FITA ADESIVA"; OIL FILTER: "FILTRO DE OLEO"); "" se não houver.
- quantidade: número pedido; se não vier, use 1 e diga em "observacao".
- unidade: a medida em que ele pediu (M, KG, CX, PCT, ROLO, BARRA); "" se for por unidade ou se não disser.
- Se um caractere estiver ambíguo (0/O, 1/I, 8/B), mantenha o mais provável e avise em "observacao".
- Em transcrição de áudio, códigos e números falados podem ter vindo errados: liste em "observacao" os que conferir.
- Ignore saudações, assinaturas e dados do cliente.
- Mensagem que não pede produto nenhum (conversa, prazo de entrega, comprovante de pagamento): devolva "itens" vazio."""

SCHEMA = {
    "type": "object",
    "properties": {
        "itens": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "codigo": {"type": "string"},
                    "descricao": {"type": "string"},
                    "busca": {"type": "string"},
                    "quantidade": {"type": "number"},
                    "unidade": {"type": "string"},
                },
                "required": ["codigo", "descricao", "busca", "quantidade", "unidade"],
                "additionalProperties": False,
            },
        },
        "observacao": {"type": "string"},
    },
    "required": ["itens", "observacao"],
    "additionalProperties": False,
}

PROMPT_ESCOLHA = """Você atende no balcão de uma loja e diz quais produtos do cadastro servem para cada item que um cliente pediu.
Embaixo de cada item estão os produtos de nome parecido, numerados. O cadastro usa abreviações (SOLD = soldável, BCO = branco, CX = caixa). Regras:
- opcoes: os números dos produtos que atendem tudo o que o item diz (tipo, medida, cor, marca, aplicação), o mais provável primeiro, até 4. Produto que contraria algum detalhe não serve. [] se nenhum servir.
- duvida: "" só quando uma única opção serve e é com certeza o que o cliente quer. Senão, a pergunta curta que resolve (ex.: "esgoto ou água fria?").
- É dúvida quando falta no pedido algo que muda o produto (tipo, medida, veículo ou máquina em que a peça vai) e quando a unidade é outra (pediu metro e o cadastro é barra, rolo ou caixa).
- Preço errado é pior que preço em branco: sem certeza, pergunte."""

SCHEMA_ESCOLHA = {
    "type": "object",
    "properties": {
        "escolhas": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "item": {"type": "integer"},
                    "opcoes": {"type": "array", "items": {"type": "integer"}},
                    "duvida": {"type": "string"},
                },
                "required": ["item", "opcoes", "duvida"],
                "additionalProperties": False,
            },
        },
    },
    "required": ["escolhas"],
    "additionalProperties": False,
}


# ---------- segurança ----------
def assinatura_ok(corpo: bytes, cabecalho: str, segredo: str) -> bool:
    if not segredo or not cabecalho.startswith("sha256="):
        return False
    esperado = hmac.new(segredo.encode(), corpo, hashlib.sha256).hexdigest()
    return hmac.compare_digest(esperado, cabecalho[7:])


def cfg() -> dict:
    """A configuração da loja que está sendo atendida: a do programa, os arquivos dela e o que ela tiver de diferente."""
    conta = contas.atual()
    if not conta:
        return CFG
    pasta, dela = contas.DADOS / conta["id"], conta.get("config", {})
    if "modelo_xlsx" in dela:
        dela = {**dela, "modelo_xlsx": pasta / dela["modelo_xlsx"]}
    return {**CFG, **dela, "empresa": conta["empresa"], "estoque_csv": pasta / "estoque.csv", "pasta_saida": pasta / "saida"}


# ---------- WhatsApp ----------
def do_aviso(payload: dict, lista: str) -> list[dict]:
    """O que veio num aviso da Meta: "messages" (mensagens), "contacts" (quem mandou) ou "statuses" (situação das respostas)."""
    return [x for entry in payload.get("entry", []) for change in entry.get("changes", [])
            for x in change.get("value", {}).get(lista, [])]


def extrair_mensagens(payload: dict) -> list[dict]:
    msgs = []
    perfis = {c.get("user_id") or c.get("wa_id"): c.get("profile", {}) for c in do_aviso(payload, "contacts")}
    for m in do_aviso(payload, "messages"):
        tipo = m.get("type")
        anexo = m.get(tipo, {}) if tipo in ("image", "document", "audio") else {}
        # quem usa nome de usuário pode vir sem telefone, só com um código; e o celular do Brasil, sem o 9 da frente
        de = re.sub(r"^(55\d\d)([6-9]\d{7})$", r"\g<1>9\2", m.get("from") or m.get("from_user_id") or "")
        perfil = perfis.get(m.get("from_user_id") or m.get("from"), {})
        msgs.append({
            "id": m.get("id"), "de": de, "tipo": tipo, "nome": perfil.get("name", ""),
            "numero": de if de.isdigit() else "@" + perfil["username"] if perfil.get("username") else "",
            "texto": m.get("text", {}).get("body", "") or anexo.get("caption", ""),
            "media_id": anexo.get("id"), "mime": anexo.get("mime_type", ""),
            "arquivo": anexo.get("filename", ""),
        })
    return msgs


def _graph(url: str, dados: bytes | None = None, tipo: str = "application/json", cru: bool = False):
    req = urllib.request.Request(url, data=dados, headers={"Authorization": f"Bearer {os.environ['WHATSAPP_TOKEN']}"})
    if dados is not None:
        req.add_header("Content-Type", tipo)
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            corpo = r.read()
    except urllib.error.HTTPError as e:  # o motivo (token vencido, número não registrado...) vem no corpo
        raise RuntimeError(f"a Meta recusou ({e.code}): {e.read(500).decode(errors='replace')}") from None
    return corpo if cru else json.loads(corpo)


def baixar_midia(media_id: str) -> bytes:
    info = _graph(f"{GRAPH}/{media_id}")
    return _graph(info["url"], cru=True)


def _enviar(para: str, tipo: str, conteudo: dict):
    # sem o + a Meta pode pôr outro 55 na frente; quem esconde o telefone tem um código ("BR.1349…") no lugar dele
    endereco = {"to": f"+{para}"} if para.isdigit() else {"recipient": para}
    corpo = {"messaging_product": "whatsapp", **endereco, "type": tipo, tipo: conteudo}
    _graph(f"{GRAPH}/{os.environ['WHATSAPP_PHONE_ID']}/messages", json.dumps(corpo).encode())


def enviar_texto(para: str, texto: str):
    if os.environ.get("DRY_RUN"):
        print(f"[DRY_RUN] para {para}: {texto}")
        return
    # a Meta recusa texto com mais de 4096 letras
    for parte in textwrap.wrap(texto, 4000, replace_whitespace=False, drop_whitespace=False, break_on_hyphens=False):
        _enviar(para, "text", {"body": parte})


def enviar_documento(para: str, caminho: Path, legenda: str):
    if os.environ.get("DRY_RUN"):
        print(f"[DRY_RUN] para {para}: {caminho.name} | {legenda}")
        return
    mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    sep = uuid.uuid4().hex
    partes = [
        f'--{sep}\r\nContent-Disposition: form-data; name="messaging_product"\r\n\r\nwhatsapp\r\n'.encode(),
        f'--{sep}\r\nContent-Disposition: form-data; name="type"\r\n\r\n{mime}\r\n'.encode(),
        f'--{sep}\r\nContent-Disposition: form-data; name="file"; filename="{caminho.name}"\r\n'
        f"Content-Type: {mime}\r\n\r\n".encode(),
        caminho.read_bytes(), f"\r\n--{sep}--\r\n".encode(),
    ]
    midia = _graph(f"{GRAPH}/{os.environ['WHATSAPP_PHONE_ID']}/media", b"".join(partes), f"multipart/form-data; boundary={sep}")
    _enviar(para, "document", {"id": midia["id"], "filename": caminho.name, "caption": legenda})


# ---------- leitura do pedido ----------
def transcrever(dados: bytes) -> str:
    """Áudio do WhatsApp (ogg/opus) → texto, offline, com faster-whisper."""
    global _whisper
    with _whisper_lock:  # um modelo só na memória e uma transcrição por vez
        if _whisper is None:
            from faster_whisper import WhisperModel
            _whisper = WhisperModel(os.environ.get("WHISPER_MODELO", "small"), device="cpu", compute_type="int8")
        partes, _ = _whisper.transcribe(io.BytesIO(dados), language="pt", vad_filter=True)
        return " ".join(p.text.strip() for p in partes)


def conteudo_do_pedido(msg: dict) -> list[dict]:
    """Mensagem do WhatsApp → blocos de conteúdo para o Claude."""
    dados = baixar_midia(msg["media_id"]) if msg["media_id"] else None
    return blocos_de(dados, msg["mime"], msg["arquivo"], msg["texto"])


def blocos_de(dados: bytes | None, mime: str, arquivo: str, texto: str = "") -> list[dict]:
    """Arquivo e/ou texto do pedido → blocos de conteúdo para o Claude."""
    blocos = []
    if dados:
        mime = mime.split(";")[0].strip()
        if arquivo.lower().endswith((".opus", ".ogg", ".m4a", ".mp3", ".wav")):
            mime = "audio/" + arquivo.rsplit(".", 1)[1].lower()  # celular costuma mandar áudio sem tipo
        elif not mime or mime == "application/octet-stream":
            mime = mimetypes.guess_type(arquivo)[0] or ""
        if mime.startswith("audio/"):
            blocos.append({"type": "text", "text": "Transcrição automática de um áudio do cliente:\n" + transcrever(dados)})
        elif mime.startswith("image/"):
            blocos.append({"type": "image", "source": {"type": "base64", "media_type": mime,
                                                       "data": base64.standard_b64encode(dados).decode()}})
        elif mime == "application/pdf":
            blocos.append({"type": "document", "source": {"type": "base64", "media_type": mime,
                                                          "data": base64.standard_b64encode(dados).decode()}})
        elif arquivo.lower().endswith(".xlsx"):
            wb = load_workbook(io.BytesIO(dados), read_only=True, data_only=True)
            linhas = ["\t".join("" if c is None else str(c) for c in row) for ws in wb for row in ws.iter_rows(values_only=True)]
            blocos.append({"type": "text", "text": "Planilha do cliente:\n" + "\n".join(linhas)})
        elif mime.startswith("text/") or arquivo.lower().endswith(".csv"):
            blocos.append({"type": "text", "text": dados.decode("utf-8", errors="replace")})
        else:
            raise ValueError(f"tipo de arquivo não suportado: {mime or arquivo}")
    if texto:
        blocos.append({"type": "text", "text": texto})
    return blocos


def perguntar(prompt: str, schema: dict, blocos: list[dict]) -> dict:
    """Pergunta ao Claude e recebe a resposta no formato do schema."""
    client = anthropic.Anthropic()
    resp = client.beta.messages.create(
        model="claude-opus-5-5",
        max_tokens=16000,
        betas=["server-side-fallback-2026-07-01"],
        fallbacks="default",
        output_config={"effort": "low", "format": {"type": "json_schema", "schema": schema}},
        system=prompt,
        messages=[{"role": "user", "content": blocos}],
    )
    if resp.stop_reason == "refusal":
        raise ValueError("o modelo recusou o pedido")
    if resp.stop_reason == "max_tokens":
        raise ValueError("pedido grande demais, mande em partes")
    texto = next(b.text for b in resp.content if b.type == "text")
    return json.loads(texto)


def extrair_itens(blocos: list[dict]) -> dict:
    return perguntar(PROMPT, SCHEMA, blocos)


def escolher(texto: str) -> list[dict]:
    """Itens sem código, cada um com os produtos parecidos → o que serve em cada item."""
    return perguntar(PROMPT_ESCOLHA, SCHEMA_ESCOLHA, [{"type": "text", "text": texto}])["escolhas"]


# ---------- estoque e planilha ----------
def normalizar(codigo: str) -> str:
    return re.sub(r"[\s.\-/]", "", codigo).upper()


def arquivo_estoque() -> Path:
    return BASE / cfg()["estoque_csv"]


def carregar_estoque() -> dict:
    if not arquivo_estoque().exists():
        raise ValueError('falta o relatório de estoque e preços. O gerente envia em "Atualizar estoque e preços", nesta tela')
    with open(arquivo_estoque(), encoding="utf-8-sig", newline="") as f:
        return {normalizar(r["codigo"]): r for r in csv.DictReader(f, delimiter=";")}


def num(valor: str):
    try:
        return float(valor.replace(".", "").replace(",", ".")) if valor else None
    except ValueError:
        return None


def _chave(texto) -> str:
    sem_acento = unicodedata.normalize("NFKD", str(texto or "")).replace("⁄", "/").encode("ascii", "ignore").decode()  # ½ → 1/2
    return sem_acento.strip().lower()


def atualizar_estoque(dados: bytes, arquivo: str) -> int:
    """Troca o estoque pelo relatório enviado (CSV ou XLSX). Valida tudo antes de gravar."""
    if arquivo.lower().endswith(".xlsx"):
        ws = load_workbook(io.BytesIO(dados), read_only=True, data_only=True).active
        linhas = [list(r) for r in ws.iter_rows(values_only=True)]
    else:
        texto = dados.decode("utf-8-sig", errors="replace")
        dialeto = csv.Sniffer().sniff(texto.splitlines()[0], delimiters=";,\t")
        linhas = list(csv.reader(io.StringIO(texto), dialeto))
    if not linhas:
        raise ValueError("arquivo vazio")
    nomes = {k: _chave(v) for k, v in cfg().get("cabecalhos_estoque", {}).items()}
    cab = [_chave(c) for c in linhas[0]]
    faltando = [k for k in ("codigo", "descricao", "preco", "estoque") if nomes.get(k, k) not in cab]
    if faltando:
        raise ValueError(f"não achei as colunas: {', '.join(faltando)}")
    idx = {k: cab.index(nomes.get(k, k)) for k in ("codigo", "descricao", "preco", "estoque")}

    def br(v):  # número da planilha → texto no formato que num() lê (vírgula decimal)
        return f"{v:.2f}".replace(".", ",") if isinstance(v, float) else ("" if v is None else str(v))

    itens = [{k: br(r[i]) if i < len(r) else "" for k, i in idx.items()} for r in linhas[1:]]
    itens = [i for i in itens if i["codigo"].strip()]
    if not itens:
        raise ValueError("nenhum produto com código")
    destino = arquivo_estoque()
    temp = destino.with_suffix(".novo")
    with open(temp, "w", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, ["codigo", "descricao", "preco", "estoque"], delimiter=";")
        w.writeheader()
        w.writerows(itens)
    if destino.exists():
        os.replace(destino, destino.with_suffix(".anterior.csv"))  # guarda a versão anterior
    os.replace(temp, destino)
    return len(itens)


def palavras(texto: str) -> list[str]:
    """Palavras, números e sinais de um nome, na ordem, sem acento, pontuação nem "de", "com"..."""
    partes = re.findall(r"\+|(?<![a-z\d])-(?=\d)|\d+(?:[.,/]\d+)*|[a-z]+", re.sub("['’]", "", _chave(texto)))
    return [p.replace(",", ".") for p in partes if p not in {"de", "da", "do", "das", "dos", "com", "para", "em"}]


def termos(texto: str) -> set[str]:
    """As palavras de um nome e o começo delas: SOLD e SOLDÁVEL têm "sold*" em comum."""
    partes = palavras(texto)
    return set(partes) - {"e", "+", "-"} | {p[:4] + "*" for p in partes if p.isalpha() and len(p) > 3}


def termos_do_pedido(item: dict) -> set[str]:
    """Inclui as 3 primeiras letras de cada palavra: o cliente escreve ESGOTO e o cadastro, ESG."""
    t = termos(f"{item['codigo']} {item['descricao']} {item['busca']}")
    return t | {p[:3] for p in t if p.isalpha() and len(p) > 3}


def indice(estoque: dict) -> dict[str, list[str]]:
    """Termo → produtos que têm esse termo no nome."""
    onde = defaultdict(list)
    for chave, cad in estoque.items():
        for t in termos(cad["descricao"]):
            onde[t].append(chave)
    return onde


def parecidos(procurados: set[str], estoque: dict, onde: dict[str, list[str]]) -> list[dict]:
    """Os 8 produtos com mais termos em comum com o pedido; termo raro no estoque vale mais."""
    pontos = Counter()
    for t in procurados:
        for chave in onde.get(t, ()):
            pontos[chave] += math.log(1 + len(estoque) / len(onde[t]))
    ordem = sorted(pontos, key=lambda c: (-pontos[c], len(estoque[c]["descricao"])))
    return [estoque[c] for c in ordem[:8]]


def rotulo(cad: dict) -> str:
    return f"{cad['descricao']} (cód. {cad['codigo']}, R$ {cad['preco'] or '?'}, estoque {cad['estoque'] or '?'})"


def mesmo_nome(item: dict, cad: dict) -> bool:
    """Alguma palavra em comum, ou nada para comparar. Só a medida igual (50MM) não conta."""
    comuns = termos_do_pedido(item) & termos(cad["descricao"])
    return not item["descricao"] or not cad["descricao"] or any(len(t) > 2 and not t[0].isdigit() for t in comuns)


def mesmo_codigo(item: dict, cad: dict) -> bool:
    """O código pedido é o do produto ou está escrito no nome dele (loja com código próprio). Pedido sem código também passa."""
    codigo = normalizar(item["codigo"])
    return codigo == normalizar(cad["codigo"]) or codigo in normalizar(cad["descricao"])


def para_tela(cad: dict) -> dict:
    return {**cad, "valor": num(cad["preco"]), "saldo": num(cad["estoque"])}


def arquivo_escolhas() -> Path:
    return arquivo_estoque().with_name("escolhas.json")


def carregar_escolhas() -> dict:
    """O que os vendedores da loja escolheram da última vez: pedido → {"produto", "nome", "depende"}."""
    try:
        return json.loads(arquivo_escolhas().read_text(encoding="utf-8"))
    except (FileNotFoundError, ValueError):  # ainda não existe, ou estragou: aprende de novo
        return {}


def chave_escolha(item: dict) -> str:
    """O que precisa ser igual para valer a escolha de outro pedido: código, nome e unidade. "" se não sabe ler o nome."""
    nome = " ".join(palavras(f"{item['codigo']} {item['descricao']}"))
    return nome and f"{nome}|{_chave(item['unidade'])}"


def lembrar(itens: list[dict]):
    """Guarda o que o vendedor escolheu na tela, para o próximo pedido igual."""
    # shortcut: um arquivo relido a cada pedido e regravado a cada escolha nova; passar para SQLite se chegar a dezenas de milhares
    with _escolhas_lock:
        antes = carregar_escolhas()
        escolhas = dict(antes)
        for i in itens:
            chave = chave_escolha(i)
            # quantidade corrigida é sinal de outra unidade (galão, litro): sem pergunta, o próximo sairia com a conta errada
            if (i["tocado"] and not i["produto"]) or (i["quantidade"] != i["pedida"] and not i["depende"]):
                escolhas.pop(chave, None)
            elif i["tocado"] and chave:
                nome = next(o["descricao"] for o in i["opcoes"] if o["codigo"] == i["produto"])
                escolhas[chave] = {"produto": i["produto"], "nome": nome, "depende": i["depende"]}
        if escolhas != antes:
            contas.gravar(arquivo_escolhas(), escolhas)


def cotar(itens: list[dict]) -> tuple[list[dict], list[str]]:
    """Acha no estoque o produto de cada item, pelo código ou pelo nome. Devolve os itens e os avisos.

    Cada item ganha "produto" (código no cadastro; None = sem preço), "duvida" e "opcoes" para o vendedor escolher.
    Achado pelo nome não tem dúvida, mas leva as opções para trocar: ele primeiro e depois os parecidos.
    Achado pelo código não tem opções: o produto vai em "cadastro", para a tela mostrar o pedido inteiro.
    "lembrado" é o que o vendedor escolheu da última vez para um pedido igual. Já vem em "produto", sem perguntar à IA, se ela não
    tinha dúvida; se tinha ("depende"), a resposta muda com o cliente: a pergunta é feita de novo, com o lembrado em primeiro.
    A tela devolve os mesmos itens a planilha() e lembrar(), com "produto" e "quantidade" corrigidos, "tocado" no que foi escolhido
    e "corrigido" no que o vendedor digitou de novo.
    Pelo nome, o Claude só aponta números da lista que o programa montou: produto e preço vêm sempre do estoque.
    """
    estoque, vagas, conferir = carregar_estoque(), cfg()["linha_final"] - cfg()["linha_inicial"] + 1, []
    if len(itens) > vagas:
        conferir.append(f"pedido com {len(itens)} itens, o modelo só tem {vagas} linhas: o excedente ficou fora")
        itens = itens[:vagas]
    do_codigo = [estoque.get(normalizar(i["codigo"])) if i["codigo"] else None for i in itens]
    achados = [cad if cad and mesmo_nome(i, cad) else None for i, cad in zip(itens, do_codigo)]
    # código igual com nome de outra coisa pode ser o número interno do cliente: sem preço até alguém conferir
    opcoes = {n: [do_codigo[n]] if do_codigo[n] else [] for n, cad in enumerate(achados) if not cad}
    with _escolhas_lock:
        escolhas_feitas = carregar_escolhas()
    perguntas, lembrados, dependem, trocas = {}, {}, set(), {}  # trocas: item → parecidos que podem ir no lugar do achado

    # shortcut: índice refeito a cada pedido (0,2 s com 50 mil produtos); guardar em memória se o estoque for bem maior
    onde = indice(estoque) if opcoes else {}
    lista, ofertas = [], {}  # ofertas: número do produto na lista → (item, produto)
    for n in opcoes:
        i = itens[n]
        candidatos = parecidos(termos_do_pedido(i), estoque, onde)
        trocas[n] = [cad for cad in candidatos if mesmo_nome(i, cad)]
        feita = escolhas_feitas.get(chave_escolha(i))
        cad = estoque.get(normalizar(feita["produto"])) if feita else None
        if cad and cad["descricao"] == feita["nome"]:  # senão, o código passou para outro produto
            lembrados[n] = cad
            opcoes[n] = [cad] + [outro for outro in (opcoes if feita["depende"] else trocas)[n] if outro != cad]
            if not feita["depende"]:
                achados[n] = cad
                continue
            dependem.add(n)
        if do_codigo[n] and do_codigo[n] not in candidatos:
            candidatos.insert(0, do_codigo[n])
        if candidatos:
            lista.append(f"Item {n + 1}: {i['codigo']} {i['descricao']}, quantidade {i['quantidade']} {i['unidade']}")
        for cad in candidatos:
            ofertas[len(ofertas) + 1] = (n, cad)
            lista.append(f"{len(ofertas)}) {cad['descricao']}")
    try:
        escolhas = escolher("\n".join(lista)) if lista else []
    except (anthropic.AnthropicError, ValueError) as e:  # os itens achados pelo código não se perdem
        print(f"erro na busca pelo nome: {e!r}")
        escolhas = []
        conferir.append("não consegui procurar pelo nome agora: os itens sem código ficaram sem preço")

    for e in escolhas:
        n = e["item"] - 1
        servem = [ofertas[o][1] for o in dict.fromkeys(e["opcoes"]) if o in ofertas and ofertas[o][0] == n][:4]
        if not servem or achados[n]:
            continue
        certo = len(servem) == 1 and not e["duvida"] and lembrados.get(n, servem[0]) == servem[0]
        if not certo:
            dependem.add(n)
        # código diferente do pedido pode ser outra peça de mesmo nome, então nunca põe o preço sozinho
        if certo and mesmo_codigo(itens[n], servem[0]):
            achados[n], outros = servem[0], trocas[n]
        else:
            perguntas[n], outros = e["duvida"], opcoes[n]
        opcoes[n] = servem + [cad for cad in outros if cad not in servem]

    itens = [{**i, "pedida": i["quantidade"], "produto": cad["codigo"] if cad else None, "tocado": False, "duvida": "", "opcoes": [],
              "cadastro": para_tela(cad) if n not in opcoes else None,
              "lembrado": lembrados[n]["codigo"] if n in lembrados else None, "depende": n in dependem}
             for n, (i, cad) in enumerate(zip(itens, achados))]
    for n, servem in opcoes.items():
        servem.sort(key=lambda cad: cad != lembrados.get(n))  # o lembrado primeiro, o resto na ordem em que estava
        itens[n]["opcoes"] = [para_tela(cad) for cad in servem]
        if not achados[n]:
            motivo = "o código bate, mas o nome não" if do_codigo[n] else "não achei no estoque"
            pergunta = perguntas.get(n) or ("Seria este?" if len(servem) == 1 else "Qual destes?")
            itens[n]["duvida"] = motivo if not servem else f"{motivo}. {pergunta}" if itens[n]["codigo"] else pergunta
    return itens, conferir


def corrigir(texto: str) -> dict:
    """O código ou nome que o vendedor digitou no lugar de um item → o que muda nele, no formato de cotar(). Sem IA: quem escolhe é ele.

    "depende": o produto tocado aqui só é lembrado como sugestão, porque pode ter sido a leitura do pedido que errou.
    """
    texto, estoque = texto.strip(), carregar_estoque()
    certo = estoque.get(normalizar(texto))
    servem = parecidos(termos_do_pedido({"codigo": "", "descricao": texto, "busca": ""}), estoque, indice(estoque))
    if certo:
        servem = [certo] + [cad for cad in servem if cad != certo]
    return {"corrigido": texto, "produto": certo["codigo"] if certo else None, "tocado": bool(certo), "lembrado": None, "depende": True,
            "duvida": "" if certo else "É algum destes?" if servem else "não achei no estoque",
            "opcoes": [para_tela(cad) for cad in servem]}


def em_texto(itens: list[dict]) -> list[str]:
    """Itens de cotar() → lista de conferir do WhatsApp (no site o vendedor toca na opção)."""
    linhas, pelo_nome = [], ["Achei pelo nome, confira:"]
    for i in itens:
        nome = i["codigo"] or i["descricao"]
        opcoes = [rotulo(o) + ", escolhido da última vez" * (o["codigo"] == i["lembrado"]) for o in i["opcoes"]]
        if i["duvida"]:
            sem_preco = "sem preço. " if opcoes and not i["codigo"] else ""
            linhas.append("\n• ".join([f"{nome}: {sem_preco}{i['duvida']}", *opcoes]))
        elif opcoes:
            pelo_nome.append(f"{nome} → {opcoes[0]}")
    return linhas + (["\n• ".join(pelo_nome)] if len(pelo_nome) > 1 else [])


def reais(valor: float) -> str:
    centavos = Decimal(str(valor)).quantize(Decimal("0.01"), ROUND_HALF_UP)  # meio centavo para cima, como na tela e no Excel
    return "R$ " + f"{centavos:,}".translate(str.maketrans(",.", ".,"))


def como_sai(item: dict, estoque: dict) -> tuple[str, str, float | None, dict | None]:
    """Código, nome, preço e cadastro de um item no orçamento. Saem sempre do cadastro, pelo código em "produto"."""
    cad = estoque.get(normalizar(item["produto"])) if item["produto"] else None
    if item["produto"] and not cad:
        raise ValueError(f"o produto {item['produto']} saiu do estoque, mande o pedido de novo")
    if not cad:
        return ("", item["corrigido"], None, None) if item.get("corrigido") else (item["codigo"], item["descricao"], None, None)
    # opção escolhida no lugar de um código que não existe: vale o código do produto que tem esse preço
    codigo = item["codigo"] if item["codigo"] and mesmo_codigo(item, cad) else cad["codigo"]
    return codigo, cad["descricao"], num(cad["preco"]), cad


def texto_para_colar(itens: list[dict]) -> str:
    """Itens de cotar() → o orçamento que o vendedor cola na conversa do cliente. O asterisco é o negrito do WhatsApp."""
    if not itens:
        raise ValueError("o orçamento está vazio")
    estoque, linhas, precos = carregar_estoque(), [], []
    for item in itens:
        codigo, nome, preco, _ = como_sai(item, estoque)
        if item["codigo"] and normalizar(codigo) not in normalizar(nome):  # o código só interessa a quem pediu por ele
            nome = f"{codigo} {nome}"
        quantidade = float(item["quantidade"])
        linha = f"• {quantidade:.3f}".rstrip("0").rstrip(".").replace(".", ",") + f" × {nome}: "
        if preco is None:
            linhas.append(linha + "preço a confirmar")
            continue
        precos.append(quantidade * preco)
        linhas.append(linha + reais(preco) + (f" = {reais(precos[-1])}" if quantidade != 1 else ""))
    if precos:
        linhas += ["", f"*Total: {reais(sum(precos))}*" + " (sem os itens a confirmar)" * (len(precos) < len(itens))]
    return "\n".join(["*Orçamento*", "", *linhas])


def planilha(itens: list[dict], para: str) -> Path:
    """Itens de cotar() → modelo preenchido."""
    modelo, estoque = cfg(), carregar_estoque()
    col, linhas = modelo["colunas"], range(modelo["linha_inicial"], modelo["linha_final"] + 1)
    if len(itens) > len(linhas):
        raise ValueError(f"o orçamento tem {len(itens)} itens e a planilha só tem {len(linhas)} linhas")
    wb = load_workbook(BASE / modelo["modelo_xlsx"])
    ws = wb.active

    def escrever(onde, texto):
        ws[onde].value, ws[onde].data_type = texto, "s"  # texto do cliente que começa com "=" não vira fórmula

    ws[modelo["celula_data"]] = date.today().strftime("%d/%m/%Y")
    if modelo["celula_empresa"]:
        escrever(modelo["celula_empresa"], modelo["empresa"])
    for linha, item in zip(linhas, itens):
        codigo, descricao, preco, cad = como_sai(item, estoque)
        escrever(f"{col['codigo']}{linha}", codigo)
        escrever(f"{col['descricao']}{linha}", descricao)
        ws[f"{col['qtd']}{linha}"] = float(item["quantidade"])
        ws[f"{col['estoque']}{linha}"] = num(cad["estoque"]) if cad else None
        if preco is not None:
            ws[f"{col['preco']}{linha}"] = preco
            ws[f"{col['total']}{linha}"] = f"={col['qtd']}{linha}*{col['preco']}{linha}"
    pasta = BASE / modelo["pasta_saida"]
    pasta.mkdir(exist_ok=True)
    saida = pasta / f"Orcamento_{date.today():%Y-%m-%d}_{re.sub(r'[^a-z0-9]', '', _chave(para))}_{uuid.uuid4().hex[:4]}.xlsx"
    wb.save(saida)
    return saida


# ---------- pagamento (Asaas) ----------
PAGO = ("RECEIVED", "CONFIRMED", "RECEIVED_IN_CASH", "DUNNING_RECEIVED")  # Pix; cartão e boleto; baixa à mão; negativado que pagou
TOLERANCIA = 5  # dias depois do vencimento até suspender: dá tempo de o boleto cair
SUSPENSO = "Acesso suspenso: falta o pagamento da mensalidade. Fale com o gerente."
_pagamentos_lock = threading.RLock()


def carregar_pagamentos() -> dict:
    """Assinatura de cada loja → cobrança → como ela está, com os nomes que o Asaas usa."""
    arquivo = contas.DADOS / "pagamentos.json"
    with _pagamentos_lock:
        return json.loads(arquivo.read_text(encoding="utf-8")) if arquivo.exists() else {}


def anotar_pagamento(cobranca: dict):
    """Guarda como está a mensalidade que o Asaas avisou. Cobrança avulsa (ex.: implantação) não tem assinatura e não conta."""
    if not cobranca.get("subscription"):
        return
    with _pagamentos_lock:
        tudo = carregar_pagamentos()
        do_cliente = tudo.setdefault(cobranca["subscription"], {})
        do_cliente[cobranca["id"]] = {k: cobranca.get(k) for k in ("description", "dueDate", "value", "status", "invoiceUrl")}
        if cobranca.get("deleted"):
            del do_cliente[cobranca["id"]]
        contas.gravar(contas.DADOS / "pagamentos.json", tudo)


def limite_de_vendedores() -> int | None:
    return CFG["planos"].get(contas.atual().get("plano"), {}).get("vendedores")  # conta de cortesia não tem plano nem limite


def mensalidade_pendente() -> dict | None:
    """None se o acesso está liberado; senão, a mensalidade a pagar ({} se não há nenhuma em aberto)."""
    conta = contas.atual()
    if conta.get("cortesia"):
        return None
    cobrancas = sorted(carregar_pagamentos().get(conta.get("assinatura"), {}).values(), key=lambda c: c["dueDate"])
    pagas = [c["dueDate"] for c in cobrancas if c["status"] in PAGO]
    # shortcut: cada cobrança paga vale um mês (31 dias, o maior deles); guardar o período se um dia houver plano anual
    if pagas and date.today() <= date.fromisoformat(pagas[-1]) + timedelta(days=31 + TOLERANCIA):
        return None
    return next((c for c in cobrancas if c["status"] in ("PENDING", "OVERDUE")), {})


def moldura(miolo: str) -> str:
    """Uma tela com o cabeçalho e a aparência da tela do orçamento."""
    return (BASE / "pagina.html").read_text(encoding="utf-8").split("<main")[0] + miolo + "\n</body>\n</html>"


def tela_de_conta(qual: str) -> str:
    """A tela de "entrar" ou a de "criar-conta". As duas moram em conta.html e usam o mesmo script."""
    planos = "".join(f"""<label class="opcao"><input type="radio" name="plano" value="{nome}" required><span>{nome}
      <small><b>{reais(p["valor"])}</b> por mês · até {p["vendedores"]} vendedores</small></span></label>""" for nome, p in CFG["planos"].items())
    html = (BASE / "conta.html").read_text(encoding="utf-8").replace("<!-- planos -->", planos)
    return moldura(re.search(f'<main id="{qual}".*?</main>', html, re.S)[0] + html[html.rindex("<script>"):])


def criar_conta(d: dict):
    """A conta e a mensalidade dela no Asaas. Se a cobrança não sair, a conta não fica."""
    plano = CFG["planos"].get(d["plano"])
    if not plano:
        raise ValueError("escolha um plano")
    loja = contas.criar(d["empresa"], d["documento"], d["nome"], d["email"], d["senha"], plano=d["plano"])
    try:
        conta = contas.da_loja(loja)
        assinatura, cobrancas = assinar.criar(
            os.environ["ASAAS_CHAVE"], conta["empresa"], conta["documento"], next(iter(conta["usuarios"])), re.sub(r"\D", "", d["celular"]),
            f"FastQuote {d['plano']}", plano["valor"], date.today() + timedelta(days=3))  # 3 dias: dá tempo de pagar o boleto
    except Exception:
        contas.desfazer(loja)
        raise
    contas.mudar(loja, lambda conta: conta.update(assinatura=assinatura))
    for cobranca in cobrancas:  # sem esperar o aviso do Asaas, para o link já aparecer na primeira tela
        anotar_pagamento(cobranca)


def pagina_suspensa(pendente: dict, gerente: bool) -> str:
    """A tela do orçamento com o aviso no lugar do pedido. Abre sozinha quando o pagamento cai."""
    if not gerente:
        cartao = "<h3>Fale com o gerente</h3><p>O link para pagar aparece quando o gerente entra nesta tela.</p>"
    elif not pendente:
        cartao = "<h3>Nenhuma mensalidade em aberto</h3><p>Fale com o suporte do FastQuote.</p>"
    else:
        cartao = f"""<h3>Mensalidade de {reais(pendente["value"])}</h3><p>Vencimento: {date.fromisoformat(pendente["dueDate"]):%d/%m/%Y}</p>
    <a class="bt" href="{escape(pendente["invoiceUrl"])}" target="_blank" rel="noopener">Pagar agora</a>"""
    return moldura(f"""<main class="wrap conta-nova">
  <h1>Falta o pagamento</h1>
  <p>O acesso abre sozinho assim que o pagamento for confirmado. Pix e cartão liberam na hora; boleto, quando o banco avisar.</p>
  <section class="cartao">{cartao}</section>
  <p><button class="link" onclick="fetch('/sair', {{ method: 'POST' }}).then(() => location.assign('/'))">Sair</button></p>
</main>
<script>setInterval(async () => {{ if ((await fetch("/entrar")).ok) location.reload(); }}, 15000);</script>""")


# ---------- fluxo ----------
def ler_pedido(blocos: list[dict]) -> tuple[list[dict], list[str]]:
    """Pedido → itens de cotar() e avisos. Sem itens, o motivo vem nos avisos."""
    carregar_estoque()  # loja que ainda não mandou o estoque: para aqui, sem gastar IA
    lido = extrair_itens(blocos)
    itens, avisos = cotar(lido["itens"])
    return itens, avisos + ([lido["observacao"]] if lido.get("observacao") else [])


def processar(msg: dict, conta: dict, usuario: dict):
    de = msg["de"]
    contas.atender(conta)
    try:
        if msg["tipo"] not in ("text", "image", "document", "audio"):
            return
        if mensalidade_pendente() is not None:
            enviar_texto(de, SUSPENSO)
            return
        if msg["tipo"] == "document" and "ESTOQUE" in msg["texto"].upper():
            if not usuario["gerente"]:
                enviar_texto(de, "Este número não pode atualizar o estoque. Fale com o gerente.")
                return
            try:
                n = atualizar_estoque(baixar_midia(msg["media_id"]), msg["arquivo"])
            except (ValueError, csv.Error) as e:
                enviar_texto(de, f"Estoque NÃO atualizado ({e}). O estoque anterior continua valendo.")
                return
            enviar_texto(de, f"Estoque atualizado: {n} produtos. Os próximos orçamentos já usam esses valores.")
            return
        blocos = conteudo_do_pedido(msg)
        if not blocos:
            return
        itens, avisos = ler_pedido(blocos)
        if not itens:
            enviar_texto(de, "Não encontrei itens nessa mensagem. " + " ".join(avisos))
            return
        enviar_documento(de, planilha(itens, usuario["nome"]), f"{len(itens)} itens. Confira antes de enviar ao cliente.")
        avisos = em_texto(itens) + avisos
        if avisos:
            enviar_texto(de, "Conferir:\n- " + "\n- ".join(avisos))
    except Exception as e:  # o vendedor precisa saber que falhou, senão fica esperando
        print(f"erro na mensagem {msg['id']}: {e!r}")
        enviar_texto(de, "Não consegui montar esse orçamento. Tente de novo ou faça manualmente.")


# ---------- o WhatsApp que a loja usa com os clientes ----------
PAUSA = 60  # segundos sem outra mensagem até ler o pedido: o cliente manda em pedaços (texto, foto, áudio)
DIA = 24 * 3600  # um pedido fica guardado por uma semana; depois de resolvido, por um dia
# mensagem só com estas palavras não é pedido: nem vai para a IA
CONVERSA = set("oi ola bom boa dia tarde noite tudo bem e ok okay certo sim nao obrigado obrigada obg valeu vlw blz beleza perfeito show "
               "combinado fechado por favor pode ser aguardo".split())
_chegando, _chegando_lock = {}, threading.Lock()  # shortcut: só em memória; se o servidor reiniciar nesse minuto, o pedido fica só no WhatsApp
_pedidos_lock = threading.RLock()


def arquivo_pedidos() -> Path:
    return arquivo_escolhas().with_name("pedidos.json")


def carregar_pedidos() -> list[dict]:
    """Os pedidos que os clientes mandaram, do mais novo para o mais antigo. Os vencidos são apagados do arquivo aqui."""
    with _pedidos_lock:
        try:
            pedidos = json.loads(arquivo_pedidos().read_text(encoding="utf-8"))
        except (FileNotFoundError, ValueError):
            return []
        valem = [p for p in pedidos if time.time() - p["hora"] < (DIA if p["feito"] else 7 * DIA)]
        if len(valem) < len(pedidos):
            contas.gravar(arquivo_pedidos(), valem)
    return valem


def concluir_pedido(qual: str, vendedor: str, itens: list[dict] | None = None):
    """Marca quem resolveu o pedido. Se copiou ou baixou, guarda também como o orçamento ficou."""
    with _pedidos_lock:
        pedidos = carregar_pedidos()
        for p in pedidos:
            if p["id"] == qual:
                p.update(feito=vendedor, itens=itens or p["itens"])
                contas.gravar(arquivo_pedidos(), pedidos)


def receber_do_cliente(loja: str, msg: dict):
    """Junta as mensagens seguidas de um cliente da loja. Depois de PAUSA segundos sem outra, prepara o orçamento."""
    # shortcut: sem teto de pedidos por cliente; pôr um antes de publicar, porque cada leitura gasta IA
    quem = loja, msg["de"]
    with _chegando_lock:
        msgs, relogio = _chegando.get(quem, ([], None))
        if relogio:
            relogio.cancel()
        relogio = threading.Timer(PAUSA, preparar, quem)
        relogio.daemon = True
        _chegando[quem] = msgs + [msg], relogio
        relogio.start()


def preparar(loja: str, de: str):
    """O que o cliente mandou → orçamento pronto na tela da loja. Conversa sem pedido não aparece."""
    contas.atender(contas.da_loja(loja))
    with _chegando_lock:
        msgs, _ = _chegando.pop((loja, de), ([], None))
    so_conversa = not any(m["media_id"] for m in msgs) and set(palavras(" ".join(m["texto"] for m in msgs))) <= CONVERSA
    if so_conversa or mensalidade_pendente() is not None:
        return
    try:
        itens, avisos = ler_pedido([b for m in msgs for b in conteudo_do_pedido(m)])
        if not itens:
            return
    except Exception as e:  # aparece na lista assim mesmo, senão o pedido se perde sem ninguém saber
        print(f"erro no pedido de um cliente (loja {loja}): {e!r}")
        itens, avisos = [], ["Não consegui ler este pedido. Veja a conversa no WhatsApp e cole o pedido nesta tela."]
    pedido = {"id": uuid.uuid4().hex, "hora": time.time(), "nome": msgs[0]["nome"], "numero": msgs[0]["numero"], "feito": "",
              "itens": itens, "avisos": avisos}
    with _pedidos_lock:
        contas.gravar(arquivo_pedidos(), [pedido, *carregar_pedidos()])


_vezes, _vezes_lock = defaultdict(list), threading.Lock()  # shortcut: em memória; reiniciar o servidor zera a contagem


def demais(limites: dict[str, int], horas: float) -> bool:
    """Conta mais uma tentativa de cada chave, a não ser que alguma já tenha chegado ao limite nas últimas horas."""
    with _vezes_lock:  # conta antes de conferir a senha: muitas ao mesmo tempo também não escapam
        for chave in limites:
            _vezes[chave] = [t for t in _vezes[chave] if time.time() - t < horas * 3600]
        if any(len(_vezes[chave]) >= limite for chave, limite in limites.items()):
            return True
        for chave in limites:
            _vezes[chave].append(time.time())
        return False


LIMITE = 25 * 1024 * 1024  # maior arquivo aceito pelo site (o WhatsApp limita documentos a 100 MB)
HTML = "text/html; charset=utf-8"
# o que abre sem senha: a apresentação e o logo; nenhum outro arquivo da pasta sai pelo site
ABERTAS = {"/": ("layouts/a-catalogo.html", HTML), "/marca/logo.svg": ("layouts/marca/logo.svg", "image/svg+xml")}


class Servidor(BaseHTTPRequestHandler):
    def do_GET(self):
        rota = urlparse(self.path).path
        q = {k: v[0] for k, v in parse_qs(urlparse(self.path).query).items()}
        if "hub.mode" in q:  # verificação do webhook pela Meta
            ok = q.get("hub.mode") == "subscribe" and hmac.compare_digest(
                q.get("hub.verify_token", ""), os.environ.get("WHATSAPP_VERIFY_TOKEN", "\0"))
            self._responder(200 if ok else 403, q.get("hub.challenge", "") if ok else "")
        elif rota in ABERTAS:
            arquivo, tipo = ABERTAS[rota]
            self._responder(200, (BASE / arquivo).read_text(encoding="utf-8"), tipo)
        elif rota == "/criar-conta":
            self._responder(200, tela_de_conta("criar-conta"), HTML)
        elif rota not in ("/entrar", "/pedidos", "/equipe"):
            self._responder(404, "")
        elif usuario := self._logado():
            pendente = mensalidade_pendente()
            if pendente is not None:
                self._responder(402, pagina_suspensa(pendente, usuario["gerente"]), HTML)
            elif rota == "/entrar":
                self._responder(200, (BASE / "pagina.html").read_text(encoding="utf-8"), HTML)
            elif rota == "/equipe":
                self._equipe(usuario)
            else:
                self._pedidos(q.get("pedido"))

    def do_POST(self):
        rota = urlparse(self.path).path
        if rota in ("/orcamento", "/corrigir", "/planilha", "/texto", "/pedidos", "/equipe", "/estoque"):
            self._site(rota)
        elif rota in ("/entrar", "/criar-conta"):
            self._conta(rota)
        elif rota == "/sair":
            self._responder(200, "", cookie="")
        elif rota == "/pagamento":
            self._pagamento()
        else:
            self._webhook()

    def _pedidos(self, qual: str | None):
        """A lista do que chegou pelo WhatsApp, só com o resumo; ou um pedido inteiro, quando o vendedor abre."""
        pedidos = carregar_pedidos()
        if qual is None:
            resposta = [{**p, "itens": len(p["itens"]), "duvidas": sum(bool(i.get("duvida")) for i in p["itens"])} for p in pedidos]
        else:
            resposta = next((p for p in pedidos if p["id"] == qual), None)
        self._responder(404 if resposta is None else 200, json.dumps(resposta, ensure_ascii=False), "application/json")

    def _equipe(self, usuario: dict):
        """Quem entrou e, para o gerente, os vendedores da loja."""
        conta = contas.atual()
        vendedores = [{"nome": u["nome"], "email": email} for email, u in conta["usuarios"].items() if not u["gerente"]] if usuario["gerente"] else []
        self._responder(200, json.dumps({"nome": usuario["nome"], "empresa": conta["empresa"], "gerente": usuario["gerente"], "estoque": arquivo_estoque().exists(),
                                         "vendedores": vendedores, "limite": limite_de_vendedores()}, ensure_ascii=False), "application/json")

    def _conta(self, rota: str):
        """Entrar e criar conta. Deu certo: a resposta traz o cookie da sessão."""
        ip = self.headers.get("X-Forwarded-For", self.client_address[0]).split(",")[-1].strip()  # o último é o que o Caddy viu
        try:
            d = json.loads(self.rfile.read(min(int(self.headers.get("Content-Length", 0)), 10_000)))
            if rota == "/entrar":
                limites, horas = {f"entrar {ip}": 10, f"entrar {d['email'].strip().lower()}": 30}, 0.25
            else:
                limites, horas = {f"criar {ip}": 20}, 24  # cada conta nova cria uma cobrança
            if demais(limites, horas):
                self._responder(429, "Muitas tentativas. Espere um pouco e tente de novo.")
                return
            if rota == "/criar-conta":
                criar_conta(d)
            sessao = contas.entrar(d["email"], d["senha"])
            if sessao and rota == "/entrar":  # quem acerta não gasta tentativa
                for chave in limites:
                    _vezes[chave].pop()
        except ValueError as e:
            self._responder(422, f"Não deu certo: {e}.")
            return
        except Exception as e:  # Asaas fora do ar, chave que falta: a pessoa precisa saber que a conta não nasceu
            print(f"erro em {rota}: {e!r}")
            self._responder(500, "Não consegui agora. Tente de novo em alguns minutos.")
            return
        if sessao:
            self._responder(200, "", cookie=sessao)
        else:
            self._responder(401, "E-mail ou senha errados.")

    def _logado(self) -> dict | None:
        """O usuário da sessão, já com a loja dele escolhida. Sem sessão, responde e devolve None."""
        cookie = re.search(r"(?:^|; )sessao=([^;]+)", self.headers.get("Cookie", ""))
        achado = contas.da_sessao(cookie[1]) if cookie else None
        if achado:
            contas.atender(achado[0])
            return achado[1]
        if self.path.startswith("/entrar"):
            self._responder(401, tela_de_conta("entrar"), HTML)
        else:
            self._responder(401, "Você saiu do sistema. Atualize a página para entrar de novo.")

    def _site(self, rota: str):
        usuario = self._logado()
        if not usuario:
            return
        nome, loja = usuario["nome"], contas.atual()["id"]
        tamanho = int(self.headers.get("Content-Length", 0))
        if tamanho > LIMITE:
            self._responder(413, "Arquivo grande demais (máximo 25 MB).")
            return
        dados = self.rfile.read(tamanho)
        if mensalidade_pendente() is not None:
            self._responder(402, SUSPENSO)
            return
        arquivo = unquote(self.headers.get("X-Arquivo", ""))
        do_whatsapp = parse_qs(urlparse(self.path).query).get("pedido", [""])[0]  # vazio se o vendedor pôs o pedido no site
        try:
            if rota == "/pedidos":  # resolvido por fora (telefone, balcão) ou não era pedido
                concluir_pedido(do_whatsapp, nome)
                self._responder(200, "")
                return
            if rota in ("/estoque", "/equipe") and not usuario["gerente"]:
                self._responder(403, "Só o gerente pode fazer isso.")
                return
            if rota == "/estoque":
                n = atualizar_estoque(dados, arquivo)
                self._responder(200, f"Estoque atualizado: {n} produtos.")
                return
            if rota == "/equipe":
                d = json.loads(dados)
                if d.get("tirar"):
                    contas.tirar_vendedor(loja, d["email"])
                else:
                    contas.por_vendedor(loja, d["nome"], d["email"], d["senha"], limite_de_vendedores())
                self._responder(200, "")
                return
            if rota == "/orcamento":  # 1º passo: lê o pedido e devolve os itens, com as opções dos que têm dúvida
                blocos = blocos_de(dados, self.headers.get("Content-Type", ""), arquivo)
                if not blocos:
                    self._responder(422, "Mande um arquivo ou o texto do pedido.")
                    return
                itens, avisos = ler_pedido(blocos)
                if itens:
                    self._responder(200, json.dumps({"itens": itens, "avisos": avisos}, ensure_ascii=False), "application/json")
                else:
                    self._responder(422, "Não encontrei itens nesse pedido. " + " ".join(avisos))
                return
            if rota == "/corrigir":  # entre um passo e outro, para cada item que o vendedor quiser corrigir
                self._responder(200, json.dumps(corrigir(dados.decode()), ensure_ascii=False), "application/json")
                return
            itens = json.loads(dados)  # 2º passo: os mesmos itens, com o que o vendedor escolheu
            texto = texto_para_colar(itens) if rota == "/texto" else None
            caminho = planilha(itens, nome) if texto is None else None
            try:
                lembrar(itens)
                concluir_pedido(do_whatsapp, nome, itens)
            except Exception as e:  # o orçamento já está pronto: não pode se perder por causa disso
                print(f"erro ao guardar as escolhas (loja {loja}): {e!r}")
        except (ValueError, csv.Error) as e:
            self._responder(422, f"Não deu certo: {e}")
            return
        except Exception as e:  # erro inesperado (rede, API): o vendedor precisa saber
            print(f"erro no site (loja {loja}): {e!r}")
            self._responder(500, "Não consegui montar esse orçamento. Tente de novo ou faça manualmente.")
            return
        if texto is not None:
            self._responder(200, texto)
            return
        self.send_response(200)
        self.send_header("Content-Type", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        self.send_header("Content-Disposition", f'attachment; filename="{caminho.name}"')
        self.end_headers()
        self.wfile.write(caminho.read_bytes())

    def _pagamento(self):
        corpo = self.rfile.read(min(int(self.headers.get("Content-Length", 0)), LIMITE))
        token = os.environ.get("ASAAS_TOKEN", "")
        if not token or not hmac.compare_digest(self.headers.get("asaas-access-token", "").encode(), token.encode()):
            self._responder(403, "")
            return
        anotar_pagamento(json.loads(corpo).get("payment") or {})
        self._responder(200, "ok")  # só depois de gravar: sem o 200 o Asaas manda de novo (e para a fila após 15 falhas seguidas)

    def _webhook(self):
        corpo = self.rfile.read(min(int(self.headers.get("Content-Length", 0)), LIMITE))
        # o número da própria loja: a Gupshup repassa os avisos da Meta sem assinatura, e a senha no fim do endereço prova que é ela e diz de que loja é
        loja = contas.do_whatsapp(self.path.removeprefix("/whatsapp/")) if self.path.startswith("/whatsapp/") else None
        if not loja and not assinatura_ok(corpo, self.headers.get("X-Hub-Signature-256", ""), os.environ.get("WHATSAPP_APP_SECRET", "")):
            self._responder(403, "")
            return
        self._responder(200, "")  # sem texto, como a Gupshup pede. Quem avisa reenvia se demorar: responde já e processa depois
        aviso = json.loads(corpo or b"{}")
        for s in do_aviso(aviso, "statuses"):
            if s.get("status") == "failed":  # a Meta aceitou e não entregou, ex.: acabaram as grátis do mês e não há cartão
                print(f"WhatsApp: resposta não entregue ao final {(s.get('recipient_id') or s.get('recipient_user_id') or '')[-4:]}: {s.get('errors')}")
        for msg in extrair_mensagens(aviso):
            with _processadas_lock:  # a Meta às vezes repete o aviso, até ao mesmo tempo
                if msg["id"] in _processadas:
                    continue
                _processadas.add(msg["id"])
            vendedor = None if loja else contas.do_celular(msg["de"])  # no número à parte, quem escreve é vendedor, e o celular diz de que loja
            if not loja and not vendedor:
                # do telefone, só o final: o registro não guarda dado de cliente. O código sai inteiro porque é ele que vai na conta do vendedor
                quem = f"final {msg['de'][-4:]}" if msg["de"].isdigit() else msg["de"]
                print(f"WhatsApp: mensagem ignorada, {quem} não é o celular de nenhum vendedor")
                continue
            if loja:
                receber_do_cliente(loja["id"], msg)
            else:
                threading.Thread(target=processar, args=(msg, *vendedor), daemon=True).start()

    def _responder(self, status: int, texto: str, tipo: str = "text/plain; charset=utf-8", cookie: str | None = None):
        self.send_response(status)
        self.send_header("Content-Type", tipo)
        self.send_header("Cache-Control", "no-store")  # o navegador não guarda a tela: depois de sair, o "voltar" não mostra os pedidos
        if cookie is not None:  # o navegador guarda e devolve sozinho; vazio apaga
            self.send_header("Set-Cookie", f"sessao={cookie}; Path=/; HttpOnly; Secure; SameSite=Lax; Max-Age={contas.MES if cookie else 0}")
        self.end_headers()
        self.wfile.write(texto.encode())

    def log_message(self, *args):
        pass


if __name__ == "__main__":
    porta = int(os.environ.get("PORTA", 8080))
    print(f"Servidor no ar: http://localhost:{porta}")
    ThreadingHTTPServer(("127.0.0.1", porta), Servidor).serve_forever()  # quem atende de fora é o Caddy, com HTTPS: a senha não viaja aberta
