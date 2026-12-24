"""As contas das lojas: quem criou, quem entra e de que loja é cada pedido que o servidor atende.

O cliente cria a dele no site (/criar-conta). À mão, no servidor:
  python contas.py senha fulano@loja.com                             troca a senha por uma sorteada, para quem esqueceu
  python contas.py cortesia "Loja X" 12345678000199 fulano@loja.com  cria uma conta que usa sem pagar (piloto)

Tudo fica em dados/: contas.json e uma pasta por loja, com o estoque, as escolhas e os pedidos dela.
"""
import hashlib
import hmac
import json
import os
import re
import secrets
import sys
import threading
import time
from datetime import date
from pathlib import Path
from urllib.parse import quote, unquote

DADOS = Path(__file__).resolve().parent / "dados"
MES = 30 * 24 * 3600  # quanto dura uma sessão, em segundos
_lock = threading.RLock()
_atual = threading.local()  # a loja que esta thread atende; cada chamada ao servidor é uma thread


# ---------- arquivo ----------
def gravar(caminho: Path, dados):
    """Troca o arquivo de uma vez: se o servidor cair no meio, fica o anterior inteiro."""
    temp = caminho.with_suffix(".novo")
    temp.write_text(json.dumps(dados, ensure_ascii=False, indent=1), encoding="utf-8")
    os.replace(temp, caminho)


def carregar() -> dict:
    """Código da loja → a conta dela."""
    with _lock:
        arquivo = DADOS / "contas.json"
        return json.loads(arquivo.read_text(encoding="utf-8")) if arquivo.exists() else {}


def mudar(loja: str, como):
    """Lê, muda e grava a conta de uma loja sem outra gravação no meio."""
    with _lock:
        todas = carregar()
        como(todas[loja])
        gravar(DADOS / "contas.json", todas)


# ---------- a loja da vez ----------
def atender(conta: dict | None):
    """Daqui em diante, tudo o que esta thread ler ou gravar é desta loja."""
    _atual.conta = conta


def atual() -> dict | None:
    return getattr(_atual, "conta", None)


def da_loja(loja: str) -> dict:
    return {**carregar()[loja], "id": loja}


def achar(email: str) -> tuple[dict, dict] | None:
    """A conta e o usuário desse e-mail."""
    return next(((da_loja(loja), {**conta["usuarios"][email], "email": email})
                 for loja, conta in carregar().items() if email in conta["usuarios"]), None)


def do_celular(numero: str) -> tuple[dict, dict] | None:
    """A conta e o usuário que encaminha pedidos desse número de WhatsApp."""
    return next((achar(email) for conta in carregar().values() for email, u in conta["usuarios"].items()
                 if numero and u.get("celular") == numero), None)


def do_whatsapp(senha: str) -> dict | None:
    """A loja que tem essa senha no fim do endereço do WhatsApp dela."""
    return next((da_loja(loja) for loja, conta in carregar().items() if hmac.compare_digest(conta["whatsapp"].encode(), senha.encode())), None)


# ---------- senha e sessão ----------
def _embaralhar(senha: str, sal: bytes) -> str:
    return sal.hex() + hashlib.scrypt(senha.encode(), salt=sal, n=2**14, r=8, p=5).hex()


def guardar_senha(senha: str) -> str:
    """O que fica no arquivo: dá para conferir a senha, não para descobrir qual é."""
    if len(senha) < 8:
        raise ValueError("a senha precisa ter pelo menos 8 caracteres")
    return _embaralhar(senha, secrets.token_bytes(16))


def _assinar(quem: str, usuario: dict) -> str:  # a chave é a senha guardada: mudou a senha ou saiu da loja, a sessão cai
    return hmac.new(usuario["senha"].encode(), quem.encode(), "sha256").hexdigest()


def entrar(email: str, senha: str) -> str | None:
    """O cookie da sessão, ou None. E-mail que não existe demora o mesmo que senha errada: não entrega quem é cliente."""
    achado = achar(email.strip().lower())
    guardada = achado[1]["senha"] if achado else "0" * 160
    if not hmac.compare_digest(_embaralhar(senha, bytes.fromhex(guardada[:32])), guardada):
        return None
    quem = f"{quote(achado[1]['email'])}|{int(time.time()) + MES}"
    return f"{quem}|{_assinar(quem, achado[1])}"


def da_sessao(cookie: str) -> tuple[dict, dict] | None:
    """A conta e o usuário de um cookie de sessão que ainda vale."""
    quem, _, assinatura = cookie.rpartition("|")
    email, _, vence = quem.partition("|")
    achado = achar(unquote(email))
    vale = achado and vence.isdecimal() and int(vence) > time.time() and hmac.compare_digest(_assinar(quem, achado[1]).encode(), assinatura.encode())
    return achado if vale else None


# ---------- criar e mudar ----------
def _texto(texto: str, nome: str) -> str:
    if not texto.strip():
        raise ValueError(f"falta {nome}")
    return texto.strip()


def _email(texto: str) -> str:
    if not re.fullmatch(r"[^@\s|]+@[^@\s|]+\.[^@\s|]+", texto.strip()):
        raise ValueError("confira o e-mail")
    return texto.strip().lower()


def criar(empresa: str, documento: str, nome: str, email: str, senha: str, **mais) -> str:
    """Abre a conta, com quem criou como gerente. Devolve o código da loja, que é o nome da pasta dela."""
    empresa, nome, email = _texto(empresa, "o nome da empresa"), _texto(nome, "o seu nome"), _email(email)
    documento = re.sub(r"[\s./-]", "", documento).upper()  # o CNPJ novo tem letras: não dá para guardar só os números
    if len(documento) not in (11, 14):
        raise ValueError("confira o documento: CPF tem 11 caracteres e CNPJ tem 14")
    guardada = guardar_senha(senha)
    with _lock:
        todas, loja = carregar(), secrets.token_hex(6)
        if achar(email) or any(documento == conta["documento"] for conta in todas.values()):
            raise ValueError("já existe uma conta com esse CNPJ ou e-mail. Entre com ela ou fale com o suporte")
        (DADOS / loja).mkdir(parents=True)
        todas[loja] = {"empresa": empresa, "documento": documento, "criada": date.today().isoformat(), "whatsapp": secrets.token_urlsafe(24),
                       "usuarios": {email: {"nome": nome, "senha": guardada, "gerente": True}}, **mais}
        gravar(DADOS / "contas.json", todas)
    return loja


def desfazer(loja: str):
    """Apaga uma conta que acabou de nascer e não deu certo. Com arquivo dentro da pasta, recusa."""
    (DADOS / loja).rmdir()
    with _lock:
        todas = carregar()
        del todas[loja]
        gravar(DADOS / "contas.json", todas)


def por_vendedor(loja: str, nome: str, email: str, senha: str, limite: int | None):
    email, usuario = _email(email), {"nome": _texto(nome, "o nome do vendedor"), "senha": guardar_senha(senha), "gerente": False}

    def como(conta):
        if achar(email):
            raise ValueError("esse e-mail já está em uso")
        if limite and sum(not u["gerente"] for u in conta["usuarios"].values()) >= limite:
            raise ValueError(f"o seu plano vai até {limite} vendedores")
        conta["usuarios"][email] = usuario
    mudar(loja, como)


def tirar_vendedor(loja: str, email: str):
    def como(conta):
        if conta["usuarios"].get(email, {"gerente": True})["gerente"]:
            raise ValueError("esse e-mail não é de um vendedor da sua loja")
        del conta["usuarios"][email]
    mudar(loja, como)


def main(args):
    senha = secrets.token_urlsafe(9)
    match list(args):
        case ["senha", email] if achado := achar(email.strip().lower()):
            mudar(achado[0]["id"], lambda conta: conta["usuarios"][achado[1]["email"]].update(senha=guardar_senha(senha)))
            print(f"Senha nova de {achado[1]['email']}: {senha}")
        case ["senha", email]:
            print(f"Nenhuma conta tem o e-mail {email}.")
        case ["cortesia", empresa, documento, email]:
            criar(empresa, documento, empresa, email, senha, cortesia=True)
            print(f"Conta criada, sem cobrança. Senha de {email}: {senha}")
        case _:
            print(__doc__)


if __name__ == "__main__":
    main(sys.argv[1:])
