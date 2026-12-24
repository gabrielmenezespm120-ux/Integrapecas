"""Cria no Asaas a mensalidade de uma conta nova. Quem chama é o site, quando o cliente cria a conta.

É a chave que decide de onde sai o dinheiro: $aact_hmlg_... é a conta de teste (dinheiro de mentira), $aact_prod_... é a de verdade.
"""
import json
import urllib.error
import urllib.parse
import urllib.request
from datetime import date

ENDERECOS = {"$aact_hmlg_": "https://api-sandbox.asaas.com/v3", "$aact_prod_": "https://api.asaas.com/v3"}


def asaas(chave: str, caminho: str, dados: dict | None = None) -> dict:
    """Consulta (sem dados) ou cria (com dados). ValueError: dado do cliente que o Asaas não aceita, com o motivo para mostrar a ele."""
    base = next((endereco for inicio, endereco in ENDERECOS.items() if chave.startswith(inicio)), None)
    if not base:
        raise RuntimeError("isso não é uma chave do Asaas: ela começa com $aact_hmlg_ (teste) ou $aact_prod_ (de verdade)")
    req = urllib.request.Request(f"{base}/{caminho}", json.dumps(dados).encode() if dados else None,
                                 {"access_token": chave, "Content-Type": "application/json", "User-Agent": "FastQuote"})
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            return json.load(r)
    except urllib.error.HTTPError as e:
        if e.code == 400:
            raise ValueError(" ".join(erro["description"] for erro in json.load(e)["errors"])) from None
        motivo = "chave errada, desligada ou sem permissão" if e.code in (401, 403) else e.read(500).decode(errors="replace")
        raise RuntimeError(f"o Asaas recusou ({e.code}): {motivo}") from None
    except OSError as e:
        raise RuntimeError(f"o Asaas não respondeu ({e})") from None


def criar(chave: str, nome: str, documento: str, email: str, celular: str, plano: str, valor: float, vencimento: date) -> tuple[str, list[dict]]:
    """Devolve a assinatura e as cobranças dela.

    Quem já tem assinatura não ganha outra: se a conexão cair no meio e o cliente tentar de novo, não paga em dobro."""
    clientes = asaas(chave, "customers?cpfCnpj=" + urllib.parse.quote(documento))["data"]
    if any(c["email"] != email for c in clientes):  # o CNPJ é público: quem só sabe o número não entra na mensalidade do outro
        raise ValueError("essa empresa já tem cadastro com outro e-mail. Fale com o suporte")
    # shortcut: uma assinatura por CNPJ; segunda loja no mesmo CNPJ, criar à mão
    assinaturas = [a for c in clientes for a in asaas(chave, f"subscriptions?customer={c['id']}")["data"]]
    if assinaturas:
        assinatura = assinaturas[0]
    else:
        cliente = clientes[0] if clientes else asaas(chave, "customers", {
            "name": nome, "cpfCnpj": documento, "email": email, **({"mobilePhone": celular} if celular else {})})
        assinatura = asaas(chave, "subscriptions", {
            "customer": cliente["id"], "billingType": "UNDEFINED",  # quem paga escolhe: Pix, boleto ou cartão
            "value": valor, "nextDueDate": vencimento.isoformat(), "cycle": "MONTHLY", "description": plano})
    return assinatura["id"], asaas(chave, f"subscriptions/{assinatura['id']}/payments")["data"]
