"""Cria no Asaas a mensalidade de um cliente novo.

  .venv\\Scripts\\python.exe assinar.py

Pergunta a chave da API e os dados do cliente, mostra o resumo e só cria depois do SIM. No fim dá a linha do .env
da cópia dele e o link da primeira cobrança. A chave não aparece na tela nem é gravada, e é ela que decide a conta:
$aact_hmlg_... é a de teste (dinheiro de mentira), $aact_prod_... é a de verdade.
"""
import json
import re
import urllib.error
import urllib.parse
import urllib.request
from datetime import date, datetime
from getpass import getpass

ENDERECOS = {"$aact_hmlg_": "https://api-sandbox.asaas.com/v3", "$aact_prod_": "https://api.asaas.com/v3"}


def asaas(chave: str, caminho: str, dados: dict | None = None) -> dict:
    """Consulta (sem dados) ou cria (com dados). Se falhar, para o programa e diz por quê."""
    base = next((endereco for inicio, endereco in ENDERECOS.items() if chave.startswith(inicio)), None)
    if not base:
        raise SystemExit("Isso não é uma chave do Asaas: ela começa com $aact_hmlg_ (teste) ou $aact_prod_ (de verdade).")
    req = urllib.request.Request(f"{base}/{caminho}", json.dumps(dados).encode() if dados else None,
                                 {"access_token": chave, "Content-Type": "application/json", "User-Agent": "FastQuote"})
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            return json.load(r)
    except urllib.error.HTTPError as e:
        try:
            motivo = " ".join(erro["description"] for erro in json.load(e)["errors"])
        except (ValueError, KeyError):  # o 401 vem sem corpo
            motivo = "chave errada, desligada ou sem permissão" if e.code in (401, 403) else "tente de novo mais tarde"
        raise SystemExit(f"O Asaas recusou ({e.code}): {motivo}")
    except OSError as e:
        raise SystemExit(f"O Asaas não respondeu ({e}). Rode de novo: se a assinatura chegou a ser criada, ele mostra em vez de criar outra.")


def criar(chave: str, nome: str, documento: str, email: str, celular: str, plano: str, valor: float, vencimento: date) -> tuple[str, str, bool]:
    """Devolve a assinatura, o link da cobrança em aberto mais antiga e se a assinatura é nova.

    Quem já tem assinatura não ganha outra: rodar duas vezes não cobra em dobro."""
    clientes = asaas(chave, "customers?cpfCnpj=" + urllib.parse.quote(documento))["data"]
    # shortcut: uma assinatura por CNPJ; segunda loja no mesmo CNPJ, criar na tela do Asaas
    existentes = [a for c in clientes for a in asaas(chave, f"subscriptions?customer={c['id']}")["data"]]
    if existentes:
        assinatura = existentes[0]
    else:
        cliente = clientes[0] if clientes else asaas(chave, "customers", {
            "name": nome, "cpfCnpj": documento, "email": email, **({"mobilePhone": celular} if celular else {})})
        assinatura = asaas(chave, "subscriptions", {
            "customer": cliente["id"], "billingType": "UNDEFINED",  # quem paga escolhe: Pix, boleto ou cartão
            "value": valor, "nextDueDate": vencimento.isoformat(), "cycle": "MONTHLY", "description": plano})
    cobrancas = asaas(chave, f"subscriptions/{assinatura['id']}/payments")["data"]
    abertas = [c for c in cobrancas if c["status"] in ("PENDING", "OVERDUE")]
    link = min(abertas, key=lambda c: c["dueDate"])["invoiceUrl"] if abertas else ""
    return assinatura["id"], link, not existentes


def ler_texto(texto: str) -> str:
    if not texto:
        raise ValueError("Não pode ficar em branco.")
    return texto


def ler_documento(texto: str) -> str:
    documento = re.sub(r"[\s./-]", "", texto).upper()  # o CNPJ novo tem letras: não dá para guardar só os números
    if len(documento) not in (11, 14):
        raise ValueError("CPF tem 11 caracteres e CNPJ tem 14.")
    return documento


def ler_valor(texto: str) -> float:
    if not re.fullmatch(r"\d+(,\d\d)?", texto):  # com ponto, 490.00 viraria 49 mil
        raise ValueError("Escreva sem ponto, como 490 ou 1490,50.")
    return float(texto.replace(",", "."))


def ler_vencimento(texto: str) -> date:
    try:
        dia = datetime.strptime(texto, "%d/%m/%Y").date()
    except ValueError:
        dia = date.min
    if dia < date.today():
        raise ValueError("Escreva uma data que exista, de hoje em diante, no formato dia/mês/ano.")
    return dia


def pedir(pergunta: str, ler):
    """Repete a pergunta até a resposta servir."""
    while True:
        try:
            return ler(input(pergunta).strip())
        except ValueError as e:
            print(f"  {e}")


def main():
    chave = getpass("Chave da API do Asaas (não aparece ao colar): ").strip()
    asaas(chave, "customers?limit=1")  # chave errada para aqui, antes das perguntas
    conta = "de TESTE (dinheiro de mentira)" if chave.startswith("$aact_hmlg_") else "DE VERDADE"
    nome = pedir("Empresa do cliente: ", ler_texto)
    documento = pedir("CNPJ ou CPF: ", ler_documento)
    email = pedir("E-mail que recebe a cobrança: ", ler_texto)
    celular = pedir("Celular com DDD, para o aviso por SMS (Enter pula): ", lambda texto: re.sub(r"\D", "", texto))
    plano = pedir("Plano, como aparece na cobrança (ex.: FastQuote Essencial): ", ler_texto)
    valor = pedir("Mensalidade em reais (ex.: 490 ou 1490,50): ", ler_valor)
    vencimento = pedir("Primeiro vencimento (dia/mês/ano): ", ler_vencimento)
    print(f"\n{nome} ({documento}), {email}")
    print(f"{plano}: R$ {f'{valor:.2f}'.replace('.', ',')} por mês, a primeira em {vencimento:%d/%m/%Y}")
    if input(f"Digite SIM para criar na conta {conta}: ").strip().lower() != "sim":
        print("Nada foi criado.")
        return
    assinatura, link, nova = criar(chave, nome, documento, email, celular, plano, valor, vencimento)
    print(f"\nAssinatura criada na conta {conta}." if nova else
          f"\nEsse CNPJ já tem assinatura na conta {conta}: nada foi criado. Para mudar valor ou data, use a tela do Asaas.")
    print(f"  No .env da cópia dele: ASAAS_ASSINATURA={assinatura}")
    print(f"  Link para ele pagar:   {link or 'ainda não saiu; aparece na tela do Asaas em instantes'}")


if __name__ == "__main__":
    main()
