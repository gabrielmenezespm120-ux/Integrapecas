# Continuar daqui (24/12/2026, 12h)

Para o Claude. O usuário trocou de computador no meio deste pedido. **Apagar este arquivo quando as quatro partes estiverem prontas.**

**Pedido (24/12/2026):** "Ficou de fora: confirmar o e-mail, "esqueci a senha" automático, limite de orçamentos por mês e troca de plano pelo site, porque essa parte ficou de fora? pode fazer"

**Situação:** só o desenho está pronto. **Nenhuma linha das quatro partes foi escrita.** O código está como no último envio ao GitHub, com o `teste.py` passando.

## Antes de começar neste computador
1. `.venv` não vem na sincronização. Se faltar: `python -m venv .venv` (foi feito com Python 3.12) e `.venv\Scripts\python.exe -m pip install -r requirements.txt`.
2. `.git` também não vem. Se faltar, o envio automático ao GitHub não acontece. Ligar sem mexer nos arquivos: `git init -b main`, `git remote add origin https://github.com/gabrielmenezespm120-ux/Integrapecas.git`, `git fetch`, `git reset origin/main`, `git branch -u origin/main`. O login do GitHub quem faz é o usuário.
3. Rodar `.venv\Scripts\python.exe -X utf8 teste.py` (uns 17 s) e só então mudar algo.
4. Roteiros do Chrome invisível e a simulação de 4 lojas: `..\fastquote-teste-navegador\` (`python testar.py r5.py 1`; precisa de `websocket-client` e do Chrome).

## Por que tinham ficado de fora
Ele pediu conta e pagamento, e foi feito o necessário para isso. Confirmar o e-mail e "esqueci a senha" ainda dependem de um serviço que envie e-mails. A resposta final tem de repetir isso em uma linha.

## 1. Confirmar o e-mail
- Envio com `smtplib` (STARTTLS e `ssl.create_default_context()`), sem dependência nova. No `.env`: `EMAIL_SERVIDOR` (aceita `smtp.exemplo.com:587`), `EMAIL_USUARIO`, `EMAIL_SENHA`, `EMAIL_DE` (vazio = o usuário). Sem isso, ou se falhar: "Não consegui enviar o e-mail agora", e o motivo vai para o registro. Alguns servidores bloqueiam as portas 25, 465 e 587; há serviços que oferecem a 2525.
- **Código, não link:** 8 números, vale 30 minutos e uma vez só, cancela depois de 5 erros. Em memória, com trava e comentário `shortcut:`. Comparar com `hmac.compare_digest`. Limitar envios por e-mail e por IP com `demais`.
- `/criar-conta` passa a criar a conta marcada como não confirmada e a mandar o código, sem falar com o Asaas. Sem a marca = confirmada (cortesia e contas antigas). A sessão abre na tela "Confirme o e-mail" (`inputmode="numeric" autocomplete="one-time-code"`, reenviar, voltar para corrigir o e-mail).
- Só com o código certo a cobrança nasce no Asaas e aparece "Falta o pagamento". Recusa do Asaas (`ValueError`): desfaz a conta e volta ao formulário com o motivo. Asaas fora do ar (`RuntimeError`): mantém a conta e o código, para tentar de novo.
- Conta não confirmada não usa nada e não segura o CNPJ nem o e-mail: um cadastro novo toma o lugar dela.

## 2. "Esqueci a senha"
- Gerente com e-mail confirmado: pede o código, põe a senha nova e já entra. A resposta é sempre igual e o envio roda em segundo plano, para não revelar quem é cliente. As sessões antigas caem sozinhas (a assinatura usa a senha guardada).
- Vendedor não recebe código: o e-mail dele foi digitado pelo gerente e nunca foi confirmado, pode ser de outra pessoa. O gerente usa um botão novo, "Trocar senha", em Vendedores, e a tela de entrar diz isso.
- `python contas.py senha` continua, para emergência.

## 3. Limite de orçamentos por mês
- `"orcamentos": 300` no Essencial e `1000` no Profissional, em `config.json`. O `teste.py` confere se bate com a entrada do site, como já faz com preço e vendedores.
- Conta por mês do calendário, na conta da loja. Reserva antes de chamar a IA e devolve se falhar ou não vier item, senão dois pedidos ao mesmo tempo furam o limite. Vale para site, WhatsApp da loja e número à parte (tudo passa por `ler_pedido`). Cortesia: sem limite.
- No limite: aviso claro, sem gastar IA, e o gerente vê como trocar de plano. Pedido do WhatsApp continua aparecendo na lista, com o motivo. O gerente vê "12 de 300 orçamentos neste mês".

## 4. Trocar de plano pelo site
- **Vale o plano da mensalidade paga.** Subir: só depois de pagar a mensalidade com o valor novo, que pode ser paga adiantada para liberar na hora. Descer: só quando acabar o mês já pago, mesmo pagando antes. Sem conta proporcional.
- `PUT /v3/subscriptions/{id}` com `value`, `description` e `updatePendingPayments: true`. O `asaas()` do `assinar.py` hoje só faz GET e POST. A documentação não diz se a cobrança **vencida** também muda: por isso conferir o valor que foi pago e, se ainda for o antigo, manter o plano.
- Depois do PUT, buscar as cobranças de novo (`subscriptions/{id}/payments`) e gravar com `anotar_pagamento`. O aviso `/pagamento` tem de achar a conta pela `assinatura`.
- Recusar plano menor com mais vendedores do que ele permite. Com troca esperando, vale o menor limite de vendedores dos dois. Antes do primeiro pagamento a troca é direta, e também aparece em "Falta o pagamento".
- Cuidado: `assinar.criar` reaproveita a assinatura que já existe mesmo com outro valor.

**Asaas, lido em 24/12/2026:** por padrão a mudança só vale para cobranças futuras, e `updatePendingPayments: true` inclui as pendentes. Cada cobrança nasce 40 dias antes do vencimento (dá para mudar para 14 ou 7), então a do mês seguinte quase sempre já existe. Mudou valor ou vencimento: vem o aviso `PAYMENT_UPDATED`. Remover a assinatura apaga as pendentes e as vencidas. Fontes: https://docs.asaas.com/reference/atualizar-assinatura-existente, https://docs.asaas.com/docs/assinaturas-recorr%C3%AAncia, https://docs.asaas.com/docs/faq-assinaturas, https://docs.asaas.com/docs/webhook-para-cobrancas

## Para terminar
1. Teste antes do código, uma parte por vez, e o `teste.py` inteiro no fim; `teste_ia/conferir.py`, a simulação e os roteiros do navegador (o `r5.py` vai precisar do passo do código), no tamanho de celular e no modo escuro.
2. `demo/ver.py`: sem e-mail de verdade, o código já vem preenchido; o Asaas de mentira precisa aceitar a troca de plano. Nenhum e-mail real nos testes.
3. Textos: `LEIAME.md` (variáveis, caminho do cliente, "À mão", "Limites conhecidos"), `CLAUDE.md` (próximo passo 4 e a lista de segurança), guia do cliente (passo 3 e perguntas; link no `CLAUDE.md`) e a memória do projeto.
4. Resposta final: por que tinham ficado de fora, como cada uma funciona, o que só ele pode fazer (criar a conta de envio de e-mail e pôr os dados no servidor, nunca pelo chat) e o que não foi testado de verdade.
