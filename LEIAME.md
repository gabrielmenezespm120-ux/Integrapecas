# FastQuote

A loja cria a conta no site, paga a mensalidade e usa. O pedido do cliente dela (texto, foto/print, PDF, planilha ou áudio) vira orçamento com preço e estoque, achados pelo código ou pelo nome do produto: um texto pronto para colar no WhatsApp e, se quiser, a planilha .xlsx. O pedido chega de três jeitos:
- **WhatsApp da loja:** o sistema lê o que os clientes mandam para o número que a loja já usa, e o orçamento aparece pronto na tela. O vendedor confere, toca em "Copiar para o WhatsApp" e cola na conversa. Nada é respondido sozinho. Pronto e testado só com mensagens inventadas: falta ligar um número de verdade.
- **Site:** o vendedor arrasta ou cola o pedido na mesma tela. Não depende de WhatsApp nenhum.
- **Número à parte (opcional):** o vendedor encaminha o pedido para um número na API oficial do WhatsApp e recebe a planilha ali mesmo.

## Arquivos
- `app.py`: o servidor (site, leitura do pedido com o Claude, preço, WhatsApp e pagamento)
- `contas.py`: as contas das lojas: criar, entrar, sessão, vendedores e a pasta de cada uma
- `assinar.py`: cria no Asaas a mensalidade da conta nova (quem chama é o site)
- `layouts/a-catalogo.html`: a entrada do site (`/`), a apresentação que qualquer visitante vê. Os outros layouts da pasta são rascunhos e não aparecem no site
- `conta.html`: as telas de entrar e de criar conta, com o cabeçalho e as cores da `pagina.html`
- `pagina.html`: a tela do orçamento (`/entrar`)
- `config.json`: os planos (preço e número de vendedores) e o modelo de planilha padrão
- `dados/`: tudo o que é dos clientes. O programa cria sozinho, não vai para o GitHub e **é o que precisa de backup**. Tem `contas.json` (lojas, logins, senhas embaralhadas), `pagamentos.json` (o que o Asaas avisou; apagar = bloquear todo mundo que paga) e uma pasta por loja: `estoque.csv`, `escolhas.json` (o que os vendedores já escolheram), `pedidos.json` (o que chegou pelo WhatsApp) e `saida/` (planilhas geradas)
- `demo/`: dados fictícios e `ver.py`, que abre o site com IA e pagamento de mentira. `loja.csv` é a loja de construção que aparece nele; `estoque.csv` (peças) é o do `teste.py` e do `config.json`; `modelo.xlsx` é gerado por `criar_modelo.py`
- `teste.py`: teste local, sem WhatsApp e sem gastar API
- `teste_ia/`: teste com a IA de verdade, gasta crédito da API. Rodar `chave.py`, colar a chave em http://localhost:5695 e rodar `rodar.py`
- `sincronizar.ps1`: envia as mudanças para o GitHub; roda sozinho no fim de cada resposta do Claude (hook `Stop` em `~/.claude/settings.json`). Log em `%TEMP%\orcamento-sync.log`. Em outro PC: clonar o repositório e, se quiser o envio automático lá, ajustar o caminho do script no hook.

## Testar no PC (grátis)
```
.venv\Scripts\python.exe teste.py
```
Ver o site sem chave e sem gastar: rodar `.venv\Scripts\python.exe demo\ver.py` e abrir http://localhost:5696.
- **Entrar:** o login da loja de exemplo já vem preenchido. Há pedidos de clientes inventados esperando na lista, e mais um chega meio minuto depois. Pedido posto no site dá sempre o mesmo resultado.
- **Criar conta:** passa por tudo o que o cliente vai passar, com uma cobrança de mentira. Fechar e abrir de novo começa do zero.

Usar de verdade no próprio PC (precisa de `ANTHROPIC_API_KEY`; poucos centavos por pedido): criar uma conta que não paga, ligar e entrar em http://localhost:8080/entrar com a senha que o primeiro comando mostrar.
```
.venv\Scripts\python.exe contas.py cortesia "Loja teste" 11222333000181 eu@example.com
.venv\Scripts\python.exe app.py
```

## Como o preço é achado
1. **Código igual ao do cadastro:** usa direto, sem pergunta extra à IA.
2. **Sem código:** o programa separa os 8 produtos de nome mais parecido e o Claude diz qual serve. Uma opção sem dúvida: já vem preenchida em "Achei estes". Com dúvida: vêm a pergunta e até 4 opções (código, preço e estoque), e o vendedor toca na certa; sem toque, o preço sai em branco. A planilha só desce sozinha quando tudo foi achado pelo código. No WhatsApp tudo isso vai em texto.
3. **Código que não está no cadastro:** nunca recebe sozinho o preço de outro produto; o parecido só aparece como opção, e se o vendedor escolher, a planilha sai com o código do produto escolhido. Exceções: o código pedido está escrito no nome do produto (loja com código próprio), ou um vendedor já confirmou esse produto para o mesmo código e nome (item 5).
4. **Código igual, mas nome sem nada em comum** (ex.: número interno do cliente): preço em branco até a IA ou o vendedor confirmar; o produto desse código também vira opção.
5. **Pedido igual a outro já respondido:** vale o que o vendedor tocou no site da última vez (só o que ele tocou; baixar sem mexer não ensina nada). "Igual" é o mesmo código, nome e unidade, sem contar acento, maiúscula nem hífen.
   - **A IA não tinha dúvida** (ele trocou um item achado pelo nome ou confirmou um código que não está no cadastro): já vem com o produto, sem gastar a segunda pergunta à IA.
   - **A IA tinha dúvida** ("esgoto ou água fria?"): a resposta muda com o cliente, então a pergunta é feita de novo e o preço continua em branco até ele tocar; a última escolha só vem em primeiro.
   - Nos dois casos aparece "Escolhido da última vez", no site e no texto do WhatsApp. Trocou de novo: vale a nova. "Deixar sem preço": esquece. Quantidade corrigida num item sem dúvida: não guarda, porque a unidade deve ser outra. Produto que saiu do estoque ou código que mudou de nome no cadastro: procura de novo.
6. **Corrigir na tela:** tocar em qualquer item da tabela abre uma janela para pôr outro produto (digitando o código ou o nome), acertar a quantidade (pediu galão, a loja vende por litro) ou tirar do orçamento; "Adicionar item que faltou" fica embaixo da tabela. Não trava nada: baixar continua liberado com dúvida aberta. A busca é a local, sem IA: código exato já vem escolhido, nome traz os parecidos para tocar. O que foi corrigido fica lembrado como no item 5, mas sempre como pergunta, porque pode ter sido a leitura do pedido que errou; item adicionado não é lembrado.

O preço sai sempre do estoque: a IA só aponta o número do produto numa lista que o programa montou, e o navegador só devolve o código escolhido.

## Colocar no ar
Ainda não testado num servidor de verdade. **Antes, a lista de segurança do `CLAUDE.md`.** Um programa só atende todas as lojas, em `/srv/fastquote/`.

1. **Servidor:** uma VPS com Ubuntu, no Brasil, de R$ 22 a 33/mês no plano de 24 meses (preços de 23/12/2026), com 2 GB de RAM: o programa usa uns 90 MB parado e 460 MB depois do primeiro áudio, com pico de 760 MB (medido no PC).
2. **Domínio:** .com.br no Registro.br (~R$ 40/ano), apontando para o IP do servidor.
3. **HTTPS:** o Caddy na frente, que pega o certificado sozinho. **Sem HTTPS a senha viaja aberta: nunca rodar o site sem ele.** O `app.py` só atende o próprio servidor, então de fora só se entra pelo Caddy. No `/etc/caddy/Caddyfile`:
```
fastquote.com.br {
	reverse_proxy localhost:8080
}
```
4. **`.env`** com as variáveis do topo do `app.py`: `ANTHROPIC_API_KEY`, `ASAAS_CHAVE` e `ASAAS_TOKEN` (ver "Conta e mensalidade"), só legível pelo usuário `fastquote`.
5. **Serviço** que reinicia sozinho, `/etc/systemd/system/fastquote.service`. A pasta tem de ser do usuário `fastquote`, que grava nela a `dados/`. O `-u` faz os avisos aparecerem na hora em `journalctl -u fastquote`:
```
[Service]
User=fastquote
WorkingDirectory=/srv/fastquote
EnvironmentFile=/srv/fastquote/.env
ExecStart=/srv/fastquote/venv/bin/python -u app.py
Restart=always

[Install]
WantedBy=multi-user.target
```
6. **Backup:** ligar o automático do provedor (R$ 5–10/mês, quando não vem incluso).

Depois disso, cada loja entra sozinha pelo site.

## Conta e mensalidade: o acesso só abre com o pagamento (Asaas)
**O caminho do cliente:** escolhe o plano na entrada → cria a conta (empresa, CNPJ ou CPF, nome, e-mail, senha) → o site cria a mensalidade no Asaas e mostra "Falta o pagamento", com o valor e o link → ele paga por Pix, boleto ou cartão → o Asaas avisa `/pagamento` e a tela abre sozinha → ele envia o relatório de estoque e cadastra os vendedores. Quem criou a conta é o gerente.
- **Abre** quando o Asaas confirma: Pix e cartão na hora, boleto quando o banco avisa. No cartão, o dinheiro só cai na conta uns 32 dias depois.
- **Fecha** 5 dias depois do vencimento da mensalidade seguinte, se ela não cair (`TOLERANCIA`, no `app.py`; depois de mês curto, até 8 dias), ou na hora em que um pagamento é estornado. Nesses 5 dias a tela não avisa nada: quem lembra o cliente do vencimento é o Asaas, por e-mail e SMS. Fechado, o vendedor vê só o aviso, e nenhum pedido gasta IA.
- **Só conta a cobrança da assinatura:** a implantação, cobrada à parte no painel do Asaas, não abre o acesso.
- **Uma conta por CNPJ e por e-mail.** Se a conexão cair no meio e o cliente tentar de novo, não paga em dobro: aproveita a assinatura que já existe, se o e-mail for o mesmo.
- **Preços:** em `config.json` (`planos`), que é de onde sai a cobrança, e na entrada do site. O `teste.py` acusa se os dois não baterem. **Os atuais são de exemplo.**

**Ligar, uma vez só:** primeiro na conta de teste (sandbox.asaas.com, dinheiro de mentira), depois na de verdade. No site do Asaas, menu do usuário → Integrações:
1. **Webhooks → Criar**, com o endereço exato `https://fastquote.com.br/pagamento`, "Gerar token", envio sequencial e os eventos de cobrança. O token vai no `.env`, em `ASAAS_TOKEN`.
2. **Chaves de API → Criar**, só com Clientes e Assinaturas (leitura e escrita) e Cobranças (leitura). Vai no `.env`, em `ASAAS_CHAVE`. Sem permissão de transferir, quem roubar a chave não tira dinheiro; na [Whitelist de IPs](https://docs.asaas.com/docs/whitelist-de-ips), pôr o IP do servidor, e ela só funciona de lá. Aparece uma vez só. Parada 3 meses, o Asaas a desliga (dá para religar na mesma tela); com 6, cancela (criar outra): sem ela, ninguém consegue criar conta.

**À mão, no servidor** (dentro da pasta, com o usuário `fastquote`):
- **Gerente esqueceu a senha:** `venv/bin/python contas.py senha fulano@loja.com` mostra uma nova. Vendedor: o gerente tira e cadastra de novo.
- **Conta sem cobrança** (piloto): `venv/bin/python contas.py cortesia "Loja X" 12345678000199 fulano@loja.com`.
- **Liberar sem o Asaas ter recebido:** marcar a cobrança como recebida em dinheiro, no painel deles.
- **Mudar valor ou data:** no painel do Asaas; vale para as cobranças que ainda não foram criadas (elas nascem 40 dias antes do vencimento). Mudou de plano: trocar também `"plano"` na conta, em `dados/contas.json`.
- **Cliente saiu, ou criou a conta e nunca pagou:** remover a assinatura no painel do Asaas, que apaga também as cobranças em aberto. Quem pagou segue com acesso até 36 dias depois do último vencimento pago.
- **Mexer em `dados/contas.json`:** parar o serviço antes (`systemctl stop fastquote`), para o programa não gravar por cima.

**Como ele paga:** escolhe na página da cobrança. No cartão, os meses seguintes são cobrados sozinhos. Por Pix ou boleto, ele paga um por mês. O Pix Automático (o banco dele autoriza uma vez e debita sozinho) é oferecido sem mexer em nada, mas só se a conta do Asaas tiver chave Pix e o CNPJ do FastQuote tiver 6 meses ou mais (regra do Banco Central).

Site fora do ar: o Asaas tenta de novo, e depois de 15 falhas seguidas para e avisa por e-mail. Reativar em Webhooks em até 14 dias, senão os avisos se perdem.

## O WhatsApp da loja: o pedido chega sozinho
O número continua no celular da loja, no WhatsApp Business, e as mensagens dos clientes chegam também aqui (a Meta chama de coexistência). Um minuto depois da última mensagem de um cliente (`PAUSA`, no `app.py`), o pedido inteiro vai para a IA e o orçamento aparece na lista, em cima da tela. O vendedor abre, resolve o que tiver dúvida, copia e cola na conversa. Só cumprimento ("bom dia", "ok") não gasta IA, conversa sem pedido não aparece, e o que o sistema não conseguiu ler aparece com o aviso. Cada pedido é apagado uma semana depois, ou um dia depois de resolvido.

**Por que não dá para ligar direto na Meta:** ela só deixa ler um número que continua no celular por meio de um parceiro aprovado. A Gupshup é um, e a loja abre a conta dela lá (gupshup.io), sem análise. O FastQuote virar parceiro fica para quando houver clientes.

**Antes de pagar qualquer coisa, perguntar ao suporte da Gupshup:** "Conta direta, número em coexistência: como baixo a foto, o áudio e o PDF que o cliente mandou, se o aviso só traz o Media ID?" A documentação só explica isso para conta de parceiro. **Sem essa resposta, só texto vira orçamento:** foto, PDF e áudio aparecem como "não consegui ler", e o vendedor arrasta o arquivo para o site.

**Ligar, em cada loja** (as contas são da loja e no nome dela):
1. No celular: WhatsApp Business (não o comum), número com 3 meses ou mais de uso e sem forma de pagamento cadastrada no aplicativo.
2. Em gupshup.io: criar a conta e um app → **Begin Go Live** → **use existing WhatsApp Business** → entrar com o Facebook da loja → digitar o número → ler o QR code com o celular. Recarga mínima de US$ 10.
3. No app criado: **Overview → Webhooks → Add Webhook**, no modo **Coexistence** (é o que repassa o aviso no formato da Meta, o único que o programa lê), com o endereço `https://fastquote.com.br/whatsapp/SENHA`. A SENHA é o campo `"whatsapp"` da loja, em `dados/contas.json`: é ela que diz de que loja é a mensagem, então não vai em print nem em conversa.
4. De outro celular, mandar "2" e o nome de um produto. Um minuto depois ele tem de estar na lista.

**Avisar a loja antes:** grupos não são lidos; cliente que escreve pelo WhatsApp do Windows não aparece; listas de transmissão, mensagens temporárias e de ver uma vez param de funcionar nesse número; os aparelhos conectados caem e precisam ser ligados de novo (até 4), e no computador só vale o WhatsApp Web no navegador: a Meta não aceita o aplicativo do Windows nesse modo. **E no contrato:** todas as conversas individuais do número passam pela Gupshup e por este servidor, e o texto dos pedidos vai para a Anthropic.

**Custo:** US$ 0,001 por mensagem que entra ou sai, na Gupshup. Na Meta, nada: receber é grátis, e a resposta sai do celular.

### Número à parte (opcional, direto na Meta)
Um número só do FastQuote, que não pode estar em uso no aplicativo. O vendedor encaminha o pedido do celular dele e recebe a planilha na conversa.
1. developers.facebook.com/apps → criar o app com o WhatsApp. O número de teste é grátis e atende até 5 pessoas. O de verdade precisa da empresa e do app publicados (ícone, política de privacidade e página de exclusão de dados).
2. Usuários do sistema → token com `whatsapp_business_messaging` e `whatsapp_business_management`.
3. No `.env`, as variáveis `WHATSAPP_*` do topo do `app.py`. Webhook: `https://fastquote.com.br/`, o mesmo verify token, campo **messages**.
4. Em `dados/contas.json`, o celular de cada vendedor: `"celular": "5541999990000"`, com 55 e DDD. Quem esconde o telefone entra com o código que aparece no registro do servidor (`BR.…`). O gerente também troca o estoque por ali, mandando o relatório com a palavra **ESTOQUE** na legenda.

### Se o FastQuote virar parceiro da Gupshup
Uma conta e uma carteira para todas as lojas, e baixar arquivo fica documentado. Precisa de CNPJ, site no ar com política de privacidade e termos, empresa verificada na Meta, app na Meta com a Gupshup como parceira, análise do app (2 vídeos) e cadastro em partner.gupshup.io; eles falam em 4 a 12 semanas.
- **O que muda no `app.py`:** a API v3 usa o formato da Meta, então ler e montar mensagem fica igual. Mudam o endereço (`https://partner.gupshup.io/partner/app/{APP_ID}/v3/message`), o cabeçalho (`Authorization: <token>`, sem "Bearer"), o envio de arquivo (`…/media`, devolve `mediaId`) e a busca de arquivo (`…/media/{id}`, numa chamada só).
- **Perguntar antes:** quantos arquivos dá para baixar (uma página diz 5 por hora, outra 10 por minuto), se a v3 exige conta pós-paga e qual é o desconto de parceiro.
- **Regras que pegam:** número parado há 90 dias pode ser apagado; o token tem de ser trocado a cada 3 meses; o cliente pode mudar de fornecedor sem pedir (aviso prévio no contrato).

## Ajustar uma loja (implantação)
A conta nova já funciona com a planilha padrão, que sai com o nome da empresa. O que for diferente vai em `"config"`, na conta da loja, em `dados/contas.json`, e vale mais que o `config.json`:
```
"config": {"cabecalhos_estoque": {"preco": "Preço Venda"}, "modelo_xlsx": "modelo.xlsx", "celula_empresa": "", "linha_inicial": 12, "linha_final": 40}
```
- **Colunas do estoque:** `cabecalhos_estoque` diz o nome que o ERP dá a cada coluna (maiúsculas e acentos não importam). O gerente envia a exportação (CSV ou XLSX) em "Atualizar estoque e preços". Arquivo sem alguma das 4 colunas é recusado e o estoque anterior continua; a versão anterior fica em `estoque.anterior.csv`.
- **Planilha da empresa:** pôr o arquivo na pasta da loja, apontar em `modelo_xlsx` e ajustar linhas e colunas. `celula_empresa` vazia não escreve o nome por cima do modelo.

## Custos
- Claude: Opus 5.5 com esforço baixo; cerca de R$ 0,10–0,30 por pedido (estimativa, medir com pedidos reais). Com o WhatsApp da loja ligado, cada conversa que não seja só cumprimento gasta uma leitura, mesmo sem pedido dentro. Pedido de 20 itens sem código: uns R$ 0,25 a mais, pela segunda pergunta; com código, uns R$ 0,04.
- VPS, domínio e backup.
- Asaas (página de preços, 24/12/2026): sem mensalidade; Pix ou boleto R$ 1,99 por recebimento e cartão R$ 0,49 + 2,99% (nos 3 primeiros meses da conta, R$ 0,99 e R$ 0,49 + 1,99%); nota fiscal de serviço R$ 0,49. Os avisos ao cliente vêm ligados: e-mail e SMS, R$ 0,99 por cobrança paga, e ligação de robô para quem atrasou, R$ 0,55 cada. Dá para desligar no cadastro do cliente.
- WhatsApp da loja: US$ 0,001 por mensagem, na Gupshup, com recarga mínima de US$ 10 que não volta. Número à parte (tabela da Meta de 01/10/2026): receber é grátis e cada resposta custa R$ 0,035, com 1.000 grátis por mês.

## Limites conhecidos
- Conta: sem confirmação de e-mail, sem "esqueci a senha" por e-mail (é à mão, ver "Conta e mensalidade") e sem trocar de plano pela tela.
- Os planos falam em 300 e 1.000 orçamentos por mês, mas o programa ainda não conta: só o número de vendedores é limitado.
- WhatsApp da loja: sem teto de pedidos por cliente (pôr um antes de publicar, porque cada leitura gasta IA). Quem demora mais de um minuto entre uma mensagem e outra vira dois pedidos. "Muda para 5" numa mensagem separada não é entendido. Se o servidor reiniciar nesse minuto, o pedido fica só na conversa.
- Áudio: transcrito no próprio servidor (faster-whisper, modelo small, ~0,5 GB baixado no primeiro uso). Um áudio por vez, somando todas as lojas; códigos falados vêm na lista de "conferir".
- Mensagens repetidas do WhatsApp e tentativas de senha são contadas só em memória; não rodar duas cópias do programa sobre a mesma `dados/`.
- Corrigir um item pelo código pede o código inteiro (maiúscula, hífen e espaço não importam); com um pedaço dele, procurar pelo nome.
- O estoque é o último relatório enviado, não o ERP em tempo real.
- Unidade (metro, caixa, saco): só é conferida nos itens achados pelo nome; com código, vale a quantidade pedida vezes o preço do cadastro.
- Sem consulta a fornecedores (ver os termos de uso de cada portal antes de automatizar).
