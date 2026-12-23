# FastQuote (site + WhatsApp opcional)

O vendedor manda o pedido do cliente (texto, foto/print, PDF, planilha ou áudio) e recebe o orçamento em .xlsx, no modelo da empresa, com preço e estoque, achados pelo código ou pelo nome do produto.
- **Site (principal):** abre o endereço no celular ou PC, toca em Entrar, põe usuário e senha, arrasta/cola o pedido, toca na opção certa dos itens com dúvida, vê o orçamento inteiro numa tabela, corrige o que quiser tocando no item e baixa a planilha. Sem número extra, sem Meta.
- **WhatsApp (opcional):** encaminha o pedido para um número da empresa na **API oficial do WhatsApp**, sem QR Code nem risco de banimento.

## Arquivos
- `app.py`: servidor (site + webhook do WhatsApp; lê o pedido com o Claude, cruza com o estoque, gera a planilha)
- `layouts/a-catalogo.html`: a entrada do site (`/`), a apresentação que qualquer visitante vê. Os outros layouts da pasta são rascunhos e não aparecem no site
- `pagina.html`: a tela do orçamento (`/entrar`), com usuário e senha e a mesma cara da apresentação
- `config.json`: modelo do cliente (qual planilha, quais colunas, onde fica o estoque)
- `escolhas.json`: o que os vendedores da loja já escolheram, ao lado do arquivo de estoque. O programa cria sozinho, não vai para o GitHub e entra no backup do servidor. Apagar = esquecer tudo
- `pagamentos.json`: as mensalidades que o Asaas avisou, um arquivo só para todas as cópias, na pasta acima delas. O programa cria sozinho, não vai para o GitHub e entra no backup do servidor. Apagar = bloquear todos os clientes que pagam pelo Asaas
- `demo/`: dados fictícios e `ver.py`, que abre o site com IA simulada. `loja.csv` é a loja de construção que aparece nele; `estoque.csv` (peças) é o do `teste.py` e do `config.json`; `modelo.xlsx` é gerado por `criar_modelo.py`
- `teste.py`: teste local, sem WhatsApp e sem gastar API
- `teste_ia/`: teste com a IA de verdade, gasta crédito da API. Rodar `chave.py`, colar a chave em http://localhost:5695 e rodar `rodar.py`
- `sincronizar.ps1`: envia as mudanças para o GitHub; roda sozinho no fim de cada resposta do Claude (hook `Stop` em `~/.claude/settings.json`). Log em `%TEMP%\orcamento-sync.log`. Em outro PC: clonar o repositório e, se quiser o envio automático lá, ajustar o caminho do script no hook.

## Testar no PC (grátis)
```
.venv\Scripts\python.exe teste.py
```
Ver o site sem chave e sem gastar, com IA simulada (qualquer pedido dá o mesmo resultado): rodar `.venv\Scripts\python.exe demo\ver.py` e abrir http://localhost:5696. Escolher, baixar e mandar outro pedido mostra o que ele lembrou; fechar e abrir de novo começa do zero.

Abrir o site no próprio PC (precisa de `ANTHROPIC_API_KEY` para ler pedidos de verdade; poucos centavos por pedido):
```
$env:VENDEDORES="joao:senha1"; $env:GERENTES="joao"; .venv\Scripts\python.exe app.py
```
e entrar em http://localhost:8080/entrar com joao / senha1 (http://localhost:8080 abre a apresentação).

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

## Colocar no ar (site)
Ainda não testado num servidor de verdade. Um servidor atende todos os clientes: uma cópia da pasta e uma porta para cada um, em `/srv/fastquote/<cliente>/`. A cópia `site` é a da entrada e a que recebe os avisos de pagamento.

**Uma vez só:**
1. **Servidor:** uma VPS com Ubuntu, no Brasil, de R$ 22 a 33/mês no plano de 24 meses (preços de 23/12/2026). Cada cópia usa uns 90 MB parada e 460 MB depois do primeiro áudio, com pico de 760 MB (medido no PC): **2 GB de RAM** dão para 2 ou 3 clientes, 4 GB para uns 7.
2. **Domínio:** .com.br no Registro.br (~R$ 40/ano), com o endereço principal e o de cada cliente (`cliente.fastquote.com.br`) apontando para o IP do servidor.
3. **HTTPS:** o Caddy na frente, que pega o certificado sozinho. **Sem HTTPS a senha viaja aberta: nunca rodar o site sem ele.** O `app.py` só atende o próprio servidor, então de fora só se entra pelo Caddy. No `/etc/caddy/Caddyfile`, um bloco por cópia:
```
cliente.fastquote.com.br {
	reverse_proxy localhost:8081
}
```
4. **Serviço** que reinicia sozinho, um arquivo para todas as cópias, `/etc/systemd/system/fastquote@.service`. A pasta `/srv/fastquote` tem de ser do usuário `fastquote`, que grava nela os pagamentos, o estoque e as escolhas:
```
[Service]
User=fastquote
WorkingDirectory=/srv/fastquote/%i
EnvironmentFile=/srv/fastquote/%i/.env
ExecStart=/srv/fastquote/venv/bin/python app.py
Restart=always

[Install]
WantedBy=multi-user.target
```
5. **Backup:** ligar o automático do provedor (R$ 5–10/mês, quando não vem incluso).

**A cada cópia (o site e cada cliente):**
1. Copiar a pasta e adaptar (ver "Adaptar para cada cliente").
2. `.env` com as variáveis do topo do `app.py`: `PORTA`, `ANTHROPIC_API_KEY`, `VENDEDORES` (um login por vendedor, senha sorteada) e `GERENTES`.
3. Bloco no Caddyfile, `systemctl reload caddy` e `systemctl enable --now fastquote@<cliente>`.
4. Mandar o endereço (`https://cliente.fastquote.com.br/entrar`) e os logins para os vendedores.

## Mensalidade: o acesso só abre com o pagamento (Asaas)
O cliente paga por Pix, boleto ou cartão numa cobrança do Asaas; o Asaas avisa a cópia `site` (`/pagamento`), que anota em `/srv/fastquote/pagamentos.json`, e a cópia daquele cliente abre sozinha. Sem pagar, quem entra vê "Falta o pagamento" (o gerente, com o valor e o link; o vendedor, só o aviso), o WhatsApp responde que está suspenso e nada gasta IA.
- **Abre** quando o Asaas confirma: Pix e cartão na hora, boleto quando o banco avisa. No cartão, o dinheiro só cai na conta uns 32 dias depois.
- **Fecha** 5 dias depois do vencimento da mensalidade seguinte, se ela não cair (`TOLERANCIA`, no `app.py`; depois de mês curto, até 8 dias), ou na hora em que um pagamento é estornado. Nesses 5 dias a tela não avisa nada: quem lembra o cliente do vencimento é o Asaas, por e-mail e SMS.
- **Só conta a cobrança da assinatura:** a implantação, cobrada à parte, não abre o acesso.
- **Liberar à mão:** marcar a cobrança como recebida em dinheiro no Asaas. **Sem cobrança** (piloto, cortesia): deixar `ASAAS_ASSINATURA` vazia.

**Ligar, uma vez só:** primeiro na conta de teste (sandbox.asaas.com, dinheiro de mentira), depois na de verdade. No Asaas: menu do usuário → Integrações → Webhooks → Criar, com o endereço exato `https://fastquote.com.br/pagamento`, "Gerar token", envio sequencial e os eventos de cobrança. O token vai no `.env` da cópia `site`, em `ASAAS_TOKEN`.

**A cada cliente novo:** cadastrar o cliente e criar a assinatura mensal no Asaas (valor do plano e primeiro vencimento, ele escolhe como pagar). A assinatura aparece em `pagamentos.json` (`sub_…`, com a descrição que você deu): pôr em `ASAAS_ASSINATURA` no `.env` da cópia dele e reiniciar. Antes de mandar o endereço, abrir `/entrar`: tem de aparecer "Falta o pagamento". Se abrir direto, o código não foi posto e o acesso está de graça.

Site fora do ar: o Asaas tenta de novo, e depois de 15 falhas seguidas para e avisa por e-mail. Reativar em Webhooks em até 14 dias, senão os avisos se perdem.

## WhatsApp (opcional, para quem quiser)
1. **Conta da Meta (no nome do cliente):** developers.facebook.com → criar app "Business" → produto **WhatsApp** → cadastrar e verificar um número (não pode estar em uso no app WhatsApp comum).
2. **Token permanente:** Configurações do negócio → Usuários do sistema → token com `whatsapp_business_messaging` e `whatsapp_business_management`.
3. Variáveis `WHATSAPP_*`, `NUMEROS_AUTORIZADOS` e `NUMEROS_ESTOQUE`.
4. **Webhook na Meta:** URL `https://cliente.seu-dominio.com.br/`, o mesmo verify token, campo **messages**.

## Adaptar para cada cliente
- Trocar `modelo_xlsx` pelo modelo dele e ajustar linhas/colunas no `config.json`.
- Estoque: o gerente envia a exportação do ERP (CSV ou XLSX) pelo site ("Atualizar estoque e preços") ou pelo WhatsApp com a palavra **ESTOQUE** na legenda. Em `cabecalhos_estoque`, pôr o nome que o ERP dá a cada coluna (ex.: `"preco": "Preço Venda"`; maiúsculas e acentos não importam). Arquivo sem alguma das 4 colunas é recusado e o estoque anterior continua; a versão anterior fica em `estoque.anterior.csv`.

## Custos
- Claude: Opus 5.5 com esforço baixo; cerca de R$ 0,10–0,30 por pedido (estimativa, medir com pedidos reais). Pedido de 20 itens sem código: uns R$ 0,25 a mais, pela segunda pergunta; com código, uns R$ 0,04.
- VPS, domínio e backup.
- Asaas: sem mensalidade; R$ 2,15 por Pix ou boleto recebido (metade nos 3 primeiros meses), cartão R$ 0,49 + 2,99%, avisos de vencimento por e-mail e SMS R$ 0,99 por cobrança paga (dá para desligar no cadastro do cliente), nota fiscal R$ 0,49 (página de preços, 23/12/2026).
- WhatsApp (só se usar): respostas dentro da janela de 24 h aberta pelo vendedor. Conferir a tabela atual da Meta.

## Limites conhecidos
- Login do site: a janela de usuário e senha é a do navegador, sem botão de sair; senhas na variável de ambiente e sem bloqueio por tentativas erradas; bom para poucos vendedores.
- Botão Entrar da apresentação: abre a tela da mesma cópia do programa. Com mais de um cliente, cada um entra pelo endereço dele.
- Áudio: transcrito no próprio servidor (faster-whisper, modelo small, ~0,5 GB baixado no primeiro uso). Um áudio por vez; códigos falados vêm na lista de "conferir".
- WhatsApp: controle de mensagens repetidas só em memória; não rodar duas cópias.
- Corrigir um item pelo código pede o código inteiro (maiúscula, hífen e espaço não importam); com um pedaço dele, procurar pelo nome.
- O estoque é o último relatório enviado, não o ERP em tempo real.
- Unidade (metro, caixa, saco): só é conferida nos itens achados pelo nome; com código, vale a quantidade pedida vezes o preço do cadastro.
- Sem consulta a fornecedores (ver os termos de uso de cada portal antes de automatizar).
