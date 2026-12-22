# FastQuote — contexto do projeto

Negócio próprio do usuário (fora do emprego atual): vender a distribuidoras de peças do ramo automotivo em geral (linha leve e pesada, máquinas, agrícola, empilhadeira) um sistema que lê o pedido do cliente e devolve o orçamento pronto em Excel, no modelo da distribuidora, com preço e estoque.

## Nome e site
- Marca: **FastQuote** (26/11/2026; substituiu QuoteDesk, que tinha conflito nos EUA). Em 26/11: nada no INPI; fastquote.com.br livre (domínio para começar); fastquote.com e getfastquote.com parados e à venda na GoDaddy; USPTO: marcas FASTQUOTE de software todas mortas, viva só "FARMERS FASTQUOTE" (classe 36, seguros); nenhum software de cotação chamado FastQuote. Ponto fraco: "fast quote" é expressão comum (Google difícil, INPI pode achar descritivo): pedir marca mista (nome + logo) e usar sempre a frase "orçamento automático de peças".
- **Domínios escolhidos (26/11/2026): fastquote.com.br (Brasil) + fastquoteparts.com (exterior, site com /pt-br, /es, /en).** Os dois estavam livres em 26/11; o usuário registra ele mesmo (fastquoteparts.com na Cloudflare ou GoDaddy, .com.br no Registro.br). Descartados: fastquotehq.com ("HQ" = quadrinhos no Brasil), quotetown.com (R$ 43.089,19 e lido como site de citações), fastquote.io (registrado, .io caro).
- Logo: folha de orçamento inclinada com raio e rastro de velocidade, animada (movimento contínuo) no topo do site. Arquivos em `layouts/marca/` (`logo.svg` parado, `logo-animado-loop.svg`, `logo-animado-entrada.svg`).
- Nome em inglês, mas o texto do site na língua de cada cliente. O usuário quer lançar já em várias línguas (pt-BR, espanhol, inglês) para vender no Brasil e fora ao mesmo tempo: um domínio internacional com /pt-br, /es, /en e o fastquote.com.br levando para /pt-br.
- .com livres em 26/11/2026: fastquotehq.com, fastquoteparts.com, fastquotebr.com, fastquotesoftware.com, fastquotesystem.com. Mais barato: .com na Cloudflare (preço de custo, ~US$ 11/ano) ou GoDaddy (R$ 0,01 no 1º ano no plano de 3 anos, depois R$ 109,99/ano); .com.br no Registro.br (R$ 40/ano).
- Domínios (GoDaddy, 26/11/2026): fastquote.com à venda por R$ 2.215.002,96 (descartado); getfastquote.com por R$ 10.336,68; fastquotehq.com livre (R$ 109,99/ano); getfastquote.app e fastquote.parts livres; tryfastquote.com e usefastquote.com em uso; fastquote.io registrado na GoDaddy desde 2023, sem site, vence em 05/12/2026 (não está à venda; .io novo custa R$ 499,99/ano na GoDaddy).
- Site de apresentação: `layouts/a-catalogo.html` (os outros layouts são rascunhos descartados).

## Regras que não mudam
- Nada da empresa onde o usuário trabalha (Elson, peças de empilhadeira): nenhum código, conta, senha, catálogo ou cliente de lá. Não vender para concorrentes diretos dela.
- Chaves e senhas só em variáveis de ambiente ou `.env` local, nunca no repositório.
- Dados de um cliente nunca aparecem para outro (base compartilhada futura: só dados técnicos de peças).
- Modelo do Claude: manter `claude-opus-5-5` por enquanto (decisão do usuário); trocar só depois de medir com pedidos reais.
- Prioridades do usuário: praticidade para quem usa (qualquer pessoa, sem baixar arquivo) e gastar menos token sem perder qualidade.

## O que existe (testado só localmente, com o Claude simulado)
- `app.py`: um servidor que atende o **site** (canal principal, login HTTP Basic por vendedor) e o **WhatsApp oficial da Meta** (opcional). Lê texto, foto, PDF, planilha e áudio (faster-whisper offline), extrai itens com o Claude (saída em JSON schema), cruza com o estoque (`config.json` → CSV) pelo código ou, desde 18/12/2026, pelo nome, e preenche o modelo .xlsx. Pelo nome: busca local dos 8 mais parecidos (`parecidos`) e segunda pergunta ao Claude (`escolher`), que só aponta números dessa lista; na dúvida, preço em branco e opções para o vendedor, que desde 21/12/2026 toca na certa no site, troca do mesmo jeito os itens achados pelo nome e corrige a quantidade ali mesmo (`/orcamento` devolve os itens em JSON e `/planilha` monta o arquivo com o que foi escolhido). Desde 22/12/2026 lembra essas escolhas no pedido seguinte da mesma loja (`escolhas.json`); pergunta que depende do cliente é sempre refeita, nunca vem respondida. Regras em "Como o preço é achado" no LEIAME. O gerente atualiza o estoque mandando a exportação do ERP (site ou WhatsApp com "ESTOQUE"), validada antes de gravar.
- `pagina.html`: a página do site. `demo/ver.py`: abre o site com IA simulada, para ver a tela sem chave. `teste.py`: testes (rodar sempre depois de mudar algo). `teste_ia/`: teste com a IA de verdade, gasta crédito da API; `chave.py` abre a janela onde o usuário cola a chave, `rodar.py` passa 21 pedidos inventados e confere cada item, `conferir.py` confere os dois sem gastar. `LEIAME.md`: como rodar e colocar no ar.
- Docs na conta claude.ai do usuário: guia do cliente (https://claude.ai/artifact/WytSXj9camtCsea1CooT9f) e plano de lançamento (https://claude.ai/artifact/5KxrHd3SN7eRyfn8nzJK4a).

## Próximos passos combinados
1. **Compartilhar → Orçamento** direto do WhatsApp: PWA com share target (Android) e Atalho da Apple (iPhone).
2. **Busca de peça em níveis:** cadastro do cliente (feito em 18/12/2026: código e nome) → base de conhecimento (cache das peças já confirmadas) → catálogos do cliente convertidos em tabela → pesquisa web (máx. 3 buscas por item).
3. **Veracidade:** código só aceito se estiver escrito na página aberta (conferido por código), fonte do fabricante ou 2 fontes; marcar Confirmado / Provável / Não encontrado com link; vendedor confirma em um toque e isso alimenta a base (desde 22/12/2026 o toque no site alimenta a memória da própria loja; a base compartilhada de peças ainda não existe).
4. **Planos e contador de uso** (Essencial / Profissional / Avançado; franquia de orçamentos e de itens pesquisados).
5. Piloto com 1–2 distribuidoras medindo acerto, minutos economizados e custo por pedido.

## Ramos além de peças
Pesquisa de 16/12/2026 (28 ramos, ordem e concorrentes): https://claude.ai/artifact/Ux8bs9nBhNDkvY1FZ49aZ6

## Ainda não verificado
Leitura real e escolha pelo nome com o Claude (teste pronto em `teste_ia/`, adiado pelo usuário em 18/12/2026 por falta da chave da API; até agora só a busca local foi medida: 102 pedidos inventados de 7 ramos, produto certo entre os 8 parecidos em 102 com cadastro de 5 mil produtos e em 98 com 50 mil; os "outros nomes" que a leitura deve sugerir foram escritos à mão, sem eles cai para 85), envio real pelo WhatsApp (falta conta Meta), áudio OGG real do WhatsApp, site num celular de verdade (em 21/12/2026 só no tamanho de celular, no navegador do PC), exportação de ERP real.
