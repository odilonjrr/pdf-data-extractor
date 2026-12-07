# Extrator SEAP — site independente

Recriação do app do Google Apps Script como site próprio. Faz o mesmo que o original (sem a aba PID, que foi retirada), em 3 abas:

| Aba | O que faz | Onde roda |
|---|---|---|
| Declarações | Lê os PDFs do SIPEN com o Claude e preenche o modelo da declaração (.docx) | Extração no servidor; .docx no navegador |
| CI para o SEI | Gera a CI com o texto padrão e a lista de nomes e RGs | Navegador |
| Mesclar | Junta vários .docx em um só | Navegador |

Só a extração passa pelo servidor, porque é lá que fica a chave da Anthropic. Nada é gravado no servidor nem no Google Drive.

## Antes de tudo: troque a chave da Anthropic

A chave que estava no `codigo.gs` foi colada num chat e deve ser considerada vazada.
1. Entre em https://console.anthropic.com/settings/keys, apague a chave antiga e crie uma nova.
2. A chave nova vai **somente** na variável de ambiente `ANTHROPIC_API_KEY` (passo 3 abaixo), nunca no código.

## Estrutura

```
api/extrair.js            função do servidor (chama o Claude)
public/index.html         a página
public/docx-utils.js      preenche, cria e mescla .docx no navegador
public/vendor/            bibliotecas (pizzip, docxtemplater), sem depender de CDN
public/modelo-declaracao.docx   (você coloca) modelo padrão da declaração
scripts/servidor-local.js servidor para rodar no seu computador (opcional; fica fora da raiz para não confundir a Vercel)
```

## Publicar na Vercel (gratuito)

1. **Modelo da declaração:** baixe do Drive o arquivo "Declarações - Isenção e Doador.docx" e salve como `public/modelo-declaracao.docx`. (Se preferir não publicar o modelo, pule este passo: o site pede o .docx na primeira vez e guarda no navegador.)
2. Suba esta pasta para um repositório **privado** no GitHub (ou use `npx vercel` direto da pasta). Se for pelo site do GitHub, arraste as **pastas** `api`, `public` e `scripts` junto com os arquivos: selecionar só arquivos deixa as pastas de fora e o deploy falha.
3. Na Vercel: *Add New > Project*, escolha o repositório, framework **Other**, e em *Environment Variables* cadastre:
   - `ANTHROPIC_API_KEY` = a chave nova
   - `APP_SENHA` = uma senha para a equipe (o site pede uma vez e guarda no navegador). Sem ela, qualquer pessoa com o link consegue usar sua chave.
   - `CLAUDE_MODEL` (opcional) = padrão `claude-haiku-5-5`
4. *Deploy*. O endereço sai no formato `https://seu-projeto.vercel.app`.

## Rodar no seu computador

Requer Node.js 20 ou mais novo.

```
npm install
cp .env.example .env      # e edite com a chave e a senha
npm start                 # abre em http://localhost:3000
```

## Ajustes comuns

- **Marcadores do modelo:** `{NOME}`, `{RG}`, `{CPF}`, `{NOME_PAI}`, `{NOME_MAE}`, `{DATA_NASCIMENTO}`. O erro de digitação antigo `{NOME_MAE)` também é aceito.
- **Texto da CI:** em `public/docx-utils.js`, função `gerarCIDocx`.

## Limites conhecidos

- Cada PDF pode ter até cerca de 3 MB (limite de 4,5 MB por requisição da Vercel, e o base64 aumenta o tamanho em ~33%).
- A mescla mantém texto, tabelas, imagens, cabeçalhos e rodapés. Ela usa os estilos e a numeração de listas do **primeiro** arquivo, então documentos com estilos muito diferentes podem mudar de aparência.
- Os dados pessoais dos PDFs são enviados à API da Anthropic para extração, como já acontecia na versão do Apps Script.
