# ⚙️ Autocrat Custom — Sistema de Geração e Envio de Documentos
> Sistema equivalente ao Autocrat, construído 100% em Google Apps Script.

---

## 📦 Arquivos do Projeto

| Arquivo | Descrição |
|---|---|
| `Code.gs` | Código principal (backend) |
| `Sidebar.html` | Interface gráfica (sidebar) |

---

## 🚀 Como Instalar

### 1. Abra o Google Sheets
Crie ou abra a planilha onde estão os dados.

### 2. Acesse o Apps Script
Menu: **Extensões → Apps Script**

### 3. Cole os arquivos
- Renomeie o arquivo padrão `Código.gs` para `Code.gs` e cole o conteúdo de `Code.gs`
- Clique em **+** (novo arquivo) → **HTML** → nomeie como `Sidebar` e cole o conteúdo de `Sidebar.html`

### 4. Salve e recarregue a planilha
Pressione `Ctrl+S` no editor, volte à planilha e recarregue a página.

### 5. Crie as abas necessárias
Menu: **⚙️ Autocrat Custom → Criar Abas Necessárias**

Isso criará automaticamente:
- Aba **CONFIG** — onde as configurações são salvas
- Aba **MAPEAMENTO** — (opcional) mapeamento de variáveis

---

## 📋 Estrutura da Planilha de Dados

Sua aba de dados deve ter cabeçalhos na primeira linha. Exemplo:

| Nome | Estado | Email | Cargo |
|---|---|---|---|
| João Silva | SP | joao@email.com | Analista |
| Maria Souza | RJ | maria@email.com | Gerente |

> A coluna **Enviado** será criada automaticamente.

---

## 📄 Configuração do Template (Google Docs)

No seu Google Docs, use variáveis no formato:

```
<<NOME_DA_COLUNA>>
```

Exemplos:
- `<<Nome>>` — insere o nome
- `<<Estado>>` — insere o estado
- `<<Cargo>>` — insere o cargo

As variáveis funcionam **em qualquer lugar** do documento: corpo, cabeçalho, rodapé.

---

## ⚙️ Campos de Configuração

| Campo | Descrição | Aceita Variáveis? |
|---|---|---|
| Template ID | ID ou link do Google Docs | ❌ |
| Aba de Dados | Nome da aba com os dados | ❌ |
| Nome do Arquivo | Nome base do PDF gerado | ✅ |
| Pasta de Destino | ID ou link da pasta no Drive | ❌ |
| Destinatários | Coluna de e-mail ou e-mails fixos | ✅ |
| Assunto | Assunto do e-mail | ✅ |
| Corpo do E-mail | HTML do e-mail | ✅ |
| Anexo Fixo | Link de um arquivo no Drive | ❌ |
| Anexo por Linha | Variável(is)/coluna(s) com link(s) do Drive por registro — separe múltiplos por vírgula | ✅ |
| Limite | Máx. de linhas por execução | ❌ |

---

### 🔠 Formatando variáveis (MAIÚSCULA, minúscula, Nome Próprio)

Para forçar o texto de uma variável a partir do próprio template, use uma **função** dentro do marcador:

| Escreva | Valor da planilha: `joão DA silva` | Resultado |
|---|---|---|
| `<<MAIUSCULA(Presidentes_NOME)>>` | | **JOÃO DA SILVA** |
| `<<MINUSCULA(Presidentes_NOME)>>` | | joão da silva |
| `<<TITULO(Presidentes_NOME)>>` | | João da Silva |

- Vale **em tudo**: no documento do Google Docs (corpo, cabeçalho e rodapé), no assunto, no corpo do e-mail, nos destinatários, no nome do arquivo e nos anexos por linha. O estilo do marcador no Docs (negrito, tamanho, cor) continua sendo herdado pelo valor.
- Dá para combinar: `<<TITULO(MINUSCULA(Presidentes_NOME))>>`.
- `TITULO` (nome próprio) deixa *de, da, do, das, dos, e* em minúscula (menos no começo), trata hífen e apóstrofo (`Maria-Clara`, `D'Ávila`) e mantém `II`, `III` e `IV` em maiúscula.
- O nome da função aceita acento e caixa mista (`maiúscula`, `Maiuscula`), plural e os equivalentes do Google Sheets (`UPPER`, `LOWER`, `PROPER`).
- Uma coluna com o nome exato sempre vence: colunas como `Valor (R$)` continuam funcionando normalmente.
- Digite `<<` nos campos ou no editor e escolha a função na lista; depois escolha a coluna.
- O **Preview** avisa se a função estiver escrita errada (`MAIUSCLA`) ou se a coluna não existir. Valor errado vira vazio, como uma coluna inexistente.

### 🪟 Painel lateral ou popup grande

O botão no canto superior direito do painel alterna entre a **barra lateral** (420px) e um **popup grande** (1100×720, com o formulário centralizado e o editor maior). O popup não bloqueia a planilha. O último modo escolhido fica salvo e é usado por **📋 Abrir Painel**; os itens **📌 Abrir em painel lateral** e **🪟 Abrir em popup grande** do menu abrem direto no modo desejado (use o lateral se o popup abrir em branco). Ao trocar de modo, o que você editou e ainda não salvou é levado para o painel novo (restaurado como rascunho, sem alterar a configuração salva). A troca é bloqueada enquanto uma execução está em andamento.

O painel **já abre preenchido**: o servidor entrega abas, configuração, rascunho e colunas dentro do próprio HTML, sem depender de uma ida e volta ao servidor para mostrar os dados. Um vigia de conexão confere periodicamente se o servidor responde; se não responder, aparece a faixa **"Sem resposta do servidor"** (Salvar e Executar ficam indisponíveis, sem travar a tela), o painel tenta reconectar sozinho e a faixa some quando a conexão volta. O cabeçalho mostra a versão (`build`) e a barra de status mostra "● Conectado" e o tempo da última verificação, para diagnóstico.

> **Atenção ao editar o `Sidebar.html`:** ele é servido como template do Apps Script, então a sequência de caracteres que abre um scriptlet só pode aparecer na tag `estadoInicial`, nunca em código, comentário ou texto. Isso quebraria a abertura do painel.

Se o painel for aberto sem esses dados embutidos, ele busca tudo em **uma única chamada** ao servidor. Se o servidor demorar mais de 15 s, o painel tenta de novo sozinho (até 3 vezes) e, se continuar sem resposta, mostra a mensagem "O servidor não respondeu" com o botão **↻ Recarregar** na barra de status.

### 📝 Editor do corpo do e-mail

O corpo é um editor visual: você escreve como em um editor de texto e **não precisa digitar tags**. Negrito, itálico, sublinhado, tachado, fonte, tamanho, cores, alinhamento, listas e links ficam na barra de ferramentas.

- **Enter** insere uma linha em branco entre parágrafos (`<br><br>`); **Shift+Enter** quebra só a linha (`<br>`). Dentro de listas, o Enter funciona normalmente.
- O botão **HTML** mostra e permite editar as tags; **Visual** volta ao editor. A barra de formatação fica desativada no modo HTML.
- HTML avançado (`<style>`, comentários condicionais do Outlook, tabelas com `class`, atributos ou estilos que o editor não suporta) abre direto no modo HTML, para nada se perder. Se você não editar no modo visual, o HTML salvo permanece exatamente como estava.
- Por segurança, scripts, formulários e atributos como `onclick` são sempre removidos do editor. Colar do Word mantém só a formatação básica.
- Variáveis `<<Coluna>>` continuam sendo salvas literalmente e funcionam normalmente, inclusive dentro de links.

### ✍️ Autocomplete de variáveis

Nos campos Destinatários, CC, CCO, Assunto, Nome do Arquivo e Anexo por Linha, comece a digitar `<<` (ou apenas as primeiras letras do nome da coluna). No corpo do e-mail a lista abre ao digitar `<<`, para não atrapalhar a escrita normal. A lista suspensa mostra as colunas da primeira linha da aba de dados (mais `<<linha>>`). Use ↑/↓ e **Enter/Tab** (ou clique) para escolher e **Esc** para fechar. É preciso ter a aba de dados selecionada.

### 👁 Preview do e-mail

No editor do corpo, o botão **Preview** mostra o e-mail renderizado, com Para/CC/CCO/Assunto, usando os dados da **linha 2** da planilha (a primeira linha de dados). Variáveis inexistentes ou vazias são listadas em um aviso. O preview não altera a planilha.

Os **anexos** aparecem como no e-mail real, em chips com tipo, nome e tamanho (sem abrir os arquivos), na mesma ordem do envio: o PDF gerado (nome já com as variáveis substituídas), os anexos fixos e os anexos por linha. Arquivos nativos do Google aparecem já com a extensão em que serão enviados (`.xlsx`, `.docx`, `.pptx`), um link que não abre aparece em vermelho, e há um aviso se a soma passar de 25 MB. Destinatários, CC e CCO são mostrados já limpos (sem vírgulas sobrando), como serão enviados.

---

## 🗺️ Aba MAPEAMENTO (Opcional)

Se os nomes das variáveis no template forem diferentes dos cabeçalhos da planilha, use a aba **MAPEAMENTO**:

| Variável no Template | Coluna na Planilha |
|---|---|
| `<<NOME_COMPLETO>>` | Nome |
| `<<UF>>` | Estado |
| `<<EMAIL_DEST>>` | Email |

Se essa aba não existir ou estiver vazia, o sistema usa correspondência direta (nome da variável = nome da coluna).

---

## 🔄 Fluxo de Processamento

Para cada linha da planilha:

1. ✅ Verifica se a coluna **Enviado** está vazia (ignora linhas com "SIM")
2. 🔄 Substitui as variáveis em todos os campos configurados
3. 📄 Copia o template Google Docs
4. ✏️ Substitui as variáveis dentro do documento
5. 🖨️ Converte o documento para PDF
6. 💾 Salva o PDF na pasta do Drive
7. 📎 Adiciona o PDF e o anexo fixo (se configurado)
8. 📎 Adiciona o anexo por linha (se configurado com variável/link válido)
9. ✉️ Envia o e-mail com os anexos
10. ✅ Marca "SIM" na coluna Enviado

---

## 🛡️ Permissões Necessárias

Na primeira execução, o Google solicitará permissões para:
- **Google Drive** — criar e ler arquivos
- **Google Docs** — abrir e editar documentos
- **Gmail** — enviar e-mails
- **Spreadsheets** — ler e escrever na planilha

Clique em **Avançado → Ir para [nome do projeto]** e autorize.

---

## ⚡ Dicas e Boas Práticas

- **Limite recomendado**: 50–100 linhas por execução para evitar timeouts e cotas
- **Cotas do Gmail**: O Google permite ~100 e-mails/dia para contas gratuitas e ~1.500 para Google Workspace
- **Template compartilhado**: Certifique-se de que o template e a pasta estejam acessíveis pela conta que executa o script
- **Teste antes**: Use sempre **🧪 Testar (1 linha)** antes de executar em massa
- **Pasta separada**: Use uma pasta exclusiva no Drive para os PDFs gerados

---

## ❓ Solução de Problemas

| Problema | Solução |
|---|---|
| "Aba não encontrada" | Verifique o nome exato da aba no campo de configuração |
| "Template não encontrado" | Verifique se o ID/link está correto e o arquivo é acessível |
| "Pasta não encontrada" | Verifique se o ID/link da pasta está correto |
| E-mail não enviado | Verifique se o e-mail na planilha é válido |
| Variáveis não substituídas | Verifique se o nome da variável corresponde exatamente ao cabeçalho |

---

## 📝 Exemplo de Corpo de E-mail (HTML)

```html
<p>Olá <b><<Nome>></b>,</p>
<p>Segue em anexo o documento referente ao estado <b><<Estado>></b>.</p>
<p>Este documento foi gerado automaticamente para o cargo de <b><<Cargo>></b>.</p>
<br>
<p>Atenciosamente,<br>
<b>Equipe de Documentos</b></p>
```

---

*Sistema desenvolvido com Google Apps Script — sem dependências externas.*
