# Horas da Equipe

App de horas trabalhadas da equipe NJCI. Cada atendente vê a semana, as folgas e o banco de horas. O administrador lança horários, recebe avisos e cuida da equipe.

O site roda no GitHub Pages e os dados ficam numa planilha do Google.

## Como funciona

- **Site** (`index.html` e `config.js`): abre no celular e no PC, sem precisar de conta.
- **Banco de dados**: uma planilha do Google com as abas Config, Lojas, Colaboradores, Dias, Metas, Pagamentos e Avisos.
- **Ponte** (`apps-script/Code.gs`): um script do Apps Script publicado como App da Web. O site conversa só com ele.

## Instalação (uma vez, cerca de 10 minutos)

### 1. Planilha e script

1. Crie uma planilha nova em [sheets.new](https://sheets.new) e dê o nome **Horas da Equipe**.
2. Abra **Extensões → Apps Script**. Apague o que estiver no editor, cole todo o conteúdo de `apps-script/Code.gs` e salve.
3. No topo do editor, escolha a função **setup** e clique em **Executar**. O Google pede autorização: escolha sua conta → **Avançado** → **Acessar (nome do projeto) (não seguro)** → **Permitir**. O aviso aparece porque o script é seu e não passou por revisão do Google.
4. Pronto: as abas foram criadas com as 4 unidades e os 13 atendentes. A **senha do administrador** aparece no registro de execução e fica na aba **Config**, na linha `senha_admin`.

### 2. Publicar a API

1. No Apps Script: **Implantar → Nova implantação**.
2. Clique na engrenagem ao lado de "Selecione o tipo" → **App da Web**.
3. **Executar como: Eu** · **Quem pode acessar: Qualquer pessoa**.
4. **Implantar** e copie o **URL do app da Web** (termina em `/exec`).

### 3. Ligar o site à planilha

1. No GitHub, abra o arquivo `config.js` e clique no lápis (Editar).
2. Cole o URL entre as aspas: `api: "https://script.google.com/macros/s/.../exec"`.
3. Clique em **Commit changes**.

### 4. Publicar o site

1. No repositório: **Settings → Pages**.
2. Em **Source**, escolha **Deploy from a branch**, branch **main** e pasta **/ (root)**, e clique em **Save**.
3. Em 1 ou 2 minutos o site fica em `https://financeironj-ui.github.io/horas-equipe/`.

## Uso

- **Atendente**: escolhe a unidade, toca no nome e digita a senha (padrão **0450**).
- **Administrador**: na tela inicial, toque em **Acesso do administrador** e use a senha da aba Config.
- **Banco de horas**: fecha por ciclo, do dia 27 ao dia 26 (dá para mudar em Ajustes). Só entram semanas encerradas, e a meta de cada semana é dividida pelos dias trabalhados. Horas a pagar = saldo dos ciclos fechados − horas registradas como pagas.
- **Avisos**: quando um atendente entra ou altera horários, o aviso aparece na aba Avisos e chega um e-mail (no máximo um a cada 15 minutos por atendente). Dá para desligar em Ajustes.
- **Imagens**: capas e fotos enviadas pelo app vão para a pasta "Horas da Equipe - imagens" no seu Google Drive, compartilhadas por link (só leitura).

## Mexer direto na planilha

Você pode editar as abas, por exemplo para corrigir um horário na aba Dias ou trocar a senha na aba Config. Use horários no formato `08:00` e datas no formato `AAAA-MM-DD`. O app pega as mudanças na próxima atualização, que acontece a cada minuto.

## Atualizar o script

Se o `Code.gs` mudar: cole a nova versão no Apps Script → **Implantar → Gerenciar implantações** → lápis → **Versão: Nova versão** → **Implantar**. O URL continua o mesmo.

## Segurança

- O repositório é público, mas não guarda dados nem senhas: tudo fica na sua planilha.
- O App da Web aceita chamadas de qualquer lugar, mas só devolve horários com senha válida. Depois de 5 senhas erradas, o acesso daquele nome trava por 10 minutos.
- A senha dos atendentes é a mesma para todos. Ela organiza quem vê o quê, mas quem souber a senha consegue entrar como outro atendente. Trocar a senha em Ajustes desconecta todo mundo.
