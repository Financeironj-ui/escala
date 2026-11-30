# Horas da Equipe

App de horas trabalhadas da equipe NJCI. Cada atendente vê a semana, as folgas e o banco de horas, e pode avisar uma ausência. O administrador lança horários, vê a escala de cada unidade, é avisado quando alguma vai ficar sem ninguém, registra ausências e coberturas, e cuida da equipe.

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
3. Em 1 ou 2 minutos o site fica em `https://financeironj-ui.github.io/escala/`.

## Uso

- **Atendente**: escolhe a unidade, toca no nome e digita a senha (padrão **0450**).
- **Administrador**: na tela inicial, toque em **Acesso do administrador** e use a senha da aba Config.
- **Banco de horas**: fecha por ciclo, do dia 27 ao dia 26 (dá para mudar em Ajustes). Só entram semanas encerradas, e a meta de cada semana é dividida pelos dias trabalhados. Horas a pagar = saldo dos ciclos fechados − horas registradas como pagas.
- **Avisos**: quando um atendente entra, altera horários ou avisa uma ausência, o aviso aparece na aba Avisos e chega um e-mail (mudança de horário: no máximo um a cada 15 minutos por atendente). Dá para desligar em Ajustes.
- **Escala** (só o administrador): a visão do dia por unidade numa linha do tempo, com quem está, quem folga, quem falta e quem cobre outra unidade.
  - **Momentos sem ninguém**: o app compara a escala com o horário de funcionamento de cada unidade (Equipe → Editar unidade) e mostra os buracos dos próximos 7 dias, com um número na aba. Também manda e-mail às 7h (hoje e os próximos 2 dias) e na hora em que um atendente muda o horário ou avisa ausência e isso deixa uma unidade sem ninguém. Se a unidade fecha para almoço em algum dia, marque no cadastro dela, para esse horário não contar.
  - **Ajustar o dia**: toque no nome da pessoa para mudar horários, marcar folga, falta, atestado, férias ou licença (com "repetir até"), lançar horas abonadas, colocar a pessoa cobrindo outra unidade (o dia todo ou só um horário) e escrever uma observação que só o administrador vê. A janela mostra na hora se a unidade fica coberta.
  - **Cobrir**: no botão da unidade com buraco, o app lista quem pode cobrir, primeiro quem está livre ou no almoço naquele horário e da mesma cidade, com as horas da semana contra a meta. Ao escolher, ele já sugere o horário (troca o almoço, estende a saída ou define a cobertura).
  - **Bateria de horas**: em cada unidade, as horas lançadas na semana de cada pessoa contra a meta, e o saldo do banco.
  - **Ocorrências do ciclo**: lista de faltas, atestados, férias, licenças, abonos, coberturas e observações do ciclo.
- **Ausências e o banco de horas**: falta desconta do banco (as horas do dia ficam devendo); atestado, férias e licença contam como dia trabalhado (abonado, pela média do dia na semana, ou pelas horas abonadas informadas). Ausência avisada pelo atendente fica "a confirmar" e não conta até o administrador classificar.
- **Imagens**: capas e fotos enviadas pelo app vão para a pasta "Horas da Equipe - imagens" no seu Google Drive, compartilhadas por link (só leitura).

## Mexer direto na planilha

Você pode editar as abas, por exemplo para corrigir um horário na aba Dias ou trocar a senha na aba Config. Use horários no formato `08:00` e datas no formato `AAAA-MM-DD`. O app pega as mudanças na próxima atualização, que acontece a cada minuto.

- **Lojas**, colunas `horario_seg` a `horario_dom`: `08:00-18:00`; se fecha para almoço, `08:00-18:00/12:00-13:00`; vazio = fechada.
- **Dias**, colunas novas: `ausencia` (Falta, Atestado, Férias, Licença ou A confirmar), `abono` (por exemplo `4:00`), `cobre_loja` (id da unidade que a pessoa cobre), `cobre_horario` (vazio = o dia todo, ou `12:00-13:00`) e `obs`.

## Atualizar o script (sem perder nada)

Se o `Code.gs` mudar:

1. No Apps Script, apague o código antigo, cole a nova versão e salve.
2. Escolha a função **setup** e clique em **Executar**. Se o Google pedir autorização de novo, autorize (a versão 2 usa o alerta diário das 7h). O setup só acrescenta o que falta (colunas, configurações, horário de funcionamento das unidades) e nunca apaga dados. Se alguma coluna que ele precisa já tiver outro conteúdo, ele avisa e não mexe em nada.
3. **Implantar → Gerenciar implantações** → lápis → **Versão: Nova versão** → **Implantar**. O URL continua o mesmo, então o `config.js` não muda.
4. Se o `index.html` também mudou, suba o arquivo novo no GitHub com o nome exato `index.html`.

## Segurança

- O repositório é público, mas não guarda dados nem senhas: tudo fica na sua planilha.
- O App da Web aceita chamadas de qualquer lugar, mas só devolve horários com senha válida. Depois de 5 senhas erradas, o acesso daquele nome trava por 10 minutos.
- A senha dos atendentes é a mesma para todos. Ela organiza quem vê o quê, mas quem souber a senha consegue entrar como outro atendente. Trocar a senha em Ajustes desconecta todo mundo.
