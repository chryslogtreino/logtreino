# Logtreino: como instalar (uns 15 minutos, uma vez só)

São 3 peças:
- **Planilha no Google Sheets**: onde tudo fica gravado.
- **Script do Google** (`Code.gs`): fica dentro da planilha. Recebe o que você fala, pede ao Claude para organizar e grava as linhas.
- **Página** (`index.html`): a tela preta e dourada que você abre no Chrome do celular.

Faça os passos 1 a 5 no computador. Fica mais fácil.

## 1. Criar a planilha
1. Abra https://sheets.new (cria uma planilha nova).
2. Dê o nome **Logtreino** (clique em "Planilha sem título", lá em cima).

## 2. Colar o script
1. Na planilha: menu **Extensões → Apps Script**. Abre uma aba nova com um arquivo `Código.gs`.
2. Apague tudo que estiver lá e cole o conteúdo inteiro do arquivo **Code.gs**.
3. Do lado esquerdo, clique no **+** ao lado de "Arquivos" → **HTML**. Dê o nome **index** (só isso, sem `.html`).
4. Apague o que vier nele e cole o conteúdo inteiro do arquivo **index.html**.
5. Clique no disquete (💾 Salvar).

## 3. Chave do Claude (é o que "entende" o que você fala)
1. Entre em https://platform.claude.com (Claude Console), crie a conta e adicione crédito na parte de cobrança (Billing). Compre o **mínimo que o site deixar** e **deixe a recarga automática (auto-reload) DESLIGADA**: assim, quando o crédito acabar, simplesmente para, sem cobrar mais nada no cartão. Com o modelo Haiku, estimo menos de R$ 0,10 por treino.
2. Abra https://platform.claude.com/keys/api-keys → **Criar chave**. Se perguntar como conectar, escolha **Continuar com uma chave de API**. Dê um nome (ex.: Logtreino). Em **Escopo**, deixe o workspace padrão (**não** escolha "Organização"). Copie a chave na hora: ela aparece uma vez só e começa com `sk-ant-`.
3. No Apps Script, abra o `Code.gs`, ache a linha `var chave = 'COLE_SUA_CHAVE_AQUI';` e cole a chave no lugar de `COLE_SUA_CHAVE_AQUI` (mantendo as aspas).
4. Lá em cima, no seletor de funções, escolha **salvarChaveClaude** e clique em **Executar**.
5. Na primeira vez o Google pede autorização: **Revisar permissões → sua conta → Avançado → Acessar Logtreino (não seguro) → Permitir**. É normal: o "não seguro" só quer dizer que o script é seu e não passou por revisão do Google.
6. **Depois que rodar, apague a chave do código** (volte para `COLE_SUA_CHAVE_AQUI`) e salve. Ela já ficou guardada num cofre do script.

## 4. Preparar as abas e pegar seu código de acesso
1. No seletor de funções escolha **configurar** e clique em **Executar**.
2. Embaixo aparece o "Registro de execução" com: `Seu código de acesso: xxxxxxxxxx`. **Anote esse código.** Ele impede que outra pessoa grave na sua planilha.
3. Volte na planilha: agora existem as abas **Séries** e **Sessões**.

(Opcional) Para testar o Claude: escolha **testarInterpretacao** e Executar. No registro aparece o supino de exemplo já organizado.

## 5. Publicar o script
1. No Apps Script, botão azul **Implantar → Nova implantação**.
2. Na engrenagem ao lado de "Selecionar tipo", escolha **App da Web**.
3. **Executar como: Eu**. **Quem pode acessar: Qualquer pessoa**. (Ninguém grava nada sem o seu código de acesso.)
4. **Implantar** e copie o **URL do app da Web** (termina em `/exec`).

> Se um dia trocar o `Code.gs` ou o `index`, use **Implantar → Gerenciar implantações → lápis → Versão: Nova versão → Implantar**. Assim o endereço continua o mesmo.

## 6. Abrir no celular
**Se a página estiver no GitHub Pages** (botão de microfone da tela funciona):
1. Abra no Chrome do Android o link do Logtreino que o Claude te passar.
2. Na primeira vez, cole o endereço `/exec` do passo 5 e o código de acesso do passo 4 → **Conectar**.
3. Quando tocar no microfone, o Chrome pergunta se pode usar o microfone: **Permitir**.

**Se for "só Google"** (sem GitHub):
1. Abra o endereço `/exec` do passo 5 direto no Chrome do celular.
2. Digite o código de acesso → **Conectar**.
3. Para falar, toque no campo "Digite, se preferir…" e use o **microfone do teclado** do celular. O Google bloqueia o botão de microfone da própria página.

**Atalho na tela inicial:** no Chrome, menu ⋮ → **Adicionar à tela inicial**.

## Quanto custa e como travar
- O sistema usa o Claude **Haiku**, o modelo mais barato. Pela minha estimativa, um treino de 10 exercícios custa centavos (bem menos de R$ 0,10).
- **Trava 1 (no seu sistema):** o `Code.gs` soma o gasto e, ao passar de **R$ 10 no mês**, para de chamar o Claude até o mês virar. A página mostra o aviso. Para mudar o valor, troque `LIMITE_MENSAL_REAIS = 10` no `Code.gs` e publique uma nova versão (Implantar → Gerenciar implantações → lápis → Nova versão). Para ver quanto já foi gasto, rode a função **verGasto**.
- **Trava 2 (no Claude Console):** crédito pré-pago com recarga automática desligada. Mesmo que algo dê errado, nunca passa do crédito que você colocou.

## Como usar
- **Iniciar treino**: data e hora são automáticas. "Alterar data" serve para lançar treino de dia anterior (futuro é bloqueado).
- Toque no microfone e fale o exercício inteiro, por exemplo: *"Supino com halteres, série 1 aquecimento 12 kg 12 reps leve, série 2 válida 26 kg 8 reps pesado"*. Toque no quadrado para parar.
- Confira o rascunho. **Sim, gravar** grava na planilha. **Não** pede a correção: fale só o que mudou (*"a 3ª série foram 4 placas"*). A linha corrigida aparece destacada.
- Halteres: fale o peso de **cada mão**. Vai gravado como "kg/lado". Máquina em "placas".
- Para encerrar: fale ou digite **"Treino concluído"**. Aí ele pede fadiga e sensação (1 a 5).
- Sem internet: aparece um aviso e nada se perde. Toque em **Tentar de novo** quando voltar. Se fechar o Chrome no meio, o treino continua aberto quando voltar.
