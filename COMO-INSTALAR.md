> Os nomes dos menus e botões estão em inglês, como aparecem na sua conta Google.

# Logtreino: como instalar (uns 10 minutos, uma vez só)

Não precisa de conta no Claude, nem de chave, nem de cartão. Custo: zero.

São 3 peças:
- **Planilha no Google Sheets**: onde tudo fica gravado.
- **Script do Google** (`Code.gs`): fica dentro da planilha. Entende o que você fala e grava as linhas.
- **Página** (`index.html`): a tela preta e dourada que você abre no Chrome do celular.

Faça os passos 1 a 4 no computador.

## 1. Criar a planilha
1. Abra https://sheets.new (cria uma planilha nova).
2. Dê o nome **Logtreino** (clique em "Planilha sem título", lá em cima).

## 2. Colar o script
1. In the sheet, open the **Extensions** menu and click **Apps Script**. Abre uma aba com um arquivo `Código.gs`.
2. Apague tudo que estiver lá e cole o conteúdo inteiro do arquivo **Code.gs**.
3. On the left side, click the **+** next to "Files" and choose **HTML**. Dê o nome **index** (só isso, sem `.html`).
4. Apague o que vier nele e cole o conteúdo inteiro do arquivo **index.html**.
5. Click the save icon (💾).

## 3. Preparar as abas e pegar seu código de acesso
1. In the function dropdown at the top, choose **configurar** and click **Run**.
2. Na primeira vez o Google pede autorização: **Review permissions > your account > Advanced > Go to Logtreino (unsafe) > Allow**. É normal: o "não seguro" só quer dizer que o script é seu e não passou por revisão do Google.
3. Embaixo aparece o "Registro de execução" com: `Seu código de acesso: xxxxxxxxxx`. **Anote esse código.** Ele impede que outra pessoa grave na sua planilha.
4. Volte na planilha: agora existem as abas **Séries** e **Sessões**.

## 4. Publicar o script
1. In Apps Script, click the blue **Deploy** button, then **New deployment**.
2. Click the gear icon next to "Select type" and choose **Web app**.
3. **Execute as: Me**. **Who has access: Anyone**. (Ninguém grava nada sem o seu código de acesso.)
4. Click **Deploy** and copy the **Web app URL** (termina em `/exec`).

> Se um dia trocar o `Code.gs` ou o `index`, use **Deploy > Manage deployments > pencil icon > Version: New version > Deploy**. Assim o endereço continua o mesmo.

## 5. Abrir no celular
1. Abra no Chrome do Android o endereço da página: **https://chryslogtreino.github.io/logtreino/**
2. Na primeira vez, cole o endereço `/exec` do passo 4 e o código de acesso do passo 3 → **Conectar**.
3. Quando tocar no microfone, o Chrome pergunta se pode usar o microfone: **Permitir**.
4. Atalho na tela inicial: menu ⋮ do Chrome → **Adicionar à tela inicial**.

## Como usar
- **Iniciar treino**: data e hora são automáticas. "Alterar data" serve para lançar treino de dia anterior (futuro é bloqueado).
- Toque no microfone e fale o exercício com todas as séries, por exemplo: *"Supino com halteres, série 1 aquecimento 12 kg 12 reps leve, série 2 válida 26 kg 8 reps pesado"*. Toque no quadrado para parar.
- Confira o rascunho. **Sim, gravar** grava na planilha. **Não** pede a correção: fale só o que mudou (*"a 3ª série foram 4 placas"*, *"a 2ª foi 28 kg"*, *"todas as séries foram 10 reps"*, *"o nome é Supino inclinado"*). A linha corrigida aparece destacada.
- Se o rascunho sair errado e não der para corrigir, toque em **Descartar** e fale de novo.
- Halteres: fale o peso de **cada mão**. Vai gravado como "kg/lado". Máquina em "placas" ou "kg".
- Séries iguais: *"Supino com halteres, 3 séries de 10 reps com 20 kg"* grava 3 linhas.
- Para encerrar: fale ou digite **"Treino concluído"**. Aí ele pede fadiga e sensação (1 a 5).
- Sem internet: aparece um aviso e nada se perde. Toque em **Tentar de novo** quando voltar. Se fechar o Chrome no meio, o treino continua aberto quando voltar.

## Dicas para o reconhecimento de voz
- Fale o exercício primeiro, depois cada série começando com "série 1", "série 2"...
- Diga o tipo da série se não for válida: aquecimento, pré-aquecimento ou prep. Se não disser, grava como válida.
- Comentários (leve, ok, pesado, como se sentiu) vão para a Obs, do jeito que você falou.
- Se a fala tiver mais de um exercício, o sistema pede para falar um de cada vez.
