# Poeira Estelar na App Store (iPhone): guia passo a passo

Já está pronto:
- **projeto iPhone** (pasta `ios/`):
  - ícone e ecrã de arranque;
  - só iPhone e só modo vertical;
  - ecrã inteiro;
  - "Entrar com Apple" ativado (a Apple obriga a ter, porque o jogo tem login Google);
- **capturas para a App Store** no tamanho que a Apple pede (6,9", 1320×2868): pasta `store/capturas-iphone/`;
- **política de privacidade**: https://poeira-estelar.web.app/privacidade.html (termos de utilização: https://poeira-estelar.web.app/termos.html);
- **textos da loja**: os mesmos da Google Play, em `store/ficha-google-play.md`.

A Apple **não tem** a regra dos 12 testers durante 14 dias. A revisão costuma demorar 1 a 2 dias.

---

## Passo 1: conta Apple Developer (99 €/ano)
1. No Mac ou iPhone, abre a app **Apple Developer** (ou vai a **https://developer.apple.com/programs/enroll**).
2. Entra com o teu **Apple ID**, que tem de ter a autenticação de dois fatores ativa.
3. Escolhe **Individual** e paga os 99 €. A aprovação demora de umas horas a 2 dias.
   - Na loja aparece o teu nome como "programador". Se quiseres que apareça o nome de uma empresa, tem de ser conta de **Organização**, e para isso é preciso um número D-U-N-S.

## Passo 2: instalar o Xcode
Instala o **Xcode** a partir da **App Store** do Mac. É grande (cerca de 10 GB). Abre-o uma vez, aceita os termos e deixa-o instalar os componentes. Se pedir para instalar o **iOS** (simulador e ferramentas), aceita.

## Passo 3: ligar a app iPhone ao Firebase (obrigatório antes de compilar)
Sem este ficheiro, a app fecha ao abrir.
1. Consola do Firebase: **Visão geral do projeto** > **+ Adicionar app** > **iOS**.
2. **ID do pacote da Apple:** `pt.poeiraestelar.app`. Apelido: **Poeira Estelar iPhone**. Carrega em **Registrar app**.
3. Descarrega o **GoogleService-Info.plist** e envia-mo, ou cola aqui o conteúdo. Não é secreto, tal como a configuração web. Eu ponho-o no sítio certo e configuro o login Google para iPhone.
4. Ativa o login com Apple no Firebase: **Authentication** > **Método de login** > **Adicionar novo fornecedor** > **Apple** > **Ativar** > **Salvar**. Para o iPhone não é preciso preencher mais nada.

## Passo 4: abrir o projeto no Xcode
Depois de eu confirmar que o ficheiro do passo 3 está no projeto, no Terminal:
```
cd ~/trabalho/app
git pull
npm install
npm run ios
```
Abre-se o Xcode. Da primeira vez, ele descarrega os pacotes (Firebase, etc.) durante uns minutos. Aparece "Fetching…" no topo.

## Passo 5: assinar a app com a tua conta
No Xcode:
1. Na coluna da esquerda, carrega em **App** (o ícone azul, no topo).
2. Separador **Signing & Capabilities**.
3. **Team:** escolhe o teu nome. Se não aparecer: **Add an Account…** e entra com o Apple ID da conta Developer.
4. Deixa marcado **Automatically manage signing**. O Xcode cria sozinho tudo o que é preciso, incluindo o "Sign in with Apple".

Para experimentar no teu iPhone: liga-o ao Mac por cabo, escolhe-o no topo do Xcode (ao lado de "App") e carrega em ▶️. Da primeira vez, no iPhone vai a **Definições > Geral > VPN e gestão de dispositivos** e confia no teu certificado. Pode também ser preciso ativar o **Modo de programador** em Definições > Privacidade e segurança.

## Passo 6: criar a app no App Store Connect
1. Vai a **https://appstoreconnect.apple.com** > **Apps** > **+** > **Nova app**.
2. Preenche:
   - **Plataforma:** iOS
   - **Nome:** Poeira Estelar. Se já existir, a Apple não deixa. Usa por exemplo "Poeira Estelar: Hordas".
   - **Idioma principal:** Português (Portugal)
   - **ID do pacote:** pt.poeiraestelar.app
   - **SKU:** poeira-estelar
   - **Acesso:** Acesso total

## Passo 7: enviar a app (o "Archive")
No Xcode:
1. No topo, onde escolhes o dispositivo, escolhe **Any iOS Device (arm64)**.
2. Menu **Product** > **Archive**. Demora uns minutos.
3. Abre-se a janela **Organizer**. Carrega em **Distribute App** > **App Store Connect** > **Upload**, deixando as opções que vêm por defeito.
4. Ao fim de 10 a 30 minutos, a versão aparece no App Store Connect, no separador **TestFlight**.
   - Com o **TestFlight** podes instalar no teu iPhone e convidar amigos antes de publicar.

## Passo 8: ficha da loja e envio para revisão
No App Store Connect, na tua app:
- **Capturas de ecrã (iPhone 6,9"):** as imagens de `store/capturas-iphone/`.
- **Texto promocional / Descrição / Palavras-chave:** copia de `store/ficha-google-play.md`. Palavras-chave sugeridas: `espaço,naves,sobrevivência,hordas,monstros,arcada,multijogador,roguelike`
- **URL de suporte** e **URL de marketing:** https://poeira-estelar.web.app
- **Email de contacto (App Review e suporte):** info.poeira.estrelar@gmail.com
- **Política de privacidade (URL):** https://poeira-estelar.web.app/privacidade.html
- **Categoria:** Jogos > Ação (secundária: Arcada)
- **Classificação etária:** questionário. Responde "Violência de desenhos animados ou fantasia: pouco frequente/ligeira" e "não" ao resto, exceto **"Conteúdo gerado pelo utilizador / comunicação entre utilizadores": sim** (o chat entre amigos). O jogo já cumpre a regra 1.2 da Apple: filtro de palavrões, botão **Denunciar**, botão **Bloquear** e email de contacto na ficha.
- **Privacidade da app** ("Recolha de dados"): **Sim, recolhemos dados**:
  - *Informações de contacto > Endereço de email*: funcionalidade da app; associado à identidade; sem rastreio
  - *Informações de contacto > Nome*: funcionalidade da app; associado à identidade; sem rastreio
  - *Identificadores > ID do utilizador*: funcionalidade da app; associado à identidade; sem rastreio
  - *Conteúdo do utilizador > Conteúdo de jogo*: funcionalidade da app; associado à identidade; sem rastreio
  - *Conteúdo do utilizador > Outro conteúdo do utilizador* e *Emails ou mensagens de texto* (chat entre amigos): funcionalidade da app; associado à identidade; sem rastreio
- **Preço:** Gratuito. **Disponibilidade:** todos os países, ou os que quiseres.
- **Compilação:** escolhe a versão que enviaste no passo 7.
- **Informações para a revisão:** não é preciso conta de demonstração, porque dá para jogar como convidado. Nas notas escreve: *"Game can be played without an account (guest mode). Sign in is optional and only used to sync progress between devices. Account deletion: menu Conta > Apagar conta e progresso."*

Carrega em **Adicionar para revisão** > **Enviar para revisão**. 🎉

---

## Atualizações futuras
```
cd ~/trabalho/app
git pull
npm run ios
```
No Xcode, repete o **passo 7**. Eu trato de aumentar o número da versão em cada atualização.
