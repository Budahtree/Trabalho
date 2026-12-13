# Poeira Estelar na Google Play: guia passo a passo

Já está pronto:
- **projeto Android** (pasta `android/`): ícone, ecrã de arranque, modo vertical e ecrã inteiro. Já compilado e testado;
- **política de privacidade**: https://poeira-estelar.web.app/privacidade.html (termos de utilização: https://poeira-estelar.web.app/termos.html);
- **ficha da loja**: textos, respostas aos questionários e imagens, em `store/ficha-google-play.md` e na pasta `store/`.

O resto fazes tu, no Mac, seguindo os passos abaixo.

---

## Passo 1: conta de programador (comece já, demora uns dias)
1. Vai a **https://play.google.com/console** e entra com a tua conta Google.
2. Tipo de conta: **Pessoal** (a não ser que tenhas empresa).
3. Paga a taxa única de **25 $** e faz a **verificação de identidade** (Cartão de Cidadão). A Google demora 1 a 3 dias a aprovar.
4. Vão pedir-te para confirmar um **telemóvel Android** com a app da Play Console instalada.

> **Regra das contas pessoais:** antes de publicares para todos, tens de fazer um **teste fechado com pelo menos 12 pessoas durante 14 dias seguidos**. Vai já juntando 12 amigos ou familiares com Android e os emails Google deles.

## Passo 2: instalar o Android Studio
1. Descarrega em **https://developer.android.com/studio** (versão para Mac com chip Apple ou Intel, conforme o teu Mac).
2. Instala e abre. Escolhe a instalação **Standard** e deixa-o descarregar tudo (pode demorar 10 a 20 minutos).

## Passo 3: ligar a app Android ao Firebase (obrigatório antes de compilar)
Sem este ficheiro, a app fecha ao abrir.
1. Consola do Firebase: **Visão geral do projeto** > **+ Adicionar app** > ícone **Android**.
   - **Nome do pacote:** `pt.poeiraestelar.app`
   - **Apelido:** Poeira Estelar Android
   - **SHA-1:** deixa em branco por agora (fica para o passo 5)
   - **Registrar app**
2. Descarrega o **google-services.json** e envia-mo, ou cola aqui o conteúdo. Não é secreto, tal como a configuração web. Eu ponho-o no projeto e digo-te quando estiver.

## Passo 4: abrir o projeto e gerar o ficheiro da app (.aab)
No Terminal:
```
cd ~/trabalho/app
git pull
npm install
npm run android
```
Isto prepara o jogo e abre o projeto no Android Studio. Da primeira vez ele fica uns minutos a "sincronizar o Gradle" (barra em baixo). Espera que acabe.

Depois, no Android Studio:
1. Menu **Build** > **Generate Signed App Bundle or APK…**
2. Escolhe **Android App Bundle** e carrega em **Next**.
3. Em **Key store path** carrega em **Create new…**:
   - **Key store path:** `Documentos/poeira-estelar-upload.jks`
   - **Password:** inventa uma palavra-passe forte (e repete)
   - **Alias:** `upload`, com a mesma palavra-passe
   - **Validity:** 30 anos
   - **First and Last Name:** o teu nome. **Country Code:** `PT`
   - **OK**
4. **Next**, escolhe **release** e carrega em **Create**.
5. Quando acabar, aparece **"locate"** num aviso. O ficheiro é `android/app/release/app-release.aab`.

> ⚠️ **Guarda bem o ficheiro `poeira-estelar-upload.jks` e a palavra-passe** (por exemplo no iCloud e num gestor de palavras-passe). Sem eles não consegues enviar atualizações sem um processo demorado na Google. **Nunca** os envies para o GitHub nem para ninguém.

## Passo 5: impressões digitais para o login Google no telemóvel
O botão "Continuar com Google" na app Android só funciona depois de dares ao Firebase as "impressões digitais" das chaves:
1. Da tua chave. No Terminal:
   ```
   "/Applications/Android Studio.app/Contents/jbr/Contents/Home/bin/keytool" -list -v -keystore ~/Documents/poeira-estelar-upload.jks -alias upload
   ```
   Escreve a palavra-passe e copia a linha **SHA1:** (algo como `AB:12:CD:…`). No Firebase: ⚙️ **Configurações do projeto** > a tua app Android > **Adicionar impressão digital** > cola > **Salvar**.
2. Da chave da Google (só existe depois de carregares o primeiro `.aab` no passo 7). Na Play Console vai a **Testar e lançar > Configuração > Integridade da app**, copia o **SHA-1 da chave de assinatura da app** e adiciona-o também no Firebase, da mesma forma.

## Passo 6: criar a app na Play Console
1. **Criar app**:
   - Nome: **Poeira Estelar**
   - Idioma: **Português (Portugal)**
   - **Jogo**, **Gratuita**
   - Aceita as declarações
2. No **Painel** aparece uma lista de tarefas. Preenche-as com o ficheiro `store/ficha-google-play.md`, onde estão todos os textos e respostas:
   - política de privacidade, acesso à app, anúncios, classificação de conteúdo, público-alvo, segurança dos dados;
   - **Ficha principal da loja**: textos e imagens da pasta `store/`.

## Passo 7: teste fechado (os 14 dias)
1. **Testar e lançar** > **Testes** > **Teste fechado** > **Criar faixa** (ou usa a "Alpha").
2. **Testadores**: cria uma lista de emails com os teus 12 (ou mais) testadores.
3. **Criar lançamento**: carrega o `app-release.aab`, escreve uma nota (ex.: "Primeira versão de teste") e **Rever e lançar**.
4. A Google revê o lançamento (de umas horas a 2 dias). Depois copia o **link de adesão** e envia-o aos testadores. Cada um abre o link no telemóvel Android, carrega em **Tornar-se testador** e instala pela Play Store.
5. Os 12 têm de **ficar inscritos 14 dias seguidos**. Pede-lhes que joguem de vez em quando, porque a Google valoriza feedback real.

> Dica: antes disso, podes usar o **Teste interno** (até 100 pessoas, sem revisão nem 14 dias) para experimentares tu no teu telemóvel logo no próprio dia.

## Passo 8: publicar para todos
Passados os 14 dias, no **Painel** aparece **"Candidatar-se ao acesso à produção"**. Respondes a umas perguntas sobre o teste e a Google decide em cerca de 7 dias. Depois disso: **Produção** > **Criar lançamento** > carrega o `.aab` > **Lançar**. 🎉

---

## Atualizações futuras
Quando eu fizer mudanças no jogo:
```
cd ~/trabalho/app
git pull
npm run android
```
No Android Studio: **Build > Generate Signed App Bundle** com a mesma chave. Depois, na Play Console, **Criar lançamento** e carregar o `.aab` novo. Eu trato de aumentar o número da versão (`versionCode`) em cada atualização. Se te esqueceres de me pedir, a Play Console recusa o ficheiro com o erro "Version code 1 has already been used".

O site **poeira-estelar.web.app** continua a atualizar-se sozinho, como até aqui.
