# Poeira Estelar: ligar ao Firebase

Esta pasta é a versão independente do jogo, que corre fora do Claude e vai dar origem às apps de Android e iPhone. Já inclui:

- **Contas:** Google, Apple, email com palavra-passe, e convidado. Quem começa como convidado e depois cria conta mantém o progresso.
- **Progresso na nuvem:** créditos, naves, árvore e missões. Ao entrar com a mesma conta noutro telemóvel, o progresso aparece lá.
- **Jogo em grupo** (até 4) pelo servidor do Firebase.
- **Terminar sessão** e **apagar conta e progresso.** A Apple obriga a que se possa apagar a conta dentro da app.
- **Regras de segurança:** cada pessoa só lê e grava o seu próprio progresso. As compras ficam numa zona onde só o servidor escreve, para ninguém as conseguir dar a si próprio.

Enquanto a configuração do Firebase estiver vazia, o jogo funciona na mesma, mas só no aparelho (sem contas nem grupo).

---

## Passo 1: criar o projeto (5 minutos)

1. Abre **https://console.firebase.google.com** com a tua conta Google.
2. Carrega em **Criar projeto** (ou "Adicionar projeto") e dá-lhe o nome **poeira-estelar**.
3. Quando perguntar pelo **Google Analytics**, deixa **ativado**. Serve para ver quantos jogadores tens e, mais tarde, para ligar os anúncios (AdMob).
4. Espera que o projeto fique criado e carrega em **Continuar**.

## Passo 2: ligar os tipos de entrada (contas)

1. No menu da esquerda: **Criação** (Build) > **Authentication** > **Começar**.
2. No separador **Sign-in method** (Método de início de sessão), ativa estes três:
   - **Anónimo:** ativar e guardar. É o modo convidado.
   - **Email/palavra-passe:** ativar só a primeira opção e guardar.
   - **Google:** ativar, escolher o teu email em "Email de suporte" e guardar.
3. O **Apple** fica para mais tarde, porque precisa da conta Apple Developer (99 €/ano). O botão já existe no jogo.

## Passo 3: criar a base de dados do progresso (Firestore)

1. Menu: **Criação** > **Firestore Database** > **Criar base de dados**.
2. Localização: **eur3 (Europa)**, ou **europe-west1 (Bélgica)**. Escolhe na Europa por causa do RGPD.
3. Modo: **produção**. As regras certas vou eu colocá-las.

## Passo 4: criar a base de dados das salas de grupo (Realtime Database)

1. Menu: **Criação** > **Realtime Database** > **Criar base de dados**.
2. Localização: **Bélgica (europe-west1)**.
3. Modo: **bloqueado**.

## Passo 5: registar a app web e enviar-me a configuração

1. Na página inicial do projeto, carrega no ícone **`</>`** (Web).
2. Nome: **Poeira Estelar**. Marca **"Configurar também o Firebase Hosting"**, para teres um link do jogo na internet.
3. Aparece um bloco assim:

   ```js
   const firebaseConfig = {
     apiKey: "...",
     authDomain: "poeira-estelar.firebaseapp.com",
     databaseURL: "https://poeira-estelar-default-rtdb.europe-west1.firebasedatabase.app",
     projectId: "poeira-estelar",
     storageBucket: "...",
     messagingSenderId: "...",
     appId: "..."
   };
   ```

4. **Copia esse bloco e envia-mo.** Não é secreto: estes valores ficam visíveis em qualquer app Firebase, e quem protege os dados são as regras de segurança.
   - Se não aparecer a linha `databaseURL`, faz o passo 4 primeiro e volta a copiar o bloco em **Definições do projeto** > **As tuas apps**.

## Passo 6: o que eu faço a seguir

- Coloco a configuração em `src/firebase-config.js`.
- Preparo as regras de segurança (`firestore.rules` e `database.rules.json`) e a versão web do jogo.
- Para publicar, há duas formas (o servidor do Firebase só aceita isto com a tua sessão):
  - **Pelo teu computador (recomendado):** instalas o Node.js (https://nodejs.org), abres esta pasta num terminal e corres:
    ```
    npm install
    npx firebase login
    npm run deploy
    ```
    Fica online em **https://poeira-estelar.web.app**, um link que qualquer pessoa pode abrir, sem conta Claude.
  - **Só as regras, à mão:** em Firestore > **Regras** colas o conteúdo de `firestore.rules`, e em Realtime Database > **Regras** colas o de `database.rules.json`. Depois carregas em **Publicar**.

---

## Custos

- O plano **Spark (grátis)** chega para começar e para testar com amigos.
- Uma partida em grupo de 4 pessoas gasta cerca de 80 MB de tráfego na Realtime Database. O plano grátis dá cerca de 10 GB por mês, ou seja à volta de 120 partidas de grupo por mês. As partidas a solo praticamente não gastam nada.
- Quando ligarmos as compras, é preciso o plano **Blaze** (pagas só o que usares, com limite de orçamento). Serve para o servidor confirmar os pagamentos. Com poucos jogadores fica perto de 0 €.

## Estrutura da pasta

| Ficheiro | Para que serve |
|---|---|
| `index.html` | O jogo, copiado de `../espaco/index.html` por `npm run sync` (não editar à mão) |
| `src/platform.js` | Contas, progresso na nuvem e salas de grupo |
| `src/firebase-config.js` | A configuração do teu projeto (passo 5) |
| `firestore.rules`, `database.rules.json` | Regras de segurança |
| `capacitor.config.json` | Configuração das apps Android/iPhone (próxima fase) |

Para testar localmente sem projeto Firebase, abre dois terminais. Num corre `npm run build && npm run emulators`. Depois abre `http://127.0.0.1:5000/?emu=1`.
