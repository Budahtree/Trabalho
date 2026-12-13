// Copia o jogo (../espaco/index.html) para a app e liga-o ao Firebase.
// O jogo continua a ter uma só fonte: edita ../espaco/index.html e corre "npm run sync".
import { readFileSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { dirname, join } from 'node:path';

const root = join(dirname(fileURLToPath(import.meta.url)), '..');
let html = readFileSync(join(root, '..', 'espaco', 'index.html'), 'utf8');

function swap(from, to) {
  if (!html.includes(from)) throw new Error('Não encontrei no jogo: ' + from.slice(0, 80));
  html = html.replace(from, to);
}

// 1. Textos que falavam do Claude.
html = html.replace(/<meta name="claude:[^>]*>\n?/g, '');
swap('Os amigos têm de ter acesso a este jogo no Claude (partilha-o com eles).',
     'Cria uma sala e envia o código de 4 letras aos teus amigos.');
swap("O modo em grupo só funciona dentro do Claude, para pessoas com acesso a este jogo.",
     'Sem ligação ao servidor. Verifica a internet e tenta outra vez.');

// 2. Botão e ecrã de conta.
swap('<button class="btn alt" id="missb">Missões e bilhetes</button>',
     '<button class="btn alt" id="missb">Missões e bilhetes</button>\n  <button class="btn alt" id="acctb" hidden>Conta</button>');
swap('<div class="ov" id="miss">', `<div class="ov" id="acct"><div class="pan">
  <h2>Conta</h2>
  <p class="sub" id="acst">A ligar…</p>
  <div id="acout">
    <button class="btn" id="acg">Continuar com Google</button>
    <button class="btn" id="aca" style="background:#fff;color:#000;box-shadow:0 4px 0 #999">Continuar com Apple</button>
    <h3>Ou com email</h3>
    <input class="field" id="acem" type="email" autocomplete="email" placeholder="Email">
    <input class="field" id="acpw" type="password" autocomplete="current-password" placeholder="Palavra-passe (mínimo 6)">
    <div class="row2"><button class="btn gold" id="acin">Entrar</button><button class="btn gold" id="acup">Criar conta</button></div>
    <button class="btn alt" id="acrs">Esqueci-me da palavra-passe</button>
  </div>
  <div id="acin2" hidden>
    <button class="btn alt" id="acout2">Terminar sessão</button>
    <button class="btn alt" id="acdel" style="color:#ffb0a0">Apagar conta e progresso</button>
  </div>
  <p id="acmsg" style="min-height:1.4em;margin-top:10px;font-size:15px;color:#ffc09a"></p>
  <button class="btn alt" id="acx">Voltar</button>
</div></div>

<div class="ov" id="miss">`);
swap("function hideAll(){for(const id of['menu',", "function hideAll(){for(const id of['acct','menu',");

// 3. Ponte: o jogo pede claude.use('db'|'user'|'room') e recebe a versão Firebase.
const bridge = `<script>
(function(){var done;var ready=new Promise(function(r){done=r});window.__peReady=done;
window.claude={use:function(k){return ready.then(function(api){return api?api.use(k):null})}};})();
</script>
<script type="module" src="/src/platform.js"></script>
`;
const i = html.indexOf('<script>');
if (i < 0) throw new Error('Não encontrei o <script> do jogo');
html = html.slice(0, i) + bridge + html.slice(i);

writeFileSync(join(root, 'index.html'), html);
console.log('index.html atualizado a partir de ../espaco/index.html');
