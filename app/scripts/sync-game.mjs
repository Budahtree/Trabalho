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
const fxRow = '<div class="row2"><button class="btn alt" id="missb">Missões e bilhetes</button><button class="btn alt" id="fxb">Efeitos da nave ✨</button></div>';
swap(fxRow, fxRow + '\n  <button class="btn alt" id="socb" hidden>Amigos 👥<span class="sdot" id="socdot" hidden></span></button>\n  <button class="btn alt" id="acctb" hidden>Conta</button>');
swap('<button class="btn alt" id="lsec">Setor</button>',
     '<button class="btn alt" id="lsec">Setor</button>\n  <button class="btn alt" id="linv">Convidar amigos 👥</button>');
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

<div class="ov" id="soc"><div class="pan">
  <h2>Amigos e guilda</h2>
  <div id="sguest" hidden>
    <p class="sub">Para teres amigos, chat e medalhas de convite, entra com uma conta (Google, Apple ou email). É grátis e também guarda o teu progresso.</p>
    <button class="btn gold" id="sacc">Criar conta ou entrar</button>
  </div>
  <div id="smain" hidden>
    <div class="scard">
      <p class="sub" style="margin:0">Piloto <b id="snick"></b> · <button class="btn alt sm" id="snickb">Mudar nome</button></p>
      <p class="sub" style="margin:8px 0 0">O teu código de convite</p>
      <div class="code" id="scode">······</div>
      <button class="btn gold" id="sshare">Convidar amigos</button>
    </div>
    <h3>Guilda</h3>
    <div class="scard" id="sguild"></div>
    <div class="scard" id="srew"></div>
    <div id="sinv"></div>
    <div id="sreq"></div>
    <h3>Amigos <small id="scount" style="opacity:.7;font-weight:400"></small></h3>
    <div id="sflist"></div>
    <h3>Adicionar amigo</h3>
    <div class="chatin"><input class="field" id="sadd" maxlength="6" autocapitalize="characters" autocomplete="off" placeholder="Código de 6 letras"><button class="btn" id="saddb">Adicionar</button></div>
    <p id="smsg" class="sub" style="min-height:1.2em"></p>
  </div>
  <button class="btn alt" id="sx">Voltar</button>
</div></div>

<div class="ov" id="chat"><div class="pan">
  <div class="chathd"><button class="btn alt sm" id="chx" aria-label="Voltar">‹</button><b id="chn"></b><span id="chon"></span><button class="btn alt sm" id="chm" aria-label="Opções">⋯</button></div>
  <div id="chmenu" hidden><button class="btn alt sm" id="chrep">Denunciar</button><button class="btn alt sm" id="chblk">Bloquear</button><button class="btn alt sm" id="chrem">Remover</button></div>
  <div id="chlog"></div>
  <div class="chatin"><input class="field" id="chtx" maxlength="200" autocomplete="off" placeholder="Escreve uma mensagem"><button class="btn" id="chsend">Enviar</button></div>
</div></div>
<div id="stoast" role="status"></div>

<div class="ov" id="miss">`);

// Estilos do ecrã Amigos e do chat.
swap('</style>', `[hidden]{display:none!important}
.btn.sm{display:inline-block;width:auto;min-height:40px;margin:0 0 0 6px;padding:0 12px;font-size:15px;flex:none}
.sdot{display:inline-block;min-width:20px;height:20px;line-height:20px;border-radius:10px;background:#ff4d4d;color:#fff;font-size:12px;font-weight:700;padding:0 5px;margin-left:8px;vertical-align:middle}
.sfr{display:flex;align-items:center;gap:6px;padding:10px;margin-top:8px;border-radius:14px;background:rgba(255,255,255,.06);text-align:left}
.sfr>div{flex:1;min-width:0}.sfr small{display:block;opacity:.75;font-size:13px}.sfr b{overflow-wrap:anywhere}
.sfr i{width:12px;height:12px;border-radius:6px;background:#556;flex:none}.sfr i.on{background:#5dff8a;box-shadow:0 0 8px #5dff8a}
.scard{padding:12px;border-radius:14px;background:rgba(255,255,255,.06);margin-top:8px}
.stiers{display:grid;grid-template-columns:repeat(5,minmax(0,1fr));gap:6px}
.stier{padding:8px 2px;border-radius:10px;background:rgba(0,0,0,.3);border:2px solid rgba(255,255,255,.08)}.stier b{display:block;font-size:14px}.stier small{font-size:11px;opacity:.8}
.stier.ok{border-color:var(--gold)}.stier.ok b{color:var(--gold)}
#chat .pan{display:flex;flex-direction:column;height:calc(100vh - 40px);height:calc(100dvh - 40px);margin:0 auto}
.chathd{display:flex;align-items:center;gap:8px}.chathd b{font-size:20px;flex:1;text-align:left;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}.chathd span{font-size:13px;opacity:.75}
.chathd .btn.sm{margin:0}
.cmn{display:block;font-size:12px;color:var(--gold);margin-bottom:2px}
#chmenu{display:flex;gap:6px;margin-top:8px}#chmenu .btn{margin:0;flex:1}
#chlog{flex:1;overflow-y:auto;margin:10px 0;padding:8px;border-radius:14px;background:rgba(0,0,0,.3);display:flex;flex-direction:column;gap:6px}
.cm{align-self:flex-start;max-width:80%;padding:8px 12px;border-radius:14px 14px 14px 4px;background:rgba(255,255,255,.12);text-align:left;overflow-wrap:anywhere;font-size:16px}
.cm.me{align-self:flex-end;background:#2e4a1a;border-radius:14px 14px 4px 14px}
.chatin{display:flex;gap:8px;margin-top:8px}.chatin .field{margin:0;flex:1;min-width:0}.chatin .btn{width:auto;margin:0;padding:0 16px}
#stoast{position:fixed;left:12px;right:12px;top:max(12px,env(safe-area-inset-top));z-index:50;padding:12px 14px;border-radius:14px;background:#16213e;border:2px solid var(--acc);font-size:16px;opacity:0;transform:translateY(-20px);transition:.3s;pointer-events:none;max-width:520px;margin:0 auto}
#stoast.show{opacity:1;transform:none;pointer-events:auto}
</style>`);
swap("function hideAll(){for(const id of['menu',", "function hideAll(){for(const id of['acct','soc','chat','menu',");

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
