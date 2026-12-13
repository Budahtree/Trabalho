// Amigos, convites, recompensas de convite e chat de texto.
// Tudo no Realtime Database (regras em database.rules.json):
//   profiles/{uid}   {n: nome, c: código, s: setores concluídos, ref?: quem convidou}
//   codes/{CÓDIGO}   uid
//   status/{uid}     {s: 'menu'|'lobby'|'play', r: sala, t}   (só os amigos leem)
//   friends/{uid}/{amigo}  true
//   req/{para}/{de}  pedido de amizade {n, t}
//   inv/{para}/{de}  convite para uma sala {n, r, t}
//   chats/{uidA_uidB}/{msg}  {f, x, t}
//   refs/{quemConvidou}/{convidado}  setores concluídos pelo convidado
//   blocks/{uid}/{bloqueado}  true
//   reports/{id}     denúncias (só se leem na consola do Firebase)
// Só para contas (Google, Apple, email). Convidados veem um aviso para criar conta.
import {
  ref, set, update, get, remove, onValue, onDisconnect, push, query, limitToLast,
  serverTimestamp,
} from 'firebase/database';

const $ = (id) => document.getElementById(id);
const CODE_AB = 'ABCDEFGHJKMNPQRSTUVWXYZ23456789';
const SITE = 'https://poeira-estelar.web.app/';
const TIERS = [['bronze', 3], ['prata', 5], ['dourado', 10], ['platina', 50], ['topo', 100]];
const TIER_NAMES = { bronze: 'Bronze', prata: 'Prata', dourado: 'Ouro', platina: 'Platina', topo: 'Topo' };
const INVITE_BONUS = 300;
const INV_KEY = 'pe-invite-code';
const READ_KEY = 'pe-chat-read';
const INV_TTL = 15 * 60 * 1000;

// Palavras que aparecem com *** no chat (português e inglês).
const BAD = ['merda', 'caralho', 'crl', 'foda', 'fodas', 'foder', 'fode', 'fodido', 'puta', 'putas', 'porra', 'cona',
  'piça', 'pica', 'pila', 'cabrão', 'cabrao', 'cabra', 'paneleiro', 'panasca', 'fdp', 'otário', 'otario', 'corno',
  'buceta', 'viado', 'arrombado', 'fuck', 'fucking', 'shit', 'bitch', 'cunt', 'dick', 'whore', 'slut', 'asshole',
  'bastard', 'nigger', 'nigga', 'faggot', 'retard'];
const BAD_RE = new RegExp('(^|[^\\p{L}])(' + BAD.join('|') + ')(?=$|[^\\p{L}])', 'giu');
export function clean(t) {
  return String(t || '')
    .replace(/(https?:\/\/|www\.)\S+/gi, '[link]')
    .replace(BAD_RE, (m, a, w) => a + '*'.repeat(w.length));
}

const esc = (s) => String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const G = () => window.__game;

export function initSocial({ auth, rtdb }) {
  const R = (p) => ref(rtdb, p);
  let me = null;            // uid com conta
  let prof = null;          // o meu perfil
  let subs = [];            // escutas ativas (para desligar ao mudar de conta)
  const friends = new Map(); // uid -> {n, s, st, last, offs}
  let reqs = {}, invs = {};
  let refsVal = {};
  let from = 'menu';
  let chatWith = null, chatOff = null;
  let skew = 0;
  let lastStatus = '';
  let lastRs = -1;
  let reads = {};
  try { reads = JSON.parse(localStorage.getItem(READ_KEY) || '{}') || {}; } catch (e) { reads = {}; }

  // Código de convite vindo do link (?c=ABC123).
  const urlCode = new URLSearchParams(location.search).get('c');
  if (urlCode && /^[A-Za-z0-9]{6}$/.test(urlCode)) localStorage.setItem(INV_KEY, urlCode.toUpperCase());

  onValue(R('.info/serverTimeOffset'), (s) => { skew = s.val() || 0; });
  const now = () => Date.now() + skew;
  const pairOf = (a, b) => (a < b ? a + '_' + b : b + '_' + a);
  const sub = (off) => subs.push(off);
  const msg = (t) => { $('smsg').textContent = t || ''; };
  const playing = () => { const s = G() && G().state; return s === 'play' || s === 'up' || s === 'pz'; };

  // ---------- ligar / desligar conforme a conta ----------
  // onIdTokenChanged também avisa quando um convidado liga uma conta (o uid mantém-se).
  let authKey = null;
  auth.onIdTokenChanged((u) => {
    const key = u ? u.uid + (u.isAnonymous ? ':a' : ':c') : '';
    if (key === authKey) return;
    authKey = key;
    stop();
    $('socb').hidden = false;
    if (!u || u.isAnonymous) { me = null; render(); return; }
    me = u.uid;
    begin().catch((e) => { console.warn('social', e); });
  });

  function stop() {
    for (const f of subs) { try { f(); } catch (e) { /* ignora */ } }
    subs = [];
    for (const f of friends.values()) for (const o of f.offs) { try { o(); } catch (e) { /* ignora */ } }
    friends.clear();
    reqs = {}; invs = {}; refsVal = {}; prof = null; lastStatus = ''; lastRs = -1;
    if (chatOff) { chatOff(); chatOff = null; }
  }

  async function begin() {
    const uid = me;
    const snap = await get(R('profiles/' + uid));
    prof = snap.val();
    if (!prof || !prof.c) {
      const code = await claimCode(uid);
      prof = { n: nickNow(), c: code, s: secNow() };
      await set(R('profiles/' + uid), prof);
    }
    if (me !== uid) return;
    sub(onValue(R('profiles/' + uid), (s) => { if (s.val()) { prof = s.val(); render(); checkBonus(); } }));
    sub(onValue(R('friends/' + uid), (s) => syncFriends(s.val() || {})));
    sub(onValue(R('req/' + uid), (s) => { reqs = s.val() || {}; render(); badge(); }));
    sub(onValue(R('inv/' + uid), (s) => {
      const v = s.val() || {};
      for (const k in v) if (!invs[k] || invs[k].t !== v[k].t) toast('🚀 ' + v[k].n + ' convida-te para jogar em grupo', () => openSoc(from));
      invs = v; render(); badge();
    }));
    sub(onValue(R('refs/' + uid), (s) => { refsVal = s.val() || {}; render(); checkTiers(); }));
    // Presença: online enquanto a app está aberta.
    sub(onValue(R('.info/connected'), async (s) => {
      if (!s.val()) return;
      await onDisconnect(R('status/' + uid)).remove();
      lastStatus = '';
      pushStatus();
    }));
    const tick = setInterval(() => { pushStatus(); pushProgress(); }, 2500);
    sub(() => clearInterval(tick));
    const pend = localStorage.getItem(INV_KEY);
    if (pend && pend !== prof.c && !prof.ref) $('sadd').value = pend;
    render();
  }

  async function claimCode(uid) {
    for (let i = 0; i < 8; i++) {
      let c = '';
      const b = new Uint8Array(6);
      crypto.getRandomValues(b);
      for (const x of b) c += CODE_AB[x % CODE_AB.length];
      try { await set(R('codes/' + c), uid); return c; } catch (e) { /* já existe: tenta outro */ }
    }
    throw new Error('Não foi possível criar o código');
  }

  const nickNow = () => ((G() && G().SAVE.nick) || 'Piloto').slice(0, 14);
  const secNow = () => Math.max(0, Math.min(10, (G() && G().SAVE.sec) | 0));

  function pushStatus() {
    if (!me) return;
    const st = G() ? G().state : 'menu';
    const s = st === 'lobby' ? 'lobby' : (st === 'play' || st === 'up' || st === 'pz' || st === 'end') ? 'play' : 'menu';
    const r = s === 'lobby' && G() ? G().roomCode() : '';
    const key = s + r;
    if (key === lastStatus) return;
    lastStatus = key;
    set(R('status/' + me), { s, r, t: serverTimestamp() }).catch(() => { lastStatus = ''; });
    if (s !== 'play') flushToasts();
    if ($('soc').classList.contains('show')) render();
  }

  function pushProgress() {
    if (!me || !prof) return;
    const n = nickNow(), sc = secNow();
    const up = {};
    if (n !== prof.n) up.n = n;
    if (sc > (prof.s | 0)) up.s = sc;
    if (Object.keys(up).length) update(R('profiles/' + me), up).catch(() => {});
    if (prof.ref && sc !== lastRs) {
      lastRs = sc;
      set(R('refs/' + prof.ref + '/' + me), sc).catch(() => {});
    }
    checkBonus();
  }

  // Convidado: bónus quando conclui 3 planetas.
  function checkBonus() {
    const g = G();
    if (!g || !prof || !prof.ref || g.SAVE.refB || secNow() < 3) return;
    g.SAVE.refB = true;
    g.addCoins(INVITE_BONUS, 'Bónus de convite: +' + INVITE_BONUS + ' créditos!');
  }

  // Quem convida: medalhas por amigos convidados que concluíram 3 planetas.
  const qualified = () => Object.values(refsVal).filter((v) => (v | 0) >= 3).length;
  function checkTiers() {
    const g = G();
    if (!g) return;
    const q = qualified();
    for (const [k, n] of TIERS) if (q >= n) g.grantFx(k);
  }

  // ---------- amigos ----------
  function syncFriends(list) {
    for (const [fid, f] of friends) {
      if (!list[fid]) { for (const o of f.offs) o(); friends.delete(fid); }
    }
    for (const fid in list) {
      if (friends.has(fid)) continue;
      const f = { n: '…', s: 0, st: null, last: null, loaded: false, offs: [] };
      friends.set(fid, f);
      f.offs.push(onValue(R('profiles/' + fid), (s) => { const v = s.val() || {}; f.n = v.n || 'Piloto'; f.s = v.s | 0; render(); }));
      // O estado só se lê quando a amizade já está gravada dos dois lados: se for recusado, tenta outra vez.
      let tries = 0, alive = true, offSt = null, retry = null;
      const watchSt = () => {
        offSt = onValue(R('status/' + fid), (s) => { f.st = s.val(); render(); }, () => {
          f.st = null;
          if (alive && tries++ < 20) retry = setTimeout(watchSt, 1500);
        });
      };
      watchSt();
      f.offs.push(() => { alive = false; clearTimeout(retry); if (offSt) offSt(); });
      f.offs.push(onValue(query(R('chats/' + pairOf(me, fid)), limitToLast(1)), (s) => {
        let m = null;
        s.forEach((c) => { m = c.val(); });
        const prev = f.last;
        f.last = m;
        if (f.loaded && m && m.f === fid && (!prev || m.t !== prev.t) && chatWith !== fid) {
          toast('💬 ' + f.n + ': ' + clean(m.x).slice(0, 60), () => openChat(fid));
        }
        f.loaded = true;
        render(); badge();
      }));
    }
    render(); badge();
  }

  const unread = (fid) => {
    const f = friends.get(fid);
    return !!(f && f.last && f.last.f === fid && (f.last.t || 0) > (reads[fid] || 0));
  };
  function markRead(fid) {
    const f = friends.get(fid);
    reads[fid] = (f && f.last && f.last.t) || now();
    try { localStorage.setItem(READ_KEY, JSON.stringify(reads)); } catch (e) { /* ignora */ }
    badge();
  }

  function liveInvites() {
    const out = [];
    for (const k in invs) if (now() - (invs[k].t || 0) < INV_TTL) out.push([k, invs[k]]);
    return out;
  }

  function badge() {
    let n = Object.keys(reqs).length + liveInvites().length;
    for (const fid of friends.keys()) if (unread(fid)) n++;
    $('socdot').hidden = n === 0;
    $('socdot').textContent = n > 9 ? '9+' : String(n);
  }

  function online(f) { return !!(f.st && f.st.s); }
  function where(f) {
    if (!online(f)) return 'offline';
    return { menu: 'online', lobby: 'numa sala de grupo', play: 'a jogar' }[f.st.s] || 'online';
  }

  async function addByCode() {
    const c = $('sadd').value.trim().toUpperCase();
    if (!/^[A-Z0-9]{6}$/.test(c)) { msg('O código tem 6 letras ou números.'); return; }
    if (prof && c === prof.c) { msg('Esse é o teu próprio código. Envia-o aos teus amigos!'); return; }
    msg('A procurar…');
    try {
      const uid = (await get(R('codes/' + c))).val();
      if (!uid) { msg('Não encontrei nenhum piloto com esse código.'); return; }
      if (friends.has(uid)) { msg('Já são amigos.'); return; }
      const other = (await get(R('profiles/' + uid))).val() || {};
      const name = other.n || 'Piloto';
      // Primeiro convite de um jogador novo: conta para as medalhas de quem convidou.
      if (!prof.ref && secNow() < 3 && other.ref !== me) {
        await update(R('profiles/' + me), { ref: uid });
        await set(R('friends/' + me + '/' + uid), true);
        await set(R('friends/' + uid + '/' + me), true);
        await set(R('refs/' + uid + '/' + me), secNow());
        localStorage.removeItem(INV_KEY);
        $('sadd').value = '';
        msg('Agora és amigo de ' + name + '! Quando concluíres 3 planetas, ganhas ' + INVITE_BONUS + ' créditos e ajudas ' + name + ' a ganhar medalhas.');
        return;
      }
      if (reqs[uid]) { await accept(uid); msg('Agora és amigo de ' + name + '!'); $('sadd').value = ''; return; }
      await set(R('req/' + uid + '/' + me), { n: nickNow(), t: serverTimestamp() });
      localStorage.removeItem(INV_KEY);
      $('sadd').value = '';
      msg('Pedido de amizade enviado a ' + name + '.');
    } catch (e) {
      msg('Não foi possível adicionar (' + ((e && e.code) || 'erro') + ').');
    }
  }

  async function accept(uid) {
    await set(R('friends/' + me + '/' + uid), true);
    await set(R('friends/' + uid + '/' + me), true);
    await remove(R('req/' + me + '/' + uid));
  }

  async function unfriend(uid) {
    await remove(R('friends/' + me + '/' + uid)).catch(() => {});
    await remove(R('friends/' + uid + '/' + me)).catch(() => {});
  }

  async function block(uid) {
    await set(R('blocks/' + me + '/' + uid), true);
    await unfriend(uid);
    await remove(R('req/' + me + '/' + uid)).catch(() => {});
    await remove(R('inv/' + me + '/' + uid)).catch(() => {});
  }

  async function report(uid) {
    const f = friends.get(uid);
    let log = '';
    try {
      const s = await get(query(R('chats/' + pairOf(me, uid)), limitToLast(30)));
      s.forEach((c) => { const m = c.val(); log += (m.f === uid ? 'ELE' : 'EU') + ': ' + m.x + '\n'; });
    } catch (e) { /* sem chat */ }
    await set(push(R('reports')), { by: me, who: uid, n: (f && f.n) || '', x: log.slice(0, 3000), t: serverTimestamp() });
  }

  async function inviteToRoom(uid) {
    const code = G() && G().roomCode();
    if (!code) return;
    await set(R('inv/' + uid + '/' + me), { n: nickNow(), r: code, t: serverTimestamp() });
  }

  async function share() {
    const c = prof && prof.c;
    if (!c) return;
    const url = SITE + '?c=' + c;
    const text = 'Joga Poeira Estelar comigo! 🚀 Abre o jogo, vai a Amigos e usa o meu código ' + c + '.';
    try {
      const { Capacitor } = await import('@capacitor/core');
      if (Capacitor.isNativePlatform()) {
        const { Share } = await import('@capacitor/share');
        await Share.share({ title: 'Poeira Estelar', text, url, dialogTitle: 'Convidar amigos' });
        return;
      }
    } catch (e) { /* sem plugin: tenta a web */ }
    if (navigator.share) {
      try { await navigator.share({ title: 'Poeira Estelar', text, url }); return; } catch (e) { if (e && e.name === 'AbortError') return; }
    }
    try { await navigator.clipboard.writeText(text + ' ' + url); msg('Convite copiado. Cola-o numa mensagem para os teus amigos.'); }
    catch (e) { msg('O teu código é ' + c + '. Envia-o aos teus amigos.'); }
  }

  // ---------- ecrã Amigos ----------
  function render() {
    if (!$('soc').classList.contains('show')) return;
    const guest = !me;
    $('sguest').hidden = !guest;
    $('smain').hidden = guest;
    if (guest) return;
    $('scode').textContent = (prof && prof.c) || '······';
    $('snick').textContent = nickNow();

    // Medalhas
    const q = qualified(), tot = Object.keys(refsVal).length;
    let h = '<h3 style="margin-top:4px">Medalhas de convite</h3><p class="sub" style="margin:0 0 6px">Convidados que já concluíram 3 planetas: <b>' + q + '</b>' + (tot > q ? ' · a caminho: ' + (tot - q) : '') + '</p><div class="stiers">';
    for (const [k, n] of TIERS) {
      const ok = q >= n;
      h += '<div class="stier' + (ok ? ' ok' : '') + '"><b>' + TIER_NAMES[k] + '</b><small>' + (ok ? '✓ ganho' : n + ' amigos') + '</small></div>';
    }
    h += '</div><p class="sub" style="font-size:14px;margin:6px 0 0">Cada medalha dá um efeito de nave que podes ligar e desligar em «Efeitos da nave». O amigo convidado ganha ' + INVITE_BONUS + ' créditos.</p>';
    $('srew').innerHTML = h;

    // Convites para jogar
    const iv = liveInvites();
    const box = $('sinv');
    box.textContent = '';
    for (const [uid, v] of iv) {
      const d = row('🚀 <b>' + esc(v.n) + '</b> convida-te para a sala <b>' + esc(String(v.r).toUpperCase()) + '</b>');
      d.append(btn('Entrar', 'gold', async () => {
        await remove(R('inv/' + me + '/' + uid)).catch(() => {});
        $('soc').classList.remove('show');
        if (!G().joinRoom(v.r)) { G().show(from, true); }
      }), btn('✕', 'alt', () => remove(R('inv/' + me + '/' + uid)).catch(() => {})));
      box.append(d);
    }

    // Pedidos
    const rb = $('sreq');
    rb.textContent = '';
    for (const uid in reqs) {
      const d = row('👋 <b>' + esc(reqs[uid].n || 'Piloto') + '</b> quer ser teu amigo');
      d.append(btn('Aceitar', 'gold', () => accept(uid).catch((e) => msg('Erro: ' + e.code))),
        btn('Recusar', 'alt', () => remove(R('req/' + me + '/' + uid)).catch(() => {})));
      rb.append(d);
    }

    // Lista de amigos (online primeiro)
    const lb = $('sflist');
    lb.textContent = '';
    const code = G() && G().roomCode();
    const arr = [...friends.entries()].sort((a, b) => (online(b[1]) - online(a[1])) || a[1].n.localeCompare(b[1].n));
    $('scount').textContent = arr.length ? '(' + arr.filter((e) => online(e[1])).length + ' online de ' + arr.length + ')' : '';
    if (!arr.length) lb.innerHTML = '<p class="sub">Ainda não tens amigos. Partilha o teu código ou escreve o código de um amigo em baixo.</p>';
    for (const [fid, f] of arr) {
      const d = document.createElement('div');
      d.className = 'sfr';
      d.innerHTML = '<i class="' + (online(f) ? 'on' : '') + '"></i><div><b>' + esc(f.n) + '</b><small>' + where(f) + ' · ◆ ' + f.s + '/10 planetas</small></div>';
      const chat = btn('Chat', 'alt', () => openChat(fid));
      if (unread(fid)) chat.innerHTML = 'Chat <span class="sdot">!</span>';
      d.append(chat);
      if (code && online(f) && f.st.s !== 'play' && !(f.st.s === 'lobby' && f.st.r === code)) {
        d.append(btn('Convidar', 'gold', async (ev) => {
          ev.target.disabled = true;
          try { await inviteToRoom(fid); ev.target.textContent = 'Enviado ✓'; } catch (e) { ev.target.textContent = 'Erro'; }
        }));
      }
      lb.append(d);
    }
  }

  function row(html) {
    const d = document.createElement('div');
    d.className = 'sfr';
    d.innerHTML = '<div>' + html + '</div>';
    return d;
  }
  function btn(t, cls, fn) {
    const b = document.createElement('button');
    b.className = 'btn sm ' + cls;
    b.textContent = t;
    b.addEventListener('click', fn);
    return b;
  }

  function openSoc(origin) {
    const st = G() && G().state;
    if (st !== 'menu' && st !== 'lobby') return;
    from = origin || (st === 'lobby' ? 'lobby' : 'menu');
    for (const id of ['menu', 'lobby', 'fxs', 'chat']) $(id).classList.remove('show');
    msg('');
    if (!me && localStorage.getItem(INV_KEY)) msg('Tens um código de convite (' + localStorage.getItem(INV_KEY) + '). Cria uma conta para o usares.');
    $('soc').classList.add('show');
    render();
  }
  function closeSoc() {
    $('soc').classList.remove('show');
    const st = G() && G().state;
    G().show(st === 'lobby' ? 'lobby' : 'menu', true);
  }

  // ---------- chat ----------
  function openChat(fid) {
    const f = friends.get(fid);
    if (!f) return;
    const st = G() && G().state;
    if (st !== 'menu' && st !== 'lobby') return;
    for (const id of ['menu', 'lobby', 'fxs', 'soc']) $(id).classList.remove('show');
    chatWith = fid;
    $('chn').textContent = f.n;
    $('chon').textContent = where(f);
    $('chmenu').hidden = true;
    $('chlog').textContent = '';
    $('chat').classList.add('show');
    if (chatOff) chatOff();
    chatOff = onValue(query(R('chats/' + pairOf(me, fid)), limitToLast(50)), (s) => {
      const log = $('chlog');
      log.textContent = '';
      s.forEach((c) => {
        const m = c.val();
        const d = document.createElement('div');
        d.className = 'cm' + (m.f === me ? ' me' : '');
        d.textContent = clean(m.x);
        log.append(d);
      });
      if (!log.children.length) log.innerHTML = '<p class="sub">Diz olá a ' + esc(f.n) + '! Sê simpático: podes denunciar ou bloquear quem não for.</p>';
      log.scrollTop = log.scrollHeight;
      markRead(fid);
    }, () => { $('chlog').innerHTML = '<p class="sub">Já não são amigos.</p>'; });
  }
  function closeChat() {
    if (chatOff) { chatOff(); chatOff = null; }
    if (chatWith) markRead(chatWith);
    chatWith = null;
    $('chat').classList.remove('show');
    openSoc(from);
  }
  let lastSend = 0;
  async function send() {
    const t = $('chtx').value.replace(/\s+/g, ' ').trim().slice(0, 200);
    if (!t || !chatWith) return;
    if (Date.now() - lastSend < 800) return;
    lastSend = Date.now();
    $('chtx').value = '';
    try { await set(push(R('chats/' + pairOf(me, chatWith))), { f: me, x: clean(t), t: serverTimestamp() }); }
    catch (e) { $('chtx').value = t; }
  }

  // ---------- avisos rápidos ----------
  let queue = [];
  function toast(t, fn) {
    if (playing()) { queue.push([t, fn]); queue = queue.slice(-3); return; }
    const el = $('stoast');
    el.textContent = t;
    el.onclick = () => { el.classList.remove('show'); if (fn) fn(); };
    el.classList.add('show');
    clearTimeout(toast.t);
    toast.t = setTimeout(() => el.classList.remove('show'), 5000);
  }
  function flushToasts() {
    const q = queue;
    queue = [];
    for (const [t, fn] of q.slice(-1)) toast(t, fn);
  }

  // ---------- ligações aos botões ----------
  $('socb').addEventListener('click', () => openSoc('menu'));
  $('linv').addEventListener('click', () => openSoc('lobby'));
  $('sx').addEventListener('click', closeSoc);
  $('sacc').addEventListener('click', () => { $('soc').classList.remove('show'); $('acctb').click(); });
  $('sshare').addEventListener('click', share);
  $('snickb').addEventListener('click', () => {
    const g = G();
    const n = prompt('O teu nome de piloto (aparece aos teus amigos):', nickNow());
    if (n === null) return;
    const v = n.replace(/\s+/g, ' ').trim().slice(0, 14);
    if (!v) return;
    g.SAVE.nick = v;
    g.persist();
    pushProgress();
    render();
  });
  $('saddb').addEventListener('click', addByCode);
  $('chx').addEventListener('click', closeChat);
  $('chsend').addEventListener('click', send);
  $('chtx').addEventListener('keydown', (e) => { if (e.key === 'Enter') send(); });
  $('chm').addEventListener('click', () => { $('chmenu').hidden = !$('chmenu').hidden; });
  $('chrem').addEventListener('click', async () => {
    const f = friends.get(chatWith);
    if (!f || !confirm('Remover ' + f.n + ' dos teus amigos?')) return;
    await unfriend(chatWith);
    closeChat();
  });
  $('chblk').addEventListener('click', async () => {
    const f = friends.get(chatWith);
    if (!f || !confirm('Bloquear ' + f.n + '? Deixa de ser teu amigo e não te pode voltar a enviar pedidos.')) return;
    await block(chatWith);
    closeChat();
  });
  $('chrep').addEventListener('click', async () => {
    const f = friends.get(chatWith);
    if (!f || !confirm('Denunciar ' + f.n + '? As últimas mensagens desta conversa são enviadas para revisão.')) return;
    const fid = chatWith;
    try { await report(fid); } catch (e) { alert('Não foi possível enviar a denúncia. Tenta outra vez.'); return; }
    if (confirm('Denúncia enviada. Obrigado! Queres também bloquear ' + f.n + '?')) { await block(fid); closeChat(); }
    else $('chmenu').hidden = true;
  });

  window.__peSocial = { open: openSoc };

  // Apagar conta: limpa os dados sociais antes de apagar o utilizador.
  return {
    async cleanup() {
      if (!me) return;
      const uid = me;
      const fids = [...friends.keys()];
      for (const fid of fids) {
        await remove(R('friends/' + fid + '/' + uid)).catch(() => {});
        await remove(R('chats/' + pairOf(uid, fid))).catch(() => {});
      }
      const code = prof && prof.c;
      const refBy = prof && prof.ref;
      stop();
      const paths = ['friends/' + uid, 'req/' + uid, 'inv/' + uid, 'refs/' + uid, 'blocks/' + uid, 'status/' + uid];
      if (refBy) paths.push('refs/' + refBy + '/' + uid);
      for (const p of paths) await remove(R(p)).catch(() => {});
      await remove(R('profiles/' + uid)).catch(() => {});
      if (code) await remove(R('codes/' + code)).catch(() => {});
    },
  };
}
