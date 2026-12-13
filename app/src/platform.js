// Liga o jogo ao Firebase: contas (Google, Apple, email, convidado),
// progresso na nuvem (Firestore) e salas de grupo (Realtime Database).
// O jogo fala com isto através de claude.use('db' | 'user' | 'room'),
// por isso o mesmo código corre aqui e na versão do Claude.
import { initializeApp } from 'firebase/app';
import {
  getAuth, initializeAuth, indexedDBLocalPersistence, connectAuthEmulator,
  onAuthStateChanged, signInAnonymously, signOut, deleteUser,
  GoogleAuthProvider, OAuthProvider, EmailAuthProvider,
  signInWithPopup, linkWithPopup, signInWithCredential, linkWithCredential,
  signInWithEmailAndPassword, sendPasswordResetEmail,
} from 'firebase/auth';
import {
  initializeFirestore, persistentLocalCache, memoryLocalCache, connectFirestoreEmulator,
  doc, getDoc, setDoc, deleteDoc, serverTimestamp,
} from 'firebase/firestore';
import {
  getDatabase, connectDatabaseEmulator, ref, set, remove, onValue, onDisconnect,
  serverTimestamp as rtdbNow,
} from 'firebase/database';
import { Capacitor } from '@capacitor/core';
import { firebaseConfig } from './firebase-config.js';
import { initSocial } from './social.js';

const SAVE_KEY = 'poeira-estelar-save';
const UID_KEY = 'pe-uid';
const $ = (id) => document.getElementById(id);
const native = Capacitor.isNativePlatform();
if (native) {
  // App: ecrã inteiro, sem barra de estado por cima do jogo.
  import('@capacitor/status-bar').then(({ StatusBar }) => StatusBar.hide()).catch(() => {});
}

// Emuladores locais (só para testes no computador): abre com ?emu=1
const local = ['localhost', '127.0.0.1'].includes(location.hostname);
const EMU = local && new URLSearchParams(location.search).has('emu');
const PROJECT = 'demo-poeira-estelar';
const config = EMU
  ? { apiKey: 'demo', projectId: PROJECT, authDomain: PROJECT + '.firebaseapp.com',
      databaseURL: 'http://127.0.0.1:9000?ns=' + PROJECT + '-default-rtdb' }
  : firebaseConfig;

if (!config.apiKey || !config.projectId) {
  // Sem projeto Firebase: o jogo funciona só neste aparelho.
  window.__peReady(null);
} else {
  start();
}

function start() {
  const app = initializeApp(config);
  const auth = native ? initializeAuth(app, { persistence: indexedDBLocalPersistence }) : getAuth(app);
  auth.languageCode = 'pt';
  let fs;
  try { fs = initializeFirestore(app, { localCache: EMU ? memoryLocalCache() : persistentLocalCache() }); }
  catch (e) { fs = initializeFirestore(app, { localCache: memoryLocalCache() }); }
  const rtdb = getDatabase(app);
  if (EMU) {
    connectAuthEmulator(auth, 'http://127.0.0.1:9099', { disableWarnings: true });
    connectFirestoreEmulator(fs, '127.0.0.1', 8080);
    connectDatabaseEmulator(rtdb, '127.0.0.1', 9000);
  }

  // Amigos, convites e chat (só para contas).
  const socialApi = initSocial({ auth, rtdb });

  // ---------- conta ----------
  let resolved = false;
  let busy = false;
  onAuthStateChanged(auth, (u) => {
    if (!u) {
      signInAnonymously(auth).catch(() => {
        // Sem internet na primeira abertura: joga só localmente por agora.
        if (!resolved) { resolved = true; window.__peReady(null); }
      });
      return;
    }
    const last = localStorage.getItem(UID_KEY);
    if (last && last !== u.uid) {
      // Mudou de conta: o progresso desta conta vem da nuvem.
      localStorage.removeItem(SAVE_KEY);
      localStorage.setItem(UID_KEY, u.uid);
      location.reload();
      return;
    }
    localStorage.setItem(UID_KEY, u.uid);
    if (!resolved) { resolved = true; window.__peReady(api); }
    renderAccount();
  });

  const api = {
    use(kind) {
      if (kind === 'user') return { id: async () => (auth.currentUser ? auth.currentUser.uid : null) };
      if (kind === 'db') return dbApi;
      if (kind === 'room') return roomApi;
      return null;
    },
  };

  // ---------- progresso (Firestore: saves/{uid}) ----------
  function saveRef(path) {
    const m = /^data\/users\/([^/]+)\/save$/.exec(path);
    if (!m) throw new Error('Caminho não suportado: ' + path);
    return doc(fs, 'saves', m[1]);
  }
  const dbApi = {
    doc(path) {
      const r = saveRef(path);
      return {
        async get() {
          const s = await getDoc(r);
          const d = s.exists() ? s.data() : null;
          return { exists: !!(d && d.save), data: () => (d ? d.save : undefined),
                   metadata: { fromCache: s.metadata.fromCache } };
        },
        set(obj) { return setDoc(r, { save: obj, updated: serverTimestamp() }); },
      };
    },
  };

  // ---------- salas de grupo (Realtime Database: rooms/{sala}/peers/{peer}) ----------
  const roomApi = {
    async join(name) {
      if (!/^pe-[a-z0-9]{4}$/.test(name)) throw new Error('Sala inválida');
      const uid = auth.currentUser && auth.currentUser.uid;
      if (!uid) throw new Error('Sem conta');
      const me = randomId();
      const mineRef = ref(rtdb, 'rooms/' + name + '/peers/' + me);
      let mine = {};
      let list = [{ peer: me, isMe: true, sameTab: true, presence: mine }];
      const cache = new Map();
      const cbs = [];
      let writing = null, pending = false;

      await onDisconnect(mineRef).remove();
      const write = async () => {
        if (writing) { pending = true; return writing; }
        writing = set(mineRef, { uid, pr: JSON.stringify(mine), t: rtdbNow() });
        try { await writing; } finally { writing = null; }
        if (pending) { pending = false; return write(); }
      };
      await write();

      const off = onValue(ref(rtdb, 'rooms/' + name + '/peers'), (snap) => {
        const next = [{ peer: me, isMe: true, sameTab: true, presence: mine }];
        const seen = new Set();
        snap.forEach((c) => {
          if (c.key === me) return;
          const v = c.val() || {};
          seen.add(c.key);
          let e = cache.get(c.key);
          if (!e || e.raw !== v.pr) {
            let pr = {};
            try { pr = JSON.parse(v.pr || '{}'); } catch (err) { pr = {}; }
            e = { raw: v.pr, entry: { peer: c.key, isMe: false, sameTab: false, presence: pr } };
            cache.set(c.key, e);
          }
          next.push(e.entry);
        });
        for (const k of cache.keys()) if (!seen.has(k)) cache.delete(k);
        list = next;
        for (const f of cbs) { try { f(); } catch (err) { /* ignora */ } }
      });

      return {
        presence(patch) {
          mine = Object.assign({}, mine);
          for (const k in patch) {
            if (patch[k] === null || patch[k] === undefined) delete mine[k];
            else mine[k] = JSON.parse(JSON.stringify(patch[k]));
          }
          list = [{ peer: me, isMe: true, sameTab: true, presence: mine }].concat(list.slice(1));
          return write();
        },
        peers: () => list,
        onPeers(f) { cbs.push(f); return () => { const i = cbs.indexOf(f); if (i >= 0) cbs.splice(i, 1); }; },
        leave() {
          off();
          cbs.length = 0;
          remove(mineRef).catch(() => {});
          onDisconnect(mineRef).cancel().catch(() => {});
        },
      };
    },
  };

  // ---------- ecrã de conta ----------
  const msg = (t) => { $('acmsg').textContent = t || ''; };
  function providerName(u) {
    const ids = u.providerData.map((p) => p.providerId);
    if (ids.includes('google.com')) return 'Google';
    if (ids.includes('apple.com')) return 'Apple';
    if (ids.includes('password')) return 'email';
    return '';
  }
  function renderAccount() {
    const b = $('acctb');
    if (!b) return;
    b.hidden = false;
    const u = auth.currentUser;
    if (!u) return;
    const guest = u.isAnonymous;
    b.textContent = guest ? 'Conta: entrar para guardar o progresso' : 'Conta: ' + (u.email || u.displayName || 'ligada');
    $('acst').textContent = guest
      ? 'Estás a jogar como convidado. Entra com uma conta para guardares o progresso e o recuperares noutro telemóvel.'
      : 'Ligado com ' + providerName(u) + (u.email ? ' (' + u.email + ')' : '') + '. O teu progresso fica guardado na nuvem.';
    $('acout').hidden = !guest;
    $('acin2').hidden = guest;
  }

  // Convidado -> conta: tenta manter o mesmo progresso (ligar a conta).
  // Se a conta já existir, entra nela (o progresso dela substitui o deste aparelho).
  async function upgrade(linkFn, signFn, credFromError) {
    const u = auth.currentUser;
    try {
      if (u && u.isAnonymous) {
        await linkFn(u);
        msg('Conta criada. O teu progresso fica guardado.');
        renderAccount();
        return;
      }
      await signFn();
    } catch (e) {
      if (e && (e.code === 'auth/credential-already-in-use' || e.code === 'auth/email-already-in-use')) {
        if (!confirm('Esta conta já tem progresso guardado. Entrar nela substitui o progresso deste aparelho. Continuar?')) return;
        const cred = credFromError ? credFromError(e) : null;
        if (cred) await signInWithCredential(auth, cred);
        else await signFn();
        return;
      }
      throw e;
    }
  }

  async function nativeCredential(kind) {
    const { FirebaseAuthentication } = await import('@capacitor-firebase/authentication');
    if (kind === 'google') {
      const r = await FirebaseAuthentication.signInWithGoogle({ skipNativeAuth: true });
      return GoogleAuthProvider.credential(r.credential && r.credential.idToken);
    }
    const r = await FirebaseAuthentication.signInWithApple({ skipNativeAuth: true });
    return new OAuthProvider('apple.com').credential({ idToken: r.credential.idToken, rawNonce: r.credential.nonce });
  }

  async function social(kind) {
    if (busy) return;
    busy = true;
    msg('A ligar…');
    try {
      if (native) {
        const cred = await nativeCredential(kind);
        await upgrade((u) => linkWithCredential(u, cred), () => signInWithCredential(auth, cred), () => cred);
      } else {
        const p = kind === 'google' ? new GoogleAuthProvider() : new OAuthProvider('apple.com');
        if (kind === 'apple') { p.addScope('email'); p.setCustomParameters({ locale: 'pt_PT' }); }
        const fromErr = kind === 'google' ? GoogleAuthProvider.credentialFromError : OAuthProvider.credentialFromError;
        await upgrade((u) => linkWithPopup(u, p), () => signInWithPopup(auth, p), fromErr);
      }
      if ($('acmsg').textContent === 'A ligar…') msg('');
    } catch (e) {
      msg(errText(e));
    }
    busy = false;
  }

  async function emailIn(create) {
    if (busy) return;
    const email = $('acem').value.trim();
    const pw = $('acpw').value;
    if (!/^\S+@\S+\.\S+$/.test(email)) { msg('Escreve um email válido.'); return; }
    if (pw.length < 6) { msg('A palavra-passe precisa de pelo menos 6 caracteres.'); return; }
    busy = true;
    msg('A ligar…');
    try {
      const cred = EmailAuthProvider.credential(email, pw);
      if (create) {
        await upgrade((u) => linkWithCredential(u, cred), () => signInWithCredential(auth, cred));
      } else {
        if (!confirm('Entrar numa conta que já existe substitui o progresso deste aparelho pelo da conta. Continuar?')) { msg(''); busy = false; return; }
        await signInWithEmailAndPassword(auth, email, pw);
      }
      if ($('acmsg').textContent === 'A ligar…') msg('');
    } catch (e) {
      msg(errText(e));
    }
    busy = false;
  }

  function errText(e) {
    const c = (e && e.code) || '';
    const t = {
      'auth/popup-closed-by-user': 'Janela fechada antes de terminar.',
      'auth/cancelled-popup-request': '',
      'auth/popup-blocked': 'O navegador bloqueou a janela. Permite pop-ups e tenta outra vez.',
      'auth/invalid-credential': 'Email ou palavra-passe errados.',
      'auth/wrong-password': 'Email ou palavra-passe errados.',
      'auth/user-not-found': 'Não existe conta com este email.',
      'auth/email-already-in-use': 'Já existe uma conta com este email. Usa "Entrar".',
      'auth/weak-password': 'Palavra-passe demasiado fraca.',
      'auth/network-request-failed': 'Sem internet. Tenta outra vez.',
      'auth/too-many-requests': 'Demasiadas tentativas. Espera um pouco.',
      'auth/operation-not-allowed': 'Este tipo de entrada ainda não está ativo no projeto Firebase.',
      'auth/requires-recent-login': 'Por segurança, termina sessão, volta a entrar e repete.',
    }[c];
    return t !== undefined ? t : 'Não foi possível entrar (' + (c || (e && e.message) || 'erro') + ').';
  }

  // "Continuar com Apple" só no iPhone (na web e no Android precisa de configuração extra na Apple).
  if (Capacitor.getPlatform() !== 'ios') $('aca').hidden = true;

  const open = () => { msg(''); renderAccount(); $('menu').classList.remove('show'); $('acct').classList.add('show'); };
  const close = () => { $('acct').classList.remove('show'); $('menu').classList.add('show'); };
  $('acctb').addEventListener('click', open);
  $('acx').addEventListener('click', close);
  $('acg').addEventListener('click', () => social('google'));
  $('aca').addEventListener('click', () => social('apple'));
  $('acin').addEventListener('click', () => emailIn(false));
  $('acup').addEventListener('click', () => emailIn(true));
  $('acrs').addEventListener('click', async () => {
    const email = $('acem').value.trim();
    if (!/^\S+@\S+\.\S+$/.test(email)) { msg('Escreve primeiro o teu email.'); return; }
    try { await sendPasswordResetEmail(auth, email); msg('Enviámos um email para mudares a palavra-passe.'); }
    catch (e) { msg(errText(e)); }
  });
  $('acout2').addEventListener('click', async () => {
    if (!confirm('Terminar sessão? O progresso fica guardado na tua conta e volta quando entrares outra vez.')) return;
    if (native) { try { const { FirebaseAuthentication } = await import('@capacitor-firebase/authentication'); await FirebaseAuthentication.signOut(); } catch (e) { /* ignora */ } }
    await signOut(auth);
  });
  $('acdel').addEventListener('click', async () => {
    if (!confirm('Apagar a conta e TODO o progresso para sempre? Isto não se pode desfazer.')) return;
    const u = auth.currentUser;
    try {
      await socialApi.cleanup();
      await deleteDoc(doc(fs, 'saves', u.uid));
      await deleteUser(u);
      localStorage.removeItem(SAVE_KEY);
    } catch (e) { msg(errText(e)); }
  });
}

function randomId() {
  const a = 'abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789';
  const b = new Uint8Array(16);
  crypto.getRandomValues(b);
  let s = '';
  for (const x of b) s += a[x % a.length];
  return s;
}
