// mobile.js : Archeus sur le téléphone. Lit le même dossier OneDrive (compte Microsoft perso),
// les mails / To Do du compte pro (Microsoft Graph), et Google Agenda (Google). Les mails perso ne sont plus affichés (demande de Nathan, 07/12/2026).
// Aucune donnée n'est stockée ailleurs que chez Microsoft et Google.
'use strict';
// Dans l'iframe invisible de renouvellement Microsoft, on ne lance pas l'appli (MSAL lit juste l'adresse).
if (window.self === window.top) {
const $ = id => document.getElementById(id);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
const eur = v => (Math.round(v * 100) / 100).toLocaleString('fr-FR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + ' €';
const iso = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
const AUJ = () => iso(new Date());
const plusJours = (s, n) => { const [y, m, d] = s.split('-').map(Number); return iso(new Date(y, m - 1, d + n)); };
const MOIS = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'];
const MOISC = ['J', 'F', 'M', 'A', 'M', 'J', 'J', 'A', 'S', 'O', 'N', 'D'];
const dl = s => { const [y, m, d] = s.split('-').map(Number); return `${d} ${MOIS[m - 1]} ${y}`; };
const LS = { get: k => { try { return localStorage.getItem(k); } catch { return null; } }, set: (k, v) => { try { localStorage.setItem(k, v); } catch {} } };
const aammjj = d => iso(d).slice(2).replace(/-/g, '');
const nomPropre = s => String(s || '').replace(/[\\/:*?"<>|#%]+/g, '_').replace(/\s+/g, ' ').trim().slice(0, 120);

const CFG = { clientId: LS.get('clientId') || '3200560b-a6f6-41a2-b772-651dd7aff0f4', base: LS.get('base') || 'Documents/Archeus' };
const SC_F = ['Files.ReadWrite'], SC_P = ['Tasks.ReadWrite', 'Mail.ReadWrite', 'Mail.Send'];
// Google : client « Archeus mobile » (application Web, origine https://houcoum.github.io) du projet archeus-516619
const GCID = '726148643276-c6mbh5ku8qbfidnpot0469856lp5d9u0.apps.googleusercontent.com';
const GSC = ['https://www.googleapis.com/auth/gmail.modify', 'https://www.googleapis.com/auth/calendar'];
const S = { vue: 'accueil', D: null, fact: null, devis: null, ch: null, todo: null, devF: 'cours',
  mail: { compte: 'pro', dossiers: [], dossier: null, liste: [], onglet: 'focused' },
  gm: { liste: null, onglet: 'principale' }, ag: { debut: null, ev: null, err: '' }, agJ: null };
let pca = null;

function toast(t, err) { const e = $('toast'); e.textContent = t; e.classList.toggle('err', !!err); e.classList.add('on'); clearTimeout(e._t); e._t = setTimeout(() => e.classList.remove('on'), err ? 5000 : 2800); }
const erreur = e => { console.error(e); if (e && /Redirection|^GOOGLE$/.test(e.message)) return; if (e && e.message === 'RECONNECTER') { toast('Connexion Microsoft à renouveler : Réglages › Reconnecter', true); return; } toast(e.message || String(e), true); };
const sheet = html => { $('sh').innerHTML = html; $('sheet').hidden = false; };
const fermer = () => { $('sheet').hidden = true; $('sh').innerHTML = ''; };
$('sheet').addEventListener('click', e => { if (e.target.id === 'sheet') fermer(); });

// ---------- Connexion Microsoft (MSAL) ----------
const compte = k => { const id = LS.get(k); return id && pca ? pca.getAccountByHomeId(id) : null; };
async function jeton(k) {
  const acc = compte(k), scopes = k === 'cF' ? SC_F : SC_P;
  if (!acc) throw new Error(k === 'cF' ? 'COMPTE_FICHIERS' : 'COMPTE_PRO');
  try { return (await pca.acquireTokenSilent({ scopes, account: acc })).accessToken; }
  catch (e) { return reconnexion(k, acc, scopes); }
}
// Le jeton Microsoft d'une appli web dure 24 h ; MSAL le renouvelle en arrière-plan grâce à la session
// Microsoft. Si ça échoue : un seul aller-retour automatique vers Microsoft (sans choix du compte), jamais en boucle.
let redirMs = null;
async function reconnexion(k, acc, scopes) {
  const der = +(sessionStorage.getItem('redirMs') || 0);
  if (redirMs || Date.now() - der < 180000) throw new Error('RECONNECTER');
  if (!sheet.hidden) throw new Error('RECONNECTER');
  sessionStorage.setItem('redirMs', Date.now());
  redirMs = pca.acquireTokenRedirect({ scopes, account: acc, loginHint: acc.username, state: k }).catch(() => { redirMs = null; });
  throw new Error('Redirection…');
}
// Microsoft limite le nombre d'appels (« throttled ») : on attend le délai qu'il indique, puis on réessaie (2 fois au plus)
async function g(k, methode, url, corps, brut, html, essai = 0) {
  const r = await fetch('https://graph.microsoft.com/v1.0' + url, { method: methode, headers: { Authorization: 'Bearer ' + await jeton(k), ...(corps !== undefined && !brut ? { 'Content-Type': 'application/json' } : {}), Prefer: `outlook.body-content-type="${html ? 'html' : 'text'}"` }, body: corps === undefined ? undefined : brut ? corps : JSON.stringify(corps) });
  if ((r.status === 429 || r.status === 503) && essai < 2) { const s = Math.min(+(r.headers.get('Retry-After') || 0) || (essai + 1) * 3, 12); await new Promise(z => setTimeout(z, s * 1000)); return g(k, methode, url, corps, brut, html, essai + 1); }
  if (r.status === 204 || r.status === 202) return null;
  const t = await r.text(); let j = null; try { j = t ? JSON.parse(t) : null; } catch { j = t; }
  if (!r.ok) throw new Error((j && j.error && j.error.message) || 'Microsoft : erreur ' + r.status);
  return j;
}
const gBlob = async (k, url) => { const r = await fetch('https://graph.microsoft.com/v1.0' + url, { headers: { Authorization: 'Bearer ' + await jeton(k) } }); if (!r.ok) throw new Error('Téléchargement impossible (' + r.status + ')'); return r.blob(); };
const connecter = k => { const acc = compte(k), scopes = k === 'cF' ? SC_F : SC_P; sessionStorage.setItem('redirMs', Date.now());
  return acc ? pca.acquireTokenRedirect({ scopes, account: acc, loginHint: acc.username, state: k }) : pca.loginRedirect({ scopes, prompt: 'select_account', state: k }); };

// ---------- Connexion Google (Gmail perso + Agenda) ----------
// Jeton valable 1 h ; ensuite un appui sur « Actualiser » suffit (Google ne redemande pas le mot de passe).
const GG = { tok: null, exp: 0 };
try { const t = JSON.parse(LS.get('gTok') || 'null'); if (t && t.exp > Date.now()) { GG.tok = t.t; GG.exp = t.exp; } } catch {}
const gOk = () => !!GG.tok && GG.exp > Date.now() + 30e3;
const gLie = () => LS.get('gLie') === '1';
function connecterG() {
  return new Promise((res, rej) => {
    if (!window.google || !google.accounts || !google.accounts.oauth2) { rej(new Error('Google ne répond pas, réessayez dans un instant')); return; }
    const c = google.accounts.oauth2.initTokenClient({ client_id: GCID, scope: GSC.join(' '),
      callback: r => {
        if (r.error) return rej(new Error('Connexion Google refusée'));
        if (!google.accounts.oauth2.hasGrantedAllScopes(r, ...GSC)) return rej(new Error('Cochez toutes les cases (Gmail et Agenda) puis réessayez'));
        GG.tok = r.access_token; GG.exp = Date.now() + (+r.expires_in - 60) * 1000; LS.set('gTok', JSON.stringify({ t: GG.tok, exp: GG.exp })); LS.set('gLie', '1'); res();
      },
      error_callback: e => rej(new Error(e && e.type === 'popup_closed' ? 'Connexion annulée' : 'Connexion Google impossible')) });
    c.requestAccessToken({ prompt: gLie() ? '' : 'consent', hint: LS.get('gEmail') || undefined });
  });
}
async function gg(url, methode = 'GET', corps) {
  if (!gOk()) throw new Error('GOOGLE');
  const r = await fetch(url.startsWith('http') ? url : 'https://www.googleapis.com' + url, { method: methode, headers: { Authorization: 'Bearer ' + GG.tok, ...(corps ? { 'Content-Type': 'application/json' } : {}) }, body: corps ? JSON.stringify(corps) : undefined });
  if (r.status === 401) { GG.tok = null; LS.set('gTok', ''); throw new Error('GOOGLE'); }
  if (r.status === 204) return null;
  const j = await r.json().catch(() => null);
  if (!r.ok) throw new Error((j && j.error && j.error.message) || 'Google : erreur ' + r.status);
  return j;
}
const blocG = txt => `<div class="empty">${txt}<br><br><button class="btn g" data-gcon="1">${gLie() ? 'Actualiser la connexion Google' : 'Connecter mon compte Google'}</button></div>`;

// ---------- OneDrive ----------
const chem = rel => '/me/drive/root:/' + [...CFG.base.split('/'), ...rel.split('/')].filter(Boolean).map(encodeURIComponent).join('/');
const enfants = async rel => (await g('cF', 'GET', `${chem(rel)}:/children?$top=500&$select=id,name,folder,file,webUrl,lastModifiedDateTime,size`)).value;
const enfantsId = async id => (await g('cF', 'GET', `/me/drive/items/${id}/children?$top=500&$select=id,name,folder,file,webUrl,lastModifiedDateTime,size`)).value;
async function lireJson(rel) { const r = await fetch('https://graph.microsoft.com/v1.0' + chem(rel) + ':/content', { headers: { Authorization: 'Bearer ' + await jeton('cF') } }); if (r.status === 404) return null; if (!r.ok) throw new Error('Lecture impossible : ' + rel); return r.json(); }
const ecrireJson = async (rel, obj) => g('cF', 'PUT', chem(rel) + ':/content', JSON.stringify(obj, null, 0), true);
// Envoi d'un fichier dans un dossier OneDrive (gros fichiers par morceaux) ; un nom déjà pris est renommé, jamais écrasé
async function televerser(parentId, nom, blob) {
  const n = encodeURIComponent(nomPropre(nom));
  if (blob.size < 4e6) return g('cF', 'PUT', `/me/drive/items/${parentId}:/${n}:/content?@microsoft.graph.conflictBehavior=rename`, blob, true);
  const s = await g('cF', 'POST', `/me/drive/items/${parentId}:/${n}:/createUploadSession`, { item: { '@microsoft.graph.conflictBehavior': 'rename' } });
  const T = 10 * 327680; let r;
  for (let o = 0; o < blob.size; o += T) { const p = blob.slice(o, Math.min(o + T, blob.size));
    r = await fetch(s.uploadUrl, { method: 'PUT', headers: { 'Content-Range': `bytes ${o}-${o + p.size - 1}/${blob.size}` }, body: p });
    if (!r.ok) throw new Error('Envoi interrompu (' + r.status + ')'); }
  return r.json();
}
// Photos (une par page) -> un PDF, pour un devis signé pris en photo
async function imagesEnPdf(files) {
  const enc = new TextEncoder(), parts = [], offs = []; let len = 0;
  const add = x => { const b = typeof x === 'string' ? enc.encode(x) : x; parts.push(b); len += b.length; };
  const obj = (n, s, stream) => { offs[n] = len; add(`${n} 0 obj\n${s}`); if (stream) { add(stream); add('\nendstream'); } add('\nendobj\n'); };
  const pages = [];
  for (const f of files) { const img = await createImageBitmap(f), k = Math.min(1, 2000 / Math.max(img.width, img.height)), w = Math.round(img.width * k), h = Math.round(img.height * k);
    const c = document.createElement('canvas'); c.width = w; c.height = h; c.getContext('2d').drawImage(img, 0, 0, w, h);
    pages.push({ w, h, jpg: new Uint8Array(await (await new Promise(r => c.toBlob(r, 'image/jpeg', 0.82))).arrayBuffer()) }); }
  const N = pages.length, nb = 3 + N * 3;
  add('%PDF-1.4\n');
  obj(1, '<< /Type /Catalog /Pages 2 0 R >>');
  obj(2, `<< /Type /Pages /Kids [${pages.map((_, i) => `${3 + i * 3} 0 R`).join(' ')}] /Count ${N} >>`);
  pages.forEach((p, i) => { const o = 3 + i * 3, pw = 595, ph = Math.round(p.h * 595 / p.w), cs = `q ${pw} 0 0 ${ph} 0 0 cm /Im0 Do Q`;
    obj(o, `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${pw} ${ph}] /Resources << /XObject << /Im0 ${o + 1} 0 R >> >> /Contents ${o + 2} 0 R >>`);
    obj(o + 1, `<< /Type /XObject /Subtype /Image /Width ${p.w} /Height ${p.h} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${p.jpg.length} >>\nstream\n`, p.jpg);
    obj(o + 2, `<< /Length ${cs.length} >>\nstream\n`, enc.encode(cs)); });
  const x = len; let xr = `xref\n0 ${nb}\n0000000000 65535 f \n`; for (let n = 1; n < nb; n++) xr += String(offs[n]).padStart(10, '0') + ' 00000 n \n';
  add(`${xr}trailer\n<< /Size ${nb} /Root 1 0 R >>\nstartxref\n${x}\n%%EOF`);
  return new Blob(parts, { type: 'application/pdf' });
}

// ---------- Actions faites sur le téléphone, reprises par le PC ----------
// Le PC garde Archeus-donnees.json ouvert : le téléphone n'y écrit pas, il note ses actions dans Archeus-mobile.json,
// que l'appli du PC fusionne toute seule (au démarrage et chaque minute).
const JR = 'Administratif/GESTION/Archeus-mobile.json';
function appliquer(D, a) {
  D.etatsDevis = D.etatsDevis || {}; const et = r => (D.etatsDevis[r] = D.etatsDevis[r] || {});
  if (a.t === 'devisEnvoye') { const e = et(a.ref); e.envoyeLe = a.le; e.envoyeA = a.a || null; delete e.statut; }
  else if (a.t === 'sansSuite') { const e = et(a.ref); e.statut = 'sanssuite'; e.sansSuiteLe = a.le.slice(0, 10); }
  else if (a.t === 'reactiver') { const e = et(a.ref); delete e.statut; delete e.sansSuiteLe; }
  else if (a.t === 'paiement') { D.paiements = D.paiements || {}; D.paiements[a.ref] = a.le.slice(0, 10); }
  else if (a.t === 'cpsDca1') { D.cps = D.cps || {}; D.cps.dca1 = a.le.slice(0, 10); }
  else if (a.t === 'factureEnvoyee') { D.envois = D.envois || {}; if (!D.envois[a.ref]) D.envois[a.ref] = a.le.slice(0, 10); }
  else if (a.t === 'mailRange') { const T = D.triMails = D.triMails || { faits: {}, contacts: {}, journal: [] }; T.faits[a.mid] = { ch: a.ch, le: a.le, fichiers: [], objet: a.objet || '', de: a.de || '', recu: a.recu || '', mobile: true }; }
}
async function noter(a) {
  a.id = Date.now().toString(36) + Math.random().toString(36).slice(2, 6); a.le = a.le || new Date().toISOString();
  const J = await lireJson(JR) || { actions: [] }; J.actions.push(a); await ecrireJson(JR, J); appliquer(S.D, a);
}

// ---------- Signature mail (même fichier que le PC : GESTION\Signature mail\*.html) ----------
let SIG = null;
async function signature() {
  if (SIG) return SIG; SIG = { html: '', images: [] };
  try { const fs = await enfants('Administratif/GESTION/Signature mail'); const f = fs.find(x => /\.html?$/i.test(x.name)); if (!f) return SIG;
    let h = await (await gBlob('cF', `/me/drive/items/${f.id}/content`)).text(); const m = h.match(/<body[^>]*>([\s\S]*)<\/body>/i); if (m) h = m[1];
    let i = 0; const imgs = [];
    h = h.replace(/src="data:(image\/[a-z]+);base64,([A-Za-z0-9+/=]+)"/g, (_, type, b64) => { const cid = 'archeus-sig-' + (++i); imgs.push({ '@odata.type': '#microsoft.graph.fileAttachment', name: cid + '.png', contentType: type, contentBytes: b64, isInline: true, contentId: cid }); return `src="cid:${cid}"`; });
    SIG = { html: h, images: imgs };
  } catch (e) { SIG = null; }
  return SIG || { html: '', images: [] };
}
async function corpsMail(texte) { const s = await signature(); return { body: { contentType: 'HTML', content: `<div style="font-family:Arial,Helvetica,sans-serif;font-size:14px;line-height:1.5;color:#1F1C19">${esc(texte).replace(/\n/g, '<br>')}</div><br>${s.html}` }, inline: s.images }; }
const b64De = async blob => { const b = new Uint8Array(await blob.arrayBuffer()); let s = ''; for (let i = 0; i < b.length; i += 0x8000) s += String.fromCharCode.apply(null, b.subarray(i, i + 0x8000)); return btoa(s); };
const dest = s => s.split(/[;,]\s*/).filter(Boolean).map(a => ({ emailAddress: { address: a.trim() } }));

const RX = /^(ARC-(\d{4})-([DF])(\d{3}))\s*-\s*(.*?)(?:\s*-\s*([^-]+?))?(\s*\(SIGNE\))?\.pdf$/i;
const parse = n => { const m = n.match(RX); return m ? { ref: m[1].toUpperCase(), kind: m[3].toUpperCase(), objet: (m[5] || '').replace(/^(Devis|Facture)\s+/i, ''), client: (m[6] || '').trim() } : null; };

async function charger() {
  if (!compte('cF')) return rendre();
  try {
    $('hsub').textContent = 'Chargement…';
    const [D, J] = await Promise.all([lireJson('Administratif/GESTION/Archeus-donnees.json'), lireJson(JR).catch(() => null)]);
    S.D = D || { clients: {}, devis: {}, factures: {}, paiements: {} };
    if (J && J.actions) J.actions.forEach(a => appliquer(S.D, a)); // actions du téléphone pas encore reprises par le PC
    const facDir = (await enfants('Administratif/FACTURE')).filter(x => x.folder);
    S.fact = { dossiers: {}, liste: [] };
    for (const p of ['01', '02', '03']) {
      const d = facDir.find(x => x.name.startsWith(p)); if (!d) continue; S.fact.dossiers[p] = d;
      (await enfantsId(d.id)).filter(x => x.file && x.name !== 'desktop.ini').forEach(f => {
        const pr = parse(f.name), dd = pr && S.D.factures[pr.ref], cl = dd && S.D.clients[dd.client];
        S.fact.liste.push({ id: f.id, nom: f.name, url: f.webUrl, col: p, ref: pr ? pr.ref : f.name, total: dd ? dd.total : null, client: cl ? cl.nom : (pr ? pr.client : ''), clientId: dd ? dd.client : null, date: dd ? dd.date : f.lastModifiedDateTime.slice(0, 10), objet: dd ? `${dd.libelle || ''} ${dd.devis && S.D.devis[dd.devis] ? S.D.devis[dd.devis].court : (dd.objet || '')}`.trim() : (pr ? pr.objet : f.name) });
      });
    }
    S.fact.liste.sort((a, b) => a.ref.localeCompare(b.ref));
    const dv = await enfants('Administratif/DEVIS'); const sig = dv.find(x => x.folder && /^Devis sign/i.test(x.name)); S.sigDir = sig || null;
    const signes = sig ? await enfantsId(sig.id) : [];
    const map = new Map();
    dv.filter(x => x.file).forEach(f => { const p = parse(f.name); if (p && p.kind === 'D') map.set(p.ref, { ref: p.ref, id: f.id, nom: f.name, url: f.webUrl, p }); });
    signes.forEach(f => { const p = parse(f.name); if (p && p.kind === 'D') { const x = map.get(p.ref) || { ref: p.ref, p }; x.signe = f.webUrl; map.set(p.ref, x); } });
    S.devis = [...map.values()].map(x => { const d = S.D.devis[x.ref], cl = d && S.D.clients[d.client], et = (S.D.etatsDevis || {})[x.ref] || {};
      const tot = d ? d.lignes.reduce((s, l) => s + (+l.m || 0), 0) : null;
      const fa = Object.values(S.D.factures).filter(f => f.devis === x.ref).reduce((s, f) => s + (f.total || 0), 0);
      const statut = x.signe ? 'signe' : et.statut === 'sanssuite' ? 'sanssuite' : et.envoyeLe ? 'envoye' : x.id ? 'aenvoyer' : 'sanspdf';
      return { ...x, dv: d, et, statut, indice: (d && d.indice) || 'A', clientId: d ? d.client : null, objet: d ? (d.sousTitre ? `${d.sousTitre} · ${d.court}` : d.court) : x.p.objet, client: cl ? cl.nom : x.p.client, total: tot, fact: fa }; }).sort((a, b) => b.ref.localeCompare(a.ref));
    const chDir = await enfants('Chantiers'); S.chRacine = null;
    S.ch = chDir.filter(x => x.folder && !/^XXX/i.test(x.name)).sort((a, b) => b.lastModifiedDateTime.localeCompare(a.lastModifiedDateTime));
    $('hsub').textContent = 'Espace entreprise';
    rendre();
    if (compte('cP')) chargerTodo();
    if (gOk()) chargerAgJ();
  } catch (e) { $('hsub').textContent = 'Hors ligne ?'; erreur(e); rendre(); }
}

// ---------- Écrans ----------
function montrer(v) { S.vue = v; document.querySelectorAll('#tb button').forEach(b => b.classList.toggle('on', b.dataset.v === v)); scrollTo(0, 0); rendre();
  if (v === 'mails') ouvrirMails(); if (v === 'agenda') chargerAgenda(); }
function rendre() {
  const m = $('main');
  if (!CFG.clientId) { m.innerHTML = ecranReglages(true); return; }
  if (!compte('cF') && S.vue !== 'reglages') { m.innerHTML = `<div class="welcome"><h1>Bonjour <em>Nathan</em></h1><p>Connectez le compte Microsoft qui contient votre OneDrive (là où se trouve le dossier Archeus).</p><button class="btn g" data-con="cF">Connecter mon OneDrive</button></div>`; return; }
  const c1 = S.fact ? S.fact.liste.filter(f => f.col === '01') : [], c2 = S.fact ? S.fact.liste.filter(f => f.col === '02') : [];
  $('bF').textContent = (c1.length + c2.length) || '';
  m.innerHTML = ({ accueil: ecranAccueil, agenda: () => '<div id="agz"></div>', factures: ecranFactures, devis: ecranDevis, chantiers: ecranChantiers, mails: () => '<div id="mz"><p class="sub">Chargement…</p></div>', reglages: () => ecranReglages(false), atelier: ecranAtelier }[S.vue] || ecranAccueil)();
  if (S.vue === 'agenda') rendreAgenda();
  if (S.vue === 'accueil') branchAccueil();
}
// ---------- Atelier d'ébénisterie (Gaylord) : tableaux Google Sheets, à part du reste ----------
const ATELIER = [['Stock panneaux', 'SXM', '1TyeEToxLsRx0cCDck6yOZmfNnLfHugoaRC0aQtVnrXk/edit?gid=387399661#gid=387399661'],
  ['Stock massif', 'Bois massif', '1ous76zwqxo21JqawtyTu-8WEeqvMemE-nT-qttsi3OA/edit?gid=828929456#gid=828929456'],
  ['Quincaillerie', '2026', '1eO219DjQIYf5hH-khKL4yWs6z6guKN9qfMW2JUPDlBA/edit?gid=458549079#gid=458549079'],
  ['Fret', 'SXM › SBH', '17pUwagD4cuLtXUSPcJo_aTRqgTaQp7vvx5aebszafm8/edit?gid=5984186#gid=5984186'],
  ['Verres et miroirs', 'Commandes', '10K7nLWXMGNau5fmmjeXFFcHiVZxdqwJLTc084MbIsk4/edit?gid=1116296543#gid=1116296543'],
  ['Échantillonnage', 'Échantillons', '1CgpeV1pYt2bAnbtyplQzVaUrvAq1yek-cmRXQLFRuyo/edit?gid=1713642935#gid=1713642935'],
  ['Suivi général', 'Tableau de suivi', '1CVFOu_jmqqzj72wRIXGLko1TQRVnOMFp/edit?gid=119875582#gid=119875582'],
  ['Drive de l\'atelier', 'Dossier Google Drive', 'https://drive.google.com/drive/u/1/folders/1hXIJWLFPnR3z_9_yS2RKoqaIy7a_aFL_']];
const ecranAtelier = () => `<h1>Atelier d'ébénisterie</h1><p class="sub">Les tableaux de Gaylord, à part du reste d'Archeus.</p>
  <div class="list">${ATELIER.map(([t, s, id]) => `<a class="it" href="${/^https:/.test(id) ? id : 'https://docs.google.com/spreadsheets/d/' + id}" target="_blank" rel="noopener"><div><b>${esc(t)}</b><small>${esc(s)}</small></div><div class="r">↗</div></a>`).join('')}</div>`;
// Le délai de paiement court à partir de l'envoi de la facture (pas de sa création)
const ech = f => { const cl = S.D.clients[f.clientId], env = (S.D.envois || {})[f.ref]; return plusJours(env || f.date, cl ? +cl.delai || 0 : 0); };
function ecranAccueil() {
  if (!S.fact) return '<p class="sub">Chargement…</p>';
  const L = S.fact.liste, c1 = L.filter(f => f.col === '01'), c2 = L.filter(f => f.col === '02');
  const aEnv = S.devis.filter(d => d.statut === 'aenvoyer'), env = S.devis.filter(d => d.statut === 'envoye'), att = [...aEnv, ...env], sum = a => a.reduce((s, x) => s + (x.total || 0), 0);
  const ret = c2.filter(f => f.clientId && ech(f) < AUJ());
  const t = [...c1.map(f => ['r', `Envoyer ${f.ref}`, `${f.client}${f.total ? ' · ' + eur(f.total) : ''}`, 'factures']),
    ...c2.map(f => { const r = f.clientId && ech(f) < AUJ(); return [r ? 'r' : 'o', r ? `Relancer ${f.ref}` : `Paiement attendu : ${f.ref}`, `${f.client}${f.total ? ' · ' + eur(f.total) : ''}${f.clientId ? ' · échéance ' + dl(ech(f)) : ''}`, 'factures']; }),
    ...aEnv.map(d => ['y', `Envoyer le devis ${d.ref}`, `${d.client} · ${d.objet}`, 'devis']),
    ...env.map(d => ['y', `Faire signer ${d.ref}`, `${d.client} · ${d.objet}`, 'devis'])];
  const cps = etatCPS(); if (!cps.faite) t.unshift([cps.j <= 0 ? 'r' : cps.j <= 14 ? 'o' : 'y', cps.j <= 0 ? 'Déclarer le CA à la CPS (1re fois)' : `1re déclaration CPS dans ${cps.j} jour${cps.j > 1 ? 's' : ''}`, `${cps.j <= 0 ? 'Possible depuis' : 'À partir du'} 1er mars 2027 · ${eur(cps.enc)} à déclarer · ${eur(cps.res)} de côté`, 'accueil']);
  return `<h1>Bonjour <em>Nathan</em></h1><div class="sub">${new Date().toLocaleDateString('fr-FR', { weekday: 'long', day: 'numeric', month: 'long' })}</div>
  <div class="kpis">
    <button class="k" data-v="devis"><div class="l"><span class="dot y"></span>Devis à signer</div><div class="v">${att.length}</div><div class="d">${att.length ? eur(sum(att)) + (aEnv.length ? ` · ${aEnv.length} à envoyer` : '') : 'Tout est signé'}</div></button>
    <button class="k" data-v="factures"><div class="l"><span class="dot ${c1.length ? 'r' : 'g'}"></span>À envoyer</div><div class="v">${c1.length}</div><div class="d">${eur(sum(c1))}</div></button>
    <button class="k" data-v="factures"><div class="l"><span class="dot ${c2.length ? 'o' : 'g'}"></span>À encaisser</div><div class="v">${c2.length}</div><div class="d">${eur(sum(c2))}${ret.length ? ` · ${ret.length} en retard` : ''}</div></button>
    <button class="k" data-v="agenda"><div class="l"><span class="dot g"></span>Agenda</div><div class="v" id="kAg">${S.agJ ? S.agJ.filter(e => debutEv(e).toDateString() === new Date().toDateString()).length : '·'}</div><div class="d">rendez-vous aujourd'hui</div></button>
  </div>
  ${blocCPS()}
  ${blocCA()}
  <h2>Prochains rendez-vous</h2><div id="agj">${zoneAgJ()}</div>
  <h2>À faire</h2><div class="list">${t.length ? t.map(([c, a, b, v]) => `<button class="it" data-v="${v}"><span class="dot ${c}"></span><div><b>${esc(a)}</b><small>${esc(b)}</small></div></button>`).join('') : '<div class="it"><span class="dot g"></span><b>Tout est à jour</b></div>'}</div>
  <h2>Microsoft To Do</h2><div id="tz">${zoneTodo()}</div>`;
}
// Cotisations CPS : 1re déclaration de CA possible 90 jours après le début d'activité (01/12/2026), soit à partir du 01/03/2027 (comme sur le PC)
const DCA1 = '2027-03-01', MSA_URL = 'https://monespaceprive.msa.fr/lfp/group/espace-particuliers/mon-espace-prive';
function etatCPS() {
  const enc = S.fact.liste.filter(f => f.col === '03' && f.total && ((S.D.paiements || {})[f.ref] || f.date || '') >= '2026-12-01').reduce((s, f) => s + f.total, 0), RT = reserveTaux();
  return { enc, res: Math.round(enc * RT) / 100, RT, j: Math.round((new Date(DCA1 + 'T12:00') - new Date(AUJ() + 'T12:00')) / 864e5), faite: (S.D.cps || {}).dca1 || null };
}
function blocCPS() {
  const c = etatCPS(), coul = c.faite ? '#9bb98a' : c.j <= 0 ? '#c4452f' : c.j <= 14 ? '#d98a3a' : '#C8A97A';
  return `<div class="cpsm" style="border:2px solid ${coul};border-radius:16px;padding:14px 16px;margin:14px 0;background:#fffaf0">
    <div style="display:flex;justify-content:space-between;align-items:baseline"><b>Cotisations CPS</b><small style="color:${coul}">${c.faite ? '1re déclaration faite' : 'Rappel'}</small></div>
    <div style="font:400 30px/1.2 Cormorant,serif;color:#c4452f;margin-top:6px">${eur(c.res)}</div><small class="sub" style="display:block">à garder de côté (${String(c.RT).replace('.', ',')} % des ${eur(c.enc)} encaissés depuis le 1er décembre)</small>
    <p style="margin:10px 0 0;font-size:14px">${c.faite ? `Déclaration faite le ${dl(c.faite)} : attendez le 1er appel de cotisations.` : c.j > 0 ? `1re déclaration de CA : à partir du <b>1er mars 2027</b>, dans <b>${c.j} jours</b>. Elle couvre tout l'encaissé depuis le 1er décembre.` : `<b>C'est le moment</b> de faire la 1re déclaration de CA (tout l'encaissé depuis le 1er décembre).`}</p>
    <div class="acts" style="margin-top:10px"><a class="btn g w" href="${MSA_URL}" target="_blank" rel="noopener">Espace MSA / CPS</a>${c.faite ? '' : '<button class="btn" data-cpsok="1">C\'est fait</button>'}</div></div>`;
}
// Chiffre d'affaires sur 12 mois glissants + prévisionnel (reste à facturer des devis signés, étalé sur N mois)
function blocCA() {
  const now = new Date(), an = now.getFullYear(), fs = S.fact.liste, m0 = new Date(an, now.getMonth() - 5, 1);
  const mois = Array.from({ length: 12 }, (_, i) => { const d = new Date(m0.getFullYear(), m0.getMonth() + i, 1); return { cle: iso(d).slice(0, 7), lib: MOISC[d.getMonth()], f: 0, e: 0, p: 0, cur: i === 5 }; });
  fs.filter(f => f.total && f.date).forEach(f => { const x = mois.find(m => m.cle === f.date.slice(0, 7)); if (x) { x.f += f.total; if (f.col === '03') x.e += f.total; } });
  const N = Math.min(6, Math.max(1, +LS.get('prevMois') || +S.D.prevMois || 3));
  const sg = S.devis.filter(d => d.statut === 'signe' && d.total && d.total - d.fact > 0.5), totP = sg.reduce((s, d) => s + d.total - d.fact, 0);
  sg.forEach(d => { for (let k = 0; k < N; k++) mois[5 + k].p += (d.total - d.fact) / N; });
  const totF = fs.filter(f => f.total && f.date.startsWith(String(an))).reduce((s, f) => s + f.total, 0), totE = fs.filter(f => f.total && f.col === '03' && f.date.startsWith(String(an))).reduce((s, f) => s + f.total, 0);
  const max = Math.max(1000, ...mois.map(m => m.f + m.p)), RT = reserveTaux(), R = RT / 100, totRes = (totF + totP) * R;
  return `<div class="ca"><div class="cat">Chiffre d'affaires ${an}</div><div class="big">${eur(totF)}</div><div class="d">dont ${eur(totE)} encaissés${totP ? `<br><b class="prevtxt">+ ${eur(totP)} à facturer</b> sur ${sg.length} devis signé${sg.length > 1 ? 's' : ''}, étalé sur <select id="prevN">${[1, 2, 3, 4, 5, 6].map(n => `<option value="${n}"${n === N ? ' selected' : ''}>${n} mois</option>`).join('')}</select>` : ''}
    <br><b class="restxt">− ${eur(totRes)} à mettre de côté</b> (impôts et charges, ${String(RT).replace('.', ',')} %), soit ${eur(totF + totP - totRes)} net estimé</div>
    <div class="bars">${mois.map(m => { const tot = m.f + m.p, res = tot * R; let r = res; const pp = Math.max(0, m.p - r); r = Math.max(0, r - m.p); const fe = Math.max(0, m.f - m.e - r); r = Math.max(0, r - (m.f - m.e)); const ee = Math.max(0, m.e - r), h = v => v / max * 100;
      return `<div class="${m.cur ? 'cur' : ''}"><i class="r" style="height:${h(res)}%"></i><i class="p" style="height:${h(pp)}%"></i><i class="f" style="height:${h(fe)}%"></i><i class="e" style="height:${h(ee)}%"></i><span>${m.lib}</span></div>`; }).join('')}</div>
    <div class="leg"><span><i class="e"></i>Encaissé</span><span><i class="f"></i>Facturé</span>${totP ? '<span><i class="p"></i>Prévu</span>' : ''}<span><i class="r"></i>À garder</span></div><div class="d" style="margin-top:6px">Le taux se règle sur le PC (Tableau de bord › régler).</div></div>`;
}
// Même réglage que le PC (S.D.reserve) : barème CPS Saint-Barth BNC + formation pro 0,2 % + versement libératoire 2,2 %
const reserveTaux = () => { const c = Object.assign({ periode: 'p1', cfp: true, vl: true, marge: 0 }, S.D.reserve || {}); return Math.round(({ p1: 4.3, p2: 12.8, p3: 17.1 }[c.periode] + (c.cfp ? 0.2 : 0) + (c.vl ? 2.2 : 0) + (+c.marge || 0)) * 100) / 100; };
function branchAccueil() { const s = $('prevN'); if (s) s.onchange = () => { LS.set('prevMois', s.value); rendre(); }; }

function zoneTodo() {
  if (!compte('cP')) return `<div class="empty">Connectez votre compte pro pour voir vos tâches et vos mails.<br><br><button class="btn g" data-con="cP">Connecter le compte pro</button></div>`;
  if (!S.todo) return '<p class="sub">Chargement…</p>';
  if (S.todo.erreur) return /RECONNECTER|COMPTE_PRO|Redirection/.test(S.todo.erreur) ? `<div class="list"><div class="it"><span class="dot"></span><b>${S.todo.erreur.startsWith('Redirection') ? 'Reconnexion à Microsoft…' : 'Connexion au compte pro à renouveler'}</b></div></div><button class="btn g" data-con="cP" style="margin-top:8px;width:100%">Reconnecter le compte pro</button>` : `<p class="sub">${esc(S.todo.erreur)}</p>`;
  const T = S.todo, f = T.f || '', nb = id => T.taches.filter(x => x.lid === id && !x._f).length;
  const vieux = T.vieux && T.le ? `<p class="sub" style="margin:0 0 6px">Liste de ${new Date(T.le).toLocaleTimeString('fr-FR', { hour: '2-digit', minute: '2-digit' })} · mise à jour dans un instant</p>` : '';
  const ligne = (x, i) => { const d = x.dueDateTime && x.dueDateTime.dateTime.slice(0, 10); return `<div class="it ${x._f ? 'done' : ''}"><button class="ck" data-t="${i}" aria-label="Cocher"></button><div><b>${esc(x.title)}</b>${d ? `<small>${d < AUJ() ? 'en retard, ' : ''}${dl(d)}</small>` : ''}</div></div>`; };
  const chips = T.listes.length > 1 ? `<div class="chips"><button class="${f ? '' : 'on'}" data-tl="">Toutes (${T.taches.filter(x => !x._f).length})</button>${T.listes.map(l => `<button class="${f === l.id ? 'on' : ''}" data-tl="${l.id}">${esc(l.displayName)} (${nb(l.id)})</button>`).join('')}</div>` : '';
  const groupes = T.listes.filter(l => !f || l.id === f).map(l => { const it = T.taches.map((x, i) => [x, i]).filter(([x]) => x.lid === l.id);
    return it.length || f ? `<div class="sec"><h3>${esc(l.displayName)}</h3><span>${nb(l.id)}</span></div><div class="list">${it.length ? it.map(([x, i]) => ligne(x, i)).join('') : '<div class="it"><span class="dot g"></span><b>Aucune tâche en cours</b></div>'}</div>` : ''; }).join('');
  return `${vieux}${chips}${groupes || '<div class="list"><div class="it"><span class="dot g"></span><b>Aucune tâche en cours</b></div></div>'}
  ${T.listes.length ? `<form id="addT" class="addt"><select id="ntl">${T.listes.map(l => `<option value="${l.id}" ${l.id === (f || T.listes[0].id) ? 'selected' : ''}>${esc(l.displayName)}</option>`).join('')}</select><div class="row"><input id="nt" placeholder="Nouvelle tâche…"><button class="btn g">+</button></div></form>` : ''}`;
}
// Listes To Do affichées : celles qui commencent par « Archeus » ou « SAB » (comme sur le PC), jamais Perso.
const listeVoulue = n => /^\s*(archeus|sab)\b/i.test(n);
// Dernière liste connue gardée sur le téléphone : affichée tout de suite, et conservée si Microsoft ralentit
try { const c = JSON.parse(LS.get('todoCache') || 'null'); if (c && c.taches) S.todo = { ...c, f: '' }; } catch {}
let todoListes = null, todoListesT = 0, todoDer = 0, todoRelance = null;
async function chargerTodo(force) {
  if (!force && Date.now() - todoDer < 60000 && S.todo && !S.todo.erreur) return;  // pas plus d'une lecture par minute
  clearTimeout(todoRelance);
  try {
    if (!todoListes || force || Date.now() - todoListesT > 30 * 60000) { todoListes = (await g('cP', 'GET', '/me/todo/lists?$top=100')).value; todoListesT = Date.now(); }
    const ch = todoListes.filter(l => listeVoulue(l.displayName)).sort((a, b) => a.displayName.localeCompare(b.displayName, 'fr')), taches = [];
    const res = await Promise.all(ch.map(l => g('cP', 'GET', `/me/todo/lists/${l.id}/tasks?$top=100&$filter=${encodeURIComponent("status ne 'completed'")}`)));
    res.forEach((r, k) => r.value.forEach(x => taches.push({ ...x, liste: ch[k].displayName, lid: ch[k].id })));
    taches.sort((a, b) => ((a.dueDateTime || {}).dateTime || '9').localeCompare((b.dueDateTime || {}).dateTime || '9'));
    const f = S.todo && S.todo.f && ch.some(l => l.id === S.todo.f) ? S.todo.f : '';
    S.todo = { listes: ch, taches, f, le: Date.now() }; todoDer = Date.now();
    LS.set('todoCache', JSON.stringify({ listes: ch, taches, le: S.todo.le }));
  } catch (e) {
    const relire = /throttl|429|503|limit|Failed to fetch|NetworkError|Load failed/i.test(e.message);
    if (relire) todoRelance = setTimeout(() => chargerTodo(true), 90000);  // nouvel essai discret dans 1 min 30
    if (relire && S.todo && S.todo.taches && (S.todo.taches.length || S.todo.listes.length)) S.todo = { ...S.todo, erreur: null, vieux: true };
    else S.todo = { erreur: relire ? 'Microsoft est un peu lent, nouvel essai dans un instant…' : e.message, listes: [], taches: [] }; }
  if ($('tz')) $('tz').innerHTML = zoneTodo();
}

// ---------- Agenda (Google Agenda perso) ----------
const debutEv = e => new Date(e.start.dateTime || e.start.date + 'T00:00');
const estAr = e => /archeus/i.test(`${e.summary || ''} ${e.description || ''}`);
const heure = d => d.toLocaleTimeString('fr-FR', { hour: '2-digit', minute: '2-digit' });
const ligneEv = e => `<button class="it ev ${estAr(e) ? 'ar' : ''}" data-ev="${esc(e.id)}"><div class="evh">${e.start.dateTime ? heure(debutEv(e)) : 'Journée'}</div><div><b>${esc(e.summary || '(sans titre)')}</b>${e.location ? `<small>📍 ${esc(e.location)}</small>` : ''}</div></button>`;
const jourTitre = d => { const a = new Date(); a.setHours(0, 0, 0, 0); const x = new Date(d); x.setHours(0, 0, 0, 0); const k = Math.round((x - a) / 864e5); const t = d.toLocaleDateString('fr-FR', { weekday: 'long', day: 'numeric', month: 'long' }); return k === 0 ? `Aujourd'hui · ${t}` : k === 1 ? `Demain · ${t}` : t.replace(/^./, c => c.toUpperCase()); };
async function lireEv(debut, fin) { const r = await gg(`/calendar/v3/calendars/primary/events?singleEvents=true&orderBy=startTime&maxResults=250&timeMin=${encodeURIComponent(debut.toISOString())}&timeMax=${encodeURIComponent(fin.toISOString())}`); S.agDef = r.defaultReminders || []; return (r.items || []).filter(e => e.status !== 'cancelled'); }
async function chargerAgJ() {
  try { const a = new Date(), b = new Date(); b.setHours(0, 0, 0, 0); b.setDate(b.getDate() + 7); S.agJ = await lireEv(a, b); } catch (e) { S.agJ = null; }
  if ($('agj')) $('agj').innerHTML = zoneAgJ();
  if ($('kAg') && S.agJ) $('kAg').textContent = S.agJ.filter(e => debutEv(e).toDateString() === new Date().toDateString()).length;
  if (S.agJ) poserRappels(S.agJ, S.agDef || []);
}
// Chaque rendez-vous à venir reçoit un rappel Google 1 h avant (comme sur le PC) : il sonne sur le téléphone via Google Agenda
const rappelKo = new Set();
async function poserRappels(L, defauts) {
  for (const e of L) { if (!e.start.dateTime || debutEv(e) <= new Date() || rappelKo.has(e.id)) continue;
    const rem = e.reminders || {}, act = rem.useDefault ? defauts : (rem.overrides || []); if (act.some(x => x.method === 'popup' && x.minutes === 60)) continue;
    const overrides = [...act.filter(x => !(x.method === 'popup' && x.minutes === 60)), { method: 'popup', minutes: 60 }].slice(-5);
    try { await gg(`/calendar/v3/calendars/primary/events/${encodeURIComponent(e.id)}`, 'PATCH', { reminders: { useDefault: false, overrides } }); } catch (er) { rappelKo.add(e.id); } }
}
function zoneAgJ() {
  if (!gOk()) return blocG(gLie() ? 'La connexion Google a expiré (elle dure une heure).' : 'Connectez votre compte Google pour voir votre agenda.');
  if (!S.agJ) return '<p class="sub">Chargement…</p>';
  const L = S.agJ.slice(0, 5); if (!L.length) return '<div class="empty">Rien de prévu cette semaine</div>';
  let j = ''; return `<div class="list">${L.map(e => { const t = debutEv(e).toDateString(), h = t !== j ? `<div class="evj">${jourTitre(new Date(t))}</div>` : ''; j = t; return h + ligneEv(e); }).join('')}</div>`;
}
// Vue Semaine (lundi -> dimanche, en liste) ou Mois (grille ; on touche un jour pour voir ses rendez-vous)
const lundiDe = d => { const x = new Date(d.getFullYear(), d.getMonth(), d.getDate()); x.setDate(x.getDate() - ((x.getDay() + 6) % 7)); return x; };
S.ag.mode = LS.get('agMode') === 'mois' ? 'mois' : 'semaine';
const allerA = d => { S.ag.debut = S.ag.mode === 'mois' ? new Date(d.getFullYear(), d.getMonth(), 1) : lundiDe(d); S.ag.jour = iso(d); };
const grilleAg = () => { const g0 = S.ag.mode === 'mois' ? lundiDe(S.ag.debut) : new Date(S.ag.debut), g1 = new Date(g0); g1.setDate(g1.getDate() + (S.ag.mode === 'mois' ? 42 : 7)); return [g0, g1]; };
async function chargerAgenda() {
  if (!S.ag.debut) allerA(new Date());
  if (!gOk()) { S.ag.err = 'google'; rendreAgenda(); return; }
  S.ag.ev = null; rendreAgenda();
  try { const [g0, fin] = grilleAg(); S.ag.ev = await lireEv(g0, fin); S.ag.err = ''; }
  catch (e) { S.ag.ev = []; S.ag.err = e.message === 'GOOGLE' ? 'google' : e.message; }
  rendreAgenda();
}
function rendreAgenda() {
  const z = $('agz'); if (!z) return; const A = S.ag;
  const tete = `<div class="aghd"><h1>Agenda</h1><button class="btn g" data-rdv="">+ Rendez-vous</button></div>`;
  if (A.err === 'google' || !gOk()) { z.innerHTML = tete + blocG(gLie() ? 'La connexion Google a expiré (elle dure une heure).' : 'Connectez votre compte Google : l\'agenda affiché est votre Google Agenda perso.'); return; }
  if (A.err) { z.innerHTML = tete + `<div class="empty">${esc(A.err)}</div>`; return; }
  if (!A.ev) { z.innerHTML = tete + '<p class="sub">Chargement…</p>'; return; }
  const seg = `<div class="seg"><button class="${A.mode === 'semaine' ? 'on' : ''}" data-agm="semaine">Semaine</button><button class="${A.mode === 'mois' ? 'on' : ''}" data-agm="mois">Mois</button></div>`;
  const jourListe = d => { const evs = A.ev.filter(e => debutEv(e).toDateString() === d.toDateString());
    return `<div class="sec"><h3>${jourTitre(d)}</h3><button class="lnk" data-rdv="${iso(d)}">+ Ajouter</button></div>${evs.length ? `<div class="list">${evs.map(ligneEv).join('')}</div>` : ''}`; };
  if (A.mode === 'mois') {
    const [g0] = grilleAg(), m = A.debut.getMonth(), auj = AUJ(); if (!A.jour || new Date(A.jour + 'T12:00').getMonth() !== m) A.jour = iso(new Date(A.debut));
    z.innerHTML = tete + seg + `<div class="agnav"><button class="btn" data-agn="-1">‹</button><span>${A.debut.toLocaleDateString('fr-FR', { month: 'long', year: 'numeric' }).replace(/^./, c => c.toUpperCase())}</span><button class="btn" data-agn="0">Aujourd'hui</button><button class="btn" data-agn="1">›</button></div>
    <div class="mg">${['L', 'M', 'M', 'J', 'V', 'S', 'D'].map(j => `<span class="mgh">${j}</span>`).join('')}${Array.from({ length: 42 }, (_, i) => { const d = new Date(g0); d.setDate(d.getDate() + i); const k = iso(d), evs = A.ev.filter(e => debutEv(e).toDateString() === d.toDateString());
      return `<button class="mgc ${d.getMonth() !== m ? 'hors' : ''} ${k === auj ? 'auj' : ''} ${k === A.jour ? 'sel' : ''}" data-agj="${k}"><b>${d.getDate()}</b><span>${evs.slice(0, 3).map(e => `<i class="${estAr(e) ? 'ar' : ''}"></i>`).join('')}</span></button>`; }).join('')}</div>
    ${jourListe(new Date(A.jour + 'T12:00'))}`;
    return;
  }
  const fin = new Date(A.debut); fin.setDate(fin.getDate() + 6);
  const jours = Array.from({ length: 7 }, (_, i) => { const d = new Date(A.debut); d.setDate(d.getDate() + i); return d; });
  z.innerHTML = tete + seg + `<div class="agnav"><button class="btn" data-agn="-1">‹</button><span>${A.debut.toLocaleDateString('fr-FR', { day: 'numeric', month: 'short' })} – ${fin.toLocaleDateString('fr-FR', { day: 'numeric', month: 'short', year: 'numeric' })}</span><button class="btn" data-agn="0">Aujourd'hui</button><button class="btn" data-agn="1">›</button></div>
  ${jours.map(jourListe).join('')}`;
}
function formRdv(ev, jour) {
  const s = ev ? debutEv(ev) : null, f = ev ? new Date(ev.end.dateTime || ev.end.date + 'T00:00') : null, hm = d => d.toTimeString().slice(0, 5);
  const archeus = ev ? estAr(ev) : true;
  sheet(`<h2>${ev ? 'Rendez-vous' : 'Nouveau rendez-vous'}</h2><form id="rdvF">
    <label>Titre<input id="rT" required value="${esc(ev ? ev.summary || '' : '')}" placeholder="ex. Réunion chantier Guest House"></label>
    <label>Jour<input type="date" id="rD" required value="${s ? iso(s) : jour || AUJ()}"></label>
    <div class="row"><label style="flex:1">Début<input type="time" id="rH1" value="${s && ev.start.dateTime ? hm(s) : '09:00'}"></label><label style="flex:1">Fin<input type="time" id="rH2" value="${f && ev.end.dateTime ? hm(f) : '10:00'}"></label></div>
    <label>Lieu<input id="rL" value="${esc(ev ? ev.location || '' : '')}"></label>
    <label>Notes<textarea id="rN" style="min-height:70px">${esc(ev ? ev.description || '' : '')}</textarea></label>
    <label class="cbx"><input type="checkbox" id="rA" ${archeus ? 'checked' : ''}> Rendez-vous Archeus (couleur et mention « Archeus »)</label>
    <div class="acts"><button type="button" class="btn" data-close="1">Annuler</button><button class="btn g w">${ev ? 'Enregistrer' : 'Ajouter à mon agenda'}</button></div>
    ${ev ? `<div class="acts"><button type="button" class="btn rouge w" id="rSup">Supprimer</button><a class="btn w" href="${esc(ev.htmlLink)}" target="_blank" rel="noopener">Google Agenda</a></div>` : ''}</form>`);
  $('rdvF').onsubmit = async e => { e.preventDefault(); const b = e.submitter; b.disabled = true;
    const tz = Intl.DateTimeFormat().resolvedOptions().timeZone, d = $('rD').value, ar = $('rA').checked;
    let titre = $('rT').value.trim(); if (ar && !/archeus/i.test(titre)) titre = `${titre} · Archeus`; if (!ar) titre = titre.replace(/\s*·\s*Archeus$/i, '');
    const corps = { summary: titre, location: $('rL').value, description: $('rN').value, start: { dateTime: `${d}T${$('rH1').value}:00`, timeZone: tz }, end: { dateTime: `${d}T${$('rH2').value}:00`, timeZone: tz }, colorId: ar ? '2' : (ev && ev.colorId === '2' ? null : undefined) };
    try { if (ev) await gg(`/calendar/v3/calendars/primary/events/${ev.id}`, 'PATCH', corps); else await gg('/calendar/v3/calendars/primary/events', 'POST', corps);
      fermer(); toast(ev ? 'Rendez-vous modifié' : 'Ajouté à votre Google Agenda'); majAgendas(); } catch (er) { b.disabled = false; if (er.message === 'GOOGLE') { fermer(); toast('Connexion Google expirée : actualisez-la puis recommencez', true); rendre(); } else erreur(er); } };
  const sup = $('rSup'); if (sup) sup.onclick = async () => { if (!confirm(`Supprimer « ${ev.summary || ''} » de votre Google Agenda ?`)) return;
    try { await gg(`/calendar/v3/calendars/primary/events/${ev.id}`, 'DELETE'); fermer(); toast('Rendez-vous supprimé'); majAgendas(); } catch (er) { erreur(er); } };
}
const majAgendas = () => { if (S.vue === 'agenda') chargerAgenda(); chargerAgJ(); };
const trouverEv = id => (S.ag.ev || []).find(e => e.id === id) || (S.agJ || []).find(e => e.id === id);

// ---------- Factures ----------
function ecranFactures() {
  if (!S.fact) return '<p class="sub">Chargement…</p>';
  const cols = [['01', 'r', 'Prêtes à envoyer'], ['02', 'o', 'Envoyées'], ['03', 'g', 'Payées']];
  return `<h1>Factures</h1><div class="sub">La création des factures se fait sur le PC (génération du PDF).</div>` + cols.map(([n, c, t]) => { const it = S.fact.liste.filter(f => f.col === n);
    return `<div class="sec"><h2>${n} · ${t}</h2><span>${it.length}</span></div>${it.length ? it.map(f => { const e = n === '02' && f.clientId ? ech(f) : null;
      return `<div class="card bord-${c}"><div class="ref">${esc(f.ref)}</div><b style="font-weight:500">${esc(f.objet)}</b><div class="sub" style="margin:2px 0 0">${esc(f.client)}${f.total ? ' · ' + eur(f.total) : ''}${e ? ` · <span style="${e < AUJ() ? 'color:var(--red)' : ''}">échéance ${dl(e)}</span>` : ''}</div>
      <div class="acts"><a class="btn" href="${esc(f.url)}" target="_blank" rel="noopener">Ouvrir</a>${n === '01' ? `<button class="btn g w" data-env="${f.id}">Envoyer par mail</button><button class="btn" data-mv="${f.id}" data-to="02">Envoyée</button>` : n === '02' ? `<button class="btn g w" data-mv="${f.id}" data-to="03">Marquer payée</button>` : ''}</div></div>`; }).join('') : '<div class="empty">Aucune facture</div>'}`; }).join('');
}
async function deplacer(id, to) {
  const f = S.fact.liste.find(x => x.id === id), d = S.fact.dossiers[to]; if (!f || !d) return;
  try { await g('cF', 'PATCH', `/me/drive/items/${id}`, { parentReference: { id: d.id } });
    if (to === '03' && f.ref.startsWith('ARC-')) await noter({ t: 'paiement', ref: f.ref });
    if (to === '02' && f.ref.startsWith('ARC-') && !(S.D.envois || {})[f.ref]) await noter({ t: 'factureEnvoyee', ref: f.ref });
    toast(`${f.ref} rangée dans ${d.name.replace(/\s*\(\d+\)$/, '')}`); await charger(); } catch (e) { erreur(e); }
}
// Fenêtre d'envoi commune (facture, devis) : texte + signature Archeus + PDF joint
function formEnvoi({ titre, to, sujet, corps, fichierId, fichierNom, note, deja, apres }) {
  if (!compte('cP')) { toast('Connectez d\'abord le compte pro (Réglages)', true); return; }
  sheet(`<h2>${esc(titre)}</h2><form id="fEnv"><label>À<input id="eTo" type="text" inputmode="email" required value="${esc(to || '')}" placeholder="adresse du client"></label><label>Objet<input id="eSub" value="${esc(sujet)}"></label>
    <label>Message<textarea id="eB" style="min-height:170px">${esc(corps)}</textarea></label>
    <p class="sub" style="margin:0 0 4px">✒️ Votre signature Archeus est ajoutée automatiquement.<br>📎 ${esc(fichierNom)}</p>${note ? `<p class="sub">${note}</p>` : ''}
    <div class="acts"><button type="button" class="btn" data-close="1">Annuler</button><button class="btn g w">Envoyer</button></div>${deja ? '<div class="acts"><button type="button" class="btn w" id="eDeja">Déjà envoyé autrement</button></div>' : ''}</form>`);
  if (deja) $('eDeja').onclick = async () => { try { await deja(); fermer(); } catch (er) { erreur(er); } };
  $('fEnv').onsubmit = async e => { e.preventDefault(); const b = e.submitter; b.disabled = true; b.textContent = 'Envoi…';
    try { const pdf = await b64De(await gBlob('cF', `/me/drive/items/${fichierId}/content`)), c = await corpsMail($('eB').value), dst = $('eTo').value.trim();
      const r = await expedier({ subject: $('eSub').value, body: c.body, toRecipients: dest(dst), attachments: [{ '@odata.type': '#microsoft.graph.fileAttachment', name: fichierNom, contentType: 'application/pdf', contentBytes: pdf }, ...c.inline] });
      fermer(); fini(r, 'Le mail', 'Envoyé à ' + dst); await apres(dst);
    } catch (er) { b.disabled = false; b.textContent = 'Réessayer'; erreur(er); } };
}
function formEnvoyer(id) {
  const f = S.fact.liste.find(x => x.id === id), cl = f.clientId ? S.D.clients[f.clientId] : null;
  formEnvoi({ titre: `Envoyer ${f.ref}`, to: cl && cl.email, sujet: `Facture ${f.ref} · Archeus`, fichierId: id, fichierNom: f.nom,
    corps: `Bonjour,\n\nVeuillez trouver ci-joint la facture ${f.ref}${f.total ? ` d'un montant de ${eur(f.total)}` : ''}.\n\nBien cordialement,`,
    apres: () => deplacer(id, '02') });
}

// ---------- Devis ----------
const STD = { aenvoyer: ['o', 'À envoyer'], envoye: ['y', 'Envoyé'], signe: ['g', 'Signé'], sanssuite: ['m', 'Sans suite'], sanspdf: ['m', 'Sans PDF'] };
function ecranDevis() {
  if (!S.devis) return '<p class="sub">Chargement…</p>';
  const F = { cours: ['En cours', d => d.statut === 'aenvoyer' || d.statut === 'envoye'], signe: ['Signés', d => d.statut === 'signe'], sanssuite: ['Sans suite', d => d.statut === 'sanssuite'], tous: ['Tous', () => true] };
  const L = S.devis.filter(F[S.devF][1]);
  return `<h1>Devis</h1><div class="sub">La création et la modification des devis se font sur le PC (génération du PDF).</div>
  <div class="chips">${Object.entries(F).map(([k, [t, fn]]) => `<button class="${k === S.devF ? 'on' : ''}" data-devf="${k}">${t} (${S.devis.filter(fn).length})</button>`).join('')}</div>
  ${L.length ? L.map(d => { const [c, t] = STD[d.statut];
    return `<div class="card ${d.statut === 'sanssuite' ? 'gris' : ''}"><div class="cardh"><span class="ref">${esc(d.ref)}${d.indice !== 'A' ? ` · ind. ${esc(d.indice)}` : ''}</span><span class="pill ${c}">${t}</span></div><b style="font-weight:500">${esc(d.objet)}</b>
      <div class="sub" style="margin:2px 0 0">${esc(d.client)}${d.total ? ` · ${eur(d.total)} HT` : ''}${d.fact ? ` · ${eur(d.fact)} facturés` : ''}${d.et.envoyeLe ? ` · envoyé le ${new Date(d.et.envoyeLe).toLocaleDateString('fr-FR')}` : ''}</div>
      <div class="acts">${d.signe ? `<a class="btn" href="${esc(d.signe)}" target="_blank" rel="noopener">Devis signé</a>` : ''}${d.url ? `<a class="btn" href="${esc(d.url)}" target="_blank" rel="noopener">Ouvrir</a>` : ''}
      ${d.statut === 'aenvoyer' ? `<button class="btn g w" data-envd="${d.ref}">Envoyer par mail</button>` : ''}
      ${d.statut === 'envoye' ? `<label class="btn g w fich">Ajouter le devis signé<input type="file" accept="application/pdf,image/*" multiple data-sigf="${d.ref}" hidden></label>` : ''}
      ${d.statut === 'aenvoyer' || d.statut === 'envoye' ? `<button class="btn" data-ss="${d.ref}">Sans suite</button>` : ''}
      ${d.statut === 'sanssuite' ? `<button class="btn" data-react="${d.ref}">Réactiver</button>` : ''}</div></div>`; }).join('') : '<div class="empty">Aucun devis ici</div>'}`;
}
function formEnvoyerDevis(ref) {
  const d = S.devis.find(x => x.ref === ref); if (!d || !d.id) return;
  const cl = d.clientId ? S.D.clients[d.clientId] : null, sujet = d.dv ? (d.dv.sousTitre || d.dv.court) : d.objet, ind = d.indice !== 'A' && d.dv;
  formEnvoi({ titre: `Envoyer le devis ${ref}`, to: cl && cl.email, sujet: `Devis ${ref}${ind ? ` ind. ${d.indice}` : ''} · ${sujet} · Archeus`, fichierId: d.id, fichierNom: d.nom,
    corps: `Bonjour,\n\nVeuillez trouver ci-joint notre devis ${ref}${ind ? ` (indice ${d.indice})` : ''} pour ${sujet}${d.total ? `, d'un montant de ${eur(d.total)} HT` : ''}.\n\nPour le valider, il vous suffit de me le retourner signé. Je reste à votre disposition pour toute question.\n\nBien cordialement,`,
    note: 'Une fois envoyé, le devis n\'est plus modifiable. Pour le changer, faites un nouvel indice sur le PC.',
    deja: async () => { await noter({ t: 'devisEnvoye', ref }); toast(`${ref} marqué envoyé`); await charger(); },
    apres: async to => { await noter({ t: 'devisEnvoye', ref, a: to }); await charger(); } });
}
async function deposerSigne(ref, files) {
  const d = S.devis.find(x => x.ref === ref); if (!d || !files.length) return;
  if (!S.sigDir) { toast('Dossier « Devis signés » introuvable dans DEVIS', true); return; }
  toast('Envoi du devis signé…');
  try { const pdfs = files.filter(f => /pdf$/i.test(f.type) || /\.pdf$/i.test(f.name)), imgs = files.filter(f => /^image\//.test(f.type));
    const blob = pdfs.length ? pdfs[0] : await imagesEnPdf(imgs); if (!blob) throw new Error('Choisissez un PDF ou des photos');
    const base = (d.nom || `${ref} - Devis ${d.objet} - ${d.client}.pdf`).replace(/\s*\(SIGNE\)/i, '').replace(/\.pdf$/i, '');
    await televerser(S.sigDir.id, `${base} (SIGNE).pdf`, blob);
    toast(`${ref} signé, rangé dans Devis signés`); await charger();
  } catch (e) { erreur(e); }
}

// ---------- Chantiers : explorateur ----------
const X = { pile: [] };
function ecranChantiers() {
  if (!S.ch) return '<p class="sub">Chargement…</p>';
  return `<h1>Chantiers</h1><button class="it gesm" data-gesm="1"><span class="ico">📁</span><div><b>Gestion</b><small>Documents de l'entreprise (Administratif › GESTION)</small></div><div class="r">›</div></button><input id="chQ" placeholder="Rechercher un chantier…" style="margin:4px 0 10px"><div class="list" id="chL">${listeCh('')}</div>`;
}
const nomCh = c => { const m = c.name.match(/^(.*?)_(.*)_(\d{2})-(\d{2})$/); return { t: m ? m[2] : c.name, s: m ? `${m[1]} · ${MOIS[+m[4] - 1]} 20${m[3]}` : '' }; };
const listeCh = q => { const n = s => s.normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase(), L = S.ch.filter(c => !q || n(c.name).includes(n(q)));
  return L.length ? L.map(c => { const x = nomCh(c); return `<button class="it" data-ch="${c.id}"><div><b>${esc(x.t)}</b><small>${esc(x.s)}</small></div><div class="r">›</div></button>`; }).join('') : '<div class="it"><b style="font-weight:400">Aucun chantier</b></div>'; };
async function ouvrirGestion() { try { const it = await g('cF', 'GET', `${chem('Administratif/GESTION')}?$select=id,webUrl`); X.pile = [{ id: it.id, nom: 'Gestion', url: it.webUrl }]; afficherDossier(); } catch (e) { erreur(e); } }
async function ouvrirChantier(id) { const c = S.ch.find(x => x.id === id); X.pile = [{ id, nom: nomCh(c).t, url: c.webUrl }]; afficherDossier(); }
async function afficherDossier() {
  const cur = X.pile[X.pile.length - 1]; sheet(`<h2>${esc(cur.nom)}</h2><p class="sub">Chargement…</p>`);
  try { const L = (await enfantsId(cur.id)).filter(x => !/^(desktop\.ini|Archeus-donnees\.json|Archeus-mobile\.json|Temps de travail.*\.json|Sauvegardes appli)$/i.test(x.name)).sort((a, b) => (!!b.folder - !!a.folder) || a.name.localeCompare(b.name, 'fr', { numeric: true }));
    const taille = n => n > 1e6 ? (n / 1e6).toFixed(1).replace('.', ',') + ' Mo' : Math.max(1, Math.round(n / 1e3)) + ' ko';
    sheet(`<div class="xh">${X.pile.length > 1 ? '<button class="ib" data-xup="1" aria-label="Retour"><svg viewBox="0 0 24 24"><path d="M15 5l-7 7 7 7"/></svg></button>' : ''}<div><h2 style="margin:0">${esc(cur.nom.replace(/^(\d\d)_/, '$1 '))}</h2>${X.pile.length > 1 ? `<small class="sub">${esc(X.pile.slice(0, -1).map(p => p.nom).join(' › '))}</small>` : ''}</div></div>
      <div class="acts" style="margin:12px 0"><label class="btn g w fich">📷 Photo<input type="file" accept="image/*" capture="environment" data-up="photo" hidden></label><label class="btn w fich">+ Fichiers<input type="file" multiple data-up="fich" hidden></label><button class="btn" data-xnew="1">Nouveau dossier</button></div>
      <div class="list">${L.length ? L.map(x => x.folder ? `<button class="it" data-xdir="${x.id}" data-nom="${esc(x.name)}"><span class="ico">📁</span><div><b style="font-weight:400">${esc(x.name.replace(/^(\d\d)_/, '$1 '))}</b></div><span class="r" style="color:var(--mute)">${x.folder.childCount}</span></button>`
        : `<a class="it" href="${esc(x.webUrl)}" target="_blank" rel="noopener" style="text-decoration:none"><span class="ico">${/\.(jpe?g|png|heic|webp)$/i.test(x.name) ? '🖼️' : /\.pdf$/i.test(x.name) ? '📄' : '📎'}</span><div style="overflow:hidden"><b style="font-weight:400;overflow-wrap:anywhere">${esc(x.name)}</b><small>${new Date(x.lastModifiedDateTime).toLocaleDateString('fr-FR')} · ${taille(x.size || 0)}</small></div></a>`).join('') : '<div class="it"><b style="font-weight:400;color:var(--mute)">Dossier vide</b></div>'}</div>
      <div class="acts"><a class="btn w" href="${esc(X.pile[0].url)}" target="_blank" rel="noopener">Ouvrir dans OneDrive</a><button class="btn" data-close="1">Fermer</button></div>`);
  } catch (e) { erreur(e); }
}
async function deposerFichiers(files, photo) {
  const cur = X.pile[X.pile.length - 1], now = new Date(), p = aammjj(now); let n = 0;
  toast(`Envoi de ${files.length} fichier${files.length > 1 ? 's' : ''}…`);
  try { for (const f of files) { const ext = (f.name.match(/\.[a-z0-9]+$/i) || ['.jpg'])[0];
      const nom = photo || /^(image|img|photo|pxl|dsc|\d{8})/i.test(f.name) ? `${p}_${now.toTimeString().slice(0, 8).replace(/:/g, '')}${files.length > 1 ? '_' + (++n) : ''}${ext.toLowerCase()}` : /^\d{6}_/.test(f.name) ? f.name : `${p}_${f.name}`;
      await televerser(cur.id, nom, f); }
    toast('Ajouté au dossier'); afficherDossier();
  } catch (e) { erreur(e); }
}

// ---------- Mails pro (Outlook) ----------
async function ouvrirMails() {
  const z = $('mz'); if (!z) return;
  if (S.mail.compte === 'perso') return ouvrirGmail();
  if (!compte('cP')) { z.innerHTML = enteteMails() + `<div class="empty">Connectez votre compte pro pour lire vos mails.<br><br><button class="btn g" data-con="cP">Connecter le compte pro</button></div>`; return; }
  try {
    if (!S.mail.dossiers.length) { const r = await g('cP', 'GET', '/me/mailFolders?$top=100&$select=id,displayName,unreadItemCount,childFolderCount'); const out = [];
      // tous les niveaux de sous-dossiers (ex. Boîte de réception › GESTION › Assurances), comme sur le PC
      const desc = async (L, niv) => { for (const f of L) { out.push({ ...f, sub: niv }); if (f.childFolderCount && niv < 4) await desc((await g('cP', 'GET', `/me/mailFolders/${f.id}/childFolders?$top=100&$select=id,displayName,unreadItemCount,childFolderCount`)).value, niv + 1); } };
      await desc(r.value, 0);
      const inbox = await g('cP', 'GET', '/me/mailFolders/inbox?$select=id'); S.mail.inbox = inbox.id;
      out.sort((a, b) => (b.id === inbox.id) - (a.id === inbox.id)); S.mail.dossiers = out; S.mail.dossier = S.mail.dossier || inbox.id;
      const n = (out.find(x => x.id === inbox.id) || {}).unreadItemCount || 0; $('bM').textContent = n || ''; }
    const boite = S.mail.dossier === S.mail.inbox, filtre = boite ? `&$filter=${encodeURIComponent(`inferenceClassification eq '${S.mail.onglet}'`)}` : '&$orderby=receivedDateTime%20desc';
    let L = (await g('cP', 'GET', `/me/mailFolders/${S.mail.dossier}/messages?$top=40&$select=id,subject,from,receivedDateTime,isRead,bodyPreview,hasAttachments${filtre}`)).value;
    if (boite) L.sort((a, b) => b.receivedDateTime.localeCompare(a.receivedDateTime));
    S.mail.liste = L; rendreMails();
  } catch (e) { if (!/Redirection/.test(e.message)) z.innerHTML = enteteMails() + `<div class="empty">${esc(e.message)}</div>`; }
}
const enteteMails = () => `<div class="aghd"><h1>Mails</h1><button class="btn g" data-nouv="1">✉ Nouveau</button></div>`;
const ligneMail = (id, de, sujet, apercu, date, lu, pj) => `<div class="sw" data-sw="${esc(id)}"><div class="swb"><span>${S.mail.compte === 'perso' ? 'Archiver' : 'Ranger'}</span><span>Corbeille</span></div><button class="it" data-mail="${esc(id)}"><div style="flex:1;overflow:hidden"><b style="${lu ? 'font-weight:400' : ''}">${lu ? '' : '<span class="dot y" style="margin-right:6px"></span>'}${esc(de)}</b><small style="color:var(--ink);white-space:nowrap;overflow:hidden;text-overflow:ellipsis">${esc(sujet || '(sans objet)')}</small><small style="white-space:nowrap;overflow:hidden;text-overflow:ellipsis">${esc(apercu || '')}</small></div><div class="r" style="font-size:11px;color:var(--mute)">${pj ? '📎<br>' : ''}${date.toLocaleDateString('fr-FR', { day: 'numeric', month: 'short' })}</div></button></div>`;
function rendreMails() {
  const z = $('mz'); if (!z) return; const M = S.mail;
  z.innerHTML = enteteMails() + `<div class="chips">${M.dossiers.map(f => `<button class="${f.id === M.dossier ? 'on' : ''}" data-dos="${f.id}">${f.sub ? '› '.repeat(f.sub) : ''}${esc(f.displayName)}${f.unreadItemCount ? ` (${f.unreadItemCount})` : ''}</button>`).join('')}</div>
  ${M.dossier === M.inbox ? `<div class="otabs"><button class="${M.onglet === 'focused' ? 'on' : ''}" data-mtab="focused">Prioritaire</button><button class="${M.onglet === 'other' ? 'on' : ''}" data-mtab="other">Autres</button></div>` : ''}
  <div class="list">${M.liste.length ? M.liste.map(m => ligneMail(m.id, m.from ? m.from.emailAddress.name || m.from.emailAddress.address : '', m.subject, m.bodyPreview, new Date(m.receivedDateTime), m.isRead, m.hasAttachments)).join('') : '<div class="empty" style="border:0">Aucun mail</div>'}</div>`;
}
// ---------- Lecture d'un mail (mise en page commune pro / Gmail) ----------
const COUL_AV = ['#9C7F50', '#7C8C5E', '#B4533F', '#5E6F8C', '#8C5E7C', '#C98A2B'];
const initiales = s => String(s).replace(/[^\p{L}\s]/gu, ' ').trim().split(/\s+/).slice(0, 2).map(w => w[0]).join('').toUpperCase() || '?';
const taille = o => !o ? '' : o < 1048576 ? Math.max(1, Math.round(o / 1024)) + ' Ko' : (o / 1048576).toFixed(1).replace('.', ',') + ' Mo';
const iconePj = n => { const e = (String(n).split('.').pop() || '').toLowerCase(); const t = e === 'pdf' ? 'PDF' : /^(jpe?g|png|heic|gif|webp)$/.test(e) ? 'IMG' : /^(dwg|dxf)$/.test(e) ? 'DWG' : /^(xlsx?|csv)$/.test(e) ? 'XLS' : /^docx?$/.test(e) ? 'DOC' : (e.slice(0, 3).toUpperCase() || 'FIC'); return `<i class="pjx ${t.toLowerCase()}">${t}</i>`; };
function enteteLu(sujet, nom, adr, date, dest) {
  const n = nom || adr || '?', c = COUL_AV[[...(adr || n)].reduce((s, ch) => s + ch.charCodeAt(0), 0) % COUL_AV.length];
  const h = date.toLocaleTimeString('fr-FR', { hour: '2-digit', minute: '2-digit' }), quand = new Date().toDateString() === date.toDateString() ? h : `${date.toLocaleDateString('fr-FR', { day: 'numeric', month: 'short' })} · ${h}`;
  return `<div class="lu"><h2 class="lus">${esc(sujet || '(sans objet)')}</h2>
    <div class="lue"><span class="av" style="background:${c}">${esc(initiales(n))}</span><div class="lun"><b>${esc(n)}</b>${adr && adr !== n ? `<small>${esc(adr)}</small>` : ''}</div><time>${quand}</time></div>
    ${dest.length ? `<div class="lua">À ${esc(dest.slice(0, 3).join(', '))}${dest.length > 3 ? ` et ${dest.length - 3} autre${dest.length > 4 ? 's' : ''}` : ''}</div>` : ''}</div>`;
}
function htmlGmail(p) { const tous = []; (function f(x) { if (!x) return; tous.push(x); (x.parts || []).forEach(f); })(p); const h = tous.find(x => x.mimeType === 'text/html' && x.body && x.body.data); return h ? b64urlTxt(h.body.data) : ''; }
const CSS_LU = `<base target="_blank"><style>html,body{margin:0;padding:0;background:#fff}body{font:15px/1.6 -apple-system,Roboto,'Segoe UI',Arial,sans-serif;color:#1E1B17;overflow-wrap:anywhere;word-break:break-word;padding:16px 16px 18px}
body *:not(pre):not(code){font-family:inherit!important}img{max-width:100%!important;height:auto!important}table{max-width:100%!important}table[width],td[width]{width:auto!important}pre{white-space:pre-wrap}a{color:#9C7F50}
blockquote{margin:0 0 0 4px;padding-left:12px;border-left:2px solid #E2D8C6;color:#6E665A}p{margin:0 0 .7em}#hist{display:none;margin-top:18px;padding-top:14px;border-top:1px solid #E2D8C6;color:#6E665A;font-size:14px}#hist.on{display:block}</style>`;
// Corps du mail : le vrai rendu HTML dans un cadre isolé (aucun script ne s'exécute), l'historique replié.
function corpsLu(html, texte, cids) {
  if (!html) {
    const lien = s => s.replace(/https?:\/\/[^\s<]+/g, u => `<a href="${u}" target="_blank" rel="noopener">${u.length > 46 ? u.slice(0, 43) + '…' : u}</a>`);
    const k = texte.search(/\n[ \t]*(De ?: .+\n[ \t]*(Envoy|Date)|From: .+\n[ \t]*(Sent|Date)|-{3,}\s*(Original|Message d)|Le .{5,90} a écrit ?:|On .{5,90} wrote:)/i);
    return k > 20 ? `<div class="lub"><div class="body">${lien(esc(texte.slice(0, k).trim()))}<div class="histT" id="histT">${lien(esc(texte.slice(k).trim()))}</div></div></div><button class="hist" id="histB">··· Afficher l'historique</button>`
      : `<div class="lub"><div class="body">${lien(esc(texte.trim()))}</div></div>`;
  }
  const doc = new DOMParser().parseFromString(html, 'text/html');
  doc.querySelectorAll('script,iframe,object,embed,form,base,meta,link').forEach(x => x.remove());
  doc.querySelectorAll('img[src^="cid:"]').forEach(i => { const c = cids[i.getAttribute('src').slice(4)]; if (c) i.src = c; else i.remove(); });
  let hist = false; const mk = doc.querySelector('#divRplyFwdMsg, #appendonsend, .gmail_quote, blockquote[type="cite"], #mail-editor-reference-message-container, .moz-cite-prefix, .yahoo_quoted');
  if (mk) { let n = mk; if (n.previousElementSibling && n.previousElementSibling.tagName === 'HR') n = n.previousElementSibling;
    const r = doc.createRange(); r.setStart(doc.body, 0); r.setEndBefore(n);
    if (r.toString().trim().length > 3) { const box = doc.createElement('div'); box.id = 'hist'; let cur = n, premier = true;
      // déplace le marqueur et tout ce qui suit, niveau par niveau jusqu'au corps
      while (cur && cur !== doc.body) { const parent = cur.parentElement, suite = []; for (let y = premier ? cur : cur.nextSibling; y; y = y.nextSibling) suite.push(y); suite.forEach(z => box.appendChild(z)); premier = false; cur = parent; }
      doc.body.appendChild(box); hist = true; } }
  const styles = [...doc.head.querySelectorAll('style')].map(s => s.outerHTML).join('');
  return `<div class="lub"><iframe class="mframe" title="Contenu du mail" sandbox="allow-same-origin allow-popups allow-popups-to-escape-sandbox" srcdoc="${esc(`<!DOCTYPE html><html><head><meta charset="utf-8">${styles}${CSS_LU}</head><body>${doc.body.innerHTML}</body></html>`)}"></iframe></div>${hist ? `<button class="hist" id="histB">··· Afficher l'historique</button>` : ''}`;
}
function brancherLu() {
  document.querySelectorAll('[data-luo]').forEach(b => b.onclick = () => { const z = $(b.dataset.luo), ouvrir = z.hidden;
    document.querySelectorAll('.luz').forEach(x => x.hidden = true); document.querySelectorAll('[data-luo]').forEach(x => x.classList.remove('on'));
    if (ouvrir) { z.hidden = false; b.classList.add('on'); z.scrollIntoView({ behavior: 'smooth', block: 'start' }); const t = z.querySelector('textarea'); if (t) { t.focus({ preventScroll: true }); t.setSelectionRange(9, 9); } } });
  const f = document.querySelector('.mframe');
  if (f) { const ajuster = () => { try { f.style.height = f.contentDocument.documentElement.scrollHeight + 'px'; } catch {} };
    f.onload = () => { ajuster(); try { new ResizeObserver(ajuster).observe(f.contentDocument.body); f.contentDocument.querySelectorAll('img').forEach(i => i.addEventListener('load', ajuster)); } catch {} }; }
  const h = $('histB'); if (h) h.onclick = () => { const x = f ? f.contentDocument.getElementById('hist') : $('histT'); if (!x) return; const on = x.classList.toggle('on'); h.textContent = on ? "Masquer l'historique" : "··· Afficher l'historique"; };
}

// ---------- Balayage dans la liste : vers la droite = ranger (pro) / archiver (Gmail), vers la gauche = corbeille ----------
let SW = null, swFin = 0;
document.addEventListener('touchstart', e => { const s = e.target.closest('.sw'); if (!s || e.touches.length > 1) return; SW = { s, x: e.touches[0].clientX, y: e.touches[0].clientY, dx: 0, h: null }; }, { passive: true });
document.addEventListener('touchmove', e => { if (!SW) return; const t = e.touches[0], dx = t.clientX - SW.x, dy = t.clientY - SW.y;
  if (SW.h === null) { if (Math.abs(dx) < 10 && Math.abs(dy) < 10) return; SW.h = Math.abs(dx) > Math.abs(dy) * 1.3; if (SW.h) SW.s.classList.add('drag'); }
  if (!SW.h) return; e.preventDefault(); SW.dx = dx; SW.s.querySelector('.it').style.transform = `translateX(${dx}px)`;
  SW.s.classList.toggle('g', dx < 0); SW.s.classList.toggle('pret', Math.abs(dx) > SW.s.offsetWidth * .3); }, { passive: false });
document.addEventListener('touchend', () => { if (!SW) return; const { s, dx, h } = SW; SW = null; if (!h) return; swFin = Date.now(); s.classList.remove('drag', 'pret');
  const it = s.querySelector('.it'), w = s.offsetWidth; if (Math.abs(dx) < w * .3) { it.style.transform = ''; return; }
  if (dx < 0) { it.style.transform = `translateX(-${w}px)`; actionSw(s.dataset.sw, 'sup', s); } else { it.style.transform = ''; actionSw(s.dataset.sw, 'ranger', s); } });
async function actionSw(id, a, s) {
  const pro = S.mail.compte !== 'perso';
  const retirer = () => { s.style.height = s.offsetHeight + 'px'; requestAnimationFrame(() => s.classList.add('out'));
    setTimeout(() => { if (pro) { S.mail.liste = S.mail.liste.filter(m => m.id !== id); rendreMails(); } else { S.gm.liste = S.gm.liste.filter(m => m.id !== id); rendreGmail(); } }, 230); };
  try {
    if (a === 'sup') { if (pro) await g('cP', 'POST', `/me/messages/${id}/move`, { destinationId: 'deleteditems' }); else await gg(`/gmail/v1/users/me/messages/${id}/trash`, 'POST'); toast('Mis à la corbeille'); retirer(); return; }
    if (!pro) { await gg(`/gmail/v1/users/me/messages/${id}/modify`, 'POST', { removeLabelIds: ['INBOX'] }); toast('Archivé'); retirer(); return; }
    const L = [{ id: 'archive', displayName: 'Archive', sub: 0 }, ...S.mail.dossiers.filter(f => f.id !== S.mail.dossier && !/^archives?$/i.test(f.displayName))];
    sheet(`<h2>Ranger le mail</h2><div class="list">${L.map(f => `<button class="it" data-swd="${f.id}" data-nom="${esc(f.displayName)}" style="padding-left:${14 + (f.sub || 0) * 18}px">${f.sub ? '<span class="sub0">└</span>' : ''}<b style="font-weight:${f.sub ? 400 : 500}">${esc(f.displayName)}</b></button>`).join('')}</div><div class="acts"><button class="btn w" data-close="1">Annuler</button></div>`);
    document.querySelectorAll('[data-swd]').forEach(b => b.onclick = async () => { b.disabled = true; try { await g('cP', 'POST', `/me/messages/${id}/move`, { destinationId: b.dataset.swd }); fermer(); toast(`Rangé dans ${b.dataset.nom}`); retirer(); } catch (e) { b.disabled = false; erreur(e); } });
  } catch (e) { s.querySelector('.it').style.transform = ''; erreur(e); }
}

async function lireMail(id) {
  if (S.mail.compte === 'perso') return lireGmail(id);
  sheet('<p class="sub">Chargement…</p>');
  try { const [d, pj] = await Promise.all([g('cP', 'GET', `/me/messages/${id}?$select=id,subject,from,toRecipients,ccRecipients,receivedDateTime,body,isRead`, undefined, false, true), g('cP', 'GET', `/me/messages/${id}/attachments?$select=id,name,size,isInline`)]);
    // images intégrées (signatures, logos) : remplacées par leur contenu
    const cids = {}; await Promise.all(pj.value.filter(a => a.isInline).slice(0, 8).map(a => g('cP', 'GET', `/me/messages/${id}/attachments/${a.id}`).then(x => { if (x.contentId && x.contentBytes) cids[x.contentId.replace(/^<|>$/g, '')] = `data:${x.contentType || 'image/png'};base64,${x.contentBytes}`; }).catch(() => {})));
    if (!d.isRead) g('cP', 'PATCH', `/me/messages/${id}`, { isRead: true }).catch(() => {});
    const li = S.mail.liste.find(m => m.id === id); if (li) li.isRead = true;
    const P = pj.value.filter(a => !a.isInline), deA = d.from ? d.from.emailAddress.address : '';
    const devine = (() => { const n = s => s.normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase(), t = n(`${d.subject} ${P.map(a => a.name).join(' ')}`);
      const c = S.ch.find(c => nomCh(c).t.split(/[\s_-]+/).filter(w => w.length > 3).some(w => t.includes(n(w)))); return c ? c.id : ''; })();
    const dest = [...(d.toRecipients || []), ...(d.ccRecipients || [])].map(r => r.emailAddress.name || r.emailAddress.address);
    sheet(enteteLu(d.subject, d.from ? d.from.emailAddress.name : '', deA, new Date(d.receivedDateTime), dest)
      + (P.length ? `<div class="pjs">${P.map(a => `<button class="pj" data-pj="${a.id}" data-nom="${esc(a.name)}">${iconePj(a.name)}<span>${esc(a.name)}</span><small>${taille(a.size)}</small></button>`).join('')}</div>` : '')
      + corpsLu(d.body && d.body.contentType === 'html' ? d.body.content : '', d.body ? d.body.content : '', cids) + `
      <div class="lbar"><button class="btn g" data-luo="repz">↩ Répondre</button><button class="btn" data-luo="outz">📁 Ranger</button><button class="btn" data-close="1">Fermer</button></div>
      <div id="repz" class="luz" hidden><label>Réponse à ${esc(d.from ? d.from.emailAddress.name || deA : '')}<textarea id="rep">Bonjour,\n\n\n\nBien cordialement,</textarea></label><p class="sub" style="margin-top:-6px">✒️ Signature Archeus ajoutée automatiquement.</p>
        <button class="btn g" style="width:100%" data-rep="${id}">Envoyer la réponse</button></div>
      <div id="outz" class="luz" hidden>
      <details class="rg" open><summary>📁 Ranger dans un chantier</summary>
        <label>Chantier<select id="rgCh"><option value="">Choisir…</option>${S.ch.map(c => `<option value="${c.id}" ${c.id === devine ? 'selected' : ''}>${esc(nomCh(c).t)}</option>`).join('')}</select></label>
        <label>Pièces jointes dans<select id="rgSd"><option value="">—</option></select></label>
        ${P.map((a, i) => `<label class="cbx"><input type="checkbox" class="rgPj" value="${i}" checked> ${esc(a.name)}</label>`).join('')}
        <label class="cbx"><input type="checkbox" id="rgEml" checked> Le mail lui-même (dans 08 Échanges)</label>
        <button class="btn g" id="rgGo" style="width:100%;box-sizing:border-box">Ranger</button></details>
      <label style="margin-top:16px">Déplacer dans Outlook<select id="mv">${S.mail.dossiers.map(f => `<option value="${f.id}" ${f.id === S.mail.dossier ? 'selected' : ''}>${f.sub ? '\u00a0\u00a0'.repeat(f.sub) + '— ' : ''}${esc(f.displayName)}</option>`).join('')}</select></label></div>`);
    brancherLu();
    $('mv').onchange = async () => { try { await g('cP', 'POST', `/me/messages/${id}/move`, { destinationId: $('mv').value }); fermer(); toast('Mail déplacé, aussi dans Outlook'); S.mail.liste = S.mail.liste.filter(m => m.id !== id); rendreMails(); } catch (e) { erreur(e); } };
    const sd = async () => { const v = $('rgCh').value; $('rgSd').innerHTML = '<option value="">—</option>'; if (!v) return;
      const L = (await enfantsId(v)).filter(x => x.folder).sort((a, b) => a.name.localeCompare(b.name));
      const def = P.some(a => /devis|offre|proforma|cotation|tarif|chiffrage/i.test(a.name)) ? '06' : P.some(a => /\.(dwg|dxf)$/i.test(a.name)) ? '01' : '08';
      $('rgSd').innerHTML = `<option value="${v}">(racine du chantier)</option>` + L.map(x => `<option value="${x.id}" ${x.name.startsWith(def) ? 'selected' : ''}>${esc(x.name.replace('_', ' '))}</option>`).join(''); $('rgSd')._l = L; };
    $('rgCh').onchange = () => sd().catch(erreur); if (devine) sd().catch(() => {});
    $('rgGo').onclick = async () => { const ch = $('rgCh').value, sdId = $('rgSd').value; if (!ch || !sdId) return toast('Choisissez le chantier', true);
      const b = $('rgGo'); b.disabled = true; b.textContent = 'Rangement…'; const p = aammjj(new Date(d.receivedDateTime)), noms = [];
      try { for (const i of [...document.querySelectorAll('.rgPj:checked')].map(x => +x.value)) { const a = P[i]; const nom = /^\d{6}_/.test(a.name) ? a.name : `${p}_${a.name}`; await televerser(sdId, nom, await gBlob('cP', `/me/messages/${id}/attachments/${a.id}/$value`)); noms.push(nom); }
        if ($('rgEml').checked) { const e08 = ($('rgSd')._l || []).find(x => x.name.startsWith('08')); const nom = `${p}_${nomPropre(d.subject || 'mail')}.eml`; await televerser(e08 ? e08.id : sdId, nom, await gBlob('cP', `/me/messages/${id}/$value`)); noms.push(nom); }
        const c = S.ch.find(x => x.id === ch);
        await noter({ t: 'mailRange', mid: id, ch: c ? c.name : '', objet: d.subject || '', de: deA, recu: d.receivedDateTime }).catch(() => {});
        b.textContent = `✓ ${noms.length} élément${noms.length > 1 ? 's' : ''} rangé${noms.length > 1 ? 's' : ''}`; toast(`Rangé dans ${c ? nomCh(c).t : 'le chantier'}`);
      } catch (e) { b.disabled = false; b.textContent = 'Réessayer'; erreur(e); } };
    rendreMails();
  } catch (e) { erreur(e); }
}
async function ouvrirPj(btn) {
  const id = S.mail.lu, nom = btn.dataset.nom; btn.disabled = true;
  try { const b = S.mail.compte === 'perso' ? await gmailPj(id, btn.dataset.pj, btn.dataset.type) : await gBlob('cP', `/me/messages/${id}/attachments/${btn.dataset.pj}/$value`);
    const u = URL.createObjectURL(b), a = document.createElement('a'); a.href = u; a.download = nom; a.target = '_blank'; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(u), 60e3);
  } catch (e) { erreur(e); } btn.disabled = false;
}
// Envoi des mails. Microsoft a refusé (550 5.7.708) les mails envoyés directement par l'appli, alors qu'Outlook passe.
// L'appli tente l'envoi direct. Si un « Non remis » arrive dans les secondes qui suivent, elle supprime le mail refusé
// et l'avis, recrée le mail en brouillon et propose de l'ouvrir dans Outlook. Après un refus : Outlook pendant 24 h, puis nouvel essai direct.
// Blocage connu si un « Non remis » 5.7.708 est arrivé dans les dernières 24 h (n'importe quel dossier, même Éléments supprimés) :
// ainsi le PC et le téléphone le savent tous les deux, et seul un essai direct par jour est tenté.
const ATTENTES = [4, 4, 4, 5, 5, 6, 8, 10, 15, 20, 25, 30, 40, 45]; // secondes : surveillance ~3,5 min, un « Non remis » peut arriver tard
async function directPossible() {
  if (Date.now() - +(LS.get('envoiBloque') || 0) < 864e5) return false;
  try {
    const t = new Date(Date.now() - 864e5).toISOString().replace(/\.\d+Z$/, 'Z');
    const r = await g('cP', 'GET', `/me/messages?$filter=${encodeURIComponent(`receivedDateTime ge ${t}`)}&$select=id,subject,receivedDateTime&$top=100`);
    for (const m of (r.value || []).filter(m => /^(Non remis|Undeliverable)/i.test(m.subject || '')).slice(0, 6)) {
      const b = await g('cP', 'GET', `/me/messages/${m.id}?$select=body`);
      if (/5\.7\.708/.test((b.body && b.body.content) || '')) { LS.set('envoiBloque', Date.parse(m.receivedDateTime)); return false; }
    }
  } catch (e) { console.warn(e); }
  return true;
}
async function expedier(msgOuFab) {
  const fab = typeof msgOuFab === 'function' ? msgOuFab : async () => (await g('cP', 'POST', '/me/messages', msgOuFab)).id;
  const id = await fab();
  if (!(await directPossible())) return id;
  const d = await g('cP', 'GET', `/me/messages/${id}?$select=internetMessageId,subject`), t = new Date(Date.now() - 10000).toISOString().replace(/\.\d+Z$/, 'Z');
  await g('cP', 'POST', `/me/messages/${id}/send`);
  surveillerRefus(d, t, fab); return true;
}
function surveillerRefus(d, t, fab) {
  let n = 0; const suj = (d.subject || '').trim();
  const tic = async () => { n++;
    try {
      const r = await g('cP', 'GET', `/me/messages?$filter=${encodeURIComponent(`receivedDateTime ge ${t}`)}&$select=id,subject&$top=40`);
      const ndr = (r.value || []).find(m => /^(Non remis|Undeliverable)/i.test(m.subject || '') && (m.subject || '').includes(suj));
      if (ndr) {
        LS.set('envoiBloque', Date.now());
        g('cP', 'DELETE', `/me/messages/${ndr.id}`).catch(() => {});
        if (d.internetMessageId) { const s = await g('cP', 'GET', `/me/mailFolders/sentitems/messages?$filter=${encodeURIComponent(`internetMessageId eq '${d.internetMessageId.replace(/'/g, "''")}'`)}&$select=id`).catch(() => ({ value: [] }));
          (s.value || []).forEach(x => g('cP', 'DELETE', `/me/messages/${x.id}`).catch(() => {})); }
        fini(await fab(), 'Le mail', ''); return;
      }
    } catch (e) { console.warn(e); }
    if (n < ATTENTES.length) setTimeout(tic, ATTENTES[n] * 1000); else { try { localStorage.removeItem('envoiBloque'); } catch {} }
  };
  setTimeout(tic, ATTENTES[0] * 1000);
}function fini(r, quoi, ok) {
  if (r === true) return toast(ok);
  sheet(`<h2>${esc(quoi)} est prêt</h2><p class="sub" style="font-size:14px">Microsoft a refusé l'envoi direct par l'appli. Le mail complet, avec pièce jointe et signature, t'attend dans tes Brouillons : ouvre-le dans Outlook et appuie sur <b>Envoyer</b>.</p>
    <div class="acts"><a class="btn g w" id="oOut" href="https://outlook.office.com/mail/deeplink/compose/${encodeURIComponent(r)}" target="_blank" rel="noopener">Ouvrir dans Outlook</a><button class="btn" data-close="1">Plus tard</button></div>`);
  $('oOut').onclick = () => setTimeout(fermer, 400);
}
async function repondrePro(id, texte) {
  const c = await corpsMail(texte);
  return expedier(async () => { const br = await g('cP', 'POST', `/me/messages/${id}/createReply`, {});
  const cite = br.body && br.body.content ? `<hr style="border:0;border-top:1px solid #ddd;margin:18px 0"><div style="font-family:Arial,Helvetica,sans-serif;font-size:13px;color:#555">${esc(br.body.content).replace(/\n/g, '<br>')}</div>` : '';
  await g('cP', 'PATCH', `/me/messages/${br.id}`, { body: { contentType: 'HTML', content: c.body.content + cite } });
  for (const im of c.inline) await g('cP', 'POST', `/me/messages/${br.id}/attachments`, im);
  return br.id; });
}
function formNouveau() {
  const perso = S.mail.compte === 'perso';
  sheet(`<h2>Nouveau mail ${perso ? 'perso' : 'pro'}</h2><form id="fNv"><label>À<input id="nTo" type="text" inputmode="email" required></label><label>Objet<input id="nSub"></label><label>Message<textarea id="nB" style="min-height:170px">Bonjour,\n\n\n\nBien cordialement,</textarea></label>
    ${perso ? '' : '<p class="sub">✒️ Signature Archeus ajoutée automatiquement.</p>'}<div class="acts"><button type="button" class="btn" data-close="1">Annuler</button><button class="btn g w">Envoyer</button></div></form>`);
  $('fNv').onsubmit = async e => { e.preventDefault(); const b = e.submitter; b.disabled = true; b.textContent = 'Envoi…';
    try { if (perso) await gmailEnvoyer({ to: $('nTo').value, sujet: $('nSub').value, texte: $('nB').value });
      else { const c = await corpsMail($('nB').value); const r = await expedier({ subject: $('nSub').value, body: c.body, toRecipients: dest($('nTo').value), attachments: c.inline }); fermer(); fini(r, 'Le mail', 'Mail envoyé'); return; }
      fermer(); toast('Mail envoyé'); } catch (er) { b.disabled = false; b.textContent = 'Réessayer'; erreur(er); } };
}

// ---------- Mails perso (Gmail) ----------
const hdr = (m, n) => (((m.payload || {}).headers || []).find(h => h.name.toLowerCase() === n.toLowerCase()) || {}).value || '';
const estAutreG = m => { const l = m.labelIds || []; if (l.includes('CATEGORY_PERSONAL')) return false;
  if (l.some(x => /^CATEGORY_(PROMOTIONS|SOCIAL|UPDATES|FORUMS)$/.test(x))) return true;
  const de = hdr(m, 'From'), adr = ((de.match(/<([^>]+)>/) || [])[1] || de).trim().toLowerCase(), [loc, dom = ''] = adr.split('@');
  return !!hdr(m, 'List-Unsubscribe') || /bulk|list/i.test(hdr(m, 'Precedence'))
    || /no-?reply|ne-pas-repondre|newsletter|notification|marketing|mailer|^(info|news|bonjour|hello|service|services|support|paiement|billing|facturation|creation|compte|account|alerts?|security|email|welcome)$/.test(loc)
    || /^(news|info|email|e|mail|mails|welcome|services|notifications?|accounts|satisfaction|marketing|communication)\./.test(dom); };
const nomDe = s => (s.match(/^\s*"?([^"<]+?)"?\s*</) || [])[1] || s.replace(/[<>]/g, '');
const b64urlTxt = s => { const b = atob(s.replace(/-/g, '+').replace(/_/g, '/')); return new TextDecoder().decode(Uint8Array.from(b, c => c.charCodeAt(0))); };
async function ouvrirGmail() {
  const z = $('mz'); if (!z) return;
  if (!gOk()) { z.innerHTML = enteteMails() + blocG(gLie() ? 'La connexion Google a expiré (elle dure une heure).' : 'Connectez votre compte Google pour lire votre Gmail.'); return; }
  try { if (!S.gm.liste) z.innerHTML = enteteMails() + '<p class="sub">Chargement…</p>';
    const r = await gg('/gmail/v1/users/me/messages?labelIds=INBOX&maxResults=40');
    const q = '?format=metadata&metadataHeaders=From&metadataHeaders=Subject&metadataHeaders=List-Unsubscribe&metadataHeaders=Precedence';
    S.gm.liste = await Promise.all((r.messages || []).map(m => gg(`/gmail/v1/users/me/messages/${m.id}${q}`)));
    if (!LS.get('gEmail')) gg('/gmail/v1/users/me/profile').then(p => LS.set('gEmail', p.emailAddress)).catch(() => {});
    rendreGmail();
  } catch (e) { z.innerHTML = enteteMails() + (e.message === 'GOOGLE' ? blocG('La connexion Google a expiré.') : `<div class="empty">${esc(e.message)}</div>`); }
}
function rendreGmail() {
  const z = $('mz'); if (!z || S.mail.compte !== 'perso') return; const G = S.gm, nl = a => a.filter(m => (m.labelIds || []).includes('UNREAD')).length;
  const p = G.liste.filter(m => !estAutreG(m)), a = G.liste.filter(estAutreG), L = G.onglet === 'principale' ? p : a;
  z.innerHTML = enteteMails() + `<div class="otabs"><button class="${G.onglet === 'principale' ? 'on' : ''}" data-gtab="principale">Principale${nl(p) ? ` (${nl(p)})` : ''}</button><button class="${G.onglet === 'autres' ? 'on' : ''}" data-gtab="autres">Autres${nl(a) ? ` (${nl(a)})` : ''}</button></div>
  <div class="list">${L.length ? L.map(m => ligneMail(m.id, nomDe(hdr(m, 'From')), hdr(m, 'Subject'), (m.snippet || '').replace(/&#39;/g, "'").replace(/&quot;/g, '"').replace(/&amp;/g, '&'), new Date(+m.internalDate), !(m.labelIds || []).includes('UNREAD'), false)).join('') : '<div class="empty" style="border:0">Aucun mail</div>'}</div>`;
}
function texteGmail(p) {
  const tous = []; (function f(x) { if (!x) return; tous.push(x); (x.parts || []).forEach(f); })(p);
  const t = tous.find(x => x.mimeType === 'text/plain' && x.body && x.body.data); if (t) return b64urlTxt(t.body.data);
  const h = tous.find(x => x.mimeType === 'text/html' && x.body && x.body.data);
  if (h) { const doc = new DOMParser().parseFromString(b64urlTxt(h.body.data), 'text/html'); doc.querySelectorAll('style,script').forEach(x => x.remove()); doc.querySelectorAll('br,p,div,tr,li').forEach(x => x.append('\n')); return doc.body.textContent.replace(/\n{3,}/g, '\n\n').trim(); }
  return '';
}
async function lireGmail(id) {
  sheet('<p class="sub">Chargement…</p>');
  try { const m = await gg(`/gmail/v1/users/me/messages/${id}?format=full`); S.mail.lu = id;
    if ((m.labelIds || []).includes('UNREAD')) { gg(`/gmail/v1/users/me/messages/${id}/modify`, 'POST', { removeLabelIds: ['UNREAD'] }).catch(() => {}); const li = S.gm.liste.find(x => x.id === id); if (li) li.labelIds = li.labelIds.filter(l => l !== 'UNREAD'); }
    const pjs = []; (function f(x) { if (!x) return; if (x.filename && x.body && x.body.attachmentId) pjs.push(x); (x.parts || []).forEach(f); })(m.payload);
    const fr = hdr(m, 'From'), frA = (fr.match(/<([^>]+)>/) || [, fr])[1], dest = [hdr(m, 'To'), hdr(m, 'Cc')].filter(Boolean).join(', ').split(/,\s*(?=(?:[^"]*"[^"]*")*[^"]*$)/).map(nomDe).filter(Boolean);
    sheet(enteteLu(hdr(m, 'Subject'), nomDe(fr), frA, new Date(+m.internalDate), dest)
      + (pjs.length ? `<div class="pjs">${pjs.map(x => `<button class="pj" data-pj="${esc(x.body.attachmentId)}" data-nom="${esc(x.filename)}" data-type="${esc(x.mimeType)}">${iconePj(x.filename)}<span>${esc(x.filename)}</span><small>${taille(x.body.size)}</small></button>`).join('')}</div>` : '')
      + corpsLu(htmlGmail(m.payload), texteGmail(m.payload), {}) + `
      <div class="lbar"><button class="btn g" data-luo="repz">↩ Répondre</button><button class="btn" id="gArch">Archiver</button><button class="btn rouge" id="gSup" aria-label="Corbeille">🗑</button><button class="btn" data-close="1">Fermer</button></div>
      <div id="repz" class="luz" hidden><label>Réponse à ${esc(nomDe(fr))}<textarea id="rep">Bonjour,\n\n\n\nBien cordialement,\nNathan</textarea></label>
        <button class="btn g" style="width:100%" id="gRep">Envoyer la réponse</button></div>`);
    brancherLu();
    const retirer = () => { S.gm.liste = S.gm.liste.filter(x => x.id !== id); fermer(); rendreGmail(); };
    $('gArch').onclick = async () => { try { await gg(`/gmail/v1/users/me/messages/${id}/modify`, 'POST', { removeLabelIds: ['INBOX'] }); toast('Archivé'); retirer(); } catch (e) { erreur(e); } };
    $('gSup').onclick = async () => { try { await gg(`/gmail/v1/users/me/messages/${id}/trash`, 'POST'); toast('Mis à la corbeille'); retirer(); } catch (e) { erreur(e); } };
    $('gRep').onclick = async () => { const b = $('gRep'); b.disabled = true; b.textContent = 'Envoi…';
      try { const de = hdr(m, 'Reply-To') || hdr(m, 'From'), suj = hdr(m, 'Subject'), mid = hdr(m, 'Message-ID');
        await gmailEnvoyer({ to: de, sujet: /^re\s*:/i.test(suj) ? suj : 'Re: ' + suj, texte: $('rep').value, mid, thread: m.threadId }); fermer(); toast('Réponse envoyée'); }
      catch (e) { b.disabled = false; b.textContent = 'Réessayer'; erreur(e); } };
    rendreGmail();
  } catch (e) { if (e.message === 'GOOGLE') { fermer(); toast('Connexion Google expirée : actualisez-la', true); ouvrirGmail(); } else erreur(e); }
}
async function gmailPj(mid, aid, type) { const r = await gg(`/gmail/v1/users/me/messages/${mid}/attachments/${aid}`); const b = atob(r.data.replace(/-/g, '+').replace(/_/g, '/')); return new Blob([Uint8Array.from(b, c => c.charCodeAt(0))], { type: type || 'application/octet-stream' }); }
async function gmailEnvoyer({ to, sujet, texte, mid, thread }) {
  const u8 = s => btoa(String.fromCharCode(...new TextEncoder().encode(s))), enc = s => /^[\x20-\x7e]*$/.test(s) ? s : `=?UTF-8?B?${u8(s)}?=`;
  const raw = [`To: ${to}`, `Subject: ${enc(sujet || '')}`, ...(mid ? [`In-Reply-To: ${mid}`, `References: ${mid}`] : []), 'MIME-Version: 1.0', 'Content-Type: text/plain; charset=UTF-8', 'Content-Transfer-Encoding: base64', '', u8(texte).replace(/.{76}/g, '$&\r\n')].join('\r\n');
  const bytes = new TextEncoder().encode(raw); let s = ''; for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000));
  await gg('/gmail/v1/users/me/messages/send', 'POST', { raw: btoa(s).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, ''), ...(thread ? { threadId: thread } : {}) });
}

// ---------- Réglages ----------
function ecranReglages(premier) {
  return `<h1>${premier ? 'Bienvenue' : 'Réglages'}</h1>
  ${pca ? `<h2>Comptes</h2><div class="list"><div class="it"><div><b>OneDrive</b><small>${esc((compte('cF') || {}).username || 'non connecté')}</small></div><button class="btn" style="margin-left:auto" data-con="cF">${compte('cF') ? 'Changer' : 'Connecter'}</button></div>
  <div class="it"><div><b>Compte pro (mails, To Do)</b><small>${esc((compte('cP') || {}).username || 'non connecté')}</small></div><button class="btn" style="margin-left:auto" data-con="cP">${compte('cP') ? 'Changer' : 'Connecter'}</button></div>
  <div class="it"><div><b>Google (Agenda)</b><small>${gLie() ? esc(LS.get('gEmail') || 'connecté') + (gOk() ? '' : ' · à actualiser') : 'non connecté'}</small></div><button class="btn" style="margin-left:auto" data-gcon="1">${gLie() ? 'Actualiser' : 'Connecter'}</button></div></div>` : ''}
  <details class="rg" ${premier ? 'open' : ''}><summary>Réglages avancés</summary><form id="fReg"><label>Identifiant d'application Microsoft (client ID)<input id="rCid" value="${esc(CFG.clientId)}" required></label>
  <label>Dossier Archeus dans OneDrive<input id="rBase" value="${esc(CFG.base)}"></label><button class="btn g">Enregistrer</button></form></details>`;
}

// ---------- Événements ----------
document.addEventListener('click', async e => {
  const b = e.target.closest('[data-v],[data-gesm],[data-con],[data-gcon],[data-mv],[data-env],[data-envd],[data-ss],[data-react],[data-devf],[data-ch],[data-xdir],[data-xup],[data-xnew],[data-close],[data-t],[data-tl],[data-dos],[data-mtab],[data-gtab],[data-mc],[data-nouv],[data-mail],[data-rep],[data-pj],[data-ev],[data-rdv],[data-agn],[data-agm],[data-agj],[data-cpsok]'); if (!b) return;
  const d = b.dataset;
  try {
    if (d.close) fermer();
    else if (d.v) montrer(d.v);
    else if (d.con) connecter(d.con);
    else if (d.gcon) { try { await connecterG(); toast('Google connecté'); S.gm.liste = null; rendre(); if (S.vue === 'mails') ouvrirMails(); if (S.vue === 'agenda') chargerAgenda(); chargerAgJ(); } catch (er) { toast(er.message, true); } }
    else if (d.mv) { b.disabled = true; deplacer(d.mv, d.to); }
    else if (d.env) formEnvoyer(d.env);
    else if (d.envd) formEnvoyerDevis(d.envd);
    else if (d.ss) { if (confirm(`Classer ${d.ss} sans suite ? Il sort des devis en attente et du chiffre prévu ; vous pourrez le réactiver.`)) { await noter({ t: 'sansSuite', ref: d.ss }); toast(`${d.ss} classé sans suite`); await charger(); } }
    else if (d.react) { await noter({ t: 'reactiver', ref: d.react }); toast(`${d.react} réactivé`); await charger(); }
    else if (d.devf) { S.devF = d.devf; rendre(); }
    else if (d.gesm) ouvrirGestion();
    else if (d.ch) ouvrirChantier(d.ch);
    else if (d.xdir) { X.pile.push({ id: d.xdir, nom: d.nom }); afficherDossier(); }
    else if (d.xup) { X.pile.pop(); afficherDossier(); }
    else if (d.xnew) { const n = prompt('Nom du nouveau dossier'); if (n && n.trim()) { await g('cF', 'POST', `/me/drive/items/${X.pile[X.pile.length - 1].id}/children`, { name: nomPropre(n), folder: {}, '@microsoft.graph.conflictBehavior': 'rename' }); toast('Dossier créé'); afficherDossier(); } }
    else if (d.t !== undefined) { const t = S.todo.taches[+d.t]; t._f = !t._f; $('tz').innerHTML = zoneTodo(); await g('cP', 'PATCH', `/me/todo/lists/${t.lid}/tasks/${t.id}`, { status: t._f ? 'completed' : 'notStarted' }); toast(t._f ? 'Tâche terminée' : 'Tâche rouverte'); }
    else if (d.cpsok) { await noter({ t: 'cpsDca1' }); toast('1re déclaration CPS notée comme faite'); rendre(); }
    else if (d.tl !== undefined) { S.todo.f = d.tl; $('tz').innerHTML = zoneTodo(); }
    else if (d.mc) { S.mail.compte = d.mc; LS.set('mailCompte', d.mc); $('mz').innerHTML = enteteMails() + '<p class="sub">Chargement…</p>'; ouvrirMails(); }
    else if (d.dos) { S.mail.dossier = d.dos; ouvrirMails(); }
    else if (d.mtab) { S.mail.onglet = d.mtab; ouvrirMails(); }
    else if (d.gtab) { S.gm.onglet = d.gtab; rendreGmail(); }
    else if (d.nouv) formNouveau();
    else if (d.mail) { if (Date.now() - swFin < 450) return; S.mail.lu = d.mail; lireMail(d.mail); }
    else if (d.pj) ouvrirPj(b);
    else if (d.rep) { b.disabled = true; b.textContent = 'Envoi…'; try { const r = await repondrePro(d.rep, $('rep').value); fermer(); fini(r, 'La réponse', 'Réponse envoyée'); } catch (er) { b.disabled = false; b.textContent = 'Réessayer'; throw er; } }
    else if (d.ev) { const ev = trouverEv(d.ev); if (ev) formRdv(ev); }
    else if (d.rdv !== undefined) { if (!gOk()) { toast('Connectez d\'abord Google', true); return; } formRdv(null, d.rdv); }
    else if (d.agn) { const n = +d.agn, A = S.ag; if (!n) allerA(new Date()); else if (A.mode === 'mois') { A.debut = new Date(A.debut.getFullYear(), A.debut.getMonth() + n, 1); A.jour = null; } else A.debut.setDate(A.debut.getDate() + 7 * n); chargerAgenda(); }
    else if (d.agm) { const A = S.ag, auj = new Date(); let ref = A.jour ? new Date(A.jour + 'T12:00') : auj; if (A.mode === 'semaine') { const [g0, g1] = grilleAg(); ref = auj >= g0 && auj < g1 ? auj : new Date(A.debut.getTime() + 3 * 864e5); } A.mode = d.agm; LS.set('agMode', d.agm); allerA(ref); chargerAgenda(); }
    else if (d.agj) { S.ag.jour = d.agj; rendreAgenda(); }
  } catch (er) { erreur(er); }
});
document.addEventListener('change', e => {
  const t = e.target;
  if (t.dataset.sigf) { deposerSigne(t.dataset.sigf, [...t.files]); t.value = ''; }
  else if (t.dataset.up) { if (t.files.length) deposerFichiers([...t.files], t.dataset.up === 'photo'); t.value = ''; }
});
document.addEventListener('input', e => { if (e.target.id === 'chQ') $('chL').innerHTML = listeCh(e.target.value); });
document.addEventListener('submit', async e => {
  if (e.target.id === 'fReg') { e.preventDefault(); LS.set('clientId', $('rCid').value.trim()); LS.set('base', $('rBase').value.trim().replace(/^\/|\/$/g, '')); location.reload(); }
  if (e.target.id === 'addT') { e.preventDefault(); const v = $('nt').value.trim(); if (!v) return; try { await g('cP', 'POST', `/me/todo/lists/${$('ntl').value || S.todo.listes[0].id}/tasks`, { title: v }); toast('Tâche ajoutée'); chargerTodo(true); } catch (er) { erreur(er); } }
});
// Resynchronisation complète (fichiers, factures, devis, To Do, agenda, mails pro et Gmail) :
// à l'ouverture, quand on revient sur l'appli, et avec le bouton ↻
async function compterMails() { if (!compte('cP')) return; try { const r = await g('cP', 'GET', '/me/mailFolders/inbox?$select=unreadItemCount'); $('bM').textContent = r.unreadItemCount || ''; } catch {} }
let derSync = 0;
function resync(force) {
  if (!force && (Date.now() - derSync < 20000 || !$('sheet').hidden)) return; derSync = Date.now();
  S.mail.dossiers = []; S.gm.liste = null;
  return charger().then(() => { compterMails(); if (S.vue === 'mails') ouvrirMails(); if (S.vue === 'agenda') chargerAgenda(); });
}
$('refresh').addEventListener('click', () => resync(true));
document.addEventListener('visibilitychange', () => { if (!document.hidden && pca) resync(); });
window.addEventListener('pageshow', e => { if (e.persisted && pca) resync(); });

// ---------- Démarrage ----------
if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
(async () => {
  if (CFG.clientId && window.msal) {
    pca = new msal.PublicClientApplication({ auth: { clientId: CFG.clientId, authority: 'https://login.microsoftonline.com/common', redirectUri: location.origin + location.pathname }, cache: { cacheLocation: 'localStorage' }, system: { iframeHashTimeout: 10000 } });
    try { await pca.initialize?.(); const r = await pca.handleRedirectPromise(); if (r && r.account && r.state) LS.set(r.state, r.account.homeAccountId); if (r) sessionStorage.removeItem('redirMs'); }
    catch (e) { erreur(e); }
  }
  rendre(); resync(true);
})();
}
