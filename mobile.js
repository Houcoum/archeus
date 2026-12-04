// mobile.js : Archeus sur le téléphone. Lit le même dossier OneDrive (compte Microsoft perso)
// et les mails / To Do du compte pro, via Microsoft Graph. Aucune donnée n'est stockée ailleurs.
'use strict';
{
const $ = id => document.getElementById(id);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
const eur = v => (Math.round(v * 100) / 100).toLocaleString('fr-FR', { minimumFractionDigits: 2, maximumFractionDigits: 2 }) + ' €';
const iso = d => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
const AUJ = () => iso(new Date());
const plusJours = (s, n) => { const [y, m, d] = s.split('-').map(Number); return iso(new Date(y, m - 1, d + n)); };
const MOIS = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'];
const dl = s => { const [y, m, d] = s.split('-').map(Number); return `${d} ${MOIS[m - 1]} ${y}`; };
const LS = { get: k => { try { return localStorage.getItem(k); } catch { return null; } }, set: (k, v) => { try { localStorage.setItem(k, v); } catch {} } };

const CFG = { clientId: LS.get('clientId') || '3200560b-a6f6-41a2-b772-651dd7aff0f4', base: LS.get('base') || 'Documents/Archeus' };
const SC_F = ['Files.ReadWrite'], SC_P = ['Tasks.ReadWrite', 'Mail.ReadWrite', 'Mail.Send'];
const S = { vue: 'accueil', D: null, fact: null, devis: null, ch: null, todo: null, mail: { dossiers: [], dossier: null, liste: [] } };
let pca = null;

function toast(t, err) { const e = $('toast'); e.textContent = t; e.classList.toggle('err', !!err); e.classList.add('on'); clearTimeout(e._t); e._t = setTimeout(() => e.classList.remove('on'), err ? 5000 : 2800); }
const erreur = e => { console.error(e); toast(e.message || String(e), true); };
const sheet = html => { $('sh').innerHTML = html; $('sheet').hidden = false; };
const fermer = () => { $('sheet').hidden = true; $('sh').innerHTML = ''; };
$('sheet').addEventListener('click', e => { if (e.target.id === 'sheet') fermer(); });

// ---------- Connexion Microsoft (MSAL) ----------
const compte = k => { const id = LS.get(k); return id && pca ? pca.getAccountByHomeId(id) : null; };
async function jeton(k) {
  const acc = compte(k), scopes = k === 'cF' ? SC_F : SC_P;
  if (!acc) throw new Error(k === 'cF' ? 'COMPTE_FICHIERS' : 'COMPTE_PRO');
  try { return (await pca.acquireTokenSilent({ scopes, account: acc })).accessToken; }
  catch (e) { await pca.acquireTokenRedirect({ scopes, account: acc, state: k }); throw new Error('Redirection…'); }
}
async function g(k, methode, url, corps, brut) {
  const r = await fetch('https://graph.microsoft.com/v1.0' + url, { method: methode, headers: { Authorization: 'Bearer ' + await jeton(k), ...(corps !== undefined && !brut ? { 'Content-Type': 'application/json' } : {}), Prefer: 'outlook.body-content-type="text"' }, body: corps === undefined ? undefined : brut ? corps : JSON.stringify(corps) });
  if (r.status === 204 || r.status === 202) return null;
  const t = await r.text(); let j = null; try { j = t ? JSON.parse(t) : null; } catch { j = t; }
  if (!r.ok) throw new Error((j && j.error && j.error.message) || 'Microsoft : erreur ' + r.status);
  return j;
}
const connecter = k => pca.loginRedirect({ scopes: k === 'cF' ? SC_F : SC_P, prompt: 'select_account', state: k });

// ---------- OneDrive ----------
const chem = rel => '/me/drive/root:/' + [...CFG.base.split('/'), ...rel.split('/')].filter(Boolean).map(encodeURIComponent).join('/');
const enfants = async rel => (await g('cF', 'GET', `${chem(rel)}:/children?$top=500&$select=id,name,folder,file,webUrl,lastModifiedDateTime,size`)).value;
async function lireJson(rel) { const r = await fetch('https://graph.microsoft.com/v1.0' + chem(rel) + ':/content', { headers: { Authorization: 'Bearer ' + await jeton('cF') } }); if (r.status === 404) return null; if (!r.ok) throw new Error('Lecture impossible : ' + rel); return r.json(); }
const ecrireJson = async (rel, obj) => g('cF', 'PUT', chem(rel) + ':/content', JSON.stringify(obj, null, 0), true);

const RX = /^(ARC-(\d{4})-([DF])(\d{3}))\s*-\s*(.*?)(?:\s*-\s*([^-]+?))?(\s*\(SIGNE\))?\.pdf$/i;
const parse = n => { const m = n.match(RX); return m ? { ref: m[1].toUpperCase(), kind: m[3].toUpperCase(), objet: (m[5] || '').replace(/^(Devis|Facture)\s+/i, ''), client: (m[6] || '').trim() } : null; };

async function charger() {
  if (!compte('cF')) return rendre();
  try {
    $('hsub').textContent = 'Chargement…';
    S.D = await lireJson('Administratif/GESTION/Archeus-donnees.json') || { clients: {}, devis: {}, factures: {}, paiements: {}, todoListes: ['Archeus - Admin', 'SAB'] };
    const facDir = (await enfants('Administratif/FACTURE')).filter(x => x.folder);
    S.fact = { dossiers: {}, liste: [] };
    for (const p of ['01', '02', '03']) {
      const d = facDir.find(x => x.name.startsWith(p)); if (!d) continue; S.fact.dossiers[p] = d;
      (await g('cF', 'GET', `/me/drive/items/${d.id}/children?$top=500&$select=id,name,file,webUrl,lastModifiedDateTime`)).value.filter(x => x.file && x.name !== 'desktop.ini').forEach(f => {
        const pr = parse(f.name), dd = pr && S.D.factures[pr.ref], cl = dd && S.D.clients[dd.client];
        S.fact.liste.push({ id: f.id, nom: f.name, url: f.webUrl, col: p, ref: pr ? pr.ref : f.name, total: dd ? dd.total : null, client: cl ? cl.nom : (pr ? pr.client : ''), clientId: dd ? dd.client : null, date: dd ? dd.date : f.lastModifiedDateTime.slice(0, 10), objet: dd ? `${dd.libelle || ''} ${dd.devis && S.D.devis[dd.devis] ? S.D.devis[dd.devis].court : (dd.objet || '')}`.trim() : (pr ? pr.objet : f.name) });
      });
    }
    S.fact.liste.sort((a, b) => a.ref.localeCompare(b.ref));
    const dv = await enfants('Administratif/DEVIS'); const sig = dv.find(x => x.folder && /^Devis sign/i.test(x.name));
    const signes = sig ? (await g('cF', 'GET', `/me/drive/items/${sig.id}/children?$top=500&$select=id,name,file,webUrl`)).value : [];
    const map = new Map();
    dv.filter(x => x.file).forEach(f => { const p = parse(f.name); if (p && p.kind === 'D') map.set(p.ref, { ref: p.ref, url: f.webUrl, p }); });
    signes.forEach(f => { const p = parse(f.name); if (p && p.kind === 'D') { const x = map.get(p.ref) || { ref: p.ref, p }; x.signe = f.webUrl; map.set(p.ref, x); } });
    S.devis = [...map.values()].map(x => { const d = S.D.devis[x.ref], cl = d && S.D.clients[d.client];
      const tot = d ? d.lignes.reduce((s, l) => s + (+l.m || 0), 0) : null;
      const fa = Object.values(S.D.factures).filter(f => f.devis === x.ref).reduce((s, f) => s + (f.total || 0), 0);
      return { ...x, objet: d ? (d.sousTitre ? `${d.sousTitre} · ${d.court}` : d.court) : x.p.objet, client: cl ? cl.nom : x.p.client, total: tot, fact: fa }; }).sort((a, b) => b.ref.localeCompare(a.ref));
    S.ch = (await enfants('Chantiers')).filter(x => x.folder && !/^XXX/i.test(x.name));
    $('hsub').textContent = 'Espace entreprise';
    rendre();
    if (compte('cP')) chargerTodo();
  } catch (e) { $('hsub').textContent = 'Hors ligne ?'; if (!/Redirection/.test(e.message)) erreur(e); rendre(); }
}

// ---------- Écrans ----------
function montrer(v) { S.vue = v; document.querySelectorAll('#tb button').forEach(b => b.classList.toggle('on', b.dataset.v === v)); scrollTo(0, 0); rendre(); if (v === 'mails') ouvrirMails(); }
function rendre() {
  const m = $('main');
  if (!CFG.clientId) { m.innerHTML = ecranReglages(true); return; }
  if (!compte('cF') && S.vue !== 'reglages') { m.innerHTML = `<div class="welcome"><h1>Bonjour <em>Nathan</em></h1><p>Connectez le compte Microsoft qui contient votre OneDrive (là où se trouve le dossier Archeus).</p><button class="btn g" data-con="cF">Connecter mon OneDrive</button></div>`; return; }
  const c1 = S.fact ? S.fact.liste.filter(f => f.col === '01') : [], c2 = S.fact ? S.fact.liste.filter(f => f.col === '02') : [];
  $('bF').textContent = (c1.length + c2.length) || '';
  m.innerHTML = ({ accueil: ecranAccueil, factures: ecranFactures, devis: ecranDevis, chantiers: ecranChantiers, mails: () => '<div id="mz"><p class="sub">Chargement…</p></div>', reglages: () => ecranReglages(false) }[S.vue] || ecranAccueil)();
}
const ech = f => { const cl = S.D.clients[f.clientId]; return plusJours(f.date, cl ? +cl.delai || 0 : 0); };
function ecranAccueil() {
  if (!S.fact) return '<p class="sub">Chargement…</p>';
  const L = S.fact.liste, c1 = L.filter(f => f.col === '01'), c2 = L.filter(f => f.col === '02'), c3 = L.filter(f => f.col === '03');
  const att = S.devis.filter(d => !d.signe), sum = a => a.reduce((s, x) => s + (x.total || 0), 0);
  const ret = c2.filter(f => f.clientId && ech(f) < AUJ());
  const t = [...c1.map(f => ['r', `Envoyer ${f.ref}`, `${f.client}${f.total ? ' · ' + eur(f.total) : ''}`]),
    ...c2.map(f => { const r = f.clientId && ech(f) < AUJ(); return [r ? 'r' : 'o', r ? `Relancer ${f.ref}` : `Paiement attendu : ${f.ref}`, `${f.client}${f.total ? ' · ' + eur(f.total) : ''}${f.clientId ? ' · échéance ' + dl(ech(f)) : ''}`]; }),
    ...att.map(d => ['y', `Faire signer ${d.ref}`, `${d.client} · ${d.objet}`])];
  const an = new Date().getFullYear(), ca = L.filter(f => f.total && f.date.startsWith(an)), enc = ca.filter(f => f.col === '03');
  return `<h1>Bonjour <em>Nathan</em></h1><div class="sub">${new Date().toLocaleDateString('fr-FR', { weekday: 'long', day: 'numeric', month: 'long' })}</div>
  <div class="kpis">
    <button class="k" data-v="devis"><div class="l"><span class="dot y"></span>Devis à signer</div><div class="v">${att.length}</div><div class="d">${att.length ? eur(sum(att)) : 'Tout est signé'}</div></button>
    <button class="k" data-v="factures"><div class="l"><span class="dot ${c1.length ? 'r' : 'g'}"></span>À envoyer</div><div class="v">${c1.length}</div><div class="d">${eur(sum(c1))}</div></button>
    <button class="k" data-v="factures"><div class="l"><span class="dot ${c2.length ? 'o' : 'g'}"></span>À encaisser</div><div class="v">${c2.length}</div><div class="d">${eur(sum(c2))}${ret.length ? ` · ${ret.length} en retard` : ''}</div></button>
    <button class="k" data-v="factures"><div class="l"><span class="dot g"></span>CA ${an}</div><div class="v" style="font-size:30px;margin:14px 0 6px">${eur(sum(ca))}</div><div class="d">dont ${eur(sum(enc))} encaissés</div></button>
  </div>
  <h2>À faire</h2><div class="list">${t.length ? t.map(([c, a, b]) => `<div class="it"><span class="dot ${c}"></span><div><b>${esc(a)}</b><small>${esc(b)}</small></div></div>`).join('') : '<div class="it"><span class="dot g"></span><b>Tout est à jour</b></div>'}</div>
  <h2>Microsoft To Do</h2><div id="tz">${zoneTodo()}</div>`;
}
function zoneTodo() {
  if (!compte('cP')) return `<div class="empty">Connectez votre compte pro pour voir vos tâches et vos mails.<br><br><button class="btn g" data-con="cP">Connecter le compte pro</button></div>`;
  if (!S.todo) return '<p class="sub">Chargement…</p>';
  if (S.todo.erreur) return `<p class="sub">${esc(S.todo.erreur)}</p>`;
  const T = S.todo, f = T.f || '', nb = id => T.taches.filter(x => x.lid === id && !x._f).length;
  const ligne = (x, i) => { const d = x.dueDateTime && x.dueDateTime.dateTime.slice(0, 10); return `<div class="it ${x._f ? 'done' : ''}"><button class="ck" data-t="${i}" aria-label="Cocher"></button><div><b>${esc(x.title)}</b>${d ? `<small>${d < AUJ() ? 'en retard, ' : ''}${dl(d)}</small>` : ''}</div></div>`; };
  const chips = T.listes.length > 1 ? `<div class="chips"><button class="${f ? '' : 'on'}" data-tl="">Toutes (${T.taches.filter(x => !x._f).length})</button>${T.listes.map(l => `<button class="${f === l.id ? 'on' : ''}" data-tl="${l.id}">${esc(l.displayName)} (${nb(l.id)})</button>`).join('')}</div>` : '';
  const groupes = T.listes.filter(l => !f || l.id === f).map(l => { const it = T.taches.map((x, i) => [x, i]).filter(([x]) => x.lid === l.id);
    return it.length || f ? `<div class="sec"><h3>${esc(l.displayName)}</h3><span>${nb(l.id)}</span></div><div class="list">${it.length ? it.map(([x, i]) => ligne(x, i)).join('') : '<div class="it"><span class="dot g"></span><b>Aucune tâche en cours</b></div>'}</div>` : ''; }).join('');
  return `${chips}${groupes || '<div class="list"><div class="it"><span class="dot g"></span><b>Aucune tâche en cours</b></div></div>'}
  ${T.listes.length ? `<form id="addT" class="addt"><select id="ntl">${T.listes.map(l => `<option value="${l.id}" ${l.id === (f || T.listes[0].id) ? 'selected' : ''}>${esc(l.displayName)}</option>`).join('')}</select><div class="row"><input id="nt" placeholder="Nouvelle tâche…"><button class="btn g">+</button></div></form>` : ''}`;
}
// Listes To Do affichées : celles qui commencent par « Archeus » ou « SAB » (comme sur le PC), jamais Perso.
const listeVoulue = n => /^\s*(archeus|sab)\b/i.test(n);
async function chargerTodo() {
  try {
    const lists = (await g('cP', 'GET', '/me/todo/lists?$top=100')).value;
    const ch = lists.filter(l => listeVoulue(l.displayName)).sort((a, b) => a.displayName.localeCompare(b.displayName, 'fr')), taches = [];
    const res = await Promise.all(ch.map(l => g('cP', 'GET', `/me/todo/lists/${l.id}/tasks?$top=100&$filter=${encodeURIComponent("status ne 'completed'")}`)));
    res.forEach((r, k) => r.value.forEach(x => taches.push({ ...x, liste: ch[k].displayName, lid: ch[k].id })));
    taches.sort((a, b) => ((a.dueDateTime || {}).dateTime || '9').localeCompare((b.dueDateTime || {}).dateTime || '9'));
    const f = S.todo && S.todo.f && ch.some(l => l.id === S.todo.f) ? S.todo.f : '';
    S.todo = { listes: ch, taches, f };
  } catch (e) { S.todo = { erreur: e.message, listes: [], taches: [] }; }
  if ($('tz')) $('tz').innerHTML = zoneTodo();
}
function ecranFactures() {
  if (!S.fact) return '<p class="sub">Chargement…</p>';
  const cols = [['01', 'r', 'Prêtes à envoyer'], ['02', 'o', 'Envoyées'], ['03', 'g', 'Payées']];
  return `<h1>Factures</h1><div class="sub">Les créations de factures se font sur le PC (génération du PDF).</div>` + cols.map(([n, c, t]) => { const it = S.fact.liste.filter(f => f.col === n);
    return `<div class="sec"><h2>${n} · ${t}</h2><span>${it.length}</span></div>${it.length ? it.map(f => { const e = n === '02' && f.clientId ? ech(f) : null;
      return `<div class="card bord-${c}"><div class="ref">${esc(f.ref)}</div><b style="font-weight:500">${esc(f.objet)}</b><div class="sub" style="margin:2px 0 0">${esc(f.client)}${f.total ? ' · ' + eur(f.total) : ''}${e ? ` · <span style="${e < AUJ() ? 'color:var(--red)' : ''}">échéance ${dl(e)}</span>` : ''}</div>
      <div class="acts"><a class="btn" href="${esc(f.url)}" target="_blank" rel="noopener">Ouvrir</a>${n === '01' ? `<button class="btn g w" data-env="${f.id}">Envoyer par mail</button><button class="btn" data-mv="${f.id}" data-to="02">Envoyée</button>` : n === '02' ? `<button class="btn g w" data-mv="${f.id}" data-to="03">Marquer payée</button>` : ''}</div></div>`; }).join('') : '<div class="empty">Aucune facture</div>'}`; }).join('');
}
function ecranDevis() {
  if (!S.devis) return '<p class="sub">Chargement…</p>';
  return `<h1>Devis</h1><div class="list">${S.devis.map(d => `<a class="it" href="${esc(d.signe || d.url || '#')}" target="_blank" rel="noopener" style="text-decoration:none"><div><div class="ref">${esc(d.ref)}</div><b>${esc(d.objet)}</b><small>${esc(d.client)}${d.total ? ` · ${eur(d.fact)} facturés sur ${eur(d.total)}` : ''}</small></div><div class="r">${d.total ? eur(d.total) + '<br>' : ''}${d.signe ? '<span class="pill g">Signé</span>' : '<span class="pill o">En attente</span>'}</div></a>`).join('')}</div>`;
}
function ecranChantiers() {
  if (!S.ch) return '<p class="sub">Chargement…</p>';
  return `<h1>Chantiers</h1><div class="list">${S.ch.map(c => { const m = c.name.match(/^(.*?)_(.*)_(\d{2})-(\d{2})$/);
    return `<button class="it" data-ch="${c.id}"><div><b>${esc(m ? m[2] : c.name)}</b><small>${esc(m ? `${m[1]} · ${MOIS[+m[4] - 1]} 20${m[3]}` : '')}</small></div><div class="r">›</div></button>`; }).join('')}</div>`;
}
async function ouvrirChantier(id) {
  const c = S.ch.find(x => x.id === id); sheet(`<h2>${esc(c.name)}</h2><p class="sub">Chargement…</p>`);
  try { const ds = (await g('cF', 'GET', `/me/drive/items/${id}/children?$top=100&$select=id,name,folder,webUrl`)).value.filter(x => x.folder).sort((a, b) => a.name.localeCompare(b.name));
    sheet(`<h2>${esc(c.name)}</h2><div class="list">${ds.map(d => `<a class="it" href="${esc(d.webUrl)}" target="_blank" rel="noopener" style="text-decoration:none"><b style="font-weight:400">${esc(d.name.replace('_', ' '))}</b><span class="r" style="color:var(--mute)">${d.folder.childCount}</span></a>`).join('')}</div>
      <div class="acts"><a class="btn g w" href="${esc(c.webUrl)}" target="_blank" rel="noopener">Ouvrir dans OneDrive</a><button class="btn" data-close="1">Fermer</button></div>`);
  } catch (e) { erreur(e); }
}
async function deplacer(id, to) {
  const f = S.fact.liste.find(x => x.id === id), d = S.fact.dossiers[to]; if (!f || !d) return;
  try { await g('cF', 'PATCH', `/me/drive/items/${id}`, { parentReference: { id: d.id } });
    if (to === '03' && f.ref.startsWith('ARC-')) { const D = await lireJson('Administratif/GESTION/Archeus-donnees.json'); if (D) { D.paiements = D.paiements || {}; D.paiements[f.ref] = AUJ(); await ecrireJson('Administratif/GESTION/Archeus-donnees.json', D); } }
    toast(`${f.ref} rangée dans ${d.name.replace(/\s*\(\d+\)$/, '')}`); await charger(); } catch (e) { erreur(e); }
}
function formEnvoyer(id) {
  if (!compte('cP')) { toast('Connectez d\'abord le compte pro (Accueil)', true); return; }
  const f = S.fact.liste.find(x => x.id === id), cl = f.clientId ? S.D.clients[f.clientId] : null;
  sheet(`<h2>Envoyer ${esc(f.ref)}</h2><form id="fEnv"><label>À<input id="eTo" type="email" required value="${esc(cl && cl.email || '')}"></label><label>Objet<input id="eSub" value="${esc('Facture ' + f.ref + ' · Archeus')}"></label>
    <label>Message<textarea id="eB">${esc(`Bonjour,\n\nVeuillez trouver ci-joint la facture ${f.ref}${f.total ? ` d'un montant de ${eur(f.total)}` : ''}.\n\nBien cordialement,\nNathan Martin\nArcheus`)}</textarea></label>
    <p class="sub">📎 ${esc(f.nom)}</p><div class="acts"><button type="button" class="btn" data-close="1">Annuler</button><button class="btn g w">Envoyer</button></div></form>`);
  $('fEnv').onsubmit = async e => { e.preventDefault(); const b = e.submitter; b.disabled = true; b.textContent = 'Envoi…';
    try { const r = await fetch(`https://graph.microsoft.com/v1.0/me/drive/items/${id}/content`, { headers: { Authorization: 'Bearer ' + await jeton('cF') } });
      const buf = new Uint8Array(await r.arrayBuffer()); let bin = ''; for (let i = 0; i < buf.length; i += 0x8000) bin += String.fromCharCode.apply(null, buf.subarray(i, i + 0x8000));
      await g('cP', 'POST', '/me/sendMail', { message: { subject: $('eSub').value, body: { contentType: 'Text', content: $('eB').value }, toRecipients: $('eTo').value.split(/[;,]\s*/).filter(Boolean).map(a => ({ emailAddress: { address: a } })),
        attachments: [{ '@odata.type': '#microsoft.graph.fileAttachment', name: f.nom, contentType: 'application/pdf', contentBytes: btoa(bin) }] }, saveToSentItems: true });
      fermer(); toast('Facture envoyée'); await deplacer(id, '02');
    } catch (er) { b.disabled = false; b.textContent = 'Réessayer'; erreur(er); } };
}

// ---------- Mails ----------
async function ouvrirMails() {
  const z = $('mz'); if (!z) return;
  if (!compte('cP')) { z.innerHTML = `<h1>Mails</h1>${zoneTodo()}`; return; }
  try {
    if (!S.mail.dossiers.length) { const r = await g('cP', 'GET', '/me/mailFolders?$top=100&$select=id,displayName,unreadItemCount,childFolderCount'); const out = [];
      for (const f of r.value) { out.push(f); if (f.childFolderCount) (await g('cP', 'GET', `/me/mailFolders/${f.id}/childFolders?$top=100&$select=id,displayName,unreadItemCount`)).value.forEach(c => out.push({ ...c, sub: true })); }
      const inbox = await g('cP', 'GET', '/me/mailFolders/inbox?$select=id'); S.mail.inbox = inbox.id;
      out.sort((a, b) => (b.id === inbox.id) - (a.id === inbox.id)); S.mail.dossiers = out; S.mail.dossier = S.mail.dossier || inbox.id;
      const n = (out.find(x => x.id === inbox.id) || {}).unreadItemCount || 0; $('bM').textContent = n || ''; }
    S.mail.liste = (await g('cP', 'GET', `/me/mailFolders/${S.mail.dossier}/messages?$top=40&$select=id,subject,from,receivedDateTime,isRead,bodyPreview,hasAttachments&$orderby=receivedDateTime%20desc`)).value;
    rendreMails();
  } catch (e) { if (!/Redirection/.test(e.message)) z.innerHTML = `<div class="empty">${esc(e.message)}</div>`; }
}
function rendreMails() {
  const z = $('mz'); if (!z) return; const M = S.mail;
  z.innerHTML = `<h1>Mails</h1><div class="chips">${M.dossiers.map(f => `<button class="${f.id === M.dossier ? 'on' : ''}" data-dos="${f.id}">${f.sub ? '› ' : ''}${esc(f.displayName)}${f.unreadItemCount ? ` (${f.unreadItemCount})` : ''}</button>`).join('')}</div>
  <div class="list">${M.liste.length ? M.liste.map(m => `<button class="it" data-mail="${m.id}"><div style="flex:1;overflow:hidden"><b style="${m.isRead ? 'font-weight:400' : ''}">${m.isRead ? '' : '<span class="dot y" style="margin-right:6px"></span>'}${esc(m.from ? m.from.emailAddress.name || m.from.emailAddress.address : '')}</b><small style="color:var(--ink);white-space:nowrap;overflow:hidden;text-overflow:ellipsis">${esc(m.subject || '(sans objet)')}</small><small style="white-space:nowrap;overflow:hidden;text-overflow:ellipsis">${esc(m.bodyPreview || '')}</small></div><div class="r" style="font-size:11px;color:var(--mute)">${m.hasAttachments ? '📎<br>' : ''}${new Date(m.receivedDateTime).toLocaleDateString('fr-FR', { day: 'numeric', month: 'short' })}</div></button>`).join('') : '<div class="empty">Aucun mail</div>'}</div>`;
}
async function lireMail(id) {
  sheet('<p class="sub">Chargement…</p>');
  try { const d = await g('cP', 'GET', `/me/messages/${id}?$select=id,subject,from,toRecipients,receivedDateTime,body,isRead`);
    if (!d.isRead) g('cP', 'PATCH', `/me/messages/${id}`, { isRead: true }).catch(() => {});
    const li = S.mail.liste.find(m => m.id === id); if (li) li.isRead = true;
    sheet(`<h2 style="font-size:22px">${esc(d.subject || '(sans objet)')}</h2><div class="who">${esc(d.from ? `${d.from.emailAddress.name || ''} <${d.from.emailAddress.address}>` : '')} · ${new Date(d.receivedDateTime).toLocaleString('fr-FR', { dateStyle: 'medium', timeStyle: 'short' })}</div>
      <div class="body">${esc(d.body ? d.body.content : '')}</div>
      <label style="margin-top:16px">Ranger dans<select id="mv">${S.mail.dossiers.map(f => `<option value="${f.id}" ${f.id === S.mail.dossier ? 'selected' : ''}>${f.sub ? '— ' : ''}${esc(f.displayName)}</option>`).join('')}</select></label>
      <label>Réponse<textarea id="rep">Bonjour,\n\n\n\nBien cordialement,\nNathan Martin\nArcheus</textarea></label>
      <div class="acts"><button class="btn" data-close="1">Fermer</button><button class="btn g w" data-rep="${id}">Envoyer la réponse</button></div>`);
    $('mv').onchange = async () => { try { await g('cP', 'POST', `/me/messages/${id}/move`, { destinationId: $('mv').value }); fermer(); toast('Mail rangé, aussi dans Outlook'); S.mail.liste = S.mail.liste.filter(m => m.id !== id); rendreMails(); } catch (e) { erreur(e); } };
    rendreMails();
  } catch (e) { erreur(e); }
}

// ---------- Réglages ----------
function ecranReglages(premier) {
  return `<h1>${premier ? 'Bienvenue' : 'Réglages'}</h1>${premier ? '<p class="sub">Une seule fois : collez l\'identifiant de l\'autorisation Microsoft (voir le guide).</p>' : ''}
  <form id="fReg"><label>Identifiant d'application Microsoft (client ID)<input id="rCid" value="${esc(CFG.clientId)}" placeholder="xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx" required></label>
  <label>Dossier Archeus dans OneDrive<input id="rBase" value="${esc(CFG.base)}"></label><button class="btn g">Enregistrer</button></form>
  ${pca ? `<h2>Comptes</h2><div class="list"><div class="it"><div><b>OneDrive</b><small>${esc((compte('cF') || {}).username || 'non connecté')}</small></div><button class="btn r" style="margin-left:auto" data-con="cF">${compte('cF') ? 'Changer' : 'Connecter'}</button></div>
  <div class="it"><div><b>Compte pro (mails, To Do)</b><small>${esc((compte('cP') || {}).username || 'non connecté')}</small></div><button class="btn" style="margin-left:auto" data-con="cP">${compte('cP') ? 'Changer' : 'Connecter'}</button></div></div>` : ''}`;
}

// ---------- Événements ----------
document.addEventListener('click', async e => {
  const b = e.target.closest('[data-v],[data-con],[data-mv],[data-env],[data-ch],[data-close],[data-t],[data-tl],[data-dos],[data-mail],[data-rep]'); if (!b) return;
  const d = b.dataset;
  try {
    if (d.close) fermer();
    else if (d.v) montrer(d.v);
    else if (d.con) connecter(d.con);
    else if (d.mv) { b.disabled = true; deplacer(d.mv, d.to); }
    else if (d.env) formEnvoyer(d.env);
    else if (d.ch) ouvrirChantier(d.ch);
    else if (d.t !== undefined) { const t = S.todo.taches[+d.t]; t._f = !t._f; $('tz').innerHTML = zoneTodo(); await g('cP', 'PATCH', `/me/todo/lists/${t.lid}/tasks/${t.id}`, { status: t._f ? 'completed' : 'notStarted' }); toast(t._f ? 'Tâche terminée' : 'Tâche rouverte'); }
    else if (d.tl !== undefined) { S.todo.f = d.tl; $('tz').innerHTML = zoneTodo(); }
    else if (d.dos) { S.mail.dossier = d.dos; ouvrirMails(); }
    else if (d.mail) lireMail(d.mail);
    else if (d.rep) { b.disabled = true; await g('cP', 'POST', `/me/messages/${d.rep}/reply`, { comment: $('rep').value }); fermer(); toast('Réponse envoyée'); }
  } catch (er) { if (!/Redirection/.test(er.message)) erreur(er); }
});
document.addEventListener('submit', async e => {
  if (e.target.id === 'fReg') { e.preventDefault(); LS.set('clientId', $('rCid').value.trim()); LS.set('base', $('rBase').value.trim().replace(/^\/|\/$/g, '')); location.reload(); }
  if (e.target.id === 'addT') { e.preventDefault(); const v = $('nt').value.trim(); if (!v) return; try { await g('cP', 'POST', `/me/todo/lists/${$('ntl').value || S.todo.listes[0].id}/tasks`, { title: v }); toast('Tâche ajoutée'); chargerTodo(); } catch (er) { erreur(er); } }
});
$('refresh').addEventListener('click', () => { S.mail.dossiers = []; charger().then(() => { if (S.vue === 'mails') ouvrirMails(); }); });

// ---------- Démarrage ----------
if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
(async () => {
  if (CFG.clientId && window.msal) {
    pca = new msal.PublicClientApplication({ auth: { clientId: CFG.clientId, authority: 'https://login.microsoftonline.com/common', redirectUri: location.origin + location.pathname }, cache: { cacheLocation: 'localStorage' } });
    try { await pca.initialize?.(); const r = await pca.handleRedirectPromise(); if (r && r.account && r.state) LS.set(r.state, r.account.homeAccountId); }
    catch (e) { erreur(e); }
  }
  rendre(); charger();
})();
}
