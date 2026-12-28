/* Feuille d'heures SIA – page web (GitHub Pages) – MVR / Claude, déc. 2026
   Connexion : application Entra « OPR SIA » (même identifiant qu'OPR).
   Agenda : lu en direct (Microsoft Graph, autorisation Calendars.Read), rien n'est écrit dans Outlook.
   Données : fichiers JSON dans SharePoint › Documents partagés › 12-Outils de travail › -Feuille d'heures. */
'use strict';
const CFG = {
  clientId: '22e9522c-91ea-4acc-a6f5-cbdc12d2ec32', tenant: '4668ca49-87a6-4c6e-86df-06edd8b9847d',
  host: 'sia91.sharepoint.com', sitePath: '/sites/SIA', libraryUrl: '/Documents%20partages',
  folder: "12-Outils de travail/-Feuille d'heures", annee: 2027, version: '1.1.1'
};
const SC_FILES = ['Files.ReadWrite.All', 'Sites.Read.All', 'User.Read'];
const SC_CAL = ['Calendars.Read'];
const DEF_PERSONNES = [
  { code: 'SBE', nom: 'Simon BEDOUELLE', email: 's.bedouelle@be-sia.com', obj: 24 },
  { code: 'JFA', nom: 'Jean-François AGOSTINI', email: 'j.agostini@be-sia.com', obj: 31 },
  { code: 'MVR', nom: 'Marina VICTOR', email: 'm.victor@be-sia.com', obj: 39 },
  { code: 'NPO', nom: 'Nicolas PAGNO', email: 'n.pagno@be-sia.com', obj: 39 },
  { code: 'FDR', nom: 'Florian DUVERGER', email: 'f.duverger@be-sia.com', obj: 39 },
  { code: 'MLR', nom: 'Marwane LASFAR', email: 'm.lasfar@be-sia.com', obj: 35 },
  { code: 'VDS', nom: 'Valentine DOMINOIS', email: 'v.dominois@be-sia.com', obj: 39 }
];
const CONGES = ['Congés payés', 'Congés sans solde', 'Jours fériés', 'Jour offert', 'Arrêt maladie', 'Absence', 'Formation'];
const DEF_MOTS = { 'Congés payés': 'congé, conges, CP, RTT, vacances', 'Jours fériés': 'férié, ferie', 'Arrêt maladie': 'maladie, arrêt', 'Formation': 'formation', 'Commercial': 'commercial', 'Absence': 'absence, événement familial' };
const JOURS = ['Lundi', 'Mardi', 'Mercredi', 'Jeudi', 'Vendredi'];
const JC = ['Lun', 'Mar', 'Mer', 'Jeu', 'Ven'];

/* ---------------- outils ---------------- */
const $ = s => document.querySelector(s);
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const norm = s => String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
const fh = h => (Math.round(h * 10) / 10).toString().replace('.', ',') + ' h';
const pad = n => String(n).padStart(2, '0');
const iso = d => d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
const parseD = s => { const [y, m, d] = s.slice(0, 10).split('-').map(Number); return new Date(y, m - 1, d); };
const addD = (d, n) => { const x = new Date(d); x.setDate(x.getDate() + n); return x; };
const lundiDe = d => { const x = new Date(d.getFullYear(), d.getMonth(), d.getDate()); const w = (x.getDay() + 6) % 7; return addD(x, -w); };
function semIso(d) { const t = new Date(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate())); const j = t.getUTCDay() || 7; t.setUTCDate(t.getUTCDate() + 4 - j); const y0 = new Date(Date.UTC(t.getUTCFullYear(), 0, 1)); return Math.ceil(((t - y0) / 864e5 + 1) / 7); }
const dFr = d => pad(d.getDate()) + '/' + pad(d.getMonth() + 1);
const uid = () => Math.random().toString(36).slice(2, 10);
function toast(t) { const e = $('#toast'); e.textContent = t; e.hidden = false; clearTimeout(toast.t); toast.t = setTimeout(() => e.hidden = true, 4000); }

/* ---------------- état ---------------- */
const S = {
  msal: null, account: null, calOk: true, calErr: '', drive: null,
  reg: null, moi: null, data: null, lundi: null, events: [], vue: 'semaine', jourVis: 0,
  equipe: null, chargement: false, sauveT: null
};

/* ---------------- connexion Microsoft ---------------- */
async function boot() {
  if (window.__HTEST) { S.msal = window.__HTEST.msal; }
  else {
    if (!/^https:/.test(location.protocol)) return afficherErreur('Ouvre la page à son adresse https://sia-opr.github.io/heures/');
    S.msal = new msal.PublicClientApplication({
      auth: { clientId: CFG.clientId, authority: 'https://login.microsoftonline.com/' + CFG.tenant, redirectUri: location.origin + location.pathname.replace(/index\.html$/, ''), navigateToLoginRequestUrl: false },
      cache: { cacheLocation: 'localStorage' }
    });
    await S.msal.initialize();
  }
  let res = null;
  try { res = await S.msal.handleRedirectPromise(); }
  catch (e) {
    const m = (e.errorMessage || e.message || '');
    if (localStorage.getItem('heures-cal-demande')) { localStorage.setItem('heures-cal-refus', m.slice(0, 300)); }
    else toast('Connexion Microsoft : ' + m.slice(0, 160));
  }
  localStorage.removeItem('heures-cal-demande');
  S.account = (res && res.account) || S.msal.getAllAccounts()[0] || null;
  if (!S.account) return ecranConnexion();
  await demarrer();
}
async function jeton(scopes, interactif) {
  try { return (await S.msal.acquireTokenSilent({ scopes, account: S.account })).accessToken; }
  catch (e) {
    /* jeton silencieux impossible (consentement, session expirée, iframe bloquée « monitor_window_timeout ») : on passe par la page Microsoft, une fois par minute au plus */
    const k = 'heures-redir-' + scopes[0], der = +sessionStorage.getItem(k) || 0;
    /* agenda : la page Microsoft n'est proposée qu'une seule fois d'office ; ensuite seulement par le bouton « Réessayer » */
    if (scopes === SC_CAL && localStorage.getItem('heures-cal-tente')) throw e;
    if (scopes === SC_CAL) localStorage.setItem('heures-cal-tente', '1');
    if (interactif && navigator.onLine && Date.now() - der > 60000) {
      sessionStorage.setItem(k, Date.now());
      if (scopes === SC_CAL) localStorage.setItem('heures-cal-demande', '1');
      await S.msal.acquireTokenRedirect({ scopes, account: S.account });
      await new Promise(() => { });
    }
    throw e;
  }
}
async function gFetch(url, opts = {}, scopes = SC_FILES, essais = 0) {
  const tk = await jeton(scopes, true);
  const f = window.__HTEST ? window.__HTEST.fetch : fetch;
  const r = await f(url.startsWith('http') ? url : 'https://graph.microsoft.com/v1.0' + url, { ...opts, headers: { ...(opts.headers || {}), Authorization: 'Bearer ' + tk } });
  if ((r.status === 429 || r.status === 503) && essais < 4) { await new Promise(ok => setTimeout(ok, (parseInt(r.headers.get('Retry-After')) || 2) * 1000)); return gFetch(url, opts, scopes, essais + 1); }
  return r;
}
async function gJson(url, opts, scopes) { const r = await gFetch(url, opts, scopes); if (r.status === 404) return null; if (!r.ok) throw new Error('Microsoft ' + r.status + ' ' + (await r.text()).slice(0, 160)); return r.status === 204 ? null : r.json(); }

/* ---------------- fichiers SharePoint ---------------- */
const encP = p => p.split('/').filter(Boolean).map(encodeURIComponent).join('/');
async function drive() {
  if (S.drive) return S.drive;
  try { const c = JSON.parse(localStorage.getItem('heures-drive') || 'null'); if (c && c.k === CFG.host + CFG.sitePath) return S.drive = c.id; } catch (e) { }
  const site = await gJson('/sites/' + CFG.host + ':' + CFG.sitePath);
  S.site = site.id;
  const ds = await gJson('/sites/' + site.id + '/drives?$select=id,webUrl,name');
  const lib = CFG.libraryUrl.toLowerCase();
  const d = (ds.value || []).find(x => decodeURIComponent(x.webUrl || '').toLowerCase().endsWith(decodeURIComponent(lib))) || (await gJson('/sites/' + site.id + '/drive'));
  localStorage.setItem('heures-drive', JSON.stringify({ k: CFG.host + CFG.sitePath, id: d.id }));
  return S.drive = d.id;
}
async function lireJson(chemin) {
  const id = await drive();
  const r = await gFetch('/drives/' + id + '/root:/' + encP(CFG.folder + '/' + chemin) + ':/content');
  if (r.status === 404) return null;
  if (!r.ok) throw new Error('Lecture ' + chemin + ' : ' + r.status);
  return r.json();
}
async function ecrireJson(chemin, obj) {
  const id = await drive();
  const r = await gFetch('/drives/' + id + '/root:/' + encP(CFG.folder + '/' + chemin) + ':/content', { method: 'PUT', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(obj) });
  if (!r.ok) throw new Error('Enregistrement ' + chemin + ' : ' + r.status + ' ' + (await r.text()).slice(0, 120));
}

/* ---------------- réglages ---------------- */
function regDefaut() {
  return {
    v: 1, admins: ['MVR'], acces: ['MVR', 'SBE'], personnes: DEF_PERSONNES.map(p => ({ ...p })),
    conges: { lj: 8, v: 7 }, ignorer: ['feuille de temps'], codes: DEF_CODES.slice(), missions: DEF_MISSIONS.slice(),
    motsCles: motsDepart(), affairesAjout: [], maj: null
  };
}
/* mots-clés de départ : nom du client quand il n'a qu'une seule affaire (à compléter dans Réglages) */
function motsDepart() {
  const m = { ...DEF_MOTS }, nb = new Map(), af = DEF_AFFAIRES.filter(a => /^CH\d/.test(a.num));
  const cle = a => norm(a.client).replace(/[^a-z0-9]+/g, ' ').trim();
  for (const a of af) { const k = cle(a); if (k) nb.set(k, (nb.get(k) || 0) + 1); }
  for (const a of af) { const k = cle(a); if (k && k.length >= 3 && nb.get(k) === 1 && !['sia', 'interne', 'commercial'].includes(k)) m[a.num] = k; }
  return m;
}
function affaires() {
  const m = new Map();
  for (const a of DEF_AFFAIRES) m.set(a.num, { ...a });
  for (const a of (S.facturation || [])) m.set(a.num, { ...(m.get(a.num) || {}), ...a });
  for (const a of (S.reg.affairesAjout || [])) m.set(a.num, { ...(m.get(a.num) || {}), ...a });
  return m;
}
function libAff(num) { if (!num) return ''; const a = S.aff.get(num); if (!a) return num; return a.nom && a.nom !== num ? num + ' · ' + a.nom : num; }
const estCode = num => (S.reg.codes || []).includes(num);
const estConge = num => CONGES.includes(num);

/* Affaires de Facturation SIA : liste « SIA Facturation Referentiel » (lecture seule, au mieux) */
async function chargerFacturation() {
  try {
    const c = JSON.parse(localStorage.getItem('heures-fact') || 'null');
    if (c && Date.now() - c.t < 6 * 3600e3) { S.facturation = c.a; return; }
    await drive();
    if (!S.site) { const site = await gJson('/sites/' + CFG.host + ':' + CFG.sitePath); S.site = site.id; }
    const ls = await gJson('/sites/' + S.site + "/lists?$select=id,displayName&$top=200");
    const l = (ls.value || []).find(x => x.displayName === 'SIA Facturation Referentiel');
    if (!l) return;
    let url = '/sites/' + S.site + '/lists/' + l.id + '/items?$expand=fields&$top=500'; const out = [];
    while (url) {
      const r = await gJson(url);
      for (const it of (r.value || [])) for (const v of Object.values(it.fields || {})) {
        if (typeof v !== 'string' || v[0] !== '{') continue;
        try { const o = JSON.parse(v); const a = o && (o.num ? o : (o.data && o.data.num ? o.data : null)); if (a && /^CH/i.test(a.num) && a.statut !== 'archivee') out.push({ num: String(a.num).toUpperCase(), nom: a.designation || '', client: a.client || '' }); } catch (e) { }
      }
      url = r['@odata.nextLink'] || null;
    }
    if (out.length) { S.facturation = out; localStorage.setItem('heures-fact', JSON.stringify({ t: Date.now(), a: out })); }
  } catch (e) { console.warn('Facturation SIA non lue', e); }
}

/* ---------------- démarrage ---------------- */
async function demarrer() {
  rendu('<div class="vide">Connexion à SharePoint…</div>');
  try {
    S.reg = await lireJson('reglages.json');
    const email = norm(S.account.username);
    if (!S.reg) {
      if (!email.startsWith('m.victor')) return afficherErreur("Les réglages n'existent pas encore : MVR doit ouvrir la page une première fois.");
      S.reg = regDefaut(); S.reg.maj = { by: 'MVR', at: new Date().toISOString() };
      await ecrireJson('reglages.json', S.reg);
    }
    S.moi = (S.reg.personnes || []).find(p => norm(p.email) === email) || null;
    if (!S.moi) return afficherErreur('Ton compte (' + esc(S.account.username) + ") n'est pas dans la liste des personnes. Demande à MVR de l'ajouter dans Réglages.");
    await chargerFacturation();
    S.aff = affaires();
    S.data = (await lireJson(CFG.annee + '/' + S.moi.code + '.json')) || { v: 1, code: S.moi.code, nom: S.moi.nom, annee: CFG.annee, sem: {} };
    const auj = new Date();
    let l = lundiDe(auj);
    /* rattrapage du lundi : la semaine précédente non validée s'ouvre d'abord */
    const prec = addD(l, -7);
    if (auj.getDay() === 1 && !(S.data.sem[iso(prec)] || {}).val && addD(prec, 4).getFullYear() >= CFG.annee) l = prec;
    S.lundi = l; S.jourVis = Math.min(4, Math.max(0, (auj.getDay() + 6) % 7));
    S.calErrRefus = localStorage.getItem('heures-cal-refus');
    await chargerSemaine();
  } catch (e) { console.error(e); afficherErreur(esc(e.message)); }
}

/* ---------------- agenda Outlook ---------------- */
async function lireAgenda(lundi) {
  const deb = iso(lundi) + 'T00:00:00', fin = iso(addD(lundi, 5)) + 'T00:00:00';
  let url = '/me/calendarView?startDateTime=' + deb + '&endDateTime=' + fin + '&$top=200&$orderby=start/dateTime&$select=id,subject,start,end,isAllDay,sensitivity,categories,isCancelled';
  const out = [];
  while (url) {
    const r = await gFetch(url, { headers: { Prefer: 'outlook.timezone="Romance Standard Time"' } }, SC_CAL);
    if (!r.ok) throw new Error('Agenda ' + r.status);
    const j = await r.json(); out.push(...(j.value || [])); url = j['@odata.nextLink'] || null;
  }
  return out;
}
function trouverAffaire(titre, cats) {
  const t = String(titre || ''), nt = norm(t);
  for (const c of (cats || [])) { const m = /^CH\s*0*(\d{2,4})$/i.exec(c.trim()); if (m) return 'CH' + m[1].padStart(4, '0'); if (S.aff.has(c.trim())) return c.trim(); }
  let m = /\bCH\s*0*(\d{2,4})\b/i.exec(t); if (m) return 'CH' + m[1].padStart(4, '0');
  m = /^\s*0*(\d{3,4})\b/.exec(t); if (m) { const n = 'CH' + m[1].padStart(4, '0'); if (S.aff.has(n)) return n; }
  /* mots-clés (réglages), puis nom exact d'un code */
  let best = null, lg = 0;
  for (const [num, mots] of Object.entries(S.reg.motsCles || {})) {
    for (const k of String(mots).split(',').map(x => norm(x.trim())).filter(Boolean)) {
      const re = new RegExp('(^|[^a-z0-9])' + k.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '($|[^a-z0-9])');
      if (re.test(nt) && k.length > lg) { best = num; lg = k.length; }
    }
  }
  if (best) return best;
  for (const c of (S.reg.codes || [])) if (nt.includes(norm(c))) return c;
  return null;
}
function construireLignes(evs, sem) {
  const L = [], masques = [], ign = (S.reg.ignorer || []).map(norm).filter(Boolean);
  const l0 = S.lundi;
  for (const e of evs) {
    if (e.isCancelled) continue;
    if (e.sensitivity === 'private') continue;
    const tc = norm((e.subject || '') + ' ' + (e.categories || []).join(' '));
    if (ign.some(k => tc.includes(k))) continue;
    const d0 = new Date(e.start.dateTime.slice(0, 19)), d1 = new Date(e.end.dateTime.slice(0, 19));
    const st = sem.ev[e.id] || {};
    const auto = trouverAffaire(e.subject, e.categories);
    const aff = st.aff || auto || '';
    const verifOutlook = (e.categories || []).some(c => norm(c) === 'verifie');
    const dur = (d1 - d0) / 36e5;
    if (aff === 'x') { masques.push({ id: e.id, titre: e.subject || '(sans titre)', d: d0 }); continue; }
    if (e.isAllDay || dur >= 12) {
      if (!aff || !estConge(aff)) continue;
      for (let i = 0; i < 5; i++) {
        const j = addD(l0, i); if (j < new Date(d0.getFullYear(), d0.getMonth(), d0.getDate()) || j >= d1) continue;
        L.push({ id: e.id + '|' + i, ev: e.id, j: i, d: iso(j), deb: 'Journée entière', titre: e.subject || '', aff, h: i === 4 ? S.reg.conges.v : S.reg.conges.lj, conge: true, ok: true, mis: '' });
      }
      continue;
    }
    const i = Math.round((lundiDe(d0) - l0) / 864e5) === 0 ? (d0.getDay() + 6) % 7 : -1;
    if (i < 0 || i > 4) continue;
    const h = Math.round(dur * 2) / 2;
    if (h <= 0) continue;
    L.push({ id: e.id, ev: e.id, j: i, d: iso(d0), deb: pad(d0.getHours()) + ':' + pad(d0.getMinutes()) + ' – ' + pad(d1.getHours()) + ':' + pad(d1.getMinutes()), t0: d0.getTime(), titre: e.subject || '(sans titre)', aff, auto: !st.aff && !!auto, h, ok: !!st.ok || verifOutlook, okOutlook: verifOutlook, mis: st.mis || '', todo: !aff });
  }
  for (const m of (sem.man || [])) { const d = parseD(m.d); L.push({ id: 'm-' + m.id, man: m.id, j: (d.getDay() + 6) % 7, d: m.d, deb: 'Ajouté à la main', titre: m.com || '', aff: m.aff, h: +m.h, ok: true, mis: m.mis || '' }); }
  L.sort((a, b) => a.j - b.j || (a.man ? 1 : 0) - (b.man ? 1 : 0) || (a.t0 || 0) - (b.t0 || 0));
  return { L, masques };
}
function semData() { const k = iso(S.lundi); return S.data.sem[k] || (S.data.sem[k] = { ev: {}, man: [], val: null }); }
async function chargerSemaine() {
  S.chargement = true; rendu('<div class="vide">Lecture de ton agenda Outlook…</div>');
  S.events = []; S.calErr = ''; S.calKO = false;
  try { S.events = await lireAgenda(S.lundi); localStorage.removeItem('heures-cal-refus'); localStorage.removeItem('heures-cal-tente'); S.calErrRefus = null; }
  catch (e) { console.warn(e); S.calKO = true; S.calErr = "Ton agenda Outlook n'est pas encore accessible (autorisation en attente de l'administrateur, ou refusée). Tu peux ajouter tes heures à la main. <button class='btn s' data-a='cal-retry'>Réessayer l'agenda</button>"; }
  S.chargement = false;
  majInstantane(false);
  afficher();
}

/* instantané de la semaine (lu par l'écran Équipe, l'export Excel et le mail du vendredi) */
function majInstantane(sauver = true) {
  const sem = semData();
  const { L } = construireLignes(S.events, sem);
  let snap = L.filter(x => x.aff).map(x => ({ d: x.d, aff: x.aff, h: x.h, mis: x.mis || '', com: x.titre || '', ok: !!x.ok, src: x.man ? 'main' : (x.conge ? 'conge' : 'outlook') }));
  /* agenda non lu : on garde les lignes Outlook déjà enregistrées, seules les saisies à la main changent */
  if (S.calKO) snap = (sem.lignes || []).filter(x => x.src !== 'main').concat(snap);
  const avant = JSON.stringify([sem.lignes, sem.tot, sem.nTodo]);
  const tot = snap.reduce((s, x) => s + x.h, 0);
  sem.lignes = snap; sem.tot = tot; sem.nTodo = S.calKO ? (sem.nTodo || 0) : L.filter(x => x.todo).length; sem.nOk = L.filter(x => x.ok).length; sem.n = L.length;
  if (sauver || avant !== JSON.stringify([sem.lignes, sem.tot, sem.nTodo])) planifierSauvegarde();
}
function planifierSauvegarde() {
  clearTimeout(S.sauveT);
  S.sauveT = setTimeout(async () => {
    try { S.data.maj = new Date().toISOString(); await ecrireJson(CFG.annee + '/' + S.moi.code + '.json', S.data); }
    catch (e) { toast('Non enregistré : ' + e.message); }
  }, 800);
}

/* ---------------- affichage ---------------- */
function rendu(h) { $('#app').innerHTML = h; }
function afficherErreur(m) { rendu('<div class="carte connexion"><h2 style="color:#C0392B">Impossible d\'ouvrir la feuille d\'heures</h2><p>' + m + '</p></div>'); }
function ecranConnexion() {
  $('#nav').innerHTML = ''; $('#moi').innerHTML = '';
  rendu('<div class="carte connexion"><h2 style="color:#004F9F;font-family:Michroma,sans-serif;font-weight:400">Bienvenue</h2><p>Connecte-toi avec ton compte Microsoft SIA. Ta semaine Outlook s\'affiche directement : tu vérifies, tu complètes, tu valides.</p><p style="font-size:12px;color:#4A5D70">À la première connexion, Microsoft te demande d\'autoriser la lecture de ton agenda : clique sur « Accepter ». Rien n\'est jamais modifié dans Outlook.</p><button class="btn p" data-a="login">Se connecter</button></div>');
}
function navBar() {
  const v = [['semaine', 'Ma semaine']];
  if ((S.reg.acces || []).includes(S.moi.code)) v.push(['equipe', 'Équipe']);
  v.push(['chantier', 'Par chantier'], ['personne', 'Par personne']);
  if ((S.reg.admins || []).includes(S.moi.code)) v.push(['reglages', 'Réglages']);
  $('#nav').innerHTML = v.map(([k, t]) => `<button class="${S.vue === k ? 'on' : ''}" data-a="vue" data-v="${k}">${t}</button>`).join('');
  $('#moi').innerHTML = `<span class="pas">${esc(S.moi.code)} · ${esc(S.moi.nom)}</span><button data-a="logout">Déconnexion</button>`;
}
function afficher() {
  navBar();
  if (S.vue === 'equipe') return vueEquipe();
  if (S.vue === 'reglages') return vueReglages();
  if (S.vue === 'chantier') return vueChantier().catch(e => afficherErreur(esc(e.message)));
  if (S.vue === 'personne') return vuePersonne().catch(e => afficherErreur(esc(e.message)));
  vueSemaine();
}
function optionsAff(sel, avecX) {
  const codes = (S.reg.codes || []).map(c => `<option value="${esc(c)}" ${c === sel ? 'selected' : ''}>${esc(c)}</option>`).join('');
  const aff = [...S.aff.values()].filter(a => !estCode(a.num)).sort((a, b) => b.num.localeCompare(a.num)).map(a => `<option value="${esc(a.num)}" ${a.num === sel ? 'selected' : ''}>${esc(libAff(a.num))}</option>`).join('');
  return `<option value="">Choisir l'affaire…</option>${avecX ? '<option value="x">✕ Ne me concerne pas</option>' : ''}<optgroup label="Hors affaire">${codes}</optgroup><optgroup label="Affaires">${aff}</optgroup>`;
}
function optionsMis(sel) { return `<option value="">Type de mission (facultatif)</option>` + (S.reg.missions || []).map(m => `<option ${m === sel ? 'selected' : ''}>${esc(m)}</option>`).join(''); }
function vueSemaine() {
  const sem = semData();
  const { L, masques } = construireLignes(S.events, sem);
  const tot = S.calKO ? (sem.tot || 0) : L.filter(x => x.aff).reduce((s, x) => s + x.h, 0), obj = +S.moi.obj || 0;
  const nTodo = L.filter(x => x.todo).length, nCk = L.filter(x => !x.man && !x.conge).length, nOk = L.filter(x => !x.man && !x.conge && x.ok).length;
  const w = semIso(S.lundi), ven = addD(S.lundi, 4);
  const auj = iso(new Date());
  let h = '';
  if (S.calErr) h += `<div class="info err">${S.calErr}</div>`;
  if (sem.val) h += `<div class="info ok">✔ Semaine validée le ${new Date(sem.val.at).toLocaleDateString('fr-FR')} à ${new Date(sem.val.at).toLocaleTimeString('fr-FR', { hour: '2-digit', minute: '2-digit' })}. Tu peux encore corriger : elle sera revalidée.</div>`;
  else if (lundiDe(new Date()) > S.lundi) h += `<div class="info warn">Cette semaine n'est pas encore validée.</div>`;
  h += `<div class="barre">
    <div class="carte sem"><button class="fl" data-a="sem" data-d="-7" aria-label="Semaine précédente">‹</button><div class="t"><b>Semaine ${pad(w)}</b><span>du ${dFr(S.lundi)} au ${dFr(ven)}/${ven.getFullYear()}</span></div><button class="fl" data-a="sem" data-d="7" aria-label="Semaine suivante">›</button></div>
    <div class="carte kpi"><small>Total semaine</small><b>${fh(tot)}</b> <span style="color:#4A5D70">/ ${obj} h</span></div>
    <div class="carte kpi ${tot < obj ? 'orange' : 'vert'}"><small>${tot < obj ? 'Il manque' : 'Objectif'}</small><b>${tot < obj ? fh(obj - tot) : 'atteint'}</b></div>
    ${nTodo ? `<div class="carte kpi orange"><small>RDV à compléter</small><b>${nTodo}</b></div>` : ''}
    <div class="carte kpi ${nOk === nCk ? 'vert' : ''}"><small>Vérifiés</small><b>${nOk} / ${nCk}</b></div>
    <div class="actions"><button class="btn" data-a="ajout">+ Ajouter des heures</button><button class="btn p" data-a="valider">✔ Valider la semaine</button></div>
  </div>`;
  h += `<div class="onglets-j">${JC.map((j, i) => { const t = L.filter(x => x.j === i && x.aff).reduce((s, x) => s + x.h, 0); return `<button class="${i === S.jourVis ? 'on' : ''}" data-a="jour" data-j="${i}">${j}<br><small>${fh(t)}</small></button>`; }).join('')}</div>`;
  h += '<div class="jours">';
  for (let i = 0; i < 5; i++) {
    const d = addD(S.lundi, i), items = L.filter(x => x.j === i), t = items.filter(x => x.aff).reduce((s, x) => s + x.h, 0);
    h += `<section class="carte jour ${i === S.jourVis ? 'vis' : ''}"><div class="tete"><span>${JOURS[i]} ${d.getDate()}${iso(d) === auj ? ' · aujourd\'hui' : ''}</span><span>${fh(t)}</span></div><div class="corps">`;
    if (!items.length) h += '<div style="color:#8296A8;font-size:13px;padding:6px">Aucun rendez-vous</div>';
    for (const x of items) {
      const cl = x.man ? 'man' : x.conge ? 'conge' : x.todo ? 'todo' : x.ok ? 'ok' : '';
      h += `<div class="ev ${cl}">`;
      if (!x.man && !x.conge) h += `<button class="ck" data-a="ck" data-id="${esc(x.ev)}" aria-label="${x.ok ? 'Vérifié' : 'Marquer comme vérifié'}" ${x.okOutlook ? 'disabled title="Catégorie Vérifié dans Outlook"' : ''}>${x.ok ? '✓' : ''}</button>`;
      h += `<div class="c"><div class="h"><span>${esc(x.deb)}</span><b>${fh(x.h)}</b></div><div class="ti">${esc(x.titre || (x.man ? '' : '(sans titre)'))}</div>`;
      if (x.todo) h += `<span class="chip">Sans affaire : ne compte pas</span><select class="aff" data-a="aff" data-id="${esc(x.ev)}" aria-label="Choisir l'affaire">${optionsAff('', true)}</select>`;
      else h += `<span class="chip" title="${esc(libAff(x.aff))}">${esc(libAff(x.aff))}${x.auto && !/^CH/.test(x.aff) ? '' : ''}</span>`;
      if (!x.conge && !x.todo) h += `<select data-a="mis" data-id="${esc(x.man ? 'm:' + x.man : x.ev)}" aria-label="Type de mission">${optionsMis(x.mis)}</select>`;
      if (!x.man && !x.conge && !x.todo) h += `<button class="lien" data-a="chg" data-id="${esc(x.ev)}">Changer l'affaire</button>`;
      if (x.man) h += `<button class="lien" data-a="suppr" data-id="${esc(x.man)}">Supprimer</button>`;
      h += `</div></div>`;
    }
    h += '</div></section>';
  }
  h += '</div>';
  if (masques.length) h += `<details class="masques"><summary>${masques.length} rendez-vous « ne me concerne pas » (non comptés)</summary>${masques.map(m => `<div style="padding:4px 0">${dFr(m.d)} · ${esc(m.titre)} <button class="lien" style="background:none;border:none;color:#004F9F;text-decoration:underline" data-a="remettre" data-id="${esc(m.id)}">remettre</button></div>`).join('')}</details>`;
  h += `<div class="legende"><span><i style="background:#96C11F"></i>Vérifié</span><span><i style="background:#E9F4FB;border:1px solid #B5D3EA"></i>Rendez-vous Outlook</span><span><i style="background:#FFF3E3;border:1px solid #F5C98E"></i>Sans affaire : ne compte pas</span><span><i style="background:#EEF6DF;border:1px dashed #B9D77A"></i>Ajouté à la main</span><span><i style="background:#EEF1F4;border:1px solid #B8C2CC"></i>Congé / absence journée entière</span><span style="margin-left:auto">Rendez-vous Privé jamais affichés · rien n'est modifié dans Outlook</span></div>`;
  rendu(h);
}

/* ---------------- actions ---------------- */
document.addEventListener('click', async ev => {
  const b = ev.target.closest('[data-a]'); if (!b || b.tagName === 'SELECT' || b.tagName === 'INPUT') return;
  const a = b.dataset.a;
  if (a === 'login') return S.msal.loginRedirect({ scopes: SC_FILES, prompt: 'select_account' });
  if (a === 'logout') { localStorage.removeItem('heures-drive'); return S.msal.logoutRedirect({ account: S.account }); }
  if (a === 'vue') { S.vue = b.dataset.v; if (S.vue === 'equipe') S.equipe = null; return afficher(); }
  if (a === 'sem') { S.lundi = addD(S.lundi, +b.dataset.d); S.jourVis = 0; return chargerSemaine(); }
  if (a === 'jour') { S.jourVis = +b.dataset.j; return vueSemaine(); }
  const sem = semData();
  if (a === 'ck') { const st = sem.ev[b.dataset.id] || (sem.ev[b.dataset.id] = {}); st.ok = !st.ok; majInstantane(true); return vueSemaine(); }
  if (a === 'chg') { const st = sem.ev[b.dataset.id] || (sem.ev[b.dataset.id] = {}); return choisirAffaire(st); }
  if (a === 'remettre') { const st = sem.ev[b.dataset.id]; if (st) delete st.aff; majInstantane(true); return vueSemaine(); }
  if (a === 'suppr') { sem.man = sem.man.filter(m => m.id !== b.dataset.id); majInstantane(true); return vueSemaine(); }
  if (a === 'ajout') return fenetreAjout();
  if (a === 'valider') { majInstantane(false); if (sem.nTodo) { if (!confirm(sem.nTodo + ' rendez-vous sans affaire ne seront pas comptés. Valider quand même ?')) return; } sem.val = { at: new Date().toISOString() }; majInstantane(true); toast('Semaine ' + semIso(S.lundi) + ' validée : ' + fh(sem.tot)); return vueSemaine(); }
  if (a === 'export') return exporterExcel();
  if (a === 'cal-retry') { localStorage.removeItem('heures-cal-tente'); localStorage.removeItem('heures-cal-refus'); sessionStorage.removeItem('heures-redir-' + SC_CAL[0]); localStorage.setItem('heures-cal-demande', '1'); return S.msal.acquireTokenRedirect({ scopes: SC_CAL, account: S.account }); }
  if (a === 'eq-sem') { S.eqLundi = addD(S.eqLundi, +b.dataset.d); S.equipe = null; return vueEquipe(); }
  if (a === 'reg-save') return sauverReglages();
  if (a === 'eq-ouvrir') { S.eqOuvert = S.eqOuvert === b.dataset.v ? null : b.dataset.v; return vueEquipe(); }
  if (a === 'recharger') { S.equipe = null; return S.vue === 'chantier' ? vueChantier(true) : vuePersonne(true); }
  if (a === 'ch-mode') { S.ch.mode = b.dataset.v; return vueChantier(); }
  if (a === 'ch-ouvrir') { S.vue = 'chantier'; S.ch = S.ch || { per: 'annee', mois: new Date().getMonth() }; S.ch.mode = 'une'; S.ch.aff = b.dataset.v; navBar(); return vueChantier(); }
  if (a === 'ch-per') { S.ch.per = b.dataset.v; return vueChantier(); }
  if (a === 'pe-per') { S.pe.per = b.dataset.v; return vuePersonne(); }
  if (a === 'pe-qui') { S.pe.qui = b.dataset.v; return vuePersonne(); }
  if (a === 'fermer') return fermerModal();
});
document.addEventListener('change', ev => {
  const s = ev.target; if (!s.dataset || !s.dataset.a) return;
  const da = s.dataset.a;
  if (/^(ch|pe)-(mois|s1|s2)$/.test(da)) { const o = da[0] === 'c' ? S.ch : S.pe; o[da.slice(3)] = s.value; return da[0] === 'c' ? vueChantier() : vuePersonne(); }
  const sem = S.data && semData();
  if (s.dataset.a === 'aff') { const st = sem.ev[s.dataset.id] || (sem.ev[s.dataset.id] = {}); if (!s.value) return; st.aff = s.value; majInstantane(true); vueSemaine(); }
  if (s.dataset.a === 'mis') {
    const id = s.dataset.id;
    if (id.startsWith('m:')) { const m = sem.man.find(x => x.id === id.slice(2)); if (m) m.mis = s.value; }
    else { const st = sem.ev[id] || (sem.ev[id] = {}); st.mis = s.value; }
    majInstantane(true);
  }
});
function fermerModal() { $('#modal').hidden = true; $('#modal').innerHTML = ''; }
function choisirAffaire(st) {
  $('#modal').innerHTML = `<div class="boite"><h2>Changer l'affaire</h2><label for="f-aff">Affaire (n°, nom, client ou code)</label>${champAff('f-aff', st.aff || '', true)}<div class="bas"><button class="btn s" data-a="fermer">Annuler</button><button class="btn p s" id="f-ok">Enregistrer</button></div></div>`;
  $('#modal').hidden = false; suivreAff('f-aff');
  $('#f-ok').onclick = () => { const v = lireAff($('#f-aff').value); if (v === null) return toast('Affaire non trouvée'); if (v) st.aff = v; else delete st.aff; fermerModal(); majInstantane(true); vueSemaine(); };
}

/* champ affaire avec recherche : « 210 », « CH210 », « CH0210 », un nom, un client ou un code (Interne, Congés payés…) */
function champAff(id, sel, avecX) {
  const opts = (avecX ? ['✕ Ne me concerne pas'] : []).concat((S.reg.codes || []), [...S.aff.values()].filter(a => !estCode(a.num)).sort((a, b) => b.num.localeCompare(a.num)).map(a => libAff(a.num)));
  return `<input id="${id}" list="${id}-l" autocomplete="off" placeholder="ex. 210, CH0210, ONERA, Interne" value="${esc(sel ? (sel === 'x' ? '✕ Ne me concerne pas' : libAff(sel)) : '')}"><datalist id="${id}-l">${opts.map(o => `<option value="${esc(o)}"></option>`).join('')}</datalist><div class="note" id="${id}-v"></div>`;
}
function lireAff(v) {
  v = String(v || '').trim(); if (!v) return '';
  if (/^✕/.test(v)) return 'x';
  let m = /^(?:CH)?\s*0*(\d{1,4})\b/i.exec(v);
  if (m) { const n = 'CH' + m[1].padStart(4, '0'); return S.aff.has(n) ? n : null; }
  const nv = norm(v);
  for (const c of (S.reg.codes || [])) if (norm(c) === nv) return c;
  const t = [...S.aff.values()].filter(a => norm(a.num + ' ' + a.nom + ' ' + a.client).includes(nv));
  return t.length === 1 ? t[0].num : (t.find(a => norm(libAff(a.num)) === nv) || {}).num || null;
}
function suivreAff(id) {
  const i = $('#' + id), o = $('#' + id + '-v');
  i.oninput = () => { const a = lireAff(i.value); o.textContent = !i.value.trim() ? '' : a === null ? 'Affaire non trouvée' : a === 'x' ? 'Ne me concerne pas' : '→ ' + libAff(a); o.style.color = a === null ? '#C0392B' : '#3D5E0A'; };
  i.onfocus = () => i.select();
}
function fenetreAjout() {
  const jours = JOURS.map((j, i) => `<option value="${iso(addD(S.lundi, i))}" ${i === S.jourVis ? 'selected' : ''}>${j} ${dFr(addD(S.lundi, i))}</option>`).join('');
  $('#modal').innerHTML = `<div class="boite"><h2>Ajouter des heures</h2>
    <label for="f-d">Jour</label><select id="f-d">${jours}</select>
    <label for="f-aff">Affaire (n°, nom, client ou code)</label>${champAff('f-aff', '', false)}
    <label for="f-h">Heures</label><input id="f-h" type="number" min="0.5" max="12" step="0.5" value="1" inputmode="decimal">
    <label for="f-mis">Type de mission (facultatif)</label><select id="f-mis">${optionsMis('')}</select>
    <label for="f-com">Commentaire</label><input id="f-com" type="text" placeholder="ex. calculs CTA">
    <div class="bas"><button class="btn s" data-a="fermer">Annuler</button><button class="btn p s" id="f-ok">Ajouter</button></div></div>`;
  $('#modal').hidden = false; suivreAff('f-aff'); $('#f-aff').focus();
  $('#f-ok').onclick = () => {
    const aff = lireAff($('#f-aff').value), h = Math.round(parseFloat(String($('#f-h').value).replace(',', '.')) * 2) / 2;
    if (!aff || aff === 'x') return toast(aff === null ? "Affaire non trouvée : tape le n° (ex. 210) ou choisis dans la liste" : "Choisis l'affaire"); if (!(h > 0)) return toast('Indique les heures');
    semData().man.push({ id: uid(), d: $('#f-d').value, aff, h, mis: $('#f-mis').value, com: $('#f-com').value.trim() });
    S.jourVis = Math.max(0, JOURS.findIndex((j, i) => iso(addD(S.lundi, i)) === $('#f-d').value));
    fermerModal(); majInstantane(true); vueSemaine();
  };
}

/* ---------------- équipe ---------------- */
async function chargerTous() {
  const out = {};
  await Promise.all((S.reg.personnes || []).map(async p => { try { out[p.code] = (p.code === S.moi.code ? S.data : await lireJson(CFG.annee + '/' + p.code + '.json')) || null; } catch (e) { out[p.code] = null; } }));
  return out;
}
async function vueEquipe() {
  if (!(S.reg.acces || []).includes(S.moi.code)) { S.vue = 'semaine'; return afficher(); }
  S.eqLundi = S.eqLundi || S.lundi;
  if (!S.equipe) { rendu('<div class="vide">Lecture des feuilles d\'heures de l\'équipe…</div>'); S.equipe = await chargerTous(); }
  const k = iso(S.eqLundi), w = semIso(S.eqLundi), ven = addD(S.eqLundi, 4);
  let h = `<div class="barre"><div class="carte sem"><button class="fl" data-a="eq-sem" data-d="-7" aria-label="Semaine précédente">‹</button><div class="t"><b>Semaine ${pad(w)}</b><span>du ${dFr(S.eqLundi)} au ${dFr(ven)}/${ven.getFullYear()}</span></div><button class="fl" data-a="eq-sem" data-d="7" aria-label="Semaine suivante">›</button></div>
    <div class="actions"><button class="btn v" data-a="export">⤓ Extraire en Excel (${CFG.annee})</button></div></div>
    <div class="carte bloc"><h2>Où en est chacun</h2><p class="s">Heures comptées (rendez-vous avec affaire + ajouts à la main) / objectif hebdomadaire. Clic sur une personne pour voir ce qu'elle a rempli.</p>
    <table class="t"><thead><tr><th>Personne</th><th class="cache-m">Heures / objectif</th><th>Total</th><th>État</th><th class="cache-m">Sans affaire</th><th class="cache-m">Dernière mise à jour</th></tr></thead><tbody>`;
  for (const p of S.reg.personnes) {
    const d = S.equipe[p.code], s = d && d.sem && d.sem[k];
    const tot = s ? (s.tot || 0) : 0, obj = +p.obj || 0, pc = obj ? Math.min(100, Math.round(tot / obj * 100)) : 0;
    const etat = !s ? ['Pas ouverte', 'e-rien'] : s.val ? ['Validée', 'e-ok'] : (s.nTodo || tot < obj) ? ['À compléter', 'e-todo'] : ['En cours', 'e-cours'];
    const col = etat[1] === 'e-ok' ? '#96C11F' : etat[1] === 'e-todo' ? '#E8912D' : '#009FE3';
    const ouvert = S.eqOuvert === p.code;
    h += `<tr class="cliq ${ouvert ? 'ouv' : ''}" data-a="eq-ouvrir" data-v="${esc(p.code)}"><td><span class="fl2">${ouvert ? '▾' : '▸'}</span> <b>${esc(p.code)}</b> <span class="cache-m" style="color:#4A5D70">${esc(p.nom)}</span></td><td class="cache-m"><div class="prog"><i style="width:${pc}%;background:${col}"></i></div></td><td><b>${fh(tot)}</b> / ${obj} h</td><td><span class="etat ${etat[1]}">${etat[0]}</span></td><td class="cache-m">${s && s.nTodo ? s.nTodo : '–'}</td><td class="cache-m" style="font-size:12px;color:#4A5D70">${d && d.maj ? new Date(d.maj).toLocaleString('fr-FR', { dateStyle: 'short', timeStyle: 'short' }) : '–'}</td></tr>`;
    if (ouvert) h += `<tr class="detail"><td colspan="6">${detailSemaine(d, k)}</td></tr>`;
  }
  h += `</tbody></table></div>`;
  rendu(h);
}

/* ---------------- export Excel au format du classeur 2026 ---------------- */
async function exporterExcel() {
  toast('Préparation du fichier Excel…');
  const tous = await chargerTous();
  const wb = new ExcelJS.Workbook(); wb.creator = 'Feuille d\'heures SIA';
  const B = 'FF004F9F', BC = 'FFE9F4FB', V = 'FF96C11F', F = { name: 'Arial', size: 10 };
  const entete = (ws, titre, sous) => {
    ws.getCell('B2').value = titre; ws.getCell('B2').font = { name: 'Arial', size: 14, bold: true, color: { argb: B } };
    if (sous) { ws.getCell('B3').value = sous; ws.getCell('B3').font = { ...F, color: { argb: 'FF4A5D70' } }; }
  };
  const ligneTitre = (row) => row.eachCell(c => { c.font = { ...F, bold: true, color: { argb: 'FFFFFFFF' } }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: B } }; c.alignment = { vertical: 'middle' }; });
  const semaines = []; { let l = lundiDe(new Date(CFG.annee, 0, 1)); while (l.getFullYear() <= CFG.annee) { semaines.push(l); l = addD(l, 7); } }
  /* lignes de tous */
  const toutes = [];
  for (const p of S.reg.personnes) { const d = tous[p.code]; if (!d) continue; for (const [k, s] of Object.entries(d.sem || {})) for (const x of (s.lignes || [])) { if (!x.aff || x.aff === 'x') continue; const dt = parseD(x.d); if (dt.getFullYear() !== CFG.annee) continue; toutes.push({ ...x, p: p.code, dt }); } }
  toutes.sort((a, b) => a.dt - b.dt);
  /* Accueil */
  const acc = wb.addWorksheet('Accueil', { views: [{ showGridLines: false }] });
  entete(acc, 'Feuilles d\'heures · ' + CFG.annee, 'REMPLISSAGE ' + CFG.annee + ' — heures saisies par semaine (extrait le ' + new Date().toLocaleDateString('fr-FR') + ')');
  const rA = acc.getRow(5); rA.getCell(2).value = 'Personne'; rA.getCell(3).value = 'Objectif'; semaines.forEach((l, i) => rA.getCell(4 + i).value = 'S' + semIso(l)); ligneTitre(rA);
  S.reg.personnes.forEach((p, n) => {
    const r = acc.getRow(6 + n); r.getCell(2).value = p.code; r.getCell(2).font = { ...F, bold: true }; r.getCell(3).value = +p.obj || 0;
    semaines.forEach((l, i) => { const k = iso(l), t = toutes.filter(x => x.p === p.code && iso(lundiDe(x.dt)) === k).reduce((s2, x) => s2 + x.h, 0); const c = r.getCell(4 + i); c.value = t; c.font = F;
      const part = l.getFullYear() < CFG.annee; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: !t ? 'FFF1F3F5' : (t >= (+p.obj || 0) || part) ? 'FFDDEDBF' : 'FFFCE3C2' } }; c.alignment = { horizontal: 'center' }; });
  });
  acc.getColumn(2).width = 12; acc.getColumn(3).width = 9; for (let i = 0; i < semaines.length; i++) acc.getColumn(4 + i).width = 5.5;
  acc.getCell('B' + (8 + S.reg.personnes.length)).value = 'Vert : objectif atteint · Orange : incomplet · Gris : rien de saisi.'; acc.getCell('B' + (8 + S.reg.personnes.length)).font = { ...F, italic: true, color: { argb: 'FF4A5D70' } };
  /* Par chantier */
  const pc = wb.addWorksheet('Par chantier', { views: [{ showGridLines: false, state: 'frozen', ySplit: 5 }] });
  entete(pc, 'Par chantier', 'Heures par affaire et par personne · ' + CFG.annee);
  const mois = ['janv', 'févr', 'mars', 'avr', 'mai', 'juin', 'juil', 'août', 'sept', 'oct', 'nov', 'déc'];
  const cols = ['Affaire', 'Projet (client)', ...S.reg.personnes.map(p => p.code), 'Total', '% (affaires)', ...mois];
  const rP = pc.getRow(5); cols.forEach((c, i) => rP.getCell(2 + i).value = c); ligneTitre(rP);
  const parAff = new Map();
  for (const x of toutes) { const o = parAff.get(x.aff) || { p: {}, m: Array(12).fill(0), t: 0 }; o.p[x.p] = (o.p[x.p] || 0) + x.h; o.m[x.dt.getMonth()] += x.h; o.t += x.h; parAff.set(x.aff, o); }
  const totAffX = [...parAff.entries()].filter(([k]) => estAffaire(k)).reduce((x, [, o]) => x + o.t, 0);
  let rr = 6;
  for (const [num, o] of [...parAff.entries()].sort((a, b) => (estCode(a[0]) - estCode(b[0])) || a[0].localeCompare(b[0]))) {
    const a = S.aff.get(num) || { num, nom: '', client: '' }; const r = pc.getRow(rr++);
    r.getCell(2).value = libAff(num); r.getCell(3).value = a.nom ? a.nom + (a.client ? '  (' + a.client + ')' : '') : '';
    S.reg.personnes.forEach((p, i) => { r.getCell(4 + i).value = o.p[p.code] || null; });
    const n = S.reg.personnes.length; r.getCell(4 + n).value = o.t; r.getCell(4 + n).font = { ...F, bold: true }; r.getCell(5 + n).value = estAffaire(num) && totAffX ? o.t / totAffX : null; r.getCell(5 + n).numFmt = '0%';
    o.m.forEach((v, i) => r.getCell(6 + n + i).value = v || null);
    r.eachCell(c => { if (!c.font || !c.font.bold) c.font = F; }); if ((rr % 2) === 0) r.eachCell(c => c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BC } });
  }
  pc.getColumn(2).width = 40; pc.getColumn(3).width = 40; for (let i = 4; i < 6 + S.reg.personnes.length + 12; i++) pc.getColumn(i).width = 7.5; pc.getColumn(5 + S.reg.personnes.length).width = 10;
  /* un onglet par personne */
  for (const p of S.reg.personnes) {
    const ws = wb.addWorksheet(p.code, { views: [{ showGridLines: false, state: 'frozen', ySplit: 6 }] });
    entete(ws, p.code + ' · ' + p.nom, "Feuille d'heures " + CFG.annee + ' · objectif ' + (p.obj || 0) + ' h / semaine');
    const lig = toutes.filter(x => x.p === p.code);
    ws.getCell('B4').value = 'Cumul ' + CFG.annee + ' : ' + fh(lig.reduce((s, x) => s + x.h, 0)); ws.getCell('B4').font = { ...F, bold: true };
    const r0 = ws.getRow(6); ['Date', 'Jour', 'Sem.', 'Affaire', 'Projet (client)', 'Type de mission', 'Heures', 'Commentaire / détail', 'Vérifié', 'Source'].forEach((c, i) => r0.getCell(2 + i).value = c); ligneTitre(r0);
    let r = 7, prevW = null;
    for (const x of lig) {
      const a = S.aff.get(x.aff) || {}; const row = ws.getRow(r++);
      row.getCell(2).value = new Date(Date.UTC(x.dt.getFullYear(), x.dt.getMonth(), x.dt.getDate())); row.getCell(2).numFmt = 'dd/mm/yyyy';
      row.getCell(3).value = JC[(x.dt.getDay() + 6) % 7] + ' ' + dFr(x.dt); row.getCell(4).value = semIso(x.dt);
      row.getCell(5).value = libAff(x.aff); row.getCell(6).value = a.nom ? a.nom + (a.client ? '  (' + a.client + ')' : '') : '';
      row.getCell(7).value = x.mis || null; row.getCell(8).value = x.h; row.getCell(8).numFmt = '0.0';
      row.getCell(9).value = x.com || null; row.getCell(10).value = x.ok ? 'oui' : ''; row.getCell(11).value = x.src === 'main' ? 'Ajout à la main' : x.src === 'conge' ? 'Congé (journée entière)' : 'Outlook';
      row.eachCell(c => c.font = F);
      const w = semIso(x.dt); if (prevW !== null && w !== prevW) row.eachCell(c => c.border = { top: { style: 'thin', color: { argb: 'FFB5D3EA' } } }); prevW = w;
    }
    [12, 11, 6, 34, 36, 22, 8, 40, 8, 20].forEach((wd, i) => ws.getColumn(2 + i).width = wd);
    ws.autoFilter = { from: { row: 6, column: 2 }, to: { row: 6, column: 11 } };
  }
  const buf = await wb.xlsx.writeBuffer();
  const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const u = URL.createObjectURL(blob), a = document.createElement('a');
  a.href = u; a.download = 'Feuilles heures SIA ' + CFG.annee + ' (extrait ' + iso(new Date()) + ').xlsx'; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(u), 5000);
  toast('Fichier Excel téléchargé');
}

/* ---------------- réglages (admin) ---------------- */
function vueReglages() {
  if (!(S.reg.admins || []).includes(S.moi.code)) { S.vue = 'semaine'; return afficher(); }
  const R = S.reg;
  let h = `<div class="barre"><div style="font-family:Michroma,sans-serif;color:#004F9F;font-size:16px">Réglages ${CFG.annee}</div><div class="actions"><button class="btn p" data-a="reg-save">Enregistrer les réglages</button></div></div><div class="grille">`;
  h += `<div class="carte bloc"><h2>Personnes et objectifs</h2><p class="s">Objectif en heures par semaine. L'adresse e-mail relie le compte Microsoft à la personne.</p><table class="t"><thead><tr><th>Code</th><th>Nom</th><th>E-mail</th><th>h / sem.</th></tr></thead><tbody>`;
  R.personnes.forEach((p, i) => { h += `<tr><td><b>${esc(p.code)}</b></td><td><input type="text" data-r="p-nom-${i}" value="${esc(p.nom)}"></td><td><input type="text" data-r="p-mail-${i}" value="${esc(p.email)}"></td><td style="width:80px"><input type="number" step="0.5" data-r="p-obj-${i}" value="${esc(p.obj)}"></td></tr>`; });
  h += `</tbody></table>
    <p class="s" style="margin-top:12px">Congés en journée entière (h / jour)</p><div style="display:flex;gap:10px"><label style="flex:1;font-size:12px">Lun.–jeu.<input type="number" step="0.5" data-r="c-lj" value="${R.conges.lj}"></label><label style="flex:1;font-size:12px">Vendredi<input type="number" step="0.5" data-r="c-v" value="${R.conges.v}"></label></div>
    <p class="s" style="margin-top:12px">Accès à l'écran Équipe et à l'export (codes séparés par des virgules)</p><input type="text" data-r="acces" value="${esc(R.acces.join(', '))}">
    <p class="s" style="margin-top:12px">Rendez-vous à ignorer (texte du titre ou catégorie, séparés par des virgules ; Privé toujours ignoré)</p><input type="text" data-r="ignorer" value="${esc(R.ignorer.join(', '))}"></div>`;
  h += `<div class="carte bloc"><h2>Affaires et mots-clés</h2><p class="s">${S.facturation ? S.facturation.length + ' affaires lues dans Facturation SIA + ' : ''}liste du classeur 2026. Mots-clés séparés par des virgules : un rendez-vous dont le titre contient le mot est rangé dans l'affaire.</p>
    <input type="text" id="r-filtre" placeholder="Rechercher une affaire…" style="margin-bottom:8px"><div class="liste-aff" id="r-liste">`;
  const tout = [...S.aff.values()].sort((a, b) => (estCode(b.num) - estCode(a.num)) || b.num.localeCompare(a.num));
  for (const a of tout) h += `<div class="l" data-f="${esc(norm(a.num + ' ' + a.nom + ' ' + a.client))}"><b>${esc(a.num)}</b> <span>· ${esc(a.nom)}${a.client ? ' (' + esc(a.client) + ')' : ''}</span><input type="text" data-k="${esc(a.num)}" value="${esc((R.motsCles || {})[a.num] || '')}" placeholder="mots-clés"></div>`;
  h += `</div><p class="s" style="margin-top:10px">Ajouter une affaire absente (n° · nom · client)</p><div style="display:flex;gap:6px"><input type="text" id="r-num" placeholder="CH0365" style="width:90px"><input type="text" id="r-nom" placeholder="Nom du projet"><input type="text" id="r-cli" placeholder="Client"></div></div>`;
  h += `<div class="carte bloc"><h2>Codes hors affaire</h2><p class="s">Un par ligne.</p><textarea data-r="codes">${esc(R.codes.join('\n'))}</textarea>
    <h2 style="margin-top:16px">Types de mission</h2><p class="s">Un par ligne (facultatif dans la saisie).</p><textarea data-r="missions" style="height:200px">${esc(R.missions.join('\n'))}</textarea>
    <p class="s" style="margin-top:14px">Dernière modification : ${R.maj ? esc(R.maj.by) + ', ' + new Date(R.maj.at).toLocaleString('fr-FR', { dateStyle: 'short', timeStyle: 'short' }) : '–'} · version de la page ${CFG.version}</p></div></div>`;
  rendu(h);
  $('#r-filtre').oninput = e => { const q = norm(e.target.value); document.querySelectorAll('#r-liste .l').forEach(d => d.style.display = !q || d.dataset.f.includes(q) ? '' : 'none'); };
}
async function sauverReglages() {
  const R = JSON.parse(JSON.stringify(S.reg)), v = k => { const e = document.querySelector(`[data-r="${k}"]`); return e ? e.value : ''; };
  R.personnes.forEach((p, i) => { p.nom = v('p-nom-' + i).trim() || p.nom; p.email = v('p-mail-' + i).trim(); p.obj = parseFloat(String(v('p-obj-' + i)).replace(',', '.')) || 0; });
  R.conges = { lj: parseFloat(v('c-lj')) || 8, v: parseFloat(v('c-v')) || 7 };
  R.acces = v('acces').split(',').map(x => x.trim().toUpperCase()).filter(Boolean);
  R.ignorer = v('ignorer').split(',').map(x => x.trim()).filter(Boolean);
  R.codes = v('codes').split('\n').map(x => x.trim()).filter(Boolean);
  R.missions = v('missions').split('\n').map(x => x.trim()).filter(Boolean);
  R.motsCles = {}; document.querySelectorAll('[data-k]').forEach(e => { if (e.value.trim()) R.motsCles[e.dataset.k] = e.value.trim(); });
  const num = ($('#r-num').value || '').trim().toUpperCase();
  if (num) { R.affairesAjout = (R.affairesAjout || []).filter(a => a.num !== num).concat([{ num, nom: $('#r-nom').value.trim(), client: $('#r-cli').value.trim() }]); }
  if (!R.acces.includes('MVR')) R.acces.unshift('MVR');
  R.maj = { by: S.moi.code, at: new Date().toISOString() };
  try {
    const actuel = await lireJson('reglages.json');
    if (actuel && actuel.maj && S.reg.maj && actuel.maj.at !== S.reg.maj.at) { if (!confirm('Les réglages ont été modifiés ailleurs depuis l\'ouverture de la page. Écraser quand même ?')) return; }
    await ecrireJson('reglages.json', R); S.reg = R; S.aff = affaires(); S.moi = R.personnes.find(p => p.code === S.moi.code) || S.moi;
    toast('Réglages enregistrés'); afficher();
  } catch (e) { toast('Erreur : ' + e.message); }
}

/* ---------------- récaps : Par chantier / Par personne (tout le monde) ---------------- */
const COUL = { SBE: '#2F6FD6', JFA: '#9A6F0A', MVR: '#3E9A4F', NPO: '#7E4CC9', FDR: '#C9651A', MLR: '#1F8A8A', VDS: '#C23F80' };
const coul = c => COUL[c] || '#004F9F';
const MOIS = ['janv', 'févr', 'mars', 'avr', 'mai', 'juin', 'juil', 'août', 'sept', 'oct', 'nov', 'déc'];
const fN = h => h ? (Math.round(h * 10) / 10).toString().replace('.', ',') : '–';
const estAffaire = num => /^CH\d/i.test(num || '');
async function donneesAnnee(forcer) {
  if (!S.tous || forcer) { rendu('<div class="vide">Lecture des feuilles d\'heures de l\'équipe…</div>'); S.tous = await chargerTous(); S.tousAt = Date.now(); }
  const L = [];
  for (const p of S.reg.personnes) { const d = S.tous[p.code]; if (!d) continue; for (const s of Object.values(d.sem || {})) for (const x of (s.lignes || [])) { if (!x.aff || x.aff === 'x') continue; const dt = parseD(x.d); if (dt.getFullYear() !== CFG.annee) continue; L.push({ ...x, p: p.code, dt, w: semIso(dt), m: dt.getMonth() }); } }
  return L;
}
function semainesAnnee() { const out = []; let l = lundiDe(new Date(CFG.annee, 0, 1)); while (l.getFullYear() <= CFG.annee) { const w = semIso(l); out.push({ l, w }); l = addD(l, 7); } return out; }
function barre(pc, col) { return `<div class="prog"><i style="width:${Math.max(0, Math.min(100, pc))}%;background:${col}"></i></div>`; }
function kpis(items) { return `<div class="kpis">${items.map(([t, v, c]) => `<div class="carte kpi2 ${c || ''}"><small>${t}</small><b>${v}</b></div>`).join('')}</div>`; }
function choixPeriode(P, pre) {
  const mm = MOIS.map((m, i) => `<option value="${i}" ${+P.mois === i ? 'selected' : ''}>${m}</option>`).join('');
  return `<div class="per"><b>Période</b>
    ${['annee', 'mois', 'sem'].map(k => `<button class="pill ${P.per === k ? 'on' : ''}" data-a="${pre}-per" data-v="${k}">${{ annee: 'Année ' + CFG.annee, mois: 'Mois', sem: 'Semaines' }[k]}</button>`).join('')}
    ${P.per === 'mois' ? `<select data-a="${pre}-mois" aria-label="Mois">${mm}</select>` : ''}
    ${P.per === 'sem' ? `<label>de S<input type="number" min="1" max="53" data-a="${pre}-s1" value="${P.s1 || ''}"></label><label>à S<input type="number" min="1" max="53" data-a="${pre}-s2" value="${P.s2 || ''}"></label>` : ''}
    <button class="btn s" data-a="recharger" style="margin-left:auto">↻ Actualiser</button></div>`;
}
function dansPeriode(x, P) {
  if (P.per === 'mois') return x.m === +P.mois;
  if (P.per === 'sem') { const a = +P.s1 || 1, b = +P.s2 || 53; return x.w >= Math.min(a, b) && x.w <= Math.max(a, b) && !(x.w >= 52 && x.m === 0); }
  return true;
}
function nbSemPeriode(P) {
  const auj = new Date(); let n = 0;
  for (const { l } of semainesAnnee()) {
    const ven = addD(l, 4); if (l > auj) break;
    const x = { w: semIso(l), m: (l.getFullYear() < CFG.annee ? ven : l).getMonth() };
    if (dansPeriode(x, P)) n++;
  }
  return n;
}

/* ---- Par chantier ---- */
async function vueChantier(forcer) {
  const L = await donneesAnnee(forcer);
  const C = S.ch || (S.ch = { mode: 'une', aff: '', per: 'annee', mois: new Date().getMonth(), s1: '', s2: '' });
  let h = `<div class="barre"><button class="pill grand ${C.mode === 'une' ? 'on' : ''}" data-a="ch-mode" data-v="une">Une affaire</button><button class="pill grand ${C.mode === 'toutes' ? 'on' : ''}" data-a="ch-mode" data-v="toutes">Toutes les affaires (cumul)</button></div>`;
  if (C.mode === 'toutes') {
    const Lp = L.filter(x => dansPeriode(x, C)); const M = new Map();
    for (const x of Lp) { const o = M.get(x.aff) || { p: {}, t: 0 }; o.p[x.p] = (o.p[x.p] || 0) + x.h; o.t += x.h; M.set(x.aff, o); }
    const totAff = [...M.entries()].filter(([k]) => estAffaire(k)).reduce((s, [, o]) => s + o.t, 0);
    const lignes = [...M.entries()].sort((a, b) => (estAffaire(b[0]) - estAffaire(a[0])) || b[1].t - a[1].t);
    const maxT = Math.max(1, ...lignes.map(([, o]) => o.t));
    h += choixPeriode(C, 'ch') + `<div class="carte tab-scroll"><table class="t cumul"><thead><tr><th>Affaire</th>${S.reg.personnes.map(p => `<th class="c">${p.code}</th>`).join('')}<th class="c">Total</th><th class="c">%</th><th style="min-width:140px"></th></tr></thead><tbody>`;
    let trait = false;
    for (const [num, o] of lignes) {
      const aff = estAffaire(num);
      if (!aff && !trait) { trait = true; h += `<tr class="sep"><td colspan="${S.reg.personnes.length + 4}">Hors affaire (non compté dans le %)</td></tr>`; }
      h += `<tr class="${aff ? 'cliq' : 'gris'}" ${aff ? `data-a="ch-ouvrir" data-v="${esc(num)}"` : ''}><td><b>${esc(libAff(num))}</b></td>${S.reg.personnes.map(p => `<td class="c">${fN(o.p[p.code])}</td>`).join('')}<td class="c"><b>${fN(o.t)} h</b></td><td class="c">${aff && totAff ? Math.round(o.t / totAff * 100) + ' %' : ''}</td><td>${barre(o.t / maxT * 100, aff ? '#009FE3' : '#B8C2CC')}</td></tr>`;
    }
    if (!lignes.length) h += `<tr><td colspan="${S.reg.personnes.length + 4}" style="color:#4A5D70">Aucune heure sur cette période.</td></tr>`;
    h += `</tbody></table></div><p class="note">Clic sur une affaire pour son détail. Heures comptées à partir du 01/01/${CFG.annee}.</p>`;
    return rendu(h);
  }
  /* une affaire */
  const avecH = new Map(); for (const x of L) avecH.set(x.aff, (avecH.get(x.aff) || 0) + x.h);
  const opts = [...S.aff.values()].filter(a => estAffaire(a.num)).sort((a, b) => (avecH.get(b.num) || 0) - (avecH.get(a.num) || 0) || b.num.localeCompare(a.num));
  if (!C.aff) C.aff = (opts[0] || {}).num || '';
  const a = S.aff.get(C.aff) || { num: C.aff };
  h += `<div class="carte bloc"><label class="lab" for="ch-aff">Affaire (tape un n°, un nom ou un client)</label>
    <input id="ch-aff" list="ch-liste" class="gros" value="${esc(libAff(C.aff))}" autocomplete="off"><datalist id="ch-liste">${opts.map(o => `<option value="${esc(libAff(o.num))}">${esc(o.client || '')}${avecH.get(o.num) ? ' · ' + fN(avecH.get(o.num)) + ' h' : ''}</option>`).join('')}</datalist>
    <div class="infos"><div><small>Client</small><b>${esc(a.client || '–')}</b></div><div><small>Référent</small><b>${esc(a.ref || '–')}</b></div><div><small>Entreprise</small><b>${esc(a.ent || '–')}</b></div><div><small>Facturation</small><b>${esc(a.fact || '–')}</b></div></div></div>`;
  h += choixPeriode(C, 'ch');
  const La = L.filter(x => x.aff === C.aff), Lp = La.filter(x => dansPeriode(x, C));
  const tP = Lp.reduce((s, x) => s + x.h, 0), tA = La.reduce((s, x) => s + x.h, 0);
  const parP = {}; Lp.forEach(x => parP[x.p] = (parP[x.p] || 0) + x.h);
  const parM = {}; Lp.forEach(x => { const k = x.mis || 'Non renseigné'; parM[k] = (parM[k] || 0) + x.h; });
  h += kpis([['Heures sur la période', fN(tP) + ' h'], ['Soit en jours (7,8 h)', fN(Math.round(tP / 7.8 * 10) / 10) + ' j'], ['Personnes impliquées', Object.keys(parP).length], ['Heures sur l\'année', fN(tA) + ' h']]);
  const maxP = Math.max(1, ...Object.values(parP)), maxM = Math.max(1, ...Object.values(parM));
  h += `<div class="deux"><div class="carte bloc"><h2>Par personne <small>(période choisie)</small></h2><div class="lignes">${S.reg.personnes.map(p => `<div class="lg"><span class="tag" style="background:${coul(p.code)}">${p.code}</span><b>${fN(parP[p.code])}</b><span class="pc">${parP[p.code] && tP ? Math.round(parP[p.code] / tP * 100) + ' %' : '–'}</span>${barre((parP[p.code] || 0) / maxP * 100, coul(p.code))}</div>`).join('')}</div></div>
    <div class="carte bloc"><h2 style="color:#0E7C8C">Par type de mission <small>(période choisie)</small></h2><div class="lignes">${Object.entries(parM).sort((x, y) => y[1] - x[1]).map(([m, v]) => `<div class="lg m"><span>${esc(m)}</span><b>${fN(v)} h</b>${barre(v / maxM * 100, '#129BAF')}</div>`).join('') || '<p class="note">Aucune heure.</p>'}</div></div></div>`;
  /* détail par semaine */
  const sems = semainesAnnee(); const auj = semIso(new Date());
  const cell = (p, w) => La.filter(x => (!p || x.p === p) && x.w === w && !(w >= 52 && x.m === 0)).reduce((s, x) => s + x.h, 0);
  const hors = w => !dansPeriode({ w, m: -1 }, C.per === 'mois' ? { per: 'annee' } : C) || (C.per === 'mois' && !La.some(x => x.w === w && x.m === +C.mois) && !sems.some(s => s.w === w && (s.l.getMonth() === +C.mois || addD(s.l, 4).getMonth() === +C.mois)));
  h += `<div class="carte bloc tab-scroll"><h2>Détail par semaine <small>pour la facturation · grisé = hors période choisie</small></h2><table class="t sgrille"><thead><tr><th></th>${sems.map(s => `<th class="c ${hors(s.w) ? 'hp' : ''}">S${s.w}</th>`).join('')}<th class="c">Total</th></tr></thead><tbody>`;
  for (const p of S.reg.personnes.concat([{ code: '' }])) {
    const tot = p.code ? Lp.filter(x => x.p === p.code).reduce((s, x) => s + x.h, 0) : tP;
    h += `<tr class="${p.code ? '' : 'tot'}"><th>${p.code || 'Total'}</th>${sems.map(s => { const v = cell(p.code, s.w); return `<td class="c ${hors(s.w) ? 'hp' : v ? 'v' : ''}">${v ? fN(v) : '·'}</td>`; }).join('')}<td class="c"><b>${fN(tot)}</b></td></tr>`;
  }
  h += `</tbody></table></div>`;
  /* par mois */
  h += `<div class="carte bloc tab-scroll"><h2>Détail par mois <small>(toute l'année)</small></h2><table class="t sgrille"><thead><tr><th></th>${MOIS.map(m => `<th class="c">${m}</th>`).join('')}<th class="c">Total</th></tr></thead><tbody>`;
  for (const p of S.reg.personnes.concat([{ code: '' }])) {
    const Lx = La.filter(x => !p.code || x.p === p.code);
    h += `<tr class="${p.code ? '' : 'tot'}"><th>${p.code || 'Total'}</th>${MOIS.map((m, i) => { const v = Lx.filter(x => x.m === i).reduce((s, x) => s + x.h, 0); return `<td class="c ${v ? 'v' : ''}">${v ? fN(v) : '·'}</td>`; }).join('')}<td class="c"><b>${fN(Lx.reduce((s, x) => s + x.h, 0))}</b></td></tr>`;
  }
  h += `</tbody></table></div>`;
  rendu(h);
  const inp = $('#ch-aff');
  inp.onchange = () => { const v = inp.value.trim(); const m = /^(CH\s*\d+)/i.exec(v); const num = m ? 'CH' + m[1].replace(/\D/g, '').padStart(4, '0') : ([...S.aff.values()].find(o => norm(o.nom + ' ' + o.client).includes(norm(v))) || {}).num; if (num && S.aff.has(num)) { C.aff = num; vueChantier(); } else toast('Affaire introuvable'); };
  inp.onfocus = () => inp.select();
}

/* ---- Par personne ---- */
async function vuePersonne(forcer) {
  const L = await donneesAnnee(forcer);
  const P = S.pe || (S.pe = { qui: S.moi.code, per: 'annee', mois: new Date().getMonth(), s1: '', s2: '' });
  const pers = S.reg.personnes.find(p => p.code === P.qui) || S.moi;
  let h = `<div class="carte bloc per"><b>Personne</b>${S.reg.personnes.map(p => `<button class="pill" style="border-color:${coul(p.code)};${p.code === P.qui ? `background:${coul(p.code)};color:#fff` : `color:${coul(p.code)}`}" data-a="pe-qui" data-v="${p.code}">${p.code}</button>`).join('')}</div>`;
  h += choixPeriode(P, 'pe');
  const Lq = L.filter(x => x.p === P.qui), Lp = Lq.filter(x => dansPeriode(x, P));
  const tot = Lp.reduce((s, x) => s + x.h, 0), tAff = Lp.filter(x => estAffaire(x.aff)).reduce((s, x) => s + x.h, 0);
  const obj = (+pers.obj || 0) * nbSemPeriode(P), ec = Math.round((tot - obj) * 10) / 10;
  h += kpis([['Heures saisies', fN(tot) + ' h'], ['Objectif sur la période', fN(obj) + ' h', ''], ['Écart', (ec > 0 ? '+' : '') + (ec ? fN(ec) : '0') + ' h', ec < 0 ? 'orange' : 'vert'], ['Temps sur affaires', tot ? Math.round(tAff / tot * 100) + ' %' : '–', 'vert']]);
  const parA = {}; Lp.forEach(x => parA[x.aff] = (parA[x.aff] || 0) + x.h);
  const ent = Object.entries(parA).sort((a, b) => b[1] - a[1]), maxA = Math.max(1, ...ent.map(e => e[1]));
  const ligneA = ([num, v], gris) => `<div class="lg a ${gris ? '' : 'cliq'}" ${gris ? '' : `data-a="ch-ouvrir" data-v="${esc(num)}"`}><span>${esc(libAff(num))}</span><b>${fN(v)} h</b><span class="pc">${tot ? Math.round(v / tot * 100) + ' %' : ''}</span>${barre(v / maxA * 100, gris ? '#B8C2CC' : coul(P.qui))}</div>`;
  const parMis = {}; Lp.forEach(x => { const k = x.mis || 'Non renseigné'; parMis[k] = (parMis[k] || 0) + x.h; });
  const maxMi = Math.max(1, ...Object.values(parMis));
  const parMois = MOIS.map((m, i) => Lq.filter(x => x.m === i).reduce((s, x) => s + x.h, 0));
  const objMois = MOIS.map((m, i) => (+pers.obj || 0) * nbSemPeriode({ per: 'mois', mois: i }));
  const maxMo = Math.max(1, ...parMois, ...objMois);
  h += `<div class="deux"><div class="carte bloc"><h2>Par affaire</h2><div class="lignes">${ent.filter(e => estAffaire(e[0])).map(e => ligneA(e, false)).join('') || '<p class="note">Aucune heure sur affaire.</p>'}</div>
      <h2 style="margin-top:14px;font-size:14px;color:#4A5D70">Hors affaire</h2><div class="lignes">${ent.filter(e => !estAffaire(e[0])).map(e => ligneA(e, true)).join('') || '<p class="note">–</p>'}</div></div>
    <div><div class="carte bloc"><h2>Par mois <small>heures saisies · trait = objectif</small></h2><div class="histo">${parMois.map((v, i) => `<div class="col"><small>${v ? fN(v) : ''}</small><div class="bar" style="height:${Math.round(v / maxMo * 120)}px;background:${v ? coul(P.qui) : 'transparent'}"></div><div class="obj" style="bottom:${Math.round(objMois[i] / maxMo * 120) + 18}px;${objMois[i] ? '' : 'display:none'}"></div><span>${MOIS[i]}</span></div>`).join('')}</div></div>
    <div class="carte bloc" style="margin-top:14px"><h2 style="color:#0E7C8C">Par type de mission</h2><div class="lignes">${Object.entries(parMis).sort((a, b) => b[1] - a[1]).map(([m, v]) => `<div class="lg m"><span>${esc(m)}</span><b>${fN(v)} h</b>${barre(v / maxMi * 100, '#129BAF')}</div>`).join('') || '<p class="note">Aucune heure.</p>'}</div></div></div></div>
    <p class="note">Objectif = ${pers.obj || 0} h × semaines écoulées de la période. Heures comptées à partir du 01/01/${CFG.annee}. Clic sur une affaire → Par chantier.</p>`;
  rendu(h);
}

/* ---- détail d'une personne dans Équipe ---- */
function detailSemaine(d, k) {
  const s = d && d.sem && d.sem[k];
  if (!s || !(s.lignes || []).length) return '<div class="det vide2">Rien de rempli cette semaine.</div>';
  const l0 = parseD(k);
  return `<div class="det">${JOURS.map((j, i) => { const iso0 = iso(addD(l0, i)); const ls = s.lignes.filter(x => x.d === iso0); const t = ls.reduce((a, x) => a + x.h, 0);
    return `<div><div class="dj"><span>${JC[i]} ${addD(l0, i).getDate()}</span><b>${fh(t)}</b></div>${ls.map(x => `<div class="dl ${x.src === 'conge' ? 'conge' : x.src === 'main' ? 'man' : x.ok ? 'ok' : ''}"><div><b>${esc(estAffaire(x.aff) ? x.aff : x.aff)}</b><b>${fh(x.h)}</b></div><span>${esc(x.com || '')}${x.mis ? ' · ' + esc(x.mis) : ''}${x.src === 'main' ? ' · ajout à la main' : ''}</span></div>`).join('') || '<div class="dl vide2">–</div>'}</div>`; }).join('')}</div>${s.nTodo ? `<div class="note" style="color:#8A4B00">${s.nTodo} rendez-vous sans affaire (non comptés)</div>` : ''}`;
}

boot().catch(e => { console.error(e); afficherErreur(esc(e.message || e)); });
