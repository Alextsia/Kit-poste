/* KIT Cahier de poste — données partagées entre tablettes (SharePoint via Microsoft Graph).
   Sans connexion SharePoint, l'appli marche en « mode démo » : tout reste sur la tablette.
   Listes SharePoint (créées par le bouton « Préparer SharePoint » de l'écran de configuration) :
   - KIT_Saisies   : le journal de tout ce qui est saisi (une ligne = une pesée, un arrêt, une campagne…)
   - KIT_Etat      : l'état en direct (campagne et arrêt en cours par ligne, poste en cours par équipe)
   - KIT_Campagnes : le référentiel des campagnes autorisées (Ligne / Matiere / Granulo / Actif)
   - KIT_Config    : réglages (code administrateur) */
(function(){
const CONFIG = {
  clientId: "b6ef393c-14b3-4776-b770-de622bb7cffa",
  tenant: "18653e51-33ba-4252-ab24-0270cfd68c35",
  host: "cyclaman.sharepoint.com",
  sitePath: "/sites/KitProduction",
  // toujours …/Kit-poste/ (avec la barre finale), même si l'adresse a été tapée sans
  redirect: location.origin + (/\.[a-z]+$/i.test(location.pathname) ? location.pathname.replace(/[^/]*$/, "") : location.pathname.replace(/\/?$/, "/")),
  scopes: ["Sites.ReadWrite.All", "User.Read"],
  // Planning de production (lu tel quel, jamais modifié)
  planning: { lien: "https://cyclaman.sharepoint.com/:x:/r/sites/Production/_layouts/15/Doc.aspx?sourcedoc=%7B5B696BD8-F99F-4EBB-91DB-EAB17B99D5EF%7D&file=Planning%20prod%202026.xlsx&action=default&mobileredirect=true",
              sitePath: "/sites/Production", fichier: "Planning prod 2026.xlsx", feuille: "Planning L3L5Auto A valider" }
};
const L_SAISIES = "KIT_Saisies", L_ETAT = "KIT_Etat", L_CAMP = "KIT_Campagnes", L_CONFIG = "KIT_Config";
const TEXTES = ["DatePoste","Poste","Equipe","CE","Ligne","Campagne","Matiere","Granulo","Passage","Sur","Alveole","Heure","HeureFin","Flux","Benne","Cause","Engin","Conducteur","Resultat","Tablette","Supprime","Groupe","Cle","Expression"];
const NOMBRES = ["Poids"];
const LONGS = ["Description","Points","Donnees"];
const COLONNES = {
  [L_SAISIES]: [...TEXTES.map(n => ({name:n, text:{}})), ...NOMBRES.map(n => ({name:n, number:{decimalPlaces:"automatic"}})), ...LONGS.map(n => ({name:n, text:{allowMultipleLines:true, linesForEditing:6}}))],
  [L_ETAT]: [{name:"Valeur", text:{allowMultipleLines:true}}],
  [L_CAMP]: [{name:"Matiere", text:{}}, {name:"Granulo", text:{}}, {name:"Actif", text:{}}, {name:"Sortants", text:{allowMultipleLines:true}}, {name:"Entrants", text:{allowMultipleLines:true}}],
  [L_CONFIG]: [{name:"Valeur", text:{allowMultipleLines:true}}]
};

/* ---------- mémoire locale ---------- */
const mem = {};
const PFX = window.KIT_PREFIXE || "";      // la page planning garde ses données à part de celles de la tablette
/* Équipe test : l'appli lit SharePoint mais n'y écrit jamais ; les essais ont leur propre mémoire (« test_ »), à part des vraies saisies */
const TEST = !window.KIT_PREFIXE && (() => { try { const t = JSON.parse(localStorage.getItem("kd_tablette") || "null"); return !!t && t.equipe === "Test" && t.role !== "resp"; } catch(e) { return false; } })();
const COMMUNES = ["kd_tablette", "kd_code_local", "kd_code_essais", "kd_test_token", "kd_retour_config"];
const cleL = k => PFX || !TEST || COMMUNES.includes(k) ? PFX + k : "test_" + k;
const viderTest = () => Object.keys(localStorage).filter(k => k.startsWith("test_")).forEach(k => localStorage.removeItem(k));
const lire = (k, d) => { try { if (k in mem) return mem[k]; const v = localStorage.getItem(cleL(k)); return v ? JSON.parse(v) : d; } catch(e) { return d; } };
const ecrire = (k, v) => { try { localStorage.setItem(cleL(k), JSON.stringify(v)); delete mem[k]; return true; } catch(e) { mem[k] = v; return false; } };
/* l'identifiant contient le moment de la saisie : il reste juste même si la saisie est envoyée des heures plus tard */
const creeDe = cle => { const t = /^[a-z0-9]{12,16}$/.test(cle) ? parseInt(cle.slice(0, 8), 36) : NaN; return t > 1.7e12 && t < 2.2e12 ? new Date(t).toISOString() : ""; };
const uid = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 8);

let items = lire("kd_items", {});      // cle -> {cle, id?, f:{…}, cree}
let etat = lire("kd_etat", {});        // cle -> {v, id?}
let file = lire("kd_file", []);        // opérations à envoyer
let refMaj = 0;
let ref = lire("kd_ref", null);        // référentiel campagnes [{Ligne, Matiere, Granulo, Actif}]
let conf = lire("kd_conf", {});        // KIT_Config
let derniereSync = lire("kd_sync", null);
Object.assign(items, lire("kd_attente", {}));      // saisies pas encore envoyées : gardées à part, elles passent avant tout le reste
/* Mémoire de la tablette pleine : on allège l'historique déjà envoyé (il reste dans SharePoint), jamais ce qui attend */
const sauver = () => {
  if (TEST) file = [];      // rien ne part
  const attente = {}; Object.values(items).forEach(x => { if (x.sale) attente[x.cle] = x; });
  const tout = () => ecrire("kd_attente", attente) & ecrire("kd_file", file) & ecrire("kd_etat", etat) & ecrire("kd_sync", derniereSync) & ecrire("kd_items", items);
  if (tout()) return;
  for (const j of [35, 14, 5]) { const lim = new Date(Date.now() - j * 86400000).toISOString(); Object.values(items).forEach(x => { if (!x.sale && (x.cree || "") < lim) delete items[x.cle]; }); try { localStorage.removeItem(cleL("kd_items")); } catch(e) {} if (tout()) return; }
};

const ecouteurs = [];
const prevenir = () => ecouteurs.forEach(f => { try { f(); } catch(e) { console.error(e); } });
let statut = {connecte: false, enLigne: navigator.onLine, attente: file.length, erreur: "", compte: ""};
const majStatut = o => { Object.assign(statut, o, {attente: file.length}); prevenir(); };

/* ---------- connexion Microsoft ---------- */
let app = null, compte = null;
const modeTest = () => !!lire("kd_test_token", null);
async function init(){
  if (modeTest()) { statut.connecte = true; statut.compte = "test"; return; }
  if (app) return;
  if (!window.msal) return;
  app = new msal.PublicClientApplication({ auth: { clientId: CONFIG.clientId, authority: "https://login.microsoftonline.com/" + CONFIG.tenant, redirectUri: CONFIG.redirect, navigateToLoginRequestUrl: false }, cache: { cacheLocation: "localStorage" } });
  await app.initialize();
  const r = await app.handleRedirectPromise().catch(e => { statut.erreur = e.message; return null; });
  if (r && r.account) app.setActiveAccount(r.account);
  compte = app.getActiveAccount() || app.getAllAccounts()[0] || null;
  if (compte) { app.setActiveAccount(compte); statut.connecte = true; statut.compte = compte.username; }
}
async function connecter(){ await init(); if (!app) return; if (compte && statut.reconnecter) return app.acquireTokenRedirect({ scopes: CONFIG.scopes, account: compte }); await app.loginRedirect({ scopes: CONFIG.scopes, prompt: "select_account" }); }
async function deconnecter(){ await init(); if (app && compte) await app.logoutRedirect({ account: compte }); }
/* Créer les listes demande Sites.Manage.All (une seule fois, pendant « Préparer SharePoint ») ; le travail quotidien n'utilise que Sites.ReadWrite.All */
let jetonPrep = null;
async function jetonCreation(){
  if (modeTest()) return null; await init(); if (!compte) return null;
  try { return (await app.acquireTokenSilent({ scopes: ["https://graph.microsoft.com/Sites.Manage.All"], account: compte })).accessToken; } catch(e) { console.warn(e); return null; }
}
async function jeton(){
  if (jetonPrep) return jetonPrep;
  if (modeTest()) return lire("kd_test_token", "");
  await init();
  if (!compte) throw Object.assign(new Error("Tablette non connectée à SharePoint"), {code:"connexion"});
  try { return (await app.acquireTokenSilent({ scopes: CONFIG.scopes, account: compte })).accessToken; }
  catch(e) { if (e instanceof msal.InteractionRequiredAuthError) statut.reconnecter = true; throw e; }      // jamais de redirection automatique : elle couperait une saisie
}
/* Listes créées à la main dans SharePoint (import Excel) : le nom interne d'une colonne est « field_3 » et non « Matiere ».
   On traduit dans les deux sens à partir du nom affiché ; rien à faire pour les listes créées par l'appli. */
const colonnesDe = {};                                   // id de liste → {vers: {Matiere: "field_3"}, depuis: {...}, type: {...}}
async function lireColonnes(s, lid){
  const r = await graphBrut("GET", "/sites/" + s + "/lists/" + lid + "/columns"), c = { vers: {}, depuis: {}, type: {}, noms: new Set() };
  const connus = new Set([...TEXTES, ...NOMBRES, ...LONGS, "Valeur", "Actif", "Sortants", "Entrants"]);
  connus.forEach(n => { const x = r.value.find(k => k.name === n) || r.value.find(k => (k.displayName || "").trim() === n && !k.readOnly); if (!x) return;
    c.noms.add(n); c.vers[n] = x.name; c.depuis[x.name] = n; c.type[n] = x.number ? "nombre" : x.dateTime ? "date" : x.choice ? "choix" : x.text ? (x.text.allowMultipleLines ? (x.text.textType === "richText" ? "riche" : "long") : "court") : ""; });
  return colonnesDe[lid] = c;
}
const sansHtml = v => typeof v === "string" && /^\s*<(div|p)[ >]/i.test(v) ? (d => { d.innerHTML = v.replace(/<br\s*\/?>/gi, "\n"); return d.textContent; })(document.createElement("div")) : v;
const enSP = (c, f) => { const o = {}; Object.keys(f).forEach(k => { let v = f[k]; if (v !== null && c.type[k] === "nombre") v = Number(v); else if (v !== null && c.type[k] && typeof v === "number") v = String(v); o[c.vers[k] || k] = v; }); return o; };
const deSP = (c, f) => { const o = {}; Object.keys(f).forEach(k => o[c.depuis[k] || k] = sansHtml(f[k])); return o; };
async function graph(methode, chemin, corps, entetes){
  const m = /\/sites\/[^/]+\/lists\/([^/?]+)\/items/.exec(chemin), c = m && colonnesDe[m[1]];
  if (!c) return graphBrut(methode, chemin, corps, entetes);
  if (corps) corps = corps.fields ? Object.assign({}, corps, { fields: enSP(c, corps.fields) }) : enSP(c, corps);
  chemin = chemin.replace(/\$filter=([^&]+)/, (t, f) => "$filter=" + encodeURIComponent(decodeURIComponent(f).replace(/fields\/(\w+)/g, (u, n) => "fields/" + (c.vers[n] || n))));
  const r = await graphBrut(methode, chemin, corps, entetes);
  if (r && r.value) r.value.forEach(x => { if (x.fields) x.fields = deSP(c, x.fields); }); else if (r && r.fields) r.fields = deSP(c, r.fields);
  return r;
}
async function graphBrut(methode, chemin, corps, entetes){
  if (TEST && methode !== "GET") throw new Error("Équipe test : rien n’est envoyé à SharePoint");
  const t = await jeton();
  const url = chemin.startsWith("http") ? chemin : "https://graph.microsoft.com/v1.0" + chemin;
  const r = await fetch(url, { method: methode, headers: Object.assign({ Authorization: "Bearer " + t, "Content-Type": "application/json" }, entetes || {}), body: corps ? JSON.stringify(corps) : undefined, signal: AbortSignal.timeout ? AbortSignal.timeout(30000) : undefined });      // réseau trop faible : on réessaie plus tard
  if (!r.ok) { const txt = await r.text(); throw Object.assign(new Error("SharePoint " + r.status + " : " + txt.slice(0, 200)), {status: r.status}); }
  return r.status === 204 ? null : r.json();
}
let siteId = null; const listes = {};
async function site(){ if (!siteId) siteId = (await graph("GET", "/sites/" + CONFIG.host + ":" + CONFIG.sitePath + "?$select=id")).id; return siteId; }
async function liste(nom, creer){
  if (listes[nom]) return listes[nom];
  const s = await site();
  const r = await graph("GET", "/sites/" + s + "/lists?$filter=displayName eq '" + nom + "'&$select=id");
  if (r.value.length) { await lireColonnes(s, r.value[0].id); return listes[nom] = r.value[0].id; }
  if (!creer) throw Object.assign(new Error("Liste " + nom + " absente : faites « Préparer SharePoint »"), {code:"liste"});
  const c = await graph("POST", "/sites/" + s + "/lists", { displayName: nom, columns: COLONNES[nom], list: { template: "genericList" } });
  await lireColonnes(s, c.id); return listes[nom] = c.id;
}
async function toutLire(nom, filtre){
  const s = await site(), l = await liste(nom);
  let url = "/sites/" + s + "/lists/" + l + "/items?$expand=fields&$top=999" + (filtre ? "&$filter=" + encodeURIComponent(filtre) : "");
  const out = [];
  while (url) { const r = await graph("GET", url, null, { Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly" }); out.push(...r.value); url = r["@odata.nextLink"] || null; }
  return out;
}
const propre = f => { const o = {}; Object.keys(f).forEach(k => { const v = f[k]; if (v !== undefined && v !== null && v !== "") o[k] = typeof v === "number" ? v : String(v); }); return o; };

/* ---------- préparation (admin) ---------- */
async function preparer(progres){
  jetonPrep = await jetonCreation();
  try { return await preparerListes(progres); }
  catch(e) { if (e.status === 403) throw Object.assign(new Error("accès refusé (403). Pour créer les listes, l'informaticien doit ajouter l'autorisation déléguée Sites.Manage.All à l'application « KIT Cahier de poste » et donner l'accord administrateur. Elle peut être retirée ensuite. Détail : " + e.message), {status: 403}); throw e; }
  finally { jetonPrep = null; }
}
async function preparerListes(progres){
  const p = m => progres && progres(m);
  const toutes = [L_SAISIES, L_ETAT, L_CAMP, L_CONFIG], absentes = [], aFaire = [];
  for (const n of toutes) { delete listes[n]; try { await liste(n, true); p("Liste " + n + " trouvée"); } catch(e) { if (e.status !== 403) throw e; absentes.push(n); } }
  if (absentes.length) throw Object.assign(new Error("Listes à créer dans SharePoint avec le fichier Listes_KIT.xlsx : " + absentes.join(", ")), {code: "acreer"});
  // colonnes manquantes ou d'un type qui couperait les textes longs
  const s = await site();
  for (const n of toutes) {
    const c = await lireColonnes(s, listes[n]);
    for (const k of COLONNES[n]) if (!c.noms.has(k.name)) { try { await graphBrut("POST", "/sites/" + s + "/lists/" + listes[n] + "/columns", k); p("Colonne " + k.name + " ajoutée"); } catch(e) { if (e.status !== 403) throw e; aFaire.push(n + " : ajouter la colonne " + k.name); } }
    const c2 = await lireColonnes(s, listes[n]);
    for (const k of COLONNES[n]) if (c2.noms.has(k.name)) { const t = c2.type[k.name], long = k.text && k.text.allowMultipleLines;
      if (long && t && t !== "long" && t !== "riche") aFaire.push(n + " : colonne " + k.name + " à mettre en « Plusieurs lignes de texte »");
      else if (!long && k.text && (t === "date" || t === "nombre" || t === "choix")) aFaire.push(n + " : colonne " + k.name + " à mettre en « Texte »"); }
  }
  if (aFaire.length) throw Object.assign(new Error("À corriger dans SharePoint, puis recommencer :\n- " + aFaire.join("\n- ")), {code: "acorriger"});
  for (const n of toutes) for (const x of await toutLire(n)) if (String(x.fields.Title || "").toLowerCase() === "exemple") await graph("DELETE", "/sites/" + s + "/lists/" + listes[n] + "/items/" + x.id);      // la ligne d'exemple de l'import
  const camp = await toutLire(L_CAMP);
  // ajoute seulement ce qui manque : on peut relancer si le réseau a coupé au milieu
  const cleC = (l, m, g) => [l, m, g || ""].join("|"), deja = new Set(camp.map(x => cleC(x.fields.Title, x.fields.Matiere, x.fields.Granulo)));
  const aj = (window.KIT_REF_INITIAL || []).filter(r => !deja.has(cleC(r.Ligne, r.Matiere, r.Granulo))); let i = 0;
  for (const r of aj) { await graph("POST", "/sites/" + s + "/lists/" + listes[L_CAMP] + "/items", { fields: { Title: r.Ligne, Matiere: r.Matiere, Granulo: r.Granulo, Actif: "oui", Sortants: r.Sortants || "", Entrants: r.Entrants || "" } }); if (++i % 20 === 0) p(i + " campagnes ajoutées au référentiel"); }
  p((deja.size + aj.length) + " campagnes dans le référentiel");
  await chargerRef(); p("Terminé");
}

/* Aligne KIT_Campagnes sur le référentiel du fichier ref.js : ajoute ce qui manque, met « Actif = non » sur le reste. */
async function alignerRef(progres){
  const p = m => progres && progres(m), s = await site(), lid = await liste(L_CAMP);
  const cle = r => r.Ligne + "|" + r.Matiere + "|" + r.Granulo, voulu = new Set((window.KIT_REF_INITIAL || []).map(cle));
  const exist = await toutLire(L_CAMP), vus = new Set(), parCle = {}; let off = 0, on = 0, add = 0, so = 0;
  (window.KIT_REF_INITIAL || []).forEach(r => parCle[cle(r)] = r);
  for (const x of exist) { const r = {Ligne: x.fields.Title, Matiere: x.fields.Matiere, Granulo: x.fields.Granulo || ""}; const k = cle(r); vus.add(k);
    const actif = voulu.has(k) ? "oui" : "non"; const modele = parCle[k]; const maj = {};
    if ((x.fields.Actif || "oui") !== actif) { maj.Actif = actif; actif === "oui" ? on++ : off++; }
    const cor = corrige(Object.assign(r, { Sortants: x.fields.Sortants || "", Entrants: x.fields.Entrants || "" }));
    if (modele && cor.Sortants !== (x.fields.Sortants || "")) { maj.Sortants = cor.Sortants; so++; }
    if (modele && cor.Entrants !== (x.fields.Entrants || "")) maj.Entrants = cor.Entrants;
    if (Object.keys(maj).length) await graph("PATCH", "/sites/" + s + "/lists/" + lid + "/items/" + x.id + "/fields", maj); }
  for (const r of (window.KIT_REF_INITIAL || [])) if (!vus.has(cle(r))) { await graph("POST", "/sites/" + s + "/lists/" + lid + "/items", { fields: { Title: r.Ligne, Matiere: r.Matiere, Granulo: r.Granulo, Actif: "oui", Sortants: r.Sortants || "", Entrants: r.Entrants || "" } }); add++; }
  p(add + " ajoutées · " + off + " désactivées · " + on + " réactivées · sortants corrigés sur " + so); await chargerRef(); p("Terminé");
}

/* ---------- lecture ---------- */
/* Sortants et entrants livrés avant le 24/12 : remplacés par la version corrigée, sauf si quelqu'un les a changés dans SharePoint ou dans la page planning */
const cleRef = r => [r.Ligne, r.Matiere, r.Granulo || ""].join("|"); let neufs = null;
function corrige(r){
  if (!neufs) { neufs = {}; (window.KIT_REF_INITIAL || []).forEach(x => neufs[cleRef(x)] = x); }
  const n = neufs[cleRef(r)], av = (window.KIT_REF_AVANT || {})[cleRef(r)] || ["", ""]; if (!n) return r.Sortants ? Object.assign({}, r, { modifie: true }) : r;
  const plat = t => String(t || "").replace(/\s+/g, " ").trim(), o = Object.assign({}, r), S = plat(r.Sortants), E = plat(r.Entrants);
  if (!S || S === plat(av[0])) o.Sortants = n.Sortants; else if (S !== plat(n.Sortants)) o.modifie = true;
  if (!E || E === plat(av[1])) o.Entrants = n.Entrants; return o;
}
let refVue = null, refSrc = null;
function refCorrigee(){ const src = ref && ref.length ? ref : window.KIT_REF_INITIAL || []; if (src !== refSrc) { refSrc = src; refVue = src.map(corrige); const la = new Set(src.map(cleRef)); (window.KIT_REF_INITIAL || []).forEach(x => { if ((window.KIT_REF_NEUVES || []).includes(cleRef(x)) && !la.has(cleRef(x))) refVue.push(x); }); } return refVue; }
/* page planning : ajoute une campagne à la liste autorisée, ou change ses sortants habituels */
async function majRef(r){
  const s = await site(), lid = await liste(L_CAMP), l = await toutLire(L_CAMP), x = l.find(y => cleRef({Ligne: y.fields.Title, Matiere: y.fields.Matiere, Granulo: y.fields.Granulo}) === cleRef(r));
  const f = { Actif: "oui", Sortants: r.Sortants || "", Entrants: r.Entrants || "" };
  if (x) await graph("PATCH", "/sites/" + s + "/lists/" + lid + "/items/" + x.id + "/fields", f); else await graph("POST", "/sites/" + s + "/lists/" + lid + "/items", { fields: Object.assign({ Title: r.Ligne, Matiere: r.Matiere, Granulo: r.Granulo || "" }, f) });
  await chargerRef(); prevenir();
}
async function chargerRef(){
  try {
    const r = await toutLire(L_CAMP);
    ref = r.map(x => ({ Ligne: x.fields.Title, Matiere: x.fields.Matiere, Granulo: x.fields.Granulo || "", Actif: (x.fields.Actif || "oui").toLowerCase(), Sortants: x.fields.Sortants || "", Entrants: x.fields.Entrants || "" }));
    ecrire("kd_ref", ref);
    const c = await toutLire(L_CONFIG); conf = {}; c.forEach(x => conf[x.fields.Title] = { v: x.fields.Valeur, id: x.id }); ecrire("kd_conf", conf);
  } catch(e) { console.warn(e); }
}
function debutFenetre(){ const d = new Date(Date.now()); d.setDate(1); d.setMonth(d.getMonth() - 1); return d.toISOString().slice(0, 10); }
async function tirer(){
  const s = await site();
  // journal : au premier chargement les 2 derniers mois, ensuite seulement ce qui a changé
  const depuis = derniereSync ? new Date(new Date(derniereSync).getTime() - 600000).toISOString() : null;
  const debut = new Date().toISOString();
  const lst = await toutLire(L_SAISIES, depuis ? "fields/Modified ge '" + depuis + "'" : "fields/DatePoste ge '" + debutFenetre() + "'");
  lst.forEach(x => {
    if (x.fields.Title === "exemple") return;
    const f = x.fields, cle = f.Cle || ("sp" + x.id);
    const loc = items[cle];
    if (loc && loc.sale) return;                // une modif locale pas encore envoyée garde la main
    const o = {}; [...TEXTES, ...NOMBRES, ...LONGS].forEach(k => { if (f[k] !== undefined && f[k] !== null) o[k] = f[k]; }); o.Type = f.Title;
    items[cle] = { cle, id: x.id, f: o, cree: creeDe(cle) || (loc && loc.cree) || f.Created };
  });
  const et = await toutLire(L_ETAT);
  const rz = et.find(x => x.fields.Title === "raz"); if (rz) { let t = ""; try { t = JSON.parse(rz.fields.Valeur).t; } catch(e) {} if (t && t > lire("kd_raz", "")) return oublierAvant(t); }      // la prochaine lecture repart de zéro
  et.forEach(x => { const k = x.fields.Title; if (etat[k] && etat[k].sale) return; let v = null; try { v = JSON.parse(x.fields.Valeur || "null"); } catch(e) {} etat[k] = { v, id: x.id, rev: (etat[k] || {}).rev || 0 }; });
  derniereSync = debut; sauver();
}
async function pousser(){
  const s = await site();
  while (file.length) {
    // op.envoi : en cours d'envoi. Une modification faite pendant l'envoi crée une nouvelle opération et n'est donc jamais perdue.
    const op = file[0], deja = !!op.essai; op.envoi = true; op.essai = true;
    try {
    if (op.op === "saisie") {
      const it = items[op.cle]; if (!it) { file.shift(); continue; }
      const rev = it.rev || 0;
      // envoi précédent resté sans réponse (wifi coupé) : la ligne existe peut-être déjà, on évite le doublon
      if (!it.id && deja) { const r = await toutLire(L_SAISIES, "fields/Cle eq '" + it.cle + "'"); if (r.length) it.id = r[0].id; }
      const fields = propre(Object.assign({}, it.f, { Title: it.f.Type, Cle: it.cle })); delete fields.Type;
      if (!it.id) { const lid = await liste(L_SAISIES); const r = await graph("POST", "/sites/" + s + "/lists/" + lid + "/items", { fields }); it.id = r.id; }
      else { const lid = await liste(L_SAISIES); Object.keys(it.f).forEach(k => { if (it.f[k] === "" && k !== "Type") fields[k] = null; });   // un champ vidé est aussi vidé dans SharePoint
        await graph("PATCH", "/sites/" + s + "/lists/" + lid + "/items/" + it.id + "/fields", fields); }
      if ((it.rev || 0) === rev) it.sale = false;
    } else if (op.op === "etat") {
      const e = etat[op.cle], rev = e.rev || 0; const lid = await liste(L_ETAT);
      if (!e.id) { const r = await toutLire(L_ETAT, "fields/Title eq '" + op.cle + "'"); if (r.length) e.id = r[0].id; }
      const envoye = e.v; let fin = e.v;
      if (e.id && /^(ligne|plan|alv|bn):/.test(op.cle)) { const x = await graph("GET", "/sites/" + s + "/lists/" + lid + "/items/" + e.id + "?$expand=fields"); let sv = null; try { sv = JSON.parse(x.fields.Valeur || "null"); } catch(z) {} fin = /^(alv|bn):/.test(op.cle) ? (sv && (sv.t || "") > ((e.v || {}).t || "") ? sv : e.v) : op.cle.startsWith("plan:") ? fusionPlan(e.base, e.v, sv) : fusionner(e.base, e.v, sv); }
      const val = JSON.stringify(fin);
      if (!e.id) { const r = await graph("POST", "/sites/" + s + "/lists/" + lid + "/items", { fields: { Title: op.cle, Valeur: val } }); e.id = r.id; }
      else await graph("PATCH", "/sites/" + s + "/lists/" + lid + "/items/" + e.id + "/fields", { Valeur: val });
      if ((e.rev || 0) === rev) { e.sale = false; e.v = fin; delete e.base; } else e.base = envoye;
    } else if (op.op === "config") {
      const lid = await liste(L_CONFIG); const c = conf[op.cle];
      if (c && c.id) await graph("PATCH", "/sites/" + s + "/lists/" + lid + "/items/" + c.id + "/fields", { Valeur: c.v });
      else { const r = await graph("POST", "/sites/" + s + "/lists/" + lid + "/items", { fields: { Title: op.cle, Valeur: c.v } }); conf[op.cle].id = r.id; ecrire("kd_conf", conf); }
    }
    } catch(e) { op.envoi = false; sauver(); throw e; }
    file = file.filter(o => o !== op); sauver(); majStatut({});
  }
}
/* d'où vient l'échec : vrai manque de réseau, ou SharePoint pas prêt / accès refusé / session finie */
function probleme(e){
  const m = String((e && (e.errorCode || e.code)) || "") + " " + String((e && e.message) || "");
  if (e.code === "liste") return "listes";
  if (e.status === 401 || statut.reconnecter || /interaction_required|login_required|monitor_window|timed_out|block_iframe|no_tokens|invalid_grant/i.test(m)) { statut.reconnecter = true; return "session"; }
  if (e.status === 403) return "refus";
  if (e.status === 404) return "introuvable";
  if (e.status) return "autre";
  if (!navigator.onLine || e.name === "TypeError" || e.name === "TimeoutError" || e.name === "AbortError" || /network|failed to fetch|post_request|get_request|endpoints_resolution|openid_config/i.test(m)) return "reseau";
  return "autre";
}
let enCours = false;
/* ---------- remise à zéro avant la mise en service ----------
   Efface les saisies et l'état des lignes (SharePoint + tablette). La ligne « raz » de KIT_Etat prévient les autres tablettes :
   elles jettent ce qui a été saisi avant cette heure, et gardent ce qui a été saisi après. */
function oublierAvant(t){
  const neufs = Object.values(items).filter(x => (creeDe(x.cle) || x.cree || "") > t && x.sale), cles = new Set(neufs.map(x => x.cle));
  items = {}; neufs.forEach(x => items[x.cle] = x);
  file = file.filter(o => o.op === "config" || (o.op === "saisie" && cles.has(o.cle)) || (o.op === "etat" && String(o.cle).startsWith("plan:")) || (o.op === "etat" && neufs.length && etat[o.cle] && etat[o.cle].sale));
  const gardes = new Set(file.filter(o => o.op === "etat").map(o => o.cle)); Object.keys(etat).forEach(k => { if (k.startsWith("plan:")) return; if (!gardes.has(k)) delete etat[k]; else { delete etat[k].id; delete etat[k].base; } });
  if (!neufs.length) ["kd_cont", "kd_poste_op", "kd_op_ligne", "kd_essai_fin", "kd_dernier_ce"].forEach(k => localStorage.removeItem(cleL(k)));
  derniereSync = null; ecrire("kd_raz", t); sauver();
}
async function verifierRaz(){
  const r = (await toutLire(L_ETAT, "fields/Title eq 'raz'"))[0]; if (!r) return; let t = ""; try { t = JSON.parse(r.fields.Valeur).t; } catch(e) {}
  if (t && t > lire("kd_raz", "")) oublierAvant(t);
}
async function compterTout(){ return (await toutLire(L_SAISIES)).length; }
async function remiseAZero(progres){
  for (let i = 0; enCours && i < 100; i++) await new Promise(r => setTimeout(r, 300));
  enCours = true;
  try {
    const s = await site(), t = new Date().toISOString(); let n = 0;
    const le = await liste(L_ETAT), raz = (await toutLire(L_ETAT)); const m = raz.find(x => x.fields.Title === "raz"), v = JSON.stringify({ t });
    // la marque d'abord : si le réseau coupe au milieu, il suffit de recommencer
    if (m) await graph("PATCH", "/sites/" + s + "/lists/" + le + "/items/" + m.id + "/fields", { Valeur: v }); else await graph("POST", "/sites/" + s + "/lists/" + le + "/items", { fields: { Title: "raz", Valeur: v } });
    const ls = await liste(L_SAISIES), tout = [...(await toutLire(L_SAISIES)).map(x => [ls, x.id]), ...raz.filter(x => x.fields.Title !== "raz" && !String(x.fields.Title).startsWith("plan:")).map(x => [le, x.id])];
    for (const [l, id] of tout) { await graph("DELETE", "/sites/" + s + "/lists/" + l + "/items/" + id).catch(e => { if (e.status !== 404) throw e; }); if (++n % 10 === 0 && progres) progres(n + " / " + tout.length); }
    oublierAvant(t); return n;
  } finally { enCours = false; prevenir(); }
}
async function synchroniser(){
  if (enCours) return; enCours = true;
  try {
    await init();
    if (!statut.connecte) { majStatut({ enLigne: navigator.onLine }); return; }
    if (file.length || !derniereSync) await verifierRaz();
    if (!TEST) await pousser(); await tirer(); lirePlanning();
    if (!ref || !ref.length || Date.now() - refMaj > 30 * 60000) { refMaj = Date.now(); await chargerRef(); }      // une campagne ajoutée dans SharePoint arrive sur les tablettes en 30 min au plus
    majStatut({ enLigne: true, reconnecter: false, pb: "", erreur: "", derniere: new Date() });
  } catch(e) {
    console.warn(e); const pb = probleme(e); majStatut({ enLigne: pb !== "reseau", pb, erreur: e.message || String(e) });
  } finally { enCours = false; }
  if (file.length && !statut.erreur) setTimeout(synchroniser, 300);
}

/* ---------- planning de production ----------
   Repère le bloc « Programme de production du … », puis lit, pour chaque ligne (Ligne 2 à 5),
   les cases de gauche à droite (ordre de passage) ; la 1re ligne de texte de chaque case = la campagne prévue. */
let planning = lire("kd_planning", null), planningMaj = 0, planningFichier = lire("kd_planning_fichier", null);
function analyserPlanning(values){
  const txt = v => String(v ?? "").trim(), vide = v => !txt(v), RL = /^Ligne\s*(\d)/i, mois = ["janvier","février","mars","avril","mai","juin","juillet","août","septembre","octobre","novembre","décembre"];
  // un tableau = une colonne qui porte un titre « Programme de production … » (le plus bas) et, dessous, des cases « Ligne 1 », « Ligne 2 »…
  const titres = {}; values.forEach((row, r) => row.forEach((v, c) => { if (/Programme de production/i.test(txt(v))) titres[c] = { r, c, titre: txt(v).split("\n")[0].trim() }; }));
  const blocs = Object.values(titres).filter(b => { b.lig = []; for (let r = b.r; r < values.length; r++) if (RL.test(txt(values[r][b.c]))) b.lig.push(r); return b.lig.length; }).sort((a, b) => a.c - b.c);
  if (!blocs.length) return null;
  const dateDe = t => { let m = /(\d{1,2})\s+([a-zéû]+)\s+(\d{4})/i.exec(t); if (m && mois.includes(m[2].toLowerCase())) return m[3] + "-" + String(mois.indexOf(m[2].toLowerCase()) + 1).padStart(2, "0") + "-" + m[1].padStart(2, "0"); m = /(\d{1,2})\/(\d{1,2})\/(\d{4})/.exec(t); return m ? m[3] + "-" + m[2].padStart(2, "0") + "-" + m[1].padStart(2, "0") : ""; };
  blocs.forEach((b, i) => { b.bord = blocs[i + 1] ? blocs[i + 1].c : Math.max(...values.map(r => r.length)); b.date = dateDe(b.titre); });
  blocs.sort((a, b) => b.date.localeCompare(a.date));      // le tableau le plus récent d'abord
  const lignes = {}, vus = new Set();
  blocs.forEach((b, i) => {
    let cFin = b.bord; const der = b.lig[b.lig.length - 1];
    for (let r = b.r; r <= der; r++) values[r].forEach((v, c) => { if (c > b.c && /^Astreinte/i.test(txt(v)) && c < cFin) cFin = c; });
    b.lig.forEach((r, k) => {
      // fin de la ligne : la « Ligne » suivante, ou un message, ou une rangée vide
      let fin = b.lig[k + 1] || values.length; for (let q = r + 1; q < fin; q++) if (!vide(values[q][b.c]) || values[q].slice(b.c + 1, cFin).every(vide)) { fin = q; break; }
      const n = RL.exec(txt(values[r][b.c]))[1], L = n === "1" ? "L0/1" : "L" + n; let dernier = b.c;
      for (let c = b.c + 1; c < cFin; c++) { const t = txt(values[r][c]); if (!t) continue;
        if (c - dernier > 4) break;                                            // cases mises de côté plus loin à droite : ce n'est plus le programme
        dernier = c; const prem = t.split("\n").map(x => x.trim()).filter(Boolean)[0]; if (!prem) continue;
        const morceaux = [t]; for (let q = r + 1; q < fin; q++) for (const cc of [c, c + 1]) { const x = cc < cFin ? txt((values[q] || [])[cc]) : ""; if (x) morceaux.push(x); }
        const bloc = morceaux.join("\n"); if (vus.has(L + bloc)) continue; vus.add(L + bloc);
        const l = lignes[L] = lignes[L] || []; let cle = prem; for (let z = 2; l.some(x => x.cle === cle); z++) cle = prem + " (" + z + ")";
        l.push({ cle, texte: prem, detail: t, bloc, tab: i, col: c }); }
    });
  });
  const rec = blocs[0];
  return { titre: rec.titre, date: rec.date, tableaux: blocs.map(b => ({ titre: b.titre, date: b.date })), lignes };
}
async function fichierPlanning(){
  if (planningFichier) return planningFichier;
  const P = CONFIG.planning;
  try { const enc = "u!" + btoa(P.lien).replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");
    const it = await graph("GET", "/shares/" + enc + "/driveItem?$select=id,parentReference"); planningFichier = { drive: it.parentReference.driveId, item: it.id }; }
  catch(e) {
    const s = (await graph("GET", "/sites/" + CONFIG.host + ":" + P.sitePath + "?$select=id")).id;
    const r = await graph("GET", "/sites/" + s + "/drive/root/search(q='" + encodeURIComponent(P.fichier.replace(/'/g, "''")) + "')?$select=id,name,parentReference");
    const it = r.value.find(x => x.name === P.fichier) || r.value[0];
    if (!it) throw new Error("Planning introuvable : " + P.fichier);
    planningFichier = { drive: it.parentReference.driveId, item: it.id };
  }
  ecrire("kd_planning_fichier", planningFichier); return planningFichier;
}
async function lirePlanning(force){
  if (!statut.connecte || (!force && Date.now() - planningMaj < 2 * 60000)) return planning;
  planningMaj = Date.now();
  try {
    const f = await fichierPlanning();
    const r = await graph("GET", "/drives/" + f.drive + "/items/" + f.item + "/workbook/worksheets('" + encodeURIComponent(CONFIG.planning.feuille) + "')/usedRange(valuesOnly=true)?$select=values,address");
    const pl = analyserPlanning(r.values || []);
    if (pl) { pl.lu = new Date().toISOString(); planning = pl; ecrire("kd_planning", planning); prevenir(); }
    statut.planningErreur = "";
  } catch(e) { console.warn("planning", e); statut.planningErreur = e.message; }
  return planning;
}

/* ---------- écriture (toujours locale d'abord, puis envoyée) ---------- */
function ajouter(type, champs){
  const cle = uid(); items[cle] = { cle, f: Object.assign({ Type: type }, champs), cree: new Date().toISOString(), sale: true };
  file.push({ op: "saisie", cle }); sauver(); prevenir(); synchroniser(); return cle;
}
function modifier(cle, champs){
  const it = items[cle]; if (!it) return;
  Object.assign(it.f, champs); it.sale = true; it.rev = (it.rev || 0) + 1;
  if (!file.some(o => o.op === "saisie" && o.cle === cle && !o.envoi)) file.push({ op: "saisie", cle });
  sauver(); prevenir(); synchroniser();
}
const supprimer = (cle, par) => modifier(cle, { Supprime: "oui · " + (par || "") + " · " + new Date().toTimeString().slice(0, 5) });
/* Deux chefs d'équipe travaillent en même temps pendant le chevauchement : on n'envoie que ce que CETTE tablette a changé,
   par-dessus l'état le plus récent de SharePoint, au lieu d'écraser toute la ligne. */
function fusionner(base, local, serveur){
  base = base || {}; local = local || {}; const out = Object.assign({}, serveur || {}), J = JSON.stringify;
  new Set([...Object.keys(base), ...Object.keys(local)]).forEach(k => {
    if (J(base[k] ?? null) === J(local[k] ?? null)) return;
    const b = base[k], l = local[k], sv = (serveur || {})[k];
    if ((k === "camp" || k === "arret") && b && (!l || l.cle === b.cle) && (sv || {}).cle !== b.cle) return;   // l'autre équipe est déjà passée à la suite
    if (k === "camp" && b && l && sv && l.cle === b.cle && sv.cle === b.cle) { const c = Object.assign({}, sv); new Set([...Object.keys(b), ...Object.keys(l)]).forEach(z => { if (J(b[z] ?? null) !== J(l[z] ?? null)) c[z] = l[z]; }); out[k] = c; return; }   // même campagne : champ par champ
    out[k] = l === undefined ? null : l;
  });
  return out;
}
/* planning : l'ordre de celui qui enregistre, sans perdre ce qu'une autre personne vient d'ajouter, de changer ou de retirer */
function fusionPlan(base, local, serveur){
  if (!serveur || !Array.isArray(serveur.items)) return local; const J = JSON.stringify, par = l => { const o = {}; ((l || {}).items || []).forEach(x => o[x.id] = x); return o; }, b = par(base), l = par(local), s = par(serveur), items = [];
  (local.items || []).forEach(x => { if (b[x.id] && !s[x.id] && J(b[x.id]) === J(x)) return; items.push(b[x.id] && s[x.id] && J(b[x.id]) === J(x) ? s[x.id] : x); });
  serveur.items.forEach((x, i) => { if (!b[x.id] && !l[x.id]) { const av = i ? items.findIndex(y => y.id === serveur.items[i - 1].id) : -1; items.splice(av + 1, 0, x); } });
  return Object.assign({}, serveur, local, { items });
}
function poserEtat(cle, v){
  const av = etat[cle] || {}; if (!av.sale) av.base = av.v || null; etat[cle] = av;
  etat[cle] = Object.assign(etat[cle] || {}, { v, sale: true, rev: ((etat[cle] || {}).rev || 0) + 1 });
  file = file.filter(o => !(o.op === "etat" && o.cle === cle)); file.push({ op: "etat", cle });
  sauver(); prevenir(); synchroniser();
}
function poserConfig(cle, v){ conf[cle] = Object.assign(conf[cle] || {}, { v }); ecrire("kd_conf", conf); file.push({ op: "config", cle }); sauver(); synchroniser(); }

/* ---------- programmes (n°, profil, configuration, convoyages) ----------
   ceux du fichier de départ, corrigés par les responsables (« plan:progs » : items {id, L, m, g, e, s, c, d} ; x = retiré) */
const cleProg = p => [p.L, p.m, p.g || "", p.e || "", p.c || ""].join("|");
let progsV = null, progsS = null;
function progs(){ const src = ((etat["plan:progs"] || {}).v || {}).items || null; if (progsV && progsS === src) return progsV; progsS = src;
  const o = {}; (src || []).forEach(x => o[x.id] = x); const base = (window.KIT_PROGS || []).map(p => { const id = cleProg(p), z = o[id]; delete o[id]; return z ? Object.assign({}, z, {mod: 1}) : Object.assign({id}, p); });
  return progsV = [...base, ...Object.values(o).map(z => Object.assign({}, z, {mod: 1}))]; }

window.KD = {
  test: TEST, viderTest, cleProg, progs: () => progs().filter(p => !p.x), progsOtes: () => progs().flatMap(p => p.x ? [p] : p.a && [p.a.m, p.a.g || "", p.a.e || ""].join("|") !== [p.m, p.g || "", p.e || ""].join("|") ? [Object.assign({}, p, p.a)] : []),
  init, connecter, deconnecter, synchroniser, preparer, alignerRef, chargerRef,
  ajouter, modifier, supprimer, poserEtat, poserConfig, recu: () => derniereSync,
  items: () => Object.values(items), item: cle => items[cle],
  etat: cle => (etat[cle] || {}).v, planning: () => planning, lirePlanning, analyserPlanning, ref: refCorrigee, majRef, config: cle => (conf[cle] || {}).v,
  etats: p => { const o = {}; Object.keys(etat).forEach(k => { if (k.startsWith(p) && etat[k] && etat[k].v) o[k.slice(p.length)] = etat[k].v; }); return o; },
  statut: () => statut, surChangement: f => ecouteurs.push(f),
  remiseAZero, compterTout,
  viderLocal: () => { items = {}; etat = {}; file = []; derniereSync = null; sauver(); prevenir(); },
  lire, ecrire
};
if (!/[?&]lecteur/.test(location.search)) window.addEventListener("online", () => synchroniser());
window.addEventListener("offline", () => majStatut({ enLigne: false }));
if (!/[?&]lecteur/.test(location.search)) { setInterval(synchroniser, 10000); document.addEventListener("visibilitychange", () => { if (!document.hidden) synchroniser(); }); }      // toutes les 10 s, et dès qu'on rallume l'écran
})();
