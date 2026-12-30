/* Alvéoles et bennes : même écriture partout (« alv E7 », « Benne 21 »). Utilisé par les tablettes et par l'espace Responsable. */
(function(){
/* liste de départ, relevée dans le planning ; elle se change dans l'onglet Alvéoles de l'espace Responsable */
const TAMPON = ["D1","D2"], SUR_PLACE = ["X1","X2","Y","Y3"];      // D1, D2 : la matière sort là puis est restockée ailleurs ; X1, X2, Y, Y3 : elle sort et reste là
const INIT = ["D","D1","D2","E1","E3","E6","E7","E8","E9","F","F1","F2","H","I1","I2","I3","I4","I5","I6 gauche","I6 droite","X1","X2","Y","Y2","Y3","Bi","Hutte","Crible 3","Crible 6","Crible 15","Crible 30"].map(id => TAMPON.includes(id) ? {id, tampon: 1} : {id});
/* « alv i6 coté droit » → « I6 droite » ; "" si ce n'est pas une alvéole (B35 est une benne) */
/* « L4 », « Ligne 4 » → L4 : la matière passe directement sur une autre ligne */
const ligne = t => { const m = /^(?:en\s+|sur\s+|vers\s+|puis\s+)?(?:ligne\s*|l)([2-5])$/i.exec(String(t || "").trim()); return m ? "L"+m[1] : ""; };
const versLigne = t => ligne(String(t || "").split(/\bpuis\b/i).pop());
function code(t){
  if (ligne(t)) return "";
  const x = String(t || "").trim().replace(/^(?:en|sur|vers|puis)\s+/i, "").replace(/^alv(?:[ée]oles?)?\.?\s*/i, ""), cr = /^crible\s*(\d{1,2})$/i.exec(x), m = /^([a-z]\d{0,2}|bi|hutte)(?:\s+(?:c[oô]t[ée]s?\s+)?(droite?|gauche))?$/i.exec(x);
  if (cr) return "Crible "+(+cr[1]);
  if (!m || /^b(\d+|m)$/i.test(m[1])) return ""; const c = m[1].length > 1 && !/\d/.test(m[1]) ? m[1].charAt(0).toUpperCase()+m[1].slice(1).toLowerCase() : m[1].toUpperCase();
  return c + (m[2] ? (/^g/i.test(m[2]) ? " gauche" : " droite") : "");
}
const morceau = p => { const s = p.trim(), c = code(s), li = ligne(s); if (li) return "Ligne "+li.slice(1); if (c) return "alv "+c; if (/^(n°\s*)?\d{1,4}$/i.test(s) || /^b\s?\d{1,3}$/i.test(s)) return "Benne "+s; const m = /^(\S+)\s+(en\s+benne.*)$/i.exec(s); return m && code(m[1]) ? "alv "+code(m[1])+" "+m[2].charAt(0).toLowerCase()+m[2].slice(1) : s; };
/* texte affiché */
const texte = t => String(t || "").split(/(\s*(?:\bpuis\b|\+|\/)\s*)/i).map((p, i) => i % 2 ? (/puis/i.test(p) ? " puis " : p) : morceau(p)).join("");
/* texte enregistré : sans le mot « alv » */
const range = t => { t = String(t || "").trim(); if (ligne(t)) return "Ligne "+ligne(t).slice(1); return code(t) || t.split(/(\s*\bpuis\b\s*)/i).map((p, i) => i % 2 ? " puis " : code(p) || (ligne(p) ? "Ligne "+ligne(p).slice(1) : p.trim())).join(""); };
/* où la matière finit : « Benne puis I6 droit » → I6 droite */
const arrivee = t => { return code(String(t || "").split(/\bpuis\b/i).pop()); };
/* la liste : {id, tampon, fixe}. Une liste enregistrée avant la version 63 reçoit une fois les alvéoles de la L5 et perd K, L1, L2 */
function liste(p){ if (!p || !Array.isArray(p.items)) return INIT; if (p.v2) return p.v2 > 1 ? p.items : [...p.items, ...INIT.filter(x => /^Crible/.test(x.id) && !p.items.some(y => y.id === x.id))];      // liste enregistrée avant la version 70 : les quatre cribles s'y ajoutent une fois
 const l = p.items.filter(x => !["K","L1","L2"].includes(x.id)); INIT.forEach(x => { if (/^(D1|D2|X1|X2|Y3|Crible.*)$/.test(x.id) && !l.some(y => y.id === x.id)) l.push(x); }); return l; }
const mots = t => String(t || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().split(/[^a-z0-9+-]+/).map(w => w.replace(/s$/, "")).filter(w => w && w !== "+");
/* « Zinc » convient à « Zinc 15 » ; « Zinc 15 » ne convient pas à « Zinc 6 » */
const convient = (fixe, m) => { const a = mots(fixe), b = mots(m); return a.length > 0 && a.every(w => b.includes(w)); };
/* l'alvéole réservée à cette matière, la plus précise d'abord */
const reservee = (l, m) => { const r = l.filter(x => x.fixe && !x.tampon && convient(x.fixe, m)).sort((a, b) => mots(b.fixe).length-mots(a.fixe).length)[0]; return r ? r.id : ""; };
const versAlv = k => SUR_PLACE.includes(k) ? k : "Benne puis "+k;
/* ce que contient une alvéole : e = dernière réponse « vide / il en reste », l = pesées qui la concernent.
   v : "v" vide, "o" occupée, "" inconnu ; m : matière ; q : tonnage estimé si on l'a vue vide */
const nomFlux = (flux, camp) => /^(Passant|Éjecté)$/.test(flux) ? camp+" · "+flux : flux;
function contenu(e, l){
  e = e || {}; l = l.filter(x => (x.cree || "") > (e.t || "")).sort((a, b) => (b.cree || "").localeCompare(a.cree || ""));
  const dep = l.filter(x => x.f.Flux !== "Entrant"), pri = l.filter(x => x.f.Flux === "Entrant"), d = dep[0], p = pri[0], kg = z => z.reduce((a, x) => a+(+x.f.Poids || 0), 0);
  if (d) return Object.assign({v: "o", m: nomFlux(d.f.Flux, d.f.Campagne), t: d.cree, par: d.f.Ligne}, e.v === "vide" ? {q: Math.max(0, kg(dep)-kg(pri))} : {});
  if (e.v === "vide") return pri.length ? {v: ""} : {v: "v", t: e.t, par: e.par};
  if (e.v === "reste") return {v: "o", m: e.m, t: e.t, par: e.par};
  if (p) { const m = /\ssur\s(.+)$/.exec(p.f.Campagne || ""); return {v: "o", m: m ? m[1] : p.f.Matiere || "", t: p.cree, par: p.f.Ligne}; }
  return {v: ""};
}
/* même matière ? (« Minéraux Brut 6 » et « Minéraux 6 » : le même produit, appelé autrement sur la L4 et la L5) */
const signe = t => { const l = mots(t); return (l.includes("mineraux") ? l.filter(w => w !== "brut") : l).sort().join(" "); }, pareil = (a, b) => signe(a) === signe(b);
/* bennes pleines : chargées avec un sortant, pas destinées à une alvéole, et pas encore vidées dans une ligne */
/* e : ce que le responsable a noté pendant son tour (« bn:21 ») ; les pesées faites après s'y ajoutent */
function bennes(l, donn, e){
  e = e || {}; const b = {}; Object.keys(e).forEach(n => { const z = e[n]; if (z.v === "plein") b[n] = {n, m: z.m || "", q: +z.q || 0, t: z.t, d: z.d || z.t, L: z.L || "", vu: z.vu || ""}; });
  l.filter(x => x.f.Type === "Pesée" && x.f.Benne && (x.cree || "") > ((e[String(x.f.Benne).trim().toUpperCase()] || {}).t || "")).sort((a, c) => (a.cree || "").localeCompare(c.cree || "")).forEach(x => { const n = String(x.f.Benne).trim().toUpperCase();
    if (x.f.Flux === "Entrant" || donn(x).alv) { delete b[n]; return; } const m = nomFlux(x.f.Flux, x.f.Campagne), q = +x.f.Poids || 0; b[n] = b[n] && pareil(b[n].m, m) ? Object.assign(b[n], {q: b[n].q+q, t: x.cree}) : {n, m, q, t: x.cree, d: x.cree, L: x.f.Ligne}; });
  return Object.values(b);
}
/* réglages d'un programme : « Programme 43 · Convoyages D1/D2, Y3/D2 » ⇄ {prog, profil, conf, conv} */
const regl = d => { d = String(d || ""); const n = r => (r.exec(d) || [])[1] || ""; return {prog: n(/Programme\s+([^\s\/·]+)/i), profil: n(/Profil\s+([^\s\/·]+)/i), conf: n(/Configuration\s+([^\s\/·]+)/i), conv: d.match(/\b[A-Z]{1,2}\d?\s*\/\s*[A-Z]{1,2}\d?\b/g) || []}; };
const detR = r => [[r.prog && "Programme "+r.prog, r.profil && "Profil "+r.profil, r.conf && "Configuration "+r.conf].filter(Boolean).join(" / "), (r.conv || []).filter(Boolean).length ? "Convoyage"+(r.conv.filter(Boolean).length > 1 ? "s" : "")+" "+r.conv.filter(Boolean).join(", ") : ""].filter(Boolean).join(" · ");
const det = d => detR(regl(d)) || String(d || "");
window.LIEUX = { regl, detR, det, ligne, versLigne, bennes, contenu, nomFlux, pareil, INIT, liste, convient, reservee, versAlv, code, texte, range, arrivee };
})();
