/* Alvéoles et bennes : même écriture partout (« alv E7 », « Benne 21 »). Utilisé par les tablettes et par l'espace Responsable. */
(function(){
/* liste de départ, relevée dans le planning ; elle se change dans l'onglet Alvéoles de l'espace Responsable */
const TAMPON = ["D1","D2"], SUR_PLACE = ["X1","X2","Y","Y3"];      // D1, D2 : la matière sort là puis est restockée ailleurs ; X1, X2, Y, Y3 : elle sort et reste là
const INIT = ["D","D1","D2","E1","E3","E6","E7","E8","E9","F","F1","F2","H","I1","I2","I3","I4","I5","I6 gauche","I6 droite","X1","X2","Y","Y2","Y3","Bi","Hutte"].map(id => TAMPON.includes(id) ? {id, tampon: 1} : {id});
/* « alv i6 coté droit » → « I6 droite » ; "" si ce n'est pas une alvéole (B35 est une benne) */
function code(t){
  const x = String(t || "").trim().replace(/^(?:en|sur|vers|puis)\s+/i, "").replace(/^alv(?:[ée]oles?)?\.?\s*/i, ""), m = /^([a-z]\d{0,2}|bi|hutte)(?:\s+(?:c[oô]t[ée]s?\s+)?(droite?|gauche))?$/i.exec(x);
  if (!m || /^b(\d+|m)$/i.test(m[1])) return ""; const c = m[1].length > 1 && !/\d/.test(m[1]) ? m[1].charAt(0).toUpperCase()+m[1].slice(1).toLowerCase() : m[1].toUpperCase();
  return c + (m[2] ? (/^g/i.test(m[2]) ? " gauche" : " droite") : "");
}
const morceau = p => { const s = p.trim(), c = code(s); if (c) return "alv "+c; if (/^(n°\s*)?\d{1,4}$/i.test(s) || /^b\s?\d{1,3}$/i.test(s)) return "Benne "+s; const m = /^(\S+)\s+(en\s+benne.*)$/i.exec(s); return m && code(m[1]) ? "alv "+code(m[1])+" "+m[2].charAt(0).toLowerCase()+m[2].slice(1) : s; };
/* texte affiché */
const texte = t => String(t || "").split(/(\s*(?:\bpuis\b|\+|\/)\s*)/i).map((p, i) => i % 2 ? (/puis/i.test(p) ? " puis " : p) : morceau(p)).join("");
/* texte enregistré : sans le mot « alv » */
const range = t => { t = String(t || "").trim(); return code(t) || t.split(/(\s*\bpuis\b\s*)/i).map((p, i) => i % 2 ? " puis " : code(p) || p.trim()).join(""); };
/* où la matière finit : « Benne puis I6 droit » → I6 droite */
const arrivee = t => { return code(String(t || "").split(/\bpuis\b/i).pop()); };
/* la liste : {id, tampon, fixe}. Une liste enregistrée avant la version 63 reçoit une fois les alvéoles de la L5 et perd K, L1, L2 */
function liste(p){ if (!p || !Array.isArray(p.items)) return INIT; if (p.v2) return p.items; const l = p.items.filter(x => !["K","L1","L2"].includes(x.id)); INIT.forEach(x => { if (/^(D1|D2|X1|X2|Y3)$/.test(x.id) && !l.some(y => y.id === x.id)) l.push(x); }); return l; }
const mots = t => String(t || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().split(/[^a-z0-9+-]+/).map(w => w.replace(/s$/, "")).filter(w => w && w !== "+");
/* « Zinc » convient à « Zinc 15 » ; « Zinc 15 » ne convient pas à « Zinc 6 » */
const convient = (fixe, m) => { const a = mots(fixe), b = mots(m); return a.length > 0 && a.every(w => b.includes(w)); };
/* l'alvéole réservée à cette matière, la plus précise d'abord */
const reservee = (l, m) => { const r = l.filter(x => x.fixe && !x.tampon && convient(x.fixe, m)).sort((a, b) => mots(b.fixe).length-mots(a.fixe).length)[0]; return r ? r.id : ""; };
const versAlv = k => SUR_PLACE.includes(k) ? k : "Benne puis "+k;
window.LIEUX = { INIT, liste, convient, reservee, versAlv, code, texte, range, arrivee };
})();
