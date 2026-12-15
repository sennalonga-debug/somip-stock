// =====================================================================
// SOMIP Stock — Traitement des décades (calculs)
// Reprend à l'identique les règles du classeur « SAISIE DES DÉCADES — 8 SITES EXTERNALISÉS » :
//   • index AVANT = index APRÈS du plein précédent du même distributeur, sur TOUS les sites
//     (ordre date + heure) ; « Index début saisi » le remplace pour la ligne ;
//   • litres = index après − index avant (somme des 2 compteurs pour CMM et AMD LIPAKA) ;
//   • client / catégorie / imputation / capacité repris de la base des engins ;
//   • produit et origine repris du distributeur (« TRANSFERT <site> » si autre site) ;
//   • CHARGEMENT (camion laitier chargé à la pompe) = hors décade ;
//   • mêmes alertes que le classeur.
// Fonctions pures (aucun accès réseau) : testables sans l'application.
// =====================================================================

export const SITES_DECADE = ["OKOUMA", "PREHOMO", "AMD LIPAKA", "SETRAG FCV", "BENGUIA", "CIM", "GARE TRACTION", "CMM"];
export const SITES_DEUX_INDEX = ["AMD LIPAKA", "CMM"];
export const MOIS_LIBELLES = ["JANVIER", "FÉVRIER", "MARS", "AVRIL", "MAI", "JUIN", "JUILLET", "AOÛT", "SEPTEMBRE", "OCTOBRE", "NOVEMBRE", "DÉCEMBRE"];

const isNum = (v) => typeof v === "number" && Number.isFinite(v);
export const nombre = (v) => {
  if (v === null || v === undefined || v === "") return null;
  const n = typeof v === "number" ? v : Number(String(v).replace(/\s/g, "").replace(",", "."));
  return Number.isFinite(n) ? n : null;
};
const txt = (v) => (v === null || v === undefined ? "" : String(v).trim());
export const cle = (v) => txt(v).replace(/\s+/g, " ").toUpperCase();

// "HH:MM" ou "HH:MM:SS" -> secondes ; null si absent / invalide
export function heureEnSecondes(h) {
  const s = txt(h);
  if (!s) return null;
  const m = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/.exec(s);
  if (!m) return null;
  const hh = +m[1], mm = +m[2], ss = m[3] ? +m[3] : 0;
  if (hh > 23 || mm > 59 || ss > 59) return null;
  return hh * 3600 + mm * 60 + ss;
}
export function dateValide(d) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(txt(d))) return false;
  const [y, m, j] = d.split("-").map(Number);
  const dt = new Date(Date.UTC(y, m - 1, j));
  return dt.getUTCFullYear() === y && dt.getUTCMonth() === m - 1 && dt.getUTCDate() === j;
}
const jourEnSecondes = (d) => {
  const [y, m, j] = d.split("-").map(Number);
  return Date.UTC(y, m - 1, j) / 1000;
};
export const moisDe = (d) => (dateValide(d) ? `${d.slice(0, 7)}-01` : "");
export function decadeDe(d) {
  if (!dateValide(d)) return null;
  const j = +d.slice(8, 10);
  return j <= 10 ? 1 : j <= 20 ? 2 : 3;
}
export function bornesDecade(mois, decade) {
  // mois = "YYYY-MM-01" ou "YYYY-MM"
  const [y, m] = mois.split("-").map(Number);
  const dernier = new Date(Date.UTC(y, m, 0)).getUTCDate();
  const p = (n) => String(n).padStart(2, "0");
  const debut = decade === 1 ? 1 : decade === 2 ? 11 : 21;
  const fin = decade === 1 ? 10 : decade === 2 ? 20 : dernier;
  return { debut: `${y}-${p(m)}-${p(debut)}`, fin: `${y}-${p(m)}-${p(fin)}` };
}
export const titreDecade = (site, mois, decade) => {
  const [y, m] = mois.split("-").map(Number);
  return `CARB. ${site} — DÉCADE N° ${decade} — ${MOIS_LIBELLES[m - 1]} ${y}`;
};

// ---------------------------------------------------------------------
// Calcul de toutes les lignes (tous sites ensemble, car les index se chaînent entre sites).
//   lignes   : [{ id, site, engin, date, heure, distr, km, indexDebut, indexApres, distr2, indexDebut2,
//                 indexApres2, qte, forcer, remarque, seq }]
//   engins   : [{ site, engin, client, categorie, imput, capacite, controleKm, chargement }]
//   distribs : [{ nom, type, siteOrigine, produit, indexInitial }]
//   params   : { [site]: { clientDefaut, distrDefaut, prodDefaut, kmObligatoire, seuilSautKm, tolerance, indexPompeInitial } }
// Renvoie un tableau de lignes enrichies (même objet + champs calculés), trié par ordre chronologique.
// ---------------------------------------------------------------------
export function calculerLignes(lignes, engins, distribs, params) {
  const baseMap = new Map();
  for (const e of engins || []) if (!baseMap.has(`${e.site}|${cle(e.engin)}`)) baseMap.set(`${e.site}|${cle(e.engin)}`, e); // doublon en base : la 1re ligne fait foi
  const distMap = new Map();
  for (const d of distribs || []) if (!distMap.has(cle(d.nom))) distMap.set(cle(d.nom), d);
  const rangSite = (s) => Math.max(1, SITES_DECADE.indexOf(s) + 1);

  const rows = (lignes || []).map((l, i) => {
    const horodatage = dateValide(l.date) ? jourEnSecondes(l.date) + (heureEnSecondes(l.heure) ?? 0) : null;
    const distr = txt(l.distr), distr2 = txt(l.distr2);
    return {
      ...l,
      _i: i,
      km: nombre(l.km), indexDebut: nombre(l.indexDebut), indexApres: nombre(l.indexApres),
      indexDebut2: nombre(l.indexDebut2), indexApres2: nombre(l.indexApres2), qte: nombre(l.qte),
      forcer: [1, 2, 3].includes(Number(l.forcer)) ? Number(l.forcer) : null,
      horodatage,
      cleCompteur: distr ? cle(distr) : `${l.site}|POMPE`,
      cleCompteur2: distr2 ? cle(distr2) : "",
      mois: moisDe(l.date),
    };
  });
  // Ordre : horodatage, puis rang du site, puis ordre de saisie (seq).
  const ordonnees = rows.filter((r) => r.horodatage !== null)
    .sort((a, b) => a.horodatage - b.horodatage || rangSite(a.site) - rangSite(b.site) || (a.seq ?? a._i) - (b.seq ?? b._i));
  ordonnees.forEach((r, k) => { r.ordre = k + 1; });

  // --- Index avant (chaîne par distributeur, tous sites confondus) ---
  const dernier = new Map(); // cle compteur -> index après du dernier plein
  for (const r of ordonnees) {
    const distrVide = !txt(r.distr);
    const pasDePrec = distrVide && !isNum(r.indexApres);
    // compteur 1
    if (isNum(r.indexDebut)) r.indexAvant = r.indexDebut;
    else if (pasDePrec) r.indexAvant = null;
    else if (dernier.has(r.cleCompteur)) r.indexAvant = dernier.get(r.cleCompteur);
    else {
      const d = distMap.get(r.cleCompteur);
      if (!distrVide && d && isNum(nombre(d.indexInitial))) r.indexAvant = nombre(d.indexInitial);
      else if (distrVide && isNum(nombre(params?.[r.site]?.indexPompeInitial))) r.indexAvant = nombre(params[r.site].indexPompeInitial);
      else r.indexAvant = null;
    }
    // compteur 2
    if (!r.cleCompteur2) r.indexAvant2 = null;
    else if (isNum(r.indexDebut2)) r.indexAvant2 = r.indexDebut2;
    else if (dernier.has(r.cleCompteur2)) r.indexAvant2 = dernier.get(r.cleCompteur2);
    else {
      const d = distMap.get(r.cleCompteur2);
      r.indexAvant2 = d && isNum(nombre(d.indexInitial)) ? nombre(d.indexInitial) : null;
    }
    // mise à jour de la chaîne (index après renseignés seulement) : somme si les deux compteurs sont le même
    const maj = new Map();
    if (isNum(r.indexApres)) maj.set(r.cleCompteur, (maj.get(r.cleCompteur) || 0) + r.indexApres);
    if (isNum(r.indexApres2) && r.cleCompteur2) maj.set(r.cleCompteur2, (maj.get(r.cleCompteur2) || 0) + r.indexApres2);
    for (const [k, v] of maj) dernier.set(k, v);
  }
  for (const r of rows) { if (r.horodatage === null) { r.indexAvant = isNum(r.indexDebut) ? r.indexDebut : null; r.indexAvant2 = isNum(r.indexDebut2) ? r.indexDebut2 : null; } }

  // --- Champs dérivés ---
  for (const r of rows) {
    const p = params?.[r.site] || {};
    const eng = txt(r.engin) ? baseMap.get(`${r.site}|${cle(r.engin)}`) : null;
    const dist = txt(r.distr) ? distMap.get(cle(r.distr)) : null;
    r.engInconnu = !!txt(r.engin) && !eng;
    r.client = !txt(r.engin) ? "" : eng ? (txt(eng.client) || txt(p.clientDefaut)) : "À AJOUTER EN BASE";
    r.categorie = !txt(r.engin) ? "" : eng ? txt(eng.categorie) : "À AJOUTER EN BASE";
    r.imput = eng && isNum(nombre(eng.imput)) ? nombre(eng.imput) : null;
    r.capacite = eng && nombre(eng.capacite) ? nombre(eng.capacite) : null;
    r.controleKm = eng ? eng.controleKm !== false : true;
    r.horsDecade = eng && eng.chargement ? "CHARGEMENT" : "";
    r.prod = (!txt(r.engin) && r.horodatage === null) ? "" : (dist && txt(dist.produit)) ? txt(dist.produit) : txt(p.prodDefaut);
    r.origine = dist && txt(dist.siteOrigine) && txt(dist.siteOrigine) !== r.site ? `TRANSFERT ${txt(dist.siteOrigine)}` : r.prod;
    r.distrAffiche = txt(r.distr) || txt(p.distrDefaut);
    r.decade = r.horodatage === null ? null : (r.forcer || decadeDe(r.date));
    const d1 = isNum(r.indexAvant) && isNum(r.indexApres) ? r.indexApres - r.indexAvant : null;
    const d2 = isNum(r.indexAvant2) && isNum(r.indexApres2) ? r.indexApres2 - r.indexAvant2 : null;
    r.diffIndex = d1 === null && d2 === null ? null : (d1 || 0) + (d2 || 0);
    r.litres = r.diffIndex;
    r.cleDoublon = !txt(r.engin) || r.horodatage === null ? "" : `${cle(r.engin)}|${r.horodatage}${heureEnSecondes(r.heure) !== null ? "" : `|${r.litres ?? ""}`}`;
  }
  // Km précédent (même engin, même site, ordre antérieur)
  const dernierKm = new Map();
  for (const r of ordonnees) {
    const k = `${r.site}|${cle(r.engin)}`;
    const prec = txt(r.engin) ? dernierKm.get(k) : undefined;
    r.kmPrecedent = prec && isNum(r.km) && r.km !== 0 && prec.km ? prec.km : null;
    if (txt(r.engin)) dernierKm.set(k, { km: r.km || 0 });
  }
  for (const r of rows) if (r.horodatage === null) r.kmPrecedent = null;

  // Doublons (par site)
  const cptDoublon = new Map();
  for (const r of rows) if (r.cleDoublon) cptDoublon.set(`${r.site}|${r.cleDoublon}`, (cptDoublon.get(`${r.site}|${r.cleDoublon}`) || 0) + 1);

  // --- Alertes ---
  for (const r of rows) {
    const p = params?.[r.site] || {};
    const tolerance = isNum(nombre(p.tolerance)) ? nombre(p.tolerance) : 0.05;
    const seuilKm = isNum(nombre(p.seuilSautKm)) ? nombre(p.seuilSautKm) : 1000;
    const vide = r.horodatage === null && !txt(r.engin) && r.qte === null && !isNum(r.indexApres) && !isNum(r.indexApres2);
    const al = [];
    if (!vide) {
      if (r.horodatage === null) al.push("DATE MANQUANTE");
      if (!txt(r.engin)) al.push("ENGIN MANQUANT");
      else if (r.engInconnu) al.push("ENGIN INCONNU (à ajouter en BASE)");
      if (txt(r.distr) && !distMap.has(cle(r.distr))) al.push("DISTRIBUTEUR INCONNU");
      if (!isNum(r.litres)) al.push("INDEX MANQUANT (ligne non comptée dans la décade)");
      else if (r.litres <= 0) al.push("DIFF INDEX ≤ 0");
      if (isNum(r.litres) && isNum(r.capacite) && r.litres > r.capacite * (1 + tolerance)) al.push("QTE > RÉSERVOIR");
      if (p.kmObligatoire && r.controleKm && txt(r.engin) && !(r.km || 0)) al.push("KM MANQUANT");
      if (r.controleKm && isNum(r.kmPrecedent)) {
        if (r.km < r.kmPrecedent) al.push("KM < PRÉCÉDENT");
        else if (r.km - r.kmPrecedent > seuilKm) al.push("SAUT KM");
      }
      if (r.cleDoublon && cptDoublon.get(`${r.site}|${r.cleDoublon}`) > 1) al.push("DOUBLON");
      if (isNum(r.qte) && isNum(r.diffIndex) && Math.abs(r.qte - r.diffIndex) > 0.5) al.push(`ÉCART INDEX / QTE (${Math.round(r.diffIndex - r.qte)} L)`);
      if (isNum(r.indexApres) && isNum(r.indexAvant) && r.indexApres < r.indexAvant) al.push("INDEX APRÈS < AVANT");
      if (isNum(r.indexApres2) && isNum(r.indexAvant2) && r.indexApres2 < r.indexAvant2) al.push("INDEX 2 APRÈS < AVANT");
      if (txt(r.distr2) && !isNum(r.indexApres2)) al.push("INDEX APRÈS 2 MANQUANT");
      if (txt(r.distr2) && cle(r.distr2) === cle(r.distr)) al.push("COMPTEUR 2 = COMPTEUR 1");
    }
    r.alertes = al;
    r.alertesTexte = al.map((a) => `• ${a}`).join(" ");
  }
  return rows.sort((a, b) => (a.horodatage ?? Infinity) - (b.horodatage ?? Infinity) || (a.ordre ?? 0) - (b.ordre ?? 0));
}

// Lignes comptées dans une décade (hors chargements), dans l'ordre d'extraction (N° 1, 2, 3…).
export function lignesDecade(rows, site, mois, decade) {
  return rows
    .filter((r) => r.site === site && r.mois === mois && r.decade === decade && r.horsDecade !== "CHARGEMENT")
    .sort((a, b) => (a.ordre ?? 0) - (b.ordre ?? 0));
}

// ---------------------------------------------------------------------
// Synthèse d'une décade pour un site : KPI, récap par jour, index par distributeur, TCD.
// ---------------------------------------------------------------------
export function syntheseDecade(rows, site, mois, decade, distribs) {
  const toutes = rows.filter((r) => r.site === site && r.mois === mois && r.decade === decade);
  const comptees = toutes.filter((r) => r.horsDecade !== "CHARGEMENT");
  const chargements = toutes.filter((r) => r.horsDecade === "CHARGEMENT");
  const somme = (a) => a.reduce((s, r) => s + (isNum(r.litres) ? r.litres : 0), 0);
  const total = somme(comptees);
  const transferts = somme(comptees.filter((r) => r.origine.startsWith("TRANSFERT")));
  const chargementsL = somme(chargements);
  const nbPleins = comptees.filter((r) => isNum(r.litres) && r.litres > 0).length;
  const nbAlertes = comptees.filter((r) => r.alertes.length > 0).length;

  // Index par distributeur (début = plus petit index avant > 0, fin = plus grand index après)
  const noms = new Map();
  const ordreDist = new Map((distribs || []).map((d, i) => [cle(d.nom), i]));
  const ajoute = (nom) => { const k = cle(nom); if (k && !noms.has(k)) noms.set(k, txt(nom)); };
  for (const r of toutes) { ajoute(r.distr); ajoute(r.distr2); }
  const index = [...noms.entries()].map(([k, nom]) => {
    let min = Infinity, max = -Infinity, saisis = 0, charg = 0;
    for (const r of toutes) {
      if (cle(r.distr) === k) {
        if (isNum(r.indexAvant) && r.indexAvant > 0) min = Math.min(min, r.indexAvant);
        if (isNum(r.indexApres)) max = Math.max(max, r.indexApres);
        if (isNum(r.indexAvant) && r.indexAvant > 0 && isNum(r.indexApres) && r.indexApres > 0) saisis += r.indexApres - r.indexAvant;
        if (r.horsDecade === "CHARGEMENT" && isNum(r.litres)) charg += r.litres;
      }
      if (cle(r.distr2) === k) {
        if (isNum(r.indexAvant2) && r.indexAvant2 > 0) min = Math.min(min, r.indexAvant2);
        if (isNum(r.indexApres2)) max = Math.max(max, r.indexApres2);
        if (isNum(r.indexAvant2) && r.indexAvant2 > 0 && isNum(r.indexApres2) && r.indexApres2 > 0) saisis += r.indexApres2 - r.indexAvant2;
      }
    }
    const debut = min === Infinity ? null : min, fin = max === -Infinity ? null : max;
    const litresCompteur = debut !== null && fin !== null ? fin - debut : null;
    return { distributeur: nom, indexDebut: debut, indexFin: fin, litresCompteur, litresSaisis: saisis, ecart: litresCompteur === null ? null : litresCompteur - saisis, chargements: charg, _o: ordreDist.get(k) ?? 999 };
  }).sort((a, b) => a._o - b._o || a.distributeur.localeCompare(b.distributeur));
  const litresCompteurs = index.reduce((s, x) => s + (x.litresCompteur || 0), 0);
  const ecartCompteurs = litresCompteurs === 0 ? null : litresCompteurs - total - chargementsL;

  // Récap par jour
  const { debut, fin } = bornesDecade(mois, decade);
  const jours = [];
  for (let d = debut; d <= fin;) {
    const lj = comptees.filter((r) => r.date === d);
    jours.push({ date: d, litres: somme(lj), transfert: somme(lj.filter((r) => r.origine.startsWith("TRANSFERT"))), nbPleins: lj.filter((r) => isNum(r.litres) && r.litres > 0).length });
    const dt = new Date(Date.parse(`${d}T00:00:00Z`) + 86400000);
    d = dt.toISOString().slice(0, 10);
  }

  // TCD Jour × client
  const tcdJour = [];
  for (const j of jours) {
    const lj = comptees.filter((r) => r.date === j.date && isNum(r.litres));
    if (!lj.length) continue;
    const parClient = new Map();
    for (const r of lj) parClient.set(r.client || "—", (parClient.get(r.client || "—") || 0) + r.litres);
    tcdJour.push({ date: j.date, clients: [...parClient.entries()].sort((a, b) => a[0].localeCompare(b[0])), total: [...parClient.values()].reduce((s, v) => s + v, 0) });
  }
  // TCD Engins : catégorie > engin
  const parCat = new Map();
  for (const r of comptees) {
    if (!isNum(r.litres)) continue;
    const c = r.categorie || "—", e = txt(r.engin) || "—";
    if (!parCat.has(c)) parCat.set(c, new Map());
    const m = parCat.get(c);
    const x = m.get(e) || { litres: 0, pleins: 0 };
    x.litres += r.litres; x.pleins += r.litres > 0 ? 1 : 0;
    m.set(e, x);
  }
  const tcdEngins = [...parCat.entries()].sort((a, b) => a[0].localeCompare(b[0])).map(([cat, m]) => ({
    categorie: cat,
    engins: [...m.entries()].sort((a, b) => a[0].localeCompare(b[0], "fr", { numeric: false })).map(([engin, x]) => ({ engin, ...x })),
  }));
  // TCD Distributeurs : distr > origine
  const parDist = new Map();
  for (const r of comptees) {
    if (!isNum(r.litres)) continue;
    const dn = txt(r.distr) || "—";
    if (!parDist.has(dn)) parDist.set(dn, new Map());
    const m = parDist.get(dn);
    const o = r.origine || "—";
    const x = m.get(o) || { litres: 0, min: Infinity, max: -Infinity };
    x.litres += r.litres;
    if (isNum(r.indexAvant) && r.indexAvant > 0) x.min = Math.min(x.min, r.indexAvant);
    if (isNum(r.indexApres)) x.max = Math.max(x.max, r.indexApres);
    m.set(o, x);
  }
  const tcdDistrib = [...parDist.entries()].sort((a, b) => a[0].localeCompare(b[0])).map(([distr, m]) => ({
    distr,
    origines: [...m.entries()].sort((a, b) => a[0].localeCompare(b[0])).map(([origine, x]) => ({ origine, litres: x.litres, min: x.min === Infinity ? null : x.min, max: x.max === -Infinity ? null : x.max })),
  }));

  return { site, mois, decade, total, transferts, chargements: chargementsL, nbPleins, nbLignes: comptees.length, nbAlertes, litresCompteurs, ecartCompteurs, index, jours, tcdJour, tcdEngins, tcdDistrib, lignes: comptees.sort((a, b) => (a.ordre ?? 0) - (b.ordre ?? 0)) };
}

// Tableau de bord du mois : une ligne par site, avec D1/D2/D3.
export function tableauDeBordMois(rows, mois, params) {
  return SITES_DECADE.map((site) => {
    const ls = rows.filter((r) => r.site === site && r.mois === mois);
    const comptees = ls.filter((r) => r.horsDecade !== "CHARGEMENT");
    const s = (a) => a.reduce((t, r) => t + (isNum(r.litres) ? r.litres : 0), 0);
    const d = [1, 2, 3].map((n) => s(comptees.filter((r) => r.decade === n)));
    const total = d[0] + d[1] + d[2];
    const charg = s(ls.filter((r) => r.horsDecade === "CHARGEMENT"));
    const doublons = comptees.filter((r) => r.alertes.includes("DOUBLON")).length;
    const toutesAlertes = rows.filter((r) => r.site === site && r.alertes.length > 0 && r.horsDecade !== "CHARGEMENT").length;
    return {
      site, d1: d[0], d2: d[1], d3: d[2], total,
      nbPleins: comptees.filter((r) => isNum(r.litres) && r.litres > 0).length,
      transfert: s(comptees.filter((r) => r.origine.startsWith("TRANSFERT"))),
      chargements: charg,
      nbAlertes: comptees.filter((r) => r.alertes.length > 0).length,
      doublons, toutesAlertes,
    };
  });
}

// ---------------------------------------------------------------------
// Import du classeur Excel (tableaux de valeurs « ligne par ligne », ex. XLSX.utils.sheet_to_json(ws,{header:1,raw:true})).
// ---------------------------------------------------------------------
export const serieEnDate = (v) => {
  if (v === null || v === undefined || v === "") return "";
  if (typeof v === "number") return new Date(Math.round((v - 25569) * 86400) * 1000).toISOString().slice(0, 10);
  const s = String(v).trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})/.exec(s);
  return m ? `${m[3]}-${m[2].padStart(2, "0")}-${m[1].padStart(2, "0")}` : "";
};
export const serieEnHeure = (v) => {
  if (v === null || v === undefined || v === "") return "";
  if (typeof v === "number") {
    const sec = Math.round((v % 1) * 86400);
    const p = (n) => String(n).padStart(2, "0");
    return `${p(Math.floor(sec / 3600) % 24)}:${p(Math.floor((sec % 3600) / 60))}`;
  }
  const m = /^(\d{1,2}):(\d{2})/.exec(String(v).trim());
  return m ? `${m[1].padStart(2, "0")}:${m[2]}` : "";
};
const ouiNon = (v) => cle(v) === "OUI";

export function lireParametres(aoa) {
  const params = {}, distribs = [];
  const iEnt = aoa.findIndex((r) => r && r[0] === "N°" && r[1] === "Site");
  if (iEnt < 0) return { params, distribs };
  for (let i = iEnt + 1; i < aoa.length; i++) {
    const r = aoa[i] || [];
    if (r[1] && SITES_DECADE.includes(txt(r[1]))) {
      params[txt(r[1])] = {
        clientDefaut: txt(r[2]), distrDefaut: txt(r[3]), prodDefaut: txt(r[4]), kmObligatoire: ouiNon(r[5]),
        seuilSautKm: nombre(r[6]) ?? 1000, tolerance: nombre(r[7]) ?? 0.05, indexPompeInitial: nombre(r[8]), remarque: txt(r[9]),
        deuxIndex: SITES_DEUX_INDEX.includes(txt(r[1])),
      };
    }
    if (r[11]) distribs.push({ nom: txt(r[11]), type: txt(r[12]), siteOrigine: txt(r[13]), produit: txt(r[14]), indexInitial: nombre(r[15]), remarque: txt(r[16]), sitesServis: txt(r[17]) });
  }
  return { params, distribs };
}
export function lireBaseEngins(aoa) {
  const out = [];
  for (let i = 1; i < (aoa || []).length; i++) {
    const r = aoa[i] || [];
    if (!r[0] || !r[1] || !SITES_DECADE.includes(txt(r[0]))) continue;
    out.push({
      site: txt(r[0]), engin: txt(r[1]), client: txt(r[2]), categorie: txt(r[3]), imput: nombre(r[4]), capacite: nombre(r[5]),
      controleKm: cle(r[6]) !== "NON", chargement: ouiNon(r[7]), typeEquipement: txt(r[8]), modele: txt(r[9]), remarque: txt(r[10]),
    });
  }
  return out;
}
// Feuille d'un site : seules les colonnes saisies sont reprises (les autres se recalculent).
export function lireSaisiesSite(aoa, site) {
  const out = [];
  if (!aoa || !aoa.length) return out;
  const ent = (aoa[0] || []).map(txt);
  const col = (nom, occ = 1) => { let n = 0; for (let i = 0; i < ent.length; i++) if (ent[i] === nom && ++n === occ) return i; return -1; };
  const c = {
    engin: col("Engin"), date: col("Date"), heure: col("Heure"), distr: col("Distr"), km: col("Km"), debut: col("Index début saisi"),
    apres: col("Index après"), distr2: col("Distr 2"), debut2: col("Index début saisi 2"), apres2: col("Index après 2"),
    qte: col("Qte saisie"), forcer: col("Forcer décade"), rem: col("Remarque"),
  };
  if (c.engin < 0 || c.date < 0) return out;
  const g = (r, i) => (i >= 0 ? r[i] : null);
  for (let i = 1; i < aoa.length; i++) {
    const r = aoa[i] || [];
    const date = serieEnDate(g(r, c.date));
    const engin = txt(g(r, c.engin));
    if (!date && !engin) continue;
    out.push({
      site, engin, date, heure: serieEnHeure(g(r, c.heure)), distr: txt(g(r, c.distr)), km: nombre(g(r, c.km)),
      indexDebut: nombre(g(r, c.debut)), indexApres: nombre(g(r, c.apres)), distr2: txt(g(r, c.distr2)),
      indexDebut2: nombre(g(r, c.debut2)), indexApres2: nombre(g(r, c.apres2)), qte: nombre(g(r, c.qte)),
      forcer: nombre(g(r, c.forcer)), remarque: txt(g(r, c.rem)),
    });
  }
  return out;
}
// Clé d'identité d'une saisie, pour ne pas importer deux fois la même ligne.
export const cleSaisie = (l) => [l.site, cle(l.engin), l.date, l.heure || "", cle(l.distr), l.indexApres ?? "", l.indexApres2 ?? "", l.qte ?? "", l.km ?? ""].join("|");
