// =====================================================================
// SOMIP Stock — Décades : « Saisie en grille » (même modèle que la feuille Excel).
// - grille éditable avec les mêmes colonnes que la feuille du site (Engin, Date, Heure, Distr, Km, Index début saisi, Index après…)
// - colonnes calculées en direct (client, catégorie, index avant, litres, décade, alertes) comme les colonnes grises d'Excel
// - collage direct depuis Excel (Ctrl+V), import d'un fichier Excel, lecture d'une photo (IA, via /api/lire-feuille)
// - les images jointes sont rattachées à chaque plein et à la décade
// =====================================================================
import React, { useState, useMemo, useRef, useDeferredValue } from "react";
import * as XLSX from "xlsx";
import { Camera, Plus, Trash2, Check, X, Upload, FileSpreadsheet, ImagePlus } from "lucide-react";
import { supabase } from "./supabaseClient.js";
import { calculerLignes, nombre, dateValide, heureEnSecondes, lireSaisiesSite, cleSaisie, serieEnDate, serieEnHeure } from "./decadeCalc.js";

const T = (v) => (v === null || v === undefined ? "" : String(v).trim());
const NORM = (s) => T(s).normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase().replace(/\s+/g, " ");
const p2 = (n) => String(n).padStart(2, "0");
const fmtN = (n) => (Number.isFinite(n) ? Math.round(n).toLocaleString("fr-FR") : "");
const isoVersFr = (iso) => (iso ? `${iso.slice(8, 10)}/${iso.slice(5, 7)}/${iso.slice(0, 4)}` : "");
const frVersIso = (s) => { const m = /^(\d{2})\/(\d{2})\/(\d{4})$/.exec(T(s)); return m ? `${m[3]}-${m[2]}-${m[1]}` : ""; };
const ent = (v) => (v === null || v === undefined ? null : Math.round(v));

// Colonnes dans l'ordre de la feuille Excel
const TOUTES = [
  { k: "engin", l: "Engin", w: 112, liste: "engins" },
  { k: "date", l: "Date", w: 92 },
  { k: "heure", l: "Heure", w: 58 },
  { k: "distr", l: "Distr", w: 118, liste: "distrs" },
  { k: "km", l: "Km", w: 82, num: true },
  { k: "indexDebut", l: "Index début saisi", w: 92, num: true },
  { k: "indexApres", l: "Index après", w: 92, num: true },
  { k: "distr2", l: "Distr 2", w: 118, liste: "distrs", deux: true },
  { k: "indexDebut2", l: "Index début saisi 2", w: 92, num: true, deux: true },
  { k: "indexApres2", l: "Index après 2", w: 92, num: true, deux: true },
  { k: "qte", l: "Qte saisie", w: 78, num: true },
  { k: "forcer", l: "Forcer décade", w: 56 },
  { k: "remarque", l: "Remarque", w: 140 },
];
const NOMS_COLONNES = {
  "engin": "engin", "date": "date", "heure": "heure", "distr": "distr", "km": "km", "index debut saisi": "indexDebut", "index apres": "indexApres",
  "distr 2": "distr2", "index debut saisi 2": "indexDebut2", "index apres 2": "indexApres2", "qte saisie": "qte", "qte": "qte", "quantite": "qte",
  "forcer decade": "forcer", "remarque": "remarque", "remarques": "remarque",
};
const CLES_DEUX = ["distr2", "indexDebut2", "indexApres2"];
const NB_VIDES = 12;

let compteur = 0;
const ligneVide = () => ({ uid: ++compteur, engin: "", date: "", heure: "", distr: "", km: "", indexDebut: "", indexApres: "", distr2: "", indexDebut2: "", indexApres2: "", qte: "", forcer: "", remarque: "" });
const contenu = (r) => TOUTES.some((c) => T(r[c.k]) !== "");

// --- normalisation des cellules (collage, import, saisie) ---
function normDate(v, annee) {
  const s = T(v);
  if (!s) return "";
  if (/^\d{5}(\.\d+)?$/.test(s)) { const iso = serieEnDate(Number(s)); return iso ? isoVersFr(iso) : s; }
  let m = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(s);
  if (m) return `${p2(m[3])}/${p2(m[2])}/${m[1]}`;
  m = /^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})/.exec(s);
  if (m) return `${p2(m[1])}/${p2(m[2])}/${m[3].length === 2 ? "20" + m[3] : m[3]}`;
  m = /^(\d{1,2})[/\-.](\d{1,2})$/.exec(s);
  if (m && annee) return `${p2(m[1])}/${p2(m[2])}/${annee}`;
  return s;
}
function normHeure(v) {
  const s = T(v);
  if (!s) return "";
  if (/^0[.,]\d+$/.test(s)) return serieEnHeure(Number(s.replace(",", ".")));
  let m = /^(\d{1,2})\s*[:hH]\s*(\d{2})/.exec(s);
  if (m) return `${p2(m[1])}:${m[2]}`;
  m = /^(\d{1,2})\s*[hH]$/.exec(s);
  if (m) return `${p2(m[1])}:00`;
  return s;
}
const normNombre = (v) => T(v).replace(/\s/g, "");
function normChamp(k, v, annee) {
  if (k === "date") return normDate(v, annee);
  if (k === "heure") return normHeure(v);
  if (["km", "indexDebut", "indexApres", "indexDebut2", "indexApres2", "qte"].includes(k)) return normNombre(v);
  if (k === "forcer") return T(v).replace(/\D/g, "").slice(0, 1);
  return T(v);
}

// Texte copié depuis Excel (tabulations + retours à la ligne, avec guillemets éventuels)
function lireTsv(texte) {
  const lignes = [];
  let ligne = [], cell = "", guillemets = false;
  for (let i = 0; i < texte.length; i++) {
    const ch = texte[i];
    if (guillemets) {
      if (ch === '"') { if (texte[i + 1] === '"') { cell += '"'; i++; } else guillemets = false; } else cell += ch;
    } else if (ch === '"' && cell === "") guillemets = true;
    else if (ch === "\t") { ligne.push(cell); cell = ""; }
    else if (ch === "\n" || ch === "\r") { if (ch === "\r" && texte[i + 1] === "\n") i++; ligne.push(cell); lignes.push(ligne); ligne = []; cell = ""; }
    else cell += ch;
  }
  if (cell !== "" || ligne.length) { ligne.push(cell); lignes.push(ligne); }
  while (lignes.length && lignes[lignes.length - 1].every((x) => T(x) === "")) lignes.pop();
  return lignes;
}

const versLigneObj = (r, site, i, photos) => ({
  id: `__g${r.uid}`, seq: 9e15 + i, site, engin: T(r.engin), date: frVersIso(normDate(r.date)), heure: normHeure(r.heure), distr: T(r.distr),
  km: ent(nombre(r.km)), indexDebut: ent(nombre(r.indexDebut)), indexApres: ent(nombre(r.indexApres)), distr2: T(r.distr2),
  indexDebut2: ent(nombre(r.indexDebut2)), indexApres2: ent(nombre(r.indexApres2)), qte: nombre(r.qte),
  forcer: [1, 2, 3].includes(Number(r.forcer)) ? Number(r.forcer) : null, remarque: T(r.remarque), photos: photos || [],
});
function erreurLigne(l) {
  if (!dateValide(l.date)) return "Date invalide (JJ/MM/AAAA)";
  if (l.heure && heureEnSecondes(l.heure) === null) return "Heure invalide";
  if (!l.engin) return "Engin manquant";
  if (l.qte !== null && !(l.qte > 0)) return "Quantité ≤ 0";
  if (l.km !== null && l.km < 0) return "Km négatif";
  if (l.indexApres === null && l.qte === null) return "Index après ou quantité manquant";
  return "";
}
const fichierEnBase64 = (f) => new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(String(r.result).split(",")[1]); r.onerror = rej; r.readAsDataURL(f); });

export default function GrilleSaisie({ C, site, mois, deuxIndex, params, distribs, engins, lignes, setLignes, setPhotosDecade, outils, uploadPhotos, resizeImageFile, flash, appendAudit, currentUserName, enginsSite, distrSite }) {
  const annee = mois.slice(0, 4);
  const colonnes = useMemo(() => TOUTES.filter((c) => deuxIndex || !c.deux), [deuxIndex]);
  const [rows, setRows] = useState(() => Array.from({ length: NB_VIDES }, ligneVide));
  const [images, setImages] = useState([]); // Files réduits, joints aux lignes enregistrées et à la décade
  const [joindre, setJoindre] = useState(true);
  const [etat, setEtat] = useState("");
  const [enCours, setEnCours] = useState(false);
  const [zone, setZone] = useState(false);
  const [texte, setTexte] = useState("");
  const tableRef = useRef(null);

  // --- calculs en direct (comme les colonnes grises d'Excel) ---
  const differe = useDeferredValue(rows);
  const brouillons = useMemo(() => differe.filter(contenu).map((r, i) => versLigneObj(r, site, i)), [differe, site]);
  const calc = useMemo(() => {
    if (!brouillons.length) return new Map();
    const res = calculerLignes([...lignes, ...brouillons], engins, distribs, params);
    return new Map(res.filter((r) => String(r.id).startsWith("__g")).map((r) => [r.id, r]));
  }, [brouillons, lignes, engins, distribs, params]);
  const erreurs = useMemo(() => new Map(brouillons.map((l) => [l.id, erreurLigne(l)])), [brouillons]);

  const nbContenu = rows.filter(contenu).length;
  const nbErreurs = brouillons.filter((l) => erreurs.get(l.id)).length;
  const nbAlertes = brouillons.filter((l) => !erreurs.get(l.id) && (calc.get(l.id)?.alertes || []).length).length;
  const totalLitres = brouillons.reduce((s, l) => { const r = calc.get(l.id); return s + (r && r.horsDecade !== "CHARGEMENT" && Number.isFinite(r.litres) ? r.litres : 0); }, 0);

  // --- manipulation de la grille ---
  const completer = (liste) => { const out = [...liste]; while (out.length < NB_VIDES) out.push(ligneVide()); return out; };
  const majCellule = (idx, k, v) => setRows((prev) => prev.map((r, i) => (i === idx ? { ...r, [k]: v } : r)));
  const normaliserCellule = (idx, k) => setRows((prev) => prev.map((r, i) => (i === idx ? { ...r, [k]: normChamp(k, r[k], annee) } : r)));
  const ajouterLignes = (n = 10) => setRows((prev) => [...prev, ...Array.from({ length: n }, ligneVide)]);
  const viderGrille = () => { if (nbContenu && !window.confirm("Vider toute la grille ? Les lignes non enregistrées seront perdues.")) return; setRows(completer([])); setImages([]); };
  const supprimerLigne = (idx) => setRows((prev) => completer(prev.filter((_, i) => i !== idx)));
  const aller = (r, c) => setTimeout(() => { const el = tableRef.current?.querySelector(`[data-cell="${r}-${c}"]`); if (el) { el.focus(); el.select?.(); } }, 0);

  const objetEnRow = (o) => {
    const r = ligneVide();
    for (const c of TOUTES) if (o[c.k] !== undefined && o[c.k] !== null) r[c.k] = normChamp(c.k, o[c.k], annee);
    if (!deuxIndex) for (const k of CLES_DEUX) r[k] = "";
    return r;
  };
  const ajouterALaFin = (nouvelles) => setRows((prev) => completer([...prev.filter(contenu), ...nouvelles]));

  // Insère des données collées à partir de la cellule (r, c)
  const insererTexte = (txt, r0, c0) => {
    let data = lireTsv(txt);
    if (!data.length) return;
    const ih = data.findIndex((ligne, i) => i < 4 && ligne.map(NORM).includes("engin") && ligne.map(NORM).includes("date"));
    let mapping;
    if (ih >= 0) { mapping = data[ih].map((x) => NOMS_COLONNES[NORM(x)] || null); data = data.slice(ih + 1); }
    else mapping = colonnes.slice(c0).map((c) => c.k);
    if (!mapping.some(Boolean)) { flash("Rien à coller : colonnes non reconnues.", "error"); return; }
    const sources = data.map((ligne) => { const o = {}; mapping.forEach((k, j) => { if (k && ligne[j] !== undefined) o[k] = ligne[j]; }); return o; }).filter((o) => Object.values(o).some((v) => T(v) !== ""));
    if (!sources.length) return;
    setRows((prev) => {
      const out = [...prev];
      sources.forEach((o, i) => {
        const idx = r0 + i;
        while (out.length <= idx) out.push(ligneVide());
        const cible = { ...out[idx] };
        for (const [k, v] of Object.entries(o)) { if (!deuxIndex && CLES_DEUX.includes(k)) continue; cible[k] = normChamp(k, v, annee); }
        out[idx] = cible;
      });
      return completer(out);
    });
    flash(`${sources.length} ligne(s) collée(s) dans la grille. Vérifier puis enregistrer.`);
  };

  const surCollage = (e, r, c) => {
    const txt = e.clipboardData?.getData("text/plain") || "";
    if (!/[\t\n\r]/.test(txt.replace(/[\r\n]+$/, ""))) return; // une seule valeur : collage normal
    e.preventDefault();
    insererTexte(txt, r, c);
  };

  const surTouche = (e, r, c) => {
    const el = e.target;
    const dernier = colonnes.length - 1;
    if (e.key === "Enter") { e.preventDefault(); const n = e.shiftKey ? Math.max(0, r - 1) : r + 1; if (n >= rows.length) ajouterLignes(5); aller(n, c); }
    else if (e.key === "ArrowDown" && !el.getAttribute("list")) { e.preventDefault(); if (r + 1 >= rows.length) ajouterLignes(5); aller(r + 1, c); }
    else if (e.key === "ArrowUp" && !el.getAttribute("list")) { e.preventDefault(); aller(Math.max(0, r - 1), c); }
    else if (e.key === "ArrowRight" && el.selectionStart === el.value.length && el.selectionEnd === el.value.length && c < dernier) { e.preventDefault(); aller(r, c + 1); }
    else if (e.key === "ArrowLeft" && el.selectionStart === 0 && el.selectionEnd === 0 && c > 0) { e.preventDefault(); aller(r, c - 1); }
    else if ((e.ctrlKey || e.metaKey) && (e.key === "d" || e.key === "D") && r > 0) { e.preventDefault(); const k = colonnes[c].k; setRows((prev) => prev.map((x, i) => (i === r ? { ...x, [k]: prev[r - 1][k] } : x))); }
  };

  // --- import d'un fichier Excel / CSV ---
  const importerFichier = async (fichier) => {
    setEtat("Lecture du fichier…");
    try {
      const wb = XLSX.read(await fichier.arrayBuffer(), { type: "array", cellDates: false });
      const aoaDe = (nom) => XLSX.utils.sheet_to_json(wb.Sheets[nom], { header: 1, raw: true, defval: null });
      const depuisEntete = (aoa) => { const i = aoa.findIndex((ligne, k) => k < 12 && (ligne || []).map(NORM).includes("engin") && (ligne || []).map(NORM).includes("date")); return i >= 0 ? aoa.slice(i) : aoa; };
      const ordre = [...(wb.SheetNames.includes(site) ? [site] : []), ...wb.SheetNames.filter((n) => n !== site)];
      let trouvees = [], nomFeuille = "";
      for (const nom of ordre) { const l = lireSaisiesSite(depuisEntete(aoaDe(nom)), site); if (l.length) { trouvees = l; nomFeuille = nom; break; } }
      if (!trouvees.length) throw new Error("Aucune ligne reconnue : le fichier doit avoir une ligne d'en-têtes avec « Engin » et « Date ».");
      ajouterALaFin(trouvees.map((l) => objetEnRow({ ...l, date: isoVersFr(l.date), forcer: l.forcer || "" })));
      flash(`${trouvees.length} ligne(s) lue(s) dans la feuille « ${nomFeuille} ». Vérifier puis enregistrer.`);
    } catch (e) { flash(e.message || "Lecture du fichier impossible.", "error"); }
    finally { setEtat(""); }
  };

  // --- lecture d'une photo (IA) ---
  const lirePhotos = async (fichiers) => {
    setEtat("Lecture de la photo… (10 à 40 secondes)");
    try {
      const { data: s } = await supabase.auth.getSession();
      for (const f of fichiers) {
        const reduit = await resizeImageFile(f);
        const base64 = await fichierEnBase64(reduit);
        const rep = await fetch("/api/lire-feuille", {
          method: "POST", headers: { "Content-Type": "application/json", Authorization: `Bearer ${s?.session?.access_token || ""}` },
          body: JSON.stringify({ image: base64, mediaType: reduit.type || "image/jpeg", site, deuxIndex, annee, engins: enginsSite.map((e) => e.engin), distribs: distrSite.map((d) => d.nom) }),
        });
        const data = await rep.json().catch(() => ({}));
        if (!rep.ok) throw new Error(data.error || "Lecture de la photo impossible.");
        const lues = (data.lignes || []).map(objetEnRow);
        if (!lues.length) { flash("Aucune ligne lisible sur cette photo.", "error"); continue; }
        ajouterALaFin(lues);
        setImages((p) => [...p, reduit]);
        flash(`${lues.length} ligne(s) lue(s) sur la photo : à vérifier attentivement avant d'enregistrer.`);
      }
    } catch (e) { flash(e.message || "Lecture impossible.", "error"); }
    finally { setEtat(""); }
  };

  // --- enregistrement ---
  const enregistrer = async () => {
    const valides = rows.filter(contenu).map((r, i) => ({ r, l: versLigneObj(r, site, i) })).filter((x) => !erreurLigne(x.l));
    if (!valides.length) { flash(nbErreurs ? "Aucune ligne valide : corriger les lignes en rouge." : "Rien à enregistrer.", "error"); return; }
    const avecAlertes = valides.filter((x) => (calc.get(x.l.id)?.alertes || []).length).length;
    if (avecAlertes && !window.confirm(`${avecAlertes} ligne(s) ont des alertes (colonne Alertes). Les enregistrer quand même ?`)) return;
    setEnCours(true);
    try {
      const existantes = new Set(lignes.filter((l) => l.site === site).map(cleSaisie));
      const vues = new Set();
      const aInserer = [], doublons = [];
      for (const x of valides) {
        const k = cleSaisie(x.l);
        if (existantes.has(k) || vues.has(k)) { doublons.push(x); continue; }
        vues.add(k); aInserer.push(x);
      }
      let urls = [];
      if (aInserer.length && joindre && images.length) {
        setEtat("Envoi des images…");
        urls = await uploadPhotos(images, `decades/${site.replace(/\s+/g, "_")}/${mois.slice(0, 7)}/pleins`);
      }
      const inseres = [];
      for (let i = 0; i < aInserer.length; i += 150) {
        setEtat(`Enregistrement ${Math.min(i + 150, aInserer.length)} / ${aInserer.length}…`);
        const lot = aInserer.slice(i, i + 150).map((x) => outils.ligneToRow({ ...x.l, photos: urls }, currentUserName));
        const { data, error } = await supabase.from("decade_lignes").insert(lot).select();
        if (error) throw error;
        inseres.push(...data);
      }
      if (inseres.length) setLignes((prev) => [...prev, ...inseres.map(outils.rowToLigne)]);

      // images -> décades concernées
      if (urls.length) {
        const groupes = new Set();
        for (const x of aInserer) { const c = calc.get(x.l.id); if (c && !c.horsDecade && c.decade && c.mois) groupes.add(`${c.mois}|${c.decade}`); }
        for (const g of groupes) {
          const [m, d] = g.split("|"); const dec = Number(d);
          const { data: ex } = await supabase.from("decade_photos").select("photo_urls").eq("site_key", site).eq("mois", m).eq("decade", dec).maybeSingle();
          const toutes = [...(ex?.photo_urls || []), ...urls];
          const { data: ligneP, error: errP } = await supabase.from("decade_photos").upsert({ site_key: site, mois: m, decade: dec, photo_urls: toutes, modified_by: "", modified_at: new Date().toISOString() }, { onConflict: "site_key,mois,decade" }).select().single();
          if (errP) throw errP;
          setPhotosDecade((prev) => [...prev.filter((p) => !(p.site === site && p.mois === m && p.decade === dec)), { id: ligneP.id, site, mois: m, decade: dec, photos: ligneP.photo_urls || [], note: ligneP.note || "" }]);
        }
      }

      const sauves = new Set([...aInserer, ...doublons].map((x) => x.r.uid));
      setRows((prev) => completer(prev.filter((r) => !sauves.has(r.uid))));
      if (urls.length) setImages([]);
      appendAudit?.("Décades", `Saisie en grille — ${site} : ${inseres.length} plein(s) enregistré(s)${doublons.length ? `, ${doublons.length} doublon(s) ignoré(s)` : ""}`);
      flash(`${inseres.length} plein(s) enregistré(s)${doublons.length ? ` · ${doublons.length} déjà présent(s), ignoré(s)` : ""}${nbErreurs ? ` · ${nbErreurs} ligne(s) à corriger restent dans la grille` : ""}.`);
    } catch (e) {
      console.error(e);
      flash(/row-level|permission/i.test(e.message || "") ? "Enregistrement refusé : réservé au Superviseur." : `Enregistrement interrompu : ${e.message || e}`, "error");
    } finally { setEnCours(false); setEtat(""); }
  };

  // --- affichage ---
  const styleInput = (c, mauvais) => ({ width: c.w, boxSizing: "border-box", padding: "5px 6px", fontSize: 12.5, border: `1px solid ${mauvais ? C.danger : C.border}`, borderRadius: 4, background: C.card, color: C.ink, textAlign: c.num ? "right" : "left", outline: "none" });
  const th = { position: "sticky", top: 0, background: C.card2, zIndex: 2, padding: "6px 6px", fontSize: 11, fontWeight: 700, color: C.sub, textAlign: "left", whiteSpace: "nowrap", borderBottom: `1px solid ${C.border}` };
  const thC = { ...th, background: C.card2, fontStyle: "italic" };
  const td = { padding: "2px 3px", verticalAlign: "middle" };
  const tdC = { padding: "2px 6px", fontSize: 12, color: C.sub, whiteSpace: "nowrap", verticalAlign: "middle" };

  return (
    <div className="somip-panel" style={{ padding: 14, marginBottom: 14 }}>
      <div style={{ fontSize: 13, fontWeight: 700, marginBottom: 4 }}>Saisie en grille — {site}</div>
      <p style={{ margin: "0 0 10px", fontSize: 12.5, color: C.sub, lineHeight: 1.5 }}>
        Même modèle que la feuille Excel. <b>Ctrl+V</b> dans une cellule colle une plage copiée depuis Excel (avec ou sans la ligne d'en-têtes) ; <b>Entrée</b> / flèches pour se déplacer, <b>Ctrl+D</b> recopie la cellule du dessus. Les colonnes en italique sont calculées automatiquement.
      </p>
      <div style={{ display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center", marginBottom: 10 }}>
        <label className="somip-btn somip-btn-secondary" style={{ fontSize: 12, padding: "7px 12px", cursor: "pointer", display: "inline-flex", gap: 6, alignItems: "center" }}>
          <FileSpreadsheet size={14} /> Importer un fichier Excel
          <input type="file" accept=".xlsx,.xlsm,.xls,.csv" style={{ display: "none" }} onChange={(e) => { const f = e.target.files?.[0]; if (f) importerFichier(f); e.target.value = ""; }} />
        </label>
        <label className="somip-btn somip-btn-secondary" style={{ fontSize: 12, padding: "7px 12px", cursor: "pointer", display: "inline-flex", gap: 6, alignItems: "center" }}>
          <Camera size={14} /> Lire une photo (saisie automatique)
          <input type="file" accept="image/*" multiple style={{ display: "none" }} onChange={(e) => { const f = Array.from(e.target.files || []); if (f.length) lirePhotos(f); e.target.value = ""; }} />
        </label>
        <label className="somip-btn somip-btn-secondary" style={{ fontSize: 12, padding: "7px 12px", cursor: "pointer", display: "inline-flex", gap: 6, alignItems: "center" }}>
          <ImagePlus size={14} /> Joindre une image (sans lecture)
          <input type="file" accept="image/*" multiple style={{ display: "none" }} onChange={async (e) => { const f = Array.from(e.target.files || []); e.target.value = ""; const red = await Promise.all(f.map((x) => resizeImageFile(x))); setImages((p) => [...p, ...red]); }} />
        </label>
        <button className="somip-btn somip-btn-secondary" style={{ fontSize: 12, padding: "7px 12px" }} onClick={() => setZone((v) => !v)}>{zone ? "Masquer la zone de collage" : "Zone de collage"}</button>
        <button className="somip-btn somip-btn-secondary" style={{ fontSize: 12, padding: "7px 12px" }} onClick={() => ajouterLignes(10)}><Plus size={13} /> 10 lignes</button>
        {nbContenu > 0 && <button className="somip-btn somip-btn-secondary" style={{ fontSize: 12, padding: "7px 12px" }} onClick={viderGrille}><Trash2 size={13} /> Vider</button>}
      </div>
      {etat && <div style={{ fontSize: 12.5, color: C.blue, marginBottom: 8 }}>{etat}</div>}

      {zone && (
        <div style={{ marginBottom: 10 }}>
          <textarea className="somip-input" rows={5} value={texte} onChange={(e) => setTexte(e.target.value)} placeholder="Coller ici les cellules copiées dans Excel (Ctrl+V), puis cliquer « Insérer dans la grille »." style={{ width: "100%", fontFamily: "monospace", fontSize: 12 }} />
          <button className="somip-btn somip-btn-primary" style={{ marginTop: 6, fontSize: 12 }} disabled={!texte.trim()} onClick={() => { const i = rows.filter(contenu).length; insererTexte(texte, i, 0); setTexte(""); setZone(false); }}>Insérer dans la grille</button>
        </div>
      )}

      {images.length > 0 && (
        <div style={{ marginBottom: 10 }}>
          <div style={{ display: "flex", gap: 6, flexWrap: "wrap", alignItems: "center" }}>
            {images.map((f, i) => (
              <div key={i} style={{ position: "relative" }}>
                <img src={URL.createObjectURL(f)} alt="" style={{ width: 54, height: 54, objectFit: "cover", borderRadius: 6, border: `1px solid ${C.blue}` }} />
                <button onClick={() => setImages((p) => p.filter((_, k) => k !== i))} style={{ position: "absolute", top: -6, right: -6, background: C.danger, border: "none", borderRadius: "50%", width: 18, height: 18, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center" }}><X size={11} color="#fff" /></button>
              </div>
            ))}
          </div>
          <label style={{ display: "flex", gap: 8, alignItems: "center", fontSize: 12.5, marginTop: 6 }}><input type="checkbox" checked={joindre} onChange={(e) => setJoindre(e.target.checked)} /> Joindre ces images à chaque plein enregistré et aux images de la décade</label>
        </div>
      )}

      <datalist id="dl-grille-engins">{enginsSite.map((e) => <option key={e.id} value={e.engin} />)}</datalist>
      <datalist id="dl-grille-distrs">{distrSite.map((d) => <option key={d.nom} value={d.nom} />)}</datalist>

      <div ref={tableRef} style={{ overflow: "auto", maxHeight: "68vh", border: `1px solid ${C.border}`, borderRadius: 8 }}>
        <table style={{ borderCollapse: "collapse", minWidth: "100%" }}>
          <thead>
            <tr>
              <th style={{ ...th, width: 28 }}>#</th>
              {colonnes.map((c) => <th key={c.k} style={th}>{c.l}</th>)}
              <th style={thC}>Client</th><th style={thC}>Cat.</th><th style={{ ...thC, textAlign: "right" }}>Index avant</th><th style={{ ...thC, textAlign: "right" }}>Litres</th><th style={thC}>Déc.</th><th style={thC}>Alertes</th><th style={th}></th>
            </tr>
          </thead>
          <tbody>
            {rows.map((r, i) => {
              const plein = contenu(r);
              const id = `__g${r.uid}`;
              const res = plein ? calc.get(id) : null;
              const err = plein ? erreurs.get(id) : "";
              const alertes = res?.alertes || [];
              return (
                <tr key={r.uid} style={{ background: err ? "rgba(239,83,80,.12)" : alertes.length ? "rgba(239,83,80,.06)" : res?.horsDecade ? C.card2 : undefined }}>
                  <td style={{ ...tdC, textAlign: "right", width: 28 }}>{i + 1}</td>
                  {colonnes.map((c, ci) => (
                    <td key={c.k} style={td}>
                      <input data-cell={`${i}-${ci}`} value={r[c.k]} list={c.liste ? `dl-grille-${c.liste}` : undefined} autoComplete="off" inputMode={c.num ? "decimal" : undefined}
                        placeholder={c.k === "date" ? "JJ/MM/AAAA" : c.k === "heure" ? "HH:MM" : undefined}
                        style={styleInput(c, err && ((c.k === "date" && /Date/.test(err)) || (c.k === "engin" && /Engin/.test(err)) || (c.k === "heure" && /Heure/.test(err)) || (c.k === "indexApres" && /Index/.test(err)) || (c.k === "qte" && /Quantité/.test(err)) || (c.k === "km" && /Km/.test(err))))}
                        onChange={(e) => majCellule(i, c.k, e.target.value)} onBlur={() => normaliserCellule(i, c.k)}
                        onPaste={(e) => surCollage(e, i, ci)} onKeyDown={(e) => surTouche(e, i, ci)} />
                    </td>
                  ))}
                  <td style={tdC}>{res?.client || ""}</td>
                  <td style={tdC}>{res?.categorie || ""}</td>
                  <td style={{ ...tdC, textAlign: "right" }}>{res ? fmtN(res.indexAvant) : ""}</td>
                  <td style={{ ...tdC, textAlign: "right", fontWeight: 700, color: C.ink }}>{res ? fmtN(res.litres) : ""}</td>
                  <td style={tdC}>{res ? (res.horsDecade ? "CHARG." : res.decade ?? "") : ""}</td>
                  <td style={{ ...tdC, whiteSpace: "normal", minWidth: 150 }}>
                    {err && <span style={{ fontSize: 10.5, fontWeight: 700, color: C.danger }}>{err}</span>}
                    {!err && alertes.map((a) => <span key={a} style={{ display: "inline-block", fontSize: 10.5, fontWeight: 700, color: C.danger, border: `1px solid ${C.danger}`, borderRadius: 4, padding: "0 4px", margin: "1px 3px 1px 0", whiteSpace: "nowrap" }}>{a}</span>)}
                  </td>
                  <td style={td}>{plein && <button title="Supprimer cette ligne" onClick={() => supprimerLigne(i)} style={{ background: "none", border: "none", cursor: "pointer", color: C.danger }}><X size={14} /></button>}</td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>

      <div style={{ display: "flex", gap: 14, flexWrap: "wrap", alignItems: "center", marginTop: 12 }}>
        <button className="somip-btn somip-btn-primary" disabled={enCours || !nbContenu} onClick={enregistrer}><Check size={14} /> {enCours ? "Enregistrement…" : `Enregistrer ${nbContenu - nbErreurs > 0 ? nbContenu - nbErreurs : ""} ligne(s)`}</button>
        <span style={{ fontSize: 12.5, color: C.sub }}>
          {nbContenu} ligne(s) · <b style={{ color: C.ink }}>{fmtN(totalLitres) || 0} L</b> (hors chargements)
          {nbAlertes > 0 && <> · <b style={{ color: C.danger }}>{nbAlertes} avec alertes</b></>}
          {nbErreurs > 0 && <> · <b style={{ color: C.danger }}>{nbErreurs} à corriger</b></>}
        </span>
      </div>
    </div>
  );
}
