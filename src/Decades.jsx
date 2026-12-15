// =====================================================================
// SOMIP Stock — Décades : saisie des pleins des 8 sites externalisés, contrôles, tableau de bord,
// extraction Excel / PDF et import du classeur « SAISIE DES DÉCADES ».
// Les calculs (index chaînés, alertes…) sont dans decadeCalc.js ; la mise en forme des fichiers dans decadeExport.js.
// Écriture réservée au Superviseur (canManage) ; lecture pour les autres comptes autorisés.
// =====================================================================
import React, { useState, useMemo, useEffect, useRef, useCallback } from "react";
import * as XLSX from "xlsx";
import { Camera, Trash2, Pencil, Download, FileSpreadsheet, FileText, Upload, AlertTriangle, Check, X, Plus, ImagePlus, RefreshCw } from "lucide-react";
import { supabase } from "./supabaseClient.js";
import {
  SITES_DECADE, SITES_DEUX_INDEX, MOIS_LIBELLES, calculerLignes, syntheseDecade, tableauDeBordMois, bornesDecade, decadeDe, dateValide,
  heureEnSecondes, nombre, cle, lireParametres, lireBaseEngins, lireSaisiesSite, cleSaisie, titreDecade,
} from "./decadeCalc.js";
import { exporterExcel, exporterPdf, telecharger } from "./decadeExport.js";
import GrilleSaisie from "./DecadesGrille.jsx";

const fmtN = (n) => (Number.isFinite(n) ? Math.round(n).toLocaleString("fr-FR") : "—");
const fmtSigne = (n) => (Number.isFinite(n) ? `${n > 0 ? "+" : ""}${Math.round(n).toLocaleString("fr-FR")}` : "—");
const frDate = (iso) => (iso ? `${iso.slice(8, 10)}/${iso.slice(5, 7)}/${iso.slice(0, 4)}` : "");
const aujourdhui = () => new Date(Date.now() - new Date().getTimezoneOffset() * 60000).toISOString().slice(0, 10);
const moisCle = (iso) => `${iso.slice(0, 7)}-01`;
const moisPrecedent = (mois, n) => { const [y, m] = mois.split("-").map(Number); const d = new Date(Date.UTC(y, m - 1 - n, 1)); return d.toISOString().slice(0, 10); };
const finDuMois = (mois) => { const [y, m] = mois.split("-").map(Number); return new Date(Date.UTC(y, m, 0)).toISOString().slice(0, 10); };
const decalerMois = (mois, n) => moisPrecedent(mois, -n);
const nbOuNull = (v) => { const n = nombre(v); return n === null ? null : n; };
const heureCourte = (h) => (h ? String(h).slice(0, 5) : "");

// --- correspondances base de données <-> objets de l'application ---
const rowToLigne = (r) => ({
  id: r.id, seq: Number(r.seq), site: r.site_key, engin: r.engin || "", date: r.date || "", heure: heureCourte(r.heure), distr: r.distr || "",
  km: r.km === null ? null : Number(r.km), indexDebut: r.index_debut === null ? null : Number(r.index_debut), indexApres: r.index_apres === null ? null : Number(r.index_apres),
  distr2: r.distr2 || "", indexDebut2: r.index_debut2 === null ? null : Number(r.index_debut2), indexApres2: r.index_apres2 === null ? null : Number(r.index_apres2),
  qte: r.qte === null ? null : Number(r.qte), forcer: r.forcer_decade, remarque: r.remarque || "", photos: r.photo_urls || [], createdBy: r.created_by || "",
});
const ent = (v) => (v === null || v === undefined ? null : Math.round(v));
const ligneToRow = (l, par) => ({
  site_key: l.site, engin: l.engin, date: l.date, heure: l.heure || null, distr: l.distr || null, km: ent(l.km), index_debut: ent(l.indexDebut), index_apres: ent(l.indexApres),
  distr2: l.distr2 || null, index_debut2: ent(l.indexDebut2), index_apres2: ent(l.indexApres2), qte: l.qte, forcer_decade: [1, 2, 3].includes(Number(l.forcer)) ? Number(l.forcer) : null, remarque: l.remarque || null,
  photo_urls: l.photos || [], ...(par ? { created_by: par } : {}),
});
const rowToParam = (r) => ({ site: r.site_key, ordre: r.ordre, clientDefaut: r.client_defaut || "", distrDefaut: r.distr_defaut || "", prodDefaut: r.prod_defaut || "", kmObligatoire: !!r.km_obligatoire, seuilSautKm: r.seuil_saut_km, tolerance: Number(r.tolerance), indexPompeInitial: r.index_pompe_initial === null ? null : Number(r.index_pompe_initial), deuxIndex: !!r.deux_index, remarque: r.remarque || "" });
const rowToDistrib = (r) => ({ id: r.id, nom: r.nom, type: r.type || "", siteOrigine: r.site_origine || "", produit: r.produit || "", indexInitial: r.index_initial === null ? null : Number(r.index_initial), remarque: r.remarque || "", sitesServis: r.sites_servis || "" });
const rowToEngin = (r) => ({ id: r.id, site: r.site_key, engin: r.engin, client: r.client || "", categorie: r.categorie || "", imput: r.imput, capacite: r.capacite === null ? null : Number(r.capacite), controleKm: r.controle_km !== false, chargement: !!r.chargement, typeEquipement: r.type_equipement || "", modele: r.modele || "", remarque: r.remarque || "" });

async function toutLire(table, ordre, filtre) {
  const out = [];
  for (let from = 0; ; from += 1000) {
    let q = supabase.from(table).select("*").order(ordre, { ascending: true }).range(from, from + 999);
    if (filtre) q = filtre(q);
    const { data, error } = await q;
    if (error) throw error;
    out.push(...(data || []));
    if (!data || data.length < 1000) break;
  }
  return out;
}

const FORM_VIDE = { engin: "", date: "", heure: "", distr: "", km: "", indexDebut: "", indexApres: "", distr2: "", indexDebut2: "", indexApres2: "", qte: "", forcer: "", remarque: "" };

export default function DecadesView({ C, canManage, currentUserName, flash, appendAudit, uploadPhotos, resizeImageFile }) {
  const [onglet, setOnglet] = useState("saisie");
  const [site, setSite] = useState(SITES_DECADE[0]);
  const [mois, setMois] = useState(moisCle(aujourdhui()));
  const [decade, setDecade] = useState(decadeDe(aujourdhui()) || 1);
  const [params, setParams] = useState({});
  const [distribs, setDistribs] = useState([]);
  const [engins, setEngins] = useState([]);
  const [lignes, setLignes] = useState([]);
  const [photosDecade, setPhotosDecade] = useState([]); // [{id, site, mois, decade, photos, note}]
  const [chargement, setChargement] = useState(true);
  const [erreur, setErreur] = useState("");
  const [lightbox, setLightbox] = useState(null);

  // ---- chargement ----
  const chargerRef = useCallback(async () => {
    const [p, d, e] = await Promise.all([toutLire("decade_params", "site_key"), toutLire("decade_distributeurs", "nom"), toutLire("decade_engins", "engin")]);
    setParams(Object.fromEntries(p.map(rowToParam).map((x) => [x.site, x])));
    setDistribs(d.map(rowToDistrib));
    setEngins(e.map(rowToEngin));
  }, []);
  const chargerLignes = useCallback(async (m) => {
    const debut = moisPrecedent(m, 2);
    const fin = finDuMois(m);
    const [l, ph] = await Promise.all([
      toutLire("decade_lignes", "seq", (q) => q.gte("date", debut).lte("date", fin)),
      toutLire("decade_photos", "id", (q) => q.eq("mois", m)),
    ]);
    setLignes(l.map(rowToLigne));
    setPhotosDecade(ph.map((r) => ({ id: r.id, site: r.site_key, mois: r.mois, decade: r.decade, photos: r.photo_urls || [], note: r.note || "" })));
  }, []);
  const toutRecharger = useCallback(async (m) => {
    setChargement(true); setErreur("");
    try { await chargerRef(); await chargerLignes(m); }
    catch (e) { setErreur(/relation .* does not exist|decade_/i.test(e.message || "") ? "Les tables des décades n'existent pas encore : exécuter le script supabase_decades.sql dans Supabase (SQL Editor)." : (e.message || "Chargement impossible.")); }
    finally { setChargement(false); }
  }, [chargerRef, chargerLignes]);
  useEffect(() => { toutRecharger(mois); }, [mois]); // eslint-disable-line react-hooks/exhaustive-deps

  const enginsN = engins;
  const rows = useMemo(() => calculerLignes(lignes, enginsN, distribs, params), [lignes, enginsN, distribs, params]);
  const deuxIndex = !!params[site]?.deuxIndex || SITES_DEUX_INDEX.includes(site);

  const changerMois = (delta) => setMois((m) => decalerMois(m, delta));
  const libelleMois = `${MOIS_LIBELLES[+mois.slice(5, 7) - 1]} ${mois.slice(0, 4)}`;

  const onglets = [["saisie", "Saisie"], ["tdb", "Tableau de bord"], ["extraction", "Extraction"], ["base", "Base & compteurs"], ...(canManage ? [["import", "Importer le classeur"]] : [])];

  const barre = (
    <div className="somip-panel" style={{ padding: 14, marginBottom: 14, display: "flex", gap: 10, flexWrap: "wrap", alignItems: "flex-end" }}>
      {onglet === "saisie" || onglet === "extraction" || onglet === "base" ? (
        <div style={{ minWidth: 170 }}>
          <label className="somip-label">Site</label>
          <select className="somip-select" value={site} onChange={(e) => setSite(e.target.value)}>{SITES_DECADE.map((s) => <option key={s}>{s}</option>)}</select>
        </div>
      ) : null}
      {onglet !== "base" && onglet !== "import" && (
        <div>
          <label className="somip-label">Mois</label>
          <div style={{ display: "flex", gap: 4, alignItems: "center" }}>
            <button className="somip-btn somip-btn-secondary" style={{ padding: "8px 10px" }} onClick={() => changerMois(-1)}>◄</button>
            <div style={{ minWidth: 130, textAlign: "center", fontWeight: 700, fontSize: 13 }}>{libelleMois}</div>
            <button className="somip-btn somip-btn-secondary" style={{ padding: "8px 10px" }} onClick={() => changerMois(1)}>►</button>
          </div>
        </div>
      )}
      {(onglet === "saisie" || onglet === "extraction") && (
        <div>
          <label className="somip-label">Décade</label>
          <div style={{ display: "flex", gap: 4 }}>
            {[1, 2, 3].map((n) => <button key={n} className={`somip-tab ${decade === n ? "active" : ""}`} onClick={() => setDecade(n)}>{n}</button>)}
            {onglet === "saisie" && <button className={`somip-tab ${decade === 0 ? "active" : ""}`} onClick={() => setDecade(0)}>Mois</button>}
          </div>
        </div>
      )}
      <button className="somip-btn somip-btn-secondary" onClick={() => toutRecharger(mois)} title="Recharger les données"><RefreshCw size={14} /></button>
    </div>
  );

  if (erreur) {
    return (
      <div className="somip-fade somip-panel" style={{ padding: 22 }}>
        <h3 style={{ margin: "0 0 8px", fontSize: 15 }}>Décades</h3>
        <p style={{ margin: 0, fontSize: 13.5, color: C.danger }}>{erreur}</p>
      </div>
    );
  }

  return (
    <div className="somip-fade">
      <div style={{ display: "flex", gap: 6, flexWrap: "wrap", marginBottom: 12 }}>
        {onglets.map(([id, l]) => <button key={id} className={`somip-tab ${onglet === id ? "active" : ""}`} onClick={() => { setOnglet(id); if (id === "extraction" && decade === 0) setDecade(1); }}>{l}</button>)}
      </div>
      {onglet !== "import" && barre}
      {chargement && <p style={{ fontSize: 13, color: C.sub }}>Chargement…</p>}
      {!chargement && onglet === "saisie" && (
        <SaisieOnglet {...{ C, canManage, currentUserName, flash, appendAudit, uploadPhotos, resizeImageFile, site, mois, decade, deuxIndex, params, distribs, engins, lignes, setLignes, rows, photosDecade, setPhotosDecade, setLightbox, recharger: () => toutRecharger(mois) }} />
      )}
      {!chargement && onglet === "tdb" && <TableauDeBord {...{ C, rows, mois, params, distribs, libelleMois, setSite, setDecade, setOnglet }} />}
      {!chargement && onglet === "extraction" && <Extraction {...{ C, rows, site, mois, decade: decade || 1, deuxIndex, distribs, photosDecade, flash, appendAudit, setLightbox }} />}
      {!chargement && onglet === "base" && <BaseOnglet {...{ C, canManage, flash, appendAudit, site, params, setParams, distribs, engins, recharger: () => toutRecharger(mois) }} />}
      {onglet === "import" && canManage && <ImportOnglet {...{ C, flash, appendAudit, currentUserName, distribs, engins, params, recharger: () => toutRecharger(mois) }} />}
      {lightbox && (
        <div onClick={() => setLightbox(null)} style={{ position: "fixed", inset: 0, background: "rgba(0,0,0,.85)", zIndex: 9999, display: "flex", alignItems: "center", justifyContent: "center", padding: 16 }}>
          <img src={lightbox} alt="" style={{ maxWidth: "100%", maxHeight: "100%", borderRadius: 8 }} />
          <button onClick={() => setLightbox(null)} style={{ position: "absolute", top: 14, right: 14, background: "#fff", border: "none", borderRadius: "50%", width: 34, height: 34, cursor: "pointer" }}><X size={18} /></button>
        </div>
      )}
    </div>
  );
}

// ---------------------------------------------------------------------
// Petites briques
// ---------------------------------------------------------------------
function Miniatures({ C, urls, onRemove, setLightbox, taille = 54 }) {
  if (!urls?.length) return null;
  return (
    <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
      {urls.map((u, i) => (
        <div key={u + i} style={{ position: "relative" }}>
          <img src={u} alt="" onClick={() => setLightbox?.(u)} style={{ width: taille, height: taille, objectFit: "cover", borderRadius: 6, border: `1px solid ${C.border}`, cursor: "zoom-in" }} />
          {onRemove && <button onClick={() => onRemove(i)} style={{ position: "absolute", top: -6, right: -6, background: C.danger, border: "none", borderRadius: "50%", width: 18, height: 18, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center" }}><X size={11} color="#fff" /></button>}
        </div>
      ))}
    </div>
  );
}
function ChoixImages({ C, fichiers, setFichiers, libelle = "Ajouter une image" }) {
  return (
    <div>
      <label className="somip-btn somip-btn-secondary" style={{ fontSize: 12, padding: "7px 12px", cursor: "pointer", display: "inline-flex", gap: 6, alignItems: "center" }}>
        <ImagePlus size={14} /> {libelle}
        <input type="file" accept="image/*" multiple style={{ display: "none" }} onChange={(e) => { setFichiers((p) => [...p, ...Array.from(e.target.files || [])]); e.target.value = ""; }} />
      </label>
      {fichiers.length > 0 && (
        <div style={{ display: "flex", gap: 6, flexWrap: "wrap", marginTop: 6 }}>
          {fichiers.map((f, i) => (
            <div key={i} style={{ position: "relative" }}>
              <img src={URL.createObjectURL(f)} alt="" style={{ width: 54, height: 54, objectFit: "cover", borderRadius: 6, border: `1px solid ${C.blue}` }} />
              <button onClick={() => setFichiers((p) => p.filter((_, k) => k !== i))} style={{ position: "absolute", top: -6, right: -6, background: C.danger, border: "none", borderRadius: "50%", width: 18, height: 18, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center" }}><X size={11} color="#fff" /></button>
            </div>
          ))}
        </div>
      )}
    </div>
  );
}
const Chip = ({ C, children }) => <span style={{ display: "inline-block", fontSize: 10.5, fontWeight: 700, color: C.danger, border: `1px solid ${C.danger}`, borderRadius: 4, padding: "1px 5px", margin: "1px 3px 1px 0", whiteSpace: "nowrap" }}>{children}</span>;
const Kpi = ({ C, label, value, alerte }) => (
  <div className="somip-panel" style={{ padding: "10px 14px", minWidth: 120, flex: "1 1 120px" }}>
    <div style={{ fontSize: 10.5, color: C.sub, fontWeight: 700, textTransform: "uppercase", letterSpacing: ".05em" }}>{label}</div>
    <div style={{ fontSize: 18, fontWeight: 800, color: alerte ? C.danger : C.ink }}>{value}</div>
  </div>
);

// Images rattachées à la décade entière (site + mois + décade)
function ImagesDecade({ C, canManage, site, mois, decade, photosDecade, setPhotosDecade, uploadPhotos, resizeImageFile, flash, appendAudit, setLightbox }) {
  const [fichiers, setFichiers] = useState([]);
  const [envoi, setEnvoi] = useState(false);
  const entree = photosDecade.find((p) => p.site === site && p.decade === decade);
  const urls = entree?.photos || [];
  const sauver = async (nouvelles) => {
    const { data, error } = await supabase.from("decade_photos").upsert({ site_key: site, mois, decade, photo_urls: nouvelles, modified_by: "", modified_at: new Date().toISOString() }, { onConflict: "site_key,mois,decade" }).select().single();
    if (error) throw error;
    setPhotosDecade((prev) => [...prev.filter((p) => !(p.site === site && p.decade === decade)), { id: data.id, site, mois, decade, photos: data.photo_urls || [], note: data.note || "" }]);
  };
  const ajouter = async () => {
    if (!fichiers.length) return;
    setEnvoi(true);
    try {
      const reduites = await Promise.all(fichiers.map((f) => resizeImageFile(f)));
      const nouvelles = await uploadPhotos(reduites, `decades/${site.replace(/\s+/g, "_")}/${mois.slice(0, 7)}-D${decade}`);
      await sauver([...urls, ...nouvelles]);
      setFichiers([]);
      flash("Image(s) de la décade enregistrée(s).");
      appendAudit?.("Décades", `Image ajoutée — ${site} ${mois.slice(0, 7)} décade ${decade}`);
    } catch (e) { flash(e.message || "Envoi impossible.", "error"); } finally { setEnvoi(false); }
  };
  const retirer = async (i) => { try { await sauver(urls.filter((_, k) => k !== i)); } catch (e) { flash(e.message || "Suppression impossible.", "error"); } };
  return (
    <div className="somip-panel" style={{ padding: 14, marginBottom: 14 }}>
      <div style={{ fontSize: 13, fontWeight: 700, marginBottom: 8, display: "flex", gap: 8, alignItems: "center" }}><Camera size={14} color={C.blue} />Images de la décade {decade} — {site}</div>
      {urls.length === 0 && <div style={{ fontSize: 12.5, color: C.sub, marginBottom: 8 }}>Aucune image pour cette décade (fiches papier, bons, captures de compteur…).</div>}
      <Miniatures C={C} urls={urls} onRemove={canManage ? retirer : null} setLightbox={setLightbox} taille={72} />
      {canManage && (
        <div style={{ display: "flex", gap: 10, alignItems: "flex-start", flexWrap: "wrap", marginTop: 10 }}>
          <ChoixImages C={C} fichiers={fichiers} setFichiers={setFichiers} libelle="Ajouter une image à la décade" />
          {fichiers.length > 0 && <button className="somip-btn somip-btn-primary" disabled={envoi} onClick={ajouter}>{envoi ? "Envoi…" : "Enregistrer les images"}</button>}
        </div>
      )}
    </div>
  );
}

// ---------------------------------------------------------------------
// Onglet Saisie
// ---------------------------------------------------------------------
function SaisieOnglet({ C, canManage, currentUserName, flash, appendAudit, uploadPhotos, resizeImageFile, site, mois, decade, deuxIndex, params, distribs, engins, lignes, setLignes, rows, photosDecade, setPhotosDecade, setLightbox }) {
  const p = params[site] || {};
  const [f, setF] = useState({ ...FORM_VIDE, date: aujourdhui().startsWith(mois.slice(0, 7)) ? aujourdhui() : mois, distr: "" });
  const [editId, setEditId] = useState(null);
  const [fichiers, setFichiers] = useState([]);
  const [anciennes, setAnciennes] = useState([]);
  const [enCours, setEnCours] = useState(false);
  const [plus, setPlus] = useState(false);
  const [filtre, setFiltre] = useState("");
  const [toutVoir, setToutVoir] = useState(false);
  const [mode, setMode] = useState("grille"); // "grille" (modèle Excel) ou "formulaire" (un plein à la fois)
  const refEngin = useRef(null);

  // Quand on change de site ou de mois : distributeur par défaut, date dans le mois.
  useEffect(() => {
    setEditId(null); setFichiers([]); setAnciennes([]);
    setF((x) => ({ ...FORM_VIDE, date: x.date && x.date.startsWith(mois.slice(0, 7)) ? x.date : (aujourdhui().startsWith(mois.slice(0, 7)) ? aujourdhui() : mois), distr: p.distrDefaut || "" }));
  }, [site, mois]); // eslint-disable-line react-hooks/exhaustive-deps

  const enginsSite = useMemo(() => engins.filter((e) => e.site === site), [engins, site]);
  const distrSite = useMemo(() => {
    const out = distribs.filter((d) => d.siteOrigine === site || (d.sitesServis || "").split(";").map((s) => s.trim()).includes(site));
    if (p.distrDefaut && !out.some((d) => d.nom === p.distrDefaut)) out.push({ nom: p.distrDefaut });
    return out;
  }, [distribs, site, p.distrDefaut]);

  const set = (k) => (e) => setF((x) => ({ ...x, [k]: e.target.value }));

  const versLigne = (id, seq) => ({
    id, seq, site, engin: f.engin.trim(), date: f.date, heure: f.heure.trim(), distr: f.distr.trim(), km: nbOuNull(f.km), indexDebut: nbOuNull(f.indexDebut), indexApres: nbOuNull(f.indexApres),
    distr2: f.distr2.trim(), indexDebut2: nbOuNull(f.indexDebut2), indexApres2: nbOuNull(f.indexApres2), qte: nbOuNull(f.qte), forcer: f.forcer ? Number(f.forcer) : null, remarque: f.remarque.trim(), photos: anciennes,
  });
  const enEdition = editId ? lignes.find((l) => l.id === editId) : null;

  // Aperçu en direct : les colonnes grises du classeur (client, catégorie, index avant, litres, alertes).
  const apercu = useMemo(() => {
    if (!f.engin.trim() && !f.indexApres && !f.qte) return null;
    const tmp = versLigne("__apercu__", enEdition ? enEdition.seq : 9e15);
    const res = calculerLignes([...lignes.filter((l) => l.id !== editId), tmp], engins, distribs, params);
    return res.find((r) => r.id === "__apercu__") || null;
  }, [f, lignes, engins, distribs, params, editId, anciennes]); // eslint-disable-line react-hooks/exhaustive-deps

  const valider = () => {
    if (!dateValide(f.date)) return "Date invalide.";
    if (f.heure.trim() && heureEnSecondes(f.heure.trim()) === null) return "Heure invalide (format HH:MM).";
    if (!f.engin.trim()) return "Engin manquant.";
    if (f.qte !== "" && !(nombre(f.qte) > 0)) return "La quantité doit être supérieure à 0.";
    if (f.km !== "" && !(nombre(f.km) >= 0)) return "Km négatif ou invalide.";
    for (const k of ["indexDebut", "indexApres", "indexDebut2", "indexApres2"]) if (f[k] !== "" && nombre(f[k]) === null) return "Index invalide.";
    if (f.indexApres === "" && f.qte === "") return "Saisir au moins l'index après (ou la quantité).";
    return "";
  };

  const enregistrer = async () => {
    const err = valider();
    if (err) { flash(err, "error"); return; }
    setEnCours(true);
    try {
      let photos = [...anciennes];
      if (fichiers.length) {
        const reduites = await Promise.all(fichiers.map((x) => resizeImageFile(x)));
        photos = [...photos, ...(await uploadPhotos(reduites, `decades/${site.replace(/\s+/g, "_")}/${f.date.slice(0, 7)}/pleins`))];
      }
      const l = { ...versLigne(editId, 0), photos };
      if (editId) {
        const { data, error } = await supabase.from("decade_lignes").update(ligneToRow(l)).eq("id", editId).select().single();
        if (error) throw error;
        setLignes((prev) => prev.map((x) => (x.id === editId ? rowToLigne(data) : x)));
        flash("Plein modifié.");
        appendAudit?.("Décades", `Modification — ${site} ${l.engin} ${f.date} ${f.heure}`);
      } else {
        const { data, error } = await supabase.from("decade_lignes").insert(ligneToRow(l, currentUserName)).select().single();
        if (error) throw error;
        setLignes((prev) => [...prev, rowToLigne(data)]);
        flash("Plein enregistré.");
      }
      setEditId(null); setFichiers([]); setAnciennes([]);
      setF((x) => ({ ...FORM_VIDE, date: x.date, distr: x.distr, distr2: x.distr2 }));
      setTimeout(() => refEngin.current?.focus(), 0);
    } catch (e) {
      flash(/row-level security|permission denied/i.test(e.message || "") ? "Enregistrement refusé : réservé au Superviseur." : (e.message || "Enregistrement impossible."), "error");
    } finally { setEnCours(false); }
  };

  const modifier = (r) => {
    const l = lignes.find((x) => x.id === r.id);
    if (!l) return;
    setEditId(l.id); setAnciennes(l.photos || []); setFichiers([]);
    setF({ engin: l.engin, date: l.date, heure: l.heure, distr: l.distr, km: l.km ?? "", indexDebut: l.indexDebut ?? "", indexApres: l.indexApres ?? "", distr2: l.distr2, indexDebut2: l.indexDebut2 ?? "", indexApres2: l.indexApres2 ?? "", qte: l.qte ?? "", forcer: l.forcer ?? "", remarque: l.remarque });
    setPlus(!!(l.indexDebut || l.indexDebut2 || l.forcer));
    window.scrollTo({ top: 0, behavior: "smooth" });
  };
  const annuler = () => { setEditId(null); setFichiers([]); setAnciennes([]); setF((x) => ({ ...FORM_VIDE, date: x.date, distr: p.distrDefaut || "" })); };
  const supprimer = async (r) => {
    if (!window.confirm(`Supprimer ce plein ?\n${r.engin} — ${frDate(r.date)} ${r.heure}`)) return;
    const { error } = await supabase.from("decade_lignes").delete().eq("id", r.id);
    if (error) { flash(/row-level|permission/i.test(error.message) ? "Suppression refusée : réservé au Superviseur." : error.message, "error"); return; }
    setLignes((prev) => prev.filter((x) => x.id !== r.id));
    appendAudit?.("Décades", `Suppression — ${site} ${r.engin} ${r.date} ${r.heure}`);
    flash("Plein supprimé.");
  };

  // Lignes du site pour le mois (et la décade choisie)
  const duSite = useMemo(() => rows.filter((r) => r.site === site && r.mois === mois && (decade === 0 || r.decade === decade)).sort((a, b) => (a.ordre ?? 0) - (b.ordre ?? 0)), [rows, site, mois, decade]);
  const q = filtre.trim().toLowerCase();
  const filtrees = q ? duSite.filter((r) => `${r.engin} ${r.distr} ${r.client} ${r.categorie}`.toLowerCase().includes(q)) : duSite;
  const affichees = toutVoir || q ? filtrees : filtrees.slice(-120);
  const synth = decade ? syntheseDecade(rows, site, mois, decade, distribs) : null;
  const totalMois = duSite.filter((r) => r.horsDecade !== "CHARGEMENT").reduce((s, r) => s + (Number.isFinite(r.litres) ? r.litres : 0), 0);
  const nbAlertes = duSite.filter((r) => r.alertes.length && r.horsDecade !== "CHARGEMENT").length;
  const dernierIndexEngin = (nom) => { const x = [...rows].reverse().find((r) => r.site === site && cle(r.engin) === cle(nom) && Number.isFinite(r.km) && r.km > 0); return x ? x.km : null; };

  const grille = { display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(135px, 1fr))", gap: 10 };
  const champ = (label, el) => <div><label className="somip-label">{label}</label>{el}</div>;

  return (
    <div>
      <div style={{ display: "flex", gap: 10, flexWrap: "wrap", marginBottom: 14 }}>
        <Kpi C={C} label={decade ? `Total décade ${decade}` : "Total du mois"} value={`${fmtN(decade ? synth.total : totalMois)} L`} />
        <Kpi C={C} label="Pleins" value={fmtN(decade ? synth.nbPleins : duSite.filter((r) => r.horsDecade !== "CHARGEMENT" && r.litres > 0).length)} />
        <Kpi C={C} label="Transferts" value={`${fmtN(decade ? synth.transferts : 0)} L`} />
        <Kpi C={C} label="Lignes en alerte" value={fmtN(decade ? synth.nbAlertes : nbAlertes)} alerte={(decade ? synth.nbAlertes : nbAlertes) > 0} />
      </div>

      {canManage && !editId && (
        <div style={{ display: "flex", gap: 6, marginBottom: 12 }}>
          <button className={`somip-tab ${mode === "grille" ? "active" : ""}`} onClick={() => setMode("grille")}>Saisie en grille (modèle Excel)</button>
          <button className={`somip-tab ${mode === "formulaire" ? "active" : ""}`} onClick={() => setMode("formulaire")}>Formulaire (un plein)</button>
        </div>
      )}
      {canManage && (
        <div style={{ display: mode === "grille" && !editId ? "block" : "none" }}>
          <GrilleSaisie {...{ C, site, mois, deuxIndex, params, distribs, engins, lignes, setLignes, setPhotosDecade, uploadPhotos, resizeImageFile, flash, appendAudit, currentUserName, enginsSite, distrSite, outils: { rowToLigne, ligneToRow } }} />
        </div>
      )}
      {canManage && (mode === "formulaire" || editId) ? (
        <div className="somip-panel" style={{ padding: 14, marginBottom: 14, border: editId ? `2px solid ${C.blue}` : undefined }}>
          <div style={{ fontSize: 13, fontWeight: 700, marginBottom: 10 }}>{editId ? "Modifier le plein" : "Saisir un plein"} — {site}</div>
          <div style={grille}>
            {champ("Date", <input className="somip-input" type="date" value={f.date} onChange={set("date")} />)}
            {champ("Heure", <input className="somip-input" type="time" value={f.heure} onChange={set("heure")} />)}
            {champ("Engin", <>
              <input ref={refEngin} className="somip-input" list="dl-engins-decade" value={f.engin} onChange={set("engin")} placeholder="Engin" autoComplete="off" />
              <datalist id="dl-engins-decade">{enginsSite.map((e) => <option key={e.id} value={e.engin} />)}</datalist>
            </>)}
            {champ("Distr", <select className="somip-select" value={f.distr} onChange={set("distr")}><option value="">{p.distrDefaut ? `(défaut : ${p.distrDefaut})` : "—"}</option>{distrSite.map((d) => <option key={d.nom}>{d.nom}</option>)}</select>)}
            {champ("Km", <input className="somip-input" inputMode="numeric" value={f.km} onChange={set("km")} placeholder={dernierIndexEngin(f.engin) ? `préc. ${fmtN(dernierIndexEngin(f.engin))}` : ""} />)}
            {champ("Index après", <input className="somip-input" inputMode="numeric" value={f.indexApres} onChange={set("indexApres")} />)}
            {deuxIndex && champ("Distr 2", <select className="somip-select" value={f.distr2} onChange={set("distr2")}><option value="">—</option>{distrSite.map((d) => <option key={d.nom}>{d.nom}</option>)}</select>)}
            {deuxIndex && champ("Index après 2", <input className="somip-input" inputMode="numeric" value={f.indexApres2} onChange={set("indexApres2")} />)}
            {champ("Qte saisie (L)", <input className="somip-input" inputMode="decimal" value={f.qte} onChange={set("qte")} />)}
            {champ("Remarque", <input className="somip-input" value={f.remarque} onChange={set("remarque")} />)}
          </div>
          <button className="somip-btn somip-btn-secondary" style={{ fontSize: 12, padding: "5px 10px", marginTop: 10 }} onClick={() => setPlus((v) => !v)}>{plus ? "Masquer" : "Options"} : index début saisi, forcer la décade</button>
          {plus && (
            <div style={{ ...grille, marginTop: 10 }}>
              {champ("Index début saisi", <input className="somip-input" inputMode="numeric" value={f.indexDebut} onChange={set("indexDebut")} placeholder="remplace l'index avant" />)}
              {deuxIndex && champ("Index début saisi 2", <input className="somip-input" inputMode="numeric" value={f.indexDebut2} onChange={set("indexDebut2")} />)}
              {champ("Forcer la décade", <select className="somip-select" value={f.forcer} onChange={set("forcer")}><option value="">Automatique (selon la date)</option><option value="1">Décade 1</option><option value="2">Décade 2</option><option value="3">Décade 3</option></select>)}
            </div>
          )}
          <div style={{ marginTop: 10 }}>
            <Miniatures C={C} urls={anciennes} onRemove={(i) => setAnciennes((a) => a.filter((_, k) => k !== i))} setLightbox={setLightbox} />
            <div style={{ marginTop: anciennes.length ? 6 : 0 }}><ChoixImages C={C} fichiers={fichiers} setFichiers={setFichiers} libelle="Ajouter une image au plein" /></div>
          </div>

          {apercu && (
            <div style={{ marginTop: 12, padding: 10, borderRadius: 8, background: C.card2, fontSize: 12.5, lineHeight: 1.7 }}>
              <b>Calculé :</b> client <b>{apercu.client || "—"}</b> · catégorie <b>{apercu.categorie || "—"}</b> · imput <b>{apercu.imput ?? "—"}</b> · produit <b>{apercu.prod || "—"}</b> · origine <b style={{ color: apercu.origine.startsWith("TRANSFERT") ? "#7030A0" : undefined }}>{apercu.origine || "—"}</b>
              {apercu.horsDecade && <> · <b style={{ color: C.warning }}>CHARGEMENT (hors décade)</b></>}
              <br />index avant <b>{fmtN(apercu.indexAvant)}</b>{deuxIndex && apercu.cleCompteur2 ? <> / <b>{fmtN(apercu.indexAvant2)}</b></> : null} · diff index <b>{fmtN(apercu.diffIndex)}</b> · litres <b>{fmtN(apercu.litres)}</b> · décade <b>{apercu.decade ?? "—"}</b>
              {apercu.alertes.length > 0 && <div style={{ marginTop: 4 }}>{apercu.alertes.map((a) => <Chip key={a} C={C}>{a}</Chip>)}</div>}
              {apercu.engInconnu && <div style={{ fontSize: 12, color: C.sub, marginTop: 4 }}>Cet engin n'est pas dans la base du site : l'ajouter dans « Base & compteurs » (la ligne reste enregistrée, avec une alerte).</div>}
            </div>
          )}
          <div style={{ display: "flex", gap: 8, marginTop: 12 }}>
            <button className="somip-btn somip-btn-primary" disabled={enCours} onClick={enregistrer}><Check size={14} /> {enCours ? "Enregistrement…" : editId ? "Enregistrer les modifications" : "Enregistrer le plein"}</button>
            {editId && <button className="somip-btn somip-btn-secondary" onClick={annuler}>Annuler</button>}
          </div>
        </div>
      ) : !canManage ? (
        <p style={{ fontSize: 13, color: C.sub }}>Consultation seulement : la saisie des décades est réservée au Superviseur.</p>
      ) : null}

      {decade > 0 && <ImagesDecade {...{ C, canManage, site, mois, decade, photosDecade, setPhotosDecade, uploadPhotos, resizeImageFile, flash, appendAudit, setLightbox }} />}

      <div className="somip-panel" style={{ padding: 0, overflow: "hidden" }}>
        <div style={{ padding: 12, display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap", borderBottom: `1px solid ${C.border}` }}>
          <b style={{ fontSize: 13 }}>{filtrees.length} ligne(s) — {site} — {decade ? `décade ${decade}` : "mois entier"}</b>
          <input className="somip-input" style={{ maxWidth: 220 }} placeholder="Filtrer (engin, distr, client…)" value={filtre} onChange={(e) => setFiltre(e.target.value)} />
          {!q && filtrees.length > 120 && <button className="somip-btn somip-btn-secondary" style={{ fontSize: 12, padding: "6px 10px" }} onClick={() => setToutVoir((v) => !v)}>{toutVoir ? "Dernières lignes seulement" : `Afficher les ${filtrees.length} lignes`}</button>}
        </div>
        <div style={{ overflowX: "auto" }}>
          <table className="somip-table" style={{ minWidth: 1100 }}>
            <thead><tr>
              <th>Date</th><th>Heure</th><th>Engin</th><th>Client</th><th>Cat.</th><th>Distr</th><th style={{ textAlign: "right" }}>Avant</th><th style={{ textAlign: "right" }}>Après</th>
              {deuxIndex && <><th>Distr 2</th><th style={{ textAlign: "right" }}>Avant 2</th><th style={{ textAlign: "right" }}>Après 2</th></>}
              <th style={{ textAlign: "right" }}>Km</th><th>Origine</th><th style={{ textAlign: "right" }}>Qte</th><th style={{ textAlign: "right" }}>Litres</th><th>Alertes</th><th>Img</th>{canManage && <th></th>}
            </tr></thead>
            <tbody>
              {affichees.map((r) => (
                <tr key={r.id} style={{ background: r.alertes.length ? "rgba(239,83,80,.10)" : r.horsDecade ? C.card2 : undefined, opacity: r.horsDecade ? 0.75 : 1 }}>
                  <td>{frDate(r.date)}{decade === 0 ? <span style={{ color: C.sub, fontSize: 10.5 }}> D{r.decade}</span> : null}</td><td>{r.heure}</td>
                  <td style={{ fontWeight: 600 }}>{r.engin}{r.horsDecade && <span style={{ color: C.warning, fontSize: 10.5, marginLeft: 6 }}>CHARGEMENT</span>}</td>
                  <td>{r.client}</td><td>{r.categorie}</td><td>{r.distrAffiche}</td>
                  <td style={{ textAlign: "right" }}>{fmtN(r.indexAvant).replace("—", "")}</td><td style={{ textAlign: "right" }}>{fmtN(r.indexApres).replace("—", "")}</td>
                  {deuxIndex && <><td>{r.distr2}</td><td style={{ textAlign: "right" }}>{fmtN(r.indexAvant2).replace("—", "")}</td><td style={{ textAlign: "right" }}>{fmtN(r.indexApres2).replace("—", "")}</td></>}
                  <td style={{ textAlign: "right" }}>{r.km ? fmtN(r.km) : ""}</td>
                  <td style={{ color: r.origine.startsWith("TRANSFERT") ? "#7030A0" : undefined, whiteSpace: "nowrap" }}>{r.origine}</td>
                  <td style={{ textAlign: "right" }}>{fmtN(r.qte).replace("—", "")}</td><td style={{ textAlign: "right", fontWeight: 700 }}>{fmtN(r.litres).replace("—", "")}</td>
                  <td style={{ minWidth: 140 }}>{r.alertes.map((a) => <Chip key={a} C={C}>{a}</Chip>)}</td>
                  <td>{(r.photos || []).length > 0 && <button onClick={() => setLightbox(r.photos[0])} style={{ background: "none", border: "none", cursor: "pointer", color: C.blue, display: "flex", alignItems: "center", gap: 3 }}><Camera size={14} />{r.photos.length > 1 ? r.photos.length : ""}</button>}</td>
                  {canManage && <td style={{ whiteSpace: "nowrap" }}>
                    <button title="Modifier" onClick={() => modifier(r)} style={{ background: "none", border: "none", cursor: "pointer", color: C.sub }}><Pencil size={14} /></button>
                    <button title="Supprimer" onClick={() => supprimer(r)} style={{ background: "none", border: "none", cursor: "pointer", color: C.danger }}><Trash2 size={14} /></button>
                  </td>}
                </tr>
              ))}
              {affichees.length === 0 && <tr><td colSpan={20} style={{ color: C.sub, padding: 18 }}>Aucune saisie pour cette période.</td></tr>}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------------
// Tableau de bord du mois (8 sites)
// ---------------------------------------------------------------------
function TableauDeBord({ C, rows, mois, params, distribs, libelleMois, setSite, setDecade, setOnglet }) {
  const lignes = useMemo(() => tableauDeBordMois(rows, mois, params), [rows, mois, params]);
  const tot = (k) => lignes.reduce((s, l) => s + (l[k] || 0), 0);
  const th = { textAlign: "right" };
  return (
    <div>
      <h3 style={{ margin: "0 0 10px", fontSize: 15 }}>Tableau de bord — carburant 8 sites externalisés — {libelleMois}</h3>
      <div className="somip-panel" style={{ padding: 0, overflowX: "auto" }}>
        <table className="somip-table" style={{ minWidth: 860 }}>
          <thead><tr>
            <th>Site</th><th style={th}>Litres D1</th><th style={th}>Litres D2</th><th style={th}>Litres D3</th><th style={th}>Total litres</th><th style={th}>Nb pleins</th>
            <th style={th}>dont reçu par transfert</th><th style={th}>Chargements hors décade</th><th style={th}>Lignes en alerte</th><th style={th}>dont doublons</th>
          </tr></thead>
          <tbody>
            {lignes.map((l) => (
              <tr key={l.site} style={{ cursor: "pointer" }} onClick={() => { setSite(l.site); setDecade(1); setOnglet("saisie"); }}>
                <td style={{ fontWeight: 700 }}>{l.site}</td>
                <td style={th}>{fmtN(l.d1)}</td><td style={th}>{fmtN(l.d2)}</td><td style={th}>{fmtN(l.d3)}</td>
                <td style={{ ...th, fontWeight: 800 }}>{fmtN(l.total)}</td><td style={th}>{fmtN(l.nbPleins)}</td><td style={th}>{fmtN(l.transfert)}</td><td style={th}>{fmtN(l.chargements)}</td>
                <td style={{ ...th, color: l.nbAlertes ? C.danger : undefined, fontWeight: l.nbAlertes ? 700 : 400 }}>{fmtN(l.nbAlertes)}</td><td style={th}>{fmtN(l.doublons)}</td>
              </tr>
            ))}
            <tr style={{ fontWeight: 800, background: C.card2 }}>
              <td>TOTAL</td><td style={th}>{fmtN(tot("d1"))}</td><td style={th}>{fmtN(tot("d2"))}</td><td style={th}>{fmtN(tot("d3"))}</td><td style={th}>{fmtN(tot("total"))}</td><td style={th}>{fmtN(tot("nbPleins"))}</td>
              <td style={th}>{fmtN(tot("transfert"))}</td><td style={th}>{fmtN(tot("chargements"))}</td><td style={th}>{fmtN(tot("nbAlertes"))}</td><td style={th}>{fmtN(tot("doublons"))}</td>
            </tr>
          </tbody>
        </table>
      </div>
      <p style={{ fontSize: 12, color: C.sub, marginTop: 8 }}>Les litres sont la différence d'index de chaque plein. Les chargements de camions laitiers à la pompe ne sont pas comptés dans les décades. Cliquer sur un site pour ouvrir sa saisie. Les écarts entre index compteur et litres saisis se lisent dans l'onglet Extraction.</p>
    </div>
  );
}

// ---------------------------------------------------------------------
// Extraction Excel / PDF
// ---------------------------------------------------------------------
function Extraction({ C, rows, site, mois, decade, deuxIndex, distribs, photosDecade, flash, appendAudit, setLightbox }) {
  const synth = useMemo(() => syntheseDecade(rows, site, mois, decade, distribs), [rows, site, mois, decade, distribs]);
  const [enCours, setEnCours] = useState("");
  const imagesDecade = photosDecade.find((p) => p.site === site && p.decade === decade)?.photos || [];
  const lignesAvecPhotos = synth.lignes.map((r, i) => ({ ...r, photos: r.photos || [] }));
  const synthExport = { ...synth, lignes: lignesAvecPhotos };

  const lancer = async (type) => {
    if (synth.nbLignes === 0) { flash("Aucune ligne pour cette décade : rien à extraire.", "error"); return; }
    if (synth.nbAlertes > 0 && !window.confirm(`${synth.nbAlertes} ligne(s) en alerte pour cette décade (les alertes ne figurent pas dans l'extraction).\nExtraire quand même ?`)) return;
    setEnCours(type);
    try {
      const { blob, nom } = type === "xlsx" ? await exporterExcel(synthExport, { deuxIndex, photosDecade: imagesDecade }) : await exporterPdf(synthExport, { deuxIndex, photosDecade: imagesDecade });
      telecharger(blob, nom);
      appendAudit?.("Décades", `Extraction ${type.toUpperCase()} — ${nom}`);
      flash(`Fichier ${nom} généré.`);
    } catch (e) { console.error(e); flash(`Extraction impossible : ${e.message || e}`, "error"); } finally { setEnCours(""); }
  };

  const th = { textAlign: "right" };
  return (
    <div>
      <h3 style={{ margin: "0 0 10px", fontSize: 15, color: "#1F3864" }}>{titreDecade(site, mois, decade)}</h3>
      <div style={{ display: "flex", gap: 10, flexWrap: "wrap", marginBottom: 12 }}>
        <Kpi C={C} label="Total litres" value={fmtN(synth.total)} /><Kpi C={C} label="Nb pleins" value={fmtN(synth.nbPleins)} /><Kpi C={C} label="Lignes" value={fmtN(synth.nbLignes)} />
        <Kpi C={C} label="Litres compteurs" value={fmtN(synth.litresCompteurs)} /><Kpi C={C} label="Écart compteurs" value={synth.ecartCompteurs === null ? "—" : fmtSigne(synth.ecartCompteurs)} alerte={!!synth.ecartCompteurs} />
        <Kpi C={C} label="Transferts (L)" value={fmtN(synth.transferts)} /><Kpi C={C} label="Chargements (L)" value={fmtN(synth.chargements)} />
        <Kpi C={C} label="Lignes en alerte" value={fmtN(synth.nbAlertes)} alerte={synth.nbAlertes > 0} />
      </div>
      <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 14 }}>
        <button className="somip-btn somip-btn-primary" disabled={!!enCours} onClick={() => lancer("xlsx")}><FileSpreadsheet size={14} /> {enCours === "xlsx" ? "Création…" : "Extraire en Excel"}</button>
        <button className="somip-btn somip-btn-secondary" disabled={!!enCours} onClick={() => lancer("pdf")}><FileText size={14} /> {enCours === "pdf" ? "Création…" : "Extraire en PDF"}</button>
      </div>
      {imagesDecade.length > 0 && <div className="somip-panel" style={{ padding: 12, marginBottom: 14 }}><div style={{ fontSize: 12.5, fontWeight: 700, marginBottom: 6 }}>Images de la décade (jointes à l'extraction)</div><Miniatures C={C} urls={imagesDecade} setLightbox={setLightbox} taille={64} /></div>}

      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(320px,1fr))", gap: 14, marginBottom: 14 }}>
        <div className="somip-panel" style={{ padding: 0, overflowX: "auto" }}>
          <div style={{ padding: "10px 12px", fontWeight: 700, fontSize: 13 }}>Récap par jour</div>
          <table className="somip-table"><thead><tr><th>Jour</th><th style={th}>Litres</th><th style={th}>dont transfert</th><th style={th}>Nb pleins</th></tr></thead>
            <tbody>{synth.jours.map((j) => <tr key={j.date}><td>{frDate(j.date)}</td><td style={th}>{fmtN(j.litres)}</td><td style={th}>{fmtN(j.transfert)}</td><td style={th}>{fmtN(j.nbPleins)}</td></tr>)}</tbody></table>
        </div>
        <div className="somip-panel" style={{ padding: 0, overflowX: "auto" }}>
          <div style={{ padding: "10px 12px", fontWeight: 700, fontSize: 13 }}>Index par distributeur</div>
          <table className="somip-table"><thead><tr><th>Distributeur</th><th style={th}>Index début</th><th style={th}>Index fin</th><th style={th}>Litres compteur</th><th style={th}>Litres saisis</th><th style={th}>Écart</th><th style={th}>dont charg.</th></tr></thead>
            <tbody>{synth.index.map((d) => <tr key={d.distributeur}><td style={{ fontWeight: 700 }}>{d.distributeur}</td><td style={th}>{fmtN(d.indexDebut)}</td><td style={th}>{fmtN(d.indexFin)}</td><td style={th}>{fmtN(d.litresCompteur)}</td><td style={th}>{fmtN(d.litresSaisis)}</td><td style={{ ...th, color: d.ecart ? C.danger : undefined }}>{d.ecart === null ? "—" : fmtSigne(d.ecart)}</td><td style={th}>{fmtN(d.chargements)}</td></tr>)}</tbody></table>
        </div>
      </div>
      <p style={{ fontSize: 12, color: C.sub }}>Le fichier Excel reprend la mise en forme du classeur : feuille de la décade, tableau des index début / fin, onglets TCD JOUR, TCD ENGINS, TCD DISTRIBUTEURS et onglet Images. La quantité de chaque ligne est la différence d'index.</p>
    </div>
  );
}

// ---------------------------------------------------------------------
// Base : paramètres du site, distributeurs, engins
// ---------------------------------------------------------------------
function BaseOnglet({ C, canManage, flash, appendAudit, site, params, setParams, distribs, engins, recharger }) {
  const [partie, setPartie] = useState("engins");
  return (
    <div>
      <div style={{ display: "flex", gap: 6, marginBottom: 12 }}>
        {[["engins", "Engins du site"], ["distrib", "Distributeurs & compteurs"], ["params", "Paramètres du site"]].map(([id, l]) => <button key={id} className={`somip-tab ${partie === id ? "active" : ""}`} onClick={() => setPartie(id)}>{l}</button>)}
      </div>
      {partie === "params" && <ParamsSite {...{ C, canManage, flash, appendAudit, site, params, setParams }} />}
      {partie === "distrib" && <Distributeurs {...{ C, canManage, flash, appendAudit, distribs, recharger }} />}
      {partie === "engins" && <EnginsSite {...{ C, canManage, flash, appendAudit, site, engins, recharger }} />}
    </div>
  );
}

function ParamsSite({ C, canManage, flash, appendAudit, site, params, setParams }) {
  const p = params[site] || { site, clientDefaut: "", distrDefaut: "", prodDefaut: "", kmObligatoire: false, seuilSautKm: 1000, tolerance: 0.05, indexPompeInitial: null, deuxIndex: SITES_DEUX_INDEX.includes(site), remarque: "" };
  const [v, setV] = useState(p);
  useEffect(() => { setV(params[site] || p); }, [site, params]); // eslint-disable-line react-hooks/exhaustive-deps
  const maj = (k) => (e) => setV((x) => ({ ...x, [k]: e.target.type === "checkbox" ? e.target.checked : e.target.value }));
  const sauver = async () => {
    const row = { site_key: site, ordre: SITES_DECADE.indexOf(site) + 1, client_defaut: v.clientDefaut || null, distr_defaut: v.distrDefaut || null, prod_defaut: v.prodDefaut || null, km_obligatoire: !!v.kmObligatoire, seuil_saut_km: Number(v.seuilSautKm) || 1000, tolerance: Number(v.tolerance) || 0.05, index_pompe_initial: nombre(v.indexPompeInitial), deux_index: !!v.deuxIndex, remarque: v.remarque || null };
    const { data, error } = await supabase.from("decade_params").upsert(row, { onConflict: "site_key" }).select().single();
    if (error) { flash(error.message, "error"); return; }
    setParams((prev) => ({ ...prev, [site]: rowToParam(data) }));
    appendAudit?.("Décades", `Paramètres modifiés — ${site}`);
    flash("Paramètres enregistrés.");
  };
  return (
    <div className="somip-panel" style={{ padding: 14, maxWidth: 760 }}>
      <div style={{ fontSize: 13, fontWeight: 700, marginBottom: 10 }}>Paramètres — {site}</div>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(170px,1fr))", gap: 10 }}>
        <div><label className="somip-label">Client par défaut</label><input className="somip-input" disabled={!canManage} value={v.clientDefaut || ""} onChange={maj("clientDefaut")} /></div>
        <div><label className="somip-label">Distr par défaut</label><input className="somip-input" disabled={!canManage} value={v.distrDefaut || ""} onChange={maj("distrDefaut")} /></div>
        <div><label className="somip-label">Prod par défaut</label><input className="somip-input" disabled={!canManage} value={v.prodDefaut || ""} onChange={maj("prodDefaut")} /></div>
        <div><label className="somip-label">Seuil saut Km</label><input className="somip-input" disabled={!canManage} value={v.seuilSautKm ?? ""} onChange={maj("seuilSautKm")} /></div>
        <div><label className="somip-label">Tolérance réservoir (0,05 = 5 %)</label><input className="somip-input" disabled={!canManage} value={v.tolerance ?? ""} onChange={maj("tolerance")} /></div>
        <div><label className="somip-label">Index pompe initial</label><input className="somip-input" disabled={!canManage} value={v.indexPompeInitial ?? ""} onChange={maj("indexPompeInitial")} /></div>
      </div>
      <label style={{ display: "flex", gap: 8, alignItems: "center", fontSize: 13, marginTop: 12 }}><input type="checkbox" disabled={!canManage} checked={!!v.kmObligatoire} onChange={maj("kmObligatoire")} /> Km obligatoire (alerte si le km n'est pas saisi)</label>
      <label style={{ display: "flex", gap: 8, alignItems: "center", fontSize: 13, marginTop: 6 }}><input type="checkbox" disabled={!canManage} checked={!!v.deuxIndex} onChange={maj("deuxIndex")} /> Deux compteurs par plein (comme CMM et AMD LIPAKA)</label>
      {canManage && <button className="somip-btn somip-btn-primary" style={{ marginTop: 12 }} onClick={sauver}><Check size={14} /> Enregistrer</button>}
    </div>
  );
}

function Distributeurs({ C, canManage, flash, appendAudit, distribs, recharger }) {
  const vide = { nom: "", type: "COMPTEUR SITE", siteOrigine: "", produit: "", indexInitial: "", remarque: "", sitesServis: "" };
  const [v, setV] = useState(vide);
  const [editId, setEditId] = useState(null);
  const maj = (k) => (e) => setV((x) => ({ ...x, [k]: e.target.value }));
  const sauver = async () => {
    if (!v.nom.trim()) { flash("Nom du distributeur manquant.", "error"); return; }
    const row = { nom: v.nom.trim(), type: v.type || null, site_origine: v.siteOrigine || null, produit: v.produit || null, index_initial: nombre(v.indexInitial), remarque: v.remarque || null, sites_servis: v.sitesServis || null };
    const rep = editId ? await supabase.from("decade_distributeurs").update(row).eq("id", editId) : await supabase.from("decade_distributeurs").insert(row);
    if (rep.error) { flash(/duplicate|unique/i.test(rep.error.message) ? "Ce distributeur existe déjà." : rep.error.message, "error"); return; }
    appendAudit?.("Décades", `Distributeur ${editId ? "modifié" : "ajouté"} — ${row.nom}`);
    setV(vide); setEditId(null); recharger();
  };
  const supprimer = async (d) => {
    if (!window.confirm(`Supprimer le distributeur « ${d.nom} » ?`)) return;
    const { error } = await supabase.from("decade_distributeurs").delete().eq("id", d.id);
    if (error) { flash(error.message, "error"); return; }
    appendAudit?.("Décades", `Distributeur supprimé — ${d.nom}`); recharger();
  };
  return (
    <div>
      {canManage && (
        <div className="somip-panel" style={{ padding: 14, marginBottom: 14 }}>
          <div style={{ fontSize: 13, fontWeight: 700, marginBottom: 10 }}>{editId ? "Modifier" : "Ajouter"} un distributeur / compteur</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(150px,1fr))", gap: 10 }}>
            <div><label className="somip-label">Nom</label><input className="somip-input" value={v.nom} onChange={maj("nom")} /></div>
            <div><label className="somip-label">Type</label><select className="somip-select" value={v.type} onChange={maj("type")}><option>COMPTEUR SITE</option><option>CAMION LAITIER</option></select></div>
            <div><label className="somip-label">Site d'origine</label><select className="somip-select" value={v.siteOrigine} onChange={maj("siteOrigine")}><option value="">—</option>{SITES_DECADE.map((s) => <option key={s}>{s}</option>)}</select></div>
            <div><label className="somip-label">Produit</label><input className="somip-input" value={v.produit} onChange={maj("produit")} placeholder="GAS-OIL-…" /></div>
            <div><label className="somip-label">Index initial</label><input className="somip-input" value={v.indexInitial} onChange={maj("indexInitial")} /></div>
            <div><label className="somip-label">Sites servis (séparés par ;)</label><input className="somip-input" value={v.sitesServis} onChange={maj("sitesServis")} placeholder="PREHOMO;CIM;CMM" /></div>
            <div><label className="somip-label">Remarque</label><input className="somip-input" value={v.remarque} onChange={maj("remarque")} /></div>
          </div>
          <div style={{ display: "flex", gap: 8, marginTop: 10 }}>
            <button className="somip-btn somip-btn-primary" onClick={sauver}><Check size={14} /> Enregistrer</button>
            {editId && <button className="somip-btn somip-btn-secondary" onClick={() => { setEditId(null); setV(vide); }}>Annuler</button>}
          </div>
        </div>
      )}
      <div className="somip-panel" style={{ padding: 0, overflowX: "auto" }}>
        <table className="somip-table" style={{ minWidth: 800 }}>
          <thead><tr><th>Distributeur</th><th>Type</th><th>Site origine</th><th>Produit</th><th style={{ textAlign: "right" }}>Index initial</th><th>Sites servis</th><th>Remarque</th>{canManage && <th></th>}</tr></thead>
          <tbody>{distribs.map((d) => (
            <tr key={d.id}><td style={{ fontWeight: 700 }}>{d.nom}</td><td>{d.type}</td><td>{d.siteOrigine}</td><td>{d.produit}</td><td style={{ textAlign: "right" }}>{fmtN(d.indexInitial).replace("—", "")}</td><td>{d.sitesServis}</td><td style={{ color: C.sub, fontSize: 12 }}>{d.remarque}</td>
              {canManage && <td style={{ whiteSpace: "nowrap" }}>
                <button onClick={() => { setEditId(d.id); setV({ nom: d.nom, type: d.type, siteOrigine: d.siteOrigine, produit: d.produit, indexInitial: d.indexInitial ?? "", remarque: d.remarque, sitesServis: d.sitesServis }); window.scrollTo({ top: 0, behavior: "smooth" }); }} style={{ background: "none", border: "none", cursor: "pointer", color: C.sub }}><Pencil size={14} /></button>
                <button onClick={() => supprimer(d)} style={{ background: "none", border: "none", cursor: "pointer", color: C.danger }}><Trash2 size={14} /></button>
              </td>}</tr>))}</tbody>
        </table>
      </div>
    </div>
  );
}

function EnginsSite({ C, canManage, flash, appendAudit, site, engins, recharger }) {
  const vide = { engin: "", client: "", categorie: "", imput: "", capacite: "", controleKm: true, chargement: false, typeEquipement: "", modele: "", remarque: "" };
  const [v, setV] = useState(vide);
  const [editId, setEditId] = useState(null);
  const [filtre, setFiltre] = useState("");
  useEffect(() => { setEditId(null); setV(vide); }, [site]); // eslint-disable-line react-hooks/exhaustive-deps
  const liste = engins.filter((e) => e.site === site);
  const q = filtre.trim().toLowerCase();
  const montres = q ? liste.filter((e) => `${e.engin} ${e.client} ${e.categorie}`.toLowerCase().includes(q)) : liste;
  const maj = (k) => (e) => setV((x) => ({ ...x, [k]: e.target.type === "checkbox" ? e.target.checked : e.target.value }));
  const sauver = async () => {
    if (!v.engin.trim()) { flash("Nom de l'engin manquant.", "error"); return; }
    const row = { site_key: site, engin: v.engin.trim(), client: v.client || null, categorie: v.categorie || null, imput: v.imput === "" ? null : Math.round(nombre(v.imput)), capacite: nombre(v.capacite), controle_km: !!v.controleKm, chargement: !!v.chargement, type_equipement: v.typeEquipement || null, modele: v.modele || null, remarque: v.remarque || null };
    const rep = editId ? await supabase.from("decade_engins").update(row).eq("id", editId) : await supabase.from("decade_engins").insert(row);
    if (rep.error) { flash(/duplicate|unique/i.test(rep.error.message) ? "Cet engin existe déjà pour ce site." : rep.error.message, "error"); return; }
    appendAudit?.("Décades", `Engin ${editId ? "modifié" : "ajouté"} — ${site} ${row.engin}`);
    flash(editId ? "Engin modifié." : "Engin ajouté.");
    setV(vide); setEditId(null); recharger();
  };
  const supprimer = async (e) => {
    if (!window.confirm(`Supprimer l'engin « ${e.engin} » de ${site} ?`)) return;
    const { error } = await supabase.from("decade_engins").delete().eq("id", e.id);
    if (error) { flash(error.message, "error"); return; }
    appendAudit?.("Décades", `Engin supprimé — ${site} ${e.engin}`); recharger();
  };
  return (
    <div>
      {canManage && (
        <div className="somip-panel" style={{ padding: 14, marginBottom: 14 }}>
          <div style={{ fontSize: 13, fontWeight: 700, marginBottom: 10 }}>{editId ? "Modifier" : "Ajouter"} un engin — {site}</div>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit,minmax(150px,1fr))", gap: 10 }}>
            <div><label className="somip-label">Engin</label><input className="somip-input" value={v.engin} onChange={maj("engin")} /></div>
            <div><label className="somip-label">Client</label><input className="somip-input" value={v.client} onChange={maj("client")} /></div>
            <div><label className="somip-label">Catégorie</label><input className="somip-input" value={v.categorie} onChange={maj("categorie")} /></div>
            <div><label className="somip-label">Imput</label><input className="somip-input" inputMode="numeric" value={v.imput} onChange={maj("imput")} /></div>
            <div><label className="somip-label">Capacité réservoir (L)</label><input className="somip-input" inputMode="numeric" value={v.capacite} onChange={maj("capacite")} /></div>
            <div><label className="somip-label">Type d'équipement</label><input className="somip-input" value={v.typeEquipement} onChange={maj("typeEquipement")} /></div>
            <div><label className="somip-label">Modèle</label><input className="somip-input" value={v.modele} onChange={maj("modele")} /></div>
            <div><label className="somip-label">Remarque</label><input className="somip-input" value={v.remarque} onChange={maj("remarque")} /></div>
          </div>
          <label style={{ display: "flex", gap: 8, alignItems: "center", fontSize: 13, marginTop: 10 }}><input type="checkbox" checked={v.controleKm} onChange={maj("controleKm")} /> Contrôler le km (décocher pour un engin sans compteur ou au nom générique)</label>
          <label style={{ display: "flex", gap: 8, alignItems: "center", fontSize: 13, marginTop: 6 }}><input type="checkbox" checked={v.chargement} onChange={maj("chargement")} /> Chargement : camion laitier chargé à la pompe (ligne hors décade)</label>
          <div style={{ display: "flex", gap: 8, marginTop: 10 }}>
            <button className="somip-btn somip-btn-primary" onClick={sauver}><Plus size={14} /> {editId ? "Enregistrer" : "Ajouter l'engin"}</button>
            {editId && <button className="somip-btn somip-btn-secondary" onClick={() => { setEditId(null); setV(vide); }}>Annuler</button>}
          </div>
        </div>
      )}
      <div className="somip-panel" style={{ padding: 0, overflow: "hidden" }}>
        <div style={{ padding: 12, display: "flex", gap: 10, alignItems: "center", borderBottom: `1px solid ${C.border}` }}>
          <b style={{ fontSize: 13 }}>{liste.length} engin(s) — {site}</b>
          <input className="somip-input" style={{ maxWidth: 220 }} placeholder="Rechercher…" value={filtre} onChange={(e) => setFiltre(e.target.value)} />
        </div>
        <div style={{ overflowX: "auto", maxHeight: 520 }}>
          <table className="somip-table" style={{ minWidth: 760 }}>
            <thead><tr><th>Engin</th><th>Client</th><th>Cat.</th><th style={{ textAlign: "right" }}>Imput</th><th style={{ textAlign: "right" }}>Capacité</th><th>Km</th><th>Charg.</th><th>Type</th>{canManage && <th></th>}</tr></thead>
            <tbody>{montres.map((e) => (
              <tr key={e.id}><td style={{ fontWeight: 700 }}>{e.engin}</td><td>{e.client}</td><td>{e.categorie}</td><td style={{ textAlign: "right" }}>{e.imput ?? ""}</td><td style={{ textAlign: "right" }}>{e.capacite ? fmtN(e.capacite) : ""}</td><td>{e.controleKm ? "oui" : "non"}</td><td>{e.chargement ? "oui" : ""}</td><td style={{ color: C.sub, fontSize: 12 }}>{e.typeEquipement}</td>
                {canManage && <td style={{ whiteSpace: "nowrap" }}>
                  <button onClick={() => { setEditId(e.id); setV({ engin: e.engin, client: e.client, categorie: e.categorie, imput: e.imput ?? "", capacite: e.capacite ?? "", controleKm: e.controleKm, chargement: e.chargement, typeEquipement: e.typeEquipement, modele: e.modele, remarque: e.remarque }); window.scrollTo({ top: 0, behavior: "smooth" }); }} style={{ background: "none", border: "none", cursor: "pointer", color: C.sub }}><Pencil size={14} /></button>
                  <button onClick={() => supprimer(e)} style={{ background: "none", border: "none", cursor: "pointer", color: C.danger }}><Trash2 size={14} /></button>
                </td>}</tr>))}</tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

// ---------------------------------------------------------------------
// Import du classeur Excel « SAISIE DES DÉCADES »
// ---------------------------------------------------------------------
function ImportOnglet({ C, flash, appendAudit, currentUserName, distribs, engins, params, recharger }) {
  const [analyse, setAnalyse] = useState(null);
  const [etat, setEtat] = useState("");
  const [majBase, setMajBase] = useState(distribs.length === 0 && engins.length === 0);
  const [importSaisies, setImportSaisies] = useState(true);
  const [enCours, setEnCours] = useState(false);

  const lire = async (fichier) => {
    setEtat("Lecture du classeur (quelques secondes)…"); setAnalyse(null);
    try {
      const buf = await fichier.arrayBuffer();
      const wb = XLSX.read(buf, { type: "array", sheets: ["PARAMÈTRES", "BASE ENGINS", ...SITES_DECADE], cellFormula: false, cellHTML: false, cellStyles: false, cellNF: false, cellDates: false });
      const aoa = (n) => (wb.Sheets[n] ? XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null }) : []);
      const { params: pr, distribs: ds } = lireParametres(aoa("PARAMÈTRES"));
      const en = lireBaseEngins(aoa("BASE ENGINS"));
      const saisies = [];
      let seq = 0;
      for (const s of SITES_DECADE) for (const l of lireSaisiesSite(aoa(s), s)) saisies.push({ ...l, _o: ++seq });
      if (!Object.keys(pr).length && !saisies.length) throw new Error("Ce fichier ne ressemble pas au classeur « SAISIE DES DÉCADES » (feuilles PARAMÈTRES / sites introuvables).");
      // lignes déjà présentes (même date)
      const dates = saisies.map((x) => x.date).filter(Boolean).sort();
      let existantes = new Set();
      if (dates.length) {
        const ex = await toutLire("decade_lignes", "seq", (q) => q.gte("date", dates[0]).lte("date", dates[dates.length - 1]));
        existantes = new Set(ex.map(rowToLigne).map(cleSaisie));
      }
      const vues = new Set();
      const nouvelles = [];
      let doublons = 0, invalides = 0;
      for (const l of saisies) {
        if (!dateValide(l.date) || !l.engin) { invalides++; continue; }
        const k = cleSaisie(l);
        if (existantes.has(k)) { doublons++; continue; }
        nouvelles.push(l);
        vues.add(k);
      }
      const parSite = Object.fromEntries(SITES_DECADE.map((s) => [s, { nouvelles: nouvelles.filter((x) => x.site === s).length, total: saisies.filter((x) => x.site === s).length }]));
      setAnalyse({ params: pr, distribs: ds, engins: en, nouvelles, doublons, invalides, parSite, dates: [dates[0], dates[dates.length - 1]] });
      setEtat("");
    } catch (e) { console.error(e); setEtat(""); flash(e.message || "Lecture impossible.", "error"); }
  };

  const lancer = async () => {
    if (!analyse) return;
    setEnCours(true);
    try {
      if (majBase) {
        setEtat("Paramètres des sites…");
        const rowsP = Object.entries(analyse.params).map(([s, p]) => ({ site_key: s, ordre: SITES_DECADE.indexOf(s) + 1, client_defaut: p.clientDefaut || null, distr_defaut: p.distrDefaut || null, prod_defaut: p.prodDefaut || null, km_obligatoire: !!p.kmObligatoire, seuil_saut_km: p.seuilSautKm || 1000, tolerance: p.tolerance ?? 0.05, index_pompe_initial: p.indexPompeInitial, deux_index: !!p.deuxIndex, remarque: p.remarque || null }));
        if (rowsP.length) { const { error } = await supabase.from("decade_params").upsert(rowsP, { onConflict: "site_key" }); if (error) throw error; }
        setEtat("Distributeurs…");
        const exD = new Map(distribs.map((d) => [cle(d.nom), d]));
        const vusD = new Set();
        for (const d of analyse.distribs) {
          const k = cle(d.nom); if (vusD.has(k)) continue; vusD.add(k);
          const row = { nom: d.nom, type: d.type || null, site_origine: d.siteOrigine || null, produit: d.produit || null, index_initial: d.indexInitial, remarque: d.remarque || null, sites_servis: d.sitesServis || null };
          const cur = exD.get(k);
          const rep = cur ? await supabase.from("decade_distributeurs").update(row).eq("id", cur.id) : await supabase.from("decade_distributeurs").insert(row);
          if (rep.error) throw rep.error;
        }
        setEtat("Base des engins…");
        const exE = new Map(engins.map((e) => [`${e.site}|${cle(e.engin)}`, e]));
        const vusE = new Set(), aInserer = [];
        for (const e of analyse.engins) {
          const k = `${e.site}|${cle(e.engin)}`; if (vusE.has(k)) continue; vusE.add(k);
          const row = { site_key: e.site, engin: e.engin, client: e.client || null, categorie: e.categorie || null, imput: e.imput === null ? null : Math.round(e.imput), capacite: e.capacite, controle_km: e.controleKm, chargement: e.chargement, type_equipement: e.typeEquipement || null, modele: e.modele || null, remarque: e.remarque || null };
          const cur = exE.get(k);
          if (cur) { const { error } = await supabase.from("decade_engins").update(row).eq("id", cur.id); if (error) throw error; } else aInserer.push(row);
        }
        for (let i = 0; i < aInserer.length; i += 300) { const { error } = await supabase.from("decade_engins").insert(aInserer.slice(i, i + 300)); if (error) throw error; }
      }
      if (importSaisies && analyse.nouvelles.length) {
        const lots = [];
        const lignes = analyse.nouvelles.map((l) => ligneToRow(l, currentUserName));
        for (let i = 0; i < lignes.length; i += 250) lots.push(lignes.slice(i, i + 250));
        let fait = 0;
        for (const lot of lots) {
          setEtat(`Saisies : ${fait} / ${lignes.length}…`);
          const { error } = await supabase.from("decade_lignes").insert(lot);
          if (error) throw error;
          fait += lot.length;
        }
      }
      appendAudit?.("Décades", `Import du classeur : ${importSaisies ? analyse.nouvelles.length : 0} saisie(s)${majBase ? `, ${analyse.engins.length} engin(s), ${analyse.distribs.length} distributeur(s)` : ""}`);
      flash("Import terminé.");
      setAnalyse(null); setEtat("");
      recharger();
    } catch (e) {
      console.error(e);
      flash(/row-level|permission/i.test(e.message || "") ? "Import refusé : réservé au Superviseur." : `Import interrompu : ${e.message || e}`, "error");
    } finally { setEnCours(false); setEtat(""); }
  };

  return (
    <div className="somip-panel" style={{ padding: 16, maxWidth: 820 }}>
      <h3 style={{ margin: "0 0 6px", fontSize: 15 }}>Importer le classeur « SAISIE DES DÉCADES »</h3>
      <p style={{ margin: "0 0 12px", fontSize: 13, color: C.sub }}>Choisir le fichier .xlsm / .xlsx : l'application reprend les paramètres des sites, la table des distributeurs, la base des engins et les saisies des 8 sites. Les saisies déjà présentes dans l'application ne sont pas dupliquées (on peut donc réimporter le classeur plus tard).</p>
      <label className="somip-btn somip-btn-secondary" style={{ display: "inline-flex", gap: 6, alignItems: "center", cursor: "pointer" }}>
        <Upload size={14} /> Choisir le classeur
        <input type="file" accept=".xlsm,.xlsx,.xls" style={{ display: "none" }} onChange={(e) => { const f = e.target.files?.[0]; if (f) lire(f); e.target.value = ""; }} />
      </label>
      {etat && <p style={{ fontSize: 13, color: C.sub }}>{etat}</p>}
      {analyse && (
        <div style={{ marginTop: 14 }}>
          <table className="somip-table" style={{ maxWidth: 520 }}>
            <thead><tr><th>Site</th><th style={{ textAlign: "right" }}>Saisies dans le fichier</th><th style={{ textAlign: "right" }}>À importer</th></tr></thead>
            <tbody>{SITES_DECADE.map((s) => <tr key={s}><td>{s}</td><td style={{ textAlign: "right" }}>{fmtN(analyse.parSite[s].total)}</td><td style={{ textAlign: "right", fontWeight: 700 }}>{fmtN(analyse.parSite[s].nouvelles)}</td></tr>)}</tbody>
          </table>
          <p style={{ fontSize: 12.5, color: C.sub }}>{analyse.doublons} ligne(s) déjà présentes (ignorées) · {analyse.invalides} ligne(s) sans date valide ou sans engin (ignorées) · {analyse.engins.length} engin(s), {analyse.distribs.length} distributeur(s) et {Object.keys(analyse.params).length} site(s) paramétrés dans le fichier.</p>
          <label style={{ display: "flex", gap: 8, alignItems: "center", fontSize: 13, marginTop: 6 }}><input type="checkbox" checked={majBase} onChange={(e) => setMajBase(e.target.checked)} /> Reprendre / mettre à jour les paramètres, distributeurs et la base des engins{(distribs.length || engins.length) ? " (écrase les modifications faites dans l'application pour les mêmes engins)" : ""}</label>
          <label style={{ display: "flex", gap: 8, alignItems: "center", fontSize: 13, marginTop: 6 }}><input type="checkbox" checked={importSaisies} onChange={(e) => setImportSaisies(e.target.checked)} /> Importer les saisies ({fmtN(analyse.nouvelles.length)} nouvelle(s) ligne(s))</label>
          <button className="somip-btn somip-btn-primary" style={{ marginTop: 12 }} disabled={enCours || (!majBase && !importSaisies)} onClick={lancer}><Download size={14} /> {enCours ? "Import en cours…" : "Lancer l'import"}</button>
        </div>
      )}
    </div>
  );
}
