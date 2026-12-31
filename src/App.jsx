import React, { useState, useMemo, useEffect, useRef } from "react";
import { flushSync } from "react-dom";
import { transfertsEntreSites, decadesDuMois, lignePresentation, chargerReceptionsFigees } from "./bilanCalc.js";
import {
  LayoutDashboard, Factory, ArrowDownCircle, ArrowUpCircle, ClipboardList,
  Truck, AlertTriangle, Plus, X, Trash2, Pencil, Fuel, RotateCcw, Check,
  Users, History, Loader2, CheckCircle2, AlertCircle, CloudOff, Thermometer,
  FileBarChart, Download, Printer, TrendingDown, TrendingUp, LogOut, Lock, Mail, Menu, ImagePlus, Palette,
  ChevronsLeft, ChevronsRight, Eye, EyeOff, Clock, Calculator, ArrowRightLeft, Sun, Moon,
} from "lucide-react";
import * as XLSX from "xlsx";
import jsPDF from "jspdf";
import ReunionsView from "./Reunions";
import BilansMatieresSap from "./BilansMatieres";
import DecadesView from "./Decades";
import autoTable from "jspdf-autotable";
import pptxgen from "pptxgenjs";
import {
  BarChart, Bar, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer, Cell, ReferenceLine, Legend, AreaChart, Area,
} from "recharts";
import { supabase, SUPABASE_CONFIGURED } from "./supabaseClient.js";
import { VCF_MIN_DENSITY, VCF_MAX_DENSITY, GESTOCK_VCF_DENS_MIN, GESTOCK_VCF_DENS_MAX, GESTOCK_VCF_TEMP_MIN, GESTOCK_VCF_TEMP_MAX, correctVolumeTo15 } from "./vcf15.js";

/* ------------------------------------------------------------------ */
/* Design tokens                                                       */
/* ------------------------------------------------------------------ */
// Palette « FUELTRACK » : fond bleu nuit, cartes sombres à bordure fine, un seul accent ambre.
// C est un objet muté volontairement (applyMode ci-dessous) : chaque usage existant de C.xxx dans
// tout le fichier suit automatiquement le mode clair / sombre choisi.
const PALETTES = {
  dark: {
    bg: "#0A1522", bgAlt: "#0E1B2B", card: "#112033", card2: "#16293F", inputBg: "#0D1A2A",
    border: "#223A52", borderLight: "#1A2E44", ink: "#E9EFF5", sub: "#9DB0C3",
    blue: "#F2B01E", blueDark: "#D99A0C", orange: "#F0803C", onAccent: "#111827",
    navy: "#07111D", navyLight: "#0B1A2A",
    success: "#34C27A", danger: "#EF5350", warning: "#F2B01E",
    cardShadow: "none", cardShadowHover: "none",
  },
  light: {
    bg: "#EEF1F5", bgAlt: "#E6EBF0", card: "#FFFFFF", card2: "#F4F6F9", inputBg: "#FFFFFF",
    border: "#C9D3DE", borderLight: "#E4EAF0", ink: "#0F1D2B", sub: "#4B5E73",
    blue: "#8F5F00", blueDark: "#744C00", orange: "#C2500A", onAccent: "#FFFFFF",
    navy: "#0A1F33", navyLight: "#12304C",
    success: "#1A7F55", danger: "#C0362C", warning: "#A86A00",
    cardShadow: "0 1px 2px rgba(16,30,45,0.05)", cardShadowHover: "0 2px 8px rgba(16,30,45,0.08)",
  },
};
// Couleurs fixes de l'accent (boutons, onglet actif) — identiques dans les deux modes.
const ACCENT = "#F2B01E";
const ACCENT_DARK = "#D99A0C";
const ACCENT_INK = "#111827";
const C = { ...PALETTES.dark };
function applyMode(mode) { Object.assign(C, PALETTES[mode === "light" ? "light" : "dark"]); }
// Couleurs de marque réglables (Réglages) : utilisées uniquement par les exports PDF / PowerPoint,
// qui gardent leur apparence d'origine quel que soit le mode de l'écran.
const C_BRAND = { blue: "#0071BD", orange: "#F16B16" };
// Applique les 2 couleurs principales personnalisées (Superviseur, page Réglages) à toute
// l'application — C est un objet muté volontairement, pas remplacé, pour que chaque usage
// existant de C.blue/C.orange dans tout le fichier reflète automatiquement le nouveau thème.
function applyTheme(primary, accent) {
  if (primary && /^#[0-9A-Fa-f]{6}$/.test(primary)) C_BRAND.blue = primary;
  if (accent && /^#[0-9A-Fa-f]{6}$/.test(accent)) C_BRAND.orange = accent;
}
// Logo personnalisé (Superviseur, page Réglages) — lu directement par ReportHeader et les
// exports PDF/PowerPoint, sans avoir à faire transiter les réglages dans tous les rapports.
let CURRENT_LOGO_URL = null;
function setCurrentLogoUrl(url) { CURRENT_LOGO_URL = url || null; }
let CURRENT_LOGO_TOTAL_URL = null;
function setCurrentLogoTotalUrl(url) { CURRENT_LOGO_TOTAL_URL = url || null; }

/* ------------------------------------------------------------------ */
/* Seed / reference data                                               */
/* ------------------------------------------------------------------ */
const SITES_SEED = [
  { id: "okouma", code: "OKM", name: "Okouma", capacity: 60000, stockInitial: 38000 },
  { id: "prehomo", code: "PRH", name: "Comilog Prehomo", capacity: 50000, stockInitial: 21000 },
  { id: "lipaka", code: "LPK", name: "AMD Lipaka", capacity: 30000, stockInitial: 9500 },
  { id: "fcv", code: "FCV", name: "Setrag FCV", capacity: 25000, stockInitial: 14200 },
  { id: "benguia", code: "GSB", name: "Setrag GSEZ Benguia", capacity: 25000, stockInitial: 6100 },
  { id: "cim", code: "CIM", name: "CIM", capacity: 20000, stockInitial: 11800 },
  { id: "traction", code: "GTR", name: "Gare Traction", capacity: 15000, stockInitial: 3200 },
  { id: "cmm", code: "CMM", name: "CMM (C2M)", capacity: 20000, stockInitial: 16000 },
];

const TRUCKS = ["FK253AA", "FK254AA", "JJ751AA", "JJ752AA", "JJ763AA", "JL232AA"];
// Lubrifiants gérés sur Prehomo et Okouma uniquement, en plus du gasoil.
const LUBRICANTS = [
  { id: "ac30", label: "AC30", densite: 0.89 },
  { id: "ac50", label: "AC50", densite: 0.90 },
  { id: "sw10", label: "SW10", densite: 0.88 },
  { id: "rubia_tir7400", label: "Rubia Tir7400", densite: 0.883 },
];
const LUBRICANT_SITE_IDS = ["prehomo", "okouma"];
// Certains sites ont plusieurs compteurs physiques distincts pour les sorties, identifiés
// par le code du site (plus fiable que l'id interne). Par défaut : un seul compteur.
const SITE_METERS_BY_CODE = {
  PRH: ["Poste 1", "Poste 2"],
  OKM: ["Poste 1", "Poste 2"],
  LPK: ["Compteur 1", "Compteur 2"],
  CMM: ["Compteur 1", "Compteur 2"],
  GTR: ["Compteur 1", "Compteur 2"],
  FCV: ["Compteur"],
  GSB: ["Compteur"],
  CIM: ["Compteur 1", "Compteur 2", "Compteur Agglo"],
};
function metersForSite(site, dynamicMeters) {
  if (!site) return ["Compteur"];
  const dyn = (dynamicMeters || []).filter((m) => m.siteId === site.id).map((m) => m.name);
  if (dyn.length) return dyn;
  if (site.isMobile) return ["Poste 1", "Poste 2"];
  return SITE_METERS_BY_CODE[site.code] || ["Compteur"];
}
const PRODUCTS = [{ id: "gasoil", label: "Gasoil" }, ...LUBRICANTS];

const MOVEMENTS_SEED = [
  { id: "m1", siteId: "okouma", type: "reception", date: "2026-08-28", quantity: 15000, delta: 15000, ref: "BL-2891", commentaire: "Livraison TotalEnergies", isDemo: true },
  { id: "m2", siteId: "okouma", type: "sortie_camion", date: "2026-08-30", quantity: 4200, delta: -4200, camion: "Camion Laitier 2", destination: "Carrière Nord — Engins", commentaire: "", isDemo: true },
  { id: "m3", siteId: "prehomo", type: "sortie", date: "2026-09-01", quantity: 2600, delta: -2600, destinataire: "Atelier mécanique", commentaire: "", isDemo: true },
  { id: "m4", siteId: "lipaka", type: "reception", date: "2026-09-02", quantity: 8000, delta: 8000, ref: "BL-2903", commentaire: "", isDemo: true },
  { id: "m5", siteId: "traction", type: "sortie", date: "2026-09-02", quantity: 1800, delta: -1800, destinataire: "Locomotive 12", commentaire: "", isDemo: true },
];

const SETTINGS_SEED = { objectifFreinte: 3, logoUrl: null, logoTotalUrl: null, loginBgUrl: null, colorPrimary: "#0071BD", colorAccent: "#F16B16" };
const rowToSettings = (r) => r ? {
  objectifFreinte: Number(r.objectif_freinte), logoUrl: r.logo_url || null, logoTotalUrl: r.logo_total_url || null, loginBgUrl: r.login_bg_url || null,
  colorPrimary: r.color_primary || "#0071BD", colorAccent: r.color_accent || "#F16B16",
} : SETTINGS_SEED;

const TYPE_META = {
  reception: { label: "Réception", get color() { return C.success; }, sign: "+" },
  sortie: { label: "Vente", get color() { return C.ink; }, sign: "" },
  sortie_camion: { label: "Sortie vers camion laitier", get color() { return C.orange; }, sign: "−" },
  retour_camion: { label: "Retour camion (cuve)", get color() { return C.success; }, sign: "+" },
  retour_cuve_camion: { label: "Retour cuve (camion)", get color() { return C.danger; }, sign: "−" },
  ajustement: { label: "Ajustement d'inventaire", get color() { return C.blue; }, sign: "±" },
  transfert: { label: "Transfert entre sites", get color() { return C.blue; }, sign: "±" },
  transfert_camion: { label: "Transfert entre camions", get color() { return C.blue; }, sign: "±" },
};

const todayStr = () => new Date().toISOString().slice(0, 10);
// Dernier jour du mois d'une date "AAAA-MM-JJ" (ex. 2026-11-15 → 2026-11-30).
const lastDayOfMonthStr = (d) => { const [y, m] = String(d || todayStr()).split("-").map(Number); return `${y}-${String(m).padStart(2, "0")}-${String(new Date(y, m, 0).getDate()).padStart(2, "0")}`; };

// ---- Saisie hors-connexion : file d'attente locale, synchronisée dès le retour du réseau ----
const OFFLINE_QUEUE_KEY = "somip_offline_queue_v1";
function readOfflineQueue() {
  try { return JSON.parse(localStorage.getItem(OFFLINE_QUEUE_KEY) || "[]"); } catch (e) { return []; }
}
function writeOfflineQueue(q) {
  try { localStorage.setItem(OFFLINE_QUEUE_KEY, JSON.stringify(q)); } catch (e) { /* stockage indisponible : tant pis, pas bloquant */ }
}
function isNetworkError(e) {
  if (!navigator.onLine) return true;
  // Un blocage temporaire de Supabase (quota dépassé — HTTP 402) doit être traité comme une
  // coupure : l'appareil est bien connecté, mais le serveur refuse de répondre pour l'instant.
  // Même conséquence pratique qu'une vraie coupure réseau : conserver la saisie et réessayer
  // plus tard, plutôt que de la perdre. Supabase transmet le code HTTP dans "status" — c'est le
  // signal le plus fiable ; le texte du message sert de filet de sécurité si jamais ce champ
  // manque pour une raison ou une autre.
  const status = e?.status ?? e?.originalError?.status;
  if (status === 402 || status === "402") return true;
  const msg = String(e?.message || e?.details || e || "");
  return /fetch|network|Failed to fetch|NetworkError|ERR_INTERNET|Délai dépassé|\b402\b|payment required|quota.{0,20}(exceed|exhaust)/i.test(msg);
}
// Explique, en français et pour l'affichage dans le badge « Hors-connexion », POURQUOI l'appli est passée en mode cache.
function explainOfflineCause(e) {
  if (!navigator.onLine) return "le navigateur se déclare hors ligne (pas de réseau)";
  const status = e?.status ?? e?.originalError?.status;
  if (status === 402 || status === "402") return "quota Supabase dépassé (erreur 402) : la base refuse de répondre";
  const msg = String(e?.message || e?.details || e || "");
  if (/Délai dépassé/i.test(msg)) return "la base n'a pas répondu à temps";
  if (/fetch|network|ERR_INTERNET/i.test(msg)) return "connexion à la base interrompue ou bloquée (réseau, pare-feu, VPN)";
  return msg ? msg.slice(0, 140) : "cause inconnue";
}
// ---- Cache local des données essentielles, pour ouvrir l'appli et saisir même sans AUCUN
// réseau au démarrage (pas seulement une coupure en cours de route). Un jeu de données par
// compte (userId), pour ne pas mélanger sur un appareil partagé.
const APP_CACHE_PREFIX = "somip_offline_cache_v1_";
function readAppCache(userId) {
  try { return JSON.parse(localStorage.getItem(APP_CACHE_PREFIX + userId) || "null"); } catch (e) { return null; }
}
function writeAppCache(userId, data) {
  try { localStorage.setItem(APP_CACHE_PREFIX + userId, JSON.stringify(data)); } catch (e) { /* stockage plein ou indisponible : tant pis, pas bloquant */ }
}
// Pointeur léger vers la dernière identité connectée avec succès sur cet appareil — sert de
// secours quand le jeton de connexion a expiré (au bout d'~1h) et qu'aucun réseau n'est
// disponible pour le renouveler : on continue avec cette identité plutôt que de bloquer
// l'opérateur sur le terrain avec un écran de connexion auquel il ne peut pas répondre.
const LAST_USER_KEY = "somip_last_user_v1";
function readLastUserPointer() {
  try { return JSON.parse(localStorage.getItem(LAST_USER_KEY) || "null"); } catch (e) { return null; }
}
function writeLastUserPointer(p) {
  try { localStorage.setItem(LAST_USER_KEY, JSON.stringify(p)); } catch (e) { /* pas bloquant */ }
}
function clearLastUserPointer() {
  try { localStorage.removeItem(LAST_USER_KEY); } catch (e) { /* pas bloquant */ }
}
const FRENCH_MONTHS = ["janvier", "février", "mars", "avril", "mai", "juin", "juillet", "août", "septembre", "octobre", "novembre", "décembre"];
// Un inventaire "mensuel" saisi le 1er (ou les tout premiers jours) du mois représente la
// clôture du mois PRÉCÉDENT, pas celui en cours — on recule donc d'un jour avant de déterminer
// le mois du titre, pour qu'un inventaire du 1er octobre s'affiche bien "fin septembre".
function monthLabelForClosing(dateStr) {
  const d = new Date(`${dateStr}T00:00:00`);
  d.setDate(d.getDate() - 1);
  return FRENCH_MONTHS[d.getMonth()];
}
function formatDateLong(dateStr) {
  const [y, m, d] = dateStr.split("-").map(Number);
  return `${d} ${FRENCH_MONTHS[m - 1]} ${y}`;
}
function formatDateShort(dateStr) {
  const [y, m, d] = dateStr.split("-").map(Number);
  return `${pad2(d)}/${pad2(m)}/${y}`;
}
// Les camions ne livrent/reprennent que par multiples de 5000 L (5000/15000/20000/35000) :
// toute demande d'approvisionnement est arrondie à l'inférieur, au multiple de 5000 le plus proche.
function roundDown5000(n) {
  return Math.floor(Math.max(0, n) / 5000) * 5000;
}
const currentMonth = () => new Date().toISOString().slice(0, 7);
const fmt = (n) => {
  const r = Math.round(n);
  const neg = r < 0;
  const s = Math.abs(r).toString().replace(/\B(?=(\d{3})+(?!\d))/g, " ");
  return neg ? `-${s}` : s;
};
const uid = () => Math.random().toString(36).slice(2, 10);
// Règle commune de robustesse des mots de passe : au moins 8 caractères, avec au moins une
// majuscule. Utilisée à la création de compte et à la réinitialisation.
const PASSWORD_RULE_MSG = "Le mot de passe doit contenir au moins 8 caractères, dont une majuscule.";
function isStrongPassword(pw) {
  return typeof pw === "string" && pw.length >= 8 && /[A-Z]/.test(pw);
}

/**
 * Classification d'un écart d'inventaire.
 * Stock théorique = Stock initial + Réceptions − Sorties (déjà porté par stockOf()).
 * Écart = Stock physique − Stock théorique.
 *  - écart < 0  -> PERTE (le physique est inférieur au théorique)
 *  - écart > 0  -> GAIN (le physique est supérieur au théorique)
 *  - écart = 0  -> aucun écart
 * Taux de freinte = |écart| ÷ Stock théorique × 1000, exprimé en ‰, et ne
 * s'applique qu'aux PERTES (le terme "freinte" désigne un manquant, pas un excédent).
 * Objectif = seuil de tolérance (‰) fixé par SOMIP (par défaut 3/1000).
 */
function classifyEcart(ecartL, theorique, objectif) {
  const ecartPermille = theorique !== 0 ? (ecartL / theorique) * 1000 : 0;
  const nature = ecartL === 0 ? "neutre" : ecartL < 0 ? "perte" : "gain";
  const tauxFreinte = nature === "perte" ? Math.abs(ecartPermille) : 0;
  let conformite;
  if (nature === "neutre") conformite = "conforme";
  else if (nature === "perte") conformite = tauxFreinte <= objectif ? "conforme" : "non_conforme";
  else conformite = Math.abs(ecartPermille) <= objectif ? "conforme" : "a_verifier";
  return { ecartL, ecartPermille, nature, tauxFreinte, objectif, conformite };
}

const NATURE_META = {
  perte: { label: "Perte", get color() { return C.danger; } },
  gain: { label: "Gain", get color() { return C.success; } },
  neutre: { label: "Aucun écart", get color() { return C.sub; } },
};

const CONFORMITE_META = {
  conforme: { label: "Conforme à l'objectif", get color() { return C.success; } },
  non_conforme: { label: "Hors objectif (freinte)", get color() { return C.danger; } },
  a_verifier: { label: "Excédent à vérifier", get color() { return C.warning; } },
};

// Conversion à 15 °C : voir vcf15.js (partagé avec le module Bilans matières).
// Quantité "officielle" d'un mouvement pour la comptabilisation à 15°C :
// le volume corrigé s'il a été renseigné (température + densité), sinon le
// volume ambiant en repli (mouvement sans mesure de température/densité).
function movementQty15(m) {
  return m.volumeCorrige15 !== undefined ? m.volumeCorrige15 : m.quantity;
}
// Colonnes à écrire quand on AJOUTE, CORRIGE ou EFFACE la température et la densité d'une réception.
// Les deux valeurs présentes : on recalcule la correction à 15°C (densité à 15°C, VCF, volume corrigé).
// Une seule des deux : on l'enregistre telle quelle — la valeur saisie n'est plus perdue —, mais sans
// correction à 15°C, qui exige les deux. Aucune des deux : on efface tout (champs vidés volontairement).
function tempDensiteUpdateRow(quantity, temperatureC, densiteObservee) {
  const has = (v) => v !== "" && v !== null && v !== undefined && Number.isFinite(Number(v));
  const hasTemp = has(temperatureC), hasDens = has(densiteObservee);
  if (hasTemp && hasDens) {
    const corr = correctVolumeTo15({ volumeAmbiant: quantity, tempC: Number(temperatureC), densiteObservee: Number(densiteObservee) });
    return { temperature_c: Number(temperatureC), densite_observee: Number(densiteObservee), densite15: corr ? corr.densite15 : null, vcf: corr ? corr.vcf : null, volume_corrige15: corr ? corr.volume15 : null };
  }
  return { temperature_c: hasTemp ? Number(temperatureC) : null, densite_observee: hasDens ? Number(densiteObservee) : null, densite15: null, vcf: null, volume_corrige15: null };
}

// ---- Mesure prélevée SUR SITE à chaque réception (température + densité) ----
// Plages de cohérence (avertissement seulement, jamais bloquant) : gasoil, densité en kg/m³.
const MESURE_TEMP_MIN = 15, MESURE_TEMP_MAX = 45, MESURE_DENS_MIN = 800, MESURE_DENS_MAX = 860;
const nombreSaisi = (v) => v !== "" && v !== null && v !== undefined && Number.isFinite(Number(v));
function avertissementsMesureSite(temp, dens) {
  const w = [];
  if (nombreSaisi(temp) && (Number(temp) < MESURE_TEMP_MIN || Number(temp) > MESURE_TEMP_MAX)) w.push(`Température de ${Number(temp)} °C inhabituelle (attendu : entre ${MESURE_TEMP_MIN} et ${MESURE_TEMP_MAX} °C) — vérifie la valeur.`);
  if (nombreSaisi(dens) && (Number(dens) < MESURE_DENS_MIN || Number(dens) > MESURE_DENS_MAX)) w.push(`Densité de ${Number(dens)} anormale pour du gasoil (attendu : ${MESURE_DENS_MIN} à ${MESURE_DENS_MAX} kg/m³, par exemple 845 et non 0,845) — vérifie la valeur.`);
  return w;
}
// Champs d'un mouvement « réception » avec mesure site complète : la mesure site est enregistrée ET sert au calcul à 15°C
// (température/densité/volume corrigé = ceux que lisent déjà le registre, le Bilan matières et les autres modules).
function receptionMesureSiteFields(quantity, temp, dens) {
  const corr = correctVolumeTo15({ volumeAmbiant: quantity, tempC: Number(temp), densiteObservee: Number(dens) });
  return { temperatureSite: Number(temp), densiteSite: Number(dens), temperatureC: Number(temp), densiteObservee: Number(dens), ...(corr ? { densite15: corr.densite15, vcf: corr.vcf, volumeCorrige15: corr.volume15 } : {}) };
}
// Colonnes à écrire quand on AJOUTE, CORRIGE ou EFFACE la mesure site d'une réception déjà enregistrée.
function mesureSiteUpdateRow(quantity, temp, dens) {
  return { ...tempDensiteUpdateRow(quantity, temp, dens), temperature_site: nombreSaisi(temp) ? Number(temp) : null, densite_site: nombreSaisi(dens) ? Number(dens) : null };
}
const aMesureSite = (m) => nombreSaisi(m.temperatureSite) && nombreSaisi(m.densiteSite);
// Réception de gasoil avec un N° de bon de livraison mais sans mesure site (anciennes saisies) : valable, simplement signalée.
const receptionSansMesureSite = (m) => m.type === "reception" && (m.product || "gasoil") === "gasoil" && String(m.ref || "").trim() !== "" && !aMesureSite(m);
function PastilleMesureManquante() {
  return <span title="Température et densité prélevées sur site non saisies pour ce bon : la réception reste valable, à compléter." style={{ display: "inline-block", background: "rgba(242,176,30,0.2)", color: "#B45309", borderRadius: 10, padding: "1px 8px", fontSize: 10.5, fontWeight: 700, whiteSpace: "nowrap" }}>mesure site manquante</span>;
}

/* ------------------------------------------------------------------ */
/* Rapports — fonctions de calcul par période                          */
/* ------------------------------------------------------------------ */
// Calcule le stock à une date donnée en s'ancrant sur la DERNIÈRE JAUGE MESURÉE connue
// avant cette date (le stock fin d'un jour devient le stock début du jour suivant), et non
// sur un cumul théorique indépendant depuis le stock initial. Si aucune jauge n'a encore été
// mesurée pour ce site/produit, on retombe sur le cumul depuis le stock initial du site.
function anchoredStock(siteId, stockInitialFallback, movements, inventaires, product, cutoffDate, inclusive) {
  const priorInv = pickLatestInv(
    inventaires.filter((i) => i.siteId === siteId && (i.product || "gasoil") === product && (inclusive ? i.date <= cutoffDate : i.date < cutoffDate))
  );
  if (priorInv) {
    const afterMovs = movements.filter((m) => m.siteId === siteId && (m.product || "gasoil") === product && m.date > priorInv.date && (inclusive ? m.date <= cutoffDate : m.date < cutoffDate));
    return afterMovs.reduce((a, m) => a + m.delta, priorInv.stockPhysique);
  }
  const movs = movements.filter((m) => m.siteId === siteId && (m.product || "gasoil") === product && (inclusive ? m.date <= cutoffDate : m.date < cutoffDate));
  return movs.reduce((a, m) => a + m.delta, stockInitialFallback);
}
function stockBeforeDate(site, movements, dateExclusive, inventaires) {
  return anchoredStock(site.id, site.stockInitial, movements, inventaires || [], "gasoil", dateExclusive, false);
}
function stockThroughDate(site, movements, dateInclusive, inventaires) {
  return anchoredStock(site.id, site.stockInitial, movements, inventaires || [], "gasoil", dateInclusive, true);
}
function anchoredStock15(siteId, stockInitialFallback, movements, inventaires, product, cutoffDate, inclusive) {
  const priorInv = pickLatestInv(
    inventaires.filter((i) => i.siteId === siteId && (i.product || "gasoil") === product && i.stockPhysique15 !== undefined && (inclusive ? i.date <= cutoffDate : i.date < cutoffDate))
  );
  if (priorInv) {
    const afterMovs = movements.filter((m) => m.siteId === siteId && (m.product || "gasoil") === product && m.date > priorInv.date && (inclusive ? m.date <= cutoffDate : m.date < cutoffDate));
    return afterMovs.reduce((a, m) => a + Math.sign(m.delta) * movementQty15(m), priorInv.stockPhysique15);
  }
  const movs = movements.filter((m) => m.siteId === siteId && (m.product || "gasoil") === product && (inclusive ? m.date <= cutoffDate : m.date < cutoffDate));
  return movs.reduce((a, m) => a + Math.sign(m.delta) * movementQty15(m), stockInitialFallback);
}
function stockBeforeDate15(site, movements, dateExclusive, inventaires) {
  return anchoredStock15(site.id, site.stockInitial, movements, inventaires || [], "gasoil", dateExclusive, false);
}
function stockBeforeDateProduct(stockInitial, movements, siteId, product, dateExclusive, inventaires) {
  return anchoredStock(siteId, stockInitial, movements, inventaires || [], product, dateExclusive, false);
}
function movementsInRange(movements, siteId, startInclusive, endInclusive, product = "gasoil") {
  return movements.filter((m) => m.siteId === siteId && (m.product || "gasoil") === product && m.date >= startInclusive && m.date <= endInclusive);
}
function sumQty15(list, types) {
  return list.filter((m) => types.includes(m.type)).reduce((a, m) => a + movementQty15(m), 0);
}
// Retourne l'inventaire le plus récent d'une liste (date la plus tardive, puis heure de
// saisie la plus tardive en cas d'égalité) — "la dernière jauge saisie" pour cette journée.
// Réunit tous les relevés d'index (compteur/poste) d'une journée en une seule ligne lisible —
// contrairement à un simple "premier avant / dernier après", ceci n'en perd aucun quand la
// journée a été saisie sur plusieurs postes/compteurs.
function indexPairsLabel(dayMovs, types) {
  const withIndex = dayMovs
    .filter((m) => types.includes(m.type) && m.indexAvant !== undefined && m.indexApres !== undefined)
    .sort((a, b) => (a.createdAt || "").localeCompare(b.createdAt || ""));
  if (withIndex.length === 0) return null;
  return withIndex.map((m) => `${m.compteur ? m.compteur + " : " : ""}${fmt(m.indexAvant)} → ${fmt(m.indexApres)}`).join("  ·  ");
}
// Même principe qu'indexPairsLabel, pour la température et la densité saisies à la réception
// (correction VCF) — les réceptions d'une même journée sont listées côte à côte.
function tempDensiteLabel(dayMovs, types) {
  const withData = dayMovs
    .filter((m) => types.includes(m.type) && (m.temperatureC !== undefined || m.densiteObservee !== undefined))
    .sort((a, b) => (a.createdAt || "").localeCompare(b.createdAt || ""));
  if (withData.length === 0) return null;
  return withData.map((m) => {
    const parts = [];
    if (m.temperatureC !== undefined) parts.push(`${m.temperatureC}°C`);
    if (m.densiteObservee !== undefined) parts.push(`densité ${m.densiteObservee}`);
    return parts.join(", ");
  }).join("  ·  ");
}
function pickLatestInv(list) {
  return list.reduce((best, cur) => {
    if (!best) return cur;
    if (cur.date !== best.date) return cur.date > best.date ? cur : best;
    return (cur.createdAt || "") > (best.createdAt || "") ? cur : best;
  }, null);
}
function sumQty(list, types) {
  return list.filter((m) => types.includes(m.type)).reduce((a, m) => a + m.quantity, 0);
}
// Somme des variations de stock (delta, signées) de certains types — ex. transfert entre camions laitiers (−envoyé / +reçu).
function sumDelta(list, types) { return list.filter((m) => types.includes(m.type)).reduce((a, m) => a + (Number(m.delta) || 0), 0); }
function pad2(n) { return String(n).padStart(2, "0"); }
// Gain/Perte cumulé du mois (gasoil, à l'ambiance) d'UN site fixe OU d'UN camion laitier, du 1er du mois de `viewDate` jusqu'à `viewDate`.
// UNE SEULE fonction, utilisée par le Tableau de bord général (total réseau) ET par le Tableau de bord par site : les deux ne peuvent plus différer.
// Jour par jour : écart = dernière jauge du jour − stock théorique (stock de départ ancré sur la dernière jauge connue + réceptions + retours camions − ventes − chargements camions).
function gainPerteMois(site, movements, inventaires, viewDate, startDate) {
  const month = viewDate.slice(0, 7);
  let ecartCumule = 0, daysWithJauge = 0;
  let cur = new Date(startDate || `${month}-01`);
  const end = new Date(viewDate);
  while (cur <= end) {
    const d = `${cur.getFullYear()}-${pad2(cur.getMonth() + 1)}-${pad2(cur.getDate())}`;
    const stockDebut = stockBeforeDate(site, movements, d, inventaires);
    const dayMovs = movements.filter((m) => m.siteId === site.id && (m.product || "gasoil") === "gasoil" && m.date === d);
    const reception = sumQty(dayMovs, ["reception"]);
    const ventes = sumQty(dayMovs, ["sortie"]); // camion : flux brut du compteur (retour cuve inclus, cf. théorique)
    const chargementLaitiers = site.isMobile ? 0 : sumQty(dayMovs, ["sortie_camion"]);
    const retourCamions = site.isMobile ? 0 : sumQty(dayMovs, ["retour_camion"]);
    const theorique = stockDebut + reception + retourCamions - ventes - chargementLaitiers + sumDelta(dayMovs, ["transfert_camion"]);
    const inv = pickLatestInv(inventaires.filter((i) => i.siteId === site.id && (i.product || "gasoil") === "gasoil" && i.date === d));
    if (inv) { ecartCumule += inv.stockPhysique - theorique; daysWithJauge++; }
    cur.setDate(cur.getDate() + 1);
  }
  return { ecartCumule, daysWithJauge };
}
// Même calcul que gainPerteMois, mais à 15°C (volumes corrigés des réceptions, jauges à 15°C) — jours sans jauge à 15°C ignorés.
function gainPerteMois15(site, movements, inventaires, viewDate) {
  const month = viewDate.slice(0, 7);
  let ecartCumule = 0, daysWithJauge = 0;
  let cur = new Date(`${month}-01`);
  const end = new Date(viewDate);
  while (cur <= end) {
    const d = `${cur.getFullYear()}-${pad2(cur.getMonth() + 1)}-${pad2(cur.getDate())}`;
    const dayMovs = movements.filter((m) => m.siteId === site.id && (m.product || "gasoil") === "gasoil" && m.date === d);
    const theorique = stockBeforeDate15(site, movements, d, inventaires) + sumQty15(dayMovs, ["reception"]) + sumQty15(dayMovs, ["retour_camion"]) - sumQty15(dayMovs, ["sortie"]) - sumQty15(dayMovs, ["sortie_camion"]);
    const inv = pickLatestInv(inventaires.filter((i) => i.siteId === site.id && (i.product || "gasoil") === "gasoil" && i.date === d && i.stockPhysique15 !== undefined));
    if (inv) { ecartCumule += inv.stockPhysique15 - theorique; daysWithJauge++; }
    cur.setDate(cur.getDate() + 1);
  }
  return { ecartCumule, daysWithJauge };
}
function decadeBounds(dateStr) {
  const [y, m, d] = dateStr.split("-").map(Number);
  let startDay, endDay, label;
  if (d <= 10) { startDay = 1; endDay = 10; label = "1ère décade"; }
  else if (d <= 20) { startDay = 11; endDay = 20; label = "2e décade"; }
  else { startDay = 21; endDay = new Date(y, m, 0).getDate(); label = "3e décade"; }
  return { start: `${y}-${pad2(m)}-${pad2(startDay)}`, end: `${y}-${pad2(m)}-${pad2(endDay)}`, label, monthLabel: `${pad2(m)}/${y}` };
}
function monthBounds(monthStr) {
  const [y, m] = monthStr.split("-").map(Number);
  const lastDay = new Date(y, m, 0).getDate();
  return { start: `${monthStr}-01`, end: `${monthStr}-${pad2(lastDay)}` };
}

function exportToExcel(filename, sheets) {
  const wb = XLSX.utils.book_new();
  sheets.forEach(({ name, rows }) => {
    const ws = XLSX.utils.json_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, name.slice(0, 31));
  });
  XLSX.writeFile(wb, filename);
}

// Génère un PDF téléchargeable avec l'en-tête SOMIP (bandeau bleu/orange) et un tableau —
// pour un envoi direct par mail, sans passer par la boîte de dialogue d'impression.
function hexToRgb(hex) {
  const h = hex.replace("#", "");
  return [parseInt(h.slice(0, 2), 16), parseInt(h.slice(2, 4), 16), parseInt(h.slice(4, 6), 16)];
}
async function loadImageDataUrl(url) {
  const res = await fetch(url);
  const blob = await res.blob();
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onloadend = () => resolve(reader.result);
    reader.onerror = reject;
    reader.readAsDataURL(blob);
  });
}
async function exportToPdf({ filename, title, period, columns, rows, totalsRow, sections, sideBySide = false, centerTitle = false, subtitle, bigPeriod = false }) {
  const doc = new jsPDF({ orientation: "landscape", unit: "pt", format: "a4" });
  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const [pR, pG, pB] = hexToRgb(C_BRAND.blue), [aR, aG, aB] = hexToRgb(C_BRAND.orange);
  const marginX = 32;

  // Bandeau bicolore SOMIP.
  doc.setFillColor(pR, pG, pB);
  doc.rect(0, 0, pageWidth * 0.6, 7, "F");
  doc.setFillColor(aR, aG, aB);
  doc.rect(pageWidth * 0.6, 0, pageWidth * 0.4, 7, "F");

  let textX = marginX;
  if (CURRENT_LOGO_URL) {
    try {
      const dataUrl = await loadImageDataUrl(CURRENT_LOGO_URL);
      const fmt = dataUrl.includes("image/png") ? "PNG" : "JPEG";
      doc.addImage(dataUrl, fmt, marginX, 18, 30, 30);
      textX = marginX + 40;
    } catch (e) { /* logo indisponible : on continue sans */ }
  }
  doc.setFont("helvetica", "bold");
  doc.setFontSize(16);
  doc.setTextColor(pR, pG, pB);
  doc.text("SOMIP", textX, 32);
  doc.setFont("helvetica", "normal");
  doc.setFontSize(9.5);
  doc.setTextColor(110, 120, 130);
  doc.text("Stock Gasoil · Zone Sud-Est · Gabon", textX, 46);
  doc.setDrawColor(226, 230, 234);
  doc.setLineWidth(0.75);
  doc.line(marginX, 62, pageWidth - marginX, 62);

  const titleX = centerTitle ? pageWidth / 2 : marginX;
  const titleOpts = centerTitle ? { align: "center" } : {};
  doc.setFont("helvetica", "bold");
  doc.setFontSize(18);
  doc.setTextColor(20, 30, 40);
  doc.text(title, titleX, 86, titleOpts);
  let afterTitleY = 86;
  if (subtitle) {
    doc.setFont("helvetica", "normal");
    doc.setFontSize(11);
    doc.setTextColor(90, 100, 110);
    doc.text(subtitle, titleX, 102, titleOpts);
    afterTitleY = 102;
  }
  if (period) {
    doc.setFont("helvetica", "bold");
    doc.setFontSize(bigPeriod ? 26 : 11);
    doc.setTextColor(aR, aG, aB);
    doc.text(period, titleX, afterTitleY + (bigPeriod ? 30 : 17), titleOpts);
    afterTitleY += bigPeriod ? 30 : 17;
  }

  const tableSections = sections && sections.length ? sections : [{ columns, rows, totalsRow }];
  let startY = afterTitleY + 20;
  const fullWidth = pageWidth - marginX * 2;

  const drawSection = (sec, x, w, y) => {
    let sy = y;
    if (sec.heading) {
      doc.setFillColor(pR, pG, pB);
      doc.roundedRect(x, sy, w, 22, 3, 3, "F");
      doc.setFont("helvetica", "bold");
      doc.setFontSize(10.5);
      doc.setTextColor(255, 255, 255);
      doc.text(sec.heading.toUpperCase(), x + 10, sy + 15);
      sy += 22 + 8;
    }
    autoTable(doc, {
      startY: sy,
      head: [sec.columns],
      body: sec.rows,
      foot: sec.totalsRow ? [sec.totalsRow] : undefined,
      theme: "grid",
      headStyles: { fillColor: [pR, pG, pB], textColor: 255, fontStyle: "bold", fontSize: sideBySide ? 8.5 : 10, halign: "right", cellPadding: sideBySide ? 5 : 7 },
      footStyles: { fillColor: [246, 248, 249], textColor: [20, 30, 40], fontStyle: "bold", fontSize: sideBySide ? 8.5 : 10, lineWidth: { top: 1.2 }, lineColor: [aR, aG, aB] },
      bodyStyles: { fontSize: sideBySide ? 8 : 9.5, cellPadding: sideBySide ? 4.5 : 6.5, textColor: [40, 48, 56] },
      alternateRowStyles: { fillColor: [249, 250, 251] },
      styles: { font: "helvetica", lineColor: [226, 230, 234], lineWidth: 0.5 },
      columnStyles: { 0: { halign: "left", fontStyle: "bold" } },
      margin: { left: x, right: pageWidth - x - w },
      tableWidth: w,
      didParseCell: (data) => {
        if (data.column.index === 0) data.cell.styles.halign = "left";
      },
    });
    return doc.lastAutoTable.finalY;
  };

  // Un "groupe" peut être une section unique, ou plusieurs sous-tableaux empilés dans une
  // même colonne (ex : Lubrifiant — Prehomo puis Lubrifiant — Okouma, l'un sous l'autre).
  const drawGroup = (group, x, w, y) => {
    if (!Array.isArray(group)) return drawSection(group, x, w, y);
    let sy = y;
    group.forEach((sec) => { sy = drawSection(sec, x, w, sy) + 16; });
    return sy - 16;
  };

  if (sideBySide && tableSections.length === 2) {
    // Deux colonnes juxtaposées (au lieu d'empilées) : tient sur une seule page dans la
    // plupart des cas, plus lisible pour comparer Gasoil et Lubrifiants côte à côte.
    const gap = 18;
    const halfWidth = (fullWidth - gap) / 2;
    const leftX = marginX, rightX = marginX + halfWidth + gap;
    const yLeft = drawGroup(tableSections[0], leftX, halfWidth, startY);
    const yRight = drawGroup(tableSections[1], rightX, halfWidth, startY);
    startY = Math.max(yLeft, yRight) + 26;
  } else {
    tableSections.forEach((sec) => {
      startY = drawGroup(sec, marginX, fullWidth, startY) + 26;
    });
  }

  // Pied de page : date d'édition discrète + numéro de page (pas dans l'en-tête, pour ne pas
  // surcharger le titre — l'utilisateur ne veut pas de date/heure en haut sur certains rapports).
  const pageCount = doc.internal.getNumberOfPages();
  for (let i = 1; i <= pageCount; i++) {
    doc.setPage(i);
    doc.setFont("helvetica", "normal");
    doc.setFontSize(8);
    doc.setTextColor(150, 158, 165);
    doc.text(`Page ${i} / ${pageCount}`, pageWidth - marginX, pageHeight - 18, { align: "right" });
  }

  doc.save(filename);
}

// Procès-verbal d'inventaire officiel (inopiné/mensuel), cuve par cuve, avec 3 cases de
// signature (SOMIP / Opérateur / TotalEnergies Marketing) — document portrait, à imprimer et signer.
// Exposition — reproduction fidèle du modèle Excel fourni : bandeau orange, logo, en-tête
// EXPOSITION AU [date] - ZONE SUD-EST / DECADE N°[n] - [mois année], tableau Gasoil (8 sites,
// dans l'ordre fourni) à gauche, tableau Lubrifiant vrac (4 produits × Prehomo/Okouma) à droite.
// Exposition — reproduction fidèle du modèle Excel fourni : UNE SEULE grille A:L, dessinée
// cellule par cellule (avec fusions), pas deux tableaux séparés. Bandeau orange, logo, en-tête
// EXPOSITION AU [date] - ZONE SUD-EST / DECADE N°[n] - [mois année]. Colonnes A-D : Gasoil
// (8 sites, dans l'ordre fourni, + TOTAL). Colonnes E-L : Lubrifiant vrac (4 produits, une
// ligne Prehomo puis une ligne Okouma), à l'intérieur de la même grille.
async function exportExpositionModelPdf({ dateStr, decadeNum, monthLabel, gasoilRows, totalVentes, totalStock, totalDemande, productOrder, lubFor, filename }) {
  const doc = new jsPDF({ orientation: "landscape", unit: "pt", format: "a4" });
  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const marginX = 26;

  const RED = [192, 80, 77];           // #C0504D
  const NAVY = [31, 42, 68];           // #1F2A44
  const TERRACOTTA = [217, 115, 78];   // #D9734E
  const GREY_LIGHT = [231, 233, 236];  // #E7E9EC
  const GREY_BLOCK = [236, 236, 236];
  const BLUE_TOTAL = [58, 110, 165];   // #3A6EA5
  const GREEN = [46, 107, 79];         // #2E6B4F
  const PURPLE = [59, 42, 74];         // #3B2A4A
  const ORANGE_LIGHT = [232, 165, 114];
  const DARK_GREY_TEXT = [43, 43, 43];
  const WHITE = [255, 255, 255];
  const BORDER = [138, 145, 153];

  // ---- En-tête ----
  const bandH = 14;
  doc.setFillColor(...RED);
  doc.rect(0, 0, pageWidth, bandH, "F");

  const headerH = 54;
  const headerBottom = bandH + headerH;

  let textX = marginX;
  if (CURRENT_LOGO_URL) {
    try {
      const dataUrl = await loadImageDataUrl(CURRENT_LOGO_URL);
      const fmtImg = dataUrl.includes("image/png") ? "PNG" : "JPEG";
      doc.addImage(dataUrl, fmtImg, marginX, bandH + 10, 28, 28);
      textX = marginX + 36;
    } catch (e) { /* logo indisponible : on continue sans */ }
  }
  doc.setFont("helvetica", "bold");
  doc.setFontSize(15);
  doc.setTextColor(...NAVY);
  doc.text("SOMIP", textX, bandH + 26);
  doc.setFont("helvetica", "italic");
  doc.setFontSize(7.5);
  doc.setTextColor(91, 107, 122);
  doc.text("La technologie des fluides", textX, bandH + 36);

  doc.setFont("helvetica", "bold");
  doc.setFontSize(15);
  doc.setTextColor(...DARK_GREY_TEXT);
  doc.text(`EXPOSITION AU ${formatDateShort(dateStr)} — ZONE SUD-EST`, pageWidth / 2, bandH + 30, { align: "center" });

  const decadeW = 190, decadeH = 34;
  const decadeX = pageWidth - marginX - decadeW;
  const decadeY = bandH + (headerH - decadeH) / 2;
  doc.setFillColor(...GREY_BLOCK);
  doc.rect(decadeX, decadeY, decadeW, decadeH, "F");
  doc.setFont("helvetica", "bold");
  doc.setFontSize(11);
  doc.setTextColor(...RED);
  doc.text(`DÉCADE N°${decadeNum} — ${monthLabel}`, decadeX + decadeW / 2, decadeY + decadeH / 2 + 4, { align: "center" });

  doc.setDrawColor(...RED);
  doc.setLineWidth(1.3);
  doc.line(marginX, headerBottom + 4, pageWidth - marginX, headerBottom + 4);

  // ---- Grille ----
  const fullWidth = pageWidth - marginX * 2;
  const colWLeft = [150, 95, 100, 100]; // SITES, Stock consignation, Demande appro, Ventes
  const leftW = colWLeft.reduce((a, w) => a + w, 0);
  const rightW = fullWidth - leftW;
  const nLub = 4;
  const lubW = rightW / nLub;
  const subW = lubW / 2;

  const colX = [marginX];
  colWLeft.forEach((w) => colX.push(colX[colX.length - 1] + w));
  const lubColX = [colX[colX.length - 1]];
  for (let i = 0; i < nLub; i++) lubColX.push(lubColX[lubColX.length - 1] + lubW);

  const PRODUCT_LABELS = { rubia_tir7400: "TIR-7400", ac50: "AC50", ac30: "AC30", sw10: "SW10" };
  const PRODUCT_COLORS = { rubia_tir7400: NAVY, ac50: GREEN, ac30: PURPLE, sw10: PURPLE };

  const rowHBanner = 20, rowHProd = 20, rowHHead = 26, rowHData = 22;

  const drawCell = (x, w, rowY, rowH, opts = {}) => {
    if (opts.fill) { doc.setFillColor(...opts.fill); doc.rect(x, rowY, w, rowH, "F"); }
    doc.setDrawColor(...BORDER);
    doc.setLineWidth(opts.borderW || 0.6);
    doc.rect(x, rowY, w, rowH, "S");
    if (opts.text !== undefined && opts.text !== null) {
      doc.setFont("helvetica", opts.bold ? "bold" : "normal");
      doc.setFontSize(opts.fontSize || 8.5);
      doc.setTextColor(...(opts.color || DARK_GREY_TEXT));
      const align = opts.align || "center";
      const tx = align === "left" ? x + 6 : align === "right" ? x + w - 6 : x + w / 2;
      doc.text(String(opts.text), tx, rowY + rowH / 2 + (opts.fontSize || 8.5) * 0.32, { align });
    }
  };

  let y = headerBottom + 20;

  // Ligne 1 : vide grise à gauche / bandeau marine "OKOUMA / PREHOMO · Lubrifiants vrac" à droite
  drawCell(colX[0], leftW, y, rowHBanner, { fill: GREY_LIGHT });
  drawCell(lubColX[0], rightW, y, rowHBanner, { fill: NAVY, text: "OKOUMA / PREHOMO · Lubrifiants vrac (Litres)", bold: true, color: WHITE, fontSize: 9.5 });
  y += rowHBanner;

  // Ligne 2 : vide grise à gauche / 4 produits à droite
  drawCell(colX[0], leftW, y, rowHProd, { fill: GREY_LIGHT });
  productOrder.forEach((p, i) => {
    drawCell(lubColX[i], lubW, y, rowHProd, { fill: PRODUCT_COLORS[p], text: PRODUCT_LABELS[p], bold: true, color: WHITE, fontSize: 9 });
  });
  y += rowHProd;

  // Ligne 3 : en-têtes gasoil (marine) + STOCK/VENTES ×4 (marine)
  const HEAD_LABELS = ["SITES", "Stock en consignation (L)", "Demande d'appro (L)", "Ventes Décade (L)"];
  HEAD_LABELS.forEach((lbl, i) => {
    drawCell(colX[i], colWLeft[i], y, rowHHead, { fill: NAVY, text: lbl, bold: true, color: WHITE, fontSize: 7.8 });
  });
  for (let i = 0; i < nLub; i++) {
    drawCell(lubColX[i], subW, y, rowHHead, { fill: NAVY, text: "STOCK", bold: true, color: WHITE, fontSize: 7.5 });
    drawCell(lubColX[i] + subW, subW, y, rowHHead, { fill: NAVY, text: "VENTES", bold: true, color: WHITE, fontSize: 7.5 });
  }
  y += rowHHead;

  // Lignes de données : 8 sites gasoil, avec lubrifiants alignés sur OKOUMA/PREHOMO uniquement.
  gasoilRows.forEach((r) => {
    drawCell(colX[0], colWLeft[0], y, rowHData, { fill: TERRACOTTA, text: r.label, bold: true, color: WHITE, fontSize: 8.5 });
    drawCell(colX[1], colWLeft[1], y, rowHData, { fill: GREY_LIGHT, text: fmt(r.stockConsignation), bold: true, color: [0, 0, 0], fontSize: 8.5 });
    drawCell(colX[2], colWLeft[2], y, rowHData, { fill: GREY_LIGHT, text: String(Math.round(r.demandeAppro)), bold: true, color: [0, 0, 0], fontSize: 8.5 });
    drawCell(colX[3], colWLeft[3], y, rowHData, { fill: GREY_LIGHT, text: fmt(r.ventesCumulees), bold: true, color: [0, 0, 0], fontSize: 8.5 });

    const isSpecial = r.label === "OKOUMA" || r.label === "PREHOMO";
    const bw = isSpecial ? 1.6 : 0.6;
    const siteIdForLub = r.label === "OKOUMA" ? "okouma" : r.label === "PREHOMO" ? "prehomo" : null;
    productOrder.forEach((p, i) => {
      const x1 = lubColX[i];
      const rec = siteIdForLub ? lubFor(siteIdForLub, p) : null;
      if (rec) {
        drawCell(x1, subW, y, rowHData, { fill: GREY_LIGHT, text: fmt(rec.stockConsignation), bold: true, color: [0, 0, 0], fontSize: 8, borderW: bw });
        drawCell(x1 + subW, subW, y, rowHData, { fill: GREY_LIGHT, text: fmt(rec.ventes), bold: true, color: [0, 0, 0], fontSize: 8, borderW: bw });
      } else {
        drawCell(x1, subW, y, rowHData, { fill: GREY_LIGHT, borderW: bw });
        drawCell(x1 + subW, subW, y, rowHData, { fill: GREY_LIGHT, borderW: bw });
      }
    });
    y += rowHData;
  });

  // Ligne TOTAL — bandeau bleu ; partie lubrifiants = bande bleue vide, sans total.
  drawCell(colX[0], colWLeft[0], y, rowHData, { fill: BLUE_TOTAL, text: "TOTAL", bold: true, color: WHITE, fontSize: 8.5 });
  drawCell(colX[1], colWLeft[1], y, rowHData, { fill: BLUE_TOTAL, text: fmt(totalStock), bold: true, color: WHITE, fontSize: 8.5 });
  drawCell(colX[2], colWLeft[2], y, rowHData, { fill: BLUE_TOTAL, text: String(Math.round(totalDemande)), bold: true, color: WHITE, fontSize: 8.5 });
  drawCell(colX[3], colWLeft[3], y, rowHData, { fill: BLUE_TOTAL, text: fmt(totalVentes), bold: true, color: WHITE, fontSize: 8.5 });
  drawCell(lubColX[0], rightW, y, rowHData, { fill: BLUE_TOTAL });
  y += rowHData;

  // ---- Pied de tableau : deux bandes pleine largeur, sans bordure ----
  const footH = 18;
  doc.setFillColor(...ORANGE_LIGHT);
  doc.rect(colX[0], y, leftW, footH, "F");
  doc.setFont("helvetica", "bold");
  doc.setFontSize(8.5);
  doc.setTextColor(...WHITE);
  doc.text("Gasoil · Toutes valeurs en Litres", colX[0] + leftW / 2, y + footH / 2 + 3, { align: "center" });

  doc.setFillColor(...BLUE_TOTAL);
  doc.rect(lubColX[0], y, rightW, footH, "F");
  doc.text("Lubrifiants vrac (Litres) — OKOUMA & PREHOMO", lubColX[0] + rightW / 2, y + footH / 2 + 3, { align: "center" });

  doc.save(filename);
}

// Export Excel "Exposition", même disposition que le PDF (lignes/colonnes, cellules fusionnées,
// pieds de tableau). Limite technique à connaître : la bibliothèque "xlsx" utilisée ici (édition
// gratuite) écrit les fusions, les formules et le format des nombres, mais ne conserve pas les
// couleurs de fond à l'écriture — seul le PDF porte la mise en couleur complète du modèle.
function exportExpositionExcel({ dateStr, decadeNum, monthLabel, gasoilRows, totalStock, totalDemande, totalVentes, productOrder, lubFor, filename }) {
  const PRODUCT_LABELS = { rubia_tir7400: "TIR-7400", ac50: "AC50", ac30: "AC30", sw10: "SW10" };
  const NUMFMT = "# ##0";
  const nCols = 4 + productOrder.length * 2; // A..D + 2 colonnes par produit

  const aoa = [];
  aoa.push([`EXPOSITION AU ${formatDateShort(dateStr)} — ZONE SUD-EST`]);
  aoa.push([`DÉCADE N°${decadeNum} — ${monthLabel}`]);
  aoa.push(["", "", "", "", "OKOUMA / PREHOMO · Lubrifiants vrac (Litres)"]);
  const prodRow = ["", "", "", ""];
  productOrder.forEach((p) => { prodRow.push(PRODUCT_LABELS[p]); prodRow.push(""); });
  aoa.push(prodRow);
  const headRow = ["SITES", "Stock en consignation (L)", "Demande d'appro (L)", "Ventes Décade (L)"];
  productOrder.forEach(() => headRow.push("STOCK", "VENTES"));
  aoa.push(headRow);

  const firstDataRow = aoa.length; // index 0-based dans aoa, = la ligne Excel (1-based) suivante
  gasoilRows.forEach((r) => {
    const row = [r.label, Math.round(r.stockConsignation), Math.round(r.demandeAppro), Math.round(r.ventesCumulees)];
    const siteIdForLub = r.label === "OKOUMA" ? "okouma" : r.label === "PREHOMO" ? "prehomo" : null;
    productOrder.forEach((p) => {
      const rec = siteIdForLub ? lubFor(siteIdForLub, p) : null;
      row.push(rec ? Math.round(rec.stockConsignation) : "", rec ? Math.round(rec.ventes) : "");
    });
    aoa.push(row);
  });
  const lastDataRow = aoa.length; // ligne Excel (1-based) de la dernière ligne de données

  aoa.push(["TOTAL", null, null, null]); // formules =SOMME() posées juste après
  const totalRowIdx = aoa.length; // ligne Excel 1-based de TOTAL (= son index 0-based + 1)
  const footRow0 = aoa.length; // index 0-based de la ligne de pied, avant de la pousser
  aoa.push(["Gasoil · Toutes valeurs en Litres", "", "", "", "Lubrifiants vrac (Litres) — OKOUMA & PREHOMO"]);

  const ws = XLSX.utils.aoa_to_sheet(aoa);

  // Fusions : titre, décade, bandeau lubrifiants, noms de produits, pieds de tableau.
  const lastCol = nCols - 1;
  ws["!merges"] = [
    { s: { r: 0, c: 0 }, e: { r: 0, c: lastCol } },
    { s: { r: 1, c: 0 }, e: { r: 1, c: lastCol } },
    { s: { r: 2, c: 0 }, e: { r: 2, c: 3 } },
    { s: { r: 2, c: 4 }, e: { r: 2, c: lastCol } },
    { s: { r: 3, c: 0 }, e: { r: 3, c: 3 } },
    ...productOrder.map((_, i) => ({ s: { r: 3, c: 4 + i * 2 }, e: { r: 3, c: 5 + i * 2 } })),
    { s: { r: footRow0, c: 0 }, e: { r: footRow0, c: 3 } }, // pied gasoil
    { s: { r: footRow0, c: 4 }, e: { r: footRow0, c: lastCol } }, // pied lubrifiants
  ];

  // Formules =SOMME() sur la ligne TOTAL, pour Stock / Demande / Ventes (colonnes B, C, D).
  const colLetter = (c) => XLSX.utils.encode_col(c);
  ["B", "C", "D"].forEach((col, i) => {
    const cellRef = `${col}${totalRowIdx}`;
    ws[cellRef] = { t: "n", f: `SUM(${col}${firstDataRow}:${col}${lastDataRow})`, z: NUMFMT };
  });
  ws[`A${totalRowIdx}`] = { t: "s", v: "TOTAL" };

  // Format numérique (nombres, pas du texte) sur toutes les cellules de données.
  for (let r = firstDataRow; r < lastDataRow; r++) {
    for (let c = 1; c < nCols; c++) {
      const ref = XLSX.utils.encode_cell({ r, c });
      if (ws[ref] && typeof ws[ref].v === "number") { ws[ref].t = "n"; ws[ref].z = NUMFMT; }
    }
  }

  ws["!cols"] = [{ wch: 20 }, { wch: 14 }, { wch: 14 }, { wch: 14 }, ...productOrder.flatMap(() => [{ wch: 10 }, { wch: 10 }])];

  // Mise en page impression : A4 paysage, ajusté sur 1 page.
  ws["!pageSetup"] = { orientation: "landscape", paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 1 };
  ws["!margins"] = { left: 0.3, right: 0.3, top: 0.4, bottom: 0.4, header: 0.2, footer: 0.2 };

  const wb = XLSX.utils.book_new();
  wb.Workbook = { Views: [{ RTL: false }] };
  XLSX.utils.book_append_sheet(wb, ws, "Exposition");
  XLSX.writeFile(wb, filename);
}

// Liste, sur une plage de dates, tous les Stock fin (jauge) enregistrés via Inventaire rapide,
// tous sites confondus (sites fixes et camions) — un listing simple, pas un tableau croisé, pour
// rester lisible même avec beaucoup de sites. Une ligne par jauge réellement saisie ; les
// combinaisons site/date sans jauge n'apparaissent pas.
async function exportInventairesRapidePdf({ rows, startDate, endDate, filename }) {
  const doc = new jsPDF({ orientation: "portrait", unit: "pt", format: "a4" });
  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const marginX = 40;
  const [pR, pG, pB] = hexToRgb(C_BRAND.blue);

  doc.setFillColor(pR, pG, pB);
  doc.rect(0, 0, pageWidth, 7, "F");
  let textX = marginX;
  if (CURRENT_LOGO_URL) {
    try {
      const dataUrl = await loadImageDataUrl(CURRENT_LOGO_URL);
      const fmtImg = dataUrl.includes("image/png") ? "PNG" : "JPEG";
      doc.addImage(dataUrl, fmtImg, marginX, 20, 32, 32);
      textX = marginX + 42;
    } catch (e) { /* logo indisponible : on continue sans */ }
  }
  doc.setFont("helvetica", "bold");
  doc.setFontSize(16);
  doc.setTextColor(pR, pG, pB);
  doc.text("SOMIP", textX, 34);
  doc.setFont("helvetica", "normal");
  doc.setFontSize(9.5);
  doc.setTextColor(110, 120, 130);
  doc.text("Sites externalisés — Zone Sud-Est · Gabon", textX, 48);
  doc.setDrawColor(226, 230, 234);
  doc.setLineWidth(0.75);
  doc.line(marginX, 66, pageWidth - marginX, 66);

  doc.setFont("helvetica", "bold");
  doc.setFontSize(15);
  doc.setTextColor(20, 30, 40);
  doc.text(`Inventaires du ${formatDateShort(startDate)} au ${formatDateShort(endDate)}`, pageWidth / 2, 92, { align: "center" });
  doc.setFont("helvetica", "normal");
  doc.setFontSize(10.5);
  doc.setTextColor(110, 120, 130);
  doc.text("Tous les sites — Stock fin (jauge)", pageWidth / 2, 108, { align: "center" });

  autoTable(doc, {
    startY: 128,
    head: [["Date", "Site", "Stock fin (L)"]],
    body: rows.map((r) => [formatDateShort(r.date), r.siteName, `${fmt(r.stockPhysique)} L`]),
    theme: "grid",
    headStyles: { fillColor: [pR, pG, pB], textColor: 255, fontStyle: "bold", fontSize: 9.5, cellPadding: 7 },
    bodyStyles: { fontSize: 10, cellPadding: 6, textColor: [40, 48, 56] },
    alternateRowStyles: { fillColor: [249, 250, 251] },
    styles: { font: "helvetica", lineColor: [226, 230, 234], lineWidth: 0.5 },
    columnStyles: { 2: { halign: "right", fontStyle: "bold" } },
    margin: { left: marginX, right: marginX },
    didDrawPage: () => {
      doc.setFont("helvetica", "normal");
      doc.setFontSize(8);
      doc.setTextColor(150, 158, 165);
      doc.text(`Page ${doc.internal.getNumberOfPages()}`, pageWidth - marginX, pageHeight - 20, { align: "right" });
    },
  });
  if (rows.length === 0) {
    doc.setFont("helvetica", "italic");
    doc.setFontSize(11);
    doc.setTextColor(110, 120, 130);
    doc.text("Aucune jauge enregistrée sur cette période.", pageWidth / 2, 150, { align: "center" });
  }

  doc.save(filename);
}

// Un seul composant du bandeau : plage de dates + bouton Imprimer, pour tous les sites — placé
// en haut de l'onglet Inventaire rapide, indépendant du site/date choisis dans le formulaire de
// saisie juste en dessous.
function InventaireRapidePrintPanel({ sites, inventaires }) {
  const todayM = currentMonth();
  const [startDate, setStartDate] = useState(`${todayM}-01`);
  const [endDate, setEndDate] = useState(todayStr());

  const doPrint = () => {
    const rows = inventaires
      .filter((i) => (i.product || "gasoil") === "gasoil" && i.date >= startDate && i.date <= endDate)
      .map((i) => ({ ...i, siteName: sites.find((s) => s.id === i.siteId)?.name || i.siteId }))
      .sort((a, b) => (a.date !== b.date ? (a.date < b.date ? -1 : 1) : a.siteName.localeCompare(b.siteName)));
    exportInventairesRapidePdf({ rows, startDate, endDate, filename: `SOMIP_Inventaires_${startDate}_au_${endDate}.pdf` });
  };

  return (
    <div className="somip-panel somip-no-print" style={{ padding: 16, marginBottom: 18, display: "flex", gap: 10, alignItems: "flex-end", flexWrap: "wrap" }}>
      <div style={{ flex: "0 0 auto" }}>
        <Field label="Du"><input type="date" className="somip-input" value={startDate} onChange={(e) => setStartDate(e.target.value)} /></Field>
      </div>
      <div style={{ flex: "0 0 auto" }}>
        <Field label="Au"><input type="date" className="somip-input" value={endDate} onChange={(e) => setEndDate(e.target.value)} /></Field>
      </div>
      <button className="somip-btn somip-btn-primary" onClick={doPrint} disabled={!startDate || !endDate || startDate > endDate}>
        <Printer size={14} /> Imprimer (tous les sites)
      </button>
      <span style={{ fontSize: 11.5, color: C.sub }}>Exemple : Inventaires du {formatDateShort(startDate)} au {formatDateShort(endDate)}, tous sites confondus.</span>
    </div>
  );
}

async function exportInventaireOfficielToPdf(inv, site, productStocks, extra) {
  const doc = new jsPDF({ orientation: "portrait", unit: "pt", format: "a4" });
  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const [pR, pG, pB] = hexToRgb(C_BRAND.blue), [aR, aG, aB] = hexToRgb(C_BRAND.orange);
  const marginX = 40;
  const fullWidth = pageWidth - marginX * 2;

  // Bandeau bicolore SOMIP.
  doc.setFillColor(pR, pG, pB);
  doc.rect(0, 0, pageWidth * 0.6, 7, "F");
  doc.setFillColor(aR, aG, aB);
  doc.rect(pageWidth * 0.6, 0, pageWidth * 0.4, 7, "F");

  let textX = marginX;
  if (CURRENT_LOGO_URL) {
    try {
      const dataUrl = await loadImageDataUrl(CURRENT_LOGO_URL);
      const fmtImg = dataUrl.includes("image/png") ? "PNG" : "JPEG";
      doc.addImage(dataUrl, fmtImg, marginX, 20, 32, 32);
      textX = marginX + 42;
    } catch (e) { /* logo indisponible : on continue sans */ }
  }
  doc.setFont("helvetica", "bold");
  doc.setFontSize(16);
  doc.setTextColor(pR, pG, pB);
  doc.text("SOMIP", textX, 34);
  doc.setFont("helvetica", "normal");
  doc.setFontSize(9.5);
  doc.setTextColor(110, 120, 130);
  doc.text("Sites externalisés — Zone Sud-Est · Gabon", textX, 48);

  // Logo TotalEnergies, en haut à droite (document conjoint SOMIP / TotalEnergies).
  if (CURRENT_LOGO_TOTAL_URL) {
    try {
      const dataUrlT = await loadImageDataUrl(CURRENT_LOGO_TOTAL_URL);
      const fmtT = dataUrlT.includes("image/png") ? "PNG" : "JPEG";
      doc.addImage(dataUrlT, fmtT, pageWidth - marginX - 60, 18, 60, 34);
    } catch (e) { /* logo indisponible : on continue sans */ }
  }

  doc.setDrawColor(226, 230, 234);
  doc.setLineWidth(0.75);
  doc.line(marginX, 66, pageWidth - marginX, 66);

  // Titre dynamique : "Inventaire Inopiné" ou "Inventaire fin <mois>" (mensuel).
  const titre = inv.type === "mensuel"
    ? `Inventaire fin ${monthLabelForClosing(inv.date)}`
    : "Inventaire Inopiné";
  doc.setFont("helvetica", "bold");
  doc.setFontSize(17);
  doc.setTextColor(20, 30, 40);
  doc.text(titre, pageWidth / 2, 92, { align: "center" });
  doc.setFont("helvetica", "bold");
  doc.setFontSize(11.5);
  doc.setTextColor(aR, aG, aB);
  doc.text(`${site?.name || inv.siteId} — ${inv.produit === "gasoil" || !inv.produit ? "Gasoil" : lubLabel(inv.siteId, inv.produit, productStocks)} — ${formatDateLong(inv.date)}`, pageWidth / 2, 110, { align: "center" });

  let y = 138;
  const infoRow = (label1, value1, label2, value2) => {
    const colW = fullWidth / 2;
    doc.setFont("helvetica", "normal");
    doc.setFontSize(9);
    doc.setTextColor(110, 120, 130);
    doc.text(label1.toUpperCase(), marginX, y);
    doc.text(label2.toUpperCase(), marginX + colW, y);
    doc.setFont("helvetica", "bold");
    doc.setFontSize(11.5);
    doc.setTextColor(20, 30, 40);
    doc.text(value1 || "—", marginX, y + 15);
    doc.text(value2 || "—", marginX + colW, y + 15);
    y += 34;
  };
  if (extra && extra.inventoristes && extra.inventoristes.length) {
    // Un nom par ligne, l'un sous l'autre (jamais côte à côte, sans « et »).
    doc.setFont("helvetica", "normal");
    doc.setFontSize(9);
    doc.setTextColor(110, 120, 130);
    doc.text(extra.inventoristes.length > 1 ? "INVENTORISTES" : "INVENTORISTE", marginX, y);
    doc.setFont("helvetica", "bold");
    doc.setFontSize(11.5);
    doc.setTextColor(20, 30, 40);
    extra.inventoristes.forEach((nom, k) => doc.text(nom, marginX, y + 15 + k * 15));
    y += 34 + (extra.inventoristes.length - 1) * 15;
  } else if (extra && extra.sansOperateur) infoRow("Inventoriste", inv.inventoriste, "", "");
  else infoRow("Inventoriste", inv.inventoriste, "Opérateur", inv.operateur);
  doc.setDrawColor(226, 230, 234);
  doc.line(marginX, y - 14, pageWidth - marginX, y - 14);
  y += 6;

  const drawBanner = (text) => {
    doc.setFillColor(pR, pG, pB);
    doc.roundedRect(marginX, y, fullWidth, 22, 3, 3, "F");
    doc.setFont("helvetica", "bold");
    doc.setFontSize(10.5);
    doc.setTextColor(255, 255, 255);
    doc.text(text, marginX + 10, y + 15);
    y += 22 + 8;
  };

  // Tableau 1 — Cuves : hauteur, densité, température, présence d'eau, volumes ambiant et 15°C.
  if ((inv.cuves || []).length > 0) {
  drawBanner("CUVES — RELEVÉ DÉTAILLÉ");
  autoTable(doc, {
    startY: y,
    head: [["Cuve", "Hauteur", "Densité", "Temp. (°C)", "Eau", "Vol. ambiant (L)", "Vol. 15°C (L)"]],
    body: (inv.cuves || []).map((c) => [
      c.cuve,
      c.hauteur !== null && c.hauteur !== undefined ? fmt(c.hauteur) : "—",
      c.densite !== null && c.densite !== undefined ? String(c.densite) : "—",
      c.temperatureC !== null && c.temperatureC !== undefined ? String(c.temperatureC) : "—",
      c.eau ? "Oui" : "Non",
      `${fmt(c.stockAmbiant)} L`,
      c.volume15 !== null && c.volume15 !== undefined ? `${fmt(c.volume15)} L` : "—",
    ]),
    theme: "grid",
    headStyles: { fillColor: [pR, pG, pB], textColor: 255, fontStyle: "bold", fontSize: 8.5, cellPadding: 6 },
    bodyStyles: { fontSize: 9, cellPadding: 6, textColor: [40, 48, 56] },
    alternateRowStyles: { fillColor: [249, 250, 251] },
    styles: { font: "helvetica", lineColor: [226, 230, 234], lineWidth: 0.5, halign: "right" },
    columnStyles: { 0: { halign: "left", fontStyle: "bold" }, 4: { halign: "center" } },
    margin: { left: marginX, right: marginX },
    didParseCell: (data) => {
      if (data.column.index === 4 && data.section === "body" && data.cell.raw === "Oui") {
        data.cell.styles.textColor = [aR, aG, aB];
        data.cell.styles.fontStyle = "bold";
      }
    },
  });
  y = doc.lastAutoTable.finalY + 20;
  }

  // Tableau 2 — Index, indépendant des cuves (les compteurs de vente habituels du site).
  if (inv.indexCompteurs && inv.indexCompteurs.length > 0) {
    drawBanner("INDEX — RELEVÉ COMPTEUR");
    autoTable(doc, {
      startY: y,
      head: [["Compteur", "Index fin"]],
      body: inv.indexCompteurs.map((d) => [d.compteur, d.indexFin !== null && d.indexFin !== undefined ? fmt(d.indexFin) : "—"]),
      theme: "grid",
      headStyles: { fillColor: [pR, pG, pB], textColor: 255, fontStyle: "bold", fontSize: 10, cellPadding: 7 },
      bodyStyles: { fontSize: 10, cellPadding: 7, textColor: [40, 48, 56] },
      alternateRowStyles: { fillColor: [249, 250, 251] },
      styles: { font: "helvetica", lineColor: [226, 230, 234], lineWidth: 0.5, halign: "right" },
      columnStyles: { 0: { halign: "left", fontStyle: "bold" } },
      margin: { left: marginX, right: marginX },
      tableWidth: fullWidth / 2,
    });
    y = doc.lastAutoTable.finalY + 20;
  }

  // Tableau 3 — Index des compteurs de dépotage (livraison), séparé lui aussi.
  if (inv.depotage && inv.depotage.length > 0) {
    drawBanner("INDEX — COMPTEURS DE DÉPOTAGE");
    autoTable(doc, {
      startY: y,
      head: [["Compteur de dépotage", "Index fin"]],
      body: inv.depotage.map((d) => [d.compteur, d.indexFin !== null && d.indexFin !== undefined ? fmt(d.indexFin) : "—"]),
      theme: "grid",
      headStyles: { fillColor: [pR, pG, pB], textColor: 255, fontStyle: "bold", fontSize: 10, cellPadding: 7 },
      bodyStyles: { fontSize: 10, cellPadding: 7, textColor: [40, 48, 56] },
      alternateRowStyles: { fillColor: [249, 250, 251] },
      styles: { font: "helvetica", lineColor: [226, 230, 234], lineWidth: 0.5, halign: "right" },
      columnStyles: { 0: { halign: "left", fontStyle: "bold" } },
      margin: { left: marginX, right: marginX },
      tableWidth: fullWidth / 2,
    });
    y = doc.lastAutoTable.finalY + 20;
  }

  // Sections supplémentaires (situation issue de l'application : journée, cumul du mois, laitiers rattachés...).
  if (extra && extra.sections) {
    for (const sec of extra.sections) {
      if (y > pageHeight - 190) { doc.addPage(); y = 50; }
      drawBanner(sec.heading);
      autoTable(doc, {
        startY: y,
        head: [sec.columns],
        body: sec.rows,
        foot: sec.totalsRow ? [sec.totalsRow] : undefined,
        theme: "grid",
        headStyles: { fillColor: [pR, pG, pB], textColor: 255, fontStyle: "bold", fontSize: 10, cellPadding: 7 },
        footStyles: { fillColor: [246, 248, 249], textColor: [20, 30, 40], fontStyle: "bold", fontSize: 10, cellPadding: 7, lineWidth: { top: 1.2 }, lineColor: [aR, aG, aB] },
        bodyStyles: { fontSize: 10, cellPadding: 6, textColor: [40, 48, 56] },
        alternateRowStyles: { fillColor: [249, 250, 251] },
        styles: { font: "helvetica", lineColor: [226, 230, 234], lineWidth: 0.5, halign: "right" },
        columnStyles: { 0: { halign: "left", fontStyle: "bold" } },
        margin: { left: marginX, right: marginX },
      });
      y = doc.lastAutoTable.finalY + 20;
    }
  }
  if (y > pageHeight - 90) { doc.addPage(); y = 50; }

  // Totaux : stock ambiant et à 15°C, côte à côte.
  const halfW = (fullWidth - 16) / 2;
  const boxH = 46;
  doc.setFillColor(246, 248, 249);
  const ambOnly = !!(extra && extra.ambiantSeul);
  doc.roundedRect(marginX, y, ambOnly ? fullWidth : halfW, boxH, 4, 4, "F");
  if (!ambOnly) doc.roundedRect(marginX + halfW + 16, y, halfW, boxH, 4, 4, "F");
  doc.setFont("helvetica", "normal");
  doc.setFontSize(9);
  doc.setTextColor(110, 120, 130);
  doc.text(extra && extra.totalAmbiant !== undefined ? "STOCK TOTAL — SITE + LAITIERS (AMBIANT)" : "STOCK TOTAL — BASE AMBIANTE", marginX + 12, y + 17);
  if (!ambOnly) doc.text(extra && extra.totalAmbiant !== undefined ? "STOCK SITE SEUL — BASE 15°C" : "STOCK TOTAL — BASE 15°C", marginX + halfW + 28, y + 17);
  doc.setFont("helvetica", "bold");
  doc.setFontSize(15);
  doc.setTextColor(pR, pG, pB);
  doc.text(`${fmt(extra && extra.totalAmbiant !== undefined ? extra.totalAmbiant : inv.stockAmbiant)} L`, marginX + 12, y + 36);
  if (!ambOnly) {
    doc.setTextColor(inv.stock15 !== undefined ? aR : 170, inv.stock15 !== undefined ? aG : 175, inv.stock15 !== undefined ? aB : 180);
    doc.text(inv.stock15 !== undefined ? `${fmt(inv.stock15)} L` : "Non calculé", marginX + halfW + 28, y + 36);
  }
  y += boxH + 24;

  if (inv.commentaire) {
    doc.setFont("helvetica", "italic");
    doc.setFontSize(9.5);
    doc.setTextColor(90, 100, 110);
    const lines = doc.splitTextToSize(`Commentaire : ${inv.commentaire}`, fullWidth);
    doc.text(lines, marginX, y);
    y += lines.length * 12 + 16;
  }

  // Cases de signature, en bas de page (fixe, pas juste après le contenu, pour un rendu
  // toujours propre même si le tableau des cuves est court ou long). Si une signature
  // numérique a déjà été apposée, son image remplace la case vide.
  let sigY = Math.max(y + 20, pageHeight - 150);
  if (sigY + 100 > pageHeight - 10) { doc.addPage(); sigY = 60; }
  const sigW = (fullWidth - 16) / 2;
  const sigSlots = inventaireSignatureSlots(inv);
  for (let i = 0; i < sigSlots.length; i++) {
    const slot = sigSlots[i];
    const x = marginX + i * (sigW + 16);
    doc.setDrawColor(180, 188, 195);
    doc.setLineWidth(0.75);
    doc.rect(x, sigY, sigW, 90);
    doc.setFont("helvetica", "bold");
    doc.setFontSize(9.5);
    doc.setTextColor(20, 30, 40);
    doc.text(slot.label.toUpperCase(), x + sigW / 2, sigY + 14, { align: "center" });
    if (slot.url) {
      try {
        const sigDataUrl = await loadImageDataUrl(slot.url);
        const sigFmt = sigDataUrl.includes("image/png") ? "PNG" : "JPEG";
        doc.addImage(sigDataUrl, sigFmt, x + 10, sigY + 20, sigW - 20, 45, undefined, "FAST");
      } catch (e) { /* signature indisponible : on continue sans */ }
      doc.setFont("helvetica", "normal");
      doc.setFontSize(7);
      doc.setTextColor(110, 120, 130);
      if (slot.by) doc.text(String(slot.by), x + sigW / 2, sigY + 82, { align: "center" });
    } else {
      doc.setFont("helvetica", "normal");
      doc.setFontSize(8);
      doc.setTextColor(150, 158, 165);
      doc.text("Signature", x + sigW / 2, sigY + 82, { align: "center" });
    }
  }

  doc.save(`SOMIP_${titre.replace(/\s+/g, "_")}_${site?.code || inv.siteId}_${inv.date}.pdf`);
}

// Un seul PDF pour les lubrifiants d'un même site, à une même date et un même type
// (mensuel/inopiné) — plutôt que des documents séparés. "records" doit contenir un inventaire
// officiel par lubrifiant (même site, même date, même type), déjà filtré par l'appelant.
//
// Mise en page (modèle "Inventaire Lubrifiants fin septembre — Prehomo") : un bloc "DÉTAIL —
// <huile>" par lubrifiant (contenant, hauteur, litres ambiants, kg, puis l'index du compteur),
// sans tableau récapitulatif, et deux cases de signature seulement (SOMIP et TotalEnergies
// Marketing), le tout sur UNE seule page. Si une cuve contient plusieurs produits, la ligne de
// la cuve donne le total puis une ligne "dont …" par produit : les autres produits de la cuve
// se lisent dans cuves[i].autresContenus = [{ nom, stockAmbiant, densite? }].
const LUB_PDF_BLUE = [28, 23, 217]; // bleu du modèle de fiche lubrifiants
const LUB_PDF_ORDER = ["sw10", "ac50", "ac30", "rubia_tir7400"]; // ordre d'affichage du modèle
// Trois niveaux de compacité : on prend le premier qui fait tenir tout le contenu sur la page.
const LUB_PDF_LEVELS = [
  { bannerH: 22, g1: 8, rowH: 23, dontH: 18, noteH: 14, g2: 12, fs: 9, fsHead: 8.5, fsDont: 8.5, fsNote: 8.5 },
  { bannerH: 19, g1: 6, rowH: 19, dontH: 15, noteH: 13, g2: 8, fs: 8.5, fsHead: 8, fsDont: 8, fsNote: 8 },
  { bannerH: 16, g1: 4, rowH: 16, dontH: 13, noteH: 12, g2: 5, fs: 8, fsHead: 7.5, fsDont: 7.5, fsNote: 7.5 },
];
function buildLubPdfBlocks(records, productStocks) {
  const rank = (id) => { const i = LUB_PDF_ORDER.indexOf(id); return i < 0 ? 99 : i; };
  const blocks = [...records].map((r) => {
    const dens = LUBRICANTS.find((l) => l.id === r.produit)?.densite;
    const ownLabel = lubLabel(r.siteId, r.produit, productStocks);
    const cuves = r.cuves && r.cuves.length ? r.cuves : [{ cuve: "—", hauteur: null, stockAmbiant: r.stockAmbiant }];
    const rows = [];
    for (const c of cuves) {
      const others = (c.autresContenus || []).map((a) => ({ nom: a.nom || "—", litres: Number(a.stockAmbiant) || 0, d: Number(a.densite) > 0 ? Number(a.densite) : dens }));
      const parts = [{ nom: ownLabel, litres: Number(c.stockAmbiant) || 0, d: dens }, ...others];
      const kgOf = (p) => (p.d ? p.litres * p.d : null);
      const totalL = parts.reduce((sum, p) => sum + p.litres, 0);
      const totalKg = parts.every((p) => kgOf(p) !== null) ? parts.reduce((sum, p) => sum + kgOf(p), 0) : null;
      rows.push({ kind: "main", cells: [c.cuve || "—", c.hauteur !== null && c.hauteur !== undefined ? fmt(c.hauteur) : "—", `${fmt(totalL)} L`, totalKg !== null ? `${fmt(totalKg)} kg` : "—"] });
      if (others.length > 0) parts.forEach((p) => rows.push({ kind: "dont", cells: [`dont ${p.nom}`, "—", `${fmt(p.litres)} L`, kgOf(p) !== null ? `${fmt(kgOf(p))} kg` : "—"] }));
    }
    const idx = (r.indexCompteurs || []).filter((i) => i.indexFin !== null && i.indexFin !== undefined).map((i) => `${i.compteur} : ${fmt(i.indexFin)}`);
    return { produit: r.produit, title: `DÉTAIL — ${String(ownLabel).toUpperCase()}`, rows, indexLine: idx.length ? `Index — ${idx.join("   ·   ")}` : null };
  });
  // Toutes les huiles du site figurent sur la fiche : une huile attendue mais sans enregistrement
  // (ancien inventaire incomplet) est imprimée "Non renseigné" plutôt que de disparaître en silence.
  const siteId = records[0]?.siteId;
  const present = new Set(records.map((r) => r.produit));
  siteLubricants(siteId, productStocks).filter((l) => !present.has(l.id)).forEach((l) => {
    blocks.push({ produit: l.id, title: `DÉTAIL — ${String(lubLabel(siteId, l.id, productStocks)).toUpperCase()}`, rows: [{ kind: "main", cells: ["Non renseigné", "—", "—", "—"] }], indexLine: null });
  });
  return blocks.sort((a, b) => rank(a.produit) - rank(b.produit));
}
// Hauteur qu'occupe un bloc, pour un niveau de compacité donné.
function lubPdfBlockHeight(blk, lv) {
  const body = blk.rows.reduce((sum, row) => sum + (row.kind === "dont" ? lv.dontH : lv.rowH), 0);
  return lv.bannerH + lv.g1 + lv.rowH + body + (blk.indexLine ? lv.noteH : 0) + lv.g2;
}
async function exportInventaireOfficielLubCombinedPdf(records, site, productStocks) {
  const doc = new jsPDF({ orientation: "portrait", unit: "pt", format: "a4" });
  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const [pR, pG, pB] = LUB_PDF_BLUE, [aR, aG, aB] = hexToRgb(C_BRAND.orange);
  const marginX = 40;
  const fullWidth = pageWidth - marginX * 2;
  const ref = records[0];

  doc.setFillColor(pR, pG, pB);
  doc.rect(0, 0, pageWidth * 0.6, 7, "F");
  doc.setFillColor(aR, aG, aB);
  doc.rect(pageWidth * 0.6, 0, pageWidth * 0.4, 7, "F");

  let textX = marginX;
  if (CURRENT_LOGO_URL) {
    try {
      const dataUrl = await loadImageDataUrl(CURRENT_LOGO_URL);
      const fmtImg = dataUrl.includes("image/png") ? "PNG" : "JPEG";
      doc.addImage(dataUrl, fmtImg, marginX, 20, 32, 32);
      textX = marginX + 42;
    } catch (e) { /* logo indisponible : on continue sans */ }
  }
  doc.setFont("helvetica", "bold");
  doc.setFontSize(16);
  doc.setTextColor(pR, pG, pB);
  doc.text("SOMIP", textX, 34);
  doc.setFont("helvetica", "normal");
  doc.setFontSize(9.5);
  doc.setTextColor(110, 120, 130);
  doc.text("Sites externalisés — Zone Sud-Est · Gabon", textX, 48);

  if (CURRENT_LOGO_TOTAL_URL) {
    try {
      const dataUrlT = await loadImageDataUrl(CURRENT_LOGO_TOTAL_URL);
      const fmtT = dataUrlT.includes("image/png") ? "PNG" : "JPEG";
      doc.addImage(dataUrlT, fmtT, pageWidth - marginX - 60, 18, 60, 34);
    } catch (e) { /* logo indisponible : on continue sans */ }
  }

  doc.setDrawColor(226, 230, 234);
  doc.setLineWidth(0.75);
  doc.line(marginX, 66, pageWidth - marginX, 66);

  const titre = ref.type === "mensuel"
    ? `Inventaire Lubrifiants fin ${monthLabelForClosing(ref.date)}`
    : "Inventaire Lubrifiants Inopiné";
  doc.setFont("helvetica", "bold");
  doc.setFontSize(17);
  doc.setTextColor(20, 30, 40);
  doc.text(titre, pageWidth / 2, 92, { align: "center" });
  doc.setFont("helvetica", "bold");
  doc.setFontSize(11.5);
  doc.setTextColor(aR, aG, aB);
  doc.text(`${site?.name || ref.siteId} — ${formatDateLong(ref.date)}`, pageWidth / 2, 110, { align: "center" });

  let y = 138;
  doc.setFont("helvetica", "normal");
  doc.setFontSize(9);
  doc.setTextColor(110, 120, 130);
  doc.text("INVENTORISTE", marginX, y);
  doc.text("OPÉRATEUR", marginX + fullWidth / 2, y);
  doc.setFont("helvetica", "bold");
  doc.setFontSize(11.5);
  doc.setTextColor(20, 30, 40);
  doc.text(ref.inventoriste || "—", marginX, y + 15);
  doc.text(ref.operateur || "—", marginX + fullWidth / 2, y + 15);
  y += 34;
  doc.setDrawColor(226, 230, 234);
  doc.line(marginX, y - 14, pageWidth - marginX, y - 14);
  y += 6;

  // Commentaires : regroupés en un seul bloc (au lieu d'un paragraphe par huile), pour rester compact.
  const commentLines = records.filter((r) => r.commentaire).map((r) => `${lubLabel(r.siteId, r.produit, productStocks)} : ${r.commentaire}`);
  let commentTextLines = [];
  if (commentLines.length > 0) {
    doc.setFont("helvetica", "italic");
    doc.setFontSize(9);
    commentTextLines = doc.splitTextToSize(`Commentaires — ${commentLines.join("   ·   ")}`, fullWidth);
  }
  const commentH = commentTextLines.length > 0 ? commentTextLines.length * 12 + 10 : 0;

  // Choix du niveau de compacité : le premier qui fait tenir tous les blocs + les commentaires au-dessus
  // des cases de signature (réservées en bas de page). Si aucun ne suffit, on passe à une 2e page plutôt
  // que de laisser du contenu sortir de la feuille.
  const blocks = buildLubPdfBlocks(records, productStocks);
  const sigTop = pageHeight - 150;
  const fits = (lv) => y + blocks.reduce((sum, b) => sum + lubPdfBlockHeight(b, lv), 0) + commentH <= sigTop - 12;
  const lv = LUB_PDF_LEVELS.find(fits) || LUB_PDF_LEVELS[LUB_PDF_LEVELS.length - 1];

  // Largeurs fixes des 4 colonnes (438 pt au total), identiques pour tous les blocs.
  const colW = [134, 100, 128, 76];
  const pad = 6;
  const lineRgb = [226, 230, 234];
  const fitText = (text, maxW) => {
    let t = String(text);
    if (doc.getTextWidth(t) <= maxW) return t;
    while (t.length > 1 && doc.getTextWidth(`${t}…`) > maxW) t = t.slice(0, -1);
    return `${t}…`;
  };
  const drawCell = (x, cy, w, h, fill, textFn) => {
    doc.setFillColor(fill[0], fill[1], fill[2]);
    doc.setDrawColor(lineRgb[0], lineRgb[1], lineRgb[2]);
    doc.setLineWidth(0.5);
    doc.rect(x, cy, w, h, "FD");
    textFn();
  };
  const drawBanner = (text) => {
    doc.setFillColor(pR, pG, pB);
    doc.roundedRect(marginX, y, fullWidth, lv.bannerH, 3, 3, "F");
    doc.setFont("helvetica", "bold");
    doc.setFontSize(10.5);
    doc.setTextColor(255, 255, 255);
    doc.text(text, marginX + 10, y + lv.bannerH / 2 + 3.7);
    y += lv.bannerH + lv.g1;
  };

  for (const blk of blocks) {
    if (y + lubPdfBlockHeight(blk, lv) > pageHeight - 40) { doc.addPage(); y = 50; }
    drawBanner(blk.title);
    // En-tête du tableau
    let x = marginX;
    ["Contenant", "Hauteur (mm)", "Stock (L, ambiant)", "Stock (kg)"].forEach((h, i) => {
      drawCell(x, y, colW[i], lv.rowH, LUB_PDF_BLUE, () => {
        doc.setFont("helvetica", "bold");
        doc.setFontSize(lv.fsHead);
        doc.setTextColor(255, 255, 255);
        doc.text(fitText(h, colW[i] - pad * 2), x + colW[i] - pad, y + lv.rowH / 2 + lv.fsHead * 0.34, { align: "right" });
      });
      x += colW[i];
    });
    y += lv.rowH;
    // Lignes : la cuve (en gras) puis, si elle contient plusieurs produits, une ligne "dont …" par produit
    for (const row of blk.rows) {
      const h = row.kind === "dont" ? lv.dontH : lv.rowH;
      const dont = row.kind === "dont";
      x = marginX;
      row.cells.forEach((txt, i) => {
        drawCell(x, y, colW[i], h, dont ? [250, 250, 250] : [249, 250, 251], () => {
          const fs = dont ? lv.fsDont : lv.fs;
          // Ligne "dont …" : seul le libellé est en italique, les nombres restent droits (comme le modèle).
          doc.setFont("helvetica", dont && i === 0 ? "italic" : (i === 0 && !dont ? "bold" : "normal"));
          doc.setFontSize(fs);
          doc.setTextColor(i === 0 && !dont ? 20 : 40, i === 0 && !dont ? 30 : 48, i === 0 && !dont ? 40 : 56);
          const by = y + h / 2 + fs * 0.34;
          if (i === 0) doc.text(fitText(txt, colW[0] - pad * 2 - (dont ? 8 : 0)), x + pad + (dont ? 8 : 0), by);
          else doc.text(fitText(txt, colW[i] - pad * 2), x + colW[i] - pad, by, { align: "right" });
        });
        x += colW[i];
      });
      y += h;
    }
    if (blk.indexLine) {
      doc.setFont("helvetica", "bold");
      doc.setFontSize(lv.fsNote);
      doc.setTextColor(90, 100, 110);
      doc.text(fitText(blk.indexLine, fullWidth), marginX, y + lv.fsNote + 3);
      y += lv.noteH;
    }
    y += lv.g2;
  }

  if (commentTextLines.length > 0) {
    doc.setFont("helvetica", "italic");
    doc.setFontSize(9);
    doc.setTextColor(90, 100, 110);
    doc.text(commentTextLines, marginX, y + 2);
    y += commentH;
  }

  // Signatures partagées : une seule case par rôle pour tous les lubrifiants — on prend la
  // première signature trouvée parmi les inventaires pour chaque rôle, s'il y en a une.
  // Deux cases seulement : SOMIP et TotalEnergies Marketing (le nom de l'opérateur figure déjà
  // en haut de la fiche).
  const pick = (field) => records.map((r) => r[field]).find(Boolean) || null;
  if (y > pageHeight - 150) { doc.addPage(); y = 50; }
  const sigY = Math.max(y + 8, pageHeight - 150);
  const sigW = (fullWidth - 16) / 2;
  const sigSlots = [
    { label: "SOMIP", url: pick("signatureSomipUrl"), by: pick("signatureSomipBy"), at: pick("signatureSomipAt") },
    { label: "TotalEnergies Marketing", url: pick("signatureTotalUrl"), by: pick("signatureTotalBy"), at: pick("signatureTotalAt") },
  ];
  for (let i = 0; i < sigSlots.length; i++) {
    const slot = sigSlots[i];
    const x = marginX + i * (sigW + 16);
    doc.setDrawColor(180, 188, 195);
    doc.setLineWidth(0.75);
    doc.rect(x, sigY, sigW, 90);
    doc.setFont("helvetica", "bold");
    doc.setFontSize(9.5);
    doc.setTextColor(20, 30, 40);
    doc.text(slot.label.toUpperCase(), x + sigW / 2, sigY + 14, { align: "center" });
    if (slot.url) {
      try {
        const sigDataUrl = await loadImageDataUrl(slot.url);
        const sigFmt = sigDataUrl.includes("image/png") ? "PNG" : "JPEG";
        doc.addImage(sigDataUrl, sigFmt, x + 10, sigY + 20, sigW - 20, 45, undefined, "FAST");
      } catch (e) { /* signature indisponible : on continue sans */ }
      doc.setFont("helvetica", "normal");
      doc.setFontSize(7);
      doc.setTextColor(110, 120, 130);
      if (slot.by) doc.text(String(slot.by), x + sigW / 2, sigY + 82, { align: "center" });
    } else {
      doc.setFont("helvetica", "normal");
      doc.setFontSize(8);
      doc.setTextColor(150, 158, 165);
      doc.text("Signature", x + sigW / 2, sigY + 82, { align: "center" });
    }
  }

  doc.save(`SOMIP_${titre.replace(/\s+/g, "_")}_${site?.code || ref.siteId}_${ref.date}.pdf`);
}

// Envoie une ou plusieurs photos vers Supabase Storage (bucket "somip-photos") et renvoie
// leurs URLs publiques. Utilisé pour justifier une perte (Stock fin) ou illustrer un Bilan Matières.
async function uploadPhotos(files, folder, options = {}) {
  const urls = [];
  for (const file of files) {
    const ext = (file.name.split(".").pop() || "jpg").toLowerCase().replace(/[^a-z0-9]/g, "") || "jpg";
    const path = `${folder}/${Date.now()}-${Math.random().toString(36).slice(2, 8)}.${ext}`;
    const { error } = await supabase.storage.from("somip-photos").upload(path, file, { cacheControl: options.cacheControl || "3600", upsert: false });
    if (error) throw new Error(`Échec de l'envoi de la photo "${file.name}" : ${error.message}`);
    const { data } = supabase.storage.from("somip-photos").getPublicUrl(path);
    urls.push(data.publicUrl);
  }
  return urls;
}
// Réduit une photo avant envoi (max ~1400 px, JPEG) : une photo de téléphone pèse plusieurs Mo,
// et chaque ouverture de la page d'accueil la retélécharge — on garde donc ~150-300 Ko pour ne
// pas peser sur le quota de bande passante Supabase.
async function resizeImageFile(file, maxSide = 1400, quality = 0.8) {
  if (!file || !String(file.type).startsWith("image/")) return file;
  try {
    const bitmap = await createImageBitmap(file);
    const scale = Math.min(1, maxSide / Math.max(bitmap.width, bitmap.height));
    const w = Math.round(bitmap.width * scale);
    const h = Math.round(bitmap.height * scale);
    const canvas = document.createElement("canvas");
    canvas.width = w; canvas.height = h;
    canvas.getContext("2d").drawImage(bitmap, 0, 0, w, h);
    const blob = await new Promise((resolve) => canvas.toBlob(resolve, "image/jpeg", quality));
    if (!blob) return file;
    return new File([blob], `${(file.name || "photo").replace(/\.[^.]+$/, "")}.jpg`, { type: "image/jpeg" });
  } catch (e) {
    return file;
  }
}
function dataUrlToFile(dataUrl, filename) {
  const [header, base64] = dataUrl.split(",");
  const mime = /data:(.*?);base64/.exec(header)?.[1] || "image/png";
  const bin = atob(base64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return new File([bytes], filename, { type: mime });
}

// Pavé de signature tactile/souris — dessin libre, effacer, valider (renvoie un data URL PNG).
function SignaturePad({ onSave, onCancel }) {
  const canvasRef = useRef(null);
  const drawingRef = useRef(false);
  const hasDrawnRef = useRef(false);
  const lastPos = useRef({ x: 0, y: 0 });

  const getPos = (e) => {
    const canvas = canvasRef.current;
    const rect = canvas.getBoundingClientRect();
    const clientX = e.touches ? e.touches[0].clientX : e.clientX;
    const clientY = e.touches ? e.touches[0].clientY : e.clientY;
    return { x: (clientX - rect.left) * (canvas.width / rect.width), y: (clientY - rect.top) * (canvas.height / rect.height) };
  };
  const start = (e) => {
    e.preventDefault();
    drawingRef.current = true;
    lastPos.current = getPos(e);
  };
  const move = (e) => {
    if (!drawingRef.current) return;
    e.preventDefault();
    const ctx = canvasRef.current.getContext("2d");
    const pos = getPos(e);
    ctx.strokeStyle = "#1A2733";
    ctx.lineWidth = 2.5;
    ctx.lineCap = "round";
    ctx.beginPath();
    ctx.moveTo(lastPos.current.x, lastPos.current.y);
    ctx.lineTo(pos.x, pos.y);
    ctx.stroke();
    lastPos.current = pos;
    hasDrawnRef.current = true;
  };
  const end = () => { drawingRef.current = false; };
  const clear = () => {
    const canvas = canvasRef.current;
    canvas.getContext("2d").clearRect(0, 0, canvas.width, canvas.height);
    hasDrawnRef.current = false;
  };
  const save = () => {
    if (!hasDrawnRef.current) return;
    onSave(canvasRef.current.toDataURL("image/png"));
  };

  return (
    <div>
      <canvas
        ref={canvasRef} width={500} height={200}
        style={{ width: "100%", maxWidth: 500, height: 160, background: "#fff", border: `1px solid ${C.border}`, borderRadius: 8, touchAction: "none", cursor: "crosshair" }}
        onMouseDown={start} onMouseMove={move} onMouseUp={end} onMouseLeave={end}
        onTouchStart={start} onTouchMove={move} onTouchEnd={end}
      />
      <div style={{ display: "flex", gap: 8, marginTop: 8 }}>
        <button className="somip-btn somip-btn-primary" onClick={save}><Check size={14} /> Valider la signature</button>
        <button className="somip-btn somip-btn-secondary" onClick={clear}><RotateCcw size={14} /> Effacer</button>
        {onCancel && <button onClick={onCancel} style={{ border: "none", background: "none", cursor: "pointer", padding: "6px 10px" }}><X size={16} color={C.sub} /></button>}
      </div>
    </div>
  );
}

// Petit sélecteur de photos réutilisable : aperçus en miniature + bouton de suppression avant envoi.
function PhotoPicker({ files, setFiles, existingUrls, onRemoveExisting }) {
  return (
    <div style={{ marginBottom: 12 }}>
      <label className="somip-btn somip-btn-secondary" style={{ fontSize: 12, padding: "6px 12px", cursor: "pointer", display: "inline-flex" }}>
        <ImagePlus size={14} /> Ajouter des photos
        <input type="file" accept="image/*" multiple style={{ display: "none" }} onChange={(e) => setFiles((prev) => [...prev, ...Array.from(e.target.files || [])])} />
      </label>
      <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginTop: 8 }}>
        {(existingUrls || []).map((url, i) => (
          <div key={`existing-${i}`} style={{ position: "relative" }}>
            <img src={url} alt="" style={{ width: 64, height: 64, objectFit: "cover", borderRadius: 6, border: `1px solid ${C.border}` }} />
            {onRemoveExisting && (
              <button onClick={() => onRemoveExisting(i)} style={{ position: "absolute", top: -6, right: -6, background: C.danger, border: "none", borderRadius: "50%", width: 18, height: 18, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center" }}>
                <X size={11} color="#fff" />
              </button>
            )}
          </div>
        ))}
        {files.map((f, i) => (
          <div key={`new-${i}`} style={{ position: "relative" }}>
            <img src={URL.createObjectURL(f)} alt="" style={{ width: 64, height: 64, objectFit: "cover", borderRadius: 6, border: `1px solid ${C.blue}` }} />
            <button onClick={() => setFiles((prev) => prev.filter((_, idx) => idx !== i))} style={{ position: "absolute", top: -6, right: -6, background: C.danger, border: "none", borderRadius: "50%", width: 18, height: 18, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center" }}>
              <X size={11} color="#fff" />
            </button>
          </div>
        ))}
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Présentation PowerPoint du Bilan matière — format SOMIP             */
/* (chiffres calculés depuis les Bilans saisis + textes rédigés)       */
/* ------------------------------------------------------------------ */
const DECK = { NAVY: "0E3D60", BLUE: "0071BD", ORANGE: "F16B16", GREEN: "1E8A6E", PANEL: "EEF3F8", PANEL2: "F7FAFC", PEACH: "FCE9DC", GREY: "6B7580", INK: "1A2733", GRID: "EAEEF2", BORDER: "E2E8EE", PALE: "D6E4F0", MUTED: "9FB4C8", SOFT: "E4EDF5" };
const DECK_PIE_COLORS = ["0071BD", "F16B16", "1E8A6E", "6FA8D8", "F4A15A", "8FC1AC", "0E3D60", "C9D6E3"];
const AUTONOMIE_ALERTE_JOURS = 2;
const NATURE_SUGGESTIONS = ["Instrumentale", "Camions laitiers", "Camions laitiers / instrumentale", "Incident matériel", "À investiguer", "Aucune cause identifiée"];

// Libellés de période réutilisés dans les titres et sous-titres de la présentation.
function bilanPeriodLabels(periodType, periodKey) {
  const cap = (s) => s.charAt(0).toUpperCase() + s.slice(1);
  const elide = (name) => (/^[aeiouhâéèêîôû]/i.test(name) ? "d'" : "de ");
  const monthParts = (ym) => { const [y, m] = String(ym).split("-").map(Number); return { name: FRENCH_MONTHS[(m || 1) - 1] || "", year: y }; };
  if (periodType === "trimestriel") {
    const [y, q] = String(periodKey).split("-Q");
    const tag = `T${q} ${y}`;
    return { upper: tag, short: tag, lower: tag, phrase: `trimestre ${tag}`, cumul: `cumul du trimestre ${tag}`, volumes: `du trimestre ${tag}` };
  }
  if (periodType === "decadaire") {
    const [ym, d] = String(periodKey).split("-D");
    const { name, year } = monthParts(ym);
    const phrase = `${d === "1" ? "1ère" : `${d}e`} décade ${elide(name)}${name} ${year}`;
    return { upper: phrase.toUpperCase(), short: cap(phrase), lower: phrase, phrase, cumul: `cumul de la ${phrase}`, volumes: `de la ${phrase}` };
  }
  const { name, year } = monthParts(periodKey);
  const phrase = `mois ${elide(name)}${name} ${year}`;
  return { upper: `${name.toUpperCase()} ${year}`, short: `${cap(name)} ${year}`, lower: `${name} ${year}`, phrase, cumul: `cumul du ${phrase}`, volumes: `du ${phrase}` };
}

const isRasText = (s) => /^\s*(r\.?a\.?s\.?|rien à signaler)\s*[.!]?\s*$/i.test(s || "");
const deckNumOrNull = (v) => (v === "" || v === null || v === undefined || !Number.isFinite(Number(v)) ? null : Number(v));
const deckSigned = (n) => `${n > 0 ? "+" : ""}${fmt(n)}`;
const deckTaux = (t) => (t === null ? "N/D" : `${t > 0 ? "+" : ""}${t.toFixed(1)}`);
// Coupe un texte trop long avec « … » (titres, sous-titres, pastilles) pour qu'il ne déborde jamais de sa zone.
const deckClip = (s, n) => (String(s).length > n ? `${String(s).slice(0, n - 1).trimEnd()}…` : String(s));
const DECK_MAX_LIGNES = 12, DECK_MAX_RECOS = 8;

// Modèle de la présentation : tout ce qui s'affiche, calculé une fois pour toutes (testable sans PowerPoint).
// rows = lignes « Tous les sites » du module Bilans matières ; texts = textes rédigés enregistrés pour la période.
function buildBilanDeckModel({ rows, periodType, periodKey, texts, seuil = 3, preparePar = "" }) {
  const t = texts || {};
  const autonomies = t.autonomies || {};
  const natures = t.natures || {};
  const labels = bilanPeriodLabels(periodType, periodKey);
  const totalVentes = rows.reduce((a, r) => a + (r.ventes15 || 0), 0);
  const sites = rows.map((r) => {
    const ventes = r.ventes15 || 0;
    const observationBrute = (r.commentaire || "").trim() || "RAS.";
    const observation = deckClip(observationBrute, 600); // tableau des observations
    const observationSynthese = deckClip(observationBrute, 330); // synthèse : le texte complet reste dans le tableau des observations
    const natureSaisie = String(natures[r.site.id] || "").trim();
    return {
      id: r.site.id, name: r.site.name, theo: r.stockTheorique, phys: r.stockFin15, ecart: r.ecart,
      taux: ventes > 0 ? (r.ecart / ventes) * 1000 : null,
      autonomie: deckNumOrNull(autonomies[r.site.id]),
      entrees: r.reception15 || 0, sorties: ventes, part: totalVentes > 0 ? (ventes / totalVentes) * 100 : 0,
      observation, observationSynthese, nature: deckClip(natureSaisie || (isRasText(observation) ? "Aucune cause identifiée" : "À qualifier"), 50), natureSaisie: !!natureSaisie,
      photos: r.photoUrls || [],
    };
  });
  const sum = (k) => sites.reduce((a, s) => a + s[k], 0);
  const alertes = sites.filter((s) => s.autonomie !== null && s.autonomie <= AUTONOMIE_ALERTE_JOURS).map((s) => ({ name: s.name, jours: s.autonomie }));
  const sansAutonomie = sites.filter((s) => s.autonomie === null).map((s) => s.name);
  const top2 = [...sites].sort((a, b) => b.part - a.part).slice(0, 2);
  const justificatifs = (t.justificatifs || []).map((j) => {
    const site = sites.find((s) => s.id === j.siteId);
    if (!site) return null;
    const lignes = (j.lignes || []).filter((l) => (l.libelle || "").trim() !== "" || deckNumOrNull(l.montant) !== null).map((l) => ({ libelle: (l.libelle || "").trim(), montant: deckNumOrNull(l.montant) || 0 })).slice(0, DECK_MAX_LIGNES);
    const total = lignes.reduce((a, l) => a + l.montant, 0);
    return {
      siteName: site.name, title: deckClip(`Justificatif — ${site.name} : ${(j.sujet || "").trim() || "détail de l'écart"}`, 76), accroche: deckClip((j.accroche || "").trim(), 200),
      brut: site.ecart, lignes, total, solde: site.ecart - total,
      totalLibelle: deckClip((j.totalLibelle || "").trim() || "Total des imputations", 70), soldeLibelle: deckClip((j.soldeLibelle || "").trim() || "Solde résiduel", 70), texte: deckClip((j.texte || "").trim(), 900),
    };
  }).filter((j) => j && j.lignes.length > 0);
  const photoSlides = sites.filter((s) => s.photos.length > 0).map((s) => ({ title: `Justificatif — ${s.name} : photos justificatives`, subtitle: isRasText(s.observation) ? "" : deckClip(s.observation, 200), urls: s.photos.slice(0, 6) }));
  const conclusion = deckClip(String(t.conclusion || "").trim().replace(/^conclusion\s*:\s*/i, ""), 700);
  return {
    labels, seuil, preparePar: String(preparePar || t.preparePar || "").trim(), sites, nSites: sites.length,
    // « Écart global » = stock physique cumulé − stock théorique cumulé : toujours cohérent avec les deux autres indicateurs.
    kpis: { theo: sum("theo"), phys: sum("phys"), ecart: sum("phys") - sum("theo"), ventes: sum("sorties"), critiques: alertes.length, total: sites.length },
    alertes, sansAutonomie, top2: top2.length === 2 ? { names: top2.map((s) => s.name), pct: Math.round(top2[0].part + top2[1].part) } : null,
    justificatifs, photoSlides, conclusion, recommandations: (t.recommandations || []).map((r) => deckClip(String(r).trim(), 400)).filter((r) => r !== "").slice(0, DECK_MAX_RECOS),
  };
}

// Brouillon de conclusion, uniquement factuel (chiffres de la période) : le Superviseur le complète avec les causes.
function draftBilanConclusion(model) {
  const { labels, kpis, sites, seuil, alertes } = model;
  const tauxGlobal = kpis.ventes > 0 ? (kpis.ecart / kpis.ventes) * 1000 : null;
  const parts = [`pour le ${labels.phrase}, l'écart global ressort à ${kpis.ecart > 0 ? "+" : ""}${fmt(kpis.ecart)} L${tauxGlobal !== null ? ` (${deckTaux(tauxGlobal)}‰ des ventes)` : ""} sur ${kpis.total} site(s).`];
  const hors = sites.filter((s) => s.taux !== null && Math.abs(s.taux) > seuil);
  parts.push(hors.length === 0 ? `Tous les sites restent dans le seuil de freinte de ${seuil}‰.` : `${hors.length} site(s) dépassent le seuil de freinte de ${seuil}‰ : ${hors.map((s) => `${s.name} (${deckTaux(s.taux)}‰)`).join(", ")}.`);
  if (alertes.length > 0) parts.push(`Autonomie critique (≤ ${AUTONOMIE_ALERTE_JOURS} j) : ${alertes.map((a) => `${a.name} (${a.jours} j)`).join(", ")}.`);
  return parts.join(" ");
}

// Nombre de lignes qu'occupera un texte dans une zone de `widthIn` pouces, au corps `fontPt` (estimation prudente, Calibri).
function estimateTextLines(text, widthIn, fontPt) {
  const perLine = Math.max(8, Math.floor((widthIn * 72) / (fontPt * 0.52)));
  return String(text || "").split("\n").reduce((n, para) => n + Math.max(1, Math.ceil(para.length / perLine)), 0);
}
// Corps du titre selon sa longueur, pour qu'il tienne sur une ligne.
const deckTitleSize = (text) => (text.length <= 46 ? 30 : text.length <= 56 ? 26 : text.length <= 68 ? 22 : 19);

// Hauteurs des lignes de la synthèse : on réduit le corps du texte jusqu'à ce que tout tienne dans la page.
function layoutSyntheseRows(sites, concl, availableH) {
  const textW = 6.4;
  const conclLines = (fontPt) => (concl ? estimateTextLines(`Conclusion : ${concl}`, 11.7, fontPt) : 0);
  for (const fontPt of [9, 8.5, 8, 7.5, 7, 6.5]) {
    const lineH = (fontPt * 1.25) / 72;
    const heights = sites.map((s) => Math.max(0.4, estimateTextLines(s.observationSynthese, textW, fontPt) * lineH + 0.14));
    const conclFont = Math.min(9.5, fontPt + 0.5);
    const conclH = concl ? Math.max(0.7, conclLines(conclFont) * ((conclFont * 1.25) / 72) + 0.3) : 0;
    const total = heights.reduce((a, h) => a + h + 0.06, 0) + (concl ? conclH + 0.14 : 0);
    if (total <= availableH || fontPt === 6.5) return { fontPt, heights, conclFont, conclH, total };
  }
  return null;
}

async function exportBilanPresentationPptx(model) {
  const pptx = new pptxgen();
  pptx.layout = "LAYOUT_WIDE"; // 13,33 × 7,5 pouces
  pptx.title = `Bilan matière — ${model.labels.short}`;
  pptx.author = model.preparePar || "SOMIP";
  pptx.company = "SOMIP";
  const { labels, sites } = model;
  const D = DECK;
  const sign = (n) => (n < 0 ? D.ORANGE : n > 0 ? D.GREEN : D.INK);
  let page = 1;
  const logoRuns = [{ text: "SO", options: { color: D.BLUE } }, { text: "M", options: { color: D.ORANGE } }, { text: "IP", options: { color: D.BLUE } }];

  const contentSlide = (title, subtitle) => {
    const s = pptx.addSlide();
    s.background = { color: "FFFFFF" };
    page += 1;
    s.addText(title, { x: 0.5, y: 0.35, w: 11.0, h: 0.6, fontFace: "Cambria", fontSize: deckTitleSize(title), bold: true, color: D.NAVY, margin: 0, valign: "middle", isTextBox: true });
    if (subtitle) s.addText(subtitle, { x: 0.5, y: 0.95, w: 12.33, h: 0.35, fontFace: "Calibri", fontSize: subtitle.length > 150 ? 11 : 13, italic: true, color: D.GREY, margin: 0, isTextBox: true });
    s.addText(logoRuns, { x: 11.63, y: 0.35, w: 1.2, h: 0.4, fontFace: "Cambria", fontSize: 16, bold: true, align: "right", margin: 0, isTextBox: true });
    s.addText(`SOMIP — Zone Sud-Est Gabon  |  Bilan matière ${labels.short}`, { x: 0.5, y: 7.08, w: 9, h: 0.3, fontFace: "Calibri", fontSize: 9, color: D.GREY, margin: 0, isTextBox: true });
    s.addText(String(page), { x: 12.33, y: 7.08, w: 0.5, h: 0.3, fontFace: "Calibri", fontSize: 9, color: D.GREY, align: "right", margin: 0, isTextBox: true });
    return s;
  };
  const chartBase = { catAxisLabelFontFace: "Calibri", valAxisLabelFontFace: "Calibri", catAxisLabelFontSize: 10, valAxisLabelFontSize: 10, catAxisLabelColor: D.GREY, valAxisLabelColor: D.GREY, valGridLine: { color: D.GRID, size: 0.75 }, catGridLine: { style: "none" }, dataLabelFontFace: "Calibri", dataLabelFontSize: 10, dataLabelColor: D.INK };
  const names = sites.map((s) => s.name);

  /* 1 — Titre */
  const s1 = pptx.addSlide();
  s1.background = { color: D.NAVY };
  s1.addShape(pptx.ShapeType.ellipse, { x: 10.6, y: -1.8, w: 5.5, h: 5.5, fill: { color: D.BLUE, transparency: 55 }, line: { type: "none" } });
  s1.addShape(pptx.ShapeType.ellipse, { x: 11.6, y: 4.8, w: 4.2, h: 4.2, fill: { color: "3A3A3A", transparency: 55 }, line: { type: "none" } });
  s1.addShape(pptx.ShapeType.rect, { x: 0.6, y: 0.55, w: 2.1, h: 0.85, fill: { color: "FFFFFF" }, line: { type: "none" } });
  s1.addText(logoRuns, { x: 0.6, y: 0.58, w: 2.1, h: 0.5, fontFace: "Cambria", fontSize: 24, bold: true, align: "center", margin: 0, isTextBox: true });
  s1.addText("la technologie des fluides", { x: 0.6, y: 1.05, w: 2.1, h: 0.3, fontFace: "Calibri", fontSize: 7, color: D.GREY, align: "center", margin: 0, isTextBox: true });
  s1.addText(`BILAN MATIÈRE — ${labels.upper}`, { x: 0.6, y: 2.9, w: 11.5, h: 0.9, fontFace: "Cambria", fontSize: labels.upper.length > 24 ? 32 : 38, bold: true, color: "FFFFFF", margin: 0, valign: "middle", isTextBox: true });
  s1.addText("Suivi des stocks carburants — Sites externalisés Zone Sud-Est Gabon", { x: 0.6, y: 3.65, w: 9.5, h: 0.45, fontFace: "Calibri", fontSize: 16, color: D.PALE, margin: 0, isTextBox: true });
  s1.addShape(pptx.ShapeType.line, { x: 0.62, y: 4.25, w: 0.8, h: 0, line: { color: D.ORANGE, width: 3 } });
  s1.addText([{ text: `${sites.length} sites : `, options: { color: D.ORANGE, bold: true } }, { text: names.join(" · "), options: { color: D.PALE } }], { x: 0.6, y: 4.5, w: 11.5, h: 0.6, fontFace: "Calibri", fontSize: 12, margin: 0, valign: "top", isTextBox: true });
  s1.addText(`Client TotalEnergies / Comilog${model.preparePar ? `  •  Préparé par ${model.preparePar}` : ""}`, { x: 0.6, y: 6.85, w: 11.5, h: 0.35, fontFace: "Calibri", fontSize: 11, color: D.MUTED, margin: 0, isTextBox: true });

  /* 2 — Vue d'ensemble */
  const s2 = contentSlide("Vue d'ensemble", `Situation consolidée à 15°C — ${labels.cumul} (${sites.length} sites)`);
  const kpiCards = [
    { v: `${fmt(model.kpis.theo)} L`, l: "Stock théorique cumulé", c: D.BLUE }, { v: `${fmt(model.kpis.phys)} L`, l: "Stock physique cumulé", c: D.BLUE },
    { v: `${fmt(model.kpis.ecart)} L`, l: "Écart global", c: D.ORANGE }, { v: `${model.kpis.critiques} / ${model.kpis.total}`, l: `Sites en autonomie critique (≤${AUTONOMIE_ALERTE_JOURS} j)`, c: D.ORANGE },
  ];
  kpiCards.forEach((k, i) => {
    const x = 0.5 + i * 3.1;
    s2.addShape(pptx.ShapeType.rect, { x, y: 1.5, w: 2.85, h: 1.15, fill: { color: D.PANEL }, line: { type: "none" } });
    s2.addText(k.v, { x: x + 0.15, y: 1.62, w: 2.55, h: 0.55, fontFace: "Cambria", fontSize: 26, bold: true, color: k.c, margin: 0, valign: "middle", isTextBox: true });
    s2.addText(k.l, { x: x + 0.15, y: 2.18, w: 2.55, h: 0.4, fontFace: "Calibri", fontSize: 11, color: D.GREY, margin: 0, valign: "top", isTextBox: true });
  });
  // Le tableau occupe la place restante (jusqu'à y = 6,95) : lignes et corps resserrés si les sites sont nombreux.
  const rowH = Math.min(0.42, (6.95 - 2.95) / (sites.length + 1));
  const tFont = rowH >= 0.38 ? 11 : rowH >= 0.32 ? 10 : rowH >= 0.27 ? 9 : 8;
  const th = (t) => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: D.BLUE }, align: "center", valign: "middle", fontSize: tFont } });
  const td = (t, o = {}) => ({ text: t, options: { align: "center", valign: "middle", fontSize: tFont, color: D.INK, ...o } });
  s2.addTable([
    [th("Site"), th("Stock théo. 15°C (L)"), th("Stock phys. 15°C (L)"), th("Écart (L)"), th("Taux (‰)"), th("Autonomie")],
    ...sites.map((s) => [
      td(s.name, { align: "left", bold: true }), td(fmt(s.theo)), td(fmt(s.phys)),
      td(deckSigned(s.ecart), { bold: true, color: sign(s.ecart) }), td(deckTaux(s.taux), { color: s.taux === null ? D.GREY : sign(s.taux) }),
      td(s.autonomie === null ? "N/D" : `${fmt(s.autonomie)} j`, { color: s.autonomie === null ? D.GREY : D.INK }),
    ]),
  ], { x: 0.5, y: 2.95, w: 12.33, colW: [3.2, 2.28, 2.28, 1.79, 1.39, 1.39], rowH, fontFace: "Calibri", border: { type: "solid", pt: 0.75, color: D.BORDER },
    // Marges en points : la bibliothèque les lit en pouces si la première vaut moins de 1 — d'où 2 et non 0.
    margin: [2, 8, 2, 8] });

  /* 3 — Écarts */
  const s3 = contentSlide(`Écarts ${labels.short && model.labels.phrase.startsWith("mois") ? "mensuels " : ""}par site (15°C)`, "Stock physique − stock théorique, situation à 15°C (ASTM D1250 / API MPMS 11.1) — litres");
  s3.addChart(pptx.ChartType.bar, [{ name: "Écart (L)", labels: names, values: sites.map((s) => Math.round(s.ecart)) }], {
    ...chartBase, x: 0.5, y: 1.5, w: 12.33, h: 5.3, barDir: "col", barGapWidthPct: 150, chartColors: sites.map((s) => (s.ecart < 0 ? D.ORANGE : D.GREEN)),
    showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "#,##0", valAxisLabelFormatCode: "#,##0", catAxisLabelPos: "low", showLegend: false,
  });

  /* 4 — Taux */
  const s4 = contentSlide("Taux d'écart par site (15°C)", `En ‰ tel que reporté sur les fiches de stock mensuelles — seuil de freinte = ${model.seuil}‰`);
  s4.addChart(pptx.ChartType.bar, [{ name: "Taux (‰)", labels: names, values: sites.map((s) => (s.taux === null ? 0 : Math.round(s.taux * 10) / 10)) }], {
    ...chartBase, x: 0.5, y: 1.5, w: 12.33, h: 5.1, barDir: "col", barGapWidthPct: 150, chartColors: sites.map((s) => ((s.taux || 0) < 0 ? D.ORANGE : D.GREEN)),
    showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0.0", valAxisLabelFormatCode: "0", catAxisLabelPos: "low", showLegend: false,
  });
  s4.addText(`Seuil de freinte contractuel = ${model.seuil}‰ (en valeur absolue)`, { x: 0.5, y: 6.7, w: 12.33, h: 0.3, fontFace: "Calibri", fontSize: 9, italic: true, color: D.GREY, margin: 0, isTextBox: true });

  /* 5 — Autonomie */
  const s5 = contentSlide("Autonomie des sites", "Nombre de jours de vente avant rupture, sur la base des stocks à 15°C");
  const reversed = [...sites].reverse();
  s5.addChart(pptx.ChartType.bar, [{ name: "Autonomie (j)", labels: reversed.map((s) => s.name), values: reversed.map((s) => (s.autonomie === null ? 0 : s.autonomie)) }], {
    ...chartBase, x: 0.4, y: 1.5, w: 8.1, h: 5.3, barDir: "bar", barGapWidthPct: 150, chartColors: [D.BLUE], showValue: true, dataLabelPosition: "outEnd", dataLabelFormatCode: "0", valAxisLabelFormatCode: "0", showLegend: false,
  });
  s5.addShape(pptx.ShapeType.rect, { x: 8.85, y: 1.5, w: 3.98, h: 5.3, fill: { color: D.PEACH }, line: { color: D.ORANGE, width: 1 } });
  s5.addText("SITES EN ALERTE", { x: 9.1, y: 1.75, w: 3.48, h: 0.4, fontFace: "Cambria", fontSize: 14, bold: true, color: D.NAVY, margin: 0, isTextBox: true });
  s5.addText(`(autonomie ≤ ${AUTONOMIE_ALERTE_JOURS} jours)`, { x: 9.1, y: 2.12, w: 3.48, h: 0.3, fontFace: "Calibri", fontSize: 11, bold: true, color: D.NAVY, margin: 0, isTextBox: true });
  if (model.alertes.length === 0) {
    s5.addText("Aucun site en alerte ce mois-ci.", { x: 9.1, y: 2.65, w: 3.48, h: 0.4, fontFace: "Calibri", fontSize: 12, bold: true, color: D.GREEN, margin: 0, isTextBox: true });
  } else {
    if (model.alertes.length > 8) s5.addText(`… et ${model.alertes.length - 8} autre(s) site(s)`, { x: 9.1, y: 2.65 + 8 * 0.4, w: 3.48, h: 0.3, fontFace: "Calibri", fontSize: 11, italic: true, color: D.GREY, margin: 0, isTextBox: true });
    model.alertes.slice(0, 8).forEach((a, i) => s5.addText([{ text: `${a.name}  `, options: { color: D.INK } }, { text: `${fmt(a.jours)} j`, options: { color: D.ORANGE } }], { x: 9.1, y: 2.65 + i * 0.4, w: 3.48, h: 0.32, fontFace: "Calibri", fontSize: 12, bold: true, margin: 0, isTextBox: true }));
  }
  s5.addText("Ces sites nécessitent un suivi rapproché des livraisons pour éviter toute rupture d'approvisionnement.", { x: 9.1, y: 5.7, w: 3.48, h: 0.9, fontFace: "Calibri", fontSize: 10, italic: true, color: D.GREY, margin: 0, valign: "top", isTextBox: true });
  if (model.sansAutonomie.length > 0) s5.addText(`${model.sansAutonomie.length <= 3 ? model.sansAutonomie.join(", ") : `${model.sansAutonomie.length} sites`} : autonomie non renseignée ce mois-ci (affichée à 0 sur le graphique).`, { x: 0.4, y: 6.85, w: 8.1, h: 0.3, fontFace: "Calibri", fontSize: 9, italic: true, color: D.GREY, margin: 0, isTextBox: true });

  /* 6 — Entrées vs sorties */
  const s6 = contentSlide("Entrées vs sorties par site (15°C)", `Volumes cumulés ${labels.volumes}, situation à 15°C — litres`);
  s6.addChart(pptx.ChartType.bar, [{ name: "Entrées (L)", labels: names, values: sites.map((s) => Math.round(s.entrees)) }, { name: "Sorties (L)", labels: names, values: sites.map((s) => Math.round(s.sorties)) }], {
    ...chartBase, x: 0.5, y: 1.5, w: 12.33, h: 5.3, barDir: "col", barGapWidthPct: 40, chartColors: [D.BLUE, D.ORANGE], showValue: false, showLegend: true, legendPos: "b", legendFontSize: 11, legendFontFace: "Calibri", legendColor: D.INK, valAxisLabelFormatCode: "0",
  });

  /* 7 — Répartition */
  const s7 = contentSlide("Répartition des volumes distribués (15°C)", "Part de chaque site dans le total des sorties du mois — litres à 15°C");
  s7.addChart(pptx.ChartType.pie, [{ name: "Part", labels: names, values: sites.map((s) => Math.round(s.part * 10) / 10) }], {
    x: 1.6, y: 1.4, w: 10.1, h: 5.3, chartColors: sites.map((_, i) => DECK_PIE_COLORS[i % DECK_PIE_COLORS.length]), showPercent: true, showValue: false, showLegend: true, legendPos: "r", legendFontSize: 11, legendFontFace: "Calibri", legendColor: D.INK,
    dataLabelFormatCode: "0%", dataLabelColor: "FFFFFF", dataLabelFontSize: 10, dataLabelFontFace: "Calibri", dataBorder: { pt: 1, color: "FFFFFF" },
  });
  if (model.top2) s7.addText(`${model.top2.names[0]} et ${model.top2.names[1]} concentrent à eux seuls environ ${model.top2.pct}% des volumes distribués sur la zone.`, { x: 0.5, y: 6.75, w: 12.33, h: 0.3, fontFace: "Calibri", fontSize: 11, italic: true, color: D.GREY, margin: 0, isTextBox: true });

  /* 8 — Justificatifs (chiffrés, puis photos) */
  for (const j of model.justificatifs) {
    const sl = contentSlide(j.title, j.accroche);
    const n = j.lignes.length;
    const showTotal = n > 1; // avec une seule ligne, le total serait identique : on ne l'affiche pas
    const nRows = n + (showTotal ? 1 : 0) + 1; // lignes + (total) + solde
    const cy = 1.55, cx = 2.07, cw = 9.2, bottom = 6.9;
    const textNeed = (f) => (j.texte ? Math.max(0.8, estimateTextLines(j.texte, 11.5, f) * ((f * 1.3) / 72) + 0.3) + 0.3 : 0);
    // Carte et encadré orange doivent tenir ensemble : on resserre d'abord les lignes, puis le corps du texte.
    const combos = [[0.4, 10], [0.34, 10], [0.3, 10], [0.4, 9], [0.3, 9], [0.27, 9], [0.24, 9], [0.24, 8.5]];
    const [step, fontPt] = combos.find(([st, f]) => cy + 1.6 + st * nRows + textNeed(f) <= bottom) || combos[combos.length - 1];
    const cardH = 1.6 + step * nRows;
    const rowFont = step >= 0.34 ? 11 : step >= 0.27 ? 10 : 9;
    sl.addShape(pptx.ShapeType.rect, { x: cx, y: cy, w: cw, h: cardH, fill: { color: D.PANEL }, line: { type: "none" } });
    sl.addText(j.siteName.toUpperCase(), { x: cx + 0.3, y: cy + 0.2, w: cw - 0.6, h: 0.35, fontFace: "Cambria", fontSize: 13, bold: true, color: D.NAVY, margin: 0, isTextBox: true });
    const line = (y, label, amount, color) => {
      sl.addText(label, { x: cx + 0.3, y, w: cw - 2.6, h: Math.min(0.34, step - 0.02), fontFace: "Calibri", fontSize: rowFont, color: D.INK, margin: 0, valign: "middle", isTextBox: true });
      sl.addText(`${deckSigned(amount)} L`, { x: cx + cw - 2.3, y, w: 2.0, h: Math.min(0.34, step - 0.02), fontFace: "Calibri", fontSize: rowFont, bold: true, color, align: "right", margin: 0, valign: "middle", isTextBox: true });
    };
    let y = cy + 0.65;
    line(y, "Écart brut constaté (mois, 15°C)", j.brut, D.INK);
    y += 0.45; sl.addShape(pptx.ShapeType.line, { x: cx + 0.3, y, w: cw - 0.6, h: 0, line: { color: "D5DDE5", width: 0.75 } });
    y += 0.15; j.lignes.forEach((l) => { line(y, l.libelle, l.montant, sign(l.montant)); y += step; });
    y += 0.05; sl.addShape(pptx.ShapeType.line, { x: cx + 0.3, y, w: cw - 0.6, h: 0, line: { color: "D5DDE5", width: 0.75 } });
    y += 0.15;
    if (showTotal) { line(y, j.totalLibelle, j.total, sign(j.total)); y += step; }
    line(y, j.soldeLibelle, j.solde, sign(j.solde));
    if (j.texte) {
      const by = cy + cardH + 0.3, boxH = Math.min(bottom - by, textNeed(fontPt) - 0.3);
      sl.addShape(pptx.ShapeType.rect, { x: 0.5, y: by, w: 12.33, h: boxH, fill: { color: D.PEACH }, line: { type: "none" } });
      sl.addText(j.texte, { x: 0.8, y: by, w: 11.73, h: boxH, fontFace: "Calibri", fontSize: fontPt, italic: true, color: D.INK, margin: 0, valign: "middle", isTextBox: true });
    }
  }
  for (const p of model.photoSlides) {
    const sl = contentSlide(p.title, p.subtitle);
    const cols = p.urls.length <= 2 ? p.urls.length : 3, rowsN = Math.ceil(p.urls.length / cols);
    const gap = 0.2, h = Math.min(4.2, (5.3 - gap * (rowsN - 1)) / rowsN);
    const w = Math.min((12.33 - gap * (cols - 1)) / cols, h * 1.6); // pas plus large qu'une photo ordinaire : évite un recadrage excessif
    const x0 = 0.5 + (12.33 - (w * cols + gap * (cols - 1))) / 2;
    p.urls.forEach((u, i) => {
      const cx = x0 + (i % cols) * (w + gap), cy = 1.5 + Math.floor(i / cols) * (h + gap);
      try { sl.addImage({ path: u, x: cx, y: cy, w, h, sizing: { type: "cover", w, h } }); } catch (e) { /* photo indisponible : on continue sans */ }
    });
  }

  /* 9 — Observations par site */
  const obsFont = [10, 9.5, 9, 8.5, 8, 7.5, 7].find((f) => sites.reduce((a, s) => a + Math.max(0.34, estimateTextLines(s.observation, 9.0, f) * ((f * 1.25) / 72) + 0.14), 0.34) <= 5.35) || 7;
  const so = contentSlide("Observations complémentaires par site", `Justificatifs relevés dans le bilan matière de chaque site — ${labels.lower}`);
  const oth = (t) => ({ text: t, options: { bold: true, color: "FFFFFF", fill: { color: D.BLUE }, fontSize: 10, valign: "middle" } });
  so.addTable([[oth("Site"), oth("Observation")], ...sites.map((s) => [
    { text: s.name, options: { bold: true, color: D.INK, fontSize: obsFont + 0.5, valign: "middle" } },
    { text: s.observation, options: { color: D.INK, fontSize: obsFont, valign: "middle" } },
  ])], { x: 0.5, y: 1.5, w: 12.33, colW: [3.3, 9.03], fontFace: "Calibri", border: { type: "solid", pt: 0.75, color: D.BORDER }, margin: [3, 8, 3, 8], rowH: 0.34 });

  /* 10 — Synthèse : nature des écarts */
  const lay = layoutSyntheseRows(sites, model.conclusion, 6.95 - 1.42);
  const ss = contentSlide("Synthèse — Nature des écarts constatés", "Causes techniques, logistiques ou en cours d'investigation, par site");
  let yy = 1.42;
  sites.forEach((s, i) => {
    const h = lay.heights[i];
    ss.addShape(pptx.ShapeType.rect, { x: 0.5, y: yy, w: 12.33, h, fill: { color: i % 2 === 0 ? D.PANEL2 : D.PANEL }, line: { type: "none" } });
    ss.addText(s.name, { x: 0.7, y: yy, w: 2.9, h, fontFace: "Calibri", fontSize: 11, bold: true, color: D.NAVY, margin: 0, valign: "middle", isTextBox: true });
    ss.addText(s.observationSynthese, { x: 3.7, y: yy, w: 6.6, h, fontFace: "Calibri", fontSize: lay.fontPt, color: D.INK, margin: 0, valign: "middle", isTextBox: true });
    const pillY = yy + (h - 0.36) / 2;
    ss.addShape(pptx.ShapeType.roundRect, { x: 10.45, y: pillY, w: 2.2, h: 0.36, rectRadius: 0.18, fill: { color: D.PEACH }, line: { type: "none" } });
    ss.addText(s.nature, { x: 10.45, y: pillY, w: 2.2, h: 0.36, fontFace: "Calibri", fontSize: s.nature.length > 30 ? 7 : 8, bold: true, color: /^(Aucune cause|À qualifier)/.test(s.nature) ? D.GREY : D.ORANGE, align: "center", margin: 0, valign: "middle", isTextBox: true });
    yy += h + 0.06;
  });
  if (model.conclusion) {
    yy += 0.08;
    ss.addShape(pptx.ShapeType.roundRect, { x: 0.5, y: yy, w: 12.33, h: lay.conclH, rectRadius: 0.08, fill: { color: "FFFFFF" }, line: { color: D.BLUE, width: 1 } });
    ss.addText([{ text: "Conclusion : ", options: { bold: true } }, { text: model.conclusion, options: { bold: false } }], { x: 0.72, y: yy, w: 11.9, h: lay.conclH, fontFace: "Calibri", fontSize: lay.conclFont, color: D.NAVY, margin: 0, valign: "middle", isTextBox: true });
  }

  /* 11 — Recommandations */
  if (model.recommandations.length > 0) {
    const sr = pptx.addSlide();
    sr.background = { color: D.NAVY };
    sr.addShape(pptx.ShapeType.ellipse, { x: -1.6, y: 4.6, w: 5.2, h: 5.2, fill: { color: D.BLUE, transparency: 55 }, line: { type: "none" } });
    sr.addText("Recommandations & prochaines étapes", { x: 0.6, y: 0.6, w: 11.5, h: 0.7, fontFace: "Cambria", fontSize: 32, bold: true, color: "FFFFFF", margin: 0, valign: "middle", isTextBox: true });
    sr.addShape(pptx.ShapeType.line, { x: 0.62, y: 1.35, w: 0.8, h: 0, line: { color: D.ORANGE, width: 3 } });
    const recos = model.recommandations.slice(0, 8), step = Math.min(1.0, 5.0 / recos.length);
    const rFont = [13, 12, 11, 10].find((f) => recos.every((r) => estimateTextLines(r, 11.3, f) * ((f * 1.25) / 72) <= step - 0.1)) || 10;
    recos.forEach((r, i) => {
      const ry = 1.75 + i * step;
      sr.addShape(pptx.ShapeType.ellipse, { x: 0.6, y: ry, w: 0.45, h: 0.45, fill: { color: D.ORANGE }, line: { type: "none" } });
      sr.addText(String(i + 1), { x: 0.6, y: ry, w: 0.45, h: 0.45, fontFace: "Calibri", fontSize: 14, bold: true, color: "FFFFFF", align: "center", margin: 0, valign: "middle", isTextBox: true });
      sr.addText(r, { x: 1.3, y: ry - 0.05, w: 11.3, h: step - 0.05, fontFace: "Calibri", fontSize: rFont, color: D.SOFT, margin: 0, valign: "top", isTextBox: true });
    });
    sr.addText("SOMIP — la technologie des fluides", { x: 0.6, y: 6.9, w: 5.0, h: 0.35, fontFace: "Calibri", fontSize: 10, italic: true, color: D.MUTED, margin: 0, isTextBox: true });
  }

  // Nom de fichier sans accent ni espace (« Août 2026 » -> « Aout_2026 ») : sûr sur tous les systèmes et dans les messageries.
  const safeLabel = labels.short.normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[^A-Za-z0-9]+/g, "_");
  await pptx.writeFile({ fileName: `SOMIP_Bilan_Matiere_${safeLabel}.pptx` });
}

function ReportHeader({ title, period, showEditedDate = true }) {
  return (
    <>
      <div className="somip-no-print" style={{ marginBottom: 16, paddingBottom: 14, borderBottom: `1px solid ${C.border}` }}>
        <h2 style={{ margin: "0 0 3px", fontSize: 17, fontWeight: 800, color: C.ink, display: "flex", alignItems: "center", gap: 9 }}>
          <span style={{ width: 6, height: 18, borderRadius: 3, background: `linear-gradient(180deg, ${C.blue}, ${C.orange})`, display: "inline-block" }} />
          {title}
        </h2>
        {period && <div style={{ fontSize: 12.5, color: C.sub, marginLeft: 15 }}>{period}</div>}
      </div>
      <div className="somip-print-only" style={{ marginBottom: 16 }}>
        <div style={{ height: 5, background: `linear-gradient(90deg, ${C.blue} 0%, ${C.blue} 60%, ${C.orange} 60%, ${C.orange} 100%)`, borderRadius: 3, marginBottom: 12 }} />
        <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", borderBottom: `2px solid ${C.blue}`, paddingBottom: 10, marginBottom: 10 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 10 }}>
            {CURRENT_LOGO_URL && <img src={CURRENT_LOGO_URL} alt="" style={{ height: 34, width: 34, objectFit: "cover", borderRadius: 6 }} />}
            <div>
              <div style={{ fontWeight: 800, fontSize: 17, color: C.blue, letterSpacing: 0.3 }}>SOMIP <span style={{ color: C.orange }}>—</span> Stock Gasoil</div>
              <div style={{ fontSize: 11, color: C.sub }}>Zone Sud-Est · Gabon</div>
            </div>
          </div>
        </div>
        <h2 style={{ margin: "0 0 2px", fontSize: 16, color: C.navy }}>{title}</h2>
        {period && <div style={{ fontSize: 12.5, color: C.orange, fontWeight: 600 }}>{period}</div>}
      </div>
    </>
  );
}

function ReportToolbar({ onExcel, onPrint, onPdf }) {
  return (
    <div className="somip-no-print" style={{ display: "flex", gap: 8, marginBottom: 14, flexWrap: "wrap" }}>
      <button className="somip-btn somip-btn-ghost" onClick={onExcel}><Download size={14} /> Export Excel</button>
      {onPdf && <button className="somip-btn somip-btn-primary" onClick={onPdf}><Download size={14} /> Télécharger PDF</button>}
      <button className="somip-btn somip-btn-ghost" onClick={onPrint}><Printer size={14} /> Imprimer</button>
    </div>
  );
}



/* ------------------------------------------------------------------ */
/* Rôles & permissions                                                  */
/* ------------------------------------------------------------------ */
const ROLE_VALUES = ["superviseur", "operateur", "chauffeur", "lecture", "totalenergies"];
const ROLE_LABELS = { superviseur: "Superviseur", operateur: "Opérateur", chauffeur: "Chauffeur", lecture: "Lecture", totalenergies: "TotalEnergies" };
const PERIOD_TYPE_LABELS = { mensuel: "Mensuel", trimestriel: "Trimestriel", decadaire: "Décadaire" };
const TYPE_INVENTAIRE_LABELS = { inopine: "Inopiné", mensuel: "Mensuel" };
const PRODUIT_INVENTAIRE_LABELS = { gasoil: "Gasoil", ...Object.fromEntries(LUBRICANTS.map((l) => [l.id, l.label])) };
// canManage : sites, utilisateurs, réglages, modification/suppression, historique.
// canWrite  : peut ajouter des réceptions/sorties/inventaires (saisie).
function permsFor(role) {
  return {
    canManage: role === "superviseur",
    canWrite: role === "superviseur" || role === "operateur" || role === "chauffeur",
    canInventaireOfficiel: role === "superviseur" || role === "operateur",
    // Qui peut apposer chaque signature. TotalEnergies : uniquement sa propre case.
    canSignSomip: role === "superviseur" || role === "operateur",
    canSignOperateur: role === "superviseur" || role === "operateur",
    canSignTotal: role === "totalenergies" || role === "superviseur",
    isTotalEnergiesOnly: role === "totalenergies",
  };
}

// Sites accessibles à un compte : tous si aucun site ne lui est attribué, sinon uniquement ceux
// qui lui sont attribués (même règle que partout ailleurs dans l'application).
function scopeSitesByAssignment(sites, assignedSiteIds) {
  return assignedSiteIds && assignedSiteIds.length > 0 ? sites.filter((s) => assignedSiteIds.includes(s.id)) : sites;
}

// Signatures d'un inventaire officiel : DEUX seulement — SOMIP et TotalEnergies Marketing. La
// signature "Opérateur" est retirée partout (PDF, écran de signature, compteur de l'historique) : le
// nom de l'opérateur figure déjà en tête de chaque fiche. Les anciennes signatures opérateur déjà
// enregistrées restent dans la base, simplement plus affichées ni imprimées.
function inventaireSignatureSlots(inv) {
  return [
    { role: "somip", label: "SOMIP", url: inv.signatureSomipUrl, by: inv.signatureSomipBy, at: inv.signatureSomipAt },
    { role: "total", label: "TotalEnergies Marketing", url: inv.signatureTotalUrl, by: inv.signatureTotalBy, at: inv.signatureTotalAt },
  ];
}

// Un mouvement déjà enregistré est-il très probablement LE MÊME que celui qu'on s'apprête à
// enregistrer (double appui, nouvel essai après une lenteur) ? Même site, produit, type, date et
// quantité sont nécessaires mais PAS suffisants : deux camions de 20 000 L le même jour sont deux
// réceptions distinctes (bons de livraison différents), comme deux relevés de compteur différents.
// On ne prévient donc que si rien ne prouve qu'il s'agit de deux saisies distinctes.
const DUPLICATE_RECENT_MS = 10 * 60 * 1000;
function isLikelyDuplicateMovement(existing, payload, nowMs) {
  if (existing.siteId !== payload.siteId) return false;
  if ((existing.product || "gasoil") !== (payload.product || "gasoil")) return false;
  if (existing.type !== payload.type || existing.date !== payload.date) return false;
  if (Number(existing.quantity) !== Number(payload.quantity)) return false;
  const norm = (v) => String(v ?? "").trim().toLowerCase();
  // Deux bons de livraison différents = deux livraisons distinctes ; le même bon = doublon quasi certain.
  if (norm(existing.ref) && norm(payload.ref)) return norm(existing.ref) === norm(payload.ref);
  // Autre camion, autre compteur ou autre site lié = autre saisie.
  if (norm(existing.camion) && norm(payload.camion) && norm(existing.camion) !== norm(payload.camion)) return false;
  if (norm(existing.relatedSiteId) && norm(payload.relatedSiteId) && norm(existing.relatedSiteId) !== norm(payload.relatedSiteId)) return false;
  if (norm(existing.compteur) && norm(payload.compteur) && norm(existing.compteur) !== norm(payload.compteur)) return false;
  // Deux plages d'index différentes = deux relevés distincts.
  const hasIdx = (m) => m.indexAvant !== undefined && m.indexApres !== undefined && !Number.isNaN(Number(m.indexAvant)) && !Number.isNaN(Number(m.indexApres));
  if (hasIdx(existing) && hasIdx(payload)) return Number(existing.indexAvant) === Number(payload.indexAvant) && Number(existing.indexApres) === Number(payload.indexApres);
  // Aucune preuve dans un sens ou dans l'autre : on ne prévient que si la saisie identique vient
  // d'être faite, pas si elle date de plusieurs heures.
  const t = existing.createdAt ? Date.parse(existing.createdAt) : NaN;
  if (Number.isNaN(t)) return true;
  return Math.abs(nowMs - t) <= DUPLICATE_RECENT_MS;
}

/* ------------------------------------------------------------------ */
/* Base de données partagée (Supabase) — conversion lignes <-> objets  */
/* ------------------------------------------------------------------ */
const numOrUndef = (v) => (v === null || v === undefined ? undefined : Number(v));

const rowToSite = (r) => ({ id: r.id, code: r.code, name: r.name, capacity: Number(r.capacity), stockInitial: Number(r.stock_initial), isMobile: !!r.is_mobile, active: r.active !== false, enginsEnabled: !!r.engins_enabled, enginsSourceId: r.engins_source_id || null, photoUrl: r.photo_url || null, temporaire: !!r.temporaire });
const siteToRow = (s) => ({ id: s.id, code: s.code, name: s.name, capacity: s.capacity, stock_initial: s.stockInitial, is_mobile: !!s.isMobile, ...(s.temporaire ? { temporaire: true } : {}) });
const rowToSiteEngin = (r) => ({ id: r.id, siteId: r.site_id, name: r.name, code: r.code || "", type: r.type || "" });
const siteEnginToRow = (e) => ({ site_id: e.siteId, name: e.name, code: e.code || null, type: e.type || null });
const rowToEnginEntry = (r) => ({ id: r.id, siteId: r.site_id, enginId: r.engin_id, date: r.date, quantity: Number(r.quantity), commentaire: r.commentaire || "", createdBy: r.created_by, createdAt: r.created_at });
const enginEntryToRow = (e) => ({ site_id: e.siteId, engin_id: e.enginId, date: e.date, quantity: e.quantity, commentaire: e.commentaire || null, created_by: e.createdBy ?? null });

const rowToMovement = (r) => ({
  id: r.id, siteId: r.site_id, type: r.type, date: r.date, quantity: Number(r.quantity), delta: Number(r.delta),
  product: r.product || "gasoil",
  ref: r.ref || undefined, commentaire: r.commentaire || "", destinataire: r.destinataire || undefined,
  camion: r.camion || undefined, destination: r.destination || undefined, compteur: r.compteur || undefined, isDemo: !!r.is_demo,
  relatedSiteId: r.related_site_id || undefined,
  temperatureC: numOrUndef(r.temperature_c), densiteObservee: numOrUndef(r.densite_observee),
  densite15: numOrUndef(r.densite15), vcf: numOrUndef(r.vcf), volumeCorrige15: numOrUndef(r.volume_corrige15),
  temperatureSite: numOrUndef(r.temperature_site), densiteSite: numOrUndef(r.densite_site),
  mesureUtilisee: numOrUndef(r.temperature_site) !== undefined && numOrUndef(r.densite_site) !== undefined ? "site" : undefined,
  indexAvant: numOrUndef(r.index_avant), indexApres: numOrUndef(r.index_apres),
  origine: r.origine || undefined,
  createdBy: r.created_by, createdAt: r.created_at,
});
const movementToRow = (m) => ({
  site_id: m.siteId, type: m.type, date: m.date, quantity: m.quantity, delta: m.delta,
  product: m.product || "gasoil",
  ref: m.ref ?? null, commentaire: m.commentaire ?? null, destinataire: m.destinataire ?? null,
  camion: m.camion ?? null, destination: m.destination ?? null, compteur: m.compteur ?? null, is_demo: !!m.isDemo,
  related_site_id: m.relatedSiteId ?? null,
  temperature_c: m.temperatureC ?? null, densite_observee: m.densiteObservee ?? null,
  densite15: m.densite15 ?? null, vcf: m.vcf ?? null, volume_corrige15: m.volumeCorrige15 ?? null,
  // Colonnes « mesure site » : envoyées seulement si renseignées (une saisie ordinaire reste identique à avant).
  ...(m.temperatureSite !== undefined ? { temperature_site: m.temperatureSite } : {}), ...(m.densiteSite !== undefined ? { densite_site: m.densiteSite } : {}),
  index_avant: m.indexAvant ?? null, index_apres: m.indexApres ?? null,
  ...(m.origine ? { origine: m.origine } : {}),
  created_by: m.createdBy ?? null,
});

const rowToInventaire = (r) => ({
  id: r.id, siteId: r.site_id, date: r.date, stockPhysique: Number(r.stock_physique), commentaire: r.commentaire || "",
  product: r.product || "gasoil",
  basisEcart: r.basis_ecart, stockTheoriqueAmbiant: numOrUndef(r.stock_theorique_ambiant), stockTheorique15: numOrUndef(r.stock_theorique15),
  stockTheorique: numOrUndef(r.stock_theorique), stockPhysiqueUsed: numOrUndef(r.stock_physique_used),
  ecart: Number(r.ecart), ecartPermille: Number(r.ecart_permille), nature: r.nature, tauxFreinte: Number(r.taux_freinte),
  objectifUtilise: numOrUndef(r.objectif_utilise), conformite: r.conformite, adjustmentId: r.adjustment_id,
  temperatureC: numOrUndef(r.temperature_c), densiteObservee: numOrUndef(r.densite_observee), densite15: numOrUndef(r.densite15),
  vcf: numOrUndef(r.vcf), stockPhysique15: numOrUndef(r.stock_physique15), photoUrls: r.photo_urls || [], createdBy: r.created_by, createdAt: r.created_at,
});
const inventaireToRow = (i) => ({
  site_id: i.siteId, date: i.date, stock_physique: i.stockPhysique, commentaire: i.commentaire ?? null,
  product: i.product || "gasoil",
  basis_ecart: i.basisEcart, stock_theorique_ambiant: i.stockTheoriqueAmbiant ?? null, stock_theorique15: i.stockTheorique15 ?? null,
  stock_theorique: i.stockTheorique ?? null, stock_physique_used: i.stockPhysiqueUsed ?? null, ecart: i.ecart, ecart_permille: i.ecartPermille,
  nature: i.nature, taux_freinte: i.tauxFreinte, objectif_utilise: i.objectifUtilise ?? null, conformite: i.conformite,
  adjustment_id: i.adjustmentId ?? null, temperature_c: i.temperatureC ?? null, densite_observee: i.densiteObservee ?? null,
  densite15: i.densite15 ?? null, vcf: i.vcf ?? null, stock_physique15: i.stockPhysique15 ?? null, photo_urls: i.photoUrls || [], created_by: i.createdBy ?? null,
});

const rowToProductStock = (r) => ({ id: r.id, siteId: r.site_id, product: r.product, capacity: Number(r.capacity), stockInitial: Number(r.stock_initial), label: r.label || null });
const productStockToRow = (p) => ({ site_id: p.siteId, product: p.product, capacity: p.capacity, stock_initial: p.stockInitial, label: p.label ?? null });
// Nom affiché d'un lubrifiant pour UN site précis : la personnalisation enregistrée sur ce site
// (product_stocks.label) si elle existe, sinon le nom par défaut du catalogue LUBRICANTS. Permet
// à Prehomo d'afficher "Rubia Works 1000" pendant qu'Okouma garde encore "Rubia Tir7400" pour ce
// même produit, sans toucher à l'historique ni aux calculs — seul le texte affiché change.
function lubLabel(siteId, productId, productStocks) {
  const ps = productStocks?.find((p) => p.siteId === siteId && p.product === productId);
  return ps?.label || LUBRICANTS.find((l) => l.id === productId)?.label || productId;
}

// Huiles proposées pour l'inventaire d'un site : TOUTES celles du catalogue, toujours. Une huile ne
// disparaît jamais du formulaire (ni de la fiche PDF) parce qu'une ligne de configuration manque
// sur un site : l'oubli serait silencieux. Si une huile est vide, on saisit 0.
function siteLubricants() {
  return LUBRICANTS;
}
// Sites où la cuve Rubia contient DEUX produits (Rubia Tir7400 + Rubia Works 1000) : le formulaire
// d'inventaire y propose de saisir le second produit. Les autres sites (ex. Okouma) n'en ont pas.
const SHARED_RUBIA_TANK_SITES = ["prehomo"];
const SHARED_RUBIA_DEFAULT_NAME = "Rubia Works 1000";
// Saisie des lubrifiants d'un site : toutes les huiles ensemble, aucune oubliée. Les huiles déjà
// enregistrées pour ce site/date/type ne sont jamais recréées (pas de doublon) : on ne demande que
// celles qui manquent encore.
function planLubricantEntry(blocks, existingRecords) {
  const existingByProduit = {};
  (existingRecords || []).forEach((r) => { existingByProduit[r.produit] = r; });
  const pending = blocks.filter((b) => !existingByProduit[b.produit]);
  const missing = pending.filter((b) => b.stockAmbiant === "" || b.stockAmbiant === null || b.stockAmbiant === undefined);
  return { existingByProduit, pending, missing, complete: pending.length > 0 && missing.length === 0, allAlreadySaved: pending.length === 0 };
}
// Blocs d'huile tels qu'AFFICHÉS : une huile déjà enregistrée pour ce site, cette date et ce type
// apparaît pré-remplie avec ses valeurs enregistrées (tant qu'on n'y a pas touché). Elle ne
// disparaît donc jamais du formulaire : toutes les huiles se voient et se saisissent ensemble.
function overlayLubBlocks(blocks, existingByProduit, productStocks) {
  return blocks.map((b) => {
    if (b.touched) return b;
    const ex = existingByProduit[b.produit];
    return ex ? { ...lubBlockFromRecord(ex, productStocks), touched: false } : b;
  });
}
// Huiles déjà enregistrées dont les valeurs ont été corrigées à l'écran : elles sont MISES À JOUR sur
// place (jamais recréées, donc pas de doublon). Réservé à qui a le droit de corriger un inventaire.
function lubRecordsToUpdate(blocks, existingByProduit, canEdit) {
  return canEdit ? blocks.filter((b) => b.touched && existingByProduit[b.produit]) : [];
}

// Contenu de la cuve d'un bloc d'huile tel qu'il est enregistré : la cuve de l'huile elle-même, plus
// les AUTRES produits qu'elle contient (cuves[i].autresContenus), s'il y en a. Le stock enregistré
// pour l'huile reste celui de l'huile seule : rien ne change pour les calculs existants.
function lubBlockToCuve(b) {
  const autres = [];
  if (b.autreLitres !== undefined && b.autreLitres !== null && b.autreLitres !== "") {
    autres.push({ nom: String(b.autreNom || "").trim() || SHARED_RUBIA_DEFAULT_NAME, stockAmbiant: Number(b.autreLitres) || 0, densite: LUBRICANTS.find((l) => l.id === b.produit)?.densite ?? null });
  }
  (b.autresReste || []).forEach((a) => autres.push(a));
  const cuve = { cuve: b.cuve, hauteur: b.hauteur === "" || b.hauteur === null || b.hauteur === undefined ? null : Number(b.hauteur), densite: null, temperatureC: null, eau: false, stockAmbiant: Number(b.stockAmbiant) || 0 };
  if (autres.length > 0) cuve.autresContenus = autres;
  return cuve;
}

// Index du compteur d'une huile tel qu'enregistré (aucun index saisi -> liste vide).
function lubIndexCompteurs(b) {
  return b.indexFin === "" || b.indexFin === null || b.indexFin === undefined ? [] : [{ compteur: `Compteur ${b.label}`, indexFin: Number(b.indexFin) }];
}
// Données enregistrées pour une huile NOUVELLE (aucun inventaire de cette huile ce jour-là).
function lubCreatePayload(b, form) {
  return { siteId: form.siteId, date: form.date, type: form.type, produit: b.produit, inventoriste: form.inventoriste, operateur: form.operateur, cuves: [lubBlockToCuve(b)], depotage: [], indexCompteurs: lubIndexCompteurs(b), commentaire: form.commentaire };
}
// Données d'une MISE À JOUR sur place d'une huile déjà enregistrée : les valeurs corrigées, tandis que
// Inventoriste, Opérateur et commentaire déjà enregistrés sont conservés si on ne les retape pas.
// Aucune colonne de signature n'y figure : une mise à jour ne les touche jamais.
function lubUpdatePayload(b, ex, form) {
  return { id: ex.id, siteId: form.siteId, date: form.date, type: form.type, produit: b.produit, inventoriste: form.inventoriste || ex.inventoriste || "", operateur: form.operateur || ex.operateur || "", cuves: [lubBlockToCuve(b)], depotage: [], indexCompteurs: lubIndexCompteurs(b), commentaire: form.commentaire || ex.commentaire || "" };
}

// Bloc de saisie d'une huile rempli à partir d'un inventaire déjà enregistré, pour le corriger.
// Reprend aussi les AUTRES produits de la cuve : corriger une valeur ne doit jamais les effacer.
function lubBlockFromRecord(inv, productStocks) {
  const c0 = (inv.cuves && inv.cuves[0]) || {};
  const idx0 = (inv.indexCompteurs && inv.indexCompteurs[0]) || {};
  const a0 = (c0.autresContenus || [])[0];
  const label = lubLabel(inv.siteId, inv.produit, productStocks);
  return {
    produit: inv.produit, label, cuve: c0.cuve || `Cuve ${label}`, hauteur: c0.hauteur ?? "", stockAmbiant: String(inv.stockAmbiant ?? ""), indexFin: idx0.indexFin ?? "",
    autreNom: a0?.nom || SHARED_RUBIA_DEFAULT_NAME, autreLitres: a0 ? String(a0.stockAmbiant ?? "") : "", autresReste: (c0.autresContenus || []).slice(1),
  };
}

const rowToSiteMeter = (r) => ({ id: r.id, siteId: r.site_id, name: r.name });
const siteMeterToRow = (m) => ({ site_id: m.siteId, name: m.name });


// Textes rédigés de la présentation PowerPoint du bilan, par période (table réservée au Superviseur).
const COLS_BILAN_PRESENTATIONS = "id, period_type, period_key, autonomies, natures, justificatifs, conclusion, recommandations, prepare_par, updated_at";
const rowToBilanPresentation = (r) => ({
  id: r.id, periodType: r.period_type, periodKey: r.period_key,
  autonomies: r.autonomies || {}, natures: r.natures || {}, justificatifs: r.justificatifs || [],
  conclusion: r.conclusion || "", recommandations: r.recommandations || [], preparePar: r.prepare_par || "", updatedAt: r.updated_at,
});
const bilanPresentationToRow = (p, userName) => ({
  period_type: p.periodType, period_key: p.periodKey, autonomies: p.autonomies || {}, natures: p.natures || {}, justificatifs: p.justificatifs || [],
  conclusion: p.conclusion || null, recommandations: p.recommandations || [], prepare_par: p.preparePar || null, updated_at: new Date().toISOString(), updated_by: userName || null,
});

const rowToInventaireOfficiel = (r) => ({
  id: r.id, siteId: r.site_id, date: r.date, type: r.type, produit: r.produit || "gasoil", inventoriste: r.inventoriste || "", operateur: r.operateur || "",
  cuves: r.cuves || [], depotage: r.depotage || [], indexCompteurs: r.index_compteurs || [], stockAmbiant: Number(r.stock_ambiant || 0), stock15: numOrUndef(r.stock15), commentaire: r.commentaire || "",
  signatureSomipUrl: r.signature_somip_url || null, signatureSomipBy: r.signature_somip_by || null, signatureSomipAt: r.signature_somip_at || null,
  signatureOperateurUrl: r.signature_operateur_url || null, signatureOperateurBy: r.signature_operateur_by || null, signatureOperateurAt: r.signature_operateur_at || null,
  signatureTotalUrl: r.signature_total_url || null, signatureTotalBy: r.signature_total_by || null, signatureTotalAt: r.signature_total_at || null,
  createdBy: r.created_by, createdAt: r.created_at,
});
const inventaireOfficielToRow = (i) => ({
  site_id: i.siteId, date: i.date, type: i.type, produit: i.produit || "gasoil", inventoriste: i.inventoriste ?? null, operateur: i.operateur ?? null,
  cuves: i.cuves || [], depotage: i.depotage || [], index_compteurs: i.indexCompteurs || [], stock_ambiant: i.stockAmbiant || 0, stock15: i.stock15 ?? null, commentaire: i.commentaire ?? null,
  created_by: i.createdBy ?? null,
});
// Colonnes envoyées lors de la MODIFICATION d'un inventaire officiel : tout ce qui se saisit, mais ni
// "created_by" (qui l'a créé ne doit jamais être effacé par une correction) ni les signatures.
function inventaireOfficielUpdateRow(i) {
  const { created_by, ...row } = inventaireOfficielToRow(i); // eslint-disable-line no-unused-vars
  return row;
}
const rowToSiteTank = (r) => ({ id: r.id, siteId: r.site_id, name: r.name });
const siteTankToRow = (t) => ({ site_id: t.siteId, name: t.name });
const rowToSiteDepotageMeter = (r) => ({ id: r.id, siteId: r.site_id, name: r.name });
const siteDepotageMeterToRow = (t) => ({ site_id: t.siteId, name: t.name });

const rowToAssignment = (r) => ({ id: r.id, truckId: r.truck_id, stationId: r.station_id, startDate: r.start_date, endDate: r.end_date || null });
const assignmentToRow = (a) => ({ truck_id: a.truckId, station_id: a.stationId, start_date: a.startDate, end_date: a.endDate ?? null });


const rowToAudit = (r) => ({ id: r.id, ts: r.ts, user: r.user_name, action: r.action, detail: r.detail });
const rowToProfile = (r) => ({ id: r.id, name: r.full_name, role: r.role, lastSeenAt: r.last_seen_at || null, assignedSiteId: r.assigned_site_id || null, assignedSiteIds: r.assigned_site_ids || [], active: r.active !== false, isAdmin: !!r.is_admin });

// "columns" : liste exacte des colonnes dont ce mapper se sert réellement, pour ne jamais
// récupérer plus de données que nécessaire. Optionnel et replié sur "*" par défaut, pour ne
// jamais casser un appel existant qu'on aurait oublié de préciser.
// IMPORTANT : en cas d'erreur (y compris un blocage Supabase, une coupure passagère...), ces
// trois fonctions DOIVENT signaler l'échec (throw) plutôt que de rendre un tableau vide en
// silence. Un tableau vide y ressemblerait à "il n'y a réellement rien ici" pour tout appelant
// qui fusionne ce résultat dans les données déjà en mémoire (voir mergeRecentWindow et
// mergeSiteDate plus bas) — un échec silencieux effacerait alors à tort des saisies bien réelles,
// simplement parce que le rechargement qui aurait dû les confirmer a échoué au mauvais moment.
//
// IMPORTANT (2) : Supabase/PostgREST limite chaque requête à 1000 lignes par défaut — au-delà,
// le résultat est silencieusement tronqué, sans aucune erreur. "runPaginatedQuery" boucle avec
// "range()" jusqu'à avoir récupéré la table en entier, quelle que soit sa taille, pour que ce
// plafond ne puisse plus jamais couper discrètement des saisies récentes.
async function runPaginatedQuery(buildQuery) {
  const PAGE_SIZE = 1000;
  let allRows = [];
  let from = 0;
  while (true) {
    const { data, error } = await buildQuery().range(from, from + PAGE_SIZE - 1);
    if (error) throw error;
    allRows = allRows.concat(data || []);
    if (!data || data.length < PAGE_SIZE) break; // dernière page (partielle ou vide) atteinte
    from += PAGE_SIZE;
  }
  return allRows;
}
async function fetchTable(table, mapper, orderCol, ascending, columns) {
  if (!SUPABASE_CONFIGURED) return [];
  const rows = await runPaginatedQuery(() => {
    let q = supabase.from(table).select(columns || "*");
    if (orderCol) q = q.order(orderCol, { ascending: !!ascending });
    // Second critère UNIQUE obligatoire : sans lui, des lignes de même date peuvent changer de
    // place d'une page à l'autre (PostgreSQL ne garantit pas l'ordre des égalités) et la
    // pagination risque alors de dupliquer ou d'omettre silencieusement des lignes.
    return q.order("id", { ascending: true });
  });
  return rows.map(mapper);
}
// Ne récupère que les lignes dont la date est >= dateFrom (inclus) — utilisé pour le rechargement
// automatique périodique des tables qui ne font que grossir (movements, inventaires,
// engin_entries), au lieu de retélécharger tout l'historique à chaque fois.
async function fetchRecent(table, mapper, columns, dateFrom) {
  if (!SUPABASE_CONFIGURED) return [];
  const rows = await runPaginatedQuery(() =>
    supabase.from(table).select(columns).gte("date", dateFrom).order("date", { ascending: true }).order("id", { ascending: true })
  );
  return rows.map(mapper);
}
// Recharge, directement depuis Supabase, les lignes d'UN SEUL site à UNE SEULE date — utilisé à
// l'ouverture de Saisie journalière et à chaque changement de site/date, pour toujours voir la
// version la plus à jour de cette saisie précise (celle d'un autre opérateur comprise), sans
// attendre le prochain passage du rafraîchissement automatique global.
async function fetchForSiteDate(table, mapper, columns, siteId, date, product) {
  if (!SUPABASE_CONFIGURED || !siteId || !date) return [];
  const rows = await runPaginatedQuery(() => {
    let q = supabase.from(table).select(columns).eq("site_id", siteId).eq("date", date);
    if (product) q = q.eq("product", product);
    return q.order("id", { ascending: true });
  });
  return rows.map(mapper);
}
// ---------------------------------------------------------------------------------------------
// Adresses lisibles : l'écran affiché se reflète dans l'adresse (ex. /tableau-de-bord, /bilan-matieres…).
// Le bouton Précédent, l'actualisation (F5) et le partage d'un lien restent sur le même écran.
// ---------------------------------------------------------------------------------------------
const VUE_VERS_CHEMIN = {
  accueil: "accueil", dashboard: "tableau-de-bord", dashboard_site: "tableau-de-bord-par-site", dashboard_lub: "tableau-de-bord-lubrifiants",
  sites: "sites", engins: "saisie-par-engins", decades: "decades", saisie: "saisie-journaliere", inventaires: "inventaires", inventaire_fin_mois: "inventaire-fin-de-mois",
  vcf: "correction-15c", rapports: "rapports", utilisateurs: "utilisateurs", personnalisation: "personnalisation", historique: "historique",
  reunions: "reunions", stock_jour: "situation-du-jour",
};
const CHEMIN_VERS_VUE = Object.fromEntries(Object.entries(VUE_VERS_CHEMIN).map(([v, c]) => [c, v]));
const cheminDeVue = (v) => "/" + (VUE_VERS_CHEMIN[v] || (String(v).startsWith("doc_") ? `documents/${String(v).slice(4).replace(/_/g, "-")}` : ""));
function vueDuChemin(pathname) {
  const c = String(pathname || "/").replace(/^\/+|\/+$/g, "");
  if (!c) return null;
  if (CHEMIN_VERS_VUE[c]) return CHEMIN_VERS_VUE[c];
  if (c.startsWith("documents/")) return "doc_" + c.slice(10).replace(/-/g, "_");
  return null;
}
// Lien de réinitialisation de mot de passe / connexion par lien : ne pas toucher à l'adresse tant qu'elle porte le jeton.
const adresseAvecJeton = () => { try { return /access_token|type=recovery|[?&]code=/.test(`${window.location.hash}${window.location.search}`); } catch (e) { return false; } };

// Fusionne une fenêtre récente fraîchement rechargée dans les données déjà en mémoire : tout ce
// qui est antérieur à cutoffDate reste tel quel (jamais retéléchargé), tout ce qui est à partir
// de cutoffDate est intégralement remplacé par la version fraîche — ce qui reflète correctement
// aussi bien les ajouts que les modifications et les suppressions récentes, sans avoir besoin
// d'une colonne "mis à jour le" dédiée côté base de données.
function mergeRecentWindow(prevArray, freshRecent, cutoffDate) {
  return [...prevArray.filter((x) => x.date < cutoffDate), ...freshRecent];
}
// Plus récente date de CRÉATION (en ms) parmi des lignes venues du SERVEUR — jamais d'une horloge
// locale, qui peut être décalée sur un téléphone. 0 = inconnue.
function maxCreatedAt(rows) {
  let mx = 0;
  for (const r of rows) { const t = r.createdAt ? Date.parse(r.createdAt) : NaN; if (!Number.isNaN(t) && t > mx) mx = t; }
  return mx;
}
// Lignes CRÉÉES depuis sinceMs, quelle que soit leur date : rattrape une saisie faite en retard
// (ex. une journée du 01/10 saisie le 10/10) que la fenêtre de dates récentes ne verrait pas.
async function fetchCreatedSince(table, mapper, columns, sinceMs) {
  if (!SUPABASE_CONFIGURED || !sinceMs) return [];
  const rows = await runPaginatedQuery(() =>
    supabase.from(table).select(columns).gte("created_at", new Date(sinceMs).toISOString()).order("created_at", { ascending: true }).order("id", { ascending: true })
  );
  return rows.map(mapper);
}
// Remplace les lignes déjà connues (même id) et ajoute les nouvelles — ne supprime jamais rien.
function mergeById(prevArray, freshRows) {
  if (!freshRows.length) return prevArray;
  const byId = new Map(freshRows.map((r) => [r.id, r]));
  const seen = new Set();
  const out = prevArray.map((x) => { if (byId.has(x.id)) { seen.add(x.id); return byId.get(x.id); } return x; });
  for (const r of freshRows) if (!seen.has(r.id)) out.push(r);
  return out;
}
// Même principe que mergeRecentWindow, mais ciblé sur UN SEUL site + UNE SEULE date (et un seul
// produit si précisé) : remplace uniquement les lignes correspondantes, laisse tout le reste
// intact — y compris les autres produits du même site à la même date (ex. un site à lubrifiants).
function mergeSiteDate(prevArray, fresh, siteId, date, product) {
  const matches = (x) => x.siteId === siteId && x.date === date && (!product || (x.product || "gasoil") === product);
  return [...prevArray.filter((x) => !matches(x)), ...fresh];
}
// Colonnes exactes utilisées par chaque mapper "rowToX" ci-dessous (voir plus loin dans ce
// fichier) — à tenir à jour si un mapper change. Si une colonne manque ici alors qu'un mapper
// en a besoin, ce champ reviendrait simplement "undefined" côté application : aucune erreur
// bruyante, donc à vérifier soigneusement à chaque modification d'un mapper.
const COLS_SITES_BASE = "id, code, name, capacity, stock_initial, is_mobile, active, engins_enabled, engins_source_id, photo_url";
const COLS_SITES = COLS_SITES_BASE + ", temporaire";
// Tant que le script « site temporaire » n'est pas exécuté dans Supabase, on lit les sites sans cette colonne.
let sitesColsAnciennes = false;
async function avecColsSites(appel) {
  try { return await appel(sitesColsAnciennes ? COLS_SITES_BASE : COLS_SITES); }
  catch (e) {
    if (!sitesColsAnciennes && /temporaire/i.test(`${e?.message || ""} ${e?.details || ""}`)) { sitesColsAnciennes = true; return await appel(COLS_SITES_BASE); }
    throw e;
  }
}
const COLS_MOVEMENTS_BASE = "id, site_id, type, date, quantity, delta, product, ref, commentaire, destinataire, camion, destination, compteur, is_demo, related_site_id, temperature_c, densite_observee, densite15, vcf, volume_corrige15, index_avant, index_apres, created_by, created_at";
const COLS_MOVEMENTS_SANS_ORIGINE = COLS_MOVEMENTS_BASE + ", temperature_site, densite_site";
const COLS_MOVEMENTS = COLS_MOVEMENTS_SANS_ORIGINE + ", origine";
// Garde de sécurité : tant que le script SQL « mesure site » n'est pas exécuté dans Supabase, on lit les mouvements sans ces deux colonnes
// (l'application continue de fonctionner normalement au lieu d'afficher des données vides).
let movementsColsAnciennes = false;
let movementsSansOrigine = false;
async function avecColsMovements(appel) {
  const cols = () => (movementsColsAnciennes ? COLS_MOVEMENTS_BASE : movementsSansOrigine ? COLS_MOVEMENTS_SANS_ORIGINE : COLS_MOVEMENTS);
  try { return await appel(cols()); }
  catch (e) {
    const t = `${e?.message || ""} ${e?.details || ""}`;
    // Colonne « origine » (suivi Petro / Total) pas encore créée dans Supabase : lecture sans elle.
    if (!movementsSansOrigine && !movementsColsAnciennes && /origine/i.test(t)) { movementsSansOrigine = true; return await appel(cols()); }
    if (!movementsColsAnciennes && /temperature_site|densite_site/i.test(t)) { movementsColsAnciennes = true; return await appel(cols()); }
    throw e;
  }
}
// Un nouvel essai après 1,5 s en cas d'erreur ponctuelle (hors coupure réseau, gérée ailleurs).
async function avecReessai(appel) {
  try { return await appel(); }
  catch (e) {
    if (isNetworkError(e)) throw e;
    await new Promise((r) => setTimeout(r, 1500));
    return await appel();
  }
}
const COLS_INVENTAIRES = "id, site_id, date, stock_physique, commentaire, product, basis_ecart, stock_theorique_ambiant, stock_theorique15, stock_theorique, stock_physique_used, ecart, ecart_permille, nature, taux_freinte, objectif_utilise, conformite, adjustment_id, temperature_c, densite_observee, densite15, vcf, stock_physique15, photo_urls, created_by, created_at";
const COLS_PROFILES = "id, full_name, role, last_seen_at, assigned_site_id, assigned_site_ids, active, is_admin";
const COLS_AUDIT = "id, ts, user_name, action, detail";
const COLS_PRODUCT_STOCKS = "id, site_id, product, capacity, stock_initial, label";
const COLS_TRUCK_ASSIGNMENTS = "id, truck_id, station_id, start_date, end_date";
const COLS_SITE_METERS = "id, site_id, name";
const COLS_INVENTAIRES_OFFICIELS = "id, site_id, date, type, produit, inventoriste, operateur, cuves, depotage, index_compteurs, stock_ambiant, stock15, commentaire, signature_somip_url, signature_somip_by, signature_somip_at, signature_operateur_url, signature_operateur_by, signature_operateur_at, signature_total_url, signature_total_by, signature_total_at, created_by, created_at";
const COLS_SITE_TANKS = "id, site_id, name";
const COLS_SITE_DEPOTAGE_METERS = "id, site_id, name";
const COLS_SITE_ENGINS = "id, site_id, name, code, type";
const COLS_ENGIN_ENTRIES = "id, site_id, engin_id, date, quantity, commentaire, created_by, created_at";



/* ------------------------------------------------------------------ */
/* Small reusable UI                                                    */
/* ------------------------------------------------------------------ */
function ConfirmIconButton({ onConfirm, title }) {
  const [armed, setArmed] = useState(false);
  const timer = useRef(null);
  useEffect(() => () => clearTimeout(timer.current), []);
  return (
    <button
      title={armed ? "Cliquer pour confirmer" : title || "Supprimer"}
      onClick={(e) => {
        e.stopPropagation();
        if (!armed) { setArmed(true); timer.current = setTimeout(() => setArmed(false), 2500); }
        else { clearTimeout(timer.current); setArmed(false); onConfirm(); }
      }}
      style={{
        display: "inline-flex", alignItems: "center", justifyContent: "center",
        width: 28, height: 28, borderRadius: 6, border: "none", cursor: "pointer",
        background: armed ? C.danger : "transparent", color: armed ? "#fff" : C.sub,
        transition: "background .15s, color .15s",
      }}
    >
      {armed ? <Check size={14} /> : <Trash2 size={14} />}
    </button>
  );
}

function ConfirmTextButton({ onConfirm, label, confirmLabel, className }) {
  const [armed, setArmed] = useState(false);
  const timer = useRef(null);
  useEffect(() => () => clearTimeout(timer.current), []);
  return (
    <button
      className={className || "somip-btn somip-btn-ghost"}
      style={armed ? { background: C.danger, color: "#fff", borderColor: C.danger } : undefined}
      onClick={() => {
        if (!armed) { setArmed(true); timer.current = setTimeout(() => setArmed(false), 2800); }
        else { clearTimeout(timer.current); setArmed(false); onConfirm(); }
      }}
    >
      {armed ? (confirmLabel || "Confirmer ?") : label}
    </button>
  );
}

function Badge({ color, children }) {
  return (
    <span style={{
      display: "inline-flex", alignItems: "center", gap: 5, padding: "3px 9px",
      borderRadius: 999, fontSize: 11.5, fontWeight: 600, color,
      background: color + "1A", whiteSpace: "nowrap",
    }}>
      <span style={{ width: 6, height: 6, borderRadius: "50%", background: color }} />
      {children}
    </span>
  );
}

function DemoBadge() {
  return (
    <span style={{
      display: "inline-flex", alignItems: "center", padding: "2px 7px", borderRadius: 5,
      fontSize: 10, fontWeight: 700, letterSpacing: 0.3, color: C.sub,
      background: "#EDF0F3", border: `1px dashed #C7CED6`, marginLeft: 6,
    }}>
      DÉMO
    </span>
  );
}

function StatCard({ label, value, unit, accent, icon: Icon }) {
  return (
    <div className="somip-panel somip-kpi-card" style={{ padding: "17px 18px", flex: 1, minWidth: 190, position: "relative", overflow: "hidden" }}>
      <div style={{ position: "absolute", top: 0, left: 0, right: 0, height: 3, background: `linear-gradient(90deg, ${accent}, ${accent}99)` }} />
      <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", marginBottom: 12 }}>
        <span style={{ fontSize: 12, fontWeight: 700, color: C.sub, letterSpacing: ".01em" }}>{label}</span>
        <div style={{ width: 30, height: 30, borderRadius: 9, background: `${accent}17`, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
          <Icon size={15} color={accent} />
        </div>
      </div>
      <div className="somip-mono" style={{ fontSize: 25, fontWeight: 700, color: C.ink, letterSpacing: "-0.01em" }}>
        {value}{unit && <span style={{ fontSize: 12.5, fontWeight: 500, color: C.sub, marginLeft: 5 }}>{unit}</span>}
      </div>
    </div>
  );
}

function GaugeBar({ pct, color }) {
  const clamped = Math.max(0, Math.min(100, pct));
  return (
    <div style={{ background: "#EDF0F3", borderRadius: 999, height: 7, width: "100%", overflow: "hidden" }}>
      <div style={{ width: `${clamped}%`, height: "100%", background: color, borderRadius: 999, transition: "width .3s" }} />
    </div>
  );
}

function Field({ label, children }) {
  return (
    <div style={{ marginBottom: 12 }}>
      <label className="somip-label">{label}</label>
      {children}
    </div>
  );
}

function EmptyRow({ colSpan, text }) {
  return (
    <tr><td colSpan={colSpan} style={{ padding: "26px 12px", textAlign: "center", color: C.sub, fontSize: 13 }}>{text}</td></tr>
  );
}

function VcfMiniPanel({ tempC, densite, onTempC, onDensite, result, compact }) {
  return (
    <div style={{ background: C.bg, borderRadius: 8, padding: compact ? 10 : 12, marginBottom: 12 }}>
      <div style={{ display: "flex", alignItems: "center", gap: 6, marginBottom: 8 }}>
        <Thermometer size={13} color={C.blue} />
        <span style={{ fontSize: 11.5, fontWeight: 700, color: C.sub }}>Correction à 15°C (optionnel)</span>
      </div>
      <div style={{ display: "flex", gap: 8, marginBottom: result ? 8 : 0 }}>
        <div style={{ flex: 1 }}>
          <label className="somip-label" style={{ fontSize: 11 }}>Température (°C)</label>
          <input type="number" step="0.1" className="somip-input" value={tempC} onChange={(e) => onTempC(e.target.value)} placeholder="Ex : 28.5" />
        </div>
        <div style={{ flex: 1 }}>
          <label className="somip-label" style={{ fontSize: 11 }}>Densité observée (kg/m³)</label>
          <input type="number" step="0.1" className="somip-input" value={densite} onChange={(e) => onDensite(e.target.value)} placeholder="Ex : 845" />
        </div>
      </div>
      {tempC !== "" && densite !== "" && !result && (
        <p style={{ margin: "6px 0 0", fontSize: 11, color: C.warning }}>
          Densité hors plage {VCF_MIN_DENSITY}–{VCF_MAX_DENSITY} kg/m³, ou valeurs incomplètes — correction non calculée.
        </p>
      )}
      {result && (
        <div style={{ fontSize: 12, marginTop: 4 }}>
          <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 4 }}>
            <span style={{ color: C.sub }}>Densité à 15°C</span>
            <span className="somip-mono" style={{ fontWeight: 600 }}>{result.densite15.toFixed(2)} kg/m³</span>
          </div>
          <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 4 }}>
            <span style={{ color: C.sub }}>VCF</span>
            <span className="somip-mono" style={{ fontWeight: 600 }}>{result.vcf.toFixed(5)}</span>
          </div>
          <div style={{ display: "flex", justifyContent: "space-between" }}>
            <span style={{ color: C.sub }}>Volume corrigé à 15°C</span>
            <span className="somip-mono" style={{ fontWeight: 700, color: C.blue }}>{fmt(result.volume15)} L</span>
          </div>
        </div>
      )}
    </div>
  );
}

function SyncIndicator({ status, lastSync }) {
  const map = {
    saving: { icon: Loader2, color: C.blue, label: "Enregistrement...", spin: true },
    ok: { icon: CheckCircle2, color: C.success, label: "Données sauvegardées" },
    error: { icon: AlertCircle, color: C.danger, label: "Erreur de sauvegarde — nouvelle tentative au prochain changement" },
    unavailable: { icon: CloudOff, color: C.warning, label: "Stockage persistant indisponible dans cet environnement" },
  };
  const m = map[status] || map.ok;
  const Icon = m.icon;
  return (
    <div style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 11.5, color: m.color, fontWeight: 600 }}>
      <Icon size={13} style={m.spin ? { animation: "somipSpin .8s linear infinite" } : undefined} />
      {m.label}
      {status === "ok" && lastSync && (
        <span style={{ color: C.sub, fontWeight: 500 }}>· {lastSync.toLocaleTimeString("fr-FR")}</span>
      )}
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Écran de connexion / inscription                                     */
/* ------------------------------------------------------------------ */
function AuthScreen({ mode = "dark", onToggleTheme }) {
  const [email, setEmail] = useState("");
  const [password, setPassword] = useState("");
  const [showPassword, setShowPassword] = useState(false);
  const [rememberMe, setRememberMe] = useState(true);
  const [emailFocus, setEmailFocus] = useState(false);
  const [passwordFocus, setPasswordFocus] = useState(false);
  const [btnHover, setBtnHover] = useState(false);
  const [error, setError] = useState("");
  const [info, setInfo] = useState("");
  const [busy, setBusy] = useState(false);
  const [resetBusy, setResetBusy] = useState(false);
  const [logoUrl, setLogoUrl] = useState(null);
  const [bgUrl, setBgUrl] = useState(null);

  useEffect(() => {
    supabase.from("settings").select("logo_url, login_bg_url").eq("id", 1).maybeSingle()
      .then(({ data }) => {
        if (data?.logo_url) setLogoUrl(data.logo_url);
        if (data?.login_bg_url) setBgUrl(data.login_bg_url);
      })
      .catch(() => {});
  }, []);

  // "Se souvenir de moi" : la session Supabase est de toute façon conservée sur l'appareil par
  // défaut (comportement existant, non modifié) — la case reflète ce choix à l'écran, sans
  // toucher à la logique d'authentification elle-même.
  const submit = async () => {
    setError(""); setInfo("");
    if (!email || !password) { setError("Adresse e-mail et mot de passe requis."); return; }
    setBusy(true);
    const { error: err } = await supabase.auth.signInWithPassword({ email, password });
    if (err) {
      const msg = String(err.message || "");
      if (/invalid login credentials/i.test(msg)) setError("E-mail ou mot de passe incorrect.");
      else if (/disabled|banned/i.test(msg)) setError("Compte désactivé, contactez un Superviseur.");
      else setError("Connexion impossible : " + msg);
    }
    setBusy(false);
  };
  const onKeyDown = (e) => { if (e.key === "Enter" && !busy) submit(); };

  const forgotPassword = async () => {
    setError(""); setInfo("");
    if (!email) { setError("Renseigne d'abord ton adresse e-mail ci-dessus, puis clique de nouveau sur ce lien."); return; }
    setResetBusy(true);
    const { error: err } = await supabase.auth.resetPasswordForEmail(email);
    setResetBusy(false);
    if (err) setError("Envoi impossible : " + err.message);
    else setInfo("E-mail de réinitialisation envoyé, si ce compte existe. Vérifie ta boîte de réception.");
  };

  // Styles entièrement autonomes : tout est écrit ici, sans dépendre d'aucune classe globale de
  // l'application (celle-ci ne charge son style commun qu'une fois connecté, jamais avant).
  const SYS_FONT = "-apple-system, 'Segoe UI', Arial, Helvetica, sans-serif";
  const RED = ACCENT;
  const RED_HOVER = ACCENT_DARK;
  const T = mode === "light"
    ? { page: "#EEF1F5", card: "#FFFFFF", field: "#F4F6F9", line: "#C9D3DE", ink: "#0F1D2B", sub: "#4B5E73", link: "#8F5F00", err: "#C0362C", ok: "#1A7F55" }
    : { page: "#0A1522", card: "#112033", field: "#0D1A2A", line: "#223A52", ink: "#E9EFF5", sub: "#9DB0C3", link: "#F2B01E", err: "#FF8A80", ok: "#6FD3A0" };
  const inputWrap = { position: "relative", marginBottom: 14 };
  const inputIcon = { position: "absolute", left: 16, top: "50%", transform: "translateY(-50%)", color: T.sub, pointerEvents: "none" };
  const inputBase = {
    width: "100%", height: 52, boxSizing: "border-box", padding: "0 16px 0 46px", fontSize: 15,
    fontFamily: SYS_FONT, color: T.ink, background: T.field, borderRadius: 6,
    border: `1.5px solid ${T.line}`, outline: "none", transition: "border-color .15s ease, background .15s ease",
  };
  const inputFocus = { borderColor: RED, background: T.card, boxShadow: `0 0 0 3px ${RED}33` };

  return (
    <div className="somip-auth-root" style={{ minHeight: "100%", width: "100%", fontFamily: SYS_FONT, display: "flex", background: T.page, position: "relative" }}>
      <style>{`
        @keyframes somipAuthSpin { to { transform: rotate(360deg); } }
        .somip-auth-left { flex: 1 1 480px; display: flex; flex-direction: column; align-items: center; justify-content: center; padding: 32px 24px; }
        .somip-auth-right { flex: 1 1 52%; position: relative; overflow: hidden; margin: 18px 18px 18px 0; border-radius: 8px; }
        .somip-auth-mobile-tagline { display: none; }
        @media (max-width: 860px) {
          .somip-auth-root { flex-direction: column; }
          .somip-auth-right { order: -1; flex: 0 0 200px !important; height: 200px; margin: 0 !important; border-radius: 0 !important; }
          .somip-auth-right .somip-auth-caption { padding: 16px 20px !important; }
          .somip-auth-right .somip-auth-caption > div:first-child { font-size: 17px !important; }
          .somip-auth-left { flex: 1 1 auto; justify-content: flex-start; padding: 22px 16px; }
        }
      `}</style>

      {onToggleTheme && (
        <button type="button" onClick={onToggleTheme} data-testid="theme-toggle-login" title={mode === "light" ? "Passer en mode sombre" : "Passer en mode clair"} aria-label="Basculer entre mode clair et mode sombre"
          style={{ position: "absolute", top: 14, right: 14, zIndex: 5, width: 38, height: 38, borderRadius: 6, border: `1px solid ${T.line}`, background: T.card, color: T.link, cursor: "pointer", display: "flex", alignItems: "center", justifyContent: "center" }}>
          {mode === "light" ? <Moon size={17} /> : <Sun size={17} />}
        </button>
      )}
      <div className="somip-auth-left">
        <div style={{ position: "relative", overflow: "hidden", width: "100%", maxWidth: 380, background: T.card, border: `1px solid ${T.line}`, borderRadius: 8, padding: "46px 32px 32px" }}>
          <div style={{ position: "absolute", top: 0, left: 0, right: 0, background: "repeating-linear-gradient(135deg, #F2C200 0 10px, #111 10px 20px)", height: 7 }} />

          <div style={{ textAlign: "center", marginBottom: 26 }}>
            {logoUrl ? (
              <img src={logoUrl} alt="Logo SOMIP" style={{ width: "min(170px, 100%)", height: "auto", objectFit: "contain", margin: "0 auto", display: "block", background: "#fff", padding: 10, borderRadius: 8, boxSizing: "content-box" }} />
            ) : (
              <div style={{ width: 72, height: 72, borderRadius: 8, background: RED, margin: "0 auto", display: "flex", alignItems: "center", justifyContent: "center" }}>
                <Fuel size={32} color={ACCENT_INK} />
              </div>
            )}
            
          </div>

          <h1 style={{ fontSize: 24, fontWeight: 800, color: T.ink, textAlign: "center", margin: "0 0 4px" }}>Bienvenue</h1>
          <div style={{ fontSize: 13, color: T.sub, textAlign: "center", marginBottom: 28 }}>Connectez-vous à SOMIP Stock</div>

          <div style={inputWrap}>
            <Mail size={17} style={inputIcon} />
            <input
              type="email" value={email} onChange={(e) => setEmail(e.target.value)} onKeyDown={onKeyDown}
              onFocus={() => setEmailFocus(true)} onBlur={() => setEmailFocus(false)}
              placeholder="E-mail ou identifiant" autoComplete="username"
              style={{ ...inputBase, ...(emailFocus ? inputFocus : null) }}
            />
          </div>

          <div style={inputWrap}>
            <Lock size={17} style={inputIcon} />
            <input
              type={showPassword ? "text" : "password"} value={password} onChange={(e) => setPassword(e.target.value)} onKeyDown={onKeyDown}
              onFocus={() => setPasswordFocus(true)} onBlur={() => setPasswordFocus(false)}
              placeholder="Mot de passe" autoComplete="current-password"
              style={{ ...inputBase, paddingRight: 44, ...(passwordFocus ? inputFocus : null) }}
            />
            <button
              type="button" onClick={() => setShowPassword((v) => !v)}
              title={showPassword ? "Masquer le mot de passe" : "Afficher le mot de passe"}
              style={{ position: "absolute", right: 6, top: "50%", transform: "translateY(-50%)", width: 34, height: 34, border: "none", background: "transparent", cursor: "pointer", color: T.sub, display: "flex", alignItems: "center", justifyContent: "center", borderRadius: 6 }}
            >
              {showPassword ? <EyeOff size={17} /> : <Eye size={17} />}
            </button>
          </div>

          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", margin: "2px 0 22px" }}>
            <label style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 12.5, color: T.sub, cursor: "pointer" }}>
              <input type="checkbox" checked={rememberMe} onChange={(e) => setRememberMe(e.target.checked)} style={{ width: 14, height: 14, cursor: "pointer" }} />
              Se souvenir de moi
            </label>
            <button
              type="button" onClick={forgotPassword} disabled={resetBusy}
              style={{ border: "none", background: "transparent", cursor: "pointer", fontSize: 12.5, color: T.link, fontWeight: 700, padding: 0 }}
            >
              Mot de passe oublié ?
            </button>
          </div>

          {error && <p style={{ color: T.err, fontSize: 12.5, margin: "-10px 0 16px", lineHeight: 1.4 }}>{error}</p>}
          {info && <p style={{ color: T.ok, fontSize: 12.5, margin: "-10px 0 16px", lineHeight: 1.4 }}>{info}</p>}

          <button
            onClick={submit} disabled={busy}
            onMouseEnter={() => setBtnHover(true)} onMouseLeave={() => setBtnHover(false)}
            style={{
              width: "100%", height: 52, borderRadius: 6, border: "none", cursor: busy ? "default" : "pointer",
              background: btnHover && !busy ? RED_HOVER : RED, color: ACCENT_INK, fontSize: 15.5, fontWeight: 800,
              display: "flex", alignItems: "center", justifyContent: "center", gap: 8,
              opacity: busy ? 0.85 : 1, transition: "background .15s ease", fontFamily: SYS_FONT,
            }}
          >
            {busy ? (
              <svg width="16" height="16" viewBox="0 0 24 24" style={{ animation: "somipAuthSpin .8s linear infinite" }}>
                <circle cx="12" cy="12" r="9" stroke="rgba(17,24,39,0.3)" strokeWidth="3" fill="none" />
                <path d="M21 12a9 9 0 0 0-9-9" stroke="#111827" strokeWidth="3" fill="none" strokeLinecap="round" />
              </svg>
            ) : null}
            {busy ? "Connexion…" : "Se connecter"}
          </button>

          <p style={{ marginTop: 18, fontSize: 11.5, color: T.sub, textAlign: "center" }}>
            Besoin d'un accès ? Contacte un Superviseur.
          </p>
        </div>

        <p style={{ marginTop: 22, fontSize: 10.5, color: T.sub, textAlign: "center" }}>© 2026 SOMIP</p>
      </div>

      <div className="somip-auth-right" style={{
        background: bgUrl
          ? `url("${bgUrl}") center/cover no-repeat`
          : `linear-gradient(155deg, #16293F 0%, #07111D 100%)`,
      }}>
        <div style={{ position: "absolute", inset: 0, background: "linear-gradient(0deg, rgba(10,16,24,0.82) 0%, rgba(10,16,24,0.15) 45%, rgba(10,16,24,0) 65%)" }} />
        <div style={{ position: "absolute", top: 0, left: 0, right: 0, background: "repeating-linear-gradient(135deg, #F2C200 0 10px, #111 10px 20px)", height: 7 }} />
        <div className="somip-auth-caption" style={{ position: "absolute", left: 0, right: 0, bottom: 0, padding: "40px 44px" }}>
          <div style={{ fontSize: 24, fontWeight: 800, color: "#fff", lineHeight: 1.3 }}>SOMIP SARL — La technologie des fluides</div>
          <div style={{ fontSize: 14, color: "rgba(255,255,255,0.88)", marginTop: 8 }}>Gestion du stock de gasoil — Zone Sud-Est, Gabon</div>
          <div style={{ fontSize: 12, color: "rgba(255,255,255,0.65)", marginTop: 14 }}>Représentée par Ernest MAYENI</div>
        </div>
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* App                                                                   */
/* ------------------------------------------------------------------ */
export default function App() {
  const [authLoading, setAuthLoading] = useState(true);
  // Mode d'affichage (clair / sombre), mémorisé sur cet appareil. À l'impression, on passe
  // temporairement en clair pour que les pages imprimées restent lisibles sur papier.
  const [theme, setTheme] = useState(() => { try { return localStorage.getItem("somip_theme") === "light" ? "light" : "dark"; } catch (e) { return "dark"; } });
  const [printing, setPrinting] = useState(false);
  const toggleTheme = () => setTheme((t) => { const n = t === "light" ? "dark" : "light"; try { localStorage.setItem("somip_theme", n); } catch (e) { /* stockage indisponible : le choix reste valable pour la session */ } return n; });
  const mode = printing ? "light" : theme;
  applyMode(mode);
  useEffect(() => {
    const before = () => flushSync(() => setPrinting(true));
    const after = () => setPrinting(false);
    window.addEventListener("beforeprint", before);
    window.addEventListener("afterprint", after);
    return () => { window.removeEventListener("beforeprint", before); window.removeEventListener("afterprint", after); };
  }, []);
  const [session, setSession] = useState(null);
  const [profile, setProfile] = useState(null);
  const [isOfflineStart, setIsOfflineStart] = useState(false);
  const [offlineReason, setOfflineReason] = useState("");        // cause du dernier passage en mode cache (affichée dans le badge)
  const [showOfflineDetail, setShowOfflineDetail] = useState(false);

  const [loading, setLoading] = useState(true);
  const [loadError, setLoadError] = useState(null);
  const [retryKey, setRetryKey] = useState(0);
  const [sites, setSites] = useState([]);
  const [movements, setMovements] = useState([]);
  const [offlineQueueCount, setOfflineQueueCount] = useState(() => readOfflineQueue().length);
  const [inventaires, setInventaires] = useState([]);
  const [productStocks, setProductStocks] = useState([]);
  // Sites TEMPORAIRES (hors réseau) : visibles seulement dans Sites, Saisie journalière et Tableau de bord d'un site.
  // Toutes les autres pages (totaux réseau, rapports, bilans, synthèses, accueil...) ne les voient pas : sitesR / movementsR / inventairesR.
  const tempSiteIds = useMemo(() => new Set(sites.filter((s) => s.temporaire).map((s) => s.id)), [sites]);
  const sitesR = useMemo(() => (tempSiteIds.size ? sites.filter((s) => !tempSiteIds.has(s.id)) : sites), [sites, tempSiteIds]);
  // Produit « Petro » (Gare Traction, mêmes cuves) : exclu de l'Exposition, des bilans matières, des tableaux de bord et des totaux.
  // Les mouvements Petro n'existent que dans la Saisie journalière (suivi Petro / Total). Les jauges (inventaires) sont ramenées au stock « hors Petro ».
  const movementsPetro = useMemo(() => movements.filter((m) => m.origine === "petro"), [movements]);
  const movementsR = useMemo(() => ((tempSiteIds.size || movementsPetro.length) ? movements.filter((m) => m.origine !== "petro" && !tempSiteIds.has(m.siteId) && !tempSiteIds.has(m.camion) && !tempSiteIds.has(m.relatedSiteId)) : movements), [movements, tempSiteIds, movementsPetro]);
  const inventairesR = useMemo(() => {
    const base = tempSiteIds.size ? inventaires.filter((i) => !tempSiteIds.has(i.siteId)) : inventaires;
    if (!movementsPetro.length) return base;
    const petroAu = (siteId, date) => movementsPetro.filter((m) => m.siteId === siteId && m.date <= date).reduce((a, m) => a + (m.type === "reception" ? 1 : (m.type === "sortie" || m.type === "sortie_camion") ? -1 : 0) * (Number(m.quantity) || 0), 0);
    const sitesPetro = new Set(movementsPetro.map((m) => m.siteId));
    return base.map((i) => {
      if (!sitesPetro.has(i.siteId) || (i.product || "gasoil") !== "gasoil") return i;
      const pe = petroAu(i.siteId, i.date);
      if (!pe) return i;
      const k = i.vcf !== undefined && i.vcf !== null ? Number(i.vcf) : 1;
      return { ...i, stockPhysique: i.stockPhysique - pe, stockPhysique15: i.stockPhysique15 !== undefined ? i.stockPhysique15 - pe * k : i.stockPhysique15, stockPhysiqueUsed: i.stockPhysiqueUsed !== undefined ? i.stockPhysiqueUsed - pe * (i.basisEcart === "15" || i.basisEcart === "15C" ? k : 1) : i.stockPhysiqueUsed };
    });
  }, [inventaires, tempSiteIds, movementsPetro]);
  const [siteMeters, setSiteMeters] = useState([]);
  // Textes de la présentation du bilan : chargés à la demande (Superviseur, page Bilans matières), table à part.
  const [bilanPresentations, setBilanPresentations] = useState([]);
  const [bilanPresStatus, setBilanPresStatus] = useState("idle"); // idle | loading | ready | unavailable | error
  const [inventairesOfficiels, setInventairesOfficiels] = useState([]);
  const [siteTanks, setSiteTanks] = useState([]);
  const [siteDepotageMeters, setSiteDepotageMeters] = useState([]);
  const [siteEngins, setSiteEngins] = useState([]);
  const [enginEntries, setEnginEntries] = useState([]);
  const [truckAssignments, setTruckAssignments] = useState([]);
  const [profiles, setProfiles] = useState([]);
  const [audit, setAudit] = useState([]);
  const [settings, setSettings] = useState(SETTINGS_SEED);
  const [view, setView] = useState(() => { try { return (!adresseAvecJeton() && vueDuChemin(window.location.pathname)) || "dashboard"; } catch (e) { return "dashboard"; } });
  const [mobileNavOpen, setMobileNavOpen] = useState(false);
  const [sidebarCollapsed, setSidebarCollapsed] = useState(false);
  const [siteDashId, setSiteDashId] = useState("");
  const [lubDashSiteId, setLubDashSiteId] = useState("");
  const [notice, setNotice] = useState(null);
  const [noticeType, setNoticeType] = useState("success");
  const [syncStatus, setSyncStatus] = useState(SUPABASE_CONFIGURED ? "ok" : "unavailable");
  const [lastSync, setLastSync] = useState(null);
  const noticeTimer = useRef(null);

  const flash = (msg, type = "success") => {
    clearTimeout(noticeTimer.current);
    setNotice(msg);
    setNoticeType(type);
    if (type !== "error") {
      noticeTimer.current = setTimeout(() => setNotice(null), 3000);
    }
  };

  /* ---- authentification ---- */
  useEffect(() => {
    if (!SUPABASE_CONFIGURED) { setAuthLoading(false); return; }
    const fallbackOrNull = () => {
      // Pas de session valide (jeton expiré sans pouvoir être renouvelé) — pour n'importe quelle
      // raison : vraie coupure réseau, OU Supabase qui refuse temporairement de répondre (comme
      // lors d'un blocage de quota, HTTP 402). Dans les deux cas, une reconnexion par mot de
      // passe est de toute façon impossible tant que Supabase ne répond pas. Si une identité a
      // déjà été connectée avec succès sur cet appareil et ne s'est pas explicitement déconnectée
      // depuis (la déconnexion efface ce pointeur, voir signOut), on continue avec elle plutôt
      // que de bloquer sur un écran de connexion qui ne peut pas aboutir.
      const last = readLastUserPointer();
      if (last?.userId) return { user: { id: last.userId, email: last.email }, access_token: last.accessToken || "", isOfflineFallback: true };
      return null;
    };
    // Hors-ligne dès le départ (mode avion...) : inutile d'attendre getSession(), qui peut
    // rester bloquée longtemps à tenter de joindre le serveur pour rafraîchir le jeton. On va
    // directement au secours local.
    if (!navigator.onLine) {
      setOfflineReason("pas de réseau au démarrage (le navigateur se déclare hors ligne)");
      setSession(fallbackOrNull());
      setAuthLoading(false);
    } else {
      const timeout = new Promise((resolve) => setTimeout(() => resolve({ data: { session: undefined } }), 6000));
      Promise.race([supabase.auth.getSession(), timeout]).then(({ data }) => {
        if (data.session) {
          setSession(data.session);
          writeLastUserPointer({ userId: data.session.user.id, email: data.session.user.email, accessToken: data.session.access_token });
        } else if (data.session === undefined) {
          // Délai dépassé (ni succès ni échec net) : on retente le secours local au cas où.
          setOfflineReason("ouverture de session sans réponse après 6 s (la base est lente ou injoignable)");
          setSession(fallbackOrNull());
        } else {
          setOfflineReason("aucune session valide : jeton expiré ou refusé par le serveur");
          setSession(fallbackOrNull());
        }
        setAuthLoading(false);
      });
    }
    const { data: listener } = supabase.auth.onAuthStateChange((_event, s) => {
      if (s) {
        setSession(s);
        writeLastUserPointer({ userId: s.user.id, email: s.user.email, accessToken: s.access_token });
      } else {
        setOfflineReason(`session fermée par le serveur (événement « ${_event} ») : jeton invalide ou refusé`);
        setSession(fallbackOrNull());
      }
    });
    return () => listener.subscription.unsubscribe();
  }, []);

  // Récupération automatique : si on est passé en « session de secours » (jeton non renouvelé) alors que le
  // réseau est là, on réessaie d'obtenir une vraie session toutes les 20 s et au retour sur la fenêtre — sans
  // attendre un rechargement de la page. Dès qu'elle revient, l'appli recharge ses données et le badge disparaît.
  useEffect(() => {
    if (!SUPABASE_CONFIGURED || !session?.isOfflineFallback) return undefined;
    let arret = false;
    const reessayer = async () => {
      if (arret || !navigator.onLine) return;
      try {
        const { data } = await supabase.auth.getSession();
        if (!arret && data?.session) {
          writeLastUserPointer({ userId: data.session.user.id, email: data.session.user.email, accessToken: data.session.access_token });
          setOfflineReason("");
          setSession(data.session);
        }
      } catch (e) { /* on réessaiera au prochain passage */ }
    };
    const id = setInterval(reessayer, 20000);
    const auRetour = () => { if (document.visibilityState === "visible") reessayer(); };
    window.addEventListener("focus", reessayer);
    document.addEventListener("visibilitychange", auRetour);
    return () => { arret = true; clearInterval(id); window.removeEventListener("focus", reessayer); document.removeEventListener("visibilitychange", auRetour); };
  }, [session]);

  useEffect(() => {
    if (!session) { setProfile(null); return; }
    let cancelled = false;
    (async () => {
      // Identité de secours déjà signalée hors-ligne (jeton expiré, pas de réseau pour le
      // renouveler) : inutile d'attendre un appel réseau voué à l'échec, on va direct au cache.
      if (session.isOfflineFallback) {
        const cached = readAppCache(session.user.id);
        if (cached?.profile) {
          setProfile(cached.profile);
          setOfflineReason((r) => r || "session de secours : le jeton de connexion n'a pas pu être renouvelé");
          setIsOfflineStart(true);
          return;
        }
        setLoadError("Le jeton de connexion a expiré et aucune donnée hors-ligne n'est disponible pour ce compte sur cet appareil. Reconnecte-toi dès que le réseau est disponible.");
        setLoading(false);
        return;
      }
      try {
        const timeout = (ms) => new Promise((_, reject) => setTimeout(() => reject(new Error("Délai dépassé lors du chargement du profil (le serveur ne répond pas).")), ms));
        const fetchProfile = supabase.from("profiles").select("*").eq("id", session.user.id).maybeSingle();
        const { data, error } = await Promise.race([fetchProfile, timeout(15000)]);
        if (cancelled) return;
        if (error) throw error;
        if (!data) {
          setLoadError("Aucun profil trouvé pour ce compte. Contacte un Superviseur pour vérifier ta fiche dans la table 'profiles'.");
          setLoading(false);
          return;
        }
        if (data.active === false) {
          await supabase.auth.signOut();
          setLoadError("Ce compte a été désactivé par un Superviseur. Contacte-le si tu penses qu'il s'agit d'une erreur.");
          setLoading(false);
          return;
        }
        const p = rowToProfile(data);
        setProfile(p);
        // Garde ce profil en cache pour cet appareil : permet de démarrer même sans réseau
        // du tout (pas seulement une coupure en cours de session).
        const cached = readAppCache(session.user.id) || {};
        writeAppCache(session.user.id, { ...cached, profile: p });
      } catch (e) {
        if (cancelled) return;
        if (isNetworkError(e)) {
          const cached = readAppCache(session.user.id);
          if (cached?.profile) {
            setProfile(cached.profile);
            setOfflineReason(`chargement du profil : ${explainOfflineCause(e)}`);
            setIsOfflineStart(true);
            return;
          }
        }
        setLoadError(e?.message || "Erreur lors du chargement du profil.");
        setLoading(false);
      }
    })();
    return () => { cancelled = true; };
  }, [session]);

  const currentUserName = profile?.name || session?.user?.email || "Utilisateur";
  const currentRole = profile?.role || "lecture";
  const perms = permsFor(currentRole);
  useEffect(() => {
    if (view !== "doc_bilan_sap" || !perms.canManage || bilanPresStatus !== "idle") return;
    setBilanPresStatus("loading");
    fetchTable("bilan_presentations", rowToBilanPresentation, null, false, COLS_BILAN_PRESENTATIONS)
      .then((rows) => { setBilanPresentations(rows); setBilanPresStatus("ready"); })
      // « unavailable » = table pas encore créée (script SQL non exécuté) ; « error » = chargement impossible (connexion…).
      // Dans les deux cas la présentation reste générable, mais l'enregistrement est interdit : un panneau resté vide par
      // erreur pourrait sinon écraser des textes déjà enregistrés.
      .catch((e) => setBilanPresStatus(/bilan_presentations|schema cache|does not exist|42P01|PGRST205/i.test(`${e?.message || ""} ${e?.code || ""}`) ? "unavailable" : "error"));
  }, [view, perms.canManage, bilanPresStatus]);
  const isAdmin = currentRole === "superviseur" && !!profile?.isAdmin;
  // Un opérateur ou chauffeur avec un/des site(s) attribué(s) est limité à une vue simplifiée,
  // centrée sur son propre site — le Superviseur et les comptes sans site attribué gardent
  // l'accès complet, sans changement.
  const isSiteRestricted = (currentRole === "operateur" || currentRole === "chauffeur") && (profile?.assignedSiteIds || []).length > 0;
  // Efface aussi la "dernière identité connue" de cet appareil : une déconnexion volontaire doit
  // toujours ramener à l'écran de connexion, jamais être contournée plus tard par le secours
  // hors-ligne/blocage (voir fallbackOrNull plus haut) — sinon quelqu'un qui se déconnecte
  // explicitement (ex. appareil partagé) pourrait se retrouver reconnecté automatiquement.
  const signOut = () => { clearLastUserPointer(); return supabase.auth.signOut(); };

  /* ---- chargement initial des données (une fois connecté) ---- */
  useEffect(() => {
    if (!session || !profile) return;
    let cancelled = false;
    (async () => {
      // Identité de secours déjà signalée hors-ligne : inutile d'attendre un appel réseau voué
      // à l'échec, on charge directement le dernier instantané connu sur cet appareil.
      if (session.isOfflineFallback) {
        const cached = readAppCache(session.user.id);
        if (cached && cached.sitesData) {
          setSites(cached.sitesData);
          setMovements(cached.movementsData || []);
          setInventaires(cached.inventairesData || []);
          serverWatermarkRef.current = { movements: maxCreatedAt(cached.movementsData || []), inventaires: maxCreatedAt(cached.inventairesData || []), margin: 86400000 };
          setProfiles(cached.profilesData || []);
          setAudit(cached.auditData || []);
          setProductStocks(cached.productStocksData || []);
          setTruckAssignments(cached.assignmentsData || []);
          setSiteMeters(cached.siteMetersData || []);
          setInventairesOfficiels(cached.invOffData || []);
          setSiteTanks(cached.siteTanksData || []);
          setSiteDepotageMeters(cached.siteDepotageMetersData || []);
          setSiteEngins(cached.siteEnginsData || []);
          setEnginEntries(cached.enginEntriesData || []);
          setSettings(rowToSettings(cached.settingsRow));
          setLoadError(null);
          setLoading(false);
          setIsOfflineStart(true);
        } else {
          setLoadError("Aucune donnée hors-ligne disponible pour ce compte sur cet appareil.");
          setLoading(false);
        }
        return;
      }
      const tLoad0 = Date.now();
      try {
        const timeout = (ms) => new Promise((_, reject) => setTimeout(() => reject(new Error("Délai dépassé (le serveur ne répond pas)")), ms));
        // Chaque table est chargée indépendamment : si l'une d'elles échoue (ex. une colonne
        // manquante après une mise à jour incomplète de la base), elle revient simplement vide,
        // SANS empêcher les 13 autres de se charger normalement. Avant cette protection, une
        // seule table en échec bloquait l'application entière pour tout le monde — exactement ce
        // qui s'est produit avec la colonne "reception_ambiant" manquante sur bilan_matieres.
        const durees = {};
        const loadTableSafe = async (promise, label) => {
          const t0 = Date.now();
          try { const r = await promise; durees[label] = Date.now() - t0; return r; }
          catch (e) {
            durees[label] = Date.now() - t0;
            // Une coupure, un délai ou un quota dépassé (402) n'est PAS un problème de structure (colonne manquante) : on ne le
            // masque pas. Sinon l'appli démarrerait avec des tables VIDES et écraserait le cache local avec ce vide. On laisse
            // remonter l'erreur : le chargement bascule alors proprement sur les données en cache, avec la cause dans le badge.
            if (isNetworkError(e)) throw e;
            // Mouvements / inventaires : en cas d'échec ponctuel (serveur surchargé…), on reprend la DERNIÈRE copie complète gardée en cache
            // plutôt qu'une liste vide (sinon réceptions, ventes et stocks paraissent à 0 pour tous les sites jusqu'au rechargement).
            try {
              const cle = label === "movements" ? "movementsData" : label === "inventaires" ? "inventairesData" : null;
              const c = cle ? readAppCache(session.user.id) : null;
              if (cle && c && Array.isArray(c[cle]) && c[cle].length) { console.error(`Échec du chargement de "${label}" — copie en cache utilisée :`, e); return c[cle]; }
            } catch (e2) { /* pas de cache exploitable */ }
            console.error(`Échec du chargement de "${label}" — cette table reviendra vide :`, e); return [];
          }
        };
        const load = (async () => {
          const [sitesData, movementsData, inventairesData, profilesData, auditData, productStocksData, assignmentsData, siteMetersData, invOffData, siteTanksData, siteDepotageMetersData, siteEnginsData, enginEntriesData] = await Promise.all([
            loadTableSafe(avecColsSites((cols) => fetchTable("sites", rowToSite, null, false, cols)), "sites"),
            loadTableSafe(avecReessai(() => avecColsMovements((cols) => fetchTable("movements", rowToMovement, "date", true, cols))), "movements"),
            loadTableSafe(avecReessai(() => fetchTable("inventaires", rowToInventaire, "date", true, COLS_INVENTAIRES)), "inventaires"),
            loadTableSafe(fetchTable("profiles", rowToProfile, null, false, COLS_PROFILES), "profiles"),
            loadTableSafe(fetchTable("audit", rowToAudit, "ts", false, COLS_AUDIT), "audit"),
            loadTableSafe(fetchTable("product_stocks", rowToProductStock, null, false, COLS_PRODUCT_STOCKS), "product_stocks"),
            loadTableSafe(fetchTable("truck_assignments", rowToAssignment, "start_date", true, COLS_TRUCK_ASSIGNMENTS), "truck_assignments"),
            loadTableSafe(fetchTable("site_meters", rowToSiteMeter, "name", true, COLS_SITE_METERS), "site_meters"),
                loadTableSafe(fetchTable("inventaires_officiels", rowToInventaireOfficiel, "date", true, COLS_INVENTAIRES_OFFICIELS), "inventaires_officiels"),
            loadTableSafe(fetchTable("site_tanks", rowToSiteTank, "name", true, COLS_SITE_TANKS), "site_tanks"),
            loadTableSafe(fetchTable("site_depotage_meters", rowToSiteDepotageMeter, "name", true, COLS_SITE_DEPOTAGE_METERS), "site_depotage_meters"),
            loadTableSafe(fetchTable("site_engins", rowToSiteEngin, "name", true, COLS_SITE_ENGINS), "site_engins"),
            loadTableSafe(fetchTable("engin_entries", rowToEnginEntry, "date", true, COLS_ENGIN_ENTRIES), "engin_entries"),
          ]);
          let settingsRow = null;
          try {
            const res = await supabase.from("settings").select("*").eq("id", 1).maybeSingle();
            settingsRow = res.data;
          } catch (e) { /* réglages optionnels : on garde la valeur par défaut si ça échoue */ }
          return { sitesData, movementsData, inventairesData, profilesData, auditData, productStocksData, assignmentsData, siteMetersData, invOffData, siteTanksData, siteDepotageMetersData, siteEnginsData, enginEntriesData, settingsRow };
        })();
        const result = await Promise.race([load, timeout(15000)]);
        if (cancelled) return;
        setSites(result.sitesData);
        setMovements(result.movementsData);
        setInventaires(result.inventairesData);
        serverWatermarkRef.current = { movements: maxCreatedAt(result.movementsData), inventaires: maxCreatedAt(result.inventairesData), margin: 600000 };
        setProfiles(result.profilesData);
        setAudit(result.auditData);
        setProductStocks(result.productStocksData);
        setTruckAssignments(result.assignmentsData);
        setSiteMeters(result.siteMetersData);
        setInventairesOfficiels(result.invOffData);
        setSiteTanks(result.siteTanksData);
        setSiteDepotageMeters(result.siteDepotageMetersData);
        setSiteEngins(result.siteEnginsData);
        setEnginEntries(result.enginEntriesData);
        setSettings(rowToSettings(result.settingsRow));
        setLastSync(new Date());
        setLoadError(null);
        setLoading(false);
        setIsOfflineStart(false);
        setOfflineReason("");
        // Mesure du chargement complet (diagnostic : affichée si le badge « Hors-connexion » apparaît plus tard)
        try {
          const plus = Object.entries(durees).sort((a, b) => b[1] - a[1])[0];
          const diag = { at: new Date().toISOString(), totalMs: Date.now() - tLoad0, plusLent: plus ? plus[0] : null, plusLentMs: plus ? plus[1] : 0 };
          localStorage.setItem("somip_startup_diag", JSON.stringify(diag));
          console.info(`[SOMIP] chargement complet en ${(diag.totalMs / 1000).toFixed(1)} s (le plus lent : ${diag.plusLent} ${diag.plusLentMs} ms)`, durees);
        } catch (e) { /* diagnostic facultatif */ }
        // Snapshot complet en cache local : permet de rouvrir l'appli et saisir même sans
        // AUCUN réseau au démarrage (pas seulement une coupure en cours de session).
        const cached = readAppCache(session.user.id) || {};
        writeAppCache(session.user.id, { ...cached, ...result, cachedAt: new Date().toISOString() });
      } catch (e) {
        if (cancelled) return;
        if (isNetworkError(e)) {
          const cached = readAppCache(session.user.id);
          if (cached && cached.sitesData) {
            setOfflineReason(`chargement des données : ${explainOfflineCause(e)} (au bout de ${((Date.now() - tLoad0) / 1000).toFixed(1)} s)`);
            setSites(cached.sitesData);
            setMovements(cached.movementsData || []);
            setInventaires(cached.inventairesData || []);
            serverWatermarkRef.current = { movements: maxCreatedAt(cached.movementsData || []), inventaires: maxCreatedAt(cached.inventairesData || []), margin: 86400000 };
            setProfiles(cached.profilesData || []);
            setAudit(cached.auditData || []);
            setProductStocks(cached.productStocksData || []);
            setTruckAssignments(cached.assignmentsData || []);
            setSiteMeters(cached.siteMetersData || []);
            setInventairesOfficiels(cached.invOffData || []);
            setSiteTanks(cached.siteTanksData || []);
            setSiteDepotageMeters(cached.siteDepotageMetersData || []);
            setSiteEngins(cached.siteEnginsData || []);
            setEnginEntries(cached.enginEntriesData || []);
            setSettings(rowToSettings(cached.settingsRow));
            setLoadError(null);
            setLoading(false);
            setIsOfflineStart(true);
            flash(`Pas de connexion — données du ${new Date(cached.cachedAt).toLocaleString("fr-FR")} (dernière fois en ligne). La saisie reste possible, elle sera synchronisée au retour du réseau.`);
            return;
          }
        }
        setLoadError(e?.message || "Erreur de chargement inconnue.");
        setLoading(false);
      }
    })();
    return () => { cancelled = true; };
  }, [session, profile, retryKey]);

  /* ---- synchronisation périodique : voir les changements des autres utilisateurs ----
     Volontairement scindée en deux vitesses pour limiter la consommation Supabase (egress et
     logs) : les données qui changent souvent (mouvements, inventaires) sont revérifiées
     fréquemment, le reste (sites, comptes, réglages...) beaucoup plus rarement, puisque ça
     bouge très peu en cours de journée. */
  const heartbeatRef = useRef(0);
  // Heure du dernier rechargement réussi (rapide / lent). Sert à ne recharger au retour dans
  // l'application que si les données sont réellement périmées, au lieu de tout retélécharger à
  // chaque déverrouillage de téléphone ou changement d'onglet.
  const syncStampsRef = useRef({ fast: 0, slow: 0 });
  // Plus récente création connue côté serveur (ms), par table — point de départ du filet qui
  // rattrape les saisies tardives. "margin" : recul de sécurité (10 min ; 24 h si le point de
  // départ vient du cache de l'appareil plutôt que d'un chargement frais).
  const serverWatermarkRef = useRef({ movements: 0, inventaires: 0, margin: 600000 });
  useEffect(() => {
    if (loading || !session || !profile) return;
    // Les données viennent d'être chargées en entier : c'est le point de départ de la "fraîcheur".
    if (!syncStampsRef.current.fast) syncStampsRef.current = { fast: Date.now(), slow: Date.now() };

    const fastTick = async () => {
      if (!navigator.onLine) return;
      // Onglet en arrière-plan ou téléphone verrouillé : aucune utilité de recharger quoi que ce
      // soit, personne ne regarde l'écran. Le minuteur continue de "sonner" toutes les 5 minutes,
      // sans coût réel, mais ne déclenche plus aucun rechargement tant que ça reste invisible.
      if (document.visibilityState !== "visible") return;
      try {
        await flushOfflineQueue();
        // Seuls les 7 derniers jours sont retéléchargés et remplacés ici (ajouts, corrections et
        // suppressions récents) — l'historique plus ancien, chargé une fois à la connexion, reste
        // en mémoire tel quel. En plus, un filet récupère les lignes CRÉÉES depuis le dernier
        // rechargement quelle que soit leur date : une journée saisie en retard par un collègue
        // apparaît donc aussi, sans retélécharger 30 jours d'historique à chaque fois.
        const recentCutoff = new Date(Date.now() - 7 * 24 * 60 * 60 * 1000).toISOString().slice(0, 10);
        const wm = serverWatermarkRef.current;
        const [mRecent, iRecent, eeRecent, mNew, iNew] = await Promise.all([
          avecColsMovements((cols) => fetchRecent("movements", rowToMovement, cols, recentCutoff)),
          fetchRecent("inventaires", rowToInventaire, COLS_INVENTAIRES, recentCutoff),
          fetchRecent("engin_entries", rowToEnginEntry, COLS_ENGIN_ENTRIES, recentCutoff),
          wm.movements ? avecColsMovements((cols) => fetchCreatedSince("movements", rowToMovement, cols, wm.movements - wm.margin)) : [],
          wm.inventaires ? fetchCreatedSince("inventaires", rowToInventaire, COLS_INVENTAIRES, wm.inventaires - wm.margin) : [],
        ]);
        let mergedMovements, mergedInventaires, mergedEnginEntries;
        setMovements((prev) => (mergedMovements = mergeById(mergeRecentWindow(prev, mRecent, recentCutoff), mNew)));
        setInventaires((prev) => (mergedInventaires = mergeById(mergeRecentWindow(prev, iRecent, recentCutoff), iNew)));
        serverWatermarkRef.current = {
          movements: Math.max(wm.movements, maxCreatedAt(mRecent), maxCreatedAt(mNew)),
          inventaires: Math.max(wm.inventaires, maxCreatedAt(iRecent), maxCreatedAt(iNew)),
          margin: 600000,
        };
        setEnginEntries((prev) => (mergedEnginEntries = mergeRecentWindow(prev, eeRecent, recentCutoff)));
        syncStampsRef.current.fast = Date.now();
        setLastSync(new Date());
        setIsOfflineStart(false);
        if (session?.user?.id) {
          const cached = readAppCache(session.user.id) || {};
          writeAppCache(session.user.id, { ...cached, movementsData: mergedMovements, inventairesData: mergedInventaires, enginEntriesData: mergedEnginEntries, cachedAt: new Date().toISOString() });
        }
        // Présence en ligne : met à jour la dernière activité connue, au plus toutes les 30s.
        const now = Date.now();
        if (now - heartbeatRef.current > 30000) {
          heartbeatRef.current = now;
          supabase.from("profiles").update({ last_seen_at: new Date().toISOString() }).eq("id", session.user.id);
        }
      } catch (e) {
        // Toujours hors-ligne (ou coupure passagère) : on retentera au prochain tick, sans
        // bloquer l'utilisateur — la saisie continue de fonctionner sur les données en cache.
      }
    };

    const slowTick = async () => {
      if (!navigator.onLine) return;
      if (document.visibilityState !== "visible") return;
      try {
        // "audit" (l'Historique) n'est retiré de cette boucle : c'est un journal qui ne fait que
        // grossir, consulté par le Superviseur seul, rarement — pas besoin de le recharger en
        // entier toutes les 2 minutes pour tout le monde. Il est rechargé séparément, seulement
        // à l'ouverture de la page Historique (voir plus bas, à l'affichage de la page).
        // Chaque table est indépendante : si l'une échoue, on NE L'ÉCRASE PAS avec un tableau
        // vide (contrairement à "remplacer en entier" comme avant) — on garde simplement ce qui
        // était déjà en mémoire pour cette table précise, et les autres continuent de se mettre à
        // jour normalement. Un problème isolé sur une seule table ne doit plus jamais effacer ses
        // propres données ni empêcher le reste de l'application de rester à jour.
        // "captured" retient la valeur fraîche de chaque table qui a réussi, pour l'écriture du
        // cache juste en dessous — une table en échec garde sa précédente valeur en cache (via
        // "cached.xxxData ?? ..." plus bas), au lieu d'être écrasée par du vide.
        const captured = {};
        const tryUpdate = async (promise, setter, label) => {
          try { const v = await promise; setter(v); captured[label] = v; }
          catch (e) { console.error(`Échec du rafraîchissement de "${label}" — données existantes conservées :`, e); }
        };
        await Promise.all([
          tryUpdate(avecColsSites((cols) => fetchTable("sites", rowToSite, null, false, cols)), setSites, "sites"),
          tryUpdate(fetchTable("profiles", rowToProfile, null, false, COLS_PROFILES), setProfiles, "profiles"),
          tryUpdate(fetchTable("product_stocks", rowToProductStock, null, false, COLS_PRODUCT_STOCKS), setProductStocks, "productStocks"),
          tryUpdate(fetchTable("truck_assignments", rowToAssignment, "start_date", true, COLS_TRUCK_ASSIGNMENTS), setTruckAssignments, "assignments"),
          tryUpdate(fetchTable("site_meters", rowToSiteMeter, "name", true, COLS_SITE_METERS), setSiteMeters, "siteMeters"),
          tryUpdate(fetchTable("inventaires_officiels", rowToInventaireOfficiel, "date", true, COLS_INVENTAIRES_OFFICIELS), setInventairesOfficiels, "invOff"),
          tryUpdate(fetchTable("site_tanks", rowToSiteTank, "name", true, COLS_SITE_TANKS), setSiteTanks, "siteTanks"),
          tryUpdate(fetchTable("site_depotage_meters", rowToSiteDepotageMeter, "name", true, COLS_SITE_DEPOTAGE_METERS), setSiteDepotageMeters, "siteDepotageMeters"),
          tryUpdate(fetchTable("site_engins", rowToSiteEngin, "name", true, COLS_SITE_ENGINS), setSiteEngins, "siteEngins"),
        ]);
        const { data: se } = await supabase.from("settings").select("*").eq("id", 1).maybeSingle();
        if (se) setSettings(rowToSettings(se));
        if (Object.keys(captured).length === 9) syncStampsRef.current.slow = Date.now(); // 9 tables, toutes rechargées
        if (session?.user?.id) {
          const cached = readAppCache(session.user.id) || {};
          writeAppCache(session.user.id, {
            ...cached,
            sitesData: captured.sites ?? cached.sitesData,
            profilesData: captured.profiles ?? cached.profilesData,
            productStocksData: captured.productStocks ?? cached.productStocksData,
            assignmentsData: captured.assignments ?? cached.assignmentsData,
            siteMetersData: captured.siteMeters ?? cached.siteMetersData,
            invOffData: captured.invOff ?? cached.invOffData,
            siteTanksData: captured.siteTanks ?? cached.siteTanksData,
            siteDepotageMetersData: captured.siteDepotageMeters ?? cached.siteDepotageMetersData,
            siteEnginsData: captured.siteEngins ?? cached.siteEnginsData,
            settingsRow: se, cachedAt: new Date().toISOString(),
          });
        }
      } catch (e) {
        // Toujours hors-ligne (ou coupure passagère) : on retentera au prochain tick.
      }
    };

    // Fréquences nettement allongées (25s -> 5 min, 2 min -> 15 min) : ni la saisie ni la
    // consultation n'ont besoin d'une mise à jour à la seconde près pour un suivi de stock de
    // carburant — ce rythme reste largement suffisant pour que les saisies d'un collègue
    // apparaissent chez les autres en quelques minutes, tout en réduisant très fortement le volume
    // de données rechargées chaque jour (objectif : rester sous le quota gratuit de Supabase).
    // Les minuteurs ne rechargent plus si un rechargement vient d'avoir lieu entre-temps (par
    // exemple au retour dans l'application) : évite deux rechargements à quelques secondes
    // d'écart. Marge d'une minute pour ne jamais "rater" le passage normal.
    const fastInterval = setInterval(() => { if (Date.now() - syncStampsRef.current.fast > 240000) fastTick(); }, 300000);
    const slowInterval = setInterval(() => { if (Date.now() - syncStampsRef.current.slow > 840000) slowTick(); }, 900000);

    // Au retour (onglet qui redevient visible, téléphone déverrouillé) : on recharge UNE fois, mais
    // seulement ce qui est réellement périmé — les données courantes si elles ont plus de 2
    // minutes, les données de configuration (sites, comptes, affectations...) si elles ont plus
    // de 14 minutes. Sans cette règle, chaque déverrouillage retéléchargeait tout, même après
    // seulement quelques secondes d'absence.
    let lastVisibleRefresh = 0;
    const onVisibilityChange = () => {
      if (document.visibilityState !== "visible") return;
      const now = Date.now();
      // Petite protection : si l'onglet redevient visible plusieurs fois en quelques secondes
      // (changement rapide d'application, par exemple), on ne redéclenche pas à chaque fois.
      if (now - lastVisibleRefresh < 10000) return;
      lastVisibleRefresh = now;
      if (now - syncStampsRef.current.fast > 120000) fastTick();
      if (now - syncStampsRef.current.slow > 840000) slowTick();
    };
    document.addEventListener("visibilitychange", onVisibilityChange);

    return () => {
      clearInterval(fastInterval); clearInterval(slowInterval);
      document.removeEventListener("visibilitychange", onVisibilityChange);
    };
  }, [loading, session, profile]);

  // "audit" (Historique) n'est plus tenu à jour en continu (voir slowTick ci-dessus) — on le
  // recharge seulement au moment où le Superviseur ouvre réellement cette page.
  useEffect(() => {
    if (view === "historique" && perms.canManage) {
      fetchTable("audit", rowToAudit, "ts", false, COLS_AUDIT).then(setAudit).catch(() => {});
    }
  }, [view]); // eslint-disable-line react-hooks/exhaustive-deps

  // Vide la file d'attente hors-connexion vers Supabase, dès qu'une tentative semble possible.
  // Ce qui échoue encore (toujours hors-ligne) reste en attente pour la prochaine tentative.
  const flushingRef = useRef(false);
  const flushOfflineQueue = async () => {
    if (flushingRef.current) return;
    const q = readOfflineQueue();
    if (q.length === 0) return;
    flushingRef.current = true;
    // Après une coupure longue (plusieurs heures sur le terrain), le jeton de connexion a souvent
    // expiré (~1h de durée de vie) — sans ce renouvellement explicite, chaque tentative d'envoi
    // échoue à cause du jeton périmé, pas du réseau, et la saisie reste bloquée en attente
    // indéfiniment puisque l'erreur est traitée à tort comme "toujours hors ligne". On tente donc
    // de rafraîchir la session AVANT d'essayer d'envoyer quoi que ce soit.
    try { await supabase.auth.refreshSession(); } catch (e) { /* session déjà valide, ou réseau encore indisponible : on tente quand même l'envoi ci-dessous */ }
    const remaining = [];
    let anySucceeded = false;
    let stuckCount = 0;
    const STUCK_THRESHOLD = 5; // au-delà, ce n'est plus juste "toujours hors ligne" — à signaler clairement
    for (const item of q) {
      try {
        const { error } = await supabase.from(item.table).insert(item.row);
        if (error) throw error;
        anySucceeded = true;
      } catch (e) {
        const attempts = (item.attempts || 0) + 1;
        remaining.push({ ...item, attempts, lastError: String(e?.message || e || "") });
        if (attempts >= STUCK_THRESHOLD) stuckCount++;
      }
    }
    writeOfflineQueue(remaining);
    setOfflineQueueCount(remaining.length);
    flushingRef.current = false;
    if (anySucceeded) {
      // Au moins une entrée a été synchronisée. On ne recharge plus movements/inventaires en
      // entier ici : les valeurs affichées localement (saisies optimistes) sont déjà correctes
      // pour tous les calculs — seul leur identifiant interne diffère temporairement de celui du
      // serveur, sans aucune conséquence visible. Le prochain cycle automatique (fastTick) les
      // mettra à jour avec les vraies données — inutile de recharger deux fois la même chose.
      flash(remaining.length === 0 ? "Toutes les saisies hors-connexion ont été synchronisées." : `${q.length - remaining.length} saisie(s) synchronisée(s), ${remaining.length} en attente.`);
    }
    // Une saisie qui échoue encore après plusieurs tentatives malgré une connexion apparemment
    // revenue n'est probablement plus un simple problème de réseau — on le signale clairement
    // plutôt que de continuer à réessayer indéfiniment en silence, invisible pour l'opérateur.
    if (stuckCount > 0 && navigator.onLine) {
      flash(`${stuckCount} saisie(s) hors-connexion n'arrivent pas à se synchroniser malgré la connexion revenue — contacte un Superviseur si ça persiste.`, "error");
    }
  };
  useEffect(() => {
    const onOnline = () => flushOfflineQueue();
    window.addEventListener("online", onOnline);
    return () => window.removeEventListener("online", onOnline);
  }, []); // eslint-disable-line react-hooks/exhaustive-deps

  const appendAudit = async (action, detail) => {
    const { data } = await supabase.from("audit").insert({ user_name: currentUserName, action, detail }).select().maybeSingle();
    if (data) setAudit((prev) => [rowToAudit(data), ...prev].slice(0, 300));
  };

  const withSync = async (fn) => {
    setSyncStatus("saving");
    try {
      await fn();
      setSyncStatus("ok");
      setLastSync(new Date());
      return true;
    } catch (e) {
      setSyncStatus("error");
      console.error(e);
      flash(e?.message ? `Erreur : ${e.message}` : "Action refusée ou erreur de sauvegarde.", "error");
      return false;
    }
  };

  /* ---- dérivés ---- */
  const stockOf = (siteId, product = "gasoil") => {
    if (product === "gasoil") {
      const site = sites.find((s) => s.id === siteId);
      if (!site) return 0;
      return movements.filter((m) => m.siteId === siteId && (m.product || "gasoil") === "gasoil").reduce((acc, m) => acc + m.delta, site.stockInitial);
    }
    const ps = productStocks.find((p) => p.siteId === siteId && p.product === product);
    if (!ps) return 0;
    return movements.filter((m) => m.siteId === siteId && m.product === product).reduce((acc, m) => acc + m.delta, ps.stockInitial);
  };
  const stockOf15 = (siteId, product = "gasoil") => {
    if (product === "gasoil") {
      const site = sites.find((s) => s.id === siteId);
      if (!site) return 0;
      return movements.filter((m) => m.siteId === siteId && (m.product || "gasoil") === "gasoil").reduce((acc, m) => acc + Math.sign(m.delta) * movementQty15(m), site.stockInitial);
    }
    const ps = productStocks.find((p) => p.siteId === siteId && p.product === product);
    if (!ps) return 0;
    return movements.filter((m) => m.siteId === siteId && m.product === product).reduce((acc, m) => acc + Math.sign(m.delta) * movementQty15(m), ps.stockInitial);
  };

  /* ---- mutations : stocks de lubrifiants (Superviseur uniquement) ---- */
  const saveProductStock = ({ siteId, product, capacity, stockInitial, label }) => withSync(async () => {
    // Si "label" n'est pas fourni (réglage de capacité/stock, par exemple), on garde le nom déjà
    // enregistré pour ce site plutôt que de l'effacer par erreur.
    const existing = productStocks.find((p) => p.siteId === siteId && p.product === product);
    const finalLabel = label !== undefined ? (label?.trim() || null) : (existing?.label ?? null);
    const row = productStockToRow({ siteId, product, capacity: Number(capacity), stockInitial: Number(stockInitial) || 0, label: finalLabel });
    const { data, error } = await supabase.from("product_stocks").upsert(row, { onConflict: "site_id,product" }).select().maybeSingle();
    if (error) throw error;
    if (!data) throw new Error("La mise à jour n'a pas pu être confirmée par le serveur — réessaie.");
    const saved = rowToProductStock(data);
    setProductStocks((prev) => {
      const exists = prev.some((p) => p.siteId === siteId && p.product === product);
      return exists ? prev.map((p) => (p.siteId === siteId && p.product === product ? saved : p)) : [...prev, saved];
    });
    appendAudit("Réglage lubrifiant", `${lubLabel(siteId, product, productStocks)} — ${sites.find((s) => s.id === siteId)?.name || ""}`);
    flash("Stock de lubrifiant mis à jour.");
  });

  /* ---- mutations : compteurs par site (Superviseur uniquement) ---- */
  const addSiteMeter = ({ siteId, name }) => withSync(async () => {
    const cleanName = name.trim();
    if (!cleanName) throw new Error("Le nom du compteur ne peut pas être vide.");
    const { data, error } = await supabase.from("site_meters").insert(siteMeterToRow({ siteId, name: cleanName })).select().maybeSingle();
    if (error) throw error;
    if (!data) throw new Error("Le compteur n'a pas pu être confirmé par le serveur — réessaie.");
    setSiteMeters((prev) => [...prev, rowToSiteMeter(data)]);
    appendAudit("Ajout compteur", `${cleanName} — ${sites.find((s) => s.id === siteId)?.name || ""}`);
    flash("Compteur ajouté.");
  });
  const removeSiteMeter = (meter) => withSync(async () => {
    const { data, error } = await supabase.from("site_meters").delete().eq("id", meter.id).select();
    if (error) throw error;
    if (!data || data.length === 0) throw new Error("Suppression refusée par la base de données — le compteur n'a pas été retiré.");
    setSiteMeters((prev) => prev.filter((m) => m.id !== meter.id));
    appendAudit("Suppression compteur", `${meter.name} — ${sites.find((s) => s.id === meter.siteId)?.name || ""}`);
    flash("Compteur supprimé.");
  });

  // Enregistre (ou met à jour) les textes de la présentation d'une période. Renvoie true/false (withSync).
  const saveBilanPresentation = ({ periodType, periodKey, patch }) => withSync(async () => {
    const existing = bilanPresentations.find((p) => p.periodType === periodType && p.periodKey === periodKey);
    const merged = { autonomies: {}, natures: {}, justificatifs: [], conclusion: "", recommandations: [], preparePar: "", ...(existing || {}), ...patch, periodType, periodKey };
    const { data, error } = await supabase.from("bilan_presentations").upsert(bilanPresentationToRow(merged, currentUserName), { onConflict: "period_type,period_key" }).select().maybeSingle();
    if (error) throw error;
    if (!data) throw new Error("Les textes de la présentation n'ont pas pu être confirmés par le serveur — réessaie.");
    const saved = rowToBilanPresentation(data);
    setBilanPresentations((prev) => (prev.some((p) => p.periodType === periodType && p.periodKey === periodKey) ? prev.map((p) => (p.periodType === periodType && p.periodKey === periodKey ? saved : p)) : [...prev, saved]));
    setBilanPresStatus("ready");
    appendAudit("Présentation du bilan matière", `${PERIOD_TYPE_LABELS[periodType]} — ${periodKey}`);
    flash("Textes de la présentation enregistrés.");
  });

  /* ---- mutations : Inventaires officiels (inopinés/mensuels), cuve par cuve ---- */
  const addInventaireOfficiel = ({ siteId, date, type, produit, inventoriste, operateur, cuves, depotage, indexCompteurs, commentaire }) => withSync(async () => {
    // Densité et température sont désormais propres à CHAQUE cuve : le volume à 15°C se calcule
    // cuve par cuve, puis on additionne. Le total à 15°C n'est complet que si toutes les cuves
    // ont une densité + température renseignées. Les index (relevé compteur) sont indépendants
    // des cuves — une liste à part, comme les compteurs de dépotage.
    const cuvesComputed = (cuves || []).map((c) => {
      const amb = Number(c.stockAmbiant) || 0;
      let volume15 = null;
      if (c.temperatureC !== undefined && c.temperatureC !== "" && c.temperatureC !== null && c.densite !== undefined && c.densite !== "" && c.densite !== null) {
        const corr = correctVolumeTo15({ volumeAmbiant: amb, tempC: Number(c.temperatureC), densiteObservee: Number(c.densite) });
        if (corr) volume15 = corr.volume15;
      }
      return { ...c, stockAmbiant: amb, volume15 };
    });
    const stockAmbiant = cuvesComputed.reduce((a, c) => a + c.stockAmbiant, 0);
    const stock15 = cuvesComputed.every((c) => c.volume15 !== null) ? cuvesComputed.reduce((a, c) => a + c.volume15, 0) : undefined;
    const row = inventaireOfficielToRow({ siteId, date, type, produit, inventoriste, operateur, cuves: cuvesComputed, depotage: depotage || [], indexCompteurs: indexCompteurs || [], stockAmbiant, stock15, commentaire, createdBy: currentUserName });
    const { data, error } = await supabase.from("inventaires_officiels").insert(row).select().maybeSingle();
    if (error) throw error;
    if (!data) throw new Error("L'inventaire officiel n'a pas pu être confirmé par le serveur — réessaie.");
    const saved = rowToInventaireOfficiel(data);
    setInventairesOfficiels((prev) => [...prev, saved]);
    appendAudit("Inventaire officiel", `${TYPE_INVENTAIRE_LABELS[type]} — ${sites.find((s) => s.id === siteId)?.name || siteId} — ${date}`);
    flash("Inventaire officiel enregistré.");
  });
  // Modifier un inventaire officiel déjà enregistré (erreur de saisie repérée après coup) —
  // réservé au Superviseur (canManage). Les signatures déjà apposées ne sont jamais touchées :
  // la mise à jour ne porte que sur les colonnes de saisie, jamais sur signature_*.
  const editInventaireOfficiel = ({ id, siteId, date, type, produit, inventoriste, operateur, cuves, depotage, indexCompteurs, commentaire }) => withSync(async () => {
    const cuvesComputed = (cuves || []).map((c) => {
      const amb = Number(c.stockAmbiant) || 0;
      let volume15 = null;
      if (c.temperatureC !== undefined && c.temperatureC !== "" && c.temperatureC !== null && c.densite !== undefined && c.densite !== "" && c.densite !== null) {
        const corr = correctVolumeTo15({ volumeAmbiant: amb, tempC: Number(c.temperatureC), densiteObservee: Number(c.densite) });
        if (corr) volume15 = corr.volume15;
      }
      return { ...c, stockAmbiant: amb, volume15 };
    });
    const stockAmbiant = cuvesComputed.reduce((a, c) => a + c.stockAmbiant, 0);
    const stock15 = cuvesComputed.every((c) => c.volume15 !== null) ? cuvesComputed.reduce((a, c) => a + c.volume15, 0) : undefined;
    const row = inventaireOfficielUpdateRow({ siteId, date, type, produit, inventoriste, operateur, cuves: cuvesComputed, depotage: depotage || [], indexCompteurs: indexCompteurs || [], stockAmbiant, stock15, commentaire });
    const { data, error } = await supabase.from("inventaires_officiels").update(row).eq("id", id).select().maybeSingle();
    if (error) throw error;
    if (!data) throw new Error("La modification n'a pas pu être confirmée par le serveur — réessaie.");
    const saved = rowToInventaireOfficiel(data);
    setInventairesOfficiels((prev) => prev.map((i) => (i.id === id ? saved : i)));
    appendAudit("Modification inventaire officiel", `${TYPE_INVENTAIRE_LABELS[type]} — ${sites.find((s) => s.id === siteId)?.name || siteId} — ${date}`);
    flash("Inventaire officiel modifié.");
  });
  const deleteInventaireOfficiel = (inv) => withSync(async () => {
    const { data, error } = await supabase.from("inventaires_officiels").delete().eq("id", inv.id).select();
    if (error) throw error;
    if (!data || data.length === 0) throw new Error("Suppression refusée par la base de données.");
    setInventairesOfficiels((prev) => prev.filter((i) => i.id !== inv.id));
    flash("Inventaire officiel supprimé.");
  });
  const signInventaireOfficiel = (inv, role, dataUrl, signataire) => withSync(async () => {
    const file = dataUrlToFile(dataUrl, `signature-${role}.png`);
    const [url] = await uploadPhotos([file], `signatures/${inv.id}`);
    const col = role === "somip" ? "signature_somip" : role === "operateur" ? "signature_operateur" : "signature_total";
    const nowIso = new Date().toISOString();
    const patch = { [`${col}_url`]: url, [`${col}_by`]: (signataire || "").trim() || null, [`${col}_at`]: nowIso };
    const { data, error } = await supabase.from("inventaires_officiels").update(patch).eq("id", inv.id).select().maybeSingle();
    if (error) throw error;
    if (!data) throw new Error("La signature n'a pas pu être confirmée par le serveur — réessaie.");
    const saved = rowToInventaireOfficiel(data);
    setInventairesOfficiels((prev) => prev.map((i) => (i.id === inv.id ? saved : i)));
    appendAudit("Signature inventaire officiel", `${role} — ${sites.find((s) => s.id === inv.siteId)?.name || inv.siteId} — ${inv.date}`);
    flash("Signature enregistrée.");
  });

  /* ---- mutations : cuves par site (Superviseur uniquement) ---- */
  const addSiteTank = ({ siteId, name }) => withSync(async () => {
    const cleanName = name.trim();
    if (!cleanName) throw new Error("Le nom de la cuve ne peut pas être vide.");
    const { data, error } = await supabase.from("site_tanks").insert(siteTankToRow({ siteId, name: cleanName })).select().maybeSingle();
    if (error) throw error;
    if (!data) throw new Error("La cuve n'a pas pu être confirmée par le serveur — réessaie.");
    setSiteTanks((prev) => [...prev, rowToSiteTank(data)]);
    appendAudit("Ajout cuve", `${cleanName} — ${sites.find((s) => s.id === siteId)?.name || ""}`);
    flash("Cuve ajoutée.");
  });
  const removeSiteTank = (tank) => withSync(async () => {
    const { data, error } = await supabase.from("site_tanks").delete().eq("id", tank.id).select();
    if (error) throw error;
    if (!data || data.length === 0) throw new Error("Suppression refusée par la base de données — la cuve n'a pas été retirée.");
    setSiteTanks((prev) => prev.filter((t) => t.id !== tank.id));
    appendAudit("Suppression cuve", `${tank.name} — ${sites.find((s) => s.id === tank.siteId)?.name || ""}`);
    flash("Cuve supprimée.");
  });
  const addSiteDepotageMeter = ({ siteId, name }) => withSync(async () => {
    const cleanName = name.trim();
    if (!cleanName) throw new Error("Le nom du compteur ne peut pas être vide.");
    const { data, error } = await supabase.from("site_depotage_meters").insert(siteDepotageMeterToRow({ siteId, name: cleanName })).select().maybeSingle();
    if (error) throw error;
    if (!data) throw new Error("Le compteur n'a pas pu être confirmé par le serveur — réessaie.");
    setSiteDepotageMeters((prev) => [...prev, rowToSiteDepotageMeter(data)]);
    appendAudit("Ajout compteur de dépotage", `${cleanName} — ${sites.find((s) => s.id === siteId)?.name || ""}`);
    flash("Compteur de dépotage ajouté.");
  });
  const removeSiteDepotageMeter = (meter) => withSync(async () => {
    const { data, error } = await supabase.from("site_depotage_meters").delete().eq("id", meter.id).select();
    if (error) throw error;
    if (!data || data.length === 0) throw new Error("Suppression refusée par la base de données — le compteur n'a pas été retiré.");
    setSiteDepotageMeters((prev) => prev.filter((m) => m.id !== meter.id));
    appendAudit("Suppression compteur de dépotage", `${meter.name} — ${sites.find((s) => s.id === meter.siteId)?.name || ""}`);
    flash("Compteur de dépotage supprimé.");
  });

  /* ---- mutations : affectation des camions aux stations (Superviseur uniquement) ---- */
  const assignTruck = ({ truckId, stationId, startDate }) => withSync(async () => {
    // Ferme toute affectation encore ouverte pour ce camion, juste avant la nouvelle date de début.
    const openAssignment = truckAssignments.find((a) => a.truckId === truckId && !a.endDate);
    if (openAssignment) {
      const prevDay = new Date(startDate);
      prevDay.setDate(prevDay.getDate() - 1);
      const endDate = prevDay.toISOString().slice(0, 10);
      const { error: e1 } = await supabase.from("truck_assignments").update({ end_date: endDate }).eq("id", openAssignment.id);
      if (e1) throw e1;
      setTruckAssignments((prev) => prev.map((a) => (a.id === openAssignment.id ? { ...a, endDate } : a)));
    }
    const record = { truckId, stationId, startDate, endDate: null };
    const { data, error } = await supabase.from("truck_assignments").insert(assignmentToRow(record)).select().maybeSingle();
    if (error) throw error;
    if (!data) throw new Error("L'affectation n'a pas pu être confirmée par le serveur — réessaie.");
    const saved = rowToAssignment(data);
    setTruckAssignments((prev) => [...prev, saved]);
    appendAudit("Affectation camion", `${sites.find((s) => s.id === truckId)?.name || truckId} → ${sites.find((s) => s.id === stationId)?.name || stationId} (depuis le ${startDate})`);
    flash("Camion affecté.");
  });

  /* ---- mutations : sites (Superviseur uniquement) ---- */
  const addSite = (form) => withSync(async () => {
    const site = { id: uid(), name: form.name.trim(), code: form.code.trim().toUpperCase(), capacity: Number(form.capacity), stockInitial: Number(form.stockInitial) || 0, isMobile: !!form.isMobile, temporaire: !!form.temporaire };
    const { error } = await supabase.from("sites").insert(siteToRow(site));
    if (error) throw error;
    setSites((prev) => [...prev, site]);
    appendAudit(site.temporaire ? "Ajout site temporaire" : "Ajout site", `${site.name} (${site.code})`);
    flash(site.temporaire ? "Site temporaire ajouté (hors réseau)." : "Site ajouté.");
  });
  const editSite = (id, patch) => withSync(async () => {
    const updated = { ...patch, capacity: Number(patch.capacity), stockInitial: Number(patch.stockInitial), isMobile: !!patch.isMobile, temporaire: !!patch.temporaire };
    const { error } = await supabase.from("sites").update(siteToRow({ id, ...updated })).eq("id", id);
    if (error) throw error;
    setSites((prev) => prev.map((s) => (s.id === id ? { ...s, ...updated } : s)));
    appendAudit("Modification site", `${patch.name} (${patch.code})`);
    flash("Site mis à jour.");
  });
  const removeSite = (site) => withSync(async () => {
    const nb = movements.filter((m) => m.siteId === site.id).length;
    if (nb > 0 && !site.temporaire) { flash(`Impossible : "${site.name}" a des mouvements enregistrés.`); return; }
    if (site.temporaire && (nb > 0 || inventaires.some((i) => i.siteId === site.id))) {
      // Site temporaire : on supprime aussi ses mouvements et inventaires (ils n'ont rien à voir avec le reste du réseau).
      if (!window.confirm(`Supprimer le site temporaire "${site.name}" ET ses ${nb} mouvement(s) / inventaire(s) ? Cette action est définitive.`)) return;
      const d1 = await supabase.from("movements").delete().eq("site_id", site.id);
      if (d1.error) throw d1.error;
      const d2 = await supabase.from("inventaires").delete().eq("site_id", site.id);
      if (d2.error) throw d2.error;
      setMovements((prev) => prev.filter((m) => m.siteId !== site.id));
      setInventaires((prev) => prev.filter((i) => i.siteId !== site.id));
    }
    const { error } = await supabase.from("sites").delete().eq("id", site.id);
    if (error) throw error;
    setSites((prev) => prev.filter((s) => s.id !== site.id));
    appendAudit("Suppression site", site.name);
    flash("Site supprimé.");
  });

  /* ---- mutations : mouvements ---- */
  // Avertit (sans jamais bloquer) avant d'enregistrer un mouvement qui ressemble fortement à un
  // autre déjà présent pour le même site, la même date, le même produit et le même type, avec une
  // quantité identique — le signe classique d'une double saisie (ex. un opérateur hors connexion
  // et un Superviseur qui ressaisit la même chose depuis son PC sans le savoir). Une vraie saisie
  // distincte mais de quantité différente n'est jamais concernée.
  const addMovement = (payload) => {
    const nowMs = Date.now();
    const isDuplicate = movements.some((m) => isLikelyDuplicateMovement(m, payload, nowMs));
    if (isDuplicate) {
      const label = TYPE_META[payload.type]?.label || payload.type;
      const siteName = sites.find((s) => s.id === payload.siteId)?.name || payload.siteId;
      const ok = window.confirm(`Une saisie "${label}" de ${fmt(payload.quantity)} L vient d'être enregistrée pour ${siteName} (${payload.date}), ou porte le même numéro de bon / les mêmes index. Est-ce une saisie différente, ou un doublon ?\n\nOK = l'enregistrer quand même (saisie distincte)\nAnnuler = ne rien enregistrer`);
      if (!ok) return Promise.resolve(false);
    }
    return addMovementConfirmed(payload);
  };
  const addMovementConfirmed = (payload) => withSync(async () => {
    const record = { id: uid(), createdBy: currentUserName, createdAt: new Date().toISOString(), isDemo: false, ...payload };
    const row = movementToRow(record);
    try {
      const { data, error } = await supabase.from("movements").insert(row).select().maybeSingle();
      if (error) throw error;
      const saved = data ? rowToMovement(data) : record;
      setMovements((prev) => [...prev, saved]);
      appendAudit(TYPE_META[payload.type].label, `${fmt(payload.quantity)} L — ${sites.find((s) => s.id === payload.siteId)?.name || ""}`);
    } catch (e) {
      if (/temperature_site|densite_site/i.test(`${e?.message || ""}`)) throw new Error("La base de données n\'est pas encore à jour pour la mesure site (script supabase_reception_mesure_site.sql à exécuter dans Supabase). La réception n\'a PAS été enregistrée.");
      if (!isNetworkError(e)) throw e;
      // Pas de réseau : on garde la saisie en local (visible immédiatement) et on la met en
      // file d'attente, synchronisée automatiquement dès le retour de la connexion.
      const q = readOfflineQueue();
      q.push({ id: uid(), table: "movements", row, createdAt: new Date().toISOString() });
      writeOfflineQueue(q);
      setOfflineQueueCount(q.length);
      setMovements((prev) => [...prev, record]);
      flash("Pas de connexion — saisie enregistrée sur l'appareil, sera synchronisée automatiquement dès le retour du réseau.");
    }
    // Le chargement (site) crée lui-même la réception côté camion (voir saisie journalière) ;
    // le retour cuve reste saisi séparément.
  });
  const deleteMovement = (id) => withSync(async () => {
    const m = movements.find((mm) => mm.id === id);
    const { data, error } = await supabase.from("movements").delete().eq("id", id).select();
    if (error) throw error;
    if (!data || data.length === 0) throw new Error("Suppression refusée par la base de données (droits insuffisants ou ligne déjà supprimée) — le mouvement n'a pas été retiré.");
    setMovements((prev) => prev.filter((mm) => mm.id !== id));
    if (m) appendAudit("Suppression mouvement", `${TYPE_META[m.type]?.label || m.type} — ${fmt(m.quantity)} L`);
    // Chargement camion supprimé côté site : la réception créée automatiquement côté camion est retirée aussi.
    if (m && m.type === "sortie_camion" && m.camion) {
      const siteName = sites.find((x) => x.id === m.siteId)?.name || "";
      const mirror = movements.find((x) => x.id !== id && x.type === "reception" && x.siteId === m.camion && x.date === m.date && Number(x.quantity) === Number(m.quantity) && ((x.commentaire || "") === `Chargement ${siteName}` || (x.commentaire || "").startsWith(`Transfert ${siteName} →`)));
      if (mirror) {
        const r2 = await supabase.from("movements").delete().eq("id", mirror.id).select();
        if (!r2.error && r2.data && r2.data.length > 0) {
          setMovements((prev) => prev.filter((mm) => mm.id !== mirror.id));
          appendAudit("Suppression mouvement", `Chargement côté camion — ${fmt(mirror.quantity)} L (lié)`);
          flash("Le chargement correspondant côté camion a aussi été supprimé.");
        }
      }
    }
  });
  // Modifier un transfert entre sites déjà enregistré : date, volume et (si un seul côté est saisi) l'autre site. Superviseur uniquement (droits vérifiés aussi par la base).
  const updateTransfert = ({ id, date, quantity, autreSiteId }) => withSync(async () => {
    const m = movements.find((mm) => mm.id === id);
    if (!m || m.type !== "transfert") throw new Error("Transfert introuvable.");
    const q = Math.abs(Number(quantity));
    if (!Number.isFinite(q) || q <= 0) throw new Error("Volume invalide.");
    if (!/^\d{4}-\d{2}-\d{2}$/.test(String(date || ""))) throw new Error("Date invalide.");
    const row = { date, quantity: q, delta: (Number(m.delta) || 0) < 0 ? -q : q };
    if (autreSiteId) row.related_site_id = autreSiteId;
    const { data, error } = await supabase.from("movements").update(row).eq("id", id).select().maybeSingle();
    if (error) throw error;
    if (!data) throw new Error("Modification refusée par la base de données (droits insuffisants) — rien n'a été changé.");
    const saved = rowToMovement(data);
    setMovements((prev) => prev.map((mm) => (mm.id === id ? saved : mm)));
    appendAudit("Modification transfert", `${sites.find((x) => x.id === m.siteId)?.name || m.siteId} — ${m.date} ${fmt(m.quantity)} L → ${date} ${fmt(q)} L`);
  });
  // Ajouter ou corriger la température/densité d'une réception déjà enregistrée — utile quand un
  // opérateur a oublié de les saisir sur le moment. Recalcule la correction à 15°C (densité à
  // 15°C, VCF, volume corrigé) à partir des nouvelles valeurs ; ne touche à rien d'autre sur le
  // mouvement (quantité, date, référence...). Réservé au Superviseur (canManage, contrôlé côté
  // interface ET par la politique de sécurité de la base, comme pour la suppression).
  const editMovementTempDensite = ({ id, temperatureC, densiteObservee }) => withSync(async () => {
    const m = movements.find((mm) => mm.id === id);
    if (!m) throw new Error("Mouvement introuvable.");
    const row = mesureSiteUpdateRow(m.quantity, temperatureC, densiteObservee);
    const { data, error } = await supabase.from("movements").update(row).eq("id", id).select().maybeSingle();
    if (error && /temperature_site|densite_site/i.test(`${error.message || ""}`)) throw new Error("La base de données n\'est pas encore à jour pour la mesure site (script supabase_reception_mesure_site.sql à exécuter dans Supabase). Rien n\'a été changé.");
      if (error) throw error;
    if (!data) throw new Error("Modification refusée par la base de données (droits insuffisants) — rien n'a été changé.");
    const saved = rowToMovement(data);
    setMovements((prev) => prev.map((mm) => (mm.id === id ? saved : mm)));
    appendAudit("Correction température/densité", `${sites.find((s) => s.id === m.siteId)?.name || m.siteId} — ${m.date}`);
    flash("Température/densité mises à jour.");
  });
  // Corriger une sortie (vente / sortie terrain) déjà enregistrée : destinataire (site, engin…) et index avant/après.
  // Si les index changent, la quantité est recalculée (index après − index avant) ainsi que le volume à 15°C quand un VCF existe.
  // Superviseur uniquement (contrôlé aussi par la base de données).
  const updateSortie = ({ id, destinataire, indexAvant, indexApres, origine }) => withSync(async () => {
    const m = movements.find((mm) => mm.id === id);
    if (!m || m.type !== "sortie") throw new Error("Sortie introuvable.");
    const row = { destinataire: String(destinataire || "").trim() || null };
    if (origine !== undefined) row.origine = origine === "petro" ? "petro" : null;
    const aAvant = indexAvant !== "" && indexAvant !== null && indexAvant !== undefined;
    const aApres = indexApres !== "" && indexApres !== null && indexApres !== undefined;
    if (aAvant || aApres) {
      const av = Number(aAvant ? indexAvant : m.indexAvant);
      const ap = Number(aApres ? indexApres : m.indexApres);
      if (!Number.isFinite(av) || !Number.isFinite(ap)) throw new Error("Index invalide.");
      if (ap <= av) throw new Error("L'index après doit être supérieur à l'index avant.");
      const q = ap - av;
      row.index_avant = av; row.index_apres = ap; row.quantity = q; row.delta = -q;
      if (m.vcf !== undefined && m.vcf !== null) row.volume_corrige15 = Math.round(q * Number(m.vcf) * 10) / 10;
    }
    const { data, error } = await supabase.from("movements").update(row).eq("id", id).select().maybeSingle();
    if (error) throw error;
    if (!data) throw new Error("Modification refusée par la base de données (droits insuffisants) — rien n'a été changé.");
    const saved = rowToMovement(data);
    setMovements((prev) => prev.map((mm) => (mm.id === id ? saved : mm)));
    appendAudit("Modification sortie", `${sites.find((x) => x.id === m.siteId)?.name || m.siteId} — ${m.date} ${fmt(m.quantity)} L → ${fmt(saved.quantity)} L${row.destinataire ? ` (${row.destinataire})` : ""}`);
    flash("Sortie modifiée.");
  });
  const purgeDemoMovements = () => withSync(async () => {
    const demoIds = movements.filter((m) => m.isDemo).map((m) => m.id);
    if (demoIds.length === 0) return;
    const { error } = await supabase.from("movements").delete().in("id", demoIds);
    if (error) throw error;
    setMovements((prev) => prev.filter((m) => !m.isDemo));
    appendAudit("Purge données démo", `${demoIds.length} écriture(s) d'exemple supprimée(s)`);
    flash("Écritures de démonstration supprimées.");
  });

  /* ---- mutations : inventaires ---- */
  const addInventaire = ({ siteId, product = "gasoil", date, stockPhysique, commentaire, temperatureC, densiteObservee, densite15, vcf, stockPhysique15, photoFiles = [] }) => withSync(async () => {
    // Le Stock théorique reste toujours un calcul PUR (Réceptions + Retours − Ventes), jamais
    // recalé automatiquement par l'écart mesuré : aucun mouvement "Ajustement" n'est créé ici.
    // Le Gain/Perte (physique − théorique) est uniquement enregistré et affiché, sans jamais
    // modifier le calcul du théorique des jours suivants.
    const theoriqueAmbiant = stockOf(siteId, product);
    const theorique15 = stockOf15(siteId, product);
    const basisEcart = "ambiant";
    const theoriqueUsed = theoriqueAmbiant;
    const physiqueUsed = stockPhysique;
    const ecart = physiqueUsed - theoriqueUsed;
    const cls = classifyEcart(ecart, theoriqueUsed, settings.objectifFreinte);
    const has15 = stockPhysique15 !== undefined;
    const vcfFields = has15 ? { temperatureC, densiteObservee, densite15, vcf, stockPhysique15 } : {};
    const offline = !navigator.onLine;
    const photoUrls = (!offline && photoFiles.length) ? await uploadPhotos(photoFiles, `inventaires/${siteId}`) : [];
    const invDraft = {
      siteId, product, date, stockPhysique, commentaire, basisEcart,
      stockTheoriqueAmbiant: theoriqueAmbiant, stockTheorique15: theorique15,
      stockTheorique: theoriqueUsed, stockPhysiqueUsed: physiqueUsed,
      ecart: cls.ecartL, ecartPermille: cls.ecartPermille, nature: cls.nature,
      tauxFreinte: cls.tauxFreinte, objectifUtilise: cls.objectif, conformite: cls.conformite,
      adjustmentId: null, photoUrls, createdBy: currentUserName, createdAt: new Date().toISOString(), ...vcfFields,
    };
    const row = inventaireToRow(invDraft);
    try {
      const { data: dataI, error: e2 } = await supabase.from("inventaires").insert(row).select().maybeSingle();
      if (e2) throw e2;
      if (!dataI) throw new Error("L'inventaire n'a pas pu être confirmé par le serveur — réessaie.");
      const invRecord = rowToInventaire(dataI);
      setInventaires((prev) => [...prev, invRecord]);
      appendAudit("Inventaire", `${sites.find((s) => s.id === siteId)?.name || ""} — base ${has15 ? "15°C" : "ambiante"} — ${NATURE_META[cls.nature].label} ${ecart >= 0 ? "+" : ""}${fmt(ecart)} L (${cls.ecartPermille >= 0 ? "+" : ""}${cls.ecartPermille.toFixed(2)} ‰)`);
      flash("Inventaire enregistré.");
    } catch (e) {
      // Une saisie existe déjà pour ce site, cette date et ce produit — très probablement faite
      // entre-temps par quelqu'un d'autre (un opérateur sur le terrain) avant que ce rafraîchissait
      // local n'ait eu l'occasion de la récupérer. On ne l'écrase JAMAIS silencieusement : on
      // recharge la vraie ligne depuis le serveur et on prévient clairement, plutôt que de
      // continuer avec un formulaire qui aurait montré une version vide ou différente.
      const code = e?.code || e?.originalError?.code;
      const msg = String(e?.message || e || "");
      if (code === "23505" || /duplicate key value violates unique constraint/i.test(msg)) {
        const fresh = await fetchForSiteDate("inventaires", rowToInventaire, COLS_INVENTAIRES, siteId, date, product);
        setInventaires((prev) => mergeSiteDate(prev, fresh, siteId, date, product));
        flash("Une saisie existe déjà pour ce site et cette date (enregistrée depuis un autre appareil) — les données ont été actualisées.", "error");
        return;
      }
      if (!isNetworkError(e)) throw e;
      const q = readOfflineQueue();
      q.push({ id: uid(), table: "inventaires", row, createdAt: new Date().toISOString() });
      writeOfflineQueue(q);
      setOfflineQueueCount(q.length);
      setInventaires((prev) => [...prev, { id: uid(), ...invDraft }]);
      flash(photoFiles.length
        ? "Pas de connexion — inventaire enregistré sur l'appareil SANS les photos (à rajouter une fois reconnecté). Synchronisation automatique dès le retour du réseau."
        : "Pas de connexion — inventaire enregistré sur l'appareil, sera synchronisé automatiquement dès le retour du réseau.");
    }
  });
  // Recharge, directement depuis Supabase, les mouvements et l'inventaire d'UN SEUL site à UNE
  // SEULE date — appelé à l'ouverture de Saisie journalière et à chaque changement de site/date,
  // pour toujours voir la version la plus à jour de cette saisie précise (celle d'un autre
  // opérateur comprise), sans attendre le prochain passage du rafraîchissement automatique global.
  const refreshSiteDate = async (siteId, date, product) => {
    if (!siteId || !date || !navigator.onLine) return;
    try {
      const [freshMovs, freshInv] = await Promise.all([
        avecColsMovements((cols) => fetchForSiteDate("movements", rowToMovement, cols, siteId, date, product)),
        fetchForSiteDate("inventaires", rowToInventaire, COLS_INVENTAIRES, siteId, date, product),
      ]);
      setMovements((prev) => mergeSiteDate(prev, freshMovs, siteId, date, product));
      setInventaires((prev) => mergeSiteDate(prev, freshInv, siteId, date, product));
    } catch (e) {
      // Pas de réseau ou Supabase indisponible : on continue avec ce qui est déjà en mémoire,
      // sans bloquer la saisie — ce n'est qu'un rafraîchissement de confort, pas une condition
      // préalable pour pouvoir travailler.
    }
  };
  const deleteInventaire = (inv) => withSync(async () => {
    const { data, error: e1 } = await supabase.from("inventaires").delete().eq("id", inv.id).select();
    if (e1) throw e1;
    if (!data || data.length === 0) throw new Error("Suppression refusée par la base de données (droits insuffisants ou ligne déjà supprimée) — l'inventaire n'a pas été retiré.");
    if (inv.adjustmentId) await supabase.from("movements").delete().eq("id", inv.adjustmentId);
    setInventaires((prev) => prev.filter((i) => i.id !== inv.id));
    setMovements((prev) => prev.filter((m) => m.id !== inv.adjustmentId));
    appendAudit("Suppression inventaire", `${sites.find((s) => s.id === inv.siteId)?.name || ""} — ${inv.date}`);
  });
  const updateSettings = (patch) => withSync(async () => {
    const next = { ...settings, ...patch };
    const { error } = await supabase.from("settings").update({
      objectif_freinte: next.objectifFreinte, logo_url: next.logoUrl, color_primary: next.colorPrimary, color_accent: next.colorAccent,
    }).eq("id", 1);
    if (error) throw error;
    setSettings(next);
    appendAudit("Modification des réglages", patch.objectifFreinte !== undefined ? `Nouvel objectif : ${next.objectifFreinte} ‰` : "Personnalisation (logo/couleurs)");
    flash("Réglages mis à jour.");
  });
  const updateTheme = ({ logoFile, logoTotalFile, loginBgFile, clearLoginBg, colorPrimary, colorAccent }) => withSync(async () => {
    let logoUrl = settings.logoUrl;
    let logoTotalUrl = settings.logoTotalUrl;
    let loginBgUrl = clearLoginBg ? null : settings.loginBgUrl;
    if (logoFile) {
      const urls = await uploadPhotos([logoFile], "branding");
      logoUrl = urls[0];
    }
    if (logoTotalFile) {
      const urls2 = await uploadPhotos([logoTotalFile], "branding-total");
      logoTotalUrl = urls2[0];
    }
    if (loginBgFile) {
      const urls3 = await uploadPhotos([loginBgFile], "branding-login-bg");
      loginBgUrl = urls3[0];
    }
    const next = { ...settings, logoUrl, logoTotalUrl, loginBgUrl, colorPrimary: colorPrimary || settings.colorPrimary, colorAccent: colorAccent || settings.colorAccent };
    const { error } = await supabase.from("settings").update({
      logo_url: next.logoUrl, logo_total_url: next.logoTotalUrl, login_bg_url: next.loginBgUrl, color_primary: next.colorPrimary, color_accent: next.colorAccent,
    }).eq("id", 1);
    if (error) throw error;
    setSettings(next);
    appendAudit("Personnalisation", "Logo, image de fond et/ou couleurs mis à jour");
    flash("Personnalisation enregistrée.");
  });
  useEffect(() => { applyTheme(settings.colorPrimary, settings.colorAccent); setCurrentLogoUrl(settings.logoUrl); setCurrentLogoTotalUrl(settings.logoTotalUrl); }, [settings.colorPrimary, settings.colorAccent, settings.logoUrl, settings.logoTotalUrl]);

  /* ---- mutations : rôle d'un utilisateur (Superviseur uniquement) ---- */
  const updateUserRole = (userId, role) => withSync(async () => {
    const { error } = await supabase.from("profiles").update({ role }).eq("id", userId);
    if (error) throw error;
    const target = profiles.find((u) => u.id === userId);
    setProfiles((prev) => prev.map((u) => (u.id === userId ? { ...u, role } : u)));
    appendAudit("Modification rôle utilisateur", `${target?.name || ""} → ${ROLE_LABELS[role]}`);
    flash("Rôle mis à jour.");
  });
  const updateUserSites = (userId, assignedSiteIds) => withSync(async () => {
    const { error } = await supabase.from("profiles").update({ assigned_site_ids: assignedSiteIds || [] }).eq("id", userId);
    if (error) throw error;
    const target = profiles.find((u) => u.id === userId);
    setProfiles((prev) => prev.map((u) => (u.id === userId ? { ...u, assignedSiteIds: assignedSiteIds || [] } : u)));
    const label = !assignedSiteIds || assignedSiteIds.length === 0 ? "Tous les sites" : assignedSiteIds.map((id) => sites.find((s) => s.id === id)?.name || id).join(", ");
    appendAudit("Modification sites assignés", `${target?.name || ""} → ${label}`);
    flash("Sites assignés mis à jour.");
  });
  const toggleUserActive = (userId, active) => withSync(async () => {
    const { error } = await supabase.from("profiles").update({ active }).eq("id", userId);
    if (error) throw error;
    const target = profiles.find((u) => u.id === userId);
    setProfiles((prev) => prev.map((u) => (u.id === userId ? { ...u, active } : u)));
    appendAudit(active ? "Réactivation compte" : "Désactivation compte", target?.name || "");
    flash(active ? "Compte réactivé." : "Compte désactivé.");
  });
  const toggleUserAdmin = (userId, makeAdmin) => withSync(async () => {
    const { error } = await supabase.from("profiles").update({ is_admin: makeAdmin }).eq("id", userId);
    if (error) throw error;
    const target = profiles.find((u) => u.id === userId);
    setProfiles((prev) => prev.map((u) => (u.id === userId ? { ...u, isAdmin: makeAdmin } : u)));
    appendAudit(makeAdmin ? "Nomination administrateur" : "Retrait administrateur", target?.name || "");
    flash(makeAdmin ? "Compte nommé administrateur." : "Statut administrateur retiré.");
  });
  const toggleSiteActive = (siteId, active) => withSync(async () => {
    const { error } = await supabase.from("sites").update({ active }).eq("id", siteId);
    if (error) throw error;
    const target = sites.find((s) => s.id === siteId);
    setSites((prev) => prev.map((s) => (s.id === siteId ? { ...s, active } : s)));
    appendAudit(active ? "Réactivation site" : "Désactivation site", target?.name || "");
    flash(active ? "Site réactivé." : "Site désactivé.");
  });
  // Photo d'un site (file = nouvelle photo, null = retirer). Réservé au Superviseur (droit d'écriture sur sites).
  const setSitePhoto = (siteId, file) => withSync(async () => {
    const target = sites.find((s) => s.id === siteId);
    let url = null;
    if (file) {
      const small = await resizeImageFile(file);
      // Nom unique à chaque envoi -> on peut laisser les navigateurs la garder en cache longtemps.
      [url] = await uploadPhotos([small], `sites/${siteId}`, { cacheControl: "31536000" });
    }
    const { error } = await supabase.from("sites").update({ photo_url: url }).eq("id", siteId);
    if (error) throw error;
    const oldUrl = target?.photoUrl;
    setSites((prev) => prev.map((s) => (s.id === siteId ? { ...s, photoUrl: url } : s)));
    // Ménage : on supprime l'ancien fichier s'il en existait un (sans bloquer si ça échoue).
    if (oldUrl && oldUrl !== url) {
      try {
        const marker = "/somip-photos/";
        const path = decodeURIComponent(oldUrl.slice(oldUrl.indexOf(marker) + marker.length));
        await supabase.storage.from("somip-photos").remove([path]);
      } catch (e) { /* pas grave */ }
    }
    appendAudit(url ? "Photo de site" : "Retrait photo de site", target?.name || "");
    flash(url ? "Photo du site enregistrée." : "Photo du site retirée.");
  });
  const toggleSiteEnginsEnabled = (siteId, enabled) => withSync(async () => {
    const { error } = await supabase.from("sites").update({ engins_enabled: enabled }).eq("id", siteId);
    if (error) throw error;
    const target = sites.find((s) => s.id === siteId);
    setSites((prev) => prev.map((s) => (s.id === siteId ? { ...s, enginsEnabled: enabled } : s)));
    appendAudit(enabled ? "Activation saisie par engins" : "Désactivation saisie par engins", target?.name || "");
    flash(enabled ? "Saisie par engins activée pour ce site." : "Saisie par engins désactivée pour ce site.");
  });
  // Utiliser la liste d'engins d'un autre site (sourceId) — ou la liste propre (sourceId vide).
  const setSiteEnginsSource = (siteId, sourceId) => withSync(async () => {
    const { error } = await supabase.from("sites").update({ engins_source_id: sourceId || null }).eq("id", siteId);
    if (error) throw error;
    setSites((prev) => prev.map((s) => (s.id === siteId ? { ...s, enginsSourceId: sourceId || null } : s)));
    flash(sourceId ? "Ce site utilise désormais la liste d'engins partagée." : "Ce site utilise sa propre liste d'engins.");
  });
  // Configure d'un coup un groupe de sites/camions autour d'une liste de référence :
  // la référence garde sa liste propre, tous les autres pointent vers elle, et la saisie
  // par engins est activée partout.
  const applyEnginsGroup = (refId, memberIds) => withSync(async () => {
    const others = memberIds.filter((id) => id !== refId);
    const { error: e1 } = await supabase.from("sites").update({ engins_enabled: true, engins_source_id: null }).eq("id", refId);
    if (e1) throw e1;
    if (others.length) {
      const { error: e2 } = await supabase.from("sites").update({ engins_enabled: true, engins_source_id: refId }).in("id", others);
      if (e2) throw e2;
    }
    setSites((prev) => prev.map((s) => (s.id === refId ? { ...s, enginsEnabled: true, enginsSourceId: null } : others.includes(s.id) ? { ...s, enginsEnabled: true, enginsSourceId: refId } : s)));
    appendAudit("Groupe d'engins partagé", `${memberIds.length} site(s)/camion(s) — liste de ${sites.find((s) => s.id === refId)?.name || refId}`);
    flash(`Liste d'engins partagée configurée pour ${memberIds.length} site(s)/camion(s).`);
  });
  /* ---- mutations : engins (référentiel par site, saisies indépendantes du compteur) ---- */
  const addSiteEngin = ({ siteId, name, code, type }) => withSync(async () => {
    const cleanName = (name || "").trim();
    if (!cleanName) throw new Error("Le nom de l'engin ne peut pas être vide.");
    const { data, error } = await supabase.from("site_engins").insert(siteEnginToRow({ siteId, name: cleanName, code, type })).select().maybeSingle();
    if (error) throw error;
    if (!data) throw new Error("L'engin n'a pas pu être confirmé par le serveur — réessaie.");
    setSiteEngins((prev) => [...prev, rowToSiteEngin(data)]);
    flash("Engin ajouté.");
  });
  // Import en masse depuis un fichier Excel : les lignes déjà présentes (même nom sur ce site)
  // sont ignorées côté serveur (contrainte d'unicité site+nom), le reste est ajouté d'un coup.
  const importSiteEngins = (siteId, rows) => withSync(async () => {
    if (!rows.length) throw new Error("Aucune ligne à importer.");
    const payload = rows.map((r) => siteEnginToRow({ siteId, name: r.name, code: r.code, type: r.type }));
    const { data, error } = await supabase.from("site_engins").upsert(payload, { onConflict: "site_id,name", ignoreDuplicates: true }).select();
    if (error) throw error;
    const added = (data || []).map(rowToSiteEngin);
    setSiteEngins((prev) => [...prev, ...added.filter((a) => !prev.some((p) => p.id === a.id))]);
    appendAudit("Import engins (Excel)", `${added.length} engin(s) — ${sites.find((s) => s.id === siteId)?.name || siteId}`);
    flash(`${added.length} engin(s) importé(s)${added.length < rows.length ? ` (${rows.length - added.length} déjà existants, ignorés)` : ""}.`);
  });
  const removeSiteEngin = (engin) => withSync(async () => {
    const { data, error } = await supabase.from("site_engins").delete().eq("id", engin.id).select();
    if (error) throw error;
    if (!data || data.length === 0) throw new Error("Suppression refusée par la base de données.");
    setSiteEngins((prev) => prev.filter((e) => e.id !== engin.id));
    flash("Engin supprimé.");
  });
  const addEnginEntry = ({ siteId, enginId, date, quantity, commentaire }) => withSync(async () => {
    const record = { id: uid(), createdBy: currentUserName, createdAt: new Date().toISOString(), siteId, enginId, date, quantity: Number(quantity) || 0, commentaire };
    const row = enginEntryToRow(record);
    try {
      const { data, error } = await supabase.from("engin_entries").insert(row).select().maybeSingle();
      if (error) throw error;
      const saved = data ? rowToEnginEntry(data) : record;
      setEnginEntries((prev) => [...prev, saved]);
    } catch (e) {
      if (!isNetworkError(e)) throw e;
      const q = readOfflineQueue();
      q.push({ id: uid(), table: "engin_entries", row, createdAt: new Date().toISOString() });
      writeOfflineQueue(q);
      setOfflineQueueCount(q.length);
      setEnginEntries((prev) => [...prev, record]);
      flash("Pas de connexion — saisie engin enregistrée sur l'appareil, sera synchronisée automatiquement.");
    }
  });
  const deleteEnginEntry = (entry) => withSync(async () => {
    const { data, error } = await supabase.from("engin_entries").delete().eq("id", entry.id).select();
    if (error) throw error;
    if (!data || data.length === 0) throw new Error("Suppression refusée par la base de données.");
    setEnginEntries((prev) => prev.filter((e) => e.id !== entry.id));
    flash("Saisie supprimée.");
  });

  // Ouvre le tableau de bord détaillé d'un site précis (depuis l'accueil ou le tableau de bord général).
  const openSiteDashboard = (id) => { setSiteDashId(id); setView("dashboard_site"); setMobileNavOpen(false); };

  const NAV = [
    { id: "accueil", label: "Accueil", icon: LayoutDashboard, show: isSiteRestricted },
    { id: "dashboard", label: "Tableau de bord", icon: LayoutDashboard, show: !perms.isTotalEnergiesOnly && !isSiteRestricted },
    { id: "dashboard_site", label: "Tableau de bord par site", icon: Factory, show: !perms.isTotalEnergiesOnly },
    { id: "dashboard_lub", label: "Tableau de bord lubrifiants", icon: Fuel, show: !perms.isTotalEnergiesOnly && sites.some((s) => LUBRICANT_SITE_IDS.includes(s.id) && s.active !== false && (!(profile?.assignedSiteIds || []).length || (profile?.assignedSiteIds || []).includes(s.id))) },
    { id: "sites", label: "Sites", icon: Factory, show: perms.canManage },
    { id: "saisie", label: "Saisie journalière", icon: ClipboardList, show: !perms.isTotalEnergiesOnly },
    { id: "engins", label: "Saisie par engins", icon: Truck, show: !perms.isTotalEnergiesOnly && sites.some((s) => s.enginsEnabled && s.active !== false && (!(profile?.assignedSiteIds || []).length || (profile?.assignedSiteIds || []).includes(s.id))) },
    { id: "decades", label: "Décades", icon: FileBarChart, show: !perms.isTotalEnergiesOnly && !isSiteRestricted },
    { id: "inventaires", label: "Inventaires", icon: ClipboardList, show: !isSiteRestricted || perms.canInventaireOfficiel },
    { id: "inventaire_fin_mois", label: "Inventaire fin de mois", icon: ClipboardList, show: perms.canInventaireOfficiel },
    { id: "vcf", label: "Correction 15°C", icon: Thermometer, show: !perms.isTotalEnergiesOnly && !isSiteRestricted },
    { id: "rapports", label: "Rapports", icon: FileBarChart, show: !perms.isTotalEnergiesOnly },
    // « Documents & suivis » : mêmes droits que les anciens onglets de Rapports.
    ...Object.entries(DOC_PAGES).map(([id, p]) => ({ id, label: p.label, icon: p.icon, show: !perms.isTotalEnergiesOnly && p.allowed({ canManage: perms.canManage, isSiteRestricted }) })),
    { id: "utilisateurs", label: "Utilisateurs", icon: Users, show: perms.canManage },
    { id: "personnalisation", label: "Personnalisation", icon: Palette, show: perms.canManage },
    { id: "historique", label: "Historique", icon: History, show: perms.canManage },
    { id: "reunions", label: "Réunions", icon: Users, show: true },
    { id: "stock_jour", label: "Situation du jour", icon: ClipboardList, show: true },
  ].filter((n) => n.show);
  const viewTitle = NAV.find((n) => n.id === view)?.label || "";
  // Regroupement purement visuel de la même liste NAV, pour une barre latérale organisée par
  // thème plutôt qu'une liste plate — aucune page ni fonctionnalité nouvelle, juste un
  // classement plus clair : Opérations, Documents & suivis, Rapports, Administration.
  const NAV_GROUPS = [
    { label: "Opérations", ids: ["accueil", "dashboard", "dashboard_site", "dashboard_lub", "saisie", "engins", "decades", "inventaires", "inventaire_fin_mois", "vcf"] },
    { label: "Documents & suivis", ids: ["doc_expositions", "doc_bons", "doc_transferts", "doc_bilan_sap", "doc_lubrifiants"] },
    { label: null, ids: ["rapports"] },
    { label: null, ids: ["reunions"] },
    { label: null, ids: ["stock_jour"] },
    { label: "Administration", ids: ["sites", "utilisateurs", "personnalisation", "historique"] },
  ].map((g) => ({ ...g, items: g.ids.map((id) => NAV.find((n) => n.id === id)).filter(Boolean) })).filter((g) => g.items.length > 0);
  useEffect(() => { if (perms.isTotalEnergiesOnly && view === "dashboard") setView("inventaires"); }, [perms.isTotalEnergiesOnly]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => { if (isSiteRestricted && view === "dashboard") setView("accueil"); }, [isSiteRestricted]); // eslint-disable-line react-hooks/exhaustive-deps
  // Adresse <-> écran. 1) Écran non autorisé pour ce compte (lien partagé…) : retour à l'écran d'accueil du compte.
  useEffect(() => {
    if (!session || !profile || loading) return;
    if (NAV.some((n) => n.id === view)) return;
    setView(perms.isTotalEnergiesOnly ? "inventaires" : isSiteRestricted ? "accueil" : "dashboard");
  }, [session, profile, loading, view, NAV.length]); // eslint-disable-line react-hooks/exhaustive-deps
  // 2) L'adresse suit l'écran (une entrée d'historique par changement d'écran).
  useEffect(() => {
    if (!session || !profile || loading || adresseAvecJeton()) return;
    try {
      const chemin = cheminDeVue(view);
      if (chemin !== "/" && window.location.pathname !== chemin) window.history.pushState({ view }, "", chemin);
      const t = NAV.find((n) => n.id === view)?.label;
      document.title = t ? `${t} — SOMIP Stock` : "SOMIP — Stock Gasoil";
    } catch (e) { /* adresse facultative */ }
  }, [view, session, profile, loading]); // eslint-disable-line react-hooks/exhaustive-deps
  // 3) Bouton Précédent / Suivant du navigateur.
  useEffect(() => {
    const surRetour = () => { const v = vueDuChemin(window.location.pathname); if (v) setView(v); };
    window.addEventListener("popstate", surRetour);
    return () => window.removeEventListener("popstate", surRetour);
  }, []);

  if (!SUPABASE_CONFIGURED) {
    return (
      <div style={{ display: "flex", alignItems: "center", justifyContent: "center", height: "100%", minHeight: 480, background: C.bg, fontFamily: "Inter, sans-serif", padding: 24, textAlign: "center" }}>
        <div>
          <CloudOff size={28} color={C.warning} />
          <h2 style={{ margin: "12px 0 6px" }}>Configuration manquante</h2>
          <p style={{ color: C.sub, maxWidth: 420 }}>
            Les clés Supabase (VITE_SUPABASE_URL et VITE_SUPABASE_ANON_KEY) ne sont pas définies. Ajoute-les dans les variables d'environnement du projet puis redéploie.
          </p>
        </div>
      </div>
    );
  }

  if (authLoading) {
    return (
      <div style={{ display: "flex", alignItems: "center", justifyContent: "center", height: "100%", minHeight: 480, background: C.bg }}>
        <Loader2 size={22} style={{ animation: "somipSpin .8s linear infinite" }} color={C.sub} />
        <style>{`@keyframes somipSpin { to { transform: rotate(360deg); } }`}</style>
      </div>
    );
  }

  if (!session) return <AuthScreen mode={mode} onToggleTheme={toggleTheme} />;

  if (loadError) {
    return (
      <div style={{ display: "flex", alignItems: "center", justifyContent: "center", height: "100%", minHeight: 480, background: C.bg, fontFamily: "Inter, sans-serif", padding: 24 }}>
        <div style={{ textAlign: "center", maxWidth: 420 }}>
          <AlertCircle size={26} color={C.danger} />
          <h2 style={{ margin: "12px 0 6px", fontSize: 16 }}>Impossible de charger les données</h2>
          <p style={{ color: C.sub, fontSize: 13, marginBottom: 16 }}>{loadError}</p>
          <button className="somip-btn somip-btn-primary" onClick={() => { setLoading(true); setLoadError(null); setRetryKey((k) => k + 1); }}>
            <RotateCcw size={15} /> Réessayer
          </button>
        </div>
      </div>
    );
  }

  if (!profile || loading) {
    return (
      <div style={{ display: "flex", alignItems: "center", justifyContent: "center", height: "100%", minHeight: 480, background: C.bg, fontFamily: "Inter, sans-serif" }}>
        <div style={{ textAlign: "center", color: C.sub }}>
          <Loader2 size={22} style={{ animation: "somipSpin .8s linear infinite" }} />
          <div style={{ marginTop: 10, fontSize: 13, fontWeight: 600 }}>Chargement des données SOMIP...</div>
        </div>
        <style>{`@keyframes somipSpin { to { transform: rotate(360deg); } }`}</style>
      </div>
    );
  }

  return (
    <div className="somip-app" style={{ display: "flex", height: "100%", minHeight: 640, background: C.bg }}>
      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700;800&family=IBM+Plex+Mono:wght@500;600&display=swap');
        .somip-app * { box-sizing: border-box; }
        .somip-app { font-family: 'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, sans-serif; color: ${C.ink}; }
        .somip-mono { font-family: 'IBM Plex Mono', 'SFMono-Regular', Menlo, Consolas, monospace; font-variant-numeric: tabular-nums; }
        .somip-scroll { overflow-y: auto; }
        .somip-scroll::-webkit-scrollbar { width: 8px; height: 8px; }
        .somip-scroll::-webkit-scrollbar-thumb { background: ${C.border}; border-radius: 4px; }
        .somip-nav-section { color:#6F869C; font-size:10.5px; font-weight:700; letter-spacing:.09em; text-transform:uppercase; padding:16px 14px 6px; }
        .somip-nav-item { display:flex; align-items:center; gap:10px; padding:10px 12px; border-radius:6px; color:#B4C2CF; cursor:pointer; font-size:13.5px; font-weight:600; background:transparent; border:none; width:100%; text-align:left; font-family:inherit; transition: background .12s ease, color .12s ease; position:relative; }
        .somip-nav-item:hover { background: rgba(255,255,255,0.07); color:#fff; }
        .somip-nav-item.active { background: ${ACCENT}; color:${ACCENT_INK}; }
        .somip-nav-item.active::before { display:none; }
        .somip-btn { display:inline-flex; align-items:center; justify-content:center; gap:6px; padding:10px 16px; border-radius:6px; font-size:13.5px; font-weight:700; cursor:pointer; border:1px solid transparent; transition:opacity .12s ease; font-family:inherit; }
        .somip-btn:hover { opacity:0.92; }
        .somip-btn:disabled { opacity:0.45; cursor:not-allowed; }
        .somip-btn-primary { background:${ACCENT}; color:${ACCENT_INK}; }
        .somip-btn-secondary { background:${C.card2}; color:${C.ink}; border-color:${C.border}; }
        .somip-btn-ghost { background:${C.card2}; color:${C.ink}; border-color:${C.border}; }
        .somip-btn-ghost:hover { background:${C.bgAlt}; opacity:1; }
        .somip-input, .somip-select, .somip-textarea { width:100%; padding:10px 11px; border-radius:6px; border:1.5px solid ${C.border}; font-size:14px; font-family:inherit; color:${C.ink}; background:${C.inputBg}; color-scheme:${C.bg === "#0A1522" ? "dark" : "light"}; }
        .somip-input::placeholder, .somip-textarea::placeholder { color:${C.sub}; opacity:.7; }
        .somip-input:focus, .somip-select:focus, .somip-textarea:focus { outline:none; border-color:${ACCENT}; box-shadow:0 0 0 3px rgba(242,176,30,0.22); }
        .somip-label { font-size:11px; font-weight:700; letter-spacing:.06em; text-transform:uppercase; color:${C.sub}; margin-bottom:5px; display:block; }
        .somip-table { width:100%; border-collapse:collapse; }
        .somip-table th { text-align:left; font-size:10.5px; font-weight:700; letter-spacing:.07em; text-transform:uppercase; color:${C.sub}; padding:11px 12px; border-bottom:1.5px solid ${C.border}; white-space:nowrap; }
        .somip-table td { padding:11px 12px; font-size:13px; border-bottom:1px solid ${C.borderLight}; }
        .somip-table tr:hover td { background:${C.card2}; }
        .somip-table tr:last-child td { border-bottom:none; }
        .somip-panel { background:${C.card}; border:1px solid ${C.border}; border-radius:8px; box-shadow: ${C.cardShadow}; }
        .somip-tab { padding:8px 16px; border-radius:6px; font-size:13px; font-weight:700; cursor:pointer; border:1.5px solid ${C.border}; background:${C.card}; color:${C.sub}; font-family:inherit; }
        .somip-tab:hover { border-color:${ACCENT}; color:${C.ink}; }
        .somip-tab.active { background:${ACCENT}; color:${ACCENT_INK}; border-color:${ACCENT}; }
        .somip-hatch { height: 7px; flex-shrink: 0; background: repeating-linear-gradient(135deg, #F2C200 0 10px, #111 10px 20px); }
        .somip-header-logo { display: none; }
        .somip-fade { animation: none; }
        @keyframes somipFade { from { opacity:0; transform:translateY(4px);} to {opacity:1; transform:none;} }
        @keyframes somipSpin { to { transform: rotate(360deg); } }

        /* ---- Fond animé (CSS pur, sans image) — dégradé très pâle aux couleurs SOMIP qui se
        déplace lentement, et vagues qui ondulent doucement en bas de l'écran. Respecte
        "réduire les animations" (dégradé et vagues restent fixes dans ce cas) et s'allège sur
        téléphone (une seule vague animée, au lieu de deux, pour économiser la batterie). ---- */
        /* Taille de dégradé FIXE en pixels (pas en %) : à largeur d'écran réelle (souvent
        1400-2000px), un dégradé en % s'étire tellement que ses couleurs deviennent invisibles.
        Une taille fixe garantit la même variation de couleur visible quelle que soit la largeur. */
        @keyframes somipBgDrift { 0%, 100% { background-position: 0% 50%; } 50% { background-position: 100% 50%; } }
        .somip-animated-bg { background-color: ${C.bg}; background-image: none; }
        .somip-wave-a, .somip-wave-b, .somip-navy-animated-overlay { display: none !important; }
        @keyframes somipWaveA { from { transform: translateX(0); } to { transform: translateX(-50%); } }
        @keyframes somipWaveB { from { transform: translateX(-50%); } to { transform: translateX(0); } }
        .somip-wave-a { animation: somipWaveA 46s linear infinite; }
        .somip-wave-b { animation: somipWaveB 64s linear infinite; }
        /* Barre latérale : variation TRÈS discrète, bleu uniquement (jamais d'orange — un ton
        chaud contraste davantage avec le texte gris pâle du menu et nuit à sa lisibilité à
        certaines phases de l'animation). Fondu doux, jamais de bande nette. */
        @keyframes somipNavyDrift { 0%, 100% { background-position: 0% 0%; } 50% { background-position: 100% 100%; } }
        @media (prefers-reduced-motion: no-preference) {
        }
        @media (prefers-reduced-motion: reduce) {
          .somip-animated-bg, .somip-wave-a, .somip-wave-b, .somip-navy-animated-overlay { animation: none !important; }
        }
        @media (max-width: 860px) {
          .somip-wave-b { display: none; }
          .somip-animated-bg { background-size: 700px 700px; }
        }
        .somip-print-only { display: none; }
        .somip-mobile-toggle { display: none; }
        .somip-mobile-backdrop { position: fixed; inset: 0; background: rgba(6,15,25,0.55); backdrop-filter: blur(1px); z-index: 35; }
        .somip-kpi-card { }
        @media (max-width: 860px) {
          .somip-mobile-toggle { display: inline-flex !important; }
          .somip-mobile-toggle-desktop { display: none !important; }
          .somip-sidebar { position: fixed !important; top: 0; left: 0; bottom: 0; width: 226px !important; z-index: 40; transform: translateX(-105%); transition: transform .22s ease; box-shadow: 6px 0 28px rgba(0,0,0,0.28); }
          .somip-sidebar.open { transform: translateX(0); }
          .somip-header { padding: 12px 14px !important; }
          .somip-header-logo { display: flex !important; }
          .somip-scroll { padding: 14px !important; }
        }
        @media print {
          .somip-no-print, .somip-sidebar, .somip-header { display: none !important; }
          .somip-print-only { display: block !important; }
          .somip-scroll { overflow: visible !important; height: auto !important; padding: 0 !important; }
          body, .somip-app { background: #fff !important; }
          .somip-panel { border: none !important; box-shadow: none !important; }
        }
      `}</style>

      {mobileNavOpen && <div className="somip-mobile-backdrop" onClick={() => setMobileNavOpen(false)} />}

      {/* Sidebar */}
      <aside className={`somip-sidebar ${mobileNavOpen ? "open" : ""}`} style={{ width: sidebarCollapsed ? 76 : 226, transition: "width .18s ease", background: `linear-gradient(180deg, ${C.navy}, ${C.navyLight})`, display: "flex", flexDirection: "column", padding: "20px 14px", flexShrink: 0, position: "relative", overflow: "hidden" }}>
        <div className="somip-navy-animated-overlay" style={{ opacity: 0.5 }} />
        <div style={{ display: "flex", alignItems: "center", gap: 9, padding: "0 6px 22px", overflow: "hidden" }}>
          {settings.logoUrl ? (
            <img src={settings.logoUrl} alt="Logo SOMIP" style={{ width: 40, height: 40, borderRadius: 6, objectFit: "contain", background: "#fff", padding: 3, flexShrink: 0 }} />
          ) : (
            <div style={{ width: 40, height: 40, borderRadius: 6, background: ACCENT, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}>
              <Fuel size={20} color={ACCENT_INK} />
            </div>
          )}
          {!sidebarCollapsed && (
            <div style={{ whiteSpace: "nowrap" }}>
              <div style={{ color: "#fff", fontWeight: 800, fontSize: 16, letterSpacing: 0.4 }}>SOMIP</div>
              <div style={{ color: "#8CA0B4", fontSize: 10, fontWeight: 500 }}>La technologie des fluides</div>
            </div>
          )}
          <button className="somip-mobile-toggle" onClick={() => setMobileNavOpen(false)} style={{ marginLeft: "auto", border: "none", background: "none", cursor: "pointer", color: "#fff" }}>
            <X size={20} />
          </button>
        </div>
        <nav className="somip-scroll" style={{ display: "flex", flexDirection: "column", gap: 3, overflowX: "hidden" }}>
          {NAV_GROUPS.map((g, gi) => (
            <React.Fragment key={gi}>
              {g.label && !sidebarCollapsed && <div className="somip-nav-section">{g.label}</div>}
              {g.label && sidebarCollapsed && <div style={{ height: 1, background: "rgba(255,255,255,0.08)", margin: "10px 8px" }} />}
              {!g.label && gi > 0 && <div style={{ height: 1, background: "rgba(255,255,255,0.08)", margin: sidebarCollapsed ? "10px 8px" : "10px 6px" }} />}
              {g.items.map((n) => (
                <button key={n.id} className={`somip-nav-item ${view === n.id ? "active" : ""}`} onClick={() => { setView(n.id); setMobileNavOpen(false); }} title={sidebarCollapsed ? n.label : undefined} style={sidebarCollapsed ? { justifyContent: "center" } : undefined}>
                  <n.icon size={16} />{!sidebarCollapsed && n.label}
                </button>
              ))}
            </React.Fragment>
          ))}
        </nav>
        <div style={{ flex: 1 }} />
        <button className="somip-nav-item" onClick={signOut} title={sidebarCollapsed ? "Se déconnecter" : undefined} style={sidebarCollapsed ? { justifyContent: "center" } : undefined}>
          <LogOut size={16} /> {!sidebarCollapsed && "Se déconnecter"}
        </button>
        <button
          className="somip-mobile-toggle-desktop"
          onClick={() => setSidebarCollapsed((v) => !v)}
          title={sidebarCollapsed ? "Déplier le menu" : "Réduire le menu"}
          style={{ display: "flex", alignItems: "center", justifyContent: "center", gap: 8, marginTop: 10, border: "1px solid rgba(255,255,255,0.12)", background: "rgba(255,255,255,0.04)", borderRadius: 9, color: "#8CA0B4", cursor: "pointer", padding: "7px 12px", fontSize: 12 }}
        >
          {sidebarCollapsed ? <ChevronsRight size={15} /> : <><ChevronsLeft size={15} /> Réduire</>}
        </button>
        {!sidebarCollapsed && <div style={{ color: "#5C7288", fontSize: 10.5, padding: "10px 6px 0" }}>SOMIP — technologie des fluides</div>}
      </aside>

      {/* Main */}
      <div style={{ flex: 1, display: "flex", flexDirection: "column", minWidth: 0 }}>
        <header className="somip-header" style={{ padding: "14px 28px", background: "#0D1B2C", color: "#E9EFF5", display: "flex", alignItems: "center", justifyContent: "space-between", gap: 16, flexWrap: "wrap" }}>
          <div style={{ display: "flex", alignItems: "center", gap: 12 }}>
            <button className="somip-mobile-toggle" onClick={() => setMobileNavOpen(true)} style={{ border: "none", background: "none", cursor: "pointer", padding: 4, color: "#E9EFF5" }}>
              <Menu size={22} />
            </button>
            <div className="somip-header-logo" style={{ alignItems: "center", justifyContent: "center", width: 36, height: 36, borderRadius: 6, background: settings.logoUrl ? "#fff" : ACCENT, flexShrink: 0 }}>
              {settings.logoUrl ? <img src={settings.logoUrl} alt="Logo SOMIP" style={{ width: 32, height: 32, objectFit: "contain" }} /> : <Fuel size={19} color={ACCENT_INK} />}
            </div>
            <div>
              <h1 style={{ margin: 0, fontSize: 18, fontWeight: 800, color: "#E9EFF5" }}>{viewTitle}</h1>
              <div style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap" }}>
                <SyncIndicator status={syncStatus} lastSync={lastSync} />
                {isOfflineStart && (
                  <button type="button" onClick={() => setShowOfflineDetail((v) => !v)} data-testid="badge-offline" title="Touche pour voir la cause"
                    style={{ display: "inline-flex", alignItems: "center", gap: 4, fontSize: 11, fontWeight: 700, color: C.danger, background: "rgba(224,82,79,0.18)", padding: "2px 8px", borderRadius: 12, border: "none", cursor: "pointer", fontFamily: "inherit" }}>
                    <CloudOff size={11} /> Hors-connexion — données en cache <span style={{ fontWeight: 400 }}>{showOfflineDetail ? "▲" : "▼ cause"}</span>
                  </button>
                )}
                {isOfflineStart && showOfflineDetail && (() => {
                  let diag = null; try { diag = JSON.parse(localStorage.getItem("somip_startup_diag") || "null"); } catch (e) { diag = null; }
                  return (
                    <div data-testid="offline-detail" style={{ flexBasis: "100%", fontSize: 11.5, lineHeight: 1.45, color: C.muted || "#555", background: "rgba(224,82,79,0.10)", border: "1px solid #F2D4D4", borderRadius: 8, padding: "6px 10px" }}>
                      <div><b>Cause :</b> {offlineReason || "non déterminée (état antérieur à ce diagnostic)"}.</div>
                      {diag && <div><b>Dernier chargement complet réussi :</b> {(diag.totalMs / 1000).toFixed(1)} s{diag.plusLent ? ` (le plus lent : ${diag.plusLent}, ${diag.plusLentMs} ms)` : ""}, le {new Date(diag.at).toLocaleString("fr-FR")}.</div>}
                      {session?.isOfflineFallback && <div>Nouvelle tentative automatique de connexion toutes les 20 secondes.</div>}
                    </div>
                  );
                })()}
                {offlineQueueCount > 0 && (
                  <span style={{ display: "inline-flex", alignItems: "center", gap: 4, fontSize: 11, fontWeight: 700, color: C.warning, background: "rgba(242,176,30,0.18)", padding: "2px 8px", borderRadius: 12 }}>
                    <CloudOff size={11} /> {offlineQueueCount} en attente
                  </span>
                )}
              </div>
            </div>
          </div>
          <div style={{ display: "flex", alignItems: "center", gap: 14 }}>
            <div style={{ fontSize: 12.5, color: "#9DB0C3", textAlign: "right", display: window.innerWidth > 640 ? "block" : "none" }}>
              {new Date().toLocaleDateString("fr-FR", { weekday: "long", day: "numeric", month: "long", year: "numeric" })}
            </div>
            <div style={{ width: 1, height: 30, background: "#223A52", display: window.innerWidth > 640 ? "block" : "none" }} />
            <button
              type="button" onClick={toggleTheme} data-testid="theme-toggle"
              title={theme === "light" ? "Passer en mode sombre" : "Passer en mode clair"} aria-label="Basculer entre mode clair et mode sombre"
              style={{ width: 36, height: 36, borderRadius: 6, border: "1px solid #223A52", background: "#112033", display: "flex", alignItems: "center", justifyContent: "center", cursor: "pointer", color: ACCENT }}
            >
              {theme === "light" ? <Moon size={16} /> : <Sun size={16} />}
            </button>
            {!perms.isTotalEnergiesOnly && (
              <button
                onClick={() => setView(isSiteRestricted ? "accueil" : "dashboard")}
                title="Alertes"
                style={{ position: "relative", width: 36, height: 36, borderRadius: 6, border: "1px solid #223A52", background: "#112033", display: "flex", alignItems: "center", justifyContent: "center", cursor: "pointer", color: "#9DB0C3" }}
              >
                <AlertTriangle size={16} />
              </button>
            )}
            <div style={{ display: "flex", alignItems: "center", gap: 9 }}>
              <div style={{ width: 34, height: 34, borderRadius: "50%", background: ACCENT, color: ACCENT_INK, display: "flex", alignItems: "center", justifyContent: "center", fontWeight: 800, fontSize: 13, flexShrink: 0 }}>
                {currentUserName.trim().slice(0, 1).toUpperCase()}
              </div>
              <div style={{ fontSize: 12, textAlign: "left" }}>
                <div style={{ fontWeight: 700, color: "#E9EFF5" }}>{currentUserName}</div>
                <Badge color={isAdmin ? C.orange : C.blue}>{isAdmin ? "Administrateur" : ROLE_LABELS[currentRole]}</Badge>
              </div>
            </div>
          </div>
        </header>
        <div className="somip-hatch somip-no-print" />

        {notice && (
          <div className="somip-no-print" style={{
            display: "flex", alignItems: "center", justifyContent: "space-between", gap: 12,
            padding: "10px 20px", fontSize: 13, fontWeight: 600,
            background: noticeType === "error" ? "rgba(224,82,79,0.16)" : "rgba(52,194,122,0.16)",
            color: noticeType === "error" ? C.danger : C.success,
            borderBottom: `1px solid ${noticeType === "error" ? "rgba(224,82,79,0.4)" : "rgba(52,194,122,0.4)"}`,
          }}>
            <span>{notice}</span>
            <button onClick={() => setNotice(null)} style={{ border: "none", background: "none", cursor: "pointer", color: "inherit", flexShrink: 0 }}>
              <X size={16} />
            </button>
          </div>
        )}

        <div className="somip-scroll somip-animated-bg" style={{ flex: 1, padding: "24px 28px", position: "relative" }}>
          <div style={{ position: "absolute", inset: 0, overflow: "hidden", pointerEvents: "none" }}>
            {/* Vague 1 : chemin dupliqué deux fois côte à côte (largeur 200%), qui glisse vers la
            gauche en boucle infinie et parfaitement fluide (translateX(0) -> translateX(-50%)). */}
            <svg className="somip-wave-a" style={{ position: "absolute", left: 0, bottom: 0, width: "200%", height: 220, opacity: 0.06 }} viewBox="0 0 2880 220" preserveAspectRatio="none">
              <path d="M0,120 C200,180 320,60 520,100 C720,140 800,40 1020,80 C1220,116 1300,60 1440,100 C1640,180 1760,60 1960,100 C2160,140 2240,40 2460,80 C2660,116 2740,60 2880,100 L2880,220 L0,220 Z" fill={C.blue} />
            </svg>
            {/* Vague 2 : même principe, sens et vitesse différents, masquée sur téléphone pour
            rester légère (voir la media query dans le style global). */}
            <svg className="somip-wave-b" style={{ position: "absolute", left: 0, bottom: 0, width: "200%", height: 220, opacity: 0.05 }} viewBox="0 0 2880 220" preserveAspectRatio="none">
              <path d="M0,160 C220,110 380,190 600,150 C820,110 940,180 1160,150 C1300,130 1380,150 1440,160 C1660,110 1820,190 2040,150 C2260,110 2380,180 2600,150 C2740,130 2820,150 2880,160 L2880,220 L0,220 Z" fill={C.orange} />
            </svg>
          </div>
          <div style={{ position: "relative", zIndex: 1 }}>
          {view === "accueil" && <SiteHomeView sites={sitesR} movements={movementsR} inventaires={inventairesR} stockOf={stockOf} assignedSiteIds={profile?.assignedSiteIds || []} onOpenSite={openSiteDashboard} />}
          {view === "dashboard" && <Dashboard sites={sitesR} movements={movementsR} inventaires={inventairesR} stockOf={stockOf} purgeDemoMovements={purgeDemoMovements} canManage={perms.canManage} truckAssignments={truckAssignments} onOpenSite={openSiteDashboard} />}
          {view === "dashboard_lub" && <LubricantsDashboardView sites={sitesR} movements={movementsR} inventaires={inventairesR} productStocks={productStocks} stockOf={stockOf} assignedSiteIds={profile?.assignedSiteIds || []} siteId={lubDashSiteId} onSelectSite={setLubDashSiteId} />}
          {view === "dashboard_site" && <SiteDashboardView sites={sites} movements={movements} inventaires={inventaires} stockOf={stockOf} truckAssignments={truckAssignments} assignedSiteIds={profile?.assignedSiteIds || []} siteId={siteDashId} onSelectSite={setSiteDashId} />}
          {view === "sites" && perms.canManage && <SitesView sites={sites} movements={movements} inventaires={inventaires} stockOf={stockOf} addSite={addSite} editSite={editSite} removeSite={removeSite} toggleSiteActive={toggleSiteActive} productStocks={productStocks} saveProductStock={saveProductStock} truckAssignments={truckAssignments} assignTruck={assignTruck} siteMeters={siteMeters} addSiteMeter={addSiteMeter} removeSiteMeter={removeSiteMeter} siteTanks={siteTanks} addSiteTank={addSiteTank} removeSiteTank={removeSiteTank} siteDepotageMeters={siteDepotageMeters} addSiteDepotageMeter={addSiteDepotageMeter} removeSiteDepotageMeter={removeSiteDepotageMeter} toggleSiteEnginsEnabled={toggleSiteEnginsEnabled} setSiteEnginsSource={setSiteEnginsSource} applyEnginsGroup={applyEnginsGroup} siteEngins={siteEngins} addSiteEngin={addSiteEngin} importSiteEngins={importSiteEngins} removeSiteEngin={removeSiteEngin} setSitePhoto={setSitePhoto} />}
          {view === "engins" && <EnginEntryView sites={sitesR} siteEngins={siteEngins} enginEntries={enginEntries} addEnginEntry={addEnginEntry} deleteEnginEntry={deleteEnginEntry} canWrite={perms.canWrite} assignedSiteIds={profile?.assignedSiteIds || []} />}
          {view === "saisie" && <DailyEntryView sites={sites} movements={movements} inventaires={inventaires} productStocks={productStocks} siteMeters={siteMeters} saveProductStock={saveProductStock} addMovement={addMovement} addInventaire={addInventaire} deleteMovement={deleteMovement} editMovementTempDensite={editMovementTempDensite} updateSortie={updateSortie} deleteInventaire={deleteInventaire} refreshSiteDate={refreshSiteDate} settings={settings} canWrite={perms.canWrite} canManage={perms.canManage} assignedSiteIds={profile?.assignedSiteIds} truckAssignments={truckAssignments} />}
          {(view === "inventaires" || (view === "inventaire_fin_mois" && perms.canInventaireOfficiel)) && <InventairesView key={view} initialTab={view === "inventaire_fin_mois" ? "officiel" : undefined} finMois={view === "inventaire_fin_mois"} sites={sitesR} inventaires={inventairesR} movements={movementsR} truckAssignments={truckAssignments} stockOf={stockOf} stockOf15={stockOf15} addInventaire={addInventaire} addMovement={addMovement} deleteInventaire={deleteInventaire} settings={settings} updateSettings={updateSettings} canWrite={perms.canWrite} canManage={perms.canManage} canInventaireOfficiel={perms.canInventaireOfficiel} inventairesOfficiels={inventairesOfficiels} addInventaireOfficiel={addInventaireOfficiel} editInventaireOfficiel={editInventaireOfficiel} deleteInventaireOfficiel={deleteInventaireOfficiel} siteTanks={siteTanks} siteDepotageMeters={siteDepotageMeters} siteMeters={siteMeters} signInventaireOfficiel={signInventaireOfficiel} canSignSomip={perms.canSignSomip} canSignOperateur={perms.canSignOperateur} canSignTotal={perms.canSignTotal} isTotalEnergiesOnly={perms.isTotalEnergiesOnly} productStocks={productStocks} assignedSiteIds={profile?.assignedSiteIds || []} />}
          {view === "decades" && !perms.isTotalEnergiesOnly && !isSiteRestricted && <DecadesView C={C} canManage={perms.canManage} currentUserName={currentUserName} flash={flash} appendAudit={appendAudit} uploadPhotos={uploadPhotos} resizeImageFile={resizeImageFile} />}
          {view === "vcf" && <VcfView />}
          {view.startsWith("doc_") && <DocumentsPage key={view} page={view} petroMovements={movementsPetro} sites={sitesR} movements={movementsR} inventaires={inventairesR} productStocks={productStocks} truckAssignments={truckAssignments} canManage={perms.canManage} isSiteRestricted={isSiteRestricted} assignedSiteIds={profile?.assignedSiteIds || []} editMovementTempDensite={editMovementTempDensite} bilanPresentations={bilanPresentations} bilanPresStatus={bilanPresStatus} saveBilanPresentation={saveBilanPresentation} objectifFreinte={settings.objectifFreinte} presenterName={currentUserName} appendAudit={appendAudit} flash={flash} addMovement={addMovement} deleteMovement={deleteMovement} updateTransfert={updateTransfert} />}
          {view === "rapports" && <ReportsView sites={sitesR} movements={movementsR} inventaires={inventairesR} productStocks={productStocks} truckAssignments={truckAssignments} settings={settings} stockOf={stockOf} canManage={perms.canManage} isSiteRestricted={isSiteRestricted} assignedSiteIds={profile?.assignedSiteIds || []} />}
          {view === "utilisateurs" && perms.canManage && <UsersView isAdmin={isAdmin} toggleUserAdmin={toggleUserAdmin} profiles={profiles} updateUserRole={updateUserRole} updateUserSites={updateUserSites} toggleUserActive={toggleUserActive} sites={sitesR} session={session} />}
          {view === "personnalisation" && perms.canManage && <BrandingView settings={settings} updateTheme={updateTheme} />}
          {view === "historique" && perms.canManage && <HistoryView audit={audit} />}
          {view === "reunions" && <ReunionsView canManage={perms.canManage} currentUserName={currentUserName} sites={sitesR} />}
          {view === "stock_jour" && <StockDuJourView sites={sitesR} movements={movementsR} inventaires={inventairesR} stockOf={stockOf} assignedSiteIds={profile?.assignedSiteIds || []} />}
          </div>
        </div>
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Dashboard                                                            */
/* ------------------------------------------------------------------ */
/* ---- Bandeau d'accueil : diaporama des photos de sites (ou bandeau SOMIP à défaut) ---- */
function SitesHero({ sites, movements, inventaires, canManage, onOpenSite }) {
  const [failed, setFailed] = useState({});
  const withPhoto = sites.filter((s) => s.photoUrl && s.active !== false && !failed[s.photoUrl]);
  const [idx, setIdx] = useState(0);
  const reducedMotion = typeof window !== "undefined" && window.matchMedia && window.matchMedia("(prefers-reduced-motion: reduce)").matches;
  useEffect(() => {
    if (withPhoto.length < 2 || reducedMotion) return undefined;
    const t = setInterval(() => setIdx((i) => i + 1), 6500);
    return () => clearInterval(t);
  }, [withPhoto.length, reducedMotion]);

  const wrap = { position: "relative", borderRadius: 8, overflow: "hidden", marginBottom: 20, border: `1px solid ${C.border}` };

  if (withPhoto.length === 0) {
    return (
      <div className="somip-no-print" style={{ ...wrap, padding: "22px 24px", background: C.card, borderLeft: `4px solid ${ACCENT}`, color: C.ink }}>
        <div style={{ position: "relative" }}>
          <div style={{ fontSize: 22, fontWeight: 800 }}>Gestion de Stock SOMIP</div>
          <div style={{ fontSize: 13.5, opacity: 0.85, marginTop: 4 }}>La technologie des fluides.</div>
          {canManage && <div style={{ fontSize: 12, opacity: 0.7, marginTop: 10 }}>Astuce : ajoute une photo à chaque site depuis la page Sites (icône image) pour animer cette page.</div>}
        </div>
      </div>
    );
  }

  const n = withPhoto.length;
  const current = withPhoto[((idx % n) + n) % n];
  const stock = movements && inventaires ? stockThroughDate(current, movements, todayStr(), inventaires) : null;
  const fill = stock !== null && current.capacity ? Math.round((stock / current.capacity) * 100) : null;
  const go = (delta) => setIdx((i) => i + delta);
  const arrow = { position: "absolute", top: "50%", transform: "translateY(-50%)", width: 32, height: 32, borderRadius: "50%", border: "none", background: "rgba(10,31,51,0.45)", color: "#fff", cursor: "pointer", fontSize: 18, lineHeight: 1, display: "flex", alignItems: "center", justifyContent: "center" };

  return (
    <div className="somip-no-print" style={{ ...wrap, height: "clamp(150px, 24vw, 240px)", background: C.navy }}>
      <img
        key={current.photoUrl}
        src={current.photoUrl}
        alt={current.name}
        onError={() => setFailed((f) => ({ ...f, [current.photoUrl]: true }))}
        style={{ position: "absolute", inset: 0, width: "100%", height: "100%", objectFit: "cover", animation: "somipFade .7s ease" }}
      />
      <div style={{ position: "absolute", inset: 0, background: "linear-gradient(180deg, rgba(6,20,34,0.05) 35%, rgba(6,20,34,0.78) 100%)" }} />
      <div style={{ position: "absolute", left: 20, right: 20, bottom: 14, color: "#fff", display: "flex", alignItems: "flex-end", justifyContent: "space-between", gap: 12, flexWrap: "wrap" }}>
        <div>
          <div style={{ fontSize: "clamp(16px, 2.4vw, 22px)", fontWeight: 800, textShadow: "0 2px 8px rgba(0,0,0,0.4)" }}>{current.name}</div>
          {stock !== null && (
            <div className="somip-mono" style={{ fontSize: 12.5, opacity: 0.92, marginTop: 2 }}>
              Stock actuel : {fmt(stock)} L{fill !== null ? ` (${fill} %)` : ""}
            </div>
          )}
          {onOpenSite && (
            <button onClick={() => onOpenSite(current.id)} style={{ marginTop: 8, padding: "5px 12px", borderRadius: 16, border: "1px solid rgba(255,255,255,0.55)", background: "rgba(255,255,255,0.14)", color: "#fff", fontSize: 12, fontWeight: 600, cursor: "pointer" }}>
              Voir le tableau de bord du site →
            </button>
          )}
        </div>
        {n > 1 && (
          <div style={{ display: "flex", gap: 6 }}>
            {withPhoto.map((s, i) => (
              <button key={s.id} onClick={() => setIdx(i)} aria-label={s.name} style={{ width: i === ((idx % n) + n) % n ? 20 : 8, height: 8, borderRadius: 4, border: "none", cursor: "pointer", background: i === ((idx % n) + n) % n ? "#fff" : "rgba(255,255,255,0.5)", transition: "width .2s ease" }} />
            ))}
          </div>
        )}
      </div>
      {n > 1 && <button onClick={() => go(-1)} aria-label="Photo précédente" style={{ ...arrow, left: 10 }}>‹</button>}
      {n > 1 && <button onClick={() => go(1)} aria-label="Photo suivante" style={{ ...arrow, right: 10 }}>›</button>}
    </div>
  );
}

/* ---- Accueil — vue simplifiée pour un compte limité à un ou plusieurs sites ---- */
function SiteHomeView({ sites, movements, inventaires, stockOf, assignedSiteIds, onOpenSite }) {
  const mySites = sites.filter((s) => assignedSiteIds.includes(s.id));
  const today = todayStr();
  const yesterday = (() => { const d = new Date(); d.setDate(d.getDate() - 1); return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`; })();
  // Même alerte que le Tableau de bord du Superviseur, limitée aux sites/camions de ce compte :
  // à partir de 6h00, signale l'absence de Stock fin saisi pour la veille — un simple message,
  // pas un tableau. Un camion dont le dernier stock connu était à zéro (hors service) est exclu.
  const missingMySites = new Date().getHours() >= 6
    ? mySites.filter((s) => {
        const hasYesterday = inventaires.some((i) => i.siteId === s.id && (i.product || "gasoil") === "gasoil" && i.date === yesterday);
        if (hasYesterday) return false;
        if (s.isMobile) {
          const lastInv = pickLatestInv(inventaires.filter((i) => i.siteId === s.id && (i.product || "gasoil") === "gasoil"));
          if (!lastInv || Number(lastInv.stockPhysique) === 0) return false;
        }
        return true;
      })
    : [];

  const rows = mySites.map((s) => {
    const stock = stockThroughDate(s, movements, todayStr(), inventaires);
    const fillPct = s.capacity ? Math.round((stock / s.capacity) * 100) : null;
    const hasYesterdayJauge = inventaires.some((i) => i.siteId === s.id && (i.product || "gasoil") === "gasoil" && i.date === yesterday);
    // Perte des 7 derniers jours, jour par jour (pas de cumul) — même règle que l'alerte générale.
    let recentLoss = null;
    let cur = new Date(); cur.setDate(cur.getDate() - 7);
    const end = new Date();
    while (cur <= end) {
      const d = `${cur.getFullYear()}-${pad2(cur.getMonth() + 1)}-${pad2(cur.getDate())}`;
      const stockDebut = stockBeforeDate(s, movements, d, inventaires);
      const dayMovs = movements.filter((m) => m.siteId === s.id && (m.product || "gasoil") === "gasoil" && m.date === d);
      const reception = sumQty(dayMovs, ["reception"]);
      const ventes = sumQty(dayMovs, ["sortie"]);
      const chargementLaitiers = s.isMobile ? 0 : sumQty(dayMovs, ["sortie_camion"]);
      const retourCamions = s.isMobile ? 0 : sumQty(dayMovs, ["retour_camion"]);
      const theorique = stockDebut + reception + retourCamions - ventes - chargementLaitiers + sumDelta(dayMovs, ["transfert_camion"]);
      const inv = pickLatestInv(inventaires.filter((i) => i.siteId === s.id && (i.product || "gasoil") === "gasoil" && i.date === d));
      if (inv) {
        const ecart = inv.stockPhysique - theorique;
        if (ecart <= -500 && (!recentLoss || d > recentLoss.date)) recentLoss = { date: d, ecart };
      }
      cur.setDate(cur.getDate() + 1);
    }
    return { site: s, stock, fillPct, hasYesterdayJauge, recentLoss };
  });

  return (
    <div className="somip-fade">
      <SitesHero sites={mySites} movements={movements} inventaires={inventaires} canManage={false} onOpenSite={onOpenSite} />

      {missingMySites.length > 0 && (
        <div className="somip-panel" style={{ padding: "12px 16px", marginBottom: 18, borderLeft: `3px solid ${C.danger}` }}>
          <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 4 }}>
            <AlertTriangle size={16} color={C.danger} />
            <strong style={{ fontSize: 13, color: C.ink }}>Saisie du {yesterday} manquante</strong>
          </div>
          <p style={{ margin: 0, fontSize: 12.5, color: C.sub }}>
            Stock fin non saisi pour : <strong style={{ color: C.ink }}>{missingMySites.map((s) => s.name).join(", ")}</strong>.
          </p>
        </div>
      )}

      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(230px, 1fr))", gap: 12, marginBottom: 18 }}>
        {rows.map((r) => (
          <StatCard key={r.site.id} label={r.site.name} value={fmt(r.stock)} unit="L" accent={C.blue} icon={r.site.isMobile ? Truck : Factory} />
        ))}
      </div>

      {rows.some((r) => r.recentLoss) && (
        <div className="somip-panel" style={{ marginBottom: 18, padding: 18, borderLeft: `4px solid ${C.danger}` }}>
          <h3 style={{ margin: "0 0 12px", fontSize: 14, color: C.danger, display: "flex", alignItems: "center", gap: 8 }}>
            <AlertTriangle size={17} /> Perte de plus de 500 L à vérifier
          </h3>
          <div style={{ display: "flex", flexDirection: "column", gap: 6 }}>
            {rows.filter((r) => r.recentLoss).map((r) => (
              <div key={r.site.id} style={{ display: "flex", justifyContent: "space-between", alignItems: "center", background: C.bg, borderRadius: 6, padding: "8px 12px", fontSize: 13 }}>
                <span><strong>{r.site.name}</strong> — {r.recentLoss.date}</span>
                <span className="somip-mono" style={{ fontWeight: 700, color: C.danger }}>{fmt(r.recentLoss.ecart)} L</span>
              </div>
            ))}
          </div>
        </div>
      )}

      <div className="somip-panel" style={{ padding: 18 }}>
        <h3 style={{ margin: "0 0 14px", fontSize: 14 }}>{mySites.length > 1 ? "Mes sites" : "Mon site"}</h3>
        <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
          {rows.map((r) => (
            <div key={r.site.id} onClick={onOpenSite ? () => onOpenSite(r.site.id) : undefined} title={onOpenSite ? "Ouvrir le tableau de bord de ce site" : undefined} style={{ border: `1px solid ${C.border}`, borderRadius: 10, padding: 14, cursor: onOpenSite ? "pointer" : "default" }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 6 }}>
                <span style={{ fontWeight: 700 }}>{r.site.name} {!r.site.isMobile && <span style={{ color: C.sub, fontWeight: 500 }}>({r.site.code})</span>}</span>
                <span className="somip-mono" style={{ fontWeight: 700, color: C.blue }}>{fmt(r.stock)} L{r.fillPct !== null ? ` (${r.fillPct}%)` : ""}</span>
              </div>
              {!r.hasYesterdayJauge && (
                <p style={{ margin: 0, fontSize: 12, color: C.warning }}>⚠ Stock fin de la veille pas encore saisi.</p>
              )}
            </div>
          ))}
          {rows.length === 0 && <p style={{ fontSize: 13, color: C.sub, margin: 0 }}>Aucun site attribué à ce compte pour l'instant — contacte un Superviseur.</p>}
        </div>
      </div>
    </div>
  );
}

/* ---- Tableau de bord d'un site (ou d'un camion) : vue détaillée, en plus du tableau de bord général ---- */
function SiteDashboardView({ sites, movements, inventaires, stockOf, truckAssignments, assignedSiteIds, siteId, onSelectSite }) {
  const accessible = sites.filter((s) => s.active !== false && (!assignedSiteIds?.length || assignedSiteIds.includes(s.id)));
  const site = accessible.find((s) => s.id === siteId) || accessible[0] || null;
  const [imgFailed, setImgFailed] = useState(false);
  useEffect(() => { setImgFailed(false); }, [site?.id, site?.photoUrl]);

  // Filtre par date : par défaut « aujourd'hui » (vue en direct, strictement comme avant). En
  // choisissant une date passée, toute la page se recale sur cette date : stock recalé sur la
  // dernière jauge connue à cette date, cumuls du mois jusqu'à cette date, courbe des 30 jours
  // qui s'y terminent, camions rattachés à cette date, mouvements de ce jour précis.
  const today = todayStr();
  const [viewDate, setViewDate] = useState(today);
  const isLive = viewDate === today;
  const shiftViewDate = (delta) => {
    const dt = new Date(`${viewDate}T00:00:00`);
    dt.setDate(dt.getDate() + delta);
    setViewDate(`${dt.getFullYear()}-${pad2(dt.getMonth() + 1)}-${pad2(dt.getDate())}`);
  };

  // Calculs regroupés et mémorisés : la synchronisation périodique re-rend souvent la page.
  const d = useMemo(() => {
    if (!site) return null;
    const month = viewDate.slice(0, 7);
    const monthStartD = `${month}-01`;
    const todayD = viewDate;
    const upTo = isLive ? "9999-12-31" : viewDate; // en direct : aucune borne, exactement comme avant
    const gas = movements.filter((m) => m.siteId === site.id && (m.product || "gasoil") === "gasoil");
    const inMonth = gas.filter((m) => m.date.startsWith(month) && m.date <= upTo);
    const receptionsMonth = sumQty(inMonth, ["reception"]);
    const ventesMonth = sumQty(inMonth, ["sortie"]);
    const chargementsMonth = site.isMobile ? 0 : sumQty(inMonth, ["sortie_camion"]);

    // Gain/Perte cumulé du mois : la fonction UNIQUE gainPerteMois (la même que le Tableau de bord général).
    const { ecartCumule, daysWithJauge } = gainPerteMois(site, movements, inventaires, todayD);

    // Courbe du stock en fin de journée sur 30 jours (stock au début du lendemain).
    const trend = [];
    const baseDay = isLive ? new Date() : new Date(`${viewDate}T00:00:00`);
    for (let k = 29; k >= 0; k--) {
      const day = new Date(baseDay); day.setDate(day.getDate() - k);
      const next = new Date(day); next.setDate(next.getDate() + 1);
      const nextStr = `${next.getFullYear()}-${pad2(next.getMonth() + 1)}-${pad2(next.getDate())}`;
      trend.push({ label: `${pad2(day.getDate())}/${pad2(day.getMonth() + 1)}`, stock: Math.round(stockBeforeDate(site, movements, nextStr, inventaires)) });
    }

    const lastInv = pickLatestInv(inventaires.filter((i) => i.siteId === site.id && (i.product || "gasoil") === "gasoil" && i.date <= upTo));
    const yest = new Date(); yest.setDate(yest.getDate() - 1);
    const yestStr = `${yest.getFullYear()}-${pad2(yest.getMonth() + 1)}-${pad2(yest.getDate())}`;
    const hasYesterdayJauge = inventaires.some((i) => i.siteId === site.id && (i.product || "gasoil") === "gasoil" && i.date === yestStr);
    const recent = isLive
      ? movements.filter((m) => m.siteId === site.id).sort((a, b) => (a.date < b.date ? 1 : a.date > b.date ? -1 : (b.createdAt || "").localeCompare(a.createdAt || ""))).slice(0, 10)
      : movements.filter((m) => m.siteId === site.id && m.date === viewDate).sort((a, b) => (b.createdAt || "").localeCompare(a.createdAt || ""));
    const trucksToday = site.isMobile ? [] : trucksAssignedAt(truckAssignments || [], site.id, todayD).map((id) => sites.find((s) => s.id === id)).filter(Boolean);
    return { receptionsMonth, ventesMonth, chargementsMonth, ecartCumule, daysWithJauge, trend, lastInv, hasYesterdayJauge, recent, trucksToday };
  }, [site?.id, site?.isMobile, movements, inventaires, truckAssignments, sites, viewDate, isLive]);

  // Vue « station + camions » (Okouma, Prehomo) : mêmes règles que le rapport Synthèse
  // journalière — Station (site + camion). Les camions sont pris selon leur rattachement à la
  // station À CHAQUE DATE ; leur vente est nette du retour cuve ; leur gain/perte ne compte que
  // les jours où ils ont été jaugés.
  const st = useMemo(() => {
    if (!site || site.isMobile || !LUBRICANT_SITE_IDS.includes(site.id)) return null;
    const month = viewDate.slice(0, 7);
    const monthStartD = `${month}-01`;
    const todayD = viewDate;
    const assignments = truckAssignments || [];
    const cache = {};
    const gasOf = (id) => cache[id] || (cache[id] = movements.filter((m) => m.siteId === id && (m.product || "gasoil") === "gasoil"));
    const perTruck = {};
    let ventesCombinees = 0, siteEcart = 0, trucksEcart = 0;
    let cur = new Date(monthStartD);
    const end = new Date(todayD);
    while (cur <= end) {
      const day = `${cur.getFullYear()}-${pad2(cur.getMonth() + 1)}-${pad2(cur.getDate())}`;
      const dayS = gasOf(site.id).filter((m) => m.date === day);
      const siteStockDebut = stockBeforeDate(site, movements, day, inventaires);
      const ventesDirectes = sumQty(dayS, ["sortie"]);
      const siteTheo = siteStockDebut + sumQty(dayS, ["reception"]) + sumQty(dayS, ["retour_camion"]) - ventesDirectes - sumQty(dayS, ["sortie_camion"]);
      const siteInv = pickLatestInv(inventaires.filter((i) => i.siteId === site.id && (i.product || "gasoil") === "gasoil" && i.date === day));
      if (siteInv) siteEcart += siteInv.stockPhysique - siteTheo;
      let trucksVentes = 0;
      for (const truckId of trucksAssignedAt(assignments, site.id, day)) {
        const truck = sites.find((s) => s.id === truckId);
        if (!truck) continue;
        const dayT = gasOf(truckId).filter((m) => m.date === day);
        const tRecu = sumQty(dayT, ["reception"]);
        const tRaw = sumQty(dayT, ["sortie"]);
        const tVentes = Math.max(0, tRaw - sumQty(dayT, ["retour_cuve_camion"]));
        const tTheo = stockBeforeDate(truck, movements, day, inventaires) + tRecu - tRaw;
        const tInv = pickLatestInv(inventaires.filter((i) => i.siteId === truckId && (i.product || "gasoil") === "gasoil" && i.date === day));
        const row = perTruck[truckId] || (perTruck[truckId] = { site: truck, ventes: 0, recu: 0, ecart: 0, jaugeDays: 0 });
        row.ventes += tVentes; row.recu += tRecu;
        if (tInv) { const e = tInv.stockPhysique - tTheo; row.ecart += e; row.jaugeDays++; trucksEcart += e; }
        trucksVentes += tVentes;
      }
      ventesCombinees += ventesDirectes + trucksVentes;
      cur.setDate(cur.getDate() + 1);
    }
    const attachedToday = trucksAssignedAt(assignments, site.id, todayD);

    // Courbe : stock en fin de journée de la station + des camions rattachés CE jour-là.
    const trend = [];
    const baseDay = isLive ? new Date() : new Date(`${viewDate}T00:00:00`);
    for (let k = 29; k >= 0; k--) {
      const dd = new Date(baseDay); dd.setDate(dd.getDate() - k);
      const nx = new Date(dd); nx.setDate(nx.getDate() + 1);
      const dayStr = `${dd.getFullYear()}-${pad2(dd.getMonth() + 1)}-${pad2(dd.getDate())}`;
      const nextStr = `${nx.getFullYear()}-${pad2(nx.getMonth() + 1)}-${pad2(nx.getDate())}`;
      const camions = trucksAssignedAt(assignments, site.id, dayStr).reduce((a, id) => {
        const t = sites.find((s) => s.id === id);
        return t ? a + stockBeforeDate(t, movements, nextStr, inventaires) : a;
      }, 0);
      trend.push({ label: `${pad2(dd.getDate())}/${pad2(dd.getMonth() + 1)}`, station: Math.round(stockBeforeDate(site, movements, nextStr, inventaires)), camions: Math.round(camions) });
    }
    const trucks = Object.values(perTruck).sort((a, b) => (attachedToday.includes(b.site.id) ? 1 : 0) - (attachedToday.includes(a.site.id) ? 1 : 0) || a.site.name.localeCompare(b.site.name));
    return { trucks, attachedToday, ventesCombinees, siteEcart, trucksEcart, trend };
  }, [site?.id, site?.isMobile, movements, inventaires, truckAssignments, sites, viewDate, isLive]);

  if (!site || !d) {
    return (
      <div className="somip-fade somip-panel" style={{ padding: 22 }}>
        <p style={{ margin: 0, fontSize: 13, color: C.sub }}>Aucun site disponible pour ce compte.</p>
      </div>
    );
  }

  const stock = stockThroughDate(site, movements, viewDate, inventaires);
  const pct = site.capacity ? (stock / site.capacity) * 100 : 0;
  const level = pct < 20 ? C.danger : pct < 35 ? C.warning : C.blue;
  const fixed = accessible.filter((s) => !s.isMobile);
  const trucks = accessible.filter((s) => s.isMobile);
  const HeroIcon = site.isMobile ? Truck : Factory;
  const stationExtra = st ? (() => {
    const trucksNow = st.attachedToday.reduce((a, id) => a + stockThroughDate(sites.find((x) => x.id === id), movements, viewDate, inventaires), 0);
    const ecart = st.siteEcart + st.trucksEcart;
    const hasJauge = d.daysWithJauge > 0 || st.trucks.some((t) => t.jaugeDays > 0);
    return { trucksNow, ecart, hasJauge, trucksVentes: st.trucks.reduce((a, t) => a + t.ventes, 0), trucksRecu: st.trucks.reduce((a, t) => a + t.recu, 0), trucksEcartTotal: st.trucksEcart };
  })() : null;
  const signed = (v) => `${v >= 0 ? "+" : ""}${fmt(v)}`;
  const ecartColor = (v) => (v < 0 ? C.danger : v > 0 ? C.success : C.sub);

  return (
    <div className="somip-fade">
      <div className="somip-no-print" style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap", marginBottom: 14 }}>
        <button className="somip-btn somip-btn-ghost" style={{ padding: "7px 10px" }} title="Jour précédent" onClick={() => shiftViewDate(-1)}>
          <ChevronsLeft size={14} />
        </button>
        <input type="date" className="somip-input" style={{ width: "auto", maxWidth: 170 }} value={viewDate} max={today} onChange={(e) => e.target.value && setViewDate(e.target.value > today ? today : e.target.value)} />
        <button className="somip-btn somip-btn-ghost" style={{ padding: "7px 10px" }} title="Jour suivant" disabled={isLive} onClick={() => shiftViewDate(1)}>
          <ChevronsRight size={14} />
        </button>
        {!isLive && (
          <button className="somip-btn somip-btn-primary" style={{ padding: "7px 12px", fontSize: 12.5 }} onClick={() => setViewDate(today)}>
            Revenir à aujourd'hui
          </button>
        )}
        {!isLive && (
          <span style={{ display: "inline-flex", alignItems: "center", gap: 6, fontSize: 12, fontWeight: 700, color: C.orange, background: `${C.orange}14`, padding: "6px 12px", borderRadius: 20 }}>
            <Clock size={13} /> Données arrêtées au {viewDate} — cumuls du mois jusqu'à cette date
          </span>
        )}
      </div>

      <div className="somip-no-print" style={{ position: "relative", borderRadius: 16, overflow: "hidden", marginBottom: 18, minHeight: "clamp(150px, 22vw, 210px)", background: `linear-gradient(120deg, ${C.navy}, ${C.blue})`, boxShadow: C.cardShadow }}>
        {site.photoUrl && !imgFailed ? (
          <img src={site.photoUrl} alt={site.name} onError={() => setImgFailed(true)} style={{ position: "absolute", inset: 0, width: "100%", height: "100%", objectFit: "cover" }} />
        ) : (
          <>
            <div className="somip-navy-animated-overlay" />
            <HeroIcon size={120} color="rgba(255,255,255,0.10)" style={{ position: "absolute", right: 24, bottom: 10 }} />
          </>
        )}
        <div style={{ position: "absolute", inset: 0, background: "linear-gradient(180deg, rgba(6,20,34,0.15) 20%, rgba(6,20,34,0.82) 100%)" }} />
        <div style={{ position: "relative", padding: "16px 20px", minHeight: "inherit", display: "flex", flexDirection: "column", justifyContent: "space-between", gap: 24, color: "#fff" }}>
          <div style={{ display: "flex", justifyContent: "flex-end" }}>
            <select className="somip-select" style={{ width: "auto", maxWidth: 260 }} value={site.id} onChange={(e) => onSelectSite && onSelectSite(e.target.value)} aria-label="Choisir un site">
              {fixed.length > 0 && <optgroup label="Sites">{fixed.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}</optgroup>}
              {trucks.length > 0 && <optgroup label="Camions">{trucks.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}</optgroup>}
            </select>
          </div>
          <div style={{ display: "flex", alignItems: "flex-end", justifyContent: "space-between", gap: 12, flexWrap: "wrap" }}>
            <div>
              <div style={{ fontSize: "clamp(18px, 2.8vw, 26px)", fontWeight: 800, textShadow: "0 2px 8px rgba(0,0,0,0.4)" }}>{site.name}</div>
              <div style={{ fontSize: 12.5, opacity: 0.9, marginTop: 3 }}>{site.isMobile ? "Camion" : `Site ${site.code}`} · capacité {fmt(site.capacity)} L</div>
            </div>
            <div className="somip-mono" style={{ fontSize: 13, opacity: 0.95, textAlign: "right" }}>{isLive ? "Stock actuel" : `Stock au ${viewDate}`}<br /><span style={{ fontSize: 22, fontWeight: 700 }}>{fmt(stock)} L</span></div>
          </div>
        </div>
      </div>

      <div style={{ display: "flex", gap: 14, flexWrap: "wrap", marginBottom: 20 }}>
        <StatCard label="Taux de remplissage" value={Math.round(pct)} unit="%" accent={level} icon={Fuel} />
        <StatCard label="Réceptions (mois)" value={fmt(d.receptionsMonth)} unit="L" accent={C.success} icon={ArrowDownCircle} />
        <StatCard label={site.isMobile ? "Sorties (mois)" : "Ventes (mois)"} value={fmt(d.ventesMonth)} unit="L" accent={C.orange} icon={ArrowUpCircle} />
        {!site.isMobile && d.chargementsMonth > 0 && <StatCard label="Chargements camions (mois)" value={fmt(d.chargementsMonth)} unit="L" accent={C.blue} icon={Truck} />}
        <StatCard
          label="Gain/Perte (mois)"
          value={d.daysWithJauge > 0 ? `${d.ecartCumule >= 0 ? "+" : ""}${fmt(d.ecartCumule)}` : "—"}
          unit={d.daysWithJauge > 0 ? "L" : ""}
          accent={d.daysWithJauge === 0 ? C.sub : d.ecartCumule < 0 ? C.danger : d.ecartCumule > 0 ? C.success : C.sub}
          icon={TrendingDown}
        />
      </div>

      <div style={{ display: "flex", gap: 18, alignItems: "flex-start", flexWrap: "wrap" }}>
        <div className="somip-panel" style={{ flex: "2 1 460px", padding: 18, minHeight: 320 }}>
          <h3 style={{ margin: "0 0 4px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><TrendingUp size={15} color={C.blue} />Stock en fin de journée — {isLive ? "30 derniers jours" : `30 jours jusqu'au ${viewDate}`}</h3>
          <p style={{ margin: "0 0 10px", fontSize: 12, color: C.sub }}>Courbe recalée sur les jauges mesurées : son dernier point correspond au stock affiché en haut de la page.</p>
          <ResponsiveContainer width="100%" height={250}>
            <AreaChart data={d.trend} margin={{ top: 6, right: 10, left: -12, bottom: 0 }}>
              <defs>
                <linearGradient id="siteStockFill" x1="0" y1="0" x2="0" y2="1">
                  <stop offset="0%" stopColor={C.blue} stopOpacity={0.35} />
                  <stop offset="100%" stopColor={C.blue} stopOpacity={0.02} />
                </linearGradient>
              </defs>
              <CartesianGrid strokeDasharray="3 3" stroke={C.borderLight} vertical={false} />
              <XAxis dataKey="label" tick={{ fontSize: 10.5, fill: C.sub }} axisLine={{ stroke: C.border }} tickLine={false} interval={4} />
              <YAxis tick={{ fontSize: 10.5, fill: C.sub }} axisLine={false} tickLine={false} domain={[0, Math.max(site.capacity || 0, ...d.trend.map((t) => t.stock), 1)]} tickFormatter={(v) => fmt(v)} />
              <Tooltip formatter={(v) => [`${fmt(v)} L`, "Stock"]} contentStyle={{ fontSize: 12.5, borderRadius: 8, border: `1px solid ${C.border}` }} />
              <Area type="monotone" dataKey="stock" stroke={C.blue} strokeWidth={2} fill="url(#siteStockFill)" />
            </AreaChart>
          </ResponsiveContainer>
        </div>

        <div className="somip-panel" style={{ flex: "1 1 280px", padding: 18 }}>
          <h3 style={{ margin: "0 0 12px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><Fuel size={15} color={C.blue} />Situation</h3>
          <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 5, fontSize: 12.5 }}>
            <span style={{ fontWeight: 600 }}>Remplissage</span>
            <span className="somip-mono" style={{ color: C.sub }}>{fmt(stock)} / {fmt(site.capacity)} L</span>
          </div>
          <GaugeBar pct={pct} color={level} />
          <div style={{ marginTop: 14, fontSize: 12.5, color: C.sub, lineHeight: 1.6 }}>
            <div>Dernière jauge : {d.lastInv ? <strong style={{ color: C.ink }}>{fmt(d.lastInv.stockPhysique)} L — {d.lastInv.date}</strong> : <strong style={{ color: C.ink }}>aucune</strong>}</div>
            {isLive && !d.hasYesterdayJauge && <div style={{ color: C.warning, fontWeight: 600 }}>⚠ Stock fin de la veille pas encore saisi.</div>}
          </div>
          {d.trucksToday.length > 0 && (
            <div style={{ marginTop: 16, paddingTop: 14, borderTop: `1px solid ${C.border}` }}>
              <div style={{ fontSize: 12.5, fontWeight: 700, marginBottom: 8, display: "flex", alignItems: "center", gap: 6 }}><Truck size={13} color={C.blue} />{isLive ? "Camions rattachés aujourd'hui" : `Camions rattachés au ${viewDate}`}</div>
              {d.trucksToday.map((t) => (
                <div key={t.id} style={{ display: "flex", justifyContent: "space-between", fontSize: 12.5, padding: "4px 0" }}>
                  <span style={{ fontWeight: 600 }}>{t.name}</span>
                  <span className="somip-mono" style={{ color: C.sub }}>{fmt(stockThroughDate(t, movements, viewDate, inventaires))} L</span>
                </div>
              ))}
            </div>
          )}
        </div>
      </div>

      {st && stationExtra && (
        <div className="somip-panel" style={{ marginTop: 18, padding: 18 }}>
          <h3 style={{ margin: "0 0 4px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><Truck size={15} color={C.blue} />Station + camions rattachés</h3>
          <p style={{ margin: "0 0 14px", fontSize: 12, color: C.sub }}>{site.name} et les camions qui lui sont rattachés — mêmes règles que le rapport « Synthèse journalière — Station (site + camion) ».</p>

          <div style={{ display: "flex", gap: 14, flexWrap: "wrap", marginBottom: 8 }}>
            <StatCard label={isLive ? "Stock combiné (station + camions)" : `Stock combiné au ${viewDate}`} value={fmt(stock + stationExtra.trucksNow)} unit="L" accent={C.blue} icon={Fuel} />
            <StatCard label="Ventes combinées (mois)" value={fmt(st.ventesCombinees)} unit="L" accent={C.orange} icon={ArrowUpCircle} />
            <StatCard label="Gain/Perte combiné (mois)" value={stationExtra.hasJauge ? signed(stationExtra.ecart) : "—"} unit={stationExtra.hasJauge ? "L" : ""} accent={stationExtra.hasJauge ? ecartColor(stationExtra.ecart) : C.sub} icon={TrendingDown} />
            <StatCard label="Camions rattachés" value={st.attachedToday.length} unit={isLive ? "aujourd'hui" : `au ${viewDate}`} accent={C.success} icon={Truck} />
          </div>
          {stationExtra.hasJauge && (
            <p style={{ margin: "0 0 16px", fontSize: 12, color: C.sub }}>
              Détail du gain/perte : <strong style={{ color: C.ink }}>{site.name}</strong> {signed(st.siteEcart)} L
              {st.trucks.filter((t) => t.jaugeDays > 0).map((t) => <span key={t.site.id}> · <strong style={{ color: C.ink }}>{t.site.name}</strong> {signed(t.ecart)} L</span>)}
            </p>
          )}

          <div style={{ display: "flex", gap: 18, alignItems: "flex-start", flexWrap: "wrap", marginTop: 8 }}>
            <div style={{ flex: "1 1 340px", minWidth: 280 }}>
              <div style={{ fontSize: 12.5, fontWeight: 700, marginBottom: 6 }}>Stock en fin de journée — {isLive ? "30 jours" : `30 jours jusqu'au ${viewDate}`} (station + camions)</div>
              <ResponsiveContainer width="100%" height={230}>
                <AreaChart data={st.trend} margin={{ top: 6, right: 10, left: -12, bottom: 0 }}>
                  <CartesianGrid strokeDasharray="3 3" stroke={C.borderLight} vertical={false} />
                  <XAxis dataKey="label" tick={{ fontSize: 10.5, fill: C.sub }} axisLine={{ stroke: C.border }} tickLine={false} interval={4} />
                  <YAxis tick={{ fontSize: 10.5, fill: C.sub }} axisLine={false} tickLine={false} tickFormatter={(v) => fmt(v)} />
                  <Tooltip formatter={(v, name) => [`${fmt(v)} L`, name]} contentStyle={{ fontSize: 12.5, borderRadius: 8, border: `1px solid ${C.border}` }} />
                  <Legend wrapperStyle={{ fontSize: 12 }} />
                  <Area type="monotone" dataKey="station" name={site.name} stackId="1" stroke={C.blue} fill={C.blue} fillOpacity={0.35} strokeWidth={2} />
                  <Area type="monotone" dataKey="camions" name="Camions rattachés" stackId="1" stroke={C.orange} fill={C.orange} fillOpacity={0.35} strokeWidth={2} />
                </AreaChart>
              </ResponsiveContainer>
            </div>

            <div style={{ flex: "1 1 380px", minWidth: 300, overflowX: "auto" }}>
              <div style={{ fontSize: 12.5, fontWeight: 700, marginBottom: 6 }}>Camions rattachés ce mois-ci</div>
              <table className="somip-table">
                <thead><tr><th>Camion</th><th style={{ textAlign: "right" }}>Stock</th><th style={{ textAlign: "right" }}>Ventes (mois)</th><th style={{ textAlign: "right" }}>Reçu (mois)</th><th style={{ textAlign: "right" }}>Gain/Perte</th></tr></thead>
                <tbody>
                  {st.trucks.length === 0 && <EmptyRow colSpan={5} text="Aucun camion rattaché à cette station ce mois-ci." />}
                  {st.trucks.map((t) => {
                    const here = st.attachedToday.includes(t.site.id);
                    return (
                      <tr key={t.site.id}>
                        <td style={{ fontWeight: 600 }}>{t.site.name}{!here && <span style={{ marginLeft: 6 }}><Badge color={C.sub}>plus rattaché</Badge></span>}</td>
                        <td className="somip-mono" style={{ textAlign: "right" }}>{fmt(stockThroughDate(t.site, movements, viewDate, inventaires))} L</td>
                        <td className="somip-mono" style={{ textAlign: "right" }}>{fmt(t.ventes)} L</td>
                        <td className="somip-mono" style={{ textAlign: "right" }}>{fmt(t.recu)} L</td>
                        <td className="somip-mono" style={{ textAlign: "right", fontWeight: 600, color: t.jaugeDays > 0 ? ecartColor(t.ecart) : C.sub }}>{t.jaugeDays > 0 ? `${signed(t.ecart)} L` : "—"}</td>
                      </tr>
                    );
                  })}
                  {st.trucks.length > 0 && (
                    <tr>
                      <td style={{ fontWeight: 700 }}>Total camions</td>
                      <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(stationExtra.trucksNow)} L</td>
                      <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(stationExtra.trucksVentes)} L</td>
                      <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(stationExtra.trucksRecu)} L</td>
                      <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700, color: ecartColor(stationExtra.trucksEcartTotal) }}>{st.trucks.some((t) => t.jaugeDays > 0) ? `${signed(stationExtra.trucksEcartTotal)} L` : "—"}</td>
                    </tr>
                  )}
                </tbody>
              </table>
              <p style={{ margin: "8px 0 0", fontSize: 11, color: C.sub }}>« Stock » : camions rattachés {isLive ? "aujourd'hui" : `au ${viewDate}`}. « Ventes » : nettes du retour cuve. « Reçu » : chargements reçus.</p>
            </div>
          </div>
        </div>
      )}

      <div className="somip-panel" style={{ marginTop: 18, padding: 18 }}>
        <h3 style={{ margin: "0 0 12px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><ClipboardList size={15} color={C.blue} />{isLive ? "Derniers mouvements" : `Mouvements du ${viewDate}`} — {site.name}</h3>
        <table className="somip-table">
          <thead><tr><th>Date</th><th>Type</th><th style={{ textAlign: "right" }}>Quantité</th></tr></thead>
          <tbody>
            {d.recent.length === 0 && <EmptyRow colSpan={3} text={isLive ? "Aucun mouvement enregistré pour ce site." : `Aucun mouvement enregistré pour ce site le ${viewDate}.`} />}
            {d.recent.map((m) => {
              const meta = TYPE_META[m.type];
              if (!meta) return null;
              return (
                <tr key={m.id}>
                  <td className="somip-mono">{m.date}</td>
                  <td><Badge color={meta.color}>{meta.label}</Badge>{m.isDemo && <DemoBadge />}</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: meta.color, fontWeight: 600 }}>{meta.sign} {fmt(m.quantity)} L</td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    </div>
  );
}

/* ---- Tableau de bord lubrifiants (Prehomo / Okouma) : mêmes règles que la Synthèse journalière — Lubrifiants ---- */
function LubricantsDashboardView({ sites, movements, inventaires, productStocks, stockOf, assignedSiteIds, siteId, onSelectSite }) {
  const lubSites = LUBRICANT_SITE_IDS.map((id) => sites.find((s) => s.id === id)).filter((s) => s && s.active !== false && (!assignedSiteIds?.length || assignedSiteIds.includes(s.id)));
  const lubSiteIds = lubSites.map((s) => s.id);
  const lubSiteKey = lubSiteIds.join(",");
  const site = lubSites.find((s) => s.id === siteId) || lubSites[0] || null;
  const [productId, setProductId] = useState(LUBRICANTS[0].id);
  const [imgFailed, setImgFailed] = useState(false);
  useEffect(() => { setImgFailed(false); }, [site?.id, site?.photoUrl]);

  // Chiffres du mois pour chaque site x lubrifiant (mémorisés : la synchronisation re-rend souvent la page).
  const agg = useMemo(() => {
    const out = {};
    const month = currentMonth();
    const monthStartD = `${month}-01`;
    const todayD = todayStr();
    for (const sid of lubSiteIds) {
      out[sid] = {};
      for (const p of LUBRICANTS) {
        const ps = productStocks.find((x) => x.siteId === sid && x.product === p.id);
        const mv = movements.filter((m) => m.siteId === sid && (m.product || "gasoil") === p.id);
        let ecart = 0, jaugeDays = 0;
        let cur = new Date(monthStartD);
        const end = new Date(todayD);
        while (cur <= end) {
          const day = `${cur.getFullYear()}-${pad2(cur.getMonth() + 1)}-${pad2(cur.getDate())}`;
          const stockDebut = stockBeforeDateProduct(ps?.stockInitial || 0, movements, sid, p.id, day, inventaires);
          const dayMovs = mv.filter((m) => m.date === day);
          const theorique = stockDebut + sumQty(dayMovs, ["reception"]) - sumQty(dayMovs, ["sortie"]);
          const inv = pickLatestInv(inventaires.filter((i) => i.siteId === sid && (i.product || "gasoil") === p.id && i.date === day));
          if (inv) { ecart += inv.stockPhysique - theorique; jaugeDays++; }
          cur.setDate(cur.getDate() + 1);
        }
        const inMonth = mv.filter((m) => m.date.startsWith(month));
        const lastInv = pickLatestInv(inventaires.filter((i) => i.siteId === sid && (i.product || "gasoil") === p.id));
        out[sid][p.id] = { receptionsMonth: sumQty(inMonth, ["reception"]), ventesMonth: sumQty(inMonth, ["sortie"]), ecart, jaugeDays, lastInv };
      }
    }
    return out;
  }, [lubSiteKey, movements, inventaires, productStocks]);

  // Courbe 30 jours et derniers mouvements du lubrifiant sélectionné.
  const detail = useMemo(() => {
    if (!site) return null;
    const ps = productStocks.find((x) => x.siteId === site.id && x.product === productId);
    const trend = [];
    for (let k = 29; k >= 0; k--) {
      const dd = new Date(); dd.setDate(dd.getDate() - k);
      const nx = new Date(dd); nx.setDate(nx.getDate() + 1);
      const nextStr = `${nx.getFullYear()}-${pad2(nx.getMonth() + 1)}-${pad2(nx.getDate())}`;
      trend.push({ label: `${pad2(dd.getDate())}/${pad2(dd.getMonth() + 1)}`, stock: Math.round(stockBeforeDateProduct(ps?.stockInitial || 0, movements, site.id, productId, nextStr, inventaires)) });
    }
    const recent = movements.filter((m) => m.siteId === site.id && (m.product || "gasoil") === productId)
      .sort((a, b) => (a.date < b.date ? 1 : a.date > b.date ? -1 : (b.createdAt || "").localeCompare(a.createdAt || ""))).slice(0, 10);
    return { trend, recent };
  }, [site?.id, productId, movements, inventaires, productStocks]);

  if (!site || !detail) {
    return (
      <div className="somip-fade somip-panel" style={{ padding: 22 }}>
        <p style={{ margin: 0, fontSize: 13, color: C.sub }}>Aucun site à lubrifiants (Prehomo, Okouma) disponible pour ce compte.</p>
      </div>
    );
  }

  const signed = (v) => `${v >= 0 ? "+" : ""}${fmt(v)}`;
  const ecartColor = (v) => (v < 0 ? C.danger : v > 0 ? C.success : C.sub);
  const rows = LUBRICANTS.map((p) => {
    const a = agg[site.id]?.[p.id] || { receptionsMonth: 0, ventesMonth: 0, ecart: 0, jaugeDays: 0, lastInv: null };
    const ps = productStocks.find((x) => x.siteId === site.id && x.product === p.id);
    const stockL = stockOf(site.id, p.id);
    const cap = ps?.capacity || 0;
    return { p, ...a, stockL, kg: stockL * p.densite, cap, pct: cap ? (stockL / cap) * 100 : null, label: ps?.label || p.label };
  });
  // Pas de cumul entre lubrifiants différents (AC30, AC50, SW10, Rubia Tir7400 sont des produits
  // distincts) : chaque carte ci-dessous reste indépendante, aucun total « tous lubrifiants ».
  const sel = rows.find((r) => r.p.id === productId) || rows[0];
  const level = (pct) => (pct === null ? C.blue : pct < 20 ? C.danger : pct < 35 ? C.warning : C.blue);
  const netRows = lubSites.length > 1 ? LUBRICANTS.map((p) => {
    const perSite = lubSites.map((s) => stockOf(s.id, p.id));
    const l = perSite.reduce((a, v) => a + v, 0);
    const ventes = lubSites.reduce((a, s) => a + (agg[s.id]?.[p.id]?.ventesMonth || 0), 0);
    // Si les sites affichent un nom différent pour ce même produit (ex. Prehomo "Rubia Works
    // 1000" / Okouma encore "Rubia Tir7400"), on montre les deux plutôt que d'en choisir un.
    const perSiteLabels = [...new Set(lubSites.map((s) => lubLabel(s.id, p.id, productStocks)))];
    return { p, perSite, l, kg: l * p.densite, ventes, label: perSiteLabels.join(" / ") };
  }) : [];

  return (
    <div className="somip-fade">
      <div className="somip-no-print" style={{ position: "relative", borderRadius: 16, overflow: "hidden", marginBottom: 18, minHeight: "clamp(150px, 22vw, 210px)", background: `linear-gradient(120deg, ${C.navy}, ${C.blue})`, boxShadow: C.cardShadow }}>
        {site.photoUrl && !imgFailed ? (
          <img src={site.photoUrl} alt={site.name} onError={() => setImgFailed(true)} style={{ position: "absolute", inset: 0, width: "100%", height: "100%", objectFit: "cover" }} />
        ) : (
          <Fuel size={120} color="rgba(255,255,255,0.10)" style={{ position: "absolute", right: 24, bottom: 10 }} />
        )}
        <div style={{ position: "absolute", inset: 0, background: "linear-gradient(180deg, rgba(6,20,34,0.15) 20%, rgba(6,20,34,0.82) 100%)" }} />
        <div style={{ position: "relative", padding: "16px 20px", minHeight: "inherit", display: "flex", flexDirection: "column", justifyContent: "space-between", gap: 24, color: "#fff" }}>
          <div style={{ display: "flex", justifyContent: "flex-end" }}>
            <select className="somip-select" style={{ width: "auto", maxWidth: 260 }} value={site.id} onChange={(e) => onSelectSite && onSelectSite(e.target.value)} aria-label="Choisir un site">
              {lubSites.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
            </select>
          </div>
          <div style={{ display: "flex", alignItems: "flex-end", justifyContent: "space-between", gap: 12, flexWrap: "wrap" }}>
            <div>
              <div style={{ fontSize: "clamp(18px, 2.8vw, 26px)", fontWeight: 800, textShadow: "0 2px 8px rgba(0,0,0,0.4)" }}>Lubrifiants — {site.name}</div>
              <div style={{ fontSize: 12.5, opacity: 0.9, marginTop: 3 }}>{rows.map((r) => r.label).join(" · ")}</div>
            </div>
            <div style={{ fontSize: 13, opacity: 0.95, textAlign: "right" }}>Lubrifiants suivis<br /><span style={{ fontSize: 22, fontWeight: 700 }}>{LUBRICANTS.length}</span></div>
          </div>
        </div>
      </div>

      <p className="somip-no-print" style={{ margin: "0 0 12px", fontSize: 12, color: C.sub }}>Chaque lubrifiant est un produit distinct : pas de total commun entre eux, chiffres et jauge propres à chacun ci-dessous.</p>
      <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(230px, 1fr))", gap: 14, marginBottom: 20 }}>
        {rows.map((r) => (
          <div key={r.p.id} className="somip-panel somip-kpi-card" onClick={() => setProductId(r.p.id)} title="Voir le détail de ce lubrifiant" style={{ padding: 16, cursor: "pointer", borderColor: r.p.id === productId ? C.blue : C.border, boxShadow: r.p.id === productId ? `0 0 0 2px ${C.blue}33` : undefined }}>
            <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 8 }}>
              <span style={{ fontWeight: 800, fontSize: 14.5 }}>{r.label}</span>
              <span style={{ fontSize: 11, color: C.sub }}>densité {r.p.densite}</span>
            </div>
            <div className="somip-mono" style={{ fontSize: 22, fontWeight: 700, color: C.ink }}>{fmt(r.stockL)} <span style={{ fontSize: 12, fontWeight: 500, color: C.sub }}>L</span></div>
            <div className="somip-mono" style={{ fontSize: 12, color: C.sub, marginBottom: 8 }}>≈ {fmt(r.kg)} kg</div>
            {r.pct !== null ? (
              <>
                <GaugeBar pct={r.pct} color={level(r.pct)} />
                <div style={{ fontSize: 11, color: C.sub, marginTop: 4 }}>{Math.round(r.pct)} % de {fmt(r.cap)} L</div>
              </>
            ) : (
              <div style={{ fontSize: 11, color: C.warning }}>Capacité non renseignée (page Sites → Lubrifiants)</div>
            )}
            <div style={{ display: "flex", justifyContent: "space-between", fontSize: 11.5, color: C.sub, marginTop: 10, paddingTop: 8, borderTop: `1px solid ${C.border}` }}>
              <span>+{fmt(r.receptionsMonth)} reçus</span>
              <span>−{fmt(r.ventesMonth)} vendus</span>
              <span style={{ fontWeight: 700, color: r.jaugeDays > 0 ? ecartColor(r.ecart) : C.sub }}>{r.jaugeDays > 0 ? `${signed(r.ecart)} L` : "—"}</span>
            </div>
          </div>
        ))}
      </div>

      <div style={{ display: "flex", gap: 18, alignItems: "flex-start", flexWrap: "wrap" }}>
        <div className="somip-panel" style={{ flex: "2 1 460px", padding: 18, minHeight: 320 }}>
          <h3 style={{ margin: "0 0 4px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><TrendingUp size={15} color={C.blue} />{sel.label} — stock en fin de journée, 30 derniers jours</h3>
          <p style={{ margin: "0 0 10px", fontSize: 12, color: C.sub }}>Courbe recalée sur les jauges mesurées : son dernier point peut différer du stock actuel affiché, qui cumule les mouvements depuis le stock initial. Clique sur un autre lubrifiant pour changer.</p>
          <ResponsiveContainer width="100%" height={250}>
            <AreaChart data={detail.trend} margin={{ top: 6, right: 10, left: -12, bottom: 0 }}>
              <defs>
                <linearGradient id="lubStockFill" x1="0" y1="0" x2="0" y2="1">
                  <stop offset="0%" stopColor={C.orange} stopOpacity={0.35} />
                  <stop offset="100%" stopColor={C.orange} stopOpacity={0.02} />
                </linearGradient>
              </defs>
              <CartesianGrid strokeDasharray="3 3" stroke={C.borderLight} vertical={false} />
              <XAxis dataKey="label" tick={{ fontSize: 10.5, fill: C.sub }} axisLine={{ stroke: C.border }} tickLine={false} interval={4} />
              <YAxis tick={{ fontSize: 10.5, fill: C.sub }} axisLine={false} tickLine={false} domain={[0, Math.max(sel.cap || 0, ...detail.trend.map((t) => t.stock), 1)]} tickFormatter={(v) => fmt(v)} />
              <Tooltip formatter={(v) => [`${fmt(v)} L (≈ ${fmt(v * sel.p.densite)} kg)`, "Stock"]} contentStyle={{ fontSize: 12.5, borderRadius: 8, border: `1px solid ${C.border}` }} />
              <Area type="monotone" dataKey="stock" stroke={C.orange} strokeWidth={2} fill="url(#lubStockFill)" />
            </AreaChart>
          </ResponsiveContainer>
        </div>

        <div className="somip-panel" style={{ flex: "1 1 280px", padding: 18 }}>
          <h3 style={{ margin: "0 0 12px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><Fuel size={15} color={C.blue} />Situation — {sel.label}</h3>
          <div style={{ fontSize: 12.5, color: C.sub, lineHeight: 1.7 }}>
            <div>Stock actuel : <strong style={{ color: C.ink }}>{fmt(sel.stockL)} L</strong> (≈ {fmt(sel.kg)} kg)</div>
            <div>Dernière jauge : {sel.lastInv ? <strong style={{ color: C.ink }}>{fmt(sel.lastInv.stockPhysique)} L — {sel.lastInv.date}</strong> : <strong style={{ color: C.ink }}>aucune</strong>}</div>
            <div>Réceptions du mois : <strong style={{ color: C.ink }}>{fmt(sel.receptionsMonth)} L</strong></div>
            <div>Ventes du mois : <strong style={{ color: C.ink }}>{fmt(sel.ventesMonth)} L</strong></div>
            <div>Gain/Perte du mois : <strong style={{ color: sel.jaugeDays > 0 ? ecartColor(sel.ecart) : C.sub }}>{sel.jaugeDays > 0 ? `${signed(sel.ecart)} L` : "—"}</strong></div>
          </div>
        </div>
      </div>

      {netRows.length > 0 && (
        <div className="somip-panel" style={{ marginTop: 18, padding: 18 }}>
          <h3 style={{ margin: "0 0 4px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><Factory size={15} color={C.blue} />{lubSites.map((s) => s.name).join(" + ")}</h3>
          <p style={{ margin: "0 0 12px", fontSize: 12, color: C.sub }}>Chaque lubrifiant comparé entre les deux sites (« Total » = ce même produit cumulé sur Prehomo + Okouma — jamais entre produits différents).</p>
          <div style={{ overflowX: "auto" }}>
            <table className="somip-table">
              <thead><tr><th>Lubrifiant</th>{lubSites.map((s) => <th key={s.id} style={{ textAlign: "right" }}>{s.name}</th>)}<th style={{ textAlign: "right" }}>Total (L)</th><th style={{ textAlign: "right" }}>Total (kg)</th><th style={{ textAlign: "right" }}>Ventes du mois (L)</th></tr></thead>
              <tbody>
                {netRows.map((r) => (
                  <tr key={r.p.id}>
                    <td style={{ fontWeight: 600 }}>{r.label}</td>
                    {r.perSite.map((v, i) => <td key={lubSites[i].id} className="somip-mono" style={{ textAlign: "right" }}>{fmt(v)} L</td>)}
                    <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(r.l)} L</td>
                    <td className="somip-mono" style={{ textAlign: "right", color: C.sub }}>{fmt(r.kg)} kg</td>
                    <td className="somip-mono" style={{ textAlign: "right" }}>{fmt(r.ventes)} L</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
      )}

      <div className="somip-panel" style={{ marginTop: 18, padding: 18 }}>
        <h3 style={{ margin: "0 0 12px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><ClipboardList size={15} color={C.blue} />Derniers mouvements — {sel.label} · {site.name}</h3>
        <table className="somip-table">
          <thead><tr><th>Date</th><th>Type</th><th style={{ textAlign: "right" }}>Quantité</th></tr></thead>
          <tbody>
            {detail.recent.length === 0 && <EmptyRow colSpan={3} text="Aucun mouvement pour ce lubrifiant sur ce site." />}
            {detail.recent.map((m) => {
              const meta = TYPE_META[m.type];
              if (!meta) return null;
              return (
                <tr key={m.id}>
                  <td className="somip-mono">{m.date}</td>
                  <td><Badge color={meta.color}>{meta.label}</Badge>{m.isDemo && <DemoBadge />}</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: meta.color, fontWeight: 600 }}>{meta.sign} {fmt(m.quantity)} L</td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Situation du jour — stock, ventes, réceptions et creux, tous sites, une journée précise */
/* ------------------------------------------------------------------ */
function StockDuJourView({ sites, movements, inventaires, stockOf, assignedSiteIds }) {
  const today = todayStr();
  const [viewDate, setViewDate] = useState(today);
  const isLive = viewDate === today;
  const [filterSite, setFilterSite] = useState("all");

  const scopedSites = sites.filter((s) => s.active !== false && (!assignedSiteIds?.length || assignedSiteIds.includes(s.id)));
  const visibleSites = filterSite === "all" ? scopedSites : scopedSites.filter((s) => s.id === filterSite);

  const rows = visibleSites.map((s) => {
    const dayMovs = movements.filter((m) => m.siteId === s.id && (m.product || "gasoil") === "gasoil" && m.date === viewDate);
    // Toujours ancré sur la dernière jauge connue (+ mouvements depuis) — jamais le cumul en
    // direct depuis le tout début, même pour "aujourd'hui" : évite la dérive silencieuse entre
    // la jauge réelle et le total affiché.
    const stock = stockThroughDate(s, movements, viewDate, inventaires);
    const receptions = sumQty(dayMovs, ["reception"]);
    const ventes = sumQty(dayMovs, ["sortie"]);
    const chargements = s.isMobile ? 0 : sumQty(dayMovs, ["sortie_camion"]);
    const creux = s.capacity ? Math.max(0, s.capacity - stock) : null;
    const pct = s.capacity ? (stock / s.capacity) * 100 : 0;
    return { site: s, stock, receptions, ventes, chargements, creux, pct };
  });
  const totals = rows.reduce((t, r) => ({
    stock: t.stock + r.stock, receptions: t.receptions + r.receptions, ventes: t.ventes + r.ventes,
    chargements: t.chargements + r.chargements, creux: t.creux + (r.creux || 0),
  }), { stock: 0, receptions: 0, ventes: 0, chargements: 0, creux: 0 });

  const levelColor = (pct) => (pct < 20 ? C.danger : pct < 35 ? C.warning : C.blue);

  const doExcel = () => exportToExcel(`SOMIP_Situation_${viewDate}.xlsx`, [{
    name: "Situation du jour", rows: rows.map((r) => ({
      Site: r.site.name, "Stock (L)": Math.round(r.stock), "Réceptions (L)": Math.round(r.receptions),
      "Ventes (L)": Math.round(r.ventes), "Chargements camions (L)": Math.round(r.chargements),
      "Creux (L)": r.creux !== null ? Math.round(r.creux) : "",
    })),
  }]);

  return (
    <div className="somip-fade">
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 10, marginBottom: 16 }}>
        <div>
          <h2 style={{ margin: 0, fontSize: 17, fontWeight: 800, display: "flex", alignItems: "center", gap: 9 }}>
            <ClipboardList size={17} color={C.blue} /> Situation du jour
          </h2>
          <p style={{ margin: "4px 0 0", fontSize: 12.5, color: C.sub }}>Stock, ventes, réceptions et creux (espace disponible) de chaque site, pour une journée choisie.</p>
        </div>
      </div>

      <div className="somip-no-print" style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap", marginBottom: 16 }}>
        <button className="somip-btn somip-btn-ghost" style={{ padding: "7px 10px" }} title="Jour précédent" onClick={() => { const d = new Date(`${viewDate}T00:00:00`); d.setDate(d.getDate() - 1); setViewDate(`${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`); }}>
          <ChevronsLeft size={14} />
        </button>
        <input type="date" className="somip-input" style={{ width: "auto", maxWidth: 170 }} value={viewDate} max={today} onChange={(e) => setViewDate(e.target.value)} />
        <button className="somip-btn somip-btn-ghost" style={{ padding: "7px 10px" }} title="Jour suivant" disabled={isLive} onClick={() => { const d = new Date(`${viewDate}T00:00:00`); d.setDate(d.getDate() + 1); setViewDate(`${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`); }}>
          <ChevronsRight size={14} />
        </button>
        {!isLive && (
          <button className="somip-btn somip-btn-primary" style={{ padding: "7px 12px", fontSize: 12.5 }} onClick={() => setViewDate(today)}>
            Revenir à aujourd'hui
          </button>
        )}
        <select className="somip-select" style={{ width: "auto", maxWidth: 220 }} value={filterSite} onChange={(e) => setFilterSite(e.target.value)}>
          <option value="all">Tous les sites</option>
          {scopedSites.map((s) => <option key={s.id} value={s.id}>{s.name}{s.isMobile ? " (camion)" : ""}</option>)}
        </select>
        <div style={{ flex: 1 }} />
        <button className="somip-btn somip-btn-ghost" onClick={doExcel}><Download size={14} /> Excel</button>
        <button className="somip-btn somip-btn-ghost" onClick={() => window.print()}><Printer size={14} /> Imprimer</button>
      </div>

      {!isLive && (
        <p style={{ marginTop: -8, marginBottom: 14, fontSize: 12, fontWeight: 700, color: C.orange }}>
          Stock recalé sur la dernière jauge connue au {viewDate} — pas une valeur en direct.
        </p>
      )}

      <div className="somip-panel" style={{ padding: 18 }}>
        <div style={{ overflowX: "auto" }}>
          <table className="somip-table">
            <thead>
              <tr>
                <th>Site</th>
                <th style={{ textAlign: "right" }}>Stock</th>
                <th style={{ textAlign: "right" }}>Remplissage</th>
                <th style={{ textAlign: "right" }}>Réceptions du jour</th>
                <th style={{ textAlign: "right" }}>Ventes du jour</th>
                <th style={{ textAlign: "right" }}>Chargements camions</th>
                <th style={{ textAlign: "right" }}>Creux (espace dispo)</th>
              </tr>
            </thead>
            <tbody>
              {rows.length === 0 && <EmptyRow colSpan={7} text="Aucun site disponible pour ce compte." />}
              {rows.map((r) => (
                <tr key={r.site.id}>
                  <td style={{ fontWeight: 600 }}>{r.site.name}{r.site.isMobile ? <Badge color={C.sub}>camion</Badge> : null}</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(r.stock)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: levelColor(r.pct) }}>{r.site.capacity ? `${Math.round(r.pct)} %` : "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: r.receptions ? C.success : C.sub }}>{r.receptions ? `+${fmt(r.receptions)} L` : "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: r.ventes ? C.orange : C.sub }}>{r.ventes ? `−${fmt(r.ventes)} L` : "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: r.chargements ? C.blue : C.sub }}>{r.chargements ? `−${fmt(r.chargements)} L` : "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 600 }}>{r.creux !== null ? `${fmt(r.creux)} L` : "—"}</td>
                </tr>
              ))}
              {rows.length > 1 && (
                <tr>
                  <td style={{ fontWeight: 700 }}>Total</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(totals.stock)} L</td>
                  <td></td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(totals.receptions)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(totals.ventes)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(totals.chargements)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(totals.creux)} L</td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
        <p style={{ margin: "12px 0 0", fontSize: 11, color: C.sub }}>« Creux » = capacité moins stock actuel : l'espace encore disponible dans la cuve pour une réception. « Ventes » n'inclut pas les chargements camions, affichés à part.</p>
      </div>
    </div>
  );
}

// Tableau de diagnostic (Superviseur) : pour chaque site fixe et chaque camion laitier, ce que comptaient le Tableau de bord général
// (avant correction) et le Tableau de bord par site, côte à côte, pour expliquer l'écart du total réseau. Lecture seule, rien n'est modifié.
function DiagnosticGainPerte({ rows, ancienTotal, nouveauTotal, month, viewDate }) {
  const [ouvert, setOuvert] = useState(false);
  const [copie, setCopie] = useState(false);
  const sg = (v) => `${v >= 0 ? "+" : ""}${fmt(v)}`;
  const lignes = [...rows].sort((a, b) => (a.site.isMobile === b.site.isMobile ? String(a.site.name).localeCompare(String(b.site.name)) : a.site.isMobile ? 1 : -1));
  const actif = (r) => r.site.active !== false;
  const general = (r) => (!r.site.isMobile ? r.ecartCumule : null);   // avant correction : camions non comptés, sites désactivés comptés
  const parSite = (r) => (actif(r) ? r.ecartCumule : null);            // Tableau de bord par site : sites et camions actifs
  const sommeParSite = lignes.reduce((a, r) => a + (parSite(r) ?? 0), 0);
  const camionsActifs = lignes.filter((r) => r.site.isMobile && actif(r)).reduce((a, r) => a + r.ecartCumule, 0);
  const fixesInactifs = lignes.filter((r) => !r.site.isMobile && !actif(r)).reduce((a, r) => a + r.ecartCumule, 0);
  const camionsInactifs = lignes.filter((r) => r.site.isMobile && !actif(r)).reduce((a, r) => a + r.ecartCumule, 0);
  const ecartConstate = sommeParSite - ancienTotal;
  const ecartExplique = camionsActifs - fixesInactifs;
  const verifie = Math.abs(ecartConstate - ecartExplique) < 0.5;
  const copier = async () => {
    const tsv = ["Entité\tType\tStatut\tJours avec jauge\tTableau de bord général (avant correction)\tTableau de bord par site\tCompté dans le total corrigé"]
      .concat(lignes.map((r) => [r.site.name, r.site.isMobile ? "Camion laitier" : "Site fixe", actif(r) ? "Actif" : "Désactivé", r.daysWithJauge, general(r) === null ? "non compté" : Math.round(general(r)), parSite(r) === null ? "non affiché" : Math.round(parSite(r)), actif(r) ? "oui" : "non"].join("\t")))
      .concat([`TOTAL général avant correction\t\t\t\t${Math.round(ancienTotal)}`, `SOMME du Tableau de bord par site (sites + camions)\t\t\t\t\t${Math.round(sommeParSite)}`, `ÉCART\t\t\t\t${Math.round(ecartConstate)}`, `dont camions laitiers actifs non comptés par l'ancien total\t\t\t\t${Math.round(camionsActifs)}`, `dont sites désactivés comptés par l'ancien total (retirés)\t\t\t\t${Math.round(-fixesInactifs)}`, `TOTAL général corrigé\t\t\t\t${Math.round(nouveauTotal)}`]).join("\n");
    try { await navigator.clipboard.writeText(tsv); setCopie(true); setTimeout(() => setCopie(false), 2500); } catch (e) { /* copie indisponible */ }
  };
  const th = { textAlign: "left", padding: "7px 10px", fontSize: 11.5, color: C.sub, borderBottom: "1px solid #dde3ea", whiteSpace: "nowrap" };
  const td = { padding: "6px 10px", fontSize: 12.5, borderBottom: "1px solid #eef1f4", whiteSpace: "nowrap" };
  const num = { ...td, textAlign: "right", fontVariantNumeric: "tabular-nums" };
  const nc = (t) => <span style={{ color: C.sub, fontStyle: "italic" }}>{t}</span>;
  return (
    <div className="somip-panel" data-testid="gp-diagnostic" style={{ padding: "12px 16px", marginBottom: 16 }}>
      <button type="button" onClick={() => setOuvert((v) => !v)} data-testid="gp-diagnostic-bouton" style={{ background: "none", border: "none", cursor: "pointer", fontWeight: 700, color: C.ink, fontSize: 13.5, padding: 0 }}>
        {ouvert ? "▾" : "▸"} Diagnostic gain/perte — pourquoi les totaux différaient (Superviseur, temporaire)
      </button>
      {ouvert && (
        <div style={{ marginTop: 10 }}>
          <p style={{ margin: "0 0 8px", fontSize: 12.5, color: C.sub }}>Période : du 01/{month.slice(5, 7)}/{month.slice(0, 4)} au {viewDate.slice(8, 10)}/{viewDate.slice(5, 7)}/{viewDate.slice(0, 4)} (gasoil, à l'ambiance). La formule jour par jour est la même partout : seule la liste des entités additionnées diffère.</p>
          <div style={{ overflowX: "auto" }}>
            <table data-testid="gp-table" style={{ borderCollapse: "collapse", width: "100%" }}>
              <thead><tr><th style={th}>Site / camion</th><th style={th}>Type</th><th style={th}>Statut</th><th style={{ ...th, textAlign: "right" }}>Jours avec jauge</th><th style={{ ...th, textAlign: "right" }}>Tableau de bord général (avant correction)</th><th style={{ ...th, textAlign: "right" }}>Tableau de bord par site</th><th style={th}>Compté dans le total corrigé</th></tr></thead>
              <tbody>
                {lignes.map((r) => (
                  <tr key={r.site.id} data-testid={`gp-ligne-${r.site.id}`}>
                    <td style={td}>{r.site.name}</td><td style={td}>{r.site.isMobile ? "Camion laitier" : "Site fixe"}</td><td style={{ ...td, color: actif(r) ? C.success : C.danger }}>{actif(r) ? "Actif" : "Désactivé"}</td>
                    <td style={num}>{r.daysWithJauge}</td>
                    <td style={num} data-testid={`gp-general-${r.site.id}`}>{general(r) === null ? nc("non compté") : `${sg(general(r))} L`}</td>
                    <td style={num} data-testid={`gp-parsite-${r.site.id}`}>{parSite(r) === null ? nc("non affiché") : `${sg(parSite(r))} L`}</td>
                    <td style={td}>{actif(r) ? "oui" : "non"}</td>
                  </tr>
                ))}
              </tbody>
              <tfoot>
                <tr><td style={{ ...td, fontWeight: 700 }} colSpan={4}>Total</td><td style={{ ...num, fontWeight: 700 }} data-testid="gp-total-ancien">{sg(ancienTotal)} L</td><td style={{ ...num, fontWeight: 700 }} data-testid="gp-total-parsite">{sg(sommeParSite)} L</td><td style={td}></td></tr>
              </tfoot>
            </table>
          </div>
          <div data-testid="gp-explication" style={{ marginTop: 10, fontSize: 12.5, lineHeight: 1.6 }}>
            <div>Écart constaté (somme du Tableau de bord par site − total général d'avant) : <strong data-testid="gp-ecart">{sg(ecartConstate)} L</strong></div>
            <div>• camions laitiers actifs, <em>non comptés</em> par l'ancien total général : <strong data-testid="gp-camions">{sg(camionsActifs)} L</strong></div>
            <div>• sites désactivés, <em>comptés</em> par l'ancien total mais absents du Tableau de bord par site : <strong data-testid="gp-inactifs">{sg(-fixesInactifs)} L</strong></div>
            <div style={{ color: verifie ? C.success : C.danger, fontWeight: 600 }} data-testid="gp-controle">{verifie ? "✔ Ces deux causes expliquent exactement l'écart." : "⚠ L'écart n'est pas entièrement expliqué par ces deux causes."}</div>
            {camionsInactifs !== 0 && <div style={{ color: C.sub }}>Pour information : camions désactivés (comptés nulle part) {sg(camionsInactifs)} L.</div>}
            <div style={{ marginTop: 4 }}>Total général <strong>corrigé</strong> : <strong data-testid="gp-total-nouveau">{sg(nouveauTotal)} L</strong> {Math.abs(nouveauTotal - sommeParSite) < 0.5 ? "= somme du Tableau de bord par site ✔" : "≠ somme du Tableau de bord par site ⚠"}</div>
          </div>
          <button type="button" className="somip-btn" onClick={copier} data-testid="gp-copier" style={{ marginTop: 10, padding: "6px 12px", cursor: "pointer" }}>{copie ? "Copié ✔" : "Copier le tableau"}</button>
        </div>
      )}
    </div>
  );
}
function Dashboard({ sites, movements, inventaires, stockOf, purgeDemoMovements, canManage, truckAssignments, onOpenSite }) {
  // Filtre par date : par défaut, aujourd'hui (données en direct). En choisissant une date
  // passée, tout le tableau de bord se recalcule comme s'il était "arrêté" à la fin de cette
  // journée — y compris les chiffres du mois, qui suivent automatiquement le mois de la date
  // choisie (pratique pour consulter un mois précédent).
  const today = todayStr();
  const [viewDate, setViewDate] = useState(today);
  const isLive = viewDate === today;
  const month = viewDate.slice(0, 7);
  const rows = sites.map((s) => {
    // Toujours ancré sur la dernière jauge connue (+ mouvements depuis) — jamais le cumul en
    // direct depuis le tout début, même pour "aujourd'hui" : évite la dérive silencieuse entre
    // la jauge réelle et le total affiché.
    const stock = stockThroughDate(s, movements, viewDate, inventaires);
    const pct = s.capacity ? (stock / s.capacity) * 100 : 0;
    const status = pct < 20 ? "danger" : pct < 35 ? "warning" : "ok";
    return { ...s, stock, pct, status };
  });
  const totalStock = rows.reduce((a, r) => a + r.stock, 0);
  const totalCapacity = rows.reduce((a, r) => a + r.capacity, 0);
  const alerts = rows.filter((r) => r.status !== "ok");
  const receptionsMonth = movements.filter((m) => m.type === "reception" && (m.product || "gasoil") === "gasoil" && m.date.startsWith(month) && m.date <= viewDate).reduce((a, m) => a + m.quantity, 0);
  const sortiesMonth = movements.filter((m) => (m.type === "sortie" || m.type === "sortie_camion") && (m.product || "gasoil") === "gasoil" && m.date.startsWith(month) && m.date <= viewDate).reduce((a, m) => a + m.quantity, 0);
  // En direct : les 8 derniers mouvements, tous sites confondus (fil d'actualité). Sur une date
  // passée : les mouvements de CE jour précis, pour revoir ce qui s'est passé ce jour-là.
  const recent = isLive
    ? [...movements].sort((a, b) => (a.date < b.date ? 1 : -1)).slice(0, 8)
    : movements.filter((m) => m.date === viewDate).sort((a, b) => (b.createdAt || "").localeCompare(a.createdAt || ""));
  const demoCount = movements.filter((m) => m.isDemo).length;
  const statusColor = { ok: C.blue, warning: C.warning, danger: C.danger };

  const latestInventaireBySite = {};
  [...inventaires].sort((a, b) => (a.date < b.date ? -1 : 1)).forEach((i) => { latestInventaireBySite[i.siteId] = i; });
  const horsObjectif = Object.values(latestInventaireBySite).filter((i) => i.conformite === "non_conforme").length;

  // Gain/Perte cumulé du mois (de la date choisie) : la fonction UNIQUE gainPerteMois, pour chaque site fixe ET chaque camion laitier
  // (la même que le Tableau de bord par site). Total réseau = sites fixes ACTIFS + camions laitiers ACTIFS : exactement les entités
  // que le Tableau de bord par site permet d'ouvrir, donc total général = somme des sites et des camions.
  const ecartRows = sites.map((s) => ({ site: s, ...gainPerteMois(s, movements, inventaires, viewDate) })).sort((a, b) => a.ecartCumule - b.ecartCumule);
  const ecartActifs = ecartRows.filter((r) => r.site.active !== false);
  const ecartSitesFixes = ecartActifs.filter((r) => !r.site.isMobile).reduce((a, r) => a + r.ecartCumule, 0);
  const ecartCamions = ecartActifs.filter((r) => r.site.isMobile).reduce((a, r) => a + r.ecartCumule, 0);
  const ecartReseauTotal = ecartSitesFixes + ecartCamions;
  const aDesCamions = ecartActifs.some((r) => r.site.isMobile);
  // Ancienne règle (avant correction : tous les sites fixes y compris désactivés, sans les camions), gardée pour le tableau de diagnostic.
  const ecartReseauAncien = ecartRows.filter((r) => !r.site.isMobile).reduce((a, r) => a + r.ecartCumule, 0);

  // Alerte saisie manquante : à partir de 6h00, signale les sites (fixes et camions) sans
  // Stock fin saisi pour la veille — sauf un camion dont le dernier stock connu était à zéro
  // (pas en service, pas d'alerte à lui envoyer).
  const now = new Date();
  const yesterday = new Date(now); yesterday.setDate(yesterday.getDate() - 1);
  const yesterdayStr = `${yesterday.getFullYear()}-${pad2(yesterday.getMonth() + 1)}-${pad2(yesterday.getDate())}`;
  const missingSites = now.getHours() >= 6
    ? sites.filter((s) => {
        const hasYesterday = inventaires.some((i) => i.siteId === s.id && (i.product || "gasoil") === "gasoil" && i.date === yesterdayStr);
        if (hasYesterday) return false;
        if (s.isMobile) {
          const lastInv = pickLatestInv(inventaires.filter((i) => i.siteId === s.id && (i.product || "gasoil") === "gasoil"));
          // Pas d'alerte si le dernier stock connu était à zéro, ou si ce camion n'a jamais eu
          // de jauge enregistrée du tout (même situation : camion hors service).
          if (!lastInv || Number(lastInv.stockPhysique) === 0) return false;
        }
        return true;
      })
    : [];

  return (
    <div className="somip-fade">
      <SitesHero sites={sites} movements={movements} inventaires={inventaires} canManage={canManage} onOpenSite={onOpenSite} />
      <p style={{ marginTop: -8, marginBottom: 14, fontSize: 13, color: C.sub }}>
        Vos données sont sauvegardées automatiquement et restent disponibles après fermeture ou actualisation de la page.
        Les capacités et stocks initiaux des sites restent des valeurs à vérifier/ajuster depuis la page Sites.
      </p>

      <div className="somip-no-print" style={{ display: "flex", alignItems: "center", gap: 8, flexWrap: "wrap", marginBottom: 14 }}>
        <button className="somip-btn somip-btn-ghost" style={{ padding: "7px 10px" }} title="Jour précédent" onClick={() => { const d = new Date(`${viewDate}T00:00:00`); d.setDate(d.getDate() - 1); setViewDate(`${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`); }}>
          <ChevronsLeft size={14} />
        </button>
        <input type="date" className="somip-input" style={{ width: "auto", maxWidth: 170 }} value={viewDate} max={today} onChange={(e) => setViewDate(e.target.value)} />
        <button className="somip-btn somip-btn-ghost" style={{ padding: "7px 10px" }} title="Jour suivant" disabled={isLive} onClick={() => { const d = new Date(`${viewDate}T00:00:00`); d.setDate(d.getDate() + 1); setViewDate(`${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`); }}>
          <ChevronsRight size={14} />
        </button>
        {!isLive && (
          <button className="somip-btn somip-btn-primary" style={{ padding: "7px 12px", fontSize: 12.5 }} onClick={() => setViewDate(today)}>
            Revenir à aujourd'hui
          </button>
        )}
        {!isLive && (
          <span style={{ display: "inline-flex", alignItems: "center", gap: 6, fontSize: 12, fontWeight: 700, color: C.orange, background: `${C.orange}14`, padding: "6px 12px", borderRadius: 20 }}>
            <Clock size={13} /> Données arrêtées au {viewDate} — pas en direct
          </span>
        )}
      </div>

      {missingSites.length > 0 && (
        <div className="somip-panel" style={{ padding: "12px 16px", marginBottom: 18, borderLeft: `3px solid ${C.danger}` }}>
          <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 4 }}>
            <AlertTriangle size={16} color={C.danger} />
            <strong style={{ fontSize: 13, color: C.ink }}>Saisie du {yesterdayStr} manquante</strong>
          </div>
          <p style={{ margin: 0, fontSize: 12.5, color: C.sub }}>
            Stock fin non saisi pour : <strong style={{ color: C.ink }}>{missingSites.map((s) => s.name).join(", ")}</strong>.
          </p>
        </div>
      )}

      {demoCount > 0 && canManage && (
        <div className="somip-panel" style={{ padding: "12px 16px", marginBottom: 18, display: "flex", alignItems: "center", justifyContent: "space-between", borderLeft: `3px solid ${C.warning}`, flexWrap: "wrap", gap: 10 }}>
          <span style={{ fontSize: 12.5, color: C.sub }}>
            <strong style={{ color: C.ink }}>{demoCount} écriture(s)</strong> marquée(s) <DemoBadge /> sont encore présentes (jeu d'exemple de la V1).
          </span>
          <ConfirmTextButton onConfirm={purgeDemoMovements} label="Supprimer les écritures d'exemple" confirmLabel="Confirmer la suppression ?" className="somip-btn somip-btn-ghost" />
        </div>
      )}

      <div style={{ display: "flex", gap: 14, flexWrap: "wrap", marginBottom: 22 }}>
        <StatCard label={isLive ? "Stock total réseau" : `Stock réseau au ${viewDate}`} value={fmt(totalStock)} unit="L" accent={C.blue} icon={Fuel} />
        <StatCard label="Capacité totale" value={fmt(totalCapacity)} unit="L" accent={C.sub} icon={Factory} />
        <StatCard label={`Réceptions (${month})`} value={fmt(receptionsMonth)} unit="L" accent={C.success} icon={ArrowDownCircle} />
        <StatCard label={`Sorties (${month})`} value={fmt(sortiesMonth)} unit="L" accent={C.orange} icon={ArrowUpCircle} />
        <StatCard label="Sites en alerte" value={alerts.length} unit={`/ ${rows.length}`} accent={C.danger} icon={AlertTriangle} />
        <StatCard label="Sites hors objectif freinte" value={horsObjectif} unit={`/ ${rows.length}`} accent={C.warning} icon={ClipboardList} />
        <StatCard label={`Gain/Perte réseau (${month})`} value={`${ecartReseauTotal >= 0 ? "+" : ""}${fmt(ecartReseauTotal)}`} unit="L" accent={ecartReseauTotal < 0 ? C.danger : ecartReseauTotal > 0 ? C.success : C.sub} icon={TrendingDown} />
      </div>
      {aDesCamions && (
        <div data-testid="gp-detail" style={{ fontSize: 12.5, color: C.sub, margin: "-6px 0 14px 2px" }}>
          Gain/Perte réseau = sites fixes <strong style={{ color: C.ink }}>{ecartSitesFixes >= 0 ? "+" : ""}{fmt(ecartSitesFixes)} L</strong> + camions laitiers <strong style={{ color: C.ink }}>{ecartCamions >= 0 ? "+" : ""}{fmt(ecartCamions)} L</strong> (sites et camions actifs, comme dans le Tableau de bord par site).
        </div>
      )}
      {canManage && <DiagnosticGainPerte rows={ecartRows} ancienTotal={ecartReseauAncien} nouveauTotal={ecartReseauTotal} month={month} viewDate={viewDate} />}

      <div style={{ display: "flex", gap: 18, alignItems: "flex-start", flexWrap: "wrap" }}>
        <div className="somip-panel" style={{ flex: "1 1 380px", padding: 18 }}>
          <h3 style={{ margin: "0 0 14px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><Fuel size={15} color={C.blue} />Niveau de stock par site{!isLive ? ` — au ${viewDate}` : ""}</h3>
          <div style={{ display: "flex", flexDirection: "column", gap: 14 }}>
            {rows.map((r) => (
              <div key={r.id}>
                <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 5, fontSize: 12.5 }}>
                  <span onClick={onOpenSite ? () => onOpenSite(r.id) : undefined} title={onOpenSite ? "Ouvrir le tableau de bord de ce site" : undefined} style={{ fontWeight: 600, cursor: onOpenSite ? "pointer" : "default", color: onOpenSite ? C.blue : undefined }}>{r.name} <span style={{ color: C.sub, fontWeight: 500 }}>({r.code})</span>{onOpenSite ? " ›" : ""}</span>
                  <span className="somip-mono" style={{ color: C.sub }}>{fmt(r.stock)} / {fmt(r.capacity)} L</span>
                </div>
                <GaugeBar pct={r.pct} color={statusColor[r.status]} />
              </div>
            ))}
          </div>
        </div>

        <div className="somip-panel" style={{ flex: "1 1 380px", padding: 18, minHeight: 320 }}>
          <h3 style={{ margin: "0 0 14px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><TrendingUp size={15} color={C.blue} />{isLive ? "Stock actuel par site (L)" : `Stock au ${viewDate} par site (L)`}</h3>
          <ResponsiveContainer width="100%" height={260}>
            <BarChart data={rows} margin={{ top: 4, right: 8, left: -18, bottom: 0 }}>
              <CartesianGrid strokeDasharray="3 3" stroke={C.borderLight} vertical={false} />
              <XAxis dataKey="code" tick={{ fontSize: 11, fill: C.sub }} axisLine={{ stroke: C.border }} tickLine={false} />
              <YAxis tick={{ fontSize: 11, fill: C.sub }} axisLine={false} tickLine={false} />
              <Tooltip formatter={(v) => [`${fmt(v)} L`, "Stock actuel"]} labelFormatter={(l, p) => (p && p[0] ? p[0].payload.name : l)} contentStyle={{ fontSize: 12.5, borderRadius: 8, border: `1px solid ${C.border}` }} />
              <Bar dataKey="stock" radius={[5, 5, 0, 0]}>
                {rows.map((r) => <Cell key={r.id} fill={statusColor[r.status]} />)}
              </Bar>
            </BarChart>
          </ResponsiveContainer>
        </div>
      </div>

      <div className="somip-panel" style={{ marginTop: 18, padding: 18 }}>
        <h3 style={{ margin: "0 0 12px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><ClipboardList size={15} color={C.blue} />{isLive ? "Derniers mouvements" : `Mouvements du ${viewDate}`}</h3>
        <table className="somip-table">
          <thead><tr><th>Date</th><th>Site</th><th>Type</th><th style={{ textAlign: "right" }}>Quantité</th></tr></thead>
          <tbody>
            {recent.length === 0 && <EmptyRow colSpan={4} text={isLive ? "Aucun mouvement enregistré." : `Aucun mouvement enregistré le ${viewDate}.`} />}
            {recent.map((m) => {
              const site = sites.find((s) => s.id === m.siteId);
              const meta = TYPE_META[m.type];
              return (
                <tr key={m.id}>
                  <td className="somip-mono">{m.date}</td>
                  <td>{site?.name || "—"}</td>
                  <td><Badge color={meta.color}>{meta.label}</Badge>{m.isDemo && <DemoBadge />}</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: meta.color, fontWeight: 600 }}>{meta.sign} {fmt(m.quantity)} L</td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Sites                                                                 */
/* ------------------------------------------------------------------ */
function SitesView({ sites, movements, inventaires, stockOf, addSite, editSite, removeSite, toggleSiteActive, productStocks, saveProductStock, truckAssignments, assignTruck, siteMeters, addSiteMeter, removeSiteMeter, siteTanks, addSiteTank, removeSiteTank, siteDepotageMeters, addSiteDepotageMeter, removeSiteDepotageMeter, toggleSiteEnginsEnabled, setSiteEnginsSource, applyEnginsGroup, siteEngins, addSiteEngin, importSiteEngins, removeSiteEngin, setSitePhoto }) {
  const [form, setForm] = useState({ name: "", code: "", capacity: "", stockInitial: "", isMobile: false, temporaire: false });
  const [editingId, setEditingId] = useState(null);
  const [editForm, setEditForm] = useState({});
  const [lubSiteId, setLubSiteId] = useState(LUBRICANT_SITE_IDS[0]);
  const [lubProduct, setLubProduct] = useState(LUBRICANTS[0].id);
  const [lubForm, setLubForm] = useState({ capacity: "", stockInitial: "", label: "" });
  const trucks = sites.filter((s) => s.isMobile);
  const stations = sites.filter((s) => !s.isMobile);
  const [assignForm, setAssignForm] = useState({ truckId: trucks[0]?.id || "", stationId: stations[0]?.id || "", startDate: todayStr() });
  const [meterSiteId, setMeterSiteId] = useState(stations[0]?.id || "");
  const [newMeterName, setNewMeterName] = useState("");
  const [tankSiteId, setTankSiteId] = useState(stations[0]?.id || "");
  const [newTankName, setNewTankName] = useState("");
  const [depotageSiteId, setDepotageSiteId] = useState(stations[0]?.id || "");
  const [newDepotageName, setNewDepotageName] = useState("");
  const [enginSiteId, setEnginSiteId] = useState(stations[0]?.id || "");
  const [newEnginName, setNewEnginName] = useState("");
  const [newEnginCode, setNewEnginCode] = useState("");
  const [newEnginType, setNewEnginType] = useState("");
  const [excelHeaders, setExcelHeaders] = useState([]);
  const [excelRawRows, setExcelRawRows] = useState([]);
  const [excelColMap, setExcelColMap] = useState({ name: "", code: "", type: "" });
  const [excelFileName, setExcelFileName] = useState("");

  const submitAdd = () => {
    if (!form.name.trim() || !form.code.trim() || !form.capacity) return;
    addSite(form);
    setForm({ name: "", code: "", capacity: "", stockInitial: "", isMobile: false, temporaire: false });
  };
  const startEdit = (s) => { setEditingId(s.id); setEditForm({ ...s }); };
  const saveEdit = () => { editSite(editingId, editForm); setEditingId(null); };

  const currentLubStock = productStocks.find((p) => p.siteId === lubSiteId && p.product === lubProduct);
  const loadLubForEdit = (siteId, product) => {
    setLubSiteId(siteId); setLubProduct(product);
    const ps = productStocks.find((p) => p.siteId === siteId && p.product === product);
    setLubForm({ capacity: ps ? String(ps.capacity) : "", stockInitial: ps ? String(ps.stockInitial) : "", label: ps?.label || "" });
  };
  const submitLub = () => {
    if (!lubForm.capacity) return;
    saveProductStock({ siteId: lubSiteId, product: lubProduct, capacity: lubForm.capacity, stockInitial: lubForm.stockInitial, label: lubForm.label });
  };

  const submitAssign = () => {
    if (!assignForm.truckId || !assignForm.stationId || !assignForm.startDate) return;
    assignTruck(assignForm);
  };
  const assignmentsSorted = [...truckAssignments].sort((a, b) => (a.startDate < b.startDate ? 1 : -1));

  const currentMeters = siteMeters.filter((m) => m.siteId === meterSiteId);
  const displayedMeters = currentMeters.length ? currentMeters : metersForSite(sites.find((s) => s.id === meterSiteId)).map((name, i) => ({ id: `default-${i}`, name, isDefault: true }));
  const submitMeter = () => {
    if (!newMeterName.trim() || !meterSiteId) return;
    addSiteMeter({ siteId: meterSiteId, name: newMeterName });
    setNewMeterName("");
  };
  const currentTanks = siteTanks.filter((t) => t.siteId === tankSiteId);
  const submitTank = () => {
    if (!newTankName.trim()) { window.alert("Le nom de la cuve ne peut pas être vide."); return; }
    if (!tankSiteId) { window.alert("Aucun site sélectionné — vérifie qu'au moins un site existe."); return; }
    addSiteTank({ siteId: tankSiteId, name: newTankName });
    setNewTankName("");
  };
  const currentDepotageMeters = siteDepotageMeters.filter((m) => m.siteId === depotageSiteId);
  const submitDepotageMeter = () => {
    if (!newDepotageName.trim() || !depotageSiteId) return;
    addSiteDepotageMeter({ siteId: depotageSiteId, name: newDepotageName });
    setNewDepotageName("");
  };

  // ---- Engins (référentiel par site + import Excel) ----
  const enginSite = sites.find((s) => s.id === enginSiteId);
  // Si ce site utilise la liste d'un autre site, c'est CETTE liste qu'on consulte, complète
  // et alimente par import — pas une copie propre au site.
  const enginListSiteId = enginSite?.enginsSourceId || enginSiteId;
  const enginListSite = sites.find((s) => s.id === enginListSiteId);
  const currentEngins = siteEngins.filter((e) => e.siteId === enginListSiteId);
  const COMILOG_CODES = ["CIM", "CMM", "OKM", "PRH", "GTR"];
  const comilogGroupIds = sites.filter((s) => COMILOG_CODES.includes(s.code) || s.isMobile).map((s) => s.id);
  const [enginRefId, setEnginRefId] = useState("");
  const effectiveRefId = enginRefId || sites.find((s) => s.code === "PRH")?.id || comilogGroupIds[0] || "";
  const submitEngin = () => {
    if (!newEnginName.trim() || !enginSiteId) return;
    addSiteEngin({ siteId: enginListSiteId, name: newEnginName, code: newEnginCode, type: newEnginType });
    setNewEnginName(""); setNewEnginCode(""); setNewEnginType("");
  };
  const guessColumn = (headers, keywords) => headers.find((h) => keywords.some((k) => h.toLowerCase().includes(k))) || "";
  const handleExcelFile = (file) => {
    if (!file) return;
    setExcelFileName(file.name);
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(e.target.result, { type: "array" });
        const sheet = wb.Sheets[wb.SheetNames[0]];
        const raw = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "" });
        const headers = (raw[0] || []).map((h) => String(h).trim()).filter(Boolean);
        const dataRows = raw.slice(1).filter((r) => r.some((c) => String(c).trim() !== ""));
        const rowObjects = dataRows.map((r) => Object.fromEntries(headers.map((h, i) => [h, r[i] !== undefined ? String(r[i]).trim() : ""])));
        setExcelHeaders(headers);
        setExcelRawRows(rowObjects);
        setExcelColMap({
          name: guessColumn(headers, ["nom", "engin", "désignation", "designation", "libellé", "libelle"]) || headers[0] || "",
          code: guessColumn(headers, ["code", "matricule", "immat", "n°", "numero", "numéro"]),
          type: guessColumn(headers, ["type", "catégorie", "categorie", "marque"]),
        });
      } catch (err) {
        window.alert("Impossible de lire ce fichier — vérifie qu'il s'agit bien d'un fichier Excel (.xlsx).");
      }
    };
    reader.readAsArrayBuffer(file);
  };
  const excelPreviewRows = excelRawRows.map((r) => ({ name: excelColMap.name ? r[excelColMap.name] : "", code: excelColMap.code ? r[excelColMap.code] : "", type: excelColMap.type ? r[excelColMap.type] : "" })).filter((r) => r.name);
  const confirmExcelImport = () => {
    if (!enginSiteId || excelPreviewRows.length === 0) return;
    importSiteEngins(enginListSiteId, excelPreviewRows);
    setExcelHeaders([]); setExcelRawRows([]); setExcelColMap({ name: "", code: "", type: "" }); setExcelFileName("");
  };

  return (
    <div className="somip-fade" style={{ display: "flex", gap: 18, alignItems: "flex-start", flexWrap: "wrap" }}>
      <div className="somip-panel" style={{ flex: "2 1 520px", padding: 18 }}>
        <h3 style={{ margin: "0 0 4px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><Factory size={15} color={C.blue} />Sites externalisés ({sites.length})</h3>
        <p style={{ margin: "0 0 14px", fontSize: 12.5, color: C.sub }}>Capacités et stocks initiaux : à vérifier et ajuster selon vos valeurs réelles.</p>
        <table className="somip-table">
          <thead><tr><th>Code</th><th>Site</th><th style={{ textAlign: "right" }}>Capacité (L)</th><th style={{ textAlign: "right" }}>Stock actuel (L)</th><th>Statut</th><th></th></tr></thead>
          <tbody>
            {sites.map((s) => {
              const stock = stockThroughDate(s, movements, todayStr(), inventaires);
              const isEditing = editingId === s.id;
              return (
                <tr key={s.id}>
                  {isEditing ? (
                    <>
                      <td><input className="somip-input" style={{ width: 70 }} value={editForm.code} onChange={(e) => setEditForm({ ...editForm, code: e.target.value })} /></td>
                      <td><input className="somip-input" value={editForm.name} onChange={(e) => setEditForm({ ...editForm, name: e.target.value })} /></td>
                      <td><input type="number" className="somip-input" style={{ textAlign: "right" }} value={editForm.capacity} onChange={(e) => setEditForm({ ...editForm, capacity: e.target.value })} /></td>
                      <td style={{ textAlign: "right", color: C.sub, fontSize: 12 }}>calculé</td>
                      <td></td>
                      <td style={{ whiteSpace: "nowrap" }}>
                        <button className="somip-btn somip-btn-primary" style={{ padding: "5px 10px", fontSize: 12 }} onClick={saveEdit}>OK</button>
                        <button onClick={() => setEditingId(null)} style={{ border: "none", background: "none", cursor: "pointer", marginLeft: 4 }}><X size={16} color={C.sub} /></button>
                      </td>
                    </>
                  ) : (
                    <>
                      <td style={{ fontWeight: 700, color: C.blue }}>{s.code}</td>
                      <td>
                        <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
                          {s.photoUrl ? (
                            <img src={s.photoUrl} alt="" loading="lazy" style={{ width: 34, height: 26, objectFit: "cover", borderRadius: 5, border: `1px solid ${C.border}`, flexShrink: 0 }} />
                          ) : (
                            <div style={{ width: 34, height: 26, borderRadius: 5, background: C.bgAlt, display: "flex", alignItems: "center", justifyContent: "center", flexShrink: 0 }}><ImagePlus size={13} color={C.sub} /></div>
                          )}
                          <span>{s.name}{s.isMobile && <span style={{ marginLeft: 6 }}><Badge color={C.orange}>Camion</Badge></span>}{s.temporaire && <span style={{ marginLeft: 6 }}><Badge color={C.warning}>Temporaire</Badge></span>}</span>
                        </div>
                      </td>
                      <td className="somip-mono" style={{ textAlign: "right" }}>{fmt(s.capacity)}</td>
                      <td className="somip-mono" style={{ textAlign: "right", fontWeight: 600 }}>{fmt(stock)}</td>
                      <td>{s.active === false ? <Badge color={C.danger}>Désactivé</Badge> : <Badge color={C.success}>Actif</Badge>}</td>
                      <td style={{ whiteSpace: "nowrap", textAlign: "right" }}>
                        <button onClick={() => startEdit(s)} style={{ border: "none", background: "none", cursor: "pointer", padding: 5 }}><Pencil size={14} color={C.sub} /></button>
                        <label title={s.photoUrl ? "Changer la photo du site" : "Ajouter une photo du site"} style={{ display: "inline-flex", cursor: "pointer", padding: 5 }}>
                          <ImagePlus size={14} color={C.blue} />
                          <input type="file" accept="image/*" style={{ display: "none" }} onChange={(e) => { const f = e.target.files?.[0]; e.target.value = ""; if (f) setSitePhoto(s.id, f); }} />
                        </label>
                        {s.photoUrl && (
                          <button title="Retirer la photo du site" onClick={() => { if (window.confirm(`Retirer la photo de ${s.name} ?`)) setSitePhoto(s.id, null); }} style={{ border: "none", background: "none", cursor: "pointer", padding: 5 }}><X size={14} color={C.sub} /></button>
                        )}
                        <button onClick={() => toggleSiteActive(s.id, s.active === false)} title={s.active === false ? "Réactiver" : "Désactiver"} style={{ border: "none", background: "none", cursor: "pointer", padding: 5 }}>
                          {s.active === false ? <CheckCircle2 size={14} color={C.success} /> : <CloudOff size={14} color={C.warning} />}
                        </button>
                        <ConfirmIconButton onConfirm={() => removeSite(s)} title="Supprimer le site" />
                      </td>
                    </>
                  )}
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>

      <div className="somip-panel" style={{ flex: "1 1 280px", padding: 18 }}>
        <h3 style={{ margin: "0 0 14px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><Plus size={15} color={C.blue} />Ajouter un site</h3>
        <Field label="Nom du site"><input className="somip-input" value={form.name} onChange={(e) => setForm({ ...form, name: e.target.value })} placeholder="Ex : Dépôt Moanda, ou FK253AA" /></Field>
        <Field label="Code (court)"><input className="somip-input" value={form.code} onChange={(e) => setForm({ ...form, code: e.target.value })} placeholder="Ex : DPM, ou FK253AA" /></Field>
        <Field label="Capacité (L)"><input type="number" className="somip-input" value={form.capacity} onChange={(e) => setForm({ ...form, capacity: e.target.value })} placeholder="30000" /></Field>
        <Field label="Stock initial (L)"><input type="number" className="somip-input" value={form.stockInitial} onChange={(e) => setForm({ ...form, stockInitial: e.target.value })} placeholder="0" /></Field>
        <label style={{ display: "flex", alignItems: "center", gap: 8, margin: "4px 0 14px", fontSize: 12.5, cursor: "pointer" }}>
          <input type="checkbox" checked={form.isMobile} onChange={(e) => setForm({ ...form, isMobile: e.target.checked })} />
          Camion (station mobile) — ex : FK253AA
        </label>
        <label style={{ display: "flex", alignItems: "flex-start", gap: 8, margin: "0 0 14px", fontSize: 12.5, cursor: "pointer" }}>
          <input type="checkbox" checked={!!form.temporaire} onChange={(e) => setForm({ ...form, temporaire: e.target.checked })} style={{ marginTop: 2 }} />
          <span><b>Site temporaire (hors réseau)</b> — pour un suivi à part : exclu des totaux, tableaux de bord, rapports et bilans. Supprimable plus tard avec tout son historique.</span>
        </label>
        <button className="somip-btn somip-btn-primary" style={{ width: "100%", justifyContent: "center" }} onClick={submitAdd} disabled={!form.name || !form.code || !form.capacity}>
          <Plus size={15} /> Ajouter le site
        </button>
      </div>

      <div className="somip-panel" style={{ flex: "1 1 280px", padding: 18 }}>
        <h3 style={{ margin: "0 0 4px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><Fuel size={15} color={C.blue} />Lubrifiants (Prehomo / Okouma)</h3>
        <p style={{ margin: "0 0 14px", fontSize: 12.5, color: C.sub }}>Capacité et stock initial par produit, en litres.</p>
        <Field label="Site">
          <select className="somip-select" value={lubSiteId} onChange={(e) => loadLubForEdit(e.target.value, lubProduct)}>
            {LUBRICANT_SITE_IDS.map((id) => <option key={id} value={id}>{sites.find((s) => s.id === id)?.name || id}</option>)}
          </select>
        </Field>
        <Field label="Produit">
          <select className="somip-select" value={lubProduct} onChange={(e) => loadLubForEdit(lubSiteId, e.target.value)}>
            {LUBRICANTS.map((l) => <option key={l.id} value={l.id}>{l.label} (densité {l.densite})</option>)}
          </select>
        </Field>
        <Field label="Nom affiché sur ce site (optionnel)">
          <input className="somip-input" value={lubForm.label} onChange={(e) => setLubForm({ ...lubForm, label: e.target.value })} placeholder={LUBRICANTS.find((l) => l.id === lubProduct)?.label || ""} />
        </Field>
        <p style={{ margin: "-6px 0 10px", fontSize: 11, color: C.sub }}>Laisse vide pour garder le nom par défaut ({LUBRICANTS.find((l) => l.id === lubProduct)?.label}). Change uniquement l'affichage sur ce site — l'historique et les calculs ne sont pas affectés.</p>
        <div style={{ display: "flex", gap: 8 }}>
          <div style={{ flex: 1 }}><Field label="Capacité (L)"><input type="number" className="somip-input" value={lubForm.capacity} onChange={(e) => setLubForm({ ...lubForm, capacity: e.target.value })} placeholder="Ex : 1000" /></Field></div>
          <div style={{ flex: 1 }}><Field label="Stock initial (L)"><input type="number" className="somip-input" value={lubForm.stockInitial} onChange={(e) => setLubForm({ ...lubForm, stockInitial: e.target.value })} placeholder="0" /></Field></div>
        </div>
        {currentLubStock && <p style={{ margin: "-6px 0 10px", fontSize: 11, color: C.sub }}>Déjà enregistré : capacité {fmt(currentLubStock.capacity)} L, stock initial {fmt(currentLubStock.stockInitial)} L{currentLubStock.label ? `, nom affiché « ${currentLubStock.label} »` : ""}.</p>}
        <button className="somip-btn somip-btn-primary" style={{ width: "100%", justifyContent: "center" }} onClick={submitLub} disabled={!lubForm.capacity}>
          <Check size={15} /> Enregistrer
        </button>
      </div>

      {trucks.length > 0 && (
        <div className="somip-panel" style={{ flex: "1 1 320px", padding: 18 }}>
          <h3 style={{ margin: "0 0 4px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><Truck size={15} color={C.blue} />Affectation des camions</h3>
          <p style={{ margin: "0 0 14px", fontSize: 12.5, color: C.sub }}>Quel camion travaille sur quelle station, avec l'historique des changements (panne, remplacement...).</p>
          <div style={{ display: "flex", gap: 8 }}>
            <div style={{ flex: 1 }}>
              <Field label="Camion">
                <select className="somip-select" value={assignForm.truckId} onChange={(e) => setAssignForm({ ...assignForm, truckId: e.target.value })}>
                  {trucks.map((t) => <option key={t.id} value={t.id}>{t.name}</option>)}
                </select>
              </Field>
            </div>
            <div style={{ flex: 1 }}>
              <Field label="Station">
                <select className="somip-select" value={assignForm.stationId} onChange={(e) => setAssignForm({ ...assignForm, stationId: e.target.value })}>
                  {stations.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
                </select>
              </Field>
            </div>
          </div>
          <Field label="Depuis le"><input type="date" className="somip-input" value={assignForm.startDate} onChange={(e) => setAssignForm({ ...assignForm, startDate: e.target.value })} /></Field>
          <button className="somip-btn somip-btn-primary" style={{ width: "100%", justifyContent: "center", marginBottom: 16 }} onClick={submitAssign}>
            <Check size={15} /> Affecter
          </button>
          <p style={{ margin: "0 0 8px", fontSize: 12, fontWeight: 700, color: C.ink }}>Historique</p>
          <table className="somip-table">
            <thead><tr><th>Camion</th><th>Station</th><th>Depuis</th><th>Jusqu'au</th></tr></thead>
            <tbody>
              {assignmentsSorted.length === 0 && <EmptyRow colSpan={4} text="Aucune affectation." />}
              {assignmentsSorted.map((a) => (
                <tr key={a.id}>
                  <td>{sites.find((s) => s.id === a.truckId)?.name || a.truckId}</td>
                  <td>{sites.find((s) => s.id === a.stationId)?.name || a.stationId}</td>
                  <td className="somip-mono">{a.startDate}</td>
                  <td className="somip-mono">{a.endDate || <Badge color={C.success}>en cours</Badge>}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}

      <div className="somip-panel" style={{ flex: "1 1 300px", padding: 18 }}>
        <h3 style={{ margin: "0 0 4px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><ClipboardList size={15} color={C.blue} />Compteurs par site</h3>
        <p style={{ margin: "0 0 14px", fontSize: 12.5, color: C.sub }}>Ajoute ou retire un compteur si la configuration physique d'un site change. Sur un camion, ça sert aussi à définir des "postes" (ex. Poste 1 / Poste 2) quand la saisie se fait en deux temps dans la journée.</p>
        <Field label="Site">
          <select className="somip-select" value={meterSiteId} onChange={(e) => setMeterSiteId(e.target.value)}>
            <optgroup label="Sites fixes">
              {stations.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
            </optgroup>
            <optgroup label="Camions">
              {trucks.map((t) => <option key={t.id} value={t.id}>{t.name}</option>)}
            </optgroup>
          </select>
        </Field>
        <table className="somip-table" style={{ marginBottom: 12 }}>
          <thead><tr><th>Compteur</th><th></th></tr></thead>
          <tbody>
            {displayedMeters.length === 0 && <EmptyRow colSpan={2} text="Aucun compteur." />}
            {displayedMeters.map((m) => (
              <tr key={m.id}>
                <td>{m.name}{m.isDefault && <span style={{ color: C.sub, fontSize: 11 }}> (par défaut)</span>}</td>
                <td style={{ textAlign: "right" }}>{!m.isDefault && <ConfirmIconButton onConfirm={() => removeSiteMeter(m)} />}</td>
              </tr>
            ))}
          </tbody>
        </table>
        <div style={{ display: "flex", gap: 8 }}>
          <input className="somip-input" style={{ flex: 1 }} value={newMeterName} onChange={(e) => setNewMeterName(e.target.value)} placeholder="Ex : Compteur 3" />
          <button className="somip-btn somip-btn-primary" onClick={submitMeter} disabled={!newMeterName.trim()}><Plus size={15} /></button>
        </div>
        <p style={{ marginTop: 10, fontSize: 11, color: C.sub }}>
          Dès que tu ajoutes un premier compteur pour un site, la liste par défaut est remplacée par celle-ci — pense à recréer les compteurs existants si besoin.
        </p>
      </div>

      <div className="somip-panel" style={{ flex: "1 1 300px", padding: 18 }}>
        <h3 style={{ margin: "0 0 4px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><Factory size={15} color={C.blue} />Cuves par site</h3>
        <p style={{ margin: "0 0 14px", fontSize: 12.5, color: C.sub }}>Pour les inventaires officiels : un site peut avoir plusieurs cuves physiques, chacune relevée séparément.</p>
        <Field label="Site">
          <select className="somip-select" value={tankSiteId} onChange={(e) => setTankSiteId(e.target.value)}>
            {stations.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
          </select>
        </Field>
        <table className="somip-table" style={{ marginBottom: 12 }}>
          <thead><tr><th>Cuve</th><th></th></tr></thead>
          <tbody>
            {currentTanks.length === 0 && <EmptyRow colSpan={2} text="Aucune cuve configurée." />}
            {currentTanks.map((t) => (
              <tr key={t.id}>
                <td>{t.name}</td>
                <td style={{ textAlign: "right" }}><ConfirmIconButton onConfirm={() => removeSiteTank(t)} /></td>
              </tr>
            ))}
          </tbody>
        </table>
        <div style={{ display: "flex", gap: 8 }}>
          <input className="somip-input" style={{ flex: 1 }} value={newTankName} onChange={(e) => setNewTankName(e.target.value)} placeholder="Ex : Cuve 1" />
          <button className="somip-btn somip-btn-primary" onClick={submitTank} disabled={!newTankName.trim()}><Plus size={15} /></button>
        </div>
      </div>

      <div className="somip-panel" style={{ flex: "1 1 300px", padding: 18 }}>
        <h3 style={{ margin: "0 0 4px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><ArrowDownCircle size={15} color={C.blue} />Compteurs de dépotage par site</h3>
        <p style={{ margin: "0 0 14px", fontSize: 12.5, color: C.sub }}>Pour les inventaires officiels : un site peut avoir plusieurs compteurs de dépotage (livraison), chacun relevé séparément.</p>
        <Field label="Site">
          <select className="somip-select" value={depotageSiteId} onChange={(e) => setDepotageSiteId(e.target.value)}>
            {stations.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
          </select>
        </Field>
        <table className="somip-table" style={{ marginBottom: 12 }}>
          <thead><tr><th>Compteur de dépotage</th><th></th></tr></thead>
          <tbody>
            {currentDepotageMeters.length === 0 && <EmptyRow colSpan={2} text="Aucun compteur de dépotage configuré." />}
            {currentDepotageMeters.map((m) => (
              <tr key={m.id}>
                <td>{m.name}</td>
                <td style={{ textAlign: "right" }}><ConfirmIconButton onConfirm={() => removeSiteDepotageMeter(m)} /></td>
              </tr>
            ))}
          </tbody>
        </table>
        <div style={{ display: "flex", gap: 8 }}>
          <input className="somip-input" style={{ flex: 1 }} value={newDepotageName} onChange={(e) => setNewDepotageName(e.target.value)} placeholder="Ex : Dépotage 1" />
          <button className="somip-btn somip-btn-primary" onClick={submitDepotageMeter} disabled={!newDepotageName.trim()}><Plus size={15} /></button>
        </div>
      </div>

      <div className="somip-panel" style={{ flex: "1 1 460px", padding: 18 }}>
        <h3 style={{ margin: "0 0 4px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><Truck size={15} color={C.blue} />Engins (saisie par engins client)</h3>
        <p style={{ margin: "0 0 14px", fontSize: 12.5, color: C.sub }}>Indépendant du compteur — un registre de traçabilité à part pour le carburant distribué à chaque engin. Jusqu'à 50 engins/jour possible.</p>
        <div style={{ background: C.bg, borderRadius: 10, padding: 12, marginBottom: 16 }}>
          <p style={{ margin: "0 0 4px", fontSize: 12.5, fontWeight: 700, color: C.ink }}>Groupe Comilog — une seule base d'engins partagée</p>
          <p style={{ margin: "0 0 10px", fontSize: 12, color: C.sub }}>CIM, CMM, Okouma, Prehomo, Gare Traction et tous les camions utilisent la même liste. Choisis le site qui porte la liste, puis applique : la saisie par engins est activée partout d'un coup.</p>
          <div style={{ display: "flex", gap: 8, flexWrap: "wrap", alignItems: "flex-end" }}>
            <div style={{ flex: "1 1 200px" }}>
              <Field label="Liste portée par">
                <select className="somip-select" value={effectiveRefId} onChange={(e) => setEnginRefId(e.target.value)}>
                  {sites.filter((s) => comilogGroupIds.includes(s.id) && !s.isMobile).map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
                </select>
              </Field>
            </div>
            <button className="somip-btn somip-btn-primary" disabled={!effectiveRefId || comilogGroupIds.length === 0} onClick={() => { if (window.confirm(`Appliquer la liste partagée à ${comilogGroupIds.length} sites/camions (Comilog + camions) ?`)) applyEnginsGroup(effectiveRefId, comilogGroupIds); }}>
              <Check size={14} /> Appliquer au groupe ({comilogGroupIds.length})
            </button>
          </div>
        </div>

        <Field label="Site ou camion">
          <select className="somip-select" value={enginSiteId} onChange={(e) => setEnginSiteId(e.target.value)}>
            <optgroup label="Sites fixes">
              {stations.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
            </optgroup>
            <optgroup label="Camions">
              {sites.filter((s) => s.isMobile).map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
            </optgroup>
          </select>
        </Field>
        {enginSite && (
          <>
            <label style={{ display: "flex", alignItems: "center", gap: 8, margin: "4px 0 10px", cursor: "pointer", fontSize: 13, fontWeight: 600, color: enginSite.enginsEnabled ? C.success : C.sub }}>
              <input type="checkbox" checked={!!enginSite.enginsEnabled} onChange={(e) => toggleSiteEnginsEnabled(enginSiteId, e.target.checked)} />
              Activer la saisie par engins pour {enginSite.isMobile ? "ce camion" : "ce site"}
            </label>
            <Field label="Liste d'engins utilisée">
              <select className="somip-select" value={enginSite.enginsSourceId || ""} onChange={(e) => setSiteEnginsSource(enginSiteId, e.target.value)}>
                <option value="">Liste propre à {enginSite.name}</option>
                {sites.filter((s) => !s.isMobile && s.id !== enginSiteId).map((s) => <option key={s.id} value={s.id}>Liste partagée de {s.name}</option>)}
              </select>
            </Field>
            {enginSite.enginsSourceId && (
              <p style={{ margin: "-4px 0 12px", fontSize: 12, color: C.orange, fontWeight: 600 }}>
                La liste ci-dessous est celle de {enginListSite?.name} — l'ajouter ou l'importer ici la met à jour pour tous les sites qui la partagent.
              </p>
            )}
          </>
        )}

        <table className="somip-table" style={{ marginBottom: 12 }}>
          <thead><tr><th>Engin</th><th>Code</th><th>Type</th><th></th></tr></thead>
          <tbody>
            {currentEngins.length === 0 && <EmptyRow colSpan={4} text="Aucun engin enregistré pour ce site." />}
            {currentEngins.map((e) => (
              <tr key={e.id}>
                <td style={{ fontWeight: 600 }}>{e.name}</td>
                <td style={{ color: C.sub }}>{e.code || "—"}</td>
                <td style={{ color: C.sub }}>{e.type || "—"}</td>
                <td style={{ textAlign: "right" }}><ConfirmIconButton onConfirm={() => removeSiteEngin(e)} /></td>
              </tr>
            ))}
          </tbody>
        </table>
        <div style={{ display: "flex", gap: 8, marginBottom: 18, flexWrap: "wrap" }}>
          <input className="somip-input" style={{ flex: "1 1 140px" }} value={newEnginName} onChange={(e) => setNewEnginName(e.target.value)} placeholder="Nom de l'engin" />
          <input className="somip-input" style={{ flex: "1 1 100px" }} value={newEnginCode} onChange={(e) => setNewEnginCode(e.target.value)} placeholder="Code (optionnel)" />
          <input className="somip-input" style={{ flex: "1 1 100px" }} value={newEnginType} onChange={(e) => setNewEnginType(e.target.value)} placeholder="Type (optionnel)" />
          <button className="somip-btn somip-btn-primary" onClick={submitEngin} disabled={!newEnginName.trim()}><Plus size={15} /></button>
        </div>

        <div style={{ borderTop: `1px solid ${C.border}`, paddingTop: 14 }}>
          <p style={{ margin: "0 0 8px", fontSize: 12.5, fontWeight: 700, color: C.ink }}>Importer une liste depuis un fichier Excel</p>
          <input type="file" accept=".xlsx,.xls" onChange={(e) => handleExcelFile(e.target.files?.[0])} style={{ fontSize: 12.5, marginBottom: 10 }} />
          {excelHeaders.length > 0 && (
            <div style={{ background: C.bg, borderRadius: 8, padding: 12 }}>
              <p style={{ margin: "0 0 10px", fontSize: 12, color: C.sub }}>Fichier : <strong>{excelFileName}</strong> — {excelRawRows.length} ligne(s) détectée(s). Vérifie la correspondance des colonnes ci-dessous :</p>
              <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 12 }}>
                <Field label="Colonne → Nom de l'engin (obligatoire)">
                  <select className="somip-select" value={excelColMap.name} onChange={(e) => setExcelColMap({ ...excelColMap, name: e.target.value })}>
                    <option value="">— Choisir —</option>
                    {excelHeaders.map((h) => <option key={h} value={h}>{h}</option>)}
                  </select>
                </Field>
                <Field label="Colonne → Code (optionnel)">
                  <select className="somip-select" value={excelColMap.code} onChange={(e) => setExcelColMap({ ...excelColMap, code: e.target.value })}>
                    <option value="">— Aucune —</option>
                    {excelHeaders.map((h) => <option key={h} value={h}>{h}</option>)}
                  </select>
                </Field>
                <Field label="Colonne → Type (optionnel)">
                  <select className="somip-select" value={excelColMap.type} onChange={(e) => setExcelColMap({ ...excelColMap, type: e.target.value })}>
                    <option value="">— Aucune —</option>
                    {excelHeaders.map((h) => <option key={h} value={h}>{h}</option>)}
                  </select>
                </Field>
              </div>
              <p style={{ margin: "0 0 6px", fontSize: 11.5, fontWeight: 700, color: C.ink }}>Aperçu ({excelPreviewRows.length} engin(s) valide(s)) :</p>
              <div style={{ maxHeight: 200, overflowY: "auto", marginBottom: 12 }}>
                <table className="somip-table">
                  <thead><tr><th>Nom</th><th>Code</th><th>Type</th></tr></thead>
                  <tbody>
                    {excelPreviewRows.slice(0, 20).map((r, i) => (
                      <tr key={i}><td>{r.name}</td><td style={{ color: C.sub }}>{r.code || "—"}</td><td style={{ color: C.sub }}>{r.type || "—"}</td></tr>
                    ))}
                  </tbody>
                </table>
                {excelPreviewRows.length > 20 && <p style={{ fontSize: 11, color: C.sub, margin: "6px 0 0" }}>… et {excelPreviewRows.length - 20} de plus.</p>}
              </div>
              <div style={{ display: "flex", gap: 8 }}>
                <button className="somip-btn somip-btn-primary" onClick={confirmExcelImport} disabled={!excelColMap.name || excelPreviewRows.length === 0}>
                  <Check size={14} /> Confirmer l'import de {excelPreviewRows.length} engin(s)
                </button>
                <button className="somip-btn somip-btn-ghost" onClick={() => { setExcelHeaders([]); setExcelRawRows([]); setExcelFileName(""); }}>Annuler</button>
              </div>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Réceptions                                                            */
/* ------------------------------------------------------------------ */
/* ------------------------------------------------------------------ */
/* Saisie journalière (écran unique : réception, sortie/camion, retour) */
/* ------------------------------------------------------------------ */
/* ---- Suivi Petro / Total d'un site (Gare Traction) : mêmes cuves et même index, volumes AMBIANTS uniquement ----
   Stock Petro = réceptions Petro − sorties Petro (cumul). Stock Total = stock de la cuve − stock Petro. */
function SuiviOriginePanel({ site, movements, inventaires, date }) {
  const [du, setDu] = useState(() => `${String(date).slice(0, 7)}-01`);
  const [au, setAu] = useState(date);
  useEffect(() => { setAu(date); setDu(`${String(date).slice(0, 7)}-01`); }, [date]);
  const gas = movements.filter((m) => m.siteId === site.id && (m.product || "gasoil") === "gasoil" && (m.type === "reception" || m.type === "sortie" || m.type === "sortie_camion"));
  const somme = (list, types, petro) => list.filter((m) => types.includes(m.type) && ((m.origine === "petro") === petro)).reduce((a, m) => a + (Number(m.quantity) || 0), 0);
  const periode = gas.filter((m) => m.date >= du && m.date <= au);
  const jusquAu = gas.filter((m) => m.date <= au);
  const recP = somme(periode, ["reception"], true), recT = somme(periode, ["reception"], false);
  const sorP = somme(periode, ["sortie", "sortie_camion"], true), sorT = somme(periode, ["sortie", "sortie_camion"], false);
  const stockPetro = somme(jusquAu, ["reception"], true) - somme(jusquAu, ["sortie", "sortie_camion"], true);
  const stockCuve = stockThroughDate(site, movements, au, inventaires);
  const stockTotal = stockCuve - stockPetro;
  const lignesPetro = gas.filter((m) => m.origine === "petro" && m.date >= du && m.date <= au).sort((a, b) => (a.date + (a.createdAt || "")).localeCompare(b.date + (b.createdAt || "")));
  let cumul = somme(gas.filter((m) => m.date < du), ["reception"], true) - somme(gas.filter((m) => m.date < du), ["sortie", "sortie_camion"], true);
  const avecSolde = lignesPetro.map((m) => { cumul += m.type === "reception" ? m.quantity : -m.quantity; return { m, solde: cumul }; });
  const td = { padding: "6px 8px", textAlign: "right" };
  return (
    <div className="somip-panel" style={{ flex: "1 1 380px", padding: 18 }} data-testid="suivi-origine">
      <h3 style={{ margin: "0 0 4px", fontSize: 14 }}>Suivi Petro / Total — {site.name} (litres ambiants)</h3>
      <p style={{ margin: "0 0 10px", fontSize: 11.5, color: C.sub }}>Même cuve, même index : le produit se choisit à chaque réception et à chaque sortie. Stock Total = stock de la cuve − stock Petro.</p>
      <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 10, alignItems: "end" }}>
        <Field label="Du"><input type="date" className="somip-input" value={du} onChange={(e) => setDu(e.target.value)} /></Field>
        <Field label="Au"><input type="date" className="somip-input" value={au} onChange={(e) => setAu(e.target.value)} /></Field>
      </div>
      <table className="somip-table">
        <thead><tr><th></th><th style={{ textAlign: "right" }}>Petro</th><th style={{ textAlign: "right" }}>Total</th></tr></thead>
        <tbody>
          <tr><td>Réceptions de la période</td><td className="somip-mono" style={td}>{fmt(recP)} L</td><td className="somip-mono" style={td}>{fmt(recT)} L</td></tr>
          <tr><td>Sorties de la période</td><td className="somip-mono" style={td}>{fmt(sorP)} L</td><td className="somip-mono" style={td}>{fmt(sorT)} L</td></tr>
          <tr style={{ fontWeight: 700 }}><td>Stock en cuve au {au}</td><td className="somip-mono" style={{ ...td, color: C.orange }} data-testid="stock-petro">{fmt(stockPetro)} L</td><td className="somip-mono" style={{ ...td, color: C.blue }} data-testid="stock-total">{fmt(stockTotal)} L</td></tr>
          <tr><td style={{ color: C.sub }}>Stock total de la cuve (Petro + Total)</td><td colSpan={2} className="somip-mono" style={{ ...td, color: C.sub }}>{fmt(stockCuve)} L</td></tr>
        </tbody>
      </table>
      {avecSolde.length > 0 && (
        <table className="somip-table" style={{ marginTop: 12 }}>
          <thead><tr><th>Date</th><th>Mouvement Petro</th><th style={{ textAlign: "right" }}>Quantité</th><th style={{ textAlign: "right" }}>Stock Petro</th></tr></thead>
          <tbody>{avecSolde.map(({ m, solde }) => (
            <tr key={m.id}><td>{m.date}</td><td>{m.type === "reception" ? `Réception${m.ref ? ` ${m.ref}` : ""}` : `Sortie${m.destinataire ? ` — ${m.destinataire}` : ""}`}</td><td className="somip-mono" style={{ ...td, color: m.type === "reception" ? C.success : C.danger }}>{m.type === "reception" ? "+" : "−"}{fmt(m.quantity)} L</td><td className="somip-mono" style={td}>{fmt(solde)} L</td></tr>
          ))}</tbody>
        </table>
      )}
    </div>
  );
}

function DailyEntryView({ sites, movements, inventaires, productStocks, siteMeters, addMovement, addInventaire, deleteMovement, editMovementTempDensite, updateSortie, deleteInventaire, refreshSiteDate, settings, canWrite, canManage, assignedSiteIds, truckAssignments }) {
  const hasSiteRestriction = assignedSiteIds && assignedSiteIds.length > 0;
  const activeSites = sites.filter((s) => s.active !== false);
  const availableSites = hasSiteRestriction ? activeSites.filter((s) => assignedSiteIds.includes(s.id)) : activeSites;
  const [siteId, setSiteId] = useState((hasSiteRestriction ? assignedSiteIds[0] : sites[0]?.id) || "");
  const [product, setProduct] = useState("gasoil");
  const [date, setDate] = useState(todayStr());
  const [receptions, setReceptions] = useState([{ quantite: "", ref: "", tempSite: "", densSite: "" }]);
  // Ajout/correction a posteriori de la température et de la densité d'une réception déjà
  // enregistrée (un opérateur les a parfois oubliées sur le moment) — Superviseur uniquement.
  const [editingTempId, setEditingTempId] = useState(null);
  const [editingSortieId, setEditingSortieId] = useState(null);
  const [sortieEditForm, setSortieEditForm] = useState({ destinataire: "", indexAvant: "", indexApres: "", origine: "total" });
  const startEditSortie = (m) => { setEditingSortieId(m.id); setSortieEditForm({ destinataire: m.destinataire || "", indexAvant: m.indexAvant !== undefined ? String(m.indexAvant) : "", indexApres: m.indexApres !== undefined ? String(m.indexApres) : "", origine: m.origine === "petro" ? "petro" : "total" }); };
  const saveEditSortie = async () => { const ok = await updateSortie({ id: editingSortieId, ...sortieEditForm, origine: suiviOrigine ? sortieEditForm.origine : undefined }); if (ok) setEditingSortieId(null); };
  const [tempEditForm, setTempEditForm] = useState({ temperatureC: "", densiteObservee: "" });
  const startEditTemp = (m) => {
    setEditingTempId(m.id);
    setTempEditForm({ temperatureC: m.temperatureSite !== undefined ? String(m.temperatureSite) : "", densiteObservee: m.densiteSite !== undefined ? String(m.densiteSite) : "" });
  };
  const saveEditTemp = () => {
    editMovementTempDensite({ id: editingTempId, temperatureC: tempEditForm.temperatureC, densiteObservee: tempEditForm.densiteObservee });
    setEditingTempId(null);
  };
  const [indexAvant, setIndexAvant] = useState("");
  const [indexApres, setIndexApres] = useState("");
  const [compteur, setCompteur] = useState("");
  const [compteurReadings, setCompteurReadings] = useState([{ compteur: "", indexAvant: "", indexApres: "" }]);
  const [indexBloque, setIndexBloque] = useState(false);
  const [sortieDirecte, setSortieDirecte] = useState("");
  const [chargements, setChargements] = useState([{ camion: "", quantite: "" }]);
  const [retoursCuve, setRetoursCuve] = useState([{ camion: "", quantite: "" }]);
  const [destinataire, setDestinataire] = useState("");
  const [origineSortie, setOrigineSortie] = useState("total"); // Gare Traction : origine du produit sorti (Total / Petro)
  const [retourQty, setRetourQty] = useState("");
  const [retourNote, setRetourNote] = useState("");
  const [retourCamionTruckId, setRetourCamionTruckId] = useState("");
  const [retourCuveTruckQty, setRetourCuveTruckQty] = useState("");
  const [retourCuveTruckNote, setRetourCuveTruckNote] = useState("");
  // Transfert entre camions laitiers : chaque camion saisit SON côté (envoyé / reçu), comme pour les chargements — pas de miroir automatique.
  const [tcSens, setTcSens] = useState("envoye");
  const [tcAutre, setTcAutre] = useState("");
  const [tcQty, setTcQty] = useState("");
  const [tempC, setTempC] = useState("");
  const [densite, setDensite] = useState("");
  const [stockFinMesure, setStockFinMesure] = useState("");
  const [commentaireInv, setCommentaireInv] = useState("");
  const [stockFinPhotos, setStockFinPhotos] = useState([]);
  const [stockDebutConfirm, setStockDebutConfirm] = useState("");

  // À l'ouverture de cette page, et à chaque changement de site ou de date, on va chercher
  // directement sur le serveur la version la plus à jour de CETTE saisie précise — sans attendre
  // le prochain passage du rafraîchissement automatique global (toutes les 5 minutes). Ça évite
  // qu'une saisie faite entre-temps par un autre opérateur n'apparaisse comme "vide" ici.
  useEffect(() => {
    refreshSiteDate?.(siteId, date, product);
  }, [siteId, date, product]); // eslint-disable-line react-hooks/exhaustive-deps

  const truckSites = sites.filter((s) => s.isMobile);
  const stationSites = sites.filter((s) => !s.isMobile);
  const isLubSite = LUBRICANT_SITE_IDS.includes(siteId);
  const isLub = product !== "gasoil";
  const lubDensite = LUBRICANTS.find((l) => l.id === product)?.densite || 0;
  const isMobileSite = sites.find((s) => s.id === siteId)?.isMobile || false;
  const existingInv = inventaires.find((i) => i.siteId === siteId && (i.product || "gasoil") === product && i.date === date);
  const siteTemp = !!sites.find((s) => s.id === siteId)?.temporaire; // site temporaire : AMBIANT uniquement (ni température/densité, ni conversion à 15 °C)
  // Gare Traction : suivi séparé des réceptions et sorties « Petro » (ambiant seulement), même cuve et même index que Total.
  const suiviOrigine = /gare traction/i.test(sites.find((s) => s.id === siteId)?.name || "") && !isLub;
  const origineExtra = (o) => (suiviOrigine && o === "petro" ? { origine: "petro" } : {});
  const skipVcf = isLub || siteTemp;

  useEffect(() => { if (!isLubSite) setProduct("gasoil"); }, [siteId, isLubSite]);

  const site = sites.find((s) => s.id === siteId);
  const meters = metersForSite(site, siteMeters);
  useEffect(() => { setCompteur(meters[0] || "Compteur"); }, [siteId]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => { setCompteurReadings([{ compteur: meters[0] || "Compteur", indexAvant: "", indexApres: "" }]); }, [siteId]); // eslint-disable-line react-hooks/exhaustive-deps
  const lastIndexForMeter = (meterName) => movements
    .filter((m) => m.siteId === siteId && (m.product || "gasoil") === "gasoil" && (m.compteur || meters[0]) === meterName && (m.type === "sortie" || m.type === "sortie_camion" || m.type === "retour_camion") && m.indexApres !== undefined)
    .sort((a, b) => (a.date + (a.createdAt || "")).localeCompare(b.date + (b.createdAt || "")))
    .slice(-1)[0]?.indexApres;
  const productStockEntry = productStocks.find((p) => p.siteId === siteId && p.product === product);
  const stockDebut = isLub
    ? stockBeforeDateProduct(productStockEntry?.stockInitial || 0, movements, siteId, product, date, inventaires)
    : (site ? stockBeforeDate(site, movements, date, inventaires) : 0);
  const isFirstOfMonth = date.slice(-2) === "01";

  useEffect(() => {
    if (isFirstOfMonth) setStockDebutConfirm(String(Math.round(stockDebut)));
    else setStockDebutConfirm("");
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [siteId, product, date]);
  const stockDebutEffective = isFirstOfMonth && stockDebutConfirm !== "" ? Number(stockDebutConfirm) : stockDebut;
  const receptionN = receptions.reduce((a, r) => a + (Number(r.quantite) || 0), 0);
  const retourN = (isLub || isMobileSite) ? 0 : (isLubSite ? retoursCuve.reduce((a, r) => a + (Number(r.quantite) || 0), 0) : (Number(retourQty) || 0));
  const retourCuveTruckN = isMobileSite ? (Number(retourCuveTruckQty) || 0) : 0;
  const autresCamions = truckSites.filter((t) => t.id !== siteId && t.active !== false);
  const tcN = isMobileSite && !isLub ? (Number(tcQty) || 0) : 0;
  const tcDelta = tcSens === "recu" ? tcN : -tcN;
  const tcValide = tcN === 0 || (tcAutre !== "" && autresCamions.some((t) => t.id === tcAutre));
  // Tout site gasoil (fixe ou camion) passe par la liste répétable de compteurs — même avec un
  // seul compteur configuré, ça permet d'en ajouter un second directement depuis la Saisie
  // journalière, sans devoir d'abord le configurer sur la page Sites. Les lubrifiants restent à
  // part (index simple, pas de notion de plusieurs postes).
  const isMultiCompteurEntry = !isLub;
  const readingFlows = compteurReadings.map((r) => ({
    ...r,
    flow: r.indexAvant !== "" && r.indexApres !== "" ? Number(r.indexApres) - Number(r.indexAvant) : 0,
    valid: r.indexAvant === "" && r.indexApres === "" ? true : (r.indexAvant !== "" && r.indexApres !== "" && Number(r.indexApres) > Number(r.indexAvant)),
  }));
  const sortieQtySingle = indexAvant !== "" && indexApres !== "" ? Number(indexApres) - Number(indexAvant) : 0;
  const sortieValidSingle = indexAvant === "" && indexApres === "" ? true : (indexAvant !== "" && indexApres !== "" && sortieQtySingle > 0);
  // Panne de compteur (Superviseur uniquement) : la vente du jour est saisie directement, sans
  // passer par l'index — utile quand le compteur est bloqué et ne peut pas être relevé.
  const sortieQty = indexBloque ? (Number(sortieDirecte) || 0) : (isMultiCompteurEntry ? readingFlows.reduce((a, r) => a + r.flow, 0) : sortieQtySingle);
  const sortieValid = indexBloque ? true : (isMultiCompteurEntry ? readingFlows.every((r) => r.valid) : sortieValidSingle);
  const totalChargements = isLubSite && !isLub ? chargements.reduce((a, c) => a + (Number(c.quantite) || 0), 0) : 0;
  const chargementsValid = totalChargements <= sortieQty;
  const venteStation = isLubSite && !isLub ? Math.max(0, sortieQty - totalChargements) : sortieQty;
  // Sur un camion, le retour cuve passe par le même compteur que les ventes : l'index mesure le
  // flux total (vente terrain + retour cuve confondus), le retour cuve doit donc être déduit de
  // la vente réelle plutôt que soustrait une seconde fois du stock.
  // Le retour cuve peut être saisi séparément de l'index (un compteur à la fois) : pas de
  // comparaison avec sortieQty de cette session précise, qui pourrait être vide ce jour-là.
  const venteTruck = isMobileSite ? Math.max(0, sortieQty - retourCuveTruckN) : sortieQty;
  const stockTheoriqueAmbiant = stockDebutEffective + receptionN + retourN - sortieQty + (tcN > 0 ? tcDelta : 0);
  const stockTheorique15 = !skipVcf && site ? stockBeforeDate15(site, movements, date, inventaires) : 0;

  // Chaque produit (gasoil, chaque lubrifiant) et chaque camion a son propre compteur de sortie.
  const lastIndexForSite = movements
    .filter((m) => m.siteId === siteId && (m.product || "gasoil") === product && (meters.length > 1 ? (m.compteur || meters[0]) === compteur : true) && ((isLub || isMobileSite) ? m.type === "sortie" : (m.type === "sortie" || m.type === "sortie_camion" || m.type === "retour_camion")) && m.indexApres !== undefined)
    .sort((a, b) => (a.date + (a.createdAt || "")).localeCompare(b.date + (b.createdAt || "")))
    .slice(-1)[0]?.indexApres;
  const indexMismatch = lastIndexForSite !== undefined && indexAvant !== "" && Number(indexAvant) !== lastIndexForSite;

  const vcfFor = (qty) => (skipVcf ? null : correctVolumeTo15({ volumeAmbiant: qty, tempC: tempC === "" ? NaN : Number(tempC), densiteObservee: Number(densite) || 0 }));
  const vcfExtra = (qty) => {
    const r = vcfFor(qty);
    return r ? { temperatureC: Number(tempC), densiteObservee: Number(densite), densite15: r.densite15, vcf: r.vcf, volumeCorrige15: r.volume15 } : {};
  };
  const vcfPreview = skipVcf ? null : vcfFor(receptionN || sortieQty || retourN || retourCuveTruckN || 1);

  // Mesure prélevée SUR SITE à chaque réception de gasoil d'un site : obligatoire (température ET densité) dès qu'un N° de bon de livraison est saisi.

  const mesureSiteActive = !isMobileSite && !isLub && !siteTemp;

  const receptionLignes = receptions.map((r) => {

    const qty = Number(r.quantite) || 0, tOk = nombreSaisi(r.tempSite), dOk = nombreSaisi(r.densSite);

    const exigeMesure = mesureSiteActive && qty > 0 && String(r.ref || "").trim() !== "" && !(suiviOrigine && r.origine === "petro");

    return { qty, tOk, dOk, exigeMesure, manque: exigeMesure && !(tOk && dOk), partielle: mesureSiteActive && qty > 0 && !exigeMesure && tOk !== dOk, avertissements: mesureSiteActive ? avertissementsMesureSite(r.tempSite, r.densSite) : [] };

  });

  const receptionsMesureOk = !receptionLignes.some((l) => l.manque);

  const receptionExtra = (r, qty) => (suiviOrigine && r.origine === "petro" ? { origine: "petro" } : mesureSiteActive && nombreSaisi(r.tempSite) && nombreSaisi(r.densSite) ? receptionMesureSiteFields(qty, r.tempSite, r.densSite) : vcfExtra(qty));

  const stockFinN = Number(stockFinMesure) || 0;
  const vcfFin = skipVcf ? null : correctVolumeTo15({ volumeAmbiant: stockFinN, tempC: tempC === "" ? NaN : Number(tempC), densiteObservee: Number(densite) || 0 });
  // Le Gain/Perte "officiel" est toujours en base ambiante (voir addInventaire) : le 15°C est
  // indicatif (page dédiée), il ne doit jamais se mélanger au résultat de l'équation de stock.
  const has15 = !!vcfFin;
  const theoriqueUsed = stockTheoriqueAmbiant;
  const physiqueUsed = stockFinN;
  const ecart = stockFinMesure === "" ? null : physiqueUsed - theoriqueUsed;
  const preview = ecart === null ? null : classifyEcart(ecart, theoriqueUsed, settings.objectifFreinte);

  const hasSomethingToSave = receptionN > 0 || sortieQty > 0 || retourN > 0 || retourCuveTruckN > 0 || tcN > 0 || stockFinMesure !== "";
  const stockFinConflict = stockFinMesure !== "" && !!existingInv;
  const photosWithoutStockFin = stockFinPhotos.length > 0 && stockFinMesure === "";
  const canSubmit = sortieValid && chargementsValid && hasSomethingToSave && receptionsMesureOk && tcValide && !stockFinConflict && !photosWithoutStockFin && (!isFirstOfMonth || !hasSomethingToSave || stockDebutConfirm !== "");

  const resetDayFields = () => {
    setReceptions([{ quantite: "", ref: "", tempSite: "", densSite: "" }]);
    setIndexAvant(""); setIndexApres(""); setDestinataire(""); setChargements([{ camion: "", quantite: "" }]);
    setIndexBloque(false); setSortieDirecte(""); setOrigineSortie("total");
    setCompteurReadings([{ compteur: meters[0] || "Compteur", indexAvant: "", indexApres: "" }]);
    setRetourQty(""); setRetourNote(""); setRetourCamionTruckId(""); setRetoursCuve([{ camion: "", quantite: "" }]); setRetourCuveTruckQty(""); setRetourCuveTruckNote(""); setTcSens("envoye"); setTcAutre(""); setTcQty(""); setTempC(""); setDensite("");
    setStockFinMesure(""); setCommentaireInv(""); setStockFinPhotos([]);
  };

  const [submitting, setSubmitting] = useState(false);

  const submit = async () => {
    if (!siteId || !date || !canSubmit || submitting) return;
    setSubmitting(true);
    try {
      if (isFirstOfMonth) {
        const diff = Number(stockDebutConfirm) - stockDebut;
        if (Math.abs(diff) >= 1) {
          const prev = new Date(date);
          prev.setDate(prev.getDate() - 1);
          const adjDate = `${prev.getFullYear()}-${pad2(prev.getMonth() + 1)}-${pad2(prev.getDate())}`;
          const ok = await addMovement({ siteId, product, type: "ajustement", date: adjDate, quantity: Math.abs(diff), delta: diff, commentaire: "Confirmation du stock début de mois" });
          if (!ok) return;
        }
      }
      if (receptionN > 0) {
        for (const r of receptions) {
          const qty = Number(r.quantite) || 0;
          if (qty > 0) {
            const ok = await addMovement({ siteId, product, type: "reception", date, quantity: qty, delta: qty, ref: r.ref, ...receptionExtra(r, qty) });
            if (!ok) return;
          }
        }
      }
      if (sortieQty > 0) {
        const compteurField = meters.length > 1 ? compteur : undefined;
        if (indexBloque) {
          // Panne de compteur (Superviseur) : la quantité saisie est le flux total (comme le
          // ferait le compteur) — les chargements laitiers doivent en être déduits pour obtenir
          // la vraie vente, exactement comme en fonctionnement normal (venteStation).
          if (venteStation > 0) {
            const ok = await addMovement({ siteId, product, type: "sortie", date, ...origineExtra(origineSortie), quantity: venteStation, delta: -venteStation, commentaire: "Compteur en panne — saisie directe sans index", destinataire, compteur: compteurField, ...vcfExtra(venteStation) });
            if (!ok) return;
          }
          if (isLubSite && !isLub) {
            for (const c of chargements) {
              const qty = Number(c.quantite) || 0;
              if (qty > 0 && c.camion) {
                const ok2 = await addMovement({ siteId, product, type: "sortie_camion", date, quantity: qty, delta: -qty, camion: c.camion, ...vcfExtra(qty) });
                if (!ok2) return;
                // Le chargement crée automatiquement la réception côté camion (transfert ou non) : aucune double saisie.
                const label = chargementMirrorComment(sites, truckAssignments || [], c.camion, siteId, date);
                const ok3 = await addMovement({ siteId: c.camion, product, type: "reception", date, quantity: qty, delta: qty, commentaire: label, ...vcfExtra(qty) });
                if (!ok3) return;
              }
            }
          }
        } else if (isMultiCompteurEntry) {
          // Le(s) compteur(s) mesurent le flux total (vente + chargements camions confondus) :
          // on répartit les chargements sur les compteurs saisis (dans l'ordre), puis on
          // enregistre le reliquat "vente" par compteur avec son propre index.
          let remaining = totalChargements;
          for (const r of readingFlows) {
            if (r.flow <= 0) continue;
            const used = Math.min(r.flow, remaining);
            remaining -= used;
            const vente = r.flow - used;
            if (vente > 0) {
              const ok = await addMovement({ siteId, product, type: "sortie", date, ...origineExtra(origineSortie), quantity: vente, delta: -vente, indexAvant: Number(r.indexAvant), indexApres: Number(r.indexApres), compteur: r.compteur || undefined, destinataire, ...vcfExtra(vente) });
              if (!ok) return;
            }
          }
          for (const c of chargements) {
            const qty = Number(c.quantite) || 0;
            if (qty > 0 && c.camion) {
              const ok = await addMovement({ siteId, product, type: "sortie_camion", date, quantity: qty, delta: -qty, camion: c.camion, ...vcfExtra(qty) });
              if (!ok) return;
              // Le chargement crée automatiquement la réception côté camion (transfert ou non) : aucune double saisie.
              const label = chargementMirrorComment(sites, truckAssignments || [], c.camion, siteId, date);
              const ok3 = await addMovement({ siteId: c.camion, product, type: "reception", date, quantity: qty, delta: qty, commentaire: label, ...vcfExtra(qty) });
              if (!ok3) return;
            }
          }
        } else if (isLub || isMobileSite) {
          // La "Sortie" enregistre toujours le flux COMPLET du compteur (jamais réduit par le
          // retour cuve) : Sortie et Retour cuve peuvent être saisis à des moments différents,
          // donc on ne peut pas se fier à ce qui est rempli "en même temps". Le retour cuve est
          // neutre pour le stock (delta 0, voir plus bas) — c'est lui qui s'ajuste, jamais la Sortie.
          const qty = sortieQty;
          if (qty > 0) {
            const ok = await addMovement({ siteId, product, type: "sortie", date, ...origineExtra(origineSortie), quantity: qty, delta: -qty, indexAvant: Number(indexAvant), indexApres: Number(indexApres), destinataire, compteur: compteurField });
            if (!ok) return;
          }
        } else {
          const ok = await addMovement({ siteId, product, type: "sortie", date, ...origineExtra(origineSortie), quantity: sortieQty, delta: -sortieQty, indexAvant: Number(indexAvant), indexApres: Number(indexApres), compteur: compteurField, destinataire, ...vcfExtra(sortieQty) });
          if (!ok) return;
        }
      }
      if (retourN > 0) {
        if (isLubSite) {
          for (const r of retoursCuve) {
            const qty = Number(r.quantite) || 0;
            if (qty > 0) {
              const ok = await addMovement({ siteId, product, type: "retour_camion", date, quantity: qty, delta: qty, camion: r.camion || undefined, ...vcfExtra(qty) });
              if (!ok) return;
            }
          }
        } else {
          const ok = await addMovement({ siteId, product, type: "retour_camion", date, quantity: retourN, delta: retourN, camion: retourCamionTruckId || undefined, destination: retourNote, ...vcfExtra(retourN) });
          if (!ok) return;
        }
      }
      if (retourCuveTruckN > 0) {
        // Delta = 0 volontairement : le retour cuve passe par le même compteur que la Sortie,
        // qui a déjà enregistré la totalité du flux (retour inclus). Ce mouvement sert seulement
        // à distinguer, pour l'affichage et les rapports, quelle part de cette Sortie était un
        // retour cuve plutôt qu'une vente terrain — sans jamais soustraire le stock une 2e fois.
        const ok = await addMovement({ siteId, product, type: "retour_cuve_camion", date, quantity: retourCuveTruckN, delta: 0, destination: retourCuveTruckNote, ...vcfExtra(retourCuveTruckN) });
        if (!ok) return;
      }
      if (tcN > 0) {
        // Variation de stock signée : −quantité si ce camion envoie, +quantité s'il reçoit ; relatedSiteId = l'autre camion.
        const ok = await addMovement({ siteId, product, type: "transfert_camion", date, quantity: tcN, delta: tcDelta, relatedSiteId: tcAutre });
        if (!ok) return;
      }
      if (stockFinMesure !== "") {
        const invExtra = vcfFin
          ? { temperatureC: Number(tempC), densiteObservee: Number(densite), densite15: vcfFin.densite15, vcf: vcfFin.vcf, stockPhysique15: vcfFin.volume15 }
          : {};
        const okInv = await addInventaire({ siteId, product, date, stockPhysique: stockFinN, commentaire: commentaireInv, photoFiles: stockFinPhotos, ...invExtra });
        if (!okInv) return;
      }
      resetDayFields();
    } finally {
      setSubmitting(false);
    }
  };

  const dayMovs = movements.filter((m) => m.siteId === siteId && (m.product || "gasoil") === product && m.date === date).sort((a, b) => (a.createdAt || "").localeCompare(b.createdAt || ""));
  // Perte/Gain du jour, visible directement ici une fois le Stock fin enregistré — basé sur les
  // mouvements RÉELLEMENT enregistrés ce jour-là (dayMovs), pas sur les champs du formulaire
  // (qui se vident après l'enregistrement), pour rester juste même après un rechargement.
  const theoriqueDuJourSauve = stockDebutEffective
    + sumQty(dayMovs, ["reception"]) + sumQty(dayMovs, ["retour_camion"])
    - sumQty(dayMovs, ["sortie"]) - sumQty(dayMovs, ["sortie_camion"]) + sumDelta(dayMovs, ["transfert_camion"]);
  const gainPerteJour = existingInv ? existingInv.stockPhysique - theoriqueDuJourSauve : null;
  // Pour un camion : la "Sortie terrain" saisie est la sortie GLOBALE de la journée (ce qui a
  // quitté la citerne), qui peut inclure une part revenue en cuve plutôt que distribuée. La vraie
  // distribution sur le terrain est donc sortie − retour cuve, affichée à part plutôt que de
  // changer l'étiquette des lignes individuelles (qui restent fidèles à ce qui a été saisi).
  const sortieGlobaleJour = sumQty(dayMovs, ["sortie"]);
  const retourCuveJour = sumQty(dayMovs, ["retour_cuve_camion"]);
  const sortieTerrainNette = isMobileSite && retourCuveJour > 0 ? sortieGlobaleJour - retourCuveJour : null;

  return (
    <div className="somip-fade">
      <div className="somip-panel" style={{ padding: 14, marginBottom: 18, display: "flex", gap: 8, flexWrap: "wrap", alignItems: "flex-end" }}>
        <div style={{ flex: "1 1 220px" }}>
          <Field label="Site">
            {hasSiteRestriction && availableSites.length === 1 ? (
              <div className="somip-input" style={{ background: C.bg, color: C.ink, fontWeight: 600, display: "flex", alignItems: "center" }}>
                {availableSites[0].name}
              </div>
            ) : (
              <select className="somip-select" value={siteId} onChange={(e) => setSiteId(e.target.value)}>
                {availableSites.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
              </select>
            )}
          </Field>
        </div>
        <div style={{ flex: "1 1 160px" }}>
          <Field label="Date"><input type="date" className="somip-input" value={date} onChange={(e) => setDate(e.target.value)} /></Field>
        </div>
        {!canWrite && <p style={{ margin: "0 0 9px", fontSize: 11.5, color: C.sub }}>Lecture seule — choisis un site et une date pour consulter les mouvements enregistrés.</p>}
      </div>

      <div style={{ display: "flex", gap: 18, alignItems: "flex-start", flexWrap: "wrap" }}>
      {canWrite && (
        <div className="somip-panel" style={{ flex: "1 1 340px", padding: 18 }}>
          <h3 style={{ margin: "0 0 14px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><ClipboardList size={15} color={C.blue} />Saisie du jour</h3>

          {isLubSite && (
            <Field label="Produit">
              <select className="somip-select" value={product} onChange={(e) => setProduct(e.target.value)}>
                {PRODUCTS.map((p) => <option key={p.id} value={p.id}>{p.label}</option>)}
              </select>
            </Field>
          )}

          {isLub && !productStockEntry && (
            <p style={{ margin: "-6px 0 12px", fontSize: 11.5, color: C.warning }}>
              Aucune capacité/stock initial défini pour {lubLabel(siteId, product, productStocks)} sur ce site — configure-le sur la page "Sites" (Superviseur).
            </p>
          )}

          {existingInv && canManage && (
            <div style={{ margin: "-6px 0 12px", padding: "9px 12px", background: "rgba(224,82,79,0.16)", borderRadius: 8, fontSize: 11.5, color: C.danger }}>
              Cette journée est déjà enregistrée pour ce site/produit (Stock fin : {fmt(existingInv.stockPhysique)} L). Pour éviter un doublon, l'enregistrement est bloqué. Si tu dois corriger cette journée, supprime d'abord la ligne "Stock fin" dans le tableau à droite, puis ressaisis.
            </div>
          )}
          {existingInv && !canManage && (
            <div style={{ margin: "-6px 0 12px", padding: "9px 12px", background: "rgba(224,82,79,0.16)", borderRadius: 8, fontSize: 11.5, color: C.danger }}>
              Cette journée est déjà enregistrée pour ce site/produit (Stock fin : {fmt(existingInv.stockPhysique)} L). Pour éviter un doublon, l'enregistrement est bloqué — demande au Superviseur de corriger si besoin.
            </div>
          )}

          <div style={{ background: C.bg, borderRadius: 8, padding: "9px 12px", marginBottom: 14, display: "flex", justifyContent: "space-between", alignItems: "center" }}>
            <span style={{ fontSize: 12.5, color: C.sub, fontWeight: 600 }}>Stock début (calculé)</span>
            <span className="somip-mono" style={{ fontWeight: 700 }}>{fmt(stockDebut)} L{isLub && ` (≈ ${fmt(stockDebut * lubDensite)} kg)`}</span>
          </div>

          {isFirstOfMonth && (
            <>
              <p style={{ margin: "0 0 6px", fontSize: 12, fontWeight: 700, color: C.warning }}>1er du mois — Stock début du mois <span style={{ color: C.danger }}>*</span></p>
              <Field label="Confirme ou corrige le stock début du mois (L, obligatoire)">
                <input type="number" className="somip-input" value={stockDebutConfirm} onChange={(e) => setStockDebutConfirm(e.target.value)} placeholder="Ex : 20000" />
              </Field>
              <p style={{ margin: "-6px 0 12px", fontSize: 11, color: C.sub }}>
                Pré-rempli avec le stock calculé automatiquement ({fmt(stockDebut)} L). Corrige cette valeur si le relevé physique de début de mois est différent — l'écart sera enregistré comme un ajustement.
              </p>
            </>
          )}

          <p style={{ margin: "0 0 6px", fontSize: 12, fontWeight: 700, color: C.ink }}>{isMobileSite ? "Chargement" : "Réception"}</p>
{receptions.map((r, idx) => {
const lg = receptionLignes[idx];
const nomChamp = !lg.tOk && !lg.dOk ? "la température ET la densité" : !lg.tOk ? "la température" : "la densité";
return (
<div key={idx} style={{ marginBottom: 8 }}>
            <div style={{ display: "flex", gap: 8, marginBottom: 6, alignItems: "flex-end" }}>
              <div style={{ flex: 1 }}>
                <Field label="Quantité reçue (L)">
                  <input type="number" className="somip-input" value={r.quantite} onChange={(e) => setReceptions((prev) => prev.map((row, i) => (i === idx ? { ...row, quantite: e.target.value } : row)))} placeholder="0" />
                </Field>
              </div>
              {!isMobileSite && (
                <div style={{ flex: 1 }}>
                  <Field label="N° Bon de livraison">
                    <input className="somip-input" value={r.ref} onChange={(e) => setReceptions((prev) => prev.map((row, i) => (i === idx ? { ...row, ref: e.target.value } : row)))} placeholder="BL-XXXX" />
                  </Field>
                </div>
              )}
              {suiviOrigine && (
                <div style={{ flex: "0 0 120px" }}>
                  <Field label="Produit">
                    <select className="somip-select" data-testid={`origine-rec-${idx}`} value={r.origine === "petro" ? "petro" : "total"} onChange={(e) => setReceptions((prev) => prev.map((row, i) => (i === idx ? { ...row, origine: e.target.value } : row)))}>
                      <option value="total">Total</option>
                      <option value="petro">Petro</option>
                    </select>
                  </Field>
                </div>
              )}
              {receptions.length > 1 && (
                <button onClick={() => setReceptions((prev) => prev.filter((_, i) => i !== idx))} style={{ border: "none", background: "none", cursor: "pointer", padding: "9px 4px" }}>
                  <X size={16} color={C.danger} />
                </button>
              )}
            </div>
{mesureSiteActive && (
<div style={{ display: "flex", gap: 8, marginBottom: 4 }} data-testid={`mesure-site-${idx}`}>
<div style={{ flex: 1 }}>
<Field label={`Température site (°C)${lg.exigeMesure ? " *" : ""}`}>
<input type="number" step="0.1" className="somip-input" data-testid={`temp-site-${idx}`} style={lg.manque && !lg.tOk ? { borderColor: C.danger } : undefined} value={r.tempSite} onChange={(e) => setReceptions((prev) => prev.map((row, i) => (i === idx ? { ...row, tempSite: e.target.value } : row)))} placeholder="Ex : 28.5" />
</Field>
</div>
<div style={{ flex: 1 }}>
<Field label={`Densité site (kg/m³)${lg.exigeMesure ? " *" : ""}`}>
<input type="number" step="0.1" className="somip-input" data-testid={`dens-site-${idx}`} style={lg.manque && !lg.dOk ? { borderColor: C.danger } : undefined} value={r.densSite} onChange={(e) => setReceptions((prev) => prev.map((row, i) => (i === idx ? { ...row, densSite: e.target.value } : row)))} placeholder="Ex : 845" />
</Field>
</div>
</div>
)}
{lg.manque && <p data-testid={`mesure-erreur-${idx}`} style={{ margin: "0 0 6px", fontSize: 11.5, color: C.danger, fontWeight: 600 }}>⛔ Réception {idx + 1} (bon {String(r.ref).trim()}) : {nomChamp} prélevée{lg.tOk || lg.dOk ? "" : "s"} sur site {lg.tOk || lg.dOk ? "est obligatoire" : "sont obligatoires"} avec un N° de bon de livraison. Enregistrement bloqué tant que ce n'est pas renseigné.</p>}
{lg.partielle && <p style={{ margin: "0 0 6px", fontSize: 11.5, color: C.warning }}>⚠ Renseigne la température ET la densité du site (ou aucune des deux) : une seule valeur n'est pas prise en compte.</p>}
{lg.avertissements.map((w, k) => <p key={k} data-testid={`mesure-avert-${idx}-${k}`} style={{ margin: "0 0 6px", fontSize: 11.5, color: C.warning }}>⚠ {w}</p>)}
</div>
);
})}
          <button className="somip-btn somip-btn-secondary" style={{ fontSize: 12, padding: "6px 12px", marginBottom: 10 }} onClick={() => setReceptions((prev) => [...prev, { quantite: "", ref: "", tempSite: "", densSite: "" }])}>
            <Plus size={13} /> Ajouter une réception
          </button>
          {receptions.filter((r) => Number(r.quantite) > 0).length > 1 && (
            <p style={{ margin: "-4px 0 10px", fontSize: 11, color: C.sub }}>
              Total reçu : {fmt(receptionN)} L, sur {receptions.filter((r) => Number(r.quantite) > 0).length} réceptions.
            </p>
          )}
          {isMobileSite && (
            <p style={{ margin: "-6px 0 10px", fontSize: 11, color: C.warning }}>
              Pense à saisir aussi ce chargement côté Prehomo/Okouma (Chargement laitiers) — les deux côtés sont indépendants. Pas de N° de bon pour un chargement interne.
            </p>
          )}
          {isLub && receptionN > 0 && <p style={{ margin: "-6px 0 10px", fontSize: 11, color: C.sub }}>≈ {fmt(receptionN * lubDensite)} kg</p>}

          {canWrite && (
            <label style={{ display: "flex", alignItems: "center", gap: 7, margin: "10px 0 8px", cursor: "pointer", fontSize: 12, color: C.warning, fontWeight: 600 }}>
              <input type="checkbox" checked={indexBloque} onChange={(e) => setIndexBloque(e.target.checked)} />
              Compteur en panne — saisir la sortie directement, sans index
            </label>
          )}
          {indexBloque ? (
            <>
              <p style={{ margin: "0 0 6px", fontSize: 12, fontWeight: 700, color: C.ink }}>Sortie (saisie directe — compteur en panne)</p>
              <Field label="Quantité sortie (L)"><input type="number" className="somip-input" value={sortieDirecte} onChange={(e) => setSortieDirecte(e.target.value)} placeholder="0" /></Field>
              <p style={{ margin: "-4px 0 10px", fontSize: 11, color: C.sub }}>Le compteur ne sera pas mis à jour — pense à noter l'index réel dès qu'il redevient lisible.</p>
              {isLubSite && !isLub && (
                <>
                  <p style={{ margin: "10px 0 6px", fontSize: 12, fontWeight: 700, color: C.ink }}>Chargement laitiers (prélevé sur cette sortie)</p>
                  {chargements.map((c, idx) => (
                    <div key={idx} style={{ display: "flex", gap: 8, marginBottom: 6, alignItems: "flex-end" }}>
                      <div style={{ flex: 1 }}>
                        <Field label="Camion">
                          <select className="somip-select" value={c.camion} onChange={(e) => setChargements((prev) => prev.map((r, i) => (i === idx ? { ...r, camion: e.target.value } : r)))}>
                            <option value="">— choisir —</option>
                            {truckSites.map((t) => <option key={t.id} value={t.id}>{t.name}</option>)}
                          </select>
                        </Field>
                      </div>
                      <div style={{ flex: 1 }}>
                        <Field label="Quantité chargée (L)">
                          <input type="number" className="somip-input" value={c.quantite} onChange={(e) => setChargements((prev) => prev.map((r, i) => (i === idx ? { ...r, quantite: e.target.value } : r)))} placeholder="0" />
                        </Field>
                      </div>
                      {chargements.length > 1 && (
                        <button onClick={() => setChargements((prev) => prev.filter((_, i) => i !== idx))} style={{ border: "none", background: "none", cursor: "pointer", padding: "9px 4px" }}>
                          <X size={16} color={C.danger} />
                        </button>
                      )}
                    </div>
                  ))}
                  <button className="somip-btn somip-btn-secondary" style={{ fontSize: 12, padding: "6px 12px", marginBottom: 10 }} onClick={() => setChargements((prev) => [...prev, { camion: "", quantite: "" }])}>
                    <Plus size={13} /> Ajouter un camion
                  </button>
                  {!chargementsValid && <p style={{ margin: "-4px 0 10px", fontSize: 11.5, color: C.danger }}>Le total chargé ({fmt(totalChargements)} L) dépasse la quantité saisie ({fmt(sortieQty)} L).</p>}
                  {sortieQty > 0 && (
                    <div style={{ background: C.bg, borderRadius: 8, padding: "9px 12px", marginBottom: 12, fontSize: 12.5 }}>
                      <div style={{ display: "flex", justifyContent: "space-between", marginBottom: totalChargements > 0 ? 4 : 0 }}>
                        <span style={{ color: C.sub, fontWeight: 600 }}>Vente réelle (déduite des chargements)</span>
                        <span className="somip-mono" style={{ fontWeight: 700 }}>{fmt(venteStation)} L</span>
                      </div>
                      {totalChargements > 0 && (
                        <div style={{ display: "flex", justifyContent: "space-between" }}>
                          <span style={{ color: C.sub, fontWeight: 600 }}>Chargements laitiers (total)</span>
                          <span className="somip-mono" style={{ fontWeight: 700, color: C.orange }}>{fmt(totalChargements)} L</span>
                        </div>
                      )}
                    </div>
                  )}
                </>
              )}
            </>
          ) : isMultiCompteurEntry ? (
            <>
              <p style={{ margin: "10px 0 6px", fontSize: 12, fontWeight: 700, color: C.ink }}>{isLubSite ? "Sortie (compteurs — flux total : vente + chargements camions)" : isMobileSite ? "Sortie Fiche Terrain (postes)" : "Sortie (compteurs)"}</p>
              {suiviOrigine && (
                <div style={{ display: "flex", alignItems: "center", gap: 10, margin: "0 0 8px", fontSize: 12.5 }}>
                  <span style={{ fontWeight: 600, color: C.sub }}>Produit sorti :</span>
                  <label style={{ cursor: "pointer" }}><input type="radio" name="origine-sortie" checked={origineSortie !== "petro"} onChange={() => setOrigineSortie("total")} /> Total</label>
                  <label style={{ cursor: "pointer" }}><input type="radio" name="origine-sortie" data-testid="origine-sortie-petro" checked={origineSortie === "petro"} onChange={() => setOrigineSortie("petro")} /> Petro</label>
                  <span style={{ color: C.sub, fontSize: 11.5 }}>(si une journée mélange les deux, enregistre deux saisies : index continus)</span>
                </div>
              )}
              {compteurReadings.map((r, idx) => {
                const lastIdx = r.compteur ? lastIndexForMeter(r.compteur) : undefined;
                const mismatch = lastIdx !== undefined && r.indexAvant !== "" && Number(r.indexAvant) !== lastIdx;
                const meterOptions = Array.from(new Set([...meters, ...compteurReadings.map((row) => row.compteur)]));
                return (
                  <div key={idx} style={{ border: `1px solid ${C.border}`, borderRadius: 8, padding: 10, marginBottom: 8 }}>
                    <div style={{ display: "flex", gap: 8, alignItems: "flex-end" }}>
                      {compteurReadings.length > 1 && (
                        <div style={{ flex: 1 }}>
                          <Field label={isMobileSite ? "Poste" : "Compteur"}>
                            <select className="somip-select" value={r.compteur} onChange={(e) => setCompteurReadings((prev) => prev.map((row, i) => (i === idx ? { ...row, compteur: e.target.value } : row)))}>
                              {meterOptions.map((m) => <option key={m} value={m}>{m}</option>)}
                            </select>
                          </Field>
                        </div>
                      )}
                      <div style={{ flex: 1 }}><Field label="Index avant"><input type="number" className="somip-input" value={r.indexAvant} onChange={(e) => setCompteurReadings((prev) => prev.map((row, i) => (i === idx ? { ...row, indexAvant: e.target.value } : row)))} placeholder="Ex : 45210" /></Field></div>
                      <div style={{ flex: 1 }}><Field label="Index après"><input type="number" className="somip-input" value={r.indexApres} onChange={(e) => setCompteurReadings((prev) => prev.map((row, i) => (i === idx ? { ...row, indexApres: e.target.value } : row)))} placeholder="Ex : 47210" /></Field></div>
                      {compteurReadings.length > 1 && (
                        <button onClick={() => setCompteurReadings((prev) => prev.filter((_, i) => i !== idx))} style={{ border: "none", background: "none", cursor: "pointer", padding: "9px 4px" }}>
                          <X size={16} color={C.danger} />
                        </button>
                      )}
                    </div>
                    {lastIdx !== undefined && (
                      <p style={{ margin: "4px 0 0", fontSize: 11, color: mismatch ? C.warning : C.sub }}>
                        Dernier index enregistré ({r.compteur}) : {fmt(lastIdx)}{mismatch && " — vérifie ton index avant."}
                      </p>
                    )}
                  </div>
                );
              })}
              {compteurReadings.length < Math.max(meters.length, 6) && (
                <button className="somip-btn somip-btn-secondary" style={{ fontSize: 12, padding: "6px 12px", marginBottom: 10 }} onClick={() => {
                  const used = compteurReadings.map((r) => r.compteur);
                  const next = meters.find((m) => !used.includes(m)) || `Compteur ${compteurReadings.length + 1}`;
                  setCompteurReadings((prev) => [...prev, { compteur: next, indexAvant: "", indexApres: "" }]);
                }}>
                  <Plus size={13} /> Ajouter un 2e compteur (même journée)
                </button>
              )}
              {!sortieValid && <p style={{ margin: "-6px 0 10px", fontSize: 11.5, color: C.danger }}>L'index après doit être supérieur à l'index avant, pour chaque compteur.</p>}
              {sortieQty > 0 && compteurReadings.filter((r) => r.indexAvant !== "" && r.indexApres !== "").length > 1 && (
                <div style={{ background: C.bg, borderRadius: 8, padding: "9px 12px", marginBottom: 12, fontSize: 12.5, display: "flex", justifyContent: "space-between" }}>
                  <span style={{ color: C.sub, fontWeight: 600 }}>Total sortie (tous compteurs)</span>
                  <span className="somip-mono" style={{ fontWeight: 700 }}>{fmt(sortieQty)} L</span>
                </div>
              )}

              {isLubSite && (
                <>
                  <p style={{ margin: "12px 0 6px", fontSize: 12, fontWeight: 700, color: C.ink }}>Chargement laitiers (prélevé sur ce flux)</p>
                  <p style={{ margin: "0 0 8px", fontSize: 11, color: C.warning }}>Pense à saisir aussi ce chargement côté camion (Chargement) — sauf pour un transfert (camion affecté à un autre site), ajouté automatiquement.</p>
                  {chargements.map((c, idx) => (
                    <div key={idx} style={{ display: "flex", gap: 8, marginBottom: 6, alignItems: "flex-end" }}>
                      <div style={{ flex: 1 }}>
                        <Field label="Camion">
                          <select className="somip-select" value={c.camion} onChange={(e) => setChargements((prev) => prev.map((r, i) => (i === idx ? { ...r, camion: e.target.value } : r)))}>
                            <option value="">— choisir —</option>
                            {truckSites.map((t) => <option key={t.id} value={t.id}>{t.name}</option>)}
                          </select>
                        </Field>
                      </div>
                      <div style={{ flex: 1 }}>
                        <Field label="Quantité chargée (L)">
                          <input type="number" className="somip-input" value={c.quantite} onChange={(e) => setChargements((prev) => prev.map((r, i) => (i === idx ? { ...r, quantite: e.target.value } : r)))} placeholder="0" />
                        </Field>
                      </div>
                      {chargements.length > 1 && (
                        <button onClick={() => setChargements((prev) => prev.filter((_, i) => i !== idx))} style={{ border: "none", background: "none", cursor: "pointer", padding: "9px 4px" }}>
                          <X size={16} color={C.danger} />
                        </button>
                      )}
                    </div>
                  ))}
                  {chargements.map((c, idx2) => {
                    const label = c.camion && Number(c.quantite) > 0 ? chargementMirrorComment(sites, truckAssignments || [], c.camion, siteId, date) : "";
                    return label ? (
                      <p key={idx2} style={{ margin: "-4px 0 8px", fontSize: 11, color: C.success, fontWeight: 600 }}>
                        {label} — le chargement sera ajouté automatiquement dans la saisie du camion, ne le saisissez pas une 2e fois côté camion.
                      </p>
                    ) : null;
                  })}
                  <button className="somip-btn somip-btn-secondary" style={{ fontSize: 12, padding: "6px 12px", marginBottom: 10 }} onClick={() => setChargements((prev) => [...prev, { camion: "", quantite: "" }])}>
                    <Plus size={13} /> Ajouter un camion
                  </button>
                  {!chargementsValid && <p style={{ margin: "-4px 0 10px", fontSize: 11.5, color: C.danger }}>Le total chargé ({fmt(totalChargements)} L) dépasse le flux total des compteurs ({fmt(sortieQty)} L).</p>}
                  {sortieQty > 0 && (
                    <div style={{ background: C.bg, borderRadius: 8, padding: "9px 12px", marginBottom: 12, fontSize: 12.5 }}>
                      <div style={{ display: "flex", justifyContent: "space-between", marginBottom: totalChargements > 0 ? 4 : 0 }}>
                        <span style={{ color: C.sub, fontWeight: 600 }}>Vente station (calculée)</span>
                        <span className="somip-mono" style={{ fontWeight: 700 }}>{fmt(venteStation)} L</span>
                      </div>
                      {totalChargements > 0 && (
                        <div style={{ display: "flex", justifyContent: "space-between" }}>
                          <span style={{ color: C.sub, fontWeight: 600 }}>Chargements laitiers (total)</span>
                          <span className="somip-mono" style={{ fontWeight: 700, color: C.orange }}>{fmt(totalChargements)} L</span>
                        </div>
                      )}
                    </div>
                  )}
                </>
              )}
            </>
          ) : (isLub || isMobileSite) ? (
            <>
              <p style={{ margin: "10px 0 6px", fontSize: 12, fontWeight: 700, color: C.ink }}>{isMobileSite ? "Sortie Fiche Terrain (compteur)" : "Sortie (compteur de livraison)"}</p>
              <div style={{ display: "flex", gap: 8 }}>
                <div style={{ flex: 1 }}><Field label="Index avant"><input type="number" className="somip-input" value={indexAvant} onChange={(e) => setIndexAvant(e.target.value)} placeholder="Ex : 120" /></Field></div>
                <div style={{ flex: 1 }}><Field label="Index après"><input type="number" className="somip-input" value={indexApres} onChange={(e) => setIndexApres(e.target.value)} placeholder="Ex : 145" /></Field></div>
              </div>
              {lastIndexForSite !== undefined && (
                <p style={{ margin: "-6px 0 8px", fontSize: 11, color: indexMismatch ? C.warning : C.sub }}>
                  Dernier index enregistré pour {isMobileSite ? "ce camion" : "ce produit"} : {fmt(lastIndexForSite)}{indexMismatch && (isMobileSite ? " — écart avec l'index d'avant (normal après un secours en carrière), pas bloquant." : " — vérifie ton index avant.")}
                </p>
              )}
              {!sortieValid && <p style={{ margin: "-6px 0 10px", fontSize: 11.5, color: C.danger }}>L'index après doit être supérieur à l'index avant.</p>}
              {isLub && sortieQty > 0 && <p style={{ margin: "-6px 0 10px", fontSize: 11, color: C.sub }}>≈ {fmt(sortieQty * lubDensite)} kg</p>}
            </>
          ) : (
            <>
              <p style={{ margin: "10px 0 6px", fontSize: 12, fontWeight: 700, color: C.ink }}>Sortie (compteur)</p>
              {meters.length > 1 && (
                <Field label="Compteur">
                  <select className="somip-select" value={compteur} onChange={(e) => setCompteur(e.target.value)}>
                    {meters.map((m) => <option key={m} value={m}>{m}</option>)}
                  </select>
                </Field>
              )}
              <div style={{ display: "flex", gap: 8 }}>
                <div style={{ flex: 1 }}><Field label="Index avant"><input type="number" className="somip-input" value={indexAvant} onChange={(e) => setIndexAvant(e.target.value)} placeholder="Ex : 45210" /></Field></div>
                <div style={{ flex: 1 }}><Field label="Index après"><input type="number" className="somip-input" value={indexApres} onChange={(e) => setIndexApres(e.target.value)} placeholder="Ex : 47210" /></Field></div>
              </div>
              {lastIndexForSite !== undefined && (
                <p style={{ margin: "-6px 0 8px", fontSize: 11, color: indexMismatch ? C.warning : C.sub }}>
                  Dernier index enregistré sur ce site{meters.length > 1 ? ` (${compteur})` : ""} : {fmt(lastIndexForSite)}{indexMismatch && " — vérifie ton index avant."}
                </p>
              )}
              {!sortieValid && <p style={{ margin: "-6px 0 10px", fontSize: 11.5, color: C.danger }}>L'index après doit être supérieur à l'index avant.</p>}
            </>
          )}

          {isLubSite && !isLub && !isMobileSite && (
            <>
              <p style={{ margin: "10px 0 6px", fontSize: 12, fontWeight: 700, color: C.ink }}>Retour cuve (camion)</p>
              {retoursCuve.map((r, idx) => (
                <div key={idx} style={{ display: "flex", gap: 8, marginBottom: 6, alignItems: "flex-end" }}>
                  <div style={{ flex: 1 }}>
                    <Field label="Camion">
                      <select className="somip-select" value={r.camion} onChange={(e) => setRetoursCuve((prev) => prev.map((row, i) => (i === idx ? { ...row, camion: e.target.value } : row)))}>
                        <option value="">— choisir —</option>
                        {truckSites.map((t) => <option key={t.id} value={t.id}>{t.name}</option>)}
                      </select>
                    </Field>
                  </div>
                  <div style={{ flex: 1 }}>
                    <Field label="Quantité retournée (L)">
                      <input type="number" className="somip-input" value={r.quantite} onChange={(e) => setRetoursCuve((prev) => prev.map((row, i) => (i === idx ? { ...row, quantite: e.target.value } : row)))} placeholder="0" />
                    </Field>
                  </div>
                  {retoursCuve.length > 1 && (
                    <button onClick={() => setRetoursCuve((prev) => prev.filter((_, i) => i !== idx))} style={{ border: "none", background: "none", cursor: "pointer", padding: "9px 4px" }}>
                      <X size={16} color={C.danger} />
                    </button>
                  )}
                </div>
              ))}
              <button className="somip-btn somip-btn-secondary" style={{ fontSize: 12, padding: "6px 12px", marginBottom: 10 }} onClick={() => setRetoursCuve((prev) => [...prev, { camion: "", quantite: "" }])}>
                <Plus size={13} /> Ajouter un camion
              </button>
              {retourN > 0 && (
                <p style={{ margin: "-4px 0 10px", fontSize: 11, color: C.sub }}>
                  Total retourné : {fmt(retourN)} L, sur {retoursCuve.filter((r) => Number(r.quantite) > 0).length} camion(s).
                </p>
              )}
              <p style={{ margin: "-4px 0 12px", fontSize: 11, color: C.warning }}>
                Pense à saisir aussi ce retour côté camion (Retour cuve) — les deux côtés sont indépendants.
              </p>
            </>
          )}

          {isMobileSite && (
            <>
              <p style={{ margin: "10px 0 6px", fontSize: 12, fontWeight: 700, color: C.ink }}>Retour Cuve (vers un site)</p>
              <div style={{ display: "flex", gap: 8 }}>
                <div style={{ flex: 1 }}><Field label="Quantité rendue (L)"><input type="number" className="somip-input" value={retourCuveTruckQty} onChange={(e) => setRetourCuveTruckQty(e.target.value)} placeholder="0" /></Field></div>
                <div style={{ flex: 1 }}>
                  <Field label="Site destinataire">
                    <select className="somip-select" value={retourCuveTruckNote} onChange={(e) => setRetourCuveTruckNote(e.target.value)}>
                      <option value="">— choisir —</option>
                      {stationSites.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
                    </select>
                  </Field>
                </div>
              </div>
              {retourCuveTruckQty && retourCuveTruckNote && (
                <p style={{ margin: "-6px 0 8px", fontSize: 11, color: C.sub }}>
                  Ce retour ({fmt(retourCuveTruckN)} L) concerne {stationSites.find((s) => s.id === retourCuveTruckNote)?.name}.
                </p>
              )}
              {sortieQty > 0 && retourCuveTruckN > 0 && (
                <div style={{ background: C.bg, borderRadius: 8, padding: "9px 12px", marginBottom: 12, fontSize: 12.5 }}>
                  <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 4 }}>
                    <span style={{ color: C.sub, fontWeight: 600 }}>Vente terrain nette (indicatif — rapports)</span>
                    <span className="somip-mono" style={{ fontWeight: 700 }}>{fmt(venteTruck)} L</span>
                  </div>
                  <div style={{ display: "flex", justifyContent: "space-between" }}>
                    <span style={{ color: C.sub, fontWeight: 600 }}>dont retour cuve (inclus dans le compteur)</span>
                    <span className="somip-mono" style={{ fontWeight: 700, color: C.orange }}>{fmt(retourCuveTruckN)} L</span>
                  </div>
                </div>
              )}
            </>
          )}

{isMobileSite && !isLub && (
<>
<p style={{ margin: "10px 0 6px", fontSize: 12, fontWeight: 700, color: C.ink }}>Transfert entre camions laitiers</p>
<div style={{ display: "flex", gap: 8 }}>
<div style={{ flex: 1 }}><Field label="Sens">
<select data-testid="tc-sens" className="somip-select" value={tcSens} onChange={(e) => setTcSens(e.target.value)}>
<option value="envoye">Envoyé à un autre camion</option>
<option value="recu">Reçu d'un autre camion</option>
</select>
</Field></div>
<div style={{ flex: 1 }}><Field label={tcSens === "recu" ? "Camion donneur" : "Camion destinataire"}>
<select data-testid="tc-autre" className="somip-select" value={tcAutre} onChange={(e) => setTcAutre(e.target.value)}>
<option value="">— choisir —</option>
{autresCamions.map((t) => <option key={t.id} value={t.id}>{t.name}</option>)}
</select>
</Field></div>
<div style={{ flex: 1 }}><Field label="Quantité (L)"><input data-testid="tc-qty" type="number" className="somip-input" value={tcQty} onChange={(e) => setTcQty(e.target.value)} placeholder="0" /></Field></div>
</div>
{tcN > 0 && !tcValide && <p data-testid="tc-erreur" style={{ margin: "-4px 0 8px", fontSize: 11.5, color: C.danger, fontWeight: 600 }}>⛔ Choisis le camion {tcSens === "recu" ? "donneur" : "destinataire"} du transfert : enregistrement bloqué tant que ce n'est pas renseigné.</p>}
{tcN > 0 && tcValide && <p data-testid="tc-resume" style={{ margin: "-4px 0 8px", fontSize: 11.5, color: C.sub }}>Transfert {tcSens === "recu" ? "reçu de" : "envoyé à"} {autresCamions.find((t) => t.id === tcAutre)?.name} : {tcSens === "recu" ? "+" : "−"}{fmt(tcN)} L sur ce camion. À saisir aussi sur l'autre camion ({tcSens === "recu" ? "envoyé" : "reçu"}) — pas de miroir automatique ; le rapport « Transferts entre camions » vérifie que les deux côtés concordent.</p>}
</>
)}
          {!isLub && (
            <>
              <p style={{ margin: "10px 0 6px", fontSize: 12, fontWeight: 700, color: C.ink }}>Température &amp; densité (du jour)</p>
              <VcfMiniPanel tempC={tempC} densite={densite} onTempC={setTempC} onDensite={setDensite} result={vcfPreview} compact />
            </>
          )}

          <div style={{ background: C.bg, borderRadius: 8, padding: "9px 12px", margin: "12px 0", display: "flex", justifyContent: "space-between", alignItems: "center" }}>
            <span style={{ fontSize: 12.5, color: C.sub, fontWeight: 600 }}>Stock théorique (calculé)</span>
            <span className="somip-mono" style={{ fontWeight: 700 }}>{fmt(stockTheoriqueAmbiant)} L{isLub && ` (≈ ${fmt(stockTheoriqueAmbiant * lubDensite)} kg)`}</span>
          </div>

          <p style={{ margin: "10px 0 6px", fontSize: 12, fontWeight: 700, color: C.ink }}>Stock fin — jauge mesurée <span style={{ color: C.danger, fontWeight: 700 }}>*</span></p>
          <Field label={`Stock fin mesuré (L, obligatoire)`}><input type="number" className="somip-input" value={stockFinMesure} onChange={(e) => setStockFinMesure(e.target.value)} placeholder="Lecture directe de la jauge" /></Field>
          {isLub && stockFinMesure !== "" && <p style={{ margin: "-6px 0 10px", fontSize: 11, color: C.sub }}>≈ {fmt(stockFinN * lubDensite)} kg</p>}
          <Field label="Commentaire inventaire (optionnel)"><textarea className="somip-textarea" rows={2} value={commentaireInv} onChange={(e) => setCommentaireInv(e.target.value)} /></Field>
          <Field label="Photos justificatives (perte, déversement, éclatement de filtre...)">
            <PhotoPicker files={stockFinPhotos} setFiles={setStockFinPhotos} />
          </Field>
          {stockFinPhotos.length > 0 && stockFinMesure === "" && (
            <p style={{ margin: "-6px 0 10px", fontSize: 11.5, color: C.danger, fontWeight: 600 }}>
              ⚠️ Remplis le Stock fin ci-dessus pour que {stockFinPhotos.length > 1 ? "ces photos soient" : "cette photo soit"} enregistrée(s) — sans Stock fin, {stockFinPhotos.length > 1 ? "elles ne seront pas" : "elle ne sera pas"} sauvegardée(s).
            </p>
          )}

          {preview && (
            <div style={{ background: C.bg, borderRadius: 8, padding: 12, margin: "4px 0 14px", fontSize: 12.5 }}>
              <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 6 }}>
                <span style={{ color: C.sub }}>Base retenue</span>
                <Badge color={C.sub}>Ambiant</Badge>
              </div>
              <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 6 }}>
                <span style={{ color: C.sub }}>Écart (Gain/Perte)</span>
                <span className="somip-mono" style={{ fontWeight: 700, color: NATURE_META[preview.nature].color }}>{ecart >= 0 ? "+" : ""}{fmt(ecart)} L{isLub && ` (${ecart >= 0 ? "+" : ""}${fmt(ecart * lubDensite)} kg)`}</span>
              </div>
              <div style={{ display: "flex", justifyContent: "space-between" }}>
                <span style={{ color: C.sub }}>Nature</span>
                <Badge color={NATURE_META[preview.nature].color}>{NATURE_META[preview.nature].label}</Badge>
              </div>
              {has15 && <p style={{ margin: "8px 0 0", fontSize: 11, color: C.sub }}>Le Gain/Perte officiel reste toujours en base ambiante. La version corrigée à 15°C est disponible séparément dans Rapports → État des stocks — 15°C.</p>}
            </div>
          )}

          <button className="somip-btn somip-btn-primary" style={{ width: "100%", justifyContent: "center" }} onClick={submit} disabled={!canSubmit || submitting}>
            {submitting ? <Loader2 size={15} style={{ animation: "somipSpin .8s linear infinite" }} /> : <Plus size={15} />} {submitting ? "Enregistrement..." : "Enregistrer"}
          </button>
          <p style={{ margin: "8px 0 0", fontSize: 11, color: C.sub }}>
            Tu peux enregistrer un compteur à la fois (reviens plus tard pour les autres) — seul le Stock fin est à saisir une seule fois, en fin de journée.
          </p>
          {!canSubmit && !hasSomethingToSave && <p style={{ margin: "8px 0 0", fontSize: 11.5, color: C.sub }}>Remplis au moins un champ (Réception, Sortie, Retour ou Stock fin) pour enregistrer.</p>}
          {!canSubmit && stockFinConflict && <p style={{ margin: "8px 0 0", fontSize: 11.5, color: C.danger }}>Un Stock fin existe déjà pour ce jour — supprime-le d'abord si tu veux le corriger.</p>}
          {!canSubmit && hasSomethingToSave && !stockFinConflict && isFirstOfMonth && stockDebutConfirm === "" && <p style={{ margin: "8px 0 0", fontSize: 11.5, color: C.sub }}>Le Stock début du mois est obligatoire pour enregistrer.</p>}
        </div>
      )}

      {existingInv && (
        <div className="somip-panel" style={{ flex: "1 1 380px", padding: "14px 18px", borderLeft: `4px solid ${gainPerteJour < 0 ? C.danger : gainPerteJour > 0 ? C.success : C.sub}` }}>
          <div style={{ display: "flex", alignItems: "center", justifyContent: "space-between", flexWrap: "wrap", gap: 8 }}>
            <div>
              <div style={{ fontSize: 12.5, fontWeight: 700, color: C.sub, textTransform: "uppercase", letterSpacing: ".03em" }}>Perte/Gain du jour — {date}</div>
              <div style={{ fontSize: 11.5, color: C.sub, marginTop: 2 }}>Jauge mesurée − stock théorique de la journée</div>
            </div>
            <div className="somip-mono" style={{ fontSize: 24, fontWeight: 800, color: gainPerteJour < 0 ? C.danger : gainPerteJour > 0 ? C.success : C.sub }}>
              {gainPerteJour >= 0 ? "+" : ""}{fmt(gainPerteJour)} L
            </div>
          </div>
        </div>
      )}

      {suiviOrigine && site && <SuiviOriginePanel site={site} movements={movements} inventaires={inventaires} date={date} />}

      <div className="somip-panel" style={{ flex: "1 1 380px", padding: 18 }}>
        <h3 style={{ margin: "0 0 14px", fontSize: 14 }}>Mouvements du {date} — {site?.name}{isLub && ` — ${lubLabel(siteId, product, productStocks)}`}</h3>
        <table className="somip-table">
          <thead><tr><th>Type</th><th>Détail</th><th style={{ textAlign: "right" }}>Quantité</th>{canManage && <th></th>}</tr></thead>
          <tbody>
            {dayMovs.length === 0 && <EmptyRow colSpan={canManage ? 4 : 3} text="Aucune écriture pour ce jour." />}
            {dayMovs.map((m) => {
              const meta = TYPE_META[m.type];
              const label = m.type === "reception" ? (isMobileSite ? "Chargement" : "Réception") : m.type === "sortie" ? (isMobileSite ? "Sortie terrain" : "Vente") : m.type === "sortie_camion" ? "Camion" : m.type === "retour_camion" ? "Retour" : m.type === "retour_cuve_camion" ? "Retour cuve" : m.type === "transfert_camion" ? (m.delta < 0 ? "Transfert envoyé" : "Transfert reçu") : "Ajustement";
              const nameOf = (id) => sites.find((s) => s.id === id)?.name || id;
              const detail = m.type === "reception" ? (m.ref || "—") : m.type === "sortie" ? (m.destinataire || "—") : m.type === "retour_cuve_camion" ? (m.destination ? nameOf(m.destination) : "—") : m.type === "transfert_camion" ? (m.relatedSiteId ? `${m.delta < 0 ? "→" : "←"} ${nameOf(m.relatedSiteId)}` : "—") : m.camion ? `${nameOf(m.camion)} ${m.type === "retour_camion" ? "←" : "→"} ${m.destination || "—"}` : "—";
              const transfer = m.type === "sortie_camion" && m.camion ? transferLabel(sites, truckAssignments || [], m.camion, siteId, m.date) : "";
              return (
                <tr key={m.id}>
                  <td><Badge color={meta.color}>{label}</Badge>{m.origine === "petro" && <span style={{ marginLeft: 4 }}><Badge color={C.orange}>Petro</Badge></span>}</td>
                  <td style={{ color: C.sub }}>
                    {detail}
                    {m.type === "sortie" && canManage && updateSortie && editingSortieId !== m.id && (
                      <button onClick={() => startEditSortie(m)} title="Corriger le destinataire (site) et les index" style={{ border: "none", background: "none", cursor: "pointer", padding: 2, marginLeft: 4, display: "inline-flex", verticalAlign: "middle" }}><Pencil size={11} color={C.blue} /></button>
                    )}
                    {editingSortieId === m.id && (
                      <div style={{ marginTop: 4, display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap" }} onClick={(e) => e.stopPropagation()}>
                        <input className="somip-input" style={{ width: 150, padding: "4px 6px", fontSize: 11.5 }} placeholder="Destinataire (ex : OKOUMA)" value={sortieEditForm.destinataire} onChange={(e) => setSortieEditForm({ ...sortieEditForm, destinataire: e.target.value })} />
                        {m.indexAvant !== undefined && <input type="number" className="somip-input" style={{ width: 105, padding: "4px 6px", fontSize: 11.5 }} placeholder="Index avant" value={sortieEditForm.indexAvant} onChange={(e) => setSortieEditForm({ ...sortieEditForm, indexAvant: e.target.value })} />}
                        {m.indexApres !== undefined && <input type="number" className="somip-input" style={{ width: 105, padding: "4px 6px", fontSize: 11.5 }} placeholder="Index après" value={sortieEditForm.indexApres} onChange={(e) => setSortieEditForm({ ...sortieEditForm, indexApres: e.target.value })} />}
                        {suiviOrigine && <select className="somip-select" style={{ width: 90, padding: "4px 6px", fontSize: 11.5 }} value={sortieEditForm.origine} onChange={(e) => setSortieEditForm({ ...sortieEditForm, origine: e.target.value })}><option value="total">Total</option><option value="petro">Petro</option></select>}
                        <button onClick={saveEditSortie} style={{ border: "none", background: C.blue, color: "#fff", borderRadius: 5, padding: "4px 8px", fontSize: 11, cursor: "pointer" }}>OK</button>
                        <button onClick={() => setEditingSortieId(null)} style={{ border: "none", background: "none", color: C.sub, cursor: "pointer", fontSize: 11 }}>Annuler</button>
                      </div>
                    )}
                    {transfer && <div style={{ marginTop: 2, fontSize: 11, color: C.orange, fontWeight: 600 }}>{transfer}</div>}
                    {m.indexAvant !== undefined && m.indexApres !== undefined && (
                      <div className="somip-mono" style={{ marginTop: 2, fontSize: 11, color: C.sub }}>Index : {fmt(m.indexAvant)} → {fmt(m.indexApres)}</div>
                    )}
{m.type === "reception" && editingTempId !== m.id && (
<div style={{ marginTop: 2, fontSize: 11, color: C.sub, display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap" }}>
<span data-testid={`recep-mesure-${m.id}`}>
{aMesureSite(m)
? `Mesure site : ${m.temperatureSite}°C · densité ${m.densiteSite}`
: (m.temperatureC !== undefined || m.densiteObservee !== undefined)
? `Ancienne saisie : ${m.temperatureC !== undefined ? `${m.temperatureC}°C` : ""}${m.temperatureC !== undefined && m.densiteObservee !== undefined ? " · " : ""}${m.densiteObservee !== undefined ? `densité ${m.densiteObservee}` : ""}`
: "Température/densité non saisies"}
</span>
{receptionSansMesureSite(m) && <span data-testid={`recep-pastille-${m.id}`}><PastilleMesureManquante /></span>}
{canManage && (
<button onClick={() => startEditTemp(m)} title="Ajouter ou corriger la température et la densité prélevées sur site" style={{ border: "none", background: "none", cursor: "pointer", padding: 2, display: "inline-flex" }}>
<Pencil size={11} color={C.blue} />
</button>
)}
</div>
)}
                    {m.type !== "reception" && (m.temperatureC !== undefined || m.densiteObservee !== undefined) && (
                      <div style={{ marginTop: 2, fontSize: 11, color: C.sub }}>
                        {m.temperatureC !== undefined ? `${m.temperatureC}°C` : ""}{m.temperatureC !== undefined && m.densiteObservee !== undefined ? " · " : ""}{m.densiteObservee !== undefined ? `densité ${m.densiteObservee}` : ""}
                      </div>
                    )}
                    {editingTempId === m.id && (
                      <div style={{ marginTop: 4, display: "flex", alignItems: "center", gap: 6, flexWrap: "wrap" }} onClick={(e) => e.stopPropagation()}>
                        <input type="number" className="somip-input" style={{ width: 70, padding: "4px 6px", fontSize: 11.5 }} placeholder="°C site" value={tempEditForm.temperatureC} onChange={(e) => setTempEditForm({ ...tempEditForm, temperatureC: e.target.value })} />
                        <input type="number" step="0.1" className="somip-input" style={{ width: 95, padding: "4px 6px", fontSize: 11.5 }} placeholder="Densité site (kg/m³)" value={tempEditForm.densiteObservee} onChange={(e) => setTempEditForm({ ...tempEditForm, densiteObservee: e.target.value })} />
                        <button onClick={saveEditTemp} style={{ border: "none", background: C.blue, color: "#fff", borderRadius: 5, padding: "4px 8px", fontSize: 11, cursor: "pointer" }}>OK</button>
                        <button onClick={() => setEditingTempId(null)} style={{ border: "none", background: "none", color: C.sub, cursor: "pointer", fontSize: 11 }}>Annuler</button>
                      </div>
                    )}
                  </td>
                  <td className="somip-mono" style={{ textAlign: "right", color: meta.color, fontWeight: 600 }}>{meta.sign} {fmt(m.quantity)} L</td>
                  {canManage && <td style={{ textAlign: "right" }}><ConfirmIconButton onConfirm={() => deleteMovement(m.id)} /></td>}
                </tr>
              );
            })}
            {sortieTerrainNette !== null && (
              <tr style={{ background: C.bg }}>
                <td><Badge color={C.orange}>Sortie terrain nette</Badge></td>
                <td style={{ color: C.sub, fontSize: 11.5 }}>
                  Sortie globale {fmt(sortieGlobaleJour)} L − retour cuve {fmt(retourCuveJour)} L = réellement distribué sur le terrain
                </td>
                <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700, color: C.orange }}>{fmt(sortieTerrainNette)} L</td>
                {canManage && <td></td>}
              </tr>
            )}
            {existingInv && (
              <tr>
                <td><Badge color={C.blue}>Stock fin</Badge></td>
                <td style={{ color: C.sub }}>
                  Jauge mesurée{existingInv.commentaire ? ` — ${existingInv.commentaire}` : ""}
                  {existingInv.photoUrls?.length > 0 && (
                    <div style={{ display: "flex", gap: 4, marginTop: 4 }}>
                      {existingInv.photoUrls.map((url, i) => (
                        <a key={i} href={url} target="_blank" rel="noopener noreferrer"><img src={url} alt="" style={{ width: 32, height: 32, objectFit: "cover", borderRadius: 4, border: `1px solid ${C.border}` }} /></a>
                      ))}
                    </div>
                  )}
                </td>
                <td className="somip-mono" style={{ textAlign: "right", fontWeight: 600 }}>{fmt(existingInv.stockPhysique)} L</td>
                {canManage && <td style={{ textAlign: "right" }}><ConfirmIconButton onConfirm={() => deleteInventaire(existingInv)} /></td>}
              </tr>
            )}
          </tbody>
        </table>
      </div>

      </div>
    </div>
  );
}


/* ---- Saisie par engins (page dédiée, indépendante du compteur et de la Saisie journalière) ---- */
function EnginEntryView({ sites, siteEngins, enginEntries, addEnginEntry, deleteEnginEntry, canWrite, assignedSiteIds }) {
  const availableSites = sites.filter((s) => s.enginsEnabled && s.active !== false && (!assignedSiteIds?.length || assignedSiteIds.includes(s.id)));
  const [siteId, setSiteId] = useState(availableSites[0]?.id || "");
  const [date, setDate] = useState(todayStr());
  const [enginPickId, setEnginPickId] = useState("");
  const [enginQty, setEnginQty] = useState("");
  const [search, setSearch] = useState("");
  const [dayFilter, setDayFilter] = useState("");
  const searchRef = useRef(null);

  useEffect(() => { if (!availableSites.some((s) => s.id === siteId)) setSiteId(availableSites[0]?.id || ""); }, [availableSites.map((s) => s.id).join(",")]); // eslint-disable-line react-hooks/exhaustive-deps

  const site = sites.find((s) => s.id === siteId);
  // Liste utilisée par ce site : la sienne, ou celle d'un autre site si elle est partagée.
  const engins = siteEngins.filter((e) => e.siteId === (site?.enginsSourceId || siteId));
  const q = search.trim().toLowerCase();
  const filtered = q ? engins.filter((e) => e.name.toLowerCase().includes(q) || (e.code || "").toLowerCase().includes(q)) : engins;
  const dayEntries = enginEntries.filter((en) => en.siteId === siteId && en.date === date);
  const dayFilterQ = dayFilter.trim().toLowerCase();
  const shownEntries = dayEntries
    .map((en) => ({ en, engin: siteEngins.find((e) => e.id === en.enginId) }))
    .filter(({ engin }) => !dayFilterQ || (engin?.name || "").toLowerCase().includes(dayFilterQ) || (engin?.code || "").toLowerCase().includes(dayFilterQ))
    .sort((a, b) => (a.en.createdAt || "") < (b.en.createdAt || "") ? 1 : -1);
  const total = dayEntries.reduce((a, en) => a + en.quantity, 0);

  const submit = () => {
    if (!enginPickId || !enginQty || Number(enginQty) <= 0) return;
    addEnginEntry({ siteId, enginId: enginPickId, date, quantity: enginQty, commentaire: "" });
    setEnginPickId(""); setEnginQty(""); setSearch("");
    setTimeout(() => searchRef.current?.focus(), 0);
  };
  // Sélection automatique quand la recherche ne laisse qu'un seul engin : gagne un clic sur 50.
  useEffect(() => { if (q && filtered.length === 1) setEnginPickId(filtered[0].id); }, [q, filtered.length]); // eslint-disable-line react-hooks/exhaustive-deps

  if (availableSites.length === 0) {
    return (
      <div className="somip-fade somip-panel" style={{ padding: 22 }}>
        <h3 style={{ margin: "0 0 6px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><Truck size={15} color={C.blue} />Saisie par engins</h3>
        <p style={{ margin: 0, fontSize: 13, color: C.sub }}>Aucun site n'a la saisie par engins activée pour l'instant. Un Superviseur peut l'activer depuis Sites → Engins.</p>
      </div>
    );
  }

  return (
    <div className="somip-fade" style={{ display: "flex", gap: 18, alignItems: "flex-start", flexWrap: "wrap" }}>
      <div className="somip-panel" style={{ flex: "1 1 340px", padding: 18 }}>
        <h3 style={{ margin: "0 0 4px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><Truck size={15} color={C.blue} />Saisie par engins</h3>
        <p style={{ margin: "0 0 14px", fontSize: 12.5, color: C.sub }}>Registre de traçabilité, indépendant du compteur et de la Saisie journalière : il n'affecte aucun calcul de stock.</p>
        <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
          <div style={{ flex: "1 1 160px" }}>
            <Field label="Site">
              <select className="somip-select" value={siteId} onChange={(e) => setSiteId(e.target.value)}>
                {availableSites.map((s) => <option key={s.id} value={s.id}>{s.name}{s.isMobile ? " (camion)" : ""}</option>)}
              </select>
            </Field>
          </div>
          <div style={{ flex: "1 1 150px" }}>
            <Field label="Date"><input type="date" className="somip-input" value={date} onChange={(e) => setDate(e.target.value)} /></Field>
          </div>
        </div>

        {canWrite ? (
          engins.length === 0 ? (
            <p style={{ fontSize: 12.5, color: C.warning, margin: "6px 0 0" }}>Aucun engin dans la liste utilisée par ce site — un Superviseur peut l'alimenter depuis Sites → Engins (ajout manuel ou import Excel).</p>
          ) : (
            <>
              <Field label={`Rechercher un engin (${engins.length} dans la liste)`}>
                <input ref={searchRef} className="somip-input" value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Nom ou code..." autoFocus />
              </Field>
              <Field label={`Engin${q ? ` — ${filtered.length} résultat(s)` : ""}`}>
                <select className="somip-select" value={enginPickId} onChange={(e) => setEnginPickId(e.target.value)}>
                  <option value="">— Choisir un engin —</option>
                  {filtered.slice(0, 300).map((e) => <option key={e.id} value={e.id}>{e.name}{e.code ? ` (${e.code})` : ""}{e.type ? ` — ${e.type}` : ""}</option>)}
                </select>
              </Field>
              <Field label="Quantité (L)">
                <input type="number" className="somip-input" value={enginQty} onChange={(e) => setEnginQty(e.target.value)} onKeyDown={(e) => { if (e.key === "Enter") submit(); }} placeholder="0" />
              </Field>
              <button className="somip-btn somip-btn-primary" style={{ width: "100%", justifyContent: "center" }} onClick={submit} disabled={!enginPickId || !enginQty || Number(enginQty) <= 0}>
                <Plus size={15} /> Ajouter cette saisie
              </button>
              <p style={{ margin: "8px 0 0", fontSize: 11.5, color: C.sub }}>Astuce : tape le nom, saisis la quantité, puis Entrée — le curseur revient à la recherche pour l'engin suivant.</p>
            </>
          )
        ) : (
          <p style={{ fontSize: 12.5, color: C.sub, margin: "6px 0 0" }}>Ton compte est en consultation : tu peux voir les saisies mais pas en ajouter.</p>
        )}
      </div>

      <div className="somip-panel" style={{ flex: "2 1 460px", padding: 18 }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", flexWrap: "wrap", gap: 8, marginBottom: 12 }}>
          <h3 style={{ margin: 0, fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><ClipboardList size={15} color={C.blue} />Saisies du {date} — {site?.name}</h3>
          <div style={{ display: "flex", gap: 14, fontSize: 13 }}>
            <span style={{ color: C.sub }}>{dayEntries.length} saisie(s)</span>
            <span className="somip-mono" style={{ fontWeight: 700, color: C.blue }}>Total {fmt(total)} L</span>
          </div>
        </div>
        {dayEntries.length > 8 && (
          <div style={{ marginBottom: 10, maxWidth: 260 }}>
            <input className="somip-input" value={dayFilter} onChange={(e) => setDayFilter(e.target.value)} placeholder="Filtrer les saisies du jour..." />
          </div>
        )}
        <div style={{ overflowX: "auto" }}>
          <table className="somip-table">
            <thead><tr><th>Heure</th><th>Engin</th><th>Code</th><th>Type</th><th style={{ textAlign: "right" }}>Quantité</th>{canWrite && <th></th>}</tr></thead>
            <tbody>
              {shownEntries.length === 0 && <EmptyRow colSpan={canWrite ? 6 : 5} text="Aucune saisie par engin pour cette date." />}
              {shownEntries.map(({ en, engin }) => (
                <tr key={en.id}>
                  <td className="somip-mono" style={{ color: C.sub }}>{en.createdAt ? new Date(en.createdAt).toLocaleTimeString("fr-FR", { hour: "2-digit", minute: "2-digit" }) : "—"}</td>
                  <td style={{ fontWeight: 600 }}>{engin?.name || "Engin supprimé"}</td>
                  <td style={{ color: C.sub }}>{engin?.code || "—"}</td>
                  <td style={{ color: C.sub }}>{engin?.type || "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(en.quantity)} L</td>
                  {canWrite && <td style={{ textAlign: "right" }}><ConfirmIconButton onConfirm={() => deleteEnginEntry(en)} /></td>}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

function ReceptionsView({ sites, movements, addMovement, deleteMovement, canWrite, canManage }) {
  const [form, setForm] = useState({ siteId: sites[0]?.id || "", date: todayStr(), quantity: "", ref: "", commentaire: "" });
  const [filterSite, setFilterSite] = useState("all");
  const [tempC, setTempC] = useState("");
  const [densite, setDensite] = useState("");

  const vcfResult = correctVolumeTo15({
    volumeAmbiant: Number(form.quantity) || 0,
    tempC: tempC === "" ? NaN : Number(tempC),
    densiteObservee: Number(densite) || 0,
  });

  const submit = () => {
    if (!form.siteId || !form.date || !form.quantity || Number(form.quantity) <= 0) return;
    const extra = vcfResult
      ? { temperatureC: Number(tempC), densiteObservee: Number(densite), densite15: vcfResult.densite15, vcf: vcfResult.vcf, volumeCorrige15: vcfResult.volume15 }
      : {};
    addMovement({ siteId: form.siteId, type: "reception", date: form.date, quantity: Number(form.quantity), delta: Number(form.quantity), ref: form.ref, commentaire: form.commentaire, ...extra });
    setForm({ ...form, quantity: "", ref: "", commentaire: "" });
    setTempC(""); setDensite("");
  };

  const list = movements.filter((m) => m.type === "reception").filter((m) => filterSite === "all" || m.siteId === filterSite).sort((a, b) => (a.date < b.date ? 1 : -1));

  return (
    <div className="somip-fade" style={{ display: "flex", gap: 18, alignItems: "flex-start", flexWrap: "wrap" }}>
      {canWrite && (
        <div className="somip-panel" style={{ flex: "1 1 280px", padding: 18 }}>
          <h3 style={{ margin: "0 0 14px", fontSize: 14 }}>Nouvelle réception</h3>
          <Field label="Site">
            <select className="somip-select" value={form.siteId} onChange={(e) => setForm({ ...form, siteId: e.target.value })}>
              {sites.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
            </select>
          </Field>
          <Field label="Date"><input type="date" className="somip-input" value={form.date} onChange={(e) => setForm({ ...form, date: e.target.value })} /></Field>
          <Field label="Quantité reçue (L, ambiant)"><input type="number" className="somip-input" value={form.quantity} onChange={(e) => setForm({ ...form, quantity: e.target.value })} placeholder="10000" /></Field>
          <Field label="Référence bon de livraison"><input className="somip-input" value={form.ref} onChange={(e) => setForm({ ...form, ref: e.target.value })} placeholder="BL-XXXX" /></Field>
          <VcfMiniPanel tempC={tempC} densite={densite} onTempC={setTempC} onDensite={setDensite} result={vcfResult} compact />
          <Field label="Commentaire (optionnel)"><textarea className="somip-textarea" rows={2} value={form.commentaire} onChange={(e) => setForm({ ...form, commentaire: e.target.value })} /></Field>
          <button className="somip-btn somip-btn-primary" style={{ width: "100%", justifyContent: "center" }} onClick={submit} disabled={!form.quantity || Number(form.quantity) <= 0}>
            <Plus size={15} /> Enregistrer la réception
          </button>
        </div>
      )}

      <div className="somip-panel" style={{ flex: "2 1 480px", padding: 18 }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 14 }}>
          <h3 style={{ margin: 0, fontSize: 14 }}>Historique des réceptions</h3>
          <select className="somip-select" style={{ width: 200 }} value={filterSite} onChange={(e) => setFilterSite(e.target.value)}>
            <option value="all">Tous les sites</option>
            {sites.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
          </select>
        </div>
        <table className="somip-table">
          <thead><tr><th>Date</th><th>Site</th><th>Référence</th><th style={{ textAlign: "right" }}>Quantité (ambiant)</th><th style={{ textAlign: "right" }}>Volume 15°C</th>{canManage && <th></th>}</tr></thead>
          <tbody>
            {list.length === 0 && <EmptyRow colSpan={canManage ? 6 : 5} text="Aucune réception enregistrée." />}
            {list.map((m) => {
              const site = sites.find((s) => s.id === m.siteId);
              return (
                <tr key={m.id}>
                  <td className="somip-mono">{m.date}</td>
                  <td>{site?.name}{m.isDemo && <DemoBadge />}</td>
                  <td style={{ color: C.sub }}>{m.ref || "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: C.success, fontWeight: 600 }}>+ {fmt(m.quantity)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: C.sub }}>{m.volumeCorrige15 ? `${fmt(m.volumeCorrige15)} L` : "—"}</td>
                  {canManage && <td style={{ textAlign: "right" }}><ConfirmIconButton onConfirm={() => deleteMovement(m.id)} /></td>}
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Sorties                                                               */
/* ------------------------------------------------------------------ */
function SortiesView({ sites, movements, addMovement, deleteMovement, canWrite, canManage }) {
  const [tab, setTab] = useState("sortie");
  const [filterSite, setFilterSite] = useState("all");
  const [form, setForm] = useState({ siteId: sites[0]?.id || "", date: todayStr(), destinataire: "", camion: TRUCKS[0], destination: "", indexAvant: "", indexApres: "", commentaire: "" });
  const [tempC, setTempC] = useState("");
  const [densite, setDensite] = useState("");
  const isReturn = tab === "retour_camion";

  // La quantité n'est pas saisie : elle est calculée depuis le compteur (Index après − Index avant).
  const quantity = form.indexAvant !== "" && form.indexApres !== "" ? Number(form.indexApres) - Number(form.indexAvant) : 0;
  const indexValid = form.indexAvant !== "" && form.indexApres !== "" && quantity > 0;

  // Ventes, chargements et retours camions partagent le même compteur sur certains sites (Prehomo, Okouma...) :
  // on retrouve le dernier index enregistré (tous types confondus) pour repérer une rupture de séquence.
  const lastIndexForSite = movements
    .filter((m) => m.siteId === form.siteId && (m.type === "sortie" || m.type === "sortie_camion" || m.type === "retour_camion") && m.indexApres !== undefined)
    .sort((a, b) => (a.date + (a.createdAt || "")).localeCompare(b.date + (b.createdAt || "")))
    .slice(-1)[0]?.indexApres;
  const indexMismatch = lastIndexForSite !== undefined && form.indexAvant !== "" && Number(form.indexAvant) !== lastIndexForSite;

  const vcfResult = correctVolumeTo15({
    volumeAmbiant: quantity,
    tempC: tempC === "" ? NaN : Number(tempC),
    densiteObservee: Number(densite) || 0,
  });

  const submit = () => {
    if (!form.siteId || !form.date || !indexValid) return;
    const extra = vcfResult
      ? { temperatureC: Number(tempC), densiteObservee: Number(densite), densite15: vcfResult.densite15, vcf: vcfResult.vcf, volumeCorrige15: vcfResult.volume15 }
      : {};
    const base = {
      siteId: form.siteId, type: tab, date: form.date, quantity, delta: isReturn ? quantity : -quantity, commentaire: form.commentaire,
      indexAvant: Number(form.indexAvant), indexApres: Number(form.indexApres), ...extra,
    };
    const payload = tab === "sortie" ? { ...base, destinataire: form.destinataire } : { ...base, camion: form.camion, destination: form.destination };
    addMovement(payload);
    setForm({ ...form, destinataire: "", destination: "", indexAvant: "", indexApres: "", commentaire: "" });
    setTempC(""); setDensite("");
  };

  const list = movements.filter((m) => m.type === "sortie" || m.type === "sortie_camion" || m.type === "retour_camion").filter((m) => filterSite === "all" || m.siteId === filterSite).sort((a, b) => (a.date < b.date ? 1 : -1));

  return (
    <div className="somip-fade" style={{ display: "flex", gap: 18, alignItems: "flex-start", flexWrap: "wrap" }}>
      {canWrite && (
        <div className="somip-panel" style={{ flex: "1 1 300px", padding: 18 }}>
          <div style={{ display: "flex", gap: 8, marginBottom: 16, flexWrap: "wrap" }}>
            <button className={`somip-tab ${tab === "sortie" ? "active" : ""}`} onClick={() => setTab("sortie")}>Sortie standard</button>
            <button className={`somip-tab ${tab === "sortie_camion" ? "active" : ""}`} onClick={() => setTab("sortie_camion")}>Vers camion laitier</button>
            <button className={`somip-tab ${tab === "retour_camion" ? "active" : ""}`} onClick={() => setTab("retour_camion")}>Retour camion (cuve)</button>
          </div>
          <Field label="Site">
            <select className="somip-select" value={form.siteId} onChange={(e) => setForm({ ...form, siteId: e.target.value })}>
              {sites.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
            </select>
          </Field>
          <Field label="Date"><input type="date" className="somip-input" value={form.date} onChange={(e) => setForm({ ...form, date: e.target.value })} /></Field>
          <div style={{ display: "flex", gap: 8 }}>
            <div style={{ flex: 1 }}><Field label="Index avant (compteur)"><input type="number" className="somip-input" value={form.indexAvant} onChange={(e) => setForm({ ...form, indexAvant: e.target.value })} placeholder="Ex : 45210" /></Field></div>
            <div style={{ flex: 1 }}><Field label="Index après (compteur)"><input type="number" className="somip-input" value={form.indexApres} onChange={(e) => setForm({ ...form, indexApres: e.target.value })} placeholder="Ex : 47210" /></Field></div>
          </div>
          {lastIndexForSite !== undefined && (
            <p style={{ margin: "-8px 0 8px", fontSize: 11, color: indexMismatch ? C.warning : C.sub }}>
              Dernier index enregistré sur ce site (ventes + camions) : {fmt(lastIndexForSite)}
              {indexMismatch && " — vérifie ton index avant, il ne correspond pas."}
            </p>
          )}
          <div style={{ background: C.bg, borderRadius: 8, padding: "9px 12px", marginBottom: 12, display: "flex", justifyContent: "space-between", alignItems: "center" }}>
            <span style={{ fontSize: 12.5, color: C.sub, fontWeight: 600 }}>{isReturn ? "Quantité retournée (calculée)" : "Quantité sortie (calculée)"}</span>
            <span className="somip-mono" style={{ fontWeight: 700, color: form.indexAvant !== "" && form.indexApres !== "" && quantity <= 0 ? C.danger : (isReturn ? C.success : C.orange) }}>{fmt(quantity)} L</span>
          </div>
          {form.indexAvant !== "" && form.indexApres !== "" && quantity <= 0 && (
            <p style={{ margin: "-8px 0 12px", fontSize: 11.5, color: C.danger }}>L'index après doit être supérieur à l'index avant.</p>
          )}
          {tab === "sortie" ? (
            <Field label="Destinataire / motif"><input className="somip-input" value={form.destinataire} onChange={(e) => setForm({ ...form, destinataire: e.target.value })} placeholder="Ex : Atelier, Engin X..." /></Field>
          ) : (
            <>
              <Field label="Camion laitier">
                <select className="somip-select" value={form.camion} onChange={(e) => setForm({ ...form, camion: e.target.value })}>
                  {TRUCKS.map((t) => <option key={t} value={t}>{t}</option>)}
                </select>
              </Field>
              <Field label={isReturn ? "Provenance / motif du retour" : "Destination (carrière / engin)"}>
                <input className="somip-input" value={form.destination} onChange={(e) => setForm({ ...form, destination: e.target.value })} placeholder={isReturn ? "Ex : Reliquat Carrière Nord" : "Ex : Carrière Nord"} />
              </Field>
            </>
          )}
          <Field label="Commentaire (optionnel)"><textarea className="somip-textarea" rows={2} value={form.commentaire} onChange={(e) => setForm({ ...form, commentaire: e.target.value })} /></Field>
          <VcfMiniPanel tempC={tempC} densite={densite} onTempC={setTempC} onDensite={setDensite} result={vcfResult} compact />
          <button className={`somip-btn ${isReturn ? "somip-btn-primary" : "somip-btn-secondary"}`} style={{ width: "100%", justifyContent: "center" }} onClick={submit} disabled={!indexValid}>
            <Plus size={15} /> {isReturn ? "Enregistrer le retour" : "Enregistrer la sortie"}
          </button>
        </div>
      )}

      <div className="somip-panel" style={{ flex: "2 1 480px", padding: 18 }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 14 }}>
          <h3 style={{ margin: 0, fontSize: 14 }}>Historique des sorties &amp; retours</h3>
          <select className="somip-select" style={{ width: 200 }} value={filterSite} onChange={(e) => setFilterSite(e.target.value)}>
            <option value="all">Tous les sites</option>
            {sites.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
          </select>
        </div>
        <div style={{ overflowX: "auto" }}>
          <table className="somip-table">
            <thead><tr><th>Date</th><th>Site</th><th>Type</th><th>Détail</th><th style={{ textAlign: "right" }}>Index avant→après</th><th style={{ textAlign: "right" }}>Quantité (ambiant)</th><th style={{ textAlign: "right" }}>Volume 15°C</th>{canManage && <th></th>}</tr></thead>
            <tbody>
              {list.length === 0 && <EmptyRow colSpan={canManage ? 8 : 7} text="Aucune sortie enregistrée." />}
              {list.map((m) => {
                const site = sites.find((s) => s.id === m.siteId);
                const meta = TYPE_META[m.type];
                const typeLabel = m.type === "sortie" ? "Standard" : m.type === "sortie_camion" ? "Camion" : "Retour";
                const detail = m.type === "sortie" ? (m.destinataire || "—") : `${m.camion} ${m.type === "retour_camion" ? "←" : "→"} ${m.destination || "—"}`;
                return (
                  <tr key={m.id}>
                    <td className="somip-mono">{m.date}</td>
                    <td>{site?.name}{m.isDemo && <DemoBadge />}</td>
                    <td><Badge color={meta.color}>{typeLabel}</Badge></td>
                    <td style={{ color: C.sub }}>{detail}</td>
                    <td className="somip-mono" style={{ textAlign: "right", color: C.sub }}>{m.indexAvant !== undefined && m.indexApres !== undefined ? `${fmt(m.indexAvant)} → ${fmt(m.indexApres)}` : "—"}</td>
                    <td className="somip-mono" style={{ textAlign: "right", color: meta.color, fontWeight: 600 }}>{meta.sign} {fmt(m.quantity)} L</td>
                    <td className="somip-mono" style={{ textAlign: "right", color: C.sub }}>{m.volumeCorrige15 ? `${fmt(m.volumeCorrige15)} L` : "—"}</td>
                    {canManage && <td style={{ textAlign: "right" }}><ConfirmIconButton onConfirm={() => deleteMovement(m.id)} /></td>}
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Inventaires                                                           */
/* ------------------------------------------------------------------ */
function InventairesView({ initialTab, finMois, sites, inventaires, movements, truckAssignments, stockOf, stockOf15, addInventaire, addMovement, deleteInventaire, settings, updateSettings, canWrite, canManage, canInventaireOfficiel, inventairesOfficiels, addInventaireOfficiel, editInventaireOfficiel, deleteInventaireOfficiel, siteTanks, siteDepotageMeters, siteMeters, signInventaireOfficiel, canSignSomip, canSignOperateur, canSignTotal, isTotalEnergiesOnly, productStocks, assignedSiteIds }) {
  // Un compte rattaché à des sites (ex. un opérateur) ne voit et ne manipule que les inventaires
  // de SES sites — rapides comme officiels (inopiné / mensuel), donc aussi leurs signatures.
  const isScoped = !!(assignedSiteIds && assignedSiteIds.length > 0);
  const scopedSites = scopeSitesByAssignment(sites, assignedSiteIds);
  const scopedIds = new Set(scopedSites.map((s) => s.id));
  const scopedInventaires = isScoped ? inventaires.filter((i) => scopedIds.has(i.siteId)) : inventaires;
  const scopedInventairesOfficiels = isScoped ? inventairesOfficiels.filter((i) => scopedIds.has(i.siteId)) : inventairesOfficiels;
  const [mainTab, setMainTab] = useState(isTotalEnergiesOnly || initialTab === "officiel" ? "officiel" : "rapide");
  const [siteId, setSiteId] = useState(scopedSites[0]?.id || "");
  const [date, setDate] = useState(todayStr());
  const [productId, setProductId] = useState("gasoil");
  const [stockPhysique, setStockPhysique] = useState("");
  const [commentaire, setCommentaire] = useState("");
  const [filterSite, setFilterSite] = useState("all");
  const [objectifDraft, setObjectifDraft] = useState(settings.objectifFreinte);
  const [tempC, setTempC] = useState("");
  const [densite, setDensite] = useState("");

  useEffect(() => { setObjectifDraft(settings.objectifFreinte); }, [settings.objectifFreinte]);
  // Un site à lubrifiants (Prehomo, Okouma) distribue aussi du gasoil : le produit se choisit
  // donc parmi Gasoil + les 4 lubrifiants. Les autres sites restent en gasoil uniquement, comme
  // avant — rien ne change pour eux.
  const isLubSite = LUBRICANT_SITE_IDS.includes(siteId);
  useEffect(() => { if (!isLubSite) setProductId("gasoil"); }, [siteId]); // eslint-disable-line react-hooks/exhaustive-deps

  // ---- Équation de stock à date (Stock début + Réceptions − Ventes ± Transferts − Chargements),
  // ancrée sur la dernière jauge connue plutôt que sur le cumul en direct depuis le début. Pour
  // Prehomo/Okouma, les camions rattachés ce jour-là sont inclus dans le total combiné. ----
  const site = sites.find((s) => s.id === siteId);
  const equationSite = (() => {
    if (!site) return null;
    const stockDebut = anchoredStock(siteId, site.stockInitial, movements, inventaires, productId, date, false);
    const dateMovs = movements.filter((m) => m.siteId === siteId && (m.product || "gasoil") === productId && m.date === date);
    const reception = sumQty(dateMovs, ["reception"]);
    const vente = sumQty(dateMovs, ["sortie"]);
    const transfert = dateMovs.filter((m) => m.type === "transfert").reduce((a, m) => a + m.delta, 0);
    const chargement = sumQty(dateMovs, ["sortie_camion"]);
    const theorique = stockDebut + reception - vente + transfert - chargement;
    const jauge = pickLatestInv(inventaires.filter((i) => i.siteId === siteId && (i.product || "gasoil") === productId && i.date === date));
    return { stockDebut, reception, vente, transfert, chargement, theorique, jauge: jauge ? jauge.stockPhysique : null };
  })();
  const trucksForEquation = (isLubSite && productId === "gasoil" && site) ? trucksAssignedAt(truckAssignments, siteId, date) : [];
  const equationTrucks = trucksForEquation.map((truckId) => {
    const truck = sites.find((s) => s.id === truckId);
    if (!truck) return null;
    const stockDebut = anchoredStock(truckId, truck.stockInitial, movements, inventaires, "gasoil", date, false);
    const dateMovs = movements.filter((m) => m.siteId === truckId && (m.product || "gasoil") === "gasoil" && m.date === date);
    const reception = sumQty(dateMovs, ["reception"]);
    const vente = sumQty(dateMovs, ["sortie"]);
    const theorique = stockDebut + reception - vente + sumDelta(dateMovs, ["transfert_camion"]);
    const jauge = pickLatestInv(inventaires.filter((i) => i.siteId === truckId && (i.product || "gasoil") === "gasoil" && i.date === date));
    return { truck, stockDebut, reception, vente, theorique, jauge: jauge ? jauge.stockPhysique : null };
  }).filter(Boolean);
  const theoriqueCombine = (equationSite?.theorique || 0) + equationTrucks.reduce((a, t) => a + t.theorique, 0);
  const jaugeCombine = equationSite
    ? (equationSite.jauge ?? equationSite.theorique) + equationTrucks.reduce((a, t) => a + (t.jauge ?? t.theorique), 0)
    : null;
  const ecartCombine = equationSite?.jauge !== null && equationSite?.jauge !== undefined ? jaugeCombine - theoriqueCombine : null;

  // ---- Nouveau transfert vers/depuis un autre site, directement depuis cette page ----
  const [transfertForm, setTransfertForm] = useState({ relatedSiteId: "", amount: "", sens: "envoye" });
  const submitTransfert = () => {
    if (!transfertForm.relatedSiteId || !transfertForm.amount) return;
    const qty = Math.abs(Number(transfertForm.amount)) || 0;
    if (!qty) return;
    const delta = transfertForm.sens === "recu" ? qty : -qty;
    addMovement({ siteId, type: "transfert", date, product: productId, quantity: qty, delta, relatedSiteId: transfertForm.relatedSiteId });
    setTransfertForm({ relatedSiteId: "", amount: "", sens: "envoye" });
  };

  const theoriqueAmbiant = stockOf(siteId, productId);
  const theorique15 = stockOf15(siteId, productId);
  const physiqueNum = Number(stockPhysique) || 0;
  const vcfResult = correctVolumeTo15({
    volumeAmbiant: physiqueNum,
    tempC: tempC === "" ? NaN : Number(tempC),
    densiteObservee: Number(densite) || 0,
  });
  const has15 = !!vcfResult;
  const theoriqueUsed = has15 ? theorique15 : theoriqueAmbiant;
  const physiqueUsed = has15 ? vcfResult.volume15 : physiqueNum;
  const ecart = stockPhysique === "" ? null : physiqueUsed - theoriqueUsed;
  const preview = ecart === null ? null : classifyEcart(ecart, theoriqueUsed, settings.objectifFreinte);

  const submit = () => {
    if (!siteId || !date || stockPhysique === "") return;
    const extra = vcfResult
      ? { temperatureC: Number(tempC), densiteObservee: Number(densite), densite15: vcfResult.densite15, vcf: vcfResult.vcf, stockPhysique15: vcfResult.volume15 }
      : {};
    addInventaire({ siteId, product: productId, date, stockPhysique: physiqueNum, commentaire, ...extra });
    setStockPhysique(""); setCommentaire(""); setTempC(""); setDensite("");
  };

  const list = scopedInventaires.filter((i) => filterSite === "all" || i.siteId === filterSite).sort((a, b) => (a.date < b.date ? 1 : -1));

  return (
    <div className="somip-fade">
      {isScoped && (
        <div className="somip-no-print" style={{ marginBottom: 12, fontSize: 12.5, color: C.sub }}>
          Accès limité à : <strong style={{ color: C.ink }}>{scopedSites.map((s) => s.name).join(", ") || "—"}</strong>
        </div>
      )}
      <div className="somip-no-print" style={{ display: "flex", gap: 8, marginBottom: 18 }}>
        {!isTotalEnergiesOnly && <button className={`somip-tab ${mainTab === "rapide" ? "active" : ""}`} style={{ display: "inline-flex", alignItems: "center", gap: 6 }} onClick={() => setMainTab("rapide")}><ClipboardList size={13} />Inventaire rapide</button>}
        <button className={`somip-tab ${mainTab === "officiel" ? "active" : ""}`} style={{ display: "inline-flex", alignItems: "center", gap: 6 }} onClick={() => setMainTab("officiel")}><Pencil size={13} />Inventaire officiel (inopiné / mensuel)</button>
      </div>

      {mainTab === "rapide" && !isTotalEnergiesOnly && (
      <InventaireRapidePrintPanel sites={scopedSites} inventaires={scopedInventaires} />
      )}

      {mainTab === "rapide" && !isTotalEnergiesOnly && (
      <div style={{ display: "flex", gap: 18, alignItems: "flex-start", flexWrap: "wrap" }}>
      <div style={{ display: "flex", flexDirection: "column", gap: 18, flex: "1 1 300px" }}>
        {canWrite && (
        <div className="somip-panel" style={{ padding: 18 }}>
          <h3 style={{ margin: "0 0 14px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><Plus size={15} color={C.blue} />Nouvel inventaire</h3>
          <Field label="Site">
            <select className="somip-select" value={siteId} onChange={(e) => setSiteId(e.target.value)}>
              {scopedSites.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
            </select>
          </Field>
          <Field label="Date"><input type="date" className="somip-input" value={date} onChange={(e) => setDate(e.target.value)} /></Field>
          {isLubSite && (
            <Field label="Produit">
              <select className="somip-select" value={productId} onChange={(e) => setProductId(e.target.value)}>
                <option value="gasoil">Gasoil</option>
                {LUBRICANTS.map((l) => <option key={l.id} value={l.id}>{lubLabel(siteId, l.id, productStocks)}</option>)}
              </select>
            </Field>
          )}
          <Field label="Stock physique mesuré (L, ambiant)"><input type="number" className="somip-input" value={stockPhysique} onChange={(e) => setStockPhysique(e.target.value)} placeholder="Ex : 12450" /></Field>
          <VcfMiniPanel tempC={tempC} densite={densite} onTempC={setTempC} onDensite={setDensite} result={vcfResult} compact />
          <Field label="Commentaire (optionnel)"><textarea className="somip-textarea" rows={2} value={commentaire} onChange={(e) => setCommentaire(e.target.value)} /></Field>

          <div style={{ background: C.bg, borderRadius: 8, padding: 12, marginBottom: 10, fontSize: 12.5 }}>
            <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 8 }}>
              <span style={{ color: C.sub, fontWeight: 600 }}>Base de calcul de l'écart</span>
              <Badge color={has15 ? C.blue : C.sub}>{has15 ? "Volume à 15°C" : "Ambiant (température/densité non fournies)"}</Badge>
            </div>
            <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 4 }}>
              <span style={{ color: C.sub }}>Théorique ambiant</span>
              <span className="somip-mono" style={{ color: C.sub }}>{fmt(theoriqueAmbiant)} L</span>
            </div>
            <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 6 }}>
              <span style={{ color: C.sub }}>Théorique à 15°C</span>
              <span className="somip-mono" style={{ color: C.sub }}>{fmt(theorique15)} L</span>
            </div>
            <div style={{ height: 1, background: C.border, margin: "8px 0" }} />
            <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 6 }}>
              <span style={{ color: C.sub }}>Théorique retenu ({has15 ? "15°C" : "ambiant"})</span>
              <span className="somip-mono" style={{ fontWeight: 600 }}>{fmt(theoriqueUsed)} L</span>
            </div>
            <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 6 }}>
              <span style={{ color: C.sub }}>Physique retenu ({has15 ? "15°C" : "ambiant"})</span>
              <span className="somip-mono" style={{ fontWeight: 600 }}>{stockPhysique === "" ? "—" : `${fmt(physiqueUsed)} L`}</span>
            </div>
            <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 6 }}>
              <span style={{ color: C.sub }}>Nature de l'écart</span>
              {preview ? <Badge color={NATURE_META[preview.nature].color}>{NATURE_META[preview.nature].label}</Badge> : <span style={{ color: C.sub }}>—</span>}
            </div>
            <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 6 }}>
              <span style={{ color: C.sub }}>Écart en litres</span>
              <span className="somip-mono" style={{ fontWeight: 600, color: preview ? NATURE_META[preview.nature].color : C.ink }}>{preview ? `${preview.ecartL >= 0 ? "+" : ""}${fmt(preview.ecartL)} L` : "—"}</span>
            </div>
            <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 6 }}>
              <span style={{ color: C.sub }}>Écart en ‰</span>
              <span className="somip-mono" style={{ fontWeight: 600, color: preview ? NATURE_META[preview.nature].color : C.ink }}>{preview ? `${preview.ecartPermille >= 0 ? "+" : ""}${preview.ecartPermille.toFixed(2)} ‰` : "—"}</span>
            </div>
            <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 6 }}>
              <span style={{ color: C.sub }}>Taux de freinte</span>
              <span className="somip-mono" style={{ fontWeight: 600 }}>{preview && preview.nature === "perte" ? `${preview.tauxFreinte.toFixed(2)} ‰` : "—"}</span>
            </div>
            <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 6 }}>
              <span style={{ color: C.sub }}>Objectif SOMIP</span>
              <span className="somip-mono" style={{ fontWeight: 600 }}>{settings.objectifFreinte.toFixed(1)} ‰</span>
            </div>
            {preview && (
              <div style={{ marginTop: 8 }}>
                <Badge color={CONFORMITE_META[preview.conformite].color}>{CONFORMITE_META[preview.conformite].label}</Badge>
              </div>
            )}
          </div>

          <p style={{ margin: "0 0 12px", fontSize: 11, color: C.sub }}>
            Dès que Température et Densité sont renseignées, la perte/gain, l'écart et le taux de freinte sont calculés sur le volume corrigé à 15°C (théorique 15°C vs physique 15°C). Sans ces mesures, le calcul reste en litres ambiants.
          </p>

          <button className="somip-btn somip-btn-primary" style={{ width: "100%", justifyContent: "center" }} onClick={submit} disabled={stockPhysique === ""}>
            <Plus size={15} /> Valider l'inventaire
          </button>
        </div>
        )}

        <div className="somip-panel" style={{ padding: 18 }}>
          <h3 style={{ margin: "0 0 4px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><Calculator size={15} color={C.blue} />Équation de stock — {date}</h3>
          <p style={{ margin: "0 0 14px", fontSize: 11.5, color: C.sub }}>
            Ancrée sur la dernière jauge connue (pas le cumul en direct). {isLubSite && productId === "gasoil" ? "Camions rattachés ce jour-là inclus dans le total." : ""}
          </p>
          {equationSite && (
            <>
              <div style={{ fontSize: 12.5 }}>
                <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 5 }}><span style={{ color: C.sub }}>Stock début ({site.name})</span><span className="somip-mono">{fmt(equationSite.stockDebut)} L</span></div>
                <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 5 }}><span style={{ color: C.sub }}>+ Réceptions</span><span className="somip-mono" style={{ color: C.success }}>+{fmt(equationSite.reception)} L</span></div>
                <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 5 }}><span style={{ color: C.sub }}>− Ventes</span><span className="somip-mono">−{fmt(equationSite.vente)} L</span></div>
                <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 5 }}><span style={{ color: C.sub }}>± Transferts</span><span className="somip-mono" style={{ color: equationSite.transfert < 0 ? C.danger : equationSite.transfert > 0 ? C.success : C.ink }}>{equationSite.transfert >= 0 ? "+" : ""}{fmt(equationSite.transfert)} L</span></div>
                <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 5 }}><span style={{ color: C.sub }}>− Chargements camions</span><span className="somip-mono">−{fmt(equationSite.chargement)} L</span></div>
                <div style={{ height: 1, background: C.border, margin: "8px 0" }} />
                <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 5 }}><span style={{ fontWeight: 700 }}>= Théorique ({site.name})</span><span className="somip-mono" style={{ fontWeight: 700 }}>{fmt(equationSite.theorique)} L</span></div>
              </div>

              {equationTrucks.length > 0 && (
                <div style={{ marginTop: 10, paddingTop: 10, borderTop: `1px dashed ${C.border}` }}>
                  <p style={{ margin: "0 0 6px", fontSize: 11.5, fontWeight: 700, color: C.sub }}>+ Camions rattachés ce jour-là</p>
                  {equationTrucks.map((t) => (
                    <div key={t.truck.id} style={{ display: "flex", justifyContent: "space-between", fontSize: 12, marginBottom: 3 }}>
                      <span style={{ color: C.sub }}>{t.truck.name} (théorique)</span>
                      <span className="somip-mono">{fmt(t.theorique)} L</span>
                    </div>
                  ))}
                </div>
              )}

              <div style={{ background: C.bg, borderRadius: 8, padding: 12, marginTop: 12 }}>
                <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 6 }}>
                  <span style={{ fontWeight: 700 }}>{equationTrucks.length > 0 ? "Stock théorique combiné" : "Stock théorique"}</span>
                  <span className="somip-mono" style={{ fontWeight: 700 }}>{fmt(theoriqueCombine)} L</span>
                </div>
                <div style={{ display: "flex", justifyContent: "space-between", marginBottom: ecartCombine !== null ? 6 : 0 }}>
                  <span style={{ fontWeight: 700 }}>{equationTrucks.length > 0 ? "Stock fin (jauge combinée)" : "Stock fin (jauge)"}</span>
                  <span className="somip-mono" style={{ fontWeight: 700 }}>{jaugeCombine !== null ? `${fmt(jaugeCombine)} L` : "—"}</span>
                </div>
                {ecartCombine !== null && (
                  <div style={{ display: "flex", justifyContent: "space-between" }}>
                    <span style={{ fontWeight: 700, color: C.sub }}>Écart</span>
                    <span className="somip-mono" style={{ fontWeight: 700, color: ecartCombine < 0 ? C.danger : ecartCombine > 0 ? C.success : C.sub }}>{ecartCombine >= 0 ? "+" : ""}{fmt(ecartCombine)} L</span>
                  </div>
                )}
                {equationSite.jauge === null && <p style={{ margin: "8px 0 0", fontSize: 10.5, color: C.warning }}>Pas de jauge saisie pour {site.name} à cette date — écart non calculable, seul le théorique est affiché.</p>}
              </div>
            </>
          )}
          {!equationSite && <p style={{ fontSize: 12.5, color: C.sub }}>Choisis un site ci-dessus pour voir son équation de stock.</p>}
        </div>

        {canWrite && site && (
        <div className="somip-panel" style={{ padding: 18 }}>
          <h3 style={{ margin: "0 0 14px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><ArrowRightLeft size={15} color={C.blue} />Transfert vers/depuis un autre site</h3>
          <Field label="Site concerné">
            <select className="somip-select" value={transfertForm.relatedSiteId} onChange={(e) => setTransfertForm({ ...transfertForm, relatedSiteId: e.target.value })}>
              <option value="">— Choisir —</option>
              {sites.filter((s) => s.id !== siteId && s.active !== false).map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
            </select>
          </Field>
          <Field label="Sens">
            <select className="somip-select" value={transfertForm.sens} onChange={(e) => setTransfertForm({ ...transfertForm, sens: e.target.value })}>
              <option value="envoye">Envoyé vers ce site (− pour {site.name})</option>
              <option value="recu">Reçu de ce site (+ pour {site.name})</option>
            </select>
          </Field>
          <Field label="Quantité (L)"><input type="number" className="somip-input" value={transfertForm.amount} onChange={(e) => setTransfertForm({ ...transfertForm, amount: e.target.value })} placeholder="0" /></Field>
          <button className="somip-btn somip-btn-primary" style={{ width: "100%", justifyContent: "center" }} onClick={submitTransfert} disabled={!transfertForm.relatedSiteId || !transfertForm.amount}>
            <Plus size={15} /> Enregistrer le transfert
          </button>
          <p style={{ margin: "10px 0 0", fontSize: 10.5, color: C.sub }}>Ce transfert n'est enregistré que du côté de {site.name} ({date}) — pas de miroir automatique créé sur l'autre site.</p>
        </div>
        )}

        {canManage && (
        <div className="somip-panel" style={{ padding: 18 }}>
          <h3 style={{ margin: "0 0 6px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><TrendingDown size={15} color={C.blue} />Objectif de freinte</h3>
          <p style={{ margin: "0 0 12px", fontSize: 12, color: C.sub }}>
            Seuil de tolérance appliqué aux pertes (taux de freinte). Standard SOMIP : 3 ‰ (3/1000). Modifiable si nécessaire.
          </p>
          <div style={{ display: "flex", gap: 8 }}>
            <input type="number" step="0.1" className="somip-input" value={objectifDraft} onChange={(e) => setObjectifDraft(e.target.value)} />
            <button className="somip-btn somip-btn-ghost" style={{ whiteSpace: "nowrap" }} onClick={() => updateSettings({ objectifFreinte: Number(objectifDraft) || 0 })} disabled={Number(objectifDraft) === settings.objectifFreinte}>
              Enregistrer
            </button>
          </div>
        </div>
        )}
      </div>

      <div className="somip-panel" style={{ flex: "2 1 560px", padding: 18 }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 14 }}>
          <h3 style={{ margin: 0, fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><History size={15} color={C.blue} />Historique des inventaires</h3>
          <select className="somip-select" style={{ width: 200 }} value={filterSite} onChange={(e) => setFilterSite(e.target.value)}>
            <option value="all">{isScoped ? "Tous mes sites" : "Tous les sites"}</option>
            {scopedSites.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
          </select>
        </div>
        <div style={{ overflowX: "auto" }}>
          <table className="somip-table">
            <thead>
              <tr>
                <th>Date</th><th>Site</th><th>Produit</th><th>Base</th><th>Nature</th>
                <th style={{ textAlign: "right" }}>Théorique</th><th style={{ textAlign: "right" }}>Physique</th>
                <th style={{ textAlign: "right" }}>Écart (L)</th><th style={{ textAlign: "right" }}>Écart (‰)</th>
                <th style={{ textAlign: "right" }}>Taux de freinte</th><th>Statut (objectif)</th>{canManage && <th></th>}
              </tr>
            </thead>
            <tbody>
              {list.length === 0 && <EmptyRow colSpan={canManage ? 12 : 11} text="Aucun inventaire enregistré." />}
              {list.map((i) => {
                const site = sites.find((s) => s.id === i.siteId);
                const productLabel = !i.product || i.product === "gasoil" ? "Gasoil" : lubLabel(i.siteId, i.product, productStocks);
                const nature = i.nature || (i.ecart === 0 ? "neutre" : i.ecart < 0 ? "perte" : "gain");
                const conformite = i.conformite || "conforme";
                const basis15 = i.basisEcart === "15c";
                const theoriqueAff = i.stockTheorique !== undefined ? i.stockTheorique : i.stockTheoriqueAmbiant;
                const physiqueAff = i.stockPhysiqueUsed !== undefined ? i.stockPhysiqueUsed : i.stockPhysique;
                return (
                  <tr key={i.id}>
                    <td className="somip-mono">{i.date}</td>
                    <td>{site?.name}</td>
                    <td><Badge color={!i.product || i.product === "gasoil" ? C.blue : C.orange}>{productLabel}</Badge></td>
                    <td><Badge color={basis15 ? C.blue : C.sub}>{basis15 ? "15°C" : "Ambiant"}</Badge></td>
                    <td><Badge color={NATURE_META[nature].color}>{NATURE_META[nature].label}</Badge></td>
                    <td className="somip-mono" style={{ textAlign: "right", color: C.sub }}>{fmt(theoriqueAff)} L</td>
                    <td className="somip-mono" style={{ textAlign: "right", color: C.sub }}>{fmt(physiqueAff)} L</td>
                    <td className="somip-mono" style={{ textAlign: "right", fontWeight: 600, color: NATURE_META[nature].color }}>{i.ecart >= 0 ? "+" : ""}{fmt(i.ecart)} L</td>
                    <td className="somip-mono" style={{ textAlign: "right" }}>{i.ecartPermille >= 0 ? "+" : ""}{i.ecartPermille.toFixed(2)} ‰</td>
                    <td className="somip-mono" style={{ textAlign: "right" }}>{nature === "perte" ? `${i.tauxFreinte.toFixed(2)} ‰` : "—"}</td>
                    <td><Badge color={CONFORMITE_META[conformite].color}>{CONFORMITE_META[conformite].label}</Badge></td>
                    {canManage && <td style={{ textAlign: "right" }}><ConfirmIconButton onConfirm={() => deleteInventaire(i)} /></td>}
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>
      </div>
      )}

      {mainTab === "officiel" && (
        <InventaireOfficielTab finMois={finMois} movements={movements} inventaires={inventaires} allSites={sites} truckAssignments={truckAssignments} sites={scopedSites} siteTanks={siteTanks} siteDepotageMeters={siteDepotageMeters} siteMeters={siteMeters} inventairesOfficiels={scopedInventairesOfficiels} addInventaireOfficiel={addInventaireOfficiel} editInventaireOfficiel={editInventaireOfficiel} deleteInventaireOfficiel={deleteInventaireOfficiel} canWrite={canInventaireOfficiel} canManage={canManage} signInventaireOfficiel={signInventaireOfficiel} canSignSomip={canSignSomip} canSignOperateur={canSignOperateur} canSignTotal={canSignTotal} isTotalEnergiesOnly={isTotalEnergiesOnly} productStocks={productStocks} />
      )}
    </div>
  );
}

/* ---- Situation de stock d'un site à une date, calculée depuis l'application (pour le PDF d'inventaire inopiné) ---- */
function situationSiteDate(site, movements, inventaires, date, inventairesOfficiels, allSites, truckAssignments) {
  const debutMois = `${date.slice(0, 7)}-01`;
  const gj = (list, types) => sumQty(list, types);
  // Jour choisi
  const dayMovs = movements.filter((m) => m.siteId === site.id && (m.product || "gasoil") === "gasoil" && m.date === date);
  const stockDebutJour = stockBeforeDate(site, movements, date, inventaires);
  const jour = {
    stockDebut: stockDebutJour,
    receptions: gj(dayMovs, ["reception"]),
    retours: gj(dayMovs, ["retour_camion"]),
    ventes: gj(dayMovs, ["sortie"]),
    chargements: gj(dayMovs, ["sortie_camion"]),
    autres: sumDelta(dayMovs, ["transfert_camion"]),
  };
  jour.theorique = jour.stockDebut + jour.receptions + jour.retours - jour.ventes - jour.chargements + jour.autres;
  const invJour = pickLatestInv(inventaires.filter((i) => i.siteId === site.id && (i.product || "gasoil") === "gasoil" && i.date === date));
  jour.jauge = invJour ? invJour.stockPhysique : null;
  jour.ecart = invJour ? invJour.stockPhysique - jour.theorique : null;
  jour.stockFin = invJour ? invJour.stockPhysique : jour.theorique;
  // Cumul du 1er du mois jusqu'à la date
  const mois = movementsInRange(movements, site.id, debutMois, date);
  const cumul = {
    debutMois,
    stockDebut: stockBeforeDate(site, movements, debutMois, inventaires),
    receptions: gj(mois, ["reception"]),
    retours: gj(mois, ["retour_camion"]),
    ventes: gj(mois, ["sortie"]),
    chargements: gj(mois, ["sortie_camion"]),
    autres: sumDelta(mois, ["transfert_camion"]),
  };
  const gp = gainPerteMois(site, movements, inventaires, date);
  cumul.ecart = gp.ecartCumule;
  cumul.joursAvecJauge = gp.daysWithJauge;
  cumul.entrees = cumul.receptions + cumul.retours + (cumul.autres > 0 ? cumul.autres : 0);
  cumul.sorties = cumul.ventes + cumul.chargements + (cumul.autres < 0 ? -cumul.autres : 0);
  const cumul15 = {
    stockDebut: stockBeforeDate15(site, movements, debutMois, inventaires),
    receptions: sumQty15(mois, ["reception"]),
    retours: sumQty15(mois, ["retour_camion"]),
    ventes: sumQty15(mois, ["sortie"]),
    chargements: sumQty15(mois, ["sortie_camion"]),
  };
  cumul15.entrees = cumul15.receptions + cumul15.retours;
  cumul15.sorties = cumul15.ventes + cumul15.chargements;
  cumul15.stockFin = anchoredStock15(site.id, site.stockInitial, movements, inventaires, "gasoil", date, true);
  const gp15 = gainPerteMois15(site, movements, inventaires, date);
  cumul15.ecart = gp15.ecartCumule;
  cumul15.joursAvecJauge = gp15.daysWithJauge;
  // Index des compteurs de vente : début du mois (index avant du 1er relevé) et fin à la date (index après du dernier relevé).
  const parCompteur = {};
  mois.filter((m) => ["sortie", "sortie_camion", "retour_camion"].includes(m.type) && m.indexAvant !== undefined && m.indexApres !== undefined)
    .sort((a, b) => (a.date !== b.date ? (a.date < b.date ? -1 : 1) : (a.createdAt || "").localeCompare(b.createdAt || "")))
    .forEach((m) => {
      const k = m.compteur || "Compteur";
      if (!parCompteur[k]) parCompteur[k] = { compteur: k, debut: Number(m.indexAvant), fin: Number(m.indexApres) };
      else parCompteur[k].fin = Number(m.indexApres);
    });
  const indexCompteurs = Object.values(parCompteur).sort((a, b) => String(a.compteur).localeCompare(String(b.compteur), "fr", { numeric: true }));
  // Inventaire officiel enregistré ce jour-là (gasoil) : comparaison avec le stock de l'application
  const off = (inventairesOfficiels || []).filter((i) => i.siteId === site.id && i.date === date && (!i.produit || i.produit === "gasoil"));
  const offInopine = off.find((i) => i.type === "inopine") || off[0] || null;
  // Prehomo / Okouma : stock des camions laitiers rattachés à cette date, à cumuler avec celui du site (même règle que l'Exposition).
  const laitiers = [];
  if (LUBRICANT_SITE_IDS.includes(site.id)) {
    for (const truckId of trucksAssignedAt(truckAssignments || [], site.id, date)) {
      const truck = (allSites || []).find((x) => x.id === truckId);
      if (!truck) continue;
      const tInv = pickLatestInv(inventaires.filter((i) => i.siteId === truckId && (i.product || "gasoil") === "gasoil" && i.date <= date));
      laitiers.push({ nom: truck.name, stock: tInv ? tInv.stockPhysique : stockThroughDate(truck, movements, date, inventaires), source: tInv ? `jauge du ${formatDateShort(tInv.date)}` : "théorique" });
    }
  }
  const stockLaitiers = laitiers.reduce((a, t) => a + t.stock, 0);
  return { jour, cumul, cumul15, offInopine, laitiers, stockLaitiers, indexCompteurs };
}
async function exportSituationSiteDatePdf(site, date, sit, productStocks, noms) {
  const sg = (n) => `${n > 0 ? "+" : ""}${fmt(n)} L`;
  const { jour, cumul, offInopine, laitiers, stockLaitiers, indexCompteurs } = sit;
  const L15 = (n) => `${fmt(n)} L`; // litres ambiants
  const sections = [
    ...((indexCompteurs.length && !(offInopine && (offInopine.indexCompteurs || []).length)) ? [{
      heading: "INDEX — RELEVÉ COMPTEUR",
      columns: ["Compteur", "Index fin"],
      rows: indexCompteurs.map((c) => [c.compteur, fmt(c.fin)]),
    }] : []),
    {
      heading: `CUMUL DU MOIS À DATE (${formatDateShort(`${date.slice(0, 7)}-01`)} AU ${formatDateShort(date)})`,
      columns: ["Rubrique", "Litres (ambiant)"],
      rows: [
        ["Stock début du mois", L15(cumul.stockDebut)],
        ["Entrées — réceptions", L15(cumul.receptions)],
        ...(cumul.retours ? [["Entrées — retours camions laitiers", L15(cumul.retours)]] : []),
        ["Sorties — ventes", L15(cumul.ventes)],
        ...(cumul.chargements ? [["Sorties — chargements camions laitiers", L15(cumul.chargements)]] : []),
        ...(cumul.autres ? [["Transferts entre camions", sg(cumul.autres)]] : []),
        ["Total entrées", L15(cumul.entrees)],
        ["Total sorties", L15(cumul.sorties)],
        [`Stock fin au ${formatDateShort(date)}`, L15(jour.stockFin)],
      ],
      totalsRow: ["Gain / Perte cumulé du mois", sg(cumul.ecart)],
    },
  ];
  const siteStock = offInopine ? offInopine.stockAmbiant : jour.stockFin;
  const combine = LUBRICANT_SITE_IDS.includes(site.id);
  if (combine) {
    sections.push({
      heading: "STOCK SITE + CAMIONS LAITIERS RATTACHÉS",
      columns: ["Désignation", "Litres (ambiant)"],
      rows: [
        [`${site.name} (site)${offInopine ? " — inventaire" : ""}`, `${fmt(siteStock)} L`],
        ...(laitiers.length ? laitiers.map((t) => [`${t.nom} (laitier, ${t.source})`, `${fmt(t.stock)} L`]) : [["Aucun camion laitier rattaché à cette date", "0 L"]]),
      ],
      totalsRow: ["Stock cumulé site + laitiers", `${fmt(siteStock + stockLaitiers)} L`],
    });
  }
  // Même modèle que l'inventaire mensuel : si un inventaire officiel existe ce jour-là, on reprend
  // ses cuves, index, dépotage et signatures ; sinon, la situation est tirée des seules données de l'application.
  const inv = offInopine
    ? { ...offInopine, commentaire: "", type: "inopine", inventoriste: offInopine.inventoriste, operateur: "" }
    : { siteId: site.id, date, type: "inopine", produit: "gasoil", inventoriste: "", operateur: "", cuves: [], indexCompteurs: [], depotage: [], stockAmbiant: jour.stockFin };
  await exportInventaireOfficielToPdf(inv, site, productStocks, { sections, ambiantSeul: true, inventoristes: (noms.inventoristes || []).filter((n) => n && n.trim()), sansOperateur: true, ...(combine ? { totalAmbiant: siteStock + stockLaitiers } : {}) });
}
function SituationAppPanel({ sites, allSites, truckAssignments, productStocks, movements, inventaires, inventairesOfficiels }) {
  const [siteId, setSiteId] = useState(sites[0]?.id || "");
  const [date, setDate] = useState(todayStr());
  const [busy, setBusy] = useState(false);
  const [inventoriste1, setInventoriste1] = useState("Albain LONGA");
  const [inventoriste2, setInventoriste2] = useState("André Xavier ADECHAINT");
  const site = sites.find((s) => s.id === siteId) || sites[0];
  if (!site) return null;
  const sit = situationSiteDate(site, movements, inventaires, date, inventairesOfficiels, allSites, truckAssignments);
  const { jour, cumul } = sit;
  const sg = (n) => `${n > 0 ? "+" : ""}${fmt(n)} L`;
  const colorEcart = (n) => (n === null ? C.sub : n < 0 ? C.danger : n > 0 ? C.success : C.sub);
  const Ligne = ({ label, value, bold, color }) => (
    <div style={{ display: "flex", justifyContent: "space-between", padding: "3px 0", fontSize: 12.5 }}>
      <span style={{ color: C.sub, fontWeight: bold ? 700 : 400 }}>{label}</span>
      <span className="somip-mono" style={{ fontWeight: bold ? 700 : 600, color: color || C.ink }}>{value}</span>
    </div>
  );
  return (
    <div className="somip-panel" style={{ flex: "1 1 100%", padding: 18 }} data-testid="situation-app-panel">
      <div style={{ display: "flex", gap: 10, alignItems: "flex-end", flexWrap: "wrap", marginBottom: 10 }}>
        <h3 style={{ margin: 0, fontSize: 14, display: "flex", alignItems: "center", gap: 8, flex: "1 1 260px" }}><Printer size={15} color={C.blue} />Situation depuis l'application — PDF inventaire inopiné</h3>
        <div style={{ width: 200 }}>
          <Field label="Site"><select className="somip-select" value={site.id} onChange={(e) => setSiteId(e.target.value)}>{sites.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}</select></Field>
        </div>
        <div style={{ width: 160 }}><Field label="Date"><input type="date" className="somip-input" value={date} onChange={(e) => setDate(e.target.value)} /></Field></div>
        <div style={{ width: 190 }}><Field label="Inventoriste 1"><input className="somip-input" value={inventoriste1} onChange={(e) => setInventoriste1(e.target.value)} placeholder="Nom" /></Field></div>
        <div style={{ width: 190 }}><Field label="Inventoriste 2"><input className="somip-input" value={inventoriste2} onChange={(e) => setInventoriste2(e.target.value)} placeholder="Nom" /></Field></div>
        <button className="somip-btn somip-btn-primary" style={{ marginBottom: 12 }} disabled={busy || !date} onClick={async () => { setBusy(true); try { await exportSituationSiteDatePdf(site, date, sit, productStocks, { inventoristes: [inventoriste1, inventoriste2] }); } finally { setBusy(false); } }}>
          <Download size={14} /> {busy ? "Création…" : "Imprimer en PDF"}
        </button>
      </div>
            <div style={{ display: "flex", gap: 18, flexWrap: "wrap" }}>
        <div style={{ flex: "1 1 280px", background: C.bg, borderRadius: 8, padding: 12 }}>
          <p style={{ margin: "0 0 6px", fontSize: 12, fontWeight: 700 }}>Cumul du mois à date — ambiant</p>
          <Ligne label="Stock début du mois" value={`${fmt(cumul.stockDebut)} L`} />
          <Ligne label="Total entrées" value={`${fmt(cumul.entrees)} L`} />
          <Ligne label="Total sorties" value={`${fmt(cumul.sorties)} L`} />
          <Ligne label="Stock fin" value={`${fmt(jour.stockFin)} L`} bold />
          <Ligne label="Gain / Perte cumulé" value={sg(cumul.ecart)} bold color={colorEcart(cumul.ecart)} />
        </div>
        {LUBRICANT_SITE_IDS.includes(site.id) && (
          <div style={{ flex: "1 1 280px", background: C.bg, borderRadius: 8, padding: 12 }}>
            <p style={{ margin: "0 0 6px", fontSize: 12, fontWeight: 700 }}>Site + laitiers rattachés</p>
            <Ligne label={`${site.name} (site)`} value={`${fmt(sit.offInopine ? sit.offInopine.stockAmbiant : jour.stockFin)} L`} />
            {sit.laitiers.map((t) => <Ligne key={t.nom} label={`${t.nom} (laitier)`} value={`${fmt(t.stock)} L`} />)}
            {sit.laitiers.length === 0 && <Ligne label="Aucun laitier rattaché" value="0 L" />}
            <Ligne label="Stock cumulé" value={`${fmt((sit.offInopine ? sit.offInopine.stockAmbiant : jour.stockFin) + sit.stockLaitiers)} L`} bold />
          </div>
        )}
      </div>
    </div>
  );
}

/* ---- Inventaire officiel (inopiné / mensuel) — cuve par cuve, avec PDF signé ---- */
function InventaireOfficielTab({ finMois, movements, inventaires, allSites, truckAssignments, sites, siteTanks, siteDepotageMeters, siteMeters, inventairesOfficiels, addInventaireOfficiel, editInventaireOfficiel, deleteInventaireOfficiel, canWrite, canManage, signInventaireOfficiel, canSignSomip, canSignOperateur, canSignTotal, isTotalEnergiesOnly, productStocks }) {
  const fixedSites = sites.filter((s) => !s.isMobile);
  const [siteId, setSiteId] = useState(fixedSites[0]?.id || "");
  const [date, setDate] = useState(finMois ? lastDayOfMonthStr(todayStr()) : todayStr());
  const [type, setType] = useState("mensuel");
  const [produit, setProduit] = useState("gasoil");
  const [inventoriste, setInventoriste] = useState("");
  const [operateur, setOperateur] = useState("");
  const [commentaire, setCommentaire] = useState("");
  const [filterSite, setFilterSite] = useState("all");
  const [signingId, setSigningId] = useState(null);
  const [signingRole, setSigningRole] = useState(null);
  const [signName, setSignName] = useState("");
  // Modification (Superviseur) : editingId = l'inventaire en cours de correction, editingProduit
  // = son produit d'origine (pour savoir, côté lubrifiants, QUEL bloc des 4 représente cette
  // modification). editLoadingRef évite que le changement de site déclenché par "Modifier"
  // n'efface aussitôt les données qu'on vient de charger (les useEffect ci-dessous le consultent).
  const [editingId, setEditingId] = useState(null);
  const [editingProduit, setEditingProduit] = useState(null);
  const editLoadingRef = useRef(false);
  const emptyCuve = (name) => ({ cuve: name, hauteur: "", densite: "", temperatureC: "", eau: false, stockAmbiant: "" });
  const tanksForSite = siteTanks.filter((t) => t.siteId === siteId);
  const [cuveReadings, setCuveReadings] = useState([]);
  useEffect(() => {
    if (editLoadingRef.current) return;
    setCuveReadings(tanksForSite.length ? tanksForSite.map((t) => emptyCuve(t.name)) : [emptyCuve("Cuve 1")]);
  }, [siteId]); // eslint-disable-line react-hooks/exhaustive-deps

  // Volume à 15°C calculé CUVE PAR CUVE (densité/température propres à chaque cuve).
  // Un lubrifiant ne se corrige pas à 15°C (convention propre au gasoil) — on convertit plutôt
  // les litres saisis en kg, avec la densité fixe et connue de chaque lubrifiant.
  const isLubProduit = produit !== "gasoil";
  const produitDensite = isLubProduit ? (LUBRICANTS.find((l) => l.id === produit)?.densite || null) : null;
  const cuvesComputed = cuveReadings.map((c) => {
    const amb = Number(c.stockAmbiant) || 0;
    let volume15 = null;
    if (!isLubProduit && c.temperatureC !== "" && c.densite !== "") {
      const corr = correctVolumeTo15({ volumeAmbiant: amb, tempC: Number(c.temperatureC), densiteObservee: Number(c.densite) });
      if (corr) volume15 = corr.volume15;
    }
    const kg = isLubProduit && produitDensite ? amb * produitDensite : null;
    return { ...c, stockAmbiantNum: amb, volume15, kg };
  });
  const stockAmbiantTotal = cuvesComputed.reduce((a, c) => a + c.stockAmbiantNum, 0);
  const allHave15 = cuvesComputed.length > 0 && cuvesComputed.every((c) => c.volume15 !== null);
  const stock15Total = allHave15 ? cuvesComputed.reduce((a, c) => a + c.volume15, 0) : null;
  const kgTotal = isLubProduit && produitDensite ? stockAmbiantTotal * produitDensite : null;

  const updateCuve = (idx, field, value) => setCuveReadings((prev) => prev.map((c, i) => (i === idx ? { ...c, [field]: value } : c)));
  const addCuveRow = () => setCuveReadings((prev) => [...prev, emptyCuve(`Cuve ${prev.length + 1}`)]);
  const removeCuveRow = (idx) => setCuveReadings((prev) => prev.filter((_, i) => i !== idx));

  const emptyDepotage = (name) => ({ compteur: name, indexFin: "" });
  const depotageMetersForSite = siteDepotageMeters.filter((m) => m.siteId === siteId);
  const [depotageReadings, setDepotageReadings] = useState([]);
  useEffect(() => {
    if (editLoadingRef.current) return;
    setDepotageReadings(depotageMetersForSite.length ? depotageMetersForSite.map((m) => emptyDepotage(m.name)) : []);
  }, [siteId]); // eslint-disable-line react-hooks/exhaustive-deps
  const updateDepotage = (idx, field, value) => setDepotageReadings((prev) => prev.map((d, i) => (i === idx ? { ...d, [field]: value } : d)));
  const addDepotageRow = () => setDepotageReadings((prev) => [...prev, emptyDepotage(`Dépotage ${prev.length + 1}`)]);
  const removeDepotageRow = (idx) => setDepotageReadings((prev) => prev.filter((_, i) => i !== idx));

  // Index (relevé compteur) — liste indépendante des cuves, basée sur les compteurs de vente
  // habituels du site (les mêmes que pour la Saisie journalière).
  const emptyIndex = (name) => ({ compteur: name, indexFin: "" });
  const currentSite = sites.find((s) => s.id === siteId);
  const salesMetersForSite = metersForSite(currentSite, siteMeters);
  const [indexReadings, setIndexReadings] = useState([]);
  useEffect(() => {
    if (editLoadingRef.current) return;
    setIndexReadings(salesMetersForSite.map((name) => emptyIndex(name)));
  }, [siteId]); // eslint-disable-line react-hooks/exhaustive-deps
  const updateIndex = (idx, field, value) => setIndexReadings((prev) => prev.map((d, i) => (i === idx ? { ...d, [field]: value } : d)));
  const addIndexRow = () => setIndexReadings((prev) => [...prev, emptyIndex(`Compteur ${prev.length + 1}`)]);
  const removeIndexRow = (idx) => setIndexReadings((prev) => prev.filter((_, i) => i !== idx));

  const isLubTous = produit === "lubrifiants_tous";
  const emptyLubBlock = (l) => ({ produit: l.id, label: lubLabel(siteId, l.id, productStocks), cuve: `Cuve ${lubLabel(siteId, l.id, productStocks)}`, hauteur: "", stockAmbiant: "", indexFin: "", autreNom: SHARED_RUBIA_DEFAULT_NAME, autreLitres: "", autresReste: [], touched: false });
  const [lubBlocks, setLubBlocks] = useState(() => siteLubricants(siteId, productStocks).map(emptyLubBlock));
  useEffect(() => {
    if (editLoadingRef.current) return;
    setLubBlocks(siteLubricants(siteId, productStocks).map(emptyLubBlock));
  }, [siteId, date, type]); // eslint-disable-line react-hooks/exhaustive-deps
  // Dernier des effets liés à siteId/date à s'exécuter (déclaré après eux) : abaisse le drapeau
  // une fois qu'ils ont tous eu l'occasion de le consulter pour ce rendu.
  useEffect(() => { editLoadingRef.current = false; });
  // Huiles déjà enregistrées pour ce site, cette date et ce type : elles restent dans le formulaire,
  // pré-remplies ; les corriger les met à jour sur place (jamais de doublon).
  const existingLubRecords = inventairesOfficiels.filter((i) => i.siteId === siteId && i.date === date && i.type === type && i.produit && i.produit !== "gasoil");
  const existingByProduit = {};
  existingLubRecords.forEach((r) => { existingByProduit[r.produit] = r; });
  // En modification d'une huile précise (crayon), pas de fusion : on édite exactement cet enregistrement.
  const overlayMap = editingId ? {} : existingByProduit;
  const effectiveLubBlocks = overlayLubBlocks(lubBlocks, overlayMap, productStocks);
  const updateLubBlock = (idx, field, value) => setLubBlocks((prev) => overlayLubBlocks(prev, overlayMap, productStocks).map((b, i) => (i === idx ? { ...b, [field]: value, touched: true } : prev[i])));
  const lubBlocksFilled = effectiveLubBlocks.filter((b) => b.stockAmbiant !== "");
  const lubPlan = planLubricantEntry(effectiveLubBlocks, existingLubRecords);
  const lubToUpdate = editingId ? [] : lubRecordsToUpdate(effectiveLubBlocks, existingByProduit, canManage);
  const lubBlocksKg = (b) => { const d = LUBRICANTS.find((l) => l.id === b.produit)?.densite; return d && b.stockAmbiant !== "" ? (Number(b.stockAmbiant) || 0) * d : null; };

  // En modification, un inventaire lubrifiant ne porte que sur LE bloc d'origine (editingProduit)
  // — les 3 autres blocs affichés à l'écran appartiennent à d'autres enregistrements séparés.
  const editingLubBlock = editingId && editingProduit && editingProduit !== "gasoil" ? effectiveLubBlocks.find((b) => b.produit === editingProduit) : null;
  const canSubmit = siteId && date && (
    editingId
      ? (editingProduit === "gasoil"
          ? (cuveReadings.length > 0 && cuveReadings.every((c) => c.stockAmbiant !== ""))
          : (editingLubBlock ? editingLubBlock.stockAmbiant !== "" : false))
      : (isLubTous ? (lubPlan.complete || (lubPlan.allAlreadySaved && lubToUpdate.length > 0)) : (cuveReadings.length > 0 && cuveReadings.every((c) => c.stockAmbiant !== "")))
  );

  const resetCreateForm = () => {
    setCuveReadings(tanksForSite.length ? tanksForSite.map((t) => emptyCuve(t.name)) : [emptyCuve("Cuve 1")]);
    setDepotageReadings(depotageMetersForSite.length ? depotageMetersForSite.map((m) => emptyDepotage(m.name)) : []);
    setIndexReadings(salesMetersForSite.map((name) => emptyIndex(name)));
    setLubBlocks(siteLubricants(siteId, productStocks).map(emptyLubBlock));
    setInventoriste(""); setOperateur(""); setCommentaire("");
  };

  // Charge un inventaire déjà enregistré dans le formulaire, pour correction par le Superviseur.
  // Le drapeau editLoadingRef empêche les useEffect liés au site de réinitialiser aussitôt les
  // données qu'on vient de charger.
  const startEdit = (inv) => {
    editLoadingRef.current = true;
    setEditingId(inv.id);
    setEditingProduit(inv.produit);
    setSiteId(inv.siteId);
    setDate(inv.date);
    setType(inv.type);
    setInventoriste(inv.inventoriste || "");
    setOperateur(inv.operateur || "");
    setCommentaire(inv.commentaire || "");
    if (inv.produit === "gasoil") {
      setProduit("gasoil");
      setCuveReadings((inv.cuves && inv.cuves.length ? inv.cuves : [{ cuve: "Cuve 1" }]).map((c) => ({
        cuve: c.cuve, hauteur: c.hauteur ?? "", densite: c.densite ?? "", temperatureC: c.temperatureC ?? "", eau: !!c.eau, stockAmbiant: String(c.stockAmbiant ?? ""),
      })));
      setIndexReadings((inv.indexCompteurs || []).map((d) => ({ compteur: d.compteur, indexFin: d.indexFin ?? "" })));
      setDepotageReadings((inv.depotage || []).map((d) => ({ compteur: d.compteur, indexFin: d.indexFin ?? "" })));
    } else {
      setProduit("lubrifiants_tous");
      setLubBlocks(siteLubricants(inv.siteId, productStocks).map((l) => (l.id === inv.produit ? lubBlockFromRecord(inv, productStocks) : emptyLubBlock(l))));
    }
  };
  const cancelEdit = () => {
    setEditingId(null); setEditingProduit(null); setProduit("gasoil");
    resetCreateForm();
  };

  const submit = () => {
    if (!canSubmit) return;
    if (editingId) {
      if (editingProduit === "gasoil") {
        editInventaireOfficiel({
          id: editingId, siteId, date, type, produit: "gasoil", inventoriste, operateur,
          cuves: cuveReadings.map((c) => ({
            cuve: c.cuve, hauteur: c.hauteur === "" ? null : Number(c.hauteur), densite: c.densite === "" ? null : Number(c.densite),
            temperatureC: c.temperatureC === "" ? null : Number(c.temperatureC), eau: !!c.eau, stockAmbiant: Number(c.stockAmbiant) || 0,
          })),
          depotage: depotageReadings.map((d) => ({ compteur: d.compteur, indexFin: d.indexFin === "" ? null : Number(d.indexFin) })),
          indexCompteurs: indexReadings.map((d) => ({ compteur: d.compteur, indexFin: d.indexFin === "" ? null : Number(d.indexFin) })),
          commentaire,
        });
      } else if (editingLubBlock) {
        editInventaireOfficiel({
          id: editingId, siteId, date, type, produit: editingProduit, inventoriste, operateur,
          cuves: [lubBlockToCuve(editingLubBlock)],
          depotage: [],
          indexCompteurs: editingLubBlock.indexFin === "" ? [] : [{ compteur: `Compteur ${editingLubBlock.label}`, indexFin: Number(editingLubBlock.indexFin) }],
          commentaire,
        });
      }
      setEditingId(null); setEditingProduit(null); setProduit("gasoil");
      resetCreateForm();
      return;
    }
    if (isLubTous) {
      // Toutes les huiles du site saisies ensemble, dans la même action : un enregistrement par
      // huile (0 si l'huile est vide — aucune ne peut être oubliée), tous avec le même site, la même
      // date, le même type et les mêmes Inventoriste/Opérateur/Commentaire. Les huiles déjà
      // enregistrées pour ce site/date/type ne sont pas recréées. Comme elles partagent ces mêmes
      // site/date/type, le bouton "PDF combiné" les regroupera automatiquement dans l'historique.
      const lubForm = { siteId, date, type, inventoriste, operateur, commentaire };
      lubPlan.pending.forEach((b) => addInventaireOfficiel(lubCreatePayload(b, lubForm)));
      // Huiles déjà enregistrées dont on a corrigé les valeurs : mise à jour sur place. Les noms
      // (Inventoriste, Opérateur) et le commentaire déjà enregistrés sont conservés si on ne les
      // retape pas ; les signatures ne sont jamais touchées.
      lubToUpdate.forEach((b) => editInventaireOfficiel(lubUpdatePayload(b, existingByProduit[b.produit], lubForm)));
    } else {
      addInventaireOfficiel({
        siteId, date, type, produit, inventoriste, operateur,
        cuves: cuveReadings.map((c) => ({
          cuve: c.cuve, hauteur: c.hauteur === "" ? null : Number(c.hauteur), densite: c.densite === "" ? null : Number(c.densite),
          temperatureC: c.temperatureC === "" ? null : Number(c.temperatureC), eau: !!c.eau, stockAmbiant: Number(c.stockAmbiant) || 0,
        })),
        depotage: depotageReadings.map((d) => ({ compteur: d.compteur, indexFin: d.indexFin === "" ? null : Number(d.indexFin) })),
        indexCompteurs: indexReadings.map((d) => ({ compteur: d.compteur, indexFin: d.indexFin === "" ? null : Number(d.indexFin) })),
        commentaire,
      });
    }
    resetCreateForm();
  };

  const list = inventairesOfficiels.filter((i) => filterSite === "all" || i.siteId === filterSite).sort((a, b) => (a.date < b.date ? 1 : -1));
  // Détecte, pour chaque ligne lubrifiant, les autres inventaires du même site/date/type (les
  // autres lubrifiants saisis le même jour) — sert à proposer un PDF combiné dès qu'il y en a
  // au moins deux, sans attendre que les 4 soient forcément tous renseignés.
  const lubGroupFor = (inv) => {
    if (!LUBRICANT_SITE_IDS.includes(inv.siteId) || inv.produit === "gasoil") return null;
    const group = inventairesOfficiels.filter((i) => i.siteId === inv.siteId && i.date === inv.date && i.type === inv.type && i.produit !== "gasoil");
    return group.length > 1 ? group : null;
  };

  return (
    <div style={{ display: "flex", gap: 18, alignItems: "flex-start", flexWrap: "wrap" }}>
      <SituationAppPanel sites={fixedSites} allSites={allSites || sites} truckAssignments={truckAssignments || []} productStocks={productStocks} movements={movements || []} inventaires={inventaires || []} inventairesOfficiels={inventairesOfficiels} />
      {canWrite && (
        <div className="somip-panel" style={{ padding: 18, flex: "1 1 460px" }}>
          <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 14 }}>
            <h3 style={{ margin: 0, fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}>
              {editingId ? <Pencil size={15} color={C.orange} /> : <Plus size={15} color={C.blue} />}
              {editingId ? "Modifier l'inventaire officiel" : "Nouvel inventaire officiel"}
            </h3>
            {editingId && <button className="somip-btn somip-btn-ghost" style={{ fontSize: 11.5, padding: "4px 10px" }} onClick={cancelEdit}><X size={12} /> Annuler</button>}
          </div>
          {(() => {
            const fin = lastDayOfMonthStr(todayStr());
            const aujourdhui = todayStr();
            const joursRestants = Math.round((new Date(fin) - new Date(aujourdhui)) / 86400000);
            const manquants = [];
            fixedSites.forEach((st) => {
              const has = (prod) => inventairesOfficiels.some((i) => i.siteId === st.id && i.date === fin && i.type === "mensuel" && (prod === "gasoil" ? (!i.produit || i.produit === "gasoil") : (i.produit && i.produit !== "gasoil")));
              if (!has("gasoil")) manquants.push(`${st.name} (gasoil)`);
              if (LUBRICANT_SITE_IDS.includes(st.id) && !has("lub")) manquants.push(`${st.name} (lubrifiants)`);
            });
            return (
              <div style={{ marginBottom: 10 }}>
                <button className="somip-btn somip-btn-primary" style={{ width: "100%", justifyContent: "center", fontSize: 12.5 }} data-testid="fin-de-mois"
                  onClick={() => { setType("mensuel"); setDate(fin); }}>
                  <Plus size={14} /> Inventaire fin de mois — {fin.split("-").reverse().join("/")}
                </button>
                {joursRestants <= 2 && manquants.length > 0 && (
                  <p style={{ margin: "8px 0 0", fontSize: 12, color: C.warning, fontWeight: 600 }}>
                    {joursRestants <= 0 ? "Dernier jour du mois : " : `Fin de mois dans ${joursRestants} jour${joursRestants > 1 ? "s" : ""} : `}inventaire à saisir et à signer pour {manquants.join(", ")}.
                  </p>
                )}
              </div>
            );
          })()}
          <div style={{ display: "flex", gap: 8, marginBottom: 8 }}>
            <button className={`somip-tab ${type === "mensuel" ? "active" : ""}`} style={{ flex: 1, textAlign: "center", fontSize: 12.5 }} onClick={() => setType("mensuel")}>Mensuel</button>
            <button className={`somip-tab ${type === "inopine" ? "active" : ""}`} style={{ flex: 1, textAlign: "center", fontSize: 12.5 }} onClick={() => setType("inopine")}>Inopiné</button>
          </div>
          <div style={{ display: "flex", gap: 8 }}>
            <div style={{ flex: 1 }}>
              <Field label="Site">
                <select className="somip-select" value={siteId} onChange={(e) => setSiteId(e.target.value)}>
                  {fixedSites.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
                </select>
              </Field>
            </div>
            <div style={{ flex: 1 }}><Field label="Date"><input type="date" className="somip-input" value={date} onChange={(e) => setDate(e.target.value)} /></Field></div>
          </div>
          <div style={{ display: "flex", gap: 8 }}>
            <div style={{ flex: 1 }}>
              <Field label="Produit">
                <select className="somip-select" value={produit} onChange={(e) => setProduit(e.target.value)} disabled={!!editingId}>
                  <option value="gasoil">Gasoil</option>
                  <option value="lubrifiants_tous">{`Lubrifiants — tous ensemble (${siteLubricants(siteId, productStocks).map((l) => lubLabel(siteId, l.id, productStocks)).join(", ")})`}</option>
                </select>
              </Field>
            </div>
          </div>
          <div style={{ display: "flex", gap: 8 }}>
            <div style={{ flex: 1 }}><Field label="Inventoriste"><input className="somip-input" value={inventoriste} onChange={(e) => setInventoriste(e.target.value)} placeholder="Nom" /></Field></div>
            <div style={{ flex: 1 }}><Field label="Opérateur"><input className="somip-input" value={operateur} onChange={(e) => setOperateur(e.target.value)} placeholder="Nom" /></Field></div>
          </div>

          {!isLubTous && (
            <>
          <p style={{ margin: "12px 0 6px", fontSize: 12, fontWeight: 700, color: C.ink }}>Relevé cuve par cuve</p>
          {tanksForSite.length === 0 && (
            <p style={{ margin: "0 0 10px", fontSize: 11.5, color: C.warning }}>Aucune cuve configurée pour ce site — ajoute-les depuis la page Sites, ou saisis-les directement ci-dessous.</p>
          )}
          {cuvesComputed.map((c, idx) => (
            <div key={idx} style={{ border: `1px solid ${C.border}`, borderRadius: 8, padding: 10, marginBottom: 8 }}>
              <div style={{ display: "flex", gap: 8, marginBottom: 6, alignItems: "flex-end" }}>
                <div style={{ flex: 1.3 }}>
                  <Field label={isLubProduit ? "Contenant" : "Cuve"}><input className="somip-input" value={c.cuve} onChange={(e) => updateCuve(idx, "cuve", e.target.value)} placeholder="Cuve 1" /></Field>
                </div>
                {!isLubProduit && (
                  <>
                    <div style={{ flex: 1 }}>
                      <Field label="Hauteur (mm)"><input type="number" className="somip-input" value={c.hauteur} onChange={(e) => updateCuve(idx, "hauteur", e.target.value)} placeholder="0" /></Field>
                    </div>
                    <div style={{ flex: 1 }}>
                      <Field label="Densité"><input type="number" step="0.001" className="somip-input" value={c.densite} onChange={(e) => updateCuve(idx, "densite", e.target.value)} placeholder="0.840" /></Field>
                    </div>
                    <div style={{ flex: 1 }}>
                      <Field label="Température (°C)"><input type="number" className="somip-input" value={c.temperatureC} onChange={(e) => updateCuve(idx, "temperatureC", e.target.value)} placeholder="28" /></Field>
                    </div>
                  </>
                )}
                {cuveReadings.length > 1 && (
                  <button onClick={() => removeCuveRow(idx)} style={{ border: "none", background: "none", cursor: "pointer", padding: "9px 4px" }}>
                    <X size={16} color={C.danger} />
                  </button>
                )}
              </div>
              <div style={{ display: "flex", gap: 8, alignItems: "flex-end" }}>
                <div style={{ flex: 1 }}>
                  <Field label="Stock (L, ambiant)"><input type="number" className="somip-input" value={c.stockAmbiant} onChange={(e) => updateCuve(idx, "stockAmbiant", e.target.value)} placeholder="0" /></Field>
                </div>
                {!isLubProduit && (
                  <div style={{ flex: 1, paddingBottom: 9 }}>
                    <label style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 12.5, cursor: "pointer" }}>
                      <input type="checkbox" checked={c.eau} onChange={(e) => updateCuve(idx, "eau", e.target.checked)} />
                      Présence d'eau
                    </label>
                  </div>
                )}
                <div style={{ flex: 1, textAlign: "right", paddingBottom: 9 }}>
                  <span style={{ fontSize: 11, color: C.sub, display: "block" }}>{isLubProduit ? "Conversion en kg" : "Volume à 15°C"}</span>
                  {isLubProduit ? (
                    <span className="somip-mono" style={{ fontWeight: 700, color: c.kg !== null ? C.orange : C.sub }}>{c.kg !== null ? `${fmt(c.kg)} kg` : "—"}</span>
                  ) : (
                    <span className="somip-mono" style={{ fontWeight: 700, color: c.volume15 !== null ? C.blue : C.sub }}>{c.volume15 !== null ? `${fmt(c.volume15)} L` : "—"}</span>
                  )}
                </div>
              </div>
            </div>
          ))}
          <button className="somip-btn somip-btn-secondary" style={{ fontSize: 12, padding: "6px 12px", marginBottom: 12 }} onClick={addCuveRow}>
            <Plus size={13} /> Ajouter une cuve
          </button>

          <p style={{ margin: "16px 0 6px", fontSize: 12, fontWeight: 700, color: C.ink }}>Index — Relevé compteur</p>
          <p style={{ margin: "0 0 8px", fontSize: 11, color: C.sub }}>Indépendant des cuves — les compteurs habituels du site (mêmes que pour la Saisie journalière).</p>
          {indexReadings.map((d, idx) => (
            <div key={idx} style={{ display: "flex", gap: 8, marginBottom: 6, alignItems: "flex-end" }}>
              <div style={{ flex: 1.2 }}>
                <Field label="Compteur"><input className="somip-input" value={d.compteur} onChange={(e) => updateIndex(idx, "compteur", e.target.value)} placeholder="Poste 1" /></Field>
              </div>
              <div style={{ flex: 1 }}>
                <Field label="Index fin"><input type="number" className="somip-input" value={d.indexFin} onChange={(e) => updateIndex(idx, "indexFin", e.target.value)} placeholder="0" /></Field>
              </div>
              <button onClick={() => removeIndexRow(idx)} style={{ border: "none", background: "none", cursor: "pointer", padding: "9px 4px" }}>
                <X size={16} color={C.danger} />
              </button>
            </div>
          ))}
          <button className="somip-btn somip-btn-secondary" style={{ fontSize: 12, padding: "6px 12px", marginBottom: 12 }} onClick={addIndexRow}>
            <Plus size={13} /> Ajouter un compteur
          </button>

          <p style={{ margin: "16px 0 6px", fontSize: 12, fontWeight: 700, color: C.ink }}>Index des compteurs de dépotage</p>
          {depotageMetersForSite.length === 0 && depotageReadings.length === 0 && (
            <p style={{ margin: "0 0 10px", fontSize: 11.5, color: C.warning }}>Aucun compteur de dépotage configuré pour ce site — ajoute-les depuis la page Sites, ou saisis-les directement ci-dessous.</p>
          )}
          {depotageReadings.map((d, idx) => (
            <div key={idx} style={{ display: "flex", gap: 8, marginBottom: 6, alignItems: "flex-end" }}>
              <div style={{ flex: 1.2 }}>
                <Field label="Compteur de dépotage"><input className="somip-input" value={d.compteur} onChange={(e) => updateDepotage(idx, "compteur", e.target.value)} placeholder="Dépotage 1" /></Field>
              </div>
              <div style={{ flex: 1 }}>
                <Field label="Index fin"><input type="number" className="somip-input" value={d.indexFin} onChange={(e) => updateDepotage(idx, "indexFin", e.target.value)} placeholder="0" /></Field>
              </div>
              <button onClick={() => removeDepotageRow(idx)} style={{ border: "none", background: "none", cursor: "pointer", padding: "9px 4px" }}>
                <X size={16} color={C.danger} />
              </button>
            </div>
          ))}
          <button className="somip-btn somip-btn-secondary" style={{ fontSize: 12, padding: "6px 12px", marginBottom: 12 }} onClick={addDepotageRow}>
            <Plus size={13} /> Ajouter un compteur de dépotage
          </button>
            </>
          )}
          {isLubTous && (
            <>
              <p style={{ margin: "12px 0 6px", fontSize: 12, fontWeight: 700, color: C.ink }}>{editingId ? `Modification — ${editingLubBlock?.label || ""}` : "Tous les lubrifiants de ce site, saisis ensemble"}</p>
              <p style={{ margin: "0 0 10px", fontSize: 11.5, color: C.sub }}>
                {editingId
                  ? "Corrige les valeurs de cette huile, puis clique sur Enregistrer. Les autres huiles de ce même jour ne sont pas affectées."
                  : `Renseigne le stock (L) de CHAQUE huile du site — ${effectiveLubBlocks.map((b) => b.label).join(", ")} — avec 0 si une huile est vide : aucune ne peut être oubliée. Elles partagent le même site, la même date et le même type, et seront réunies en un seul PDF depuis l'historique.${canManage ? " Une huile déjà enregistrée pour ce jour apparaît pré-remplie : la corriger la met à jour, sans doublon." : ""}`}
              </p>
              {effectiveLubBlocks.map((b, idx) => {
                if (editingId && b.produit !== editingProduit) return null;
                const already = !editingId ? lubPlan.existingByProduit[b.produit] : null;
                // Qui ne peut pas corriger un inventaire voit l'huile déjà enregistrée en lecture seule ;
                // le Superviseur la voit pré-remplie et modifiable, avec tous ses champs.
                if (already && !canManage) {
                  const ac = (already.cuves && already.cuves[0]) || {};
                  return (
                    <div key={b.produit} style={{ border: `1px solid ${C.border}`, borderRadius: 8, padding: 10, marginBottom: 8, background: C.bg }}>
                      <p style={{ margin: "0 0 4px", fontSize: 12.5, fontWeight: 700, color: C.orange }}>{b.label}</p>
                      <p style={{ margin: 0, fontSize: 11.5, color: C.sub }}>
                        Déjà enregistré : <strong style={{ color: C.ink }}>{fmt(already.stockAmbiant)} L</strong>{ac.hauteur !== null && ac.hauteur !== undefined ? ` — ${fmt(ac.hauteur)} mm` : ""}. Pour le corriger, utilise le crayon dans l'historique.
                      </p>
                    </div>
                  );
                }
                const sharedTank = b.produit === "rubia_tir7400" && (SHARED_RUBIA_TANK_SITES.includes(siteId) || b.autreLitres !== "");
                return (
                  <div key={b.produit} style={{ border: `1px solid ${already ? C.blue : C.border}`, borderRadius: 8, padding: 10, marginBottom: 8 }}>
                    <p style={{ margin: "0 0 8px", fontSize: 12.5, fontWeight: 700, color: C.orange }}>{b.label}{already && <span style={{ marginLeft: 8, fontSize: 11, fontWeight: 600, color: C.blue }}>Déjà enregistré — corrige les valeurs puis Enregistrer pour le mettre à jour</span>}</p>
                    <div style={{ display: "flex", gap: 8, marginBottom: 6, alignItems: "flex-end" }}>
                      <div style={{ flex: 1.3 }}>
                        <Field label="Contenant"><input className="somip-input" value={b.cuve} onChange={(e) => updateLubBlock(idx, "cuve", e.target.value)} placeholder={`Cuve ${b.label}`} /></Field>
                      </div>
                      <div style={{ flex: 1 }}>
                        <Field label="Hauteur (mm)"><input type="number" className="somip-input" value={b.hauteur} onChange={(e) => updateLubBlock(idx, "hauteur", e.target.value)} placeholder="0" /></Field>
                      </div>
                      <div style={{ flex: 1 }}>
                        <Field label="Index du compteur"><input type="number" className="somip-input" value={b.indexFin} onChange={(e) => updateLubBlock(idx, "indexFin", e.target.value)} placeholder="0" /></Field>
                      </div>
                    </div>
                    <div style={{ display: "flex", gap: 8, alignItems: "flex-end" }}>
                      <div style={{ flex: 1 }}>
                        <Field label="Stock (L, ambiant)"><input type="number" className="somip-input" value={b.stockAmbiant} onChange={(e) => updateLubBlock(idx, "stockAmbiant", e.target.value)} placeholder="0" /></Field>
                      </div>
                      <div style={{ flex: 1, textAlign: "right", paddingBottom: 9 }}>
                        <span style={{ fontSize: 11, color: C.sub, display: "block" }}>Conversion en kg</span>
                        <span className="somip-mono" style={{ fontWeight: 700, color: lubBlocksKg(b) !== null ? C.orange : C.sub }}>{lubBlocksKg(b) !== null ? `${fmt(lubBlocksKg(b))} kg` : "—"}</span>
                      </div>
                    </div>
                    {sharedTank && (
                      <div style={{ marginTop: 8, paddingTop: 8, borderTop: `1px dashed ${C.border}` }}>
                        <p style={{ margin: "0 0 6px", fontSize: 11.5, fontWeight: 700, color: C.ink }}>Autre produit dans la même cuve (optionnel)</p>
                        <div style={{ display: "flex", gap: 8, alignItems: "flex-end" }}>
                          <div style={{ flex: 1.3 }}>
                            <Field label="Produit"><input className="somip-input" value={b.autreNom} onChange={(e) => updateLubBlock(idx, "autreNom", e.target.value)} placeholder={SHARED_RUBIA_DEFAULT_NAME} /></Field>
                          </div>
                          <div style={{ flex: 1 }}>
                            <Field label="Stock (L, ambiant)"><input type="number" className="somip-input" value={b.autreLitres} onChange={(e) => updateLubBlock(idx, "autreLitres", e.target.value)} placeholder="0" /></Field>
                          </div>
                        </div>
                        {b.autreLitres !== "" && (
                          <p style={{ margin: "6px 0 0", fontSize: 11, color: C.sub }}>
                            Total dans la cuve : <strong style={{ color: C.ink }}>{fmt((Number(b.stockAmbiant) || 0) + (Number(b.autreLitres) || 0))} L</strong> — le stock de l'huile ci-dessus reste celui de l'huile seule.
                          </p>
                        )}
                      </div>
                    )}
                  </div>
                );
              })}
              {!editingId && lubPlan.allAlreadySaved && (
                <p style={{ margin: "4px 0 10px", fontSize: 12, color: C.sub, fontWeight: 600 }}>
                  {canManage
                    ? "Toutes les huiles de ce site sont déjà enregistrées pour cette date et ce type. Corrige directement les valeurs ci-dessus, puis clique sur Enregistrer pour les mettre à jour (sans créer de doublon)."
                    : "Toutes les huiles de ce site sont déjà enregistrées pour cette date et ce type. Pour corriger l'une d'elles, utilise le crayon dans l'historique."}
                </p>
              )}
              {!editingId && lubToUpdate.length > 0 && (
                <p style={{ margin: "4px 0 10px", fontSize: 12, color: C.blue, fontWeight: 600 }}>{lubToUpdate.length} huile(s) déjà enregistrée(s) seront mises à jour : {lubToUpdate.map((b) => b.label).join(", ")}.</p>
              )}
              {!editingId && !lubPlan.allAlreadySaved && lubPlan.missing.length > 0 && (
                <p style={{ margin: "4px 0 10px", fontSize: 12, color: C.warning, fontWeight: 700 }}>Il manque : {lubPlan.missing.map((b) => b.label).join(", ")} — saisis 0 si l'huile est vide.</p>
              )}
            </>
          )}

          <Field label="Commentaire (optionnel)"><textarea className="somip-textarea" rows={2} value={commentaire} onChange={(e) => setCommentaire(e.target.value)} /></Field>

          {isLubTous ? (
            <div style={{ background: C.bg, borderRadius: 8, padding: 12, margin: "4px 0 14px", fontSize: 12.5 }}>
              <p style={{ margin: "0 0 8px", fontWeight: 700, color: C.ink }}>Récapitulatif — un lubrifiant par ligne, jamais de total commun entre produits différents</p>
              {lubBlocksFilled.length === 0 && <p style={{ margin: 0, color: C.sub }}>Aucune huile renseignée pour l'instant.</p>}
              {lubBlocksFilled.map((b) => (
                <div key={b.produit} style={{ display: "flex", justifyContent: "space-between", marginBottom: 4 }}>
                  <span style={{ color: C.sub }}>{b.label}</span>
                  <span className="somip-mono" style={{ fontWeight: 700 }}>{fmt(Number(b.stockAmbiant) || 0)} L{lubBlocksKg(b) !== null ? ` — ${fmt(lubBlocksKg(b))} kg` : ""}</span>
                </div>
              ))}
            </div>
          ) : (
            <div style={{ background: C.bg, borderRadius: 8, padding: 12, margin: "4px 0 14px", fontSize: 12.5 }}>
              <div style={{ display: "flex", justifyContent: "space-between", marginBottom: 6 }}>
                <span style={{ color: C.sub, fontWeight: 600 }}>Stock total ambiant</span>
                <span className="somip-mono" style={{ fontWeight: 700 }}>{fmt(stockAmbiantTotal)} L</span>
              </div>
              <div style={{ display: "flex", justifyContent: "space-between" }}>
                <span style={{ color: C.sub, fontWeight: 600 }}>Stock total à 15°C</span>
                <span className="somip-mono" style={{ fontWeight: 700, color: stock15Total !== null ? C.blue : C.sub }}>{stock15Total !== null ? `${fmt(stock15Total)} L` : "— (densité/température manquantes sur au moins une cuve)"}</span>
              </div>
            </div>
          )}

          <button className="somip-btn somip-btn-primary" style={{ width: "100%", justifyContent: "center" }} onClick={submit} disabled={!canSubmit}>
            {editingId ? <Check size={15} /> : <Plus size={15} />} {editingId ? "Enregistrer les modifications" : "Enregistrer l'inventaire officiel"}
          </button>
        </div>
      )}

      <div className="somip-panel" style={{ flex: "2 1 560px", padding: 18 }}>
        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 14, flexWrap: "wrap", gap: 8 }}>
          <h3 style={{ margin: 0, fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><History size={15} color={C.blue} />Historique — Inventaires officiels</h3>
          <select className="somip-select" style={{ width: 200 }} value={filterSite} onChange={(e) => setFilterSite(e.target.value)}>
            <option value="all">Tous les sites</option>
            {fixedSites.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
          </select>
        </div>
        <div style={{ overflowX: "auto" }}>
          <table className="somip-table">
            <thead>
              <tr>
                <th>Date</th><th>Site</th><th>Produit</th><th>Type</th><th>Inventoriste</th><th>Opérateur</th>
                <th style={{ textAlign: "right" }}>Stock ambiant</th><th style={{ textAlign: "right" }}>15°C / kg</th><th>Signatures</th><th></th>{canManage && <th></th>}
              </tr>
            </thead>
            <tbody>
              {list.length === 0 && <EmptyRow colSpan={canManage ? 11 : 10} text="Aucun inventaire officiel enregistré." />}
              {list.map((inv) => (
                <tr key={inv.id}>
                  <td className="somip-mono">{inv.date}</td>
                  <td>{sites.find((s) => s.id === inv.siteId)?.name}</td>
                  <td style={{ color: C.sub }}>{inv.produit === "gasoil" || !inv.produit ? "Gasoil" : lubLabel(inv.siteId, inv.produit, productStocks)}</td>
                  <td><Badge color={inv.type === "inopine" ? C.orange : C.blue}>{TYPE_INVENTAIRE_LABELS[inv.type]}</Badge></td>
                  <td style={{ color: C.sub }}>{inv.inventoriste || "—"}</td>
                  <td style={{ color: C.sub }}>{inv.operateur || "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>
                    {fmt(inv.stockAmbiant)} L
                    {(() => { const extra = (inv.cuves || []).reduce((a, cv) => a + (cv.autresContenus || []).reduce((b, x) => b + (Number(x.stockAmbiant) || 0), 0), 0); return extra > 0 ? <span style={{ display: "block", fontSize: 10.5, fontWeight: 600, color: C.sub }}>+ {fmt(extra)} L autre produit</span> : null; })()}
                  </td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700, color: inv.stock15 !== undefined ? C.blue : C.sub }}>
                    {inv.produit && inv.produit !== "gasoil"
                      ? (() => { const d = LUBRICANTS.find((l) => l.id === inv.produit)?.densite; return d ? `${fmt(inv.stockAmbiant * d)} kg` : "—"; })()
                      : (inv.stock15 !== undefined ? `${fmt(inv.stock15)} L` : "—")}
                  </td>
                  <td>
                    <button className="somip-btn somip-btn-ghost" style={{ fontSize: 11.5, padding: "4px 8px" }} onClick={() => setSigningId(signingId === inv.id ? null : inv.id)}>
                      <Pencil size={12} /> {inventaireSignatureSlots(inv).filter((s) => s.url).length}/2
                    </button>
                  </td>
                  <td>
                    <div style={{ display: "flex", gap: 6, flexWrap: "wrap" }}>
                      <button className="somip-btn somip-btn-ghost" style={{ fontSize: 11.5, padding: "4px 8px" }} onClick={() => exportInventaireOfficielToPdf(inv, sites.find((s) => s.id === inv.siteId), productStocks)}>
                        <Download size={12} /> PDF
                      </button>
                      {lubGroupFor(inv) && (
                        <button className="somip-btn somip-btn-secondary" style={{ fontSize: 11.5, padding: "4px 8px" }} onClick={() => exportInventaireOfficielLubCombinedPdf(lubGroupFor(inv), sites.find((s) => s.id === inv.siteId), productStocks)} title={`Combine les ${lubGroupFor(inv).length} lubrifiants de ce site, cette date et ce type en un seul PDF`}>
                          <Download size={12} /> PDF combiné ({lubGroupFor(inv).length})
                        </button>
                      )}
                    </div>
                  </td>
                  {canManage && (
                    <td style={{ textAlign: "right" }}>
                      <div style={{ display: "flex", gap: 4, justifyContent: "flex-end" }}>
                        <button title="Modifier (corriger une erreur de saisie)" onClick={() => startEdit(inv)} style={{ border: "none", background: "none", cursor: "pointer", padding: 5 }}><Pencil size={14} color={C.sub} /></button>
                        <ConfirmIconButton onConfirm={() => deleteInventaireOfficiel(inv)} />
                      </div>
                    </td>
                  )}
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        {signingId && (() => {
          const inv = list.find((i) => i.id === signingId);
          if (!inv) return null;
          const canByRole = { somip: canSignSomip, total: canSignTotal };
          const slots = inventaireSignatureSlots(inv).map((s) => ({ ...s, can: canByRole[s.role] }));
          return (
            <div className="somip-panel" style={{ marginTop: 14, padding: 14, background: C.bg }}>
              <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 12 }}>
                <p style={{ margin: 0, fontSize: 12.5, fontWeight: 700, color: C.ink }}>
                  Signatures — {sites.find((s) => s.id === inv.siteId)?.name} — {inv.date}
                </p>
                <button onClick={() => { setSigningId(null); setSigningRole(null); }} style={{ border: "none", background: "none", cursor: "pointer" }}><X size={16} color={C.sub} /></button>
              </div>
              <div style={{ display: "flex", gap: 12, flexWrap: "wrap" }}>
                {slots.map((slot) => (
                  <div key={slot.role} style={{ flex: "1 1 220px", border: `1px solid ${C.border}`, borderRadius: 8, padding: 10, background: "#fff" }}>
                    <p style={{ margin: "0 0 8px", fontSize: 12, fontWeight: 700, color: C.ink }}>{slot.label}</p>
                    {slot.url ? (
                      <>
                        <img src={slot.url} alt="" style={{ maxWidth: "100%", height: 60, objectFit: "contain", border: `1px solid ${C.border}`, borderRadius: 6, background: "#fff" }} />
                        {slot.by && <p style={{ margin: "6px 0 0", fontSize: 11, color: "#4B5E73" }}>{slot.by}</p>}
                      </>
                    ) : slot.can && signingRole === slot.role ? (
                      <>
                        <input className="somip-input" value={signName} onChange={(e) => setSignName(e.target.value)} placeholder="Nom du signataire (à écrire)" style={{ marginBottom: 8 }} data-testid="sign-name" />
                        <SignaturePad
                          onSave={(dataUrl) => { signInventaireOfficiel(inv, slot.role, dataUrl, signName); setSigningRole(null); setSignName(""); }}
                          onCancel={() => setSigningRole(null)}
                        />
                      </>
                    ) : slot.can ? (
                      <button className="somip-btn somip-btn-primary" style={{ fontSize: 12 }} onClick={() => setSigningRole(slot.role)}>Signer</button>
                    ) : (
                      <p style={{ margin: 0, fontSize: 11, color: C.sub }}>Non signé</p>
                    )}
                  </div>
                ))}
              </div>
            </div>
          );
        })()}
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Correction 15°C — calculateur autonome                               */
/* ------------------------------------------------------------------ */
function VcfView() {
  const [volumeAmbiant, setVolumeAmbiant] = useState("");
  const [tempC, setTempC] = useState("");
  const [densite, setDensite] = useState("");

  const result = correctVolumeTo15({
    volumeAmbiant: Number(volumeAmbiant) || 0,
    tempC: tempC === "" ? NaN : Number(tempC),
    densiteObservee: Number(densite) || 0,
  });
  const ecartVolume = result ? result.volume15 - Number(volumeAmbiant) : null;

  return (
    <div className="somip-fade" style={{ display: "flex", gap: 18, alignItems: "flex-start", flexWrap: "wrap" }}>
      <div className="somip-panel" style={{ flex: "1 1 320px", padding: 18 }}>
        <h3 style={{ margin: "0 0 4px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><Thermometer size={15} color={C.blue} />Volume ambiant → Température → Densité → Volume à 15°C</h3>
        <p style={{ margin: "0 0 16px", fontSize: 12.5, color: C.sub }}>
          Formule ASTM D1250 / API MPMS Chapitre 11.1 (Tables 53B/54B, produits pétroliers généralisés) — plage valide {VCF_MIN_DENSITY} à {VCF_MAX_DENSITY} kg/m³.
          {" "}Pour une densité de {GESTOCK_VCF_DENS_MIN} à {GESTOCK_VCF_DENS_MAX} kg/m³ et une température de {GESTOCK_VCF_TEMP_MIN} à {GESTOCK_VCF_TEMP_MAX} °C, le coefficient suit la convention GESTOCK (densité arrondie à l'unité, température au quart de degré, 4 décimales) : mêmes volumes à 15 °C que dans GESTOCK.
        </p>
        <Field label="Volume à température ambiante (L)">
          <input type="number" className="somip-input" value={volumeAmbiant} onChange={(e) => setVolumeAmbiant(e.target.value)} placeholder="Ex : 10000" />
        </Field>
        <Field label="Température observée (°C)">
          <input type="number" step="0.1" className="somip-input" value={tempC} onChange={(e) => setTempC(e.target.value)} placeholder="Ex : 29.4" />
        </Field>
        <Field label="Densité observée à cette température (kg/m³)">
          <input type="number" step="0.1" className="somip-input" value={densite} onChange={(e) => setDensite(e.target.value)} placeholder="Ex : 845" />
        </Field>

        {volumeAmbiant !== "" && tempC !== "" && densite !== "" && !result && (
          <p style={{ fontSize: 12.5, color: C.warning, margin: "4px 0 0" }}>
            Vérifiez les valeurs saisies (densité hors plage {VCF_MIN_DENSITY}–{VCF_MAX_DENSITY} kg/m³, ou champ manquant).
          </p>
        )}
      </div>

      <div className="somip-panel" style={{ flex: "1 1 320px", padding: 18 }}>
        <h3 style={{ margin: "0 0 14px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><Check size={15} color={C.blue} />Résultat</h3>
        {!result ? (
          <p style={{ fontSize: 13, color: C.sub }}>Renseignez le volume, la température et la densité pour lancer le calcul.</p>
        ) : (
          <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
            <div style={{ display: "flex", justifyContent: "space-between", fontSize: 13 }}>
              <span style={{ color: C.sub }}>Densité ramenée à 15°C</span>
              <span className="somip-mono" style={{ fontWeight: 600 }}>{result.densite15.toFixed(2)} kg/m³</span>
            </div>
            <div style={{ display: "flex", justifyContent: "space-between", fontSize: 13 }}>
              <span style={{ color: C.sub }}>Coefficient ALPHA</span>
              <span className="somip-mono" style={{ fontWeight: 600 }}>{result.alpha.toFixed(7)}</span>
            </div>
            <div style={{ display: "flex", justifyContent: "space-between", fontSize: 13 }}>
              <span style={{ color: C.sub }}>Facteur de correction (VCF)</span>
              <span className="somip-mono" style={{ fontWeight: 600 }}>{result.vcf.toFixed(5)}</span>
            </div>
            <div style={{ height: 1, background: C.border }} />
            <div style={{ display: "flex", justifyContent: "space-between", fontSize: 15 }}>
              <span style={{ fontWeight: 600 }}>Volume corrigé à 15°C</span>
              <span className="somip-mono" style={{ fontWeight: 700, color: C.blue, fontSize: 17 }}>{fmt(result.volume15)} L</span>
            </div>
            <div style={{ display: "flex", justifyContent: "space-between", fontSize: 12.5 }}>
              <span style={{ color: C.sub }}>Écart vs volume ambiant</span>
              <span className="somip-mono" style={{ fontWeight: 600, color: ecartVolume >= 0 ? C.success : C.danger }}>{ecartVolume >= 0 ? "+" : ""}{fmt(ecartVolume)} L</span>
            </div>
            <p style={{ margin: "6px 0 0", fontSize: 11, color: C.sub }}>
              Ce calculateur est indépendant du registre des mouvements. Pour rattacher une correction 15°C à une réception ou un inventaire précis, renseigne les champs "Correction à 15°C" disponibles dans ces formulaires.
            </p>
          </div>
        )}
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Rapports                                                              */
/* ------------------------------------------------------------------ */
/* ------------------------------------------------------------------ */
/* Contenu des rapports — partagé par la page Rapports et par les pages  */
/* du menu « Documents & suivis » : un seul endroit, donc exactement le   */
/* même contenu, les mêmes filtres et les mêmes exports partout.          */
/* ------------------------------------------------------------------ */
function renderReportTab(tab, ctx) {
  const { petroMovements, sites, movements, inventaires, productStocks, truckAssignments, canManage, isSiteRestricted, assignedSiteIds, editMovementTempDensite, bilanPresentations, bilanPresStatus, saveBilanPresentation, objectifFreinte, presenterName, appendAudit, flash, addMovement, deleteMovement, updateTransfert } = ctx;
  // Déjà filtré en amont (la page Rapports est ouverte à tous sauf les comptes TotalEnergies,
  // et "Documents & suivis" a son propre contrôle par page) — cette barrière ne doit donc pas
  // exclure en plus un compte Lecture seule sans site attribué, qui doit tout voir comme un
  // Superviseur, simplement sans pouvoir écrire.
  const canSee = true;
  switch (tab) {
    case "synthese_mensuelle_site": return <MonthlySiteLedgerReport sites={sites} movements={movements} inventaires={inventaires} assignedSiteIds={assignedSiteIds} />;
    case "synthese_mensuelle_lub": return <LubricantMonthlyLedgerReport sites={sites} movements={movements} inventaires={inventaires} productStocks={productStocks} assignedSiteIds={assignedSiteIds} />;
    case "synthese_station_jour": return <StationDailyLedgerReport sites={sites} movements={movements} inventaires={inventaires} truckAssignments={truckAssignments} assignedSiteIds={assignedSiteIds} />;
    case "exposition": return canManage ? <ExposureReport sites={sites} movements={movements} inventaires={inventaires} truckAssignments={truckAssignments} productStocks={productStocks} /> : null;
    case "exposition_comilog": return canManage ? <ExpositionComilogReport sites={sites} movements={movements} inventaires={inventaires} truckAssignments={truckAssignments} productStocks={productStocks} /> : null;
    case "bons": return canSee ? <DeliveryNotesReport sites={sites} movements={movements} assignedSiteIds={assignedSiteIds} canManage={canManage} editMovementTempDensite={editMovementTempDensite} /> : null;
    case "bilansap": return canSee ? <BilansMatieresSap petroMovements={petroMovements} sites={sites} movements={movements} canManage={canManage} canEdit={!!(canManage || isSiteRestricted)} assignedSiteIds={assignedSiteIds} userName={presenterName} appendAudit={appendAudit} flash={flash}
      exportToExcel={exportToExcel} exportToPdf={exportToPdf} PresentationPanel={BilanPresentationPanel} bilanPresentations={bilanPresentations} bilanPresStatus={bilanPresStatus} saveBilanPresentation={saveBilanPresentation} objectifFreinte={objectifFreinte} addMovement={addMovement} deleteMovement={deleteMovement} updateTransfert={updateTransfert} /> : null;
    case "ecart_mensuel": return canSee ? <EcartMensuelReport sites={sites} movements={movements} inventaires={inventaires} assignedSiteIds={assignedSiteIds} /> : null;
    case "synthese_reseau_freinte": return canSee ? <SyntheseReseauFreinte petroMovements={petroMovements} sites={sites} movements={movements} assignedSiteIds={assignedSiteIds} objectifFreinte={objectifFreinte} /> : null;
    case "transferts_site_recap": return canSee ? <SiteTransfersRecap sites={sites} movements={movements} assignedSiteIds={assignedSiteIds} /> : null;
    case "transferts": return canSee ? <TransfersReport sites={sites} movements={movements} truckAssignments={truckAssignments} /> : null;
    case "transferts_camions": return canSee ? <TruckTransfersReport sites={sites} movements={movements} /> : null;
    case "retours_chargements": return canSee ? <RetoursChargementsReport sites={sites} movements={movements} assignedSiteIds={assignedSiteIds} /> : null;
    default: return null;
  }
}

/* Pages du menu « Documents & suivis » : une page par entrée, qui reprend le contenu de
   l'ancien onglet correspondant de Rapports. `allowed` reprend exactement les droits qui
   s'appliquaient à cet onglet (Superviseur, ou opérateur/chauffeur limité à ses sites ;
   Lubrifiants restait ouvert à tous les profils ayant accès à Rapports). */
const DOC_PAGES = {
  doc_expositions: {
    label: "Expositions", icon: FileBarChart, allowed: ({ canManage }) => canManage,
    tabs: [{ id: "exposition", label: "Exposition" }, { id: "exposition_comilog", label: "Suivi Stocks Comilog" }],
  },
  doc_bons: {
    label: "Bons de livraison", icon: ClipboardList, allowed: () => true,
    tabs: [{ id: "bons", label: "Bons de livraison" }],
  },
  doc_transferts: {
    label: "Transferts", icon: Truck, allowed: ({ canManage, isSiteRestricted }) => canManage || isSiteRestricted,
    tabs: [{ id: "transferts_site_recap", label: "Récapitulatif site → site" }, { id: "transferts", label: "Transferts entre sites" }, { id: "transferts_camions", label: "Transferts entre camions" }, { id: "retours_chargements", label: "Retours cuve & Chargements" }],
  },
  doc_bilan_sap: {
    label: "Bilan matières", icon: Factory, allowed: ({ canManage, isSiteRestricted }) => canManage || isSiteRestricted,
    tabs: [{ id: "bilansap", label: "Bilan matières" }, { id: "synthese_reseau_freinte", label: "Synthèse réseau — freinte" }],
  },
  doc_lubrifiants: {
    label: "Lubrifiants", icon: Fuel, allowed: () => true,
    tabs: [{ id: "synthese_mensuelle_lub", label: "Lubrifiants" }],
  },
};

function DocumentsPage({ page, ...ctx }) {
  const cfg = DOC_PAGES[page];
  const [tab, setTab] = useState(cfg?.tabs[0]?.id);
  if (!cfg || !cfg.allowed(ctx)) {
    return (
      <div className="somip-fade somip-panel" style={{ padding: 22 }}>
        <p style={{ margin: 0, fontSize: 13, color: C.sub }}>Tu n'as pas accès à cette page avec ton profil actuel.</p>
      </div>
    );
  }
  return (
    <div className="somip-fade">
      {cfg.tabs.length > 1 && (
        <div className="somip-no-print" style={{ display: "flex", gap: 6, marginBottom: 18, flexWrap: "wrap", paddingLeft: 4, borderLeft: `3px solid ${C.border}` }}>
          {cfg.tabs.map((t) => (
            <button key={t.id} className={`somip-tab ${tab === t.id ? "active" : ""}`} style={{ fontSize: 12.5, padding: "6px 12px" }} onClick={() => setTab(t.id)}>{t.label}</button>
          ))}
        </div>
      )}
      {renderReportTab(tab, ctx)}
    </div>
  );
}

function ReportsView({ sites, movements, inventaires, productStocks, truckAssignments, settings, stockOf, canManage, isSiteRestricted, assignedSiteIds }) {
  const CATEGORIES = [
    { id: "synthese_mois", label: "Synthèse journalière du mois", icon: TrendingUp, show: true, tabs: [
        { id: "synthese_mensuelle_site", label: "Gasoil" },
        { id: "synthese_station_jour", label: "Station + camion" },
      ] },
    { id: "ecart_cat", label: "Gain/Perte du mois", icon: TrendingDown, show: canManage || isSiteRestricted, tabs: [
        { id: "ecart_mensuel", label: "Gain/Perte du mois" },
      ] },
  ].filter((c) => c.show);

  const [category, setCategory] = useState(CATEGORIES[0]?.id || "synthese_mois");
  const activeCategory = CATEGORIES.find((c) => c.id === category) || CATEGORIES[0];
  const [tab, setTab] = useState(activeCategory?.tabs[0]?.id || "synthese_mensuelle_site");

  useEffect(() => {
    if (!CATEGORIES.some((c) => c.id === category)) { setCategory(CATEGORIES[0]?.id); setTab(CATEGORIES[0]?.tabs[0]?.id); }
  }, [canManage, isSiteRestricted]); // eslint-disable-line react-hooks/exhaustive-deps

  const selectCategory = (catId) => {
    setCategory(catId);
    const cat = CATEGORIES.find((c) => c.id === catId);
    setTab(cat?.tabs[0]?.id);
  };

  return (
    <div className="somip-fade">
      <div className="somip-no-print" style={{ display: "flex", gap: 8, marginBottom: 10, flexWrap: "wrap" }}>
        {CATEGORIES.map((c) => (
          <button key={c.id} className={`somip-tab ${category === c.id ? "active" : ""}`} style={{ display: "inline-flex", alignItems: "center", gap: 6 }} onClick={() => selectCategory(c.id)}><c.icon size={13} />{c.label}</button>
        ))}
      </div>
      {activeCategory && activeCategory.tabs.length > 1 && (
        <div className="somip-no-print" style={{ display: "flex", gap: 6, marginBottom: 18, flexWrap: "wrap", paddingLeft: 4, borderLeft: `3px solid ${C.border}` }}>
          {activeCategory.tabs.map((t) => (
            <button key={t.id} className={`somip-tab ${tab === t.id ? "active" : ""}`} style={{ fontSize: 12.5, padding: "6px 12px" }} onClick={() => setTab(t.id)}>{t.label}</button>
          ))}
        </div>
      )}
      {activeCategory && activeCategory.tabs.length === 1 && <div style={{ marginBottom: 4 }} />}
      {renderReportTab(tab, { sites, movements, inventaires, productStocks, truckAssignments, canManage, isSiteRestricted, assignedSiteIds })}
    </div>
  );
}

/* ---- Synthèse journalière du mois, par site (esprit Excel : une ligne par jour) ---- */
function MonthlySiteLedgerReport({ sites, movements, inventaires, assignedSiteIds }) {
  const selectableSites = assignedSiteIds?.length ? sites.filter((s) => assignedSiteIds.includes(s.id)) : sites;
  const [siteId, setSiteId] = useState(selectableSites[0]?.id || "");
  const [month, setMonth] = useState(currentMonth());
  const site = sites.find((s) => s.id === siteId);
  const isTruck = !!site?.isMobile;
  const isLubSite = site ? LUBRICANT_SITE_IDS.includes(site.id) : false;
  const bounds = monthBounds(month);

  const days = [];
  if (site) {
    let cur = new Date(bounds.start);
    const end = new Date(bounds.end);
    while (cur <= end) {
      const d = `${cur.getFullYear()}-${pad2(cur.getMonth() + 1)}-${pad2(cur.getDate())}`;
      const stockDebut = stockBeforeDate(site, movements, d, inventaires);
      const dayMovs = movements.filter((m) => m.siteId === site.id && (m.product || "gasoil") === "gasoil" && m.date === d);
      const reception = sumQty(dayMovs, ["reception"]);
      const ventesRaw = sumQty(dayMovs, ["sortie"]); // flux total mesuré au compteur (camion : vente + retour cuve confondus)
      const chargementLaitiers = isTruck ? 0 : sumQty(dayMovs, ["sortie_camion"]);
      const retourCamions = isTruck ? 0 : sumQty(dayMovs, ["retour_camion"]);
      const retourCuve = isTruck ? sumQty(dayMovs, ["retour_cuve_camion"]) : 0;
      const ventes = isTruck ? Math.max(0, ventesRaw - retourCuve) : ventesRaw; // affichage : vente terrain nette
      const transfertCamion = isTruck ? sumDelta(dayMovs, ["transfert_camion"]) : 0;
    const stockTheorique = stockDebut + reception + retourCamions - ventesRaw - chargementLaitiers + transfertCamion;
      const indexLabel = indexPairsLabel(dayMovs, ["sortie", "sortie_camion"]);
      const tempDensiteLbl = tempDensiteLabel(dayMovs, ["reception"]);
      const inv = pickLatestInv(inventaires.filter((i) => i.siteId === site.id && (i.product || "gasoil") === "gasoil" && i.date === d));
      const stockJauge = inv ? inv.stockPhysique : null;
      days.push({ date: d, stockDebut, reception, ventes, chargementLaitiers, retourCuve, transfertCamion, indexLabel, tempDensiteLbl, stockTheorique, stockJauge, ecart: stockJauge !== null ? stockJauge - stockTheorique : null });
      cur.setDate(cur.getDate() + 1);
    }
  }

  const totalReception = days.reduce((a, d) => a + d.reception, 0);
  const totalVentes = days.reduce((a, d) => a + d.ventes, 0);
  const totalChargementLaitiers = days.reduce((a, d) => a + d.chargementLaitiers, 0);
  const totalRetourCuve = days.reduce((a, d) => a + d.retourCuve, 0);
  const daysWithJauge = days.filter((d) => d.stockJauge !== null);
  const lastDayWithJauge = daysWithJauge.length ? daysWithJauge[daysWithJauge.length - 1] : null;
  const firstDay = days[0] || null;
  const lastDay = days[days.length - 1] || null;
  const ecartCumule = daysWithJauge.reduce((a, d) => a + (d.ecart || 0), 0);
  const joursEnPerte = days.filter((d) => d.ecart !== null && d.ecart < 0).length;
  const joursEnGain = days.filter((d) => d.ecart !== null && d.ecart > 0).length;

  const receptionLabel = isTruck ? "Chargement" : "Réception";
  const ventesLabel = isTruck ? "Sortie Fiche Terrain" : "Ventes";

  const doExcel = () => exportToExcel(`SOMIP_Synthese_${site?.code || ""}_${month}.xlsx`, [{
    name: "Synthèse", rows: days.map((d) => ({
      Date: d.date, "Stock début (L)": Math.round(d.stockDebut), [`${receptionLabel} (L)`]: Math.round(d.reception), [`${ventesLabel} (L)`]: Math.round(d.ventes),
      ...(isLubSite ? { "Chargement laitiers (L)": Math.round(d.chargementLaitiers) } : {}),
      ...(isTruck ? { "Retour Cuve (L)": Math.round(d.retourCuve), "Transfert camion (± L)": Math.round(d.transfertCamion) } : {}),
      "Index (compteurs)": d.indexLabel || "", "Temp./Densité (réception)": d.tempDensiteLbl || "",
      "Stock théorique (L)": Math.round(d.stockTheorique), "Stock jauge (L)": d.stockJauge !== null ? Math.round(d.stockJauge) : "",
      "Gain/Perte (L)": d.ecart !== null ? Math.round(d.ecart) : "",
    })),
  }]);

  const doPdf = () => exportToPdf({
    filename: `SOMIP_Synthese_${site?.code || ""}_${month}.pdf`,
    title: `Synthèse journalière — ${site?.name || ""}`,
    period: `Mois de ${bounds.start} au ${bounds.end}`,
    columns: [
      "Date", "Stock début", receptionLabel, ventesLabel,
      ...(isLubSite ? ["Chargement laitiers"] : []), ...(isTruck ? ["Retour Cuve", "Transfert camion"] : []),
      "Index (compteurs)", "Temp./Densité", "Stock théorique", "Stock jauge", "Gain/Perte",
    ],
    rows: days.map((d) => [
      d.date, `${fmt(d.stockDebut)} L`, d.reception ? `+${fmt(d.reception)} L` : "—", d.ventes ? `${fmt(d.ventes)} L` : "—",
      ...(isLubSite ? [d.chargementLaitiers ? `${fmt(d.chargementLaitiers)} L` : "—"] : []),
      ...(isTruck ? [d.retourCuve ? `−${fmt(d.retourCuve)} L` : "—", d.transfertCamion ? `${d.transfertCamion > 0 ? "+" : "−"}${fmt(Math.abs(d.transfertCamion))} L` : "—"] : []),
      d.indexLabel || "—",
      d.tempDensiteLbl || "—",
      `${fmt(d.stockTheorique)} L`, d.stockJauge !== null ? `${fmt(d.stockJauge)} L` : "—",
      d.ecart !== null ? `${d.ecart >= 0 ? "+" : ""}${fmt(d.ecart)} L` : "—",
    ]),
  });

  return (
    <div>
      <div className="somip-no-print" style={{ marginBottom: 14, display: "flex", gap: 12, flexWrap: "wrap" }}>
        <Field label="Site">
          <select className="somip-select" style={{ maxWidth: 260 }} value={siteId} onChange={(e) => setSiteId(e.target.value)}>
            {selectableSites.map((s) => <option key={s.id} value={s.id}>{s.name}{s.isMobile ? " (camion)" : ""}</option>)}
          </select>
        </Field>
        <Field label="Mois"><input type="month" className="somip-input" style={{ maxWidth: 200 }} value={month} onChange={(e) => setMonth(e.target.value)} /></Field>
      </div>

      {site && (
        <div className="somip-panel" style={{ padding: 18, marginBottom: 16 }}>
          <h4 style={{ margin: "0 0 12px", fontSize: 13 }}>Cumul du mois — {site.name}</h4>
          <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
            <MiniStat label="Stock début (1er jour)" value={firstDay ? `${fmt(firstDay.stockDebut)} L` : "—"} />
            <MiniStat label={`Total ${receptionLabel}`} value={`+${fmt(totalReception)} L`} color={C.success} />
            <MiniStat label={`Total ${ventesLabel}`} value={`${fmt(totalVentes)} L`} />
            {isLubSite && <MiniStat label="Total Chargement laitiers" value={`${fmt(totalChargementLaitiers)} L`} color={C.orange} />}
            {isTruck && <MiniStat label="Total Retour Cuve" value={`${fmt(totalRetourCuve)} L`} />}
            <MiniStat label="Stock théorique (dernier jour)" value={lastDay ? `${fmt(lastDay.stockTheorique)} L` : "—"} bold />
            <MiniStat label="Stock jauge (dernière mesure)" value={lastDayWithJauge ? `${fmt(lastDayWithJauge.stockJauge)} L (${lastDayWithJauge.date})` : "—"} bold />
            <MiniStat label="Gain/Perte cumulé" value={daysWithJauge.length ? `${ecartCumule >= 0 ? "+" : ""}${fmt(ecartCumule)} L` : "—"} color={ecartCumule < 0 ? C.danger : ecartCumule > 0 ? C.success : undefined} />
            <MiniStat label="Jours en perte / en gain" value={`${joursEnPerte} / ${joursEnGain}`} />
          </div>
        </div>
      )}

      <div className="somip-print-area somip-panel" style={{ padding: 18 }}>
        <ReportHeader title={`Synthèse journalière — ${site?.name || ""}`} period={`Mois de ${bounds.start} au ${bounds.end}`} />
        <ReportToolbar onExcel={doExcel} onPdf={doPdf} onPrint={() => window.print()} />
        <div style={{ overflowX: "auto" }}>
          <table className="somip-table">
            <thead>
              <tr>
                <th>Date</th><th style={{ textAlign: "right" }}>Stock début</th>
                <th style={{ textAlign: "right" }}>{receptionLabel}</th><th style={{ textAlign: "right" }}>{ventesLabel}</th>
                {isLubSite && <th style={{ textAlign: "right" }}>Chargement laitiers</th>}
                {isTruck && <th style={{ textAlign: "right" }}>Retour Cuve</th>}
{isTruck && <th style={{ textAlign: "right" }}>Transfert camion</th>}
                <th>Index (compteurs)</th>
                <th>Temp./Densité</th>
                <th style={{ textAlign: "right" }}>Stock théorique</th><th style={{ textAlign: "right" }}>Stock jauge</th>
                <th style={{ textAlign: "right" }}>Gain/Perte</th>
              </tr>
            </thead>
            <tbody>
              {days.length === 0 && <EmptyRow colSpan={isTruck ? 10 : isLubSite ? 9 : 8} text="Sélectionne un site." />}
              {days.map((d) => (
                <tr key={d.date}>
                  <td className="somip-mono" style={{ fontWeight: 600 }}>{d.date}</td>
                  <td className="somip-mono" style={{ textAlign: "right" }}>{fmt(d.stockDebut)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: d.reception ? C.success : C.sub }}>{d.reception ? `+${fmt(d.reception)} L` : "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: d.ventes ? C.ink : C.sub, fontWeight: d.ventes ? 600 : 400 }}>{d.ventes ? `${fmt(d.ventes)} L` : "—"}</td>
                  {isLubSite && <td className="somip-mono" style={{ textAlign: "right", color: d.chargementLaitiers ? C.orange : C.sub, fontWeight: d.chargementLaitiers ? 600 : 400 }}>{d.chargementLaitiers ? `${fmt(d.chargementLaitiers)} L` : "—"}</td>}
                  {isTruck && <td className="somip-mono" style={{ textAlign: "right", color: d.retourCuve ? C.danger : C.sub }}>{d.retourCuve ? `−${fmt(d.retourCuve)} L` : "—"}</td>}
{isTruck && <td className="somip-mono" data-testid={`ledger-transfert-${d.date}`} style={{ textAlign: "right", color: d.transfertCamion ? C.blue : C.sub, fontWeight: d.transfertCamion ? 600 : 400 }}>{d.transfertCamion ? `${d.transfertCamion > 0 ? "+" : "−"}${fmt(Math.abs(d.transfertCamion))} L` : "—"}</td>}
                  <td className="somip-mono" style={{ fontSize: 12, color: C.sub }}>{d.indexLabel || "—"}</td>
                  <td style={{ fontSize: 12, color: C.sub }}>{d.tempDensiteLbl || "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(d.stockTheorique)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{d.stockJauge !== null ? `${fmt(d.stockJauge)} L` : "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 600, color: d.ecart === null ? C.sub : d.ecart < 0 ? C.danger : d.ecart > 0 ? C.success : C.sub }}>
                    {d.ecart !== null ? `${d.ecart >= 0 ? "+" : ""}${fmt(d.ecart)} L` : "—"}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <p style={{ marginTop: 14, fontSize: 11, color: C.sub }}>
          {isTruck
            ? "Stock théorique = Stock début + Chargement − Sortie Fiche Terrain ± Transfert entre camions (calcul pur ; le Retour Cuve est déjà inclus dans la Sortie du compteur). Stock jauge = dernière mesure physique saisie ce jour-là. Gain/Perte = Stock jauge − Stock théorique."
            : isLubSite
            ? "Stock théorique = Stock début + Réception − Ventes − Chargement laitiers (calcul pur). Le Chargement laitiers crée automatiquement le Chargement correspondant côté camion. Stock jauge = dernière mesure physique saisie ce jour-là. Gain/Perte = Stock jauge − Stock théorique."
            : "Stock théorique = Stock début + Réception − Ventes (calcul pur). Stock jauge = dernière mesure physique saisie ce jour-là. Gain/Perte = Stock jauge − Stock théorique."}
        </p>
      </div>
    </div>
  );
}

/* ---- Rapport journalier ---- */
function DailyReport({ sites, movements, inventaires }) {
  const [date, setDate] = useState(todayStr());
  const rows = sites.map((s) => {
    const stockDebut = stockBeforeDate(s, movements, date, inventaires);
    const dayMovs = movements.filter((m) => m.siteId === s.id && (m.product || "gasoil") === "gasoil" && m.date === date);
    const receptions = sumQty(dayMovs, ["reception"]);
    const retours = sumQty(dayMovs, ["retour_camion"]);
    const sorties = sumQty(dayMovs, ["sortie", "sortie_camion"]);
    const ajustement = dayMovs.filter((m) => m.type === "ajustement").reduce((a, m) => a + m.delta, 0);
    const stockFin = stockDebut + receptions + retours - sorties + ajustement;
    const inv = pickLatestInv(inventaires.filter((i) => i.siteId === s.id && (i.product || "gasoil") === "gasoil" && i.date === date));
    return { site: s, stockDebut, receptions, retours, sorties, ajustement, stockFin, inv };
  });
  const totals = rows.reduce((a, r) => ({ stockDebut: a.stockDebut + r.stockDebut, receptions: a.receptions + r.receptions, retours: a.retours + r.retours, sorties: a.sorties + r.sorties, stockFin: a.stockFin + r.stockFin }), { stockDebut: 0, receptions: 0, retours: 0, sorties: 0, stockFin: 0 });

  const doExcel = () => exportToExcel(`SOMIP_Rapport_Journalier_${date}.xlsx`, [{
    name: "Journalier", rows: rows.map((r) => ({
      Site: r.site.name, "Stock début (L)": Math.round(r.stockDebut), "Réceptions (L)": Math.round(r.receptions),
      "Retours camions (L)": Math.round(r.retours), "Sorties (L)": Math.round(r.sorties), "Ajustement inventaire (L)": Math.round(r.ajustement), "Stock fin (L)": Math.round(r.stockFin),
      "Inventaire du jour": r.inv ? `${NATURE_META[r.inv.nature].label} ${r.inv.ecart >= 0 ? "+" : ""}${Math.round(r.inv.ecart)} L` : "",
    })),
  }]);

  return (
    <div>
      <div className="somip-no-print" style={{ marginBottom: 14 }}>
        <Field label="Date du rapport"><input type="date" className="somip-input" style={{ maxWidth: 220 }} value={date} onChange={(e) => setDate(e.target.value)} /></Field>
      </div>
      <div className="somip-print-area somip-panel" style={{ padding: 18 }}>
        <ReportHeader title="Rapport journalier de stock" period={`Journée du ${date}`} />
        <ReportToolbar onExcel={doExcel} onPrint={() => window.print()} />
        <div style={{ overflowX: "auto" }}>
          <table className="somip-table">
            <thead><tr><th>Site</th><th style={{ textAlign: "right" }}>Stock début</th><th style={{ textAlign: "right" }}>Réceptions</th><th style={{ textAlign: "right" }}>Retours camions</th><th style={{ textAlign: "right" }}>Sorties</th><th style={{ textAlign: "right" }}>Stock fin</th><th>Inventaire du jour</th></tr></thead>
            <tbody>
              {rows.map((r) => (
                <tr key={r.site.id}>
                  <td style={{ fontWeight: 600 }}>{r.site.name}</td>
                  <td className="somip-mono" style={{ textAlign: "right" }}>{fmt(r.stockDebut)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: C.success }}>{r.receptions ? `+${fmt(r.receptions)} L` : "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: C.success }}>{r.retours ? `+${fmt(r.retours)} L` : "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: r.sorties ? C.ink : C.sub, fontWeight: r.sorties ? 600 : 400 }}>{r.sorties ? `${fmt(r.sorties)} L` : "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(r.stockFin)} L</td>
                  <td>{r.inv ? <Badge color={NATURE_META[r.inv.nature].color}>{NATURE_META[r.inv.nature].label} {r.inv.ecart >= 0 ? "+" : ""}{fmt(r.inv.ecart)} L</Badge> : <span style={{ color: C.sub }}>—</span>}</td>
                </tr>
              ))}
              <tr>
                <td style={{ fontWeight: 700 }}>Total réseau</td>
                <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(totals.stockDebut)} L</td>
                <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700, color: C.success }}>+{fmt(totals.receptions)} L</td>
                <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700, color: C.success }}>+{fmt(totals.retours)} L</td>
                <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(totals.sorties)} L</td>
                <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(totals.stockFin)} L</td>
                <td></td>
              </tr>
            </tbody>
          </table>
        </div>
        <div style={{ marginTop: 20, height: 240 }}>
          <ResponsiveContainer width="100%" height="100%">
            <BarChart data={rows.map((r) => ({ code: r.site.code, Réceptions: r.receptions, "Retours": r.retours, Sorties: r.sorties }))} margin={{ top: 4, right: 8, left: -18, bottom: 0 }}>
              <CartesianGrid strokeDasharray="3 3" stroke={C.borderLight} vertical={false} />
              <XAxis dataKey="code" tick={{ fontSize: 11, fill: C.sub }} axisLine={{ stroke: C.border }} tickLine={false} />
              <YAxis tick={{ fontSize: 11, fill: C.sub }} axisLine={false} tickLine={false} />
              <Tooltip formatter={(v) => `${fmt(v)} L`} contentStyle={{ fontSize: 12, borderRadius: 8, border: `1px solid ${C.border}` }} />
              <Legend wrapperStyle={{ fontSize: 12 }} />
              <Bar dataKey="Réceptions" fill={C.success} radius={[4, 4, 0, 0]} />
              <Bar dataKey="Retours" fill={C.blue} radius={[4, 4, 0, 0]} />
              <Bar dataKey="Sorties" fill={C.danger} radius={[4, 4, 0, 0]} />
            </BarChart>
          </ResponsiveContainer>
        </div>
      </div>
    </div>
  );
}

/* ---- Rapport décadaire ---- */
function DecadeReport({ sites, movements, inventaires }) {
  const [date, setDate] = useState(todayStr());
  const bounds = decadeBounds(date);
  const rows = sites.map((s) => {
    const stockDebut = stockBeforeDate(s, movements, bounds.start, inventaires);
    const rangeMovs = movementsInRange(movements, s.id, bounds.start, bounds.end);
    const receptions = sumQty(rangeMovs, ["reception"]);
    const retours = sumQty(rangeMovs, ["retour_camion"]);
    const sorties = sumQty(rangeMovs, ["sortie", "sortie_camion"]);
    const ajustement = rangeMovs.filter((m) => m.type === "ajustement").reduce((a, m) => a + m.delta, 0);
    const stockFin = stockDebut + receptions + retours - sorties + ajustement;
    const invCount = inventaires.filter((i) => i.siteId === s.id && i.date >= bounds.start && i.date <= bounds.end).length;
    return { site: s, stockDebut, receptions, retours, sorties, stockFin, invCount };
  });

  const doExcel = () => exportToExcel(`SOMIP_Rapport_Decadaire_${bounds.start}_${bounds.end}.xlsx`, [{
    name: "Décadaire", rows: rows.map((r) => ({
      Site: r.site.name, "Stock début (L)": Math.round(r.stockDebut), "Réceptions (L)": Math.round(r.receptions),
      "Retours camions (L)": Math.round(r.retours), "Sorties (L)": Math.round(r.sorties), "Stock fin (L)": Math.round(r.stockFin), "Inventaires réalisés": r.invCount,
    })),
  }]);

  return (
    <div>
      <div className="somip-no-print" style={{ marginBottom: 14 }}>
        <Field label="Date de référence (détermine la décade)"><input type="date" className="somip-input" style={{ maxWidth: 220 }} value={date} onChange={(e) => setDate(e.target.value)} /></Field>
      </div>
      <div className="somip-print-area somip-panel" style={{ padding: 18 }}>
        <ReportHeader title="Rapport décadaire de stock" period={`${bounds.label} de ${bounds.monthLabel} — du ${bounds.start} au ${bounds.end}`} />
        <ReportToolbar onExcel={doExcel} onPrint={() => window.print()} />
        <div style={{ overflowX: "auto" }}>
          <table className="somip-table">
            <thead><tr><th>Site</th><th style={{ textAlign: "right" }}>Stock début décade</th><th style={{ textAlign: "right" }}>Réceptions</th><th style={{ textAlign: "right" }}>Retours camions</th><th style={{ textAlign: "right" }}>Sorties</th><th style={{ textAlign: "right" }}>Stock fin décade</th><th style={{ textAlign: "right" }}>Inventaires</th></tr></thead>
            <tbody>
              {rows.map((r) => (
                <tr key={r.site.id}>
                  <td style={{ fontWeight: 600 }}>{r.site.name}</td>
                  <td className="somip-mono" style={{ textAlign: "right" }}>{fmt(r.stockDebut)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: C.success }}>+{fmt(r.receptions)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: C.success }}>+{fmt(r.retours)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: C.danger }}>−{fmt(r.sorties)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(r.stockFin)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right" }}>{r.invCount}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <div style={{ marginTop: 20, height: 240 }}>
          <ResponsiveContainer width="100%" height="100%">
            <BarChart data={rows.map((r) => ({ code: r.site.code, Réceptions: r.receptions, Retours: r.retours, Sorties: r.sorties }))} margin={{ top: 4, right: 8, left: -18, bottom: 0 }}>
              <CartesianGrid strokeDasharray="3 3" stroke={C.borderLight} vertical={false} />
              <XAxis dataKey="code" tick={{ fontSize: 11, fill: C.sub }} axisLine={{ stroke: C.border }} tickLine={false} />
              <YAxis tick={{ fontSize: 11, fill: C.sub }} axisLine={false} tickLine={false} />
              <Tooltip formatter={(v) => `${fmt(v)} L`} contentStyle={{ fontSize: 12, borderRadius: 8, border: `1px solid ${C.border}` }} />
              <Legend wrapperStyle={{ fontSize: 12 }} />
              <Bar dataKey="Réceptions" fill={C.success} radius={[4, 4, 0, 0]} />
              <Bar dataKey="Retours" fill={C.blue} radius={[4, 4, 0, 0]} />
              <Bar dataKey="Sorties" fill={C.danger} radius={[4, 4, 0, 0]} />
            </BarChart>
          </ResponsiveContainer>
        </div>
      </div>
    </div>
  );
}

/* ---- Rapport mensuel ---- */
function MonthlyReport({ sites, movements, inventaires, settings }) {
  const [month, setMonth] = useState(currentMonth());
  const bounds = monthBounds(month);
  const rows = sites.map((s) => {
    const stockDebut = stockBeforeDate(s, movements, bounds.start, inventaires);
    const rangeMovs = movementsInRange(movements, s.id, bounds.start, bounds.end);
    const receptions = sumQty(rangeMovs, ["reception"]);
    const retours = sumQty(rangeMovs, ["retour_camion"]);
    const sorties = sumQty(rangeMovs, ["sortie", "sortie_camion"]);
    const stockFin = stockThroughDate(s, movements, bounds.end, inventaires);
    const monthInv = inventaires.filter((i) => i.siteId === s.id && i.date >= bounds.start && i.date <= bounds.end);
    const ecartCumule = monthInv.reduce((a, i) => a + i.ecart, 0);
    const pertes = monthInv.filter((i) => i.nature === "perte");
    const tauxMoyen = pertes.length ? pertes.reduce((a, i) => a + i.tauxFreinte, 0) / pertes.length : null;
    return { site: s, stockDebut, receptions, retours, sorties, stockFin, nbInv: monthInv.length, ecartCumule, tauxMoyen };
  });

  const doExcel = () => exportToExcel(`SOMIP_Rapport_Mensuel_${month}.xlsx`, [{
    name: "Mensuel", rows: rows.map((r) => ({
      Site: r.site.name, "Stock début mois (L)": Math.round(r.stockDebut), "Réceptions (L)": Math.round(r.receptions),
      "Retours camions (L)": Math.round(r.retours), "Sorties (L)": Math.round(r.sorties), "Stock fin mois (L)": Math.round(r.stockFin), "Nb inventaires": r.nbInv,
      "Écart cumulé (L)": Math.round(r.ecartCumule), "Taux de freinte moyen (‰)": r.tauxMoyen !== null ? r.tauxMoyen.toFixed(2) : "",
    })),
  }]);

  return (
    <div>
      <div className="somip-no-print" style={{ marginBottom: 14 }}>
        <Field label="Mois du rapport"><input type="month" className="somip-input" style={{ maxWidth: 220 }} value={month} onChange={(e) => setMonth(e.target.value)} /></Field>
      </div>
      <div className="somip-print-area somip-panel" style={{ padding: 18 }}>
        <ReportHeader title="Rapport mensuel de stock" period={`Mois de ${bounds.start} au ${bounds.end}`} />
        <ReportToolbar onExcel={doExcel} onPrint={() => window.print()} />
        <div style={{ overflowX: "auto" }}>
          <table className="somip-table">
            <thead><tr><th>Site</th><th style={{ textAlign: "right" }}>Stock début</th><th style={{ textAlign: "right" }}>Réceptions</th><th style={{ textAlign: "right" }}>Retours camions</th><th style={{ textAlign: "right" }}>Sorties</th><th style={{ textAlign: "right" }}>Stock fin</th><th style={{ textAlign: "right" }}>Nb inv.</th><th style={{ textAlign: "right" }}>Écart cumulé</th><th style={{ textAlign: "right" }}>Freinte moy.</th></tr></thead>
            <tbody>
              {rows.map((r) => (
                <tr key={r.site.id}>
                  <td style={{ fontWeight: 600 }}>{r.site.name}</td>
                  <td className="somip-mono" style={{ textAlign: "right" }}>{fmt(r.stockDebut)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: C.success }}>+{fmt(r.receptions)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: C.success }}>+{fmt(r.retours)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: C.danger }}>−{fmt(r.sorties)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(r.stockFin)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right" }}>{r.nbInv}</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: r.ecartCumule < 0 ? C.danger : r.ecartCumule > 0 ? C.success : C.sub }}>{r.ecartCumule ? `${r.ecartCumule >= 0 ? "+" : ""}${fmt(r.ecartCumule)} L` : "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: r.tauxMoyen !== null && r.tauxMoyen > settings.objectifFreinte ? C.danger : C.sub }}>{r.tauxMoyen !== null ? `${r.tauxMoyen.toFixed(2)} ‰` : "—"}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <div style={{ marginTop: 20, height: 240 }}>
          <ResponsiveContainer width="100%" height="100%">
            <BarChart data={rows.map((r) => ({ code: r.site.code, freinte: r.tauxMoyen || 0 }))} margin={{ top: 4, right: 8, left: -18, bottom: 0 }}>
              <CartesianGrid strokeDasharray="3 3" stroke={C.borderLight} vertical={false} />
              <XAxis dataKey="code" tick={{ fontSize: 11, fill: C.sub }} axisLine={{ stroke: C.border }} tickLine={false} />
              <YAxis tick={{ fontSize: 11, fill: C.sub }} axisLine={false} tickLine={false} />
              <Tooltip formatter={(v) => `${Number(v).toFixed(2)} ‰`} contentStyle={{ fontSize: 12, borderRadius: 8, border: `1px solid ${C.border}` }} />
              <ReferenceLine y={settings.objectifFreinte} stroke={C.warning} strokeDasharray="4 4" label={{ value: `Objectif ${settings.objectifFreinte}‰`, fontSize: 11, fill: C.warning, position: "insideTopRight" }} />
              <Bar dataKey="freinte" radius={[4, 4, 0, 0]}>
                {rows.map((r) => <Cell key={r.site.id} fill={r.tauxMoyen !== null && r.tauxMoyen > settings.objectifFreinte ? C.danger : C.blue} />)}
              </Bar>
            </BarChart>
          </ResponsiveContainer>
        </div>
      </div>
    </div>
  );
}

/* ---- État journalier des stocks (photographie à une date) ---- */
function StockStatementAmbiant({ sites, movements, inventaires }) {
  const [date, setDate] = useState(todayStr());

  const rows = sites.map((s) => {
    const stockDebut = stockBeforeDate(s, movements, date, inventaires);
    const dayMovs = movements.filter((m) => m.siteId === s.id && (m.product || "gasoil") === "gasoil" && m.date === date);
    const daySorties = dayMovs.filter((m) => m.type === "sortie" || m.type === "sortie_camion" || m.type === "retour_camion").sort((a, b) => (a.createdAt || "").localeCompare(b.createdAt || ""));
    const reception = sumQty(dayMovs, ["reception"]);
    const ventes = sumQty(dayMovs, ["sortie"]);
    const chargementsCamions = sumQty(dayMovs, ["sortie_camion"]);
    const retourCamions = sumQty(dayMovs, ["retour_camion"]);
    const sorties = ventes + chargementsCamions;
    const stockTheorique = stockDebut + reception + retourCamions - sorties;
    const sortWithIndex = daySorties.filter((m) => m.indexAvant !== undefined && m.indexApres !== undefined);
    const sortIndexAvant = sortWithIndex.length ? sortWithIndex[0].indexAvant : null;
    const sortIndexApres = sortWithIndex.length ? sortWithIndex[sortWithIndex.length - 1].indexApres : null;
    const inv = pickLatestInv(inventaires.filter((i) => i.siteId === s.id && (i.product || "gasoil") === "gasoil" && i.date === date));
    const stockFin = inv ? inv.stockPhysique : null;
    const ecart = stockFin !== null ? stockFin - stockTheorique : null;
    return { site: s, stockDebut, reception, ventes, chargementsCamions, retourCamions, sortIndexAvant, sortIndexApres, stockTheorique, stockFin, ecart };
  });

  const doExcel = () => exportToExcel(`SOMIP_Etat_Journalier_Ambiant_${date}.xlsx`, [{
    name: "Etat ambiant", rows: rows.map((r) => ({
      Site: r.site.name, "Stock début (L)": Math.round(r.stockDebut), "Réception (L)": Math.round(r.reception),
      "Ventes (L)": Math.round(r.ventes), "Chargement camions (L)": Math.round(r.chargementsCamions), "Retour camions (L)": Math.round(r.retourCamions),
      "Index avant": r.sortIndexAvant ?? "", "Index après": r.sortIndexApres ?? "",
      "Stock théorique (L)": Math.round(r.stockTheorique),
      "Stock fin mesuré - jauge (L)": r.stockFin !== null ? Math.round(r.stockFin) : "",
      "Gain/Perte (L)": r.ecart !== null ? Math.round(r.ecart) : "",
    })),
  }]);

  return (
    <div>
      <div className="somip-no-print" style={{ marginBottom: 14 }}>
        <Field label="Date de l'état journalier"><input type="date" className="somip-input" style={{ maxWidth: 220 }} value={date} onChange={(e) => setDate(e.target.value)} /></Field>
      </div>
      <div className="somip-print-area somip-panel" style={{ padding: 18 }}>
        <ReportHeader title="État journalier des stocks — Base ambiante" period={`Journée du ${date}`} />
        <ReportToolbar onExcel={doExcel} onPrint={() => window.print()} />
        <div style={{ overflowX: "auto" }}>
          <table className="somip-table">
            <thead>
              <tr>
                <th>Site</th><th style={{ textAlign: "right" }}>Stock début</th>
                <th style={{ textAlign: "right" }}>Réception</th>
                <th style={{ textAlign: "right" }}>Ventes</th><th style={{ textAlign: "right" }}>Chargement camions</th>
                <th style={{ textAlign: "right" }}>Retour camions</th>
                <th style={{ textAlign: "right" }}>Index avant</th><th style={{ textAlign: "right" }}>Index après</th>
                <th style={{ textAlign: "right" }}>Stock théorique</th><th style={{ textAlign: "right" }}>Stock fin (jauge)</th>
                <th style={{ textAlign: "right" }}>Gain/Perte</th>
              </tr>
            </thead>
            <tbody>
              {rows.map((r) => (
                <tr key={r.site.id}>
                  <td style={{ fontWeight: 600 }}>{r.site.name} <span style={{ color: C.sub, fontWeight: 500 }}>({r.site.code})</span></td>
                  <td className="somip-mono" style={{ textAlign: "right" }}>{fmt(r.stockDebut)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: r.reception ? C.success : C.sub }}>{r.reception ? `+${fmt(r.reception)} L` : "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: r.ventes ? C.ink : C.sub, fontWeight: r.ventes ? 600 : 400 }}>{r.ventes ? `${fmt(r.ventes)} L` : "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: r.chargementsCamions ? C.orange : C.sub }}>{r.chargementsCamions ? `−${fmt(r.chargementsCamions)} L` : "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: r.retourCamions ? C.success : C.sub }}>{r.retourCamions ? `+${fmt(r.retourCamions)} L` : "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: C.sub }}>{r.sortIndexAvant !== null ? fmt(r.sortIndexAvant) : "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: C.sub }}>{r.sortIndexApres !== null ? fmt(r.sortIndexApres) : "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(r.stockTheorique)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{r.stockFin !== null ? `${fmt(r.stockFin)} L` : "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 600, color: r.ecart === null ? C.sub : r.ecart < 0 ? C.danger : r.ecart > 0 ? C.success : C.sub }}>
                    {r.ecart !== null ? `${r.ecart >= 0 ? "+" : ""}${fmt(r.ecart)} L` : "—"}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <p style={{ marginTop: 14, fontSize: 11, color: C.sub }}>
          Base entièrement en volumes ambiants (aucune correction de température). Stock fin = valeur mesurée à la jauge, saisie lors de la Saisie journalière. Gain/Perte = Stock fin − Stock théorique. N'apparaît que pour les sites où un Stock fin a été saisi ce jour-là.
        </p>
      </div>
    </div>
  );
}

/* ---- Exposition (synthèse consolidée du réseau) ---- */
function decadeBoundsExplicit(monthStr, decadeNum) {
  const [y, m] = monthStr.split("-").map(Number);
  if (decadeNum === 1) return { start: `${monthStr}-01`, end: `${monthStr}-10`, label: "1ère décade (du 1 au 10)" };
  if (decadeNum === 2) return { start: `${monthStr}-11`, end: `${monthStr}-20`, label: "2e décade (du 11 au 20)" };
  const lastDay = new Date(y, m, 0).getDate();
  return { start: `${monthStr}-21`, end: `${monthStr}-${pad2(lastDay)}`, label: `3e décade (du 21 au ${lastDay})` };
}

function ExposureReport({ sites, movements, inventaires, truckAssignments, productStocks }) {
  const [month, setMonth] = useState(currentMonth());
  const [decadeNum, setDecadeNum] = useState(1);
  const bounds = decadeBoundsExplicit(month, decadeNum);
  const fixedSites = sites.filter((s) => !s.isMobile);
  const [selectedSiteIds, setSelectedSiteIds] = useState(fixedSites.map((s) => s.id));
  const toggleSite = (id) => setSelectedSiteIds((prev) => (prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id]));
  const activeSites = fixedSites.filter((s) => selectedSiteIds.includes(s.id));

  const rows = activeSites.map((s) => {
    // Ventes = ventes propres du site (hors chargements laitiers, qui sont un transfert interne,
    // pas une vente) + les ventes des camions qui lui sont rattachés chaque jour de la décade
    // (Sortie Fiche Terrain), en tenant compte des changements d'affectation en cours de période.
    let ventesSite = 0, ventesTrucks = 0;
    let cur = new Date(bounds.start);
    const end = new Date(bounds.end);
    while (cur <= end) {
      const d = `${cur.getFullYear()}-${pad2(cur.getMonth() + 1)}-${pad2(cur.getDate())}`;
      const dayMovsSite = movements.filter((m) => m.siteId === s.id && (m.product || "gasoil") === "gasoil" && m.date === d);
      ventesSite += sumQty(dayMovsSite, ["sortie"]);
      const truckIds = trucksAssignedAt(truckAssignments, s.id, d);
      for (const truckId of truckIds) {
        const dayMovsTruck = movements.filter((m) => m.siteId === truckId && (m.product || "gasoil") === "gasoil" && m.date === d);
        ventesTrucks += sumQty(dayMovsTruck, ["sortie"]) - sumQty(dayMovsTruck, ["retour_cuve_camion"]);
      }
      cur.setDate(cur.getDate() + 1);
    }
    const ventesCumulees = ventesSite + ventesTrucks;
    // Stock en consignation (affichage) : pour Prehomo/Okouma, site + camion(s) rattaché(s) combinés.
    const stockConsignation = combinedStockAtDate(s, sites, movements, inventaires, truckAssignments, bounds.end);
    // La demande d'approvisionnement ne tient compte QUE de la capacité et du dernier stock du
    // site lui-même — jamais des camions (ni leur stock, ni leur capacité).
    const siteInv = pickLatestInv(inventaires.filter((i) => i.siteId === s.id && (i.product || "gasoil") === "gasoil" && i.date <= bounds.end));
    const siteStockOnly = siteInv ? siteInv.stockPhysique : stockThroughDate(s, movements, bounds.end, inventaires);
    const demandeAppro = roundDown5000(s.capacity - siteStockOnly);
    return { site: s, ventesCumulees, stockConsignation, demandeAppro };
  });
  const totalVentes = rows.reduce((a, r) => a + r.ventesCumulees, 0);
  const totalStock = rows.reduce((a, r) => a + r.stockConsignation, 0);
  const totalDemande = rows.reduce((a, r) => a + (r.demandeAppro || 0), 0);

  // Huiles — Prehomo et Okouma uniquement.
  const huilesRows = [];
  for (const siteId of LUBRICANT_SITE_IDS) {
    const s = sites.find((x) => x.id === siteId);
    if (!s || !selectedSiteIds.includes(siteId)) continue;
    for (const lub of LUBRICANTS) {
      const ps = productStocks.find((p) => p.siteId === siteId && p.product === lub.id);
      if (!ps) continue;
      const rangeMovs = movementsInRange(movements, siteId, bounds.start, bounds.end, lub.id);
      const ventes = sumQty(rangeMovs, ["sortie"]);
      const inv = pickLatestInv(inventaires.filter((i) => i.siteId === siteId && (i.product || "gasoil") === lub.id && i.date <= bounds.end));
      const stockConsignation = inv ? inv.stockPhysique : anchoredStock(siteId, ps.stockInitial, movements, inventaires, lub.id, bounds.end, true);
      const demandeAppro = roundDown5000(ps.capacity - stockConsignation);
      huilesRows.push({ site: s, lub, ventes, stockConsignation, demandeAppro });
    }
  }
  const totalHuilesVentes = huilesRows.reduce((a, r) => a + r.ventes, 0);
  const totalHuilesStock = huilesRows.reduce((a, r) => a + r.stockConsignation, 0);
  const totalHuilesDemande = huilesRows.reduce((a, r) => a + r.demandeAppro, 0);

  const titre = `Exposition au ${formatDateLong(todayStr())}`;
  const venteLabel = "Vente";
  const decadeLabel = `Décade ${decadeNum}`;

  // Disposition commune au PDF et à l'Excel "modèle" : ordre fixe des 8 sites, 4 lubrifiants
  // dans l'ordre TIR-7400/AC50/AC30/SW10, alignés uniquement sur les lignes OKOUMA et PREHOMO.
  const GASOIL_ORDER = [
    { code: "OKM", label: "OKOUMA" }, { code: "CIM", label: "CIM" }, { code: "GTR", label: "GARE" }, { code: "PRH", label: "PREHOMO" },
    { code: "CMM", label: "CMM" }, { code: "FCV", label: "SETRAG FRANCEVILLE" }, { code: "GSB", label: "GSEZ BENGUIA" }, { code: "LPK", label: "AMD LIPAKA" },
  ];
  const gasoilOrdered = GASOIL_ORDER.map((o) => rows.find((r) => r.site.code === o.code)).filter(Boolean)
    .map((r, i) => ({ ...r, label: GASOIL_ORDER[i].label }));
  const PRODUCT_ORDER = ["rubia_tir7400", "ac50", "ac30", "sw10"];
  const lubFor = (siteId, prodId) => huilesRows.find((r) => r.site.id === siteId && r.lub.id === prodId);
  const monthLabel = `${FRENCH_MONTHS[Number(month.slice(5, 7)) - 1].toUpperCase()} ${month.slice(0, 4)}`;

  const doExcel = () => exportExpositionExcel({
    dateStr: todayStr(), decadeNum, monthLabel,
    gasoilRows: gasoilOrdered, totalStock, totalDemande, totalVentes,
    productOrder: PRODUCT_ORDER, lubFor,
    filename: `SOMIP_Exposition_${month}_D${decadeNum}.xlsx`,
  });

  const doPdf = () => {
    exportExpositionModelPdf({
      dateStr: todayStr(), decadeNum, monthLabel,
      gasoilRows: gasoilOrdered, totalVentes, totalStock, totalDemande,
      productOrder: PRODUCT_ORDER, lubFor,
      filename: `SOMIP_Exposition_${month}_D${decadeNum}.pdf`,
    });
  };
  return (
    <div>
      <div className="somip-no-print" style={{ marginBottom: 14, display: "flex", gap: 12, flexWrap: "wrap", alignItems: "flex-end" }}>
        <Field label="Mois"><input type="month" className="somip-input" style={{ maxWidth: 200 }} value={month} onChange={(e) => setMonth(e.target.value)} /></Field>
        <Field label="Décade">
          <select className="somip-select" style={{ maxWidth: 260 }} value={decadeNum} onChange={(e) => setDecadeNum(Number(e.target.value))}>
            <option value={1}>1ère décade (1 au 10)</option>
            <option value={2}>2e décade (11 au 20)</option>
            <option value={3}>3e décade (21 à la fin)</option>
          </select>
        </Field>
      </div>
      <div className="somip-no-print somip-panel" style={{ padding: 14, marginBottom: 14 }}>
        <p style={{ margin: "0 0 8px", fontSize: 12, fontWeight: 700, color: C.ink }}>Sites à inclure</p>
        <div style={{ display: "flex", gap: 12, flexWrap: "wrap" }}>
          {fixedSites.map((s) => (
            <label key={s.id} style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 12.5, cursor: "pointer" }}>
              <input type="checkbox" checked={selectedSiteIds.includes(s.id)} onChange={() => toggleSite(s.id)} />
              {s.name}
            </label>
          ))}
        </div>
      </div>
      <div className="somip-print-area somip-panel" style={{ padding: 18 }}>
        <ReportHeader title={titre} period={decadeLabel} showEditedDate={false} />
        <ReportToolbar onExcel={doExcel} onPdf={doPdf} onPrint={() => window.print()} />

        <div style={{ display: "flex", gap: 14, flexWrap: "wrap", marginBottom: 20 }}>
          <StatCard label="Ventes cumulées réseau (décade)" value={fmt(totalVentes)} unit="L" accent={C.blue} icon={ArrowUpCircle} />
          <StatCard label="Stock en consignation réseau" value={fmt(totalStock)} unit="L" accent={C.navy} icon={Fuel} />
          <StatCard label="Demande d'approvisionnement réseau" value={fmt(totalDemande)} unit="L" accent={C.orange} icon={Truck} />
        </div>

        <div style={{ overflowX: "auto" }}>
          <table className="somip-table">
            <thead>
              <tr>
                <th>Site</th><th style={{ textAlign: "right" }}>{venteLabel}</th>
                <th style={{ textAlign: "right" }}>Stock en consignation</th><th style={{ textAlign: "right" }}>Demande d'approvisionnement</th>
              </tr>
            </thead>
            <tbody>
              {rows.map((r) => (
                <tr key={r.site.id}>
                  <td style={{ fontWeight: 600 }}>{r.site.name} <span style={{ color: C.sub, fontWeight: 500 }}>({r.site.code})</span></td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 600 }}>{fmt(r.ventesCumulees)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(r.stockConsignation)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700, color: C.orange }}>{fmt(r.demandeAppro)} L</td>
                </tr>
              ))}
              <tr>
                <td style={{ fontWeight: 700 }}>Total réseau</td>
                <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(totalVentes)} L</td>
                <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(totalStock)} L</td>
                <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700, color: C.orange }}>{fmt(totalDemande)} L</td>
              </tr>
            </tbody>
          </table>
        </div>

        {huilesRows.length > 0 && (
          <>
            <h4 style={{ margin: "22px 0 10px", fontSize: 13, color: C.ink }}>Lubrifiants — Prehomo &amp; Okouma</h4>
            <div style={{ overflowX: "auto" }}>
              <table className="somip-table">
                <thead>
                  <tr>
                    <th>Site</th><th>Produit</th><th style={{ textAlign: "right" }}>{venteLabel}</th>
                    <th style={{ textAlign: "right" }}>Stock en consignation</th><th style={{ textAlign: "right" }}>Demande d'approvisionnement</th>
                  </tr>
                </thead>
                <tbody>
                  {huilesRows.map((r, i) => (
                    <tr key={i}>
                      <td style={{ fontWeight: 600 }}>{r.site.name}</td>
                      <td>{lubLabel(r.site.id, r.lub.id, productStocks)}</td>
                      <td className="somip-mono" style={{ textAlign: "right", fontWeight: 600 }}>{fmt(r.ventes)} L</td>
                      <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(r.stockConsignation)} L</td>
                      <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700, color: C.orange }}>{fmt(r.demandeAppro)} L</td>
                    </tr>
                  ))}
                  <tr>
                    <td style={{ fontWeight: 700 }} colSpan={2}>Total lubrifiants</td>
                    <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(totalHuilesVentes)} L</td>
                    <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(totalHuilesStock)} L</td>
                    <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700, color: C.orange }}>{fmt(totalHuilesDemande)} L</td>
                  </tr>
                </tbody>
              </table>
            </div>
          </>
        )}

        <p style={{ marginTop: 14, fontSize: 11, color: C.sub }}>
          {venteLabel} = ventes propres du site (hors chargements laitiers) + ventes du camion rattaché chaque jour de la décade (sur Prehomo/Okouma). Stock en consignation = jauge mesurée à la fin de la décade (site + camion rattaché, pour Prehomo/Okouma). Demande d'approvisionnement = Capacité du site − stock en consignation du site seul (jamais le camion), arrondie à l'inférieur au multiple de 5000 L.
        </p>
      </div>
    </div>
  );
}

const COMILOG_SITE_CODES = ["PRH", "OKM", "CIM", "CMM", "GTR"];

/* ---- Suivi Stocks Comilog — envoi quotidien : ventes & réception de la veille, creux à date ---- */
function ExpositionComilogReport({ sites, movements, inventaires, truckAssignments, productStocks }) {
  const [mvtDate, setMvtDate] = useState(todayStr());
  const [stockDate, setStockDate] = useState(todayStr());
  const allFixedSites = sites.filter((s) => !s.isMobile);
  const [selectedSiteIds, setSelectedSiteIds] = useState(allFixedSites.map((s) => s.id));
  const toggleSite = (id) => setSelectedSiteIds((prev) => (prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id]));
  const activeSites = allFixedSites.filter((s) => selectedSiteIds.includes(s.id));

  const rows = activeSites.map((s) => {
    // Ventes = ventes propres du site (hors chargements laitiers, transfert interne, pas une
    // vente) + les ventes du/des camion(s) rattaché(s) ce jour-là (Sortie Fiche Terrain).
    const dayMovs = movements.filter((m) => m.siteId === s.id && (m.product || "gasoil") === "gasoil" && m.date === mvtDate);
    const ventesSite = sumQty(dayMovs, ["sortie"]);
    const reception = sumQty(dayMovs, ["reception"]);
    let ventesTrucks = 0;
    for (const truckId of trucksAssignedAt(truckAssignments, s.id, mvtDate)) {
      const dayMovsTruck = movements.filter((m) => m.siteId === truckId && (m.product || "gasoil") === "gasoil" && m.date === mvtDate);
      ventesTrucks += sumQty(dayMovsTruck, ["sortie"]) - sumQty(dayMovsTruck, ["retour_cuve_camion"]);
    }
    const ventes = ventesSite + ventesTrucks;
    // Stock en consignation (affichage) : pour Prehomo/Okouma, site + camion(s) rattaché(s) combinés.
    const stockConsignation = combinedStockAtDate(s, sites, movements, inventaires, truckAssignments, stockDate);
    // La demande d'approvisionnement ne tient compte QUE de la capacité et du dernier stock du
    // site lui-même — jamais des camions (ni leur stock, ni leur capacité).
    const siteInv = pickLatestInv(inventaires.filter((i) => i.siteId === s.id && (i.product || "gasoil") === "gasoil" && i.date <= stockDate));
    const siteStockOnly = siteInv ? siteInv.stockPhysique : stockThroughDate(s, movements, stockDate, inventaires);
    const demandeAppro = roundDown5000(s.capacity - siteStockOnly);
    return { site: s, ventes, reception, stockConsignation, demandeAppro };
  });
  const totalVentes = rows.reduce((a, r) => a + r.ventes, 0);
  const totalReception = rows.reduce((a, r) => a + r.reception, 0);
  const totalStock = rows.reduce((a, r) => a + r.stockConsignation, 0);
  const totalDemande = rows.reduce((a, r) => a + r.demandeAppro, 0);

  const titre = `Suivi Stocks Comilog au ${formatDateLong(todayStr())}`;

  const doExcel = () => exportToExcel(`SOMIP_Suivi_Stocks_Comilog_${stockDate}.xlsx`, [
    { name: "Suivi Stocks Comilog", rows: rows.map((r) => ({
      Site: r.site.name, [`Ventes du ${mvtDate} (L)`]: Math.round(r.ventes), [`Réception du ${mvtDate} (L)`]: Math.round(r.reception),
      [`Suivi jauges Comilog au ${stockDate} (L)`]: Math.round(r.stockConsignation), "Demande d'approvisionnement (L)": Math.round(r.demandeAppro),
    })) },
  ]);

  const doPdf = () => exportToPdf({
    filename: `SOMIP_Suivi_Stocks_Comilog_${stockDate}.pdf`,
    title: titre,
    period: `Ventes et Réception du ${formatDateShort(mvtDate)} — Stock et Creux du ${formatDateShort(stockDate)}`,
    columns: ["Site", "Ventes", "Réception", `Suivi jauges Comilog au ${formatDateShort(stockDate)}`, "Demande d'approvisionnement"],
    rows: rows.map((r) => [r.site.name, `${fmt(r.ventes)} L`, `${fmt(r.reception)} L`, `${fmt(r.stockConsignation)} L`, `${fmt(r.demandeAppro)} L`]),
    totalsRow: ["Total", `${fmt(totalVentes)} L`, `${fmt(totalReception)} L`, `${fmt(totalStock)} L`, `${fmt(totalDemande)} L`],
  });

  return (
    <div>
      <div className="somip-no-print" style={{ marginBottom: 14, display: "flex", gap: 12, flexWrap: "wrap" }}>
        <Field label="Date des ventes"><input type="date" className="somip-input" style={{ maxWidth: 200 }} value={mvtDate} onChange={(e) => setMvtDate(e.target.value)} /></Field>
        <Field label="Date du stock"><input type="date" className="somip-input" style={{ maxWidth: 200 }} value={stockDate} onChange={(e) => setStockDate(e.target.value)} /></Field>
      </div>
      <div className="somip-no-print somip-panel" style={{ padding: 14, marginBottom: 14 }}>
        <p style={{ margin: "0 0 8px", fontSize: 12, fontWeight: 700, color: C.ink }}>Sites à inclure</p>
        <div style={{ display: "flex", gap: 12, flexWrap: "wrap" }}>
          {allFixedSites.map((s) => (
            <label key={s.id} style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 12.5, cursor: "pointer" }}>
              <input type="checkbox" checked={selectedSiteIds.includes(s.id)} onChange={() => toggleSite(s.id)} />
              {s.name}
            </label>
          ))}
        </div>
      </div>
      <div className="somip-print-area somip-panel" style={{ padding: 18 }}>
        <ReportHeader title={titre} period={`Ventes et Réception du ${formatDateShort(mvtDate)} — Stock et Creux du ${formatDateShort(stockDate)}`} showEditedDate={false} />
        <ReportToolbar onExcel={doExcel} onPdf={doPdf} onPrint={() => window.print()} />

        <div style={{ display: "flex", gap: 14, flexWrap: "wrap", marginBottom: 20 }}>
          <StatCard label={`Ventes cumulées (${formatDateShort(mvtDate)})`} value={fmt(totalVentes)} unit="L" accent={C.blue} icon={ArrowUpCircle} />
          <StatCard label={`Réceptions cumulées (${formatDateShort(mvtDate)})`} value={fmt(totalReception)} unit="L" accent={C.success} icon={ArrowDownCircle} />
          <StatCard label={`Suivi jauges Comilog au ${formatDateShort(stockDate)}`} value={fmt(totalStock)} unit="L" accent={C.navy} icon={Fuel} />
          <StatCard label={`Demande d'approvisionnement (${formatDateShort(stockDate)})`} value={fmt(totalDemande)} unit="L" accent={C.orange} icon={Truck} />
        </div>

        <div style={{ overflowX: "auto" }}>
          <table className="somip-table">
            <thead>
              <tr>
                <th>Site</th><th style={{ textAlign: "right" }}>Ventes ({formatDateShort(mvtDate)})</th><th style={{ textAlign: "right" }}>Réception ({formatDateShort(mvtDate)})</th>
                <th style={{ textAlign: "right" }}>Suivi jauges Comilog au {formatDateShort(stockDate)}</th><th style={{ textAlign: "right" }}>Demande d'approvisionnement</th>
              </tr>
            </thead>
            <tbody>
              {rows.map((r) => (
                <tr key={r.site.id}>
                  <td style={{ fontWeight: 600 }}>{r.site.name} <span style={{ color: C.sub, fontWeight: 500 }}>({r.site.code})</span></td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 600 }}>{fmt(r.ventes)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: C.success }}>{fmt(r.reception)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(r.stockConsignation)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700, color: C.orange }}>{fmt(r.demandeAppro)} L</td>
                </tr>
              ))}
              <tr>
                <td style={{ fontWeight: 700 }}>Total</td>
                <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(totalVentes)} L</td>
                <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700, color: C.success }}>{fmt(totalReception)} L</td>
                <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(totalStock)} L</td>
                <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700, color: C.orange }}>{fmt(totalDemande)} L</td>
              </tr>
            </tbody>
          </table>
        </div>

        <p style={{ marginTop: 14, fontSize: 11, color: C.sub }}>
          Ventes = celles du jour choisi (indépendant de la date du stock) ; sur Prehomo/Okouma, incluent celles du camion rattaché ce jour-là. Stock en consignation = jauge mesurée à la date choisie (site + camion rattaché, pour Prehomo/Okouma). Demande d'approvisionnement = Capacité du site − stock du site seul (jamais le camion), arrondie à l'inférieur au multiple de 5000 L.
        </p>
      </div>
    </div>
  );
}

/* ---- Synthèse Station (site fixe + camions rattachés, ex : Prehomo/Okouma) ---- */
function trucksAssignedAt(assignments, stationId, dateStr) {
  const ids = assignments.filter((a) => a.stationId === stationId && a.startDate <= dateStr && (!a.endDate || a.endDate >= dateStr)).map((a) => a.truckId);
  // Si deux périodes d'affectation se chevauchent par erreur (ex. l'une se termine le même jour
  // où l'autre commence), le même camion ne doit jamais être compté deux fois pour une même date
  // — sinon ses mouvements (ventes, etc.) seraient doublés dans tous les rapports qui l'utilisent.
  return [...new Set(ids)];
}
// Recherche inverse : le site auquel un camion est rattaché à une date donnée (ou null si aucun).
function stationAssignedTo(assignments, truckId, dateStr) {
  const a = assignments.find((x) => x.truckId === truckId && x.startDate <= dateStr && (!x.endDate || x.endDate >= dateStr));
  return a ? a.stationId : null;
}
// Libellé "Transfert [Site chargé] → [Site normalement affecté]" quand un camion est chargé
// sur un site différent de celui auquel il est habituellement rattaché ce jour-là (secours,
// panne d'un site...). Retourne "" si le camion est chargé sur son site habituel.
function transferLabel(sites, truckAssignments, camionId, chargeSiteId, dateStr) {
  const assignedId = stationAssignedTo(truckAssignments, camionId, dateStr);
  if (!assignedId || assignedId === chargeSiteId) return "";
  const chargeSite = sites.find((s) => s.id === chargeSiteId);
  const assignedSite = sites.find((s) => s.id === assignedId);
  if (!chargeSite || !assignedSite) return "";
  return `Transfert ${chargeSite.name} → ${assignedSite.name}`;
}
// Commentaire de la réception créée automatiquement côté camion quand un chargement est saisi sur un site fixe :
// "Transfert A → B" si le camion est normalement affecté ailleurs, sinon "Chargement <site>".
function chargementMirrorComment(sites, truckAssignments, camionId, chargeSiteId, dateStr) {
  const t = transferLabel(sites, truckAssignments, camionId, chargeSiteId, dateStr);
  if (t) return t;
  const cs = sites.find((x) => x.id === chargeSiteId);
  return `Chargement ${cs ? cs.name : "site"}`;
}
// Dernier stock d'un site à une date donnée. Pour Prehomo/Okouma, additionne la jauge du site
// à celle du (des) camion(s) qui lui sont rattachés à cette date (camion = sous-site de la station).
function combinedStockAtDate(s, sites, movements, inventaires, truckAssignments, dateStr) {
  const siteInv = pickLatestInv(inventaires.filter((i) => i.siteId === s.id && (i.product || "gasoil") === "gasoil" && i.date <= dateStr));
  let stock = siteInv ? siteInv.stockPhysique : stockThroughDate(s, movements, dateStr, inventaires);
  if (LUBRICANT_SITE_IDS.includes(s.id)) {
    for (const truckId of trucksAssignedAt(truckAssignments, s.id, dateStr)) {
      const truck = sites.find((x) => x.id === truckId);
      if (!truck) continue;
      const tInv = pickLatestInv(inventaires.filter((i) => i.siteId === truckId && (i.product || "gasoil") === "gasoil" && i.date <= dateStr));
      stock += tInv ? tInv.stockPhysique : stockThroughDate(truck, movements, dateStr, inventaires);
    }
  }
  return stock;
}
function truckIntervalsForStation(assignments, stationId, boundsStart, boundsEnd) {
  return assignments
    .filter((a) => a.stationId === stationId && a.startDate <= boundsEnd && (!a.endDate || a.endDate >= boundsStart))
    .map((a) => ({
      truckId: a.truckId,
      start: a.startDate > boundsStart ? a.startDate : boundsStart,
      end: a.endDate && a.endDate < boundsEnd ? a.endDate : boundsEnd,
    }));
}

/* ---- Synthèse journalière — Station (site fixe + camion(s) rattaché(s), une ligne par jour) ---- */
function StationDailyLedgerReport({ sites, movements, inventaires, truckAssignments, assignedSiteIds }) {
  const stationsAll = LUBRICANT_SITE_IDS.map((id) => sites.find((s) => s.id === id)).filter(Boolean);
  const stations = assignedSiteIds?.length ? stationsAll.filter((s) => assignedSiteIds.includes(s.id)) : stationsAll;
  const [stationId, setStationId] = useState(stations[0]?.id || "");
  const [month, setMonth] = useState(currentMonth());
  const station = sites.find((s) => s.id === stationId);
  const bounds = monthBounds(month);

  const days = [];
  const truckEcartByTruck = {}; // { truckId: { name, sum, count } } — cumul propre à chaque camion, sur ses seuls jours jaugés
  if (station) {
    let cur = new Date(bounds.start);
    const end = new Date(bounds.end);
    while (cur <= end) {
      const d = `${cur.getFullYear()}-${pad2(cur.getMonth() + 1)}-${pad2(cur.getDate())}`;
      const siteStockDebut = stockBeforeDate(station, movements, d, inventaires);
      const dayMovsSite = movements.filter((m) => m.siteId === station.id && (m.product || "gasoil") === "gasoil" && m.date === d);
      const reception = sumQty(dayMovsSite, ["reception"]);
      const ventesDirectes = sumQty(dayMovsSite, ["sortie"]);
      const chargementLaitiers = sumQty(dayMovsSite, ["sortie_camion"]);
      // Transferts : chargement d'un camion normalement affecté à un AUTRE site (secours,
      // panne...) — signalé à part pour ne pas passer pour une perte non expliquée.
      const chargementTransfers = dayMovsSite.filter((m) => m.type === "sortie_camion" && m.camion)
        .map((m) => transferLabel(sites, truckAssignments, m.camion, station.id, d)).filter(Boolean);
      const retourCamions = sumQty(dayMovsSite, ["retour_camion"]);
      const siteTheorique = siteStockDebut + reception + retourCamions - ventesDirectes - chargementLaitiers;
      const siteInv = pickLatestInv(inventaires.filter((i) => i.siteId === station.id && (i.product || "gasoil") === "gasoil" && i.date === d));
      const siteEcart = siteInv ? siteInv.stockPhysique - siteTheorique : null;

      const truckIdsToday = trucksAssignedAt(truckAssignments, station.id, d);
      let trucksStockDebut = 0, trucksTheorique = 0, trucksVentesTerrain = 0, trucksJaugeOuTheorique = 0;
      const truckDetails = [];
      for (const truckId of truckIdsToday) {
        const truck = sites.find((s) => s.id === truckId);
        if (!truck) continue;
        const tStockDebut = stockBeforeDate(truck, movements, d, inventaires);
        const dayMovsTruck = movements.filter((m) => m.siteId === truckId && (m.product || "gasoil") === "gasoil" && m.date === d);
        const tChargement = sumQty(dayMovsTruck, ["reception"]);
        const tSortieTerrainRaw = sumQty(dayMovsTruck, ["sortie"]); // flux total mesuré (vente + retour cuve confondus)
        const tRetourCuve = sumQty(dayMovsTruck, ["retour_cuve_camion"]);
        const tSortieTerrain = Math.max(0, tSortieTerrainRaw - tRetourCuve); // affichage : vente terrain nette
        const tTransfert = sumDelta(dayMovsTruck, ["transfert_camion"]); // ± transfert entre camions
      const tTheorique = tStockDebut + tChargement - tSortieTerrainRaw + tTransfert;
        const tInv = pickLatestInv(inventaires.filter((i) => i.siteId === truckId && (i.product || "gasoil") === "gasoil" && i.date === d));
        trucksStockDebut += tStockDebut;
        trucksTheorique += tTheorique;
        trucksVentesTerrain += tSortieTerrain;
        // Un camion n'est pas forcément jaugé chaque jour : on utilise sa jauge du jour si elle
        // existe, sinon son théorique (déjà ancré sur sa dernière jauge connue), pour la ligne du jour.
        trucksJaugeOuTheorique += tInv ? tInv.stockPhysique : tTheorique;
        if (tInv) {
          const tEcart = tInv.stockPhysique - tTheorique;
          if (!truckEcartByTruck[truckId]) truckEcartByTruck[truckId] = { name: truck.name, sum: 0 };
          truckEcartByTruck[truckId].sum += tEcart;
        }
        truckDetails.push({ truck, tSortieTerrain, tChargement, tRetourCuve, tTransfert, tTheorique, tJauge: tInv ? tInv.stockPhysique : null });
      }

      const stockDebutCombine = siteStockDebut + trucksStockDebut;
      const ventesCombinees = ventesDirectes + trucksVentesTerrain;
      const stockTheoriqueCombine = siteTheorique + trucksTheorique;
      // Le site est jaugé chaque jour par construction : c'est la seule condition requise pour
      // afficher un Stock jauge combiné (les camions non jaugés ce jour-là utilisent leur théorique).
      const stockJaugeCombine = siteInv !== null ? siteInv.stockPhysique + trucksJaugeOuTheorique : null;
      const ecart = stockJaugeCombine !== null ? stockJaugeCombine - stockTheoriqueCombine : null;

      days.push({ date: d, stockDebutCombine, reception, ventesCombinees, chargementLaitiers, chargementTransfers, stockTheoriqueCombine, stockJaugeCombine, ecart, siteEcart, truckDetails, nbTrucks: truckIdsToday.length });
      cur.setDate(cur.getDate() + 1);
    }
  }

  const totalReception = days.reduce((a, d) => a + d.reception, 0);
  const totalVentes = days.reduce((a, d) => a + d.ventesCombinees, 0);
  const daysWithJauge = days.filter((d) => d.stockJaugeCombine !== null);
  const lastDayWithJauge = daysWithJauge.length ? daysWithJauge[daysWithJauge.length - 1] : null;
  const firstDay = days[0] || null;
  const lastDay = days[days.length - 1] || null;
  // Le cumul "officiel" est la somme des écarts propres du site + de chaque camion, chacun sur
  // ses seuls jours réellement jaugés — exactement comme leurs rapports individuels respectifs.
  // (Le cumul jour par jour ci-dessus sert à l'affichage détaillé, mais sous-estime le cumul réel
  // les jours où un camion n'a pas de jauge, puisqu'il est alors compté comme sans écart ce jour-là.)
  const siteEcartCumule = days.reduce((a, d) => a + (d.siteEcart || 0), 0);
  const truckEcarts = Object.values(truckEcartByTruck);
  const trucksEcartCumule = truckEcarts.reduce((a, t) => a + t.sum, 0);
  const ecartCumule = siteEcartCumule + trucksEcartCumule;

  const doExcel = () => exportToExcel(`SOMIP_Synthese_Station_${station?.code || ""}_${month}.xlsx`, [{
    name: "Synthèse Station", rows: days.map((d) => ({
      Date: d.date, "Stock début combiné (L)": Math.round(d.stockDebutCombine), "Réception (L)": Math.round(d.reception),
      "Ventes combinées (L)": Math.round(d.ventesCombinees), "Chargement laitiers (L)": Math.round(d.chargementLaitiers),
      "Camions rattachés": d.nbTrucks, "Stock théorique combiné (L)": Math.round(d.stockTheoriqueCombine),
      "Stock jauge combiné (L)": d.stockJaugeCombine !== null ? Math.round(d.stockJaugeCombine) : "",
      "Gain/Perte (L)": d.ecart !== null ? Math.round(d.ecart) : "",
    })),
  }]);

  const doPdf = () => exportToPdf({
    filename: `SOMIP_Synthese_Station_${station?.code || ""}_${month}.pdf`,
    title: `Synthèse journalière — ${station?.name || ""} (site + camions)`,
    period: `Mois de ${bounds.start} au ${bounds.end}`,
    columns: ["Date", "Stock début combiné", "Réception", "Ventes combinées", "Chargement laitiers", "Camions", "Stock théorique combiné", "Stock jauge combiné", "Gain/Perte"],
    rows: days.map((d) => [
      d.date, `${fmt(d.stockDebutCombine)} L`, d.reception ? `+${fmt(d.reception)} L` : "—", d.ventesCombinees ? `${fmt(d.ventesCombinees)} L` : "—",
      d.chargementLaitiers ? `${fmt(d.chargementLaitiers)} L` : "—", String(d.nbTrucks || 0),
      `${fmt(d.stockTheoriqueCombine)} L`, d.stockJaugeCombine !== null ? `${fmt(d.stockJaugeCombine)} L` : "—",
      d.ecart !== null ? `${d.ecart >= 0 ? "+" : ""}${fmt(d.ecart)} L` : "—",
    ]),
  });

  return (
    <div>
      <div className="somip-no-print" style={{ marginBottom: 14, display: "flex", gap: 12, flexWrap: "wrap" }}>
        <Field label="Station">
          <select className="somip-select" style={{ maxWidth: 240 }} value={stationId} onChange={(e) => setStationId(e.target.value)}>
            {stations.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
          </select>
        </Field>
        <Field label="Mois"><input type="month" className="somip-input" style={{ maxWidth: 200 }} value={month} onChange={(e) => setMonth(e.target.value)} /></Field>
      </div>

      {station && (
        <div className="somip-panel" style={{ padding: 18, marginBottom: 16 }}>
          <h4 style={{ margin: "0 0 12px", fontSize: 13 }}>Cumul du mois — {station.name} (site + camions rattachés)</h4>
          <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
            <MiniStat label="Stock début combiné (1er jour)" value={firstDay ? `${fmt(firstDay.stockDebutCombine)} L` : "—"} />
            <MiniStat label="Total Réceptions (site)" value={`+${fmt(totalReception)} L`} color={C.success} />
            <MiniStat label="Total Ventes combinées" value={`${fmt(totalVentes)} L`} />
            <MiniStat label="Stock théorique combiné (dernier jour)" value={lastDay ? `${fmt(lastDay.stockTheoriqueCombine)} L` : "—"} bold />
            <MiniStat label="Stock jauge combiné (dernière mesure complète)" value={lastDayWithJauge ? `${fmt(lastDayWithJauge.stockJaugeCombine)} L (${lastDayWithJauge.date})` : "—"} bold />
            <MiniStat label="Gain/Perte cumulé (site + camions)" value={`${ecartCumule >= 0 ? "+" : ""}${fmt(ecartCumule)} L`} color={ecartCumule < 0 ? C.danger : ecartCumule > 0 ? C.success : undefined} />
          </div>
          <p style={{ margin: "12px 0 0", fontSize: 12, color: C.sub }}>
            Détail du cumul : <strong style={{ color: C.ink }}>{station.name}</strong> {siteEcartCumule >= 0 ? "+" : ""}{fmt(siteEcartCumule)} L
            {truckEcarts.map((t) => <span key={t.name}> · <strong style={{ color: C.ink }}>{t.name}</strong> {t.sum >= 0 ? "+" : ""}{fmt(t.sum)} L</span>)}
            {truckEcarts.length === 0 && " (aucun camion jaugé ce mois-ci)"}
          </p>
        </div>
      )}

      <div className="somip-print-area somip-panel" style={{ padding: 18 }}>
        <ReportHeader title={`Synthèse journalière — ${station?.name || ""} (site + camions)`} period={`Mois de ${bounds.start} au ${bounds.end}`} />
        <ReportToolbar onExcel={doExcel} onPdf={doPdf} onPrint={() => window.print()} />
        <div style={{ overflowX: "auto" }}>
          <table className="somip-table">
            <thead>
              <tr>
                <th>Date</th><th style={{ textAlign: "right" }}>Stock début combiné</th>
                <th style={{ textAlign: "right" }}>Réception</th><th style={{ textAlign: "right" }}>Ventes combinées</th>
                <th style={{ textAlign: "right" }}>Chargement laitiers</th><th style={{ textAlign: "right" }}>Camions</th>
                <th style={{ textAlign: "right" }}>Stock théorique combiné</th><th style={{ textAlign: "right" }}>Stock jauge combiné</th>
                <th style={{ textAlign: "right" }}>Gain/Perte</th>
              </tr>
            </thead>
            <tbody>
              {days.length === 0 && <EmptyRow colSpan={9} text="Sélectionne une station." />}
              {days.map((d) => (
                <tr key={d.date}>
                  <td className="somip-mono" style={{ fontWeight: 600 }}>{d.date}</td>
                  <td className="somip-mono" style={{ textAlign: "right" }}>{fmt(d.stockDebutCombine)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: d.reception ? C.success : C.sub }}>{d.reception ? `+${fmt(d.reception)} L` : "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: d.ventesCombinees ? C.ink : C.sub, fontWeight: d.ventesCombinees ? 600 : 400 }}>{d.ventesCombinees ? `${fmt(d.ventesCombinees)} L` : "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: d.chargementLaitiers ? C.orange : C.sub }}>
                    {d.chargementLaitiers ? `${fmt(d.chargementLaitiers)} L` : "—"}
                    {d.chargementTransfers?.length > 0 && d.chargementTransfers.map((t, i) => (
                      <div key={i} style={{ fontSize: 10, fontWeight: 600, color: C.warning }}>{t}</div>
                    ))}
                  </td>
                  <td className="somip-mono" style={{ textAlign: "right", color: C.sub }}>{d.nbTrucks || "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(d.stockTheoriqueCombine)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{d.stockJaugeCombine !== null ? `${fmt(d.stockJaugeCombine)} L` : "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 600, color: d.ecart === null ? C.sub : d.ecart < 0 ? C.danger : d.ecart > 0 ? C.success : C.sub }}>
                    {d.ecart !== null ? `${d.ecart >= 0 ? "+" : ""}${fmt(d.ecart)} L` : "—"}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <p style={{ marginTop: 14, fontSize: 11, color: C.sub }}>
          Équation basée sur les mouvements de la station ET du (des) camion(s) qui lui sont rattachés ce jour-là (page Sites → Affectation des camions) : Stock théorique combiné = équation du site + équation de chaque camion rattaché (le chargement/transfert interne s'annule automatiquement dans la somme). Stock jauge combiné apparaît dès que le site est jaugé ce jour-là ; un camion non jaugé ce jour précis utilise son théorique (ancré sur sa dernière jauge connue) à la place.
        </p>
      </div>
    </div>
  );
}

function MiniStat({ label, value, color, bold }) {
  return (
    <div style={{ background: C.bg, borderRadius: 8, padding: "10px 14px", minWidth: 150 }}>
      <div style={{ fontSize: 11, color: C.sub, fontWeight: 600, marginBottom: 4 }}>{label}</div>
      <div className="somip-mono" style={{ fontSize: 15, fontWeight: bold ? 700 : 600, color: color || C.ink }}>{value}</div>
    </div>
  );
}

/* ---- Présentation PowerPoint du bilan : textes à saisir + génération (Superviseur) ---- */
function BilanPresentationPanel({ rows, periodType, periodKey, saved, status, onSave, defaultPreparePar, seuil }) {
  const labels = bilanPeriodLabels(periodType, periodKey);
  const init = saved || {};
  const [autonomies, setAutonomies] = useState(() => Object.fromEntries(rows.map((r) => [r.site.id, init.autonomies?.[r.site.id] ?? ""])));
  const [natures, setNatures] = useState(() => Object.fromEntries(rows.map((r) => [r.site.id, init.natures?.[r.site.id] || ""])));
  const [justificatifs, setJustificatifs] = useState(() => (init.justificatifs || []).map((j) => ({ ...j, lignes: (j.lignes || []).map((l) => ({ ...l })) })));
  const [conclusion, setConclusion] = useState(init.conclusion || "");
  const [recoText, setRecoText] = useState((init.recommandations || []).join("\n"));
  const [preparePar, setPreparePar] = useState(init.preparePar || defaultPreparePar || "");
  const [busy, setBusy] = useState(false);
  const [msg, setMsg] = useState("");

  const collect = () => ({
    autonomies: Object.fromEntries(Object.entries(autonomies).filter(([, v]) => v !== "" && Number.isFinite(Number(v))).map(([k, v]) => [k, Number(v)])),
    natures: Object.fromEntries(Object.entries(natures).filter(([, v]) => String(v).trim() !== "").map(([k, v]) => [k, String(v).trim()])),
    justificatifs, conclusion, recommandations: recoText.split("\n").map((s) => s.trim()).filter(Boolean), preparePar: preparePar.trim(),
  });
  const buildModel = () => buildBilanDeckModel({ rows, periodType, periodKey, texts: collect(), seuil, preparePar });
  const canSave = status === "ready"; // jamais d'enregistrement tant que les textes existants ne sont pas chargés (risque d'écrasement)
  const saveOnly = async () => { if (!canSave) return; setBusy(true); setMsg(""); const ok = await onSave({ periodType, periodKey, patch: collect() }); setBusy(false); setMsg(ok ? "Textes enregistrés." : ""); };
  const generate = async () => {
    setBusy(true); setMsg("");
    try {
      const model = buildModel(); // figé avant l'enregistrement : la présentation reflète exactement ce qui est à l'écran
      const saved = canSave ? await onSave({ periodType, periodKey, patch: collect() }) : false;
      await exportBilanPresentationPptx(model);
      setMsg(saved ? "Présentation générée et textes enregistrés." : "Présentation générée. Les textes n'ont pas pu être enregistrés — ils seront à ressaisir.");
    } catch (e) {
      setMsg(`Erreur lors de la génération : ${e?.message || e}`);
    } finally { setBusy(false); }
  };
  const proposeConclusion = () => {
    if (conclusion.trim() && !window.confirm("Remplacer la conclusion actuelle par un brouillon calculé ?")) return;
    setConclusion(draftBilanConclusion(buildModel()));
  };
  const newJustif = () => ({ siteId: rows[0]?.site.id || "", sujet: "", accroche: "", lignes: [{ libelle: "", montant: "" }], totalLibelle: "", soldeLibelle: "", texte: "" });
  const setJ = (i, patch) => setJustificatifs((prev) => prev.map((j, k) => (k === i ? { ...j, ...patch } : j)));
  const setLigne = (i, li, patch) => setJustificatifs((prev) => prev.map((j, k) => (k === i ? { ...j, lignes: j.lignes.map((l, m) => (m === li ? { ...l, ...patch } : l)) } : j)));
  const small = { fontSize: 12.5, padding: "6px 8px" };

  return (
    <div className="somip-panel somip-no-print" style={{ padding: 18, marginTop: 18 }} data-panel="presentation">
      <h3 style={{ margin: "0 0 4px", fontSize: 14 }}>Présentation PowerPoint — {labels.short}</h3>
      <p style={{ margin: "0 0 14px", fontSize: 12, color: C.sub }}>
        Les chiffres (stocks, écarts, taux en ‰, entrées/sorties, répartition) viennent des Bilans saisis. Complète ci-dessous ce qui ne se calcule pas, puis génère la présentation au format SOMIP.
      </p>
      {status === "unavailable" && (
        <p style={{ margin: "0 0 14px", fontSize: 12, color: C.warning, fontWeight: 600 }}>
          Les textes ne peuvent pas encore être enregistrés : exécute une fois le script « supabase_bilan_presentation.sql » dans Supabase. Tu peux déjà générer la présentation avec ce que tu saisis ici.
        </p>
      )}
      {status === "error" && (
        <p style={{ margin: "0 0 14px", fontSize: 12, color: C.warning, fontWeight: 600 }}>
          Les textes déjà enregistrés n'ont pas pu être chargés (connexion ?). Recharge la page avant de les modifier : l'enregistrement est bloqué pour ne pas les écraser. Tu peux quand même générer la présentation.
        </p>
      )}
      {(status === "idle" || status === "loading") && (
        <p style={{ margin: "0 0 14px", fontSize: 12, color: C.sub }}>Chargement des textes enregistrés…</p>
      )}

      <h4 style={{ margin: "0 0 6px", fontSize: 12.5 }}>Par site</h4>
      <div style={{ overflowX: "auto", marginBottom: 6 }}>
        <table className="somip-table">
          <thead><tr><th>Site</th><th style={{ textAlign: "right" }}>Écart</th><th style={{ textAlign: "right" }}>Taux</th><th>Autonomie (jours)</th><th>Nature de l'écart</th></tr></thead>
          <tbody>
            {rows.map((r) => {
              const taux = r.ventes15 > 0 ? (r.ecart / r.ventes15) * 1000 : null;
              return (
                <tr key={r.site.id}>
                  <td style={{ fontWeight: 600 }}>{r.site.name}<div style={{ fontSize: 11, color: C.sub, fontWeight: 400, maxWidth: 260 }}>{(r.commentaire || "").trim() || "RAS."}</div></td>
                  <td className="somip-mono" style={{ textAlign: "right", color: r.ecart < 0 ? C.danger : r.ecart > 0 ? C.success : C.sub }}>{deckSigned(r.ecart)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: taux !== null && Math.abs(taux) > seuil ? C.danger : C.sub }}>{taux === null ? "—" : `${deckTaux(taux)}‰`}</td>
                  <td><input type="number" min="0" className="somip-input" style={{ ...small, width: 90 }} placeholder="N/D" value={autonomies[r.site.id] ?? ""} onChange={(e) => setAutonomies({ ...autonomies, [r.site.id]: e.target.value })} aria-label={`Autonomie ${r.site.name}`} /></td>
                  <td><input list="bilan-natures" className="somip-input" style={{ ...small, minWidth: 200 }} placeholder="Auto" value={natures[r.site.id] ?? ""} onChange={(e) => setNatures({ ...natures, [r.site.id]: e.target.value })} aria-label={`Nature de l'écart ${r.site.name}`} /></td>
                </tr>
              );
            })}
          </tbody>
        </table>
        <datalist id="bilan-natures">{NATURE_SUGGESTIONS.map((n) => <option key={n} value={n} />)}</datalist>
      </div>
      <p style={{ margin: "0 0 16px", fontSize: 11, color: C.sub }}>
        Autonomie : laisse vide si elle n'est pas calculée (affichée « N/D »). Nature de l'écart : laissée vide, elle devient « Aucune cause identifiée » si l'observation est « RAS », sinon « À qualifier ». L'observation de chaque site est le Commentaire de sa saisie de Bilan Matières.
      </p>

      <h4 style={{ margin: "0 0 6px", fontSize: 12.5 }}>Justificatifs chiffrés (optionnel)</h4>
      {justificatifs.map((j, i) => {
        const row = rows.find((r) => r.site.id === j.siteId);
        const lignes = (j.lignes || []);
        const total = lignes.reduce((a, l) => a + (deckNumOrNull(l.montant) || 0), 0);
        return (
          <div key={i} style={{ border: `1px solid ${C.border}`, borderRadius: 8, padding: 10, marginBottom: 10 }}>
            <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 8 }}>
              <select className="somip-select" style={{ ...small, maxWidth: 220 }} value={j.siteId} onChange={(e) => setJ(i, { siteId: e.target.value })} aria-label="Site du justificatif">
                {rows.map((r) => <option key={r.site.id} value={r.site.id}>{r.site.name}</option>)}
              </select>
              <input className="somip-input" style={{ ...small, flex: "1 1 200px" }} placeholder="Sujet (ex. camions laitiers)" value={j.sujet} onChange={(e) => setJ(i, { sujet: e.target.value })} />
              <button className="somip-btn somip-btn-ghost" onClick={() => setJustificatifs((prev) => prev.filter((_, k) => k !== i))} title="Supprimer ce justificatif"><X size={14} /> Supprimer</button>
            </div>
            <input className="somip-input" style={{ ...small, width: "100%", marginBottom: 8 }} placeholder="Phrase sous le titre (ex. L'écart brut du site s'explique par…)" value={j.accroche} onChange={(e) => setJ(i, { accroche: e.target.value })} />
            {lignes.map((l, li) => (
              <div key={li} style={{ display: "flex", gap: 8, marginBottom: 6, alignItems: "center", flexWrap: "wrap" }}>
                <input className="somip-input" style={{ ...small, flex: "1 1 200px" }} placeholder="Libellé (ex. Camion laitier FK254AA)" value={l.libelle} onChange={(e) => setLigne(i, li, { libelle: e.target.value })} />
                <input type="number" className="somip-input" style={{ ...small, width: 130 }} placeholder="Litres (+ ou −)" value={l.montant} onChange={(e) => setLigne(i, li, { montant: e.target.value })} />
                <button className="somip-btn somip-btn-ghost" style={{ padding: "4px 8px" }} onClick={() => setJ(i, { lignes: lignes.filter((_, m) => m !== li) })} title="Retirer la ligne"><X size={13} /></button>
              </div>
            ))}
            <button className="somip-btn somip-btn-ghost" style={{ marginBottom: 8 }} onClick={() => setJ(i, { lignes: [...lignes, { libelle: "", montant: "" }] })}><Plus size={13} /> Ajouter une ligne</button>
            <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 8 }}>
              <input className="somip-input" style={{ ...small, flex: "1 1 220px" }} placeholder="Libellé du total (ex. Total pertes imputées aux camions)" value={j.totalLibelle} onChange={(e) => setJ(i, { totalLibelle: e.target.value })} />
              <input className="somip-input" style={{ ...small, flex: "1 1 220px" }} placeholder="Libellé du solde (ex. Solde net résiduel)" value={j.soldeLibelle} onChange={(e) => setJ(i, { soldeLibelle: e.target.value })} />
            </div>
            {row && <p className="somip-mono" style={{ margin: "0 0 8px", fontSize: 11.5, color: C.sub }}>Écart brut {deckSigned(row.ecart)} L − imputations {deckSigned(total)} L = solde {deckSigned(row.ecart - total)} L (calculé automatiquement)</p>}
            <textarea className="somip-input" style={{ ...small, width: "100%", minHeight: 70 }} placeholder="Explication (encadré orange sous le tableau)" value={j.texte} onChange={(e) => setJ(i, { texte: e.target.value })} />
          </div>
        );
      })}
      <button className="somip-btn somip-btn-ghost" style={{ marginBottom: 16 }} onClick={() => setJustificatifs((prev) => [...prev, newJustif()])}><Plus size={14} /> Ajouter un justificatif</button>

      <h4 style={{ margin: "0 0 6px", fontSize: 12.5 }}>Conclusion de la synthèse</h4>
      <textarea className="somip-input" style={{ ...small, width: "100%", minHeight: 90, marginBottom: 6 }} placeholder="Ex. les écarts du mois restent dominés par des causes instrumentales…" value={conclusion} onChange={(e) => setConclusion(e.target.value)} />
      <button className="somip-btn somip-btn-ghost" style={{ marginBottom: 16 }} onClick={proposeConclusion}>Proposer un brouillon (chiffres seulement)</button>

      <h4 style={{ margin: "0 0 6px", fontSize: 12.5 }}>Recommandations & prochaines étapes</h4>
      <textarea className="somip-input" style={{ ...small, width: "100%", minHeight: 90, marginBottom: 4 }} placeholder="Une recommandation par ligne" value={recoText} onChange={(e) => setRecoText(e.target.value)} />
      <p style={{ margin: "0 0 16px", fontSize: 11, color: C.sub }}>Une recommandation par ligne. Sans recommandation, la dernière diapositive n'est pas créée.</p>

      <Field label="Préparé par (page de titre)"><input className="somip-input" value={preparePar} onChange={(e) => setPreparePar(e.target.value)} placeholder="Ex. LONGA Jérôme Albain — Superviseur Sites Externalisés" /></Field>

      <div style={{ display: "flex", gap: 8, flexWrap: "wrap", alignItems: "center", marginTop: 4 }}>
        <button className="somip-btn somip-btn-primary" disabled={busy} onClick={generate}><Download size={14} /> {busy ? "Génération…" : "Générer la présentation (PowerPoint)"}</button>
        <button className="somip-btn somip-btn-ghost" disabled={busy || !canSave} onClick={saveOnly}>Enregistrer les textes</button>
        {msg && <span style={{ fontSize: 12, color: C.sub, fontWeight: 600 }} role="status">{msg}</span>}
      </div>
    </div>
  );
}

/* ---- Gain/Perte du mois — sites et camions (ex-Tableau de bord) ---- */
function EcartMensuelReport({ sites, movements, inventaires, assignedSiteIds }) {
  const [month, setMonth] = useState(currentMonth());
  const monthStartD = `${month}-01`;
  const [endDate, setEndDate] = useState(todayStr());
  // Sites fixes et camions ACTIFS (un site ou camion désactivé n'est plus compté) ; même fonction unique que les Tableaux de bord.
  const scopedSites = (assignedSiteIds?.length ? sites.filter((s) => assignedSiteIds.includes(s.id)) : sites).filter((s) => s.active !== false);
  const ecartRows = scopedSites.map((s) => ({ site: s, ...gainPerteMois(s, movements, inventaires, endDate, monthStartD) })).sort((a, b) => a.ecartCumule - b.ecartCumule);
  const ecartReseauTotal = ecartRows.reduce((a, r) => a + r.ecartCumule, 0); // sites + camions

  const doExcel = () => exportToExcel(`SOMIP_Gain_Perte_${month}.xlsx`, [{
    name: "Gain-Perte", rows: ecartRows.map((r) => ({
      Type: r.site.isMobile ? "Camion" : "Site", Nom: r.site.name,
      "Gain/Perte cumulé (L)": r.daysWithJauge > 0 ? Math.round(r.ecartCumule) : "", "Jours jaugés": r.daysWithJauge,
    })),
  }]);
  const doPdf = () => exportToPdf({
    filename: `SOMIP_Gain_Perte_${month}.pdf`,
    title: "Gain/Perte du mois — sites et camions",
    period: `Du ${monthStartD} au ${endDate}`,
    columns: ["Type", "Nom", "Gain/Perte cumulé", "Jours jaugés"],
    rows: ecartRows.map((r) => [r.site.isMobile ? "Camion" : "Site", r.site.name, r.daysWithJauge > 0 ? `${r.ecartCumule >= 0 ? "+" : ""}${fmt(r.ecartCumule)} L` : "—", String(r.daysWithJauge)]),
    totalsRow: ["", "Total réseau (sites + camions)", `${ecartReseauTotal >= 0 ? "+" : ""}${fmt(ecartReseauTotal)} L`, ""],
  });

  return (
    <div>
      <div className="somip-no-print" style={{ marginBottom: 14, display: "flex", gap: 12, flexWrap: "wrap", alignItems: "flex-end" }}>
        <Field label="Mois"><input type="month" className="somip-input" style={{ maxWidth: 200 }} value={month} onChange={(e) => setMonth(e.target.value)} /></Field>
        <Field label="Jusqu'au"><input type="date" className="somip-input" style={{ maxWidth: 200 }} value={endDate} onChange={(e) => setEndDate(e.target.value)} /></Field>
      </div>
      <div className="somip-print-area somip-panel" style={{ padding: 18 }}>
        <ReportHeader title="Gain/Perte du mois — sites et camions" period={`Du ${monthStartD} au ${endDate}`} />
        <ReportToolbar onExcel={doExcel} onPdf={doPdf} onPrint={() => window.print()} />
        <StatCard label="Gain/Perte réseau (sites + camions)" value={`${ecartReseauTotal >= 0 ? "+" : ""}${fmt(ecartReseauTotal)}`} unit="L" accent={ecartReseauTotal < 0 ? C.danger : ecartReseauTotal > 0 ? C.success : C.sub} icon={TrendingDown} />
        <div style={{ overflowX: "auto", marginTop: 16 }}>
          <table className="somip-table">
            <thead><tr><th>Type</th><th>Nom</th><th style={{ textAlign: "right" }}>Gain/Perte cumulé</th><th style={{ textAlign: "right" }}>Jours jaugés</th></tr></thead>
            <tbody>
              {ecartRows.length === 0 && <EmptyRow colSpan={4} text="Aucune donnée." />}
              {ecartRows.map((r) => (
                <tr key={r.site.id}>
                  <td><Badge color={r.site.isMobile ? C.orange : C.blue}>{r.site.isMobile ? "Camion" : "Site"}</Badge></td>
                  <td style={{ fontWeight: 600 }}>{r.site.name} {!r.site.isMobile && <span style={{ color: C.sub, fontWeight: 500 }}>({r.site.code})</span>}</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700, color: r.ecartCumule < 0 ? C.danger : r.ecartCumule > 0 ? C.success : C.sub }}>
                    {r.daysWithJauge > 0 ? `${r.ecartCumule >= 0 ? "+" : ""}${fmt(r.ecartCumule)} L` : "—"}
                  </td>
                  <td className="somip-mono" style={{ textAlign: "right", color: C.sub }}>{r.daysWithJauge}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <p style={{ marginTop: 14, fontSize: 11, color: C.sub }}>
          Cumul du 1er du mois choisi jusqu'à la date choisie, calcul propre à chaque site et chaque camion (indépendants l'un de l'autre).
        </p>
      </div>
    </div>
  );
}

/* ---- Transferts entre sites (ex-Tableau de bord) ---- */
/* ---- Synthèse réseau — freinte : tous les sites côte à côte + total réseau, à partir des Bilans matières du mois ----
   Même calcul que le Bilan matières : écart = stock physique − stock théorique ; freinte (‰) = écart / ventes × 1000. Lecture seule. */
function SyntheseReseauFreinte({ petroMovements, sites, movements, assignedSiteIds, objectifFreinte }) {
  const d0 = new Date(); const dp = new Date(d0.getFullYear(), d0.getMonth() - 1, 1);
  const [month, setMonth] = useState(`${dp.getFullYear()}-${pad2(dp.getMonth() + 1)}`);
  const [etat, setEtat] = useState({ loading: true, erreur: null, bilans: [], precs: [], recs: {} });
  const objectif = Number(objectifFreinte) > 0 ? Number(objectifFreinte) : 3;
  const fixes = useMemo(() => sites.filter((x) => !x.isMobile && x.active !== false && (!(assignedSiteIds || []).length || assignedSiteIds.includes(x.id))), [sites, assignedSiteIds]);
  useEffect(() => {
    let off = false;
    setEtat((e) => ({ ...e, loading: true, erreur: null }));
    (async () => {
      try {
        const [y, m] = month.split("-").map(Number);
        const prevKey = m === 1 ? `${y - 1}-12` : `${y}-${pad2(m - 1)}`;
        const cols = "id, site_id, period_key, statut, stock_debut15, stock_fin15, stock_fin_ambiant, reception15, ventes15, transferts15";
        const [cur, prev] = await Promise.all([
          supabase.from("bilan_matieres").select(cols).eq("period_type", "mensuel").eq("period_key", month),
          supabase.from("bilan_matieres").select("id, site_id, statut, stock_fin15, stock_fin_ambiant").eq("period_type", "mensuel").eq("period_key", prevKey),
        ]);
        if (cur.error) throw cur.error;
        const recs = await chargerReceptionsFigees(supabase, (cur.data || []).map((b) => b.id));
        if (!off) setEtat({ loading: false, erreur: null, bilans: cur.data || [], precs: prev.error ? [] : (prev.data || []), recs });
      } catch (e) { if (!off) setEtat({ loading: false, erreur: e?.message || "Chargement impossible", bilans: [], precs: [], recs: {} }); }
    })();
    return () => { off = true; };
  }, [month]);

  const lignes = useMemo(() => fixes.map((x) => {
    const bilanX = etat.bilans.find((b) => b.site_id === x.id) || null;
    const l = lignePresentation({ site: x, bilan: bilanX, prec: etat.precs.find((b) => b.site_id === x.id) || null, movements, petroMovements, recFiges: bilanX && etat.recs ? etat.recs[bilanX.id] : undefined });
    if (l.etat !== "ok") return { site: x, etat: l.etat };
    const v = l.ligne.ventes15, ecart = l.ligne.ecart;
    const taux = v > 0 ? (ecart / v) * 1000 : null;
    const statut = taux === null ? "na" : Math.abs(taux) <= objectif ? "ok" : Math.abs(taux) <= objectif * 1.5 ? "surveiller" : "hors";
    return { site: x, etat: "ok", bilanStatut: l.statut, ventes: v, theo: l.ligne.stockTheorique, phys: l.ligne.stockFin15, ecart, taux, statut };
  }), [fixes, etat, movements, objectif]);
  const ok = lignes.filter((l) => l.etat === "ok");
  const sV = ok.reduce((a, l) => a + l.ventes, 0), sE = ok.reduce((a, l) => a + l.ecart, 0);
  const tauxReseau = sV > 0 ? (sE / sV) * 1000 : null;
  const statutReseau = tauxReseau === null ? "na" : Math.abs(tauxReseau) <= objectif ? "ok" : Math.abs(tauxReseau) <= objectif * 1.5 ? "surveiller" : "hors";
  const hors = ok.filter((l) => l.statut === "hors");
  const sorted = [...ok].filter((l) => l.taux !== null).sort((a, b) => Math.abs(a.taux) - Math.abs(b.taux));
  const col = (st) => (st === "ok" ? C.success : st === "surveiller" ? C.warning : st === "hors" ? C.danger : C.sub);
  const lib = (st) => (st === "ok" ? "Dans l'objectif" : st === "surveiller" ? "À surveiller" : st === "hors" ? "Hors objectif" : "—");
  const fT = (t) => (t === null || t === undefined ? "—" : `${t > 0 ? "+" : ""}${t.toLocaleString("fr-FR", { minimumFractionDigits: 2, maximumFractionDigits: 2 })} ‰`);
  const fS = (n) => `${n > 0 ? "+" : ""}${fmt(n)}`;
  const note = (l) => (l.etat === "absent" ? "Bilan non fait" : "Stock début ou fin manquant");
  const bst = (st) => (st === "valide" ? "Validé" : st === "brouillon" ? "Brouillon" : st === "historique" ? "Historique" : "—");

  const doExcel = () => exportToExcel(`SOMIP_Synthese_reseau_freinte_${month}.xlsx`, [{ name: "Freinte réseau", rows: [
    ...lignes.map((l) => (l.etat === "ok" ? { Site: l.site.name, Bilan: bst(l.bilanStatut), "Ventes 15°C (L)": Math.round(l.ventes), "Stock théorique (L)": Math.round(l.theo), "Stock physique (L)": Math.round(l.phys), "Écart (L)": Math.round(l.ecart), "Freinte (‰)": l.taux === null ? "" : Number(l.taux.toFixed(2)), Statut: lib(l.statut) } : { Site: l.site.name, Bilan: note(l) })),
    { Site: "RÉSEAU", "Ventes 15°C (L)": Math.round(sV), "Écart (L)": Math.round(sE), "Freinte (‰)": tauxReseau === null ? "" : Number(tauxReseau.toFixed(2)), Statut: lib(statutReseau) },
  ] }]);
  const doPdf = () => exportToPdf({
    filename: `SOMIP_Synthese_reseau_freinte_${month}.pdf`, title: "Synthèse réseau — freinte", period: `${PERIOD_TYPE_LABELS.mensuel} — ${month} — objectif ${objectif} ‰`,
    columns: ["Site", "Ventes (L)", "Écart (L)", "Freinte", "Statut"],
    rows: lignes.map((l) => (l.etat === "ok" ? [l.site.name, fmt(l.ventes), fS(l.ecart), fT(l.taux), lib(l.statut)] : [l.site.name, "—", "—", "—", note(l)])),
    totalsRow: ["RÉSEAU", fmt(sV), fS(sE), fT(tauxReseau), lib(statutReseau)],
  });
  return (
    <div>
      <div className="somip-no-print" style={{ marginBottom: 14 }}>
        <Field label="Mois"><input type="month" className="somip-input" style={{ maxWidth: 200 }} value={month} onChange={(e) => e.target.value && setMonth(e.target.value)} /></Field>
      </div>
      <div className="somip-print-area somip-panel" style={{ padding: 18 }} data-testid="synthese-reseau">
        <ReportHeader title="Synthèse réseau — freinte" period={`${PERIOD_TYPE_LABELS.mensuel} — ${month}`} />
        <ReportToolbar onExcel={doExcel} onPdf={doPdf} onPrint={() => window.print()} />
        {etat.loading && <p style={{ color: C.sub }}>Chargement des bilans du mois…</p>}
        {etat.erreur && <p style={{ color: C.danger }}>✖ {etat.erreur}</p>}
        {!etat.loading && !etat.erreur && (<>
          <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(190px, 1fr))", gap: 10, marginBottom: 14 }}>
            <StatCard label="Freinte réseau" value={tauxReseau === null ? "—" : tauxReseau.toLocaleString("fr-FR", { minimumFractionDigits: 2, maximumFractionDigits: 2 })} unit="‰" accent={col(statutReseau)} icon={TrendingDown} />
            <StatCard label="Écart réseau" value={fS(sE)} unit="L" accent={C.orange} icon={Calculator} />
            <StatCard label="Ventes réseau" value={fmt(sV)} unit="L" accent={C.blue} icon={Fuel} />
            <StatCard label="Sites hors objectif" value={`${hors.length} / ${ok.length}`} unit="" accent={hors.length ? C.danger : C.success} icon={AlertTriangle} />
          </div>
          <p style={{ margin: "0 0 12px", fontSize: 12, color: C.sub }}>
            Objectif : ±{objectif} ‰ des ventes (à surveiller jusqu'à ±{(objectif * 1.5).toLocaleString("fr-FR")} ‰). Calculé à partir des Bilans matières du mois ({ok.length} bilan{ok.length > 1 ? "s" : ""} complet{ok.length > 1 ? "s" : ""} sur {lignes.length} sites) : un site sans bilan complet n'entre pas dans le total réseau.
            {sorted.length > 1 && <> Meilleur site : <b style={{ color: C.ink }}>{sorted[0].site.name}</b> ({fT(sorted[0].taux)}) · plus gros écart : <b style={{ color: C.ink }}>{sorted[sorted.length - 1].site.name}</b> ({fT(sorted[sorted.length - 1].taux)}).</>}
          </p>
          <div style={{ overflowX: "auto" }}>
            <table className="somip-table">
              <thead><tr><th>Site</th><th>Bilan</th><th style={{ textAlign: "right" }}>Ventes (L)</th><th style={{ textAlign: "right" }}>Écart (L)</th><th style={{ textAlign: "right" }}>Freinte</th><th>Statut</th></tr></thead>
              <tbody>
                {lignes.length === 0 && <EmptyRow colSpan={6} text="Aucun site." />}
                {lignes.map((l) => l.etat === "ok" ? (
                  <tr key={l.site.id} data-testid={`freinte-${l.site.id}`}>
                    <td style={{ fontWeight: 600 }}>{l.site.name}</td><td style={{ color: C.sub, fontSize: 12 }}>{bst(l.bilanStatut)}</td>
                    <td className="somip-mono" style={{ textAlign: "right" }}>{fmt(l.ventes)}</td>
                    <td className="somip-mono" style={{ textAlign: "right", color: l.ecart < 0 ? C.danger : l.ecart > 0 ? C.success : C.ink }}>{fS(l.ecart)}</td>
                    <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fT(l.taux)}</td>
                    <td><span style={{ color: col(l.statut), fontWeight: 700 }}>● {lib(l.statut)}</span></td>
                  </tr>
                ) : (
                  <tr key={l.site.id}><td style={{ fontWeight: 600 }}>{l.site.name}</td><td colSpan={5} style={{ color: C.sub }}>{note(l)}</td></tr>
                ))}
                <tr data-testid="freinte-reseau" style={{ background: "rgba(242,176,30,0.12)" }}>
                  <td style={{ fontWeight: 800 }}>RÉSEAU</td><td></td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 800 }}>{fmt(sV)}</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 800 }}>{fS(sE)}</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 800 }}>{fT(tauxReseau)}</td>
                  <td><span style={{ color: col(statutReseau), fontWeight: 800 }}>● {lib(statutReseau)}</span></td>
                </tr>
              </tbody>
            </table>
          </div>
        </>)}
      </div>
    </div>
  );
}

/* ---- Tableau de bord récapitulatif des transferts site → site (gasoil, volumes ambiants) ----
   Source : mouvements « transfert » avec site de destination ; envoi et réception rapprochés (jamais comptés deux fois). */
function SiteTransfersRecap({ sites, movements, assignedSiteIds }) {
  const [month, setMonth] = useState(currentMonth());
  const nom = (id) => sites.find((s) => s.id === id)?.name || id;
  const visible = (id) => !(assignedSiteIds || []).length || assignedSiteIds.includes(id);
  const liste = useMemo(() => transfertsEntreSites(movements, month).filter((t) => visible(t.from) || visible(t.to)), [movements, month, assignedSiteIds]); // eslint-disable-line react-hooks/exhaustive-deps
  const total = liste.reduce((a, t) => a + t.quantity, 0);
  const decade = (d) => { const j = Number(d.slice(8, 10)); return j <= 10 ? 1 : j <= 20 ? 2 : 3; };
  const parSite = useMemo(() => {
    const m = {};
    liste.forEach((t) => {
      m[t.from] = m[t.from] || { id: t.from, envoyes: 0, recus: 0, nbE: 0, nbR: 0 };
      m[t.to] = m[t.to] || { id: t.to, envoyes: 0, recus: 0, nbE: 0, nbR: 0 };
      m[t.from].envoyes += t.quantity; m[t.from].nbE += 1; m[t.to].recus += t.quantity; m[t.to].nbR += 1;
    });
    return Object.values(m).sort((a, b) => (b.envoyes + b.recus) - (a.envoyes + a.recus));
  }, [liste]);
  const routes = useMemo(() => {
    const m = {};
    liste.forEach((t) => { const k = `${t.from}>${t.to}`; m[k] = m[k] || { from: t.from, to: t.to, quantity: 0, count: 0 }; m[k].quantity += t.quantity; m[k].count += 1; });
    return Object.values(m).sort((a, b) => b.quantity - a.quantity);
  }, [liste]);
  const parDecade = decadesDuMois(month).map((d) => ({ n: d.n, quantity: liste.filter((t) => t.date >= d.debut && t.date <= d.fin).reduce((a, t) => a + t.quantity, 0), count: liste.filter((t) => t.date >= d.debut && t.date <= d.fin).length }));
  const cote = (t) => (t.saisiEnvoi && t.saisiReception ? "Les deux sites" : t.saisiEnvoi ? `Site expéditeur (${nom(t.from)})` : `Site destinataire (${nom(t.to)})`);

  const doExcel = () => exportToExcel(`SOMIP_Recap_transferts_sites_${month}.xlsx`, [
    { name: "Transferts", rows: liste.map((t) => ({ Date: t.date, De: nom(t.from), Vers: nom(t.to), "Volume (L)": Math.round(t.quantity), "Saisi par": cote(t) })) },
    { name: "Par site", rows: parSite.map((r) => ({ Site: nom(r.id), "Envoyés (L)": Math.round(r.envoyes), "Reçus (L)": Math.round(r.recus), "Effet net (L)": Math.round(r.recus - r.envoyes) })) },
  ]);
  const doPdf = () => exportToPdf({
    filename: `SOMIP_Recap_transferts_sites_${month}.pdf`, title: "Récapitulatif des transferts entre sites", period: `${PERIOD_TYPE_LABELS.mensuel} — ${month}`,
    columns: ["Date", "De", "Vers", "Volume"], rows: liste.map((t) => [t.date, nom(t.from), nom(t.to), `${fmt(t.quantity)} L`]), totalsRow: ["", "", "Total", `${fmt(total)} L`],
  });
  return (
    <div>
      <div className="somip-no-print" style={{ marginBottom: 14 }}>
        <Field label="Mois"><input type="month" className="somip-input" style={{ maxWidth: 200 }} value={month} onChange={(e) => setMonth(e.target.value)} /></Field>
      </div>
      <div className="somip-print-area somip-panel" style={{ padding: 18 }} data-testid="recap-transferts">
        <ReportHeader title="Récapitulatif des transferts entre sites" period={`${PERIOD_TYPE_LABELS.mensuel} — ${month}`} />
        <ReportToolbar onExcel={doExcel} onPdf={doPdf} onPrint={() => window.print()} />
        <div style={{ display: "grid", gridTemplateColumns: "repeat(auto-fit, minmax(180px, 1fr))", gap: 10, marginBottom: 14 }}>
          <StatCard label="Volume transféré" value={fmt(total)} unit="L" accent={C.orange} icon={Truck} />
          <StatCard label="Nombre de transferts" value={String(liste.length)} unit="" accent={C.blue} icon={ArrowRightLeft} />
          {parDecade.map((d) => <StatCard key={d.n} label="Mois entier" value={fmt(d.quantity)} unit={`L · ${d.count}`} accent={C.sub} icon={Clock} />)}
        </div>
        <p style={{ margin: "0 0 12px", fontSize: 12, color: C.sub }}>Chaque transfert est enregistré avec son site de destination et compte automatiquement pour le site qui reçoit dans son Bilan matières. Volumes ambiants.</p>

        <h4 style={{ margin: "14px 0 8px", fontSize: 12, color: C.sub, textTransform: "uppercase", letterSpacing: 0.5 }}>Par site</h4>
        <div style={{ overflowX: "auto" }}>
          <table className="somip-table">
            <thead><tr><th>Site</th><th style={{ textAlign: "right" }}>Envoyés</th><th style={{ textAlign: "right" }}>Reçus</th><th style={{ textAlign: "right" }}>Effet net</th></tr></thead>
            <tbody>
              {parSite.length === 0 && <EmptyRow colSpan={4} text="Aucun transfert ce mois-ci." />}
              {parSite.map((r) => (
                <tr key={r.id}>
                  <td style={{ fontWeight: 600 }}>{nom(r.id)}</td>
                  <td className="somip-mono" style={{ textAlign: "right" }}>{fmt(r.envoyes)} L <span style={{ color: C.sub }}>({r.nbE})</span></td>
                  <td className="somip-mono" style={{ textAlign: "right" }}>{fmt(r.recus)} L <span style={{ color: C.sub }}>({r.nbR})</span></td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700, color: r.recus - r.envoyes >= 0 ? C.success : C.danger }}>{r.recus - r.envoyes > 0 ? "+" : ""}{fmt(r.recus - r.envoyes)} L</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>

        {routes.length > 0 && (<>
          <h4 style={{ margin: "18px 0 8px", fontSize: 12, color: C.sub, textTransform: "uppercase", letterSpacing: 0.5 }}>Par trajet</h4>
          <div style={{ display: "flex", gap: 8, flexWrap: "wrap" }}>
            {routes.map((r, i) => (
              <div key={i} style={{ background: C.bg, border: `1px solid ${C.border}`, borderRadius: 8, padding: "8px 12px", fontSize: 12.5 }}>
                <span style={{ fontWeight: 600, color: C.ink }}>{nom(r.from)} → {nom(r.to)}</span>
                <span style={{ color: C.sub }}> — {r.count} — </span>
                <span className="somip-mono" style={{ fontWeight: 700, color: C.orange }}>{fmt(r.quantity)} L</span>
              </div>
            ))}
          </div>
        </>)}

        <h4 style={{ margin: "18px 0 8px", fontSize: 12, color: C.sub, textTransform: "uppercase", letterSpacing: 0.5 }}>Détail</h4>
        <div style={{ overflowX: "auto" }}>
          <table className="somip-table">
            <thead><tr><th>Date</th><th>De</th><th>Vers</th><th style={{ textAlign: "right" }}>Volume</th><th>Saisi par</th></tr></thead>
            <tbody>
              {liste.length === 0 && <EmptyRow colSpan={5} text="Aucun transfert ce mois-ci." />}
              {liste.map((t, i) => (
                <tr key={i}>
                  <td className="somip-mono">{t.date}</td><td style={{ fontWeight: 600 }}>{nom(t.from)}</td><td style={{ fontWeight: 600 }}>{nom(t.to)}</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(t.quantity)} L</td>
                  <td style={{ color: C.sub, fontSize: 12 }}>{cote(t)}</td>
                </tr>
              ))}
              {liste.length > 0 && <tr><td colSpan={3} style={{ fontWeight: 700 }}>Total</td><td className="somip-mono" style={{ textAlign: "right", fontWeight: 700, color: C.orange }}>{fmt(total)} L</td><td></td></tr>}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

function TransfersReport({ sites, movements, truckAssignments }) {
  const [month, setMonth] = useState(currentMonth());
  const monthStartD = `${month}-01`;
  const monthEndD = (() => { const d = new Date(month + "-01"); d.setMonth(d.getMonth() + 1); d.setDate(d.getDate() - 1); return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`; })();

  const transfers = movements.filter((m) => m.type === "sortie_camion" && m.camion && m.date >= monthStartD && m.date <= monthEndD)
    .map((m) => {
      const label = transferLabel(sites, truckAssignments || [], m.camion, m.siteId, m.date);
      if (!label) return null;
      return { date: m.date, camion: sites.find((s) => s.id === m.camion)?.name || m.camion, label, quantity: m.quantity };
    }).filter(Boolean).sort((a, b) => (a.date < b.date ? 1 : -1));
  const totalTransfers = transfers.reduce((a, t) => a + t.quantity, 0);
  const transfersByRoute = Object.values(
    transfers.reduce((acc, t) => {
      if (!acc[t.label]) acc[t.label] = { label: t.label, quantity: 0, count: 0 };
      acc[t.label].quantity += t.quantity;
      acc[t.label].count += 1;
      return acc;
    }, {})
  ).sort((a, b) => b.quantity - a.quantity);

  const doExcel = () => exportToExcel(`SOMIP_Transferts_${month}.xlsx`, [{
    name: "Transferts", rows: transfers.map((t) => ({ Date: t.date, Camion: t.camion, Détail: t.label, "Quantité (L)": Math.round(t.quantity) })),
  }]);
  const doPdf = () => exportToPdf({
    filename: `SOMIP_Transferts_${month}.pdf`,
    title: "Transferts entre sites",
    period: `${PERIOD_TYPE_LABELS.mensuel} — ${month}`,
    columns: ["Date", "Camion", "Détail", "Quantité"],
    rows: transfers.map((t) => [t.date, t.camion, t.label, `${fmt(t.quantity)} L`]),
    totalsRow: ["", "", "Total", `${fmt(totalTransfers)} L`],
  });

  return (
    <div>
      <div className="somip-no-print" style={{ marginBottom: 14 }}>
        <Field label="Mois"><input type="month" className="somip-input" style={{ maxWidth: 200 }} value={month} onChange={(e) => setMonth(e.target.value)} /></Field>
      </div>
      <div className="somip-print-area somip-panel" style={{ padding: 18 }}>
        <ReportHeader title="Transferts entre sites" period={`${PERIOD_TYPE_LABELS.mensuel} — ${month}`} />
        <ReportToolbar onExcel={doExcel} onPdf={doPdf} onPrint={() => window.print()} />
        <StatCard label="Total transféré" value={fmt(totalTransfers)} unit="L" accent={C.orange} icon={Truck} />
        <p style={{ margin: "14px 0 0", fontSize: 12, color: C.sub }}>Camion chargé sur un site différent de celui où il est normalement affecté (secours, panne...). La réception a été ajoutée automatiquement côté camion.</p>

        {transfersByRoute.length > 1 && (
          <div style={{ display: "flex", gap: 8, flexWrap: "wrap", margin: "14px 0" }}>
            {transfersByRoute.map((r, i) => (
              <div key={i} style={{ background: C.bg, borderRadius: 8, padding: "8px 12px", fontSize: 12.5 }}>
                <span style={{ fontWeight: 600, color: C.ink }}>{r.label}</span>
                <span style={{ color: C.sub }}> — {r.count} transfert{r.count > 1 ? "s" : ""} — </span>
                <span className="somip-mono" style={{ fontWeight: 700, color: C.orange }}>{fmt(r.quantity)} L</span>
              </div>
            ))}
          </div>
        )}

        <div style={{ overflowX: "auto", marginTop: 16 }}>
          <table className="somip-table">
            <thead><tr><th>Date</th><th>Camion</th><th>Détail</th><th style={{ textAlign: "right" }}>Quantité</th></tr></thead>
            <tbody>
              {transfers.length === 0 && <EmptyRow colSpan={4} text="Aucun transfert ce mois-ci." />}
              {transfers.map((t, i) => (
                <tr key={i}>
                  <td className="somip-mono">{t.date}</td>
                  <td style={{ fontWeight: 600 }}>{t.camion}</td>
                  <td style={{ color: C.orange, fontWeight: 600 }}>{t.label}</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(t.quantity)} L</td>
                </tr>
              ))}
              {transfers.length > 0 && (
                <tr>
                  <td colSpan={3} style={{ fontWeight: 700 }}>Total</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700, color: C.orange }}>{fmt(totalTransfers)} L</td>
                </tr>
              )}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

/* ---- Transferts entre camions laitiers : contrôle « envoyé » / « reçu » ---- */
// Chaque camion saisit son côté du transfert (envoyé : stock −, reçu : stock +). Ce rapport rapproche les deux côtés
// (même date, même couple de camions) et signale tout écart ou côté manquant, avant qu'il ne fausse le gain/perte d'un camion.
function TruckTransfersReport({ sites, movements }) {
  const [month, setMonth] = useState(currentMonth());
  const monthStartD = `${month}-01`;
  const monthEndD = (() => { const d = new Date(month + "-01"); d.setMonth(d.getMonth() + 1); d.setDate(d.getDate() - 1); return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`; })();
  const nom = (id) => sites.find((s) => s.id === id)?.name || id;
  const lignesMap = {};
  movements.filter((m) => m.type === "transfert_camion" && m.relatedSiteId && m.date >= monthStartD && m.date <= monthEndD).forEach((m) => {
    const envoi = m.delta < 0; // ce camion envoie
    const de = envoi ? m.siteId : m.relatedSiteId, vers = envoi ? m.relatedSiteId : m.siteId;
    const key = `${m.date}|${de}|${vers}`;
    if (!lignesMap[key]) lignesMap[key] = { date: m.date, de, vers, envoye: 0, recu: 0, aEnvoi: false, aRecu: false };
    if (envoi) { lignesMap[key].envoye += m.quantity; lignesMap[key].aEnvoi = true; } else { lignesMap[key].recu += m.quantity; lignesMap[key].aRecu = true; }
  });
  const lignes = Object.values(lignesMap).map((l) => ({
    ...l,
    controle: !l.aEnvoi ? "Envoi non saisi" : !l.aRecu ? "Réception non saisie" : Math.abs(l.envoye - l.recu) < 0.5 ? "OK" : `Écart ${l.recu - l.envoye > 0 ? "+" : "−"}${fmt(Math.abs(l.recu - l.envoye))} L`,
    ok: l.aEnvoi && l.aRecu && Math.abs(l.envoye - l.recu) < 0.5,
  })).sort((a, b) => (a.date < b.date ? 1 : -1));
  const totalEnvoye = lignes.reduce((a, l) => a + l.envoye, 0), totalRecu = lignes.reduce((a, l) => a + l.recu, 0);
  const aVerifier = lignes.filter((l) => !l.ok).length;
  const doExcel = () => exportToExcel(`SOMIP_Transferts_camions_${month}.xlsx`, [{ name: "Transferts camions", rows: lignes.map((l) => ({ Date: l.date, "Camion donneur": nom(l.de), "Camion receveur": nom(l.vers), "Envoyé (L)": Math.round(l.envoye), "Reçu (L)": Math.round(l.recu), Contrôle: l.controle })) }]);
  const doPdf = () => exportToPdf({
    filename: `SOMIP_Transferts_camions_${month}.pdf`, title: "Transferts entre camions laitiers", period: `${PERIOD_TYPE_LABELS.mensuel} — ${month}`,
    columns: ["Date", "Camion donneur", "Camion receveur", "Envoyé", "Reçu", "Contrôle"],
    rows: lignes.map((l) => [l.date, nom(l.de), nom(l.vers), `${fmt(l.envoye)} L`, `${fmt(l.recu)} L`, l.controle]),
    totalsRow: ["", "", "Total", `${fmt(totalEnvoye)} L`, `${fmt(totalRecu)} L`, aVerifier ? `${aVerifier} à vérifier` : "OK"],
  });
  return (
    <div>
      <div className="somip-no-print" style={{ marginBottom: 14 }}>
        <Field label="Mois"><input type="month" className="somip-input" style={{ maxWidth: 200 }} value={month} onChange={(e) => setMonth(e.target.value)} /></Field>
      </div>
      <div className="somip-print-area somip-panel" style={{ padding: 18 }}>
        <ReportHeader title="Transferts entre camions laitiers" period={`${PERIOD_TYPE_LABELS.mensuel} — ${month}`} />
        <ReportToolbar onExcel={doExcel} onPdf={doPdf} onPrint={() => window.print()} />
        <div style={{ display: "flex", gap: 12, flexWrap: "wrap" }}>
          <StatCard label="Total envoyé" value={fmt(totalEnvoye)} unit="L" accent={C.orange} icon={Truck} />
          <StatCard label="Total reçu" value={fmt(totalRecu)} unit="L" accent={C.success} icon={Truck} />
          <StatCard label="Transferts à vérifier" value={String(aVerifier)} accent={aVerifier ? C.danger : C.success} icon={Truck} />
        </div>
        <p style={{ margin: "14px 0 0", fontSize: 12, color: C.sub }}>Chaque camion saisit son côté du transfert dans la Saisie journalière (« Envoyé à » ou « Reçu de »). Un transfert est conforme quand l'envoi et la réception existent le même jour et portent la même quantité ; sinon il fausse le gain/perte de l'un des deux camions.</p>
        <div style={{ overflowX: "auto", marginTop: 16 }}>
          <table className="somip-table" data-testid="tc-table">
            <thead><tr><th>Date</th><th>Camion donneur</th><th>Camion receveur</th><th style={{ textAlign: "right" }}>Envoyé</th><th style={{ textAlign: "right" }}>Reçu</th><th>Contrôle</th></tr></thead>
            <tbody>
              {lignes.length === 0 && <EmptyRow colSpan={6} text="Aucun transfert entre camions ce mois-ci." />}
              {lignes.map((l, i) => (
                <tr key={i} data-testid={`tc-ligne-${i}`}>
                  <td className="somip-mono">{l.date}</td><td style={{ fontWeight: 600 }}>{nom(l.de)}</td><td style={{ fontWeight: 600 }}>{nom(l.vers)}</td>
                  <td className="somip-mono" style={{ textAlign: "right" }}>{l.aEnvoi ? `${fmt(l.envoye)} L` : "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right" }}>{l.aRecu ? `${fmt(l.recu)} L` : "—"}</td>
                  <td style={{ fontWeight: 700, color: l.ok ? C.success : C.danger }}>{l.ok ? "✔ OK" : `⚠ ${l.controle}`}</td>
                </tr>
              ))}
              {lignes.length > 0 && (
                <tr><td colSpan={3} style={{ fontWeight: 700 }}>Total</td><td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(totalEnvoye)} L</td><td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(totalRecu)} L</td><td></td></tr>
              )}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

/* ---- Synthèse des retours cuve et chargements camions, avec recherche ---- */
function RetoursChargementsReport({ sites, movements, assignedSiteIds }) {
  const monthStart = `${currentMonth()}-01`;
  const [start, setStart] = useState(monthStart);
  const [end, setEnd] = useState(todayStr());
  const [typeFilter, setTypeFilter] = useState("all"); // all | retour | chargement
  const [search, setSearch] = useState("");
  const scopedIds = assignedSiteIds?.length ? new Set(assignedSiteIds) : null;

  const rows = movements
    .filter((m) => (m.type === "retour_cuve_camion" || m.type === "sortie_camion") && (m.product || "gasoil") === "gasoil" && m.date >= start && m.date <= end)
    .filter((m) => !scopedIds || scopedIds.has(m.siteId) || (m.camion && scopedIds.has(m.camion)))
    .map((m) => {
      const isRetour = m.type === "retour_cuve_camion";
      const camionName = isRetour ? (sites.find((s) => s.id === m.siteId)?.name || m.siteId) : (sites.find((s) => s.id === m.camion)?.name || m.camion || "—");
      const detail = isRetour ? (m.destination || "—") : (sites.find((s) => s.id === m.siteId)?.name || m.siteId);
      return { date: m.date, type: isRetour ? "Retour cuve" : "Chargement", camion: camionName, detail, quantity: m.quantity };
    })
    .filter((r) => typeFilter === "all" || (typeFilter === "retour" && r.type === "Retour cuve") || (typeFilter === "chargement" && r.type === "Chargement"))
    .filter((r) => !search.trim() || `${r.camion} ${r.detail}`.toLowerCase().includes(search.trim().toLowerCase()))
    .sort((a, b) => (a.date < b.date ? 1 : -1));

  const totalRetour = rows.filter((r) => r.type === "Retour cuve").reduce((a, r) => a + r.quantity, 0);
  const totalChargement = rows.filter((r) => r.type === "Chargement").reduce((a, r) => a + r.quantity, 0);

  const doExcel = () => exportToExcel(`SOMIP_Retours_Chargements_${start}_${end}.xlsx`, [{
    name: "Retours-Chargements", rows: rows.map((r) => ({ Date: r.date, Type: r.type, Camion: r.camion, "Site / Détail": r.detail, "Quantité (L)": Math.round(r.quantity) })),
  }]);
  const doPdf = () => exportToPdf({
    filename: `SOMIP_Retours_Chargements_${start}_${end}.pdf`,
    title: "Synthèse — Retours cuve & Chargements camions",
    period: `Du ${start} au ${end}`,
    columns: ["Date", "Type", "Camion", "Site / Détail", "Quantité"],
    rows: rows.map((r) => [r.date, r.type, r.camion, r.detail, `${fmt(r.quantity)} L`]),
    totalsRow: ["", "", "", "Total", `Retours ${fmt(totalRetour)} L — Chargements ${fmt(totalChargement)} L`],
  });

  return (
    <div>
      <div className="somip-no-print" style={{ marginBottom: 14, display: "flex", gap: 12, flexWrap: "wrap", alignItems: "flex-end" }}>
        <Field label="Du"><input type="date" className="somip-input" style={{ maxWidth: 170 }} value={start} onChange={(e) => setStart(e.target.value)} /></Field>
        <Field label="Au"><input type="date" className="somip-input" style={{ maxWidth: 170 }} value={end} onChange={(e) => setEnd(e.target.value)} /></Field>
        <Field label="Type">
          <select className="somip-select" style={{ maxWidth: 180 }} value={typeFilter} onChange={(e) => setTypeFilter(e.target.value)}>
            <option value="all">Tous</option>
            <option value="retour">Retour cuve</option>
            <option value="chargement">Chargement</option>
          </select>
        </Field>
        <Field label="Rechercher (camion, site...)"><input className="somip-input" style={{ maxWidth: 220 }} value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Ex : JL232AA, Prehomo..." /></Field>
      </div>
      <div className="somip-print-area somip-panel" style={{ padding: 18 }}>
        <ReportHeader title="Synthèse — Retours cuve & Chargements camions" period={`Du ${start} au ${end}`} />
        <ReportToolbar onExcel={doExcel} onPdf={doPdf} onPrint={() => window.print()} />
        <div style={{ display: "flex", gap: 10, marginBottom: 16, flexWrap: "wrap" }}>
          <StatCard label="Total Retours cuve" value={fmt(totalRetour)} unit="L" accent={C.blue} icon={RotateCcw} />
          <StatCard label="Total Chargements" value={fmt(totalChargement)} unit="L" accent={C.orange} icon={Truck} />
        </div>
        <div style={{ overflowX: "auto" }}>
          <table className="somip-table">
            <thead><tr><th>Date</th><th>Type</th><th>Camion</th><th>Site / Détail</th><th style={{ textAlign: "right" }}>Quantité</th></tr></thead>
            <tbody>
              {rows.length === 0 && <EmptyRow colSpan={5} text="Aucun résultat pour ces critères." />}
              {rows.map((r, i) => (
                <tr key={i}>
                  <td className="somip-mono">{r.date}</td>
                  <td><Badge color={r.type === "Retour cuve" ? C.blue : C.orange}>{r.type}</Badge></td>
                  <td style={{ fontWeight: 600 }}>{r.camion}</td>
                  <td style={{ color: C.sub }}>{r.detail}</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(r.quantity)} L</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  );
}

function DeliveryNotesReport({ sites, movements, assignedSiteIds, canManage, editMovementTempDensite }) {
  const [filterSite, setFilterSite] = useState("all");
  const [start, setStart] = useState("");
  const [end, setEnd] = useState("");
  const [search, setSearch] = useState("");
  // Ajout / correction de la température et de la densité d'un bon (Superviseur uniquement : même
  // règle que dans la Saisie journalière, contrôlée aussi par la base de données).
  const [editingId, setEditingId] = useState(null);
  const [form, setForm] = useState({ temperatureC: "", densiteObservee: "" });
  const startEdit = (m) => {
    setEditingId(m.id);
    setForm({ temperatureC: m.temperatureSite !== undefined && m.temperatureSite !== null ? String(m.temperatureSite) : "", densiteObservee: m.densiteSite !== undefined && m.densiteSite !== null ? String(m.densiteSite) : "" });
  };
  const saveEdit = () => {
    editMovementTempDensite({ id: editingId, temperatureC: form.temperatureC, densiteObservee: form.densiteObservee });
    setEditingId(null);
  };
  // Un bon de livraison concerne la réception de carburant d'un SITE ; les camions n'en ont pas
  // (leur « réception » est un simple chargement à une station), ils sont donc exclus ici.
  const fixedSiteIds = new Set(sites.filter((s) => !s.isMobile).map((s) => s.id));
  const selectableSites = sites.filter((s) => !s.isMobile && (!assignedSiteIds?.length || assignedSiteIds.includes(s.id)));

  const rows = movements
    .filter((m) => m.type === "reception" && fixedSiteIds.has(m.siteId))
    .filter((m) => !assignedSiteIds?.length || assignedSiteIds.includes(m.siteId))
    .filter((m) => filterSite === "all" || m.siteId === filterSite)
    .filter((m) => (!start || m.date >= start) && (!end || m.date <= end))
    .filter((m) => !search.trim() || (m.ref || "").toLowerCase().includes(search.trim().toLowerCase()))
    .sort((a, b) => (a.date < b.date ? 1 : (a.date > b.date ? -1 : (a.createdAt || "").localeCompare(b.createdAt || ""))));

  const productLabel = (m) => PRODUCTS.find((p) => p.id === (m.product || "gasoil"))?.label || m.product;
  // Température et densité saisies avec la réception (absentes pour les lubrifiants ou si non saisies).
  const hasVal = (v) => v !== undefined && v !== null && v !== "" && Number.isFinite(Number(v));
  const fmtTemp = (v) => (hasVal(v) ? `${Number(v).toLocaleString("fr-FR", { maximumFractionDigits: 1 })} °C` : "—");
  const fmtDens = (v) => (hasVal(v) ? Number(v).toLocaleString("fr-FR", { maximumFractionDigits: 4 }) : "—");
  // Mesure affichée et utilisée pour le 15°C : celle saisie AVEC le bon (prélevée sur site) quand elle existe ; sinon l'ANCIENNE température/densité
  // enregistrée avec la réception (mesure du jour, valable à la fois pour les bons et les mouvements du jour), conservée telle quelle.
  const mesureEff = (m) => (aMesureSite(m) ? { t: m.temperatureSite, d: m.densiteSite, origine: "site" } : (hasVal(m.temperatureC) || hasVal(m.densiteObservee)) ? { t: m.temperatureC, d: m.densiteObservee, origine: "ancienne" } : { t: undefined, d: undefined, origine: null });
  const origineLabel = (m) => { const o = mesureEff(m).origine; return o === "site" ? "Saisie avec le bon" : o === "ancienne" ? "Ancienne saisie (mesure du jour)" : "—"; };

  const doExcel = () => exportToExcel(`SOMIP_Bons_Livraison.xlsx`, [{
    name: "Bons de livraison", rows: rows.map((m) => ({
      Date: m.date, Site: sites.find((s) => s.id === m.siteId)?.name || m.siteId, Produit: productLabel(m),
      "N° Bon": m.ref || "", "Quantité (L)": Math.round(m.quantity), "Quantité 15°C (L)": m.volumeCorrige15 ? Math.round(m.volumeCorrige15) : "",
      "Température (°C)": hasVal(mesureEff(m).t) ? Number(mesureEff(m).t) : "", "Densité": hasVal(mesureEff(m).d) ? Number(mesureEff(m).d) : "", "Origine de la mesure": origineLabel(m), "Mesure site manquante": receptionSansMesureSite(m) ? "oui" : "",
    })),
  }]);

  const doPdf = () => exportToPdf({
    filename: "SOMIP_Bons_Livraison.pdf",
    title: "Registre des bons de livraison",
    period: start || end ? `Du ${start || "…"} au ${end || "…"}` : "Toutes les réceptions",
    columns: ["Date", "Site", "Produit", "N° Bon", "Quantité", "Quantité 15°C", "Température", "Densité", "Mesure"],
    rows: rows.map((m) => [
      m.date, sites.find((s) => s.id === m.siteId)?.name || m.siteId, productLabel(m),
      m.ref || "—", `+${fmt(m.quantity)} L`, m.volumeCorrige15 ? `${fmt(m.volumeCorrige15)} L` : "—",
      fmtTemp(mesureEff(m).t), fmtDens(mesureEff(m).d), `${origineLabel(m)}${receptionSansMesureSite(m) ? " — mesure site manquante" : ""}`,
    ]),
  });

  return (
    <div>
      <div className="somip-no-print" style={{ marginBottom: 14, display: "flex", gap: 12, flexWrap: "wrap" }}>
        <Field label="Rechercher un N° de bon"><input className="somip-input" style={{ maxWidth: 220 }} value={search} onChange={(e) => setSearch(e.target.value)} placeholder="Ex : BL-2451" /></Field>
        <Field label="Site">
          <select className="somip-select" style={{ maxWidth: 240 }} value={filterSite} onChange={(e) => setFilterSite(e.target.value)}>
            <option value="all">Tous les sites</option>
            {selectableSites.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
          </select>
        </Field>
        <Field label="Du (optionnel)"><input type="date" className="somip-input" style={{ maxWidth: 180 }} value={start} onChange={(e) => setStart(e.target.value)} /></Field>
        <Field label="Au (optionnel)"><input type="date" className="somip-input" style={{ maxWidth: 180 }} value={end} onChange={(e) => setEnd(e.target.value)} /></Field>
      </div>
      <div className="somip-print-area somip-panel" style={{ padding: 18 }}>
        <ReportHeader title="Registre des bons de livraison" period={start || end ? `Du ${start || "…"} au ${end || "…"}` : "Toutes les réceptions"} />
        <ReportToolbar onExcel={doExcel} onPdf={doPdf} onPrint={() => window.print()} />
        <div style={{ overflowX: "auto" }}>
          <table className="somip-table">
            <thead><tr><th>Date</th><th>Site</th><th>Produit</th><th>N° Bon</th><th style={{ textAlign: "right" }}>Quantité</th><th style={{ textAlign: "right" }}>Quantité 15°C</th><th style={{ textAlign: "right" }}>Température</th><th style={{ textAlign: "right" }}>Densité</th><th>Mesure</th>{canManage && <th className="somip-no-print" />}</tr></thead>
            <tbody>
              {rows.length === 0 && <EmptyRow colSpan={canManage ? 10 : 9} text="Aucune réception trouvée." />}
              {rows.map((m) => {
                // Température et densité n'existent que pour le gasoil (pas pour les lubrifiants).
                const editable = canManage && !!editMovementTempDensite && (m.product || "gasoil") === "gasoil";
                const editing = editable && editingId === m.id;
                const densNum = Number(form.densiteObservee);
                const densOutOfRange = editing && form.densiteObservee !== "" && Number.isFinite(densNum) && (densNum < VCF_MIN_DENSITY || densNum > VCF_MAX_DENSITY);
                return (
                <tr key={m.id}>
                  <td className="somip-mono">{m.date}</td>
                  <td style={{ fontWeight: 600 }}>{sites.find((s) => s.id === m.siteId)?.name || m.siteId}</td>
                  <td>{productLabel(m)}</td>
                  <td className="somip-mono" style={{ fontWeight: 700, color: C.blue }}>{m.ref || "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: C.success, fontWeight: 600 }}>+{fmt(m.quantity)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: C.sub }} data-testid={`bl-q15-${m.id}`}>{m.volumeCorrige15 ? `${fmt(m.volumeCorrige15)} L` : "—"}</td>
<td className="somip-mono" style={{ textAlign: "right" }} data-testid={`bl-temp-${m.id}`}>
{editing
? <input type="number" step="0.1" className="somip-input somip-no-print" style={{ width: 80, padding: "4px 6px", fontSize: 12, textAlign: "right" }} placeholder="°C site" value={form.temperatureC} onChange={(e) => setForm({ ...form, temperatureC: e.target.value })} />
: fmtTemp(mesureEff(m).t)}
</td>
<td className="somip-mono" style={{ textAlign: "right" }} data-testid={`bl-dens-${m.id}`}>
{editing
? <input type="number" step="0.1" className="somip-input somip-no-print" style={{ width: 110, padding: "4px 6px", fontSize: 12, textAlign: "right" }} placeholder="kg/m³ site" value={form.densiteObservee} onChange={(e) => setForm({ ...form, densiteObservee: e.target.value })} />
: fmtDens(mesureEff(m).d)}
{editing && densOutOfRange && <span className="somip-no-print" style={{ display: "block", fontSize: 10.5, color: C.warning, fontWeight: 600 }}>Hors plage ({VCF_MIN_DENSITY}–{VCF_MAX_DENSITY} kg/m³) : pas de correction à 15°C</span>}
{editing && avertissementsMesureSite(form.temperatureC, form.densiteObservee).map((w, k) => <span key={k} className="somip-no-print" style={{ display: "block", fontSize: 10.5, color: C.warning, fontWeight: 600, maxWidth: 220, whiteSpace: "normal", textAlign: "right" }}>⚠ {w}</span>)}
</td>
<td style={{ fontSize: 11.5 }} data-testid={`bl-mesure-${m.id}`}>{origineLabel(m)}{receptionSansMesureSite(m) && <> <PastilleMesureManquante /></>}</td>
                  {canManage && (
                    <td className="somip-no-print" style={{ textAlign: "right", whiteSpace: "nowrap" }}>
                      {editing && (
                        <>
                          <button onClick={saveEdit} style={{ border: "none", background: C.blue, color: "#fff", borderRadius: 5, padding: "4px 8px", fontSize: 11, cursor: "pointer", marginRight: 6 }}>OK</button>
                          <button onClick={() => setEditingId(null)} style={{ border: "none", background: "none", color: C.sub, cursor: "pointer", fontSize: 11 }}>Annuler</button>
                        </>
                      )}
                      {!editing && editable && (
                        <button onClick={() => startEdit(m)} title="Ajouter ou corriger la température et la densité" style={{ border: "none", background: "none", cursor: "pointer", padding: 4, display: "inline-flex" }}>
                          <Pencil size={13} color={C.blue} />
                        </button>
                      )}
                    </td>
                  )}
                </tr>
                );
              })}
            </tbody>
          </table>
        </div>
        <p style={{ marginTop: 14, fontSize: 11, color: C.sub }}>
          {rows.length} bon(s) listé(s) — réceptions des sites uniquement (les camions n'ont pas de bon de livraison). Température et densité : celles prélevées sur site et saisies avec le bon quand elles existent (« Saisie avec le bon »), sinon l'ancienne température/densité enregistrée avec la réception (« Ancienne saisie »), conservée telle quelle ; elles servent au calcul de la quantité à 15°C. Une pastille orange signale un bon sans mesure saisie avec le bon : il reste valable.{canManage && " Pour compléter ou corriger la mesure site, utilise le crayon à droite de la ligne : la quantité à 15°C est recalculée."}
        </p>
      </div>
    </div>
  );
}

/* ---- Synthèse journalière du mois — Lubrifiants (une ligne par jour, esprit Excel) ---- */
function LubricantMonthlyLedgerReport({ sites, movements, inventaires, productStocks, assignedSiteIds }) {
  const selectableLubSiteIds = assignedSiteIds?.length ? LUBRICANT_SITE_IDS.filter((id) => assignedSiteIds.includes(id)) : LUBRICANT_SITE_IDS;
  const [siteId, setSiteId] = useState(selectableLubSiteIds[0]);
  const [productId, setProductId] = useState(LUBRICANTS[0].id);
  const [month, setMonth] = useState(currentMonth());
  const site = sites.find((s) => s.id === siteId);
  const lub = LUBRICANTS.find((l) => l.id === productId);
  const productStockEntry = productStocks.find((p) => p.siteId === siteId && p.product === productId);
  const bounds = monthBounds(month);

  const days = [];
  if (site && lub) {
    let cur = new Date(bounds.start);
    const end = new Date(bounds.end);
    while (cur <= end) {
      const d = `${cur.getFullYear()}-${pad2(cur.getMonth() + 1)}-${pad2(cur.getDate())}`;
      const stockDebut = stockBeforeDateProduct(productStockEntry?.stockInitial || 0, movements, siteId, productId, d, inventaires);
      const dayMovs = movements.filter((m) => m.siteId === siteId && (m.product || "gasoil") === productId && m.date === d);
      const reception = sumQty(dayMovs, ["reception"]);
      const ventes = sumQty(dayMovs, ["sortie"]);
      const stockTheorique = stockDebut + reception - ventes;
      const indexLabel = indexPairsLabel(dayMovs, ["sortie"]);
      const inv = pickLatestInv(inventaires.filter((i) => i.siteId === siteId && (i.product || "gasoil") === productId && i.date === d));
      const stockJauge = inv ? inv.stockPhysique : null;
      days.push({ date: d, stockDebut, reception, ventes, indexLabel, stockTheorique, stockJauge, ecart: stockJauge !== null ? stockJauge - stockTheorique : null });
      cur.setDate(cur.getDate() + 1);
    }
  }

  const totalReception = days.reduce((a, d) => a + d.reception, 0);
  const totalVentes = days.reduce((a, d) => a + d.ventes, 0);
  const daysWithJauge = days.filter((d) => d.stockJauge !== null);
  const lastDayWithJauge = daysWithJauge.length ? daysWithJauge[daysWithJauge.length - 1] : null;
  const firstDay = days[0] || null;
  const lastDay = days[days.length - 1] || null;
  const ecartCumule = daysWithJauge.reduce((a, d) => a + (d.ecart || 0), 0);

  const doExcel = () => exportToExcel(`SOMIP_Synthese_${lub?.label || ""}_${site?.code || ""}_${month}.xlsx`, [{
    name: "Synthèse", rows: days.map((d) => ({
      Date: d.date, "Stock début (L)": Math.round(d.stockDebut), "Réception (L)": Math.round(d.reception), "Ventes (L)": Math.round(d.ventes),
      "Index (compteur)": d.indexLabel || "",
      "Stock théorique (L)": Math.round(d.stockTheorique), "Stock jauge (L)": d.stockJauge !== null ? Math.round(d.stockJauge) : "",
      "Gain/Perte (L)": d.ecart !== null ? Math.round(d.ecart) : "",
    })),
  }]);

  return (
    <div>
      <div className="somip-no-print" style={{ marginBottom: 14, display: "flex", gap: 12, flexWrap: "wrap" }}>
        <Field label="Site">
          <select className="somip-select" style={{ maxWidth: 200 }} value={siteId} onChange={(e) => setSiteId(e.target.value)}>
            {selectableLubSiteIds.map((id) => <option key={id} value={id}>{sites.find((s) => s.id === id)?.name || id}</option>)}
          </select>
        </Field>
        <Field label="Produit">
          <select className="somip-select" style={{ maxWidth: 200 }} value={productId} onChange={(e) => setProductId(e.target.value)}>
            {LUBRICANTS.map((l) => <option key={l.id} value={l.id}>{lubLabel(siteId, l.id, productStocks)}</option>)}
          </select>
        </Field>
        <Field label="Mois"><input type="month" className="somip-input" style={{ maxWidth: 200 }} value={month} onChange={(e) => setMonth(e.target.value)} /></Field>
      </div>

      {site && lub && (
        <div className="somip-panel" style={{ padding: 18, marginBottom: 16 }}>
          <h4 style={{ margin: "0 0 12px", fontSize: 13 }}>Cumul du mois — {site.name} — {lubLabel(siteId, productId, productStocks)}</h4>
          <div style={{ display: "flex", gap: 10, flexWrap: "wrap" }}>
            <MiniStat label="Stock début (1er jour)" value={firstDay ? `${fmt(firstDay.stockDebut)} L` : "—"} />
            <MiniStat label="Total Réceptions" value={`+${fmt(totalReception)} L`} color={C.success} />
            <MiniStat label="Total Ventes" value={`${fmt(totalVentes)} L`} />
            <MiniStat label="Stock théorique (dernier jour)" value={lastDay ? `${fmt(lastDay.stockTheorique)} L (≈ ${fmt(lastDay.stockTheorique * lub.densite)} kg)` : "—"} bold />
            <MiniStat label="Stock jauge (dernière mesure)" value={lastDayWithJauge ? `${fmt(lastDayWithJauge.stockJauge)} L (${lastDayWithJauge.date})` : "—"} bold />
            <MiniStat label="Gain/Perte cumulé" value={daysWithJauge.length ? `${ecartCumule >= 0 ? "+" : ""}${fmt(ecartCumule)} L` : "—"} color={ecartCumule < 0 ? C.danger : ecartCumule > 0 ? C.success : undefined} />
          </div>
          {!productStockEntry && <p style={{ margin: "10px 0 0", fontSize: 11.5, color: C.warning }}>Capacité/stock initial non configuré pour ce produit — définis-le sur la page Sites.</p>}
        </div>
      )}

      <div className="somip-print-area somip-panel" style={{ padding: 18 }}>
        <ReportHeader title={`Synthèse journalière — ${site?.name || ""} — ${lub?.label || ""}`} period={`Mois de ${bounds.start} au ${bounds.end}`} />
        <ReportToolbar onExcel={doExcel} onPrint={() => window.print()} />
        <div style={{ overflowX: "auto" }}>
          <table className="somip-table">
            <thead>
              <tr>
                <th>Date</th><th style={{ textAlign: "right" }}>Stock début</th>
                <th style={{ textAlign: "right" }}>Réception</th><th style={{ textAlign: "right" }}>Ventes</th>
                <th>Index (compteur)</th>
                <th style={{ textAlign: "right" }}>Stock théorique</th><th style={{ textAlign: "right" }}>Stock jauge</th>
                <th style={{ textAlign: "right" }}>Gain/Perte</th>
              </tr>
            </thead>
            <tbody>
              {days.length === 0 && <EmptyRow colSpan={8} text="Sélectionne un site et un produit." />}
              {days.map((d) => (
                <tr key={d.date}>
                  <td className="somip-mono" style={{ fontWeight: 600 }}>{d.date}</td>
                  <td className="somip-mono" style={{ textAlign: "right" }}>{fmt(d.stockDebut)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: d.reception ? C.success : C.sub }}>{d.reception ? `+${fmt(d.reception)} L` : "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", color: d.ventes ? C.ink : C.sub, fontWeight: d.ventes ? 600 : 400 }}>{d.ventes ? `${fmt(d.ventes)} L` : "—"}</td>
                  <td className="somip-mono" style={{ fontSize: 12, color: C.sub }}>{d.indexLabel || "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{fmt(d.stockTheorique)} L</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 700 }}>{d.stockJauge !== null ? `${fmt(d.stockJauge)} L` : "—"}</td>
                  <td className="somip-mono" style={{ textAlign: "right", fontWeight: 600, color: d.ecart === null ? C.sub : d.ecart < 0 ? C.danger : d.ecart > 0 ? C.success : C.sub }}>
                    {d.ecart !== null ? `${d.ecart >= 0 ? "+" : ""}${fmt(d.ecart)} L` : "—"}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <p style={{ marginTop: 14, fontSize: 11, color: C.sub }}>
          Stock théorique = Stock début + Réception − Ventes (calcul pur). Stock jauge = dernière mesure physique saisie ce jour-là. Gain/Perte = Stock jauge − Stock théorique.
        </p>
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Utilisateurs                                                          */
/* ------------------------------------------------------------------ */
/* ------------------------------------------------------------------ */
/* Personnalisation — logo & couleurs (Superviseur uniquement)         */
/* ------------------------------------------------------------------ */
function BrandingView({ settings, updateTheme }) {
  const [logoFile, setLogoFile] = useState(null);
  const [logoTotalFile, setLogoTotalFile] = useState(null);
  const [loginBgFile, setLoginBgFile] = useState(null);
  const [colorPrimary, setColorPrimary] = useState(settings.colorPrimary || "#0071BD");
  const [colorAccent, setColorAccent] = useState(settings.colorAccent || "#F16B16");
  const [saving, setSaving] = useState(false);

  const previewLogo = logoFile ? URL.createObjectURL(logoFile) : settings.logoUrl;
  const previewLogoTotal = logoTotalFile ? URL.createObjectURL(logoTotalFile) : settings.logoTotalUrl;
  const previewLoginBg = loginBgFile ? URL.createObjectURL(loginBgFile) : settings.loginBgUrl;
  const dirty = !!logoFile || !!logoTotalFile || !!loginBgFile || colorPrimary !== (settings.colorPrimary || "#0071BD") || colorAccent !== (settings.colorAccent || "#F16B16");

  const submit = async () => {
    setSaving(true);
    await updateTheme({ logoFile, logoTotalFile, loginBgFile, colorPrimary, colorAccent });
    setSaving(false);
    setLogoFile(null); setLogoTotalFile(null); setLoginBgFile(null);
    window.location.reload();
  };

  return (
    <div className="somip-fade" style={{ display: "flex", gap: 18, alignItems: "flex-start", flexWrap: "wrap" }}>
      <div className="somip-panel" style={{ flex: "1 1 380px", padding: 18 }}>
        <h3 style={{ margin: "0 0 4px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><Palette size={15} color={C.blue} />Personnalisation</h3>
        <p style={{ margin: "0 0 18px", fontSize: 12.5, color: C.sub }}>Logo et couleurs principales, appliqués à toute l'application et aux rapports (PDF/PowerPoint).</p>

        <Field label="Logo SOMIP">
          <label className="somip-btn somip-btn-secondary" style={{ fontSize: 12, padding: "6px 12px", cursor: "pointer", display: "inline-flex" }}>
            <ImagePlus size={14} /> {settings.logoUrl || logoFile ? "Changer le logo" : "Ajouter un logo"}
            <input type="file" accept="image/*" style={{ display: "none" }} onChange={(e) => setLogoFile(e.target.files?.[0] || null)} />
          </label>
        </Field>
        {previewLogo && (
          <div style={{ margin: "8px 0 16px", padding: 14, background: C.bg, borderRadius: 8, display: "flex", alignItems: "center", justifyContent: "center" }}>
            <img src={previewLogo} alt="Logo" style={{ maxHeight: 70, maxWidth: "100%" }} />
          </div>
        )}

        <Field label="Logo TotalEnergies (pages Inventaires)">
          <label className="somip-btn somip-btn-secondary" style={{ fontSize: 12, padding: "6px 12px", cursor: "pointer", display: "inline-flex" }}>
            <ImagePlus size={14} /> {settings.logoTotalUrl || logoTotalFile ? "Changer le logo" : "Ajouter un logo"}
            <input type="file" accept="image/*" style={{ display: "none" }} onChange={(e) => setLogoTotalFile(e.target.files?.[0] || null)} />
          </label>
        </Field>
        {previewLogoTotal && (
          <div style={{ margin: "8px 0 16px", padding: 14, background: C.bg, borderRadius: 8, display: "flex", alignItems: "center", justifyContent: "center" }}>
            <img src={previewLogoTotal} alt="Logo TotalEnergies" style={{ maxHeight: 70, maxWidth: "100%" }} />
          </div>
        )}

        <Field label="Image de fond — page de connexion (optionnel, une vraie photo si tu en as une)">
          <label className="somip-btn somip-btn-secondary" style={{ fontSize: 12, padding: "6px 12px", cursor: "pointer", display: "inline-flex" }}>
            <ImagePlus size={14} /> {settings.loginBgUrl || loginBgFile ? "Changer l'image" : "Ajouter une image"}
            <input type="file" accept="image/*" style={{ display: "none" }} onChange={(e) => setLoginBgFile(e.target.files?.[0] || null)} />
          </label>
        </Field>
        {previewLoginBg && (
          <div style={{ margin: "8px 0 4px", borderRadius: 8, overflow: "hidden" }}>
            <img src={previewLoginBg} alt="Fond page de connexion" style={{ width: "100%", height: 140, objectFit: "cover", display: "block" }} />
          </div>
        )}
        {(settings.loginBgUrl || loginBgFile) && (
          <button
            onClick={() => { setLoginBgFile(null); updateTheme({ colorPrimary, colorAccent, clearLoginBg: true }); }}
            style={{ border: "none", background: "none", color: C.danger, fontSize: 11.5, cursor: "pointer", padding: "4px 0 16px" }}
          >
            Retirer l'image (revenir à l'illustration par défaut)
          </button>
        )}

        <Field label="Couleur primaire">
          <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
            <input type="color" value={colorPrimary} onChange={(e) => setColorPrimary(e.target.value)} style={{ width: 44, height: 36, border: `1px solid ${C.border}`, borderRadius: 6, padding: 2, cursor: "pointer" }} />
            <input className="somip-input" value={colorPrimary} onChange={(e) => setColorPrimary(e.target.value)} style={{ flex: 1 }} />
          </div>
        </Field>
        <Field label="Couleur d'accent">
          <div style={{ display: "flex", gap: 8, alignItems: "center" }}>
            <input type="color" value={colorAccent} onChange={(e) => setColorAccent(e.target.value)} style={{ width: 44, height: 36, border: `1px solid ${C.border}`, borderRadius: 6, padding: 2, cursor: "pointer" }} />
            <input className="somip-input" value={colorAccent} onChange={(e) => setColorAccent(e.target.value)} style={{ flex: 1 }} />
          </div>
        </Field>

        <button className="somip-btn somip-btn-primary" style={{ width: "100%", justifyContent: "center", marginTop: 8 }} onClick={submit} disabled={!dirty || saving}>
          <Check size={15} /> {saving ? "Enregistrement..." : "Enregistrer"}
        </button>
      </div>

      <div className="somip-panel" style={{ flex: "1 1 280px", padding: 18 }}>
        <h4 style={{ margin: "0 0 12px", fontSize: 13 }}>Aperçu</h4>
        <div style={{ height: 5, background: `linear-gradient(90deg, ${colorPrimary} 0%, ${colorPrimary} 60%, ${colorAccent} 60%, ${colorAccent} 100%)`, borderRadius: 3, marginBottom: 14 }} />
        <button className="somip-btn" style={{ background: colorPrimary, color: "#fff", border: "none", marginBottom: 10 }}>Bouton principal</button>
        <br />
        <span style={{ display: "inline-block", padding: "4px 10px", borderRadius: 6, background: colorAccent, color: "#fff", fontSize: 12.5, fontWeight: 600 }}>Badge d'accent</span>
        <p style={{ marginTop: 14, fontSize: 11, color: C.sub }}>La page se recharge automatiquement après l'enregistrement pour appliquer les couleurs partout.</p>
      </div>
    </div>
  );
}


function UsersView({ isAdmin, toggleUserAdmin, profiles, updateUserRole, updateUserSites, toggleUserActive, sites, session }) {
  const [editingId, setEditingId] = useState(null);
  const [roleDraft, setRoleDraft] = useState("");
  const [siteDraft, setSiteDraft] = useState([]);
  const [deletingErr, setDeletingErr] = useState(null);
  const [resetForId, setResetForId] = useState(null);
  const [resetPassword, setResetPassword] = useState("");
  const [resetErr, setResetErr] = useState(null);
  const [resetMsg, setResetMsg] = useState(null);
  const [form, setForm] = useState({ fullName: "", username: "", email: "", password: "", role: "lecture", assignedSiteIds: [] });
  const [adminDraft, setAdminDraft] = useState(false);
  const [creating, setCreating] = useState(false);
  const [createErr, setCreateErr] = useState(null);
  const [createMsg, setCreateMsg] = useState(null);

  // Les comptes Superviseur et Administrateur ne sont gérables que par un Administrateur.
  const isPrivileged = (u) => u.role === "superviseur" || !!u.isAdmin;
  const canManageUser = (u) => isAdmin || !isPrivileged(u);
  const selectableRoles = isAdmin ? ROLE_VALUES : ROLE_VALUES.filter((r) => r !== "superviseur");

  const deleteAccount = async (userId) => {
    setDeletingErr(null);
    try {
      const res = await fetch("/api/delete-user", {
        method: "POST",
        headers: { "Content-Type": "application/json", Authorization: `Bearer ${session?.access_token || ""}` },
        body: JSON.stringify({ userId }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || "Erreur lors de la suppression du compte.");
    } catch (e) {
      setDeletingErr(e.message || "Erreur lors de la suppression du compte.");
    }
  };

  const submitReset = async () => {
    setResetErr(null); setResetMsg(null);
    if (!resetPassword || !isStrongPassword(resetPassword)) { setResetErr(PASSWORD_RULE_MSG); return; }
    try {
      const res = await fetch("/api/reset-password", {
        method: "POST",
        headers: { "Content-Type": "application/json", Authorization: `Bearer ${session?.access_token || ""}` },
        body: JSON.stringify({ userId: resetForId, newPassword: resetPassword }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || "Erreur lors de la réinitialisation.");
      setResetMsg("Mot de passe réinitialisé — communique-le à la personne.");
      setResetPassword("");
    } catch (e) {
      setResetErr(e.message || "Erreur lors de la réinitialisation.");
    }
  };

  const startEdit = (u) => { setEditingId(u.id); setRoleDraft(u.role); setAdminDraft(!!u.isAdmin); setSiteDraft(u.assignedSiteIds && u.assignedSiteIds.length ? u.assignedSiteIds : (u.assignedSiteId ? [u.assignedSiteId] : [])); };
  const saveEdit = () => {
    const target = profiles.find((u) => u.id === editingId);
    const nextAdmin = roleDraft === "superviseur" ? adminDraft : false;
    if (target && target.role !== roleDraft) updateUserRole(editingId, roleDraft);
    if (target && !!target.isAdmin !== nextAdmin) toggleUserAdmin(editingId, nextAdmin);
    updateUserSites(editingId, siteDraft);
    setEditingId(null);
  };
  const toggleSite = (list, setList, siteId) => {
    setList(list.includes(siteId) ? list.filter((id) => id !== siteId) : [...list, siteId]);
  };

  const isOnline = (u) => {
    if (!u.lastSeenAt) return false;
    return Date.now() - new Date(u.lastSeenAt).getTime() < 90 * 1000;
  };
  const lastSeenLabel = (u) => {
    if (!u.lastSeenAt) return "Jamais connecté";
    const diffMin = Math.round((Date.now() - new Date(u.lastSeenAt).getTime()) / 60000);
    if (diffMin < 2) return "À l'instant";
    if (diffMin < 60) return `Il y a ${diffMin} min`;
    const diffH = Math.round(diffMin / 60);
    if (diffH < 24) return `Il y a ${diffH} h`;
    return `Il y a ${Math.round(diffH / 24)} j`;
  };
  const sitesLabel = (u) => {
    const ids = u.assignedSiteIds && u.assignedSiteIds.length ? u.assignedSiteIds : (u.assignedSiteId ? [u.assignedSiteId] : []);
    if (ids.length === 0) return "Tous les sites";
    return ids.map((id) => sites.find((s) => s.id === id)?.name || id).join(", ");
  };

  const createAccount = async () => {
    setCreateErr(null); setCreateMsg(null);
    if (!form.fullName.trim() || (!form.username.trim() && !form.email.trim()) || !form.password) { setCreateErr("Le nom, le mot de passe, et soit l'e-mail soit le nom d'utilisateur, sont requis."); return; }
    if (form.email.trim() && !form.email.includes("@")) { setCreateErr("L'adresse e-mail n'a pas l'air valide."); return; }
    if (!isStrongPassword(form.password)) { setCreateErr(PASSWORD_RULE_MSG); return; }
    setCreating(true);
    try {
      const res = await fetch("/api/create-user", {
        method: "POST",
        headers: { "Content-Type": "application/json", Authorization: `Bearer ${session?.access_token || ""}` },
        body: JSON.stringify({ username: form.username.trim(), email: form.email.trim(), password: form.password, fullName: form.fullName.trim(), role: form.role, assignedSiteIds: form.assignedSiteIds }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || "Erreur lors de la création du compte.");
      setCreateMsg(`Compte créé pour ${form.fullName.trim()} (${ROLE_LABELS[form.role]}). Identifiant de connexion : "${data.loginEmail}" — communique-le avec le mot de passe.`);
      setForm({ fullName: "", username: "", email: "", password: "", role: "lecture", assignedSiteIds: [] });
    } catch (e) {
      setCreateErr(e.message || "Erreur lors de la création du compte.");
    } finally {
      setCreating(false);
    }
  };

  return (
    <div className="somip-fade" style={{ display: "flex", gap: 18, alignItems: "flex-start", flexWrap: "wrap" }}>
      <div className="somip-panel" style={{ flex: "1 1 560px", padding: 18 }}>
        <h3 style={{ margin: "0 0 4px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><Users size={15} color={C.blue} />Comptes ({profiles.length})</h3>
        <p style={{ margin: "0 0 14px", fontSize: 12.5, color: C.sub }}>
          Modifie le rôle et le site assigné de chaque compte ici à tout moment.
          {isAdmin ? " Tu es Administrateur : tu es le seul à pouvoir gérer les comptes Superviseur et Administrateur." : " Les comptes Superviseur et Administrateur ne peuvent être gérés que par un Administrateur (cadenas)."}
        </p>
        {deletingErr && <p style={{ color: C.danger, fontSize: 12.5, margin: "0 0 10px" }}>{deletingErr}</p>}
        <table className="somip-table">
          <thead><tr><th>Nom</th><th>Rôle</th><th>Site assigné</th><th>Présence</th><th>Statut</th><th></th></tr></thead>
          <tbody>
            {profiles.length === 0 && <EmptyRow colSpan={6} text="Aucun compte pour le moment." />}
            {profiles.map((u) => {
              const isEditing = editingId === u.id;
              return (
                <tr key={u.id}>
                  {isEditing ? (
                    <>
                      <td style={{ fontWeight: 600 }}>{u.name}</td>
                      <td>
                        <select className="somip-select" value={roleDraft} onChange={(e) => setRoleDraft(e.target.value)}>
                          {(isAdmin ? ROLE_VALUES : selectableRoles).map((r) => <option key={r} value={r}>{ROLE_LABELS[r]}</option>)}
                        </select>
                        {isAdmin && roleDraft === "superviseur" && (
                          <label style={{ display: "flex", alignItems: "center", gap: 6, marginTop: 6, fontSize: 12, fontWeight: 600, color: C.orange, cursor: "pointer" }}>
                            <input type="checkbox" checked={adminDraft} onChange={(e) => setAdminDraft(e.target.checked)} /> Administrateur
                          </label>
                        )}
                      </td>
                      <td>
                        <div style={{ maxHeight: 110, overflowY: "auto", border: `1px solid ${C.border}`, borderRadius: 6, padding: 6, minWidth: 160 }}>
                          {sites.map((s) => (
                            <label key={s.id} style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 12, padding: "2px 0", cursor: "pointer" }}>
                              <input type="checkbox" checked={siteDraft.includes(s.id)} onChange={() => toggleSite(siteDraft, setSiteDraft, s.id)} />
                              {s.name}
                            </label>
                          ))}
                        </div>
                        {siteDraft.length === 0 && <p style={{ margin: "4px 0 0", fontSize: 11, color: C.sub }}>Aucun coché = tous les sites</p>}
                      </td>
                      <td></td>
                      <td></td>
                      <td style={{ whiteSpace: "nowrap" }}>
                        <button className="somip-btn somip-btn-primary" style={{ padding: "5px 10px", fontSize: 12 }} onClick={saveEdit}>OK</button>
                        <button onClick={() => setEditingId(null)} style={{ border: "none", background: "none", cursor: "pointer", marginLeft: 4 }}><X size={16} color={C.sub} /></button>
                      </td>
                    </>
                  ) : (
                    <>
                      <td style={{ fontWeight: 600 }}>{u.name}</td>
                      <td>{u.isAdmin ? <Badge color={C.orange}>Administrateur</Badge> : <Badge color={C.blue}>{ROLE_LABELS[u.role] || u.role}</Badge>}</td>
                      <td style={{ color: C.sub, fontSize: 12.5, maxWidth: 220 }}>{sitesLabel(u)}</td>
                      <td>
                        {isOnline(u) ? (
                          <span style={{ display: "inline-flex", alignItems: "center", gap: 5, fontSize: 12, color: C.success, fontWeight: 600 }}>
                            <span style={{ width: 7, height: 7, borderRadius: "50%", background: C.success, display: "inline-block" }} /> En ligne
                          </span>
                        ) : (
                          <span style={{ fontSize: 12, color: C.sub }}>{lastSeenLabel(u)}</span>
                        )}
                      </td>
                      <td>
                        {u.active === false ? <Badge color={C.danger}>Désactivé</Badge> : <Badge color={C.success}>Actif</Badge>}
                      </td>
                      <td style={{ whiteSpace: "nowrap", textAlign: "right" }}>
                        {canManageUser(u) && <button onClick={() => startEdit(u)} style={{ border: "none", background: "none", cursor: "pointer", padding: 5 }}><Pencil size={14} color={C.sub} /></button>}
                        {!canManageUser(u) && <span title="Réservé aux administrateurs" style={{ display: "inline-flex", padding: 5 }}><Lock size={13} color={C.border} /></span>}
                        {canManageUser(u) && u.id !== session?.user?.id && (
                          <button onClick={() => toggleUserActive(u.id, u.active === false)} title={u.active === false ? "Réactiver" : "Désactiver"} style={{ border: "none", background: "none", cursor: "pointer", padding: 5 }}>
                            {u.active === false ? <CheckCircle2 size={14} color={C.success} /> : <CloudOff size={14} color={C.warning} />}
                          </button>
                        )}
                        {(canManageUser(u) || u.id === session?.user?.id) && (
                          <button onClick={() => { setResetForId(u.id); setResetPassword(""); setResetErr(null); setResetMsg(null); }} title="Réinitialiser le mot de passe" style={{ border: "none", background: "none", cursor: "pointer", padding: 5 }}>
                            <Lock size={14} color={C.sub} />
                          </button>
                        )}
                        {canManageUser(u) && u.id !== session?.user?.id && <ConfirmIconButton onConfirm={() => deleteAccount(u.id)} />}
                      </td>
                    </>
                  )}
                </tr>
              );
            })}
          </tbody>
        </table>
        {resetForId && (
          <div className="somip-panel" style={{ marginTop: 14, padding: 14, background: C.bg }}>
            <p style={{ margin: "0 0 8px", fontSize: 12.5, fontWeight: 700, color: C.ink }}>
              Réinitialiser le mot de passe — {profiles.find((u) => u.id === resetForId)?.name}
            </p>
            <div style={{ display: "flex", gap: 8, alignItems: "flex-end" }}>
              <div style={{ flex: 1 }}>
                <Field label="Nouveau mot de passe"><input type="text" className="somip-input" value={resetPassword} onChange={(e) => setResetPassword(e.target.value)} placeholder="8 caractères min., 1 majuscule" /></Field>
              </div>
              <button className="somip-btn somip-btn-primary" style={{ padding: "9px 14px" }} onClick={submitReset}>Valider</button>
              <button onClick={() => setResetForId(null)} style={{ border: "none", background: "none", cursor: "pointer", padding: 9 }}><X size={16} color={C.sub} /></button>
            </div>
            {resetErr && <p style={{ color: C.danger, fontSize: 12, margin: "8px 0 0" }}>{resetErr}</p>}
            {resetMsg && <p style={{ color: C.success, fontSize: 12, margin: "8px 0 0" }}>{resetMsg}</p>}
          </div>
        )}
      </div>

      <div className="somip-panel" style={{ flex: "1 1 280px", padding: 18 }}>
        <h3 style={{ margin: "0 0 10px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><Plus size={15} color={C.blue} />Créer un compte</h3>
        <Field label="Nom complet"><input className="somip-input" value={form.fullName} onChange={(e) => setForm({ ...form, fullName: e.target.value })} placeholder="Ex : Jean Mabiala" /></Field>
        <Field label="Adresse e-mail professionnelle (si la personne en a une)"><input type="email" className="somip-input" value={form.email} onChange={(e) => setForm({ ...form, email: e.target.value })} placeholder="Ex : jean.mabiala@somip-sarl.ga" /></Field>
        {!form.email.trim() && (
          <Field label="Sinon, nom d'utilisateur (un identifiant sera généré)"><input className="somip-input" value={form.username} onChange={(e) => setForm({ ...form, username: e.target.value })} placeholder="Ex : jean.mabiala" /></Field>
        )}
        <Field label="Mot de passe provisoire"><input type="text" className="somip-input" value={form.password} onChange={(e) => setForm({ ...form, password: e.target.value })} placeholder="8 caractères min., 1 majuscule" /></Field>
        <Field label="Rôle">
          <select className="somip-select" value={form.role} onChange={(e) => setForm({ ...form, role: e.target.value })}>
            {selectableRoles.map((r) => <option key={r} value={r}>{ROLE_LABELS[r]}</option>)}
          </select>
        </Field>
        <Field label="Sites assignés (optionnel)">
          <div style={{ maxHeight: 130, overflowY: "auto", border: `1px solid ${C.border}`, borderRadius: 6, padding: 8 }}>
            {sites.map((s) => (
              <label key={s.id} style={{ display: "flex", alignItems: "center", gap: 6, fontSize: 12.5, padding: "3px 0", cursor: "pointer" }}>
                <input type="checkbox" checked={form.assignedSiteIds.includes(s.id)} onChange={() => toggleSite(form.assignedSiteIds, (v) => setForm({ ...form, assignedSiteIds: v }), s.id)} />
                {s.name}
              </label>
            ))}
          </div>
          <p style={{ margin: "4px 0 0", fontSize: 11, color: C.sub }}>Aucun coché = accès à tous les sites</p>
        </Field>
        {createErr && <p style={{ color: C.danger, fontSize: 12.5, margin: "0 0 10px" }}>{createErr}</p>}
        {createMsg && <p style={{ color: C.success, fontSize: 12.5, margin: "0 0 10px" }}>{createMsg}</p>}
        <button className="somip-btn somip-btn-primary" style={{ width: "100%", justifyContent: "center" }} onClick={createAccount} disabled={creating}>
          <Plus size={15} /> {creating ? "Création..." : "Créer le compte"}
        </button>
        <p style={{ marginTop: 10, fontSize: 11, color: C.sub }}>
          Aucun e-mail requis : un identifiant de connexion est généré à partir du nom d'utilisateur. Communique cet identifiant et le mot de passe à la personne — elle les saisit à la place de l'e-mail pour se connecter.
        </p>
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Historique                                                            */
/* ------------------------------------------------------------------ */
function HistoryView({ audit }) {
  return (
    <div className="somip-fade somip-panel" style={{ padding: 18 }}>
      <h3 style={{ margin: "0 0 4px", fontSize: 14, display: "flex", alignItems: "center", gap: 8 }}><History size={15} color={C.blue} />Historique des modifications</h3>
      <p style={{ margin: "0 0 14px", fontSize: 12.5, color: C.sub }}>Les 300 dernières actions, les plus récentes en premier.</p>
      <table className="somip-table">
        <thead><tr><th>Date / heure</th><th>Utilisateur</th><th>Action</th><th>Détail</th></tr></thead>
        <tbody>
          {audit.length === 0 && <EmptyRow colSpan={4} text="Aucune action enregistrée pour le moment." />}
          {audit.map((a) => (
            <tr key={a.id}>
              <td className="somip-mono" style={{ whiteSpace: "nowrap" }}>{new Date(a.ts).toLocaleString("fr-FR")}</td>
              <td>{a.user}</td>
              <td><Badge color={C.blue}>{a.action}</Badge></td>
              <td style={{ color: C.sub }}>{a.detail}</td>
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}
