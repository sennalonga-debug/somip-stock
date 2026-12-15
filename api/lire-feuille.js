// Fonction serveur Vercel (fichier à placer dans le dossier api/ du dépôt).
// Lit la photo d'une feuille de pleins avec l'IA Anthropic et renvoie les lignes pour la grille de saisie des décades.
// Variables d'environnement Vercel requises : ANTHROPIC_API_KEY (+ celles déjà utilisées : VITE_SUPABASE_URL, SUPABASE_SERVICE_ROLE_KEY).
import { createClient } from "@supabase/supabase-js";

export const config = { maxDuration: 60 };

const supabaseUrl = process.env.VITE_SUPABASE_URL;
const serviceRoleKey = process.env.SUPABASE_SERVICE_ROLE_KEY;
const apiKey = process.env.ANTHROPIC_API_KEY;
const MODELE = process.env.ANTHROPIC_MODEL || "claude-sonnet-5-5";

export default async function handler(req, res) {
  if (req.method !== "POST") { res.status(405).json({ error: "Méthode non autorisée." }); return; }
  if (!apiKey) { res.status(500).json({ error: "La lecture de photo n'est pas encore activée : variable ANTHROPIC_API_KEY absente dans Vercel." }); return; }
  if (!supabaseUrl || !serviceRoleKey) { res.status(500).json({ error: "Configuration serveur manquante (Supabase)." }); return; }

  const token = (req.headers.authorization || "").startsWith("Bearer ") ? req.headers.authorization.slice(7) : null;
  if (!token) { res.status(401).json({ error: "Non authentifié." }); return; }
  const admin = createClient(supabaseUrl, serviceRoleKey, { auth: { autoRefreshToken: false, persistSession: false } });
  const { data: u, error: ue } = await admin.auth.getUser(token);
  if (ue || !u?.user) { res.status(401).json({ error: "Session invalide, reconnecte-toi." }); return; }
  const { data: prof } = await admin.from("profiles").select("*").eq("id", u.user.id).maybeSingle();
  if (String(prof?.role || "").trim().toLowerCase() !== "superviseur") { res.status(403).json({ error: "Réservé au Superviseur." }); return; }

  const { image, mediaType, site, deuxIndex, annee, engins, distribs } = req.body || {};
  if (!image) { res.status(400).json({ error: "Image manquante." }); return; }
  const type = ["image/jpeg", "image/png", "image/webp", "image/gif"].includes(mediaType) ? mediaType : "image/jpeg";

  const consigne = `Tu lis la photo d'une feuille de suivi des pleins de carburant du site « ${site || ""} » (SOMIP, Gabon).
Chaque ligne = un plein d'un engin. Extrais TOUTES les lignes lisibles, dans l'ordre de la feuille.
Renvoie UNIQUEMENT un tableau JSON (aucun texte autour, pas de balises) d'objets avec ces clés :
"engin" (immatriculation / nom de l'engin), "date" (AAAA-MM-JJ ; si l'année est absente utilise ${annee || "l'année en cours"}), "heure" (HH:MM ou null),
"distr" (distributeur / pompe si indiqué, sinon null), "km" (km ou heures compteur de l'engin, nombre ou null), "indexApres" (index compteur de pompe après le plein, nombre ou null),
${deuxIndex ? '"distr2", "indexApres2" (second compteur si présent, sinon null), ' : ""}"qte" (quantité en litres, nombre ou null), "remarque" (texte ou null).
Règles : n'invente jamais une valeur — mets null si illisible ; nombres sans espaces ni séparateur de milliers (virgule décimale -> point) ; ne confonds pas km de l'engin et index de la pompe.
${Array.isArray(engins) && engins.length ? `Engins connus de ce site (utilise exactement cette écriture quand la ligne correspond clairement) : ${engins.slice(0, 400).join(" ; ")}.` : ""}
${Array.isArray(distribs) && distribs.length ? `Distributeurs connus : ${distribs.slice(0, 60).join(" ; ")}.` : ""}`;

  try {
    const rep = await fetch("https://api.anthropic.com/v1/messages", {
      method: "POST",
      headers: { "content-type": "application/json", "x-api-key": apiKey, "anthropic-version": "2023-06-01" },
      body: JSON.stringify({
        model: MODELE, max_tokens: 8000,
        messages: [{ role: "user", content: [{ type: "image", source: { type: "base64", media_type: type, data: image } }, { type: "text", text: consigne }] }],
      }),
    });
    const data = await rep.json();
    if (!rep.ok) { res.status(502).json({ error: `Service de lecture indisponible : ${data?.error?.message || rep.status}` }); return; }
    const texte = (data.content || []).filter((b) => b.type === "text").map((b) => b.text).join("");
    const debut = texte.indexOf("["), fin = texte.lastIndexOf("]");
    if (debut < 0 || fin < debut) { res.status(502).json({ error: "La photo n'a pas pu être interprétée (aucune ligne trouvée)." }); return; }
    let lignes = JSON.parse(texte.slice(debut, fin + 1));
    if (!Array.isArray(lignes)) lignes = [];
    res.status(200).json({ lignes: lignes.filter((l) => l && typeof l === "object") });
  } catch (e) {
    res.status(500).json({ error: `Lecture impossible : ${e.message || e}` });
  }
}
