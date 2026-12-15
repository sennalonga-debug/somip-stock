// =====================================================================
// SOMIP Stock — Extraction d'une décade (Excel / PDF), même mise en forme que le classeur d'origine :
//   feuille « Décade n mm-aaaa » (titre, KPI, tableau, index par distributeur) + TCD JOUR / TCD ENGINS /
//   TCD DISTRIBUTEURS + feuille « Images » (images de la décade et des pleins).
// Nom du fichier : <SITE>_<aaaa-mm>_DECADE<n>.xlsx   (espaces -> _, "/" -> "-")
// =====================================================================
import jsPDF from "jspdf";
import autoTable from "jspdf-autotable";
import { titreDecade } from "./decadeCalc.js";

const isNum = (v) => typeof v === "number" && Number.isFinite(v);
export const nomFichierDecade = (site, mois, decade, ext) => `${site}_${mois.slice(0, 7)}_DECADE${decade}.${ext}`.replace(/\s+/g, "_").replace(/\//g, "-");
const utc = (iso) => { const [y, m, d] = iso.split("-").map(Number); return new Date(Date.UTC(y, m - 1, d)); };
const frDate = (iso) => `${iso.slice(8, 10)}/${iso.slice(5, 7)}/${iso.slice(0, 4)}`;
const secEnFraction = (hhmm) => { const m = /^(\d{1,2}):(\d{2})/.exec(hhmm || ""); return m ? (+m[1] * 3600 + +m[2] * 60) / 86400 : null; };

export function telecharger(blob, nom) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url; a.download = nom;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 4000);
}

// Charge une image (URL publique) -> { buffer, ext, w, h } ou null si inaccessible.
async function chargerImage(url) {
  try {
    const rep = await fetch(url);
    if (!rep.ok) return null;
    const blob = await rep.blob();
    const bmp = await createImageBitmap(blob);
    const ext = /png/i.test(blob.type) ? "png" : "jpeg";
    return { buffer: await blob.arrayBuffer(), blob, ext, w: bmp.width, h: bmp.height };
  } catch { return null; }
}

// Colonnes du tableau selon le site (CMM et AMD LIPAKA : 2 compteurs).
function colonnes(deuxIndex, avecRemarque) {
  const c = [
    { k: "n", t: "N°", w: 10.57 }, { k: "date", t: "Date", w: 17.57 }, { k: "heure", t: "Heure", w: 11.29 },
    { k: "engin", t: "Veh/Engin", w: 22 }, { k: "client", t: "Client", w: 14 }, { k: "categorie", t: "Catégorie", w: 17.7 },
    { k: "distr", t: "Distr", w: 13 }, { k: "indexAvant", t: "Index avant", w: 17.86 }, { k: "indexApres", t: "Index après", w: 16 },
  ];
  if (deuxIndex) c.push({ k: "distr2", t: "Distr 2", w: 13 }, { k: "indexAvant2", t: "Index avant 2", w: 17.86 }, { k: "indexApres2", t: "Index après 2", w: 16 });
  c.push({ k: "km", t: "Km", w: 10 }, { k: "imput", t: "Imput", w: 9 }, { k: "prod", t: "Prod", w: 17 }, { k: "origine", t: "Origine", w: 22 }, { k: "litres", t: "Qte (Litres)", w: 12 });
  if (avecRemarque) c.push({ k: "remarque", t: "Remarque", w: 30 });
  return c;
}
const lettre = (i) => { let s = ""; i++; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; };

export async function exporterExcel(synth, { deuxIndex = false, photosDecade = [] } = {}) {
  const ExcelJS = (await import("exceljs")).default;
  const { site, mois, decade } = synth;
  const wb = new ExcelJS.Workbook();
  wb.creator = "SOMIP Stock";
  const [annee, nMois] = mois.split("-").map(Number);
  const avecRemarque = synth.lignes.some((r) => (r.remarque || "").trim());
  const cols = colonnes(deuxIndex, avecRemarque);
  const nc = cols.length;
  const ws = wb.addWorksheet(`Décade ${decade} ${String(nMois).padStart(2, "0")}-${annee}`, {
    views: [{ state: "frozen", ySplit: 10, showGridLines: false }],
    pageSetup: { orientation: "landscape", fitToPage: true, fitToWidth: 1, fitToHeight: 0, printTitlesRow: "10:10", paperSize: 9 },
    headerFooter: { oddFooter: "&CPage &P / &N" },
  });
  cols.forEach((c, i) => { ws.getColumn(i + 1).width = c.w; });
  const arial = (sz, bold, color) => ({ name: "Arial", size: sz, bold: !!bold, ...(color ? { color: { argb: color } } : {}) });
  const fine = { top: { style: "thin" }, left: { style: "thin" }, bottom: { style: "thin" }, right: { style: "thin" } };

  // Titre
  ws.mergeCells(1, 1, 1, nc);
  const t = ws.getCell("A1");
  t.value = titreDecade(site, mois, decade);
  t.font = arial(14, true, "FF1F3864");
  ws.getRow(1).height = 18;

  // Étiquettes site / mois / décade
  [["A3", "Site"], ["A4", "Mois"], ["A5", "Décade"]].forEach(([a, v]) => { ws.getCell(a).value = v; ws.getCell(a).font = arial(10, true); });
  const bleu = (a, v, fmt) => { const c = ws.getCell(a); c.value = v; c.font = arial(11, true, "FF0000FF"); c.alignment = { horizontal: "center" }; c.border = fine; if (fmt) c.numFmt = fmt; };
  bleu("B3", site); bleu("B4", utc(`${mois.slice(0, 7)}-01`), "mmmm yyyy"); bleu("B5", decade);

  // KPI
  const kpi = (lab, labCell, val, valCell, fmt = "#,##0") => {
    const l = ws.getCell(labCell); l.value = lab; l.font = arial(10, true); l.alignment = { horizontal: "right" };
    const v = ws.getCell(valCell); v.value = val; v.font = arial(10, true); v.numFmt = fmt;
    v.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFDDEBF7" } }; v.alignment = { horizontal: "center" }; v.border = fine;
  };
  kpi("Total litres", "D3", synth.total, "E3"); kpi("Nb pleins", "D4", synth.nbPleins, "E4"); kpi("Lignes", "D5", synth.nbLignes, "E5");
  kpi("Litres compteurs", "F3", synth.litresCompteurs, "G3");
  kpi("Écart compteurs", "F4", synth.ecartCompteurs === null ? "" : synth.ecartCompteurs, "G4");
  kpi("Transferts (L)", "H3", synth.transferts, "I3"); kpi("Chargements (L)", "H4", synth.chargements, "I4");

  // En-tête du tableau (ligne 10)
  cols.forEach((c, i) => {
    const h = ws.getCell(10, i + 1);
    h.value = c.t; h.font = arial(10, true, "FFFFFFFF");
    h.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF2F5597" } };
    h.alignment = { horizontal: "center", vertical: "middle" }; h.border = fine;
  });
  ws.autoFilter = { from: { row: 10, column: 1 }, to: { row: 10, column: nc } };

  // Lignes
  synth.lignes.forEach((r, k) => {
    const row = 11 + k;
    cols.forEach((c, i) => {
      const cell = ws.getCell(row, i + 1);
      let v = null, fmt = "General";
      switch (c.k) {
        case "n": v = k + 1; break;
        case "date": v = r.date ? utc(r.date) : null; fmt = "dd/mm/yyyy;;"; break;
        case "heure": v = secEnFraction(r.heure); fmt = "hh:mm;;;"; break;
        case "engin": v = r.engin || ""; break;
        case "distr": v = r.distrAffiche || ""; break;
        case "distr2": v = r.distr2 || ""; break;
        case "indexAvant": case "indexApres": case "indexAvant2": case "indexApres2": v = isNum(r[c.k]) ? r[c.k] : null; fmt = "#,##0;;;"; break;
        case "km": v = isNum(r.km) ? r.km : null; fmt = "#,##0;;;"; break;
        case "imput": v = isNum(r.imput) ? r.imput : null; fmt = "0;;;@"; break;
        case "litres": v = isNum(r.litres) ? r.litres : null; fmt = "#,##0;\\-#,##0;;"; break;
        default: v = r[c.k] ?? "";
      }
      cell.value = v;
      cell.numFmt = fmt;
      cell.font = arial(9, false, c.k === "origine" ? "FF7030A0" : "FF000000");
    });
  });
  let fin = 10 + synth.lignes.length;

  // Index par distributeur (sous les données)
  let ligne = fin + 3;
  ws.getCell(ligne, 1).value = "INDEX PAR DISTRIBUTEUR — début et fin de la décade";
  ws.getCell(ligne, 1).font = { name: "Calibri", size: 11, bold: true };
  ligne++;
  ["Distributeur", "Index début", "Index fin", "Litres compteur", "Litres saisis", "Écart", "dont chargements"].forEach((h, i) => {
    const c = ws.getCell(ligne, i + 1);
    c.value = h; c.font = arial(10, true, "FFFFFFFF"); c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF2F5597" } };
    c.alignment = { horizontal: "center" }; c.border = fine;
  });
  for (const x of synth.index) {
    ligne++;
    [x.distributeur, x.indexDebut, x.indexFin, x.litresCompteur, x.litresSaisis, x.ecart, x.chargements].forEach((v, i) => {
      const c = ws.getCell(ligne, i + 1);
      c.value = v === null ? "" : v;
      c.font = arial(10, i === 0);
      c.numFmt = i === 5 ? "#,##0;[Red]\\-#,##0;0;@" : "#,##0;\\-#,##0;\\-;@";
      c.border = fine;
    });
  }

  // --- TCD (tableaux de synthèse, présentés comme des tableaux croisés dynamiques) ---
  const enteteTcd = (w, ligneN, titres) => titres.forEach((h, i) => {
    const c = w.getCell(ligneN, i + 1);
    c.value = h; c.font = { name: "Calibri", size: 11, bold: true };
    c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFDDEBF7" } };
    c.border = { bottom: { style: "thin" } };
  });
  const gras = (w, ligneN, n) => { for (let i = 1; i <= n; i++) w.getCell(ligneN, i).font = { name: "Calibri", size: 11, bold: true }; };

  const w1 = wb.addWorksheet("TCD JOUR");
  w1.getColumn(1).width = 27.6; w1.getColumn(2).width = 14; w1.getColumn(3).width = 12;
  enteteTcd(w1, 3, ["Date", "Client", "Litres"]);
  let l1 = 4;
  for (const j of synth.tcdJour) {
    j.clients.forEach(([client, lit], i) => {
      if (i === 0) { w1.getCell(l1, 1).value = utc(j.date); w1.getCell(l1, 1).numFmt = "dd/mm/yyyy"; w1.getCell(l1, 1).alignment = { horizontal: "left" }; }
      w1.getCell(l1, 2).value = client; w1.getCell(l1, 3).value = lit; w1.getCell(l1, 3).numFmt = "#,##0"; l1++;
    });
    w1.getCell(l1, 1).value = `Total ${frDate(j.date)}`; w1.getCell(l1, 3).value = j.total; w1.getCell(l1, 3).numFmt = "#,##0"; gras(w1, l1, 3); l1++;
  }
  w1.getCell(l1, 1).value = "Total général"; w1.getCell(l1, 3).value = synth.total; w1.getCell(l1, 3).numFmt = "#,##0"; gras(w1, l1, 3);

  const w2 = wb.addWorksheet("TCD ENGINS");
  w2.getColumn(1).width = 21.4; w2.getColumn(2).width = 24; w2.getColumn(3).width = 12; w2.getColumn(4).width = 10;
  w2.getCell(1, 1).value = "Litres et nombre de pleins par engin";
  enteteTcd(w2, 3, ["Catégorie", "Veh/Engin", "Litres", "Nb pleins"]);
  let l2 = 4;
  for (const cat of synth.tcdEngins) {
    cat.engins.forEach((e, i) => {
      if (i === 0) w2.getCell(l2, 1).value = cat.categorie;
      w2.getCell(l2, 2).value = e.engin; w2.getCell(l2, 3).value = e.litres; w2.getCell(l2, 3).numFmt = "#,##0"; w2.getCell(l2, 4).value = e.pleins; l2++;
    });
    w2.getCell(l2, 1).value = `Total ${cat.categorie}`;
    w2.getCell(l2, 3).value = cat.engins.reduce((s, e) => s + e.litres, 0); w2.getCell(l2, 3).numFmt = "#,##0";
    w2.getCell(l2, 4).value = cat.engins.reduce((s, e) => s + e.pleins, 0); gras(w2, l2, 4); l2++;
  }
  w2.getCell(l2, 1).value = "Total général"; w2.getCell(l2, 3).value = synth.total; w2.getCell(l2, 3).numFmt = "#,##0";
  w2.getCell(l2, 4).value = synth.tcdEngins.reduce((s, c) => s + c.engins.reduce((a, e) => a + e.pleins, 0), 0); gras(w2, l2, 4);

  const w3 = wb.addWorksheet("TCD DISTRIBUTEURS");
  [24.3, 22, 12, 16, 17].forEach((w, i) => { w3.getColumn(i + 1).width = w; });
  w3.getCell(1, 1).value = "Par distributeur (un camion laitier qui sert plusieurs sites a aussi des pleins ailleurs entre ces index)";
  enteteTcd(w3, 3, ["Distr", "Origine", "Litres", "Index avant mini", "Index après maxi"]);
  let l3 = 4, gMin = Infinity, gMax = -Infinity;
  for (const d of synth.tcdDistrib) {
    let dMin = Infinity, dMax = -Infinity, dL = 0;
    d.origines.forEach((o, i) => {
      if (i === 0) w3.getCell(l3, 1).value = d.distr;
      w3.getCell(l3, 2).value = o.origine; w3.getCell(l3, 3).value = o.litres; w3.getCell(l3, 3).numFmt = "#,##0";
      if (o.min !== null) { w3.getCell(l3, 4).value = o.min; w3.getCell(l3, 4).numFmt = "#,##0"; dMin = Math.min(dMin, o.min); }
      if (o.max !== null) { w3.getCell(l3, 5).value = o.max; w3.getCell(l3, 5).numFmt = "#,##0"; dMax = Math.max(dMax, o.max); }
      dL += o.litres; l3++;
    });
    w3.getCell(l3, 1).value = `Total ${d.distr}`; w3.getCell(l3, 3).value = dL; w3.getCell(l3, 3).numFmt = "#,##0";
    if (dMin !== Infinity) { w3.getCell(l3, 4).value = dMin; w3.getCell(l3, 4).numFmt = "#,##0"; gMin = Math.min(gMin, dMin); }
    if (dMax !== -Infinity) { w3.getCell(l3, 5).value = dMax; w3.getCell(l3, 5).numFmt = "#,##0"; gMax = Math.max(gMax, dMax); }
    gras(w3, l3, 5); l3++;
  }
  w3.getCell(l3, 1).value = "Total général"; w3.getCell(l3, 3).value = synth.total; w3.getCell(l3, 3).numFmt = "#,##0";
  if (gMin !== Infinity) { w3.getCell(l3, 4).value = gMin; w3.getCell(l3, 4).numFmt = "#,##0"; }
  if (gMax !== -Infinity) { w3.getCell(l3, 5).value = gMax; w3.getCell(l3, 5).numFmt = "#,##0"; }
  gras(w3, l3, 5);

  // --- Images (décade + pleins) ---
  const lignesAvecPhoto = synth.lignes.map((r, k) => ({ r, n: k + 1 })).filter((x) => (x.r.photos || []).length);
  if (photosDecade.length || lignesAvecPhoto.length) {
    const wi = wb.addWorksheet("Images");
    wi.getColumn(1).width = 60;
    wi.getCell(1, 1).value = `Images — ${titreDecade(site, mois, decade)}`;
    wi.getCell(1, 1).font = arial(14, true, "FF1F3864");
    let pos = 3;
    const poser = async (url, legende) => {
      const img = await chargerImage(url);
      wi.getCell(pos, 1).value = legende; wi.getCell(pos, 1).font = arial(10, true);
      if (!img) { wi.getCell(pos + 1, 1).value = "(image inaccessible)"; pos += 3; return; }
      const larg = 520, haut = Math.round((img.h / img.w) * larg);
      const id = wb.addImage({ buffer: img.buffer, extension: img.ext });
      wi.addImage(id, { tl: { col: 0, row: pos }, ext: { width: larg, height: haut } });
      pos += Math.ceil(haut / 20) + 3;
    };
    for (const u of photosDecade) await poser(u, "Image de la décade");
    for (const x of lignesAvecPhoto) for (const u of x.r.photos) await poser(u, `N° ${x.n} — ${x.r.engin} — ${frDate(x.r.date)} ${x.r.heure || ""}`);
  }

  const buf = await wb.xlsx.writeBuffer();
  return { blob: new Blob([buf], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }), nom: nomFichierDecade(site, mois, decade, "xlsx") };
}

export async function exporterPdf(synth, { deuxIndex = false, photosDecade = [] } = {}) {
  const { site, mois, decade } = synth;
  const doc = new jsPDF({ orientation: "landscape", unit: "pt", format: "a4" });
  const largeur = doc.internal.pageSize.getWidth();
  const fmt = (n) => (isNum(n) ? Math.round(n).toLocaleString("fr-FR").replace(/ | /g, " ") : "");
  doc.setFont("helvetica", "bold"); doc.setFontSize(14); doc.setTextColor(31, 56, 100);
  doc.text(titreDecade(site, mois, decade), 30, 32);
  doc.setFontSize(9); doc.setTextColor(0);
  const k = [["Total litres", fmt(synth.total)], ["Nb pleins", fmt(synth.nbPleins)], ["Lignes", fmt(synth.nbLignes)], ["Litres compteurs", fmt(synth.litresCompteurs)], ["Écart compteurs", fmt(synth.ecartCompteurs)], ["Transferts (L)", fmt(synth.transferts)], ["Chargements (L)", fmt(synth.chargements)]];
  let x = 30;
  for (const [l, v] of k) { doc.setFont("helvetica", "normal"); doc.text(l, x, 52); doc.setFont("helvetica", "bold"); doc.text(v || "—", x, 64); x += 110; }

  const avecRemarque = synth.lignes.some((r) => (r.remarque || "").trim());
  const cols = colonnes(deuxIndex, avecRemarque);
  const corps = synth.lignes.map((r, i) => cols.map((c) => {
    switch (c.k) {
      case "n": return i + 1;
      case "date": return frDate(r.date);
      case "distr": return r.distrAffiche || "";
      case "indexAvant": case "indexApres": case "indexAvant2": case "indexApres2": case "km": case "litres": return fmt(r[c.k]);
      case "imput": return isNum(r.imput) ? String(r.imput) : "";
      default: return r[c.k] ?? "";
    }
  }));
  const idxLit = cols.findIndex((c) => c.k === "litres");
  autoTable(doc, {
    startY: 76, head: [cols.map((c) => c.t)], body: corps,
    styles: { fontSize: 7, cellPadding: 2 }, headStyles: { fillColor: [47, 85, 151], textColor: 255, halign: "center" },
    columnStyles: { [idxLit]: { halign: "right", fontStyle: "bold" } }, margin: { left: 30, right: 30 },
    didParseCell: (d) => { if (d.section === "body" && cols[d.column.index]?.k === "origine" && String(d.cell.raw).startsWith("TRANSFERT")) d.cell.styles.textColor = [112, 48, 160]; },
    didDrawPage: () => { doc.setFontSize(8); doc.setFont("helvetica", "normal"); doc.setTextColor(120); doc.text(`Page ${doc.internal.getNumberOfPages()}`, largeur - 60, doc.internal.pageSize.getHeight() - 14); doc.setTextColor(0); },
  });
  let yIdx = doc.lastAutoTable.finalY + 22;
  if (yIdx > doc.internal.pageSize.getHeight() - 110) { doc.addPage("a4", "landscape"); yIdx = 40; }
  doc.setFont("helvetica", "bold"); doc.setFontSize(9); doc.setTextColor(0);
  doc.text("INDEX PAR DISTRIBUTEUR — début et fin de la décade", 30, yIdx);
  autoTable(doc, {
    startY: yIdx + 6,
    head: [["Distributeur", "Index début", "Index fin", "Litres compteur", "Litres saisis", "Écart", "dont chargements"]],
    body: synth.index.map((d) => [d.distributeur, fmt(d.indexDebut), fmt(d.indexFin), fmt(d.litresCompteur), fmt(d.litresSaisis), fmt(d.ecart), fmt(d.chargements)]),
    styles: { fontSize: 8, cellPadding: 3 }, headStyles: { fillColor: [47, 85, 151], textColor: 255, halign: "center" }, margin: { left: 30, right: 30 },
  });

  // Images
  const items = [...photosDecade.map((u) => ({ u, l: "Image de la décade" })), ...synth.lignes.flatMap((r, i) => (r.photos || []).map((u) => ({ u, l: `N° ${i + 1} — ${r.engin} — ${frDate(r.date)} ${r.heure || ""}` })))];
  for (const it of items) {
    const img = await chargerImage(it.u);
    doc.addPage("a4", "landscape");
    doc.setFont("helvetica", "bold"); doc.setFontSize(10); doc.text(it.l, 30, 30);
    if (!img) { doc.setFont("helvetica", "normal"); doc.text("(image inaccessible)", 30, 50); continue; }
    const dataUrl = await new Promise((res) => { const fr = new FileReader(); fr.onload = () => res(fr.result); fr.readAsDataURL(img.blob); });
    const maxW = largeur - 60, maxH = doc.internal.pageSize.getHeight() - 70;
    const s = Math.min(maxW / img.w, maxH / img.h);
    doc.addImage(dataUrl, img.ext === "png" ? "PNG" : "JPEG", 30, 42, img.w * s, img.h * s);
  }
  return { blob: doc.output("blob"), nom: nomFichierDecade(site, mois, decade, "pdf") };
}
