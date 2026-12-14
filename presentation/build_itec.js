const pptxgen = require("pptxgenjs");
const React = require("react");
const RDS = require("react-dom/server");
const sharp = require("sharp");
const gi = require("react-icons/gi");
const fa = require("react-icons/fa");
const { applyTheme } = require("./apply_theme.js");

const OUT = process.argv[2] || "Poulailler_Connecte_ITEC.pptx";
const A = process.env.ASSETS || require("path").join(__dirname, "assets");

// ---------- Theme ----------
const HEX = {
  dark: "1F2E24", green: "3E5641", tint: "EEF2EA", white: "FFFFFF",
  yolk: "F2A007", red: "C8553D", sage: "6A8D5C", wood: "8C6A4F", sky: "4F7CAC", gray: "8A918A",
};
const THEME = {
  name: "Poulailler Connecte",
  headFontFace: "Century Schoolbook",
  bodyFontFace: "Calibri",
  colors: {
    dk1: HEX.dark, lt1: HEX.white, dk2: HEX.green, lt2: HEX.tint,
    accent1: HEX.yolk, accent2: HEX.red, accent3: HEX.sage, accent4: HEX.wood,
    accent5: HEX.sky, accent6: HEX.gray, hlink: HEX.sky, folHlink: HEX.wood,
  },
};

const pres = new pptxgen();
pres.layout = "LAYOUT_16x9"; // 10 x 5.625
pres.title = "Poulailler Connecté";
pres.subject = "Partie ITEC - Revue de projet n°1";
pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
const C = pres.SchemeColor;

// ---------- Icons ----------
async function icon(Comp, color, size = 256) {
  const svg = RDS.renderToStaticMarkup(React.createElement(Comp, { color: "#" + color, size: String(size) }));
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

// ---------- Layouts ----------
pres.defineSlideMaster({
  title: "TITRE",
  background: { color: C.text1 },
  objects: [
    { placeholder: { options: { name: "title", type: "title", align: "left", x: 0.6, y: 1.55, w: 5.6, h: 1.5, fontSize: 44, bold: true, color: C.background1, valign: "bottom", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", align: "left", x: 0.6, y: 3.2, w: 5.6, h: 0.9, fontSize: 18, color: C.accent1, valign: "top", margin: 0 }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "SECTION",
  background: { color: C.text1 },
  objects: [
    { placeholder: { options: { name: "num", type: "body", align: "left", x: 0.6, y: 1.2, w: 3, h: 1.2, fontSize: 72, bold: true, color: C.accent1, fontFace: THEME.headFontFace, valign: "bottom", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "title", type: "title", align: "left", x: 0.6, y: 2.5, w: 8, h: 0.9, fontSize: 40, bold: true, color: C.background1, valign: "top", margin: 0 }, text: "" } },
    { placeholder: { options: { name: "body", type: "body", align: "left", x: 0.6, y: 3.45, w: 6.5, h: 0.8, fontSize: 16, color: C.background2, valign: "top", margin: 0 }, text: "" } },
  ],
});
pres.defineSlideMaster({
  title: "CONTENU",
  background: { color: C.background1 },
  margin: [0.3, 0.5, 0.5, 0.5],
  slideNumber: { x: 9.0, y: 5.2, w: 0.5, h: 0.25, fontSize: 10, color: C.accent6, align: "right" },
  objects: [
    { text: { text: "Poulailler connecté · ITEC · Revue de projet n°1", options: { x: 0.5, y: 5.2, w: 5, h: 0.25, fontSize: 10, color: C.accent6, margin: 0 } } },
    { placeholder: { options: { name: "title", type: "title", align: "left", x: 0.5, y: 0.3, w: 9, h: 0.7, fontSize: 32, bold: true, color: C.text2, valign: "middle", margin: 0 }, text: "" } },
  ],
});

// ---------- Helpers ----------
const shadow = () => ({ type: "outer", color: "000000", blur: 6, offset: 2, angle: 90, opacity: 0.15 });
function card(s, x, y, w, h, fill = C.background2, name = "card", withShadow = false) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, fill: { color: fill }, line: { type: "none" }, rectRadius: 0.12, objectName: name, ...(withShadow ? { shadow: shadow() } : {}) });
}
async function iconCircle(s, Comp, x, y, d, bg, fg, name = "icon") {
  s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: bg }, line: { type: "none" }, objectName: name + " cercle" });
  const pad = d * 0.24;
  s.addImage({ data: await icon(Comp, fg), x: x + pad, y: y + pad, w: d - 2 * pad, h: d - 2 * pad, objectName: name, altText: name });
}
function txt(s, text, o) { s.addText(text, { isTextBox: true, margin: 0, valign: "top", ...o }); }
const content = (section) => pres.addSlide({ masterName: "CONTENU", sectionTitle: section });
function section(num, title, sub, notes) {
  pres.addSection({ title });
  const s = pres.addSlide({ masterName: "SECTION", sectionTitle: title });
  s.addText(num, { placeholder: "num" });
  s.addText(title, { placeholder: "title" });
  s.addText(sub, { placeholder: "body" });
  s.addNotes(notes);
  return s;
}


// ---------- extra helpers ----------
const path = require("path");
async function img(s, file, x, y, w, h, name) {
  const f = path.join(A, file);
  const m = await sharp(f).metadata();
  const r = Math.min(w / m.width, h / m.height);
  const iw = m.width * r, ih = m.height * r;
  s.addImage({ path: f, x: x + (w - iw) / 2, y: y + (h - ih) / 2, w: iw, h: ih, objectName: name, altText: name });
}
function frame(s, x, y, w, h, name) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, fill: { color: C.background1 }, line: { color: "D5DDD2", width: 0.75 }, rectRadius: 0.08, objectName: name, shadow: shadow() });
}
const hdr = (t) => ({ text: t, options: { bold: true, color: C.background1, fill: { color: C.text2 } } });
const tableOpts = (o) => ({ fontSize: 12, color: C.text1, fontFace: THEME.bodyFontFace, border: { type: "solid", pt: 0.75, color: "D5DDD2" }, fill: { color: C.background1 }, valign: "middle", margin: [0, 0.08, 0, 0.08], ...o });
function arrow(s, x, y, w, color = HEX.yolk, name = "flèche") {
  s.addShape(pres.shapes.LINE, { x, y, w, h: 0, line: { color, width: 2, endArrowType: "triangle" }, objectName: name });
}
function pill(s, text, x, y, w, fill, color, name) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h: 0.3, fill: { color: fill }, line: { type: "none" }, rectRadius: 0.15, objectName: name });
  txt(s, text, { x, y, w, h: 0.3, fontSize: 11, bold: true, color, align: "center", valign: "middle" });
}

(async () => {
  // ===== 1. Titre =====
  pres.addSection({ title: "Introduction" });
  let s = pres.addSlide({ masterName: "TITRE", sectionTitle: "Introduction" });
  s.addText("Poulailler connecté", { placeholder: "title" });
  s.addText("Partie ITEC · Revue de projet n°1", { placeholder: "body" });
  s.addShape(pres.shapes.OVAL, { x: 6.55, y: 1.05, w: 3.0, h: 3.0, fill: { color: C.text2 }, line: { type: "none" }, objectName: "disque" });
  s.addImage({ data: await icon(gi.GiChicken, HEX.yolk), x: 7.1, y: 1.6, w: 1.9, h: 1.9, objectName: "poule", altText: "Poule" });
  await iconCircle(s, fa.FaCogs, 8.85, 1.0, 0.7, HEX.yolk, HEX.dark, "engrenages");
  txt(s, "Lycée Albert Londres · STI2D 2I2D · 2026-2027", { x: 0.6, y: 4.75, w: 5.6, h: 0.3, fontSize: 12, color: C.accent6 });
  s.addNotes("Présentation de ma partie ITEC du projet Poulailler connecté, pour la revue de projet n°1 : modélisation du système de commande de la trappe et du système de distribution des graines.");

  // ===== 2. Sommaire =====
  s = content("Introduction");
  s.addText("Au programme", { placeholder: "title" });
  const agenda = [
    ["01", "Le projet", "Besoin, équipe et planning"],
    ["02", "Analyse des besoins", "Normes, brevets, CdC modifié"],
    ["03", "L'existant", "16 produits analysés"],
    ["04", "Recherche de solutions", "6 idées et 2 matrices de choix"],
    ["05", "Solutions retenues", "Trappe T1 et distributeur D1"],
  ];
  agenda.forEach(([n, t, d], i) => {
    const x = 0.5 + i * 1.84, dark = i === 4;
    card(s, x, 1.45, 1.66, 3.3, dark ? C.text2 : C.background2, "étape " + n);
    txt(s, n, { x: x + 0.2, y: 1.7, w: 1.3, h: 0.8, fontSize: 40, bold: true, fontFace: THEME.headFontFace, color: C.accent1 });
    txt(s, t, { x: x + 0.2, y: 2.7, w: 1.35, h: 0.65, fontSize: 16, bold: true, color: dark ? C.background1 : C.text1 });
    txt(s, d, { x: x + 0.2, y: 3.4, w: 1.3, h: 1.2, fontSize: 13, color: dark ? C.background2 : C.text2 });
  });
  s.addNotes("Cinq parties, dans l'ordre de la démarche de projet : le besoin, l'analyse des besoins, l'analyse de l'existant, la recherche de solutions par créativité, puis les solutions retenues que je soumets à validation aujourd'hui.");

  // ===== Section 1 : Le projet =====
  section("01", "Le projet", "Favoriser l'autosuffisance alimentaire.", "On commence par le besoin et l'organisation de l'équipe.");

  // 3. Le besoin
  s = content("Le projet");
  s.addText("Le besoin : des œufs frais sans corvées", { placeholder: "title", fontSize: 30 });
  card(s, 0.5, 1.3, 4.2, 3.6, C.text2, "problème technique");
  await iconCircle(s, fa.FaQuestion, 0.75, 1.55, 0.6, HEX.yolk, HEX.dark, "icône problème");
  txt(s, "Problème technique à résoudre", { x: 1.5, y: 1.6, w: 3.0, h: 0.5, fontSize: 15, bold: true, color: C.accent1, valign: "middle" });
  txt(s, "Quelle solution faciliterait l'élevage des poules domestiques pour récolter leurs œufs, assurerait leur confort et leur alimentation, et les protégerait des nuisibles, en autonomie relative ?", { x: 0.8, y: 2.35, w: 3.65, h: 2.3, fontSize: 15, italic: true, color: C.background1 });
  const besoin = [
    [fa.FaLeaf, "Thématique", "Favoriser l'autosuffisance alimentaire"],
    [gi.GiEggClutch, "Besoin", "Des œufs frais chaque jour et une partie des déchets alimentaires valorisée"],
    [fa.FaUsers, "Utilisateur", "Des familles (jeunes couples avec enfants) qui n'ont pas le temps des corvées quotidiennes"],
  ];
  for (let i = 0; i < 3; i++) {
    const [ic, t, d] = besoin[i], y = 1.3 + i * 1.22;
    await iconCircle(s, ic, 5.0, y + 0.05, 0.6, HEX.yolk, HEX.dark, "icône " + t);
    txt(s, t, { x: 5.8, y, w: 3.7, h: 0.32, fontSize: 15, bold: true, color: C.text1 });
    txt(s, d, { x: 5.8, y: y + 0.34, w: 3.7, h: 0.8, fontSize: 13, color: C.text2 });
  }
  s.addNotes("Depuis le confinement et la pénurie d'œufs, beaucoup de familles ont adopté des poules : le profil a changé, ce sont maintenant de jeunes couples avec enfants. Le problème : élever des poules demande du temps chaque jour. Notre poulailler doit les nourrir, les protéger et leur assurer du confort en autonomie relative.");

  // 4. Équipe
  s = content("Le projet");
  s.addText("Une équipe, quatre spécialités", { placeholder: "title" });
  const team = [
    [fa.FaHome, "AC", "Choix et modélisation de la structure ; analyse thermique"],
    [fa.FaBolt, "EE", "Autonomie énergétique ; distribution de l'eau potable"],
    [fa.FaMicrochip, "SIN", "Ouverture, fermeture et verrouillage de la porte ; gestion de l'eau et des graines"],
    [fa.FaCogs, "ITEC (moi)", "Modélisation du système de commande de la trappe et du distributeur de graines"],
  ];
  for (let i = 0; i < 4; i++) {
    const [ic, t, d] = team[i], x = 0.5 + i * 2.3, dk = i === 3;
    card(s, x, 1.3, 2.1, 2.75, dk ? C.text2 : C.background2, "spécialité " + t);
    await iconCircle(s, ic, x + 0.25, 1.5, 0.65, dk ? HEX.yolk : HEX.green, dk ? HEX.dark : HEX.yolk, "icône " + t);
    txt(s, t, { x: x + 0.25, y: 2.3, w: 1.7, h: 0.4, fontSize: 18, bold: true, color: dk ? C.accent1 : C.text1 });
    txt(s, d, { x: x + 0.25, y: 2.75, w: 1.7, h: 1.25, fontSize: 12, color: dk ? C.background1 : C.text2 });
  }
  card(s, 0.5, 4.3, 9.0, 0.6, C.background2, "production attendue");
  txt(s, [
    { text: "Production attendue : ", options: { bold: true, color: C.text2 } },
    { text: "maquette numérique · prototype · programme de pilotage · choix des moteurs", options: { color: C.text1 } },
  ], { x: 0.7, y: 4.3, w: 8.6, h: 0.6, fontSize: 14, valign: "middle" });
  s.addNotes("Nous sommes quatre, un par spécialité. Ma partie ITEC : modéliser la commande de la trappe et le distributeur de graines. Je travaille en lien direct avec le SIN qui pilote ces systèmes, l'EE pour l'énergie et les moteurs, et l'AC pour la structure.");

  // 5. Planning
  s = content("Le projet");
  s.addText("Mon planning ITEC : 74 heures", { placeholder: "title" });
  s.addChart(pres.charts.BAR, [{ name: "Heures", labels: ["Analyse des besoins", "Conception préliminaire", "Conception détaillée", "Réalisation", "Validation"], values: [12, 8, 44, 5, 5] }], {
    x: 0.4, y: 1.2, w: 5.4, h: 3.8, barDir: "bar", catAxisOrientation: "maxMin", chartColors: [HEX.yolk], barGapWidthPct: 50,
    showValue: true, dataLabelPosition: "outEnd", dataLabelColor: HEX.dark, dataLabelFontSize: 11, dataLabelFontFace: "+mn-lt", dataLabelFormatCode: '0" h"',
    catAxisLabelColor: HEX.green, valAxisHidden: true, catAxisLabelFontSize: 11, catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt",
    valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: false,
    showTitle: true, title: "Heures prévues par phase", titleFontSize: 13, titleColor: HEX.dark, titleFontFace: "+mn-lt",
  });
  const miles = [
    ["14–18 déc. 2026", "Revue de projet n°1", true],
    ["8–12 fév. 2027", "Revue n°2 : point d'étape", false],
    ["3–5 mai 2027", "Revue de projet n°3", false],
    ["21 mai 2027", "Grand oral : deux questions", false],
  ];
  miles.forEach(([d, t, now], k) => {
    const y = 1.3 + k * 0.92;
    card(s, 6.1, y, 3.4, 0.78, now ? C.text2 : C.background2, "jalon " + (k + 1));
    txt(s, d, { x: 6.3, y: y + 0.08, w: 3.0, h: 0.3, fontSize: 12, bold: true, color: C.accent1 });
    txt(s, t, { x: 6.3, y: y + 0.38, w: 3.0, h: 0.32, fontSize: 14, bold: true, color: now ? C.background1 : C.text1 });
  });
  s.addNotes("Le projet va de novembre 2026 à mai 2027. La plus grosse phase est la conception détaillée : 34 heures de modélisation, plus les matériaux, simulations, ACV et l'assemblage numérique. Aujourd'hui, c'est la revue n°1 : je présente l'analyse des besoins et la conception préliminaire.");

  // ===== Section 2 : Analyse des besoins =====
  section("02", "Analyse des besoins", "Réglementations, brevets et cahier des charges modifié.", "Deuxième partie : ce que la loi, les normes et les brevets imposent, et comment j'ai précisé le cahier des charges.");

  // 6. Réglementations
  s = content("Analyse des besoins");
  s.addText("Les réglementations qui s'imposent", { placeholder: "title" });
  s.addTable([
    [hdr("Texte"), hdr("Ce qu'il impose"), hdr("Conséquence pour le projet")],
    ["Code de la santé publique, R1334-31", "Pas de trouble anormal de voisinage", "Pas de bruit de moteur la nuit"],
    ["Règlement machines (UE) 2023/1230", "Obligatoire au 20 janvier 2027", "Gérer le risque de pincement d'une poule"],
    ["EN ISO 12100", "Appréciation et réduction du risque", "Analyse des risques trappe + distributeur"],
    ["ISO 13854", "Écartements contre l'écrasement", "Jeu trappe / cadre sans coincer patte ou tête"],
    ["ISO 13857", "Distances de sécurité", "Carter autour du moteur et de la vis"],
    ["Arrêtés 2016 et 2021 (influenza aviaire)", "Aliments inaccessibles aux oiseaux sauvages", "Réserve et mangeoire toujours fermées"],
  ], tableOpts({ x: 0.5, y: 1.3, w: 9.0, colW: [3.0, 2.9, 3.1], rowH: 0.5, objectName: "tableau réglementations" }));
  s.addNotes("Six textes encadrent ma partie. Les plus importants : le nouveau règlement machines, obligatoire dès janvier 2027, et les normes ISO 13854 et 13857 qui fixent les jeux anti-écrasement et les carters. Les arrêtés sur l'influenza aviaire obligent à protéger la nourriture des oiseaux sauvages.");

  // 7. Brevets
  s = content("Analyse des besoins");
  s.addText("Brevets : une solution libre d'utilisation", { placeholder: "title" });
  const brevets = [
    ["FR 2357174", "1976", "Distributeur automatique de nourriture pour jeune volaille", "EXPIRÉ", HEX.sage],
    ["FR 2460106", "1979", "Mangeoire à volailles avec réserve d'aliments", "EXPIRÉ", HEX.sage],
    ["EP 3751997 B1", "2019", "Trappe coulissante motorisée : cadre à paroi inclinée + double verrou à goupilles", "ACTIF EN FRANCE", HEX.red],
  ];
  brevets.forEach(([ref, an, d, st, col], i) => {
    const x = 0.5 + i * 3.05;
    card(s, x, 1.3, 2.85, 2.65, C.background2, "brevet " + ref);
    pill(s, st, x + 0.2, 1.5, st.length > 8 ? 1.7 : 0.95, col, C.background1, "statut " + ref);
    txt(s, ref, { x: x + 0.2, y: 1.95, w: 2.45, h: 0.45, fontSize: 20, bold: true, fontFace: THEME.headFontFace, color: C.text1 });
    txt(s, an, { x: x + 0.2, y: 2.4, w: 2.45, h: 0.3, fontSize: 12, color: C.accent6 });
    txt(s, d, { x: x + 0.2, y: 2.75, w: 2.45, h: 1.1, fontSize: 13, color: C.text2 });
  });
  card(s, 0.5, 4.15, 9.0, 0.8, C.text2, "règle");
  txt(s, [
    { text: "Nos trappes n'ont ni paroi inclinée ni verrou à goupilles : ", options: { bold: true, color: C.accent1 } },
    { text: "elles se verrouillent par une vis irréversible. Un brevet dure 20 ans maximum (CPI L611-2), et un prototype scolaire non commercial est autorisé (L613-5).", options: { color: C.background1 } },
  ], { x: 0.7, y: 4.15, w: 8.6, h: 0.8, fontSize: 13, valign: "middle" });
  s.addNotes("Deux brevets français sur les distributeurs sont expirés : on peut s'en inspirer librement. Le seul brevet actif qui nous concerne protège une trappe à double verrou à goupilles. Nos solutions sont différentes, puisqu'elles se verrouillent grâce à l'irréversibilité de la vis. C'est l'exigence 1.9 du cahier des charges.");

  // 8. CdC distributeur
  s = content("Analyse des besoins");
  s.addText("CdC modifié : le distributeur", { placeholder: "title" });
  const cdcD = [
    ["1.2.1", "390 / 450 g", "de grain par jour pour 3 poules (été / hiver)"],
    ["1.2.2", "3,2 kg", "de réserve minimum : 7 jours d'hiver (7 × 450 g)"],
    ["1.2.3", "1 ration", "restante : l'utilisateur est alerté pour remplir"],
    ["1.2.4", "2 par jour", "distributions automatiques, matin et soir"],
    ["1.2.5", "Fermée", "réserve à l'intérieur, interdite aux rongeurs et oiseaux"],
    ["1.2.6", "≤ 60 %", "d'humidité relative : les graines restent au sec"],
  ];
  cdcD.forEach(([id, big, d], i) => {
    const col = i % 3, row = Math.floor(i / 3), x = 0.5 + col * 3.05, y = 1.3 + row * 1.85;
    card(s, x, y, 2.85, 1.65, C.background2, "exigence " + id);
    txt(s, id, { x: x + 0.2, y: y + 0.15, w: 1, h: 0.28, fontSize: 11, bold: true, color: C.accent6 });
    txt(s, big, { x: x + 0.2, y: y + 0.42, w: 2.5, h: 0.5, fontSize: 24, bold: true, fontFace: THEME.headFontFace, color: i === 4 ? C.accent2 : C.text2 });
    txt(s, d, { x: x + 0.2, y: y + 0.95, w: 2.5, h: 0.65, fontSize: 12, color: C.text1 });
  });
  s.addNotes("L'exigence initiale disait seulement : alimentation automatique et quantité mesurée. Je l'ai rendue vérifiable avec des valeurs chiffrées : 150 g par poule et par jour en hiver, 130 g en été, une réserve de 7 jours comme l'Omlet Smart Feeder, deux distributions par jour, et une réserve fermée et au sec.");

  // 9. CdC trappe
  s = content("Analyse des besoins");
  s.addText("CdC modifié : la trappe", { placeholder: "title" });
  const cdcT = [
    ["1.7.1", "Verrouillage", "Impossible à soulever de l'extérieur (renard, fouine)", "ChickenGuard, Kerbl"],
    ["1.7.2", "Détection d'obstacle", "Réouverture, puis jusqu'à 3 nouvelles tentatives", "Chick'A"],
    ["1.7.3", "Anti-écrasement", "Le jeu trappe / cadre ne coince ni patte ni tête", "ISO 13854"],
    ["1.7.4", "Carter de protection", "Tout le mécanisme d'entraînement sous carter", "ISO 13857"],
    ["1.7.5", "Sécurité en cas de panne", "Fermeture sûre si la batterie est faible", "Run-Chicken T50"],
  ];
  cdcT.forEach(([id, t, d, src], i) => {
    const y = 1.25 + i * 0.75;
    card(s, 0.5, y, 9.0, 0.63, i % 2 ? C.background1 : C.background2, "exigence " + id);
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.65, y: y + 0.13, w: 0.75, h: 0.37, fill: { color: C.text2 }, line: { type: "none" }, rectRadius: 0.1, objectName: "id " + id });
    txt(s, id, { x: 0.65, y: y + 0.13, w: 0.75, h: 0.37, fontSize: 12, bold: true, color: C.accent1, align: "center", valign: "middle" });
    txt(s, t, { x: 1.6, y, w: 2.4, h: 0.63, fontSize: 14, bold: true, color: C.text1, valign: "middle" });
    txt(s, d, { x: 4.0, y, w: 3.75, h: 0.63, fontSize: 13, color: C.text2, valign: "middle" });
    txt(s, src, { x: 7.8, y, w: 1.55, h: 0.63, fontSize: 11, italic: true, color: C.accent6, align: "right", valign: "middle" });
  });
  s.addNotes("L'exigence 1.7 parlait seulement de protection contre les nuisibles. J'ai ajouté les prédateurs et la sécurité des poules elles-mêmes : verrouillage, détection d'obstacle, anti-écrasement, carter et comportement en cas de panne. Chaque ajout est justifié par une norme ou par un produit du marché.");

  // ===== Section 3 : Existant =====
  section("03", "L'existant", "8 trappes et 8 distributeurs du commerce passés au crible.", "Troisième partie : ce qui existe déjà sur le marché, et ce qui lui manque.");

  // 10. Trappes existantes
  s = content("L'existant");
  s.addText("Les trappes automatiques du commerce", { placeholder: "title" });
  s.addTable([
    [hdr("Produit"), hdr("Principe"), hdr("Sécurité / verrouillage"), hdr("Prix"), hdr("Limite pour nous")],
    ["Run-Chicken T50", "Porte verticale en alu", "Alu anti-prédateurs ; −26 à +60 °C", "≈ 150 $", "Produit fermé, non intégrable"],
    ["ChickenGuard Pro", "Fil qui lève la trappe", "Verrou vendu à part", "120–160 €", "Soulevable de l'extérieur"],
    ["Kerbl", "Coulissante sur rails", "Arrêt sur surcharge moteur", "≈ 166 €", "S'arrête sans se rouvrir"],
    ["Chick'A", "Cordon, trappe ≤ 1 kg", "Réouverture + 3 essais", "≈ 160 €", "Aucun verrou"],
    ["Giantex", "Verticale alu, solaire", "Inversion si obstacle", "—", "Mécanisme non visible"],
  ], tableOpts({ x: 0.5, y: 1.3, w: 9.0, colW: [1.65, 1.9, 2.3, 0.95, 2.2], rowH: 0.55, objectName: "tableau trappes" }));
  txt(s, "Aussi étudiés : Omlet Smart Autodoor, Freedomso (2 battants), Swanew (IPX4)", { x: 0.5, y: 4.75, w: 9, h: 0.3, fontSize: 11, italic: true, color: C.accent6 });
  s.addNotes("La plupart des portes du commerce lèvent la trappe avec un fil : un renard peut la soulever, le verrou est vendu à part. La gestion d'obstacle de la Chick'A, avec réouverture et trois essais, m'a servi de référence pour l'exigence 1.7.2.");

  // 11. Distributeurs existants
  s = content("L'existant");
  s.addText("Les distributeurs de grain du commerce", { placeholder: "title" });
  const dist = [
    ["Mangeoire à trémie", "≈ 20 €", "Simple, sans énergie", "Pas de dosage, grain accessible à tous"],
    ["Mangeoire à pédale", "5 à 10 kg", "Un rongeur est trop léger pour l'ouvrir", "Ni dosage, ni horaires, ni alerte"],
    ["Omlet Smart Feeder", "≈ 5 kg", "Fermée la nuit, alertes sur l'appli", "Ne dose pas la ration ; cher"],
    ["Agrainoirs 6 / 12 V", "89–207 €", "Horloge, jusqu'à 6 services par jour", "Projettent le grain à 8–20 m"],
    ["Distributeur croquettes", "≈ 40 €", "Portions précises de 10 g", "3 à 5 L : trop petit, pas d'extérieur"],
    ["DIY vis sans fin", "Matière", "Proche du besoin, fabricable", "Ni mesure de masse, ni alerte"],
  ];
  for (let i = 0; i < 6; i++) {
    const [t, p, plus, minus] = dist[i], col = i % 3, row = Math.floor(i / 3), x = 0.5 + col * 3.05, y = 1.25 + row * 1.9;
    card(s, x, y, 2.85, 1.72, C.background1, "distributeur " + t, true);
    txt(s, t, { x: x + 0.18, y: y + 0.14, w: 1.75, h: 0.5, fontSize: 14, bold: true, color: C.text1, valign: "middle" });
    txt(s, p, { x: x + 1.9, y: y + 0.14, w: 0.8, h: 0.5, fontSize: 12, bold: true, color: C.accent4, align: "right", valign: "middle" });
    s.addImage({ data: await icon(fa.FaPlusCircle, HEX.sage), x: x + 0.18, y: y + 0.75, w: 0.2, h: 0.2, objectName: "plus " + i, altText: "Point fort" });
    txt(s, plus, { x: x + 0.48, y: y + 0.68, w: 2.25, h: 0.45, fontSize: 12, color: C.text2 });
    s.addImage({ data: await icon(fa.FaMinusCircle, HEX.red), x: x + 0.18, y: y + 1.22, w: 0.2, h: 0.2, objectName: "moins " + i, altText: "Limite" });
    txt(s, minus, { x: x + 0.48, y: y + 1.15, w: 2.25, h: 0.45, fontSize: 12, color: C.text2 });
  }
  s.addNotes("Côté distributeurs, soit c'est simple mais sans dosage ni protection, soit c'est programmable mais le dosage se fait au temps, ou le grain est projeté partout. Le distributeur de croquettes dose bien mais il est trop petit.");

  // 12. Bilan existant
  s = content("L'existant");
  s.addText("Bilan : ce qui manque sur le marché", { placeholder: "title" });
  const gaps = [
    ["Aucun ne mesure la masse vraiment distribuée", "Compter les doses (alvéoles ou tours), réglées par pesée à l'étalonnage"],
    ["Aucun ne dose ET ne ferme la réserve", "Le mécanisme de dosage ferme lui-même la réserve"],
    ["Trappes à fil, soulevables de l'extérieur", "Mécanisme irréversible (vis) qui bloque la trappe fermée"],
    ["Détection d'obstacle rarement expliquée", "Mesure du courant moteur : arrêt, réouverture, nouvel essai"],
  ];
  await iconCircle(s, fa.FaSearch, 0.5, 1.2, 0.5, HEX.red, HEX.white, "icône constat");
  txt(s, "Constat", { x: 1.1, y: 1.25, w: 3, h: 0.4, fontSize: 17, bold: true, color: C.accent2, valign: "middle" });
  await iconCircle(s, fa.FaLightbulb, 5.15, 1.2, 0.5, HEX.sage, HEX.white, "icône piste");
  txt(s, "Notre piste", { x: 5.75, y: 1.25, w: 3, h: 0.4, fontSize: 17, bold: true, color: C.accent3, valign: "middle" });
  gaps.forEach(([p, sol], k) => {
    const y = 1.9 + k * 0.78;
    card(s, 0.5, y, 4.15, 0.65, C.background2, "constat " + (k + 1));
    txt(s, p, { x: 0.7, y, w: 3.8, h: 0.65, fontSize: 13, color: C.text1, valign: "middle" });
    arrow(s, 4.72, y + 0.32, 0.36, HEX.yolk, "flèche " + k);
    card(s, 5.15, y, 4.35, 0.65, C.text2, "piste " + (k + 1));
    txt(s, sol, { x: 5.35, y, w: 4.0, h: 0.65, fontSize: 13, color: C.background1, valign: "middle" });
  });
  s.addNotes("C'est la slide clé de l'analyse de l'existant : quatre manques du marché, et pour chacun la piste que j'ai suivie dans la recherche de solutions.");

  // ===== Section 4 : Recherche de solutions =====
  section("04", "Recherche de solutions", "Méthode de créativité : 3 idées de trappe, 3 idées de distributeur.", "Quatrième partie : les idées trouvées par la méthode de créativité, puis le choix par matrices.");

  // 13. 3 trappes
  s = content("Recherche de solutions");
  s.addText("Trois idées de trappe", { placeholder: "title" });
  const trappes = [
    ["3d_t1.png", "T1 · Guillotine + vis centrée", "Le moteur tourne la vis, l'écrou fixé en haut de la trappe la fait monter ; la vis rentre dans la trappe."],
    ["3d_t2.png", "T2 · Coulissante à crémaillère", "Un pignon au bord de l'ouverture entraîne la crémaillère : la trappe glisse sur le côté."],
    ["3d_t3.png", "T3 · Double coulissante", "Deux battants s'écartent du centre, chacun poussé par son moteur et sa vis."],
  ];
  for (let i = 0; i < 3; i++) {
    const [f, t, d] = trappes[i], x = 0.5 + i * 3.05;
    frame(s, x, 1.25, 2.85, 1.65, "cadre " + t);
    await img(s, f, x + 0.08, 1.3, 2.69, 1.55, "Vue 3D " + t);
    txt(s, t, { x, y: 3.05, w: 2.85, h: 0.4, fontSize: 15, bold: true, color: C.text1 });
    txt(s, d, { x, y: 3.45, w: 2.85, h: 1.0, fontSize: 13, color: C.text2 });
  }
  card(s, 0.5, 4.45, 9.0, 0.5, C.background2, "point commun");
  txt(s, [{ text: "Point commun : ", options: { bold: true, color: C.text2 } }, { text: "toutes se verrouillent par un mécanisme irréversible, sans pièce en plus.", options: { color: C.text1 } }], { x: 0.7, y: 4.45, w: 8.6, h: 0.5, fontSize: 13, valign: "middle" });
  s.addNotes("Trois idées de trappe. Dans les trois, le verrouillage vient de l'irréversibilité du mécanisme : vis trapézoïdale, ou roue et vis sans fin pour la crémaillère. Pas besoin de verrou séparé.");

  // 14. 3 distributeurs
  s = content("Recherche de solutions");
  s.addText("Trois idées de distributeur", { placeholder: "title" });
  const distribs = [
    ["3d_d1.png", "D1 · Roue alvéolée", "Une roue à 6 alvéoles de 15 g tourne sous la réserve ; ration = nombre d'alvéoles vidées."],
    ["3d_d2.png", "D2 · Vis + comptage de tours", "Une vis sans fin pousse le grain ; un capteur Hall compte les tours (≈ 11 g par tour)."],
    ["3d_d3.png", "D3 · Tapis roulant", "Une bande emporte le grain jusqu'à la mangeoire ; dosage au temps de marche du tapis."],
  ];
  for (let i = 0; i < 3; i++) {
    const [f, t, d] = distribs[i], x = 0.5 + i * 3.05;
    frame(s, x, 1.25, 2.85, 1.65, "cadre " + t);
    await img(s, f, x + 0.08, 1.3, 2.69, 1.55, "Vue 3D " + t);
    txt(s, t, { x, y: 3.05, w: 2.85, h: 0.4, fontSize: 15, bold: true, color: C.text1 });
    txt(s, d, { x, y: 3.45, w: 2.85, h: 1.0, fontSize: 13, color: C.text2 });
  }
  card(s, 0.5, 4.45, 9.0, 0.5, C.background2, "point commun");
  txt(s, [{ text: "Point commun : ", options: { bold: true, color: C.text2 } }, { text: "trémie de 5 L à l'intérieur du poulailler, couvercle étanche, capteur de niveau.", options: { color: C.text1 } }], { x: 0.7, y: 4.45, w: 8.6, h: 0.5, fontSize: 13, valign: "middle" });
  s.addNotes("Trois idées de distributeur. La différence porte sur la façon de doser : par volume d'alvéoles, par nombre de tours de vis, ou au temps de marche d'un tapis.");

  // 15-16. Matrices
  const matrice = async (title, crit, names, scores, totals, best, notes) => {
    s = content("Recherche de solutions");
    s.addText(title, { placeholder: "title" });
    s.addChart(pres.charts.BAR, [{ name: "Total pondéré", labels: names, values: totals }], {
      x: 0.4, y: 1.2, w: 3.6, h: 3.8, barDir: "col", chartColors: names.map((_, k) => (k === best ? HEX.yolk : "B9C2B5")), barGapWidthPct: 40,
      showValue: true, dataLabelPosition: "outEnd", dataLabelColor: HEX.dark, dataLabelFontSize: 12, dataLabelFontBold: true, dataLabelFontFace: "+mn-lt", dataLabelFormatCode: "0.00",
      catAxisLabelColor: HEX.green, catAxisLabelFontSize: 11, catAxisLabelFontFace: "+mn-lt", valAxisHidden: true, valAxisMinVal: 0, valAxisMaxVal: 5,
      valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: false,
      showTitle: true, title: "Total pondéré (sur 5)", titleFontSize: 13, titleColor: HEX.dark, titleFontFace: "+mn-lt",
    });
    const hl = (v, k) => (k === best ? { text: String(v), options: { bold: true, fill: { color: "FCE9B8" } } } : String(v));
    const rows = [[hdr("Critère"), hdr("Poids"), ...names.map((n) => hdr(n.split(" ")[0]))]];
    crit.forEach((c, r) => rows.push([c[0], String(c[1]), ...scores[r].map(hl)]));
    s.addTable(rows, tableOpts({ x: 4.3, y: 1.3, w: 5.2, colW: [2.9, 0.7, 0.53, 0.53, 0.54], rowH: 0.38, fontSize: 11, align: "left", objectName: "matrice" }));
    txt(s, "Notes de 1 (mauvais) à 5 (très bon) ; poids de 1 à 3", { x: 4.3, y: 4.85, w: 5.2, h: 0.25, fontSize: 10, italic: true, color: C.accent6 });
    s.addNotes(notes);
  };
  await matrice("Matrice de choix : la trappe",
    [["Verrouillage fermé (1.7.1)", 3], ["Détection d'obstacle (1.7.2)", 2], ["Anti-écrasement (1.7.3)", 3], ["Sûreté batterie faible (1.7.5)", 2], ["Consommation d'énergie", 2], ["Facilité de fabrication", 2], ["Encombrement", 1], ["Coût", 1]],
    ["T1 Guillotine", "T2 Crémaillère", "T3 Double"],
    [[5, 3, 5], [4, 4, 4], [4, 4, 3], [3, 3, 3], [3, 4, 2], [4, 3, 4], [3, 2, 3], [4, 3, 2]],
    [3.88, 3.38, 3.44], 0,
    "T1 arrive en tête avec 3,88 sur 5 : meilleur verrouillage, bon anti-écrasement et facile à fabriquer. T3 est deuxième avec 3,44 ; elle sera présentée comme variante. T2 est pénalisée par son verrouillage moins sûr et son encombrement.");
  await matrice("Matrice de choix : le distributeur",
    [["Précision de la ration (1.2.1)", 3], ["Mesure de la quantité (1.2.1)", 2], ["Alerte cuve presque vide (1.2.3)", 2], ["Réserve fermée (1.2.5)", 3], ["Pas de blocage par les graines", 2], ["Facilité de fabrication", 2], ["Consommation d'énergie", 1], ["Coût", 1]],
    ["D1 Roue", "D2 Vis", "D3 Tapis"],
    [[5, 4, 3], [4, 4, 2], [4, 4, 3], [5, 5, 4], [3, 3, 4], [4, 4, 3], [4, 3, 3], [4, 4, 3]],
    [4.25, 4.0, 3.19], 0,
    "D1, la roue alvéolée, gagne avec 4,25 : dosage le plus précis et réserve toujours fermée. D2 suit de près avec 4,00 ; ce sera la variante. D3, le tapis, n'est pas retenu : la ration n'est qu'estimée au temps.");

  // ===== Section 5 : Solutions retenues =====
  section("05", "Solutions retenues", "Trappe T1 et distributeur D1, à valider aujourd'hui.", "Dernière partie : les deux solutions retenues, en détail.");

  // 17. T1 plan
  s = content("Solutions retenues");
  s.addText("T1 : la trappe guillotine à vis centrée", { placeholder: "title", fontSize: 28 });
  frame(s, 0.5, 1.25, 5.4, 3.7, "cadre plan T1");
  await img(s, "2d_t1.png", 0.6, 1.32, 5.2, 3.56, "Plan 2D coté de la trappe T1");
  const t1 = [["300 × 350 mm", "passage pour 3 poules de race standard"], ["330 × 380 mm", "trappe de ≈ 20 mm d'épaisseur"], ["380 mm", "de course, seuil à 150 mm du sol"], ["Tr10 × 2", "vis trapézoïdale irréversible"], ["12 V", "moteur CC + réducteur, au centre"]];
  t1.forEach(([v, l], k) => {
    const y = 1.25 + k * 0.75;
    txt(s, v, { x: 6.2, y, w: 3.3, h: 0.38, fontSize: 18, bold: true, fontFace: THEME.headFontFace, color: C.text2 });
    txt(s, l, { x: 6.2, y: y + 0.36, w: 3.3, h: 0.3, fontSize: 12, color: C.text1 });
  });
  s.addNotes("Plan coté de T1. La trappe recouvre l'ouverture de 15 mm sur les côtés et de 30 mm en haut. La vis est au centre : la trappe est tirée droit et ne se coince pas dans les rails. En montant, la vis rentre dans un trou au milieu de la trappe.");

  // 18. T1 fonctions
  s = content("Solutions retenues");
  s.addText("T1 : une réponse à chaque exigence", { placeholder: "title" });
  const ft = [
    [fa.FaArrowsAltV, "Guider", "Trappe verticale dans 2 rails en U"],
    [fa.FaCogs, "Transformer le mouvement", "Vis au centre, écrou en haut de la trappe"],
    [fa.FaLock, "Verrouiller (1.7.1)", "Vis irréversible : aucune pièce en plus"],
    [fa.FaExclamationTriangle, "Détecter un obstacle (1.7.2)", "Courant moteur : arrêt, réouverture, nouvel essai"],
    [fa.FaHandPaper, "Éviter l'écrasement (1.7.3)", "Jeu selon ISO 13854 + joint souple en bas"],
    [fa.FaShieldAlt, "Protéger (1.7.4)", "Carter imprimé 3D en PETG (ISO 13857)"],
    [fa.FaBatteryQuarter, "Batterie faible (1.7.5)", "Seuil de tension : fermeture prioritaire"],
    [fa.FaBolt, "Motoriser", "Moteur CC 12 V + réducteur (à confirmer avec l'EE)"],
  ];
  for (let i = 0; i < 8; i++) {
    const [ic, t, d] = ft[i], col = i % 2, row = Math.floor(i / 2), x = 0.5 + col * 4.6, y = 1.25 + row * 0.93;
    card(s, x, y, 4.4, 0.8, C.background2, "fonction " + t);
    await iconCircle(s, ic, x + 0.15, y + 0.13, 0.54, HEX.green, HEX.yolk, "icône " + t);
    txt(s, t, { x: x + 0.85, y: y + 0.08, w: 3.45, h: 0.32, fontSize: 14, bold: true, color: C.text1 });
    txt(s, d, { x: x + 0.85, y: y + 0.4, w: 3.45, h: 0.32, fontSize: 12, color: C.text2 });
  }
  s.addNotes("Pour chaque fonction technique, la solution choisie. Point important pour le SIN : comme la vis est irréversible, la trappe ne peut pas tomber seule. Il faut donc la fermer avant que la batterie soit vide, d'où le seuil de tension.");

  // 19. D1 plan
  s = content("Solutions retenues");
  s.addText("D1 : le distributeur à roue alvéolée", { placeholder: "title", fontSize: 28 });
  frame(s, 0.5, 1.25, 5.4, 3.7, "cadre plan D1");
  await img(s, "2d_d1.png", 0.6, 1.32, 5.2, 3.56, "Plan 2D coté du distributeur D1");
  const d1 = [["5 L ≈ 3,5 kg", "de réserve, plus que les 3,2 kg exigés"], ["6 × 15 g", "alvéoles sur une roue Ø 80, largeur 60"], ["10 tr/min", "motoréducteur 12 V, 1 alvéole par seconde"], ["6 aimants + Hall", "1 impulsion par alvéole vidée"], ["≈ 450 g", "seuil d'alerte du capteur à ultrasons"]];
  d1.forEach(([v, l], k) => {
    const y = 1.25 + k * 0.75;
    txt(s, v, { x: 6.2, y, w: 3.3, h: 0.38, fontSize: 18, bold: true, fontFace: THEME.headFontFace, color: C.text2 });
    txt(s, l, { x: 6.2, y: y + 0.36, w: 3.3, h: 0.3, fontSize: 12, color: C.text1 });
  });
  s.addNotes("Plan coté de D1. La réserve de 5 litres est à l'intérieur du poulailler, avec un couvercle à joint et du silicagel. Le bord de la mangeoire est entre 150 et 200 mm du sol, à hauteur du dos des poules.");

  // 20. Calcul de la ration
  s = content("Solutions retenues");
  s.addText("Le calcul de la ration", { placeholder: "title" });
  const flow = (y, label, col, vals) => {
    txt(s, label, { x: 0.5, y, w: 1.1, h: 0.9, fontSize: 16, bold: true, color: col, valign: "middle" });
    vals.forEach(([v, l], k) => {
      const x = 1.6 + k * 2.0;
      card(s, x, y, 1.65, 0.9, k === 3 ? C.text2 : C.background2, label + " " + k);
      txt(s, v, { x: x + 0.1, y: y + 0.08, w: 1.45, h: 0.45, fontSize: 20, bold: true, fontFace: THEME.headFontFace, color: k === 3 ? C.accent1 : C.text1, align: "center" });
      txt(s, l, { x: x + 0.1, y: y + 0.52, w: 1.45, h: 0.3, fontSize: 11, color: k === 3 ? C.background1 : C.text2, align: "center" });
      if (k < 3) arrow(s, x + 1.68, y + 0.45, 0.29, HEX.yolk, "flèche " + label + k);
    });
  };
  flow(1.3, "Hiver", C.accent5, [["3 × 150 g", "3 poules"], ["450 g", "par jour"], ["225 g", "par service (× 2)"], ["15", "alvéoles de 15 g"]]);
  flow(2.45, "Été", C.accent1, [["3 × 130 g", "3 poules"], ["390 g", "par jour"], ["195 g", "par service (× 2)"], ["13", "alvéoles de 15 g"]]);
  card(s, 0.5, 3.65, 9.0, 1.25, C.background2, "vérification réserve");
  await iconCircle(s, fa.FaCheckCircle, 0.75, 3.95, 0.65, HEX.sage, HEX.white, "icône vérification");
  txt(s, "Vérification de la réserve (1.2.2)", { x: 1.6, y: 3.8, w: 7.7, h: 0.4, fontSize: 15, bold: true, color: C.text1 });
  txt(s, "7 jours × 450 g = 3,15 kg ≤ 3,5 kg de grain dans la trémie de 5 L : l'autonomie de 7 jours est tenue, même en hiver.", { x: 1.6, y: 4.2, w: 7.7, h: 0.6, fontSize: 13, color: C.text2 });
  s.addNotes("Le dosage se fait au volume : chaque alvéole contient environ 15 g, valeur à étalonner une fois par pesée avec le vrai mélange de grains. En hiver, 15 alvéoles par service, soit deux tours et demi de roue ; en été, 13. La trémie de 5 litres couvre les 7 jours d'hiver avec une marge.");

  // 21. D1 fonctionnement
  s = content("Solutions retenues");
  s.addText("D1 : fonctionnement et sécurités", { placeholder: "title" });
  frame(s, 0.5, 1.25, 4.6, 2.6, "cadre 3D D1");
  await img(s, "3d_d1.png", 0.6, 1.32, 4.4, 2.46, "Vue 3D du distributeur D1");
  txt(s, "Une palette bouche toujours la sortie : la réserve reste fermée aux rongeurs.", { x: 0.5, y: 4.0, w: 4.6, h: 0.8, fontSize: 13, italic: true, color: C.text2 });
  const secu = [
    [fa.FaLock, "Réserve fermée (1.2.5)", "Toujours fermée par la roue, à l'intérieur du poulailler"],
    [fa.FaTint, "Graines au sec (1.2.6)", "Couvercle avec joint + sachet de silicagel"],
    [fa.FaBell, "Cuve presque vide (1.2.3)", "Capteur à ultrasons : alerte à ≈ 450 g restants"],
    [fa.FaExclamationTriangle, "Blocage de la roue", "Pas d'impulsion Hall ou surintensité : arrêt + alerte"],
  ];
  for (let i = 0; i < 4; i++) {
    const [ic, t, d] = secu[i], y = 1.25 + i * 0.92;
    await iconCircle(s, ic, 5.4, y + 0.05, 0.55, HEX.yolk, HEX.dark, "icône " + t);
    txt(s, t, { x: 6.1, y, w: 3.4, h: 0.32, fontSize: 14, bold: true, color: C.text1 });
    txt(s, d, { x: 6.1, y: y + 0.32, w: 3.4, h: 0.5, fontSize: 12, color: C.text2 });
  }
  s.addNotes("Le grain peut se coincer entre une palette et le carter : le bout des palettes sera souple. Si le capteur Hall ne voit plus d'impulsion alors que le moteur est alimenté, la carte coupe le moteur et alerte l'utilisateur, comme pour la trappe.");

  // 22. Variantes
  s = content("Solutions retenues");
  s.addText("Les variantes, classées 2es", { placeholder: "title" });
  const vars = [
    ["3d_t3.png", "T3 · Double coulissante", "3,44 / 5", ["On peut n'ouvrir qu'un battant l'hiver", "Si un moteur tombe en panne, l'autre battant marche"], ["2 moteurs : plus cher et plus de consommation", "Battants à synchroniser par le programme"]],
    ["3d_d2.png", "D2 · Vis + comptage de tours", "4,00 / 5", ["Simple et pas cher (aimant + Hall < 2 €)", "Blocage détecté : plus d'impulsion"], ["Ration estimée à ±5 à 10 %", "Vis plus difficile à imprimer"]],
  ];
  for (let i = 0; i < 2; i++) {
    const [f, t, sc, plus, minus] = vars[i], x = 0.5 + i * 4.6;
    card(s, x, 1.25, 4.4, 3.7, C.background2, "variante " + t);
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x + 0.2, y: 1.45, w: 1.7, h: 1.4, fill: { color: C.background1 }, line: { type: "none" }, rectRadius: 0.08, objectName: "fond image " + t });
    await img(s, f, x + 0.25, 1.5, 1.6, 1.3, "Vue 3D " + t);
    txt(s, t, { x: x + 2.1, y: 1.5, w: 2.15, h: 0.7, fontSize: 15, bold: true, color: C.text1 });
    txt(s, sc, { x: x + 2.1, y: 2.25, w: 2.15, h: 0.5, fontSize: 22, bold: true, fontFace: THEME.headFontFace, color: C.accent1 });
    const list = [...plus.map((p) => [fa.FaPlusCircle, HEX.sage, p]), ...minus.map((m) => [fa.FaMinusCircle, HEX.red, m])];
    for (let k = 0; k < list.length; k++) {
      const [ic, col, tx] = list[k], y = 3.05 + k * 0.45;
      s.addImage({ data: await icon(ic, col), x: x + 0.2, y: y + 0.07, w: 0.2, h: 0.2, objectName: "repère " + i + k, altText: col === HEX.sage ? "Point fort" : "Limite" });
      txt(s, tx, { x: x + 0.5, y, w: 3.75, h: 0.35, fontSize: 12, color: C.text1, valign: "middle" });
    }
  }
  s.addNotes("Je présente aussi les variantes classées deuxièmes, au cas où la revue ne valide pas T1 ou D1 : la double porte coulissante à deux moteurs, et le distributeur à vis sans fin avec comptage de tours.");

  // 23. Interfaces
  s = content("Solutions retenues");
  s.addText("Les interfaces avec l'équipe", { placeholder: "title" });
  s.addShape(pres.shapes.OVAL, { x: 3.9, y: 2.0, w: 2.2, h: 2.2, fill: { color: C.text2 }, line: { type: "none" }, objectName: "ITEC" });
  txt(s, "ITEC", { x: 3.9, y: 2.0, w: 2.2, h: 2.2, fontSize: 28, bold: true, fontFace: THEME.headFontFace, color: C.accent1, align: "center", valign: "middle" });
  const itf = [
    ["SIN", 0.5, 1.25, "Pilote la trappe et le distributeur : courant moteur, seuil batterie, capteur Hall, ultrasons"],
    ["EE", 6.4, 1.25, "Batterie 12 V à confirmer, choix et consommation des moteurs"],
    ["AC", 3.25, 4.35, "Intégration de la trappe dans le mur, réserve à l'intérieur"],
  ];
  itf.forEach(([t, x, y, d], k) => {
    const w = k === 2 ? 3.5 : 3.1, h = k === 2 ? 0.75 : 1.55;
    card(s, x, y, w, h, C.background2, "interface " + t);
    txt(s, t, { x: x + 0.2, y: y + 0.1, w: 0.8, h: 0.4, fontSize: 18, bold: true, color: C.accent2 });
    txt(s, d, k === 2 ? { x: x + 0.85, y: y + 0.08, w: w - 1.0, h: h - 0.16, fontSize: 12, color: C.text1, valign: "middle" } : { x: x + 0.2, y: y + 0.5, w: w - 0.4, h: h - 0.6, fontSize: 12, color: C.text1 });
  });
  s.addShape(pres.shapes.LINE, { x: 3.6, y: 2.4, w: 0.45, h: 0.25, line: { color: HEX.gray, width: 1.25, dashType: "dash" }, objectName: "lien SIN" });
  s.addShape(pres.shapes.LINE, { x: 5.95, y: 2.4, w: 0.45, h: 0.25, flipH: true, line: { color: HEX.gray, width: 1.25, dashType: "dash" }, objectName: "lien EE" });
  s.addShape(pres.shapes.LINE, { x: 5.0, y: 4.2, w: 0, h: 0.15, line: { color: HEX.gray, width: 1.25, dashType: "dash" }, objectName: "lien AC" });
  s.addNotes("Ma partie est au centre de trois interfaces. Le SIN programme le pilotage : mesure du courant pour l'obstacle, seuil de batterie, comptage des alvéoles. L'EE doit confirmer la tension de 12 V et valider la consommation. L'AC intègre la trappe dans le mur et prévoit la place de la réserve.");

  // 24. Prochaines étapes
  s = content("Solutions retenues");
  s.addText("Prochaines étapes", { placeholder: "title" });
  const steps = [
    ["Déc. 2026", "Revue n°1", "Validation de T1 et D1", true],
    ["34 h", "Modélisation", "Composants de la solution choisie", false],
    ["5 h", "Matériaux", "Simulations mécaniques et ACV", false],
    ["5 h", "Assemblage", "Maquette numérique du système", false],
    ["Fév. 2027", "Revue n°2", "Point d'étape", true],
    ["10 h", "Prototype", "Usinage, intégration, validation", false],
  ];
  s.addShape(pres.shapes.LINE, { x: 0.8, y: 2.05, w: 8.4, h: 0, line: { color: "D5DDD2", width: 3 }, objectName: "frise" });
  steps.forEach(([d, t, sub, ms], k) => {
    const x = 0.5 + k * 1.52, cx = x + 0.6;
    txt(s, d, { x, y: 1.3, w: 1.4, h: 0.35, fontSize: 13, bold: true, color: ms ? C.accent2 : C.accent1, align: "center" });
    s.addShape(pres.shapes.OVAL, { x: cx - 0.17, y: 1.88, w: 0.34, h: 0.34, fill: { color: ms ? C.accent2 : C.accent1 }, line: { color: C.background1, width: 2 }, objectName: "point " + t });
    card(s, x, 2.45, 1.3, 1.6, ms ? C.text2 : C.background2, "étape " + t);
    txt(s, t, { x: x + 0.1, y: 2.6, w: 1.1, h: 0.4, fontSize: 14, bold: true, color: ms ? C.background1 : C.text1, align: "center" });
    txt(s, sub, { x: x + 0.1, y: 3.05, w: 1.1, h: 0.9, fontSize: 11, color: ms ? C.background2 : C.text2, align: "center" });
  });
  card(s, 0.5, 4.35, 9.0, 0.6, C.background2, "fin");
  txt(s, [{ text: "Puis : ", options: { bold: true, color: C.text2 } }, { text: "revue n°3 du 3 au 5 mai 2027, et les deux questions du grand oral pour le 21 mai 2027.", options: { color: C.text1 } }], { x: 0.7, y: 4.35, w: 8.6, h: 0.6, fontSize: 13, valign: "middle" });
  s.addNotes("Après validation aujourd'hui, la grosse étape est la modélisation des composants, 34 heures, puis le choix des matériaux avec simulations et ACV, et l'assemblage sur la maquette numérique avant la revue n°2. Ensuite viennent le prototypage et la validation.");

  // 25. Conclusion
  s = pres.addSlide({ masterName: "TITRE", sectionTitle: "Solutions retenues" });
  s.addText("En résumé", { placeholder: "title" });
  s.addText("Une trappe impossible à forcer et une ration mesurée, prêtes à modéliser", { placeholder: "body" });
  const concl = [[fa.FaClipboardCheck, "12 exigences ajoutées ou précisées"], [fa.FaSearch, "16 produits et 3 brevets analysés"], [fa.FaCheckCircle, "T1 + D1 retenues, T3 + D2 en variantes"]];
  for (let k = 0; k < 3; k++) {
    const y = 1.3 + k * 1.05;
    await iconCircle(s, concl[k][0], 6.5, y, 0.75, HEX.yolk, HEX.dark, "icône " + concl[k][1]);
    txt(s, concl[k][1], { x: 7.4, y, w: 2.2, h: 0.75, fontSize: 14, bold: true, color: C.background1, valign: "middle" });
  }
  s.addNotes("En résumé : un cahier des charges précisé et chiffré, une analyse de l'existant et des brevets, et deux solutions choisies par matrice, avec leurs variantes. Je demande la validation de T1 et D1 pour lancer la modélisation.");

  // 26. Merci
  s = pres.addSlide({ masterName: "TITRE", sectionTitle: "Solutions retenues" });
  s.addText("Merci !", { placeholder: "title" });
  s.addText("Place à vos questions", { placeholder: "body" });
  s.addShape(pres.shapes.OVAL, { x: 6.55, y: 1.05, w: 3.0, h: 3.0, fill: { color: C.text2 }, line: { type: "none" }, objectName: "disque" });
  s.addImage({ data: await icon(gi.GiEggClutch, HEX.yolk), x: 7.1, y: 1.6, w: 1.9, h: 1.9, objectName: "œufs", altText: "Œufs" });
  s.addNotes("Merci de votre attention. Questions ?");

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("written", OUT);
})().catch((e) => { console.error(e); process.exit(1); });
