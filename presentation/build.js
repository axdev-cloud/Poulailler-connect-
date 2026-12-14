const pptxgen = require("pptxgenjs");
const React = require("react");
const RDS = require("react-dom/server");
const sharp = require("sharp");
const gi = require("react-icons/gi");
const fa = require("react-icons/fa");
const { applyTheme } = require("./apply_theme.js");

const OUT = process.argv[2] || "Poulailler_Connecte.pptx";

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
pres.subject = "Présentation du projet";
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
    { text: { text: "Poulailler Connecté", options: { x: 0.5, y: 5.2, w: 4, h: 0.25, fontSize: 10, color: C.accent6, margin: 0 } } },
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

(async () => {
  // ===== 1. Titre =====
  pres.addSection({ title: "Introduction" });
  let s = pres.addSlide({ masterName: "TITRE", sectionTitle: "Introduction" });
  s.addText("Poulailler Connecté", { placeholder: "title" });
  s.addText("Automatiser, surveiller et protéger les poules depuis son téléphone", { placeholder: "body" });
  s.addShape(pres.shapes.OVAL, { x: 6.55, y: 1.05, w: 3.0, h: 3.0, fill: { color: C.text2 }, line: { type: "none" }, objectName: "disque" });
  s.addImage({ data: await icon(gi.GiChicken, HEX.yolk), x: 7.1, y: 1.6, w: 1.9, h: 1.9, objectName: "poule", altText: "Poule" });
  await iconCircle(s, fa.FaWifi, 8.85, 1.0, 0.7, HEX.yolk, HEX.dark, "wifi");
  txt(s, "Projet de fin d'année · 2026", { x: 0.6, y: 4.75, w: 5, h: 0.3, fontSize: 12, color: C.accent6 });
  s.addNotes("Présentation du projet Poulailler Connecté : un poulailler qui s'ouvre, se ferme et se surveille tout seul, piloté depuis une application.");

  // ===== 2. Sommaire =====
  s = content("Introduction");
  s.addText("Au programme", { placeholder: "title" });
  const agenda = [
    ["01", "Contexte", "Pourquoi un poulailler connecté ?"],
    ["02", "La solution", "Ce que fait le système"],
    ["03", "Architecture", "Matériel, logiciel, communication"],
    ["04", "Réalisation", "Budget, planning, tests"],
    ["05", "Bilan", "Difficultés, résultats, suite"],
  ];
  agenda.forEach(([n, t, d], i) => {
    const x = 0.5 + i * 1.84;
    card(s, x, 1.45, 1.66, 3.3, i === 2 ? C.text2 : C.background2, "étape " + n);
    const dark = i === 2;
    txt(s, n, { x: x + 0.2, y: 1.7, w: 1.3, h: 0.8, fontSize: 40, bold: true, fontFace: THEME.headFontFace, color: C.accent1 });
    txt(s, t, { x: x + 0.2, y: 2.75, w: 1.35, h: 0.45, fontSize: 18, bold: true, color: dark ? C.background1 : C.text1 });
    txt(s, d, { x: x + 0.2, y: 3.25, w: 1.3, h: 1.2, fontSize: 14, color: dark ? C.background2 : C.text2 });
  });
  s.addNotes("Cinq parties : le contexte, la solution, l'architecture technique, la réalisation et le bilan.");

  // ===== Section 1 =====
  section("01", "Contexte", "Avoir des poules, c'est une contrainte tous les jours, matin et soir.", "On commence par le problème que le projet résout.");

  // ===== 4. Le constat =====
  s = content("Contexte");
  s.addText("Le constat : un poulailler demande une présence quotidienne", { placeholder: "title", fontSize: 26 });
  const stats = [
    [gi.GiFox, "1 nuit", "suffit à un renard pour décimer un poulailler resté ouvert", HEX.red],
    [fa.FaClock, "2× / jour", "ouvrir à l'aube, fermer au crépuscule, 365 jours par an", HEX.yolk],
    [fa.FaThermometerHalf, "-5 à 35 °C", "écart de température à surveiller entre l'hiver et l'été", HEX.sky],
    [fa.FaTint, "~250 mL", "d'eau par poule et par jour, à ne jamais laisser manquer", HEX.sage],
  ];
  for (let i = 0; i < 4; i++) {
    const [ic, big, lab, col] = stats[i];
    const x = 0.5 + i * 2.3;
    card(s, x, 1.4, 2.1, 3.4, C.background2, "constat " + (i + 1));
    await iconCircle(s, ic, x + 0.25, 1.65, 0.75, col, HEX.white, "icône constat " + (i + 1));
    txt(s, big, { x: x + 0.25, y: 2.6, w: 1.7, h: 0.6, fontSize: 24, bold: true, fontFace: THEME.headFontFace, color: C.text1 });
    txt(s, lab, { x: x + 0.25, y: 3.25, w: 1.7, h: 1.4, fontSize: 14, color: C.text2 });
  }
  s.addNotes("Le vrai problème : la régularité. Il faut ouvrir et fermer chaque jour, même en vacances. Un oubli le soir et un prédateur peut entrer. Ordres de grandeur indicatifs.");

  // ===== 5. Objectifs =====
  s = content("Contexte");
  s.addText("Nos objectifs", { placeholder: "title" });
  const objs = [
    [fa.FaDoorOpen, "Automatiser", "Ouvrir et fermer la porte seule, selon la lumière ou l'heure"],
    [fa.FaShieldAlt, "Protéger", "Garantir la fermeture la nuit et alerter si la porte bloque"],
    [fa.FaChartLine, "Surveiller", "Mesurer température, humidité, eau et nourriture"],
    [fa.FaMobileAlt, "Piloter à distance", "Tout voir et commander depuis une application mobile"],
  ];
  for (let i = 0; i < 4; i++) {
    const [ic, t, d] = objs[i];
    const col = i % 2, row = Math.floor(i / 2);
    const x = 0.5 + col * 4.6, y = 1.35 + row * 1.85;
    card(s, x, y, 4.4, 1.65, C.background2, "objectif " + (i + 1));
    await iconCircle(s, ic, x + 0.3, y + 0.42, 0.8, HEX.green, HEX.yolk, "icône objectif " + (i + 1));
    txt(s, t, { x: x + 1.35, y: y + 0.3, w: 2.85, h: 0.4, fontSize: 18, bold: true, color: C.text1 });
    txt(s, d, { x: x + 1.35, y: y + 0.75, w: 2.85, h: 0.75, fontSize: 14, color: C.text2 });
  }
  s.addNotes("Quatre objectifs qui guident tout le projet : automatiser, protéger, surveiller, piloter à distance.");

  // ===== Section 2 =====
  section("02", "La solution", "Un poulailler qui s'occupe de lui-même, et qui vous prévient.", "Voici ce que nous avons conçu.");

  // ===== 7. Vue d'ensemble =====
  s = content("La solution");
  s.addText("Vue d'ensemble du système", { placeholder: "title" });
  s.addShape(pres.shapes.OVAL, { x: 3.75, y: 1.6, w: 2.5, h: 2.5, fill: { color: C.text2 }, line: { type: "none" }, objectName: "cœur" });
  s.addImage({ data: await icon(gi.GiChicken, HEX.yolk), x: 4.3, y: 1.95, w: 1.4, h: 1.4, objectName: "poulailler", altText: "Poulailler" });
  txt(s, "Boîtier ESP32", { x: 3.75, y: 3.4, w: 2.5, h: 0.35, fontSize: 14, bold: true, color: C.background1, align: "center" });
  const around = [
    [fa.FaDoorOpen, "Porte motorisée", 0.5, 1.4], [fa.FaSun, "Capteur de lumière", 0.5, 2.55], [fa.FaThermometerHalf, "Température & humidité", 0.5, 3.7],
    [fa.FaTint, "Niveau d'eau", 6.75, 1.4], [gi.GiWheat, "Niveau de grain", 6.75, 2.55], [fa.FaMobileAlt, "Application mobile", 6.75, 3.7],
  ];
  for (const [ic, lab, x, y] of around) {
    card(s, x, y, 2.75, 0.85, C.background2, lab);
    await iconCircle(s, ic, x + 0.15, y + 0.15, 0.55, HEX.yolk, HEX.dark, "icône " + lab);
    txt(s, lab, { x: x + 0.85, y: y + 0.12, w: 1.8, h: 0.6, fontSize: 14, bold: true, color: C.text1, valign: "middle" });
    const left = x < 3;
    s.addShape(pres.shapes.LINE, { x: left ? x + 2.75 : 6.05, y: y + 0.42, w: left ? 3.95 - (x + 2.75) : x - 6.05, h: 0, line: { color: HEX.gray, width: 1.25, dashType: "dash" }, objectName: "lien " + lab });
  }
  s.addNotes("Un boîtier central à base d'ESP32 relie les capteurs, la porte motorisée et l'application mobile.");

  // ===== 8. Fonctionnalités =====
  s = content("La solution");
  s.addText("Les fonctionnalités clés", { placeholder: "title" });
  const feats = [
    [fa.FaSun, "Ouverture à l'aube", "Le capteur de lumière déclenche l'ouverture au lever du jour"],
    [fa.FaMoon, "Fermeture au crépuscule", "Fermeture auto avec délai pour laisser rentrer les retardataires"],
    [fa.FaBell, "Alertes en temps réel", "Notification si la porte bloque, si l'eau manque ou s'il fait trop chaud"],
    [fa.FaThermometerHalf, "Suivi du climat", "Température et humidité relevées toutes les 5 minutes"],
    [fa.FaHandPointer || fa.FaMobileAlt, "Mode manuel", "Forcer l'ouverture ou la fermeture depuis l'application"],
    [fa.FaChartLine, "Historique", "Graphiques des mesures et journal des ouvertures"],
  ];
  for (let i = 0; i < 6; i++) {
    const [ic, t, d] = feats[i];
    const col = i % 3, row = Math.floor(i / 3);
    const x = 0.5 + col * 3.05, y = 1.3 + row * 1.9;
    card(s, x, y, 2.85, 1.7, C.background1, "fonction " + (i + 1), true);
    await iconCircle(s, ic, x + 0.2, y + 0.2, 0.55, HEX.green, HEX.yolk, "icône fonction " + (i + 1));
    txt(s, t, { x: x + 0.9, y: y + 0.22, w: 1.85, h: 0.55, fontSize: 15, bold: true, color: C.text1, valign: "middle" });
    txt(s, d, { x: x + 0.2, y: y + 0.88, w: 2.5, h: 0.75, fontSize: 12, color: C.text2 });
  }
  s.addNotes("Six fonctionnalités principales. L'ouverture et la fermeture automatiques sont le cœur du projet ; le reste apporte surveillance et confort.");

  // ===== Section 3 =====
  section("03", "Architecture technique", "Des capteurs à l'écran du téléphone : comment l'information circule.", "Passons à l'architecture technique.");

  // ===== 10. Architecture =====
  s = content("Architecture technique");
  s.addText("Architecture du système", { placeholder: "title" });
  const chain = [
    [fa.FaThermometerHalf, "Capteurs", "DHT22, LDR, niveau d'eau, fins de course"],
    [fa.FaMicrochip, "ESP32", "Lit les capteurs, pilote le moteur"],
    [fa.FaWifi, "Wi-Fi + MQTT", "Messages légers publiés toutes les 5 min"],
    [fa.FaServer, "Serveur", "Broker MQTT + base de données"],
    [fa.FaMobileAlt, "Application", "Tableau de bord et commandes"],
  ];
  for (let i = 0; i < 5; i++) {
    const [ic, t, d] = chain[i];
    const x = 0.5 + i * 1.86;
    card(s, x, 1.5, 1.5, 2.5, i === 1 ? C.text2 : C.background2, "bloc " + t);
    const dk = i === 1;
    await iconCircle(s, ic, x + 0.4, 1.75, 0.7, dk ? HEX.yolk : HEX.green, dk ? HEX.dark : HEX.yolk, "icône " + t);
    txt(s, t, { x: x + 0.1, y: 2.6, w: 1.3, h: 0.4, fontSize: 15, bold: true, color: dk ? C.background1 : C.text1, align: "center" });
    txt(s, d, { x: x + 0.12, y: 3.0, w: 1.26, h: 0.95, fontSize: 11, color: dk ? C.background2 : C.text2, align: "center" });
    if (i < 4) s.addShape(pres.shapes.LINE, { x: x + 1.55, y: 2.75, w: 0.26, h: 0, line: { color: HEX.yolk, width: 2.5, endArrowType: "triangle" }, objectName: "flèche " + i });
  }
  card(s, 0.5, 4.3, 9.0, 0.6, C.background2, "retour");
  txt(s, [
    { text: "Sens retour : ", options: { bold: true, color: C.accent2 } },
    { text: "une commande envoyée depuis l'application repasse par le serveur et MQTT jusqu'à l'ESP32, qui actionne la porte.", options: { color: C.text1 } },
  ], { x: 0.7, y: 4.3, w: 8.6, h: 0.6, fontSize: 13, valign: "middle" });
  s.addNotes("La chaîne complète : les capteurs remontent à l'ESP32, qui publie en MQTT via Wi-Fi vers un serveur. L'application lit les données et peut renvoyer des commandes dans l'autre sens.");

  // ===== 11. Matériel =====
  s = content("Architecture technique");
  s.addText("Le matériel retenu", { placeholder: "title" });
  const hdr = (t) => ({ text: t, options: { bold: true, color: C.background1, fill: { color: C.text2 } } });
  const rows = [
    [hdr("Composant"), hdr("Rôle"), hdr("Pourquoi ce choix")],
    ["ESP32 DevKit", "Cerveau du système", "Wi-Fi intégré, faible coût, gros écosystème"],
    ["DHT22", "Température & humidité", "Précis (±0,5 °C), simple à câbler"],
    ["Photorésistance (LDR)", "Détection jour / nuit", "Fiable, quelques centimes"],
    ["Moteur CC + driver L298N", "Lever / baisser la porte", "Couple suffisant pour une trappe guillotine"],
    ["2 fins de course", "Position de la porte", "Arrêt net du moteur, détection de blocage"],
    ["Capteur de niveau", "Niveau d'eau", "Alerte avant que l'abreuvoir soit vide"],
    ["Panneau solaire + batterie", "Alimentation autonome", "Aucun câble à tirer jusqu'au poulailler"],
  ];
  s.addTable(rows, {
    x: 0.5, y: 1.3, w: 9.0, colW: [2.6, 2.6, 3.8], fontSize: 12, color: C.text1, fontFace: THEME.bodyFontFace,
    border: { type: "solid", pt: 0.75, color: "D5DDD2" }, fill: { color: C.background1 }, rowH: 0.42, valign: "middle", margin: [0, 0.1, 0, 0.1], objectName: "tableau matériel",
  });
  s.addNotes("Le choix des composants : priorité au coût, à la simplicité et à l'autonomie énergétique.");

  // ===== 12. Porte automatique =====
  s = content("Architecture technique");
  s.addText("Zoom : le cycle de la porte automatique", { placeholder: "title", fontSize: 28 });
  const steps = [
    [fa.FaSun, "1. Détection", "La luminosité passe un seuil (ou l'heure programmée arrive)"],
    [fa.FaClock, "2. Confirmation", "Mesure stable pendant 10 min pour ignorer un nuage ou un phare"],
    [fa.FaCogs, "3. Actionnement", "Le moteur tourne jusqu'au fin de course haut ou bas"],
    [fa.FaCheckCircle, "4. Vérification", "Fin de course atteint en moins de 20 s, sinon alerte"],
    [fa.FaBell, "5. Notification", "L'application reçoit l'état : porte ouverte ou fermée"],
  ];
  for (let i = 0; i < 5; i++) {
    const [ic, t, d] = steps[i];
    const x = 0.5 + i * 1.86;
    await iconCircle(s, ic, x + 0.35, 1.4, 0.85, i === 3 ? HEX.red : HEX.yolk, HEX.dark, "icône " + t);
    if (i < 4) s.addShape(pres.shapes.LINE, { x: x + 1.3, y: 1.82, w: 0.48, h: 0, line: { color: HEX.gray, width: 2, endArrowType: "triangle" }, objectName: "flèche étape " + i });
    txt(s, t, { x, y: 2.45, w: 1.6, h: 0.4, fontSize: 15, bold: true, color: C.text1, align: "center" });
    txt(s, d, { x: x + 0.05, y: 2.9, w: 1.5, h: 1.2, fontSize: 12, color: C.text2, align: "center" });
  }
  card(s, 0.5, 4.25, 9.0, 0.7, C.text2, "sécurité");
  txt(s, [
    { text: "Sécurité : ", options: { bold: true, color: C.accent1 } },
    { text: "si la porte ne se ferme pas, le moteur s'arrête, réessaie une fois, puis envoie une alerte prioritaire.", options: { color: C.background1 } },
  ], { x: 0.75, y: 4.25, w: 8.5, h: 0.7, fontSize: 14, valign: "middle" });
  s.addNotes("La temporisation de 10 minutes évite les fausses détections. Les fins de course et le délai maximal de 20 secondes permettent de détecter un blocage (poule sous la porte, gel...).");

  // ===== 13. Logiciel =====
  s = content("Architecture technique");
  s.addText("La partie logicielle", { placeholder: "title" });
  const soft = [
    [fa.FaMicrochip, "Firmware embarqué", ["C++ (Arduino / PlatformIO)", "Machine à états pour la porte", "Mise en veille profonde entre deux mesures"]],
    [fa.FaDatabase, "Serveur", ["Broker MQTT (Mosquitto)", "Stockage des mesures", "Règles d'alerte"]],
    [fa.FaMobileAlt, "Application", ["Tableau de bord en temps réel", "Boutons ouvrir / fermer", "Graphiques et notifications"]],
  ];
  for (let i = 0; i < 3; i++) {
    const [ic, t, items] = soft[i];
    const x = 0.5 + i * 3.05;
    card(s, x, 1.3, 2.85, 3.6, C.background2, "logiciel " + t);
    await iconCircle(s, ic, x + 0.25, 1.5, 0.7, HEX.green, HEX.yolk, "icône " + t);
    txt(s, t, { x: x + 0.25, y: 2.35, w: 2.4, h: 0.4, fontSize: 17, bold: true, color: C.text1 });
    s.addText(items.map((it, k) => ({ text: it, options: { bullet: true, breakLine: k < items.length - 1 } })), {
      isTextBox: true, x: x + 0.25, y: 2.85, w: 2.45, h: 1.9, fontSize: 14, color: C.text2, paraSpaceAfter: 6, valign: "top", margin: 0,
    });
  }
  s.addNotes("Trois briques logicielles : le firmware sur l'ESP32, le serveur qui reçoit et stocke, et l'application qui affiche et commande.");

  // ===== 14. Application mobile =====
  s = content("Architecture technique");
  s.addText("L'application mobile", { placeholder: "title" });
  // phone mockup
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.9, y: 1.2, w: 2.3, h: 3.85, fill: { color: C.text1 }, line: { type: "none" }, rectRadius: 0.25, objectName: "téléphone", shadow: shadow() });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 1.02, y: 1.35, w: 2.06, h: 3.55, fill: { color: C.background2 }, line: { type: "none" }, rectRadius: 0.15, objectName: "écran" });
  txt(s, "Mon poulailler", { x: 1.15, y: 1.45, w: 1.8, h: 0.3, fontSize: 12, bold: true, color: C.text1 });
  const tiles = [["Porte", "OUVERTE", HEX.sage], ["Temp.", "18,4 °C", HEX.yolk], ["Humidité", "62 %", HEX.sky], ["Eau", "75 %", HEX.sky]];
  tiles.forEach(([l, v, col], k) => {
    const tx = 1.12 + (k % 2) * 0.97, ty = 1.85 + Math.floor(k / 2) * 0.85;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: tx, y: ty, w: 0.89, h: 0.75, fill: { color: C.background1 }, line: { type: "none" }, rectRadius: 0.08, objectName: "tuile " + l });
    txt(s, l, { x: tx + 0.07, y: ty + 0.07, w: 0.78, h: 0.2, fontSize: 8, color: C.accent6 });
    txt(s, v, { x: tx + 0.07, y: ty + 0.32, w: 0.78, h: 0.35, fontSize: 11, bold: true, color: col });
  });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 1.12, y: 3.62, w: 1.86, h: 0.4, fill: { color: C.accent1 }, line: { type: "none" }, rectRadius: 0.08, objectName: "bouton fermer" });
  txt(s, "Fermer la porte", { x: 1.12, y: 3.62, w: 1.86, h: 0.4, fontSize: 11, bold: true, color: C.text1, align: "center", valign: "middle" });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 1.12, y: 4.12, w: 1.86, h: 0.62, fill: { color: C.background1 }, line: { type: "none" }, rectRadius: 0.08, objectName: "notification" });
  txt(s, "Porte ouverte à 7h42", { x: 1.2, y: 4.12, w: 1.7, h: 0.62, fontSize: 9, color: C.text2, valign: "middle" });
  // features right
  const appF = [
    [fa.FaChartLine, "Tableau de bord", "État de la porte et dernières mesures en un coup d'œil"],
    [fa.FaDoorOpen, "Commande à distance", "Ouvrir ou fermer en un clic, de n'importe où"],
    [fa.FaBell, "Notifications push", "Alertes porte bloquée, eau basse, chaleur excessive"],
    [fa.FaCogs, "Réglages", "Seuils de luminosité, horaires, délais de fermeture"],
  ];
  for (let i = 0; i < 4; i++) {
    const [ic, t, d] = appF[i];
    const y = 1.25 + i * 0.95;
    await iconCircle(s, ic, 4.0, y, 0.6, HEX.yolk, HEX.dark, "icône " + t);
    txt(s, t, { x: 4.8, y: y - 0.02, w: 4.7, h: 0.32, fontSize: 16, bold: true, color: C.text1 });
    txt(s, d, { x: 4.8, y: y + 0.32, w: 4.7, h: 0.35, fontSize: 14, color: C.text2 });
  }
  s.addNotes("Maquette de l'écran principal : état de la porte, mesures, bouton de commande et dernière notification. Les valeurs affichées sont des exemples.");

  // ===== Section 4 =====
  section("04", "Réalisation", "Ce que ça coûte, combien de temps ça prend, et comment on a validé.", "Passons à la réalisation concrète.");

  // ===== 16. Données =====
  s = content("Réalisation");
  s.addText("Une semaine de mesures", { placeholder: "title" });
  const days = ["Lun", "Mar", "Mer", "Jeu", "Ven", "Sam", "Dim"];
  s.addChart(pres.charts.LINE, [
    { name: "Température (°C)", labels: days, values: [12.4, 14.1, 15.8, 13.2, 11.6, 16.3, 17.0] },
  ], {
    x: 0.5, y: 1.2, w: 5.9, h: 3.75, chartColors: [HEX.yolk], lineSize: 3, lineDataSymbol: "circle", lineDataSymbolSize: 8,
    showLegend: false, showValue: true, dataLabelPosition: "t", dataLabelColor: HEX.dark, dataLabelFontSize: 11, dataLabelFontFace: "+mn-lt", dataLabelFormatCode: "0.0",
    catAxisLabelColor: HEX.green, valAxisLabelColor: HEX.green, catAxisLabelFontSize: 11, valAxisLabelFontSize: 11,
    catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt",
    valGridLine: { color: "DDE3DA", size: 0.5 }, catGridLine: { style: "none" }, valAxisMinVal: 8, valAxisMaxVal: 20,
    showTitle: true, title: "Température moyenne dans le poulailler (°C)", titleFontSize: 13, titleColor: HEX.dark, titleFontFace: "+mn-lt",
  });
  const kpis = [["17,0 °C", "maximum de la semaine", HEX.yolk], ["14", "ouvertures / fermetures auto", HEX.sage], ["0", "blocage de porte", HEX.red]];
  kpis.forEach(([v, l, col], k) => {
    const y = 1.25 + k * 1.25;
    card(s, 6.7, y, 2.8, 1.1, C.background2, "indicateur " + (k + 1));
    txt(s, v, { x: 6.9, y: y + 0.1, w: 2.4, h: 0.55, fontSize: 28, bold: true, fontFace: THEME.headFontFace, color: col });
    txt(s, l, { x: 6.9, y: y + 0.65, w: 2.4, h: 0.35, fontSize: 12, color: C.text2 });
  });
  txt(s, "Données d'exemple, à remplacer par vos relevés réels", { x: 0.5, y: 5.0, w: 6, h: 0.2, fontSize: 9, italic: true, color: C.accent6 });
  s.addNotes("Exemple de ce que le système enregistre (température moyenne par jour) sur une semaine. ATTENTION : valeurs illustratives, à remplacer par les vraies mesures du prototype.");

  // ===== 17. Budget =====
  s = content("Réalisation");
  s.addText("Budget du prototype", { placeholder: "title" });
  const budget = [["Électronique (ESP32, capteurs)", 28], ["Motorisation (moteur, driver, fins de course)", 32], ["Énergie (panneau, batterie, régulateur)", 45], ["Boîtier, câbles, visserie", 20]];
  s.addChart(pres.charts.DOUGHNUT, [{ name: "Budget", labels: budget.map((b) => b[0]), values: budget.map((b) => b[1]) }], {
    x: 0.4, y: 1.15, w: 4.2, h: 3.9, holeSize: 58, chartColors: [HEX.yolk, HEX.red, HEX.sage, HEX.wood],
    showLegend: false, showValue: false, showPercent: true, dataLabelColor: HEX.white, dataLabelFontSize: 11, dataLabelFontFace: "+mn-lt", dataLabelFontBold: true,
    showTitle: false,
  });
  txt(s, "125 €", { x: 1.6, y: 2.75, w: 1.8, h: 0.5, fontSize: 26, bold: true, fontFace: THEME.headFontFace, color: C.text1, align: "center" });
  txt(s, "au total", { x: 1.6, y: 3.25, w: 1.8, h: 0.3, fontSize: 12, color: C.accent6, align: "center" });
  const bcol = [HEX.yolk, HEX.red, HEX.sage, HEX.wood];
  budget.forEach(([l, v], k) => {
    const y = 1.4 + k * 0.78;
    s.addShape(pres.shapes.OVAL, { x: 5.0, y: y + 0.12, w: 0.25, h: 0.25, fill: { color: bcol[k] }, line: { type: "none" }, objectName: "pastille " + k });
    txt(s, l, { x: 5.45, y, w: 3.2, h: 0.5, fontSize: 14, color: C.text1, valign: "middle" });
    txt(s, v + " €", { x: 8.6, y, w: 0.9, h: 0.5, fontSize: 16, bold: true, color: C.text1, align: "right", valign: "middle" });
  });
  card(s, 5.0, 4.5, 4.5, 0.5, C.background2, "comparaison");
  txt(s, "À comparer : une porte automatique du commerce coûte souvent 100 à 200 €, sans les capteurs.", { x: 5.15, y: 4.5, w: 4.2, h: 0.5, fontSize: 11, color: C.text2, valign: "middle" });
  s.addNotes("Budget estimé du prototype : environ 125 €. Le poste le plus cher est l'autonomie énergétique. Montants indicatifs, à ajuster avec les vraies factures.");

  // ===== 18. Planning =====
  s = content("Réalisation");
  s.addText("Planning du projet", { placeholder: "title" });
  const months = ["Sep", "Oct", "Nov", "Déc", "Jan", "Fév", "Mar", "Avr", "Mai"];
  const gx = 3.0, gw = 6.5, cw = gw / months.length;
  months.forEach((m, k) => txt(s, m, { x: gx + k * cw, y: 1.2, w: cw, h: 0.3, fontSize: 11, bold: true, color: C.text2, align: "center" }));
  const tasks = [
    ["Cahier des charges", 0, 1.5, HEX.gray], ["Choix du matériel", 1, 1.5, HEX.wood], ["Prototype électronique", 2, 2.5, HEX.yolk],
    ["Firmware ESP32", 3, 3, HEX.yolk], ["Serveur & application", 4.5, 2.5, HEX.sky], ["Mécanique de la porte", 4, 2, HEX.red],
    ["Tests sur site", 6.5, 1.5, HEX.sage], ["Soutenance", 8, 1, HEX.green],
  ];
  tasks.forEach(([t, st, du, col], k) => {
    const y = 1.6 + k * 0.42;
    if (k % 2 === 0) s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: y - 0.04, w: 9.0, h: 0.42, fill: { color: C.background2 }, line: { type: "none" }, objectName: "ligne " + k });
    txt(s, t, { x: 0.6, y, w: 2.3, h: 0.34, fontSize: 12, color: C.text1, valign: "middle" });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: gx + st * cw + 0.03, y: y + 0.05, w: du * cw - 0.06, h: 0.24, fill: { color: col }, line: { type: "none" }, rectRadius: 0.12, objectName: "barre " + t });
  });
  s.addNotes("Le projet s'étale de septembre à mai. Planning indicatif, à ajuster à vos dates réelles.");

  // ===== 19. Tests =====
  s = content("Réalisation");
  s.addText("Tests et validation", { placeholder: "title" });
  const ok = { text: "Validé", options: { bold: true, color: C.accent3 } };
  const partial = { text: "Partiel", options: { bold: true, color: C.accent1 } };
  const trows = [
    [hdr("Test"), hdr("Critère de réussite"), hdr("Résultat")],
    ["Ouverture à l'aube", "Porte ouverte < 15 min après le lever du soleil", ok],
    ["Fermeture au crépuscule", "Porte fermée, toutes les poules rentrées", ok],
    ["Détection de blocage", "Alerte reçue en < 30 s", ok],
    ["Mesure de température", "Écart < 1 °C avec un thermomètre de référence", ok],
    ["Autonomie solaire", "7 jours sans soleil", partial],
    ["Portée Wi-Fi", "Connexion stable à 25 m de la box", partial],
  ];
  s.addTable(trows, {
    x: 0.5, y: 1.3, w: 9.0, colW: [2.7, 4.8, 1.5], fontSize: 13, color: C.text1, fontFace: THEME.bodyFontFace,
    border: { type: "solid", pt: 0.75, color: "D5DDD2" }, fill: { color: C.background1 }, rowH: 0.48, valign: "middle", margin: [0, 0.1, 0, 0.1], objectName: "tableau tests",
  });
  s.addNotes("Chaque fonction a un critère mesurable. Deux points restent partiels : l'autonomie par temps couvert et la portée Wi-Fi. Résultats à confirmer avec vos essais.");

  // ===== Section 5 =====
  section("05", "Bilan", "Ce qu'on a appris, et la suite du projet.", "Dernière partie : le bilan.");

  // ===== 21. Difficultés =====
  s = content("Bilan");
  s.addText("Difficultés rencontrées et solutions", { placeholder: "title", fontSize: 28 });
  const pbs = [
    ["La porte se fermait sur un nuage", "Temporisation de 10 min et hystérésis sur le seuil de lumière"],
    ["Batterie vide en 3 jours", "Mise en veille profonde de l'ESP32 entre deux mesures"],
    ["Wi-Fi faible au fond du jardin", "Antenne externe et reconnexion automatique"],
    ["Porte bloquée par le gel", "Délai max. moteur, nouvel essai et alerte"],
  ];
  await iconCircle(s, fa.FaExclamationTriangle, 0.5, 1.2, 0.5, HEX.red, HEX.white, "icône problèmes");
  txt(s, "Problème", { x: 1.1, y: 1.25, w: 3, h: 0.4, fontSize: 17, bold: true, color: C.accent2, valign: "middle" });
  await iconCircle(s, fa.FaTools, 5.15, 1.2, 0.5, HEX.sage, HEX.white, "icône solutions");
  txt(s, "Solution", { x: 5.75, y: 1.25, w: 3, h: 0.4, fontSize: 17, bold: true, color: C.accent3, valign: "middle" });
  pbs.forEach(([p, sol], k) => {
    const y = 1.9 + k * 0.78;
    card(s, 0.5, y, 4.15, 0.65, C.background2, "problème " + (k + 1));
    txt(s, p, { x: 0.7, y, w: 3.8, h: 0.65, fontSize: 14, color: C.text1, valign: "middle" });
    s.addShape(pres.shapes.LINE, { x: 4.72, y: y + 0.32, w: 0.36, h: 0, line: { color: HEX.yolk, width: 2, endArrowType: "triangle" }, objectName: "flèche " + k });
    card(s, 5.15, y, 4.35, 0.65, C.text2, "solution " + (k + 1));
    txt(s, sol, { x: 5.35, y, w: 4.0, h: 0.65, fontSize: 14, color: C.background1, valign: "middle" });
  });
  s.addNotes("Les principaux obstacles et comment nous les avons contournés. À adapter avec les difficultés réellement vécues.");

  // ===== 22. Améliorations =====
  s = content("Bilan");
  s.addText("Et après ? Les pistes d'amélioration", { placeholder: "title", fontSize: 28 });
  const next = [
    [fa.FaCamera, "Caméra", "Voir les poules en direct et compter les entrées le soir"],
    [gi.GiEggClutch, "Compteur d'œufs", "Capteur de poids dans les pondoirs"],
    [fa.FaWeightHanging, "Mangeoire auto", "Rationner la nourriture automatiquement"],
    [fa.FaLeaf, "Mode écologique", "Optimiser encore la consommation pour l'hiver"],
  ];
  for (let i = 0; i < 4; i++) {
    const [ic, t, d] = next[i];
    const x = 0.5 + i * 2.3;
    card(s, x, 1.4, 2.1, 3.0, C.background1, "piste " + (i + 1), true);
    await iconCircle(s, ic, x + 0.6, 1.65, 0.9, HEX.yolk, HEX.dark, "icône " + t);
    txt(s, t, { x: x + 0.15, y: 2.75, w: 1.8, h: 0.4, fontSize: 16, bold: true, color: C.text1, align: "center" });
    txt(s, d, { x: x + 0.2, y: 3.2, w: 1.7, h: 1.0, fontSize: 13, color: C.text2, align: "center" });
  }
  s.addNotes("Le système est modulaire : chaque amélioration s'ajoute comme un nouveau capteur ou un nouvel actionneur sur l'ESP32.");

  // ===== 23. Conclusion =====
  s = pres.addSlide({ masterName: "TITRE", sectionTitle: "Bilan" });
  s.addText("Conclusion", { placeholder: "title" });
  s.addText("Un poulailler autonome, sûr et pilotable de partout", { placeholder: "body" });
  const concl = [[fa.FaCheckCircle, "Objectifs atteints"], [fa.FaEuroSign, "≈ 125 € de budget"], [fa.FaRocket, "Prêt à évoluer"]];
  for (let k = 0; k < 3; k++) {
    const y = 1.3 + k * 1.05;
    await iconCircle(s, concl[k][0], 6.7, y, 0.75, HEX.yolk, HEX.dark, "icône " + concl[k][1]);
    txt(s, concl[k][1], { x: 7.6, y, w: 2.0, h: 0.75, fontSize: 16, bold: true, color: C.background1, valign: "middle" });
  }
  s.addNotes("En résumé : la porte s'ouvre et se ferme seule, les poules sont protégées, on surveille tout à distance, et le système peut encore grandir.");

  // ===== 24. Merci =====
  s = pres.addSlide({ masterName: "TITRE", sectionTitle: "Bilan" });
  s.addText("Merci !", { placeholder: "title" });
  s.addText("Place à vos questions", { placeholder: "body" });
  s.addShape(pres.shapes.OVAL, { x: 6.55, y: 1.05, w: 3.0, h: 3.0, fill: { color: C.text2 }, line: { type: "none" }, objectName: "disque" });
  s.addImage({ data: await icon(gi.GiEggClutch, HEX.yolk), x: 7.1, y: 1.6, w: 1.9, h: 1.9, objectName: "œufs", altText: "Œufs" });
  s.addNotes("Merci de votre attention. Questions ?");

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("written", OUT);
})().catch((e) => { console.error(e); process.exit(1); });
