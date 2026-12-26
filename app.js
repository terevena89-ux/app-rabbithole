// =========================================================
// Rabbit-hole — noter ses sujets de curiosité, puis les trier
//   1. Outils + réglages de l'appareil   2. Données + synchro (Firebase)
//   3. Ajout   4. Écrans (Accueil, À faire, Bibliothèque)
//   5. Fiches, Modifier, Ranger   6. Tri   7. Réglages
//   8. Excel / texte / Anki / Insta   9. Clics et démarrage
// =========================================================
import { initializeApp } from "https://www.gstatic.com/firebasejs/12.4.0/firebase-app.js";
import { getAuth, GoogleAuthProvider, signInWithPopup, signInWithRedirect, onAuthStateChanged, signOut } from "https://www.gstatic.com/firebasejs/12.4.0/firebase-auth.js";
import {
  initializeFirestore, persistentLocalCache, persistentMultipleTabManager,
  doc, collection, onSnapshot, setDoc, deleteDoc, writeBatch
} from "https://www.gstatic.com/firebasejs/12.4.0/firebase-firestore.js";
import { firebaseConfig } from "./firebase-config.js";
import { chargerExcelJS, ajouterFeuille, telechargerClasseur, lireClasseur } from "./excel-style.js";

const VERSION = "0.1.4";
const NOM_APPLI = "app-rabbit-hole";
const MODE_DEMO = new URLSearchParams(location.search).has("demo");
// Lecteur de liens de Quoi faire (Apps Script) : un navigateur ne peut pas lire le titre d'une autre page lui-même.
const LECTEUR_URL = "https://script.google.com/macros/s/AKfycbw7TcvRAan2cbuHaLLqGOlq__GZe64IXZ-XdpRL964U3CkReaUkn-D4fdnrMiwIVoDh/exec";

// ---------- 1. Outils ----------
const $ = id => document.getElementById(id);
const esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
const simple = s => String(s ?? "").normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase();
const nouvelId = () => Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
const ic = (nom, cls = "ic") => `<svg class="${cls}"><use href="#i-${nom}"/></svg>`;
const pad = n => String(n).padStart(2, "0");
const isoDe = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const aujIso = () => isoDe(new Date());
const dateDe = iso => { const [a, m, j] = iso.split("-").map(Number); return new Date(a, m - 1, j); };
const isoOk = v => /^\d{4}-\d{2}-\d{2}$/.test(v || "") ? v : "";
const joursDepuis = iso => iso ? Math.round((dateDe(aujIso()) - dateDe(iso)) / 864e5) : 0;
const MOIS = ["janv.", "févr.", "mars", "avr.", "mai", "juin", "juil.", "août", "sept.", "oct.", "nov.", "déc."];
const dateCourte = iso => { if (!iso) return ""; const d = dateDe(iso); return `${d.getDate()} ${MOIS[d.getMonth()]}${d.getFullYear() !== new Date().getFullYear() ? " " + d.getFullYear() : ""}`; };
const ilYa = iso => { const j = joursDepuis(iso); return j <= 0 ? "aujourd'hui" : j === 1 ? "hier" : `il y a ${j} j`; };
const domaine = u => { try { return new URL(u).hostname.replace(/^(www|m|old|mobile)\./, ""); } catch (e) { return ""; } };
const pluriel = (n, mot, motP) => `${n} ${n > 1 ? (motP || mot + "s") : mot}`;
const liste = v => (Array.isArray(v) ? v : String(v || "").split(/\s*;\s*/)).map(s => String(s).trim()).filter(Boolean);
const APPAREIL = matchMedia("(pointer: coarse)").matches ? "Téléphone" : "PC";
const cmpVersion = (a, b) => { const x = String(a).split(".").map(Number), y = String(b).split(".").map(Number); for (let i = 0; i < 3; i++) { const d = (x[i] || 0) - (y[i] || 0); if (d) return d; } return 0; };
const racine = t => t.split("/")[0];
const tagCourt = t => t.split("/")[1] || t;

// Réglages de l'appareil (pas synchronisés)
const BLOCS = { piles: "Piles et sujets", vider: "À vider", derniers: "Derniers ajouts", hasard: "Au hasard" };
const COLONNES = {
  titre: "Titre", quoi: "C'est quoi", retenu: "Retenu", note: "Note", tags: "Tags", pile: "Pile", sujets: "Sujets",
  etoiles: "Intérêt", favori: "Favori", avec: "Avec qui", duree: "Durée", source: "Source", type: "Type", site: "Site",
  ajout: "Ajout", version: "Version", trie: "Trié", fait: "Fait", appareil: "Appareil", via: "Ajouté par", modifie: "Modifié"
};
let R = {
  theme: "auto", animations: "completes", son: true, vibration: true, modeTri: "cartes", onglet: "accueil",
  confirmerJeter: false, dateCarte: "relatif", toucher: "fiche",
  bibVue: "tableau", colonnes: ["titre", "tags", "pile", "ajout"],
  blocs: Object.keys(BLOCS).map(id => ({ id, on: true }))
};
try { R = { ...R, ...(JSON.parse(localStorage.getItem("rabbit-hole-reglages")) || {}) }; } catch (e) {}
R.blocs = [...R.blocs.filter(b => BLOCS[b.id]), ...Object.keys(BLOCS).filter(id => !R.blocs.some(b => b.id === id)).map(id => ({ id, on: true }))];
R.colonnes = ["titre", ...R.colonnes.filter(c => COLONNES[c] && c !== "titre")];
function changerReglage(cle, val) {
  R[cle] = val;
  try { localStorage.setItem("rabbit-hole-reglages", JSON.stringify(R)); } catch (e) {}
}

// ---------- 2. Données et synchro ----------
// users/{uid}/app-rabbit-hole/donnees : réglages partagés (tags, piles, sources, sujets…)
// users/{uid}/app-rabbit-hole/donnees/elements/{id} : un document par élément.
const ICONES_PILE = ["fiches", "carnet", "cartes", "case", "abc", "livres", "etoile", "coeur", "cloche", "tag", "route", "musique", "personne", "horloge"];
const ICONES_SOURCE = ["web", "reddit", "insta", "youtube", "crayon", "micro", "lien", "musique", "livres", "personne"];
const TAGS_DEF = [
  ["Culture", "Histoire", "Militaire", "Géographie", "Art", "Langues", "Mythologie"],
  ["Sciences", "Nature", "Animaux", "Plantes", "Espace", "Corps humain", "Psycho"],
  ["Musique", "Artiste", "Album", "Genre"],
  ["Écrans", "Film", "Série", "Jeu vidéo", "Vidéo"],
  ["Lecture", "Article", "Livre", "BD"],
  ["Internet", "Drama", "Relatable", "Débat", "Humour"],
  ["Idées", "Philo", "Politique", "Société"],
  ["Pratique", "Droit", "Argent", "Santé", "Maison", "Démarches", "Informatique"],
  ["Envies", "Achat", "Cadeau"],
  ["Discussion", "Famille", "Amis"],
  ["Inspiration", "Beau site", "Design", "Citation"],
  ["Cuisine", "Recette", "Technique"],
  ["Sorties", "Lieu", "Voyage", "Rando"],
  ["Nostalgie"], ["Trivia"]
].map(([nom, ...sous]) => ({ nom, sous }));
const PILES_DEF = [
  { id: "carnet", nom: "Carnet papier", icone: "carnet", limite: 20, ligne: false, fait: true },
  { id: "anki", nom: "Anki", icone: "cartes", limite: 30, ligne: false, fait: true },
  { id: "afaire", nom: "À faire", icone: "case", limite: 15, ligne: false, fait: true },
  { id: "mots", nom: "Mots & concepts", icone: "abc", limite: 0, ligne: false, fait: false },
  { id: "biblio", nom: "Bibliothèque", icone: "livres", limite: 0, ligne: true, fait: false }
];
const SOURCES_DEF = [
  { id: "nav", nom: "Navigateur", icone: "web", domaines: "", rythme: 7 },
  { id: "reddit", nom: "Reddit", icone: "reddit", domaines: "reddit.com redd.it", rythme: 14 },
  { id: "insta", nom: "Instagram", icone: "insta", domaines: "instagram.com", rythme: 14 },
  { id: "yt", nom: "YouTube", icone: "youtube", domaines: "youtube.com youtu.be", rythme: 30 }
];

function normConfig(d = {}) {
  const aj = aujIso();
  return {
    tags: (Array.isArray(d.tags) ? d.tags : structuredClone(TAGS_DEF))
      .map(t => ({ nom: String(t.nom || "").replace(/\//g, "-").trim(), sous: liste(t.sous).map(s => s.replace(/\//g, "-")) })).filter(t => t.nom),
    piles: (Array.isArray(d.piles) && d.piles.length ? d.piles : structuredClone(PILES_DEF)).map(p => ({
      id: String(p.id || nouvelId()), nom: String(p.nom || "Pile"), icone: ICONES_PILE.includes(p.icone) ? p.icone : "fiches",
      limite: Math.max(0, Math.round(Number(p.limite) || 0)), ligne: !!p.ligne, fait: !!p.fait })),
    sources: (Array.isArray(d.sources) ? d.sources : structuredClone(SOURCES_DEF)).map(s => ({
      id: String(s.id || nouvelId()), nom: String(s.nom || "Source"), icone: ICONES_SOURCE.includes(s.icone) ? s.icone : "lien",
      domaines: String(s.domaines || ""), rythme: Math.max(0, Math.round(Number(s.rythme) || 0)), vide: isoOk(s.vide) || aj })),
    sujets: (Array.isArray(d.sujets) ? d.sujets : []).map(s => ({
      id: String(s.id || nouvelId()), nom: String(s.nom || ""), fiche: String(s.fiche || ""), cree: isoOk(s.cree) || aj })).filter(s => s.nom),
    limite: Number(d.limite) > 0 ? Math.round(Number(d.limite)) : 50,
    triForce: d.triForce !== false, demanderQuoi: d.demanderQuoi !== false, titreAuto: d.titreAuto !== false,
    excelPar: d.excelPar === "tag" ? "tag" : "pile",
    record: Number(d.record) || 0, dernierTri: isoOk(d.dernierTri), idees: String(d.idees || "")
  };
}

function N(o) {
  const t = Date.now();
  return {
    id: String(o.id || nouvelId()),
    titre: String(o.titre ?? "").trim(), lien: String(o.lien ?? "").trim(),
    quoi: String(o.quoi ?? ""), retenu: String(o.retenu ?? ""), note: String(o.note ?? ""),
    tags: liste(o.tags), sujets: liste(o.sujets),
    etat: String(o.etat || "boite"), fait: isoOk(o.fait),
    etoiles: Math.min(3, Math.max(0, Math.round(Number(o.etoiles) || 0))), favori: !!o.favori,
    avec: String(o.avec ?? ""), duree: ["rapide", "long"].includes(o.duree) ? o.duree : "",
    source: String(o.source ?? ""), type: String(o.type ?? ""), site: String(o.site ?? ""),
    ajout: isoOk(o.ajout) || aujIso(), version: String(o.version ?? ""), versionModif: String(o.versionModif ?? ""),
    appareil: String(o.appareil ?? ""), via: String(o.via ?? ""), trie: isoOk(o.trie),
    historique: (Array.isArray(o.historique) ? o.historique : []).slice(-50).map(h => ({ d: String(h.d || ""), de: String(h.de || ""), vers: String(h.vers || "") })),
    cree: Number(o.cree) || t, modifie: Number(o.modifie) || t
  };
}

const E = new Map();
let C = normConfig();
let db = null, auth = null, refDonnees = null, refElements = null, metaSynchro = null;
let pret = false;
const apresChargement = [];

const PILE = id => C.piles.find(p => p.id === id);
const SOURCE = id => C.sources.find(s => s.id === id);
const SUJET = id => C.sujets.find(s => s.id === id);
const tous = () => [...E.values()];
const parAjout = (a, b) => a.ajout.localeCompare(b.ajout) || a.cree - b.cree;
const boite = () => tous().filter(x => x.etat === "boite").sort(parAjout);
const dansPile = id => tous().filter(x => x.etat === id && !x.fait).sort(parAjout);
const pleine = p => p.limite > 0 && dansPile(p.id).length >= p.limite;
const nomEtat = e => e === "boite" ? "Boîte" : e === "jete" ? "Jeté" : e === "fait" ? "Fait" : PILE(e)?.nom || "Pile supprimée";
const etiquette = x => nomEtat(x.etat) + (x.fait ? " · fait" : "");
const nomSource = x => SOURCE(x.source)?.nom || (x.lien ? "Lien" : "À la main");
const icSource = x => SOURCE(x.source)?.icone || (x.lien ? "lien" : "crayon");

function sauverDemo() {
  try { localStorage.setItem("rabbit-hole-demo", JSON.stringify({ config: C, elements: tous() })); } catch (e) {}
}
function erreurEcriture(err) { console.error(err); toast("Échec de l'enregistrement"); }

function enregistrer(x, redessiner = true) {
  x = N({ ...x, modifie: Date.now(), versionModif: VERSION });
  E.set(x.id, x);
  if (MODE_DEMO) sauverDemo();
  else setDoc(doc(refElements, x.id), x).catch(erreurEcriture);
  if (redessiner) dessiner();
  return x;
}
async function enregistrerPlusieurs(liste) {
  const prets = liste.map(x => N({ ...x, modifie: Date.now(), versionModif: VERSION }));
  prets.forEach(x => E.set(x.id, x));
  dessiner();
  if (MODE_DEMO) return sauverDemo();
  for (let i = 0; i < prets.length; i += 400) {
    const lot = writeBatch(db);
    prets.slice(i, i + 400).forEach(x => lot.set(doc(refElements, x.id), x));
    await lot.commit().catch(erreurEcriture);
  }
}
function supprimerEl(id) {
  E.delete(id);
  if (MODE_DEMO) sauverDemo();
  else deleteDoc(doc(refElements, id)).catch(erreurEcriture);
  dessiner();
}
// Réglages reçus ? Avant, C = valeurs par défaut : enregistrer une liste (tags, piles, sujets…) remplacerait la vraie
let configRecue = false;
function peutEcrire() {
  if (MODE_DEMO || configRecue) return true;
  toast(navigator.onLine ? "Chargement : réessaie dans un instant" : "Hors ligne : attends le réseau pour modifier");
  return false;
}
function sauverConfig(champs) {
  if (!peutEcrire()) return;
  Object.assign(C, champs);
  if (MODE_DEMO) sauverDemo();
  else setDoc(refDonnees, champs, { merge: true }).catch(erreurEcriture);
}

// Un changement d'état garde une trace (historique) : on saura plus tard d'où vient chaque élément.
function changerEtat(x, vers) {
  const maintenant = new Date();
  x.historique = [...x.historique, { d: `${isoDe(maintenant)} ${pad(maintenant.getHours())}:${pad(maintenant.getMinutes())}`, de: x.fait ? "fait" : x.etat, vers }].slice(-50);
  if (vers === "fait") { x.fait = aujIso(); return x; }
  x.etat = vers; x.fait = "";
  if (vers !== "boite") x.trie = aujIso();
  return x;
}

function demarrerFirebase() {
  const app = initializeApp(firebaseConfig);
  auth = getAuth(app);
  db = initializeFirestore(app, {
    ignoreUndefinedProperties: true,
    localCache: persistentLocalCache({ tabManager: persistentMultipleTabManager() })
  });
  onAuthStateChanged(auth, user => {
    if (!user) { $("ecran-connexion").hidden = false; $("appli").hidden = true; return; }
    $("ecran-connexion").hidden = true; $("appli").hidden = false;
    compteInfo = `Connecté : ${user.displayName || user.email}`;
    refDonnees = doc(db, "users", user.uid, NOM_APPLI, "donnees");
    refElements = collection(refDonnees, "elements");
    let elementsLus = false, configLue = false;
    const peutEtrePret = () => { if (elementsLus && configLue && !pret) { pret = true; apresChargement.splice(0).forEach(f => f()); } };
    onSnapshot(refElements, { includeMetadataChanges: true }, snap => {
      majSynchro(snap.metadata);
      if (snap.metadata.hasPendingWrites && !snap.docChanges().length) return;
      E.clear();
      snap.docs.forEach(d => { const x = N(d.data()); E.set(x.id, x); });
      elementsLus = true; peutEtrePret();
      dessiner();
      if (couche?.type === "fiche") rafraichirFiche();
    });
    // metadata : sans elle, « absent du cache » puis « absent du serveur » ne donne qu'un appel (configRecue resterait faux)
    let configTexte = null;
    onSnapshot(refDonnees, { includeMetadataChanges: true }, snap => {
      if (snap.exists() || !snap.metadata.fromCache) configRecue = true;
      // 1re ouverture : on enregistre les réglages par défaut (sinon les dates « vidé le » bougeraient chaque jour)
      if (!snap.exists() && !snap.metadata.fromCache) setDoc(refDonnees, normConfig()).catch(erreurEcriture);
      // simple accusé de réception : ne pas redessiner (un champ en cours de saisie perdrait le clavier)
      const texte = JSON.stringify(snap.data() || null);
      if (configLue && texte === configTexte) return;
      configTexte = texte;
      C = normConfig(snap.exists() ? snap.data() : {});
      NotesIdees.maj(C.idees);
      configLue = true; peutEtrePret();
      dessiner(); majPages();
    });
  });
}

async function demarrerDemo() {
  let d = null;
  try { d = JSON.parse(localStorage.getItem("rabbit-hole-demo")); } catch (e) {}
  if (!d) d = await donneesDemo();
  C = normConfig(d.config);
  d.elements.forEach(o => { const x = N(o); E.set(x.id, x); });
  compteInfo = "Mode démo : données gardées sur cet appareil.";
  $("ecran-connexion").hidden = true; $("appli").hidden = false;
  majSynchro(null);
  pret = true; apresChargement.splice(0).forEach(f => f());
  dessiner();
}
// Démo : les 250 éléments de demo/donnees-demo.js (fichier gardé pour tester en conditions réelles).
function donneesDemo() {
  return new Promise(ok => {
    const s = document.createElement("script");
    s.src = "demo/donnees-demo.js";
    s.onload = () => {
      const propre = t => t.replace(/^[^\p{L}]+/u, "").trim();
      const config = normConfig({
        sujets: DEMO_SUJETS.map(s => ({ ...s })),
        tags: Object.entries(DEMO_TAGS).map(([nom, sous]) => ({ nom: propre(nom), sous })),
        sources: SOURCES_DEF.map((s, i) => ({ ...s, vide: isoDe(new Date(Date.now() - [3, 19, 41, 9][i] * 864e5)) })),
        record: 87, limite: 300
      });
      const elements = DEMO_ELEMENTS.map((o, i) => {
        const fait = o.etat.startsWith("fait-");
        return N({
          ...o, id: "demo" + i, quoi: o.note, note: "", etat: o.etat === "b" ? "boite" : fait ? o.etat.slice(5) : o.etat,
          fait: fait ? o.ajout : "", tags: o.tags.map(t => t.split("/").map(propre).join("/")),
          sujets: o.sujet ? [o.sujet] : [], source: ["main", "podcast"].includes(o.source) ? "" : o.source,
          type: devinerType(o.lien), site: domaine(o.lien), version: VERSION, appareil: "Téléphone", via: "Démo"
        });
      });
      ok({ config, elements });
    };
    s.onerror = () => ok({ config: {}, elements: [] });
    document.head.appendChild(s);
  });
}

async function seConnecter() {
  const fournisseur = new GoogleAuthProvider();
  $("connexion-erreur").hidden = true;
  try { await signInWithPopup(auth, fournisseur); }
  catch (err) {
    if (err.code === "auth/popup-blocked" || err.code === "auth/operation-not-supported-in-this-environment") signInWithRedirect(auth, fournisseur);
    else if (err.code !== "auth/popup-closed-by-user" && err.code !== "auth/cancelled-popup-request") {
      $("connexion-erreur").textContent = "Connexion impossible : " + err.message;
      $("connexion-erreur").hidden = false;
    }
  }
}

let compteInfo = "";
function etatSynchro() {
  if (MODE_DEMO) return ["off", "Aucune (démo)"];
  if (!navigator.onLine) return ["off", "Hors ligne"];
  if (metaSynchro?.hasPendingWrites) return ["attente", "En attente"];
  return ["", "Synchronisé"];
}
function majSynchro(meta) {
  if (meta !== undefined) metaSynchro = meta;
  const el = document.querySelector("[data-synchro]");
  if (el) { const [cls, t] = etatSynchro(); el.className = "synchro " + cls; el.lastElementChild.textContent = t; }
}
addEventListener("online", () => majSynchro());
addEventListener("offline", () => majSynchro());

// ---------- 3. Ajout ----------
function devinerType(lien) {
  if (!lien) return "Note";
  const d = domaine(lien);
  if (d.includes("instagram.com")) return /\/reels?\//.test(lien) ? "Reel" : "Post Insta";
  if (/youtube\.com|youtu\.be/.test(d)) return /\/shorts\//.test(lien) ? "Short" : "Vidéo";
  if (d.includes("tiktok.com")) return "Vidéo";
  if (d.includes("reddit.com") || d === "redd.it") return "Fil Reddit";
  if (d.includes("wikipedia.org")) return "Wikipédia";
  if (/\.pdf($|[?#])/i.test(lien)) return "PDF";
  return "Page web";
}
function devinerSource(lien) {
  if (!lien) return "";
  const d = domaine(lien);
  const s = C.sources.find(s => s.domaines.split(/[\s,;]+/).filter(Boolean).some(x => d === x || d.endsWith("." + x)));
  return s ? s.id : (C.sources.find(s => !s.domaines.trim())?.id || "");
}
// Lien « nettoyé » pour repérer les doublons (sans www, sans traceurs, sans / final)
function cleLien(u) {
  try {
    const url = new URL(u);
    [...url.searchParams.keys()].forEach(k => { if (/^(utm_|igsh|igshid|si$|fbclid|ref|share_id|context|feature)/.test(k)) url.searchParams.delete(k); });
    return (domaine(u) + url.pathname.replace(/\/+$/, "") + (url.searchParams.toString() ? "?" + url.searchParams : "")).toLowerCase();
  } catch (e) { return u.toLowerCase(); }
}
const trouverDoublon = lien => { const k = cleLien(lien); return tous().find(x => x.lien && cleLien(x.lien) === k); };

function decouper(texte) {
  const m = texte.match(/https?:\/\/[^\s<>"]+/);
  if (!m) return { titre: texte.trim(), lien: "" };
  const lien = m[0].replace(/[).,;!?»]+$/, "");
  const titre = texte.replace(m[0], " ").replace(/\s+/g, " ").replace(/^[\s\-–—|:«"]+|[\s\-–—|:»"]+$/g, "").trim();
  return { titre, lien };
}
function titreProvisoire(lien) {
  const d = domaine(lien), type = devinerType(lien);
  if (type === "Reel") return "Reel Instagram";
  if (type === "Post Insta") return "Post Instagram";
  try {
    const bouts = new URL(lien).pathname.split("/").filter(Boolean);
    let b = decodeURIComponent(bouts[bouts.length - 1] || "");
    if (d.includes("reddit.com")) { const i = bouts.indexOf("comments"); b = i >= 0 ? (bouts[i + 2] || bouts[i - 1] || "") : bouts.join(" "); }
    b = b.replace(/\.[a-z0-9]{2,4}$/i, "").replace(/[-_+]+/g, " ").trim();
    if (b && !/^\d+$/.test(b) && b.length > 2) return b.charAt(0).toUpperCase() + b.slice(1);
  } catch (e) {}
  return d || lien;
}
async function chercherTitre(id, provisoire) {
  const x = E.get(id);
  if (!x || !x.lien || !C.titreAuto || !navigator.onLine) return;
  try {
    const rep = await fetch(LECTEUR_URL, { method: "POST", body: JSON.stringify({ action: "event", url: x.lien }), signal: AbortSignal.timeout(20000) });
    const r = rep.ok ? await rep.json() : null;
    let t = r?.ok && r.data?.titre ? String(r.data.titre).trim() : "";
    t = t.replace(/\s*[|–-]\s*(Wikipédia|Wikipedia|YouTube|Reddit)\s*$/i, "").trim();
    // Titres inutiles (page de connexion, nom du site seul) : on garde le titre provisoire
    if (!t || /^(instagram|reddit|youtube|tiktok|log ?in|connexion)/i.test(t) || t.length < 3) return;
    const y = E.get(id);
    if (y && y.titre === provisoire) { y.titre = t.slice(0, 200); enregistrer(y); if (couche?.id === id) rafraichirFiche(); }
  } catch (e) {}
}

function creer(titre, lien, via, extra = {}) {
  const provisoire = titre ? "" : (lien ? titreProvisoire(lien) : "");
  const x = enregistrer(N({
    titre: titre || provisoire, lien, via, etat: "boite", ajout: aujIso(), version: VERSION, appareil: APPAREIL,
    source: devinerSource(lien), type: devinerType(lien), site: domaine(lien), ...extra
  }), false);
  if (provisoire && lien) chercherTitre(x.id, provisoire);
  return x;
}

function ajouterTexte(texte, via) {
  const lignes = texte.split(/\r?\n/).map(s => s.trim()).filter(Boolean);
  if (!lignes.length) return;
  if (lignes.length === 1) {
    const { titre, lien } = decouper(lignes[0]);
    const deja = lien && trouverDoublon(lien);
    if (deja) return proposerDoublon(deja, () => apresAjout(creer(titre, lien, via)));
    return apresAjout(creer(titre, lien, via || (lien ? "Collé" : "Tapé")));
  }
  let n = 0, doublons = 0;
  lignes.forEach(l => {
    const { titre, lien } = decouper(l);
    if (lien && trouverDoublon(lien)) { doublons++; return; }
    creer(titre, lien, via || "Collé en masse"); n++;
  });
  dessiner();
  toast(`${pluriel(n, "ajouté")}${doublons ? ` · ${doublons} déjà là` : ""}`);
  verifierPlein();
}

function proposerDoublon(x, ajouterQuandMeme) {
  ouvrirPop(`<div class="pop-tete"><h2>Déjà là</h2>${btnFermer()}</div>
    <div class="pop-c"><button class="li" data-a="fiche" data-id="${x.id}">${ligneTexte(x)}</button>
    <p class="aide">${esc(etiquette(x))}, ajouté le ${dateCourte(x.ajout)}.</p></div>
    <div class="bas"><button class="btn" data-a="fiche" data-id="${x.id}">Ouvrir</button><button class="btn plein" data-a="ajouter-quand-meme">Ajouter quand même</button></div>`, { type: "doublon" });
  actionDoublon = ajouterQuandMeme;
}
let actionDoublon = null;

function verifierPlein() {
  if (C.triForce && C.limite && boite().length >= C.limite && !tri) { toast("Boîte pleine : on trie"); ouvrirTri(); return true; }
  return false;
}
function apresAjout(x) {
  dessiner();
  if (verifierPlein()) return;
  if (C.demanderQuoi) popQuoi(x); else toast("Ajouté", "Annuler", () => supprimerEl(x.id));
}
function popQuoi(x) {
  couche = { type: "quoi", id: x.id };
  ouvrirPop(`<div class="pop-tete"><h2>Ajouté</h2>${btnFermer()}</div>
    <div class="pop-c">
      <div class="chp"><label for="q-titre">Titre</label><input id="q-titre" value="${esc(x.titre)}"></div>
      <div class="chp"><label for="q-quoi">C'est quoi ?</label><input id="q-quoi" placeholder="En quelques mots (facultatif)" value="${esc(x.quoi)}"></div>
    </div>
    <div class="bas"><button class="btn" data-a="quoi-plus">Plus de détails</button><button class="btn plein" data-a="quoi-ok">OK</button></div>`, { type: "quoi", id: x.id });
  setTimeout(() => $("q-quoi")?.focus(), 60);
}
function validerQuoi() {
  const x = E.get(couche.id);
  if (x) { x.titre = $("q-titre").value.trim() || x.titre; x.quoi = $("q-quoi").value.trim(); enregistrer(x); }
  return x;
}

// Partage Android (manifest « share_target ») : l'appli s'ouvre avec ?titre=…&texte=…&lien=…
// En GET, le navigateur REMPLACE la partie « ?… » de l'adresse d'action par ces champs :
// un marqueur comme « ?partage » dans l'action disparaît, donc on repère les champs eux-mêmes.
function lirePartage() {
  const p = new URLSearchParams(location.search);
  if (!["partage", "titre", "texte", "lien"].some(k => p.has(k))) return;
  const texte = [p.get("titre"), p.get("texte"), p.get("lien")].filter(Boolean).join(" ");
  history.replaceState(null, "", location.pathname + (MODE_DEMO ? "?demo" : ""));
  const go = () => {
    const { titre, lien } = decouper(texte);
    // Le texte partagé contient souvent le lien une 2e fois : decouper() n'en garde qu'un
    const t = titre.replace(lien, "").trim();
    const deja = lien && trouverDoublon(lien);
    if (deja) proposerDoublon(deja, () => apresAjout(creer(t, lien, "Partage")));
    else apresAjout(creer(t, lien, "Partage"));
  };
  pret ? go() : apresChargement.push(go);
}

// ---------- 4. Écrans ----------
let onglet = ["accueil", "afaire", "biblio"].includes(R.onglet) ? R.onglet : "accueil";
const TITRES = { accueil: "Rabbit-hole", afaire: "À faire", biblio: "Bibliothèque" };

function dessiner() {
  if ($("appli").hidden) return;
  $("titre").textContent = TITRES[onglet];
  document.querySelectorAll("[data-onglet]").forEach(b => b.setAttribute("aria-pressed", b.dataset.onglet === onglet));
  // Le champ d'ajout survit au redessin (synchro pendant qu'on tape)
  const champ = $("champ-ajout"), garde = champ && { v: champ.value, f: document.activeElement === champ, s: champ.selectionStart };
  const rech = $("rech"), gardeR = rech && document.activeElement === rech ? rech.selectionStart : null;
  $("contenu").innerHTML = ({ accueil: vAccueil, afaire: vAfaire, biblio: vBiblio })[onglet]();
  const c2 = $("champ-ajout");
  if (c2 && garde) { c2.value = garde.v; ajusterChamp(c2); if (garde.f) { c2.focus(); c2.setSelectionRange(garde.s, garde.s); } }
  if (gardeR !== null && $("rech")) { $("rech").focus(); $("rech").setSelectionRange(gardeR, gardeR); }
}
function ajusterChamp(t) { t.style.height = "auto"; t.style.height = Math.min(t.scrollHeight, 140) + "px"; }

const ligneTexte = (x, sous) => `<span class="ico-s">${ic(icSource(x))}</span><span class="t"><b>${esc(x.titre || "(sans titre)")}</b><span class="sub">${sous ?? esc(x.quoi || x.retenu || x.site || x.tags.map(tagCourt).join(", ") || nomSource(x))}${x.fait ? ` · ${ic("coche", "ic mini-ic")} fait` : ""}</span></span>`;
const ligne = (x, droite = "") => `<div class="li${x.etat === "jete" ? " jete" : ""}"><button class="li-b" data-a="fiche" data-id="${x.id}">${ligneTexte(x)}</button>${droite}</div>`;

// --- Accueil ---
let hasardId = null;
function vAccueil() {
  const n = boite().length, lim = C.limite, plein = lim && n >= lim;
  const cartes = n ? Math.max(1, Math.min(7, Math.ceil(n / Math.max(1, lim) * 7))) : 0;
  let h = `<form class="ajout" id="form-ajout"><textarea id="champ-ajout" rows="1" placeholder="Lien ou idée (une ligne = un ajout)" aria-label="Ajouter"></textarea><button class="btn-ajout" type="submit" aria-label="Ajouter">${ic("plus")}</button></form>
    <div class="boite${plein ? " pleine" : ""}">
      <div class="tas">${n ? Array.from({ length: cartes }, (_, i) => `<i style="bottom:${i * 4}px;transform:rotate(${(i % 2 ? 1 : -1) * (i * 1.3)}deg)"></i>`).join("") : ic("etincelle", "ic vide-ic")}</div>
      <div class="boite-t"><div><b>${n}</b> <span>/ ${lim} dans la boîte</span></div>
        <div class="jauge"><i style="width:${Math.min(100, n / Math.max(1, lim) * 100)}%"></i></div>
        <small>${C.dernierTri ? `Dernier tri ${ilYa(C.dernierTri)}` : "Pas encore trié"} · record ${C.record}</small></div>
      <button class="btn plein trier" data-a="trier"${n ? "" : " disabled"}>Trier</button>
    </div>`;
  R.blocs.filter(b => b.on).forEach(b => { h += BLOC[b.id](); });
  return h;
}
const BLOC = {
  piles: () => `<div class="sec"><span>Piles</span></div><div class="grille">${C.piles.map(p => {
    const c = dansPile(p.id).length;
    return `<button class="tuile${pleine(p) ? " pleine" : ""}" data-a="pile" data-id="${p.id}"><span class="h">${ic(p.icone)}<b>${c}${p.limite ? `<small>/${p.limite}</small>` : ""}</b></span><span class="n">${esc(p.nom)}</span></button>`;
  }).join("")}<button class="tuile" data-a="pile" data-id="sujets"><span class="h">${ic("route")}<b>${C.sujets.length}</b></span><span class="n">Sujets</span></button></div>`,
  vider: () => {
    const s = C.sources.map((s, i) => ({ s, i, j: joursDepuis(s.vide) })).filter(o => o.s.rythme && o.j >= .75 * o.s.rythme);
    if (!s.length) return "";
    return `<div class="sec"><span>À vider</span></div><div class="sources">${s.map(({ s, i, j }) => {
      const r = Math.min(1, j / s.rythme);
      return `<button class="src" data-a="source" data-i="${i}"><span class="anneau${r >= 1 ? " retard" : ""}" style="--r:${r * 360}deg"><span>${ic(s.icone)}</span></span><span class="n">${esc(s.nom)}</span><small>${j} j</small></button>`;
    }).join("")}</div>`;
  },
  derniers: () => {
    const l = tous().filter(x => x.etat !== "jete").sort((a, b) => b.cree - a.cree).slice(0, 5);
    return l.length ? `<div class="sec"><span>Derniers ajouts</span></div>${l.map(x => ligne(x)).join("")}` : "";
  },
  hasard: () => {
    const l = tous().filter(x => x.fait || (PILE(x.etat) && !PILE(x.etat).fait));
    if (!l.length) return "";
    let x = E.get(hasardId);
    if (!x || !l.includes(x)) { x = l[Math.floor(Math.random() * l.length)]; hasardId = x.id; }
    return `<div class="sec"><span>Au hasard</span><button class="sec-b" data-a="hasard">${ic("hasard")} Autre</button></div>${ligne(x)}`;
  }
};

// --- À faire (piles avec bouton « Fait ») ---
let segAF = "";
function vAfaire() {
  const piles = C.piles.filter(p => p.fait);
  if (!piles.length) return `<div class="vide">Aucune pile d'action.<br><small>Réglages › Piles › « Bouton Fait »</small></div>`;
  if (!piles.some(p => p.id === segAF)) segAF = piles[0].id;
  const p = PILE(segAF), l = dansPile(p.id);
  return `<div class="segs">${piles.map(q => `<button aria-pressed="${q.id === segAF}" data-a="segAF" data-id="${q.id}">${ic(q.icone)}${esc(q.nom)} <em>${dansPile(q.id).length}${q.limite ? "/" + q.limite : ""}</em></button>`).join("")}</div>
    ${l.length ? `<div class="outils"><button class="btn" data-a="copier-pile">${ic("copier")} Copier la liste</button>${/anki/i.test(p.nom) ? `<button class="btn" data-a="anki">${ic("telecharger")} Fichier Anki</button>` : ""}</div>` : ""}
    ${l.length ? l.map(x => ligne(x, `<button class="coche-b" data-a="fait" data-id="${x.id}" aria-label="Fait">${ic("coche")}</button>`)).join("") : `<div class="vide">Rien dans « ${esc(p.nom)} ».</div>`}`;
}

// --- Bibliothèque ---
const B = { seg: "tout", rech: "", cat: "", ouverts: new Set(), col: "ajout", sens: -1, filtres: {}, voirFiltres: false, choix: null, voirJetes: false };
const FILTRES = { etat: "Pile", tag: "Tag", source: "Source", type: "Type", version: "Version", depuis: "Ajouté depuis", avant: "Ajouté avant" };

function baseBiblio() {
  let l = tous();
  if (B.seg === "tout") l = l.filter(x => B.voirJetes || x.etat !== "jete");
  else if (B.seg === "faits") l = l.filter(x => x.fait);
  else if (B.seg === "jetes") l = l.filter(x => x.etat === "jete");
  else l = l.filter(x => x.etat === B.seg && !x.fait);
  const f = B.filtres;
  if (f.etat) l = l.filter(x => f.etat === "fait" ? !!x.fait : x.etat === f.etat && !x.fait);
  if (f.tag) l = l.filter(x => x.tags.some(t => t === f.tag || racine(t) === f.tag));
  if (f.source) l = l.filter(x => (x.source || "-") === f.source);
  if (f.type) l = l.filter(x => x.type === f.type);
  if (f.version) { const [op, v] = [f.version[0], f.version.slice(1)]; l = l.filter(x => op === "<" ? x.version && cmpVersion(x.version, v) < 0 : x.version === v); }
  if (f.depuis) l = l.filter(x => x.ajout >= f.depuis);
  if (f.avant) l = l.filter(x => x.ajout < f.avant);
  const q = simple(B.rech.trim());
  if (q) l = l.filter(x => simple([x.titre, x.quoi, x.retenu, x.note, x.lien, x.avec, x.tags.join(" "), x.sujets.map(s => SUJET(s)?.nom).join(" ")].join(" ")).includes(q));
  return l;
}

function vBiblio() {
  const segs = [["tout", "Tout"], ...C.piles.filter(p => !p.fait).map(p => [p.id, p.nom]), ["faits", "Faits"], ["sujets", "Sujets"]];
  if (B.voirJetes) segs.push(["jetes", "Jetés"]);
  if (!segs.some(s => s[0] === B.seg)) B.seg = "tout";
  let h = `<div class="segs">${segs.map(([v, n]) => `<button aria-pressed="${B.seg === v}" data-a="segBib" data-id="${esc(v)}">${esc(n)}</button>`).join("")}</div>`;
  if (B.seg === "sujets") return h + vSujets();
  const nbF = Object.values(B.filtres).filter(Boolean).length;
  h += `<div class="rech-l"><label class="cherche">${ic("chercher")}<input id="rech" type="search" placeholder="Chercher…" value="${esc(B.rech)}"></label>
    <div class="vues">${[["tuiles", "grille", "Tuiles"], ["sections", "sections", "Sections"], ["tableau", "tableau", "Tableau"]].map(([v, i, n]) => `<button aria-pressed="${R.bibVue === v}" data-a="bibVue" data-id="${v}" aria-label="${n}">${ic(i)}</button>`).join("")}</div></div>
    <div class="barre"><button aria-pressed="${B.voirFiltres || !!nbF}" data-a="filtres">${ic("filtre")} Filtres${nbF ? ` (${nbF})` : ""}</button>
      ${R.bibVue === "tableau" ? `<button data-a="colonnes">${ic("tableau")} Colonnes</button><button aria-pressed="${!!B.choix}" data-a="choisir">${ic("case")} Choisir</button>` : ""}
      <button aria-pressed="${B.voirJetes}" data-a="jetes">${ic("corbeille")} Jetés</button></div>
    ${B.voirFiltres ? vFiltres() : ""}`;
  const l = baseBiblio();
  if (!l.length) return h + `<div class="vide">Aucun élément.</div>`;
  if (R.bibVue === "tableau") return h + `<div class="compte">${pluriel(l.length, "élément")}</div>` + tableau(l) + (B.choix ? barreChoix(l) : "");
  const cats = groupes(l);
  if (R.bibVue === "tuiles") {
    if (!B.cat || !cats.has(B.cat)) return h + `<div class="grille">${[...cats].map(([r, g]) => `<button class="tuile" data-a="bibCat" data-id="${esc(r)}"><span class="h">${ic(r === "Sans tag" ? "tag" : "fiches")}<b>${g.n}</b></span><span class="n fort">${esc(r)}</span></button>`).join("")}</div>`;
    return h + `<button class="sec-ligne" data-a="bibCat" data-id="">${ic("retour")}<b>${esc(B.cat)}</b><em>${cats.get(B.cat).n}</em></button>` + sousListes(cats.get(B.cat));
  }
  const tout = !!B.rech;
  return h + [...cats].map(([r, g]) => { const o = tout || B.ouverts.has(r); return `<button class="sec-ligne${o ? " ouvert" : ""}" data-a="section" data-id="${esc(r)}">${ic("chevron")}<b>${esc(r)}</b><em>${g.n}</em></button>${o ? `<div class="sec-c">${sousListes(g)}</div>` : ""}`; }).join("");
}

function vFiltres() {
  const f = B.filtres, val = k => f[k] || "";
  const opt = (k, liste) => `<label class="chp-f"><span>${FILTRES[k]}</span><select data-filtre="${k}"><option value="">Tout</option>${liste.map(([v, n]) => `<option value="${esc(v)}"${val(k) === v ? " selected" : ""}>${esc(n)}</option>`).join("")}</select></label>`;
  const versions = [...new Set(tous().map(x => x.version).filter(Boolean))].sort(cmpVersion);
  const types = [...new Set(tous().map(x => x.type).filter(Boolean))].sort();
  return `<div class="filtres">
    ${opt("etat", [["boite", "Boîte"], ...C.piles.map(p => [p.id, p.nom]), ["fait", "Faits"], ["jete", "Jetés"]])}
    ${opt("tag", C.tags.flatMap(t => [[t.nom, t.nom], ...t.sous.map(s => [t.nom + "/" + s, "  " + t.nom + " › " + s])]))}
    ${opt("source", [...C.sources.map(s => [s.id, s.nom]), ["-", "À la main"]])}
    ${opt("type", types.map(t => [t, t]))}
    ${opt("version", versions.flatMap(v => [["=" + v, "v" + v], ["<" + v, "avant v" + v]]))}
    <label class="chp-f"><span>${FILTRES.depuis}</span><input type="date" data-filtre="depuis" value="${val("depuis")}"></label>
    <label class="chp-f"><span>${FILTRES.avant}</span><input type="date" data-filtre="avant" value="${val("avant")}"></label>
    <button class="btn" data-a="filtres-effacer">Effacer les filtres</button></div>`;
}

// Regroupe par tag racine puis sous-tag ; un élément à 2 racines apparaît dans les deux.
function groupes(l) {
  const m = new Map();
  for (const x of l) {
    const vus = new Set();
    for (const t of (x.tags.length ? x.tags : ["Sans tag"])) {
      const [r, s = "Général"] = t.split("/");
      if (vus.has(r)) continue; vus.add(r);
      if (!m.has(r)) m.set(r, { n: 0, sous: new Map() });
      const g = m.get(r); g.n++;
      if (!g.sous.has(s)) g.sous.set(s, []);
      g.sous.get(s).push(x);
    }
  }
  return new Map([...m].sort((a, b) => b[1].n - a[1].n));
}
const sousListes = g => [...g.sous].sort((a, b) => b[1].length - a[1].length).map(([s, l]) => `<div class="sous-t">${esc(s)} <em>${l.length}</em></div>${l.map(x => ligne(x)).join("")}`).join("");

// Valeur affichée (et valeur de tri) de chaque colonne du tableau
const CELLULE = {
  titre: x => x.titre, quoi: x => x.quoi, retenu: x => x.retenu, note: x => x.note,
  tags: x => x.tags.map(tagCourt).join(", "), pile: x => etiquette(x), sujets: x => x.sujets.map(s => SUJET(s)?.nom || "").join(", "),
  etoiles: x => x.etoiles ? "★".repeat(x.etoiles) : "", favori: x => x.favori ? "♥" : "", avec: x => x.avec,
  duree: x => ({ rapide: "Rapide", long: "Long" })[x.duree] || "", source: x => nomSource(x), type: x => x.type, site: x => x.site,
  ajout: x => dateCourte(x.ajout), version: x => x.version, trie: x => dateCourte(x.trie), fait: x => dateCourte(x.fait),
  appareil: x => x.appareil, via: x => x.via, modifie: x => dateCourte(isoDe(new Date(x.modifie)))
};
const VAL_TRI = { ajout: x => x.ajout + String(x.cree).padStart(15, "0"), trie: x => x.trie, fait: x => x.fait, modifie: x => x.modifie, etoiles: x => x.etoiles, favori: x => +x.favori, version: x => x.version.split(".").map(n => n.padStart(4, "0")).join(".") };

function tableau(l) {
  const cols = R.colonnes;
  const v = VAL_TRI[B.col] || (x => simple(CELLULE[B.col]?.(x) || "").replace(/^[«"\s]+/, ""));
  const tri = [...l].sort((a, b) => { const p = v(a), q = v(b); return (typeof p === "number" ? p - q : String(p).localeCompare(String(q), "fr")) * B.sens; });
  const th = c => `<th><button data-a="col" data-id="${c}" aria-pressed="${B.col === c}">${COLONNES[c]}${B.col === c ? ic(B.sens > 0 ? "haut" : "bas") : ""}</button></th>`;
  return `<div class="tab-boite"><table class="tab"><thead><tr>${B.choix ? "<th class='c-choix'></th>" : ""}${cols.map(th).join("")}</tr></thead><tbody>${tri.map(x => `<tr class="${x.etat === "jete" ? "jete" : ""}" data-a="${B.choix ? "choix" : "fiche"}" data-id="${x.id}">
    ${B.choix ? `<td class="c-choix"><span class="case${B.choix.has(x.id) ? " on" : ""}">${ic("coche")}</span></td>` : ""}
    ${cols.map(c => `<td class="c-${c}">${c === "titre" && x.fait ? ic("coche", "ic mini-ic") : ""}${esc(CELLULE[c](x))}</td>`).join("")}</tr>`).join("")}</tbody></table></div>`;
}
function barreChoix(l) {
  const n = B.choix.size;
  return `<div class="barre-choix"><button data-a="choix-tout" data-n="${l.length}">${n === l.length ? "Aucun" : "Tout"}</button><span>${n} choisi${n > 1 ? "s" : ""}</span>
    <button data-a="choix-deplacer"${n ? "" : " disabled"}>${ic("deplacer")}Déplacer</button><button data-a="choix-tag"${n ? "" : " disabled"}>${ic("tag")}Tag</button></div>`;
}

function vSujets() {
  const l = [...C.sujets].sort((a, b) => a.nom.localeCompare(b.nom, "fr"));
  return `<form class="ajout petit" id="form-sujet"><input id="nouveau-sujet" placeholder="Nouveau sujet (ex. Grades militaires)" aria-label="Nouveau sujet"><button class="btn-ajout" type="submit" aria-label="Créer">${ic("plus")}</button></form>
    ${l.length ? l.map(s => { const n = tous().filter(x => x.sujets.includes(s.id) && x.etat !== "jete").length; return `<div class="li"><button class="li-b" data-a="sujet" data-id="${s.id}"><span class="ico-s">${ic("route")}</span><span class="t"><b>${esc(s.nom)}</b><span class="sub">${pluriel(n, "élément")}${s.fiche ? " · fiche écrite" : ""}</span></span></button></div>`; }).join("") : `<div class="vide">Aucun sujet.</div>`}`;
}

// ---------- Couches (pop-up, écrans) et bouton Retour d'Android ----------
// Chaque couche ouverte ajoute une étape à l'historique : le geste Retour la ferme.
let couche = null;            // { type: "fiche"|"form"|"ranger"|"sujet"|…, id }
const pileRetour = [];
let rechargerApres = false;   // nouvelle version arrivée pendant qu'une fiche était ouverte
function empiler(fermer) { pileRetour.push(fermer); history.pushState({ rh: pileRetour.length }, ""); }
function depiler() { if (pileRetour.length) history.back(); }
addEventListener("popstate", () => {
  const f = pileRetour.pop();
  if (f) f();
  if (!pileRetour.length && rechargerApres) location.reload();
});
const btnFermer = () => `<button class="bi x" data-a="fermer" aria-label="Fermer">${ic("fermer")}</button>`;
function ouvrirPop(html, c = null) {
  const v = $("voile"), deja = !v.hidden;
  couche = c;
  $("pop").innerHTML = html;
  $("pop").querySelector(".pop-c")?.scrollTo(0, 0);
  if (!deja) {
    v.hidden = false;
    empiler(() => {
      v.hidden = true; couche = null; brouillon = null;
      // Garder annulé pendant le tri : la carte revient
      if (ranger?.depuisTri && tri) rendreTri();
      ranger = null;
    });
  }
}

// ---------- 5. Fiches ----------
function ouvrirFiche(id) { const x = E.get(id); if (x) ouvrirPop(htmlFiche(x), { type: "fiche", id }); }
function rafraichirFiche() {
  const x = E.get(couche?.id);
  if (!x) return depiler();
  const s = $("pop").querySelector(".pop-c")?.scrollTop || 0;
  $("pop").innerHTML = htmlFiche(x);
  $("pop").querySelector(".pop-c").scrollTop = s;
}
function htmlFiche(x) {
  const infos = [
    ["Pile", etiquette(x)], ["Source", nomSource(x)], ["Type", x.type], ["Site", x.site], ["Avec qui", x.avec], ["Durée", CELLULE.duree(x)],
    ["Version", x.version + (x.versionModif && x.versionModif !== x.version ? ` (modifié en ${x.versionModif})` : "")],
    ["Appareil", x.appareil], ["Ajouté par", x.via], ["Trié le", dateCourte(x.trie)], ["Fait le", dateCourte(x.fait)]
  ].filter(([, v]) => v);
  const action = x.etat === "jete" ? `<button class="btn plein" data-a="recuperer">${ic("boite")}Récupérer</button>`
    : PILE(x.etat)?.fait && !x.fait ? `<button class="btn" data-a="ranger">${ic("deplacer")}Déplacer</button><button class="btn plein" data-a="fait" data-id="${x.id}">${ic("coche")}Fait</button>`
    : `<button class="btn plein" data-a="ranger">${ic("deplacer")}${x.etat === "boite" ? "Ranger" : "Déplacer"}</button>`;
  return `<div class="pop-tete"><h2>${esc(x.titre || "(sans titre)")}</h2><button class="bi" data-a="menu" aria-label="Plus d'actions">${ic("dots")}</button>${btnFermer()}</div>
  <div class="pop-c">
    ${x.quoi ? `<p class="quoi">${esc(x.quoi)}</p>` : ""}
    ${x.retenu ? `<div class="retenu"><small>Ce que j'en retiens</small>${esc(x.retenu)}</div>` : ""}
    ${x.note ? `<p class="note">${esc(x.note)}</p>` : ""}
    <div class="notes-rapides"><span class="etoiles">${[1, 2, 3].map(n => `<button data-a="etoiles" data-n="${n}" aria-pressed="${x.etoiles >= n}" aria-label="Intérêt ${n}">${ic("etoile")}</button>`).join("")}</span>
      <button class="fav" data-a="favori" aria-pressed="${x.favori}" aria-label="Favori">${ic("coeur")}</button></div>
    ${x.tags.length || x.sujets.length ? `<div class="puces">${x.tags.map(t => `<span class="puce">${esc(t.replace("/", " › "))}</span>`).join("")}${x.sujets.map(s => SUJET(s) ? `<button class="puce sujet" data-a="sujet" data-id="${s}">${ic("route", "ic mini-ic")}${esc(SUJET(s).nom)}</button>` : "").join("")}</div>` : ""}
    ${x.lien ? `<a class="lien" href="${esc(x.lien)}" target="_blank" rel="noopener">${ic("ouvrir")}<span>${esc(x.lien)}</span></a>` : ""}
    <dl class="infos">${infos.map(([k, v]) => `<dt>${k}</dt><dd>${esc(v)}</dd>`).join("")}<dt>Ajouté le</dt><dd><input type="date" data-date-ajout="${x.id}" value="${x.ajout}"></dd></dl>
    ${x.historique.length ? `<details class="histo"><summary>Historique (${x.historique.length})</summary>${x.historique.slice().reverse().map(h => `<div>${esc(h.d)} · ${esc(nomEtat(h.de))} → ${esc(nomEtat(h.vers))}</div>`).join("")}</details>` : ""}
  </div>
  <div class="bas"><button class="btn" data-a="rappel">${ic("cloche")}Rappel</button>${action}</div>`;
}
function ouvrirMenu(boutons) {
  fermerMenu();
  const m = document.createElement("div");
  m.className = "menu"; m.id = "menu";
  m.innerHTML = boutons.map(([a, n, cls]) => `<button data-a="${a}" class="${cls || ""}">${n}</button>`).join("");
  $("pop").appendChild(m);
}
function fermerMenu() { $("menu")?.remove(); }

// Changement simple (avec Annuler)
function changerAvecAnnuler(x, vers, message) {
  const avant = structuredClone(x);
  enregistrer(changerEtat(x, vers));
  if (couche?.type === "fiche") rafraichirFiche();
  toast(message, "Annuler", () => { enregistrer(avant); if (couche?.type === "fiche") rafraichirFiche(); });
}

// --- Modifier ---
let brouillon = null;
function ouvrirForm(id) {
  const x = E.get(id); if (!x) return;
  brouillon = { id, tags: [...x.tags], sujets: [...x.sujets], etoiles: x.etoiles, favori: x.favori, duree: x.duree, tagOuvert: "", depuisTri: !!tri };
  ouvrirPop(htmlForm(x), { type: "form", id });
}
const chp = (id, lab, val, attrs = "") => `<div class="chp"><label for="${id}">${lab}</label><input id="${id}" value="${esc(val)}" ${attrs}></div>`;
const chpT = (id, lab, val, rows = 2) => `<div class="chp"><label for="${id}">${lab}</label><textarea id="${id}" rows="${rows}">${esc(val)}</textarea></div>`;
const segF = (nom, val, opts) => `<div class="seg" data-seg="${nom}">${opts.map(([v, n]) => `<button type="button" data-a="seg" data-val="${v}" aria-pressed="${String(val) === String(v)}">${n}</button>`).join("")}</div>`;
function htmlForm(x) {
  const b = brouillon;
  const types = [...new Set(["Page web", "Reel", "Post Insta", "Vidéo", "Short", "Fil Reddit", "Wikipédia", "PDF", "Note", ...tous().map(y => y.type)].filter(Boolean))];
  return `<div class="pop-tete"><h2>Modifier</h2><button class="bi sauver" data-a="enregistrer" aria-label="Enregistrer">${ic("disquette")}</button>${btnFermer()}</div>
  <div class="pop-c" id="formulaire">
    ${chp("f-titre", "Titre", x.titre)}${chp("f-lien", "Lien", x.lien, 'type="url" inputmode="url"')}
    ${chp("f-quoi", "C'est quoi ?", x.quoi)}${chpT("f-retenu", "Ce que j'en retiens", x.retenu)}${chpT("f-note", "Note", x.note, 3)}
    <div class="chp"><span class="lab">Tags</span><div data-picker="tags">${pickerTags()}</div></div>
    <div class="chp"><span class="lab">Sujets</span><div data-picker="sujets">${pickerSujets()}</div></div>
    <div class="duo"><div class="chp"><span class="lab">Intérêt</span>${segF("etoiles", b.etoiles, [[0, "–"], [1, "★"], [2, "★★"], [3, "★★★"]])}</div>
      <div class="chp etroit"><span class="lab">Favori</span>${segF("favori", +b.favori, [[0, "Non"], [1, "Oui"]])}</div></div>
    <div class="duo"><div class="chp"><span class="lab">Durée</span>${segF("duree", b.duree, [["", "–"], ["rapide", "Rapide"], ["long", "Long"]])}</div>${chp("f-avec", "Avec qui", x.avec)}</div>
    <div class="duo"><div class="chp"><label for="f-source">Source</label><select id="f-source"><option value="">À la main</option>${C.sources.map(s => `<option value="${s.id}"${x.source === s.id ? " selected" : ""}>${esc(s.nom)}</option>`).join("")}</select></div>
      ${chp("f-type", "Type", x.type, 'list="types-liste"')}<datalist id="types-liste">${types.map(t => `<option value="${esc(t)}">`).join("")}</datalist></div>
    ${chp("f-ajout", "Ajouté le", x.ajout, 'type="date"')}
  </div>`;
}
function pickerTags() {
  const b = brouillon;
  const choisis = b.tags.map(t => `<button type="button" class="puce on" data-a="tag-retirer" data-v="${esc(t)}">${esc(t.replace("/", " › "))}${ic("fermer", "ic mini-ic")}</button>`).join("");
  const r = C.tags.find(t => t.nom === b.tagOuvert);
  return `${choisis ? `<div class="puces">${choisis}</div>` : ""}
    <div class="puces">${C.tags.map(t => `<button type="button" class="puce${b.tagOuvert === t.nom ? " ouvert" : ""}${b.tags.some(x => racine(x) === t.nom) ? " a" : ""}" data-a="tag-racine" data-v="${esc(t.nom)}">${esc(t.nom)}</button>`).join("")}</div>
    ${r ? `<div class="puces sous">${[r.nom, ...r.sous.map(s => r.nom + "/" + s)].map(t => `<button type="button" class="puce${b.tags.includes(t) ? " on" : ""}" data-a="tag-basculer" data-v="${esc(t)}">${esc(t === r.nom ? "Général" : tagCourt(t))}</button>`).join("")}</div>` : ""}`;
}
function pickerSujets() {
  const b = brouillon;
  return `<div class="puces">${C.sujets.map(s => `<button type="button" class="puce${b.sujets.includes(s.id) ? " on" : ""}" data-a="sujet-basculer" data-v="${s.id}">${esc(s.nom)}</button>`).join("")}</div>
    <div class="mini-ajout"><input id="f-nouveau-sujet" placeholder="Nouveau sujet"><button type="button" class="bi petit" data-a="sujet-creer" aria-label="Créer le sujet">${ic("plus")}</button></div>`;
}
const majPickers = () => document.querySelectorAll("[data-picker]").forEach(el => { el.innerHTML = el.dataset.picker === "tags" ? pickerTags() : pickerSujets(); });

function validerForm() {
  const x = E.get(brouillon.id); if (!x) return depiler();
  const v = id => $(id).value.trim();
  Object.assign(x, {
    titre: v("f-titre"), lien: v("f-lien"), quoi: v("f-quoi"), retenu: v("f-retenu"), note: $("f-note").value.trim(),
    tags: brouillon.tags, sujets: brouillon.sujets, etoiles: brouillon.etoiles, favori: brouillon.favori, duree: brouillon.duree,
    avec: v("f-avec"), source: $("f-source").value, type: v("f-type"), ajout: isoOk(v("f-ajout")) || x.ajout
  });
  if (x.lien && !x.site) x.site = domaine(x.lien);
  enregistrer(x);
  if (brouillon.depuisTri) { depiler(); rendreTri(); return; }
  brouillon = null;
  ouvrirPop(htmlFiche(E.get(x.id)), { type: "fiche", id: x.id });
}

// --- Ranger / Déplacer (un ou plusieurs éléments) ---
let ranger = null;            // { ids, depuisTri }
function ouvrirRanger(ids, opts = {}) {
  const x = ids.length === 1 ? E.get(ids[0]) : null;
  ranger = { ids, ...opts };
  brouillon = { tags: x ? [...x.tags] : [], tagOuvert: "" };
  ouvrirPop(htmlRanger(x), { type: "ranger", id: x?.id });
}
function htmlRanger(x) {
  const choix = [...(ranger.depuisTri ? [] : [{ id: "boite", nom: "Boîte", icone: "boite" }]), ...C.piles];
  const titre = ranger.depuisTri ? "Garder dans…" : x ? "Déplacer vers…" : `Déplacer ${ranger.ids.length} éléments vers…`;
  return `<div class="pop-tete"><h2>${titre}</h2>${btnFermer()}</div>
  <div class="pop-c">
    ${x ? `<div class="chp"><label for="r-retenu">Ce que j'en retiens</label><textarea id="r-retenu" rows="2" placeholder="Une ligne (obligatoire pour certaines piles)">${esc(x.retenu)}</textarea></div>` : ""}
    <div class="choix">${choix.map(p => {
      const n = p.id === "boite" ? boite().length : dansPile(p.id).length, actuel = x && x.etat === p.id && !x.fait;
      return `<button data-a="ranger-vers" data-id="${p.id}" class="${p.id !== "boite" && pleine(p) && !actuel ? "plein" : ""}${actuel ? " actuel" : ""}">${ic(p.icone)}<span>${esc(p.nom)}</span><small>${n}${p.limite ? "/" + p.limite : ""}${p.ligne ? " · ligne" : ""}</small></button>`;
    }).join("")}</div>
    ${x ? `<button class="lien-b" data-a="ranger-tags">${ic("tag")} Tags${x.tags.length ? ` (${x.tags.length})` : ""}</button><div data-picker="tags" hidden>${pickerTags()}</div>` : ""}
  </div>
  ${ranger.depuisTri && !x ? "" : `<div class="bas">${ranger.depuisTri ? "" : `<button class="btn rouge-b" data-a="ranger-vers" data-id="jete">${ic("corbeille")}Jeter</button>`}${x ? `<button class="btn" data-a="rappel">${ic("cloche")}Rappel</button>` : ""}</div>`}`;
}
function rangerVers(dest) {
  const p = PILE(dest), ids = ranger.ids;
  if (ids.length === 1) {
    const x = E.get(ids[0]); if (!x) return depiler();
    const actuel = x.etat === dest && !x.fait;
    const retenu = $("r-retenu") ? $("r-retenu").value.trim() : x.retenu;
    if (p && pleine(p) && !actuel) return toast(`« ${p.nom} » est pleine`);
    if (p?.ligne && !retenu) { $("r-retenu")?.classList.add("manque"); $("r-retenu")?.focus(); return toast("Une ligne à retenir pour cette pile"); }
    const avant = structuredClone(x);
    x.retenu = retenu; x.tags = brouillon.tags;
    if (!actuel) changerEtat(x, dest);
    if (ranger.depuisTri) { ranger.depuisTri = false; depiler(); return deciderTri(avant, x); }
    enregistrer(x); depiler();
    return toast(dest === "jete" ? "Jeté" : `Rangé dans « ${nomEtat(dest)} »`, "Annuler", () => enregistrer(avant));
  }
  const l = ids.map(id => E.get(id)).filter(Boolean).filter(x => !(x.etat === dest && !x.fait));
  if (p?.limite && dansPile(dest).length + l.length > p.limite) return toast(`Pas assez de place dans « ${p.nom} »`);
  const avants = l.map(x => structuredClone(x));
  l.forEach(x => changerEtat(x, dest));
  enregistrerPlusieurs(l); B.choix = new Set(); depiler();
  toast(`${pluriel(l.length, "élément")} → ${nomEtat(dest)}`, "Annuler", () => enregistrerPlusieurs(avants));
}
function ouvrirTagMasse() {
  brouillon = { tags: [], tagOuvert: "" };
  ouvrirPop(`<div class="pop-tete"><h2>Ajouter des tags à ${pluriel(B.choix.size, "élément")}</h2>${btnFermer()}</div>
    <div class="pop-c"><div class="chp" data-picker="tags">${pickerTags()}</div></div>
    <div class="bas"><button class="btn plein" data-a="tag-masse-ok">Ajouter</button></div>`, { type: "tag-masse" });
}

async function rappel(x) {
  const texte = [x.titre, x.quoi, x.retenu, x.lien].filter(Boolean).join("\n");
  if (navigator.share) { try { await navigator.share({ title: x.titre, text: texte }); } catch (e) {} return; }
  try { await navigator.clipboard.writeText(texte); toast("Texte copié : colle-le dans tes rappels"); } catch (e) { toast("Partage impossible ici"); }
}

// --- Sujets ---
function ouvrirSujet(id, edit = false) { const s = SUJET(id); if (s) ouvrirPop(htmlSujet(s, edit), { type: edit ? "sujet-form" : "sujet", id }); }
function htmlSujet(s, edit) {
  if (edit) return `<div class="pop-tete"><h2>Modifier le sujet</h2><button class="bi sauver" data-a="sujet-enregistrer" aria-label="Enregistrer">${ic("disquette")}</button>${btnFermer()}</div>
    <div class="pop-c">${chp("s-nom", "Nom", s.nom)}${chpT("s-fiche", "Fiche de synthèse", s.fiche, 10)}</div>`;
  const l = tous().filter(x => x.sujets.includes(s.id) && x.etat !== "jete").sort(parAjout);
  return `<div class="pop-tete"><h2>${esc(s.nom)}</h2><button class="bi" data-a="menu-sujet" aria-label="Plus d'actions">${ic("dots")}</button>${btnFermer()}</div>
    <div class="pop-c">${s.fiche ? `<p class="fiche-texte">${esc(s.fiche)}</p>` : `<button class="lien-b" data-a="sujet-modifier">${ic("crayon")} Écrire la fiche de synthèse</button>`}
    <div class="psec">${pluriel(l.length, "élément")}</div>${l.map(x => ligne(x)).join("")}</div>`;
}
function creerSujet(nom) {
  nom = nom.trim(); if (!nom) return null;
  const deja = C.sujets.find(s => simple(s.nom) === simple(nom));
  if (deja) return deja;
  if (!peutEcrire()) return null;
  const s = { id: nouvelId(), nom, fiche: "", cree: aujIso() };
  sauverConfig({ sujets: [...C.sujets, s] });
  return s;
}

// ---------- 6. Tri ----------
let tri = null;               // { ids, jetes, gardes, histo, fin, rec }
const restants = () => tri.ids.map(id => E.get(id)).filter(y => y && y.etat === "boite");
function ouvrirTri() {
  const ids = boite().map(x => x.id);
  if (!ids.length) return toast("Boîte vide");
  tri = { ids, jetes: 0, gardes: 0, histo: [] };
  const page = document.createElement("section");
  page.className = "ecran-plein tri"; page.id = "tri";
  document.body.appendChild(page);
  empiler(() => {
    page.remove();
    if (tri && !tri.fin && tri.jetes + tri.gardes) sauverConfig({ dernierTri: aujIso() });
    tri = null; dessiner();
  });
  rendreTri();
}
function rendreTri() {
  const el = $("tri"); if (!el || !tri) return;
  const l = restants(), tot = tri.ids.length, faits = tri.jetes + tri.gardes;
  if (!l.length) return tableRase(el);
  const tete = `<header class="tri-tete">${btnFermer()}<h2>${pluriel(l.length, "restant")}</h2>
    <button class="bi" data-a="mode-tri" aria-label="${R.modeTri === "cartes" ? "Trier en liste" : "Trier en cartes"}">${ic(R.modeTri === "cartes" ? "sections" : "fiches")}</button>
    <button class="bi" data-a="annuler-tri" aria-label="Annuler le dernier"${tri.histo.length ? "" : " disabled"}>${ic("annuler")}</button></header>
    <div class="prog"><i style="width:${faits / tot * 100}%"></i></div>`;
  if (R.modeTri === "liste") {
    el.innerHTML = tete + `<div class="tri-liste">${l.map(x => ligne(x, `<button class="mini j" data-a="tri-jeter" data-id="${x.id}" aria-label="Jeter">${ic("fermer")}</button><button class="mini g" data-a="tri-garder" data-id="${x.id}" aria-label="Garder">${ic("coche")}</button>`)).join("")}</div>`;
    return;
  }
  const x = l[0];
  el.innerHTML = tete + `<div class="zone">${l[1] ? carteTri(l[1], true) : ""}${carteTri(x)}</div>
    <div class="actions"><button class="rond j" data-a="tri-jeter" data-id="${x.id}" aria-label="Jeter">${ic("fermer")}</button>
      <button class="rond p" data-a="tri-modifier" data-id="${x.id}" aria-label="Modifier">${ic("crayon")}</button>
      ${x.lien ? `<a class="rond p" href="${esc(x.lien)}" target="_blank" rel="noopener" aria-label="Ouvrir le lien">${ic("ouvrir")}</a>` : ""}
      <button class="rond g" data-a="tri-garder" data-id="${x.id}" aria-label="Garder">${ic("coche")}</button></div>`;
  glisser(el.querySelector(".carte:not(.dessous)"), x.id);
}
const carteTri = (x, dessous) => `<div class="carte${dessous ? " dessous" : ""}">${dessous ? "" : `<div class="tampon j">JETER</div><div class="tampon g">GARDER</div>`}
  <div class="carte-src">${ic(icSource(x))}<span>${esc(nomSource(x))}${x.type ? " · " + esc(x.type) : ""}</span></div>
  <h3>${esc(x.titre || "(sans titre)")}</h3>
  ${x.quoi ? `<p class="quoi">${esc(x.quoi)}</p>` : ""}${x.note ? `<p class="note">${esc(x.note)}</p>` : ""}
  ${x.lien ? `<a href="${esc(x.lien)}" target="_blank" rel="noopener">${ic("ouvrir")}<span>${esc(x.site || x.lien)}</span></a>` : ""}
  ${x.tags.length ? `<div class="puces">${x.tags.map(t => `<span class="puce">${esc(t.replace("/", " › "))}</span>`).join("")}</div>` : ""}
  <div class="carte-bas"><span>${R.dateCarte === "non" ? "" : "Ajouté " + (R.dateCarte === "date" ? "le " + dateCourte(x.ajout) : ilYa(x.ajout))}</span><span>← jeter · garder →</span></div></div>`;

function glisser(c, id) {
  if (!c) return;
  let x0 = null, dx = 0;
  const tj = c.querySelector(".tampon.j"), tg = c.querySelector(".tampon.g");
  c.addEventListener("pointerdown", e => { if (e.target.closest("a")) return; x0 = e.clientX; dx = 0; c.setPointerCapture(e.pointerId); c.style.transition = "none"; });
  c.addEventListener("pointermove", e => {
    if (x0 === null) return;
    dx = e.clientX - x0;
    c.style.transform = `translateX(${dx}px) rotate(${dx / 18}deg)`;
    tj.style.opacity = Math.max(0, -dx / 90); tg.style.opacity = Math.max(0, dx / 90);
  });
  const fin = () => {
    if (x0 === null) return;
    x0 = null; c.style.transition = "transform .2s";
    if (Math.abs(dx) > 90) envoyer(c, Math.sign(dx), id);
    else { c.style.transform = ""; tj.style.opacity = tg.style.opacity = 0; }
  };
  c.addEventListener("pointerup", fin); c.addEventListener("pointercancel", fin);
}
function envoyer(c, sens, id) {
  const anim = c && !document.documentElement.classList.contains("anim-simples");
  if (anim) { c.style.transition = "transform .22s ease-in"; c.style.transform = `translateX(${sens * 480}px) rotate(${sens * 20}deg)`; }
  setTimeout(() => sens < 0 ? jeterTri(id) : ouvrirRanger([id], { depuisTri: true }), anim ? 200 : 0);
}
function jeterTri(id) {
  const x = E.get(id); if (!x) return;
  if (R.confirmerJeter && !confirm(`Jeter « ${x.titre || "(sans titre)"} » ?`)) return rendreTri();   // la carte revient
  const avant = structuredClone(x);
  deciderTri(avant, changerEtat(x, "jete"));
}
function deciderTri(avant, x) {
  tri.histo.push(avant);
  x.etat === "jete" ? tri.jetes++ : tri.gardes++;
  enregistrer(x, false);
  vibre(12);
  rendreTri();
}
function annulerTri() {
  const avant = tri.histo.pop(); if (!avant) return;
  E.get(avant.id)?.etat === "jete" ? tri.jetes-- : tri.gardes--;
  enregistrer(avant, false);
  rendreTri();
}
function tableRase(el) {
  const fini = tri.jetes + tri.gardes;
  if (!tri.fin) {
    tri.fin = true; tri.rec = fini > C.record;
    if (fini) { sauverConfig({ dernierTri: aujIso(), ...(tri.rec ? { record: fini } : {}) }); jouerSon(); vibre([30, 60, 30]); }
  }
  el.innerHTML = `<div class="rase"><div class="rase-ic">${ic("etincelle")}</div><h2>Table rase</h2>
    <p>${pluriel(fini, "élément trié", "éléments triés")} : ${tri.jetes} jeté${tri.jetes > 1 ? "s" : ""}, ${tri.gardes} gardé${tri.gardes > 1 ? "s" : ""}</p>
    <p class="${tri.rec ? "record" : "sub"}">${tri.rec ? "Nouveau record !" : `Record : ${C.record}`}</p>
    <button class="btn plein" data-a="fermer">Retour</button></div>`;
}
function vibre(motif) { if (R.vibration && navigator.vibrate) try { navigator.vibrate(motif); } catch (e) {} }
function jouerSon() {
  if (!R.son) return;
  try {
    const a = new (window.AudioContext || window.webkitAudioContext)();
    [523.25, 659.25, 783.99, 1046.5].forEach((f, i) => {
      const o = a.createOscillator(), g = a.createGain(), t = a.currentTime + i * .09;
      o.type = "sine"; o.frequency.value = f;
      g.gain.setValueAtTime(.0001, t); g.gain.exponentialRampToValueAtTime(.16, t + .02); g.gain.exponentialRampToValueAtTime(.0001, t + .4);
      o.connect(g).connect(a.destination); o.start(t); o.stop(t + .45);
    });
  } catch (e) {}
}

// ---------- Message « Annuler » ----------
let minuteurToast = null;
function toast(texte, bouton, action) {
  $("toast-texte").textContent = texte;
  $("toast-btn").hidden = !bouton;
  $("toast-btn").textContent = bouton || "";
  $("toast-btn").onclick = () => { $("toast").hidden = true; action && action(); };
  $("toast").hidden = false;
  clearTimeout(minuteurToast);
  minuteurToast = setTimeout(() => { $("toast").hidden = true; }, 5000);
}

// ---------- 7. Réglages (écrans pleins) ----------
const pages = [];
function ouvrirPage(titre, rendu, apres) {
  const el = document.createElement("section");
  el.className = "ecran-plein";
  el.innerHTML = `<header class="plein-tete"><button class="bi" data-a="fermer" aria-label="Retour">${ic("retour")}</button><h2>${esc(titre)}</h2></header><div class="plein-corps"></div>`;
  const page = { el, maj() { el.querySelector(".plein-corps").innerHTML = rendu(); apres?.(el); } };
  document.body.appendChild(el); pages.push(page); page.maj();
  empiler(() => { el.remove(); pages.splice(pages.indexOf(page), 1); });
}
function majPages() {
  if (document.activeElement?.closest(".ecran-plein input, .ecran-plein textarea")) return;
  pages.forEach(p => p.maj());
}
const chev = () => ic("chevron", "ic chevron");
const inter = (a, k, on, extra = "") => `<button class="inter" role="switch" aria-checked="${on}" data-a="${a}" data-k="${k}" ${extra}></button>`;
const rangeePage = (p, nom, val) => `<button class="rangee" data-a="page" data-p="${p}"><span>${nom}</span><span class="valeur">${val ?? ""}</span>${chev()}</button>`;

const PAGES = {
  // Rempli par reglages-communs.js (même ordre dans toutes mes applis), voir dessinerReglages
  reglages: ["Réglages", () => `<div id="reglages-communs"></div>`, el => dessinerReglages(el.querySelector("#reglages-communs"))],
  accueil: ["Blocs de l'accueil", () => `<div class="groupe" data-triable="blocs">${R.blocs.map(b => `<div class="rangee triable" data-id="${b.id}"><span class="poignee">${ic("poignee")}</span><span>${BLOCS[b.id]}</span>${inter("bloc", b.id, b.on)}</div>`).join("")}</div>`, el => triableSur(el, "blocs", ordre => { changerReglage("blocs", ordre.map(id => R.blocs.find(b => b.id === id))); dessiner(); })],
  colonnes: ["Colonnes du tableau", () => {
    const ordre = [...R.colonnes, ...Object.keys(COLONNES).filter(c => !R.colonnes.includes(c))];
    return `<div class="groupe" data-triable="colonnes">${ordre.map(c => `<div class="rangee triable" data-id="${c}"><span class="poignee">${ic("poignee")}</span><span>${COLONNES[c]}</span>${c === "titre" ? `<span class="valeur">toujours</span>` : inter("colonne", c, R.colonnes.includes(c))}</div>`).join("")}</div>`;
  }, el => triableSur(el, "colonnes", ordre => { changerReglage("colonnes", ["titre", ...ordre.filter(c => c !== "titre" && R.colonnes.includes(c))]); dessiner(); })],
  piles: ["Piles", () => `<div data-triable="piles">${C.piles.map(p => `<div class="carte-reg triable" data-id="${p.id}">
      <div class="rangee"><span class="poignee">${ic("poignee")}</span><button class="bi" data-a="pile-icone" data-id="${p.id}" aria-label="Changer l'icône">${ic(p.icone)}</button>
        <input class="nom" data-pile="${p.id}" data-k="nom" value="${esc(p.nom)}" aria-label="Nom"><span class="valeur">${tous().filter(x => x.etat === p.id).length}</span>
        <button class="bi rouge" data-a="pile-suppr" data-id="${p.id}" aria-label="Supprimer">${ic("corbeille")}</button></div>
      <div class="rangee sous"><span>Limite</span><input class="nombre" type="number" min="0" inputmode="numeric" data-pile="${p.id}" data-k="limite" value="${p.limite || ""}" placeholder="aucune"></div>
      <div class="rangee sous"><span>Ligne « retenu » obligatoire</span>${inter("pile-bascule", "ligne", p.ligne, `data-id="${p.id}"`)}</div>
      <div class="rangee sous"><span>Bouton Fait (onglet À faire)</span>${inter("pile-bascule", "fait", p.fait, `data-id="${p.id}"`)}</div></div>`).join("")}</div>
    <form class="ajout petit" data-form="pile"><input placeholder="Nouvelle pile" aria-label="Nouvelle pile"><button class="btn-ajout" type="submit" aria-label="Créer">${ic("plus")}</button></form>`,
    el => triableSur(el, "piles", ordre => sauverConfig({ piles: ordre.map(id => PILE(id)) }))],
  tags: ["Tags", () => C.tags.map((t, i) => `<div class="carte-reg">
      <div class="rangee"><input class="nom fort" data-tag="${i}" value="${esc(t.nom)}" aria-label="Nom du tag"><span class="valeur">${tous().filter(x => x.tags.some(y => racine(y) === t.nom)).length}</span>
        <button class="bi rouge" data-a="tag-suppr" data-i="${i}" aria-label="Supprimer">${ic("corbeille")}</button></div>
      <div class="puces sous">${t.sous.map((s, j) => `<span class="puce">${esc(s)}<button data-a="sous-suppr" data-i="${i}" data-j="${j}" aria-label="Retirer ${esc(s)}">${ic("fermer", "ic mini-ic")}</button></span>`).join("")}
        <form class="mini-ajout" data-form="sous" data-i="${i}"><input placeholder="+ sous-tag" aria-label="Nouveau sous-tag"></form></div></div>`).join("")
    + `<form class="ajout petit" data-form="tag"><input placeholder="Nouveau tag" aria-label="Nouveau tag"><button class="btn-ajout" type="submit" aria-label="Créer">${ic("plus")}</button></form>`],
  sources: ["Sources à vider", () => C.sources.map((s, i) => `<div class="carte-reg">
      <div class="rangee"><button class="bi" data-a="source-icone" data-i="${i}" aria-label="Changer l'icône">${ic(s.icone)}</button>
        <input class="nom" data-source="${i}" data-k="nom" value="${esc(s.nom)}" aria-label="Nom"><button class="bi rouge" data-a="source-suppr" data-i="${i}" aria-label="Supprimer">${ic("corbeille")}</button></div>
      <div class="rangee sous"><span>Sites</span><input class="moyen" data-source="${i}" data-k="domaines" value="${esc(s.domaines)}" placeholder="ex. reddit.com (vide = tout le reste)"></div>
      <div class="rangee sous"><span>À vider tous les</span><input class="nombre" type="number" min="0" inputmode="numeric" data-source="${i}" data-k="rythme" value="${s.rythme || ""}" placeholder="jamais"> j</div>
      <div class="rangee sous"><span>Vidé le</span><input type="date" data-source="${i}" data-k="vide" value="${s.vide}"><button class="btn petit" data-a="source-vide" data-i="${i}">Aujourd'hui</button></div></div>`).join("")
    + `<form class="ajout petit" data-form="source"><input placeholder="Nouvelle source" aria-label="Nouvelle source"><button class="btn-ajout" type="submit" aria-label="Créer">${ic("plus")}</button></form>`]
};
function ouvrirPageNommee(p) { const [titre, rendu, apres] = PAGES[p]; ouvrirPage(titre, rendu, apres); }
function triableSur(el, nom, auLacher) { const c = el.querySelector(`[data-triable="${nom}"]`); if (c) rendreTriable(c, ".triable", auLacher); }

// Réglages : écran commun (reglages-communs.js) ; ses sous-écrans passent par la pile retour de l'appli
const blocSynchro = document.createElement("div");
blocSynchro.className = "rangee";
blocSynchro.innerHTML = `<span>Synchro</span><span class="synchro" data-synchro><i></i><span></span></span>`;
ReglagesCommuns.init({
  appli: NOM_APPLI, nom: "Rabbit-hole", version: VERSION,
  classes: { titre: "groupe-titre", groupe: "groupe", ligne: "rangee", valeur: "valeur", segments: "seg",
    boutons: "rangee rangee-boutons", bouton: "btn", tete: "plein-tete", teteTitre: "", retour: "bi", corps: "plein-corps", panneau: "" },
  icone: nom => nom === "chevron" ? chev() : "",
  theme: { lire: () => R.theme, changer: v => { changerReglage("theme", v); window.appliquerTheme(v); } },
  notes: () => { if (peutEcrire()) NotesIdees.ouvrir(C.idees, t => sauverConfig({ idees: t })); },
  excel: { exporter, importer: () => choisirFichier(".xlsx", importer) },
  compte: { info: () => compteInfo, synchro: blocSynchro,
    deconnecter: MODE_DEMO ? null : () => { if (auth) signOut(auth); while (pileRetour.length) { pileRetour.pop()(); } } },
  reinit: { cles: ["rabbit-hole-reglages"] },
  apres: () => majSynchro(),
  garde: {
    ouvrir: quitter => { const j = { actif: true }; empiler(() => { j.actif = false; quitter(); }); return j; },
    fermer: j => { if (j.actif) { j.actif = false; depiler(); } }
  }
});
const reg = (k, apres = dessiner) => ({ lire: () => R[k], changer: v => { changerReglage(k, v); apres(); } });
const cfgR = k => ({ lire: () => C[k], changer: v => sauverConfig({ [k]: v }) });
const page = (p, nom, val) => ({ nom, valeur: String(val ?? ""), ouvrir: () => ouvrirPageNommee(p) });
function dessinerReglages(zone) {
  ReglagesCommuns.dessiner(zone, {
    avant: [
      { titre: "Boîte et tri", lignes: [
        { nom: "Mode de tri", choix: [["cartes", "Cartes"], ["liste", "Liste"]], ...reg("modeTri") },
        { nom: "Taille de la boîte", nombre: { min: 5, max: 9999 }, lire: () => C.limite, changer: v => { sauverConfig({ limite: v }); dessiner(); } },
        { nom: "Trier dès qu'elle est pleine", interrupteur: true, ...cfgR("triForce") },
        { nom: "Demander « c'est quoi ? »", interrupteur: true, ...cfgR("demanderQuoi") },
        { nom: "Titre auto des liens", interrupteur: true, ...cfgR("titreAuto") },
        { nom: "Confirmer avant de jeter", interrupteur: true, ...reg("confirmerJeter", () => {}) },
        { nom: "Date d'ajout", choix: [["relatif", "Il y a"], ["date", "Date"], ["non", "Non"]], ...reg("dateCarte", () => {}) },
        { nom: "Toucher un lien", choix: [["fiche", "Fiche"], ["lien", "Ouvre"]], ...reg("toucher", () => {}) }
      ] },
      { titre: "Rangement", lignes: [page("piles", "Piles", C.piles.length), page("tags", "Tags", C.tags.length), page("sources", "Sources à vider", C.sources.length)] },
      { titre: "Bibliothèque", lignes: [
        { nom: "Vue", choix: [["tuiles", "Tuiles"], ["sections", "Sections"], ["tableau", "Tableau"]], ...reg("bibVue") },
        page("colonnes", "Colonnes du tableau", R.colonnes.length)
      ] }
    ],
    affichage: [
      { nom: "Animations", choix: [["completes", "Complètes"], ["simples", "Simples"]],
        ...reg("animations", () => document.documentElement.classList.toggle("anim-simples", R.animations === "simples")) },
      { nom: "Son en fin de tri", interrupteur: true, ...reg("son", () => {}) },
      navigator.vibrate ? { nom: "Vibration", interrupteur: true, ...reg("vibration", () => {}) } : null,
      page("accueil", "Blocs de l'accueil", R.blocs.filter(b => b.on).length)
    ],
    donnees: [
      { nom: "Onglets Excel", choix: [["pile", "Par pile"], ["tag", "Par tag"]], ...cfgR("excelPar") },
      { nom: "Exporter en texte", ouvrir: exporterTexte },
      { nom: "Importer Instagram", ouvrir: () => choisirFichier(".json,.html,application/json,text/html", importerInsta) }
    ]
  });
}

// Glisser-déposer qui suit le doigt (modèle : rendreTriable de Stuff to go)
function rendreTriable(conteneur, selecteur, auLacher) {
  conteneur.addEventListener("pointerdown", e => {
    const prise = e.target.closest(".poignee"), ligne = prise && prise.closest(selecteur);
    if (!ligne || !conteneur.contains(ligne)) return;
    e.preventDefault();
    const doigt = e.pointerId, prisA = e.clientY - ligne.getBoundingClientRect().top, zone = conteneur.closest(".ecran-plein");
    let decalage = 0, dernierY = e.clientY;
    ligne.classList.add("glisse"); ligne.style.pointerEvents = "none"; ligne.style.transition = "box-shadow .12s";
    vibre(8);
    const suivre = () => { const vraie = ligne.getBoundingClientRect().top - decalage; decalage = dernierY - prisA - vraie; ligne.style.transform = `translateY(${decalage}px) scale(1.02)`; };
    const deplacer = action => {
      const avant = new Map([...conteneur.querySelectorAll(selecteur)].filter(x => x !== ligne).map(x => [x, x.getBoundingClientRect().top]));
      action();
      for (const [x, h] of avant) { const d = h - x.getBoundingClientRect().top; if (d) x.animate([{ transform: `translateY(${d}px)` }, { transform: "none" }], { duration: 160, easing: "ease-out" }); }
      suivre();
    };
    const bouger = ev => {
      if (ev.pointerId !== doigt) return;
      ev.preventDefault(); dernierY = ev.clientY;
      if (zone && ev.clientY < 90) zone.scrollBy(0, -12); else if (zone && ev.clientY > innerHeight - 70) zone.scrollBy(0, 12);
      suivre();
      const sous = document.elementFromPoint(ev.clientX, ev.clientY)?.closest(selecteur);
      if (!sous || sous === ligne || !conteneur.contains(sous)) return;
      const r = sous.getBoundingClientRect(), apres = ev.clientY > r.top + r.height / 2;
      if (apres && sous.nextElementSibling !== ligne) deplacer(() => sous.after(ligne));
      else if (!apres && sous.previousElementSibling !== ligne) deplacer(() => sous.before(ligne));
    };
    const lacher = ev => {
      if (ev.pointerId !== doigt) return;
      document.removeEventListener("pointermove", bouger); document.removeEventListener("pointerup", lacher); document.removeEventListener("pointercancel", lacher);
      ligne.style.transition = "transform .15s ease-out"; ligne.style.transform = "translateY(0) scale(1)";
      setTimeout(() => {
        ligne.classList.remove("glisse"); ligne.style.transform = ligne.style.transition = ligne.style.pointerEvents = "";
        auLacher([...conteneur.querySelectorAll(selecteur)].map(x => x.dataset.id));
      }, 160);
    };
    document.addEventListener("pointermove", bouger, { passive: false });
    document.addEventListener("pointerup", lacher); document.addEventListener("pointercancel", lacher);
  });
}

// --- Changements de structure (piles, tags, sources) ---
function supprimerPile(id) {
  if (C.piles.length === 1) return toast("Il faut au moins une pile");
  if (!peutEcrire()) return;
  const p = PILE(id), i = C.piles.indexOf(p), l = tous().filter(x => x.etat === id), avants = l.map(x => structuredClone(x));
  l.forEach(x => changerEtat(x, "boite"));
  if (l.length) enregistrerPlusieurs(l);
  sauverConfig({ piles: C.piles.filter(q => q.id !== id) }); majPages(); dessiner();
  toast(`Pile supprimée${l.length ? ` · ${l.length} dans la boîte` : ""}`, "Annuler", () => {
    const piles = [...C.piles]; piles.splice(i, 0, p); sauverConfig({ piles });
    if (avants.length) enregistrerPlusieurs(avants);
    majPages(); dessiner();
  });
}
function renommerTag(i, nouveau) {
  nouveau = nouveau.replace(/\//g, "-").trim();
  const ancien = C.tags[i].nom;
  if (!nouveau || nouveau === ancien || !peutEcrire()) return majPages();
  if (C.tags.some(t => t.nom === nouveau)) { toast("Ce tag existe déjà"); return majPages(); }
  const tags = structuredClone(C.tags); tags[i].nom = nouveau;
  const l = tous().filter(x => x.tags.some(t => racine(t) === ancien));
  l.forEach(x => { x.tags = x.tags.map(t => racine(t) === ancien ? [nouveau, ...t.split("/").slice(1)].join("/") : t); });
  sauverConfig({ tags }); if (l.length) enregistrerPlusieurs(l);
  majPages();
}
function retirerTag(i, j) {
  if (!peutEcrire()) return;
  // Sous-tag retiré : les éléments gardent le tag principal. Tag principal retiré : il disparaît des éléments.
  const avantTags = structuredClone(C.tags), t = C.tags[i];
  const cible = j === undefined ? null : t.nom + "/" + t.sous[j];
  const l = tous().filter(x => x.tags.some(y => cible ? y === cible : racine(y) === t.nom)), avants = l.map(x => structuredClone(x));
  l.forEach(x => { x.tags = cible ? [...new Set(x.tags.map(y => y === cible ? t.nom : y))] : x.tags.filter(y => racine(y) !== t.nom); });
  const tags = structuredClone(C.tags);
  if (cible) tags[i].sous.splice(j, 1); else tags.splice(i, 1);
  sauverConfig({ tags }); if (l.length) enregistrerPlusieurs(l);
  majPages();
  toast(cible ? "Sous-tag retiré" : "Tag supprimé", "Annuler", () => { sauverConfig({ tags: avantTags }); if (avants.length) enregistrerPlusieurs(avants); majPages(); });
}

// ---------- 8. Excel, texte, Anki, Instagram ----------
const dateExcel = iso => iso ? new Date(Date.UTC(...iso.split("-").map((n, i) => Number(n) - (i === 1 ? 1 : 0)))) : null;
const COLS_EXCEL = [
  ["Titre", "titre", 40], ["Lien", "lien", 32], ["C'est quoi", "quoi", 30], ["Retenu", "retenu", 40], ["Note", "note", 30],
  ["Tags", "tags", 26], ["Sujets", "sujets", 20], ["Pile", "pile", 16], ["Fait le", "fait", 11], ["Intérêt", "etoiles", 8],
  ["Favori", "favori", 8], ["Avec qui", "avec", 14], ["Durée", "duree", 9], ["Source", "source", 13], ["Type", "type", 12],
  ["Site", "site", 18], ["Ajouté le", "ajout", 11], ["Version", "version", 9], ["Version modif", "versionModif", 9],
  ["Appareil", "appareil", 11], ["Ajouté par", "via", 13], ["Trié le", "trie", 11], ["Modifié le", "modifie", 11],
  ["Historique", "historique", 44], ["Id", "id", 14]
].map(([header, key, width]) => ({ header, key, width }));
const DATES_EXCEL = ["fait", "ajout", "trie", "modifie"];
const ligneExcel = x => ({
  ...x, lien: x.lien ? { text: x.lien, hyperlink: x.lien } : "", tags: x.tags.join(" ; "),
  sujets: x.sujets.map(s => SUJET(s)?.nom).filter(Boolean).join(" ; "), pile: nomEtat(x.etat), fait: dateExcel(x.fait),
  etoiles: x.etoiles || "", favori: x.favori ? "Oui" : "", duree: CELLULE.duree(x), source: SOURCE(x.source)?.nom || "",
  ajout: dateExcel(x.ajout), trie: dateExcel(x.trie), modifie: dateExcel(isoDe(new Date(x.modifie))),
  historique: x.historique.map(h => `${h.d} ${nomEtat(h.de)} → ${nomEtat(h.vers)}`).join(" | ")
});

async function exporter() {
  try {
    const ExcelJS = await chargerExcelJS();
    const cl = new ExcelJS.Workbook(), pris = new Set();
    const nomFeuille = n => { let b = String(n).replace(/[\[\]:*?\/\\]/g, "-").slice(0, 28) || "Feuille", m = b, k = 2; while (pris.has(simple(m))) m = `${b} ${k++}`; pris.add(simple(m)); return m; };
    const feuille = (nom, l) => {
      const ws = ajouterFeuille(cl, nomFeuille(nom), COLS_EXCEL, [...l].sort(parAjout).map(ligneExcel));
      DATES_EXCEL.forEach(k => { ws.getColumn(k).numFmt = "dd/mm/yyyy"; });
    };
    feuille("Tout", tous());
    if (C.excelPar === "pile") {
      feuille("Boîte", tous().filter(x => x.etat === "boite"));
      C.piles.forEach(p => feuille(p.nom, tous().filter(x => x.etat === p.id)));
      feuille("Jetés", tous().filter(x => x.etat === "jete"));
    } else {
      const vivants = tous().filter(x => x.etat !== "jete");
      C.tags.forEach(t => feuille(t.nom, vivants.filter(x => x.tags.some(y => racine(y) === t.nom))));
      feuille("Sans tag", vivants.filter(x => !x.tags.length));
    }
    ajouterFeuille(cl, nomFeuille("Sujets"), [{ header: "Nom", key: "nom", width: 28 }, { header: "Fiche", key: "fiche", width: 80 }, { header: "Créé le", key: "cree", width: 11 }, { header: "Id", key: "id", width: 14 }],
      C.sujets.map(s => ({ ...s, cree: dateExcel(s.cree) }))).getColumn("cree").numFmt = "dd/mm/yyyy";
    ajouterFeuille(cl, nomFeuille("Tags"), [{ header: "Tag", key: "nom", width: 20 }, { header: "Sous-tags", key: "sous", width: 70 }], C.tags.map(t => ({ nom: t.nom, sous: t.sous.join(" ; ") })));
    ajouterFeuille(cl, nomFeuille("Piles"), [{ header: "Nom", key: "nom", width: 20 }, { header: "Icône", key: "icone", width: 10 }, { header: "Limite", key: "limite", width: 8 },
      { header: "Ligne obligatoire", key: "ligne", width: 10 }, { header: "Bouton Fait", key: "fait", width: 10 }, { header: "Id", key: "id", width: 14 }],
      C.piles.map(p => ({ ...p, limite: p.limite || "", ligne: p.ligne ? "Oui" : "", fait: p.fait ? "Oui" : "" })));
    ajouterFeuille(cl, nomFeuille("Sources"), [{ header: "Nom", key: "nom", width: 16 }, { header: "Icône", key: "icone", width: 10 }, { header: "Sites", key: "domaines", width: 28 },
      { header: "Rythme (jours)", key: "rythme", width: 10 }, { header: "Vidé le", key: "vide", width: 11 }, { header: "Id", key: "id", width: 14 }],
      C.sources.map(s => ({ ...s, rythme: s.rythme || "", vide: dateExcel(s.vide) }))).getColumn("vide").numFmt = "dd/mm/yyyy";
    await telechargerClasseur(cl, NOM_APPLI);
    return true;
  } catch (e) { console.error(e); toast("Export impossible : " + e.message); return false; }
}

function valeurCellule(v) {
  if (v == null) return "";
  if (v instanceof Date) return `${v.getUTCFullYear()}-${pad(v.getUTCMonth() + 1)}-${pad(v.getUTCDate())}`;
  if (typeof v === "object") return v.hyperlink || v.text || (v.richText ? v.richText.map(r => r.text).join("") : "") || (v.result != null ? String(v.result) : "");
  return String(v).trim();
}
const dateTexte = t => { if (/^\d{4}-\d{2}-\d{2}$/.test(t)) return t; const m = String(t).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/); return m ? `${m[3]}-${pad(m[2])}-${pad(m[1])}` : ""; };
function lignesDe(cl, nom) {
  const ws = cl.worksheets.find(w => simple(w.name) === simple(nom));
  if (!ws) return null;
  const entetes = [];
  ws.getRow(1).eachCell((c, i) => { entetes[i] = simple(String(c.text).trim()); });
  const lignes = [];
  ws.eachRow((rang, n) => {
    if (n === 1) return;
    const o = {};
    entetes.forEach((h, i) => { if (h) o[h] = valeurCellule(rang.getCell(i).value); });
    if (Object.values(o).some(Boolean)) lignes.push(o);
  });
  return lignes;
}
async function importer(fichier) {
  if (!peutEcrire()) return;
  try {
    const cl = await lireClasseur(fichier);
    const g = (o, h) => o[simple(h)] || "";
    const cfg = structuredClone({ tags: C.tags, piles: C.piles, sources: C.sources, sujets: C.sujets });
    (lignesDe(cl, "Tags") || []).forEach(o => {
      const nom = g(o, "Tag").replace(/\//g, "-"); if (!nom) return;
      let t = cfg.tags.find(x => x.nom === nom); if (!t) cfg.tags.push(t = { nom, sous: [] });
      liste(g(o, "Sous-tags")).forEach(s => { if (!t.sous.includes(s)) t.sous.push(s); });
    });
    (lignesDe(cl, "Piles") || []).forEach(o => {
      if (!g(o, "Nom")) return;
      const p = { id: g(o, "Id") || nouvelId(), nom: g(o, "Nom"), icone: g(o, "Icône"), limite: g(o, "Limite"), ligne: simple(g(o, "Ligne obligatoire")) === "oui", fait: simple(g(o, "Bouton Fait")) === "oui" };
      const i = cfg.piles.findIndex(x => x.id === p.id); i >= 0 ? cfg.piles[i] = p : cfg.piles.push(p);
    });
    (lignesDe(cl, "Sources") || []).forEach(o => {
      if (!g(o, "Nom")) return;
      const s = { id: g(o, "Id") || nouvelId(), nom: g(o, "Nom"), icone: g(o, "Icône"), domaines: g(o, "Sites"), rythme: g(o, "Rythme (jours)"), vide: dateTexte(g(o, "Vidé le")) };
      const i = cfg.sources.findIndex(x => x.id === s.id); i >= 0 ? cfg.sources[i] = s : cfg.sources.push(s);
    });
    (lignesDe(cl, "Sujets") || []).forEach(o => {
      if (!g(o, "Nom")) return;
      const s = { id: g(o, "Id") || nouvelId(), nom: g(o, "Nom"), fiche: g(o, "Fiche"), cree: dateTexte(g(o, "Créé le")) };
      const i = cfg.sujets.findIndex(x => x.id === s.id); i >= 0 ? cfg.sujets[i] = s : cfg.sujets.push(s);
    });
    // Noms (pile, source, sujets) → identifiants ; une pile inconnue est créée
    const idPile = nom => {
      const n = simple(nom);
      if (!n || n === "boite") return "boite";
      if (n === "jete" || n === "jetes") return "jete";
      let p = cfg.piles.find(x => simple(x.nom) === n);
      if (!p) cfg.piles.push(p = { id: nouvelId(), nom, icone: "fiches", limite: 0, ligne: false, fait: false });
      return p.id;
    };
    const idSujet = nom => { let s = cfg.sujets.find(x => simple(x.nom) === simple(nom)); if (!s) cfg.sujets.push(s = { id: nouvelId(), nom, fiche: "", cree: aujIso() }); return s.id; };
    const lignes = lignesDe(cl, "Tout") || [];
    const nouveaux = lignes.filter(o => g(o, "Titre") || g(o, "Lien")).map(o => {
      const ancien = E.get(g(o, "Id"));
      return N({
        ...(ancien || {}), id: g(o, "Id") || undefined, titre: g(o, "Titre"), lien: g(o, "Lien"), quoi: g(o, "C'est quoi"), retenu: g(o, "Retenu"), note: g(o, "Note"),
        tags: liste(g(o, "Tags")), sujets: liste(g(o, "Sujets")).map(idSujet), etat: idPile(g(o, "Pile")), fait: dateTexte(g(o, "Fait le")),
        etoiles: g(o, "Intérêt"), favori: simple(g(o, "Favori")) === "oui", avec: g(o, "Avec qui"),
        duree: { rapide: "rapide", long: "long" }[simple(g(o, "Durée"))] || "",
        source: cfg.sources.find(s => simple(s.nom) === simple(g(o, "Source")))?.id || "", type: g(o, "Type"), site: g(o, "Site") || domaine(g(o, "Lien")),
        ajout: dateTexte(g(o, "Ajouté le")), version: g(o, "Version"), versionModif: g(o, "Version modif"), appareil: g(o, "Appareil"),
        via: g(o, "Ajouté par") || "Import Excel", trie: dateTexte(g(o, "Trié le")),
        historique: g(o, "Historique") ? ancien?.historique || [] : []
      });
    });
    sauverConfig(normConfig({ ...C, ...cfg }));
    await enregistrerPlusieurs(nouveaux);
    majPages();
    toast(`${pluriel(nouveaux.length, "élément importé", "éléments importés")}`);
  } catch (e) { console.error(e); toast("Import impossible : " + e.message); }
}

function telechargerTexte(texte, nom, type = "text/plain") {
  const a = document.createElement("a");
  a.href = URL.createObjectURL(new Blob([texte], { type: type + ";charset=utf-8" }));
  a.download = nom; document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 5000);
}
// Export lisible partout (Bloc-notes, Obsidian…) : une section par pile, puis les sujets
function exporterTexte() {
  const bloc = x => [`- **${x.titre || "(sans titre)"}**${x.quoi ? " — " + x.quoi : ""}${x.fait ? " (fait)" : ""}`,
    x.retenu && `  Retenu : ${x.retenu}`, x.note && `  Note : ${x.note.replace(/\n/g, " ")}`, x.lien && `  ${x.lien}`,
    x.tags.length && `  Tags : ${x.tags.join(", ")}`].filter(Boolean).join("\n");
  const sec = (nom, l) => l.length ? `## ${nom} (${l.length})\n\n${l.sort(parAjout).map(bloc).join("\n")}\n` : "";
  const t = [`# Rabbit-hole — ${dateCourte(aujIso())} ${new Date().getFullYear()}\n`,
    sec("Boîte", tous().filter(x => x.etat === "boite")),
    ...C.piles.map(p => sec(p.nom, tous().filter(x => x.etat === p.id))),
    C.sujets.length ? `## Sujets\n\n${C.sujets.map(s => `### ${s.nom}\n\n${s.fiche || "(pas de fiche)"}\n\n${tous().filter(x => x.sujets.includes(s.id) && x.etat !== "jete").map(x => `- ${x.titre}${x.lien ? " — " + x.lien : ""}`).join("\n")}\n`).join("\n")}` : ""
  ].filter(Boolean).join("\n");
  telechargerTexte(t, `${NOM_APPLI}_${aujIso()}.md`, "text/markdown");
}
// Anki : fichier texte « recto <tab> verso » (Fichier › Importer dans Anki)
function exporterAnki() {
  const propre = s => String(s || "").replace(/[\t\r\n]+/g, " ").trim();
  const l = dansPile(segAF);
  const t = "#separator:tab\n#html:false\n" + l.map(x => `${propre(x.titre)}${x.quoi ? " — " + propre(x.quoi) : ""}\t${propre(x.retenu || x.note || x.lien)}`).join("\n");
  telechargerTexte(t, `anki_${aujIso()}.txt`);
}
function copierPile() {
  const t = dansPile(segAF).map(x => `• ${x.titre}${x.retenu ? " — " + x.retenu : x.quoi ? " — " + x.quoi : ""}`).join("\n");
  navigator.clipboard.writeText(t).then(() => toast("Liste copiée"), () => toast("Copie impossible"));
}

// Instagram : fichier « saved_posts » du téléchargement de tes données (JSON ou HTML)
async function importerInsta(fichier) {
  try {
    const texte = await fichier.text(), trouves = [];
    if (/^\s*[\[{]/.test(texte)) {
      const marcher = (o, titre) => {
        if (Array.isArray(o)) return o.forEach(v => marcher(v, titre));
        if (!o || typeof o !== "object") return;
        const t = typeof o.title === "string" && o.title ? o.title : titre;
        if (typeof o.href === "string" && /instagram\.com\/(p|reel|reels|tv)\//.test(o.href)) trouves.push({ lien: o.href, user: t || "", ts: Number(o.timestamp) || 0 });
        Object.values(o).forEach(v => marcher(v, t));
      };
      marcher(JSON.parse(texte), "");
    } else {
      for (const m of texte.matchAll(/href="(https:\/\/www\.instagram\.com\/(?:p|reel|reels|tv)\/[^"]+)"/g)) trouves.push({ lien: m[1].replace(/&amp;/g, "&"), user: "", ts: 0 });
    }
    const vus = new Set(tous().filter(x => x.lien).map(x => cleLien(x.lien)));
    let deja = 0;
    const nouveaux = [];
    trouves.forEach(({ lien, user, ts }) => {
      const k = cleLien(lien);
      if (vus.has(k)) { deja++; return; }
      vus.add(k);
      const type = devinerType(lien);
      nouveaux.push(N({
        titre: `${type === "Reel" ? "Reel" : "Post"}${user ? " de @" + user : " Instagram"}`, lien, etat: "boite",
        ajout: ts ? isoDe(new Date(ts * 1000)) : aujIso(), version: VERSION, appareil: APPAREIL, via: "Import Insta",
        source: devinerSource(lien), type, site: domaine(lien)
      }));
    });
    await enregistrerPlusieurs(nouveaux);
    toast(nouveaux.length || deja ? `${pluriel(nouveaux.length, "ajouté")}${deja ? ` · ${deja} déjà là` : ""}` : "Aucun post trouvé dans ce fichier");
  } catch (e) { console.error(e); toast("Fichier illisible : " + e.message); }
}
function choisirFichier(accept, suite) {
  const i = document.createElement("input");
  i.type = "file"; i.accept = accept; i.hidden = true;
  i.addEventListener("change", () => { const f = i.files[0]; i.remove(); if (f) suite(f); });
  document.body.appendChild(i); i.click();
}

// ---------- 9. Clics ----------
document.addEventListener("click", e => {
  const c = e.target.closest("[data-a], [data-onglet]");
  if (!c || !c.closest(".menu")) { if (!c || c.dataset.a !== "menu") fermerMenu(); }
  if (!c || c.disabled) return;
  const d = c.dataset, a = d.a, x = E.get(d.id || couche?.id);

  if (d.onglet) {
    if (d.onglet !== onglet) { onglet = d.onglet; changerReglage("onglet", onglet); scrollTo(0, 0); }
    return dessiner();
  }
  switch (a) {
    // Général
    case "fermer": return depiler();
    case "reglages": return ouvrirPageNommee("reglages");
    case "page": return ouvrirPageNommee(d.p);
    case "fiche": {   // réglage « Toucher un lien : Ouvre » : le lien s'ouvre directement
      const x = E.get(d.id);
      if (R.toucher === "lien" && x?.lien) return void open(x.lien, "_blank", "noopener");
      return ouvrirFiche(d.id);
    }
    case "sujet": return ouvrirSujet(d.id);
    case "trier": return ouvrirTri();
    case "hasard": hasardId = null; return dessiner();
    case "pile":
      if (d.id === "sujets") { onglet = "biblio"; B.seg = "sujets"; }
      else if (PILE(d.id)?.fait) { onglet = "afaire"; segAF = d.id; }
      else { onglet = "biblio"; B.seg = d.id; }
      changerReglage("onglet", onglet); scrollTo(0, 0); return dessiner();
    case "source": {
      const s = C.sources[+d.i];
      return ouvrirPop(`<div class="pop-tete"><h2>${esc(s.nom)}</h2>${btnFermer()}</div>
        <div class="pop-c"><p class="aide">Vidé ${ilYa(s.vide)}. À vider tous les ${s.rythme} jours : ouvre tes enregistrés ${esc(s.nom)} et ajoute ici ce qui vaut le coup.</p></div>
        <div class="bas"><button class="btn" data-a="fermer">Plus tard</button><button class="btn plein" data-a="source-vide" data-i="${d.i}">Vidé aujourd'hui</button></div>`, { type: "source" });
    }
    case "source-vide": {
      const sources = structuredClone(C.sources); sources[+d.i].vide = aujIso();
      sauverConfig({ sources }); dessiner(); majPages();
      if (couche?.type === "source") depiler();
      return toast(`${sources[+d.i].nom} : vidé`);
    }

    // À faire
    case "segAF": segAF = d.id; return dessiner();
    case "fait": if (x) changerAvecAnnuler(x, "fait", "Fait : archivé"); return;
    case "copier-pile": return copierPile();
    case "anki": return exporterAnki();

    // Bibliothèque
    case "segBib": B.seg = d.id; B.cat = ""; B.choix = null; return dessiner();
    case "bibVue": changerReglage("bibVue", d.id); B.cat = ""; return dessiner();
    case "bibCat": B.cat = d.id; dessiner(); return scrollTo(0, 0);
    case "section": B.ouverts.has(d.id) ? B.ouverts.delete(d.id) : B.ouverts.add(d.id); return dessiner();
    case "filtres": B.voirFiltres = !B.voirFiltres; return dessiner();
    case "filtres-effacer": B.filtres = {}; return dessiner();
    case "colonnes": return ouvrirPageNommee("colonnes");
    case "jetes": B.voirJetes = !B.voirJetes; if (!B.voirJetes && B.seg === "jetes") B.seg = "tout"; return dessiner();
    case "col": B.sens = B.col === d.id ? -B.sens : ["ajout", "trie", "fait", "modifie", "etoiles", "favori", "version"].includes(d.id) ? -1 : 1; B.col = d.id; return dessiner();
    case "choisir": B.choix = B.choix ? null : new Set(); return dessiner();
    case "choix": B.choix.has(d.id) ? B.choix.delete(d.id) : B.choix.add(d.id); return dessiner();
    case "choix-tout": { const l = baseBiblio(); B.choix = B.choix.size === l.length ? new Set() : new Set(l.map(y => y.id)); return dessiner(); }
    case "choix-deplacer": return ouvrirRanger([...B.choix]);
    case "choix-tag": return ouvrirTagMasse();
    case "tag-masse-ok": {
      const l = [...B.choix].map(id => E.get(id)).filter(Boolean), avants = l.map(y => structuredClone(y));
      l.forEach(y => { y.tags = [...new Set([...y.tags, ...brouillon.tags])]; });
      enregistrerPlusieurs(l); depiler();
      return toast(`Tags ajoutés à ${pluriel(l.length, "élément")}`, "Annuler", () => enregistrerPlusieurs(avants));
    }

    // Fiche
    case "menu":
      if ($("menu")) return fermerMenu();
      return ouvrirMenu([["modifier", "Modifier"], ...(x.etat !== "boite" ? [["remettre", "Remettre dans la boîte"]] : []),
        ...(x.etat !== "jete" ? [["jeter", "Jeter"]] : []), ["supprimer", "Supprimer définitivement", "danger"]]);
    case "modifier": return ouvrirForm(couche.id);
    case "remettre": return changerAvecAnnuler(x, "boite", "Remis dans la boîte");
    case "jeter": if (R.confirmerJeter && !confirm("Jeter cet élément ?")) return; return changerAvecAnnuler(x, "jete", "Jeté");
    case "recuperer": return changerAvecAnnuler(x, "boite", "Remis dans la boîte");
    case "supprimer": { const avant = structuredClone(x); depiler(); supprimerEl(x.id); return toast("Élément supprimé", "Annuler", () => enregistrer(avant)); }
    case "etoiles": x.etoiles = x.etoiles === +d.n ? +d.n - 1 : +d.n; enregistrer(x); return rafraichirFiche();
    case "favori": x.favori = !x.favori; enregistrer(x); return rafraichirFiche();
    case "rappel": return x && rappel(x);
    case "ranger": return ouvrirRanger([x.id]);
    case "ranger-vers": return rangerVers(d.id);
    case "ranger-tags": { const p = $("pop").querySelector("[data-picker=tags]"); p.hidden = !p.hidden; return; }

    // Formulaire
    case "enregistrer": return validerForm();
    case "seg": {
      const nom = c.parentElement.dataset.seg, v = d.val;
      brouillon[nom] = nom === "duree" ? v : nom === "favori" ? v === "1" : +v;
      c.parentElement.querySelectorAll("button").forEach(b => b.setAttribute("aria-pressed", b === c));
      return;
    }
    case "tag-racine": brouillon.tagOuvert = brouillon.tagOuvert === d.v ? "" : d.v; return majPickers();
    case "tag-basculer": {
      const t = d.v, r = racine(t);
      if (brouillon.tags.includes(t)) brouillon.tags = brouillon.tags.filter(y => y !== t);
      else brouillon.tags = [...brouillon.tags.filter(y => !(t.includes("/") && y === r) && !(!t.includes("/") && racine(y) === r)), t];
      return majPickers();
    }
    case "tag-retirer": brouillon.tags = brouillon.tags.filter(y => y !== d.v); return majPickers();
    case "sujet-basculer": brouillon.sujets = brouillon.sujets.includes(d.v) ? brouillon.sujets.filter(y => y !== d.v) : [...brouillon.sujets, d.v]; return majPickers();
    case "sujet-creer": { const s = creerSujet($("f-nouveau-sujet").value); if (s && !brouillon.sujets.includes(s.id)) brouillon.sujets.push(s.id); return majPickers(); }

    // Ajout
    case "ajouter-quand-meme": { const f = actionDoublon; actionDoublon = null; depiler(); return f && setTimeout(f, 30); }
    case "quoi-ok": validerQuoi(); return depiler();
    case "quoi-plus": { const y = validerQuoi(); return y && ouvrirForm(y.id); }

    // Sujets
    case "menu-sujet":
      if ($("menu")) return fermerMenu();
      return ouvrirMenu([["sujet-modifier", "Modifier"], ["sujet-suppr", "Supprimer le sujet", "danger"]]);
    case "sujet-modifier": return ouvrirSujet(couche.id, true);
    case "sujet-enregistrer": {
      const nom = $("s-nom").value.trim(); if (!nom) return toast("Il faut un nom");
      sauverConfig({ sujets: C.sujets.map(s => s.id === couche.id ? { ...s, nom, fiche: $("s-fiche").value.trim() } : s) });
      dessiner(); return ouvrirSujet(couche.id);
    }
    case "sujet-suppr": {
      const s = SUJET(couche.id), avantS = structuredClone(C.sujets), l = tous().filter(y => y.sujets.includes(s.id)), avants = l.map(y => structuredClone(y));
      l.forEach(y => { y.sujets = y.sujets.filter(z => z !== s.id); });
      depiler(); sauverConfig({ sujets: C.sujets.filter(z => z.id !== s.id) }); if (l.length) enregistrerPlusieurs(l); else dessiner();
      return toast("Sujet supprimé", "Annuler", () => { sauverConfig({ sujets: avantS }); if (avants.length) enregistrerPlusieurs(avants); else dessiner(); });
    }

    // Tri
    case "tri-jeter": { const carte = $("tri")?.querySelector(".carte:not(.dessous)"); return R.modeTri === "cartes" && carte ? envoyer(carte, -1, d.id) : jeterTri(d.id); }
    case "tri-garder": { const carte = $("tri")?.querySelector(".carte:not(.dessous)"); return R.modeTri === "cartes" && carte ? envoyer(carte, 1, d.id) : ouvrirRanger([d.id], { depuisTri: true }); }
    case "tri-modifier": return ouvrirForm(d.id);
    case "annuler-tri": return annulerTri();
    case "mode-tri": changerReglage("modeTri", R.modeTri === "cartes" ? "liste" : "cartes"); return rendreTri();

    case "bloc": changerReglage("blocs", R.blocs.map(b => b.id === d.k ? { ...b, on: !b.on } : b)); majPages(); return dessiner();
    case "colonne": changerReglage("colonnes", R.colonnes.includes(d.k) ? R.colonnes.filter(k => k !== d.k) : [...R.colonnes, d.k]); majPages(); return dessiner();
    case "pile-icone": { const piles = structuredClone(C.piles), p = piles.find(q => q.id === d.id); p.icone = ICONES_PILE[(ICONES_PILE.indexOf(p.icone) + 1) % ICONES_PILE.length]; sauverConfig({ piles }); majPages(); return dessiner(); }
    case "pile-bascule": { const piles = structuredClone(C.piles), p = piles.find(q => q.id === d.id); p[d.k] = !p[d.k]; sauverConfig({ piles }); majPages(); return dessiner(); }
    case "pile-suppr": return supprimerPile(d.id);
    case "tag-suppr": return retirerTag(+d.i);
    case "sous-suppr": return retirerTag(+d.i, +d.j);
    case "source-icone": { const sources = structuredClone(C.sources), s = sources[+d.i]; s.icone = ICONES_SOURCE[(ICONES_SOURCE.indexOf(s.icone) + 1) % ICONES_SOURCE.length]; sauverConfig({ sources }); majPages(); return dessiner(); }
    case "source-suppr": {
      const avant = structuredClone(C.sources);
      sauverConfig({ sources: C.sources.filter((s, i) => i !== +d.i) }); majPages(); dessiner();
      return toast("Source supprimée", "Annuler", () => { sauverConfig({ sources: avant }); majPages(); dessiner(); });
    }
  }
});

// Ajouts (formulaires)
document.addEventListener("submit", e => {
  e.preventDefault();
  const f = e.target, champ = f.querySelector("input, textarea"), v = champ ? champ.value.trim() : "";
  if (f.id === "form-ajout") { if (!v) return; champ.value = ""; ajusterChamp(champ); return ajouterTexte(v); }
  if (!v) return;
  if (f.id === "form-sujet") { creerSujet(v); return dessiner(); }
  const k = f.dataset.form;
  if (k && !peutEcrire()) return;
  if (k === "pile") sauverConfig({ piles: [...C.piles, { id: nouvelId(), nom: v, icone: "fiches", limite: 0, ligne: false, fait: false }] });
  if (k === "tag") { const nom = v.replace(/\//g, "-"); if (C.tags.some(t => t.nom === nom)) return toast("Ce tag existe déjà"); sauverConfig({ tags: [...C.tags, { nom, sous: [] }] }); }
  if (k === "sous") { const tags = structuredClone(C.tags), t = tags[+f.dataset.i], s = v.replace(/\//g, "-"); if (!t.sous.includes(s)) t.sous.push(s); sauverConfig({ tags }); }
  if (k === "source") sauverConfig({ sources: [...C.sources, { id: nouvelId(), nom: v, icone: "lien", domaines: "", rythme: 14, vide: aujIso() }] });
  champ.value = "";
  majPages(); dessiner();
  f.querySelector("input")?.focus();
});
// Entrée = ajouter (Maj + Entrée = nouvelle ligne)
document.addEventListener("keydown", e => {
  if (e.target.id === "champ-ajout" && e.key === "Enter" && !e.shiftKey) { e.preventDefault(); e.target.form.requestSubmit(); return; }
  if (e.key === "Escape" && pileRetour.length) { e.preventDefault(); depiler(); return; }
  if ((e.ctrlKey || e.metaKey) && e.key === "Enter" && couche?.type === "form") return validerForm();
  if (e.key === "Enter" && couche?.type === "quoi" && e.target.tagName === "INPUT") { e.preventDefault(); validerQuoi(); depiler(); }
});
document.addEventListener("input", e => {
  const t = e.target;
  if (t.id === "champ-ajout") ajusterChamp(t);
  if (t.id === "rech") { B.rech = t.value; dessiner(); }
});
document.addEventListener("change", e => {
  const t = e.target, d = t.dataset;
  if (d.filtre) { B.filtres[d.filtre] = t.value; return dessiner(); }
  if (d.dateAjout) { const x = E.get(d.dateAjout); if (x && isoOk(t.value)) { x.ajout = t.value; enregistrer(x); } return; }
  if (d.pile) {
    const piles = structuredClone(C.piles), p = piles.find(q => q.id === d.pile);
    if (d.k === "nom") { if (!t.value.trim()) return majPages(); p.nom = t.value.trim(); } else p.limite = Math.max(0, Math.round(Number(t.value) || 0));
    sauverConfig({ piles }); return dessiner();
  }
  if (d.tag !== undefined) return renommerTag(+d.tag, t.value);
  if (d.source !== undefined) {
    const sources = structuredClone(C.sources), s = sources[+d.source];
    if (d.k === "rythme") s.rythme = Math.max(0, Math.round(Number(t.value) || 0));
    else if (d.k === "vide") { if (!isoOk(t.value)) return majPages(); s.vide = t.value; }
    else if (d.k === "nom" && !t.value.trim()) return majPages();
    else s[d.k] = t.value.trim();
    sauverConfig({ sources }); return dessiner();
  }
});
$("voile").addEventListener("click", e => { if (e.target === $("voile")) depiler(); });
$("btn-connexion").addEventListener("click", seConnecter);

// Pop-up et clavier : le voile suit la partie visible de l'écran
function majVue() {
  const r = document.documentElement.style, v = window.visualViewport;
  if (v) { r.setProperty("--vv-haut", v.offsetTop + "px"); r.setProperty("--vv-h", v.height + "px"); }
  r.setProperty("--h-ecran", innerHeight + "px");
}
window.visualViewport?.addEventListener("resize", majVue);
window.visualViewport?.addEventListener("scroll", majVue);
addEventListener("resize", majVue);
majVue();
// Le jour change pendant que l'appli reste ouverte : on recalcule « il y a X j » et les sources à vider
document.addEventListener("visibilitychange", () => { if (document.visibilityState === "visible") dessiner(); });

// ---------- Démarrage ----------
if ("serviceWorker" in navigator && location.protocol === "https:") {
  navigator.serviceWorker.register("sw.js", { updateViaCache: "none" }).then(reg => {
    document.addEventListener("visibilitychange", () => { if (document.visibilityState === "visible") reg.update().catch(() => {}); });
  }).catch(() => {});
  const avaitUneVersion = !!navigator.serviceWorker.controller;
  let dejaRecharge = false;
  navigator.serviceWorker.addEventListener("controllerchange", () => {
    if (!avaitUneVersion || dejaRecharge) return;
    dejaRecharge = true;
    // Pas de rechargement pendant une saisie ou un tri : on attend que tout soit fermé
    if (pileRetour.length) rechargerApres = true; else location.reload();
  });
}

lirePartage();
if (MODE_DEMO) demarrerDemo(); else demarrerFirebase();
