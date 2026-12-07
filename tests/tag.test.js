/*
 * Tests de tag.js et de sa copie dans launchevent.js
 * Exécuter avec : node tests/tag.test.js
 */
"use strict";
const assert = require("assert");
const fs = require("fs");
const path = require("path");
const vm = require("vm");

global.window = {};
require("../src/tag.js");
const T = window.PrioriteTag;

const ROUGE = "\u{1F534}", ORANGE = "\u{1F7E0}", JAUNE = "\u{1F7E1}", VERT = "\u{1F7E2}", BLEU = "\u{1F535}";
const CADENAS = "\u{1F512}";

let ok = 0;
function test(nom, fn) { fn(); ok++; console.log("ok - " + nom); }

// ---------- Construction ----------
test("niveau seul", () => assert.strictEqual(T.construire({ niveau: "P1" }), ORANGE + " P1 -"));
test("info", () => assert.strictEqual(T.construire({ niveau: "INFO" }), BLEU + " INFO -"));
test("niveau + Grands Projets", () =>
  assert.strictEqual(T.construire({ niveau: "P1", type: "GP", numero: "12345" }), ORANGE + " P1 - GP 12345 -"));
test("urgent + Résidentiel", () =>
  assert.strictEqual(T.construire({ niveau: "URGENT", type: "R", numero: "20871" }), ROUGE + " URGENT - R 20871 -"));
test("confidentiel + niveau + projet", () =>
  assert.strictEqual(T.construire({ confidentiel: true, niveau: "P1", type: "GP", numero: "12345" }),
    CADENAS + " CONFIDENTIEL " + ORANGE + " P1 - GP 12345 -"));
test("confidentiel seul", () => assert.strictEqual(T.construire({ confidentiel: true }), CADENAS + " CONFIDENTIEL -"));
test("rien = chaîne vide", () => assert.strictEqual(T.construire({}), ""));
test("refuser numéro non numérique", () => assert.throws(() => T.construire({ niveau: "P1", type: "GP", numero: "12a" })));
test("numéro sans type", () => assert.strictEqual(T.construire({ niveau: "P2", numero: "123" }), JAUNE + " P2 - 123 -"));
test("confidentiel + numéro sans type", () =>
  assert.strictEqual(T.construire({ confidentiel: true, niveau: "P1", numero: "12345" }), CADENAS + " CONFIDENTIEL " + ORANGE + " P1 - 12345 -"));
test("texte bannière sans type", () => assert.strictEqual(T.texte({ niveau: "P1", numero: "12345" }), "P1 - 12345"));
test("refuser niveau inconnu", () => assert.throws(() => T.construire({ niveau: "P4" })));
test("texte pour la bannière", () =>
  assert.strictEqual(T.texte({ confidentiel: true, niveau: "P1", type: "GP", numero: "12345" }), "CONFIDENTIEL P1 - GP 12345"));

// ---------- Lecture ----------
function lu(objet) {
  const b = T.lire(objet);
  return b && [b.confidentiel, b.niveau, b.type, b.numero];
}
test("lire forme complète", () =>
  assert.deepStrictEqual(lu(CADENAS + " CONFIDENTIEL " + ORANGE + " P1 - GP 12345 - Livraison"), [true, "P1", "GP", "12345"]));
test("lire tapé à la main, minuscules", () => assert.deepStrictEqual(lu("p2 - gp12345 - Horaire"), [false, "P2", "GP", "12345"]));
test("lire confidentiel tapé à la main", () => assert.deepStrictEqual(lu("CONFIDENTIEL P1 - R 20871 - x"), [true, "P1", "R", "20871"]));
test("lire confidentiel seul", () => assert.deepStrictEqual(lu("confidentiel - Dossier"), [true, null, null, null]));
test("lire après RE: TR:", () => assert.deepStrictEqual(lu("RE: TR: " + ROUGE + " URGENT - Fuite"), [false, "URGENT", null, null]));
test("lire info", () => assert.deepStrictEqual(lu("INFO - Réunion"), [false, "INFO", null, null]));
test("lire émoji avec sélecteur de variante", () =>
  assert.deepStrictEqual(lu(CADENAS + "️ CONFIDENTIEL - x"), [true, null, null, null]));
test("ignorer Information", () => assert.strictEqual(T.lire("Information - réunion"), null));
test("ignorer objet ordinaire", () => assert.strictEqual(T.lire("Livraison des armoires"), null));
test("ignorer tiret seul", () => assert.strictEqual(T.lire(" - Livraison"), null));
test("ignorer P10 et INFOS", () => { assert.strictEqual(T.lire("P10 - x"), null); assert.strictEqual(T.lire("INFOS - x"), null); });
test("ignorer niveau sans séparateur", () => assert.strictEqual(T.lire("P3 Objet"), null));
test("ignorer Confidentialité", () => assert.strictEqual(T.lire("Confidentialité - x"), null));
test("lire numéro sans type", () => assert.deepStrictEqual(lu("p1 - 12345 - Livraison"), [false, "P1", null, "12345"]));
test("projet sans séparateur final reste dans l'objet", () => assert.deepStrictEqual(lu("P1 - GP 12345 Livraison"), [false, "P1", null, null]));

// ---------- Variantes de séparateurs (2.1) ----------
const variantes = [
  ["P3-Objet", [false, "P3", null, null]],
  ["P3 -Objet", [false, "P3", null, null]],
  ["P3- Objet", [false, "P3", null, null]],
  ["P3 - Objet", [false, "P3", null, null]],
  ["P3:Objet", [false, "P3", null, null]],
  ["p3 : Objet", [false, "P3", null, null]],
  ["P3 \u2013 Objet", [false, "P3", null, null]],
  ["URGENT\u2014R 5\u2014x", [false, "URGENT", "R", "5"]],
  ["P1-GP12345-Livraison", [false, "P1", "GP", "12345"]],
  ["P1:R 20871:Livraison", [false, "P1", "R", "20871"]],
  ["p2 - 12345: x", [false, "P2", null, "12345"]],
  ["CONFIDENTIEL-P3-x", [true, "P3", null, null]],
  ["confidentiel p1:x", [true, "P1", null, null]],
  ["confidentiel:Dossier", [true, null, null, null]],
  ["CONFIDENTIEL - Dossier", [true, null, null, null]],
  ["Info-lettre de décembre", [false, "INFO", null, null]],
  ["Info : réunion de lundi", [false, "INFO", null, null]],
  ["P1-Fall Cottage Life Show", [false, "P1", null, null]]
];
for (const [objet, attendu] of variantes) {
  test("variante « " + objet + " »", () => assert.deepStrictEqual(lu(objet), attendu));
}
test("reste de l'objet après une variante", () => {
  const o = "RE : TR : p1- gp12345-Livraison";
  assert.strictEqual(o.slice(T.lire(o).fin), "Livraison");
});

// ---------- Application ----------
test("appliquer au début", () =>
  assert.strictEqual(T.appliquer("Livraison", { niveau: "P1", type: "GP", numero: "12345" }), ORANGE + " P1 - GP 12345 - Livraison"));
test("appliquer sur objet vide", () => assert.strictEqual(T.appliquer("", { niveau: "P3" }), VERT + " P3 -"));
test("appliquer après RE:", () => assert.strictEqual(T.appliquer("RE: Livraison", { niveau: "P1" }), "RE: " + ORANGE + " P1 - Livraison"));
test("remplacer une balise existante", () =>
  assert.strictEqual(T.appliquer("RE: " + JAUNE + " P2 - Livraison", { niveau: "URGENT" }), "RE: " + ROUGE + " URGENT - Livraison"));
test("cocher confidentiel", () =>
  assert.strictEqual(T.appliquer(ORANGE + " P1 - Livraison", { confidentiel: true, niveau: "P1" }),
    CADENAS + " CONFIDENTIEL " + ORANGE + " P1 - Livraison"));
test("décocher confidentiel", () =>
  assert.strictEqual(T.appliquer(CADENAS + " CONFIDENTIEL " + ORANGE + " P1 - Livraison", { niveau: "P1" }), ORANGE + " P1 - Livraison"));
test("retirer tout", () => assert.strictEqual(T.retirer("TR: " + CADENAS + " CONFIDENTIEL " + ORANGE + " P1 - GP 1 - Livraison"), "TR: Livraison"));
test("retirer sans balise", () => assert.strictEqual(T.retirer("Bonjour"), "Bonjour"));

// ---------- Le panneau réécrit une variante sous la forme complète ----------
test("cliquer un niveau sur une variante tapée à la main", () =>
  assert.strictEqual(T.appliquer("RE : p1:GP12345-Livraison", { niveau: "P2", type: "GP", numero: "12345" }),
    "RE : " + JAUNE + " P2 - GP 12345 - Livraison"));
test("retirer une variante tapée à la main", () => assert.strictEqual(T.retirer("TR: confidentiel-p3:x"), "TR: x"));
test("l'ancienne fonction normaliser n'existe plus", () => assert.strictEqual(T.normaliser, undefined));

// ---------- Réponses et transferts ----------
test("réponse : balise lue après « RE : » (espace avant les deux-points)", () =>
  assert.deepStrictEqual(lu("RE : " + ORANGE + " P1 - GP 12345 - Livraison"), [false, "P1", "GP", "12345"]));
test("transfert d'une réponse : « TR : RE : »", () =>
  assert.deepStrictEqual(lu("TR : RE : " + CADENAS + " CONFIDENTIEL " + ROUGE + " URGENT - Fuite"), [true, "URGENT", null, null]));
test("réponse en anglais : « Fw: Re: »", () => assert.deepStrictEqual(lu("Fw: Re: p2 - x"), [false, "P2", null, null]));
test("réponse avec variante : « RE: P3- objet »", () => assert.deepStrictEqual(lu("RE: P3- objet"), [false, "P3", null, null]));
test("transfert avec deux-points : « TR : info: x »", () => assert.deepStrictEqual(lu("TR : info: x"), [false, "INFO", null, null]));
test("réponse sans balise : aucune priorité", () => assert.strictEqual(T.lire("RE: Livraison des armoires"), null));
test("changer le niveau dans une réponse garde « RE: »", () =>
  assert.strictEqual(T.appliquer("RE: " + ORANGE + " P1 - GP 12345 - Livraison", { niveau: "URGENT", type: "GP", numero: "12345" }),
    "RE: " + ROUGE + " URGENT - GP 12345 - Livraison"));

// ---------- Copie dans launchevent.js ----------
const ctx = { setTimeout, clearTimeout };
vm.createContext(ctx);
vm.runInContext(fs.readFileSync(path.join(__dirname, "../src/launchevent.js"), "utf8"), ctx);
const cas = [
  "p1 - Livraison", "confidentiel p1 - gp12345 - Livraison", "RE: info - Réunion", "P1-Fall Cottage",
  "Information - x", CADENAS + " CONFIDENTIEL - Dossier", "TR: urgent - r 20871 - Fuite", "Bonjour", "",
  "CONFIDENTIEL " + JAUNE + " p2 - GP 5 - x", "RE : TR : p1 - gp 5 - x", "Fw: Re: Livraison", "p3 - 777 - x",
  "P3-Objet", "p3:Objet", "P3 \u2013 Objet", "confidentiel:Dossier", "CONFIDENTIEL-P3-x", "RE: P3- objet",
  "P10 - x", "Confidentialité - x", "P3 Objet"
];
test("launchevent.js détecte exactement comme tag.js", () => {
  for (const c of cas) assert.deepStrictEqual(JSON.stringify(ctx.prioriteLire(c)), JSON.stringify(T.lire(c)), "cas : " + c);
});
test("launchevent.js ne réécrit plus l'objet", () => assert.strictEqual(typeof ctx.prioriteNormaliser, "undefined"));

console.log(`\n${ok} tests réussis`);
