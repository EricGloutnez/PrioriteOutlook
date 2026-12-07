/*
 * tag.js — Logique de la balise de priorité dans l'objet du courriel.
 *
 * Format (au début de l'objet, après RE:, TR:, etc.) :
 *   🟠 P1 - Objet
 *   🟠 P1 - GP 12345 - Objet               projet Grands Projets
 *   🔴 URGENT - R 20871 - Objet            projet Résidentiel
 *   🟡 P2 - 12345 - Objet                  numéro sans type (R ou GP facultatif)
 *   🔒 CONFIDENTIEL 🟠 P1 - GP 12345 - Objet
 *   🔒 CONFIDENTIEL - Objet                confidentiel seul
 *
 * Niveaux : URGENT, P1, P2, P3, INFO. Confidentiel est un état, qui
 * s'ajoute (ou non) au niveau.
 *
 * Détection (balise tapée à la main ou écrite par le panneau) :
 *  - au début de l'objet, après RE:, RE :, TR:, TR :, FW:, etc. ;
 *  - majuscules ou minuscules, avec ou sans pastille et cadenas ;
 *  - séparateur après le niveau, après CONFIDENTIEL seul et après le
 *    numéro de projet : tiret court, long ou cadratin (- – —) ou
 *    deux-points (:), avec ou sans espaces : « P3-Objet », « P3 - Objet »,
 *    « P3:Objet », « P3 : Objet », « P3 – Objet » ;
 *  - projet : « GP 12345 », « GP12345 », « R 12345 » ou « 12345 ».
 * Aucune exception : « Info-lettre » ou « P1-Fall Cottage » sont lus
 * comme des priorités.
 *
 * Un objet où une priorité est détectée n'est jamais réécrit
 * automatiquement : seule une action dans le panneau (appliquer) écrit
 * la forme complète, identique pour tous.
 *
 * IMPORTANT : launchevent.js contient une copie de cette logique, parce
 * que l'Outlook classique exécute les événements dans un environnement
 * JavaScript seul. Les tests (tests/tag.test.js) vérifient que les deux
 * copies donnent les mêmes résultats.
 */
(function (global) {
  "use strict";

  var NIVEAUX = ["URGENT", "P1", "P2", "P3", "INFO"];
  var TYPES = { R: "Résidentiel", GP: "Grands Projets" };
  var PASTILLES = {
    URGENT: "🔴", // 🔴
    P1: "🟠",     // 🟠
    P2: "🟡",     // 🟡
    P3: "🟢",     // 🟢
    INFO: "🔵"    // 🔵
  };
  var CADENAS = "🔒"; // 🔒

  // Préfixes de réponse et de transfert placés avant la balise.
  var REGEX_PREFIXES = /^(?:\s*(?:RE|TR|FW|FWD|RÉF|REF)\s*:\s*)+/i;

  // Séparateur : tiret court, long ou cadratin, ou deux-points, avec ou
  // sans espaces autour.
  var SEP = "\\s*[\\-\\u2013\\u2014:]\\s*";

  // Balise au début de l'objet (après les préfixes).
  // 1 : CONFIDENTIEL (avec niveau)   2 : niveau
  // 3 : CONFIDENTIEL (seul)          4 : GP ou R   5 : numéro
  var REGEX_BALISE = new RegExp(
    "^(?:\\uD83D\\uDD12\\uFE0F?\\s*)?" +
    "(?:" +
      "(?:(CONFIDENTIEL)[\\s\\-\\u2013\\u2014:]*)?" +
      "(?:(?:\\uD83D\\uDD34|\\uD83D\\uDFE0|\\uD83D\\uDFE1|\\uD83D\\uDFE2|\\uD83D\\uDD35|\\uD83D\\uDFE3)\\uFE0F?\\s*)?" +
      "(URGENT|P1|P2|P3|INFO)" +
    "|" +
      "(CONFIDENTIEL)" +
    ")" +
    SEP +
    "(?:(?:(GP|R)\\s*)?(\\d+)" + SEP + ")?",
    "i"
  );

  /**
   * Lit la balise présente au début de l'objet.
   * @returns {{confidentiel:boolean, niveau:string|null, type:string|null,
   *            numero:string|null, debut:number, fin:number} | null}
   *   debut/fin : position de la balise dans l'objet (fin inclut l'espace qui suit).
   */
  function lire(objet) {
    objet = objet || "";
    var prefixes = (REGEX_PREFIXES.exec(objet) || [""])[0];
    var m = REGEX_BALISE.exec(objet.slice(prefixes.length));
    if (!m) return null;
    return {
      confidentiel: !!(m[1] || m[3]),
      niveau: m[2] ? m[2].toUpperCase() : null,
      type: m[4] ? m[4].toUpperCase() : null,
      numero: m[5] || null,
      debut: prefixes.length,
      fin: prefixes.length + m[0].length
    };
  }

  /**
   * Construit la balise complète, sans le reste de l'objet.
   * Ex. « 🔒 CONFIDENTIEL 🟠 P1 - GP 12345 - »
   * @param {{confidentiel?:boolean, niveau?:string|null, type?:string|null, numero?:string|null}} etat
   * @returns {string} chaîne vide si ni niveau ni confidentiel
   */
  function construire(etat) {
    etat = etat || {};
    var niveau = etat.niveau ? String(etat.niveau).toUpperCase() : null;
    var numero = etat.numero ? String(etat.numero) : null;
    var type = etat.type ? String(etat.type).toUpperCase() : null;

    if (niveau && NIVEAUX.indexOf(niveau) === -1) throw new Error("Niveau inconnu : " + niveau);
    if (!niveau && !etat.confidentiel) return "";
    if (numero) {
      if (!/^\d+$/.test(numero)) throw new Error("Le numéro de projet contient des chiffres seulement.");
      if (type && !TYPES[type]) throw new Error("Type de projet inconnu : " + type);
    }

    var parties = [];
    if (etat.confidentiel) parties.push(CADENAS + " CONFIDENTIEL");
    if (niveau) parties.push(PASTILLES[niveau] + " " + niveau);
    var balise = parties.join(" ") + " -";
    if (numero) balise += " " + (type ? type + " " : "") + numero + " -";
    return balise;
  }

  /** Texte de la balise sans pastille ni cadenas (pour la bannière). */
  function texte(etat) {
    var t = [];
    if (etat.confidentiel) t.push("CONFIDENTIEL");
    if (etat.niveau) t.push(etat.niveau);
    var s = t.join(" ");
    if (etat.numero) s += " - " + (etat.type ? etat.type + " " : "") + etat.numero;
    return s;
  }

  /** Assemble préfixes + balise + reste de l'objet. */
  function assembler(prefixes, balise, reste) {
    reste = (reste || "").replace(/^\s+/, "");
    var debut = prefixes ? prefixes.replace(/\s*$/, " ") : "";
    if (!balise) return debut + reste;
    return debut + balise + (reste ? " " + reste : "");
  }

  /**
   * Applique l'état à l'objet : remplace la balise existante, sinon
   * l'ajoute au début (après les préfixes). Sans niveau ni confidentiel,
   * la balise est retirée.
   */
  function appliquer(objet, etat) {
    objet = objet || "";
    var balise = construire(etat);
    var existante = lire(objet);
    var prefixes = (REGEX_PREFIXES.exec(objet) || [""])[0];
    var reste = existante ? objet.slice(existante.fin) : objet.slice(prefixes.length);
    return assembler(prefixes, balise, reste);
  }

  /** Retire la balise (pastille et cadenas compris). */
  function retirer(objet) {
    return appliquer(objet, {});
  }

  global.PrioriteTag = {
    NIVEAUX: NIVEAUX,
    TYPES: TYPES,
    PASTILLES: PASTILLES,
    CADENAS: CADENAS,
    lire: lire,
    construire: construire,
    texte: texte,
    appliquer: appliquer,
    retirer: retirer
  };
})(typeof window !== "undefined" ? window : this);
