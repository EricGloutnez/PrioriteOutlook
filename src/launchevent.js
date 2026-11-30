/*
 * launchevent.js — Activation par événement du complément « Priorité Bonneville ».
 *
 *  - OnNewMessageCompose : affiche une bannière en haut du courriel :
 *    « Aucune priorité choisie… » avec « Choisir la priorité », ou, si
 *    l'objet a déjà une balise (réponse, transfert, balise tapée à la
 *    main), « Priorité : P1 - GP 12345 » avec « Modifier ».
 *  - OnMessageSend (Smart Alerts, mode PromptUser) :
 *      · balise présente (même tapée à la main) : elle est complétée et
 *        normalisée en silence (pastille, cadenas, majuscules, espaces),
 *        puis le courriel part, sans rien demander ;
 *      · aucune balise : rappel « Aucune priorité choisie… », avec le
 *        choix d'en choisir une ou d'envoyer quand même.
 *    L'envoi n'est jamais bloqué.
 *
 * Règles de sécurité :
 *  - chaque gestionnaire appelle event.completed() dans TOUS les cas, y
 *    compris en cas d'erreur (try/catch) et après un délai maximal ;
 *  - la page appelle toujours Office.onReady (voir la fin du fichier).
 *  Sans l'un ou l'autre, Outlook affiche « … prend plus de temps que
 *  prévu » au moment de l'envoi.
 *
 * Le paramètre « Bannière et rappel à l'envoi » (roamingSettings, clé
 * banniereActive) désactive la bannière et le rappel ; la normalisation
 * d'une balise existante, elle, s'applique toujours.
 *
 * IMPORTANT : dans l'Outlook classique, ce fichier est exécuté seul (sans
 * page HTML). Il ne peut donc pas charger tag.js : la section « Copie de
 * tag.js » ci-dessous en est une copie exacte. Après toute modification
 * de tag.js, recopier son contenu ici ; les tests le vérifient.
 */

/* global Office */

var PRIORITE_ID_NOTIFICATION = "prioriteBonneville";
var PRIORITE_ID_BOUTON = "msgComposeOpenPaneButton";
var PRIORITE_DELAI_MAX_MS = 4000;

// ---------- Copie de tag.js (début) ----------
var PRIORITE_LOGIQUE = {};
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

  // Balise au début de l'objet (après les préfixes).
  // 1 : CONFIDENTIEL   2 : niveau   3 : GP ou R   4 : numéro
  var REGEX_BALISE = new RegExp(
    "^(?:\\uD83D\\uDD12\\uFE0F?\\s*)?" +
    "(?:(CONFIDENTIEL)\\s*)?" +
    "(?:(?:\\uD83D\\uDD34|\\uD83D\\uDFE0|\\uD83D\\uDFE1|\\uD83D\\uDFE2|\\uD83D\\uDD35|\\uD83D\\uDFE3)\\uFE0F?\\s*)?" +
    "(URGENT|P1|P2|P3|INFO)?" +
    "\\s+-(?:\\s+|$)" +
    "(?:(?:(GP|R)\\s*)?(\\d+)\\s+-(?:\\s+|$))?",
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
    if (!m || (!m[1] && !m[2])) return null;
    return {
      confidentiel: !!m[1],
      niveau: m[2] ? m[2].toUpperCase() : null,
      type: m[3] ? m[3].toUpperCase() : null,
      numero: m[4] || null,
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

  /**
   * Réécrit une balise tapée à la main sous sa forme complète.
   * Retourne l'objet inchangé s'il n'a pas de balise.
   */
  function normaliser(objet) {
    var b = lire(objet);
    if (!b) return objet || "";
    return appliquer(objet, b);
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
    retirer: retirer,
    normaliser: normaliser
  };
})(PRIORITE_LOGIQUE);
// ---------- Copie de tag.js (fin) ----------

function prioriteLire(objet) { return PRIORITE_LOGIQUE.PrioriteTag.lire(objet); }
function prioriteNormaliser(objet) { return PRIORITE_LOGIQUE.PrioriteTag.normaliser(objet); }
function prioriteTexte(balise) { return PRIORITE_LOGIQUE.PrioriteTag.texte(balise); }

/**
 * Enveloppe event.completed pour qu'il ne soit appelé qu'une seule fois,
 * et automatiquement après PRIORITE_DELAI_MAX_MS si rien ne l'a fait.
 */
function prioriteTerminaison(event, optionsParDefaut) {
  var fait = false;
  function terminer(options) {
    if (fait) return;
    fait = true;
    clearTimeout(minuterie);
    try {
      if (options) { event.completed(options); } else { event.completed(); }
    } catch (e) {
      // Dernier recours : terminer sans options.
      try { event.completed(); } catch (e2) { /* rien d'autre à faire */ }
    }
  }
  var minuterie = setTimeout(function () { terminer(optionsParDefaut); }, PRIORITE_DELAI_MAX_MS);
  return terminer;
}

/** Lit un paramètre de l'utilisateur, avec une valeur par défaut. */
function prioriteParametre(nom, defaut) {
  try {
    var valeur = Office.context.roamingSettings.get(nom);
    return valeur === undefined || valeur === null ? defaut : valeur;
  } catch (e) {
    return defaut;
  }
}

function prioriteBanniereActive() {
  return prioriteParametre("banniereActive", true) !== false;
}

/** Affiche la bannière ; se rabat sur un message simple si l'action n'est pas prise en charge. */
function prioriteAfficherBanniere(texteBalise, terminer) {
  var item = Office.context.mailbox.item;
  var message = texteBalise
    ? "Priorité : " + texteBalise
    : "Aucune priorité choisie pour ce courriel";
  var action = texteBalise ? "Modifier" : "Choisir la priorité";

  var avecAction = {
    type: Office.MailboxEnums.ItemNotificationMessageType.InsightMessage,
    message: message,
    icon: "Icon.16",
    actions: [{
      actionText: action,
      actionType: Office.MailboxEnums.ActionType.ShowTaskPane,
      commandId: PRIORITE_ID_BOUTON,
      contextData: "{}"
    }]
  };

  try {
    item.notificationMessages.replaceAsync(PRIORITE_ID_NOTIFICATION, avecAction, function (r) {
      if (r.status === Office.AsyncResultStatus.Succeeded) {
        terminer();
        return;
      }
      // Repli : message d'information sans bouton (le ruban reste disponible).
      try {
        item.notificationMessages.replaceAsync(PRIORITE_ID_NOTIFICATION, {
          type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
          message: message + " (bouton Priorité du ruban)",
          icon: "Icon.16",
          persistent: true
        }, function () { terminer(); });
      } catch (e) {
        terminer();
      }
    });
  } catch (e) {
    terminer();
  }
}

/** Événement : création d'un nouveau message, d'une réponse ou d'un transfert. */
function onNewMessageComposeHandler(event) {
  var terminer = prioriteTerminaison(event, null);
  try {
    if (!prioriteBanniereActive()) {
      terminer();
      return;
    }
    Office.context.mailbox.item.subject.getAsync(function (r) {
      try {
        var objet = r.status === Office.AsyncResultStatus.Succeeded ? r.value : "";
        var balise = prioriteLire(objet || "");
        prioriteAfficherBanniere(balise ? prioriteTexte(balise) : null, terminer);
      } catch (e) {
        terminer();
      }
    });
  } catch (e) {
    terminer();
  }
}

/** Événement : envoi du message (Smart Alerts). */
function onMessageSendHandler(event) {
  // En cas de doute (erreur, délai dépassé), l'envoi est toujours permis.
  var terminer = prioriteTerminaison(event, { allowEvent: true });
  try {
    var item = Office.context.mailbox.item;
    item.subject.getAsync(function (r) {
      try {
        if (r.status !== Office.AsyncResultStatus.Succeeded) {
          terminer({ allowEvent: true });
          return;
        }
        var objet = r.value || "";

        // Balise présente : la compléter en silence, puis laisser partir.
        if (prioriteLire(objet)) {
          var normalise = prioriteNormaliser(objet);
          if (normalise === objet) {
            terminer({ allowEvent: true });
            return;
          }
          item.subject.setAsync(normalise, function () {
            terminer({ allowEvent: true });
          });
          return;
        }

        // Aucune balise : rappel, sauf si l'utilisateur l'a désactivé.
        if (!prioriteBanniereActive()) {
          terminer({ allowEvent: true });
          return;
        }
        var options = {
          allowEvent: false,
          errorMessage: "Aucune priorité choisie pour ce courriel. Vous pouvez en choisir une ou envoyer quand même."
        };
        // Bouton « Choisir la priorité » qui ouvre le panneau (Mailbox 1.14).
        // Le mode PromptUser est déjà fixé dans le manifeste : pas de sendModeOverride.
        if (Office.context.requirements.isSetSupported("Mailbox", "1.14")) {
          options.cancelLabel = "Choisir la priorité";
          options.commandId = PRIORITE_ID_BOUTON;
        }
        terminer(options);
      } catch (e) {
        terminer({ allowEvent: true });
      }
    });
  } catch (e) {
    terminer({ allowEvent: true });
  }
}

// Association des gestionnaires aux noms déclarés dans le manifeste.
var prioriteAssocie = false;
function prioriteAssocier() {
  if (prioriteAssocie) return;
  if (typeof Office === "undefined" || !Office.actions || !Office.actions.associate) return;
  Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
  Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
  prioriteAssocie = true;
}
prioriteAssocier();

// Poignée de main avec Outlook : la page doit signaler qu'elle est prête
// avec Office.onReady. Sans cet appel, Outlook sur le Web et le nouvel
// Outlook chargent la page mais n'appellent jamais les gestionnaires.
// Dans l'Outlook classique (JavaScript seul), Office.onReady peut ne pas
// exister : l'association immédiate suffit.
if (typeof Office !== "undefined" && typeof Office.onReady === "function") {
  Office.onReady(prioriteAssocier);
}
