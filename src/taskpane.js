/*
 * taskpane.js — Panneau latéral du complément « Priorité Bonneville ».
 *
 * Fonctionnement :
 *  - Un clic sur un niveau (Urgent, P1, P2, P3, Info) écrit la balise dans
 *    l'objet tout de suite, puis place le curseur dans le numéro de projet
 *    si la section Projet est visible.
 *  - La case Confidentiel ajoute ou retire « 🔒 CONFIDENTIEL » au début.
 *  - Le numéro de projet s'applique avec Entrée ou en quittant le champ ;
 *    Résidentiel ou Grands Projets est facultatif.
 *  - « Retirer » enlève toute la balise.
 *
 * Paramètres de l'utilisateur (roamingSettings, suivent l'utilisateur
 * d'un poste à l'autre) :
 *   banniereActive  (booléen, défaut true)    bannière + rappel à l'envoi
 *   demanderProjet  (booléen, défaut false)   section Projet toujours visible
 *   typeDefaut      ("", "R" ou "GP", défaut "") type présélectionné
 */

/* global Office, PrioriteTag */
(function () {
  "use strict";

  var ID_NOTIFICATION = "prioriteBonneville";
  var ID_BOUTON = "msgComposeOpenPaneButton";
  var DEFAUTS = { banniereActive: true, demanderProjet: false, typeDefaut: "" };

  var etat = { niveau: null, confidentiel: false, type: null, numero: null };
  var projetVisible = false;
  var $ = function (id) { return document.getElementById(id); };

  // ---------- Paramètres ----------

  function lireParametre(nom) {
    var v = Office.context.roamingSettings.get(nom);
    if (v === undefined || v === null) return DEFAUTS[nom];
    // Ancienne valeur « M » (Multi) : devient Grands Projets.
    if (nom === "typeDefaut" && v === "M") return "GP";
    return v;
  }

  function enregistrerParametre(nom, valeur) {
    Office.context.roamingSettings.set(nom, valeur);
    Office.context.roamingSettings.saveAsync(function (r) {
      $("statutOptions").textContent = r.status === Office.AsyncResultStatus.Succeeded
        ? "Options enregistrées"
        : "Les options n'ont pas pu être enregistrées. Réessayez.";
    });
  }

  // ---------- Affichage ----------

  function majNiveaux() {
    document.querySelectorAll(".niveau").forEach(function (b) {
      b.setAttribute("aria-checked", String(b.dataset.niveau === etat.niveau));
    });
    $("caseConfidentiel").checked = !!etat.confidentiel;
  }

  function majTypes() {
    document.querySelectorAll(".type").forEach(function (b) {
      b.setAttribute("aria-checked", String(b.dataset.type === etat.type));
    });
  }

  function majProjet() {
    $("sectionProjet").hidden = !projetVisible;
    $("lienAjouterProjet").hidden = projetVisible;
    $("numeroProjet").value = etat.numero || "";
    majTypes();
  }

  function effacerMessages() {
    $("erreurNiveau").textContent = "";
    $("erreurProjet").textContent = "";
    $("statut").textContent = "";
  }

  // ---------- Bannière ----------

  function majBanniere() {
    if (lireParametre("banniereActive") === false) return;
    var actif = etat.niveau || etat.confidentiel;
    var item = Office.context.mailbox.item;
    var notif = {
      type: Office.MailboxEnums.ItemNotificationMessageType.InsightMessage,
      message: actif ? "Priorité : " + PrioriteTag.texte(etat) : "Aucune priorité choisie pour ce courriel",
      icon: "Icon.16",
      actions: [{
        actionText: actif ? "Modifier" : "Choisir la priorité",
        actionType: Office.MailboxEnums.ActionType.ShowTaskPane,
        commandId: ID_BOUTON,
        contextData: "{}"
      }]
    };
    item.notificationMessages.replaceAsync(ID_NOTIFICATION, notif, function (r) {
      if (r.status !== Office.AsyncResultStatus.Succeeded) {
        item.notificationMessages.replaceAsync(ID_NOTIFICATION, {
          type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
          message: notif.message,
          icon: "Icon.16",
          persistent: true
        });
      }
    });
  }

  // ---------- Objet du courriel ----------

  function lireObjet(suite) {
    Office.context.mailbox.item.subject.getAsync(function (r) {
      if (r.status !== Office.AsyncResultStatus.Succeeded) {
        $("statut").textContent = "L'objet n'a pas pu être lu. Réessayez.";
        return;
      }
      suite(r.value || "");
    });
  }

  function ecrireObjet(objet, suite) {
    Office.context.mailbox.item.subject.setAsync(objet, function (r) {
      if (r.status !== Office.AsyncResultStatus.Succeeded) {
        $("statut").textContent = "L'objet n'a pas pu être modifié. Réessayez.";
        return;
      }
      if (suite) suite();
    });
  }

  /** Écrit l'état courant dans l'objet. */
  function appliquer(message) {
    try {
      PrioriteTag.construire(etat); // valide l'état avant de toucher à l'objet
    } catch (e) {
      $("erreurProjet").textContent = e.message;
      return;
    }
    lireObjet(function (objet) {
      var nouvel = PrioriteTag.appliquer(objet, etat);
      if (nouvel === objet) return;
      ecrireObjet(nouvel, function () {
        majBanniere();
        $("statut").textContent = message || "Objet mis à jour";
      });
    });
  }

  // ---------- Actions ----------

  function choisirNiveau(niveau) {
    effacerMessages();
    etat.niveau = niveau;
    majNiveaux();
    appliquer();
    if (projetVisible) $("numeroProjet").focus();
  }

  function basculerConfidentiel(coche) {
    effacerMessages();
    etat.confidentiel = coche;
    if (!etat.niveau && !etat.confidentiel) {
      // Plus rien à baliser : retirer la balise.
      retirer();
      return;
    }
    appliquer();
  }

  function choisirType(type) {
    effacerMessages();
    etat.type = etat.type === type ? null : type;
    majTypes();
    if (etat.numero) appliquer();
  }

  /** Applique le numéro saisi (Entrée ou sortie du champ). */
  function validerNumero() {
    $("erreurProjet").textContent = "";
    var numero = $("numeroProjet").value.trim();
    if ((numero || null) === etat.numero) return;
    if (numero && !etat.niveau && !etat.confidentiel) {
      $("erreurProjet").textContent = "Choisissez d'abord un niveau de priorité.";
      return;
    }
    etat.numero = numero || null;
    appliquer();
  }

  function afficherProjet() {
    projetVisible = true;
    if (!etat.type) etat.type = lireParametre("typeDefaut") || null;
    majProjet();
    $("numeroProjet").focus();
  }

  function retirer() {
    effacerMessages();
    lireObjet(function (objet) {
      etat.niveau = null;
      etat.confidentiel = false;
      etat.numero = null;
      etat.type = lireParametre("typeDefaut") || null;
      projetVisible = lireParametre("demanderProjet") === true;
      majNiveaux();
      majProjet();
      if (!PrioriteTag.lire(objet)) return;
      ecrireObjet(PrioriteTag.retirer(objet), function () {
        majBanniere();
        $("statut").textContent = "Balise retirée";
      });
    });
  }

  // ---------- Vues ----------

  function ouvrirOptions() {
    $("paramBanniere").checked = lireParametre("banniereActive") !== false;
    $("paramProjet").checked = lireParametre("demanderProjet") === true;
    var typeDefaut = lireParametre("typeDefaut") || "";
    document.querySelectorAll('input[name="typeDefaut"]').forEach(function (r) {
      r.checked = r.value === typeDefaut;
    });
    $("statutOptions").textContent = "";
    $("vuePrincipale").hidden = true;
    $("vueOptions").hidden = false;
  }

  function fermerOptions() {
    $("vueOptions").hidden = true;
    $("vuePrincipale").hidden = false;
    // Appliquer les nouvelles options, sans masquer un projet déjà saisi.
    if (!etat.numero) {
      projetVisible = lireParametre("demanderProjet") === true;
      etat.type = lireParametre("typeDefaut") || etat.type;
      majProjet();
    }
  }

  // ---------- Initialisation ----------

  function brancher() {
    document.querySelectorAll(".niveau").forEach(function (b) {
      b.addEventListener("click", function () { choisirNiveau(b.dataset.niveau); });
    });
    $("caseConfidentiel").addEventListener("change", function (e) { basculerConfidentiel(e.target.checked); });
    document.querySelectorAll(".type").forEach(function (b) {
      b.addEventListener("click", function () { choisirType(b.dataset.type); });
    });

    $("numeroProjet").addEventListener("input", function (e) {
      var propre = e.target.value.replace(/\D/g, "");
      if (propre !== e.target.value) e.target.value = propre;
      $("erreurProjet").textContent = "";
    });
    $("numeroProjet").addEventListener("keydown", function (e) {
      if (e.key === "Enter") { e.preventDefault(); validerNumero(); }
    });
    $("numeroProjet").addEventListener("change", validerNumero);

    $("lienAjouterProjet").addEventListener("click", afficherProjet);
    $("btnRetirer").addEventListener("click", retirer);
    $("lienOptions").addEventListener("click", ouvrirOptions);
    $("btnRetour").addEventListener("click", fermerOptions);

    $("paramBanniere").addEventListener("change", function (e) {
      enregistrerParametre("banniereActive", e.target.checked);
      if (!e.target.checked) {
        Office.context.mailbox.item.notificationMessages.removeAsync(ID_NOTIFICATION);
      }
    });
    $("paramProjet").addEventListener("change", function (e) {
      enregistrerParametre("demanderProjet", e.target.checked);
    });
    document.querySelectorAll('input[name="typeDefaut"]').forEach(function (r) {
      r.addEventListener("change", function () {
        if (r.checked) enregistrerParametre("typeDefaut", r.value);
      });
    });
  }

  function initialiser() {
    brancher();
    etat.type = lireParametre("typeDefaut") || null;
    projetVisible = lireParametre("demanderProjet") === true;

    lireObjet(function (objet) {
      var balise = PrioriteTag.lire(objet);
      if (balise) {
        etat.niveau = balise.niveau;
        etat.confidentiel = balise.confidentiel;
        if (balise.numero) {
          // Un projet existant est toujours affiché, peu importe l'option.
          etat.type = balise.type;
          etat.numero = balise.numero;
          projetVisible = true;
        }
        // Balise tapée à la main : la compléter (pastille, cadenas, espaces).
        var normalise = PrioriteTag.normaliser(objet);
        if (normalise !== objet) ecrireObjet(normalise);
      }
      majNiveaux();
      majProjet();
    });
  }

  Office.onReady(function (info) {
    if (info.host === Office.HostType.Outlook) initialiser();
  });
})();
