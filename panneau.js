/* Panneau Outlook « Questions de l'agent » (GC Fiscalité Plus, 2026-12-05).
 * Lit dans le courriel la propriété du complément posée par l'agent (adresse de son
 * serveur, code et jeton des questions), affiche les questions et enregistre les
 * réponses par l'API /gcq/v1 de l'agent. Aucun texte n'est inséré en HTML brut :
 * tout passe par textContent. */
(function () {
  "use strict";
  var LETTRES = "ABCDEFGHIJ";
  var courant = null;        // {url, code, jeton}
  var tour = 0;              // garde contre les réponses tardives d'un autre courriel
  var qui = "";

  function el(tag, attrs, enfants) {
    var e = document.createElement(tag);
    Object.keys(attrs || {}).forEach(function (k) {
      if (k === "texte") e.textContent = attrs[k];
      else if (k === "classe") e.className = attrs[k];
      else if (k === "clic") e.addEventListener("click", attrs[k]);
      else e.setAttribute(k, attrs[k]);
    });
    (enfants || []).forEach(function (c) { if (c) e.appendChild(c); });
    return e;
  }

  function app() { return document.getElementById("app"); }

  function afficher(noeuds) {
    var a = app();
    while (a.firstChild) a.removeChild(a.firstChild);
    noeuds.forEach(function (n) { if (n) a.appendChild(n); });
  }

  function message(texte, classe) {
    return el("p", { classe: "msg " + (classe || ""), texte: texte });
  }

  function appel(chemin, methode, corps) {
    var opts = { method: methode, cache: "no-store",
                 headers: { "ngrok-skip-browser-warning": "1" } };
    if (corps) {
      opts.headers["Content-Type"] = "application/json";
      opts.body = JSON.stringify(corps);
    }
    return fetch(courant.url + chemin, opts).then(function (r) {
      return r.json().catch(function () { return {}; }).then(function (j) {
        return { statut: r.status, json: j };
      });
    });
  }

  function charger() {
    tour += 1;
    var monTour = tour;
    courant = null;
    var item = Office.context.mailbox && Office.context.mailbox.item;
    if (!courant && item && !item.loadCustomPropertiesAsync) item = null;
    if (!item) {
      afficher([el("p", { classe: "discret", texte: "Sélectionne un courriel." })]);
      return;
    }
    afficher([el("p", { classe: "discret", texte: "Chargement…" })]);
    item.loadCustomPropertiesAsync(function (res) {
      if (monTour !== tour) return;
      if (res.status !== Office.AsyncResultStatus.Succeeded) {
        afficher([message("Impossible de lire ce courriel : " + (res.error && res.error.message), "err")]);
        return;
      }
      var brut = res.value.get("gcq");
      var info = null;
      try { info = brut ? JSON.parse(brut) : null; } catch (e) { info = null; }
      if (!info || !info.url || !/^(https:\/\/|http:\/\/127\.0\.0\.1:)/.test(info.url) || !info.code || !info.jeton) {
        afficher([el("p", { classe: "discret",
                            texte: "Aucune question de l'agent sur ce courriel." }),
                  el("button", { classe: "lien", texte: "Actualiser", clic: charger })]);
        return;
      }
      courant = { url: info.url.replace(/\/+$/, ""), code: info.code, jeton: info.jeton,
                  type: (info.type === "classement" || info.type === "rappels" || info.type === "relances" ||
                         info.type === "depot") ? info.type : "revue" };
      rafraichir(monTour);
    });
  }

  // ── Question « quel client? » (classement d'un fil, 2026-12-09) ──────────────
  function rafraichirClassement(monTour, avis) {
    appel("/gcq/v1/classement/etat", "POST", { code: courant.code, jeton: courant.jeton })
      .then(function (r) {
        if (monTour !== tour) return;
        if (r.statut === 200) return dessinerClassement(r.json, avis);
        if (r.statut === 404) {
          afficher([el("p", { classe: "discret", texte: "Cette question est close ou a été retirée." })]);
          return;
        }
        afficher([message((r.json && r.json.erreur) || ("Erreur " + r.statut), "err")]);
      }, function () {
        if (monTour !== tour) return;
        afficher([message("L'agent qui a posé cette question n'est pas joignable " +
                          "(poste éteint ou agent arrêté). Réessaie plus tard.", "err"),
                  el("button", { classe: "lien", texte: "Réessayer", clic: charger })]);
      })
      .catch(function (e) { inattendu(monTour, e); });
  }

  function repondreClassement(corps) {
    var monTour = tour;
    var boutons = document.querySelectorAll("button, input");
    Array.prototype.forEach.call(boutons, function (b) { b.disabled = true; });
    afficher([el("h1", { texte: "Quel client?" }), message("Classement en cours…", "ok")]);
    corps.code = courant.code;
    corps.jeton = courant.jeton;
    corps.qui = qui;
    appel("/gcq/v1/classement/repondre", "POST", corps)
      .then(function (r) {
        if (monTour !== tour) return;
        var j = r.json || {};
        if (j.etat) return dessinerClassement(j.etat, j.ok ? { texte: j.message, classe: "ok" }
                                                             : { texte: j.message, classe: "err" });
        afficher([message(j.erreur || j.message || ("Erreur " + r.statut), "err"),
                  el("button", { classe: "lien", texte: "Revenir à la question",
                                 clic: function () { rafraichirClassement(tour); } })]);
      }, function () {
        if (monTour !== tour) return;
        afficher([message("Réponse non transmise : l'agent n'est pas joignable. Réessaie plus tard.", "err"),
                  el("button", { classe: "lien", texte: "Réessayer", clic: charger })]);
      })
      .catch(function (e) { inattendu(monTour, e); });
  }

  function boutonDossier(d, classe) {
    return el("button", { classe: classe || "", texte: d.nom,
      clic: function () { repondreClassement({ choix: "dossier", dossier: d.cle }); } });
  }

  function dessinerClassement(e, avis) {
    var c = e.correspondant || {};
    var noeuds = [el("h1", { texte: "Quel client?" }),
                  el("p", { classe: "discret", texte: e.sujet || "" })];
    if (c.nom || c.adresse) {
      noeuds.push(el("p", { classe: "discret",
                            texte: "Avec : " + (c.nom ? c.nom + " " : "") + (c.adresse ? "<" + c.adresse + ">" : "") }));
    }
    // Question close : le texte de fin suffit (la confirmation ferait doublon).
    if (avis && avis.texte && (e.modifiable || avis.classe === "err")) noeuds.push(message(avis.texte, avis.classe));
    if (e.dernier_refus && !(avis && avis.classe === "err")) {
      noeuds.push(message("Dernier essai non abouti : " + e.dernier_refus, "err"));
    }
    if (!e.modifiable) {
      noeuds.push(message(e.fin || "Question close.", "ok"));
      return afficher(noeuds);
    }
    noeuds.push(el("p", { texte: "Je n'ai pas osé classer ce fil seul. Dans quel dossier va-t-il? " +
                                 "Le clic classe ta réponse et le courriel reçu auquel elle répond." }));
    if (e.raison) noeuds.push(el("p", { classe: "discret", texte: "Mon hésitation : " + e.raison }));
    (e.candidats || []).forEach(function (d, i) {
      noeuds.push(boutonDossier(d, i === 0 ? "recommande" : ""));
    });

    // « Autre dossier » : recherche parmi les dossiers clients.
    var bloc = el("div", { classe: "precision", hidden: "hidden" });
    var zone = el("input", { type: "search", placeholder: "Nom du dossier", "aria-label": "Nom du dossier" });
    var resultats = el("div", {});
    var minuterie = null;
    zone.addEventListener("input", function () {
      clearTimeout(minuterie);
      var t = zone.value.trim();
      if (t.length < 2) { while (resultats.firstChild) resultats.removeChild(resultats.firstChild); return; }
      var monTour = tour;
      minuterie = setTimeout(function () {
        appel("/gcq/v1/classement/dossiers", "POST", { code: courant.code, jeton: courant.jeton, texte: t })
          .then(function (r) {
            if (monTour !== tour) return;
            while (resultats.firstChild) resultats.removeChild(resultats.firstChild);
            var liste = (r.json && r.json.dossiers) || [];
            if (!liste.length) resultats.appendChild(el("p", { classe: "discret", texte: "Aucun dossier trouvé." }));
            liste.forEach(function (d) { resultats.appendChild(boutonDossier(d)); });
          }, function () { /* agent injoignable : on laisse la liste telle quelle */ });
      }, 300);
    });
    bloc.appendChild(zone);
    bloc.appendChild(resultats);
    var ouvrir = el("button", { classe: "lien", texte: "Autre dossier…",
      clic: function () { bloc.hidden = false; ouvrir.hidden = true; zone.focus(); } });
    noeuds.push(el("div", { classe: "rangee-liens" }, [ouvrir]));
    noeuds.push(bloc);
    noeuds.push(el("div", { classe: "pied" }, [
      el("button", { texte: "Pas un client",
                     clic: function () { repondreClassement({ choix: "pas_client" }); } }),
      el("button", { texte: "Ignorer",
                     clic: function () { repondreClassement({ choix: "ignorer" }); } })]));
    noeuds.push(el("p", { classe: "discret",
                          texte: "« Pas un client » : plus aucune question sur cet interlocuteur. " +
                                 "« Ignorer » : rien n'est classé ni appris." }));
    afficher(noeuds);
  }

  // ── Question « Où ranger ces fichiers? » (question_depot.py, 2026-12-23) ─────
  function rafraichirDepot(monTour, avis) {
    appel("/gcq/v1/depot/etat", "POST", { code: courant.code, jeton: courant.jeton })
      .then(function (r) {
        if (monTour !== tour) return;
        if (r.statut === 200) {
          dessinerDepot(r.json, avis);
          if (r.json.etat === "a_ranger") suivreDepot(monTour, 0);
          return;
        }
        if (r.statut === 404) {
          afficher([el("p", { classe: "discret", texte: "Cette question est close ou a été retirée." })]);
          return;
        }
        afficher([message((r.json && r.json.erreur) || ("Erreur " + r.statut), "err")]);
      }, function () {
        if (monTour !== tour) return;
        afficher([message("L'agent qui a posé cette question n'est pas joignable " +
                          "(poste éteint ou agent arrêté). Réessaie plus tard.", "err"),
                  el("button", { classe: "lien", texte: "Réessayer", clic: charger })]);
      })
      .catch(function (e) { inattendu(monTour, e); });
  }

  // Après le choix : on suit le rangement (passage de l'agent, aux 2 minutes).
  function suivreDepot(monTour, n) {
    if (monTour !== tour) return;
    if (n > 180) {      // 15 minutes : le passage de l'agent a pris du retard
      afficher([message("Le rangement n'est pas encore confirmé. Rouvre ce volet dans quelques minutes.", "err")]);
      return;
    }
    setTimeout(function () {
      if (monTour !== tour) return;
      appel("/gcq/v1/depot/etat", "POST", { code: courant.code, jeton: courant.jeton })
        .then(function (r) {
          if (monTour !== tour) return;
          if (r.statut !== 200) {
            afficher([message((r.json && r.json.erreur) || ("Erreur " + r.statut), "err")]);
            return;
          }
          if (r.json.etat === "a_ranger") return suivreDepot(monTour, n + 1);
          dessinerDepot(r.json, null);
        }, function () { suivreDepot(monTour, n + 1); })
        .catch(function (e) { inattendu(monTour, e); });
    }, 5000);
  }

  function repondreDepot(corps) {
    var monTour = tour;
    Array.prototype.forEach.call(document.querySelectorAll("button, input"), function (b) { b.disabled = true; });
    afficher([el("h1", { texte: "Où ranger ces fichiers?" }), message("Enregistrement…", "ok")]);
    corps.code = courant.code;
    corps.jeton = courant.jeton;
    corps.qui = qui;
    appel("/gcq/v1/depot/repondre", "POST", corps)
      .then(function (r) {
        if (monTour !== tour) return;
        var j = r.json || {};
        if (j.etat) {
          dessinerDepot(j.etat, { texte: j.message, classe: j.ok ? "ok" : "err" });
          if (j.ok && j.etat.etat === "a_ranger") suivreDepot(monTour, 0);
          return;
        }
        afficher([message(j.erreur || j.message || ("Erreur " + r.statut), "err"),
                  el("button", { classe: "lien", texte: "Revenir à la question",
                                 clic: function () { rafraichirDepot(tour); } })]);
      }, function () {
        if (monTour !== tour) return;
        afficher([message("Réponse non transmise : l'agent n'est pas joignable. Réessaie plus tard.", "err"),
                  el("button", { classe: "lien", texte: "Réessayer", clic: charger })]);
      })
      .catch(function (e) { inattendu(monTour, e); });
  }

  // « Parcourir » : chercher le client, puis descendre dans ses dossiers, niveau par niveau.
  function blocParcourir() {
    var bloc = el("div", { classe: "precision", hidden: "hidden" });
    var zone = el("input", { type: "search", placeholder: "Nom du client", "aria-label": "Nom du client" });
    var vue = el("div", {});
    var minuterie = null;

    function vider() { while (vue.firstChild) vue.removeChild(vue.firstChild); }

    function niveau(chemin, texte) {
      var monTour = tour;
      appel("/gcq/v1/depot/parcourir", "POST",
            { code: courant.code, jeton: courant.jeton, chemin: chemin || "", texte: texte || "" })
        .then(function (r) {
          if (monTour !== tour) return;
          vider();
          var j = r.json || {};
          if (r.statut !== 200) { vue.appendChild(message(j.erreur || ("Erreur " + r.statut), "err")); return; }
          if (j.chemin) {
            zone.hidden = true;
            // Fil d'Ariane : chaque niveau est cliquable ; « Clients » revient à la recherche.
            var fil = el("p", { classe: "discret" });
            fil.appendChild(el("button", { classe: "lien", texte: "Clients",
              clic: function () {
                zone.hidden = false; vider(); zone.focus();
                if (zone.value.trim().length >= 2) niveau("", zone.value.trim());
              } }));
            (j.fil || []).forEach(function (f) {
              fil.appendChild(document.createTextNode(" › "));
              fil.appendChild(el("button", { classe: "lien", texte: f.nom, clic: function () { niveau(f.chemin); } }));
            });
            vue.appendChild(fil);
            var fils = j.fil || [];
            var ici = fils.length ? fils[fils.length - 1].nom : j.chemin;
            vue.appendChild(el("button", { classe: "recommande", texte: "Ranger dans « " + ici + " »",
              clic: function () { repondreDepot({ choix: "dossier", chemin: j.chemin }); } }));
          }
          var liste = j.dossiers || [];
          if (!liste.length) vue.appendChild(el("p", { classe: "discret",
            texte: j.chemin ? "Aucun sous-dossier." : "Aucun client trouvé." }));
          liste.forEach(function (d) {
            vue.appendChild(el("button", { texte: "📁 " + d.nom, clic: function () { niveau(d.chemin); } }));
          });
        }, function () { /* agent injoignable : on laisse tel quel */ });
    }

    zone.addEventListener("input", function () {
      clearTimeout(minuterie);
      var t = zone.value.trim();
      if (t.length < 2) { vider(); return; }
      minuterie = setTimeout(function () { niveau("", t); }, 300);
    });
    bloc.appendChild(zone);
    bloc.appendChild(vue);
    return { bloc: bloc, ouvrir: function (chemin) {
      bloc.hidden = false;
      if (chemin) niveau(chemin); else zone.focus();
    } };
  }

  function dessinerDepot(e, avis) {
    var noeuds = [el("h1", { texte: "Où ranger ces fichiers?" }),
                  el("p", { classe: "discret", texte: e.sujet || "" })];
    if (avis && avis.texte && (e.modifiable || avis.classe === "err")) noeuds.push(message(avis.texte, avis.classe));
    if (e.dernier_refus && !(avis && avis.classe === "err")) {
      noeuds.push(message("Dernier essai non abouti : " + e.dernier_refus, "err"));
    }
    var f = e.fichiers || [];
    noeuds.push(el("p", { classe: "q-texte", texte: f.length + (e.autres_fichiers ? " + " + e.autres_fichiers : "") +
                          " fichier(s) reçu(s) par " + (e.plateforme || "la plateforme") }));
    f.forEach(function (n) { noeuds.push(el("p", { classe: "discret", texte: "• " + n })); });
    if (e.autres_fichiers) noeuds.push(el("p", { classe: "discret", texte: "… et " + e.autres_fichiers + " autre(s)" }));
    if (!e.modifiable) {
      noeuds.push(message(e.fin || "Question close.", e.etat === "a_ranger" ? "ok" : "ok"));
      return afficher(noeuds);
    }
    noeuds.push(el("p", { texte: "Je ne les ai pas rangés seul, faute de certitude sur le client. " +
                                 "Choisis le dossier : je les y copie sans rien écraser, et je m'en " +
                                 "souviendrai pour les prochains envois de ce portail sous ce sujet." }));
    if (e.raison) noeuds.push(el("p", { classe: "discret", texte: "Mon hésitation : " + e.raison }));
    var parcours = blocParcourir();
    (e.candidats || []).forEach(function (c, i) {
      noeuds.push(el("button", { classe: i === 0 ? "recommande" : "", texte: c.nom,
        clic: function () { repondreDepot({ choix: "dossier", chemin: c.chemin }); } }));
      var ligne = el("p", { classe: "discret", texte: c.raison + " · " });
      ligne.appendChild(el("button", { classe: "lien", texte: "un sous-dossier?",
        clic: function () { parcours.ouvrir(c.chemin); } }));
      noeuds.push(ligne);
    });
    var ouvrir = el("button", { classe: "lien", texte: "Parcourir les dossiers…",
      clic: function () { ouvrir.hidden = true; parcours.ouvrir(""); } });
    noeuds.push(el("div", { classe: "rangee-liens" }, [ouvrir]));
    noeuds.push(parcours.bloc);
    noeuds.push(el("div", { classe: "pied" }, [
      el("button", { texte: "Je m'en occupe", clic: function () { repondreDepot({ choix: "ignorer" }); } })]));
    noeuds.push(el("p", { classe: "discret",
                          texte: "« Je m'en occupe » : les fichiers restent dans la copie temporaire (lien dans le bandeau du courriel)." }));
    afficher(noeuds);
  }

  // ── Rappels de factures impayées (rappels_factures.py, 2026-12-18) ───────────
  var TITRES_RAPPELS = { proposer: "Rappels à approuver", vladimir: "Clients de Vladimir : rappels à lui confier",
                         signaler: "Quatre rappels sans paiement : préparer la mise en demeure?",
                         a_verifier: "Contestées ou à corriger : à vérifier avant d'envoyer",
                         entente: "Entente de paiement : aucun rappel avant l'échéance",
                         payee: "Peut-être déjà payées (dépôt à saisir)",
                         sans_courriel: "Pas envoyables : aucune adresse de courriel trouvée",
                         sans_pdf: "Pas envoyables : PDF de la facture introuvable",
                         mise_en_demeure: "Mise en demeure déjà faite : aucun rappel",
                         bloque: "Bloquées (litige ou entente)" };

  function rafraichirRappels(monTour, avis) {
    appel("/gcq/v1/rappels/etat", "POST", { code: courant.code, jeton: courant.jeton })
      .then(function (r) {
        if (monTour !== tour) return;
        if (r.statut === 200) {
          dessinerRappels(r.json, avis);
          if (r.json.etat === "a_programmer") suivreRappels(monTour, 0);
          return;
        }
        if (r.statut === 404) {
          afficher([el("p", { classe: "discret", texte: "Ce lot de rappels est clos ou a été retiré." })]);
          return;
        }
        afficher([message((r.json && r.json.erreur) || ("Erreur " + r.statut), "err")]);
      }, function () {
        if (monTour !== tour) return;
        afficher([message("L'agent n'est pas joignable (poste éteint ou agent arrêté). Réessaie plus tard.", "err"),
                  el("button", { classe: "lien", texte: "Réessayer", clic: charger })]);
      })
      .catch(function (e) { inattendu(monTour, e); });
  }

  function repondreRappels(choix, ids) {
    var monTour = tour;
    Array.prototype.forEach.call(document.querySelectorAll("button, input"), function (b) { b.disabled = true; });
    appel("/gcq/v1/rappels/repondre", "POST",
          { code: courant.code, jeton: courant.jeton, choix: choix, ids: ids, qui: qui })
      .then(function (r) {
        if (monTour !== tour) return;
        var j = r.json || {};
        if (j.etat) {
          dessinerRappels(j.etat, { texte: j.message, classe: j.ok ? "ok" : "err" });
          if (j.ok && j.etat.etat === "a_programmer") suivreRappels(monTour, 0);
          return;
        }
        afficher([message(j.erreur || j.message || ("Erreur " + r.statut), "err"),
                  el("button", { classe: "lien", texte: "Revenir au lot", clic: function () { rafraichirRappels(tour); } })]);
      }, function () {
        if (monTour !== tour) return;
        afficher([message("Réponse non transmise : l'agent n'est pas joignable. Réessaie plus tard.", "err"),
                  el("button", { classe: "lien", texte: "Réessayer", clic: charger })]);
      })
      .catch(function (e) { inattendu(monTour, e); });
  }

  // Après « Transmettre à l'agent » : on suit la programmation jusqu'au résultat (l'agent
  // retire ensuite le message de la boîte de réception).
  function suivreRappels(monTour, n) {
    if (monTour !== tour || n > 45) return;
    setTimeout(function () {
      if (monTour !== tour) return;
      appel("/gcq/v1/rappels/etat", "POST", { code: courant.code, jeton: courant.jeton })
        .then(function (r) {
          if (monTour !== tour) return;
          if (r.statut !== 200) return;
          if (r.json.etat === "a_programmer") return suivreRappels(monTour, n + 1);
          dessinerRappels(r.json, null);
        }, function () { suivreRappels(monTour, n + 1); })
        .catch(function (e) { inattendu(monTour, e); });
    }, 4000);
  }

  // ── Lot quotidien des relances du registre (relances_registre.py, 2026-12-19) ──
  var TITRES_RELANCES = { proposer: "Relances à approuver", a_decider: "Quatre relances sans suite ou à faire à la main : appeler?",
                          bloque: "Ne plus relancer" };

  function rafraichirRelances(monTour, avis) {
    appel("/gcq/v1/relances/etat", "POST", { code: courant.code, jeton: courant.jeton })
      .then(function (r) {
        if (monTour !== tour) return;
        if (r.statut === 200) {
          dessinerRelances(r.json, avis);
          if (r.json.etat === "a_programmer") suivreRelances(monTour, 0);
          return;
        }
        if (r.statut === 404) {
          afficher([el("p", { classe: "discret", texte: "Ce lot de relances est clos ou a été retiré." })]);
          return;
        }
        afficher([message((r.json && r.json.erreur) || ("Erreur " + r.statut), "err")]);
      }, function () {
        if (monTour !== tour) return;
        afficher([message("L'agent n'est pas joignable (poste éteint ou agent arrêté). Réessaie plus tard.", "err"),
                  el("button", { classe: "lien", texte: "Réessayer", clic: charger })]);
      })
      .catch(function (e) { inattendu(monTour, e); });
  }

  function suivreRelances(monTour, n) {
    if (monTour !== tour || n > 45) return;
    setTimeout(function () {
      if (monTour !== tour) return;
      appel("/gcq/v1/relances/etat", "POST", { code: courant.code, jeton: courant.jeton })
        .then(function (r) {
          if (monTour !== tour || r.statut !== 200) return;
          if (r.json.etat === "a_programmer" && !/prochain jour/.test(r.json.fin || "")) return suivreRelances(monTour, n + 1);
          dessinerRelances(r.json, null);
        }, function () { suivreRelances(monTour, n + 1); })
        .catch(function (e) { inattendu(monTour, e); });
    }, 4000);
  }

  function repondreRelances(choix, ids) {
    var monTour = tour;
    Array.prototype.forEach.call(document.querySelectorAll("button, input"), function (b) { b.disabled = true; });
    appel("/gcq/v1/relances/repondre", "POST",
          { code: courant.code, jeton: courant.jeton, choix: choix, ids: ids, qui: qui })
      .then(function (r) {
        if (monTour !== tour) return;
        var j = r.json || {};
        if (j.etat) {
          dessinerRelances(j.etat, { texte: j.message, classe: j.ok ? "ok" : "err" });
          if (j.ok && j.etat.etat === "a_programmer") suivreRelances(monTour, 0);
          return;
        }
        afficher([message(j.erreur || j.message || ("Erreur " + r.statut), "err"),
                  el("button", { classe: "lien", texte: "Revenir au lot", clic: function () { rafraichirRelances(tour); } })]);
      }, function () {
        if (monTour !== tour) return;
        afficher([message("Réponse non transmise : l'agent n'est pas joignable. Réessaie plus tard.", "err"),
                  el("button", { classe: "lien", texte: "Réessayer", clic: charger })]);
      })
      .catch(function (e) { inattendu(monTour, e); });
  }

  function carteRelance(it, modifiable) {
    var c = el("div", { classe: "q" });
    var tete = el("label", { classe: "q-texte rangee-case" });
    if (it.statut === "proposer" && modifiable) {
      var caseC = el("input", { type: "checkbox", "data-id": it.id });
      caseC.checked = true;
      tete.appendChild(caseC);
    }
    tete.appendChild(document.createTextNode(" " + it.client + (it.mandat ? " (" + it.mandat + ")" : "")));
    c.appendChild(tete);
    c.appendChild(el("p", { classe: "discret", texte: "À " + (it.nom ? it.nom + " <" + it.a + ">" : it.a) +
      (it.role ? ", " + it.role : "") + " · relance n° " + it.niveau }));
    it.demandes.forEach(function (d) {
      c.appendChild(el("p", { classe: "discret", texte: "• " + d.libelle + " (demandé le " + (d.demande_le || "?") +
        (d.relances ? ", " + d.relances + " relance" + (d.relances > 1 ? "s" : "") + " déjà" : "") + ")" }));
    });
    if (it.apercu && it.apercu.length) {
      var det = el("details", {});
      det.appendChild(el("summary", { classe: "discret", texte: "Voir le courriel" }));
      det.appendChild(el("p", { classe: "discret", texte: "Objet : " + it.sujet }));
      it.apercu.forEach(function (t) { det.appendChild(el("p", { classe: "rec", texte: t })); });
      det.appendChild(el("p", { classe: "discret", texte: "Suivi de ta signature." }));
      c.appendChild(det);
    }
    if (it.note) c.appendChild(el("p", { classe: "rec", texte: it.note }));
    if (it.resultat) c.appendChild(el("p", { classe: "reponse", texte: it.resultat }));
    if (modifiable && it.statut !== "bloque") {
      c.appendChild(el("button", { classe: "lien", texte: "Ne plus relancer ce client",
        clic: function () { repondreRelances("bloquer", [it.id]); } }));
    }
    return c;
  }

  function dessinerRelances(e, avis) {
    var noeuds = [el("h1", { texte: "Relances du " + (e.jour || "jour") }), el("p", { classe: "discret", texte: e.resume || "" }),
                  el("p", { classe: "discret", texte: "Envoyées de " + (e.de || "ta boîte") + "." })];
    if (avis && avis.texte) noeuds.push(message(avis.texte, avis.classe));
    if (e.erreur) noeuds.push(message("Dernier essai : " + e.erreur, "err"));
    if (e.fin) noeuds.push(message(e.fin, "ok"));
    ["proposer", "a_decider", "bloque"].forEach(function (s) {
      var liste = (e.items || []).filter(function (it) { return it.statut === s; });
      if (!liste.length) return;
      noeuds.push(el("p", { classe: "q-texte", texte: TITRES_RELANCES[s] + " (" + liste.length + ")" }));
      liste.forEach(function (it) { noeuds.push(carteRelance(it, e.modifiable)); });
    });
    if (e.modifiable) {
      noeuds.push(el("div", { classe: "pied" }, [
        el("button", { classe: "recommande", texte: "Transmettre à l'agent",
          clic: function () {
            var ids = Array.prototype.map.call(document.querySelectorAll("input[type=checkbox][data-id]:checked"),
                                                function (x) { return x.getAttribute("data-id"); });
            if (!ids.length) return afficher([message("Rien n'est coché.", "err"),
              el("button", { classe: "lien", texte: "Revenir au lot", clic: function () { rafraichirRelances(tour); } })]);
            repondreRelances("approuver", ids);
          } }),
        el("button", { texte: "Aucune relance cette semaine", clic: function () { repondreRelances("refuser", []); } })]));
      noeuds.push(el("p", { classe: "discret", texte: "Décoche ce qui ne doit pas partir, puis « Transmettre à l'agent ». Les relances partent les jours ouvrables entre 8 h et 18 h ; une demande reçue entre-temps n'est pas relancée. Ensuite, ce message quitte ta boîte de réception." }));
    }
    afficher(noeuds);
  }

  function carteRappel(it, modifiable) {
    var c = el("div", { classe: "q" });
    var tete = el("label", { classe: "q-texte rangee-case" });
    var caseC = null;
    if ((it.statut === "proposer" || it.statut === "vladimir" || it.statut === "signaler" ||
         it.statut === "a_verifier") && modifiable) {
      caseC = el("input", { type: "checkbox", "data-id": it.id });
      caseC.checked = it.statut === "proposer" || it.statut === "vladimir";
      tete.appendChild(caseC);
    }
    tete.appendChild(document.createTextNode(" " + it.client + " : " + it.total +
      (it.statut === "signaler" && modifiable ? " (cocher = préparer la mise en demeure)" : "")));
    c.appendChild(tete);
    if (it.qui) c.appendChild(el("p", { classe: "discret", texte: it.qui }));
    it.factures.forEach(function (f) {
      c.appendChild(el("p", { classe: "discret", texte: "Facture " + f.no + " du " + (f.date || "?") + " : " + f.solde +
        ", " + f.age + " jours de retard, " + f.rappels + " rappel" + (f.rappels > 1 ? "s" : "") + " déjà" }));
    });
    if (it.statut === "proposer" || it.statut === "vladimir" || it.statut === "a_verifier") {
      c.appendChild(el("p", { classe: "discret", texte: "Rappel n° " + it.niveau + ", envoi le " + it.envoi + " à " + it.a +
        (it.statut === "vladimir" ? " (par Vladimir, de sa boîte)" : "") }));
      var det = el("details", {});
      det.appendChild(el("summary", { classe: "discret", texte: "Voir le courriel" }));
      det.appendChild(el("p", { classe: "rec", texte: it.salutation }));
      (it.apercu || []).forEach(function (t) { det.appendChild(el("p", { classe: "rec", texte: t })); });
      det.appendChild(el("p", { classe: "discret", texte: "Suivis des modes de paiement, de ta signature et du PDF de la facture." }));
      c.appendChild(det);
    }
    if (it.note) c.appendChild(el("p", { classe: "rec", texte: it.note }));
    if (it.resultat) c.appendChild(el("p", { classe: "reponse", texte: it.resultat }));
    return c;
  }

  function dessinerRappels(e, avis) {
    var noeuds = [el("h1", { texte: "Rappels de factures" }), el("p", { classe: "discret", texte: e.resume || "" })];
    var info = "Dernier encaissement saisi : " + (e.dernier_saisi || "?").replace("T", " à ");
    if (e.banque && e.banque !== "ok") info += ". Contrôle bancaire " + e.banque;
    noeuds.push(el("p", { classe: "discret", texte: info }));
    if (avis && avis.texte) noeuds.push(message(avis.texte, avis.classe));
    if (e.erreur) noeuds.push(message("Dernier essai : " + e.erreur, "err"));
    if (!e.modifiable && e.fin) noeuds.push(message(e.fin, "ok"));
    ["proposer", "a_verifier", "vladimir", "signaler", "entente", "payee", "sans_courriel", "sans_pdf", "mise_en_demeure", "bloque"].forEach(function (s) {
      var liste = (e.items || []).filter(function (it) { return it.statut === s; });
      if (!liste.length) return;
      noeuds.push(el("p", { classe: "q-texte", texte: TITRES_RAPPELS[s] + " (" + liste.length + ")" }));
      liste.forEach(function (it) { noeuds.push(carteRappel(it, e.modifiable)); });
    });
    if (e.modifiable) {
      noeuds.push(el("div", { classe: "pied" }, [
        el("button", { classe: "recommande", texte: "Transmettre à l'agent",
          clic: function () {
            var ids = Array.prototype.map.call(document.querySelectorAll("input[type=checkbox][data-id]:checked"),
                                                function (x) { return x.getAttribute("data-id"); });
            var aDecider = (e.items || []).some(function (it) { return it.statut === "signaler"; });
            if (!ids.length && !aDecider) return afficher([message("Rien n'est coché.", "err"),
              el("button", { classe: "lien", texte: "Revenir au lot", clic: function () { rafraichirRappels(tour); } })]);
            repondreRappels("approuver", ids);
          } }),
        el("button", { texte: "Aucun rappel cette semaine", clic: function () { repondreRappels("refuser", []); } })]));
      noeuds.push(el("p", { classe: "discret", texte: "Coche les rappels à envoyer, puis « Transmettre à l'agent ». Ils partent par envoi différé à la date indiquée ; une fois programmés, ce message quitte ta boîte de réception (Éléments supprimés)." }));
    }
    afficher(noeuds);
  }

  function rafraichir(monTour, avis) {
    if (!courant) return charger();
    if (courant.type === "classement") return rafraichirClassement(monTour, avis);
    if (courant.type === "rappels") return rafraichirRappels(monTour, avis);
    if (courant.type === "relances") return rafraichirRelances(monTour, avis);
    if (courant.type === "depot") return rafraichirDepot(monTour, avis);
    appel("/gcq/v1/etat", "POST", { code: courant.code, jeton: courant.jeton })
      .then(function (r) {
        if (monTour !== tour) return;
        if (r.statut === 200) return dessiner(r.json, avis);
        if (r.statut === 410) return afficherClos((r.json || {}).raison);
        if (r.statut === 404) {
          afficher([el("p", { classe: "discret",
                              texte: "Ces questions sont closes ou ont été retirées." })]);
          return;
        }
        afficher([message((r.json && r.json.erreur) || ("Erreur " + r.statut), "err")]);
      }, function () {
        if (monTour !== tour) return;
        afficher([message("L'agent qui a posé ces questions n'est pas joignable " +
                          "(poste éteint ou agent arrêté). Réessaie plus tard.", "err"),
                  el("button", { classe: "lien", texte: "Réessayer", clic: charger })]);
      })
      .catch(function (e) { inattendu(monTour, e); });
  }

  var TEXTES_CLOS = {
    transmis: "✔ Réponses transmises à l'agent : il prépare la suite. Le brouillon " +
              "apparaîtra dans Outlook. Rien d'autre à faire.",
    abandonne: "Questions closes, sans brouillon de l'agent : tu t'en occupes toi-même " +
               "(ou tu as déjà répondu au client).",
    remplace: "Ces questions ont été remplacées par une nouvelle revue de ce courriel."
  };

  function afficherClos(raison) {
    var t = TEXTES_CLOS[raison] || "Ces questions sont closes ou ont été retirées.";
    afficher([el("h1", { texte: "Questions de l'agent" }),
              message(t, raison === "transmis" ? "ok" : "")]);
  }

  function transmettre() {
    var monTour = tour;
    var boutons = document.querySelectorAll("button, textarea");
    Array.prototype.forEach.call(boutons, function (b) { b.disabled = true; });
    appel("/gcq/v1/transmettre", "POST", { code: courant.code, jeton: courant.jeton, qui: qui })
      .then(function (r) {
        if (monTour !== tour) return;
        var j = r.json || {};
        if (j.transmis) return confirmer(monTour, 0);
        if (r.statut === 410) return afficherClos(j.raison);
        if (j.etat) return dessiner(j.etat, { texte: j.message || "Transmission refusée.", classe: "err" });
        afficher([message(j.erreur || j.message || ("Erreur " + r.statut), "err"),
                  el("button", { classe: "lien", texte: "Revenir aux questions",
                                 clic: function () { rafraichir(tour); } })]);
      }, function () {
        if (monTour !== tour) return;
        afficher([message("Transmission impossible : l'agent n'est pas joignable. " +
                          "Tes réponses restent enregistrées et partiront seules.", "err"),
                  el("button", { classe: "lien", texte: "Réessayer", clic: charger })]);
      })
      .catch(function (e) { inattendu(monTour, e); });
  }

  // Transmission demandée : on ne dit « transmis » qu'une fois l'agent parti pour de
  // vrai (410 « transmis ») ; il peut aussi clore sans brouillon (410 « abandonne »).
  function confirmer(monTour, essai) {
    afficher([el("h1", { texte: "Questions de l'agent" }),
              message("Transmission en cours…", "ok")]);
    setTimeout(function () {
      if (monTour !== tour) return;
      appel("/gcq/v1/etat", "POST", { code: courant.code, jeton: courant.jeton })
        .then(function (r) {
          if (monTour !== tour) return;
          if (r.statut === 410) return afficherClos((r.json || {}).raison);
          if (r.statut === 200 && r.json.etat === "repondu" && essai < 6) return confirmer(monTour, essai + 1);
          if (r.statut === 200) return dessiner(r.json, essai >= 6
            ? { texte: "L'agent n'a pas encore pris la transmission : tes réponses partiront " +
                       "seules à son prochain passage.", classe: "ok" } : null);
          afficher([message((r.json && r.json.erreur) || ("Erreur " + r.statut), "err")]);
        }, function () {
          if (monTour !== tour) return;
          afficher([message("Transmission demandée, mais l'agent ne répond plus pour confirmer. " +
                            "Tes réponses partiront seules.", "ok")]);
        })
        .catch(function (e) { inattendu(monTour, e); });
    }, 3000);
  }

  function inattendu(monTour, e) {
    if (monTour !== tour) return;
    afficher([message("Réponse inattendue de l'agent (" + (e && e.message || e) + ").", "err"),
              el("button", { classe: "lien", texte: "Réessayer", clic: charger })]);
  }

  function envoyer(chemin, corps, succes) {
    var monTour = tour;
    var boutons = document.querySelectorAll("button, textarea");
    Array.prototype.forEach.call(boutons, function (b) { b.disabled = true; });
    corps.code = courant.code;
    corps.jeton = courant.jeton;
    corps.qui = qui;
    appel(chemin, "POST", corps)
      .then(function (r) {
        if (monTour !== tour) return;
        var j = r.json || {};
        if (j.etat) return dessiner(j.etat, j.ok ? (succes ? { texte: succes, classe: "ok" } : null)
                                                  : { texte: j.message, classe: "err" });
        afficher([message(j.erreur || j.message || ("Erreur " + r.statut), "err"),
                  el("button", { classe: "lien", texte: "Revenir aux questions",
                                 clic: function () { rafraichir(tour); } })]);
      }, function () {
        if (monTour !== tour) return;
        afficher([message("Réponse non transmise : l'agent n'est pas joignable. " +
                          "Réessaie plus tard.", "err"),
                  el("button", { classe: "lien", texte: "Réessayer", clic: charger })]);
      })
      .catch(function (e) { inattendu(monTour, e); });
  }

  function texteReponse(q) {
    var r = q.reponse;
    if (!r) return "";
    var t = (r.choix !== null && r.choix !== undefined && q.choix[r.choix] !== undefined)
      ? q.choix[r.choix] : "";
    if (t && r.texte) t += " ; précision : " + r.texte;
    else if (!t) t = r.texte || "";
    var par = (r.via || "").indexOf("panneau:") === 0 ? r.via.slice(8) : "";
    return t + (par && par !== qui ? " (par " + par + ")" : "");
  }

  function aUnChoix(q) {
    return !!q.reponse && q.reponse.choix !== null && q.reponse.choix !== undefined;
  }

  function carteQuestion(q, modifiable) {
    var noeuds = [el("p", { classe: "q-texte", texte: q.id + ". " + q.texte })];
    var rec = (typeof q.recommande === "number") ? q.choix[q.recommande] : null;
    if (rec) {
      noeuds.push(el("p", { classe: "rec" }, [
        el("b", { texte: "Ma recommandation : " + rec + "." }),
        document.createTextNode(q.pourquoi ? " " + q.pourquoi : "")]));
    }
    if (q.reponse) {
      noeuds.push(el("p", { classe: "reponse", texte: "✔ Réponse enregistrée : " + texteReponse(q) +
                                                      ". Rien d'autre à faire." }));
    }
    if (!modifiable) return el("div", { classe: "q" }, noeuds);

    var aChoix = aUnChoix(q);
    if (!q.reponse) {
      noeuds.push(el("p", { classe: "discret", texte: "Clique sur ton choix : il est enregistré aussitôt." }));
    }
    var ordre = q.choix.map(function (_, i) { return i; });
    if (typeof q.recommande === "number") {
      ordre = [q.recommande].concat(ordre.filter(function (i) { return i !== q.recommande; }));
    }
    ordre.forEach(function (i) {
      var choisi = aChoix && q.reponse.choix === i;
      var classes = [];
      if (choisi) classes.push("choisi");
      else if (!q.reponse && i === q.recommande) classes.push("recommande");
      noeuds.push(el("button", {
        classe: classes.join(" "),
        texte: (choisi ? "✔ " : "") + q.choix[i] + (i === q.recommande ? " (recommandé)" : ""),
        clic: function () {
          if (choisi) return;
          envoyer("/gcq/v1/repondre", { cible: q.id, valeur: LETTRES[i] }, "Réponse enregistrée.");
        }
      }));
    });

    // Précision ou autre réponse : cachée derrière un lien, facultative.
    var bloc = el("div", { classe: "precision", hidden: "hidden" });
    var zone = el("textarea", { placeholder: aChoix ? "Précision pour l'agent" : "Ta réponse, en tes mots",
                                "aria-label": "Texte" });
    var envoi = el("button", { classe: "recommande", texte: aChoix ? "Enregistrer la précision" : "Envoyer cette réponse",
      clic: function () {
        var t = zone.value.trim();
        if (!t) return;
        envoyer("/gcq/v1/repondre", aChoix
          ? { cible: q.id, valeur: LETTRES[q.reponse.choix], texte: t, precision: true }
          : { cible: q.id, valeur: "AUTRE", texte: t }, "Réponse enregistrée.");
      } });
    envoi.disabled = true;
    zone.addEventListener("input", function () { envoi.disabled = !zone.value.trim(); });
    bloc.appendChild(zone);
    bloc.appendChild(envoi);
    var ouvrir = el("button", { classe: "lien",
      texte: aChoix ? "Ajouter une précision (facultatif)" : "Aucun de ces choix : écrire ma réponse",
      clic: function () { bloc.hidden = false; ouvrir.hidden = true; zone.focus(); } });
    noeuds.push(el("div", { classe: "rangee-liens" }, [ouvrir,
      q.reponse ? el("button", { classe: "lien", texte: "Annuler ma réponse",
                                 clic: function () { envoyer("/gcq/v1/annuler", { cible: q.id }, "Réponse annulée."); } })
                : null]));
    noeuds.push(bloc);
    return el("div", { classe: "q" }, noeuds);
  }

  function dessiner(e, avis) {
    var noeuds = [el("h1", { texte: "Questions de l'agent" }),
                  el("p", { classe: "discret", texte: e.sujet || "" })];
    if (avis && avis.texte) noeuds.push(message(avis.texte, avis.classe));
    if (e.dernier_refus) noeuds.push(message("Dernière réponse non retenue : " + e.dernier_refus, "err"));
    if (e.suite_lancee) {
      noeuds.push(message("Réponses transmises : la préparation est lancée.", "ok"));
    } else if (e.etat === "repondu") {
      noeuds.push(message(e.transmissible
        ? "Tout est répondu. Clique « Transmettre maintenant » en bas, ou tes réponses " +
          "partiront seules dans environ 2 minutes. Tu peux encore changer d'avis d'ici là."
        : "Tout est répondu, mais la reprise a échoué plusieurs fois : elle est à relancer " +
          "à la main.", e.transmissible ? "ok" : "err"));
    } else if (e.etat === "abandonne") {
      noeuds.push(message("Noté : tu t'en occupes. Les questions seront retirées dans " +
                          "quelques minutes.", "ok"));
    }
    (e.questions || []).forEach(function (q) { noeuds.push(carteQuestion(q, e.modifiable)); });
    if (e.modifiable) {
      var pied = [];
      if (e.transmissible) {
        pied.push(el("button", { classe: "recommande", texte: "Transmettre maintenant", clic: transmettre }));
      }
      var sansReponse = (e.questions || []).some(function (q) {
        return !q.reponse && typeof q.recommande === "number";
      });
      if (sansReponse) {
        pied.push(el("button", { classe: "recommande", texte: "Accepter toutes mes recommandations",
                                 clic: function () { envoyer("/gcq/v1/repondre", { cible: "TOUT", valeur: "REC" }, "Recommandations acceptées."); } }));
      }
      if (e.etat === "abandonne") {
        pied.push(el("button", { texte: "Annuler « je m'en occupe »",
                                 clic: function () { envoyer("/gcq/v1/annuler", { cible: "STOP" }); } }));
      } else {
        pied.push(el("button", { texte: "Je m'en occupe moi-même",
                                 clic: function () { envoyer("/gcq/v1/repondre", { cible: "STOP", valeur: "AUTRE" }); } }));
      }
      noeuds.push(el("div", { classe: "pied" }, pied));
    }
    afficher(noeuds);
  }

  Office.onReady(function () {
    try { qui = (Office.context.mailbox.userProfile.emailAddress || "").toLowerCase(); } catch (e) { qui = ""; }
    try {
      Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, charger);
    } catch (e) { /* cellulaire : pas d'épinglage */ }
    charger();
  });
})();
