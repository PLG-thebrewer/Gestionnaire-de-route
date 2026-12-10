/**
 * EXPORT
 *
 * Copie une route calculée (Détails des routes) vers le vrai calendrier
 * Google du technicien : ajuste l'heure de chaque RDV à sa nouvelle
 * position, ajoute le lien Google Maps à la description de l'événement
 * d'information du jour, et crée (ou déplace, s'ils existent déjà) les
 * événements Entrepôt et Dîner, dans une couleur spéciale par
 * technicien.
 *
 * Règles absolues, non négociables :
 *   - Pour un RDV existant, seule l'heure est modifiée (setTime()).
 *     Description, invités, pièces jointes et tout le reste restent
 *     intacts. Entrepôt et Dîner sont l'exception : ce sont des
 *     événements que le script gère lui-même (créés par lui, retrouvés
 *     par une étiquette invisible), donc leur heure, leur adresse et
 *     leur couleur sont pleinement gérées ici.
 *   - Rien n'est écrit tant que tout n'a pas été validé : sélection
 *     unique, carte non vide, technicien et date encore d'actualité,
 *     aucun événement ignoré, aucun trajet que Maps n'a pas pu calculer,
 *     et surtout, tous les RDV et l'info du jour encore présents et
 *     accessibles au calendrier. Une seule pièce
 *     manquante annule toute l'opération avant la moindre écriture,
 *     plutôt que de laisser un horaire à moitié mis à jour.
 *   - Confirmation explicite de l'utilisateur avant d'écrire quoi que ce
 *     soit, avec le détail de chaque changement d'heure.
 *
 * Dépend des constantes définies dans config.gs, de plusieurs fonctions
 * partagées définies dans import.gs (lireTable_, champ_, normaliser_,
 * formatHeure_, genreEvenementSpecial_, positionLienMaps_),
 * calendrier.gs (parseHeureGrille_), optimize.gs (dateAvecHeure_),
 * journal.gs (journaliser_, lireSuggestion_) et ceduler.gs
 * (actualiserJourneeTech_).
 */

// ---------------------------------------------------------------------------
// POINT D'ENTRÉE
// ---------------------------------------------------------------------------

function copierRouteSelectionnee() {
  // Sans ça, HAUTEUR_CARTE reste à sa valeur par défaut du code (60)
  // plutôt que celle configurée dans Paramètres : chaque clic sur un
  // item de menu relance le script à froid, les variables globales
  // repartent de leur valeur par défaut à chaque fois.
  // indexCarteParNom_/lireCarteExport_ en dépendent pour calculer la
  // position de chaque carte, une mauvaise valeur ici fait lire la
  // mauvaise carte au complet, silencieusement.
  lireParametresGlobaux_();

  var ss = SpreadsheetApp.getActive();
  var shTableau = ss.getSheetByName(SHEET_TABLEAU);
  var shDetails = ss.getSheetByName(SHEET_DETAILS);

  if (!shTableau) { return alerte('Onglet "' + SHEET_TABLEAU + '" introuvable.'); }
  if (!shDetails) { return alerte('Onglet "' + SHEET_DETAILS + '" introuvable.'); }

  var nomTechTableau = String(shTableau.getRange(CELLULE_TECHNICIEN).getValue() || '').trim();
  var dateTableau = shTableau.getRange(CELLULE_DATE).getValue();

  // Contexte du journal (journal.gs), complété au fil des validations :
  // chaque blocage est noté avec ce qu'on savait à ce moment-là.
  var ctx = {
    technicien: nomTechTableau,
    date: dateTableau,
    suggestion: lireSuggestion_(nomTechTableau, dateTableau)
  };

  // --- 1. Une seule case cochée, jamais zéro ni plus d'une ------------------
  var cochees = routesCochees_(shTableau);
  if (!cochees.length) {
    return bloquerCopie_(ctx, 'Aucune route sélectionnée.\n\nCoche une case avant de copier.');
  }
  if (cochees.length > 1) {
    var noms = cochees.map(function (r) { return r.nom; }).join(', ');
    return bloquerCopie_(ctx, 'Plus d\'une route est cochée à la fois (' + noms + ').\n\n' +
                         'Décoche-en pour n\'en garder qu\'une seule avant de copier.');
  }
  var route = cochees[0];
  ctx.routeChoisie = route.nom;

  // --- 2. La carte doit exister et contenir des RDV --------------------------
  var indexCarte = indexCarteParNom_(route.nom);
  if (indexCarte === null) { return bloquerCopie_(ctx, 'Route inconnue : ' + route.nom + '.'); }

  var carte = lireCarteExport_(shDetails, indexCarte);
  if (!carte) {
    return bloquerCopie_(ctx, 'La carte "' + route.nom + '" est vide.\n\nLance Charger et optimiser d\'abord.');
  }

  // --- 3. Le technicien et la date du tableau de bord n'ont pas changé -------
  if (normaliser_(nomTechTableau) !== normaliser_(carte.technicien) ||
      !memeJour_(dateTableau, carte.date)) {
    return bloquerCopie_(ctx,
      'Le technicien ou la date du tableau de bord a changé depuis le dernier calcul.\n\n' +
      'Carte calculée pour : ' + carte.technicien + ', ' + formatDateAlerte_(carte.date) + '\n' +
      'Tableau de bord affiche maintenant : ' + (nomTechTableau || '(vide)') + ', ' +
      formatDateAlerte_(dateTableau) + '\n\n' +
      'Relance Charger et optimiser avant de mettre à jour le calendrier.'
    );
  }

  // --- 4. Aucun événement ignoré ---------------------------------------------
  if (carte.nbIgnores > 0) {
    return bloquerCopie_(ctx,
      carte.nbIgnores + ' évènement(s) ignoré(s) dans la route "' + route.nom + '".\n\n' +
      'Corrige-les (adresse manquante, etc.) et relance Charger et optimiser ' +
      'avant de mettre à jour le calendrier.'
    );
  }

  if (!carte.rdv.length) {
    return bloquerCopie_(ctx, 'Aucun RDV dans la route "' + route.nom + '", rien à mettre à jour.');
  }

  // --- 4b. Aucun trajet non calculé ------------------------------------------
  // Un trajet que Maps n'a pas trouvé compte pour 0 minute dans
  // l'horaire planifié : toutes les heures qui suivent sont trop tôt.
  // Copier une telle route mettrait de fausses heures au calendrier.
  if (carte.trajetsEnErreur.length) {
    return bloquerCopie_(ctx,
      carte.trajetsEnErreur.length + ' trajet(s) non calculé(s) dans la route "' + route.nom + '".\n\n' +
      'Google Maps n\'a pas trouvé le chemin pour se rendre à : ' +
      carte.trajetsEnErreur.join(', ') + '.\n\n' +
      'Les heures de cette route sont donc fausses. Vérifie l\'adresse (champ Lieu) de ce ' +
      'rendez-vous et de celui qui le précède, corrige au calendrier, puis relance Charger et ' +
      'optimiser. Rien n\'a été modifié.'
    );
  }

  // --- 5. Chaque événement doit encore exister --------------------------------
  var cal = trouverCalendrier_(carte.technicien);
  if (!cal) {
    return bloquerCopie_(ctx, 'Impossible de retrouver le calendrier de ' + carte.technicien + '.');
  }

  var verif = validerEvenements_(cal, carte.rdv, carte.infoJournee);
  if (verif.introuvables.length) {
    return bloquerCopie_(ctx,
      'Impossible de mettre à jour le calendrier : ' + verif.introuvables.length +
      ' événement(s) introuvable(s) (peut-être supprimé(s) ou déplacé(s) depuis le calcul ' +
      'de la route) :\n\n' + verif.introuvables.join('\n') +
      '\n\nRelance Charger et optimiser, puis réessaie. Rien n\'a été modifié.'
    );
  }

  // Entrepôt et Dîner ne sont pas retrouvés par ID (ce ne sont pas des
  // événements calculés à partir du calendrier, mais des lignes créées
  // par le script), donc pas de validation "introuvable" pour eux :
  // absents, ils seront simplement créés plutôt que déplacés.
  var evtEntrepot = carte.entrepot ? resoudreEvenementSpecial_(cal, carte.date, VALEUR_TAG_ENTREPOT) : null;
  var evtDiner    = carte.diner    ? resoudreEvenementSpecial_(cal, carte.date, VALEUR_TAG_DINER)    : null;

  // --- 6. Confirmation détaillée, rien n'est encore écrit ---------------------
  var confirme = confirmerMiseAJour_(route, carte, verif.evenements, verif.evtInfo, evtEntrepot, evtDiner);
  if (!confirme) {
    journaliser_('Copie annulée', ctx);
    return;
  }

  // --- 7. Écriture -------------------------------------------------------------
  appliquerMiseAJour_(verif.evenements, verif.evtInfo, carte.lienMapsUrl, cal, carte, evtEntrepot, evtDiner);

  // Mise à jour ciblée des heures dans "À céduler" et de la journée dans "Journées techs"
  actualiserApresCopieRoute_(ss, carte.technicien, verif.evenements, carte.date);

  ctx.detail = verif.evenements.length + ' RDV mis à jour';
  journaliser_('Copie confirmée', ctx);

  alerte(verif.evenements.length + ' RDV mis à jour au calendrier de ' + carte.technicien + '.' +
         (verif.evtInfo && carte.lienMapsUrl ? '\nLien Maps ajouté à l\'événement d\'information.' : ''));
}

/**
 * Note le blocage au journal (avec la première ligne du message comme
 * détail), puis affiche le message complet. Sert à repérer, dans le
 * journal, les obstacles que l'utilisatrice rencontre le plus souvent.
 */
function bloquerCopie_(ctx, message) {
  ctx.detail = String(message).split('\n')[0];
  journaliser_('Copie bloquée', ctx);
  alerte(message);
}

// ---------------------------------------------------------------------------
// LECTURE DE LA CARTE CHOISIE
// ---------------------------------------------------------------------------

function indexCarteParNom_(nom) {
  for (var i = 0; i < CARTES.length; i++) {
    if (CARTES[i].nom === nom) { return CARTES[i].index; }
  }
  return null;
}

/**
 * Lit tout ce qu'il faut, dans Détails des routes, pour mettre à jour le
 * calendrier : technicien, date, nombre d'ignorés, la nouvelle heure de
 * chaque vrai RDV (identifié par un ID d'événement non vide dans la
 * colonne cachée), et le lien Maps de la journée (formule HYPERLINK déjà
 * écrite par optimize.gs, sur la ligne Secteur si elle existe, sinon sur
 * la ligne Départ).
 *
 * Comme calendrier.gs, utilise getDisplayValues() pour Début/Fin plutôt
 * que les valeurs sous-jacentes : Sheets peut avoir réinterprété le
 * texte "07:30" comme une véritable heure, alors que le texte affiché
 * reste fiable.
 *
 * Relève aussi, dans trajetsEnErreur, la destination de chaque trajet
 * que Maps n'a pas pu calculer, pour que l'appelant refuse de copier une
 * route dont l'horaire est faux.
 *
 * Retourne null si la carte n'a encore rien reçu (cellule technicien
 * vide).
 */
function lireCarteExport_(shDetails, indexCarte) {
  var ligneDebut = 1 + indexCarte * HAUTEUR_CARTE;
  var plage = shDetails.getRange(ligneDebut, 1, HAUTEUR_CARTE, NB_COLONNES);
  var valeurs = plage.getDisplayValues();
  var formules = plage.getFormulas();

  var technicien = String(valeurs[0][1] || '').trim();
  if (!technicien) { return null; }

  // La vraie valeur Date, pas le texte affiché : c'est ce qu'on compare
  // à la date du tableau de bord, aucune raison de repasser par du texte
  // ici.
  var date = shDetails.getRange(ligneDebut, 3).getValue();
  var nbIgnores = Number(valeurs[0][4]) || 0;

  var infoJournee = null;
  var lienMapsUrl = '';

  var ligneSecteur = valeurs[1];
  if (String(ligneSecteur[0] || '').trim() === 'Secteur') {
    var idSecteur = String(ligneSecteur[10] || '').trim();
    if (idSecteur) {
      infoJournee = { id: idSecteur };
      lienMapsUrl = extraireUrlHyperlien_(formules[1][8]);
    }
  }

  var rdv = [];
  var entrepot = null;
  var diner = null;
  var trajetsEnErreur = [];   // destination de chaque trajet que Maps n'a pas pu calculer

  for (var i = LIGNE_ENTETES_CARTE + 1; i < valeurs.length; i++) {
    var ligne = valeurs[i];
    var label = String(ligne[0] || '').trim();
    if (!label) { break; }   // fin de la liste, avant un éventuel bloc Ignorés

    // Vérifié pour toutes les lignes de la liste, y compris Entrepôt et
    // Retour : le trajet en erreur est noté sur la ligne de sa
    // destination (import.gs et optimize.gs, MARQUEUR_TRAJET_ERREUR).
    if (String(ligne[9] || '').indexOf(MARQUEUR_TRAJET_ERREUR) !== -1) {
      trajetsEnErreur.push(label === 'Retour'
        ? 'la maison (retour)'
        : (String(ligne[7] || '').trim() || label));
    }

    var id = String(ligne[10] || '').trim();
    if (!id) {
      // Départ, Retour : rien à en tirer. Entrepôt et Dîner n'ont pas
      // d'ID (ce ne sont pas des événements du calendrier, seulement des
      // lignes calculées), mais leur heure sert à créer ou déplacer
      // l'événement correspondant plus loin dans copierRouteSelectionnee.
      // Le lien Maps peut atterrir sur la ligne Départ s'il n'y a pas de
      // Secteur ce jour-là.
      if (label === 'Départ' && !infoJournee) {
        lienMapsUrl = extraireUrlHyperlien_(formules[i][8]);
      } else if (label === 'Entrepôt' || label === 'Dîner') {
        var debutSpecial = parseHeureGrille_(ligne[1]);
        var finSpecial   = parseHeureGrille_(ligne[2]);
        if (debutSpecial !== null && finSpecial !== null) {
          var evenementSpecial = {
            debut: dateAvecHeure_(date, Math.floor(debutSpecial / 60), debutSpecial % 60),
            fin: dateAvecHeure_(date, Math.floor(finSpecial / 60), finSpecial % 60),
            adresse: String(ligne[8] || '').trim()
          };
          if (label === 'Entrepôt') { entrepot = evenementSpecial; } else { diner = evenementSpecial; }
        }
      }
      continue;
    }

    var debutMin = parseHeureGrille_(ligne[1]);
    var finMin   = parseHeureGrille_(ligne[2]);
    if (debutMin === null || finMin === null) { continue; }   // ne devrait pas arriver pour un vrai RDV

    rdv.push({
      id: id,
      titre: String(ligne[7] || '').trim(),
      debut: dateAvecHeure_(date, Math.floor(debutMin / 60), debutMin % 60),
      fin: dateAvecHeure_(date, Math.floor(finMin / 60), finMin % 60)
    });
  }

  return {
    technicien: technicien,
    date: date,
    nbIgnores: nbIgnores,
    rdv: rdv,
    entrepot: entrepot,
    diner: diner,
    trajetsEnErreur: trajetsEnErreur,
    infoJournee: infoJournee,
    lienMapsUrl: lienMapsUrl
  };
}

/**
 * Extrait l'URL brute d'une formule =HYPERLINK("url"; "texte"). Retourne
 * '' si la cellule ne contient pas une telle formule (aucun trajet
 * calculé, ou adresse manquante ce jour-là).
 */
function extraireUrlHyperlien_(formule) {
  var m = String(formule || '').match(/HYPERLINK\(\s*"([^"]+)"/i);
  return m ? m[1] : '';
}

function memeJour_(a, b) {
  if (!(a instanceof Date) || isNaN(a.getTime())) { return false; }
  if (!(b instanceof Date) || isNaN(b.getTime())) { return false; }
  return formatDateAlerte_(a) === formatDateAlerte_(b);
}

function formatDateAlerte_(date) {
  var tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  return Utilities.formatDate(date, tz, 'yyyy-MM-dd');
}

// ---------------------------------------------------------------------------
// CALENDRIER : RÉSOLUTION ET VALIDATION
// ---------------------------------------------------------------------------

function trouverCalendrier_(nomTech) {
  var shParams = SpreadsheetApp.getActive().getSheetByName(SHEET_PARAMS);
  if (!shParams) { return null; }

  var techniciens = lireTable_(shParams, COL_TECH_NOM);
  for (var i = 0; i < techniciens.length; i++) {
    if (normaliser_(champ_(techniciens[i], COL_TECH_NOM)) === normaliser_(nomTech)) {
      var nomCal = String(champ_(techniciens[i], COL_TECH_CALENDAR) || '').trim();
      if (!nomCal) { return null; }
      var cals = CalendarApp.getCalendarsByName(nomCal);
      return cals.length ? cals[0] : null;
    }
  }
  return null;
}

/**
 * Va chercher chaque événement (les RDV, plus l'info du jour s'il y en a
 * une) par son ID dans le calendrier fourni. Ne modifie rien : sert
 * uniquement à s'assurer, avant toute écriture, que tout ce qu'on
 * s'apprête à mettre à jour existe encore. introuvables liste, en texte
 * lisible, tout ce qui manque, pour que l'appelant puisse tout annuler
 * d'un bloc plutôt que de mettre à jour une partie de la journée.
 */
function validerEvenements_(cal, carteRdv, infoJournee) {
  var evenements = [];
  var introuvables = [];

  for (var i = 0; i < carteRdv.length; i++) {
    var r = carteRdv[i];
    var evt = recupererEvenement_(cal, r.id);
    if (!evt) { introuvables.push(r.titre + ' (ID ' + r.id + ')'); continue; }
    evenements.push({ evt: evt, titre: r.titre, debut: r.debut, fin: r.fin });
  }

  var evtInfo = null;
  if (infoJournee) {
    evtInfo = recupererEvenement_(cal, infoJournee.id);
    if (!evtInfo) { introuvables.push('Événement d\'information (ID ' + infoJournee.id + ')'); }
  }

  return { evenements: evenements, evtInfo: evtInfo, introuvables: introuvables };
}

function recupererEvenement_(cal, id) {
  if (!id) { return null; }
  try {
    return cal.getEventById(id);
  } catch (e) {
    return null;
  }
}

/**
 * Résout la couleur spéciale (COULEUR_EVENEMENTS_SPECIAUX dans config.gs)
 * du technicien en la clé CalendarApp.EventColor correspondante.
 * Retourne null si le technicien n'a pas de couleur configurée, ou si la
 * clé configurée n'existe pas dans l'énumération (faute de frappe par
 * exemple) : dans les deux cas, l'événement garde simplement la couleur
 * par défaut du calendrier plutôt que de faire planter l'export.
 */
function couleurEvenementSpecial_(nomTech) {
  var cible = normaliser_(nomTech);
  for (var nom in COULEUR_EVENEMENTS_SPECIAUX) {
    if (normaliser_(nom) === cible) {
      return CalendarApp.EventColor[COULEUR_EVENEMENTS_SPECIAUX[nom]] || null;
    }
  }
  return null;
}

/**
 * Cherche, parmi les événements du calendrier ce jour-là, celui dont
 * l'étiquette invisible (ou, pour les plus anciens, le marqueur dans la
 * description) correspond à valeurTag. Ne modifie rien, sert seulement
 * à savoir si Entrepôt/Dîner existent déjà (pour les déplacer) ou pas
 * (pour en créer un nouveau), et à afficher l'ancienne heure dans la
 * confirmation le cas échéant.
 */
function resoudreEvenementSpecial_(cal, dateVal, valeurTag) {
  var evenements = cal.getEventsForDay(dateVal);
  for (var i = 0; i < evenements.length; i++) {
    if (genreEvenementSpecial_(evenements[i]) === valeurTag) { return evenements[i]; }
  }
  return null;
}

// ---------------------------------------------------------------------------
// CONFIRMATION
// ---------------------------------------------------------------------------

/**
 * Formate la ligne de confirmation d'un événement spécial (Entrepôt ou
 * Dîner) : "nouvel événement" s'il n'existe pas encore au calendrier
 * (evtExistant null), ou "ancienne heure → nouvelle heure" sinon, même
 * présentation que pour les RDV.
 */
function ligneConfirmationSpecial_(prevu, evtExistant, tz) {
  var nouveau = formatHeure_(prevu.debut, tz) + '–' + formatHeure_(prevu.fin, tz);
  if (!evtExistant) { return nouveau + ' (nouvel événement)'; }

  var ancien = formatHeure_(evtExistant.getStartTime(), tz) + '–' + formatHeure_(evtExistant.getEndTime(), tz);
  return ancien + (ancien === nouveau ? ' (inchangé)' : ' → ' + nouveau);
}

/**
 * Affiche le détail de chaque changement d'heure (ancienne heure, celle
 * actuellement au calendrier, contre la nouvelle, celle calculée) et
 * attend une confirmation explicite. Rien n'est encore écrit à cette
 * étape, evenements ne contient que des CalendarEvent lus, pas modifiés.
 */
function confirmerMiseAJour_(route, carte, evenements, evtInfo, evtEntrepot, evtDiner) {
  var tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  var lignes = [];

  for (var i = 0; i < evenements.length; i++) {
    var e = evenements[i];
    var ancien = formatHeure_(e.evt.getStartTime(), tz) + '–' + formatHeure_(e.evt.getEndTime(), tz);
    var nouveau = formatHeure_(e.debut, tz) + '–' + formatHeure_(e.fin, tz);
    lignes.push('• ' + e.titre + ' : ' + ancien + (ancien === nouveau ? ' (inchangé)' : ' → ' + nouveau));
  }

  if (carte.entrepot) {
    lignes.push('• ' + TITRE_EVENEMENT_ENTREPOT + ' : ' +
                ligneConfirmationSpecial_(carte.entrepot, evtEntrepot, tz));
  }
  if (carte.diner) {
    lignes.push('• ' + TITRE_EVENEMENT_DINER + ' : ' +
                ligneConfirmationSpecial_(carte.diner, evtDiner, tz));
  }

  var texte = 'Mettre à jour le calendrier de ' + carte.technicien + ' pour le ' +
              formatDateAlerte_(carte.date) + ' avec la route "' + route.nom + '" ?\n\n' +
              lignes.join('\n');

  if (evtInfo) {
    texte += '\n\n' + (carte.lienMapsUrl
      ? 'Le lien Google Maps sera aussi ajouté à la description de l\'événement d\'information.'
      : 'Aucun lien Maps à ajouter (aucun trajet calculé ce jour-là).');
  } else {
    texte += '\n\nAucun événement d\'information ce jour-là, aucun lien Maps ne sera ajouté.';
  }

  var reponse = SpreadsheetApp.getUi().alert('Confirmer la mise à jour du calendrier', texte,
                                              SpreadsheetApp.getUi().ButtonSet.YES_NO);
  return reponse === SpreadsheetApp.getUi().Button.YES;
}

// ---------------------------------------------------------------------------
// ÉCRITURE
// ---------------------------------------------------------------------------

/**
 * Seule fonction du fichier qui écrit quoi que ce soit (avec celles
 * qu'elle appelle). Appelée uniquement après confirmation. setTime() ne
 * touche que l'horaire de chaque RDV ; la description, les invités et
 * les pièces jointes restent exactement comme avant.
 */
function appliquerMiseAJour_(evenements, evtInfo, lienMapsUrl, cal, carte, evtEntrepot, evtDiner) {
  for (var i = 0; i < evenements.length; i++) {
    var e = evenements[i];
    e.evt.setTime(e.debut, e.fin);
  }

  if (evtInfo && lienMapsUrl) {
    ajouterLienMapsDescription_(evtInfo, lienMapsUrl);
  }

  var couleur = couleurEvenementSpecial_(carte.technicien);

  if (carte.entrepot) {
    appliquerEvenementSpecial_(cal, evtEntrepot, TITRE_EVENEMENT_ENTREPOT, carte.entrepot,
      VALEUR_TAG_ENTREPOT, couleur);
  }
  if (carte.diner) {
    appliquerEvenementSpecial_(cal, evtDiner, TITRE_EVENEMENT_DINER, carte.diner,
      VALEUR_TAG_DINER, couleur);
  }
}

/**
 * Met à jour dans "À céduler" les nouvelles heures de chaque RDV de la
 * journée copiée, puis actualise la journée correspondante dans
 * "Journées techs" (défini dans ceduler.gs).
 */
function actualiserApresCopieRoute_(ss, nomTech, evenements, dateVal) {
  var tz = ss.getSpreadsheetTimeZone();
  var maintenant = new Date();
  var horodatage = Utilities.formatDate(maintenant, tz, 'yyyy-MM-dd HH:mm');
  var dateCle = Utilities.formatDate(dateVal, tz, 'yyyy-MM-dd');

  var heuresParId = {};
  for (var i = 0; i < evenements.length; i++) {
    var e = evenements[i];
    heuresParId[e.evt.getId()] = Utilities.formatDate(e.debut, tz, 'yyyy-MM-dd HH:mm');
  }

  var shFile = ss.getSheetByName(SHEET_FILE);
  if (shFile && shFile.getLastRow() > 1) {
    var range = shFile.getDataRange();
    var valeurs = range.getValues();
    var entetes = valeurs[0].map(function (h) { return String(h || '').trim(); });

    var cId      = entetes.indexOf('ID événement');
    var cTech    = entetes.indexOf('Technicien');
    var cStatut  = entetes.indexOf('Statut');
    var cPret    = entetes.indexOf('Prêt');
    var cChoix   = entetes.indexOf('Choix');
    var cMaj     = entetes.indexOf('Mis à jour');
    var cDateRdv = entetes.indexOf('Date du RDV');
    var statutCed = (typeof STATUT_CEDULE !== 'undefined') ? STATUT_CEDULE : 'Cédulé';

    if (cId !== -1 && cDateRdv !== -1) {
      var modifie = false;
      for (var r = 1; r < valeurs.length; r++) {
        var idEv = String(valeurs[r][cId]).trim();
        if (!heuresParId[idEv]) { continue; }

        valeurs[r][cDateRdv] = heuresParId[idEv];
        if (cTech !== -1)   { valeurs[r][cTech] = nomTech; }
        if (cStatut !== -1) { valeurs[r][cStatut] = statutCed; }
        if (cPret !== -1)   { valeurs[r][cPret] = 'NON'; }
        if (cChoix !== -1)  { valeurs[r][cChoix] = ''; }
        if (cMaj !== -1)    { valeurs[r][cMaj] = horodatage; }
        modifie = true;
      }
      if (modifie) { range.setValues(valeurs); }
    }
  }

  if (typeof actualiserJourneeTech_ === 'function') {
    actualiserJourneeTech_(ss, nomTech, dateCle, horodatage);
  }
}

/**
 * Crée l'événement s'il n'existait pas encore (evtExistant null), sinon
 * le déplace à l'heure prévue. Titre, adresse (Entrepôt seulement, Dîner
 * n'en a pas) et couleur sont réappliqués à chaque fois : contrairement
 * à un vrai RDV, ces deux événements sont entièrement gérés par le
 * script, rien n'y est jamais personnalisé à la main.
 *
 * L'étiquette invisible est posée AVANT de retirer un éventuel ancien
 * marqueur visible : si la pose échouait, l'événement resterait
 * reconnaissable par l'ancien marqueur au prochain export.
 */
function appliquerEvenementSpecial_(cal, evtExistant, titre, prevu, valeurTag, couleur) {
  var evt = evtExistant;

  if (evt) {
    evt.setTime(prevu.debut, prevu.fin);
  } else {
    evt = cal.createEvent(titre, prevu.debut, prevu.fin);
  }

  evt.setTag(CLE_TAG_EVENEMENT_SPECIAL, valeurTag);
  retirerAnciensMarqueurs_(evt);

  evt.setTitle(titre);
  if (prevu.adresse) { evt.setLocation(prevu.adresse); }
  if (couleur) { evt.setColor(couleur); }
  return evt;
}

/**
 * Retire les anciens marqueurs visibles ([gestionnaire-routes:...]) de
 * la description, sans toucher au reste. N'écrit rien s'il n'y en avait
 * pas.
 */
function retirerAnciensMarqueurs_(evt) {
  var description = String(evt.getDescription() || '');
  var nettoyee = description
    .split(ANCIEN_MARQUEUR_ENTREPOT).join('')
    .split(ANCIEN_MARQUEUR_DINER).join('')
    .trim();
  if (nettoyee !== description) { evt.setDescription(nettoyee); }
}

/**
 * Ajoute (ou remplace, si un export précédent en avait déjà mis un) le
 * lien Maps à la fin de la description existante, sous MARQUEUR_LIEN_MAPS.
 * Reconnaît aussi les anciens libellés (MARQUEURS_LIEN_MAPS_ANCIENS),
 * pour remplacer un lien posé avant le changement plutôt que d'en
 * empiler un deuxième. Tout ce qui précède le repère, c'est-à-dire tout
 * ce que quelqu'un a pu écrire à la main, reste intact.
 */
function ajouterLienMapsDescription_(evt, url) {
  var description = evt.getDescription() || '';
  var indexMarqueur = positionLienMaps_(description);   // import.gs

  var descriptionBase = indexMarqueur === -1
    ? description
    : description.substring(0, indexMarqueur).replace(/\s+$/, '');

  var bloc = MARQUEUR_LIEN_MAPS + '\n' + url;
  var nouvelleDescription = descriptionBase ? descriptionBase + '\n\n' + bloc : bloc;

  evt.setDescription(nouvelleDescription);
}