/**
 * IMPORT
 *
 * Importe la route telle qu'elle est actuellement dans le calendrier,
 * sans recalculer l'horaire, et l'écrit dans la carte "Actuel" de
 * Détails des routes.
 *
 * Contient aussi lireDonneesJournee_(), qui lit le calendrier et détecte
 * le type de chaque RDV. optimize.gs appelle cette fonction plutôt que de
 * relire le calendrier une deuxième fois pour la même journée.
 *
 * Dépend des constantes définies dans config.gs.
 */

// ---------------------------------------------------------------------------
// IMPORT "TEL QUEL"
// ---------------------------------------------------------------------------

/**
 * Importe la route telle qu'elle est actuellement dans le calendrier.
 * Les heures des RDV restent celles du calendrier ; seuls les trajets
 * entre les arrêts sont calculés (Maps), pour connaître la distance et
 * le temps de route réels de l'ordre actuel. Départ et Retour portent
 * une heure estimée, pour que le tableau de bord puisse lire un Début
 * et une Fin de journée directement dans la liste.
 *
 * Retourne true si l'écriture a eu lieu, false si l'import s'est arrêté
 * sur une alerte (technicien, date ou onglet manquant). chargerEtOptimiser()
 * (interface.gs) s'en sert pour ne pas lancer l'optimisation par-dessus
 * un import qui n'a pas eu lieu.
 *
 * Aucun toast de progression ici : la vue d'ensemble ("Étape 1 sur 3")
 * vient de chargerEtOptimiser() dans interface.gs, ça évite d'empiler
 * deux niveaux de notifications pour la même opération.
 */
function importerRouteActuelle() {
  lireParametresGlobaux_();

  var ss = SpreadsheetApp.getActive();
  var shTableau = ss.getSheetByName(SHEET_TABLEAU);
  var shDetails = ss.getSheetByName(SHEET_DETAILS);

  if (!shTableau) { alerte('Onglet "' + SHEET_TABLEAU + '" introuvable.'); return false; }
  if (!shDetails) { alerte('Onglet "' + SHEET_DETAILS + '" introuvable.'); return false; }

  var nomTech = String(shTableau.getRange(CELLULE_TECHNICIEN).getValue() || '').trim();
  var dateVal = shTableau.getRange(CELLULE_DATE).getValue();

  if (!nomTech) {
    alerte('Aucun technicien dans la cellule ' + CELLULE_TECHNICIEN + '.');
    return false;
  }
  if (!(dateVal instanceof Date) || isNaN(dateVal.getTime())) {
    alerte('Aucune date valide dans la cellule ' + CELLULE_DATE + '.');
    return false;
  }

  var d = lireDonneesJournee_(nomTech, dateVal);
  if (!d) { return false; }   // lireDonneesJournee_ a déjà affiché l'alerte

  // Affiché ici seulement (pas dans optimiserRoutes(), qui appelle aussi
  // lireDonneesJournee_ juste après dans le même enchaînement), pour ne
  // pas répéter le même avertissement deux fois de suite.
  if (d.avertissementEntrepot) { alerte(d.avertissementEntrepot); }

  // Vérifié une seule fois ici, avant d'écrire quoi que ce soit : Actuel
  // et les 4 scénarios optimisés partagent toujours le même nombre de
  // RDV, d'ignorés et d'infos (seul l'ordre change), donc cette seule
  // vérification protège les cinq cartes. Mieux vaut arrêter tout
  // l'import maintenant, proprement, qu'écrire une carte tronquée pour
  // "Actuel" puis laisser optimize.gs répéter la même troncature quatre
  // fois de plus.
  var lignesRequises = ligneRequisesMax_(d);
  var lignesDisponibles = HAUTEUR_CARTE - LIGNE_ENTETES_CARTE;
  if (lignesRequises > lignesDisponibles) {
    alerte(
      'La journée de ' + nomTech + ' compte trop de rendez-vous et d\'événements ' +
      '(environ ' + lignesRequises + ' lignes nécessaires, ' + lignesDisponibles + ' disponibles) ' +
      'pour tenir dans une carte de Détails des routes.\n\n' +
      'Augmente "nb de lignes par route" dans Paramètres (au moins à ' + lignesRequises +
      '), puis relance Charger et optimiser.'
    );
    return false;
  }

  // Efface tout ce qui traîne sous la dernière carte (restes d'une
  // époque où les cartes étaient plus hautes). Ne coûte un appel que s'il
  // y a réellement quelque chose à effacer.
  nettoyerSousCartes_(shDetails);

  // --- Arrêts et trajets réels, ordre du calendrier -------------------------
  var arrets  = construireArrets_(d.rdv, d.adresseEntrepot);
  var mesure  = mesurerArrets_(arrets, d.adresseMaison, d.adresseMaison);
  var horaire = estimerHoraireActuel_(arrets, mesure.trajets);

  // --- Construction des lignes de la liste ----------------------------------
  var lignes = construireLignesListe_(arrets, mesure.trajets, horaire, d.adresseMaison, d.tz, d.seuilMin,
                                      d.entrepotExistant, d.dinerExistant);

  // --- Écriture dans la carte "Actuel" ---------------------------------------
  ecrireCarte_(shDetails, 0, {
    nom: 'Actuel',
    technicien: nomTech,
    date: dateVal,
    nbRdv: d.rdv.length,
    nbIgnores: d.ignores.length,
    nbInfos: d.infos.length,
    lignes: lignes,
    ignores: d.ignores,
    infos: d.infos,
    infoJournee: d.infoJournee
  });

  shDetails.hideColumns(NB_COLONNES);
  return true;
}

/**
 * Efface le contenu et la mise en forme de tout ce qui se trouve sous la
 * dernière carte de Détails des routes. Quand "nb de lignes par route"
 * est réduit, les cartes remontent et les anciennes, plus bas, ne sont
 * plus jamais réécrites : elles restaient là indéfiniment.
 */
function nettoyerSousCartes_(sheet) {
  var premiereLigneLibre = CARTES.length * HAUTEUR_CARTE + 1;
  var derniereLigne = sheet.getLastRow();
  if (derniereLigne < premiereLigneLibre) { return; }

  sheet.getRange(premiereLigneLibre, 1, derniereLigne - premiereLigneLibre + 1, NB_COLONNES)
       .clearContent().clearFormat();
}

/**
 * Estime le nombre de lignes qu'une carte va demander : la liste
 * (en-têtes, Départ, Entrepôt éventuel, chaque RDV, Retour), plus les
 * blocs Ignorés et Infos s'il y en a. Ajoute une ligne de marge pour la
 * pause dîner : "Actuel" n'en a jamais (import.gs ne retouche pas
 * l'horaire), mais un scénario optimisé peut en ajouter une, et c'est
 * toujours à partir des données d'"Actuel" que ce calcul est fait. Une
 * estimation légèrement pessimiste plutôt qu'une carte qui déborde.
 */
function ligneRequisesMax_(d) {
  var listeMax = 1                                                    // en-têtes ('#', 'Début', ...)
    + 1                                                                // Départ
    + ((d.adresseEntrepot && contientUnSuivi_(d.rdv)) ? 1 : 0)         // Entrepôt
    + d.rdv.length                                                    // les RDV
    + 1                                                                // marge : pause dîner possible
    + 1;                                                               // Retour

  var ignoresMax = d.ignores.length ? 1 + d.ignores.length : 0;
  var infosMax   = d.infos.length   ? 1 + d.infos.length   : 0;

  return listeMax + ignoresMax + infosMax;
}

/**
 * Résout le technicien et récupère les événements de sa journée depuis le
 * calendrier, sans aucune retouche d'horaire. Sépare l'événement
 * informatif du début de journée du reste et détecte le type de chaque
 * RDV. Partagée entre importerRouteActuelle() (ci-dessus) et
 * optimiserRoutes() (optimize.gs), pour ne lire le calendrier et calculer
 * les types qu'une seule fois par appel de menu.
 *
 * Retourne null (et affiche l'alerte correspondante) si le technicien,
 * ses paramètres ou son calendrier sont introuvables.
 */
function lireDonneesJournee_(nomTech, dateVal) {
  var shParams = SpreadsheetApp.getActive().getSheetByName(SHEET_PARAMS);
  if (!shParams) { alerte('Onglet "' + SHEET_PARAMS + '" introuvable.'); return null; }

  var techniciens = lireTable_(shParams, COL_TECH_NOM);
  var services    = lireTable_(shParams, COL_SERVICE_TYPE);

  var tech = null;
  for (var i = 0; i < techniciens.length; i++) {
    if (normaliser_(champ_(techniciens[i], COL_TECH_NOM)) === normaliser_(nomTech)) {
      tech = techniciens[i];
      break;
    }
  }
  if (!tech) { alerte('Le technicien "' + nomTech + '" n\'est pas dans Paramètres.'); return null; }

  var adresseEntrepot = String(champ_(tech, COL_TECH_ENTREPOT) || '').trim();
  var adresseMaison   = String(champ_(tech, COL_TECH_MAISON)   || '').trim();
  var nomCal          = String(champ_(tech, COL_TECH_CALENDAR) || '').trim();

  if (!nomCal) { alerte('Aucun calendrier défini pour ' + nomTech + '.'); return null; }

  var cals = CalendarApp.getCalendarsByName(nomCal);
  if (!cals.length) {
    alerte('Aucun calendrier nommé "' + nomCal + '" accessible avec ce compte.');
    return null;
  }

  var typeDefaut = trouverTypeDefaut_(services);
  var typeLong   = trouverTypeLong_(services);
  var seuilMin   = typeDefaut ? dureeEnMinutes_(champ_(typeDefaut, COL_SERVICE_DUREE)) : null;

  // --- Lecture du calendrier, aucune retouche d'horaire ---------------------
  var tz = SpreadsheetApp.getActive().getSpreadsheetTimeZone();
  var events = cals[0].getEventsForDay(dateVal);
  events.sort(function (a, b) { return a.getStartTime() - b.getStartTime(); });

  // Le tout premier événement de la journée est toujours l'info du jour
  // (secteur de la journée), peu importe le tag [INFO] : d'abord par
  // l'ancienne méthode (pas de Lieu rempli, pas sur la journée
  // complète), et seulement en repli, si celle-ci n'a rien trouvé, par
  // le tag [INFO] sur ce même premier événement. On le retire du lot
  // avant de traiter le reste, pour qu'il n'atterrisse ni dans les RDV
  // ni dans les événements ignorés ou infos.
  var infoJournee = null;
  var eventsRdv = events;

  if (events.length) {
    var premier = events[0];
    var estAllDayPremier = premier.isAllDayEvent();
    var estInfoParAdresse = !estAllDayPremier && !String(premier.getLocation() || '').trim();
    var estInfoParTag = !estAllDayPremier && !estInfoParAdresse &&
      estInfo_(trouverServiceParTag_(premier.getTitle() || '', services));

    if (estInfoParAdresse || estInfoParTag) {
      infoJournee = construireInfoJournee_(premier, tz);
      eventsRdv = events.slice(1);
    }
  }

  var rdv = [], ignores = [], infos = [];

  // Heures réelles des événements Entrepôt et Dîner déjà au calendrier
  // (créés par un export précédent). Ils ne sont jamais traités comme
  // des RDV, mais la carte "Actuel" les affiche à leur heure réelle,
  // pour que le calendrier visuel reflète vraiment ce qui est au
  // calendrier aujourd'hui.
  var entrepotExistant = null;
  var dinerExistant = null;

  for (var j = 0; j < eventsRdv.length; j++) {
    var ev = eventsRdv[j];
    var titre = ev.getTitle() || '(sans titre)';

    // Vérifié en tout premier, avant même le tag [INFO] : Entrepôt et
    // Dîner sont des événements que le script lui-même crée et gère
    // (export.gs), reconnus par une étiquette invisible (ou, pour les
    // plus anciens, par un marqueur dans leur description). Ils ne
    // doivent jamais être traités comme un vrai RDV ni comme un ignoré,
    // sans quoi le prochain calcul les confondrait avec un rendez-vous
    // du client.
    var genreSpecial = genreEvenementSpecial_(ev);
    if (genreSpecial === VALEUR_TAG_ENTREPOT) {
      entrepotExistant = { debut: ev.getStartTime(), fin: ev.getEndTime() };
      continue;
    }
    if (genreSpecial === VALEUR_TAG_DINER) {
      dinerExistant = { debut: ev.getStartTime(), fin: ev.getEndTime() };
      continue;
    }

    // Vérifié avant tout le reste : un événement tagué [INFO] ne doit
    // jamais atterrir dans les RDV ni dans les ignorés, peu importe
    // qu'il ait une adresse ou s'étende sur la journée complète.
    if (estInfo_(trouverServiceParTag_(titre, services))) {
      infos.push({
        titre: titre,
        debut: formatHeure_(ev.getStartTime(), tz),
        fin: formatHeure_(ev.getEndTime(), tz)
      });
      continue;
    }

    if (ev.isAllDayEvent()) {
      ignores.push([titre, 'Événement sur la journée complète']);
      continue;
    }

    var adresse = String(ev.getLocation() || '').trim();
    if (!adresse) {
      ignores.push([titre, 'Aucune adresse dans le champ Lieu']);
      continue;
    }

    var dureeReelle = Math.round((ev.getEndTime() - ev.getStartTime()) / 60000);
    var detection = detecterType_(titre, dureeReelle, services, typeDefaut, typeLong, seuilMin);
    var typeNom = detection.service ? String(champ_(detection.service, COL_SERVICE_TYPE)) : 'Type inconnu';

    rdv.push({
      genre: 'rdv',
      id: ev.getId(),
      debut: ev.getStartTime(),
      fin: ev.getEndTime(),
      duree: dureeReelle,
      dureeReelle: dureeReelle,
      sourceDuree: 'calendrier',
      methode: detection.methode,
      type: typeNom,
      estSuivi: normaliser_(typeNom) === normaliser_(TYPE_DECLENCHE_ENTREPOT),
      titre: titre,
      adresse: adresse
    });
  }

  rdv.sort(function (a, b) { return a.debut - b.debut; });

  var aUnSuivi = rdv.some(function (r) { return r.estSuivi; });
  if (aUnSuivi && !adresseEntrepot) {
    ignores.push(['Entrepôt', 'ADRESSE MANQUANTE : le passage à l\'entrepôt n\'a pas pu être ajouté']);
  }

  // Avertissement doux plutôt qu'une suppression automatique
  // (irréversible) : un événement Entrepôt existe déjà au calendrier,
  // mais plus aucun suivi d'installation ne le justifie aujourd'hui
  // (probablement annulé depuis). C'est à l'utilisatrice de décider de
  // le supprimer ou non.
  var avertissementEntrepot = null;
  if (entrepotExistant && !aUnSuivi) {
    avertissementEntrepot =
      'Un événement "' + TITRE_EVENEMENT_ENTREPOT + '" existe déjà au calendrier de ' + nomTech +
      ' aujourd\'hui, mais aucun suivi d\'installation n\'y est prévu.\n\n' +
      'Tu peux le supprimer du calendrier si tu n\'en as plus besoin.';
  }

  return {
    tech: tech,
    adresseEntrepot: adresseEntrepot,
    adresseMaison: adresseMaison,
    services: services,
    typeDefaut: typeDefaut,
    typeLong: typeLong,
    seuilMin: seuilMin,
    tz: tz,
    rdv: rdv,
    ignores: ignores,
    infos: infos,
    infoJournee: infoJournee,
    avertissementEntrepot: avertissementEntrepot,
    entrepotExistant: entrepotExistant,
    dinerExistant: dinerExistant
  };
}

/**
 * Construit l'objet infoJournee à partir d'un événement calendrier.
 * Utilisée pour les deux chemins qui peuvent désigner l'info du jour
 * (par adresse manquante, ou en repli par le tag [INFO]).
 *
 * Le bloc du lien Maps ajouté par un export précédent est retiré de la
 * description : il ne sert à rien dans la ligne Secteur (le lien du
 * scénario est déjà dans la colonne Adresse) et il gonflait la hauteur
 * de la ligne.
 */
function construireInfoJournee_(ev, tz) {
  var description = String(ev.getDescription() || '');
  var positionLien = positionLienMaps_(description);
  if (positionLien !== -1) { description = description.substring(0, positionLien); }

  return {
    id: ev.getId(),
    titre: ev.getTitle() || '(sans titre)',
    description: description.trim(),
    debut: formatHeure_(ev.getStartTime(), tz),
    fin: formatHeure_(ev.getEndTime(), tz)
  };
}

/**
 * Position, dans une description, du repère du lien Maps (libellé
 * actuel ou ancien, le premier trouvé), ou -1 s'il n'y en a pas.
 * Partagée par import.gs (affichage de l'info du jour) et export.gs
 * (remplacement du lien).
 */
function positionLienMaps_(description) {
  var marqueurs = [MARQUEUR_LIEN_MAPS].concat(MARQUEURS_LIEN_MAPS_ANCIENS);
  var position = -1;
  for (var i = 0; i < marqueurs.length; i++) {
    var idx = description.indexOf(marqueurs[i]);
    if (idx !== -1 && (position === -1 || idx < position)) { position = idx; }
  }
  return position;
}

/**
 * Retourne VALEUR_TAG_ENTREPOT ou VALEUR_TAG_DINER si l'événement est
 * un des deux événements gérés par le script, null sinon. Regarde
 * d'abord l'étiquette invisible, puis, en repli, l'ancien marqueur
 * visible dans la description (événements exportés avant le changement).
 * Partagée par import.gs et export.gs.
 */
function genreEvenementSpecial_(ev) {
  var tag = ev.getTag(CLE_TAG_EVENEMENT_SPECIAL);
  if (tag === VALEUR_TAG_ENTREPOT || tag === VALEUR_TAG_DINER) { return tag; }

  var description = String(ev.getDescription() || '');
  if (description.indexOf(ANCIEN_MARQUEUR_ENTREPOT) !== -1) { return VALEUR_TAG_ENTREPOT; }
  if (description.indexOf(ANCIEN_MARQUEUR_DINER) !== -1)    { return VALEUR_TAG_DINER; }
  return null;
}

/**
 * Construit les lignes de la liste, mêmes 10 colonnes que la V1.
 * Départ et Retour portent l'heure estimée dans Début ET Fin, pour
 * qu'une formule du tableau de bord puisse lire l'une ou l'autre colonne
 * sans se soucier de laquelle a été choisie.
 *
 * entrepotExistant et dinerExistant ({ debut, fin }, ou null) sont les
 * événements Entrepôt et Dîner déjà au calendrier. S'ils existent,
 * l'Entrepôt prend son heure réelle (sinon il reste sans heure, donc
 * absent du calendrier visuel) et une ligne Dîner est insérée à sa
 * place chronologique parmi les RDV.
 */
function construireLignesListe_(arrets, trajets, horaire, adresseMaison, tz, seuilMin,
                                entrepotExistant, dinerExistant) {
  var lignes = [];

  lignes.push(['#', 'Début', 'Fin', 'Durée (min)', 'Trajet (min)', 'Trajet (km)',
               'Type', 'Client / titre', 'Adresse', 'Note', 'ID événement']);

  var heureDepart = horaire.depart ? formatHeure_(horaire.depart, tz) : '';
  lignes.push(['Départ', heureDepart, heureDepart, '', '', '',
               'Maison', 'Départ de la maison', adresseMaison, horaire.noteDepart, '']);

  var ligneDiner = dinerExistant ? [
    'Dîner', formatHeure_(dinerExistant.debut, tz), formatHeure_(dinerExistant.fin, tz),
    Math.round((dinerExistant.fin - dinerExistant.debut) / 60000), '', '',
    'Pause', 'Pause dîner', '', 'Heure tirée du calendrier', ''
  ] : null;
  var dinerPlace = !ligneDiner;

  var rang = 0;
  for (var i = 0; i < arrets.length; i++) {
    var a  = arrets[i];
    var tr = trajets[i + 1];

    if (a.genre === 'entrepot') {
      if (entrepotExistant) {
        lignes.push(['Entrepôt',
          formatHeure_(entrepotExistant.debut, tz), formatHeure_(entrepotExistant.fin, tz),
          Math.round((entrepotExistant.fin - entrepotExistant.debut) / 60000),
          valeurTrajet_(tr, 'min'), valeurTrajet_(tr, 'km'),
          'Entrepôt', 'Cueillette des pièces', a.adresse,
          'Heure tirée du calendrier', '']);
      } else {
        lignes.push(['Entrepôt', '', '', a.duree,
          valeurTrajet_(tr, 'min'), valeurTrajet_(tr, 'km'),
          'Entrepôt', 'Cueillette des pièces', a.adresse,
          'Arrêt ajouté par le script, ' + DUREE_ENTREPOT_MIN + ' min estimées', '']);
      }
      continue;
    }

    if (!dinerPlace && a.debut >= dinerExistant.debut) {
      lignes.push(ligneDiner);
      dinerPlace = true;
    }

    rang++;
    lignes.push([
      rang, formatHeure_(a.debut, tz), formatHeure_(a.fin, tz), a.duree,
      valeurTrajet_(tr, 'min'), valeurTrajet_(tr, 'km'),
      a.type, a.titre, a.adresse,
      noteLigne_(a, tr, seuilMin), a.id
    ]);
  }

  if (!dinerPlace) { lignes.push(ligneDiner); }

  var trRetour = trajets[trajets.length - 1];
  var heureRetour = horaire.finJournee ? formatHeure_(horaire.finJournee, tz) : '';
  lignes.push(['Retour', heureRetour, heureRetour, '',
               valeurTrajet_(trRetour, 'min'), valeurTrajet_(trRetour, 'km'),
               'Maison', 'Retour à la maison', adresseMaison, horaire.noteFin, '']);

  return lignes;
}

/**
 * Écrit une carte complète (en-tête, liste, ignorés, infos) à sa
 * position fixe dans Détails des routes. Efface toute la hauteur
 * réservée avant d'écrire.
 */
function ecrireCarte_(sheet, indexCarte, carte) {
  var ligneDebut = 1 + indexCarte * HAUTEUR_CARTE;

  sheet.getRange(ligneDebut, 1, HAUTEUR_CARTE, NB_COLONNES).clearContent().clearFormat();

  sheet.getRange(ligneDebut, 1, 1, 6).setValues([[
    carte.nom.toUpperCase(), carte.technicien, carte.date, carte.nbRdv, carte.nbIgnores, carte.nbInfos
  ]]);
  sheet.getRange(ligneDebut, 1, 1, 6).setFontWeight('bold');
  sheet.getRange(ligneDebut, 3).setNumberFormat('yyyy-mm-dd');

  if (carte.infoJournee) {
    sheet.getRange(ligneDebut + 1, 1, 1, NB_COLONNES).setValues([[
      'Secteur', carte.infoJournee.debut, carte.infoJournee.fin, '', '', '',
      'Info du jour', carte.infoJournee.titre, carte.lienMaps || '',
      carte.infoJournee.description, carte.infoJournee.id
    ]]);
    sheet.getRange(ligneDebut + 1, 1).setFontWeight('bold');
  }

  var ligneEntetes = ligneDebut + LIGNE_ENTETES_CARTE;

  // La liste ne doit jamais déborder dans la carte suivante. Si elle est
  // trop longue pour la hauteur réservée, on écrit ce qui tient et on
  // avertit plutôt que d'écraser silencieusement la carte d'à côté.
  var maxLignesListe = HAUTEUR_CARTE - LIGNE_ENTETES_CARTE;
  var lignesAEcrire = carte.lignes;
  var tronque = false;
  if (lignesAEcrire.length > maxLignesListe) {
    lignesAEcrire = lignesAEcrire.slice(0, maxLignesListe);
    tronque = true;
  }

  sheet.getRange(ligneEntetes, 1, lignesAEcrire.length, NB_COLONNES).setValues(lignesAEcrire);
  sheet.getRange(ligneEntetes, 1, 1, NB_COLONNES)
       .setFontWeight('bold').setBackground(COULEUR_ENTETE).setFontColor('#ffffff');

  if (tronque) {
    alerte('La carte "' + carte.nom + '" est trop courte pour ' + carte.lignes.length +
           ' lignes (en-tête, Départ, RDV et Retour compris). Seules les ' +
           maxLignesListe + ' premières ont été écrites.\n\n' +
           'Augmente "nb de lignes par route" dans Paramètres.');
    return;
  }

  var ligneApresListe = ligneEntetes + lignesAEcrire.length + 1;

  var lignesIgnores = carte.ignores.map(function (item) {
    return ['', '', '', '', '', '', '', item[0], '', item[1], ''];
  });
  var ligneApresIgnores = ecrireBlocEvenements_(sheet, ligneDebut, ligneApresListe,
    'Ignorés', 'Événements non retenus', lignesIgnores, carte.nom);

  var lignesInfos = carte.infos.map(function (item) {
    return ['', item.debut, item.fin, '', '', '', '', item.titre, '', '', ''];
  });
  ecrireBlocEvenements_(sheet, ligneDebut, ligneApresIgnores,
    'Infos', 'Événements exclus (tag [INFO])', lignesInfos, carte.nom);
}

/**
 * Écrit un bloc d'événements annexe (Ignorés ou Infos) juste après
 * ligneDebutBloc, si la hauteur réservée le permet. Ne fait rien si
 * lignesBloc est vide. Retourne la ligne juste après ce qui a été écrit
 * (ou ligneDebutBloc telle quelle si le bloc était vide ou n'a pas pu
 * être écrit), pour que l'appelant sache où enchaîner le bloc suivant.
 */
function ecrireBlocEvenements_(sheet, ligneCarte, ligneDebutBloc, etiquette, entete, lignesBloc, nomCarte) {
  if (!lignesBloc.length) { return ligneDebutBloc; }

  var bloc = [[etiquette, '', '', '', '', '', '', entete, '', '', '']].concat(lignesBloc);
  var hauteurDispo = HAUTEUR_CARTE - (ligneDebutBloc - ligneCarte);

  if (hauteurDispo < bloc.length) {
    alerte('La carte "' + nomCarte + '" est pleine, la liste "' + etiquette + '" n\'a pas pu ' +
           'être écrite. Augmente "nb de lignes par route" dans Paramètres.');
    return ligneDebutBloc;
  }

  sheet.getRange(ligneDebutBloc, 1, bloc.length, NB_COLONNES).setValues(bloc);
  return ligneDebutBloc + bloc.length;
}

// ---------------------------------------------------------------------------
// ARRÊTS ET TRAJETS
// ---------------------------------------------------------------------------

/**
 * Construit la liste des arrêts à partir d'une liste de RDV ordonnée.
 * Dès qu'un suivi d'installation est prévu dans la journée, l'arrêt à
 * l'entrepôt ouvre systématiquement la journée : les pièces sont
 * ramassées avant de commencer la tournée.
 */
function construireArrets_(liste, adresseEntrepot) {
  var arrets = [];

  if (adresseEntrepot && contientUnSuivi_(liste)) {
    arrets.push({
      genre: 'entrepot',
      adresse: adresseEntrepot,
      duree: DUREE_ENTREPOT_MIN,
      type: 'Entrepôt',
      titre: 'Cueillette des pièces',
      estSuivi: false
    });
  }

  for (var i = 0; i < liste.length; i++) { arrets.push(liste[i]); }
  return arrets;
}

function contientUnSuivi_(liste) {
  for (var i = 0; i < liste.length; i++) { if (liste[i].estSuivi) { return true; } }
  return false;
}

/**
 * Mesure une séquence d'arrêts.
 * trajets[k] = trajet menant à l'arrêt k (0 = maison au départ,
 * 1..n = arrêts, n+1 = retour). trajets[0] vaut toujours null.
 */
function mesurerArrets_(arrets, adresseDepart, adresseArrivee) {
  var sequence = [adresseDepart];
  for (var i = 0; i < arrets.length; i++) { sequence.push(arrets[i].adresse); }
  sequence.push(adresseArrivee);

  var trajets = [null];
  var totalMin = 0, totalKm = 0, nbErreurs = 0;

  for (var q = 1; q < sequence.length; q++) {
    if (!sequence[q - 1] || !sequence[q]) {
      trajets.push({ erreur: 'Adresse manquante' });
      nbErreurs++;
      continue;
    }
    var t = calculerTrajet_(sequence[q - 1], sequence[q]);
    trajets.push(t);
    if (t && !t.erreur) { totalMin += t.min; totalKm += t.km; }
    else { nbErreurs++; }
  }

  var totalSurPlace = 0, totalFacturation = 0;
  for (var u = 0; u < arrets.length; u++) {
    totalSurPlace += arrets[u].duree;
    if (arrets[u].genre === 'rdv') { totalFacturation += FACTURATION_MIN; }
  }

  return { trajets: trajets, totalMin: totalMin, totalKm: totalKm,
           totalSurPlace: totalSurPlace + totalFacturation,
           totalFacturation: totalFacturation,
           nbErreurs: nbErreurs };
}

/**
 * Trajet routier entre deux adresses, en minutes et kilomètres réels.
 * Chaque segment est calculé séparément : si une adresse est mauvaise,
 * seul ce segment échoue et on sait lequel.
 *
 * Deux niveaux de cache, du plus rapide au plus lent :
 *   1. CACHE_TRAJETS, en mémoire, pour la durée de l'exécution ;
 *   2. le cache du document (CacheService), qui survit d'un calcul à
 *      l'autre pendant CACHE_TRAJETS_SECONDES. C'est lui qui accélère le
 *      cas le plus fréquent : recalculer la même journée après avoir
 *      ajouté ou retiré un rendez-vous.
 * Maps n'est interrogé que si aucun des deux ne connaît le trajet. Un
 * trajet en erreur n'est jamais gardé d'un calcul à l'autre : l'adresse
 * sera peut-être corrigée entre-temps.
 */
function calculerTrajet_(origine, destination) {
  var cle = origine + ' >> ' + destination;
  if (CACHE_TRAJETS[cle]) { return CACHE_TRAJETS[cle]; }

  var cleDurable = cleCacheTrajet_(cle);
  var connu = lireTrajetDurable_(cleDurable);
  if (connu) {
    CACHE_TRAJETS[cle] = connu;
    return connu;
  }

  var resultat;
  try {
    var reponse = Maps.newDirectionFinder()
      .setOrigin(origine)
      .setDestination(destination)
      .setMode(Maps.DirectionFinder.Mode[MODE_TRAJET])
      .getDirections();

    if (!reponse || !reponse.routes || !reponse.routes.length) {
      resultat = { erreur: 'Aucune route trouvée' };
    } else {
      var legs = reponse.routes[0].legs;
      var secondes = 0, metres = 0;
      for (var i = 0; i < legs.length; i++) {
        secondes += legs[i].duration.value;
        metres   += legs[i].distance.value;
      }
      resultat = { min: Math.round(secondes / 60), km: arrondir_(metres / 1000) };
    }
  } catch (e) {
    resultat = { erreur: 'Maps : ' + e.message };
  }

  CACHE_TRAJETS[cle] = resultat;
  if (!resultat.erreur) { ecrireTrajetDurable_(cleDurable, resultat); }
  return resultat;
}

/**
 * Clé du cache durable pour un trajet. Les adresses sont trop longues
 * (et contiennent des caractères trop variés) pour servir de clé telles
 * quelles, d'où l'empreinte MD5. Le mode de trajet fait partie de la
 * clé : un trajet en voiture et un trajet à pied ne se confondent pas.
 */
function cleCacheTrajet_(cle) {
  var octets = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, cle, Utilities.Charset.UTF_8);
  return PREFIXE_CACHE_TRAJET + MODE_TRAJET + ':' + Utilities.base64EncodeWebSafe(octets);
}

/**
 * Relit un trajet du cache durable, ou null s'il n'y est pas (ou plus).
 * Le cache ne doit jamais faire échouer un calcul : au moindre doute on
 * retourne null, et Maps sera simplement interrogé.
 */
function lireTrajetDurable_(cleDurable) {
  try {
    var brut = CacheService.getDocumentCache().get(cleDurable);
    if (!brut) { return null; }
    var t = JSON.parse(brut);
    if (t && typeof t.min === 'number' && typeof t.km === 'number') {
      return { min: t.min, km: t.km };
    }
    return null;
  } catch (e) {
    return null;
  }
}

function ecrireTrajetDurable_(cleDurable, trajet) {
  try {
    CacheService.getDocumentCache().put(
      cleDurable, JSON.stringify({ min: trajet.min, km: trajet.km }), CACHE_TRAJETS_SECONDES);
  } catch (e) {
    console.warn('Cache des trajets, écriture ignorée : ' + e.message);
  }
}

function valeurTrajet_(t, champ) {
  if (!t || t.erreur) { return ''; }
  return champ === 'min' ? t.min : t.km;
}

// ---------------------------------------------------------------------------
// HORAIRE ESTIMÉ (route non retouchée)
// ---------------------------------------------------------------------------

/**
 * Estime l'heure de départ et l'heure de fin de la route ACTUELLE, en
 * partant des heures réelles du calendrier et en ajoutant les trajets.
 * Le premier RDV du calendrier sert de point d'ancrage.
 */
function estimerHoraireActuel_(arrets, trajets) {
  var premier = -1, dernier = -1;
  for (var i = 0; i < arrets.length; i++) {
    if (arrets[i].genre === 'rdv') {
      if (premier === -1) { premier = i; }
      dernier = i;
    }
  }

  if (premier === -1) {
    return { depart: null, finJournee: null,
             noteDepart: 'Aucun RDV dans la journée.', noteFin: '' };
  }

  var avant = 0, incomplet = false;
  for (var k = 0; k <= premier; k++) {
    var t1 = trajets[k + 1];
    if (t1 && !t1.erreur) { avant += t1.min; } else { incomplet = true; }
    if (k < premier) { avant += arrets[k].duree; }
  }
  var depart = new Date(arrets[premier].debut.getTime() - avant * 60000);

  var apres = FACTURATION_MIN;
  for (var q = dernier + 1; q < trajets.length; q++) {
    var t2 = trajets[q];
    if (t2 && !t2.erreur) { apres += t2.min; } else { incomplet = true; }
    if (q - 1 < arrets.length && q - 1 > dernier) { apres += arrets[q - 1].duree; }
  }
  var fin = new Date(arrets[dernier].fin.getTime() + apres * 60000);

  var suffixe = incomplet ? ' Estimation incomplète, un trajet manque.' : '';

  return {
    depart: depart,
    finJournee: fin,
    noteDepart: 'Départ estimé pour arriver à l\'heure au premier RDV.' + suffixe,
    noteFin: 'Fin estimée après le dernier RDV.' + suffixe
  };
}

// ---------------------------------------------------------------------------
// DÉTECTION DU TYPE DE RDV
// ---------------------------------------------------------------------------

function trouverTypeDefaut_(services) {
  for (var i = 0; i < services.length; i++) {
    if (!String(champ_(services[i], COL_SERVICE_TAG) || '').trim()) { return services[i]; }
  }
  return null;
}

function trouverTypeLong_(services) {
  for (var i = 0; i < services.length; i++) {
    var d = dureeEnMinutes_(champ_(services[i], COL_SERVICE_DUREE));
    if (d === null || d <= 0) { return services[i]; }
  }
  return null;
}

/**
 * Retourne le service dont le tag apparaît dans le titre (normalisé), ou
 * null si aucun tag ne correspond. Partagée par detecterType_
 * (classement normal d'un RDV) et par la détection [INFO] dans
 * lireDonneesJournee_, qui doit pouvoir vérifier le tag AVANT même de
 * savoir si l'événement a une adresse ou s'étend sur la journée
 * complète, donc avant d'appeler detecterType_ au grand complet.
 */
function trouverServiceParTag_(titre, services) {
  var t = normaliser_(titre);
  for (var i = 0; i < services.length; i++) {
    var tag = String(champ_(services[i], COL_SERVICE_TAG) || '').trim();
    if (!tag) { continue; }

    var variantes = variantesTag_(tag);
    for (var v = 0; v < variantes.length; v++) {
      if (t.indexOf(variantes[v]) !== -1) { return services[i]; }
    }
  }
  return null;
}

/**
 * Construit les deux formes acceptées d'un tag : [MOT] et #MOT. Peu
 * importe laquelle des deux est saisie dans la colonne Tag de
 * Paramètres, les deux formes sont reconnues dans le titre d'un
 * rendez-vous ; seul le mot entre les symboles compte.
 */
function variantesTag_(tag) {
  var mot = normaliser_(tag).replace(/[\[\]#]/g, '').trim();
  if (!mot) { return []; }
  return ['[' + mot + ']', '#' + mot];
}

/**
 * true si le service donné est le type "Information" (TYPE_INFO dans
 * config.gs), celui que la table Services associe au tag [INFO].
 * Accepte null (retourne false), pour rester utilisable directement sur
 * le résultat de trouverServiceParTag_ sans vérification préalable.
 */
function estInfo_(service) {
  return !!service && normaliser_(String(champ_(service, COL_SERVICE_TYPE))) === normaliser_(TYPE_INFO);
}

function detecterType_(titre, dureeReelle, services, typeDefaut, typeLong, seuilMin) {
  var parTag = trouverServiceParTag_(titre, services);
  if (parTag) { return { service: parTag, methode: 'tag' }; }

  if (typeLong && seuilMin !== null && seuilMin > 0 &&
      dureeReelle > seuilMin + TOLERANCE_DUREE_MIN) {
    return { service: typeLong, methode: 'duree' };
  }

  return { service: typeDefaut, methode: 'defaut' };
}

// ---------------------------------------------------------------------------
// TEXTES ET FORMAT
// ---------------------------------------------------------------------------

function noteLigne_(r, trajet, seuilMin) {
  if (trajet && trajet.erreur) { return MARQUEUR_TRAJET_ERREUR + ' : ' + trajet.erreur; }
  if (r.methode === 'tag')   { return 'Type par tag, durée selon ' + r.sourceDuree; }
  if (r.methode === 'duree') {
    return 'RECLASSÉ : ' + r.dureeReelle + ' min au calendrier, seuil ' +
           seuilMin + ' min. À vérifier.';
  }
  return 'Type par défaut, durée selon ' + r.sourceDuree;
}

function formatHeure_(d, tz) { return Utilities.formatDate(d, tz, 'HH:mm'); }

function arrondir_(n) { return Math.round(n * 10) / 10; }

// ---------------------------------------------------------------------------
// LECTURE DE L'ONGLET PARAMÈTRES
// ---------------------------------------------------------------------------

function lireTable_(sheet, libelleColonneA) {
  var valeurs = sheet.getDataRange().getValues();
  var ligneEntete = -1;

  for (var i = 0; i < valeurs.length; i++) {
    if (normaliser_(valeurs[i][0]) === normaliser_(libelleColonneA)) { ligneEntete = i; break; }
  }
  if (ligneEntete === -1) { return []; }

  var entetes = [];
  for (var c = 0; c < valeurs[ligneEntete].length; c++) {
    var e = String(valeurs[ligneEntete][c]).trim();
    if (!e) { break; }
    entetes.push(e);
  }

  var resultat = [];
  for (var r = ligneEntete + 1; r < valeurs.length; r++) {
    if (!String(valeurs[r][0]).trim()) { break; }
    var obj = {};
    for (var d = 0; d < entetes.length; d++) { obj[entetes[d]] = valeurs[r][d]; }
    resultat.push(obj);
  }
  return resultat;
}

function champ_(obj, nomColonne) {
  var cible = normaliser_(nomColonne);
  for (var cle in obj) {
    if (normaliser_(cle) === cible) { return obj[cle]; }
  }
  return '';
}

function normaliser_(s) {
  return String(s === null || s === undefined ? '' : s)
    .trim().toLowerCase()
    .replace(/[àâä]/g, 'a').replace(/[éèêë]/g, 'e').replace(/[îï]/g, 'i')
    .replace(/[ôö]/g, 'o').replace(/[ùûü]/g, 'u').replace(/ç/g, 'c')
    .replace(/\s+/g, ' ');
}

function dureeEnMinutes_(val) {
  if (val === '' || val === null || val === undefined) { return null; }
  if (val instanceof Date) { return val.getHours() * 60 + val.getMinutes(); }
  if (typeof val === 'number') { return Math.round(val * 24 * 60); }
  var s = String(val).trim();
  if (s.indexOf(':') !== -1) {
    var p = s.split(':');
    return Number(p[0]) * 60 + Number(p[1] || 0);
  }
  var n = Number(s);
  return isNaN(n) ? null : n;
}

function alerte(msg) { SpreadsheetApp.getUi().alert(msg); }