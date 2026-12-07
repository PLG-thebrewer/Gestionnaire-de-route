/**
 * OPTIMIZE
 *
 * Calcule les 3 routes à partir des mêmes RDV lus une seule fois (via
 * lireDonneesJournee_(), définie dans import.gs), et les écrit dans
 * leurs cartes de Détails des routes (index 1 à 3, l'index 0 reste la
 * carte "Actuel" écrite par import.gs) :
 *
 *   1. Même ordre mais réaliste : ordre du calendrier conservé, horaire
 *      recalculé (heure de départ, arrondi, facturation, pause dîner).
 *   2. Suivis en AM : les suivis d'installation d'abord, pendant que le
 *      technicien est frais, puis les appels en revenant vers la maison.
 *   3. Plus loin d'abord : le premier arrêt est le client le plus loin
 *      de la maison, puis la journée se rapproche de la maison.
 *
 * Les routes 2 et 3 sont les deux façons de faire que l'utilisatrice
 * veut comparer : aucune ne gagne d'avance. Un rendez-vous tagué
 * #PREMIER ou #DERNIER garde cette place dans les deux.
 *
 * Une fois les routes écrites, celle qui ramène le technicien à la
 * maison le plus tôt est présélectionnée (à égalité, celle qui fait le
 * moins de kilomètres), mémorisée comme suggestion et notée au journal
 * (journal.gs). Voir choisirSuggestion_.
 *
 * Deux règles d'horaire s'appliquent à tous les scénarios, voir
 * planifierArrets_ : le départ de la maison jamais avant "Début de
 * journée", et l'arrivée chez le premier client jamais avant "Arrivée min
 * chez un client".
 */

// ---------------------------------------------------------------------------
// POINT D'ENTRÉE
// ---------------------------------------------------------------------------

/**
 * Retourne true si les routes ont été écrites, false si le calcul
 * s'est arrêté sur une alerte (technicien, date, onglet ou RDV manquant).
 * chargerEtOptimiser() (interface.gs) s'en sert pour ne pas construire le
 * calendrier visuel par-dessus une optimisation qui n'a pas eu lieu.
 *
 * Aucun toast de progression ici : la vue d'ensemble ("Étape 2 sur 3")
 * vient de chargerEtOptimiser() dans interface.gs, ça évite d'empiler
 * deux niveaux de notifications pour la même opération.
 */
function optimiserRoutes() {
  // CACHE_TRAJETS n'est pas vidé ici : les trajets mesurés par
  // importerRouteActuelle(), juste avant dans la même exécution, sont
  // exactement ceux dont "Même ordre mais réaliste" a besoin.
  var debutBrut = lireParametresGlobaux_();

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

  if (!d.rdv.length) {
    alerte('Aucun RDV valide ce jour-là pour ' + nomTech + ', rien à optimiser.');
    return false;
  }

  var heureDepart = resoudreHeureDepart_(debutBrut, dateVal);
  var nbSuivis = d.rdv.filter(function (r) { return r.estSuivi; }).length;

  // Chaque appel à ecrireScenario_ retourne l'heure de fin de journée de
  // la route (Date, ou null si le trajet retour a échoué) et sa distance
  // totale, accumulées ici dans l'ordre du tableau de bord. Elles servent
  // à choisir la route qui finit le plus tôt, puis à alimenter le
  // journal, sans relire Détails des routes une fois l'écriture faite.
  var resultats = [];

  // --- 1. Même ordre mais réaliste -------------------------------------------
  resultats.push(resultatScenario_('Même ordre mais réaliste',
    ecrireScenario_(shDetails, 1, 'Même ordre mais réaliste', nomTech, d, dateVal, heureDepart,
      d.rdv, 'Ordre du calendrier conservé, horaire recalculé pour être comparable.')));

  // --- 2. Suivis en AM ---------------------------------------------------------
  var am = respecterTagsOrdre_(ordreSuivisPuisRetour_(d.rdv, d.adresseMaison, d.adresseEntrepot));
  resultats.push(resultatScenario_('Suivis en AM',
    ecrireScenario_(shDetails, 2, 'Suivis en AM', nomTech, d, dateVal, heureDepart, am.liste, am.note)));

  // --- 3. Plus loin d'abord ----------------------------------------------------
  var loin = respecterTagsOrdre_(ordrePlusLoinDAbord_(d.rdv, d.adresseMaison));
  resultats.push(resultatScenario_("Plus loin d'abord",
    ecrireScenario_(shDetails, 3, "Plus loin d'abord", nomTech, d, dateVal, heureDepart, loin.liste, loin.note)));

  var suggeree = choisirSuggestion_(resultats);
  selectionnerRoute_(shTableau, suggeree);
  if (CELLULE_ROUTE_SUGGEREE) {
    shTableau.getRange(CELLULE_ROUTE_SUGGEREE).setValue(suggeree);
  }

  // --- Journal -------------------------------------------------------------------
  var scenarios = {};
  var nbErreursMax = 0;
  for (var k = 0; k < resultats.length; k++) {
    scenarios[resultats[k].nom] = {
      fin: resultats[k].fin ? formatHeure_(resultats[k].fin, d.tz) : '',
      km: resultats[k].km
    };
    if (resultats[k].nbErreurs > nbErreursMax) { nbErreursMax = resultats[k].nbErreurs; }
  }

  var minSuivis = 0;
  for (var m = 0; m < d.rdv.length; m++) {
    if (d.rdv[m].estSuivi) { minSuivis += d.rdv[m].duree; }
  }

  var suggestion = memoriserSuggestion_(nomTech, dateVal, suggeree, scenarios,
    { nbRdv: d.rdv.length, nbSuivis: nbSuivis, minSuivis: minSuivis });
  journaliser_('Calcul', {
    technicien: nomTech,
    date: dateVal,
    suggestion: suggestion,
    detail: d.rdv.length + ' RDV, dont ' + nbSuivis + ' suivi(s)' +
            (nbErreursMax ? ', ' + nbErreursMax + ' trajet(s) non calculé(s)' : '')
  });

  // Un trajet que Maps n'a pas pu calculer compte pour 0 minute dans
  // l'horaire : la route paraît plus courte qu'elle ne l'est. On le dit
  // tout de suite plutôt que de laisser découvrir le blocage au moment de
  // copier (export.gs refuse une route qui contient un tel trajet).
  if (nbErreursMax) {
    alerte(
      'Attention : ' + nbErreursMax + ' trajet(s) n\'ont pas pu être calculé(s) par Google Maps.\n\n' +
      'Les heures affichées sont donc fausses, et la copie au calendrier sera refusée.\n\n' +
      'Regarde la colonne Note dans Détails des routes pour voir quel rendez-vous est en cause, ' +
      'corrige son adresse au calendrier (champ Lieu), puis relance Charger et optimiser.'
    );
  }

  shDetails.hideColumns(NB_COLONNES);
  return true;
}

function resultatScenario_(nom, ecrit) {
  return { nom: nom, fin: ecrit.fin, km: ecrit.km, nbErreurs: ecrit.nbErreurs };
}

/**
 * Choisit la route à suggérer parmi les résultats des routes calculées, et
 * retourne son nom.
 *
 *   1. Celle qui ramène le technicien à la maison le plus tôt.
 *   2. À heure de retour égale, celle qui fait le moins de kilomètres.
 *      L'arrondi des trajets crée souvent des égalités d'heure ; sans ce
 *      deuxième critère, c'était toujours la première de la liste (Même
 *      ordre mais réaliste) qui l'emportait, même avec un détour.
 *   3. À égalité complète, la première dans l'ordre du tableau de bord,
 *      donc celle qui change le moins le calendrier.
 *
 * Sont écartées : les routes de ROUTES_NON_SUGGEREES (config.gs), celles
 * dont l'heure de retour n'a pas pu être calculée, et celles qui
 * contiennent un trajet en erreur (leur horaire est faux, donc leur heure
 * de retour aussi). S'il ne reste rien, on se replie sur la première
 * route de la liste plutôt que de ne rien sélectionner.
 */
function choisirSuggestion_(resultats) {
  var meilleure = null;

  for (var i = 0; i < resultats.length; i++) {
    var r = resultats[i];
    if (!r.fin || r.nbErreurs) { continue; }
    if (ROUTES_NON_SUGGEREES.indexOf(r.nom) !== -1) { continue; }

    if (!meilleure) { meilleure = r; continue; }

    var ecartFin = r.fin.getTime() - meilleure.fin.getTime();
    if (ecartFin < 0 || (ecartFin === 0 && r.km < meilleure.km)) {
      meilleure = r;
    }
  }

  return (meilleure || resultats[0]).nom;
}

/**
 * Construit l'horaire planifié d'un ordre de RDV donné et l'écrit dans la
 * carte indiquée. Partagée par les routes ci-dessus, ils ne
 * diffèrent que par l'ordre des RDV qu'on leur passe et par la note
 * explicative. Retourne { fin, km, nbErreurs } : l'heure de fin de
 * journée (Date, ou null si le trajet retour n'a pas pu être calculé), la
 * distance totale en km et le nombre de trajets que Maps n'a pas pu
 * calculer, pour que l'appelant puisse comparer les routes et les
 * noter au journal sans relire les cellules une fois écrites.
 */
function ecrireScenario_(shDetails, indexCarte, nomCarte, nomTech, d, dateVal, heureDepart, liste, note) {
  var arrets  = construireArrets_(liste, d.adresseEntrepot);
  var mesure  = mesurerArrets_(arrets, d.adresseMaison, d.adresseMaison);
  var horaire = planifierArrets_(arrets, mesure.trajets, heureDepart, dateVal);

  var lignes = construireLignesPlanifiees_(horaire, d.adresseMaison, heureDepart, d.tz);

  // La note de synthèse (ordre choisi, contrainte appliquée, repli
  // éventuel) va dans la colonne Note de la ligne Départ, faute d'un
  // meilleur endroit pour l'instant. Si le départ a été retardé pour
  // respecter l'heure minimale d'arrivée chez un client, on le dit au
  // même endroit.
  lignes[1][9] = note + (horaire.noteDepart ? ' ' + horaire.noteDepart : '');

  // Le lien Google Maps du trajet complet va dans la colonne Adresse de
  // la ligne Secteur, qui n'affiche autrement rien à cet endroit. S'il
  // n'y a pas de ligne Secteur ce jour-là (aucun événement informatif
  // détecté), on le met sur la ligne Départ plutôt que de le perdre.
  var lienMaps = construireLienMaps_(arrets, d.adresseMaison);
  var formuleLien = lienMaps ? '=HYPERLINK("' + lienMaps + '"; "Ouvrir la route dans Maps")' : '';

  if (!d.infoJournee && formuleLien) {
    lignes[1][8] = formuleLien;
    formuleLien = '';
  }

  ecrireCarte_(shDetails, indexCarte, {
    nom: nomCarte,
    technicien: nomTech,
    date: dateVal,
    nbRdv: d.rdv.length,
    nbIgnores: d.ignores.length,
    nbInfos: d.infos.length,
    lignes: lignes,
    ignores: d.ignores,
    infos: d.infos,
    infoJournee: d.infoJournee,
    lienMaps: formuleLien
  });

  return { fin: horaire.finJournee, km: arrondir_(mesure.totalKm), nbErreurs: mesure.nbErreurs };
}

/**
 * Construit un lien Google Maps pour l'itinéraire complet : départ et
 * arrivée à la maison, avec chaque arrêt (entrepôt compris) comme étape
 * intermédiaire, dans l'ordre déjà calculé. Un clic ouvre Maps avec la
 * route prête à suivre, sans avoir à ressaisir les adresses une à une.
 */
function construireLienMaps_(arrets, adresseMaison) {
  if (!adresseMaison) { return ''; }

  var etapes = [];
  for (var i = 0; i < arrets.length; i++) {
    if (arrets[i].adresse) { etapes.push(arrets[i].adresse); }
  }
  if (!etapes.length) { return ''; }

  var url = 'https://www.google.com/maps/dir/?api=1'
    + '&origin=' + encodeURIComponent(adresseMaison)
    + '&destination=' + encodeURIComponent(adresseMaison)
    + '&travelmode=driving'
    + '&waypoints=' + etapes.map(encodeURIComponent).join('|');

  return url;
}

// ---------------------------------------------------------------------------
// ORDRE DES RDV
// ---------------------------------------------------------------------------

/**
 * Demande à Maps l'ordre optimal des RDV. L'origine est l'entrepôt quand
 * la journée comprend un suivi, la maison sinon. L'arrivée est toujours
 * la maison. L'entrepôt lui-même n'est pas soumis à l'optimisation : sa
 * position est fixe, en tête de journée (voir construireArrets_).
 */
function ordreOptimiseMaps_(rdv, adresseOrigine, adresseMaison) {
  if (rdv.length < 2) {
    return { liste: rdv.slice(), note: 'Moins de deux RDV, rien à optimiser.' };
  }
  if (!adresseOrigine || !adresseMaison) {
    return { liste: rdv.slice(),
             note: 'Optimisation impossible : adresse de départ ou de maison manquante.' };
  }
  if (rdv.length > MAX_WAYPOINTS) {
    return { liste: rdv.slice(),
             note: 'Plus de ' + MAX_WAYPOINTS + ' RDV, ordre du calendrier conservé.' };
  }

  var ordre = null;
  try {
    var finder = Maps.newDirectionFinder()
      .setOrigin(adresseOrigine)
      .setDestination(adresseMaison)
      .setMode(Maps.DirectionFinder.Mode[MODE_TRAJET])
      .setOptimizeWaypoints(true);

    for (var i = 0; i < rdv.length; i++) { finder.addWaypoint(rdv[i].adresse); }

    var res = finder.getDirections();
    if (res && res.routes && res.routes.length) { ordre = res.routes[0].waypoint_order; }
  } catch (e) {
    return { liste: rdv.slice(), note: 'Optimisation Maps en erreur : ' + e.message };
  }

  if (!ordre || ordre.length !== rdv.length) {
    return { liste: rdv.slice(), note: 'Maps n\'a pas retourné d\'ordre exploitable.' };
  }

  var liste = [];
  for (var k = 0; k < ordre.length; k++) { liste.push(rdv[ordre[k]]); }
  return { liste: liste, note: 'Ordre calculé par Google Maps.' };
}

/**
 * Route "Suivis en AM" : tous les suivis d'installation d'abord, puis les
 * appels de service. Chaque groupe est ordonné par Maps, les suivis à
 * partir de l'entrepôt (où les pièces sont ramassées), les appels à
 * partir du dernier suivi et en finissant à la maison.
 *
 * Sans suivi ce jour-là, c'est simplement la route la plus courte.
 * Retourne { liste, note }.
 */
function ordreSuivisPuisRetour_(rdv, adresseMaison, adresseEntrepot) {
  var suivis = [], appels = [];
  for (var i = 0; i < rdv.length; i++) {
    if (rdv[i].estSuivi) { suivis.push(rdv[i]); } else { appels.push(rdv[i]); }
  }

  if (!suivis.length) {
    var court = ordreOptimiseMaps_(rdv, adresseMaison, adresseMaison);
    return { liste: court.liste, note: 'Aucun suivi ce jour-là : route la plus courte. ' + court.note };
  }

  var suivisOrdonnes = ordreOptimiseMaps_(suivis, adresseEntrepot || adresseMaison, adresseMaison).liste;
  var dernierSuivi = suivisOrdonnes[suivisOrdonnes.length - 1];
  var appelsOrdonnes = ordreOptimiseMaps_(appels, dernierSuivi.adresse, adresseMaison).liste;

  return {
    liste: suivisOrdonnes.concat(appelsOrdonnes),
    note: suivis.length + ' suivi(s) en début de journée, puis les appels en revenant vers la maison.'
  };
}

/**
 * Route "Plus loin d'abord" : le premier arrêt est le client le plus
 * loin de la maison en temps de route, puis Maps ordonne le reste pour
 * finir à la maison. Si aucun trajet maison-client ne peut être mesuré,
 * se replie sur la route la plus courte.
 * Retourne { liste, note }.
 */
function ordrePlusLoinDAbord_(rdv, adresseMaison) {
  if (rdv.length < 2 || !adresseMaison) {
    return { liste: rdv.slice(), note: 'Moins de deux RDV, rien à ordonner.' };
  }

  var indexLoin = -1, minutesLoin = -1;
  for (var i = 0; i < rdv.length; i++) {
    var trajet = calculerTrajet_(adresseMaison, rdv[i].adresse);
    if (trajet && !trajet.erreur && trajet.min > minutesLoin) {
      minutesLoin = trajet.min;
      indexLoin = i;
    }
  }

  if (indexLoin === -1) {
    var court = ordreOptimiseMaps_(rdv, adresseMaison, adresseMaison);
    return { liste: court.liste, note: 'Client le plus loin introuvable, route la plus courte. ' + court.note };
  }

  var reste = [];
  for (var k = 0; k < rdv.length; k++) { if (k !== indexLoin) { reste.push(rdv[k]); } }
  var resteOrdonne = ordreOptimiseMaps_(reste, rdv[indexLoin].adresse, adresseMaison).liste;

  return {
    liste: [rdv[indexLoin]].concat(resteOrdonne),
    note: 'Premier arrêt chez le client le plus loin de la maison (' + minutesLoin +
          ' min), puis on se rapproche de la maison.'
  };
}

/**
 * Replace en tête les rendez-vous tagués #PREMIER et en fin de journée
 * ceux tagués #DERNIER, sans changer l'ordre des autres. Reçoit et
 * retourne { liste, note } ; la note dit ce qui a été déplacé.
 */
function respecterTagsOrdre_(ordre) {
  var premiers = [], derniers = [], autres = [];
  for (var i = 0; i < ordre.liste.length; i++) {
    var r = ordre.liste[i];
    if (r.premier) { premiers.push(r); } else if (r.dernier) { derniers.push(r); } else { autres.push(r); }
  }
  if (!premiers.length && !derniers.length) { return ordre; }

  var ajout = [];
  if (premiers.length) { ajout.push(premiers.length + ' RDV #PREMIER placé(s) en tête'); }
  if (derniers.length) { ajout.push(derniers.length + ' RDV #DERNIER placé(s) à la fin'); }
  return { liste: premiers.concat(autres, derniers), note: ordre.note + ' ' + ajout.join(', ') + '.' };
}

// ---------------------------------------------------------------------------
// HORAIRE PLANIFIÉ
// ---------------------------------------------------------------------------

/**
 * Construit l'horaire d'une séquence d'arrêts à partir d'une heure de
 * départ configurée, avec arrondi des trajets, facturation reportée d'un
 * RDV au suivant, et insertion d'une pause dîner. Contrairement à
 * estimerHoraireActuel_() (import.gs), qui remonte le temps depuis des
 * heures déjà fixées par le calendrier, ici l'horaire est construit vers
 * l'avant à partir de l'heure de départ.
 *
 * heureDepart est l'heure la plus tôt du départ. Le départ réel peut être
 * plus tard (voir departAjuste_) ; il est retourné dans depart, avec une
 * courte explication dans noteDepart quand il a été retardé.
 */
function planifierArrets_(arrets, trajets, heureDepart, dateVal) {
  var ajustement = departAjuste_(arrets, trajets, heureDepart, dateVal);

  var lignes = [];
  var t = new Date(ajustement.heure.getTime());
  var pauseFaite = false;
  var factEnAttente = 0;   // facturation du RDV précédent, à absorber avant le suivant

  var pauseTot  = heureDuJour_(dateVal, PAUSE_PLUS_TOT);
  var pauseTard = heureDuJour_(dateVal, PAUSE_PLUS_TARD);

  for (var i = 0; i < arrets.length; i++) {

    if (!pauseFaite && t >= pauseTot) {
      var debutPause = new Date(t.getTime());
      t = new Date(t.getTime() + PAUSE_MINUTES * 60000);
      lignes.push({ genre: 'pause', debut: debutPause, fin: new Date(t.getTime()),
                    tardive: debutPause > pauseTard });
      pauseFaite = true;
    }

    var tr = trajets[i + 1];
    var minReels = (tr && !tr.erreur) ? tr.min : null;

    // L'écart entre deux arrêts, c'est le trajet plus la facturation du
    // RDV précédent, le tout arrondi d'un seul bloc.
    var brut    = (minReels === null ? 0 : minReels) + factEnAttente;
    var minPlan = arrondirMinutes_(brut);

    var arrivee = new Date(t.getTime() + minPlan * 60000);
    var fin     = new Date(arrivee.getTime() + arrets[i].duree * 60000);

    lignes.push({ genre: 'arret', arret: arrets[i], trajet: tr,
                  minReels: minReels, minPlan: minPlan,
                  facturation: factEnAttente, debut: arrivee, fin: fin });

    factEnAttente = (arrets[i].genre === 'rdv') ? FACTURATION_MIN : 0;
    t = fin;
  }

  var trRetour = trajets[trajets.length - 1];
  var finJournee = null, noteRetour = '';

  if (trRetour && !trRetour.erreur) {
    var minRetour = arrondirMinutes_(trRetour.min + factEnAttente);
    finJournee = new Date(t.getTime() + minRetour * 60000);
    noteRetour = 'Trajet ' + trRetour.min + ' min' +
                 (factEnAttente ? ' + ' + factEnAttente + ' min de facturation' : '') +
                 ', ' + minRetour + ' min planifiés';
  } else if (trRetour && trRetour.erreur) {
    noteRetour = MARQUEUR_TRAJET_ERREUR + ' : ' + trRetour.erreur;
  }

  if (!pauseFaite && arrets.length) {
    noteRetour += (noteRetour ? '. ' : '') +
                  'Aucune pause dîner insérée, la journée se termine avant ' + PAUSE_PLUS_TOT;
  }

  return { lignes: lignes, finJournee: finJournee, noteRetour: noteRetour,
           trajetRetour: trRetour,
           depart: ajustement.heure, noteDepart: ajustement.note };
}

/**
 * Heure réelle du départ de la maison : jamais avant heureDepart (Début
 * de journée), et assez tard pour que le technicien n'arrive pas chez
 * son premier client avant ARRIVEE_MIN_CLIENT. Si le premier client est
 * loin, le départ reste à heureDepart et le client est simplement servi
 * plus tard. S'il est proche, c'est le départ qui est retardé.
 *
 * L'arrêt à l'entrepôt n'est pas un client : il peut se faire avant
 * l'heure minimale, et son temps (trajet et arrêt) compte dans le calcul.
 *
 * Reproduit exactement le début de la boucle de planifierArrets_ (trajet
 * arrondi, aucune facturation avant le premier RDV, aucune pause dîner
 * si tôt), pour que l'heure d'arrivée prévue ici soit bien celle que la
 * boucle va produire.
 *
 * Retourne { heure, note }. note est vide si rien n'a été retardé.
 */
function departAjuste_(arrets, trajets, heureDepart, dateVal) {
  var inchange = { heure: heureDepart, note: '' };

  var arriveeMin = heureDuJour_(dateVal, ARRIVEE_MIN_CLIENT);
  if (arriveeMin.getTime() <= heureDepart.getTime()) { return inchange; }

  var minutes = 0;
  for (var i = 0; i < arrets.length; i++) {
    var tr = trajets[i + 1];
    minutes += arrondirMinutes_((tr && !tr.erreur) ? tr.min : 0);

    if (arrets[i].genre === 'rdv') {
      var arrivee = heureDepart.getTime() + minutes * 60000;
      var retardMs = arriveeMin.getTime() - arrivee;
      if (retardMs <= 0) { return inchange; }

      return {
        heure: new Date(heureDepart.getTime() + retardMs),
        note: 'Départ retardé de ' + Math.round(retardMs / 60000) + ' min, ' +
              'pour ne pas arriver chez le premier client avant ' + heureMinutes_(arriveeMin) + '.'
      };
    }

    minutes += arrets[i].duree;
  }

  return inchange;
}

function arrondirMinutes_(min) {
  if (ARRONDI_MIN <= 1) { return min; }
  return Math.ceil(min / ARRONDI_MIN) * ARRONDI_MIN;
}

/**
 * Construit les lignes de la liste à partir d'un horaire planifié, mêmes
 * 11 colonnes que dans import.gs (10 visibles plus l'ID d'événement).
 */
function construireLignesPlanifiees_(horaire, adresseMaison, heureDepart, tz) {
  var lignes = [];

  lignes.push(['#', 'Début', 'Fin', 'Durée (min)', 'Trajet (min)', 'Trajet (km)',
               'Type', 'Client / titre', 'Adresse', 'Note', 'ID événement']);

  // Le départ réel, qui peut être plus tard que l'heure configurée
  // (voir departAjuste_). heureDepart ne sert plus que de repli.
  var heureDepartTxt = formatHeure_(horaire.depart || heureDepart, tz);
  lignes.push(['Départ', heureDepartTxt, heureDepartTxt, '', '', '',
               'Maison', 'Départ de la maison', adresseMaison, '', '']);

  var rang = 0;
  for (var i = 0; i < horaire.lignes.length; i++) {
    var L = horaire.lignes[i];

    if (L.genre === 'pause') {
      lignes.push(['Dîner', formatHeure_(L.debut, tz), formatHeure_(L.fin, tz), '', '', '',
                   'Pause', 'Pause dîner', '',
                   L.tardive ? 'Pause tardive, aucun créneau libre avant ' + PAUSE_PLUS_TARD : '', '']);
      continue;
    }

    if (L.arret.genre === 'entrepot') {
      lignes.push(['Entrepôt', formatHeure_(L.debut, tz), formatHeure_(L.fin, tz), L.arret.duree,
                   valeurTrajet_(L.trajet, 'min'), valeurTrajet_(L.trajet, 'km'),
                   'Entrepôt', 'Cueillette des pièces', L.arret.adresse,
                   noteHoraire_(L), '']);
      continue;
    }

    rang++;
    lignes.push([
      rang, formatHeure_(L.debut, tz), formatHeure_(L.fin, tz), L.arret.duree,
      valeurTrajet_(L.trajet, 'min'), valeurTrajet_(L.trajet, 'km'),
      L.arret.type, L.arret.titre, L.arret.adresse,
      noteHoraire_(L), L.arret.id
    ]);
  }

  // Le trajet du retour est écrit comme pour n'importe quel arrêt, et
  // comme dans la carte "Actuel" (import.gs) : sans lui, les totaux de
  // distance et de temps de route du tableau de bord oubliaient le
  // dernier trajet pour les routes calculées, mais pas pour "Actuel".
  var heureRetourTxt = horaire.finJournee ? formatHeure_(horaire.finJournee, tz) : '';
  lignes.push(['Retour', heureRetourTxt, heureRetourTxt, '',
               valeurTrajet_(horaire.trajetRetour, 'min'), valeurTrajet_(horaire.trajetRetour, 'km'),
               'Maison', 'Retour à la maison', adresseMaison, horaire.noteRetour, '']);

  return lignes;
}

function noteHoraire_(L) {
  if (L.trajet && L.trajet.erreur) { return MARQUEUR_TRAJET_ERREUR + ' : ' + L.trajet.erreur; }
  if (L.minReels === null && !L.facturation) { return ''; }

  var txt = 'Trajet ' + (L.minReels === null ? '?' : L.minReels) + ' min';
  if (L.facturation) { txt += ' + ' + L.facturation + ' min de facturation'; }
  txt += ', ' + L.minPlan + ' min planifiés';
  return txt;
}

// ---------------------------------------------------------------------------
// HEURES
// ---------------------------------------------------------------------------

/**
 * Résout l'heure de départ configurée (Début de journée, dans
 * Paramètres) en un moment précis de dateVal. Retombe sur
 * HEURE_DEPART_DEFAUT si la cellule est vide ou mal formée (dans ce cas
 * heureDuJour_ renverrait minuit pile, signe qu'il n'y avait rien
 * d'exploitable à interpréter).
 */
function resoudreHeureDepart_(debutBrut, dateVal) {
  if (!debutBrut) { return heureDuJour_(dateVal, HEURE_DEPART_DEFAUT); }

  var candidate = heureDuJour_(dateVal, debutBrut);
  if (candidate.getHours() === 0 && candidate.getMinutes() === 0) {
    return heureDuJour_(dateVal, HEURE_DEPART_DEFAUT);
  }
  return candidate;
}

/**
 * Combine une date et une heure, l'heure pouvant être fournie soit comme
 * une Date (une cellule Sheets formatée en heure), soit comme un texte
 * "HH:MM".
 */
function heureDuJour_(dateVal, heureBrute) {
  if (heureBrute instanceof Date && !isNaN(heureBrute.getTime())) {
    return dateAvecHeure_(dateVal, heureBrute.getHours(), heureBrute.getMinutes());
  }
  var p = String(heureBrute).split(':');
  return dateAvecHeure_(dateVal, Number(p[0]) || 0, Number(p[1]) || 0);
}

function dateAvecHeure_(dateVal, h, m) {
  var d = new Date(dateVal.getTime());
  d.setHours(h, m, 0, 0);
  return d;
}

/**
 * "HH:mm" d'une Date construite par dateAvecHeure_ ou heureDuJour_. Lit
 * les heures de la même façon qu'elles ont été posées (getHours, comme
 * setHours), donc sans dépendre d'un fuseau passé en paramètre.
 */
function heureMinutes_(d) {
  var h = d.getHours(), m = d.getMinutes();
  return (h < 10 ? '0' : '') + h + ':' + (m < 10 ? '0' : '') + m;
}