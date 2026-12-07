/**
 * CÉDULER
 *
 * Prépare ce dont l'onglet "TBD - Céduler" a besoin pour proposer des
 * dates : un portrait, jour par jour, de l'agenda de chaque technicien
 * pour les prochaines semaines.
 *
 * Pour chaque journée de travail et chaque technicien, l'onglet
 * "Journées techs" dit si la journée est en congé, libre ou déjà
 * entamée, dans quelle zone il se trouve, combien de temps de job y est
 * déjà cédulé, combien de route cela représente environ, et combien de
 * temps il reste avant la fin de journée visée. L'onglet "TBD - Céduler"
 * lit ce tableau par formules, sans relancer de script.
 *
 * Le temps de route est une estimation, pas un calcul de route : l'aller
 * et le retour entre la maison du technicien et le secteur le plus loin
 * de sa journée, plus quelques minutes entre chaque client. Les trajets
 * maison-secteur sont demandés à Maps une seule fois, puis gardés dans
 * l'onglet "Trajets secteurs".
 *
 * La deuxième moitié du fichier cédule un rendez-vous : elle réécrit sa
 * fiche sous une forme uniforme, puis le déplace dans l'agenda du
 * technicien, à la date choisie dans l'onglet. C'est la SEULE fonction du
 * classeur, avec la copie d'une route, qui modifie un calendrier, et elle
 * demande toujours une confirmation avant d'agir.
 *
 * Le déplacement passe par le service avancé "Google Calendar API", qui
 * doit être activé dans l'éditeur : lui seul déplace un événement d'un
 * calendrier à l'autre en gardant ses pièces jointes.
 *
 * Dépend de normaliser_, lireTable_, champ_, calculerTrajet_,
 * genreEvenementSpecial_, alerte (import.gs), de lireCorrespondances_,
 * decouperTitreFile_, secteurDepuisAdresse_, cleFile_ (file_attente.gs)
 * et des constantes de config.gs.
 */

// ---------------------------------------------------------------------------
// RÉGLAGES
// ---------------------------------------------------------------------------

var SHEET_JOURNEES         = 'Journées techs';
var SHEET_TRAJETS_SECTEURS = 'Trajets secteurs';
var SHEET_TBD_CEDULER      = 'TBD - Céduler';

// Plages nommées de l'onglet TBD - Céduler. Le script les retrouve par
// leur nom : on peut donc déplacer ou reformater l'onglet sans le briser.
var PLAGE_CEDULER_CHOIX = 'CedulerChoix';   // le rendez-vous choisi
var PLAGE_CEDULER_DUREE = 'CedulerDuree';   // sa durée, en minutes
var PLAGE_CEDULER_CASES = 'CedulerCases';   // les cases "Choisir" des dates
var PLAGE_CEDULER_CLES  = 'CedulerCles';    // la clé "date|technicien" de chaque date
var PLAGE_CEDULER_FICHE = 'CedulerFiche';   // Champ, Détecté, (vide), À inscrire

// Plages nommées de l'onglet des routes : les rendez-vous qu'on peut
// ajouter à la journée affichée.
var PLAGE_ROUTE_AJOUT_CASES = 'RouteAjoutCases';   // les cases à cocher
var PLAGE_ROUTE_AJOUT_CLES  = 'RouteAjoutCles';    // le libellé "Choix" de chaque ligne

var DUREE_RDV_DEFAUT = 60;

// Étiquettes de la colonne Champ de la fiche à inscrire.
var CHAMP_FICHE_CLIENT     = 'Nom du client';
var CHAMP_FICHE_SECTEUR    = 'Secteur';
var CHAMP_FICHE_REFERENT   = 'Référent';
var CHAMP_FICHE_BON        = 'No de bon';
var CHAMP_FICHE_TELEPHONES = 'Téléphones';
var CHAMP_FICHE_TYPE       = 'Type';
var CHAMP_FICHE_TAGS       = 'Tags';
var CHAMP_FICHE_TRAVAIL    = 'Travail à faire';
var CHAMP_FICHE_ADRESSE    = 'Adresse';
var CHAMP_FICHE_NOTES      = 'Notes pour le technicien';

// Dans une description uniformisée, tout ce qui suit cette ligne est
// l'ancienne description, gardée telle quelle.
var MARQUEUR_NOTES_ORIGINE = "Notes d'origine :";

// Étiquettes cherchées dans la colonne A de Paramètres. Si une étiquette
// manque, la valeur par défaut qui suit est utilisée.
var ETIQUETTE_PARAM_HORIZON       = 'Horizon de cédule (semaines)';
var ETIQUETTE_PARAM_LIMITE_CEDULE = 'Fin de journée max pour céduler';
var ETIQUETTE_PARAM_JOURS_TRAVAIL = 'Jours de travail';

var HORIZON_SEMAINES_DEFAUT = 4;
var LIMITE_CEDULE_DEFAUT    = '18:00';
var JOURS_TRAVAIL_DEFAUT    = 'lundi, mardi, mercredi, jeudi';

// Temps compté entre deux clients d'une même journée, en minutes.
var MINUTES_ENTRE_CLIENTS = 15;

// Sous ce temps libre, une journée est affichée "plein".
var MINUTES_LIBRES_MIN = 60;

// Un événement dont le titre (sans accents ni casse) commence ainsi met
// toute la journée du technicien en congé.
var PREFIXE_TITRE_CONGE = 'conge';

var ETAT_CONGE   = 'Congé';
var ETAT_LIBRE   = 'Libre';
var ETAT_TRAVAIL = 'Travail';

var ENTETES_JOURNEES = [
  'Clé', 'Date', 'Jour', 'Technicien', 'État', 'Zone du jour', 'Secteurs', 'Nb RDV',
  'Min de job', 'Min de route', 'Min libres', 'Affichage', 'Dans (jours)', 'Min de journée', 'Mis à jour'
];
var ENTETES_TRAJETS = ['Clé', 'Technicien', 'Secteur', 'Minutes (aller)'];

var NOMS_JOURS = ['dimanche', 'lundi', 'mardi', 'mercredi', 'jeudi', 'vendredi', 'samedi'];
var JOURS_COURTS = ['dim.', 'lun.', 'mar.', 'mer.', 'jeu.', 'ven.', 'sam.'];
var MOIS_COURTS = ['janv.', 'févr.', 'mars', 'avr.', 'mai', 'juin', 'juil.', 'août', 'sept.', 'oct.', 'nov.', 'déc.'];

// ---------------------------------------------------------------------------
// POINT D'ENTRÉE
// ---------------------------------------------------------------------------

function mettreAJourAgendaTechs(silencieux) {
  var ss = SpreadsheetApp.getActive();
  var tz = ss.getSpreadsheetTimeZone();
  var shParams = ss.getSheetByName(SHEET_PARAMS);
  if (!shParams) { alerte('Onglet "' + SHEET_PARAMS + '" introuvable.'); return; }

  var correspondances = lireCorrespondances_(ss);
  if (!correspondances) { return; }   // l'alerte a déjà été affichée

  var reglages = lireReglagesCedule_(shParams);
  var techniciens = lireTable_(shParams, COL_TECH_NOM);

  ss.toast('Lecture des agendas des techniciens…', 'Céduler', 20);

  var maintenant = new Date();
  var debut = new Date(maintenant.getFullYear(), maintenant.getMonth(), maintenant.getDate());
  var fin = new Date(debut.getTime() + reglages.horizonSemaines * 7 * 86400000);
  var jours = joursDeLaPeriode_(debut, fin, tz);

  var agendas = [];
  var introuvables = [];
  for (var t = 0; t < techniciens.length; t++) {
    var nom = String(champ_(techniciens[t], COL_TECH_NOM) || '').trim();
    var nomCal = String(champ_(techniciens[t], COL_TECH_CALENDAR) || '').trim();
    if (!nom || !nomCal) { continue; }

    var cals = CalendarApp.getCalendarsByName(nomCal);
    if (!cals.length) { introuvables.push(nomCal); continue; }

    agendas.push({
      nom: nom,
      maison: String(champ_(techniciens[t], COL_TECH_MAISON) || '').trim(),
      evenements: lireEvenementsAgenda_(cals[0], debut, fin, tz)
    });
  }

  ss.toast('Estimation des temps de route…', 'Céduler', 60);
  var trajets = completerTrajetsSecteurs_(ss, agendas, correspondances);

  var lignes = [];
  for (var a = 0; a < agendas.length; a++) {
    var parJour = classerParJour_(agendas[a].evenements, correspondances);
    for (var j = 0; j < jours.length; j++) {
      var resume = resumerJournee_(jours[j], agendas[a].nom, parJour[jours[j].cle] || [],
                                   trajets[agendas[a].nom] || {}, reglages);
      if (resume) { resume.rangTech = a; lignes.push(resume); }
    }
  }

  // Par date, puis par technicien dans l'ordre de Paramètres.
  lignes.sort(function (x, y) {
    if (x.date !== y.date) { return x.date < y.date ? -1 : 1; }
    return x.rangTech - y.rangTech;
  });

  var actif = ss.getActiveSheet();
  ecrireJournees_(ss, lignes, tz, maintenant);
  if (actif) { ss.setActiveSheet(actif); }

  var message = 'Agendas lus pour les ' + reglages.horizonSemaines + ' prochaines semaines.';
  if (introuvables.length) {
    message += '\n\nCalendrier(s) introuvable(s) avec ce compte : ' + introuvables.join(', ') + '.';
  }
  if (trajets.echecs) {
    message += '\n\n' + trajets.echecs + ' trajet(s) maison-secteur que Maps n\'a pas pu calculer. ' +
               'Ils seront réessayés à la prochaine mise à jour.';
  }
  if (silencieux === true) { return; }
  SpreadsheetApp.getUi().alert('Agendas mis à jour', message, SpreadsheetApp.getUi().ButtonSet.OK);
}

// ---------------------------------------------------------------------------
// LECTURE (Paramètres, calendriers, trajets)
// ---------------------------------------------------------------------------

/**
 * Réglages de la cédule, lus dans Paramètres par leur étiquette :
 * { horizonSemaines, minutesJournee, joursTravail }. minutesJournee est
 * le temps entre le début de journée et la fin de journée visée, moins
 * la pause du dîner.
 */
function lireReglagesCedule_(shParams) {
  var horizon = lireValeurParEtiquette_(shParams, 1, ETIQUETTE_PARAM_HORIZON);
  var limite  = lireValeurParEtiquette_(shParams, 1, ETIQUETTE_PARAM_LIMITE_CEDULE);
  var debut   = lireValeurParEtiquette_(shParams, 1, ETIQUETTE_PARAM_DEBUT);
  var jours   = lireValeurParEtiquette_(shParams, 1, ETIQUETTE_PARAM_JOURS_TRAVAIL);

  var minutesDebut  = minutesDeLHeure_(debut, minutesDeLHeure_(HEURE_DEPART_DEFAUT, 450));
  var minutesLimite = minutesDeLHeure_(limite, minutesDeLHeure_(LIMITE_CEDULE_DEFAUT, 1080));

  // Le dîner n'est pas du temps disponible pour un client.
  var pause = Math.max(0, minutesOption_(lireValeurParEtiquette_(shParams, 1, ETIQUETTE_PARAM_PAUSE_DUREE), PAUSE_MINUTES));

  return {
    horizonSemaines: Math.max(1, Math.min(12, Number(horizon) || HORIZON_SEMAINES_DEFAUT)),
    minutesJournee: Math.max(60, minutesLimite - minutesDebut - pause),
    joursTravail: joursTravailles_(jours || JOURS_TRAVAIL_DEFAUT)
  };
}

/**
 * Événements d'un calendrier ramenés à des objets simples, un par
 * journée touchée (un congé de trois jours donne trois entrées) :
 * { cle, titre, lieu, minutes, special }.
 */
function lireEvenementsAgenda_(cal, debut, fin, tz) {
  var events = cal.getEvents(debut, fin);
  var sortie = [];

  for (var i = 0; i < events.length; i++) {
    var ev = events[i];
    var depart = ev.getStartTime();
    var arrivee = ev.getEndTime();
    var journeeEntiere = ev.isAllDayEvent();
    var minutes = journeeEntiere ? 0 : Math.max(0, Math.round((arrivee.getTime() - depart.getTime()) / 60000));

    var base = {
      titre: ev.getTitle() || '',
      lieu: ev.getLocation() || '',
      minutes: minutes,
      special: journeeEntiere || !!genreEvenementSpecial_(ev)
    };

    // Dernier instant couvert : une journée entière finit à minuit le
    // lendemain, ce qui ne doit pas déborder sur ce lendemain.
    var dernier = new Date(Math.max(depart.getTime(), arrivee.getTime() - 60000));
    var jour = new Date(depart.getFullYear(), depart.getMonth(), depart.getDate());
    var garde = 0;
    while (jour.getTime() <= dernier.getTime() && garde < 60) {
      sortie.push({
        cle: Utilities.formatDate(jour, tz, 'yyyy-MM-dd'),
        titre: base.titre, lieu: base.lieu, minutes: base.minutes, special: base.special
      });
      jour = new Date(jour.getFullYear(), jour.getMonth(), jour.getDate() + 1);
      garde++;
    }
  }
  return sortie;
}

/**
 * Lit l'onglet Trajets secteurs et le complète : pour chaque technicien
 * et chaque secteur de Correspondances, le temps d'aller entre sa maison
 * et le secteur. Seuls les trajets absents sont demandés à Maps.
 *
 * Retourne { nomTechnicien : { secteur : minutes } }, plus .echecs, le
 * nombre de trajets que Maps n'a pas pu calculer.
 */
function completerTrajetsSecteurs_(ss, agendas, correspondances) {
  var feuille = ss.getSheetByName(SHEET_TRAJETS_SECTEURS);
  if (!feuille) {
    feuille = ss.insertSheet(SHEET_TRAJETS_SECTEURS, ss.getSheets().length);
    feuille.getRange(1, 1, 1, ENTETES_TRAJETS.length).setValues([ENTETES_TRAJETS]).setFontWeight('bold');
    feuille.setFrozenRows(1);
  }

  var trajets = {};
  var derniere = feuille.getLastRow();
  if (derniere > 1) {
    var connus = feuille.getRange(2, 1, derniere - 1, ENTETES_TRAJETS.length).getValues();
    for (var i = 0; i < connus.length; i++) {
      var tech = String(connus[i][1] || '').trim();
      var secteur = String(connus[i][2] || '').trim();
      var minutes = Number(connus[i][3]);
      if (!tech || !secteur || !(minutes >= 0)) { continue; }
      if (!trajets[tech]) { trajets[tech] = {}; }
      trajets[tech][secteur] = minutes;
    }
  }

  var secteurs = listeSecteurs_(correspondances);
  var nouveaux = [];
  var echecs = 0;

  for (var a = 0; a < agendas.length; a++) {
    var nom = agendas[a].nom;
    if (!agendas[a].maison) { continue; }
    if (!trajets[nom]) { trajets[nom] = {}; }

    for (var s = 0; s < secteurs.length; s++) {
      if (trajets[nom][secteurs[s]] !== undefined) { continue; }

      var resultat = calculerTrajet_(agendas[a].maison, secteurs[s] + ', QC, Canada');
      if (!resultat || resultat.erreur || !(resultat.min >= 0)) { echecs++; continue; }

      trajets[nom][secteurs[s]] = resultat.min;
      nouveaux.push([nom + '|' + secteurs[s], nom, secteurs[s], resultat.min]);
    }
  }

  if (nouveaux.length) {
    feuille.getRange(feuille.getLastRow() + 1, 1, nouveaux.length, ENTETES_TRAJETS.length).setValues(nouveaux);
  }

  trajets.echecs = echecs;
  return trajets;
}

// ---------------------------------------------------------------------------
// ÉCRITURE
// ---------------------------------------------------------------------------

function ecrireJournees_(ss, lignes, tz, maintenant) {
  var nbCols = ENTETES_JOURNEES.length;
  var feuille = ss.getSheetByName(SHEET_JOURNEES);
  if (!feuille) { feuille = ss.insertSheet(SHEET_JOURNEES, ss.getSheets().length); }

  if (feuille.getMaxColumns() < nbCols) {
    feuille.insertColumnsAfter(feuille.getMaxColumns(), nbCols - feuille.getMaxColumns());
  }
  if (feuille.getMaxRows() < lignes.length + 1) {
    feuille.insertRowsAfter(feuille.getMaxRows(), lignes.length + 1 - feuille.getMaxRows());
  }

  feuille.getRange(1, 1, 1, nbCols).setValues([ENTETES_JOURNEES]).setFontWeight('bold');
  feuille.setFrozenRows(1);
  feuille.getRange(2, 1, feuille.getMaxRows() - 1, nbCols).clearContent();
  if (!lignes.length) { return; }

  var horodatage = Utilities.formatDate(maintenant, tz, 'yyyy-MM-dd HH:mm');
  var valeurs = [];
  for (var i = 0; i < lignes.length; i++) {
    var L = lignes[i];
    valeurs.push([
      L.cle, L.date, L.jour, L.technicien, L.etat, L.zone, L.secteurs, L.nbRdv,
      L.minJob, L.minRoute, L.minLibres, L.affichage, L.dansJours, L.minJournee,
      (i === 0) ? horodatage : ''
    ]);
  }

  // Les dates restent du texte ("2026-12-15") : les formules de l'onglet
  // Céduler les comparent telles quelles, sans conversion.
  var plage = feuille.getRange(2, 1, lignes.length, nbCols);
  plage.setNumberFormat('@');
  feuille.getRange(2, 8, lignes.length, 4).setNumberFormat('0');
  feuille.getRange(2, 13, lignes.length, 2).setNumberFormat('0');
  plage.setValues(valeurs);
}

// ---------------------------------------------------------------------------
// ANALYSE (aucun appel à Google à partir d'ici)
// ---------------------------------------------------------------------------

/**
 * Heure du jour en minutes depuis minuit, à partir d'une cellule d'heure
 * (Date) ou d'un texte "HH:MM". Retourne defaut si rien n'est lisible.
 */
function minutesDeLHeure_(valeur, defaut) {
  if (valeur instanceof Date && !isNaN(valeur.getTime())) {
    return valeur.getHours() * 60 + valeur.getMinutes();
  }
  var m = String(valeur === null || valeur === undefined ? '' : valeur).match(/(\d{1,2})\s*[:h]\s*(\d{2})?/i);
  if (!m) { return defaut; }
  return Number(m[1]) * 60 + Number(m[2] || 0);
}

/**
 * "lundi, mardi, jeudi" devient la liste des numéros de jour (0 pour
 * dimanche) où les techniciens travaillent.
 */
function joursTravailles_(texte) {
  var t = normaliser_(texte);
  var numeros = [];
  for (var i = 0; i < NOMS_JOURS.length; i++) {
    if (t.indexOf(NOMS_JOURS[i].substring(0, 3)) !== -1) { numeros.push(i); }
  }
  return numeros;
}

/**
 * Tous les jours de debut (inclus) à fin (exclu) :
 * { cle: '2026-12-15', libelle: 'mar. 15 déc.', numero: 2, rang: 9 }.
 */
function joursDeLaPeriode_(debut, fin, tz) {
  var jours = [];
  var jour = new Date(debut.getFullYear(), debut.getMonth(), debut.getDate());
  var rang = 0;
  while (jour.getTime() < fin.getTime() && rang < 120) {
    jours.push({
      cle: Utilities.formatDate(jour, tz, 'yyyy-MM-dd'),
      libelle: JOURS_COURTS[jour.getDay()] + ' ' + jour.getDate() + ' ' + MOIS_COURTS[jour.getMonth()],
      numero: jour.getDay(),
      rang: rang
    });
    jour = new Date(jour.getFullYear(), jour.getMonth(), jour.getDate() + 1);
    rang++;
  }
  return jours;
}

/** Secteurs distincts de Correspondances, sans le secteur générique. */
function listeSecteurs_(correspondances) {
  var vus = {}, liste = [];
  for (var code in correspondances.secteurs) {
    var secteur = correspondances.secteurs[code].secteur;
    if (!secteur || secteur === SECTEUR_GENERIQUE || vus[secteur]) { continue; }
    vus[secteur] = true;
    liste.push(secteur);
  }
  return liste;
}

/**
 * Classe les événements d'un technicien par journée :
 * { '2026-12-15' : [ { genre, secteur, zone, minutes } ] }.
 *
 * genre vaut 'conge' (titre qui commence par "congé"), 'rdv' (un client,
 * avec adresse ou "/" dans le titre) ou 'autre' (journée entière,
 * Entrepôt, Dîner, note personnelle), qui ne compte pas dans la charge.
 */
function classerParJour_(evenements, correspondances) {
  var parJour = {};
  for (var i = 0; i < evenements.length; i++) {
    var ev = evenements[i];
    var titre = String(ev.titre || '').trim();
    var lieu = String(ev.lieu || '').trim();
    var entree;

    if (normaliser_(titre).indexOf(PREFIXE_TITRE_CONGE) === 0) {
      entree = { genre: 'conge', secteur: '', zone: '', minutes: 0 };
    } else if (ev.special || (!lieu && titre.indexOf('/') === -1)) {
      entree = { genre: 'autre', secteur: '', zone: '', minutes: 0 };
    } else {
      var decoupe = decouperTitreFile_(titre, correspondances.secteurs);
      var parTitre = decoupe.code ? correspondances.secteurs[cleFile_(decoupe.code)] : null;
      var parAdresse = secteurDepuisAdresse_(lieu, correspondances.secteurs).trouve;
      var trouve = parTitre || ((parAdresse && parAdresse.secteur !== SECTEUR_GENERIQUE) ? parAdresse : null);
      entree = {
        genre: 'rdv',
        secteur: trouve ? trouve.secteur : '',
        zone: trouve ? trouve.zone : '',
        minutes: ev.minutes
      };
    }

    if (!parJour[ev.cle]) { parJour[ev.cle] = []; }
    parJour[ev.cle].push(entree);
  }
  return parJour;
}

/**
 * Portrait d'une journée d'un technicien, ou null si ce n'est pas un
 * jour de travail et qu'aucun client n'y est cédulé.
 *
 * jour : un élément de joursDeLaPeriode_ ; entrees : la journée telle que
 * classée par classerParJour_ ; trajetsTech : { secteur : minutes d'aller
 * depuis la maison } ; reglages : voir lireReglagesCedule_.
 */
function resumerJournee_(jour, nomTechnicien, entrees, trajetsTech, reglages) {
  var conge = false, nbRdv = 0, minJob = 0;
  var zones = {}, ordreZones = [], secteurs = [];
  var allerMax = 0, trajetInconnu = false;

  for (var i = 0; i < entrees.length; i++) {
    var e = entrees[i];
    if (e.genre === 'conge') { conge = true; continue; }
    if (e.genre !== 'rdv') { continue; }

    nbRdv++;
    minJob += e.minutes;
    if (e.zone) {
      if (!zones[e.zone]) { zones[e.zone] = 0; ordreZones.push(e.zone); }
      zones[e.zone]++;
    }
    if (e.secteur) {
      if (secteurs.indexOf(e.secteur) === -1) { secteurs.push(e.secteur); }
      var aller = trajetsTech[e.secteur];
      if (aller === undefined) { trajetInconnu = true; } else if (aller > allerMax) { allerMax = aller; }
    } else {
      trajetInconnu = true;
    }
  }

  var jourDeTravail = reglages.joursTravail.indexOf(jour.numero) !== -1;
  if (!jourDeTravail && !nbRdv) { return null; }

  var zone = '';
  for (var z = 0; z < ordreZones.length; z++) {
    if (!zone || zones[ordreZones[z]] > zones[zone]) { zone = ordreZones[z]; }
  }

  var etat = conge ? ETAT_CONGE : (nbRdv ? ETAT_TRAVAIL : ETAT_LIBRE);
  var minRoute = nbRdv ? 2 * allerMax + MINUTES_ENTRE_CLIENTS * (nbRdv - 1) : 0;
  var minLibres = conge ? 0 : Math.max(0, reglages.minutesJournee - minJob - minRoute);

  var affichage;
  if (conge) {
    affichage = ETAT_CONGE + (nbRdv ? ' · ' + nbRdv + ' RDV à déplacer' : '');
  } else if (!nbRdv) {
    affichage = ETAT_LIBRE;
  } else {
    affichage = (zone || 'Zone inconnue') + ' · ' + nbRdv + ' RDV · ' +
                (minLibres < MINUTES_LIBRES_MIN ? 'plein' : 'reste ' + dureeLisible_(minLibres)) +
                (secteurs.length ? ' · ' + secteurs.join(', ') : '') +
                (trajetInconnu ? ' · route à vérifier' : '');
  }

  return {
    cle: jour.cle + '|' + nomTechnicien,
    date: jour.cle,
    jour: jour.libelle,
    technicien: nomTechnicien,
    etat: etat,
    zone: zone,
    secteurs: secteurs.join(', '),
    nbRdv: nbRdv,
    minJob: minJob,
    minRoute: minRoute,
    minLibres: minLibres,
    affichage: affichage,
    dansJours: jour.rang,
    minJournee: reglages.minutesJournee
  };
}

/** 135 devient "2 h 15". */
function dureeLisible_(minutes) {
  var m = Math.max(0, Math.round(minutes));
  var reste = m % 60;
  return Math.floor(m / 60) + ' h ' + (reste < 10 ? '0' : '') + reste;
}

// ---------------------------------------------------------------------------
// CÉDULER UN RENDEZ-VOUS (écrit dans les calendriers)
// ---------------------------------------------------------------------------

/**
 * Cédule le rendez-vous choisi dans l'onglet TBD - Céduler, à la date
 * cochée : réécrit son titre et sa description sous la forme uniforme,
 * le déplace dans l'agenda du technicien, lui donne une heure à la suite
 * des rendez-vous déjà placés ce jour-là, puis relit la file et les
 * agendas. Rien n'est modifié avant la confirmation.
 */
function cedulerRdvChoisi() {
  var ss = SpreadsheetApp.getActive();
  var ui = SpreadsheetApp.getUi();
  var tz = ss.getSpreadsheetTimeZone();

  var plages = {
    choix: ss.getRangeByName(PLAGE_CEDULER_CHOIX),
    duree: ss.getRangeByName(PLAGE_CEDULER_DUREE),
    cases: ss.getRangeByName(PLAGE_CEDULER_CASES),
    cles:  ss.getRangeByName(PLAGE_CEDULER_CLES),
    fiche: ss.getRangeByName(PLAGE_CEDULER_FICHE)
  };
  for (var nom in plages) {
    if (!plages[nom]) { alerte('L\'onglet "' + SHEET_TBD_CEDULER + '" est incomplet : une plage nommée manque.'); return; }
  }

  // --- 1. Ce qui est choisi dans l'onglet ----------------------------------
  var choix = String(plages.choix.getValue() || '').trim();
  if (!choix) { alerte('Choisis d\'abord un client dans la liste.'); return; }

  var cases = plages.cases.getValues();
  var cles = plages.cles.getValues();
  var cochees = [];
  for (var i = 0; i < cases.length; i++) {
    if (cases[i][0] === true && cles[i] && cles[i][0]) { cochees.push(String(cles[i][0])); }
  }
  if (cochees.length !== 1) { alerte('Coche une date, et une seule, dans les dates proposées.'); return; }

  var morceaux = cochees[0].split('|');
  var dateCle = morceaux[0];
  var nomTech = morceaux[1];
  var duree = Number(plages.duree.getValue());
  if (!(duree >= 5)) { duree = DUREE_RDV_DEFAUT; }

  // --- 2. Le rendez-vous dans la file ---------------------------------------
  var rdv = trouverRdvFile_(ss, choix);
  if (!rdv) {
    alerte('Ce rendez-vous n\'est plus dans la file. Lance "Mettre à jour la file À céduler", puis recommence.');
    return;
  }

  // --- 3 à 5. Fiche uniforme, confirmation, déplacement ----------------------
  var champs = lireFicheAInscrire_(plages.fiche.getValues());
  var fait = deplacerEtUniformiser_(ss, rdv, champs, dateCle, nomTech, duree);
  if (!fait) { return; }

  // --- 6. Remise à zéro de l'onglet et relecture ----------------------------
  var vides = [];
  for (var c = 0; c < cases.length; c++) { vides.push([false]); }
  plages.cases.setValues(vides);
  plages.fiche.offset(0, 3, plages.fiche.getNumRows(), 1).clearContent();
  plages.duree.setValue(DUREE_RDV_DEFAUT);
  plages.choix.clearContent();

  ss.toast('Rendez-vous cédulé. Relecture de la file et des agendas…', 'Céduler', 30);
  mettreAJourFileAttente(true);
  mettreAJourAgendaTechs(true);

  var message = fait.titre + '\nest dans l\'agenda de ' + nomTech + ', ' + fait.jourLisible + ' à ' + fait.heure + '.';
  if (rdv.nbClient > 1) {
    message += '\n\nCe client a un autre rendez-vous en file. Cédule-le maintenant : ' +
               'la même journée sortira en premier dans les dates proposées.';
  }
  ui.alert('Rendez-vous cédulé', message, ui.ButtonSet.OK);
}

/**
 * Coeur de la cédule, partagé par l'onglet Céduler et par l'ajout d'un
 * rendez-vous depuis l'onglet des routes : bâtit la fiche uniforme,
 * demande la confirmation, déplace l'événement dans l'agenda du
 * technicien, puis écrit sa date, son heure, son titre et sa description.
 *
 * rdv : voir trouverRdvFile_. champs : voir lireFicheAInscrire_.
 * dateCle : "2026-12-15". Retourne { titre, jourLisible, heure }, ou null
 * si rien n'a été fait (annulation ou erreur, déjà expliquée à l'écran).
 */
function deplacerEtUniformiser_(ss, rdv, champs, dateCle, nomTech, duree) {
  var ui = SpreadsheetApp.getUi();
  var tz = ss.getSpreadsheetTimeZone();

  var correspondances = lireCorrespondances_(ss);
  if (!correspondances) { return null; }

  var calSource = calendrierParNom_(rdv.calendrier);
  var calDestination = calendrierDuTechnicien_(ss, nomTech);
  if (!calSource) { alerte('Calendrier "' + rdv.calendrier + '" introuvable avec ce compte.'); return null; }
  if (!calDestination) { alerte('Le calendrier de ' + nomTech + ' est introuvable avec ce compte.'); return null; }

  // --- La fiche uniforme ----------------------------------------------------
  var evenementApi;
  try {
    var trouves = Calendar.Events.list(calSource.getId(), { iCalUID: rdv.id, maxResults: 5 });
    evenementApi = (trouves.items && trouves.items.length) ? trouves.items[0] : null;
  } catch (e) {
    alerte('Impossible de lire l\'événement. Le service "Google Calendar API" est-il activé ?\n\n' + e);
    return null;
  }
  if (!evenementApi) {
    alerte('L\'événement n\'est plus dans le calendrier "' + rdv.calendrier + '". ' +
           'Lance "Mettre à jour la file À céduler", puis recommence.');
    return null;
  }

  var maintenant = new Date();
  var fiche = construireFicheUniforme_(champs, {
    code: codeDuSecteur_(champs.secteur, correspondances),
    recuLe: rdv.recuLe,
    ceduleLe: Utilities.formatDate(maintenant, tz, 'yyyy-MM-dd'),
    technicien: nomTech,
    descriptionOrigine: evenementApi.description || ''
  });

  var p = dateCle.split('-');
  var jour = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]));
  var debut = prochainCreneau_(calDestination, jour, rdv.id);
  var fin = new Date(debut.getTime() + duree * 60000);
  var jourLisible = JOURS_COURTS[jour.getDay()] + ' ' + jour.getDate() + ' ' + MOIS_COURTS[jour.getMonth()];

  // --- Confirmation ------------------------------------------------------
  var reponse = ui.alert('Céduler ce rendez-vous ?',
    fiche.titre + '\n\n' +
    'Technicien : ' + nomTech + '\n' +
    'Date : ' + jourLisible + ', à ' + Utilities.formatDate(debut, tz, 'HH:mm') + ' pour ' + duree + ' minutes\n\n' +
    'L\'événement sera déplacé de "' + rdv.calendrier + '" vers l\'agenda de ' + nomTech +
    ', et sa description sera réécrite sous la forme uniforme. L\'ancienne description est conservée sous "' +
    MARQUEUR_NOTES_ORIGINE + '".',
    ui.ButtonSet.OK_CANCEL);
  if (reponse !== ui.Button.OK) { return null; }

  // --- Déplacement, puis réécriture --------------------------------------
  try {
    Calendar.Events.move(calSource.getId(), evenementApi.id, calDestination.getId());
  } catch (e) {
    alerte('Le déplacement a échoué. Rien n\'a été modifié.\n\n' + e);
    return null;
  }

  try {
    var corrections = {
      summary: fiche.titre,
      description: fiche.description,
      start: { dateTime: Utilities.formatDate(debut, tz, "yyyy-MM-dd'T'HH:mm:ssXXX"), timeZone: tz },
      end:   { dateTime: Utilities.formatDate(fin, tz, "yyyy-MM-dd'T'HH:mm:ssXXX"), timeZone: tz }
    };
    // L'adresse de l'événement n'est réécrite que si la fiche en donne une.
    if (champs.adresse) { corrections.location = champs.adresse; }
    Calendar.Events.patch(corrections, calDestination.getId(), evenementApi.id);
  } catch (e) {
    alerte('L\'événement a été déplacé dans l\'agenda de ' + nomTech + ', mais sa date et sa fiche ' +
           'n\'ont pas pu être écrites. Ouvre-le dans Google Agenda pour le corriger à la main.\n\n' + e);
    return null;
  }

  return { titre: fiche.titre, jourLisible: jourLisible, heure: Utilities.formatDate(debut, tz, 'HH:mm') };
}

/**
 * Ajoute à la journée affichée dans l'onglet des routes le rendez-vous
 * coché dans "RDV possibles à ajouter". La fiche est uniformisée à partir
 * de ce que la file a détecté, sans passer par l'onglet Céduler : c'est
 * le raccourci pour remplir une journée, ou pour donner un rendez-vous de
 * plus à un technicien qui appelle en cours de journée.
 */
function ajouterRdvAJournee() {
  var ss = SpreadsheetApp.getActive();
  var ui = SpreadsheetApp.getUi();
  var tz = ss.getSpreadsheetTimeZone();

  var shRoute = ss.getSheetByName(SHEET_TABLEAU);
  var plageCases = ss.getRangeByName(PLAGE_ROUTE_AJOUT_CASES);
  var plageCles = ss.getRangeByName(PLAGE_ROUTE_AJOUT_CLES);
  if (!shRoute || !plageCases || !plageCles) {
    alerte('L\'onglet "' + SHEET_TABLEAU + '" est incomplet : une plage nommée manque.');
    return;
  }

  var nomTech = String(shRoute.getRange(CELLULE_TECHNICIEN).getValue() || '').trim();
  var dateVal = shRoute.getRange(CELLULE_DATE).getValue();
  if (!nomTech || !(dateVal instanceof Date) || isNaN(dateVal.getTime())) {
    alerte('Choisis d\'abord un technicien et une date dans l\'onglet "' + SHEET_TABLEAU + '".');
    return;
  }

  var cases = plageCases.getValues();
  var cles = plageCles.getValues();
  var cochees = [];
  for (var i = 0; i < cases.length; i++) {
    if (cases[i][0] === true && cles[i] && cles[i][0]) { cochees.push(String(cles[i][0]).trim()); }
  }
  if (cochees.length !== 1) { alerte('Coche un rendez-vous, et un seul, dans "RDV possibles à ajouter".'); return; }

  var rdv = trouverRdvFile_(ss, cochees[0]);
  if (!rdv) {
    alerte('Ce rendez-vous n\'est plus dans la file. Lance "Mettre à jour la file À céduler", puis recommence.');
    return;
  }

  var saisie = ui.prompt('Durée du rendez-vous',
    rdv.client + '\n\nDurée en minutes (laisse vide pour ' + DUREE_RDV_DEFAUT + ') :', ui.ButtonSet.OK_CANCEL);
  if (saisie.getSelectedButton() !== ui.Button.OK) { return; }
  var duree = Number(String(saisie.getResponseText() || '').replace(/[^0-9]/g, ''));
  if (!(duree >= 5)) { duree = DUREE_RDV_DEFAUT; }

  var champs = {
    client: rdv.client, secteur: rdv.secteur, referent: rdv.referent, bon: rdv.bon,
    telephones: rdv.telephone, type: rdv.type, tags: '', travail: ''
  };
  var fait = deplacerEtUniformiser_(ss, rdv, champs, Utilities.formatDate(dateVal, tz, 'yyyy-MM-dd'), nomTech, duree);
  if (!fait) { return; }

  var vides = [];
  for (var c = 0; c < cases.length; c++) { vides.push([cases[c][0] === '' ? '' : false]); }
  plageCases.setValues(vides);

  ss.toast('Rendez-vous ajouté. Relecture de la file et des agendas…', 'Céduler', 30);
  mettreAJourFileAttente(true);
  mettreAJourAgendaTechs(true);

  ui.alert('Rendez-vous ajouté',
    fait.titre + '\nest dans l\'agenda de ' + nomTech + ', ' + fait.jourLisible + ' à ' + fait.heure + '.\n\n' +
    'Relance "Charger et optimiser" pour replacer la journée avec ce nouveau rendez-vous.',
    ui.ButtonSet.OK);
}

/**
 * Cases à cocher des dates proposées (onglet Céduler) et des rendez-vous
 * à ajouter (onglet des routes) : une seule case par liste peut être
 * cochée à la fois. Appelée par onEdit (interface.gs). Une cellule de la
 * plage qui n'est pas une case (ligne d'espacement) est laissée vide.
 */
function gererCasesCeduler_(e) {
  if (!e || !e.range) { return; }
  if (remettreFicheAZero_(e)) { return; }
  if (e.value !== 'TRUE') { return; }

  var noms = [PLAGE_CEDULER_CASES, PLAGE_ROUTE_AJOUT_CASES];
  var feuille = e.range.getSheet();
  var ligne = e.range.getRow();

  for (var n = 0; n < noms.length; n++) {
    var cases = e.source.getRangeByName(noms[n]);
    if (!cases || cases.getSheet().getSheetId() !== feuille.getSheetId()) { continue; }
    if (e.range.getColumn() !== cases.getColumn() || ligne < cases.getRow() || ligne > cases.getLastRow()) { continue; }

    var valeurs = cases.getValues();
    for (var i = 0; i < valeurs.length; i++) {
      if (valeurs[i][0] === '') { continue; }
      valeurs[i][0] = (cases.getRow() + i === ligne);
    }
    cases.setValues(valeurs);
    return;
  }
}

/**
 * Quand le client choisi change dans l'onglet Céduler, tout ce qui avait
 * été saisi pour le client précédent est effacé : la date cochée, la
 * colonne "À inscrire" de la fiche et la durée, remise à sa valeur par
 * défaut. Retourne true si l'édition était bien celle du client.
 */
function remettreFicheAZero_(e) {
  var choix = e.source.getRangeByName(PLAGE_CEDULER_CHOIX);
  if (!choix || choix.getSheet().getSheetId() !== e.range.getSheet().getSheetId()) { return false; }
  if (e.range.getRow() !== choix.getRow() || e.range.getColumn() !== choix.getColumn()) { return false; }

  var cases = e.source.getRangeByName(PLAGE_CEDULER_CASES);
  if (cases) {
    var valeurs = cases.getValues();
    for (var i = 0; i < valeurs.length; i++) {
      if (valeurs[i][0] !== '') { valeurs[i][0] = false; }
    }
    cases.setValues(valeurs);
  }

  var fiche = e.source.getRangeByName(PLAGE_CEDULER_FICHE);
  if (fiche) { fiche.offset(0, 3, fiche.getNumRows(), 1).clearContent(); }

  var duree = e.source.getRangeByName(PLAGE_CEDULER_DUREE);
  if (duree) { duree.setValue(DUREE_RDV_DEFAUT); }
  return true;
}

/**
 * Retrouve dans l'onglet À céduler le rendez-vous dont le libellé "Choix"
 * est celui de la liste déroulante. Les colonnes sont repérées par leur
 * en-tête. Retourne { id, calendrier, recuLe, nbClient, client, secteur,
 * referent, bon, telephone, type } ou null.
 */
function trouverRdvFile_(ss, choix) {
  var feuille = ss.getSheetByName(SHEET_FILE);
  if (!feuille || feuille.getLastRow() < 2) { return null; }

  var valeurs = feuille.getDataRange().getDisplayValues();
  var entetes = valeurs[0];
  var col = {
    choix: entetes.indexOf('Choix'), id: entetes.indexOf('ID événement'),
    calendrier: entetes.indexOf('Calendrier'), recu: entetes.indexOf('Reçu le'),
    nb: entetes.indexOf('Nb RDV client'),
    client: entetes.indexOf('Client'), secteur: entetes.indexOf('Secteur'),
    referent: entetes.indexOf('Référent'), bon: entetes.indexOf('No de bon'),
    telephone: entetes.indexOf('Téléphone'), type: entetes.indexOf('Type')
  };
  function lire(ligne, c) { return (c === -1) ? '' : String(ligne[c]).trim(); }
  if (col.choix === -1 || col.id === -1 || col.calendrier === -1) { return null; }

  for (var r = 1; r < valeurs.length; r++) {
    if (String(valeurs[r][col.choix]).trim() === choix) {
      return {
        id: valeurs[r][col.id],
        calendrier: valeurs[r][col.calendrier],
        recuLe: (col.recu === -1) ? '' : valeurs[r][col.recu],
        nbClient: (col.nb === -1) ? 1 : (Number(valeurs[r][col.nb]) || 1),
        client: lire(valeurs[r], col.client), secteur: lire(valeurs[r], col.secteur),
        referent: lire(valeurs[r], col.referent), bon: lire(valeurs[r], col.bon),
        telephone: lire(valeurs[r], col.telephone), type: lire(valeurs[r], col.type)
      };
    }
  }
  return null;
}

/** Calendrier dont le nom correspond, sans égard aux accents ni à la casse. */
function calendrierParNom_(nom) {
  var tous = CalendarApp.getAllCalendars();
  for (var i = 0; i < tous.length; i++) {
    if (normaliser_(tous[i].getName()) === normaliser_(nom)) { return tous[i]; }
  }
  return null;
}

function calendrierDuTechnicien_(ss, nomTech) {
  var shParams = ss.getSheetByName(SHEET_PARAMS);
  if (!shParams) { return null; }
  var techniciens = lireTable_(shParams, COL_TECH_NOM);
  for (var i = 0; i < techniciens.length; i++) {
    if (normaliser_(champ_(techniciens[i], COL_TECH_NOM)) === normaliser_(nomTech)) {
      return calendrierParNom_(String(champ_(techniciens[i], COL_TECH_CALENDAR) || '').trim());
    }
  }
  return null;
}

/**
 * Heure à donner au rendez-vous : à la suite du dernier événement à
 * heure fixe déjà à l'agenda ce jour-là, sans jamais commencer avant
 * l'arrivée minimale chez un client. L'optimiseur de routes replacera
 * ensuite les rendez-vous de la journée dans le bon ordre.
 */
function prochainCreneau_(calendrier, jour, idExclu) {
  var minimum = minutesDeLHeure_(ARRIVEE_MIN_CLIENT, 480);
  var debut = new Date(jour.getFullYear(), jour.getMonth(), jour.getDate(), Math.floor(minimum / 60), minimum % 60);

  var events = calendrier.getEventsForDay(jour);
  for (var i = 0; i < events.length; i++) {
    if (events[i].isAllDayEvent() || events[i].getId() === idExclu) { continue; }
    var fin = events[i].getEndTime();
    if (fin.getTime() > debut.getTime()) { debut = fin; }
  }
  return debut;
}

// ---------------------------------------------------------------------------
// FICHE UNIFORME (aucun appel à Google à partir d'ici)
// ---------------------------------------------------------------------------

/**
 * Lit la fiche à inscrire : quatre colonnes (Champ, Détecté, une colonne
 * vide, À inscrire). La valeur retenue est celle de "À inscrire" si elle
 * est remplie, sinon celle de "Détecté".
 */
function lireFicheAInscrire_(valeurs) {
  var parChamp = {};
  for (var i = 0; i < valeurs.length; i++) {
    var champ = normaliser_(valeurs[i][0]);
    if (!champ) { continue; }
    var corrige = String(valeurs[i][3] === null || valeurs[i][3] === undefined ? '' : valeurs[i][3]).trim();
    var detecte = String(valeurs[i][1] === null || valeurs[i][1] === undefined ? '' : valeurs[i][1]).trim();
    parChamp[champ] = corrige || detecte;
  }
  function lire(etiquette) { return parChamp[normaliser_(etiquette)] || ''; }

  return {
    client: lire(CHAMP_FICHE_CLIENT),
    secteur: lire(CHAMP_FICHE_SECTEUR),
    referent: lire(CHAMP_FICHE_REFERENT),
    bon: lire(CHAMP_FICHE_BON),
    telephones: lire(CHAMP_FICHE_TELEPHONES),
    type: lire(CHAMP_FICHE_TYPE),
    tags: lire(CHAMP_FICHE_TAGS),
    travail: lire(CHAMP_FICHE_TRAVAIL),
    adresse: lire(CHAMP_FICHE_ADRESSE),
    notes: lire(CHAMP_FICHE_NOTES)
  };
}

/**
 * Code à écrire dans le titre pour un secteur : le premier code de
 * Correspondances qui mène à ce secteur, en majuscules ("JONQ"). Si le
 * secteur n'y est pas, il est écrit tel quel.
 */
function codeDuSecteur_(secteur, correspondances) {
  var cible = cleFile_(secteur);
  for (var code in correspondances.secteurs) {
    if (cleFile_(correspondances.secteurs[code].secteur) === cible) { return code.toUpperCase(); }
  }
  return String(secteur || '').toUpperCase();
}

/**
 * "premier, #Bris" devient "#PREMIER #BRIS". Un suivi porte toujours
 * #SUIVI, placé en tête.
 */
function tagsUniformes_(texte, estSuivi) {
  var bruts = String(texte || '').split(/[\s,;]+/);
  var tags = estSuivi ? ['#SUIVI'] : [];
  for (var i = 0; i < bruts.length; i++) {
    var t = bruts[i].replace(/^[#\[]+|\]+$/g, '').trim();
    if (!t) { continue; }
    var tag = '#' + normaliser_(t).toUpperCase();
    if (tags.indexOf(tag) === -1) { tags.push(tag); }
  }
  return tags.join(' ');
}

/**
 * Titre et description uniformes d'un rendez-vous.
 *
 * champs : voir lireFicheAInscrire_. contexte : { code, recuLe, ceduleLe,
 * technicien, descriptionOrigine }. La description est en HTML simple,
 * comme Google Agenda l'attend : une ligne par renseignement, puis
 * l'ancienne description, intacte, sous MARQUEUR_NOTES_ORIGINE. Si
 * l'événement a déjà été uniformisé, seules ses notes d'origine sont
 * reprises, pour ne pas empiler les fiches.
 */
function construireFicheUniforme_(champs, contexte) {
  var estSuivi = normaliser_(champs.type).indexOf('suivi') === 0;
  var titre = (contexte.code ? contexte.code + ' / ' : '') + champs.client + (estSuivi ? ' [SUIVI]' : '');

  var origine = String(contexte.descriptionOrigine || '');
  var position = origine.indexOf(MARQUEUR_NOTES_ORIGINE);
  if (position !== -1) { origine = origine.substring(position + MARQUEUR_NOTES_ORIGINE.length); }
  origine = origine.replace(/^(\s|<br\s*\/?>)+/i, '');

  function ligne(etiquette, valeur) { return etiquette + ' : ' + echapperHtml_(valeur); }

  var lignes = [
    ligne('Référent', champs.referent),
    ligne('Bon', champs.bon),
    ligne('Téléphone', champs.telephones),
    ligne('Type', estSuivi ? 'Suivi' : 'Appel'),
    ligne('Tags', tagsUniformes_(champs.tags, estSuivi)),
    ligne('Technicien', contexte.technicien),
    ligne('Reçu le', contexte.recuLe),
    ligne('Cédulé le', contexte.ceduleLe),
    ligne('Travail', champs.travail),
    ligne('Note au technicien', champs.notes || ''),
    '',
    MARQUEUR_NOTES_ORIGINE,
    origine
  ];

  return { titre: titre, description: lignes.join('<br>') };
}

function echapperHtml_(texte) {
  return String(texte === null || texte === undefined ? '' : texte)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
}