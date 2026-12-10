/**
 * CÉDULER — SYNCHRONISATION & AGENDAS DES TECHNICIENS
 *
 * 1. Synchronisation unifiée (synchroniserTout) et point de contrôle
 *    matinal automatique (validationMatinale8h).
 * 2. Mise à jour ciblée en temps réel (actualiserApresModification_) :
 *    actualise uniquement la ligne modifiée dans "À céduler" et la
 *    journée touchée dans "Journées techs".
 * 3. Calcul complet de l'onglet "Journées techs" et des trajets secteurs.
 */

// ---------------------------------------------------------------------------
// RÉGLAGES PARTAGÉS
// ---------------------------------------------------------------------------

var SHEET_JOURNEES         = 'Journées techs';
var SHEET_TRAJETS_SECTEURS = 'Trajets secteurs';
var SHEET_TBD_CEDULER      = 'TBD - Céduler';

var PLAGE_CEDULER_CHOIX           = 'CedulerChoix';
var PLAGE_CEDULER_DUREE           = 'CedulerDuree';
var PLAGE_CEDULER_DEPUIS          = 'CedulerDepuis';
var PLAGE_CEDULER_FICHE           = 'CedulerFiche';
var PLAGE_CEDULER_DATES           = 'CedulerDates';
var PLAGE_CEDULER_CASES_MARC      = 'CedulerCasesMarc';
var PLAGE_CEDULER_CASES_CHRISTIAN = 'CedulerCasesChristian';

var PLAGE_ROUTE_AJOUT_CASES = 'RouteAjoutCases';
var PLAGE_ROUTE_AJOUT_CLES  = 'RouteAjoutCles';

var DUREE_RDV_DEFAUT = 60;
var MARQUEUR_NOTES_ORIGINE = "Notes d'origine :";

var ETIQUETTE_PARAM_HORIZON       = 'Horizon de cédule (semaines)';
var ETIQUETTE_PARAM_LIMITE_CEDULE = 'Fin de journée max pour céduler';
var ETIQUETTE_PARAM_JOURS_TRAVAIL = 'Jours de travail';

var HORIZON_SEMAINES_DEFAUT = 4;
var LIMITE_CEDULE_DEFAUT    = '18:00';
var JOURS_TRAVAIL_DEFAUT    = 'lundi, mardi, mercredi, jeudi';

var MINUTES_ENTRE_CLIENTS = 15;
var MINUTES_LIBRES_MIN    = 60;
var PREFIXE_TITRE_CONGE   = 'conge';

var ETAT_CONGE   = 'Congé';
var ETAT_LIBRE   = 'Libre';
var ETAT_TRAVAIL = 'Travail';

var ENTETES_JOURNEES = [
  'Clé', 'Date', 'Jour', 'Technicien', 'État', 'Zone du jour', 'Secteurs', 'Nb RDV',
  'Min de job', 'Min de route', 'Min libres', 'Affichage', 'Dans (jours)', 'Min de journée',
  'Mis à jour', 'A #PREMIER', 'A #DERNIER'
];
var ENTETES_TRAJETS = ['Clé', 'Technicien', 'Secteur', 'Minutes (aller)'];

var REQUETES_MAPS_SECTEUR = {
  "L'Ascension": "L'Ascension-de-Notre-Seigneur, QC, Canada",
  "Saint-Bruno": "Saint-Bruno, Lac-Saint-Jean, QC, Canada",
  "Sainte-Monique": "Sainte-Monique, Lac-Saint-Jean, QC, Canada"
};

var NOMS_JOURS = ['dimanche', 'lundi', 'mardi', 'mercredi', 'jeudi', 'vendredi', 'samedi'];
var JOURS_COURTS = ['dim.', 'lun.', 'mar.', 'mer.', 'jeu.', 'ven.', 'sam.'];
var MOIS_COURTS = ['janv.', 'févr.', 'mars', 'avr.', 'mai', 'juin', 'juil.', 'août', 'sept.', 'oct.', 'nov.', 'déc.'];

// ---------------------------------------------------------------------------
// SYNCHRONISATION UNIFIÉE & POINT DE CONTRÔLE DU MATIN (8 H)
// ---------------------------------------------------------------------------

function synchroniserTout(silencieux) {
  var ss = SpreadsheetApp.getActive();
  var debutMs = new Date().getTime();

  ss.toast('Étape 1/2 : Lecture de la file d\'attente…', 'Synchronisation', 25);
  mettreAJourFileAttente(true);

  ss.toast('Étape 2/2 : Mise à jour des agendas des techniciens…', 'Synchronisation', 25);
  var resumeAgendas = mettreAJourAgendaTechs(true);

  var secondes = Math.max(1, Math.round((new Date().getTime() - debutMs) / 1000));
  if (silencieux === true) { return resumeAgendas; }

  var message = 'La file À céduler et les agendas des techniciens ont été synchronisés en ' + secondes + ' s.';
  if (resumeAgendas && resumeAgendas.introuvables && resumeAgendas.introuvables.length) {
    message += '\n\nCalendrier(s) introuvable(s) : ' + resumeAgendas.introuvables.join(', ') + '.';
  }
  if (resumeAgendas && resumeAgendas.echecsTrajets) {
    message += '\n\n' + resumeAgendas.echecsTrajets + ' trajet(s) maison-secteur non calculé(s) par Maps.';
  }
  SpreadsheetApp.getUi().alert('Synchronisation terminée', message, SpreadsheetApp.getUi().ButtonSet.OK);
  return resumeAgendas;
}

function validationMatinale8h() {
  var ss = SpreadsheetApp.getActive();
  var tz = ss.getSpreadsheetTimeZone();
  var avant = prendreEmpreinteEtat_(ss);

  synchroniserTout(true);

  var apres = prendreEmpreinteEtat_(ss);
  var ecarts = [];

  if (avant.prets !== apres.prets) {
    ecarts.push('Prêts en file : ' + avant.prets + ' -> ' + apres.prets);
  }
  if (avant.cedules !== apres.cedules) {
    ecarts.push('Cédulés : ' + avant.cedules + ' -> ' + apres.cedules);
  }
  for (var cle in apres.journees) {
    if (avant.journees[cle] !== apres.journees[cle]) {
      ecarts.push(cle.replace('|', ' ') + ' (' + (avant.journees[cle] || 'nouveau') + ' -> ' + apres.journees[cle] + ')');
    }
  }

  var detail = ecarts.length
    ? ecarts.length + ' écart(s) rattrapé(s) : ' + ecarts.slice(0, 6).join(' ; ')
    : 'Contrôle OK — aucun écart détecté avec Google Agenda';

  journaliserControleMatinal_(ss, tz, detail);
}

function installerDeclencheurMatinal() {
  var ui = SpreadsheetApp.getUi();
  var triggers = ScriptApp.getProjectTriggers();
  for (var i = 0; i < triggers.length; i++) {
    if (triggers[i].getHandlerFunction() === 'validationMatinale8h') {
      ScriptApp.deleteTrigger(triggers[i]);
    }
  }

  ScriptApp.newTrigger('validationMatinale8h')
    .timeBased()
    .everyDays(1)
    .atHour(7)
    .create();

  ui.alert(
    'Validation automatique activée',
    'Le contrôle et la synchronisation automatique tourneront chaque matin entre 7 h 00 et 8 h 00.\n\n' +
    'Le résultat de chaque passage est consigné dans l\'onglet "Journal" (Action : Contrôle 8h).',
    ui.ButtonSet.OK
  );
}

function prendreEmpreinteEtat_(ss) {
  var etat = { prets: 0, cedules: 0, journees: {} };
  var shFile = ss.getSheetByName(SHEET_FILE);
  if (shFile && shFile.getLastRow() > 1) {
    var vals = shFile.getDataRange().getDisplayValues();
    var cStatut = vals[0].indexOf('Statut');
    var cPret   = vals[0].indexOf('Prêt');
    for (var r = 1; r < vals.length; r++) {
      if (cPret !== -1 && vals[r][cPret] === 'OUI') { etat.prets++; }
      if (cStatut !== -1 && vals[r][cStatut] === 'Cédulé') { etat.cedules++; }
    }
  }

  var shJours = ss.getSheetByName(SHEET_JOURNEES);
  if (shJours && shJours.getLastRow() > 1) {
    var jVals = shJours.getDataRange().getDisplayValues();
    var cCle = jVals[0].indexOf('Clé');
    var cAff = jVals[0].indexOf('Affichage');
    if (cCle !== -1 && cAff !== -1) {
      for (var j = 1; j < jVals.length; j++) {
        if (jVals[j][cCle]) { etat.journees[jVals[j][cCle]] = jVals[j][cAff]; }
      }
    }
  }
  return etat;
}

function journaliserControleMatinal_(ss, tz, detail) {
  var shJournal = ss.getSheetByName('Journal');
  if (!shJournal) { return; }
  var maintenant = new Date();
  var nbCols = Math.max(12, shJournal.getLastColumn());
  var ligne = new Array(nbCols);
  for (var i = 0; i < nbCols; i++) { ligne[i] = ''; }
  ligne[0]  = Utilities.formatDate(maintenant, tz, 'yyyy-MM-dd HH:mm:ss');
  ligne[1]  = 'Contrôle 8h';
  ligne[2]  = 'Tous';
  ligne[3]  = Utilities.formatDate(maintenant, tz, 'yyyy-MM-dd');
  ligne[11] = detail;
  shJournal.appendRow(ligne);
}

// ---------------------------------------------------------------------------
// MISE À JOUR CIBLÉE APRÈS UNE ACTION DANS LE CLASSEUR (~1-2 s)
// ---------------------------------------------------------------------------

function actualiserApresModification_(ss, opts) {
  var tz = ss.getSpreadsheetTimeZone();
  var maintenant = new Date();
  var horodatage = Utilities.formatDate(maintenant, tz, 'yyyy-MM-dd HH:mm');

  if (opts && opts.idEvenement) {
    actualiserLigneFile_(ss, opts, horodatage);
  }
  if (opts && opts.technicien && opts.dateCle) {
    actualiserJourneeTech_(ss, opts.technicien, opts.dateCle, horodatage);
  }
}

function actualiserLigneFile_(ss, opts, horodatage) {
  var feuille = ss.getSheetByName(SHEET_FILE);
  if (!feuille || feuille.getLastRow() < 2) { return; }

  var range = feuille.getDataRange();
  var valeurs = range.getValues();
  var entetes = valeurs[0].map(function (h) { return String(h || '').trim(); });

  function idx(nom) { return entetes.indexOf(nom); }
  var cId      = idx('ID événement');
  var cClient  = idx('Client');
  var cSecteur = idx('Secteur');
  var cBon     = idx('No de bon');
  var cTech    = idx('Technicien');
  var cNote    = idx('Note');
  var cTitre   = idx('Titre au calendrier');
  var cStatut  = idx('Statut');
  var cPret    = idx('Prêt');
  var cNb      = idx('Nb RDV client');
  var cChoix   = idx('Choix');
  var cCal     = idx('Calendrier');
  var cMaj     = idx('Mis à jour');
  var cDateRdv = idx('Date du RDV');
  if (cId === -1) { return; }

  var clientCible = '';
  for (var r = 1; r < valeurs.length; r++) {
    if (String(valeurs[r][cId]).trim() !== opts.idEvenement) { continue; }
    clientCible = (cClient !== -1) ? String(valeurs[r][cClient]).trim() : '';

    if (opts.action === 'cedule') {
      if (cTech !== -1)    { valeurs[r][cTech] = opts.technicien || ''; }
      if (cTitre !== -1 && opts.titre) { valeurs[r][cTitre] = opts.titre; }
      if (cStatut !== -1)  { valeurs[r][cStatut] = (typeof STATUT_CEDULE !== 'undefined') ? STATUT_CEDULE : 'Cédulé'; }
      if (cPret !== -1)    { valeurs[r][cPret] = 'NON'; }
      if (cChoix !== -1)   { valeurs[r][cChoix] = ''; }
      if (cCal !== -1 && opts.calendrierDest) { valeurs[r][cCal] = opts.calendrierDest; }
      if (cDateRdv !== -1 && opts.dateHeureRdv) { valeurs[r][cDateRdv] = opts.dateHeureRdv; }
      if (cMaj !== -1)     { valeurs[r][cMaj] = horodatage; }
    } else if (opts.action === 'retour_file') {
      var estAnnul = /annul/i.test(opts.raison || '');
      if (cTech !== -1)    { valeurs[r][cTech] = ''; }
      if (cNote !== -1 && opts.noteAjoutee) {
        var anc = String(valeurs[r][cNote] || '').trim();
        valeurs[r][cNote] = anc ? (opts.noteAjoutee + ' / ' + anc) : opts.noteAjoutee;
      }
      if (cStatut !== -1)  { valeurs[r][cStatut] = estAnnul ? 'Annulation, à suivre' : 'Reporté, à suivre'; }
      if (cPret !== -1)    { valeurs[r][cPret] = 'OUI'; }
      if (cChoix !== -1) {
        var sec = (cSecteur !== -1) ? String(valeurs[r][cSecteur]).trim() : '';
        var bon = (cBon !== -1) ? String(valeurs[r][cBon]).trim() : '';
        valeurs[r][cChoix] = [clientCible, sec, bon].filter(Boolean).join(' · ');
      }
      if (cCal !== -1 && opts.calendrierDest) { valeurs[r][cCal] = opts.calendrierDest; }
      if (cDateRdv !== -1) { valeurs[r][cDateRdv] = ''; }
      if (cMaj !== -1)     { valeurs[r][cMaj] = horodatage; }
    }
    break;
  }

  if (clientCible && cClient !== -1 && cNb !== -1 && cStatut !== -1) {
    var statutCed = (typeof STATUT_CEDULE !== 'undefined') ? STATUT_CEDULE : 'Cédulé';
    var enAttente = 0;
    for (var i = 1; i < valeurs.length; i++) {
      if (String(valeurs[i][cClient]).trim() === clientCible && String(valeurs[i][cStatut]).trim() !== statutCed) {
        enAttente++;
      }
    }
    for (var j = 1; j < valeurs.length; j++) {
      if (String(valeurs[j][cClient]).trim() === clientCible) {
        valeurs[j][cNb] = (String(valeurs[j][cStatut]).trim() === statutCed) ? 1 : Math.max(1, enAttente);
      }
    }
  }

  range.setValues(valeurs);
}

function actualiserJourneeTech_(ss, nomTech, dateCle, horodatage) {
  var feuille = ss.getSheetByName(SHEET_JOURNEES);
  var shParams = ss.getSheetByName(SHEET_PARAMS);
  if (!feuille || !shParams || feuille.getLastRow() < 2) { return; }

  var correspondances = lireCorrespondances_(ss);
  if (!correspondances) { return; }

  var cal = calendrierDuTechnicien_(ss, nomTech);
  if (!cal) { return; }

  var tz = ss.getSpreadsheetTimeZone();
  var reglages = lireReglagesCedule_(shParams);

  var trajetsTech = {};
  var shTrajets = ss.getSheetByName(SHEET_TRAJETS_SECTEURS);
  if (shTrajets && shTrajets.getLastRow() > 1) {
    var tVals = shTrajets.getRange(2, 1, shTrajets.getLastRow() - 1, ENTETES_TRAJETS.length).getValues();
    for (var t = 0; t < tVals.length; t++) {
      if (String(tVals[t][1]).trim() === nomTech) {
        trajetsTech[String(tVals[t][2]).trim()] = Number(tVals[t][3]);
      }
    }
  }

  var p = dateCle.split('-');
  var debutJour = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]), 0, 0, 0);
  var finJour   = new Date(Number(p[0]), Number(p[1]) - 1, Number(p[2]) + 1, 0, 0, 0);
  var maintenant = new Date();
  var aujourdhui = new Date(maintenant.getFullYear(), maintenant.getMonth(), maintenant.getDate());
  var rang = Math.round((debutJour.getTime() - aujourdhui.getTime()) / 86400000);

  var jourObj = {
    cle: dateCle,
    libelle: JOURS_COURTS[debutJour.getDay()] + ' ' + debutJour.getDate() + ' ' + MOIS_COURTS[debutJour.getMonth()],
    numero: debutJour.getDay(),
    rang: rang
  };

  var evenements = lireEvenementsAgenda_(cal, debutJour, finJour, tz).filter(function (e) {
    return e.cle === dateCle;
  });
  var parJour = classerParJour_(evenements, correspondances);
  var resume = resumerJournee_(jourObj, nomTech, parJour[dateCle] || [], trajetsTech, reglages);
  if (!resume) { return; }

  var cleCible = dateCle + '|' + nomTech;
  var nbCols = ENTETES_JOURNEES.length;
  var cles = feuille.getRange(2, 1, feuille.getLastRow() - 1, 1).getDisplayValues();
  for (var r = 0; r < cles.length; r++) {
    if (String(cles[r][0]).trim() === cleCible) {
      var ligneIdx = r + 2;
      var majCell = (ligneIdx === 2) ? horodatage : feuille.getRange(ligneIdx, 15).getDisplayValue();
      feuille.getRange(ligneIdx, 1, 1, nbCols).setValues([[
        resume.cle, resume.date, resume.jour, resume.technicien, resume.etat, resume.zone,
        resume.secteurs, resume.nbRdv, resume.minJob, resume.minRoute, resume.minLibres,
        resume.affichage, resume.dansJours, resume.minJournee, majCell,
        resume.aPremier, resume.aDernier
      ]]);
      break;
    }
  }
  feuille.getRange(2, 15).setValue(horodatage);
}

// ---------------------------------------------------------------------------
// LECTURE COMPLÈTE DES AGENDAS DES TECHNICIENS
// ---------------------------------------------------------------------------

function mettreAJourAgendaTechs(silencieux) {
  var ss = SpreadsheetApp.getActive();
  var tz = ss.getSpreadsheetTimeZone();
  var shParams = ss.getSheetByName(SHEET_PARAMS);
  if (!shParams) { alerte('Onglet "' + SHEET_PARAMS + '" introuvable.'); return null; }

  var correspondances = lireCorrespondances_(ss);
  if (!correspondances) { return null; }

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

  lignes.sort(function (x, y) {
    if (x.date !== y.date) { return x.date < y.date ? -1 : 1; }
    return x.rangTech - y.rangTech;
  });

  var actif = ss.getActiveSheet();
  ecrireJournees_(ss, lignes, tz, maintenant);
  if (actif) { ss.setActiveSheet(actif); }

  var info = { introuvables: introuvables, echecsTrajets: trajets.echecs || 0 };
  if (silencieux === true) { return info; }

  var message = 'Agendas lus pour les ' + reglages.horizonSemaines + ' prochaines semaines.';
  if (introuvables.length) {
    message += '\n\nCalendrier(s) introuvable(s) avec ce compte : ' + introuvables.join(', ') + '.';
  }
  if (trajets.echecs) {
    message += '\n\n' + trajets.echecs + ' trajet(s) maison-secteur que Maps n\'a pas pu calculer. ' +
               'Ils seront réessayés à la prochaine mise à jour.';
  }
  SpreadsheetApp.getUi().alert('Agendas mis à jour', message, SpreadsheetApp.getUi().ButtonSet.OK);
  return info;
}

function lireReglagesCedule_(shParams) {
  var horizon = lireValeurParEtiquette_(shParams, 1, ETIQUETTE_PARAM_HORIZON);
  var limite  = lireValeurParEtiquette_(shParams, 1, ETIQUETTE_PARAM_LIMITE_CEDULE);
  var debut   = lireValeurParEtiquette_(shParams, 1, ETIQUETTE_PARAM_DEBUT);
  var jours   = lireValeurParEtiquette_(shParams, 1, ETIQUETTE_PARAM_JOURS_TRAVAIL);

  var minutesDebut  = minutesDeLHeure_(debut, minutesDeLHeure_(HEURE_DEPART_DEFAUT, 450));
  var minutesLimite = minutesDeLHeure_(limite, minutesDeLHeure_(LIMITE_CEDULE_DEFAUT, 1080));
  var pause = Math.max(0, minutesOption_(lireValeurParEtiquette_(shParams, 1, ETIQUETTE_PARAM_PAUSE_DUREE), PAUSE_MINUTES));

  return {
    horizonSemaines: Math.max(1, Math.min(12, Number(horizon) || HORIZON_SEMAINES_DEFAUT)),
    minutesJournee: Math.max(60, minutesLimite - minutesDebut - pause),
    joursTravail: joursTravailles_(jours || JOURS_TRAVAIL_DEFAUT)
  };
}

function lireEvenementsAgenda_(cal, debut, fin, tz) {
  var events = cal.getEvents(debut, fin);
  var sortie = [];

  for (var i = 0; i < events.length; i++) {
    var ev = events[i];
    var depart = ev.getStartTime();
    var arrivee = ev.getEndTime();
    var journeeEntiere = ev.isAllDayEvent();
    var minutes = journeeEntiere ? 0 : Math.max(0, Math.round((arrivee.getTime() - depart.getTime()) / 60000));
    var titre = ev.getTitle() || '';
    var desc = ev.getDescription() || '';
    var special = journeeEntiere || !!genreEvenementSpecial_(ev);

    var base = {
      titre: titre,
      lieu: ev.getLocation() || '',
      minutes: minutes,
      special: special,
      premier: !special && evenementPorteTagOrdre_(titre, desc, 'premier'),
      dernier: !special && evenementPorteTagOrdre_(titre, desc, 'dernier')
    };

    var dernier = new Date(Math.max(depart.getTime(), arrivee.getTime() - 60000));
    var jour = new Date(depart.getFullYear(), depart.getMonth(), depart.getDate());
    var garde = 0;
    while (jour.getTime() <= dernier.getTime() && garde < 60) {
      sortie.push({
        cle: Utilities.formatDate(jour, tz, 'yyyy-MM-dd'),
        titre: base.titre,
        lieu: base.lieu,
        minutes: base.minutes,
        special: base.special,
        premier: base.premier,
        dernier: base.dernier
      });
      jour = new Date(jour.getFullYear(), jour.getMonth(), jour.getDate() + 1);
      garde++;
    }
  }
  return sortie;
}

function evenementPorteTagOrdre_(titre, description, tag) {
  if (typeof porteLeTag_ === 'function') {
    return porteLeTag_(titre, description, tag);
  }
  var texte = normaliser_(String(titre || '') + ' ' +
    String(description || '').replace(/<br\s*\/?>/gi, '\n').replace(/<[^>]+>/g, ' '));
  return new RegExp('(#' + tag + '\\b|\\[' + tag + '\\])').test(texte);
}

function destinationMapsSecteur_(secteur) {
  return REQUETES_MAPS_SECTEUR[secteur] || (secteur + ', Saguenay-Lac-Saint-Jean, QC, Canada');
}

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

      var resultat = calculerTrajet_(agendas[a].maison, destinationMapsSecteur_(secteurs[s]));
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
      (i === 0) ? horodatage : '',
      L.aPremier, L.aDernier
    ]);
  }

  var plage = feuille.getRange(2, 1, lignes.length, nbCols);
  plage.setNumberFormat('@');
  feuille.getRange(2, 8, lignes.length, 4).setNumberFormat('0');
  feuille.getRange(2, 13, lignes.length, 2).setNumberFormat('0');
  plage.setValues(valeurs);
}

function minutesDeLHeure_(valeur, defaut) {
  if (valeur instanceof Date && !isNaN(valeur.getTime())) {
    return valeur.getHours() * 60 + valeur.getMinutes();
  }
  var m = String(valeur === null || valeur === undefined ? '' : valeur).match(/(\d{1,2})\s*[:h]\s*(\d{2})?/i);
  if (!m) { return defaut; }
  return Number(m[1]) * 60 + Number(m[2] || 0);
}

function joursTravailles_(texte) {
  var t = normaliser_(texte);
  var numeros = [];
  for (var i = 0; i < NOMS_JOURS.length; i++) {
    if (t.indexOf(NOMS_JOURS[i].substring(0, 3)) !== -1) { numeros.push(i); }
  }
  return numeros;
}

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

function classerParJour_(evenements, correspondances) {
  var parJour = {};
  for (var i = 0; i < evenements.length; i++) {
    var ev = evenements[i];
    var titre = String(ev.titre || '').trim();
    var lieu = String(ev.lieu || '').trim();
    var entree;

    if (normaliser_(titre).indexOf(PREFIXE_TITRE_CONGE) === 0) {
      entree = { genre: 'conge', secteur: '', zone: '', minutes: 0, premier: false, dernier: false };
    } else if (ev.special || (!lieu && titre.indexOf('/') === -1)) {
      entree = { genre: 'autre', secteur: '', zone: '', minutes: 0, premier: false, dernier: false };
    } else {
      var decoupe = decouperTitreFile_(titre, correspondances.secteurs);
      var parTitre = decoupe.code ? correspondances.secteurs[cleFile_(decoupe.code)] : null;
      var parAdresse = secteurDepuisAdresse_(lieu, correspondances.secteurs).trouve;
      var trouve = parTitre || ((parAdresse && parAdresse.secteur !== SECTEUR_GENERIQUE) ? parAdresse : null);
      entree = {
        genre: 'rdv',
        secteur: trouve ? trouve.secteur : '',
        zone: trouve ? trouve.zone : '',
        minutes: ev.minutes,
        premier: !!ev.premier,
        dernier: !!ev.dernier
      };
    }

    if (!parJour[ev.cle]) { parJour[ev.cle] = []; }
    parJour[ev.cle].push(entree);
  }
  return parJour;
}

function resumerJournee_(jour, nomTechnicien, entrees, trajetsTech, reglages) {
  var conge = false, nbRdv = 0, minJob = 0;
  var zones = {}, ordreZones = [], secteurs = [];
  var allerMax = 0, trajetInconnu = false;
  var aPremier = false, aDernier = false;

  for (var i = 0; i < entrees.length; i++) {
    var e = entrees[i];
    if (e.genre === 'conge') { conge = true; continue; }
    if (e.genre !== 'rdv') { continue; }

    nbRdv++;
    minJob += e.minutes;
    if (e.premier) { aPremier = true; }
    if (e.dernier) { aDernier = true; }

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
    minJournee: reglages.minutesJournee,
    aPremier: aPremier ? 'OUI' : 'NON',
    aDernier: aDernier ? 'OUI' : 'NON'
  };
}

function dureeLisible_(minutes) {
  var m = Math.max(0, Math.round(minutes));
  var reste = m % 60;
  return Math.floor(m / 60) + ' h ' + (reste < 10 ? '0' : '') + reste;
}

/**
 * Gère les interactions dans TBD - Céduler :
 * - changement de client (B4) : réinitialise la durée, les cases et les champs bleus ;
 * - case cochée chez Marc ou Christian : décoche toutes les autres cases des 4 semaines.
 */
function gererCasesCeduler_(e) {
  if (!e || !e.range) { return; }
  var feuille = e.range.getSheet();
  if (feuille.getName() !== SHEET_TBD_CEDULER) { return; }

  var ss = feuille.getParent();
  var plageChoix = ss.getRangeByName(PLAGE_CEDULER_CHOIX);
  var plageMarc  = ss.getRangeByName(PLAGE_CEDULER_CASES_MARC);
  var plageChris = ss.getRangeByName(PLAGE_CEDULER_CASES_CHRISTIAN);

  // 1. Changement de client sélectionné
  if (plageChoix && e.range.getRow() === plageChoix.getRow() && e.range.getColumn() === plageChoix.getColumn()) {
    var plageDuree = ss.getRangeByName(PLAGE_CEDULER_DUREE);
    var plageFiche = ss.getRangeByName(PLAGE_CEDULER_FICHE);
    if (plageDuree) { plageDuree.setValue(DUREE_RDV_DEFAUT); }
    if (plageFiche) { plageFiche.offset(0, 3, plageFiche.getNumRows(), 1).clearContent(); }
    decoucherPlageCases_(plageMarc);
    decoucherPlageCases_(plageChris);
    return;
  }

  // 2. Clic sur une case à cocher (Marc ou Christian)
  var col = e.range.getColumn();
  var row = e.range.getRow();
  var estMarc  = plageMarc  && col === plageMarc.getColumn()  && row >= plageMarc.getRow()  && row <= plageMarc.getLastRow();
  var estChris = plageChris && col === plageChris.getColumn() && row >= plageChris.getRow() && row <= plageChris.getLastRow();
  if (!estMarc && !estChris) { return; }

  if (e.range.getValue() === true) {
    decoucherPlageCases_(plageMarc, estMarc ? row : -1);
    decoucherPlageCases_(plageChris, estChris ? row : -1);
  }
}

function decoucherPlageCases_(plage, saufLigne) {
  if (!plage) { return; }
  var debut = plage.getRow();
  var vals = plage.getValues();
  var modifie = false;
  for (var i = 0; i < vals.length; i++) {
    if (vals[i][0] === true && (debut + i) !== saufLigne) {
      vals[i][0] = false;
      modifie = true;
    }
  }
  if (modifie) { plage.setValues(vals); }
}