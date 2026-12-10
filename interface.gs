/**
 * INTERFACE
 *
 * Tout ce qui touche à l'interaction humaine avec le tableau de bord :
 * les menus du haut et la gestion des cases à cocher de sélection de
 * route. Dépend des constantes définies dans config.gs.
 */

// ---------------------------------------------------------------------------
// MENU
// ---------------------------------------------------------------------------

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Routes')
    .addItem('🔄 Charger et optimiser', 'chargerEtOptimiser')
    .addItem('📋 Copier la route sélectionnée', 'copierRouteSelectionnee')
    .addItem('➕ Ajouter le RDV sélectionné à la journée', 'ajouterRdvAJournee')
    .addSeparator()
    .addItem('🔁 Tout synchroniser', 'synchroniserTout')
    .addToUi();

  SpreadsheetApp.getUi()
    .createMenu('Céduler')
    .addItem('💾 Enregistrer la fiche (1er contact)', 'enregistrerFichePremierContact')
    .addItem('✅ Céduler le RDV', 'cedulerRdvChoisi')
    .addItem('↩️ Retourner à la file', 'renvoyerRdvEnFile')
    .addItem('🖨️ Imprimer la liste', 'imprimerListeRdv')
    .addSeparator()
    .addItem('🔁 Tout synchroniser', 'synchroniserTout')
    .addToUi();
}

function chargerEtOptimiser() {
  var ss = SpreadsheetApp.getActive();

  ss.toast('Importation du calendrier en cours…', 'Étape 1 sur 3 : import', 15);
  var importReussi = importerRouteActuelle();
  if (!importReussi) { return; }

  ss.toast('Calcul des routes optimisées en cours…', 'Étape 2 sur 3 : optimisation', 15);
  var optimisationReussie = optimiserRoutes();
  if (!optimisationReussie) { return; }

  ss.toast('Construction du calendrier en cours…', 'Étape 3 sur 3 : calendrier', 15);
  var resultatCalendrier = construireCalendrier();
  if (!resultatCalendrier.succes) { return; }

  var message = 'La route actuelle, les 3 routes et le calendrier visuel sont à jour. ' +
                'Tu peux consulter les résultats.';

  if (resultatCalendrier.nomsManquants.length) {
    message += '\n\nAttention : ' + resultatCalendrier.nomsManquants.length +
               ' route(s) non représentée(s) dans le calendrier, faute de données : ' +
               resultatCalendrier.nomsManquants.join(', ') + '.';
  }

  SpreadsheetApp.getUi().alert('Opération terminée', message, SpreadsheetApp.getUi().ButtonSet.OK);
}

// ---------------------------------------------------------------------------
// CASES À COCHER, COMPORTEMENT "BOUTON RADIO"
// ---------------------------------------------------------------------------

function onEdit(e) {
  gererCheckboxRoute_(e);
  gererCasesCeduler_(e);
}

function gererCheckboxRoute_(e) {
  var range = e.range;
  var feuille = range.getSheet();

  if (feuille.getName() !== SHEET_TABLEAU) return;

  lireMiseEnPageTableau_(feuille);
  if (range.getRow() !== LIGNE_CHECKBOX) return;
  if (range.getNumRows() !== 1) return;

  var colonneEditee = range.getColumn();
  var caseEditee = null;
  for (var i = 0; i < CASES_ROUTE.length; i++) {
    if (!CASES_ROUTE[i].selectionnable) continue;
    if (colonneVersIndex_(CASES_ROUTE[i].colonneCheckbox) === colonneEditee) {
      caseEditee = CASES_ROUTE[i];
      break;
    }
  }
  if (!caseEditee) return;

  var valeur = range.getValue();

  if (valeur !== true) {
    if (CELLULE_ROUTE_SELECTIONNEE) {
      feuille.getRange(CELLULE_ROUTE_SELECTIONNEE).setValue('');
    }
    return;
  }

  for (var j = 0; j < CASES_ROUTE.length; j++) {
    if (!CASES_ROUTE[j].selectionnable) continue;
    if (CASES_ROUTE[j].colonne === caseEditee.colonne) continue;
    var cellule = feuille.getRange(CASES_ROUTE[j].colonneCheckbox + LIGNE_CHECKBOX);
    if (cellule.getValue() === true) {
      cellule.setValue(false);
    }
  }

  if (CELLULE_ROUTE_SELECTIONNEE) {
    feuille.getRange(CELLULE_ROUTE_SELECTIONNEE).setValue(caseEditee.nom);
  }
}

function routeSelectionnee_(feuille) {
  lireMiseEnPageTableau_(feuille);
  for (var i = 0; i < CASES_ROUTE.length; i++) {
    if (!CASES_ROUTE[i].selectionnable) continue;
    var valeur = feuille.getRange(CASES_ROUTE[i].colonneCheckbox + LIGNE_CHECKBOX).getValue();
    if (valeur === true) { return CASES_ROUTE[i]; }
  }
  return null;
}

function routesCochees_(feuille) {
  lireMiseEnPageTableau_(feuille);
  var resultat = [];
  for (var i = 0; i < CASES_ROUTE.length; i++) {
    if (!CASES_ROUTE[i].selectionnable) continue;
    var valeur = feuille.getRange(CASES_ROUTE[i].colonneCheckbox + LIGNE_CHECKBOX).getValue();
    if (valeur === true) { resultat.push(CASES_ROUTE[i]); }
  }
  return resultat;
}

function selectionnerRoute_(feuille, nomRoute) {
  lireMiseEnPageTableau_(feuille);
  for (var i = 0; i < CASES_ROUTE.length; i++) {
    if (!CASES_ROUTE[i].selectionnable) continue;
    var cellule = feuille.getRange(CASES_ROUTE[i].colonneCheckbox + LIGNE_CHECKBOX);
    cellule.setValue(CASES_ROUTE[i].nom === nomRoute);
  }

  if (CELLULE_ROUTE_SELECTIONNEE) {
    feuille.getRange(CELLULE_ROUTE_SELECTIONNEE).setValue(nomRoute);
  }
}

function colonneVersIndex_(lettre) {
  return lettre.toUpperCase().charCodeAt(0) - 64;
}