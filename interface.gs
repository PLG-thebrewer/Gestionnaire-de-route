/**
 * INTERFACE
 *
 * Tout ce qui touche à l'interaction humaine avec le tableau de bord :
 * le menu du haut et la gestion des cases à cocher de sélection de
 * route. Dépend des constantes définies dans config.gs.
 *
 * Rappel : onOpen et onEdit sont des déclencheurs simples, un seul de
 * chaque par projet. Ne pas les redéclarer ailleurs.
 *
 * La ligne des cases à cocher (LIGNE_CHECKBOX) est retrouvée par son
 * libellé en colonne A, voir lireMiseEnPageTableau_ dans config.gs.
 */

// ---------------------------------------------------------------------------
// MENU
// ---------------------------------------------------------------------------

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Routes')
    .addItem('🔄 Charger et optimiser', 'chargerEtOptimiser')
    .addItem('🗓️ Construire le calendrier', 'construireCalendrier')
    .addItem('📋 Copier la route sélectionnée', 'copierRouteSelectionnee')
    .addToUi();

  SpreadsheetApp.getUi()
    .createMenu('Céduler')
    .addItem('📥 Mettre à jour la file À céduler', 'mettreAJourFileAttente')
    .addItem('👥 Mettre à jour les agendas des techniciens', 'mettreAJourAgendaTechs')
    .addSeparator()
    .addItem('✅ Céduler le RDV choisi', 'cedulerRdvChoisi')
    .addItem('➕ Ajouter le RDV coché à la journée (onglet Route)', 'ajouterRdvAJournee')
    .addToUi();
}

/**
 * Enchaîne les trois étapes qu'un clic sur le menu déclenche ensemble :
 * charger la route actuelle, calculer les routes calculées, puis
 * construire le calendrier visuel. Chaque étape ne se lance que si la
 * précédente a réellement réussi, pour ne jamais construire quelque
 * chose par-dessus des données qui n'existent pas. Une boîte de dialogue
 * confirme la fin, pour que ma mère sache que tout est prêt à consulter.
 */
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

/**
 * Copie la route sélectionnée dans le calendar. Voir export.gs pour
 * l'implémentation complète (validations, écran de confirmation,
 * écriture).
 *
 * "Mettre à jour la file À céduler" est dans file_attente.gs : il lit
 * les calendriers d'attente et reconstruit les onglets À céduler et
 * File par secteur, sans rien modifier au calendrier.
 */

// ---------------------------------------------------------------------------
// CASES À COCHER, COMPORTEMENT "BOUTON RADIO"
// ---------------------------------------------------------------------------

function onEdit(e) {
  gererCheckboxRoute_(e);
  gererCasesCeduler_(e);
}

/**
 * Applique le comportement "bouton radio" aux cases de sélection de route.
 * Ignore tout edit qui ne touche pas une case connue à la bonne ligne,
 * ainsi que les edits sur plusieurs lignes (collage, remplissage) pour
 * rester simple et prévisible. La colonne "Actuel" (selectionnable: false
 * dans CASES_ROUTE) n'a plus de case à cocher depuis l'ajout de la ligne
 * "Route sélectionnée" ; un edit dessus, volontaire ou accidentel, est
 * donc ignoré comme s'il ne s'agissait pas d'une case de route connue.
 *
 * Chaque case vit dans une cellule fusionnée de 3 colonnes (G22:I22,
 * L22:N22, etc.). Un edit sur une telle cellule rapporte la colonne
 * d'ancrage du bloc (getColumn(), la première colonne), pas celle du
 * milieu utilisée ailleurs pour le calendrier, d'où l'usage de
 * colonneCheckbox ici plutôt que colonne. Pour la même raison, on ne
 * teste plus le nombre de colonnes de l'edit : pour une cellule
 * fusionnée, il reflète la largeur du bloc, pas 1, même pour un simple
 * clic sur la case.
 */
function gererCheckboxRoute_(e) {
  var range = e.range;
  var feuille = range.getSheet();

  if (feuille.getName() !== SHEET_TABLEAU) return;

  // La ligne des cases n'est pas fixe : on la retrouve par son libellé
  // (config.gs). Fait seulement pour un edit dans le tableau de bord,
  // pour ne rien coûter aux autres onglets.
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
  if (!caseEditee) return; // l'edit ne touche pas une case de route sélectionnable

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

/**
 * Retourne l'entrée de CASES_ROUTE dont la case est cochée, ou null si
 * aucune case n'est cochée. Source unique de vérité pour tout code qui a
 * besoin de savoir quelle route est actuellement sélectionnée. Les
 * routes non selectionnables (Actuel) sont ignorées, elles n'ont pas de
 * case à consulter. La lecture se fait à la colonne d'ancrage
 * (colonneCheckbox), là où la cellule fusionnée garde réellement sa
 * valeur.
 */
function routeSelectionnee_(feuille) {
  lireMiseEnPageTableau_(feuille);
  for (var i = 0; i < CASES_ROUTE.length; i++) {
    if (!CASES_ROUTE[i].selectionnable) continue;
    var valeur = feuille.getRange(CASES_ROUTE[i].colonneCheckbox + LIGNE_CHECKBOX).getValue();
    if (valeur === true) { return CASES_ROUTE[i]; }
  }
  return null;
}

/**
 * Retourne TOUTES les entrées de CASES_ROUTE dont la case est cochée
 * (tableau vide si aucune). Contrairement à routeSelectionnee_(), qui
 * s'arrête à la première trouvée, celle-ci sert à export.gs pour
 * détecter le cas anormal où plus d'une case serait cochée à la fois
 * (collage, bogue, edit manuel direct dans la cellule) avant de mettre
 * à jour un vrai calendrier : le comportement "bouton radio" de
 * gererCheckboxRoute_ le garantit dans l'usage normal, mais une
 * opération irréversible mérite sa propre vérification plutôt que de
 * faire confiance à l'interface seule.
 */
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

/**
 * Coche la case de la route nommée nomRoute et décoche toutes les
 * autres. Utilisée pour une présélection faite par le script lui-même
 * (par exemple la route la plus courte, une fois les routes
 * calculés dans optimize.gs), plutôt que par un clic humain : setValue()
 * ne déclenche pas onEdit, donc le comportement "bouton radio" de
 * gererCheckboxRoute_ ne s'applique pas ici, il faut le reproduire à la
 * main.
 */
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
  return lettre.toUpperCase().charCodeAt(0) - 64; // A=1, B=2, etc.
}