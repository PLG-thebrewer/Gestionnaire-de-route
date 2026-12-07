/**
 * JOURNAL
 *
 * Garde une trace de l'utilisation du gestionnaire dans l'onglet
 * Journal (SHEET_JOURNAL dans config.gs), une ligne par événement :
 *
 *   - Calcul           : "Charger et optimiser" a terminé, avec la route
 *                        suggérée (celle qui finit le plus tôt).
 *   - Copie confirmée  : une route a été copiée au calendrier.
 *   - Copie annulée    : l'écran de confirmation est apparu, mais
 *                        l'utilisatrice a cliqué sur Non.
 *   - Copie bloquée    : une validation a empêché la copie (aucune case
 *                        cochée, événement ignoré, etc.), avec le
 *                        message affiché.
 *
 * Chaque ligne porte aussi, à droite du détail, la taille de la journée
 * (nombre de RDV, nombre et durée des suivis) et l'heure de retour et la
 * distance de CHACUNE des 4 routes calculées, pas seulement de la
 * suggérée et de la choisie. C'est ce qui permet de mesurer le gain réel
 * (Même ordre mais réaliste est le point de départ) et de comprendre un
 * choix différent de la suggestion.
 *
 * La suggestion est mémorisée dans les propriétés du document au moment
 * du calcul, puisque la copie est une exécution séparée qui n'a plus
 * accès aux variables du calcul. Elle n'est réutilisée que si le
 * technicien et la date correspondent encore.
 *
 * Règle absolue : le journal ne doit JAMAIS faire échouer le calcul ou
 * la copie. Toute erreur ici est attrapée et seulement notée dans les
 * journaux d'exécution d'Apps Script.
 *
 * Dépend de config.gs, de normaliser_ (import.gs) et de
 * formatDateAlerte_ (export.gs).
 */

// Les 4 routes calculées, dans l'ordre du tableau de bord, avec le nom
// court utilisé dans les en-têtes du journal. nom doit rester identique
// aux noms de CASES_ROUTE et CARTES (config.gs).
var ROUTES_JOURNAL = [
  { nom: 'Même ordre mais réaliste', court: 'Même ordre' },
  { nom: 'Suivis en premier',        court: 'Suivis en premier' },
  { nom: 'Suivis en AM',             court: 'Suivis en AM' },
  { nom: "Suivis n'importe quand",   court: "N'importe quand" }
];

// Les 12 premières colonnes n'ont pas changé de place depuis le début du
// journal, pour que les anciennes lignes restent lisibles. Tout ce qui
// est nouveau s'ajoute à droite.
var ENTETES_JOURNAL = (function () {
  var entetes = [
    'Horodatage', 'Action', 'Technicien', 'Date de la route',
    'Route suggérée', 'Route choisie', 'Choix = suggestion',
    'Fin suggérée', 'Fin choisie', 'Km suggérée', 'Km choisie', 'Détail',
    'Nb RDV', 'Nb suivis', 'Min suivis'
  ];
  for (var i = 0; i < ROUTES_JOURNAL.length; i++) {
    entetes.push('Fin ' + ROUTES_JOURNAL[i].court);
    entetes.push('Km ' + ROUTES_JOURNAL[i].court);
  }
  return entetes;
})();

// ---------------------------------------------------------------------------
// SUGGESTION MÉMORISÉE
// ---------------------------------------------------------------------------

/**
 * Mémorise la suggestion du dernier calcul. scenarios est un objet
 * { nomRoute: { fin: 'HH:mm', km: nombre } } couvrant les 4 routes
 * optimisées, pour pouvoir comparer la suggérée et la choisie au moment
 * de la copie. stats est un objet { nbRdv, nbSuivis, minSuivis } qui
 * décrit la journée calculée. Retourne l'objet mémorisé, pour que
 * l'appelant puisse le journaliser directement.
 */
function memoriserSuggestion_(technicien, dateVal, nomSuggere, scenarios, stats) {
  var suggestion = {
    technicien: technicien,
    date: formatDateAlerte_(dateVal),
    suggeree: nomSuggere,
    scenarios: scenarios,
    stats: stats || {}
  };
  try {
    PropertiesService.getDocumentProperties()
      .setProperty(CLE_PROPRIETE_SUGGESTION, JSON.stringify(suggestion));
  } catch (e) {
    console.warn('Journal, suggestion non mémorisée : ' + e.message);
  }
  return suggestion;
}

/**
 * Relit la suggestion mémorisée, ou null si elle n'existe pas ou ne
 * concerne pas ce technicien et cette date (calcul fait pour une autre
 * journée depuis).
 */
function lireSuggestion_(technicien, dateVal) {
  try {
    var brut = PropertiesService.getDocumentProperties().getProperty(CLE_PROPRIETE_SUGGESTION);
    if (!brut) { return null; }
    var s = JSON.parse(brut);
    if (normaliser_(s.technicien) !== normaliser_(technicien)) { return null; }
    if (!(dateVal instanceof Date) || s.date !== formatDateAlerte_(dateVal)) { return null; }
    return s;
  } catch (e) {
    return null;
  }
}

// ---------------------------------------------------------------------------
// ÉCRITURE
// ---------------------------------------------------------------------------

/**
 * Ajoute une ligne au journal. infos peut contenir : technicien, date
 * (Date), suggestion (objet de memoriserSuggestion_/lireSuggestion_),
 * routeChoisie (nom), detail (texte libre). Tout champ absent reste
 * vide.
 */
function journaliser_(action, infos) {
  try {
    infos = infos || {};
    var s = infos.suggestion || null;
    var suggeree = s ? s.suggeree : '';
    var choisie = infos.routeChoisie || '';

    var statsSuggeree = (s && s.scenarios && s.scenarios[suggeree]) || {};
    var statsChoisie  = (s && s.scenarios && choisie && s.scenarios[choisie]) || {};

    var memeChoix = (suggeree && choisie) ? (suggeree === choisie ? 'Oui' : 'Non') : '';

    var ligne = [
      new Date(),
      action,
      infos.technicien || '',
      (infos.date instanceof Date) ? infos.date : '',
      suggeree,
      choisie,
      memeChoix,
      statsSuggeree.fin || '',
      statsChoisie.fin || '',
      valeurOuVide_(statsSuggeree.km),
      valeurOuVide_(statsChoisie.km),
      infos.detail || ''
    ];

    // Taille de la journée, puis retour et distance de chaque route.
    // Vides si aucun calcul n'est mémorisé pour ce technicien et cette
    // date (copie bloquée avant tout calcul, par exemple).
    var journee = (s && s.stats) || {};
    ligne.push(valeurOuVide_(journee.nbRdv), valeurOuVide_(journee.nbSuivis), valeurOuVide_(journee.minSuivis));

    for (var i = 0; i < ROUTES_JOURNAL.length; i++) {
      var stats = (s && s.scenarios && s.scenarios[ROUTES_JOURNAL[i].nom]) || {};
      ligne.push(stats.fin || '', valeurOuVide_(stats.km));
    }

    feuilleJournal_().appendRow(ligne);
  } catch (e) {
    console.warn('Journal, ligne non écrite (' + action + ') : ' + e.message);
  }
}

function valeurOuVide_(v) {
  return (v === undefined || v === null) ? '' : v;
}

/**
 * Retourne l'onglet Journal, en le créant au besoin (en-têtes, première
 * ligne figée, formats de date). La création ne change pas l'onglet
 * affiché, pour ne pas sortir l'utilisatrice du tableau de bord.
 */
function feuilleJournal_() {
  var ss = SpreadsheetApp.getActive();
  var feuille = ss.getSheetByName(SHEET_JOURNAL);
  if (feuille) {
    // Un journal créé par une version précédente a moins de colonnes :
    // on complète sa ligne d'en-têtes une seule fois, la première fois
    // qu'une ligne plus large va y être ajoutée.
    if (feuille.getLastColumn() < ENTETES_JOURNAL.length) { ecrireEntetesJournal_(feuille); }
    return feuille;
  }

  var actif = ss.getActiveSheet();
  feuille = ss.insertSheet(SHEET_JOURNAL, ss.getSheets().length);

  ecrireEntetesJournal_(feuille);
  feuille.setFrozenRows(1);
  feuille.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm');
  feuille.getRange('D:D').setNumberFormat('yyyy-mm-dd');
  feuille.autoResizeColumns(1, ENTETES_JOURNAL.length);

  if (actif) { ss.setActiveSheet(actif); }
  return feuille;
}

function ecrireEntetesJournal_(feuille) {
  if (feuille.getMaxColumns() < ENTETES_JOURNAL.length) {
    feuille.insertColumnsAfter(feuille.getMaxColumns(), ENTETES_JOURNAL.length - feuille.getMaxColumns());
  }
  feuille.getRange(1, 1, 1, ENTETES_JOURNAL.length).setValues([ENTETES_JOURNAL])
    .setFontWeight('bold').setBackground(COULEUR_ENTETE).setFontColor('#ffffff');
}