/**
 * CONFIG
 *
 * Toute la configuration du projet : noms d'onglets, adresses de cellules,
 * constantes métier. Rien d'autre ne devrait vivre ici, à l'exception des
 * deux fonctions qui résolvent les valeurs lues dans Paramètres.
 *
 * Les fichiers du projet : interface.gs (menu, cases à cocher), import.gs
 * (import de la route actuelle), optimize.gs (les routes calculées),
 * calendrier.gs (le calendrier visuel du tableau de bord), export.gs (mise
 * à jour du vrai calendrier Google à partir de la route sélectionnée),
 * journal.gs (journal d'utilisation), guide.gs (onglet Guide), config.gs
 * (ce fichier).
 */

// ---------------------------------------------------------------------------
// ONGLETS
// ---------------------------------------------------------------------------

var SHEET_PARAMS  = 'Paramètres';
var SHEET_TABLEAU  = 'TBD - Route';
var SHEET_DETAILS  = 'Détails des routes';

// ---------------------------------------------------------------------------
// PARAMÈTRES, TABLE TECHNICIENS
// ---------------------------------------------------------------------------

var COL_TECH_NOM      = 'Nom';
var COL_TECH_CALENDAR = 'Nom du calendrier';
var COL_TECH_ENTREPOT = 'Adresse entrepôt';
var COL_TECH_MAISON   = 'Adresse de maison';

// ---------------------------------------------------------------------------
// PARAMÈTRES, TABLE SERVICES
// ---------------------------------------------------------------------------

var COL_SERVICE_TYPE  = 'Type de rdv';
var COL_SERVICE_TAG   = 'Tag';
var COL_SERVICE_DUREE = 'Durée';

// ---------------------------------------------------------------------------
// PARAMÈTRES, RÉGLAGES GÉNÉRAUX
// ---------------------------------------------------------------------------

// Paramètres lus par leur étiquette, pas par une adresse de cellule
// fixe : trois fois de suite, une simple réorganisation de l'onglet
// Paramètres (ajout d'une ligne dans Services, réordonnancement) a
// décalé des adresses codées en dur et cassé la lecture en silence
// (repli sur une valeur par défaut, sans avertissement). Tant que le
// texte de l'étiquette et la position "juste à droite de l'étiquette"
// restent les mêmes, ce système survit à n'importe quel ajout ou
// déplacement de ligne ailleurs sur la feuille. Voir
// lireValeurParEtiquette_, plus bas.

// Bloc "Paramètres de journée", étiquette en colonne A, valeur en B.
var ETIQUETTE_PARAM_DEBUT        = 'Début de journée';
var ETIQUETTE_PARAM_ARRIVEE_MIN  = 'Arrivée min chez un client';
var ETIQUETTE_PARAM_ENTREPOT     = "Temps d'arrêt entrepôt";
var ETIQUETTE_PARAM_FACTURATION  = 'Temps de facturation';
var ETIQUETTE_PARAM_LIMITE_AM    = 'Heure max pour suivis';
var ETIQUETTE_PARAM_PAUSE_DUREE  = 'Pause dîner';
var ETIQUETTE_PARAM_PAUSE_MIN    = 'Heure min pour dîner';
var ETIQUETTE_PARAM_PAUSE_LIMITE = 'Heure max pour dîner';

// Bloc "Paramètres de calcul et d'affichage", étiquette en colonne C, valeur en D.
var ETIQUETTE_PARAM_ARRONDI          = 'Arrondi trajets';
var ETIQUETTE_PARAM_TOLERANCE        = 'Tolérance durée';
var ETIQUETTE_PARAM_LIGNES_PAR_ROUTE = 'nb de lignes par route';

var TYPE_DECLENCHE_ENTREPOT = "Suivi d'installation";
// Nom du "Type de rdv" dans Paramètres qui marque un événement à
// exclure complètement (ni RDV, ni ignoré) : c'est ce nom, pas le tag
// [INFO] lui-même, qui est fixe ici. Le tag reste entièrement piloté par
// Paramètres, comme pour TYPE_DECLENCHE_ENTREPOT.
var TYPE_INFO = 'Information';
var MODE_TRAJET = 'DRIVING';

// Valeurs de repli, remplacées par Paramètres dès que
// lireParametresGlobaux_() tourne.
var DUREE_ENTREPOT_MIN  = 15;
var TOLERANCE_DUREE_MIN = 0;
var ARRONDI_MIN         = 15;
var FACTURATION_MIN     = 0;
var HEURE_DEPART_DEFAUT = '08:00';

// Pause dîner. Valeurs de repli, remplacées par Paramètres dès que
// lireParametresGlobaux_() tourne.
var PAUSE_MINUTES   = 30;
var PAUSE_PLUS_TOT  = '11:30';
var PAUSE_PLUS_TARD = '13:00';

// Limite du mode Suivis en AM. Valeur de repli, remplacée par
// Paramètres dès que lireParametresGlobaux_() tourne.
var LIMITE_AM = '12:00';

// Heure la plus tôt où un technicien peut se présenter chez un client.
// "Début de journée" reste l'heure la plus tôt du départ de la maison :
// si le premier client est proche, c'est le départ qui est retardé, pour
// arriver à cette heure-ci plutôt qu'avant. L'arrêt à l'entrepôt n'est
// pas un client, il peut se faire avant. Valeur de repli, remplacée par
// Paramètres dès que lireParametresGlobaux_() tourne.
var ARRIVEE_MIN_CLIENT = '08:00';

// Limites techniques de l'API Maps, pas des réglages métier : le nombre
// maximal de RDV que setOptimizeWaypoints() peut réordonner en un appel,
// et le nombre de positions testées en mode Suivis en AM.
var MAX_WAYPOINTS = 10;
var MAX_CANDIDATS = 8;

// Texte qui marque, dans la colonne Note de Détails des routes, un
// trajet que Maps n'a pas pu calculer. Écrit par import.gs et
// optimize.gs, relu par export.gs pour bloquer la copie d'une route dont
// l'horaire est faux. Un seul endroit pour ce texte, pour que l'écriture
// et la détection ne puissent jamais diverger.
var MARQUEUR_TRAJET_ERREUR = 'TRAJET NON CALCULÉ';

// Trajets gardés en mémoire d'un calcul à l'autre (CacheService), pour
// ne pas redemander à Maps un trajet déjà connu quand la même journée est
// recalculée. 21600 secondes (6 heures) est le maximum permis. Changer le
// préfixe vide le cache d'un coup, à faire si la façon de calculer un
// trajet change.
var CACHE_TRAJETS_SECONDES = 21600;
var PREFIXE_CACHE_TRAJET   = 'trajet-v1:';

// ---------------------------------------------------------------------------
// TABLEAU DE BORD
// ---------------------------------------------------------------------------

// Cellules où lire le technicien et la date.
var CELLULE_TECHNICIEN = 'B2';
var CELLULE_DATE       = 'B4';

// Ligne des cases à cocher de sélection de route (comportement "bouton
// radio") et première ligne de la grille du calendrier visuel. Ces deux
// lignes ne sont plus fixes : elles sont retrouvées par leur libellé en
// colonne A du tableau de bord (voir lireMiseEnPageTableau_, plus bas),
// pour qu'on puisse ajouter, retirer ou déplacer des lignes dans le haut
// du tableau de bord sans toucher au code. Les valeurs ci-dessous ne
// servent que de repli, si un libellé est introuvable.
var LIGNE_CHECKBOX = 24;

// Libellés cherchés en colonne A (sans accents ni casse, ':' final
// ignoré). La ligne des cases est celle du premier ; la grille commence
// à la ligne qui suit le second.
var ETIQUETTE_TABLEAU_CHECKBOX   = 'Route à Copier';
var ETIQUETTE_TABLEAU_CALENDRIER = 'Calendrier';

// Vrai dès que la mise en page a été lue pendant cette exécution, pour
// ne pas relire la colonne A à chaque appel.
var MISE_EN_PAGE_LUE = false;

// selectionnable: false pour "Actuel", qui n'a plus de case à cocher
// depuis l'ajout de la ligne "Route sélectionnée" au bas de chaque
// colonne optimisée. interface.gs s'en sert pour ignorer cette colonne
// dans toute la logique de sélection, plutôt que de se fier au simple
// fait que la cellule C22 n'a plus de case cochable.
//
// colonne reste la colonne du milieu de chaque bloc de 3 colonnes,
// utilisée par calendrier.gs pour dessiner les blocs du calendrier.
// colonneCheckbox est la colonne d'ancrage réelle de la case à cocher,
// c'est-à-dire la première colonne du bloc fusionné (G22:I22, L22:N22,
// etc.) : c'est cette colonne, pas celle du milieu, qu'un edit sur une
// cellule fusionnée rapporte, donc c'est elle qu'il faut utiliser pour
// lire ou écrire l'état de la case.
var CASES_ROUTE = [
  { colonne: 'C', nom: 'Actuel', selectionnable: false },
  { colonne: 'H', nom: 'Même ordre mais réaliste', selectionnable: true, colonneCheckbox: 'G' },
  { colonne: 'M', nom: 'Suivis en AM', selectionnable: true, colonneCheckbox: 'L' },
  { colonne: 'R', nom: "Plus loin d'abord", selectionnable: true, colonneCheckbox: 'Q' }
];

// Cellule où le nom de la route sélectionnée est écrit, pour que des
// formules du tableau de bord lisent une seule valeur plutôt que cinq
// cases séparées. Laisse '' pour désactiver.
var CELLULE_ROUTE_SELECTIONNEE = '';

// Cellule où optimize.gs écrit le nom de la route suggérée. Les formules
// "route suggérée" de la ligne 6 du tableau de bord la lisent, pour que
// l'étoile et la case cochée par défaut désignent toujours la même
// route. Laisse '' pour désactiver.
var CELLULE_ROUTE_SUGGEREE = 'Y4';

// Routes calculées et sélectionnables, mais jamais proposées comme
// suggestion. Aucune pour l'instant : la liste reste là pour pouvoir en
// écarter une sans toucher au code de choisirSuggestion_.
var ROUTES_NON_SUGGEREES = [];

// ---------------------------------------------------------------------------
// DÉTAILS DES ROUTES
// ---------------------------------------------------------------------------

// Chaque scénario occupe une carte de hauteur fixe, peu importe le
// nombre de RDV ce jour-là. Valeur de repli, remplacée par Paramètres
// ("nb de lignes par route") dès que lireParametresGlobaux_() tourne.
var HAUTEUR_CARTE = 60;

// Ligne des en-têtes de la liste, relative au début de la carte.
var LIGNE_ENTETES_CARTE = 2;

// 10 colonnes visibles (mêmes que la V1) plus une 11e cachée, l'ID de
// l'événement calendrier. C'est la seule information qu'on ne peut pas
// retrouver après coup : tout le reste (adresse, invités, description)
// peut être relu en direct via CalendarApp.getEventById() au moment de
// l'export, donc pas besoin de le dupliquer ici.
var NB_COLONNES = 11;

// Position de chaque scénario. Mêmes noms que CASES_ROUTE, pour rester
// cohérent avec les cases à cocher du tableau de bord.
var CARTES = [
  { index: 0, nom: 'Actuel' },
  { index: 1, nom: 'Même ordre mais réaliste' },
  { index: 2, nom: 'Suivis en AM' },
  { index: 3, nom: "Plus loin d'abord" }
];

// ---------------------------------------------------------------------------
// MISE EN FORME
// ---------------------------------------------------------------------------

var COULEUR_ENTETE = '#38761d';

// ---------------------------------------------------------------------------
// CALENDRIER VISUEL (tableau de bord)
// ---------------------------------------------------------------------------

// La grille commence à cette ligne, qui représente GRILLE_HEURE_DEBUT.
// Une ligne = GRILLE_MINUTES_PAR_LIGNE minutes, jusqu'à GRILLE_HEURE_FIN
// inclusivement. Valeur de repli : la vraie ligne est retrouvée par le
// libellé "Calendrier" en colonne A (voir lireMiseEnPageTableau_).
var GRILLE_LIGNE_DEBUT       = 28;
var GRILLE_HEURE_DEBUT       = '07:00';
var GRILLE_HEURE_FIN         = '22:45';
var GRILLE_MINUTES_PAR_LIGNE = 15;

// Couleur de fond par type de bloc. La comparaison se fait après
// normalisation (accents et casse ignorés), voir couleurPourType_ dans
// calendrier.gs. Un type absent de cette liste reçoit COULEUR_GRILLE_DEFAUT.
var COULEURS_TYPE_GRILLE = {
  'Appel de service': '#d9ead3',
  "Suivi d'installation": '#cfe2f3',
  'Entrepôt': '#9fc5e8',
  'Pause': '#f9cb9c'
};
var COULEUR_GRILLE_DEFAUT = '#e0e0e0';

// Couleur de fond d'une case vide de la grille (pas blanc pur).
var COULEUR_GRILLE_FOND = '#f9faf8';

// Couleur de la ligne entre les rangées de la grille. Redessinée à
// chaque nettoyage (voir viderGrilleCalendrier_ dans calendrier.gs),
// parce que fusionner puis défusionner des cellules l'efface.
var COULEUR_GRILLE_LIGNE = '#d9d9d9';

// Une ligne toutes les GRILLE_LIGNES_ENTRE_TRAITS rangées, à partir de
// GRILLE_LIGNE_DEBUT. 4 = aux heures pleines seulement (une ligne par
// 60 min, avec une grille au quart d'heure). Mets 2 pour une ligne aux
// demi-heures aussi, ou 1 pour une ligne à chaque rangée.
var GRILLE_LIGNES_ENTRE_TRAITS = 4;

// ---------------------------------------------------------------------------
// ÉTAT PARTAGÉ
// ---------------------------------------------------------------------------

// Cache des trajets, remis à zéro au début de chaque import ou calcul.
var CACHE_TRAJETS = {};

// ---------------------------------------------------------------------------
// JOURNAL D'UTILISATION
// ---------------------------------------------------------------------------

// Onglet où journal.gs ajoute une ligne à chaque calcul et à chaque
// tentative de copie au calendrier. Créé automatiquement s'il n'existe
// pas, en dernière position du classeur.
var SHEET_JOURNAL = 'Journal';

// Clé des propriétés du document où la route suggérée par le dernier
// calcul est mémorisée, pour la comparer plus tard au choix fait au
// moment de la copie (deux exécutions de script séparées).
var CLE_PROPRIETE_SUGGESTION = 'derniereSuggestion';

// ---------------------------------------------------------------------------
// EXPORT AU CALENDRIER
// ---------------------------------------------------------------------------

// Ligne repère insérée dans la description de l'événement d'information,
// suivie du lien Maps. Permet à export.gs de retrouver et remplacer un
// lien ajouté lors d'un export précédent plutôt que d'en empiler un
// nouveau à chaque fois, sans jamais toucher au reste de la description
// (notes, pièces jointes, etc. restent intactes).
var MARQUEUR_LIEN_MAPS = '--- Lien Google Maps de la route de la journée ---';

// Anciennes versions du repère, encore présentes dans les événements
// exportés avant le changement de libellé. Reconnues pour remplacer le
// lien proprement plutôt que d'en empiler un deuxième.
var MARQUEURS_LIEN_MAPS_ANCIENS = ['--- Lien Google Maps (ajouté automatiquement) ---'];

// Titres des événements Entrepôt et Dîner créés (ou déplacés, s'ils
// existent déjà) au vrai calendrier par "Copier la route sélectionnée".
var TITRE_EVENEMENT_ENTREPOT = 'ENTREPOT - passer chercher les pièces';
var TITRE_EVENEMENT_DINER    = 'DINER';

// Étiquette invisible (CalendarEvent.setTag) posée sur les événements
// Entrepôt et Dîner, pour les retrouver d'un export à l'autre même si
// leur titre a été modifié à la main, et les déplacer plutôt que d'en
// créer un nouveau à chaque fois. Rien n'apparaît dans la description
// ni ailleurs dans Google Agenda.
var CLE_TAG_EVENEMENT_SPECIAL = 'gestionnaire-routes';
var VALEUR_TAG_ENTREPOT = 'entrepot';
var VALEUR_TAG_DINER    = 'diner';

// Anciens marqueurs visibles, écrits dans la description avant le
// passage aux étiquettes invisibles. Encore reconnus pour les événements
// déjà au calendrier, puis retirés au prochain export.
var ANCIEN_MARQUEUR_ENTREPOT = '[gestionnaire-routes:entrepot]';
var ANCIEN_MARQUEUR_DINER    = '[gestionnaire-routes:diner]';

// Couleur spéciale de ces deux événements au calendrier, une par
// technicien, pour qu'ils se distinguent des vrais rendez-vous d'un
// coup d'oeil. Clé : nom du technicien (comparé sans accents ni casse).
// Valeur : n'importe quelle clé de l'énumération CalendarApp.EventColor
// (PALE_BLUE, PALE_GREEN, MAUVE, PALE_RED, YELLOW, ORANGE, CYAN, GRAY,
// BLUE, GREEN, RED). Un technicien absent d'ici garde la couleur par
// défaut du calendrier, rien ne plante.
var COULEUR_EVENEMENTS_SPECIAUX = {
  'Christian': 'PALE_BLUE',
  'Marc': 'GREEN'
};

// ---------------------------------------------------------------------------
// LECTURE DES PARAMÈTRES
// ---------------------------------------------------------------------------

/**
 * Cherche etiquette (comparée sans accents ni casse, ':' final ignoré)
 * dans colonneEtiquette de l'onglet Paramètres, du haut jusqu'à la
 * dernière ligne utilisée, et retourne la valeur de la cellule juste à
 * droite. Retourne null si l'étiquette est introuvable ; minutesOption_
 * (plus bas) traite déjà null comme "valeur absente" et retombe sur son
 * repli, donc rien ne plante si une étiquette est un jour renommée ou
 * retirée, seule cette valeur-là redevient sa valeur par défaut.
 */
function lireValeurParEtiquette_(sh, colonneEtiquette, etiquette) {
  var derniereLigne = sh.getLastRow();
  if (derniereLigne < 1) { return null; }

  var valeurs = sh.getRange(1, colonneEtiquette, derniereLigne, 1).getValues();
  var cible = normaliser_(etiquette);

  for (var i = 0; i < valeurs.length; i++) {
    var texte = normaliser_(String(valeurs[i][0] || '')).replace(/\s*:\s*$/, '');
    if (texte === cible) { return sh.getRange(i + 1, colonneEtiquette + 1).getValue(); }
  }
  return null;
}

/**
 * Lit les Paramètres de journée et de calcul, et met à jour
 * DUREE_ENTREPOT_MIN, FACTURATION_MIN, ARRONDI_MIN, TOLERANCE_DUREE_MIN,
 * PAUSE_MINUTES, PAUSE_PLUS_TOT, PAUSE_PLUS_TARD, LIMITE_AM,
 * ARRIVEE_MIN_CLIENT et HAUTEUR_CARTE en conséquence. Retourne la valeur brute de Début de
 * journée (Date, texte, etc.), à interpréter par l'appelant puisque le
 * besoin diffère selon le scénario.
 */
function lireParametresGlobaux_() {
  // Toutes les fonctions lancées par le menu passent par ici en premier :
  // c'est donc aussi ici qu'on retrouve où sont les cases à cocher et la
  // grille du calendrier dans le tableau de bord.
  lireMiseEnPageTableau_();

  var sh = SpreadsheetApp.getActive().getSheetByName(SHEET_PARAMS);
  if (!sh) { return null; }

  var debut           = lireValeurParEtiquette_(sh, 1, ETIQUETTE_PARAM_DEBUT);
  var arriveeMin      = lireValeurParEtiquette_(sh, 1, ETIQUETTE_PARAM_ARRIVEE_MIN);
  var entrepot        = lireValeurParEtiquette_(sh, 1, ETIQUETTE_PARAM_ENTREPOT);
  var facturation     = lireValeurParEtiquette_(sh, 1, ETIQUETTE_PARAM_FACTURATION);
  var pauseDuree      = lireValeurParEtiquette_(sh, 1, ETIQUETTE_PARAM_PAUSE_DUREE);
  var pauseMin        = lireValeurParEtiquette_(sh, 1, ETIQUETTE_PARAM_PAUSE_MIN);
  var pauseLimite     = lireValeurParEtiquette_(sh, 1, ETIQUETTE_PARAM_PAUSE_LIMITE);
  var limiteAm        = lireValeurParEtiquette_(sh, 1, ETIQUETTE_PARAM_LIMITE_AM);
  var arrondi         = lireValeurParEtiquette_(sh, 3, ETIQUETTE_PARAM_ARRONDI);
  var tolerance       = lireValeurParEtiquette_(sh, 3, ETIQUETTE_PARAM_TOLERANCE);
  var lignesParRoute  = lireValeurParEtiquette_(sh, 3, ETIQUETTE_PARAM_LIGNES_PAR_ROUTE);

  DUREE_ENTREPOT_MIN  = Math.max(0, minutesOption_(entrepot, DUREE_ENTREPOT_MIN));
  FACTURATION_MIN     = Math.max(0, minutesOption_(facturation, FACTURATION_MIN));
  ARRONDI_MIN         = Math.max(1, minutesOption_(arrondi, ARRONDI_MIN));
  TOLERANCE_DUREE_MIN = Math.max(0, minutesOption_(tolerance, TOLERANCE_DUREE_MIN));
  PAUSE_MINUTES       = Math.max(0, minutesOption_(pauseDuree, PAUSE_MINUTES));

  // Des heures, pas des durées : on garde la valeur brute (Date ou texte
  // "HH:MM"), heureDuJour_() saura l'interpréter au moment de l'usage.
  PAUSE_PLUS_TOT  = pauseMin || PAUSE_PLUS_TOT;
  PAUSE_PLUS_TARD = pauseLimite || PAUSE_PLUS_TARD;
  LIMITE_AM       = limiteAm || LIMITE_AM;
  ARRIVEE_MIN_CLIENT = arriveeMin || ARRIVEE_MIN_CLIENT;

  // Plancher de 10 : sous ce seuil, même une journée sans RDV (en-tête,
  // Départ, Retour) ne tiendrait plus dans la carte.
  HAUTEUR_CARTE = Math.max(10, minutesOption_(lignesParRoute, HAUTEUR_CARTE));

  return debut;
}

/**
 * Retrouve, dans la colonne A du tableau de bord, la ligne des cases à
 * cocher (ETIQUETTE_TABLEAU_CHECKBOX) et la ligne du titre de la grille
 * (ETIQUETTE_TABLEAU_CALENDRIER), et met à jour LIGNE_CHECKBOX et
 * GRILLE_LIGNE_DEBUT en conséquence. Même principe que
 * lireValeurParEtiquette_ pour l'onglet Paramètres : tant que ces deux
 * libellés existent, le haut du tableau de bord peut être réorganisé
 * librement.
 *
 * Un libellé introuvable laisse simplement la valeur de repli en place,
 * rien ne plante. shTableau est optionnel (onEdit le fournit, pour ne
 * pas rechercher l'onglet une deuxième fois).
 */
function lireMiseEnPageTableau_(shTableau) {
  if (MISE_EN_PAGE_LUE) { return; }

  var sh = shTableau || SpreadsheetApp.getActive().getSheetByName(SHEET_TABLEAU);
  if (!sh) { return; }

  var derniereLigne = sh.getLastRow();
  if (derniereLigne < 1) { return; }

  var valeurs = sh.getRange(1, 1, derniereLigne, 1).getDisplayValues();
  var cibleCases = normaliser_(ETIQUETTE_TABLEAU_CHECKBOX);
  var cibleGrille = normaliser_(ETIQUETTE_TABLEAU_CALENDRIER);

  for (var i = 0; i < valeurs.length; i++) {
    var texte = normaliser_(valeurs[i][0]).replace(/\s*:\s*$/, '');
    if (texte === cibleCases)  { LIGNE_CHECKBOX = i + 1; }
    if (texte === cibleGrille) { GRILLE_LIGNE_DEBUT = i + 2; }
  }

  MISE_EN_PAGE_LUE = true;
}

/**
 * Convertit une cellule d'option en minutes, quelle que soit sa forme.
 * Accepte un nombre (5), un texte ("5 min", "15min"), une durée Sheets,
 * ou un libellé négatif ("Pas de facturation", "Aucun", "-").
 */
function minutesOption_(v, defaut) {
  if (v === '' || v === null || v === undefined) { return defaut; }
  if (typeof v === 'number') { return Math.round(v); }
  if (v instanceof Date) {
    var d = dureeEnMinutes_(v);
    return (d === null) ? defaut : d;
  }

  var s = normaliser_(v);
  if (!s || s === '-') { return 0; }
  if (s.indexOf('pas') !== -1 || s.indexOf('aucun') !== -1) { return 0; }

  var m = s.match(/(\d+([.,]\d+)?)/);
  return m ? Math.round(Number(m[1].replace(',', '.'))) : defaut;
}