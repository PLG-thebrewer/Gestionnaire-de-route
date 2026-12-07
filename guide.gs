/**
 * GUIDE
 *
 * Crée (ou recrée) un onglet "Guide" en toute première position du
 * classeur : une bannière de titre en haut, puis deux blocs colorés côte
 * à côte. À gauche, "Comment faire", la procédure, en un seul bloc avec
 * de légers séparateurs entre les étapes plutôt qu'une barre de couleur
 * par étape. À droite, "Référence rapide" : les tags disponibles, les
 * paramètres de base et le dépannage, chacun en petit tableau info /
 * explication.
 *
 * Les tags disponibles sont lus dans Paramètres au moment de l'exécution
 * (pas codés en dur) : si la liste de services change, relance cette
 * fonction pour que le guide reflète le nouvel état.
 *
 * N'est pas rattaché au menu "Routes" : ce n'est pas un outil à relancer
 * au quotidien. À exécuter une seule fois depuis l'éditeur Apps Script
 * (sélectionner creerOngletGuide dans le menu déroulant des fonctions,
 * en haut, puis Exécuter), et à relancer plus tard seulement si le texte
 * du guide doit être mis à jour, ça repart alors de zéro proprement.
 */

// Couleurs des deux blocs, volontairement différentes pour les
// distinguer d'un coup d'oeil. COULEUR_ENTETE (config.gs) reste réservée
// à la bannière du haut, commune aux deux.
var GUIDE_ACCENT_GAUCHE = '#6aa84f';   // en-tête du bloc "Comment faire"
var GUIDE_FOND_GAUCHE   = '#eef7ec';   // fond du bloc
var GUIDE_ACCENT_DROITE = '#3d85c6';   // en-tête du bloc "Référence rapide"
var GUIDE_FOND_DROITE   = '#eaf1fb';   // fond du bloc
var GUIDE_SEPARATEUR    = '#c9c9c9';   // ligne légère entre les étapes/sous-sections

function creerOngletGuide() {
  var ss = SpreadsheetApp.getActive();
  var nomOnglet = 'Guide';

  var ancien = ss.getSheetByName(nomOnglet);
  if (ancien) { ss.deleteSheet(ancien); }

  var sh = ss.insertSheet(nomOnglet, 0);
  sh.setHiddenGridlines(true);

  // A marge, B "Comment faire", C respiration, D info, E explication, F marge.
  var COL_GAUCHE = 2, COL_INFO = 4, COL_EXPLICATION = 5;
  sh.setColumnWidth(1, 16);
  sh.setColumnWidth(COL_GAUCHE, 480);
  sh.setColumnWidth(3, 28);
  sh.setColumnWidth(COL_INFO, 190);
  sh.setColumnWidth(COL_EXPLICATION, 340);
  sh.setColumnWidth(6, 16);

  // --- Bannière de titre, pleine largeur --------------------------------------
  sh.getRange(1, 1, 2, 6).setBackground(COULEUR_ENTETE);
  sh.getRange(1, COL_GAUCHE, 2, 4).merge()
    .setValue("Guide d'utilisation, Gestionnaire de routes")
    .setFontSize(16).setFontWeight('bold').setFontColor('#ffffff')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');

  var LIGNE_DEBUT = 4;

  // --- Bloc de gauche : Comment faire ------------------------------------------
  var ligneG = LIGNE_DEBUT;
  ligneG = guideBlocTitre_(sh, COL_GAUCHE, 1, ligneG, 'Comment faire', GUIDE_ACCENT_GAUCHE);
  ligneG++;

  ligneG = guideParagraphe_(sh, COL_GAUCHE, ligneG, [
    { t: 'Ce classeur planifie la tournée de Marc et Christian, puis met à jour leur calendrier une fois que tu as choisi la meilleure route.' }
  ]);

  ligneG++;
  ligneG = guideEtape_(sh, COL_GAUCHE, 1, ligneG, '1. Choisis le technicien et la date', GUIDE_ACCENT_GAUCHE);
  ligneG = guideParagraphe_(sh, COL_GAUCHE, ligneG, [
    { t: 'En haut du ' }, { t: 'TABLEAU DE BORD', g: true }, { t: '.' }
  ]);

  ligneG++;
  ligneG = guideEtape_(sh, COL_GAUCHE, 1, ligneG, '2. Charge et optimise', GUIDE_ACCENT_GAUCHE);
  ligneG = guideParagraphe_(sh, COL_GAUCHE, ligneG, [
    { t: 'Menu ' }, { t: 'Routes', g: true }, { t: ', puis ' },
    { t: 'Charger et optimiser', g: true }, { t: '. Attends la fenêtre ' },
    { t: 'Opération terminée', g: true }, { t: ', ça prend une bonne minute.' }
  ]);

  ligneG++;
  ligneG = guideEtape_(sh, COL_GAUCHE, 1, ligneG, '3. Vérifie la route', GUIDE_ACCENT_GAUCHE);
  ligneG = guideParagraphe_(sh, COL_GAUCHE, ligneG, [
    { t: 'Une case est ' }, { t: 'déjà cochée automatiquement', g: true },
    { t: ' (la route qui ramène le technicien à la maison le plus tôt). Regarde le calendrier en bas pour voir si ça te convient, sinon coche une autre case, une seule à la fois.' }
  ]);

  ligneG++;
  ligneG = guideEtape_(sh, COL_GAUCHE, 1, ligneG, '4. Copie au calendrier', GUIDE_ACCENT_GAUCHE);
  ligneG = guideParagraphe_(sh, COL_GAUCHE, ligneG, [
    { t: 'Menu ' }, { t: 'Routes', g: true }, { t: ', puis ' },
    { t: 'Copier la route sélectionnée', g: true }, { t: '. ' },
    { t: 'Vérifie bien les heures avant de cliquer sur Oui', g: true },
    { t: ' : c\'est le seul moment où le calendrier est vraiment modifié.' }
  ]);

  // --- Bloc de droite : Référence rapide ---------------------------------------
  var ligneD = LIGNE_DEBUT;
  ligneD = guideBlocTitre_(sh, COL_INFO, 2, ligneD, 'Référence rapide', GUIDE_ACCENT_DROITE);
  ligneD++;

  ligneD = guideSousTitre_(sh, COL_INFO, 2, ligneD, 'Tags disponibles', GUIDE_ACCENT_DROITE);
  ligneD = guideTableau_(sh, COL_INFO, COL_EXPLICATION, ligneD, guideTagsDisponibles_());

  ligneD++;
  ligneD = guideSousTitre_(sh, COL_INFO, 2, ligneD, 'Paramètres de journée', GUIDE_ACCENT_DROITE);
  ligneD = guideTableau_(sh, COL_INFO, COL_EXPLICATION, ligneD, [
    ['Début de journée', "L'heure la plus tôt où le technicien quitte la maison."],
    ['Arrivée min chez un client', "L'heure la plus tôt où il peut arriver chez son premier client. Si ce client est proche, le départ de la maison est retardé."],
    ["Temps d'arrêt entrepôt", "Le temps prévu pour ramasser les pièces avant un suivi d'installation."],
    ['Temps de facturation', 'Quelques minutes ajoutées après chaque rendez-vous, pour la paperasse.'],
    ['Heure max pour suivis', "L'heure limite pour le mode Suivis en AM : passé cette heure, un suivi ne doit plus être en cours."],
    ['Pause dîner', 'La durée de la pause du midi.'],
    ['Heure min pour dîner', "L'heure la plus tôt où la pause peut être prise."],
    ['Heure max pour dîner', "L'heure la plus tard où la pause doit être prise."]
  ]);

  ligneD++;
  ligneD = guideSousTitre_(sh, COL_INFO, 2, ligneD, 'Dépannage', GUIDE_ACCENT_DROITE);
  ligneD = guideTableau_(sh, COL_INFO, COL_EXPLICATION, ligneD, [
    ['Aucun technicien / Aucune date valide', 'Remplis le technicien et la date en haut du tableau de bord, puis relance.'],
    ['X évènement(s) ignoré(s)', 'Un rendez-vous a un problème (adresse manquante, par exemple). Regarde la liste "Ignorés" dans Détails des routes, corrige au calendrier, puis relance Charger et optimiser.'],
    ['Aucun RDV valide, rien à optimiser', "Il n'y a pas de rendez-vous ce jour-là pour ce technicien, vérifie la date choisie."],
    ['X trajet(s) non calculé(s)', "Google Maps n'a pas trouvé une adresse, les heures de la route sont fausses. Regarde la colonne Note dans Détails des routes, corrige le champ Lieu du rendez-vous au calendrier, puis relance Charger et optimiser."],
    ['Aucune route sélectionnée', "Coche une seule case avant de copier (décoche-en une s'il y en a plus d'une)."],
    ['Le technicien ou la date a changé', "L'un des deux a été modifié depuis le dernier calcul, relance Charger et optimiser avant de copier."],
    ['Événement introuvable', 'Un rendez-vous a été supprimé ou déplacé depuis le calcul, relance Charger et optimiser.'],
    ['Trop de rendez-vous pour une carte', 'Augmente "nb de lignes par route" dans Paramètres, à la valeur indiquée dans le message, puis relance Charger et optimiser.'],
    ['Tout autre message, ou un doute', 'Appelle Pierre-Luc.']
  ]);

  // --- Fond des deux blocs, même hauteur ---------------------------------------
  var ligneFin = Math.max(ligneG, ligneD);
  sh.getRange(LIGNE_DEBUT, COL_GAUCHE, ligneFin - LIGNE_DEBUT, 1).setBackground(GUIDE_FOND_GAUCHE);
  sh.getRange(LIGNE_DEBUT, COL_INFO, ligneFin - LIGNE_DEBUT, 2).setBackground(GUIDE_FOND_DROITE);

  sh.autoResizeRows(1, ligneFin);
  ss.setActiveSheet(sh);
}

// ---------------------------------------------------------------------------
// DONNÉES LUES DEPUIS PARAMÈTRES
// ---------------------------------------------------------------------------

/**
 * Liste, pour chaque service qui a un tag configuré dans Paramètres,
 * le tag et ce qu'il force comme type. Lu au moment de l'exécution
 * plutôt que codé en dur, pour rester juste si la liste de services
 * change plus tard.
 */
function guideTagsDisponibles_() {
  var shParams = SpreadsheetApp.getActive().getSheetByName(SHEET_PARAMS);
  if (!shParams) { return [['(Paramètres introuvable)', '']]; }

  var services = lireTable_(shParams, COL_SERVICE_TYPE);
  var lignes = [];
  for (var i = 0; i < services.length; i++) {
    var tag = String(champ_(services[i], COL_SERVICE_TAG) || '').trim();
    if (!tag) { continue; }
    var mot = tag.replace(/[\[\]#]/g, '').trim();
    var type = String(champ_(services[i], COL_SERVICE_TYPE) || '').trim();
    lignes.push(['[' + mot + '] ou #' + mot, 'Dans le titre du rendez-vous, force le type "' + type + '".']);
  }

  if (!lignes.length) {
    lignes.push(['(aucun tag configuré)', 'Le type est déterminé seulement par la durée du rendez-vous.']);
  }
  return lignes;
}

// ---------------------------------------------------------------------------
// MISE EN FORME
// ---------------------------------------------------------------------------

/**
 * Titre d'un bloc ("Comment faire" / "Référence rapide") : texte en gras
 * de la couleur d'accent du bloc, sans bannière pleine derrière, le
 * blanc sur fond de couleur rendait mal.
 */
function guideBlocTitre_(sh, colDebut, nbCols, ligne, texte, couleurTexte) {
  sh.getRange(ligne, colDebut).setValue(texte)
    .setFontWeight('bold').setFontSize(13).setFontColor(couleurTexte)
    .setVerticalAlignment('middle');
  return ligne + 1;
}

/**
 * Titre d'étape, dans le bloc de gauche : une ligne légère au-dessus
 * plutôt qu'une barre de couleur pleine, pour rester dans un seul bloc
 * visuel du début à la fin.
 */
function guideEtape_(sh, col, nbCols, ligne, texte, couleurTexte) {
  sh.getRange(ligne, col, 1, nbCols)
    .setBorder(true, null, null, null, null, null, GUIDE_SEPARATEUR, SpreadsheetApp.BorderStyle.SOLID);
  sh.getRange(ligne, col).setValue(texte).setFontWeight('bold').setFontSize(11).setFontColor(couleurTexte);
  return ligne + 1;
}

/**
 * Même idée que guideEtape_, pour les trois sous-sections du bloc de
 * droite (Tags disponibles / Paramètres de base / Dépannage).
 */
function guideSousTitre_(sh, col, nbCols, ligne, texte, couleurTexte) {
  return guideEtape_(sh, col, nbCols, ligne, texte, couleurTexte);
}

/**
 * Petit tableau à deux colonnes : l'info en gras à gauche, l'explication
 * en texte normal à droite. lignesTableau est une liste de [info, explication].
 */
function guideTableau_(sh, colInfo, colExplication, ligne, lignesTableau) {
  for (var i = 0; i < lignesTableau.length; i++) {
    sh.getRange(ligne, colInfo).setValue(lignesTableau[i][0])
      .setFontWeight('bold').setFontSize(10).setWrap(true).setVerticalAlignment('top');
    sh.getRange(ligne, colExplication).setValue(lignesTableau[i][1])
      .setFontSize(10).setWrap(true).setVerticalAlignment('top');
    ligne++;
  }
  return ligne;
}

/**
 * Écrit un paragraphe en texte enrichi dans une colonne donnée :
 * segments est une liste de { t: texte, g: true/false } concaténés dans
 * l'ordre, les segments marqués g: true ressortent en gras.
 */
function guideParagraphe_(sh, col, ligne, segments) {
  var texte = segments.map(function (s) { return s.t; }).join('');
  var builder = SpreadsheetApp.newRichTextValue().setText(texte);

  var pos = 0;
  for (var i = 0; i < segments.length; i++) {
    var longueur = segments[i].t.length;
    if (segments[i].g) {
      builder.setTextStyle(pos, pos + longueur, SpreadsheetApp.newTextStyle().setBold(true).build());
    }
    pos += longueur;
  }

  var cellule = sh.getRange(ligne, col);
  cellule.setFontSize(11);
  cellule.setRichTextValue(builder.build());
  cellule.setWrap(true).setVerticalAlignment('top');
  return ligne + 1;
}
