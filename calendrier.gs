/**
 * CALENDRIER
 *
 * Construit le calendrier visuel du tableau de bord : une colonne par
 * scénario (mêmes 5 colonnes que les cases à cocher, voir CASES_ROUTE
 * dans config.gs), chaque RDV dessiné comme un bloc coloré positionné
 * selon son heure, sur une grille de 15 minutes par ligne.
 *
 * Relit Détails des routes plutôt que de recalculer quoi que ce soit :
 * ce fichier ne fait que de la mise en forme à partir de ce qu'import.gs
 * et optimize.gs ont déjà écrit.
 *
 * Peut être relancé autant de fois que nécessaire : la grille est
 * entièrement effacée (contenu, fusions, couleur de fond) puis redessinée
 * à chaque appel. La ligne grise des heures pleines est elle aussi
 * redessinée explicitement à ce moment-là, puisque fusionner puis
 * défusionner des cellules (inévitable pour dessiner puis effacer un
 * bloc de RDV) finit par l'effacer.
 */

// ---------------------------------------------------------------------------
// POINT D'ENTRÉE
// ---------------------------------------------------------------------------

/**
 * Retourne { succes, nomsManquants }. succes est true si au moins une
 * colonne a été dessinée, false si rien n'a pu être fait (onglet
 * manquant, ou aucune route importée). nomsManquants liste les scénarios
 * dont la carte est vide ou absente de Détails des routes, donc pas
 * représentés dans le calendrier. chargerEtOptimiser() (interface.gs)
 * s'en sert pour décider si l'enchaînement a réussi et pour signaler ces
 * routes manquantes dans la confirmation finale.
 */
function construireCalendrier() {
  var ss = SpreadsheetApp.getActive();
  var shTableau = ss.getSheetByName(SHEET_TABLEAU);
  var shDetails = ss.getSheetByName(SHEET_DETAILS);

  if (!shTableau) { alerte('Onglet "' + SHEET_TABLEAU + '" introuvable.'); return { succes: false, nomsManquants: [] }; }
  if (!shDetails) { alerte('Onglet "' + SHEET_DETAILS + '" introuvable.'); return { succes: false, nomsManquants: [] }; }

  // Sans ça, HAUTEUR_CARTE reste à sa valeur par défaut du code plutôt
  // que celle configurée dans Paramètres, et chaque carte est lue au
  // mauvais endroit dès le deuxième scénario.
  lireParametresGlobaux_();

  viderGrilleCalendrier_(shTableau);

  var nbColonnesDessinees = 0;
  var nomsManquants = [];
  var numerosOriginaux = null;   // ID → numéro, tiré de la carte "Actuel" (toujours l'index 0)

  for (var i = 0; i < CASES_ROUTE.length; i++) {
    var carte = lireCarteDetails_(shDetails, i);
    if (!carte || !carte.evenements.length) {
      nomsManquants.push(CASES_ROUTE[i].nom);
      continue;
    }

    if (i === 0) {
      numerosOriginaux = numerosParId_(carte.evenements);
    } else if (numerosOriginaux) {
      appliquerNumerosOriginaux_(carte.evenements, numerosOriginaux);
    }

    dessinerColonneCalendrier_(shTableau, CASES_ROUTE[i].colonne, carte.evenements);
    nbColonnesDessinees++;
  }

  if (!nbColonnesDessinees) {
    alerte('Aucune route importée dans Détails des routes.\n\n' +
           'Lance Charger et optimiser d\'abord.');
    return { succes: false, nomsManquants: nomsManquants };
  }

  return { succes: true, nomsManquants: nomsManquants };
}

// ---------------------------------------------------------------------------
// LECTURE DE DÉTAILS DES ROUTES
// ---------------------------------------------------------------------------

/**
 * Lit une carte de Détails des routes et en extrait les événements à
 * dessiner : les RDV, l'entrepôt et la pause dîner, dans cet ordre-là
 * dans le tableau, mais jamais Départ, Retour, ni la ligne Secteur (déjà
 * exclue puisqu'on ne lit qu'à partir de la ligne des en-têtes de liste).
 *
 * Utilise getDisplayValues() plutôt que getValues() pour lire Début et
 * Fin : ces cellules peuvent avoir été interprétées comme de vraies
 * heures par Sheets plutôt que comme du texte, et c'est le texte affiché
 * ("07:30") qui est fiable à reparser, pas le type sous-jacent.
 *
 * Retourne null si rien n'a encore été importé pour cette carte
 * (cellule technicien vide).
 */
function lireCarteDetails_(shDetails, indexCarte) {
  var ligneDebut = 1 + indexCarte * HAUTEUR_CARTE;
  var valeurs = shDetails.getRange(ligneDebut, 1, HAUTEUR_CARTE, NB_COLONNES).getDisplayValues();

  var technicien = String(valeurs[0][1] || '').trim();
  if (!technicien) { return null; }

  var evenements = [];
  for (var i = LIGNE_ENTETES_CARTE + 1; i < valeurs.length; i++) {
    var ligne = valeurs[i];
    var label = String(ligne[0] || '').trim();
    if (!label) { break; }   // fin de la liste, avant un éventuel bloc Ignorés
    if (label === 'Départ' || label === 'Retour') { continue; }

    var debutMin = parseHeureGrille_(ligne[1]);
    var finMin   = parseHeureGrille_(ligne[2]);
    if (debutMin === null || finMin === null) { continue; }   // heure manquante

    evenements.push({
      label: label,                          // le numéro (RDV) ou "Entrepôt" / "Dîner"
      id: String(ligne[10] || '').trim(),
      type: String(ligne[6] || '').trim(),
      titre: String(ligne[7] || '').trim(),
      debutMin: debutMin,
      finMin: finMin
    });
  }

  return { technicien: technicien, evenements: evenements };
}

function parseHeureGrille_(texte) {
  var m = String(texte || '').trim().match(/^(\d{1,2}):(\d{2})/);
  if (!m) { return null; }
  return Number(m[1]) * 60 + Number(m[2]);
}

/**
 * Construit la table ID d'événement → numéro, à partir des événements
 * de la carte "Actuel". Entrepôt et Dîner n'ont pas d'ID, ils sont donc
 * naturellement absents de la table.
 */
function numerosParId_(evenements) {
  var table = {};
  for (var i = 0; i < evenements.length; i++) {
    if (evenements[i].id) { table[evenements[i].id] = evenements[i].label; }
  }
  return table;
}

/**
 * Remplace, pour chaque événement qui a une correspondance, son numéro
 * propre à ce scénario par celui qu'il portait dans "Actuel". Le but est
 * de pouvoir repérer d'un coup d'oeil, dans la grille d'une route
 * optimisée, quel RDV a changé de position par rapport au vrai
 * calendrier plutôt que de voir une numérotation 1, 2, 3... propre à
 * chaque scénario, qui ne dit rien sur ce qui a bougé.
 */
function appliquerNumerosOriginaux_(evenements, numerosOriginaux) {
  for (var i = 0; i < evenements.length; i++) {
    var id = evenements[i].id;
    if (id && numerosOriginaux[id] !== undefined) {
      evenements[i].label = numerosOriginaux[id];
    }
  }
}

// ---------------------------------------------------------------------------
// GRILLE
// ---------------------------------------------------------------------------

function grilleNbLignes_() {
  var debutMin = parseHeureGrille_(GRILLE_HEURE_DEBUT);
  var finMin   = parseHeureGrille_(GRILLE_HEURE_FIN);
  return (finMin - debutMin) / GRILLE_MINUTES_PAR_LIGNE + 1;
}

/**
 * Convertit une heure (en minutes depuis minuit) en numéro de ligne,
 * arrondie au quart d'heure le plus près puis bornée aux limites de la
 * grille : un événement qui commence avant GRILLE_HEURE_DEBUT ou finit
 * après GRILLE_HEURE_FIN est simplement ramené au bord plutôt que de
 * sortir de la grille.
 */
function ligneGrille_(minutes) {
  var debutMin = parseHeureGrille_(GRILLE_HEURE_DEBUT);
  var finMin   = parseHeureGrille_(GRILLE_HEURE_FIN);
  var arrondi  = Math.round(minutes / GRILLE_MINUTES_PAR_LIGNE) * GRILLE_MINUTES_PAR_LIGNE;
  var borne    = Math.max(debutMin, Math.min(finMin, arrondi));
  return GRILLE_LIGNE_DEBUT + (borne - debutMin) / GRILLE_MINUTES_PAR_LIGNE;
}

/**
 * Efface le contenu, les fusions et la couleur de fond de chacune des 5
 * colonnes de calendrier, puis redessine la ligne grise des heures
 * pleines. C'est ce qui rend l'opération répétable : chaque appel repart
 * d'une grille identique à l'originale, jamais d'une grille qui garde
 * les blocs du dernier calcul ni les lignes effacées par les fusions
 * précédentes.
 *
 * Les fusions sont défaites une par une via getMergedRanges() plutôt que
 * par un simple breakApart() sur le rectangle de la grille. Si
 * GRILLE_LIGNE_DEBUT change un jour (comme c'est déjà arrivé), une
 * fusion dessinée sous l'ancienne valeur peut déborder d'une ligne au-
 * dessus du nouveau rectangle, et Sheets refuse de défusionner une plage
 * qui ne correspond pas exactement à une fusion existante ("vous devez
 * sélectionner toutes les cellules d'une plage fusionnée"). La recherche
 * commence donc une ligne avant GRILLE_LIGNE_DEBUT pour absorber ce cas,
 * sans jamais remonter jusqu'aux cases à cocher ou aux boutons du
 * tableau de bord, plus haut.
 *
 * Tout le reste se fait en deux opérations groupées (getRangeList) sur
 * les 5 colonnes à la fois, plutôt qu'une série d'appels par colonne et
 * par rangée : c'était la partie la plus lente de "Charger et
 * optimiser" après Maps. La mise en forme du texte (centré, renvoi à la
 * ligne, petite police) est posée ici une fois pour toute la grille,
 * dessinerColonneCalendrier_ n'a plus à la répéter pour chaque bloc.
 */
function viderGrilleCalendrier_(shTableau) {
  var nbLignes = grilleNbLignes_();
  var ligneRecherche = Math.max(1, GRILLE_LIGNE_DEBUT - 1);
  var hauteurRecherche = nbLignes + (GRILLE_LIGNE_DEBUT - ligneRecherche);

  var zones = [];    // les 5 blocs de 3 colonnes, en notation A1
  var traits = [];   // les rangées qui portent une ligne grise, en notation A1

  for (var i = 0; i < CASES_ROUTE.length; i++) {
    var colGauche = colonneVersIndex_(CASES_ROUTE[i].colonne) - 1;

    var zoneRecherche = shTableau.getRange(ligneRecherche, colGauche, hauteurRecherche, 3);
    var fusions = zoneRecherche.getMergedRanges();
    for (var f = 0; f < fusions.length; f++) { fusions[f].breakApart(); }

    zones.push(shTableau.getRange(GRILLE_LIGNE_DEBUT, colGauche, nbLignes, 3).getA1Notation());

    // Une ligne seulement toutes les GRILLE_LIGNES_ENTRE_TRAITS rangées
    // (les heures pleines par défaut), pas à chaque quart d'heure.
    // Fusionner puis défusionner efface ces lignes, elles sont donc
    // redessinées explicitement à chaque nettoyage plutôt que de compter
    // sur Sheets pour les garder.
    for (var ligne = GRILLE_LIGNE_DEBUT; ligne < GRILLE_LIGNE_DEBUT + nbLignes; ligne += GRILLE_LIGNES_ENTRE_TRAITS) {
      traits.push(shTableau.getRange(ligne, colGauche, 1, 3).getA1Notation());
    }
  }

  shTableau.getRangeList(zones)
    .clearContent()
    .setBackground(COULEUR_GRILLE_FOND)
    .setVerticalAlignment('middle')
    .setHorizontalAlignment('center')
    .setWrap(true)
    .setFontSize(8);

  shTableau.getRangeList(traits)
    .setBorder(true, null, null, null, null, null,
               COULEUR_GRILLE_LIGNE, SpreadsheetApp.BorderStyle.SOLID);
}

// ---------------------------------------------------------------------------
// DESSIN DES BLOCS
// ---------------------------------------------------------------------------

/**
 * Dessine tous les événements d'un scénario dans son bloc de 3 colonnes
 * (colonneMilieu moins 1, colonneMilieu, colonneMilieu plus 1), la même
 * largeur que la case à cocher de ce scénario.
 *
 * Deux événements peuvent réellement se chevaucher dans le vrai
 * calendrier (double réservation, ou "Actuel" qui affiche les heures
 * telles quelles, sans retouche). On ne laisse jamais deux blocs se
 * chevaucher dans la grille : fusionner le second par-dessus le premier,
 * déjà fusionné, ferait planter Sheets exactement comme
 * viderGrilleCalendrier_ ("vous devez sélectionner toutes les cellules
 * d'une plage fusionnée"). Le bloc en trop est donc repoussé pour
 * commencer exactement là où le précédent finit, et le chevauchement est
 * signalé dans son texte plutôt que d'être caché ; l'horaire réel, lui,
 * reste inchangé dans Détails des routes. Un bloc repoussé au-delà de la
 * dernière rangée de la grille n'est pas dessiné du tout, plutôt que
 * d'écrire sous la grille.
 *
 * Les textes et les couleurs de toute la colonne sont préparés en
 * mémoire puis écrits en deux appels (setValues, setBackgrounds). Il ne
 * reste ensuite qu'une fusion par bloc. Le texte est écrit dans la
 * première cellule du bloc AVANT la fusion : fusionner garde la valeur
 * de la cellule en haut à gauche. Suppose une grille déjà vidée et mise
 * en forme par viderGrilleCalendrier_.
 */
function dessinerColonneCalendrier_(shTableau, colonneMilieu, evenements) {
  var colGauche = colonneVersIndex_(colonneMilieu) - 1;
  var nbLignesGrille = grilleNbLignes_();
  var ligneApresGrille = GRILLE_LIGNE_DEBUT + nbLignesGrille;

  var textes = [], fonds = [];
  for (var r = 0; r < nbLignesGrille; r++) {
    textes.push(['', '', '']);
    fonds.push([COULEUR_GRILLE_FOND, COULEUR_GRILLE_FOND, COULEUR_GRILLE_FOND]);
  }

  var blocs = [];
  var lignePrecedenteFin = null;

  for (var i = 0; i < evenements.length; i++) {
    var ev = evenements[i];
    var ligneDebut = ligneGrille_(ev.debutMin);
    var ligneFin   = ligneGrille_(ev.finMin);

    var chevauchement = (lignePrecedenteFin !== null && ligneDebut < lignePrecedenteFin);
    if (chevauchement) { ligneDebut = lignePrecedenteFin; }
    if (ligneDebut >= ligneApresGrille) { continue; }

    var nbLignes = Math.max(1, ligneFin - ligneDebut);
    nbLignes = Math.min(nbLignes, ligneApresGrille - ligneDebut);
    lignePrecedenteFin = ligneDebut + nbLignes;

    var index = ligneDebut - GRILLE_LIGNE_DEBUT;
    var couleur = couleurPourType_(ev.type);
    textes[index][0] = texteBloc_(ev, chevauchement);
    for (var k = 0; k < nbLignes; k++) { fonds[index + k] = [couleur, couleur, couleur]; }

    blocs.push({ ligne: ligneDebut, nbLignes: nbLignes });
  }

  if (!blocs.length) { return; }

  var zone = shTableau.getRange(GRILLE_LIGNE_DEBUT, colGauche, nbLignesGrille, 3);
  zone.setValues(textes);
  zone.setBackgrounds(fonds);

  for (var b = 0; b < blocs.length; b++) {
    shTableau.getRange(blocs[b].ligne, colGauche, blocs[b].nbLignes, 3).merge();
  }
}

/**
 * L'entrepôt et la pause dîner s'affichent par leur seul libellé, déjà
 * assez descriptif. Un vrai RDV affiche son numéro de position d'origine
 * suivi du titre, puis le type sur une deuxième ligne. chevauchement
 * ajoute une mention quand ce bloc a dû être repoussé parce qu'il
 * empiétait sur le précédent dans le vrai calendrier.
 */
function texteBloc_(ev, chevauchement) {
  var texte = (ev.label === 'Entrepôt' || ev.label === 'Dîner')
    ? ev.label
    : ev.label + '. ' + ev.titre + '\n' + ev.type;

  return chevauchement ? texte + '\n(chevauche le précédent)' : texte;
}

function couleurPourType_(type) {
  var cible = normaliser_(type);
  for (var cle in COULEURS_TYPE_GRILLE) {
    if (normaliser_(cle) === cible) { return COULEURS_TYPE_GRILLE[cle]; }
  }
  return COULEUR_GRILLE_DEFAUT;
}